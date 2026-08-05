#!/usr/bin/env python3
"""
OneNote bulk exporter via Microsoft Graph API.

Walks every notebook -> section group -> section -> page for the signed-in
personal Microsoft account, and saves each page as a local HTML file with
embedded images/files downloaded alongside it and re-linked to local paths.

Setup:
    pip install msal requests

Provide your Azure app registration's Application (client) ID via one of:
    1. --client-id command line flag
    2. ONENOTE_CLIENT_ID environment variable
    3. a .env file in the working directory (CLIENT_ID=... or ONENOTE_CLIENT_ID=...)
    4. editing the CLIENT_ID constant below

Usage:
    python export_onenote.py --client-id YOUR_CLIENT_ID
    # or
    export ONENOTE_CLIENT_ID=YOUR_CLIENT_ID
    python export_onenote.py

    (a code + URL will be printed for device-code login)

Output:
    ./onenote_export/<Notebook Name>/<Section Group.../>Section Name>/<Page Title>.html
    plus a "resources" subfolder per page for images/attachments.
"""

import os
import re
import sys
import time
import json
import random
import argparse
import msal
import requests
from pathlib import Path

# ---- CONFIG ----------------------------------------------------------
# Client ID is provided via --client-id, the ONENOTE_CLIENT_ID env var,
# or by editing the default below (in that order of precedence).
CLIENT_ID = None
AUTHORITY = "https://login.microsoftonline.com/consumers"  # personal MSA only
SCOPES = ["Notes.Read"]
OUTPUT_DIR = Path("onenote_export")
MANIFEST_FILE = OUTPUT_DIR / ".manifest.json"
TOKEN_CACHE_FILE = Path(".token_cache.bin")
GRAPH = "https://graph.microsoft.com/v1.0"
MAX_RETRIES = 24
INITIAL_BACKOFF = 5       # seconds, doubled each attempt
MAX_BACKOFF = 300         # cap any single wait at 5 minutes
RETRY_TOTAL_TIMEOUT = 7200  # give up on a single request after 2hrs of retrying
                            # (Graph's OneNote backend is known to 429 for several
                            # minutes after a fresh consent while it warms up)
REQUEST_TIMEOUT = 60      # per-HTTP-call connect+read timeout, in seconds
NOT_FOUND_RETRIES = 3     # small budget for 404s, in case of eventual-consistency lag
RESOURCE_FORMAT_VERSION = 3  # bump to force re-processing of already-exported pages
                             # (e.g. after fixing a bug in resource/attachment downloading)
# -----------------------------------------------------------------------


class ResourceGoneError(Exception):
    """Raised when a resource still 404s after NOT_FOUND_RETRIES attempts.
    Distinct from other failures: retrying the whole process won't fix a
    resource Graph says doesn't exist, so callers should permanently skip
    it instead of treating it like a transient failure worth re-running for."""


def request_with_retry(session, url, token_manager, max_retries=MAX_RETRIES, total_timeout=RETRY_TOTAL_TIMEOUT):
    """GET a URL, automatically retrying on 401 (expired token), 429
    (throttled), transient 5xx errors, and network-level failures (timeouts,
    connection drops). Honors the Retry-After header when Graph provides
    one, otherwise backs off exponentially (capped at MAX_BACKOFF) with
    jitter. Gives up once either max_retries or total_timeout (wall-clock
    time spent retrying this one request) is exceeded."""
    start = time.monotonic()
    attempt = 0

    def backoff_wait():
        wait = min(INITIAL_BACKOFF * (2 ** (attempt - 1)), MAX_BACKOFF)
        return wait + random.uniform(0, wait * 0.1)  # up to 10% jitter

    def body_snippet(resp):
        """Best-effort short diagnostic of the error body, so throttling is
        distinguishable from other Graph error codes (e.g. OneNote's 20166
        'service busy, try again' vs. an actual permission problem)."""
        try:
            data = resp.json()
            err = data.get("error", data)
            code = err.get("code") if isinstance(err, dict) else None
            msg = err.get("message") if isinstance(err, dict) else None
            return f" [{code}: {msg}]" if (code or msg) else f" [{str(data)[:150]}]"
        except Exception:
            return f" [{resp.text[:150]!r}]" if resp.text else ""

    not_found_attempts = 0

    while True:
        elapsed = time.monotonic() - start
        session.headers["Authorization"] = f"Bearer {token_manager.get_token()}"
        try:
            resp = session.get(url, timeout=REQUEST_TIMEOUT)
        except requests.exceptions.RequestException as e:
            attempt += 1
            if attempt > max_retries or elapsed > total_timeout:
                raise RuntimeError(
                    f"Giving up on {url} after {attempt - 1} retries / "
                    f"{elapsed:.0f}s: {e}"
                ) from e
            wait = backoff_wait()
            print(f"    ! {e.__class__.__name__} ({e}), retrying in {wait:.0f}s "
                  f"(attempt {attempt}/{max_retries}, {elapsed:.0f}s elapsed)...")
            time.sleep(wait)
            continue

        if resp.status_code == 401:
            attempt += 1
            if attempt > max_retries or elapsed > total_timeout:
                resp.raise_for_status()
            print(f"    ! HTTP 401 (token expired), refreshing token and retrying "
                  f"(attempt {attempt}/{max_retries}, {elapsed:.0f}s elapsed)...")
            token_manager.get_token(force_refresh=True)
            continue

        if resp.status_code == 404:
            not_found_attempts += 1
            if not_found_attempts > NOT_FOUND_RETRIES:
                raise ResourceGoneError(f"{url} still 404 after {not_found_attempts - 1} retries")
            wait = 5 * not_found_attempts
            print(f"    ! HTTP 404, retrying in {wait}s in case it's eventual-consistency lag "
                  f"({not_found_attempts}/{NOT_FOUND_RETRIES}){body_snippet(resp)}...")
            time.sleep(wait)
            continue

        if resp.status_code == 429 or resp.status_code in (502, 503, 504):
            attempt += 1
            if attempt > max_retries or elapsed > total_timeout:
                resp.raise_for_status()
            retry_after = resp.headers.get("Retry-After")
            if retry_after is not None:
                try:
                    wait = float(retry_after)
                except ValueError:
                    wait = backoff_wait()
            else:
                wait = backoff_wait()
            print(f"    ! HTTP {resp.status_code} (throttled), retrying in {wait:.0f}s "
                  f"(attempt {attempt}/{max_retries}, {elapsed:.0f}s elapsed){body_snippet(resp)}...")
            time.sleep(wait)
            continue
        resp.raise_for_status()
        return resp


def load_env_file(path):
    """Minimal dependency-free .env parser: KEY=VALUE per line, '#' comments,
    optional surrounding quotes. Returns a dict; does not touch os.environ."""
    values = {}
    p = Path(path)
    if not p.is_file():
        return values
    for line in p.read_text().splitlines():
        line = line.strip()
        if not line or line.startswith("#") or "=" not in line:
            continue
        key, _, val = line.partition("=")
        values[key.strip()] = val.strip().strip('"').strip("'")
    return values


def resolve_client_id():
    """Resolve the client ID from (in order): --client-id flag,
    ONENOTE_CLIENT_ID env var, a .env file (CLIENT_ID= or
    ONENOTE_CLIENT_ID=), or the CLIENT_ID constant above."""
    parser = argparse.ArgumentParser(description="Bulk-export OneNote notebooks via Microsoft Graph.")
    parser.add_argument(
        "--client-id",
        dest="client_id",
        help="Azure app registration's Application (client) ID. "
             "Falls back to the ONENOTE_CLIENT_ID env var, then a .env file, if omitted.",
    )
    parser.add_argument(
        "--env-file",
        dest="env_file",
        default=".env",
        help="Path to a .env file providing CLIENT_ID (default: .env)",
    )
    args = parser.parse_args()

    env_file = load_env_file(args.env_file)

    client_id = (
        args.client_id
        or os.environ.get("ONENOTE_CLIENT_ID")
        or env_file.get("ONENOTE_CLIENT_ID")
        or env_file.get("CLIENT_ID")
        or CLIENT_ID
    )

    if not client_id or "PASTE-YOUR" in client_id:
        parser.error(
            "No client ID provided. Pass --client-id YOUR_ID, set the "
            "ONENOTE_CLIENT_ID environment variable, put CLIENT_ID=... in a "
            ".env file, or edit CLIENT_ID in this script."
        )

    return client_id


class TokenManager:
    """Keeps the Graph access token fresh across a long-running export.
    Access tokens are short-lived (typically ~60-90 minutes); without this,
    a multi-hour export would start failing auth partway through and die.

    The MSAL token cache (which holds the longer-lived refresh token) is
    persisted to TOKEN_CACHE_FILE, so if the process is restarted (e.g. by
    the supervisor after a crash) it can silently resume the same signed-in
    session instead of prompting for a brand-new device-code login."""

    def __init__(self, client_id):
        self.cache = msal.SerializableTokenCache()
        if TOKEN_CACHE_FILE.is_file():
            try:
                self.cache.deserialize(TOKEN_CACHE_FILE.read_text())
            except Exception:
                pass  # corrupt/unreadable cache: fall back to interactive login
        self.app = msal.PublicClientApplication(client_id, authority=AUTHORITY, token_cache=self.cache)
        self.account = None
        self.access_token = None
        self.expires_at = 0  # monotonic time

    def _persist_cache(self):
        if self.cache.has_state_changed:
            TOKEN_CACHE_FILE.write_text(self.cache.serialize())
            self.cache.has_state_changed = False

    def _apply_result(self, result):
        if "access_token" not in result:
            raise RuntimeError(f"Auth failed: {json.dumps(result, indent=2)}")
        self.access_token = result["access_token"]
        # refresh a bit early so we don't race the actual expiry
        self.expires_at = time.monotonic() + result.get("expires_in", 3600) - 120
        self._persist_cache()

    def login(self):
        """Interactive (device-code) login, falling back from a silent
        cached-account attempt first."""
        accounts = self.app.get_accounts()
        result = None
        if accounts:
            result = self.app.acquire_token_silent(SCOPES, account=accounts[0])
            if result:
                self.account = accounts[0]

        if not result:
            flow = self.app.initiate_device_flow(scopes=SCOPES)
            if "user_code" not in flow:
                raise RuntimeError(f"Device flow failed: {json.dumps(flow, indent=2)}")
            print(flow["message"])  # tells user to visit a URL and enter a code
            result = self.app.acquire_token_by_device_flow(flow)
            accounts = self.app.get_accounts()
            self.account = accounts[0] if accounts else None

        self._apply_result(result)

    def get_token(self, force_refresh=False):
        if force_refresh or time.monotonic() >= self.expires_at:
            result = self.app.acquire_token_silent(SCOPES, account=self.account) if self.account else None
            if result:
                self._apply_result(result)
            else:
                # refresh token itself is gone/invalid: fall back to interactive login
                print("Access token needs renewal; re-authenticating...")
                self.login()
        return self.access_token


def load_manifest():
    """Load the record of already-exported pages (page_id -> {path, modified})
    so a re-run can skip pages that haven't changed since last time."""
    if not MANIFEST_FILE.is_file():
        return {}
    try:
        return json.loads(MANIFEST_FILE.read_text())
    except (json.JSONDecodeError, OSError):
        return {}


def save_manifest(manifest):
    MANIFEST_FILE.parent.mkdir(parents=True, exist_ok=True)
    MANIFEST_FILE.write_text(json.dumps(manifest, indent=2))


class ExportContext:
    """Bundles the state that needs to flow through every export_* call:
    the HTTP session, the token manager (for auth refresh), the resume
    manifest, and a running list of pages that failed so the run can
    finish instead of aborting on the first bad page."""

    def __init__(self, session, token_manager, manifest):
        self.session = session
        self.token_manager = token_manager
        self.manifest = manifest
        self.failures = []  # list of (description, error_str) -- worth re-running for
        self.permanent_failures = []  # list of (description, error_str) -- confirmed gone, informational only


def safe_name(name):
    """Make a string safe for use as a file/folder name."""
    name = re.sub(r'[<>:"/\\|?*]', "_", name or "untitled")
    return name.strip()[:150] or "untitled"


def graph_get(ctx, url):
    """GET a Graph API URL, following @odata.nextLink pagination."""
    items = []
    while url:
        resp = request_with_retry(ctx.session, url, ctx.token_manager)
        data = resp.json()
        if "value" in data:
            items.extend(data["value"])
            url = data.get("@odata.nextLink")
        else:
            return data  # single object, not a collection
    return items


def guess_extension(content, content_type):
    """Guess a file extension for downloaded resource bytes. Graph's
    /resources/{id}/$value endpoint returns a generic
    'application/octet-stream' Content-Type regardless of the real file
    type, so sniff magic bytes first for the types OneNote actually embeds
    (images, PDFs, occasional video) and only fall back to the header."""
    if content[:4] == b"%PDF":
        return "pdf"
    if content[:8] == b"\x89PNG\r\n\x1a\n":
        return "png"
    if content[:3] == b"\xff\xd8\xff":
        return "jpg"
    if content[:6] in (b"GIF87a", b"GIF89a"):
        return "gif"
    if len(content) >= 12 and content[4:8] == b"ftyp":
        return "mov" if content[8:12] in (b"qt  ", b"qt") else "mp4"
    if content[:4] == b"RIFF" and content[8:12] == b"WAVE":
        return "wav"
    ct_ext = content_type.split("/")[-1].split(";")[0].strip().lower()
    ct_ext = {"jpeg": "jpg", "octet-stream": "", "": ""}.get(ct_ext, ct_ext)
    if not ct_ext:
        try:
            content.decode("utf-8")
            return "txt"
        except UnicodeDecodeError:
            pass
    return ct_ext or "bin"


def download_resources(ctx, html, out_file):
    """Find Graph resource URLs in page HTML, download them locally, and
    rewrite the HTML to point at the local copies.

    The resources folder is keyed to this specific page's own (already
    collision-checked) output filename -- e.g. "Page Title_resources/" --
    rather than shared across every page in the section. Sharing one
    "resources/" folder per section previously caused different pages'
    images to silently overwrite each other, since resource filenames
    (resource_0, resource_1, ...) restart at 0 for every page and were
    never checked for collisions the way page filenames are.

    Graph also returns resource URLs scoped either as /me/ or as
    /users('email')/ depending on context -- both forms need to be
    matched, or images and file attachments (<object data="...">) are
    silently left pointing at live, token-gated Microsoft URLs instead
    of being downloaded."""
    resource_folder = out_file.parent / f"{out_file.stem}_resources"
    pattern = re.compile(r'(src|data)="(https://graph\.microsoft\.com/v1\.0/[^"]+?/onenote/resources/[^"]+)"')

    matches = list(pattern.finditer(html))
    if not matches:
        return html

    resource_folder.mkdir(exist_ok=True)
    replacements = {}
    for i, m in enumerate(matches):
        attr, url = m.group(1), m.group(2)
        if url in replacements:
            continue
        try:
            resp = request_with_retry(ctx.session, url, ctx.token_manager)
            ext = guess_extension(resp.content, resp.headers.get("Content-Type", ""))
            local_name = f"resource_{i}.{ext}"
            (resource_folder / local_name).write_bytes(resp.content)
            replacements[url] = f"{resource_folder.name}/{local_name}"
        except Exception as e:
            print(f"    ! failed to download resource: {e}")

    for url, local_path in replacements.items():
        html = html.replace(url, local_path)

    return html


def export_page(ctx, page, folder):
    title = safe_name(page.get("title"))
    page_id = page["id"]
    modified = page.get("lastModifiedDateTime")

    prior = ctx.manifest.get(page_id)
    if prior and prior.get("modified") == modified:
        if prior.get("missing"):
            print(f"    skipping (confirmed permanently missing): {title!r}")
            return
        if prior.get("resource_version") == RESOURCE_FORMAT_VERSION and Path(prior["path"]).is_file():
            print(f"    skipping (unchanged): {prior['path']}")
            return

    content_url = f"{GRAPH}/me/onenote/pages/{page_id}/content"
    try:
        resp = request_with_retry(ctx.session, content_url, ctx.token_manager)
    except ResourceGoneError as e:
        print(f"    ! page {title!r} ({page_id}) permanently missing, skipping for good: {e}")
        ctx.manifest[page_id] = {"path": None, "modified": modified, "missing": True}
        save_manifest(ctx.manifest)
        ctx.permanent_failures.append((f"page '{page.get('title')}' ({page_id})", str(e)))
        return
    html = resp.text

    if prior and Path(prior["path"]).is_file():
        # page changed since last export: overwrite its previous file
        out_file = Path(prior["path"])
    else:
        out_file = folder / f"{title}.html"
        # avoid collisions if two different pages share a title
        n = 1
        while out_file.exists():
            out_file = folder / f"{title} ({n}).html"
            n += 1

    html = download_resources(ctx, html, out_file)

    out_file.write_text(html, encoding="utf-8")
    print(f"    saved page: {out_file}")

    ctx.manifest[page_id] = {"path": str(out_file), "modified": modified, "resource_version": RESOURCE_FORMAT_VERSION}
    save_manifest(ctx.manifest)


def export_section(ctx, section, folder):
    folder.mkdir(parents=True, exist_ok=True)
    section_id = section["id"]
    try:
        pages = graph_get(ctx, f"{GRAPH}/me/onenote/sections/{section_id}/pages?$top=100")
    except Exception as e:
        desc = f"section '{section.get('displayName')}' (listing pages)"
        print(f"  ! giving up on {desc}: {e}")
        ctx.failures.append((desc, str(e)))
        return
    print(f"  section '{section['displayName']}': {len(pages)} pages")
    for page in pages:
        try:
            export_page(ctx, page, folder)
        except Exception as e:
            desc = f"page '{page.get('title')}' in section '{section['displayName']}'"
            print(f"    ! giving up on {desc}: {e}")
            ctx.failures.append((desc, str(e)))
        time.sleep(0.5)  # be gentle on rate limits


def export_section_group(ctx, group, folder):
    folder.mkdir(parents=True, exist_ok=True)
    group_id = group["id"]

    try:
        sections = graph_get(ctx, f"{GRAPH}/me/onenote/sectionGroups/{group_id}/sections")
    except Exception as e:
        desc = f"section group '{group.get('displayName')}' (listing sections)"
        print(f"  ! giving up on {desc}: {e}")
        ctx.failures.append((desc, str(e)))
        sections = []
    for section in sections:
        export_section(ctx, section, folder / safe_name(section["displayName"]))

    try:
        subgroups = graph_get(ctx, f"{GRAPH}/me/onenote/sectionGroups/{group_id}/sectionGroups")
    except Exception as e:
        desc = f"section group '{group.get('displayName')}' (listing subgroups)"
        print(f"  ! giving up on {desc}: {e}")
        ctx.failures.append((desc, str(e)))
        subgroups = []
    for subgroup in subgroups:
        export_section_group(ctx, subgroup, folder / safe_name(subgroup["displayName"]))


def export_notebook(ctx, notebook):
    nb_name = safe_name(notebook["displayName"])
    nb_folder = OUTPUT_DIR / nb_name
    print(f"Notebook: {notebook['displayName']}")

    nb_id = notebook["id"]

    try:
        sections = graph_get(ctx, f"{GRAPH}/me/onenote/notebooks/{nb_id}/sections")
    except Exception as e:
        desc = f"notebook '{notebook['displayName']}' (listing sections)"
        print(f"! giving up on {desc}: {e}")
        ctx.failures.append((desc, str(e)))
        sections = []
    for section in sections:
        export_section(ctx, section, nb_folder / safe_name(section["displayName"]))

    try:
        groups = graph_get(ctx, f"{GRAPH}/me/onenote/notebooks/{nb_id}/sectionGroups")
    except Exception as e:
        desc = f"notebook '{notebook['displayName']}' (listing section groups)"
        print(f"! giving up on {desc}: {e}")
        ctx.failures.append((desc, str(e)))
        groups = []
    for group in groups:
        export_section_group(ctx, group, nb_folder / safe_name(group["displayName"]))


def main():
    client_id = resolve_client_id()

    token_manager = TokenManager(client_id)
    if TOKEN_CACHE_FILE.is_file():
        print("Found a saved sign-in; attempting to resume it silently...")
    else:
        print("Authenticating... (a code + URL will be printed below, or a browser may open)")
    token_manager.login()

    session = requests.Session()

    OUTPUT_DIR.mkdir(exist_ok=True)
    manifest = load_manifest()
    if manifest:
        print(f"Resuming: {len(manifest)} previously-exported pages will be skipped if unchanged.\n")

    ctx = ExportContext(session, token_manager, manifest)

    # No try/except here: if we can't even list notebooks after the full
    # retry budget, there's nothing to export. Let it propagate to a
    # non-zero exit so the supervisor knows to retry the whole process.
    notebooks = graph_get(ctx, f"{GRAPH}/me/onenote/notebooks")
    print(f"Found {len(notebooks)} notebooks.\n")

    for notebook in notebooks:
        try:
            export_notebook(ctx, notebook)
        except Exception as e:
            desc = f"notebook '{notebook.get('displayName')}'"
            print(f"! giving up on {desc}: {e}")
            ctx.failures.append((desc, str(e)))

    print("\nDone. Exported to:", OUTPUT_DIR.resolve())
    if ctx.permanent_failures:
        print(f"\n{len(ctx.permanent_failures)} item(s) confirmed permanently missing in OneNote "
              f"(not re-tried on future runs):")
        for desc, err in ctx.permanent_failures:
            print(f"  - {desc}: {err}")
    if ctx.failures:
        print(f"\n{len(ctx.failures)} item(s) failed and were skipped (re-run to retry them):")
        for desc, err in ctx.failures:
            print(f"  - {desc}: {err}")
        sys.exit(1)  # signal the supervisor that this run wasn't fully clean


if __name__ == "__main__":
    main()
