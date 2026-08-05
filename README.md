# OneNote Bulk Exporter

Exports every notebook, section, and page from a personal Microsoft OneNote
account to local HTML files (with images/attachments downloaded and
re-linked), using the Microsoft Graph API. Useful as a one-time static
backup or as a starting point for migrating to another notes app.

Read-only: this only requests `Notes.Read` access and cannot modify or
delete anything in your OneNote.

## 1. Register an app in Azure (one-time, ~5 minutes, free)

1. Go to https://portal.azure.com → search **"App registrations"** →
   **New registration**.
2. Name it anything (e.g. "OneNote Exporter").
3. Under **Supported account types**, choose **"Accounts in any
   organizational directory and personal Microsoft accounts"**.
4. Leave Redirect URI blank for now → click **Register**.
5. On the app's **Overview** page, copy the **Application (client) ID** —
   you'll paste this into the script.
6. Go to **Authentication** (left sidebar) → **Add a platform** →
   **Mobile and desktop applications** → check the box for
   `https://login.microsoftonline.com/common/oauth2/nativeclient` →
   **Configure**.
7. Still on the Authentication page, scroll down and set **"Allow public
   client flows"** to **Yes** → **Save**.
8. Go to **API permissions** → **Add a permission** → **Microsoft Graph**
   → **Delegated permissions** → search for and add **Notes.Read** →
   **Add permissions**. (No admin consent needed for personal accounts.)

### Troubleshooting: "Selected user account does not exist in tenant 'Microsoft Services'"

This is a known quirk with personal Microsoft accounts (Outlook/Hotmail/
Live) and the Azure portal — not something you did wrong. Signing in
sometimes connects you to a generic system tenant called "Microsoft
Services" that has no real directory behind it, so nothing (including app
registration) works there.

Fix, in order of likelihood:

1. Open a **fresh private/incognito browser window** (make sure no other
   Microsoft account is signed in anywhere else in that session), go
   directly to `https://portal.azure.com`, and sign in with only your
   personal account. This resolves it for most people, since the issue is
   often SSO picking up a stale/wrong tenant context.
2. If that still fails, go to `https://azure.microsoft.com/en-us/free/`
   and go through the free sign-up flow. This forces Microsoft to
   provision a real default directory/tenant tied to your personal
   account, which is what's missing. No payment is required for this —
   the "$200 credit" trial offer is optional and can be skipped once your
   tenant/directory exists.
3. Go back to `portal.azure.com` and retry **App registrations**.

This is a one-time fix tied to how Microsoft provisions personal accounts;
once your directory exists, it won't come up again.

## 2. Install dependencies

```
pip install msal requests
```

(Python 3.8+ recommended.)

## 3. Provide the client ID

The script accepts the Application (client) ID from step 1.5 in any of
these ways (checked in this order):

**Option A — command line flag**
```
python export_onenote.py --client-id YOUR_CLIENT_ID
```

**Option B — environment variable**
```
export ONENOTE_CLIENT_ID=YOUR_CLIENT_ID
python export_onenote.py
```

**Option C — .env file**
```
echo "CLIENT_ID=YOUR_CLIENT_ID" > .env
python export_onenote.py
```
(`.env` is gitignored, so it won't get committed. Use `--env-file path/to/file`
to point at a different file.)

**Option D — edit the script**
Open `export_onenote.py` and set:
```python
CLIENT_ID = "YOUR_CLIENT_ID"
```

If none of these are set, the script exits with an error explaining how
to provide one — it won't silently run without a valid ID.

## 4. Run it

```
python export_onenote.py
```
(or `python export_onenote.py --client-id YOUR_CLIENT_ID` if you're using option A above)

A URL and a short code will be printed in the terminal (device code flow).
Visit the URL in any browser, enter the code, sign in with your personal
Microsoft account, and approve access. The script then walks every
notebook → section group → section → page and downloads everything.

## Output structure

```
onenote_export/
  Notebook Name/
    Section Name/
      Page Title.html
      resources/
        resource_0.jpg
        resource_1.png
```

Each page's HTML is self-contained — image/attachment links point at the
local `resources/` folder next to it, so pages can be opened directly in a
browser without needing your Microsoft account.

## Notes

- **Time:** for a few GB across several notebooks, expect this to take
  anywhere from 20 minutes to a couple of hours, depending on page/image
  count. Progress prints to the terminal as it goes.
- **Resuming:** safe to re-run if it errors out partway. A manifest file
  (`onenote_export/.manifest.json`) tracks which pages have already been
  exported and their last-modified timestamp — a re-run skips any page
  that hasn't changed since it was last saved, and only re-downloads pages
  that are new or have been edited since. Delete the manifest file to
  force a full re-export.
- **Rate limits:** the script pauses briefly between pages to stay well
  under Graph API throttling limits.
- **Retries:** every Graph request automatically retries on throttling
  (429), transient server errors (502/503/504), and network failures
  (timeouts, dropped connections) — up to 12 attempts per request, with
  exponential backoff (5s, 10s, 20s, ... capped at 5 minutes per wait,
  plus jitter). Graph's `Retry-After` header is honored when present. If
  a single request is still failing after an hour of total retrying, it
  gives up and the error propagates rather than retrying forever.
- This has not been tested against a live OneNote account by the person
  who wrote it — if you hit an error, the traceback printed in the
  terminal should point at the problem; check that `Notes.Read` was
  actually granted and that the client ID is correct first.

