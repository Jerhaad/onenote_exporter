#!/usr/bin/env bash
# Keeps relaunching export_onenote.py until a full run completes with no
# outstanding failures, so a crash, an exhausted retry budget, or a killed
# process doesn't require someone to notice and manually restart it.
# Safe to interrupt and re-run: export_onenote.py's own manifest-based
# resume + persisted token cache mean each relaunch picks up where the
# last one left off.
set -uo pipefail
cd "$(dirname "$0")"

MAX_ATTEMPTS=50
COOLDOWN=60
ATTEMPT_LOG=run_attempt.log

for attempt in $(seq 1 "$MAX_ATTEMPTS"); do
    echo "=== supervisor: launch attempt $attempt/$MAX_ATTEMPTS ($(date -u +%FT%TZ)) ==="
    : > "$ATTEMPT_LOG"
    python3 -u export_onenote.py > "$ATTEMPT_LOG" 2>&1
    status=$?
    cat "$ATTEMPT_LOG"
    echo "=== supervisor: export_onenote.py exited with status $status ==="

    if [ "$status" -eq 0 ] && ! grep -q "item(s) failed" "$ATTEMPT_LOG"; then
        echo "=== supervisor: run completed with no failures. Done. ==="
        exit 0
    fi

    echo "=== supervisor: incomplete (status=$status); retrying after ${COOLDOWN}s ==="
    sleep "$COOLDOWN"
done

echo "=== supervisor: exhausted $MAX_ATTEMPTS attempts without a clean completion ==="
exit 1
