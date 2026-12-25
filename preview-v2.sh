#!/bin/sh
# Usage: ./preview-v2.sh  -- publishes the CURRENT working copy of v2/ to /v2-preview/ so it can be looked at before a release.
# Live /v2/ is untouched. It uses the REAL sheet and the same iPad storage, so do not tap Log/Finish/Send on it.
set -e
cd "$(dirname "$0")"
src="$PWD/v2"; wt=$(mktemp -d)
git fetch -q origin main
git worktree add -q "$wt" origin/main --detach
mkdir -p "$wt/v2-preview"
sed -e "s|<body\([^>]*\)>|<body\1><div style=\"position:fixed;top:0;left:0;right:0;z-index:99999;background:#FF6B1A;color:#fff;font:700 13px/22px sans-serif;text-align:center;letter-spacing:.06em;pointer-events:none\">PREVIEW · REAL DATA · NOT LIVE</div>|" "$src/index.html" > "$wt/v2-preview/index.html"
cp "$src/training.js" "$src/manifest.webmanifest" "$wt/v2-preview/"
cd "$wt"; git add -A v2-preview
if git diff --cached --quiet; then echo "v2 preview already up to date"; else git commit -q -m "Preview build (v2)" && git -c push.negotiate=true push -q origin HEAD:main && echo "v2 preview published"; fi
cd - >/dev/null; git worktree remove --force "$wt"
