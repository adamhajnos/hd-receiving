#!/bin/sh
# Usage: ./sandbox.sh  -- builds the practice copy of Backstage from the CURRENT working backstage-classic.html and publishes it to /sandbox/.
# It runs the real screens against a fake in-browser server (see sandbox-shim.js). It cannot write to the sheet or Square.
set -e
cd "$(dirname "$0")"
wt=$(mktemp -d); out=$(mktemp)
python3 - "$out" <<'PY'
import sys,re
s=open('backstage-classic.html').read(); shim=open('sandbox-shim.js').read()
s=re.sub(r"const BUILD='r[0-9]*'","const BUILD='sandbox'",s)
s=s.replace('<head>','<head>\n<script>\n'+shim+'\n</script>',1)
s=s.replace('<title>HD Backstage','<title>SANDBOX HD Backstage',1)
open(sys.argv[1],'w').write(s)
PY
git fetch -q origin main
git worktree add -q "$wt" origin/main --detach
mkdir -p "$wt/sandbox"
cp "$out" "$wt/sandbox/index.html"
for f in apple-touch-icon.png icon-512.png; do cp "$f" "$wt/sandbox/$f"; done
cd "$wt"; git add -A sandbox
if git diff --cached --quiet; then echo "sandbox already up to date"; else git commit -q -m "Sandbox build" && git push -q origin HEAD:main && echo "sandbox published"; fi
cd - >/dev/null; git worktree remove --force "$wt"; rm -f "$out"
