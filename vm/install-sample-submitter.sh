#!/bin/bash
# Installs (or updates) the trade-sample submitter on the redbird-sync VM.
# Run from your Mac:
#   gcloud compute ssh redbird-sync --project=redbird-crm --zone=us-west1-a \
#     --command='curl -fsSL https://raw.githubusercontent.com/JoshRuhlman-creator/redbird-crm/main/vm/install-sample-submitter.sh | bash'
#
# 1. downloads vm/sample-submitter.js into /opt/redbird-sync (next to download.js,
#    load-env.js, .env and credentials.json, which it uses)
# 2. does a dry run: logs in to Cultivera, finds each queued store, builds nothing
# 3. adds an hourly cron line (:20 past) that runs it; output goes to logs/sample-submitter.log
set -e
BRANCH="${BRANCH:-main}"
DIR=/opt/redbird-sync
cd "$DIR"
curl -fsSL "https://raw.githubusercontent.com/JoshRuhlman-creator/redbird-crm/$BRANCH/vm/sample-submitter.js" -o sample-submitter.js.new
node -c sample-submitter.js.new
mv sample-submitter.js.new sample-submitter.js
mkdir -p logs
for f in load-env.js .env credentials.json; do [ -f "$f" ] || { echo "MISSING $DIR/$f: the order sync setup is needed first"; exit 1; }; done
grep -q '^CULTIVERA_USER=' .env || { echo "MISSING CULTIVERA_USER in .env"; exit 1; }

NODE="$(command -v node)"
echo "== dry run =="
HEADLESS=true "$NODE" sample-submitter.js --dry-run

LINE="20 * * * * cd $DIR && HEADLESS=true $NODE sample-submitter.js >> logs/sample-submitter.log 2>&1; find $DIR/logs -name 'sample-error-*.png' -mtime +14 -delete"
( crontab -l 2>/dev/null | grep -v 'sample-submitter.js' ; echo "$LINE" ) | crontab -
echo "== installed: runs hourly at :20. Log: $DIR/logs/sample-submitter.log =="
crontab -l | grep sample-submitter
