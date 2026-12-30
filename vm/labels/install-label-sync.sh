#!/bin/bash
# Installs (or updates) the label sync on the redbird-sync VM. It only reads Cultivera.
#   gcloud compute ssh redbird-sync --project=redbird-crm --zone=us-west1-a \
#     --command='curl -fsSL https://raw.githubusercontent.com/JoshRuhlman-creator/redbird-crm/main/vm/labels/install-label-sync.sh | bash'
set -e
BRANCH="${BRANCH:-main}"; DIR=/opt/redbird-sync; SRC="https://raw.githubusercontent.com/JoshRuhlman-creator/redbird-crm/$BRANCH/vm/labels"
cd "$DIR"
for f in load-env.js .env credentials.json; do [ -f "$f" ] || { echo "MISSING $DIR/$f: the order sync setup is needed first"; exit 1; }; done
command -v pdftotext >/dev/null || sudo apt-get install -y poppler-utils
for f in label-rows.js xlsx-lite.js label-core.js label-sync.js; do curl -fsSL "$SRC/$f" -o "new-$f"; node -c "new-$f"; done
for f in label-rows.js xlsx-lite.js label-core.js label-sync.js; do mv "new-$f" "$f"; done
mkdir -p logs; NODE="$(command -v node)"
echo "Lab PDF folder must be shared (Viewer) with: $("$NODE" -p "require('./credentials.json').client_email")"
echo "== dry run, writes nothing =="; HEADLESS=true "$NODE" label-sync.js --dry-run
( crontab -l 2>/dev/null | grep -v 'label-sync.js' || true
  echo "* * * * * cd $DIR && HEADLESS=true $NODE label-sync.js --if-asked >> logs/label-sync.log 2>&1"
  echo "7 * * * * cd $DIR && HEADLESS=true $NODE label-sync.js >> logs/label-sync.log 2>&1" ) | crontab -
echo "== installed: hourly at :07, and within a minute of a Refresh labels click =="
