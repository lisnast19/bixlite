#!/bin/zsh
# Copy the versioned report scripts to where the app runs them. Usage: deploy/sync_report_scripts.sh [--server]
set -e
SRC=${0:A:h}/../report-scripts
FILES=(half_yearly_report_generator.py quarterly_report_generator.py report_with_charts.py clinician_ledger.py receiver_workbooks.py chart_fix.py)
if [[ $1 == --server ]]; then
  tar czf /tmp/rs.tgz -C $SRC $FILES
  scp -q -i ~/.ssh/oracle_riayati /tmp/rs.tgz opc@129.151.152.41:/tmp/rs.tgz
  ssh -i ~/.ssh/oracle_riayati opc@129.151.152.41 'sudo bash -c "D=/opt/ghaf-app/Desktop/report-scripts; O=\$(stat -c %U \$D/half_yearly_report_generator.py); mkdir -p \$D/bak_\$(date +%Y%m%d); cp -a \$D/*.py \$D/bak_\$(date +%Y%m%d)/; tar xzf /tmp/rs.tgz -C \$D --no-same-owner; chown \$O: \$D/*.py; echo synced"'
else
  for f in $FILES; do cmp -s $SRC/$f ~/Desktop/report-scripts/$f || { cp ~/Desktop/report-scripts/$f ~/Desktop/report-scripts/${f:r}_backup_$(date +%Y%m%d).py 2>/dev/null; cp $SRC/$f ~/Desktop/report-scripts/$f; echo "updated $f"; }; done
fi
