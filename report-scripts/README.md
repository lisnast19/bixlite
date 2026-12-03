# Report scripts (versioned copies)

The app runs report scripts from `~/Desktop/report-scripts` (Mac) and `/opt/ghaf-app/Desktop/report-scripts` (server),
where they sit beside other scripts they import (monthly_pack.py, quarterly_report_generator.py, ...).
This folder is the version-controlled source for the four the app depends on, plus `chart_fix.py` which they import:

- half_yearly_report_generator.py — the reference Claim Cycle V2 calculation (Denied = Final Rejection + Resub Rejected)
- report_with_charts.py
- clinician_ledger.py
- receiver_workbooks.py
- quarterly_report_generator.py

Edit here, commit, then copy to the run folders: `deploy/sync_report_scripts.sh` (Mac) / `--server`.
`backend/tests/test_denial_matches_report.py` checks the Dashboard against half_yearly_report_generator.py.
