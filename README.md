# Kainai Forage · Operations Hub

One link for the plants: https://wildemetalworks-lab.github.io/Kainai-product-finder/

| Page | Path | Who |
|---|---|---|
| Product Finder | `finder/` | Loader operators: type a lot number, get shed, bay, bale count and whether it needs shuffling. Printable A–Z index. |
| Daily Equipment Check | `checklist/` | Forklift and loader pre-shift check. Submits to the Google Sheet through the Apps Script endpoint. |
| Maintenance | `maintenance/` | Availability, MTBF, MTTR, downtime by area, event log and monthly reports for both plants, from the KPI Dashboard workbook. |
| Downtime Event Report | `events/?plant=new` / `?plant=old` | Phone version of the paper event report. Gives a summary to share or print and a row to paste into the KPI workbook's Data tab. Reports stay on the phone that filled them in. |
| Production Dashboard | `dashboard/` | Supervisors and managers. Password lock can be switched on or off at build time (currently off). |

The Production Dashboard's numbers are encrypted in the page (AES-256-GCM, key from the password with PBKDF2-SHA256). Without the password the page only shows a lock screen. The password is not stored in this repo.

All pages are snapshots, rebuilt and pushed here when the shed map or plant report is updated.
