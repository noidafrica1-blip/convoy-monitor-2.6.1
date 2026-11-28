# CONVOY MONITOR — ETA Logistics & Security Ltd

**Version:** 2.2 — fleet Excel import build  
**Application:** Python 3.11+ / Streamlit / SQLite pilot

A multi-user Streamlit application for registered-fleet management, convoy/GPS monitoring, checkpoint milestones, fuel-report imports, monthly odometer tracking and per-truck commercial revenue.

## Version 2.2 additions

- Bulk Fleet Master upload from Excel `.xlsx` workbooks, with an in-app downloadable template and preview before import.
- Fleet records now support truck registration, trailer registration, fleet number, make/model, chassis number, default driver, carrying capacity, status and notes.
- Duplicate registrations inside an uploaded workbook are rejected before import. Invalid capacities and fleet statuses are also validated before database writes.
- Existing registrations are updated by matching truck registration; new registrations are added. Convoy formation continues to offer only registered trucks marked AVAILABLE.
- Fixed the duplicate CONVOY MONITOR heading: the login/setup page shows its heading before authentication and the signed-in application shows it once.

## Corrections in this build

- Commercial revenue entry is restricted to registered trucks actually assigned to the selected convoy. A truck from another convoy can no longer be selected accidentally.
- Fuel imports validate three-letter currency codes and reject blank/invalid registrations more reliably.
- Duplicate fuel references are checked per truck, so an identical reference on a different truck does not incorrectly suppress that truck's transaction.
- The monthly performance dashboard includes trucks with fuel or revenue data even when an odometer reading is missing. Kilometre ratios remain blank rather than hiding those trucks.
- Dashboard currency totals display **N/A** when no applicable exchange rate exists instead of presenting an apparent zero.
- Administrators can maintain dated USD conversion rates for any three-letter currency, not only ZMW.
- Old/stale stationary GPS history no longer automatically marks a convoy as currently parked; the live truck status is used for that determination.

## Included features

- Individual Administrator, Controller and Viewer accounts.
- Registered fleet with a default carrying capacity of **35 tonnes** per truck.
- Convoy creation restricted to registered trucks marked AVAILABLE; active assignments are checked to prevent a truck being assigned to two active convoys.
- Per-truck commercial details: loading point, destination, actual loaded tonnes, transport rate per tonne, currency and payment terms.
- Revenue calculated as actual loaded tonnes × transport rate per tonne.
- GPS CSV ingestion, saved GPS history, convoy separation status and stale/missing GPS warnings.
- Configurable geofences for loading, Kazungula, GRB and offloading. GPS geofence entry/exit can record arrival/departure; crossing must be confirmed by an operator.
- Fuel report staging and validation for CSV, XLSX and extractable-table PDFs, with column mapping and registered-truck matching.
- Duplicate fuel transaction checks and approval/commit step.
- Monthly opening/closing odometer readings and optional GPS kilometre comparison.
- Dated administrator-maintained exchange rates.
- Monthly fuel, kilometres and revenue analysis, plus Excel/PDF downloads and audit records.

## Run locally on Windows

1. Install **Python 3.11 or newer**.
2. Extract the ZIP into a folder.
3. Double-click `START_HERE_WINDOWS.bat`, or run these commands in PowerShell from the extracted folder:

```powershell
py -3.11 -m venv .venv
.\.venv\Scripts\Activate.ps1
py -m pip install --upgrade pip
py -m pip install -r requirements.txt
py -m streamlit run convoy_monitor.py
```

4. Open the local URL printed by Streamlit (normally `http://localhost:8501`).
5. On first launch, create the first Administrator account. Use a strong password of at least 10 characters.
6. Open **Fuel Management → Registered fleet & capacity**. Download the fleet Excel template, fill in your registered trucks, then upload the `.xlsx` file and review the preview before confirming import. You can also add or update one truck manually.
7. Check that each truck has the correct status. Only **AVAILABLE** trucks appear in convoy formation; set trucks under repair to **MAINTENANCE** and trucks removed from service to **INACTIVE**.
8. Create convoys using registered AVAILABLE trucks only.
9. Enter the commercial details for each truck assigned to the selected convoy.
10. Upload a fuel report, map its source columns, validate and approve the staged records.
11. Enter monthly odometer readings and configure dated exchange rates before relying on converted financial totals.

## Deploy using GitHub and Streamlit Community Cloud

1. Create a GitHub repository for this application.
2. Extract this ZIP and upload the **contents** of the extracted folder to the repository root. Do not upload the ZIP as the only repository file.
3. In Streamlit Community Cloud, create a new app and select the repository, branch and `convoy_monitor.py` as the main file.
4. Deploy. The cloud service installs packages from `requirements.txt`.
5. Complete the first Administrator setup after the app opens.

**Important:** the default database is SQLite (`convoy_monitor.db`). Many hosted app filesystems are ephemeral, so data can be lost when an app restarts or redeploys. This ZIP is suitable for local testing and a controlled pilot, not a production multi-instance deployment. Before using live operational/financial data in a hosted environment, migrate the database to PostgreSQL and use persistent private storage, backups and a tested restore process. Do not run multiple app replicas against one SQLite database file.

## Sample files

- `sample_gps_upload.csv` — GPS ingestion example.
- `sample_fuel_upload.csv` — fuel report example for column mapping.
- `sample_odometer_template.csv` — monthly odometer example.

The sample truck registrations and convoy references are placeholders. Register the actual fleet before operational use.

## Access roles

- **Administrator:** first account; user management, fleet, operational and financial settings.
- **Controller:** convoy/fleet operational entry, commercial records and fuel/odometer submissions.
- **Viewer:** read-only access.

Use individual accounts and do not share credentials.

## Financial calculation rules and interpretation

- Fuel records represent **fuel issued**, not verified fuel consumed. Without tank opening/closing balances, litres per 100 km and km/litre are indicative fuel-issued-per-kilometre measures, not verified consumption.
- Revenue = actual loaded tonnes × transport rate per tonne.
- Revenue after fuel is **not net profit**. Driver allowances, maintenance, tyres, insurance, tolls, border costs and administration must be captured before actual operating profit can be calculated.
- Fuel cost is converted to USD only when a dated exchange rate exists for its currency. Missing rates are shown as unavailable, not silently assumed to be zero.
- Monthly fuel is grouped by transaction month and odometer readings by reporting month. Monthly fuel is not automatically allocated to individual trips. Convoy-level fuel profitability requires reliable convoy references in the source transactions.
- Commercial revenue is grouped by the date the commercial record is saved. Enter commercial records promptly and consistently for month-on-month reporting.

## Production-readiness requirements

This is a **corrected pilot/developer handoff**, not a certified production system. Before scaling to a 250-truck fleet or 25–50 simultaneous users:

1. Migrate SQLite schema/data to PostgreSQL using proper database migrations.
2. Move uploaded source files and generated backups to private object storage.
3. Add TLS/reverse proxy, secrets management, rate limiting and an independent security review.
4. Add automated daily backups and off-site copies; test restoration.
5. Load-test realistic GPS update frequency and concurrent users.
6. Test authorization boundaries, duplicate imports, FX conversion, audit integrity and recovery.
7. Connect and test the actual GPS vendor API. The provider API is **not connected** in this build; vendor documentation, credentials, device identifiers and webhook/polling requirements are required.
8. Confirm finance rules and report layouts with management before using the outputs for accounting decisions.

## Data storage

By default, SQLite data is stored in `convoy_monitor.db` in the working directory. Set `CONVOY_DB_PATH` to a persistent path on the server. Back up the database while the app is stopped or use a SQLite-aware backup process; do not copy a live WAL database file alone.

## Known limitations

- PDF import is table extraction only. Image/scanned PDFs and irregular layouts must be converted to Excel/CSV first.
- Missing FX, odometer, fuel or commercial data results in incomplete metrics. Blank values must not be interpreted as zero.
- Detailed operating expenses and actual net profit are not yet implemented.
- PDF report export is a basic tabular export, not a statutory accounting statement.


## Live GPS map and convoy cards (Version 2.3)

The monitoring dashboard now displays a map of the latest GPS positions for trucks assigned to active convoys. Truck markers are colour-coded by monitoring status and provide a hover/click tooltip with truck registration, convoy ID, status, speed and GPS age. Convoy status cards are displayed directly below the map.

**GPS freshness:** The map plots the most recent GPS fix saved in the database. CSV uploads update positions only when a new file is uploaded. Continuous live tracking requires a configured GPS provider/API integration or an automatic feed that supplies new positions. A map marker does not mean the truck is currently moving or that the position is real-time; check the GPS timestamp and stale-GPS status.

## Version 2.4 navigation
The application now has three separate views in the left navigation:

1. **Convoy Dashboard** — create/manage active convoys and review standing convoy cards. Each card includes the convoy's client, commodity, lead truck, assigned fleet, maximum separation, rule breaches, warning counts, missing GPS count, and an expandable truck-level status table.
2. **Live GPS Tracking** — a dedicated map for viewing the latest reported coordinates of trucks assigned to active convoys. Select a map marker to inspect its truck, convoy, status, speed, and GPS age. Use the sidebar refresh control to reload saved GPS positions.
3. **Operations & Reports** — checkpoint milestones, geofence settings, truck search, monitoring detail, transit reports, and offloaded history.

The Convoy Dashboard is a separate status view and does not display the map. Its rule checks use the latest GPS records stored by the application. CSV uploads update positions only when new files are uploaded. Continuous automatic GPS updates require a working integration with the fleet's GPS tracking provider, including API credentials and the provider's API documentation. A green card means no breach was detected in the latest available records; it is not proof of continuous compliance between GPS updates.


## Version 2.5 — Fleet Performance and Tour Numbers

The navigation includes a dedicated **Fleet Performance** page. Create one unique **Tour Number** for each truck movement. A truck registration remains one fleet asset; each new journey is a separate Tour Number (for example, `TOUR-2026-001`, then `TOUR-2026-002`). Register the tour against its convoy and truck, with start/end time, maximum registered truck capacity, actual loaded tonnes, rate per tonne and currency.

### How to allocate GPS distance and fuel to a Tour Number

- GPS upload rows must carry the exact Tour Number in the existing `tour_no` column. The dashboard sums the distance between consecutive GPS coordinates for the same registration and Tour Number. At least two GPS fixes are needed to calculate distance.
- When importing fuel reports, map the source's Tour Number column to **Tour No**. Fuel transactions must be approved and carry the same truck registration and Tour Number to be allocated to that tour. If the source report does not contain Tour Number, it can be left blank, but that fuel will not be included in the tour-specific comparison.
- Tour revenue at maximum capacity = registered truck capacity (tonnes) × agreed rate per tonne. Actual trip revenue = actual loaded tonnes × rate per tonne. Both are shown so management can compare the maximum-capacity benchmark with the actual load.
- Revenue after fuel = actual trip revenue minus allocated fuel cost, converted only where a dated exchange rate is available. It is not net profit because other trip costs are not yet deducted.
- The dashboard highlights the individual Tour Number with the highest GPS distance and the highest litres issued. It does not simply rank trucks across unrelated trips.

**Data interpretation:** fuel issued is not necessarily fuel consumed. L/100 km is an issued-fuel efficiency indicator and depends on complete fuel allocation to the Tour Number. For a reliable comparison, ensure GPS data, fuel records and Tour Numbers use consistent truck registrations and accurate timestamps.
\n\n### Visual theme (v2.5.1)\nThe application uses a consistent theme across Convoy Dashboard, Live GPS Tracking, Fleet Performance and Operations & Reports: dark navy navigation and headings; white cards on light-grey backgrounds; green compliant/completed states; orange warnings; and red breaches/critical alerts. Styling is defined in `.streamlit/config.toml` and the shared CSS in `convoy_monitor.py`.\n