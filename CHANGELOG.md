# Changelog

## 2.1 — 28 November 2026

- Restricted commercial revenue entry to trucks assigned to the selected convoy.
- Strengthened fuel import registration and currency validation.
- Scoped fuel reference duplicate detection to the truck registration.
- Included fuel/revenue-only trucks in monthly performance reporting even without odometer entries.
- Added historical month selection from odometer, fuel and commercial records.
- Prevented missing exchange rates from appearing as zero-valued USD totals.
- Expanded administrator FX maintenance to all three-letter currency codes.
- Prevented stale stationary history from overriding current GPS status in convoy-level parked classification.
- Corrected the Windows launcher to use the activated virtual environment's Python executable.
- Added GitHub/Streamlit deployment notes, a Procfile, Python version hint and Git ignore rules.

## Important

The code compiles and the included helper/database smoke checks pass. A full interactive Streamlit browser session could not be launched in the build environment because Streamlit is not installed there and package-network access is unavailable. Install the dependencies from `requirements.txt` before running the application.


## 2.2 — Fleet Master Excel Upload
- Added bulk fleet import/update from Excel `.xlsx` with a downloadable template and preview.
- Added trailer registration, fleet number, make/model, chassis number and notes to fleet records, with safe SQLite schema extension for existing installations.
- Added workbook duplicate checks and validation of capacity and fleet status before import.
- Kept convoy selection restricted to registered AVAILABLE trucks.
- Fixed duplicate CONVOY MONITOR title display between login and authenticated screens.


## Version 2.3 — Live GPS map and convoy cards
- Added a fleet map for the latest GPS positions of trucks assigned to active convoys.
- Added status-coloured, selectable truck markers with registration, convoy, speed and GPS-age details.
- Positioned the convoy status cards immediately below the map.
- Removed the previous duplicate basic map from the lower truck-detail section.
- Clarified that continuous live tracking requires a GPS provider API or automatic data feed; uploaded CSV data is only as current as its last upload.

## Version 2.4 — Separate Convoy Dashboard and Live GPS Tracking
- Added a left-navigation choice between Convoy Dashboard, Live GPS Tracking, and Operations & Reports.
- Separated the standing convoy-status cards from the GPS map so users can review convoy compliance without the map occupying the dashboard.
- Expanded each convoy card with client, commodity, lead truck, assigned truck count, furthest separation, rule-breach count, warning count, and missing-GPS count.
- Added an expandable truck-by-truck table showing truck/trailer registration, driver, vehicle description, monitoring status, distance from lead, speed, GPS age, stationary duration, and last GPS timestamp.
- Prioritised a detected separation breach over parked/stationary status in the overall convoy card classification.
- Kept the GPS map on its own page with marker tooltips and a refresh action in the sidebar.
- Clarified that dashboard rule checks are based on the latest GPS records received; true continuous live tracking still requires a configured GPS-provider API/feed.


## Version 2.5 — Tour-based fleet performance

- Added a dedicated Fleet Performance dashboard alongside Convoy Dashboard and Live GPS Tracking.
- Added unique Tour Numbers so one truck can complete multiple trips without creating duplicate fleet records.
- Added tour registration with convoy, truck, start/end time, maximum registered capacity, actual loaded tonnes, rate per tonne and currency.
- GPS distance is calculated from consecutive GPS fixes for the same truck and Tour Number.
- Fuel imports can map a Tour Number, allowing approved fuel issues to be allocated to the correct truck tour.
- Dashboard reports GPS kilometres, fuel litres, litres per 100 km, capacity-based revenue, actual loaded revenue and revenue after fuel where currency conversion is available.
- Highlights the truck/tour with the highest GPS kilometres and the highest fuel litres issued.
- Fuel issue is not necessarily fuel consumed; revenue after fuel is a contribution measure, not net profit.
\n\n## Version 2.5.1 — Consistent ETA design system\n- Applied dark navy styling to the navigation sidebar and application headings.\n- Standardised light-grey page backgrounds, white KPI/data cards, typography, borders, spacing and rounded corners.\n- Standardised semantic status colours: green for compliant/completed, orange for warnings, red for breaches/critical alerts.\n- Added responsive spacing rules for smaller screens.\n
\n## Version 2.6.0 — Expanded operational navigation
- Added eight navigation sections: Main Dashboard, Create Convoy, Convoy Monitoring, Live GPS Tracking, Fleet Management, Fuel Management, Fleet Performance, and Reports & Analytics.
- Added a fleet/operations KPI landing dashboard.
- Added active convoy editing for client, commodity, truck assignments and reference truck.
- Enforced the operational convoy size of 3–5 trucks.
- Preserved existing GPS, fuel, fleet, tour, reporting, audit and geofence workflows.
