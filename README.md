# RootIQ Fulfillment Reporting — Enterprise Pilot Edition (v2)

A decision-support prototype for internal evaluation. The default experience contains 1,200 generated fictional records, including fictional carton/tracking IDs. No company exports, credentials, or PKMS connection are included. Internal rule configuration is intended for authorized workplace evaluation, not public commercial distribution.

## Launch locally (Windows)
1. Extract the ZIP into a new folder, open that folder in VS Code and open a PowerShell terminal.
2. Create a virtual environment: `py -m venv .venv`
3. Install dependencies: `.venv\Scripts\python.exe -m pip install -r requirements.txt`
4. Start: `.venv\Scripts\python.exe -m streamlit run app.py`
5. Open the local address displayed in the terminal. Demo mode opens automatically. Use the sidebar to adjust thresholds or date, filter reports, and download Excel files.

For other OSes, use `python3 -m venv .venv` and `.venv/bin/python -m pip install -r requirements.txt`, then `.venv/bin/python -m streamlit run app.py`.

## Authorized pilot uploads
Uploads are disabled by default. After explicit company approval, in an approved local environment only, set `$env:ROOTIQ_ENABLE_APPROVED_UPLOADS = "1"` in PowerShell before starting the application. On macOS/Linux: `export ROOTIQ_ENABLE_APPROVED_UPLOADS=1`. This flag is **not authentication**. The local server binds to loopback by default. Do not expose it to a public network or use real exports on public hosting.

For a shared workplace deployment, ask company IT to provide an approved internal host, access restrictions/SSO, HTTPS, retention policy, and security review before permitting real uploads. This package does not implement those controls. Do not change the binding or publish the source, rule configuration, or company data without permission. A synthetic demonstration via screen sharing does not require a shared server.

## Default rules
- Canada: ship via CAA, CAB or FWL; other nonblank codes USA; blank Unknown.
- Aging: order age >7 calendar days.
- Reprocess: nonzero status and at least 48 elapsed hours; date-only fields use at least two calendar days as a proxy. Threshold may be adjusted; calendar proxy rounds up hours to complete calendar days.
- Upgrade: EDD yesterday, today or tomorrow. Exclude PHROTP/PHROT 5C OR territory 1. Missing/invalid eligibility data is held from upgrades and flagged for review.
- Adjustable thresholds take effect immediately and are included in report context. Exclusions, country mapping and action priorities remain fixed to current requirements.
- Dataset snapshot: latest valid modification timestamp, fallback order date, with manual override. This is an inferred snapshot, not guaranteed extraction time.
- Aging first, then reprocess then upgrade. Membership can overlap. Counts are distinct cartons, not customer orders; units sum input quantities. Investigate duplicates, date errors and other validation issues before acting.

## Reports
KPIs and two charts, grouped by country and order type. The summary includes carton/unit totals and no row-count columns. Details contain the agreed 12 columns, including tracking and territory. Audit sheets retain validation flags and original fields. Demo export filenames and headers identify DEMO. Session history is voluntary, aggregate-only and not persistent. Downloads occur only when requested.

## Manager demonstration (about 5 minutes)
- Explain the time spent manually filtering a PKMS extract.
- Open the synthetic dashboard and highlight the inferred snapshot date and exception counts.
- Investigate aging first, open the reprocess and upgrade queues and demonstrate the exclusions.
- Review missing eligibility in the validation queue, then download the formatted summary.
- Explain that this is decision support, not live WMS integration, and propose a controlled pilot.

## Acceptance checklist
- Compare generated exception counts and sample selected cartons with the manual process.
- Verify date boundaries, territory/release exclusions, and data validation.
- Record baseline manual time and time using RootIQ on the same approved dataset.
- Ask pilot users about usability, report accuracy and time savings.
- Obtain IT/data-owner review before hosted use or operational data processing.

## Tests
Run `python -m unittest test_engine.py test_pilot.py`. The live Streamlit UI should also be smoke-tested on the target device; this project is not production-certified.
