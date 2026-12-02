# AR Health Monitor — build pipeline

Regenerates `../index.html` from the live A/R Google Sheet. Used by the monthly
scheduled task and by anyone doing a manual rebuild.

## Monthly (automated on the 3rd, or run by hand)
1. Export the A/R Google Sheet as .xlsx -> `build/AR.xlsx`
   (sheet id `1WGlmk0ov6le1LL4F4he-vYoF0IHvslAsp6p12Ts-g7c`)
2. `cd build && python3 build_dashboard.py AR.xlsx`
3. Commit `index.html` (and `ar_monitor.html`).

The script prints a one-line JSON summary (month, total AR, status, reds/yellows).

## What comes from where
- **Live Sheet (.xlsx):** every payer's AR + aging, CMS 1500 split (Workers Comp /
  Auto / Paper), practice trends, concentration, Total AR row. All exact.
- **reference/reference_data.json:** quarterly $/visit & collection charts, the Yield
  column, and AR-days history — the pieces sourced from WebPT Paid Claims / Charge
  reports, which aren't pullable headless. AR days for the newest month is carried
  forward from the last known daily charge rate.

## Refresh the reference file (quarterly / when new Paid Claims are processed)
Rebuild `reference/reference_data.json` from a full build that includes the new
quarterly Paid Claims + Provider Charge reports. Monthly runs don't need this.

## Locked methodology
Status = each payer vs its own Jan-2025+ avg % over 90 (green <=3, yellow 3-8,
red >8 pt, or >5 over-180); $10K floor. Network Health excluded. Tabs labeled by
run date, displayed as the represented (prior) month; newest tab = current.
