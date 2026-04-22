# HLI Project GHG Calcs v6.3.1 (Render Web App)

This is a Render-ready web app for processing HLI project data workbooks and generating a GHG-ready Excel output.

## What v6.3.1 changes
- Replaces brittle alias-heavy behavior with broader location normalization and text simplification.
- Improves rail proxy selection by snapping smaller nearby places to major hubs where appropriate.
- Adds multi-method rail sanity logic that compares corridor, road-proxy, and modeled estimates and rejects outliers.
- Keeps outputs simple and reviewable with `Pass` or `Fallback Used` QA flags only.
- Continues to preserve user-provided distances and write all output distances in miles.

## Current estimation hierarchy
- **Road:** OSRM route API first, then calibrated modeled fallback.
- **Rail:** corridor / hub routing, plus road-proxy and modeled reference estimates, with consensus-based sanity selection.
- **Sea:** port proxy logic and maritime route package where available, then modeled fallback.
- **Inland Water:** ICW corridor logic where applicable, then modeled fallback.

## Deploy on Render
1. Create a new GitHub repo.
2. Upload all files in this folder except `__pycache__`.
3. In Render, create a new Blueprint or Web Service from the repo.
4. Render will read `render.yaml` automatically.
5. Open the deployed URL and use the web app.

## Notes
- The template workbook is expected to contain a sheet named `Project Data and GHG Calcs`.
- The output workbook formulas continue to use default vehicle types or industry averages where needed.
- Review rows marked with `Fallback Used` before final use.
