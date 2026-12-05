# Family Huddle

A wall dashboard for a family calendar, meal plan, school lunch, notes and family rules.
The page is a static site (GitHub Pages); all data lives in a private Google Sheet and
Google Calendar, read through a Google Apps Script web app.

## What's here

| Path | What it is |
|---|---|
| `index.html`, `manifest.json`, `icon-*.png` | The dashboard page served by GitHub Pages (installable as an app). |
| `apps-script/Code.gs` | The Apps Script that reads the Sheet and calendars and serves JSON. |
| `apps-script/Dashboard.html` | Same dashboard, served by Apps Script itself when "Dashboard site" is left blank. |
| `apps-script/appsscript.json` | Apps Script manifest with the narrowed permissions. |

No personal data or keys are stored in this repository. The access key lives only in the
Sheet's Settings tab; the dashboard link (`#api=…&key=…`) should be kept private.

## Permissions the script asks for

- This one spreadsheet (`spreadsheets.currentonly`)
- Calendars, read-only (`calendar.readonly`)
- A weekly trigger that adds rows to the Daily Plan tab (`script.scriptapp`)

The school menu (MealViewer) and weather (Open-Meteo) are loaded by the dashboard page in the
browser, so the script never contacts services outside Google.
