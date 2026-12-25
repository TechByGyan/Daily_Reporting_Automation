# Daily Reporting

Turns each day's raw ad unit export into a finished day sheet in one Excel workbook.

    input/    put the raw data here, one or more files per day (CSV or Excel)
    output/   DailyReporting.xlsx: every day is a new tab in this one workbook

## First time on a new PC

1. Install Python 3.9 or newer from python.org and tick **Add python.exe to PATH**.
2. Download or clone this repo.
3. Double-click `run_report.bat`. The first run needs internet to install one package (openpyxl).
   It should say that 24th Dec is already in the workbook.

## Every day

1. Put the day's export in `input`. Columns needed: Ad Unit, Requests, Impressions, Revenue. eCPM and Supp_id are used
   if present. The day comes from the Date column, or from a file name like `25_Dec_Raw_data.csv`.
   If the `MB_ACX` units come in a separate file, put it there too **before** running. Files for the same day are joined.
2. Close `DailyReporting.xlsx`.
3. Double-click `run_report.bat`. Every day in `input` that has no tab yet is added, and `Trend` is updated.
4. Open the workbook and review the blue and dark orange "% Supp" cells. Hover over one to see why it was chosen.
   Your corrections are used for the following days.

Days that already have a tab are never changed. To rebuild one, losing the edits on its tab:
`python daily_report.py input/25_Dec_Raw_data.csv --replace` (one file only).

## Settings (yellow cells in the workbook)

| Sheet | What it controls |
|---|---|
| `Rules` | Revenue share, fixed eCPM, "% Supp" on or off, smallest revenue to include, warning levels, margin range, Supp_id corrections |
| `Fee and Referral` | MB/ATS/VTZ fee and Ref for each publisher |
| `eCPM Ranges` | Final publisher eCPM range |
| `Fill Rate Ranges` | Pub Fill Rate range; only rows set to YES are used |
| `Color Guide` | What every colour means |

Changes apply to days added afterwards.

## How "% Supp" is chosen

1. Similar requests to last time (within 1.5x): the ad unit's last values. Otherwise: its values from the day with the closest requests.
2. Then adjusted, in steps of 5, to stay inside the fill rate, eCPM and margin ranges.
3. New ad units start at 0. The margin range still applies to them.

## Good to know

- Every run that changes the workbook first saves a copy in `backups` (only on that PC, not in the repo).
- The workbook contains revenue data, so keep the repo **private**.
- Run it on one PC at a time. Git can't merge two edited copies of an Excel file.
