"""
Symphony Prod -> Excel Job Report generator
=============================================
Pulls the job list from Symphony's REST API for a given date range and
writes it into the Job List sheet of the report template, so the
Activity Type column and Summary sheet (AXG/AXS Start/Stop counts + Total)
recalculate automatically when the workbook is opened in Excel.

BEFORE RUNNING - fill in the 3 sections marked "ADJUST THIS":
  1. CONFIG        - your real base URL + auth
  2. call_symphony  - the real endpoint path + query params, from your
                       Symphony API docs / Swagger
  3. FIELD_MAP      - the real JSON key names Symphony returns, once
                       you've seen one live response (see 'Dry run' below)

Usage:
    python symphony_report.py --start 2026-08-01 --end 2026-08-31 --out august_report.xlsx
    python symphony_report.py --last-month --out report.xlsx
    python symphony_report.py --start 2026-10-01 --end 2026-10-31 --out october_report.xlsx
"""

import argparse
import calendar
import datetime as dt
import os
import sys

import requests
import openpyxl

# ----------------------------------------------------------------------
# 1. CONFIG - ADJUST THIS
# ----------------------------------------------------------------------
BASE_URL = os.environ.get("SYMPHONY_BASE_URL", "https://symphony-prod.yourcompany.com/api")

# Pick whichever auth Symphony actually uses and delete the other two.
AUTH_MODE = "bearer"  # "bearer" | "basic" | "apikey"

def get_session():
    s = requests.Session()
    if AUTH_MODE == "bearer":
        token = os.environ["SYMPHONY_API_TOKEN"]          # set this env var before running
        s.headers.update({"Authorization": f"Bearer {token}"})
    elif AUTH_MODE == "basic":
        s.auth = (os.environ["SYMPHONY_USER"], os.environ["SYMPHONY_PASS"])
    elif AUTH_MODE == "apikey":
        s.headers.update({"X-API-Key": os.environ["SYMPHONY_API_KEY"]})
    s.headers.update({"Accept": "application/json"})
    return s

# ----------------------------------------------------------------------
# 2. API CALL - ADJUST THIS (endpoint path + params + pagination)
# ----------------------------------------------------------------------
def call_symphony(session, start_date: str, end_date: str, environment: str = "PROD"):
    """
    Returns a list of raw job dicts from Symphony for [start_date, end_date].
    Adjust the endpoint path and query param names to match your Symphony
    API docs - these are the common shape most job schedulers use.
    """
    endpoint = f"{BASE_URL}/rest/jobs"          # ADJUST: real endpoint path
    all_jobs = []
    page = 1
    while True:
        params = {
            "startDateFrom": start_date,        # ADJUST: real param names
            "startDateTo": end_date,
            "environment": environment,
            "page": page,
            "pageSize": 500,
        }
        resp = session.get(endpoint, params=params, timeout=30)
        resp.raise_for_status()
        data = resp.json()

        # ADJUST: unwrap however your API nests the list, e.g. data["items"]
        batch = data.get("items", data if isinstance(data, list) else [])
        if not batch:
            break
        all_jobs.extend(batch)

        # ADJUST: stop condition for pagination
        if len(batch) < params["pageSize"]:
            break
        page += 1

    return all_jobs

# ----------------------------------------------------------------------
# 3. FIELD MAPPING - ADJUST THIS once you've seen a real response
# ----------------------------------------------------------------------
# Left side = column in the report. Right side = key in Symphony's JSON.
FIELD_MAP = {
    "Job ID": "jobId",
    "Template ID": "templateId",
    "Job Name": "jobName",
    "Start Time": "startTime",
    "End Time": "endTime",
    "Owners": "owner",
}

def map_job(raw: dict) -> list:
    row = []
    for col, key in FIELD_MAP.items():
        val = raw.get(key)
        if col in ("Start Time", "End Time") and val:
            # ADJUST the format string to match Symphony's actual datetime format
            try:
                val = dt.datetime.strptime(val, "%Y-%m-%dT%H:%M:%S")
            except (ValueError, TypeError):
                pass  # leave as-is if it doesn't match; fix format string above
        row.append(val)
    return row

# ----------------------------------------------------------------------
# Write into the existing template (keeps Activity Type formulas + Summary intact)
# ----------------------------------------------------------------------
ACTIVITY_FORMULA = (
    'IF(AND(ISNUMBER(SEARCH("AXG",C{r})),ISNUMBER(SEARCH("Start",C{r}))),"AXG Start",'
    'IF(AND(ISNUMBER(SEARCH("AXG",C{r})),ISNUMBER(SEARCH("Stop",C{r}))),"AXG Stop",'
    'IF(AND(ISNUMBER(SEARCH("AXS",C{r})),ISNUMBER(SEARCH("Start",C{r}))),"AXS Start",'
    'IF(AND(ISNUMBER(SEARCH("AXS",C{r})),ISNUMBER(SEARCH("Stop",C{r}))),"AXS Stop",'
    'IF(C{r}="","","Other")))))'
)

def write_report(jobs: list, template_path: str, out_path: str):
    wb = openpyxl.load_workbook(template_path)
    ws = wb["Job List"]

    # Clear old rows (2..500), keep header
    for r in range(2, 501):
        for c in range(1, 8):
            ws.cell(row=r, column=c).value = None

    for i, raw in enumerate(jobs, start=2):
        row = map_job(raw)
        for c, val in enumerate(row, start=1):
            cell = ws.cell(row=i, column=c, value=val)
            if c in (4, 5):  # Start/End Time
                cell.number_format = "m/d/yyyy h:mm"
        ws.cell(row=i, column=7, value="=" + ACTIVITY_FORMULA.format(r=i))

    ws2 = wb["Summary"]
    ws2["B3"] = f"Jobs: {len(jobs)} rows"

    wb.save(out_path)
    print(f"Wrote {len(jobs)} jobs to {out_path}")
    print("Open it in Excel - formulas recalculate automatically on open.")

# ----------------------------------------------------------------------
def last_month_range():
    today = dt.date.today()
    first_of_this_month = today.replace(day=1)
    last_month_end = first_of_this_month - dt.timedelta(days=1)
    last_month_start = last_month_end.replace(day=1)
    return last_month_start.isoformat(), last_month_end.isoformat()

def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--start", help="YYYY-MM-DD")
    ap.add_argument("--end", help="YYYY-MM-DD")
    ap.add_argument("--last-month", action="store_true", help="use previous calendar month")
    ap.add_argument("--template", default="Symphony_Job_Report_Template.xlsx")
    ap.add_argument("--out", required=True)
    ap.add_argument("--dry-run", action="store_true",
                     help="print the raw JSON of the first job only, then exit "
                          "(use this first to check/fix FIELD_MAP)")
    args = ap.parse_args()

    if args.last_month:
        start, end = last_month_range()
    elif args.start and args.end:
        start, end = args.start, args.end
    else:
        sys.exit("Give either --last-month or both --start and --end")

    session = get_session()
    jobs = call_symphony(session, start, end)

    if args.dry_run:
        import json
        print(json.dumps(jobs[0] if jobs else {}, indent=2))
        print(f"\n{len(jobs)} total jobs returned for {start} to {end}")
        return

    write_report(jobs, args.template, args.out)

if __name__ == "__main__":
    main()
