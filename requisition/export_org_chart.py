"""
export_org_chart.py
--------------------
Macrodyne org chart export — SharePoint Employee Master + ETO discipline.

Owner rule: emp is a root if manager_emp_no is blank or equals own emp_no.

Tabs: Org Chart | Employee List | By Department | By Discipline (ETO)

Run: py export_org_chart.py   (needs ETO_SQL_PASSWORD set; without it the
     workbook is still built, minus the ETO discipline columns)
"""

import os
import msal
import requests
import pyodbc
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from collections import defaultdict
from datetime import datetime

# ── CONFIG ────────────────────────────────────────────────────────────────────

TENANT_ID  = "4c9a50a1-c27f-4044-8025-b59b5b804d16"
CLIENT_ID  = "6bfa3adb-1f7d-44e4-8cb9-38be4a107549"
CACHE_PATH = r"C:\Users\vnair\.msalcache_survey"
CRD_SITE   = "https://macrodyne.sharepoint.com/sites/CorporateReferenceData"
LIST_NAME  = "Employee Master"
SP_SCOPES  = ["https://macrodyne.sharepoint.com/AllSites.Read"]

# The SQL password comes from the environment, never from this file: the repo
# is served by the Static Web App, so anything written here is downloadable.
# Set it once in PowerShell:  setx ETO_SQL_PASSWORD "<password>"
ETO_CONN_BASE = (
    "DRIVER={ODBC Driver 17 for SQL Server};"
    "SERVER=MACRO-ETO-SVR\\SQLEXPRESS;"
    "DATABASE=Macrodyne_Production;"
    "UID=TotalETOReportWriter;"
    "TrustServerCertificate=yes;"
)


def eto_connection_string():
    password = os.environ.get("ETO_SQL_PASSWORD", "")
    if not password:
        raise RuntimeError("ETO_SQL_PASSWORD is not set")
    return ETO_CONN_BASE + "PWD=" + password + ";"

OUTPUT_FILE = "Macrodyne_OrgChart_" + datetime.now().strftime("%Y%m%d") + ".xlsx"

# ── STYLE CONSTANTS ───────────────────────────────────────────────────────────

BLUE        = "0063B1"
WHITE       = "FFFFFF"
GREY_LIGHT  = "F4F6F9"
BORDER_COL  = "D0D0D0"
# Kronos employee statuses that keep someone off the org chart. Compared
# lower-case because Kronos writes "InActive" and the sync copies it as-is.
EXCLUDED_STATUSES = {"inactive", "terminated"}

DEPTH_FILLS = [None, "EBF3FB", "F4F6F9", "FFFFFF", "EBF3FB", "F4F6F9"]

THIN_BORDER = Border(
    left   = Side(style="thin", color=BORDER_COL),
    right  = Side(style="thin", color=BORDER_COL),
    top    = Side(style="thin", color=BORDER_COL),
    bottom = Side(style="thin", color=BORDER_COL),
)

HEADER_FONT = Font(name="Arial", bold=True, color=WHITE, size=10)
HEADER_FILL = PatternFill("solid", fgColor=BLUE)
HEADER_ALIGN = Alignment(horizontal="center", vertical="center", wrap_text=True)

# ── AUTH ──────────────────────────────────────────────────────────────────────

def get_sp_token():
    cache = msal.SerializableTokenCache()
    if os.path.exists(CACHE_PATH):
        with open(CACHE_PATH) as f:
            cache.deserialize(f.read())

    app = msal.PublicClientApplication(
        CLIENT_ID,
        authority="https://login.microsoftonline.com/" + TENANT_ID,
        token_cache=cache,
    )

    result = None
    accounts = app.get_accounts()
    if accounts:
        result = app.acquire_token_silent(SP_SCOPES, account=accounts[0])

    if not result or "access_token" not in result:
        result = app.acquire_token_interactive(SP_SCOPES)

    if "access_token" not in result:
        raise RuntimeError("Authentication failed: " + result.get("error_description", "unknown"))

    if cache.has_state_changed:
        with open(CACHE_PATH, "w") as f:
            f.write(cache.serialize())

    return result["access_token"]

# ── DATA RETRIEVAL ────────────────────────────────────────────────────────────

def get_sp_employees(token):
    headers = {"Authorization": "Bearer " + token, "Accept": "application/json"}
    url = (
        CRD_SITE + "/_api/web/lists/getbytitle('" + LIST_NAME + "')/items"
        "?$top=500"
        "&$select=Employee_x0020_Number,Full_x0020_Name,M365_x0020_UPN,"
        "Department_x0020_Code,Department_x0020_Name,Role_x0020_Code,"
        "Role_x0020_Name,Location_x0020_Name,ManagerEmpNo,"
        "Employment_x0020_Status,Pay_x0020_Type,Date_x0020_Hired"
    )
    rows = []
    while url:
        r = requests.get(url, headers=headers, timeout=30)
        r.raise_for_status()
        data = r.json()
        rows.extend(data.get("value", []))
        url = data.get("@odata.nextLink")
    return rows


def employment_status(row):
    return s(row.get("Employment_x0020_Status")) or "(blank)"


def split_by_status(sp_rows):
    """Return (current, excluded) rows and print the status counts.

    Every row is read and filtered here, not in the SharePoint query, so the
    run shows each status Kronos actually sent and how many were left out.
    """
    current  = []
    excluded = []
    counts   = defaultdict(int)
    for row in sp_rows:
        status = employment_status(row)
        counts[status] += 1
        if status.lower() in EXCLUDED_STATUSES:
            excluded.append(row)
        else:
            current.append(row)

    print("  Employment status on Employee Master:")
    for status in sorted(counts):
        action = "excluded" if status.lower() in EXCLUDED_STATUSES else "included"
        print("    " + status.ljust(14) + str(counts[status]).rjust(4) + "  " + action)
    return current, excluded


def get_eto_data():
    conn   = pyodbc.connect(eto_connection_string(), timeout=15)
    cursor = conn.cursor()
    cursor.execute("""
        SELECT
            e.EmpNumber,
            e.EmpDept         AS EtoDept,
            h.HourDepartment  AS HourDept,
            h.HourDescription AS Discipline,
            h.HourClass       AS HourClass
        FROM tblEmployee e
        LEFT JOIN tlkpHourTypes h ON e.HourType = h.HourType
        WHERE e.EmpActive = 1
    """)
    result = {}
    for row in cursor.fetchall():
        if row.EmpNumber:
            emp_no = str(row.EmpNumber).strip()
            result[emp_no] = {
                "eto_dept":   (row.EtoDept   or "").strip(),
                "hour_dept":  (row.HourDept  or "").strip(),
                "discipline": (row.Discipline or "").strip(),
                "hour_class": (row.HourClass  or "").strip(),
            }
    conn.close()
    return result


def s(val):
    """Safe string strip — returns empty string for None."""
    return (val or "").strip()


def build_employees(sp_rows, eto_data):
    """
    Build employee dict keyed by emp_no.
    Pass 1: raw fields from SP + ETO.
    Pass 2: apply owner rule, resolve manager names.

    Owner rule: manager_emp_no blank OR equals own emp_no.
    """
    employees = {}

    # Pass 1 — build records
    for row in sp_rows:
        emp_no = s(row.get("Employee_x0020_Number"))
        if not emp_no:
            continue
        eto = eto_data.get(emp_no, {})
        employees[emp_no] = {
            "emp_no":         emp_no,
            "full_name":      s(row.get("Full_x0020_Name")),
            "upn":            s(row.get("M365_x0020_UPN")),
            "dept_code":      s(row.get("Department_x0020_Code")),
            "dept_name":      s(row.get("Department_x0020_Name")),
            "role_code":      s(row.get("Role_x0020_Code")),
            "role_name":      s(row.get("Role_x0020_Name")),
            "location":       s(row.get("Location_x0020_Name")),
            "manager_emp_no": s(row.get("ManagerEmpNo")),
            "manager_name":   "",
            "pay_type":       s(row.get("Pay_x0020_Type")),
            "date_hired":     s(row.get("Date_x0020_Hired"))[:10],
            "eto_dept":       eto.get("eto_dept", ""),
            "hour_dept":      eto.get("hour_dept", ""),
            "discipline":     eto.get("discipline", ""),
            "hour_class":     eto.get("hour_class", ""),
            "is_owner":       False,
            "manager_missing": False,
        }

    # Pass 2 — owner rule and manager name resolution
    for emp_no, emp in employees.items():
        mgr_no = emp["manager_emp_no"]

        if not mgr_no or mgr_no == emp_no:
            emp["is_owner"]       = True
            emp["manager_emp_no"] = ""
            emp["manager_name"]   = ""
        elif mgr_no in employees:
            emp["manager_name"] = employees[mgr_no]["full_name"]
        else:
            # Manager is Inactive or absent from Employee Master. Flag the
            # employee so the Org Chart tab still lists them and their team.
            emp["manager_missing"] = True
            emp["manager_name"]    = "EmpNo " + mgr_no + " (inactive, terminated or not on list)"

    return employees

# ── EXCEL HELPERS ─────────────────────────────────────────────────────────────

def write_header(cell, text):
    cell.value     = text
    cell.font      = HEADER_FONT
    cell.fill      = HEADER_FILL
    cell.alignment = HEADER_ALIGN
    cell.border    = THIN_BORDER


def write_data(cell, value, bold=False, indent=0, fill=None, align="left"):
    cell.value     = value
    cell.font      = Font(name="Arial", bold=bold, size=10)
    cell.alignment = Alignment(horizontal=align, vertical="center",
                               indent=indent, wrap_text=False)
    cell.border    = THIN_BORDER
    if fill:
        cell.fill = PatternFill("solid", fgColor=fill)


def set_col_widths(ws, col_widths):
    for i, w in enumerate(col_widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w


def write_headers(ws, headers):
    for col, h in enumerate(headers, 1):
        write_header(ws.cell(1, col), h)


def setup_sheet(ws, title, headers, col_widths, freeze="A2", autofilter=False):
    ws.title = title
    ws.row_dimensions[1].height = 30
    ws.freeze_panes = freeze
    write_headers(ws, headers)
    set_col_widths(ws, col_widths)
    if autofilter:
        ws.auto_filter.ref = "A1:" + get_column_letter(len(headers)) + "1"


def row_fill(ri):
    return GREY_LIGHT if ri % 2 == 0 else None

# ── ORG CHART TAB ─────────────────────────────────────────────────────────────

def build_org_chart_tab(ws, employees):
    headers = [
        "Name", "Manager", "Role / Title",
        "Department", "Discipline (ETO)", "Location",
        "Emp No", "Direct Reports",
    ]
    setup_sheet(ws, "Org Chart", headers, [36, 28, 28, 22, 24, 16, 10, 14])

    # Build direct reports index
    reports = defaultdict(list)
    for emp in employees.values():
        mgr = emp["manager_emp_no"]
        if mgr:
            reports[mgr].append(emp)

    # Sort direct reports alphabetically by full name
    for mgr in reports:
        reports[mgr].sort(key=emp_sort_key)

    # Collect and sort owners
    owners = [emp for emp in employees.values() if emp["is_owner"]]
    owners.sort(key=emp_sort_key)

    print("\nOrg chart roots:")
    for o in owners:
        print("  " + o["emp_no"].ljust(8) + " " + o["full_name"].ljust(30)
              + " direct reports: " + str(len(reports[o["emp_no"]])))

    row_state = {"current": 2}
    placed    = set()

    def write_emp(emp, depth):
        ri   = row_state["current"]
        fill = DEPTH_FILLS[min(depth, len(DEPTH_FILLS) - 1)]
        bold = emp["is_owner"] or emp["emp_no"] in reports
        dr   = len(reports[emp["emp_no"]])

        write_data(ws.cell(ri, 1), emp["full_name"],    bold=bold, indent=depth, fill=fill)
        write_data(ws.cell(ri, 2), emp["manager_name"], fill=fill)
        write_data(ws.cell(ri, 3), emp["role_name"],    fill=fill)
        write_data(ws.cell(ri, 4), emp["dept_name"],    fill=fill)
        write_data(ws.cell(ri, 5), emp["discipline"],   fill=fill)
        write_data(ws.cell(ri, 6), emp["location"],     fill=fill)
        write_data(ws.cell(ri, 7), emp["emp_no"],       fill=fill, align="center")
        write_data(ws.cell(ri, 8), dr if dr else "",    fill=fill, align="center")

        row_state["current"] += 1

    def write_tree(root):
        """Write root and everyone under it, depth-first, each person once."""
        stack = [(root, 0)]
        while stack:
            emp, depth = stack.pop()
            if emp["emp_no"] in placed:
                continue
            placed.add(emp["emp_no"])
            write_emp(emp, depth)
            # Reversed so children come off the stack in alphabetical order.
            for child in reversed(reports[emp["emp_no"]]):
                stack.append((child, depth + 1))

    def write_section(title):
        ri = row_state["current"] + 1
        ws.cell(ri, 1).value = title
        ws.cell(ri, 1).font  = Font(name="Arial", bold=True, size=10, color="C00000")
        row_state["current"] = ri + 1

    for owner in owners:
        write_tree(owner)

    # People whose manager is Inactive or missing from Employee Master.
    detached = [emp for emp in employees.values() if emp["manager_missing"]]
    detached.sort(key=emp_sort_key)
    if detached:
        write_section("Reporting manager is inactive, terminated or not on Employee Master — fix ManagerEmpNo")
        for emp in detached:
            write_tree(emp)

    # Anyone still unplaced sits in a reporting loop (A reports to B, B to A).
    looped = [emp for emp in employees.values() if emp["emp_no"] not in placed]
    looped.sort(key=emp_sort_key)
    if looped:
        write_section("Reporting loop — these people report to each other")
        for emp in looped:
            write_tree(emp)

    print("\nOrg chart placement:")
    print("  " + str(len(placed)) + " of " + str(len(employees)) + " employees written")
    print("  " + str(len(detached)) + " whose manager is inactive, terminated or not on the list:")
    for emp in detached:
        print("    " + emp["emp_no"].ljust(8) + " " + emp["full_name"].ljust(30)
              + " team " + str(len(reports[emp["emp_no"]])).rjust(3)
              + "   manager " + emp["manager_name"])
    print("  " + str(len(looped)) + " in a reporting loop")

    footer = row_state["current"] + 1
    ws.cell(footer, 1).value = (
        "Source: SharePoint Employee Master + ETO  |  "
        "Generated: " + datetime.now().strftime("%Y-%m-%d %H:%M") + "  |  "
        "Excludes inactive and terminated (per Kronos)  |  Indentation = reporting depth"
    )
    ws.cell(footer, 1).font = Font(name="Arial", italic=True, size=9, color="767676")


def emp_sort_key(emp):
    return emp["full_name"]

# ── EMPLOYEE LIST TAB ─────────────────────────────────────────────────────────

def build_employee_list_tab(ws, employees):
    headers = [
        "Emp No", "Full Name", "Manager Name", "Manager Emp No",
        "Dept Code", "Department", "Role Code", "Role",
        "Discipline (ETO)", "ETO Dept", "Hour Class",
        "Location", "Pay Type", "Date Hired", "M365 UPN",
    ]
    setup_sheet(ws, "Employee List", headers,
                [8,24,24,12, 10,22,10,24, 24,14,12, 16,10,12,32],
                autofilter=True)

    sorted_emps = sorted(employees.values(), key=emp_dept_name_key)

    for ri, emp in enumerate(sorted_emps, 2):
        fill = row_fill(ri)
        vals = [
            emp["emp_no"],      emp["full_name"],      emp["manager_name"], emp["manager_emp_no"],
            emp["dept_code"],   emp["dept_name"],       emp["role_code"],    emp["role_name"],
            emp["discipline"],  emp["eto_dept"],        emp["hour_class"],
            emp["location"],    emp["pay_type"],        emp["date_hired"],   emp["upn"],
        ]
        for col, val in enumerate(vals, 1):
            write_data(ws.cell(ri, col), val, fill=fill)


def emp_dept_name_key(emp):
    return (emp["dept_name"], emp["full_name"])

# ── BY DEPARTMENT TAB ─────────────────────────────────────────────────────────

def build_by_dept_tab(ws, employees):
    setup_sheet(ws, "By Department",
                ["Department", "Code", "Headcount", "Employee Names"],
                [28, 10, 12, 80])

    by_dept = defaultdict(list)
    for emp in employees.values():
        key = (emp["dept_name"] or "(No Department)", emp["dept_code"])
        by_dept[key].append(emp["full_name"])

    for ri, ((dept_name, dept_code), names) in enumerate(sorted(by_dept.items()), 2):
        fill = row_fill(ri)
        write_data(ws.cell(ri, 1), dept_name,              bold=True, fill=fill)
        write_data(ws.cell(ri, 2), dept_code,              fill=fill, align="center")
        write_data(ws.cell(ri, 3), len(names),             fill=fill, align="center")
        write_data(ws.cell(ri, 4), ", ".join(sorted(names)), fill=fill)
        ws.row_dimensions[ri].height = 18

# ── BY DISCIPLINE TAB ─────────────────────────────────────────────────────────

def build_by_discipline_tab(ws, employees):
    setup_sheet(ws, "By Discipline (ETO)",
                ["Discipline", "Hour Dept", "Class", "Headcount", "Employee Names"],
                [28, 18, 12, 12, 70])

    by_disc = defaultdict(list)
    no_eto  = []
    for emp in employees.values():
        if emp["discipline"]:
            key = (emp["discipline"], emp["hour_dept"], emp["hour_class"])
            by_disc[key].append(emp["full_name"])
        else:
            no_eto.append(emp["full_name"])

    last_ri = 2
    for ri, ((disc, hdept, hclass), names) in enumerate(sorted(by_disc.items()), 2):
        fill = row_fill(ri)
        write_data(ws.cell(ri, 1), disc,                    bold=True, fill=fill)
        write_data(ws.cell(ri, 2), hdept,                   fill=fill)
        write_data(ws.cell(ri, 3), hclass,                  fill=fill, align="center")
        write_data(ws.cell(ri, 4), len(names),              fill=fill, align="center")
        write_data(ws.cell(ri, 5), ", ".join(sorted(names)), fill=fill)
        ws.row_dimensions[ri].height = 18
        last_ri = ri

    if no_eto:
        note_row = last_ri + 2
        ws.cell(note_row, 1).value = (
            "Note: " + str(len(no_eto))
            + " employee(s) not in ETO or no HourType: "
            + ", ".join(sorted(no_eto))
        )
        ws.cell(note_row, 1).font = Font(name="Arial", italic=True, size=9, color="767676")

# ── MAIN ──────────────────────────────────────────────────────────────────────

def main():
    print("\nAuthenticating to SharePoint...")
    token = get_sp_token()

    print("Reading Employee Master...")
    all_rows = get_sp_employees(token)
    print("  " + str(len(all_rows)) + " rows read")
    sp_rows, excluded_rows = split_by_status(all_rows)
    print("  " + str(len(sp_rows)) + " on the org chart, "
          + str(len(excluded_rows)) + " left off (inactive or terminated)")

    print("Connecting to ETO SQL Server...")
    try:
        eto_data = get_eto_data()
        print("  " + str(len(eto_data)) + " ETO records")
    except Exception as e:
        print("  WARNING: ETO unavailable — " + str(e))
        eto_data = {}

    employees = build_employees(sp_rows, eto_data)

    owner_count  = sum(1 for e in employees.values() if e["is_owner"])
    no_eto_count = sum(1 for e in employees.values() if not e["discipline"])
    dept_count   = len(set(e["dept_name"] for e in employees.values()))

    print("\n  " + str(len(employees)) + " employees merged")
    print("  " + str(owner_count) + " owners/roots")
    if no_eto_count:
        print("  " + str(no_eto_count) + " without ETO discipline")

    print("\nBuilding workbook...")
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    build_org_chart_tab(wb.create_sheet("Org Chart"), employees)
    build_employee_list_tab(wb.create_sheet("Employee List"), employees)
    build_by_dept_tab(wb.create_sheet("By Department"), employees)
    build_by_discipline_tab(wb.create_sheet("By Discipline (ETO)"), employees)

    wb.properties.title   = "Macrodyne Technologies — Org Chart"
    wb.properties.creator = "Macrodyne IT"
    wb.save(OUTPUT_FILE)

    print("\n✅ Saved: " + OUTPUT_FILE)
    print("   " + str(len(employees)) + " employees  |  " + str(dept_count) + " departments")
    print("   Tabs: Org Chart | Employee List | By Department | By Discipline (ETO)")


if __name__ == "__main__":
    main()
