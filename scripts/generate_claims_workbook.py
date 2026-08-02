"""generate_claims_workbook.py

Generates a native OOXML .xlsx Claims Tracker workbook with:
- Master Claims Tracker table (tblClaims)
- Reference Lists populated
- Data validation on relevant columns
- Formula placeholders in the first data row
- Conditional formatting rules (age bands, SLA status, outstanding amount)
- PivotTable placeholders (notes)

Usage:
  pip install openpyxl
  python generate_claims_workbook.py

This script creates Claims_Tracker_Workbook_generated.xlsx in the current directory.

Run locally (or in CI) and then commit the generated .xlsx to the repository.
"""

from openpyxl import Workbook
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import CellIsRule, ColorScaleRule

# Reference lists (from the specification)
STATUS = [
    "Open",
    "Pending Documents",
    "Survey",
    "Awaiting Approval",
    "Awaiting Payment",
    "Settled",
    "Closed",
    "Recovery",
]

PRIORITY = ["High", "Medium", "Low"]

CLAIM_TYPES = [
    "Fire",
    "Motor",
    "Marine",
    "Engineering",
    "Oil & Gas",
    "Burglary",
    "Liability",
    "Bond",
    "Aviation",
    "Miscellaneous",
]

# Other lists left empty so maintainers can populate
BRANCHES = []
BUSINESS_UNITS = []
OFFICERS = []
ADJUSTERS = []
SURVEYORS = []
SOLICITORS = []
REINSURERS = []
COINSURERS = []
BROKERS = []
RECOVERY_AGENTS = []
DEPARTMENTS = []

# Header columns (must match spec ordering)
HEADERS = [
    # A-L Claim Identification
    "S/N","Claim Number","Policy Number","Certificate Number","Client Code","Insured Name",
    "Broker","Branch","Business Unit","Product Class","Claim Type","Cause of Loss",
    # M-S Loss Info
    "Date of Loss","Date Notified","Date Registered","Loss Location","Description of Loss",
    "Initial Estimate","Sum Insured",
    # T-Z Financial
    "Reserve Raised","Current Reserve","Amount Claimed","Amount Recommended","Amount Approved",
    "Amount Paid","Outstanding Amount",
    # AA-AJ Stakeholders
    "Claims Officer","Technical Reviewer","Claims Manager","Broker Contact","Loss Adjuster",
    "Surveyor","Solicitor","Recovery Agent","Reinsurer","Coinsurer",
    # AK-AY Workflow Dates
    "Acknowledgement Sent","Documents Requested","Documents Received","Survey Assigned","Survey Completed",
    "Adjuster Assigned","Adjuster Report Received","Liability Decision","Approval Date","Payment Approval",
    "Payment Date","Settlement Date","Recovery Initiated","Recovery Completed","Closure Date",
    # AZ-BJ Monitoring
    "Current Status","Next Action","Responsible Officer","Next Action Due Date","Priority",
    "Claim Age","Days at Current Stage","Settlement Days","SLA","SLA Status","Remarks",
]


def create_workbook(path="Claims_Tracker_Workbook_generated.xlsx"):
    wb = Workbook()

    # Master Claims Tracker sheet
    ws = wb.active
    ws.title = "Master Claims Tracker"

    # Write headers
    ws.append(HEADERS)

    # Add one empty data row so Excel Table has a data row (keeps table valid)
    empty_row = [None] * len(HEADERS)
    ws.append(empty_row)

    # Create an Excel Table (tblClaims)
    last_col = get_column_letter(len(HEADERS))
    table_ref = f"A1:{last_col}2"  # header + one blank row
    table = Table(displayName="tblClaims", ref=table_ref)
    style = TableStyleInfo(name="TableStyleMedium9", showRowStripes=True, showColumnStripes=False)
    table.tableStyleInfo = style
    ws.add_table(table)

    # Reference Lists sheet
    ref = wb.create_sheet(title="Reference Lists")
    # We'll place each list in its own column starting at row 1
    lists = [
        ("Status", STATUS),
        ("Priority", PRIORITY),
        ("Claim Types", CLAIM_TYPES),
        ("Branches", BRANCHES),
        ("Business Units", BUSINESS_UNITS),
        ("Officers", OFFICERS),
        ("Adjusters", ADJUSTERS),
        ("Surveyors", SURVEYORS),
        ("Solicitors", SOLICITORS),
        ("Reinsurers", REINSURERS),
        ("Coinsurers", COINSURERS),
        ("Brokers", BROKERS),
        ("Recovery Agents", RECOVERY_AGENTS),
        ("Departments", DEPARTMENTS),
    ]

    for col_idx, (title, items) in enumerate(lists, start=1):
        col_letter = get_column_letter(col_idx)
        ref[f"{col_letter}1"] = title
        for i, val in enumerate(items, start=2):
            ref[f"{col_letter}{i}"] = val

    # Stakeholders sheet
    stk = wb.create_sheet(title="Stakeholders")
    stk.append(["Name","Company","Role","Phone","Email","Active"])  # header only

    # SLA Matrix sheet
    sla = wb.create_sheet(title="SLA Matrix")
    sla.append(["Claim Type","Target Days"])  # header only

    # Lookup Tables
    lookup = wb.create_sheet(title="Lookup Tables")
    lookup.append(["Lookup Name","Definition / Formula"])
    lookup.append(["Claim Age","=IF(N2=\"\",\"\",TODAY()-N2)"])
    lookup.append(["Settlement Days","=IF(AV2=\"\",\"\",AV2-N2)"])
    lookup.append(["SLA Lookup","=XLOOKUP(K2,'SLA Matrix'!A:A,'SLA Matrix'!B:B)"])

    # Claims Action Log
    cal = wb.create_sheet(title="Claims Action Log")
    cal.append(["Date","Claim Number","Officer","Action Taken","Next Action","Due Date","Status","Remarks"]) 

    # Dashboard sheet
    dash = wb.create_sheet(title="Dashboard")
    dash.append(["Executive Dashboard - build PivotTables from tblClaims. Place slicers for Year, Month, Branch, Broker, Officer, Claim Type, Status, Business Unit."])

    # Instructions sheet
    ins = wb.create_sheet(title="Instructions")
    ins.append(["Instructions"])
    ins.append(["1. How to register a new claim: Insert a new row in 'Master Claims Tracker' and complete mandatory fields (Claim Number, Date Notified, Branch, Claim Type, Claims Officer)."])
    ins.append(["2. How to update workflow stages: Update workflow date columns and Current Status."])
    ins.append(["3. How to record actions: Use 'Claims Action Log'."])
    ins.append(["4. Maintain stakeholder lists in the 'Stakeholders' sheet."])
    ins.append(["5. Use PivotTables on the Dashboard; add slicers for filtering."])
    ins.append(["6. Date format: DD-MMM-YYYY. Mandatory fields: Claim Number, Date Notified, Branch, Claim Type, Claims Officer."])

    # Apply data validation using the Reference Lists ranges
    def dv_from_list(sheet, col_letter, list_col, list_len):
        # list range e.g. 'Reference Lists'!$A$2:$A$9
        if list_len < 1:
            return None
        rng = f"'Reference Lists'!${list_col}$2:${list_col}${list_len+1}"
        dv = DataValidation(type="list", formula1=rng, allow_blank=True)
        dv.error = 'Select a value from the list.'
        dv.prompt = 'Choose from the dropdown.'
        sheet.add_data_validation(dv)
        # Apply to column from row 2 to a high row (e.g., 1048576) - openpyxl allows coordinate ranges
        target_range = f"${col_letter}$2:${col_letter}$1048576"
        dv.add(target_range)
        return dv

    # Map header names to column letters in Master sheet
    header_to_col = {h: get_column_letter(i+1) for i, h in enumerate(HEADERS)}

    # Add validations
    # Current Status -> STATUS (header "Current Status")
    if "Current Status" in header_to_col:
        dv_from_list(ws, header_to_col["Current Status"], 'A', len(STATUS))

    # Priority -> PRIORITY
    if "Priority" in header_to_col:
        dv_from_list(ws, header_to_col["Priority"], 'B', len(PRIORITY))

    # Claim Type -> CLAIM_TYPES
    if "Claim Type" in header_to_col:
        dv_from_list(ws, header_to_col["Claim Type"], 'C', len(CLAIM_TYPES))

    # Branches, Business Units, Officers, Adjusters, Surveyors, Reinsurers, Brokers -> columns by header
    # Find corresponding reference columns in Reference Lists by title
    ref_title_to_col = {ref[f"{get_column_letter(c)}1"].value: get_column_letter(c) for c in range(1, 15)}

    for target_header, ref_title in [
        ("Branch", "Branches"),
        ("Business Unit", "Business Units"),
        ("Claims Officer", "Officers"),
        ("Loss Adjuster", "Adjusters"),
        ("Surveyor", "Surveyors"),
        ("Reinsurer", "Reinsurers"),
        ("Broker", "Brokers"),
    ]:
        if target_header in header_to_col and ref_title in ref_title_to_col:
            list_col = ref_title_to_col[ref_title]
            list_len = 0
            # compute length by scanning down until first empty
            row = 2
            while ref[f"{list_col}{row}"].value not in (None, ""):
                list_len += 1
                row += 1
            if list_len > 0:
                dv_from_list(ws, header_to_col[target_header], list_col, list_len)

    # Insert formula placeholders in second row (row index 2) for computed columns
    row = 2
    def set_cell_formula(sheet, header, formula):
        if header in header_to_col:
            col = header_to_col[header]
            sheet[f"{col}{row}"] = formula

    # Outstanding Amount =MAX(Amount Claimed - Amount Paid, 0)
    set_cell_formula(ws, "Outstanding Amount", "=MAX(V2 - Y2, 0)")
    # Claim Age =IF(Date Notified="","",TODAY()-Date Notified)
    # Date Notified is column N (we'll address by header)
    set_cell_formula(ws, "Claim Age", "=IF(N2=\"\",\"\",TODAY()-N2)")
    # Settlement Days =IF(Settlement Date="","",Settlement Date - Date Notified)
    set_cell_formula(ws, "Settlement Days", "=IF(AV2=\"\",\"\",AV2-N2)")
    # Days at Current Stage =IF(Next Action Due Date="","",TODAY()-Next Action Due Date)
    # Next Action Due Date header exists - find its column
    if "Next Action Due Date" in header_to_col:
        nad_col = header_to_col["Next Action Due Date"]
        set_cell_formula(ws, "Days at Current Stage", f"=IF({nad_col}2=\"\",\"\",TODAY()-{nad_col}2)")
    # SLA Lookup =XLOOKUP(Claim Type,'SLA Matrix'!A:A,'SLA Matrix'!B:B) - not supported by Excel older versions but fine as formula
    set_cell_formula(ws, "SLA", "=XLOOKUP(K2,'SLA Matrix'!A:A,'SLA Matrix'!B:B)")
    # SLA Status =IF(Claim Age > SLA, "OVERDUE","WITHIN SLA")
    # Claim Age is column (header "Claim Age") and SLA is header "SLA"
    # We'll use their column letters
    if "Claim Age" in header_to_col and "SLA" in header_to_col:
        ca_col = header_to_col["Claim Age"]
        sla_col = header_to_col["SLA"]
        set_cell_formula(ws, "SLA Status", f"=IF({ca_col}2>{sla_col}2,\"OVERDUE\",\"WITHIN SLA\")")

    # Conditional formatting
    # Claim Age color bands (0-30 green, 31-90 yellow, 91-180 orange, >180 red)
    if "Claim Age" in header_to_col:
        ca_col = header_to_col["Claim Age"]
        ca_range = f"{ca_col}2:{ca_col}1048576"
        ws.conditional_formatting.add(ca_range, CellIsRule(operator='between', formula=['0','30'], stopIfTrue=True, fill=openpyxl.styles.PatternFill(start_color='C6EFCE', end_color='C6EFCE', fill_type='solid')))
        ws.conditional_formatting.add(ca_range, CellIsRule(operator='between', formula=['31','90'], stopIfTrue=True, fill=openpyxl.styles.PatternFill(start_color='FFEB9C', end_color='FFEB9C', fill_type='solid')))
        ws.conditional_formatting.add(ca_range, CellIsRule(operator='between', formula=['91','180'], stopIfTrue=True, fill=openpyxl.styles.PatternFill(start_color='F4B084', end_color='F4B084', fill_type='solid')))
        ws.conditional_formatting.add(ca_range, CellIsRule(operator='greaterThan', formula=['180'], stopIfTrue=True, fill=openpyxl.styles.PatternFill(start_color='FFC7CE', end_color='FFC7CE', fill_type='solid')))

    # SLA Status color: WITHIN SLA green, OVERDUE red
    if "SLA Status" in header_to_col:
        sla_status_col = header_to_col["SLA Status"]
        ss_range = f"{sla_status_col}2:{sla_status_col}1048576"
        ws.conditional_formatting.add(ss_range, CellIsRule(operator='equal', formula=['"WITHIN SLA"'], stopIfTrue=True, fill=openpyxl.styles.PatternFill(start_color='C6EFCE', end_color='C6EFCE', fill_type='solid')))
        ws.conditional_formatting.add(ss_range, CellIsRule(operator='equal', formula=['"OVERDUE"'], stopIfTrue=True, fill=openpyxl.styles.PatternFill(start_color='FFC7CE', end_color='FFC7CE', fill_type='solid')))

    # Outstanding Amount > 0 -> red bold
    if "Outstanding Amount" in header_to_col:
        out_col = header_to_col["Outstanding Amount"]
        out_range = f"{out_col}2:{out_col}1048576"
        # red fill
        ws.conditional_formatting.add(out_range, CellIsRule(operator='greaterThan', formula=['0'], stopIfTrue=True, fill=openpyxl.styles.PatternFill(start_color='FFC7CE', end_color='FFC7CE', fill_type='solid')))

    # Save workbook
    wb.save(path)
    print(f"Workbook generated: {path}")


if __name__ == '__main__':
    create_workbook()
