# Comprehensive Claims Management Tracker Workbook Specification

**Version:** 1.0
**Purpose:** End-to-End Claims Monitoring from Notification to Closure

---

# Workbook Structure

The workbook should contain the following worksheets:

| Sheet No | Worksheet             | Purpose                   |
| -------- | --------------------- | ------------------------- |
| 1        | Master Claims Tracker | Main operational register |
| 2        | Claims Action Log     | Chronological activities  |
| 3        | Dashboard             | Executive reporting       |
| 4        | Reference Lists       | Drop-down values          |
| 5        | Stakeholders          | Stakeholder master list   |
| 6        | SLA Matrix            | Service Level Targets     |
| 7        | Lookup Tables         | Formula support           |
| 8        | Instructions          | User guide                |

---

# SHEET 1 – MASTER CLAIMS TRACKER

Freeze Top Row

Apply Filters

Format as Excel Table

Table Name

tblClaims

---

## A. Claim Identification

| Column | Field              |
| ------ | ------------------ |
| A      | S/N                |
| B      | Claim Number       |
| C      | Policy Number      |
| D      | Certificate Number |
| E      | Client Code        |
| F      | Insured Name       |
| G      | Broker             |
| H      | Branch             |
| I      | Business Unit      |
| J      | Product Class      |
| K      | Claim Type         |
| L      | Cause of Loss      |

---

## B. Loss Information

| Column | Field               |
| ------ | ------------------- |
| M      | Date of Loss        |
| N      | Date Notified       |
| O      | Date Registered     |
| P      | Loss Location       |
| Q      | Description of Loss |
| R      | Initial Estimate    |
| S      | Sum Insured         |

---

## C. Financial Information

| Column | Field              |
| ------ | ------------------ |
| T      | Reserve Raised     |
| U      | Current Reserve    |
| V      | Amount Claimed     |
| W      | Amount Recommended |
| X      | Amount Approved    |
| Y      | Amount Paid        |
| Z      | Outstanding Amount |

Formula

Outstanding Amount

```
=MAX(V2-Y2,0)
```

---

## D. Stakeholders

| Column | Field              |
| ------ | ------------------ |
| AA     | Claims Officer     |
| AB     | Technical Reviewer |
| AC     | Claims Manager     |
| AD     | Broker Contact     |
| AE     | Loss Adjuster      |
| AF     | Surveyor           |
| AG     | Solicitor          |
| AH     | Recovery Agent     |
| AI     | Reinsurer          |
| AJ     | Coinsurer          |

---

## E. Workflow Dates

| Column | Field                    |
| ------ | ------------------------ |
| AK     | Acknowledgement Sent     |
| AL     | Documents Requested      |
| AM     | Documents Received       |
| AN     | Survey Assigned          |
| AO     | Survey Completed         |
| AP     | Adjuster Assigned        |
| AQ     | Adjuster Report Received |
| AR     | Liability Decision       |
| AS     | Approval Date            |
| AT     | Payment Approval         |
| AU     | Payment Date             |
| AV     | Settlement Date          |
| AW     | Recovery Initiated       |
| AX     | Recovery Completed       |
| AY     | Closure Date             |

All dates

Format

```
DD-MMM-YYYY
```

---

## F. Monitoring

| Column | Field                 |
| ------ | --------------------- |
| AZ     | Current Status        |
| BA     | Next Action           |
| BB     | Responsible Officer   |
| BC     | Next Action Due Date  |
| BD     | Priority              |
| BE     | Claim Age             |
| BF     | Days at Current Stage |
| BG     | Settlement Days       |
| BH     | SLA                   |
| BI     | SLA Status            |
| BJ     | Remarks               |

---

# Formula Library

---

### Claim Age

```
=IF(N2="","",TODAY()-N2)
```

---

### Settlement Days

```
=IF(AV2="","",AV2-N2)
```

---

### Days at Current Stage

```
=IF(BC2="","",TODAY()-BC2)
```

---

### SLA Lookup

```
=XLOOKUP(K2,SLA!A:A,SLA!B:B)
```

---

### SLA Status

```
=IF(BE2>BH2,"OVERDUE","WITHIN SLA")
```

---

# Data Validation

Drop-down Lists

---

Status

```
Open

Pending Documents

Survey

Awaiting Approval

Awaiting Payment

Settled

Closed

Recovery
```

---

Priority

```
High

Medium

Low
```

---

Claim Type

```
Fire

Motor

Marine

Engineering

Oil & Gas

Burglary

Liability

Bond

Aviation

Miscellaneous
```

---

Business Unit

Populate from Reference Lists

---

Claims Officer

Populate from Staff List

---

Loss Adjuster

Populate from Stakeholders Sheet

---

Surveyor

Populate from Stakeholders Sheet

---

Reinsurer

Populate from Stakeholders Sheet

---

Broker

Populate from Broker List

---

# Conditional Formatting

---

Claim Age

Green

0–30 Days

---

Yellow

31–90 Days

---

Orange

91–180 Days

---

Red

Above 180 Days

---

Current Status

Open

Blue

Pending Documents

Orange

Awaiting Approval

Purple

Awaiting Payment

Dark Orange

Closed

Green

Recovery

Brown

---

SLA Status

WITHIN SLA

Green

OVERDUE

Red

---

Outstanding Amount

Greater than Zero

Red Bold

---

# SHEET 2

Claims Action Log

| Column       | Field |
| ------------ | ----- |
| Date         |       |
| Claim Number |       |
| Officer      |       |
| Action Taken |       |
| Next Action  |       |
| Due Date     |       |
| Status       |       |
| Remarks      |       |

Every activity performed on a claim is recorded here.

---

# SHEET 3

Executive Dashboard

KPIs

Large Cards

Total Claims

Open Claims

Closed Claims

Claims Awaiting Documents

Claims Awaiting Approval

Claims Awaiting Payment

Claims Settled

Outstanding Reserve

Total Paid

Average Settlement Days

Average Claim Age

Recovery Rate

---

Charts

Pie Chart

Claims by Status

---

Column Chart

Claims by Branch

---

Bar Chart

Claims by Officer

---

Stacked Bar

Claims by Claim Type

---

Line Chart

Monthly Claims Trend

---

Column Chart

Outstanding Reserve by Branch

---

Donut Chart

Claims by Broker

---

Heat Map

Claims Ageing

0-30

31-90

91-180

180+

---

# Dashboard Filters

Slicers

Year

Month

Branch

Broker

Officer

Claim Type

Status

Business Unit

---

# SHEET 4

Reference Lists

Status

Priority

Claim Types

Branches

Business Units

Officers

Adjusters

Surveyors

Solicitors

Reinsurers

Coinsurers

Brokers

Recovery Agents

Departments

---

# SHEET 5

Stakeholders

| Name | Company | Role | Phone | Email | Active |

---

# SHEET 6

SLA Matrix

| Claim Type | Target Days |

Example:

Motor

30

Fire

60

Marine

45

Engineering

90

Liability

120

---

# SHEET 7

Lookup Tables

Contains helper formulas and dynamic ranges used for:

* Dashboard calculations
* PivotTables
* Named ranges
* Dynamic drop-down lists

---

# SHEET 8

Instructions

Include:

1. How to register a new claim.
2. How to update workflow stages.
3. How to record actions in the Action Log.
4. How to maintain stakeholder lists.
5. How to use dashboard slicers and filters.
6. Guidance on required date formats and mandatory fields.

---

# Recommended Excel Features

* Convert the Master Claims Tracker into an **Excel Table** (`tblClaims`) so formulas and validations expand automatically.
* Use **Named Ranges** and, where available, **dynamic arrays** for drop-down sources.
* Protect formula cells and worksheet structure while leaving data-entry cells unlocked.
* Enable **Freeze Panes**, AutoFilters, and structured references.
* Build dashboard visuals from **PivotTables** connected to `tblClaims`.
* Add a **Refresh Dashboard** button (if using PivotTables) and a timestamp showing the last refresh.
* Use **conditional formatting** consistently to highlight overdue claims, missing mandatory dates, and high-priority items.
* Store all configurable lists (statuses, branches, brokers, officers, etc.) only in the **Reference Lists** sheet to simplify ongoing maintenance.

This specification provides a complete blueprint for building a scalable, enterprise-style claims management workbook that tracks each claim from notification through investigation, approval, settlement, recovery, and closure while providing operational and executive-level reporting.
