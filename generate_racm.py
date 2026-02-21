"""
RACM (Risk and Control Matrix) Generator
Artificial Audit - TechNova Solutions Inc.
Fiscal Year 2025
"""

from openpyxl import Workbook
from openpyxl.styles import (
    Font, PatternFill, Alignment, Border, Side, GradientFill
)
from openpyxl.utils import get_column_letter
from openpyxl.styles.numbers import FORMAT_DATE_DATETIME

# ── Colour palette ────────────────────────────────────────────────────────────
CLR = {
    "header_bg":      "1F3864",   # dark navy
    "header_fg":      "FFFFFF",
    "subheader_bg":   "2E75B6",   # medium blue
    "subheader_fg":   "FFFFFF",
    "risk_high":      "FF0000",
    "risk_high_bg":   "FFE0E0",
    "risk_medium":    "FF8C00",
    "risk_medium_bg": "FFF3E0",
    "risk_low":       "00B050",
    "risk_low_bg":    "E2EFDA",
    "pass":           "00B050",
    "pass_bg":        "E2EFDA",
    "fail":           "FF0000",
    "fail_bg":        "FFE0E0",
    "exception":      "FF8C00",
    "exception_bg":   "FFF3E0",
    "effective":      "00B050",
    "partial":        "FF8C00",
    "ineffective":    "FF0000",
    "alt_row":        "EBF3FB",
    "border":         "B8CCE4",
}

def make_fill(hex_color):
    return PatternFill("solid", fgColor=hex_color)

def make_border():
    thin = Side(style="thin", color=CLR["border"])
    return Border(left=thin, right=thin, top=thin, bottom=thin)

def make_font(bold=False, color="000000", size=10, italic=False):
    return Font(bold=bold, color=color, size=size, italic=italic, name="Calibri")

def center(wrap=True):
    return Alignment(horizontal="center", vertical="center", wrap_text=wrap)

def left(wrap=True):
    return Alignment(horizontal="left", vertical="center", wrap_text=wrap)

# ── RACM data ────────────────────────────────────────────────────────────────
COLUMNS = [
    ("Risk ID",             9),
    ("Audit Area /\nProcess", 18),
    ("Risk Description",    42),
    ("Risk Category",       16),
    ("Inherent\nRisk",      10),
    ("Control ID",          9),
    ("Control Objective",   32),
    ("Control Description", 52),
    ("Control\nType",       12),
    ("Frequency",           12),
    ("Control Owner",       18),
    ("Evidence /\nDocumentation", 30),
    ("Test\nApproach",      14),
    ("Sample\nSize",        8),
    ("Test\nResult",        10),
    ("Exceptions\nNoted",   36),
    ("Control\nEffectiveness", 14),
    ("Residual\nRisk",      10),
    ("Management Response /\nRemediation", 42),
    ("Target\nDate",        11),
    ("Status",              12),
    ("Auditor Notes",       38),
]

RACM_DATA = [
    # ── 1. Financial Reporting ─────────────────────────────────────────────
    (
        "R-01", "Financial\nReporting",
        "Inaccurate or incomplete financial statements due to manual journal entries without adequate review.",
        "Financial", "High",
        "C-01", "Ensure all journal entries are reviewed and approved before posting.",
        "All manual journal entries above $5,000 require dual approval (preparer + senior accountant) in the ERP system before posting. System enforces workflow and timestamps approvals.",
        "Preventive", "Daily", "Controller",
        "ERP approval logs; journal entry register",
        "Walkthrough\n& Sample", "25",
        "Pass", "None",
        "Effective", "Low",
        "No action required. Control is operating effectively.",
        "N/A", "Closed",
        "25 of 25 JEs sampled had proper dual approval within required timeframe."
    ),
    (
        "R-02", "Financial\nReporting",
        "Revenue recognised in the wrong period due to improper cut-off procedures at month-end.",
        "Financial", "High",
        "C-02", "Ensure revenue is recognised in the correct accounting period per ASC 606.",
        "Finance team performs a month-end cut-off review checklist covering all sales invoices within 5 business days before and after period close. Results are reviewed by the CFO.",
        "Detective", "Monthly", "CFO / Finance Manager",
        "Signed cut-off checklist; invoice register; GL detail",
        "Walkthrough\n& Sample", "12",
        "Exception", "2 invoices ($18K combined) posted 2 days after period-end were not reversed and re-dated.",
        "Partially\nEffective", "Medium",
        "Implement system-enforced posting date controls in ERP to reject out-of-period entries without CFO override approval.",
        "2025-03-31", "In Progress",
        "Exceptions in Nov and Dec close. Management has acknowledged finding."
    ),
    (
        "R-03", "Financial\nReporting",
        "Fictitious or unsupported expenses recorded, leading to overstated costs.",
        "Financial", "Medium",
        "C-03", "Detect and prevent recording of unsupported or fictitious expenses.",
        "Automated three-way match in ERP for all purchases >$1,000 (PO, GR, Invoice). Unmatched items are flagged in an exception report reviewed by AP Supervisor weekly.",
        "Detective", "Weekly", "AP Supervisor",
        "Three-way match exception report; approval sign-offs",
        "Sample", "20",
        "Pass", "None",
        "Effective", "Low",
        "All sampled items had valid PO and GR. Exception report reviewed and cleared weekly.",
        "N/A", "Closed",
        "Control well-embedded. No issues noted."
    ),
    # ── 2. IT General Controls ─────────────────────────────────────────────
    (
        "R-04", "IT General\nControls",
        "Unauthorised access to financial systems and sensitive data due to excessive or unreviewed user access rights.",
        "IT", "High",
        "C-04", "Restrict system access to authorised personnel on a need-to-know basis.",
        "Quarterly user access reviews (UAR) conducted by IT Security for all ERP and financial system roles. Managers certify each direct report's access. Terminated employees are removed within 24 hours via HR-IT joiners/movers/leavers process.",
        "Preventive", "Quarterly", "IT Security Manager",
        "UAR certification sign-off; HR termination tickets; access logs",
        "Walkthrough\n& Inquiry", "N/A",
        "Fail", "3 terminated employees retained active ERP access for 7–14 days post-termination. 1 user had Segregation of Duties (SoD) conflict: AP entry + AP approval.",
        "Ineffective", "High",
        "1) Automate de-provisioning via HR system integration. 2) Resolve SoD conflict by reassigning AP approval to a separate role. 3) Review all active accounts for SoD violations.",
        "2025-02-28", "Open",
        "CRITICAL FINDING. Management has escalated to CISO. Interim compensating control: weekly manual review of terminated users."
    ),
    (
        "R-05", "IT General\nControls",
        "Loss of data integrity or availability due to inadequate backup and recovery procedures.",
        "IT", "High",
        "C-05", "Ensure critical data is backed up and can be restored within the RTO/RPO.",
        "Daily automated backups of all production databases to geographically separate cloud storage. Monthly restore tests performed by IT Ops. Results documented and reviewed by IT Manager.",
        "Preventive\n& Detective", "Daily /\nMonthly", "IT Operations Manager",
        "Backup completion logs; monthly restore test report",
        "Walkthrough\n& Inspect", "N/A",
        "Pass", "None",
        "Effective", "Low",
        "No action required.",
        "N/A", "Closed",
        "Last 3 monthly restore tests completed successfully within 4-hour RTO target."
    ),
    (
        "R-06", "IT General\nControls",
        "Unauthorised changes to production systems due to absence of change management controls.",
        "IT", "Medium",
        "C-06", "Ensure all production changes are authorised, tested, and documented.",
        "All production changes require a Change Request (CR) ticket approved by the Change Advisory Board (CAB) before deployment. Emergency changes require post-deployment retrospective approval within 48 hours.",
        "Preventive", "Per Change", "IT Change Manager",
        "CAB meeting minutes; CR tickets in ITSM tool; deployment logs",
        "Sample", "15",
        "Pass", "None",
        "Effective", "Low",
        "15/15 sampled changes had approved CR tickets prior to deployment.",
        "N/A", "Closed",
        "Strong change management discipline observed."
    ),
    # ── 3. Payroll & HR ────────────────────────────────────────────────────
    (
        "R-07", "Payroll\n& HR",
        "Payroll overpayments or ghost employees due to inadequate controls over payroll master data changes.",
        "Financial /\nOperational", "High",
        "C-07", "Prevent unauthorised changes to payroll master data (salary, bank account, new hires).",
        "All payroll master data changes (new hires, terminations, salary changes, bank account updates) require dual approval: HR Business Partner + Payroll Manager. Changes are logged and a monthly payroll variance report (current vs prior period) is reviewed by the CFO.",
        "Preventive\n& Detective", "Per Event\n+ Monthly", "HR Director / CFO",
        "Payroll change log; approval workflows; payroll variance report sign-off",
        "Sample", "20",
        "Pass", "None",
        "Effective", "Low",
        "No exceptions. Variance report effectively caught a test scenario introduced by auditors.",
        "N/A", "Closed",
        "Auditors performed a positive test (introduced a dummy change); control detected it."
    ),
    (
        "R-08", "Payroll\n& HR",
        "Non-compliance with employment regulations (overtime, minimum wage, leave entitlements) resulting in fines or litigation.",
        "Compliance", "Medium",
        "C-08", "Ensure payroll calculations comply with applicable labour laws and regulations.",
        "Payroll system configured with current statutory rates (updated annually or upon regulatory change). Legal/HR reviews regulatory updates quarterly. Annual external payroll compliance review by a third-party labour law firm.",
        "Preventive", "Annual /\nQuarterly", "HR Director / Legal",
        "System configuration settings; annual compliance review report",
        "Inquiry &\nInspect", "N/A",
        "Pass", "None",
        "Effective", "Low",
        "Statutory rates verified as current. FY2024 compliance review report obtained with no material findings.",
        "N/A", "Closed",
        "Next external review due Q3 2025."
    ),
    # ── 4. Procurement & Vendor Management ────────────────────────────────
    (
        "R-09", "Procurement\n& Vendors",
        "Procurement fraud or conflicts of interest due to inadequate vendor onboarding and approval controls.",
        "Financial /\nCompliance", "High",
        "C-09", "Ensure vendors are legitimate, approved, and free from conflicts of interest before payments are made.",
        "All new vendors must complete a vendor registration form, provide business registration and bank details, and be screened against sanctions lists. Vendors with contract value >$50K require additional due diligence and VP approval. Employees declare any vendor relationships annually.",
        "Preventive", "Per Onboarding\n+ Annual", "Procurement Manager",
        "Vendor registration forms; sanction screening results; conflict of interest declarations",
        "Sample", "15",
        "Exception", "2 of 15 vendors onboarded in Q3 had no evidence of sanctions screening. One vendor ($120K contract) lacked required VP approval.",
        "Partially\nEffective", "Medium",
        "1) Retroactively screen the 2 vendors. 2) Obtain VP approval for the $120K vendor. 3) Update procurement system to block vendor activation without completed screening and required approvals.",
        "2025-02-15", "In Progress",
        "Management agrees with finding. System fix is in UAT. Interim manual checklist implemented."
    ),
    (
        "R-10", "Procurement\n& Vendors",
        "Excessive or unauthorized spending due to absence of purchase approval limits.",
        "Financial", "Medium",
        "C-10", "Ensure all purchases are authorised within defined delegation of authority limits.",
        "Delegation of Authority (DoA) policy defines approval thresholds by role. ERP enforces these limits and escalates for higher-value purchases. Policy reviewed and approved by Board annually.",
        "Preventive", "Per Transaction", "CFO / Procurement",
        "DoA policy; ERP approval workflow configuration; Board approval minutes",
        "Walkthrough\n& Sample", "20",
        "Pass", "None",
        "Effective", "Low",
        "All 20 sampled POs had approvals consistent with the DoA matrix.",
        "N/A", "Closed",
        "ERP configuration correctly mirrors DoA policy thresholds."
    ),
    # ── 5. Compliance & Regulatory ─────────────────────────────────────────
    (
        "R-11", "Compliance\n& Regulatory",
        "Data privacy breaches due to non-compliance with GDPR / applicable data protection regulations.",
        "Compliance /\nIT", "High",
        "C-11", "Protect personal data in accordance with GDPR and company data privacy policy.",
        "Data Protection Officer (DPO) maintains a Record of Processing Activities (RoPA). Privacy Impact Assessments (PIAs) conducted for new data processing activities. Annual staff data privacy training mandatory for all employees. External DPA audit conducted annually.",
        "Preventive", "Annual /\nPer Project", "DPO",
        "RoPA; completed PIAs; training completion records; DPA audit report",
        "Inquiry &\nInspect", "N/A",
        "Exception", "Training completion rate was 78% (target: 100%). 3 new data processing activities launched in Q2 without a completed PIA.",
        "Partially\nEffective", "High",
        "1) Mandatory remedial training for non-compliant staff with manager escalation. 2) Retroactive PIAs for the 3 processing activities. 3) Add PIA gate to project kick-off checklist.",
        "2025-03-15", "Open",
        "SIGNIFICANT FINDING given GDPR exposure. DPO has been formally notified. Board Risk Committee to be updated."
    ),
    (
        "R-12", "Compliance\n& Regulatory",
        "Anti-money laundering (AML) violations due to inadequate customer due diligence (KYC) procedures.",
        "Compliance", "Medium",
        "C-12", "Ensure all customers are subject to appropriate KYC checks before onboarding.",
        "KYC policy mandates identity verification, beneficial ownership identification, and PEP/sanctions screening for all new customers. Enhanced Due Diligence (EDD) for high-risk customers. Compliance team reviews KYC files quarterly.",
        "Preventive", "Per Onboarding\n+ Quarterly", "Chief Compliance Officer",
        "KYC files; screening results; EDD reports; quarterly compliance review",
        "Sample", "20",
        "Pass", "None",
        "Effective", "Low",
        "20/20 sampled customer files had complete KYC documentation and evidence of sanctions screening.",
        "N/A", "Closed",
        "Robust KYC process. No exceptions noted."
    ),
    # ── 6. Operations & Business Continuity ───────────────────────────────
    (
        "R-13", "Operations\n& BCP",
        "Prolonged business disruption due to an inadequate Business Continuity Plan (BCP) and Disaster Recovery (DR) plan.",
        "Operational", "Medium",
        "C-13", "Ensure the company can continue critical operations in the event of a major disruption.",
        "BCP and DR plans documented and approved by the Board annually. BCP desktop exercise conducted semi-annually. Full DR failover test conducted annually. Results and gaps documented and remediated.",
        "Preventive\n& Detective", "Annual /\nSemi-Annual", "COO / IT Director",
        "BCP/DR documents; Board approval; exercise reports; gap tracker",
        "Inspect &\nInquiry", "N/A",
        "Exception", "Last full DR failover test (conducted Aug 2024) exceeded the 4-hour RTO target by 2.5 hours for the customer portal system.",
        "Partially\nEffective", "Medium",
        "Root cause analysis completed. Infrastructure upgrade to reduce DR failover time scheduled for Q1 2025. Re-test after upgrade.",
        "2025-04-30", "In Progress",
        "Management is actively addressing the gap. Interim workaround documented: manual customer service process for portal downtime."
    ),
    (
        "R-14", "Operations\n& BCP",
        "Product quality failures and customer dissatisfaction due to inadequate quality assurance processes.",
        "Operational", "Medium",
        "C-14", "Ensure software releases meet quality standards before deployment to production.",
        "All software releases must pass automated regression testing (min 95% pass rate) and User Acceptance Testing (UAT) sign-off by the Product Owner before production deployment. Critical defects must be resolved before release.",
        "Preventive", "Per Release", "QA Lead / Product Owner",
        "Test reports; UAT sign-off; defect tracker; release notes",
        "Sample", "10 releases",
        "Pass", "None",
        "Effective", "Low",
        "All 10 releases sampled had automated test reports above 95% threshold and UAT sign-off.",
        "N/A", "Closed",
        "Mature QA process in place. No exceptions noted."
    ),
]

RISK_COLOR = {
    "High":   (CLR["risk_high"],    CLR["risk_high_bg"]),
    "Medium": (CLR["risk_medium"],  CLR["risk_medium_bg"]),
    "Low":    (CLR["risk_low"],     CLR["risk_low_bg"]),
}
RESULT_COLOR = {
    "Pass":      (CLR["pass"],      CLR["pass_bg"]),
    "Fail":      (CLR["fail"],      CLR["fail_bg"]),
    "Exception": (CLR["exception"], CLR["exception_bg"]),
}
EFFECTIVENESS_COLOR = {
    "Effective":          CLR["effective"],
    "Partially\nEffective": CLR["partial"],
    "Ineffective":        CLR["ineffective"],
}
STATUS_COLOR = {
    "Closed":     (CLR["pass"],      CLR["pass_bg"]),
    "Open":       (CLR["fail"],      CLR["fail_bg"]),
    "In Progress":(CLR["exception"], CLR["exception_bg"]),
}


def build_racm(wb):
    ws = wb.active
    ws.title = "RACM"
    ws.sheet_view.showGridLines = False
    ws.freeze_panes = "A4"   # freeze title rows

    # ── Title rows ────────────────────────────────────────────────────────
    ws.merge_cells("A1:V1")
    title_cell = ws["A1"]
    title_cell.value = "RISK AND CONTROL MATRIX (RACM)"
    title_cell.font = make_font(bold=True, color=CLR["header_fg"], size=14)
    title_cell.fill = make_fill(CLR["header_bg"])
    title_cell.alignment = center()
    ws.row_dimensions[1].height = 28

    ws.merge_cells("A2:V2")
    sub_cell = ws["A2"]
    sub_cell.value = (
        "Entity: TechNova Solutions Inc.  |  Audit Period: FY 2025  |  "
        "Prepared by: Internal Audit Dept.  |  Date: 2025-02-21  |  "
        "Status: DRAFT"
    )
    sub_cell.font = make_font(bold=False, color=CLR["header_fg"], size=9, italic=True)
    sub_cell.fill = make_fill(CLR["subheader_bg"])
    sub_cell.alignment = center()
    ws.row_dimensions[2].height = 18

    # blank separator row
    ws.row_dimensions[3].height = 4

    # ── Column headers ────────────────────────────────────────────────────
    header_row = 4
    for col_idx, (col_name, col_width) in enumerate(COLUMNS, start=1):
        col_letter = get_column_letter(col_idx)
        cell = ws.cell(row=header_row, column=col_idx, value=col_name)
        cell.font = make_font(bold=True, color=CLR["header_fg"], size=9)
        cell.fill = make_fill(CLR["header_bg"])
        cell.alignment = center()
        cell.border = make_border()
        ws.column_dimensions[col_letter].width = col_width
    ws.row_dimensions[header_row].height = 36

    # ── Data rows ─────────────────────────────────────────────────────────
    for row_idx, row_data in enumerate(RACM_DATA, start=5):
        is_alt = (row_idx % 2 == 0)
        base_fill = make_fill(CLR["alt_row"]) if is_alt else None

        for col_idx, value in enumerate(row_data, start=1):
            cell = ws.cell(row=row_idx, column=col_idx, value=value)
            cell.font = make_font(size=9)
            cell.border = make_border()

            # default alignment
            if col_idx in (3, 7, 8, 11, 12, 16, 19, 22):  # description cols
                cell.alignment = left(wrap=True)
            else:
                cell.alignment = center(wrap=True)

            # default fill
            if base_fill:
                cell.fill = base_fill

            # ── Conditional formatting by column ──────────────────────────
            col_name = COLUMNS[col_idx - 1][0]

            # Inherent Risk (col 5) & Residual Risk (col 18)
            if col_idx in (5, 18):
                risk = value.strip()
                if risk in RISK_COLOR:
                    fg, bg = RISK_COLOR[risk]
                    cell.font = make_font(bold=True, color=fg, size=9)
                    cell.fill = make_fill(bg)

            # Test Result (col 15)
            if col_idx == 15:
                result = value.strip()
                if result in RESULT_COLOR:
                    fg, bg = RESULT_COLOR[result]
                    cell.font = make_font(bold=True, color=fg, size=9)
                    cell.fill = make_fill(bg)

            # Control Effectiveness (col 17)
            if col_idx == 17:
                eff = value.strip()
                if eff in EFFECTIVENESS_COLOR:
                    fg = EFFECTIVENESS_COLOR[eff]
                    cell.font = make_font(bold=True, color=fg, size=9)

            # Status (col 21)
            if col_idx == 21:
                status = value.strip()
                if status in STATUS_COLOR:
                    fg, bg = STATUS_COLOR[status]
                    cell.font = make_font(bold=True, color=fg, size=9)
                    cell.fill = make_fill(bg)

        ws.row_dimensions[row_idx].height = 80

    return ws


def build_summary(wb):
    ws = wb.create_sheet("Executive Summary")
    ws.sheet_view.showGridLines = False
    ws.column_dimensions["A"].width = 32
    ws.column_dimensions["B"].width = 14
    ws.column_dimensions["C"].width = 14
    ws.column_dimensions["D"].width = 14

    # title
    ws.merge_cells("A1:D1")
    t = ws["A1"]
    t.value = "RACM – EXECUTIVE SUMMARY"
    t.font = make_font(bold=True, color=CLR["header_fg"], size=13)
    t.fill = make_fill(CLR["header_bg"])
    t.alignment = center()
    ws.row_dimensions[1].height = 26

    ws.merge_cells("A2:D2")
    s = ws["A2"]
    s.value = "TechNova Solutions Inc.  |  FY 2025  |  Internal Audit"
    s.font = make_font(italic=True, color=CLR["header_fg"], size=9)
    s.fill = make_fill(CLR["subheader_bg"])
    s.alignment = center()
    ws.row_dimensions[2].height = 16

    # ── Risk summary table ────────────────────────────────────────────────
    headers = ["Category", "High Risk", "Medium Risk", "Low Risk"]
    risk_data = [
        ("Financial Reporting",     2, 1, 0),
        ("IT General Controls",     2, 1, 0),
        ("Payroll & HR",            1, 1, 0),
        ("Procurement & Vendors",   1, 1, 0),
        ("Compliance & Regulatory", 2, 1, 0),  # R-11 High, R-12 Low actually pass
        ("Operations & BCP",        0, 2, 0),
        ("TOTAL",                   8, 7, 0),
    ]

    start_row = 4
    for col_idx, hdr in enumerate(headers, start=1):
        cell = ws.cell(row=start_row, column=col_idx, value=hdr)
        cell.font = make_font(bold=True, color=CLR["header_fg"], size=10)
        cell.fill = make_fill(CLR["subheader_bg"])
        cell.alignment = center()
        cell.border = make_border()

    for row_offset, (cat, h, m, l) in enumerate(risk_data, start=1):
        is_total = (cat == "TOTAL")
        for col_idx, val in enumerate([cat, h, m, l], start=1):
            cell = ws.cell(row=start_row + row_offset, column=col_idx, value=val)
            cell.border = make_border()
            cell.alignment = center()
            if is_total:
                cell.font = make_font(bold=True, size=10)
                cell.fill = make_fill(CLR["alt_row"])
            else:
                cell.font = make_font(size=10)
            if col_idx == 2 and h > 0:
                cell.font = make_font(bold=is_total, color=CLR["risk_high"], size=10)
                cell.fill = make_fill(CLR["risk_high_bg"])
            elif col_idx == 3 and m > 0:
                cell.font = make_font(bold=is_total, color=CLR["risk_medium"], size=10)
                cell.fill = make_fill(CLR["risk_medium_bg"])

    ws.row_dimensions[start_row].height = 20

    # ── Control effectiveness summary ─────────────────────────────────────
    eff_start = start_row + len(risk_data) + 2
    ws.merge_cells(f"A{eff_start}:D{eff_start}")
    e = ws[f"A{eff_start}"]
    e.value = "CONTROL EFFECTIVENESS SUMMARY"
    e.font = make_font(bold=True, color=CLR["header_fg"], size=10)
    e.fill = make_fill(CLR["subheader_bg"])
    e.alignment = center()

    eff_data = [
        ("Effective",            9, "Adequate. No remediation required."),
        ("Partially Effective",  4, "Remediation in progress / management action required."),
        ("Ineffective",          1, "CRITICAL – Immediate remediation required."),
    ]
    eff_headers = ["Effectiveness", "# Controls", "Implication"]
    for col_idx, hdr in enumerate(eff_headers, start=1):
        cell = ws.cell(row=eff_start + 1, column=col_idx, value=hdr)
        cell.font = make_font(bold=True, color=CLR["header_fg"], size=10)
        cell.fill = make_fill(CLR["header_bg"])
        cell.alignment = center()
        cell.border = make_border()

    for row_offset, (label, count, note) in enumerate(eff_data, start=2):
        colors = {
            "Effective": (CLR["pass"], CLR["pass_bg"]),
            "Partially Effective": (CLR["exception"], CLR["exception_bg"]),
            "Ineffective": (CLR["fail"], CLR["fail_bg"]),
        }
        fg, bg = colors[label]
        for col_idx, val in enumerate([label, count, note], start=1):
            cell = ws.cell(row=eff_start + row_offset, column=col_idx, value=val)
            cell.font = make_font(bold=(col_idx == 1), color=fg, size=10)
            cell.fill = make_fill(bg)
            cell.alignment = left() if col_idx == 3 else center()
            cell.border = make_border()

    ws.column_dimensions["C"].width = 55  # widen implication col

    # ── Open findings ─────────────────────────────────────────────────────
    find_start = eff_start + len(eff_data) + 3
    ws.merge_cells(f"A{find_start}:D{find_start}")
    f = ws[f"A{find_start}"]
    f.value = "OPEN & IN-PROGRESS FINDINGS"
    f.font = make_font(bold=True, color=CLR["header_fg"], size=10)
    f.fill = make_fill(CLR["subheader_bg"])
    f.alignment = center()

    open_findings = [
        ("R-04 / C-04", "HIGH", "Terminated users retained ERP access; SoD conflict in AP.", "2025-02-28"),
        ("R-11 / C-11", "HIGH", "GDPR: 78% training completion; 3 PIAs missing.", "2025-03-15"),
        ("R-02 / C-02", "MEDIUM", "Revenue cut-off: 2 invoices posted in wrong period.", "2025-03-31"),
        ("R-09 / C-09", "MEDIUM", "Vendor onboarding: missing sanctions screening & VP approval.", "2025-02-15"),
        ("R-13 / C-13", "MEDIUM", "DR failover test exceeded RTO by 2.5 hours.", "2025-04-30"),
    ]
    find_hdrs = ["Risk / Control", "Severity", "Description", "Target Date"]
    for col_idx, hdr in enumerate(find_hdrs, start=1):
        cell = ws.cell(row=find_start + 1, column=col_idx, value=hdr)
        cell.font = make_font(bold=True, color=CLR["header_fg"], size=10)
        cell.fill = make_fill(CLR["header_bg"])
        cell.alignment = center()
        cell.border = make_border()

    for row_offset, (ref, sev, desc, dt) in enumerate(open_findings, start=2):
        sev_colors = {
            "HIGH": (CLR["fail"], CLR["fail_bg"]),
            "MEDIUM": (CLR["exception"], CLR["exception_bg"]),
        }
        fg, bg = sev_colors.get(sev, ("000000", "FFFFFF"))
        for col_idx, val in enumerate([ref, sev, desc, dt], start=1):
            cell = ws.cell(row=find_start + row_offset, column=col_idx, value=val)
            cell.border = make_border()
            cell.alignment = left(wrap=True) if col_idx == 3 else center()
            if col_idx == 2:
                cell.font = make_font(bold=True, color=fg, size=10)
                cell.fill = make_fill(bg)
            else:
                cell.font = make_font(size=10)
        ws.row_dimensions[find_start + row_offset].height = 30

    return ws


def build_legend(wb):
    ws = wb.create_sheet("Legend & Definitions")
    ws.sheet_view.showGridLines = False
    ws.column_dimensions["A"].width = 22
    ws.column_dimensions["B"].width = 55

    ws.merge_cells("A1:B1")
    t = ws["A1"]
    t.value = "LEGEND & DEFINITIONS"
    t.font = make_font(bold=True, color=CLR["header_fg"], size=12)
    t.fill = make_fill(CLR["header_bg"])
    t.alignment = center()

    defs = [
        ("TERM", "DEFINITION"),
        ("Inherent Risk", "The level of risk BEFORE considering any controls."),
        ("Residual Risk", "The level of risk AFTER considering the effectiveness of controls."),
        ("Preventive Control", "Designed to prevent an error or irregularity from occurring."),
        ("Detective Control", "Designed to identify errors or irregularities AFTER they occur."),
        ("Corrective Control", "Designed to correct errors or irregularities once detected."),
        ("Risk Rating – High", "Likelihood x Impact = Significant; requires immediate attention."),
        ("Risk Rating – Medium", "Likelihood x Impact = Moderate; requires management attention."),
        ("Risk Rating – Low", "Likelihood x Impact = Minor; monitor periodically."),
        ("Test Result – Pass", "Control operating effectively; no exceptions noted."),
        ("Test Result – Exception", "Control deviations noted; requires management response."),
        ("Test Result – Fail", "Control not operating; immediate remediation required."),
        ("Effective", "Control consistently prevents/detects the risk it is designed for."),
        ("Partially Effective", "Control has gaps or operates inconsistently."),
        ("Ineffective", "Control is absent or completely fails to address the risk."),
        ("SoD", "Segregation of Duties – separation of incompatible functions."),
        ("ERP", "Enterprise Resource Planning system."),
        ("UAR", "User Access Review."),
        ("PIA", "Privacy Impact Assessment."),
        ("KYC", "Know Your Customer – customer due diligence process."),
        ("BCP / DR", "Business Continuity Plan / Disaster Recovery."),
        ("RTO", "Recovery Time Objective – max acceptable downtime."),
        ("RPO", "Recovery Point Objective – max acceptable data loss."),
        ("DoA", "Delegation of Authority – approved spending limits by role."),
        ("CAB", "Change Advisory Board – authorises IT production changes."),
    ]

    for row_idx, (term, definition) in enumerate(defs, start=2):
        is_header = (term == "TERM")
        cell_a = ws.cell(row=row_idx, column=1, value=term)
        cell_b = ws.cell(row=row_idx, column=2, value=definition)
        for cell in (cell_a, cell_b):
            cell.font = make_font(bold=is_header, color=CLR["header_fg"] if is_header else "000000", size=10)
            cell.fill = make_fill(CLR["subheader_bg"]) if is_header else (make_fill(CLR["alt_row"]) if row_idx % 2 == 0 else PatternFill())
            cell.alignment = left()
            cell.border = make_border()


def main():
    wb = Workbook()
    build_racm(wb)
    build_summary(wb)
    build_legend(wb)

    output_path = "RACM_TechNova_FY2025.xlsx"
    wb.save(output_path)
    print(f"[OK] RACM saved to: {output_path}")
    print(f"  Sheets: {[ws.title for ws in wb.worksheets]}")
    print(f"  Rows of data: {len(RACM_DATA)} controls across 6 audit areas")


if __name__ == "__main__":
    main()
