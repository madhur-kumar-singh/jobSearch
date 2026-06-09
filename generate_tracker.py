"""
Cold-Outreach Job Search Tracker Generator
Role: Data Engineer (Snowflake) | Experience: 3-6 years
Location: Remote India, Remote Global, Delhi NCR

Generates a fully-formatted .xlsx file with 5 sheets:
1. Company Target List (50 pre-filled companies)
2. Contact Tracker (with send status columns)
3. Outreach Log
4. Email Templates
5. Dashboard
"""

import openpyxl
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import CellIsRule
from copy import copy

OUTPUT_FILE = "Cold_Outreach_Tracker_DataEngineer.xlsx"

# ─── Colors ────────────────────────────────────────────────────────────────────
HEADER_FILL = PatternFill(start_color="1F4E79", end_color="1F4E79", fill_type="solid")
HEADER_FONT = Font(bold=True, color="FFFFFF", size=11)
SUBHEADER_FILL = PatternFill(start_color="D6E4F0", end_color="D6E4F0", fill_type="solid")
THIN_BORDER = Border(
    left=Side(style="thin"),
    right=Side(style="thin"),
    top=Side(style="thin"),
    bottom=Side(style="thin"),
)

# Conditional formatting colors
GREEN_FILL = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
YELLOW_FILL = PatternFill(start_color="FFEB9C", end_color="FFEB9C", fill_type="solid")
RED_FILL = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
BLUE_FILL = PatternFill(start_color="BDD7EE", end_color="BDD7EE", fill_type="solid")


def style_header_row(ws, num_cols):
    """Apply header styling and freeze panes."""
    for col in range(1, num_cols + 1):
        cell = ws.cell(row=1, column=col)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = THIN_BORDER
    ws.freeze_panes = "A2"


def auto_adjust_width(ws):
    """Auto-adjust column widths based on content."""
    for col in ws.columns:
        max_length = 0
        col_letter = get_column_letter(col[0].column)
        for cell in col:
            if cell.value:
                max_length = max(max_length, len(str(cell.value)))
        adjusted_width = min(max_length + 4, 45)
        ws.column_dimensions[col_letter].width = adjusted_width


# ═══════════════════════════════════════════════════════════════════════════════
# SHEET 1: Company Target List
# ═══════════════════════════════════════════════════════════════════════════════

COMPANIES = [
    # (Company, Type, Industry, HQ Location, Remote Policy, Career URL, Snowflake Usage, Priority)
    ("Snowflake", "Big Tech", "Cloud Data Platform", "Bozeman, MT / Remote", "Remote Global", "https://careers.snowflake.com", "Core Product", "High"),
    ("dbt Labs", "Funded Startup", "Data Transformation", "Philadelphia / Remote", "Remote Global", "https://www.getdbt.com/careers", "Core Integration", "High"),
    ("Fivetran", "Unicorn", "Data Integration", "Oakland / Remote", "Remote Global", "https://www.fivetran.com/careers", "Core Integration", "High"),
    ("Databricks", "Unicorn", "Data & AI Platform", "San Francisco / Remote", "Remote Global", "https://www.databricks.com/company/careers", "Competitor/Partner", "High"),
    ("Atlan", "Funded Startup", "Data Catalog", "New Delhi, India", "Remote India", "https://www.atlan.com/careers", "Known User", "High"),
    ("Hevo Data", "Funded Startup", "Data Pipeline", "Bangalore, India", "Remote India", "https://hevodata.com/careers", "Known Integration", "High"),
    ("Monte Carlo", "Funded Startup", "Data Observability", "San Francisco / Remote", "Remote Global", "https://www.montecarlodata.com/careers", "Core Integration", "High"),
    ("Confluent", "Big Tech", "Data Streaming", "Mountain View / Remote", "Remote Global", "https://www.confluent.io/careers", "Known Integration", "High"),
    ("Informatica", "Big Tech", "Data Integration", "Redwood City / India", "Hybrid Delhi NCR", "https://www.informatica.com/about-us/careers.html", "Known User", "High"),
    ("ThoughtSpot", "Unicorn", "Analytics/BI", "Sunnyvale / India", "Hybrid Delhi NCR", "https://www.thoughtspot.com/careers", "Known Integration", "High"),
    ("Razorpay", "Unicorn", "Fintech", "Bangalore, India", "Remote India", "https://razorpay.com/careers", "Likely User", "High"),
    ("PhonePe", "Unicorn", "Fintech", "Bangalore, India", "Remote India", "https://www.phonepe.com/careers", "Likely User", "Medium"),
    ("CRED", "Unicorn", "Fintech", "Bangalore, India", "Remote India", "https://careers.cred.club", "Likely User", "Medium"),
    ("Flipkart", "Big Tech", "E-commerce", "Bangalore, India", "Remote India", "https://www.flipkartcareers.com", "Likely User", "Medium"),
    ("Swiggy", "Unicorn", "Food/Logistics", "Bangalore, India", "Remote India", "https://careers.swiggy.com", "Likely User", "Medium"),
    ("Meesho", "Unicorn", "E-commerce", "Bangalore, India", "Remote India", "https://meesho.io/careers", "Likely User", "Medium"),
    ("Groww", "Unicorn", "Fintech", "Bangalore, India", "Remote India", "https://groww.in/careers", "Likely User", "Medium"),
    ("Zerodha", "Unicorn", "Fintech", "Bangalore, India", "Remote India", "https://zerodha.com/careers", "Unknown", "Medium"),
    ("Google", "Big Tech", "Technology", "Multiple / India", "Hybrid Delhi NCR", "https://careers.google.com", "Competitor (BigQuery)", "Medium"),
    ("Microsoft", "Big Tech", "Technology", "Multiple / India", "Hybrid Delhi NCR", "https://careers.microsoft.com", "Partner (Azure+Snowflake)", "High"),
    ("Amazon (AWS)", "Big Tech", "Cloud", "Multiple / India", "Hybrid Delhi NCR", "https://www.amazon.jobs", "Competitor (Redshift)", "Medium"),
    ("Meta", "Big Tech", "Technology", "Multiple / Remote", "Remote Global", "https://www.metacareers.com", "Unknown", "Low"),
    ("Uber", "Big Tech", "Transportation/Tech", "San Francisco / India", "Remote India", "https://www.uber.com/careers", "Known User", "High"),
    ("Netflix", "Big Tech", "Entertainment/Tech", "Los Gatos / Remote", "Remote Global", "https://jobs.netflix.com", "Known User", "Medium"),
    ("Salesforce", "Big Tech", "CRM/Cloud", "San Francisco / India", "Hybrid Delhi NCR", "https://www.salesforce.com/company/careers", "Known User", "High"),
    ("Walmart Global Tech", "Big Tech", "Retail/Tech", "Bangalore, India", "Remote India", "https://careers.walmart.com", "Known User", "High"),
    ("Target", "Big Tech", "Retail/Tech", "Bangalore, India", "Remote India", "https://corporate.target.com/careers", "Known User", "Medium"),
    ("JP Morgan Chase", "Big Tech", "Banking/Finance", "Multiple / India", "Hybrid Delhi NCR", "https://careers.jpmorgan.com", "Known User", "Medium"),
    ("Goldman Sachs", "Big Tech", "Banking/Finance", "Bangalore / Delhi NCR", "Hybrid Delhi NCR", "https://www.goldmansachs.com/careers", "Known User", "Medium"),
    ("Atlassian", "Big Tech", "Developer Tools", "Sydney / Remote", "Remote Global", "https://www.atlassian.com/company/careers", "Likely User", "Medium"),
    ("GitLab", "Remote Global", "DevOps", "Remote-first", "Remote Global", "https://about.gitlab.com/jobs", "Known User", "High"),
    ("Automattic", "Remote Global", "Web/WordPress", "Remote-first", "Remote Global", "https://automattic.com/work-with-us", "Unknown", "Low"),
    ("Zapier", "Remote Global", "Automation", "Remote-first", "Remote Global", "https://zapier.com/jobs", "Likely User", "Medium"),
    ("Deel", "Remote Global", "HR Tech", "Remote-first", "Remote Global", "https://www.deel.com/careers", "Likely User", "Medium"),
    ("Canonical", "Remote Global", "Open Source/Cloud", "Remote-first", "Remote Global", "https://canonical.com/careers", "Unknown", "Low"),
    ("Fractal Analytics", "Mid-size Product", "Analytics/AI", "Mumbai / Delhi NCR", "Hybrid Delhi NCR", "https://fractal.ai/careers", "Known User", "High"),
    ("Tiger Analytics", "Mid-size Product", "Analytics/AI", "Chennai / Remote", "Remote India", "https://www.tigeranalytics.com/careers", "Known User", "Medium"),
    ("Tredence", "Mid-size Product", "Analytics/AI", "Bangalore / Remote", "Remote India", "https://www.tredence.com/careers", "Known User", "Medium"),
    ("Mu Sigma", "Mid-size Product", "Analytics", "Bangalore, India", "Remote India", "https://www.mu-sigma.com/careers", "Likely User", "Low"),
    ("Airbyte", "Funded Startup", "Data Integration", "San Francisco / Remote", "Remote Global", "https://airbyte.com/careers", "Known Integration", "High"),
    ("Great Expectations", "Funded Startup", "Data Quality", "Remote-first", "Remote Global", "https://greatexpectations.io/careers", "Known Integration", "Medium"),
    ("5X", "Funded Startup", "Data Platform", "San Francisco / India", "Remote India", "https://www.5x.co/careers", "Known Integration", "High"),
    ("Sigmoid", "Mid-size Product", "Data Engineering", "Bangalore / US", "Remote India", "https://www.sigmoid.com/careers", "Known User", "Medium"),
    ("Hasura", "Funded Startup", "GraphQL/Data", "Bangalore / Remote", "Remote India", "https://hasura.io/careers", "Likely User", "Medium"),
    ("Freshworks", "Unicorn", "SaaS/CRM", "Chennai / India", "Remote India", "https://www.freshworks.com/careers", "Likely User", "Medium"),
    ("Postman", "Unicorn", "Developer Tools", "Bangalore, India", "Remote India", "https://www.postman.com/careers", "Unknown", "Low"),
    ("Deloitte (USI)", "Consulting", "Professional Services", "Multiple / Delhi NCR", "Hybrid Delhi NCR", "https://www2.deloitte.com/careers", "Known User", "Medium"),
    ("McKinsey (QuantumBlack)", "Consulting", "AI/Analytics", "Multiple / India", "Hybrid Delhi NCR", "https://www.mckinsey.com/careers", "Likely User", "Medium"),
    ("Accenture (Data & AI)", "Consulting", "Technology Services", "Multiple / Delhi NCR", "Hybrid Delhi NCR", "https://www.accenture.com/careers", "Known User", "Low"),
    ("Cloudera", "Big Tech", "Data Platform", "Remote / India", "Remote India", "https://www.cloudera.com/careers", "Competitor/Partner", "Medium"),
]

SHEET1_HEADERS = [
    "S.No", "Company Name", "Company Type", "Industry", "HQ Location",
    "Remote Policy", "Career Page URL", "Snowflake Usage", "Priority",
    "Status", "Notes"
]


def create_company_target_list(wb):
    ws = wb.active
    ws.title = "Company Target List"

    # Headers
    for col, header in enumerate(SHEET1_HEADERS, 1):
        ws.cell(row=1, column=col, value=header)
    style_header_row(ws, len(SHEET1_HEADERS))

    # Data
    for idx, company in enumerate(COMPANIES, 1):
        row = idx + 1
        ws.cell(row=row, column=1, value=idx)
        for col, val in enumerate(company, 2):
            cell = ws.cell(row=row, column=col, value=val)
            cell.border = THIN_BORDER
            # Make URLs clickable
            if col == 7 and val.startswith("http"):
                cell.hyperlink = val
                cell.font = Font(color="0563C1", underline="single")

    # Data Validations
    status_dv = DataValidation(
        type="list",
        formula1='"Not Started,Researching,Contacts Found,Outreach Sent,Responded,Interview,Offer,Rejected"',
        allow_blank=True
    )
    status_dv.error = "Please select a valid status"
    ws.add_data_validation(status_dv)
    status_dv.add(f"J2:J{len(COMPANIES)+1}")

    priority_dv = DataValidation(
        type="list",
        formula1='"High,Medium,Low"',
        allow_blank=True
    )
    ws.add_data_validation(priority_dv)
    priority_dv.add(f"I2:I{len(COMPANIES)+1}")

    remote_dv = DataValidation(
        type="list",
        formula1='"Remote India,Remote Global,Hybrid Delhi NCR,On-site Delhi NCR,Hybrid Other,On-site Other"',
        allow_blank=True
    )
    ws.add_data_validation(remote_dv)
    remote_dv.add(f"F2:F{len(COMPANIES)+1}")

    snowflake_dv = DataValidation(
        type="list",
        formula1='"Core Product,Core Integration,Known User,Likely User,Competitor/Partner,Unknown"',
        allow_blank=True
    )
    ws.add_data_validation(snowflake_dv)
    snowflake_dv.add(f"H2:H{len(COMPANIES)+1}")

    # Conditional formatting on Status column (J)
    ws.conditional_formatting.add(
        f"J2:J{len(COMPANIES)+1}",
        CellIsRule(operator="equal", formula=['"Responded"'], fill=GREEN_FILL)
    )
    ws.conditional_formatting.add(
        f"J2:J{len(COMPANIES)+1}",
        CellIsRule(operator="equal", formula=['"Interview"'], fill=GREEN_FILL)
    )
    ws.conditional_formatting.add(
        f"J2:J{len(COMPANIES)+1}",
        CellIsRule(operator="equal", formula=['"Outreach Sent"'], fill=YELLOW_FILL)
    )
    ws.conditional_formatting.add(
        f"J2:J{len(COMPANIES)+1}",
        CellIsRule(operator="equal", formula=['"Rejected"'], fill=RED_FILL)
    )

    # Conditional formatting on Priority column (I)
    ws.conditional_formatting.add(
        f"I2:I{len(COMPANIES)+1}",
        CellIsRule(operator="equal", formula=['"High"'], fill=GREEN_FILL)
    )
    ws.conditional_formatting.add(
        f"I2:I{len(COMPANIES)+1}",
        CellIsRule(operator="equal", formula=['"Low"'], fill=RED_FILL)
    )

    auto_adjust_width(ws)
    return ws


# ═══════════════════════════════════════════════════════════════════════════════
# SHEET 2: Contact Tracker (with Send Status columns)
# ═══════════════════════════════════════════════════════════════════════════════

SHEET2_HEADERS = [
    "S.No", "Company Name", "Contact Name", "Title/Role", "LinkedIn URL",
    "Email", "Email Verified", "Email Finder Tool", "Connection Request Sent",
    "Send Status", "Sent Date", "Error Message", "Notes"
]


def create_contact_tracker(wb):
    ws = wb.create_sheet("Contact Tracker")

    for col, header in enumerate(SHEET2_HEADERS, 1):
        ws.cell(row=1, column=col, value=header)
    style_header_row(ws, len(SHEET2_HEADERS))

    # Pre-fill row numbers (100 rows for contacts)
    for i in range(1, 101):
        ws.cell(row=i + 1, column=1, value=i)

    # Data Validations
    verified_dv = DataValidation(
        type="list", formula1='"Yes,No,Bounced"', allow_blank=True
    )
    ws.add_data_validation(verified_dv)
    verified_dv.add("G2:G101")

    tool_dv = DataValidation(
        type="list",
        formula1='"Hunter,Snov,RocketReach,FindThatLead,Mailtester,LinkedIn,Manual,Other"',
        allow_blank=True
    )
    ws.add_data_validation(tool_dv)
    tool_dv.add("H2:H101")

    role_dv = DataValidation(
        type="list",
        formula1='"Recruiter,TA Lead,Engineering Manager,Data Team Lead,HR,Hiring Manager,CTO,Other"',
        allow_blank=True
    )
    ws.add_data_validation(role_dv)
    role_dv.add("D2:D101")

    send_status_dv = DataValidation(
        type="list",
        formula1='"Not Sent,Sent,Failed"',
        allow_blank=True
    )
    ws.add_data_validation(send_status_dv)
    send_status_dv.add("J2:J101")

    # Conditional formatting on Send Status (J)
    ws.conditional_formatting.add(
        "J2:J101",
        CellIsRule(operator="equal", formula=['"Sent"'], fill=GREEN_FILL)
    )
    ws.conditional_formatting.add(
        "J2:J101",
        CellIsRule(operator="equal", formula=['"Failed"'], fill=RED_FILL)
    )
    ws.conditional_formatting.add(
        "J2:J101",
        CellIsRule(operator="equal", formula=['"Not Sent"'], fill=YELLOW_FILL)
    )

    auto_adjust_width(ws)
    return ws


# ═══════════════════════════════════════════════════════════════════════════════
# SHEET 3: Outreach Log
# ═══════════════════════════════════════════════════════════════════════════════

SHEET3_HEADERS = [
    "S.No", "Company Name", "Contact Name", "Email Used", "Date Sent",
    "Subject Line", "Personalized Hook", "Mail Merge Tool",
    "Follow-up 1 Date", "Follow-up 2 Date", "Response Status",
    "Next Action", "Notes"
]


def create_outreach_log(wb):
    ws = wb.create_sheet("Outreach Log")

    for col, header in enumerate(SHEET3_HEADERS, 1):
        ws.cell(row=1, column=col, value=header)
    style_header_row(ws, len(SHEET3_HEADERS))

    for i in range(1, 101):
        ws.cell(row=i + 1, column=1, value=i)

    # Data Validations
    tool_dv = DataValidation(
        type="list",
        formula1='"YAMM,GMass,Mailmeteor,Manual Gmail,Other"',
        allow_blank=True
    )
    ws.add_data_validation(tool_dv)
    tool_dv.add("H2:H101")

    response_dv = DataValidation(
        type="list",
        formula1='"No Reply,Opened,Replied - Positive,Replied - Negative,Bounced,Meeting Scheduled"',
        allow_blank=True
    )
    ws.add_data_validation(response_dv)
    response_dv.add("K2:K101")

    # Conditional formatting on Response Status (K)
    ws.conditional_formatting.add(
        "K2:K101",
        CellIsRule(operator="equal", formula=['"Replied - Positive"'], fill=GREEN_FILL)
    )
    ws.conditional_formatting.add(
        "K2:K101",
        CellIsRule(operator="equal", formula=['"Meeting Scheduled"'], fill=GREEN_FILL)
    )
    ws.conditional_formatting.add(
        "K2:K101",
        CellIsRule(operator="equal", formula=['"No Reply"'], fill=YELLOW_FILL)
    )
    ws.conditional_formatting.add(
        "K2:K101",
        CellIsRule(operator="equal", formula=['"Bounced"'], fill=RED_FILL)
    )
    ws.conditional_formatting.add(
        "K2:K101",
        CellIsRule(operator="equal", formula=['"Replied - Negative"'], fill=RED_FILL)
    )

    auto_adjust_width(ws)
    return ws


# ═══════════════════════════════════════════════════════════════════════════════
# SHEET 4: Email Templates
# ═══════════════════════════════════════════════════════════════════════════════

EMAIL_TEMPLATES = {
    "Initial Cold Outreach": {
        "subject": "Data Engineer with Snowflake expertise — interested in {company_name}",
        "body": """Hi {contact_name},

I came across {company_name}'s data team and was impressed by {personalized_hook}.

I'm a Data Engineer with {experience} years of hands-on experience building and optimizing data pipelines on Snowflake. My recent work includes:

• Designing and managing 50+ TB data warehouses on Snowflake with optimized clustering and materialized views
• Building end-to-end ELT pipelines using dbt, Airflow, and Fivetran reducing data latency by 60%
• Implementing cost governance frameworks that cut Snowflake compute costs by 35%

I'd love to explore if there's a fit on your data engineering team. Would you be open to a brief 15-minute chat this week?

Happy to share more details or my portfolio if helpful.

Best regards,
{your_name}
{your_linkedin}""",
    },
    "Follow-up 1 (3-5 days later)": {
        "subject": "Re: Data Engineer with Snowflake expertise — interested in {company_name}",
        "body": """Hi {contact_name},

Just bumping this up in case my earlier note got buried. I understand you're busy!

Quick context: I'm a Data Engineer (3-6 yrs exp) specializing in Snowflake, dbt, and modern data stack. I've been following {company_name}'s growth and would love to contribute to your data infrastructure.

Would a quick 10-min call work, or would you prefer I send over my resume first?

Thanks,
{your_name}""",
    },
    "Follow-up 2 (7-10 days later)": {
        "subject": "Last note — Data Engineer opportunity at {company_name}",
        "body": """Hi {contact_name},

This will be my last follow-up — I don't want to be a nuisance!

If the timing isn't right or there's no current opening, completely understand. If something opens up in the future, I'd be grateful if you kept me in mind.

Either way, wishing {company_name} continued success.

Best,
{your_name}
{your_linkedin}""",
    },
    "LinkedIn Connection Request": {
        "subject": "N/A (LinkedIn note — 300 char limit)",
        "body": """Hi {contact_name}, I'm a Data Engineer specializing in Snowflake & the modern data stack (dbt, Airflow, Fivetran). I'm exploring opportunities at {company_name} and would love to connect. Happy to share how I've helped teams scale their data infra!""",
    },
}

SUBJECT_LINE_VARIATIONS = [
    "Data Engineer (Snowflake) — exploring opportunities at {company_name}",
    "Experienced Snowflake Engineer interested in {company_name}'s data team",
    "Quick question about data engineering roles at {company_name}",
    "{contact_name} — Snowflake Data Engineer looking to connect",
    "Building data pipelines at scale — interested in {company_name}",
    "Referral request: Data Engineer role at {company_name}",
    "Can I help {company_name} scale its Snowflake infrastructure?",
]


def create_email_templates(wb):
    ws = wb.create_sheet("Email Templates")

    # Title
    ws.cell(row=1, column=1, value="EMAIL TEMPLATES — Data Engineer (Snowflake) Cold Outreach")
    ws.cell(row=1, column=1).font = Font(bold=True, size=14, color="1F4E79")
    ws.merge_cells("A1:D1")

    ws.cell(row=2, column=1, value="Variables: {contact_name}, {company_name}, {personalized_hook}, {experience}, {your_name}, {your_linkedin}")
    ws.cell(row=2, column=1).font = Font(italic=True, color="666666")
    ws.merge_cells("A2:D2")

    current_row = 4

    for template_name, content in EMAIL_TEMPLATES.items():
        # Template header
        ws.cell(row=current_row, column=1, value=template_name)
        ws.cell(row=current_row, column=1).font = Font(bold=True, size=12, color="1F4E79")
        ws.cell(row=current_row, column=1).fill = SUBHEADER_FILL
        ws.merge_cells(f"A{current_row}:D{current_row}")
        current_row += 1

        # Subject
        ws.cell(row=current_row, column=1, value="Subject:")
        ws.cell(row=current_row, column=1).font = Font(bold=True)
        ws.cell(row=current_row, column=2, value=content["subject"])
        current_row += 1

        # Body
        ws.cell(row=current_row, column=1, value="Body:")
        ws.cell(row=current_row, column=1).font = Font(bold=True)
        body_cell = ws.cell(row=current_row, column=2, value=content["body"])
        body_cell.alignment = Alignment(wrap_text=True, vertical="top")
        ws.row_dimensions[current_row].height = 180
        ws.merge_cells(f"B{current_row}:D{current_row}")
        current_row += 2

    # Subject line variations
    ws.cell(row=current_row, column=1, value="SUBJECT LINE VARIATIONS")
    ws.cell(row=current_row, column=1).font = Font(bold=True, size=12, color="1F4E79")
    ws.cell(row=current_row, column=1).fill = SUBHEADER_FILL
    ws.merge_cells(f"A{current_row}:D{current_row}")
    current_row += 1

    for i, subject in enumerate(SUBJECT_LINE_VARIATIONS, 1):
        ws.cell(row=current_row, column=1, value=f"{i}.")
        ws.cell(row=current_row, column=2, value=subject)
        current_row += 1

    # Personalized hook examples
    current_row += 1
    ws.cell(row=current_row, column=1, value="PERSONALIZED HOOK EXAMPLES")
    ws.cell(row=current_row, column=1).font = Font(bold=True, size=12, color="1F4E79")
    ws.cell(row=current_row, column=1).fill = SUBHEADER_FILL
    ws.merge_cells(f"A{current_row}:D{current_row}")
    current_row += 1

    hooks = [
        "your recent blog post on scaling Snowflake for real-time analytics",
        "the data engineering role posted last week focusing on ELT pipelines",
        "your team's migration from Redshift to Snowflake (saw the case study)",
        "your talk at Data Council about building a modern data stack",
        "the rapid growth of your data team (10 new hires in the last quarter!)",
        "your company's Series B — exciting time to build out data infrastructure",
        "the open-source dbt package your team published for Snowflake optimization",
        "your LinkedIn post about challenges with Snowflake cost management",
    ]
    for i, hook in enumerate(hooks, 1):
        ws.cell(row=current_row, column=1, value=f"{i}.")
        ws.cell(row=current_row, column=2, value=hook)
        current_row += 1

    ws.column_dimensions["A"].width = 20
    ws.column_dimensions["B"].width = 80
    ws.column_dimensions["C"].width = 30
    ws.column_dimensions["D"].width = 30
    return ws


# ═══════════════════════════════════════════════════════════════════════════════
# SHEET 5: Dashboard
# ═══════════════════════════════════════════════════════════════════════════════

def create_dashboard(wb):
    ws = wb.create_sheet("Dashboard")

    # Title
    ws.cell(row=1, column=1, value="COLD OUTREACH DASHBOARD")
    ws.cell(row=1, column=1).font = Font(bold=True, size=16, color="1F4E79")
    ws.merge_cells("A1:D1")

    ws.cell(row=2, column=1, value="Role: Data Engineer (Snowflake) | Exp: 3-6 yrs | Location: Remote India / Global / Delhi NCR")
    ws.cell(row=2, column=1).font = Font(italic=True, size=10, color="666666")
    ws.merge_cells("A2:D2")

    # ─── Company Pipeline Stats ──────────────────────────────────
    row = 4
    ws.cell(row=row, column=1, value="COMPANY PIPELINE")
    ws.cell(row=row, column=1).font = Font(bold=True, size=12)
    ws.cell(row=row, column=1).fill = SUBHEADER_FILL
    ws.merge_cells(f"A{row}:B{row}")
    row += 1

    statuses = ["Not Started", "Researching", "Contacts Found", "Outreach Sent", "Responded", "Interview", "Offer", "Rejected"]
    for status in statuses:
        ws.cell(row=row, column=1, value=status)
        ws.cell(row=row, column=2).value = f'=COUNTIF(\'Company Target List\'!J:J,"{status}")'
        row += 1

    ws.cell(row=row, column=1, value="TOTAL")
    ws.cell(row=row, column=1).font = Font(bold=True)
    ws.cell(row=row, column=2).value = "=COUNTA('Company Target List'!A:A)-1"
    ws.cell(row=row, column=2).font = Font(bold=True)
    row += 2

    # ─── Contact & Send Stats ────────────────────────────────────
    ws.cell(row=row, column=1, value="EMAIL SEND STATS")
    ws.cell(row=row, column=1).font = Font(bold=True, size=12)
    ws.cell(row=row, column=1).fill = SUBHEADER_FILL
    ws.merge_cells(f"A{row}:B{row}")
    row += 1

    ws.cell(row=row, column=1, value="Total Contacts")
    ws.cell(row=row, column=2).value = "=COUNTA('Contact Tracker'!C:C)-1"
    row += 1

    ws.cell(row=row, column=1, value="Emails Found")
    ws.cell(row=row, column=2).value = "=COUNTA('Contact Tracker'!F:F)-1"
    row += 1

    ws.cell(row=row, column=1, value="Emails Sent")
    ws.cell(row=row, column=2).value = '=COUNTIF(\'Contact Tracker\'!J:J,"Sent")'
    row += 1

    ws.cell(row=row, column=1, value="Emails Failed")
    ws.cell(row=row, column=2).value = '=COUNTIF(\'Contact Tracker\'!J:J,"Failed")'
    row += 1

    ws.cell(row=row, column=1, value="Not Sent Yet")
    ws.cell(row=row, column=2).value = '=COUNTIF(\'Contact Tracker\'!J:J,"Not Sent")'
    row += 2

    # ─── Outreach Response Stats ─────────────────────────────────
    ws.cell(row=row, column=1, value="OUTREACH RESPONSE STATS")
    ws.cell(row=row, column=1).font = Font(bold=True, size=12)
    ws.cell(row=row, column=1).fill = SUBHEADER_FILL
    ws.merge_cells(f"A{row}:B{row}")
    row += 1

    response_statuses = ["No Reply", "Opened", "Replied - Positive", "Replied - Negative", "Bounced", "Meeting Scheduled"]
    for status in response_statuses:
        ws.cell(row=row, column=1, value=status)
        ws.cell(row=row, column=2).value = f'=COUNTIF(\'Outreach Log\'!K:K,"{status}")'
        row += 1

    row += 1
    ws.cell(row=row, column=1, value="Response Rate")
    ws.cell(row=row, column=1).font = Font(bold=True)
    ws.cell(row=row, column=2).value = '=IFERROR((COUNTIF(\'Outreach Log\'!K:K,"Replied - Positive")+COUNTIF(\'Outreach Log\'!K:K,"Meeting Scheduled"))/COUNTA(\'Outreach Log\'!D:D)-1,"N/A")'
    row += 2

    # ─── Weekly Targets ──────────────────────────────────────────
    ws.cell(row=row, column=1, value="WEEKLY TARGETS")
    ws.cell(row=row, column=1).font = Font(bold=True, size=12)
    ws.cell(row=row, column=1).fill = SUBHEADER_FILL
    ws.merge_cells(f"A{row}:B{row}")
    row += 1

    targets = [
        ("New companies researched", "10/week"),
        ("New contacts found", "15-20/week"),
        ("Cold emails sent", "10-15/week"),
        ("Follow-ups sent", "5-10/week"),
        ("LinkedIn connection requests", "10-15/week"),
    ]
    for target, value in targets:
        ws.cell(row=row, column=1, value=target)
        ws.cell(row=row, column=2, value=value)
        row += 1

    row += 1
    # ─── Process Checklist ────────────────────────────────────────
    ws.cell(row=row, column=1, value="DAILY PROCESS CHECKLIST")
    ws.cell(row=row, column=1).font = Font(bold=True, size=12)
    ws.cell(row=row, column=1).fill = SUBHEADER_FILL
    ws.merge_cells(f"A{row}:B{row}")
    row += 1

    checklist = [
        "1. Check for replies/responses (move to Outreach Log)",
        "2. Research 2-3 new companies → add to Company Target List",
        "3. Find contacts (LinkedIn) → add to Contact Tracker",
        "4. Verify emails (Hunter/Snov) → mark as Verified",
        "5. Personalize & send 2-3 new cold emails",
        "6. Send follow-ups (Day 3-5 and Day 7-10)",
        "7. Update statuses across all sheets",
        "8. Send 3-5 LinkedIn connection requests",
    ]
    for item in checklist:
        ws.cell(row=row, column=1, value=item)
        ws.merge_cells(f"A{row}:D{row}")
        row += 1

    ws.column_dimensions["A"].width = 30
    ws.column_dimensions["B"].width = 20
    ws.column_dimensions["C"].width = 20
    ws.column_dimensions["D"].width = 20
    return ws


# ═══════════════════════════════════════════════════════════════════════════════
# MAIN
# ═══════════════════════════════════════════════════════════════════════════════

def main():
    print("🔨 Creating Cold Outreach Tracker...")
    wb = Workbook()

    print("  → Sheet 1: Company Target List (50 companies)")
    create_company_target_list(wb)

    print("  → Sheet 2: Contact Tracker (with send status)")
    create_contact_tracker(wb)

    print("  → Sheet 3: Outreach Log")
    create_outreach_log(wb)

    print("  → Sheet 4: Email Templates")
    create_email_templates(wb)

    print("  → Sheet 5: Dashboard")
    create_dashboard(wb)

    wb.save(OUTPUT_FILE)
    print(f"\n✅ Tracker saved: {OUTPUT_FILE}")
    print(f"   • 50 companies pre-filled (Snowflake/Data Engineering focus)")
    print(f"   • Dropdowns for Status, Priority, Tools, Send Status")
    print(f"   • Conditional formatting (green/yellow/red)")
    print(f"   • Email templates with personalization variables")
    print(f"   • Dashboard with COUNTIF formulas")
    print(f"\n📧 Next: Fill contacts in Sheet 2, then run send_emails.py")


if __name__ == "__main__":
    main()
