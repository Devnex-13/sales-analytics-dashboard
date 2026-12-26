"""Generate a synthetic support dataset and an Excel analytics dashboard."""

from __future__ import annotations

import csv
import random
from collections import Counter
from datetime import date, timedelta
from pathlib import Path

from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.formatting.rule import CellIsRule, ColorScaleRule
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.worksheet.table import Table, TableStyleInfo


ROOT = Path(__file__).resolve().parent
DATA_DIR = ROOT / "data"
CSV_PATH = DATA_DIR / "support_tickets.csv"
WORKBOOK_PATH = ROOT / "Support_Operations_Dashboard.xlsx"

NAVY = "14263D"
BLUE = "3157D5"
TEAL = "13A89E"
PURPLE = "7657D5"
INK = "202A38"
MUTED = "68778A"
PALE = "F3F6FA"
WHITE = "FFFFFF"
RED = "C64F55"
GOLD = "E4A63A"

HEADERS = [
    "Ticket ID",
    "Created Date",
    "Channel",
    "Issue Type",
    "Priority",
    "Region",
    "Assigned Team",
    "First Response (hrs)",
    "Resolution (hrs)",
    "SLA Status",
    "CSAT",
    "Ticket Status",
    "Escalated",
]

CHANNELS = ["Email", "Live Chat", "Phone", "Web Form", "Social Media"]
ISSUES = ["Access", "Billing", "How-to", "Integrations", "Technical Support"]
PRIORITIES = ["P1", "P2", "P3", "P4"]
REGIONS = ["APAC", "EMEA", "North America", "South America"]
TEAMS = ["Customer Success", "Knowledge Services", "Technical Support"]
SLA_TARGETS = {"P1": 1, "P2": 4, "P3": 12, "P4": 24}


def create_records() -> list[dict[str, object]]:
    rng = random.Random(202506)
    records: list[dict[str, object]] = []
    start = date(2025, 1, 1)

    for number in range(1, 301):
        created = start + timedelta(days=rng.randrange(181))
        priority = rng.choices(PRIORITIES, weights=[8, 22, 42, 28])[0]
        first_response = round(
            rng.uniform(0.15, 2.5)
            if priority == "P1"
            else rng.uniform(0.3, 9 if priority == "P2" else 28),
            1,
        )
        met_sla = first_response <= SLA_TARGETS[priority]
        escalated = rng.random() < (0.48 if priority == "P1" else 0.2 if priority == "P2" else 0.07)
        csat = rng.choices(
            [1, 2, 3, 4, 5],
            weights=[2, 5, 12, 34, 47] if met_sla else [10, 17, 26, 30, 17],
        )[0]
        ticket_status = rng.choices(
            ["Resolved", "Open", "Pending"],
            weights=[79, 10, 11],
        )[0]
        records.append(
            {
                "Ticket ID": f"TKT-{number:04d}",
                "Created Date": created,
                "Channel": rng.choices(CHANNELS, weights=[29, 31, 17, 16, 7])[0],
                "Issue Type": rng.choice(ISSUES),
                "Priority": priority,
                "Region": rng.choice(REGIONS),
                "Assigned Team": rng.choice(TEAMS),
                "First Response (hrs)": first_response,
                "Resolution (hrs)": round(
                    first_response + rng.uniform(1, 55) * (1.8 if escalated else 1),
                    1,
                ),
                "SLA Status": "Met" if met_sla else "Missed",
                "CSAT": csat,
                "Ticket Status": ticket_status,
                "Escalated": "Yes" if escalated else "No",
            }
        )
    return sorted(records, key=lambda record: record["Created Date"])


def write_csv(records: list[dict[str, object]]) -> None:
    DATA_DIR.mkdir(exist_ok=True)
    with CSV_PATH.open("w", newline="", encoding="utf-8") as csv_file:
        writer = csv.DictWriter(csv_file, fieldnames=HEADERS)
        writer.writeheader()
        for record in records:
            row = dict(record)
            row["Created Date"] = row["Created Date"].isoformat()
            writer.writerow(row)


def add_title(sheet, title: str, subtitle: str, end_column: int) -> None:
    sheet.merge_cells(start_row=1, start_column=1, end_row=1, end_column=end_column)
    sheet.cell(1, 1, title)
    sheet.cell(1, 1).font = Font(name="Aptos Display", size=22, bold=True, color=WHITE)
    sheet.cell(1, 1).fill = PatternFill("solid", fgColor=NAVY)
    sheet.cell(1, 1).alignment = Alignment(vertical="center")
    sheet.row_dimensions[1].height = 38
    sheet.merge_cells(start_row=2, start_column=1, end_row=2, end_column=end_column)
    sheet.cell(2, 1, subtitle)
    sheet.cell(2, 1).font = Font(name="Aptos", size=10, color=MUTED, italic=True)
    sheet.row_dimensions[2].height = 23


def style_header(sheet, row: int, first_column: int, last_column: int) -> None:
    for column in range(first_column, last_column + 1):
        cell = sheet.cell(row, column)
        cell.fill = PatternFill("solid", fgColor=NAVY)
        cell.font = Font(name="Aptos", color=WHITE, bold=True, size=10)
        cell.alignment = Alignment(vertical="center", wrap_text=True)
    sheet.row_dimensions[row].height = 30


def add_dashboard(workbook: Workbook, records: list[dict[str, object]]) -> None:
    sheet = workbook["Dashboard"]
    sheet.sheet_view.showGridLines = False
    add_title(
        sheet,
        "SUPPORT OPERATIONS",
        "Service performance overview  |  Jan–Jun 2025  |  Fictional portfolio dataset",
        12,
    )

    card_specs = [
        ("A4:C4", "A5:C6", "TOTAL TICKETS", "=COUNTA(Tickets!A2:A301)", BLUE, "#,##0"),
        (
            "D4:F4",
            "D5:F6",
            "SLA ATTAINMENT",
            '=COUNTIF(Tickets!J2:J301,"Met")/COUNTA(Tickets!J2:J301)',
            TEAL,
            "0.0%",
        ),
        (
            "G4:I4",
            "G5:I6",
            "AVG FIRST RESPONSE",
            "=AVERAGE(Tickets!H2:H301)",
            PURPLE,
            '0.0 "hrs"',
        ),
        (
            "J4:L4",
            "J5:L6",
            "AVG CSAT",
            "=AVERAGE(Tickets!K2:K301)",
            GOLD,
            "0.00",
        ),
    ]
    for label_range, value_range, label, formula, accent, number_format in card_specs:
        sheet.merge_cells(label_range)
        sheet.merge_cells(value_range)
        label_cell = sheet[label_range.split(":")[0]]
        value_cell = sheet[value_range.split(":")[0]]
        label_cell.value = label
        label_cell.font = Font(name="Aptos", size=9, bold=True, color=MUTED)
        label_cell.alignment = Alignment(horizontal="center", vertical="center")
        value_cell.value = formula
        value_cell.number_format = number_format
        value_cell.font = Font(name="Aptos Display", size=23, bold=True, color=accent)
        value_cell.alignment = Alignment(horizontal="center", vertical="center")
        for row in sheet[label_range]:
            for cell in row:
                cell.fill = PatternFill("solid", fgColor=PALE)
        for row in sheet[value_range]:
            for cell in row:
                cell.fill = PatternFill("solid", fgColor=PALE)

    for column in range(1, 13):
        sheet.column_dimensions[chr(64 + column)].width = 14
    sheet.row_dimensions[4].height = 24
    sheet.row_dimensions[5].height = 28
    sheet.row_dimensions[6].height = 24
    sheet.freeze_panes = "A4"

    monthly = workbook["Monthly Trends"]
    volume_chart = BarChart()
    volume_chart.type = "col"
    volume_chart.style = 10
    volume_chart.title = "Ticket volume by month"
    volume_chart.y_axis.title = "Tickets"
    volume_chart.x_axis.title = "Month"
    volume_chart.height = 7.4
    volume_chart.width = 14.6
    volume_chart.add_data(Reference(monthly, min_col=2, min_row=4, max_row=10), titles_from_data=True)
    volume_chart.set_categories(Reference(monthly, min_col=1, min_row=5, max_row=10))
    volume_chart.legend = None
    volume_chart.series[0].graphicalProperties.solidFill = BLUE
    sheet.add_chart(volume_chart, "A9")

    sla_chart = LineChart()
    sla_chart.style = 13
    sla_chart.title = "SLA attainment by month"
    sla_chart.y_axis.title = "SLA met"
    sla_chart.y_axis.numFmt = "0%"
    sla_chart.y_axis.scaling.min = 0
    sla_chart.y_axis.scaling.max = 1
    sla_chart.x_axis.title = "Month"
    sla_chart.height = 7.4
    sla_chart.width = 14.6
    sla_chart.add_data(Reference(monthly, min_col=3, min_row=4, max_row=10), titles_from_data=True)
    sla_chart.set_categories(Reference(monthly, min_col=1, min_row=5, max_row=10))
    sla_chart.legend = None
    sla_chart.series[0].graphicalProperties.line.solidFill = TEAL
    sla_chart.series[0].graphicalProperties.line.width = 26000
    sheet.add_chart(sla_chart, "G9")

    channel_sheet = workbook["Channel Analysis"]
    channel_chart = BarChart()
    channel_chart.type = "bar"
    channel_chart.style = 11
    channel_chart.title = "Volume by support channel"
    channel_chart.x_axis.title = "Tickets"
    channel_chart.y_axis.title = "Channel"
    channel_chart.height = 7.5
    channel_chart.width = 14.6
    channel_chart.add_data(
        Reference(channel_sheet, min_col=2, min_row=4, max_row=9),
        titles_from_data=True,
    )
    channel_chart.set_categories(Reference(channel_sheet, min_col=1, min_row=5, max_row=9))
    channel_chart.legend = None
    channel_chart.series[0].graphicalProperties.solidFill = PURPLE
    sheet.add_chart(channel_chart, "A25")

    summary_start = 25
    sheet.merge_cells(start_row=summary_start, start_column=7, end_row=summary_start, end_column=12)
    sheet.cell(summary_start, 7, "WHAT TO INVESTIGATE")
    sheet.cell(summary_start, 7).font = Font(name="Aptos", size=10, bold=True, color=WHITE)
    sheet.cell(summary_start, 7).fill = PatternFill("solid", fgColor=NAVY)
    observations = [
        "1. Compare missed SLAs across priority levels and channels.",
        "2. Check whether high-volume channels also have longer response times.",
        "3. Review low-CSAT or escalated cases for recurring issue types.",
        "4. Use the Tickets filters to validate patterns before recommending action.",
    ]
    for offset, observation in enumerate(observations, 1):
        row = summary_start + offset
        sheet.merge_cells(start_row=row, start_column=7, end_row=row, end_column=12)
        cell = sheet.cell(row, 7, observation)
        cell.font = Font(name="Aptos", size=10, color=INK)
        cell.alignment = Alignment(wrap_text=True, vertical="center")
        cell.fill = PatternFill("solid", fgColor=PALE if offset % 2 else WHITE)
        sheet.row_dimensions[row].height = 27

    sheet.merge_cells("A41:L41")
    note = sheet["A41"]
    note.value = "SLA targets: P1 1h  |  P2 4h  |  P3 12h  |  P4 24h     •     CSAT scale: 1–5"
    note.font = Font(name="Aptos", size=9, color=MUTED)
    note.alignment = Alignment(horizontal="center")
    sheet.sheet_properties.pageSetUpPr.fitToPage = True
    sheet.page_setup.fitToWidth = 1
    sheet.page_setup.fitToHeight = 1
    sheet.print_area = "A1:L41"


def add_ticket_sheet(workbook: Workbook, records: list[dict[str, object]]) -> None:
    sheet = workbook.create_sheet("Tickets")
    sheet.sheet_view.showGridLines = False
    sheet.append(HEADERS)
    for record in records:
        sheet.append([record[header] for header in HEADERS])
    style_header(sheet, 1, 1, len(HEADERS))
    sheet.freeze_panes = "A2"
    widths = [14, 14, 16, 22, 11, 18, 24, 22, 19, 14, 10, 16, 13]
    for column, width in enumerate(widths, 1):
        sheet.column_dimensions[chr(64 + column)].width = width
    for row in sheet.iter_rows(min_row=2, max_row=sheet.max_row):
        row[1].number_format = "dd-mmm-yyyy"
        row[7].number_format = "0.0"
        row[8].number_format = "0.0"
        for cell in row:
            cell.alignment = Alignment(vertical="center")
    table = Table(displayName="SupportTickets", ref=f"A1:M{sheet.max_row}")
    table.tableStyleInfo = TableStyleInfo(
        name="TableStyleMedium2",
        showFirstColumn=False,
        showLastColumn=False,
        showRowStripes=True,
        showColumnStripes=False,
    )
    sheet.add_table(table)
    sheet.conditional_formatting.add(
        f"J2:J{sheet.max_row}",
        CellIsRule(
            operator="equal",
            formula=['"Missed"'],
            fill=PatternFill("solid", fgColor="FCE8E6"),
            font=Font(color=RED, bold=True),
        ),
    )
    sheet.conditional_formatting.add(
        f"K2:K{sheet.max_row}",
        ColorScaleRule(
            start_type="num",
            start_value=1,
            start_color="F4B8AE",
            mid_type="num",
            mid_value=3,
            mid_color="FFF0B3",
            end_type="num",
            end_value=5,
            end_color="B6E4CF",
        ),
    )


def add_monthly_sheet(workbook: Workbook, records: list[dict[str, object]]) -> None:
    sheet = workbook.create_sheet("Monthly Trends")
    sheet.sheet_view.showGridLines = False
    add_title(sheet, "MONTHLY TRENDS", "Formula-driven service metrics by month", 4)
    sheet.append([])
    sheet.append(["Month", "Ticket Volume", "SLA Attainment", "Avg CSAT"])
    style_header(sheet, 4, 1, 4)
    for row, month in enumerate(range(1, 7), 5):
        label = date(2025, month, 1)
        sheet.cell(row, 1, label)
        sheet.cell(row, 1).number_format = "mmm"
        start = f'DATE(YEAR(A{row}),MONTH(A{row}),1)'
        end = f'EDATE(A{row},1)'
        sheet.cell(
            row,
            2,
            f'=COUNTIFS(Tickets!$B$2:$B$301,">="&{start},Tickets!$B$2:$B$301,"<"&{end})',
        )
        sheet.cell(
            row,
            3,
            f'=IFERROR(COUNTIFS(Tickets!$B$2:$B$301,">="&{start},Tickets!$B$2:$B$301,"<"&{end},Tickets!$J$2:$J$301,"Met")/B{row},0)',
        )
        sheet.cell(
            row,
            4,
            f'=IFERROR(AVERAGEIFS(Tickets!$K$2:$K$301,Tickets!$B$2:$B$301,">="&{start},Tickets!$B$2:$B$301,"<"&{end}),0)',
        )
        sheet.cell(row, 3).number_format = "0.0%"
        sheet.cell(row, 4).number_format = "0.00"
    sheet.freeze_panes = "A5"
    for column, width in {"A": 18, "B": 18, "C": 21, "D": 16}.items():
        sheet.column_dimensions[column].width = width


def add_channel_sheet(workbook: Workbook) -> None:
    sheet = workbook.create_sheet("Channel Analysis")
    sheet.sheet_view.showGridLines = False
    add_title(sheet, "CHANNEL ANALYSIS", "Compare volume and service quality by channel", 4)
    sheet.append([])
    sheet.append(["Channel", "Ticket Volume", "SLA Attainment", "Avg CSAT"])
    style_header(sheet, 4, 1, 4)
    for row, channel in enumerate(CHANNELS, 5):
        sheet.cell(row, 1, channel)
        sheet.cell(row, 2, f'=COUNTIF(Tickets!$C$2:$C$301,A{row})')
        sheet.cell(
            row,
            3,
            f'=IFERROR(COUNTIFS(Tickets!$C$2:$C$301,A{row},Tickets!$J$2:$J$301,"Met")/B{row},0)',
        )
        sheet.cell(row, 4, f'=IFERROR(AVERAGEIF(Tickets!$C$2:$C$301,A{row},Tickets!$K$2:$K$301),0)')
        sheet.cell(row, 3).number_format = "0.0%"
        sheet.cell(row, 4).number_format = "0.00"
    for column, width in {"A": 20, "B": 18, "C": 21, "D": 16}.items():
        sheet.column_dimensions[column].width = width
    sheet.freeze_panes = "A5"


def add_readme_sheet(workbook: Workbook) -> None:
    sheet = workbook.create_sheet("Read Me")
    sheet.sheet_view.showGridLines = False
    add_title(sheet, "PROJECT GUIDE", "How to read and extend this portfolio workbook", 6)
    sections = [
        ("Purpose", "Practice translating support-ticket data into customer-service insights for a Solutions Analyst portfolio."),
        ("Dataset", "300 fictional support tickets from Jan–Jun 2025. All records are generated locally with a fixed seed."),
        ("SLA definition", "First response within the priority target: P1 ≤1h, P2 ≤4h, P3 ≤12h, P4 ≤24h."),
        ("CSAT", "Customer satisfaction rating on a 1–5 scale. Sample values are simulated for demonstration."),
        ("Workbook flow", "Dashboard → Monthly Trends / Channel Analysis → Tickets. Filter the Tickets table to investigate a pattern."),
        ("Next analysis", "Check SLA misses by priority, channel and issue type; compare those patterns with CSAT and escalations."),
        ("Important", "This is synthetic portfolio data, not eGain data. Do not present simulated findings as real business results."),
    ]
    for row, (heading, detail) in enumerate(sections, 4):
        sheet.cell(row, 1, heading)
        sheet.cell(row, 1).font = Font(name="Aptos", bold=True, color=NAVY)
        sheet.cell(row, 1).fill = PatternFill("solid", fgColor=PALE)
        sheet.merge_cells(start_row=row, start_column=2, end_row=row, end_column=6)
        sheet.cell(row, 2, detail)
        sheet.cell(row, 2).alignment = Alignment(wrap_text=True, vertical="center")
        sheet.cell(row, 2).font = Font(name="Aptos", color=INK)
        sheet.row_dimensions[row].height = 38
    sheet.column_dimensions["A"].width = 20
    for column in "BCDEF":
        sheet.column_dimensions[column].width = 19


def main() -> None:
    records = create_records()
    write_csv(records)
    workbook = Workbook()
    workbook.active.title = "Dashboard"
    add_ticket_sheet(workbook, records)
    add_monthly_sheet(workbook, records)
    add_channel_sheet(workbook)
    add_readme_sheet(workbook)
    add_dashboard(workbook, records)
    workbook.calculation.fullCalcOnLoad = True
    workbook.calculation.forceFullCalc = True
    workbook.calculation.calcMode = "auto"
    workbook.save(WORKBOOK_PATH)

    sla_count = Counter(record["SLA Status"] for record in records)
    sla_rate = sla_count["Met"] / len(records)
    print(f"Created {CSV_PATH.relative_to(ROOT)} ({len(records)} tickets)")
    print(f"Created {WORKBOOK_PATH.name}; sample SLA attainment: {sla_rate:.1%}")


if __name__ == "__main__":
    main()
