import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from reportlab.lib.pagesizes import letter
from reportlab.lib import colors
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer
from reportlab.lib.styles import getSampleStyleSheet
from datetime import datetime
import os

# ── CONFIG ──────────────────────────────────────────────────────────────────
INPUT_FILE  = "input/sales_data.xlsx"
OUTPUT_XLSX = "output/report_summary.xlsx"
OUTPUT_PDF  = "output/report_summary.pdf"
# ────────────────────────────────────────────────────────────────────────────

def load_data(path):
    df = pd.read_excel(path)
    df.columns = df.columns.str.strip()
    return df

def generate_summary(df):
    summary = df.groupby("Region").agg(
        Total_Sales   = ("Sales", "sum"),
        Avg_Sales     = ("Sales", "mean"),
        Transactions  = ("Sales", "count")
    ).reset_index()
    summary["Avg_Sales"] = summary["Avg_Sales"].round(2)
    return summary

def export_excel(summary, path):
    wb = Workbook()
    ws = wb.active
    ws.title = "Sales Summary"

    header_font    = Font(bold=True, color="FFFFFF", size=11)
    header_fill    = PatternFill("solid", fgColor="1F4E79")
    center_align   = Alignment(horizontal="center")
    alt_fill       = PatternFill("solid", fgColor="D6E4F0")

    headers = ["Region", "Total Sales", "Avg Sale", "Transactions"]
    ws.append(headers)

    for col, cell in enumerate(ws[1], 1):
        cell.font      = header_font
        cell.fill      = header_fill
        cell.alignment = center_align
        ws.column_dimensions[cell.column_letter].width = 18

    for i, row in summary.iterrows():
        ws.append(list(row))
        if i % 2 == 0:
            for cell in ws[i + 2]:
                cell.fill = alt_fill

    ws.append([])
    ws.append(["Generated:", datetime.now().strftime("%Y-%m-%d %H:%M")])

    os.makedirs(os.path.dirname(path), exist_ok=True)
    wb.save(path)
    print(f"Excel saved → {path}")

def export_pdf(summary, path):
    os.makedirs(os.path.dirname(path), exist_ok=True)
    doc    = SimpleDocTemplate(path, pagesize=letter)
    styles = getSampleStyleSheet()
    story  = []

    story.append(Paragraph("Sales Report — Automated Summary", styles["Title"]))
    story.append(Paragraph(f"Generated: {datetime.now().strftime('%Y-%m-%d %H:%M')}", styles["Normal"]))
    story.append(Spacer(1, 20))

    data = [["Region", "Total Sales", "Avg Sale", "Transactions"]]
    for _, row in summary.iterrows():
        data.append([str(row["Region"]), f"${row['Total_Sales']:,.0f}",
                     f"${row['Avg_Sales']:,.2f}", str(row["Transactions"])])

    table = Table(data, colWidths=[120, 120, 100, 100])
    table.setStyle(TableStyle([
        ("BACKGROUND",  (0, 0), (-1, 0),  colors.HexColor("#1F4E79")),
        ("TEXTCOLOR",   (0, 0), (-1, 0),  colors.white),
        ("FONTNAME",    (0, 0), (-1, 0),  "Helvetica-Bold"),
        ("FONTSIZE",    (0, 0), (-1, -1), 10),
        ("ALIGN",       (0, 0), (-1, -1), "CENTER"),
        ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#D6E4F0")]),
        ("GRID",        (0, 0), (-1, -1), 0.5, colors.grey),
        ("TOPPADDING",  (0, 0), (-1, -1), 6),
        ("BOTTOMPADDING",(0, 0), (-1, -1), 6),
    ]))
    story.append(table)
    doc.build(story)
    print(f"PDF saved  → {path}")

def main():
    print("── Automated Report Generator ──")
    df      = load_data(INPUT_FILE)
    summary = generate_summary(df)
    print(summary.to_string(index=False))
    export_excel(summary, OUTPUT_XLSX)
    export_pdf(summary, OUTPUT_PDF)
    print("── Done ──")

if __name__ == "__main__":
    main()