import os, json
import pandas as pd
from datetime import datetime as dt
from reportlab.platypus import (
    BaseDocTemplate, PageTemplate, Frame,
    Paragraph, Spacer, Table, TableStyle
)
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import getSampleStyleSheet
from reportlab.lib import colors

REPORT_DIR = "reports"

# ... your existing save_inspection(), load_inspections(), export_to_excel(), etc ...


def generate_summary_report(df: pd.DataFrame, checklists: list):
    if df.empty:
        print("No data.")
        return
    os.makedirs(REPORT_DIR, exist_ok=True)
    fn = os.path.join(REPORT_DIR, f"summary_report_all_{dt.now().strftime('%Y%m%d')}.pdf")

    doc = BaseDocTemplate(fn, pagesize=A4)
    frame = Frame(doc.leftMargin, doc.bottomMargin, doc.width, doc.height, id="normal")
    doc.addPageTemplates([PageTemplate(id="OneCol", frames=frame)])
    styles = getSampleStyleSheet()

    elems = []
    elems.append(Paragraph("Inspection Summary Report", styles["Title"]))
    elems.append(Paragraph(f"Generated on: {dt.now().isoformat(timespec='seconds')}", styles["Normal"]))
    elems.append(Spacer(1, 10))

    total = len(df)
    elems.append(Paragraph(f"Total inspections: {total}", styles["Normal"]))

    if "compliance_score" in df.columns:
        df["compliance_score"] = pd.to_numeric(df["compliance_score"], errors="coerce").fillna(0)
        elems.append(Paragraph(
            f"Average compliance (all): {round(df['compliance_score'].mean(),1)}%",
            styles["Normal"]
        ))
    elems.append(Spacer(1, 10))

    if "notice_issued" in df.columns:
        nc = df["notice_issued"].fillna("None").value_counts()
        table_data = [["Notice Type", "Count"]] + [[k, v] for k, v in nc.items()]
        table = Table(table_data)
        table.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (-1, 0), colors.lightgrey),
            ("GRID", (0, 0), (-1, -1), 0.5, colors.black)
        ]))
        elems.append(Paragraph("Notices Issued", styles["Heading2"]))
        elems.append(table)
        elems.append(Spacer(1, 8))

    if "letter_issued" in df.columns:
        lc = df["letter_issued"].fillna("None").value_counts()
        table_data = [["Letter Type", "Count"]] + [[k, v] for k, v in lc.items()]
        table = Table(table_data)
        table.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (-1, 0), colors.lightgrey),
            ("GRID", (0, 0), (-1, -1), 0.5, colors.black)
        ]))
        elems.append(Paragraph("Letters Issued", styles["Heading2"]))
        elems.append(table)
        elems.append(Spacer(1, 8))

    if "compliance_score" in df.columns:
        by_check = df.groupby("checklist_type")["compliance_score"].mean().sort_values(ascending=False)
        table_data = [["Checklist", "Avg %"]] + [[k, round(v, 1)] for k, v in by_check.items()]
        table = Table(table_data)
        table.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (-1, 0), colors.lightgrey),
            ("GRID", (0, 0), (-1, -1), 0.5, colors.black)
        ]))
        elems.append(Paragraph("Average Compliance per Checklist", styles["Heading2"]))
        elems.append(table)
        elems.append(Spacer(1, 8))

        if "county" in df.columns:
            by_cnty = df.groupby("county")["compliance_score"].mean().sort_values(ascending=False)
            table_data = [["County", "Avg %"]] + [[k, round(v, 1)] for k, v in by_cnty.items()]
            table = Table(table_data)
            table.setStyle(TableStyle([
                ("BACKGROUND", (0, 0), (-1, 0), colors.lightgrey),
                ("GRID", (0, 0), (-1, -1), 0.5, colors.black)
            ]))
            elems.append(Paragraph("Average Compliance per County", styles["Heading2"]))
            elems.append(table)
            elems.append(Spacer(1, 8))

    doc.build(elems)
    print("Saved summary PDF:", fn)
