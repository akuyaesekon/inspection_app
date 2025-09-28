#!/usr/bin/env python3
import os
import sys
import json
import shutil
from datetime import datetime as dt
from kivy.app import App
from kivy.uix.screenmanager import ScreenManager, Screen, SlideTransition
from kivy.core.window import Window
from kivy.clock import Clock
from kivy.properties import StringProperty, NumericProperty, ListProperty, ObjectProperty
from kivy.uix.boxlayout import BoxLayout
from kivy.uix.gridlayout import GridLayout
from kivy.uix.scrollview import ScrollView
from kivy.uix.label import Label
from kivy.uix.textinput import TextInput
from kivy.uix.button import Button
from kivy.uix.togglebutton import ToggleButton
from kivy.uix.spinner import Spinner
from kivy.uix.image import Image
from kivy.uix.popup import Popup
from kivy.graphics import Color, Rectangle
from kivy.logger import Logger
import pandas as pd
import matplotlib

matplotlib.use('TkAgg')  # Use TkAgg backend for matplotlib
import matplotlib.pyplot as plt
from matplotlib.backends.backend_agg import FigureCanvasAgg
import io
import traceback

try:
    import geocoder
except ImportError:
    geocoder = None

# Set window size for mobile development
Window.size = (360, 640)


# Backend functions (moved here to avoid import issues)
def ensure_dirs():
    os.makedirs("checklists", exist_ok=True)
    os.makedirs("reports", exist_ok=True)
    os.makedirs("exports", exist_ok=True)
    os.makedirs("data", exist_ok=True)
    os.makedirs("photos", exist_ok=True)
    if not os.path.exists("data/inspections.csv"):
        pd.DataFrame(columns=[
            "inspection_id", "inspection_date", "checklist_type", "inspector_name", "inspector_id",
            "facility_name", "facility_license", "physical_address", "region", "county", "sub_county",
            "gps_coordinates", "photos", "compliance_score", "inspection_count", "inspection_type",
            "previous_inspection_date", "notice_issued", "letter_issued"
        ]).to_csv("data/inspections.csv", index=False)
    if not os.path.exists("data/signatures_log.csv"):
        pd.DataFrame(columns=["pdf_file", "signer_name", "role", "timestamp", "signature_image"]).to_csv(
            "data/signatures_log.csv", index=False)


def load_data():
    ensure_dirs()
    if os.path.exists("data/inspections.csv"):
        return pd.read_csv("data/inspections.csv", dtype=str)
    return pd.DataFrame()


def save_data(df):
    df.to_csv("data/inspections.csv", index=False)
    try:
        df.to_excel("data/inspections.xlsx", index=False)
    except Exception:
        pass


def generate_inspection_id(df):
    today = dt.now().strftime("%Y%m%d")
    existing_today = df[df["inspection_date"].astype(str).str.startswith(today)].shape[0] if not df.empty else 0
    n = existing_today + 1
    return f"INS-{today}-{n:03d}"


def load_checklists():
    ensure_dirs()
    cls = []
    for fname in sorted(os.listdir("checklists")):
        if fname.endswith(".json"):
            try:
                with open(os.path.join("checklists", fname), "r", encoding="utf-8") as fh:
                    d = json.load(fh)
                    if "name" in d and "questions" in d:
                        cls.append(d)
            except Exception as e:
                print("Could not load checklist", fname, e)
    return cls


def compute_inspection_compliance_from_checklist(rec: dict, checklist: dict) -> float:
    score = 0.0
    total = 0.0
    for q in checklist.get("questions", []):
        if q.get("type") != "yesno":
            continue
        w = float(q.get("weight", 0) or 0)
        ans = str(rec.get(q.get("id"), "")).upper()
        if ans == "Y":
            score += w;
            total += w
        elif ans == "N":
            total += w
        else:
            pass
    return round((score / total) * 100.0, 1) if total > 0 else 0.0


def export_pdf_for_inspection(df: pd.DataFrame, inspection_id: str):
    try:
        from reportlab.lib.pagesizes import A4
        from reportlab.pdfgen import canvas
        from reportlab.lib.units import cm
        from reportlab.pdfbase import pdfmetrics
        from reportlab.pdfbase.ttfonts import TTFont

        row = df[df["inspection_id"] == inspection_id]
        if row.empty:
            print("Inspection ID not found.")
            return None
        rec = row.iloc[0].fillna("")
        fn = os.path.join("reports", f"{inspection_id}.pdf")

        # Create PDF
        c = canvas.Canvas(fn, pagesize=A4)
        width, height = A4
        y = height - 2 * cm

        # Header
        c.setFont("Helvetica-Bold", 16)
        c.drawCentredString(width / 2, y - 0.5 * cm, "INSPECTION REPORT")
        y -= 3 * cm

        # Inspection Details
        c.setFont("Helvetica-Bold", 12)
        c.drawString(2 * cm, y, "Inspection Details:")
        y -= 0.7 * cm
        c.setFont("Helvetica", 10)

        # Key fields in a better format
        details = [
            ("Inspection ID:", rec.get("inspection_id", "")),
            ("Date:", rec.get("inspection_date", "")[:10]),
            ("Checklist Type:", rec.get("checklist_type", "")),
            ("Inspector:", f"{rec.get('inspector_name', '')} ({rec.get('inspector_id', '')})"),
            ("Facility:", rec.get("facility_name", "")),
            ("License:", rec.get("facility_license", "")),
            ("Address:", rec.get("physical_address", "")),
            ("Location:", f"{rec.get('county', '')}, {rec.get('region', '')}"),
            ("GPS:", rec.get("gps_coordinates", "")),
            ("Compliance Score:", f"{rec.get('compliance_score', '')}%"),
            ("Inspection Type:", rec.get("inspection_type", "")),
            ("Previous Inspection:", rec.get("previous_inspection_date", "")),
            ("Notice Issued:", rec.get("notice_issued", "")),
            ("Letter Issued:", rec.get("letter_issued", ""))
        ]

        for label, value in details:
            if y < 4 * cm:
                c.showPage()
                y = height - 2 * cm
                c.setFont("Helvetica", 10)

            c.drawString(2 * cm, y, f"{label}")
            c.drawString(6 * cm, y, f"{value}")
            y -= 0.6 * cm

        # Add space for signatures
        if y < 8 * cm:
            c.showPage()
            y = height - 2 * cm

        c.setFont("Helvetica", 10)
        c.drawString(2 * cm, 4 * cm, "Inspector Signature: ____________________")
        c.drawString(2 * cm, 3 * cm, "Name: __________________________________")
        c.drawString(12 * cm, 4 * cm, "Date: __________")

        c.drawString(2 * cm, 1.5 * cm, "Facility Representative: ____________________")
        c.drawString(2 * cm, 1 * cm, "Name: __________________________________")

        c.save()
        print(f"PDF report generated: {fn}")
        return fn
    except Exception as e:
        print(f"PDF export error: {e}")
        import traceback
        traceback.print_exc()
        return None


def generate_summary_report(df: pd.DataFrame, checklists: list):
    try:
        from reportlab.lib.pagesizes import A4
        from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle
        from reportlab.lib.styles import getSampleStyleSheet
        from reportlab.lib import colors
        from reportlab.lib.units import inch

        if df.empty:
            return None

        os.makedirs("reports", exist_ok=True)
        fn = os.path.join("reports", f"summary_report_{dt.now().strftime('%Y%m%d_%H%M%S')}.pdf")

        # Create PDF
        doc = SimpleDocTemplate(fn, pagesize=A4,
                                rightMargin=72, leftMargin=72,
                                topMargin=72, bottomMargin=18)

        styles = getSampleStyleSheet()
        story = []

        # Title
        title = Paragraph("INSPECTION SUMMARY REPORT", styles['Title'])
        story.append(title)
        story.append(Spacer(1, 12))

        # Generation info
        gen_info = Paragraph(f"Generated on: {dt.now().strftime('%Y-%m-%d %H:%M:%S')}", styles['Normal'])
        story.append(gen_info)
        story.append(Spacer(1, 12))

        # Basic statistics
        total = len(df)
        story.append(Paragraph(f"Total Inspections: {total}", styles['Heading2']))
        story.append(Spacer(1, 6))

        # Compliance statistics
        if "compliance_score" in df.columns:
            df["compliance_score"] = pd.to_numeric(df["compliance_score"], errors="coerce").fillna(0)
            avg_compliance = round(df['compliance_score'].mean(), 1)
            max_compliance = round(df['compliance_score'].max(), 1)
            min_compliance = round(df['compliance_score'].min(), 1)

            comp_text = f"Compliance Statistics - Avg: {avg_compliance}%, Max: {max_compliance}%, Min: {min_compliance}%"
            story.append(Paragraph(comp_text, styles['Normal']))
            story.append(Spacer(1, 12))

        # Notices distribution
        if "notice_issued" in df.columns:
            story.append(Paragraph("Notices Issued", styles['Heading2']))
            nc = df["notice_issued"].fillna("None").value_counts()
            notice_data = [["Notice Type", "Count", "Percentage"]]
            for notice, count in nc.items():
                percentage = round((count / total) * 100, 1)
                notice_data.append([str(notice), str(count), f"{percentage}%"])

            notice_table = Table(notice_data, colWidths=[2.5 * inch, 1 * inch, 1.5 * inch])
            notice_table.setStyle(TableStyle([
                ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#4CAF50')),
                ('TEXTCOLOR', (0, 0), (-1, 0), colors.whitesmoke),
                ('ALIGN', (0, 0), (-1, -1), 'CENTER'),
                ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
                ('FONTSIZE', (0, 0), (-1, 0), 10),
                ('BOTTOMPADDING', (0, 0), (-1, 0), 12),
                ('BACKGROUND', (0, 1), (-1, -1), colors.HexColor('#f8f9fa')),
                ('GRID', (0, 0), (-1, -1), 1, colors.black)
            ]))
            story.append(notice_table)
            story.append(Spacer(1, 12))

        # Letters distribution
        if "letter_issued" in df.columns:
            story.append(Paragraph("Letters Issued", styles['Heading2']))
            lc = df["letter_issued"].fillna("None").value_counts()
            letter_data = [["Letter Type", "Count", "Percentage"]]
            for letter, count in lc.items():
                percentage = round((count / total) * 100, 1)
                letter_data.append([str(letter), str(count), f"{percentage}%"])

            letter_table = Table(letter_data, colWidths=[2.5 * inch, 1 * inch, 1.5 * inch])
            letter_table.setStyle(TableStyle([
                ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#2196F3')),
                ('TEXTCOLOR', (0, 0), (-1, 0), colors.whitesmoke),
                ('ALIGN', (0, 0), (-1, -1), 'CENTER'),
                ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
                ('FONTSIZE', (0, 0), (-1, 0), 10),
                ('BOTTOMPADDING', (0, 0), (-1, 0), 12),
                ('BACKGROUND', (0, 1), (-1, -1), colors.HexColor('#f8f9fa')),
                ('GRID', (0, 0), (-1, -1), 1, colors.black)
            ]))
            story.append(letter_table)
            story.append(Spacer(1, 12))

        # Compliance by checklist type
        if "compliance_score" in df.columns and "checklist_type" in df.columns:
            story.append(Paragraph("Average Compliance by Checklist Type", styles['Heading2']))
            by_check = df.groupby("checklist_type")["compliance_score"].mean().round(1).sort_values(ascending=False)
            check_data = [["Checklist Type", "Avg Compliance %"]]
            for checklist, score in by_check.items():
                check_data.append([str(checklist), f"{score}%"])

            check_table = Table(check_data, colWidths=[3 * inch, 2 * inch])
            check_table.setStyle(TableStyle([
                ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#FF9800')),
                ('TEXTCOLOR', (0, 0), (-1, 0), colors.whitesmoke),
                ('ALIGN', (0, 0), (-1, -1), 'CENTER'),
                ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
                ('FONTSIZE', (0, 0), (-1, 0), 10),
                ('BOTTOMPADDING', (0, 0), (-1, 0), 12),
                ('BACKGROUND', (0, 1), (-1, -1), colors.HexColor('#f8f9fa')),
                ('GRID', (0, 0), (-1, -1), 1, colors.black)
            ]))
            story.append(check_table)
            story.append(Spacer(1, 12))

        # Recent inspections
        story.append(Paragraph("Recent Inspections (Last 10)", styles['Heading2']))
        if "inspection_date" in df.columns:
            try:
                df_sorted = df.sort_values("inspection_date", ascending=False).head(10)
                recent_data = [["ID", "Facility", "Date", "Score", "Notice"]]
                for _, row in df_sorted.iterrows():
                    recent_data.append([
                        str(row.get("inspection_id", ""))[:8],
                        str(row.get("facility_name", ""))[:20],
                        str(row.get("inspection_date", ""))[:10],
                        f"{row.get('compliance_score', '')}%",
                        str(row.get("notice_issued", ""))[:15]
                    ])

                recent_table = Table(recent_data, colWidths=[1 * inch, 2 * inch, 1 * inch, 0.8 * inch, 1.2 * inch])
                recent_table.setStyle(TableStyle([
                    ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#9C27B0')),
                    ('TEXTCOLOR', (0, 0), (-1, 0), colors.whitesmoke),
                    ('ALIGN', (0, 0), (-1, -1), 'CENTER'),
                    ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
                    ('FONTSIZE', (0, 0), (-1, 0), 9),
                    ('FONTSIZE', (0, 1), (-1, -1), 8),
                    ('BOTTOMPADDING', (0, 0), (-1, 0), 12),
                    ('BACKGROUND', (0, 1), (-1, -1), colors.HexColor('#f8f9fa')),
                    ('GRID', (0, 0), (-1, -1), 1, colors.black)
                ]))
                story.append(recent_table)
            except Exception as e:
                story.append(Paragraph(f"Error generating recent inspections: {str(e)}", styles['Normal']))

        # Build PDF
        doc.build(story)
        print(f"Summary PDF generated: {fn}")
        return fn

    except Exception as e:
        print(f"Summary report error: {e}")
        import traceback
        traceback.print_exc()
        return None


class SplashScreen(Screen):
    def __init__(self, **kwargs):
        super().__init__(**kwargs)
        self.name = "splash"

    def on_enter(self):
        Clock.schedule_once(self.switch_to_main, 2)

    def switch_to_main(self, dt):
        self.manager.transition = SlideTransition(direction='left')
        self.manager.current = "main"


class MainScreen(Screen):
    def __init__(self, **kwargs):
        super().__init__(**kwargs)
        self.name = "main"


class NewInspectionScreen(Screen):
    def __init__(self, **kwargs):
        super().__init__(**kwargs)
        self.name = "new_inspection"
        self.checklists = []
        self.current_checklist = None
        self.inspection_data = {}

    def on_enter(self):
        self.checklists = load_checklists()
        self.load_checklist_spinner()

    def load_checklist_spinner(self):
        if self.checklists:
            self.ids.checklist_spinner.values = [cl['name'] for cl in self.checklists]
            self.ids.checklist_spinner.text = self.checklists[0]['name']
        else:
            self.ids.checklist_spinner.values = ["No checklists available"]
            self.ids.checklist_spinner.text = "No checklists available"

    def start_inspection(self):
        if not self.checklists:
            self.show_error("No checklists available. Please add checklists to the checklists folder.")
            return

        checklist_name = self.ids.checklist_spinner.text
        self.current_checklist = next((cl for cl in self.checklists if cl['name'] == checklist_name), None)

        if not self.current_checklist:
            self.show_error("No checklist selected")
            return

        # Initialize inspection data
        self.inspection_data = {
            "inspection_id": generate_inspection_id(pd.DataFrame()),
            "inspection_date": dt.now().isoformat(timespec="seconds"),
            "checklist_type": checklist_name,
            "inspector_name": self.ids.inspector_name.text,
            "inspector_id": self.ids.inspector_id.text,
            "facility_name": self.ids.facility_name.text,
            "facility_license": self.ids.facility_license.text,
            "physical_address": self.ids.physical_address.text,
            "region": self.ids.region.text,
            "county": self.ids.county.text,
            "sub_county": self.ids.sub_county.text,
            "gps_coordinates": self.get_gps_coordinates(),
            "photos": ""
        }

        if not all([self.inspection_data['inspector_name'], self.inspection_data['facility_name']]):
            self.show_error("Inspector name and Facility name are required")
            return

        # Start with questions screen
        questions_screen = self.manager.get_screen('inspection_questions')
        questions_screen.checklist = self.current_checklist
        questions_screen.inspection_data = self.inspection_data
        questions_screen.current_index = 0
        questions_screen.answers = {}

        self.manager.transition = SlideTransition(direction='left')
        self.manager.current = "inspection_questions"

    def get_gps_coordinates(self):
        if geocoder is not None:
            try:
                g = geocoder.ip("me")
                if g.ok and g.latlng:
                    return f"{g.latlng[0]},{g.latlng[1]}"
            except Exception:
                pass
        return self.ids.gps_coordinates.text or ""

    def show_error(self, message):
        content = BoxLayout(orientation='vertical', spacing=10)
        content.add_widget(Label(text=message))
        btn = Button(text='OK', size_hint_y=None, height=50)
        popup = Popup(title='Error', content=content, size_hint=(0.8, 0.4))
        btn.bind(on_press=popup.dismiss)
        content.add_widget(btn)
        popup.open()


class InspectionQuestionsScreen(Screen):
    def __init__(self, **kwargs):
        super().__init__(**kwargs)
        self.name = "inspection_questions"
        self.checklist = None
        self.inspection_data = {}
        self.answers = {}
        self.current_index = 0

    def on_enter(self):
        self.load_question()

    def load_question(self):
        if not self.checklist or self.current_index >= len(self.checklist['questions']):
            self.complete_inspection()
            return

        current_question = self.checklist['questions'][self.current_index]
        self.ids.question_label.text = f"{self.current_index + 1}. {current_question['text']}"
        self.ids.question_type_label.text = f"Type: {current_question['type'].upper()}"

        # Clear previous input widgets
        self.ids.answer_input.clear_widgets()

        if current_question['type'] == 'yesno':
            self.setup_yesno_buttons(current_question)
        else:
            self.setup_text_input(current_question)

    def setup_yesno_buttons(self, question):
        layout = BoxLayout(orientation='horizontal', spacing=10, size_hint_y=None, height=50)

        yes_btn = ToggleButton(text='Yes', group='yesno')
        no_btn = ToggleButton(text='No', group='yesno')
        na_btn = ToggleButton(text='N/A', group='yesno')

        yes_btn.bind(on_press=lambda x: self.save_answer(question['id'], 'Y'))
        no_btn.bind(on_press=lambda x: self.save_answer(question['id'], 'N'))
        na_btn.bind(on_press=lambda x: self.save_answer(question['id'], 'NA'))

        layout.add_widget(yes_btn)
        layout.add_widget(no_btn)
        layout.add_widget(na_btn)

        self.ids.answer_input.add_widget(layout)

    def setup_text_input(self, question):
        text_input = TextInput(
            multiline=True,
            size_hint_y=None,
            height=100,
            hint_text='Enter your answer here...'
        )
        text_input.bind(text=lambda instance, value: self.save_answer(question['id'], value))
        self.ids.answer_input.add_widget(text_input)

    def save_answer(self, question_id, answer):
        self.answers[question_id] = answer

    def next_question(self):
        current_question = self.checklist['questions'][self.current_index]
        if current_question['id'] not in self.answers:
            self.show_error("Please answer this question before continuing")
            return

        self.current_index += 1
        self.load_question()

    def previous_question(self):
        if self.current_index > 0:
            self.current_index -= 1
            self.load_question()

    def complete_inspection(self):
        # Merge answers with inspection data
        self.inspection_data.update(self.answers)

        # Calculate compliance score
        self.inspection_data["compliance_score"] = compute_inspection_compliance_from_checklist(
            self.inspection_data, self.checklist
        )

        # Move to completion screen
        completion_screen = self.manager.get_screen('inspection_complete')
        completion_screen.inspection_data = self.inspection_data
        completion_screen.checklist = self.checklist
        self.manager.transition = SlideTransition(direction='left')
        self.manager.current = "inspection_complete"

    def show_error(self, message):
        content = BoxLayout(orientation='vertical', spacing=10)
        content.add_widget(Label(text=message))
        btn = Button(text='OK', size_hint_y=None, height=50)
        popup = Popup(title='Error', content=content, size_hint=(0.8, 0.4))
        btn.bind(on_press=popup.dismiss)
        content.add_widget(btn)
        popup.open()


class InspectionCompleteScreen(Screen):
    def __init__(self, **kwargs):
        super().__init__(**kwargs)
        self.name = "inspection_complete"
        self.inspection_data = {}
        self.checklist = None

    def on_enter(self):
        if self.inspection_data:
            score = self.inspection_data.get("compliance_score", 0)
            self.ids.score_label.text = f"Compliance Score: {score}%"

            # Determine notice type
            NOTICE_THRESHOLDS = {"none_min": 80, "improve_min": 50}
            SUGGESTED_LETTER = {"None": "Compliance Letter", "Improvement Notice": "Warning Letter",
                                "Non-Compliance Notice": "Show Cause Letter"}

            if score >= NOTICE_THRESHOLDS["none_min"]:
                notice = "None"
            elif score >= NOTICE_THRESHOLDS["improve_min"]:
                notice = "Improvement Notice"
            else:
                notice = "Non-Compliance Notice"

            self.ids.notice_label.text = f"Notice: {notice}"
            suggested = SUGGESTED_LETTER.get(notice, "None")
            self.ids.letter_spinner.text = suggested

    def save_inspection(self):
        # Load existing data
        df = load_data()

        # Add facility history
        facility = (self.inspection_data.get("facility_name") or "").strip()
        if facility:
            prev = df[df["facility_name"].astype(str).str.strip() == facility]
            count = prev.shape[0]
            self.inspection_data["inspection_count"] = count + 1
            self.inspection_data["inspection_type"] = "New" if count == 0 else "Follow-up"
            if count > 0:
                try:
                    prev_date = pd.to_datetime(prev["inspection_date"]).max()
                    self.inspection_data["previous_inspection_date"] = str(prev_date.date())
                except Exception:
                    self.inspection_data["previous_inspection_date"] = ""
            else:
                self.inspection_data["previous_inspection_date"] = ""
        else:
            self.inspection_data["inspection_count"] = 1
            self.inspection_data["inspection_type"] = "New"
            self.inspection_data["previous_inspection_date"] = ""

        # Set notice and letter
        NOTICE_THRESHOLDS = {"none_min": 80, "improve_min": 50}
        score = float(self.inspection_data.get("compliance_score") or 0.0)
        if score >= NOTICE_THRESHOLDS["none_min"]:
            self.inspection_data["notice_issued"] = "None"
        elif score >= NOTICE_THRESHOLDS["improve_min"]:
            self.inspection_data["notice_issued"] = "Improvement Notice"
        else:
            self.inspection_data["notice_issued"] = "Non-Compliance Notice"

        self.inspection_data["letter_issued"] = self.ids.letter_spinner.text

        # Save to dataframe
        for k in self.inspection_data.keys():
            if k not in df.columns:
                df[k] = ""

        df = pd.concat([df, pd.DataFrame([self.inspection_data])], ignore_index=True)
        save_data(df)

        # Export PDF
        try:
            result = export_pdf_for_inspection(df, self.inspection_data['inspection_id'])
            if result:
                self.show_success(f"Inspection saved and PDF generated!\nFile: {os.path.basename(result)}")
            else:
                self.show_success("Inspection saved but PDF generation failed")
        except Exception as e:
            self.show_success(f"Inspection saved but PDF generation failed: {str(e)}")

    def show_success(self, message):
        content = BoxLayout(orientation='vertical', spacing=10)
        content.add_widget(Label(text=message))
        btn = Button(text='OK', size_hint_y=None, height=50)
        popup = Popup(title='Success', content=content, size_hint=(0.8, 0.4))
        btn.bind(on_press=popup.dismiss)
        content.add_widget(btn)

        popup.bind(on_dismiss=lambda x: self.return_to_main())
        popup.open()

    def return_to_main(self):
        self.manager.transition = SlideTransition(direction='right')
        self.manager.current = "main"


class SearchScreen(Screen):
    def __init__(self, **kwargs):
        super().__init__(**kwargs)
        self.name = "search"

    def perform_search(self):
        df = load_data()
        if df.empty:
            self.show_result("No data available")
            return

        search_type = self.ids.search_type.text
        search_value = self.ids.search_value.text.strip()

        if not search_value:
            self.show_result("Please enter search value")
            return

        if search_type == "Facility contains":
            results = df[df["facility_name"].astype(str).str.contains(search_value, case=False, na=False)]
        elif search_type == "County":
            results = df[df["county"].astype(str).str.contains(search_value, case=False, na=False)]
        else:  # Inspection ID
            results = df[df["inspection_id"].astype(str) == search_value]

        if results.empty:
            self.show_result("No matches found")
        else:
            result_text = "\n".join([
                f"{row['inspection_id']}: {row['facility_name']} ({row['inspection_date'][:10]}) - Score: {row.get('compliance_score', 'N/A')}%"
                for _, row in results.iterrows()
            ])
            self.show_result(f"Found {len(results)} matches:\n\n{result_text}")

    def show_result(self, message):
        content = BoxLayout(orientation='vertical')
        scroll = ScrollView()
        label = Label(text=message, text_size=(400, None), size_hint_y=None)
        label.bind(texture_size=lambda instance, size: setattr(instance, 'height', size[1]))
        scroll.add_widget(label)
        content.add_widget(scroll)

        btn = Button(text='OK', size_hint_y=None, height=50)
        popup = Popup(title='Search Results', content=content, size_hint=(0.9, 0.7))
        btn.bind(on_press=popup.dismiss)
        content.add_widget(btn)
        popup.open()


class VisualizationScreen(Screen):
    def __init__(self, **kwargs):
        super().__init__(**kwargs)
        self.name = "visualization"

    def show_visualization(self, chart_type):
        df = load_data()
        if df.empty:
            self.show_error("No data available for visualization")
            return

        try:
            if chart_type == "county":
                self.create_county_chart(df)
            elif chart_type == "compliance":
                self.create_compliance_chart(df)
            elif chart_type == "trend":
                self.create_trend_chart(df)
            elif chart_type == "notices":
                self.create_notices_chart(df)
        except Exception as e:
            self.show_error(f"Error creating visualization: {str(e)}")

    def create_county_chart(self, df):
        counts = df["county"].fillna("Unknown").value_counts()
        plt.figure(figsize=(10, 6))
        counts.plot(kind="bar")
        plt.title("Inspections per County")
        plt.xticks(rotation=45, ha="right")
        plt.tight_layout()

        # Save plot to file and show
        plot_path = os.path.join("reports", "county_chart.png")
        os.makedirs("reports", exist_ok=True)
        plt.savefig(plot_path)
        plt.show()
        self.show_result(f"County distribution chart generated!\nSaved to: {plot_path}")

    def create_compliance_chart(self, df):
        df["compliance_score"] = pd.to_numeric(df["compliance_score"], errors="coerce").fillna(0)
        by_check = df.groupby("checklist_type")["compliance_score"].mean().sort_values(ascending=False)

        plt.figure(figsize=(10, 6))
        by_check.plot(kind="bar")
        plt.ylim(0, 100)
        plt.title("Average Compliance per Checklist Type")
        plt.xticks(rotation=45, ha="right")
        plt.tight_layout()

        plot_path = os.path.join("reports", "compliance_chart.png")
        plt.savefig(plot_path)
        plt.show()
        self.show_result(f"Compliance chart generated!\nSaved to: {plot_path}")

    def create_trend_chart(self, df):
        df["date_only"] = pd.to_datetime(df["inspection_date"]).dt.date
        counts = df["date_only"].value_counts().sort_index()

        plt.figure(figsize=(12, 6))
        plt.plot(counts.index.astype(str), counts.values, marker="o")
        plt.title("Inspections Over Time")
        plt.xticks(rotation=45, ha="right")
        plt.tight_layout()

        plot_path = os.path.join("reports", "trend_chart.png")
        plt.savefig(plot_path)
        plt.show()
        self.show_result(f"Trend chart generated!\nSaved to: {plot_path}")

    def create_notices_chart(self, df):
        if "notice_issued" in df.columns:
            notices = df["notice_issued"].fillna("None").value_counts()

            plt.figure(figsize=(8, 8))
            plt.pie(notices.values, labels=notices.index, autopct='%1.1f%%')
            plt.title("Distribution of Notices Issued")

            plot_path = os.path.join("reports", "notices_chart.png")
            plt.savefig(plot_path)
            plt.show()
            self.show_result(f"Notices distribution chart generated!\nSaved to: {plot_path}")
        else:
            self.show_error("No notice data available")

    def show_result(self, message):
        content = BoxLayout(orientation='vertical')
        scroll = ScrollView()
        label = Label(text=message, text_size=(400, None), size_hint_y=None)
        label.bind(texture_size=lambda instance, size: setattr(instance, 'height', size[1]))
        scroll.add_widget(label)
        content.add_widget(scroll)

        btn = Button(text='OK', size_hint_y=None, height=50)
        popup = Popup(title='Visualization Result', content=content, size_hint=(0.9, 0.7))
        btn.bind(on_press=popup.dismiss)
        content.add_widget(btn)
        popup.open()

    def show_error(self, message):
        content = BoxLayout(orientation='vertical', spacing=10)
        content.add_widget(Label(text=message))
        btn = Button(text='OK', size_hint_y=None, height=50)
        popup = Popup(title='Error', content=content, size_hint=(0.8, 0.4))
        btn.bind(on_press=popup.dismiss)
        content.add_widget(btn)
        popup.open()


class ReportsScreen(Screen):
    def __init__(self, **kwargs):
        super().__init__(**kwargs)
        self.name = "reports"

    def generate_single_report(self):
        inspection_id = self.ids.single_report_id.text.strip()
        if not inspection_id:
            self.show_error("Please enter an inspection ID")
            return

        df = load_data()
        if df.empty:
            self.show_error("No inspection data available")
            return

        # Check if inspection exists
        if inspection_id not in df["inspection_id"].values:
            self.show_error(f"Inspection ID '{inspection_id}' not found")
            return

        try:
            result = export_pdf_for_inspection(df, inspection_id)
            if result:
                # Show success with file path
                file_size = os.path.getsize(result) if os.path.exists(result) else 0
                file_size_kb = round(file_size / 1024, 1)
                self.show_result(
                    f"Single report generated successfully!\n\nFile: {os.path.basename(result)}\nSize: {file_size_kb} KB\nLocation: {os.path.abspath(result)}")
            else:
                self.show_error("Report generation failed - no file was created")
        except Exception as e:
            self.show_error(f"Error generating report: {str(e)}")

    def generate_summary_report(self):
        df = load_data()
        if df.empty:
            self.show_error("No inspection data available")
            return

        try:
            checklists = load_checklists()
            result = generate_summary_report(df, checklists)
            if result:
                # Show success with file path
                file_size = os.path.getsize(result) if os.path.exists(result) else 0
                file_size_kb = round(file_size / 1024, 1)
                self.show_result(
                    f"Summary report generated successfully!\n\nFile: {os.path.basename(result)}\nSize: {file_size_kb} KB\nLocation: {os.path.abspath(result)}")
            else:
                self.show_error("Summary report generation failed - no file was created")
        except Exception as e:
            self.show_error(f"Error generating summary report: {str(e)}")

    def show_result(self, message):
        content = BoxLayout(orientation='vertical')
        scroll = ScrollView()
        label = Label(text=message, text_size=(400, None), size_hint_y=None)
        label.bind(texture_size=lambda instance, size: setattr(instance, 'height', size[1]))
        scroll.add_widget(label)
        content.add_widget(scroll)

        btn = Button(text='OK', size_hint_y=None, height=50)
        popup = Popup(title='Report Generation Success', content=content, size_hint=(0.9, 0.7))
        btn.bind(on_press=popup.dismiss)
        content.add_widget(btn)
        popup.open()

    def show_error(self, message):
        content = BoxLayout(orientation='vertical', spacing=10)
        content.add_widget(Label(text=message))
        btn = Button(text='OK', size_hint_y=None, height=50)
        popup = Popup(title='Error', content=content, size_hint=(0.8, 0.4))
        btn.bind(on_press=popup.dismiss)
        content.add_widget(btn)
        popup.open()


class InspectionApp(App):
    def build(self):
        self.title = "Inspection Mobile App"

        # Initialize directories
        ensure_dirs()

        # Create screen manager
        sm = ScreenManager()
        sm.add_widget(SplashScreen())
        sm.add_widget(MainScreen())
        sm.add_widget(NewInspectionScreen())
        sm.add_widget(InspectionQuestionsScreen())
        sm.add_widget(InspectionCompleteScreen())
        sm.add_widget(SearchScreen())
        sm.add_widget(VisualizationScreen())
        sm.add_widget(ReportsScreen())

        return sm


if __name__ == '__main__':
    InspectionApp().run()