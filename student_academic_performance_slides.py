"""
Student Academic Performance Analysis - Python Sem 1 project

This program creates the data and presentation for a 10-slide analysis of
30 students. It uses Python, Pandas, NumPy, Matplotlib, file handling,
functions, loops, dictionaries and exception handling.

Files created in the output folder:
    student_performance_data.csv
    student_performance_summary.json
    Student_Academic_Performance_Generated.pptx
    charts/  (PNG chart images used in the presentation)

Install the required packages once with:
    pip install pandas numpy matplotlib python-pptx

Run with:
    python student_academic_performance_slides.py
"""

import json
import os
from pathlib import Path

import numpy as np
import pandas as pd
import matplotlib
matplotlib.use("Agg")  # Allows charts to be saved without opening chart windows.
import matplotlib.pyplot as plt

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.util import Inches, Pt


# ---------- project settings ----------

OUTPUT_FOLDER = "student_performance_output"
DATA_FILE = "student_performance_data.csv"
SUMMARY_FILE = "student_performance_summary.json"
PPT_FILE = "Student_Academic_Performance_Generated.pptx"

RANDOM_SEED = 42
STUDENT_COUNT = 30

# Colours used in the presentation and charts.
DARK_TEAL = "12403F"
TEAL = "3D8B8B"
CORAL = "E07A5F"
YELLOW = "F2B134"
CHART_TEAL = f"#{TEAL}"
CHART_CORAL = f"#{CORAL}"
CHART_YELLOW = f"#{YELLOW}"
CHART_DARK_TEAL = f"#{DARK_TEAL}"
CREAM = "F7F3EA"
PALE_TEAL = "DDEDEC"
DARK_TEXT = "263B3A"
MUTED_TEXT = "667574"
WHITE = "FFFFFF"

SUBJECTS = ["Maths", "Physics", "CS"]
TESTS = ["Test1", "Test2", "Test3"]


# ---------- data creation ----------

def create_dataset():
    """Create the same 30-row synthetic dataset used in the practical file."""
    np.random.seed(RANDOM_SEED)

    names = [
        "Aarav", "Diya", "Rohan", "Sneha", "Kabir", "Meera", "Arjun", "Isha",
        "Vivaan", "Anaya", "Aditya", "Kavya", "Dev", "Riya", "Yash", "Tanvi",
        "Karan", "Pooja", "Nikhil", "Sana", "Harsh", "Neha", "Rahul", "Ira",
        "Manav", "Simran", "Ayaan", "Palak", "Tushar", "Zoya"
    ]

    # First create the student details.
    df = pd.DataFrame({
        "Student_ID": range(101, 101 + STUDENT_COUNT),
        "Name": names,
        "Section": np.random.choice(["A", "B", "C"], STUDENT_COUNT),
        "Gender": np.random.choice(["Male", "Female"], STUDENT_COUNT),
        "Attendance": np.random.randint(60, 99, STUDENT_COUNT),
        "Study_Hours": np.round(np.random.uniform(1, 6, STUDENT_COUNT), 1),
        "Tuition": np.random.choice(
            ["Yes", "No"], STUDENT_COUNT, p=[0.4, 0.6]
        ),
    })

    # The base score is influenced by attendance and daily study hours.
    base = 28 + 7 * df["Study_Hours"] + 0.25 * df["Attendance"]

    # Create the three subject marks and the three unit test scores.
    df["Maths"] = np.clip(
        base + np.random.normal(0, 6, STUDENT_COUNT), 0, 100
    ).round().astype(int)
    df["Physics"] = np.clip(
        base + np.random.normal(-3, 6, STUDENT_COUNT), 0, 100
    ).round().astype(int)
    df["CS"] = np.clip(
        base + np.random.normal(3, 6, STUDENT_COUNT), 0, 100
    ).round().astype(int)

    df["Test1"] = np.clip(
        base - 6 + np.random.normal(0, 5, STUDENT_COUNT), 0, 100
    ).round().astype(int)
    df["Test2"] = np.clip(
        base - 2 + np.random.normal(0, 5, STUDENT_COUNT), 0, 100
    ).round().astype(int)
    df["Test3"] = np.clip(
        base + 3 + np.random.normal(0, 5, STUDENT_COUNT), 0, 100
    ).round().astype(int)

    # Add total marks, percentage and grade for each student.
    df["Total"] = df[SUBJECTS].sum(axis=1)
    df["Percentage"] = (df["Total"] / len(SUBJECTS)).round(1)
    df["Grade"] = pd.cut(
        df["Percentage"],
        bins=[0, 50, 60, 70, 100],
        labels=["D", "C", "B", "A"]
    )

    return df


# ---------- analysis and summary ----------

def calculate_analysis(df):
    """Calculate the values used in the presentation slides."""
    subject_averages = df[SUBJECTS].mean().round(1)
    section_averages = df.groupby("Section")["Percentage"].mean().reindex(
        ["A", "B", "C"]
    ).round(1)
    section_attendance = df.groupby("Section")["Attendance"].mean().reindex(
        ["A", "B", "C"]
    ).round(1)
    section_study_hours = df.groupby("Section")["Study_Hours"].mean().reindex(
        ["A", "B", "C"]
    ).round(2)

    grade_counts = df["Grade"].value_counts().reindex(
        ["A", "B", "C", "D"], fill_value=0
    )
    tuition_averages = df.groupby("Tuition")["Percentage"].mean()
    test_averages = df[TESTS].mean().round(1)

    attendance_correlation = df["Attendance"].corr(df["Percentage"])
    study_correlation = df["Study_Hours"].corr(df["Percentage"])

    # Slope of the best-fit line: estimated percentage points per extra hour.
    study_slope, study_intercept = np.polyfit(
        df["Study_Hours"], df["Percentage"], 1
    )

    return {
        "student_count": int(len(df)),
        "column_count": int(len(df.columns) - 3),
        "section_count": int(df["Section"].nunique()),
        "subject_count": len(SUBJECTS),
        "unit_test_count": len(TESTS),
        "missing_values": int(df.isnull().sum().sum()),
        "duplicate_rows": int(df.duplicated().sum()),
        "average_attendance": round(float(df["Attendance"].mean()), 1),
        "average_study_hours": round(float(df["Study_Hours"].mean()), 2),
        "subject_averages": {k: float(v) for k, v in subject_averages.items()},
        "section_averages": {k: float(v) for k, v in section_averages.items()},
        "section_attendance": {k: float(v) for k, v in section_attendance.items()},
        "section_study_hours": {k: float(v) for k, v in section_study_hours.items()},
        "grade_counts": {k: int(v) for k, v in grade_counts.items()},
        "tuition_averages": {
            k: round(float(v), 1) for k, v in tuition_averages.items()
        },
        "test_averages": {k: float(v) for k, v in test_averages.items()},
        "attendance_correlation": round(float(attendance_correlation), 2),
        "study_hours_correlation": round(float(study_correlation), 2),
        "study_hours_slope": round(float(study_slope), 1),
        "study_hours_intercept": round(float(study_intercept), 2),
    }


def save_data_files(df, analysis, output_dir):
    """Save the dataset and calculated summary to files."""
    csv_path = output_dir / DATA_FILE
    summary_path = output_dir / SUMMARY_FILE

    df.to_csv(csv_path, index=False, encoding="utf-8")
    with open(summary_path, "w", encoding="utf-8") as file:
        json.dump(analysis, file, indent=2)

    return csv_path, summary_path


# ---------- chart creation ----------

def save_charts(df, analysis, chart_dir):
    """Create and save the charts that will be placed in the PowerPoint."""
    chart_dir.mkdir(parents=True, exist_ok=True)
    plt.rcParams.update({
        "font.family": "DejaVu Sans",
        "font.size": 10,
        "axes.titlesize": 14,
        "axes.labelsize": 10,
    })

    chart_paths = {}

    # Chart 1: average marks by subject.
    fig, ax = plt.subplots(figsize=(7.2, 4.0))
    averages = df[SUBJECTS].mean()
    bars = ax.bar(SUBJECTS, averages.values, color=[CHART_CORAL, CHART_TEAL, CHART_YELLOW])
    ax.bar_label(bars, fmt="%.1f", padding=3)
    ax.set_title("Average Marks by Subject")
    ax.set_ylabel("Average marks (out of 100)")
    ax.set_ylim(0, 100)
    ax.spines[["top", "right"]].set_visible(False)
    fig.tight_layout()
    chart_paths["subjects"] = chart_dir / "average_marks_by_subject.png"
    fig.savefig(chart_paths["subjects"], dpi=180, bbox_inches="tight")
    plt.close(fig)

    # Chart 2: average percentage by section.
    fig, ax = plt.subplots(figsize=(7.2, 4.0))
    section_avg = df.groupby("Section")["Percentage"].mean().reindex(["A", "B", "C"])
    bars = ax.bar(section_avg.index, section_avg.values, color=[CHART_CORAL, CHART_TEAL, CHART_YELLOW])
    ax.bar_label(bars, fmt="%.1f%%", padding=3)
    ax.set_title("Average Performance by Section")
    ax.set_ylabel("Average percentage")
    ax.set_ylim(0, 100)
    ax.spines[["top", "right"]].set_visible(False)
    fig.tight_layout()
    chart_paths["sections"] = chart_dir / "performance_by_section.png"
    fig.savefig(chart_paths["sections"], dpi=180, bbox_inches="tight")
    plt.close(fig)

    # Chart 3: attendance against percentage, including a trend line.
    fig, ax = plt.subplots(figsize=(7.2, 4.0))
    ax.scatter(df["Attendance"], df["Percentage"], color=CHART_TEAL, s=55,
               edgecolor="white", linewidth=0.6)
    m, c = np.polyfit(df["Attendance"], df["Percentage"], 1)
    xs = np.linspace(df["Attendance"].min(), df["Attendance"].max(), 60)
    ax.plot(xs, m * xs + c, color=CHART_CORAL, linestyle="--", linewidth=2)
    ax.set_title("Attendance vs Percentage")
    ax.set_xlabel("Attendance (%)")
    ax.set_ylabel("Student percentage")
    ax.set_ylim(45, 100)
    ax.grid(alpha=0.2)
    fig.tight_layout()
    chart_paths["attendance"] = chart_dir / "attendance_vs_marks.png"
    fig.savefig(chart_paths["attendance"], dpi=180, bbox_inches="tight")
    plt.close(fig)

    # Chart 4: study hours against percentage, coloured by tuition status.
    fig, ax = plt.subplots(figsize=(7.2, 4.0))
    tuition_colors = {"Yes": CHART_CORAL, "No": CHART_TEAL}
    for tuition, group in df.groupby("Tuition"):
        ax.scatter(
            group["Study_Hours"], group["Percentage"],
            color=tuition_colors[tuition], s=55, edgecolor="white",
            linewidth=0.6, label=f"Tuition: {tuition}"
        )
    slope = analysis["study_hours_slope"]
    intercept = analysis["study_hours_intercept"]
    xs = np.linspace(df["Study_Hours"].min(), df["Study_Hours"].max(), 60)
    ax.plot(xs, slope * xs + intercept, color=CHART_DARK_TEAL,
            linestyle="--", linewidth=2, label="Trend line")
    ax.set_title("Study Hours vs Percentage")
    ax.set_xlabel("Study hours per day")
    ax.set_ylabel("Student percentage")
    ax.set_ylim(45, 100)
    ax.grid(alpha=0.2)
    ax.legend(frameon=False)
    fig.tight_layout()
    chart_paths["study_hours"] = chart_dir / "study_hours_vs_marks.png"
    fig.savefig(chart_paths["study_hours"], dpi=180, bbox_inches="tight")
    plt.close(fig)

    # Chart 5: grade distribution.
    fig, ax = plt.subplots(figsize=(7.2, 4.0))
    grades = df["Grade"].value_counts().reindex(["A", "B", "C", "D"], fill_value=0)
    bars = ax.bar(grades.index, grades.values, color=[CHART_TEAL, CHART_YELLOW, CHART_CORAL, "#9AA5B1"])
    ax.bar_label(bars, padding=3)
    ax.set_title("Grade Distribution")
    ax.set_xlabel("Grade")
    ax.set_ylabel("Number of students")
    ax.set_ylim(0, max(grades.values) + 4)
    ax.spines[["top", "right"]].set_visible(False)
    fig.tight_layout()
    chart_paths["grades"] = chart_dir / "grade_distribution.png"
    fig.savefig(chart_paths["grades"], dpi=180, bbox_inches="tight")
    plt.close(fig)

    # Chart 6: average percentage by tuition status.
    fig, ax = plt.subplots(figsize=(7.2, 4.0))
    tuition_avg = df.groupby("Tuition")["Percentage"].mean().reindex(["No", "Yes"])
    bars = ax.bar(tuition_avg.index, tuition_avg.values, color=[CHART_TEAL, CHART_CORAL])
    ax.bar_label(bars, fmt="%.1f%%", padding=3)
    ax.set_title("Average Percentage: Tuition vs No Tuition")
    ax.set_xlabel("Tuition")
    ax.set_ylabel("Average percentage")
    ax.set_ylim(0, 100)
    ax.spines[["top", "right"]].set_visible(False)
    fig.tight_layout()
    chart_paths["tuition"] = chart_dir / "effect_of_tuition.png"
    fig.savefig(chart_paths["tuition"], dpi=180, bbox_inches="tight")
    plt.close(fig)

    # Chart 7: unit test averages.
    fig, ax = plt.subplots(figsize=(7.2, 4.0))
    test_avg = df[TESTS].mean()
    ax.plot(TESTS, test_avg.values, marker="o", color=CHART_DARK_TEAL, linewidth=2.5)
    for index, value in enumerate(test_avg.values):
        ax.annotate(f"{value:.1f}", (index, value), xytext=(0, 9),
                    textcoords="offset points", ha="center")
    ax.set_title("Class Average Across Unit Tests")
    ax.set_xlabel("Unit test")
    ax.set_ylabel("Average marks (out of 100)")
    ax.set_ylim(55, 85)
    ax.grid(alpha=0.2)
    fig.tight_layout()
    chart_paths["tests"] = chart_dir / "unit_test_averages.png"
    fig.savefig(chart_paths["tests"], dpi=180, bbox_inches="tight")
    plt.close(fig)

    return chart_paths


# ---------- PowerPoint helper functions ----------

def rgb(hex_colour):
    """Convert a hex colour such as '12403F' into a PowerPoint RGB colour."""
    return RGBColor.from_string(hex_colour)


def add_text(slide, text, x, y, width, height, size=18,
             colour=DARK_TEXT, bold=False, align=None):
    """Add a text box with consistent font and spacing."""
    box = slide.shapes.add_textbox(
        Inches(x), Inches(y), Inches(width), Inches(height)
    )
    frame = box.text_frame
    frame.clear()
    frame.word_wrap = True
    frame.margin_left = Inches(0.04)
    frame.margin_right = Inches(0.04)
    frame.margin_top = Inches(0.02)
    frame.margin_bottom = Inches(0.02)
    frame.vertical_anchor = MSO_ANCHOR.MIDDLE

    paragraph = frame.paragraphs[0]
    if align is not None:
        paragraph.alignment = align
    run = paragraph.add_run()
    run.text = str(text)
    run.font.name = "Aptos"
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = rgb(colour)
    return box


def add_rectangle(slide, x, y, width, height, fill_colour,
                  line_colour=None, rounded=True):
    """Draw a filled rectangle or rounded card."""
    shape_type = MSO_SHAPE.ROUNDED_RECTANGLE if rounded else MSO_SHAPE.RECTANGLE
    shape = slide.shapes.add_shape(
        shape_type, Inches(x), Inches(y), Inches(width), Inches(height)
    )
    shape.fill.solid()
    shape.fill.fore_color.rgb = rgb(fill_colour)
    if line_colour:
        shape.line.color.rgb = rgb(line_colour)
    else:
        shape.line.fill.background()
    return shape


def add_base_slide(prs, title, subtitle, slide_number):
    """Create a slide with the project's title, subtitle and footer."""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    background = slide.background.fill
    background.solid()
    background.fore_color.rgb = rgb(CREAM)

    # Small top accent and title.
    add_rectangle(slide, 0.55, 0.42, 0.12, 0.55, TEAL, rounded=False)
    add_text(slide, title, 0.82, 0.35, 11.8, 0.55,
             size=25, colour=DARK_TEAL, bold=True)
    add_text(slide, subtitle, 0.84, 0.94, 11.6, 0.42,
             size=10, colour=MUTED_TEXT)

    # Footer line and slide number.
    line = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, Inches(0.65), Inches(7.08), Inches(12.0), Inches(0.012)
    )
    line.fill.solid()
    line.fill.fore_color.rgb = rgb("D4DEDA")
    line.line.fill.background()
    add_text(slide, "STUDENT ACADEMIC PERFORMANCE ANALYSIS", 0.75, 7.12,
             8.0, 0.2, size=7, colour=MUTED_TEXT)
    add_text(slide, f"{slide_number:02d} / 10", 11.55, 7.1,
             1.0, 0.22, size=8, colour=MUTED_TEXT, align=PP_ALIGN.RIGHT)
    return slide


def add_insight_card(slide, heading, body, x=8.8, y=2.0, width=3.7, height=3.6):
    """Add a pale teal explanation card beside a chart."""
    add_rectangle(slide, x, y, width, height, PALE_TEAL)
    add_text(slide, heading, x + 0.25, y + 0.25, width - 0.5, 0.45,
             size=15, colour=DARK_TEAL, bold=True)
    add_text(slide, body, x + 0.25, y + 0.85, width - 0.5, height - 1.05,
             size=12, colour=DARK_TEXT)


def add_chart(slide, chart_path, x=0.7, y=1.75, width=7.8, height=4.85):
    """Place a saved PNG chart onto a slide."""
    slide.shapes.add_picture(
        str(chart_path), Inches(x), Inches(y), width=Inches(width), height=Inches(height)
    )


def add_bullet_list(slide, items, x, y, width, line_gap=0.78,
                    bullet_colour=TEAL, text_size=15):
    """Display a simple list with a coloured dot and text for each item."""
    for index, item in enumerate(items):
        current_y = y + index * line_gap
        dot = slide.shapes.add_shape(
            MSO_SHAPE.OVAL, Inches(x), Inches(current_y + 0.12),
            Inches(0.14), Inches(0.14)
        )
        dot.fill.solid()
        dot.fill.fore_color.rgb = rgb(bullet_colour)
        dot.line.fill.background()
        add_text(slide, item, x + 0.3, current_y, width - 0.3,
                 line_gap - 0.05, size=text_size, colour=DARK_TEXT)


# ---------- 10-slide presentation ----------

def create_presentation(df, analysis, chart_paths, output_path):
    """Build an editable 10-slide PowerPoint from the generated data."""
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)

    # Slide 1: title slide.
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = rgb(DARK_TEAL)
    add_text(slide, "ESSENTIALS OF DATA SCIENCE", 0.95, 0.8, 5.4, 0.35,
             size=11, colour="B8D9D4", bold=True)
    add_text(slide, "Student Academic\nPerformance Analysis", 0.9, 1.55,
             7.5, 2.1, size=34, colour=WHITE, bold=True)
    add_text(slide, "A study of student marks, attendance and study habits", 0.98,
             3.9, 7.5, 0.55, size=17, colour="E0ECE8")
    add_text(slide, "Synthetic dataset created with Python for practice", 0.98,
             4.5, 7.5, 0.4, size=12, colour="B8D9D4")
    add_rectangle(slide, 9.2, 1.25, 2.7, 4.6, TEAL)
    add_text(slide, "30", 9.55, 1.85, 2.0, 0.9, size=42, colour=WHITE,
             bold=True, align=PP_ALIGN.CENTER)
    add_text(slide, "STUDENTS", 9.55, 2.7, 2.0, 0.35, size=12,
             colour=WHITE, bold=True, align=PP_ALIGN.CENTER)
    add_text(slide, "13 columns\n3 sections\n3 subjects\n3 unit tests", 9.55,
             3.35, 2.0, 1.5, size=15, colour=WHITE, align=PP_ALIGN.CENTER)
    add_text(slide, "01 / 10", 11.55, 7.08, 1.0, 0.22,
             size=8, colour="B8D9D4", align=PP_ALIGN.RIGHT)

    # Slide 2: dataset overview.
    slide = add_base_slide(
        prs, "Dataset Overview",
        "A quick look at the synthetic student dataset used in this analysis.", 2
    )
    cards = [
        ("30", "Student records", TEAL),
        ("13", "Columns", CORAL),
        ("3", "Sections", YELLOW),
        ("3", "Subjects", TEAL),
        ("3", "Unit tests", CORAL),
        ("0", "Missing values", YELLOW),
    ]
    card_positions = [
        (0.9, 1.85), (4.75, 1.85), (8.6, 1.85),
        (0.9, 3.55), (4.75, 3.55), (8.6, 3.55),
    ]
    for (number, label, colour), (x, y) in zip(cards, card_positions):
        add_rectangle(slide, x, y, 3.2, 1.35, WHITE, line_colour="DDE4DF")
        add_text(slide, number, x + 0.2, y + 0.13, 2.8, 0.62,
                 size=29, colour=colour, bold=True, align=PP_ALIGN.CENTER)
        add_text(slide, label, x + 0.2, y + 0.78, 2.8, 0.32,
                 size=11, colour=DARK_TEXT, align=PP_ALIGN.CENTER)
    add_text(slide, "Fields include student details, attendance, study hours, tuition,\n"
             "subject marks and three unit-test scores.", 1.0, 5.45, 10.8, 0.85,
             size=15, colour=DARK_TEXT)

    # Slide 3: average marks by subject.
    slide = add_base_slide(
        prs, "Average Marks by Subject",
        "Comparison of the class average in Maths, Physics and Computer Science.", 3
    )
    add_chart(slide, chart_paths["subjects"])
    best_subject = max(analysis["subject_averages"], key=analysis["subject_averages"].get)
    low_subject = min(analysis["subject_averages"], key=analysis["subject_averages"].get)
    difference = analysis["subject_averages"][best_subject] - analysis["subject_averages"][low_subject]
    add_insight_card(
        slide, "Reading the chart",
        f"{best_subject} has the highest average at {analysis['subject_averages'][best_subject]:.1f}.\n\n"
        f"{low_subject} has the lowest average at {analysis['subject_averages'][low_subject]:.1f}.\n\n"
        f"The gap between them is {difference:.1f} marks."
    )

    # Slide 4: section performance.
    slide = add_base_slide(
        prs, "Performance by Section",
        "Average percentage for students in Sections A, B and C.", 4
    )
    add_chart(slide, chart_paths["sections"])
    best_section = max(analysis["section_averages"], key=analysis["section_averages"].get)
    add_insight_card(
        slide, "Section comparison",
        f"Section {best_section} leads with an average of "
        f"{analysis['section_averages'][best_section]:.1f}%.\n\n"
        f"Its average attendance is {analysis['section_attendance'][best_section]:.1f}% and "
        f"students study {analysis['section_study_hours'][best_section]:.2f} hours per day on average."
    )

    # Slide 5: attendance and marks.
    slide = add_base_slide(
        prs, "Attendance vs Marks",
        "Does attending more classes relate to a higher student percentage?", 5
    )
    add_chart(slide, chart_paths["attendance"])
    add_insight_card(
        slide, "What the data suggests",
        f"The correlation is {analysis['attendance_correlation']:.2f}.\n\n"
        "This is a weak positive relationship: students with higher attendance tend to score "
        "somewhat higher, but attendance alone does not explain the differences in marks."
    )

    # Slide 6: study hours and marks.
    slide = add_base_slide(
        prs, "Study Hours vs Marks",
        "Relationship between daily study time and student percentage.", 6
    )
    add_chart(slide, chart_paths["study_hours"])
    add_insight_card(
        slide, "Strongest relationship",
        f"The correlation is {analysis['study_hours_correlation']:.2f}.\n\n"
        f"The fitted trend line rises by about {analysis['study_hours_slope']:.1f} percentage points "
        "for each additional study hour per day. This is an association in this small synthetic dataset, "
        "not proof of cause and effect."
    )

    # Slide 7: grade distribution.
    slide = add_base_slide(
        prs, "Grade Distribution",
        "Number of students in each grade based on their average subject percentage.", 7
    )
    add_chart(slide, chart_paths["grades"])
    grade_a = analysis["grade_counts"]["A"]
    grade_a_percent = grade_a / len(df) * 100
    add_insight_card(
        slide, "Grade breakdown",
        f"{grade_a} of {len(df)} students ({grade_a_percent:.0f}%) received Grade A.\n\n"
        f"Grade B: {analysis['grade_counts']['B']} students\n"
        f"Grade C: {analysis['grade_counts']['C']} students\n"
        f"Grade D: {analysis['grade_counts']['D']} students"
    )

    # Slide 8: tuition effect.
    slide = add_base_slide(
        prs, "Effect of Tuition",
        "Comparison of average percentages for students with and without tuition.", 8
    )
    add_chart(slide, chart_paths["tuition"])
    tuition_gap = abs(
        analysis["tuition_averages"]["Yes"] - analysis["tuition_averages"]["No"]
    )
    add_insight_card(
        slide, "A small difference",
        f"Tuition students average {analysis['tuition_averages']['Yes']:.1f}%.\n\n"
        f"Students without tuition average {analysis['tuition_averages']['No']:.1f}%.\n\n"
        f"The gap is only {tuition_gap:.1f} points, so this small dataset is not enough to make a strong conclusion."
    )

    # Slide 9: five key findings.
    slide = add_base_slide(
        prs, "Five Key Findings",
        "The main points that stand out from the analysis.", 9
    )
    findings = [
        f"Study hours have the strongest relationship with percentage (r = {analysis['study_hours_correlation']:.2f}).",
        f"Section {best_section} has the highest average percentage ({analysis['section_averages'][best_section]:.1f}%).",
        f"CS is the strongest subject, with an average of {analysis['subject_averages']['CS']:.1f} marks.",
        f"Class test averages increase from {analysis['test_averages']['Test1']:.1f} to {analysis['test_averages']['Test3']:.1f}.",
        f"The tuition average difference is small ({tuition_gap:.1f} percentage points).",
    ]
    add_bullet_list(slide, findings, 1.05, 1.8, 11.0, line_gap=0.9, text_size=15)

    # Slide 10: recommendations.
    slide = add_base_slide(
        prs, "Recommendations",
        "Practical actions suggested by the patterns in this dataset.", 10
    )
    recommendations = [
        ("Build daily study habits", "Encourage regular, planned study time."),
        ("Support Physics", "Review difficult topics and provide extra practice."),
        ("Track attendance early", "Follow up when attendance begins to fall."),
        ("Repeat with real records", "Use a larger real class dataset before making decisions."),
    ]
    recommendation_positions = [(0.95, 1.9), (6.85, 1.9), (0.95, 4.0), (6.85, 4.0)]
    recommendation_colours = [PALE_TEAL, "F5E1D9", "E8E9D9", "F3E8C9"]
    for (heading, body), (x, y), colour in zip(
        recommendations, recommendation_positions, recommendation_colours
    ):
        add_rectangle(slide, x, y, 5.45, 1.5, colour)
        add_text(slide, heading, x + 0.25, y + 0.2, 4.95, 0.45,
                 size=16, colour=DARK_TEAL, bold=True)
        add_text(slide, body, x + 0.25, y + 0.78, 4.95, 0.45,
                 size=12, colour=DARK_TEXT)

    prs.save(output_path)
    return output_path


# ---------- main program ----------

def main():
    """Run the full project and save the data, charts and PowerPoint."""
    output_dir = Path(__file__).resolve().parent / OUTPUT_FOLDER
    chart_dir = output_dir / "charts"

    try:
        output_dir.mkdir(parents=True, exist_ok=True)

        print("=" * 54)
        print("   STUDENT ACADEMIC PERFORMANCE ANALYSIS")
        print("=" * 54)
        print("Creating the student dataset...")

        df = create_dataset()
        analysis = calculate_analysis(df)

        csv_path, summary_path = save_data_files(df, analysis, output_dir)
        chart_paths = save_charts(df, analysis, chart_dir)

        ppt_path = create_presentation(
            df, analysis, chart_paths, output_dir / PPT_FILE
        )

        print("\nDataset created successfully.")
        print(f"Rows: {len(df)} | Columns: {len(df.columns)}")
        print(f"Average CS marks: {analysis['subject_averages']['CS']:.1f}")
        print(f"Study-hours correlation: {analysis['study_hours_correlation']:.2f}")
        print(f"Missing values: {analysis['missing_values']}")
        print("\nFiles saved:")
        print(f"CSV data:      {csv_path}")
        print(f"Summary:       {summary_path}")
        print(f"PowerPoint:    {ppt_path}")
        print(f"Charts folder: {chart_dir}")
        print("\nProject completed.")

    except PermissionError:
        print("Permission error: close any open output files and run the program again.")
    except OSError as error:
        print(f"File error: {error}")
    except Exception as error:
        print(f"Something went wrong: {error}")
        print("Check that pandas, numpy, matplotlib and python-pptx are installed.")


if __name__ == "__main__":
    main()
