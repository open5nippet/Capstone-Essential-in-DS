# Student Academic Performance Analysis

An individual capstone project for **Essentials of Data Science**, exploring student marks, attendance, study habits, and tuition status with Python, Pandas, NumPy, and Matplotlib.

## Student

- **Name:** Ayush Kumar
- **Roll number:** 2501420003
- **Programme:** B.Tech CSE (Data Science)
- **Institution:** K.R. Mangalam University
- **Submitted to:** Anket Vijay

## Project overview

The project demonstrates a simple data-science workflow: create and inspect a dataset, check data quality, summarize and compare student performance, and communicate patterns through charts.

The dataset contains **30 records** and **13 original columns**, including student section, attendance, daily study hours, tuition status, subject marks, and unit-test scores. Three derived columns—`Total`, `Percentage`, and `Grade`—are added during analysis. Data is generated with NumPy using seed `42`, so it is repeatable.

> **Important:** The student records are synthetic and generated for academic practice. They are not real survey or institutional data. Correlations in this small dataset show association, not causation.

## Project files

- `Practical_File_Student_Performance.pdf` — practical report covering the presentation, 10 Pandas operations, and five charts.
- `Student_Academic_Performance_Analysis_Ayush_Kumar.pptx` — 14-slide project presentation.
- `student_academic_performance_slides_UPDATED.py` — script that regenerates the presentation, dataset, summary, and charts.

## Analysis highlights

- **Subject averages:** Computer Science 76.3, Maths 71.6, Physics 69.0.
- **Section averages:** Section B 80.3%, Section C 69.9%, Section A 68.8%.
- **Study hours and percentage:** strong positive correlation (`r = 0.87`) in this generated sample.
- **Attendance and percentage:** weaker positive correlation (`r = 0.31`).
- **Grades:** 19 students received A, 7 received B, and 4 received C.
- **Unit tests:** class average increased from 64.9 in Test 1 to 75.4 in Test 3.
- **Tuition:** the average percentage difference was 2.3 points (73.7% with tuition and 71.4% without).

These are descriptive results from this synthetic dataset and should not be generalized to real students.

## Run the generator

Use Python 3 and install the required packages:

```bash
python -m pip install numpy pandas matplotlib python-pptx pillow
```

Run the script from the project directory:

```bash
python student_academic_performance_slides_UPDATED.py
```

Generated files are written to `student_performance_output/` beside the script:

- `Student_Academic_Performance_Analysis_Ayush_Kumar.pptx`
- `student_performance_data.csv`
- `student_performance_summary.json`
- `charts/` — five charts: unit-test averages, subject averages, grade distribution, percentage histogram, and study-hours scatter plot

Running the script again recreates these outputs using the same random seed.

## Tools and methods

- **NumPy:** reproducible synthetic data generation
- **Pandas:** DataFrame creation, inspection, filtering, grouping, derived columns, and summary statistics
- **Matplotlib:** five visualizations
- **Python-PPTX:** presentation generation
