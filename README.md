# Student Performance Analysis Dashboard

A professional end-to-end analytics project developed using **Python** and **Excel** to evaluate student academic performance. The project combines data cleaning, performance analytics, predictive modelling, and dashboard reporting in one complete solution. It is designed to reflect practical business intelligence and real-world data analyst workflows.

---

## Project Overview

This solution analyses the records of **5,000 students** from Classes 6 to 12. It processes raw academic data, identifies trends, predicts high-performing students, and presents results through an interactive Excel dashboard with downloadable reports.

The objective is to demonstrate expertise in:

* Data cleaning and transformation
* Exploratory data analysis
* KPI reporting
* Predictive analytics
* Dashboard development
* Automated reporting

---

## Key Features

| Module               | Description                                               |
| -------------------- | --------------------------------------------------------- |
| Data Cleaning        | Removes duplicates, corrects errors, standardises records |
| Performance Analysis | Subject-wise, class-wise, and demographic insights        |
| Predictive Model     | Identifies likely toppers using ML models                 |
| Excel Dashboard      | Interactive dark/light theme dashboards                   |
| Reports              | Printable reports for management and teachers             |
| KPI Monitoring       | Pass rate, averages, attendance, rankings                 |

---

## Project Structure

Student-Performance-Analysis/

├── data/
│   ├── raw_data.csv
│   ├── cleaned_data.csv
│   └── predictions.csv

├── scripts/
│   ├── clean_data.py
│   ├── analysis.py
│   ├── prediction.py
│   ├── build_dashboard.py
│   └── generate_reports.py

├── dashboard/
│   └── Student_Performance_Dashboard.xlsx

├── reports/
│   └── Student_Performance_Reports.xlsx

├── run_pipeline.py
├── requirements.txt
└── README.md

---

## Technology Stack

* **Python** – Core development language
* **Pandas** – Data processing and analysis
* **NumPy** – Numerical computation
* **Matplotlib** – Data visualisation
* **Scikit-learn** – Machine learning models
* **OpenPyXL** – Excel automation and dashboards

---

## How to Run the Project

### 1. Clone Repository

git clone https://github.com/yourusername/Student-Performance-Analysis.git

cd Student-Performance-Analysis

### 2. Install Dependencies

pip install -r requirements.txt

### 3. Add Dataset

Place your dataset file in:

data/raw_data.csv

### 4. Run Full Pipeline

python run_pipeline.py

---

## Outputs Generated

* Cleaned student dataset
* Performance summary reports
* Prediction file with topper probabilities
* Excel dashboard workbook
* Printable teacher/admin reports
* Charts and insights

---

## Sample Insights

* Overall pass percentage across all classes
* Subject with lowest average score
* Attendance vs marks relationship
* Top-performing classes and sections
* Students requiring academic support
* Gender-wise performance comparison
* Predicted topper shortlist

---

## Predictive Modelling

Models used:

* Logistic Regression
* Random Forest
* Ensemble Scoring Method

**Target Variable:** Top-performing students based on academic percentage.

**Output:** Probability score for each student.

---

## Dashboard Sheets

| Sheet Name      | Purpose                   |
| --------------- | ------------------------- |
| Raw_Data        | Original uploaded dataset |
| Cleaned_Data    | Processed records         |
| Summary         | KPI overview              |
| Dashboard_Dark  | Executive dark theme      |
| Dashboard_Light | Print-friendly version    |
| Reports         | Institutional reports     |
| Prediction      | ML output                 |

---

## Business Value

This project demonstrates the ability to convert raw institutional data into actionable insights.

It can help schools with:

* Academic monitoring
* Student performance improvement
* Teacher review planning
* Attendance management
* Merit identification
* Data-driven decision making

---

## Resume Value

Strong portfolio project for roles such as:

* Data Analyst
* MIS Executive
* Business Analyst
* Reporting Analyst
* Junior Data Scientist

---

## Future Enhancements

* Power BI version
* Web dashboard
* Student login portal
* Multi-term comparison
* AI-based remarks analysis
* Real-time attendance integration

---

## Author

Developed as a professional portfolio project focused on analytics, automation, and dashboard reporting.
