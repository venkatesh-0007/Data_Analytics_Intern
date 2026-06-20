# NayePankh Foundation Impact Analytics — Consulting Portfolio Project

[![Tableau](https://img.shields.io/badge/Tableau-Suite-orange?style=flat&logo=tableau)](https://public.tableau.com)
[![SQL](https://img.shields.io/badge/SQL-Schema-blue?style=flat&logo=postgresql)](https://www.postgresql.org)
[![Python](https://img.shields.io/badge/Python-Validation-green?style=flat&logo=python)](https://www.python.org)
[![License: MIT](https://img.shields.io/badge/License-MIT-yellow.svg)](https://opensource.org/licenses/MIT)

An end-to-end data analytics and business intelligence solution designed for the **NayePankh Foundation**, a non-governmental organization (NGO) focused on educational development, literacy, career guidance, and women empowerment. This project transforms raw operational data (beneficiaries, donations, volunteers) into an executive-level dashboard suite, a data quality pipeline, and strategic business recommendations.

---

## 🏢 Project Context & Business Case

NayePankh Foundation operates across multiple Indian states, delivering impact in education, digital literacy, financial literacy, and career coaching. However, to scale operations, secure corporate CSR (Corporate Social Responsibility) funding, and optimize local volunteer resources, the foundation needed to transition from fragmented flat-file spreadsheets to a centralized, data-driven framework.

This project addresses this need by creating:
1. **Data Quality Framework**: Inspecting source data and building relational schemas to enforce validation rule bounds.
2. **Interactive Tableau Dashboards**: Multi-page worksheet layouts tracking KPIs, learning outcomes, and donor demographics.
3. **Strategic Business Roadmap**: Deriving 16 executive insights and actionable operations/funding strategies.

---

## 🛠️ Project Architecture & Data Flow

Below is the conceptual architecture showing how raw operational tables are processed, validated, modeled, and visualized:

```mermaid
graph TD
    %% Datasets
    subgraph Data_Layer["1. Source Data Layer"]
        B_CSV["beneficiaries.csv (1,200 rows)"]
        D_CSV["donations.csv (300 rows)"]
        V_CSV["volunteers.csv (150 rows)"]
    end

    %% Processing
    subgraph Analytics_Pipeline["2. Processing & Validation Pipeline"]
        PY_VAL["scripts/validate_data.py"]
        DQ_REP["reports/data_quality_assessment.md"]
        SQL_SCH["Proposed Relational Schema & Constraints"]
    end

    %% BI Layouts
    subgraph BI_Presentation["3. Tableau Dashboards & Story Design"]
        TAB_SPEC["tableau_spec.md"]
        DB_1["Executive Overview Dashboard"]
        DB_2["Program Impact Dashboard"]
        DB_3["Donations & Volunteers Dashboard"]
        TAB_ST["5-Point Impact Storyboard"]
    end

    %% Outputs
    subgraph Executive_Deliverables["4. Executive Consulting Deliverables"]
        DOC_EX["Executive_Summary.docx"]
        DOC_FR["Final_Report.docx"]
        PPT_PR["Project_Presentation.pptx"]
        XLS_DD["Data_Dictionary.xlsx"]
    end

    %% Data flow mapping
    B_CSV --> PY_VAL
    D_CSV --> PY_VAL
    V_CSV --> PY_VAL
    
    PY_VAL --> DQ_REP
    PY_VAL --> SQL_SCH
    
    B_CSV --> TAB_SPEC
    D_CSV --> TAB_SPEC
    V_CSV --> TAB_SPEC
    
    TAB_SPEC --> DB_1
    TAB_SPEC --> DB_2
    TAB_SPEC --> DB_3
    TAB_SPEC --> TAB_ST
    
    DB_1 --> Executive_Deliverables
    DB_2 --> Executive_Deliverables
    DB_3 --> Executive_Deliverables
    TAB_ST --> Executive_Deliverables
```

---

## 📁 Repository Structure

```directory
├── data/
│   ├── beneficiaries.csv         # Cohort demographics & assessment scores (1,200 records)
│   ├── donations.csv             # Financial ledger showing monthly details (300 records)
│   └── volunteers.csv            # Operational support tracking (150 records)
├── dashboard_design/
│   └── tableau_spec.md           # Worksheet-by-worksheet configuration & calculated fields
├── reports/
│   ├── data_quality_assessment.md # Data validation issues, schemas, and recommendations
│   └── executive_insights.md     # Detailed write-up of the 16 insights & recommendations
├── scripts/
│   ├── validate_data.py          # Python script generating the quality report
│   ├── build_deliverables.py     # Python script compiling docx, pptx, xlsx templates
│   └── test_deliverables.py      # Quality assurance script verifying generated binary files
├── Data_Dictionary.xlsx          # 3-tab workbook defining table schemas & constraints
├── Executive_Summary.docx        # High-impact one-page summary for leadership
├── Final_Report.docx             # 6-page comprehensive consulting report
├── Project_Presentation.pptx     # 8-slide executive presentation
├── NayePankh_Dashboard_Mockup.png # Original layout mockup for visual reference
├── portfolio_optimization.md     # Guide for resume bullets, LinkedIn posts, & case studies
└── README.md                     # Portfolio landing page (this file)
```

---

## 📈 Key Metrics & Findings

### 🏆 Foundation Reach & Learning Gains
* **1,200** total beneficiaries supported across **6 Indian states**.
* **67.4%** overall program completion rate (809 completed, requiring $\ge 70\%$ attendance).
* **+18.79 points** average pre-to-post test score improvement (pre: **53.98** $\rightarrow$ post: **72.77**), representing a **34.8% net learning increase**.
* **Financial Literacy** achieved the highest learning gains (**+19.28 points**) despite starting from the lowest entry baseline (**46.38**).

### 💰 Funding & Volunteering
* **₹10.02 Million** raised in total donations.
* **68.7%** (₹6.88M) of funding provided by **59 key corporate sponsors**, showing high donor concentration.
* **18,795 hours** contributed by **150 volunteers** (averaging 125.3 hours and 10.05 events each).
* **Key-Person Risk**: The top 10% of volunteers contribute **18.5%** of total volunteer hours.

---

## 📋 Tableau Dashboard Solutions

The dashboard design specification ([tableau_spec.md](file:///Users/venkatesh/Desktop/intern/dashboard_design/tableau_spec.md)) details the steps to build three interactive dashboards:

1. **Dashboard 1: Executive Overview**
   * *Features*: Core KPI cards, monthly enrollment trend line, geographic reach map, gender donut chart, and state/program filters.
2. **Dashboard 2: Program Impact Analysis**
   * *Features*: Enrollment bars, Pre vs. Post score side-by-side Gantt charts, program completion rate lollipop charts, and a scatter plot of attendance vs. skill improvement with a linear trend line.
3. **Dashboard 3: Donations & Volunteer Analytics**
   * *Features*: Sparkline monthly funding trend, donor contribution treemap, volunteer leaderboard (Top 10), and events vs. hours scatter plot.
4. **Tableau Story (5-Point storyboard)**
   * *Flow*: Foundation Overview $\rightarrow$ Beneficiary Insights $\rightarrow$ Program Performance $\rightarrow$ Funding & Volunteers $\rightarrow$ Strategic Recommendations.

---

## 🎯 Business Impact & Strategic Recommendations

Based on our analysis, the foundation's executive team is executing the following roadmap:

* **Operational Retention Alert System**: Deploying an early-warning student dashboard that flags beneficiaries whose attendance drops below 75% in the first month. Assigning coordinators to address attendance barriers helps prevent students from failing the 70% completion threshold.
* **Odisha Capacity Expansion**: Odisha represents only 9.2% of total reach but shows the highest attendance rate (77.82%) and second-highest completion rate (69.09%). Doubling capacity in this highly responsive region optimizes resource allocation.
* **Individual Donation Subscription Drive**: Launching a "Monthly Giving Circle" to target recurring individual giving. This stabilizes the foundation's cash flow during seasonal dips in March (₹401k) and December (₹516k).
* **Mid-Tier Corporate Sponsor Program**: Creating a sponsorship package in the ₹25k - ₹50k range to bridge the gap between small individual donations (<₹25k) and large corporate sponsors (>₹26k).

---

## 🚀 Technical Installation & Replication Guide

To replicate this analytics project and regenerate the Word, PowerPoint, and Excel deliverables on your local machine:

### Prerequisite: Install dependencies
Ensure you have `python3` and `pip` installed, then run:
```bash
pip3 install openpyxl python-docx python-pptx
```

### Step 1: Run Data Validation Checks
```bash
python3 scripts/validate_data.py
```
*Outputs*: Runs quality checks on files in `data/` and generates the Markdown report at `reports/data_quality_assessment.md`.

### Step 2: Regenerate Consulting Documents
```bash
python3 scripts/build_deliverables.py
```
*Outputs*: Overwrites the template files (`Data_Dictionary.xlsx`, `Executive_Summary.docx`, `Final_Report.docx`, `Project_Presentation.pptx`) with formatted tables, structured text, and slide layouts.

### Step 3: Run Integrity Verifications
```bash
python3 scripts/test_deliverables.py
```
*Outputs*: Checks the generated binary formats and ensures that they contain correct worksheets, paragraph structures, and slide counts.
