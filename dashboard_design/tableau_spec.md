# NayePankh Foundation Impact Analytics — Tableau Dashboard & Story Design Specifications

This document outlines the calculated fields, worksheet configurations, layout structures, and story points required to construct the professional Tableau dashboard solution.

---

## 1. Analytics Layer: Calculated Fields and KPI Formulas

Create the following calculated fields in the Tableau workbook:

### 1.1 Beneficiary Metrics
- **`Total Beneficiaries`**
  - *Formula*: `COUNTD([Beneficiary Id])`
  - *Format*: Number (Standard)
- **`Skill Improvement`**
  - *Formula*: `[Post Score] - [Pre Score]`
  - *Format*: Number (Standard)
- **`Average Skill Improvement`**
  - *Formula*: `AVG([Post Score] - [Pre Score])`
  - *Format*: Number (Standard), prefixed with `+`
- **`Completion Rate`**
  - *Formula*: `SUM(IF [Completion Status] = 'Completed' THEN 1 ELSE 0 END) / COUNTD([Beneficiary Id])`
  - *Format*: Percentage (1 decimal place)
- **`Average Attendance`**
  - *Formula*: `AVG([Attendance Percent]) / 100`
  - *Format*: Percentage (1 decimal place)

### 1.2 Donation Metrics
- **`Total Donations`**
  - *Formula*: `SUM([Amount])`
  - *Format*: Currency (INR `₹`, millions `M` or abbreviated `₹#,##,##,##0`)
- **`Average Donation`**
  - *Formula*: `AVG([Amount])`
  - *Format*: Currency (INR `₹`, standard)
- **`Corporate Contribution Share`**
  - *Formula*: `SUM(IF [Donor Type] = 'Corporate' THEN [Amount] ELSE 0 END) / SUM([Amount])`
  - *Format*: Percentage (1 decimal place)
- **`Individual Contribution Share`**
  - *Formula*: `SUM(IF [Donor Type] = 'Individual' THEN [Amount] ELSE 0 END) / SUM([Amount])`
  - *Format*: Percentage (1 decimal place)

### 1.3 Volunteer Metrics
- **`Total Volunteer Hours`**
  - *Formula*: `SUM([Hours Contributed])`
  - *Format*: Number (Standard)
- **`Average Hours per Volunteer`**
  - *Formula*: `SUM([Hours Contributed]) / COUNTD([Volunteer Id])`
  - *Format*: Number (1 decimal place)
- **`Average Events per Volunteer`**
  - *Formula*: `SUM([Events Attended]) / COUNTD([Volunteer Id])`
  - *Format*: Number (1 decimal place)
- **`Hours per Event Ratio`**
  - *Formula*: `SUM([Hours Contributed]) / SUM([Events Attended])`
  - *Format*: Number (1 decimal place)

---

## 2. Dashboard 1 — Executive Overview

*Theme*: Clean corporate styling. Deep Navy (`#1B365D`) for headers and primary marks, Slate Gray (`#5C768D`) for secondary highlights, and Soft Gray canvas.

### 2.1 Worksheet 1: KPI Summary Cards (Floating top bar)
- **Calculated Fields**: `Total Beneficiaries`, `Completion Rate`, `Average Attendance`, `Total Donations`, `Total Volunteer Hours`
- **Columns**: None
- **Rows**: None
- **Marks**: Text / Label (Displaying titles and large numbers)
  - Text Template: 
    ```text
    ₹10.02M            1,200             67.4%              76.9%             18.7K
    Total Funding   Beneficiaries    Completion Rate    Avg Attendance    Volunteer Hours
    ```

### 2.2 Worksheet 2: Monthly Enrollment Trends
- **Columns**: `YEAR(Enrollment Date)` (discrete), `MONTH(Enrollment Date)` (continuous)
- **Rows**: `Total Beneficiaries` (line chart / area chart)
- **Marks**: Line (Color: `#1B365D`), Area (Opacity: 20%, Color: `#1B365D`)
- **Tooltip**: `Month of Enrollment`, `Total Beneficiaries`

### 2.3 Worksheet 3: State-wise Reach Map
- **Marks**: Map (Filled Map)
- **Detail**: `State` (Geographic role)
- **Color**: `Total Beneficiaries` (Sequential color palette: "Blue", light to dark navy)
- **Tooltip**: `State`, `Total Beneficiaries`, `Completion Rate`

### 2.4 Worksheet 4: Gender Distribution
- **Columns**: None
- **Rows**: None
- **Marks**: Pie / Donut Chart
  - Angle: `Total Beneficiaries`
  - Color: `Gender` (Female: `#1B365D`, Male: `#E28743` - warm terracotta)
  - Label: `Gender`, `% of Total Beneficiaries`

### 2.5 Dashboard Interactive Filters
- Place in a collapsible right panel:
  - **`State`** (Multi-value dropdown)
  - **`Program`** (Multi-value dropdown)
  - **`Gender`** (Radio button)
  - **`Enrollment Date`** (Date slider range)

---

## 3. Dashboard 2 — Program Impact Analysis

### 3.1 Worksheet 1: Enrollment by Program
- **Columns**: `Total Beneficiaries`
- **Rows**: `Program` (sorted descending by `Total Beneficiaries`)
- **Marks**: Bar (Color: `#1B365D`)
- **Label**: `Total Beneficiaries` (Inside end)

### 3.2 Worksheet 2: Assessment Skill Improvement (Pre vs. Post Score)
- **Columns**: `Measure Values`
- **Rows**: `Program`
- **Marks**: Gantt Bar / Side-by-Side Bar Chart
  - Measure Values: `AVG(Pre Score)` and `AVG(Post Score)`
  - Color: `Measure Names` (`Pre Score`: `#5C768D` gray, `Post Score`: `#1B365D` navy)
  - Label: `Measure Values` (with calculated difference in tooltips)

### 3.3 Worksheet 3: Completion Rate by Program
- **Columns**: `Program`
- **Rows**: `Completion Rate`
- **Marks**: Bar / Lollipop Chart
  - Lollipop Bar: Color: `#D9E1E8` light gray, Width: thin.
  - Lollipop Head: Color: `Completion Rate` (Sequential blue palette). Size: large circle.
  - Label: `Completion Rate` (aligned center in the circle)

### 3.4 Worksheet 4: Attendance vs. Learning Gain Correlation
- **Columns**: `Attendance Percent` (continuous dimension)
- **Rows**: `Skill Improvement` (continuous dimension)
- **Detail**: `Beneficiary Id` (each beneficiary is plotted as a mark)
- **Marks**: Shape (Circle, Color: `#1B365D`, Size: small, Opacity: 40%)
- **Analytics Pane**: Add a **Trend Line** (Linear, showing $R^2$ and p-value to prove significance).

### 3.5 Interactive Filters
- **`Program`** (Single-value list)
- **`State`** (Multi-value dropdown)
- **`Gender`** (Multi-value list)

---

## 4. Dashboard 3 — Donations & Volunteer Analytics

### 4.1 Worksheet 1: Monthly Donation Trends (Seasonality)
- **Columns**: `Month(Date)` (continuous)
- **Rows**: `Total Donations` (line chart)
- **Marks**: Line (Color: `#1B365D`, with markers on data points)
- **Tooltip**: `Month of Date`, `Total Donations`, `Donation Count`

### 4.2 Worksheet 2: Donor Type Analysis & Contribution Breakdown
- **Columns**: None
- **Rows**: None
- **Marks**: Treemap or Donut Chart
  - Color: `Donor Type` (Corporate: `#1B365D`, Individual: `#7EA8BE`)
  - Size / Angle: `Total Donations`
  - Label: `Donor Type`, `Total Donations`, `Contribution Share`

### 4.3 Worksheet 3: Volunteer Leaderboard
- **Columns**: `Total Volunteer Hours`
- **Rows**: `Volunteer Id` (sorted descending, filtered using top N set for Top 10)
- **Marks**: Bar (Color: `#1B365D`)
- **Label**: `Total Volunteer Hours`

### 4.4 Worksheet 4: Volunteer Engagement Profile
- **Columns**: `Events Attended` (continuous dimension)
- **Rows**: `Hours Contributed` (continuous dimension)
- **Detail**: `Volunteer Id`
- **Marks**: Shape (Circle, color coded by `Hours per Event Ratio`)
- **Color Legend**: Sequential orange/blue palette showing hours-per-event intensity.

---

## 5. Tableau Story Outline and Narratives

Create a Tableau Story titled **NayePankh Foundation Impact Storyboard** with these 5 story points:

### Story Point 1: Foundation Overview (Executive Summary)
- **Visual**: Dashboard 1 (Executive Overview) with no filters.
- **Narrative Caption**: "Scale of Reach and Financial Sustainability in 2024-2025"
- **Description Block**:
  > During the 2024-2025 operating cycle, NayePankh Foundation supported 1,200 beneficiaries across 6 states and raised ₹10.02M in funding. While our reach is broad, our financial structure relies heavily on corporate sponsors (68.65% of funding), highlighting the need to expand our individual donor base to ensure long-term sustainability.

### Story Point 2: Beneficiary Distribution and Gender Insights
- **Visual**: Dashboard 1 filtered to show State-wise Beneficiaries and Gender Distribution.
- **Narrative Caption**: "Strong Female Engagement Highlights Positive Regional Dynamics"
- **Description Block**:
  > Female beneficiaries represent 50.75% of enrollment and show a higher completion rate (69.95%) compared to males (64.81%). Operationally, 47.58% of our cohort is concentrated in Andhra Pradesh and Telangana, while Odisha is underrepresented with only 9.17% of total beneficiaries.

### Story Point 3: Program Performance and Efficacy
- **Visual**: Dashboard 2 (Program Impact Analysis) focusing on pre vs. post scores and completion rates.
- **Narrative Caption**: "Financial Literacy and Digital Skills Lead Skill Gains"
- **Description Block**:
  > Financial Literacy drove the largest learning gains (+19.28 points) and successfully supported students from the lowest pre-score baseline (46.38). Digital Literacy achieved the highest completion rate (72.08%), proving to be our most engaging and successful program structure.

### Story Point 4: Funding Cycles and Volunteer Support
- **Visual**: Dashboard 3 (Donations & Volunteer Analytics) showing seasonal funding and volunteer hours.
- **Narrative Caption**: "Navigating Seasonal Volatility with Volunteer Power"
- **Description Block**:
  > Fundraising is highly cyclical, peaking in November (₹1.26M) and dropping in March (₹401k). On the ground, volunteer support is strong, contributing 18,795 hours. However, a key-person risk exists, with the top 10% of volunteers contributing 18.45% of all hours.

### Story Point 5: Strategic Roadmap and Recommendations
- **Visual**: Dashboard 2 filtered to attendance-improvement scatter plot, combined with a text recommendations panel.
- **Narrative Caption**: "Strategic Roadmap for Operational Optimization"
- **Description Block**:
  > To maximize impact, the foundation must: (1) Implement an early-warning retention system for students with $<75\%$ attendance; (2) Launch a mid-tier donor campaign (₹25k-₹50k) to bridge the funding gap; and (3) Expand program capacity in Odisha to capture strong local engagement.
