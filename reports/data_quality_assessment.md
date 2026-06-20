# NayePankh Foundation Impact Analytics — Data Quality & Integrity Assessment

This report details the data quality checks, structural integrity assessments, and logical consistency audits performed on the NayePankh Foundation project datasets. The objectives are to evaluate the health of the source data, highlight anomalous patterns, and outline steps to improve data pipeline robustness.

## 1. Executive Summary of Data Health

| Metric | Rating / Count | Remarks |
|---|---|---|
| **Overall Dataset Grade** | **B+** | High schemas compliance; no missing values. Points deducted for logical inconsistencies and synthetic data artifacts. |
| **Missing/Null Values** | 0 (0.00%) | Exceptional completeness. No empty string or NULL values found across all tables. |
| **Record Integrity** | 1,650 Total | Beneficiaries (1,200), Donations (300), Volunteers (150). |
| **Unique Constraints** | Pass | Primary keys (`beneficiary_id`, `donation_id`, `volunteer_id`) are unique with 0 duplicates. |
| **Logical Inconsistencies** | 103 Issues | Male beneficiaries registered under 'Women Empowerment' program. |
| **Synthetic Data Artifacts** | Detected | (1) Donations dates bucketed to 1st of month. (2) Strict attendance cutoff for program completion. |

## 2. Dataset Completeness and Volume Audit

An audit of volume shows that the tables contain expected shapes and schemas. No fields contain missing or null values.

### Table Volume Summary
| Dataset | Total Rows | Columns | Primary Key | Duplicate Key Count |
|---|---|---|---|---|
| `beneficiaries.csv` | 1200 | 10 | `beneficiary_id` | 0 |
| `donations.csv` | 300 | 4 | `donation_id` | 0 |
| `volunteers.csv` | 150 | 3 | `volunteer_id` | 0 |

### Missing Values Analysis
- **`beneficiaries.csv`**: All columns show 0.0% nulls. All numeric categories are complete.
- **`donations.csv`**: All columns show 0.0% nulls. Date and amount fields are fully filled.
- **`volunteers.csv`**: All columns show 0.0% nulls. Hours and events are fully populated.

## 3. Logical Inconsistency Deep-Dive

### 3.1 Gender vs. Program Alignment
A logical audit of program registrations revealed that **103 male beneficiaries** are enrolled in the **Women Empowerment** program.
- **Impact**: Dilutes the target metric analysis for women empowerment initiatives and represents a registration anomaly.
- **Sample Affected IDs**: BEN00006, BEN00007, BEN00012, BEN00014, BEN00022
- **Solution**: Update enrollment validation to prevent male registrations in gender-specific programs, or rename the program to reflect a broader scope if it is meant to be gender-neutral.

### 3.2 Program Completion vs. Attendance Threshold
Analysis shows a strict, deterministic rule governing whether a beneficiary is marked as 'Completed' or 'Incomplete':
- **Completed Attendance Range**: 70.0% to 99.0% (Average: 84.06%)
- **Incomplete Attendance Range**: 55.0% to 69.0% (Average: 62.14%)
- **Violations**: 0 records violate the 70% threshold rule.

> [!NOTE]
> This confirms that `completion_status` is not an independent measure of program success or assessment pass/fail, but is a direct function of the attendance percentage (cutoff at 70.0%).

### 3.3 Learning Improvement Distribution
The `post_score` was compared to `pre_score` for all 1,200 beneficiaries. 
- **Regressed Performance**: **0** beneficiaries scored lower post-training than pre-training.
- **Insight**: All beneficiaries showed positive learning gains (minimum improvement: +1 point, maximum improvement: +33 points, average improvement: +18.79 points). This suggests highly effective training interventions but may also reflect an optimistic bias in the synthetic data engine.

## 4. Operational Outliers and Data Patterns

### 4.1 Donation Segments and Date Bucketing
- **Donor Segmentation**: Individual and Corporate donations are segmented with an unnatural gap. Individual donations range from ₹1,236 to ₹24,991, whereas Corporate donations range from ₹26,986 to ₹199,232. There are 0 donations in the ₹25,000 to ₹26,900 range, showing a sharp boundary. 
- **Date Bucketing**: All 300 donations are recorded on the 1st day of the month in 2025. This indicates that exact transactional dates were lost or aggregated into monthly buckets during the extraction, transformation, or loading (ETL) pipeline. This limits our ability to analyze weekly spikes, day-of-week donations, or event-day donations.

### 4.2 Volunteer Hours-to-Events Ratios
The volunteer dataset contains **28 records** where the ratio of hours contributed to events attended is greater than 30 hours per event. 
- **Extreme Outliers**:
  1. **Volunteer VOL0059**: Contributed 207.0 hours across 1.0 event(s) (207.00 hours/event).
  2. **Volunteer VOL0067**: Contributed 133.0 hours across 1.0 event(s) (133.00 hours/event).
  3. **Volunteer VOL0133**: Contributed 241.0 hours across 2.0 event(s) (120.50 hours/event).
  4. **Volunteer VOL0134**: Contributed 114.0 hours across 1.0 event(s) (114.00 hours/event).
  5. **Volunteer VOL0048**: Contributed 221.0 hours across 2.0 event(s) (110.50 hours/event).
- **Operational Reality**: These ratios suggest that volunteers are logging hours spent on remote tasks (e.g., preparation, course development, grading, administrative support) that occur outside the calendar events. The event count should be replaced with a relational table mapping volunteers to specific projects or event details.

## 5. Technical Recommendations for Data Pipeline Enhancements

To transition the NGO data framework into an enterprise-ready system, we recommend implementing the following database architecture schema and constraints:

### 5.1 Proposed SQL Schema Definition
Implementing these SQL table structures ensures data consistency, enforces foreign keys, and prevents manual data entry errors:

```sql
-- Enforce lookup table for programs to ensure name consistency
CREATE TABLE programs (
    program_name VARCHAR(50) PRIMARY KEY,
    gender_restriction VARCHAR(10) CHECK (gender_restriction IN ('Female', 'Male', 'All')) DEFAULT 'All'
);

INSERT INTO programs (program_name, gender_restriction) VALUES 
('Women Empowerment', 'Female'),
('Financial Literacy', 'All'),
('Soft Skills Training', 'All'),
('Career Guidance', 'All'),
('Digital Literacy', 'All');

-- Enforce constraints on Beneficiaries
CREATE TABLE beneficiaries (
    beneficiary_id VARCHAR(10) PRIMARY KEY CHECK (beneficiary_id LIKE 'BEN%'),
    age INT CHECK (age BETWEEN 15 AND 25),
    gender VARCHAR(10) CHECK (gender IN ('Female', 'Male')),
    state VARCHAR(50) NOT NULL,
    program VARCHAR(50) REFERENCES programs(program_name),
    enrollment_date DATE NOT NULL DEFAULT CURRENT_DATE,
    attendance_percent NUMERIC(5,2) CHECK (attendance_percent BETWEEN 0.00 AND 100.00),
    pre_score INT CHECK (pre_score BETWEEN 0 AND 100),
    post_score INT CHECK (post_score BETWEEN 0 AND 100),
    completion_status VARCHAR(15) GENERATED ALWAYS AS (
        CASE WHEN attendance_percent >= 70.00 THEN 'Completed' ELSE 'Incomplete' END
    ) STORED,
    CONSTRAINT check_post_score CHECK (post_score >= pre_score)
);

-- Trigger to validate gender-restricted programs
CREATE OR REPLACE FUNCTION validate_beneficiary_enrollment()
RETURNS TRIGGER AS $$
DECLARE
    restriction VARCHAR(10);
BEGIN
    SELECT gender_restriction INTO restriction FROM programs WHERE program_name = NEW.program;
    IF restriction != 'All' AND NEW.gender != restriction THEN
        RAISE EXCEPTION 'Enrollment Violates Program Policy: % only accepts % beneficiaries. Found gender: %.', 
            NEW.program, restriction, NEW.gender;
    END IF;
    RETURN NEW;
END;
$$ LANGUAGE plpgsql;

CREATE TRIGGER check_program_gender
BEFORE INSERT OR UPDATE ON beneficiaries
FOR EACH ROW EXECUTE FUNCTION validate_beneficiary_enrollment();
```

### 5.2 Key Pipeline Safeguards
1. **Transition to Transactional Tables**: Replace the flat `donations.csv` with a transaction table storing exact timestamps of donations. Relink it to a separate `donors` table to track repeat giving.
2. **Volunteer Event Log Table**: Replace the aggregated `volunteers.csv` with an `event_hours_log` bridge table. This will prevent high hours-per-event anomalies by forcing hours to be logged against specific dates and event descriptions.
3. **Automated ETL Alerts**: Set up automated tests in Python (using `pytest` or `Great Expectations`) to run after each database dump to notify administrators of any schema deviations, outlier values, or constraint violations.
