# HR Analytics Dashboard

## Project Overview

This project is an HR Analytics Dashboard developed in **Microsoft Excel**. The objective was to clean a messy employee dataset, transform it into meaningful information, perform exploratory data analysis, and build an interactive dashboard that provides insights into workforce performance, employee retention, salaries, and bonus allocation.

The dashboard enables HR managers and business leaders to monitor key workforce metrics and make informed, data-driven decisions.

---

# Objectives

The objectives of this project were to:

- Clean and standardize raw HR data.
- Create calculated fields using Excel formulas.
- Analyse employee data using Pivot Tables.
- Develop an interactive HR dashboard.
- Generate business insights and recommendations.

---

# Features Used

- Excel Tables
- Text to Columns
- Remove Duplicates
- XLOOKUP
- DATEDIF
- IFS Function
- Concatenate
- Pivot Tables
- Pivot Charts
- Slicers

---

# Dataset Description

The dataset contains employee records, including:

- Employee ID
- Employee Name
- Department
- Hire Date
- Salary
- Employment Status
- Performance Score
- Department Codes
- Bonus Percentage
- Eligible Bonus Amount
- Attrition

---

# Data Cleaning Process

The dataset contained duplicate records, inconsistent date formats, missing values, and coded department names.

The following cleaning steps were performed:

### 1. Removed Duplicate Records
- Used Excel's **Remove Duplicates** feature to eliminate duplicate employee records.

### 2. Standardized Date Format
The Hire Date column contained multiple date formats, including:

- 24/12/2017 00:00:00
- 02-Mar-20
- 06/29/2022

To standardize the dates:

- Changed the Windows regional settings.
- Used **Text to Columns** to convert text values into valid Excel dates.
- Applied the **Short Date** format.

### 3. Handled Missing Values
- Reviewed the dataset for missing values.
- Filled down the categorical columns with missing values using **Ctrl + G**
- Fill down the Numerical column with missing values using the average method, then replace the blank cell with the average of each numerical column with blank cells.

### 4. Standardized Department Information
- Used lookup tables to replace department codes with their corresponding department names.

---

# Data Transformation

The following columns were created.

| Column | Formula |
|---------|----------------|
| Full Name | CONCATENATE([@[First Name]]," ",[@[Last Name]])|
| Department Name | XLOOKUP(E2,Lookup_Departments!$A$1:$A$7,Lookup_Departments!$B$1:$B$7,"N/A",0) |
| Years of Service | DATEDIF([@[Hire Date]],TODAY(),"Y") |
| Performance Band | XLOOKUP([@[Performance Score]],Lookup_Performance!$A$2:$A$6,Lookup_Performance!$C$2:$C$6,"N/A",-1) |
| Bonus Percentage | XLOOKUP([@[Performance Band]],Lookup_Performance!$C$2:$C$6,Lookup_Performance!$D$2:$D$6,"No Bonus",0) |
| Eligible Bonus Amount | Salary * Bonus Percentage |
| Attrition | IFS([@[Employment Status]]="Left","YES",[@[Employment Status]]="Resigned","YES","true","NO")|

---

# Exploratory Data Analysis

Pivot Tables and Pivot Charts were created to answer the following business questions.

---

## 1. What is the total headcount and average salary per department?

A Pivot Table was created to compare employee count and average salary across all departments.
A Combo Charts was used to Visualize it
### Observation

- The organisation employs **150 employees** across six departments.
- Average salaries vary between departments, indicating differences in compensation structures.

---

## 2. What is the Attrition Rate by Department?

A Pivot Table and bar chart were used to analyse employee turnover.

### Findings

Overall organisation attrition rate:

**23%**

Department attrition rates:

| Department | Attrition Rate |
|------------|---------------:|
| Sales | 19% |
| Operations | 38% |
| Marketing | 16% |
| Information Technology | 22% |
| Human Resources | 17% |
| Finance | 18% |

### Insight

The **Operations Department** recorded the highest attrition rate (38%), suggesting that employee retention initiatives should be prioritised within this department.

---

## 3. How does the average Performance Score differ between Active and Left employees?

Performance scores were analysed by employment status.

### Observation

The dashboard indicates noticeable differences in performance across employment statuses, enabling HR to assess whether turnover is associated with employee performance.

---

## 4. What is the projected Bonus Payout by Performance Band?

Bonus payouts were grouped by performance band.

| Performance Band | Projected Bonus |
|------------------|----------------:|
| Achieving | $164,994 |
| Exceeding | $144,547 |
| Outstanding | $92,305 |
| Developing | $84,451 |
| Needs Improvement | $0 |

### Insight

Employees in the **Achieving** performance band account for the highest projected bonus allocation, while employees in the **Needs Improvement** band are not eligible for bonuses.

---

# Dashboard Features

The dashboard includes:

### KPI Cards

- Total Employees
- Attrition Rate
- Average Salary
- Average Years of Service

### Interactive Filters

- Year
- Department
- Performance Band
- Employment Status

### Visualisations

- Headcount & Average Salary by Department
- Attrition Rate by Department
- Bonus by Performance Band
- Performance by Employment Status

---

# Key Insights

- Total Employees: **150**
- Overall Attrition Rate: **23%**
- Average Salary: **$83,485.20**
- Average Years of Service: **6.43 years**
- Operations has the highest employee attrition rate.
- Employees in the Achieving performance band receive the largest share of projected bonuses.

---

#  Recommendations

Based on the analysis, the following recommendations are proposed:

### 1. Improve Employee Retention

With an overall attrition rate of **23%**, management should strengthen employee retention strategies by:

- Conducting exit interviews.
- Improving employee engagement.
- Reviewing compensation and career development opportunities.

---

### 2. Prioritise the Operations Department

The Operations department recorded the highest attrition rate (**38%**).

HR should:

- Investigate reasons for employee turnover.
- Review workload and management practices.
- Implement targeted retention initiatives.

---

### 3. Continue Rewarding High Performers

Employees in the **Achieving** and **Exceeding** performance bands contribute significantly to organisational performance.

Management should continue:

- Performance-based bonuses.
- Employee recognition programmes.
- Career progression opportunities.

---

### 4. Invest in Employee Development

Employees classified under **Developing** and **Needs Improvement** should receive:

- Additional training.
- Coaching and mentoring.
- Performance improvement plans.

---

### 5. Monitor HR Metrics Regularly

The dashboard should be updated regularly to monitor:

- Headcount
- Attrition
- Salary trends
- Employee performance
- Bonus projections

This enables proactive HR decision-making.

---

# Dashboard Preview

![HR Dashboard](images/Dashboard.png)
![HR Dashboard](images/Dashboard%201.png)

# Skills Demonstrated

- Data Cleaning
- Data Transformation
- Lookup Functions
- Date Calculations
- Pivot Tables
- Dashboard Design

