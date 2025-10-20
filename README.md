# Excel Salary Insights Dashboard

![Salary Dashboard](EDA_Images/1_Salary_Dashboard_Final_Dashboard.gif)

## Overview

This dashboard provides a visual analysis of **data-related job salaries**, designed to help professionals evaluate pay scales and understand compensation trends in the industry.  

The dataset, sourced from my Excel learning project, contains detailed information about job roles, salaries, locations, and skill requirements. The dashboard leverages Excel’s analytical tools to make this information more accessible and actionable.

### 📁 Dashboard File
Access the final Excel file here: [Salary_Dashboard.xlsx](Salary_Dashboard.xlsx)

---

## Excel Tools & Techniques

This project involved the following Excel features:

- **📉 Charts and Visualizations**  
- **🧮 Advanced Formulas and Functions**  
- **❎ Data Validation Controls**

---

## Dataset Description

The dataset includes **real-world data science job information from 2023**, offering valuable insights into:

- **👨‍💼 Job Roles**  
- **💰 Annual Salaries**  
- **📍 Geographic Locations**  
- **🛠️ Required Skills**  

---

## Dashboard Construction

### 📊 Charts and Visuals

#### **1. Data Science Job Salaries (Bar Chart)**

<img src="/EDA_Images/1_Salary_Dashboard_Chart1.png" width="850" height="550" alt="Salary Dashboard Chart1">

- 🧩 **Excel Tool Used:** Bar chart with formatted salary values for clarity  
- 🎨 **Design Logic:** Horizontal layout to compare median salaries by role  
- 📊 **Data Handling:** Sorted by descending median salary  
- 💡 **Key Insight:** Senior positions and engineering roles command higher pay than analyst roles  

---

#### **2. Country-wise Median Salaries (Map Chart)**

![Salary Map Chart](/EDA_Images/1_Salary_Dashboard_Country_Map.gif)

- 🧩 **Excel Tool Used:** Map chart for salary visualization across countries  
- 🎨 **Design Logic:** Color gradients to represent salary variations regionally  
- 📊 **Representation:** Median salary per country  
- 👁️ **Result:** Enhanced geographic clarity on compensation distribution  
- 💡 **Insight:** Highlights countries with the highest and lowest average salaries  

---

### 🧮 Formulas and Calculations

#### **Median Salary by Job Title**

```excel
=MEDIAN(
IF(
    (jobs[job_title_short]=A2)*
    (jobs[job_country]=country)*
    (ISNUMBER(SEARCH(type,jobs[job_schedule_type])))* 
    (jobs[salary_year_avg]<>0),
    jobs[salary_year_avg]
)
)
```

- 🔍 **Multi-Criteria Filtering:** Filters by job title, country, and job type
- 📊 **Array Formula:** Uses `MEDIAN()` and `IF()` to compute filtered results
- 🎯 **Tailored Insights:** Returns median salary for selected role, location, and schedule type
- **🔢 Formula Purpose:** This formula populates the table below, returning the median salary based on job title, country, and type specified.

🍽️ Background Table

![1_Salary_Dashboard_Screenshot1.png](/EDA_Images/1_Salary_Dashboard_Screenshot1.png)

📉 Dashboard Implementation

<img src="/EDA_Images/1_Salary_Dashboard_Job_Title.png" width="400" height="500" alt="Salary Dashboard Title">

#### ⏰ Count of Job Schedule Type

```
=FILTER(J2#,(NOT(ISNUMBER(SEARCH("and",J2#))+ISNUMBER(SEARCH(",",J2#))))*(J2#<>0))
```

- 🔍 **Unique List Generation:** Filters out entries with “and” or commas, and omits zero values.
- **🔢 Formula Purpose:** Generates a clean list of job schedule categories.

🍽️ Background Table

![Salary_Dashboard_Type.png](/EDA_Images/1_Salary_Dashboard_Screenshot2.png)

📉 Dashboard Implementation:

<img src="/EDA_Images/1_Salary_Dashboard_Type.png" width="350" height="500" alt="Salary Dashboard Type">

### ❎ Data Validation Setup

#### Interactive Filters

- 🔒 **Data Validation Applied To:** Job Title, Country, and Type selectors

- ✅ **Purpose:**

    - Restrict user input to valid options
    - Prevent incorrect data entry
    - Enhance overall dashboard usability

<img src="/EDA_Images/1_Salary_Dashboard_Data_Validation.gif" width="425" height="400" alt="Salary Dashboard Data Validation">

## Conclusion

This Excel dashboard offers a clear, data-driven view of salary patterns in the data industry. It helps job seekers identify fair pay ranges, explore how location influences compensation, and understand the relationship between role type and pay scale. Through structured use of Excel’s charts, formulas, and validation tools, the dashboard transforms raw data into meaningful career insights.