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

- 🔍 **Multi-Criteria Filtering:** Checks job title, country, schedule type, and excludes blank salaries.
- 📊 **Array Formula:** Utilizes `MEDIAN()` function with nested `IF()` statement to analyze an array.
- 🎯 **Tailored Insights:** Provides specific salary information for job titles, regions, and schedule types.
- **🔢 Formula Purpose:** This formula populates the table below, returning the median salary based on job title, country, and type specified.

🍽️ Background Table

![1_Salary_Dashboard_Screenshot1.png](/EDA_Images/1_Salary_Dashboard_Screenshot1.png)

📉 Dashboard Implementation

<img src="/EDA_Images/1_Salary_Dashboard_Job_Title.png" width="400" height="500" alt="Salary Dashboard Title">

#### ⏰ Count of Job Schedule Type

```
=FILTER(J2#,(NOT(ISNUMBER(SEARCH("and",J2#))+ISNUMBER(SEARCH(",",J2#))))*(J2#<>0))
```

- 🔍 **Unique List Generation:** This Excel formula below employs the `FILTER()` function to exclude entries containing "and" or commas, and omit zero values.
- **🔢 Formula Purpose:** This formula populates the table below, which gives us a list of unique job schedule types.

🍽️ Background Table

![Salary_Dashboard_Type.png](/EDA_Images/1_Salary_Dashboard_Screenshot2.png)

📉 Dashboard Implementation:

<img src="/EDA_Images/1_Salary_Dashboard_Type.png" width="350" height="500" alt="Salary Dashboard Type">

### ❎ Data Validation

#### 🔍 Filtered List

- 🔒 **Enhanced Data Validation:** Implementing the filtered list as a data validation rule under the `Job Title`, `Country`, and `Type` option in the Data tab ensures:
    - 🎯 User input is restricted to predefined, validated schedule types
    - 🚫 Incorrect or inconsistent entries are prevented
    - 👥 Overall usability of the dashboard is enhanced

<img src="/EDA_Images/1_Salary_Dashboard_Data_Validation.gif" width="425" height="400" alt="Salary Dashboard Data Validation">

## Conclusion

I created this dashboard to showcase insights into salary trends across various data-related job titles. Utilizing data from my Excel course, this dashboard allows users to make informed decisions about their career paths. Exploring the functionalities to understand how location and job type influence salaries. 