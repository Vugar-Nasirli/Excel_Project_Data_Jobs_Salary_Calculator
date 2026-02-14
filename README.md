# Excel Data Jobs Salary Calculator Dashboard

![Salary_Calculator_gif](/img/Dashboard.gif)

![Salary_Calculator_img](/img/Full_Dashboard.png)

## Introduction

This data jobs salary dashboard was created to help job seekers investigate salaries for their desired jobs and ensure they are being adequately compensated. 

The dataset provides a foundation in analyzing data using this powerful tool. The data contains detailed information on job titles, salaries, locations, job sharing platforms, skills and other essential and related information.

### Dashboard File
My final dashboard is in [Excel_Data_Jobs_Salary_Calculator.xlsx](/Excel_Data_Jobs_Salary_Calculator.xlsx).

My Data Jobs Dataset is in [data_jobs_all.xlsx](/data_jobs_all.xlsx)

### Excel Skills Used

The following Excel skills were utilized for analysis:

- **📉 Charts**
- **📊 Tables**
- **🧮 Formulas and Functions**
- **❎ Data Validation**

### Data Jobs Dataset

The dataset used for this project contains real-world data science job information from 2023. It includes detailed information on:

- **👨‍💼 Job titles**
- **💰 Salaries**
- **📍 Locations**
- **🎓 Skills**
- **🛠️ Job Platforms**

## Dashboard Build

### 📉 Charts

#### 📊 Data Science Median Job Salaries and Job Counts - Bar Chart

![Job Count Bar](/img/Job_Count_Bar.png)

![Median Salary Bar](/img/Median_Salary_Bar.png)

![Type Salary Bar](/img/Type_Salary_Bar.png)

- 🛠️ **Excel Features:** Utilized bar chart feature (with formatted salary values) and optimized layout for clarity.
- 🎨 **Design Choice:** Horizontal bar chart for visual comparison of median salaries.
- 📉 **Data Organization:** Sorted job titles by descending salary for improved readability.
- 💡 **Insights Gained:** This enables quick identification of salary trends, noting that Senior roles and Engineers are higher-paying than Analyst roles.

#### 🗺️ Country Median Salaries - Map Chart

![Country Median Salary](/img/Map.gif)

- 🛠️ **Excel Features:** Utilized Excel's map chart feature to plot median salaries globally.
- 🎨 **Design Choice:** Color-coded map to visually differentiate salary levels across regions.
- 📊 **Data Representation:** Plotted median salary for each country with available data.
- 👁️ **Visual Enhancement:** Improved readability and immediate understanding of geographic salary trends.
- 💡 **Insights Gained:** Enables quick grasp of global salary disparities and highlights high/low salary regions.

### 🧮 Formulas and Functions

#### 💰 Median Salary by Job Titles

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

=COUNT(
  IF(
    (jobs[job_country]=country)*
    (jobs[job_title_short]=$A2)*
    (ISNUMBER(SEARCH(type;jobs[job_schedule_type])));
    jobs[salary_year_avg]
    )
)
```

- 🔍 **Multi-Criteria Filtering:** Checks job title, country, schedule type, and excludes blank salaries.
- 📊 **Array Formula:** Utilizes `MEDIAN()` function with nested `IF()` statement to analyze an array.
- 🎯 **Tailored Insights:** Provides specific salary information for job titles, regions, and schedule types.
- **🔢 Formula Purpose:** This formula populates the table below, returning the median salary based on job title, country, and type specified.

🍽️ Background Table

![Job Count Table](/img/Count_Table.png)

![Median Salary Table](/img/Title_Table.png)

![Country Salary](/img/Country_Table.png)

#### ⏰ Count of Job Schedule Type

```excel
-- Version 1

=FILTER(
    J2#,(NOT(ISNUMBER(SEARCH("and",J2#))+ISNUMBER(SEARCH(",",J2#))))*(J2#<>0))

-- Version 2

=FILTER(
    M2#;NOT(
        REGEXTEST(M2#;"(,|and|0)")
        )
    )
```

- 🔍 **Unique List Generation:** This Excel formula below employs the `FILTER()` function to exclude entries containing "and" or commas, and omit zero values.
- **🔢 Formula Purpose:** This formula populates the table below, which gives us a list of unique job schedule types.

🍽️ Background Table

![Type Salary](/img/Type_Table.png)

![Platform Job Count](/img/Platform_Table.png)

### ❎ Data Validation

#### 🔍 Filtered List

- 🔒 **Enhanced Data Validation:** Implementing the filtered list as a data validation rule under the `Job Title`, `Country`, and `Type` option in the Data tab ensures:
    - 🎯 User input is restricted to predefined, validated schedule types
    - 🚫 Incorrect or inconsistent entries are prevented
    - 👥 Overall usability of the dashboard is enhanced
- **Background Table Structure**

![Table](/img/Back_Table.png)

![Dashboard_2](/img/Dashboard_2.gif)

## Conclusion

I created this dashboard to showcase insights into salary trends across various data-related job titles. Utilizing data about Data related Job postings, this dashboard allows users to make informed decisions about their career paths. Exploring the functionalities to understand how location and job type influence salaries. 
