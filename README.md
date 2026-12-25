<div align="center">

# 🛒 BigMart Sales Data Analysis

<img src="https://readme-typing-svg.demolab.com?font=Fira+Code&weight=700&size=25&pause=1000&color=36BCF7&center=true&vCenter=true&width=850&lines=BigMart+Sales+Data+Analysis;Excel+Analytics+Project;Data+Analytics+Virtual+Internship" alt="Typing Animation" />

![Excel](https://img.shields.io/badge/Microsoft-Excel-217346?style=for-the-badge&logo=microsoftexcel&logoColor=white)
![Formulas](https://img.shields.io/badge/Language-Excel%20Formulas-blue?style=for-the-badge)
![Status](https://img.shields.io/badge/Status-Completed-success?style=for-the-badge)
![Level](https://img.shields.io/badge/Level-Beginner%20to%20Intermediate-orange?style=for-the-badge)

**An Excel analytics project that turns 8,523 retail sales records into KPIs, pivot tables, charts, a dashboard and a written insights report.**

</div>

---

## 📌 About The Project

This four-week internship project analyses the BigMart Sales Prediction Dataset (Kaggle, 2013 sales) in Microsoft Excel. It covers 1,559 products across 10 outlets, from data cleaning through to business recommendations.

## 🎯 Project Objectives

- Clean and standardise raw retail data.
- Calculate key metrics with Excel formulas.
- Compare sales by outlet type, category, city tier and fat content.
- Build charts and a dashboard.
- Present findings, recommendations and limitations.

## ✨ Features

- Cleaned dataset of 8,523 records and 12 columns.
- 11 formula-based metrics.
- Pivot tables for outlet type, category, city tier, establishment year and fat content.
- Bar, line, pie and column charts.
- Dashboard with three KPI cards.
- Weekly reports from cleaning to insights.

## 🗂️ Workbook Sheets

| Sheet Name | Description |
|---|---|
| Analysis | Formula results and insights |
| Dashborad | KPI cards and charts |
| Pivot_Outlet_Type | Sales by outlet type |
| Pivot_Category | Sales by product category |
| Pivot_city | Sales by city tier |
| Total_Sales_Across_Outlet | Sales by outlet establishment year |
| Product_Item_Fat | Records by fat content |
| Train | Cleaned dataset |

## 🧩 Project Flow

```mermaid
flowchart LR
    A[Raw Data] --> B[Data Cleaning]
    B --> C[Formulas]
    B --> D[Pivot Tables]
    C --> E[Dashboard]
    D --> E
    E --> F[Insights Report]
```

## 📋 Dataset Columns

| Column | Description |
|---|---|
| Item_Identifier | Product ID |
| Item_Weight | Product weight |
| Item_Fat_Content | Low Fat or Regular |
| Item_Visibility | Share of display area given to the product |
| Item_Type | Product category |
| Item_MRP | Maximum retail price |
| Outlet_Identifier | Store ID |
| Outlet_Establishment_Year | Year the store opened |
| Outlet_Size | Small, Medium or High |
| Outlet_Location_Type | Tier 1, 2 or 3 |
| Outlet_Type | Grocery Store or Supermarket Type1, 2, 3 |
| Item_Outlet_Sales | Sales of the product in that store |

## 🛠️ Technologies Used

- Microsoft Excel
- Excel Formulas and Pivot Tables
- Charts and Dashboard
- GitHub and Markdown

## 📁 Project Structure

```text
BigMart_Sales_Data_Internship/
│
├── sales_dataset.xlsx
├── BigMart_Sales_Prediction_Dataset.xlsx
├── Week_1_Data_Cleaning_Report_Shrey_Anghan.docx
├── Week_2_Formula_Analysis_Report_Shrey_Anghan.docx
├── Week_3_Data_Visualisation_Report_Shrey_Anghan.docx
├── Week_4_Insights_Report_Shrey_Anghan.docx
│
├── screenshots/
│   ├── dashboard.png
│   ├── outlet_type.png
│   └── category.png
│
└── README.md
```

## ⚙️ Installation & Setup

### Step 1: Clone the Repository

```bash
git clone https://github.com/anghanshrey/BigMart_Sales_Data_internship.git
```

### Step 2: Open the Workbook

Open `BigMart_Sales_Prediction_Dataset.xlsx` in Microsoft Excel.

### Step 3: Explore

Start with the `Analysis` sheet, then view the pivot sheets and the `Dashborad` sheet.

## 📚 Excel Concepts Covered

| Topic | Concepts |
|---|---|
| Aggregation | SUM, AVERAGE, MAX, MIN, COUNT |
| Conditional | COUNTIF, SUMIF, IF |
| Lookup | VLOOKUP, GETPIVOTDATA |
| Summaries | Pivot Tables |
| Visualisation | Bar, Line, Pie, Column charts |

## 📝 Project Tasks

1. **Week 1:** Find and clean the data.
2. **Week 2:** Analyse with formulas and pivot tables.
3. **Week 3:** Visualise the data.
4. **Week 4:** Write the insights report.

## 💡 Sample Formulas

```excel
=SUM(Train!L2:L8524)
=AVERAGE(Train!L2:L8524)
=COUNTIF(Train!C2:C8524, "Low Fat")
=SUMIF(Train!K2:K8524, "Supermarket Type1", Train!L2:L8524)
=VLOOKUP("FDA15", Train!A2:F8524, 6, FALSE)
```

## 📈 Key Findings

| Metric | Result |
|---|---|
| Total Sales | 18,591,125.41 |
| Records | 8,523 |
| Average Sales per Record | 2,181.29 |
| Top Outlet Type by Total | Supermarket Type1 (69.48%) |
| Top Category | Fruits and Vegetables (2,820,059.82) |
| Top City Tier by Total | Tier 3 (41.08%) |

- The single Supermarket Type3 outlet has the highest average per record (3,694.04).
- Item price (MRP) has a 0.57 correlation with sales.
- Among Supermarket Type1 stores, city tier makes little difference.
- Low Fat and Regular items have similar average sales.

## 📸 Project Screenshots

<div align="center">

### Dashboard

<img src="screenshots/dashboard.png" width="800" alt="Dashboard"/>

### Sales by Outlet Type

<img src="screenshots/outlet_type.png" width="800" alt="Sales by outlet type"/>

### Sales by Product Category

<img src="screenshots/category.png" width="800" alt="Sales by product category"/>

</div>

## ⚠️ Notes & Assumptions

- Missing item weights and outlet sizes, and zero visibility values, were filled with estimates.
- The data has no cost, profit or quantity fields.
- Findings show associations, not causes.

## 🎓 Learning Outcomes

- Cleaning and structuring data.
- Writing Excel formulas and building pivot tables.
- Designing charts and dashboards.
- Turning numbers into recommendations.

## 🚀 Future Improvements

- Build a Looker Studio or Power BI dashboard.
- Add Slicers for interactive filtering.
- Try a sales prediction model.

## 👨‍💻 Author

<div align="center">

### Shrey Anghan

**Full Stack Developer | Data Learner**

[![GitHub](https://img.shields.io/badge/GitHub-anghanshrey-black?style=for-the-badge&logo=github)](https://github.com/anghanshrey)

</div>

---

<div align="center">

### ⭐ If you like this project, give it a star!

**Made with ❤️ using Microsoft Excel**

</div>
