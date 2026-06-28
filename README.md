# E-commerce Sales Data Analysis - Excel Assignment

## 📊 Project Overview
This project involves comprehensive data analysis of an E-commerce store dataset using Microsoft Excel. The assignment covers data cleaning, advanced Excel formulas, Pivot Tables, statistical analysis, and interactive dashboard creation.

## 📁 Dataset
- **Source**: E-commerce store dataset
- **Files Used**: 
    - List of orders
    - Order Details  
    - Sales Target
- **Total Records**: 490 transactions

## ✅ Tasks Completed

### 1. Data Entry, Import & Organization
- Imported 3 CSV files into separate Excel sheets
- Converted data ranges to Excel Tables for structured referencing
- Organized data across multiple sheets: `Dataset`, `Product_Dim`, `Sales_Fact`

### 2. Data Cleaning & Validation
- **Duplicates**: Removed duplicate Order IDs using `Remove Duplicates`
- **Missing Data**: Handled blank cells and inconsistent entries
- **Formatting**: Standardized Date formats, set Decimal places for Amount/Profit
- **Text Functions**: Applied `PROPER` function for Customer Name formatting
- **Custom Columns**: 
    - `Location` = City & State concatenated
    - `Profit Margin` = Profit/Amount as %
    - `Profit Status` = IF logic: Loss/Break-Even/Profit
- **Irrelevant Columns**: Removed empty/irrelevant columns from dataset

### 3. Excel Formulas & Calculations
- **Logical Functions**: `IF` for Sales Classification - "High Sales" / "Low Sales"
- **Summary Functions**: `SUM`, `COUNT` for totals
- **Text Operations**: `PROPER`, `CONCATENATE` for data standardization

### 4. XLOOKUP/VLOOKUP for Table Combination
- Used `XLOOKUP` to merge data from `Product_Dim` into main `Sales_Fact` table
- Combined Product Category, Brand, and Cost details with sales transactions
- Created unified dataset for analysis

### 5. Pivot Tables for Advanced Summarization
Created 3 Pivot Tables:
1. **Sales by State**: State-wise total sales analysis
2. **Sales by Category**: Category-wise performance - Sports, Electronics, Home, Beauty, Clothing
3. **Payment Analysis**: Transaction count by Payment Type - Credit Card, COD, PayPal

### 6. Descriptive Statistics
Used Excel formulas and Analysis ToolPak:
- **Mean**: ₹1,126.95
- **Median**: ₹925
- **Mode**: ₹219
- **Standard Deviation**: ₹808.52
- **Range**: ₹3,744 | **Min**: ₹0 | **Max**: ₹3,744
- **Count**: 490 | **Sum**: ₹5,52,206

### 7. Data Visualization & Interactive Dashboard
Created 3 chart types with interactive elements:
1. **Column Chart**: Sales by State comparison
2. **Pie Chart**: Sales distribution by Product Category  
3. **Line Chart**: Sales trend over Order Date
4. **Slicers**: Interactive filters for State, Category, Payment_Type
5. **Dashboard**: Consolidated view with titles and formatting

## 📈 Key Findings
1. **Highest Sales Category**: Sports with ₹1,37,393 total sales
2. **Top Performing State**: Vermont with ₹17,665 in sales
3. **Payment Preference**: PayPal leads with 181 transactions
4. **Sales Variance**: High standard deviation of ₹808.52 indicates wide spread in transaction values
5. **Maximum Transaction**: ₹3,744 single order value

## 📂 Deliverables
1. **Excel File**: `Ecommerce_Sales_Dataset_updated.xlsx` with all steps visible across multiple sheets
      - Dataset
      - Product_Dim
      - Sales_Fact
      - Pivot Tables
      - Dashboard
2. **Summary Report**: One-page Word document explaining key findings and decisions

## 🛠️ Tools & Functions Used
`Excel Tables` | `XLOOKUP` | `IF` | `PROPER` | `PivotTable` | `PivotChart` | `Slicer` | `AVERAGE` | `MEDIAN` | `MODE` | `STDEV.P` | `Remove Duplicates` | `Column Chart` | `Pie Chart` | `Line Chart`

## 📝 How to Use
1. Download `Ecommerce_Sales_Dataset_updated.xlsx`
2. Navigate through sheets to view each processing step
3. Use Dashboard sheet slicers for interactive filtering
4. Refer to Pivot Tables sheet for summarized insights

---

