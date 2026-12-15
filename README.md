# Data_Preparstion_In_Excel

Cleaned, transformed and analysed an Orders dataset in Excel as part of DataCamp's Data Preparation in Excel course.

## Dataset

- **Orders:** 1,269 orders
- **Customers:** 1,038 customers
- **Products:** 59 products
- **Dates lookup:** 1,461 dates (2015 - 2018)
- **Sheets:** Customers, Products, PivotTables, Orders, Dates

## What I Did

### 1. Importing & Cleaning Data
- Imported data and created a Dates lookup sheet using Fill Series
- Removed duplicates, missing data and empty rows
- Used Fill Down to fill gaps and Custom Lists to sort
- Used Flash Fill to create Full Name in the Customers sheet
- Used LEN() to check Customer State for unwanted characters
- Used TRIM() to clean extra spaces and duplicate emails

### 2. Transforming Data
- Used VLOOKUP to get Day of Week from the Dates sheet: `=VLOOKUP(B2,Dates!A:B,2,FALSE)`
- Used WORKDAY to calculate Scheduled Delivery Date: `=WORKDAY(B2,D2)`
- Used WEEKDAY to build the Dates lookup: `=WEEKDAY(A2,1)`
- Used DATE / DATEVALUE / YEAR / MONTH / WEEKDAY / HOUR to fix and extract dates
- Used CONCAT / TEXTJOIN and UPPER / LOWER / PROPER / LEFT / RIGHT / MID to clean text
- Created new variables like Sales Rep and On Time Priority Deliveries

### 3. Logical Functions & Categorisation
- Used IF + AND to flag On Time Priority Deliveries: `=IF(AND(F2=0,G2="Same Day"),"Same Day - On Time","Other")`
- Used Nested IF to categorise Cash Payments: `=IF(AND(Z2>200,AA2="CASH"),"Cash Over 200",IF(AA2="CASH","Cash Not Over 200","Non-Cash Payments"))`
- Used NOT + AVERAGE to flag Expensive Products: `=NOT(E2<$H$3)` where H3 = `=AVERAGE(E:E)`
- Used SUMIF to sum by condition

### 4. Lookups & PivotTables
- Built 3 PivotTables in the PivotTables sheet:
    - Count of Order Id + Sum of Order Quantity by Product Category
    - Sum of Order Total Sales by Day of Week, filtered by Day of Week = 7
    - Total Orders + % of Total by Cash Payments category
- Filtered PivotTables and showed values as % of Grand Total

## Tools
Microsoft Excel (PivotTables, VLOOKUP, IF, WORKDAY, WEEKDAY)

## Files
- `Data-Preparation-in-Excel.xlsx` - Final completed workbook with live formulas and PivotTables

## Data Source
DataCamp course workbook - Orders / Customers / Products dataset
