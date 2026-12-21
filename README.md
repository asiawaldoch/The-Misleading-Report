<h1 align="center">The Misleading Report – Project Overview</h1>

## Business Context: 
This project is based on a fictional bicycle retail company called "Rowerownia".

A previous analyst left behind a 2025 sales report containing several errors in the data, formulas, and business calculations. The report had already been shared with management, and a board meeting was scheduled in 180 minutes.

My task was to review the existing Excel file, identify and correct the errors, and check whether the business conclusions were supported by the data.

The main challenge was to work with someone else's report, identify misleading results, and make the analysis more accurate and reliable.

## Data Structure

| Worksheet | Description |
|-----------|-------------|
| **Raport (Report)** | Contains the main sales results for 2025, including revenue, number of transactions, average transaction value, gross margin, and target achievement. It also shows sales by store, product category, and month. |
| **Dane (Data)** | Contains the raw sales data, including transaction IDs, dates, stores, products, quantities, prices, discounts, transaction status, and costs. |
| **Produkty (Products)** | Contains the main product list, including product IDs, names, categories, prices, and unit costs. |

## <h1 align="center">2. IDENTIFYING ANOMALIES</h1>

## 1. Data worksheet

### - Inconsistent store name
The store name “Krakow” was not consistent with “Kraków”. I used Replace Values to standardise the name.

Before:



After:



### - Incorrect discount format
The discount column needed a consistent format. I converted the values into decimal fractions and applied percentage formatting. The revised data includes discounts of 5%, 10%, 15% and 20%.

### - Extra spaces in store names
I removed unnecessary spaces, including trailing spaces after “Gdańsk”, to avoid treating the same store as different locations.

### - Financial number formatting
I applied financial formatting to Net Value, Unit Price and Cost. This improves readability but does not change the values.

### - Duplicate transactions
I identified 356 repeated transaction IDs in the original data and removed duplicate records. The revised worksheet has 14,642 records with 14,642 unique transaction IDs. It is important to check the other fields before removing records with the same ID.

## 2. Report worksheet: key indicators

### - Cancelled transactions included in revenue
The original revenue calculation included cancelled transactions. I used SUMIFS with Status = “Zrealizowana” (Completed). Revised revenue: PLN 13,693,594.05.

### - Incorrect transaction count
Only completed transactions should be counted. The revised file contains 13,942 completed transactions and 700 cancelled transactions.

### - Incorrect average transaction value
The original report averaged store-level averages, which gives an incorrect network average when stores have different transaction counts. The correct calculation is total completed revenue divided by completed transactions: PLN 982.18.

### - Annual target without a clear source
The original annual target was entered manually as PLN 13,500,000. I replaced it with the sum of the store targets in the Targets worksheet: PLN 15,000,000.

### - Incorrect target achievement
After correcting the revenue and annual target, network target achievement is 91.29%.
### - Cancelled transactions included in costs

The original report included costs from cancelled transactions. Costs should be calculated for completed transactions only. However, some product costs in the revised file still require correction.

### - Incorrect gross margin calculation
The original formula divided gross profit by cost rather than revenue. The correct formula is (Revenue − Cost) / Revenue. The revised workbook shows 45.01%, but this is still overstated because some e-bike costs are incorrect.

### - Incorrect Q4 revenue calculation
Q4 revenue must include completed transactions from October to December only. The Q4 pivot shows PLN 2,932,223.65, equal to 21.41% of the reported annual revenue. The source and pivot results should be reconciled before using this figure in recommendations.

## 2. Report worksheet: Sales by store

### - Incorrect revenue by store
The previous report included cancelled transactions and used ranges that shifted when formulas were copied. I used SUMIFS with a completed-status condition and fixed ranges.

### - Incorrect transaction count by store
The original store-level transaction count included cancelled transactions. I used COUNTIFS with the completed-status condition for each store.

### - Incorrect revenue share formula
The original revenue-share formula did notlock the total revenue cell. I used an absolute reference to $B$23 so the denominator stays fixed when copied.

## 2. Report worksheet: Sales by store

### - Incorrect category revenue and costs
I limited the category calculations to completed transactions and improved financial formatting. However, category costs and margins must be recalculated after correcting e-bike costs.

### - Incorrect margin denominator
Gross margin percentage must be calculated as (Revenue − Cost) / Revenue, not divided by cost.


