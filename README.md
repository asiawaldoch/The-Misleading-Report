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
| **Produkty_nowe (New Products)** | Contains six new electric bike models (RE-01 to RE-06), including their IDs, names, prices, and unit costs. These products were not included in the main Products worksheet, which caused errors in the original cost calculations. |

## <h1 align="center">2. IDENTIFYING ANOMALIES</h1>

## 1. Data worksheet

### - VLOOKUP Without Exact Match

The original formula did not include FALSE as the fourth argument. By default, VLOOKUP uses an approximate match when the fourth argument is omitted.

The electric bike models (RE-01 to RE-06) were stored in a separate worksheet, Produkty_nowe, and were not included in the main Produkty table.

As a result, Excel returned the unit cost of an unrelated product (R-024: PLN 1,569.90) instead of the correct electric bike costs.

<h3 align="center">Before:</h3>

<p align="center">
  <img src="IMAGES/screen33.png" alt="screen33">
</p>

<h3 align="center">After:</h3>

<p align="center">
  <img src="IMAGES/screen34.png" alt="screen34">
</p>

### - Inconsistent store name
The store name “Krakow” was not consistent with “Kraków”. I used Replace Values to standardise the name.

<h3 align="center">Before:</h3>

<p align="center">
  <img src="IMAGES/screen1.png" alt="screen1">
</p>

<h3 align="center">After:</h3>

<p align="center">
  <img src="IMAGES/screen2.png" alt="screen2">
</p>

### - Incorrect discount format
The discount column needed a consistent format. I converted the values into decimal fractions and applied percentage formatting. The revised data includes discounts of 5%, 10%, 15% and 20%.

<h3 align="center">Before:</h3>


<p align="center">
  <img src="IMAGES/screen3.png" alt="screen3">
</p>

<h3 align="center">After:</h3>

<p align="center">
  <img src="IMAGES/screen4.png" alt="screen4">
</p>

### - Extra spaces in store names
I removed unnecessary spaces, including trailing spaces after “Gdańsk”, to avoid treating the same store as different locations.

### - Financial number formatting
I applied financial formatting to Net Value, Unit Price and Cost. This improves readability but does not change the values.

<h3 align="center">Before:</h3>

<p align="center">
  <img src="IMAGES/screen5.png" alt="screen5">
</p>

<h3 align="center">After:</h3>

<p align="center">
  <img src="IMAGES/screen6.png" alt="screen6">
</p>

### - Duplicate transactions
I identified 356 repeated transaction IDs in the original data and removed duplicate records. The revised worksheet has 14,642 records with 14,642 unique transaction IDs. It is important to check the other fields before removing records with the same ID.

<p align="center">
  <img src="IMAGES/screen31.png" alt="screen31">
</p>

## 2. Report worksheet: key indicators

<h3 align="center">Before:</h3>

<p align="center">
  <img src="IMAGES/screen24.png" alt="screen24">
</p>

<h3 align="center">After:</h3>

<p align="center">
  <img src="IMAGES/screen23.png" alt="screen23">
</p>

### - Cancelled transactions included in revenue
The original revenue calculation included cancelled transactions. I used SUMIFS with Status = “Zrealizowana” (Completed). Revised revenue: PLN 13,693,594.05.

<h3 align="center">Before:</h3>

<p align="center">
  <img src="IMAGES/screen7.png" alt="screen7">
</p>

<h3 align="center">After:</h3>

<p align="center">
  <img src="IMAGES/screen8.png" alt="screen8">
</p>

### - Incorrect transaction count
Only completed transactions should be counted. The revised file contains 13,942 completed transactions and 700 cancelled transactions.

<h3 align="center">Before:</h3>

<p align="center">
  <img src="IMAGES/screen9.png" alt="screen9">
</p>

<h3 align="center">After:</h3>

<p align="center">
  <img src="IMAGES/screen10.png" alt="screen10">
</p>

### - Incorrect average transaction value
The original report averaged store-level averages, which gives an incorrect network average when stores have different transaction counts. The correct calculation is total completed revenue divided by completed transactions: PLN 982.18.

<h3 align="center">Before:</h3>

<p align="center">
  <img src="IMAGES/screen11.png" alt="screen11">
</p>

<h3 align="center">After:</h3>

<p align="center">
  <img src="IMAGES/screen12.png" alt="screen12">
</p>

### - Annual target without a clear source
The original annual target was entered manually as PLN 13,500,000. I replaced it with the sum of the store targets in the Targets worksheet: PLN 15,000,000.

<h3 align="center">Before:</h3>

<p align="center">
  <img src="IMAGES/screen13.png" alt="screen13">
</p>

<h3 align="center">After:</h3>

<p align="center">
  <img src="IMAGES/screen14.png" alt="screen14">
</p>

### - Incorrect target achievement
After correcting the revenue and annual target, network target achievement is 91.29%.

### - Cancelled transactions included in costs

The original report included costs from cancelled transactions. Costs should be calculated for completed transactions only. However, some product costs in the revised file still require correction.

### - Incorrect gross margin calculation
The original formula divided gross profit by cost rather than revenue. The correct formula is (Revenue − Cost) / Revenue. The revised workbook shows 45.01%, but this is still overstated because some e-bike costs are incorrect.


## 2. Report worksheet: Sales by store

<h3 align="center">Before:</h3>

<p align="center">
  <img src="IMAGES/screen25.png" alt="screen25">
</p>

<h3 align="center">After:</h3>

<p align="center">
  <img src="IMAGES/screen26.png" alt="screen26">
</p>


### - Incorrect revenue by store
The previous report included cancelled transactions and used ranges that shifted when formulas were copied. I used SUMIFS with a completed-status condition and fixed ranges.

<h3 align="center">Before:</h3>

<p align="center">
  <img src="IMAGES/screen15.png" alt="screen15">
</p>

<h3 align="center">After:</h3>

<p align="center">
  <img src="IMAGES/screen16.png" alt="screen16">
</p>


### - Incorrect transaction count by store
The original store-level transaction count included cancelled transactions. I used COUNTIFS with the completed-status condition for each store.

<h3 align="center">Before:</h3>

<p align="center">
  <img src="IMAGES/screen17.png" alt="screen17">
</p>

<h3 align="center">After:</h3>

<p align="center">
  <img src="IMAGES/screen18.png" alt="screen18">
</p>

### - Incorrect revenue share formula
The original revenue-share formula did notlock the total revenue cell. I used an absolute reference to $B$23 so the denominator stays fixed when copied.

<h3 align="center">Before:</h3>

<p align="center">
  <img src="IMAGES/screen19.png" alt="screen19">
</p>

<h3 align="center">After:</h3>

<p align="center">
  <img src="IMAGES/screen20.png" alt="screen20">
</p>


## 3. Report worksheet: Sales and margin by category

<h3 align="center">Before:</h3>

<p align="center">
  <img src="IMAGES/screen27.png" alt="screen27">
</p>

<h3 align="center">After:</h3>

<p align="center">
  <img src="IMAGES/screen32.png" alt="screen32">
</p>


### - Incorrect category revenue and costs
I limited the category calculations to completed transactions and improved financial formatting. However, category costs and margins must be recalculated after correcting e-bike costs.

### - Incorrect margin denominator
Gross margin percentage must be calculated as (Revenue − Cost) / Revenue, not divided by cost.

<h3 align="center">Before:</h3>

<p align="center">
  <img src="IMAGES/screen21.png" alt="screen21">
</p>

<h3 align="center">After:</h3>

<p align="center">
  <img src="IMAGES/screen22.png" alt="screen22">
</p>

## 4. Report worksheet: Monthly sales

<h3 align="center">Before:</h3>

<p align="center">
  <img src="IMAGES/screen29.png" alt="screen29">
</p>

<h3 align="center">After:</h3>

<p align="center">
  <img src="IMAGES/screen30.png" alt="screen30">
</p>

### - Monthly results do not match the main KPI

The monthly pivot shows PLN 14,024,217.55 of completed revenue, while the main KPI shows PLN 13,693,594.05. The difference is PLN 330,623.50. I need to review the pivot source, refresh it and arrange months in chronological order.

<h1 align="center">Business Analysis: Original vs. Corrected Report</h1>

The original sales report presented very positive results for 2025. However, after reviewing the data and calculations, I found several errors that significantly changed the business conclusions.

## 1. Annual Revenue and Target Achievement

### Original conclusion: 

2025 was a record year, with PLN 15.1 million in revenue and 112% target achievement.

### Corrected findings:

Revenue: PLN 13.69 million
Annual sales target: PLN 15 million
Target achievement: 91.3%

### Business insight:

The company did not achieve its annual sales target. Revenue was approximately PLN 1.31 million below the target.

There is also no historical data to confirm that 2025 was a record year.

## 2. Gross Margin and Electric Bikes

### Original conclusion:

The company achieved an 82% gross margin, while electric bikes generated a margin above 600%. Based on these results, the previous analyst recommended doubling electric bike inventory in 2026.

### Corrected findings:

Original reported gross margin: 82%
Revised reported gross margin: 34.0%
Original reported electric bike margin: over 600%
Revised reported electric bike margin: 24.2%

### Business insight:

Two major errors affected the results:

The gross margin formula used cost instead of revenue as the denominator.
The VLOOKUP formula used an approximate match, assigning incorrect costs to electric bikes.

After correcting these errors, the overall gross margin decreased to 34.0%, while the electric bike margin decreased to 24.2%.

This completely changes the original assessment of electric bike profitability.

## 3. Store Performance

### Original conclusion:

Poznań was identified as the best-performing store, achieving 108% of its annual target.

Gdańsk was considered the weakest store, reaching only 91% of its target.

### Business Insight

The original report incorrectly identified the best and worst-performing stores.

The corrected analysis shows that:

Gdańsk achieved the highest percentage of its annual target (99.6%).
Warsaw Wola achieved the lowest percentage (85.1%).
Warsaw Mokotów generated the highest revenue (PLN 2.77 million).

## 4. Monthly Sales and December Performance

### Original conclusion:

December was identified as the weakest month, generating only PLN 360,000 in revenue.

Based on this result, the previous analyst recommended reducing the December 2026 marketing budget.

### Corrected findings:

According to the updated monthly sales table:

January: PLN 486,896
December: PLN 1,173,206
July: PLN 1,782,681

### Business Insight

The corrected monthly report presents a different picture of seasonal sales performance.

January recorded the lowest revenue, while July recorded the highest.

December performed significantly better than the original report suggested.


