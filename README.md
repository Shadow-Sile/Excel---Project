# -> Bike Sales Analysis — Data Cleaning, Pivot Tables & Dashboard in Excel

Project made as a data analysis practice by a 18 year old student in the process of becoming a **Data Analyst**. Starting from a raw dataset of bike buyers, the project goes through a complete **data cleaning process**, applies Excel functions like `VLOOKUP` and conditionals `IF`, building **Pivot Tables** to find patterns, and ends with an interactive **Dashboard** with charts and KPIs.

---

## -> Dataset

The original file (`bike_buyers_RawData`) contains **1,000 records** of customers and if they purchased a bike or not, with the following columns:

| Column | Description |
|--------|-------------|
| `ID` | Unique customer identifier |
| `Marital Status` | M (Married) or S (Single) — raw format |
| `Gender` | M (Male) or F (Female) — raw format |
| `Income` | Annual income in dollars |
| `Children` | Number of children |
| `Education` | Education level (Bachelors, Partial College…) |
| `Occupation` | Job type (Professional, Clerical, Manual…) |
| `Home Owner` | Whether the customer owns a home (Yes/No) |
| `Cars` | Number of cars owned |
| `Commute Distance` | Distance to work (0-1 Miles, 1-2 Miles…) |
| `Region` | Geographic region (Europe, Pacific, North America) |
| `Age` | Customer age |
| `Purchased Bike` | Target variable — Yes or No |

---

## -> Workbook Structure

The file is organized across **6 sheets**, each one representing a different phase of the project:

| Sheet | Purpose |
|-------|---------|
| `bike_buyers_RawData` | Original, untouched data |
| `WorkingSheet` | Cleaned and enriched version of the data |
| `CustomerLookup` | VLOOKUP tool to search individual customers by ID |
| `PivotTable` | Pivot tables with aggregations and cross-analysis |
| `Dashboard` | Visual dashboard with charts and KPIs |
| `FinalAnalize` | Written conclusions and business information |

---

## -> Phase 1 — Data Cleaning (`WorkingSheet`)

The raw data is copied to a working sheet to keep the original data untouched. Then several cleaning and better steps are applied:

### Standardizing text values
The raw dataset uses abbreviations that are hard to read. These are replaced with full, clear labels:
- `M` / `S` in *Marital Status* → `Married` / `Single`
- `M` / `F` in *Gender* → `Male` / `Female`

This makes the data more readable and avoids confusion in Pivot Tables and charts.

### Creating the Age Brackets column
A new column called `Age Brackets` is added to group customers into three age categories using a **nested IF formula**:

```excel
=IF(L2 < 31, "Adolescent", IF(L2 < 55, "Middle Age", "Older"))
```

This transforms a continuous numerical column into a categorical one, which is much more useful for analysis and segmentation.

Also using other functions like TRIM, CONCAT, PROPER, SUSBTITUTION & TEXT TO COLUMN, to finally clean well all the raw data

### Result
The `WorkingSheet` ends up with **1,000 clean records** and **14 columns**, ready for analysis.

---

## -> Phase 2 — Customer Lookup (`CustomerLookup`)

A small lookup tool is built using **VLOOKUP** to search for any customer by their ID and automatically display their key information: gender, age, age bracket, region, income and whether they purchased a bike.

```excel
=VLOOKUP(D2, WorkingSheet!A:N, 3, 0)
```

This simulates a real use case where a business analyst needs to quickly pull up a specific customer's profile without scrolling through a thousand rows.

---

## -> Phase 3 — Pivot Tables (`PivotTable`)

Three Pivot Tables are built on top of the cleaned data to answer key business questions:

### Average income by gender and purchase decision
Compares the average income of customers who bought a bike vs those who didn't, filtering by gender. The results show that buyers tend to have a higher income than non-buyers in both genders, with males who purchased averaging around **$60,124** compared to **$56,208** for those who didn't.

### Purchases by commute distance
Counts how many customers bought or didn't buy a bike across each commute distance range. Customers living **0–1 mile** from work are the most likely to buy (200 purchases), while those commuting more than 10 miles are the least likely (only 33 purchases).

### Purchases by age bracket
Filters the purchase behavior across the three age groups. The **Middle Age** group dominates with 388 purchases out of 481 total, while Adolescents and Older customers buy significantly less.

---

## -> Phase 4 — Dashboard (`Dashboard`)

An interactive dashboard called **Bike Sales Dashboard** is built using the Pivot Tables as data sources. It includes:

- **Charts** visualizing the three main analyses (income vs purchase, commute distance, age bracket)
- **Slicers** to filter the entire dashboard dynamically by region, marital status, and number of children
- **KPIs** showing key metrics at a glance

The dashboard is designed so that any non-technical user can interact with it and explore the data without any SQL or Excel knowledge.

---

## -> Phase 5 — Final Insights (`FinalAnalize`)

After the analysis, a conclusions sheet summarizes the main findings in plain language:

1. **Who buys the most?** Single people buy slightly more than married people (250 vs 231). The difference between men and women is minimal.

2. **How far do buyers live?** Customers within 0–1 mile buy the most. Sales drop significantly beyond 5 miles — people who commute long distances are much less likely to buy a bike.

3. **How old is the typical buyer?** Middle-aged customers clearly dominate (388 out of 481 total purchases). Teens and older adults buy much less.

4. **Which region performs best?** The Pacific region has the best conversion rate — more sales than non-sales (113 vs 79). North America has the worst conversion rate.

---

## -> Techniques Used

- Data copying to a working sheet to protect the original data
- Text standardization using Find & Replace, TRIM, PROPER, CONCAT, etc.
- Nested `IF` formula for age bracket segmentation
- `VLOOKUP` for individual customer lookup
- Pivot Tables for multi-dimensional aggregation and cross-analysis
- Dynamic Dashboard with slicers and connected charts
- KPIs for quick business insight at a glance
- Written conclusions translating data findings into actionable insights

---

## -> Technologies Used

- **Microsoft Excel**
- Dataset in **XLSX** format

---
