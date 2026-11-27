

# Retail Sales and Inventory Analysis 

## Project Overview

This project analyses retail sales, profitability, customer purchasing behaviour and inventory performance across European markets between April and June 2025.

Seven relational datasets were imported, cleaned and transformed using Power Query before being integrated into a relational data model in Power Pivot. DAX measures and calculated columns were developed to support commercial analysis across three interactive Excel dashboards.

The analysis focuses on understanding revenue and profitability drivers, identifying customer purchasing patterns and evaluating inventory distribution to support commercial and operational decision-making.

## Project Objectives

- Evaluate sales performance, revenue trends and profitability across different products and sales channels.
- Identify differences in customer spending, purchasing frequency and geographical performance.
- Examine the relationship between discount status and purchasing behaviour.
- Assess inventory distribution, stock value and potential low-stock risks.
- Translate analytical findings into practical business recommendations.

## Project Deliverables

- Three interactive Excel dashboards
- 16 analytical charts
- 18 dynamic KPI cards
- Relational data model connecting seven datasets
- DAX measures and calculated columns
- Interactive slicers for filtered analysis
- Executive summary containing key findings, business recommendations and data limitations

## Tools and Technical Skills

| Tool | Application |
|---|---|
| Microsoft Excel | Data analysis, reporting and dashboard development |
| Power Query | Data extraction, cleaning, transformation and validation |
| Power Pivot | Relational data modelling and relationship management |
| DAX | Calculated columns, measures and dynamic KPI calculations |
| PivotTables | Data aggregation and multidimensional analysis |
| PivotCharts | Data visualisation and performance reporting |
| Slicers | Interactive filtering across dashboards |


## Dataset Overview

The analysis uses seven related CSV datasets containing retail transactions, customer information, product details, promotional campaigns, sales channels and inventory records.

The sales data covers April to June 2025 across six European markets: France, Germany, Italy, the Netherlands, Portugal and Spain.

| Dataset | Records | Description |
|---|---:|---|
| Customers | 1,000 | Customer demographics, age groups and geographical information |
| Products | 500 | Product details, categories, selling prices and cost prices |
| Sales | 905 | Order-level transactions, customer IDs, sales channels and discount status |
| Sales Items | 2,253 | Product-level transactions, quantities purchased and item revenue |
| Stock | 1,000 | Product stock quantities across France and Germany |
| Campaigns | 7 | Promotional campaigns, discount types, values and campaign periods |
| Channels | 2 | App Mobile and E-commerce sales channels |

The separation of order-level and product-level data allowed sales performance to be analysed at both transaction and product level.

Inventory analysis was restricted to France and Germany, reflecting the geographical coverage of the stock dataset.

### Data Source

- **Dataset:** Multitable Ecommerce European Fashion
- **Author:** Joyce Mara
- **Platform:** Kaggle
- **Source:** [Original Dataset](https://www.kaggle.com/datasets/joycemara/european-fashion-store-multitable-dataset)

The original dataset was used as the basis for data cleaning, relational modelling, commercial analysis and interactive dashboard development in Excel.

[View Original CSV Files](Raw_Data/)


## Data Cleaning and Validation

The seven CSV datasets were imported into Excel using Power Query and individually reviewed to assess data quality, consistency and suitability for analysis.

### Data Preparation

- Removed unnecessary blank rows from the imported datasets.
- Assigned appropriate data types to numerical, categorical and date fields.
- Reviewed column quality, distribution and profiling to identify potential data quality issues.
- Standardised data types across related tables to support relational data modelling.
- Loaded the prepared datasets into the Excel Data Model.

### Data Quality Checks

| Validation Check | Purpose |
|---|---|
| Duplicate records | Checked for duplicated identifiers and records that could affect relationships and calculations. |
| Missing values | Reviewed null and blank values, particularly within key identifier fields. |
| Data types | Ensured numerical values, identifiers and dates were stored in suitable formats. |
| Primary and foreign keys | Reviewed identifiers used to establish relationships between datasets. |
| Campaign dates | Checked that campaign start dates preceded their corresponding end dates. |
| Product pricing | Reviewed selling prices and cost prices to identify potential inconsistencies. |
| Discount values | Reviewed discount values in relation to their recorded discount types. |
| Sales channel consistency | Validated that sales channels matched between the Sales and Sales Items tables. |

### Data Quality Observations

- Inventory records were available for France and Germany only, whereas sales data covered six European markets.
- The reporting period contained incomplete months, which was considered when interpreting monthly sales trends.
- Campaign-level performance could not be directly attributed to individual transactions using the established relationships.

These checks helped establish a reliable foundation for relational data modelling, DAX calculations and dashboard development.

### Power Query Data Profiling

![Power Query Data Validation](Dashboard_Screenshots/Power_Query_Data_Validation.png)

Column profiling was performed across the entire sales dataset. All 905 sales identifiers were unique, with no errors or missing values across the displayed fields.


## Relational Data Modelling

Following data preparation in Power Query, the seven datasets were loaded into Power Pivot and connected through six one-to-many relationships.

The model separates order-level transactions, product-level sales and inventory records from supporting customer, product and sales channel information.

### Table Relationships

| Lookup Table (1) | Related Table (*) | Relationship Key |
|---|---|---|
| Customers | Sales | customer_id |
| Sales | Sales Items | sale_id |
| Products | Sales Items | product_id |
| Products | Stock | product_id |
| Channels | Sales | channel |
| Channels | Campaigns | channel |

### Data Model Diagram

![Power Pivot Data Model](Dashboard_Screenshots/Data_Model.png)

### Modelling Decisions

- Maintained separate order-level and product-level sales tables to preserve their different levels of granularity.
- Used the Products table as a shared lookup table for product sales and inventory analysis.
- Established one-to-many relationships to support consistent aggregation and interactive filtering.
- Used product-level revenue measures when analysing individual products and categories, preventing incorrect revenue totals caused by filter direction.
- Retained the Campaigns table for promotional context. However, individual transactions could not be directly attributed to specific campaigns through the established relationships.

The relational model supported DAX calculations, dynamic KPIs and interactive reporting across all three dashboards without requiring the datasets to be combined into a single flat table.


## DAX Measures and Calculated Columns

DAX measures were developed in Power Pivot to calculate commercial KPIs and support dynamic analysis across the three dashboards. Measures respond to the relevant slicer selections, allowing performance to be evaluated across different customer groups, product categories, countries and sales channels.

### Sales and Profitability

**Total Revenue**

```dax
Total Revenue :=
SUM('sales'[total_amount])
```

**Total Cost**

```dax
Total Cost :=
SUMX(
    'salesitems',
    'salesitems'[quantity] *
    RELATED('products'[cost_price])
)
```

The SUMX and RELATED functions were used to calculate the cost of goods sold at transaction-line level by retrieving the corresponding product cost from the Products table.

**Gross Profit Margin**

```dax
Gross Profit Margin :=
DIVIDE([Gross Profit], [Total Revenue], 0)
```

### Customer and Product Performance

**Repeat Customers**

```dax
Repeat Customers :=
COUNTROWS(
    FILTER(
        VALUES('sales'[customer_id]),
        CALCULATE(COUNTROWS('sales')) > 1
    )
) + 0
```

This measure identifies customers who placed more than one order within the selected reporting period.

**Repeat Purchase Rate**

```dax
Repeat Purchase Rate :=
DIVIDE(
    [Repeat Customers],
    [Total Purchasing Customers],
    0
)
```

**Average Customer Spend**

```dax
Average Customer Spend :=
DIVIDE(
    [Total Revenue],
    [Total Purchasing Customers],
    0
)
```

### Inventory Management

**Total Inventory Value**

```dax
Total Inventory Value :=
SUMX(
    'stock',
    'stock'[stock_quantity] *
    RELATED('products'[cost_price])
)
```

Inventory was valued using product cost prices rather than retail selling prices.

**Low Stock Products**

```dax
Low Stock Products :=
COUNTROWS(
    FILTER(
        VALUES('stock'[product_id]),
        [Total Stock Units] > 0 &&
        [Total Stock Units] <= 10
    )
) + 0
```

This measure identifies products with between 1 and 10 units of stock within the selected filters. The threshold was introduced for analytical purposes rather than taken from an existing replenishment policy.

### Calculated Columns

A calculated column was created to convert numerical discount indicators into meaningful categories for reporting.

```dax
=IF([discounted]=1,"Discounted","Non-discounted")
```

### DAX Techniques Applied

- Iterator functions: SUMX
- Relationship-based calculations: RELATED
- Filter context modification: CALCULATE
- Conditional filtering: FILTER
- Unique value identification: VALUES and DISTINCTCOUNT
- Safe division: DIVIDE
- Conditional logic: IF
- Measure referencing and dynamic aggregation
## Dashboard 1: Sales & Profitability

### Business Questions

- How does revenue change over time?
- How does gross profit change over time?
- Which sales channel contributes the most revenue?
- Which product categories generate the highest revenue?
- Which product categories achieve the highest gross profit margins?
- Which ten products generate the most revenue?

### Dashboard Overview

![Sales and Profitability Dashboard](Dashboard_Screenshots/Sales_and_Profitability.png)

<details>
<summary>View detailed dashboard screenshots</summary>

### Revenue and Profitability

![Revenue and Profitability](Dashboard_Screenshots/Sales_Closeup_1.png)

### Product Performance

![Product Performance](Dashboard_Screenshots/Sales_Closeup_2.png)

</details>


The dashboard includes interactive Country and Channel slicers, allowing sales and profitability to be assessed across different markets and sales channels.

### Key Performance Indicators

| KPI | Result |
|---|---:|
| Total Revenue | €324,236.66 |
| Gross Profit | €141,153.29 |
| Gross Profit Margin | 43.53% |
| Total Orders | 905 |
| Average Order Value | €358.27 |
| Total Units Sold | 6,715 |

### Key Findings

- May recorded the highest monthly revenue at €141,922.21, compared with €133,392.44 in April.
- E-commerce generated 52.95% of total revenue, while App Mobile contributed 47.05%, indicating a relatively balanced contribution across both sales channels.
- Shoes generated the highest revenue, whereas pants recorded the highest gross profit margin at 44.70%.
- Sleepwear recorded the lowest gross profit margin at 41.75%, despite generating more revenue than pants.
- Relaxed Ribbed Trousers was the highest-revenue individual product, generating €2,379.30.
- Both revenue and gross profit were lower in June. However, June contains partial-month data, limiting direct comparisons with previous months.

### Business Recommendations

**Product profitability**

Although shoes generated the most revenue, pants achieved the highest gross profit margin. The business could explore increasing the visibility of pants through product placement and targeted marketing while monitoring whether higher sales volumes maintain the existing profit margin.

**Profit margin improvement**

Review the selling prices, product costs and discount activity within the sleepwear category to understand why its gross profit margin is lower than other categories.

**Sales channel performance**

Both sales channels contribute substantially to overall revenue. Before allocating additional marketing expenditure to E-commerce, compare the profitability and operating costs of each channel to determine which provides better commercial returns.

**Monthly performance monitoring**

Compare revenue and gross profit over equivalent reporting periods before concluding changes in monthly performance. Daily average revenue could provide a more meaningful comparison when reporting months are incomplete.


## Dashboard 2: Customer & Product Performance

### Business Questions

- Which countries generate the most revenue?
- Which customer age groups contribute the most revenue?
- Which countries have the highest average order value?
- What proportion of customers make repeat purchases compared with one-time purchases?
- Which product categories have the highest sales volume?
- How does sales performance differ between discounted and non-discounted orders?

### Dashboard Overview

![Customer and Product Performance Dashboard](Dashboard_Screenshots/Customer_and_Product.png)

<details>
<summary>View detailed dashboard screenshots</summary>

### Customer Performance

![Customer Performance](Dashboard_Screenshots/Customer_Closeup_1.png)

### Product and Purchasing Behaviour

![Product and Purchasing Behaviour](Dashboard_Screenshots/Customer_Closeup_2.png)

</details>

The dashboard includes Country, Channel and Age Group slicers, allowing customer purchasing behaviour to be analysed across different market segments.

### Key Performance Indicators

| KPI | Result |
|---|---:|
| Total Purchasing Customers | 580 |
| Repeat Customers | 239 |
| One-time Customers | 341 |
| Repeat Purchase Rate | 41.21% |
| Average Customer Spend | €559.03 |
| Average Order Value | €358.27 |

### Key Findings

- Germany generated the highest revenue at €74,590.69, followed by France at €72,300.66.
- Portugal generated the lowest total revenue but recorded the highest average order value at €374.14.
- Customers aged 26–35 contributed the most revenue, closely followed by those aged 36–45.
- Of the 580 purchasing customers, 239 placed more than one order during the reporting period.
- Dresses recorded the highest sales volume at 1,451 units, while shoes generated the highest revenue. This highlights the difference between sales volume and monetary performance.

### Discount Performance Analysis

| Metric | Non-discounted | Discounted |
|---|---:|---:|
| Revenue | €300,663.83 | €23,572.83 |
| Average Order Value | €368.46 | €264.86 |
| Total Orders | 816 | 89 |

Non-discounted orders accounted for 90.17% of total orders and generated a higher average order value than discounted orders.

However, these findings alone do not establish whether discounts were ineffective. Product selection, customer demographics, profit margins and promotional costs should also be considered when evaluating discount performance.

### Business Recommendations

**Customer retention**

Of the 580 purchasing customers, 341 bought only once during the reporting period. Test a follow-up offer with a group of these customers and compare their repeat purchase rate and profitability with a group that receives no offer.

**Market expansion**

Portugal recorded the highest average order value despite generating the lowest total revenue. Investigate customer acquisition costs, purchasing frequency and the size of the existing customer base before increasing marketing expenditure in this market.

**Discount effectiveness**

Discounted orders had a lower average order value than non-discounted orders. Examine which products were discounted and compare their gross profit margins before deciding whether existing promotional strategies should be continued or adjusted.

**Product performance**

Dresses achieved the highest sales volume, while shoes generated the most revenue. Review product pricing, margins and purchasing patterns across both categories to understand which products offer the strongest commercial returns.

## Dashboard 3: Inventory Management

### Business Questions

- Which product categories hold the most stock?
- Which product categories have the highest inventory value?
- How is inventory distributed between France and Germany?
- Which product categories contain the most low-stock products?

### Dashboard Overview

![Inventory Management Dashboard](Dashboard_Screenshots/Inventory_Management.png)

<details>
<summary>View detailed dashboard screenshots</summary>

### Stock Quantity and Inventory Value

![Stock Quantity and Inventory Value](Dashboard_Screenshots/Inventory_Closeup_1.png)

### Geographical Distribution and Low Stock

![Geographical Distribution and Low Stock](Dashboard_Screenshots/Inventory_Closeup_2.png)

</details>

The dashboard includes Country and Product Category slicers, allowing inventory levels, stock value and potential stock risks to be assessed across different product categories and locations.

### Key Performance Indicators

| KPI | Result |
|---|---:|
| Total Stock Units | 24,636 |
| Total Inventory Value | €676,801.80 |
| Products in Stock | 500 |
| Average Stock per Product | 49.27 |
| Low Stock Products | 50 |
| Out-of-Stock Products | 0 |

### Key Findings

- France accounted for 97.97% of recorded inventory, holding 24,136 units compared with Germany's 500 units.
- Dresses held the highest stock quantity at 5,487 units and the highest inventory value at approximately €148,196.
- Pants held the lowest stock quantity at 3,920 units and the lowest inventory value at approximately €107,529.
- Of the 500 recorded products, 50 (10%) had a combined stock quantity of between 1 and 10 units across France and Germany.
- T-shirts contained the highest number of low-stock products (14), followed by dresses (12) and sleepwear (10).
- No recorded products were completely out of stock across both countries combined. However, this does not rule out stock shortages within individual markets.

### Inventory Distribution

| Country | Stock Units | Share of Inventory |
|---|---:|---:|
| France | 24,136 | 97.97% |
| Germany | 500 | 2.03% |
| Total | 24,636 | 100% |

### Business Recommendations

**Geographical inventory distribution**

Germany generated the highest sales revenue but held only 2.03% of recorded inventory. The business should first verify the accuracy and completeness of Germany's stock records. If confirmed, local sales demand and stock availability should be compared before considering additional stock allocation.

**Low-stock monitoring**

T-shirts accounted for 14 of the 50 low-stock products. Review the sales frequency, current demand, and supplier lead times for these products to determine whether replenishment should be prioritised.

**Inventory investment**

Dresses represented the highest inventory value and achieved the highest sales volume. Monitor stock turnover and purchasing patterns to ensure that continued investment in this category is supported by customer demand.

**Replenishment planning**

Introduce product-specific replenishment thresholds based on historical demand, supplier lead times and stock availability rather than applying a fixed threshold of 10 units to every product.

### Inventory Analysis Scope

Inventory records were available for France and Germany only. The 1–10 unit low-stock threshold was introduced for analysis and does not reflect an established business replenishment policy.

Inventory value was calculated using product cost prices rather than retail selling prices.

## Data Limitations and Analytical Assumptions

- **Reporting period:** The sales dataset covers April to June 2025, with incomplete reporting months. Monthly totals should therefore be compared with caution.
- **Inventory coverage:** Stock records are limited to France and Germany, whereas sales data covers six European markets.
- **Low-stock threshold:** The threshold of 1–10 units was selected for analytical purposes. Actual replenishment decisions would require demand forecasts and supplier lead times.
- **Customer retention:** Repeat purchasing was measured within the available reporting period rather than across the customer's entire purchasing history.
- **Campaign attribution:** Individual transactions could not be directly attributed to specific promotional campaigns through the established data model.
- **Discount analysis:** Differences between discounted and non-discounted orders indicate purchasing patterns but do not establish causation.
- **Currency:** Monetary values are presented in euros for reporting purposes. The original dataset currency has not been independently verified.

## Interactive Excel Workbook

[Download the Retail Analysis Excel Workbook](Retail_Analysis.xlsx)

The workbook contains:

- Executive Summary with key findings and business recommendations
- Three interactive dashboards
- Supporting PivotTables and analytical worksheets
- Power Query transformations
- Power Pivot relational data model
- DAX measures and calculated columns

### How to Use the Workbook

1. Download and open the workbook using Microsoft Excel for Windows with Power Pivot support.
2. Navigate to the Executive Summary for an overview of the findings.
3. Select the relevant dashboard.
4. Use the slicers to explore performance across different customer segments, sales channels, countries and product categories.
5. Clear the slicer selections to return to the overall results.

The workbook is best viewed in desktop Excel to retain full Data Model and interactive dashboard functionality.




