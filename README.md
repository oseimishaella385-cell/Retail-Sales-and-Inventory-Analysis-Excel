

# Retail Sales and Inventory Analysis | Advanced Excel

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


