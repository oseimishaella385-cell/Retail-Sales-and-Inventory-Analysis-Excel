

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


