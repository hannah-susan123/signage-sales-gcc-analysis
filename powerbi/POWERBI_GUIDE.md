# Power BI dashboard guide (about 30 minutes)

Uses the 4 CSVs in this folder. All sales data is synthetic sample data for a fictional company.

## 1. Load the data
1. Open Power BI Desktop, then **Home > Get data > Text/CSV**.
2. Load `fact_orders.csv`, `dim_client.csv`, `dim_product.csv` and `dim_date.csv`.
3. In Power Query, check the types: `order_date` and `date` = Date, `order_value_aed` = Decimal number. Click **Close & Apply**.

## 2. Relationships (Model view)
Drag these fields to connect them (all are many-to-one, single direction):
- `fact_orders[client_id]` → `dim_client[client_id]`
- `fact_orders[product_id]` → `dim_product[product_id]`
- `fact_orders[order_date]` → `dim_date[date]`

Then right-click `dim_date` and choose **Mark as date table** (column `date`).
In `dim_date`, select `month_name` and choose **Sort by column > month_num**.

## 3. Measures
Select `fact_orders`, click **New measure**, and paste each one:

```DAX
Total Revenue = SUM ( fact_orders[order_value_aed] )

Orders = COUNTROWS ( fact_orders )

Avg Order Value = DIVIDE ( [Total Revenue], [Orders] )

Active Clients = DISTINCTCOUNT ( fact_orders[client_id] )

Repeat Client Rate =
VAR ClientsWithOrders =
    ADDCOLUMNS ( VALUES ( fact_orders[client_id] ), "@n", CALCULATE ( COUNTROWS ( fact_orders ) ) )
RETURN DIVIDE ( COUNTROWS ( FILTER ( ClientsWithOrders, [@n] > 1 ) ), COUNTROWS ( ClientsWithOrders ) )

Repeat Revenue % =
DIVIDE ( CALCULATE ( [Total Revenue], fact_orders[repeat_client] = "Yes" ), [Total Revenue] )

Revenue PY = CALCULATE ( [Total Revenue], SAMEPERIODLASTYEAR ( dim_date[date] ) )

Revenue YoY % = DIVIDE ( [Total Revenue] - [Revenue PY], [Revenue PY] )

Revenue Share % =
DIVIDE ( [Total Revenue], CALCULATE ( [Total Revenue], ALLSELECTED ( fact_orders ) ) )
```
Format `Repeat Client Rate`, `Repeat Revenue %`, `Revenue YoY %` and `Revenue Share %` as Percentage. Format the AED measures as whole numbers with a thousands separator.

## 4. Page 1: Sales Overview
| Visual | Fields |
|---|---|
| 4 Cards | Total Revenue, Orders, Avg Order Value, Revenue YoY % |
| Line chart | X: `dim_date[year_month]`, Y: Total Revenue |
| Clustered bar | Y: `dim_product[product_type]`, X: Total Revenue |
| Clustered bar | Y: `dim_client[industry]`, X: Total Revenue |
| Donut | Legend: `dim_client[emirate]`, Values: Total Revenue |
| Slicers | `dim_date[year]`, `fact_orders[sales_rep]`, `dim_client[emirate]` |

## 5. Page 2: Customer Segments
| Visual | Fields |
|---|---|
| 3 Cards | Active Clients, Repeat Client Rate, Repeat Revenue % |
| Clustered bar | Y: `dim_client[segment]`, X: Active Clients |
| Clustered bar | Y: `dim_client[segment]`, X: Revenue Share % |
| Table | `dim_client[client]`, `segment`, `recency_days`, `frequency`, Total Revenue (sort by revenue, descending) |
| Clustered column | X: `fact_orders[lead_source]`, Y: Total Revenue |
| Slicer | `dim_client[industry]` |

Add a text box on both pages: *"Sample data: fictional company."* Then save the file as `Signline_Dashboard.pbix`.

Segment rules (RFM scores 1 to 5, computed in `scripts/build_all.py`): Champions R≥4, F≥4, M≥4; Loyal F≥4, R≥3; New/Promising R≥4, F≤2; At Risk R≤2, F≥3; Hibernating R≤2; everyone else is Needs Attention.
