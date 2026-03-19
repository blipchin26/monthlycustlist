import pandas as pd

# USER SETTINGS
input_file = "S:\Approach Records 1993-2026 XLS\\all records4.xlsx"
output_file = "S:\Approach Records 1993-2026 XLS\customer_analysis.xlsx"

threshold = 350

date_start = "01/01/2021"
date_end = "01/31/2026"

date_start = pd.to_datetime(date_start)
date_end = pd.to_datetime(date_end)

df = pd.read_excel(input_file)

df['ORDER_DATE'] = pd.to_datetime(df['ORDER_DATE'])

df_range = df[(df['ORDER_DATE'] >= date_start) & (df['ORDER_DATE'] <= date_end)].copy()

# 1. REPEAT CUSTOMERS
order_counts = df_range.groupby("CUST_NO")["ORDER_NO"].count().reset_index()
repeat_customers = order_counts[order_counts["ORDER_NO"] > 1]\
                   .rename(columns={"ORDER_NO": "OrderCount"})

repeat_customers = repeat_customers.merge(
    df_range[['CUST_NO', 'CUST_NAME', 'EMAIL']].drop_duplicates(),
    on="CUST_NO",
    how="left"
)

# Create a list of all order dates per customer
date_item_pairs = (
    df_range.groupby("CUST_NO")
      .apply(lambda g: "; ".join(
            f"{d.strftime('%Y-%m-%d')}: {i}"
            for d, i in zip(g["ORDER_DATE"], g["ITEM_DESC"])
      ))
      .reset_index()
      .rename(columns={0: "DATE_ITEM_PAIRS"})
)

repeat_customers = repeat_customers.merge(date_item_pairs, on="CUST_NO", how="left")

repeat_customers = repeat_customers.sort_values("OrderCount", ascending=False)


# 2. SEASONAL CUSTOMERS
df_range['Month'] = df_range['ORDER_DATE'].dt.month
df_range['Year'] = df_range['ORDER_DATE'].dt.year

seasonality = df_range.groupby(["CUST_NO", "Month"])["ORDER_NO"]\
                .count()\
                .reset_index()\
                .rename(columns={"ORDER_NO": "OrderCount"})

month_years = df_range.groupby(["CUST_NO", "Month"])["Year"].nunique().reset_index()
seasonal_months = month_years[month_years["Year"] >= 2]

strongest_months = (
    seasonal_months
    .sort_values(["CUST_NO", "Year"], ascending=[True, False])
    .groupby("CUST_NO")
    .head(1)  # keeps only the top month per customer
)

strongest_months = strongest_months.merge(
    df_range[['CUST_NO','CUST_NAME','EMAIL']].drop_duplicates(),
    on="CUST_NO",
    how="left"
)

order_sums = (
    df_range.groupby(["CUST_NO", "Month", "ORDER_NO", "ORDER_DATE"])
            .agg({
                "ITEM_DESC": lambda x: ", ".join(str(i) for i in x if pd.notna(i)),  # skip NaNs
                "PRICE": "sum"
            })
            .reset_index()
)

order_sums = order_sums[order_sums["PRICE"] >= threshold]

date_item_pairs_seasonal = (
    order_sums.groupby(["CUST_NO", "Month"])
              .apply(lambda g: "; ".join(
                  f"{d.strftime('%Y-%m-%d')}: {i}, {p:.2f}"
                  for d, i, p in zip(g["ORDER_DATE"], g["ITEM_DESC"], g["PRICE"])
              ))
              .reset_index()
              .rename(columns={0: "DATE_ITEM_PAIRS"})
)

consistent_seasonal = strongest_months.merge(
    date_item_pairs_seasonal, 
    on=["CUST_NO", "Month"], 
    how="left"
)

# EXPORT TO EXCEL
with pd.ExcelWriter(output_file, engine="openpyxl") as writer:
    repeat_customers.to_excel(writer, sheet_name="Repeat_Customers", index=False)
    consistent_seasonal.to_excel(writer, sheet_name="Seasonal_Customers", index=False)
    df_range.to_excel(writer, sheet_name="Filtered_Data", index=False)

print(f"Customer analysis saved to: {output_file}")
