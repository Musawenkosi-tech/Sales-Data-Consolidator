import pandas as pd 
#ensuring consistency in the procust namd and id across all files
product_map= {
'leather-belt-brn': 'LEATHER BELT' ,
'classic-tee-wht':'CLASSIC TEE - WHITE',
'classic-tee-blk':'CLASSIC TEE - BLACK',
'running-shorts':'RUNNING SHORTS',
'denim-jacket-blu':'DENIM JACKET',
'canvas-tote':'CANVAS TOTE BAG',
'fleece-hoodie-gry':'FLEECE HOODIE',
'wool-beanie-gry':'WOOL BEANIE',
# shop a
'CT-WHT-M':'CLASSIC TEE - WHITE',
'TOTE-NAT':'CANVAS TOTE BAG',
'CT-BLK-M':'CLASSIC TEE - BLACK',
'BELT-BRN':'LEATHER BELT',
'RS-BLK-M':'RUNNING SHORTS',
'DJ-BLU-L':'DENIM JACKET',
'FH-GRY-L':'FLEECE HOODIE',
'BEAN-GRY':'WOOL BEANIE',
#shop b
'APP-1080':'FLEECE HOODIE',
'APP-1001':'CLASSIC TEE - BLACK',
'ACC-3015':'LEATHER BELT',
'APP-1050':'RUNNING SHORTS',
'APP-2003':'DENIM JACKET',
'ACC-3010':'WOOL BEANIE',
'APP-1002':'CLASSIC TEE - WHITE',
'ACC-3001':'CANVAS TOTE BAG'

}
error_log =[]


#cleaning online store data

df_online = pd.read_csv("C:\\Users\\Musa_\\OneDrive - ADvTECH Ltd\\Documents\\sale_data_consolidator\\raw_data\\online_orders.csv")
df_online['Date_Time'] = pd.to_datetime(df_online['order_date'] + ' '+ df_online['order_time'], errors ='coerce')
broken_rows = df_online[df_online['Date_Time'].isna()]

if len(broken_rows) > 0:
    error_log.append({
        'File': 'Online Store',
        'Issue': 'Invalid date',
        'Specification': broken_rows['Date'].iloc[0] + ' ' + broken_rows['Time'].iloc[0]
    })

df_online = df_online.drop(columns=["order_date","order_time"])
df_online = df_online.drop_duplicates()
df_online = df_online.rename(columns = {'product_sku' : 'Product_Id','product_title':'Product_Name', 'quantity':'Quantity_Sold','price_usd':'Price','channel':'Store'})
df_online['Product'] = df_online['Product_Id'].map(product_map)
invalid_product = df_online[df_online['Product'].isna()]

if len(invalid_product) > 0:
    error_log.append({
        'File': 'Online Store ',
        'Issue': 'Invalid Product ID',
        'Specification': invalid_product['Product_Id'].iloc[0] 
    })
df_online = df_online.drop(columns=["Product_Name"]) 
df_online = df_online.drop_duplicates()

# cleaning store A data
df_store_a = pd.read_csv('C:\\Users\\Musa_\\OneDrive - ADvTECH Ltd\\Documents\\sale_data_consolidator\\raw_data\\store_a_pos_export.csv')
df_store_a['Date_Time']=pd.to_datetime(df_store_a['Date'] + ' ' + df_store_a['Time'],format='%d/%m/%Y %H:%M:%S', errors ='coerce')
broken_rows = df_store_a[df_store_a['Date_Time'].isna()]

if len(broken_rows) > 0:
    error_log.append({
        'File': 'Store A',
        'Issue': 'Invalid date',
        'Specification': broken_rows['Date'].iloc[0] + ' ' + broken_rows['Time'].iloc[0]
    })


df_store_a = df_store_a.drop(columns =['Date','Time'])
df_store_a = df_store_a.rename(columns = {'SKU' : 'Product_Id', 'ProductName':'Product_Name', 'QtySold':'Quantity_Sold','UnitPrice':'Price'})
df_store_a = df_store_a.drop_duplicates()
df_store_a['Product'] = df_store_a['Product_Id'].map(product_map)
invalid_product = df_store_a[df_store_a['Product'].isna()]

if len(invalid_product) > 0:
    error_log.append({
        'File': 'Store A',
        'Issue': 'Invalid Product ID',
        'Specification': invalid_product['Product_Id'].iloc[0] 
    })
    
df_store_a = df_store_a.drop(columns=['Product_Name']) 
df_store_a = df_store_a.drop_duplicates()

#clean store B data
df_store_b = pd.read_excel('C:\\Users\\Musa_\\OneDrive - ADvTECH Ltd\\Documents\\sale_data_consolidator\\raw_data\\store_b_export.xlsx')
df_store_b ['Date_Time']= pd.to_datetime(df_store_b['TransactionDate']+' '+df_store_b['Time'],  format='%Y-%m-%d %H:%M:%S', errors ='coerce')
broken_rows = df_store_b[df_store_b['Date_Time'].isna()]

if len(broken_rows) > 0:
    error_log.append({
        'File': 'Store B',
        'Issue': 'Invalid date',
        'Specification': broken_rows['TransactionDate'].iloc[0] + ' ' + broken_rows['Time'].iloc[0]
    })

df_store_b = df_store_b.drop(columns = ['TransactionDate','Time'])
df_store_b['Price ($)'] = df_store_b['Price ($)'].str.replace('$','',regex = False).astype(float)
df_store_b = df_store_b.rename(columns = {'Item Code' : 'Product_Id', 'Item Description':'Product_Name', 'Units':'Quantity_Sold','Price ($)':'Price','Location':'Store'})
df_store_b = df_store_b.drop_duplicates()
df_store_b['Product'] = df_store_b['Product_Id'].map(product_map)
invalid_product = df_store_b[df_store_b['Product'].isna()]

if len(invalid_product) > 0:
    error_log.append({
        'File': 'Store B',
        'Issue': 'Invalid Product ID',
        'Specification': invalid_product['Product_Id'].iloc[0] 
    })
df_store_b = df_store_b.drop(columns=['Product_Name']) 
df_store_b = df_store_b.drop_duplicates()

#combines file
Sales = pd.concat([df_store_a, df_store_b, df_online])
Sales = Sales.reset_index(drop=True)
Sales['Price'] = pd.to_numeric(Sales['Price'], errors='coerce')

#Data quality checks
Sales['Needs_Review'] = Sales['Quantity_Sold'].isna() | Sales['Price'].isna()
Sales['Revenue'] = Sales['Quantity_Sold'] * Sales['Price']
Sales.to_excel('C:\\Users\\Musa_\\OneDrive - ADvTECH Ltd\\Documents\\sale_data_consolidator\\raw_data\\Sales.xlsx')
print(Sales[Sales['Quantity_Sold'] < 0])

#Queries
#Returns
Sales['Is_Return'] = Sales['Quantity_Sold'] < 0 

#1 Total Revenue 
clean_sales = Sales[Sales['Needs_Review'] == False]
total_revenue = clean_sales['Revenue'].sum()
print(total_revenue)

#Revenue by product
product_revenue = clean_sales.groupby('Product')['Revenue'].sum()
print(product_revenue)

#Revenue by store
store_revenue = clean_sales.groupby('Store')['Revenue'].sum()
print(store_revenue)

#Units sold by product
units_sold = clean_sales.groupby('Product')['Quantity_Sold'].sum()
print(units_sold)

#top 3 Products by revenue 
top3_product = product_revenue.nlargest(3)
print(top3_product)

#Percentage count 
percentage_contributed = (product_revenue/total_revenue)*100
print(percentage_contributed.round(2))

#uncleaned data 
flagged_data = Sales[Sales['Needs_Review']==True]
print(flagged_data)

#flagged by products
flagged_products = len(flagged_data) 
print(flagged_products)

#flagged by product
flagged_by_product =flagged_data.groupby('Product').size()
print(flagged_by_product) 

#Returns
returns = clean_sales[clean_sales['Is_Return']==True]
returns_len =len(returns)
print(returns_len)

return_revenue = returns['Revenue'].sum()
print(return_revenue)

#Building an excel report
metrics_data ={'Metrics':["Total Revenue", 'Flagged Products', 'Returns Revenue', 'Return Items'] ,
               'Value': [total_revenue, flagged_products, return_revenue, returns_len]  }
df_metrics = pd.DataFrame(metrics_data)



df_issues = pd.DataFrame(error_log)
print(df_metrics)

with pd.ExcelWriter('C:\\Users\\Musa_\\OneDrive - ADvTECH Ltd\\Documents\\sale_data_consolidator\\raw_data\\Sales_Report.xlsx') as reports:
    df_issues.to_excel(reports, sheet_name='Data Issues Found', index=False)
    df_metrics.to_excel(reports, sheet_name ='summary', index = False)
    product_revenue.to_excel(reports, sheet_name='Revenue By Productt')
    store_revenue.to_excel(reports, sheet_name="Revenue by Store")
    units_sold.to_excel(reports, sheet_name="Units Sold")
    top3_product.to_excel(reports, sheet_name="Top 3 Products")
    percentage_contributed.to_excel(reports, sheet_name="Pct of Revenue")
    flagged_data.to_excel(reports, sheet_name="Flagged Rows", index=False)
    returns.to_excel(reports, sheet_name="Returns", index=False)
    
