import pandas as pd
import numpy as np
import os

def run_pipeline():
    print("🚀 Starting Automated Data Pipeline...")
    
    # Load Data
    url = 'https://raw.githubusercontent.com/garvitp2006-cloud/apexplanet-data-analytics-task-3/main/cleaned_superstore_sales.csv'
    df = pd.read_csv(url)
    
    print("🧹 Cleaning data and parsing dates...")
    df['Order Date'] = pd.to_datetime(df['Order Date'])
    df['Ship Date'] = pd.to_datetime(df['Ship Date'])
    
    print("📊 Calculating Executive Key KPIs...")
    total_sales = df['Sales'].sum()
    total_orders = df['Order ID'].nunique()
    avg_order_value = total_sales / total_orders
    
    # Grouped Summary Tables
    category_summary = df.groupby('Category')['Sales'].sum().reset_index()
    region_summary = df.groupby('Region')['Sales'].sum().reset_index()
    
    # Exporting everything to a multi-sheet Excel utility
    output_file = 'final_sales_report.xlsx'
    with pd.ExcelWriter(output_file, engine='openpyxl') as writer:
        df.to_sheet = df.to_excel(writer, sheet_name='Cleaned_Data', index=False)
        category_summary.to_excel(writer, sheet_name='Category_KPIs', index=False)
        region_summary.to_excel(writer, sheet_name='Regional_KPIs', index=False)
        
        # Meta sheet for KPIs
        kpi_df = pd.DataFrame({
            'Metric': ['Total Sales', 'Total Orders', 'Average Order Value'],
            'Value': [f"${total_sales:,.2f}", total_orders, f"${avg_order_value:,.2f}"]
        })
        kpi_df.to_excel(writer, sheet_name='Executive_Metrics', index=False)

    print(f"✅ Excel Report generated successfully as '{output_file}'!")

if __name__ == '__main__':
    run_pipeline()
