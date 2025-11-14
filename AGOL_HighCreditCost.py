from arcgis.gis import GIS
import pandas as pd
from datetime import datetime

PORTAL_URL = "https://pw-gis.maps.arcgis.com/"
USERNAME = "PW_GISDev"
PASSWORD = "cPvXpmJusRvVPF_2GC.x"

CREDIT_TO_USD = 0.12
now = datetime.now()
timestamp = now.strftime('%Y%m%d%H%M')
OUTPUT_EXCEL = fr"Z:\Shared\Technology Division\DATA SERVICES\15_Enterprise Development\Credit Analysis\HighCreditUse_{timestamp}.xlsx"

def get_last_viewed(item):
    # You can comment this out for MAX speed (makes an API call per item)
    try:
        usage_stats = item.usage()
        if usage_stats:
            if isinstance(usage_stats, dict) and 'lastViewed' in usage_stats:
                raw = usage_stats['lastViewed']
                return datetime.strptime(raw[:19], "%Y-%m-%dT%H:%M:%S")
            elif isinstance(usage_stats, list):
                for stat in usage_stats:
                    if 'lastViewed' in stat:
                        raw = stat['lastViewed']
                        return datetime.strptime(raw[:19], "%Y-%m-%dT%H:%M:%S")
    except Exception:
        pass
    # fallback: use "modified" field if present
    try:
        modified = getattr(item, 'modified', None)
        if modified:
            return datetime.fromtimestamp(int(modified) / 1000)
    except Exception:
        pass
    return None

def get_created(item):
    try:
        ts = getattr(item, 'created', None)
        if ts:
            return datetime.fromtimestamp(ts / 1000)
    except Exception:
        pass
    return None

def months_between(start_dt, end_dt):
    if not start_dt or not end_dt:
        return 1
    months = (end_dt.year - start_dt.year) * 12 + (end_dt.month - start_dt.month)
    return max(months, 1)

def sheet(query, storage_type):
    items = gis.content.search(query=query, max_items=100, sort_field='size', sort_order='desc')
    records = []
    for item in items:
        size_bytes = getattr(item, 'size', 0)
        size_mb = round(size_bytes / (1024*1024), 2)
        last_viewed_dt = get_last_viewed(item)  # If speed is critical, set to None or "Skipped"
        created_dt = get_created(item)
        last_viewed_str = last_viewed_dt.strftime('%Y-%m-%d') if last_viewed_dt else "Unknown"
        created_str = created_dt.strftime('%Y-%m-%d') if created_dt else "Unknown"
        view_count = getattr(item, 'numViews', 0) or 0
        # Monthly cost using correct ESRI storage rates
        if storage_type == "Feature":
            monthly_cost = round(size_mb * 0.24 * CREDIT_TO_USD, 2)
        else:
            monthly_cost = round(size_mb * 0.00117 * CREDIT_TO_USD, 4)
        total_months = months_between(created_dt, now)
        overall_expense = round(monthly_cost * total_months, 2)
        record = {
            "Item Name": getattr(item, 'title', ''),
            "URL": getattr(item, 'homepage', ''),
            "ID": getattr(item, 'id', ''),
            "Owner": getattr(item, 'owner', ''),
            "Date Last Viewed": last_viewed_str,
            "View Count": view_count,
            "Share Level": getattr(item, 'access', 'unknown'),
            "Tags": ', '.join(getattr(item, 'tags', [])),
            "Storage Type": storage_type,
            "Size (MB)": size_mb,
            "Monthly Cost (USD)": monthly_cost,
            "Overall Expense (USD)": overall_expense,
            "Date Created": created_str
        }
        records.append(record)
    return pd.DataFrame(records)

print("Connecting to ArcGIS Online...")
gis = GIS(PORTAL_URL, USERNAME, PASSWORD)

features_q = 'type:("Feature Layer" OR "Feature Service")'
files_q = 'type:("CSV" OR "Image" OR "PDF" OR "Microsoft Excel" OR "Shapefile" OR "File Geodatabase" OR "Microsoft Word" OR "Zip")'

df_feature = sheet(features_q, "Feature")
df_file = sheet(files_q, "File")

print(f"\nExporting to {OUTPUT_EXCEL}...")
try:
    with pd.ExcelWriter(OUTPUT_EXCEL) as writer:
        df_feature.to_excel(writer, sheet_name="Top100_FeatureStorage", index=False)
        df_file.to_excel(writer, sheet_name="Top100_FileStorage", index=False)
    print("Export complete.")
except Exception as e:
    print(f"Export failed: {e}")

# Print stats
feature_monthly_savings = df_feature["Monthly Cost (USD)"].sum() if not df_feature.empty else 0
file_monthly_savings = df_file["Monthly Cost (USD)"].sum() if not df_file.empty else 0
feature_overall_expense = df_feature["Overall Expense (USD)"].sum() if not df_feature.empty else 0
file_overall_expense = df_file["Overall Expense (USD)"].sum() if not df_file.empty else 0

print(f"\nHigh Credit Features: {len(df_feature)} items")
print(f"High Credit Files: {len(df_file)} items")
print(f"Total potential monthly savings (if deleted): Features ${feature_monthly_savings:,.2f} + Files ${file_monthly_savings:,.2f} = ${feature_monthly_savings + file_monthly_savings:,.2f}")
print(f"Total overall expense (historical): Features ${feature_overall_expense:,.2f} + Files ${file_overall_expense:,.2f} = ${feature_overall_expense + file_overall_expense:,.2f}")
