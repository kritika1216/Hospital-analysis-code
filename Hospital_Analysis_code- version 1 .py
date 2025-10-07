import pandas as pd
import numpy as np
from openpyxl import Workbook
from openpyxl.utils.dataframe import dataframe_to_rows
from openpyxl.styles import Font, Alignment, PatternFill


# === Load Data ===
df = pd.read_excel("Apex Baseline-April'25-June'25.xlsx", sheet_name="Baseline")


# === Ensure Required Columns Exist ===
required_cols = [
    'category_name', 'Dosage Type', 'Item Name', 'Annual MRP',
    'Annual Cost WO GST', 'manufacturer_name', 'MFS', 'MF',
    'dose_size', 'generic_name', 'Total Annual Qty'
]
for col in required_cols:
    if col not in df.columns:
        # Add missing columns with NaN values initially
        df[col] = np.nan


# === Normalize and Handle Missing Values (Preserving NaNs) ===
df['category_name'] = df['category_name'].fillna('').apply(
    lambda x: 'Unknowns' if str(x).strip().lower() in ['', 'unknown'] else str(x).strip().title()
)
df['Dosage Type'] = df['Dosage Type'].fillna('')

# Convert to numeric, coercing errors to NaN, and DO NOT fill NaN with 0
df['Annual MRP'] = pd.to_numeric(df['Annual MRP'], errors='coerce')
# Check if 'Annual Cost WO GST' column exists and contains any non-NaN values
# Summing and checking if the sum is > 0 is a way to check for meaningful cost data
cost_present = 'Annual Cost WO GST' in df.columns and pd.to_numeric(df['Annual Cost WO GST'], errors='coerce').notna().any()
if cost_present:
    df['Annual Cost WO GST'] = pd.to_numeric(df['Annual Cost WO GST'], errors='coerce')
    print("✅ 'Annual Cost WO GST' column found and contains data. Using cost for sorting.")
else:
    # If costing column missing or empty (or sums to 0), set flag and prepare to use MRP for cost-related sorting
    # Ensure the column exists, even if all NaNs, so subsequent operations don't fail
    if 'Annual Cost WO GST' not in df.columns:
         df['Annual Cost WO GST'] = np.nan # Add if completely missing
    df['Annual Cost WO GST'] = pd.to_numeric(df['Annual Cost WO GST'], errors='coerce') # Ensure numeric, keep NaNs
    print("⚠️ 'Annual Cost WO GST' column missing or empty: Using MRP for all cost-based sorting.")


# === Prepare cost column for sorting: Use cost if available, else MRP
# This variable stores the NAME of the column to use for primary sorting
cost_col_for_sort = 'Annual Cost WO GST' if cost_present else 'Annual MRP'


# === Category Sorting
# Group by category and sum the relevant columns (sum() treats NaN as 0)
cat_costs = df.groupby('category_name').agg({
    # Use the actual column names for aggregation
    'Annual Cost WO GST': 'sum', # Sum of Cost (will be 0 if cost_present is False or all NaN)
    'Annual MRP': 'sum'        # Sum of MRP (will be 0 if all NaN)
}).reset_index()

# Ensure the columns used for calculating cost_sort exist after aggregation
# If original column was missing, sum will result in 0 for that column after aggregation
if 'Annual Cost WO GST' not in cat_costs.columns:
    cat_costs['Annual Cost WO GST'] = 0
if 'Annual MRP' not in cat_costs.columns:
    cat_costs['Annual MRP'] = 0


# Calculate the column to use for sorting categories based on the summed values
# Use summed cost if > 0, otherwise use summed MRP. This logic remains correct.
cat_costs['cost_sort'] = np.where(cat_costs['Annual Cost WO GST'] > 0,
                                  cat_costs['Annual Cost WO GST'], cat_costs['Annual MRP'])

# Handle cases where both summed cost and summed MRP are 0 or NaN for a category
# If cost_sort is 0 or NaN, assign a very small negative number or use another column for stable sort
cat_costs['cost_sort'] = cat_costs['cost_sort'].replace(0, np.nan) # Replace 0 with NaN for sorting
cat_costs['cost_sort'] = pd.to_numeric(cat_costs['cost_sort'], errors='coerce') # Ensure numeric with NaNs
# Sort by cost_sort (descending, NaNs go to the end) then category name (ascending)
sorted_categories = cat_costs.sort_values(['cost_sort', 'category_name'], ascending=[False, True])['category_name'].tolist()
category_cost_dict = cat_costs.set_index('category_name')['cost_sort'].to_dict()


# === Pharma Dosage Sorting
# Filter for 'Pharma' category first
pharma_df_filtered = df[df['category_name'].str.lower() == 'pharma'].copy()

# Ensure the cost column for sorting exists in the filtered pharma_df
# If cost_col_for_sort is 'Annual Cost WO GST' but cost_present is False,
# we need to ensure the column exists for grouping/summing.
# Since we already added missing columns and converted to numeric, this should be okay.

# Group by Dosage Type and sum the relevant cost/MRP column for pharma
# Use the actual cost_col_for_sort NAME here for grouping
pharma_sort = pharma_df_filtered.groupby('Dosage Type').agg({cost_col_for_sort: 'sum'}).reset_index()

# Ensure the sorting column exists in pharma_sort after grouping
if cost_col_for_sort not in pharma_sort.columns:
    # Fallback if grouping somehow failed to create the column (unlikely)
    pharma_sort[cost_col_for_sort] = 0

# Sort by the summed cost/MRP for pharma dosage types
pharma_sort = pharma_sort.sort_values(cost_col_for_sort, ascending=False).reset_index(drop=True)
pharma_dosage_rank = {dose: idx for idx, dose in enumerate(pharma_sort['Dosage Type'])}


# === Setup Excel
wb = Workbook()
ws1 = wb.active
ws1.title = "Analysis"
ws2 = wb.create_sheet("Top 20 MFGs")


# === Format Functions
def capitalize_headers(df):
    """Capitalizes header words, with specific handling for 'MRP' and 'Annual Cost WO GST'."""
    def fix(col):
        if "mrp" in col.lower():
            return "Annual MRP"
        if "annual cost wo gst" in col.lower():
            return "Annual Cost WO GST"
        return ' '.join(word.capitalize() for word in col.replace('_', ' ').split())
    return df.rename(columns={col: fix(col) for col in df.columns}) # Apply fix to all columns


def write_table(ws, df, start_row, start_col, title=None):
    """Writes a pandas DataFrame to an openpyxl worksheet with formatting."""
    header_fill = PatternFill("solid", fgColor="B7DEE8")
    center = Alignment(horizontal="center")
    font_bold = Font(bold=True)

    if title:
        ws.cell(row=start_row, column=start_col, value=title).font = Font(bold=True, size=12)
        ws.cell(row=start_row, column=start_col).alignment = center
        start_row += 1 # Move to the next row for the table header

    # Apply header capitalization BEFORE writing rows
    df_to_write = capitalize_headers(df.copy())

    # Convert relevant columns to numeric to help openpyxl handle NaNs correctly as blank cells
    for col in ['Annual MRP', 'Annual Cost WO GST']:
        if col in df_to_write.columns:
            # Coerce errors to NaN; NaNs are written as blank cells by openpyxl's dataframe_to_rows
            df_to_write[col] = pd.to_numeric(df_to_write[col], errors='coerce')

    # Write the DataFrame to the worksheet
    # dataframe_to_rows handles pandas NaNs by default, writing empty cells in Excel
    for r_idx, row in enumerate(dataframe_to_rows(df_to_write, index=False, header=True), start=start_row):
        for c_idx, val in enumerate(row, start=start_col):
            cell = ws.cell(row=r_idx, column=c_idx, value=val)
            cell.alignment = center
            if r_idx == start_row: # Apply header formatting
                cell.font = font_bold
                cell.fill = header_fill

    # Adjust column widths
    for i in range(df_to_write.shape[1]):
        col_letter = ws.cell(row=start_row, column=start_col + i).column_letter
        # Estimate width based on column header or first few data rows
        header_len = len(df_to_write.columns[i])
        # Consider data length, but keep it simple
        max_data_len = df_to_write.iloc[:10, i].astype(str).str.len().max() if not df_to_write.empty else 0
        adjusted_width = max(header_len, max_data_len) + 2 # Add padding
        ws.column_dimensions[col_letter].width = max(adjusted_width, 15) # Minimum width


    # Return the column index after the table + buffer for the next table
    return start_col + df_to_write.shape[1] + 2


def apply_pharma_sort(df_to_sort, category_cost_dict, pharma_dosage_rank, sort_col_name):
    """Applies custom sorting based on category cost, dosage rank, and a specified sort column."""
    df = df_to_sort.copy()

    # Add temporary columns for sorting
    df['Cat Cost'] = df['category_name'].map(category_cost_dict)
    # Ensure 'Cat Cost' is numeric, NaN if category not in dict
    df['Cat Cost'] = pd.to_numeric(df['Cat Cost'], errors='coerce')


    df['Dosage Rank'] = df.apply(
        lambda row: pharma_dosage_rank.get(row['Dosage Type'], 999) if str(row['category_name']).strip().lower() == 'pharma' else 999,
        axis=1
    )
    # Ensure 'Dosage Rank' is numeric
    df['Dosage Rank'] = pd.to_numeric(df['Dosage Rank'], errors='coerce').fillna(999).astype(int)

    # Ensure the primary sorting column exists and is numeric (NaNs are fine)
    if sort_col_name and sort_col_name in df.columns:
        df[sort_col_name] = pd.to_numeric(df[sort_col_name], errors='coerce')
    else:
        # Fallback if the specified sort column is missing in the DataFrame after grouping
        print(f"⚠️ Warning: Sorting column '{sort_col_name}' not found in DataFrame for apply_pharma_sort. Skipping primary cost/MRP sort.")
        sort_col_name = None # Clear the sort column name if not found


    # Define sorting columns and order
    sort_columns = ['Cat Cost', 'category_name', 'Dosage Rank']
    ascending_flags = [False, True, True] # Sort Cat Cost Desc, Category Name Asc, Dosage Rank Asc

    if sort_col_name:
        sort_columns.append(sort_col_name)
        ascending_flags.append(False) # Sort primary cost/MRP column Desc


    # Pandas sort_values handles NaN by placing them at the end by default for descending sort,
    # which is the desired behavior.
    df = df.sort_values(sort_columns, ascending=ascending_flags)

    # Drop temporary columns before returning
    return df.drop(columns=['Cat Cost', 'Dosage Rank'])


# === ANALYSIS Tables
col = 1 # Ensure col starts as an integer here


# Table 1: Category × Dosage Type
# Grouping sums handle NaN as 0
p1 = df.groupby(['category_name', 'Dosage Type']).agg({
    'Item Name':'nunique',
    'Annual MRP':'sum', # Summing handles NaN as 0
    'Annual Cost WO GST':'sum' # Summing handles NaN as 0
}).reset_index()

# Calculate Margin based on summed values (where NaN was treated as 0 for sum)
p1['Annual Margin'] = p1['Annual MRP'] - p1['Annual Cost WO GST']
# Calculate Margin % - Handle division by zero if Annual MRP sum is 0
p1['Margin %'] = np.where(p1['Annual MRP'] > 0, (p1['Annual Margin'] / p1['Annual MRP']) * 100, np.nan) # Use np.nan for blank %

col = write_table(ws1, apply_pharma_sort(p1, category_cost_dict, pharma_dosage_rank, cost_col_for_sort), 1, col, "Table 1: Category × Dosage Type")


# Table 2: Category × Dosage × Item Name
# Grouping sums handle NaN as 0
p2 = df.groupby(['category_name', 'Dosage Type', 'Item Name'])[[ 'Annual Cost WO GST','Annual MRP']].sum().reset_index()

col = write_table(ws1, apply_pharma_sort(p2, category_cost_dict, pharma_dosage_rank, cost_col_for_sort), 1, col, "Table 2: Category × Dosage × Item Name")


# Table 3: MFG / ITEM / MFS Count
# Grouping sums handle NaN as 0
p3 = df.groupby(['category_name', 'Dosage Type']).agg({
    'manufacturer_name':'nunique', 'Item Name':'nunique', 'MFS':'nunique',
    'Annual MRP':'sum', 'Annual Cost WO GST':'sum'
}).reset_index()

col = write_table(ws1, apply_pharma_sort(p3, category_cost_dict, pharma_dosage_rank, cost_col_for_sort), 1, col, "Table 3: MFG / ITEM / MFS Count")


# Table 4: Molecule Summary
# Grouping sums handle NaN as 0
p4 = df.groupby(['category_name', 'Dosage Type', 'generic_name']).agg({
    'manufacturer_name':'nunique','MFS':'nunique',
    'Annual MRP':'sum','Annual Cost WO GST':'sum'
}).reset_index()

col = write_table(ws1, apply_pharma_sort(p4, category_cost_dict, pharma_dosage_rank, cost_col_for_sort), 1, col, "Table 4: Molecule Summary")


# Table 5: Manufacturer Summary
# Grouping sums handle NaN as 0
p5 = df.groupby(['category_name', 'Dosage Type', 'manufacturer_name']).agg({
    'Item Name':'nunique','Annual MRP':'sum','Annual Cost WO GST':'sum'
}).reset_index()

col = write_table(ws1, apply_pharma_sort(p5, category_cost_dict, pharma_dosage_rank, cost_col_for_sort), 1, col, "Table 5: Manufacturer Summary")


# Table 6: Dosage Type × Strength (Fixed Grouping)
# Grouping sums handle NaN as 0
p6 = df.groupby(['category_name', 'Dosage Type', 'dose_size']).agg({
    'manufacturer_name':'nunique', 'Annual MRP':'sum','Annual Cost WO GST':'sum'
}).reset_index()


p6.rename(columns={'manufacturer_name': 'Distinct Count Of Manufacturer Name'}, inplace=True)

# Enhanced MF Sorting by MF block + dosage cost
p6['Cat Cost'] = p6['category_name'].map(category_cost_dict)

# Calculate MF Cost or use MRP based on cost_present
# Ensure 'MF' column exists and is handled for grouping
if 'MF' in df.columns and not df['MF'].isna().all():
    if cost_present:
        # If cost present, group by MF and sum Cost for MF Cost
        p6['MF Cost'] = p6.groupby('MF')['Annual Cost WO GST'].transform('sum')
    else:
        # If cost is not present, use MRP for 'MF Cost' calculation based on MRP
        p6['MF Cost'] = p6.groupby('MF')['Annual MRP'].transform('sum')
else:
    # If MF column is missing or all NaN, use Cat Cost as MF Cost fallback
    p6['MF Cost'] = p6['Cat Cost']
    print("⚠️ Warning: 'MF' column missing or empty for Table 6 MF Cost calculation. Using Category Cost as fallback.")


p6['Dosage Rank'] = p6.apply(
    lambda x: pharma_dosage_rank.get(x['Dosage Type'], 999) if str(x['category_name']).strip().lower() == 'pharma' else 999,
    axis=1
)
# Ensure the sorting column exists and is used for sorting
# The sorting logic will use cost_col_for_sort which correctly falls back to MRP
# The display will now correctly show blanks if original cost was NaN


col = write_table(ws1, apply_pharma_sort(p6, category_cost_dict, pharma_dosage_rank, cost_col_for_sort), 1, col, "Table 6: Dosage Type × Strength")


# === ADDITIONAL PPT CUTS Sheet ===


# Table 1: Top 20 Category × Manufacturer
# Grouping sums handle NaNs as 0
cat_mfg = df.groupby(['category_name', 'manufacturer_name'])[[cost_col_for_sort]].sum().reset_index()

# Add 'Sort Cat' column for category sorting
cat_mfg['Sort Cat'] = cat_mfg['category_name'].map(category_cost_dict)
# Ensure 'Sort Cat' is numeric
cat_mfg['Sort Cat'] = pd.to_numeric(cat_mfg['Sort Cat'], errors='coerce')

# Sort cat_mfg: by Category Sort (Desc), then by the primary cost/MRP column (Desc)
# Ensure the primary cost/MRP sorting column exists before sorting
if cost_col_for_sort not in cat_mfg.columns:
    print(f"⚠️ Warning: Sorting column '{cost_col_for_sort}' not found in cat_mfg. Sorting by category only.")
    cat_mfg = cat_mfg.sort_values(['Sort Cat', 'category_name'], ascending=[False, True]).drop(columns='Sort Cat')
else:
    # Ensure the sorting column is numeric for correct sorting of NaNs
    cat_mfg[cost_col_for_sort] = pd.to_numeric(cat_mfg[cost_col_for_sort], errors='coerce')
    cat_mfg = cat_mfg.sort_values(['Sort Cat', cost_col_for_sort], ascending=[False, False]).drop(columns='Sort Cat')

# Remove: If cost missing, rename cost column to match header and fill cost with MRP if required
# The display will now correctly show blanks if original cost was NaN


write_table(ws2, cat_mfg, 1, 1, "Category-Manufacturer- Annual Cost")


# Side-by-side category TOP 20
row = 1
col_start = 7 # Use a different variable name to avoid conflict with the col variable in the loop
for cat in sorted_categories:
    sub_df = df[df['category_name'] == cat]
    if cat.lower() == 'pharma':
        sections = {
            "Pharma - Injectables": sub_df[sub_df['Dosage Type'].str.lower().str.contains("inject")],
            "Pharma - Tablets & Capsules": sub_df[sub_df['Dosage Type'].str.lower().str.contains("tablet|capsule|consum")],
            "Pharma - Others": sub_df[~sub_df['Dosage Type'].str.lower().str.contains("inject|tablet|capsule|consum")]
        }
        for label, part in sections.items():
            if not part.empty:
                # Group and sum (sums handle NaN as 0)
                top = part.groupby(['manufacturer_name']) \
                    .agg({'Item Name': 'nunique', 'Annual MRP': 'sum', 'Annual Cost WO GST': 'sum'}) \
                    .reset_index()

                # Use cost_col_for_sort for sorting here
                # Ensure the sorting column exists and is numeric before sorting
                if cost_col_for_sort not in top.columns:
                     if 'Annual MRP' in top.columns:
                         current_cost_col_for_sort_top = 'Annual MRP'
                         print(f"⚠️ Warning: Sorting column '{cost_col_for_sort}' not found in top (Pharma, {label}). Falling back to Annual MRP for sorting.")
                     else:
                         print(f"⚠️ Warning: Neither '{cost_col_for_sort}' nor 'Annual MRP' available for sorting in top (Pharma, {label}). Skipping cost/MRP sort.")
                         current_cost_col_for_sort_top = None
                else:
                    current_cost_col_for_sort_top = cost_col_for_sort
                    top[current_cost_col_for_sort_top] = pd.to_numeric(top[current_cost_col_for_sort_top], errors='coerce') # Ensure numeric


                if current_cost_col_for_sort_top:
                    # Sort by the chosen column descending, NaNs go to the end
                    top = top.sort_values(current_cost_col_for_sort_top, ascending=False).head(20).reset_index(drop=True)
                else:
                    # If no cost/MRP sort column, just take the head(20) without a specific numeric sort
                    top = top.head(20).reset_index(drop=True)


                # Remove: If cost missing, ensure the 'Annual Cost WO GST' column shows MRP values for consistency in the output table header
                # The display will now correctly show blanks if original cost was NaN


                # Ensure the return value is an integer before assigning to col
                col_start = write_table(ws2, top, row, col_start, f"Top 20 {label}")
    else:
        # Group and sum (sums handle NaN as 0)
        top = sub_df.groupby('manufacturer_name') \
            .agg({'Item Name': 'nunique', 'Annual MRP': 'sum', 'Annual Cost WO GST': 'sum'}) \
            .reset_index()

        # Use cost_col_for_sort for sorting here
        # Ensure the sorting column exists and is numeric before sorting
        if cost_col_for_sort not in top.columns:
             if 'Annual MRP' in top.columns:
                 current_cost_col_for_sort_top = 'Annual MRP'
                 print(f"⚠️ Warning: Sorting column '{cost_col_for_sort}' not found in top ({cat}). Falling back to Annual MRP for sorting.")
             else:
                 print(f"⚠️ Warning: Neither '{cost_col_for_sort}' nor 'Annual MRP' available for sorting in top ({cat}). Skipping cost/MRP sort.")
                 current_cost_col_for_sort_top = None
        else:
            current_cost_col_for_sort_top = cost_col_for_sort
            top[current_cost_col_for_sort_top] = pd.to_numeric(top[current_cost_col_for_sort_top], errors='coerce') # Ensure numeric


        if current_cost_col_for_sort_top:
             # Sort by the chosen column descending, NaNs go to the end
            top = top.sort_values(current_cost_col_for_sort_top, ascending=False).head(20).reset_index(drop=True)
        else:
            # If no cost/MRP sort column, just take the head(20) without a specific numeric sort
            top = top.head(20).reset_index(drop=True)


        # Remove: If cost missing, ensure the 'Annual Cost WO GST' column shows MRP values for consistency in the output table header
        # The display will now correctly show blanks if original cost was NaN


        # Ensure the return value is an integer before assigning to col
        col_start = write_table(ws2, top, row, col_start, f"Top 20 {cat} - Manufacturers")


# === Save File
output_filename = "Apex Baseline_analysis1.xlsx"
wb.save(output_filename)
print(f"✅ Excel saved as '{output_filename}' with dosage-type sorting in all tables and cost fallback to MRP if cost is missing, and NaN values are preserved where appropriate.")