# Hospital-analysis-code
This project focuses on hospital financial analysis. It calculates total revenue, expenses, and profit margins, helping to identify areas of profitability and loss. The analysis provides clear insights into monthly gains, losses, and operational efficiency, enabling hospitals to make data-driven decisions.
Project Overview
This project performs comprehensive hospital financial analysis based on monthly baseline data (Excel input).
 It processes the hospital’s item-level purchase and sales data to compute monthly revenue, cost, margin, and performance summaries across multiple categories and dosage types.
The main goal is to identify:
How much each hospital department or category earns per month


Where losses occur (low-margin or high-cost areas)


Top-performing manufacturers and products


Patterns in dosage-type performance (e.g., tablets vs injectables)


The script outputs a clean, formatted Excel report containing all the insights, helping management teams track financial performance and make data-driven decisions.

🧠 Key Features
Automatic Data Validation: Ensures all required columns (MRP, Cost, Category, Manufacturer, etc.) exist.


Dynamic Cost Handling: If cost data is missing, the script intelligently switches to MRP for calculations.


Category & Dosage Sorting: Sorts and ranks items by revenue or cost impact for clear prioritization.


Margin Calculation: Computes both absolute and percentage margins for each category and dosage type.


Top 20 Manufacturers Report: Generates a separate Excel sheet showing top-performing manufacturers for each category.


Professional Excel Formatting: Automatically formats tables with headers, alignment, and color styling .


NaN and Missing Value Management: Handles missing values gracefully, ensuring clean output tables.



📊 Output
The script produces a file named:
Apex Baseline_analysis1.xlsx

It contains two main sheets:
Analysis Sheet


Category × Dosage summary


Category × Dosage × Item breakdown


Manufacturer and Molecule performance tables


Dosage-type strength summaries


Top 20 MFGs Sheet


Top 20 manufacturers per category


Pharma breakdown (Injectables, Tablets & Capsules, Others)


Each sheet includes aggregated data with margins, total cost, total MRP, and item counts.

⚙️ Tech Stack
Python 3.x


Libraries Used:


pandas – Data manipulation & aggregation


numpy – Numerical computation


openpyxl – Excel writing, formatting, and styling



📂 Input File Format
The script expects an Excel file named (for example):
Apex Baseline-April'25-June'25-Pack Level Standardized.xlsx

with a sheet called "Baseline", containing the following columns:
Required Column
Description
category_name
Department or product category
Dosage Type
Product dosage form (Tablet, Injection, etc.)
Item Name
Item or product name
Annual MRP
Annual Maximum Retail Price
Annual Cost WO GST
Annual cost without GST
manufacturer_name
Manufacturer name
MFS
Molecule Form Strength 
MF
Manufacturer code
dose_size
Dosage strength
generic_name
Chemical/molecule name
Total Annual Qty
Annual quantity sold/purchased

If any column is missing, the script automatically adds it (filled with NaN) to maintain consistency.

🚀 How to Run
Install dependencies:

 pip install pandas numpy openpyxl


Place your input Excel file (e.g., Apex Baseline-April'25-June'25-Pack Level Standardized.xlsx) in the same directory as the script.


Run the script:

 python Hospital_Analysis_code.py


The output Excel file Apex Baseline_analysis1.xlsx will be generated in the same folder.



🧩 Use Cases
Monthly revenue and cost tracking for hospitals


Procurement performance assessment


Identifying high-cost/low-margin products


Generating dashboards for management review



🏁 Future Enhancements
Integration with Power BI dashboards


Monthly trend analysis using time-series data


Automated email reporting of results


Support for multiple hospital data files in batch mode

