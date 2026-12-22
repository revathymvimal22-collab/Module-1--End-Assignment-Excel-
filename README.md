# Module-1--End-Assignment-Excel-
# Healthcare Analysis Dashboard

An interactive Excel Dashboard to analyze Healthcare Charges based on patient factors like Age, BMI, HbA1C, Smoking, Diabetes, Weight, Transplants, Hospital Tier and State.

*Total Patients Analyzed: 2335*

## Assignment Overview

This assignment has 3 parts:
1. *Data Cleaning & Transformation* - Clean missing values and create new columns
2. *Data Exploration* - Combine 2 sheets into 1 clean 'Healthcare' sheet using VLOOKUP
3. *Data Visualization* - Create Pivot Tables, Pivot Charts + Interactive Dashboard with Slicers
## 📂 Files in Repository

- [📊 Excel File - Healthcare_Analysis_Dashboard.xlsx](./Healthcare_Analysis_Dashboard.xlsx)
- [📄 Document Explanation File - Documentation.docx](./Documentation.docx)


## Tools Used
- Microsoft Excel
- COUNTIF, AVERAGE, MODE, INDEX, MATCH, TRIM, MID, LEFT, FIND, PROPER, IF, DATE, DATEVALUE, DATEDIF, VLOOKUP
- Pivot Tables, Pivot Charts, Slicers

## Dataset
Raw data was in 3 sheets:
1. Medical Examination
2. Hospitalisation Details
3. Customer Name

## PART 1: DATA CLEANING

### Step 1: Finding Missing Values '?' using COUNTIF
Used COUNTIF to count '?' in each column.

*Medical Examination Sheet:*
- Customer ID - 0, BMI - 0, HBA1C - 0, Heart Issues - 0, Any Transplants - 0, Cancer history - 0, Number Of Major Surgeries - 0, smoker - 2

*Hospitalisation Details Sheet:*
- Customer ID - 6, year - 2, month - 3, date - 0, children - 0, charges - 0, Hospital tier - 1, City tier - 1, State ID - 2

### Step 2: Cleaning 'month' and 'year'
*For month:* Used Ctrl + H, Find ~?, Replaced with Sep, Made 3 replacements
*For year:* Formula =ROUND(AVERAGE(B2:B2344),0), Average = 1983, Used Ctrl + H, Find ~?, Replaced with 1983, Made 2 replacements

### Step 3: Cleaning 'Hospital tier', 'City tier' and 'smoker' using MODE
MODE = Most Frequently Occurring Value.
- Hospital tier: =INDEX(G2:G2344,MODE(MATCH(G2:G2344,G2:G2344,0))), Result = tier - 2
- City tier: =INDEX(H2:H2344,MODE(MATCH(H2:H2344,H2:H2344,0))), Result = tier - 2
- Used Ctrl + H, Find ~?, Replaced with tier - 2 in both columns, 1 replacement in each
- Smoker: =INDEX(H2:H2336,MODE(MATCH(H2:H2336,H2:H2336,0))), Result = No, Used Ctrl + H, Find ~?, Replaced with No, Made 2 replacements

### Step 4: Cleaning 'State ID'
Used Ctrl + H, Find ~?, Replaced with Unknown, Made 2 replacements
Also customer ID column, Find ~?, Replaced with Unknown, Made 6 replacements.

*Result:* No '?' left. All missing values filled.

## PART 2: DATA TRANSFORMATION

### Step 1: Splitting Customer Name
- Title: =TRIM(MID(B2,FIND(" ",B2)+1,FIND(".",B2)-FIND(" ",B2)))
- First Name: =TRIM(MID(B2,FIND(".",B2)+1,100))
- Last Name: =LEFT(B2,FIND(",",B2)-1)

### Step 2: Cleaning 'Number Of Major Surgeries'
Used Ctrl + H, Find No major surgery, Replaced with 0, Made 1074 replacements

### Step 3: Cleaning Inconsistencies using PROPER
- Heart Issues: =PROPER(D2)
- Smoker: =PROPER(H2)

### Step 4: Created 'Weight Status'
Formula: =IF(B2<18.5,"Underweight",IF(B2<=24.9,"Normal Weight",IF(B2<=29.9,"Overweight","Obesity")))
- BMI < 18.5 = Underweight, 18.5 to 24.9 = Normal Weight, 25 to 29.9 = Overweight, 30+ = Obesity

### Step 5: Created 'Diabetes Status'
Formula: =IF(C2<5.7,"Normal",IF(C2<=6.4,"Prediabetes","Diabetes"))
- HbA1C < 5.7 = Normal, 5.7 to 6.4 = Prediabetes, > 6.4 = Diabetes

### Step 6: Created 'Date of Birth'
Formula: =DATE(B2,MONTH(DATEVALUE(C2&"1")),D2)
Then used Format Cells and selected DD-MMM-YYYY format. Example: 12-Sep-1983

### Step 7: Created 'Age'
Formula: =DATEDIF(J2,DATE(2023,6,8),"Y")
Where J2 = Date of Birth, DATE(2023,6,8) = Reference Date, Y = Completed Years

### Step 8: Formatting 'charges'
Changed 'charges' column as Currency ($) using Format Cells. Example: 25000 becomes $25,000.00

## PART 3: DATA EXPLORATION, ANALYSIS & VISUALIZATION

### Step 1: Created New Sheet 'Healthcare'
Created new sheet named 'Healthcare' with 17 columns:
Customer ID, First Name, BMI, HbA1c, Heart Issues, Any Transplants, Cancer history, Number Of Major Surgeries, Smoker, Weight Status, Diabetes Status, Date of Birth, Charges, Hospital tier, City tier, State ID, Age

All other columns were brought using VLOOKUP:
- BMI: =VLOOKUP($A2,'Medical Examinations'!$A:$J,2,FALSE)
- HbA1c: =VLOOKUP($A2,'Medical Examinations'!$A:$J,3,FALSE)
- Heart Issues: =VLOOKUP($A2,'Medical Examinations'!$A:$J,4,FALSE)
- Any Transplants: =VLOOKUP($A2,'Medical Examinations'!$A:$J,5,FALSE)
- Cancer History: =VLOOKUP($A2,'Medical Examinations'!$A:$J,6,FALSE)
- Number of Major Surgeries: =VLOOKUP($A2,'Medical Examinations'!$A:$J,7,FALSE)
- Smoker: =VLOOKUP($A2,'Medical Examinations'!$A:$J,8,FALSE)
- Weight Status: =VLOOKUP($A2,'Medical Examinations'!$A:$J,9,FALSE)
- Diabetes Status: =VLOOKUP($A2,'Medical Examinations'!$A:$J,10,FALSE)
- Date of Birth: =VLOOKUP($A2,'Hospitalisation Details'!$A:$K,10,FALSE)
- Charges: =VLOOKUP($A2,'Hospitalisation Details'!$A:$K,6,FALSE)
- Hospital Tier: =VLOOKUP($A2,'Hospitalisation Details'!$A:$K,7,FALSE)
- City Tier: =VLOOKUP($A2,'Hospitalisation Details'!$A:$K,8,FALSE)
- State ID: =VLOOKUP($A2,'Hospitalisation Details'!$A:$K,9,FALSE)
- Age: =VLOOKUP($A2,'Hospitalisation Details'!$A:$K,11,FALSE)

VLOOKUP Logic: $A2 is Customer ID, it searches in the other sheet and brings the matching value. FALSE means exact match.

### Step 2: Created Pivot Table for Every Chart
Before creating charts, created a separate Pivot Table for each chart from the 'Healthcare' sheet. Steps: Select Healthcare data > Insert > Pivot Table > New Worksheet.

*1. Cancer History among Smokers*
- Rows: Smoker, Columns: Cancer history, Values: Count of Customer ID
- Chart: Donut Chart

*2. Total Major Surgeries and Average HbA1C by Transplant History*
- Rows: Any Transplants, Values: Sum of Number Of Major Surgeries AND Average of HbA1C
- Chart: Donut Charts

*3. Healthcare Charges by Weight Status and Diabetes Status*
- Rows: Weight Status, Columns: Diabetes Status, Values: Average of Charges
- Chart: Column Chart

*4. Average Charges for Each Hospital Tier within Different States*
- Rows: State ID, Columns: Hospital tier, Values: Average of Charges
- Chart: Bar Chart

*5. Correlation between Age and BMI & HbA1c*
- Rows: Age, Values: Average of BMI AND Average of HbA1c
- Chart: Line Chart
-Also created a Scatter Chart.

*6. Relationship between Age and Healthcare Charges*  
- Rows: Age, Values: Average of Charges
- Chart: Line Chart

After creating all 6 Pivot Tables, select each Pivot Table > Insert > PivotChart > Added Title

### Step 3: Created Dashboard Sheet
Created a new sheet named 'Dashboard'. Copied all 6 charts into Dashboard sheet. Added heading “Healthcare Analysis Dashboard” at the top of the Dashboard sheet.

### Step 4: Interactive Dashboard
*KPI Cards:*
- Total Patients: 2335
- Average Charges: $13,529.92
- Average Age: 39

*Slicers Added - 2 Slicers Only:*
1. Weight Status
2. Diabetes Status

Slicers are connected to all visualizations using Report Connections. Clicking one Slicer filters ALL charts together.

## Key Insights
1. Older patients pay higher charges
2. Smokers have higher risk of cancer
3. Diabetic + Obesity patients have highest charges
4. Tier-1 hospitals are costliest
5. HbA1c increases with Age

## Conclusion
Data Cleaning removed all '?' values. Data Transformation created useful columns like Weight Status, Diabetes Status, Date of Birth and Age. VLOOKUP combined 2 sheets into 1 clean 'Healthcare' sheet. Pivot Tables + Pivot Charts + Slicers make analysis interactive and easy to understand.

## Author
Revathy M



