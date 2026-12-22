YoY change: =-(1-B2/A2) current yr divided by last year 
'Add' percentages. IE a 5.5% increase and then an additional 4% =(1.055*1.04)-1= 9.7%

Excel Stuff: 
Nested IF: =IF(D2>89,"A",IF(D2>79,"B",IF(D2>69,"C",IF(D2>59,"D","F"))))
IF function, 2 criteria ie and: =IF(AND(D4>54,I4="DEFECTIVE"),H4,"") example 2: IF(AND(C153<S153,S153<W153),TRUE,FALSE)

OR function: =OR(A2>1,A2<100) 

COUNTIFS multiple criteria: https://www.ablebits.com/office-addins-blog/excel-countifs-multiple-criteria/ 
To count text cells: =COUNTIF(A3:A12,”?*”). 

Check a cell value or text: =ISNUMBER 
IFERROR 

How to SUBTOTAL: https://www.youtube.com/watch?v=y7hXCKDUzWE
How to GROUP sheets so change in 1 makes changes in all (use if identical layout): https://www.youtube.com/watch?v=tgWz6YYTie8

Pivot Tables: 
How to sort a PT for column without an arrow: (right click a cell an select Sort) 
How to add a column in pivot table: click in PT, PT Analyze, Calculation -> Fields Items & sets
Rename Field Names/headers: Just type over the headers / total fields to make them user friendly.

REVIEW: 
Pivot Table: 

To sort Columns-> Click custom sort on the Row column arrow 

Conditional format: show format regardless of Row Label (ie what happens when you change filter on Row label), or only on this row label filter. 

Table Layout and Style: -> Design. Nest Row Label: Change Report Layout. Layout form expands Rows into Columns but still nested, adds filter to each new column. Tabular Form makes like a table. Rows into columns but not nested. Repeat item labels and remove totals, will look like a table. 

 

Sub and Grand totals are in Design. 

Remove items that don’t sort Alphabetically: Analyze->Pivot Table – Options -> Totals and Filters – Uncheck box “Use Custom Lists” 

Allow multiple filters per field-> Analyze Tools & Filters -> Allow multiple filters 

Create a (sub)group of a few items on a row:  Analyze - Group or right click and select group 

Difference from and % Difference from: calculate the difference from “previous” year or a set year for Values. Ie increase in sum of gross revenue from last year. 

Running Total: sum of all years in table 

Add custom calculated field – new measure based on current field. Analyze - Fileds, Items- Calculated Field. Don’t add calculations in the raw data, add them in Pivot. Will treat fields as sum, even if listed as count, AVG or MIN... 

Add a column in raw data with #1 in each cell to enable a AVG calculation in added Pivot column. 

 

If you want to quickly jump to cell A1 from anywhere on the sheet, you just need to hold Ctrl key, and press Home, then the cursor jumps to cell A1 at once. 

 

Remove gridlines: View – Show – Gridlines. Keyboard shortcut Alt W V G  

Display or hide show formulas: Formulas- Formula Auditing – Show formulas 

https://support.microsoft.com/en-us/office/display-or-hide-formulas-f7f5ab4e-bf24-4efc-8fc9-0c1b77a5356f 

VLOOKUP(A5,Main!G:Q,11,) 

IF(AND($C8>L$4,$C8<M$4),$C8,IF(F8=$C8,$B8,"")) 

How to filter a column for BOLD text. =FindBold(A2) 

Show all formulas on sheet press CTRL+` (the grave accent key) 

Formatting: 

How to split / separate text into columns: 

Select the cell or column that contains the text you want to split. 

Select Data > Text to Columns. 

In the Convert Text to Columns Wizard, select Delimited > Next. 

Select the Delimiters for your data. For example, Comma and Space. You can see a preview of your data in the Data preview window. 

Select Next. 

Select the Destination in your worksheet which is where you want the split data to appear. 

Select Finish. 

https://support.microsoft.com/en-us/office/split-text-into-different-columns-with-the-convert-text-to-columns-wizard-30b14928-5550-41f5-97ca-7a3e9c363ed7 


How to keep / maintain leading zero’s: 

If making the cell a Text cell is ok: 

Select the cell(s) where you want to prefix numbers with 0. 

Go to the Home tab > Number group, and select Text in the Number Format box. 


If need cell to be a number: 

Select a cell(s) where you want to show leading zeros, and press Ctrl+1 to open the Format Cells dialog. 

Under Category, select Custom. 

Type a format code in the Type box. 

In most cases, you will need a format code consisting of 0 placeholders, like 00. The number of zeros in the format code corresponds to the total number of digits you want to show in a cell (you will find a few examples below). 

Click OK to save the changes. 

https://www.ablebits.com/office-addins-blog/add-leading-zeros-excel/ 
