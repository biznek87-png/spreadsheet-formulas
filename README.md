# Spreadsheet Formulas Cheat Sheet

Working formulas for Excel, Google Sheets and Notion — one line each, with a link to a full guide that shows a real example and the mistakes that break it.

Maintained by [DataRoutine.work](https://dataroutine.work/). Every formula here is tested before it is published. Free to use; a star helps others find it.

## Contents

- [Excel](#excel)
- [Google Sheets](#google-sheets)
- [Notion](#notion)

## Excel

| Task | Formula |
| --- | --- |
| [Average Daily Balance Calculator in Excel](https://dataroutine.work/average-daily-balance-calculator-excel/?utm_source=github&utm_medium=cheatsheet&utm_campaign=backlinks) | `=IF($E$2<$E$1,"",($E$3*($E$2-$E$1+1)+SUMPRODUCT(($A$2:$A$100>=$E$1)*($A$2:$A$100<=$E$2)*$B$2:$B$100*($E$2-$A$2:$A$100+1)))/($E$2-$E$1+1))` |
| [Custom Formula for Conditional Formatting in Excel](https://dataroutine.work/excel-conditional-formatting-custom-formula/?utm_source=github&utm_medium=cheatsheet&utm_campaign=backlinks) | `=IF($D2>0,AND($E2>0,($D2-$C2)/$D2<0.2),FALSE)` |
| [Data validation dropdown with multiple VLOOKUP matches](https://dataroutine.work/data-validation-vlookup-multiple-values/?utm_source=github&utm_medium=cheatsheet&utm_campaign=backlinks) | `=OFFSET($B$1,MATCH($D$2,$A$2:$A$10,0),0,COUNTIF($A$2:$A$10,$D$2),1)` |
| [Excel Formula to Split Text at the Last Delimiter](https://dataroutine.work/excel-split-text-at-last-delimiter-formula/?utm_source=github&utm_medium=cheatsheet&utm_campaign=backlinks) | `=IF(LEN(A2)=LEN(SUBSTITUTE(A2,"-","")),A2,RIGHT(A2,LEN(A2)-FIND("~",SUBSTITUTE(A2,"-","~",LEN(A2)-LEN(SUBSTITUTE(A2,"-",""))))))` |
| [Formula for Calendar Days in Excel](https://dataroutine.work/formula-for-calendar-days-in-excel/?utm_source=github&utm_medium=cheatsheet&utm_campaign=backlinks) | `=IF(OR(A2="",B2=""),"",B2-A2)` |
| [Google Docs Income and Expense Template: Use Excel](https://dataroutine.work/google-docs-income-and-expense-template/?utm_source=github&utm_medium=cheatsheet&utm_campaign=backlinks) | `=IF($A2="","",SUMIFS(Transactions!$E$2:$E$500,Transactions!$D$2:$D$500,"Income",Transactions!$A$2:$A$500,">="&$A2,Transactions!$A$2:$A$500,"<"&EDATE($A2,1)))` |
| [Google Drive Budget Template for Excel](https://dataroutine.work/google-drive-budget-template-excel/?utm_source=github&utm_medium=cheatsheet&utm_campaign=backlinks) | `=SUMIFS($D$2:$D$200,$B$2:$B$200,G4,$C$2:$C$200,H$3)` |
| [How to Calculate Age in Excel](https://dataroutine.work/formula-for-age-in-excel/?utm_source=github&utm_medium=cheatsheet&utm_campaign=backlinks) | `=DATEDIF(B2,TODAY(),"Y")` |
| [How to Calculate Hours and Minutes in Excel](https://dataroutine.work/how-to-calculate-hours-and-minutes-in-excel/?utm_source=github&utm_medium=cheatsheet&utm_campaign=backlinks) | `=IF(OR(B2="",C2=""),"",MOD(C2-B2,1)-D2)` |
| [How to Count Words in Excel](https://dataroutine.work/how-to-count-words-in-excel/?utm_source=github&utm_medium=cheatsheet&utm_campaign=backlinks) | `=LEN(TRIM(A2))-LEN(SUBSTITUTE(TRIM(A2)," ",""))+1` |
| [How to De-Duplicate a List in Excel With a Formula](https://dataroutine.work/de-duplicate-in-excel-formula/?utm_source=github&utm_medium=cheatsheet&utm_campaign=backlinks) | `=IFERROR(INDEX($A$2:$A$100,MATCH(0,INDEX(COUNTIF($D$1:D1,$A$2:$A$100)+($A$2:$A$100=""),0),0)),"")` |
| [How to Delete an Excel Row in C# (Interop, ClosedXML)](https://dataroutine.work/c-sharp-excel-delete-row/?utm_source=github&utm_medium=cheatsheet&utm_campaign=backlinks) | `=IF(AND($C2="Discontinued",$D2=0),"DELETE","")` |
| [How to Duplicate a Cell in Excel (Formula and Copy)](https://dataroutine.work/duplicate-a-cell-in-excel/?utm_source=github&utm_medium=cheatsheet&utm_campaign=backlinks) | `=IF($B$2="","",$B$2)` |
| [How to Filter Duplicates in Excel (Show Only Repeats)](https://dataroutine.work/excel-duplicate-filter/?utm_source=github&utm_medium=cheatsheet&utm_campaign=backlinks) | `=FILTER($A$2:$C$100,($A$2:$A$100<>"")*(COUNTIF($A$2:$A$100,$A$2:$A$100)>1),"No duplicates")` |
| [How to Find Duplicate Cells in Excel](https://dataroutine.work/find-duplicate-cells-in-excel/?utm_source=github&utm_medium=cheatsheet&utm_campaign=backlinks) | `=IF(A2="","",IF(COUNTIF($A$2:$A$13,A2)>1,"Duplicate",""))` |
| [How to Find Duplicate Rows in Excel (Across Columns)](https://dataroutine.work/excel-find-duplicate-rows/?utm_source=github&utm_medium=cheatsheet&utm_campaign=backlinks) | `=IF(COUNTA($A2:$C2)=0,"",IF(COUNTIFS($A$2:$A$100,$A2,$B$2:$B$100,$B2,$C$2:$C$100,$C2)>1,"Duplicate","Unique"))` |
| [How to look up a value in another table with Power Query](https://dataroutine.work/excel-power-query-lookup-value-in-another-table/?utm_source=github&utm_medium=cheatsheet&utm_campaign=backlinks) | `=Table.NestedJoin(Orders, {"SKU"}, Costs, {"SKU"}, "CostData", JoinKind.LeftOuter)` |
| [How to Remove Duplicates from a Column in Excel](https://dataroutine.work/excel-column-remove-duplicates/?utm_source=github&utm_medium=cheatsheet&utm_campaign=backlinks) | `=UNIQUE(B2:B50)` |
| [How to Split a Full Name Into Two Columns in Excel](https://dataroutine.work/split-full-name-into-two-columns-excel/?utm_source=github&utm_medium=cheatsheet&utm_campaign=backlinks) | `=IF(TRIM(A2)="","",IFERROR(LEFT(TRIM(A2),FIND(" ",TRIM(A2))-1),TRIM(A2)))` |
| [How to Split Text in a Cell in Excel](https://dataroutine.work/split-text-in-a-cell-excel/?utm_source=github&utm_medium=cheatsheet&utm_campaign=backlinks) | `=TRIM(MID(SUBSTITUTE($A2,"-",REPT(" ",100)),(COLUMNS($B2:B2)-1)*100+1,100))` |
| [How to Use HLOOKUP in Excel](https://dataroutine.work/hlookup-formula-excel/?utm_source=github&utm_medium=cheatsheet&utm_campaign=backlinks) | `=HLOOKUP(B2,$B$5:$F$6,2,0)` |
| [How to Use RemoveDuplicates in Excel VBA](https://dataroutine.work/removeduplicates-vba/?utm_source=github&utm_medium=cheatsheet&utm_campaign=backlinks) | `=SUMPRODUCT(--($A$2:$A$100<>""))-SUMPRODUCT(($A$2:$A$100<>"")/COUNTIF($A$2:$A$100,$A$2:$A$100&""))` |
| [How to Use SUMIF in Excel](https://dataroutine.work/excel-sumif-formula/?utm_source=github&utm_medium=cheatsheet&utm_campaign=backlinks) | `=SUMIF($B$2:$B$100,"Electronics",$C$2:$C$100)` |
| [How to Use the MID Formula in Excel](https://dataroutine.work/mid-formula-in-excel/?utm_source=github&utm_medium=cheatsheet&utm_campaign=backlinks) | `=MID(A2, 5, 6)` |
| [How to Use the WORKDAY Formula in Excel](https://dataroutine.work/workday-excel-formula/?utm_source=github&utm_medium=cheatsheet&utm_campaign=backlinks) | `=WORKDAY(B2, C2, $F$2:$F$10)` |
| [IMPORTRANGE Not Working in Excel? Use This Instead](https://dataroutine.work/importrange-not-working-excel/?utm_source=github&utm_medium=cheatsheet&utm_campaign=backlinks) | `=IF('C:Feeds[Supplier_Feed.xlsx]Prices'!C2="","",'C:Feeds[Supplier_Feed.xlsx]Prices'!C2)` |
| [Split Text to Columns in Excel Like Google Sheets SPLIT](https://dataroutine.work/excel-equivalent-of-google-sheets-split-text-to-columns/?utm_source=github&utm_medium=cheatsheet&utm_campaign=backlinks) | `=IF(A2="","",TEXTSPLIT(A2,",",,TRUE))` |
| [SUMIF in Tableau and Excel: The Formula for Each](https://dataroutine.work/sumif-tableau/?utm_source=github&utm_medium=cheatsheet&utm_campaign=backlinks) | `=SUMIF(tblSales[Region],"West",tblSales[Revenue])` |
| [SUMIF in VBA: WorksheetFunction.SumIf Example](https://dataroutine.work/sum-if-vba/?utm_source=github&utm_medium=cheatsheet&utm_campaign=backlinks) | `=SUMIF($C$2:$C$9,"Shoes",$D$2:$D$9)` |
| [SUMIF with Multiple AND Conditions in Excel](https://dataroutine.work/sumif-multiple-and-conditions-excel/?utm_source=github&utm_medium=cheatsheet&utm_campaign=backlinks) | `=SUMIFS($D$2:$D$100,$B$2:$B$100,"Electronics",$C$2:$C$100,">500")` |
| [Two-Way Lookup in Excel (Row and Column Match)](https://dataroutine.work/two-way-lookup-in-excel/?utm_source=github&utm_medium=cheatsheet&utm_campaign=backlinks) | `=IFNA(INDEX($B$2:$E$7,MATCH($H$2,$A$2:$A$7,0),MATCH($H$3,$B$1:$E$1,0)),"Not found")` |
| [VLOOKUP From Another Sheet in Excel](https://dataroutine.work/vlookup-from-another-sheet/?utm_source=github&utm_medium=cheatsheet&utm_campaign=backlinks) | `=IFNA(VLOOKUP($A2,Prices!$A$2:$D$500,3,FALSE),"Not in price list")` |
| [VLOOKUP with 2 Criteria in Excel](https://dataroutine.work/vlookup-with-2-criteria/?utm_source=github&utm_medium=cheatsheet&utm_campaign=backlinks) | `=INDEX($D$2:$D$100,MATCH(1,($A$2:$A$100=G2)*($B$2:$B$100=H2),0))` |
| [Zero-Based Budget Spreadsheet in Excel (Free Formula)](https://dataroutine.work/zero-based-budget-spreadsheet-excel/?utm_source=github&utm_medium=cheatsheet&utm_campaign=backlinks) | `=ROUND($B$2-SUM($C$5:$C$30),2)` |

## Google Sheets

| Task | Formula |
| --- | --- |
| [Budget Plan in Google Sheets: Formula + Free Template](https://dataroutine.work/budget-plan-google-sheets/?utm_source=github&utm_medium=cheatsheet&utm_campaign=backlinks) | `=IFERROR(SUMIFS(Transactions!$C$2:$C$1000,Transactions!$B$2:$B$1000,A4,Transactions!$D$2:$D$1000,">="&DATE($B$1,1,1),Transactions!$D$2:$D$1000,"<"&DATE($B$1+1,1,1)),0)` |
| [Google Sheet Template for Personal Finance](https://dataroutine.work/google-sheet-template-personal-finance/?utm_source=github&utm_medium=cheatsheet&utm_campaign=backlinks) | `=SUMIFS(Transactions!$D$2:$D$500,Transactions!$B$2:$B$500,$A2,Transactions!$A$2:$A$500,">="&$F$1,Transactions!$A$2:$A$500,"<"&EDATE($F$1,1))` |
| [Google Sheets AVERAGE Formula Not Working: Fixes](https://dataroutine.work/google-sheets-average-formula-not-working/?utm_source=github&utm_medium=cheatsheet&utm_campaign=backlinks) | `=IFERROR(AVERAGE(ARRAYFORMULA(IF($B$2:$B$100="","",IFERROR(VALUE(SUBSTITUTE(SUBSTITUTE(SUBSTITUTE($B$2:$B$100,CHAR(160),""),"$",""),",","")),"")))),"No numbers")` |
| [Google Sheets Conditional Formatting Custom Formula](https://dataroutine.work/google-sheets-conditional-formatting-custom-formula/?utm_source=github&utm_medium=cheatsheet&utm_campaign=backlinks) | `=AND($C2<>"",$C2<$D2,$E2<>"Discontinued")` |
| [Google Sheets Finance Tracker](https://dataroutine.work/google-sheets-finance-tracker/?utm_source=github&utm_medium=cheatsheet&utm_campaign=backlinks) | `=SUMIFS($C$2:$C$1000,$B$2:$B$1000,E2,$D$2:$D$1000,"Expense")` |
| [Google Sheets Formula for Average (AVERAGE, AVERAGEIF)](https://dataroutine.work/google-sheets-formula-for-average/?utm_source=github&utm_medium=cheatsheet&utm_campaign=backlinks) | `=IF(COUNT($C$2:$C$9)=0,"",AVERAGE($C$2:$C$9))` |
| [Google Sheets Formula Not Working? Find the Cause](https://dataroutine.work/google-sheets-formula-not-working/?utm_source=github&utm_medium=cheatsheet&utm_campaign=backlinks) | `=IF(ISBLANK(B2),"empty",IF(ISFORMULA(B2),"real formula",IF(ISNUMBER(B2),"number",IF(LEFT(B2,1)="=","formula stored as text",IF(ISNUMBER(VALUE(TRIM(SUBSTITUTE(B2,CHAR(160)," ")))),"number stored as text","text")))))` |
| [Google Sheets IMPORTRANGE Not Working: Fixes](https://dataroutine.work/google-sheets-importrange-not-working/?utm_source=github&utm_medium=cheatsheet&utm_campaign=backlinks) | `=IMPORTRANGE("https://docs.google.com/spreadsheets/d/YOUR_SHEET_ID/edit","Supplier Feed!A1:D500")` |
| [How to Add a Calculated Field in a Google Sheets Pivot Table](https://dataroutine.work/calculated-field-pivot-table-google-sheets/?utm_source=github&utm_medium=cheatsheet&utm_campaign=backlinks) | `=IF(SUM(Revenue)=0,0,(SUM(Revenue)-SUM(Cost))/SUM(Revenue))` |
| [How to Delete Duplicates in Google Sheets](https://dataroutine.work/delete-duplicates-in-google-sheets/?utm_source=github&utm_medium=cheatsheet&utm_campaign=backlinks) | `=UNIQUE(A2:C100)` |
| [How to Do a Lookup in Google Sheets](https://dataroutine.work/google-sheet-lookup/?utm_source=github&utm_medium=cheatsheet&utm_campaign=backlinks) | `=VLOOKUP(A2,$F$2:$H$50,3,FALSE)` |
| [How to Find Duplicates in Google Sheets with a Formula](https://dataroutine.work/google-sheets-duplicate-formula/?utm_source=github&utm_medium=cheatsheet&utm_campaign=backlinks) | `=IF(COUNTIF($B$2:$B$100,B2)>1,"Duplicate","")` |
| [How to Highlight Duplicates in Google Sheets](https://dataroutine.work/google-sheets-highlight-duplicates-conditional-formatting/?utm_source=github&utm_medium=cheatsheet&utm_campaign=backlinks) | `=AND(B2"",COUNTIF($B$2:$B$100,B2)>1)` |
| [How to Split a Cell in Google Sheets (SPLIT Formula)](https://dataroutine.work/split-a-cell-in-google-sheets/?utm_source=github&utm_medium=cheatsheet&utm_campaign=backlinks) | `=SPLIT(A2, " \| ", FALSE, FALSE)` |
| [How to Split Text to Columns in Google Sheets](https://dataroutine.work/split-text-to-columns-google-sheets/?utm_source=github&utm_medium=cheatsheet&utm_campaign=backlinks) | `=ARRAYFORMULA(SPLIT(A2:A100, ", ", FALSE))` |
| [How to Sum a Range in Google Sheets](https://dataroutine.work/sum-range-google-sheets/?utm_source=github&utm_medium=cheatsheet&utm_campaign=backlinks) | `=SUM(D2:D7)` |
| [How to Use IFERROR in Google Sheets](https://dataroutine.work/iferror-google-sheets/?utm_source=github&utm_medium=cheatsheet&utm_campaign=backlinks) | `=IFERROR(VLOOKUP(A2,$E$2:$F$200,2,0),"Not found")` |
| [How to Use the TRIM Function in Google Sheets](https://dataroutine.work/trim-function-google-sheets/?utm_source=github&utm_medium=cheatsheet&utm_campaign=backlinks) | `=ARRAYFORMULA(TRIM(SUBSTITUTE(A2:A200,UNICHAR(160)," ")))` |
| [How to Use VLOOKUP in Google Sheets](https://dataroutine.work/google-sheets-vlookup/?utm_source=github&utm_medium=cheatsheet&utm_campaign=backlinks) | `=VLOOKUP(A2,$F$2:$H$50,3,FALSE)` |
| [How to Write Formulas in Google Sheets](https://dataroutine.work/google-sheets-formula-guide/?utm_source=github&utm_medium=cheatsheet&utm_campaign=backlinks) | `=SUMIFS(D2:D100,B2:B100,"Footwear",C2:C100,">"&DATE(2024,1,1))` |
| [Mortgage Calculator in Google Sheets](https://dataroutine.work/mortgage-calculator-google-sheet/?utm_source=github&utm_medium=cheatsheet&utm_campaign=backlinks) | `=PMT(B4/12, B5*12, -B3)` |
| [VLOOKUP Between 2 Sheets in Google Sheets](https://dataroutine.work/vlookup-between-2-sheets-google-sheets/?utm_source=github&utm_medium=cheatsheet&utm_campaign=backlinks) | `=VLOOKUP(A2, Inventory!$A$2:$D$500, 3, FALSE)` |
| [Yearly Budget Template for Google Sheets](https://dataroutine.work/yearly-budget-template-google-sheets/?utm_source=github&utm_medium=cheatsheet&utm_campaign=backlinks) | `=SUMIFS($C$2:$C$500,$A$2:$A$500,Dashboard!$B5,$B$2:$B$500,Dashboard!C$4)` |

## Notion

| Task | Formula |
| --- | --- |
| [Habit Tracker in Notion: Formula + Free Template](https://dataroutine.work/habit-tracker-notion/?utm_source=github&utm_medium=cheatsheet&utm_campaign=backlinks) | `if(prop("Done"), dateBetween(now(), prop("Date"), "days"), 0)` |
| [Notion Templates for Students: Build Your Own](https://dataroutine.work/notion-templates-for-student/?utm_source=github&utm_medium=cheatsheet&utm_campaign=backlinks) | `=if(prop("Due Date") == "", "No date", if(dateBetween(prop("Due Date"), now(), "days") < 0, "Overdue", if(dateBetween(prop("Due Date"), now(), "days") == 0, "Due today", "Due in " + format(dateBetween(prop("Due Date"), now(), "days")) + " days")))` |

## More guides

- [Calendar in Excel VBA: Date Picker or Generated Grid?](https://dataroutine.work/calendar-vba-excel-date-picker-or-generated-calendar/?utm_source=github&utm_medium=cheatsheet&utm_campaign=backlinks)
- [Check If a Value Exists in Another Column in Excel](https://dataroutine.work/check-if-value-exists-in-another-column/?utm_source=github&utm_medium=cheatsheet&utm_campaign=backlinks)
- [CONCAT vs CONCATENATE in Google Sheets: Which to Use](https://dataroutine.work/concat-google-sheets/?utm_source=github&utm_medium=cheatsheet&utm_campaign=backlinks)
- [Conditional Formatting Based on Another Cell in Google Sheets](https://dataroutine.work/google-sheets-conditional-formatting-based-on-another-cell/?utm_source=github&utm_medium=cheatsheet&utm_campaign=backlinks)
- [Conditional Formatting in Google Sheets on Mobile](https://dataroutine.work/conditional-formatting-google-sheets-mobile/?utm_source=github&utm_medium=cheatsheet&utm_campaign=backlinks)
- [Conditional Formatting in Google Sheets: Which Rule to Use](https://dataroutine.work/conditional-formatting-google-sheets-which-rule-type/?utm_source=github&utm_medium=cheatsheet&utm_campaign=backlinks)
- [Conditional Formatting Rules in Excel Explained](https://dataroutine.work/conditional-formatting-rules-excel/?utm_source=github&utm_medium=cheatsheet&utm_campaign=backlinks)
- [Does Excel Have a QUERY Function Like Google Sheets?](https://dataroutine.work/query-function-excel-equivalent/?utm_source=github&utm_medium=cheatsheet&utm_campaign=backlinks)
- [EOMONTH in Tableau: There Isn't One, Here's the Fix](https://dataroutine.work/eomonth-tableau/?utm_source=github&utm_medium=cheatsheet&utm_campaign=backlinks)
- [Google Apps Script for Docs: What Excel Users Need to Know](https://dataroutine.work/google-apps-script-doc-vs-excel-automation/?utm_source=github&utm_medium=cheatsheet&utm_campaign=backlinks)
- [Google Apps Script for Google Forms: What It Can Do](https://dataroutine.work/google-apps-script-for-google-forms/?utm_source=github&utm_medium=cheatsheet&utm_campaign=backlinks)
- [Google Apps Script Web App: Build One or Use Excel?](https://dataroutine.work/google-apps-script-web-app-excel-alternative/?utm_source=github&utm_medium=cheatsheet&utm_campaign=backlinks)
- [Google Sheets Conditional Formatting: What It Can't Do](https://dataroutine.work/google-sheets-conditional-formatting-limits-helper-column/?utm_source=github&utm_medium=cheatsheet&utm_campaign=backlinks)
- [Google Sheets Functions: Which Ones Actually Matter](https://dataroutine.work/google-sheets-functions-overview/?utm_source=github&utm_medium=cheatsheet&utm_campaign=backlinks)
- [Google Sheets vs Excel: Which Should You Use?](https://dataroutine.work/google-sheets-vs-excel/?utm_source=github&utm_medium=cheatsheet&utm_campaign=backlinks)
- [Google Sheets: If Not Empty](https://dataroutine.work/google-sheets-if-not-empty/?utm_source=github&utm_medium=cheatsheet&utm_campaign=backlinks)
- [How DATEDIF Works in Excel (and When It Breaks)](https://dataroutine.work/datedif-excel/?utm_source=github&utm_medium=cheatsheet&utm_campaign=backlinks)
- [How the YEAR Function Works in Excel](https://dataroutine.work/excel-year-function/?utm_source=github&utm_medium=cheatsheet&utm_campaign=backlinks)
- [How to Add a Total to a Pivot Table in Excel](https://dataroutine.work/add-total-to-pivot-table-excel/?utm_source=github&utm_medium=cheatsheet&utm_campaign=backlinks)
- [How to Add Data to a Pivot Table in Excel](https://dataroutine.work/how-to-add-data-to-pivot-table-excel/?utm_source=github&utm_medium=cheatsheet&utm_campaign=backlinks)
- [How to Add Multiple Sheets to a Pivot Table in Google Sheets](https://dataroutine.work/add-multiple-sheets-to-pivot-table-google-sheets/?utm_source=github&utm_medium=cheatsheet&utm_campaign=backlinks)
- [How to Concatenate With a Separator in Google Sheets](https://dataroutine.work/google-sheets-concatenate-with-separator/?utm_source=github&utm_medium=cheatsheet&utm_campaign=backlinks)
- [How to Conditional Format in Google Sheets](https://dataroutine.work/conditional-format-in-google-sheets/?utm_source=github&utm_medium=cheatsheet&utm_campaign=backlinks)
- [How to Import a CSV into Google Sheets](https://dataroutine.work/csv-to-google-sheets/?utm_source=github&utm_medium=cheatsheet&utm_campaign=backlinks)
- [How to Make a Pivot Table in Excel](https://dataroutine.work/how-to-make-a-pivot-table-in-excel/?utm_source=github&utm_medium=cheatsheet&utm_campaign=backlinks)
- [How to Make a Pivot Table in Google Sheets](https://dataroutine.work/how-to-make-a-pivot-table-in-google-sheets/?utm_source=github&utm_medium=cheatsheet&utm_campaign=backlinks)
- [How to Multiply in Google Sheets](https://dataroutine.work/how-to-multiply-in-google-sheets/?utm_source=github&utm_medium=cheatsheet&utm_campaign=backlinks)
- [How to Name a Pivot Table in Excel](https://dataroutine.work/how-to-name-pivot-table/?utm_source=github&utm_medium=cheatsheet&utm_campaign=backlinks)
- [How to Run a Pivot Table Again (Refresh) in Excel](https://dataroutine.work/run-a-pivot-table-again-refresh-excel/?utm_source=github&utm_medium=cheatsheet&utm_campaign=backlinks)
- [How to Separate Numbers from Text in Excel](https://dataroutine.work/excel-separate-numbers-from-text/?utm_source=github&utm_medium=cheatsheet&utm_campaign=backlinks)
- [How to Use a Dropdown List With QUERY in Google Sheets](https://dataroutine.work/google-sheets-query-drop-down-list/?utm_source=github&utm_medium=cheatsheet&utm_campaign=backlinks)
- [How to Use AVERAGEIF in Google Sheets](https://dataroutine.work/averageif-in-google-sheets/?utm_source=github&utm_medium=cheatsheet&utm_campaign=backlinks)
- [How to Use IF with Dates in Excel](https://dataroutine.work/excel-if-date/?utm_source=github&utm_medium=cheatsheet&utm_campaign=backlinks)
- [How to Use QUERY in Google Sheets](https://dataroutine.work/google-sheets-query-function/?utm_source=github&utm_medium=cheatsheet&utm_campaign=backlinks)
- [How to Use think-cell in Excel](https://dataroutine.work/how-to-use-thinkcell-in-excel/?utm_source=github&utm_medium=cheatsheet&utm_campaign=backlinks)
- [IF and MATCH in Google Sheets: Which Formula to Use](https://dataroutine.work/if-match-google-sheets/?utm_source=github&utm_medium=cheatsheet&utm_campaign=backlinks)
- [Power Query in Google Sheets: What You Actually Get](https://dataroutine.work/power-query-google-sheets/?utm_source=github&utm_medium=cheatsheet&utm_campaign=backlinks)
- [VBA DateSerial: When to Use It Instead of CDate](https://dataroutine.work/vba-dateserial/?utm_source=github&utm_medium=cheatsheet&utm_campaign=backlinks)
- [VBA EOMONTH: How to Get the Last Day of a Month](https://dataroutine.work/vba-eomonth/?utm_source=github&utm_medium=cheatsheet&utm_campaign=backlinks)
- [Weekday in VBA: Weekday(), Format or WeekdayName?](https://dataroutine.work/weekday-vba/?utm_source=github&utm_medium=cheatsheet&utm_campaign=backlinks)
- [What Can Google Apps Script Do in Google Sheets?](https://dataroutine.work/google-apps-script-google-sheets/?utm_source=github&utm_medium=cheatsheet&utm_campaign=backlinks)

---

Found a formula that does not work in your version? Open an issue with the version and locale.
