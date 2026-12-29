# PR. 2 Analyzer --- Sales & Customer Analysis Project

## Project Overview

PR. 2 Analyzer is an Excel-based sales and customer analysis project. It
uses customer order data to study sales, profit, discounts, customer
value, and monthly business performance. The workbook includes formulas,
analysis sheets, charts, and a dashboard to make the results easier to
understand.

## Project Objectives

-   Highlight the top 10 customers by total purchase.
-   Study how different discount rates may affect estimated profit.
-   Analyze the relationship between sales and profit using linear
    regression.
-   Calculate descriptive statistics for sales, quantity, discount, and
    profit.
-   Track monthly sales and profit growth.
-   Identify valuable customers using Excel lookup and ranking formulas.
-   Present important business information using charts and a dashboard.

## Workbook Sheets

  -----------------------------------------------------------------------
  Sheet                               Purpose
  ----------------------------------- -----------------------------------
  **Dashboard**                       Displays key performance
                                      indicators, sales by region and
                                      product category, and monthly sales
                                      trends.

  **Raw Data**                        Contains the customer order records
                                      used by the analysis.

  **Customer Analysis**               Calculates each customer's total
                                      purchase, total profit, order
                                      count, customer name, and value
                                      rank.

  **What-If Analysis**                Compares estimated profit under
                                      different discount-rate scenarios.

  **Descriptive Stats**               Calculates count, mean, median,
                                      standard deviation, minimum,
                                      maximum, and sum.

  **Monthly Analysis**                Summarizes monthly sales and profit
                                      and shows sales-growth direction
                                      with arrows.

  **Regression**                      Calculates the slope, intercept,
                                      R-squared, and correlation for
                                      Profit versus Sales, and includes
                                      Data Analysis Toolpak guidance.

  **Read Me**                         Provides basic instructions for
                                      using the workbook.
  -----------------------------------------------------------------------

## Data Columns

The **Raw Data** sheet uses these fields:

-   `Customer_ID` --- customer identification code
-   `Customer_Name` --- customer name
-   `Region` --- sales region
-   `Product_Category` --- product category
-   `Sales` --- sales amount
-   `Quantity` --- quantity purchased
-   `Discount` --- discount rate
-   `Order_Date` --- date of the order
-   `Profit` --- profit amount
-   `Timestamp` --- current date and time generated with Excel's `NOW()`
    function

## Main Excel Formulas

Examples of formulas used in the workbook:

``` excel
=SUMIF('Raw Data'!$A$2:$A$201,A2,'Raw Data'!$E$2:$E$201)
```

Adds sales for the customer ID in the selected row.

``` excel
=INDEX('Raw Data'!$B$2:$B$201,MATCH(A2,'Raw Data'!$A$2:$A$201,0))
```

Finds a customer name by matching the customer ID.

``` excel
=RANK(B2,$B$2:$B$31,0)
```

Ranks customers by total purchase, with the highest purchase receiving
rank 1.

``` excel
=NOW()
```

Returns the current date and time. Excel may recalculate this value when
the workbook recalculates.

``` excel
=SLOPE('Raw Data'!I2:I201,'Raw Data'!E2:E201)
```

Calculates the regression slope for Profit against Sales.

Other formulas include `SUM`, `AVERAGE`, `MEDIAN`, `STDEV.S`, `MIN`,
`MAX`, `COUNT`, `COUNTIF`, `SUMIFS`, `INTERCEPT`, `RSQ`, and `CORREL`.

## How to Use the Project

1.  Open `PR_2_Analyzer_Project.xlsx` in Microsoft Excel.
2.  Go to the **Raw Data** sheet and check that the source records are
    complete.
3.  Enter any missing source records in their matching blank rows, using
    columns A to I.
4.  Keep the column order and data types consistent. Enter dates as real
    Excel dates and discounts as percentage values.
5.  Review the **Customer Analysis** sheet to compare customers by total
    purchase and rank.
6.  Change the discount rates in column B of **What-If Analysis** to
    test different scenarios.
7.  Review the **Descriptive Stats**, **Monthly Analysis**, and
    **Regression** sheets.
8.  Open the **Dashboard** to view the main KPIs and charts.
9.  If formulas do not update, use **Formulas → Calculation Options →
    Automatic**, then press `Ctrl + Alt + F9` to force recalculation.

## Data Completeness Note

The workbook currently contains **154 of the 200 source records**
transcribed from the supplied screenshots. The remaining rows are
intentionally blank because their original values were not available in
the screenshots. Add the missing original records to the blank rows in
**Raw Data**, columns A to I, before relying on final totals, rankings,
statistics, regression results, or dashboard figures.

Do not treat the blank rows as zero-value orders or as complete source
data.

## Data Analysis Toolpak --- Linear Regression

To run the Excel Analysis Toolpak regression:

1.  Enable the Analysis ToolPak if it is not already available: **File →
    Options → Add-ins**.
2.  At the bottom, select **Excel Add-ins** and click **Go**.
3.  Tick **Analysis ToolPak** and click **OK**.
4.  Open **Data → Data Analysis → Regression**.
5.  Set the **Input Y Range** to the Profit values in column I.
6.  Set the **Input X Range** to the Sales values in column E.
7.  Tick **Labels** only if the selected ranges include the column
    headings.
8.  Choose an output location and click **OK**.

The workbook's Regression sheet also calculates regression summary
values with Excel formulas.

## Notes and Assumptions

-   The What-If sheet estimates profit by scaling the observed profit in
    proportion to the change in discount rate. It is a scenario
    estimate, not a guarantee of actual profit.
-   The regression analysis treats Sales as the independent variable (X)
    and Profit as the dependent variable (Y).
-   The `NOW()` function is volatile, so timestamps can change when
    Excel recalculates the workbook.
-   Charts and summary results depend on the completeness and accuracy
    of the Raw Data sheet.

## Software

-   Microsoft Excel (recommended)
-   Excel formulas, charts, conditional formatting, and Analysis ToolPak

## Conclusion

This project demonstrates how Microsoft Excel can be used for customer
analysis, sales reporting, what-if analysis, descriptive statistics,
regression, and dashboard creation. It brings the main calculations and
visual summaries into one workbook to support basic business
decision-making.
