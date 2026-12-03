# Superstore Sales Analysis using MS Excel

This repository has my MS Excel project, which I did as part of the Jobaaj program. I took the Superstore sales dataset and worked through 12 modules in Excel, from basic formulas to Pivot Tables, lookups, consolidation and VBA macros. I also cleaned the data and looked for some business insights at the end.

## About the Project

The dataset is the Sample Superstore data. It has the order history of a US store that sells Furniture, Office Supplies and Technology products, around 10,000 orders from 2014 to 2017. Each order has the date, customer segment, region, category, sales, quantity, discount and profit.

Overall the store made about $2.3 million in sales and $286K in profit, so the profit margin is roughly 12.5%.

## Project Requirements

The assignment had 12 sections with 5 tasks in each. Basically I had to:

1. Answer every task in Excel using the Superstore data, with the question written above the answer.
2. Use formulas instead of typing in results, so the answers update if the data changes.
3. Clean the data first without losing any real records.
4. Write a short explanation wherever a task asks to compare or explain.
5. Record, edit and run VBA macros, so the file is saved as .xlsm.

You need Excel on Windows to open it, and you have to click Enable Content or the macros won't run.

## Tools and Technologies

1. Microsoft Excel
2. Power Query for importing and cleaning
3. Excel Tables
4. Formulas like IF, IFERROR, VLOOKUP, HLOOKUP, INDEX MATCH, COUNTIFS, SUMIFS, SUBTOTAL, DATEDIF, TRIM and POWER
5. Pivot Tables
6. Conditional Formatting
7. Sort, Filter, Remove Duplicates, Text to Columns, Go To Special, Find and Replace and Consolidate
8. VBA Macros

## My Process

1. First I went through the Orders, Returns and People sheets to understand the columns and how they connect.
2. Then I cleaned the Orders sheet. There were no missing values, so I didn't have to fill anything in, but I did find some problems:
   1. 449 postal codes had lost their leading zero (5408 instead of 05408). I fixed these in Power Query and kept them as text.
   2. 273 product names had hidden or extra spaces, which was stopping lookups from matching.
   3. The Revenue column was Sales × Quantity, but Sales is already the total for the line, so it was counting quantity twice. I replaced it with Unit Price.
   4. The Returns and People sheets had their headers sitting in the first row of data, so I fixed that too.
   5. One order line shows up twice with different Row IDs, and 32 product IDs have two different product names. I flagged these and kept them because I couldn't be sure they were actual mistakes.

   No rows were deleted, so the totals are the same before and after cleaning.
3. After that I answered all the tasks section by section, one sheet for each (Sec_1 to Sec_12).
4. I added a few checks to make sure my answers were right, like comparing the consolidated total with a SUMIFS on the Orders sheet. They matched.
5. For the macro part I recorded a formatting macro and then edited it in the VBA editor so it always formats the correct table. It runs from a button, with Ctrl+Shift+F, and when the file opens.
6. Lastly I used Pivot Tables and SUMIFS to see where the store makes and loses money.

## Insights

1. Sales and profit went up every year. Profit almost doubled between 2014 and 2017 (from about $50K to $93K), and sales grew around 15% a year.
2. October to December is the busiest time, with close to 40% of the year's sales. November is the best month.
3. **Technology is the best category**, with the most sales and a margin of about 17%. Copiers and Phones make the most profit.
4. Furniture sells almost as much as Technology but barely makes any profit, only about 2.5%. Tables actually lose money (around $17.7K).
5. **Discounts are the biggest reason for losses.** Orders with no discount never lost money, but once the discount goes above 20% the store ends up losing money overall. Most of the loss making orders had a discount of 30% or more.
6. The Central region has the lowest margin. Texas, Ohio and Pennsylvania lose the most, while California and New York make the most.
7. Home Office is the smallest customer segment but gives the best margin.

## Recommendations

1. **Limit discounts to around 20%.** Above that, almost every order loses money.
2. Look again at the pricing of Tables and Bookcases. Either the price, the discount or the shipping cost has to change, because right now they lose money.
3. Plan stock and marketing before October so the store is ready for the busy last quarter.
4. Check what's happening in Texas, Ohio and Pennsylvania. My guess is heavy discounting, since that is the pattern everywhere else.
5. Push Technology products more, maybe by bundling them with Furniture.
6. Fix data issues at the source, like saving postal codes as text and giving every product its own ID.

## What I want to add next

I'd like to make a proper dashboard with slicers for year, region and category, and also use the Returns sheet to see which products get returned the most.

## Files

1. MSExcelProject1.xlsm: the workbook with all 12 sections, the cleaned data and the macros
2. README.md: this file

Note: one task asked for 5 years of revenue, but the data only has 4 years (2014 to 2017), so I used those 4 instead of making up a year.

## Author

Manisha Mali

LinkedIn: [www.linkedin.com/in/manisha-mali-970b44129](https://www.linkedin.com/in/manisha-mali-970b44129)

Feel free to connect with me on LinkedIn if you have any feedback.
