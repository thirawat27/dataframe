' A year of orders: dates written day first, totals by month, a table of city by quarter,
' a running mean, and charts of all that. Then the same table as Excel with formats, as JSON
' and as Markdown.
'   qbit install dataframe
'   qb examples/explore.bas && ./examples/explore
$CONSOLE:ONLY
'$IMPORT:'dataframe_analysis'
'$IMPORT:'dataframe_files'
DEFLNG A-Z

' the orders, made up: arrays become columns
n = 400
DIM day(1 TO n) AS STRING, city(1 TO n) AS STRING, qty(1 TO n) AS DOUBLE, price(1 TO n) AS DOUBLE
days = DF_DateRange("day", "2025-01-01", "2025-12-31")
RANDOMIZE USING 2025
FOR i = 1 TO n
    k = INT(RND * 365)
    d$ = DF_GetText$(days, k, "day")
    day(i) = RIGHT$(d$, 2) + "/" + MID$(d$, 6, 2) + "/" + LEFT$(d$, 4)
    city(i) = MID$("BKKCNXHKT", INT(RND * 3) * 3 + 1, 3)
    price(i) = 40 + INT(RND * 60)
    qty(i) = 1 + INT(20 - price(i) / 8 + RND * 6 + k / 60)
NEXT
df = DF_AddTexts(DF_AddTexts(DF_New, "day", day()), "city", city())
df = DF_AddNumbers(DF_AddNumbers(df, "price", price()), "qty", qty())

' as 2025-12-31 the date 31/12/2025 sorts and computes
df = DF_Sort(DF_ToDate(df, "day", "dd/mm/yyyy"), "day")
df = DF_Map(df, "town", "city", "BKK = Bangkok, CNX = Chiang Mai, HKT = Phuket")
df = DF_Compute(df, "sales", "price * qty")
df = DF_Compute(df, "size", "if(sales >= 1000, 'large', if(sales >= 500, 'medium', 'small'))")
df = DF_Compute(df, "written", "datetext(day, 'ddd d mmm yyyy')")
DF_Print DF_Head(df, 5)
DF_Print DF_Describe(df)

' a row for each month, the rounded mean of the last three beside it, and the change
m = DF_Resample(df, "day", "month", "sales:sum as sales, qty:sum as pieces")
m = DF_Rolling(m, "mean3", "sales", 3)
m = DF_Compute(m, "mean3", "round(mean3)")
m = DF_PctChange(m, "change", "sales")
m = DF_Compute(m, "month", "datetext(day, 'mmm')")
PRINT DF_ToMarkdown$(DF_Select(m, "month, sales, pieces, mean3"))

' town by quarter, with totals; and how the numbers go together
p = DF_Pivot(DF_Compute(df, "quarter", "'Q' & quarter(day)"), "town", "quarter", "sales:sum", -1)
DF_Print p
DF_Print DF_Corr(DF_Select(df, "price, qty, sales"))

DF_Plot m, "area", "month", "sales, mean3", "months.svg", "Sales by month"
DF_Plot DF_Filter(DF_Drop(p, "All"), "town <> 'All'"), "heatmap", "town", "Q1, Q2, Q3, Q4", "quarters.svg", "Sales by quarter"
DF_Plot df, "box", "town", "sales", "spread.svg", "Sales of one order"
DF_Plot DF_GroupBy(df, "town", "sales:sum as sales"), "hbar", "town", "sales", "towns.svg", "Total sales"
c = DF_Chart("scatter", "Price and pieces")
DF_ChartFrame c, df, "price", "qty"
DF_ChartLabels c, "Price", "Pieces"
DF_ChartTrend c, 1
DF_ChartSave c, "trend.svg"
DF_ChartFree c

DF_AddSheet df, "Orders", "", "day:date, price:money, sales:money", "freeze, filter"
DF_AddSheet m, "Months", "", "day:`mmm yyyy`, sales:int, mean3:money, change:percent", "freeze"
DF_SaveSheets "orders.xlsx"
DF_Save m, "months.json"
PRINT DF_ToJSON$(DF_Head(DF_Select(m, "day, sales"), 2))
