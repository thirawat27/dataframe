' The price of a share over two years (made up): moving means, the change of each day, the
' deepest fall and the best months, with two charts and an Excel file.
'   qbit install dataframe
'   qb examples/prices.bas && ./examples/prices
$CONSOLE:ONLY
'$IMPORT:'dataframe_analysis'
'$IMPORT:'dataframe_files'
DEFLNG A-Z
df = DF_DateRange("day", "2024-01-01", "2025-12-31")
df = DF_Filter(df, "weekday(day) <= 5") ' the exchange is closed at weekends
n = DF_Rows(df)
DIM price(1 TO n) AS DOUBLE
RANDOMIZE USING 11
p# = 100
FOR i = 1 TO n
    p# = p# * (1.0006 + (RND + RND + RND - 1.5) * .025)
    price(i) = INT(p# * 100 + .5) / 100
NEXT
df = DF_AddNumbers(df, "price", price())

df = DF_Rolling(df, "mean20", "price", 20)
df = DF_Rolling(df, "mean100", "price", 100)
df = DF_Ewm(df, "smooth", "price", 10)
df = DF_PctChange(df, "change", "price")
' how far the price is below the highest one so far
df = DF_Cumulative(df, "top", "price", "max")
df = DF_Compute(df, "fall", "price / top - 1")
DF_Print DF_Tail(DF_Compute(DF_Select(df, "day, price, mean20, mean100, smooth"), "smooth", "round(smooth * 100) / 100"), 5)

PRINT "from"; price(1); "to"; price(n)
PRINT "the deepest fall:"; CINT(DF_Stat(df, "fall", "min") * 1000) / 10; "%"
PRINT "one day in twenty is worse than"; CINT(DF_Quantile(df, "change", .05) * 1000) / 10; "%"

m = DF_Resample(df, "day", "month", "price:last as price")
m = DF_PctChange(m, "change", "price")
m = DF_Compute(m, "month", "datetext(day, 'mmm yyyy')")
PRINT "The best months:"
DF_Print DF_Head(DF_Select(DF_Sort(m, "change", -1), "month, price, change"), 3)

DF_Plot df, "line", "day", "price, mean20, mean100", "price.svg", "Price and its means"
DF_Plot df, "area", "day", "fall", "fall.svg", "Below the top"
DF_AddSheet DF_Select(df, "day, price, change, fall"), "Days", "", "day:date, price:money, change:percent, fall:percent", "freeze, filter"
DF_AddSheet DF_Select(m, "month, price, change"), "Months", "", "price:money, change:percent", "freeze"
DF_SaveSheets "prices.xlsx"
PRINT "wrote price.svg, fall.svg and prices.xlsx"
