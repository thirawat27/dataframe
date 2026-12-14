' A sales report: a table from CSV text, five charts as SVG and PNG, and an Excel
' workbook with two sheets that is read back.
'   qbit install dataframe
'   qb examples/report.bas && ./examples/report
$CONSOLE:ONLY
'$IMPORT:'dataframe'
DEFLNG A-Z
nl$ = CHR$(10)
sales = DF_ParseCSV("month,north,south,east" + nl$ + "Jan,120,80,45" + nl$ + "Feb,135,95,52" + nl$ + "Mar,150,90,61" + nl$ + "Apr,142,110,70" + nl$ + "May,168,125,66" + nl$ + "Jun,181,140,79" + nl$)
DF_Print sales

' one call: a chart of columns, named after them
DF_Plot sales, "line", "month", "north, south, east", "sales_line.svg", "Sales by month"
DF_Plot sales, "bar", "month", "north, south, east", "sales_bar.png", "Sales by month"

' a chart handle for more control
c = DF_Chart("stacked", "ยอดขายรวม (Total sales)")
DF_ChartFrame c, sales, "month", "north, south, east"
DF_ChartLabels c, "Month", "Units"
DF_ChartColors c, "#1b9e77, #d95f02, #7570b3"
DF_ChartSize c, 720, 420
DF_ChartSave c, "sales_stacked.svg"
DF_ChartSave c, "sales_stacked.png"
DF_ChartFree c

' arrays: a pie and a histogram
DIM share(1 TO 3) AS DOUBLE
share(1) = 931: share(2) = 640: share(3) = 373
p = DF_Chart("pie", "Share of the year")
DF_ChartCategories p, "North" + nl$ + "South" + nl$ + "East"
DF_ChartSeries p, "units", share()
DF_ChartSave p, "sales_pie.png"
DF_ChartFree p

DIM heights(1 TO 200) AS DOUBLE
RANDOMIZE 7
FOR i = 1 TO 200
    heights(i) = 165 + 8 * (RND + RND + RND - 1.5) * 2
NEXT
hgt = DF_Chart("hist", "Heights")
DF_ChartSeries hgt, "height", heights()
DF_ChartBins hgt, 12
DF_ChartLabels hgt, "cm", "people"
DF_ChartSave hgt, "heights.svg"
DF_ChartFree hgt

' Excel: two sheets in one workbook, then read one back by name
DF_AddSheet sales, "Sales"
DF_AddSheet DF_GroupBy(DF_ParseCSV("region,units" + nl$ + "North,931" + nl$ + "South,640" + nl$ + "East,373" + nl$), "region", "units:sum"), "Totals"
DF_SaveSheets "report.xlsx"
PRINT DF_XLSXSheets$("report.xlsx")
DF_Print DF_ReadXLSX("report.xlsx", "Totals")
