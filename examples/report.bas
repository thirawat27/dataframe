' A sales report: a table from CSV text, five charts as SVG and PNG, and an Excel
' workbook with two sheets that is read back. At the end the table and a chart become a page
' of a PDF, made with pagecraft.
'   qbit install dataframe pagecraft
'   qb examples/report.bas && ./examples/report
$CONSOLE:ONLY
'$IMPORT:'dataframe_analysis'
'$IMPORT:'pagecraft'
DEFLNG A-Z
nl$ = CHR$(10)
sales = DF_ParseCSV("month,north,south,east" + nl$ + "Jan,120,80,45" + nl$ + "Feb,135,95,52" + nl$ + "Mar,150,90,61" + nl$ + "Apr,142,110,70" + nl$ + "May,168,125,66" + nl$ + "Jun,181,140,79" + nl$)
DF_Print sales

' one call: a chart of columns, named after them
DF_Plot sales, "line", "month", "north, south, east", "sales_line.svg", "Sales by month"
DF_Plot sales, "bar", "month", "north, south, east", "sales_bar.png", "Sales by month"

' a chart handle for more control
c = DF_Chart("stacked", "Total sales")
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

' PDF: the chart that is saved above, and the table with a row of totals
total = DF_Compute(sales, "total", "north + south + east")
PdfNew "A4"
PdfTitle "Sales by month"
PdfFooter "", "", "Page {page} of {pages}"
PdfPage
PdfFont "Helvetica-Bold", 20
PdfPrint "Sales by month"
PdfSpace 4
PdfImage "sales_bar.png", PdfX, PdfY, 140
PdfSpace 94
PdfFont "Helvetica", 11
PdfTableStripes 244, 246, 250
PdfTable "30, 25, 25, 25, 25", "left, right, right, right, right"
PdfTableHeader Cells$(total, -1)
FOR r = 0 TO DF_Rows(total) - 1
    PdfRow Cells$(total, r)
NEXT
PdfFont "Helvetica-Bold", 11
PdfRow "Total|" + LTRIM$(STR$(DF_Stat(total, "north", "sum"))) + "|" + LTRIM$(STR$(DF_Stat(total, "south", "sum"))) + "|" + LTRIM$(STR$(DF_Stat(total, "east", "sum"))) + "|" + LTRIM$(STR$(DF_Stat(total, "total", "sum")))
PdfTableEnd
PdfSave "report.pdf"

' A row of the frame as pagecraft wants it, "Jan|120|80"; row -1 is the names.
FUNCTION Cells$ (df AS LONG, r AS LONG)
    DIM i AS LONG, s AS STRING
    FOR i = 0 TO DF_Cols(df) - 1
        IF i > 0 THEN s = s + "|"
        IF r < 0 THEN s = s + DF_Name$(df, i) ELSE s = s + DF_GetText$(df, r, DF_Name$(df, i))
    NEXT
    Cells$ = s
END FUNCTION
