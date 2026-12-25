' dataframe with qbtest and siamtext in one program: arrays in and out of a frame, windows,
' reshaping, dates in Thai as siamtext writes them, a table in the columns of siamtext.
$CONSOLE:ONLY
'$IMPORT:'dataframe_analysis'
'$IMPORT:'siamtext'
'$IMPORT:'qbtest'
DEFLNG A-Z
TestTiming 0
nl$ = CHR$(10)

DIM sold(1 TO 5) AS DOUBLE, day(1 TO 5) AS STRING
FOR i = 1 TO 5
    sold(i) = i * 10
    day(i) = "2024-04-" + RIGHT$("0" + LTRIM$(STR$(10 + i)), 2)
NEXT
df = DF_AddTexts(DF_AddNumbers(DF_New, "sold", sold()), "day", day())

Test "arrays go in and come back"
REDIM n(0) AS DOUBLE, t(0) AS STRING
DF_GetNumbers df, "sold", n()
DF_GetTexts df, "day", t()
ExpectEqual UBOUND(n), 4
ExpectEqual n(4), 50
ExpectText t(0), "2024-04-11"
DF_GetTexts df, "sold", t()
ExpectText t(1), "20"

Test "a rolling mean needs a whole window"
r = DF_Rolling(df, "avg", "sold", 3)
DF_GetNumbers r, "avg", n()
Expect n(1) <> n(1), "missing"
ExpectNear n(2), 20
ExpectNear n(4), 40

Test "changes and running sums"
ExpectNear DF_Stat(DF_Cumulative(df, "s", "sold"), "s", "last"), 150
ExpectNear DF_Stat(DF_Diff(df, "s", "sold"), "s", "sum"), 40
ExpectNear DF_Stat(DF_PctChange(df, "s", "sold"), "s", "max"), 1
ExpectNear DF_Quantile(df, "sold", .25), 20

Test "wide to long and back"
w = DF_ParseCSV("id,a,b" + nl$ + "1,5,6" + nl$ + "2,7,8" + nl$)
melted = DF_Melt(w, "id")
ExpectEqual DF_Rows(melted), 4
Expect DF_Equals(DF_Pivot(melted, "id", "variable", "value:first"), w), "pivot gives the table back"

Test "Thai dates are those of siamtext"
th = DF_Compute(df, "long", "datetext(day, 'd mmmm bbbb', 'th')")
th = DF_Compute(th, "short", "datetext(day, 'd mmm bb', 'th')")
th = DF_Compute(th, "wday", "datetext(day, 'dddd ddd', 'th')")
FOR i = 0 TO 4
    d$ = DF_GetText(th, i, "day")
    ExpectText DF_GetText(th, i, "long"), ThaiDate(d$, "long")
    ExpectText DF_GetText(th, i, "short"), ThaiDate(d$, "short")
    ExpectText DF_GetText(th, i, "wday"), ThaiWeekdayName(WeekdayOf(d$)) + " " + ThaiWeekdayName(WeekdayOf(d$), -1)
NEXT

Test "the months of a year"
m = DF_Compute(DF_DateRange("m", "2024-01-01", "2024-12-01", "month"), "name", "datetext(m, 'mmmm mmm', 'th')")
FOR i = 1 TO 12
    ExpectText DF_GetText(m, i - 1, "name"), ThaiMonthName(i) + " " + ThaiMonthName(i, -1)
NEXT

Test "columns that stay text as written"
code$ = "code,name,n" + nl$ + "007,NA,1" + nl$ + "010,None,2" + nl$ + "011,,NA" + nl$
r = DF_ParseCSV(code$, ",", -1, "code, name")
ExpectText DF_GetText(r, 0, "code"), "007"
ExpectText DF_GetText(r, 0, "name"), "NA"
ExpectText DF_GetText(r, 1, "name"), "None"
ExpectEqual DF_Stat(r, "name", "count"), 2
ExpectEqual DF_Stat(r, "n", "count"), 2
ExpectEqual DF_Stat(DF_ParseCSV(code$), "name", "count"), 0

Test "a row more and a row less"
r = DF_AddRow(DF_ParseCSV("who,age" + nl$ + "Ann,30" + nl$))
ExpectEqual DF_Rows(r), 2
DF_SetText r, 1, "who", "123"
DF_Set r, 1, "age", 41
ExpectText DF_ToCSV(DF_DropRow(r, 0)), "who,age" + nl$ + "123,41" + nl$
r = DF_DropRow(DF_DropRow(r, 1), 0)
ExpectEqual DF_Rows(r), 0
ExpectEqual DF_Rows(DF_AddRow(r)), 1

Test "a chart is text and bytes"
c = DF_Chart("hbar", "ยอดขาย")
DF_ChartFrame c, df, "day", "sold"
ExpectContains DF_ChartSVG(c), ">ยอดขาย</text>"
ExpectStartsWith DF_ChartPNG(c), CHR$(137) + "PNG"
DF_ChartFree c

Test "an error names what is wrong"
DF_Strict 0
r = DF_Rolling(df, "avg", "sales", 3)
ExpectEqual r, 0
ExpectText LastError, "no column 'sales' (columns: sold, day)"

ExpectEqual DF_DropRow(df, 5), 0
ExpectText LastError, "row 5 is outside 0 to 4"
ExpectEqual DF_ParseCSV(code$, "", -1, "zip"), 0
ExpectText LastError, "no column 'zip' (columns: code, name, n)"

TestDone
