' dataframe: formats and views of Excel sheets (read back, and the XML of the parts), then the
' charts hbar, heatmap, box and area, trend lines, and a PNG as a string.
$CONSOLE:ONLY
'$IMPORT:'dataframe'
'$IMPORT:'zip'
DEFLNG A-Z
nl$ = CHR$(10)
t = DF_ParseCSV("day,name,price,rate,when" + nl$ + "2024-12-31,ก,1234.5,.125,2024-01-01 12:00:00" + nl$ + "1900-02-28,b,-2,,1899-12-31" + nl$ + "soon,c,3000000,1,1900-03-01" + nl$)
DF_SaveXLSX t, "looks.xlsx", "One", "", "day:date, price:money, rate:percent, when:`d mmm yyyy hh:mm`", "freeze, filter"
Parts "looks.xlsx", 1
DF_Print DF_ReadXLSX("looks.xlsx")

' a plain sheet after one with formats, and both kinds in one book
DF_AddSheet t, "Plain"
DF_AddSheet t, "Look", "", "price:int, day:date, rate:int"
DF_SaveXLSX t, "looks2.xlsx"
Parts "looks2.xlsx", 1
DF_SaveSheets "looks2.xlsx"
Parts "looks2.xlsx", 2
KILL "looks.xlsx": KILL "looks2.xlsx"

p = DF_ParseCSV("city,a,b" + nl$ + "กรุงเทพ,3,-1" + nl$ + "Phuket,,2" + nl$)
Show "hbar", p, "city", "a, b"
Show "heatmap", p, "city", "a, b"
Show "area", p, "city", "b"
v = DF_ParseCSV("g,v" + nl$ + "x,1" + nl$ + "y,5" + nl$ + "x,2" + nl$ + "x,3" + nl$ + "x,4" + nl$ + "x,30" + nl$ + ",9" + nl$)
Show "box", v, "g", "v"
Show "box", v, "", "v"
n = DF_ParseCSV("x,y" + nl$ + "0,1" + nl$ + "1,3" + nl$ + "2,4" + nl$ + "3,8" + nl$)
c = DF_Chart("scatter")
DF_ChartSize c, 320, 200
DF_ChartFrame c, n, "x", "y"
DF_ChartTrend c, 1
PRINT DF_ChartSVG$(c)
s$ = DF_ChartPNG$(c)
DF_ChartSave c, "looks.png"
OPEN "looks.png" FOR BINARY AS #1
f$ = SPACE$(LOF(1)): GET #1, 1, f$: CLOSE #1
KILL "looks.png"
PRINT "png "; MID$(s$, 2, 3); f$ = s$; _DEST; _SOURCE
DF_ChartFree c

' nothing to draw is still a picture
e = DF_Filter(p, "a > 100")
FOR i = 1 TO 4
    k$ = MID$("hbar   heatmapbox    area   ", i * 7 - 6, 7)
    c = DF_Chart(RTRIM$(k$))
    DF_ChartFrame c, e, "", "a"
    PRINT RTRIM$(k$); LEN(DF_ChartSVG$(c)) > 200; LEN(DF_ChartPNG$(c)) > 200
    DF_ChartFree c
NEXT

DF_Strict 0
DF_AddSheet t, "a", "", "price": PRINT LastError
DF_AddSheet t, "a", "", "cost:money": PRINT LastError
DF_AddSheet t, "a", "", "price:dollars": PRINT LastError
DF_AddSheet t, "a", "", "", "hidden": PRINT LastError
c = DF_Chart("pie")
DF_ChartTrend c, 1: PRINT LastError
DF_ChartFree c
s$ = DF_ChartPNG$(c): PRINT LEN(s$); LastError
SYSTEM

SUB Show (k AS STRING, df AS LONG, x AS STRING, y AS STRING)
    DIM c AS LONG
    c = DF_Chart(k)
    DF_ChartSize c, 320, 200
    DF_ChartFrame c, df, x, y
    PRINT "== "; k
    PRINT DF_ChartSVG$(c);
    DF_ChartFree c
END SUB

SUB Parts (file AS STRING, sheet AS LONG)
    DIM s AS STRING
    PRINT "== "; file
    PRINT Zip_Read(file, "xl/worksheets/sheet" + LTRIM$(STR$(sheet)) + ".xml")
    s = Zip_Read(file, "xl/styles.xml")
    PRINT MID$(s, INSTR(s, "<styleSheet"))
    PRINT Zip_Read(file, "xl/workbook.xml")
END SUB
