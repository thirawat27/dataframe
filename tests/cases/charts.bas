' dataframe charts: SVG text (one chart whole, then the tick labels and the shapes
' of the others) and PNG files checked byte by byte (signature, header, CRCs).
$CONSOLE:ONLY
'$IMPORT:'dataframe'
DEFLNG A-Z
nl$ = CHR$(10)
q$ = CHR$(34)
df = DF_ParseCSV("city,sales,cost,temp" + nl$ + "Bangkok,120,80,31.5" + nl$ + "Phuket,95,70,29" + nl$ + "Chiang Mai,60,,24.25" + nl$)

' a whole small chart
c = DF_Chart("bar", "Sales")
DF_ChartFrame c, df, "city", "sales, cost"
DF_ChartLabels c, "city", "baht"
DF_ChartSize c, 320, 200
PRINT DF_ChartSVG$(c);
DF_ChartFree c

' line with numbers on x, from arrays; ticks of both axes
DIM xs(0 TO 4) AS DOUBLE, ys(0 TO 4) AS DOUBLE
FOR i = 0 TO 4: xs(i) = i * 0.25: ys(i) = -3 + i * i: NEXT
c = DF_Chart("line", "Squares")
DF_ChartXY c, "y", xs(), ys()
Report DF_ChartSVG$(c)
DF_ChartFree c

' stacked bars, own colors (a name, #rgb, #rrggbb), legend off
c = DF_Chart("stacked bar")
DF_ChartFrame c, df, "city", "sales, cost"
DF_ChartColors c, "red, #0a0, #123456"
DF_ChartLegend c, 0
s$ = DF_ChartSVG$(c)
Report s$
PRINT "red"; INSTR(s$, "#ff0000") > 0; " green"; INSTR(s$, "#00aa00") > 0
DF_ChartFree c

' scatter of two number columns; pie with categories; histogram with 4 bins
c = DF_Chart("scatter")
DF_ChartFrame c, df, "temp", "sales"
Report DF_ChartSVG$(c)
DF_ChartFree c
c = DF_Chart("pie", "ส่วนแบ่ง")
DF_ChartFrame c, df, "city", "sales"
s$ = DF_ChartSVG$(c)
Report s$
PRINT "thai title"; INSTR(s$, ">ส่วนแบ่ง</text>") > 0
DF_ChartFree c
DIM v(1 TO 10) AS DOUBLE
FOR i = 1 TO 10: v(i) = i * i: NEXT
c = DF_Chart("hist")
DF_ChartSeries c, "squares", v()
DF_ChartBins c, 4
Report DF_ChartSVG$(c)

' PNG files
DF_ChartSave c, "hist.png"
CheckPng "hist.png"
DF_ChartFree c
DF_Plot df, "line", "city", "sales, cost", "line.png", "Sales & cost <2024>"
CheckPng "line.png"
DF_Plot df, "pie", "city", "sales", "pie.png"
CheckPng "pie.png"
DF_Plot df, "bar", "city", "temp", "bar.svg"
f = FREEFILE
OPEN "bar.svg" FOR BINARY AS #f
s$ = SPACE$(LOF(f))
GET #f, , s$
CLOSE #f
PRINT "bar.svg"; LEN(s$) > 500; INSTR(s$, "Sales &amp; cost") = 0; RIGHT$(s$, 7) = "</svg>" + nl$
KILL "hist.png": KILL "line.png": KILL "pie.png": KILL "bar.svg"

DF_Strict 0
c = DF_Chart("donut")
PRINT c; LastError
c = DF_Chart("bar")
DF_ChartFrame c, df, "city", "city"
PRINT LastError
DF_ChartSave c, "chart.gif"
PRINT LastError
DF_ChartFree c
DF_ChartSize c, 100, 100
PRINT LastError

' Text of every <text> element, the count of each shape, and the ticks of the axes.
SUB Report (svg AS STRING)
    DIM p AS LONG, gt AS LONG, e AS LONG, t AS STRING
    p = 1
    DO
        p = INSTR(p, svg, "<text ")
        IF p = 0 THEN EXIT DO
        gt = INSTR(p, svg, ">")
        e = INSTR(gt, svg, "</text>")
        IF t <> "" THEN t = t + "|"
        t = t + MID$(svg, gt + 1, e - gt - 1)
        p = e
    LOOP
    PRINT t
    PRINT "rect"; Count(svg, "<rect "); " line"; Count(svg, "<line "); " polyline"; Count(svg, "<polyline "); " circle"; Count(svg, "<circle "); " path"; Count(svg, "<path ")
END SUB

FUNCTION Count& (s AS STRING, what AS STRING)
    DIM p AS LONG, n AS LONG
    p = INSTR(s, what)
    DO WHILE p
        n = n + 1
        p = INSTR(p + 1, s, what)
    LOOP
    Count& = n
END FUNCTION

' The signature, the header and the CRC of every chunk of a PNG file.
SUB CheckPng (fileName AS STRING)
    DIM f AS LONG, s AS STRING, p AS LONG, n AS LONG, kind AS STRING, crcOk AS LONG, chunks AS STRING
    f = FREEFILE
    OPEN fileName FOR BINARY AS #f
    s = SPACE$(LOF(f))
    GET #f, , s
    CLOSE #f
    crcOk = -1
    p = 9
    DO WHILE p < LEN(s)
        n = Be32&&(MID$(s, p, 4))
        kind = MID$(s, p + 4, 4)
        chunks = chunks + kind + " "
        IF Be32&&(MID$(s, p + 8 + n, 4)) <> Hash_Crc32(MID$(s, p + 4, 4 + n)) THEN crcOk = 0
        p = p + 12 + n
    LOOP
    PRINT fileName; LEFT$(s, 8) = CHR$(137) + "PNG" + CHR$(13) + CHR$(10) + CHR$(26) + CHR$(10); Be32&&(MID$(s, 17, 4)); Be32&&(MID$(s, 21, 4)); ASC(s, 25); ASC(s, 26); " "; chunks; "crc"; crcOk; "zlib"; ASC(s, 42); ASC(s, 43); LEN(s) < 60000
END SUB

FUNCTION Be32&& (b AS STRING)
    Be32&& = ((ASC(b, 1) * 256& + ASC(b, 2)) * 256& + ASC(b, 3)) * 256&& + ASC(b, 4)
END FUNCTION
