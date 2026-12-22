' dataframe at its edges: Excel text that looks like numbers, sheets waiting while
' another file is saved, files that cannot be written, prefixed and sparse sheets,
' and charts of infinite, tiny, huge or wrong input.
$CONSOLE:ONLY
'$IMPORT:'dataframe'
DEFLNG A-Z
nl$ = CHR$(10)
DF_Strict 0
MKDIR "edges_tmp"

PRINT "text cells stay text"
df = DF_ParseCSV("name,phone,n" + nl$ + "Ann,x,1" + nl$ + "Bob,x," + nl$)
DF_SetText df, 0, "phone", "0812345678"
DF_SetText df, 1, "phone", "007"
DF_SetText df, 1, "name", "None"
DF_SaveXLSX df, "edges_tmp/a.xlsx"
PRINT DF_ToCSV$(DF_ReadXLSX("edges_tmp/a.xlsx"));
DF_SaveXLSX DF_Select(df, "n"), "edges_tmp/a.xlsx"
PRINT "rows of one column:"; DF_Rows(DF_ReadXLSX("edges_tmp/a.xlsx"))

PRINT "sheets that wait"
DF_AddSheet df, "Sheet1"
DF_AddSheet df, "Second"
DF_SaveXLSX DF_Select(df, "phone"), "edges_tmp/one.xlsx"
PRINT DF_XLSXSheets$("edges_tmp/one.xlsx")
PRINT Zip_Read$("edges_tmp/one.xlsx", "xl/sharedStrings.xml")
DF_SaveSheets "edges_tmp/two.xlsx"
PRINT Str1$(DF_XLSXSheets$("edges_tmp/two.xlsx"))
thai$ = ""
FOR i = 1 TO 31: thai$ = thai$ + "ก": NEXT
DF_SaveXLSX df, "edges_tmp/thai.xlsx", thai$
PRINT "31 Thai letters: "; DF_XLSXSheets$("edges_tmp/thai.xlsx") = thai$
DF_SaveXLSX df, "edges_tmp/thai.xlsx", thai$ + "ก"
PRINT "32: "; LEFT$(LastError, 40)

PRINT "files that cannot be written"
c = DF_Chart("bar")
DF_ChartFrame c, df, "name", "n"
DF_ChartSave c, "edges_tmp/none/a.svg"
PRINT LastError
DF_SaveXLSX df, "edges_tmp/none/a.xlsx"
PRINT LastError <> ""
' a folder of that name: the new file is complete but cannot take the place
MKDIR "edges_tmp/dir.xlsx"
DF_SaveXLSX df, "edges_tmp/dir.xlsx"
PRINT LastError; " "; _FILEEXISTS("edges_tmp/dir.xlsx.tmp1")
DF_SaveXLSX df, "edges_tmp/a.xlsx"
PRINT "the next save: "; LastError = ""; " "; DF_XLSXSheets$("edges_tmp/a.xlsx")

PRINT "a sheet with a prefix on every tag"
z = Book("edges_tmp/x.xlsx")
Zip_Write z, "xl/sharedStrings.xml", "<x:sst xmlns:x='m'><x:si><x:t>id</x:t></x:si><x:si><x:t>01</x:t></x:si></x:sst>"
Zip_Write z, "xl/worksheets/s.xml", "<?xml version='1.0'?><x:worksheet xmlns:x='m'><x:sheetData><x:row r='1'><x:c r='A1' t='s'><x:v>0</x:v></x:c><x:c r='B1' t='inlineStr'><x:is><x:t>v</x:t></x:is></x:c></x:row><x:row r='2'><x:c r='A2' t='s'><x:v>1</x:v></x:c><x:c r='B2'><x:v>5</x:v></x:c></x:row></x:sheetData></x:worksheet>"
Zip_Close z
PRINT DF_ToCSV$(DF_ReadXLSX("edges_tmp/x.xlsx"));
z = Book("edges_tmp/far.xlsx")
Zip_Write z, "xl/worksheets/s.xml", "<worksheet><sheetData><row r='1'><c r='A1'><v>1</v></c></row><row r='1048576'><c r='XFD1048576'><v>2</v></c></row></sheetData></worksheet>"
Zip_Close z
PRINT DF_ReadXLSX("edges_tmp/far.xlsx"); LastError

PRINT "labels after a mistake"
e = DF_LabelEncode(df, "phone")
PRINT Str1$(DF_Classes$);
e = DF_LabelEncode(df, "n")
PRINT e; "["; DF_Classes$; "]"

PRINT "charts"
DF_ChartColors c, "red, zzz"
PRINT LastError
DF_ChartColors c, "#12g"
PRINT LastError
c = DF_Chart("scatter")
DF_ChartFrame c, df, "name", "n"
PRINT LastError
inf = DF_ParseCSV("x,y" + nl$ + "1,2" + nl$ + "2,inf" + nl$ + "3,-1e308" + nl$ + "4,8" + nl$)
PRINT "infinite:"; Ticks$(inf, "line", "x", "y")
PRINT "tiny:"; Ticks$(DF_ParseCSV("x,y" + nl$ + "1,1e-12" + nl$ + "2,3e-12" + nl$ + "3,-2e-12" + nl$), "bar", "x", "y")
PRINT "equal and huge:"; Ticks$(DF_ParseCSV("x" + nl$ + "1e17" + nl$ + "1e17" + nl$), "hist", "", "x")

CleanUp
SYSTEM

' The tick labels and names a chart shows.
FUNCTION Ticks$ (df, kind$, x$, y$)
    c = DF_Chart(kind$)
    DF_ChartFrame c, df, x$, y$
    s$ = DF_ChartSVG$(c)
    DF_ChartFree c
    p = INSTR(s$, "</text>")
    DO WHILE p
        q = p
        DO: q = q - 1: LOOP UNTIL MID$(s$, q, 1) = ">"
        r$ = r$ + " " + MID$(s$, q + 1, p - q - 1)
        p = INSTR(p + 1, s$, "</text>")
    LOOP
    Ticks$ = r$
END FUNCTION

' Lines as one line.
FUNCTION Str1$ (s$)
    FOR i = 1 TO LEN(s$)
        IF MID$(s$, i, 1) = CHR$(10) THEN r$ = r$ + "|" ELSE r$ = r$ + MID$(s$, i, 1)
    NEXT
    Str1$ = r$
END FUNCTION

' A workbook with one sheet S in xl/worksheets/s.xml, still to be written.
FUNCTION Book (file$)
    z = Zip_Create(file$)
    Zip_Write z, "xl/workbook.xml", "<workbook><sheets><sheet name='S' sheetId='1' r:id='R1'/></sheets></workbook>"
    Zip_Write z, "xl/_rels/workbook.xml.rels", "<Relationships><Relationship Id='R1' Type='x/worksheet' Target='worksheets/s.xml'/><Relationship Id='R2' Type='x/sharedStrings' Target='sharedStrings.xml'/></Relationships>"
    Book = z
END FUNCTION

SUB CleanUp
    KILL "edges_tmp/a.xlsx": KILL "edges_tmp/one.xlsx": KILL "edges_tmp/two.xlsx": KILL "edges_tmp/thai.xlsx"
    KILL "edges_tmp/x.xlsx": KILL "edges_tmp/far.xlsx"
    RMDIR "edges_tmp/dir.xlsx"
    RMDIR "edges_tmp"
END SUB
