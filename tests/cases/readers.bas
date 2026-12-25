' dataframe: what the readers of Excel, JSON and CSV make of cells and values in every form,
' also in damaged files; charts that are freed; sheets of a frame that changes before it is saved.
$CONSOLE:ONLY
'$IMPORT:'dataframe_files'
'$IMPORT:'zip'
DEFLNG A-Z
DF_Strict 0
IF _DIREXISTS("readers_tmp") = 0 THEN MKDIR "readers_tmp"

PRINT "== cells"
Sheet "<row r='1'><c r='A1' t='inlineStr'><is><t>a</t></is></c><c r='B1' t='s'><v>1</v></c><c r='C1' t='s'><v>2</v></c></row><row r='2'><c r='A2'><v>1</v></c><c r='B2' t='b'><v>1</v></c><c r='C2' t='str'><f>1+1</f><v>x&amp;y</v></c></row><row r='4'><c r='A4'><f>1+1</f><v> 2.50 </v></c><c r='B4' t='b'><v>0</v></c><c r='C4' t='e'><v>#N/A</v></c></row>"
Sheet "<row><c t='s'><v>0</v></c><c><v>7</v></c></row><row><c t='s'><v>0</v></c><c/></row><row><c/><c><v>-3e4</v></c></row>"
PRINT "== a prefix, a cell twice, a text cell that looks like a number, wrong text numbers"
Sheet "<row r='1'><c r='A1' t='s'><v>1</v></c><c r='B1' t='s'><v>2</v></c></row><row r='2'><c r='A2' t='s'><v>3</v></c><c r='B2'><v>1</v></c><c r='B2'><v>2</v></c></row><row r='3'><c r='A3' t='s'><v>99</v></c><c r='B3' t='s'><v>x</v></c></row>"
PRINT "== damaged"
Sheet "<row r='1'><c r='A1'><v>1</v></c></row><row r='2'><c r='A2'><06/main'>-3e4</v></c><c r='B2'><v>5</v></c></row>"
Sheet "<row r='1'><c r='A1'><v>1</v></c><c r='B1'><v>2"
Sheet "<row r='1'><c r='A1'><v></v></c></row>"
Sheet "<row r='1'><c r='ZZZZZZZZZ99999999999'><v>1</v></c><c r='A1'><v>1</v></c></row>"

PRINT "== JSON"
Js "[{'a': 1, 'b': true}, {'b': false, 'a': null}, {'c': 'x', 'a': -2.5e3}]"
Js "[{'a': 1, '\u0061': 2, '': 3}, {'': 4, 'a': '007'}]"
Js "[{'a': 12345678901234567890, 'b': [1, {'c': []}], 'b': 'twice'}]"
Js "{'a': [1, 2], 'b': ['x', '\ud83d\ude00\n']}"
Js "[1, 'two', null, false]"
Js STRING$(100, "[") + STRING$(100, "]")
Js STRING$(101, "[") + STRING$(101, "]")
Js "[{'a': tru}]"
Js "[{'a': fals"
Js "[{'a': 01}]"
Js "[{'a' 1}]"
Js "[{'a': 1]"
Js "[{'a': 1}, [2]]"
Js "[{'a': 'x"
Js "[{'a': '\x'}]"
Js "[{'a': '\u12'}]"
Js "[{'a': 1}] 2"
Js "{'a': 1}" + CHR$(10) + "3"

PRINT "== the same texts again and again, quoted and not"
Show DF_ParseCSV("k,n" + CHR$(10) + "ab,1" + CHR$(10) + CHR$(34) + "ab" + CHR$(34) + ",2" + CHR$(10) + "abc,3" + CHR$(10) + "NA,4" + CHR$(10) + "ab,5")

q$ = CHR$(34): lf$ = CHR$(10)
Show DF_ParseCSV("k" + lf$ + q$ + "a" + q$ + q$ + "b" + q$ + " c" + lf$ + q$ + "last" + q$ + q$ + q$)
Show DF_ParseCSV("k;m" + CHR$(13) + lf$ + q$ + "1" + q$ + ";" + CHR$(13) + lf$ + CHR$(13) + lf$ + "2;x" + lf$ + ";", ";")
Show DF_ParseCSV("a" + CHR$(195) + CHR$(183) + "b" + lf$ + "1" + CHR$(195) + CHR$(183) + q$ + "x" + q$, CHR$(195) + CHR$(183))
Show DF_ParseCSV("k" + lf$ + q$ + "open")

PRINT "== a sheet is the frame as it was when it was added"
d = DF_ParseCSV("a,b" + CHR$(10) + "1,x" + CHR$(10) + "2,y")
DF_AddSheet d, "One"
DF_Set d, 0, "a", 99
DF_SetText d, 1, "b", "changed"
DF_SaveXLSX d, "readers_tmp/b.xlsx"
DF_Free d
DF_SaveSheets "readers_tmp/a.xlsx"
Show DF_ReadXLSX("readers_tmp/a.xlsx")
Show DF_ReadXLSX("readers_tmp/b.xlsx")
KILL "readers_tmp/a.xlsx": KILL "readers_tmp/b.xlsx"

PRINT "== freeing one chart leaves the others alone"
DIM v(1 TO 3) AS DOUBLE
FOR i = 1 TO 3: v(i) = i: NEXT
one = DF_Chart("bar", "one"): DF_ChartSeries one, "first", v()
two = DF_Chart("bar", "two"): DF_ChartSeries two, "second", v()
DF_ChartSeries one, "third", v()
DF_ChartSeries two, "fourth", v()
before$ = DF_ChartSVG$(two)
DF_ChartFree one
PRINT DF_ChartSVG$(two) = before$; INSTR(before$, "first") > 0; INSTR(before$, "fourth") > 0
DF_ChartFree two
RMDIR "readers_tmp"
SYSTEM

SUB Show (h)
    IF h = 0 THEN PRINT "error: "; LastError$: EXIT SUB
    FOR j = 0 TO DF_Cols(h) - 1: PRINT DF_Type$(h, DF_Name$(h, j)); " ";: NEXT
    PRINT: PRINT DF_ToCSV$(h)
    DF_Free h
END SUB

' JSON written with ' for the quotes.
SUB Js (t$)
    s$ = t$
    FOR i = 1 TO LEN(s$)
        IF ASC(s$, i) = 39 THEN ASC(s$, i) = 34
    NEXT
    Show DF_ParseJSON(s$)
END SUB

' Reads a workbook whose sheet has these rows.
SUB Sheet (rows$)
    z = Zip_Create("readers_tmp/s.xlsx")
    Zip_Write z, "xl/workbook.xml", "<workbook><sheets><sheet name='S' sheetId='1' r:id='R1'/></sheets></workbook>"
    Zip_Write z, "xl/_rels/workbook.xml.rels", "<Relationships><Relationship Id='R1' Type='x/worksheet' Target='worksheets/s.xml'/><Relationship Id='R2' Type='x/sharedStrings' Target='sharedStrings.xml'/></Relationships>"
    Zip_Write z, "xl/sharedStrings.xml", "<sst><si><t>same</t></si><si><t>p</t></si><si><r><t>q</t></r><r><t> r</t></r></si><si><t>007</t></si></sst>"
    Zip_Write z, "xl/worksheets/s.xml", "<worksheet><sheetData>" + rows$ + "</sheetData></worksheet>"
    Zip_Close z
    Show DF_ReadXLSX("readers_tmp/s.xlsx")
    KILL "readers_tmp/s.xlsx"
END SUB
