' dataframe Excel files: a frame to .xlsx (the XML parts it writes), back to a
' frame, two sheets in one workbook, and a workbook written the way other programs
' write them (inline strings, booleans, formulas, errors, cells without r).
$CONSOLE:ONLY
'$IMPORT:'dataframe'
DEFLNG A-Z
nl$ = CHR$(10)
q$ = CHR$(34)
df = DF_ParseCSV("name,age,city,salary" + nl$ + "Ann,34,Bangkok,50000" + nl$ + "Bob,28,ภูเก็ต,42000" + nl$ + "Cat,,Bangkok,61000.5" + nl$ + "Dan,45," + q$ + "say " + q$ + q$ + "hi" + q$ + q$ + ", <ok> & go" + q$ + "," + nl$ + "Eve,1e20,  padded  ,-0.125" + nl$)
DF_SaveXLSX df, "people.xlsx", "People"
DIM names AS List
Zip_List "people.xlsx", names
PRINT names.Join(", ")
PRINT Zip_Read("people.xlsx", "xl/workbook.xml")
PRINT Zip_Read("people.xlsx", "xl/sharedStrings.xml")
PRINT Zip_Read("people.xlsx", "xl/worksheets/sheet1.xml")
back = DF_ReadXLSX("people.xlsx")
DF_Print back
PRINT DF_ToCSV$(back) = DF_ToCSV$(df); DF_Type$(back, "age"); " "; DF_Type$(back, "city")

' several sheets, given widths, a frame without rows
DF_AddSheet DF_Select(df, "name, salary"), "Pay", "20, 12.5"
DF_AddSheet DF_GroupBy(df, "city", "salary:mean"), "เมือง"
DF_AddSheet DF_Head(df, 0), ""
DF_SaveSheets "book.xlsx"
PRINT DF_XLSXSheets$("book.xlsx")
s$ = Zip_Read("book.xlsx", "xl/worksheets/sheet1.xml")
PRINT MID$(s$, INSTR(s$, "<cols>"), INSTR(s$, "</cols>") - INSTR(s$, "<cols>") + 7)
DF_Print DF_ReadXLSX("book.xlsx", "เมือง")
DF_Print DF_ReadXLSX("book.xlsx", "Sheet3")
DF_Print DF_ReadXLSX("book.xlsx", "Pay", 0)

' a workbook as other programs write it
z = Zip_Create("other.xlsx")
Zip_Write z, "[Content_Types].xml", "<?xml version='1.0'?><Types/>"
Zip_Write z, "xl/workbook.xml", "<?xml version='1.0' encoding='UTF-8'?><x:workbook xmlns:x='m' xmlns:rel='r'><x:sheets><x:sheet name='Notes &amp; data' sheetId='4' rel:id='R7'/><x:sheet name='Two' sheetId='5' rel:id='R8'/></x:sheets></x:workbook>"
Zip_Write z, "xl/_rels/workbook.xml.rels", "<Relationships><Relationship Id='R8' Type='x/worksheet' Target='/xl/worksheets/b.xml'/><Relationship Id='R7' Type='x/worksheet' Target='worksheets/a.xml'/><Relationship Id='R9' Type='x/sharedStrings' Target='strings.xml'/></Relationships>"
Zip_Write z, "xl/strings.xml", "<sst><si><t>id</t></si><si><r><t>la</t></r><r><rPr><b/></rPr><t xml:space='preserve'>bel</t></r><rPh sb='0' eb='1'><t>X</t></rPh></si><si><t>&#3585;&#x0E02; &lt;3</t></si><si/></sst>"
s$ = "<worksheet><dimension ref='B2:F6'/><cols><col min='1' max='2' width='9'/></cols><sheetData>"
s$ = s$ + "<row r='2'><c r='B2' t='s'><v>0</v></c><c r='C2' t='s'><v>1</v></c><c r='D2' t='inlineStr'><is><t>flag</t></is></c><c r='E2' t='inlineStr'><is><t>sum</t></is></c><c r='F2' t='s' s='3'><v>2</v></c></row>"
s$ = s$ + "<row r='3'><c r='B3'><v>1</v></c><c r='C3' t='inlineStr'><is><r><t>a,</t></r><r><t>b</t></r></is></c><c r='D3' t='b'><v>1</v></c><c r='E3'><f>B3*2</f><v>2</v></c><c r='F3' s='2'/></row>"
s$ = s$ + "<row r='4' spans='2:6'><c r='B4' s='1'><v>2.5E-3</v></c><c r='C4' t='s'><v>3</v></c><c r='D4' t='b'><v>0</v></c><c r='E4' t='e'><v>#DIV/0!</v></c><c r='F4' t='str'><f>A1</f><v>x &amp; y</v></c></row>"
s$ = s$ + "<row r='6'><c r='B6'><v>45306</v></c><c r='C6' t='inlineStr'><is><t>dates stay numbers</t></is></c><c r='F6'><v>-7</v></c></row>"
s$ = s$ + "</sheetData></worksheet>"
Zip_Write z, "xl/worksheets/a.xml", s$
Zip_Write z, "xl/worksheets/b.xml", "<worksheet><sheetData><row><c t='inlineStr'><is><t>only</t></is></c><c t='inlineStr'><is><t>r</t></is></c></row><row><c><v>3</v></c><c/><c><v>4</v></c></row><row><c><v>5</v></c><c><v>6</v></c></row></sheetData></worksheet>"
Zip_Close z
PRINT DF_XLSXSheets$("other.xlsx")
o = DF_ReadXLSX("other.xlsx")
DF_Print o
PRINT DF_Names$(o); " | "; DF_GetText$(o, 0, "label"); " | "; DF_GetText$(o, 1, "flag"); " | "; DF_Type$(o, "flag")
DF_Print DF_ReadXLSX("other.xlsx", "Two")
DF_Print DF_ReadXLSX("other.xlsx", "Two", 0)

' errors
DF_Strict 0
PRINT DF_ReadXLSX("other.xlsx", "Three"); LastError
PRINT DF_ReadXLSX("missing.xlsx"); LastError
z = Zip_Create("empty.xlsx")
Zip_Write z, "a.txt", "a"
Zip_Close z
PRINT DF_ReadXLSX("empty.xlsx"); LastError
DF_AddSheet df, "a/b"
PRINT LastError
DF_AddSheet df, "Same"
DF_AddSheet df, "same"
PRINT LastError
DF_SaveSheets "same.xlsx"
PRINT DF_XLSXSheets$("same.xlsx")
DF_SaveSheets "none.xlsx"
PRINT LastError
KILL "people.xlsx": KILL "book.xlsx": KILL "other.xlsx": KILL "empty.xlsx": KILL "same.xlsx"
