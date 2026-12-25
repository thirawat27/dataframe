' dataframe forms: JSON, JSON Lines, fixed width, HTML, Markdown, SQL, a large CSV in parts,
' files by their ending; then map, replace, split, explode, sample, dates; and bad input.
$CONSOLE:ONLY
'$IMPORT:'dataframe_analysis'
'$IMPORT:'dataframe_files'
DEFLNG A-Z
nl$ = CHR$(10)
q$ = CHR$(34)

Title "json"
j$ = "[{'id':1,'name':'สมชาย','ok':true,'tags':['a','b']}, {'id':2.5e1,'name':'A\u0E01\n\'\\','x':-0.5}, {'id':null,'name':null,'ok':false}]"
df = DF_ParseJSON(Js$(j$))
DF_Print df
PRINT DF_ToJSON$(df)
PRINT DF_ToJSON$(df, "lines");
PRINT DF_ToJSON$(df, "columns")
PRINT "round trip"; DF_Equals(df, DF_ParseJSON(DF_ToJSON$(df))); DF_Equals(df, DF_ParseJSON(DF_ToJSON$(df, "lines"))); DF_Equals(df, DF_ParseJSON(DF_ToJSON$(df, "columns")))
DF_Print DF_ParseJSON(Js$("{'data':{'rows':[[1,'a'],[2,'b']],'n':2}}"), "data.rows")
DF_Print DF_ParseJSON(Js$("{'list':[{'t':[{'v':7}]}]}"), "list.0.t")
DF_Print DF_ParseJSON(Js$("{'a':1,'b':'x'}"))
DF_Print DF_ParseJSON("[]")
PRINT "surrogates "; DF_GetText$(DF_ParseJSON(Js$("[{'e':'\uD83D\uDE00'}]")), 0, "e") = CHR$(240) + CHR$(159) + CHR$(152) + CHR$(128)

Title "texts"
t = DF_ParseCSV("name,price,note" + nl$ + "ข้าว|ผัด,45.5,<b> & " + q$ + q$ + nl$ + "O'Neil\,,x" + nl$)
PRINT DF_ToMarkdown$(t);
PRINT DF_ToHTML$(t);
PRINT DF_ToSQL$(t, "menu");
PRINT DF_ToSQL$(t, "my`menu", "mysql");
PRINT DF_ToFixed$(t);
f$ = "id  name      qty" + nl$ + "1   น้ำปลา     12" + nl$ + "20  Pad thai    7" + nl$ + nl$
DF_Print DF_ParseFixed(f$, "4,10,3")
DF_Print DF_ParseFixed("007 x" + nl$ + "008 y", "3,2", 0)

Title "files"
DF_Save t, "forms.tsv": DF_Save t, "forms.json": DF_Save t, "forms.jsonl": DF_Save t, "forms.xlsx"
DF_Save t, "forms.csv"
PRINT DF_Equals(t, DF_Load("forms.csv")); DF_Equals(t, DF_Load("forms.tsv")); DF_Equals(t, DF_Load("forms.json")); DF_Equals(t, DF_Load("forms.jsonl")); DF_Equals(t, DF_Load("forms.xlsx"))
DF_Save t, "forms.html": DF_Save t, "forms.md": DF_Save t, "forms.sql"
KILL "forms.tsv": KILL "forms.json": KILL "forms.jsonl": KILL "forms.xlsx": KILL "forms.html": KILL "forms.md": KILL "forms.sql"

Title "parts"
OPEN "forms.csv" FOR OUTPUT AS #1
PRINT #1, "id,code,note"
FOR i = 1 TO 1000
    PRINT #1, LTRIM$(STR$(i)); ","; RIGHT$("00" + LTRIM$(STR$(i MOD 7)), 3); ","; q$; "line "; LTRIM$(STR$(i)); CHR$(10); "of, two"; q$
NEXT
CLOSE #1
r = DF_OpenCSV("forms.csv", "", -1, "code")
total# = 0
DO
    part = DF_ReadPart(r, 300)
    IF part = 0 THEN EXIT DO
    n = n + 1
    total# = total# + DF_Stat#(part, "id", "sum")
    PRINT n; DF_Rows(part); DF_Type$(part, "code"); " "; DF_GetText$(part, 0, "code"); LEN(DF_GetText$(part, 0, "note"))
    DF_Free part
LOOP
DF_CloseCSV r
PRINT "sum"; total#
KILL "forms.csv"

Title "values"
s = DF_ParseCSV("id,city,full,tags" + nl$ + "1,BKK,Ann Lee,red;green" + nl$ + "2,CNX,สมชาย ใจ ดี,blue" + nl$ + "3,XX,Cher," + nl$)
DF_Print DF_Map(s, "town", "city", "BKK = Bangkok, CNX = `Chiang, Mai`", "other")
DF_Print DF_Map(s, "zone", "city", "BKK = 1, CNX = 2")
DF_Print DF_Replace(s, "XX = , BKK = กรุงเทพ", "city")
DF_Print DF_SplitColumn(s, "full", " ", "first, last")
DF_Print DF_Explode(DF_Select(s, "id, tags"), "tags", ";")
DF_Print DF_Transpose(DF_Select(s, "id, city"), "city")
DF_Print DF_Compute(s, "x", "if(id > 1, upper(left(full, 2)) & '-' & text(id), 'first')")
big = DF_DateRange("day", "2024-01-31", "2024-12-31")
PRINT DF_Rows(big); DF_Equals(DF_Sample(big, 20, 5), DF_Sample(big, 20, 5)); DF_Rows(DF_Sample(big, .1, 5)); DF_Rows(DF_DropDuplicates(DF_Sample(big, 336, 9))); DF_Rows(DF_Sample(big, 999, 1, -1))

Title "dates"
d = DF_ParseCSV("d" + nl$ + "31/12/2567" + nl$ + "29/02/2567" + nl$)
DF_Print DF_ToDate(d, "d", "dd/mm/bbbb")
DF_Print DF_ToDate(DF_ParseCSV("d" + nl$ + "5 ม.ค. 2024" + nl$ + "14 กุมภาพันธ์ 2024"), "d", "d mmm yyyy", -1)
DF_Print DF_ToDate(DF_ParseCSV("d" + nl$ + "45292.5" + nl$ + "60" + nl$ + "1"), "d", "excel", -1)
DF_Print DF_ToDate(DF_ParseCSV("d" + nl$ + "0" + nl$ + "1704067199"), "d", "unix")
DF_Print DF_ToDate(DF_ParseCSV("d" + nl$ + "2024-01-01T06:30:00+07:00" + nl$ + "2023-02-29"), "d", "", -1)
m = DF_DateRange("m", "2024-01-31", "2024-05-31", "month")
m = DF_Compute(m, "thai", "datetext(m, 'ddd d mmmm bbbb', 'th')")
m = DF_Compute(m, "next", "addmonths(m, 1)")
m = DF_Compute(m, "wk", "week(m)")
m = DF_Compute(m, "since", "days(m) - days('2024-01-01')")
DF_Print m

Title "bad input"
DF_Strict 0
Bad DF_ParseJSON("")
Bad DF_ParseJSON("[{")
Bad DF_ParseJSON("[1,2")
Bad DF_ParseJSON(Js$("[{'a':01}]"))
Bad DF_ParseJSON(Js$("[{'a':1}] x"))
Bad DF_ParseJSON(Js$("[{'a':'\q'}]"))
Bad DF_ParseJSON(STRING$(100000, "["))
Bad DF_ParseJSON("7")
Bad DF_ParseJSON(Js$("{'a':1}"), "b.c")
Bad DF_ReadJSON("nothing.json")
Bad DF_ParseFixed("a b", "0,1")
Bad DF_ParseFixed("a b", "x")
Bad DF_Load("nothing.zzz")
DF_Save t, "forms.zzz": PRINT LastError
Bad DF_OpenCSV("nothing.csv")
Bad DF_ReadPart(99, 10)
x$ = DF_ToSQL$(t, "menu", "oracle"): PRINT LastError
x$ = DF_ToFixed$(t, "2,2,2"): PRINT LastError
x$ = DF_ToJSON$(t, "tree"): PRINT LastError
Bad DF_ToDate(d, "d", "yyyy-mm-dd")
Bad DF_ToDate(d, "d", "hello")
Bad DF_DateRange("d", "2024-01-01", "2023-01-01")
Bad DF_DateRange("d", "0001-01-01", "9999-12-31", "hour")
Bad DF_DateRange("d", "2024-13-01", "2024-01-01")
Bad DF_Resample(m, "m", "fortnight")
Bad DF_Sample(s, 9)
Bad DF_Sample(s, -1)
Bad DF_Map(s, "a", "city", "BKK")
Bad DF_SplitColumn(s, "full", "", "a")
Bad DF_Explode(s, "id2", ";")
Bad DF_Rolling(s, "a", "id", 0)
Bad DF_Rolling(s, "a", "city", 2)
Bad DF_Cut(s, "a", "id", "5, 1")
Bad DF_Pivot(s, "id", "city", "id:average")
Bad DF_Compute(s, "a", "extract(city, '(')")
Bad DF_Compute(s, "a", "left(city)")
Bad DF_Merge(s, s, "id = nope")
Bad DF_ConcatColumns(s, d)
SYSTEM

SUB Title (t AS STRING)
    PRINT "== "; t
END SUB

' JSON written with ' for the quotes.
FUNCTION Js$ (t AS STRING)
    DIM i AS LONG, s AS STRING
    s = t
    FOR i = 1 TO LEN(s)
        IF ASC(s, i) = 39 THEN ASC(s, i) = 34
    NEXT
    Js$ = s
END FUNCTION

SUB Bad (df AS LONG)
    PRINT df; LastError
END SUB
