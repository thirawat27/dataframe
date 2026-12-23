' dataframe on its own: CSV details, numbers read and written to the last digit, merges,
' matrices, tables, files that cannot be read, a large frame and freed memory.
' (Results beside pandas are in pandas.bas.)
$CONSOLE:ONLY
'$IMPORT:'dataframe'
DEFLNG A-Z
DIM nl AS STRING, s AS STRING, t AS STRING, q AS STRING, x AS DOUBLE, y AS DOUBLE
nl = CHR$(10): q = CHR$(34)
DF_Strict 0
MKDIR "frames_tmp"

PRINT "CSV"
s = "a;b;c" + CHR$(13) + nl + "1;" + q + "x;y" + q + ";2" + CHR$(13) + nl + CHR$(13) + nl + "3;z;NaN" + CHR$(13) + nl
PRINT DF_ToCSV$(DF_ParseCSV(s, ";"))
PRINT DF_Names$(DF_ParseCSV("1,2" + nl + "3,4" + nl, ",", 0)); " / "; DF_Names$(DF_ParseCSV("x,x," + nl + "1,2,3" + nl))
' a short row, a byte order mark, a tab, spaces around a name
PRINT DF_ToCSV$(DF_ParseCSV(CHR$(239) + CHR$(187) + CHR$(191) + "a,b" + nl + "1" + nl))
PRINT DF_Shape$(DF_ParseCSV("a" + CHR$(9) + "b" + nl + "1" + CHR$(9) + "2" + nl, "tab"))
d = DF_ParseCSV("a, b" + nl + "1,2" + nl)
PRINT DF_Get#(d, 0, " b"); DF_Get#(d, 0, " a "); DF_GetText$(d, 0, "b"); LastError$
PRINT DF_Get#(DF_Rename(d, " b", "b"), 0, "b")
' one column with missing values keeps its rows
d = DF_ParseCSV("a,b" + nl + "1,x" + nl + "," + nl + "3,z" + nl)
PRINT DF_Rows(DF_ParseCSV(DF_ToCSV$(DF_Select(d, "a")))); DF_Rows(DF_ParseCSV(DF_ToCSV$(DF_Select(d, "b"))))
PRINT DF_Str$(DF_ParseCSV("a,b" + nl))
d = DF_ParseCSV("a,b" + nl + q + "open,1" + nl): PRINT d; LastError$
d = DF_ParseCSV("a,b" + nl + "1,2,3" + nl): PRINT d; LastError$
d = DF_ParseCSV("a,b" + nl + "1,2" + nl, "ab"): PRINT d; LastError$

PRINT "text that is not UTF-8"
d = DF_ParseCSV("a" + nl + "1" + nl + CHR$(161) + CHR$(210) + nl): PRINT d; LastError$
d = DF_ParseCSV(CHR$(255) + CHR$(254) + "a" + CHR$(0) + nl + CHR$(0)): PRINT d; LastError$
WriteFile "frames_tmp/thai874.csv", "a" + nl + CHR$(161) + CHR$(210) + nl
d = DF_ReadCSV("frames_tmp/thai874.csv"): PRINT d; LastError$
d = DF_ReadCSV("frames_tmp/none.csv"): PRINT d; LEFT$(LastError$, 32)
' the 0 of a call that failed keeps the message that explains it
PRINT DF_Select(d, "a"); LEFT$(LastError$, 32)
d = DF_ParseCSV("ชื่อ,ปี" + nl + "กาน้ำ,2569" + nl)
DF_SaveCSV d, "frames_tmp/ไทย.csv"
PRINT LastError$; DF_ToCSV$(DF_ReadCSV("frames_tmp/ไทย.csv")); DF_Rows(DF_Filter(d, "ชื่อ = 'กาน้ำ' and ปี > 2500"))

PRINT "numbers: read, and read again from the text that is written (-0 is written as 0)"
RESTORE Hard
FOR i = 1 TO 20
    READ s, t
    d = DF_ParseCSV("n,k" + nl + s + ",1" + nl)
    IF DF_Type$(d, "n") = "text" THEN
        PRINT s; ": kept as text "; DF_GetText$(d, 0, "n") = s
    ELSE
        x = DF_Get#(d, 0, "n")
        y = DF_Get#(DF_ParseCSV(DF_ToCSV$(d)), 0, "n")
        PRINT s; " "; DF_GetText$(d, 0, "n"); " "; Hex16$(x) = t; Hex16$(y) = t
    END IF
NEXT
d = DF_ParseCSV("a,b" + nl + "inf,-inf" + nl + "1,2" + nl)
PRINT DF_ToCSV$(d);
FOR i = 1 TO 8
    READ s
    d = DF_ParseCSV("id,n" + nl + s + ",1" + nl)
    PRINT s; " "; DF_Type$(d, "id"); " "; DF_GetText$(d, 0, "id")
NEXT

PRINT "rounding"
d = DF_ParseCSV("a" + nl + "-66.835" + nl + "2.5" + nl + "-2.5" + nl + ".4999999999999999" + nl + "1234.565" + nl + "-.004" + nl)
PRINT DF_ToCSV$(DF_Compute(DF_Compute(d, "r0", "round(a)"), "r2", "round(a, 2)"))
PRINT DF_Str$(DF_ParseCSV("a,b" + nl + "77058848281.2893,1.5" + nl + "1.25,2.25" + nl))
PRINT DF_Str$(DF_ParseCSV("a,b" + nl + "1e-7,1e16" + nl + "2.5,3" + nl))

PRINT "merge"
a = DF_ParseCSV("k,j,v" + nl + "1,x,10" + nl + "2,y,20" + nl)
b = DF_ParseCSV("k,j,v,w" + nl + "1,x,1,5" + nl + "2,z,2,6" + nl)
PRINT DF_ToCSV$(DF_Merge(a, b, "k, j"))
PRINT DF_ToCSV$(DF_Merge(a, b, "k, j", "outer"))
' a column without values fits either kind
a = DF_ParseCSV("k,v" + nl + "x,1" + nl)
b = DF_ParseCSV("k,v" + nl + ",2" + nl + ",3" + nl)
PRINT DF_Type$(b, "k"); ": ";
Kind DF_Concat(a, b): Kind DF_Concat(b, a): Kind DF_Merge(a, b, "k", "left"): Kind DF_Merge(b, a, "k"): Kind DF_Merge(b, a, "k", "outer")
PRINT
g = DF_GroupBy(DF_ParseCSV("k,v" + nl + "a," + nl + "b,2" + nl), "k", "v:sum")
PRINT DF_ToCSV$(g)
d = DF_ParseCSV("a,b" + nl + "1,x" + nl + "1,x" + nl + "2,x" + nl + "1,y" + nl)
PRINT DF_Rows(DF_DropDuplicates(d)); DF_Rows(DF_DropDuplicates(d, "b"))

PRINT "values"
s = "2, 3" + nl + "1, 2, 3, 4, 5, 6"
PRINT DF_ToCSV$(DF_FromValues(s, "a, `b, c` , d")); DF_Names$(DF_FromValues(s))
PRINT DF_Shape$(DF_FromValues("2" + nl + "1, 2", "only"))
d = DF_FromValues(s, "a, b"): PRINT d; LastError$
d = DF_FromValues("2, 2" + nl + "1, 2, 3, 4, 5, 6"): PRINT d; LastError$
d = DF_FromValues("1, 2, 3" + nl + "1, 2, 3, 4, 5, 6"): PRINT d; LastError$

PRINT "the example of the manual"
d = DF_ParseCSV("name,age,city,salary" + nl + "Ann,34,Bangkok,50000" + nl + "Bob,28,Phuket,42000" + nl + "Cat,,Bangkok,61000.5" + nl + "Dan,45,Bangkok," + nl)
DF_Print d
DF_Print DF_Filter(d, "age > 30 and city = 'Bangkok'")
DF_Print DF_GroupBy(d, "city", "salary:mean, name:count")
DF_Print DF_FillNA(DF_FillNA(d, "median", "age"), "mean", "salary")
DF_Print DF_Describe(d)

PRINT "30,000 rows"
s = "id,g,t" + nl
FOR i = 0 TO 29999
    s = s + _TRIM$(STR$(i)) + "," + _TRIM$(STR$((i * 7919) MOD 1000)) + ",t" + _TRIM$(STR$((i * 31) MOD 5000)) + nl
NEXT
d = DF_ParseCSV(s)
PRINT DF_ToCSV$(d) = s
g = DF_GroupBy(d, "g", "id:count, id:min, t:nunique")
ok = -1
FOR i = 0 TO DF_Rows(g) - 1
    IF DF_Get#(g, i, "g") <> i OR DF_Get#(g, i, "id_count") <> 30 OR (DF_Get#(g, i, "id_min") * 7919) MOD 1000 <> i THEN ok = 0
NEXT
PRINT DF_Rows(g); ok; DF_Rows(DF_Merge(d, g, "g")); DF_Rows(DF_Merge(d, d, "t")); DF_Rows(DF_DropDuplicates(d, "t"))
f = DF_Sort(d, "t, id desc")
FOR i = 1 TO 29999
    s = DF_GetText$(f, i - 1, "t"): t = DF_GetText$(f, i, "t")
    IF s > t OR (s = t AND DF_Get#(f, i - 1, "id") <= DF_Get#(f, i, "id")) THEN ok = 0
NEXT
PRINT ok

PRINT "freed"
FOR i = 1 TO 200
    a = DF_Head(d, 100): b = DF_Compute(a, "x", "id * 2"): f = DF_Merge(a, b, "id")
    DF_SetText f, 0, "t_x", "new" + STR$(i)
    IF DF_GetText$(f, 0, "t_x") <> "new" + STR$(i) OR DF_GetText$(d, 0, "t") <> "t0" THEN ok = 0
    DF_Free a: DF_Free b: DF_Free f
NEXT
PRINT ok
a = DF_Head(d, 1): PRINT a <> d; DF_Rows(d); DF_Rows(a)
DF_Free a
PRINT DF_Rows(a); MID$(LastError$, INSTR(LastError$, "is not"))
PRINT "numbers of many digits, medians and texts"
' a column whose shown decimals round away has no point
a = DF_ParseCSV("a,b" + CHR$(10) + "1,2" + CHR$(10) + "1.00000000001,2.5")
PRINT DF_Str$(a)
' of two zeros min and max give the second
b = DF_Compute(DF_ParseCSV("c,d" + CHR$(10) + "0,1.5" + CHR$(10) + "-0,1.5"), "m", "min(c, -c)")
PRINT DF_Str$(b)
' a missing value among numbers with many digits
c = DF_Compute(DF_ParseCSV("a" + CHR$(10) + "1" + CHR$(10) + CHR$(10) + "NA" + CHR$(10) + "-2e-9" + CHR$(10) + "1e15" + CHR$(10) + "4e-28"), "b", "a / 7")
PRINT DF_Values$(c, "b, a")
PRINT DF_ToCSV$(c)
' texts read and written: 17 digits, close to the middle of two texts, powers of two
s = "9" + CHR$(10) + "0.7609624449125756, 8018263.669964836,1.6369829714997421e-06 9.933579453459727E-11," + CHR$(10) + "-135762817453541.62 7.888609052210118e-31, +33554432.000000004, nan 2.9802322387695312e-08"
c = DF_FromValues(s)
PRINT DF_Values$(c, "col0")
PRINT DF_ToCSV$(c);
' the median and quartiles of a column with equal, missing and infinite values
c = DF_ParseCSV("g,x,y" + CHR$(10) + "a,3,inf" + CHR$(10) + "a,1,2" + CHR$(10) + "b,,1" + CHR$(10) + "a,3,2" + CHR$(10) + "b,-4.5,-inf" + CHR$(10) + "a,2,7" + CHR$(10) + "c,,")
PRINT DF_ToCSV$(DF_Describe(c)); DF_ToCSV$(DF_GroupBy(c, "g", "x:median, y:median, x:std")); DF_ToCSV$(DF_FillNA(c, "median", "x"));
' the quartiles of 5000 numbers in a strange order: the same as sorted ones
s = "x"
FOR i = 0 TO 4999
    s = s + CHR$(10) + LTRIM$(STR$((i * 2377) MOD 5000))
NEXT
PRINT DF_ToCSV$(DF_Describe(DF_ParseCSV(s)));
' a text that is in memory already, one that starts like a missing value, and N/A
c = DF_ParseCSV("t" + CHR$(10) + "Bangkok" + CHR$(10) + "Nan" + CHR$(10) + "Bangkok" + CHR$(10) + "N/A" + CHR$(10) + "Nan" + CHR$(10) + "Bangkoks")
PRINT DF_ToCSV$(DF_ValueCounts(c, "t")); DF_IsNA(c, 3, "t")

KILL "frames_tmp/thai874.csv": KILL "frames_tmp/ไทย.csv"
RMDIR "frames_tmp"
SYSTEM

Hard:
DATA "0.1","3FB999999999999A"
DATA ".30000000000000004","3FD3333333333334"
DATA "1e23","44B52D02C7E14AF6"
DATA "9007199254740993","4340000000000000"
DATA "9007199254740992.5","4340000000000000"
DATA "2.2250738585072011e-308","000FFFFFFFFFFFFF"
DATA "5e-324","0000000000000001"
DATA "2.4703282292062328e-324","0000000000000001"
DATA "1.7976931348623157e308","7FEFFFFFFFFFFFFF"
DATA "123456789012345678901234567890","45F8EE90FF6C373E"
DATA "0.000001","3EB0C6F7A0B5ED8D"
DATA "8.5","4021000000000000"
DATA "77058848281.2893","4231F110B6194A10"
DATA "1.00000000000000011102230246251565404236316680908203125","3FF0000000000000"
DATA "1.00000000000000011102230246251565404236316680908203124","3FF0000000000000"
DATA "6.02214076E+23","44DFE185CA57C517"
DATA "-0.0","8000000000000000"
DATA "1e400","7FF0000000000000"
DATA "3.","4008000000000000"
DATA "12345678.9","41678C29DCCCCCCD"
DATA 1234567890123456789,-9007199254740993,9007199254740992,9007199254740991
DATA 1234567890123456800,000000000000000000012,100000000000000000000000,1e300

FUNCTION Hex16$ (v AS DOUBLE)
    DIM b AS STRING, i AS LONG, s AS STRING
    b = MKD$(v)
    FOR i = 8 TO 1 STEP -1
        s = s + RIGHT$("0" + HEX$(ASC(b, i)), 2)
    NEXT
    Hex16$ = s
END FUNCTION

SUB Kind (df AS LONG)
    PRINT DF_Type$(df, "k"); DF_Rows(df); " ";
END SUB

SUB WriteFile (file AS STRING, text AS STRING)
    DIM h AS LONG
    h = FREEFILE
    OPEN file FOR BINARY AS #h
    PUT #h, , text
    CLOSE #h
END SUB
