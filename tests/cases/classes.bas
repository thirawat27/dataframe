'$IMPORT:'dataframe_class'
$CONSOLE:ONLY
' The class DataFrame: the calls of dataframe without handles, chained.
DIM df AS DataFrame, b AS DataFrame, c AS DataFrame, i AS LONG, mark AS LONG, total AS DOUBLE, live AS LONG
DIM csv AS STRING, f AS STRING, lf AS STRING
REDIM x(0) AS DOUBLE, t(0) AS STRING
lf = CHR$(10)
csv = "name,dept,age,salary" + lf + "Ann,ops,31,40.5" + lf + "Bo,dev,25,50" + lf + "สมชาย,dev,42,61" + lf + "Di,ops,17,"

' ---- looking at it
df = DataFrame.ParseCSV(csv)
df.Print
PRINT df.Rows; df.Cols; " "; df.Shape; " "; df.Names; " "; df.Name(1); " "; df.Type("age")
PRINT df.Get(0, "salary"); df.GetText(2, "name"); df.IsNA(3, "salary"); " "; df.Unique("dept")

' ---- chains; a call leaves its own frame alone
b = df.Filter("age >= 18").GroupBy("dept", "salary:mean as pay, name:count as people").Sort("pay", -1)
b.Print
PRINT df.Rows; b.Rows; b.GetText(0, "dept")
PRINT df.Select("name, age").Head(2).ToCSV
PRINT df.Drop("salary").Rename("age", "years").Tail(1).ToJSON
PRINT df.FillNA("0", "salary").Compute("double", "salary * 2").Stat("double", "sum"); df.Quantile("age", 0.5)
PRINT df.Rolling("m2", "age", 2).Shift("before", "age").Values("m2, before")
PRINT df.Pivot("dept", "name", "age:max").Shape; " "; df.Melt("name", "age").Shape; " "; df.Transpose.Shape
PRINT df.Head(1).ToMarkdown

' ---- two frames
c = DataFrame.ParseCSV("dept,boss" + lf + "ops,Eve" + lf + "dev,Fay")
PRINT df.Merge(c, "dept").Select("name, boss").ToCSV
PRINT df.Concat(df).Rows; df.Equals(df.Copy); df.Equals(c); c.Cross(c.Rename("dept", "d").Rename("boss", "b")).Shape

' ---- arrays, and an empty frame to begin with
REDIM x(1 TO 3) AS DOUBLE, t(1 TO 3) AS STRING
FOR i = 1 TO 3: x(i) = i * 1.5: t(i) = "t" + CHR$(48 + i): NEXT
b = NEW DataFrame
b = b.AddNumbers("x", x()).AddTexts("t", t())
b.GetNumbers "x", x()
PRINT b.Shape; x(UBOUND(x)); DataFrame.DateRange("day", "2026-01-30", "2026-02-02").ToCSV

' ---- a reference names the same frame; Set and SetText change it
c = b
c.Set 0, "x", 99
c.SetText 0, "t", "new"
PRINT b.Get(0, "x"); b.GetText(0, "t")
c = b.Copy
c.Set 0, "x", 1
PRINT b.Get(0, "x"); c.Get(0, "x")

' ---- files
f = "classes_test.csv"
df.Save f
DIM again AS NEW DataFrame(f)
PRINT "file"; again.Equals(df); DataFrame.Load(f).Rows
KILL f
f = "classes_test.xlsx"
df.SaveXLSX f, "People"
PRINT "xlsx"; DataFrame.ReadXLSX(f, "People").Shape
KILL f

' ---- memory: Release frees what was made since the mark, and keeps the rest
live = Frames
mark = DataFrame.Mark
FOR i = 1 TO 200
    total = total + df.Filter("age > 20").Compute("k", "age * 2").Head(2).Stat("k", "sum")
NEXT
PRINT total; Frames - live
c = df.Head(1).Keep
DataFrame.Release mark
PRINT "released"; Frames - live; c.Rows; df.Rows
mark = DataFrame.Mark
c.Free
b = df.Head(3)
i = DataFrame.Mark
c = df.Head(2)
DataFrame.Release i
PRINT "inner"; Frames - live; b.Rows
DataFrame.Release mark
PRINT "outer"; Frames - live; df.Rows
c = DataFrame.Of(DF_Tail&(df.Raw, 1))
PRINT c.GetText(0, "name"); Frames - live
Show Older(df, 30)
' many that are freed one by one
FOR i = 1 TO 20000
    c = df.Head(1)
    c.Free
NEXT
PRINT "free"; Frames - live

' ---- errors: as with the handles
DF_Strict 0
c = df.Filter("nothing > 1")
PRINT "["; LastError$; "]"; c.Raw
PRINT c.Rows; LEN(LastError$) > 0

FUNCTION Older (d AS DataFrame, years AS LONG) AS DataFrame
    Older = d.Filter("age > " + STR$(years))
END FUNCTION

SUB Show (d AS DataFrame)
    PRINT "older"; d.Rows; d.GetText(0, "name")
END SUB

' How many frames there are now.
FUNCTION Frames&
    DIM k AS LONG, n AS LONG
    FOR k = 1 TO DFx_FTop: n = n - (DFx_FLive(k) <> 0): NEXT
    Frames& = n
END FUNCTION
