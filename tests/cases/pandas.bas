' dataframe beside pandas 2.3: every table in tests/frame/expected (made by
' gen_expected.py, which also packs the files into pandas.in) has the same column names,
' kinds and values here, numbers within 1e-9.
$CONSOLE:ONLY
'$IMPORT:'dataframe'
DEFLNG A-Z
DIM SHARED fileName(50) AS STRING, fileText(50) AS STRING, packed AS LONG
DIM SHARED good AS LONG, bad AS LONG
DIM nl AS STRING, a AS STRING, h AS STRING, i AS LONG
nl = CHR$(10)
DF_Strict 0
ReadFiles

data1 = Load("data.csv")
depts = Load("depts.csv")
iris = Load("iris.csv")

PRINT "reading"
Check DF_Shape$(data1) = "(20, 9)", "shape"
Check DF_GetText$(data1, 0, "name") = "Smith, John", "a comma"
Check DF_GetText$(data1, 0, "note") = "said " + CHR$(34) + "hi" + CHR$(34), "quotes"
Check DF_GetText$(data1, 2, "note") = "line one" + nl + "line two", "a line break"
Check DF_GetText$(data1, 10, "name") = "Kim " + CHR$(34) + "KJ" + CHR$(34) + " Lee", "quotes inside"
Check DF_IsNA(data1, 3, "age") AND DF_IsNA(data1, 4, "salary") AND DF_IsNA(data1, 4, "city") AND DF_IsNA(data1, 3, "note"), "NA, null and empty are missing"
Check DF_Type$(data1, "age") = "number" AND DF_Type$(data1, "joined") = "text", "types"
Same data1, "read.csv"
Matches DF_ParseCSV(DF_ToCSV$(data1)), data1, "round trip"
Matches DF_ParseCSV(DF_ToCSV$(data1, "tab"), "tab"), data1, "round trip with tabs"

PRINT "describe"
Same DF_ResetIndex(DF_Describe(data1), -1), "describe_data.csv"
Same DF_ResetIndex(DF_Describe(iris), -1), "describe_iris.csv"

PRINT "groups"
a = "age:mean, salary:sum, salary:mean, score:std, age:count, salary:median, age:min, age:max, "
Same DF_GroupBy(data1, "dept", a + "city:nunique, name:first, note:first, id:size as size"), "groupby_dept.csv"
Same DF_GroupBy(data1, "dept, city", "salary:sum, id:count"), "groupby_two.csv"
a = "sepal_length:mean, sepal_length:std, sepal_width:mean, sepal_width:std, "
Same DF_GroupBy(iris, "species", a + "petal_length:mean, petal_length:std, petal_width:mean, petal_width:std"), "groupby_iris.csv"
g = DF_GroupBy(data1, "dept")
Check DF_Names$(g) = "dept, size" AND DF_Get#(g, 0, "size") = 7, "sizes when no aggregate is named"
Check DF_Names$(DF_GroupBy(data1, "dept", "age:max as oldest")) = "dept, oldest", "a named aggregate"
Fails DF_GroupBy(data1, "dept", "city:sum"), "the sum of a text column"
Fails DF_GroupBy(data1, "dept", "age:average"), "an unknown aggregate"
Fails DF_GroupBy(data1, "dept", "age"), "a column without an aggregate"

PRINT "sort"
Same DF_Sort(data1, "dept, age desc"), "sort_multi.csv"
Same DF_Sort(data1, "age"), "sort_age.csv"
Same DF_Sort(data1, "salary", -1), "sort_salary_desc.csv"
Same DF_Sort(data1, "city"), "sort_city.csv"

PRINT "filter"
Same DF_Filter(data1, "age > 30 and city = 'Bangkok'"), "filter_a.csv"
Same DF_Filter(data1, "not (dept = " + CHR$(34) + "HR" + CHR$(34) + " or isna(salary))"), "filter_b.csv"
Same DF_Filter(data1, "city in ('Bangkok', 'Phuket') AND score >= 8"), "filter_c.csv"
Same DF_Filter(data1, "age != 34"), "filter_d.csv"
Same DF_Filter(data1, "salary / 1000 > 50"), "filter_e.csv"
f = DF_Filter(data1, "dept = 'Mgmt'")
PRINT DF_Str$(DF_Select(f, "id, name"))
Fails DF_Filter(data1, "nope > 3"), "an unknown column"
Fails DF_Filter(data1, "age > 'x'"), "a number beside a text"
Fails DF_Filter(data1, "age + 1"), "a number as condition"
Fails DF_Filter(data1, "age > "), "half an expression"
Fails DF_Filter(data1, "city = 'Bangkok"), "an open quote"
Fails DF_Filter(data1, "dept = 'a' and age"), "and with a number"
Fails DF_Filter(data1, ""), "nothing"
Fails DF_Filter(data1, "age > 3 3"), "something left over"
Check DF_Rows(DF_Filter(DF_Rename(data1, "salary", "monthly pay"), "`monthly pay` > 100000")) = 2, "a name between backticks"

PRINT "merge"
l = DF_Select(data1, "id, name, dept")
Same DF_Merge(l, depts, "dept", "inner"), "merge_inner.csv"
Same DF_Merge(l, depts, "dept", "left"), "merge_left.csv"
Same DF_Merge(l, depts, "dept", "outer"), "merge_outer.csv"
Fails DF_Merge(l, depts, "dept", "cross"), "an unknown kind of merge"
Fails DF_Merge(l, depts, "id"), "a key that one frame does not have"

PRINT "dummies and labels"
s = DF_Select(data1, "age, dept, city")
Same DF_GetDummies(s, "dept, city"), "dummies.csv"
Check DF_Cols(DF_GetDummies(s)) = 1 + 4 + 3, "every text column"
Check DF_Cols(DF_GetDummies(s, "", -1)) = 1 + 3 + 2, "without the first of each"
Same DF_LabelEncode(DF_Select(data1, "dept"), "dept"), "label_dept.csv"
Check DF_Classes$ = Text$("expected/label_dept_classes.txt"), "classes"
Fails DF_LabelEncode(data1, "age"), "labels of a number column"

PRINT "missing values"
n = DF_Select(data1, "age, salary, score")
Same DF_FillNA(n, "mean"), "fill_mean.csv"
Same DF_FillNA(n, "median"), "fill_median.csv"
Same DF_FillNA(DF_Select(data1, "city, dept"), "mode", "city"), "fill_mode.csv"
Same DF_DropNA(data1, "age, salary"), "dropna_subset.csv"
Check DF_Rows(DF_DropNA(data1)) = 3, "rows with every field"
f = DF_FillNA(data1, "0")
Check DF_Get#(f, 3, "age") = 0 AND DF_IsNA(f, 4, "city"), "a number fills number columns"
f = DF_FillNA(data1, "Unknown")
Check DF_GetText$(f, 4, "city") = "Unknown" AND DF_IsNA(f, 3, "age"), "a text fills text columns"
Check DF_GetText$(DF_FillNA(data1, "0", "city"), 4, "city") = "0", "a number in a text column that is named"
Check DF_Get#(DF_FillNA(data1, "mode", "age"), 3, "age") = 34, "the mode of a number column"
Fails DF_FillNA(data1, "Unknown", "age"), "a text in a number column"
Fails DF_FillNA(data1, "mean", "city"), "the mean of texts"

PRINT "computed columns"
c = DF_Compute(DF_Select(data1, "id, age, salary, score"), "mix", "(age + score) / 2")
c = DF_Compute(c, "bonus", "salary * 0.1 + 100")
c = DF_Compute(c, "rounded", "round(salary / 7, 2)")
c = DF_Compute(c, "power", "-score ^ 2 + age % 5")
c = DF_Compute(c, "flag", "age > 30 and score < 8")
Same c, "compute.csv"
f = DF_Compute(c, "age", "age * 2")
Check DF_Cols(f) = DF_Cols(c) AND DF_Get#(f, 0, "age") = 68, "a name that exists is replaced"
Check DF_GetText$(DF_Compute(data1, "label", "'row'"), 0, "label") = "row", "a text"
Check DF_Get#(DF_Compute(data1, "m", "min(age, 30)"), 0, "m") = 30, "min"
Fails DF_Compute(data1, "x", "age + 'a'"), "a number and a text"
Fails DF_Compute(data1, "x", "foo(age)"), "an unknown function"

PRINT "counts"
Same DF_ValueCounts(data1, "city"), "value_counts_city.csv"
Same DF_ValueCounts(data1, "dept"), "value_counts_dept.csv"
Check DF_Unique$(data1, "city") = Text$("expected/unique_city.txt"), "unique cities"
Check DF_Unique$(iris, "species") = "setosa" + nl + "versicolor" + nl + "virginica", "unique species"
a = nl + DF_Unique$(data1, "age") + nl
Check INSTR(a, nl + "34" + nl) > 0 AND INSTR(a, nl + nl) = 0, "unique numbers, none missing"

PRINT "tables"
Check DF_Str$(DF_Head(iris, 6), 0) = Text$("expected/table_iris_head.txt"), "head of iris"
Check DF_Str$(iris) = Text$("expected/table_iris_long.txt"), "iris, 10 rows"
Check DF_Str$(DF_Head(DF_Select(data1, "id, age, city, salary, score"), 8), 0) = Text$("expected/table_data.txt"), "a table with missing values"

PRINT "rows and columns"
Check DF_Rows(DF_Head(data1, 3)) = 3 AND DF_Rows(DF_Head(data1, -18)) = 2 AND DF_Rows(DF_Head(data1, 100)) = 20, "head"
Check DF_Rows(DF_Tail(data1, 4)) = 4 AND DF_Rows(DF_Tail(data1, -18)) = 2, "tail"
f = DF_ResetIndex(DF_Tail(data1, 2), -1)
Check DF_GetText$(f, 0, "index") = "18", "the old index as a column"
Check DF_Names$(DF_ResetIndex(DF_Tail(data1, 2))) = DF_Names$(data1), "the index dropped"
Check DF_Names$(DF_Select(data1, "name, id")) = "name, id", "select in another order"
Check DF_Cols(DF_Drop(data1, "name, note, joined")) = 6, "drop"
Check DF_Name$(DF_Rename(data1, "id", "key"), 0) = "key", "rename"
Fails DF_Select(data1, "id, id"), "one column twice"
Fails DF_Drop(data1, "zzz"), "drop an unknown column"
Fails DF_Rename(data1, "id", "age"), "rename to a name that exists"
Fails DF_Rename(data1, "nope", "x"), "rename an unknown column"
f = DF_Concat(DF_Head(data1, 2), DF_Tail(data1, 3))
Check DF_Rows(f) = 5 AND DF_GetText$(f, 2, "name") = "Lek", "concat"
f = DF_Select(DF_Tail(data1, 1), "note, joined, score, salary, dept, city, age, name, id")
Check DF_Rows(DF_Concat(DF_Head(data1, 1), f)) = 2, "concat in another column order"
Fails DF_Concat(data1, DF_Select(data1, "id")), "concat with other columns"

PRINT "types"
f = DF_AsType(data1, "age", "text")
Check DF_Type$(f, "age") = "text" AND DF_GetText$(f, 0, "age") = "34" AND DF_IsNA(f, 3, "age"), "to text"
Fails DF_Concat(f, data1), "concat of a text and a number column"
Check DF_Get#(DF_AsType(f, "age", "number"), 0, "age") = 34, "and back"
Fails DF_AsType(data1, "name", "number"), "names as numbers"
Check DF_IsNA(DF_AsType(data1, "name", "coerce"), 0, "name"), "coerce"
Fails DF_AsType(data1, "age", "date"), "an unknown type"

PRINT "cells"
f = DF_Select(data1, "id, name, age")
DF_Set f, 1, "age", 99
DF_SetText f, 1, "name", "Zed"
Check DF_Get#(f, 1, "age") = 99 AND DF_GetText$(f, 1, "name") = "Zed", "set"
Check DF_Get#(data1, 1, "age") = 28 AND DF_GetText$(data1, 1, "name") = "Mary Jones", "the frame it came from is as before"
DF_SetText f, 1, "name", ""
Check DF_IsNA(f, 1, "name"), "an empty text is missing"
DF_Set f, 1, "name", 1
PRINT "  "; LastError$
DF_SetText f, 1, "age", "x"
PRINT "  "; LastError$
a = DF_GetText$(f, 20, "age"): PRINT "  "; LastError$
a = DF_GetText$(f, -1, "age"): PRINT "  "; LastError$
Check DF_GetText$(f, 0, "age") = "34", "a number as text"
a = DF_Values$(f, "id, age")
Check LEFT$(a, 7) = "20, 2" + nl + "1", "values"
Check DF_Values$(f) = a, "every number column"
a = DF_Values$(f, "name"): PRINT "  "; LastError$
Matches DF_FromValues(DF_Values$(n), "age, salary, score"), n, "values and back"
a = DF_ColumnValues$(data1, "age")
Check LEFT$(a, 3) = "20" + nl, "one column"
f = DF_SetColumnValues(data1, "age_copy", a)
Check DF_Cols(f) = 10 AND DF_Get#(f, 0, "age_copy") = 34, "set a column"
Check DF_Rows(DF_WhereValues(data1, DF_ColumnValues$(DF_Compute(data1, "old", "age > 40"), "old"))) = 5, "rows of a mask"
Fails DF_WhereValues(data1, "2" + nl + "1, 0" + nl), "a mask of another length"
Fails DF_WhereValues(data1, "bad text"), "a mask that is none"
Fails DF_SetColumnValues(data1, "x", "3" + nl + "0, 0, 0"), "a column of another length"

PRINT "long and deep expressions"
h = "id = 1"
FOR i = 1 TO 100000: h = h + " or id = -1": NEXT
Check DF_Rows(DF_Filter(data1, h)) = 1, "100,000 times or"
h = "0"
FOR i = 1 TO 100000: h = h + " + 1": NEXT
FOR i = 1 TO 100000: h = h + " * 1": NEXT
Check DF_Get#(DF_Compute(data1, "s", h), 0, "s") = 100000, "a sum of 100,000"
Check DF_Get#(DF_Compute(data1, "s", "100 - 10 - 5 + 2 * 3 / 4 % 5"), 0, "s") = 86.5, "from left to right"
Fails DF_Filter(data1, STRING$(100000, "(") + "age > 1" + STRING$(100000, ")")), "100,000 brackets"
Fails DF_Filter(data1, "age > " + STRING$(100000, "-") + "1"), "100,000 signs"
h = "": FOR i = 1 TO 100000: h = h + "not ": NEXT
Fails DF_Filter(data1, h + "age > 1"), "100,000 times not"
h = "": FOR i = 1 TO 100000: h = h + "abs(": NEXT
Fails DF_Filter(data1, "age > " + h + "1" + STRING$(100000, ")")), "100,000 functions"
Check DF_Rows(DF_Filter(data1, STRING$(20, "(") + "age > 30" + STRING$(20, ")"))) = 12, "20 brackets"

PRINT good; "right,"; bad; "wrong"
SYSTEM

' Standard input: "#file name" before each file, "#end" at the end.
SUB ReadFiles ()
    DIM s AS STRING
    DO
        LINE INPUT s
        IF s = "#end" THEN EXIT DO
        IF LEFT$(s, 6) = "#file " THEN
            packed = packed + 1
            fileName(packed) = MID$(s, 7)
        ELSE
            IF fileText(packed) <> "" THEN fileText(packed) = fileText(packed) + CHR$(10)
            fileText(packed) = fileText(packed) + s
        END IF
    LOOP
END SUB

FUNCTION Text$ (file AS STRING)
    DIM i AS LONG
    FOR i = 1 TO packed
        IF fileName(i) = file THEN Text$ = fileText(i): EXIT FUNCTION
    NEXT
    PRINT "no file "; file
END FUNCTION

FUNCTION Load& (file AS STRING)
    Load& = DF_ParseCSV(Text$(file))
    IF LastError$ <> "" THEN PRINT file; ": "; LastError$
END FUNCTION

SUB Check (right AS LONG, what AS STRING)
    IF right THEN
        good = good + 1
        PRINT "  ok: "; what
    ELSE
        bad = bad + 1
        PRINT "  WRONG: "; what; " "; LastError$
    END IF
END SUB

' A call that has to fail: no frame, and a message.
SUB Fails (df AS LONG, what AS STRING)
    DIM e AS STRING
    e = LastError$
    IF df = 0 AND e <> "" THEN
        good = good + 1
        IF LEN(e) > 100 THEN e = LEFT$(e, 100) + "..."
        PRINT "  "; what; ": "; e
    ELSE
        bad = bad + 1
        PRINT "  WRONG, no error: "; what
    END IF
END SUB

SUB Same (df AS LONG, file AS STRING)
    Matches df, Load("expected/" + file), file
END SUB

SUB Matches (df AS LONG, want AS LONG, what AS STRING)
    DIM r AS LONG, k AS LONG, n AS STRING, x AS DOUBLE, y AS DOUBLE, m AS DOUBLE, e AS STRING
    IF df = 0 THEN Check 0, what: EXIT SUB
    IF DF_Names$(df) <> DF_Names$(want) THEN e = "columns " + DF_Names$(df)
    IF DF_Rows(df) <> DF_Rows(want) THEN e = "rows"
    FOR k = 0 TO DF_Cols(want) - 1
        IF e <> "" THEN EXIT FOR
        n = DF_Name$(want, k)
        IF DF_Type$(df, n) <> DF_Type$(want, n) THEN e = "type of " + n: EXIT FOR
        FOR r = 0 TO DF_Rows(want) - 1
            IF DF_IsNA(df, r, n) <> DF_IsNA(want, r, n) THEN
                e = n + " row" + STR$(r) + " missing"
            ELSEIF DF_IsNA(want, r, n) THEN
            ELSEIF DF_Type$(want, n) = "text" THEN
                IF DF_GetText$(df, r, n) <> DF_GetText$(want, r, n) THEN e = n + " row" + STR$(r) + ": " + DF_GetText$(df, r, n)
            ELSE
                x = DF_Get#(df, r, n): y = DF_Get#(want, r, n)
                m = 1
                IF ABS(x) > m THEN m = ABS(x)
                IF ABS(y) > m THEN m = ABS(y)
                IF ABS(x - y) > m * 1D-9 THEN e = n + " row" + STR$(r) + ":" + STR$(x) + " and not" + STR$(y)
            END IF
            IF e <> "" THEN EXIT FOR
        NEXT
    NEXT
    IF e = "" THEN Check -1, what ELSE Check 0, what + ": " + e
END SUB
