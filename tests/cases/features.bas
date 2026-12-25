' dataframe beside pandas 2.3: the tables of features.in are the results of pandas for
' windows, ranks, bins, pivots, joins, dates and texts (made by
' tests/frame/gen_features.py); numbers agree within 1e-9.
$CONSOLE:ONLY
'$IMPORT:'dataframe_analysis'
DEFLNG A-Z
DIM SHARED fileName(80) AS STRING, fileText(80) AS STRING, packed AS LONG
DIM SHARED good AS LONG, bad AS LONG
DIM a AS STRING, i AS LONG
DF_Strict 0
ReadFiles
sales = Load("sales.csv")
base1 = DF_Select(sales, "id, city, price, qty")
top = DF_Head(base1, 12)
owners = Load("owners.csv")

PRINT "windows"
w = base1
FOR i = 1 TO 8
    a = MID$("mean  sum   std   var   min   max   mediancount ", i * 6 - 5, 6)
    w = DF_Rolling(w, "r_" + RTRIM$(a), "price", 5, RTRIM$(a), 2)
NEXT
w = DF_Rolling(w, "r_p90", "price", 7, "p90", 1)
w = DF_Rolling(w, "r_mid", "price", 4, "mean", 1, "", -1)
w = DF_Rolling(w, "r_med", "price", 5, "median", 1, "", -1)
w = DF_Rolling(w, "r_full", "price", 3)
w = DF_Rolling(w, "r_city", "price", 3, "mean", 1, "city")
w = DF_Rolling(w, "r_city2", "price", 3, "median", 1, "city")
w = DF_Expanding(w, "e_mean", "price")
w = DF_Expanding(w, "e_std", "price", "std")
w = DF_Expanding(w, "e_med", "price", "median")
w = DF_Ewm(w, "ewm", "price", 5)
w = DF_Ewm(w, "ewm_city", "price", 3, "city")
Same w, "windows.csv"

PRINT "running values and changes"
w = DF_Cumulative(base1, "c_sum", "qty")
w = DF_Cumulative(w, "c_min", "qty", "min")
w = DF_Cumulative(w, "c_max", "qty", "max")
w = DF_Drop(DF_Cumulative(DF_Compute(w, "part", "qty / 4"), "c_prod", "part", "prod"), "part")
w = DF_Cumulative(w, "c_city", "qty", "sum", "city")
w = DF_Shift(w, "shift", "qty", 2)
w = DF_Shift(w, "shift_up", "city", -1)
w = DF_Shift(w, "shift_city", "price", 1, "city")
w = DF_Diff(w, "diff", "price")
w = DF_Diff(w, "diff_up", "price", -2)
w = DF_Diff(w, "diff_city", "price", 1, "city")
w = DF_PctChange(w, "pct", "price")
w = DF_PctChange(w, "pct_city", "price", 1, "city")
Same w, "running.csv"
w = base1
FOR i = 1 TO 5
    a = RTRIM$(MID$("averagemin    max    first  dense  ", i * 7 - 6, 7))
    w = DF_Rank(w, "k_" + a, "qty", a)
NEXT
w = DF_Rank(w, "k_down", "price", "average", -1)
w = DF_Rank(w, "k_city", "qty", "average", 0, "city")
w = DF_Rank(w, "k_text", "city", "min")
Same w, "ranks.csv"

PRINT "missing values"
Same DF_Fill(base1, "forward"), "forward.csv"
Same DF_Fill(base1, "back", "", 1), "back.csv"
Same DF_Fill(base1, "linear"), "linear.csv"
Same DF_Fill(base1, "linear", "price", 1), "linear1.csv"
Same DF_Fill(base1, "forward", "price", 0, "city"), "forward_city.csv"

PRINT "statistics"
Same DF_ResetIndex(DF_Corr(sales, "price, qty, stars"), -1), "corr.csv"
Same DF_ResetIndex(DF_Corr(sales, "price, qty, stars", "spearman"), -1), "spearman.csv"
Same DF_ResetIndex(DF_Cov(sales, "price, qty, stars"), -1), "cov.csv"
DIM q(0 TO 5) AS DOUBLE
q(0) = DF_Quantile#(sales, "price", .1#)
q(1) = DF_Stat#(sales, "price", "var")
q(2) = DF_Stat#(sales, "qty", "prod")
q(3) = DF_Stat#(sales, "price", "p97.5")
q(4) = DF_Stat#(sales, "qty", "mode")
q(5) = DF_Stat#(sales, "price", "std")
Same DF_AddNumbers(DF_New, "q", q()), "stat.csv"
a = "price:var, price:last, kind:last, stars:prod, stars:mode, kind:mode, price:p90, kind:join"
Same DF_GroupBy(sales, "city", a), "groups.csv"
w = DF_Transform(sales, "city", "price:mean, qty:max as most, kind:nunique")
Same DF_Select(w, "id, city, price, qty, price_mean, most, kind_nunique"), "transform.csv"
Same DF_ResetIndex(DF_Describe(DF_Select(sales, "city, kind"), "text"), -1), "describe_text.csv"
Same DF_ValueCounts(sales, "kind", -1), "counts.csv"

PRINT "bins"
w = DF_Cut(DF_Select(sales, "id, price, qty"), "four", "price", "4")
w = DF_Cut(w, "left", "price", "3", "", 0)
w = DF_Cut(w, "edges", "price", "0, 50, 100.5, 200")
w = DF_Cut(w, "names", "price", "0, 50, 100, 1000", "low, middle, high")
w = DF_Cut(w, "codes", "qty", "0, 2, 5, 8", "codes")
w = DF_QCut(w, "quart", "price", 4)
w = DF_QCut(w, "tenth", "price", 10, "codes")
w = DF_Drop(DF_Cut(DF_Compute(w, "tiny", "price / 100000"), "small", "tiny", "3"), "tiny")
w = DF_QCut(w, "three", "id", 3)
Same w, "bins.csv"

PRINT "other shapes"
Same DF_Pivot(sales, "city", "kind", "price:mean"), "pivot.csv"
Same DF_Pivot(sales, "city", "kind", "qty:sum", -1), "pivot_all.csv"
w = DF_Compute(sales, "year", "year(day)")
Same DF_Pivot(w, "year, kind", "city", "qty:sum, qty:max"), "pivot_two.csv"
Same DF_CrossTab(sales, "city", "kind"), "cross.csv"
Same DF_CrossTab(sales, "city", "kind", "", -1), "cross_all.csv"
Same DF_CrossTab(sales, "city", "kind", "all"), "cross_all_share.csv"
Same DF_CrossTab(sales, "city", "kind", "row"), "cross_row.csv"
Same DF_CrossTab(sales, "city", "kind", "col"), "cross_col.csv"
Same DF_Melt(top, "id", "price, qty"), "melt.csv"
Same DF_Melt(top, "id, city", "", "what", "much"), "melt_names.csv"
Same DF_Stack(top, "id", "price, qty"), "stack.csv"
Same DF_Transpose(DF_Select(top, "id, price, qty"), "id"), "transpose.csv"

PRINT "joins"
Same DF_Merge(top, DF_Rename(owners, "town", "city"), "city", "right"), "right.csv"
Same DF_Merge(top, owners, "city = town", "left"), "named_keys.csv"
Same DF_Merge(top, owners, "city = town", "semi"), "semi.csv"
Same DF_Merge(top, owners, "city = town", "anti"), "anti.csv"
Same DF_Cross(DF_Head(DF_Select(top, "id, city"), 3), DF_Select(owners, "town, id")), "crossed.csv"
Same DF_Concat(DF_Select(top, "id, city"), owners, "outer"), "outer.csv"
Same DF_Concat(DF_Select(top, "id, city"), owners, "inner"), "inner.csv"
Same DF_DropDuplicates(sales, "city, kind", "last"), "dup_last.csv"
Same DF_DropDuplicates(sales, "city, stars", "none"), "dup_none.csv"

PRINT "dates"
w = DF_Select(sales, "id, day")
w = DF_Compute(w, "y", "year(day)")
w = DF_Compute(w, "m", "month(day)")
w = DF_Compute(w, "d", "day(day)")
w = DF_Compute(w, "wd", "weekday(day)")
w = DF_Compute(w, "wk", "week(day)")
w = DF_Compute(w, "q", "quarter(day)")
w = DF_Compute(w, "yd", "yearday(day)")
w = DF_Drop(DF_Compute(DF_Shift(w, "was", "day"), "gap", "days(day) - days(was)"), "was")
w = DF_Compute(w, "plus", "adddays(day, 45)")
w = DF_Compute(w, "later", "addmonths(day, 3)")
w = DF_Compute(w, "before", "addmonths(day, -14)")
w = DF_Compute(w, "long", "datetext(day, 'dddd dd mmmm yyyy')")
w = DF_Compute(w, "short", "datetext(day, 'ddd dd-mmm-yy')")
Same w, "dates.csv"
a = "price:sum, price:mean, id:count as n, kind:first"
Same DF_Resample(sales, "day", "day", a), "by_day.csv"
Same DF_Resample(sales, "day", "week", a), "by_week.csv"
Same DF_Resample(sales, "day", "month", a), "by_month.csv"
Same DF_Resample(sales, "day", "quarter", a), "by_quarter.csv"
Same DF_Resample(sales, "day", "year", a), "by_year.csv"
Same DF_Resample(Load("times.csv"), "at", "hour", "v:sum as v"), "by_hour.csv"

PRINT "texts"
w = DF_Select(sales, "id, code, kind, price, qty")
w = DF_Compute(w, "up", "upper(code)")
w = DF_Compute(w, "low", "lower(code)")
w = DF_Compute(w, "title", "title(code)")
w = DF_Compute(w, "len", "len(code)")
w = DF_Compute(w, "left3", "left(code, 3)")
w = DF_Compute(w, "right2", "right(code, 2)")
w = DF_Compute(w, "mid", "mid(code, 2, 3)")
w = DF_Compute(w, "dash", "replace(code, '-', '::')")
w = DF_Compute(w, "part", "split(code, '-', 2)")
w = DF_Compute(w, "last", "split(code, '/', -1)")
w = DF_Compute(w, "has", "contains(code, 'yy')")
w = DF_Compute(w, "starts", "startswith(code, 'ab')")
w = DF_Compute(w, "ends", "endswith(code, 'x')")
w = DF_Compute(w, "num", "num(extract(code, '\d+'))")
w = DF_Compute(w, "word", "extract(code, '^([A-Za-z ]+)-', 1)")
w = DF_Compute(w, "match", "matches(code, '-[0-4]\d\d/x$')")
w = DF_Compute(w, "re", "rereplace(code, '\d+', '#')")
w = DF_Compute(w, "pad", "padleft(text(id), 5, '0')")
w = DF_Compute(w, "padr", "padright(kind, 8, '.')")
w = DF_Compute(w, "label", "kind & ' x' & qty")
w = DF_Compute(w, "size", "if(price >= 150, 'big', if(price >= 80, 'middle', 'small'))")
w = DF_Compute(w, "net", "clip(coalesce(price, 0), 20, 180)")
' (a column of nothing but digits is read back as numbers)
w = DF_AsType(w, "pad", "number")
Same DF_Drop(w, "kind, price, qty"), "texts.csv"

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

SUB Same (df AS LONG, file AS STRING)
    Matches df, Load(file), file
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
