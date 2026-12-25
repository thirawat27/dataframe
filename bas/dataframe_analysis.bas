'===============================================================================
' dataframe_analysis ('$IMPORT:'dataframe_analysis')
'===============================================================================
' More to do with the frames of dataframe: running windows, ranks, bins, pivot tables and
' other shapes, and dates.
'
'   '$IMPORT:'dataframe_analysis'
'   df = DF_ToDate&(DF_ReadCSV&("sales.csv"), "day", "dd/mm/yyyy")
'   m = DF_Resample&(df, "day", "month", "sales:sum as sales")
'   DF_Print DF_Rolling&(m, "mean3", "sales", 3)
'   DF_Print DF_Pivot&(df, "town", "product", "sales:sum")
'
'   windows        DF_Rolling& DF_Expanding& DF_Ewm& DF_Cumulative& DF_Shift& DF_Diff&
'                  DF_PctChange& DF_Rank& DF_Fill&
'   statistics     DF_Stat# DF_Quantile# DF_Transform& DF_Cut& DF_QCut& DF_Sample&
'   shapes         DF_Pivot& DF_CrossTab& DF_Melt& DF_Stack& DF_Transpose& DF_Explode&
'                  DF_SplitColumn& DF_ConcatColumns& DF_Cross& DF_Map& DF_Replace&
'   dates          DF_ToDate& DF_Resample& DF_DateRange&
' It is a module of its own so that programs that need none of this do not carry it.
'===============================================================================

'$IMPORT:'dataframe'

' ---------------------------------------------------------------- windows, order and ranks

' The functions of this part add (or replace) the column newCol$. With by$ ("dept, city")
' each group of rows is counted on its own; a row with a missing key gets a missing value.

' A function of the last size rows (this one included) of a number column: sum, mean, std,
' var, median, count, min, max or a percentile such as p90. With fewer than least values
' that are not missing the result is missing; least = 0 is the whole window (count: any).
' centered <> 0 puts this row in the middle of the window.
'   DF_Rolling&(df, "avg7", "sales", 7, "mean", 1)
FUNCTION DF_Rolling& (df AS LONG, newCol AS STRING, colName AS STRING, size AS LONG, OPTIONAL func AS STRING = "mean", OPTIONAL least AS LONG = 0, OPTIONAL by AS STRING = "", OPTIONAL centered AS LONG = 0)
    DIM h AS LONG, fn AS LONG, few AS LONG
    fn = DFx_WindowFunc&(func)
    IF fn THEN
        few = least
        IF size < 1 THEN
            DFx_Say "a window has at least 1 row, not " + DFx_I$(size)
        ELSEIF few < 0 OR few > size THEN
            DFx_Say "the least number of values is 0 to " + DFx_I$(size) + ", not " + DFx_I$(few)
        ELSE
            IF few = 0 AND fn <> 5 THEN few = size
            h = DFx_Windows&(df, newCol, colName, by, 1, size, few, fn, centered)
        END IF
    END IF
    DF_Rolling& = DFx_H&(h)
END FUNCTION

' The same over all rows from the first one to this one.
FUNCTION DF_Expanding& (df AS LONG, newCol AS STRING, colName AS STRING, OPTIONAL func AS STRING = "mean", OPTIONAL least AS LONG = 1, OPTIONAL by AS STRING = "")
    DIM h AS LONG, fn AS LONG
    fn = DFx_WindowFunc&(func)
    IF fn THEN
        IF least < 0 THEN
            DFx_Say "the least number of values cannot be below 0"
        ELSE
            h = DFx_Windows&(df, newCol, colName, by, 1, 2147483000, least, fn, 0)
        END IF
    END IF
    DF_Expanding& = DFx_H&(h)
END FUNCTION

' The exponentially weighted mean: each row back counts 1 - 2 / (span + 1) times as much
' (as pandas ewm(span=...).mean()).
FUNCTION DF_Ewm& (df AS LONG, newCol AS STRING, colName AS STRING, span AS DOUBLE, OPTIONAL by AS STRING = "")
    DIM h AS LONG
    IF span >= 1 AND span < 1D300 THEN
        h = DFx_Windows&(df, newCol, colName, by, 2, 0, 0, 0, span)
    ELSE
        DFx_Say "the span must be 1 or more"
    END IF
    DF_Ewm& = DFx_H&(h)
END FUNCTION

' The running sum, prod, min, max or count of a column. A missing value stays missing and
' does not count. (count takes text columns too.)
FUNCTION DF_Cumulative& (df AS LONG, newCol AS STRING, colName AS STRING, OPTIONAL func AS STRING = "sum", OPTIONAL by AS STRING = "")
    DIM h AS LONG, fn AS LONG
    fn = DFx_AggNumber&(DFx_Trim$(func))
    SELECT CASE fn
        CASE 1, 5, 7, 8, 13
            h = DFx_Windows&(df, newCol, colName, by, 3, 0, 0, fn, 0)
        CASE ELSE
            DFx_Say "unknown running function '" + func + "' (sum, prod, min, max, count)"
    END SELECT
    DF_Cumulative& = DFx_H&(h)
END FUNCTION

' The value n rows above (below when n is negative); numbers or text.
FUNCTION DF_Shift& (df AS LONG, newCol AS STRING, colName AS STRING, OPTIONAL n AS LONG = 1, OPTIONAL by AS STRING = "")
    DIM h AS LONG, i AS LONG, k AS LONG, r AS LONG, groups AS LONG, rows AS LONG, q AS _INTEGER64
    REDIM g(0 TO 0) AS LONG
    REDIM start(0 TO 0) AS LONG
    REDIM list(0 TO 0) AS LONG
    i = DFx_Of&(df, colName)
    IF i >= 0 THEN
        IF DFx_By&(df, by, g(), groups) THEN
            rows = DFx_FRows(df)
            DIM ix(0 TO rows) AS LONG
            FOR r = 0 TO rows - 1: ix(r) = r: NEXT
            DFx_InGroups ix(), rows, g(), groups, start(), list()
            FOR r = 0 TO rows - 1: ix(r) = -1: NEXT
            FOR k = 0 TO groups - 1
                FOR r = start(k) TO start(k + 1) - 1
                    q = r
                    q = q - n
                    IF q >= start(k) AND q < start(k + 1) THEN ix(list(r)) = list(q)
                NEXT
            NEXT
            h = DFx_Placed&(df, newCol, DFx_Take&(DFx_Col&(df, i), ix(), rows))
        END IF
    END IF
    DF_Shift& = DFx_H&(h)
END FUNCTION

' The value less the one n rows above.
FUNCTION DF_Diff& (df AS LONG, newCol AS STRING, colName AS STRING, OPTIONAL n AS LONG = 1, OPTIONAL by AS STRING = "")
    DF_Diff& = DFx_H&(DFx_Windows&(df, newCol, colName, by, 4, n, 0, 0, 0))
END FUNCTION

' The change from the value n rows above as a part of it: 0.1 is 10% more.
FUNCTION DF_PctChange& (df AS LONG, newCol AS STRING, colName AS STRING, OPTIONAL n AS LONG = 1, OPTIONAL by AS STRING = "")
    DF_PctChange& = DFx_H&(DFx_Windows&(df, newCol, colName, by, 5, n, 0, 0, 0))
END FUNCTION

' The rank of each value from 1 (the smallest; the largest with descending <> 0), of
' numbers or texts. Equal values: method$ "average" of their places, "min", "max", "first"
' (in row order) or "dense" (min, and the next value gets the next number).
FUNCTION DF_Rank& (df AS LONG, newCol AS STRING, colName AS STRING, OPTIONAL method AS STRING = "average", OPTIONAL descending AS LONG = 0, OPTIONAL by AS STRING = "")
    DIM h AS LONG, i AS LONG, way AS LONG, rows AS LONG, r AS LONG, k AS LONG, a AS LONG, b AS LONG
    DIM groups AS LONG, dense AS LONG, x AS DOUBLE
    REDIM g(0 TO 0) AS LONG
    REDIM start(0 TO 0) AS LONG
    REDIM list(0 TO 0) AS LONG
    SELECT CASE LCASE$(DFx_Trim$(method))
        CASE "", "average", "mean": way = 1
        CASE "min": way = 2
        CASE "max": way = 3
        CASE "first": way = 4
        CASE "dense": way = 5
        CASE ELSE: DFx_Say "unknown rank method '" + method + "' (average, min, max, first, dense)"
    END SELECT
    IF way THEN
        i = DFx_Of&(df, colName)
        IF i >= 0 THEN
            IF DFx_By&(df, by, g(), groups) THEN
                rows = DFx_FRows(df)
                DIM key(0 TO rows) AS DOUBLE, ix(0 TO rows) AS LONG, y(0 TO rows) AS DOUBLE
                DFx_Keys DFx_Col&(df, i), key()
                FOR r = 0 TO rows - 1: ix(r) = r: y(r) = DFx_NaN#: NEXT
                DFx_SortBy ix(), rows, key(), descending
                DFx_InGroups ix(), rows, g(), groups, start(), list()
                FOR k = 0 TO groups - 1
                    dense = 0
                    a = start(k)
                    DO WHILE a < start(k + 1)
                        x = key(list(a))
                        ' (missing values come last)
                        IF x <> x THEN EXIT DO
                        b = a
                        DO WHILE b + 1 < start(k + 1)
                            IF key(list(b + 1)) <> x THEN EXIT DO
                            b = b + 1
                        LOOP
                        dense = dense + 1
                        FOR r = a TO b
                            SELECT CASE way
                                CASE 1: y(list(r)) = (CDBL(a) + b) / 2 - start(k) + 1
                                CASE 2: y(list(r)) = a - start(k) + 1
                                CASE 3: y(list(r)) = b - start(k) + 1
                                CASE 4: y(list(r)) = r - start(k) + 1
                                CASE 5: y(list(r)) = dense
                            END SELECT
                        NEXT
                        a = b + 1
                    LOOP
                NEXT
                h = DFx_Placed&(df, newCol, DFx_NumCol&(y(), rows))
            END IF
        END IF
    END IF
    DF_Rank& = DFx_H&(h)
END FUNCTION

' Fills missing values from their neighbours: "forward" (the last value above), "back" (the
' next one below) or "linear" (numbers on a straight line between both; after the last
' value that value). At most limit of them in a row (0: all). Missing values before the first
' value (forward, linear) or after the last (back) stay. cols$ = "" is every column that fits.
FUNCTION DF_Fill& (df AS LONG, method AS STRING, OPTIONAL cols AS STRING = "", OPTIONAL limit AS LONG = 0, OPTIONAL by AS STRING = "")
    DIM h AS LONG, t AS LONG, way AS LONG, n AS LONG, given AS LONG, i AS LONG, c AS LONG, rows AS LONG
    DIM groups AS LONG, k AS LONG, r AS LONG, p AS LONG, last AS LONG, d AS LONG, a AS LONG, b AS LONG, moved AS LONG, todo AS LONG
    REDIM item(0 TO 0) AS STRING
    REDIM idx(0 TO 0) AS LONG
    REDIM g(0 TO 0) AS LONG
    REDIM start(0 TO 0) AS LONG
    REDIM list(0 TO 0) AS LONG
    SELECT CASE LCASE$(DFx_Trim$(method))
        CASE "forward", "ffill": way = 1
        CASE "back", "backward", "bfill": way = 2
        CASE "linear", "interpolate": way = 3
        CASE ELSE: DFx_Say "unknown fill method '" + method + "' (forward, back, linear)"
    END SELECT
    IF limit < 0 THEN DFx_Say "the limit cannot be below 0": way = 0
    IF way THEN
        IF DFx_Ok&(df) THEN
            DFx_Split DFx_Clean$(cols), item(), n
            given = n
            IF DFx_Listed&(df, item(), n, -1, idx()) THEN
                IF DFx_By&(df, by, g(), groups) THEN
                    rows = DFx_FRows(df)
                    DIM ix(0 TO rows) AS LONG
                    FOR r = 0 TO rows - 1: ix(r) = r: NEXT
                    DFx_InGroups ix(), rows, g(), groups, start(), list()
                    h = DFx_Clone&(df)
                    FOR i = 0 TO n - 1
                        c = DFx_Col&(df, idx(i))
                        IF way = 3 THEN
                            IF DFx_CKind(c) = 1 THEN
                                t = DFx_Windows&(df, DFx_ColTitle$(df, idx(i)), DFx_ColTitle$(df, idx(i)), by, 6, limit, 0, 0, 0)
                                DFx_SetCol h, idx(i), DFx_Share&(DFx_Col&(t, idx(i)))
                                DFx_DropFrame t
                            ELSEIF given THEN
                                DFx_Say "cannot fill the text column '" + DFx_ColTitle$(df, idx(i)) + "' along a line (use forward or back)"
                            END IF
                        ELSE
                            FOR r = 0 TO rows - 1: ix(r) = r: NEXT
                            moved = 0
                            todo = groups
                            IF DFx_Gaps&(c) = 0 THEN todo = 0
                            FOR k = 0 TO todo - 1
                                IF way = 1 THEN a = start(k): b = start(k + 1) - 1: d = 1 ELSE a = start(k + 1) - 1: b = start(k): d = -1
                                last = -1
                                p = 0
                                FOR r = a TO b STEP d
                                    IF DFx_Missing&(c, list(r)) THEN
                                        p = p + 1
                                        IF last >= 0 AND (limit = 0 OR p <= limit) THEN ix(list(r)) = last: moved = -1
                                    ELSE
                                        last = list(r)
                                        p = 0
                                    END IF
                                NEXT
                            NEXT
                            IF moved THEN DFx_SetCol h, idx(i), DFx_Take&(c, ix(), rows)
                        END IF
                        IF DFx_Msg <> "" THEN DFx_DropFrame h: h = 0: EXIT FOR
                    NEXT
                END IF
            END IF
        END IF
    END IF
    DF_Fill& = DFx_H&(h)
END FUNCTION

' ---------------------------------------------------------------- more statistics

' One number for a column: sum, mean, std, var, median, count, size, min, max, prod,
' nunique, mode, first, last or a percentile (p90). Missing values are left out.
FUNCTION DF_Stat# (df AS LONG, colName AS STRING, func AS STRING)
    DIM i AS LONG, fn AS LONG, c AS LONG, k AS LONG, x AS DOUBLE
    x = DFx_NaN#
    fn = DFx_AggNumber&(DFx_Trim$(func))
    IF fn = 0 OR fn = 15 THEN
        DFx_Say "unknown statistic '" + func + "' (sum, mean, std, var, median, count, size, min, max, prod, nunique, mode, first, last, p90)"
    ELSE
        i = DFx_Of&(df, colName)
        IF i >= 0 THEN
            c = DFx_Col&(df, i)
            IF DFx_CKind(c) = 2 AND fn <> 5 AND fn <> 6 AND fn <> 10 THEN
                DFx_Say "cannot take " + DFx_AggName$(fn) + " of the text column '" + DFx_ColTitle$(df, i) + "'"
            ELSE
                DIM g(0 TO DFx_FRows(df)) AS LONG
                k = DFx_Aggregate&(c, fn, g(), 1)
                x = DFx_NumAt#(k, 0)
                DFx_DropCol k
            END IF
        END IF
    END IF
    DFx_Sync
    DF_Stat# = x
END FUNCTION

' The value below which the part q (0 to 1) of a number column lies: .5 is the median.
FUNCTION DF_Quantile# (df AS LONG, colName AS STRING, q AS DOUBLE)
    DIM i AS LONG, n AS LONG, x AS DOUBLE
    REDIM s(0 TO 0) AS DOUBLE
    x = DFx_NaN#
    IF q >= 0 AND q <= 1 THEN
        i = DFx_Of&(df, colName)
        IF i >= 0 THEN
            IF DFx_CKind(DFx_Col&(df, i)) = 1 THEN
                DFx_Present DFx_Col&(df, i), s(), n
                IF n THEN x = DFx_Percentile#(s(), 0, n, q)
            ELSE
                DFx_Say "cannot take a quantile of the text column '" + DFx_ColTitle$(df, i) + "'"
            END IF
        END IF
    ELSE
        DFx_Say "a quantile is a number from 0 to 1"
    END IF
    DFx_Sync
    DF_Quantile# = x
END FUNCTION

' The group statistics of DF_GroupBy& beside every row, all rows kept: the columns
' "salary_mean" or, with "salary:mean as avg", "avg". Rows with a missing key get missing.
FUNCTION DF_Transform& (df AS LONG, keys AS STRING, aggs AS STRING)
    DIM h AS LONG, n AS LONG, i AS LONG, k AS LONG, groups AS LONG, t AS LONG
    REDIM colName(0 TO 0) AS STRING
    REDIM fn(0 TO 0) AS LONG
    REDIM title(0 TO 0) AS STRING
    REDIM src(0 TO 0) AS LONG
    REDIM g(0 TO 0) AS LONG
    IF DFx_Aggs&(DFx_Clean$(aggs), colName(), fn(), title(), n) THEN
        IF DFx_Ok&(df) THEN
            IF n = 0 THEN
                DFx_Say "transform needs at least one aggregation such as salary:mean"
            ELSEIF DFx_Trim$(keys) = "" THEN
                DFx_Say "transform needs at least one key column"
            ELSEIF DFx_By&(df, keys, g(), groups) THEN
                IF DFx_Sources&(df, colName(), fn(), n, src()) THEN
                    h = DFx_Clone&(df)
                    FOR i = 0 TO n - 1
                        k = DFx_Aggregate&(src(i), fn(i), g(), groups)
                        t = DFx_WithCol&(h, title(i), DFx_Take&(k, g(), DFx_FRows(df)))
                        DFx_DropCol k
                        DFx_DropFrame h
                        h = t
                    NEXT
                END IF
            END IF
        END IF
    END IF
    DF_Transform& = DFx_H&(h)
END FUNCTION

' Puts a number column into bins and adds the bin of each row as text, "(18, 60]". bins$ is
' how many of equal width ("4") or their edges ("0, 18, 60, 120"); a bin has its right edge
' (rightEdge = 0: its left one). labels$ names them ("child, adult, senior"); "codes" gives
' the numbers 0, 1, 2, ... A value outside the edges is missing.
FUNCTION DF_Cut& (df AS LONG, newCol AS STRING, colName AS STRING, bins AS STRING, OPTIONAL labels AS STRING = "", OPTIONAL rightEdge AS LONG = -1)
    DF_Cut& = DFx_H&(DFx_Bins&(df, newCol, colName, bins, labels, rightEdge, 0))
END FUNCTION

' Bins with about equally many rows: parts = 4 cuts at the quartiles. labels$ as in DF_Cut&.
FUNCTION DF_QCut& (df AS LONG, newCol AS STRING, colName AS STRING, parts AS LONG, OPTIONAL labels AS STRING = "")
    DIM h AS LONG
    IF parts < 1 OR parts > 100000 THEN
        DFx_Say "the number of parts is 1 to 100000, not " + DFx_I$(parts)
    ELSE
        h = DFx_Bins&(df, newCol, colName, "", labels, -1, parts)
    END IF
    DF_QCut& = DFx_H&(h)
END FUNCTION

' Rows picked by chance: n of them, or the part n when it is below 1 (.1 is a tenth). The
' same seed picks the same rows again; 0 takes one from the clock. repeats <> 0 can pick a
' row more than once. (RND of the program is not touched.)
FUNCTION DF_Sample& (df AS LONG, n AS DOUBLE, OPTIONAL seed AS LONG = 0, OPTIONAL repeats AS LONG = 0)
    DIM h AS LONG, rows AS LONG, want AS LONG, i AS LONG, k AS LONG, s AS _INTEGER64
    IF DFx_Ok&(df) THEN
        rows = DFx_FRows(df)
        IF n < 0 OR n > 2147483000 OR n <> n THEN
            DFx_Say "cannot pick that many rows"
        ELSE
            IF n < 1 THEN want = CLNG(n * rows) ELSE want = INT(n)
            IF want > rows AND (repeats = 0 OR rows = 0) THEN
                DFx_Say "cannot pick " + DFx_I$(want) + " of " + DFx_I$(rows) + " rows"
            ELSE
                s = seed
                IF s = 0 THEN s = INT(TIMER(.001) * 1000) + 1
                s = ABS(s) * 2654435 MOD 2147483646 + 1
                i = rows
                IF want > i THEN i = want
                DIM ix(0 TO i) AS LONG, pick(0 TO want) AS LONG
                FOR i = 0 TO rows - 1: ix(i) = i: NEXT
                FOR i = 0 TO want - 1
                    ' the generator of Park and Miller: 1 to 2147483646
                    s = s * 48271 MOD 2147483647
                    IF repeats THEN
                        pick(i) = (s - 1) * rows \ 2147483646
                    ELSE
                        k = i + (s - 1) * (rows - i) \ 2147483646
                        SWAP ix(i), ix(k)
                        pick(i) = ix(i)
                    END IF
                NEXT
                h = DFx_Rows&(df, pick(), want)
            END IF
        END IF
    END IF
    DF_Sample& = DFx_H&(h)
END FUNCTION

' ---------------------------------------------------------------- other shapes

' A table with a row for each value of rowCols$ and a column for each value of colCols$; the
' cells hold an aggregation of DF_GroupBy&, "sales:sum" (several give the columns
' sales_sum_North, ...). A cell without rows is missing. totals <> 0 adds the row and the
' column "All" (the row names become text).
'   DF_Pivot&(df, "city", "month", "sales:sum")
FUNCTION DF_Pivot& (df AS LONG, rowCols AS STRING, colCols AS STRING, aggs AS STRING, OPTIONAL totals AS LONG = 0)
    DIM h AS LONG, n AS LONG
    REDIM colName(0 TO 0) AS STRING
    REDIM fn(0 TO 0) AS LONG
    REDIM title(0 TO 0) AS STRING
    IF DFx_Aggs&(DFx_Clean$(aggs), colName(), fn(), title(), n) THEN
        IF n = 0 THEN
            DFx_Say "pivot needs an aggregation such as sales:sum"
        ELSEIF DFx_Ok&(df) THEN
            h = DFx_PivotTable&(df, rowCols, colCols, colName(), fn(), title(), n, totals, 0)
        END IF
    END IF
    DF_Pivot& = DFx_H&(h)
END FUNCTION

' How often the values of two columns (or lists of columns) come together. share$ gives parts
' of 1 instead: "all" of the whole table, "row" of the row, "col" of the column.
FUNCTION DF_CrossTab& (df AS LONG, rowCols AS STRING, colCols AS STRING, OPTIONAL share AS STRING = "", OPTIONAL totals AS LONG = 0)
    DIM h AS LONG, way AS LONG
    DIM colName(0 TO 1) AS STRING, fn(0 TO 1) AS LONG, title(0 TO 1) AS STRING
    way = -1
    SELECT CASE LCASE$(DFx_Trim$(share))
        CASE "": way = 1
        CASE "all": way = 2
        CASE "row", "rows", "index": way = 3
        CASE "col", "cols", "column", "columns": way = 4
        CASE ELSE: DFx_Say "unknown share '" + share + "' (all, row, col)"
    END SELECT
    IF way > 0 THEN
        IF DFx_Ok&(df) THEN
            fn(0) = 6
            h = DFx_PivotTable&(df, rowCols, colCols, colName(), fn(), title(), 1, totals, way)
        END IF
    END IF
    DF_CrossTab& = DFx_H&(h)
END FUNCTION

' From wide to long: a row for each of the columns valueCols$ (all others when ""), with the
' columns idCols$, the name of the column and its value. Numbers beside texts become text.
FUNCTION DF_Melt& (df AS LONG, idCols AS STRING, OPTIONAL valueCols AS STRING = "", OPTIONAL nameCol AS STRING = "variable", OPTIONAL valueCol AS STRING = "value")
    DF_Melt& = DFx_H&(DFx_Long&(df, idCols, valueCols, nameCol, valueCol, 0))
END FUNCTION

' Like DF_Melt&, but the values of a row stay together and missing ones are left out. (The
' way back is DF_Pivot&(df, "id", "variable", "value:first").)
FUNCTION DF_Stack& (df AS LONG, idCols AS STRING, OPTIONAL valueCols AS STRING = "", OPTIONAL nameCol AS STRING = "variable", OPTIONAL valueCol AS STRING = "value")
    DF_Stack& = DFx_H&(DFx_Long&(df, idCols, valueCols, nameCol, valueCol, -1))
END FUNCTION

' Rows become columns: the first column, "column", holds the old column names, and each row
' a column named after its value in nameCol$ (its row name when "").
FUNCTION DF_Transpose& (df AS LONG, OPTIONAL nameCol AS STRING = "")
    DIM h AS LONG, i AS LONG, r AS LONG, j AS LONG, n AS LONG, by AS LONG, kind AS LONG, c AS LONG
    DIM m AS _MEM, id AS LONG, x AS DOUBLE, nm AS STRING
    by = -1
    IF DFx_Ok&(df) THEN
        IF nameCol <> "" THEN by = DFx_Of&(df, nameCol)
        IF DFx_FRows(df) > 100000 THEN DFx_Say "a frame of " + DFx_I$(DFx_FRows(df)) + " rows is too long to transpose"
    END IF
    IF DFx_Msg = "" THEN
        DIM src(0 TO DFx_FCols(df)) AS LONG
        kind = 1
        FOR i = 0 TO DFx_FCols(df) - 1
            IF i <> by THEN
                src(n) = i: n = n + 1
                IF DFx_CKind(DFx_Col&(df, i)) = 2 THEN kind = 2
            END IF
        NEXT
        h = DFx_NewFrame&(n)
        c = DFx_NewCol&(2, n)
        m = DFx_CData(c)
        FOR j = 0 TO n - 1
            id = DFx_Id&(DFx_ColTitle$(df, src(j)))
            _MEMPUT m, m.OFFSET + j * 4, id
        NEXT
        DFx_AddCol h, "column", c
        FOR r = 0 TO DFx_FRows(df) - 1
            c = DFx_NewCol&(kind, n)
            m = DFx_CData(c)
            FOR j = 0 TO n - 1
                IF kind = 1 THEN
                    x = DFx_NumAt#(DFx_Col&(df, src(j)), r)
                    _MEMPUT m, m.OFFSET + j * 8, x
                ELSE
                    nm = DFx_CellText$(DFx_Col&(df, src(j)), r)
                    id = 0
                    IF nm <> "" THEN id = DFx_Id&(nm)
                    _MEMPUT m, m.OFFSET + j * 4, id
                END IF
            NEXT
            IF by < 0 THEN nm = DFx_LabelText$(df, r) ELSE nm = DFx_CellText$(DFx_Col&(df, by), r)
            IF nm = "" THEN nm = "Unnamed: " + DFx_I$(r)
            DFx_AddCol h, nm, c
        NEXT
        h = DFx_Checked&(h)
    END IF
    DF_Transpose& = DFx_H&(h)
END FUNCTION

' Cuts a text column at each separator into new text columns: "Ann Lee" at " " into
' "first, last". The last one takes what is left; parts that are not there are missing.
FUNCTION DF_SplitColumn& (df AS LONG, colName AS STRING, separator AS STRING, newCols AS STRING)
    DIM h AS LONG, t AS LONG, i AS LONG, n AS LONG, k AS LONG, r AS LONG, c AS LONG, rows AS LONG
    DIM p AS LONG, q AS LONG, s AS STRING, part AS STRING, id AS LONG, m AS _MEM
    REDIM item(0 TO 0) AS STRING
    i = DFx_TextOf&(df, colName)
    IF i >= 0 THEN
        DFx_Split DFx_Clean$(newCols), item(), n
        IF separator = "" THEN
            DFx_Say "the separator cannot be empty"
        ELSEIF n = 0 THEN
            DFx_Say "split needs names for the new columns"
        ELSE
            rows = DFx_FRows(df)
            c = DFx_Col&(df, i)
            DIM fresh(0 TO n) AS LONG
            FOR k = 0 TO n - 1: fresh(k) = DFx_Empty&(2, rows): NEXT
            FOR r = 0 TO rows - 1
                id = DFx_IdAt&(c, r)
                IF id THEN
                    s = DFx_S(id)
                    p = 1
                    FOR k = 0 TO n - 1
                        q = 0
                        IF k < n - 1 THEN q = INSTR(p, s, separator)
                        IF q = 0 THEN q = LEN(s) + 1
                        part = MID$(s, p, q - p)
                        IF part <> "" THEN
                            id = DFx_Id&(DFx_Clean$(part))
                            m = DFx_CData(fresh(k))
                            _MEMPUT m, m.OFFSET + r * 4, id
                        END IF
                        p = q + LEN(separator)
                        IF p > LEN(s) THEN EXIT FOR
                    NEXT
                END IF
            NEXT
            h = DFx_Clone&(df)
            FOR k = 0 TO n - 1
                t = DFx_WithCol&(h, item(k), fresh(k))
                DFx_DropFrame h
                h = t
            NEXT
        END IF
    END IF
    DF_SplitColumn& = DFx_H&(h)
END FUNCTION

' A row for each part of a text column ("red;green" at ";" gives two rows); the other
' columns repeat. A missing text keeps its one row.
FUNCTION DF_Explode& (df AS LONG, colName AS STRING, separator AS STRING)
    DIM h AS LONG, i AS LONG, r AS LONG, c AS LONG, k AS LONG, rows AS LONG, p AS LONG, q AS LONG, n AS LONG
    DIM s AS STRING, id AS LONG, m AS _MEM, cap AS LONG
    i = DFx_TextOf&(df, colName)
    IF i >= 0 THEN
        IF separator = "" THEN
            DFx_Say "the separator cannot be empty"
        ELSE
            rows = DFx_FRows(df)
            c = DFx_Col&(df, i)
            cap = rows + 16
            REDIM ix(0 TO cap) AS LONG
            REDIM part(0 TO cap) AS LONG
            FOR r = 0 TO rows - 1
                id = DFx_IdAt&(c, r)
                s = ""
                IF id THEN s = DFx_S(id)
                p = 1
                DO
                    q = INSTR(p, s, separator)
                    IF q = 0 THEN q = LEN(s) + 1
                    IF n = cap THEN
                        cap = cap * 2
                        REDIM _PRESERVE ix(0 TO cap) AS LONG
                        REDIM _PRESERVE part(0 TO cap) AS LONG
                    END IF
                    ix(n) = r
                    part(n) = 0
                    IF q > p THEN part(n) = DFx_Id&(DFx_Clean$(MID$(s, p, q - p)))
                    n = n + 1
                    p = q + LEN(separator)
                LOOP UNTIL q > LEN(s)
            NEXT
            h = DFx_Rows&(df, ix(), n)
            k = DFx_NewCol&(2, n)
            m = DFx_CData(k)
            FOR r = 0 TO n - 1
                id = part(r)
                _MEMPUT m, m.OFFSET + r * 4, id
            NEXT
            DFx_SetCol h, i, k
        END IF
    END IF
    DF_Explode& = DFx_H&(h)
END FUNCTION

' The columns of b beside those of a (row by row; both have as many rows).
FUNCTION DF_ConcatColumns& (a AS LONG, b AS LONG)
    DIM h AS LONG, i AS LONG
    IF DFx_Ok&(a) THEN
        IF DFx_Ok&(b) THEN
            IF DFx_FRows(a) <> DFx_FRows(b) THEN
                DFx_Say "the frames have " + DFx_I$(DFx_FRows(a)) + " and " + DFx_I$(DFx_FRows(b)) + " rows"
            ELSE
                h = DFx_Clone&(a)
                FOR i = 0 TO DFx_FCols(b) - 1
                    DFx_AddCol h, DFx_ColTitle$(b, i), DFx_Share&(DFx_Col&(b, i))
                NEXT
                h = DFx_Checked&(h)
            END IF
        END IF
    END IF
    DF_ConcatColumns& = DFx_H&(h)
END FUNCTION

' Every row of a with every row of b.
FUNCTION DF_Cross& (a AS LONG, b AS LONG)
    DIM h AS LONG, n AS LONG, r AS LONG, s AS LONG, k AS LONG, i AS LONG, nm AS STRING
    IF DFx_Ok&(a) THEN
        IF DFx_Ok&(b) THEN
            IF CDBL(DFx_FRows(a)) * DFx_FRows(b) > 100000000 THEN
                DFx_Say "the joined frame has too many rows"
            ELSE
                n = DFx_FRows(a) * DFx_FRows(b)
                DIM l(0 TO n) AS LONG, q(0 TO n) AS LONG
                FOR r = 0 TO DFx_FRows(a) - 1
                    FOR s = 0 TO DFx_FRows(b) - 1
                        l(k) = r: q(k) = s: k = k + 1
                    NEXT
                NEXT
                h = DFx_NewFrame&(n)
                FOR i = 0 TO DFx_FCols(a) - 1
                    nm = DFx_ColTitle$(a, i)
                    IF DFx_Look&(b, nm) >= 0 THEN nm = nm + "_x"
                    DFx_AddCol h, nm, DFx_Take&(DFx_Col&(a, i), l(), n)
                NEXT
                FOR i = 0 TO DFx_FCols(b) - 1
                    nm = DFx_ColTitle$(b, i)
                    IF DFx_Look&(a, nm) >= 0 THEN nm = nm + "_y"
                    DFx_AddCol h, nm, DFx_Take&(DFx_Col&(b, i), q(), n)
                NEXT
                h = DFx_Checked&(h)
            END IF
        END IF
    END IF
    DF_Cross& = DFx_H&(h)
END FUNCTION

' ---------------------------------------------------------------- other values

' Adds the column newCol$ with each value of a column looked up in pairs$:
' "HR = Human Resources, Eng = Engineering". A value that is not in the list becomes other$
' (missing when ""). When all new values are numbers the column is a number column.
FUNCTION DF_Map& (df AS LONG, newCol AS STRING, colName AS STRING, pairs AS STRING, OPTIONAL other AS STRING = "")
    DIM h AS LONG, i AS LONG, c AS LONG
    i = DFx_Of&(df, colName)
    IF i >= 0 THEN
        c = DFx_Looked&(df, i, pairs, other, 0)
        IF c THEN h = DFx_Placed&(df, newCol, c)
    END IF
    DF_Map& = DFx_H&(h)
END FUNCTION

' Replaces whole values in the listed columns (all when ""): "N/K = , Bangkok = BKK". The
' other values stay; nothing behind = makes a value missing. A number column takes numbers.
' (A part of a text: replace() in DF_Compute&.)
FUNCTION DF_Replace& (df AS LONG, pairs AS STRING, OPTIONAL cols AS STRING = "")
    DIM h AS LONG, n AS LONG, i AS LONG, c AS LONG, given AS LONG
    REDIM item(0 TO 0) AS STRING
    REDIM idx(0 TO 0) AS LONG
    IF DFx_Ok&(df) THEN
        DFx_Split DFx_Clean$(cols), item(), n
        given = n
        IF DFx_Listed&(df, item(), n, -1, idx()) THEN
            h = DFx_Clone&(df)
            FOR i = 0 TO n - 1
                IF given THEN c = DFx_Looked&(df, idx(i), pairs, "", 1) ELSE c = DFx_Looked&(df, idx(i), pairs, "", 2)
                IF c = 0 THEN DFx_DropFrame h: h = 0: EXIT FOR
                DFx_SetCol h, idx(i), c
            NEXT
        END IF
    END IF
    DF_Replace& = DFx_H&(h)
END FUNCTION

' ---------------------------------------------------------------- dates

' A date in a frame is a text, 2024-12-31 or 2024-12-31 23:59:00, so it sorts, groups and
' prints as any text. DF_Compute& takes it apart: year(day), weekday(day), days(b) - days(a),
' adddays(day, 7), datetext(day, "d mmmm bbbb", "th").

' Turns a column into such dates. format$ says how they are written now: "dd/mm/yyyy",
' "d mmm yy", "yyyy-mm-dd hh:nn:ss", "dd/mm/bbbb" (b: a year of the Buddhist era, 2567), month
' names in English or Thai; "excel" for the numbers of a sheet, "unix" for seconds since
' 1970. "" reads 2024-12-31, 2024/12/31 and ISO 8601 with a time (a zone is turned into
' UTC). A text that is no date is an error, with coerce <> 0 it becomes missing.
FUNCTION DF_ToDate& (df AS LONG, colName AS STRING, OPTIONAL format AS STRING = "", OPTIONAL coerce AS LONG = 0)
    DIM h AS LONG, i AS LONG, r AS LONG, rows AS LONG, c AS LONG, k AS LONG, way AS LONG, ok AS LONG
    DIM day AS LONG, sec AS DOUBLE, clock AS LONG, id AS LONG, m AS _MEM, x AS DOUBLE, f AS STRING
    i = DFx_Of&(df, colName)
    IF i >= 0 THEN
        f = DFx_Clean$(format)
        SELECT CASE LCASE$(DFx_Trim$(f))
            CASE "": way = 1
            CASE "excel": way = 2
            CASE "unix": way = 3
            CASE ELSE: way = 4
        END SELECT
        c = DFx_Col&(df, i)
        rows = DFx_FRows(df)
        IF DFx_CKind(c) = 1 AND way < 2 THEN way = 5
        IF DFx_CKind(c) = 2 AND (way = 2 OR way = 3) THEN DFx_Say "column '" + DFx_ColTitle$(df, i) + "' is text; " + f + " dates are numbers"
        IF way = 4 THEN IF DFx_DatePattern&(f) = 0 THEN way = 0
        IF DFx_Msg = "" THEN
            ' twin(r) is the first row with the text of row r, which is read once; -1 when missing
            DIM d(0 TO rows) AS LONG, s(0 TO rows) AS DOUBLE, twin(0 TO rows) AS LONG, seen(0 TO DFx_STop) AS LONG
            FOR r = 0 TO rows - 1
                twin(r) = -1
                IF DFx_CKind(c) = 2 THEN
                    id = DFx_IdAt&(c, r)
                    IF id THEN IF seen(id) THEN twin(r) = seen(id) - 1 ELSE seen(id) = r + 1
                END IF
                IF twin(r) < 0 AND DFx_Missing&(c, r) = 0 THEN
                    SELECT CASE way
                        CASE 2, 3: x = DFx_NumAt#(c, r): ok = DFx_SerialDate&(x, way, day, sec)
                        CASE 4: ok = DFx_ReadDate&(DFx_CellText$(c, r), day, sec)
                        CASE ELSE: ok = DFx_IsoDate&(DFx_CellText$(c, r), day, sec)
                    END SELECT
                    IF ok THEN
                        d(r) = day: s(r) = sec: twin(r) = r
                        IF sec <> 0 OR DFx_DateClock <> 0 THEN clock = -1
                    ELSEIF coerce = 0 THEN
                        DFx_Say "column '" + DFx_ColTitle$(df, i) + "', row " + DFx_I$(r) + ": '" + DFx_CellText$(c, r) + "' is not a date" + DFx_InFormat$(f)
                        EXIT FOR
                    END IF
                END IF
            NEXT
        END IF
        IF DFx_Msg = "" THEN
            k = DFx_NewCol&(2, rows)
            m = DFx_CData(k)
            FOR r = 0 TO rows - 1
                id = 0
                IF twin(r) = r THEN
                    id = DFx_Id&(DFx_DateText$(d(r), s(r), clock))
                ELSEIF twin(r) >= 0 THEN
                    id = DFx_IdAt&(k, twin(r))
                    IF id THEN DFx_SRefs(id) = DFx_SRefs(id) + 1
                END IF
                _MEMPUT m, m.OFFSET + r * 4, id
            NEXT
            h = DFx_Clone&(df)
            DFx_SetCol h, i, k
        END IF
    END IF
    DF_ToDate& = DFx_H&(h)
END FUNCTION

' One row for each period between the first and the last date, with aggregations as in
' DF_GroupBy& (the number of rows when ""): every$ is "hour", "day", "week" (from Monday),
' "month", "quarter" or "year". The date column holds the first day of the period. Periods
' without rows are there too: sums and counts are 0, the rest missing.
'   DF_Resample&(df, "day", "month", "sales:sum, sales:mean")
FUNCTION DF_Resample& (df AS LONG, dateCol AS STRING, every AS STRING, OPTIONAL aggs AS STRING = "")
    DIM h AS LONG, i AS LONG, n AS LONG, r AS LONG, rows AS LONG, unit AS LONG, day AS LONG, sec AS DOUBLE
    DIM lo AS _INTEGER64, hi AS _INTEGER64, q AS _INTEGER64, seen AS LONG, groups AS LONG, c AS LONG, k AS LONG
    DIM m AS _MEM, id AS LONG
    REDIM colName(0 TO 0) AS STRING
    REDIM fn(0 TO 0) AS LONG
    REDIM title(0 TO 0) AS STRING
    REDIM src(0 TO 0) AS LONG
    unit = DFx_DateUnit&(every)
    IF unit THEN
        IF DFx_Aggs&(DFx_Clean$(aggs), colName(), fn(), title(), n) THEN i = DFx_Of&(df, dateCol) ELSE i = -1
        IF i >= 0 THEN
            IF n = 0 THEN
                n = 1
                REDIM colName(0 TO 1) AS STRING
                REDIM fn(0 TO 1) AS LONG
                REDIM title(0 TO 1) AS STRING
                colName(0) = DFx_ColTitle$(df, i)
                fn(0) = 6
                title(0) = "size"
            END IF
            c = DFx_Col&(df, i)
            rows = DFx_FRows(df)
            DIM at(0 TO rows) AS _INTEGER64, g(0 TO rows) AS LONG, known(0 TO DFx_STop) AS LONG
            FOR r = 0 TO rows - 1
                g(r) = -1
                IF DFx_Missing&(c, r) = 0 THEN
                    ' (a text is read once: known() has its first row, counted from 1)
                    id = 0
                    IF DFx_CKind(c) = 2 THEN id = DFx_IdAt&(c, r)
                    IF known(id) THEN
                        q = at(known(id) - 1)
                    ELSE
                        IF DFx_IsoDate&(DFx_CellText$(c, r), day, sec) = 0 THEN
                            DFx_Say "column '" + DFx_ColTitle$(df, i) + "', row " + DFx_I$(r) + ": '" + DFx_CellText$(c, r) + "' is not a date such as 2024-12-31 (DF_ToDate reads other forms)"
                            EXIT FOR
                        END IF
                        q = DFx_Period&&(day, sec, unit)
                        IF id THEN known(id) = r + 1
                    END IF
                    at(r) = q
                    g(r) = 0
                    IF seen = 0 OR q < lo THEN lo = q
                    IF seen = 0 OR q > hi THEN hi = q
                    seen = -1
                END IF
            NEXT
            IF seen <> 0 AND hi - lo >= 10000000 THEN DFx_Say "that makes " + DFx_I$(hi - lo + 1) + " periods; take longer ones"
            IF DFx_Msg = "" THEN
                IF DFx_Sources&(df, colName(), fn(), n, src()) THEN
                    IF seen THEN groups = hi - lo + 1
                    FOR r = 0 TO rows - 1
                        IF g(r) = 0 THEN g(r) = at(r) - lo
                    NEXT
                    h = DFx_NewFrame&(groups)
                    k = DFx_NewCol&(2, groups)
                    m = DFx_CData(k)
                    FOR r = 0 TO groups - 1
                        DFx_PeriodStart lo + r, unit, day, sec
                        id = DFx_Id&(DFx_DateText$(day, sec, unit = 1))
                        _MEMPUT m, m.OFFSET + r * 4, id
                    NEXT
                    DFx_AddCol h, DFx_ColTitle$(df, i), k
                    FOR r = 0 TO n - 1
                        DFx_AddCol h, title(r), DFx_Aggregate&(src(r), fn(r), g(), groups)
                    NEXT
                    h = DFx_Checked&(h)
                END IF
            END IF
        END IF
    END IF
    DF_Resample& = DFx_H&(h)
END FUNCTION

' A frame with one column of dates from firstDate$ to lastDate$ ("2024-01-31"), a day,
' week, month, quarter or year (or hour) apart. A month without that day takes its last one.
FUNCTION DF_DateRange& (colName AS STRING, firstDate AS STRING, lastDate AS STRING, OPTIONAL every AS STRING = "day")
    DIM h AS LONG, t AS LONG, unit AS LONG, a AS LONG, b AS LONG, sa AS DOUBLE, sb AS DOUBLE, n AS LONG
    DIM day AS LONG, sec AS DOUBLE, k AS LONG, m AS _MEM, id AS LONG, clock AS LONG, size AS DOUBLE
    unit = DFx_DateUnit&(every)
    IF unit THEN
        IF DFx_IsoDate&(firstDate, a, sa) = 0 THEN
            DFx_Say "'" + firstDate + "' is not a date such as 2024-12-31"
        ELSEIF DFx_IsoDate&(lastDate, b, sb) = 0 THEN
            DFx_Say "'" + lastDate + "' is not a date such as 2024-12-31"
        ELSE
            size = CDBL(b) - a
            IF unit = 1 THEN size = size * 24
            IF size > 10000000 THEN DFx_Say "that is too many dates"
        END IF
    END IF
    IF unit <> 0 AND DFx_Msg = "" THEN
        clock = (sa <> 0 OR unit = 1)
        n = 0
        REDIM ids(0 TO 1023) AS LONG
        DO
            DFx_StepDate a, sa, unit, n, day, sec
            IF day > b OR (day = b AND sec > sb) OR day > 2932896 THEN EXIT DO
            IF n > UBOUND(ids) THEN REDIM _PRESERVE ids(0 TO n * 2) AS LONG
            ids(n) = DFx_Id&(DFx_DateText$(day, sec, clock))
            n = n + 1
        LOOP
        k = DFx_NewCol&(2, n)
        m = DFx_CData(k)
        FOR t = 0 TO n - 1
            id = ids(t)
            _MEMPUT m, m.OFFSET + t * 4, id
        NEXT
        t = DFx_NewFrame&(n)
        h = DFx_WithCol&(t, DFx_Trim$(DFx_Clean$(colName)), k)
        DFx_DropFrame t
    END IF
    DF_DateRange& = DFx_H&(h)
END FUNCTION

' ---------------------------------------------------------------- texts and columns

' Whether a column has missing values.
FUNCTION DFx_Gaps& (c AS LONG)
    DIM r AS LONG, m AS _MEM, o AS _OFFSET, x AS DOUBLE, id AS LONG
    m = DFx_CData(c): o = m.OFFSET
    IF DFx_CKind(c) = 1 THEN
        FOR r = 0 TO DFx_CRows(c) - 1
            x = _MEMGET(m, o + r * 8, DOUBLE)
            IF x <> x THEN DFx_Gaps& = -1: EXIT FUNCTION
        NEXT
    ELSE
        FOR r = 0 TO DFx_CRows(c) - 1
            id = _MEMGET(m, o + r * 4, LONG)
            IF id = 0 THEN DFx_Gaps& = -1: EXIT FUNCTION
        NEXT
    END IF
END FUNCTION

' ---------------------------------------------------------------- windows, bins and tables inside

' The index of a text column, or -1 with an error.
FUNCTION DFx_TextOf& (df AS LONG, colName AS STRING)
    DIM i AS LONG
    i = DFx_Of&(df, colName)
    IF i >= 0 THEN
        IF DFx_CKind(DFx_Col&(df, i)) = 1 THEN
            DFx_Say "column '" + DFx_ColTitle$(df, i) + "' holds numbers; convert it with astype"
            i = -1
        END IF
    END IF
    DFx_TextOf& = i
END FUNCTION

' The groups of the rows by the columns by$: g(r) is the group of row r, -1 when a key is
' missing. "" makes one group of all rows. 0 when a column is not there.
FUNCTION DFx_By& (f AS LONG, by AS STRING, g() AS LONG, groups AS LONG)
    DIM n AS LONG
    REDIM item(0 TO 0) AS STRING
    REDIM idx(0 TO 0) AS LONG
    REDIM g(0 TO DFx_FRows(f)) AS LONG
    DFx_Split DFx_Clean$(by), item(), n
    groups = 1
    IF n THEN
        IF DFx_Listed&(f, item(), n, 0, idx()) = 0 THEN EXIT FUNCTION
        DFx_RowKinds f, idx(), 0, idx(), n, 0, g(), groups
    END IF
    DFx_By& = -1
END FUNCTION

' Numbers the groups of nk key columns in the order of the keys; ix() has the first row of
' each. g(r) is -1 for a row with a missing key.
SUB DFx_SortedGroups (f AS LONG, idx() AS LONG, nk AS LONG, g() AS LONG, groups AS LONG, ix() AS LONG)
    DIM rows AS LONG, r AS LONG, k AS LONG, i AS LONG
    rows = DFx_FRows(f)
    REDIM g(0 TO rows) AS LONG
    DFx_RowKinds f, idx(), 0, idx(), nk, 0, g(), groups
    DIM rank(0 TO groups) AS LONG, key(0 TO rows) AS DOUBLE
    REDIM ix(0 TO groups) AS LONG
    FOR r = 0 TO rows - 1
        IF g(r) = k THEN ix(k) = r: k = k + 1
    NEXT
    groups = k
    FOR i = nk - 1 TO 0 STEP -1
        DFx_Keys DFx_Col&(f, idx(i)), key()
        DFx_SortBy ix(), groups, key(), 0
    NEXT
    FOR k = 0 TO groups - 1: rank(g(ix(k))) = k: NEXT
    FOR r = 0 TO rows - 1
        IF g(r) >= 0 THEN g(r) = rank(g(r))
    NEXT
END SUB

' The columns the aggregations read; 0 when one is not there or is text for a sum.
FUNCTION DFx_Sources& (f AS LONG, colName() AS STRING, fn() AS LONG, n AS LONG, src() AS LONG)
    DIM i AS LONG, k AS LONG
    REDIM src(0 TO n) AS LONG
    FOR i = 0 TO n - 1
        k = DFx_Find&(f, colName(i))
        IF k < 0 THEN EXIT FUNCTION
        src(i) = DFx_Col&(f, k)
        IF DFx_CKind(src(i)) = 2 AND DFx_NumbersOnly&(fn(i)) THEN
            DFx_Say "cannot take " + DFx_AggName$(fn(i)) + " of the text column '" + colName(i) + "'"
            EXIT FUNCTION
        END IF
    NEXT
    DFx_Sources& = -1
END FUNCTION

' The number of a function a window can have, or 0 with an error.
FUNCTION DFx_WindowFunc& (func AS STRING)
    DIM fn AS LONG
    fn = DFx_AggNumber&(DFx_Trim$(func))
    SELECT CASE fn
        CASE 1 TO 5, 7, 8, 12, IS >= 10000
            DFx_WindowFunc& = fn
        CASE ELSE
            DFx_Say "unknown window function '" + func + "' (sum, mean, std, var, median, count, min, max, p90)"
    END SELECT
END FUNCTION

' Runs one of the window calculations group by group and adds its column: 1 rolling (p <> 0:
' centered), 2 ewm (span p), 3 running fn, 4 difference, 5 change, 6 straight line.
FUNCTION DFx_Windows& (df AS LONG, newCol AS STRING, colName AS STRING, by AS STRING, op AS LONG, n AS LONG, least AS LONG, fn AS LONG, p AS DOUBLE)
    DIM i AS LONG, c AS LONG, rows AS LONG, r AS LONG, k AS LONG, groups AS LONG, m AS LONG, s AS LONG, nan AS DOUBLE
    REDIM g(0 TO 0) AS LONG
    REDIM start(0 TO 0) AS LONG
    REDIM list(0 TO 0) AS LONG
    i = DFx_Of&(df, colName)
    IF i < 0 THEN EXIT FUNCTION
    c = DFx_Col&(df, i)
    IF DFx_CKind(c) = 2 AND (op <> 3 OR fn <> 5) THEN
        DFx_Say "column '" + DFx_ColTitle$(df, i) + "' is text; this needs numbers"
        EXIT FUNCTION
    END IF
    IF DFx_By&(df, by, g(), groups) = 0 THEN EXIT FUNCTION
    rows = DFx_FRows(df)
    nan = DFx_NaN#
    DIM x(0 TO rows) AS DOUBLE, y(0 TO rows) AS DOUBLE, ix(0 TO rows) AS LONG
    DFx_Gather c, x(), 0
    FOR r = 0 TO rows - 1
        ix(r) = r
        IF op = 6 THEN y(r) = x(r) ELSE y(r) = nan
    NEXT
    DFx_InGroups ix(), rows, g(), groups, start(), list()
    DIM a(0 TO rows) AS DOUBLE, b(0 TO rows) AS DOUBLE
    FOR k = 0 TO groups - 1
        s = start(k)
        m = start(k + 1) - s
        FOR r = 0 TO m - 1: a(r) = x(list(s + r)): NEXT
        IF op = 1 AND fn = 5 THEN
            ' (the count is a sum of ones and zeros, and least counts rows, as in pandas)
            FOR r = 0 TO m - 1
                IF a(r) = a(r) THEN a(r) = 1 ELSE a(r) = 0
            NEXT
        END IF
        SELECT CASE op
            CASE 1
                IF fn = 4 OR fn >= 10000 THEN
                    IF fn = 4 THEN DFx_RollPart a(), b(), m, n, least, .5, p <> 0 ELSE DFx_RollPart a(), b(), m, n, least, (fn - 10000) / 10000, p <> 0
                ELSEIF fn = 5 THEN
                    DFx_Roll a(), b(), m, n, least, 1, p <> 0
                ELSE
                    DFx_Roll a(), b(), m, n, least, fn, p <> 0
                END IF
            CASE 2: DFx_Fade a(), b(), m, p
            CASE 3: DFx_Running a(), b(), m, fn
            CASE 4, 5
                FOR r = 0 TO m - 1
                    b(r) = nan
                    IF CDBL(r) - n >= 0 AND CDBL(r) - n < m THEN
                        IF op = 4 THEN b(r) = a(r) - a(r - n) ELSE b(r) = a(r) / a(r - n) - 1
                    END IF
                NEXT
            CASE 6: DFx_Straight a(), b(), m, n
        END SELECT
        FOR r = 0 TO m - 1: y(list(s + r)) = b(r): NEXT
    NEXT
    DFx_Windows& = DFx_Placed&(df, newCol, DFx_NumCol&(y(), rows))
END FUNCTION

' b(i) is function fn of the last size values of a() up to i. The values are cut into blocks of
' the size of the window, so that a window is the end of one block and the start of the next:
' nothing is ever taken away from a sum, which would leave rounding errors behind.
SUB DFx_Roll (a() AS DOUBLE, b() AS DOUBLE, m AS LONG, size AS LONG, least AS LONG, fn AS LONG, centered AS LONG)
    DIM ahead AS LONG, total AS LONG, w AS LONG, i AS LONG, j AS LONG, v AS DOUBLE, n AS LONG, s AS DOUBLE
    DIM q AS DOUBLE, d AS DOUBLE, how AS LONG, back AS LONG
    ' how two parts join: 1 sums, 2 means and squares, 3 the smaller, 4 the larger
    IF m = 0 THEN EXIT SUB
    IF centered THEN
        IF (size - 1) \ 2 < m THEN ahead = (size - 1) \ 2 ELSE ahead = m
    END IF
    total = m + ahead
    w = size
    IF w > total THEN w = total
    SELECT CASE fn
        CASE 3, 12: how = 2
        CASE 7: how = 3
        CASE 8: how = 4
        CASE ELSE: how = 1
    END SELECT
    ' for every place: count, value and squares from the start of its block, and to its end
    DIM pn(0 TO total) AS LONG, ps(0 TO total) AS DOUBLE, pq(0 TO total) AS DOUBLE
    DIM sn(0 TO total) AS LONG, ss(0 TO total) AS DOUBLE, sq(0 TO total) AS DOUBLE
    FOR back = 0 TO 1
        n = 0: s = 0: q = 0
        FOR j = 0 TO total - 1
            i = j
            IF back THEN i = total - 1 - j
            IF back THEN
                IF i MOD w = w - 1 THEN n = 0: s = 0: q = 0
            ELSE
                IF i MOD w = 0 THEN n = 0: s = 0: q = 0
            END IF
            IF i < m THEN
                v = a(i)
                IF v = v THEN
                    n = n + 1
                    SELECT CASE how
                        CASE 1: s = s + v
                        CASE 2: d = v - s: s = s + d / n: q = q + d * (v - s)
                        CASE 3: IF n = 1 OR v < s THEN s = v
                        CASE 4: IF n = 1 OR v > s THEN s = v
                    END SELECT
                END IF
            END IF
            IF back THEN
                sn(i) = n: ss(i) = s: sq(i) = q
            ELSE
                pn(i) = n: ps(i) = s: pq(i) = q
            END IF
        NEXT
    NEXT
    FOR i = 0 TO m - 1
        j = i + ahead
        n = pn(j): s = ps(j): q = pq(j)
        j = j - w + 1
        IF j > 0 THEN
            IF j MOD w <> 0 THEN
                IF n = 0 THEN
                    n = sn(j): s = ss(j): q = sq(j)
                ELSEIF sn(j) > 0 THEN
                    v = ss(j)
                    SELECT CASE how
                        CASE 1: s = s + v
                        CASE 2
                            d = v - s
                            q = q + sq(j) + d * d * n * sn(j) / (n + sn(j))
                            s = s + d * sn(j) / (n + sn(j))
                        CASE 3: IF v < s THEN s = v
                        CASE 4: IF v > s THEN s = v
                    END SELECT
                    n = n + sn(j)
                END IF
            END IF
        END IF
        IF n < least OR (n = 0 AND fn <> 1) THEN
            b(i) = DFx_NaN#
        ELSE
            SELECT CASE fn
                CASE 2: b(i) = s / n
                CASE 3, 12
                    b(i) = DFx_NaN#
                    IF n > 1 THEN
                        IF fn = 12 THEN b(i) = q / (n - 1) ELSE IF q >= 0 THEN b(i) = SQR(q / (n - 1))
                    END IF
                CASE ELSE: b(i) = s
            END SELECT
        END IF
    NEXT
END SUB

' The same for the value at part p of a window. Every value has a place among all sorted ones;
' a tree of counts over the places (a Fenwick tree) finds the k-th one in the window.
SUB DFx_RollPart (a() AS DOUBLE, b() AS DOUBLE, m AS LONG, size AS LONG, least AS LONG, p AS DOUBLE, centered AS LONG)
    DIM ahead AS LONG, i AS LONG, j AS LONG, n AS LONG, k AS LONG, v AS DOUBLE, top AS LONG, u AS LONG, d AS LONG
    DIM at AS DOUBLE, lo AS LONG, want AS LONG, turn AS LONG, x AS DOUBLE, y AS DOUBLE, count AS LONG, old AS _INTEGER64
    IF centered THEN
        IF (size - 1) \ 2 < m THEN ahead = (size - 1) \ 2 ELSE ahead = m
    END IF
    DIM s(0 TO m) AS DOUBLE, o(0 TO m) AS LONG, s2(0 TO m) AS DOUBLE, o2(0 TO m) AS LONG
    DIM place(0 TO m) AS LONG, tree(0 TO m + 1) AS LONG
    FOR i = 0 TO m - 1
        v = a(i)
        IF v = v THEN s(n) = v: o(n) = i: n = n + 1
    NEXT
    DFx_MergeSort s(), o(), s2(), o2(), n
    FOR i = 0 TO n - 1: place(o(i)) = i + 1: NEXT
    top = 1
    DO WHILE top * 2 <= n: top = top * 2: LOOP
    FOR i = 0 TO m + ahead - 1
        ' one value comes in, one goes out
        FOR turn = 1 TO 2
            IF turn = 1 THEN old = i: d = 1 ELSE old = CDBL(i) - size: d = -1
            IF old >= 0 AND old < m THEN
                j = place(old)
                IF j THEN
                    count = count + d
                    DO WHILE j <= n
                        tree(j) = tree(j) + d
                        j = j + (j AND -j)
                    LOOP
                END IF
            END IF
        NEXT
        IF i >= ahead THEN
            IF count < least OR count = 0 THEN
                b(i - ahead) = DFx_NaN#
            ELSE
                at = (count - 1) * p
                lo = INT(at)
                FOR turn = 1 TO 2
                    want = lo + turn
                    IF want > count THEN want = count
                    j = 0
                    u = top
                    DO WHILE u
                        k = j + u
                        IF k <= n THEN IF tree(k) < want THEN j = k: want = want - tree(k)
                        u = u \ 2
                    LOOP
                    IF turn = 1 THEN x = s(j) ELSE y = s(j)
                    IF at = lo THEN y = x: EXIT FOR
                NEXT
                b(i - ahead) = x + (y - x) * (at - lo)
            END IF
        END IF
    NEXT
END SUB

' The exponentially weighted mean; a missing value lets the older ones fade.
SUB DFx_Fade (a() AS DOUBLE, b() AS DOUBLE, m AS LONG, span AS DOUBLE)
    DIM i AS LONG, v AS DOUBLE, mean AS DOUBLE, weight AS DOUBLE, any AS LONG, keep AS DOUBLE
    keep = 1 - 2 / (span + 1)
    FOR i = 0 TO m - 1
        v = a(i)
        weight = weight * keep
        IF v = v THEN
            mean = (weight * mean + v) / (weight + 1)
            weight = weight + 1
            any = -1
        END IF
        IF any THEN b(i) = mean ELSE b(i) = DFx_NaN#
    NEXT
END SUB

SUB DFx_Running (a() AS DOUBLE, b() AS DOUBLE, m AS LONG, fn AS LONG)
    DIM i AS LONG, v AS DOUBLE, t AS DOUBLE, n AS LONG
    IF fn = 13 THEN t = 1
    FOR i = 0 TO m - 1
        v = a(i)
        IF v = v THEN
            n = n + 1
            SELECT CASE fn
                CASE 1: t = t + v
                CASE 5: t = n
                CASE 7: IF n = 1 OR v < t THEN t = v
                CASE 8: IF n = 1 OR v > t THEN t = v
                CASE 13: t = t * v
            END SELECT
            v = t
        END IF
        b(i) = v
    NEXT
END SUB

' Missing values on the straight line between their neighbours, at most limit in a row.
SUB DFx_Straight (a() AS DOUBLE, b() AS DOUBLE, m AS LONG, limit AS LONG)
    DIM i AS LONG, k AS LONG, last AS LONG, v AS DOUBLE, n AS LONG
    last = -1
    FOR i = 0 TO m
        n = i
        IF i < m THEN
            v = a(i)
            b(i) = v
            ' (still missing: nothing to do yet)
            IF v <> v THEN n = -1
        END IF
        IF n >= 0 THEN
            IF last >= 0 THEN
                FOR k = last + 1 TO i - 1
                    IF limit > 0 AND k - last > limit THEN EXIT FOR
                    IF i = m THEN b(k) = a(last) ELSE b(k) = a(last) + (a(i) - a(last)) * (k - last) / (i - last)
                NEXT
            END IF
            last = i
        END IF
    NEXT
END SUB

' x with d decimals, halves to the even neighbour.
FUNCTION DFx_Even# (x AS DOUBLE, d AS LONG)
    DIM p AS DOUBLE, t AS DOUBLE, f AS DOUBLE
    p = 10# ^ d
    t = INT(x * p)
    f = x * p - t
    IF f > .5# THEN
        t = t + 1
    ELSEIF f = .5# THEN
        IF t / 2 <> INT(t / 2) THEN t = t + 1
    END IF
    DFx_Even# = t / p
END FUNCTION

' An edge of a bin as short as pandas shows it: d digits after the point, or after the
' first digit that is not 0.
FUNCTION DFx_EdgeOf# (x AS DOUBLE, d AS LONG)
    DIM k AS LONG
    k = d
    IF x = 0 OR ABS(x) >= 1D15 THEN DFx_EdgeOf# = x: EXIT FUNCTION
    IF ABS(x) < 1 THEN k = d - 1 - INT(LOG(ABS(x)) / LOG(10#) + 1D-12)
    IF k > 300 THEN DFx_EdgeOf# = x ELSE DFx_EdgeOf# = DFx_Even#(x, k)
END FUNCTION

' DF_Cut& (parts = 0) and DF_QCut&.
FUNCTION DFx_Bins& (df AS LONG, newCol AS STRING, colName AS STRING, bins AS STRING, labels AS STRING, rightEdge AS LONG, parts AS LONG)
    DIM i AS LONG, c AS LONG, n AS LONG, nb AS LONG, nl AS LONG, r AS LONG, rows AS LONG, k AS LONG, a AS LONG, b AS LONG
    DIM v AS DOUBLE, lo AS DOUBLE, hi AS DOUBLE, d AS LONG, codes AS LONG, m AS _MEM, id AS LONG, res AS LONG, same AS LONG
    REDIM item(0 TO 0) AS STRING
    REDIM nick(0 TO 0) AS STRING
    REDIM s(0 TO 0) AS DOUBLE
    REDIM e(0 TO 0) AS DOUBLE
    i = DFx_Of&(df, colName)
    IF i < 0 THEN EXIT FUNCTION
    c = DFx_Col&(df, i)
    IF DFx_CKind(c) = 2 THEN DFx_Say "column '" + DFx_ColTitle$(df, i) + "' is text; this needs numbers": EXIT FUNCTION
    rows = DFx_FRows(df)
    DFx_Present c, s(), n
    IF parts THEN
        nb = parts
        IF n = 0 THEN DFx_Say "column '" + DFx_ColTitle$(df, i) + "' has no values to cut": EXIT FUNCTION
        REDIM e(0 TO nb) AS DOUBLE
        FOR k = 0 TO nb: e(k) = DFx_Percentile#(s(), 0, n, k / nb): NEXT
        FOR k = 1 TO nb
            IF e(k) <= e(k - 1) THEN DFx_Say "too many equal values for " + DFx_I$(nb) + " parts: two would begin at " + DFx_Csv$(e(k)): EXIT FUNCTION
        NEXT
    ELSE
        DFx_Split DFx_Clean$(bins), item(), nb
        IF nb = 0 THEN DFx_Say "cut needs a number of bins or their edges": EXIT FUNCTION
        REDIM e(0 TO nb) AS DOUBLE
        FOR k = 0 TO nb - 1
            IF DFx_Number&(item(k), v) = 0 THEN DFx_Say "'" + item(k) + "' is not a number": EXIT FUNCTION
            e(k) = v
            IF k THEN IF e(k) <= e(k - 1) THEN DFx_Say "the edges of the bins must go up": EXIT FUNCTION
        NEXT
        IF nb = 1 THEN
            IF v < 1 OR v > 100000 OR v <> INT(v) THEN DFx_Say "the number of bins is 1 to 100000, not " + item(0): EXIT FUNCTION
            nb = v
            FOR k = 0 TO n - 1
                IF ABS(s(k)) <= 1D300 THEN
                    IF same = 0 OR s(k) < lo THEN lo = s(k)
                    IF same = 0 OR s(k) > hi THEN hi = s(k)
                    same = -1
                END IF
            NEXT
            IF same = 0 THEN DFx_Say "column '" + DFx_ColTitle$(df, i) + "' has no values to cut": EXIT FUNCTION
            REDIM e(0 TO nb) AS DOUBLE
            IF lo = hi THEN
                IF lo = 0 THEN v = .001# ELSE v = .001# * ABS(lo)
                lo = lo - v
                hi = hi + v
                same = 0
            END IF
            FOR k = 0 TO nb: e(k) = lo + (hi - lo) / nb * k: NEXT
            e(nb) = hi
            ' the outer edge a little further out, so that the last value is inside
            IF same THEN IF rightEdge THEN e(0) = lo - (hi - lo) * .001# ELSE e(nb) = hi + (hi - lo) * .001#
        ELSE
            nb = nb - 1
        END IF
    END IF
    codes = (LCASE$(DFx_Trim$(labels)) = "codes")
    REDIM nick(0 TO nb) AS STRING
    IF codes = 0 THEN
        DFx_Split DFx_Clean$(labels), item(), nl
        IF nl <> 0 AND nl <> nb THEN DFx_Say DFx_I$(nl) + " labels for " + DFx_I$(nb) + " bins": EXIT FUNCTION
        IF nl THEN
            FOR k = 0 TO nb - 1: nick(k) = item(k): NEXT
        ELSE
            ' as few digits as keep the edges apart
            DIM z(0 TO nb) AS DOUBLE
            FOR d = 3 TO 18
                same = 0
                FOR k = 0 TO nb
                    z(k) = DFx_EdgeOf#(e(k), d)
                    IF k THEN IF z(k) <= z(k - 1) THEN same = -1
                NEXT
                IF same = 0 THEN EXIT FOR
            NEXT
            IF parts THEN z(0) = DFx_EdgeOf#(z(0) - 10# ^ -d, d + 1)
            FOR k = 0 TO nb - 1
                nick(k) = DFx_Value$(z(k)) + ", " + DFx_Value$(z(k + 1))
                IF rightEdge THEN nick(k) = "(" + nick(k) + "]" ELSE nick(k) = "[" + nick(k) + ")"
            NEXT
        END IF
    END IF
    DIM ids(0 TO nb) AS LONG
    IF codes THEN
        res = DFx_NewCol&(1, rows)
    ELSE
        res = DFx_NewCol&(2, rows)
        FOR k = 0 TO nb - 1: ids(k) = DFx_Id&(nick(k)): NEXT
    END IF
    m = DFx_CData(res)
    FOR r = 0 TO rows - 1
        v = DFx_NumAt#(c, r)
        k = -1
        IF v = v THEN
            ' the first edge that is not below v (right) or above it (left)
            a = 0
            b = nb + 1
            DO WHILE a < b
                d = (a + b) \ 2
                IF e(d) < v OR (rightEdge = 0 AND e(d) = v) THEN a = d + 1 ELSE b = d
            LOOP
            k = a - 1
            IF parts <> 0 AND v = e(0) THEN k = 0
            IF k >= nb THEN k = -1
        END IF
        IF codes THEN
            IF k < 0 THEN v = DFx_NaN# ELSE v = k
            _MEMPUT m, m.OFFSET + r * 8, v
        ELSE
            id = 0
            IF k >= 0 THEN id = ids(k): DFx_SRefs(id) = DFx_SRefs(id) + 1
            _MEMPUT m, m.OFFSET + r * 4, id
        END IF
    NEXT
    IF codes = 0 THEN
        FOR k = 0 TO nb - 1: DFx_Unuse ids(k): NEXT
    END IF
    DFx_Bins& = DFx_Placed&(df, newCol, res)
END FUNCTION

' DF_Pivot& (share 0) and DF_CrossTab& (1 counts, 2 parts of all, 3 of the row, 4 of the column).
FUNCTION DFx_PivotTable& (df AS LONG, rowCols AS STRING, colCols AS STRING, colName() AS STRING, fn() AS LONG, title() AS STRING, n AS LONG, totals AS LONG, share AS LONG)
    DIM f AS LONG, rows AS LONG, nri AS LONG, nci AS LONG, nr AS LONG, nc AS LONG, r AS LONG, k AS LONG, i AS LONG, j AS LONG
    DIM h AS LONG, c AS LONG, t AS LONG, d AS LONG, m AS _MEM, id AS LONG, nm AS STRING, v AS DOUBLE, base AS DOUBLE, more AS LONG, cells AS LONG
    REDIM rowItem(0 TO 0) AS STRING
    REDIM colItem(0 TO 0) AS STRING
    REDIM ri(0 TO 0) AS LONG
    REDIM ci(0 TO 0) AS LONG
    REDIM rg(0 TO 0) AS LONG
    REDIM cg(0 TO 0) AS LONG
    REDIM rx(0 TO 0) AS LONG
    REDIM cx(0 TO 0) AS LONG
    REDIM src(0 TO 0) AS LONG
    DFx_Split DFx_Clean$(rowCols), rowItem(), nri
    DFx_Split DFx_Clean$(colCols), colItem(), nci
    IF nri = 0 OR nci = 0 THEN DFx_Say "this needs a column for the rows and one for the columns": EXIT FUNCTION
    IF DFx_Listed&(df, rowItem(), nri, 0, ri()) = 0 THEN EXIT FUNCTION
    IF DFx_Listed&(df, colItem(), nci, 0, ci()) = 0 THEN EXIT FUNCTION
    IF share THEN colName(0) = DFx_ColTitle$(df, ri(0))
    IF DFx_Sources&(df, colName(), fn(), n, src()) = 0 THEN EXIT FUNCTION
    ' only the rows with all keys
    rows = DFx_FRows(df)
    DIM ix(0 TO rows) AS LONG
    DFx_RowKinds df, ri(), 0, ri(), nri, 0, ix(), k
    DIM g(0 TO rows) AS LONG
    DFx_RowKinds df, ci(), 0, ci(), nci, 0, g(), k
    k = 0
    FOR r = 0 TO rows - 1
        IF ix(r) >= 0 AND g(r) >= 0 THEN ix(k) = r: k = k + 1
    NEXT
    rows = k
    f = DFx_Rows&(df, ix(), rows)
    DFx_SortedGroups f, ri(), nri, rg(), nr, rx()
    DFx_SortedGroups f, ci(), nci, cg(), nc, cx()
    IF nc > 10000 OR CDBL(nr + 1) * (nc + 1) * n > 50000000 THEN
        DFx_Say "the table would have " + DFx_I$(nr) + " rows and " + DFx_I$(nc) + " columns"
        DFx_DropFrame f
        EXIT FUNCTION
    END IF
    IF DFx_Sources&(f, colName(), fn(), n, src()) = 0 THEN DFx_DropFrame f: EXIT FUNCTION
    IF totals THEN more = 1
    h = DFx_NewFrame&(nr + more)
    FOR i = 0 TO nri - 1
        c = DFx_Col&(f, ri(i))
        IF more THEN
            t = DFx_NewCol&(2, nr + 1)
            m = DFx_CData(t)
            FOR r = 0 TO nr
                id = 0
                IF r < nr THEN
                    id = DFx_Id&(DFx_CellText$(c, rx(r)))
                ELSEIF i = 0 THEN
                    id = DFx_Id&("All")
                END IF
                _MEMPUT m, m.OFFSET + r * 4, id
            NEXT
        ELSE
            t = DFx_Take&(c, rx(), nr)
        END IF
        DFx_AddCol h, rowItem(i), t
    NEXT
    cells = nr * nc
    DIM used(0 TO cells) AS LONG, all(0 TO rows) AS LONG, take(0 TO nr + 1) AS LONG, one(0 TO nr + 1) AS DOUBLE
    REDIM g(0 TO rows) AS LONG
    FOR r = 0 TO rows - 1
        g(r) = rg(r) * nc + cg(r)
        used(g(r)) = -1
    NEXT
    FOR i = 0 TO n - 1
        ' the cells row by row, then the totals of the rows, of the columns and of all
        t = DFx_Aggregate&(src(i), fn(i), g(), cells)
        IF more <> 0 OR share > 1 THEN
            c = DFx_Aggregate&(src(i), fn(i), rg(), nr)
            d = DFx_Below&(t, c): DFx_DropCol t: DFx_DropCol c: t = d
            c = DFx_Aggregate&(src(i), fn(i), cg(), nc)
            d = DFx_Below&(t, c): DFx_DropCol t: DFx_DropCol c: t = d
            c = DFx_Aggregate&(src(i), fn(i), all(), 1)
            d = DFx_Below&(t, c): DFx_DropCol t: DFx_DropCol c: t = d
        END IF
        FOR j = 0 TO nc - 1 + more
            FOR r = 0 TO nr - 1 + more
                IF r < nr AND j < nc THEN
                    take(r) = r * nc + j
                    IF share = 0 AND used(take(r)) = 0 THEN take(r) = -1
                ELSEIF r < nr THEN
                    take(r) = cells + r
                ELSEIF j < nc THEN
                    take(r) = cells + nr + j
                ELSE
                    take(r) = cells + nr + nc
                END IF
                IF share > 1 THEN
                    v = DFx_NumAt#(t, take(r))
                    k = cells + nr + nc
                    IF share = 3 AND r < nr THEN k = cells + r
                    IF share = 4 AND j < nc THEN k = cells + nr + j
                    base = DFx_NumAt#(t, k)
                    one(r) = v / base
                END IF
            NEXT
            IF j = nc THEN
                nm = "All"
            ELSE
                nm = ""
                FOR k = 0 TO nci - 1
                    IF k THEN nm = nm + "_"
                    nm = nm + DFx_CellText$(DFx_Col&(f, ci(k)), cx(j))
                NEXT
            END IF
            IF n > 1 THEN nm = title(i) + "_" + nm
            IF share > 1 THEN DFx_AddCol h, nm, DFx_NumCol&(one(), nr + more) ELSE DFx_AddCol h, nm, DFx_Take&(t, take(), nr + more)
        NEXT
        DFx_DropCol t
    NEXT
    DFx_DropFrame f
    DFx_PivotTable& = DFx_Checked&(h)
END FUNCTION

' DF_Melt& and, with stacked <> 0, DF_Stack&.
FUNCTION DFx_Long& (df AS LONG, idCols AS STRING, valueCols AS STRING, nameCol AS STRING, valueCol AS STRING, stacked AS LONG)
    DIM ni AS LONG, nv AS LONG, i AS LONG, r AS LONG, k AS LONG, n AS LONG, rows AS LONG, kind AS LONG, h AS LONG, c AS LONG
    DIM m AS _MEM, m2 AS _MEM, id AS LONG, x AS DOUBLE, a AS LONG
    REDIM item(0 TO 0) AS STRING
    REDIM ids(0 TO 0) AS LONG
    REDIM src(0 TO 0) AS LONG
    IF DFx_Ok&(df) = 0 THEN EXIT FUNCTION
    DFx_Split DFx_Clean$(idCols), item(), ni
    IF DFx_Listed&(df, item(), ni, 0, ids()) = 0 THEN EXIT FUNCTION
    DFx_Split DFx_Clean$(valueCols), item(), nv
    IF nv THEN
        IF DFx_Listed&(df, item(), nv, 0, src()) = 0 THEN EXIT FUNCTION
    ELSE
        REDIM src(0 TO DFx_FCols(df)) AS LONG
        FOR i = 0 TO DFx_FCols(df) - 1
            IF DFx_Within&(i, ids(), ni) = 0 THEN src(nv) = i: nv = nv + 1
        NEXT
    END IF
    IF nv = 0 THEN DFx_Say "there are no columns to put below each other": EXIT FUNCTION
    rows = DFx_FRows(df)
    IF CDBL(rows) * nv > 200000000 THEN DFx_Say "the long frame has too many rows": EXIT FUNCTION
    kind = 1
    FOR i = 0 TO nv - 1
        IF DFx_CKind(DFx_Col&(df, src(i))) = 2 THEN kind = 2
    NEXT
    DIM ix(0 TO rows * nv) AS LONG, which(0 TO rows * nv) AS LONG, nameId(0 TO nv) AS LONG
    FOR k = 0 TO rows * nv - 1
        IF stacked THEN r = k \ nv: i = k MOD nv ELSE r = k MOD rows: i = k \ rows
        a = 0
        IF stacked THEN a = DFx_Missing&(DFx_Col&(df, src(i)), r)
        IF a = 0 THEN ix(n) = r: which(n) = i: n = n + 1
    NEXT
    h = DFx_NewFrame&(n)
    FOR i = 0 TO ni - 1
        DFx_AddCol h, DFx_ColTitle$(df, ids(i)), DFx_Take&(DFx_Col&(df, ids(i)), ix(), n)
    NEXT
    c = DFx_NewCol&(2, n)
    m = DFx_CData(c)
    FOR i = 0 TO nv - 1: nameId(i) = DFx_Item&(DFx_FNames(df), src(i)): NEXT
    FOR k = 0 TO n - 1
        id = nameId(which(k))
        DFx_SRefs(id) = DFx_SRefs(id) + 1
        _MEMPUT m, m.OFFSET + k * 4, id
    NEXT
    DFx_AddCol h, DFx_Trim$(DFx_Clean$(nameCol)), c
    c = DFx_NewCol&(kind, n)
    m2 = DFx_CData(c)
    FOR k = 0 TO n - 1
        a = DFx_Col&(df, src(which(k)))
        IF kind = 1 THEN
            x = DFx_NumAt#(a, ix(k))
            _MEMPUT m2, m2.OFFSET + k * 8, x
        ELSE
            IF DFx_CKind(a) = 2 THEN
                id = DFx_IdAt&(a, ix(k))
                IF id THEN DFx_SRefs(id) = DFx_SRefs(id) + 1
            ELSE
                id = 0
                IF DFx_Missing&(a, ix(k)) = 0 THEN id = DFx_Id&(DFx_CellText$(a, ix(k)))
            END IF
            _MEMPUT m2, m2.OFFSET + k * 4, id
        END IF
    NEXT
    DFx_AddCol h, DFx_Trim$(DFx_Clean$(valueCol)), c
    DFx_Long& = DFx_Checked&(h)
END FUNCTION

' Column i with its values looked up in pairs$ ("a = 1, b = 2"). way 0: a value that is not
' there becomes other$; 1: it stays; 2: the same, and pairs that do not fit the column are
' left out. 0 with an error.
FUNCTION DFx_Looked& (df AS LONG, i AS LONG, pairs AS STRING, other AS STRING, way AS LONG)
    DIM n AS LONG, k AS LONG, p AS LONG, c AS LONG, r AS LONG, rows AS LONG, res AS LONG, kind AS LONG, v AS DOUBLE, id AS LONG
    DIM m AS _MEM, elseX AS DOUBLE, elseId AS LONG, x AS DOUBLE, fits AS LONG, gone AS LONG
    REDIM item(0 TO 0) AS STRING
    DFx_Split DFx_Clean$(pairs), item(), n
    IF n = 0 THEN DFx_Say "the list of pairs is empty (it looks like HR = Human Resources, Eng = Engineering)": EXIT FUNCTION
    DIM a(0 TO n) AS STRING, b(0 TO n) AS STRING, ax(0 TO n) AS DOUBLE, bx(0 TO n) AS DOUBLE, ok(0 TO n) AS LONG, bId(0 TO n) AS LONG
    c = DFx_Col&(df, i)
    rows = DFx_FRows(df)
    kind = 1
    FOR k = 0 TO n - 1
        p = INSTR(item(k), "=")
        IF p = 0 THEN DFx_Say "'" + item(k) + "' should look like old = new": EXIT FUNCTION
        a(k) = DFx_Trim$(LEFT$(item(k), p - 1))
        b(k) = DFx_Trim$(MID$(item(k), p + 1))
        IF a(k) = "" THEN DFx_Say "'" + item(k) + "' has nothing before the = (fillna gives missing values one)": EXIT FUNCTION
        ok(k) = -1
        IF DFx_CKind(c) = 1 THEN
            IF DFx_Number&(a(k), ax(k)) = 0 THEN
                IF way < 2 THEN DFx_Say "column '" + DFx_ColTitle$(df, i) + "' holds numbers; '" + a(k) + "' is none": EXIT FUNCTION
                ok(k) = 0
            END IF
        END IF
        bx(k) = DFx_NaN#
        fits = -1
        IF b(k) <> "" THEN fits = DFx_Number&(b(k), bx(k))
        IF fits = 0 THEN
            IF way = 0 THEN
                kind = 2
            ELSEIF DFx_CKind(c) = 1 THEN
                IF way = 1 THEN DFx_Say "column '" + DFx_ColTitle$(df, i) + "' holds numbers; '" + b(k) + "' is none": EXIT FUNCTION
                ok(k) = 0
            END IF
        END IF
    NEXT
    IF way THEN kind = DFx_CKind(c)
    elseX = DFx_NaN#
    IF way = 0 AND other <> "" THEN IF DFx_Number&(other, elseX) = 0 THEN kind = 2
    res = DFx_NewCol&(kind, rows)
    m = DFx_CData(res)
    IF kind = 2 THEN
        FOR k = 0 TO n - 1
            IF b(k) <> "" THEN bId(k) = DFx_Id&(b(k))
        NEXT
        IF other <> "" THEN elseId = DFx_Id&(DFx_Clean$(other))
    END IF
    ' for texts: which pair each one has
    DIM at(0 TO DFx_STop) AS LONG
    IF DFx_CKind(c) = 2 THEN
        FOR k = n - 1 TO 0 STEP -1
            id = DFx_Id&(a(k))
            IF id <= UBOUND(at) THEN at(id) = k + 1
            DFx_Unuse id
        NEXT
    END IF
    ' a column without any of them stays as it is
    fits = (way = 0)
    IF way <> 0 AND kind = 1 THEN
        FOR k = 0 TO n - 1
            IF ok(k) THEN fits = -1
        NEXT
    ELSEIF way THEN
        FOR r = 0 TO rows - 1
            IF at(DFx_IdAt&(c, r)) THEN fits = -1: EXIT FOR
        NEXT
    END IF
    IF fits = 0 THEN DFx_DropCol res: res = DFx_Share&(c): rows = 0
    FOR r = 0 TO rows - 1
        p = -1
        id = 0
        gone = DFx_Missing&(c, r)
        IF DFx_CKind(c) = 2 THEN
            id = DFx_IdAt&(c, r)
            IF id THEN p = at(id) - 1
        ELSE
            v = DFx_NumAt#(c, r)
            IF v = v THEN
                FOR k = 0 TO n - 1
                    IF ok(k) THEN IF ax(k) = v THEN p = k: EXIT FOR
                NEXT
            END IF
        END IF
        IF kind = 1 THEN
            IF p >= 0 THEN
                x = bx(p)
            ELSEIF way THEN
                x = v
            ELSEIF gone THEN
                x = DFx_NaN#
            ELSE
                x = elseX
            END IF
            _MEMPUT m, m.OFFSET + r * 8, x
        ELSE
            IF p >= 0 THEN
                id = bId(p)
            ELSEIF way = 0 AND gone = 0 THEN
                id = elseId
            END IF
            IF id THEN DFx_SRefs(id) = DFx_SRefs(id) + 1
            _MEMPUT m, m.OFFSET + r * 4, id
        END IF
    NEXT
    FOR k = 0 TO n - 1: DFx_Unuse bId(k): NEXT
    DFx_Unuse elseId
    DFx_Looked& = res
END FUNCTION

' ---------------------------------------------------------------- dates inside

' The number of a date in a sheet (way 2) or the seconds since 1970 (way 3) as a date. Excel
' counts 1900-01-01 as 1 and has a day 60, 1900-02-29, that never was.
FUNCTION DFx_SerialDate& (x AS DOUBLE, way AS LONG, dayNum AS LONG, sec AS DOUBLE)
    DIM d AS DOUBLE, ms AS DOUBLE
    DFx_DateClock = 0
    IF ABS(x) > 1D14 THEN EXIT FUNCTION
    IF way = 2 THEN
        d = INT(x)
        ms = INT((x - d) * 86400000 + .5#)
        IF ms >= 86400000 THEN d = d + 1: ms = 0
        IF d < 1 OR d = 60 THEN EXIT FUNCTION
        IF d > 60 THEN d = d - 25569 ELSE d = d - 25568
    ELSE
        d = INT(x / 86400)
        ms = INT((x - d * 86400) * 1000 + .5#)
        IF ms >= 86400000 THEN d = d + 1: ms = 0
    END IF
    IF DFx_InYears&(d) = 0 THEN EXIT FUNCTION
    dayNum = d
    sec = ms / 1000
    DFx_SerialDate& = -1
END FUNCTION

' The month (kind 1) or weekday (kind 3) named at byte p of s, whole or short, English or
' Thai; p moves behind it. 0 when there is none.
FUNCTION DFx_NamedDate& (s AS STRING, p AS LONG, kind AS LONG)
    DIM n AS LONG, short AS LONG, thai AS LONG, t AS STRING, last AS LONG
    last = 12
    IF kind = 3 THEN last = 7
    FOR short = 0 TO 1
        FOR thai = 0 TO 1
            FOR n = 1 TO last
                t = DFx_DateName$(kind + short, n, thai)
                IF p + LEN(t) - 1 <= LEN(s) THEN
                    IF LCASE$(MID$(s, p, LEN(t))) = LCASE$(t) THEN
                        p = p + LEN(t)
                        DFx_NamedDate& = n
                        EXIT FUNCTION
                    END IF
                END IF
            NEXT
        NEXT
    NEXT
END FUNCTION

' Reads a date by the pieces of the format; 0 when it does not fit.
FUNCTION DFx_ReadDate& (text AS STRING, dayNum AS LONG, sec AS DOUBLE)
    DIM s AS STRING, p AS LONG, i AS LONG, k AS LONG, v AS LONG, y AS LONG, m AS LONG, d AS LONG, h AS LONG, n AS LONG
    DIM t AS DOUBLE, half AS LONG, c AS LONG
    s = DFx_Trim$(text)
    DFx_DateClock = 0
    y = 0
    p = 1
    FOR i = 0 TO DFx_DateN - 1
        SELECT CASE DFx_DateCode(i)
            CASE 0
                FOR k = 1 TO LEN(DFx_DateLit(i))
                    c = ASC(DFx_DateLit(i), k)
                    IF c = 32 THEN
                        ' any spaces, or none
                        DO WHILE DFx_ByteAt&(s, p) = 32: p = p + 1: LOOP
                    ELSE
                        IF DFx_ByteAt&(s, p) <> c THEN EXIT FUNCTION
                        p = p + 1
                    END IF
                NEXT
            CASE 1, 3
                y = DFx_DateNum&(s, p, 4)
                IF DFx_DateDigits <> 4 THEN EXIT FUNCTION
                IF DFx_DateCode(i) = 3 THEN y = stChristianYear&(y)
            CASE 2, 4
                y = DFx_DateNum&(s, p, 2)
                IF DFx_DateDigits <> 2 THEN EXIT FUNCTION
                IF DFx_DateCode(i) = 4 THEN
                    y = y + 1957
                ELSEIF y < 69 THEN
                    y = y + 2000
                ELSE
                    y = y + 1900
                END IF
            CASE 5: m = DFx_DateNum&(s, p, 2)
            CASE 6, 7: m = DFx_NamedDate&(s, p, 1)
            CASE 8: d = DFx_DateNum&(s, p, 2)
            CASE 9, 10: IF DFx_NamedDate&(s, p, 3) = 0 THEN EXIT FUNCTION
            CASE 11: h = DFx_DateNum&(s, p, 2): DFx_DateClock = -1: IF h < 0 THEN EXIT FUNCTION
            CASE 12: n = DFx_DateNum&(s, p, 2): DFx_DateClock = -1: IF n < 0 OR n > 59 THEN EXIT FUNCTION
            CASE 13
                v = DFx_DateNum&(s, p, 2)
                IF v < 0 OR v > 59 THEN EXIT FUNCTION
                t = v + DFx_DateFraction#(s, p)
                DFx_DateClock = -1
            CASE 14
                SELECT CASE LCASE$(MID$(s, p, 2))
                    CASE "am": half = 1
                    CASE "pm": half = 2
                    CASE ELSE: EXIT FUNCTION
                END SELECT
                p = p + 2
        END SELECT
    NEXT
    IF p <= LEN(s) OR y < 1 OR y > 9999 OR m < 1 OR m > 12 OR d < 1 THEN EXIT FUNCTION
    IF d > DFx_MonthDays&(y, m) THEN EXIT FUNCTION
    IF half THEN
        IF h < 1 OR h > 12 THEN EXIT FUNCTION
        h = h MOD 12
        IF half = 2 THEN h = h + 12
    END IF
    IF h > 23 THEN EXIT FUNCTION
    dayNum = DFx_DayOf&(y, m, d)
    sec = h * 3600& + n * 60 + t
    DFx_ReadDate& = -1
END FUNCTION

FUNCTION DFx_InFormat$ (format AS STRING)
    IF format = "" THEN DFx_InFormat$ = " such as 2024-12-31 (give the format, or coerce)" ELSE DFx_InFormat$ = " like " + format
END FUNCTION

' 1 hour, 2 day, 3 week, 4 month, 5 quarter, 6 year; 0 with an error.
FUNCTION DFx_DateUnit& (every AS STRING)
    SELECT CASE LCASE$(DFx_Trim$(every))
        CASE "hour", "h": DFx_DateUnit& = 1
        CASE "day", "d": DFx_DateUnit& = 2
        CASE "week", "w": DFx_DateUnit& = 3
        CASE "month", "m": DFx_DateUnit& = 4
        CASE "quarter", "q": DFx_DateUnit& = 5
        CASE "year", "y": DFx_DateUnit& = 6
        CASE ELSE: DFx_Say "unknown period '" + every + "' (hour, day, week, month, quarter, year)"
    END SELECT
END FUNCTION

' The number of the period a date is in, and the start of the period with a number.
FUNCTION DFx_Period&& (dayNum AS LONG, sec AS DOUBLE, unit AS LONG)
    DIM y AS LONG, m AS LONG, d AS LONG
    IF unit > 3 THEN DFx_Civil dayNum, y, m, d
    SELECT CASE unit
        CASE 1: DFx_Period&& = dayNum * 24 + INT(sec / 3600)
        CASE 2: DFx_Period&& = dayNum
        CASE 3: DFx_Period&& = (dayNum + 719162) \ 7
        CASE 4: DFx_Period&& = y * 12 + m - 1
        CASE 5: DFx_Period&& = y * 4 + (m - 1) \ 3
        CASE 6: DFx_Period&& = y
    END SELECT
END FUNCTION

SUB DFx_PeriodStart (q AS _INTEGER64, unit AS LONG, dayNum AS LONG, sec AS DOUBLE)
    DIM k AS _INTEGER64
    sec = 0
    SELECT CASE unit
        CASE 1
            k = q + 24 * 719162
            dayNum = k \ 24 - 719162
            sec = (k MOD 24) * 3600
        CASE 2: dayNum = q
        CASE 3: dayNum = q * 7 - 719162
        CASE 4: dayNum = DFx_DayOf&(q \ 12, q MOD 12 + 1, 1)
        CASE 5: dayNum = DFx_DayOf&(q \ 4, (q MOD 4) * 3 + 1, 1)
        CASE 6: dayNum = DFx_DayOf&(q, 1, 1)
    END SELECT
END SUB

' The date n periods after another one.
SUB DFx_StepDate (dayNum AS LONG, sec AS DOUBLE, unit AS LONG, n AS LONG, newDay AS LONG, newSec AS DOUBLE)
    DIM t AS DOUBLE
    newSec = sec
    SELECT CASE unit
        CASE 1
            t = sec + n * 3600#
            newDay = dayNum + INT(t / 86400)
            newSec = t - INT(t / 86400) * 86400
        CASE 2: newDay = dayNum + n
        CASE 3: newDay = dayNum + n * 7
        CASE 4: newDay = DFx_AddMonths&(dayNum, n)
        CASE 5: newDay = DFx_AddMonths&(dayNum, n * 3)
        CASE 6: newDay = DFx_AddMonths&(dayNum, n * 12)
    END SELECT
END SUB
