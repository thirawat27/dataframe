'===============================================================================
' QBNex Standard Library - dataframe ('$IMPORT:'dataframe')
'===============================================================================
' Tables of named columns (numbers or text), like a pandas DataFrame: load a
' CSV file, clean it and explore it.
' A frame is a handle (a LONG). Every call returns a NEW frame and leaves its
' input alone (like pandas without inplace), except DF_Set and DF_SetText.
' Missing values: an empty field, NA, NaN, null, N/A and None in a file; a
' number column holds them as NaN, a text column as "".
' Numbers are DOUBLE: a column with a whole number a DOUBLE cannot hold exactly
' (an id such as 1234567890123456789) is a text column, so no digit is lost.
'
'   df = DF_ReadCSV&("people.csv")
'   DF_Print df                                    ' shape, columns, first rows
'   adults = DF_Filter&(df, "age >= 18 and city = 'Bangkok'")
'   byDept = DF_GroupBy&(adults, "dept", "salary:mean, id:count")
'
' Tensors for training: the module 'dfai' of the mlkit package (DF_ToTensor&,
' DF_FromTensor&, DF_Column&, DF_SetColumn&, DF_Where&). Here numbers leave and
' enter a frame as text (DF_Values$, DF_FromValues&, DF_ColumnValues$,
' DF_SetColumnValues&, DF_WhereValues&): the shape on the first line ("20, 3"),
' then one row per line, values split by commas, NaN for a missing value.
'
' Lists of columns are text: "age, salary" (a name with a comma goes between
' backticks). Expressions: comparisons = <> != < <= > >=, and, or, not,
' parentheses, isna(col), notna(col), col in ('a', 'b'), arithmetic + - * / % ^
' and abs sqrt log exp round floor ceil min max. Texts go between quotes.
' round takes halves away from zero (2.5 -> 3, -2.5 -> -3); min and max leave a
' missing value out (max(5, missing) is 5), other arithmetic with one is missing.
' Errors stop the program with the reason, like an exception in Python
' (DF_Strict 0 makes failed calls return 0 and set LastError instead).
'
' Charts: DF_Plot df, "bar", "city", "sales", "sales.png" in one call,
' or a chart handle: c = DF_Chart&("line", "Sales"), DF_ChartFrame c, df, x$, y$
' (or DF_ChartSeries / DF_ChartXY with arrays), DF_ChartLabels, DF_ChartColors,
' DF_ChartSize, then DF_ChartSave c, "sales.svg" (or .png) and DF_ChartFree c.
' Excel files (with the zip module): DF_SaveXLSX df, "out.xlsx",
' DF_AddSheet + DF_SaveSheets for several sheets, DF_ReadXLSX&("in.xlsx"[, sheet$]).
' All of it is BASIC. Not in the web build: the modules zip, hash and utf8 are native.
'===============================================================================

'$IMPORT:'core'
'$IMPORT:'zip'
'$IMPORT:'hash'
'$IMPORT:'utf8'

DIM SHARED DFx_Classes AS STRING
DIM SHARED DFx_Lenient AS LONG

' The frames. A column is a block of memory: a DOUBLE for each row of a number
' column (NaN is missing), a LONG for each row of a text column, the number of its
' text in DFx_S (0 is missing). Frames that hold the same column share it
' (DFx_CRefs counts them), and equal texts are kept once (DFx_SRefs).
DIM SHARED DFx_FTop AS LONG
DIM SHARED DFx_FCap AS LONG
DIM SHARED DFx_FHint AS LONG
DIM SHARED DFx_FLive() AS LONG
DIM SHARED DFx_FRows() AS LONG
DIM SHARED DFx_FCols() AS LONG
DIM SHARED DFx_FNames() AS STRING
DIM SHARED DFx_FColumns() AS STRING
DIM SHARED DFx_FLabel() AS LONG
DIM SHARED DFx_CTop AS LONG
DIM SHARED DFx_CCap AS LONG
DIM SHARED DFx_CFree AS LONG
DIM SHARED DFx_CData() AS _MEM
DIM SHARED DFx_CKind() AS LONG
DIM SHARED DFx_CRows() AS LONG
DIM SHARED DFx_CRefs() AS LONG
DIM SHARED DFx_STop AS LONG
DIM SHARED DFx_SCap AS LONG
DIM SHARED DFx_SFree AS LONG
DIM SHARED DFx_SCount AS LONG
DIM SHARED DFx_S() AS STRING
DIM SHARED DFx_SRefs() AS LONG
DIM SHARED DFx_SNext() AS LONG
DIM SHARED DFx_SHash() AS LONG
DIM SHARED DFx_Bucket() AS LONG
DIM SHARED DFx_BucketMask AS LONG
' the message of the call that is running, and of the last call
DIM SHARED DFx_Msg AS STRING
DIM SHARED DFx_Err AS STRING
' powers of ten a DOUBLE holds exactly, and each as the sum of two halves (DFx_Times)
DIM SHARED DFx_P10(0 TO 22) AS DOUBLE
DIM SHARED DFx_PH(0 TO 22) AS DOUBLE
DIM SHARED DFx_PL(0 TO 22) AS DOUBLE
' a long text byte by byte: one that is written (DFx_PutText) with its length, or one
' that is read (DFx_Bytes)
DIM SHARED DFx_B() AS _UNSIGNED _BYTE
DIM SHARED DFx_BCap AS LONG
DIM SHARED DFx_BN AS LONG
' What is called for every number takes and gives its values here. A call is a hundred times
' slower when the called procedure has a STRING or a REDIM, or hands one of its own
' variables to another procedure.
DIM SHARED DFx_NumX AS DOUBLE
DIM SHARED DFx_NumQ AS _INTEGER64
DIM SHARED DFx_NumK AS LONG
DIM SHARED DFx_NumHi AS DOUBLE
DIM SHARED DFx_NumLo AS DOUBLE
' the cell DFx_CellCol& found: the index of its column in the frame, and that column
DIM SHARED DFx_CellI AS LONG
DIM SHARED DFx_CellH AS LONG
' "000001002...", the numbers of three digits
DIM SHARED DFx_Thousand AS STRING
' the fields of a CSV text: first and last byte, and 0 plain, 1 quoted, 2 in DFx_Qx
DIM SHARED DFx_Qa() AS LONG
DIM SHARED DFx_Qb() AS LONG
DIM SHARED DFx_Qk() AS LONG
DIM SHARED DFx_Qx() AS STRING
DIM SHARED DFx_Qrow() AS LONG
' an expression: its tokens (1 number, 2 text, 3 name, 4 name in backticks, 5 sign,
' 6 end), then its steps for a stack of values
DIM SHARED DFx_TokN AS LONG
DIM SHARED DFx_TokAt AS LONG
DIM SHARED DFx_TokKind() AS LONG
DIM SHARED DFx_TokText() AS STRING
DIM SHARED DFx_TokNum() AS DOUBLE
DIM SHARED DFx_TokPos() AS LONG
DIM SHARED DFx_Source AS STRING
DIM SHARED DFx_Depth AS LONG
DIM SHARED DFx_StepN AS LONG
DIM SHARED DFx_StepOp() AS LONG
DIM SHARED DFx_StepNum() AS DOUBLE
DIM SHARED DFx_StackN AS LONG
DIM SHARED DFx_StackMax AS LONG

' CSV fields and sheet cells (DFx_SplitCSV&, DF_ReadXLSX&)
DIM SHARED DFx_Cell() AS STRING
DIM SHARED DFx_CellCols AS LONG
DIM SHARED DFx_CellR() AS LONG
DIM SHARED DFx_CellC() AS LONG
DIM SHARED DFx_CellK() AS LONG
' the workbook DF_AddSheet fills and DF_SaveSheets writes
DIM SHARED DFx_BookCount AS LONG
DIM SHARED DFx_BookName() AS STRING
DIM SHARED DFx_BookXml() AS STRING
DIM SHARED DFx_Strings AS Dict
DIM SHARED DFx_StringRefs AS LONG
' the workbook DF_ReadXLSX& reads
DIM SHARED DFx_Sheet() AS STRING
DIM SHARED DFx_SheetPath() AS STRING
DIM SHARED DFx_SstPath AS STRING
DIM SHARED DFx_Sst() AS STRING
' charts and their series
DIM SHARED DFx_ChCount AS LONG
DIM SHARED DFx_ChKind() AS STRING
DIM SHARED DFx_ChTitle() AS STRING
DIM SHARED DFx_ChXLab() AS STRING
DIM SHARED DFx_ChYLab() AS STRING
DIM SHARED DFx_ChCats() AS STRING
DIM SHARED DFx_ChColors() AS STRING
DIM SHARED DFx_ChW() AS LONG
DIM SHARED DFx_ChH() AS LONG
DIM SHARED DFx_ChLegend() AS LONG
DIM SHARED DFx_ChBins() AS LONG
DIM SHARED DFx_ChLive() AS LONG
DIM SHARED DFx_SeCount AS LONG
DIM SHARED DFx_SeChart() AS LONG
DIM SHARED DFx_SeName() AS STRING
DIM SHARED DFx_SeX() AS STRING
DIM SHARED DFx_SeY() AS STRING
' drawing: 1 SVG text in DFx_Out, 2 the image DFx_Img
DIM SHARED DFx_Mode AS LONG
DIM SHARED DFx_Out AS STRING
DIM SHARED DFx_OutN AS LONG
DIM SHARED DFx_Img AS LONG
DIM SHARED DFx_OldDest AS LONG
DIM SHARED DFx_OldSource AS LONG
DIM SHARED DFx_PolyColor AS STRING
DIM SHARED DFx_PolyWidth AS DOUBLE
DIM SHARED DFx_PolyN AS LONG
DIM SHARED DFx_PolyX AS DOUBLE
DIM SHARED DFx_PolyY AS DOUBLE
' deflate (PNG)
DIM SHARED DFx_Z AS STRING
DIM SHARED DFx_ZUsed AS LONG
DIM SHARED DFx_BitBuf AS LONG
DIM SHARED DFx_BitCount AS LONG
DIM SHARED DFx_Pow2(0 TO 31) AS LONG
DIM SHARED DFx_HCode(0 TO 287) AS LONG
DIM SHARED DFx_HLen(0 TO 287) AS LONG
DIM SHARED DFx_LSym(0 TO 258) AS LONG
DIM SHARED DFx_LExtra(0 TO 258) AS LONG
DIM SHARED DFx_LValue(0 TO 258) AS LONG

' ---------------------------------------------------------------- settings

' 0: failed calls return 0 and set LastError. Not 0 (the default): they stop the program.
SUB DF_Strict (flag AS LONG)
    IF flag THEN DFx_Lenient = 0 ELSE DFx_Lenient = 1
END SUB

' ---------------------------------------------------------------- files and text

' Reads a CSV file: the first row holds the column names (header = 0 if it does
' not), columns of numbers become number columns, the rest text. The delimiter
' is a comma unless given: ";" or "tab". Quoted fields may hold commas, quotes
' ("" is one quote) and line breaks. The file must be UTF-8 (else an error).
FUNCTION DF_ReadCSV& (fileName AS STRING, OPTIONAL delimiter AS STRING = "", OPTIONAL header AS LONG = -1)
    DIM d AS STRING, s AS STRING, n AS LONG, e AS LONG, h AS LONG
    d = DFx_Delimiter$(DFx_Clean$(delimiter))
    IF d <> "" THEN
        IF _FILEEXISTS(fileName) = 0 THEN
            DFx_Say "cannot read " + fileName + ": there is no such file"
        ELSE
            n = FREEFILE
            TRY
                OPEN fileName FOR BINARY ACCESS READ AS #n
                s = SPACE$(LOF(n))
                GET #n, , s
                CLOSE #n
            CATCH e
                CLOSE #n
            END TRY
            IF e THEN
                DFx_Say "cannot read " + fileName + " (is it open in another program?)"
            ELSEIF DFx_IsText&(s, fileName + ": ") THEN
                h = DFx_ReadText&(s, d, header, 0)
            END IF
        END IF
    END IF
    DF_ReadCSV& = DFx_H&(h)
END FUNCTION

' A frame from CSV text already in a string.
FUNCTION DF_ParseCSV& (csvText AS STRING, OPTIONAL delimiter AS STRING = "", OPTIONAL header AS LONG = -1)
    DIM d AS STRING, h AS LONG
    IF DFx_IsText&(csvText, "") THEN
        d = DFx_Delimiter$(DFx_Clean$(delimiter))
        IF d <> "" THEN h = DFx_ReadText&(csvText, d, header, 0)
    END IF
    DF_ParseCSV& = DFx_H&(h)
END FUNCTION

' Writes the frame as a CSV file (missing values are empty fields).
SUB DF_SaveCSV (df AS LONG, fileName AS STRING, OPTIONAL delimiter AS STRING = "")
    DIM d AS STRING, ok AS LONG
    d = DFx_Delimiter$(DFx_Clean$(delimiter))
    IF d <> "" THEN ok = DFx_Ok&(df)
    DFx_Sync
    IF ok THEN DFx_WriteFile fileName, DFx_WriteText$(df, d)
END SUB

' The frame as CSV text.
FUNCTION DF_ToCSV$ (df AS LONG, OPTIONAL delimiter AS STRING = "")
    DIM d AS STRING, s AS STRING
    d = DFx_Delimiter$(DFx_Clean$(delimiter))
    IF d <> "" THEN
        IF DFx_Ok&(df) THEN s = DFx_WriteText$(df, d)
    END IF
    DF_ToCSV$ = DFx_Text$(s)
END FUNCTION

' The aligned table as text, like print(df): at most maxRows rows (the first
' and last ones with "..." between; 0 shows all) and the size below.
FUNCTION DF_Str$ (df AS LONG, OPTIONAL maxRows AS LONG = 10)
    DIM s AS STRING
    IF DFx_Ok&(df) THEN s = DFx_Table$(df, maxRows)
    DF_Str$ = DFx_Text$(s)
END FUNCTION

SUB DF_Print (df AS LONG, OPTIONAL maxRows AS LONG = 10)
    PRINT DF_Str$(df, maxRows)
END SUB

' Frees a frame (frames are small to keep, but a loop should free what it makes).
SUB DF_Free (df AS LONG)
    DFx_DropFrame df
END SUB

' A copy.
FUNCTION DF_Copy& (df AS LONG)
    DIM h AS LONG
    IF DFx_Ok&(df) THEN h = DFx_Clone&(df)
    DF_Copy& = DFx_H&(h)
END FUNCTION

' ---------------------------------------------------------------- shape and names

FUNCTION DF_Rows& (df AS LONG)
    DIM n AS LONG
    n = -1
    IF DFx_Ok&(df) THEN n = DFx_FRows(df)
    DF_Rows& = DFx_H&(n)
END FUNCTION

FUNCTION DF_Cols& (df AS LONG)
    DIM n AS LONG
    n = -1
    IF DFx_Ok&(df) THEN n = DFx_FCols(df)
    DF_Cols& = DFx_H&(n)
END FUNCTION

' "(rows, columns)".
FUNCTION DF_Shape$ (df AS LONG)
    DF_Shape$ = "(" + LTRIM$(STR$(DF_Rows&(df))) + ", " + LTRIM$(STR$(DF_Cols&(df))) + ")"
END FUNCTION

' The column names: "id, name, age".
FUNCTION DF_Names$ (df AS LONG)
    DIM i AS LONG, s AS STRING, t AS STRING
    IF DFx_Ok&(df) THEN
        FOR i = 0 TO DFx_FCols(df) - 1
            t = DFx_ColTitle$(df, i)
            IF INSTR(t, ",") > 0 OR LEFT$(t, 1) = " " OR RIGHT$(t, 1) = " " THEN t = "`" + t + "`"
            IF i THEN s = s + ", "
            s = s + t
        NEXT
    END IF
    DF_Names$ = DFx_Text$(s)
END FUNCTION

' The name of column i (from 0).
FUNCTION DF_Name$ (df AS LONG, i AS LONG)
    DIM s AS STRING
    IF DFx_Ok&(df) THEN
        IF i >= 0 AND i < DFx_FCols(df) THEN
            s = DFx_ColTitle$(df, i)
        ELSE
            DFx_Say "column " + DFx_I$(i) + " is outside 0 to " + DFx_I$(DFx_FCols(df) - 1)
        END IF
    END IF
    DF_Name$ = DFx_Text$(s)
END FUNCTION

' "number" or "text".
FUNCTION DF_Type$ (df AS LONG, colName AS STRING)
    DIM i AS LONG, s AS STRING
    i = DFx_Of&(df, colName)
    IF i >= 0 THEN s = DFx_Kind$(DFx_Col&(df, i))
    DF_Type$ = DFx_Text$(s)
END FUNCTION

' The first n rows (negative n: all but the last -n).
FUNCTION DF_Head& (df AS LONG, OPTIONAL n AS LONG = 5)
    DIM h AS LONG, k AS _INTEGER64
    IF DFx_Ok&(df) THEN
        k = n
        IF k < 0 THEN k = k + DFx_FRows(df)
        IF k > DFx_FRows(df) THEN k = DFx_FRows(df)
        IF k < 0 THEN k = 0
        h = DFx_Slice&(df, 0, k - 1)
    END IF
    DF_Head& = DFx_H&(h)
END FUNCTION

' The last n rows.
FUNCTION DF_Tail& (df AS LONG, OPTIONAL n AS LONG = 5)
    DIM h AS LONG, k AS _INTEGER64
    IF DFx_Ok&(df) THEN
        IF n < 0 THEN k = -CDBL(n) ELSE k = DFx_FRows(df) - n
        IF k < 0 THEN k = 0
        IF k > DFx_FRows(df) THEN k = DFx_FRows(df)
        h = DFx_Slice&(df, k, DFx_FRows(df) - 1)
    END IF
    DF_Tail& = DFx_H&(h)
END FUNCTION

' Row numbers start again at 0 (a filtered or sorted frame keeps the old ones, as
' pandas does); with keep <> 0 the old numbers become a text column "index".
FUNCTION DF_ResetIndex& (df AS LONG, OPTIONAL keep AS LONG = 0)
    DIM h AS LONG, i AS LONG, c AS LONG, m AS _MEM, id AS LONG
    IF DFx_Ok&(df) THEN
        h = DFx_NewFrame&(DFx_FRows(df))
        IF keep THEN
            c = DFx_NewCol&(2, DFx_FRows(df))
            m = DFx_CData(c)
            FOR i = 0 TO DFx_FRows(df) - 1
                id = DFx_Id&(DFx_LabelText$(df, i))
                _MEMPUT m, m.OFFSET + i * 4, id
            NEXT
            DFx_AddCol h, "index", c
        END IF
        FOR i = 0 TO DFx_FCols(df) - 1
            DFx_AddCol h, DFx_ColTitle$(df, i), DFx_Share&(DFx_Col&(df, i))
        NEXT
        h = DFx_Checked&(h)
    END IF
    DF_ResetIndex& = DFx_H&(h)
END FUNCTION

' ---------------------------------------------------------------- columns and rows

' Only these columns, in this order: DF_Select&(df, "name, age").
FUNCTION DF_Select& (df AS LONG, cols AS STRING)
    DIM h AS LONG, n AS LONG
    REDIM item(0 TO 0) AS STRING
    REDIM idx(0 TO 0) AS LONG
    IF DFx_Ok&(df) THEN
        DFx_Split DFx_Clean$(cols), item(), n
        IF DFx_Listed&(df, item(), n, 0, idx()) THEN h = DFx_Checked&(DFx_Pick&(df, idx(), n))
    END IF
    DF_Select& = DFx_H&(h)
END FUNCTION

' Without these columns.
FUNCTION DF_Drop& (df AS LONG, cols AS STRING)
    DIM h AS LONG, n AS LONG, i AS LONG, k AS LONG
    REDIM item(0 TO 0) AS STRING
    REDIM idx(0 TO 0) AS LONG
    IF DFx_Ok&(df) THEN
        DFx_Split DFx_Clean$(cols), item(), n
        IF DFx_Listed&(df, item(), n, 0, idx()) THEN
            DIM rest(0 TO DFx_FCols(df)) AS LONG
            FOR i = 0 TO DFx_FCols(df) - 1
                IF DFx_Within&(i, idx(), n) = 0 THEN rest(k) = i: k = k + 1
            NEXT
            h = DFx_Pick&(df, rest(), k)
        END IF
    END IF
    DF_Drop& = DFx_H&(h)
END FUNCTION

FUNCTION DF_Rename& (df AS LONG, oldName AS STRING, newName AS STRING)
    DIM h AS LONG, i AS LONG, k AS LONG, t AS STRING, old AS STRING
    i = DFx_Of&(df, oldName)
    IF i >= 0 THEN
        old = DFx_ColTitle$(df, i)
        t = DFx_Trim$(DFx_Clean$(newName))
        k = DFx_Look&(df, t)
        IF t = "" THEN
            DFx_Say "a column name cannot be empty"
        ELSEIF k >= 0 AND k <> i THEN
            DFx_Say "cannot rename '" + old + "' to '" + t + "': a column with that name exists"
        ELSE
            h = DFx_Clone&(df)
            k = DFx_Id&(t)
            DFx_Unuse DFx_Item&(DFx_FNames(h), i)
            DFx_FNames(h) = LEFT$(DFx_FNames(h), i * 4) + MKL$(k) + MID$(DFx_FNames(h), i * 4 + 5)
        END IF
    END IF
    DF_Rename& = DFx_H&(h)
END FUNCTION

' The rows where the condition holds: "age > 30 and city = 'Bangkok'". A comparison
' with a missing value is false (<> is true).
FUNCTION DF_Filter& (df AS LONG, condition AS STRING)
    DIM h AS LONG, k AS LONG
    IF DFx_Ok&(df) THEN
        k = DFx_Expr&(df, condition)
        IF k = 3 THEN
            DIM v(0 TO DFx_FRows(df)) AS DOUBLE
            DFx_Eval df, v()
            h = DFx_Where&(df, v())
        ELSEIF k THEN
            DFx_Say "a filter needs a condition such as age > 30, not a value"
        END IF
        DFx_EndExpr
    END IF
    DF_Filter& = DFx_H&(h)
END FUNCTION

' The rows where a mask is not 0: numbers as text, one value per row (the form of
' DF_ColumnValues$). DF_Where& in 'dfai' takes a tensor instead.
FUNCTION DF_WhereValues& (df AS LONG, maskValues AS STRING)
    DIM h AS LONG, n AS LONG, axes AS LONG
    REDIM v(0 TO 0) AS DOUBLE
    REDIM sizes(0 TO 0) AS _INTEGER64
    IF DFx_ReadValues&(maskValues, v(), n, sizes(), axes) THEN
        IF DFx_Ok&(df) THEN
            IF n = DFx_FRows(df) THEN
                h = DFx_Where&(df, v())
            ELSE
                DFx_Say "the mask has " + DFx_I$(n) + " values for " + DFx_I$(DFx_FRows(df)) + " rows"
            END IF
        END IF
    END IF
    DF_WhereValues& = DFx_H&(h)
END FUNCTION

' Sorted by columns: "age", "dept, age desc". descending <> 0 makes the columns
' without asc/desc descending. Missing values come last; equal rows keep their order.
FUNCTION DF_Sort& (df AS LONG, cols AS STRING, OPTIONAL descending AS LONG = 0)
    DIM h AS LONG, n AS LONG, i AS LONG
    REDIM item(0 TO 0) AS STRING
    REDIM idx(0 TO 0) AS LONG
    IF DFx_Ok&(df) THEN
        DFx_Split DFx_Clean$(cols), item(), n
        IF n = 0 THEN DFx_Say "sort needs at least one column"
        DIM desc(0 TO n) AS LONG, ix(0 TO DFx_FRows(df)) AS LONG
        FOR i = 0 TO n - 1
            desc(i) = (descending <> 0)
            IF LCASE$(RIGHT$(item(i), 5)) = " desc" THEN
                desc(i) = -1
                item(i) = DFx_Trim$(LEFT$(item(i), LEN(item(i)) - 5))
            ELSEIF LCASE$(RIGHT$(item(i), 4)) = " asc" THEN
                desc(i) = 0
                item(i) = DFx_Trim$(LEFT$(item(i), LEN(item(i)) - 4))
            END IF
        NEXT
        IF n > 0 THEN
            IF DFx_Listed&(df, item(), n, 0, idx()) THEN
                DFx_Order df, idx(), desc(), n, ix()
                h = DFx_Rows&(df, ix(), DFx_FRows(df))
            END IF
        END IF
    END IF
    DF_Sort& = DFx_H&(h)
END FUNCTION

' Without repeated rows (looking at the listed columns, or all when "").
FUNCTION DF_DropDuplicates& (df AS LONG, OPTIONAL cols AS STRING = "")
    DIM h AS LONG, n AS LONG, r AS LONG, k AS LONG, kinds AS LONG
    REDIM item(0 TO 0) AS STRING
    REDIM idx(0 TO 0) AS LONG
    IF DFx_Ok&(df) THEN
        DFx_Split DFx_Clean$(cols), item(), n
        IF DFx_Listed&(df, item(), n, -1, idx()) THEN
            DIM g(0 TO DFx_FRows(df)) AS LONG, ix(0 TO DFx_FRows(df)) AS LONG
            DFx_RowKinds df, idx(), 0, idx(), n, -1, g(), kinds
            DIM seen(0 TO kinds) AS LONG
            FOR r = 0 TO DFx_FRows(df) - 1
                IF seen(g(r)) = 0 THEN seen(g(r)) = -1: ix(k) = r: k = k + 1
            NEXT
            h = DFx_Rows&(df, ix(), k)
        END IF
    END IF
    DF_DropDuplicates& = DFx_H&(h)
END FUNCTION

' ---------------------------------------------------------------- statistics

' One row per group of the key columns (sorted by key; rows with a missing key are
' left out) with aggregations "column:function": sum, mean, count, size, min, max,
' std, median, first, nunique. The result columns are named column_function, or
' "salary:mean as avg_pay". Without aggregations the result has the group sizes.
'   DF_GroupBy&(df, "dept, city", "salary:mean, salary:max, id:count")
FUNCTION DF_GroupBy& (df AS LONG, keys AS STRING, OPTIONAL aggs AS STRING = "")
    DIM h AS LONG
    REDIM colName(0 TO 0) AS STRING
    REDIM fn(0 TO 0) AS LONG
    REDIM title(0 TO 0) AS STRING
    DIM n AS LONG
    IF DFx_Aggs&(DFx_Clean$(aggs), colName(), fn(), title(), n) THEN
        IF DFx_Ok&(df) THEN h = DFx_Group&(df, DFx_Clean$(keys), colName(), fn(), title(), n)
    END IF
    DF_GroupBy& = DFx_H&(h)
END FUNCTION

' count, mean, std (n - 1), min, 25%, 50%, 75% and max of the number columns, as
' pandas computes them. The row names are the statistics (DF_ResetIndex& with keep
' makes them a column).
FUNCTION DF_Describe& (df AS LONG)
    DIM h AS LONG, i AS LONG, n AS LONG, c AS LONG, k AS LONG, x AS DOUBLE, mean AS DOUBLE, nan AS DOUBLE
    DIM t(0 TO 8) AS DOUBLE, m AS _MEM, id AS LONG
    REDIM s(0 TO 0) AS DOUBLE
    nan = DFx_NaN#
    IF DFx_Ok&(df) THEN
        h = DFx_NewFrame&(8)
        FOR i = 0 TO DFx_FCols(df) - 1
            c = DFx_Col&(df, i)
            IF DFx_CKind(c) = 1 THEN
                DFx_Present c, s(), n
                mean = DFx_Mean#(s(), n)
                x = 0
                FOR k = 0 TO n - 1
                    x = x + (s(k) - mean) * (s(k) - mean)
                NEXT
                t(0) = n
                t(1) = mean
                t(2) = nan
                IF n > 1 THEN
                    x = x / (n - 1)
                    IF x >= 0 THEN t(2) = SQR(x)
                END IF
                FOR k = 3 TO 7: t(k) = nan: NEXT
                IF n THEN
                    t(3) = s(0)
                    t(7) = s(0)
                    FOR k = 1 TO n - 1
                        IF s(k) < t(3) THEN t(3) = s(k)
                        IF s(k) >= t(7) THEN t(7) = s(k)
                    NEXT
                    t(4) = DFx_Percentile#(s(), 0, n, .25)
                    t(5) = DFx_Percentile#(s(), 0, n, .5)
                    t(6) = DFx_Percentile#(s(), 0, n, .75)
                END IF
                DFx_AddCol h, DFx_ColTitle$(df, i), DFx_NumCol&(t(), 8)
            END IF
        NEXT
        IF DFx_FCols(h) = 0 THEN
            DFx_Say "describe needs at least one number column"
            DFx_DropFrame h
            h = 0
        ELSE
            c = DFx_NewCol&(2, 8)
            m = DFx_CData(c)
            FOR k = 0 TO 7
                id = DFx_Id&(RTRIM$(MID$("countmean std  min  25%  50%  75%  max  ", k * 5 + 1, 5)))
                _MEMPUT m, m.OFFSET + k * 4, id
            NEXT
            DFx_FLabel(h) = c
        END IF
    END IF
    DF_Describe& = DFx_H&(h)
END FUNCTION

' How often each value of a column occurs: columns "<col>" and "count", most
' frequent first.
FUNCTION DF_ValueCounts& (df AS LONG, colName AS STRING)
    DIM h AS LONG, i AS LONG, c AS LONG, rows AS LONG, r AS LONG, kinds AS LONG, t AS STRING
    i = DFx_Of&(df, colName)
    IF i >= 0 THEN
        c = DFx_Col&(df, i)
        rows = DFx_FRows(df)
        DIM x(0 TO rows) AS DOUBLE, g(0 TO rows) AS LONG
        DFx_Gather c, x(), 0
        DFx_Kinds x(), rows, g(), kinds
        DIM count(0 TO kinds) AS DOUBLE, first(0 TO kinds) AS LONG, ix(0 TO kinds) AS LONG
        FOR r = rows - 1 TO 0 STEP -1
            IF g(r) >= 0 THEN count(g(r)) = count(g(r)) + 1: first(g(r)) = r
        NEXT
        FOR r = 0 TO kinds - 1: ix(r) = r: NEXT
        DFx_SortBy ix(), kinds, count(), -1
        DIM sorted(0 TO kinds) AS DOUBLE
        FOR r = 0 TO kinds - 1
            sorted(r) = count(ix(r))
            ix(r) = first(ix(r))
        NEXT
        h = DFx_NewFrame&(kinds)
        t = DFx_ColTitle$(df, i)
        DFx_AddCol h, t, DFx_Take&(c, ix(), kinds)
        IF t = "count" THEN t = "count_" ELSE t = "count"
        DFx_AddCol h, t, DFx_NumCol&(sorted(), kinds)
    END IF
    DF_ValueCounts& = DFx_H&(h)
END FUNCTION

' The different values of a column, in order of appearance, one per line
' (CHR$(10) between them); missing values are left out.
FUNCTION DF_Unique$ (df AS LONG, colName AS STRING)
    DIM i AS LONG, n AS LONG, s AS STRING
    REDIM item(0 TO 0) AS STRING
    i = DFx_Of&(df, colName)
    IF i >= 0 THEN
        DFx_Different DFx_Col&(df, i), item(), n
        s = DFx_Join$(item(), n)
    END IF
    DF_Unique$ = DFx_Text$(s)
END FUNCTION

' ---------------------------------------------------------------- missing values and types

' Fills missing values. how$ is "mean", "median" (number columns), "mode" (any
' column; the smallest value when several tie) or the value itself ("0",
' "unknown"; "value:mean" fills the text mean). With cols$ = "" every column that
' fits is filled: a number fills number columns, a text fills text columns.
FUNCTION DF_FillNA& (df AS LONG, how AS STRING, OPTIONAL cols AS STRING = "")
    DIM h AS LONG, n AS LONG, i AS LONG, fill AS STRING, way AS LONG, c AS LONG, x AS DOUBLE, isNum AS LONG
    DIM given AS LONG, r AS LONG, k AS LONG, id AS LONG, nm AS STRING
    REDIM item(0 TO 0) AS STRING
    REDIM idx(0 TO 0) AS LONG
    REDIM s(0 TO 0) AS DOUBLE
    fill = DFx_Trim$(DFx_Clean$(how))
    SELECT CASE LCASE$(fill)
        CASE "mean": way = 1
        CASE "median": way = 2
        CASE "mode": way = 3
        CASE ELSE
            IF LEFT$(fill, 6) = "value:" THEN fill = MID$(fill, 7)
            isNum = DFx_Number&(fill, x)
    END SELECT
    IF DFx_Ok&(df) THEN
        DFx_Split DFx_Clean$(cols), item(), n
        given = n
        IF DFx_Listed&(df, item(), n, -1, idx()) THEN
            h = DFx_Clone&(df)
            FOR i = 0 TO n - 1
                ' from the frame itself: a column listed twice is filled once
                c = DFx_Col&(df, idx(i))
                nm = DFx_ColTitle$(df, idx(i))
                IF DFx_CKind(c) = 1 THEN
                    SELECT CASE way
                        CASE 0
                            IF isNum THEN
                                DFx_SetCol h, idx(i), DFx_Filled&(c, x, 0)
                            ELSEIF given THEN
                                DFx_Say "cannot fill the number column '" + nm + "' with the text '" + fill + "'"
                            END IF
                        CASE 1, 2
                            DFx_Present c, s(), k
                            IF way = 1 OR k = 0 THEN x = DFx_Mean#(s(), k) ELSE x = DFx_Percentile#(s(), 0, k, .5)
                            DFx_SetCol h, idx(i), DFx_Filled&(c, x, 0)
                        CASE 3
                            r = DFx_ModeRow&(c)
                            IF r >= 0 THEN DFx_SetCol h, idx(i), DFx_Filled&(c, DFx_NumAt#(c, r), 0)
                    END SELECT
                ELSE
                    SELECT CASE way
                        CASE 0
                            IF given <> 0 OR isNum = 0 THEN
                                id = DFx_Id&(fill)
                                DFx_SetCol h, idx(i), DFx_Filled&(c, 0, id)
                                DFx_Unuse id
                            END IF
                        CASE 1, 2
                            IF given THEN DFx_Say "cannot take the mean or median of the text column '" + nm + "' (use mode)"
                        CASE 3
                            r = DFx_ModeRow&(c)
                            IF r >= 0 THEN DFx_SetCol h, idx(i), DFx_Filled&(c, 0, DFx_IdAt&(c, r))
                    END SELECT
                END IF
                IF DFx_Msg <> "" THEN
                    DFx_DropFrame h
                    h = 0
                    EXIT FOR
                END IF
            NEXT
        END IF
    END IF
    DF_FillNA& = DFx_H&(h)
END FUNCTION

' Without the rows that have a missing value in the listed columns (all when "").
FUNCTION DF_DropNA& (df AS LONG, OPTIONAL cols AS STRING = "")
    DIM h AS LONG, n AS LONG, r AS LONG, i AS LONG, c AS LONG
    REDIM item(0 TO 0) AS STRING
    REDIM idx(0 TO 0) AS LONG
    IF DFx_Ok&(df) THEN
        DFx_Split DFx_Clean$(cols), item(), n
        IF DFx_Listed&(df, item(), n, -1, idx()) THEN
            DIM keep(0 TO DFx_FRows(df)) AS DOUBLE
            FOR r = 0 TO DFx_FRows(df) - 1: keep(r) = 1: NEXT
            FOR i = 0 TO n - 1
                c = DFx_Col&(df, idx(i))
                FOR r = 0 TO DFx_FRows(df) - 1
                    IF DFx_Missing&(c, r) THEN keep(r) = 0
                NEXT
            NEXT
            h = DFx_Where&(df, keep())
        END IF
    END IF
    DF_DropNA& = DFx_H&(h)
END FUNCTION

' Converts a column: kind$ "number" (an entry that is not a number is an error),
' "coerce" (it becomes missing) or "text".
FUNCTION DF_AsType& (df AS LONG, colName AS STRING, kind AS STRING)
    DIM h AS LONG, i AS LONG, way AS LONG, t AS STRING, c AS LONG, k AS LONG, r AS LONG, m AS _MEM
    DIM x AS DOUBLE, id AS LONG
    t = LCASE$(DFx_Trim$(DFx_Clean$(kind)))
    SELECT CASE t
        CASE "number", "numeric", "float", "int": way = 1
        CASE "text", "string", "str": way = 2
        CASE "coerce": way = 3
        CASE ELSE: DFx_Say "unknown type '" + t + "' (number, text, coerce)"
    END SELECT
    IF way THEN
        i = DFx_Of&(df, colName)
        IF i >= 0 THEN
            c = DFx_Col&(df, i)
            IF (DFx_CKind(c) = 2) = (way = 2) THEN
                h = DFx_Clone&(df)
            ELSE
                k = DFx_NewCol&(3 - DFx_CKind(c), DFx_FRows(df))
                m = DFx_CData(k)
                FOR r = 0 TO DFx_FRows(df) - 1
                    IF way = 2 THEN
                        x = DFx_NumAt#(c, r)
                        id = 0
                        IF x = x THEN id = DFx_Id&(DFx_Csv$(x))
                        _MEMPUT m, m.OFFSET + r * 4, id
                    ELSE
                        id = DFx_IdAt&(c, r)
                        x = DFx_NaN#
                        IF id THEN
                            IF DFx_Number&(DFx_S(id), x) = 0 AND way = 1 THEN
                                DFx_Say "column '" + DFx_ColTitle$(df, i) + "', row " + DFx_I$(r) + ": '" + DFx_S(id) + "' is not a number (use coerce to make it missing)"
                                EXIT FOR
                            END IF
                        END IF
                        _MEMPUT m, m.OFFSET + r * 8, x
                    END IF
                NEXT
                IF DFx_Msg <> "" THEN
                    DFx_DropCol k
                ELSE
                    h = DFx_Clone&(df)
                    DFx_SetCol h, i, k
                END IF
            END IF
        END IF
    END IF
    DF_AsType& = DFx_H&(h)
END FUNCTION

' ---------------------------------------------------------------- new columns and numbers as text

' Adds (or replaces) a column computed from others: "price * qty", "(a + b) / 2",
' "age > 30" (gives 1 or 0). Texts can be compared but not joined together.
FUNCTION DF_Compute& (df AS LONG, newCol AS STRING, expression AS STRING)
    DIM h AS LONG, k AS LONG, c AS LONG, r AS LONG, m AS _MEM, id AS LONG
    IF DFx_Ok&(df) THEN
        k = DFx_Expr&(df, expression)
        IF k THEN
            DIM v(0 TO DFx_FRows(df)) AS DOUBLE
            DFx_Eval df, v()
            IF k = 2 THEN
                c = DFx_NewCol&(2, DFx_FRows(df))
                m = DFx_CData(c)
                FOR r = 0 TO DFx_FRows(df) - 1
                    id = v(r)
                    IF id THEN DFx_SRefs(id) = DFx_SRefs(id) + 1
                    _MEMPUT m, m.OFFSET + r * 4, id
                NEXT
            ELSE
                c = DFx_NumCol&(v(), DFx_FRows(df))
            END IF
            h = DFx_WithCol&(df, DFx_Meant$(df, DFx_Clean$(newCol)), c)
        END IF
        DFx_EndExpr
    END IF
    DF_Compute& = DFx_H&(h)
END FUNCTION

' Adds (or replaces) a number column from numbers as text with one value per row
' (any shape line; the values count). DF_SetColumn& in 'dfai' takes a tensor.
FUNCTION DF_SetColumnValues& (df AS LONG, colName AS STRING, values AS STRING)
    DIM h AS LONG, n AS LONG, axes AS LONG
    REDIM v(0 TO 0) AS DOUBLE
    REDIM sizes(0 TO 0) AS _INTEGER64
    IF DFx_ReadValues&(values, v(), n, sizes(), axes) THEN
        IF DFx_Ok&(df) THEN
            IF n = DFx_FRows(df) THEN
                h = DFx_WithCol&(df, DFx_Meant$(df, DFx_Clean$(colName)), DFx_NumCol&(v(), n))
            ELSE
                DFx_Say DFx_I$(n) + " values for " + DFx_I$(DFx_FRows(df)) + " rows"
            END IF
        END IF
    END IF
    DF_SetColumnValues& = DFx_H&(h)
END FUNCTION

' A number column as numbers in text of shape (rows): "3", then the values split by commas.
FUNCTION DF_ColumnValues$ (df AS LONG, colName AS STRING)
    DIM i AS LONG, s AS STRING
    DIM idx(0 TO 0) AS LONG
    i = DFx_Of&(df, colName)
    IF i >= 0 THEN
        idx(0) = i
        s = DFx_Matrix$(df, idx(), 1, ", ")
        IF DFx_FRows(df) THEN s = s + CHR$(10)
        IF DFx_Msg = "" THEN s = DFx_I$(DFx_FRows(df)) + CHR$(10) + s ELSE s = ""
    END IF
    DF_ColumnValues$ = DFx_Text$(s)
END FUNCTION

' Number columns as numbers in text of shape (rows, columns); all number columns
' when cols$ = "". A missing value is NaN.
FUNCTION DF_Values$ (df AS LONG, OPTIONAL cols AS STRING = "")
    DIM n AS LONG, i AS LONG, s AS STRING, ok AS LONG
    REDIM item(0 TO 0) AS STRING
    REDIM idx(0 TO 0) AS LONG
    IF DFx_Ok&(df) THEN
        DFx_Split DFx_Clean$(cols), item(), n
        IF n THEN
            ok = DFx_Listed&(df, item(), n, 0, idx())
        ELSE
            REDIM idx(0 TO DFx_FCols(df)) AS LONG
            FOR i = 0 TO DFx_FCols(df) - 1
                IF DFx_CKind(DFx_Col&(df, i)) = 1 THEN idx(n) = i: n = n + 1
            NEXT
            IF n THEN ok = -1 ELSE DFx_Say "the frame has no number columns"
        END IF
        IF ok THEN s = DFx_Matrix$(df, idx(), n, CHR$(10))
        IF DFx_FRows(df) THEN s = s + CHR$(10)
        IF DFx_Msg = "" THEN s = DFx_I$(DFx_FRows(df)) + ", " + DFx_I$(n) + CHR$(10) + s ELSE s = ""
    END IF
    DF_Values$ = DFx_Text$(s)
END FUNCTION

' A frame of number columns from numbers in text of shape (rows, columns) or
' (rows), with one name per column ("" names them col0, col1, ...).
FUNCTION DF_FromValues& (values AS STRING, OPTIONAL colNames AS STRING = "")
    DIM h AS LONG, n AS LONG, axes AS LONG, rows AS LONG, cols AS LONG, i AS LONG, r AS LONG, k AS LONG
    DIM nm AS STRING, c AS LONG, m AS _MEM, x AS DOUBLE
    REDIM v(0 TO 0) AS DOUBLE
    REDIM sizes(0 TO 0) AS _INTEGER64
    REDIM item(0 TO 0) AS STRING
    IF DFx_ReadValues&(values, v(), n, sizes(), axes) THEN
        DFx_Split DFx_Clean$(colNames), item(), k
        IF axes <> 1 AND axes <> 2 THEN
            DFx_Say "a frame needs values of 1 or 2 axes, not " + DFx_I$(axes)
        ELSEIF sizes(0) > 2147483000 THEN
            DFx_Say "a frame cannot have " + DFx_I$(sizes(0)) + " rows"
        ELSE
            rows = sizes(0)
            cols = 1
            ' (0, n) has n columns, however large n is
            IF axes = 2 THEN IF sizes(1) > 1000000 THEN cols = 1000001 ELSE cols = sizes(1)
            IF cols > 1000000 THEN
                DFx_Say "a frame cannot have " + DFx_I$(sizes(1)) + " columns"
            ELSEIF k > 0 AND k <> cols THEN
                DFx_Say DFx_I$(k) + " column names for " + DFx_I$(cols) + " columns"
            ELSE
                h = DFx_NewFrame&(rows)
                FOR i = 0 TO cols - 1
                    IF k THEN nm = item(i) ELSE nm = "col" + DFx_I$(i)
                    c = DFx_NewCol&(1, rows)
                    m = DFx_CData(c)
                    FOR r = 0 TO rows - 1
                        x = v(r * cols + i)
                        _MEMPUT m, m.OFFSET + r * 8, x
                    NEXT
                    DFx_AddCol h, nm, c
                NEXT
                h = DFx_Checked&(h)
            END IF
        END IF
    END IF
    DF_FromValues& = DFx_H&(h)
END FUNCTION

' One-hot columns "<col>_<value>" (1 or 0) for text columns (all of them when
' cols$ = ""); the other columns stay first. dropFirst <> 0 leaves out the first
' value of each column.
FUNCTION DF_GetDummies& (df AS LONG, OPTIONAL cols AS STRING = "", OPTIONAL dropFirst AS LONG = 0)
    DIM h AS LONG, n AS LONG, i AS LONG, k AS LONG, r AS LONG, rows AS LONG, classes AS LONG, ok AS LONG
    DIM first AS LONG, c AS LONG, m AS _MEM, x AS DOUBLE
    REDIM item(0 TO 0) AS STRING
    REDIM idx(0 TO 0) AS LONG
    REDIM class(0 TO 0) AS STRING
    IF DFx_Ok&(df) THEN
        DFx_Split DFx_Clean$(cols), item(), n
        IF n THEN
            ok = DFx_Listed&(df, item(), n, 0, idx())
        ELSE
            ok = -1
            REDIM idx(0 TO DFx_FCols(df)) AS LONG
            FOR i = 0 TO DFx_FCols(df) - 1
                IF DFx_CKind(DFx_Col&(df, i)) = 2 THEN idx(n) = i: n = n + 1
            NEXT
        END IF
    END IF
    IF ok THEN
        rows = DFx_FRows(df)
        DIM code(0 TO rows) AS LONG
        h = DFx_NewFrame&(rows)
        IF DFx_FLabel(df) THEN DFx_FLabel(h) = DFx_Share&(DFx_FLabel(df))
        FOR i = 0 TO DFx_FCols(df) - 1
            IF DFx_Within&(i, idx(), n) = 0 THEN DFx_AddCol h, DFx_ColTitle$(df, i), DFx_Share&(DFx_Col&(df, i))
        NEXT
        IF dropFirst THEN first = 1
        FOR i = 0 TO n - 1
            DFx_Classify DFx_Col&(df, idx(i)), class(), classes, code()
            FOR k = first TO classes - 1
                c = DFx_NewCol&(1, rows)
                m = DFx_CData(c)
                FOR r = 0 TO rows - 1
                    x = -(code(r) = k)
                    _MEMPUT m, m.OFFSET + r * 8, x
                NEXT
                DFx_AddCol h, DFx_ColTitle$(df, idx(i)) + "_" + class(k), c
            NEXT
        NEXT
        h = DFx_Checked&(h)
    END IF
    DF_GetDummies& = DFx_H&(h)
END FUNCTION

' Replaces a text column by class numbers 0, 1, 2, ... (classes in sorted order;
' missing stays missing). DF_Classes$ then gives the class names in order, one per
' line (CHR$(10) between them): line k is the name of number k.
FUNCTION DF_LabelEncode& (df AS LONG, colName AS STRING)
    DIM h AS LONG, i AS LONG, r AS LONG, rows AS LONG, n AS LONG
    REDIM class(0 TO 0) AS STRING
    DFx_Classes = ""
    i = DFx_Of&(df, colName)
    IF i >= 0 THEN
        IF DFx_CKind(DFx_Col&(df, i)) = 1 THEN
            DFx_Say "column '" + DFx_ColTitle$(df, i) + "' is already numbers"
        ELSE
            rows = DFx_FRows(df)
            DIM code(0 TO rows) AS LONG, x(0 TO rows) AS DOUBLE
            DFx_Classify DFx_Col&(df, i), class(), n, code()
            FOR r = 0 TO rows - 1
                IF code(r) < 0 THEN x(r) = DFx_NaN# ELSE x(r) = code(r)
            NEXT
            h = DFx_Clone&(df)
            DFx_SetCol h, i, DFx_NumCol&(x(), rows)
            DFx_Classes = DFx_Join$(class(), n)
        END IF
    END IF
    DF_LabelEncode& = DFx_H&(h)
END FUNCTION

' The class names of the last DF_LabelEncode&.
FUNCTION DF_Classes$ ()
    DF_Classes$ = DFx_Classes
END FUNCTION

' ---------------------------------------------------------------- combining

' Joins two frames on the key columns ("id" or "a, b"); how$ is "inner" (the
' default), "left" or "outer". The columns of a come first, then the other columns
' of b; a name in both gets _x and _y. Missing keys never match. Inner and left keep
' the order of a, outer sorts by the keys.
FUNCTION DF_Merge& (a AS LONG, b AS LONG, onCols AS STRING, OPTIONAL how AS STRING = "inner")
    DIM h AS LONG, j AS LONG, n AS LONG, way AS LONG, t AS STRING, x AS LONG, y AS LONG
    REDIM item(0 TO 0) AS STRING
    REDIM ia(0 TO 0) AS LONG
    REDIM ib(0 TO 0) AS LONG
    IF DFx_Ok&(a) THEN
        IF DFx_Ok&(b) THEN
            DFx_Split DFx_Clean$(onCols), item(), n
            t = LCASE$(DFx_Trim$(DFx_Clean$(how)))
            SELECT CASE t
                CASE "", "inner": way = 1
                CASE "left": way = 2
                CASE "outer": way = 3
            END SELECT
            IF n = 0 THEN
                DFx_Say "merge needs at least one key column"
            ELSEIF way = 0 THEN
                DFx_Say "unknown join '" + t + "' (inner, left, outer)"
            ELSEIF DFx_Listed&(a, item(), n, 0, ia()) THEN
                IF DFx_Listed&(b, item(), n, 0, ib()) THEN
                    x = DFx_Clone&(a)
                    y = DFx_Clone&(b)
                    IF DFx_SameKeys&(x, y, item(), ia(), ib(), n) THEN h = DFx_Join2&(x, y, ia(), ib(), n, way)
                    DFx_DropFrame x
                    DFx_DropFrame y
                END IF
            END IF
        END IF
    END IF
    IF h <> 0 AND way = 3 THEN
        DIM desc(0 TO n) AS LONG, ix(0 TO DFx_FRows(h)) AS LONG
        DFx_Order h, ia(), desc(), n, ix()
        j = DFx_Rows&(h, ix(), DFx_FRows(h))
        DFx_DropFrame h
        h = j
        DFx_DropCol DFx_FLabel(h)
        DFx_FLabel(h) = 0
    END IF
    DF_Merge& = DFx_H&(h)
END FUNCTION

' The rows of b below the rows of a (the same columns, in any order).
FUNCTION DF_Concat& (a AS LONG, b AS LONG)
    DIM h AS LONG, i AS LONG, j AS LONG, c AS LONG, d AS LONG, nm AS STRING
    IF DFx_Ok&(a) THEN
        IF DFx_Ok&(b) THEN
            IF DFx_FCols(a) <> DFx_FCols(b) THEN
                DFx_Say "concat needs the same columns: " + DFx_AllNames$(a) + " has " + DFx_I$(DFx_FCols(a)) + ", the other " + DFx_I$(DFx_FCols(b))
            ELSEIF CDBL(DFx_FRows(a)) + DFx_FRows(b) > 2147483000 THEN
                DFx_Say "the joined frame has too many rows"
            ELSE
                h = DFx_NewFrame&(DFx_FRows(a) + DFx_FRows(b))
                FOR i = 0 TO DFx_FCols(a) - 1
                    nm = DFx_ColTitle$(a, i)
                    j = DFx_Find&(b, nm)
                    IF j < 0 THEN EXIT FOR
                    c = DFx_Col&(a, i)
                    d = DFx_Col&(b, j)
                    j = DFx_CKind(c)
                    IF j <> DFx_CKind(d) THEN
                        IF DFx_AllMissing&(c) THEN
                            j = DFx_CKind(d)
                        ELSEIF DFx_AllMissing&(d) = 0 THEN
                            DFx_Say "column '" + nm + "' is " + DFx_Kind$(c) + " in one frame and " + DFx_Kind$(d) + " in the other (convert one with astype)"
                            EXIT FOR
                        END IF
                    END IF
                    c = DFx_AsKind&(c, j)
                    d = DFx_AsKind&(d, j)
                    DFx_AddCol h, nm, DFx_Below&(c, d)
                    DFx_DropCol c
                    DFx_DropCol d
                NEXT
                IF DFx_Msg <> "" THEN DFx_DropFrame h: h = 0
            END IF
        END IF
    END IF
    DF_Concat& = DFx_H&(h)
END FUNCTION

' ---------------------------------------------------------------- cells

' A number cell (row from 0); a missing value is NaN.
FUNCTION DF_Get# (df AS LONG, rowNum AS LONG, colName AS STRING)
    IF DFx_CellCol&(df, rowNum, colName) THEN
        IF DFx_CKind(DFx_CellH) = 1 THEN
            DFx_Sync
            DF_Get# = DFx_NumAt#(DFx_CellH, rowNum)
            EXIT FUNCTION
        END IF
        DFx_CellGetText df
    END IF
    DFx_Sync
    DF_Get# = DFx_NaN#
END FUNCTION

' A cell as text (numbers written as in a CSV file; missing is "").
FUNCTION DF_GetText$ (df AS LONG, rowNum AS LONG, colName AS STRING)
    DIM s AS STRING
    IF DFx_CellCol&(df, rowNum, colName) THEN s = DFx_CellText$(DFx_CellH, rowNum)
    DF_GetText$ = DFx_Text$(s)
END FUNCTION

' -1 when the cell is missing, else 0.
FUNCTION DF_IsNA& (df AS LONG, rowNum AS LONG, colName AS STRING)
    DIM r AS LONG
    IF DFx_CellCol&(df, rowNum, colName) THEN r = DFx_Missing&(DFx_CellH, rowNum)
    DF_IsNA& = DFx_H&(r)
END FUNCTION

' Changes a number cell in place.
SUB DF_Set (df AS LONG, rowNum AS LONG, colName AS STRING, value AS DOUBLE)
    IF DFx_CellCol&(df, rowNum, colName) THEN
        IF DFx_CKind(DFx_CellH) = 1 THEN
            IF DFx_CRefs(DFx_CellH) > 1 THEN DFx_CellH = DFx_Own&(df, DFx_CellI)
            _MEMPUT DFx_CData(DFx_CellH), DFx_CData(DFx_CellH).OFFSET + rowNum * 8, value
        ELSE
            DFx_CellSetText df
        END IF
    END IF
    DFx_Sync
END SUB

' Changes a text cell in place ("" makes it missing).
SUB DF_SetText (df AS LONG, rowNum AS LONG, colName AS STRING, value AS STRING)
    DIM id AS LONG, old AS LONG
    IF DFx_CellCol&(df, rowNum, colName) THEN
        IF DFx_CKind(DFx_CellH) = 2 THEN
            IF DFx_CRefs(DFx_CellH) > 1 THEN DFx_CellH = DFx_Own&(df, DFx_CellI)
            old = DFx_IdAt&(DFx_CellH, rowNum)
            IF value <> "" THEN id = DFx_Id&(DFx_Clean$(value))
            _MEMPUT DFx_CData(DFx_CellH), DFx_CData(DFx_CellH).OFFSET + rowNum * 4, id
            DFx_Unuse old
        ELSE
            DFx_Say "column '" + DFx_ColTitle$(df, DFx_CellI) + "' holds numbers; set a number, or convert it with astype"
        END IF
    END IF
    DFx_Sync
END SUB

' ---------------------------------------------------------------- errors

' Keeps the first reason why the call that is running fails.
SUB DFx_Say (message AS STRING)
    IF DFx_Msg = "" THEN DFx_Msg = message
END SUB

' Ends a call: LastError is its message, or "". In strict mode (the default) a
' failed call stops the program with that message.
SUB DFx_Sync ()
    IF DFx_Msg = "" THEN
        DFx_Err = ""
        ' (it is ""; a text written here would make the call slower)
        Core_SetError DFx_Msg
        EXIT SUB
    END IF
    ' a 0 handle comes from a call that failed before: that call's message says why
    IF DFx_Err = "" OR LEFT$(DFx_Msg, 13) <> "frame handle " THEN DFx_Err = DFx_Msg
    DFx_Msg = ""
    DFx_Fail DFx_Err
END SUB

' The handle a call made, once its error is reported.
FUNCTION DFx_H& (h AS LONG)
    DFx_Sync
    DFx_H& = h
END FUNCTION

FUNCTION DFx_Text$ (text AS STRING)
    DFx_Sync
    DFx_Text$ = text
END FUNCTION

' ---------------------------------------------------------------- texts and columns

' The number of a text, counting one use of it more.
FUNCTION DFx_Id& (s AS STRING)
    DIM h AS _INTEGER64, i AS LONG, b AS LONG
    FOR i = 1 TO LEN(s)
        h = (h * 33 + ASC(s, i)) AND 67108863
    NEXT
    IF DFx_SCap = 0 THEN
        DFx_SCap = 1024
        REDIM DFx_S(0 TO DFx_SCap) AS STRING
        REDIM DFx_SRefs(0 TO DFx_SCap) AS LONG
        REDIM DFx_SNext(0 TO DFx_SCap) AS LONG
        REDIM DFx_SHash(0 TO DFx_SCap) AS LONG
        DFx_BucketMask = 1023
        REDIM DFx_Bucket(0 TO DFx_BucketMask) AS LONG
    END IF
    i = DFx_Bucket(h AND DFx_BucketMask)
    DO WHILE i
        IF DFx_SHash(i) = h THEN
            IF DFx_S(i) = s THEN
                DFx_SRefs(i) = DFx_SRefs(i) + 1
                DFx_Id& = i
                EXIT FUNCTION
            END IF
        END IF
        i = DFx_SNext(i)
    LOOP
    IF DFx_SFree THEN
        i = DFx_SFree
        DFx_SFree = DFx_SNext(i)
    ELSE
        IF DFx_STop = DFx_SCap THEN
            DFx_SCap = DFx_SCap * 2
            REDIM _PRESERVE DFx_S(0 TO DFx_SCap) AS STRING
            REDIM _PRESERVE DFx_SRefs(0 TO DFx_SCap) AS LONG
            REDIM _PRESERVE DFx_SNext(0 TO DFx_SCap) AS LONG
            REDIM _PRESERVE DFx_SHash(0 TO DFx_SCap) AS LONG
            IF DFx_BucketMask < 67108863 THEN
                DFx_BucketMask = DFx_BucketMask * 2 + 1
                REDIM DFx_Bucket(0 TO DFx_BucketMask) AS LONG
                FOR i = 1 TO DFx_STop
                    b = DFx_SHash(i) AND DFx_BucketMask
                    DFx_SNext(i) = DFx_Bucket(b)
                    DFx_Bucket(b) = i
                NEXT
            END IF
        END IF
        DFx_STop = DFx_STop + 1
        i = DFx_STop
    END IF
    b = h AND DFx_BucketMask
    DFx_S(i) = s
    DFx_SHash(i) = h
    DFx_SRefs(i) = 1
    DFx_SNext(i) = DFx_Bucket(b)
    DFx_Bucket(b) = i
    DFx_SCount = DFx_SCount + 1
    DFx_Id& = i
END FUNCTION

' One use of a text less; a text nobody uses goes.
SUB DFx_Unuse (id AS LONG)
    DIM b AS LONG, i AS LONG
    IF id = 0 THEN EXIT SUB
    DFx_SRefs(id) = DFx_SRefs(id) - 1
    IF DFx_SRefs(id) > 0 THEN EXIT SUB
    b = DFx_SHash(id) AND DFx_BucketMask
    i = DFx_Bucket(b)
    IF i = id THEN
        DFx_Bucket(b) = DFx_SNext(id)
    ELSE
        DO WHILE DFx_SNext(i) <> id
            i = DFx_SNext(i)
        LOOP
        DFx_SNext(i) = DFx_SNext(id)
    END IF
    DFx_S(id) = ""
    DFx_SNext(id) = DFx_SFree
    DFx_SFree = id
    DFx_SCount = DFx_SCount - 1
    IF DFx_SCount = 0 THEN
        ' the last one: the memory of the tables goes back too
        DFx_SCap = 0: DFx_STop = 0: DFx_SFree = 0
        REDIM DFx_S(0 TO 0) AS STRING
        REDIM DFx_SRefs(0 TO 0) AS LONG
        REDIM DFx_SNext(0 TO 0) AS LONG
        REDIM DFx_SHash(0 TO 0) AS LONG
        REDIM DFx_Bucket(0 TO 0) AS LONG
    END IF
END SUB

' A new column for n rows, kind 1 (numbers) or 2 (text), with one owner. Its values
' are to be set by the caller.
FUNCTION DFx_NewCol& (kind AS LONG, n AS LONG)
    DIM c AS LONG, size AS _INTEGER64
    IF DFx_CFree THEN
        c = DFx_CFree
        DFx_CFree = DFx_CRefs(c)
    ELSE
        IF DFx_CTop = DFx_CCap THEN
            DFx_CCap = DFx_CCap * 2 + 16
            REDIM _PRESERVE DFx_CData(0 TO DFx_CCap) AS _MEM
            REDIM _PRESERVE DFx_CKind(0 TO DFx_CCap) AS LONG
            REDIM _PRESERVE DFx_CRows(0 TO DFx_CCap) AS LONG
            REDIM _PRESERVE DFx_CRefs(0 TO DFx_CCap) AS LONG
        END IF
        DFx_CTop = DFx_CTop + 1
        c = DFx_CTop
    END IF
    size = n
    IF size = 0 THEN size = 1
    IF kind = 1 THEN size = size * 8 ELSE size = size * 4
    DFx_CData(c) = _MEMNEW(size)
    DFx_CKind(c) = kind
    DFx_CRows(c) = n
    DFx_CRefs(c) = 1
    DFx_NewCol& = c
END FUNCTION

' The column with one owner more.
FUNCTION DFx_Share& (c AS LONG)
    DFx_CRefs(c) = DFx_CRefs(c) + 1
    DFx_Share& = c
END FUNCTION

SUB DFx_DropCol (c AS LONG)
    DIM m AS _MEM, o AS _OFFSET, r AS LONG, id AS LONG
    IF c = 0 THEN EXIT SUB
    DFx_CRefs(c) = DFx_CRefs(c) - 1
    IF DFx_CRefs(c) > 0 THEN EXIT SUB
    IF DFx_CKind(c) = 2 THEN
        m = DFx_CData(c)
        o = m.OFFSET
        FOR r = 0 TO DFx_CRows(c) - 1
            id = _MEMGET(m, o + r * 4, LONG)
            IF id THEN
                IF DFx_SRefs(id) > 1 THEN DFx_SRefs(id) = DFx_SRefs(id) - 1 ELSE DFx_Unuse id
            END IF
        NEXT
    END IF
    _MEMFREE DFx_CData(c)
    DFx_CKind(c) = 0
    DFx_CRefs(c) = DFx_CFree
    DFx_CFree = c
END SUB

' A number column from the first n values of v().
FUNCTION DFx_NumCol& (v() AS DOUBLE, n AS LONG)
    DIM c AS LONG, m AS _MEM
    c = DFx_NewCol&(1, n)
    IF n > 0 THEN
        m = _MEM(v())
        _MEMCOPY m, m.OFFSET, n * 8&& TO DFx_CData(c), DFx_CData(c).OFFSET
    END IF
    DFx_NumCol& = c
END FUNCTION

' The rows ix() of a column, in that order; -1 gives a missing value.
FUNCTION DFx_Take& (c AS LONG, ix() AS LONG, n AS LONG)
    DIM k AS LONG, m AS _MEM, o AS _OFFSET, m2 AS _MEM, o2 AS _OFFSET, r AS LONG, i AS LONG
    DIM x AS DOUBLE, id AS LONG, nan AS DOUBLE
    k = DFx_NewCol&(DFx_CKind(c), n)
    m = DFx_CData(c): o = m.OFFSET
    m2 = DFx_CData(k): o2 = m2.OFFSET
    nan = DFx_NaN#
    IF DFx_CKind(c) = 1 THEN
        FOR r = 0 TO n - 1
            i = ix(r)
            IF i < 0 THEN x = nan ELSE x = _MEMGET(m, o + i * 8, DOUBLE)
            _MEMPUT m2, o2 + r * 8, x
        NEXT
    ELSE
        FOR r = 0 TO n - 1
            i = ix(r)
            IF i < 0 THEN id = 0 ELSE id = _MEMGET(m, o + i * 4, LONG)
            IF id THEN DFx_SRefs(id) = DFx_SRefs(id) + 1
            _MEMPUT m2, o2 + r * 4, id
        NEXT
    END IF
    DFx_Take& = k
END FUNCTION

' A column of n missing values.
FUNCTION DFx_Empty& (kind AS LONG, n AS LONG)
    DIM c AS LONG, m AS _MEM, o AS _OFFSET, r AS LONG, x AS DOUBLE, id AS LONG
    c = DFx_NewCol&(kind, n)
    m = DFx_CData(c)
    o = m.OFFSET
    x = DFx_NaN#
    FOR r = 0 TO n - 1
        IF kind = 1 THEN _MEMPUT m, o + r * 8, x ELSE _MEMPUT m, o + r * 4, id
    NEXT
    DFx_Empty& = c
END FUNCTION

' (_MEMGET as a function: as a statement every value goes through the interpreter.)
FUNCTION DFx_NumAt# (c AS LONG, r AS LONG)
    DFx_NumAt# = _MEMGET(DFx_CData(c), DFx_CData(c).OFFSET + r * 8, DOUBLE)
END FUNCTION

FUNCTION DFx_IdAt& (c AS LONG, r AS LONG)
    DFx_IdAt& = _MEMGET(DFx_CData(c), DFx_CData(c).OFFSET + r * 4, LONG)
END FUNCTION

FUNCTION DFx_Missing& (c AS LONG, r AS LONG)
    IF DFx_CKind(c) = 1 THEN
        DFx_Missing& = DFx_IsNaN&(DFx_NumAt#(c, r))
    ELSE
        DFx_Missing& = (DFx_IdAt&(c, r) = 0)
    END IF
END FUNCTION

' A column in which every value is missing fits both kinds.
FUNCTION DFx_AllMissing& (c AS LONG)
    DIM r AS LONG
    FOR r = 0 TO DFx_CRows(c) - 1
        IF DFx_Missing&(c, r) = 0 THEN EXIT FUNCTION
    NEXT
    DFx_AllMissing& = -1
END FUNCTION

' A value as text, numbers as in a CSV file; missing is "".
FUNCTION DFx_CellText$ (c AS LONG, r AS LONG)
    DIM id AS LONG
    IF DFx_CKind(c) = 1 THEN
        DFx_CellText$ = DFx_Csv$(DFx_NumAt#(c, r))
    ELSE
        id = DFx_IdAt&(c, r)
        IF id THEN DFx_CellText$ = DFx_S(id)
    END IF
END FUNCTION

FUNCTION DFx_Kind$ (c AS LONG)
    IF DFx_CKind(c) = 1 THEN DFx_Kind$ = "number" ELSE DFx_Kind$ = "text"
END FUNCTION

' ---------------------------------------------------------------- frames inside

' A new frame without columns.
FUNCTION DFx_NewFrame& (rows AS LONG)
    DIM h AS LONG
    IF DFx_FHint < 1 THEN DFx_FHint = 1
    h = DFx_FHint
    DO WHILE h <= DFx_FTop
        IF DFx_FLive(h) = 0 THEN EXIT DO
        h = h + 1
    LOOP
    IF h > DFx_FTop THEN
        DFx_FTop = h
        IF h > DFx_FCap THEN
            DFx_FCap = h * 2 + 16
            REDIM _PRESERVE DFx_FLive(0 TO DFx_FCap) AS LONG
            REDIM _PRESERVE DFx_FRows(0 TO DFx_FCap) AS LONG
            REDIM _PRESERVE DFx_FCols(0 TO DFx_FCap) AS LONG
            REDIM _PRESERVE DFx_FNames(0 TO DFx_FCap) AS STRING
            REDIM _PRESERVE DFx_FColumns(0 TO DFx_FCap) AS STRING
            REDIM _PRESERVE DFx_FLabel(0 TO DFx_FCap) AS LONG
        END IF
    END IF
    DFx_FHint = h + 1
    DFx_FLive(h) = -1
    DFx_FRows(h) = rows
    DFx_FCols(h) = 0
    DFx_FNames(h) = ""
    DFx_FColumns(h) = ""
    DFx_FLabel(h) = 0
    DFx_NewFrame& = h
END FUNCTION

' Adds the column c, which the frame owns from now on.
SUB DFx_AddCol (f AS LONG, colName AS STRING, c AS LONG)
    DFx_FNames(f) = DFx_FNames(f) + MKL$(DFx_Id&(colName))
    DFx_FColumns(f) = DFx_FColumns(f) + MKL$(c)
    DFx_FCols(f) = DFx_FCols(f) + 1
END SUB

SUB DFx_DropFrame (f AS LONG)
    DIM i AS LONG
    IF f < 1 OR f > DFx_FTop THEN EXIT SUB
    IF DFx_FLive(f) = 0 THEN EXIT SUB
    FOR i = 0 TO DFx_FCols(f) - 1
        DFx_DropCol DFx_Col&(f, i)
        DFx_Unuse DFx_Item&(DFx_FNames(f), i)
    NEXT
    DFx_DropCol DFx_FLabel(f)
    DFx_FLive(f) = 0
    DFx_FNames(f) = ""
    DFx_FColumns(f) = ""
    IF f < DFx_FHint THEN DFx_FHint = f
END SUB

' The LONG with index i (from 0) in s, a text of MKL$ pieces (CVL(MID$()) takes a copy).
FUNCTION DFx_Item& (s AS STRING, i AS LONG)
    DIM p AS LONG
    p = i * 4 + 1
    DFx_Item& = ASC(s, p) + ASC(s, p + 1) * 256& + ASC(s, p + 2) * 65536 + ASC(s, p + 3) * 16777216
END FUNCTION

' The column with index i (from 0) of a frame, and its name.
FUNCTION DFx_Col& (f AS LONG, i AS LONG)
    DFx_Col& = DFx_Item&(DFx_FColumns(f), i)
END FUNCTION

FUNCTION DFx_ColTitle$ (f AS LONG, i AS LONG)
    DFx_ColTitle$ = DFx_S(DFx_Item&(DFx_FNames(f), i))
END FUNCTION

' The frame, when its column names are all different; else 0, the frame is dropped.
FUNCTION DFx_Checked& (f AS LONG)
    DIM i AS LONG, n AS LONG, id AS LONG
    DIM seen(0 TO DFx_STop) AS LONG
    n = DFx_FCols(f)
    FOR i = 0 TO n - 1
        id = DFx_Item&(DFx_FNames(f), i)
        IF seen(id) THEN
            DFx_Say "column name '" + DFx_S(id) + "' appears twice"
            DFx_DropFrame f
            EXIT FUNCTION
        END IF
        seen(id) = -1
    NEXT
    DFx_Checked& = f
END FUNCTION

' -1 when df is a frame.
FUNCTION DFx_Ok& (df AS LONG)
    IF df >= 1 AND df <= DFx_FTop THEN
        IF DFx_FLive(df) THEN DFx_Ok& = -1: EXIT FUNCTION
    END IF
    IF df <= 0 THEN
        DFx_Say "frame handle " + DFx_I$(df) + " is not a frame (the call that should have made it failed)"
    ELSE
        DFx_Say "frame handle " + DFx_I$(df) + " is not a frame (freed already?)"
    END IF
END FUNCTION

' The index of the column with exactly this name, or -1.
FUNCTION DFx_Look& (f AS LONG, colName AS STRING)
    DIM i AS LONG
    FOR i = 0 TO DFx_FCols(f) - 1
        IF DFx_S(DFx_Item&(DFx_FNames(f), i)) = colName THEN DFx_Look& = i: EXIT FUNCTION
    NEXT
    DFx_Look& = -1
END FUNCTION

FUNCTION DFx_AllNames$ (f AS LONG)
    DIM i AS LONG, s AS STRING
    FOR i = 0 TO DFx_FCols(f) - 1
        IF i THEN s = s + ", "
        s = s + DFx_ColTitle$(f, i)
    NEXT
    DFx_AllNames$ = s
END FUNCTION

FUNCTION DFx_NoColumn$ (f AS LONG, colName AS STRING)
    DFx_NoColumn$ = "no column '" + colName + "' (columns: " + DFx_AllNames$(f) + ")"
END FUNCTION

' Like DFx_Look&, and an error when there is none.
FUNCTION DFx_Find& (f AS LONG, colName AS STRING)
    DIM i AS LONG
    i = DFx_Look&(f, colName)
    IF i < 0 THEN DFx_Say DFx_NoColumn$(f, colName)
    DFx_Find& = i
END FUNCTION

' The column a program means by a name: the one with exactly that name (the CSV header
' "a, b" names its second column " b"), else the name without edge spaces.
FUNCTION DFx_Meant$ (f AS LONG, colName AS STRING)
    IF DFx_Look&(f, colName) >= 0 THEN DFx_Meant$ = colName ELSE DFx_Meant$ = DFx_Trim$(colName)
END FUNCTION

' The indexes of the listed columns (n of them; every column when all is set and the list
' is empty); 0 when one is missing.
FUNCTION DFx_Listed& (f AS LONG, item() AS STRING, n AS LONG, all AS LONG, idx() AS LONG)
    DIM i AS LONG
    IF n = 0 AND all <> 0 THEN
        n = DFx_FCols(f)
        REDIM idx(0 TO n) AS LONG
        FOR i = 0 TO n - 1: idx(i) = i: NEXT
    ELSE
        REDIM idx(0 TO n) AS LONG
        FOR i = 0 TO n - 1
            idx(i) = DFx_Find&(f, item(i))
            IF idx(i) < 0 THEN EXIT FUNCTION
        NEXT
    END IF
    DFx_Listed& = -1
END FUNCTION

' The rows ix() in that order, with their labels.
FUNCTION DFx_Rows& (f AS LONG, ix() AS LONG, n AS LONG)
    DIM h AS LONG, i AS LONG, same AS LONG, c AS LONG, m AS _MEM, o AS _OFFSET, x AS DOUBLE
    same = (n = DFx_FRows(f))
    IF same THEN
        FOR i = 0 TO n - 1
            IF ix(i) <> i THEN same = 0: EXIT FOR
        NEXT
    END IF
    h = DFx_NewFrame&(n)
    FOR i = 0 TO DFx_FCols(f) - 1
        c = DFx_Col&(f, i)
        IF same THEN c = DFx_Share&(c) ELSE c = DFx_Take&(c, ix(), n)
        DFx_AddCol h, DFx_ColTitle$(f, i), c
    NEXT
    c = DFx_FLabel(f)
    IF c THEN
        IF same THEN c = DFx_Share&(c) ELSE c = DFx_Take&(c, ix(), n)
    ELSEIF same = 0 THEN
        c = DFx_NewCol&(1, n)
        m = DFx_CData(c)
        o = m.OFFSET
        FOR i = 0 TO n - 1
            x = ix(i)
            _MEMPUT m, o + i * 8, x
        NEXT
    END IF
    DFx_FLabel(h) = c
    DFx_Rows& = h
END FUNCTION

' The rows first to last.
FUNCTION DFx_Slice& (f AS LONG, first AS LONG, last AS LONG)
    DIM i AS LONG, n AS LONG
    n = last - first + 1
    IF n < 0 THEN n = 0
    DIM ix(0 TO n) AS LONG
    FOR i = 0 TO n - 1: ix(i) = first + i: NEXT
    DFx_Slice& = DFx_Rows&(f, ix(), n)
END FUNCTION

' The same frame again (its columns are shared).
FUNCTION DFx_Clone& (f AS LONG)
    DIM h AS LONG, i AS LONG
    h = DFx_NewFrame&(DFx_FRows(f))
    FOR i = 0 TO DFx_FCols(f) - 1
        DFx_AddCol h, DFx_ColTitle$(f, i), DFx_Share&(DFx_Col&(f, i))
    NEXT
    IF DFx_FLabel(f) THEN DFx_FLabel(h) = DFx_Share&(DFx_FLabel(f))
    DFx_Clone& = h
END FUNCTION

' Puts c in the place of column i of a frame.
SUB DFx_SetCol (f AS LONG, i AS LONG, c AS LONG)
    DFx_DropCol DFx_Col&(f, i)
    DFx_FColumns(f) = LEFT$(DFx_FColumns(f), i * 4) + MKL$(c) + MID$(DFx_FColumns(f), i * 4 + 5)
END SUB

' A copy of the frame with c as the column of that name, new or in its old place.
FUNCTION DFx_WithCol& (f AS LONG, colName AS STRING, c AS LONG)
    DIM h AS LONG, i AS LONG
    IF colName = "" THEN
        DFx_Say "a column name cannot be empty"
        DFx_DropCol c
        EXIT FUNCTION
    END IF
    h = DFx_Clone&(f)
    i = DFx_Look&(h, colName)
    IF i < 0 THEN DFx_AddCol h, colName, c ELSE DFx_SetCol h, i, c
    DFx_WithCol& = h
END FUNCTION

FUNCTION DFx_LabelText$ (f AS LONG, r AS LONG)
    IF DFx_FLabel(f) THEN DFx_LabelText$ = DFx_CellText$(DFx_FLabel(f), r) ELSE DFx_LabelText$ = DFx_I$(r)
END FUNCTION

' ---------------------------------------------------------------- lists of names, UTF-8

' How many bytes the space character at byte i takes; 0 when there is none.
FUNCTION DFx_Space& (s AS STRING, i AS LONG)
    DIM c AS LONG
    c = ASC(s, i)
    IF c < 128 THEN
        IF c = 32 OR (c >= 9 AND c <= 13) THEN DFx_Space& = 1
        EXIT FUNCTION
    END IF
    SELECT CASE c
        CASE &HC2
            IF i < LEN(s) THEN
                c = ASC(s, i + 1)
                IF c = &H85 OR c = &HA0 THEN DFx_Space& = 2
            END IF
        CASE &HE1, &HE2, &HE3
            IF i + 1 < LEN(s) THEN
                c = c * 65536 + ASC(s, i + 1) * 256& + ASC(s, i + 2)
                IF c >= &HE28080& AND c <= &HE2808A& THEN DFx_Space& = 3
                IF c = &HE19A80& OR c = &HE280A8& OR c = &HE280A9& OR c = &HE280AF& OR c = &HE2819F& OR c = &HE38080& THEN DFx_Space& = 3
            END IF
    END SELECT
END FUNCTION

' Without the space characters at both ends.
FUNCTION DFx_Trim$ (s AS STRING)
    DIM a AS LONG, b AS LONG, k AS LONG, n AS LONG
    a = 1
    b = LEN(s)
    DO WHILE a <= b
        k = DFx_Space&(s, a)
        IF k = 0 THEN EXIT DO
        a = a + k
    LOOP
    DO WHILE b >= a
        n = 0
        IF ASC(s, b) < 128 THEN
            n = DFx_Space&(s, b)
        ELSE
            FOR k = 2 TO 3
                IF b - k + 1 >= a THEN
                    IF DFx_Space&(s, b - k + 1) = k THEN n = k
                END IF
            NEXT
        END IF
        IF n = 0 THEN EXIT DO
        b = b - n
    LOOP
    IF a = 1 AND b = LEN(s) THEN DFx_Trim$ = s ELSE DFx_Trim$ = MID$(s, a, b - a + 1)
END FUNCTION

' "a, b, c" as n items; a name with a comma or edge spaces is between backticks.
SUB DFx_Split (spec AS STRING, item() AS STRING, n AS LONG)
    DIM i AS LONG, c AS LONG, cur AS STRING, keep AS LONG, quoted AS LONG, k AS LONG
    n = 0
    REDIM item(0 TO 15) AS STRING
    i = 1
    DO
        IF i > LEN(spec) THEN c = -1 ELSE c = ASC(spec, i)
        IF c = -1 OR (c = 44 AND quoted = 0) THEN
            IF keep > 0 THEN
                IF n > UBOUND(item) THEN REDIM _PRESERVE item(0 TO n * 2) AS STRING
                item(n) = LEFT$(cur, keep)
                n = n + 1
            END IF
            IF c = -1 THEN EXIT DO
            cur = ""
            keep = 0
            i = i + 1
        ELSEIF c = 96 THEN
            quoted = NOT quoted
            i = i + 1
        ELSE
            k = 0
            IF quoted = 0 THEN k = DFx_Space&(spec, i)
            IF k = 0 THEN
                cur = cur + CHR$(c)
                keep = LEN(cur)
                i = i + 1
            ELSE
                IF LEN(cur) THEN cur = cur + MID$(spec, i, k)
                i = i + k
            END IF
        END IF
    LOOP
END SUB

' The first byte from position i on that is not UTF-8 (0: none); n is how many bytes
' there go together as one wrong character.
FUNCTION DFx_BadUtf8& (s AS STRING, i AS LONG, n AS LONG)
    DIM p AS LONG, c AS LONG, more AS LONG, lo AS LONG, hi AS LONG, k AS LONG
    p = i
    DO WHILE p <= LEN(s)
        c = ASC(s, p)
        lo = &H80: hi = &HBF
        SELECT CASE c
            CASE IS < &H80: more = 0
            CASE &HC2 TO &HDF: more = 1
            CASE &HE0: more = 2: lo = &HA0
            CASE &HED: more = 2: hi = &H9F
            CASE &HE1 TO &HEF: more = 2
            CASE &HF0: more = 3: lo = &H90
            CASE &HF1 TO &HF3: more = 3
            CASE &HF4: more = 3: hi = &H8F
            CASE ELSE: more = -1
        END SELECT
        IF more < 0 THEN n = 1: DFx_BadUtf8& = p: EXIT FUNCTION
        FOR k = 1 TO more
            c = 0
            IF p + k <= LEN(s) THEN c = ASC(s, p + k)
            IF c < lo OR c > hi THEN n = k: DFx_BadUtf8& = p: EXIT FUNCTION
            lo = &H80: hi = &HBF
        NEXT
        p = p + more + 1
    LOOP
END FUNCTION

' Text that goes into a frame: bytes that are not UTF-8 become U+FFFD.
FUNCTION DFx_Clean$ (s AS STRING)
    DIM p AS LONG, q AS LONG, n AS LONG, t AS STRING
    IF Utf8_IsValid&(s) THEN DFx_Clean$ = s: EXIT FUNCTION
    p = 1
    DO
        q = DFx_BadUtf8&(s, p, n)
        IF q = 0 THEN EXIT DO
        t = t + MID$(s, p, q - p) + CHR$(&HEF) + CHR$(&HBF) + CHR$(&HBD)
        p = q + n
    LOOP
    DFx_Clean$ = t + MID$(s, p)
END FUNCTION

' ---------------------------------------------------------------- numbers and text

' A DOUBLE above 0 as q * 2 ^ e.
SUB DFx_Parts (v AS DOUBLE, q AS _INTEGER64, e AS LONG)
    DIM x AS DOUBLE, m AS _MEM
    x = v
    m = _MEM(x)
    q = _MEMGET(m, m.OFFSET, _INTEGER64)
    e = q \ 4503599627370496
    q = q AND 4503599627370495
    IF e THEN q = q + 4503599627370496 ELSE e = 1
    e = e - 1075
END SUB

' The exact decimal digits of v > 0, without zeros at the ends: v is 0.d times 10 ^ p.
SUB DFx_Digits (v AS DOUBLE, d AS STRING, p AS LONG)
    DIM q AS _INTEGER64, e AS LONG
    DFx_Parts v, q, e
    DFx_Expand q, e, d, p
END SUB

' The same for the number in the middle between q * 2 ^ e and the next DOUBLE above it
' (side 1) or below it (side -1): what lies beyond reads as that other DOUBLE.
SUB DFx_Middle (q AS _INTEGER64, e AS LONG, side AS LONG, d AS STRING, p AS LONG)
    IF side < 0 AND q = 4503599627370496 AND e > -1074 THEN
        DFx_Expand q * 4 - 1, e - 2, d, p
    ELSE
        DFx_Expand q * 2 + side, e - 1, d, p
    END IF
END SUB

' The exact decimal digits of number * 2 ^ power.
SUB DFx_Expand (number AS _INTEGER64, power AS LONG, d AS STRING, p AS LONG)
    DIM q AS _INTEGER64, e AS LONG, k AS LONG, i AS LONG, n AS LONG
    DIM carry AS _INTEGER64, f AS _INTEGER64, twos AS LONG
    DIM w(0 TO 130) AS _INTEGER64
    q = number
    e = power
    DO WHILE e < 0 AND (q AND 1) = 0
        q = q \ 2
        e = e + 1
    LOOP
    ' q * 2 ^ e in groups of nine digits; for e < 0 it is q * 5 ^ -e / 10 ^ -e
    n = 0
    DO
        w(n) = q MOD 1000000000
        q = q \ 1000000000
        n = n + 1
    LOOP WHILE q
    twos = ABS(e)
    DO WHILE twos
        IF e > 0 THEN
            k = twos: IF k > 29 THEN k = 29
            f = 1
            FOR i = 1 TO k: f = f * 2: NEXT
        ELSE
            k = twos: IF k > 12 THEN k = 12
            f = 1
            FOR i = 1 TO k: f = f * 5: NEXT
        END IF
        twos = twos - k
        carry = 0
        FOR i = 0 TO n - 1
            carry = carry + w(i) * f
            w(i) = carry MOD 1000000000
            carry = carry \ 1000000000
        NEXT
        IF carry THEN w(n) = carry: n = n + 1
    LOOP
    IF DFx_Thousand = "" THEN
        FOR i = 1000 TO 1999: DFx_Thousand = DFx_Thousand + RIGHT$(STR$(i), 3): NEXT
    END IF
    d = DFx_I$(w(n - 1))
    FOR i = n - 2 TO 0 STEP -1
        k = w(i)
        d = d + MID$(DFx_Thousand, (k \ 1000000) * 3 + 1, 3) + MID$(DFx_Thousand, ((k \ 1000) MOD 1000) * 3 + 1, 3) + MID$(DFx_Thousand, (k MOD 1000) * 3 + 1, 3)
    NEXT
    p = LEN(d)
    IF e < 0 THEN p = p + e
    DFx_NoZeros d
END SUB

' -1, 0 or 1: whether 0.a * 10 ^ pa is below, equal to or above 0.b * 10 ^ pb (no zeros
' at the ends of the digits).
FUNCTION DFx_Against& (a AS STRING, pa AS LONG, b AS STRING, pb AS LONG)
    IF pa <> pb THEN
        IF pa < pb THEN DFx_Against& = -1 ELSE DFx_Against& = 1
    ELSEIF a < b THEN
        DFx_Against& = -1
    ELSEIF a > b THEN
        DFx_Against& = 1
    END IF
END FUNCTION

' The DOUBLE nearest to 0.d * 10 ^ p (of two equally near ones the even one). VAL alone can
' be one step off for a number close to the middle between two DOUBLEs.
FUNCTION DFx_Nearest# (d AS STRING, p AS LONG)
    DIM x AS DOUBLE, q AS _INTEGER64, e AS LONG, m AS STRING, pm AS LONG, c AS LONG, k AS LONG
    x = VAL("0." + d + "E" + DFx_I$(p))
    IF p > -330 AND p < 312 THEN
        IF x > 1.7976931348623157D+308 THEN x = 1.7976931348623157D+308
        DFx_Parts x, q, e
        FOR k = 1 TO -1 STEP -2
            IF k > 0 OR q > 0 THEN
                DFx_Middle q, e, k, m, pm
                c = DFx_Against&(d, p, m, pm) * k
                IF c > 0 OR (c = 0 AND (q AND 1) <> 0) THEN
                    ' the DOUBLE next to x is the next whole number in its bits
                    x = CVD(_MK$(_INTEGER64, _CV(_INTEGER64, MKD$(x)) + k))
                    EXIT FOR
                END IF
            END IF
        NEXT
    END IF
    DFx_Nearest# = x
END FUNCTION

' Takes the zeros at the end away.
SUB DFx_NoZeros (d AS STRING)
    DIM k AS LONG
    k = LEN(d)
    DO WHILE k > 0
        IF ASC(d, k) <> 48 THEN EXIT DO
        k = k - 1
    LOOP
    IF k < LEN(d) THEN d = LEFT$(d, k)
END SUB

' Rounds 0.d * 10 ^ p to its first n digits; a half goes to the even digit, or up when
' halfUp is set.
SUB DFx_Round (d AS STRING, p AS LONG, n AS LONG, halfUp AS LONG)
    DIM c AS LONG, k AS LONG, up AS LONG
    IF n >= LEN(d) THEN EXIT SUB
    IF n < 0 THEN d = "": EXIT SUB
    c = ASC(d, n + 1) - 48
    IF c > 5 OR (c = 5 AND LEN(d) > n + 1) THEN
        up = -1
    ELSEIF c = 5 AND n > 0 THEN
        up = (halfUp OR (ASC(d, n) AND 1))
    END IF
    d = LEFT$(d, n)
    IF up THEN
        k = n
        DO WHILE k > 0
            IF ASC(d, k) <> 57 THEN EXIT DO
            k = k - 1
        LOOP
        IF k = 0 THEN
            d = "1"
            p = p + 1
        ELSE
            d = LEFT$(d, k - 1) + CHR$(ASC(d, k) + 1)
        END IF
    ELSE
        DFx_NoZeros d
    END IF
END SUB

' 0.d * 10 ^ p without an exponent.
FUNCTION DFx_Place$ (d AS STRING, p AS LONG)
    IF d = "" THEN
        DFx_Place$ = "0"
    ELSEIF p <= 0 THEN
        DFx_Place$ = "0." + STRING$(-p, "0") + d
    ELSEIF p >= LEN(d) THEN
        DFx_Place$ = d + STRING$(p - LEN(d), "0")
    ELSE
        DFx_Place$ = LEFT$(d, p) + "." + MID$(d, p + 1)
    END IF
END FUNCTION

' "-" for a number below zero, and for the zero with a minus sign.
FUNCTION DFx_Sign$ (v AS DOUBLE)
    IF v < 0 THEN
        DFx_Sign$ = "-"
    ELSEIF v = 0 THEN
        IF ASC(MKD$(v), 8) >= 128 THEN DFx_Sign$ = "-"
    END IF
END FUNCTION

' The fewest digits that read back as v > 0 (of those, the nearest): 0.d * 10 ^ p.
' STR$ gives 16 digits; almost half of all numbers need 17.
SUB DFx_Shortest (v AS DOUBLE, d AS STRING, p AS LONG)
    DIM n AS LONG, all AS STRING, pAll AS LONG, k AS LONG, t AS STRING, q AS _INTEGER64, e AS LONG
    DIM low AS STRING, pLow AS LONG, high AS STRING, pHigh AS LONG, even AS LONG
    DFx_Parts v, q, e
    DFx_Expand q, e, all, pAll
    DFx_Middle q, e, -1, low, pLow
    DFx_Middle q, e, 1, high, pHigh
    ' the middle itself reads back as the even one of its two neighbours
    even = -((q AND 1) = 0)
    n = 15
    IF v < 2.3D-308 THEN n = 1
    FOR n = n TO 17
        d = all: p = pAll
        DFx_Round d, p, n, -1
        IF DFx_Against&(d, p, low, pLow) >= 1 - even AND DFx_Against&(d, p, high, pHigh) <= even - 1 THEN EXIT SUB
        ' below a power of two the numbers are closer together than above it: the
        ' next digit up can read back when the nearest does not
        t = LEFT$(all, n)
        IF p = pAll AND LEN(t) = n AND d <= t THEN
            k = n
            DO WHILE k > 1 AND ASC(t, k) = 57
                k = k - 1
            LOOP
            IF ASC(t, k) <> 57 THEN
                t = LEFT$(t, k - 1) + CHR$(ASC(t, k) + 1)
                IF DFx_Against&(t, p, high, pHigh) <= even - 1 THEN d = t: EXIT SUB
            END IF
        END IF
    NEXT
END SUB

' q / 10 ^ k with k decimals.
FUNCTION DFx_Point$ (q AS _INTEGER64, k AS LONG)
    DIM s AS STRING
    s = LTRIM$(STR$(q))
    IF LEN(s) <= k THEN s = STRING$(k + 1 - LEN(s), "0") + s
    DFx_Point$ = LEFT$(s, LEN(s) - k) + "." + RIGHT$(s, k)
END FUNCTION

' DFx_NumX * 10 ^ DFx_NumK (0 to 22) without any rounding: DFx_NumHi is the DOUBLE nearest
' to the product, DFx_NumLo is what it lacks. (Dekker's product: the halves of the two
' numbers multiply exactly.)
SUB DFx_Times ()
    DIM x AS DOUBLE, k AS LONG, xh AS DOUBLE, xl AS DOUBLE, t AS DOUBLE, u AS DOUBLE, h AS DOUBLE
    x = DFx_NumX
    k = DFx_NumK
    h = x * DFx_P10(k)
    t = x * 134217729#
    u = t - x
    xh = t - u
    xl = x - xh
    t = xh * DFx_PH(k) - h
    t = t + xh * DFx_PL(k)
    t = t + xl * DFx_PH(k)
    DFx_NumLo = t + xl * DFx_PL(k)
    DFx_NumHi = h
END SUB

' The fewest decimals that read back as a = DFx_NumX: a is DFx_NumQ / 10 ^ DFx_NumK, for a
' from 1E-27 to 1E15 that is not whole. 0 when that takes the long way (DFx_Shortest): a
' power of two, or a number too close to the middle between two texts to be sure.
FUNCTION DFx_Decimal& ()
    DIM a AS DOUBLE, q AS _INTEGER64, k AS LONG, x AS DOUBLE, j AS LONG, hi AS DOUBLE, lo AS DOUBLE, half AS DOUBLE, t AS DOUBLE, f AS DOUBLE
    DIM r AS LONG, small AS LONG
    IF DFx_P10(0) = 0 THEN DFx_Powers
    a = DFx_NumX
    IF a < 1D-27 OR a >= 1D15 THEN EXIT FUNCTION
    ' q / 10 ^ k is the DOUBLE next to that decimal; with at most 15 digits no other
    ' decimal as short reads back as a
    FOR j = 2 TO 14 STEP 4
        x = a * DFx_P10(j)
        IF x >= 1D15 THEN EXIT FOR
        x = INT(x + .5)
        IF x / DFx_P10(j) = a THEN
            q = x
            k = j
            GOTO shorten
        END IF
    NEXT
    ' the texts that read back as a are those less than half a step from it
    half = (a + a * 1.2D-16) - a
    half = half * .5
    IF a - half <> a AND a + half = a THEN EXIT FUNCTION
    ' a * 10 ^ k as hi + lo, with 17 digits before the point
    x = a
    lo = 0
    IF a < 1D-5 THEN
        DFx_NumK = 22
        DFx_Times
        x = DFx_NumHi
        lo = DFx_NumLo
        half = half * 1D22
        small = 22
    END IF
    j = 22
    IF x >= 1 THEN j = 16
    IF x >= 1000000 THEN j = 10
    DO WHILE x * DFx_P10(j) >= 1D17
        j = j - 1
    LOOP
    t = lo
    DFx_NumX = x
    DFx_NumK = j
    DFx_Times
    hi = DFx_NumHi
    lo = DFx_NumLo
    IF small THEN lo = lo + t * DFx_P10(j)
    half = half * DFx_P10(j)
    k = j + small
    ' (whole numbers only: a DOUBLE in the sum would make it one, and lose digits)
    r = INT(lo)
    q = hi
    q = q + r
    f = lo - r
    ' 15 digits, then 16, then 17
    r = q MOD 100
    IF r >= 50 THEN t = 100 - r - f ELSE t = r + f
    IF ABS(t - half) < 1D-7 THEN EXIT FUNCTION
    IF t < half THEN
        q = q \ 100
        IF r >= 50 THEN q = q + 1
        k = k - 2
        GOTO shorten
    END IF
    r = r MOD 10
    IF ABS(r + f - 5) < 1D-7 THEN EXIT FUNCTION
    IF r >= 5 THEN t = 10 - r - f ELSE t = r + f
    IF ABS(t - half) < 1D-7 THEN EXIT FUNCTION
    IF t < half THEN
        q = q \ 10
        IF r >= 5 THEN q = q + 1
        k = k - 1
        GOTO shorten
    END IF
    IF ABS(f - .5) < 1D-7 THEN EXIT FUNCTION
    IF f > .5# THEN q = q + 1
    shorten:
    DO WHILE k > 0
        IF q MOD 10 THEN EXIT DO
        q = q \ 10
        k = k - 1
    LOOP
    DFx_NumQ = q
    DFx_NumK = k
    DFx_Decimal& = -1
END FUNCTION

' DFx_NumQ * 10 ^ DFx_NumK as the nearest DOUBLE, in DFx_NumX; 0 when it is too close to
' the middle between two of them to be sure (DFx_Nearest#), or out of range.
FUNCTION DFx_Scaled& ()
    DIM m AS _INTEGER64, e AS LONG, x AS DOUBLE, hi AS DOUBLE, lo AS DOUBLE, h AS DOUBLE, l AS DOUBLE, n AS LONG, j AS LONG, q AS _INTEGER64
    IF DFx_P10(0) = 0 THEN DFx_Powers
    m = DFx_NumQ
    e = DFx_NumK
    IF e > 200 OR e < -200 THEN EXIT FUNCTION
    hi = m
    q = hi
    lo = m - q
    n = e
    DO WHILE n > 0
        j = n
        IF j > 22 THEN j = 22
        DFx_NumX = hi
        DFx_NumK = j
        DFx_Times
        h = DFx_NumHi
        l = DFx_NumLo
        l = l + lo * DFx_P10(j)
        hi = h + l
        lo = l - (hi - h)
        n = n - j
    LOOP
    DO WHILE n < 0
        j = -n
        IF j > 22 THEN j = 22
        x = hi / DFx_P10(j)
        DFx_NumX = x
        DFx_NumK = j
        DFx_Times
        h = DFx_NumHi
        l = DFx_NumLo
        l = ((hi - h) - l + lo) / DFx_P10(j)
        hi = x + l
        lo = l - (hi - x)
        n = n + j
    LOOP
    DFx_NumX = hi
    h = hi * 1D-28
    l = lo + h
    IF hi + l <> hi THEN EXIT FUNCTION
    l = lo - h
    IF hi + l = hi THEN DFx_Scaled& = -1
END FUNCTION

' A finite number without an exponent: the shortest text that reads back as it.
FUNCTION DFx_Plain$ (v AS DOUBLE)
    DIM a AS DOUBLE, d AS STRING, p AS LONG
    a = ABS(v)
    DFx_NumX = a
    IF a < 1D15 AND a = INT(a) THEN
        d = DFx_I$(a)
    ELSEIF DFx_Decimal& THEN
        d = DFx_Point$(DFx_NumQ, DFx_NumK)
    ELSE
        DFx_Shortest a, d, p
        d = DFx_Place$(d, p)
    END IF
    DFx_Plain$ = DFx_Sign$(v) + d
END FUNCTION

SUB DFx_Powers ()
    DIM k AS LONG, x AS DOUBLE, y AS DOUBLE
    DFx_P10(0) = 1
    FOR k = 1 TO 22: DFx_P10(k) = DFx_P10(k - 1) * 10: NEXT
    FOR k = 0 TO 22
        x = DFx_P10(k) * 134217729#
        y = x - DFx_P10(k)
        DFx_PH(k) = x - y
        DFx_PL(k) = DFx_P10(k) - DFx_PH(k)
    NEXT
END SUB

' A number in the text of DF_Values$: every value reads back as the same number.
FUNCTION DFx_Value$ (v AS DOUBLE)
    IF v <> v THEN
        DFx_Value$ = "NaN"
    ELSEIF ABS(v) > 1.7976931348623157D+308 THEN
        IF v > 0 THEN DFx_Value$ = "inf" ELSE DFx_Value$ = "-inf"
    ELSE
        DFx_Value$ = DFx_Plain$(v)
    END IF
END FUNCTION

' A number as a CSV file has it: whole numbers without ".0", missing is "", very large
' and very small numbers with an exponent (1e300).
FUNCTION DFx_Csv$ (v AS DOUBLE)
    DIM a AS DOUBLE, d AS STRING, p AS LONG, q AS _INTEGER64
    IF v <> v THEN EXIT FUNCTION
    a = ABS(v)
    IF a < 1D15 THEN
        IF v = INT(v) THEN q = v: DFx_Csv$ = LTRIM$(STR$(q)): EXIT FUNCTION
        IF a >= 1D-5 THEN DFx_Csv$ = DFx_Plain$(v): EXIT FUNCTION
    ELSEIF a < 1D16 OR a > 1.7976931348623157D+308 THEN
        DFx_Csv$ = DFx_Value$(v)
        EXIT FUNCTION
    END IF
    DFx_NumX = a
    IF DFx_Decimal& THEN
        d = LTRIM$(STR$(DFx_NumQ))
        p = LEN(d) - DFx_NumK
    ELSE
        DFx_Shortest a, d, p
    END IF
    IF LEN(d) > 1 THEN d = LEFT$(d, 1) + "." + MID$(d, 2)
    IF v < 0 THEN d = "-" + d
    DFx_Csv$ = d + "e" + DFx_I$(p - 1)
END FUNCTION

' a * 10 ^ k (below 1E18) as the nearest whole number, of two equally near ones the even one.
FUNCTION DFx_Whole&& (a AS DOUBLE, k AS LONG)
    DIM hi AS DOUBLE, lo AS DOUBLE, f AS DOUBLE, t AS DOUBLE, q AS _INTEGER64, n AS LONG
    DFx_NumX = a
    DFx_NumK = k
    DFx_Times
    hi = DFx_NumHi
    lo = DFx_NumLo
    t = INT(hi)
    q = t
    f = hi - t
    IF f = 0 THEN
        ' only lo has a fraction (it can be below 0)
        n = INT(lo)
        q = q + n
        f = lo - n
        lo = 0
    END IF
    ' .5# and not .5: beside a SINGLE the other side becomes one too
    IF f > .5# THEN
        q = q + 1
    ELSEIF f = .5# THEN
        IF lo > 0 OR (lo = 0 AND (q AND 1) <> 0) THEN q = q + 1
    END IF
    DFx_Whole&& = q
END FUNCTION

' A finite number with a fixed count of decimals.
FUNCTION DFx_Fixed$ (v AS DOUBLE, decimals AS LONG)
    DIM d AS STRING, p AS LONG, s AS STRING, k AS LONG
    IF DFx_P10(0) = 0 THEN DFx_Powers
    IF decimals > 0 THEN
        IF ABS(v) * DFx_P10(decimals) < 1D17 THEN
            DFx_Fixed$ = DFx_Sign$(v) + DFx_Point$(DFx_Whole&&(ABS(v), decimals), decimals)
            EXIT FUNCTION
        END IF
    END IF
    IF v <> 0 THEN
        DFx_Digits ABS(v), d, p
        DFx_Round d, p, p + decimals, 0
    END IF
    s = DFx_Place$(d, p)
    IF decimals > 0 THEN
        k = INSTR(s, ".")
        IF k = 0 THEN s = s + ".": k = LEN(s)
        s = s + STRING$(decimals - (LEN(s) - k), "0")
    END IF
    DFx_Fixed$ = DFx_Sign$(v) + s
END FUNCTION

' 1.234500e-07.
FUNCTION DFx_Sci$ (v AS DOUBLE)
    DIM d AS STRING, p AS LONG, e AS STRING
    p = 1
    IF v <> 0 THEN
        DFx_Digits ABS(v), d, p
        DFx_Round d, p, 7, 0
    END IF
    d = d + STRING$(7 - LEN(d), "0")
    e = DFx_I$(ABS(p - 1))
    IF LEN(e) < 2 THEN e = "0" + e
    IF p < 1 THEN e = "-" + e ELSE e = "+" + e
    DFx_Sci$ = DFx_Sign$(v) + LEFT$(d, 1) + "." + MID$(d, 2) + "e" + e
END FUNCTION

' Reads the number in the bytes a to b of s: 12, -3.5, 1e5, .5, inf, -inf, with spaces
' around it. 0 when it is not one. (VAL reads "12abc" as 12, and is slower.)
FUNCTION DFx_Parse& (s AS STRING, a AS LONG, b AS LONG, v AS DOUBLE)
    DIM i AS LONG, z AS LONG, c AS LONG, k AS LONG, neg AS LONG, m AS _INTEGER64, nd AS LONG
    DIM anyDigit AS LONG, ex AS LONG, e AS LONG, eNeg AS LONG, first AS LONG, x AS DOUBLE, t AS STRING
    i = a
    z = b
    DO WHILE i <= z
        c = ASC(s, i)
        IF c > 32 AND c < 128 THEN EXIT DO
        k = DFx_Space&(s, i)
        IF k = 0 THEN EXIT FUNCTION
        i = i + k
    LOOP
    IF i > z THEN EXIT FUNCTION
    c = ASC(s, z)
    IF c <= 32 OR c >= 128 THEN
        t = DFx_Trim$(MID$(s, i, z - i + 1))
        ' no space at the end, so it ends in a letter
        IF LEN(t) = z - i + 1 THEN EXIT FUNCTION
        DFx_Parse& = DFx_Parse&(t, 1, LEN(t), v)
        EXIT FUNCTION
    END IF
    c = ASC(s, i)
    IF c = 45 THEN
        neg = -1: i = i + 1
    ELSEIF c = 43 THEN
        i = i + 1
    END IF
    first = i
    DO WHILE i <= z
        c = ASC(s, i) - 48
        IF c < 0 OR c > 9 THEN EXIT DO
        anyDigit = -1
        IF nd OR c THEN
            nd = nd + 1
            IF nd <= 18 THEN m = m * 10 + c ELSE ex = ex + 1
        END IF
        i = i + 1
    LOOP
    IF i <= z THEN
        IF ASC(s, i) = 46 THEN
            i = i + 1
            DO WHILE i <= z
                c = ASC(s, i) - 48
                IF c < 0 OR c > 9 THEN EXIT DO
                anyDigit = -1
                IF nd OR c THEN nd = nd + 1
                IF nd <= 18 THEN m = m * 10 + c: ex = ex - 1
                i = i + 1
            LOOP
        END IF
    END IF
    IF anyDigit = 0 THEN
        t = LCASE$(MID$(s, first, z - first + 1))
        IF t = "inf" OR t = "infinity" THEN
            v = CVD(STRING$(6, 0) + CHR$(240) + CHR$(127))
        ELSEIF t = "nan" AND first > a THEN
            ' only with a sign: "nan" alone is a missing value, not a number
            IF ASC(s, first - 1) <> 45 AND ASC(s, first - 1) <> 43 THEN EXIT FUNCTION
            v = DFx_NaN#
        ELSE
            EXIT FUNCTION
        END IF
        IF neg THEN v = -v
        DFx_Parse& = -1
        EXIT FUNCTION
    END IF
    k = i
    IF i <= z THEN
        IF (ASC(s, i) OR 32) <> 101 THEN EXIT FUNCTION
        i = i + 1
        IF i > z THEN EXIT FUNCTION
        c = ASC(s, i)
        IF c = 45 THEN
            eNeg = -1: i = i + 1
        ELSEIF c = 43 THEN
            i = i + 1
        END IF
        IF i > z THEN EXIT FUNCTION
        DO WHILE i <= z
            c = ASC(s, i) - 48
            IF c < 0 OR c > 9 THEN EXIT FUNCTION
            IF e < 100000 THEN e = e * 10 + c
            i = i + 1
        LOOP
        IF eNeg THEN e = -e
    END IF
    IF m = 0 THEN
        x = 0
    ELSEIF nd <= 18 AND m <= 9007199254740992 AND ex + e >= -22 AND ex + e <= 22 THEN
        ' both numbers are exact, so the result is the nearest DOUBLE
        IF DFx_P10(0) = 0 THEN DFx_Powers
        x = m
        IF ex + e < 0 THEN x = x / DFx_P10(-(ex + e)) ELSE x = x * DFx_P10(ex + e)
    ELSE
        k = k - first
        DFx_NumQ = m
        DFx_NumK = ex + e
        IF nd <= 18 THEN IF DFx_Scaled& THEN k = 0
        IF k THEN x = DFx_Written#(MID$(s, first, k), e) ELSE x = DFx_NumX
    END IF
    IF neg THEN x = -x
    v = x
    DFx_Parse& = -1
END FUNCTION

' The number written as digits with or without a dot, times 10 ^ e.
FUNCTION DFx_Written# (s AS STRING, e AS LONG)
    DIM d AS STRING, dot AS LONG, i AS LONG
    dot = INSTR(s, ".")
    IF dot THEN d = LEFT$(s, dot - 1) + MID$(s, dot + 1) ELSE d = s: dot = LEN(s) + 1
    i = 1
    DO WHILE ASC(d, i) = 48
        i = i + 1
    LOOP
    IF i > 1 THEN d = MID$(d, i)
    DFx_NoZeros d
    DFx_Written# = DFx_Nearest#(d, dot - i + e)
END FUNCTION

' s as the bytes DFx_B(1) and on, for DFx_ReadNumber& (DFx_NoBytes when done).
SUB DFx_Bytes (s AS STRING)
    DIM m AS _MEM
    REDIM DFx_B(0 TO LEN(s) + 1) AS _UNSIGNED _BYTE
    IF LEN(s) THEN
        m = _MEM(DFx_B())
        _MEMPUT m, m.OFFSET + 1, s
    END IF
END SUB

SUB DFx_NoBytes ()
    REDIM DFx_B(0 TO 0) AS _UNSIGNED _BYTE
    DFx_BCap = 0
    DFx_BN = 0
END SUB

' Reads the number in DFx_B(a) to DFx_B(z) into DFx_NumX. 0 when it is none, or one that
' takes DFx_Parse&: with spaces, inf, more than 18 digits or close to the middle between
' two DOUBLEs.
FUNCTION DFx_ReadNumber& (a AS LONG, z AS LONG)
    DIM i AS LONG, last AS LONG, c AS LONG, neg AS LONG, m AS _INTEGER64, nd AS LONG, anyDigit AS LONG
    DIM ex AS LONG, e AS LONG, eNeg AS LONG, x AS DOUBLE
    i = a
    last = z
    c = DFx_B(i)
    IF c = 45 OR c = 43 THEN neg = (c = 45): i = i + 1
    DO WHILE i <= last
        c = DFx_B(i) - 48
        IF c < 0 OR c > 9 THEN EXIT DO
        anyDigit = -1
        m = m * 10 + c
        IF m THEN nd = nd + 1: IF nd > 18 THEN EXIT FUNCTION
        i = i + 1
    LOOP
    IF i <= last THEN
        IF DFx_B(i) = 46 THEN
            i = i + 1
            DO WHILE i <= last
                c = DFx_B(i) - 48
                IF c < 0 OR c > 9 THEN EXIT DO
                anyDigit = -1
                m = m * 10 + c
                IF m THEN nd = nd + 1: IF nd > 18 THEN EXIT FUNCTION
                ex = ex - 1
                i = i + 1
            LOOP
        END IF
    END IF
    IF anyDigit = 0 THEN EXIT FUNCTION
    IF i <= last THEN
        IF DFx_B(i) <> 101 AND DFx_B(i) <> 69 THEN EXIT FUNCTION
        i = i + 1
        IF i > last THEN EXIT FUNCTION
        c = DFx_B(i)
        IF c = 45 OR c = 43 THEN eNeg = (c = 45): i = i + 1
        IF i > last THEN EXIT FUNCTION
        DO WHILE i <= last
            c = DFx_B(i) - 48
            IF c < 0 OR c > 9 THEN EXIT FUNCTION
            IF e < 100000 THEN e = e * 10 + c
            i = i + 1
        LOOP
        IF eNeg THEN ex = ex - e ELSE ex = ex + e
    END IF
    IF m = 0 THEN
        x = 0
    ELSEIF m <= 9007199254740992 AND ex >= -22 AND ex <= 22 THEN
        ' both numbers are exact, so the result is the nearest DOUBLE
        IF DFx_P10(0) = 0 THEN DFx_Powers
        x = m
        IF ex < 0 THEN x = x / DFx_P10(-ex) ELSE x = x * DFx_P10(ex)
    ELSE
        DFx_NumQ = m
        DFx_NumK = ex
        IF DFx_Scaled& = 0 THEN EXIT FUNCTION
        x = DFx_NumX
    END IF
    IF neg THEN x = -x
    DFx_NumX = x
    DFx_ReadNumber& = -1
END FUNCTION

' DFx_Parse& of a whole text.
FUNCTION DFx_Number& (s AS STRING, v AS DOUBLE)
    DFx_Number& = DFx_Parse&(s, 1, LEN(s), v)
END FUNCTION

' ---------------------------------------------------------------- CSV text

' The delimiter a program names: "" is a comma, "tab" a tab, else one character; "" when
' it is none of these.
FUNCTION DFx_Delimiter$ (spec AS STRING)
    DIM s AS STRING
    s = spec
    DO WHILE LEN(s) > 0 AND (LEFT$(s, 1) = CHR$(34) OR LEFT$(s, 1) = "'")
        s = MID$(s, 2)
    LOOP
    DO WHILE LEN(s) > 0 AND (RIGHT$(s, 1) = CHR$(34) OR RIGHT$(s, 1) = "'")
        s = LEFT$(s, LEN(s) - 1)
    LOOP
    IF s = "" THEN s = ","
    IF s = "tab" OR s = "\t" THEN s = CHR$(9)
    IF Utf8_Len&(s) = 1 THEN
        DFx_Delimiter$ = s
    ELSE
        DFx_Say "the delimiter must be one character (or " + CHR$(34) + "tab" + CHR$(34) + "), not '" + s + "'"
    END IF
END FUNCTION

' 0 and an error when the bytes of a CSV file are not UTF-8: the letters would be lost.
' where$ goes before the message.
FUNCTION DFx_IsText& (s AS STRING, where AS STRING)
    DIM p AS LONG, n AS LONG, k AS LONG, i AS LONG
    IF LEFT$(s, 2) = CHR$(255) + CHR$(254) OR LEFT$(s, 2) = CHR$(254) + CHR$(255) THEN
        DFx_Say where + "the CSV text is UTF-16, not UTF-8 (save it as " + CHR$(34) + "CSV UTF-8" + CHR$(34) + ")"
        EXIT FUNCTION
    END IF
    IF Utf8_IsValid&(s) = 0 THEN
        p = DFx_BadUtf8&(s, 1, n)
        k = 1
        FOR i = 1 TO p - 1
            IF ASC(s, i) = 10 THEN k = k + 1
        NEXT
        DFx_Say where + "the CSV text is not UTF-8 (line " + DFx_I$(k) + "); it may be in a Windows code page such as Windows-874 (save it as " + CHR$(34) + "CSV UTF-8" + CHR$(34) + ")"
        EXIT FUNCTION
    END IF
    DFx_IsText& = -1
END FUNCTION

' Finds the fields of CSV text (RFC 4180: quoted fields, doubled quotes, line breaks inside
' quotes); blank lines are skipped. Row r has the fields DFx_Qrow(r) to DFx_Qrow(r + 1) - 1.
' Returns the number of rows, or -1.
FUNCTION DFx_Fields& (s AS STRING, delim AS STRING)
    DIM n AS LONG, p AS LONG, dc AS LONG, dn AS LONG, c AS LONG, kind AS LONG, a AS LONG, b AS LONG
    DIM e AS LONG, x AS STRING, quote AS STRING, extra AS LONG, nf AS LONG, nr AS LONG, cap AS LONG
    DIM capR AS LONG, touched AS LONG, more AS LONG, atEnd AS LONG, tail AS LONG
    quote = CHR$(34)
    n = LEN(s)
    dc = ASC(delim)
    dn = LEN(delim)
    cap = n \ 6 + 64
    capR = n \ 40 + 64
    REDIM DFx_Qa(0 TO cap) AS LONG
    REDIM DFx_Qb(0 TO cap) AS LONG
    REDIM DFx_Qk(0 TO cap) AS LONG
    REDIM DFx_Qx(0 TO 15) AS STRING
    REDIM DFx_Qrow(0 TO capR) AS LONG
    p = 1
    IF LEFT$(s, 3) = CHR$(&HEF) + CHR$(&HBB) + CHR$(&HBF) THEN p = 4
    DO WHILE p <= n OR more
        more = 0
        kind = 0
        a = p
        b = p - 1
        IF p <= n THEN
            IF ASC(s, p) = 34 THEN
                x = ""
                kind = 1
                p = p + 1
                a = p
                DO
                    e = INSTR(p, s, quote)
                    IF e = 0 THEN
                        DFx_Say "the CSV text ends inside a quoted field (a quote is not closed)"
                        DFx_Fields& = -1
                        EXIT FUNCTION
                    END IF
                    IF e = n THEN EXIT DO
                    IF ASC(s, e + 1) <> 34 THEN EXIT DO
                    kind = 2
                    x = x + MID$(s, p, e - p + 1)
                    p = e + 2
                LOOP
                IF kind = 2 THEN x = x + MID$(s, p, e - p)
                b = e - 1
                p = e + 1
                touched = -1
            END IF
        END IF
        ' the rest up to a delimiter or a line end; a quote in it is a letter as any other
        tail = p
        atEnd = -1
        DO WHILE p <= n
            c = ASC(s, p)
            IF c = dc THEN
                IF dn = 1 THEN atEnd = 0: EXIT DO
                IF MID$(s, p, dn) = delim THEN atEnd = 0: EXIT DO
            END IF
            IF c = 10 OR c = 13 THEN EXIT DO
            p = p + 1
        LOOP
        IF kind = 0 THEN
            b = p - 1
        ELSEIF p > tail THEN
            IF kind = 1 THEN x = MID$(s, a, b - a + 1): kind = 2
            x = x + MID$(s, tail, p - tail)
        END IF
        IF atEnd = 0 THEN touched = -1: more = -1
        IF touched OR b >= a THEN
            IF nf >= cap THEN
                cap = cap * 2
                REDIM _PRESERVE DFx_Qa(0 TO cap) AS LONG
                REDIM _PRESERVE DFx_Qb(0 TO cap) AS LONG
                REDIM _PRESERVE DFx_Qk(0 TO cap) AS LONG
            END IF
            IF kind = 2 THEN
                IF extra > UBOUND(DFx_Qx) THEN REDIM _PRESERVE DFx_Qx(0 TO extra * 2) AS STRING
                DFx_Qx(extra) = x
                a = extra
                b = LEN(x)
                extra = extra + 1
            END IF
            DFx_Qa(nf) = a
            DFx_Qb(nf) = b
            DFx_Qk(nf) = kind
            nf = nf + 1
        END IF
        IF atEnd THEN
            IF touched OR nf > DFx_Qrow(nr) THEN
                nr = nr + 1
                IF nr > capR THEN
                    capR = capR * 2
                    REDIM _PRESERVE DFx_Qrow(0 TO capR) AS LONG
                END IF
                DFx_Qrow(nr) = nf
            END IF
            touched = 0
            IF p < n THEN
                IF c = 13 THEN IF ASC(s, p + 1) = 10 THEN p = p + 1
            END IF
            p = p + 1
        ELSE
            p = p + dn
        END IF
    LOOP
    DFx_Fields& = nr
END FUNCTION

' Field i of the text DFx_Fields& has read.
FUNCTION DFx_Field$ (s AS STRING, i AS LONG)
    IF DFx_Qk(i) = 2 THEN
        DFx_Field$ = DFx_Qx(DFx_Qa(i))
    ELSEIF DFx_Qb(i) >= DFx_Qa(i) THEN
        DFx_Field$ = MID$(s, DFx_Qa(i), DFx_Qb(i) - DFx_Qa(i) + 1)
    END IF
END FUNCTION

' The texts that mean "no value" in a data file (the list of pandas).
FUNCTION DFx_NoValue& (s AS STRING)
    SELECT CASE s
        CASE "", "NA", "NaN", "nan", "null", "NULL", "N/A", "n/a", "#N/A", "#NA", "#N/A N/A", "<NA>", "None", "-NaN", "-nan", "1.#IND", "-1.#IND", "1.#QNAN", "-1.#QNAN"
            DFx_NoValue& = -1
    END SELECT
END FUNCTION

' -1 for a whole number a DOUBLE would change (an id such as 1234567890123456789):
' neither its exact value nor the text it is written back as is the number in the file.
FUNCTION DFx_LosesDigits& (s AS STRING, v AS DOUBLE)
    DIM t AS STRING, i AS LONG, d AS STRING, p AS LONG
    t = DFx_Trim$(s)
    DO WHILE LEFT$(t, 1) = "+" OR LEFT$(t, 1) = "-"
        t = MID$(t, 2)
    LOOP
    IF LEN(t) <= 15 OR v = 0 THEN EXIT FUNCTION
    FOR i = 1 TO LEN(t)
        IF ASC(t, i) < 48 OR ASC(t, i) > 57 THEN EXIT FUNCTION
    NEXT
    IF ABS(v) > 1.7976931348623157D+308 THEN DFx_LosesDigits& = -1: EXIT FUNCTION
    i = 1
    DO WHILE ASC(t, i) = 48: i = i + 1: LOOP
    t = MID$(t, i)
    DFx_Digits ABS(v), d, p
    IF DFx_Place$(d, p) = t THEN EXIT FUNCTION
    IF DFx_Plain$(ABS(v)) = t THEN EXIT FUNCTION
    DFx_LosesDigits& = -1
END FUNCTION

' A frame from CSV text. Columns in which every value is a number (or missing) become
' number columns, the others text; a column with a whole number that a number column
' cannot hold exactly stays text. With sheet <> 0 the text comes from the cells of a
' spreadsheet, where a quoted field is a text cell: it stays text, whatever it looks like;
' only beside numbers does N/A still mean missing.
FUNCTION DFx_ReadText& (s AS STRING, delim AS STRING, header AS LONG, sheet AS LONG)
    DIM nr AS LONG, first AS LONG, rows AS LONG, cols AS LONG, r AS LONG, j AS LONG, i AS LONG, k AS LONG
    DIM f AS LONG, c AS LONG, m AS _MEM, o AS _OFFSET, v AS DOUBLE, ok AS LONG, anyValue AS LONG
    DIM anyText AS LONG, isText AS LONG, t AS STRING, id AS LONG, nan AS DOUBLE
    DIM h AS _INTEGER64, a AS LONG, b AS LONG, p AS LONG
    nr = DFx_Fields&(s, delim)
    IF nr < 0 THEN EXIT FUNCTION
    IF nr = 0 THEN DFx_Say "the CSV text is empty": EXIT FUNCTION
    nan = DFx_NaN#
    FOR r = 0 TO nr - 1
        IF DFx_Qrow(r + 1) - DFx_Qrow(r) > cols THEN cols = DFx_Qrow(r + 1) - DFx_Qrow(r)
    NEXT
    IF header THEN
        first = 1
        k = DFx_Qrow(1)
        FOR r = 1 TO nr - 1
            i = DFx_Qrow(r + 1) - DFx_Qrow(r)
            IF i > k THEN
                DFx_Say "data row " + DFx_I$(r) + " has " + DFx_I$(i) + " fields but the header has " + DFx_I$(k)
                EXIT FUNCTION
            END IF
        NEXT
        cols = k
    END IF
    rows = nr - first
    DIM nm(0 TO cols) AS STRING
    FOR j = 0 TO cols - 1
        IF header THEN
            nm(j) = DFx_Field$(s, j)
            IF nm(j) = "" THEN nm(j) = "Unnamed: " + DFx_I$(j)
        ELSE
            nm(j) = "col" + DFx_I$(j)
        END IF
    NEXT
    IF header THEN DFx_Unlike nm(), cols
    f = DFx_NewFrame&(rows)
    DFx_Bytes s
    DIM x(0 TO rows) AS DOUBLE
    FOR j = 0 TO cols - 1
        ok = -1: anyValue = 0: anyText = 0
        FOR r = 0 TO rows - 1
            i = DFx_Qrow(first + r) + j
            v = nan
            IF i < DFx_Qrow(first + r + 1) THEN
                k = DFx_Qk(i)
                isText = (sheet <> 0 AND k > 0)
                IF k = 2 THEN
                    t = DFx_Qx(DFx_Qa(i))
                    IF isText THEN
                        IF t <> "" THEN anyText = -1: ok = DFx_NoValue&(t)
                    ELSEIF DFx_NoValue&(t) = 0 THEN
                        ok = DFx_Number&(t, v)
                        IF ok <> 0 AND sheet = 0 THEN IF DFx_LosesDigits&(t, v) THEN ok = 0
                        anyValue = -1
                    END IF
                ELSEIF DFx_Qb(i) >= DFx_Qa(i) THEN
                    IF isText THEN
                        anyText = -1
                        ok = 0
                        IF DFx_Qb(i) - DFx_Qa(i) < 8 THEN ok = DFx_NoValue&(DFx_Field$(s, i))
                    ELSEIF DFx_ReadNumber&(DFx_Qa(i), DFx_Qb(i)) THEN
                        v = DFx_NumX
                        anyValue = -1
                        IF sheet = 0 AND DFx_Qb(i) - DFx_Qa(i) >= 15 THEN
                            ' (only a text of nothing but digits can lose some)
                            IF v = INT(v) THEN IF DFx_LosesDigits&(DFx_Field$(s, i), v) THEN ok = 0
                        END IF
                    ELSEIF DFx_Parse&(s, DFx_Qa(i), DFx_Qb(i), v) THEN
                        IF v <> v THEN
                            IF DFx_NoValue&(DFx_Field$(s, i)) = 0 THEN anyValue = -1
                        ELSE
                            anyValue = -1
                        END IF
                        IF sheet = 0 AND DFx_Qb(i) - DFx_Qa(i) >= 15 THEN
                            IF DFx_LosesDigits&(DFx_Field$(s, i), v) THEN ok = 0
                        END IF
                    ELSE
                        ok = 0
                        IF DFx_Qb(i) - DFx_Qa(i) < 8 THEN ok = DFx_NoValue&(DFx_Field$(s, i))
                        v = nan
                    END IF
                END IF
                IF ok = 0 THEN EXIT FOR
            END IF
            x(r) = v
        NEXT
        IF anyText <> 0 AND anyValue = 0 THEN ok = 0
        IF ok THEN
            c = DFx_NumCol&(x(), rows)
        ELSE
            c = DFx_NewCol&(2, rows)
            m = DFx_CData(c)
            o = m.OFFSET
            FOR r = 0 TO rows - 1
                i = DFx_Qrow(first + r) + j
                id = 0
                IF i < DFx_Qrow(first + r + 1) THEN
                    a = DFx_Qa(i)
                    b = DFx_Qb(i)
                    IF DFx_Qk(i) < 2 AND b >= a AND DFx_SCap > 0 THEN
                        ' the number of a text that is there already (see DFx_Id&); the
                        ' texts of DFx_NoValue& start with one of these letters
                        SELECT CASE DFx_B(a)
                            CASE 78, 110, 35, 60, 45, 49
                            CASE ELSE
                                h = 0
                                FOR k = a TO b
                                    h = (h * 33 + DFx_B(k)) AND 67108863
                                NEXT
                                id = DFx_Bucket(h AND DFx_BucketMask)
                                DO WHILE id
                                    IF DFx_SHash(id) = h THEN
                                        IF LEN(DFx_S(id)) = b - a + 1 THEN
                                            p = 1
                                            DO WHILE p <= b - a + 1
                                                IF ASC(DFx_S(id), p) <> DFx_B(a + p - 1) THEN EXIT DO
                                                p = p + 1
                                            LOOP
                                            IF p > b - a + 1 THEN EXIT DO
                                        END IF
                                    END IF
                                    id = DFx_SNext(id)
                                LOOP
                        END SELECT
                    END IF
                    IF id THEN DFx_SRefs(id) = DFx_SRefs(id) + 1: t = "" ELSE t = DFx_Field$(s, i)
                    IF t <> "" THEN
                        IF sheet <> 0 AND DFx_Qk(i) > 0 THEN
                            id = DFx_Id&(t)
                        ELSEIF LEN(t) > 8 THEN
                            id = DFx_Id&(t)
                        ELSEIF DFx_NoValue&(t) = 0 THEN
                            id = DFx_Id&(t)
                        END IF
                    END IF
                END IF
                _MEMPUT m, o + r * 4, id
            NEXT
        END IF
        DFx_AddCol f, nm(j), c
    NEXT
    REDIM DFx_Qa(0 TO 0) AS LONG
    REDIM DFx_Qb(0 TO 0) AS LONG
    REDIM DFx_Qk(0 TO 0) AS LONG
    REDIM DFx_Qx(0 TO 0) AS STRING
    REDIM DFx_Qrow(0 TO 0) AS LONG
    DFx_NoBytes
    DFx_ReadText& = DFx_Checked&(f)
END FUNCTION

' Repeated names get .1, .2 at the end, like pandas.
SUB DFx_Unlike (nm() AS STRING, n AS LONG)
    DIM i AS LONG, j AS LONG, k AS LONG, t AS STRING, again AS LONG
    FOR i = 1 TO n - 1
        again = 0
        FOR j = 0 TO i - 1
            IF nm(j) = nm(i) THEN again = -1: EXIT FOR
        NEXT
        IF again THEN
            k = 0
            DO
                k = k + 1
                t = nm(i) + "." + DFx_I$(k)
                FOR j = 0 TO n - 1
                    IF nm(j) = t THEN EXIT FOR
                NEXT
            LOOP WHILE j < n
            nm(i) = t
        END IF
    NEXT
END SUB

' A cell of CSV text, between quotes when it needs them.
FUNCTION DFx_Quoted$ (s AS STRING, delim AS STRING)
    DIM t AS STRING, k AS LONG, q AS STRING, need AS LONG, p AS LONG
    q = CHR$(34)
    k = INSTR(s, q)
    need = (k > 0)
    IF need = 0 THEN need = (INSTR(s, delim) > 0)
    IF need = 0 THEN need = (INSTR(s, CHR$(10)) > 0)
    IF need = 0 THEN need = (INSTR(s, CHR$(13)) > 0)
    IF need = 0 AND LEN(s) > 0 THEN need = (ASC(s, 1) = 32 OR ASC(s, LEN(s)) = 32)
    IF need = 0 THEN DFx_Quoted$ = s: EXIT FUNCTION
    p = 1
    t = q
    DO WHILE k
        t = t + MID$(s, p, k - p + 1) + q
        p = k + 1
        k = INSTR(p, s, q)
    LOOP
    DFx_Quoted$ = t + MID$(s, p) + q
END FUNCTION

' The text in DFx_B() has room for n bytes more.
SUB DFx_Room (n AS LONG)
    IF DFx_BN + n > DFx_BCap THEN
        DFx_BCap = DFx_BN + n + DFx_BCap + 4096
        REDIM _PRESERVE DFx_B(0 TO DFx_BCap) AS _UNSIGNED _BYTE
    END IF
END SUB

SUB DFx_PutText (s AS STRING)
    DIM i AS LONG
    DFx_Room LEN(s)
    FOR i = 1 TO LEN(s)
        DFx_B(DFx_BN) = ASC(s, i)
        DFx_BN = DFx_BN + 1
    NEXT
END SUB

' Writes a number as DFx_Csv$ does, or as DFx_Value$ when csv is 0;
' there must be room for 80 bytes. 0 when it needs those functions (0, missing, very
' large and very small numbers).
FUNCTION DFx_PutNumber& (v AS DOUBLE, csv AS LONG)
    DIM a AS DOUBLE, q AS _INTEGER64, r AS _INTEGER64, k AS LONG, n AS LONG, i AS LONG
    a = ABS(v)
    ' (a missing number fails every comparison)
    IF a > 0 AND a < 1D15 THEN n = 1 ELSE EXIT FUNCTION
    IF a = INT(a) THEN
        q = a
    ELSE
        IF csv <> 0 AND a < 1D-5 THEN EXIT FUNCTION
        DFx_NumX = a
        IF DFx_Decimal& = 0 THEN EXIT FUNCTION
        q = DFx_NumQ
        k = DFx_NumK
    END IF
    IF v < 0 THEN DFx_B(DFx_BN) = 45: DFx_BN = DFx_BN + 1
    ' the digits, from the last one back
    r = q \ 10
    DO WHILE r
        n = n + 1
        r = r \ 10
    LOOP
    IF n <= k THEN n = k + 1
    IF k THEN n = n + 1
    i = DFx_BN + n
    DO WHILE i > DFx_BN
        i = i - 1
        r = q \ 10
        DFx_B(i) = 48 + q - r * 10
        q = r
        k = k - 1
        IF k = 0 THEN i = i - 1: DFx_B(i) = 46
    LOOP
    DFx_BN = DFx_BN + n
    DFx_PutNumber& = -1
END FUNCTION

' The text in DFx_B(), which is empty then.
FUNCTION DFx_Taken$ ()
    DIM s AS STRING, m AS _MEM
    IF DFx_BN > 0 THEN
        s = SPACE$(DFx_BN)
        m = _MEM(DFx_B())
        _MEMGET m, m.OFFSET, s
        DFx_Taken$ = s
    END IF
    DFx_BN = 0
    DFx_BCap = 0
    REDIM DFx_B(0 TO 0) AS _UNSIGNED _BYTE
END FUNCTION

' The frame as CSV text with a header row. Missing values are empty fields; "" in a frame
' of one column, where a reader would skip an empty line.
FUNCTION DFx_WriteText$ (f AS LONG, delim AS STRING)
    DIM r AS LONG, j AS LONG, n AS LONG, id AS LONG, v AS DOUBLE, s AS STRING
    DIM first AS LONG, more AS LONG, i AS LONG, a AS LONG, at AS LONG
    n = DFx_FCols(f)
    DIM c(0 TO n) AS LONG, numeric(0 TO n) AS LONG
    first = ASC(delim)
    more = LEN(delim)
    FOR j = 0 TO n - 1
        c(j) = DFx_Col&(f, j)
        numeric(j) = (DFx_CKind(c(j)) = 1)
        IF j THEN DFx_PutText delim
        DFx_PutText DFx_Quoted$(DFx_ColTitle$(f, j), delim)
    NEXT
    DFx_PutText CHR$(10)
    FOR r = 0 TO DFx_FRows(f) - 1
        FOR j = 0 TO n - 1
            IF DFx_BN + 90 > DFx_BCap THEN DFx_Room 90
            IF j THEN
                DFx_B(DFx_BN) = first
                DFx_BN = DFx_BN + 1
                FOR i = 2 TO more
                    DFx_B(DFx_BN) = ASC(delim, i)
                    DFx_BN = DFx_BN + 1
                NEXT
            END IF
            IF numeric(j) THEN
                v = DFx_NumAt#(c(j), r)
                IF v = v THEN
                    IF DFx_PutNumber&(v, -1) = 0 THEN DFx_PutText DFx_Csv$(v)
                ELSEIF n = 1 THEN
                    DFx_PutText CHR$(34) + CHR$(34)
                END IF
            ELSE
                id = DFx_IdAt&(c(j), r)
                IF id THEN
                    ' as it is, unless a byte turns up that may need quotes
                    s = DFx_S(id)
                    IF DFx_BN + LEN(s) > DFx_BCap THEN DFx_Room LEN(s)
                    at = DFx_BN
                    FOR i = 1 TO LEN(s)
                        a = ASC(s, i)
                        IF a = first OR a = 34 OR a = 10 OR a = 13 OR (a = 32 AND (i = 1 OR i = LEN(s))) THEN
                            DFx_BN = at
                            DFx_PutText DFx_Quoted$(s, delim)
                            EXIT FOR
                        END IF
                        DFx_B(DFx_BN) = a
                        DFx_BN = DFx_BN + 1
                    NEXT
                ELSEIF n = 1 THEN
                    DFx_PutText CHR$(34) + CHR$(34)
                END IF
            END IF
        NEXT
        IF DFx_BN = DFx_BCap THEN DFx_Room 1
        DFx_B(DFx_BN) = 10
        DFx_BN = DFx_BN + 1
    NEXT
    DFx_WriteText$ = DFx_Taken$
END FUNCTION

' ---------------------------------------------------------------- the printed table

' The numbers of a column as text, for the rows ix(): the same count of decimals for all
' (at most 6, as few as show every value), whole numbers without decimals.
SUB DFx_ShowNumbers (c AS LONG, ix() AS LONG, n AS LONG, cell() AS STRING, start AS LONG)
    DIM i AS LONG, v AS DOUBLE, a AS DOUBLE, anyMissing AS LONG, odd AS LONG, whole AS LONG
    DIM decimals AS LONG, d AS STRING, p AS LONG, s AS STRING, q AS _INTEGER64, k AS LONG
    whole = -1
    FOR i = 0 TO n - 1
        v = DFx_NumAt#(c, ix(i))
        IF v <> v THEN
            anyMissing = -1
        ELSEIF ABS(v) <= 1.7976931348623157D+308 THEN
            a = ABS(v)
            IF a <> 0 AND (a < 1D-5 OR a >= 1D16) THEN odd = -1
            IF a <> INT(a) THEN whole = 0
        END IF
    NEXT
    IF odd = 0 AND whole = 0 THEN
        FOR i = 0 TO n - 1
            a = ABS(DFx_NumAt#(c, ix(i)))
            IF DFx_P10(0) = 0 THEN DFx_Powers
            IF a < 1D11 THEN
                q = DFx_Whole&&(a, 6)
                k = 6
                DO WHILE k > decimals
                    IF q MOD 10 THEN EXIT DO
                    q = q \ 10
                    k = k - 1
                LOOP
                IF k > decimals THEN decimals = k
            ELSEIF a < 1D16 THEN
                DFx_Digits a, d, p
                DFx_Round d, p, p + 6, 0
                IF d <> "" AND LEN(d) - p > decimals THEN decimals = LEN(d) - p
            END IF
        NEXT
    END IF
    FOR i = 0 TO n - 1
        v = DFx_NumAt#(c, ix(i))
        IF v <> v THEN
            s = "NaN"
        ELSEIF ABS(v) > 1.7976931348623157D+308 THEN
            IF v > 0 THEN s = "inf" ELSE s = "-inf"
        ELSEIF odd THEN
            s = DFx_Sci$(v)
        ELSEIF whole THEN
            s = DFx_Sign$(v) + DFx_I$(ABS(v))
            IF anyMissing THEN s = s + ".0"
        ELSE
            a = ABS(v)
            IF a > 0 AND a < 1D11 THEN
                ' (DFx_Fixed$ without its calls)
                q = DFx_Whole&&(a, decimals)
                s = LTRIM$(STR$(q))
                IF decimals > 0 THEN
                    k = LEN(s) - decimals
                    IF k < 1 THEN s = STRING$(1 - k, "0") + s: k = 1
                    s = LEFT$(s, k) + "." + MID$(s, k + 1)
                END IF
                IF v < 0 THEN s = "-" + s
            ELSE
                s = DFx_Fixed$(v, decimals)
            END IF
        END IF
        cell(start + i) = s
    NEXT
END SUB

' The table as text, the way pandas prints one: more than maxRows rows (when maxRows > 0)
' show the first and the last half with "..." between and the size below.
FUNCTION DFx_Table$ (f AS LONG, maxRows AS LONG)
    DIM rows AS LONG, cols AS LONG, cut AS LONG, n AS LONG, head AS LONG, i AS LONG, j AS LONG
    DIM t AS STRING, w AS LONG, id AS LONG, s AS STRING, wl AS LONG, c AS LONG, k AS LONG
    rows = DFx_FRows(f)
    cols = DFx_FCols(f)
    IF rows = 0 OR cols = 0 THEN
        DFx_Table$ = "Empty DataFrame" + CHR$(10) + "Columns: [" + DFx_AllNames$(f) + "]" + CHR$(10) + "Index: []"
        EXIT FUNCTION
    END IF
    n = rows
    head = rows
    IF maxRows > 0 AND rows > maxRows THEN cut = -1: n = maxRows: head = (maxRows + 1) \ 2
    DIM ix(0 TO n) AS LONG, labels(0 TO n) AS STRING, lsize(0 TO n) AS LONG, wide(0 TO cols) AS LONG
    DIM cell(0 TO CDBL(n) * cols) AS STRING, size(0 TO CDBL(n) * cols) AS LONG
    FOR i = 0 TO n - 1
        IF i < head THEN ix(i) = i ELSE ix(i) = rows - n + i
        IF DFx_FLabel(f) THEN
            labels(i) = DFx_LabelText$(f, ix(i))
            lsize(i) = Utf8_Len&(labels(i))
        ELSE
            labels(i) = LTRIM$(STR$(ix(i)))
            lsize(i) = LEN(labels(i))
        END IF
        IF lsize(i) > wl THEN wl = lsize(i)
    NEXT
    IF cut THEN IF wl < 2 THEN wl = 2
    ' formatted from the shown rows only, so a hidden value cannot change the decimals
    t = SPACE$(wl)
    FOR j = 0 TO cols - 1
        c = DFx_Col&(f, j)
        IF DFx_CKind(c) = 1 THEN
            DFx_ShowNumbers c, ix(), n, cell(), j * n
        ELSE
            FOR i = 0 TO n - 1
                id = DFx_IdAt&(c, ix(i))
                IF id THEN cell(j * n + i) = DFx_S(id) ELSE cell(j * n + i) = "NaN"
            NEXT
        END IF
        w = 0
        IF cut THEN w = 3
        FOR i = 0 TO n - 1
            ' the characters: all bytes but the ones that continue a character
            size(j * n + i) = LEN(cell(j * n + i))
            IF DFx_CKind(c) = 2 THEN
                FOR k = 1 TO LEN(cell(j * n + i))
                    IF (ASC(cell(j * n + i), k) AND 192) = 128 THEN size(j * n + i) = size(j * n + i) - 1
                NEXT
            END IF
            IF size(j * n + i) > w THEN w = size(j * n + i)
        NEXT
        ' pandas gives every value a leading space and joins columns with one space; the
        ' header of a number column gets that leading space too, that of a text column not
        s = DFx_ColTitle$(f, j)
        i = Utf8_Len&(s)
        IF DFx_CKind(c) = 1 THEN
            IF i > w THEN w = i
            w = w + 2
        ELSE
            w = w + 2
            IF i + 1 > w THEN w = i + 1
        END IF
        wide(j) = w
        t = t + SPACE$(w - i) + s
    NEXT
    DFx_PutText t
    FOR i = 0 TO n - 1
        IF cut <> 0 AND i = head THEN
            t = CHR$(10) + ".." + SPACE$(wl - 2)
            FOR j = 0 TO cols - 1: t = t + SPACE$(wide(j) - 3) + "...": NEXT
            DFx_PutText t
        END IF
        ' a line: the label with spaces behind it, each value with spaces before it
        s = CHR$(10) + labels(i)
        w = 0
        FOR j = 0 TO cols
            IF j > 0 THEN
                s = cell((j - 1) * n + i)
                w = w + wide(j - 1) - size((j - 1) * n + i)
            END IF
            IF DFx_BN + w + LEN(s) > DFx_BCap THEN DFx_Room w + LEN(s)
            FOR k = 1 TO w
                DFx_B(DFx_BN) = 32
                DFx_BN = DFx_BN + 1
            NEXT
            FOR k = 1 TO LEN(s)
                DFx_B(DFx_BN) = ASC(s, k)
                DFx_BN = DFx_BN + 1
            NEXT
            IF j = 0 THEN w = wl - lsize(i) ELSE w = 0
        NEXT
    NEXT
    t = DFx_Taken$
    IF cut THEN
        IF head = n THEN
            t = t + CHR$(10) + ".." + SPACE$(wl - 2)
            FOR j = 0 TO cols - 1: t = t + SPACE$(wide(j) - 3) + "...": NEXT
        END IF
        t = t + CHR$(10) + CHR$(10) + "[" + DFx_I$(rows) + " rows x " + DFx_I$(cols) + " columns]"
    END IF
    DFx_Table$ = t
END FUNCTION

' ---------------------------------------------------------------- sorting and groups

' Sorts the row numbers ix() by k() (one value for each row of the frame), from small to
' large or, with desc, from large to small. Missing values come last; equal rows keep
' their order.
SUB DFx_SortBy (ix() AS LONG, n AS LONG, k() AS DOUBLE, desc AS LONG)
    DIM i AS LONG, r AS LONG, v AS DOUBLE, present AS LONG, gone AS LONG
    DIM a(0 TO n) AS DOUBLE, p(0 TO n) AS LONG, b(0 TO n) AS DOUBLE, q(0 TO n) AS LONG
    FOR i = 0 TO n - 1
        r = ix(i)
        v = k(r)
        IF v = v THEN
            IF desc THEN a(present) = -v ELSE a(present) = v
            p(present) = r
            present = present + 1
        ELSE
            q(gone) = r
            gone = gone + 1
        END IF
    NEXT
    FOR i = 0 TO gone - 1: ix(present + i) = q(i): NEXT
    DFx_MergeSort a(), p(), b(), q(), present
    FOR i = 0 TO present - 1: ix(i) = p(i): NEXT
END SUB

' Sorts a() with the numbers p() that belong to it (stable); b() and q() are room to work.
SUB DFx_MergeSort (a() AS DOUBLE, p() AS LONG, b() AS DOUBLE, q() AS LONG, n AS LONG)
    DIM w AS LONG, lo AS LONG, m AS LONG, hi AS LONG, i AS LONG, j AS LONG, k AS LONG
    DIM v AS DOUBLE, r AS LONG
    ' runs of 8 by insertion
    FOR lo = 0 TO n - 1 STEP 8
        hi = lo + 7
        IF hi > n - 1 THEN hi = n - 1
        FOR i = lo + 1 TO hi
            v = a(i)
            r = p(i)
            j = i - 1
            DO WHILE j >= lo
                IF a(j) <= v THEN EXIT DO
                a(j + 1) = a(j)
                p(j + 1) = p(j)
                j = j - 1
            LOOP
            a(j + 1) = v
            p(j + 1) = r
        NEXT
    NEXT
    w = 8
    DO WHILE w < n
        lo = 0
        DO WHILE n - lo > w
            m = lo + w
            IF n - m > w THEN hi = m + w ELSE hi = n
            IF a(m - 1) > a(m) THEN
                ' the left run goes aside, then both are merged in place
                FOR i = lo TO m - 1
                    b(i) = a(i)
                    q(i) = p(i)
                NEXT
                i = lo
                j = m
                k = lo
                DO WHILE i < m
                    IF j < hi THEN
                        IF a(j) < b(i) THEN
                            a(k) = a(j)
                            p(k) = p(j)
                            j = j + 1
                        ELSE
                            a(k) = b(i)
                            p(k) = q(i)
                            i = i + 1
                        END IF
                    ELSE
                        a(k) = b(i)
                        p(k) = q(i)
                        i = i + 1
                    END IF
                    k = k + 1
                LOOP
            END IF
            lo = hi
        LOOP
        IF w > 1000000000 THEN EXIT DO
        w = w * 2
    LOOP
END SUB

' Sorts the numbers of texts by the texts (byte by byte); room() is space to work.
SUB DFx_SortTexts (t() AS LONG, room() AS LONG, n AS LONG)
    DIM w AS LONG, lo AS LONG, m AS LONG, hi AS LONG, i AS LONG, j AS LONG, k AS LONG
    w = 1
    DO WHILE w < n
        lo = 0
        DO WHILE n - lo > w
            m = lo + w
            IF n - m > w THEN hi = m + w ELSE hi = n
            IF DFx_S(t(m)) < DFx_S(t(m - 1)) THEN
                FOR i = lo TO m - 1: room(i) = t(i): NEXT
                i = lo
                j = m
                k = lo
                DO WHILE i < m
                    IF j >= hi THEN
                        t(k) = room(i): i = i + 1
                    ELSEIF DFx_S(t(j)) < DFx_S(room(i)) THEN
                        t(k) = t(j): j = j + 1
                    ELSE
                        t(k) = room(i): i = i + 1
                    END IF
                    k = k + 1
                LOOP
            END IF
            lo = hi
        LOOP
        IF w > 1000000000 THEN EXIT DO
        w = w * 2
    LOOP
END SUB

' A value for each row that sorts as the column does: the number, or the place of the
' text among the texts of the column; NaN when missing.
SUB DFx_Keys (c AS LONG, k() AS DOUBLE)
    DIM r AS LONG, id AS LONG, n AS LONG
    IF DFx_CKind(c) = 1 THEN DFx_Gather c, k(), 0: EXIT SUB
    DIM place(0 TO DFx_STop) AS LONG
    DIM t(0 TO DFx_CRows(c)) AS LONG, room(0 TO DFx_CRows(c)) AS LONG
    FOR r = 0 TO DFx_CRows(c) - 1
        id = DFx_IdAt&(c, r)
        IF id THEN
            IF place(id) = 0 THEN place(id) = -1: t(n) = id: n = n + 1
        END IF
    NEXT
    DFx_SortTexts t(), room(), n
    FOR r = 0 TO n - 1: place(t(r)) = r + 1: NEXT
    FOR r = 0 TO DFx_CRows(c) - 1
        id = DFx_IdAt&(c, r)
        IF id THEN k(r) = place(id) ELSE k(r) = DFx_NaN#
    NEXT
END SUB

' The values of a column from x(start) on, a text as its number; NaN when missing.
SUB DFx_Gather (c AS LONG, x() AS DOUBLE, start AS LONG)
    DIM m AS _MEM, r AS LONG, id AS LONG, nan AS DOUBLE
    IF DFx_CRows(c) = 0 THEN EXIT SUB
    IF DFx_CKind(c) = 1 THEN
        m = _MEM(x())
        _MEMCOPY DFx_CData(c), DFx_CData(c).OFFSET, DFx_CRows(c) * 8&& TO m, m.OFFSET + start * 8&&
    ELSE
        nan = DFx_NaN#
        FOR r = 0 TO DFx_CRows(c) - 1
            id = DFx_IdAt&(c, r)
            IF id THEN x(start + r) = id ELSE x(start + r) = nan
        NEXT
    END IF
END SUB

' Numbers the different values of x(): g(r) is 0, 1, 2, ... in order of appearance, -1 for
' a missing value. kinds is how many there are.
SUB DFx_Kinds (x() AS DOUBLE, n AS LONG, g() AS LONG, kinds AS LONG)
    DIM mask AS LONG, r AS LONG, v AS DOUBLE, m AS _MEM, o AS _OFFSET, q AS _INTEGER64
    DIM a AS _INTEGER64, b AS _INTEGER64, h AS LONG, c AS LONG
    kinds = 0
    mask = 15
    DO WHILE mask < n AND mask < 1073741823
        mask = mask * 2 + 1
    LOOP
    IF mask < 1073741823 THEN mask = mask * 2 + 1
    DIM slot(0 TO mask) AS LONG, seen(0 TO n) AS DOUBLE
    m = _MEM(v)
    o = m.OFFSET
    FOR r = 0 TO n - 1
        v = x(r)
        IF v <> v THEN
            g(r) = -1
        ELSE
            IF v = 0 THEN v = 0
            q = _MEMGET(m, o, _INTEGER64)
            a = ((q AND 4294967295) * 1103515245) \ 65536
            b = (((q \ 4294967296) AND 4294967295) * 1103515245) \ 65536
            h = (a XOR b) AND mask
            DO
                c = slot(h)
                IF c = 0 THEN
                    seen(kinds) = v
                    kinds = kinds + 1
                    slot(h) = kinds
                    g(r) = kinds - 1
                    EXIT DO
                END IF
                IF seen(c - 1) = v THEN g(r) = c - 1: EXIT DO
                h = (h + 1) AND mask
            LOOP
        END IF
    NEXT
END SUB

' Numbers the rows by the values of nk columns together, over the frames fa and fb (0: only
' fa), whose rows follow those of fa. A row with a missing value gets -1, or with
' keepMissing counts missing as one more value.
SUB DFx_RowKinds (fa AS LONG, ia() AS LONG, fb AS LONG, ib() AS LONG, nk AS LONG, keepMissing AS LONG, g() AS LONG, kinds AS LONG)
    DIM na AS LONG, n AS LONG, r AS LONG, k AS LONG, one AS LONG, nan AS DOUBLE
    na = DFx_FRows(fa)
    n = na
    IF fb THEN n = n + DFx_FRows(fb)
    DIM x(0 TO n) AS DOUBLE, h(0 TO n) AS LONG
    nan = DFx_NaN#
    kinds = 1
    FOR r = 0 TO n - 1: g(r) = 0: NEXT
    FOR k = 0 TO nk - 1
        DFx_Gather DFx_Col&(fa, ia(k)), x(), 0
        IF fb THEN DFx_Gather DFx_Col&(fb, ib(k)), x(), na
        IF k = 0 THEN
            DFx_Kinds x(), n, g(), kinds
            IF keepMissing THEN
                FOR r = 0 TO n - 1
                    IF g(r) < 0 THEN g(r) = kinds
                NEXT
                kinds = kinds + 1
            END IF
        ELSE
            DFx_Kinds x(), n, h(), one
            FOR r = 0 TO n - 1
                IF h(r) < 0 AND keepMissing <> 0 THEN h(r) = one
                IF g(r) < 0 OR h(r) < 0 THEN x(r) = nan ELSE x(r) = CDBL(g(r)) * (one + 1) + h(r)
            NEXT
            DFx_Kinds x(), n, g(), kinds
        END IF
    NEXT
    IF n = 0 THEN kinds = 0
END SUB

' The different values of a column as texts in order of appearance; missing is left out.
SUB DFx_Different (c AS LONG, item() AS STRING, n AS LONG)
    DIM r AS LONG, rows AS LONG
    rows = DFx_CRows(c)
    DIM x(0 TO rows) AS DOUBLE, g(0 TO rows) AS LONG
    DFx_Gather c, x(), 0
    DFx_Kinds x(), rows, g(), n
    REDIM item(0 TO n) AS STRING
    n = 0
    FOR r = 0 TO rows - 1
        IF g(r) = n THEN item(n) = DFx_CellText$(c, r): n = n + 1
    NEXT
END SUB

FUNCTION DFx_Join$ (item() AS STRING, n AS LONG)
    DIM i AS LONG, s AS STRING
    FOR i = 0 TO n - 1
        IF i THEN s = s + CHR$(10)
        s = s + item(i)
    NEXT
    DFx_Join$ = s
END FUNCTION

' The rows of a frame sorted by nk columns.
SUB DFx_Order (f AS LONG, idx() AS LONG, desc() AS LONG, nk AS LONG, ix() AS LONG)
    DIM n AS LONG, i AS LONG
    n = DFx_FRows(f)
    DIM k(0 TO n) AS DOUBLE
    FOR i = 0 TO n - 1: ix(i) = i: NEXT
    ' the sort keeps equal rows in order, so the last key goes first
    FOR i = nk - 1 TO 0 STEP -1
        DFx_Keys DFx_Col&(f, idx(i)), k()
        DFx_SortBy ix(), n, k(), desc(i)
    NEXT
END SUB

' Moves the numbers s(lo) to s(hi) so that s(k) is the one sorting would put there, none
' before it is larger and none after it smaller.
SUB DFx_Select (s() AS DOUBLE, first AS LONG, last AS LONG, k AS LONG)
    DIM lo AS LONG, hi AS LONG, i AS LONG, j AS LONG, a AS DOUBLE, b AS DOUBLE, p AS DOUBLE, dice AS _INTEGER64
    lo = first
    hi = last
    dice = 12345
    DO WHILE lo < hi
        ' the middle one of three numbers from anywhere
        dice = (dice * 1103515245 + 12345) AND 2147483647
        a = s(lo + (dice \ 65536) MOD (hi - lo + 1))
        dice = (dice * 1103515245 + 12345) AND 2147483647
        b = s(lo + (dice \ 65536) MOD (hi - lo + 1))
        p = s((lo + hi) \ 2)
        IF a > b THEN SWAP a, b
        IF p < a THEN p = a
        IF p > b THEN p = b
        i = lo
        j = hi
        DO
            DO WHILE s(i) < p
                i = i + 1
            LOOP
            DO WHILE s(j) > p
                j = j - 1
            LOOP
            IF i <= j THEN
                a = s(i)
                s(i) = s(j)
                s(j) = a
                i = i + 1
                j = j - 1
            END IF
        LOOP WHILE i <= j
        IF k <= j THEN
            hi = j
        ELSEIF k >= i THEN
            lo = i
        ELSE
            EXIT DO
        END IF
    LOOP
END SUB

' The value at the part q (0 to 1) of the n > 0 numbers from s(start) on, between two of
' them in proportion. Changes their order.
FUNCTION DFx_Percentile# (s() AS DOUBLE, start AS LONG, n AS LONG, q AS DOUBLE)
    DIM p AS DOUBLE, lo AS LONG, i AS LONG, a AS DOUBLE, b AS DOUBLE
    p = (n - 1) * q
    lo = INT(p)
    DFx_Select s(), start, start + n - 1, start + lo
    a = s(start + lo)
    b = a
    IF p > lo THEN
        b = s(start + lo + 1)
        FOR i = start + lo + 2 TO start + n - 1
            IF s(i) < b THEN b = s(i)
        NEXT
    END IF
    DFx_Percentile# = a + (b - a) * (p - lo)
END FUNCTION

' The numbers of a column that are not missing.
SUB DFx_Present (c AS LONG, s() AS DOUBLE, n AS LONG)
    DIM r AS LONG, v AS DOUBLE
    REDIM s(0 TO DFx_CRows(c)) AS DOUBLE
    DFx_Gather c, s(), 0
    n = 0
    FOR r = 0 TO DFx_CRows(c) - 1
        v = s(r)
        IF v = v THEN s(n) = v: n = n + 1
    NEXT
END SUB

FUNCTION DFx_Mean# (s() AS DOUBLE, n AS LONG)
    DIM i AS LONG, t AS DOUBLE
    IF n = 0 THEN DFx_Mean# = DFx_NaN#: EXIT FUNCTION
    FOR i = 0 TO n - 1: t = t + s(i): NEXT
    DFx_Mean# = t / n
END FUNCTION

' The value that occurs most in a column (the smallest when several tie), as a row that
' has it; -1 when every value is missing.
FUNCTION DFx_ModeRow& (c AS LONG)
    DIM rows AS LONG, r AS LONG, kinds AS LONG, best AS LONG, k AS LONG, less AS LONG
    rows = DFx_CRows(c)
    DIM x(0 TO rows) AS DOUBLE, g(0 TO rows) AS LONG
    DFx_Gather c, x(), 0
    DFx_Kinds x(), rows, g(), kinds
    DIM count(0 TO kinds) AS LONG, first(0 TO kinds) AS LONG
    FOR r = 0 TO rows - 1
        k = g(r)
        IF k >= 0 THEN
            IF count(k) = 0 THEN first(k) = r
            count(k) = count(k) + 1
        END IF
    NEXT
    best = -1
    FOR k = 0 TO kinds - 1
        IF best < 0 THEN
            best = k
        ELSEIF count(k) > count(best) THEN
            best = k
        ELSEIF count(k) = count(best) THEN
            IF DFx_CKind(c) = 1 THEN
                less = (x(first(k)) < x(first(best)))
            ELSE
                less = (DFx_S(x(first(k))) < DFx_S(x(first(best))))
            END IF
            IF less THEN best = k
        END IF
    NEXT
    IF best >= 0 THEN best = first(best)
    DFx_ModeRow& = best
END FUNCTION

' The number of the function in a "column:function"; 0 when there is none of that name.
FUNCTION DFx_AggNumber& (s AS STRING)
    SELECT CASE LCASE$(s)
        CASE "sum": DFx_AggNumber& = 1
        CASE "mean", "avg": DFx_AggNumber& = 2
        CASE "std": DFx_AggNumber& = 3
        CASE "median": DFx_AggNumber& = 4
        CASE "count": DFx_AggNumber& = 5
        CASE "size": DFx_AggNumber& = 6
        CASE "min": DFx_AggNumber& = 7
        CASE "max": DFx_AggNumber& = 8
        CASE "first": DFx_AggNumber& = 9
        CASE "nunique": DFx_AggNumber& = 10
    END SELECT
END FUNCTION

FUNCTION DFx_AggName$ (fn AS LONG)
    SELECT CASE fn
        CASE 1: DFx_AggName$ = "sum"
        CASE 2: DFx_AggName$ = "mean"
        CASE 3: DFx_AggName$ = "std"
        CASE 4: DFx_AggName$ = "median"
        CASE 5: DFx_AggName$ = "count"
        CASE 6: DFx_AggName$ = "size"
        CASE 7: DFx_AggName$ = "min"
        CASE 8: DFx_AggName$ = "max"
        CASE 9: DFx_AggName$ = "first"
        CASE 10: DFx_AggName$ = "nunique"
    END SELECT
END FUNCTION

' "price:sum, qty:mean as avg_qty" as columns, functions and result names; 0 on a mistake.
FUNCTION DFx_Aggs& (spec AS STRING, colName() AS STRING, fn() AS LONG, title() AS STRING, n AS LONG)
    DIM i AS LONG, k AS LONG, t AS STRING, body AS STRING, nick AS STRING
    REDIM item(0 TO 0) AS STRING
    DFx_Split spec, item(), n
    REDIM colName(0 TO n) AS STRING
    REDIM fn(0 TO n) AS LONG
    REDIM title(0 TO n) AS STRING
    FOR i = 0 TO n - 1
        body = item(i)
        nick = ""
        k = INSTR(LCASE$(body), " as ")
        IF k THEN
            nick = DFx_Trim$(MID$(body, k + 4))
            body = DFx_Trim$(LEFT$(body, k - 1))
        END IF
        k = _INSTRREV(body, ":")
        IF k = 0 THEN
            DFx_Say "aggregation '" + item(i) + "' should look like column:function (for example price:sum)"
            EXIT FUNCTION
        END IF
        t = DFx_Trim$(MID$(body, k + 1))
        fn(i) = DFx_AggNumber&(t)
        IF fn(i) = 0 THEN
            DFx_Say "unknown aggregation '" + t + "' (sum, mean, count, size, min, max, std, median, first, nunique)"
            EXIT FUNCTION
        END IF
        colName(i) = DFx_Trim$(LEFT$(body, k - 1))
        title(i) = nick
        IF nick = "" THEN title(i) = colName(i) + "_" + DFx_AggName$(fn(i))
    NEXT
    DFx_Aggs& = -1
END FUNCTION

' One aggregation of column c: a column with a row for each group. g(r) is the group of
' row r (-1: in none).
FUNCTION DFx_Aggregate& (c AS LONG, fn AS LONG, g() AS LONG, groups AS LONG)
    DIM rows AS LONG, r AS LONG, k AS LONG, id AS LONG, v AS DOUBLE, i AS LONG, isText AS LONG, kinds AS LONG
    DIM res AS LONG, m AS _MEM
    rows = DFx_CRows(c)
    isText = (DFx_CKind(c) = 2)
    DIM t(0 TO groups) AS DOUBLE, cnt(0 TO groups) AS LONG
    IF isText <> 0 AND fn >= 7 AND fn <= 9 THEN
        ' the smallest, largest or first text
        DIM best(0 TO groups) AS LONG
        FOR r = 0 TO rows - 1
            k = g(r)
            IF k >= 0 THEN
                id = DFx_IdAt&(c, r)
                IF id THEN
                    IF best(k) = 0 THEN
                        best(k) = id
                    ELSEIF id <> best(k) AND fn < 9 THEN
                        IF fn = 7 THEN
                            IF DFx_S(id) < DFx_S(best(k)) THEN best(k) = id
                        ELSE
                            IF DFx_S(id) > DFx_S(best(k)) THEN best(k) = id
                        END IF
                    END IF
                END IF
            END IF
        NEXT
        res = DFx_NewCol&(2, groups)
        m = DFx_CData(res)
        FOR k = 0 TO groups - 1
            id = best(k)
            IF id THEN DFx_SRefs(id) = DFx_SRefs(id) + 1
            _MEMPUT m, m.OFFSET + k * 4, id
        NEXT
        DFx_Aggregate& = res
        EXIT FUNCTION
    END IF
    IF fn = 10 THEN
        DIM x(0 TO rows) AS DOUBLE, h(0 TO rows) AS LONG
        DFx_Gather c, x(), 0
        DFx_Kinds x(), rows, h(), kinds
        FOR r = 0 TO rows - 1
            IF g(r) < 0 OR h(r) < 0 THEN x(r) = DFx_NaN# ELSE x(r) = CDBL(g(r)) * (kinds + 1) + h(r)
        NEXT
        DFx_Kinds x(), rows, h(), kinds
        i = 0
        FOR r = 0 TO rows - 1
            IF h(r) = i THEN t(g(r)) = t(g(r)) + 1: i = i + 1
        NEXT
        DFx_Aggregate& = DFx_NumCol&(t(), groups)
        EXIT FUNCTION
    END IF
    IF fn >= 7 THEN
        FOR k = 0 TO groups - 1: t(k) = DFx_NaN#: NEXT
    END IF
    FOR r = 0 TO rows - 1
        k = g(r)
        IF k >= 0 THEN
            IF fn = 6 THEN
                cnt(k) = cnt(k) + 1
            ELSEIF isText THEN
                IF DFx_IdAt&(c, r) THEN cnt(k) = cnt(k) + 1
            ELSE
                v = DFx_NumAt#(c, r)
                IF v = v THEN
                    cnt(k) = cnt(k) + 1
                    SELECT CASE fn
                        CASE 1, 2, 3: t(k) = t(k) + v
                        CASE 7: IF cnt(k) = 1 OR v < t(k) THEN t(k) = v
                        CASE 8: IF cnt(k) = 1 OR v > t(k) THEN t(k) = v
                        CASE 9: IF cnt(k) = 1 THEN t(k) = v
                    END SELECT
                END IF
            END IF
        END IF
    NEXT
    SELECT CASE fn
        CASE 2, 3
            FOR k = 0 TO groups - 1
                IF cnt(k) THEN t(k) = t(k) / cnt(k) ELSE t(k) = DFx_NaN#
            NEXT
            IF fn = 3 THEN
                DIM sq(0 TO groups) AS DOUBLE
                FOR r = 0 TO rows - 1
                    k = g(r)
                    IF k >= 0 THEN
                        v = DFx_NumAt#(c, r)
                        IF v = v THEN sq(k) = sq(k) + (v - t(k)) * (v - t(k))
                    END IF
                NEXT
                FOR k = 0 TO groups - 1
                    IF cnt(k) < 2 THEN
                        t(k) = DFx_NaN#
                    ELSE
                        v = sq(k) / (cnt(k) - 1)
                        IF v >= 0 THEN t(k) = SQR(v) ELSE t(k) = DFx_NaN#
                    END IF
                NEXT
            END IF
        CASE 4
            ' the values of each group together
            DIM y(0 TO rows) AS DOUBLE, start(0 TO groups + 1) AS LONG, s(0 TO rows) AS DOUBLE
            DFx_Gather c, y(), 0
            FOR k = 0 TO groups - 1: start(k + 1) = start(k) + cnt(k): NEXT
            DIM at(0 TO groups) AS LONG
            FOR r = 0 TO rows - 1
                k = g(r)
                IF k >= 0 THEN
                    IF y(r) = y(r) THEN s(start(k) + at(k)) = y(r): at(k) = at(k) + 1
                END IF
            NEXT
            FOR k = 0 TO groups - 1
                IF cnt(k) THEN t(k) = DFx_Percentile#(s(), start(k), cnt(k), .5) ELSE t(k) = DFx_NaN#
            NEXT
        CASE 5, 6
            FOR k = 0 TO groups - 1: t(k) = cnt(k): NEXT
    END SELECT
    DFx_Aggregate& = DFx_NumCol&(t(), groups)
END FUNCTION

' ---------------------------------------------------------------- numbers as text

' Reads numbers as text (DF_Values$ writes them): the shape on the first line ("3, 2"),
' then the values split by commas, spaces or line ends. n values in v(), sizes() has the
' axes of the shape. 0 on a mistake.
FUNCTION DFx_ReadValues& (text AS STRING, v() AS DOUBLE, n AS LONG, sizes() AS _INTEGER64, axes AS LONG)
    DIM s AS STRING, head AS STRING, k AS LONG, i AS LONG, a AS LONG, c AS LONG, x AS DOUBLE, t AS STRING
    DIM want AS _INTEGER64, part AS STRING, cap AS LONG, sp AS LONG, big AS LONG, size AS LONG
    s = DFx_Clean$(text)
    DO WHILE LEFT$(s, 3) = CHR$(&HEF) + CHR$(&HBB) + CHR$(&HBF)
        s = MID$(s, 4)
    LOOP
    k = INSTR(s, CHR$(10))
    IF k = 0 THEN k = LEN(s) + 1
    head = DFx_Trim$(LEFT$(s, k - 1))
    DO WHILE LEFT$(head, 1) = "(" OR LEFT$(head, 1) = "[": head = MID$(head, 2): LOOP
    DO WHILE RIGHT$(head, 1) = ")" OR RIGHT$(head, 1) = "]": head = LEFT$(head, LEN(head) - 1): LOOP
    REDIM sizes(0 TO LEN(head)) AS _INTEGER64
    axes = 0
    want = 1
    a = 1
    DO WHILE a <= LEN(head)
        i = INSTR(a, head, ",")
        IF i = 0 THEN i = LEN(head) + 1
        part = DFx_Trim$(MID$(head, a, i - a))
        a = i + 1
        IF part <> "" THEN
            t = part
            IF LEFT$(t, 1) = "+" THEN t = MID$(t, 2)
            IF t = "" THEN t = "x"
            FOR i = 1 TO LEN(t)
                IF ASC(t, i) < 48 OR ASC(t, i) > 57 THEN t = "": EXIT FOR
            NEXT
            IF t = "" OR LEN(t) > 18 THEN
                DFx_Say "'" + part + "' is not a size in the shape line '" + head + "'"
                EXIT FUNCTION
            END IF
            sizes(axes) = VAL(t)
            IF CDBL(want) * sizes(axes) > 9D18 THEN big = -1 ELSE want = want * sizes(axes)
            axes = axes + 1
        END IF
    LOOP
    n = 0
    cap = 1024
    IF big = 0 AND want < LEN(s) AND want > cap THEN cap = want
    REDIM v(0 TO cap) AS DOUBLE
    DFx_Bytes s
    size = LEN(s)
    i = k + 1
    DO WHILE i <= size
        a = i
        DO WHILE i <= size
            c = DFx_B(i)
            IF c = 44 OR c = 32 OR c = 10 THEN EXIT DO
            IF c <= 32 OR c >= 128 THEN IF DFx_Space&(s, i) THEN EXIT DO
            i = i + 1
        LOOP
        IF i > a THEN
            IF DFx_ReadNumber&(a, i - 1) THEN
                x = DFx_NumX
            ELSEIF DFx_Parse&(s, a, i - 1, x) = 0 THEN
                t = MID$(s, a, i - a)
                IF LCASE$(t) <> "nan" THEN
                    DFx_Say "'" + t + "' is not a number"
                    DFx_NoBytes
                    EXIT FUNCTION
                END IF
                x = DFx_NaN#
            END IF
            IF n > cap THEN
                cap = cap * 2
                REDIM _PRESERVE v(0 TO cap) AS DOUBLE
            END IF
            v(n) = x
            n = n + 1
        END IF
        IF i <= size THEN
            sp = 0
            IF c > 127 THEN sp = DFx_Space&(s, i)
            IF sp = 0 THEN sp = 1
            i = i + sp
        END IF
    LOOP
    DFx_NoBytes
    IF big THEN
        DFx_Say "the shape (" + head + ") is too large"
    ELSEIF want <> n THEN
        DFx_Say "the shape (" + head + ") needs " + DFx_I$(want) + " values, the text has " + DFx_I$(n)
    ELSE
        DFx_ReadValues& = -1
    END IF
END FUNCTION

' ---------------------------------------------------------------- expressions
'
'   age > 30 and city = 'Bangkok'          comparisons: = == <> != < <= > >=
'   not (dept = "HR" or isna(salary))      and, or, not, parentheses, isna(x), notna(x)
'   city in ('Bangkok', 'Chiang Mai')      membership
'   (a + b) / 2                            + - * / % ^, abs sqrt log log10 exp round floor
'                                          ceil min max pow
' An expression becomes steps for a stack of values, which then run for 1024 rows at a
' time. A value has a kind: 1 number, 2 text, 3 condition (0 stands for a mistake).

SUB DFx_Token (kind AS LONG, text AS STRING, v AS DOUBLE, p AS LONG)
    DIM n AS LONG
    n = DFx_TokN
    IF n > UBOUND(DFx_TokKind) THEN
        REDIM _PRESERVE DFx_TokKind(0 TO n * 2) AS LONG
        REDIM _PRESERVE DFx_TokText(0 TO n * 2) AS STRING
        REDIM _PRESERVE DFx_TokNum(0 TO n * 2) AS DOUBLE
        REDIM _PRESERVE DFx_TokPos(0 TO n * 2) AS LONG
    END IF
    DFx_TokKind(n) = kind
    DFx_TokText(n) = text
    DFx_TokNum(n) = v
    DFx_TokPos(n) = p
    DFx_TokN = n + 1
END SUB

' "position 12": the place of byte p in the expression, in letters from 0.
FUNCTION DFx_Pos$ (p AS LONG)
    DFx_Pos$ = "position " + DFx_I$(Utf8_Len&(LEFT$(DFx_Source, p - 1)))
END FUNCTION

' Cuts the expression into tokens; 0 on a mistake.
FUNCTION DFx_Lex& ()
    DIM i AS LONG, j AS LONG, k AS LONG, c AS LONG, n AS LONG, t AS STRING, v AS DOUBLE, ch AS STRING
    REDIM DFx_TokKind(0 TO 63) AS LONG
    REDIM DFx_TokText(0 TO 63) AS STRING
    REDIM DFx_TokNum(0 TO 63) AS DOUBLE
    REDIM DFx_TokPos(0 TO 63) AS LONG
    DFx_TokN = 0
    DFx_TokAt = 0
    n = LEN(DFx_Source)
    i = 1
    DO WHILE i <= n
        c = ASC(DFx_Source, i)
        k = DFx_Space&(DFx_Source, i)
        j = i
        IF k THEN
            i = i + k
        ELSEIF DFx_IsDigit&(i) <> 0 OR (c = 46 AND DFx_IsDigit&(i + 1) <> 0) THEN
            DO WHILE j <= n
                IF ASC(DFx_Source, j) <> 46 THEN IF DFx_IsDigit&(j) = 0 THEN EXIT DO
                j = j + 1
            LOOP
            IF j <= n THEN
                IF (ASC(DFx_Source, j) OR 32) = 101 THEN
                    k = j + 1
                    IF k <= n THEN IF ASC(DFx_Source, k) = 43 OR ASC(DFx_Source, k) = 45 THEN k = k + 1
                    IF DFx_IsDigit&(k) THEN
                        DO WHILE DFx_IsDigit&(k): k = k + 1: LOOP
                        j = k
                    END IF
                END IF
            END IF
            t = MID$(DFx_Source, i, j - i)
            IF DFx_Number&(t, v) = 0 THEN
                DFx_Say "expression: '" + t + "' is not a number (" + DFx_Pos$(i) + ")"
                EXIT FUNCTION
            END IF
            DFx_Token 1, "", v, i
            i = j
        ELSEIF c = 39 OR c = 34 THEN
            t = ""
            ch = CHR$(c)
            j = i + 1
            DO
                k = INSTR(j, DFx_Source, ch)
                IF k = 0 THEN
                    DFx_Say "expression: the text starting at " + DFx_Pos$(i) + " has no closing quote"
                    EXIT FUNCTION
                END IF
                t = t + MID$(DFx_Source, j, k - j)
                IF MID$(DFx_Source, k + 1, 1) <> ch THEN EXIT DO
                t = t + ch
                j = k + 2
            LOOP
            DFx_Token 2, t, 0, i
            i = k + 1
        ELSEIF c = 96 THEN
            k = INSTR(i + 1, DFx_Source, "`")
            IF k = 0 THEN
                DFx_Say "expression: the column name starting at " + DFx_Pos$(i) + " has no closing backtick"
                EXIT FUNCTION
            END IF
            DFx_Token 4, MID$(DFx_Source, i + 1, k - i - 1), 0, i
            i = k + 1
        ELSEIF DFx_InName&(i) THEN
            DO WHILE DFx_InName&(j) <> 0 OR DFx_IsDigit&(j) <> 0
                IF ASC(DFx_Source, j) < 128 THEN
                    j = j + 1
                ELSE
                    j = j + LEN(Utf8_Left$(MID$(DFx_Source, j, 4), 1))
                END IF
            LOOP
            DFx_Token 3, MID$(DFx_Source, i, j - i), 0, i
            i = j
        ELSE
            t = MID$(DFx_Source, i, 2)
            k = 2
            SELECT CASE t
                CASE "==": t = "="
                CASE "!=": t = "<>"
                CASE "<>", "<=", ">="
                CASE ELSE
                    k = 1
                    t = LEFT$(t, 1)
                    IF INSTR("(),+-*/%^=<>", t) = 0 THEN
                        DFx_Say "expression: unexpected '" + Utf8_Left$(MID$(DFx_Source, i, 4), 1) + "' at " + DFx_Pos$(i)
                        EXIT FUNCTION
                    END IF
            END SELECT
            DFx_Token 5, t, 0, i
            i = i + k
        END IF
    LOOP
    DFx_Token 6, "", 0, n + 1
    DFx_Lex& = -1
END FUNCTION

FUNCTION DFx_IsDigit& (i AS LONG)
    IF i <= LEN(DFx_Source) THEN DFx_IsDigit& = (ASC(DFx_Source, i) >= 48 AND ASC(DFx_Source, i) <= 57)
END FUNCTION

' -1 when the character at byte i is a letter or _. Letters of every script count (with
' the Thai vowels and tone marks), signs such as ≥ or “ do not.
FUNCTION DFx_InName& (i AS LONG)
    DIM c AS LONG, p AS LONG
    IF i > LEN(DFx_Source) THEN EXIT FUNCTION
    c = ASC(DFx_Source, i)
    IF c < 128 THEN
        DFx_InName& = ((c >= 65 AND c <= 90) OR (c >= 97 AND c <= 122) OR c = 95)
        EXIT FUNCTION
    END IF
    p = Utf8_Asc&(MID$(DFx_Source, i, 4))
    IF p < &HC0& THEN DFx_InName& = (p = &HAA& OR p = &HB5& OR p = &HBA&): EXIT FUNCTION
    IF p = &HD7& OR p = &HF7& OR (p >= &H1F000& AND p <= &H1FAFF&) OR (p >= &H2000& AND p <= &H2BFF&) OR (p >= &H3000& AND p <= &H3004&) THEN EXIT FUNCTION
    IF (p >= &H3008& AND p <= &H3020&) OR p = &H3030& OR p >= &HFFE0& AND p <= &HFFFF& OR p = &HE3F& THEN EXIT FUNCTION
    IF p >= &HFF01& AND p <= &HFF20& THEN DFx_InName& = (p >= &HFF10& AND p <= &HFF19&): EXIT FUNCTION
    DFx_InName& = -1
END FUNCTION

' What a token is, for a message.
FUNCTION DFx_Named$ (i AS LONG)
    SELECT CASE DFx_TokKind(i)
        CASE 1: DFx_Named$ = "number " + DFx_Value$(DFx_TokNum(i))
        CASE 2: DFx_Named$ = "text '" + DFx_TokText(i) + "'"
        CASE 6: DFx_Named$ = "end of the expression"
        CASE ELSE: DFx_Named$ = "'" + DFx_TokText(i) + "'"
    END SELECT
END FUNCTION

FUNCTION DFx_Here$ ()
    DFx_Here$ = DFx_Pos$(DFx_TokPos(DFx_TokAt))
END FUNCTION

' Takes the sign s, or the word s, when it is next.
FUNCTION DFx_Sym& (s AS STRING)
    IF DFx_TokKind(DFx_TokAt) = 5 THEN
        IF DFx_TokText(DFx_TokAt) = s THEN DFx_TokAt = DFx_TokAt + 1: DFx_Sym& = -1
    END IF
END FUNCTION

FUNCTION DFx_Word& (s AS STRING)
    IF DFx_TokKind(DFx_TokAt) = 3 THEN
        IF LEN(DFx_TokText(DFx_TokAt)) = LEN(s) THEN
            IF LCASE$(DFx_TokText(DFx_TokAt)) = s THEN DFx_TokAt = DFx_TokAt + 1: DFx_Word& = -1
        END IF
    END IF
END FUNCTION

FUNCTION DFx_Expect& (s AS STRING)
    IF DFx_Sym&(s) THEN DFx_Expect& = -1: EXIT FUNCTION
    DFx_Say "expression: expected '" + s + "' but found " + DFx_Named$(DFx_TokAt) + " at " + DFx_Here$
END FUNCTION

' One level of brackets, signs or 'not' more: every level calls itself again.
FUNCTION DFx_Deeper& ()
    IF DFx_Depth >= 100 THEN
        DFx_Say "expression: nested more than 100 deep at " + DFx_Here$
    ELSE
        DFx_Depth = DFx_Depth + 1
        DFx_Deeper& = -1
    END IF
END FUNCTION

' Adds a step; change is what it does to the height of the stack.
SUB DFx_Step (op AS LONG, v AS DOUBLE, change AS LONG)
    IF DFx_StepN > UBOUND(DFx_StepOp) THEN
        REDIM _PRESERVE DFx_StepOp(0 TO DFx_StepN * 2) AS LONG
        REDIM _PRESERVE DFx_StepNum(0 TO DFx_StepN * 2) AS DOUBLE
    END IF
    DFx_StepOp(DFx_StepN) = op
    DFx_StepNum(DFx_StepN) = v
    DFx_StepN = DFx_StepN + 1
    DFx_StackN = DFx_StackN + change
    IF DFx_StackN > DFx_StackMax THEN DFx_StackMax = DFx_StackN
END SUB

' Reads the expression against the columns of a frame; returns the kind of its value.
' DFx_EndExpr must follow, also after a mistake.
FUNCTION DFx_Expr& (f AS LONG, text AS STRING)
    DIM k AS LONG
    REDIM DFx_StepOp(0 TO 63) AS LONG
    REDIM DFx_StepNum(0 TO 63) AS DOUBLE
    DFx_StepN = 0: DFx_StackN = 0: DFx_StackMax = 0: DFx_Depth = 0
    DFx_Source = DFx_Clean$(text)
    IF DFx_Trim$(DFx_Source) = "" THEN DFx_Say "the expression is empty": EXIT FUNCTION
    IF DFx_Lex& = 0 THEN EXIT FUNCTION
    k = DFx_ExprOr&(f)
    IF k = 0 THEN EXIT FUNCTION
    IF DFx_TokKind(DFx_TokAt) <> 6 THEN
        DFx_Say "expression: unexpected " + DFx_Named$(DFx_TokAt) + " at " + DFx_Here$
        EXIT FUNCTION
    END IF
    DFx_Expr& = k
END FUNCTION

SUB DFx_EndExpr ()
    DIM i AS LONG, id AS LONG
    FOR i = 0 TO DFx_StepN - 1
        IF DFx_StepOp(i) = 2 THEN id = DFx_StepNum(i): DFx_Unuse id
    NEXT
    DFx_StepN = 0
    DFx_Source = ""
    REDIM DFx_StepOp(0 TO 0) AS LONG
    REDIM DFx_StepNum(0 TO 0) AS DOUBLE
    REDIM DFx_TokKind(0 TO 0) AS LONG
    REDIM DFx_TokText(0 TO 0) AS STRING
    REDIM DFx_TokNum(0 TO 0) AS DOUBLE
    REDIM DFx_TokPos(0 TO 0) AS LONG
END SUB

FUNCTION DFx_ExprOr& (f AS LONG)
    DIM a AS LONG, b AS LONG
    a = DFx_ExprAnd&(f)
    IF a = 0 THEN EXIT FUNCTION
    DO WHILE DFx_Word&("or")
        b = DFx_ExprAnd&(f)
        IF b = 0 THEN EXIT FUNCTION
        IF a <> 3 OR b <> 3 THEN
            DFx_Say "expression: 'or' joins two conditions (such as a > 1 or b = 'x')"
            EXIT FUNCTION
        END IF
        DFx_Step 72, 0, -1
    LOOP
    DFx_ExprOr& = a
END FUNCTION

FUNCTION DFx_ExprAnd& (f AS LONG)
    DIM a AS LONG, b AS LONG
    a = DFx_ExprNot&(f)
    IF a = 0 THEN EXIT FUNCTION
    DO WHILE DFx_Word&("and")
        b = DFx_ExprNot&(f)
        IF b = 0 THEN EXIT FUNCTION
        IF a <> 3 OR b <> 3 THEN
            DFx_Say "expression: 'and' joins two conditions (such as a > 1 and b = 'x')"
            EXIT FUNCTION
        END IF
        DFx_Step 71, 0, -1
    LOOP
    DFx_ExprAnd& = a
END FUNCTION

FUNCTION DFx_ExprNot& (f AS LONG)
    DIM a AS LONG
    IF DFx_Word&("not") = 0 THEN DFx_ExprNot& = DFx_ExprCompare&(f): EXIT FUNCTION
    IF DFx_Deeper& = 0 THEN EXIT FUNCTION
    a = DFx_ExprNot&(f)
    DFx_Depth = DFx_Depth - 1
    IF a = 0 THEN EXIT FUNCTION
    IF a <> 3 THEN DFx_Say "expression: 'not' needs a condition after it": EXIT FUNCTION
    DFx_Step 73, 0, 0
    DFx_ExprNot& = 3
END FUNCTION

FUNCTION DFx_ExprCompare& (f AS LONG)
    DIM a AS LONG, b AS LONG, op AS LONG
    a = DFx_ExprSum&(f)
    IF a = 0 THEN EXIT FUNCTION
    IF DFx_TokKind(DFx_TokAt) = 5 THEN
        SELECT CASE DFx_TokText(DFx_TokAt)
            CASE "=": op = 41
            CASE "<>": op = 42
            CASE "<": op = 43
            CASE "<=": op = 44
            CASE ">": op = 45
            CASE ">=": op = 46
        END SELECT
    END IF
    IF op THEN
        DFx_TokAt = DFx_TokAt + 1
        b = DFx_ExprSum&(f)
        IF b = 0 THEN EXIT FUNCTION
        IF (a = 2) <> (b = 2) THEN
            DFx_Say "expression: cannot compare a number with a text (put texts in quotes, numbers without)"
            EXIT FUNCTION
        END IF
        IF a = 2 THEN op = op + 10
        DFx_Step op, 0, -1
        DFx_ExprCompare& = 3
    ELSEIF DFx_Word&("in") THEN
        IF DFx_Expect&("(") = 0 THEN EXIT FUNCTION
        ' "none was equal so far", then one step for each value
        DFx_Step 1, 0, 1
        DO
            b = DFx_ExprSum&(f)
            IF b = 0 THEN EXIT FUNCTION
            IF (a = 2) <> (b = 2) THEN
                DFx_Say "expression: the values after 'in' must be of the same kind as the left side"
                EXIT FUNCTION
            END IF
            IF a = 2 THEN DFx_Step 63, 0, -1 ELSE DFx_Step 61, 0, -1
        LOOP WHILE DFx_Sym&(",")
        IF DFx_Expect&(")") = 0 THEN EXIT FUNCTION
        DFx_Step 62, 0, -1
        DFx_ExprCompare& = 3
    ELSE
        DFx_ExprCompare& = a
    END IF
END FUNCTION

' The kind of a row of values joined by the signs of one level: first is the first sign,
' bad the first one with a text after it, a the kind of the first value.
FUNCTION DFx_Joined& (a AS LONG, first AS STRING, bad AS STRING)
    DIM s AS STRING
    IF first = "" THEN DFx_Joined& = a: EXIT FUNCTION
    s = bad
    IF a = 2 THEN s = first
    IF s = "" THEN
        DFx_Joined& = 1
    ELSE
        DFx_Say "expression: '" + s + "' works on numbers, not on text"
    END IF
END FUNCTION

FUNCTION DFx_ExprSum& (f AS LONG)
    DIM a AS LONG, b AS LONG, op AS LONG, first AS STRING, bad AS STRING, s AS STRING
    a = DFx_ExprProduct&(f)
    IF a = 0 THEN EXIT FUNCTION
    DO
        IF DFx_Sym&("+") THEN
            op = 11: s = "+"
        ELSEIF DFx_Sym&("-") THEN
            op = 12: s = "-"
        ELSE
            EXIT DO
        END IF
        b = DFx_ExprProduct&(f)
        IF b = 0 THEN EXIT FUNCTION
        IF first = "" THEN first = s
        IF b = 2 AND bad = "" THEN bad = s
        DFx_Step op, 0, -1
    LOOP
    DFx_ExprSum& = DFx_Joined&(a, first, bad)
END FUNCTION

FUNCTION DFx_ExprProduct& (f AS LONG)
    DIM a AS LONG, b AS LONG, op AS LONG, first AS STRING, bad AS STRING, s AS STRING
    a = DFx_ExprUnary&(f)
    IF a = 0 THEN EXIT FUNCTION
    DO
        IF DFx_Sym&("*") THEN
            op = 13: s = "*"
        ELSEIF DFx_Sym&("/") THEN
            op = 14: s = "/"
        ELSEIF DFx_Sym&("%") THEN
            op = 15: s = "%"
        ELSE
            EXIT DO
        END IF
        b = DFx_ExprUnary&(f)
        IF b = 0 THEN EXIT FUNCTION
        IF first = "" THEN first = s
        IF b = 2 AND bad = "" THEN bad = s
        DFx_Step op, 0, -1
    LOOP
    DFx_ExprProduct& = DFx_Joined&(a, first, bad)
END FUNCTION

FUNCTION DFx_ExprUnary& (f AS LONG)
    DIM a AS LONG, b AS LONG, bad AS STRING
    IF DFx_Sym&("-") THEN
        IF DFx_Deeper& = 0 THEN EXIT FUNCTION
        a = DFx_ExprUnary&(f)
        DFx_Depth = DFx_Depth - 1
        IF a = 0 THEN EXIT FUNCTION
        IF a = 2 THEN DFx_Say "expression: '-' works on numbers, not on text": EXIT FUNCTION
        DFx_Step 5, 0, 0
        DFx_ExprUnary& = 1
    ELSEIF DFx_Sym&("+") THEN
        IF DFx_Deeper& = 0 THEN EXIT FUNCTION
        DFx_ExprUnary& = DFx_ExprUnary&(f)
        DFx_Depth = DFx_Depth - 1
    ELSE
        a = DFx_ExprAtom&(f)
        IF a = 0 THEN EXIT FUNCTION
        IF DFx_Sym&("^") = 0 THEN DFx_ExprUnary& = a: EXIT FUNCTION
        IF DFx_Deeper& = 0 THEN EXIT FUNCTION
        b = DFx_ExprUnary&(f)
        DFx_Depth = DFx_Depth - 1
        IF b = 0 THEN EXIT FUNCTION
        IF b = 2 THEN bad = "^"
        DFx_Step 16, 0, -1
        DFx_ExprUnary& = DFx_Joined&(a, "^", bad)
    END IF
END FUNCTION

FUNCTION DFx_ExprAtom& (f AS LONG)
    DIM t AS LONG, a AS LONG, i AS LONG
    t = DFx_TokAt
    IF DFx_TokKind(t) <> 6 THEN DFx_TokAt = t + 1
    SELECT CASE DFx_TokKind(t)
        CASE 1
            DFx_Step 1, DFx_TokNum(t), 1
            DFx_ExprAtom& = 1
            EXIT FUNCTION
        CASE 2
            DFx_Step 2, DFx_Id&(DFx_TokText(t)), 1
            DFx_ExprAtom& = 2
            EXIT FUNCTION
        CASE 3, 4
            IF DFx_TokKind(t) = 3 THEN
                IF DFx_Sym&("(") THEN DFx_ExprAtom& = DFx_ExprCall&(f, LCASE$(DFx_TokText(t))): EXIT FUNCTION
            END IF
            i = DFx_Look&(f, DFx_TokText(t))
            IF i < 0 THEN
                DFx_Say "expression: " + DFx_NoColumn$(f, DFx_TokText(t)) + " (" + DFx_Pos$(DFx_TokPos(t)) + ")"
                EXIT FUNCTION
            END IF
            a = DFx_CKind(DFx_Col&(f, i))
            DFx_Step 2 + a, i, 1
            DFx_ExprAtom& = a
            EXIT FUNCTION
        CASE 5
            IF DFx_TokText(t) = "(" THEN
                IF DFx_Deeper& = 0 THEN EXIT FUNCTION
                a = DFx_ExprOr&(f)
                DFx_Depth = DFx_Depth - 1
                IF a = 0 THEN EXIT FUNCTION
                IF DFx_Expect&(")") THEN DFx_ExprAtom& = a
                EXIT FUNCTION
            END IF
    END SELECT
    DFx_Say "expression: unexpected " + DFx_Named$(t) + " at " + DFx_Pos$(DFx_TokPos(t))
END FUNCTION

' A function call, from behind its bracket.
FUNCTION DFx_ExprCall& (f AS LONG, nm AS STRING)
    DIM n AS LONG, a AS LONG, firstKind AS LONG, anyText AS LONG, op AS LONG
    IF DFx_Sym&(")") = 0 THEN
        DO
            IF DFx_Deeper& = 0 THEN EXIT FUNCTION
            a = DFx_ExprOr&(f)
            DFx_Depth = DFx_Depth - 1
            IF a = 0 THEN EXIT FUNCTION
            IF n = 0 THEN firstKind = a
            IF a = 2 THEN anyText = -1
            n = n + 1
        LOOP WHILE DFx_Sym&(",")
        IF DFx_Expect&(")") = 0 THEN EXIT FUNCTION
    END IF
    IF nm = "isna" OR nm = "notna" THEN
        IF n = 1 THEN
            DFx_Step 80 + firstKind, 0, 0
            IF nm = "notna" THEN DFx_Step 73, 0, 0
            DFx_ExprCall& = 3
            EXIT FUNCTION
        END IF
    ELSE
        IF n = 2 THEN
            SELECT CASE nm
                CASE "min": op = 31
                CASE "max": op = 32
                CASE "pow": op = 16
                CASE "round": op = 33
            END SELECT
        END IF
        IF op = 0 THEN
            SELECT CASE nm
                CASE "abs": op = 21
                CASE "sqrt": op = 22
                CASE "log", "ln": op = 23
                CASE "log10": op = 24
                CASE "exp": op = 25
                CASE "floor": op = 26
                CASE "ceil": op = 27
                CASE "round": op = 28
                CASE ELSE
                    DFx_Say "expression: unknown function " + nm + "()"
                    EXIT FUNCTION
            END SELECT
        END IF
        IF n = 1 OR op = 16 OR op > 30 THEN
            IF anyText THEN DFx_Say "expression: " + nm + "() works on numbers": EXIT FUNCTION
            DFx_Step op, 0, 1 - n
            DFx_ExprCall& = 1
            EXIT FUNCTION
        END IF
    END IF
    DFx_Say "expression: " + nm + "() takes 1 value(s), not " + DFx_I$(n)
END FUNCTION

' x ^ y with the results of every other language: NaN or infinity, not an error.
FUNCTION DFx_Pow# (x AS DOUBLE, y AS DOUBLE)
    IF y = 0 OR x = 1 THEN
        DFx_Pow# = 1
    ELSEIF x <> x OR y <> y THEN
        DFx_Pow# = DFx_NaN#
    ELSEIF ABS(y) > 1.7976931348623157D+308 THEN
        IF x = -1 THEN
            DFx_Pow# = 1
        ELSEIF (ABS(x) > 1) = (y > 0) THEN
            DFx_Pow# = ABS(y)
        END IF
    ELSEIF x < 0 AND y <> INT(y) THEN
        IF x >= -1.7976931348623157D+308 THEN
            DFx_Pow# = DFx_NaN#
        ELSEIF y > 0 THEN
            DFx_Pow# = -x
        END IF
    ELSE
        DFx_Pow# = x ^ y
    END IF
END FUNCTION

' Halves away from zero.
FUNCTION DFx_Half# (x AS DOUBLE)
    DIM a AS DOUBLE, t AS DOUBLE
    IF x = INT(x) THEN DFx_Half# = x: EXIT FUNCTION
    a = ABS(x)
    t = INT(a)
    ' .5# and not .5: beside a SINGLE the other side becomes one too
    IF a - t >= .5# THEN t = t + 1
    a = t
    IF x < 0 THEN DFx_Half# = -a ELSE DFx_Half# = a
END FUNCTION

FUNCTION DFx_Log# (x AS DOUBLE)
    IF x > 0 THEN
        DFx_Log# = LOG(x)
    ELSEIF x = 0 THEN
        DFx_Log# = -CVD(STRING$(6, 0) + CHR$(240) + CHR$(127))
    ELSE
        DFx_Log# = DFx_NaN#
    END IF
END FUNCTION

' The value of the expression for every row (a text as its number, a condition 1 or 0).
SUB DFx_Eval (f AS LONG, res() AS DOUBLE)
    DIM rows AS LONG, start AS LONG, n AS LONG, i AS LONG, s AS LONG, op AS LONG, sp AS LONG
    DIM a AS LONG, b AS LONG, x AS DOUBLE, y AS DOUBLE, c AS LONG, m AS _MEM, o AS _OFFSET, id AS LONG, nan AS DOUBLE
    DIM z AS LONG
    rows = DFx_FRows(f)
    nan = DFx_NaN#
    DIM v(0 TO (DFx_StackMax + 1) * 1024) AS DOUBLE
    FOR start = 0 TO rows - 1 STEP 1024
        n = rows - start
        IF n > 1024 THEN n = 1024
        n = n - 1
        sp = 0
        FOR s = 0 TO DFx_StepN - 1
            op = DFx_StepOp(s)
            ' a: the value on top of the stack; b: the one below it
            a = (sp - 1) * 1024
            b = a - 1024
            SELECT CASE op
                CASE 1, 2
                    a = sp * 1024: sp = sp + 1
                    x = DFx_StepNum(s)
                    FOR i = a TO a + n: v(i) = x: NEXT
                CASE 3
                    a = sp * 1024: sp = sp + 1
                    c = DFx_StepNum(s)
                    m = DFx_CData(DFx_Col&(f, c)): o = m.OFFSET + start * 8
                    FOR i = 0 TO n
                        x = _MEMGET(m, o + i * 8, DOUBLE)
                        v(a + i) = x
                    NEXT
                CASE 4
                    a = sp * 1024: sp = sp + 1
                    c = DFx_StepNum(s)
                    m = DFx_CData(DFx_Col&(f, c)): o = m.OFFSET + start * 4
                    FOR i = 0 TO n
                        id = _MEMGET(m, o + i * 4, LONG)
                        v(a + i) = id
                    NEXT
                CASE 5: FOR i = a TO a + n: v(i) = -v(i): NEXT
                CASE 11: sp = sp - 1: FOR i = b TO b + n: v(i) = v(i) + v(i + 1024): NEXT
                CASE 12: sp = sp - 1: FOR i = b TO b + n: v(i) = v(i) - v(i + 1024): NEXT
                CASE 13: sp = sp - 1: FOR i = b TO b + n: v(i) = v(i) * v(i + 1024): NEXT
                CASE 14: sp = sp - 1: FOR i = b TO b + n: v(i) = v(i) / v(i + 1024): NEXT
                CASE 15
                    sp = sp - 1
                    FOR i = b TO b + n
                        y = v(i + 1024)
                        v(i) = v(i) - y * INT(v(i) / y)
                    NEXT
                CASE 16: sp = sp - 1: FOR i = b TO b + n: v(i) = DFx_Pow#(v(i), v(i + 1024)): NEXT
                CASE 21: FOR i = a TO a + n: v(i) = ABS(v(i)): NEXT
                CASE 22
                    FOR i = a TO a + n
                        IF v(i) >= 0 THEN v(i) = SQR(v(i)) ELSE v(i) = nan
                    NEXT
                CASE 23: FOR i = a TO a + n: v(i) = DFx_Log#(v(i)): NEXT
                CASE 24
                    FOR i = a TO a + n
                        ' times 1 / LOG(10), in two parts
                        y = DFx_Log#(v(i))
                        x = y * .4342944819032518# + y * 1.098319650216765D-17
                        ' exact for the powers of ten
                        y = DFx_Half#(x)
                        IF x <> y AND ABS(y) <= 22 THEN IF 10# ^ y = v(i) THEN x = y
                        v(i) = x
                    NEXT
                CASE 25
                    FOR i = a TO a + n
                        IF v(i) > 709.782712893384# THEN
                            v(i) = CVD(STRING$(6, 0) + CHR$(240) + CHR$(127))
                        ELSEIF v(i) = v(i) THEN
                            v(i) = EXP(v(i))
                        END IF
                    NEXT
                CASE 26: FOR i = a TO a + n: v(i) = INT(v(i)): NEXT
                CASE 27: FOR i = a TO a + n: v(i) = -INT(-v(i)): NEXT
                CASE 28: FOR i = a TO a + n: v(i) = DFx_Half#(v(i)): NEXT
                CASE 31, 32
                    ' a missing value is left out
                    sp = sp - 1
                    FOR i = b TO b + n
                        y = v(i + 1024)
                        IF v(i) <> v(i) THEN
                            v(i) = y
                        ELSEIF op = 31 THEN
                            IF y <= v(i) THEN v(i) = y
                        ELSE
                            IF y >= v(i) THEN v(i) = y
                        END IF
                    NEXT
                CASE 33
                    sp = sp - 1
                    FOR i = b TO b + n
                        y = v(i + 1024)
                        IF y <> y THEN y = 0
                        y = FIX(y)
                        x = 10# ^ y
                        v(i) = DFx_Half#(v(i) * x) / x
                    NEXT
                CASE 41: sp = sp - 1: FOR i = b TO b + n: v(i) = -(v(i) = v(i + 1024)): NEXT
                CASE 42: sp = sp - 1: FOR i = b TO b + n: v(i) = 1 + (v(i) = v(i + 1024)): NEXT
                CASE 43: sp = sp - 1: FOR i = b TO b + n: v(i) = -(v(i) < v(i + 1024)): NEXT
                CASE 44: sp = sp - 1: FOR i = b TO b + n: v(i) = -(v(i) <= v(i + 1024)): NEXT
                CASE 45: sp = sp - 1: FOR i = b TO b + n: v(i) = -(v(i) > v(i + 1024)): NEXT
                CASE 46: sp = sp - 1: FOR i = b TO b + n: v(i) = -(v(i) >= v(i + 1024)): NEXT
                CASE 51 TO 56
                    ' equal texts have equal numbers; a missing one (0) equals nothing
                    sp = sp - 1
                    FOR i = b TO b + n
                        id = v(i): c = v(i + 1024)
                        z = 0
                        IF id = 0 OR c = 0 THEN
                            z = (op = 52)
                        ELSEIF id = c THEN
                            z = (op = 51 OR op = 54 OR op = 56)
                        ELSE
                            SELECT CASE op
                                CASE 52: z = -1
                                CASE 53, 54: z = (DFx_S(id) < DFx_S(c))
                                CASE 55, 56: z = (DFx_S(id) > DFx_S(c))
                            END SELECT
                        END IF
                        v(i) = -z
                    NEXT
                CASE 61, 63
                    ' the stack: the value looked for, what was found, a value of the list
                    ' (a missing text, 0, equals nothing)
                    sp = sp - 1
                    c = b - 1024
                    FOR i = 0 TO n
                        IF v(c + i) = v(a + i) THEN IF op = 61 OR v(a + i) <> 0 THEN v(b + i) = 1
                    NEXT
                CASE 62
                    sp = sp - 1
                    FOR i = b TO b + n: v(i) = v(i + 1024): NEXT
                CASE 71: sp = sp - 1: FOR i = b TO b + n: v(i) = v(i) * v(i + 1024): NEXT
                CASE 72
                    sp = sp - 1
                    FOR i = b TO b + n
                        IF v(i + 1024) <> 0 THEN v(i) = 1
                    NEXT
                CASE 73: FOR i = a TO a + n: v(i) = 1 - v(i): NEXT
                CASE 81: FOR i = a TO a + n: v(i) = 1 + (v(i) = v(i)): NEXT
                CASE 82: FOR i = a TO a + n: v(i) = -(v(i) = 0): NEXT
                CASE 83: FOR i = a TO a + n: v(i) = 0: NEXT
            END SELECT
        NEXT
        FOR i = 0 TO n: res(start + i) = v(i): NEXT
    NEXT
END SUB

' ---------------------------------------------------------------- combining

' The column c as one of the kind of other, when it has no value at all; else 0.
FUNCTION DFx_AsKind& (c AS LONG, kind AS LONG)
    IF DFx_CKind(c) = kind THEN
        DFx_AsKind& = DFx_Share&(c)
    ELSEIF DFx_AllMissing&(c) THEN
        DFx_AsKind& = DFx_Empty&(kind, DFx_CRows(c))
    END IF
END FUNCTION

FUNCTION DFx_Within& (k AS LONG, idx() AS LONG, n AS LONG)
    DIM i AS LONG
    FOR i = 0 TO n - 1
        IF idx(i) = k THEN DFx_Within& = -1: EXIT FUNCTION
    NEXT
END FUNCTION

' Gives the frames a and b key columns of one kind (new frames, to be dropped); 0 when a
' key is a number here and a text there.
FUNCTION DFx_SameKeys& (a AS LONG, b AS LONG, item() AS STRING, ia() AS LONG, ib() AS LONG, nk AS LONG)
    DIM k AS LONG, ca AS LONG, cb AS LONG, c AS LONG
    FOR k = 0 TO nk - 1
        ca = DFx_Col&(a, ia(k))
        cb = DFx_Col&(b, ib(k))
        IF DFx_CKind(ca) <> DFx_CKind(cb) THEN
            c = DFx_AsKind&(ca, DFx_CKind(cb))
            IF c THEN
                DFx_SetCol a, ia(k), c
            ELSE
                c = DFx_AsKind&(cb, DFx_CKind(ca))
                IF c = 0 THEN
                    DFx_Say "key '" + item(k) + "' is " + DFx_Kind$(ca) + " in the left frame and " + DFx_Kind$(cb) + " in the right one"
                    EXIT FUNCTION
                END IF
                DFx_SetCol b, ib(k), c
            END IF
        END IF
    NEXT
    DFx_SameKeys& = -1
END FUNCTION

' Joins a and b on nk columns; how: 1 inner, 2 left, 3 outer.
FUNCTION DFx_Join2& (a AS LONG, b AS LONG, ia() AS LONG, ib() AS LONG, nk AS LONG, how AS LONG)
    DIM na AS LONG, nb AS LONG, kinds AS LONG, r AS LONG, s AS LONG, k AS LONG, i AS LONG, j AS LONG
    DIM total AS _INTEGER64, n AS LONG, h AS LONG, c AS LONG, c2 AS LONG, nm AS STRING, m AS _MEM, m2 AS _MEM
    DIM x AS DOUBLE, id AS LONG
    na = DFx_FRows(a)
    nb = DFx_FRows(b)
    DIM g(0 TO CDBL(na) + nb) AS LONG
    DFx_RowKinds a, ia(), b, ib(), nk, 0, g(), kinds
    ' for each key the rows of b that have it, in order
    DIM first(0 TO kinds) AS LONG, count(0 TO kinds) AS LONG, follow(0 TO nb) AS LONG
    FOR s = nb - 1 TO 0 STEP -1
        k = g(na + s)
        IF k >= 0 THEN follow(s) = first(k): first(k) = s + 1: count(k) = count(k) + 1
    NEXT
    DIM used(0 TO nb) AS LONG
    FOR r = 0 TO na - 1
        k = g(r)
        j = 0
        IF k >= 0 THEN j = count(k)
        IF j = 0 AND how > 1 THEN j = 1
        total = total + j
    NEXT
    IF total + nb > 2147483000 THEN DFx_Say "the joined frame has too many rows (" + DFx_I$(total) + ")": EXIT FUNCTION
    DIM l(0 TO total + nb) AS LONG, q(0 TO total + nb) AS LONG
    FOR r = 0 TO na - 1
        k = g(r)
        s = 0
        IF k >= 0 THEN s = first(k)
        IF s THEN
            DO WHILE s
                l(n) = r: q(n) = s - 1: n = n + 1
                used(s - 1) = -1
                s = follow(s - 1)
            LOOP
        ELSEIF how > 1 THEN
            l(n) = r: q(n) = -1: n = n + 1
        END IF
    NEXT
    IF how = 3 THEN
        FOR s = 0 TO nb - 1
            IF used(s) = 0 THEN l(n) = -1: q(n) = s: n = n + 1
        NEXT
    END IF
    h = DFx_NewFrame&(n)
    FOR i = 0 TO DFx_FCols(a) - 1
        nm = DFx_ColTitle$(a, i)
        c = DFx_Take&(DFx_Col&(a, i), l(), n)
        IF DFx_Within&(i, ia(), nk) THEN
            ' a row that only b has takes its key from there
            FOR k = 0 TO nk - 1
                IF ia(k) = i THEN j = ib(k): EXIT FOR
            NEXT
            c2 = DFx_Col&(b, j)
            m = DFx_CData(c)
            m2 = DFx_CData(c2)
            FOR r = 0 TO n - 1
                IF l(r) < 0 THEN
                    IF DFx_CKind(c) = 1 THEN
                        x = _MEMGET(m2, m2.OFFSET + q(r) * 8, DOUBLE)
                        _MEMPUT m, m.OFFSET + r * 8, x
                    ELSE
                        id = _MEMGET(m2, m2.OFFSET + q(r) * 4, LONG)
                        IF id THEN DFx_SRefs(id) = DFx_SRefs(id) + 1
                        _MEMPUT m, m.OFFSET + r * 4, id
                    END IF
                END IF
            NEXT
        ELSE
            j = DFx_Look&(b, nm)
            IF j >= 0 THEN IF DFx_Within&(j, ib(), nk) = 0 THEN nm = nm + "_x"
        END IF
        DFx_AddCol h, nm, c
    NEXT
    FOR j = 0 TO DFx_FCols(b) - 1
        IF DFx_Within&(j, ib(), nk) = 0 THEN
            nm = DFx_ColTitle$(b, j)
            i = DFx_Look&(a, nm)
            IF i >= 0 THEN IF DFx_Within&(i, ia(), nk) = 0 THEN nm = nm + "_y"
            DFx_AddCol h, nm, DFx_Take&(DFx_Col&(b, j), q(), n)
        END IF
    NEXT
    DFx_Join2& = DFx_Checked&(h)
END FUNCTION

' ---------------------------------------------------------------- pieces of the calls above

' The index of the column a program names, or -1 with an error (also for a wrong handle).
FUNCTION DFx_Of& (df AS LONG, colName AS STRING)
    DIM i AS LONG
    i = -1
    IF DFx_Ok&(df) THEN
        i = DFx_Look&(df, colName)
        IF i < 0 THEN i = DFx_Find&(df, DFx_Meant$(df, DFx_Clean$(colName)))
    END IF
    DFx_Of& = i
END FUNCTION

' What is wrong with the cell DFx_CellCol& looked for: apart, because procedures that make
' texts are slow to call.
SUB DFx_CellRow (df AS LONG, rowNum AS LONG)
    DFx_Say "row " + DFx_I$(rowNum) + " is outside 0 to " + DFx_I$(DFx_FRows(df) - 1)
END SUB

SUB DFx_CellGetText (df AS LONG)
    DFx_Say "column '" + DFx_ColTitle$(df, DFx_CellI) + "' is text; use the text getter"
END SUB

SUB DFx_CellSetText (df AS LONG)
    DFx_Say "column '" + DFx_ColTitle$(df, DFx_CellI) + "' is text; set text, or convert it with astype"
END SUB

' Finds a cell: -1 when the row and the column are there; then DFx_CellI is the index of the
' column in the frame, DFx_CellH the column.
FUNCTION DFx_CellCol& (df AS LONG, rowNum AS LONG, colName AS STRING)
    DIM i AS LONG, p AS LONG, id AS LONG
    IF df >= 1 AND df <= DFx_FTop THEN
        IF DFx_FLive(df) THEN
            ' (as DFx_Look&, without the calls)
            FOR i = 0 TO DFx_FCols(df) - 1
                p = i * 4 + 1
                id = ASC(DFx_FNames(df), p) + ASC(DFx_FNames(df), p + 1) * 256& + ASC(DFx_FNames(df), p + 2) * 65536 + ASC(DFx_FNames(df), p + 3) * 16777216
                IF DFx_S(id) = colName THEN EXIT FOR
            NEXT
            DFx_CellI = i
            IF i = DFx_FCols(df) THEN DFx_CellI = -1
        ELSE
            DFx_CellI = -1
        END IF
    ELSE
        DFx_CellI = -1
    END IF
    IF DFx_CellI < 0 THEN DFx_CellI = DFx_Of&(df, colName)
    IF DFx_CellI >= 0 THEN
        IF rowNum < 0 OR rowNum >= DFx_FRows(df) THEN
            DFx_CellRow df, rowNum
        ELSE
            DFx_CellH = DFx_Col&(df, DFx_CellI)
            DFx_CellCol& = -1
        END IF
    END IF
END FUNCTION

' Column i of a frame, copied first when other frames share it: a cell is to be changed.
FUNCTION DFx_Own& (f AS LONG, i AS LONG)
    DIM c AS LONG, r AS LONG
    c = DFx_Col&(f, i)
    IF DFx_CRefs(c) > 1 THEN
        DIM ix(0 TO DFx_FRows(f)) AS LONG
        FOR r = 0 TO DFx_FRows(f) - 1: ix(r) = r: NEXT
        DFx_SetCol f, i, DFx_Take&(c, ix(), DFx_FRows(f))
        c = DFx_Col&(f, i)
    END IF
    DFx_Own& = c
END FUNCTION

' The n columns idx() of a frame, with its rows and labels.
FUNCTION DFx_Pick& (f AS LONG, idx() AS LONG, n AS LONG)
    DIM h AS LONG, i AS LONG
    h = DFx_NewFrame&(DFx_FRows(f))
    FOR i = 0 TO n - 1
        DFx_AddCol h, DFx_ColTitle$(f, idx(i)), DFx_Share&(DFx_Col&(f, idx(i)))
    NEXT
    IF DFx_FLabel(f) THEN DFx_FLabel(h) = DFx_Share&(DFx_FLabel(f))
    DFx_Pick& = h
END FUNCTION

' The rows where v() is not 0.
FUNCTION DFx_Where& (f AS LONG, v() AS DOUBLE)
    DIM r AS LONG, n AS LONG
    DIM ix(0 TO DFx_FRows(f)) AS LONG
    FOR r = 0 TO DFx_FRows(f) - 1
        IF v(r) <> 0 THEN ix(n) = r: n = n + 1
    NEXT
    DFx_Where& = DFx_Rows&(f, ix(), n)
END FUNCTION

' A copy of a column with x (numbers) or the text id in the place of missing values.
FUNCTION DFx_Filled& (c AS LONG, x AS DOUBLE, id AS LONG)
    DIM k AS LONG, r AS LONG, m AS _MEM, m2 AS _MEM, v AS DOUBLE, t AS LONG
    k = DFx_NewCol&(DFx_CKind(c), DFx_CRows(c))
    m = DFx_CData(c)
    m2 = DFx_CData(k)
    FOR r = 0 TO DFx_CRows(c) - 1
        IF DFx_CKind(c) = 1 THEN
            v = _MEMGET(m, m.OFFSET + r * 8, DOUBLE)
            IF v <> v THEN v = x
            _MEMPUT m2, m2.OFFSET + r * 8, v
        ELSE
            t = _MEMGET(m, m.OFFSET + r * 4, LONG)
            IF t = 0 THEN t = id
            IF t THEN DFx_SRefs(t) = DFx_SRefs(t) + 1
            _MEMPUT m2, m2.OFFSET + r * 4, t
        END IF
    NEXT
    DFx_Filled& = k
END FUNCTION

' The rows of d below those of c (two columns of one kind).
FUNCTION DFx_Below& (c AS LONG, d AS LONG)
    DIM k AS LONG, r AS LONG, m AS _MEM, m2 AS _MEM, m3 AS _MEM, v AS DOUBLE, t AS LONG, n AS LONG
    n = DFx_CRows(c)
    k = DFx_NewCol&(DFx_CKind(c), n + DFx_CRows(d))
    m = DFx_CData(c)
    m2 = DFx_CData(d)
    m3 = DFx_CData(k)
    FOR r = 0 TO DFx_CRows(k) - 1
        IF DFx_CKind(c) = 1 THEN
            IF r < n THEN v = _MEMGET(m, m.OFFSET + r * 8, DOUBLE) ELSE v = _MEMGET(m2, m2.OFFSET + (r - n) * 8, DOUBLE)
            _MEMPUT m3, m3.OFFSET + r * 8, v
        ELSE
            IF r < n THEN t = _MEMGET(m, m.OFFSET + r * 4, LONG) ELSE t = _MEMGET(m2, m2.OFFSET + (r - n) * 4, LONG)
            IF t THEN DFx_SRefs(t) = DFx_SRefs(t) + 1
            _MEMPUT m3, m3.OFFSET + r * 4, t
        END IF
    NEXT
    DFx_Below& = k
END FUNCTION

' The values of n number columns, row by row with between$ (", " or a line end) between
' two rows; "" with an
' error for a text column.
FUNCTION DFx_Matrix$ (f AS LONG, idx() AS LONG, n AS LONG, between AS STRING)
    DIM r AS LONG, i AS LONG, v AS DOUBLE, first AS LONG
    DIM c(0 TO n) AS LONG
    first = ASC(between)
    FOR i = 0 TO n - 1
        c(i) = DFx_Col&(f, idx(i))
        IF DFx_CKind(c(i)) = 2 THEN
            DFx_Say "column '" + DFx_ColTitle$(f, idx(i)) + "' is text; encode it first (label encoding or get_dummies)"
            EXIT FUNCTION
        END IF
    NEXT
    FOR r = 0 TO DFx_FRows(f) - 1
        FOR i = 0 TO n - 1
            IF DFx_BN + 90 > DFx_BCap THEN DFx_Room 90
            IF i THEN
                DFx_B(DFx_BN) = 44
                DFx_B(DFx_BN + 1) = 32
                DFx_BN = DFx_BN + 2
            ELSEIF r THEN
                DFx_B(DFx_BN) = first
                DFx_BN = DFx_BN + 1
                IF LEN(between) > 1 THEN DFx_B(DFx_BN) = 32: DFx_BN = DFx_BN + 1
            END IF
            v = DFx_NumAt#(c(i), r)
            IF DFx_PutNumber&(v, 0) = 0 THEN DFx_PutText DFx_Value$(v)
        NEXT
    NEXT
    DFx_Matrix$ = DFx_Taken$
END FUNCTION

' The different values of a column as sorted texts, and for each row the number of its
' text (-1: missing).
SUB DFx_Classify (c AS LONG, class() AS STRING, n AS LONG, code() AS LONG)
    DIM r AS LONG, k AS LONG, rows AS LONG
    rows = DFx_CRows(c)
    DIM x(0 TO rows) AS DOUBLE
    DFx_Gather c, x(), 0
    DFx_Kinds x(), rows, code(), n
    DIM t(0 TO n) AS LONG, sorted(0 TO n) AS LONG, room(0 TO n) AS LONG
    k = 0
    FOR r = 0 TO rows - 1
        IF code(r) = k THEN t(k) = DFx_Id&(DFx_CellText$(c, r)): sorted(k) = t(k): k = k + 1
    NEXT
    DFx_SortTexts sorted(), room(), n
    DIM place(0 TO DFx_STop) AS LONG
    REDIM class(0 TO n) AS STRING
    FOR k = 0 TO n - 1
        place(sorted(k)) = k
        class(k) = DFx_S(sorted(k))
    NEXT
    FOR r = 0 TO rows - 1
        IF code(r) >= 0 THEN code(r) = place(t(code(r)))
    NEXT
    FOR k = 0 TO n - 1: DFx_Unuse t(k): NEXT
END SUB

' Groups the rows by the key columns and computes n aggregations.
FUNCTION DFx_Group& (f AS LONG, keys AS STRING, colName() AS STRING, fn() AS LONG, title() AS STRING, n AS LONG)
    DIM h AS LONG, nk AS LONG, i AS LONG, k AS LONG, r AS LONG, rows AS LONG, groups AS LONG
    REDIM item(0 TO 0) AS STRING
    REDIM idx(0 TO 0) AS LONG
    DFx_Split keys, item(), nk
    IF nk = 0 THEN DFx_Say "groupby needs at least one key column": EXIT FUNCTION
    IF DFx_Listed&(f, item(), nk, 0, idx()) = 0 THEN EXIT FUNCTION
    IF n = 0 THEN
        n = 1
        REDIM colName(0 TO 1) AS STRING
        REDIM fn(0 TO 1) AS LONG
        REDIM title(0 TO 1) AS STRING
        colName(0) = item(0)
        fn(0) = 6
        title(0) = "size"
    END IF
    DIM src(0 TO n) AS LONG
    FOR i = 0 TO n - 1
        k = DFx_Find&(f, colName(i))
        IF k < 0 THEN EXIT FUNCTION
        src(i) = DFx_Col&(f, k)
        IF DFx_CKind(src(i)) = 2 AND fn(i) <= 4 THEN
            DFx_Say "cannot take " + DFx_AggName$(fn(i)) + " of the text column '" + colName(i) + "'"
            EXIT FUNCTION
        END IF
    NEXT
    rows = DFx_FRows(f)
    DIM g(0 TO rows) AS LONG
    DFx_RowKinds f, idx(), 0, idx(), nk, 0, g(), groups
    ' the first row of each group, sorted by the keys
    DIM ix(0 TO groups) AS LONG, rank(0 TO groups) AS LONG, key(0 TO rows) AS DOUBLE
    k = 0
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
    h = DFx_NewFrame&(groups)
    FOR i = 0 TO nk - 1
        DFx_AddCol h, item(i), DFx_Take&(DFx_Col&(f, idx(i)), ix(), groups)
    NEXT
    FOR i = 0 TO n - 1
        DFx_AddCol h, title(i), DFx_Aggregate&(src(i), fn(i), g(), groups)
    NEXT
    DFx_Group& = DFx_Checked&(h)
END FUNCTION

' ---------------------------------------------------------------- text helpers (charts and Excel)

' Stops the program with message (strict mode) or sets LastError.
SUB DFx_Fail (message AS STRING)
    DFx_Err = message
    Core_SetError message
    IF DFx_Lenient = 0 THEN
        PRINT
        PRINT "Dataframe error: "; message
        ERROR 5
    END IF
END SUB

' Appends piece to a text of used bytes. (Adding at the end takes no copy, MID$() = does.)
SUB DFx_Put (buf AS STRING, used AS LONG, piece AS STRING)
    IF used < LEN(buf) THEN buf = LEFT$(buf, used)
    buf = buf + piece
    used = used + LEN(piece)
END SUB

FUNCTION DFx_I$ (n AS _INTEGER64)
    DFx_I$ = LTRIM$(STR$(n))
END FUNCTION

' A quiet NaN (a missing number).
FUNCTION DFx_NaN# ()
    DFx_NaN# = CVD(STRING$(6, 0) + CHR$(248) + CHR$(127))
END FUNCTION

FUNCTION DFx_IsNaN& (v AS DOUBLE)
    IF v <> v THEN DFx_IsNaN& = -1
END FUNCTION

' A number written by a frame; "" and NaN are missing, and so is infinity,
' which has no place on a chart.
FUNCTION DFx_Val# (s AS STRING)
    DIM t AS STRING
    t = LCASE$(LTRIM$(RTRIM$(s)))
    SELECT CASE t
        CASE "", "nan", "-nan", "na", "inf", "+inf", "-inf"
            DFx_Val# = DFx_NaN#
        CASE ELSE
            DFx_Val# = VAL(t)
    END SELECT
END FUNCTION

' Text for XML: & < > and quotes escaped, control characters XML forbids left out.
FUNCTION DFx_Xml$ (s AS STRING)
    DIM i AS LONG, ch AS LONG, buf AS STRING, used AS LONG, start AS LONG, rep AS STRING
    FOR i = 1 TO LEN(s)
        ch = ASC(s, i)
        IF ch = 38 OR ch = 60 OR ch = 62 OR ch = 34 OR (ch < 32 AND ch <> 9 AND ch <> 10 AND ch <> 13) THEN EXIT FOR
    NEXT
    IF i > LEN(s) THEN DFx_Xml$ = s: EXIT FUNCTION
    start = 1
    FOR i = 1 TO LEN(s)
        ch = ASC(s, i)
        rep = CHR$(0)
        SELECT CASE ch
            CASE 38: rep = "&amp;"
            CASE 60: rep = "&lt;"
            CASE 62: rep = "&gt;"
            CASE 34: rep = "&quot;"
            CASE 9, 10, 13
            CASE IS < 32: rep = ""
        END SELECT
        IF rep <> CHR$(0) THEN
            DFx_Put buf, used, MID$(s, start, i - start)
            DFx_Put buf, used, rep
            start = i + 1
        END IF
    NEXT
    DFx_Put buf, used, MID$(s, start)
    DFx_Xml$ = LEFT$(buf, used)
END FUNCTION

' A code point as UTF-8 bytes.
FUNCTION DFx_Utf8$ (cp AS LONG)
    IF cp < 128 THEN
        DFx_Utf8$ = CHR$(cp)
    ELSEIF cp < 2048 THEN
        DFx_Utf8$ = CHR$(192 + cp \ 64) + CHR$(128 + (cp AND 63))
    ELSEIF cp < 65536 THEN
        DFx_Utf8$ = CHR$(224 + cp \ 4096) + CHR$(128 + ((cp \ 64) AND 63)) + CHR$(128 + (cp AND 63))
    ELSE
        DFx_Utf8$ = CHR$(240 + cp \ 262144) + CHR$(128 + ((cp \ 4096) AND 63)) + CHR$(128 + ((cp \ 64) AND 63)) + CHR$(128 + (cp AND 63))
    END IF
END FUNCTION

' XML text with its entities (&amp; &lt; &#3585; &#x0E01; ...) turned back into characters.
FUNCTION DFx_Unxml$ (s AS STRING)
    DIM p AS LONG, q AS LONG, start AS LONG, buf AS STRING, used AS LONG, ent AS STRING, rep AS STRING
    IF INSTR(s, "&") = 0 THEN DFx_Unxml$ = s: EXIT FUNCTION
    start = 1
    DO
        p = INSTR(start, s, "&")
        IF p = 0 THEN EXIT DO
        q = INSTR(p, s, ";")
        IF q = 0 OR q - p > 12 THEN
            DFx_Put buf, used, MID$(s, start, p - start + 1)
            start = p + 1
        ELSE
            ent = MID$(s, p + 1, q - p - 1)
            SELECT CASE ent
                CASE "amp": rep = "&"
                CASE "lt": rep = "<"
                CASE "gt": rep = ">"
                CASE "quot": rep = CHR$(34)
                CASE "apos": rep = "'"
                CASE ELSE
                    IF LEFT$(ent, 2) = "#x" OR LEFT$(ent, 2) = "#X" THEN
                        rep = DFx_Utf8$(VAL("&H" + MID$(ent, 3)))
                    ELSEIF LEFT$(ent, 1) = "#" THEN
                        rep = DFx_Utf8$(VAL(MID$(ent, 2)))
                    ELSE
                        rep = "&" + ent + ";"
                    END IF
            END SELECT
            DFx_Put buf, used, MID$(s, start, p - start)
            DFx_Put buf, used, rep
            start = q + 1
        END IF
    LOOP
    DFx_Put buf, used, MID$(s, start)
    DFx_Unxml$ = LEFT$(buf, used)
END FUNCTION

' The value of attribute attrName in a start tag (both quote kinds); "" when absent.
FUNCTION DFx_Attr$ (tag AS STRING, attrName AS STRING)
    DIM p AS LONG, q AS LONG, quote AS STRING, ch AS STRING
    p = 1
    DO
        p = INSTR(p, tag, attrName + "=")
        IF p = 0 THEN EXIT FUNCTION
        ch = MID$(tag, p - 1, 1)
        IF ch = " " OR ch = CHR$(9) OR ch = CHR$(10) OR ch = CHR$(13) OR ch = ":" THEN EXIT DO
        p = p + 1
    LOOP
    p = p + LEN(attrName) + 1
    quote = MID$(tag, p, 1)
    q = INSTR(p + 1, tag, quote)
    IF q = 0 THEN EXIT FUNCTION
    DFx_Attr$ = DFx_Unxml$(MID$(tag, p + 1, q - p - 1))
END FUNCTION

' The text of every <t> element in xml joined (rich text runs), without phonetic runs (<rPh>).
FUNCTION DFx_TText$ (xml AS STRING)
    DIM p AS LONG, gt AS LONG, q AS LONG, buf AS STRING, s AS STRING, ch AS STRING
    s = xml
    DO
        p = INSTR(s, "<rPh")
        IF p = 0 THEN EXIT DO
        q = INSTR(p, s, "</rPh>")
        IF q = 0 THEN EXIT DO
        s = LEFT$(s, p - 1) + MID$(s, q + 6)
    LOOP
    p = 1
    DO
        p = INSTR(p, s, "<t")
        IF p = 0 THEN EXIT DO
        ch = MID$(s, p + 2, 1)
        IF ch = ">" OR ch = " " OR ch = "/" THEN
            gt = INSTR(p, s, ">")
            IF MID$(s, gt - 1, 1) = "/" THEN
                p = gt
            ELSE
                q = INSTR(gt, s, "</t>")
                IF q = 0 THEN EXIT DO
                buf = buf + MID$(s, gt + 1, q - gt - 1)
                p = q
            END IF
        ELSE
            p = p + 2
        END IF
    LOOP
    DFx_TText$ = DFx_Unxml$(buf)
END FUNCTION

' Column letters of column number n (1 = A, 27 = AA).
FUNCTION DFx_ColName$ (n AS LONG)
    DIM s AS STRING, k AS LONG
    k = n
    DO WHILE k > 0
        s = CHR$(65 + (k - 1) MOD 26) + s
        k = (k - 1) \ 26
    LOOP
    DFx_ColName$ = s
END FUNCTION

' Writes bytes to a file, replacing what was there.
SUB DFx_WriteFile (fileName AS STRING, bytes AS STRING)
    DIM f AS LONG, s AS STRING, tmp AS STRING, e AS LONG
    tmp = DFx_TempName$(fileName)
    f = FREEFILE
    s = bytes
    TRY
        OPEN tmp FOR BINARY AS #f
        PUT #f, , s
        CLOSE #f
    CATCH e
        CLOSE #f
    END TRY
    IF e THEN
        DFx_Remove tmp
        DFx_Fail "cannot write " + fileName
    ELSE
        DFx_Replace tmp, fileName
    END IF
END SUB

' A free name beside fileName: a file is written there first, so the old one
' stays whole until the new one is complete.
FUNCTION DFx_TempName$ (fileName AS STRING)
    DIM k AS LONG
    DO
        k = k + 1
    LOOP WHILE _FILEEXISTS(fileName + ".tmp" + DFx_I$(k))
    DFx_TempName$ = fileName + ".tmp" + DFx_I$(k)
END FUNCTION

' Puts the finished file tmp in the place of fileName.
SUB DFx_Replace (tmp AS STRING, fileName AS STRING)
    DIM e AS LONG, gone AS LONG
    TRY
        IF _FILEEXISTS(fileName) THEN KILL fileName: gone = -1
        NAME tmp AS fileName
    CATCH e
    END TRY
    IF e THEN
        IF gone THEN
            ' the old file is gone already: this is the only copy
            DFx_Fail "cannot write " + fileName + ": the data is in " + tmp
            EXIT SUB
        END IF
        DFx_Remove tmp
        DFx_Fail "cannot write " + fileName + " (is it open in another program?)"
    ELSE
        Core_SetError ""
    END IF
END SUB

SUB DFx_Remove (fileName AS STRING)
    DIM e AS LONG
    TRY
        IF _FILEEXISTS(fileName) THEN KILL fileName
    CATCH e
    END TRY
END SUB

' Splits CSV text (as DF_ToCSV$ writes it) into DFx_Cell: row r, field j is
' DFx_Cell(r * DFx_CellCols + j); row 0 is the header. Returns the number of rows.
FUNCTION DFx_SplitCSV& (text AS STRING)
    DIM p AS LONG, n AS LONG, rowsDone AS LONG, cols AS LONG, fld AS STRING, q AS LONG
    DIM comma AS LONG, lf AS LONG, e AS LONG, ch AS STRING, quote AS STRING, cap AS LONG
    quote = CHR$(34)
    cap = 256
    REDIM DFx_Cell(0 TO cap - 1) AS STRING
    p = 1
    n = 0
    cols = 0
    ' the next comma and line end: searched for again only when passed
    comma = 0
    lf = 0
    DO WHILE p <= LEN(text)
        IF MID$(text, p, 1) = quote THEN
            fld = ""
            q = p + 1
            DO
                e = INSTR(q, text, quote)
                IF e = 0 THEN e = LEN(text) + 1
                fld = fld + MID$(text, q, e - q)
                IF MID$(text, e + 1, 1) = quote THEN
                    fld = fld + quote
                    q = e + 2
                ELSE
                    EXIT DO
                END IF
            LOOP
            p = e + 1
        ELSE
            IF comma < p THEN
                comma = INSTR(p, text, ",")
                IF comma = 0 THEN comma = LEN(text) + 1
            END IF
            IF lf < p THEN
                lf = INSTR(p, text, CHR$(10))
                IF lf = 0 THEN lf = LEN(text) + 1
            END IF
            IF comma > lf THEN e = lf ELSE e = comma
            fld = MID$(text, p, e - p)
            IF RIGHT$(fld, 1) = CHR$(13) THEN fld = LEFT$(fld, LEN(fld) - 1)
            p = e
        END IF
        IF n >= cap THEN
            cap = cap * 2
            REDIM _PRESERVE DFx_Cell(0 TO cap - 1) AS STRING
        END IF
        DFx_Cell(n) = fld
        n = n + 1
        ch = MID$(text, p, 1)
        IF ch = CHR$(13) THEN p = p + 1: ch = MID$(text, p, 1)
        p = p + 1
        IF ch <> "," THEN
            rowsDone = rowsDone + 1
            IF cols = 0 THEN cols = n
        END IF
    LOOP
    IF cols = 0 THEN cols = n
    DFx_CellCols = cols
    DFx_SplitCSV& = rowsDone
END FUNCTION

' ---------------------------------------------------------------- Excel files

' Adds the frame as a sheet of the next workbook DF_SaveSheets writes: a bold
' header row, number columns as numbers, text as shared strings (UTF-8). widths$
' gives the column widths in characters ("12, 30"); "" fits them to the text.
SUB DF_AddSheet (df AS LONG, sheetName AS STRING, OPTIONAL widths AS STRING = "")
    DIM rows AS LONG, cols AS LONG, r AS LONG, j AS LONG, nm AS STRING, csv AS STRING
    DIM x AS STRING, used AS LONG, v AS STRING, idx AS STRING, w AS DOUBLE, k AS LONG, i AS LONG
    DIM ref AS STRING, t AS STRING, rest AS STRING
    nm = sheetName
    IF nm = "" THEN nm = "Sheet" + DFx_I$(DFx_BookCount + 1)
    IF Utf8_Len&(nm) > 31 THEN DFx_Fail "a sheet name has at most 31 characters: " + nm: EXIT SUB
    FOR i = 1 TO LEN(nm)
        IF INSTR("[]:*?/\", MID$(nm, i, 1)) THEN DFx_Fail "a sheet name cannot have [ ] : * ? / \ in it: " + nm: EXIT SUB
    NEXT
    FOR i = 1 TO DFx_BookCount
        IF LCASE$(DFx_BookName(i)) = LCASE$(nm) THEN DFx_Fail "two sheets are named " + nm: EXIT SUB
    NEXT
    csv = DF_ToCSV$(df)
    IF LastError <> "" THEN EXIT SUB
    rows = DFx_SplitCSV&(csv)
    cols = DFx_CellCols
    DIM isNum(0 TO cols) AS LONG, wid(0 TO cols) AS DOUBLE
    FOR j = 0 TO cols - 1
        isNum(j) = (DF_Type$(df, DFx_Cell(j)) = "number")
        wid(j) = Utf8_Len&(DFx_Cell(j)) + 2
    NEXT
    ' widths given
    rest = widths
    j = 0
    DO WHILE LTRIM$(rest) <> "" AND j < cols
        k = INSTR(rest, ",")
        IF k = 0 THEN k = LEN(rest) + 1
        w = VAL(LEFT$(rest, k - 1))
        IF w > 0 THEN wid(j) = -w
        rest = MID$(rest, k + 1)
        j = j + 1
    LOOP
    DFx_Put x, used, "<sheetData>"
    FOR r = 0 TO rows - 1
        DFx_Put x, used, "<row r=" + CHR$(34) + DFx_I$(r + 1) + CHR$(34) + ">"
        FOR j = 0 TO cols - 1
            v = DFx_Cell(r * cols + j)
            ref = " r=" + CHR$(34) + DFx_ColName$(j + 1) + DFx_I$(r + 1) + CHR$(34)
            IF r = 0 THEN ref = ref + " s=" + CHR$(34) + "1" + CHR$(34)
            IF v = "" THEN
                IF r = 0 THEN DFx_Put x, used, "<c" + ref + "/>"
            ELSEIF r > 0 AND isNum(j) THEN
                t = LCASE$(v)
                IF t <> "inf" AND t <> "-inf" THEN DFx_Put x, used, "<c" + ref + "><v>" + v + "</v></c>"
            ELSE
                idx = Dict_Get$(DFx_Strings, v, "")
                IF idx = "" THEN
                    idx = DFx_I$(Dict_Count&(DFx_Strings))
                    Dict_Set DFx_Strings, v, idx
                END IF
                DFx_StringRefs = DFx_StringRefs + 1
                DFx_Put x, used, "<c" + ref + " t=" + CHR$(34) + "s" + CHR$(34) + "><v>" + idx + "</v></c>"
                IF wid(j) > 0 AND r > 0 THEN
                    IF Utf8_Len&(v) + 2 > wid(j) THEN wid(j) = Utf8_Len&(v) + 2
                END IF
            END IF
            IF r > 0 AND isNum(j) AND wid(j) > 0 THEN
                IF LEN(v) + 2 > wid(j) THEN wid(j) = LEN(v) + 2
            END IF
        NEXT
        DFx_Put x, used, "</row>"
    NEXT
    DFx_Put x, used, "</sheetData></worksheet>"
    t = "<?xml version=" + CHR$(34) + "1.0" + CHR$(34) + " encoding=" + CHR$(34) + "UTF-8" + CHR$(34) + " standalone=" + CHR$(34) + "yes" + CHR$(34) + "?>" + CHR$(10)
    t = t + "<worksheet xmlns=" + CHR$(34) + "http://schemas.openxmlformats.org/spreadsheetml/2006/main" + CHR$(34) + ">"
    IF cols > 0 THEN
        t = t + "<dimension ref=" + CHR$(34) + "A1:" + DFx_ColName$(cols) + DFx_I$(rows) + CHR$(34) + "/>"
        t = t + "<cols>"
        FOR j = 0 TO cols - 1
            w = ABS(wid(j))
            IF wid(j) > 0 THEN
                IF w < 8 THEN w = 8
                IF w > 60 THEN w = 60
            END IF
            t = t + "<col min=" + CHR$(34) + DFx_I$(j + 1) + CHR$(34) + " max=" + CHR$(34) + DFx_I$(j + 1) + CHR$(34) + " width=" + CHR$(34) + LTRIM$(STR$(w)) + CHR$(34) + " customWidth=" + CHR$(34) + "1" + CHR$(34) + "/>"
        NEXT
        t = t + "</cols>"
    END IF
    DFx_BookCount = DFx_BookCount + 1
    REDIM _PRESERVE DFx_BookName(1 TO DFx_BookCount) AS STRING
    REDIM _PRESERVE DFx_BookXml(1 TO DFx_BookCount) AS STRING
    DFx_BookName(DFx_BookCount) = nm
    DFx_BookXml(DFx_BookCount) = t + LEFT$(x, used)
END SUB

' Writes the sheets added with DF_AddSheet as one .xlsx file, in the order they
' were added, and starts a new workbook (also when the file cannot be written).
SUB DF_SaveSheets (fileName AS STRING)
    DIM z AS LONG, i AS LONG, q AS STRING, head AS STRING, s AS STRING, used AS LONG, k AS STRING
    DIM ns AS STRING, rel AS STRING, tmp AS STRING
    IF DFx_BookCount = 0 THEN DFx_Fail "no sheet to save (DF_AddSheet adds one)": EXIT SUB
    q = CHR$(34)
    head = "<?xml version=" + q + "1.0" + q + " encoding=" + q + "UTF-8" + q + " standalone=" + q + "yes" + q + "?>" + CHR$(10)
    ns = "http://schemas.openxmlformats.org/"
    rel = ns + "officeDocument/2006/relationships"
    tmp = DFx_TempName$(fileName)
    z = Zip_Create&(tmp)
    IF z = 0 THEN
        k = LastError
        DFx_ClearBook
        DFx_Fail fileName + ": " + k
        EXIT SUB
    END IF
    ' [Content_Types].xml
    s = head + "<Types xmlns=" + q + ns + "package/2006/content-types" + q + ">"
    s = s + "<Default Extension=" + q + "rels" + q + " ContentType=" + q + "application/vnd.openxmlformats-package.relationships+xml" + q + "/>"
    s = s + "<Default Extension=" + q + "xml" + q + " ContentType=" + q + "application/xml" + q + "/>"
    s = s + "<Override PartName=" + q + "/xl/workbook.xml" + q + " ContentType=" + q + "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml" + q + "/>"
    FOR i = 1 TO DFx_BookCount
        s = s + "<Override PartName=" + q + "/xl/worksheets/sheet" + DFx_I$(i) + ".xml" + q + " ContentType=" + q + "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml" + q + "/>"
    NEXT
    s = s + "<Override PartName=" + q + "/xl/styles.xml" + q + " ContentType=" + q + "application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml" + q + "/>"
    s = s + "<Override PartName=" + q + "/xl/sharedStrings.xml" + q + " ContentType=" + q + "application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml" + q + "/>"
    s = s + "</Types>"
    Zip_Write z, "[Content_Types].xml", s
    ' _rels/.rels
    s = head + "<Relationships xmlns=" + q + ns + "package/2006/relationships" + q + ">"
    s = s + "<Relationship Id=" + q + "rId1" + q + " Type=" + q + rel + "/officeDocument" + q + " Target=" + q + "xl/workbook.xml" + q + "/></Relationships>"
    Zip_Write z, "_rels/.rels", s
    ' xl/workbook.xml
    s = head + "<workbook xmlns=" + q + ns + "spreadsheetml/2006/main" + q + " xmlns:r=" + q + rel + q + "><sheets>"
    FOR i = 1 TO DFx_BookCount
        s = s + "<sheet name=" + q + DFx_Xml$(DFx_BookName(i)) + q + " sheetId=" + q + DFx_I$(i) + q + " r:id=" + q + "rId" + DFx_I$(i) + q + "/>"
    NEXT
    s = s + "</sheets></workbook>"
    Zip_Write z, "xl/workbook.xml", s
    ' xl/_rels/workbook.xml.rels
    s = head + "<Relationships xmlns=" + q + ns + "package/2006/relationships" + q + ">"
    FOR i = 1 TO DFx_BookCount
        s = s + "<Relationship Id=" + q + "rId" + DFx_I$(i) + q + " Type=" + q + rel + "/worksheet" + q + " Target=" + q + "worksheets/sheet" + DFx_I$(i) + ".xml" + q + "/>"
    NEXT
    s = s + "<Relationship Id=" + q + "rId" + DFx_I$(DFx_BookCount + 1) + q + " Type=" + q + rel + "/styles" + q + " Target=" + q + "styles.xml" + q + "/>"
    s = s + "<Relationship Id=" + q + "rId" + DFx_I$(DFx_BookCount + 2) + q + " Type=" + q + rel + "/sharedStrings" + q + " Target=" + q + "sharedStrings.xml" + q + "/>"
    s = s + "</Relationships>"
    Zip_Write z, "xl/_rels/workbook.xml.rels", s
    ' xl/styles.xml: style 1 is the bold header
    s = head + "<styleSheet xmlns=" + q + ns + "spreadsheetml/2006/main" + q + ">"
    s = s + "<fonts count=" + q + "2" + q + "><font><sz val=" + q + "11" + q + "/><name val=" + q + "Calibri" + q + "/></font>"
    s = s + "<font><b/><sz val=" + q + "11" + q + "/><name val=" + q + "Calibri" + q + "/></font></fonts>"
    s = s + "<fills count=" + q + "2" + q + "><fill><patternFill patternType=" + q + "none" + q + "/></fill><fill><patternFill patternType=" + q + "gray125" + q + "/></fill></fills>"
    s = s + "<borders count=" + q + "1" + q + "><border><left/><right/><top/><bottom/><diagonal/></border></borders>"
    s = s + "<cellStyleXfs count=" + q + "1" + q + "><xf numFmtId=" + q + "0" + q + " fontId=" + q + "0" + q + " fillId=" + q + "0" + q + " borderId=" + q + "0" + q + "/></cellStyleXfs>"
    s = s + "<cellXfs count=" + q + "2" + q + "><xf numFmtId=" + q + "0" + q + " fontId=" + q + "0" + q + " fillId=" + q + "0" + q + " borderId=" + q + "0" + q + " xfId=" + q + "0" + q + "/>"
    s = s + "<xf numFmtId=" + q + "0" + q + " fontId=" + q + "1" + q + " fillId=" + q + "0" + q + " borderId=" + q + "0" + q + " xfId=" + q + "0" + q + " applyFont=" + q + "1" + q + "/></cellXfs>"
    s = s + "<cellStyles count=" + q + "1" + q + "><cellStyle name=" + q + "Normal" + q + " xfId=" + q + "0" + q + " builtinId=" + q + "0" + q + "/></cellStyles></styleSheet>"
    Zip_Write z, "xl/styles.xml", s
    ' xl/sharedStrings.xml
    s = ""
    used = 0
    DFx_Put s, used, head + "<sst xmlns=" + q + ns + "spreadsheetml/2006/main" + q + " count=" + q + DFx_I$(DFx_StringRefs) + q + " uniqueCount=" + q + DFx_I$(Dict_Count&(DFx_Strings)) + q + ">"
    FOR i = 0 TO Dict_Count&(DFx_Strings) - 1
        k = Dict_Key$(DFx_Strings, i)
        IF LEFT$(k, 1) = " " OR RIGHT$(k, 1) = " " OR INSTR(k, CHR$(10)) OR INSTR(k, CHR$(9)) THEN
            DFx_Put s, used, "<si><t xml:space=" + q + "preserve" + q + ">" + DFx_Xml$(k) + "</t></si>"
        ELSE
            DFx_Put s, used, "<si><t>" + DFx_Xml$(k) + "</t></si>"
        END IF
    NEXT
    DFx_Put s, used, "</sst>"
    Zip_Write z, "xl/sharedStrings.xml", LEFT$(s, used)
    FOR i = 1 TO DFx_BookCount
        Zip_Write z, "xl/worksheets/sheet" + DFx_I$(i) + ".xml", DFx_BookXml(i)
    NEXT
    Zip_Close z
    k = LastError
    DFx_ClearBook
    IF k <> "" THEN
        DFx_Remove tmp
        DFx_Fail fileName + ": " + k
    ELSE
        DFx_Replace tmp, fileName
    END IF
END SUB

SUB DFx_ClearBook ()
    DFx_BookCount = 0
    REDIM DFx_BookName(1 TO 1) AS STRING
    REDIM DFx_BookXml(1 TO 1) AS STRING
    Dict_Clear DFx_Strings
    DFx_StringRefs = 0
END SUB

' Writes the frame as an .xlsx file with one sheet (see DF_AddSheet). Sheets
' waiting for DF_SaveSheets keep waiting.
SUB DF_SaveXLSX (df AS LONG, fileName AS STRING, OPTIONAL sheetName AS STRING = "Sheet1", OPTIONAL widths AS STRING = "")
    DIM n AS LONG, i AS LONG, refs AS LONG, was AS LONG, k AS STRING
    DIM strs AS Dict, fresh AS Dict
    ' put the waiting sheets and their strings aside
    n = DFx_BookCount
    DIM nms(0 TO n) AS STRING, xmls(0 TO n) AS STRING
    FOR i = 1 TO n
        nms(i) = DFx_BookName(i): xmls(i) = DFx_BookXml(i)
    NEXT
    strs = DFx_Strings
    refs = DFx_StringRefs
    DFx_Strings = fresh
    DFx_BookCount = 0
    DFx_StringRefs = 0
    ' an error must not stop the program before they are back
    was = DFx_Lenient
    DFx_Lenient = 1
    DF_AddSheet df, sheetName, widths
    IF DFx_BookCount > 0 THEN DF_SaveSheets fileName
    k = LastError
    DFx_Lenient = was
    Dict_Free DFx_Strings
    DFx_Strings = strs
    DFx_StringRefs = refs
    DFx_BookCount = n
    REDIM DFx_BookName(1 TO n + 1) AS STRING
    REDIM DFx_BookXml(1 TO n + 1) AS STRING
    FOR i = 1 TO n
        DFx_BookName(i) = nms(i): DFx_BookXml(i) = xmls(i)
    NEXT
    IF k <> "" THEN DFx_Fail k
END SUB

' XML with the prefix of its root element taken off all tags: <x:sst> as
' <sst>. Some programs (those of the Open XML SDK) write every tag with one.
FUNCTION DFx_NoPrefix$ (xml AS STRING, root AS STRING)
    DIM p AS LONG, q AS LONG, pre AS STRING, start AS LONG, n AS LONG, buf AS STRING, used AS LONG
    DFx_NoPrefix$ = xml
    p = INSTR(xml, ":" + root)
    q = p - 1
    DO WHILE q > 0
        IF INSTR("<> /=" + CHR$(34) + "'", MID$(xml, q, 1)) THEN EXIT DO
        q = q - 1
    LOOP
    IF q < 1 THEN EXIT FUNCTION
    IF MID$(xml, q, 1) <> "<" THEN EXIT FUNCTION
    pre = MID$(xml, q + 1, p - q)
    n = LEN(pre)
    start = 1
    p = INSTR(xml, "<")
    DO WHILE p
        IF MID$(xml, p + 1, 1) = "/" THEN p = p + 1
        IF MID$(xml, p + 1, n) = pre THEN
            DFx_Put buf, used, MID$(xml, start, p - start + 1)
            start = p + n + 1
        END IF
        p = INSTR(p + 1, xml, "<")
    LOOP
    DFx_Put buf, used, MID$(xml, start)
    DFx_NoPrefix$ = LEFT$(buf, used)
END FUNCTION

' Reads the workbook of an xlsx file into DFx_Sheet (names) and DFx_SheetPath
' (members); returns the number of sheets (0 and LastError when it is not one).
FUNCTION DFx_Workbook& (fileName AS STRING)
    DIM wb AS STRING, rels AS STRING, p AS LONG, gt AS LONG, tag AS STRING, n AS LONG
    DIM rid AS STRING, target AS STRING, i AS LONG, q AS LONG, k AS LONG, ch AS STRING
    IF NOT _FILEEXISTS(fileName) THEN DFx_Fail fileName + ": file not found": EXIT FUNCTION
    wb = Zip_Read$(fileName, "xl/workbook.xml")
    IF LastError <> "" OR wb = "" THEN DFx_Fail fileName + ": not an xlsx file (" + LastError + ")": EXIT FUNCTION
    rels = Zip_Read$(fileName, "xl/_rels/workbook.xml.rels")
    REDIM DFx_Sheet(1 TO 1) AS STRING
    REDIM DFx_SheetPath(1 TO 1) AS STRING
    p = 1
    DO
        ' <sheet ...> or <x:sheet ...>
        p = INSTR(p, wb, "sheet ")
        IF p = 0 THEN EXIT DO
        IF p = 1 THEN p = 2
        ch = MID$(wb, p - 1, 1)
        IF ch <> "<" AND ch <> ":" THEN p = p + 6: _CONTINUE
        gt = INSTR(p, wb, ">")
        tag = MID$(wb, p, gt - p + 1)
        n = n + 1
        REDIM _PRESERVE DFx_Sheet(1 TO n) AS STRING
        REDIM _PRESERVE DFx_SheetPath(1 TO n) AS STRING
        DFx_Sheet(n) = DFx_Attr$(tag, "name")
        ' r:id, whatever the prefix
        rid = ""
        q = INSTR(tag, ":id=")
        IF q THEN
            k = INSTR(q + 5, tag, MID$(tag, q + 4, 1))
            rid = MID$(tag, q + 5, k - q - 5)
        END IF
        target = "worksheets/sheet" + DFx_I$(n) + ".xml"
        i = 1
        DO
            i = INSTR(i, rels, "<Relationship ")
            IF i = 0 THEN EXIT DO
            k = INSTR(i, rels, ">")
            IF DFx_Attr$(MID$(rels, i, k - i + 1), "Id") = rid THEN target = DFx_Attr$(MID$(rels, i, k - i + 1), "Target"): EXIT DO
            i = k
        LOOP
        IF LEFT$(target, 1) = "/" THEN target = MID$(target, 2) ELSE target = "xl/" + target
        DFx_SheetPath(n) = target
        p = gt
    LOOP
    ' shared strings, if any
    DFx_SstPath = ""
    i = 1
    DO
        i = INSTR(i, rels, "<Relationship ")
        IF i = 0 THEN EXIT DO
        k = INSTR(i, rels, ">")
        tag = MID$(rels, i, k - i + 1)
        IF RIGHT$(DFx_Attr$(tag, "Type"), 14) = "/sharedStrings" THEN
            target = DFx_Attr$(tag, "Target")
            IF LEFT$(target, 1) = "/" THEN DFx_SstPath = MID$(target, 2) ELSE DFx_SstPath = "xl/" + target
        END IF
        i = k
    LOOP
    Core_SetError ""
    DFx_Workbook& = n
END FUNCTION

' The sheet names of an xlsx file, one per line (CHR$(10) between them).
FUNCTION DF_XLSXSheets$ (fileName AS STRING)
    DIM n AS LONG, i AS LONG, s AS STRING
    n = DFx_Workbook&(fileName)
    FOR i = 1 TO n
        IF i > 1 THEN s = s + CHR$(10)
        s = s + DFx_Sheet(i)
    NEXT
    DF_XLSXSheets$ = s
END FUNCTION

' Reads a sheet of an xlsx file (the first one, or the one named sheetName$): the
' first row holds the column names (header = 0 if it does not). Numbers become
' number columns as in DF_ReadCSV&; text cells (shared or inline strings) stay
' text, also "007" and "None" (only beside numbers is N/A or the like missing);
' TRUE and FALSE cells the texts TRUE and FALSE; empty and error cells are
' missing. Dates stay numbers (days since 1900, as Excel keeps them).
FUNCTION DF_ReadXLSX& (fileName AS STRING, OPTIONAL sheetName AS STRING = "", OPTIONAL header AS LONG = -1)
    DIM n AS LONG, i AS LONG, pick AS LONG, xml AS STRING, sst AS STRING, ns AS LONG
    DIM p AS LONG, q AS LONG, gt AS LONG, tag AS STRING, nm AS STRING, inner AS STRING, ch AS STRING
    DIM curRow AS LONG, curCol AS LONG, ref AS STRING, t AS STRING, v AS STRING, kind AS LONG
    DIM cells AS LONG, cap AS LONG, minR AS LONG, maxR AS LONG, minC AS LONG, maxC AS LONG
    DIM nr AS LONG, nc AS LONG, csv AS STRING, used AS LONG, j AS LONG, k AS LONG, stopAt AS LONG
    DIM area AS DOUBLE
    n = DFx_Workbook&(fileName)
    IF n = 0 THEN
        IF LastError = "" THEN DFx_Fail fileName + ": the workbook has no sheet"
        EXIT FUNCTION
    END IF
    pick = 1
    IF sheetName <> "" THEN
        pick = 0
        FOR i = 1 TO n
            IF DFx_Sheet(i) = sheetName THEN pick = i: EXIT FOR
        NEXT
        IF pick = 0 THEN DFx_Fail fileName + ": no sheet named " + sheetName: EXIT FUNCTION
    END IF
    xml = Zip_Read$(fileName, DFx_SheetPath(pick))
    IF LastError <> "" THEN DFx_Fail fileName + ": " + LastError: EXIT FUNCTION
    xml = DFx_NoPrefix$(xml, "worksheet")
    ' shared strings
    ns = 0
    REDIM DFx_Sst(0 TO 0) AS STRING
    IF DFx_SstPath <> "" THEN
        sst = DFx_NoPrefix$(Zip_Read$(fileName, DFx_SstPath), "sst")
        Core_SetError ""
        p = 1
        DO
            p = INSTR(p, sst, "<si")
            IF p = 0 THEN EXIT DO
            ch = MID$(sst, p + 3, 1)
            IF ch = ">" OR ch = " " OR ch = "/" THEN
                gt = INSTR(p, sst, ">")
                IF MID$(sst, gt - 1, 1) = "/" THEN
                    inner = ""
                    q = gt
                ELSE
                    q = INSTR(gt, sst, "</si>")
                    IF q = 0 THEN EXIT DO
                    inner = MID$(sst, gt + 1, q - gt - 1)
                END IF
                IF ns > UBOUND(DFx_Sst) THEN REDIM _PRESERVE DFx_Sst(0 TO ns * 2) AS STRING
                DFx_Sst(ns) = DFx_TText$(inner)
                ns = ns + 1
                p = q
            ELSE
                p = p + 3
            END IF
        LOOP
    END IF
    ' cells
    cap = 256
    REDIM DFx_CellR(0 TO cap - 1) AS LONG
    REDIM DFx_CellC(0 TO cap - 1) AS LONG
    REDIM DFx_CellK(0 TO cap - 1) AS LONG
    REDIM DFx_Cell(0 TO cap - 1) AS STRING
    minR = 2147483647: minC = 2147483647
    p = INSTR(xml, "<sheetData")
    stopAt = INSTR(xml, "</sheetData>")
    IF stopAt = 0 THEN stopAt = LEN(xml)
    DO WHILE p > 0 AND p < stopAt
        p = INSTR(p + 1, xml, "<")
        IF p = 0 OR p >= stopAt THEN EXIT DO
        gt = INSTR(p, xml, ">")
        IF gt = 0 THEN EXIT DO
        tag = MID$(xml, p, gt - p + 1)
        q = 2
        DO WHILE q < LEN(tag)
            ch = MID$(tag, q, 1)
            IF ch = " " OR ch = ">" OR ch = "/" OR ch = CHR$(9) OR ch = CHR$(10) OR ch = CHR$(13) THEN EXIT DO
            q = q + 1
        LOOP
        nm = MID$(tag, 2, q - 2)
        IF INSTR(nm, ":") THEN nm = MID$(nm, INSTR(nm, ":") + 1)
        IF nm = "row" THEN
            ref = DFx_Attr$(tag, "r")
            IF ref <> "" THEN curRow = VAL(ref) ELSE curRow = curRow + 1
            curCol = 0
        ELSEIF nm = "c" THEN
            ref = DFx_Attr$(tag, "r")
            IF ref <> "" THEN
                curCol = 0
                FOR k = 1 TO LEN(ref)
                    j = ASC(UCASE$(ref), k)
                    IF j < 65 OR j > 90 THEN EXIT FOR
                    curCol = curCol * 26 + j - 64
                NEXT
                IF k <= LEN(ref) THEN curRow = VAL(MID$(ref, k))
            ELSE
                curCol = curCol + 1
            END IF
            IF curRow = 0 THEN curRow = 1
            t = DFx_Attr$(tag, "t")
            inner = ""
            IF RIGHT$(tag, 2) <> "/>" THEN
                q = INSTR(gt, xml, "</c>")
                IF q = 0 THEN EXIT DO
                inner = MID$(xml, gt + 1, q - gt - 1)
                gt = q + 3
            END IF
            v = ""
            q = INSTR(inner, "<v")
            IF q THEN
                k = INSTR(q, inner, ">")
                IF MID$(inner, k - 1, 1) <> "/" THEN v = MID$(inner, k + 1, INSTR(k, inner, "</v>") - k - 1)
            END IF
            kind = 0
            SELECT CASE t
                CASE "s"
                    j = VAL(v)
                    IF v <> "" AND j >= 0 AND j < ns THEN v = DFx_Sst(j): kind = 2
                CASE "inlineStr"
                    v = DFx_TText$(inner): kind = 2
                CASE "b"
                    IF v <> "" THEN
                        kind = 2
                        IF VAL(v) <> 0 THEN v = "TRUE" ELSE v = "FALSE"
                    END IF
                CASE "e"
                    v = ""
                CASE "str", "d"
                    v = DFx_Unxml$(v): kind = 2
                CASE ELSE
                    IF LTRIM$(v) <> "" THEN kind = 1
            END SELECT
            IF kind > 0 AND (kind = 1 OR v <> "") THEN
                IF cells >= cap THEN
                    cap = cap * 2
                    REDIM _PRESERVE DFx_CellR(0 TO cap - 1) AS LONG
                    REDIM _PRESERVE DFx_CellC(0 TO cap - 1) AS LONG
                    REDIM _PRESERVE DFx_CellK(0 TO cap - 1) AS LONG
                    REDIM _PRESERVE DFx_Cell(0 TO cap - 1) AS STRING
                END IF
                DFx_CellR(cells) = curRow: DFx_CellC(cells) = curCol
                DFx_CellK(cells) = kind: DFx_Cell(cells) = v
                cells = cells + 1
                IF curRow < minR THEN minR = curRow
                IF curRow > maxR THEN maxR = curRow
                IF curCol < minC THEN minC = curCol
                IF curCol > maxC THEN maxC = curCol
            END IF
        END IF
        p = gt
    LOOP
    IF cells = 0 THEN DFx_Fail fileName + ": the sheet " + DFx_Sheet(pick) + " is empty": EXIT FUNCTION
    nr = maxR - minR + 1
    nc = maxC - minC + 1
    area = CDBL(nr) * nc
    IF area > 20000000 AND area > 10# * cells THEN
        DFx_Fail fileName + ": the cells of the sheet " + DFx_Sheet(pick) + " are too far apart (" + DFx_I$(nr) + " rows, " + DFx_I$(nc) + " columns)"
        EXIT FUNCTION
    END IF
    DIM grid(0 TO nr * nc - 1) AS STRING
    FOR i = 0 TO cells - 1
        v = DFx_Cell(i)
        IF DFx_CellK(i) = 2 THEN
            ' text: always quoted, so commas and line breaks stay in the cell
            k = INSTR(v, CHR$(34))
            DO WHILE k
                v = LEFT$(v, k) + MID$(v, k)
                k = INSTR(k + 2, v, CHR$(34))
            LOOP
            v = CHR$(34) + v + CHR$(34)
        ELSE
            v = LTRIM$(RTRIM$(v))
        END IF
        grid((DFx_CellR(i) - minR) * nc + DFx_CellC(i) - minC) = v
    NEXT
    FOR i = 0 TO nr - 1
        FOR j = 0 TO nc - 1
            IF j > 0 THEN DFx_Put csv, used, ","
            DFx_Put csv, used, grid(i * nc + j)
        NEXT
        DFx_Put csv, used, CHR$(10)
    NEXT
    csv = LEFT$(csv, used)
    DF_ReadXLSX& = DFx_H&(DFx_ReadText&(DFx_Clean$(csv), ",", header, -1))
END FUNCTION

' ---------------------------------------------------------------- charts

' A new chart; returns its handle. kind$ is "line", "bar" (bars side by side),
' "stacked" (bars on top of each other), "scatter", "pie" or "hist" (a histogram
' of the values). Add the data with DF_ChartFrame, DF_ChartSeries or DF_ChartXY,
' then DF_ChartSave writes it as SVG or PNG.
FUNCTION DF_Chart& (kind AS STRING, OPTIONAL title AS STRING = "")
    DIM k AS STRING, c AS LONG, i AS LONG
    k = LCASE$(LTRIM$(RTRIM$(kind)))
    SELECT CASE k
        CASE "line", "bar", "stacked", "scatter", "pie", "hist"
        CASE "stacked bar", "stackedbar", "barstacked", "bar stacked"
            k = "stacked"
        CASE "histogram"
            k = "hist"
        CASE ELSE
            DFx_Fail "unknown chart kind " + kind + " (line, bar, stacked, scatter, pie or hist)"
            EXIT FUNCTION
    END SELECT
    FOR i = 1 TO DFx_ChCount
        IF DFx_ChLive(i) = 0 THEN c = i: EXIT FOR
    NEXT
    IF c = 0 THEN
        DFx_ChCount = DFx_ChCount + 1
        c = DFx_ChCount
        REDIM _PRESERVE DFx_ChKind(1 TO c) AS STRING
        REDIM _PRESERVE DFx_ChTitle(1 TO c) AS STRING
        REDIM _PRESERVE DFx_ChXLab(1 TO c) AS STRING
        REDIM _PRESERVE DFx_ChYLab(1 TO c) AS STRING
        REDIM _PRESERVE DFx_ChCats(1 TO c) AS STRING
        REDIM _PRESERVE DFx_ChColors(1 TO c) AS STRING
        REDIM _PRESERVE DFx_ChW(1 TO c) AS LONG
        REDIM _PRESERVE DFx_ChH(1 TO c) AS LONG
        REDIM _PRESERVE DFx_ChLegend(1 TO c) AS LONG
        REDIM _PRESERVE DFx_ChBins(1 TO c) AS LONG
        REDIM _PRESERVE DFx_ChLive(1 TO c) AS LONG
    END IF
    DFx_ChLive(c) = -1
    DFx_ChKind(c) = k
    DFx_ChTitle(c) = title
    DFx_ChXLab(c) = ""
    DFx_ChYLab(c) = ""
    DFx_ChCats(c) = ""
    DFx_ChColors(c) = ""
    DFx_ChW(c) = 640
    DFx_ChH(c) = 400
    DFx_ChLegend(c) = 1
    DFx_ChBins(c) = 10
    DF_Chart& = c
END FUNCTION

' -1 when c is a chart; else the error.
FUNCTION DFx_ChOk& (c AS LONG)
    IF c >= 1 AND c <= DFx_ChCount THEN
        IF DFx_ChLive(c) THEN DFx_ChOk& = -1: EXIT FUNCTION
    END IF
    DFx_Fail "no chart " + DFx_I$(c)
END FUNCTION

' The size of the picture in pixels (640 x 400 by default).
SUB DF_ChartSize (c AS LONG, w AS LONG, h AS LONG)
    IF DFx_ChOk&(c) = 0 THEN EXIT SUB
    IF w < 120 OR h < 80 OR w > 8000 OR h > 8000 THEN DFx_Fail "a chart is 120 x 80 to 8000 x 8000 pixels": EXIT SUB
    DFx_ChW(c) = w
    DFx_ChH(c) = h
END SUB

SUB DF_ChartTitle (c AS LONG, title AS STRING)
    IF DFx_ChOk&(c) = 0 THEN EXIT SUB
    DFx_ChTitle(c) = title
END SUB

' The names of the axes ("" leaves one out).
SUB DF_ChartLabels (c AS LONG, xLabel AS STRING, yLabel AS STRING)
    IF DFx_ChOk&(c) = 0 THEN EXIT SUB
    DFx_ChXLab(c) = xLabel
    DFx_ChYLab(c) = yLabel
END SUB

' Shows the legend (-1), hides it (0), or shows it when there are several series
' or a pie (1, the default).
SUB DF_ChartLegend (c AS LONG, show AS LONG)
    IF DFx_ChOk&(c) = 0 THEN EXIT SUB
    DFx_ChLegend(c) = show
END SUB

' The colors of the series (pie: of the slices), in order: "#4e79a7, #f28e2b, red".
' Missing ones come from the default palette. A color is #rgb, #rrggbb or a
' basic name (black white red green blue yellow orange purple gray brown pink
' cyan magenta navy teal).
SUB DF_ChartColors (c AS LONG, colors AS STRING)
    DIM p AS LONG, k AS LONG, one AS STRING
    IF DFx_ChOk&(c) = 0 THEN EXIT SUB
    p = 1
    DO WHILE p <= LEN(colors)
        k = INSTR(p, colors, ",")
        IF k = 0 THEN k = LEN(colors) + 1
        one = LTRIM$(RTRIM$(MID$(colors, p, k - p)))
        IF one <> "" THEN
            IF DFx_Hex$(one) = "" THEN DFx_Fail "unknown color " + one + " (#rgb, #rrggbb or a basic name such as red)": EXIT SUB
        END IF
        p = k + 1
    LOOP
    DFx_ChColors(c) = colors
END SUB

' The number of bars of a histogram (10 by default).
SUB DF_ChartBins (c AS LONG, bins AS LONG)
    IF DFx_ChOk&(c) = 0 THEN EXIT SUB
    IF bins < 1 OR bins > 1000 THEN DFx_Fail "a histogram has 1 to 1000 bins": EXIT SUB
    DFx_ChBins(c) = bins
END SUB

' The names on the x axis of a bar or line chart, or of the slices of a pie, one
' per line (CHR$(10) between them, as DF_Unique$ gives them).
SUB DF_ChartCategories (c AS LONG, labels AS STRING)
    IF DFx_ChOk&(c) = 0 THEN EXIT SUB
    DFx_ChCats(c) = labels
END SUB

SUB DFx_AddSeries (c AS LONG, seriesName AS STRING, xs AS STRING, ys AS STRING)
    DIM s AS LONG
    DFx_SeCount = DFx_SeCount + 1
    s = DFx_SeCount
    REDIM _PRESERVE DFx_SeChart(1 TO s) AS LONG
    REDIM _PRESERVE DFx_SeName(1 TO s) AS STRING
    REDIM _PRESERVE DFx_SeX(1 TO s) AS STRING
    REDIM _PRESERVE DFx_SeY(1 TO s) AS STRING
    DFx_SeChart(s) = c
    DFx_SeName(s) = seriesName
    DFx_SeX(s) = xs
    DFx_SeY(s) = ys
END SUB

' Adds a series of values from an array (the whole array, LBOUND to UBOUND). A
' bar, line or pie chart puts value k at category k; a histogram counts them.
SUB DF_ChartSeries (c AS LONG, seriesName AS STRING, values() AS DOUBLE)
    DIM i AS LONG, ys AS STRING, used AS LONG
    IF DFx_ChOk&(c) = 0 THEN EXIT SUB
    FOR i = LBOUND(values) TO UBOUND(values)
        DFx_Put ys, used, MKD$(values(i))
    NEXT
    DFx_AddSeries c, seriesName, "", LEFT$(ys, used)
END SUB

' Adds a series of points (x, y) from two arrays, for a line or scatter chart
' with numbers on the x axis.
SUB DF_ChartXY (c AS LONG, seriesName AS STRING, xs() AS DOUBLE, ys() AS DOUBLE)
    DIM i AS LONG, n AS LONG, a AS STRING, b AS STRING, ua AS LONG, ub AS LONG
    IF DFx_ChOk&(c) = 0 THEN EXIT SUB
    n = UBOUND(xs) - LBOUND(xs) + 1
    IF UBOUND(ys) - LBOUND(ys) + 1 < n THEN n = UBOUND(ys) - LBOUND(ys) + 1
    FOR i = 0 TO n - 1
        DFx_Put a, ua, MKD$(xs(LBOUND(xs) + i))
        DFx_Put b, ub, MKD$(ys(LBOUND(ys) + i))
    NEXT
    DFx_AddSeries c, seriesName, LEFT$(a, ua), LEFT$(b, ub)
END SUB

' Adds the columns yCols$ of a frame as series ("sales, cost"; one series per
' column, named after it). xCol$ gives the x axis: a text column names the
' categories (bar, line, pie), a number column places the points of a line or
' scatter chart; "" numbers the rows 0, 1, 2, ... A histogram needs no xCol$.
SUB DF_ChartFrame (c AS LONG, df AS LONG, xCol AS STRING, yCols AS STRING)
    DIM t AS LONG, rows AS LONG, cols AS LONG, j AS LONG, r AS LONG, ys AS STRING, used AS LONG
    DIM xs AS STRING, ux AS LONG, cats AS STRING, numX AS LONG, k AS STRING, nm AS STRING
    IF DFx_ChOk&(c) = 0 THEN EXIT SUB
    k = DFx_ChKind(c)
    IF xCol <> "" AND k <> "hist" THEN
        t = DF_Select&(df, xCol)
        IF t = 0 THEN EXIT SUB
        rows = DFx_SplitCSV&(DF_ToCSV$(t)) - 1
        numX = (DF_Type$(t, DFx_Cell(0)) = "number") AND (k = "line" OR k = "scatter")
        DF_Free t
        IF k = "scatter" AND numX = 0 THEN DFx_Fail "a scatter chart needs a number column for x": EXIT SUB
        IF numX THEN
            FOR r = 1 TO rows
                DFx_Put xs, ux, MKD$(DFx_Val#(DFx_Cell(r * DFx_CellCols)))
            NEXT
            xs = LEFT$(xs, ux)
        ELSE
            FOR r = 1 TO rows
                IF r > 1 THEN cats = cats + CHR$(10)
                cats = cats + DFx_Cell(r * DFx_CellCols)
            NEXT
            DFx_ChCats(c) = cats
        END IF
    ELSEIF k = "scatter" THEN
        DFx_Fail "a scatter chart needs a number column for x"
        EXIT SUB
    END IF
    t = DF_Select&(df, yCols)
    IF t = 0 THEN EXIT SUB
    rows = DFx_SplitCSV&(DF_ToCSV$(t)) - 1
    cols = DFx_CellCols
    FOR j = 0 TO cols - 1
        nm = DFx_Cell(j)
        IF DF_Type$(t, nm) <> "number" THEN
            DF_Free t
            DFx_Fail "the column " + nm + " holds text; a chart needs numbers"
            EXIT SUB
        END IF
    NEXT
    DF_Free t
    IF xCol = "" AND k <> "hist" AND k <> "scatter" AND DFx_ChCats(c) = "" THEN
        FOR r = 0 TO rows - 1
            IF r > 0 THEN cats = cats + CHR$(10)
            cats = cats + DFx_I$(r)
        NEXT
        DFx_ChCats(c) = cats
    END IF
    FOR j = 0 TO cols - 1
        ys = ""
        used = 0
        FOR r = 1 TO rows
            DFx_Put ys, used, MKD$(DFx_Val#(DFx_Cell(r * cols + j)))
        NEXT
        DFx_AddSeries c, DFx_Cell(j), xs, LEFT$(ys, used)
    NEXT
END SUB

' Frees a chart and its data.
SUB DF_ChartFree (c AS LONG)
    DIM s AS LONG
    IF c < 1 OR c > DFx_ChCount THEN EXIT SUB
    DFx_ChLive(c) = 0
    FOR s = 1 TO DFx_SeCount
        IF DFx_SeChart(s) = c THEN DFx_SeChart(s) = 0: DFx_SeX(s) = "": DFx_SeY(s) = ""
    NEXT
END SUB

' The chart as SVG text (UTF-8; texts are <text> elements, so any script shows).
FUNCTION DF_ChartSVG$ (c AS LONG)
    IF DFx_ChOk&(c) = 0 THEN EXIT FUNCTION
    DFx_Render c, 1
    DF_ChartSVG$ = LEFT$(DFx_Out, DFx_OutN)
    DFx_Out = ""
END FUNCTION

' Writes the chart to a file: fileName$ ends in .svg or .png. PNG text uses the
' built-in 8 x 16 font (code page 437: Latin letters, no Thai; SVG has every script).
SUB DF_ChartSave (c AS LONG, fileName AS STRING)
    DIM ext AS STRING
    IF DFx_ChOk&(c) = 0 THEN EXIT SUB
    ext = LCASE$(RIGHT$(fileName, 4))
    IF ext = ".svg" THEN
        DFx_WriteFile fileName, DF_ChartSVG$(c)
    ELSEIF ext = ".png" THEN
        DFx_Render c, 2
        DFx_WriteFile fileName, DFx_Png$(DFx_Img)
        _FREEIMAGE DFx_Img
        DFx_Img = 0
    ELSE
        DFx_Fail "a chart is saved as .svg or .png, not " + fileName
    END IF
END SUB

' A chart of a frame in one call: DF_Plot df, "bar", "city", "sales", "sales.png".
' The axes are named after the columns.
SUB DF_Plot (df AS LONG, kind AS STRING, xCol AS STRING, yCols AS STRING, fileName AS STRING, OPTIONAL title AS STRING = "")
    DIM c AS LONG, k AS STRING
    c = DF_Chart&(kind, title)
    IF c = 0 THEN EXIT SUB
    k = DFx_ChKind(c)
    IF k = "hist" THEN
        DF_ChartLabels c, yCols, "count"
    ELSEIF k <> "pie" THEN
        IF INSTR(yCols, ",") THEN DF_ChartLabels c, xCol, "" ELSE DF_ChartLabels c, xCol, yCols
    END IF
    DF_ChartFrame c, df, xCol, yCols
    IF LastError = "" THEN DF_ChartSave c, fileName
    DF_ChartFree c
END SUB

' ---------------------------------------------------------------- chart layout

' Rounds a span to 1, 2, 5 or 10 times a power of ten.
FUNCTION DFx_NiceNum# (x AS DOUBLE, roundIt AS LONG)
    DIM ex AS DOUBLE, f AS DOUBLE, nf AS DOUBLE
    ex = INT(LOG(x) / LOG(10#) + 1E-09)
    f = x / 10# ^ ex
    IF roundIt THEN
        IF f < 1.5 THEN
            nf = 1
        ELSEIF f < 3 THEN
            nf = 2
        ELSEIF f < 7 THEN
            nf = 5
        ELSE
            nf = 10
        END IF
    ELSE
        IF f <= 1.000001 THEN
            nf = 1
        ELSEIF f <= 2.000001 THEN
            nf = 2
        ELSEIF f <= 5.000001 THEN
            nf = 5
        ELSE
            nf = 10
        END IF
    END IF
    DFx_NiceNum# = nf * 10# ^ ex
END FUNCTION

' Nice axis ticks for lo..hi: the first and last tick and the step (about 6 ticks).
SUB DFx_Nice (lo AS DOUBLE, hi AS DOUBLE, gmin AS DOUBLE, gmax AS DOUBLE, stp AS DOUBLE)
    DIM a AS DOUBLE, b AS DOUBLE, d AS DOUBLE
    a = lo: b = hi
    IF b < a THEN SWAP a, b
    IF b - a < 1E-12 * (ABS(a) + ABS(b)) OR b = a THEN
        IF a = 0 THEN
            a = -1: b = 1
        ELSE
            d = ABS(a) * 0.1: a = a - d: b = b + d
        END IF
    END IF
    stp = DFx_NiceNum#(DFx_NiceNum#(b - a, 0) / 5, -1)
    gmin = INT(a / stp + 1E-09) * stp
    gmax = -INT(-b / stp + 1E-09) * stp
END SUB

' Decimals that write every multiple of step exactly (above 10, DFx_Tick$ writes
' an exponent instead).
FUNCTION DFx_Decimals& (stp AS DOUBLE)
    DIM d AS LONG, v AS DOUBLE
    FOR d = 0 TO 10
        v = stp * 10# ^ d
        IF ABS(v - INT(v + 0.5)) < 1E-06 * v THEN EXIT FOR
    NEXT
    IF d > 10 THEN d = -INT(LOG(stp) / LOG(10#) + 1E-09)
    DFx_Decimals& = d
END FUNCTION

' A tick label: v with this many decimals ("0.25", "1500", "-2"), or "1.5e-12".
FUNCTION DFx_Tick$ (v AS DOUBLE, decimals AS LONG)
    DIM a AS DOUBLE, n AS _INTEGER64, s AS STRING, ex AS LONG
    a = ABS(v)
    IF a >= 1E+15 THEN DFx_Tick$ = LTRIM$(STR$(v)): EXIT FUNCTION
    n = INT(a * 10# ^ decimals + 0.5)
    s = LTRIM$(STR$(n))
    IF decimals > 10 THEN
        ex = LEN(s) - 1 - decimals
        DO WHILE LEN(s) > 1 AND RIGHT$(s, 1) = "0"
            s = LEFT$(s, LEN(s) - 1)
        LOOP
        IF LEN(s) > 1 THEN s = LEFT$(s, 1) + "." + MID$(s, 2)
        IF n <> 0 THEN s = s + "e" + DFx_I$(ex)
    ELSEIF decimals > 0 THEN
        IF LEN(s) <= decimals THEN s = STRING$(decimals + 1 - LEN(s), "0") + s
        s = LEFT$(s, LEN(s) - decimals) + "." + RIGHT$(s, decimals)
    END IF
    IF v < 0 AND n <> 0 THEN s = "-" + s
    DFx_Tick$ = s
END FUNCTION

' A coordinate in SVG: one decimal at most.
FUNCTION DFx_F$ (v AS DOUBLE)
    DIM s AS STRING, n AS _INTEGER64
    n = INT(v * 10 + 0.5)
    s = DFx_I$(n \ 10)
    IF n < 0 AND n \ 10 = 0 THEN s = "-0"
    IF n MOD 10 <> 0 THEN s = s + "." + DFx_I$(ABS(n MOD 10))
    DFx_F$ = s
END FUNCTION

' Color i of the chart: from DF_ChartColors, else the palette (Tableau 10).
FUNCTION DFx_Color$ (c AS LONG, i AS LONG)
    DIM rest AS STRING, k AS LONG, n AS LONG, one AS STRING
    rest = DFx_ChColors(c)
    n = 0
    DO WHILE rest <> ""
        k = INSTR(rest, ",")
        IF k = 0 THEN k = LEN(rest) + 1
        one = LTRIM$(RTRIM$(LEFT$(rest, k - 1)))
        rest = MID$(rest, k + 1)
        IF n = i AND one <> "" THEN DFx_Color$ = DFx_Hex$(one): EXIT FUNCTION
        n = n + 1
    LOOP
    SELECT CASE i MOD 10
        CASE 0: DFx_Color$ = "#4e79a7"
        CASE 1: DFx_Color$ = "#f28e2b"
        CASE 2: DFx_Color$ = "#e15759"
        CASE 3: DFx_Color$ = "#76b7b2"
        CASE 4: DFx_Color$ = "#59a14f"
        CASE 5: DFx_Color$ = "#edc948"
        CASE 6: DFx_Color$ = "#b07aa1"
        CASE 7: DFx_Color$ = "#ff9da7"
        CASE 8: DFx_Color$ = "#9c755f"
        CASE 9: DFx_Color$ = "#bab0ac"
    END SELECT
END FUNCTION

' A color as #rrggbb: #rgb, #rrggbb or a basic name; "" when it is none of them.
FUNCTION DFx_Hex$ (colorText AS STRING)
    DIM s AS STRING, i AS LONG
    s = LCASE$(colorText)
    SELECT CASE s
        CASE "black": s = "#000000"
        CASE "white": s = "#ffffff"
        CASE "red": s = "#ff0000"
        CASE "green": s = "#008000"
        CASE "blue": s = "#0000ff"
        CASE "yellow": s = "#ffff00"
        CASE "orange": s = "#ffa500"
        CASE "purple": s = "#800080"
        CASE "gray", "grey": s = "#808080"
        CASE "brown": s = "#a52a2a"
        CASE "pink": s = "#ffc0cb"
        CASE "cyan": s = "#00ffff"
        CASE "magenta": s = "#ff00ff"
        CASE "navy": s = "#000080"
        CASE "teal": s = "#008080"
    END SELECT
    IF LEFT$(s, 1) <> "#" THEN s = "#" + s
    IF LEN(s) = 4 THEN s = "#" + MID$(s, 2, 1) + MID$(s, 2, 1) + MID$(s, 3, 1) + MID$(s, 3, 1) + MID$(s, 4, 1) + MID$(s, 4, 1)
    IF LEN(s) <> 7 THEN EXIT FUNCTION
    FOR i = 2 TO 7
        IF INSTR("0123456789abcdef", MID$(s, i, 1)) = 0 THEN EXIT FUNCTION
    NEXT
    DFx_Hex$ = s
END FUNCTION

' Width of a text in pixels: the 8 x 16 font of a PNG, or about 0.58 em in SVG.
FUNCTION DFx_TextW# (text AS STRING, size AS DOUBLE)
    IF DFx_Mode = 2 THEN
        DFx_TextW# = 8 * LEN(Utf8_ToCp437$(text))
    ELSE
        DFx_TextW# = Utf8_Len&(text) * size * 0.58
    END IF
END FUNCTION

' The names of categories 0 to n - 1: the lines of cats, or the numbers when
' there are none.
SUB DFx_CatNames (cats AS STRING, n AS LONG, names() AS STRING)
    DIM p AS LONG, q AS LONG, k AS LONG
    p = 1
    FOR k = 0 TO n - 1
        IF cats = "" THEN
            names(k) = DFx_I$(k)
        ELSEIF p <= LEN(cats) THEN
            q = INSTR(p, cats, CHR$(10))
            IF q = 0 THEN q = LEN(cats) + 1
            names(k) = MID$(cats, p, q - p)
            p = q + 1
        END IF
    NEXT
END SUB

FUNCTION DFx_Lines& (text AS STRING)
    DIM n AS LONG, p AS LONG
    IF text = "" THEN EXIT FUNCTION
    n = 1
    p = INSTR(text, CHR$(10))
    DO WHILE p
        n = n + 1
        p = INSTR(p + 1, text, CHR$(10))
    LOOP
    DFx_Lines& = n
END FUNCTION

' Value k (from 0) of a series blob; NaN past its end. Infinity and numbers
' beyond 1E+300 are left out like missing ones: an axis cannot span them.
FUNCTION DFx_At# (blob AS STRING, k AS LONG)
    DIM v AS DOUBLE
    IF k < 0 OR k * 8 + 8 > LEN(blob) THEN DFx_At# = DFx_NaN#: EXIT FUNCTION
    v = CVD(MID$(blob, k * 8 + 1, 8))
    IF ABS(v) > 1D+300 THEN v = DFx_NaN#
    DFx_At# = v
END FUNCTION

' Draws chart c: mode 1 writes SVG into DFx_Out, mode 2 paints the image DFx_Img.
SUB DFx_Render (c AS LONG, mode AS LONG)
    DIM k AS STRING, w AS LONG, h AS LONG, ns AS LONG, i AS LONG, j AS LONG, s AS LONG, n AS LONG
    DIM title AS STRING, xl AS STRING, yl AS STRING, cats AS STRING, ncat AS LONG
    DIM top AS DOUBLE, bottom AS DOUBLE, lft AS DOUBLE, rgt AS DOUBLE, legW AS DOUBLE, tickW AS DOUBLE
    DIM showLeg AS LONG, nLeg AS LONG, numX AS LONG, v AS DOUBLE, x AS DOUBLE, y AS DOUBLE
    DIM ylo AS DOUBLE, yhi AS DOUBLE, xlo AS DOUBLE, xhi AS DOUBLE, anyY AS LONG, anyX AS LONG
    DIM y0 AS DOUBLE, y1 AS DOUBLE, ystp AS DOUBLE, x0 AS DOUBLE, x1 AS DOUBLE, xstp AS DOUBLE
    DIM yd AS LONG, xd AS LONG, lab AS STRING, slot AS DOUBLE, bw AS DOUBLE, col AS STRING
    DIM posSum AS DOUBLE, negSum AS DOUBLE, nb AS LONG, bwid AS DOUBLE, cnt AS LONG, every AS LONG
    DIM cx AS DOUBLE, cy AS DOUBLE, rad AS DOUBLE, total AS DOUBLE, a0 AS DOUBLE, a1 AS DOUBLE
    DIM started AS LONG, q AS STRING, ox AS DOUBLE, maxLab AS DOUBLE, opac AS DOUBLE
    REDIM counts(0 TO 0, 0 TO 0) AS LONG
    k = DFx_ChKind(c): w = DFx_ChW(c): h = DFx_ChH(c)
    title = DFx_ChTitle(c): xl = DFx_ChXLab(c): yl = DFx_ChYLab(c): cats = DFx_ChCats(c)
    q = CHR$(34)
    ' the series of this chart
    FOR s = 1 TO DFx_SeCount
        IF DFx_SeChart(s) = c THEN ns = ns + 1
    NEXT
    DIM se(0 TO ns) AS LONG, hasX(0 TO ns) AS LONG
    ns = 0
    FOR s = 1 TO DFx_SeCount
        IF DFx_SeChart(s) = c THEN se(ns) = s: ns = ns + 1
    NEXT
    ncat = DFx_Lines&(cats)
    FOR s = 0 TO ns - 1
        IF LEN(DFx_SeY(se(s))) \ 8 > ncat AND k <> "hist" THEN ncat = LEN(DFx_SeY(se(s))) \ 8
        ' asked once: comparing the text of a long series for every point is slow
        hasX(s) = (DFx_SeX(se(s)) <> "")
        IF hasX(s) THEN numX = -1
    NEXT
    IF k = "scatter" OR k = "hist" THEN numX = -1
    IF k = "bar" OR k = "stacked" OR k = "pie" THEN numX = 0
    DIM catName(0 TO ncat) AS STRING
    DFx_CatNames cats, ncat, catName()

    DFx_Mode = mode
    DFx_Begin w, h

    ' the legend: series names, or the slices of a pie
    showLeg = DFx_ChLegend(c)
    IF showLeg = 1 THEN showLeg = (ns > 1 OR k = "pie")
    IF k = "pie" THEN nLeg = ncat ELSE nLeg = ns
    IF nLeg = 0 THEN showLeg = 0
    IF showLeg THEN
        FOR i = 0 TO nLeg - 1
            IF k = "pie" THEN lab = catName(i) ELSE lab = DFx_SeName(se(i))
            IF DFx_TextW#(lab, 12) > legW THEN legW = DFx_TextW#(lab, 12)
        NEXT
        legW = legW + 36
    END IF

    top = 20
    IF title <> "" THEN top = 44
    bottom = h - 12
    IF xl <> "" THEN bottom = bottom - 22
    rgt = w - 16 - legW
    lft = 14
    IF yl <> "" THEN lft = lft + 22

    IF title <> "" THEN DFx_Text w / 2, 28, title, 16, 1, "#222222", -1, 0

    IF k = "pie" THEN
        IF ns > 0 THEN
            n = LEN(DFx_SeY(se(0))) \ 8
            FOR i = 0 TO n - 1
                v = DFx_At#(DFx_SeY(se(0)), i)
                IF NOT DFx_IsNaN&(v) AND v > 0 THEN total = total + v
            NEXT
        END IF
        cx = (lft + rgt) / 2: cy = (top + bottom) / 2
        rad = (rgt - lft) / 2
        IF (bottom - top) / 2 < rad THEN rad = (bottom - top) / 2
        rad = rad - 4
        IF total > 0 AND rad > 4 THEN
            a0 = 0
            FOR i = 0 TO n - 1
                v = DFx_At#(DFx_SeY(se(0)), i)
                IF NOT DFx_IsNaN&(v) AND v > 0 THEN
                    a1 = a0 + v / total * 6.283185307179586#
                    DFx_Wedge cx, cy, rad, a0, a1, DFx_Color$(c, i)
                    a0 = a1
                END IF
            NEXT
            ' percentages on the slices big enough to hold them
            a0 = 0
            FOR i = 0 TO n - 1
                v = DFx_At#(DFx_SeY(se(0)), i)
                IF NOT DFx_IsNaN&(v) AND v > 0 THEN
                    a1 = a0 + v / total * 6.283185307179586#
                    IF v / total >= 0.05 THEN
                        x = cx + SIN((a0 + a1) / 2) * rad * 0.65
                        y = cy - COS((a0 + a1) / 2) * rad * 0.65
                        DFx_Text x, y + 4, DFx_Tick$(v / total * 100, 1) + "%", 11, 1, "#ffffff", -1, 0
                    END IF
                    a0 = a1
                END IF
            NEXT
        END IF
    ELSE
        ' y range
        ylo = 0: yhi = 0
        anyY = 0
        IF k = "hist" THEN
            nb = DFx_ChBins(c)
            FOR s = 0 TO ns - 1
                n = LEN(DFx_SeY(se(s))) \ 8
                FOR i = 0 TO n - 1
                    v = DFx_At#(DFx_SeY(se(s)), i)
                    IF NOT DFx_IsNaN&(v) THEN
                        IF anyX = 0 THEN xlo = v: xhi = v: anyX = -1
                        IF v < xlo THEN xlo = v
                        IF v > xhi THEN xhi = v
                    END IF
                NEXT
            NEXT
            IF anyX = 0 THEN xlo = 0: xhi = 1
            IF xhi = xlo THEN
                x = 0.5
                IF ABS(xlo) > 1E+09 THEN x = ABS(xlo) * 0.1
                xlo = xlo - x: xhi = xhi + x
            END IF
            bwid = (xhi - xlo) / nb
            REDIM counts(0 TO ns, 0 TO nb) AS LONG
            FOR s = 0 TO ns - 1
                n = LEN(DFx_SeY(se(s))) \ 8
                FOR i = 0 TO n - 1
                    v = DFx_At#(DFx_SeY(se(s)), i)
                    IF NOT DFx_IsNaN&(v) THEN
                        j = INT((v - xlo) / bwid)
                        IF j >= nb THEN j = nb - 1
                        IF j < 0 THEN j = 0
                        counts(s, j) = counts(s, j) + 1
                        IF counts(s, j) > yhi THEN yhi = counts(s, j)
                    END IF
                NEXT
            NEXT
            IF yhi = 0 THEN yhi = 1
            anyY = -1
        ELSEIF k = "stacked" THEN
            FOR i = 0 TO ncat - 1
                posSum = 0: negSum = 0
                FOR s = 0 TO ns - 1
                    v = DFx_At#(DFx_SeY(se(s)), i)
                    IF NOT DFx_IsNaN&(v) THEN
                        IF v > 0 THEN posSum = posSum + v ELSE negSum = negSum + v
                    END IF
                NEXT
                IF posSum > yhi THEN yhi = posSum
                IF negSum < ylo THEN ylo = negSum
            NEXT
            anyY = -1
        ELSE
            FOR s = 0 TO ns - 1
                n = LEN(DFx_SeY(se(s))) \ 8
                FOR i = 0 TO n - 1
                    v = DFx_At#(DFx_SeY(se(s)), i)
                    IF NOT DFx_IsNaN&(v) THEN
                        IF anyY = 0 THEN ylo = v: yhi = v: anyY = -1
                        IF v < ylo THEN ylo = v
                        IF v > yhi THEN yhi = v
                    END IF
                    IF numX THEN
                        IF hasX(s) THEN x = DFx_At#(DFx_SeX(se(s)), i) ELSE x = i
                        IF NOT DFx_IsNaN&(x) AND NOT DFx_IsNaN&(v) THEN
                            IF anyX = 0 THEN xlo = x: xhi = x: anyX = -1
                            IF x < xlo THEN xlo = x
                            IF x > xhi THEN xhi = x
                        END IF
                    END IF
                NEXT
            NEXT
            IF k = "bar" THEN
                IF ylo > 0 THEN ylo = 0
                IF yhi < 0 THEN yhi = 0
            END IF
            IF anyY = 0 THEN ylo = 0: yhi = 1
            IF anyX = 0 THEN xlo = 0: xhi = 1
        END IF
        DFx_Nice ylo, yhi, y0, y1, ystp
        yd = DFx_Decimals&(ystp)
        n = CLNG((y1 - y0) / ystp)
        FOR i = 0 TO n
            lab = DFx_Tick$(y0 + i * ystp, yd)
            IF DFx_TextW#(lab, 11) > tickW THEN tickW = DFx_TextW#(lab, 11)
        NEXT
        lft = lft + tickW + 10
        bottom = bottom - 22
        IF rgt - lft < 20 OR bottom - top < 20 THEN DFx_End: EXIT SUB
        IF numX THEN
            IF k = "hist" THEN
                DFx_Nice xlo, xhi, x0, x1, xstp
                x0 = xlo: x1 = xhi
            ELSE
                DFx_Nice xlo, xhi, x0, x1, xstp
            END IF
            xd = DFx_Decimals&(xstp)
        END IF

        ' grid and y ticks
        n = CLNG((y1 - y0) / ystp)
        FOR i = 0 TO n
            v = y0 + i * ystp
            y = bottom - (v - y0) / (y1 - y0) * (bottom - top)
            IF i > 0 THEN DFx_Line lft, y, rgt, y, "#e6e6e6", 1
            DFx_Text lft - 8, y + 4, DFx_Tick$(v, yd), 11, 2, "#555555", 0, 0
        NEXT

        ' x ticks
        IF numX THEN
            n = CLNG((x1 - x0) / xstp)
            IF k = "hist" THEN n = CLNG(-INT(-(x1 - x0) / xstp + 1E-09))
            FOR i = -1 TO n + 1
                v = (INT(x0 / xstp + 1E-09) + i) * xstp
                IF v >= x0 - xstp * 1E-06 AND v <= x1 + xstp * 1E-06 THEN
                    x = lft + (v - x0) / (x1 - x0) * (rgt - lft)
                    DFx_Line x, bottom, x, bottom + 5, "#333333", 1
                    DFx_Text x, bottom + 18, DFx_Tick$(v, xd), 11, 1, "#555555", 0, 0
                END IF
            NEXT
        ELSEIF ncat > 0 THEN
            slot = (rgt - lft) / ncat
            maxLab = 0
            FOR i = 0 TO ncat - 1
                IF DFx_TextW#(catName(i), 11) > maxLab THEN maxLab = DFx_TextW#(catName(i), 11)
            NEXT
            every = -INT(-(maxLab + 8) / slot)
            IF every < 1 THEN every = 1
            FOR i = 0 TO ncat - 1 STEP every
                x = lft + slot * (i + 0.5)
                DFx_Line x, bottom, x, bottom + 5, "#333333", 1
                DFx_Text x, bottom + 18, catName(i), 11, 1, "#555555", 0, 0
            NEXT
        END IF

        ' the data
        IF k = "bar" AND ncat > 0 AND ns > 0 THEN
            slot = (rgt - lft) / ncat
            bw = slot * 0.8 / ns
            FOR s = 0 TO ns - 1
                col = DFx_Color$(c, s)
                FOR i = 0 TO ncat - 1
                    v = DFx_At#(DFx_SeY(se(s)), i)
                    IF NOT DFx_IsNaN&(v) THEN
                        x = lft + slot * i + slot * 0.1 + bw * s
                        a0 = DFx_Y#(v, y0, y1, top, bottom)
                        a1 = DFx_Y#(0, y0, y1, top, bottom)
                        IF a0 > a1 THEN SWAP a0, a1
                        DFx_Rect x, a0, bw, a1 - a0, col, 1
                    END IF
                NEXT
            NEXT
        ELSEIF k = "stacked" AND ncat > 0 THEN
            slot = (rgt - lft) / ncat
            bw = slot * 0.6
            FOR i = 0 TO ncat - 1
                posSum = 0: negSum = 0
                FOR s = 0 TO ns - 1
                    v = DFx_At#(DFx_SeY(se(s)), i)
                    IF NOT DFx_IsNaN&(v) AND v <> 0 THEN
                        x = lft + slot * i + slot * 0.2
                        IF v > 0 THEN
                            a0 = DFx_Y#(posSum + v, y0, y1, top, bottom): a1 = DFx_Y#(posSum, y0, y1, top, bottom)
                            posSum = posSum + v
                        ELSE
                            a0 = DFx_Y#(negSum, y0, y1, top, bottom): a1 = DFx_Y#(negSum + v, y0, y1, top, bottom)
                            negSum = negSum + v
                        END IF
                        DFx_Rect x, a0, bw, a1 - a0, DFx_Color$(c, s), 1
                    END IF
                NEXT
            NEXT
        ELSEIF k = "hist" THEN
            IF ns > 1 THEN opac = 0.6 ELSE opac = 1
            FOR s = 0 TO ns - 1
                FOR j = 0 TO nb - 1
                    cnt = counts(s, j)
                    IF cnt > 0 THEN
                        a0 = lft + (xlo + j * bwid - x0) / (x1 - x0) * (rgt - lft)
                        a1 = lft + (xlo + (j + 1) * bwid - x0) / (x1 - x0) * (rgt - lft)
                        y = DFx_Y#(cnt, y0, y1, top, bottom)
                        DFx_Rect a0 + 0.5, y, a1 - a0 - 1, bottom - y, DFx_Color$(c, s), opac
                    END IF
                NEXT
            NEXT
        ELSEIF k = "line" OR k = "scatter" THEN
            FOR s = 0 TO ns - 1
                col = DFx_Color$(c, s)
                n = LEN(DFx_SeY(se(s))) \ 8
                IF k = "line" THEN
                    started = 0
                    FOR i = 0 TO n - 1
                        v = DFx_At#(DFx_SeY(se(s)), i)
                        x = DFx_PX#(se(s), hasX(s), i, numX, x0, x1, lft, rgt, ncat)
                        IF DFx_IsNaN&(v) OR DFx_IsNaN&(x) THEN
                            IF started THEN DFx_PolyEnd
                            started = 0
                        ELSE
                            IF started = 0 THEN DFx_PolyStart col, 2: started = -1
                            DFx_PolyPoint x, DFx_Y#(v, y0, y1, top, bottom)
                        END IF
                    NEXT
                    IF started THEN DFx_PolyEnd
                END IF
                IF k = "scatter" OR n <= 40 THEN
                    FOR i = 0 TO n - 1
                        v = DFx_At#(DFx_SeY(se(s)), i)
                        x = DFx_PX#(se(s), hasX(s), i, numX, x0, x1, lft, rgt, ncat)
                        IF NOT DFx_IsNaN&(v) AND NOT DFx_IsNaN&(x) THEN
                            IF k = "scatter" THEN
                                DFx_Circle x, DFx_Y#(v, y0, y1, top, bottom), 3.5, col, 0.8
                            ELSE
                                DFx_Circle x, DFx_Y#(v, y0, y1, top, bottom), 3, col, 1
                            END IF
                        END IF
                    NEXT
                END IF
            NEXT
        END IF

        ' axes
        IF y0 < 0 AND y1 > 0 THEN
            y = DFx_Y#(0, y0, y1, top, bottom)
            DFx_Line lft, y, rgt, y, "#999999", 1
        END IF
        DFx_Line lft, top, lft, bottom, "#333333", 1
        DFx_Line lft, bottom, rgt, bottom, "#333333", 1
        IF xl <> "" THEN DFx_Text (lft + rgt) / 2, h - 14, xl, 12, 1, "#333333", 0, 0
        IF yl <> "" THEN DFx_Text 22, (top + bottom) / 2, yl, 12, 1, "#333333", 0, -1
    END IF

    ' the legend
    IF showLeg THEN
        ox = w - 8 - legW
        FOR i = 0 TO nLeg - 1
            IF k = "pie" THEN lab = catName(i) ELSE lab = DFx_SeName(se(i))
            y = top + i * 20
            DFx_Rect ox + 4, y + 1, 12, 12, DFx_Color$(c, i), 1
            DFx_Text ox + 22, y + 12, lab, 12, 0, "#333333", 0, 0
        NEXT
    END IF
    DFx_End
END SUB

' y on the picture of value v.
FUNCTION DFx_Y# (v AS DOUBLE, y0 AS DOUBLE, y1 AS DOUBLE, top AS DOUBLE, bottom AS DOUBLE)
    DFx_Y# = bottom - (v - y0) / (y1 - y0) * (bottom - top)
END FUNCTION

' x on the picture of point i of series s (hasX: it has x values of its own).
FUNCTION DFx_PX# (s AS LONG, hasX AS LONG, i AS LONG, numX AS LONG, x0 AS DOUBLE, x1 AS DOUBLE, lft AS DOUBLE, rgt AS DOUBLE, ncat AS LONG)
    DIM x AS DOUBLE
    IF numX THEN
        IF hasX THEN x = DFx_At#(DFx_SeX(s), i) ELSE x = i
        DFx_PX# = lft + (x - x0) / (x1 - x0) * (rgt - lft)
    ELSE
        DFx_PX# = lft + (rgt - lft) / ncat * (i + 0.5)
    END IF
END FUNCTION

' ---------------------------------------------------------------- drawing (SVG text or a 32-bit image)

SUB DFx_Begin (w AS LONG, h AS LONG)
    DIM q AS STRING
    q = CHR$(34)
    IF DFx_Mode = 1 THEN
        DFx_Out = ""
        DFx_OutN = 0
        DFx_Put DFx_Out, DFx_OutN, "<?xml version=" + q + "1.0" + q + " encoding=" + q + "UTF-8" + q + "?>" + CHR$(10)
        DFx_Put DFx_Out, DFx_OutN, "<svg xmlns=" + q + "http://www.w3.org/2000/svg" + q + " width=" + q + DFx_I$(w) + q + " height=" + q + DFx_I$(h) + q + " viewBox=" + q + "0 0 " + DFx_I$(w) + " " + DFx_I$(h) + q + " font-family=" + q + "sans-serif" + q + ">" + CHR$(10)
        DFx_Put DFx_Out, DFx_OutN, "<rect width=" + q + DFx_I$(w) + q + " height=" + q + DFx_I$(h) + q + " fill=" + q + "#ffffff" + q + "/>" + CHR$(10)
    ELSE
        DFx_OldDest = _DEST
        DFx_OldSource = _SOURCE
        DFx_Img = _NEWIMAGE(w, h, 32)
        _DEST DFx_Img
        CLS , _RGB32(255, 255, 255)
    END IF
END SUB

SUB DFx_End ()
    IF DFx_Mode = 1 THEN
        DFx_Put DFx_Out, DFx_OutN, "</svg>" + CHR$(10)
    ELSE
        _DEST DFx_OldDest
        _SOURCE DFx_OldSource
    END IF
END SUB

FUNCTION DFx_Rgb~& (hexColor AS STRING, opacity AS DOUBLE)
    DIM r AS LONG, g AS LONG, b AS LONG
    r = VAL("&H" + MID$(hexColor, 2, 2))
    g = VAL("&H" + MID$(hexColor, 4, 2))
    b = VAL("&H" + MID$(hexColor, 6, 2))
    DFx_Rgb~& = _RGBA32(r, g, b, CLNG(opacity * 255))
END FUNCTION

FUNCTION DFx_Opac$ (opacity AS DOUBLE)
    IF opacity < 1 THEN DFx_Opac$ = " fill-opacity=" + CHR$(34) + DFx_F$(opacity) + CHR$(34)
END FUNCTION

SUB DFx_Rect (x AS DOUBLE, y AS DOUBLE, w AS DOUBLE, h AS DOUBLE, fillColor AS STRING, opacity AS DOUBLE)
    DIM q AS STRING, ax AS LONG, ay AS LONG, bx AS LONG, by AS LONG
    IF w <= 0 OR h <= 0 THEN EXIT SUB
    q = CHR$(34)
    IF DFx_Mode = 1 THEN
        DFx_Put DFx_Out, DFx_OutN, "<rect x=" + q + DFx_F$(x) + q + " y=" + q + DFx_F$(y) + q + " width=" + q + DFx_F$(w) + q + " height=" + q + DFx_F$(h) + q + " fill=" + q + fillColor + q + DFx_Opac$(opacity) + "/>" + CHR$(10)
    ELSE
        ax = CLNG(x): ay = CLNG(y): bx = CLNG(x + w) - 1: by = CLNG(y + h) - 1
        IF bx < ax THEN bx = ax
        IF by < ay THEN by = ay
        LINE (ax, ay)-(bx, by), DFx_Rgb~&(fillColor, opacity), BF
    END IF
END SUB

SUB DFx_Line (xa AS DOUBLE, ya AS DOUBLE, xb AS DOUBLE, yb AS DOUBLE, lineColor AS STRING, lineWidth AS DOUBLE)
    DIM q AS STRING, k AS _UNSIGNED LONG
    q = CHR$(34)
    IF DFx_Mode = 1 THEN
        DFx_Put DFx_Out, DFx_OutN, "<line x1=" + q + DFx_F$(xa) + q + " y1=" + q + DFx_F$(ya) + q + " x2=" + q + DFx_F$(xb) + q + " y2=" + q + DFx_F$(yb) + q + " stroke=" + q + lineColor + q + " stroke-width=" + q + DFx_F$(lineWidth) + q + "/>" + CHR$(10)
    ELSE
        k = DFx_Rgb~&(lineColor, 1)
        LINE (CLNG(xa), CLNG(ya))-(CLNG(xb), CLNG(yb)), k
        IF lineWidth >= 2 THEN
            IF ABS(xb - xa) >= ABS(yb - ya) THEN
                LINE (CLNG(xa), CLNG(ya) + 1)-(CLNG(xb), CLNG(yb) + 1), k
            ELSE
                LINE (CLNG(xa) + 1, CLNG(ya))-(CLNG(xb) + 1, CLNG(yb)), k
            END IF
        END IF
    END IF
END SUB

SUB DFx_PolyStart (lineColor AS STRING, lineWidth AS DOUBLE)
    DIM q AS STRING
    q = CHR$(34)
    DFx_PolyColor = lineColor
    DFx_PolyWidth = lineWidth
    DFx_PolyN = 0
    IF DFx_Mode = 1 THEN DFx_Put DFx_Out, DFx_OutN, "<polyline fill=" + q + "none" + q + " stroke=" + q + lineColor + q + " stroke-width=" + q + DFx_F$(lineWidth) + q + " stroke-linejoin=" + q + "round" + q + " points=" + q
END SUB

SUB DFx_PolyPoint (x AS DOUBLE, y AS DOUBLE)
    IF DFx_Mode = 1 THEN
        IF DFx_PolyN > 0 THEN DFx_Put DFx_Out, DFx_OutN, " "
        DFx_Put DFx_Out, DFx_OutN, DFx_F$(x) + "," + DFx_F$(y)
    ELSEIF DFx_PolyN > 0 THEN
        DFx_Line DFx_PolyX, DFx_PolyY, x, y, DFx_PolyColor, DFx_PolyWidth
    END IF
    DFx_PolyX = x
    DFx_PolyY = y
    DFx_PolyN = DFx_PolyN + 1
END SUB

SUB DFx_PolyEnd ()
    IF DFx_Mode = 1 THEN DFx_Put DFx_Out, DFx_OutN, CHR$(34) + "/>" + CHR$(10)
END SUB

SUB DFx_Circle (x AS DOUBLE, y AS DOUBLE, r AS DOUBLE, fillColor AS STRING, opacity AS DOUBLE)
    DIM q AS STRING, dy AS LONG, half AS DOUBLE, k AS _UNSIGNED LONG, ir AS LONG
    q = CHR$(34)
    IF DFx_Mode = 1 THEN
        DFx_Put DFx_Out, DFx_OutN, "<circle cx=" + q + DFx_F$(x) + q + " cy=" + q + DFx_F$(y) + q + " r=" + q + DFx_F$(r) + q + " fill=" + q + fillColor + q + DFx_Opac$(opacity) + "/>" + CHR$(10)
    ELSE
        k = DFx_Rgb~&(fillColor, opacity)
        ir = INT(r)
        FOR dy = -ir TO ir
            half = SQR(r * r - dy * dy)
            LINE (CLNG(x - half), CLNG(y) + dy)-(CLNG(x + half), CLNG(y) + dy), k
        NEXT
    END IF
END SUB

' A pie slice from angle a0 to a1 (radians, clockwise from 12 o'clock).
SUB DFx_Wedge (cx AS DOUBLE, cy AS DOUBLE, r AS DOUBLE, a0 AS DOUBLE, a1 AS DOUBLE, fillColor AS STRING)
    DIM q AS STRING, big AS STRING, px AS LONG, py AS LONG, dx AS DOUBLE, dy AS DOUBLE, a AS DOUBLE
    DIM k AS _UNSIGNED LONG, ir AS LONG, icx AS LONG, icy AS LONG
    q = CHR$(34)
    IF DFx_Mode = 1 THEN
        IF a1 - a0 >= 6.2831852 THEN
            DFx_Circle cx, cy, r, fillColor, 1
            EXIT SUB
        END IF
        IF a1 - a0 > 3.141592653589793# THEN big = "1" ELSE big = "0"
        DFx_Put DFx_Out, DFx_OutN, "<path d=" + q + "M" + DFx_F$(cx) + "," + DFx_F$(cy) + " L" + DFx_F$(cx + SIN(a0) * r) + "," + DFx_F$(cy - COS(a0) * r)
        DFx_Put DFx_Out, DFx_OutN, " A" + DFx_F$(r) + "," + DFx_F$(r) + " 0 " + big + ",1 " + DFx_F$(cx + SIN(a1) * r) + "," + DFx_F$(cy - COS(a1) * r) + " Z" + q
        DFx_Put DFx_Out, DFx_OutN, " fill=" + q + fillColor + q + " stroke=" + q + "#ffffff" + q + " stroke-width=" + q + "1" + q + "/>" + CHR$(10)
    ELSE
        k = DFx_Rgb~&(fillColor, 1)
        ir = INT(r): icx = CLNG(cx): icy = CLNG(cy)
        FOR py = -ir TO ir
            FOR px = -ir TO ir
                dx = px: dy = py
                IF dx * dx + dy * dy <= r * r THEN
                    a = _ATAN2(dx, -dy)
                    IF a < 0 THEN a = a + 6.283185307179586#
                    IF a >= a0 AND a < a1 THEN PSET (icx + px, icy + py), k
                END IF
            NEXT
        NEXT
    END IF
END SUB

' Text with its baseline at y; align 0 left, 1 centre, 2 right; vertical turns it
' a quarter left (reading upwards), centred on (x, y).
SUB DFx_Text (x AS DOUBLE, y AS DOUBLE, text AS STRING, size AS DOUBLE, align AS LONG, textColor AS STRING, bold AS LONG, vertical AS LONG)
    DIM q AS STRING, a AS STRING, s AS STRING, tw AS LONG, ax AS LONG, ay AS LONG, k AS _UNSIGNED LONG
    DIM tmp AS LONG, i AS LONG, j AS LONG
    IF text = "" THEN EXIT SUB
    q = CHR$(34)
    IF DFx_Mode = 1 THEN
        SELECT CASE align
            CASE 0: a = "start"
            CASE 1: a = "middle"
            CASE ELSE: a = "end"
        END SELECT
        s = "<text x=" + q + DFx_F$(x) + q + " y=" + q + DFx_F$(y) + q + " font-size=" + q + DFx_F$(size) + q + " text-anchor=" + q + a + q + " fill=" + q + textColor + q
        IF bold THEN s = s + " font-weight=" + q + "bold" + q
        IF vertical THEN s = s + " transform=" + q + "rotate(-90 " + DFx_F$(x) + " " + DFx_F$(y) + ")" + q
        DFx_Put DFx_Out, DFx_OutN, s + ">" + DFx_Xml$(text) + "</text>" + CHR$(10)
    ELSE
        s = Utf8_ToCp437$(text)
        tw = 8 * LEN(s)
        k = DFx_Rgb~&(textColor, 1)
        IF vertical THEN
            ' drawn on a small image, then copied turned a quarter left
            tmp = _NEWIMAGE(tw, 16, 32)
            _DEST tmp
            CLS , _RGBA32(0, 0, 0, 0)
            COLOR k
            _PRINTMODE _KEEPBACKGROUND
            _PRINTSTRING (0, 0), s
            _SOURCE tmp
            REDIM ink(0 TO tw - 1, 0 TO 15) AS LONG
            FOR j = 0 TO 15
                FOR i = 0 TO tw - 1
                    IF _ALPHA32(POINT(i, j)) > 0 THEN ink(i, j) = -1
                NEXT
            NEXT
            _SOURCE DFx_OldSource
            _DEST DFx_Img
            _FREEIMAGE tmp
            ax = CLNG(x) - 12: ay = CLNG(y) + tw \ 2
            FOR j = 0 TO 15
                FOR i = 0 TO tw - 1
                    IF ink(i, j) THEN PSET (ax + j, ay - i), k
                NEXT
            NEXT
        ELSE
            SELECT CASE align
                CASE 0: ax = CLNG(x)
                CASE 1: ax = CLNG(x - tw / 2)
                CASE ELSE: ax = CLNG(x - tw)
            END SELECT
            ay = CLNG(y) - 12
            COLOR k
            _PRINTMODE _KEEPBACKGROUND
            _PRINTSTRING (ax, ay), s
            IF bold THEN _PRINTSTRING (ax + 1, ay), s
        END IF
    END IF
END SUB

' ---------------------------------------------------------------- PNG

' The image as PNG bytes: 8-bit RGB, each row filtered by its left neighbour
' (Sub), compressed with fixed Huffman codes and runs (deflate, RFC 1951).
FUNCTION DFx_Png$ (img AS LONG)
    DIM m AS _MEM, px AS STRING, w AS LONG, h AS LONG, raw AS STRING, x AS LONG, y AS LONG
    DIM p AS LONG, q AS LONG, r AS LONG, g AS LONG, b AS LONG, pr AS LONG, pg AS LONG, pb AS LONG
    DIM a AS _INTEGER64, bsum AS _INTEGER64, i AS LONG, n AS LONG, z AS STRING, s AS STRING, adl AS _UNSIGNED LONG
    w = _WIDTH(img): h = _HEIGHT(img)
    m = _MEMIMAGE(img)
    px = SPACE$(w * h * 4)
    _MEMGET m, m.OFFSET, px
    _MEMFREE m
    raw = SPACE$(h * (1 + w * 3))
    p = 1
    q = 1
    FOR y = 0 TO h - 1
        ASC(raw, p) = 1
        p = p + 1
        pr = 0: pg = 0: pb = 0
        FOR x = 0 TO w - 1
            b = ASC(px, q): g = ASC(px, q + 1): r = ASC(px, q + 2)
            q = q + 4
            ASC(raw, p) = (r - pr) AND 255
            ASC(raw, p + 1) = (g - pg) AND 255
            ASC(raw, p + 2) = (b - pb) AND 255
            p = p + 3
            pr = r: pg = g: pb = b
        NEXT
    NEXT
    ' Adler-32 of the raw rows
    a = 1: bsum = 0
    n = LEN(raw)
    i = 1
    DO WHILE i <= n
        p = i + 3800
        IF p > n THEN p = n
        FOR q = i TO p
            a = a + ASC(raw, q)
            bsum = bsum + a
        NEXT
        a = a MOD 65521
        bsum = bsum MOD 65521
        i = p + 1
    LOOP
    adl = bsum * 65536 + a
    z = CHR$(&H78) + CHR$(1) + DFx_Deflate$(raw) + DFx_Be32$(adl)
    s = CHR$(137) + "PNG" + CHR$(13) + CHR$(10) + CHR$(26) + CHR$(10)
    s = s + DFx_Chunk$("IHDR", DFx_Be32$(w) + DFx_Be32$(h) + CHR$(8) + CHR$(2) + CHR$(0) + CHR$(0) + CHR$(0))
    s = s + DFx_Chunk$("IDAT", z)
    s = s + DFx_Chunk$("IEND", "")
    DFx_Png$ = s
END FUNCTION

FUNCTION DFx_Chunk$ (kind AS STRING, content AS STRING)
    DFx_Chunk$ = DFx_Be32$(LEN(content)) + kind + content + DFx_Be32$(Hash_Crc32~&(kind + content))
END FUNCTION

FUNCTION DFx_Be32$ (v AS _UNSIGNED LONG)
    DFx_Be32$ = CHR$((v \ 16777216) AND 255) + CHR$((v \ 65536) AND 255) + CHR$((v \ 256) AND 255) + CHR$(v AND 255)
END FUNCTION

' Writes the low n bits of v to the deflate bit stream (least significant first).
SUB DFx_Bits (v AS LONG, n AS LONG)
    DFx_BitBuf = DFx_BitBuf OR (v * DFx_Pow2(DFx_BitCount))
    DFx_BitCount = DFx_BitCount + n
    DO WHILE DFx_BitCount >= 8
        DFx_ZUsed = DFx_ZUsed + 1
        IF DFx_ZUsed > LEN(DFx_Z) THEN DFx_Z = DFx_Z + SPACE$(LEN(DFx_Z) + 1024)
        ASC(DFx_Z, DFx_ZUsed) = DFx_BitBuf AND 255
        DFx_BitBuf = DFx_BitBuf \ 256
        DFx_BitCount = DFx_BitCount - 8
    LOOP
END SUB

' The tables of fixed Huffman codes (bit-reversed, as they are written).
SUB DFx_DeflateInit ()
    DIM i AS LONG, code AS LONG, nbits AS LONG, r AS LONG, j AS LONG, sym AS LONG, bs AS LONG
    IF DFx_Pow2(1) = 2 THEN EXIT SUB
    FOR i = 0 TO 30
        DFx_Pow2(i) = 2 ^ i
    NEXT
    FOR i = 0 TO 287
        IF i < 144 THEN
            code = &H30 + i: nbits = 8
        ELSEIF i < 256 THEN
            code = &H190 + i - 144: nbits = 9
        ELSEIF i < 280 THEN
            code = i - 256: nbits = 7
        ELSE
            code = &HC0 + i - 280: nbits = 8
        END IF
        r = 0
        FOR j = 0 TO nbits - 1
            IF code AND DFx_Pow2(j) THEN r = r OR DFx_Pow2(nbits - 1 - j)
        NEXT
        DFx_HCode(i) = r
        DFx_HLen(i) = nbits
    NEXT
    ' lengths 3..258: symbol, extra bits and their value
    bs = 3
    FOR sym = 257 TO 284
        IF sym < 265 THEN nbits = 0 ELSE nbits = (sym - 261) \ 4
        FOR j = 0 TO DFx_Pow2(nbits) - 1
            IF bs + j <= 258 THEN
                DFx_LSym(bs + j) = sym
                DFx_LExtra(bs + j) = nbits
                DFx_LValue(bs + j) = j
            END IF
        NEXT
        bs = bs + DFx_Pow2(nbits)
    NEXT
    DFx_LSym(258) = 285: DFx_LExtra(258) = 0: DFx_LValue(258) = 0
END SUB

' One deflate block with fixed codes; repeated bytes become matches at distance 1.
FUNCTION DFx_Deflate$ (raw AS STRING)
    DIM i AS LONG, n AS LONG, v AS LONG, rl AS LONG, sym AS LONG
    DFx_DeflateInit
    n = LEN(raw)
    DFx_Z = SPACE$(n \ 8 + 1024)
    DFx_ZUsed = 0
    DFx_BitBuf = 0
    DFx_BitCount = 0
    DFx_Bits 1, 1
    DFx_Bits 1, 2
    i = 1
    DO WHILE i <= n
        v = ASC(raw, i)
        DFx_Bits DFx_HCode(v), DFx_HLen(v)
        i = i + 1
        rl = 0
        DO WHILE i + rl <= n AND rl < 258
            IF ASC(raw, i + rl) <> v THEN EXIT DO
            rl = rl + 1
        LOOP
        IF rl >= 3 THEN
            sym = DFx_LSym(rl)
            DFx_Bits DFx_HCode(sym), DFx_HLen(sym)
            IF DFx_LExtra(rl) THEN DFx_Bits DFx_LValue(rl), DFx_LExtra(rl)
            DFx_Bits 0, 5
            i = i + rl
        END IF
    LOOP
    DFx_Bits DFx_HCode(256), DFx_HLen(256)
    IF DFx_BitCount > 0 THEN DFx_Bits 0, 8 - DFx_BitCount
    DFx_Deflate$ = LEFT$(DFx_Z, DFx_ZUsed)
    DFx_Z = ""
END FUNCTION
