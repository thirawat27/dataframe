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
' More of them, for DF_Compute& and DF_Filter&:
'   a & b (joins texts), if(test, a, b), coalesce(a, b, ...), between(x, low, high),
'   clip(x, low, high), sign trunc sin cos tan, row()
'   texts: upper lower title trim ltrim rtrim left(s, n) right(s, n) mid(s, from[, n])
'   len find(s, part) contains startswith endswith replace(s, old, new) padleft(s, n[, sign])
'   padright split(s, sep, n) text(x[, decimals]) num(s), and with regular expressions
'   matches(s, p) extract(s, p[, group]) rereplace(s, p, new)
'   dates (2024-12-31 [hh:mm:ss]): year byear (Buddhist) quarter month week weekday (1 is
'   Monday) day yearday hour minute second days(d) date(days) adddays(d, n) addmonths(d, n)
'   datetext(d, "d mmmm bbbb"[, "th"]) today()
' Errors stop the program with the reason, like an exception in Python
' (DF_Strict 0 makes failed calls return 0 and set LastError instead).
'
' Charts: DF_Plot df, "bar", "city", "sales", "sales.png" in one call,
' or a chart handle: c = DF_Chart&("line", "Sales"), DF_ChartFrame c, df, x$, y$
' (or DF_ChartSeries / DF_ChartXY with arrays), DF_ChartLabels, DF_ChartColors,
' DF_ChartSize, then DF_ChartSave c, "sales.svg" (or .png) and DF_ChartFree c.
' DF_ChartSVG$(c) and DF_ChartPNG$(c) give the picture as a string, for a web page or a bot.
' More calls (docs/reference.md has all of them): DF_New& DF_AddNumbers& DF_AddTexts&
' DF_GetNumbers DF_GetTexts for arrays, DF_AddRow& DF_DropRow& for rows, DF_Corr& DF_Cov&.
' Two modules bring more, and this one with them:
'   dataframe_analysis   running windows, ranks, bins, pivot tables, other shapes, dates
'   dataframe_files      JSON, HTML, Markdown, SQL, fixed width, large CSV files in parts
' Excel files (with the zip module): DF_SaveXLSX df, "out.xlsx",
' DF_AddSheet + DF_SaveSheets for several sheets, DF_ReadXLSX&("in.xlsx"[, sheet$]).
' Thai month and weekday names and the width of Thai text come from the siamtext package.
' All of it is BASIC. Not in the web build: the modules zip, hash and utf8 are native.
'===============================================================================

'$IMPORT:'core'
'$IMPORT:'zip'
'$IMPORT:'hash'
'$IMPORT:'utf8'
'$IMPORT:'regex'
'$IMPORT:'siamtext_kit'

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
' where in it a text of DFx_S() was seen last, its first and last byte (see DFx_Known&)
DIM SHARED DFx_MetCap AS LONG
DIM SHARED DFx_MetAt() AS LONG
DIM SHARED DFx_MetEnd() AS LONG
DIM SHARED DFx_MetHash AS LONG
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
DIM SHARED DFx_Qk() AS _UNSIGNED _BYTE
DIM SHARED DFx_Qx() AS STRING
DIM SHARED DFx_Qrow() AS LONG
' while they are searched (DFx_Scan&): how many fields and rows there are, the next byte, the
' delimiter, -1 when the row has a field and when one must follow; then the field that
' DFx_QuotedField& has read
DIM SHARED DFx_QFields AS LONG
DIM SHARED DFx_QRows AS LONG
' (and for how many there is room: asking UBOUND in a loop is slow)
DIM SHARED DFx_QFieldCap AS LONG
DIM SHARED DFx_QRowCap AS LONG
DIM SHARED DFx_QAt AS LONG
DIM SHARED DFx_QDelim(1 TO 4) AS LONG
DIM SHARED DFx_QDelimLen AS LONG
DIM SHARED DFx_QTouched AS LONG
DIM SHARED DFx_QMore AS LONG
DIM SHARED DFx_QHave AS LONG
DIM SHARED DFx_QTexts AS LONG
' a column made of them: its numbers or the numbers of its texts, those of the texts in DFx_Qx,
' and -1 when it has a value (DFx_Numbers&, DFx_TextIds&)
DIM SHARED DFx_Qv() AS DOUBLE
DIM SHARED DFx_Qi() AS LONG
DIM SHARED DFx_Qid() AS LONG
DIM SHARED DFx_QAny AS LONG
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
' the texts an expression makes, and its last results (DFx_EvalMore)
DIM SHARED DFx_MadeN AS LONG
DIM SHARED DFx_MadeId() AS LONG
DIM SHARED DFx_MemoOp() AS LONG
DIM SHARED DFx_MemoX() AS DOUBLE
DIM SHARED DFx_MemoY() AS DOUBLE
DIM SHARED DFx_MemoZ() AS DOUBLE
DIM SHARED DFx_MemoR() AS DOUBLE
' a date format in pieces (DFx_DatePattern&); how many digits DFx_DateNum& read, and
' whether the last date had a time
DIM SHARED DFx_DateSource AS STRING
DIM SHARED DFx_DateN AS LONG
DIM SHARED DFx_DateCode() AS LONG
DIM SHARED DFx_DateWide() AS LONG
DIM SHARED DFx_DateLit() AS STRING
DIM SHARED DFx_DateDigits AS LONG
DIM SHARED DFx_DateClock AS LONG
' columns DFx_ReadText& keeps as text
DIM SHARED DFx_KeepN AS LONG
DIM SHARED DFx_Keep() AS LONG
DIM SHARED DFx_KeepNames AS STRING

' pieces of text that are written again and again, byte by byte (DFx_Pieces): piece k is
' DFx_Piece(DFx_PieceAt(k)) to DFx_Piece(DFx_PieceAt(k + 1) - 1)
DIM SHARED DFx_Piece() AS _UNSIGNED _BYTE
DIM SHARED DFx_PieceAt() AS LONG
' the workbook DF_AddSheet fills and DF_SaveSheets writes: its sheets as frames
DIM SHARED DFx_BookCount AS LONG
DIM SHARED DFx_BookFrame() AS LONG
DIM SHARED DFx_BookName() AS STRING
DIM SHARED DFx_BookWidths() AS STRING
DIM SHARED DFx_BookLook() AS STRING
DIM SHARED DFx_BookView() AS STRING
' while it is written: the formats of cells, its texts in the order they turn up (numbers in
' DFx_S), the place of each text among them, and its length in characters
DIM SHARED DFx_BookFormats AS LONG
DIM SHARED DFx_BookFormat() AS STRING
DIM SHARED DFx_BookFrozen AS LONG
DIM SHARED DFx_BookTexts AS LONG
DIM SHARED DFx_BookRefs AS LONG
DIM SHARED DFx_BookText() AS LONG
DIM SHARED DFx_BookPlace() AS LONG
DIM SHARED DFx_BookLen() AS LONG
' the workbook DF_ReadXLSX& reads
DIM SHARED DFx_Sheet() AS STRING
DIM SHARED DFx_SheetPath() AS STRING
DIM SHARED DFx_SstPath AS STRING
' the attribute DFx_CellAttr& found: its first and last byte
DIM SHARED DFx_AttrA AS LONG
DIM SHARED DFx_AttrZ AS LONG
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
DIM SHARED DFx_ChTrend() AS LONG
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
DIM SHARED DFx_Z() AS _UNSIGNED _BYTE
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
' textCols$ lists columns that stay text as written ("code, name"): 007 and NA too.
FUNCTION DF_ReadCSV& (fileName AS STRING, OPTIONAL delimiter AS STRING = "", OPTIONAL header AS LONG = -1, OPTIONAL textCols AS STRING = "")
    DIM d AS STRING, s AS STRING, h AS LONG
    d = DFx_Delimiter$(DFx_Clean$(delimiter))
    IF d <> "" THEN
        IF DFx_ReadFile&(fileName, s) THEN
            IF DFx_IsText&(s, fileName + ": ") THEN
                DFx_Bytes s
                s = ""
                h = DFx_ReadTexts&(d, header, textCols)
            END IF
        END IF
    END IF
    DF_ReadCSV& = DFx_H&(h)
END FUNCTION

' A frame from CSV text already in a string.
FUNCTION DF_ParseCSV& (csvText AS STRING, OPTIONAL delimiter AS STRING = "", OPTIONAL header AS LONG = -1, OPTIONAL textCols AS STRING = "")
    DIM d AS STRING, h AS LONG
    IF DFx_IsText&(csvText, "") THEN
        d = DFx_Delimiter$(DFx_Clean$(delimiter))
        IF d <> "" THEN
            DFx_Bytes csvText
            h = DFx_ReadTexts&(d, header, textCols)
        END IF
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

' One row of missing values below the last; the columns keep their kinds. DF_Set and
' DF_SetText fill it: n = DF_AddRow&(df): DF_SetText n, DF_Rows&(n) - 1, "name", "Ann"
FUNCTION DF_AddRow& (df AS LONG)
    DIM h AS LONG, n AS LONG, i AS LONG, m AS _MEM, x AS DOUBLE
    IF DFx_Ok&(df) THEN
        n = DFx_FRows(df)
        DIM ix(0 TO n) AS LONG
        FOR i = 0 TO n - 1: ix(i) = i: NEXT
        ix(n) = -1
        h = DFx_Rows&(df, ix(), n + 1)
        IF DFx_FLabel(df) = 0 THEN
            DFx_DropCol DFx_FLabel(h)
            DFx_FLabel(h) = 0
        ELSEIF DFx_CKind(DFx_FLabel(h)) = 1 THEN
            m = DFx_CData(DFx_FLabel(h))
            x = n
            _MEMPUT m, m.OFFSET + n * 8, x
        END IF
    END IF
    DF_AddRow& = DFx_H&(h)
END FUNCTION

' Without row rowNum (0 is the first); the others keep their row names, as after DF_Filter&.
FUNCTION DF_DropRow& (df AS LONG, rowNum AS LONG)
    DIM h AS LONG, n AS LONG, i AS LONG
    IF DFx_Ok&(df) THEN
        n = DFx_FRows(df)
        IF rowNum < 0 OR rowNum >= n THEN
            DFx_CellRow df, rowNum
        ELSE
            DIM ix(0 TO n) AS LONG
            FOR i = 0 TO n - 2: ix(i) = i - (i >= rowNum): NEXT
            h = DFx_Rows&(df, ix(), n - 1)
        END IF
    END IF
    DF_DropRow& = DFx_H&(h)
END FUNCTION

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
            IF DFx_Msg = "" THEN h = DFx_Where&(df, v())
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

' Without repeated rows (looking at the listed columns, or all when ""). Of equal rows
' keep$ leaves the "first" (the default), the "last" or "none".
FUNCTION DF_DropDuplicates& (df AS LONG, OPTIONAL cols AS STRING = "", OPTIONAL keep AS STRING = "first")
    DIM h AS LONG, n AS LONG, r AS LONG, k AS LONG, kinds AS LONG, way AS LONG
    REDIM item(0 TO 0) AS STRING
    REDIM idx(0 TO 0) AS LONG
    SELECT CASE LCASE$(DFx_Trim$(keep))
        CASE "", "first": way = 1
        CASE "last": way = 2
        CASE "none": way = 3
        CASE ELSE: DFx_Say "unknown keep '" + keep + "' (first, last, none)"
    END SELECT
    IF way = 0 THEN
    ELSEIF DFx_Ok&(df) THEN
        DFx_Split DFx_Clean$(cols), item(), n
        IF DFx_Listed&(df, item(), n, -1, idx()) THEN
            DIM g(0 TO DFx_FRows(df)) AS LONG, ix(0 TO DFx_FRows(df)) AS LONG
            DFx_RowKinds df, idx(), 0, idx(), n, -1, g(), kinds
            DIM seen(0 TO kinds) AS LONG
            IF way = 1 THEN
                FOR r = 0 TO DFx_FRows(df) - 1
                    IF seen(g(r)) = 0 THEN seen(g(r)) = -1: ix(k) = r: k = k + 1
                NEXT
            ELSE
                FOR r = 0 TO DFx_FRows(df) - 1: seen(g(r)) = seen(g(r)) + 1: NEXT
                FOR r = 0 TO DFx_FRows(df) - 1
                    IF seen(g(r)) = 1 THEN ix(k) = r: k = k + 1
                    IF way = 2 THEN seen(g(r)) = seen(g(r)) - 1
                NEXT
            END IF
            h = DFx_Rows&(df, ix(), k)
        END IF
    END IF
    DF_DropDuplicates& = DFx_H&(h)
END FUNCTION

' ---------------------------------------------------------------- statistics

' One row per group of the key columns (sorted by key; rows with a missing key are
' left out) with aggregations "column:function": sum, mean, count, size, min, max,
' std, var, median, first, last, nunique, prod, mode (the most frequent value), join (the
' values as one text, "a, b") and percentiles (p90). The result columns are named
' column_function, or "salary:mean as avg_pay". Without aggregations the result has the
' group sizes.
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
' makes them a column). include$ = "text" describes the text columns instead: count, unique,
' top (the most frequent text) and freq (how often it occurs), as text.
FUNCTION DF_Describe& (df AS LONG, OPTIONAL include AS STRING = "")
    DIM t2 AS STRING, h AS LONG, i AS LONG, n AS LONG, c AS LONG, k AS LONG, x AS DOUBLE, mean AS DOUBLE, nan AS DOUBLE
    DIM t(0 TO 8) AS DOUBLE, m AS _MEM, id AS LONG
    REDIM s(0 TO 0) AS DOUBLE
    nan = DFx_NaN#
    t2 = LCASE$(DFx_Trim$(include))
    IF t2 = "text" THEN
        IF DFx_Ok&(df) THEN h = DFx_DescribeTexts&(df)
    ELSEIF t2 <> "" AND t2 <> "number" THEN
        DFx_Say "describe looks at 'number' or 'text' columns, not '" + include + "'"
    ELSEIF DFx_Ok&(df) THEN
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
' frequent first. share <> 0 adds the column "share", the part of 1 each value has.
FUNCTION DF_ValueCounts& (df AS LONG, colName AS STRING, OPTIONAL share AS LONG = 0)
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
        IF share THEN
            DIM total AS DOUBLE
            FOR r = 0 TO kinds - 1: total = total + sorted(r): NEXT
            FOR r = 0 TO kinds - 1: sorted(r) = sorted(r) / total: NEXT
            IF DFx_ColTitle$(df, i) = "share" THEN t = "share_" ELSE t = "share"
            DFx_AddCol h, t, DFx_NumCol&(sorted(), kinds)
        END IF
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
    DIM h AS LONG, n AS LONG, r AS LONG, i AS LONG, c AS LONG, m AS _MEM, o AS _OFFSET, x AS DOUBLE, id AS LONG
    REDIM item(0 TO 0) AS STRING
    REDIM idx(0 TO 0) AS LONG
    IF DFx_Ok&(df) THEN
        DFx_Split DFx_Clean$(cols), item(), n
        IF DFx_Listed&(df, item(), n, -1, idx()) THEN
            DIM keep(0 TO DFx_FRows(df)) AS DOUBLE
            FOR r = 0 TO DFx_FRows(df) - 1: keep(r) = 1: NEXT
            FOR i = 0 TO n - 1
                c = DFx_Col&(df, idx(i))
                m = DFx_CData(c): o = m.OFFSET
                IF DFx_CKind(c) = 1 THEN
                    FOR r = 0 TO DFx_FRows(df) - 1
                        x = _MEMGET(m, o + r * 8, DOUBLE)
                        IF x <> x THEN keep(r) = 0
                    NEXT
                ELSE
                    FOR r = 0 TO DFx_FRows(df) - 1
                        id = _MEMGET(m, o + r * 4, LONG)
                        IF id = 0 THEN keep(r) = 0
                    NEXT
                END IF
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
' "age > 30" (gives 1 or 0), "first & ' ' & last", "if(age >= 18, 'adult', 'child')",
' "upper(city)", "year(day)"; the functions are listed at the top of this file.
FUNCTION DF_Compute& (df AS LONG, newCol AS STRING, expression AS STRING)
    DIM h AS LONG, k AS LONG, c AS LONG, r AS LONG, m AS _MEM, id AS LONG
    IF DFx_Ok&(df) THEN
        k = DFx_Expr&(df, expression)
        IF k THEN
            DIM v(0 TO DFx_FRows(df)) AS DOUBLE
            DFx_Eval df, v()
            IF DFx_Msg <> "" THEN
            ELSEIF k = 2 THEN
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
            IF c THEN h = DFx_WithCol&(df, DFx_Meant$(df, DFx_Clean$(newCol)), c)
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
' default), "left", "right" or "outer". The columns of a come first, then the other columns
' of b; a name in both gets _x and _y. Missing keys never match. Inner and left keep
' the order of a, right that of b, outer sorts by the keys. "semi" gives the rows of a that
' have a partner in b, "anti" those that have none. A key with another name in b is written
' "id = customer"; the result has it as "id". (All pairs of rows: DF_Cross&.)
FUNCTION DF_Merge& (a AS LONG, b AS LONG, onCols AS STRING, OPTIONAL how AS STRING = "inner")
    DIM h AS LONG, j AS LONG, n AS LONG, way AS LONG, t AS STRING, x AS LONG, y AS LONG
    REDIM item(0 TO 0) AS STRING
    REDIM other(0 TO 0) AS STRING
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
                CASE "right": way = 4
                CASE "semi": way = 5
                CASE "anti": way = 6
            END SELECT
            REDIM other(0 TO n) AS STRING
            FOR j = 0 TO n - 1
                other(j) = item(j)
                x = INSTR(item(j), "=")
                IF x > 0 THEN
                    IF DFx_Look&(a, item(j)) < 0 THEN
                        other(j) = DFx_Trim$(MID$(item(j), x + 1))
                        item(j) = DFx_Trim$(LEFT$(item(j), x - 1))
                    END IF
                END IF
            NEXT
            IF n = 0 THEN
                DFx_Say "merge needs at least one key column"
            ELSEIF way = 0 THEN
                DFx_Say "unknown join '" + t + "' (inner, left, outer)"
            ELSEIF DFx_Listed&(a, item(), n, 0, ia()) THEN
                IF DFx_Listed&(b, other(), n, 0, ib()) THEN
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

' The rows of b below the rows of a (the same columns, in any order). When the columns
' differ, join$ "outer" takes all of them (missing where a frame has none) and "inner" those
' both have.
FUNCTION DF_Concat& (a AS LONG, b AS LONG, OPTIONAL join AS STRING = "")
    DIM h AS LONG, i AS LONG, j AS LONG, c AS LONG, d AS LONG, nm AS STRING, x AS LONG, y AS LONG
    IF join <> "" THEN
        IF DFx_Ok&(a) THEN
            IF DFx_Ok&(b) THEN DFx_Alike a, b, join, x, y
        END IF
        IF DFx_Msg = "" THEN h = DF_Concat&(x, y) ELSE DFx_Sync
        DFx_DropFrame x
        DFx_DropFrame y
        DF_Concat& = h
        EXIT FUNCTION
    END IF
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

' ---------------------------------------------------------------- arrays

' A frame without rows and columns, for DF_AddNumbers& and DF_AddTexts&.
FUNCTION DF_New& ()
    DF_New& = DFx_H&(DFx_NewFrame&(0))
END FUNCTION

' Adds (or replaces) a number column from an array (LBOUND to UBOUND), one value per
' row; the first column of DF_New& sets the number of rows.
FUNCTION DF_AddNumbers& (df AS LONG, colName AS STRING, values() AS DOUBLE)
    DIM h AS LONG, c AS LONG, n AS LONG, r AS LONG, m AS _MEM, x AS DOUBLE
    IF DFx_Ok&(df) THEN
        n = UBOUND(values) - LBOUND(values) + 1
        IF DFx_FitsRows&(df, n) THEN
            c = DFx_NewCol&(1, n)
            m = DFx_CData(c)
            FOR r = 0 TO n - 1
                x = values(LBOUND(values) + r)
                _MEMPUT m, m.OFFSET + r * 8, x
            NEXT
            h = DFx_FirstCol&(df, colName, c, n)
        END IF
    END IF
    DF_AddNumbers& = DFx_H&(h)
END FUNCTION

' The same with an array of texts ("" is missing).
FUNCTION DF_AddTexts& (df AS LONG, colName AS STRING, values() AS STRING)
    DIM h AS LONG, c AS LONG, n AS LONG, r AS LONG, m AS _MEM, id AS LONG
    IF DFx_Ok&(df) THEN
        n = UBOUND(values) - LBOUND(values) + 1
        IF DFx_FitsRows&(df, n) THEN
            c = DFx_NewCol&(2, n)
            m = DFx_CData(c)
            FOR r = 0 TO n - 1
                id = 0
                IF LEN(values(LBOUND(values) + r)) THEN id = DFx_Id&(DFx_Clean$(values(LBOUND(values) + r)))
                _MEMPUT m, m.OFFSET + r * 4, id
            NEXT
            h = DFx_FirstCol&(df, colName, c, n)
        END IF
    END IF
    DF_AddTexts& = DFx_H&(h)
END FUNCTION

' Copies a number column into a dynamic array (REDIM a(0) AS DOUBLE), which becomes
' 0 to rows - 1; a missing value is NaN (x <> x).
SUB DF_GetNumbers (df AS LONG, colName AS STRING, values() AS DOUBLE)
    DIM i AS LONG
    i = DFx_Of&(df, colName)
    IF i >= 0 THEN
        IF DFx_CKind(DFx_Col&(df, i)) = 1 THEN
            REDIM values(0 TO DFx_Last&(DFx_FRows(df))) AS DOUBLE
            DFx_Gather DFx_Col&(df, i), values(), 0
        ELSE
            DFx_Say "column '" + DFx_ColTitle$(df, i) + "' is text; use DF_GetTexts, or convert it with astype"
        END IF
    END IF
    DFx_Sync
END SUB

' Copies any column as texts into a dynamic array, 0 to rows - 1; missing is "".
SUB DF_GetTexts (df AS LONG, colName AS STRING, values() AS STRING)
    DIM i AS LONG, r AS LONG
    i = DFx_Of&(df, colName)
    IF i >= 0 THEN
        REDIM values(0 TO DFx_Last&(DFx_FRows(df))) AS STRING
        FOR r = 0 TO DFx_FRows(df) - 1
            values(r) = DFx_CellText$(DFx_Col&(df, i), r)
        NEXT
    END IF
    DFx_Sync
END SUB

' -1 when two frames have the same columns (names, order, kinds) and values. The row
' numbers do not count.
FUNCTION DF_Equals& (a AS LONG, b AS LONG)
    DIM i AS LONG, r AS LONG, c AS LONG, d AS LONG, same AS LONG, x AS DOUBLE, y AS DOUBLE
    IF DFx_Ok&(a) THEN
        IF DFx_Ok&(b) THEN
            same = (DFx_FRows(a) = DFx_FRows(b) AND DFx_FNames(a) = DFx_FNames(b))
            i = 0
            DO WHILE same <> 0 AND i < DFx_FCols(a)
                c = DFx_Col&(a, i)
                d = DFx_Col&(b, i)
                IF DFx_CKind(c) <> DFx_CKind(d) THEN
                    same = 0
                ELSEIF c = d THEN
                ELSEIF DFx_CKind(c) = 1 THEN
                    FOR r = 0 TO DFx_FRows(a) - 1
                        x = DFx_NumAt#(c, r)
                        y = DFx_NumAt#(d, r)
                        IF x <> y THEN IF x = x OR y = y THEN same = 0: EXIT FOR
                    NEXT
                ELSE
                    ' (equal texts are kept once, so they have equal numbers)
                    FOR r = 0 TO DFx_FRows(a) - 1
                        IF DFx_IdAt&(c, r) <> DFx_IdAt&(d, r) THEN same = 0: EXIT FOR
                    NEXT
                END IF
                i = i + 1
            LOOP
        END IF
    END IF
    DF_Equals& = DFx_H&(same)
END FUNCTION

' ---------------------------------------------------------------- more statistics

' The correlation of every pair of number columns (all when cols$ = ""), from the rows where
' both have a value: "pearson" or "spearman" (of the ranks). The row names are the columns.
FUNCTION DF_Corr& (df AS LONG, OPTIONAL cols AS STRING = "", OPTIONAL method AS STRING = "pearson")
    DIM h AS LONG
    SELECT CASE LCASE$(DFx_Trim$(method))
        CASE "", "pearson": h = DFx_Pairs&(df, cols, 1)
        CASE "spearman": h = DFx_Pairs&(df, cols, 2)
        CASE ELSE: DFx_Say "unknown correlation '" + method + "' (pearson, spearman)"
    END SELECT
    DF_Corr& = DFx_H&(h)
END FUNCTION

' The covariance (n - 1) of every pair of number columns.
FUNCTION DF_Cov& (df AS LONG, OPTIONAL cols AS STRING = "")
    DF_Cov& = DFx_H&(DFx_Pairs&(df, cols, 3))
END FUNCTION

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

' The number of the text from byte a to b of DFx_B(): 0 when DFx_Id& has not met it, and -1
' when DFx_Met& has to look. (That one compares with the text itself, which is slow; it notes
' where in DFx_B() a text is, so that from then on bytes are compared with bytes. a and b
' should be STATIC or shared: other variables make the call slow.)
FUNCTION DFx_Known& (a AS LONG, b AS LONG)
    DIM h AS _INTEGER64, k AS LONG, id AS LONG, p AS LONG
    IF DFx_SCap = 0 THEN EXIT FUNCTION
    FOR k = a TO b
        h = (h * 33 + DFx_B(k)) AND 67108863
    NEXT
    DFx_MetHash = h
    id = DFx_Bucket(h AND DFx_BucketMask)
    DO WHILE id
        IF DFx_SHash(id) = h THEN
            IF id > DFx_MetCap THEN DFx_Known& = -1: EXIT FUNCTION
            p = DFx_MetAt(id)
            IF p = 0 THEN DFx_Known& = -1: EXIT FUNCTION
            IF DFx_MetEnd(id) - p = b - a THEN
                k = a
                DO WHILE k <= b
                    IF DFx_B(k) <> DFx_B(p) THEN EXIT DO
                    k = k + 1
                    p = p + 1
                LOOP
                IF k > b THEN EXIT DO
            END IF
        END IF
        id = DFx_SNext(id)
    LOOP
    DFx_Known& = id
END FUNCTION

' Looks for that text (DFx_Known& was just asked) among the texts themselves; 0 when it is new.
FUNCTION DFx_Met& (a AS LONG, b AS LONG)
    DIM id AS LONG, p AS LONG
    id = DFx_Bucket(DFx_MetHash AND DFx_BucketMask)
    DO WHILE id
        IF DFx_SHash(id) = DFx_MetHash THEN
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
    IF id > DFx_MetCap AND DFx_SCap <= UBOUND(DFx_B) THEN
        ' (not for a short text when there are many others: this takes a number for each)
        DFx_MetCap = DFx_SCap
        REDIM _PRESERVE DFx_MetAt(0 TO DFx_MetCap) AS LONG
        REDIM _PRESERVE DFx_MetEnd(0 TO DFx_MetCap) AS LONG
    END IF
    IF id > 0 AND id <= DFx_MetCap THEN DFx_MetAt(id) = a: DFx_MetEnd(id) = b
    DFx_Met& = id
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
    DFx_MetCap = 0
    REDIM DFx_MetAt(0 TO 0) AS LONG
    REDIM DFx_MetEnd(0 TO 0) AS LONG
    IF LEN(s) THEN
        m = _MEM(DFx_B())
        _MEMPUT m, m.OFFSET + 1, s
    END IF
END SUB

SUB DFx_NoBytes ()
    REDIM DFx_B(0 TO 0) AS _UNSIGNED _BYTE
    DFx_BCap = 0
    DFx_BN = 0
    DFx_MetCap = 0
    REDIM DFx_MetAt(0 TO 0) AS LONG
    REDIM DFx_MetEnd(0 TO 0) AS LONG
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

' The whole file in s; 0 with an error.
FUNCTION DFx_ReadFile& (fileName AS STRING, s AS STRING)
    DIM n AS LONG, e AS LONG
    IF _FILEEXISTS(fileName) = 0 THEN DFx_Say "cannot read " + fileName + ": there is no such file": EXIT FUNCTION
    n = FREEFILE
    TRY
        OPEN fileName FOR BINARY ACCESS READ AS #n
        s = SPACE$(LOF(n))
        GET #n, , s
        CLOSE #n
    CATCH e
        CLOSE #n
    END TRY
    IF e THEN DFx_Say "cannot read " + fileName + " (is it open in another program?)" ELSE DFx_ReadFile& = -1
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

' Finds the fields of the CSV text in DFx_B() (RFC 4180: quoted fields, doubled quotes, line
' breaks inside quotes); blank lines are skipped. Row r has the fields DFx_Qrow(r) to
' DFx_Qrow(r + 1) - 1. Returns the number of rows, or -1.
FUNCTION DFx_Fields& (delim AS STRING)
    DIM n AS LONG, i AS LONG, cap AS DOUBLE
    n = UBOUND(DFx_B) - 1
    DFx_QDelimLen = LEN(delim)
    FOR i = 1 TO DFx_QDelimLen: DFx_QDelim(i) = ASC(delim, i): NEXT
    REDIM DFx_Qa(0 TO n \ 6 + 64) AS LONG
    REDIM DFx_Qb(0 TO n \ 6 + 64) AS LONG
    REDIM DFx_Qk(0 TO n \ 6 + 64) AS _UNSIGNED _BYTE
    REDIM DFx_Qx(0 TO 15) AS STRING
    REDIM DFx_Qrow(0 TO n \ 40 + 64) AS LONG
    DFx_QFields = 0
    DFx_QRows = 0
    DFx_QTexts = 0
    DFx_QTouched = 0
    DFx_QMore = 0
    DFx_QHave = 0
    DFx_QAt = 1
    IF n > 2 THEN IF DFx_B(1) = &HEF AND DFx_B(2) = &HBB AND DFx_B(3) = &HBF THEN DFx_QAt = 4
    DO
        DFx_QFieldCap = UBOUND(DFx_Qa)
        DFx_QRowCap = UBOUND(DFx_Qrow) - 1
        SELECT CASE DFx_Scan&(n)
            CASE 0: EXIT DO
            CASE 1
                ' as many as there will be when the rest is like the part before
                cap = CDBL(DFx_QFields) / DFx_QAt * n * 1.05
                IF cap < DFx_QFields * 1.25 THEN cap = DFx_QFields * 1.25
                IF cap > 2147483000 THEN cap = 2147483000
                REDIM _PRESERVE DFx_Qa(0 TO cap + 64) AS LONG
                REDIM _PRESERVE DFx_Qb(0 TO cap + 64) AS LONG
                REDIM _PRESERVE DFx_Qk(0 TO cap + 64) AS _UNSIGNED _BYTE
            CASE 2: REDIM _PRESERVE DFx_Qrow(0 TO DFx_QRows * 2) AS LONG
            CASE 3
                IF DFx_QuotedField&(n) = 0 THEN
                    DFx_Say "the CSV text ends inside a quoted field (a quote is not closed)"
                    DFx_Fields& = -1
                    EXIT FUNCTION
                END IF
        END SELECT
    LOOP
    DFx_Fields& = DFx_QRows
END FUNCTION

' Finds fields to the end of the text (n bytes) and returns 0, or stops before one: 1 when there
' is no room for it, 2 when there is none for its row, 3 when DFx_QuotedField& has to read it.
FUNCTION DFx_Scan& (n AS LONG)
    DIM p AS LONG, a AS LONG, b AS LONG, c AS LONG, e AS LONG, i AS LONG, kind AS LONG, first AS LONG
    first = DFx_QDelim(1)
    p = DFx_QAt
    DO WHILE p <= n OR DFx_QMore OR DFx_QHave
        DFx_QAt = p
        IF DFx_QFields >= DFx_QFieldCap THEN DFx_Scan& = 1: EXIT FUNCTION
        IF DFx_QRows >= DFx_QRowCap THEN DFx_Scan& = 2: EXIT FUNCTION
        a = p
        kind = 0
        IF DFx_QHave THEN
            ' (it is in its place already)
            kind = 2
            DFx_QHave = 0
            DFx_QTouched = -1
        ELSEIF p <= n AND DFx_B(p) = 34 THEN
            e = p + 1
            DO WHILE e <= n
                IF DFx_B(e) = 34 THEN EXIT DO
                e = e + 1
            LOOP
            IF e > n THEN DFx_Scan& = 3: EXIT FUNCTION
            IF e < n THEN
                ' a doubled quote, or more text behind the last one
                c = DFx_B(e + 1)
                IF c <> 10 AND c <> 13 AND (c <> first OR DFx_QDelimLen > 1) THEN DFx_Scan& = 3: EXIT FUNCTION
            END IF
            kind = 1
            a = p + 1
            b = e - 1
            p = e + 1
            DFx_QTouched = -1
        ELSE
            DO WHILE p <= n
                c = DFx_B(p)
                IF c = 10 OR c = 13 THEN EXIT DO
                IF c = first THEN
                    FOR i = 2 TO DFx_QDelimLen
                        IF p + i - 1 > n THEN EXIT FOR
                        IF DFx_B(p + i - 1) <> DFx_QDelim(i) THEN EXIT FOR
                    NEXT
                    IF i > DFx_QDelimLen THEN EXIT DO
                END IF
                p = p + 1
            LOOP
            b = p - 1
        END IF
        c = 10
        IF p <= n THEN c = DFx_B(p)
        DFx_QMore = (c <> 10 AND c <> 13)
        IF DFx_QMore THEN DFx_QTouched = -1
        IF kind = 2 THEN
            DFx_QFields = DFx_QFields + 1
        ELSEIF DFx_QTouched <> 0 OR b >= a THEN
            DFx_Qa(DFx_QFields) = a
            DFx_Qb(DFx_QFields) = b
            DFx_Qk(DFx_QFields) = kind
            DFx_QFields = DFx_QFields + 1
        END IF
        IF DFx_QMore THEN
            p = p + DFx_QDelimLen
        ELSE
            IF DFx_QTouched <> 0 OR DFx_QFields > DFx_Qrow(DFx_QRows) THEN
                DFx_QRows = DFx_QRows + 1
                DFx_Qrow(DFx_QRows) = DFx_QFields
            END IF
            DFx_QTouched = 0
            IF c = 13 AND p < n THEN IF DFx_B(p + 1) = 10 THEN p = p + 1
            p = p + 1
        END IF
    LOOP
END FUNCTION

' Reads the quoted field at DFx_QAt with doubled quotes in it, or with more text behind the last
' one, up to the delimiter or line end; 0 when its quote is not closed.
FUNCTION DFx_QuotedField& (n AS LONG)
    DIM p AS LONG, e AS LONG, x AS STRING, i AS LONG, c AS LONG
    p = DFx_QAt + 1
    DO
        e = p
        DO WHILE e <= n
            IF DFx_B(e) = 34 THEN EXIT DO
            e = e + 1
        LOOP
        IF e > n THEN EXIT FUNCTION
        IF e = n THEN EXIT DO
        IF DFx_B(e + 1) <> 34 THEN EXIT DO
        x = x + DFx_ByteText$(p, e)
        p = e + 2
    LOOP
    x = x + DFx_ByteText$(p, e - 1)
    ' the rest up to a delimiter or a line end; a quote in it is a letter as any other
    p = e + 1
    DO WHILE p <= n
        c = DFx_B(p)
        IF c = 10 OR c = 13 THEN EXIT DO
        FOR i = 1 TO DFx_QDelimLen
            IF p + i - 1 > n THEN EXIT FOR
            IF DFx_B(p + i - 1) <> DFx_QDelim(i) THEN EXIT FOR
        NEXT
        IF i > DFx_QDelimLen THEN EXIT DO
        p = p + 1
    LOOP
    x = x + DFx_ByteText$(e + 1, p - 1)
    IF DFx_QTexts > UBOUND(DFx_Qx) THEN REDIM _PRESERVE DFx_Qx(0 TO DFx_QTexts * 2) AS STRING
    DFx_Qx(DFx_QTexts) = x
    DFx_Qa(DFx_QFields) = DFx_QTexts
    DFx_Qb(DFx_QFields) = LEN(x)
    DFx_Qk(DFx_QFields) = 2
    DFx_QTexts = DFx_QTexts + 1
    DFx_QHave = -1
    DFx_QAt = p
    DFx_QuotedField& = -1
END FUNCTION

' The bytes a to b of DFx_B() as a text.
FUNCTION DFx_ByteText$ (a AS LONG, b AS LONG)
    DIM m AS _MEM, t AS STRING
    IF b < a THEN EXIT FUNCTION
    t = SPACE$(b - a + 1)
    m = _MEM(DFx_B())
    _MEMGET m, m.OFFSET + a, t
    DFx_ByteText$ = t
END FUNCTION

' Field i of the text DFx_Fields& has read.
FUNCTION DFx_Field$ (i AS LONG)
    IF DFx_Qk(i) = 2 THEN DFx_Field$ = DFx_Qx(DFx_Qa(i)) ELSE DFx_Field$ = DFx_ByteText$(DFx_Qa(i), DFx_Qb(i))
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

' A frame from the CSV text in DFx_B(), which is empty afterwards.
FUNCTION DFx_ReadText& (delim AS STRING, header AS LONG)
    DIM nr AS LONG
    nr = DFx_Fields&(delim)
    IF nr = 0 THEN DFx_Say "the CSV text is empty"
    IF nr > 0 THEN DFx_ReadText& = DFx_FieldFrame&(nr, header, 0)
    DFx_NoFields
END FUNCTION

' Gives back the memory of the text and its fields.
SUB DFx_NoFields ()
    REDIM DFx_Qa(0 TO 0) AS LONG
    REDIM DFx_Qb(0 TO 0) AS LONG
    REDIM DFx_Qk(0 TO 0) AS _UNSIGNED _BYTE
    REDIM DFx_Qx(0 TO 0) AS STRING
    REDIM DFx_Qrow(0 TO 0) AS LONG
    REDIM DFx_Qv(0 TO 0) AS DOUBLE
    REDIM DFx_Qi(0 TO 0) AS LONG
    REDIM DFx_Qid(0 TO 0) AS LONG
    DFx_NoBytes
END SUB

' Reads column j of the fields as plain numbers into DFx_Qv(), from row r on; first is the
' row of fields where the data begins. Returns the row it cannot read, or rows.
FUNCTION DFx_Numbers& (j AS LONG, r AS LONG, first AS LONG, rows AS LONG, sheet AS LONG, nan AS DOUBLE)
    DIM i AS LONG, k AS LONG
    STATIC a AS LONG, b AS LONG
    FOR i = r TO rows - 1
        DFx_Qv(i) = nan
        k = DFx_Qrow(first + i) + j
        IF k < DFx_Qrow(first + i + 1) THEN
            IF DFx_Qk(k) = 2 OR (sheet <> 0 AND DFx_Qk(k) <> 0) THEN EXIT FOR
            a = DFx_Qa(k)
            b = DFx_Qb(k)
            IF b >= a THEN
                IF b - a >= 15 THEN EXIT FOR
                IF DFx_ReadNumber&(a, b) = 0 THEN EXIT FOR
                DFx_Qv(i) = DFx_NumX
                DFx_QAny = -1
            END IF
        END IF
    NEXT
    DFx_Numbers& = i
END FUNCTION

' Finds the texts of column j that are known, from row r on, and puts their numbers into
' DFx_Qi(). Returns the row whose text is not known (or may mean missing), or rows.
FUNCTION DFx_TextIds& (j AS LONG, r AS LONG, first AS LONG, rows AS LONG)
    DIM i AS LONG, k AS LONG, id AS LONG, c AS LONG
    STATIC a AS LONG, b AS LONG
    FOR i = r TO rows - 1
        id = 0
        k = DFx_Qrow(first + i) + j
        IF k < DFx_Qrow(first + i + 1) THEN
            a = DFx_Qa(k)
            b = DFx_Qb(k)
            IF DFx_Qk(k) = 2 THEN
                id = DFx_Qid(a)
                IF id = 0 THEN EXIT FOR
            ELSEIF b >= a THEN
                ' (the texts of DFx_NoValue& start with one of these letters)
                c = DFx_B(a)
                IF c = 78 OR c = 110 OR c = 35 OR c = 60 OR c = 45 OR c = 49 THEN EXIT FOR
                id = DFx_Known&(a, b)
                IF id <= 0 THEN EXIT FOR
            END IF
            IF id THEN DFx_SRefs(id) = DFx_SRefs(id) + 1
        END IF
        DFx_Qi(i) = id
    NEXT
    DFx_TextIds& = i
END FUNCTION

' A frame from the fields DFx_Fields& has found, nr rows of them. Columns in which every
' value is a number (or missing) become number columns, the others text; a column with a whole
' number that a number column cannot hold exactly stays text. With sheet <> 0 the fields are
' the cells of a spreadsheet, where a quoted field is a text cell: it stays text, whatever it
' looks like; only beside numbers does N/A still mean missing.
FUNCTION DFx_FieldFrame& (nr AS LONG, header AS LONG, sheet AS LONG)
    DIM first AS LONG, rows AS LONG, cols AS LONG, r AS LONG, j AS LONG, i AS LONG, k AS LONG
    DIM f AS LONG, c AS LONG, m AS _MEM, v AS DOUBLE, ok AS LONG, anyValue AS LONG
    DIM anyText AS LONG, isText AS LONG, t AS STRING, id AS LONG, nan AS DOUBLE
    STATIC a AS LONG, b AS LONG, col AS LONG, row AS LONG, asWritten AS LONG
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
            nm(j) = DFx_Field$(j)
            IF nm(j) = "" THEN nm(j) = "Unnamed: " + DFx_I$(j)
        ELSE
            nm(j) = "col" + DFx_I$(j)
        END IF
    NEXT
    IF header THEN DFx_Unlike nm(), cols
    f = DFx_NewFrame&(rows)
    REDIM DFx_Qv(0 TO rows) AS DOUBLE
    REDIM DFx_Qi(0 TO rows) AS LONG
    REDIM DFx_Qid(0 TO UBOUND(DFx_Qx)) AS LONG
    FOR j = 0 TO cols - 1
        col = j
        ok = -1: anyValue = 0: anyText = 0
        DFx_QAny = 0
        asWritten = DFx_KeptName&(nm(j))
        IF asWritten THEN ok = 0
        r = 0
        DO WHILE asWritten = 0
            row = r
            r = DFx_Numbers&(col, row, first, rows, sheet, nan)
            IF r >= rows THEN EXIT DO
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
                        IF DFx_Qb(i) - DFx_Qa(i) < 8 THEN ok = DFx_NoValue&(DFx_Field$(i))
                    ELSEIF DFx_ParseField&(i, v) THEN
                        IF v <> v THEN
                            IF DFx_NoValue&(DFx_Field$(i)) = 0 THEN anyValue = -1
                        ELSE
                            anyValue = -1
                        END IF
                        IF sheet = 0 AND DFx_Qb(i) - DFx_Qa(i) >= 15 THEN
                            IF DFx_LosesDigits&(DFx_Field$(i), v) THEN ok = 0
                        END IF
                    ELSE
                        ok = 0
                        IF DFx_Qb(i) - DFx_Qa(i) < 8 THEN ok = DFx_NoValue&(DFx_Field$(i))
                        v = nan
                    END IF
                END IF
                IF ok = 0 THEN EXIT DO
            END IF
            DFx_Qv(r) = v
            r = r + 1
        LOOP
        IF DFx_QAny THEN anyValue = -1
        IF anyText <> 0 AND anyValue = 0 THEN ok = 0
        IF ok THEN ok = 1 + DFx_Kept&(j)
        IF ok THEN
            c = DFx_NumCol&(DFx_Qv(), rows)
        ELSE
            r = 0
            DO
                IF asWritten = 0 THEN
                    row = r
                    r = DFx_TextIds&(col, row, first, rows)
                END IF
                IF r >= rows THEN EXIT DO
                i = DFx_Qrow(first + r) + j
                id = 0
                IF i < DFx_Qrow(first + r + 1) THEN
                    a = DFx_Qa(i)
                    b = DFx_Qb(i)
                    IF DFx_Qk(i) <> 2 AND b >= a THEN
                        id = DFx_Known&(a, b)
                        IF id < 0 THEN id = DFx_Met&(a, b)
                    END IF
                    t = DFx_Field$(i)
                    IF asWritten = 0 AND (sheet = 0 OR DFx_Qk(i) = 0) AND LEN(t) <= 8 THEN IF DFx_NoValue&(t) THEN t = "": id = 0
                    IF id THEN
                        DFx_SRefs(id) = DFx_SRefs(id) + 1
                    ELSEIF t <> "" THEN
                        id = DFx_Id&(t)
                    END IF
                    IF DFx_Qk(i) = 2 THEN DFx_Qid(a) = id
                END IF
                DFx_Qi(r) = id
                r = r + 1
            LOOP
            c = DFx_NewCol&(2, rows)
            IF rows THEN
                m = _MEM(DFx_Qi())
                _MEMCOPY m, m.OFFSET, rows * 4&& TO DFx_CData(c), DFx_CData(c).OFFSET
            END IF
        END IF
        DFx_AddCol f, nm(j), c
    NEXT
    DFx_FieldFrame& = DFx_Checked&(f)
END FUNCTION

' DFx_Parse& for field i.
FUNCTION DFx_ParseField& (i AS LONG, v AS DOUBLE)
    DIM t AS STRING
    t = DFx_Field$(i)
    DFx_ParseField& = DFx_Parse&(t, 1, LEN(t), v)
END FUNCTION

' DFx_ReadText& with a list of columns that stay text as written.
FUNCTION DFx_ReadTexts& (delim AS STRING, header AS LONG, textCols AS STRING)
    DIM h AS LONG, n AS LONG, i AS LONG
    DFx_KeepNames = DFx_Clean$(textCols)
    h = DFx_ReadText&(delim, header)
    IF h <> 0 AND DFx_KeepNames <> "" THEN
        REDIM item(0 TO 0) AS STRING
        DFx_Split DFx_KeepNames, item(), n
        FOR i = 0 TO n - 1
            IF DFx_Find&(h, item(i)) < 0 THEN DFx_DropFrame h: h = 0: EXIT FOR
        NEXT
    END IF
    DFx_KeepNames = ""
    DFx_ReadTexts& = h
END FUNCTION

' -1 for a column that was text in an earlier part of a file read in parts.
FUNCTION DFx_Kept& (j AS LONG)
    IF j < DFx_KeepN THEN DFx_Kept& = DFx_Keep(j)
END FUNCTION

' -1 for a column that DFx_KeepNames keeps as text.
FUNCTION DFx_KeptName& (colName AS STRING)
    DIM n AS LONG, i AS LONG
    IF DFx_KeepNames = "" THEN EXIT FUNCTION
    REDIM item(0 TO 0) AS STRING
    DFx_Split DFx_KeepNames, item(), n
    FOR i = 0 TO n - 1
        IF item(i) = colName THEN DFx_KeptName& = -1
    NEXT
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
        ' twice as much, and a quarter more when that is a lot
        IF DFx_BCap < 33554432 THEN DFx_BCap = DFx_BCap * 2 ELSE DFx_BCap = DFx_BCap + DFx_BCap \ 4
        IF DFx_BCap < DFx_BN + n THEN DFx_BCap = DFx_BN + n
        DFx_BCap = DFx_BCap + 4096
        REDIM _PRESERVE DFx_B(0 TO DFx_BCap) AS _UNSIGNED _BYTE
    END IF
END SUB

' done of all rows are written to DFx_B(): makes room for the others, when they are like those.
SUB DFx_RoomFor (done AS LONG, all AS LONG)
    DIM size AS DOUBLE
    size = CDBL(DFx_BN) / done * all * 1.03 + 4096
    IF size > DFx_BCap AND size < 2000000000 THEN DFx_Room CLNG(size) - DFx_BN
END SUB

SUB DFx_PutText (s AS STRING)
    DIM i AS LONG
    DFx_Room LEN(s)
    FOR i = 1 TO LEN(s)
        DFx_B(DFx_BN) = ASC(s, i)
        DFx_BN = DFx_BN + 1
    NEXT
END SUB

' Makes the texts part(0) to part(n) the pieces for DFx_PutPiece.
SUB DFx_Pieces (part() AS STRING, n AS LONG)
    DIM i AS LONG, k AS LONG, size AS LONG
    REDIM DFx_PieceAt(0 TO n + 1) AS LONG
    FOR k = 0 TO n
        DFx_PieceAt(k) = size
        size = size + LEN(part(k))
    NEXT
    DFx_PieceAt(n + 1) = size
    REDIM DFx_Piece(0 TO size) AS _UNSIGNED _BYTE
    FOR k = 0 TO n
        FOR i = 1 TO LEN(part(k)): DFx_Piece(DFx_PieceAt(k) + i - 1) = ASC(part(k), i): NEXT
    NEXT
END SUB

' Puts piece k behind the text in DFx_B(), which must have room for it.
SUB DFx_PutPiece (k AS LONG)
    DIM i AS LONG
    FOR i = DFx_PieceAt(k) TO DFx_PieceAt(k + 1) - 1
        DFx_B(DFx_BN) = DFx_Piece(i)
        DFx_BN = DFx_BN + 1
    NEXT
END SUB

' Writes a number as DFx_Csv$ does, or as DFx_Value$ when csv is 0;
' there must be room for 80 bytes. 0 when it needs those functions (missing, very large
' and very small numbers, and 0 when csv is 0: it may be -0).
FUNCTION DFx_PutNumber& (v AS DOUBLE, csv AS LONG)
    DIM a AS DOUBLE, q AS _INTEGER64, r AS _INTEGER64, k AS LONG, n AS LONG, i AS LONG
    a = ABS(v)
    ' (a missing number fails every comparison)
    IF a < 1D15 THEN n = 1 ELSE EXIT FUNCTION
    IF a = 0 AND csv = 0 THEN EXIT FUNCTION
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
    END IF
    DFx_NoBytes
    DFx_Taken$ = s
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
        IF r = 1000 THEN DFx_RoomFor r, DFx_FRows(f)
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
    DIM v AS DOUBLE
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
        CASE "last": DFx_AggNumber& = 11
        CASE "var": DFx_AggNumber& = 12
        CASE "prod": DFx_AggNumber& = 13
        CASE "mode": DFx_AggNumber& = 14
        CASE "join": DFx_AggNumber& = 15
        CASE ELSE
            ' p90, p2.5: the value below which that many percent lie
            IF LCASE$(LEFT$(s, 1)) = "p" AND INSTR("0123456789", MID$(s, 2, 1)) > 0 AND LEN(s) > 1 THEN
                IF DFx_Number&(MID$(s, 2), v) THEN IF v <= 100 THEN DFx_AggNumber& = 10000 + CLNG(v * 100)
            END IF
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
        CASE 11: DFx_AggName$ = "last"
        CASE 12: DFx_AggName$ = "var"
        CASE 13: DFx_AggName$ = "prod"
        CASE 14: DFx_AggName$ = "mode"
        CASE 15: DFx_AggName$ = "join"
        CASE ELSE: DFx_AggName$ = "p" + DFx_Value$((fn - 10000) / 100)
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
    IF fn > 10 THEN DFx_Aggregate& = DFx_Aggregate2&(c, fn, g(), groups): EXIT FUNCTION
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
                    IF INSTR("(),+-*/%^=<>&", t) = 0 THEN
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
    REDIM DFx_MadeId(0 TO 1023) AS LONG
    REDIM DFx_MemoOp(0 TO 0) AS LONG
    DFx_MadeN = 0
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
    FOR i = 0 TO DFx_MadeN - 1: DFx_Unuse DFx_MadeId(i): NEXT
    DFx_MadeN = 0
    REDIM DFx_MadeId(0 TO 0) AS LONG
    REDIM DFx_MemoOp(0 TO 0) AS LONG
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
    a = DFx_ExprJoin&(f)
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
        b = DFx_ExprJoin&(f)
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
            b = DFx_ExprJoin&(f)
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

' Texts put together with &; a number becomes text. With a missing value the whole is missing.
FUNCTION DFx_ExprJoin& (f AS LONG)
    DIM a AS LONG, b AS LONG
    a = DFx_ExprSum&(f)
    IF a = 0 THEN EXIT FUNCTION
    DO WHILE DFx_Sym&("&")
        IF a <> 2 THEN DFx_Step 1, -1, 1: DFx_Step 117, -1, -1
        a = 2
        b = DFx_ExprSum&(f)
        IF b = 0 THEN EXIT FUNCTION
        IF b <> 2 THEN DFx_Step 1, -1, 1: DFx_Step 117, -1, -1
        DFx_Step 116, -1, -1
    LOOP
    DFx_ExprJoin& = a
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
    DIM n AS LONG, a AS LONG, firstKind AS LONG, anyText AS LONG, op AS LONG, sign AS STRING
    IF nm = "if" OR nm = "coalesce" THEN DFx_ExprCall& = DFx_ExprChoice&(f, nm): EXIT FUNCTION
    sign = DFx_FuncSign$(nm, op, a)
    IF sign <> "" THEN DFx_ExprCall& = DFx_ExprFunc&(f, nm, op, a, sign): EXIT FUNCTION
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
    DIM v(0 TO (DFx_StackMax + 3) * 1024) AS DOUBLE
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
                CASE IS > 100
                    sp = sp + DFx_StepNum(s)
                    DFx_EvalMore op, v(), (sp - 1) * 1024, n, start
                    IF DFx_Msg <> "" THEN EXIT SUB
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

' Joins a and b on nk columns; how: 1 inner, 2 left, 3 outer, 4 right, 5 semi, 6 anti.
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
    IF how > 4 THEN
        DIM ix(0 TO na) AS LONG
        FOR r = 0 TO na - 1
            k = g(r)
            j = 0
            IF k >= 0 THEN j = count(k)
            IF (j > 0) = (how = 5) THEN ix(n) = r: n = n + 1
        NEXT
        DFx_Join2& = DFx_Rows&(a, ix(), n)
        EXIT FUNCTION
    END IF
    FOR r = 0 TO na - 1
        k = g(r)
        j = 0
        IF k >= 0 THEN j = count(k)
        IF j = 0 AND how > 1 THEN j = 1
        total = total + j
    NEXT
    IF total + nb > 2147483000 THEN DFx_Say "the joined frame has too many rows (" + DFx_I$(total) + ")": EXIT FUNCTION
    DIM l(0 TO total + nb) AS LONG, q(0 TO total + nb) AS LONG
    IF how = 4 THEN
        ' for each row of b the rows of a that have its key, in order
        DIM firstA(0 TO kinds) AS LONG, followA(0 TO na) AS LONG
        FOR r = na - 1 TO 0 STEP -1
            k = g(r)
            IF k >= 0 THEN followA(r) = firstA(k): firstA(k) = r + 1
        NEXT
        FOR s = 0 TO nb - 1
            k = g(na + s)
            r = 0
            IF k >= 0 THEN r = firstA(k)
            IF r = 0 THEN l(n) = -1: q(n) = s: n = n + 1
            DO WHILE r
                l(n) = r - 1: q(n) = s: n = n + 1
                r = followA(r - 1)
            LOOP
        NEXT
        na = 0
    END IF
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
            IF i >= 0 THEN nm = nm + "_y"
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
        IF DFx_CKind(src(i)) = 2 AND DFx_NumbersOnly&(fn(i)) THEN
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

' ---------------------------------------------------------------- windows, bins and tables inside

FUNCTION DFx_Last& (rows AS LONG)
    IF rows > 0 THEN DFx_Last& = rows - 1
END FUNCTION

' -1 when a column of n values fits the frame (any does when it has no columns yet).
FUNCTION DFx_FitsRows& (f AS LONG, n AS LONG)
    IF DFx_FCols(f) = 0 OR n = DFx_FRows(f) THEN
        DFx_FitsRows& = -1
    ELSE
        DFx_Say DFx_I$(n) + " values for " + DFx_I$(DFx_FRows(f)) + " rows"
    END IF
END FUNCTION

' DFx_Placed&, also for a frame without columns, which takes the n rows of c.
FUNCTION DFx_FirstCol& (f AS LONG, colName AS STRING, c AS LONG, n AS LONG)
    DIM t AS LONG
    IF DFx_FCols(f) THEN DFx_FirstCol& = DFx_Placed&(f, colName, c): EXIT FUNCTION
    t = DFx_NewFrame&(n)
    DFx_FirstCol& = DFx_Placed&(t, colName, c)
    DFx_DropFrame t
END FUNCTION

' A copy of the frame with c as the column a program names.
FUNCTION DFx_Placed& (f AS LONG, colName AS STRING, c AS LONG)
    DFx_Placed& = DFx_WithCol&(f, DFx_Meant$(f, DFx_Clean$(colName)), c)
END FUNCTION

' The rows ix(), those of group 0 first, then group 1, ... in the order of ix(): group k is
' list(start(k)) to list(start(k + 1) - 1).
SUB DFx_InGroups (ix() AS LONG, n AS LONG, g() AS LONG, groups AS LONG, start() AS LONG, list() AS LONG)
    DIM i AS LONG, k AS LONG
    REDIM start(0 TO groups + 1) AS LONG
    REDIM list(0 TO n) AS LONG
    DIM at(0 TO groups) AS LONG
    FOR i = 0 TO n - 1
        k = g(ix(i))
        IF k >= 0 THEN start(k + 1) = start(k + 1) + 1
    NEXT
    FOR k = 0 TO groups - 1
        at(k) = start(k)
        start(k + 1) = start(k + 1) + start(k)
    NEXT
    FOR i = 0 TO n - 1
        k = g(ix(i))
        IF k >= 0 THEN list(at(k)) = ix(i): at(k) = at(k) + 1
    NEXT
END SUB

FUNCTION DFx_NumbersOnly& (fn AS LONG)
    DFx_NumbersOnly& = (fn <= 4 OR fn = 12 OR fn = 13 OR fn >= 10000)
END FUNCTION

' The aggregations DFx_Aggregate& does not do itself: 11 last, 12 var, 13 prod, 14 mode,
' 15 join, 10000 + 100 * p the percentile p.
FUNCTION DFx_Aggregate2& (c AS LONG, fn AS LONG, g() AS LONG, groups AS LONG)
    DIM rows AS LONG, r AS LONG, k AS LONG, i AS LONG, v AS DOUBLE, q AS DOUBLE, n AS LONG, kinds AS LONG
    DIM better AS LONG, res AS LONG, m AS _MEM, id AS LONG, s AS STRING, a AS LONG
    rows = DFx_CRows(c)
    DIM t(0 TO groups) AS DOUBLE, ix(0 TO groups) AS LONG
    FOR k = 0 TO groups - 1: ix(k) = -1: NEXT
    IF fn = 11 THEN
        FOR r = 0 TO rows - 1
            IF g(r) >= 0 THEN IF DFx_Missing&(c, r) = 0 THEN ix(g(r)) = r
        NEXT
        DFx_Aggregate2& = DFx_Take&(c, ix(), groups)
        EXIT FUNCTION
    END IF
    IF fn = 13 THEN
        FOR k = 0 TO groups - 1: t(k) = 1: NEXT
        FOR r = 0 TO rows - 1
            v = DFx_NumAt#(c, r)
            IF v = v AND g(r) >= 0 THEN t(g(r)) = t(g(r)) * v
        NEXT
        DFx_Aggregate2& = DFx_NumCol&(t(), groups)
        EXIT FUNCTION
    END IF
    IF fn = 14 THEN
        ' how often each value is in each group; the smallest one of those that tie
        DIM x(0 TO rows) AS DOUBLE, h(0 TO rows) AS LONG, key(0 TO rows) AS DOUBLE
        DFx_Keys c, key()
        DFx_Kinds key(), rows, h(), kinds
        FOR r = 0 TO rows - 1
            IF g(r) < 0 OR h(r) < 0 THEN x(r) = DFx_NaN# ELSE x(r) = CDBL(g(r)) * (kinds + 1) + h(r)
        NEXT
        DFx_Kinds x(), rows, h(), kinds
        DIM count(0 TO kinds) AS LONG
        FOR r = 0 TO rows - 1
            IF h(r) >= 0 THEN count(h(r)) = count(h(r)) + 1
        NEXT
        FOR r = 0 TO rows - 1
            IF h(r) >= 0 THEN
                k = g(r)
                i = ix(k)
                IF i < 0 THEN
                    better = -1
                ELSE
                    better = (count(h(r)) > count(h(i)) OR (count(h(r)) = count(h(i)) AND key(r) < key(i)))
                END IF
                IF better THEN ix(k) = r
            END IF
        NEXT
        DFx_Aggregate2& = DFx_Take&(c, ix(), groups)
        EXIT FUNCTION
    END IF
    ' the rest needs the rows of each group together
    REDIM start(0 TO 0) AS LONG
    REDIM list(0 TO 0) AS LONG
    DIM every(0 TO rows) AS LONG
    FOR r = 0 TO rows - 1
        IF DFx_Missing&(c, r) = 0 THEN every(n) = r: n = n + 1
    NEXT
    DFx_InGroups every(), n, g(), groups, start(), list()
    IF fn = 15 THEN
        res = DFx_NewCol&(2, groups)
        m = DFx_CData(res)
        FOR k = 0 TO groups - 1
            s = ""
            FOR i = start(k) TO start(k + 1) - 1
                IF i > start(k) THEN s = s + ", "
                s = s + DFx_CellText$(c, list(i))
            NEXT
            id = 0
            IF s <> "" THEN id = DFx_Id&(s)
            _MEMPUT m, m.OFFSET + k * 4, id
        NEXT
        DFx_Aggregate2& = res
        EXIT FUNCTION
    END IF
    DIM y(0 TO rows) AS DOUBLE
    FOR i = 0 TO start(groups) - 1: y(i) = DFx_NumAt#(c, list(i)): NEXT
    FOR k = 0 TO groups - 1
        a = start(k)
        n = start(k + 1) - a
        t(k) = DFx_NaN#
        IF fn = 12 THEN
            IF n > 1 THEN
                q = 0
                FOR i = a TO a + n - 1: q = q + y(i): NEXT
                q = q / n
                v = 0
                FOR i = a TO a + n - 1: v = v + (y(i) - q) * (y(i) - q): NEXT
                t(k) = v / (n - 1)
            END IF
        ELSEIF n > 0 THEN
            q = (fn - 10000) / 10000
            t(k) = DFx_Percentile#(y(), a, n, q)
        END IF
    NEXT
    DFx_Aggregate2& = DFx_NumCol&(t(), groups)
END FUNCTION

' Correlation (1), rank correlation (2) or covariance (3) of all pairs of number columns.
FUNCTION DFx_Pairs& (df AS LONG, cols AS STRING, way AS LONG)
    DIM n AS LONG, i AS LONG, j AS LONG, r AS LONG, k AS LONG, rows AS LONG, h AS LONG, c AS LONG, id AS LONG, m AS _MEM
    DIM ma AS DOUBLE, mb AS DOUBLE, sa AS DOUBLE, sb AS DOUBLE, sab AS DOUBLE, u AS DOUBLE, v AS DOUBLE, x AS DOUBLE
    REDIM item(0 TO 0) AS STRING
    REDIM idx(0 TO 0) AS LONG
    IF DFx_Ok&(df) = 0 THEN EXIT FUNCTION
    DFx_Split DFx_Clean$(cols), item(), n
    IF n THEN
        IF DFx_Listed&(df, item(), n, 0, idx()) = 0 THEN EXIT FUNCTION
        FOR i = 0 TO n - 1
            IF DFx_CKind(DFx_Col&(df, idx(i))) = 2 THEN DFx_Say "column '" + DFx_ColTitle$(df, idx(i)) + "' is text; this needs numbers": EXIT FUNCTION
        NEXT
    ELSE
        REDIM idx(0 TO DFx_FCols(df)) AS LONG
        FOR i = 0 TO DFx_FCols(df) - 1
            IF DFx_CKind(DFx_Col&(df, i)) = 1 THEN idx(n) = i: n = n + 1
        NEXT
        IF n = 0 THEN DFx_Say "the frame has no number columns": EXIT FUNCTION
    END IF
    rows = DFx_FRows(df)
    DIM res(0 TO CDBL(n) * n) AS DOUBLE, a(0 TO rows) AS DOUBLE, b(0 TO rows) AS DOUBLE
    DIM p(0 TO rows) AS DOUBLE, q(0 TO rows) AS DOUBLE
    FOR i = 0 TO n - 1
        DFx_Gather DFx_Col&(df, idx(i)), a(), 0
        FOR j = 0 TO i
            DFx_Gather DFx_Col&(df, idx(j)), b(), 0
            k = 0
            FOR r = 0 TO rows - 1
                u = a(r): v = b(r)
                IF u = u AND v = v THEN p(k) = u: q(k) = v: k = k + 1
            NEXT
            IF way = 2 THEN DFx_Ranked p(), k: DFx_Ranked q(), k
            ma = 0: mb = 0: sa = 0: sb = 0: sab = 0
            FOR r = 0 TO k - 1: ma = ma + p(r): mb = mb + q(r): NEXT
            IF k THEN ma = ma / k: mb = mb / k
            FOR r = 0 TO k - 1
                u = p(r) - ma: v = q(r) - mb
                sa = sa + u * u: sb = sb + v * v: sab = sab + u * v
            NEXT
            x = DFx_NaN#
            IF way = 3 THEN
                IF k > 1 THEN x = sab / (k - 1)
            ELSEIF sa > 0 AND sb > 0 THEN
                x = sab / (SQR(sa) * SQR(sb))
                IF x > 1 THEN x = 1
                IF x < -1 THEN x = -1
            END IF
            res(i * n + j) = x
            res(j * n + i) = x
        NEXT
    NEXT
    h = DFx_NewFrame&(n)
    c = DFx_NewCol&(2, n)
    m = DFx_CData(c)
    DIM one(0 TO n) AS DOUBLE
    FOR i = 0 TO n - 1
        id = DFx_Id&(DFx_ColTitle$(df, idx(i)))
        _MEMPUT m, m.OFFSET + i * 4, id
        FOR j = 0 TO n - 1: one(j) = res(i * n + j): NEXT
        DFx_AddCol h, DFx_ColTitle$(df, idx(i)), DFx_NumCol&(one(), n)
    NEXT
    DFx_FLabel(h) = c
    DFx_Pairs& = DFx_Checked&(h)
END FUNCTION

' The ranks of n numbers in their place, equal ones with the average.
SUB DFx_Ranked (v() AS DOUBLE, n AS LONG)
    DIM i AS LONG, j AS LONG, k AS LONG
    DIM s(0 TO n) AS DOUBLE, p(0 TO n) AS LONG, s2(0 TO n) AS DOUBLE, p2(0 TO n) AS LONG
    FOR i = 0 TO n - 1: s(i) = v(i): p(i) = i: NEXT
    DFx_MergeSort s(), p(), s2(), p2(), n
    DO WHILE i > 0 AND k < n
        j = k
        DO WHILE j + 1 < n
            IF s(j + 1) <> s(k) THEN EXIT DO
            j = j + 1
        LOOP
        FOR i = k TO j: v(p(i)) = (CDBL(k) + j) / 2 + 1: NEXT
        k = j + 1
    LOOP
END SUB

' x and y as a and b with the same columns, for DF_Concat&.
SUB DFx_Alike (a AS LONG, b AS LONG, join AS STRING, x AS LONG, y AS LONG)
    DIM i AS LONG, j AS LONG, nm AS STRING, outer AS LONG
    SELECT CASE LCASE$(DFx_Trim$(join))
        CASE "outer": outer = -1
        CASE "inner"
        CASE "same": x = DFx_Clone&(a): y = DFx_Clone&(b): EXIT SUB
        CASE ELSE: DFx_Say "unknown concat '" + join + "' (outer, inner)": EXIT SUB
    END SELECT
    x = DFx_NewFrame&(DFx_FRows(a))
    y = DFx_NewFrame&(DFx_FRows(b))
    FOR i = 0 TO DFx_FCols(a) - 1
        nm = DFx_ColTitle$(a, i)
        j = DFx_Look&(b, nm)
        IF j >= 0 OR outer <> 0 THEN
            DFx_AddCol x, nm, DFx_Share&(DFx_Col&(a, i))
            IF j >= 0 THEN DFx_AddCol y, nm, DFx_Share&(DFx_Col&(b, j)) ELSE DFx_AddCol y, nm, DFx_Empty&(DFx_CKind(DFx_Col&(a, i)), DFx_FRows(b))
        END IF
    NEXT
    IF outer = 0 THEN EXIT SUB
    FOR j = 0 TO DFx_FCols(b) - 1
        nm = DFx_ColTitle$(b, j)
        IF DFx_Look&(a, nm) < 0 THEN
            DFx_AddCol y, nm, DFx_Share&(DFx_Col&(b, j))
            DFx_AddCol x, nm, DFx_Empty&(DFx_CKind(DFx_Col&(b, j)), DFx_FRows(a))
        END IF
    NEXT
END SUB

' DF_Describe& of the text columns.
FUNCTION DFx_DescribeTexts& (df AS LONG)
    DIM h AS LONG, i AS LONG, c AS LONG, k AS LONG, r AS LONG, kinds AS LONG, m AS _MEM, id AS LONG, n AS LONG, freq AS LONG
    h = DFx_NewFrame&(4)
    REDIM g(0 TO DFx_FRows(df)) AS LONG
    DIM x(0 TO DFx_FRows(df)) AS DOUBLE, s(0 TO 3) AS STRING
    FOR i = 0 TO DFx_FCols(df) - 1
        c = DFx_Col&(df, i)
        IF DFx_CKind(c) = 2 THEN
            DFx_Gather c, x(), 0
            DFx_Kinds x(), DFx_FRows(df), g(), kinds
            n = 0
            freq = 0
            s(2) = ""
            r = DFx_ModeRow&(c)
            FOR k = 0 TO DFx_FRows(df) - 1
                IF g(k) >= 0 THEN
                    n = n + 1
                    IF g(k) = g(r) THEN freq = freq + 1
                END IF
            NEXT
            s(0) = DFx_I$(n)
            s(1) = DFx_I$(kinds)
            IF r >= 0 THEN s(2) = DFx_CellText$(c, r)
            s(3) = DFx_I$(freq)
            k = DFx_NewCol&(2, 4)
            m = DFx_CData(k)
            FOR r = 0 TO 3
                id = 0
                IF s(r) <> "" THEN id = DFx_Id&(s(r))
                _MEMPUT m, m.OFFSET + r * 4, id
            NEXT
            DFx_AddCol h, DFx_ColTitle$(df, i), k
        END IF
    NEXT
    IF DFx_FCols(h) = 0 THEN
        DFx_Say "describe 'text' needs at least one text column"
        DFx_DropFrame h
        EXIT FUNCTION
    END IF
    c = DFx_NewCol&(2, 4)
    m = DFx_CData(c)
    FOR k = 0 TO 3
        id = DFx_Id&(RTRIM$(MID$("count uniquetop   freq  ", k * 6 + 1, 6)))
        _MEMPUT m, m.OFFSET + k * 4, id
    NEXT
    DFx_FLabel(h) = c
    DFx_DescribeTexts& = h
END FUNCTION

' ---------------------------------------------------------------- dates inside

' A date is a day number (0 is 1970-01-01) and the seconds since midnight.

' The day number of a date of the years 1 to 9999.
FUNCTION DFx_DayOf& (year AS LONG, month AS LONG, day AS LONG)
    DIM y AS LONG, m AS LONG, e AS LONG, u AS LONG
    ' years from March on, so that the leap day is the last one
    y = year
    IF month <= 2 THEN y = y - 1: m = month + 9 ELSE m = month - 3
    e = y \ 400
    u = y - e * 400
    DFx_DayOf& = e * 146097 + u * 365 + u \ 4 - u \ 100 + (153 * m + 2) \ 5 + day - 1 - 719468
END FUNCTION

' Year, month and day of a day number.
SUB DFx_Civil (dayNum AS LONG, year AS LONG, month AS LONG, day AS LONG)
    DIM z AS LONG, e AS LONG, d AS LONG, u AS LONG, m AS LONG
    z = dayNum + 719468
    e = z \ 146097
    d = z - e * 146097
    u = (d - d \ 1460 + d \ 36524 - d \ 146096) \ 365
    d = d - (365 * u + u \ 4 - u \ 100)
    m = (5 * d + 2) \ 153
    day = d - (153 * m + 2) \ 5 + 1
    year = u + e * 400
    IF m < 10 THEN month = m + 3 ELSE month = m - 9: year = year + 1
END SUB

FUNCTION DFx_MonthDays& (year AS LONG, month AS LONG)
    SELECT CASE month
        CASE 2
            DFx_MonthDays& = 28
            IF (year MOD 4 = 0 AND year MOD 100 <> 0) OR year MOD 400 = 0 THEN DFx_MonthDays& = 29
        CASE 4, 6, 9, 11: DFx_MonthDays& = 30
        CASE ELSE: DFx_MonthDays& = 31
    END SELECT
END FUNCTION

' The day n months later, at most the last one of its month. Day numbers out of the years 1
' to 9999 stand for "none" (DFx_InYears&).
FUNCTION DFx_AddMonths& (dayNum AS LONG, n AS LONG)
    DIM y AS LONG, m AS LONG, d AS LONG, k AS LONG
    DFx_Civil dayNum, y, m, d
    IF ABS(n) > 200000 THEN DFx_AddMonths& = 9999999: EXIT FUNCTION
    k = y * 12 + m - 1 + n
    IF k < 12 OR k >= 120000 THEN DFx_AddMonths& = 9999999: EXIT FUNCTION
    y = k \ 12
    m = k MOD 12 + 1
    IF d > DFx_MonthDays&(y, m) THEN d = DFx_MonthDays&(y, m)
    DFx_AddMonths& = DFx_DayOf&(y, m, d)
END FUNCTION

' -1 for a day number of the years 1 to 9999.
FUNCTION DFx_InYears& (dayNum AS DOUBLE)
    DFx_InYears& = (dayNum >= -719162 AND dayNum <= 2932896)
END FUNCTION

FUNCTION DFx_Two$ (n AS LONG)
    IF n < 10 THEN DFx_Two$ = "0" + LTRIM$(STR$(n)) ELSE DFx_Two$ = LTRIM$(STR$(n))
END FUNCTION

' 2024-12-31, with clock <> 0 2024-12-31 23:59:00 (.250 when there are thousandths).
FUNCTION DFx_DateText$ (dayNum AS LONG, sec AS DOUBLE, clock AS LONG)
    DIM y AS LONG, m AS LONG, d AS LONG, s AS STRING
    DFx_Civil dayNum, y, m, d
    s = RIGHT$("000" + LTRIM$(STR$(y)), 4) + "-" + DFx_Two$(m) + "-" + DFx_Two$(d)
    IF clock THEN s = s + " " + DFx_ClockText$(sec)
    DFx_DateText$ = s
END FUNCTION

FUNCTION DFx_ClockText$ (sec AS DOUBLE)
    DIM t AS LONG, ms AS LONG, s AS STRING
    t = INT(sec)
    ms = CLNG((sec - t) * 1000)
    IF ms = 1000 THEN ms = 999
    s = DFx_Two$(t \ 3600) + ":" + DFx_Two$(t \ 60 MOD 60) + ":" + DFx_Two$(t MOD 60)
    IF ms THEN s = s + "." + RIGHT$("00" + LTRIM$(STR$(ms)), 3)
    DFx_ClockText$ = s
END FUNCTION

' The digits at byte p of s, at most most of them: their number, or -1 when there is none.
' p moves behind them; DFx_DateDigits is how many there were.
FUNCTION DFx_DateNum& (s AS STRING, p AS LONG, most AS LONG)
    DIM v AS LONG, c AS LONG, n AS LONG
    DO WHILE p <= LEN(s) AND n < most
        c = ASC(s, p) - 48
        IF c < 0 OR c > 9 THEN EXIT DO
        v = v * 10 + c
        n = n + 1
        p = p + 1
    LOOP
    DFx_DateDigits = n
    IF n = 0 THEN DFx_DateNum& = -1 ELSE DFx_DateNum& = v
END FUNCTION

' The byte at p, 0 behind the end.
FUNCTION DFx_ByteAt& (s AS STRING, p AS LONG)
    IF p <= LEN(s) THEN DFx_ByteAt& = ASC(s, p)
END FUNCTION

' The part of a second behind a dot at byte p (0 when there is none).
FUNCTION DFx_DateFraction# (s AS STRING, p AS LONG)
    DIM v AS DOUBLE, scale AS DOUBLE, c AS LONG
    IF DFx_ByteAt&(s, p) <> 46 THEN EXIT FUNCTION
    c = DFx_ByteAt&(s, p + 1)
    IF c < 48 OR c > 57 THEN EXIT FUNCTION
    p = p + 1
    scale = 1
    DO
        c = DFx_ByteAt&(s, p)
        IF c < 48 OR c > 57 THEN EXIT DO
        IF scale < 1D9 THEN scale = scale * 10: v = v * 10 + c - 48
        p = p + 1
    LOOP
    DFx_DateFraction# = INT(v / scale * 1000 + 1D-9) / 1000
END FUNCTION

' Reads 2024-12-31, 2024/12/31, 2024-12-31 23:59[:59[.999]] or with a T between, and a
' zone behind the time (Z, +07:00), which is turned into UTC. 0 when it is no date.
' DFx_DateClock says whether there is a time.
FUNCTION DFx_IsoDate& (text AS STRING, dayNum AS LONG, sec AS DOUBLE)
    DIM p AS LONG, y AS LONG, m AS LONG, d AS LONG, c AS LONG, h AS LONG, n AS LONG, t AS DOUBLE, zone AS LONG, s AS STRING
    DFx_DateClock = 0
    s = DFx_Trim$(text)
    p = 1
    y = DFx_DateNum&(s, p, 4)
    IF DFx_DateDigits <> 4 OR y = 0 THEN EXIT FUNCTION
    c = DFx_ByteAt&(s, p)
    IF c <> 45 AND c <> 47 THEN EXIT FUNCTION
    p = p + 1
    m = DFx_DateNum&(s, p, 2)
    IF DFx_ByteAt&(s, p) <> c OR m < 1 OR m > 12 THEN EXIT FUNCTION
    p = p + 1
    d = DFx_DateNum&(s, p, 2)
    IF d < 1 THEN EXIT FUNCTION
    IF d > DFx_MonthDays&(y, m) THEN EXIT FUNCTION
    dayNum = DFx_DayOf&(y, m, d)
    sec = 0
    IF p > LEN(s) THEN DFx_IsoDate& = -1: EXIT FUNCTION
    c = ASC(s, p)
    IF c <> 32 AND c <> 84 AND c <> 116 THEN EXIT FUNCTION
    p = p + 1
    h = DFx_DateNum&(s, p, 2)
    IF h < 0 OR h > 23 OR DFx_ByteAt&(s, p) <> 58 THEN EXIT FUNCTION
    p = p + 1
    n = DFx_DateNum&(s, p, 2)
    IF n < 0 OR n > 59 OR DFx_DateDigits < 2 THEN EXIT FUNCTION
    t = h * 3600& + n * 60
    IF DFx_ByteAt&(s, p) = 58 THEN
        p = p + 1
        n = DFx_DateNum&(s, p, 2)
        IF n < 0 OR n > 59 OR DFx_DateDigits < 2 THEN EXIT FUNCTION
        t = t + n + DFx_DateFraction#(s, p)
    END IF
    c = DFx_ByteAt&(s, p)
    IF c = 90 OR c = 122 THEN
        p = p + 1
    ELSEIF c = 43 OR c = 45 THEN
        p = p + 1
        h = DFx_DateNum&(s, p, 2)
        IF DFx_DateDigits < 2 OR h > 23 THEN EXIT FUNCTION
        n = 0
        IF DFx_ByteAt&(s, p) = 58 THEN p = p + 1: n = -1
        IF p <= LEN(s) OR n < 0 THEN n = DFx_DateNum&(s, p, 2): IF DFx_DateDigits < 2 OR n > 59 THEN EXIT FUNCTION
        zone = h * 3600& + n * 60
        IF c = 43 THEN zone = -zone
        t = t + zone
        IF t < 0 THEN t = t + 86400: dayNum = dayNum - 1
        IF t >= 86400 THEN t = t - 86400: dayNum = dayNum + 1
        IF DFx_InYears&(dayNum) = 0 THEN EXIT FUNCTION
    END IF
    IF p <= LEN(s) THEN EXIT FUNCTION
    sec = t
    DFx_DateClock = -1
    DFx_IsoDate& = -1
END FUNCTION

' Name n (from 1) of a month (kind 1 whole, 2 short) or a weekday (3 whole, 4 short).
FUNCTION DFx_DateName$ (kind AS LONG, n AS LONG, thai AS LONG)
    DIM s AS STRING, i AS LONG, p AS LONG, q AS LONG
    IF thai THEN
        SELECT CASE kind
            CASE 1, 2: DFx_DateName$ = stMonthName$(n, kind = 2): EXIT FUNCTION
            CASE ELSE: DFx_DateName$ = stWeekdayName$(n MOD 7, kind = 4): EXIT FUNCTION
        END SELECT
    ELSE
        SELECT CASE kind
            CASE 1, 2: s = "January,February,March,April,May,June,July,August,September,October,November,December,"
            CASE ELSE: s = "Monday,Tuesday,Wednesday,Thursday,Friday,Saturday,Sunday,"
        END SELECT
    END IF
    p = 1
    FOR i = 1 TO n
        q = INSTR(p, s, ",")
        IF i < n THEN p = q + 1
    NEXT
    s = MID$(s, p, q - p)
    IF thai = 0 AND (kind = 2 OR kind = 4) THEN s = LEFT$(s, 3)
    DFx_DateName$ = s
END FUNCTION

' Cuts a format such as "dd/mm/yyyy" into pieces, DFx_DateCode() and DFx_DateLit(): 1 yyyy,
' 2 yy, 3 bbbb, 4 bb, 5 m, 6 mmm, 7 mmmm, 8 d, 9 ddd, 10 dddd, 11 h, 12 n (minutes; also m
' behind h), 13 s, 14 ampm; 0 any other text (letters go between single quotes).
' DFx_DateWide() is 2 for a number with a leading 0. 0 with an error when it cannot be read.
FUNCTION DFx_DatePattern& (format AS STRING)
    DIM i AS LONG, j AS LONG, n AS LONG, ch AS STRING, code AS LONG, last AS LONG, k AS LONG, lit AS STRING, has AS LONG
    IF format = DFx_DateSource AND DFx_DateN > 0 THEN DFx_DatePattern& = -1: EXIT FUNCTION
    DFx_DateN = 0
    REDIM DFx_DateCode(0 TO LEN(format)) AS LONG
    REDIM DFx_DateWide(0 TO LEN(format)) AS LONG
    REDIM DFx_DateLit(0 TO LEN(format)) AS STRING
    i = 1
    DO WHILE i <= LEN(format)
        ch = LCASE$(MID$(format, i, 1))
        code = 0
        n = 1
        lit = MID$(format, i, 1)
        IF ch = "'" THEN
            j = INSTR(i + 1, format, "'")
            IF j = 0 THEN DFx_Say "the date format '" + format + "' has a quote that is not closed": EXIT FUNCTION
            lit = MID$(format, i + 1, j - i - 1)
            n = j - i + 1
        ELSEIF LCASE$(MID$(format, i, 4)) = "ampm" THEN
            code = 14
            n = 4
        ELSEIF INSTR("ybmdhns", ch) THEN
            DO WHILE LCASE$(MID$(format, i + n, 1)) = ch: n = n + 1: LOOP
            IF n > 4 THEN DFx_Say "the date format '" + format + "' has too many " + ch: EXIT FUNCTION
            SELECT CASE ch
                CASE "y": IF n > 2 THEN code = 1 ELSE code = 2
                CASE "b": IF n > 2 THEN code = 3 ELSE code = 4
                CASE "m"
                    code = n + 3
                    IF n < 3 THEN IF last = 11 THEN code = 12 ELSE code = 5
                CASE "d": IF n < 3 THEN code = 8 ELSE code = n + 6
                CASE "h": code = 11
                CASE "n": code = 12
                CASE "s": code = 13
            END SELECT
            last = code
            has = -1
        END IF
        k = DFx_DateN
        IF code = 0 AND k > 0 THEN IF DFx_DateCode(k - 1) = 0 THEN DFx_DateLit(k - 1) = DFx_DateLit(k - 1) + lit: k = -1
        IF k >= 0 THEN
            DFx_DateCode(k) = code
            DFx_DateWide(k) = n
            IF code = 0 THEN DFx_DateLit(k) = lit
            DFx_DateN = k + 1
        END IF
        i = i + n
    LOOP
    DFx_DateSource = format
    IF has THEN
        DFx_DatePattern& = -1
    ELSE
        DFx_DateN = 0
        DFx_Say "'" + format + "' is not a date format (such as dd/mm/yyyy)"
    END IF
END FUNCTION

' A date written by the pieces of the format.
FUNCTION DFx_ShowDate$ (dayNum AS LONG, sec AS DOUBLE, thai AS LONG)
    DIM i AS LONG, s AS STRING, y AS LONG, m AS LONG, d AS LONG, t AS LONG, v AS LONG, twelve AS LONG
    DFx_Civil dayNum, y, m, d
    t = INT(sec)
    FOR i = 0 TO DFx_DateN - 1
        IF DFx_DateCode(i) = 14 THEN twelve = -1
    NEXT
    FOR i = 0 TO DFx_DateN - 1
        v = -1
        SELECT CASE DFx_DateCode(i)
            CASE 0: s = s + DFx_DateLit(i)
            CASE 1: s = s + RIGHT$("000" + LTRIM$(STR$(y)), 4)
            CASE 2: s = s + DFx_Two$(y MOD 100)
            CASE 3: s = s + RIGHT$("000" + LTRIM$(STR$(y + 543)), LEN(DFx_I$(y + 543)) - (y + 543 < 1000))
            CASE 4: s = s + DFx_Two$(stBuddhistYear&(y) MOD 100)
            CASE 5: v = m
            CASE 6: s = s + DFx_DateName$(2, m, thai)
            CASE 7: s = s + DFx_DateName$(1, m, thai)
            CASE 8: v = d
            CASE 9: s = s + DFx_DateName$(4, DFx_WeekDay&(dayNum), thai)
            CASE 10: s = s + DFx_DateName$(3, DFx_WeekDay&(dayNum), thai)
            CASE 11
                v = t \ 3600
                IF twelve THEN v = (v + 11) MOD 12 + 1
            CASE 12: v = t \ 60 MOD 60
            CASE 13: v = t MOD 60
            CASE 14: IF t < 43200 THEN s = s + "AM" ELSE s = s + "PM"
        END SELECT
        IF v >= 0 THEN IF DFx_DateWide(i) = 2 THEN s = s + DFx_Two$(v) ELSE s = s + LTRIM$(STR$(v))
    NEXT
    DFx_ShowDate$ = s
END FUNCTION

' 1 is Monday, 7 Sunday.
FUNCTION DFx_WeekDay& (dayNum AS LONG)
    DFx_WeekDay& = (dayNum + 719162) MOD 7 + 1
END FUNCTION

' The week of the year as ISO 8601 counts: from Monday, week 1 has the first Thursday.
FUNCTION DFx_WeekOf& (dayNum AS LONG)
    DIM y AS LONG, m AS LONG, d AS LONG, thursday AS LONG
    thursday = dayNum - DFx_WeekDay&(dayNum) + 4
    DFx_Civil thursday, y, m, d
    DFx_WeekOf& = (thursday - DFx_DayOf&(y, 1, 1)) \ 7 + 1
END FUNCTION

' ---------------------------------------------------------------- text, date and other functions of expressions

' The number, the kind of the result and the kinds of the values of a function: "t" a text,
' "n" a number, behind "|" those that may be left out. "" when there is none of that name.
FUNCTION DFx_FuncSign$ (nm AS STRING, op AS LONG, kind AS LONG)
    DIM s AS STRING
    kind = 2
    SELECT CASE nm
        CASE "upper": op = 101: s = "t"
        CASE "lower": op = 102: s = "t"
        CASE "title": op = 103: s = "t"
        CASE "trim": op = 104: s = "t"
        CASE "ltrim": op = 105: s = "t"
        CASE "rtrim": op = 106: s = "t"
        CASE "left": op = 107: s = "tn"
        CASE "right": op = 108: s = "tn"
        CASE "mid": op = 109: s = "tn|n"
        CASE "replace": op = 110: s = "ttt"
        CASE "padleft": op = 111: s = "tn|t"
        CASE "padright": op = 112: s = "tn|t"
        CASE "split": op = 113: s = "ttn"
        CASE "extract": op = 114: s = "tt|n"
        CASE "rereplace": op = 115: s = "ttt"
        CASE "text": op = 117: s = "n|n"
        CASE "len": op = 121: s = "t": kind = 1
        CASE "find": op = 122: s = "tt": kind = 1
        CASE "num": op = 123: s = "t": kind = 1
        CASE "contains": op = 124: s = "tt": kind = 3
        CASE "startswith": op = 125: s = "tt": kind = 3
        CASE "endswith": op = 126: s = "tt": kind = 3
        CASE "matches": op = 127: s = "tt": kind = 3
        CASE "year": op = 131: s = "t": kind = 1
        CASE "month": op = 132: s = "t": kind = 1
        CASE "day": op = 133: s = "t": kind = 1
        CASE "weekday": op = 134: s = "t": kind = 1
        CASE "week": op = 135: s = "t": kind = 1
        CASE "quarter": op = 136: s = "t": kind = 1
        CASE "yearday": op = 137: s = "t": kind = 1
        CASE "hour": op = 138: s = "t": kind = 1
        CASE "minute": op = 139: s = "t": kind = 1
        CASE "second": op = 140: s = "t": kind = 1
        CASE "byear": op = 141: s = "t": kind = 1
        CASE "days": op = 142: s = "t": kind = 1
        CASE "date": op = 143: s = "n"
        CASE "adddays": op = 144: s = "tn"
        CASE "addmonths": op = 145: s = "tn"
        CASE "datetext": op = 146: s = "tt|t"
        CASE "today": op = 147: s = "-"
        CASE "sign": op = 161: s = "n": kind = 1
        CASE "trunc": op = 162: s = "n": kind = 1
        CASE "sin": op = 163: s = "n": kind = 1
        CASE "cos": op = 164: s = "n": kind = 1
        CASE "tan": op = 165: s = "n": kind = 1
        CASE "clip": op = 166: s = "nnn": kind = 1
        CASE "between": op = 167: s = "nnn": kind = 3
        CASE "row": op = 168: s = "-": kind = 1
    END SELECT
    DFx_FuncSign$ = s
END FUNCTION

' A call of one of these functions, from behind its bracket; DFx_FuncSign$ has found it.
FUNCTION DFx_ExprFunc& (f AS LONG, nm AS STRING, op AS LONG, kind AS LONG, sign AS STRING)
    DIM n AS LONG, a AS LONG, want AS STRING, least AS LONG, most AS LONG
    IF sign <> "-" THEN
        least = INSTR(sign, "|") - 1
        IF least < 0 THEN least = LEN(sign)
        want = LEFT$(sign, least) + MID$(sign, least + 2)
        most = LEN(want)
    END IF
    IF DFx_Sym&(")") = 0 THEN
        DO
            IF DFx_Deeper& = 0 THEN EXIT FUNCTION
            a = DFx_ExprOr&(f)
            DFx_Depth = DFx_Depth - 1
            IF a = 0 THEN EXIT FUNCTION
            n = n + 1
            IF n <= most THEN
                IF MID$(want, n, 1) = "t" AND a <> 2 THEN DFx_Say "expression: value " + DFx_I$(n) + " of " + nm + "() must be a text": EXIT FUNCTION
                IF MID$(want, n, 1) = "n" AND a = 2 THEN DFx_Say "expression: value " + DFx_I$(n) + " of " + nm + "() must be a number": EXIT FUNCTION
            END IF
        LOOP WHILE DFx_Sym&(",")
        IF DFx_Expect&(")") = 0 THEN EXIT FUNCTION
    END IF
    IF n < least OR n > most THEN
        want = DFx_I$(least)
        IF most > least THEN want = want + " to " + DFx_I$(most)
        DFx_Say "expression: " + nm + "() takes " + want + " value(s), not " + DFx_I$(n)
        EXIT FUNCTION
    END IF
    IF n < most THEN
        ' the value that was left out
        SELECT CASE op
            CASE 109: DFx_Step 1, 1000000000, 1
            CASE 111, 112: DFx_Step 2, DFx_Id&(" "), 1
            CASE 114: DFx_Step 1, 0, 1
            CASE 117: DFx_Step 1, -1, 1
            CASE 146: DFx_Step 2, DFx_Id&("en"), 1
        END SELECT
    END IF
    DFx_Step op, 1 - most, 1 - most
    DFx_ExprFunc& = kind
END FUNCTION

' if(condition, value, other value) and coalesce(a, b, ...), from behind the bracket.
FUNCTION DFx_ExprChoice& (f AS LONG, nm AS STRING)
    DIM a AS LONG, kind AS LONG, n AS LONG, first AS LONG
    first = 1
    IF nm = "if" THEN first = 2
    DO
        IF DFx_Deeper& = 0 THEN EXIT FUNCTION
        a = DFx_ExprOr&(f)
        DFx_Depth = DFx_Depth - 1
        IF a = 0 THEN EXIT FUNCTION
        n = n + 1
        IF n < first THEN
            IF a <> 3 THEN DFx_Say "expression: if() needs a condition first, such as age >= 18": EXIT FUNCTION
        ELSEIF n = first THEN
            kind = a
        ELSE
            IF (a = 2) <> (kind = 2) THEN DFx_Say "expression: the values of " + nm + "() must be all texts or all numbers": EXIT FUNCTION
            IF a <> kind THEN kind = 1
            IF nm <> "if" THEN IF kind = 2 THEN DFx_Step 152, -1, -1 ELSE DFx_Step 151, -1, -1
        END IF
    LOOP WHILE DFx_Sym&(",")
    IF DFx_Expect&(")") = 0 THEN EXIT FUNCTION
    IF nm = "if" THEN
        IF n <> 3 THEN DFx_Say "expression: if() takes 3 values, not " + DFx_I$(n): EXIT FUNCTION
        IF kind = 2 THEN DFx_Step 154, -2, -2 ELSE DFx_Step 153, -2, -2
    ELSEIF n < 2 THEN
        DFx_Say "expression: coalesce() takes 2 values or more"
        EXIT FUNCTION
    END IF
    DFx_ExprChoice& = kind
END FUNCTION

' The number of a text an expression makes: it is kept until DFx_EndExpr. "" is missing.
FUNCTION DFx_Made& (s AS STRING)
    DIM id AS LONG
    IF s = "" THEN EXIT FUNCTION
    id = DFx_Id&(s)
    IF DFx_MadeN > UBOUND(DFx_MadeId) THEN REDIM _PRESERVE DFx_MadeId(0 TO DFx_MadeN * 2) AS LONG
    DFx_MadeId(DFx_MadeN) = id
    DFx_MadeN = DFx_MadeN + 1
    DFx_Made& = id
END FUNCTION

' Runs step op (above 100) for n + 1 rows; the values of the call lie at a, a + 1024 and a +
' 2048 of v(), the result goes to a. start is the number of the first row.
SUB DFx_EvalMore (op AS LONG, v() AS DOUBLE, a AS LONG, n AS LONG, start AS LONG)
    DIM i AS LONG, x AS DOUBLE, y AS DOUBLE, z AS DOUBLE, res AS DOUBLE, h AS LONG, nan AS DOUBLE, id AS LONG
    nan = DFx_NaN#
    SELECT CASE op
        CASE 147
            id = DFx_Made&(MID$(DATE$, 7, 4) + "-" + LEFT$(DATE$, 2) + "-" + MID$(DATE$, 4, 2))
            FOR i = a TO a + n: v(i) = id: NEXT
        CASE 151
            FOR i = a TO a + n
                IF v(i) <> v(i) THEN v(i) = v(i + 1024)
            NEXT
        CASE 152
            FOR i = a TO a + n
                IF v(i) = 0 THEN v(i) = v(i + 1024)
            NEXT
        CASE 153, 154
            FOR i = a TO a + n
                IF v(i) <> 0 THEN v(i) = v(i + 1024) ELSE v(i) = v(i + 2048)
                IF op = 154 THEN
                    id = v(i)
                    IF id THEN IF LEN(DFx_S(id)) = 0 THEN v(i) = 0
                END IF
            NEXT
        CASE 161: FOR i = a TO a + n: IF v(i) = v(i) THEN v(i) = SGN(v(i))
            NEXT
        CASE 162: FOR i = a TO a + n: v(i) = FIX(v(i)): NEXT
        CASE 163: FOR i = a TO a + n: v(i) = SIN(v(i)): NEXT
        CASE 164: FOR i = a TO a + n: v(i) = COS(v(i)): NEXT
        CASE 165: FOR i = a TO a + n: v(i) = TAN(v(i)): NEXT
        CASE 166
            FOR i = a TO a + n
                IF v(i) < v(i + 1024) THEN v(i) = v(i + 1024)
                IF v(i) > v(i + 2048) THEN v(i) = v(i + 2048)
            NEXT
        CASE 167: FOR i = a TO a + n: v(i) = -(v(i) >= v(i + 1024) AND v(i) <= v(i + 2048)): NEXT
        CASE 168: FOR i = 0 TO n: v(a + i) = start + i: NEXT
        CASE ELSE
            ' texts: most columns repeat theirs, so the last results are remembered
            IF UBOUND(DFx_MemoOp) = 0 THEN
                REDIM DFx_MemoOp(0 TO 4095) AS LONG
                REDIM DFx_MemoX(0 TO 4095) AS DOUBLE
                REDIM DFx_MemoY(0 TO 4095) AS DOUBLE
                REDIM DFx_MemoZ(0 TO 4095) AS DOUBLE
                REDIM DFx_MemoR(0 TO 4095) AS DOUBLE
            END IF
            FOR i = a TO a + n
                x = v(i)
                y = 0: z = 0
                IF op <> 143 THEN y = v(i + 1024): z = v(i + 2048)
                SELECT CASE op
                    CASE 101 TO 106, 121, 123, 131 TO 143: y = 0: z = 0
                    CASE 107, 108, 116, 117, 122, 124 TO 127, 144, 145: z = 0
                END SELECT
                h = -1
                IF op <> 117 AND op <> 143 THEN
                    id = x
                    h = (id * 31 + op) AND 4095
                    IF DFx_MemoOp(h) = op THEN
                        IF DFx_MemoX(h) = x AND DFx_MemoY(h) = y AND DFx_MemoZ(h) = z THEN v(i) = DFx_MemoR(h): _CONTINUE
                    END IF
                END IF
                IF op >= 131 THEN
                    res = DFx_DateFunc#(op, x, y, z)
                ELSE
                    res = DFx_TextFunc#(op, x, y, z)
                END IF
                IF DFx_Msg <> "" THEN EXIT FOR
                v(i) = res
                IF h >= 0 THEN DFx_MemoOp(h) = op: DFx_MemoX(h) = x: DFx_MemoY(h) = y: DFx_MemoZ(h) = z: DFx_MemoR(h) = res
            NEXT
    END SELECT
END SUB

' A whole number from 0 to 1000000000 for a length or place in a text.
FUNCTION DFx_Count& (x AS DOUBLE)
    IF x > 0 THEN IF x < 1000000000 THEN DFx_Count& = INT(x) ELSE DFx_Count& = 1000000000
END FUNCTION

' The text functions: x, y and z are numbers, or the numbers of texts (0 is missing).
FUNCTION DFx_TextFunc# (op AS LONG, x AS DOUBLE, y AS DOUBLE, z AS DOUBLE)
    DIM s AS STRING, t AS STRING, u AS STRING, k AS LONG, n AS LONG, p AS LONG, q AS LONG, d AS DOUBLE
    IF op = 117 THEN
        ' text(number[, decimals])
        IF x <> x THEN EXIT FUNCTION
        IF y >= 0 AND ABS(x) <= 1D300 THEN
            IF y > 20 THEN k = 20 ELSE k = INT(y)
            DFx_TextFunc# = DFx_Made&(DFx_Fixed$(x, k))
        ELSE
            DFx_TextFunc# = DFx_Made&(DFx_Csv$(x))
        END IF
        EXIT FUNCTION
    END IF
    IF x = 0 THEN
        ' a function of a missing text is missing, and a condition false
        IF op = 121 OR op = 122 OR op = 123 THEN DFx_TextFunc# = DFx_NaN#
        EXIT FUNCTION
    END IF
    k = x
    s = DFx_S(k)
    SELECT CASE op
        CASE 101: DFx_TextFunc# = DFx_Made&(Utf8_Upper$(s))
        CASE 102: DFx_TextFunc# = DFx_Made&(Utf8_Lower$(s))
        CASE 103
            ' the first letter of every word large, the others small
            u = Utf8_Lower$(s)
            p = 1
            k = -1
            DO WHILE p <= LEN(u)
                t = Utf8_Left$(MID$(u, p, 4), 1)
                IF t = "" THEN EXIT DO
                SELECT CASE ASC(t)
                    CASE 48 TO 57, 39, IS > 127: q = 0
                    CASE 65 TO 90, 97 TO 122: q = 0
                    CASE ELSE: q = -1
                END SELECT
                IF DFx_Space&(u, p) THEN q = -1
                IF q THEN
                    k = -1
                ELSEIF k THEN
                    k = 0
                    n = LEN(t)
                    t = Utf8_Upper$(t)
                    u = LEFT$(u, p - 1) + t + MID$(u, p + n)
                END IF
                p = p + LEN(t)
            LOOP
            DFx_TextFunc# = DFx_Made&(u)
        CASE 104: DFx_TextFunc# = DFx_Made&(DFx_Trim$(s))
        CASE 105: t = DFx_Trim$(s + "x"): DFx_TextFunc# = DFx_Made&(LEFT$(t, LEN(t) - 1))
        CASE 106: DFx_TextFunc# = DFx_Made&(MID$(DFx_Trim$("x" + s), 2))
        CASE 107: DFx_TextFunc# = DFx_Made&(Utf8_Left$(s, DFx_Count&(y)))
        CASE 108: DFx_TextFunc# = DFx_Made&(Utf8_Right$(s, DFx_Count&(y)))
        CASE 109
            IF y >= 1 AND z >= 1 THEN DFx_TextFunc# = DFx_Made&(Utf8_Mid$(s, DFx_Count&(y), DFx_Count&(z)))
        CASE 110
            IF y = 0 THEN DFx_TextFunc# = x: EXIT FUNCTION
            k = y: t = DFx_S(k)
            IF z THEN k = z: u = DFx_S(k)
            IF t = "" THEN DFx_TextFunc# = x: EXIT FUNCTION
            DFx_TextFunc# = DFx_Made&(DFx_Swapped$(s, t, u))
        CASE 111, 112
            IF z = 0 THEN DFx_TextFunc# = x: EXIT FUNCTION
            k = z: t = Utf8_Left$(DFx_S(k), 1)
            n = DFx_Count&(y) - Utf8_Len&(s)
            IF n > 100000 THEN DFx_Say "expression: a text can be padded to 100000 characters at most": EXIT FUNCTION
            IF n > 0 AND t <> "" THEN
                u = SPACE$(n * LEN(t))
                FOR p = 0 TO n - 1: MID$(u, p * LEN(t) + 1, LEN(t)) = t: NEXT
                IF op = 111 THEN s = u + s ELSE s = s + u
                DFx_TextFunc# = DFx_Made&(s)
            ELSE
                DFx_TextFunc# = x
            END IF
        CASE 113
            ' part z (from 1, or from the end with -1) between the separators y
            IF y = 0 OR z <> z OR z = 0 THEN EXIT FUNCTION
            k = y: t = DFx_S(k)
            IF t = "" THEN EXIT FUNCTION
            IF ABS(z) > 1000000000 THEN EXIT FUNCTION
            k = INT(z)
            IF k < 0 THEN
                p = 1: n = 1
                DO
                    p = INSTR(p, s, t)
                    IF p = 0 THEN EXIT DO
                    n = n + 1
                    p = p + LEN(t)
                LOOP
                k = n + k + 1
                IF k < 1 THEN EXIT FUNCTION
            END IF
            p = 1
            FOR n = 1 TO k
                q = INSTR(p, s, t)
                IF q = 0 THEN
                    IF n < k THEN EXIT FUNCTION
                    q = LEN(s) + 1
                END IF
                IF n < k THEN p = q + LEN(t)
            NEXT
            DFx_TextFunc# = DFx_Made&(MID$(s, p, q - p))
        CASE 114, 115, 127
            IF y = 0 THEN EXIT FUNCTION
            k = y: t = DFx_S(k)
            Core_SetError ""
            IF op = 127 THEN
                d = -Regex_Test&(t, s)
            ELSEIF op = 114 THEN
                u = Regex_Find$(t, s)
                IF Regex_Pos& THEN IF z > 0 THEN u = Regex_Group$(DFx_Count&(z))
            ELSE
                IF z THEN k = z: u = DFx_S(k)
                u = Regex_Replace$(t, s, u)
            END IF
            IF LastError$ <> "" THEN DFx_Say "expression: the pattern '" + t + "' is wrong: " + LastError$: EXIT FUNCTION
            IF op = 127 THEN DFx_TextFunc# = d ELSE DFx_TextFunc# = DFx_Made&(DFx_Clean$(u))
        CASE 116
            IF y = 0 THEN EXIT FUNCTION
            k = y
            DFx_TextFunc# = DFx_Made&(s + DFx_S(k))
        CASE 121: DFx_TextFunc# = Utf8_Len&(s)
        CASE 122, 124, 125, 126
            IF y = 0 THEN EXIT FUNCTION
            k = y: t = DFx_S(k)
            SELECT CASE op
                CASE 122
                    p = INSTR(s, t)
                    IF p THEN DFx_TextFunc# = Utf8_Len&(LEFT$(s, p - 1)) + 1
                CASE 124: DFx_TextFunc# = -(INSTR(s, t) > 0)
                CASE 125: DFx_TextFunc# = -(LEFT$(s, LEN(t)) = t)
                CASE 126: DFx_TextFunc# = -(RIGHT$(s, LEN(t)) = t)
            END SELECT
        CASE 123
            IF DFx_Number&(s, d) THEN DFx_TextFunc# = d ELSE DFx_TextFunc# = DFx_NaN#
    END SELECT
END FUNCTION

' s with every old replaced by fresh.
FUNCTION DFx_Swapped$ (s AS STRING, old AS STRING, fresh AS STRING)
    DIM p AS LONG, q AS LONG, buf AS STRING
    p = 1
    DO
        q = INSTR(p, s, old)
        IF q = 0 THEN EXIT DO
        buf = buf + MID$(s, p, q - p) + fresh
        p = q + LEN(old)
    LOOP
    DFx_Swapped$ = buf + MID$(s, p)
END FUNCTION

' The date functions: x is the number of a text (143: a number of days).
FUNCTION DFx_DateFunc# (op AS LONG, x AS DOUBLE, y AS DOUBLE, z AS DOUBLE)
    DIM k AS LONG, day AS LONG, sec AS DOUBLE, yy AS LONG, mm AS LONG, dd AS LONG, clock AS LONG, t AS DOUBLE, thai AS LONG
    IF op = 143 THEN
        t = INT(x)
        IF x <> x OR DFx_InYears&(t) = 0 THEN EXIT FUNCTION
        day = t
        sec = INT((x - t) * 86400000 + .5#) / 1000
        IF sec >= 86400 THEN sec = 0: day = day + 1
        IF DFx_InYears&(day) THEN DFx_DateFunc# = DFx_Made&(DFx_DateText$(day, sec, sec <> 0))
        EXIT FUNCTION
    END IF
    IF x = 0 THEN
        IF op <= 142 THEN DFx_DateFunc# = DFx_NaN#
        EXIT FUNCTION
    END IF
    k = x
    IF DFx_IsoDate&(DFx_S(k), day, sec) = 0 THEN
        DFx_Say "expression: '" + DFx_S(k) + "' is not a date such as 2024-12-31 (DF_ToDate reads other forms)"
        EXIT FUNCTION
    END IF
    clock = DFx_DateClock
    DFx_Civil day, yy, mm, dd
    SELECT CASE op
        CASE 131: DFx_DateFunc# = yy
        CASE 132: DFx_DateFunc# = mm
        CASE 133: DFx_DateFunc# = dd
        CASE 134: DFx_DateFunc# = DFx_WeekDay&(day)
        CASE 135: DFx_DateFunc# = DFx_WeekOf&(day)
        CASE 136: DFx_DateFunc# = (mm - 1) \ 3 + 1
        CASE 137: DFx_DateFunc# = day - DFx_DayOf&(yy, 1, 1) + 1
        CASE 138: DFx_DateFunc# = INT(sec / 3600)
        CASE 139: DFx_DateFunc# = INT(sec / 60) MOD 60
        CASE 140: DFx_DateFunc# = sec - INT(sec / 60) * 60
        CASE 141: DFx_DateFunc# = stBuddhistYear&(yy)
        CASE 142: DFx_DateFunc# = day + sec / 86400
        CASE 144
            ' a part of a day moves the time
            IF y <> y OR ABS(y) > 4000000 THEN EXIT FUNCTION
            IF y = INT(y) THEN
                t = day + y
            ELSE
                t = INT(y)
                sec = INT((sec + (y - t) * 86400) * 1000 + .5#) / 1000
                t = t + day
                clock = -1
                IF sec >= 86400 THEN sec = sec - 86400: t = t + 1
            END IF
            IF DFx_InYears&(t) THEN day = t: DFx_DateFunc# = DFx_Made&(DFx_DateText$(day, sec, clock))
        CASE 145
            IF y <> y OR ABS(y) > 200000 THEN EXIT FUNCTION
            k = FIX(y)
            day = DFx_AddMonths&(day, k)
            IF DFx_InYears&(day) THEN DFx_DateFunc# = DFx_Made&(DFx_DateText$(day, sec, clock))
        CASE 146
            IF y = 0 THEN EXIT FUNCTION
            k = z
            IF k THEN thai = (LCASE$(DFx_S(k)) = "th")
            k = y
            IF DFx_DatePattern&(DFx_S(k)) THEN DFx_DateFunc# = DFx_Made&(DFx_ShowDate$(day, sec, thai))
    END SELECT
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

' ---------------------------------------------------------------- Excel files

' Adds the frame as a sheet of the next workbook DF_SaveSheets writes: a bold
' header row, number columns as numbers, text as shared strings (UTF-8). widths$
' gives the column widths in characters ("12, 30"); "" fits them to the text.
' formats$ says how columns look, "price:money, share:percent, day:date": int (1,234),
' money (1,234.50), percent (12.5%), date, datetime, or a format code of Excel between
' backticks, "rate:`0.000`". Texts such as 2024-12-31 in a column with a format become real
' dates of the sheet. view$ is "freeze" (the header stays on screen), "filter" (its cells
' get filter buttons) or "freeze, filter".
SUB DF_AddSheet (df AS LONG, sheetName AS STRING, OPTIONAL widths AS STRING = "", OPTIONAL formats AS STRING = "", OPTIONAL view AS STRING = "")
    DFx_AddSheet df, sheetName, widths, formats, view, 1
END SUB

' DF_AddSheet for a workbook that begins with the waiting sheet number first.
SUB DFx_AddSheet (df AS LONG, sheetName AS STRING, widths AS STRING, formats AS STRING, view AS STRING, first AS LONG)
    DIM nm AS STRING, i AS LONG, n AS LONG, freeze AS LONG, filter AS LONG
    REDIM fmt(0 TO 0) AS LONG
    nm = sheetName
    IF nm = "" THEN nm = "Sheet" + DFx_I$(DFx_BookCount - first + 2)
    IF Utf8_Len&(nm) > 31 THEN DFx_Fail "a sheet name has at most 31 characters: " + nm: EXIT SUB
    FOR i = 1 TO LEN(nm)
        IF INSTR("[]:*?/\", MID$(nm, i, 1)) THEN DFx_Fail "a sheet name cannot have [ ] : * ? / \ in it: " + nm: EXIT SUB
    NEXT
    FOR i = first TO DFx_BookCount
        IF LCASE$(DFx_BookName(i)) = LCASE$(nm) THEN DFx_Fail "two sheets are named " + nm: EXIT SUB
    NEXT
    ' (the look is read here for its mistakes, and once more when the sheet is written)
    IF DFx_Ok&(df) THEN DFx_SheetLook df, formats, view, fmt(), freeze, filter
    IF DFx_Msg = "" THEN
        n = DFx_BookCount + 1
        REDIM _PRESERVE DFx_BookFrame(1 TO n) AS LONG
        REDIM _PRESERVE DFx_BookName(1 TO n) AS STRING
        REDIM _PRESERVE DFx_BookWidths(1 TO n) AS STRING
        REDIM _PRESERVE DFx_BookLook(1 TO n) AS STRING
        REDIM _PRESERVE DFx_BookView(1 TO n) AS STRING
        ' (a clone shares the columns; DF_Set on the frame takes a copy of its own)
        DFx_BookFrame(n) = DFx_Clone&(df)
        DFx_BookName(n) = nm
        DFx_BookWidths(n) = widths
        DFx_BookLook(n) = formats
        DFx_BookView(n) = view
        DFx_BookCount = n
    END IF
    DFx_Sync
END SUB

' The place of a text (its number in DFx_S) among those of the workbook, from 0.
FUNCTION DFx_SharedText& (id AS LONG)
    IF DFx_BookPlace(id) = 0 THEN
        IF DFx_BookTexts > UBOUND(DFx_BookText) THEN
            REDIM _PRESERVE DFx_BookText(0 TO DFx_BookTexts * 2) AS LONG
            REDIM _PRESERVE DFx_BookLen(0 TO DFx_BookTexts * 2) AS LONG
        END IF
        DFx_BookText(DFx_BookTexts) = id
        DFx_BookLen(DFx_BookTexts) = Utf8_Len&(DFx_S(id))
        DFx_BookTexts = DFx_BookTexts + 1
        DFx_BookPlace(id) = DFx_BookTexts
    END IF
    DFx_BookRefs = DFx_BookRefs + 1
    DFx_SharedText& = DFx_BookPlace(id) - 1
END FUNCTION

' The XML of the waiting sheet number k.
FUNCTION DFx_SheetXml$ (k AS LONG)
    DIM f AS LONG, rows AS LONG, cols AS LONG, r AS LONG, j AS LONG, i AS LONG, n AS LONG, id AS LONG, v AS DOUBLE
    DIM t AS STRING, x AS STRING, rest AS STRING, w AS DOUBLE, day AS LONG, sec AS DOUBLE, freeze AS LONG, filter AS LONG
    DIM q AS STRING, room AS LONG, ends AS LONG, look AS STRING
    REDIM fmt(0 TO 0) AS LONG
    q = CHR$(34)
    f = DFx_BookFrame(k)
    rows = DFx_FRows(f)
    cols = DFx_FCols(f)
    DFx_SheetLook f, DFx_BookLook(k), DFx_BookView(k), fmt(), freeze, filter
    DIM c(0 TO cols) AS LONG, wid(0 TO cols) AS DOUBLE, part(0 TO cols * 3 + 3) AS STRING
    ' the header, and what goes before a cell, before a number and before a text
    DFx_PutText "<sheetData><row r=" + q + "1" + q + ">"
    FOR j = 0 TO cols - 1
        c(j) = DFx_Col&(f, j)
        id = DFx_Item&(DFx_FNames(f), j)
        t = "<c r=" + q + DFx_ColName$(j + 1)
        DFx_PutText t + "1" + q + " s=" + q + "1" + q + " t=" + q + "s" + q + "><v>" + DFx_I$(DFx_SharedText&(id)) + "</v></c>"
        wid(j) = Utf8_Len&(DFx_S(id)) + 2
        look = ""
        IF fmt(j) THEN look = " s=" + q + DFx_I$(fmt(j) + 1) + q
        part(j * 3) = t
        part(j * 3 + 1) = q + look + "><v>"
        part(j * 3 + 2) = q + look + " t=" + q + "s" + q + "><v>"
    NEXT
    DFx_PutText "</row>"
    ends = cols * 3
    part(ends) = "</v></c>"
    part(ends + 1) = "<row r=" + q
    part(ends + 2) = q + ">"
    part(ends + 3) = "</row>"
    DFx_Pieces part(), ends + 3
    ' widths given
    rest = DFx_BookWidths(k)
    j = 0
    DO WHILE LTRIM$(rest) <> "" AND j < cols
        i = INSTR(rest, ",")
        IF i = 0 THEN i = LEN(rest) + 1
        w = VAL(LEFT$(rest, i - 1))
        IF w > 0 THEN wid(j) = -w
        rest = MID$(rest, i + 1)
        j = j + 1
    LOOP
    room = 400
    FOR r = 0 TO rows - 1
        IF r = 1000 THEN DFx_RoomFor r, rows
        IF DFx_BN + room > DFx_BCap THEN DFx_Room room
        DFx_PutPiece ends + 1
        i = DFx_PutNumber&(r + 2, -1)
        DFx_PutPiece ends + 2
        FOR j = 0 TO cols - 1
            IF DFx_BN + room > DFx_BCap THEN DFx_Room room
            id = 0
            sec = 0
            IF DFx_CKind(c(j)) = 1 THEN
                v = DFx_NumAt#(c(j), r)
            ELSE
                v = 0
                id = DFx_IdAt&(c(j), r)
                IF id <> 0 AND fmt(j) <> 0 THEN
                    IF DFx_IsoDate&(DFx_S(id), day, sec) THEN
                        ' (the sheet counts the days from 1900; it has none before)
                        IF day >= -25508 THEN
                            sec = day + 25569 + sec / 86400
                        ELSEIF day >= -25567 THEN
                            sec = day + 25568 + sec / 86400
                        ELSE
                            sec = 0
                        END IF
                    ELSE
                        sec = 0
                    END IF
                    v = sec
                END IF
            END IF
            n = 0
            IF id <> 0 AND sec = 0 THEN
                DFx_PutPiece j * 3
                i = DFx_PutNumber&(r + 2, -1)
                DFx_PutPiece j * 3 + 2
                i = DFx_SharedText&(id)
                n = DFx_BookLen(i) + 2
                i = DFx_PutNumber&(i, -1)
                DFx_PutPiece ends
            ELSEIF v = v AND (id <> 0 OR DFx_CKind(c(j)) = 1) THEN
                IF ABS(v) <= 1.7976931348623157D+308 THEN
                    DFx_PutPiece j * 3
                    i = DFx_PutNumber&(r + 2, -1)
                    DFx_PutPiece j * 3 + 1
                    n = DFx_BN
                    IF DFx_PutNumber&(v, -1) = 0 THEN DFx_PutText DFx_Csv$(v)
                    n = DFx_BN - n
                    DFx_PutPiece ends
                ELSE
                    n = LEN(DFx_Csv$(v))
                END IF
                IF id THEN
                    n = LEN(DFx_S(id)) + 2
                ELSEIF fmt(j) THEN
                    ' room for commas and decimals
                    n = n + n \ 3 + 5
                ELSE
                    n = n + 2
                END IF
            END IF
            IF wid(j) > 0 AND n > wid(j) THEN wid(j) = n
        NEXT
        DFx_PutPiece ends + 3
    NEXT
    x = "</sheetData>"
    IF filter <> 0 AND cols > 0 THEN x = x + "<autoFilter ref=" + q + "A1:" + DFx_ColName$(cols) + DFx_I$(rows + 1) + q + "/>"
    DFx_PutText x + "</worksheet>"
    t = "<?xml version=" + q + "1.0" + q + " encoding=" + q + "UTF-8" + q + " standalone=" + q + "yes" + q + "?>" + CHR$(10)
    t = t + "<worksheet xmlns=" + q + "http://schemas.openxmlformats.org/spreadsheetml/2006/main" + q + ">"
    IF cols > 0 THEN
        t = t + "<dimension ref=" + q + "A1:" + DFx_ColName$(cols) + DFx_I$(rows + 1) + q + "/>"
        IF freeze THEN
            DFx_BookFrozen = -1
            t = t + "<sheetViews><sheetView workbookViewId=" + q + "0" + q + "><pane ySplit=" + q + "1" + q + " topLeftCell=" + q + "A2" + q + " activePane=" + q + "bottomLeft" + q + " state=" + q + "frozen" + q + "/>"
            t = t + "<selection pane=" + q + "bottomLeft" + q + "/></sheetView></sheetViews>"
        END IF
        t = t + "<cols>"
        FOR j = 0 TO cols - 1
            w = ABS(wid(j))
            IF wid(j) > 0 THEN
                IF w < 8 THEN w = 8
                IF w > 60 THEN w = 60
            END IF
            t = t + "<col min=" + q + DFx_I$(j + 1) + q + " max=" + q + DFx_I$(j + 1) + q + " width=" + q + LTRIM$(STR$(w)) + q + " customWidth=" + q + "1" + q + "/>"
        NEXT
        t = t + "</cols>"
    END IF
    DFx_SheetXml$ = t + DFx_Taken$
END FUNCTION

' Reads the formats and the view of a sheet: fmt(j) is the number of the format of column j
' in DFx_BookFormat() (0: none).
SUB DFx_SheetLook (df AS LONG, formats AS STRING, view AS STRING, fmt() AS LONG, freeze AS LONG, filter AS LONG)
    DIM i AS LONG, j AS LONG, k AS LONG, n AS LONG, t AS STRING
    REDIM item(0 TO 0) AS STRING
    REDIM fmt(0 TO DFx_FCols(df)) AS LONG
    DFx_Split DFx_Clean$(view), item(), n
    FOR i = 0 TO n - 1
        SELECT CASE LCASE$(item(i))
            CASE "freeze": freeze = -1
            CASE "filter": filter = -1
            CASE ELSE: DFx_Say "unknown view '" + item(i) + "' (freeze, filter)"
        END SELECT
    NEXT
    DFx_Split DFx_Clean$(formats), item(), n
    FOR i = 0 TO n - 1
        ' (a colon can also be a part of the name)
        k = INSTR(item(i), ":")
        j = -1
        DO WHILE k > 0 AND j < 0
            j = DFx_Look&(df, DFx_Trim$(LEFT$(item(i), k - 1)))
            IF j < 0 THEN k = INSTR(k + 1, item(i), ":")
        LOOP
        IF j < 0 THEN
            k = INSTR(item(i), ":")
            IF k = 0 THEN DFx_Say "format '" + item(i) + "' should look like column:format (for example price:money)": EXIT SUB
            j = DFx_Find&(df, DFx_Trim$(LEFT$(item(i), k - 1)))
            EXIT SUB
        END IF
        t = DFx_Trim$(MID$(item(i), k + 1))
        SELECT CASE LCASE$(t)
            CASE "int": t = "#,##0"
            CASE "money": t = "#,##0.00"
            CASE "percent": t = "0.0%"
            CASE "date": t = "yyyy-mm-dd"
            CASE "datetime": t = "yyyy-mm-dd hh:mm:ss"
            CASE ELSE
                ' a code has one of these; a word is a mistake
                k = 0
                IF INSTR(t, "0") OR INSTR(t, "#") OR INSTR(t, "@") THEN k = -1
                IF INSTR(LCASE$(t), "yy") OR INSTR(LCASE$(t), "mm") OR INSTR(LCASE$(t), "d/") OR INSTR(LCASE$(t), "hh") THEN k = -1
                IF k = 0 OR LEN(t) > 255 THEN DFx_Say "unknown format '" + t + "' (int, money, percent, date, datetime or a code such as `0.00`)": EXIT SUB
        END SELECT
        FOR k = 1 TO DFx_BookFormats
            IF DFx_BookFormat(k) = t THEN EXIT FOR
        NEXT
        IF k > DFx_BookFormats THEN
            DFx_BookFormats = k
            REDIM _PRESERVE DFx_BookFormat(1 TO k) AS STRING
            DFx_BookFormat(k) = t
        END IF
        fmt(j) = k
    NEXT
END SUB

' Writes the sheets added with DF_AddSheet as one .xlsx file, in the order they
' were added, and starts a new workbook (also when the file cannot be written).
SUB DF_SaveSheets (fileName AS STRING)
    IF DFx_BookCount = 0 THEN DFx_Fail "no sheet to save (DF_AddSheet adds one)" ELSE DFx_WriteBook fileName, 1
END SUB

' Writes the waiting sheets from number first on as one file; they wait no longer.
SUB DFx_WriteBook (fileName AS STRING, first AS LONG)
    DIM z AS LONG, i AS LONG, n AS LONG, q AS STRING, head AS STRING, s AS STRING, k AS STRING
    DIM ns AS STRING, rel AS STRING, tmp AS STRING
    q = CHR$(34)
    head = "<?xml version=" + q + "1.0" + q + " encoding=" + q + "UTF-8" + q + " standalone=" + q + "yes" + q + "?>" + CHR$(10)
    ns = "http://schemas.openxmlformats.org/"
    rel = ns + "officeDocument/2006/relationships"
    tmp = DFx_TempName$(fileName)
    z = Zip_Create&(tmp)
    IF z = 0 THEN
        k = LastError
        DFx_DropSheets first
        DFx_Fail fileName + ": " + k
        EXIT SUB
    END IF
    ' the sheets first: they say which formats and texts there are
    n = DFx_BookCount - first + 1
    DIM xml(1 TO n) AS STRING
    DFx_BookFormats = 0
    DFx_BookFrozen = 0
    DFx_BookTexts = 0
    DFx_BookRefs = 0
    REDIM DFx_BookText(0 TO 1023) AS LONG
    REDIM DFx_BookLen(0 TO 1023) AS LONG
    REDIM DFx_BookPlace(0 TO DFx_STop) AS LONG
    FOR i = 1 TO n: xml(i) = DFx_SheetXml$(first + i - 1): NEXT
    ' [Content_Types].xml
    s = head + "<Types xmlns=" + q + ns + "package/2006/content-types" + q + ">"
    s = s + "<Default Extension=" + q + "rels" + q + " ContentType=" + q + "application/vnd.openxmlformats-package.relationships+xml" + q + "/>"
    s = s + "<Default Extension=" + q + "xml" + q + " ContentType=" + q + "application/xml" + q + "/>"
    s = s + "<Override PartName=" + q + "/xl/workbook.xml" + q + " ContentType=" + q + "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml" + q + "/>"
    FOR i = 1 TO n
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
    s = head + "<workbook xmlns=" + q + ns + "spreadsheetml/2006/main" + q + " xmlns:r=" + q + rel + q + ">"
    IF DFx_BookFrozen THEN s = s + "<bookViews><workbookView/></bookViews>"
    s = s + "<sheets>"
    FOR i = 1 TO n
        s = s + "<sheet name=" + q + DFx_Xml$(DFx_BookName(first + i - 1)) + q + " sheetId=" + q + DFx_I$(i) + q + " r:id=" + q + "rId" + DFx_I$(i) + q + "/>"
    NEXT
    s = s + "</sheets></workbook>"
    Zip_Write z, "xl/workbook.xml", s
    ' xl/_rels/workbook.xml.rels
    s = head + "<Relationships xmlns=" + q + ns + "package/2006/relationships" + q + ">"
    FOR i = 1 TO n
        s = s + "<Relationship Id=" + q + "rId" + DFx_I$(i) + q + " Type=" + q + rel + "/worksheet" + q + " Target=" + q + "worksheets/sheet" + DFx_I$(i) + ".xml" + q + "/>"
    NEXT
    s = s + "<Relationship Id=" + q + "rId" + DFx_I$(n + 1) + q + " Type=" + q + rel + "/styles" + q + " Target=" + q + "styles.xml" + q + "/>"
    s = s + "<Relationship Id=" + q + "rId" + DFx_I$(n + 2) + q + " Type=" + q + rel + "/sharedStrings" + q + " Target=" + q + "sharedStrings.xml" + q + "/>"
    s = s + "</Relationships>"
    Zip_Write z, "xl/_rels/workbook.xml.rels", s
    ' xl/styles.xml: style 1 is the bold header, then one for each format (their numbers
    ' begin at 164; those below belong to Excel)
    s = head + "<styleSheet xmlns=" + q + ns + "spreadsheetml/2006/main" + q + ">"
    IF DFx_BookFormats THEN
        s = s + "<numFmts count=" + q + DFx_I$(DFx_BookFormats) + q + ">"
        FOR i = 1 TO DFx_BookFormats
            s = s + "<numFmt numFmtId=" + q + DFx_I$(163 + i) + q + " formatCode=" + q + DFx_Xml$(DFx_BookFormat(i)) + q + "/>"
        NEXT
        s = s + "</numFmts>"
    END IF
    s = s + "<fonts count=" + q + "2" + q + "><font><sz val=" + q + "11" + q + "/><name val=" + q + "Calibri" + q + "/></font>"
    s = s + "<font><b/><sz val=" + q + "11" + q + "/><name val=" + q + "Calibri" + q + "/></font></fonts>"
    s = s + "<fills count=" + q + "2" + q + "><fill><patternFill patternType=" + q + "none" + q + "/></fill><fill><patternFill patternType=" + q + "gray125" + q + "/></fill></fills>"
    s = s + "<borders count=" + q + "1" + q + "><border><left/><right/><top/><bottom/><diagonal/></border></borders>"
    s = s + "<cellStyleXfs count=" + q + "1" + q + "><xf numFmtId=" + q + "0" + q + " fontId=" + q + "0" + q + " fillId=" + q + "0" + q + " borderId=" + q + "0" + q + "/></cellStyleXfs>"
    s = s + "<cellXfs count=" + q + DFx_I$(2 + DFx_BookFormats) + q + "><xf numFmtId=" + q + "0" + q + " fontId=" + q + "0" + q + " fillId=" + q + "0" + q + " borderId=" + q + "0" + q + " xfId=" + q + "0" + q + "/>"
    s = s + "<xf numFmtId=" + q + "0" + q + " fontId=" + q + "1" + q + " fillId=" + q + "0" + q + " borderId=" + q + "0" + q + " xfId=" + q + "0" + q + " applyFont=" + q + "1" + q + "/>"
    FOR i = 1 TO DFx_BookFormats
        s = s + "<xf numFmtId=" + q + DFx_I$(163 + i) + q + " fontId=" + q + "0" + q + " fillId=" + q + "0" + q + " borderId=" + q + "0" + q + " xfId=" + q + "0" + q + " applyNumberFormat=" + q + "1" + q + "/>"
    NEXT
    s = s + "</cellXfs>"
    s = s + "<cellStyles count=" + q + "1" + q + "><cellStyle name=" + q + "Normal" + q + " xfId=" + q + "0" + q + " builtinId=" + q + "0" + q + "/></cellStyles></styleSheet>"
    Zip_Write z, "xl/styles.xml", s
    ' xl/sharedStrings.xml
    DFx_PutText head + "<sst xmlns=" + q + ns + "spreadsheetml/2006/main" + q + " count=" + q + DFx_I$(DFx_BookRefs) + q + " uniqueCount=" + q + DFx_I$(DFx_BookTexts) + q + ">"
    FOR i = 0 TO DFx_BookTexts - 1
        k = DFx_S(DFx_BookText(i))
        s = "<si><t>"
        IF LEFT$(k, 1) = " " OR RIGHT$(k, 1) = " " OR INSTR(k, CHR$(10)) OR INSTR(k, CHR$(9)) THEN s = "<si><t xml:space=" + q + "preserve" + q + ">"
        DFx_PutText s + DFx_Xml$(k) + "</t></si>"
    NEXT
    DFx_PutText "</sst>"
    Zip_Write z, "xl/sharedStrings.xml", DFx_Taken$
    FOR i = 1 TO n
        Zip_Write z, "xl/worksheets/sheet" + DFx_I$(i) + ".xml", xml(i)
    NEXT
    Zip_Close z
    k = LastError
    DFx_DropSheets first
    IF k <> "" THEN
        DFx_Remove tmp
        DFx_Fail fileName + ": " + k
    ELSE
        DFx_Replace tmp, fileName
    END IF
END SUB

' Takes the waiting sheets from number first on away.
SUB DFx_DropSheets (first AS LONG)
    DO WHILE DFx_BookCount >= first
        DFx_DropFrame DFx_BookFrame(DFx_BookCount)
        DFx_BookCount = DFx_BookCount - 1
    LOOP
    REDIM DFx_BookText(0 TO 0) AS LONG
    REDIM DFx_BookLen(0 TO 0) AS LONG
    REDIM DFx_BookPlace(0 TO 0) AS LONG
END SUB

' Writes the frame as an .xlsx file with one sheet (see DF_AddSheet). Sheets
' waiting for DF_SaveSheets keep waiting.
SUB DF_SaveXLSX (df AS LONG, fileName AS STRING, OPTIONAL sheetName AS STRING = "Sheet1", OPTIONAL widths AS STRING = "", OPTIONAL formats AS STRING = "", OPTIONAL view AS STRING = "")
    DIM n AS LONG
    n = DFx_BookCount + 1
    DFx_AddSheet df, sheetName, widths, formats, view, n
    IF DFx_BookCount = n THEN DFx_WriteBook fileName, n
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
    DIM p AS LONG, q AS LONG, gt AS LONG, inner AS STRING, ch AS STRING, texts AS LONG
    DIM curRow AS LONG, curCol AS LONG, v AS STRING, kind AS LONG, a AS LONG, b AS LONG
    DIM cells AS LONG, cap AS LONG, minR AS LONG, maxR AS LONG, minC AS LONG, maxC AS LONG
    DIM nr AS LONG, nc AS LONG, j AS LONG, k AS LONG, stopAt AS LONG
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
    REDIM DFx_Qx(0 TO 15) AS STRING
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
                IF ns + 1 >= UBOUND(DFx_Qx) THEN REDIM _PRESERVE DFx_Qx(0 TO ns * 2) AS STRING
                DFx_Qx(ns) = DFx_Clean$(DFx_TText$(inner))
                ns = ns + 1
                p = q
            ELSE
                p = p + 3
            END IF
        LOOP
    END IF
    DFx_Qx(ns) = "TRUE"
    DFx_Qx(ns + 1) = "FALSE"
    texts = ns + 2
    ' cells: where they are, and 0 a number, its bytes in xml, or 2 a text and its number in
    ' DFx_Qx, as DFx_Fields& has it
    cap = 1024
    DIM cellR(0 TO cap) AS LONG, cellC(0 TO cap) AS LONG, cellK(0 TO cap) AS LONG
    DIM cellA(0 TO cap) AS LONG, cellB(0 TO cap) AS LONG
    minR = 2147483647: minC = 2147483647
    DFx_Bytes xml
    p = INSTR(xml, "<sheetData")
    stopAt = INSTR(xml, "</sheetData>")
    IF stopAt = 0 THEN stopAt = LEN(xml)
    IF p = 0 THEN p = stopAt
    p = p + 1
    DO
        DO WHILE p < stopAt
            IF DFx_B(p) = 60 THEN EXIT DO
            p = p + 1
        LOOP
        IF p >= stopAt THEN EXIT DO
        ' the name of the tag, behind its prefix, is from q to k - 1
        q = p + 1
        k = q
        DO
            SELECT CASE DFx_B(k)
                CASE 58: q = k + 1
                CASE 0, 32, 62, 47, 9, 10, 13: IF k > p + 1 OR DFx_B(k) <> 47 THEN EXIT DO
            END SELECT
            k = k + 1
        LOOP
        gt = k
        DO WHILE gt < stopAt AND DFx_B(gt) <> 62: gt = gt + 1: LOOP
        IF gt >= stopAt THEN EXIT DO
        IF k - q = 3 AND DFx_B(q) = 114 AND DFx_B(q + 1) = 111 AND DFx_B(q + 2) = 119 THEN
            ' <row r="12">
            IF DFx_CellAttr&(k, gt, 114) THEN curRow = DFx_CellNumber&(DFx_AttrA, DFx_AttrZ) ELSE curRow = curRow + 1
            curCol = 0
        ELSEIF k - q = 1 AND DFx_B(q) = 99 THEN
            ' <c r="B12" t="s"><v>0</v></c>
            IF DFx_CellAttr&(k, gt, 114) THEN
                curCol = 0
                FOR i = DFx_AttrA TO DFx_AttrZ
                    j = DFx_B(i)
                    IF j > 96 THEN j = j - 32
                    IF j < 65 OR j > 90 THEN EXIT FOR
                    IF curCol < 1000000 THEN curCol = curCol * 26 + j - 64
                NEXT
                IF i <= DFx_AttrZ THEN curRow = DFx_CellNumber&(i, DFx_AttrZ)
            ELSE
                curCol = curCol + 1
            END IF
            IF curRow < 1 THEN curRow = 1
            ' the type by its first letter, and "str" for that of a formula
            j = 0
            IF DFx_CellAttr&(k, gt, 116) THEN
                IF DFx_AttrZ >= DFx_AttrA THEN j = DFx_B(DFx_AttrA)
                IF j = 115 AND DFx_AttrZ > DFx_AttrA THEN j = 100
            END IF
            ' what is between <v> and </v> is from a to b
            a = 0
            b = -1
            k = gt
            IF DFx_B(gt - 1) <> 47 THEN
                DO
                    k = k + 1
                    IF k + 3 > LEN(xml) THEN EXIT DO
                    IF DFx_B(k) = 60 THEN
                        IF DFx_B(k + 1) = 118 AND a = 0 THEN
                            DO WHILE k < LEN(xml) AND DFx_B(k) <> 62: k = k + 1: LOOP
                            a = k + 1
                            IF DFx_B(k - 1) = 47 THEN b = k
                        ELSEIF DFx_B(k + 1) = 47 THEN
                            IF DFx_B(k + 2) = 118 AND DFx_B(k + 3) = 62 AND a > 0 AND b < 0 THEN b = k - 1
                            IF DFx_B(k + 2) = 99 AND DFx_B(k + 3) = 62 THEN EXIT DO
                        END IF
                    END IF
                LOOP
                IF k + 3 > LEN(xml) THEN EXIT DO
                IF b < 0 THEN a = 0
            END IF
            IF j <> 100 AND j <> 105 THEN
                ' (white space around a number)
                DO WHILE b >= a
                    IF DFx_B(a) > 32 THEN EXIT DO
                    a = a + 1
                LOOP
                DO WHILE b >= a
                    IF DFx_B(b) > 32 THEN EXIT DO
                    b = b - 1
                LOOP
            END IF
            kind = 0
            SELECT CASE j
                CASE 115
                    i = -1
                    IF b >= a THEN i = DFx_CellNumber&(a, b)
                    IF i >= 0 AND i < ns THEN IF LEN(DFx_Qx(i)) THEN kind = 2: a = i
                CASE 98
                    ' (the texts TRUE and FALSE are behind the shared ones)
                    IF b >= a THEN
                        kind = 2
                        IF DFx_CellNumber&(a, b) > 0 THEN a = ns ELSE a = ns + 1
                    END IF
                CASE 105, 100
                    v = ""
                    IF j = 105 AND k > gt THEN v = DFx_TText$(MID$(xml, gt + 1, k - gt - 1))
                    IF j = 100 AND b >= a THEN v = DFx_Unxml$(MID$(xml, a, b - a + 1))
                    IF v <> "" THEN
                        IF texts > UBOUND(DFx_Qx) THEN REDIM _PRESERVE DFx_Qx(0 TO texts * 2) AS STRING
                        DFx_Qx(texts) = DFx_Clean$(v)
                        kind = 2
                        a = texts
                        texts = texts + 1
                    END IF
                CASE 101
                CASE ELSE
                    IF b >= a THEN kind = 1
            END SELECT
            gt = k
            IF kind THEN
                IF cells > cap THEN
                    cap = cap * 2
                    REDIM _PRESERVE cellR(0 TO cap) AS LONG, cellC(0 TO cap) AS LONG, cellK(0 TO cap) AS LONG
                    REDIM _PRESERVE cellA(0 TO cap) AS LONG, cellB(0 TO cap) AS LONG
                END IF
                cellR(cells) = curRow: cellC(cells) = curCol
                cellK(cells) = kind: cellA(cells) = a: cellB(cells) = b
                cells = cells + 1
                IF curRow < minR THEN minR = curRow
                IF curRow > maxR THEN maxR = curRow
                IF curCol < minC THEN minC = curCol
                IF curCol > maxC THEN maxC = curCol
            END IF
        END IF
        p = gt + 1
    LOOP
    IF cells = 0 THEN DFx_Fail fileName + ": the sheet " + DFx_Sheet(pick) + " is empty": EXIT FUNCTION
    area = (CDBL(maxR) - minR + 1) * (CDBL(maxC) - minC + 1)
    IF area > 20000000 AND area > 10# * cells THEN
        DFx_Fail fileName + ": the cells of the sheet " + DFx_Sheet(pick) + " are too far apart (" + DFx_I$(CDBL(maxR) - minR + 1) + " rows, " + DFx_I$(maxC - minC + 1) + " columns)"
        EXIT FUNCTION
    END IF
    nr = maxR - minR + 1
    nc = maxC - minC + 1
    ' the cells in their places are the fields of a table; a place without one is empty
    REDIM DFx_Qa(0 TO nr * nc) AS LONG
    REDIM DFx_Qb(0 TO nr * nc) AS LONG
    REDIM DFx_Qk(0 TO nr * nc) AS _UNSIGNED _BYTE
    REDIM DFx_Qrow(0 TO nr) AS LONG
    FOR i = 0 TO nr * nc - 1: DFx_Qb(i) = -1: NEXT
    FOR i = 0 TO cells - 1
        j = (cellR(i) - minR) * nc + cellC(i) - minC
        DFx_Qa(j) = cellA(i)
        DFx_Qb(j) = cellB(i)
        DFx_Qk(j) = 0
        IF cellK(i) = 2 THEN DFx_Qk(j) = 2: DFx_Qb(j) = LEN(DFx_Qx(cellA(i)))
    NEXT
    IF nc = 1 THEN
        ' (in a table of one column an empty line is none)
        j = 0
        FOR i = 0 TO nr - 1
            IF DFx_Qb(i) >= 0 THEN DFx_Qa(j) = DFx_Qa(i): DFx_Qb(j) = DFx_Qb(i): DFx_Qk(j) = DFx_Qk(i): j = j + 1
        NEXT
        nr = j
    END IF
    FOR i = 0 TO nr: DFx_Qrow(i) = i * nc: NEXT
    REDIM cellR(0 TO 0) AS LONG, cellC(0 TO 0) AS LONG, cellK(0 TO 0) AS LONG, cellA(0 TO 0) AS LONG, cellB(0 TO 0) AS LONG
    DF_ReadXLSX& = DFx_H&(DFx_FieldFrame&(nr, header, -1))
    DFx_NoFields
END FUNCTION

' Finds the attribute with a name of one letter in the tag from byte p to z of DFx_B():
' DFx_AttrA to DFx_AttrZ is its value. 0 when it has none.
FUNCTION DFx_CellAttr& (p AS LONG, z AS LONG, letter AS LONG)
    DIM i AS LONG, quote AS LONG
    FOR i = p + 1 TO z - 2
        IF DFx_B(i) = letter THEN
            IF DFx_B(i + 1) = 61 THEN
                SELECT CASE DFx_B(i - 1)
                    CASE 32, 9, 10, 13, 58
                        quote = DFx_B(i + 2)
                        DFx_AttrA = i + 3
                        i = i + 3
                        DO WHILE i < z
                            IF DFx_B(i) = quote THEN EXIT DO
                            i = i + 1
                        LOOP
                        DFx_AttrZ = i - 1
                        DFx_CellAttr& = (i < z)
                        EXIT FUNCTION
                END SELECT
            END IF
        END IF
    NEXT
END FUNCTION

' The whole number that begins at byte a of DFx_B(), at most to byte z; -1 when there is none.
FUNCTION DFx_CellNumber& (a AS LONG, z AS LONG)
    DIM i AS LONG, v AS LONG, c AS LONG
    v = -1
    FOR i = a TO z
        c = DFx_B(i) - 48
        IF c < 0 OR c > 9 THEN EXIT FOR
        IF v < 0 THEN v = 0
        IF v < 100000000 THEN v = v * 10 + c
    NEXT
    DFx_CellNumber& = v
END FUNCTION

' ---------------------------------------------------------------- charts

' A new chart; returns its handle. kind$ is "line", "bar" (bars side by side),
' "stacked" (bars on top of each other), "scatter", "pie" or "hist" (a histogram
' of the values), "area" (a filled line), "hbar" (bars to the right, for long names), "box"
' (quartiles, whiskers up to 1.5 times the box, points beyond) or "heatmap" (a table of
' colors: a row for each category, a column for each series). Add the data with DF_ChartFrame, DF_ChartSeries or DF_ChartXY,
' then DF_ChartSave writes it as SVG or PNG.
FUNCTION DF_Chart& (kind AS STRING, OPTIONAL title AS STRING = "")
    DIM k AS STRING, c AS LONG, i AS LONG
    k = LCASE$(LTRIM$(RTRIM$(kind)))
    SELECT CASE k
        CASE "line", "bar", "stacked", "scatter", "pie", "hist", "area", "hbar", "box", "heatmap"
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
        REDIM _PRESERVE DFx_ChTrend(1 TO c) AS LONG
    END IF
    DFx_ChTrend(c) = 0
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

' Draws the straight line that fits each series of a scatter or line chart best (least
' squares), with its equation and R², the part of the variation it explains.
SUB DF_ChartTrend (c AS LONG, show AS LONG)
    IF DFx_ChOk&(c) = 0 THEN EXIT SUB
    IF DFx_ChKind(c) <> "scatter" AND DFx_ChKind(c) <> "line" THEN DFx_Fail "a trend line belongs to a scatter or line chart": EXIT SUB
    DFx_ChTrend(c) = (show <> 0)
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
    DIM m AS _MEM
    IF DFx_ChOk&(c) = 0 THEN EXIT SUB
    m = _MEM(values())
    DFx_AddSeries c, seriesName, "", DFx_Doubles$(m, UBOUND(values) - LBOUND(values) + 1)
END SUB

' The first n numbers of a block of memory as they are, eight bytes each.
FUNCTION DFx_Doubles$ (m AS _MEM, n AS LONG)
    DIM s AS STRING
    IF n > 0 THEN
        s = SPACE$(n * 8)
        _MEMGET m, m.OFFSET, s
    END IF
    DFx_Doubles$ = s
END FUNCTION

' Adds a series of points (x, y) from two arrays, for a line or scatter chart
' with numbers on the x axis.
SUB DF_ChartXY (c AS LONG, seriesName AS STRING, xs() AS DOUBLE, ys() AS DOUBLE)
    DIM n AS LONG, m AS _MEM, m2 AS _MEM
    IF DFx_ChOk&(c) = 0 THEN EXIT SUB
    n = UBOUND(xs) - LBOUND(xs) + 1
    IF UBOUND(ys) - LBOUND(ys) + 1 < n THEN n = UBOUND(ys) - LBOUND(ys) + 1
    m = _MEM(xs())
    m2 = _MEM(ys())
    DFx_AddSeries c, seriesName, DFx_Doubles$(m, n), DFx_Doubles$(m2, n)
END SUB

' Adds the columns yCols$ of a frame as series ("sales, cost"; one series per
' column, named after it). xCol$ gives the x axis: a text column names the
' categories (bar, line, pie), a number column places the points of a line or
' scatter chart; "" numbers the rows 0, 1, 2, ... A histogram needs no xCol$.
SUB DF_ChartFrame (c AS LONG, df AS LONG, xCol AS STRING, yCols AS STRING)
    DIM t AS LONG, j AS LONG, r AS LONG, xs AS STRING, cats AS STRING, numX AS LONG, k AS STRING, col AS LONG
    IF DFx_ChOk&(c) = 0 THEN EXIT SUB
    k = DFx_ChKind(c)
    IF xCol <> "" AND k <> "hist" THEN
        t = DF_Select&(df, xCol)
        IF t = 0 THEN EXIT SUB
        col = DFx_Col&(t, 0)
        numX = (DFx_CKind(col) = 1) AND (k = "line" OR k = "scatter" OR k = "area")
        IF numX THEN
            xs = DFx_Doubles$(DFx_CData(col), DFx_FRows(t))
        ELSEIF k <> "scatter" THEN
            FOR r = 0 TO DFx_FRows(t) - 1
                IF r THEN cats = cats + CHR$(10)
                cats = cats + DFx_CellText$(col, r)
            NEXT
            DFx_ChCats(c) = cats
        END IF
        DF_Free t
        IF k = "scatter" AND numX = 0 THEN DFx_Fail "a scatter chart needs a number column for x": EXIT SUB
    ELSEIF k = "scatter" THEN
        DFx_Fail "a scatter chart needs a number column for x"
        EXIT SUB
    END IF
    t = DF_Select&(df, yCols)
    IF t = 0 THEN EXIT SUB
    FOR j = 0 TO DFx_FCols(t) - 1
        IF DFx_CKind(DFx_Col&(t, j)) <> 1 THEN
            DFx_Fail "the column " + DFx_ColTitle$(t, j) + " holds text; a chart needs numbers"
            DF_Free t
            EXIT SUB
        END IF
    NEXT
    IF xCol = "" AND k <> "hist" AND k <> "scatter" AND k <> "box" AND DFx_ChCats(c) = "" THEN
        FOR r = 0 TO DFx_FRows(t) - 1
            IF r > 0 THEN cats = cats + CHR$(10)
            ' (a heat map of DF_Corr& has the names of its rows)
            IF k = "heatmap" OR k = "hbar" THEN cats = cats + DFx_LabelText$(df, r) ELSE cats = cats + DFx_I$(r)
        NEXT
        DFx_ChCats(c) = cats
    END IF
    FOR j = 0 TO DFx_FCols(t) - 1
        col = DFx_Col&(t, j)
        DFx_AddSeries c, DFx_ColTitle$(t, j), xs, DFx_Doubles$(DFx_CData(col), DFx_FRows(t))
    NEXT
    DF_Free t
END SUB

' Frees a chart and its data.
SUB DF_ChartFree (c AS LONG)
    DIM s AS LONG, n AS LONG
    IF c < 1 OR c > DFx_ChCount THEN EXIT SUB
    DFx_ChLive(c) = 0
    ' the series of the other charts move together
    FOR s = 1 TO DFx_SeCount
        IF DFx_SeChart(s) <> c THEN
            n = n + 1
            IF n < s THEN
                DFx_SeChart(n) = DFx_SeChart(s)
                DFx_SeName(n) = DFx_SeName(s)
                DFx_SeX(n) = DFx_SeX(s)
                DFx_SeY(n) = DFx_SeY(s)
            END IF
        END IF
    NEXT
    FOR s = n + 1 TO DFx_SeCount: DFx_SeX(s) = "": DFx_SeY(s) = "": NEXT
    DFx_SeCount = n
END SUB

' The chart as SVG text (UTF-8; texts are <text> elements, so any script shows).
FUNCTION DF_ChartSVG$ (c AS LONG)
    IF DFx_ChOk&(c) = 0 THEN EXIT FUNCTION
    DFx_Render c, 1
    DF_ChartSVG$ = LEFT$(DFx_Out, DFx_OutN)
    DFx_Out = ""
END FUNCTION

' The chart as the bytes of a PNG file, for a page, a PDF or a message (DF_ChartSave writes
' the same to a file).
FUNCTION DF_ChartPNG$ (c AS LONG)
    IF DFx_ChOk&(c) = 0 THEN EXIT FUNCTION
    DFx_Render c, 2
    DF_ChartPNG$ = DFx_Png$(DFx_Img)
    _FREEIMAGE DFx_Img
    DFx_Img = 0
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
    ELSEIF k = "hbar" THEN
        IF INSTR(yCols, ",") THEN DF_ChartLabels c, "", xCol ELSE DF_ChartLabels c, yCols, xCol
    ELSEIF k <> "pie" AND k <> "heatmap" THEN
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
    REDIM group(0 TO 0) AS LONG
    IF DFx_ChKind(c) = "hbar" OR DFx_ChKind(c) = "heatmap" THEN DFx_RenderRows c, mode: EXIT SUB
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
    IF k = "bar" OR k = "stacked" OR k = "pie" OR k = "box" THEN numX = 0
    REDIM catName(0 TO ncat) AS STRING
    DFx_CatNames cats, ncat, catName()
    IF k = "box" THEN DFx_BoxNames cats, se(), ns, catName(), ncat, group()

    DFx_Mode = mode
    DFx_Begin w, h

    ' the legend: series names, or the slices of a pie
    showLeg = DFx_ChLegend(c)
    IF k = "box" AND cats = "" AND showLeg = 1 THEN showLeg = 0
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

    IF title <> "" THEN DFx_Label w / 2, 28, title, 16, 1, "#222222", -1, 0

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
                        DFx_Label x, y + 4, DFx_Tick$(v / total * 100, 1) + "%", 11, 1, "#ffffff", -1, 0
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
            IF k = "bar" OR k = "area" THEN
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
            DFx_Label lft - 8, y + 4, DFx_Tick$(v, yd), 11, 2, "#555555", 0, 0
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
                    DFx_Label x, bottom + 18, DFx_Tick$(v, xd), 11, 1, "#555555", 0, 0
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
                DFx_Label x, bottom + 18, catName(i), 11, 1, "#555555", 0, 0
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
        ELSEIF k = "box" AND ncat > 0 THEN
            slot = (rgt - lft) / ncat
            IF cats = "" THEN bw = slot * 0.5 ELSE bw = slot * 0.7 / ns
            FOR s = 0 TO ns - 1
                FOR i = 0 TO ncat - 1
                    IF cats <> "" THEN
                        DFx_Box se(s), group(), i, lft + slot * (i + 0.15) + bw * s, bw, DFx_Color$(c, s), y0, y1, top, bottom
                    ELSEIF i = s THEN
                        DFx_Box se(s), group(), -1, lft + slot * (i + 0.25), bw, DFx_Color$(c, s), y0, y1, top, bottom
                    END IF
                NEXT
            NEXT
        ELSEIF k = "line" OR k = "scatter" OR k = "area" THEN
            FOR s = 0 TO ns - 1
                col = DFx_Color$(c, s)
                n = LEN(DFx_SeY(se(s))) \ 8
                IF k = "area" THEN
                    ' the ground first, one piece between two points at a time
                    x = DFx_NaN#
                    FOR i = 0 TO n - 1
                        ox = x: y = a0
                        v = DFx_At#(DFx_SeY(se(s)), i)
                        x = DFx_PX#(se(s), hasX(s), i, numX, x0, x1, lft, rgt, ncat)
                        a0 = DFx_Y#(v, y0, y1, top, bottom)
                        IF v <> v THEN x = v
                        IF ox = ox AND x = x THEN DFx_Under ox, y, x, a0, DFx_Y#(0, y0, y1, top, bottom), col
                    NEXT
                END IF
                IF k <> "scatter" THEN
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
                IF DFx_ChTrend(c) THEN DFx_Trend c, s, se(s), hasX(s), numX, x0, x1, y0, y1, lft, rgt, top, bottom, ncat
            NEXT
        END IF

        ' axes
        IF y0 < 0 AND y1 > 0 THEN
            y = DFx_Y#(0, y0, y1, top, bottom)
            DFx_Line lft, y, rgt, y, "#999999", 1
        END IF
        DFx_Line lft, top, lft, bottom, "#333333", 1
        DFx_Line lft, bottom, rgt, bottom, "#333333", 1
        IF xl <> "" THEN DFx_Label (lft + rgt) / 2, h - 14, xl, 12, 1, "#333333", 0, 0
        IF yl <> "" THEN DFx_Label 22, (top + bottom) / 2, yl, 12, 1, "#333333", 0, -1
    END IF

    ' the legend
    IF showLeg THEN
        ox = w - 8 - legW
        FOR i = 0 TO nLeg - 1
            IF k = "pie" THEN lab = catName(i) ELSE lab = DFx_SeName(se(i))
            y = top + i * 20
            DFx_Rect ox + 4, y + 1, 12, 12, DFx_Color$(c, i), 1
            DFx_Label ox + 22, y + 12, lab, 12, 0, "#333333", 0, 0
        NEXT
    END IF
    DFx_End
END SUB

' The slots of a box chart: the different names of the rows (group(i) is that of row i), or a
' slot for each series when the rows have no names.
SUB DFx_BoxNames (cats AS STRING, se() AS LONG, ns AS LONG, catName() AS STRING, ncat AS LONG, group() AS LONG)
    DIM i AS LONG, j AS LONG, n AS LONG
    IF cats = "" THEN
        ncat = ns
        REDIM catName(0 TO ns) AS STRING
        FOR i = 0 TO ns - 1: catName(i) = DFx_SeName(se(i)): NEXT
        EXIT SUB
    END IF
    REDIM group(0 TO ncat) AS LONG
    FOR i = 0 TO ncat - 1
        IF catName(i) = "" THEN
            group(i) = -1
        ELSE
            FOR j = 0 TO n - 1
                IF catName(j) = catName(i) THEN EXIT FOR
            NEXT
            ' (the names found so far move to the front)
            IF j = n THEN catName(n) = catName(i): n = n + 1
            group(i) = j
        END IF
    NEXT
    ncat = n
END SUB

' One box: the values of series s in a group (-1: all of them).
SUB DFx_Box (s AS LONG, group() AS LONG, which AS LONG, x AS DOUBLE, w AS DOUBLE, col AS STRING, y0 AS DOUBLE, y1 AS DOUBLE, top AS DOUBLE, bottom AS DOUBLE)
    DIM i AS LONG, n AS LONG, m AS LONG, v AS DOUBLE, a AS DOUBLE, b AS DOUBLE, mid AS DOUBLE, lo AS DOUBLE, hi AS DOUBLE, half AS DOUBLE
    m = LEN(DFx_SeY(s)) \ 8
    DIM t(0 TO m) AS DOUBLE
    FOR i = 0 TO m - 1
        v = DFx_At#(DFx_SeY(s), i)
        IF v = v THEN
            IF which < 0 THEN
                t(n) = v: n = n + 1
            ELSEIF i <= UBOUND(group) THEN
                IF group(i) = which THEN t(n) = v: n = n + 1
            END IF
        END IF
    NEXT
    IF n = 0 THEN EXIT SUB
    a = DFx_Percentile#(t(), 0, n, .25)
    mid = DFx_Percentile#(t(), 0, n, .5)
    b = DFx_Percentile#(t(), 0, n, .75)
    lo = a: hi = b
    FOR i = 0 TO n - 1
        IF t(i) < lo AND t(i) >= a - 1.5# * (b - a) THEN lo = t(i)
        IF t(i) > hi AND t(i) <= b + 1.5# * (b - a) THEN hi = t(i)
    NEXT
    half = x + w / 2
    DFx_Line half, DFx_Y#(hi, y0, y1, top, bottom), half, DFx_Y#(b, y0, y1, top, bottom), "#555555", 1
    DFx_Line half, DFx_Y#(a, y0, y1, top, bottom), half, DFx_Y#(lo, y0, y1, top, bottom), "#555555", 1
    DFx_Line half - w / 4, DFx_Y#(hi, y0, y1, top, bottom), half + w / 4, DFx_Y#(hi, y0, y1, top, bottom), "#555555", 1
    DFx_Line half - w / 4, DFx_Y#(lo, y0, y1, top, bottom), half + w / 4, DFx_Y#(lo, y0, y1, top, bottom), "#555555", 1
    DFx_Rect x, DFx_Y#(b, y0, y1, top, bottom), w, DFx_Y#(a, y0, y1, top, bottom) - DFx_Y#(b, y0, y1, top, bottom), col, 1
    DFx_Line x, DFx_Y#(mid, y0, y1, top, bottom), x + w, DFx_Y#(mid, y0, y1, top, bottom), "#222222", 2
    FOR i = 0 TO n - 1
        IF t(i) < lo OR t(i) > hi THEN DFx_Circle half, DFx_Y#(t(i), y0, y1, top, bottom), 3, col, 0.8
    NEXT
END SUB

' Fills the ground between a piece of a line and the zero line.
SUB DFx_Under (xa AS DOUBLE, ya AS DOUBLE, xb AS DOUBLE, yb AS DOUBLE, zero AS DOUBLE, col AS STRING)
    DIM q AS STRING, i AS LONG, y AS DOUBLE, k AS _UNSIGNED LONG
    q = CHR$(34)
    IF DFx_Mode = 1 THEN
        DFx_Put DFx_Out, DFx_OutN, "<path d=" + q + "M" + DFx_F$(xa) + "," + DFx_F$(zero) + " L" + DFx_F$(xa) + "," + DFx_F$(ya) + " L" + DFx_F$(xb) + "," + DFx_F$(yb) + " L" + DFx_F$(xb) + "," + DFx_F$(zero) + " Z" + q + " fill=" + q + col + q + DFx_Opac$(0.3) + "/>" + CHR$(10)
    ELSE
        k = DFx_Rgb~&(col, 0.3)
        FOR i = CLNG(xa) TO CLNG(xb) - 1
            y = ya
            IF xb > xa THEN y = ya + (yb - ya) * (i - xa) / (xb - xa)
            LINE (i, CLNG(y))-(i, CLNG(zero)), k
        NEXT
    END IF
END SUB

' The line of least squares through a series, and its equation at the top.
SUB DFx_Trend (c AS LONG, nth AS LONG, s AS LONG, hasX AS LONG, numX AS LONG, x0 AS DOUBLE, x1 AS DOUBLE, y0 AS DOUBLE, y1 AS DOUBLE, lft AS DOUBLE, rgt AS DOUBLE, top AS DOUBLE, bottom AS DOUBLE, ncat AS LONG)
    DIM i AS LONG, n AS LONG, x AS DOUBLE, y AS DOUBLE, mx AS DOUBLE, my AS DOUBLE, sxx AS DOUBLE, sxy AS DOUBLE, syy AS DOUBLE
    DIM slope AS DOUBLE, at AS DOUBLE, lo AS DOUBLE, hi AS DOUBLE, turn AS LONG, t AS STRING, ya AS DOUBLE, yb AS DOUBLE, k AS LONG
    FOR turn = 1 TO 2
        FOR i = 0 TO LEN(DFx_SeY(s)) \ 8 - 1
            y = DFx_At#(DFx_SeY(s), i)
            IF hasX THEN x = DFx_At#(DFx_SeX(s), i) ELSE x = i
            IF x = x AND y = y THEN
                IF turn = 1 THEN
                    mx = mx + x: my = my + y
                    IF n = 0 OR x < lo THEN lo = x
                    IF n = 0 OR x > hi THEN hi = x
                    n = n + 1
                ELSE
                    sxx = sxx + (x - mx) * (x - mx)
                    sxy = sxy + (x - mx) * (y - my)
                    syy = syy + (y - my) * (y - my)
                END IF
            END IF
        NEXT
        IF n < 2 THEN EXIT SUB
        IF turn = 1 THEN mx = mx / n: my = my / n
    NEXT
    IF sxx = 0 THEN EXIT SUB
    slope = sxy / sxx
    at = my - slope * mx
    ' only the piece inside the picture
    FOR i = 0 TO 100
        x = lo + (hi - lo) * i / 100
        y = at + slope * x
        IF y >= y0 AND y <= y1 THEN
            IF numX THEN x = lft + (x - x0) / (x1 - x0) * (rgt - lft) ELSE x = lft + (rgt - lft) / ncat * (x + 0.5)
            IF k = 0 THEN mx = x: ya = y
            my = x: yb = y
            k = k + 1
        END IF
    NEXT
    IF k > 1 THEN DFx_Line mx, DFx_Y#(ya, y0, y1, top, bottom), my, DFx_Y#(yb, y0, y1, top, bottom), DFx_Color$(c, nth), 2
    t = "y = " + DFx_Short$(slope) + "x"
    IF at < 0 THEN t = t + " - " + DFx_Short$(-at) ELSE t = t + " + " + DFx_Short$(at)
    IF syy > 0 THEN t = t + ", R" + CHR$(194) + CHR$(178) + " = " + DFx_Fixed$(sxy * sxy / (sxx * syy), 3)
    DFx_Label lft + 8, top + 12 + nth * 16, t, 11, 0, DFx_Color$(c, nth), 0, 0
END SUB

' A number with about four digits, for a label.
FUNCTION DFx_Short$ (v AS DOUBLE)
    DIM d AS LONG, a AS DOUBLE
    a = ABS(v)
    IF a = 0 OR a >= 1000 THEN
        IF a < 1D15 THEN DFx_Short$ = DFx_Tick$(v, 0) ELSE DFx_Short$ = DFx_Sci$(v)
        EXIT FUNCTION
    END IF
    d = 3 - INT(LOG(a) / LOG(10#) + 1D-9)
    IF d > 9 THEN DFx_Short$ = DFx_Sci$(v): EXIT FUNCTION
    DFx_Short$ = DFx_Value$(CDBL(VAL(DFx_Tick$(v, d))))
END FUNCTION

' The width of a label beside the rows. (DFx_TextW# gives the marks over and under Thai
' letters room too; here that would be a wide empty margin.)
FUNCTION DFx_RowW# (text AS STRING, size AS DOUBLE)
    IF DFx_Mode = 2 THEN DFx_RowW# = DFx_TextW#(text, size) ELSE DFx_RowW# = stWidth&(text) * size * 0.58
END FUNCTION

' The charts with a row for each category: "hbar" and "heatmap".
SUB DFx_RenderRows (c AS LONG, mode AS LONG)
    DIM k AS STRING, w AS LONG, h AS LONG, ns AS LONG, s AS LONG, i AS LONG, n AS LONG, ncat AS LONG, v AS DOUBLE
    DIM top AS DOUBLE, bottom AS DOUBLE, lft AS DOUBLE, rgt AS DOUBLE, legW AS DOUBLE, wide AS DOUBLE, showLeg AS LONG
    DIM lo AS DOUBLE, hi AS DOUBLE, any AS LONG, x0 AS DOUBLE, x1 AS DOUBLE, stp AS DOUBLE, d AS LONG, slot AS DOUBLE
    DIM bw AS DOUBLE, a AS DOUBLE, b AS DOUBLE, y AS DOUBLE, col AS STRING, t AS STRING, part AS DOUBLE, every AS LONG
    k = DFx_ChKind(c): w = DFx_ChW(c): h = DFx_ChH(c)
    FOR s = 1 TO DFx_SeCount
        IF DFx_SeChart(s) = c THEN ns = ns + 1
    NEXT
    DIM se(0 TO ns) AS LONG
    ncat = DFx_Lines&(DFx_ChCats(c))
    ns = 0
    FOR s = 1 TO DFx_SeCount
        IF DFx_SeChart(s) = c THEN
            se(ns) = s: ns = ns + 1
            n = LEN(DFx_SeY(s)) \ 8
            IF n > ncat THEN ncat = n
            FOR i = 0 TO n - 1
                v = DFx_At#(DFx_SeY(s), i)
                IF v = v THEN
                    IF any = 0 OR v < lo THEN lo = v
                    IF any = 0 OR v > hi THEN hi = v
                    any = -1
                END IF
            NEXT
        END IF
    NEXT
    DIM catName(0 TO ncat) AS STRING
    DFx_CatNames DFx_ChCats(c), ncat, catName()
    DFx_Mode = mode
    DFx_Begin w, h
    IF any = 0 THEN hi = 1
    showLeg = DFx_ChLegend(c)
    IF showLeg = 1 THEN showLeg = (ns > 1 OR k = "heatmap")
    IF ns = 0 THEN showLeg = 0
    IF showLeg THEN
        IF k = "heatmap" THEN
            legW = 24 + DFx_RowW#(DFx_Short$(lo), 11)
            IF 24 + DFx_RowW#(DFx_Short$(hi), 11) > legW THEN legW = 24 + DFx_RowW#(DFx_Short$(hi), 11)
            legW = legW + 12
        ELSE
            FOR s = 0 TO ns - 1
                IF DFx_RowW#(DFx_SeName(se(s)), 12) > legW THEN legW = DFx_RowW#(DFx_SeName(se(s)), 12)
            NEXT
            legW = legW + 36
        END IF
    END IF
    FOR i = 0 TO ncat - 1
        IF DFx_RowW#(catName(i), 11) > wide THEN wide = DFx_RowW#(catName(i), 11)
    NEXT
    top = 20
    IF DFx_ChTitle(c) <> "" THEN top = 44: DFx_Label w / 2, 28, DFx_ChTitle(c), 16, 1, "#222222", -1, 0
    lft = 24 + wide
    IF DFx_ChYLab(c) <> "" THEN lft = lft + 22
    rgt = w - 16 - legW
    bottom = h - 34
    IF DFx_ChXLab(c) <> "" THEN bottom = bottom - 22
    IF rgt - lft >= 20 AND bottom - top >= 20 AND ncat > 0 AND ns > 0 THEN
        slot = (bottom - top) / ncat
        every = -INT(-14 / slot)
        FOR i = 0 TO ncat - 1 STEP every
            DFx_Label lft - 8, top + slot * (i + 0.5) + 4, catName(i), 11, 2, "#555555", 0, 0
        NEXT
        IF k = "hbar" THEN
            IF lo > 0 THEN lo = 0
            IF hi < 0 THEN hi = 0
            DFx_Nice lo, hi, x0, x1, stp
            d = DFx_Decimals&(stp)
            n = CLNG((x1 - x0) / stp)
            ' room for the half of the last number that is beyond the axis
            a = w - 4 - legW - DFx_RowW#(DFx_Tick$(x1, d), 11) / 2
            IF rgt > a AND a > lft + 20 THEN rgt = a
            FOR i = 0 TO n
                a = lft + (rgt - lft) * i / n
                IF i > 0 THEN DFx_Line a, top, a, bottom, "#e6e6e6", 1
                DFx_Label a, bottom + 18, DFx_Tick$(x0 + i * stp, d), 11, 1, "#555555", 0, 0
            NEXT
            bw = slot * 0.8 / ns
            FOR s = 0 TO ns - 1
                FOR i = 0 TO ncat - 1
                    v = DFx_At#(DFx_SeY(se(s)), i)
                    IF v = v THEN
                        a = lft + (0 - x0) / (x1 - x0) * (rgt - lft)
                        b = lft + (v - x0) / (x1 - x0) * (rgt - lft)
                        IF a > b THEN SWAP a, b
                        DFx_Rect a, top + slot * (i + 0.1) + bw * s, b - a, bw, DFx_Color$(c, s), 1
                    END IF
                NEXT
            NEXT
            a = lft + (0 - x0) / (x1 - x0) * (rgt - lft)
            DFx_Line a, top, a, bottom, "#333333", 1
            DFx_Line lft, bottom, rgt, bottom, "#333333", 1
        ELSE
            bw = (rgt - lft) / ns
            wide = 0
            FOR s = 0 TO ns - 1
                IF DFx_RowW#(DFx_SeName(se(s)), 11) > wide THEN wide = DFx_RowW#(DFx_SeName(se(s)), 11)
            NEXT
            every = -INT(-(wide + 8) / bw)
            FOR s = 0 TO ns - 1
                IF s MOD every = 0 THEN DFx_Label lft + bw * (s + 0.5), bottom + 18, DFx_SeName(se(s)), 11, 1, "#555555", 0, 0
                FOR i = 0 TO ncat - 1
                    v = DFx_At#(DFx_SeY(se(s)), i)
                    col = "#f2f2f2"
                    IF v = v THEN col = DFx_Shade$(c, v, lo, hi, part)
                    y = top + slot * i
                    DFx_Rect lft + bw * s, y, bw, slot, col, 1
                    IF v = v AND slot >= 14 THEN
                        t = DFx_Short$(v)
                        IF DFx_RowW#(t, 11) + 6 <= bw THEN
                            IF part > 0.55 THEN col = "#ffffff" ELSE col = "#222222"
                            DFx_Label lft + bw * (s + 0.5), y + slot / 2 + 4, t, 11, 1, col, 0, 0
                        END IF
                    END IF
                NEXT
            NEXT
        END IF
        IF DFx_ChXLab(c) <> "" THEN DFx_Label (lft + rgt) / 2, h - 14, DFx_ChXLab(c), 12, 1, "#333333", 0, 0
        IF DFx_ChYLab(c) <> "" THEN DFx_Label 22, (top + bottom) / 2, DFx_ChYLab(c), 12, 1, "#333333", 0, -1
        IF showLeg <> 0 AND k = "heatmap" THEN
            ' the scale, the largest value on top
            FOR i = 0 TO 49
                ' (each goes on to the bottom, so no gap shows between two of them)
                a = top + (bottom - top) * i / 50
                DFx_Rect rgt + 14, a, 14, bottom - a, DFx_Shade$(c, hi - (hi - lo) * (i + 0.5) / 50, lo, hi, part), 1
            NEXT
            DFx_Label rgt + 34, top + 10, DFx_Short$(hi), 11, 0, "#555555", 0, 0
            DFx_Label rgt + 34, bottom, DFx_Short$(lo), 11, 0, "#555555", 0, 0
        ELSEIF showLeg THEN
            FOR s = 0 TO ns - 1
                DFx_Rect w - 4 - legW, top + s * 20 + 1, 12, 12, DFx_Color$(c, s), 1
                DFx_Label w + 14 - legW, top + s * 20 + 12, DFx_SeName(se(s)), 12, 0, "#333333", 0, 0
            NEXT
        END IF
    END IF
    DFx_End
END SUB

' The color of a heat map for v, light to the first color of the chart. With values on both
' sides of 0 the second color stands for those below, and 0 is white. part: how dark it is.
FUNCTION DFx_Shade$ (c AS LONG, v AS DOUBLE, lo AS DOUBLE, hi AS DOUBLE, part AS DOUBLE)
    DIM col AS STRING, i AS LONG, x AS LONG, s AS STRING, most AS DOUBLE
    col = DFx_Color$(c, 0)
    IF lo < 0 AND hi > 0 THEN
        most = hi
        IF -lo > most THEN most = -lo
        part = ABS(v) / most
        IF v < 0 THEN col = DFx_Color$(c, 1)
    ELSEIF hi > lo THEN
        part = 0.08 + 0.92 * (v - lo) / (hi - lo)
    ELSE
        part = 0.5
    END IF
    s = "#"
    FOR i = 0 TO 2
        x = VAL("&H" + MID$(col, 2 + i * 2, 2))
        s = s + RIGHT$("0" + LCASE$(HEX$(CLNG(255 + (x - 255) * part))), 2)
    NEXT
    DFx_Shade$ = s
END FUNCTION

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
SUB DFx_Label (x AS DOUBLE, y AS DOUBLE, text AS STRING, size AS DOUBLE, align AS LONG, textColor AS STRING, bold AS LONG, vertical AS LONG)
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
    DIM m AS _MEM, m2 AS _MEM, w AS LONG, h AS LONG, x AS LONG, y AS LONG, p AS LONG, q AS LONG, c AS _INTEGER64, was AS _INTEGER64
    DIM a AS _INTEGER64, bsum AS _INTEGER64, i AS LONG, n AS LONG, z AS STRING, s AS STRING, adl AS _UNSIGNED LONG
    w = _WIDTH(img): h = _HEIGHT(img)
    DIM px(0 TO w * h) AS _UNSIGNED LONG
    m = _MEMIMAGE(img)
    m2 = _MEM(px())
    _MEMCOPY m, m.OFFSET, w * h * 4&& TO m2, m2.OFFSET
    _MEMFREE m
    ' every row: 1, then red, green and blue as the difference from the pixel before
    n = h * (1 + w * 3)
    DIM raw(0 TO n) AS _UNSIGNED _BYTE
    FOR y = 0 TO h - 1
        p = y * (1 + w * 3)
        raw(p) = 1
        was = 0
        FOR x = 0 TO w - 1
            c = px(q)
            q = q + 1
            ' (most pixels are as the one before, and raw() begins with zeros)
            IF c <> was THEN
                raw(p + 1) = (c \ 65536 AND 255) - (was \ 65536 AND 255) AND 255
                raw(p + 2) = (c \ 256 AND 255) - (was \ 256 AND 255) AND 255
                raw(p + 3) = (c AND 255) - (was AND 255) AND 255
                was = c
            END IF
            p = p + 3
        NEXT
    NEXT
    ' Adler-32 of the raw rows
    a = 1: bsum = 0
    DO WHILE i < n
        p = i + 3800
        IF p >= n THEN p = n - 1
        FOR q = i TO p
            a = a + raw(q)
            bsum = bsum + a
        NEXT
        a = a MOD 65521
        bsum = bsum MOD 65521
        i = p + 1
    LOOP
    adl = bsum * 65536 + a
    z = CHR$(&H78) + CHR$(1) + DFx_Deflate$(raw(), n) + DFx_Be32$(adl)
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
        DFx_Z(DFx_ZUsed) = DFx_BitBuf AND 255
        DFx_ZUsed = DFx_ZUsed + 1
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
FUNCTION DFx_Deflate$ (raw() AS _UNSIGNED _BYTE, n AS LONG)
    DIM i AS LONG, v AS LONG, rl AS LONG, sym AS LONG, m AS _MEM, s AS STRING
    DFx_DeflateInit
    ' (a byte takes at most 9 bits)
    REDIM DFx_Z(0 TO n + n \ 8 + 64) AS _UNSIGNED _BYTE
    DFx_ZUsed = 0
    DFx_BitBuf = 0
    DFx_BitCount = 0
    DFx_Bits 1, 1
    DFx_Bits 1, 2
    DO WHILE i < n
        v = raw(i)
        DFx_Bits DFx_HCode(v), DFx_HLen(v)
        i = i + 1
        rl = 0
        DO WHILE i + rl < n AND rl < 258
            IF raw(i + rl) <> v THEN EXIT DO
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
    s = SPACE$(DFx_ZUsed)
    m = _MEM(DFx_Z())
    _MEMGET m, m.OFFSET, s
    DFx_Deflate$ = s
    REDIM DFx_Z(0 TO 0) AS _UNSIGNED _BYTE
END FUNCTION
