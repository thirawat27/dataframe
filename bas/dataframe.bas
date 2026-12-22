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
' Charts (in BASIC): DF_Plot df, "bar", "city", "sales", "sales.png" in one call,
' or a chart handle: c = DF_Chart&("line", "Sales"), DF_ChartFrame c, df, x$, y$
' (or DF_ChartSeries / DF_ChartXY with arrays), DF_ChartLabels, DF_ChartColors,
' DF_ChartSize, then DF_ChartSave c, "sales.svg" (or .png) and DF_ChartFree c.
' Excel files (in BASIC, with the zip module): DF_SaveXLSX df, "out.xlsx",
' DF_AddSheet + DF_SaveSheets for several sheets, DF_ReadXLSX&("in.xlsx"[, sheet$]).
' Native: not in the web build.
'===============================================================================

'$IMPORT:'core'
'$IMPORT:'zip'
'$IMPORT:'hash'
'$IMPORT:'utf8'

DECLARE DYNAMIC LIBRARY "qb_dataframe"
    FUNCTION qb_df_result_len&& ()
    FUNCTION qb_df_result_copy&& (BYVAL dst AS _OFFSET, BYVAL cap AS _INTEGER64)
    FUNCTION qb_df_error_len&& ()
    FUNCTION qb_df_error_copy&& (BYVAL dst AS _OFFSET, BYVAL cap AS _INTEGER64)
    FUNCTION qb_df_read_csv& (BYVAL p AS _OFFSET, BYVAL l AS _INTEGER64, BYVAL dp AS _OFFSET, BYVAL dl AS _INTEGER64, BYVAL header AS LONG)
    FUNCTION qb_df_from_csv_text& (BYVAL p AS _OFFSET, BYVAL l AS _INTEGER64, BYVAL dp AS _OFFSET, BYVAL dl AS _INTEGER64, BYVAL header AS LONG)
    FUNCTION qb_df_from_sheet_text& (BYVAL p AS _OFFSET, BYVAL l AS _INTEGER64, BYVAL header AS LONG)
    FUNCTION qb_df_save_csv& (BYVAL df AS LONG, BYVAL p AS _OFFSET, BYVAL l AS _INTEGER64, BYVAL dp AS _OFFSET, BYVAL dl AS _INTEGER64)
    FUNCTION qb_df_csv_text&& (BYVAL df AS LONG, BYVAL dp AS _OFFSET, BYVAL dl AS _INTEGER64)
    FUNCTION qb_df_str&& (BYVAL df AS LONG, BYVAL maxRows AS LONG)
    SUB qb_df_free (BYVAL df AS LONG)
    FUNCTION qb_df_clone& (BYVAL df AS LONG)
    FUNCTION qb_df_rows&& (BYVAL df AS LONG)
    FUNCTION qb_df_cols&& (BYVAL df AS LONG)
    FUNCTION qb_df_names&& (BYVAL df AS LONG)
    FUNCTION qb_df_name&& (BYVAL df AS LONG, BYVAL i AS LONG)
    FUNCTION qb_df_type_of&& (BYVAL df AS LONG, BYVAL p AS _OFFSET, BYVAL l AS _INTEGER64)
    FUNCTION qb_df_head& (BYVAL df AS LONG, BYVAL n AS _INTEGER64)
    FUNCTION qb_df_tail& (BYVAL df AS LONG, BYVAL n AS _INTEGER64)
    FUNCTION qb_df_reset_index& (BYVAL df AS LONG, BYVAL keep AS LONG)
    FUNCTION qb_df_select& (BYVAL df AS LONG, BYVAL p AS _OFFSET, BYVAL l AS _INTEGER64)
    FUNCTION qb_df_drop& (BYVAL df AS LONG, BYVAL p AS _OFFSET, BYVAL l AS _INTEGER64)
    FUNCTION qb_df_rename& (BYVAL df AS LONG, BYVAL op AS _OFFSET, BYVAL ol AS _INTEGER64, BYVAL np AS _OFFSET, BYVAL nl AS _INTEGER64)
    FUNCTION qb_df_filter& (BYVAL df AS LONG, BYVAL p AS _OFFSET, BYVAL l AS _INTEGER64)
    FUNCTION qb_df_where_values& (BYVAL df AS LONG, BYVAL p AS _OFFSET, BYVAL l AS _INTEGER64)
    FUNCTION qb_df_sort& (BYVAL df AS LONG, BYVAL p AS _OFFSET, BYVAL l AS _INTEGER64, BYVAL descending AS LONG)
    FUNCTION qb_df_drop_duplicates& (BYVAL df AS LONG, BYVAL p AS _OFFSET, BYVAL l AS _INTEGER64)
    FUNCTION qb_df_group_by& (BYVAL df AS LONG, BYVAL kp AS _OFFSET, BYVAL kl AS _INTEGER64, BYVAL ap AS _OFFSET, BYVAL al AS _INTEGER64)
    FUNCTION qb_df_describe& (BYVAL df AS LONG)
    FUNCTION qb_df_value_counts& (BYVAL df AS LONG, BYVAL p AS _OFFSET, BYVAL l AS _INTEGER64)
    FUNCTION qb_df_unique&& (BYVAL df AS LONG, BYVAL p AS _OFFSET, BYVAL l AS _INTEGER64)
    FUNCTION qb_df_fillna& (BYVAL df AS LONG, BYVAL hp AS _OFFSET, BYVAL hl AS _INTEGER64, BYVAL cp AS _OFFSET, BYVAL cl AS _INTEGER64)
    FUNCTION qb_df_dropna& (BYVAL df AS LONG, BYVAL p AS _OFFSET, BYVAL l AS _INTEGER64)
    FUNCTION qb_df_astype& (BYVAL df AS LONG, BYVAL cp AS _OFFSET, BYVAL cl AS _INTEGER64, BYVAL kp AS _OFFSET, BYVAL kl AS _INTEGER64)
    FUNCTION qb_df_compute& (BYVAL df AS LONG, BYVAL np AS _OFFSET, BYVAL nl AS _INTEGER64, BYVAL ep AS _OFFSET, BYVAL el AS _INTEGER64)
    FUNCTION qb_df_set_column_values& (BYVAL df AS LONG, BYVAL p AS _OFFSET, BYVAL l AS _INTEGER64, BYVAL vp AS _OFFSET, BYVAL vl AS _INTEGER64)
    FUNCTION qb_df_column_values&& (BYVAL df AS LONG, BYVAL p AS _OFFSET, BYVAL l AS _INTEGER64)
    FUNCTION qb_df_values&& (BYVAL df AS LONG, BYVAL p AS _OFFSET, BYVAL l AS _INTEGER64)
    FUNCTION qb_df_from_values& (BYVAL p AS _OFFSET, BYVAL l AS _INTEGER64, BYVAL np AS _OFFSET, BYVAL nl AS _INTEGER64)
    FUNCTION qb_df_get_dummies& (BYVAL df AS LONG, BYVAL p AS _OFFSET, BYVAL l AS _INTEGER64, BYVAL dropFirst AS LONG)
    FUNCTION qb_df_label_encode& (BYVAL df AS LONG, BYVAL p AS _OFFSET, BYVAL l AS _INTEGER64)
    FUNCTION qb_df_merge& (BYVAL a AS LONG, BYVAL b AS LONG, BYVAL p AS _OFFSET, BYVAL l AS _INTEGER64, BYVAL hp AS _OFFSET, BYVAL hl AS _INTEGER64)
    FUNCTION qb_df_concat& (BYVAL a AS LONG, BYVAL b AS LONG)
    FUNCTION qb_df_get_num# (BYVAL df AS LONG, BYVAL rowNum AS _INTEGER64, BYVAL p AS _OFFSET, BYVAL l AS _INTEGER64)
    FUNCTION qb_df_get_text&& (BYVAL df AS LONG, BYVAL rowNum AS _INTEGER64, BYVAL p AS _OFFSET, BYVAL l AS _INTEGER64)
    FUNCTION qb_df_is_na& (BYVAL df AS LONG, BYVAL rowNum AS _INTEGER64, BYVAL p AS _OFFSET, BYVAL l AS _INTEGER64)
    FUNCTION qb_df_set_num& (BYVAL df AS LONG, BYVAL rowNum AS _INTEGER64, BYVAL p AS _OFFSET, BYVAL l AS _INTEGER64, BYVAL v AS DOUBLE)
    FUNCTION qb_df_set_text& (BYVAL df AS LONG, BYVAL rowNum AS _INTEGER64, BYVAL p AS _OFFSET, BYVAL l AS _INTEGER64, BYVAL vp AS _OFFSET, BYVAL vl AS _INTEGER64)
END DECLARE

DIM SHARED DFx_Classes AS STRING
DIM SHARED DFx_Lenient AS LONG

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

' ---------------------------------------------------------------- plumbing

' Reads the message of the last native call into LastError; in strict mode
' (the default) a failed call stops the program with that message.
SUB DFx_Sync ()
    DIM n AS _INTEGER64, copied AS _INTEGER64, buffer AS STRING
    n = qb_df_error_len&&
    IF n <= 0 THEN
        Core_SetError ""
        EXIT SUB
    END IF
    buffer = SPACE$(n)
    copied = qb_df_error_copy&&(_OFFSET(buffer), n)
    Core_SetError LEFT$(buffer, copied)
    IF DFx_Lenient = 0 THEN
        PRINT
        PRINT "Dataframe error: "; LEFT$(buffer, copied)
        ERROR 5
    END IF
END SUB

' The text result of the last native call that returned r.
FUNCTION DFx_Text$ (r AS _INTEGER64)
    DIM n AS _INTEGER64, copied AS _INTEGER64, buffer AS STRING
    DFx_Sync
    IF r < 0 THEN EXIT FUNCTION
    n = qb_df_result_len&&
    IF n <= 0 THEN EXIT FUNCTION
    buffer = SPACE$(n)
    copied = qb_df_result_copy&&(_OFFSET(buffer), n)
    DFx_Text$ = LEFT$(buffer, copied)
END FUNCTION

' A handle returned by a native call (checked for an error).
FUNCTION DFx_H& (h AS LONG)
    DFx_Sync
    DFx_H& = h
END FUNCTION

FUNCTION DFx_Num# (v AS DOUBLE)
    DFx_Sync
    DFx_Num# = v
END FUNCTION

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
    DIM hd AS LONG
    IF header THEN hd = 1
    DF_ReadCSV& = DFx_H&(qb_df_read_csv&(_OFFSET(fileName), LEN(fileName), _OFFSET(delimiter), LEN(delimiter), hd))
END FUNCTION

' A frame from CSV text already in a string.
FUNCTION DF_ParseCSV& (csvText AS STRING, OPTIONAL delimiter AS STRING = "", OPTIONAL header AS LONG = -1)
    DIM hd AS LONG
    IF header THEN hd = 1
    DF_ParseCSV& = DFx_H&(qb_df_from_csv_text&(_OFFSET(csvText), LEN(csvText), _OFFSET(delimiter), LEN(delimiter), hd))
END FUNCTION

' Writes the frame as a CSV file (missing values are empty fields).
SUB DF_SaveCSV (df AS LONG, fileName AS STRING, OPTIONAL delimiter AS STRING = "")
    DIM r AS LONG
    r = DFx_H&(qb_df_save_csv&(df, _OFFSET(fileName), LEN(fileName), _OFFSET(delimiter), LEN(delimiter)))
END SUB

' The frame as CSV text.
FUNCTION DF_ToCSV$ (df AS LONG, OPTIONAL delimiter AS STRING = "")
    DF_ToCSV$ = DFx_Text$(qb_df_csv_text&&(df, _OFFSET(delimiter), LEN(delimiter)))
END FUNCTION

' The aligned table as text, like print(df): at most maxRows rows (the first
' and last ones with "..." between; 0 shows all) and the size below.
FUNCTION DF_Str$ (df AS LONG, OPTIONAL maxRows AS LONG = 10)
    DF_Str$ = DFx_Text$(qb_df_str&&(df, maxRows))
END FUNCTION

SUB DF_Print (df AS LONG, OPTIONAL maxRows AS LONG = 10)
    PRINT DF_Str$(df, maxRows)
END SUB

' Frees a frame (frames are small to keep, but a loop should free what it makes).
SUB DF_Free (df AS LONG)
    qb_df_free df
END SUB

' A copy.
FUNCTION DF_Copy& (df AS LONG)
    DF_Copy& = DFx_H&(qb_df_clone&(df))
END FUNCTION

' ---------------------------------------------------------------- shape and names

FUNCTION DF_Rows& (df AS LONG)
    DIM n AS _INTEGER64
    n = qb_df_rows&&(df)
    DFx_Sync
    DF_Rows& = n
END FUNCTION

FUNCTION DF_Cols& (df AS LONG)
    DIM n AS _INTEGER64
    n = qb_df_cols&&(df)
    DFx_Sync
    DF_Cols& = n
END FUNCTION

' "(rows, columns)".
FUNCTION DF_Shape$ (df AS LONG)
    DF_Shape$ = "(" + LTRIM$(STR$(DF_Rows&(df))) + ", " + LTRIM$(STR$(DF_Cols&(df))) + ")"
END FUNCTION

' The column names: "id, name, age".
FUNCTION DF_Names$ (df AS LONG)
    DF_Names$ = DFx_Text$(qb_df_names&&(df))
END FUNCTION

' The name of column i (from 0).
FUNCTION DF_Name$ (df AS LONG, i AS LONG)
    DF_Name$ = DFx_Text$(qb_df_name&&(df, i))
END FUNCTION

' "number" or "text".
FUNCTION DF_Type$ (df AS LONG, colName AS STRING)
    DF_Type$ = DFx_Text$(qb_df_type_of&&(df, _OFFSET(colName), LEN(colName)))
END FUNCTION

' The first n rows (negative n: all but the last -n).
FUNCTION DF_Head& (df AS LONG, OPTIONAL n AS LONG = 5)
    DF_Head& = DFx_H&(qb_df_head&(df, n))
END FUNCTION

' The last n rows.
FUNCTION DF_Tail& (df AS LONG, OPTIONAL n AS LONG = 5)
    DF_Tail& = DFx_H&(qb_df_tail&(df, n))
END FUNCTION

' Row numbers start again at 0 (a filtered or sorted frame keeps the old ones, as
' pandas does); with keep <> 0 the old numbers become a text column "index".
FUNCTION DF_ResetIndex& (df AS LONG, OPTIONAL keep AS LONG = 0)
    DF_ResetIndex& = DFx_H&(qb_df_reset_index&(df, keep))
END FUNCTION

' ---------------------------------------------------------------- columns and rows

' Only these columns, in this order: DF_Select&(df, "name, age").
FUNCTION DF_Select& (df AS LONG, cols AS STRING)
    DF_Select& = DFx_H&(qb_df_select&(df, _OFFSET(cols), LEN(cols)))
END FUNCTION

' Without these columns.
FUNCTION DF_Drop& (df AS LONG, cols AS STRING)
    DF_Drop& = DFx_H&(qb_df_drop&(df, _OFFSET(cols), LEN(cols)))
END FUNCTION

FUNCTION DF_Rename& (df AS LONG, oldName AS STRING, newName AS STRING)
    DF_Rename& = DFx_H&(qb_df_rename&(df, _OFFSET(oldName), LEN(oldName), _OFFSET(newName), LEN(newName)))
END FUNCTION

' The rows where the condition holds: "age > 30 and city = 'Bangkok'". A comparison
' with a missing value is false (<> is true).
FUNCTION DF_Filter& (df AS LONG, condition AS STRING)
    DF_Filter& = DFx_H&(qb_df_filter&(df, _OFFSET(condition), LEN(condition)))
END FUNCTION

' The rows where a mask is not 0: numbers as text, one value per row (the form of
' DF_ColumnValues$). DF_Where& in 'dfai' takes a tensor instead.
FUNCTION DF_WhereValues& (df AS LONG, maskValues AS STRING)
    DF_WhereValues& = DFx_H&(qb_df_where_values&(df, _OFFSET(maskValues), LEN(maskValues)))
END FUNCTION

' Sorted by columns: "age", "dept, age desc". descending <> 0 makes the columns
' without asc/desc descending. Missing values come last; equal rows keep their order.
FUNCTION DF_Sort& (df AS LONG, cols AS STRING, OPTIONAL descending AS LONG = 0)
    DIM d AS LONG
    IF descending THEN d = 1
    DF_Sort& = DFx_H&(qb_df_sort&(df, _OFFSET(cols), LEN(cols), d))
END FUNCTION

' Without repeated rows (looking at the listed columns, or all when "").
FUNCTION DF_DropDuplicates& (df AS LONG, OPTIONAL cols AS STRING = "")
    DF_DropDuplicates& = DFx_H&(qb_df_drop_duplicates&(df, _OFFSET(cols), LEN(cols)))
END FUNCTION

' ---------------------------------------------------------------- statistics

' One row per group of the key columns (sorted by key; rows with a missing key are
' left out) with aggregations "column:function": sum, mean, count, size, min, max,
' std, median, first, nunique. The result columns are named column_function, or
' "salary:mean as avg_pay". Without aggregations the result has the group sizes.
'   DF_GroupBy&(df, "dept, city", "salary:mean, salary:max, id:count")
FUNCTION DF_GroupBy& (df AS LONG, keys AS STRING, OPTIONAL aggs AS STRING = "")
    DF_GroupBy& = DFx_H&(qb_df_group_by&(df, _OFFSET(keys), LEN(keys), _OFFSET(aggs), LEN(aggs)))
END FUNCTION

' count, mean, std (n - 1), min, 25%, 50%, 75% and max of the number columns, as
' pandas computes them. The row names are the statistics (DF_ResetIndex& with keep
' makes them a column).
FUNCTION DF_Describe& (df AS LONG)
    DF_Describe& = DFx_H&(qb_df_describe&(df))
END FUNCTION

' How often each value of a column occurs: columns "<col>" and "count", most
' frequent first.
FUNCTION DF_ValueCounts& (df AS LONG, colName AS STRING)
    DF_ValueCounts& = DFx_H&(qb_df_value_counts&(df, _OFFSET(colName), LEN(colName)))
END FUNCTION

' The different values of a column, in order of appearance, one per line
' (CHR$(10) between them); missing values are left out.
FUNCTION DF_Unique$ (df AS LONG, colName AS STRING)
    DF_Unique$ = DFx_Text$(qb_df_unique&&(df, _OFFSET(colName), LEN(colName)))
END FUNCTION

' ---------------------------------------------------------------- missing values and types

' Fills missing values. how$ is "mean", "median" (number columns), "mode" (any
' column; the smallest value when several tie) or the value itself ("0",
' "unknown"; "value:mean" fills the text mean). With cols$ = "" every column that
' fits is filled: a number fills number columns, a text fills text columns.
FUNCTION DF_FillNA& (df AS LONG, how AS STRING, OPTIONAL cols AS STRING = "")
    DF_FillNA& = DFx_H&(qb_df_fillna&(df, _OFFSET(how), LEN(how), _OFFSET(cols), LEN(cols)))
END FUNCTION

' Without the rows that have a missing value in the listed columns (all when "").
FUNCTION DF_DropNA& (df AS LONG, OPTIONAL cols AS STRING = "")
    DF_DropNA& = DFx_H&(qb_df_dropna&(df, _OFFSET(cols), LEN(cols)))
END FUNCTION

' Converts a column: kind$ "number" (an entry that is not a number is an error),
' "coerce" (it becomes missing) or "text".
FUNCTION DF_AsType& (df AS LONG, colName AS STRING, kind AS STRING)
    DF_AsType& = DFx_H&(qb_df_astype&(df, _OFFSET(colName), LEN(colName), _OFFSET(kind), LEN(kind)))
END FUNCTION

' ---------------------------------------------------------------- new columns and numbers as text

' Adds (or replaces) a column computed from others: "price * qty", "(a + b) / 2",
' "age > 30" (gives 1 or 0). Texts can be compared but not joined together.
FUNCTION DF_Compute& (df AS LONG, newCol AS STRING, expression AS STRING)
    DF_Compute& = DFx_H&(qb_df_compute&(df, _OFFSET(newCol), LEN(newCol), _OFFSET(expression), LEN(expression)))
END FUNCTION

' Adds (or replaces) a number column from numbers as text with one value per row
' (any shape line; the values count). DF_SetColumn& in 'dfai' takes a tensor.
FUNCTION DF_SetColumnValues& (df AS LONG, colName AS STRING, values AS STRING)
    DF_SetColumnValues& = DFx_H&(qb_df_set_column_values&(df, _OFFSET(colName), LEN(colName), _OFFSET(values), LEN(values)))
END FUNCTION

' A number column as numbers in text of shape (rows): "3" then one value per line.
FUNCTION DF_ColumnValues$ (df AS LONG, colName AS STRING)
    DF_ColumnValues$ = DFx_Text$(qb_df_column_values&&(df, _OFFSET(colName), LEN(colName)))
END FUNCTION

' Number columns as numbers in text of shape (rows, columns); all number columns
' when cols$ = "". A missing value is NaN.
FUNCTION DF_Values$ (df AS LONG, OPTIONAL cols AS STRING = "")
    DF_Values$ = DFx_Text$(qb_df_values&&(df, _OFFSET(cols), LEN(cols)))
END FUNCTION

' A frame of number columns from numbers in text of shape (rows, columns) or
' (rows), with one name per column ("" names them col0, col1, ...).
FUNCTION DF_FromValues& (values AS STRING, OPTIONAL colNames AS STRING = "")
    DF_FromValues& = DFx_H&(qb_df_from_values&(_OFFSET(values), LEN(values), _OFFSET(colNames), LEN(colNames)))
END FUNCTION

' One-hot columns "<col>_<value>" (1 or 0) for text columns (all of them when
' cols$ = ""); the other columns stay first. dropFirst <> 0 leaves out the first
' value of each column.
FUNCTION DF_GetDummies& (df AS LONG, OPTIONAL cols AS STRING = "", OPTIONAL dropFirst AS LONG = 0)
    DIM d AS LONG
    IF dropFirst THEN d = 1
    DF_GetDummies& = DFx_H&(qb_df_get_dummies&(df, _OFFSET(cols), LEN(cols), d))
END FUNCTION

' Replaces a text column by class numbers 0, 1, 2, ... (classes in sorted order;
' missing stays missing). DF_Classes$ then gives the class names in order, one per
' line (CHR$(10) between them): line k is the name of number k.
FUNCTION DF_LabelEncode& (df AS LONG, colName AS STRING)
    DIM h AS LONG
    h = DFx_H&(qb_df_label_encode&(df, _OFFSET(colName), LEN(colName)))
    DFx_Classes = ""
    IF h THEN DFx_Classes = DFx_Text$(qb_df_result_len&&)
    DF_LabelEncode& = h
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
    DF_Merge& = DFx_H&(qb_df_merge&(a, b, _OFFSET(onCols), LEN(onCols), _OFFSET(how), LEN(how)))
END FUNCTION

' The rows of b below the rows of a (the same columns, in any order).
FUNCTION DF_Concat& (a AS LONG, b AS LONG)
    DF_Concat& = DFx_H&(qb_df_concat&(a, b))
END FUNCTION

' ---------------------------------------------------------------- cells

' A number cell (row from 0); a missing value is NaN.
FUNCTION DF_Get# (df AS LONG, rowNum AS LONG, colName AS STRING)
    DF_Get# = DFx_Num#(qb_df_get_num#(df, rowNum, _OFFSET(colName), LEN(colName)))
END FUNCTION

' A cell as text (numbers written as in a CSV file; missing is "").
FUNCTION DF_GetText$ (df AS LONG, rowNum AS LONG, colName AS STRING)
    DF_GetText$ = DFx_Text$(qb_df_get_text&&(df, rowNum, _OFFSET(colName), LEN(colName)))
END FUNCTION

' -1 when the cell is missing, else 0.
FUNCTION DF_IsNA& (df AS LONG, rowNum AS LONG, colName AS STRING)
    DIM r AS LONG
    r = qb_df_is_na&(df, rowNum, _OFFSET(colName), LEN(colName))
    DFx_Sync
    IF r > 0 THEN DF_IsNA& = -1
END FUNCTION

' Changes a number cell in place.
SUB DF_Set (df AS LONG, rowNum AS LONG, colName AS STRING, value AS DOUBLE)
    DIM r AS LONG
    r = DFx_H&(qb_df_set_num&(df, rowNum, _OFFSET(colName), LEN(colName), value))
END SUB

' Changes a text cell in place ("" makes it missing).
SUB DF_SetText (df AS LONG, rowNum AS LONG, colName AS STRING, value AS STRING)
    DIM r AS LONG
    r = DFx_H&(qb_df_set_text&(df, rowNum, _OFFSET(colName), LEN(colName), _OFFSET(value), LEN(value)))
END SUB

' ---------------------------------------------------------------- text helpers (charts and Excel)

' Stops the program with message (strict mode) or sets LastError, like a failed native call.
SUB DFx_Fail (message AS STRING)
    Core_SetError message
    IF DFx_Lenient = 0 THEN
        PRINT
        PRINT "Dataframe error: "; message
        ERROR 5
    END IF
END SUB

' Appends piece to a growing buffer (buf holds used bytes, then spare room).
SUB DFx_Put (buf AS STRING, used AS LONG, piece AS STRING)
    DIM n AS LONG
    n = LEN(piece)
    IF n = 0 THEN EXIT SUB
    IF used + n > LEN(buf) THEN buf = buf + SPACE$(used + n + LEN(buf) + 4096)
    MID$(buf, used + 1, n) = piece
    used = used + n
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
    DIM area AS DOUBLE, hd AS LONG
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
    IF header THEN hd = 1
    DF_ReadXLSX& = DFx_H&(qb_df_from_sheet_text&(_OFFSET(csv), LEN(csv), hd))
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
