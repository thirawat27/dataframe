'===============================================================================
' dataframe - frames as objects ('$IMPORT:'dataframe_class')
'===============================================================================
' The class DataFrame has the calls of dataframe, dataframe_analysis and dataframe_files
' without DF_ and without handles, written as in pandas: calls are chained.
'
'   DIM people AS NEW DataFrame("people.csv"), byDept AS DataFrame
'   byDept = people.Filter("age >= 18").GroupBy("dept", "salary:mean as pay").Sort("pay", -1)
'   byDept.Print
'   PRINT byDept.Rows; byDept.GetText(0, "dept")
'   byDept.Save "pay.xlsx"
'
' A variable of the class is a reference: b = a names the same frame, a.Copy makes another.
' (a.Clone copies the object, not the frame: use Copy.) As with the handles, a call gives a
' new frame and leaves its own alone, except Set and SetText.
'
' The memory of a frame does not come back by itself. A program that ends soon need not
' care; one that goes on, such as a server or a long loop, puts a mark before the work and
' releases it after. Every frame that was made in between goes, those in the middle of a
' chain too, except the frames that were kept (df.Keep); their variables are used no more:
'
'   mark = DataFrame.Mark
'   total = total + DataFrame.ReadCSV(f$).Filter("ok = 1").Stat("sales", "sum")
'   DataFrame.Release mark
'
' df.Free frees one frame. Raw is the handle inside, for the calls that are not here (the
' charts: DF_ChartFrame c, df.Raw, "day", "sales"); DataFrame.Of(handle) makes an object of
' a handle, which then belongs to it: do not free that handle with DF_Free.
' Classes need a QBNex newer than 3.1.0. The other modules work without them.
'===============================================================================

'$IMPORT:'dataframe'
'$IMPORT:'dataframe_analysis'
'$IMPORT:'dataframe_files'
'$IMPORT:'oop.class'

' the handles that Release may free, the oldest first, and the number each got when it was
' made; how many there are, and how many were made
DIM SHARED DFx_Obj() AS LONG
DIM SHARED DFx_ObjBorn() AS LONG
DIM SHARED DFx_ObjCount AS LONG
DIM SHARED DFx_ObjMade AS LONG

CLASS DataFrame
    Raw AS LONG

    ' A file by its ending (CSV, TSV, JSON, Excel); without one a frame that is empty.
    CONSTRUCTOR (OPTIONAL fileName AS STRING = "")
        IF LEN(fileName) THEN ME.Raw = DF_Load&(fileName) ELSE ME.Raw = DF_New&
        DFx_ObjAdd ME.Raw
    END CONSTRUCTOR

    ' ---- memory
    ' The place Release goes back to.
    STATIC FUNCTION Mark () AS LONG
        Mark = DFx_ObjMade
    END FUNCTION

    ' Frees the frames that were made since the mark and not kept.
    STATIC SUB Release (since AS LONG)
        DO WHILE DFx_ObjCount > 0
            IF DFx_ObjBorn(DFx_ObjCount) <= since THEN EXIT DO
            DF_Free DFx_Obj(DFx_ObjCount)
            DFx_ObjCount = DFx_ObjCount - 1
        LOOP
    END SUB

    ' An object for a handle of the DF_ calls.
    STATIC FUNCTION Of (handle AS LONG) AS DataFrame
        Of = DFx_Object(handle)
    END FUNCTION

    ' Release leaves this frame alone from now on; Free frees it.
    METHOD Keep () AS DataFrame
        DFx_ObjForget ME.Raw
        Keep = ME
    END METHOD

    METHOD Free ()
        DFx_ObjForget ME.Raw
        DF_Free ME.Raw
        ME.Raw = 0
    END METHOD

    ' ---- frames from files, texts and other places
    STATIC FUNCTION Load (fileName AS STRING) AS DataFrame
        Load = DFx_Object(DF_Load&(fileName))
    END FUNCTION

    STATIC FUNCTION ReadCSV (fileName AS STRING, OPTIONAL delimiter AS STRING = "", OPTIONAL header AS LONG = -1, OPTIONAL textCols AS STRING = "") AS DataFrame
        ReadCSV = DFx_Object(DF_ReadCSV&(fileName, delimiter, header, textCols))
    END FUNCTION

    STATIC FUNCTION ParseCSV (csvText AS STRING, OPTIONAL delimiter AS STRING = "", OPTIONAL header AS LONG = -1, OPTIONAL textCols AS STRING = "") AS DataFrame
        ParseCSV = DFx_Object(DF_ParseCSV&(csvText, delimiter, header, textCols))
    END FUNCTION

    STATIC FUNCTION ReadXLSX (fileName AS STRING, OPTIONAL sheetName AS STRING = "", OPTIONAL header AS LONG = -1) AS DataFrame
        ReadXLSX = DFx_Object(DF_ReadXLSX&(fileName, sheetName, header))
    END FUNCTION

    STATIC FUNCTION ReadJSON (fileName AS STRING, OPTIONAL path AS STRING = "") AS DataFrame
        ReadJSON = DFx_Object(DF_ReadJSON&(fileName, path))
    END FUNCTION

    STATIC FUNCTION ParseJSON (jsonText AS STRING, OPTIONAL path AS STRING = "") AS DataFrame
        ParseJSON = DFx_Object(DF_ParseJSON&(jsonText, path))
    END FUNCTION

    STATIC FUNCTION ReadFixed (fileName AS STRING, OPTIONAL widths AS STRING = "", OPTIONAL header AS LONG = -1) AS DataFrame
        ReadFixed = DFx_Object(DF_ReadFixed&(fileName, widths, header))
    END FUNCTION

    STATIC FUNCTION ParseFixed (fixedText AS STRING, OPTIONAL widths AS STRING = "", OPTIONAL header AS LONG = -1) AS DataFrame
        ParseFixed = DFx_Object(DF_ParseFixed&(fixedText, widths, header))
    END FUNCTION

    STATIC FUNCTION FromValues (values AS STRING, OPTIONAL colNames AS STRING = "") AS DataFrame
        FromValues = DFx_Object(DF_FromValues&(values, colNames))
    END FUNCTION

    STATIC FUNCTION DateRange (colName AS STRING, firstDate AS STRING, lastDate AS STRING, OPTIONAL every AS STRING = "day") AS DataFrame
        DateRange = DFx_Object(DF_DateRange&(colName, firstDate, lastDate, every))
    END FUNCTION

    ' ---- looking at it
    METHOD Rows () AS LONG
        Rows = DF_Rows&(ME.Raw)
    END METHOD

    METHOD Cols () AS LONG
        Cols = DF_Cols&(ME.Raw)
    END METHOD

    METHOD Shape () AS STRING
        Shape = DF_Shape$(ME.Raw)
    END METHOD

    METHOD Names () AS STRING
        Names = DF_Names$(ME.Raw)
    END METHOD

    METHOD Name (i AS LONG) AS STRING
        Name = DF_Name$(ME.Raw, i)
    END METHOD

    METHOD Type (colName AS STRING) AS STRING
        Type = DF_Type$(ME.Raw, colName)
    END METHOD

    METHOD Str (OPTIONAL maxRows AS LONG = 10) AS STRING
        Str = DF_Str$(ME.Raw, maxRows)
    END METHOD

    METHOD Print (OPTIONAL maxRows AS LONG = 10)
        DF_Print ME.Raw, maxRows
    END METHOD

    METHOD Get (rowNum AS LONG, colName AS STRING) AS DOUBLE
        Get = DF_Get#(ME.Raw, rowNum, colName)
    END METHOD

    METHOD GetText (rowNum AS LONG, colName AS STRING) AS STRING
        GetText = DF_GetText$(ME.Raw, rowNum, colName)
    END METHOD

    METHOD IsNA (rowNum AS LONG, colName AS STRING) AS LONG
        IsNA = DF_IsNA&(ME.Raw, rowNum, colName)
    END METHOD

    METHOD Unique (colName AS STRING) AS STRING
        Unique = DF_Unique$(ME.Raw, colName)
    END METHOD

    METHOD Values (OPTIONAL cols AS STRING = "") AS STRING
        Values = DF_Values$(ME.Raw, cols)
    END METHOD

    METHOD ColumnValues (colName AS STRING) AS STRING
        ColumnValues = DF_ColumnValues$(ME.Raw, colName)
    END METHOD

    METHOD GetNumbers (colName AS STRING, values() AS DOUBLE)
        DF_GetNumbers ME.Raw, colName, values()
    END METHOD

    METHOD GetTexts (colName AS STRING, values() AS STRING)
        DF_GetTexts ME.Raw, colName, values()
    END METHOD

    METHOD Equals (other AS DataFrame) AS LONG
        Equals = DF_Equals&(ME.Raw, other.Raw)
    END METHOD

    ' ---- rows and columns
    METHOD Copy () AS DataFrame
        Copy = DFx_Object(DF_Copy&(ME.Raw))
    END METHOD

    METHOD Head (OPTIONAL n AS LONG = 5) AS DataFrame
        Head = DFx_Object(DF_Head&(ME.Raw, n))
    END METHOD

    METHOD Tail (OPTIONAL n AS LONG = 5) AS DataFrame
        Tail = DFx_Object(DF_Tail&(ME.Raw, n))
    END METHOD

    METHOD Select (cols AS STRING) AS DataFrame
        Select = DFx_Object(DF_Select&(ME.Raw, cols))
    END METHOD

    METHOD Drop (cols AS STRING) AS DataFrame
        Drop = DFx_Object(DF_Drop&(ME.Raw, cols))
    END METHOD

    METHOD Rename (oldName AS STRING, newName AS STRING) AS DataFrame
        Rename = DFx_Object(DF_Rename&(ME.Raw, oldName, newName))
    END METHOD

    METHOD Filter (condition AS STRING) AS DataFrame
        Filter = DFx_Object(DF_Filter&(ME.Raw, condition))
    END METHOD

    METHOD WhereValues (maskValues AS STRING) AS DataFrame
        WhereValues = DFx_Object(DF_WhereValues&(ME.Raw, maskValues))
    END METHOD

    METHOD Sort (cols AS STRING, OPTIONAL descending AS LONG = 0) AS DataFrame
        Sort = DFx_Object(DF_Sort&(ME.Raw, cols, descending))
    END METHOD

    METHOD DropDuplicates (OPTIONAL cols AS STRING = "", OPTIONAL keep AS STRING = "first") AS DataFrame
        DropDuplicates = DFx_Object(DF_DropDuplicates&(ME.Raw, cols, keep))
    END METHOD

    METHOD AddRow () AS DataFrame
        AddRow = DFx_Object(DF_AddRow&(ME.Raw))
    END METHOD

    METHOD DropRow (rowNum AS LONG) AS DataFrame
        DropRow = DFx_Object(DF_DropRow&(ME.Raw, rowNum))
    END METHOD

    METHOD ResetIndex (OPTIONAL keep AS LONG = 0) AS DataFrame
        ResetIndex = DFx_Object(DF_ResetIndex&(ME.Raw, keep))
    END METHOD

    METHOD AddNumbers (colName AS STRING, values() AS DOUBLE) AS DataFrame
        AddNumbers = DFx_Object(DF_AddNumbers&(ME.Raw, colName, values()))
    END METHOD

    METHOD AddTexts (colName AS STRING, values() AS STRING) AS DataFrame
        AddTexts = DFx_Object(DF_AddTexts&(ME.Raw, colName, values()))
    END METHOD

    METHOD SetColumnValues (colName AS STRING, values AS STRING) AS DataFrame
        SetColumnValues = DFx_Object(DF_SetColumnValues&(ME.Raw, colName, values))
    END METHOD

    METHOD Compute (newCol AS STRING, expression AS STRING) AS DataFrame
        Compute = DFx_Object(DF_Compute&(ME.Raw, newCol, expression))
    END METHOD

    METHOD AsType (colName AS STRING, kind AS STRING) AS DataFrame
        AsType = DFx_Object(DF_AsType&(ME.Raw, colName, kind))
    END METHOD

    METHOD FillNA (how AS STRING, OPTIONAL cols AS STRING = "") AS DataFrame
        FillNA = DFx_Object(DF_FillNA&(ME.Raw, how, cols))
    END METHOD

    METHOD DropNA (OPTIONAL cols AS STRING = "") AS DataFrame
        DropNA = DFx_Object(DF_DropNA&(ME.Raw, cols))
    END METHOD

    METHOD GetDummies (OPTIONAL cols AS STRING = "", OPTIONAL dropFirst AS LONG = 0) AS DataFrame
        GetDummies = DFx_Object(DF_GetDummies&(ME.Raw, cols, dropFirst))
    END METHOD

    METHOD LabelEncode (colName AS STRING) AS DataFrame
        LabelEncode = DFx_Object(DF_LabelEncode&(ME.Raw, colName))
    END METHOD

    ' ---- groups, statistics and joins
    METHOD GroupBy (keys AS STRING, OPTIONAL aggs AS STRING = "") AS DataFrame
        GroupBy = DFx_Object(DF_GroupBy&(ME.Raw, keys, aggs))
    END METHOD

    METHOD Describe (OPTIONAL include AS STRING = "") AS DataFrame
        Describe = DFx_Object(DF_Describe&(ME.Raw, include))
    END METHOD

    METHOD ValueCounts (colName AS STRING, OPTIONAL share AS LONG = 0) AS DataFrame
        ValueCounts = DFx_Object(DF_ValueCounts&(ME.Raw, colName, share))
    END METHOD

    METHOD Corr (OPTIONAL cols AS STRING = "", OPTIONAL method AS STRING = "pearson") AS DataFrame
        Corr = DFx_Object(DF_Corr&(ME.Raw, cols, method))
    END METHOD

    METHOD Cov (OPTIONAL cols AS STRING = "") AS DataFrame
        Cov = DFx_Object(DF_Cov&(ME.Raw, cols))
    END METHOD

    METHOD Stat (colName AS STRING, func AS STRING) AS DOUBLE
        Stat = DF_Stat#(ME.Raw, colName, func)
    END METHOD

    METHOD Quantile (colName AS STRING, q AS DOUBLE) AS DOUBLE
        Quantile = DF_Quantile#(ME.Raw, colName, q)
    END METHOD

    METHOD Transform (keys AS STRING, aggs AS STRING) AS DataFrame
        Transform = DFx_Object(DF_Transform&(ME.Raw, keys, aggs))
    END METHOD

    METHOD Merge (other AS DataFrame, onCols AS STRING, OPTIONAL how AS STRING = "inner") AS DataFrame
        Merge = DFx_Object(DF_Merge&(ME.Raw, other.Raw, onCols, how))
    END METHOD

    METHOD Concat (other AS DataFrame, OPTIONAL join AS STRING = "") AS DataFrame
        Concat = DFx_Object(DF_Concat&(ME.Raw, other.Raw, join))
    END METHOD

    METHOD ConcatColumns (other AS DataFrame) AS DataFrame
        ConcatColumns = DFx_Object(DF_ConcatColumns&(ME.Raw, other.Raw))
    END METHOD

    METHOD Cross (other AS DataFrame) AS DataFrame
        Cross = DFx_Object(DF_Cross&(ME.Raw, other.Raw))
    END METHOD

    ' ---- windows, bins and order
    METHOD Rolling (newCol AS STRING, colName AS STRING, size AS LONG, OPTIONAL func AS STRING = "mean", OPTIONAL least AS LONG = 0, OPTIONAL by AS STRING = "", OPTIONAL centered AS LONG = 0) AS DataFrame
        Rolling = DFx_Object(DF_Rolling&(ME.Raw, newCol, colName, size, func, least, by, centered))
    END METHOD

    METHOD Expanding (newCol AS STRING, colName AS STRING, OPTIONAL func AS STRING = "mean", OPTIONAL least AS LONG = 1, OPTIONAL by AS STRING = "") AS DataFrame
        Expanding = DFx_Object(DF_Expanding&(ME.Raw, newCol, colName, func, least, by))
    END METHOD

    METHOD Ewm (newCol AS STRING, colName AS STRING, span AS DOUBLE, OPTIONAL by AS STRING = "") AS DataFrame
        Ewm = DFx_Object(DF_Ewm&(ME.Raw, newCol, colName, span, by))
    END METHOD

    METHOD Cumulative (newCol AS STRING, colName AS STRING, OPTIONAL func AS STRING = "sum", OPTIONAL by AS STRING = "") AS DataFrame
        Cumulative = DFx_Object(DF_Cumulative&(ME.Raw, newCol, colName, func, by))
    END METHOD

    METHOD Shift (newCol AS STRING, colName AS STRING, OPTIONAL n AS LONG = 1, OPTIONAL by AS STRING = "") AS DataFrame
        Shift = DFx_Object(DF_Shift&(ME.Raw, newCol, colName, n, by))
    END METHOD

    METHOD Diff (newCol AS STRING, colName AS STRING, OPTIONAL n AS LONG = 1, OPTIONAL by AS STRING = "") AS DataFrame
        Diff = DFx_Object(DF_Diff&(ME.Raw, newCol, colName, n, by))
    END METHOD

    METHOD PctChange (newCol AS STRING, colName AS STRING, OPTIONAL n AS LONG = 1, OPTIONAL by AS STRING = "") AS DataFrame
        PctChange = DFx_Object(DF_PctChange&(ME.Raw, newCol, colName, n, by))
    END METHOD

    METHOD Rank (newCol AS STRING, colName AS STRING, OPTIONAL method AS STRING = "average", OPTIONAL descending AS LONG = 0, OPTIONAL by AS STRING = "") AS DataFrame
        Rank = DFx_Object(DF_Rank&(ME.Raw, newCol, colName, method, descending, by))
    END METHOD

    METHOD Fill (method AS STRING, OPTIONAL cols AS STRING = "", OPTIONAL limit AS LONG = 0, OPTIONAL by AS STRING = "") AS DataFrame
        Fill = DFx_Object(DF_Fill&(ME.Raw, method, cols, limit, by))
    END METHOD

    METHOD Cut (newCol AS STRING, colName AS STRING, bins AS STRING, OPTIONAL labels AS STRING = "", OPTIONAL rightEdge AS LONG = -1) AS DataFrame
        Cut = DFx_Object(DF_Cut&(ME.Raw, newCol, colName, bins, labels, rightEdge))
    END METHOD

    METHOD QCut (newCol AS STRING, colName AS STRING, parts AS LONG, OPTIONAL labels AS STRING = "") AS DataFrame
        QCut = DFx_Object(DF_QCut&(ME.Raw, newCol, colName, parts, labels))
    END METHOD

    METHOD Sample (n AS DOUBLE, OPTIONAL seed AS LONG = 0, OPTIONAL repeats AS LONG = 0) AS DataFrame
        Sample = DFx_Object(DF_Sample&(ME.Raw, n, seed, repeats))
    END METHOD

    ' ---- other shapes and dates
    METHOD Pivot (rowCols AS STRING, colCols AS STRING, aggs AS STRING, OPTIONAL totals AS LONG = 0) AS DataFrame
        Pivot = DFx_Object(DF_Pivot&(ME.Raw, rowCols, colCols, aggs, totals))
    END METHOD

    METHOD CrossTab (rowCols AS STRING, colCols AS STRING, OPTIONAL share AS STRING = "", OPTIONAL totals AS LONG = 0) AS DataFrame
        CrossTab = DFx_Object(DF_CrossTab&(ME.Raw, rowCols, colCols, share, totals))
    END METHOD

    METHOD Melt (idCols AS STRING, OPTIONAL valueCols AS STRING = "", OPTIONAL nameCol AS STRING = "variable", OPTIONAL valueCol AS STRING = "value") AS DataFrame
        Melt = DFx_Object(DF_Melt&(ME.Raw, idCols, valueCols, nameCol, valueCol))
    END METHOD

    METHOD Stack (idCols AS STRING, OPTIONAL valueCols AS STRING = "", OPTIONAL nameCol AS STRING = "variable", OPTIONAL valueCol AS STRING = "value") AS DataFrame
        Stack = DFx_Object(DF_Stack&(ME.Raw, idCols, valueCols, nameCol, valueCol))
    END METHOD

    METHOD Transpose (OPTIONAL nameCol AS STRING = "") AS DataFrame
        Transpose = DFx_Object(DF_Transpose&(ME.Raw, nameCol))
    END METHOD

    METHOD SplitColumn (colName AS STRING, separator AS STRING, newCols AS STRING) AS DataFrame
        SplitColumn = DFx_Object(DF_SplitColumn&(ME.Raw, colName, separator, newCols))
    END METHOD

    METHOD Explode (colName AS STRING, separator AS STRING) AS DataFrame
        Explode = DFx_Object(DF_Explode&(ME.Raw, colName, separator))
    END METHOD

    METHOD Map (newCol AS STRING, colName AS STRING, pairs AS STRING, OPTIONAL other AS STRING = "") AS DataFrame
        Map = DFx_Object(DF_Map&(ME.Raw, newCol, colName, pairs, other))
    END METHOD

    METHOD Replace (pairs AS STRING, OPTIONAL cols AS STRING = "") AS DataFrame
        Replace = DFx_Object(DF_Replace&(ME.Raw, pairs, cols))
    END METHOD

    METHOD ToDate (colName AS STRING, OPTIONAL format AS STRING = "", OPTIONAL coerce AS LONG = 0) AS DataFrame
        ToDate = DFx_Object(DF_ToDate&(ME.Raw, colName, format, coerce))
    END METHOD

    METHOD Resample (dateCol AS STRING, every AS STRING, OPTIONAL aggs AS STRING = "") AS DataFrame
        Resample = DFx_Object(DF_Resample&(ME.Raw, dateCol, every, aggs))
    END METHOD

    ' ---- files and text
    METHOD Save (fileName AS STRING)
        DF_Save ME.Raw, fileName
    END METHOD

    METHOD SaveCSV (fileName AS STRING, OPTIONAL delimiter AS STRING = "")
        DF_SaveCSV ME.Raw, fileName, delimiter
    END METHOD

    METHOD SaveXLSX (fileName AS STRING, OPTIONAL sheetName AS STRING = "Sheet1", OPTIONAL widths AS STRING = "", OPTIONAL formats AS STRING = "", OPTIONAL look AS STRING = "")
        DF_SaveXLSX ME.Raw, fileName, sheetName, widths, formats, look
    END METHOD

    METHOD SaveJSON (fileName AS STRING, OPTIONAL orient AS STRING = "")
        DF_SaveJSON ME.Raw, fileName, orient
    END METHOD

    METHOD ToCSV (OPTIONAL delimiter AS STRING = "") AS STRING
        ToCSV = DF_ToCSV$(ME.Raw, delimiter)
    END METHOD

    METHOD ToJSON (OPTIONAL orient AS STRING = "records") AS STRING
        ToJSON = DF_ToJSON$(ME.Raw, orient)
    END METHOD

    METHOD ToHTML (OPTIONAL title AS STRING = "") AS STRING
        ToHTML = DF_ToHTML$(ME.Raw, title)
    END METHOD

    METHOD ToMarkdown () AS STRING
        ToMarkdown = DF_ToMarkdown$(ME.Raw)
    END METHOD

    METHOD ToSQL (table AS STRING, OPTIONAL dialect AS STRING = "") AS STRING
        ToSQL = DF_ToSQL$(ME.Raw, table, dialect)
    END METHOD

    METHOD ToFixed (OPTIONAL widths AS STRING = "") AS STRING
        ToFixed = DF_ToFixed$(ME.Raw, widths)
    END METHOD

    METHOD AddSheet (sheetName AS STRING, OPTIONAL widths AS STRING = "", OPTIONAL formats AS STRING = "", OPTIONAL look AS STRING = "")
        DF_AddSheet ME.Raw, sheetName, widths, formats, look
    END METHOD

    METHOD Plot (kind AS STRING, xCol AS STRING, yCols AS STRING, fileName AS STRING, OPTIONAL title AS STRING = "")
        DF_Plot ME.Raw, kind, xCol, yCols, fileName, title
    END METHOD

    ' ---- cells of this frame, changed in place
    METHOD Set (rowNum AS LONG, colName AS STRING, value AS DOUBLE)
        DF_Set ME.Raw, rowNum, colName, value
    END METHOD

    METHOD SetText (rowNum AS LONG, colName AS STRING, value AS STRING)
        DF_SetText ME.Raw, rowNum, colName, value
    END METHOD
END CLASS

FUNCTION DFx_Object (handle AS LONG) AS DataFrame
    DIM made AS DataFrame
    made.Raw = handle
    DFx_ObjAdd handle
    DFx_Object = made
END FUNCTION

SUB DFx_ObjAdd (handle AS LONG)
    IF handle = 0 THEN EXIT SUB
    IF DFx_ObjCount = 0 THEN REDIM DFx_Obj(1 TO 64) AS LONG, DFx_ObjBorn(1 TO 64) AS LONG
    IF DFx_ObjCount = UBOUND(DFx_Obj) THEN
        REDIM _PRESERVE DFx_Obj(1 TO DFx_ObjCount * 2) AS LONG
        REDIM _PRESERVE DFx_ObjBorn(1 TO DFx_ObjCount * 2) AS LONG
    END IF
    DFx_ObjCount = DFx_ObjCount + 1
    DFx_ObjMade = DFx_ObjMade + 1
    DFx_Obj(DFx_ObjCount) = handle
    DFx_ObjBorn(DFx_ObjCount) = DFx_ObjMade
END SUB

' Takes a handle out of the list.
SUB DFx_ObjForget (handle AS LONG)
    DIM i AS LONG, k AS LONG
    FOR i = DFx_ObjCount TO 1 STEP -1
        IF DFx_Obj(i) = handle THEN
            FOR k = i TO DFx_ObjCount - 1
                DFx_Obj(k) = DFx_Obj(k + 1)
                DFx_ObjBorn(k) = DFx_ObjBorn(k + 1)
            NEXT
            DFx_ObjCount = DFx_ObjCount - 1
            EXIT SUB
        END IF
    NEXT
END SUB
