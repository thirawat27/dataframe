'===============================================================================
' dataframe_files ('$IMPORT:'dataframe_files')
'===============================================================================
' More kinds of files for the frames of dataframe: JSON, HTML, Markdown, SQL and lines of a
' fixed width; any file by its ending; and CSV files that are too large for the memory.
'
'   '$IMPORT:'dataframe_files'
'   df = DF_ReadJSON&("orders.json", "data.items")
'   DF_Save df, "orders.xlsx"
'   PRINT DF_ToMarkdown$(DF_Head&(df))
'
'   by the ending  DF_Load& DF_Save
'   JSON           DF_ReadJSON& DF_ParseJSON& DF_SaveJSON DF_ToJSON$
'   other forms    DF_ToHTML$ DF_ToMarkdown$ DF_ToSQL$ DF_ToFixed$ DF_ReadFixed& DF_ParseFixed&
'   large files    DF_OpenCSV& DF_ReadPart& DF_CloseCSV
' It is a module of its own so that programs with CSV and Excel files alone do not carry it.
'===============================================================================

'$IMPORT:'dataframe'

' JSON text that is read: its bytes are DFx_B(1) to DFx_B(DFx_JN)
DIM SHARED DFx_JN AS LONG
DIM SHARED DFx_JAt AS LONG
DIM SHARED DFx_JFrom AS LONG
DIM SHARED DFx_JTo AS LONG
DIM SHARED DFx_JNameA AS LONG
DIM SHARED DFx_JNameZ AS LONG
DIM SHARED DFx_JCount AS LONG
' the mistake that was found (see DFx_JBad), and the kind of value of a cell
DIM SHARED DFx_JMistake AS LONG
DIM SHARED DFx_JFound AS LONG
' the lists and objects around the value DFx_JValue& is at (see there)
DIM SHARED DFx_JEnd(0 TO 101) AS LONG
DIM SHARED DFx_JBegin(0 TO 101) AS LONG
DIM SHARED DFx_JLength(0 TO 101) AS LONG
DIM SHARED DFx_JWhere AS STRING
' the cells found in it: 1 number, 2 text (its number in DFx_S), 4 true, 5 false, 6 null
DIM SHARED DFx_JCells AS LONG
DIM SHARED DFx_JRow() AS LONG
DIM SHARED DFx_JCol() AS LONG
DIM SHARED DFx_JKind() AS _UNSIGNED _BYTE
DIM SHARED DFx_JNum() AS DOUBLE
DIM SHARED DFx_JRows AS LONG
DIM SHARED DFx_JWide AS LONG
DIM SHARED DFx_JCols AS LONG
DIM SHARED DFx_JColId() AS LONG
' (the bytes of its name where it came first)
DIM SHARED DFx_JColA() AS LONG
DIM SHARED DFx_JColZ() AS LONG
DIM SHARED DFx_JColOf() AS LONG
' CSV files read in parts: the header line, where the next part begins, its first row, "1"
' for each column that is text, and the columns that shall be
DIM SHARED DFx_RdCount AS LONG
DIM SHARED DFx_RdLive() AS LONG
DIM SHARED DFx_RdFile() AS STRING
DIM SHARED DFx_RdDelim() AS STRING
DIM SHARED DFx_RdHead() AS STRING
DIM SHARED DFx_RdHeader() AS LONG
DIM SHARED DFx_RdAt() AS _INTEGER64
DIM SHARED DFx_RdRow() AS LONG
DIM SHARED DFx_RdText() AS STRING
DIM SHARED DFx_RdWant() AS STRING

' ---------------------------------------------------------------- JSON and other forms

' A frame from JSON text: a list of objects ([{"a": 1}, {"a": 2}]: a row for each, a column
' for each name), JSON Lines (an object on every line), a list of lists (columns col0,
' col1, ...), one object of lists ({"a": [1, 2]}: a column for each) or one object (one
' row). path$ names the part to read: "data.items", "results.0.rows". true and false become
' 1 and 0 (beside texts "true" and "false"), null is missing, an object or list inside a row
' stays JSON text.
FUNCTION DF_ParseJSON& (jsonText AS STRING, OPTIONAL path AS STRING = "")
    DF_ParseJSON& = DFx_H&(DFx_ReadJson&(jsonText, path, ""))
END FUNCTION

' The same from a UTF-8 file.
FUNCTION DF_ReadJSON& (fileName AS STRING, OPTIONAL path AS STRING = "")
    DIM h AS LONG, s AS STRING
    IF DFx_ReadFile&(fileName, s) THEN h = DFx_ReadJson&(s, path, fileName + ": ")
    DF_ReadJSON& = DFx_H&(h)
END FUNCTION

' The frame as JSON: orient$ "records" (a list of objects, one for each row), "lines" (JSON
' Lines) or "columns" (an object with a list for each column). Missing is null, and so is
' infinity, which JSON does not have.
FUNCTION DF_ToJSON$ (df AS LONG, OPTIONAL orient AS STRING = "records")
    DIM s AS STRING, way AS LONG
    SELECT CASE LCASE$(DFx_Trim$(orient))
        CASE "", "records": way = 1
        CASE "lines", "jsonl": way = 2
        CASE "columns": way = 3
        CASE ELSE: DFx_Say "unknown JSON form '" + orient + "' (records, lines, columns)"
    END SELECT
    IF way THEN
        IF DFx_Ok&(df) THEN s = DFx_WriteJson$(df, way)
    END IF
    DF_ToJSON$ = DFx_Text$(s)
END FUNCTION

' Writes the frame as a JSON file; orient$ = "" is "lines" for .jsonl and .ndjson files,
' else "records".
SUB DF_SaveJSON (df AS LONG, fileName AS STRING, OPTIONAL orient AS STRING = "")
    DIM s AS STRING, t AS STRING
    t = orient
    IF t = "" THEN IF DFx_Ending$(fileName) = "jsonl" OR DFx_Ending$(fileName) = "ndjson" THEN t = "lines"
    s = DF_ToJSON$(df, t)
    IF LastError$ = "" THEN DFx_WriteFile fileName, s
END SUB

' The frame as an HTML table. With a title$ the result is a whole page.
FUNCTION DF_ToHTML$ (df AS LONG, OPTIONAL title AS STRING = "")
    DIM s AS STRING
    IF DFx_Ok&(df) THEN s = DFx_WriteHtml$(df, DFx_Clean$(title))
    DF_ToHTML$ = DFx_Text$(s)
END FUNCTION

' The frame as a Markdown table (numbers to the right).
FUNCTION DF_ToMarkdown$ (df AS LONG)
    DIM s AS STRING
    IF DFx_Ok&(df) THEN s = DFx_WriteMarkdown$(df)
    DF_ToMarkdown$ = DFx_Text$(s)
END FUNCTION

' SQL that puts the rows into a table: INSERT INTO "sales" ("day", "qty") VALUES (...), 500
' rows in each statement. Names go between double quotes and quotes in texts are doubled
' (standard SQL, as PostgreSQL and SQLite read it); dialect$ "mysql" uses backticks and
' doubles backslashes too. Missing is NULL. (To fill a database of your own program,
' parameters are better than SQL text.)
FUNCTION DF_ToSQL$ (df AS LONG, table AS STRING, OPTIONAL dialect AS STRING = "")
    DIM s AS STRING, my AS LONG
    SELECT CASE LCASE$(DFx_Trim$(dialect))
        CASE "", "standard", "sqlite", "postgres", "postgresql"
        CASE "mysql", "mariadb": my = -1
        CASE ELSE: DFx_Say "unknown SQL dialect '" + dialect + "' (standard, mysql)"
    END SELECT
    IF DFx_Msg = "" THEN
        IF DFx_Ok&(df) THEN s = DFx_WriteSql$(df, DFx_Trim$(DFx_Clean$(table)), my)
    END IF
    DF_ToSQL$ = DFx_Text$(s)
END FUNCTION

' The frame as text with columns of a fixed width, numbers to the right. widths$ = "8, 20, 10"
' gives them in characters (a value that is longer is an error); "" fits them.
FUNCTION DF_ToFixed$ (df AS LONG, OPTIONAL widths AS STRING = "")
    DIM s AS STRING
    IF DFx_Ok&(df) THEN s = DFx_WriteFixed$(df, widths)
    DF_ToFixed$ = DFx_Text$(s)
END FUNCTION

' A frame from text with columns of a fixed width; the first line holds the names (header = 0
' if it does not). widths$ = "" finds the columns by the places that are blank in every line.
FUNCTION DF_ParseFixed& (fixedText AS STRING, OPTIONAL widths AS STRING = "", OPTIONAL header AS LONG = -1)
    DIM h AS LONG
    IF DFx_IsText&(fixedText, "") THEN h = DFx_ReadFixed&(fixedText, widths, header)
    DF_ParseFixed& = DFx_H&(h)
END FUNCTION

' The same from a UTF-8 file.
FUNCTION DF_ReadFixed& (fileName AS STRING, OPTIONAL widths AS STRING = "", OPTIONAL header AS LONG = -1)
    DIM h AS LONG, s AS STRING
    IF DFx_ReadFile&(fileName, s) THEN
        IF DFx_IsText&(s, fileName + ": ") THEN h = DFx_ReadFixed&(s, widths, header)
    END IF
    DF_ReadFixed& = DFx_H&(h)
END FUNCTION

' Reads a file by its ending: .csv, .tsv, .json, .jsonl, .ndjson, .xlsx or .txt (fixed width).
FUNCTION DF_Load& (fileName AS STRING)
    SELECT CASE DFx_Ending$(fileName)
        CASE "csv": DF_Load& = DF_ReadCSV&(fileName)
        CASE "tsv", "tab": DF_Load& = DF_ReadCSV&(fileName, "tab")
        CASE "json", "jsonl", "ndjson": DF_Load& = DF_ReadJSON&(fileName)
        CASE "xlsx": DF_Load& = DF_ReadXLSX&(fileName)
        CASE "txt": DF_Load& = DF_ReadFixed&(fileName)
        CASE ELSE
            DFx_Say "cannot tell what " + fileName + " is (.csv, .tsv, .json, .jsonl, .ndjson, .xlsx, .txt)"
            DFx_Sync
    END SELECT
END FUNCTION

' Writes a file by its ending: those of DF_Load&, .html, .md or .sql (into a table named
' after the file).
SUB DF_Save (df AS LONG, fileName AS STRING)
    DIM s AS STRING, e AS STRING, nm AS STRING
    e = DFx_Ending$(fileName)
    SELECT CASE e
        CASE "csv": DF_SaveCSV df, fileName: EXIT SUB
        CASE "tsv", "tab": DF_SaveCSV df, fileName, "tab": EXIT SUB
        CASE "json", "jsonl", "ndjson": DF_SaveJSON df, fileName: EXIT SUB
        CASE "xlsx": DF_SaveXLSX df, fileName: EXIT SUB
        CASE "html", "htm", "sql"
            nm = MID$(fileName, DFx_NameStart&(fileName))
            nm = LEFT$(nm, LEN(nm) - LEN(e) - 1)
            IF nm = "" THEN nm = "data"
            IF e = "sql" THEN s = DF_ToSQL$(df, nm) ELSE s = DF_ToHTML$(df, nm)
        CASE "md": s = DF_ToMarkdown$(df)
        CASE "txt": s = DF_ToFixed$(df)
        CASE ELSE
            DFx_Say "cannot tell how to write " + fileName + " (.csv, .tsv, .json, .jsonl, .ndjson, .xlsx, .txt, .html, .md, .sql)"
            DFx_Sync
            EXIT SUB
    END SELECT
    IF LastError$ = "" THEN DFx_WriteFile fileName, s
END SUB

' ---------------------------------------------------------------- large CSV files in parts

' Opens a CSV file that is too large to load at once; DF_ReadPart& then gives a frame of the
' next rows. The arguments are those of DF_ReadCSV&; the columns of textCols$ are text in every
' part, also where a part holds only numbers ("zip, phone").
'   r = DF_OpenCSV&("big.csv")
'   part = DF_ReadPart&(r, 50000)
'   DO WHILE part
'       ...: DF_Free part
'       part = DF_ReadPart&(r, 50000)
'   LOOP
'   DF_CloseCSV r
FUNCTION DF_OpenCSV& (fileName AS STRING, OPTIONAL delimiter AS STRING = "", OPTIONAL header AS LONG = -1, OPTIONAL textCols AS STRING = "")
    DIM d AS STRING, k AS LONG, i AS LONG
    d = DFx_Delimiter$(DFx_Clean$(delimiter))
    IF d <> "" THEN
        IF _FILEEXISTS(fileName) = 0 THEN
            DFx_Say "cannot read " + fileName + ": there is no such file"
        ELSE
            FOR i = 1 TO DFx_RdCount
                IF DFx_RdLive(i) = 0 THEN k = i: EXIT FOR
            NEXT
            IF k = 0 THEN
                DFx_RdCount = DFx_RdCount + 1
                k = DFx_RdCount
                REDIM _PRESERVE DFx_RdLive(0 TO k) AS LONG
                REDIM _PRESERVE DFx_RdFile(0 TO k) AS STRING
                REDIM _PRESERVE DFx_RdDelim(0 TO k) AS STRING
                REDIM _PRESERVE DFx_RdHead(0 TO k) AS STRING
                REDIM _PRESERVE DFx_RdHeader(0 TO k) AS LONG
                REDIM _PRESERVE DFx_RdAt(0 TO k) AS _INTEGER64
                REDIM _PRESERVE DFx_RdRow(0 TO k) AS LONG
                REDIM _PRESERVE DFx_RdText(0 TO k) AS STRING
                REDIM _PRESERVE DFx_RdWant(0 TO k) AS STRING
            END IF
            DFx_RdLive(k) = -1
            DFx_RdFile(k) = fileName
            DFx_RdDelim(k) = d
            DFx_RdHead(k) = ""
            DFx_RdHeader(k) = header
            DFx_RdAt(k) = 1
            DFx_RdRow(k) = 0
            DFx_RdText(k) = ""
            DFx_RdWant(k) = DFx_Clean$(textCols)
        END IF
    END IF
    DF_OpenCSV& = DFx_H&(k)
END FUNCTION

' The next rows of the file, at most maxRows, or 0 at the end. The rows keep counting from
' part to part, and a column that was text in one part stays text in the later ones.
FUNCTION DF_ReadPart& (reader AS LONG, OPTIONAL maxRows AS LONG = 10000)
    DIM h AS LONG
    IF DFx_RdOk&(reader) THEN
        IF maxRows < 1 THEN DFx_Say "a part has at least 1 row, not " + DFx_I$(maxRows) ELSE h = DFx_NextPart&(reader, maxRows)
    END IF
    DF_ReadPart& = DFx_H&(h)
END FUNCTION

SUB DF_CloseCSV (reader AS LONG)
    IF DFx_RdOk&(reader) THEN
        DFx_RdLive(reader) = 0
        DFx_RdHead(reader) = ""
        DFx_RdText(reader) = ""
    END IF
    DFx_Sync
END SUB

' ---------------------------------------------------------------- inside

' Where the name begins in a path.
FUNCTION DFx_NameStart& (fileName AS STRING)
    DIM i AS LONG
    FOR i = LEN(fileName) TO 1 STEP -1
        IF INSTR("/\:", MID$(fileName, i, 1)) THEN EXIT FOR
    NEXT
    DFx_NameStart& = i + 1
END FUNCTION

' "csv" for "C:\data\Sales.CSV".
FUNCTION DFx_Ending$ (fileName AS STRING)
    DIM s AS STRING
    s = MID$(fileName, DFx_NameStart&(fileName))
    IF INSTR(s, ".") THEN DFx_Ending$ = LCASE$(MID$(s, _INSTRREV(s, ".") + 1))
END FUNCTION

' A mistake in the JSON text at DFx_JAt, by its number; the byte ] or } when a comma or that
' was expected.
SUB DFx_JBad (mistake AS LONG)
    DIM i AS LONG, k AS LONG, t AS STRING
    k = 1
    FOR i = 1 TO DFx_JAt - 1
        IF i <= DFx_JN THEN IF DFx_B(i) = 10 THEN k = k + 1
    NEXT
    SELECT CASE mistake
        CASE 1: t = "a string is not closed"
        CASE 2: t = "a string has a line break or control character in it"
        CASE 3: t = "\u takes four hexadecimal digits"
        CASE 4: t = "a string has a wrong escape (\)"
        CASE 5: t = "a number is not written as JSON writes it"
        CASE 6: t = "a value was expected"
        CASE 7: t = "nested more than 100 deep"
        CASE 8: t = "the text ends where a value was expected"
        CASE 9: t = "a name between double quotes was expected"
        CASE 10: t = "a colon was expected behind a name"
        CASE 11: t = "there is more text behind the value"
        CASE 12: t = "a list of rows holds objects or lists, not both"
        CASE 13: t = "an object was expected on every line"
        CASE 14: t = "a list of rows or an object was expected"
        CASE ELSE: t = "a comma or " + CHR$(mistake) + " was expected"
    END SELECT
    DFx_Say DFx_JWhere + "JSON line " + DFx_I$(k) + ": " + t
END SUB

' (The procedures below run for every value. One that hands a STRING, a literal or a variable
' made by DIM to another runs many times slower: so mistakes are numbers, and what is handed
' on is STATIC or shared.)

' Moves over white space; the byte that is next, or 0 at the end.
FUNCTION DFx_JNext& ()
    DO WHILE DFx_JAt <= DFx_JN
        SELECT CASE DFx_B(DFx_JAt)
            CASE 32, 10, 13, 9: DFx_JAt = DFx_JAt + 1
            CASE ELSE: DFx_JNext& = DFx_B(DFx_JAt): EXIT FUNCTION
        END SELECT
    LOOP
END FUNCTION

' Moves over the string that begins at DFx_JAt: 0 with an error, 1 as it stands (its bytes
' are DFx_JFrom to DFx_JTo), 2 with escapes in it.
FUNCTION DFx_JString& ()
    DIM c AS LONG, i AS LONG, kind AS LONG, k AS LONG
    kind = 1
    i = DFx_JAt + 1
    DFx_JFrom = i
    DO
        IF i > DFx_JN THEN DFx_JMistake = 1: EXIT FUNCTION
        c = DFx_B(i)
        IF c = 34 THEN EXIT DO
        IF c < 32 THEN DFx_JAt = i: DFx_JMistake = 2: EXIT FUNCTION
        IF c = 92 THEN
            kind = 2
            i = i + 1
            IF i <= DFx_JN THEN c = DFx_B(i) ELSE c = 0
            SELECT CASE c
                CASE 34, 92, 47, 98, 102, 110, 114, 116
                CASE 117
                    FOR k = 1 TO 4
                        i = i + 1
                        IF i <= DFx_JN THEN c = DFx_B(i) ELSE c = 0
                        SELECT CASE c
                            CASE 48 TO 57, 65 TO 70, 97 TO 102
                            CASE ELSE: DFx_JMistake = 3: EXIT FUNCTION
                        END SELECT
                    NEXT
                CASE ELSE: DFx_JMistake = 4: EXIT FUNCTION
            END SELECT
        END IF
        i = i + 1
    LOOP
    DFx_JTo = i - 1
    DFx_JAt = i + 1
    DFx_JString& = kind
END FUNCTION

' The text of the string DFx_JString& has found (kind is its result).
FUNCTION DFx_JText$ (kind AS LONG)
    DIM t AS STRING, p AS LONG, q AS LONG, buf AS STRING, u AS LONG, v AS LONG, n AS LONG
    n = DFx_JTo - DFx_JFrom + 1
    IF n < 1 THEN EXIT FUNCTION
    t = DFx_ByteText$(DFx_JFrom, DFx_JTo)
    IF kind = 1 THEN DFx_JText$ = t: EXIT FUNCTION
    p = 1
    DO
        q = INSTR(p, t, "\")
        IF q = 0 THEN EXIT DO
        buf = buf + MID$(t, p, q - p)
        p = q + 2
        SELECT CASE ASC(t, q + 1)
            CASE 98: buf = buf + CHR$(8)
            CASE 102: buf = buf + CHR$(12)
            CASE 110: buf = buf + CHR$(10)
            CASE 114: buf = buf + CHR$(13)
            CASE 116: buf = buf + CHR$(9)
            CASE 117
                u = VAL("&H" + MID$(t, p, 4) + "&")
                p = p + 4
                IF u >= &HD800& AND u <= &HDBFF& THEN
                    ' the two halves of a letter beyond 65535
                    v = 0
                    IF MID$(t, p, 2) = "\u" THEN v = VAL("&H" + MID$(t, p + 2, 4) + "&")
                    IF v >= &HDC00& AND v <= &HDFFF& THEN
                        u = 65536 + (u - &HD800&) * 1024 + v - &HDC00&
                        p = p + 6
                    ELSE
                        u = &HFFFD&
                    END IF
                ELSEIF u >= &HDC00& AND u <= &HDFFF& THEN
                    u = &HFFFD&
                END IF
                buf = buf + Utf8_Chr$(u)
            CASE ELSE: buf = buf + MID$(t, q + 1, 1)
        END SELECT
    LOOP
    DFx_JText$ = buf + MID$(t, p)
END FUNCTION

' Moves over the number that begins at DFx_JAt, by the rules of JSON; 0 with an error.
FUNCTION DFx_JNumber& ()
    DIM i AS LONG, k AS LONG, part AS LONG
    i = DFx_JAt
    DFx_JFrom = i
    IF DFx_B(i) = 45 THEN i = i + 1
    FOR part = 1 TO 3
        IF part = 2 THEN
            IF DFx_B(i) <> 46 THEN _CONTINUE
            i = i + 1
        ELSEIF part = 3 THEN
            IF DFx_B(i) <> 101 AND DFx_B(i) <> 69 THEN EXIT FOR
            i = i + 1
            IF DFx_B(i) = 43 OR DFx_B(i) = 45 THEN i = i + 1
        END IF
        k = i
        DO WHILE DFx_B(i) >= 48 AND DFx_B(i) <= 57: i = i + 1: LOOP
        IF i = k OR (part = 1 AND i > k + 1 AND DFx_B(k) = 48) THEN DFx_JMistake = 5: EXIT FUNCTION
    NEXT
    DFx_JTo = i - 1
    DFx_JAt = i
    DFx_JNumber& = -1
END FUNCTION

' -1 when true (what = 116), null (110) or false (102) is at DFx_JAt, which moves behind it.
FUNCTION DFx_JWord& (what AS LONG)
    DIM i AS LONG, ok AS LONG
    i = DFx_JAt
    IF i + 3 <= DFx_JN THEN
        SELECT CASE what
            CASE 116: ok = (DFx_B(i + 1) = 114 AND DFx_B(i + 2) = 117 AND DFx_B(i + 3) = 101)
            CASE 110: ok = (DFx_B(i + 1) = 117 AND DFx_B(i + 2) = 108 AND DFx_B(i + 3) = 108)
            CASE 102
                i = i + 1
                IF i + 3 <= DFx_JN THEN ok = (DFx_B(i) = 97 AND DFx_B(i + 1) = 108 AND DFx_B(i + 2) = 115 AND DFx_B(i + 3) = 101)
        END SELECT
    END IF
    IF ok THEN DFx_JAt = i + 4
    DFx_JWord& = ok
END FUNCTION

' Moves over a value that is no list or object: 1 number, 2 or 3 string (3 with escapes),
' 4 true, 5 false, 6 null; 9 when a list or object begins, and 0 with an error.
FUNCTION DFx_JPlain& ()
    DIM k AS LONG
    STATIC c AS LONG
    c = DFx_JNext&
    SELECT CASE c
        CASE 34
            k = DFx_JString&
            IF k THEN k = k + 1
        CASE 45, 48 TO 57: IF DFx_JNumber& THEN k = 1
        CASE 116: IF DFx_JWord&(c) THEN k = 4
        CASE 102: IF DFx_JWord&(c) THEN k = 5
        CASE 110: IF DFx_JWord&(c) THEN k = 6
        CASE 91, 123: k = 9
        CASE 0: DFx_JMistake = 8
    END SELECT
    IF k = 0 AND DFx_JMistake = 0 THEN DFx_JMistake = 6
    DFx_JPlain& = k
END FUNCTION

' Moves over any value and checks it: 1 to 6 as DFx_JPlain&, 7 list, 8 object; 0 with an
' error. DFx_JCount is the length of a list; depth says how deep the value is itself.
FUNCTION DFx_JValue& (depth AS LONG)
    DIM k AS LONG, open AS LONG, more AS LONG
    STATIC last AS LONG
    ' the lists and objects that are open: the byte that ends each, where it began, its length
    DO
        k = DFx_JPlain&
        IF k = 0 THEN EXIT FUNCTION
        more = 0
        IF k = 9 THEN
            IF depth + open >= 100 THEN DFx_JMistake = 7: EXIT FUNCTION
            open = open + 1
            last = DFx_B(DFx_JAt) + 2
            DFx_JEnd(open) = last
            DFx_JBegin(open) = DFx_JAt
            DFx_JLength(open) = 0
            DFx_JAt = DFx_JAt + 1
            IF DFx_JNext& = last THEN DFx_JAt = DFx_JAt + 1 ELSE more = 1
        END IF
        DO WHILE open > 0 AND more <> 1
            IF k = 9 THEN
                ' the last one is complete
                DFx_JFrom = DFx_JBegin(open)
                DFx_JTo = DFx_JAt - 1
                DFx_JCount = DFx_JLength(open)
                k = 7 - (DFx_JEnd(open) = 125)
                open = open - 1
            ELSE
                DFx_JLength(open) = DFx_JLength(open) + 1
                last = DFx_JEnd(open)
                more = DFx_JMore&(last)
                IF more = 0 THEN EXIT FUNCTION
                IF more = 2 THEN k = 9
            END IF
        LOOP
        IF open = 0 THEN EXIT DO
        IF DFx_JEnd(open) = 125 THEN IF DFx_JName& = 0 THEN EXIT FUNCTION
    LOOP
    DFx_JValue& = k
END FUNCTION

' Moves over a name and its colon: 1, 2 (with escapes) or 0 with an error. DFx_JNameA and
' DFx_JNameZ are its bytes.
FUNCTION DFx_JName& ()
    DIM k AS LONG
    IF DFx_JNext& <> 34 THEN DFx_JMistake = 9: EXIT FUNCTION
    k = DFx_JString&
    IF k = 0 THEN EXIT FUNCTION
    DFx_JNameA = DFx_JFrom
    DFx_JNameZ = DFx_JTo
    IF DFx_JNext& <> 58 THEN DFx_JMistake = 10: EXIT FUNCTION
    DFx_JAt = DFx_JAt + 1
    DFx_JName& = k
END FUNCTION

' Behind a value of a list or object: 1 a comma, 2 the end (the byte last), 0 with an error.
FUNCTION DFx_JMore& (last AS LONG)
    DIM c AS LONG
    c = DFx_JNext&
    IF c = 44 THEN
        DFx_JMore& = 1
    ELSEIF c = last THEN
        DFx_JMore& = 2
    ELSE
        DFx_JMistake = last
        EXIT FUNCTION
    END IF
    DFx_JAt = DFx_JAt + 1
END FUNCTION

' Remembers the value at DFx_JAt as the cell of a row and column; 0 with an error, and 1 when
' it is a text or a long number, which DFx_JTextCell& has to do.
FUNCTION DFx_JCell& (row AS LONG, col AS LONG, depth AS LONG)
    DIM k AS LONG, n AS LONG
    k = DFx_JValue&(depth)
    DFx_JFound = k
    IF k = 0 THEN EXIT FUNCTION
    n = DFx_JCells
    DFx_JRow(n) = row
    DFx_JCol(n) = col
    DFx_JKind(n) = k
    DFx_JCell& = 1
    ' (null is a cell too: a name that comes twice has its last value)
    IF k = 1 THEN
        IF DFx_JTo - DFx_JFrom >= 15 THEN EXIT FUNCTION
        IF DFx_ReadNumber&(DFx_JFrom, DFx_JTo) = 0 THEN EXIT FUNCTION
        DFx_JNum(n) = DFx_NumX
    ELSEIF k <> 4 AND k <> 5 AND k <> 6 THEN
        EXIT FUNCTION
    END IF
    DFx_JCells = n + 1
    DFx_JCell& = -1
END FUNCTION

' The rest of DFx_JCell& for a text and a long number.
FUNCTION DFx_JTextCell& ()
    DIM n AS LONG, id AS LONG
    n = DFx_JCells
    IF DFx_JFound <> 1 AND DFx_JFound <> 3 THEN
        id = DFx_Known&(DFx_JFrom, DFx_JTo)
        IF id < 0 THEN id = DFx_Met&(DFx_JFrom, DFx_JTo)
    END IF
    IF id THEN
        DFx_SRefs(id) = DFx_SRefs(id) + 1
        DFx_JNum(n) = id
        DFx_JKind(n) = 2
    ELSE
        DFx_JNewText
    END IF
    DFx_JCells = n + 1
    DFx_JTextCell& = -1
END FUNCTION

' DFx_JTextCell& for a new text, one with escapes and a number with many digits.
SUB DFx_JNewText ()
    DIM n AS LONG, v AS DOUBLE, t AS STRING
    IF DFx_JFound = 3 THEN t = DFx_JText$(2) ELSE t = DFx_JText$(1)
    IF DFx_JFound = 1 THEN
        IF DFx_ReadNumber&(DFx_JFrom, DFx_JTo) THEN v = DFx_NumX ELSE n = DFx_Parse&(t, 1, LEN(t), v)
        IF DFx_LosesDigits&(t, v) = 0 THEN DFx_JNum(DFx_JCells) = v: EXIT SUB
    END IF
    DFx_JNum(DFx_JCells) = DFx_Id&(t)
    DFx_JKind(DFx_JCells) = 2
END SUB

' -1 when the name DFx_JName& has found is, byte for byte, that of the column likely.
FUNCTION DFx_JSame& (likely AS LONG)
    DIM i AS LONG, p AS LONG
    IF likely >= DFx_JCols THEN EXIT FUNCTION
    p = DFx_JColA(likely)
    IF DFx_JColZ(likely) - p <> DFx_JNameZ - DFx_JNameA THEN EXIT FUNCTION
    FOR i = DFx_JNameA TO DFx_JNameZ
        IF DFx_B(i) <> DFx_B(p) THEN EXIT FUNCTION
        p = p + 1
    NEXT
    DFx_JSame& = -1
END FUNCTION

' The number of the column with that name, maybe a new one; kind is the result of DFx_JName&.
FUNCTION DFx_JColumn& (kind AS LONG)
    DIM nm AS STRING, id AS LONG, n AS LONG
    DFx_JFrom = DFx_JNameA
    DFx_JTo = DFx_JNameZ
    nm = DFx_JText$(kind)
    IF nm = "" THEN nm = "Unnamed"
    id = DFx_Id&(nm)
    IF id > UBOUND(DFx_JColOf) THEN REDIM _PRESERVE DFx_JColOf(0 TO id * 2) AS LONG
    IF DFx_JColOf(id) THEN
        DFx_Unuse id
        DFx_JColumn& = DFx_JColOf(id) - 1
        EXIT FUNCTION
    END IF
    n = DFx_JCols
    IF n > UBOUND(DFx_JColId) THEN
        REDIM _PRESERVE DFx_JColId(0 TO n * 2) AS LONG
        REDIM _PRESERVE DFx_JColA(0 TO n * 2) AS LONG
        REDIM _PRESERVE DFx_JColZ(0 TO n * 2) AS LONG
    END IF
    DFx_JColId(n) = id
    DFx_JColA(n) = DFx_JNameA
    DFx_JColZ(n) = DFx_JNameZ
    ' (no name is as long as this when escapes are in it)
    IF kind = 2 THEN DFx_JColZ(n) = DFx_JNameA - 2
    DFx_JCols = n + 1
    DFx_JColOf(id) = n + 1
    DFx_JColumn& = n
END FUNCTION

' Reads the object at DFx_JAt as a row; 0 with an error.
FUNCTION DFx_JObject& (row AS LONG, depth AS LONG)
    DIM k AS LONG
    STATIC c AS LONG, deep AS LONG, last AS LONG
    c = 0
    deep = depth + 1
    last = 125
    DFx_JAt = DFx_JAt + 1
    IF DFx_JNext& = 125 THEN DFx_JAt = DFx_JAt + 1: DFx_JObject& = -1: EXIT FUNCTION
    DO
        k = DFx_JName&
        IF k = 0 THEN EXIT FUNCTION
        ' (mostly the columns come in the same order in every row)
        IF k = 2 OR DFx_JSame&(c) = 0 THEN c = DFx_JColumn&(k)
        k = DFx_JCell&(row, c, deep)
        IF k = 1 THEN k = DFx_JTextCell&
        IF k = 0 THEN EXIT FUNCTION
        c = c + 1
        k = DFx_JMore&(last)
        IF k = 0 THEN EXIT FUNCTION
    LOOP WHILE k = 1
    DFx_JObject& = -1
END FUNCTION

' Reads the list at DFx_JAt, down the column col (col >= 0) or as the row row; 0 with an error.
FUNCTION DFx_JList& (row AS LONG, col AS LONG, depth AS LONG)
    DIM k AS LONG, n AS LONG
    STATIC r AS LONG, c AS LONG, deep AS LONG, last AS LONG
    deep = depth + 1
    last = 93
    DFx_JAt = DFx_JAt + 1
    IF DFx_JNext& = 93 THEN DFx_JAt = DFx_JAt + 1: DFx_JList& = -1: EXIT FUNCTION
    DO
        IF col >= 0 THEN r = n: c = col ELSE r = row: c = n
        k = DFx_JCell&(r, c, deep)
        IF k = 1 THEN k = DFx_JTextCell&
        IF k = 0 THEN EXIT FUNCTION
        n = n + 1
        k = DFx_JMore&(last)
        IF k = 0 THEN EXIT FUNCTION
    LOOP WHILE k = 1
    IF col < 0 AND n > DFx_JWide THEN DFx_JWide = n
    DFx_JList& = -1
END FUNCTION

' Moves DFx_JAt to the value that path names; the text was checked before. 0 with an error.
FUNCTION DFx_JPath& (path AS STRING)
    DIM p AS LONG, q AS LONG, part AS STRING, c AS LONG, k AS LONG, i AS LONG, want AS LONG, found AS LONG
    p = 1
    DO WHILE p <= LEN(path)
        q = INSTR(p, path, ".")
        IF q = 0 THEN q = LEN(path) + 1
        part = MID$(path, p, q - p)
        p = q + 1
        c = DFx_JNext&
        found = 0
        IF c = 123 OR c = 91 THEN
            want = -1
            IF c = 91 AND LEN(part) > 0 AND LEN(part) < 10 THEN IF part = DFx_I$(VAL(part)) THEN want = VAL(part)
            DFx_JAt = DFx_JAt + 1
            i = 0
            IF DFx_JNext& <> c + 2 THEN
                DO
                    IF c = 123 THEN
                        k = DFx_JName&
                        DFx_JFrom = DFx_JNameA
                        DFx_JTo = DFx_JNameZ
                        found = (DFx_JText$(k) = part)
                    ELSE
                        found = (i = want)
                    END IF
                    IF found THEN EXIT DO
                    k = DFx_JValue&(0)
                    i = i + 1
                LOOP WHILE DFx_JMore&(c + 2) = 1
            END IF
        END IF
        IF found = 0 THEN DFx_Say DFx_JWhere + "the JSON text has no '" + part + "' (looking for " + path + ")": EXIT FUNCTION
    LOOP
    c = DFx_JNext&
    IF c <> 123 AND c <> 91 THEN DFx_Say DFx_JWhere + "'" + path + "' is neither a list nor an object in the JSON text": EXIT FUNCTION
    DFx_JPath& = -1
END FUNCTION

' At most so many values are in the text.
FUNCTION DFx_JValues& ()
    DIM i AS LONG, n AS LONG
    n = 1
    FOR i = 1 TO DFx_JN
        SELECT CASE DFx_B(i)
            CASE 44, 93, 125: n = n + 1
        END SELECT
    NEXT
    DFx_JValues& = n
END FUNCTION

' DF_ParseJSON&; where$ goes before an error.
FUNCTION DFx_ReadJson& (s AS STRING, path AS STRING, where AS STRING)
    DIM h AS LONG, ok AS LONG, i AS LONG, n AS LONG
    IF Utf8_IsValid&(s) = 0 THEN DFx_Say where + "the JSON text is not UTF-8": EXIT FUNCTION
    DFx_Bytes s
    DFx_JN = LEN(s)
    DFx_JAt = 1
    DFx_JWhere = where
    IF LEFT$(s, 3) = CHR$(&HEF) + CHR$(&HBB) + CHR$(&HBF) THEN DFx_JAt = 4
    DFx_JCells = 0: DFx_JCols = 0: DFx_JRows = 0: DFx_JWide = 0
    ' (behind every value is a comma or the end of a list or object)
    n = DFx_JValues&
    REDIM DFx_JRow(0 TO n) AS LONG
    REDIM DFx_JCol(0 TO n) AS LONG
    REDIM DFx_JKind(0 TO n) AS _UNSIGNED _BYTE
    REDIM DFx_JNum(0 TO n) AS DOUBLE
    REDIM DFx_JColId(0 TO 63) AS LONG
    REDIM DFx_JColA(0 TO 63) AS LONG
    REDIM DFx_JColZ(0 TO 63) AS LONG
    REDIM DFx_JColOf(0 TO 1023) AS LONG
    DFx_JMistake = 0
    ok = DFx_JTable&(path)
    IF DFx_JMistake THEN DFx_JBad DFx_JMistake
    IF ok THEN h = DFx_JFrame&
    FOR i = 0 TO DFx_JCells - 1
        IF DFx_JKind(i) = 2 THEN DFx_Unuse CLNG(DFx_JNum(i))
    NEXT
    FOR i = 0 TO DFx_JCols - 1: DFx_Unuse DFx_JColId(i): NEXT
    REDIM DFx_JRow(0 TO 0) AS LONG
    REDIM DFx_JCol(0 TO 0) AS LONG
    REDIM DFx_JKind(0 TO 0) AS _UNSIGNED _BYTE
    REDIM DFx_JNum(0 TO 0) AS DOUBLE
    REDIM DFx_JColId(0 TO 0) AS LONG
    REDIM DFx_JColA(0 TO 0) AS LONG
    REDIM DFx_JColZ(0 TO 0) AS LONG
    REDIM DFx_JColOf(0 TO 0) AS LONG
    DFx_NoBytes
    DFx_ReadJson& = h
END FUNCTION

' Reads the rows of the text into cells; 0 with an error.
FUNCTION DFx_JTable& (path AS STRING)
    DIM c AS LONG, k AS LONG, first AS LONG, n AS LONG, same AS LONG, nm AS STRING
    STATIC one AS LONG, last AS LONG
    one = 1
    last = 93
    IF path <> "" THEN
        first = DFx_JAt
        IF DFx_JValue&(0) = 0 THEN EXIT FUNCTION
        IF DFx_JNext& THEN DFx_JMistake = 11: EXIT FUNCTION
        DFx_JAt = first
        IF DFx_JPath&(path) = 0 THEN EXIT FUNCTION
        ' (only that value counts from here on)
        first = DFx_JAt
        k = DFx_JValue&(0)
        DFx_JN = DFx_JAt - 1
        DFx_JAt = first
    END IF
    c = DFx_JNext&
    SELECT CASE c
        CASE 0: DFx_Say DFx_JWhere + "the JSON text is empty": EXIT FUNCTION
        CASE 91
            DFx_JAt = DFx_JAt + 1
            IF DFx_JNext& = 93 THEN
                DFx_JAt = DFx_JAt + 1
            ELSE
                DO
                    c = DFx_JNext&
                    SELECT CASE c
                        CASE 123: k = DFx_JObject&(DFx_JRows, one)
                        CASE 91: k = DFx_JList&(DFx_JRows, -1, 1)
                        CASE ELSE
                            c = 1
                            DFx_JWide = 1
                            k = DFx_JCell&(DFx_JRows, 0, 1)
                            IF k = 1 THEN k = DFx_JTextCell&
                    END SELECT
                    IF k = 0 THEN EXIT FUNCTION
                    IF n = 0 THEN n = c
                    IF n <> c THEN DFx_JMistake = 12: EXIT FUNCTION
                    DFx_JRows = DFx_JRows + 1
                    k = DFx_JMore&(last)
                    IF k = 0 THEN EXIT FUNCTION
                LOOP WHILE k = 1
                IF n <> 123 THEN
                    IF DFx_JWide > 100000 THEN DFx_Say DFx_JWhere + "a row of the JSON text has more than 100000 values": EXIT FUNCTION
                    IF DFx_JWide > UBOUND(DFx_JColId) THEN REDIM DFx_JColId(0 TO DFx_JWide) AS LONG
                    FOR k = 0 TO DFx_JWide - 1
                        IF n = 1 THEN nm = "value" ELSE nm = "col" + DFx_I$(k)
                        DFx_JColId(k) = DFx_Id&(nm)
                    NEXT
                    DFx_JCols = DFx_JWide
                END IF
            END IF
        CASE 123
            ' one object of lists that are equally long is a frame by columns
            first = DFx_JAt
            DFx_JAt = DFx_JAt + 1
            n = -1
            IF DFx_JNext& <> 125 THEN
                same = -1
                DO
                    IF DFx_JName& = 0 THEN EXIT FUNCTION
                    k = DFx_JValue&(1)
                    IF k = 0 THEN EXIT FUNCTION
                    IF n < 0 THEN n = DFx_JCount
                    IF k <> 7 OR DFx_JCount <> n THEN same = 0
                    k = DFx_JMore&(125)
                    IF k = 0 THEN EXIT FUNCTION
                LOOP WHILE k = 1
                IF same THEN same = (DFx_JNext& = 0)
            END IF
            DFx_JAt = first
            IF same THEN
                DFx_JAt = DFx_JAt + 1
                DO
                    k = DFx_JName&
                    k = DFx_JColumn&(k)
                    c = DFx_JNext&
                    IF DFx_JList&(0, k, 1) = 0 THEN EXIT FUNCTION
                LOOP WHILE DFx_JMore&(125) = 1
                DFx_JRows = n
            ELSE
                DO
                    IF DFx_JNext& <> 123 THEN DFx_JMistake = 13: EXIT FUNCTION
                    IF DFx_JObject&(DFx_JRows, 0) = 0 THEN EXIT FUNCTION
                    DFx_JRows = DFx_JRows + 1
                LOOP WHILE DFx_JNext&
            END IF
        CASE ELSE
            IF DFx_JValue&(0) THEN DFx_JMistake = 14
            EXIT FUNCTION
    END SELECT
    IF DFx_JNext& THEN DFx_JMistake = 11: EXIT FUNCTION
    DFx_JTable& = -1
END FUNCTION

' The cells as a frame.
FUNCTION DFx_JFrame& ()
    DIM h AS LONG, j AS LONG, i AS LONG, x AS DOUBLE, id AS LONG, old AS LONG, m AS _MEM, k AS LONG, r AS LONG
    DIM yes AS LONG, no AS LONG, nm AS STRING
    IF CDBL(DFx_JRows) * DFx_JCols > 10000000 AND CDBL(DFx_JRows) * DFx_JCols > 20# * DFx_JCells THEN
        DFx_Say DFx_JWhere + "the rows of the JSON text have too many different names (" + DFx_I$(DFx_JCols) + ")"
        EXIT FUNCTION
    END IF
    h = DFx_NewFrame&(DFx_JRows)
    DIM isText(0 TO DFx_JCols) AS LONG, col(0 TO DFx_JCols) AS LONG
    FOR i = 0 TO DFx_JCells - 1
        IF DFx_JKind(i) = 2 THEN isText(DFx_JCol(i)) = -1
    NEXT
    FOR j = 0 TO DFx_JCols - 1
        IF isText(j) THEN k = 2 ELSE k = 1
        col(j) = DFx_Empty&(k, DFx_JRows)
    NEXT
    yes = DFx_Id&("true")
    no = DFx_Id&("false")
    FOR i = 0 TO DFx_JCells - 1
        j = DFx_JCol(i)
        r = DFx_JRow(i)
        k = DFx_JKind(i)
        m = DFx_CData(col(j))
        IF isText(j) THEN
            SELECT CASE k
                CASE 1: id = DFx_Id&(DFx_Csv$(DFx_JNum(i)))
                CASE 2: id = DFx_JNum(i): IF LEN(DFx_S(id)) THEN DFx_SRefs(id) = DFx_SRefs(id) + 1 ELSE id = 0
                CASE 4: id = yes: DFx_SRefs(id) = DFx_SRefs(id) + 1
                CASE 5: id = no: DFx_SRefs(id) = DFx_SRefs(id) + 1
                CASE 6: id = 0
            END SELECT
            old = _MEMGET(m, m.OFFSET + r * 4, LONG)
            _MEMPUT m, m.OFFSET + r * 4, id
            DFx_Unuse old
        ELSE
            SELECT CASE k
                CASE 1: x = DFx_JNum(i)
                CASE 4: x = 1
                CASE 5: x = 0
                CASE 6: x = DFx_NaN#
            END SELECT
            _MEMPUT m, m.OFFSET + r * 8, x
        END IF
    NEXT
    DFx_Unuse yes
    DFx_Unuse no
    FOR j = 0 TO DFx_JCols - 1
        nm = DFx_S(DFx_JColId(j))
        DFx_AddCol h, nm, col(j)
    NEXT
    DFx_JFrame& = DFx_Checked&(h)
END FUNCTION

' s as a JSON string.
FUNCTION DFx_JQuoted$ (s AS STRING)
    DIM i AS LONG, c AS LONG, buf AS STRING, start AS LONG, t AS STRING
    start = 1
    FOR i = 1 TO LEN(s)
        c = ASC(s, i)
        IF c < 32 OR c = 34 OR c = 92 THEN
            SELECT CASE c
                CASE 34: t = "\" + CHR$(34)
                CASE 92: t = "\\"
                CASE 8: t = "\b"
                CASE 9: t = "\t"
                CASE 10: t = "\n"
                CASE 12: t = "\f"
                CASE 13: t = "\r"
                CASE ELSE: t = "\u00" + RIGHT$("0" + LCASE$(HEX$(c)), 2)
            END SELECT
            buf = buf + MID$(s, start, i - start) + t
            start = i + 1
        END IF
    NEXT
    IF start = 1 THEN DFx_JQuoted$ = CHR$(34) + s + CHR$(34) ELSE DFx_JQuoted$ = CHR$(34) + buf + MID$(s, start) + CHR$(34)
END FUNCTION

' Puts the rows first to last of the n columns c() behind the text in DFx_B(): before(j) goes
' before column j, before(n) behind each row. way: 1 JSON, 2 SQL, 3 MySQL, 4 HTML, 5 Markdown.
SUB DFx_PutRows (c() AS LONG, n AS LONG, first AS LONG, last AS LONG, before() AS STRING, way AS LONG)
    DIM r AS LONG, j AS LONG, i AS LONG, v AS DOUBLE, id AS LONG, a AS LONG, at AS LONG, k AS LONG, wrap AS LONG
    DIM none AS STRING, special(0 TO 255) AS LONG
    DFx_Pieces before(), n
    ' texts with one of these bytes go through DFx_Dressed$
    SELECT CASE way
        CASE 1
            FOR i = 0 TO 31: special(i) = 1: NEXT
            special(34) = 1: special(92) = 1
            wrap = 34
            none = "null"
        CASE 2, 3
            special(0) = 1: special(39) = 1
            IF way = 3 THEN special(92) = 1
            wrap = 39
            none = "NULL"
        CASE 4
            FOR i = 0 TO 31: special(i) = 1: NEXT
            special(34) = 1: special(38) = 1: special(60) = 1: special(62) = 1
        CASE 5: special(10) = 1: special(13) = 1: special(124) = 1
    END SELECT
    FOR r = first TO last
        IF r = first + 1000 THEN DFx_RoomFor 1000, last - first + 1
        FOR j = 0 TO n
            k = DFx_PieceAt(j + 1) - DFx_PieceAt(j) + 90
            IF DFx_BN + k > DFx_BCap THEN DFx_Room k
            DFx_PutPiece j
            IF j = n THEN EXIT FOR
            IF DFx_CKind(c(j)) = 1 THEN
                v = DFx_NumAt#(c(j), r)
                IF v <> v OR (way < 4 AND ABS(v) > 1.7976931348623157D+308) THEN
                    DFx_PutText none
                ELSEIF DFx_PutNumber&(v, -1) = 0 THEN
                    DFx_PutText DFx_Csv$(v)
                END IF
            ELSE
                id = DFx_IdAt&(c(j), r)
                IF id THEN
                    k = LEN(DFx_S(id)) + 2
                    IF DFx_BN + k > DFx_BCap THEN DFx_Room k
                    at = DFx_BN
                    IF wrap THEN DFx_B(DFx_BN) = wrap: DFx_BN = DFx_BN + 1
                    FOR i = 1 TO k - 2
                        a = ASC(DFx_S(id), i)
                        IF special(a) THEN EXIT FOR
                        DFx_B(DFx_BN) = a
                        DFx_BN = DFx_BN + 1
                    NEXT
                    IF i <= k - 2 THEN
                        DFx_BN = at
                        DFx_PutText DFx_Dressed$(DFx_S(id), way)
                    ELSEIF wrap THEN
                        DFx_B(DFx_BN) = wrap
                        DFx_BN = DFx_BN + 1
                    END IF
                ELSE
                    DFx_PutText none
                END IF
            END IF
        NEXT
    NEXT
END SUB

' A text as such a cell.
FUNCTION DFx_Dressed$ (s AS STRING, way AS LONG)
    DIM t AS STRING
    SELECT CASE way
        CASE 1: DFx_Dressed$ = DFx_JQuoted$(s)
        CASE 2, 3
            IF INSTR(s, CHR$(0)) THEN DFx_Say "SQL cannot hold a text with the character 0"
            t = s
            IF way = 3 THEN IF INSTR(t, "\") THEN t = DFx_Swapped$(t, "\", "\\")
            IF INSTR(t, "'") THEN t = DFx_Swapped$(t, "'", "''")
            DFx_Dressed$ = "'" + t + "'"
        CASE 4: DFx_Dressed$ = DFx_Xml$(s)
        CASE 5
            t = s
            IF INSTR(t, "|") THEN t = DFx_Swapped$(t, "|", "\|")
            IF INSTR(t, CHR$(13)) THEN t = DFx_Swapped$(t, CHR$(13), "")
            IF INSTR(t, CHR$(10)) THEN t = DFx_Swapped$(t, CHR$(10), "<br>")
            DFx_Dressed$ = t
    END SELECT
END FUNCTION

FUNCTION DFx_WriteJson$ (f AS LONG, way AS LONG)
    DIM j AS LONG, n AS LONG, rows AS LONG, lf AS STRING
    n = DFx_FCols(f)
    rows = DFx_FRows(f)
    lf = CHR$(10)
    DIM c(0 TO n) AS LONG, part(0 TO n) AS STRING, one(0 TO 1) AS LONG, between(0 TO 1) AS STRING
    FOR j = 0 TO n - 1
        c(j) = DFx_Col&(f, j)
        part(j) = DFx_JQuoted$(DFx_ColTitle$(f, j)) + ": "
        IF j > 0 AND way < 3 THEN part(j) = ", " + part(j)
    NEXT
    IF way = 3 THEN
        DFx_PutText "{"
        between(1) = ", "
        FOR j = 0 TO n - 1
            IF j THEN DFx_PutText "," + lf + " "
            DFx_PutText part(j) + "["
            one(0) = c(j)
            DFx_PutRows one(), 1, 0, rows - 1, between(), 1
            ' (without the comma behind the last one)
            IF rows THEN DFx_BN = DFx_BN - 2
            DFx_PutText "]"
        NEXT
        DFx_PutText "}" + lf
    ELSE
        part(0) = "{" + part(0)
        IF way = 1 THEN part(n) = part(n) + "}," + lf + " " ELSE part(n) = part(n) + "}" + lf
        IF way = 1 THEN DFx_PutText "["
        DFx_PutRows c(), n, 0, rows - 1, part(), 1
        IF way = 1 AND rows > 0 THEN DFx_BN = DFx_BN - 3
        IF way = 1 THEN DFx_PutText "]" + lf
    END IF
    DFx_WriteJson$ = DFx_Taken$
END FUNCTION

FUNCTION DFx_WriteHtml$ (f AS LONG, title AS STRING)
    DIM j AS LONG, n AS LONG, q AS STRING, lf AS STRING
    n = DFx_FCols(f)
    DIM c(0 TO n) AS LONG, part(0 TO n) AS STRING
    q = CHR$(34)
    lf = CHR$(10)
    IF title <> "" THEN
        DFx_PutText "<!DOCTYPE html>" + lf + "<html>" + lf + "<head>" + lf + "<meta charset=" + q + "utf-8" + q + ">" + lf
        DFx_PutText "<title>" + DFx_Xml$(title) + "</title>" + lf + "<style>" + lf
        DFx_PutText "body { font-family: sans-serif; margin: 2em; }" + lf + "table { border-collapse: collapse; }" + lf
        DFx_PutText "th, td { border: 1px solid #ccc; padding: 4px 10px; text-align: left; }" + lf + "th { background: #f2f2f2; }" + lf
        DFx_PutText ".num { text-align: right; }" + lf + "</style>" + lf + "</head>" + lf + "<body>" + lf + "<h1>" + DFx_Xml$(title) + "</h1>" + lf
    END IF
    DFx_PutText "<table>" + lf + "<thead>" + lf + "<tr>"
    FOR j = 0 TO DFx_FCols(f) - 1
        IF DFx_CKind(DFx_Col&(f, j)) = 1 THEN DFx_PutText "<th class=" + q + "num" + q + ">" ELSE DFx_PutText "<th>"
        DFx_PutText DFx_Xml$(DFx_ColTitle$(f, j)) + "</th>"
    NEXT
    DFx_PutText "</tr>" + lf + "</thead>" + lf + "<tbody>" + lf
    part(0) = "<tr>"
    FOR j = 0 TO n - 1
        c(j) = DFx_Col&(f, j)
        IF DFx_CKind(c(j)) = 1 THEN part(j) = part(j) + "<td class=" + q + "num" + q + ">" ELSE part(j) = part(j) + "<td>"
        part(j + 1) = "</td>"
    NEXT
    part(n) = part(n) + "</tr>" + lf
    DFx_PutRows c(), n, 0, DFx_FRows(f) - 1, part(), 4
    DFx_PutText "</tbody>" + lf + "</table>" + lf
    IF title <> "" THEN DFx_PutText "</body>" + lf + "</html>" + lf
    DFx_WriteHtml$ = DFx_Taken$
END FUNCTION

FUNCTION DFx_WriteMarkdown$ (f AS LONG)
    DIM j AS LONG, n AS LONG, lf AS STRING
    n = DFx_FCols(f)
    IF n = 0 THEN DFx_Say "the frame has no columns": EXIT FUNCTION
    DIM c(0 TO n) AS LONG, part(0 TO n) AS STRING
    lf = CHR$(10)
    DFx_PutText "|"
    FOR j = 0 TO n - 1: DFx_PutText " " + DFx_Dressed$(DFx_ColTitle$(f, j), 5) + " |": NEXT
    DFx_PutText lf + "|"
    FOR j = 0 TO n - 1
        c(j) = DFx_Col&(f, j)
        part(j) = " | "
        IF DFx_CKind(c(j)) = 1 THEN DFx_PutText " ---: |" ELSE DFx_PutText " --- |"
    NEXT
    DFx_PutText lf
    part(0) = "| "
    part(n) = " |" + lf
    DFx_PutRows c(), n, 0, DFx_FRows(f) - 1, part(), 5
    DFx_WriteMarkdown$ = DFx_Taken$
END FUNCTION

FUNCTION DFx_WriteSql$ (f AS LONG, table AS STRING, my AS LONG)
    DIM r AS LONG, j AS LONG, n AS LONG, last AS LONG, q AS STRING, head AS STRING, way AS LONG, s AS STRING
    IF table = "" THEN DFx_Say "the SQL table needs a name": EXIT FUNCTION
    IF DFx_FCols(f) = 0 THEN DFx_Say "the frame has no columns": EXIT FUNCTION
    IF my THEN q = "`": way = 3 ELSE q = CHR$(34): way = 2
    IF INSTR(table + DFx_AllNames$(f), CHR$(0)) THEN DFx_Say "SQL cannot hold a name with the character 0": EXIT FUNCTION
    n = DFx_FCols(f)
    DIM c(0 TO n) AS LONG, part(0 TO n) AS STRING
    head = "INSERT INTO " + q + DFx_Swapped$(table, q, q + q) + q + " ("
    FOR j = 0 TO n - 1
        c(j) = DFx_Col&(f, j)
        part(j) = ", "
        IF j THEN head = head + ", "
        head = head + q + DFx_Swapped$(DFx_ColTitle$(f, j), q, q + q) + q
    NEXT
    head = head + ") VALUES" + CHR$(10)
    part(0) = "("
    part(n) = ")," + CHR$(10)
    FOR r = 0 TO DFx_FRows(f) - 1 STEP 500
        last = r + 499
        IF last > DFx_FRows(f) - 1 THEN last = DFx_FRows(f) - 1
        DFx_PutText head
        DFx_PutRows c(), n, r, last, part(), way
        ' (a semicolon in the place of the last comma)
        DFx_BN = DFx_BN - 2
        DFx_PutText ";" + CHR$(10)
    NEXT
    s = DFx_Taken$
    IF DFx_Msg = "" THEN DFx_WriteSql$ = s
END FUNCTION

' Reads "8, 20, 10" into wid(); 0 with an error.
FUNCTION DFx_ReadWidths& (widths AS STRING, wid() AS LONG, n AS LONG)
    DIM i AS LONG, v AS DOUBLE
    REDIM item(0 TO 0) AS STRING
    DFx_Split DFx_Clean$(widths), item(), n
    REDIM wid(0 TO n) AS LONG
    FOR i = 0 TO n - 1
        IF DFx_Number&(item(i), v) = 0 THEN v = 0
        IF v < 1 OR v > 100000 OR v <> INT(v) THEN DFx_Say "'" + item(i) + "' is not a width (1 to 100000 characters)": EXIT FUNCTION
        wid(i) = v
    NEXT
    DFx_ReadWidths& = -1
END FUNCTION

FUNCTION DFx_WriteFixed$ (f AS LONG, widths AS STRING)
    DIM r AS LONG, j AS LONG, n AS LONG, k AS LONG, c AS LONG, s AS STRING, cols AS LONG, blanks AS LONG
    REDIM wid(0 TO 0) AS LONG
    IF DFx_ReadWidths&(widths, wid(), n) = 0 THEN EXIT FUNCTION
    cols = DFx_FCols(f)
    IF n > 0 AND n <> cols THEN DFx_Say DFx_I$(n) + " widths for " + DFx_I$(cols) + " columns": EXIT FUNCTION
    IF n = 0 THEN
        REDIM wid(0 TO cols) AS LONG
        FOR j = 0 TO cols - 1
            c = DFx_Col&(f, j)
            FOR r = -1 TO DFx_FRows(f) - 1
                IF r < 0 THEN s = DFx_ColTitle$(f, j) ELSE s = DFx_CellText$(c, r)
                k = Utf8_Len&(s)
                IF k > wid(j) THEN wid(j) = k
            NEXT
        NEXT
    END IF
    FOR r = -1 TO DFx_FRows(f) - 1
        blanks = 0
        FOR j = 0 TO cols - 1
            c = DFx_Col&(f, j)
            IF r < 0 THEN s = DFx_ColTitle$(f, j) ELSE s = DFx_CellText$(c, r)
            IF INSTR(s, CHR$(10)) OR INSTR(s, CHR$(13)) THEN DFx_Say "column '" + DFx_ColTitle$(f, j) + "' has a text with a line break, which lines of a fixed width cannot hold"
            k = wid(j) - Utf8_Len&(s)
            IF k < 0 THEN DFx_Say "'" + s + "' does not fit in the " + DFx_I$(wid(j)) + " characters of column '" + DFx_ColTitle$(f, j) + "'"
            IF DFx_Msg <> "" THEN s = DFx_Taken$: EXIT FUNCTION
            ' (a gap of two spaces when the widths are not given)
            IF n = 0 AND j > 0 THEN blanks = blanks + 2
            IF DFx_CKind(c) = 1 THEN blanks = blanks + k: k = 0
            IF s <> "" THEN DFx_PutText SPACE$(blanks) + s: blanks = 0
            blanks = blanks + k
        NEXT
        DFx_PutText CHR$(10)
    NEXT
    DFx_WriteFixed$ = DFx_Taken$
END FUNCTION

' Turns lines of a fixed width into CSV text and reads that.
FUNCTION DFx_ReadFixed& (text AS STRING, widths AS STRING, header AS LONG)
    DIM n AS LONG, s AS STRING, p AS LONG, q AS LONG, i AS LONG, k AS LONG, c AS LONG, j AS LONG, row AS STRING, wide AS LONG
    REDIM wid(0 TO 0) AS LONG
    IF DFx_ReadWidths&(widths, wid(), n) = 0 THEN EXIT FUNCTION
    s = text
    IF LEFT$(s, 3) = CHR$(&HEF) + CHR$(&HBB) + CHR$(&HBF) THEN s = MID$(s, 4)
    IF n = 0 THEN
        ' which places have a letter in any line
        REDIM ink(0 TO 1023) AS _UNSIGNED _BYTE
        FOR i = 1 TO LEN(s)
            c = ASC(s, i)
            IF c = 10 OR c = 13 THEN
                k = 0
            ELSEIF (c AND 192) <> 128 THEN
                IF c <> 32 THEN
                    IF k > UBOUND(ink) THEN REDIM _PRESERVE ink(0 TO k * 2) AS _UNSIGNED _BYTE
                    ink(k) = 1
                    IF k >= wide THEN wide = k + 1
                END IF
                k = k + 1
            END IF
        NEXT
        REDIM wid(0 TO wide) AS LONG
        ' a column ends where the next one begins
        p = 0
        i = 0
        FOR k = 0 TO wide - 1
            IF ink(k) THEN
                IF i THEN
                    IF ink(k - 1) = 0 THEN wid(n) = k - p: n = n + 1: p = k
                END IF
                i = -1
            END IF
        NEXT
        wid(n) = wide - p
        n = n + 1
    END IF
    p = 1
    DO WHILE p <= LEN(s)
        q = INSTR(p, s, CHR$(10))
        IF q = 0 THEN q = LEN(s) + 1
        row = MID$(s, p, q - p)
        IF RIGHT$(row, 1) = CHR$(13) THEN row = LEFT$(row, LEN(row) - 1)
        p = q + 1
        IF LTRIM$(row) <> "" THEN
            k = 1
            wide = (Utf8_Len&(row) = LEN(row))
            FOR j = 0 TO n - 1
                IF j THEN DFx_PutText ","
                IF wide THEN DFx_PutText DFx_Quoted$(DFx_Trim$(MID$(row, k, wid(j))), ",") ELSE DFx_PutText DFx_Quoted$(DFx_Trim$(Utf8_Mid$(row, k, wid(j))), ",")
                k = k + wid(j)
            NEXT
            DFx_PutText CHR$(10)
        END IF
    LOOP
    s = DFx_Taken$
    IF s = "" THEN DFx_Say "the text is empty": EXIT FUNCTION
    DFx_Bytes s
    DFx_ReadFixed& = DFx_ReadText&(",", header)
END FUNCTION

FUNCTION DFx_RdOk& (reader AS LONG)
    IF reader >= 1 AND reader <= DFx_RdCount THEN
        IF DFx_RdLive(reader) THEN DFx_RdOk& = -1: EXIT FUNCTION
    END IF
    DFx_Say "CSV reader " + DFx_I$(reader) + " is not open (DF_OpenCSV opens one)"
END FUNCTION

' DF_ReadPart&: takes whole rows from the file, about a megabyte at a time.
FUNCTION DFx_NextPart& (k AS LONG, maxRows AS LONG)
    DIM f AS LONG, e AS LONG, buf AS STRING, piece AS STRING, size AS _INTEGER64, at AS _INTEGER64, i AS LONG, c AS LONG
    DIM rows AS LONG, want AS LONG, cut AS LONG, state AS LONG, any AS LONG, dc AS LONG, h AS LONG, j AS LONG, m AS _MEM
    DIM x AS DOUBLE, head AS STRING, n AS LONG, big AS LONG
    REDIM item(0 TO 0) AS STRING
    at = DFx_RdAt(k)
    want = maxRows
    IF DFx_RdHeader(k) <> 0 AND DFx_RdHead(k) = "" THEN want = want + 1
    dc = ASC(DFx_RdDelim(k))
    f = FREEFILE
    TRY
        OPEN DFx_RdFile(k) FOR BINARY ACCESS READ AS #f
        size = LOF(f)
        i = 1
        ' state: 0 at the start of a field, 1 inside one, 2 between quotes, 3 behind a quote
        DO
            IF at <= size AND i > LEN(buf) THEN
                IF size - at + 1 < 1048576 THEN piece = SPACE$(size - at + 1) ELSE piece = SPACE$(1048576)
                GET #f, at, piece
                at = at + LEN(piece)
                buf = buf + piece
                ' (the mark some programs put before UTF-8 text)
                IF i = 1 AND DFx_RdAt(k) = 1 AND LEFT$(buf, 3) = CHR$(&HEF) + CHR$(&HBB) + CHR$(&HBF) THEN i = 4
                IF LEN(buf) > 1000000000 THEN big = -1: EXIT DO
            END IF
            IF i > LEN(buf) THEN EXIT DO
            DO WHILE i <= LEN(buf)
                c = ASC(buf, i)
                IF state = 2 THEN
                    IF c = 34 THEN state = 3
                ELSEIF c = 34 THEN
                    IF state = 0 THEN state = 2
                    IF state = 3 THEN state = 2
                    any = -1
                ELSEIF c = 10 OR c = 13 THEN
                    state = 0
                    IF any THEN rows = rows + 1: any = 0: cut = i: IF rows = want THEN EXIT DO
                ELSE
                    any = -1
                    IF c = dc THEN state = 0 ELSE state = 1
                END IF
                i = i + 1
            LOOP
            IF rows = want THEN EXIT DO
        LOOP
        CLOSE #f
    CATCH e
        CLOSE #f
    END TRY
    IF e THEN DFx_Say "cannot read " + DFx_RdFile(k) + " (is it open in another program?)": EXIT FUNCTION
    IF big THEN DFx_Say DFx_RdFile(k) + ": that part is too large; take fewer rows (or a quote is not closed)": EXIT FUNCTION
    IF rows < want AND any THEN rows = rows + 1: cut = LEN(buf)
    IF rows = 0 THEN EXIT FUNCTION
    buf = LEFT$(buf, cut)
    IF DFx_IsText&(buf, DFx_RdFile(k) + ", from row " + DFx_I$(DFx_RdRow(k)) + ": ") = 0 THEN EXIT FUNCTION
    head = DFx_RdHead(k)
    IF head = "" AND want > maxRows AND rows = 1 THEN DFx_RdAt(k) = DFx_RdAt(k) + cut: EXIT FUNCTION
    ' the columns that are text already
    DFx_KeepN = LEN(DFx_RdText(k))
    REDIM DFx_Keep(0 TO DFx_KeepN) AS LONG
    FOR j = 1 TO LEN(DFx_RdText(k)): DFx_Keep(j - 1) = (MID$(DFx_RdText(k), j, 1) = "1"): NEXT
    DFx_KeepNames = DFx_RdWant(k)
    DFx_Bytes head + buf
    buf = ""
    IF head = "" THEN h = DFx_ReadText&(DFx_RdDelim(k), DFx_RdHeader(k)) ELSE h = DFx_ReadText&(DFx_RdDelim(k), -1)
    DFx_KeepN = 0
    DFx_KeepNames = ""
    IF h = 0 THEN DFx_Msg = DFx_RdFile(k) + ", from row " + DFx_I$(DFx_RdRow(k)) + ": " + DFx_Msg: EXIT FUNCTION
    IF head = "" THEN
        DFx_Split DFx_RdWant(k), item(), n
        FOR j = 0 TO n - 1
            IF DFx_Find&(h, item(j)) < 0 THEN DFx_DropFrame h: EXIT FUNCTION
        NEXT
    END IF
    DFx_RdHead(k) = ""
    DFx_RdText(k) = ""
    FOR j = 0 TO DFx_FCols(h) - 1
        IF j THEN DFx_RdHead(k) = DFx_RdHead(k) + DFx_RdDelim(k)
        DFx_RdHead(k) = DFx_RdHead(k) + DFx_Quoted$(DFx_ColTitle$(h, j), DFx_RdDelim(k))
        IF DFx_CKind(DFx_Col&(h, j)) = 2 THEN DFx_RdText(k) = DFx_RdText(k) + "1" ELSE DFx_RdText(k) = DFx_RdText(k) + "0"
    NEXT
    DFx_RdHead(k) = DFx_RdHead(k) + CHR$(10)
    IF DFx_RdRow(k) THEN
        c = DFx_NewCol&(1, DFx_FRows(h))
        m = DFx_CData(c)
        FOR j = 0 TO DFx_FRows(h) - 1
            x = DFx_RdRow(k) + j
            _MEMPUT m, m.OFFSET + j * 8, x
        NEXT
        DFx_FLabel(h) = c
    END IF
    DFx_RdRow(k) = DFx_RdRow(k) + DFx_FRows(h)
    DFx_RdAt(k) = DFx_RdAt(k) + cut
    DFx_NextPart& = h
END FUNCTION
