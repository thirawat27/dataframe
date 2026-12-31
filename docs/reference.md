# Reference

Every statement and function of dataframe. `[...]` may be left out. Names that start with `DFx_`
are the module's own and may change.

A frame is a handle, a whole number. A call that changes something gives a new frame and leaves the
old one alone, only `DF_Set` and `DF_SetText` write into a frame. `DF_Free` gives back the memory of
one. Lists of columns are text: `"name, age"`; a name with a comma, a colon or a space at its end
goes between backticks.

A missing value is NaN in a number column and `""` in a text column.

## Modules

| `$IMPORT` | has |
|---|---|
| `dataframe` | everything that is not in one of the rows below |
| `dataframe_analysis` | `DF_Fill DF_Rolling DF_Expanding DF_Ewm DF_Cumulative DF_Shift DF_Diff DF_PctChange DF_Rank DF_Stat DF_Quantile DF_Transform DF_Cut DF_QCut DF_Sample DF_Pivot DF_CrossTab DF_Melt DF_Stack DF_Transpose DF_SplitColumn DF_Explode DF_ConcatColumns DF_Cross DF_Map DF_Replace DF_ToDate DF_Resample DF_DateRange` |
| `dataframe_files` | `DF_Load DF_Save DF_ReadJSON DF_ParseJSON DF_SaveJSON DF_ToJSON DF_ToHTML DF_ToMarkdown DF_ToSQL DF_ToFixed DF_ReadFixed DF_ParseFixed DF_OpenCSV DF_ReadPart DF_CloseCSV` |
| `dataframe_class` | the class `DataFrame`, see [below](#the-class-dataframe) |

The modules after the first bring `dataframe` along. A program may import all of them.

## The class DataFrame

`'$IMPORT:'dataframe_class'` brings the three other modules along and needs a QBNex newer than 3.1.0.
A call `DF_Name(df, ...)` is written `df.Name(...)`, with the same values and errors. A call that
gives a frame gives an object, so calls are chained, and a second frame is an object too:
`a.Merge(b, "id")`. What is different:

| | |
|---|---|
| `NEW DataFrame([fileName$])` | the frame of a file, as `DF_Load`; without a name an empty one, as `DF_New` |
| `DataFrame.Load ReadCSV ParseCSV ReadXLSX ReadJSON ParseJSON ReadFixed ParseFixed FromValues DateRange` | belong to the class: `df = DataFrame.ParseCSV(text$)` |
| `DataFrame.Mark` | a number for this moment |
| `DataFrame.Release mark` | frees every frame the class made since then, but those with `Keep`; their variables are used no more |
| `df.Keep` | `Release` leaves this frame alone; gives the frame again |
| `df.Free` | frees this frame |
| `df.Raw`, `DataFrame.Of(handle)` | the handle of an object, and an object for a handle. The handle then belongs to the object: `df.Free`, not `DF_Free` |

`b = a` names the same frame, and `a.Copy` makes another. `Clone` copies the object, not the frame: do
not use it here. Charts, `DF_SaveSheets`, `DF_XLSXSheets`, `DF_Classes` and `DF_OpenCSV` with its calls are
not in the class: they work with handles, `df.Raw` and `DataFrame.Of(handle)`.

## Errors

| | |
|---|---|
| `DF_Strict flag` | -1 (at the start): an error stops the program with its reason. 0: the call gives 0 (or `""`) and `LastError` has the reason |

## Files and text

| | |
|---|---|
| `DF_ReadCSV(file$[, delimiter$, header, textCols$])` | a CSV file. `delimiter$`: a comma when `""`, `";"`, `"tab"`. `header` 0: the first row is data. The columns of `textCols$` stay text as written, so `007` and `NA` stay what they are |
| `DF_ParseCSV(text$[, delimiter$, header, textCols$])` | the same from text |
| `DF_SaveCSV df, file$[, delimiter$]`, `DF_ToCSV(df[, delimiter$])` | writes CSV, or gives it as text |
| `DF_Load(file$)` | reads a file by its ending: `.csv .tsv .json .jsonl .ndjson .xlsx`, `.txt` (fixed width) |
| `DF_Save df, file$` | writes by the ending: those, and `.html .md .sql` (the table is named after the file) |
| `DF_ReadJSON(file$[, path$])`, `DF_ParseJSON(text$[, path$])` | a list of objects, JSON Lines, a list of lists, an object of lists, or one object. `path$` names the part to read: `"data.items"`, `"results.0.rows"`. true and false become 1 and 0 |
| `DF_ToJSON(df[, orient$])`, `DF_SaveJSON df, file$[, orient$]` | `"records"` (a list of objects), `"lines"` (an object on each line) or `"columns"` |
| `DF_ToHTML(df[, title$])` | a `<table>`; with a title a whole page |
| `DF_ToMarkdown(df)` | a table for a README or a chat |
| `DF_ToSQL(df, table$[, dialect$])` | `INSERT INTO` statements with 500 rows each; `dialect$` `"mysql"` for backticks and doubled backslashes |
| `DF_ToFixed(df[, widths$])` | columns of a fixed width, in characters |
| `DF_ReadFixed(file$[, widths$, header])`, `DF_ParseFixed(text$[, widths$, header])` | reads them. Without widths a column ends where every line is blank, so give the widths when texts have spaces |

Files are UTF-8. A file is replaced only when the new one is complete.

### A CSV file in parts

| | |
|---|---|
| `DF_OpenCSV(file$[, delimiter$, header, textCols$])` | a reader for a file too large to load at once. `textCols$` are columns that are text in every part |
| `DF_ReadPart(reader[, maxRows])` | a frame of the next rows (10000), 0 at the end |
| `DF_CloseCSV reader` | |

```basic
r = DF_OpenCSV("big.csv")
part = DF_ReadPart(r, 50000)
DO WHILE part
    total# = total# + DF_Stat(part, "price", "sum")
    DF_Free part
    part = DF_ReadPart(r, 50000)
LOOP
DF_CloseCSV r
```

## Excel

| | |
|---|---|
| `DF_SaveXLSX df, file$[, sheet$, widths$, formats$, view$]` | one sheet |
| `DF_AddSheet df, sheet$[, widths$, formats$, view$]` | adds a sheet to the next workbook |
| `DF_SaveSheets file$` | writes the sheets that were added |
| `DF_XLSXSheets(file$)` | the names of the sheets, one per line |
| `DF_ReadXLSX(file$[, sheet$, header])` | a sheet by name, or the first one |

`widths$` is `"12, 30"` in characters (`""` fits them). `formats$` is `"price:money, day:date"`:

| format | shows |
|---|---|
| `int` | 1,234 |
| `money` | 1,234.50 |
| `percent` | 12.5% |
| `date`, `datetime` | 2024-12-31, 2024-12-31 23:59:00. Texts that are dates become real dates of the sheet |
| a code of Excel in backticks | ``"rate:`0.000`"``, ``"day:`d mmm yyyy`"`` |

`view$` is `"freeze"` (the header stays on screen), `"filter"` (filter buttons) or `"freeze, filter"`.
Dates come back as the numbers Excel keeps; `DF_ToDate(df, "day", "excel")` turns them into dates.

## Arrays

| | |
|---|---|
| `DF_New` | a frame without rows and columns |
| `DF_AddNumbers(df, col$, values#())`, `DF_AddTexts(df, col$, values$())` | adds or replaces a column, one value per row |
| `DF_GetNumbers df, col$, values#()`, `DF_GetTexts df, col$, values$()` | a column into a dynamic array (`REDIM a(0) AS DOUBLE`), 0 to rows - 1 |
| `DF_FromValues(values$[, names$])`, `DF_Values(df[, cols$])` | number columns from and to text: the shape on the first line, then a line for each row |
| `DF_ColumnValues(df, col$)`, `DF_SetColumnValues(df, col$, values$)` | the same for one column |
| `DF_WhereValues(df, mask$)` | the rows whose number in the mask is not 0 |

## Looking at a frame

| | |
|---|---|
| `DF_Print df[, maxRows]`, `DF_Str(df[, maxRows])` | the table, at most 10 rows (0: all) |
| `DF_Rows(df)`, `DF_Cols(df)`, `DF_Shape(df)` | `DF_Shape` gives `"(3, 2)"` |
| `DF_Names(df)`, `DF_Name(df, i)` | the names as a list; the name of column i, from 0 |
| `DF_Type(df, col$)` | `"number"` or `"text"` |
| `DF_Get(df, row, col$)`, `DF_GetText(df, row, col$)`, `DF_IsNA(df, row, col$)` | a cell; rows count from 0 |
| `DF_Set df, row, col$, value#`, `DF_SetText df, row, col$, value$` | changes a cell of this frame |
| `DF_Equals(a, b)` | -1 when the columns and values are the same |
| `DF_Copy(df)`, `DF_Free df` | |

## Rows and columns

| | |
|---|---|
| `DF_Head(df[, n])`, `DF_Tail(df[, n])` | the first or last 5; a negative n leaves out so many |
| `DF_Select(df, cols$)`, `DF_Drop(df, cols$)`, `DF_Rename(df, old$, new$)` | |
| `DF_Filter(df, condition$)` | the rows for which it is true, see [Expressions](#expressions) |
| `DF_Compute(df, col$, expression$)` | adds or replaces a column |
| `DF_Sort(df, cols$[, descending])` | `"dept, age desc"`; missing values last |
| `DF_DropDuplicates(df[, cols$, keep$])` | `keep$`: `"first"`, `"last"` or `"none"` of equal rows |
| `DF_Sample(df, n[, seed, repeats])` | n rows by chance, or a part when n is below 1. The same seed picks the same rows |
| `DF_AddRow(df)` | one row of missing values below the last, for `DF_Set` and `DF_SetText`; the columns keep their kinds |
| `DF_DropRow(df, rowNum)` | without that row |
| `DF_ResetIndex(df[, keep])` | rows count from 0 again; `keep` puts the old names into the column `index` |
| `DF_AsType(df, col$, kind$)` | `"number"`, `"coerce"` (what is no number becomes missing) or `"text"` |
| `DF_Map(df, new$, col$, pairs$[, other$])` | looks each value up: `"HR = Human Resources, Eng = Engineering"` |
| `DF_Replace(df, pairs$[, cols$])` | replaces whole values, `"N/K = , Bangkok = BKK"` |
| `DF_SplitColumn(df, col$, separator$, newCols$)` | `"Ann Lee"` at `" "` into `"first, last"` |
| `DF_Explode(df, col$, separator$)` | a row for each part of a text |
| `DF_GetDummies(df[, cols$, dropFirst])` | a column of 1 and 0 for each value |
| `DF_LabelEncode(df, col$)`, `DF_Classes` | numbers instead of texts, and their names |

## Missing values

| | |
|---|---|
| `DF_FillNA(df, how$[, cols$])` | `"mean"`, `"median"`, `"mode"` or a value |
| `DF_Fill(df, method$[, cols$, limit, by$])` | from the neighbours: `"forward"`, `"back"` or `"linear"`; at most `limit` in a row; each group of `by$` alone |
| `DF_DropNA(df[, cols$])` | without the rows that miss a value |

## Expressions

For `DF_Filter` and `DF_Compute`. Texts go between quotes, names with other signs between backticks.

| | |
|---|---|
| `= <> != < <= > >=`, `and or not`, `in ('a', 'b')` | conditions; as a column they are 1 and 0 |
| `+ - * / % ^`, `( )`, `a & b` | numbers; `&` joins texts |
| `isna(x) notna(x)`, `if(test, a, b)`, `coalesce(a, b, ...)`, `between(x, low, high)` | `coalesce` takes the first that is not missing |
| `abs sqrt log exp round floor ceil min max sign trunc sin cos tan`, `clip(x, low, high)`, `row()` | `round` takes halves away from zero |
| `upper lower title trim ltrim rtrim` | of a text |
| `left(s, n) right(s, n) mid(s, from[, n])`, `len(s)`, `find(s, part)` | in characters, from 1; `find` gives 0 when it is not there |
| `contains(s, part) startswith(s, part) endswith(s, part)` | |
| `replace(s, old, new)`, `padleft(s, n[, sign])`, `padright(s, n[, sign])` | |
| `split(s, separator, n)` | part n, -1 is the last |
| `text(x[, decimals])`, `num(s)` | a number as text and back |
| `matches(s, pattern) extract(s, pattern[, group]) rereplace(s, pattern, new)` | regular expressions |
| `year month day hour minute second quarter`, `week` (ISO), `weekday` (1 is Monday), `yearday`, `byear` (Buddhist era) | of a date |
| `days(d)`, `date(n)` | days since 1970 and back: `days(b) - days(a)` |
| `adddays(d, n)`, `addmonths(d, n)`, `today()` | |
| `datetext(d, format[, 'th'])` | a date for people: `datetext(day, 'd mmmm bbbb', 'th')` |

## Dates

A date is a text, `2024-12-31` or `2024-12-31 23:59:00`.

| | |
|---|---|
| `DF_ToDate(df, col$[, format$, coerce])` | turns a column into such dates. `coerce`: what is no date becomes missing |
| `DF_DateRange(col$, first$, last$[, every$])` | a frame of dates |
| `DF_Resample(df, dateCol$, every$[, aggs$])` | a row for each period, also those without rows |

`every$` is `hour`, `day`, `week` (from Monday), `month`, `quarter` or `year`. A format has `d dd`,
`ddd dddd` (weekday), `m mm`, `mmm mmmm` (month name, English or Thai), `yy yyyy`, `bb bbbb` (Buddhist
era), `hh nn ss` and `ampm`; texts go between `'`. `"excel"` reads the numbers of a sheet, `"unix"` seconds
since 1970.

## Groups and statistics

| | |
|---|---|
| `DF_GroupBy(df, keys$[, aggs$])` | a row for each group. `aggs$`: `"salary:mean, id:count as people"` |
| `DF_Transform(df, keys$, aggs$)` | the same numbers beside every row |
| `DF_Describe(df[, include$])` | count, mean, std, min, quartiles, max; `"text"` for the text columns |
| `DF_ValueCounts(df, col$[, share])`, `DF_Unique(df, col$)` | how often each value is there; the values, one per line |
| `DF_Stat(df, col$, func$)`, `DF_Quantile(df, col$, q)` | one number |
| `DF_Corr(df[, cols$, method$])`, `DF_Cov(df[, cols$])` | `"pearson"` or `"spearman"` |
| `DF_Cut(df, new$, col$, bins$[, labels$, rightEdge])` | bins of equal width (`"4"`) or with edges (`"0, 18, 60"`) |
| `DF_QCut(df, new$, col$, parts[, labels$])` | bins with equally many rows |

The functions are `sum mean count size min max std var median first last nunique prod mode join` and
percentiles such as `p90`.

## Windows and running values

Each adds the column `new$`; with `by$` every group is on its own.

| | |
|---|---|
| `DF_Rolling(df, new$, col$, size[, func$, least, by$, centered])` | of the last `size` rows: sum, mean, std, var, median, count, min, max, `p90` |
| `DF_Expanding(df, new$, col$[, func$, least, by$])` | of all rows so far |
| `DF_Ewm(df, new$, col$, span[, by$])` | the exponentially weighted mean |
| `DF_Cumulative(df, new$, col$[, func$, by$])` | sum, prod, min, max, count |
| `DF_Shift(df, new$, col$[, n, by$])` | the value n rows above |
| `DF_Diff(df, new$, col$[, n, by$])`, `DF_PctChange(df, new$, col$[, n, by$])` | the change from it |
| `DF_Rank(df, new$, col$[, method$, descending, by$])` | `"average"`, `"min"`, `"max"`, `"first"` or `"dense"` |

## Other shapes and joins

| | |
|---|---|
| `DF_Pivot(df, rowCols$, colCols$, aggs$[, totals])` | a row and a column for each value, `"sales:sum"` in the cells |
| `DF_CrossTab(df, rowCols$, colCols$[, share$, totals])` | counts; `share$` `"all"`, `"row"` or `"col"` gives parts of 1 |
| `DF_Melt(df, idCols$[, valueCols$, nameCol$, valueCol$])` | from wide to long |
| `DF_Stack(df, idCols$[, valueCols$, nameCol$, valueCol$])` | the same, row by row and without missing values |
| `DF_Transpose(df[, nameCol$])` | rows become columns |
| `DF_Merge(a, b, keys$[, how$])` | `"inner"`, `"left"`, `"right"`, `"outer"`, `"semi"`, `"anti"`. Keys with two names: `"id = customer"` |
| `DF_Cross(a, b)` | every row of a with every row of b |
| `DF_Concat(a, b[, join$])` | rows of b below a; `"outer"` or `"inner"` when the columns differ |
| `DF_ConcatColumns(a, b)` | columns of b beside a |

## Charts

| | |
|---|---|
| `DF_Plot df, kind$, xCol$, yCols$, file$[, title$]` | a chart in one call, `.svg` or `.png` |
| `DF_Chart(kind$[, title$])` | a chart handle |
| `DF_ChartFrame c, df, xCol$, yCols$` | columns of a frame as series |
| `DF_ChartSeries c, name$, values#()`, `DF_ChartXY c, name$, x#(), y#()` | arrays |
| `DF_ChartCategories c, names$` | names for the values, one per line |
| `DF_ChartTitle c, title$`, `DF_ChartLabels c, x$, y$`, `DF_ChartSize c, w, h` | |
| `DF_ChartColors c, colors$`, `DF_ChartLegend c, show`, `DF_ChartBins c, bins` | |
| `DF_ChartTrend c, show` | the straight line that fits a scatter or line chart best, its equation and R² |
| `DF_ChartSVG(c)`, `DF_ChartPNG(c)` | the picture as a string |
| `DF_ChartSave c, file$`, `DF_ChartFree c` | |

| kind | |
|---|---|
| `line`, `area`, `scatter` | over numbers or names |
| `bar`, `stacked`, `hbar` | side by side, on top of each other, to the right (for long names) |
| `pie` | |
| `hist` | how the values spread |
| `box` | median, quartiles, whiskers up to 1.5 times the box, and the points beyond; a box for each value of `xCol$` |
| `heatmap` | a row for each value of `xCol$`, a column for each of `yCols$`. `DF_Corr` with `xCol$` `""` has its own row names |

PNG text has the letters of code page 437 only, others become `?`; SVG shows Thai and every other
script.
