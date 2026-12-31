# dataframe

A [QBNex](https://github.com/thirawat27/QBNex) package for tables of named columns
(numbers or text), like a pandas DataFrame: CSV, JSON and Excel files, filters, sorting,
group by, joins, pivot tables, dates, running windows, missing values, statistics, and charts
saved as SVG or PNG.

[ภาษาไทย](README.th.md)

```text
qbit install dataframe
```

It brings the [siamtext](https://github.com/thirawat27/siamtext) package along, for Thai dates.

Update it with `qbit update dataframe`. In a project (a folder with `qbnex.toml`; `qbit init` makes
one), `qbit install dataframe` also pins the version in `qbnex.lock`, so every computer builds with the
same one. More packages: [qbit registry](https://github.com/thirawat27/qbit-registry).

```basic
'$IMPORT:'dataframe'
df = DF_ReadCSV("people.csv")
DF_Print DF_Sort(df, "age desc")
DF_Print DF_GroupBy(df, "city", "salary:mean")
```

## Showcase

Everything here comes from [examples/report.bas](examples/report.bas). It prints a table, the sheets of the
workbook it wrote, and a sheet read back, and makes a page of a PDF with
[pagecraft](https://github.com/thirawat27/pagecraft) (`qbit install dataframe pagecraft`):

```text
  month  north  south  east
0   Jan    120     80    45
1   Feb    135     95    52
2   Mar    150     90    61
3   Apr    142    110    70
4   May    168    125    66
5   Jun    181    140    79
Sales
Totals
  region  units_sum
0   East        373
1  North        931
2  South        640
```

<table align="center">
  <tr>
    <td width="50%" align="center"><img src="docs/images/sales_line.svg" width="100%" alt="Lines, as SVG"><br>Lines, as SVG</td>
    <td width="50%" align="center"><img src="docs/images/sales_bar.png" width="100%" alt="Bars, as PNG"><br>Bars, as PNG</td>
  </tr>
  <tr>
    <td width="50%" align="center"><img src="docs/images/sales_stacked.svg" width="100%" alt="Stacked bars, as SVG"><br>Stacked bars, as SVG</td>
    <td width="50%" align="center"><img src="docs/images/sales_pie.png" width="100%" alt="A pie, as PNG"><br>A pie, as PNG</td>
  </tr>
  <tr>
    <td width="50%" align="center"><img src="docs/images/heights.svg" width="100%" alt="A histogram of an array, as SVG"><br>A histogram of an array, as SVG</td>
  </tr>
</table>

[examples/explore.bas](examples/explore.bas) goes through a year of orders:

<table align="center">
  <tr>
    <td width="50%" align="center"><img src="docs/images/months.svg" width="100%" alt="Months and their running mean"><br>Months and their running mean</td>
    <td width="50%" align="center"><img src="docs/images/quarters.svg" width="100%" alt="A pivot table as a heat map"><br>A pivot table as a heat map</td>
  </tr>
  <tr>
    <td width="50%" align="center"><img src="docs/images/spread.svg" width="100%" alt="The spread in each town"><br>The spread in each town</td>
    <td width="50%" align="center"><img src="docs/images/trend.svg" width="100%" alt="Points with a trend line"><br>Points with a trend line</td>
  </tr>
</table>

## What it does

The package has three modules. `dataframe` has the frames, CSV and Excel files, groups, joins and
charts; the other two bring it along and add to it, so a program carries only what it uses:

| `$IMPORT` | adds |
| --- | --- |
| `dataframe_analysis` | dates, running windows, ranks, bins, pivot tables and other shapes |
| `dataframe_files` | JSON, HTML, Markdown, SQL, fixed width; `DF_Load` and `DF_Save`; CSV files in parts |

```basic
'$IMPORT:'dataframe_analysis'
'$IMPORT:'dataframe_files'

' read, clean, add columns
j = DF_ReadJSON("orders.json", "data.items")
j = DF_ToDate(j, "day", "dd/mm/bbbb")             ' 31/12/2568 -> 2025-12-31
j = DF_Compute(j, "size", "if(price * qty >= 1000, 'large', 'small')")
j = DF_Compute(j, "written", "datetext(day, 'd mmmm bbbb', 'th')")

' by month, with a running mean; a table of town by size; a join
m = DF_Resample(j, "day", "month", "price:mean, qty:sum as pieces")
m = DF_Rolling(m, "mean3", "pieces", 3)
DF_Print DF_Pivot(j, "town", "size", "qty:sum", -1)
DF_Print DF_Merge(j, towns, "town = name", "left")

' out again
PRINT DF_ToMarkdown$(m)
DF_Save m, "months.json"
DF_SaveXLSX j, "orders.xlsx", "Orders", "", "day:date, price:money", "freeze, filter"
```

Files larger than the memory come in parts (`DF_OpenCSV`, `DF_ReadPart`); columns named in the last
argument of `DF_ReadCSV` stay text as written (`007`, `NA`); `DF_AddRow` and `DF_DropRow` change a
table row by row; arrays go in and out with
`DF_AddNumbers`, `DF_AddTexts`, `DF_GetNumbers` and `DF_GetTexts`. `DF_ToHTML$`, `DF_ToMarkdown$`,
`DF_ToJSON$`, `DF_ChartSVG$` and `DF_ChartPNG$` give strings, ready for a web page or a bot.

**[docs/reference.md](docs/reference.md) has every function** and says which module it is in, with ranks, quantiles, bins, correlation,
changes, fill methods and the functions of expressions.

## Charts

Line, area, bar (side by side, stacked or to the right), scatter (with a trend line), pie, histogram,
box and heat map charts, saved as SVG
or PNG, with a title, axis names, a legend, round axis ticks, colors and a size. One
call draws columns of a frame; a chart handle gives more control, and arrays work too:

```basic
DF_Plot df, "line", "month", "north, south", "sales.svg", "Sales by month"

c = DF_Chart("stacked", "ยอดขาย")               ' line area bar hbar stacked scatter pie hist box heatmap
DF_ChartFrame c, df, "month", "north, south"   ' x column (categories or numbers), y columns
DF_ChartLabels c, "Month", "Units"
DF_ChartColors c, "#1b9e77, #d95f02"           ' or red, navy, ...; the rest from a palette
DF_ChartSize c, 800, 450                        ' 640 x 400 by default
DF_ChartSave c, "sales.png"                     ' .svg or .png
DF_ChartFree c

DIM v(1 TO 200) AS DOUBLE                       ' arrays: DF_ChartSeries, DF_ChartXY
h = DF_Chart("hist", "Heights"): DF_ChartSeries h, "cm", v(): DF_ChartBins h, 12
```

`DF_ChartCategories c, names$` names the bars or slices (one per line, as
`DF_Unique$` gives them), `DF_ChartLegend c, 0` hides the legend (it shows for several
series and for a pie), `DF_ChartTrend c, 1` draws the line that fits best, `DF_ChartSVG$(c)` returns the SVG text and
`DF_ChartPNG$(c)` the bytes of the PNG file. A color is `#rgb`, `#rrggbb` or a
basic name (black white red green blue yellow orange purple gray brown pink cyan magenta navy teal);
anything else is an error. Infinity and numbers beyond 1E+300 are left out, like missing values. SVG text is real
`<text>` in UTF-8, so Thai and every other script show. PNG files (RGB, deflate) are
drawn by the module itself with the built-in 8 x 16 font, which has the code page 437
letters only: other characters become `?` there.

## Excel files

```basic
DF_SaveXLSX df, "people.xlsx", "People"         ' one sheet
DF_AddSheet df, "People"                        ' several sheets in one file
DF_AddSheet totals, "Totals", "24, 12"          ' column widths in characters ("" fits them)
DF_AddSheet days, "Days", "", "day:date, price:money", "freeze, filter"  ' formats, header that stays
DF_SaveSheets "report.xlsx"
PRINT DF_XLSXSheets$("report.xlsx")             ' the sheet names, one per line
t = DF_ReadXLSX("report.xlsx", "Totals")        ' a sheet by name, or the first one
```

The header row is bold, numbers are numbers and text (UTF-8) goes in shared strings.
Reading takes shared and inline strings, numbers, TRUE/FALSE (as text), empty and error
cells (missing); a column of numbers becomes a number column, as in `DF_ReadCSV`. A text
cell stays text whatever it looks like (`0812345678`, `007`, `None`); only in a column whose
other cells are numbers do N/A, NaN, null and the like mean missing. Dates
stay numbers (days since 1900, as Excel keeps them); `DF_ToDate(df, "day", "excel")` of
`dataframe_analysis` makes dates of them. `DF_SaveXLSX` leaves the sheets added with
`DF_AddSheet` alone; `DF_SaveSheets` starts a new workbook, also when it cannot write the file.
A file is replaced only when the new one is complete. Charts and Excel files are made by
the BASIC module (Excel files with the standard `zip` module).

[examples/report.bas](examples/report.bas) makes five charts, a workbook and a PDF. More examples:

| | |
|---|---|
| [clean](examples/clean.bas) | answers of a survey put in order: letter cases, missing values, doubles, several words in a cell |
| [orders](examples/orders.bas) | joins customers, products and orders, writes the bills as SQL, adds up 50,000 rows in parts |
| [prices](examples/prices.bas) | the price of a share: moving means, the deepest fall, the best months, two charts and an Excel file |

## Classes

The module `dataframe_class` has the class `DataFrame`: the calls of the three other modules without
`DF_` and without handles, and they are chained.

```basic
'$IMPORT:'dataframe_class'
DIM people AS NEW DataFrame("people.csv"), pay AS DataFrame
pay = people.Filter("age >= 18").GroupBy("dept", "salary:mean as pay").Sort("pay", -1)
pay.Print
PRINT pay.Rows; pay.GetText(0, "dept")
pay.Save "pay.xlsx"
```

A variable of the class is a reference: `b = a` names the same frame, and `a.Copy` makes another. The
memory of a frame does not come back by itself. A program that goes on for long, such as a server or
a long loop, puts a mark before the work and releases it after, which frees every frame that was made in
between, also those in the middle of a chain. `df.Keep` keeps one, `df.Free` frees one:

```basic
mark = DataFrame.Mark
total = total + DataFrame.ReadCSV(f$).Filter("ok = 1").Stat("sales", "sum")
DataFrame.Release mark
```

`df.Raw` is the handle inside, for the calls that are not in the class (charts, workbooks of several
sheets), and `DataFrame.Of(handle)` makes an object of a handle. Classes need a QBNex newer than 3.1.0;
the other modules work without them.

## Notes

A frame is in memory as a whole: 8 bytes for a number, 4 for a text, and each different text once
more. `DF_ReadCSV` holds the whole file while it reads; `DF_OpenCSV` takes a larger one in parts.

A number column holds DOUBLE values. A CSV column with a whole number that a DOUBLE cannot hold
exactly (an id such as `1234567890123456789`) is therefore a text column; `DF_AsType df, "id",
"number"` rounds it if you want numbers. Leading zeros of a CSV column of numbers are lost. CSV
files must be UTF-8: another encoding is an error, not a table with broken letters.

In expressions `round` takes halves away from zero (2.5 gives 3; pandas gives 2), and `min` and
`max` leave a missing value out (`max(5, missing)` is 5), while other arithmetic with a missing
value is missing.

Numbers go in and out as text (`DF_Values$`, `DF_FromValues`): the shape on
the first line, then one row per line. The `dfai` module of the
[mlkit](https://github.com/thirawat27/mlkit) package turns a frame into a tensor and back.

The package does not run in the web build (`qb web`): the modules `zip`, `hash` and `utf8` that it uses are native.

The package is written in BASIC only: a program that imports it needs no library next
to it. (Versions before 0.3.0 had one in Rust, `qb_dataframe`; the functions are the same.)
Every function is described in the [reference](docs/reference.md).

## Layout

| Path | What |
| --- | --- |
| `bas/` | The modules |
| `docs/reference.md` | Every function |
| `docs/images/` | The charts of this page, made by the examples |
| `examples/` | Programs that use the package |
| `tests/frame/` | Test data and the results of pandas for it (`gen_expected.py` makes them and packs them into `tests/cases/pandas.in`, `gen_features.py` makes `features.in`) |
| `tests/cases/` | Programs with their expected output, run by CI with QBNex |

## Testing

To try a change with QBNex, install the folder and the packages that the tests and
examples use: `qbit install .` and `qbit install qbtest pagecraft`. Then run the programs with the
conformance runner, in a checkout of [QBNex](https://github.com/thirawat27/QBNex) beside this one:

```text
cargo run --release -p qbnex-conformance -- --qb <qb> --cases ../dataframe/tests/cases
```

A tag `v<version>` that matches `package.toml` makes the release: the
[release workflow](.github/workflows/release.yml) attaches one zip for every system, and the
[registry](https://github.com/thirawat27/qbit-registry) bot lists it.

## License

[MIT](LICENSE): use it, change it and sell what you make with it, as long as the copyright notice
and the license text stay with copies of dataframe.
