# dataframe

A [QBNex](https://github.com/thirawat27/QBNex) package for tables of named columns
(numbers or text), like a pandas DataFrame: CSV and Excel files, filters, sorting,
group by, merge, missing values, statistics, and charts saved as SVG or PNG.

```text
qbit install dataframe
```

Update it with `qbit update dataframe`. In a project (a folder with `qbnex.toml`; `qbit init` makes
one), `qbit install dataframe` also pins the version in `qbnex.lock`, so every computer builds with the
same one. More packages: [qbit registry](https://github.com/thirawat27/qbit-registry).

```basic
'$IMPORT:'dataframe'
df = DF_ReadCSV("people.csv")
DF_Print DF_Sort(df, "age desc")
DF_Print DF_GroupBy(df, "city", "salary:mean")
```

## Charts

Line, bar (side by side or stacked), scatter, pie and histogram charts, saved as SVG
or PNG, with a title, axis names, a legend, round axis ticks, colors and a size. One
call draws columns of a frame; a chart handle gives more control, and arrays work too:

```basic
DF_Plot df, "line", "month", "north, south", "sales.svg", "Sales by month"

c = DF_Chart("stacked", "ยอดขาย")               ' line bar stacked scatter pie hist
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
series and for a pie), `DF_ChartSVG$(c)` returns the SVG text. SVG text is real
`<text>` in UTF-8, so Thai and every other script show. PNG files (RGB, deflate) are
drawn by the module itself with the built-in 8 x 16 font, which has the code page 437
letters only: other characters become `?` there.

## Excel files

```basic
DF_SaveXLSX df, "people.xlsx", "People"         ' one sheet
DF_AddSheet df, "People"                        ' several sheets in one file
DF_AddSheet totals, "Totals", "24, 12"          ' column widths in characters ("" fits them)
DF_SaveSheets "report.xlsx"
PRINT DF_XLSXSheets$("report.xlsx")             ' the sheet names, one per line
t = DF_ReadXLSX("report.xlsx", "Totals")        ' a sheet by name, or the first one
```

The header row is bold, numbers are numbers and text (UTF-8) goes in shared strings.
Reading takes shared and inline strings, numbers, TRUE/FALSE (as text), empty and error
cells (missing); a column of numbers becomes a number column, as in `DF_ReadCSV`. Dates
stay numbers (days since 1900, as Excel keeps them). Charts and Excel files are made by
the BASIC module (Excel files with the standard `zip` module).

[examples/report.bas](examples/report.bas) makes five charts and a workbook.

## Notes

Numbers go in and out as text (`DF_Values$`, `DF_FromValues`): the shape on
the first line, then one row per line. The `dfai` module of the
[mlkit](https://github.com/thirawat27/mlkit) package turns a frame into a tensor and back.

A program that imports the module needs the library next to it
(`qb_dataframe.dll`, `libqb_dataframe.so` or `libqb_dataframe.dylib`); `qb`
copies it there when it builds the program. Every function is described in the
[module reference](https://github.com/thirawat27/QBNex/blob/main/docs/manual/en/stdlib.md#dataframe).

## Layout

| Path | What |
| --- | --- |
| `bas/` | The BASIC module (charts and Excel files are BASIC only) |
| `examples/` | A program that uses the package |
| `src/` | The crate `qb-dataframe`: the frame code and the library's exports (pure Rust) |
| `tests/frame/` | Rust tests against results from pandas (`gen_expected.py` makes them) |
| `tests/cases/` | Programs with their expected output, run by CI with QBNex |

## Building and testing

```text
cargo build --release
cargo test
```

To try a change with QBNex, copy the library into `lib/<system>/` (for example
`lib/windows-x64/qb_dataframe.dll`) and install the folder: `qbit install .`

A tag `v<version>` that matches `package.toml` makes the release: the
[release workflow](.github/workflows/release.yml) builds the library on Windows,
Linux and macOS and attaches one zip per system, and the
[registry](https://github.com/thirawat27/qbit-registry) bot lists it.

## License

[MIT](LICENSE): use it, change it and sell what you make with it, as long as the copyright notice
and the license text stay with copies of dataframe. The library uses no other Rust crate.
