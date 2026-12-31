# Changelog

All notable changes to dataframe are listed here.

The format is based on [Keep a Changelog](https://keepachangelog.com/en/1.1.0/),
and this project adheres to [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

## [1.1.0] - 2026-12-31

### Added

- Module `dataframe_class`: the class `DataFrame`, with the calls of the other modules, chained and without handles, and `DataFrame.Mark` and `DataFrame.Release` for the memory of a long program. It needs a QBNex newer than 3.1.0; the other modules do not.

## [1.0.0] - 2026-12-26

### Added

- Module `dataframe_analysis`: running windows (`DF_Rolling`, `DF_Expanding`, `DF_Ewm`, `DF_Cumulative`, `DF_Shift`, `DF_Diff`, `DF_PctChange`, `DF_Rank`), `DF_Fill`, single numbers (`DF_Stat`, `DF_Quantile`), `DF_Transform`, bins (`DF_Cut`, `DF_QCut`), `DF_Sample`, other shapes (`DF_Pivot`, `DF_CrossTab`, `DF_Melt`, `DF_Stack`, `DF_Transpose`, `DF_SplitColumn`, `DF_Explode`, `DF_ConcatColumns`, `DF_Cross`), `DF_Map`, `DF_Replace`, and dates (`DF_ToDate`, `DF_Resample`, `DF_DateRange`), also with Thai month names and Buddhist years.
- Module `dataframe_files`: JSON, HTML, Markdown, SQL and lines of a fixed width, `DF_Load` and `DF_Save` for any file by its ending, and CSV files in parts (`DF_OpenCSV`, `DF_ReadPart`, `DF_CloseCSV`).
- Module `dataframe`: `DF_New`, `DF_AddNumbers`, `DF_AddTexts`, `DF_GetNumbers` and `DF_GetTexts` for arrays, `DF_AddRow`, `DF_DropRow`, `DF_Equals`, `DF_Corr` and `DF_Cov`.
- Expressions join texts with `&` and have `if`, `coalesce`, `between`, `clip`, `row` and functions of texts, dates and regular expressions.
- `DF_ReadCSV` and `DF_ParseCSV` take `textCols$`, the columns that stay text as written. `DF_DropDuplicates` takes `keep$`, `DF_Describe` text columns, `DF_Concat` `"inner"`, and `DF_ValueCounts` gives shares.
- Excel sheets take formats of columns, a header that stays on screen and filter buttons.
- Charts `area`, `hbar`, `box` and `heatmap`, trend lines (`DF_ChartTrend`), and `DF_ChartPNG$` for a picture as a string.

### Changed

- The package needs [siamtext](https://github.com/thirawat27/siamtext), which `qbit` installs with it.
- CSV and Excel files are read, and Excel files and PNG charts written, in less time and memory.

### Fixed

- `DF_ChartFree` gives back the places of the series too: a program that makes and frees many charts no longer grows and slows down.
- A text cell of a damaged Excel file whose number is not a number is missing; it had the first text of the file.

### Upgrading

Programs for 0.3.0 work as they are: every function is in the module `dataframe` with the same arguments, new ones come behind them and may be left out. Import `dataframe_analysis` or `dataframe_files` for what is in them.

## [0.3.0] - 2026-12-23

- The package is written in QBNex BASIC; the Rust library `qb_dataframe` is gone, and programs need no file next to them. The functions are the same. Needs QBNex 2.6.2.
- Text cells of Excel files stay text (`007`), a CSV file that is not UTF-8 is an error, and whole numbers too long for a DOUBLE stay text.

## [0.2.0] - 2026-12-14

- Charts (line, bar, stacked, scatter, pie, histogram) as SVG or PNG, from a frame or from arrays.
- Excel files are written, with several sheets and column widths, and read.

## [0.1.2] - 2026-12-10

- The package is under the MIT license.

## [0.1.1] - 2026-12-09

- The package for machine learning is called mlkit in the texts of this one.

## [0.1.0] - 2026-12-09

- First release: tables from CSV files, filters, sorting, groups, joins, missing values and statistics.
