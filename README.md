# dataframe

A [QBNex](https://github.com/thirawat27/QBNex) package for tables of named columns
(numbers or text), like a pandas DataFrame: CSV files, filters, sorting, group by,
merge, missing values, and statistics.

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
| `bas/` | The BASIC module |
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

GPL-3.0-or-later ([LICENSE](LICENSE)), with the QBNex Compiled Program Exception
([LICENSE-EXCEPTION.txt](LICENSE-EXCEPTION.txt)): a program you write that imports dataframe is
yours, and you may license and sell it under any terms without publishing its source. The library
uses no other Rust crate.
