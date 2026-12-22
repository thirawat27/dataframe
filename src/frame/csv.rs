//! CSV text to frames and back (RFC 4180: quoted fields, doubled quotes, line breaks inside quotes).

use super::{Col, Frame, fmt_num, parse_number};
use crate::{DfError, Result, bail};

/// The delimiter named by `spec`: empty is a comma; `tab` or `\t` is a tab; otherwise one character.
pub fn delimiter(spec: &str) -> Result<char> {
    match spec {
        "" => Ok(','),
        "tab" | "\\t" | "\t" => Ok('\t'),
        s if s.chars().count() == 1 => Ok(s.chars().next().unwrap_or(',')),
        s => bail!("the delimiter must be one character (or \"tab\"), not '{s}'"),
    }
}

/// Texts that mean "no value" in a data file (the same list pandas uses).
fn is_missing_token(s: &str) -> bool {
    matches!(
        s,
        "" | "NA" | "NaN" | "nan" | "null" | "NULL" | "N/A" | "n/a" | "#N/A" | "#NA" | "#N/A N/A" | "<NA>" | "None" | "-NaN" | "-nan" | "1.#IND" | "-1.#IND" | "1.#QNAN" | "-1.#QNAN"
    )
}

/// True for a whole number a `f64` would change (an id such as 1234567890123456789): neither its
/// exact value nor the text it is written back as is the number in the file.
fn loses_digits(s: &str) -> bool {
    let t = s.trim().trim_start_matches(['+', '-']);
    if t.len() <= 15 || !t.bytes().all(|c| c.is_ascii_digit()) {
        return false;
    }
    let digits = t.trim_start_matches('0');
    t.parse::<f64>().is_ok_and(|v| v != 0.0 && format!("{v:.0}") != digits && format!("{v}") != digits)
}

/// The text of CSV bytes; an error when they are not UTF-8, as the letters would be lost.
pub fn decode(bytes: &[u8]) -> Result<&str> {
    if bytes.starts_with(&[0xff, 0xfe]) || bytes.starts_with(&[0xfe, 0xff]) {
        bail!("the CSV text is UTF-16, not UTF-8 (save it as \"CSV UTF-8\")");
    }
    std::str::from_utf8(bytes).map_err(|e| {
        let line = bytes[..e.valid_up_to()].iter().filter(|&&c| c == b'\n').count() + 1;
        DfError(format!("the CSV text is not UTF-8 (line {line}); it may be in a Windows code page such as Windows-874 (save it as \"CSV UTF-8\")"))
    })
}

/// Splits CSV text into records of fields; blank lines are skipped. `marks` gets, for every
/// field, whether it was quoted.
fn records(text: &str, delim: char, mut marks: Option<&mut Vec<Vec<bool>>>) -> Result<Vec<Vec<String>>> {
    let text = text.strip_prefix('\u{feff}').unwrap_or(text);
    let mut out: Vec<Vec<String>> = Vec::new();
    let mut row: Vec<String> = Vec::new();
    let mut field = String::new();
    let mut in_quote = false;
    let mut quoted = false;
    let mut row_marks: Vec<bool> = Vec::new();
    // a record that has had a quote or a delimiter is not a blank line
    let mut touched = false;
    let mut chars = text.chars().peekable();
    while let Some(c) = chars.next() {
        if in_quote {
            if c == '"' {
                if chars.peek() == Some(&'"') {
                    chars.next();
                    field.push('"');
                } else {
                    in_quote = false;
                }
            } else {
                field.push(c);
            }
            continue;
        }
        match c {
            '"' if field.is_empty() => {
                in_quote = true;
                quoted = true;
                touched = true;
            }
            c if c == delim => {
                row.push(std::mem::take(&mut field));
                if marks.is_some() {
                    row_marks.push(quoted);
                }
                quoted = false;
                touched = true;
            }
            '\r' | '\n' => {
                if c == '\r' && chars.peek() == Some(&'\n') {
                    chars.next();
                }
                if touched || !field.is_empty() {
                    row.push(std::mem::take(&mut field));
                    out.push(std::mem::take(&mut row));
                    if let Some(m) = marks.as_deref_mut() {
                        row_marks.push(quoted);
                        m.push(std::mem::take(&mut row_marks));
                    }
                }
                quoted = false;
                touched = false;
            }
            c => field.push(c),
        }
    }
    if in_quote {
        bail!("the CSV text ends inside a quoted field (a quote is not closed)");
    }
    if touched || !field.is_empty() {
        row.push(field);
        out.push(row);
        if let Some(m) = marks {
            row_marks.push(quoted);
            m.push(row_marks);
        }
    }
    Ok(out)
}

/// Reads CSV text. Columns where every value is a number (or missing) become number columns,
/// the others text; an empty field and the texts NA, NaN, null, N/A, None are missing. A column
/// with a whole number that a number column cannot hold exactly stays text.
///
/// With `sheet` the text comes from the cells of a spreadsheet, where a quoted field is a text
/// cell: it stays text, whatever it looks like. Only beside numbers does N/A still mean missing.
pub fn parse(text: &str, delim: char, header: bool, sheet: bool) -> Result<Frame> {
    let mut marks: Vec<Vec<bool>> = Vec::new();
    let mut recs = records(text, delim, sheet.then_some(&mut marks))?;
    if recs.is_empty() {
        bail!("the CSV text is empty");
    }
    let width = recs.iter().map(Vec::len).max().unwrap_or(0);
    let mut names: Vec<String> = if header {
        let h = recs.remove(0);
        if sheet {
            marks.remove(0);
        }
        if recs.iter().any(|r| r.len() > h.len()) {
            let bad = recs.iter().position(|r| r.len() > h.len()).unwrap_or(0);
            bail!("data row {} has {} fields but the header has {}", bad + 1, recs[bad].len(), h.len());
        }
        h
    } else {
        (0..width).map(|i| format!("col{i}")).collect()
    };
    for (i, n) in names.iter_mut().enumerate() {
        if n.is_empty() {
            *n = format!("Unnamed: {i}");
        }
    }
    // repeated names get .1, .2 like pandas
    for i in 1..names.len() {
        if names[..i].contains(&names[i]) {
            let base = names[i].clone();
            let mut k = 1;
            while names.contains(&format!("{base}.{k}")) {
                k += 1;
            }
            names[i] = format!("{base}.{k}");
        }
    }
    let rows = recs.len();
    let mut cols = Vec::with_capacity(names.len());
    for j in 0..names.len() {
        let cell = |r: usize| recs[r].get(j).map(String::as_str).unwrap_or("");
        let text_cell = |r: usize| sheet && marks[r].get(j) == Some(&true) && !cell(r).is_empty();
        let numeric = (0..rows).all(|r| {
            let s = cell(r);
            is_missing_token(s) || (!text_cell(r) && parse_number(s).is_some() && (sheet || !loses_digits(s)))
        }) && (!(0..rows).any(text_cell) || (0..rows).any(|r| !is_missing_token(cell(r))));
        cols.push(if numeric {
            Col::Num((0..rows).map(|r| if is_missing_token(cell(r)) { f64::NAN } else { parse_number(cell(r)).unwrap_or(f64::NAN) }).collect())
        } else {
            Col::Text((0..rows).map(|r| (text_cell(r) || !is_missing_token(cell(r))).then(|| cell(r).to_string())).collect())
        });
    }
    let mut f = Frame::new(names, cols)?;
    f.nrows = rows;
    Ok(f)
}

fn quote(s: &str, delim: char, out: &mut String) {
    if s.contains(delim) || s.contains(['"', '\n', '\r']) || s.starts_with(' ') || s.ends_with(' ') {
        out.push('"');
        out.push_str(&s.replace('"', "\"\""));
        out.push('"');
    } else {
        out.push_str(s);
    }
}

impl Frame {
    /// The frame as CSV text with a header row (missing values are empty fields; `""` in a frame
    /// of one column, where an empty line would be skipped by the reader).
    pub fn to_csv(&self, delim: char) -> String {
        let mut out = String::new();
        for (i, n) in self.names.iter().enumerate() {
            if i > 0 {
                out.push(delim);
            }
            quote(n, delim, &mut out);
        }
        out.push('\n');
        for r in 0..self.nrows {
            if self.cols.len() == 1 && self.cols[0].is_missing(r) {
                out.push_str("\"\"\n");
                continue;
            }
            for (j, c) in self.cols.iter().enumerate() {
                if j > 0 {
                    out.push(delim);
                }
                match c {
                    Col::Num(v) => out.push_str(&fmt_num(v[r])),
                    Col::Text(v) => {
                        if let Some(s) = &v[r] {
                            quote(s, delim, &mut out);
                        }
                    }
                }
            }
            out.push('\n');
        }
        out
    }

    pub fn read_csv(text: &str, delim: char, header: bool) -> Result<Frame> {
        parse(text, delim, header, false)
    }

    /// The cells of a spreadsheet as CSV text in which the text cells, and only those, are quoted.
    pub fn read_sheet(text: &str, header: bool) -> Result<Frame> {
        parse(text, ',', header, true)
    }

    pub fn read_csv_file(path: &std::path::Path, delim: char, header: bool) -> Result<Frame> {
        let bytes = std::fs::read(path).map_err(|e| DfError(format!("cannot read {}: {e}", path.display())))?;
        let text = decode(&bytes).map_err(|e| DfError(format!("{}: {e}", path.display())))?;
        parse(text, delim, header, false)
    }

    pub fn save_csv(&self, path: &std::path::Path, delim: char) -> Result<()> {
        std::fs::write(path, self.to_csv(delim)).map_err(|e| DfError(format!("cannot write {}: {e}", path.display())))
    }
}
