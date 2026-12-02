/// Module that enriches Varuvo order exports to be useful when Ellen is
/// doing administrative work after receiving the delivery.
///
/// It works in two steps:
/// 1. `parse_export` reads the order lines from a Varuvo export, looking up
///    the columns we need by their header name.
/// 2. `build_workbook` writes those lines to a fresh workbook that:
///    - only retains useful columns
///    - has actual VAT percentages (high vs low bracket)
///    - adds subtotal (AVP × aantal), VAT, and total (subtotal + VAT) per row
///    - sums quantity, subtotal, VAT, and total over all rows
///
/// Splitting it up lets the web page show (and adjust) the lines before
/// exporting only a selection of them.
use std::io::Cursor;

use anyhow::{anyhow, Result};
use calamine::{open_workbook_from_rs, Data, DataType, Reader, Xlsx};
use rust_xlsxwriter::{Format, Formula, Workbook, Worksheet};
use serde::{Deserialize, Serialize};

/// A single order line of the export.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct Line {
    pub art_nr: String,
    pub merk: String,
    pub omschrijving: String,
    pub inhoud: String,
    /// Price per item (AVP) as charged by the shop, excluding VAT.
    pub avp: f64,
    /// VAT rate as a fraction, e.g. 0.21.
    pub btw: f64,
    pub aantal: f64,
}

fn vat_rate(s: &str) -> Option<f64> {
    match s.trim() {
        "BTW Laag" => Some(0.09),
        "BTW Hoog" => Some(0.21),
        _ => None,
    }
}

fn as_string(cell: Option<&Data>) -> String {
    match cell {
        None | Some(Data::Empty) => String::new(),
        Some(Data::Float(f)) if f.fract() == 0.0 => format!("{}", *f as i64),
        Some(c) => c.to_string().trim().to_string(),
    }
}

fn as_number(cell: Option<&Data>) -> Option<f64> {
    match cell? {
        Data::String(s) => s.trim().replace(',', ".").parse().ok(),
        c => c.as_f64(),
    }
}

/// Read the order lines from a Varuvo export.
pub fn parse_export<T: AsRef<[u8]>>(cursor: Cursor<T>) -> Result<Vec<Line>> {
    let mut wb: Xlsx<_> =
        open_workbook_from_rs(cursor).map_err(|e| anyhow!("Failed to open workbook: {e}"))?;

    let range = wb
        .worksheet_range("Worksheet")
        .map_err(|e| anyhow!("Couldn't find the worksheet: {e}"))?;

    let mut rows = range.rows();
    let headers = rows
        .next()
        .ok_or_else(|| anyhow!("Couldn't find any headers"))?;
    let col = |name: &str| headers.iter().position(|h| as_string(Some(h)) == name);
    let required = |name: &str| col(name).ok_or_else(|| anyhow!("Missing column {name}"));

    let c_art_nr = required("Art. nr.")?;
    let c_merk = col("Merk");
    let c_omschrijving = col("Omschrijving");
    let c_inhoud = col("Inhoud");
    let c_avp = required("AVP")?;
    let c_btw = required("BTW")?;
    let c_aantal = required("Aantal")?;

    let mut lines = Vec::new();
    for row in rows {
        let get = |c: Option<usize>| c.and_then(|c| row.get(c));

        // Rows without an article number (e.g. the trailing totals row) are
        // not order lines.
        let art_nr = as_string(row.get(c_art_nr));
        if art_nr.is_empty() {
            continue;
        }

        let btw_label = as_string(row.get(c_btw));
        let btw = vat_rate(&btw_label)
            .ok_or_else(|| anyhow!("Unknown BTW value {btw_label:?} for article {art_nr}"))?;

        lines.push(Line {
            art_nr,
            merk: as_string(get(c_merk)),
            omschrijving: as_string(get(c_omschrijving)),
            inhoud: as_string(get(c_inhoud)),
            // Not DIP: that's not what the shop bills.
            avp: as_number(row.get(c_avp)).unwrap_or(0.0),
            btw,
            aantal: as_number(row.get(c_aantal)).unwrap_or(0.0),
        });
    }

    Ok(lines)
}

const HEADERS: [&str; 10] = [
    "Art. nr.",
    "Merk",
    "Omschrijving",
    "Inhoud",
    "AVP",
    "BTW",
    "Aantal",
    "Subtotaal",
    "BTW totaal",
    "Totaal",
];

/// Excel column letter of the column with the given header.
fn letter(header: &str) -> char {
    let i = HEADERS
        .iter()
        .position(|h| *h == header)
        .expect("header exists");
    (b'A' + i as u8) as char
}

fn write_formula(
    sheet: &mut Worksheet,
    row: u32,
    header: &str,
    formula: String,
    format: &Format,
) -> Result<(), rust_xlsxwriter::XlsxError> {
    let col = letter(header) as u16 - 'A' as u16;
    sheet.write_formula_with_format(row, col, Formula::new(formula), format)?;
    Ok(())
}

/// Number of characters of an amount formatted as "€#,##0.00".
fn currency_width(amount: f64) -> usize {
    let digits = format!("{:.0}", amount.abs().trunc()).len();
    let separators = (digits - 1) / 3;
    let sign = usize::from(amount < 0.0);
    // "€" + integer digits + thousands separators + ".00"
    1 + sign + digits + separators + 3
}

/// Write the given order lines to a new workbook with computed columns.
pub fn build_workbook(lines: &[Line]) -> Result<Vec<u8>> {
    let mut target = Workbook::new();
    let sheet = target.add_worksheet();
    // Force recalculation of formulas in LibreOffice.
    // See https://bugs.documentfoundation.org/show_bug.cgi?id=144819
    sheet.set_formula_result_default("");

    let bold = Format::new().set_bold();
    let currency = Format::new().set_num_format("€#,##0.00");
    let currency_bold = currency.clone().set_bold();
    let percent = Format::new().set_num_format("0%");

    for (i, h) in HEADERS.iter().enumerate() {
        sheet.write_string_with_format(0, i as u16, *h, &bold)?;
    }

    let (avp, btw, aantal) = (letter("AVP"), letter("BTW"), letter("Aantal"));
    let (sub, btw_tot, tot) = (letter("Subtotaal"), letter("BTW totaal"), letter("Totaal"));

    for (i, line) in lines.iter().enumerate() {
        let row = i as u32 + 1;
        // Account for 1-based row count in Excel.
        let r = row + 1;

        match line.art_nr.parse::<f64>() {
            Ok(n) => sheet.write_number(row, 0, n)?,
            Err(_) => sheet.write_string(row, 0, &line.art_nr)?,
        };
        sheet.write_string(row, 1, &line.merk)?;
        sheet.write_string(row, 2, &line.omschrijving)?;
        sheet.write_string(row, 3, &line.inhoud)?;
        sheet.write_number_with_format(row, 4, line.avp, &currency)?;
        sheet.write_number_with_format(row, 5, line.btw, &percent)?;
        sheet.write_number(row, 6, line.aantal)?;

        // Prices in the export exclude VAT, so VAT comes on top.
        write_formula(sheet, row, "Subtotaal", format!("={avp}{r}*{aantal}{r}"), &currency)?;
        write_formula(sheet, row, "BTW totaal", format!("={sub}{r}*{btw}{r}"), &currency)?;
        write_formula(sheet, row, "Totaal", format!("={sub}{r}+{btw_tot}{r}"), &currency)?;
    }

    // Sums of all lines, in the row right below them.
    let sum_row = lines.len() as u32 + 1;
    let last = lines.len() + 1;
    for (header, c) in [("Aantal", aantal), ("Subtotaal", sub), ("BTW totaal", btw_tot), ("Totaal", tot)] {
        let format = if header == "Aantal" { &bold } else { &currency_bold };
        write_formula(sheet, sum_row, header, format!("=SUM({c}2:{c}{last})"), format)?;
    }

    sheet.autofit();

    // Autofit can't see formula results, which are only computed when the file
    // is opened, so the sums would show up as "###". Widen the sum columns to
    // fit the totals, which are the widest values in those columns.
    let subtotal: f64 = lines.iter().map(|l| l.avp * l.aantal).sum();
    let btw_total: f64 = lines.iter().map(|l| l.avp * l.aantal * l.btw).sum();
    let quantity: f64 = lines.iter().map(|l| l.aantal).sum();
    for (header, chars) in [
        ("Aantal", quantity.round().to_string().len()),
        ("Subtotaal", currency_width(subtotal)),
        ("BTW totaal", currency_width(btw_total)),
        ("Totaal", currency_width(subtotal + btw_total)),
    ] {
        let col = letter(header) as u16 - 'A' as u16;
        // Some slack for the bold font and cell padding.
        let width = chars.max(header.len()) as f64 + 3.0;
        sheet.set_column_width(col, width)?;
    }

    target
        .save_to_buffer()
        .map_err(|e| anyhow!("Failed to write xlsx to buffer: {e}"))
}

#[cfg(test)]
mod tests {
    use super::*;

    /// Build an export-like workbook from rows of cells.
    fn export(headers: &[&str], rows: &[Vec<Data>]) -> Vec<u8> {
        let mut wb = Workbook::new();
        let sheet = wb.add_worksheet().set_name("Worksheet").unwrap();
        for (c, h) in headers.iter().enumerate() {
            sheet.write_string(0, c as u16, *h).unwrap();
        }
        for (r, row) in rows.iter().enumerate() {
            for (c, cell) in row.iter().enumerate() {
                let (r, c) = (r as u32 + 1, c as u16);
                match cell {
                    Data::String(s) => sheet.write_string(r, c, s).unwrap(),
                    Data::Float(f) => sheet.write_number(r, c, *f).unwrap(),
                    _ => sheet,
                };
            }
        }
        wb.save_to_buffer().unwrap()
    }

    fn s(v: &str) -> Data {
        Data::String(v.to_string())
    }

    #[test]
    fn parses_current_export_format() {
        let headers = [
            "Art. nr.", "Status", "Merk", "Omschrijving", "Inhoud", "EAN code", "DIP", "BTW",
            "AVP", "Aantal", "Subtotaal DIP",
        ];
        let rows = vec![
            vec![
                Data::Float(802429.0), s("Verzonden"), s("Lima"), s("Lima Udon bio"),
                s("250 gram"), s("'5411788041195"), Data::Float(3.02), s("BTW Laag"),
                Data::Float(3.01), Data::Float(2.0), Data::Float(6.04),
            ],
            vec![
                Data::Float(289230.0), s("Verzonden"), s("Weleda"), s("Weleda bodylotion"),
                Data::Empty, s("'3596200056192"), Data::Float(9.71), s("BTW Hoog"),
                Data::Float(7.28), Data::Float(1.0), Data::Float(9.71),
            ],
            // Totals row, without an article number.
            vec![
                Data::Empty, Data::Empty, Data::Empty, Data::Empty, Data::Empty, Data::Empty,
                Data::Empty, Data::Empty, Data::Empty, Data::Empty, Data::Float(15.75),
            ],
        ];

        let lines = parse_export(Cursor::new(export(&headers, &rows))).unwrap();

        assert_eq!(
            lines,
            vec![
                Line {
                    art_nr: "802429".into(),
                    merk: "Lima".into(),
                    omschrijving: "Lima Udon bio".into(),
                    inhoud: "250 gram".into(),
                    avp: 3.01,
                    btw: 0.09,
                    aantal: 2.0,
                },
                Line {
                    art_nr: "289230".into(),
                    merk: "Weleda".into(),
                    omschrijving: "Weleda bodylotion".into(),
                    inhoud: "".into(),
                    avp: 7.28,
                    btw: 0.21,
                    aantal: 1.0,
                },
            ]
        );
    }

    #[test]
    fn parses_repository_test_file() {
        let data = std::fs::read(concat!(env!("CARGO_MANIFEST_DIR"), "/test.xlsx")).unwrap();
        let lines = parse_export(Cursor::new(data)).unwrap();
        assert!(!lines.is_empty());
        assert!(lines.iter().all(|l| l.avp > 0.0 && l.aantal > 0.0));
    }

    #[test]
    fn builds_workbook_from_lines() {
        let line = Line {
            art_nr: "1".into(),
            merk: "M".into(),
            omschrijving: "O".into(),
            inhoud: "".into(),
            avp: 1.5,
            btw: 0.21,
            aantal: 2.0,
        };
        let bytes = build_workbook(&[line.clone(), line]).unwrap();

        let mut wb: Xlsx<_> = open_workbook_from_rs(Cursor::new(bytes)).unwrap();
        let formulas = wb.worksheet_formula("Sheet1").unwrap();
        // Row 2: subtotal, VAT and total formulas; row 4: sums.
        assert_eq!(formulas.get_value((1, 7)).unwrap(), "E2*G2");
        assert_eq!(formulas.get_value((1, 8)).unwrap(), "H2*F2");
        assert_eq!(formulas.get_value((1, 9)).unwrap(), "H2+I2");
        assert_eq!(formulas.get_value((3, 7)).unwrap(), "SUM(H2:H3)");
    }
}
