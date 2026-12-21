// SPDX-License-Identifier: MIT OR Apache-2.0
//
// Copyright 2022-2026, John McNamara, jmcnamara@cpan.org

//! An example of autofitting the columns of a worksheet in "streaming" mode.
//!
//! The standard `Worksheet::autofit()` method doesn't work in "streaming" mode
//! because the column widths need to be set before the data is written and the
//! data is required to calculate the widths. A chicken-and-egg problem.
//!
//! As a workaround the column widths can be calculated manually from the data
//! before it is written and set using the
//! `Worksheet::set_column_autofit_width()` method. Different types of
//! calculations are shown below for different types of data but the main
//! calculation is done with the `cell_autofit_width()` function.
//!
//! An added complication is that numbers and dates may have number formats
//! applied to them and this needs to be taken into account when calculating the
//! widths. A more robust solution to this would be to use the `ssfmt` crate.
//!
//! Note: if you have several thousand rows of data, calculating the widths for
//! all the cells may be slow or you may not have all the data in memory.
//! Instead you could calculate the widths for just the first 200 rows since
//! that is generally all that is visible in the worksheet and should contain
//! representative data.

use rust_xlsxwriter::{cell_autofit_width, ExcelDateTime, Format, Workbook, XlsxError};
use std::fs::File;

fn main() -> Result<(), XlsxError> {
    let mut workbook = Workbook::new();

    //
    // Some sample data for the worksheet.
    //
    let cities = [
        "Addis Ababa",
        "Buenos Aires",
        "Cairo",
        "Dhaka",
        "Edinburgh",
        "Freetown",
        "Georgetown",
        "Helsinki",
        "Islamabad",
        "Jakarta",
    ];

    let amounts = [
        1045.237, 130.563, 1789.904, 562.318, 2312.562, 874.65, 1503.729, 318.046, 2047.381,
        699.172,
    ];

    let dates = [
        ExcelDateTime::from_ymd(2027, 1, 14)?,
        ExcelDateTime::from_ymd(2027, 2, 3)?,
        ExcelDateTime::from_ymd(2027, 3, 27)?,
        ExcelDateTime::from_ymd(2027, 4, 9)?,
        ExcelDateTime::from_ymd(2027, 5, 21)?,
        ExcelDateTime::from_ymd(2027, 6, 30)?,
        ExcelDateTime::from_ymd(2027, 7, 6)?,
        ExcelDateTime::from_ymd(2027, 8, 18)?,
        ExcelDateTime::from_ymd(2027, 9, 11)?,
        ExcelDateTime::from_ymd(2027, 10, 25)?,
    ];

    // Create some number formats for the columns.
    let currency_format = Format::new().set_num_format("$#,##0.00");
    let date_format = Format::new().set_num_format("dddd, dd mmmm, yyyy");

    //
    // Calculate the autofit widths before the data is written.
    //

    // 1. For the strings, find the maximum string width.
    let city_width = cities.iter().map(|s| cell_autofit_width(s)).max().unwrap();

    // 2. For the numbers we find the maximum value but we also need to emulate
    // the "$#,##0.00" number format. To do this we format the number with 2
    // decimal places, add a "$", and a "," for every thousand. The commas don't
    // have to be in the correct position since we only need the string width.
    let max_amount = amounts.iter().copied().fold(f64::MIN, f64::max);
    let mut amount_string = format!("${max_amount:.2}");
    let mut thousands = max_amount.trunc() as u64 / 1000;
    while thousands > 0 {
        amount_string.push(',');
        thousands /= 1000;
    }
    let amount_width = cell_autofit_width(&amount_string);

    // 3. For the dates, we just assume the longest possible string for the
    // date format.
    let date_width = cell_autofit_width("Wednesday, 30 September, 2027");

    // Start the streaming save to the output file.
    workbook.save_to_writer_start(File::create("streaming_autofit.xlsx")?)?;

    let worksheet = workbook.add_worksheet_with_streaming()?;

    // Worksheet configuration should be done before writing any cell data.
    worksheet.set_column_format(1, &currency_format)?;
    worksheet.set_column_format(2, &date_format)?;

    // Set the column widths as if they were autofitted.
    worksheet.set_column_autofit_width(0, city_width)?;
    worksheet.set_column_autofit_width(1, amount_width)?;
    worksheet.set_column_autofit_width(2, date_width)?;

    // Write the data row by row. The unformatted data takes the column format.
    for (row, ((city, amount), date)) in (0..).zip(cities.iter().zip(amounts).zip(dates)) {
        worksheet.write(row, 0, *city)?;
        worksheet.write(row, 1, amount)?;
        worksheet.write_datetime(row, 2, date)?;
    }

    // Finish the streaming save and write the rest of the file.
    workbook.save_to_writer_finish()?;

    Ok(())
}
