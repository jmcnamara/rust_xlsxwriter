// SPDX-License-Identifier: MIT OR Apache-2.0
//
// Copyright 2022-2026, John McNamara, jmcnamara@cpan.org

//! An example of writing a large worksheet in "streaming" mode.
//!
//! The worksheet cell data is written to the output file as it is added. This
//! allows the file to be streamed to a consumer, such as a web client, which
//! can read the file while it is being created.

use rust_xlsxwriter::{Format, Workbook, XlsxError};
use std::fs::File;

fn main() -> Result<(), XlsxError> {
    let mut workbook = Workbook::new();
    let bold = Format::new().set_bold();

    // Start the streaming save to the output file.
    workbook.save_to_writer_start(File::create("streaming.xlsx")?)?;

    let worksheet = workbook.add_worksheet_with_streaming()?;

    // Worksheet configuration should be done before writing any cell data.
    worksheet.set_column_width(0, 12)?;
    worksheet.set_freeze_panes(1, 0)?;

    // Write a header and some largish sample data.
    worksheet.write_row_with_format(0, 0, ["Id", "Amount"], &bold)?;
    for row in 1..100_000 {
        worksheet.write(row, 0, row)?;
        worksheet.write(row, 1, row * 2)?;
    }

    // Finish the streaming save and write the rest of the file.
    workbook.save_to_writer_finish()?;

    Ok(())
}
