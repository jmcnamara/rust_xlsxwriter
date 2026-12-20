// SPDX-License-Identifier: MIT OR Apache-2.0
//
// Copyright 2022-2026, John McNamara, jmcnamara@cpan.org

//! An example of writing two large worksheets in "streaming" mode, and a
//! standard "in memory" worksheet.
//!
//! The streamed worksheets can be read by a consumer, such as a web client,
//! while they are being created. The "in memory" worksheet is written after the
//! streaming worksheets are finished, but since it is small it will be
//! effectively streamed as well.

use rust_xlsxwriter::{Format, Workbook, XlsxError};
use std::fs::File;

fn main() -> Result<(), XlsxError> {
    let mut workbook = Workbook::new();
    let bold = Format::new().set_bold();

    // Start the streaming save to the output file.
    workbook.save_to_writer_start(File::create("streaming_multiple.xlsx")?)?;

    // Standard worksheets are written when the save is finished.
    let summary = workbook.add_worksheet();
    summary.set_name("Summary")?;
    summary.set_column_width(0, 14)?;
    summary.write(0, 0, "Number of rows:")?;
    summary.write(0, 1, 10_000)?;

    // These streaming worksheets will be sent to the consumer as they are
    // created. However, they will appear in the workbook in the order they
    // are added. So the "Summary" worksheet above will still appear first.
    for name in ["North", "South"] {
        // Adding a new streaming worksheet finishes the previous streaming worksheet.
        let worksheet = workbook.add_worksheet_with_streaming()?;
        worksheet.set_name(name)?;

        // Worksheet configuration should be done before writing any cell data.
        worksheet.set_column_width(0, 12)?;
        worksheet.set_freeze_panes(1, 0)?;

        // Write a header and some largish sample data.
        worksheet.write_row_with_format(0, 0, ["Id", "Amount"], &bold)?;
        for row in 1..=10_000 {
            worksheet.write(row, 0, row)?;
            worksheet.write(row, 1, row * 2)?;
        }
    }

    // Finish the streaming save and write the rest of the file.
    workbook.save_to_writer_finish()?;

    Ok(())
}
