// SPDX-License-Identifier: MIT OR Apache-2.0
//
// Copyright 2022-2027, John McNamara, jmcnamara@cpan.org

//! The following example demonstrates writing formatted error values to a
//! worksheet.

use rust_xlsxwriter::{CellError, Format, Workbook, XlsxError};

fn main() -> Result<(), XlsxError> {
    let mut workbook = Workbook::new();

    let bold = Format::new().set_bold();

    // Add a worksheet to the workbook.
    let worksheet = workbook.add_worksheet();

    worksheet.write_error_with_format(0, 0, CellError::NA, &bold)?;
    worksheet.write_error_with_format(1, 0, CellError::Div0, &bold)?;

    workbook.save("worksheet.xlsx")?;

    Ok(())
}
