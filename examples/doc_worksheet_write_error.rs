// SPDX-License-Identifier: MIT OR Apache-2.0
//
// Copyright 2022-2027, John McNamara, jmcnamara@cpan.org

//! The following example demonstrates writing error values to a worksheet.

use rust_xlsxwriter::{CellError, Workbook, XlsxError};

fn main() -> Result<(), XlsxError> {
    let mut workbook = Workbook::new();

    // Add a worksheet to the workbook.
    let worksheet = workbook.add_worksheet();

    worksheet.write_error(0, 0, CellError::NA)?;
    worksheet.write_error(1, 0, CellError::Div0)?;

    workbook.save("worksheet.xlsx")?;

    Ok(())
}
