// SPDX-License-Identifier: MIT OR Apache-2.0
//
// Copyright 2022-2027, John McNamara, jmcnamara@cpan.org

//! The following example demonstrates enabling iterative calculation in a
//! workbook, so that Excel can calculate formulas with a circular reference.

use rust_xlsxwriter::{Workbook, XlsxError};

fn main() -> Result<(), XlsxError> {
    let mut workbook = Workbook::new();

    let worksheet = workbook.add_worksheet();

    // Write two formulas that refer to each other, a circular reference.
    worksheet.write_formula(0, 0, "=100+A2")?;
    worksheet.write_formula(1, 0, "=A1*0.1")?;

    // Allow Excel to calculate the circular reference, with the default
    // limits.
    workbook.set_calculation_iterations(100, 0.001);

    workbook.save("workbook.xlsx")?;

    Ok(())
}
