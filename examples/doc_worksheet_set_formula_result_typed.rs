// SPDX-License-Identifier: MIT OR Apache-2.0
//
// Copyright 2022-2026, John McNamara, jmcnamara@cpan.org

//! The following example demonstrates manually setting the result of a
//! formula, with its type.

use rust_xlsxwriter::{FormulaResult, Workbook, XlsxError};

fn main() -> Result<(), XlsxError> {
    // Create a new Excel file object.
    let mut workbook = Workbook::new();

    // Add a worksheet to the workbook.
    let worksheet = workbook.add_worksheet();

    // Store the result as text instead of the number 7.
    worksheet
        .write_formula(0, 0, r#"=TEXT(7,"000")"#)?
        .set_formula_result_typed(0, 0, FormulaResult::String("007".to_string()));

    workbook.save("formulas.xlsx")?;

    Ok(())
}
