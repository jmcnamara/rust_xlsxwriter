// Test case for the outer shadow of chart elements: the element that is
// written for `ChartFormat::set_shadow()`.
//
// SPDX-License-Identifier: MIT OR Apache-2.0

use std::io::{Cursor, Read};

use rust_xlsxwriter::{
    Chart, ChartFormat, ChartPoint, ChartShadow, ChartSolidFill, ChartType, Workbook, XlsxError,
};

// The XML of the first chart of a workbook.
fn chart_xml(workbook: &mut Workbook) -> Result<String, XlsxError> {
    let buffer = workbook.save_to_buffer()?;
    let mut archive = zip::ZipArchive::new(Cursor::new(buffer)).unwrap();
    let mut xml = String::new();
    archive
        .by_name("xl/charts/chart1.xml")
        .unwrap()
        .read_to_string(&mut xml)
        .unwrap();
    Ok(xml)
}

#[test]
fn chart_shadow_on_a_series_and_on_points() -> Result<(), XlsxError> {
    let mut workbook = Workbook::new();
    let worksheet = workbook.add_worksheet();
    worksheet.write(0, 0, 45)?;
    worksheet.write(1, 0, 55)?;

    let shadow = ChartShadow::new()
        .set_blur(4.5)
        .set_distance(1.5)
        .set_direction(90)
        .set_transparency(37)
        .clone();
    let mut chart = Chart::new(ChartType::Pie);
    chart
        .add_series()
        .set_values("Sheet1!$A$1:$A$2")
        .set_points(&[
            ChartPoint::new().set_format(
                ChartFormat::new()
                    .set_solid_fill(ChartSolidFill::new().set_color("#91BD30"))
                    .set_shadow(&shadow),
            ),
            ChartPoint::new().set_format(ChartFormat::new().set_shadow(&ChartShadow::new())),
        ]);
    worksheet.insert_chart(0, 2, &chart)?;

    let xml = chart_xml(&mut workbook)?;
    // After the fill (and the line), as Excel writes it.
    assert!(xml.contains(concat!(
        r#"<a:solidFill><a:srgbClr val="91BD30"/></a:solidFill>"#,
        r#"<a:effectLst><a:outerShdw blurRad="57150" dist="19050" dir="5400000" algn="ctr" rotWithShape="0">"#,
        r#"<a:srgbClr val="000000"><a:alpha val="63000"/></a:srgbClr></a:outerShdw></a:effectLst></c:spPr>"#
    )));
    // The defaults: Excel's "Offset: Bottom Right".
    assert!(xml.contains(concat!(
        r#"<c:spPr><a:effectLst><a:outerShdw blurRad="50800" dist="38100" dir="2700000" algn="ctr" rotWithShape="0">"#,
        r#"<a:srgbClr val="000000"><a:alpha val="40000"/></a:srgbClr></a:outerShdw></a:effectLst></c:spPr>"#
    )));
    Ok(())
}

#[test]
fn chart_without_a_shadow_has_no_effects() -> Result<(), XlsxError> {
    let mut workbook = Workbook::new();
    let worksheet = workbook.add_worksheet();
    worksheet.write(0, 0, 1)?;
    let mut chart = Chart::new(ChartType::Column);
    chart
        .add_series()
        .set_values("Sheet1!$A$1:$A$1")
        .set_format(ChartSolidFill::new().set_color("#FF0000"));
    worksheet.insert_chart(0, 2, &chart)?;

    assert!(!chart_xml(&mut workbook)?.contains("a:effectLst"));
    Ok(())
}
