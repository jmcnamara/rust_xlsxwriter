// chart unit tests.
//
// SPDX-License-Identifier: MIT OR Apache-2.0
//
// Copyright 2022-2027, John McNamara, jmcnamara@cpan.org

#[cfg(test)]
mod chart_tests {

    use crate::chart::{
        Chart, ChartAxisCrossing, ChartFont, ChartRange, ChartSeries, ChartTitle, ChartTrendline,
        ChartTrendlineType, ChartType, XlsxError,
    };
    use crate::test_functions::xml_to_vec;
    use crate::{xmlwriter, ChartRangeCacheDataType};
    use pretty_assertions::assert_eq;

    #[test]
    fn test_validation() {
        // Check for chart without series.
        let mut chart = Chart::new(ChartType::Scatter);
        let result = chart.validate();
        assert!(matches!(result, Err(XlsxError::ChartError(_))));

        // Check for chart with empty series.
        let mut chart = Chart::new(ChartType::Scatter);
        let series = ChartSeries::new();
        chart.push_series(&series);
        let result = chart.validate();
        assert!(matches!(result, Err(XlsxError::ChartError(_))));

        // Check for Scatter chart with empty categories.
        let mut chart = Chart::new(ChartType::Scatter);
        chart.add_series().set_values("Sheet1!$B$1:$B$3");
        let result = chart.validate();
        assert!(matches!(result, Err(XlsxError::ChartError(_))));

        // Check the value range for rows reversed.
        let mut chart = Chart::new(ChartType::Scatter);
        chart
            .add_series()
            .set_categories("Sheet1!$A$1:$A$3")
            .set_values("Sheet1!$B$3:$B$1");
        let result = chart.validate();
        assert!(matches!(result, Err(XlsxError::ChartError(_))));

        // Check the value range for rows reversed.
        let mut chart = Chart::new(ChartType::Scatter);
        chart
            .add_series()
            .set_categories("Sheet1!$A$1:$A$3")
            .set_values("Sheet1!$C$1:$B$3");
        let result = chart.validate();
        assert!(matches!(result, Err(XlsxError::ChartError(_))));

        // Check the value range for row out of range.
        let mut chart = Chart::new(ChartType::Scatter);
        chart
            .add_series()
            .set_categories("Sheet1!$A$1:$A$3")
            .set_values("Sheet1!$B$1:$B$1048577");
        let result = chart.validate();
        assert!(matches!(result, Err(XlsxError::ChartError(_))));

        // Check the value range for col out of range.
        let mut chart = Chart::new(ChartType::Scatter);
        chart
            .add_series()
            .set_categories("Sheet1!$A$1:$A$3")
            .set_values("Sheet1!$B$1:$XFE$10");
        let result = chart.validate();
        assert!(matches!(result, Err(XlsxError::ChartError(_))));

        // Check the category range for validation error.
        let mut chart = Chart::new(ChartType::Scatter);
        chart
            .add_series()
            .set_categories("Sheet1!$A$3:$A$1")
            .set_values("Sheet1!$B$1:$B$3");
        let result = chart.validate();
        assert!(matches!(result, Err(XlsxError::ChartError(_))));

        // Check for a combined Scatter chart with empty categories.
        let mut scatter_chart = Chart::new(ChartType::Scatter);
        scatter_chart.add_series().set_values("Sheet1!$B$1:$B$3");
        let mut chart = Chart::new(ChartType::Column);
        chart.add_series().set_values("Sheet1!$A$1:$A$3");
        chart.combine(&scatter_chart);
        let result = chart.validate();
        assert!(matches!(result, Err(XlsxError::ChartError(_))));

        // Check for a valid combined Scatter chart.
        let mut scatter_chart = Chart::new(ChartType::Scatter);
        scatter_chart
            .add_series()
            .set_categories("Sheet1!$A$1:$A$3")
            .set_values("Sheet1!$B$1:$B$3");
        let mut chart = Chart::new(ChartType::Column);
        chart.add_series().set_values("Sheet1!$A$1:$A$3");
        chart.combine(&scatter_chart);
        let result = chart.validate();
        assert!(result.is_ok());
    }

    #[test]
    fn test_trendline_validation() {
        // Check for the Polynomial trendline order range.
        for (order, is_ok) in [(1, false), (2, true), (6, true), (7, false)] {
            let mut chart = Chart::new(ChartType::Line);
            chart
                .add_series()
                .set_values("Sheet1!$A$1:$A$8")
                .set_trendline(
                    ChartTrendline::new().set_type(ChartTrendlineType::Polynomial(order)),
                );

            assert_eq!(chart.validate().is_ok(), is_ok, "order = {order}");
        }

        // Check for the Moving Average trendline period range.
        for (period, is_ok) in [(1, false), (2, true), (4, true), (255, true)] {
            let mut chart = Chart::new(ChartType::Line);
            chart
                .add_series()
                .set_values("Sheet1!$A$1:$A$256")
                .set_trendline(
                    ChartTrendline::new().set_type(ChartTrendlineType::MovingAverage(period)),
                );

            assert_eq!(chart.validate().is_ok(), is_ok, "period = {period}");
        }

        // Check for the Moving Average trendline period limit of the number of
        // data points minus 1.
        for (period, is_ok) in [(9, true), (10, false), (20, false)] {
            let mut chart = Chart::new(ChartType::Line);
            chart
                .add_series()
                .set_values("Sheet1!$A$1:$A$10")
                .set_trendline(
                    ChartTrendline::new().set_type(ChartTrendlineType::MovingAverage(period)),
                );

            assert_eq!(chart.validate().is_ok(), is_ok, "period = {period}");
        }

        // Check that the data point limit isn't applied to formula string ranges.
        let mut chart = Chart::new(ChartType::Line);
        chart
            .add_series()
            .set_values("=(Sheet1!$A$1:$A$2,Sheet1!$A$5:$A$6)")
            .set_trendline(ChartTrendline::new().set_type(ChartTrendlineType::MovingAverage(20)));

        assert!(chart.validate().is_ok());
    }

    #[test]
    fn test_assemble() {
        let mut series1 = ChartSeries::new();

        let mut range1 = ChartRange::new_from_range("Sheet1", 0, 0, 4, 0);
        range1.set_cache(&["1", "2", "3", "4", "5"], ChartRangeCacheDataType::Number);

        let mut range2 = ChartRange::new_from_range("Sheet1", 0, 1, 4, 1);
        range2.set_cache(&["2", "4", "6", "8", "10"], ChartRangeCacheDataType::Number);

        let mut range3 = ChartRange::new_from_string("Sheet1!$A$1:$A$5");
        range3.set_cache(&["1", "2", "3", "4", "5"], ChartRangeCacheDataType::Number);

        let mut range4 = ChartRange::new_from_string("Sheet1!$C$1:$C$5");
        range4.set_cache(
            &["3", "6", "9", "12", "15"],
            ChartRangeCacheDataType::Number,
        );

        series1.set_categories(&range1).set_values(&range2);

        let mut series2 = ChartSeries::new();
        series2.set_categories(&range3).set_values(&range4);

        let mut chart = Chart::new(ChartType::Bar);
        chart.push_series(&series1).push_series(&series2);

        chart.set_axis_ids(64052224, 64055552);

        chart.assemble_xml_file();

        let got = xmlwriter::cursor_to_str(&chart.writer);
        let got = xml_to_vec(got);

        let expected = xml_to_vec(
            r#"
                    <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
                    <c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
                    <c:lang val="en-US"/>
                    <c:chart>
                        <c:plotArea>
                        <c:layout/>
                        <c:barChart>
                            <c:barDir val="bar"/>
                            <c:grouping val="clustered"/>
                            <c:ser>
                            <c:idx val="0"/>
                            <c:order val="0"/>
                            <c:cat>
                                <c:numRef>
                                <c:f>Sheet1!$A$1:$A$5</c:f>
                                <c:numCache>
                                    <c:formatCode>General</c:formatCode>
                                    <c:ptCount val="5"/>
                                    <c:pt idx="0">
                                    <c:v>1</c:v>
                                    </c:pt>
                                    <c:pt idx="1">
                                    <c:v>2</c:v>
                                    </c:pt>
                                    <c:pt idx="2">
                                    <c:v>3</c:v>
                                    </c:pt>
                                    <c:pt idx="3">
                                    <c:v>4</c:v>
                                    </c:pt>
                                    <c:pt idx="4">
                                    <c:v>5</c:v>
                                    </c:pt>
                                </c:numCache>
                                </c:numRef>
                            </c:cat>
                            <c:val>
                                <c:numRef>
                                <c:f>Sheet1!$B$1:$B$5</c:f>
                                <c:numCache>
                                    <c:formatCode>General</c:formatCode>
                                    <c:ptCount val="5"/>
                                    <c:pt idx="0">
                                    <c:v>2</c:v>
                                    </c:pt>
                                    <c:pt idx="1">
                                    <c:v>4</c:v>
                                    </c:pt>
                                    <c:pt idx="2">
                                    <c:v>6</c:v>
                                    </c:pt>
                                    <c:pt idx="3">
                                    <c:v>8</c:v>
                                    </c:pt>
                                    <c:pt idx="4">
                                    <c:v>10</c:v>
                                    </c:pt>
                                </c:numCache>
                                </c:numRef>
                            </c:val>
                            </c:ser>
                            <c:ser>
                            <c:idx val="1"/>
                            <c:order val="1"/>
                            <c:cat>
                                <c:numRef>
                                <c:f>Sheet1!$A$1:$A$5</c:f>
                                <c:numCache>
                                    <c:formatCode>General</c:formatCode>
                                    <c:ptCount val="5"/>
                                    <c:pt idx="0">
                                    <c:v>1</c:v>
                                    </c:pt>
                                    <c:pt idx="1">
                                    <c:v>2</c:v>
                                    </c:pt>
                                    <c:pt idx="2">
                                    <c:v>3</c:v>
                                    </c:pt>
                                    <c:pt idx="3">
                                    <c:v>4</c:v>
                                    </c:pt>
                                    <c:pt idx="4">
                                    <c:v>5</c:v>
                                    </c:pt>
                                </c:numCache>
                                </c:numRef>
                            </c:cat>
                            <c:val>
                                <c:numRef>
                                <c:f>Sheet1!$C$1:$C$5</c:f>
                                <c:numCache>
                                    <c:formatCode>General</c:formatCode>
                                    <c:ptCount val="5"/>
                                    <c:pt idx="0">
                                    <c:v>3</c:v>
                                    </c:pt>
                                    <c:pt idx="1">
                                    <c:v>6</c:v>
                                    </c:pt>
                                    <c:pt idx="2">
                                    <c:v>9</c:v>
                                    </c:pt>
                                    <c:pt idx="3">
                                    <c:v>12</c:v>
                                    </c:pt>
                                    <c:pt idx="4">
                                    <c:v>15</c:v>
                                    </c:pt>
                                </c:numCache>
                                </c:numRef>
                            </c:val>
                            </c:ser>
                            <c:axId val="64052224"/>
                            <c:axId val="64055552"/>
                        </c:barChart>
                        <c:catAx>
                            <c:axId val="64052224"/>
                            <c:scaling>
                            <c:orientation val="minMax"/>
                            </c:scaling>
                            <c:axPos val="l"/>
                            <c:numFmt formatCode="General" sourceLinked="1"/>
                            <c:tickLblPos val="nextTo"/>
                            <c:crossAx val="64055552"/>
                            <c:crosses val="autoZero"/>
                            <c:auto val="1"/>
                            <c:lblAlgn val="ctr"/>
                            <c:lblOffset val="100"/>
                        </c:catAx>
                        <c:valAx>
                            <c:axId val="64055552"/>
                            <c:scaling>
                            <c:orientation val="minMax"/>
                            </c:scaling>
                            <c:axPos val="b"/>
                            <c:majorGridlines/>
                            <c:numFmt formatCode="General" sourceLinked="1"/>
                            <c:tickLblPos val="nextTo"/>
                            <c:crossAx val="64052224"/>
                            <c:crosses val="autoZero"/>
                            <c:crossBetween val="between"/>
                        </c:valAx>
                        </c:plotArea>
                        <c:legend>
                        <c:legendPos val="r"/>
                        <c:layout/>
                        </c:legend>
                        <c:plotVisOnly val="1"/>
                    </c:chart>
                    <c:printSettings>
                        <c:headerFooter/>
                        <c:pageMargins b="0.75" l="0.7" r="0.7" t="0.75" header="0.3" footer="0.3"/>
                        <c:pageSetup/>
                    </c:printSettings>
                    </c:chartSpace>

                "#,
        );

        assert_eq!(expected, got);
    }

    #[test]
    fn test_range_from_string() {
        let range_string = "=Sheet1!$A$1:$A$5";
        let range = ChartRange::new_from_string(range_string);
        assert_eq!("Sheet1!$A$1:$A$5", range.formula_string());
        assert_eq!("Sheet1", range.sheet_name);

        let range_string = "Sheet1!$A$1:$A$5";
        let range = ChartRange::new_from_string(range_string);
        assert_eq!("Sheet1!$A$1:$A$5", range.formula_string());
        assert_eq!("Sheet1", range.sheet_name);

        let range_string = "Sheet 1!$A$1:$A$5";
        let range = ChartRange::new_from_string(range_string);
        assert_eq!("'Sheet 1'!$A$1:$A$5", range.formula_string());
        assert_eq!("Sheet 1", range.sheet_name);
    }

    #[test]
    fn test_range_from_string_invalid_cells() {
        // Check for invalid cell references that aren't ranges.
        let range_strings = [
            "Sheet1!A0",
            "Sheet1!A4294967297",
            "Sheet1!CRXQ1",
            "!CRXQ1",
            "Sheet1!A1:A0",
            "Sheet1!A1:B2:C3",
        ];

        for range_string in range_strings {
            let range = ChartRange::new_from_string(range_string);
            assert!(!range.has_data(), "{range_string}");
            assert_eq!(range_string, range.range_string);
        }

        // Check for cell references outside Excel's limits that are ranges but fail validation.
        let range_strings = ["Sheet1!A1048577", "Sheet1!XFE1", "Sheet1!A1:A1048577"];

        for range_string in range_strings {
            let range = ChartRange::new_from_string(range_string);
            assert!(range.has_data(), "{range_string}");
            assert!(range.validate().is_err(), "{range_string}");
        }

        // Check for the range validation error messages.
        let range_errors = [
            (
                "Sheet1!A1:A1048577",
                "Range 'Sheet1!A1:A1048577' has a row greater than the Excel limit of 1048576",
            ),
            (
                "Sheet1!A1:XFE1",
                "Range 'Sheet1!A1:XFE1' has a column greater than the Excel limit of XFD",
            ),
            (
                "Sheet1!A5:A1",
                "Range 'Sheet1!A5:A1' has a first row greater than the last row",
            ),
            (
                "Sheet1!B1:A1",
                "Range 'Sheet1!B1:A1' has a first column greater than the last column",
            ),
        ];

        for (range_string, expected) in range_errors {
            let range = ChartRange::new_from_string(range_string);
            let Err(XlsxError::ChartError(message)) = range.validate() else {
                panic!("Expected a ChartError for {range_string}");
            };
            assert_eq!(expected, message);
        }

        // Check for cell references at Excel's limits.
        let range = ChartRange::new_from_string("Sheet1!XFD1048576");
        assert_eq!("Sheet1!$XFD$1048576", range.formula_string());
        assert!(range.validate().is_ok());

        // Check for a lone quote in the sheet name.
        let range = ChartRange::new_from_string("'!A1");
        assert_eq!("'", range.sheet_name);
    }

    #[test]
    fn test_title_name_with_invalid_range() {
        // Check for titles with invalid ranges that are used as literal names.
        for name in ["Sheet1!A0", "Sheet1!A1048577", "Sheet1!XFE1", "'!A1"] {
            let mut title = ChartTitle::new();
            title.set_name(name);

            assert_eq!(name, title.name);
            assert!(!title.range.has_data(), "{name}");
        }

        // Check for a valid title range.
        let mut title = ChartTitle::new();
        title.set_name("Sheet1!B1");

        assert!(title.name.is_empty());
        assert_eq!("Sheet1!$B$1", title.range.formula_string());
    }

    #[test]
    fn test_write_font_elements_fractional_size() {
        let mut chart = Chart::new(ChartType::Bar);
        let mut font = ChartFont::new();
        font.set_size(1.13);

        chart.write_font_elements("a:defRPr", &font);

        let got = xmlwriter::cursor_to_str(&chart.writer);
        let expected = r#"<a:defRPr sz="113"/>"#;

        assert_eq!(expected, got);
    }

    #[test]
    fn test_write_values_with_escapes() {
        let mut chart = Chart::new(ChartType::Bar);
        let mut title = ChartTitle::new();
        title.name = "a_x0041_b".to_string();

        // Check for escaped _xHHHH_ strings in <c:v> elements.
        chart.write_tx_value(&title);
        chart.write_pt(0, "a_x0041_b");

        let got = xmlwriter::cursor_to_str(&chart.writer);
        let expected = concat!(
            "<c:tx><c:v>a_x005F_x0041_b</c:v></c:tx>",
            r#"<c:pt idx="0"><c:v>a_x005F_x0041_b</c:v></c:pt>"#,
        );

        assert_eq!(expected, got);
    }

    #[test]
    fn test_axis_with_large_and_small_numbers() {
        let mut chart = Chart::new(ChartType::Scatter);

        // Check for the Excel exponent form of very large or small numbers.
        chart
            .y_axis()
            .set_max(1e300)
            .set_min(1e-300)
            .set_major_unit(1e300)
            .set_minor_unit(1e-300)
            .set_crossing(ChartAxisCrossing::AxisValue(1e300));

        assert_eq!("1.0000000000000001E+300", chart.y_axis.max);
        assert_eq!("1E-300", chart.y_axis.min);
        assert_eq!("1.0000000000000001E+300", chart.y_axis.major_unit);
        assert_eq!("1E-300", chart.y_axis.minor_unit);
        assert_eq!("1.0000000000000001E+300", chart.y_axis.crossing.to_string());
    }
}
