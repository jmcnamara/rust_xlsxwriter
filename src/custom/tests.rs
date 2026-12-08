// Custom unit tests.
//
// SPDX-License-Identifier: MIT OR Apache-2.0
//
// Copyright 2022-2026, John McNamara, jmcnamara@cpan.org

#[cfg(test)]
mod custom_tests {

    use crate::custom::Custom;
    use crate::{test_functions::xml_to_vec, DocProperties};
    use crate::{xmlwriter, ExcelDateTime};
    use pretty_assertions::assert_eq;

    #[test]
    fn test_assemble1() {
        let mut custom = Custom::new();

        let properties = DocProperties::new().set_custom_property("Checked by", "Adam");

        custom.properties = properties;

        custom.assemble_xml_file();

        let got = xmlwriter::cursor_to_str(&custom.writer);
        let got = xml_to_vec(got);

        let expected = xml_to_vec(
            r#"
            <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
            <Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/custom-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">
              <property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="2" name="Checked by">
                <vt:lpwstr>Adam</vt:lpwstr>
              </property>
            </Properties>
            "#,
        );

        assert_eq!(expected, got);
    }

    #[test]
    fn test_assemble2() {
        let date = ExcelDateTime::from_ymd(2016, 12, 12)
            .unwrap()
            .and_hms(23, 0, 0)
            .unwrap();

        let mut custom = Custom::new();

        let properties = DocProperties::new()
            .set_custom_property("Checked by", "Adam")
            .set_custom_property("Date completed", &date)
            .set_custom_property("Document number", 12345)
            .set_custom_property("Reference", 1.2345)
            .set_custom_property("Source", true)
            .set_custom_property("Status", false)
            .set_custom_property("Department", "Finance")
            .set_custom_property("Group", 1.2345678901234);

        custom.properties = properties;

        custom.assemble_xml_file();

        let got = xmlwriter::cursor_to_str(&custom.writer);
        let got = xml_to_vec(got);

        let expected = xml_to_vec(
            r#"
            <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
            <Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/custom-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">
              <property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="2" name="Checked by">
                <vt:lpwstr>Adam</vt:lpwstr>
              </property>
              <property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="3" name="Date completed">
                <vt:filetime>2016-12-12T23:00:00Z</vt:filetime>
              </property>
              <property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="4" name="Document number">
                <vt:i4>12345</vt:i4>
              </property>
              <property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="5" name="Reference">
                <vt:r8>1.2345</vt:r8>
              </property>
              <property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="6" name="Source">
                <vt:bool>true</vt:bool>
              </property>
              <property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="7" name="Status">
                <vt:bool>false</vt:bool>
              </property>
              <property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="8" name="Department">
                <vt:lpwstr>Finance</vt:lpwstr>
              </property>
              <property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="9" name="Group">
                <vt:r8>1.2345678901234</vt:r8>
              </property>
            </Properties>
            "#,
        );

        assert_eq!(expected, got);
    }

    #[test]
    fn test_assemble_with_escapes() {
        let mut custom = Custom::new();

        let properties = DocProperties::new().set_custom_property("a_x0041_b", "a_x0041_b");

        custom.properties = properties;

        custom.assemble_xml_file();

        let got = xmlwriter::cursor_to_str(&custom.writer);
        let got = xml_to_vec(got);

        let expected = xml_to_vec(
            r#"
            <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
            <Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/custom-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">
              <property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="2" name="a_x005f_x0041_b">
                <vt:lpwstr>a_x005f_x0041_b</vt:lpwstr>
              </property>
            </Properties>
            "#,
        );

        assert_eq!(expected, got);
    }

    #[test]
    fn test_format_r8() {
        // Tests that custom property number/vt:r8 values are formatted correctly.
        let numbers = [
            // Check for numbers that don't need an exponent.
            (0.0, "0"),
            (1.5, "1.5"),
            (-2.25, "-2.25"),
            (0.001, "0.001"),
            (0.0001, "0.0001"),
            (1e14, "100000000000000"),
            (123456789.0, "123456789"),
            // Check for numbers rounded to 15 digits, as in Excel.
            (0.1 + 0.2, "0.3"),
            (1.0 / 3.0, "0.333333333333333"),
            (2.0 / 3.0, "0.666666666666667"),
            (1.0 / 3.0 * 1e15, "333333333333333"),
            (1.0 / 3.0 * 0.001, "0.000333333333333333"),
            (-0.00012345678901234567, "-0.000123456789012346"),
            // Check for large and small numbers that use an exponent.
            (1e15, "1E+15"),
            (1e16, "1E+16"),
            (1e21, "1E+21"),
            (1e22, "1E+22"),
            (-1e21, "-1E+21"),
            (1e-21, "1E-21"),
            (-1.5e-10, "-1.5E-10"),
            (999999999999999.5, "1E+15"),
            (1.0 / 3.0 * 1e16, "3.33333333333333E+15"),
            (1.0 / 3.0 * 0.0001, "3.33333333333333E-05"),
            (1.0 / 3.0 * 0.00001, "3.33333333333333E-06"),
            (1.0 / 3.0 * 1e-300, "3.33333333333333E-301"),
            (-1.0 / 3.0 * 1e300, "-3.33333333333333E+299"),
            (-1234567890123456.8, "-1.23456789012346E+15"),
            (-f64::MIN_POSITIVE, "-2.2250738585072E-308"),
            // Check for numbers that overflow when rounded to 15 digits.
            (f64::MAX, "1.7976931348623E+308"),
            (-f64::MAX, "-1.7976931348623E+308"),
        ];

        for (number, expected) in numbers {
            assert_eq!(expected, Custom::format_r8(number));
        }
    }
}
