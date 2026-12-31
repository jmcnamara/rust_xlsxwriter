// Workbook unit tests.
//
// SPDX-License-Identifier: MIT OR Apache-2.0
//
// Copyright 2022-2027, John McNamara, jmcnamara@cpan.org

#[cfg(test)]
mod workbook_tests {

    use crate::{test_functions::xml_to_vec, XlsxError};
    use crate::{xmlwriter, CalculationMode, Table, Workbook};
    use pretty_assertions::assert_eq;

    #[test]
    fn test_assemble() {
        let mut workbook = Workbook::default();
        workbook.add_worksheet();

        workbook.assemble_xml_file();

        let got = xmlwriter::cursor_to_str(&workbook.writer);
        let got = xml_to_vec(got);

        let expected = xml_to_vec(
            r#"
            <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
            <workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
              <fileVersion appName="xl" lastEdited="4" lowestEdited="4" rupBuild="4505"/>
              <workbookPr defaultThemeVersion="124226"/>
              <bookViews>
                <workbookView xWindow="240" yWindow="15" windowWidth="16095" windowHeight="9660"/>
              </bookViews>
              <sheets>
                <sheet name="Sheet1" sheetId="1" r:id="rId1"/>
              </sheets>
              <calcPr calcId="124519" fullCalcOnLoad="1"/>
            </workbook>
            "#,
        );

        assert_eq!(expected, got);
    }

    #[test]
    fn test_define_name() {
        let mut workbook = Workbook::default();

        // Test invalid defined names.
        let names = vec![
            ".foo",           // Invalid start character.
            "foo bar",        // Space in name
            "Foo,",           // Invalid character ','.
            "Foo/",           // Invalid character '/'.
            "Foo[",           // Invalid character '['.
            "Foo]",           // Invalid character ']'.
            "Foo'",           // Invalid character "'".
            "Foo\"bar",       // Invalid character '"'.
            "Foo:",           // Invalid character ':'.
            "Foo*",           // Invalid character '*'.
            "Sheet1!Foo!Bar", // Invalid character '!'.
            "",               // Blank name.
            "Sheet1!",        // Blank name.
            "!Foo",           // Starts with !.
            "'A!B'Sales",     // Malformed: missing "!" after quoted sheet name.
            "'A!B",           // Malformed: unclosed sheet name quote.
            "'!",             // Malformed: string too short after quote.
            "!",              // Malformed: delimiter only.
        ];

        for name in names {
            let result = workbook.define_name(name, "");
            assert!(
                matches!(result, Err(XlsxError::NameError(_, _))),
                "for name '{name}'"
            );
        }
    }

    #[test]
    fn test_define_name_with_quoted_sheet_name() {
        let mut workbook = Workbook::default();

        // Test local defined names on sheet names that require quoting,
        // including sheet names with the "!" delimiter or escaped quotes.
        let _ = workbook.add_worksheet().set_name("Sheet 1").unwrap();
        let _ = workbook.add_worksheet().set_name("A!B").unwrap();
        let _ = workbook.add_worksheet().set_name("It's").unwrap();

        workbook.define_name("'Sheet 1'!Sales", "=1").unwrap();
        workbook.define_name("'A!B'!Sales", "=2").unwrap();
        workbook.define_name("'It''s'!Sales", "=3").unwrap();

        let result = workbook.save_to_buffer();

        assert!(result.is_ok());
    }

    #[test]
    fn duplicate_worksheets() {
        let mut workbook = Workbook::default();

        let _ = workbook.add_worksheet().set_name("Foo").unwrap();
        let _ = workbook.add_worksheet().set_name("Foo").unwrap();

        let result = workbook.save_to_buffer();
        assert!(matches!(result, Err(XlsxError::SheetnameReused(_))));
    }

    #[test]
    fn duplicate_worksheets_case_insensitive() {
        let mut workbook = Workbook::default();

        let _ = workbook.add_worksheet().set_name("Foo").unwrap();
        let _ = workbook.add_worksheet().set_name("foo").unwrap();

        let result = workbook.save_to_buffer();
        assert!(matches!(result, Err(XlsxError::SheetnameReused(_))));
    }

    #[test]
    fn test_duplicate_table_names() {
        let mut workbook = Workbook::default();
        let worksheet = workbook.add_worksheet();

        let mut table = Table::new().set_name("Foo");

        worksheet.add_table(0, 0, 9, 9, &table).unwrap();

        table = table.set_name("foo");
        worksheet.add_table(10, 10, 19, 19, &table).unwrap();

        let result = workbook.prepare_names();

        assert!(matches!(result, Err(XlsxError::NameReused(_))));
    }

    #[test]
    fn test_duplicate_defined_names() {
        let mut workbook = Workbook::default();

        // Duplicate global defined names. The check is case insensitive.
        workbook.define_name("Foo", "=Sheet1!$A$1").unwrap();
        workbook.define_name("foo", "=Sheet1!$B$1").unwrap();

        let result = workbook.prepare_names();

        assert!(matches!(result, Err(XlsxError::NameReused(_))));
    }

    #[test]
    fn test_duplicate_local_defined_names() {
        let mut workbook = Workbook::default();

        // Duplicate local defined names in the same worksheet scope.
        workbook.define_name("Sheet1!Foo", "=Sheet1!$A$1").unwrap();
        workbook.define_name("Sheet1!foo", "=Sheet1!$B$1").unwrap();

        let result = workbook.prepare_names();

        assert!(matches!(result, Err(XlsxError::NameReused(_))));
    }

    #[test]
    fn test_non_duplicate_defined_names() {
        let mut workbook = Workbook::default();

        // Global and local defined names are in different worksheet scopes and
        // shouldn't conflict.
        workbook.define_name("Foo", "=Sheet1!$A$1").unwrap();
        workbook.define_name("Sheet1!Foo", "=Sheet1!$B$1").unwrap();
        workbook.define_name("Sheet2!Foo", "=Sheet2!$A$1").unwrap();

        let result = workbook.prepare_names();

        assert!(result.is_ok());
    }

    #[test]
    fn test_duplicate_table_and_defined_name() {
        let mut workbook = Workbook::default();

        // Table names share the workbook namespace with global defined names.
        workbook.define_name("Foo", "=Sheet1!$A$1").unwrap();

        let worksheet = workbook.add_worksheet();
        let table = Table::new().set_name("foo");
        worksheet.add_table(0, 0, 9, 9, &table).unwrap();

        let result = workbook.prepare_names();

        assert!(matches!(result, Err(XlsxError::NameReused(_))));
    }

    #[test]
    fn test_table_name_and_local_defined_name() {
        let mut workbook = Workbook::default();

        // Table names conflict with defined names in any scope, including sheet
        // local defined names.
        workbook.define_name("Sheet1!Foo", "=Sheet1!$A$1").unwrap();

        let worksheet = workbook.add_worksheet();
        let table = Table::new().set_name("Foo");
        worksheet.add_table(0, 0, 9, 9, &table).unwrap();

        let result = workbook.prepare_names();

        assert!(matches!(result, Err(XlsxError::NameReused(_))));
    }

    #[test]
    fn non_xml_theme() {
        let mut workbook = Workbook::default();
        let theme_file = "tests/input/themes/empty.xml";

        let result = workbook.use_custom_theme(theme_file);

        assert!(matches!(result, Err(XlsxError::ThemeError(_))));
    }

    #[test]
    fn image_gradient_fills_in_theme() {
        let mut workbook = Workbook::default();
        let theme_file = "tests/input/themes/civic.xml";

        let result = workbook.use_custom_theme(theme_file);

        assert!(matches!(result, Err(XlsxError::ThemeError(_))));
    }

    #[test]
    fn no_theme_file_in_zip() {
        let mut workbook = Workbook::default();
        let theme_file = "tests/input/themes/no_theme.zip";

        let result = workbook.use_custom_theme(theme_file);

        assert!(matches!(result, Err(XlsxError::ThemeError(_))));
    }

    #[test]
    fn duplicate_custom_ui() {
        let mut workbook = Workbook::default();
        let custom_ui = "tests/input/custom_ui/customUI14-01.xml";

        workbook.add_custom_ui(custom_ui).unwrap();
        let result = workbook.add_custom_ui(custom_ui);

        assert!(matches!(result, Err(XlsxError::CustomUiError(_))));
    }

    #[test]
    fn non_custom_ui_xml_file() {
        let mut workbook = Workbook::default();

        let result = workbook.add_custom_ui("tests/input/themes/empty.xml");
        assert!(matches!(result, Err(XlsxError::CustomUiError(_))));

        let result = workbook.add_custom_ui("tests/input/themes/civic.xml");
        assert!(matches!(result, Err(XlsxError::CustomUiError(_))));
    }

    #[test]
    fn custom_ui_part_names() {
        let namespace_2007 = "http://schemas.microsoft.com/office/2006/01/customui";
        let namespace_2010 = "http://schemas.microsoft.com/office/2009/07/customui";

        let test_data = [
            // Check for the Excel 2007 and 2010+ namespaces.
            (format!(r#"<customUI xmlns="{namespace_2007}">"#), Some("customUI")),
            (format!(r#"<customUI xmlns="{namespace_2010}">"#), Some("customUI14")),
            // Check for a declaration, comments and whitespace before the root.
            (
                format!(
                    "\u{feff}<?xml version=\"1.0\"?>\r\n<!-- A comment -->\n <customUI xmlns=\"{namespace_2010}\">"
                ),
                Some("customUI14"),
            ),
            // Check for other attributes and single quotes.
            (
                format!("<customUI onLoad='load' xmlns='{namespace_2007}'>"),
                Some("customUI"),
            ),
            // Check for a namespace prefix.
            (
                format!(r#"<mso:customUI xmlns:mso="{namespace_2010}">"#),
                Some("customUI14"),
            ),
            // Check for a prefix without a matching namespace.
            (format!(r#"<mso:customUI xmlns="{namespace_2010}">"#), None),
            // Check for an unknown namespace.
            (r#"<customUI xmlns="http://example.com/customui">"#.to_string(), None),
            // Check for a missing namespace.
            ("<customUI>".to_string(), None),
            // Check for a different root element.
            (format!(r#"<ribbon xmlns="{namespace_2010}">"#), None),
            // Check for an empty or non-XML file.
            (String::new(), None),
            ("customUI".to_string(), None),
        ];

        for (xml, expected) in test_data {
            assert_eq!(expected, Workbook::custom_ui_part_name(&xml), "{xml}");
        }
    }

    // Test a failure to create a temporary file. The temp dir is removed after
    // it is set to simulate a directory that isn't writable.
    #[test]
    #[cfg(feature = "constant_memory")]
    fn test_tempfile_error() -> Result<(), XlsxError> {
        let tempdir = tempfile::tempdir()?;
        let tempdir_path = tempdir.path().to_path_buf();

        let mut workbook = Workbook::new();
        workbook.set_tempdir(&tempdir_path)?;
        tempdir.close()?;

        let result = workbook.add_worksheet_with_constant_memory();
        assert!(matches!(result, Err(XlsxError::TempFileError(..))));

        let result = workbook.add_worksheet_with_low_memory();
        assert!(matches!(result, Err(XlsxError::TempFileError(..))));

        let result = workbook.new_worksheet_with_constant_memory();
        assert!(matches!(result, Err(XlsxError::TempFileError(..))));

        let result = workbook.new_worksheet_with_low_memory();
        assert!(matches!(result, Err(XlsxError::TempFileError(..))));

        // Failed worksheets shouldn't be added to the workbook.
        assert!(workbook.worksheets.is_empty());
        let worksheet = workbook.add_worksheet();
        assert_eq!("Sheet1", worksheet.name());

        // Standard worksheets don't need a temp file.
        workbook.save_to_buffer()?;

        // A non-existent directory is also an error in set_tempdir().
        let result = workbook.set_tempdir(&tempdir_path);
        assert!(matches!(result, Err(XlsxError::TempFileError(..))));

        // The directory and the underlying IO error are available.
        let Err(error) = result else { unreachable!() };
        let XlsxError::TempFileError(dir, io_error) = &error else {
            unreachable!()
        };
        assert_eq!(&tempdir_path, dir);
        assert_eq!(std::io::ErrorKind::NotFound, io_error.kind());

        // The IO error is also returned as the error source.
        let source = std::error::Error::source(&error)
            .and_then(|source| source.downcast_ref::<std::io::Error>());
        assert_eq!(
            Some(std::io::ErrorKind::NotFound),
            source.map(std::io::Error::kind)
        );

        Ok(())
    }

    // Test a failure to write to the temporary file of a constant memory
    // worksheet. The temp file writer is replaced with a writer to a read-only
    // file to simulate a write error.
    #[test]
    #[cfg(feature = "constant_memory")]
    fn test_tempfile_write_error() -> Result<(), XlsxError> {
        use crate::worksheet::RowWriter;
        use std::fs::File;
        use std::io::BufWriter;

        let tempfile = tempfile::NamedTempFile::new()?;

        // Check for an error from the write that flushes a row.
        let mut workbook = Workbook::new();
        let worksheet = workbook.add_worksheet_with_constant_memory()?;

        let read_only = File::open(tempfile.path())?;
        worksheet.row_writer = Some(RowWriter::TempFile(BufWriter::with_capacity(1, read_only)));

        worksheet.write(0, 0, 1)?;
        let result = worksheet.write(1, 0, 1);
        assert!(matches!(result, Err(XlsxError::IoError(..))));

        // Check for an error from the save when the last rows are flushed.
        let mut workbook = Workbook::new();
        let worksheet = workbook.add_worksheet_with_constant_memory()?;

        let read_only = File::open(tempfile.path())?;
        worksheet.row_writer = Some(RowWriter::TempFile(BufWriter::new(read_only)));

        worksheet.write(0, 0, 1)?;
        worksheet.write(1, 0, 1)?;
        let result = workbook.save_to_buffer();
        assert!(matches!(result, Err(XlsxError::IoError(..))));

        Ok(())
    }

    // Test that "streaming" worksheets create the same xlsx file as "constant
    // memory" worksheets, and "streaming low memory" worksheets the same as
    // "low memory" worksheets, apart from the <dimension> element. The
    // workbook has standard worksheets and a chartsheet around two streaming
    // worksheets, which have objects that require relationships. The first
    // streaming worksheet is finished before the workbook is prepared.
    #[test]
    #[cfg(all(feature = "streaming", feature = "constant_memory"))]
    fn test_streaming_matches_constant_memory() -> Result<(), XlsxError> {
        use crate::{
            Chart, ChartType, Color, ConditionalFormatCell, ConditionalFormatCellRule, Format,
            Image, Note, Table,
        };
        use regex::Regex;
        use std::collections::BTreeMap;
        use std::io::{Read, Write};
        use std::sync::{Arc, Mutex};

        // A writer that shares its data so that it can be read after the
        // streaming save, which takes ownership of the writer.
        #[derive(Clone)]
        struct SharedWriter(Arc<Mutex<Vec<u8>>>);

        impl Write for SharedWriter {
            fn write(&mut self, buf: &[u8]) -> std::io::Result<usize> {
                self.0.lock().unwrap().extend_from_slice(buf);
                Ok(buf.len())
            }

            fn flush(&mut self) -> std::io::Result<()> {
                Ok(())
            }
        }

        let create_xlsx_file = |streaming: bool, low_memory: bool| -> Result<Vec<u8>, XlsxError> {
            let writer = SharedWriter(Arc::new(Mutex::new(vec![])));
            let mut workbook = Workbook::new();
            if streaming {
                workbook.save_to_writer_start(writer.clone())?;
            }

            let bold = Format::new().set_bold();

            let worksheet = workbook.add_worksheet();
            worksheet.write_with_format(0, 0, "Summary", &bold)?;

            let worksheet = match (streaming, low_memory) {
                (true, true) => workbook.add_worksheet_with_low_memory_streaming()?,
                (true, false) => workbook.add_worksheet_with_streaming()?,
                (false, true) => workbook.add_worksheet_with_low_memory()?,
                (false, false) => workbook.add_worksheet_with_constant_memory()?,
            };

            worksheet.set_name("Data")?;
            worksheet.set_column_width(0, 20)?;
            worksheet.set_freeze_panes(1, 0)?;

            worksheet.write_with_format(0, 0, "Name", &bold)?;
            worksheet.write_with_format(0, 1, "Value", &bold)?;
            for row in 1..=20 {
                worksheet.write(row, 0, format!("Item {row}"))?;
                worksheet.write(row, 1, row)?;
            }
            worksheet.write_formula(21, 1, "=SUM(B2:B21)")?;
            worksheet.write_url(22, 0, "https://www.rust-lang.org")?;
            worksheet.merge_range(23, 0, 23, 1, "Merged", &bold)?;

            worksheet.insert_note(1, 0, &Note::new("A note"))?;
            worksheet.insert_image(2, 3, &Image::new("tests/input/images/red.png")?)?;

            let mut chart = Chart::new(ChartType::Column);
            chart.add_series().set_values(("Data", 1, 1, 20, 1));
            worksheet.insert_chart(5, 3, &chart)?;

            worksheet.add_table(30, 0, 33, 1, &Table::new())?;
            for row in 31..=33 {
                worksheet.write(row, 0, "Total")?;
                worksheet.write(row, 1, row)?;
            }

            let conditional_format = ConditionalFormatCell::new()
                .set_rule(ConditionalFormatCellRule::GreaterThan(10))
                .set_format(Format::new().set_font_color(Color::Red));
            worksheet.add_conditional_format(1, 1, 20, 1, &conditional_format)?;

            // Add a second worksheet so that the previous streaming worksheet
            // is finished before the workbook is prepared.
            let worksheet = match (streaming, low_memory) {
                (true, true) => workbook.add_worksheet_with_low_memory_streaming()?,
                (true, false) => workbook.add_worksheet_with_streaming()?,
                (false, true) => workbook.add_worksheet_with_low_memory()?,
                (false, false) => workbook.add_worksheet_with_constant_memory()?,
            };

            worksheet.set_name("Data2")?;
            worksheet.write(0, 0, "More data")?;
            worksheet.write_url(1, 0, "https://crates.io")?;
            worksheet.insert_note(2, 0, &Note::new("Another note"))?;

            let conditional_format = ConditionalFormatCell::new()
                .set_rule(ConditionalFormatCellRule::LessThan(10))
                .set_format(Format::new().set_font_color(Color::Green));
            worksheet.add_conditional_format(3, 0, 3, 0, &conditional_format)?;
            worksheet.write(3, 0, 5)?;

            let chartsheet = workbook.add_chartsheet();
            chartsheet.insert_chart(0, 0, &chart)?;

            let worksheet = workbook.add_worksheet();
            worksheet.write(0, 0, "Notes")?;

            if streaming {
                workbook.save_to_writer_finish()?;
                let data = writer.0.lock().unwrap().clone();
                Ok(data)
            } else {
                workbook.save_to_buffer()
            }
        };

        // Get the xlsx file parts, without the creation time and the dimension
        // element, which isn't written by default for streaming worksheets.
        let xlsx_parts = |data: &[u8]| -> Result<BTreeMap<String, String>, XlsxError> {
            let dimension = Regex::new(r#"<dimension ref="[^"]*"/>"#).unwrap();
            let mut archive = zip::ZipArchive::new(std::io::Cursor::new(data))?;
            let mut parts = BTreeMap::new();

            for i in 0..archive.len() {
                let mut file = archive.by_index(i)?;
                let name = file.name()?.to_string();
                if name == "docProps/core.xml" {
                    continue;
                }

                let mut contents = vec![];
                file.read_to_end(&mut contents)?;
                let contents = String::from_utf8_lossy(&contents);
                let contents = dimension.replace(&contents, "").to_string();

                parts.insert(name, contents);
            }

            Ok(parts)
        };

        for low_memory in [false, true] {
            let expected = xlsx_parts(&create_xlsx_file(false, low_memory)?)?;
            let got = xlsx_parts(&create_xlsx_file(true, low_memory)?)?;

            // Check for the same parts and the same contents in each part.
            assert_eq!(
                expected.keys().collect::<Vec<_>>(),
                got.keys().collect::<Vec<_>>()
            );
            for (name, contents) in &expected {
                assert_eq!(contents, &got[name], "{name}");
            }
        }

        Ok(())
    }

    // Test the "streaming" save methods when they are called out of order.
    #[test]
    #[cfg(feature = "streaming")]
    fn test_streaming_state_errors() -> Result<(), XlsxError> {
        // Check for errors before save_to_writer_start().
        let mut workbook = Workbook::new();

        let result = workbook.add_worksheet_with_streaming();
        assert!(matches!(result, Err(XlsxError::StreamingError(..))));

        let result = workbook.save_to_writer_finish();
        assert!(matches!(result, Err(XlsxError::StreamingError(..))));

        // Check for errors after save_to_writer_start().
        workbook.save_to_writer_start(Vec::new())?;

        let result = workbook.save_to_writer_start(Vec::new());
        assert!(matches!(result, Err(XlsxError::StreamingError(..))));

        let result = workbook.save_to_buffer();
        assert!(matches!(result, Err(XlsxError::StreamingError(..))));

        // Check that more than one streaming worksheet can be added.
        workbook.add_worksheet_with_streaming()?;
        workbook.add_worksheet_with_streaming()?;
        workbook.add_worksheet_with_low_memory_streaming()?;

        // Check for errors after save_to_writer_finish().
        workbook.save_to_writer_finish()?;

        let result = workbook.save_to_writer_finish();
        assert!(matches!(result, Err(XlsxError::StreamingError(..))));

        let result = workbook.save_to_buffer();
        assert!(matches!(result, Err(XlsxError::StreamingError(..))));

        Ok(())
    }

    // Test a "streaming" worksheet that is removed or moved before the save.
    #[test]
    #[cfg(feature = "streaming")]
    fn test_streaming_worksheet_moved() -> Result<(), XlsxError> {
        // Check for an error when the streaming worksheet is removed.
        let mut workbook = Workbook::new();
        workbook.save_to_writer_start(Vec::new())?;
        workbook.add_worksheet_with_streaming()?;

        workbook.worksheets_mut().clear();

        let result = workbook.save_to_writer_finish();
        assert!(matches!(result, Err(XlsxError::StreamingError(..))));

        // Check for an error when the streaming worksheet is moved.
        let mut workbook = Workbook::new();
        workbook.save_to_writer_start(Vec::new())?;
        workbook.add_worksheet_with_streaming()?;
        workbook.add_worksheet();

        workbook.worksheets_mut().swap(0, 1);

        let result = workbook.save_to_writer_finish();
        assert!(matches!(result, Err(XlsxError::StreamingError(..))));

        // Check for an error when a finished streaming worksheet is removed.
        let mut workbook = Workbook::new();
        workbook.save_to_writer_start(Vec::new())?;
        workbook.add_worksheet_with_streaming()?;
        workbook.add_worksheet_with_streaming()?;

        workbook.worksheets_mut().remove(0);

        let result = workbook.save_to_writer_finish();
        assert!(matches!(result, Err(XlsxError::StreamingError(..))));

        // Check for an error when a streaming worksheet is moved before the
        // next one is added.
        let mut workbook = Workbook::new();
        workbook.save_to_writer_start(Vec::new())?;
        workbook.add_worksheet_with_streaming()?;
        workbook.add_worksheet();

        workbook.worksheets_mut().swap(0, 1);

        let result = workbook.add_worksheet_with_streaming();
        assert!(matches!(result, Err(XlsxError::StreamingError(..))));

        Ok(())
    }

    // Test several "streaming" worksheets where the first is finished before
    // the workbook is prepared.
    #[test]
    #[cfg(feature = "streaming")]
    fn test_streaming_multiple_worksheets() -> Result<(), XlsxError> {
        use crate::{Color, ConditionalFormatCell, ConditionalFormatCellRule, Format};
        use std::io::{Read, Write};
        use std::sync::{Arc, Mutex};

        #[derive(Clone)]
        struct SharedWriter(Arc<Mutex<Vec<u8>>>);

        impl Write for SharedWriter {
            fn write(&mut self, buf: &[u8]) -> std::io::Result<usize> {
                self.0.lock().unwrap().extend_from_slice(buf);
                Ok(buf.len())
            }

            fn flush(&mut self) -> std::io::Result<()> {
                Ok(())
            }
        }

        let writer = SharedWriter(Arc::new(Mutex::new(vec![])));
        let mut workbook = Workbook::new();
        workbook.save_to_writer_start(writer.clone())?;

        let red = Format::new().set_font_color(Color::Red);
        let green = Format::new().set_font_color(Color::Green);

        // A standard worksheet with a conditional format before the streaming
        // worksheets, which is prepared after the first one is finished.
        let worksheet = workbook.add_worksheet();
        let conditional_format = ConditionalFormatCell::new()
            .set_rule(ConditionalFormatCellRule::GreaterThan(1))
            .set_format(&green);
        worksheet.add_conditional_format(0, 0, 0, 0, &conditional_format)?;

        let worksheet = workbook.add_worksheet_with_streaming()?;
        let conditional_format = ConditionalFormatCell::new()
            .set_rule(ConditionalFormatCellRule::GreaterThan(1))
            .set_format(&red);
        worksheet.add_conditional_format(0, 0, 0, 0, &conditional_format)?;
        worksheet.write(0, 0, "First")?;
        worksheet.write(1, 0, "Second")?;

        let worksheet = workbook.add_worksheet_with_streaming()?;
        worksheet.write(0, 0, "Other")?;

        // Check that writes to the finished worksheet are ignored.
        let worksheet = workbook.worksheet_from_index(1)?;
        worksheet.write(5, 0, "Ignored")?;

        workbook.save_to_writer_finish()?;

        let data = writer.0.lock().unwrap().clone();
        let mut archive = zip::ZipArchive::new(std::io::Cursor::new(data))?;
        let mut read_part = |name: &str| -> Result<String, XlsxError> {
            let mut contents = String::new();
            archive.by_name(name)?.read_to_string(&mut contents)?;
            Ok(contents)
        };

        let sheet1 = read_part("xl/worksheets/sheet1.xml")?;
        let sheet2 = read_part("xl/worksheets/sheet2.xml")?;
        let sheet3 = read_part("xl/worksheets/sheet3.xml")?;
        let styles = read_part("xl/styles.xml")?;

        // Check for the conditional format indices of the finished worksheet,
        // which are set before the earlier standard worksheet's.
        assert!(sheet2.contains(r#"dxfId="0""#));
        assert!(sheet1.contains(r#"dxfId="1""#));
        let first_dxf = &styles[styles.find("<dxf>").unwrap()..];
        assert!(first_dxf.starts_with(r#"<dxf><font><color rgb="FFFF0000"/>"#));

        // Check for the data in each streaming worksheet.
        assert!(sheet2.contains("Second"));
        assert!(!sheet2.contains("Ignored"));
        assert!(sheet3.contains("Other"));

        Ok(())
    }

    // Test embedded images in a workbook with standard and "constant memory"
    // worksheets. The "constant memory" images get workbook ids when they are
    // written, so they come first, and the standard worksheet images are
    // added after them without duplicates.
    #[test]
    #[cfg(feature = "constant_memory")]
    fn test_embedded_images_constant_memory() -> Result<(), XlsxError> {
        use crate::Image;
        use std::io::Read;

        let red = Image::new("tests/input/images/red.png")?;
        let blue = Image::new("tests/input/images/blue.png")?;
        let yellow = Image::new("tests/input/images/yellow.png")?;

        let mut workbook = Workbook::new();

        let worksheet = workbook.add_worksheet();
        worksheet.embed_image(0, 0, &red)?;
        worksheet.embed_image(1, 0, &yellow)?;

        let worksheet = workbook.add_worksheet_with_constant_memory()?;
        worksheet.embed_image(0, 0, &blue)?;
        worksheet.embed_image(1, 0, &red)?;
        worksheet.embed_image(2, 0, &blue)?;

        let data = workbook.save_to_buffer()?;
        let mut archive = zip::ZipArchive::new(std::io::Cursor::new(data))?;
        let mut read_part = |name: &str| -> Result<String, XlsxError> {
            let mut contents = String::new();
            archive.by_name(name)?.read_to_string(&mut contents)?;
            Ok(contents)
        };

        let sheet1 = read_part("xl/worksheets/sheet1.xml")?;
        let sheet2 = read_part("xl/worksheets/sheet2.xml")?;
        let image_rels = read_part("xl/richData/_rels/richValueRel.xml.rels")?;

        // The images are blue (1) and red (2) from the "constant memory"
        // worksheet, then yellow (3) from the standard worksheet.
        assert!(sheet2.contains(r#"<c r="A1" t="e" vm="1">"#));
        assert!(sheet2.contains(r#"<c r="A2" t="e" vm="2">"#));
        assert!(sheet2.contains(r#"<c r="A3" t="e" vm="1">"#));
        assert!(sheet1.contains(r#"<c r="A1" t="e" vm="2">"#));
        assert!(sheet1.contains(r#"<c r="A2" t="e" vm="3">"#));
        assert_eq!(3, image_rels.matches("<Relationship ").count());

        // Check that the image files are stored in the same order.
        for (i, filename) in ["blue.png", "red.png", "yellow.png"].iter().enumerate() {
            let mut image_data = vec![];
            archive
                .by_name(&format!("xl/media/image{}.png", i + 1))?
                .read_to_end(&mut image_data)?;
            assert_eq!(
                std::fs::read(format!("tests/input/images/{filename}"))?,
                image_data
            );
        }

        Ok(())
    }

    // Test the active and selected worksheets with "streaming" worksheets. The
    // tab selection of a streaming worksheet is written before its data, so a
    // first streaming worksheet is active by default and no other worksheet
    // can be activated once it is written.
    #[test]
    #[cfg(feature = "streaming")]
    fn test_streaming_set_active() -> Result<(), XlsxError> {
        use crate::Worksheet;
        use std::io::{Read, Write};
        use std::sync::{Arc, Mutex};

        #[derive(Clone)]
        struct SharedWriter(Arc<Mutex<Vec<u8>>>);

        impl Write for SharedWriter {
            fn write(&mut self, buf: &[u8]) -> std::io::Result<usize> {
                self.0.lock().unwrap().extend_from_slice(buf);
                Ok(buf.len())
            }

            fn flush(&mut self) -> std::io::Result<()> {
                Ok(())
            }
        }

        // Write 2 rows so that the worksheet header is written.
        fn write_rows(worksheet: &mut Worksheet) -> Result<(), XlsxError> {
            worksheet.write(0, 0, 1)?;
            worksheet.write(1, 0, 1)?;
            Ok(())
        }

        // Create a streaming workbook and return the numbers of the worksheets
        // with a selected tab and the index of the active worksheet.
        fn selected_tabs(
            create: impl FnOnce(&mut Workbook) -> Result<(), XlsxError>,
        ) -> Result<(Vec<usize>, u16), XlsxError> {
            let writer = SharedWriter(Arc::new(Mutex::new(vec![])));
            let mut workbook = Workbook::new();
            workbook.save_to_writer_start(writer.clone())?;
            create(&mut workbook)?;
            let num_worksheets = workbook.worksheets.len();
            workbook.save_to_writer_finish()?;

            let data = writer.0.lock().unwrap().clone();
            let mut archive = zip::ZipArchive::new(std::io::Cursor::new(data))?;
            let mut selected = vec![];
            for i in 1..=num_worksheets {
                let mut contents = String::new();
                archive
                    .by_name(&format!("xl/worksheets/sheet{i}.xml"))?
                    .read_to_string(&mut contents)?;
                if contents.contains(r#"tabSelected="1""#) {
                    selected.push(i);
                }
            }

            Ok((selected, workbook.active_tab))
        }

        // A first streaming worksheet is active by default.
        let result = selected_tabs(|workbook| {
            write_rows(workbook.add_worksheet_with_streaming()?)?;
            workbook.add_worksheet();
            Ok(())
        })?;
        assert_eq!((vec![1], 0), result);

        // A later worksheet can't be activated once it is written.
        let result = selected_tabs(|workbook| {
            write_rows(workbook.add_worksheet_with_streaming()?)?;
            let worksheet = workbook.add_worksheet();
            assert!(!worksheet.can_be_active);
            worksheet.set_active(true);
            assert!(!worksheet.active);
            Ok(())
        })?;
        assert_eq!((vec![1], 0), result);

        // The default can be turned off before the data is written.
        let result = selected_tabs(|workbook| {
            let worksheet = workbook.add_worksheet_with_streaming()?;
            worksheet.set_active(false);
            write_rows(worksheet)?;
            workbook.add_worksheet().set_active(true);
            Ok(())
        })?;
        assert_eq!((vec![2], 1), result);

        // It can't be turned off after the data is written.
        let result = selected_tabs(|workbook| {
            let worksheet = workbook.add_worksheet_with_streaming()?;
            write_rows(worksheet)?;
            worksheet.set_active(false);
            Ok(())
        })?;
        assert_eq!((vec![1], 0), result);

        // A later streaming worksheet can be activated if the first worksheet
        // isn't a streaming worksheet.
        let result = selected_tabs(|workbook| {
            workbook.add_worksheet();
            let worksheet = workbook.add_worksheet_with_streaming()?;
            worksheet.set_active(true);
            write_rows(worksheet)?;
            Ok(())
        })?;
        assert_eq!((vec![2], 1), result);

        // A second streaming worksheet can't be activated since the first one
        // is finished, and written as active, when the second one is added.
        let result = selected_tabs(|workbook| {
            write_rows(workbook.add_worksheet_with_streaming()?)?;
            let worksheet = workbook.add_worksheet_with_streaming()?;
            worksheet.set_active(true);
            write_rows(worksheet)?;
            Ok(())
        })?;
        assert_eq!((vec![1], 0), result);

        // An activated worksheet added with push_worksheet() is deactivated.
        let result = selected_tabs(|workbook| {
            write_rows(workbook.add_worksheet_with_streaming()?)?;
            let mut worksheet = Worksheet::new();
            worksheet.set_active(true);
            workbook.push_worksheet(worksheet);
            Ok(())
        })?;
        assert_eq!((vec![1], 0), result);

        // A worksheet added before the streaming worksheet is written can be
        // activated but the streaming worksheet takes precedence at save.
        let result = selected_tabs(|workbook| {
            workbook.add_worksheet_with_streaming()?;
            workbook.add_worksheet().set_active(true);
            write_rows(workbook.worksheet_from_index(0)?)?;
            Ok(())
        })?;
        assert_eq!((vec![1], 0), result);

        // Streaming worksheets can be selected before the data is written.
        let result = selected_tabs(|workbook| {
            workbook.add_worksheet();
            let worksheet = workbook.add_worksheet_with_streaming()?;
            worksheet.set_selected(true);
            write_rows(worksheet)?;
            let worksheet = workbook.add_worksheet_with_streaming()?;
            write_rows(worksheet)?;
            worksheet.set_selected(true);
            Ok(())
        })?;
        assert_eq!((vec![1, 2], 0), result);

        // Chartsheets also can't be activated after an active streaming
        // worksheet is written.
        let mut workbook = Workbook::new();
        workbook.save_to_writer_start(Vec::new())?;
        write_rows(workbook.add_worksheet_with_streaming()?)?;
        assert!(!workbook.add_chartsheet().can_be_active);

        Ok(())
    }

    // Test the VBA codename of a "streaming" worksheet in a xlsm file.
    #[test]
    #[cfg(feature = "streaming")]
    fn test_streaming_vba_codename() -> Result<(), XlsxError> {
        let mut workbook = Workbook::new();
        workbook.add_vba_project("tests/input/macros/vbaProject01.bin")?;
        workbook.add_worksheet();
        workbook.save_to_writer_start(Vec::new())?;

        // Check for the default codename before the worksheet data is written.
        let worksheet = workbook.add_worksheet_with_streaming()?;
        assert_eq!(Some("Sheet2".to_string()), worksheet.vba_codename);

        worksheet.write(0, 0, 1)?;
        worksheet.write(1, 0, 1)?;
        workbook.save_to_writer_finish()?;

        Ok(())
    }

    // Test set_used_range() for "streaming" worksheets.
    #[test]
    #[cfg(feature = "streaming")]
    fn test_streaming_set_used_range() -> Result<(), XlsxError> {
        let mut workbook = Workbook::new();
        workbook.save_to_writer_start(Vec::new())?;
        let worksheet = workbook.add_worksheet_with_streaming()?;

        // Check for errors in the range parameters.
        let result = worksheet.set_used_range(0, 0, 1_048_576, 0);
        assert!(matches!(result, Err(XlsxError::RowColumnLimitError)));

        let result = worksheet.set_used_range(2, 0, 1, 0);
        assert!(matches!(result, Err(XlsxError::RowColumnOrderError)));

        // Check that data outside the range isn't an error.
        worksheet.set_used_range(1, 1, 2, 2)?;
        worksheet.write(1, 1, 1)?;
        worksheet.write(3, 3, 1)?;

        // Check that the range is ignored for non-streaming worksheets.
        let worksheet = workbook.add_worksheet();
        worksheet.set_used_range(0, 0, 0, 0)?;
        worksheet.write(1, 1, 1)?;

        Ok(())
    }

    // Test errors from the "streaming" writer. The writer fails after a set
    // number of bytes to simulate an error at different stages of the save.
    #[test]
    #[cfg(feature = "streaming")]
    fn test_streaming_write_errors() -> Result<(), XlsxError> {
        use std::io::Write;
        use std::sync::{Arc, Mutex};

        // A writer that fails after a number of bytes. The byte count is
        // shared so that it can be read after the writer is moved.
        #[derive(Clone)]
        struct FailingWriter {
            written: Arc<Mutex<usize>>,
            limit: usize,
        }

        impl Write for FailingWriter {
            fn write(&mut self, buf: &[u8]) -> std::io::Result<usize> {
                let mut written = self.written.lock().unwrap();
                if *written + buf.len() > self.limit {
                    return Err(std::io::Error::other("write failed"));
                }
                *written += buf.len();
                Ok(buf.len())
            }

            fn flush(&mut self) -> std::io::Result<()> {
                Ok(())
            }
        }

        let failing_writer = |limit: usize| FailingWriter {
            written: Arc::new(Mutex::new(0)),
            limit,
        };

        // Check for an error when the worksheet file is started.
        let mut workbook = Workbook::new();
        workbook.save_to_writer_start(failing_writer(0))?;

        let result = workbook.add_worksheet_with_streaming();
        assert!(matches!(result, Err(XlsxError::ZipError(..))));

        // Get the size of the worksheet file header for the next tests.
        let writer = failing_writer(usize::MAX);
        let mut workbook = Workbook::new();
        workbook.save_to_writer_start(writer.clone())?;
        workbook.add_worksheet_with_streaming()?;
        let header_size = *writer.written.lock().unwrap();

        // Check for an error when rows are written.
        let mut workbook = Workbook::new();
        workbook.save_to_writer_start(failing_writer(header_size))?;
        let worksheet = workbook.add_worksheet_with_streaming()?;

        let mut result = Ok(&mut *worksheet);
        for row in 0..100_000 {
            result = worksheet.write(row, 0, row);
            if result.is_err() {
                break;
            }
        }
        assert!(matches!(result, Err(XlsxError::IoError(..))));

        // Check for an error when the save is finished.
        let mut workbook = Workbook::new();
        workbook.save_to_writer_start(failing_writer(header_size))?;
        let worksheet = workbook.add_worksheet_with_streaming()?;
        worksheet.write(0, 0, "Hello")?;

        let result = workbook.save_to_writer_finish();
        assert!(matches!(result, Err(XlsxError::ZipError(..))));

        Ok(())
    }

    // Test that use_zip_large_file() is applied to a "streaming" save when it
    // is called before save_to_writer_start(), and ignored after it.
    #[test]
    #[cfg(feature = "streaming")]
    fn test_streaming_zip_large_file() -> Result<(), XlsxError> {
        use std::io::Write;
        use std::sync::{Arc, Mutex};

        #[derive(Clone)]
        struct SharedWriter(Arc<Mutex<Vec<u8>>>);

        impl Write for SharedWriter {
            fn write(&mut self, buf: &[u8]) -> std::io::Result<usize> {
                self.0.lock().unwrap().extend_from_slice(buf);
                Ok(buf.len())
            }

            fn flush(&mut self) -> std::io::Result<()> {
                Ok(())
            }
        }

        let file_size = |large_file: Option<bool>| -> Result<usize, XlsxError> {
            let writer = SharedWriter(Arc::new(Mutex::new(vec![])));
            let mut workbook = Workbook::new();

            if large_file == Some(true) {
                workbook.use_zip_large_file(true);
            }

            workbook.save_to_writer_start(writer.clone())?;

            if large_file == Some(false) {
                workbook.use_zip_large_file(true);
            }

            let worksheet = workbook.add_worksheet_with_streaming()?;
            worksheet.write(0, 0, "Hello")?;
            workbook.save_to_writer_finish()?;

            let size = writer.0.lock().unwrap().len();
            Ok(size)
        };

        let default_size = file_size(None)?;

        // Check for the larger Zip64 file when set before the save starts.
        assert!(file_size(Some(true))? > default_size);

        // Check that the option is ignored when set after the save starts.
        assert_eq!(default_size, file_size(Some(false))?);

        Ok(())
    }

    // Test the zip compression level for the xlsx container.
    #[test]
    fn test_zip_compression_level() -> Result<(), XlsxError> {
        use crate::Image;

        let create_workbook = |level: Option<u8>| -> Result<Workbook, XlsxError> {
            let mut workbook = Workbook::new();
            if let Some(level) = level {
                workbook.set_zip_compression_level(level);
            }

            let worksheet = workbook.add_worksheet();
            for row in 0..1000 {
                worksheet.write(row, 0, "Hello")?;
                worksheet.write(row, 1, row)?;
            }

            // Binary files are stored uncompressed and shouldn't be affected
            // by the compression level.
            let image = Image::new("tests/input/images/red.png")?;
            worksheet.insert_image(0, 3, &image)?;

            Ok(workbook)
        };

        // Out of range values are ignored.
        let mut workbook = create_workbook(Some(0))?;
        assert_eq!(None, workbook.zip_compression_level);
        let default_size = workbook.save_to_buffer()?.len();

        let workbook = create_workbook(Some(10))?;
        assert_eq!(None, workbook.zip_compression_level);

        // The default level is 6.
        let mut workbook = create_workbook(Some(6))?;
        assert_eq!(default_size, workbook.save_to_buffer()?.len());

        let mut workbook = create_workbook(Some(1))?;
        assert_eq!(Some(1), workbook.zip_compression_level);
        let fast_size = workbook.save_to_buffer()?.len();

        let mut workbook = create_workbook(Some(9))?;
        assert_eq!(Some(9), workbook.zip_compression_level);
        let best_size = workbook.save_to_buffer()?.len();

        assert!(best_size < fast_size);

        Ok(())
    }

    #[test]
    fn test_write_calc_pr() {
        let mut workbook = Workbook::default();

        workbook.write_calc_pr();

        let got = xmlwriter::cursor_to_str(&workbook.writer);
        let expected = r#"<calcPr calcId="124519" fullCalcOnLoad="1"/>"#;

        assert_eq!(expected, got);
    }

    #[test]
    fn test_write_calc_pr_auto() {
        let mut workbook = Workbook::default();
        workbook.set_calculation_mode(CalculationMode::Automatic);

        workbook.write_calc_pr();

        let got = xmlwriter::cursor_to_str(&workbook.writer);
        let expected = r#"<calcPr calcId="124519" fullCalcOnLoad="1"/>"#;

        assert_eq!(expected, got);
    }

    #[test]
    fn test_write_calc_pr_manual() {
        let mut workbook = Workbook::default();
        workbook.set_calculation_mode(CalculationMode::Manual);

        workbook.write_calc_pr();

        let got = xmlwriter::cursor_to_str(&workbook.writer);
        let expected = r#"<calcPr calcId="124519" calcMode="manual" calcOnSave="0"/>"#;

        assert_eq!(expected, got);
    }

    #[test]
    fn test_write_calc_pr_auto_except_tables() {
        let mut workbook = Workbook::default();
        workbook.set_calculation_mode(CalculationMode::Partial);

        workbook.write_calc_pr();

        let got = xmlwriter::cursor_to_str(&workbook.writer);
        let expected = r#"<calcPr calcId="124519" calcMode="autoNoTable" fullCalcOnLoad="1"/>"#;

        assert_eq!(expected, got);
    }

    #[test]
    fn test_write_calc_pr_iterations_default() {
        let mut workbook = Workbook::default();
        workbook.set_calculation_iterations(100, 0.001);

        workbook.write_calc_pr();

        let got = xmlwriter::cursor_to_str(&workbook.writer);
        let expected = r#"<calcPr calcId="124519" fullCalcOnLoad="1" iterate="1"/>"#;

        assert_eq!(expected, got);
    }

    #[test]
    fn test_write_calc_pr_iterations_non_default() {
        let mut workbook = Workbook::default();
        workbook.set_calculation_iterations(50, 0.01);

        workbook.write_calc_pr();

        let got = xmlwriter::cursor_to_str(&workbook.writer);
        let expected = r#"<calcPr calcId="124519" fullCalcOnLoad="1" iterate="1" iterateCount="50" iterateDelta="0.01"/>"#;

        assert_eq!(expected, got);
    }

    #[test]
    fn test_write_calc_pr_iterations_manual() {
        let mut workbook = Workbook::default();
        workbook.set_calculation_mode(CalculationMode::Manual);
        workbook.set_calculation_iterations(100, 0.001);

        workbook.write_calc_pr();

        let got = xmlwriter::cursor_to_str(&workbook.writer);
        let expected = r#"<calcPr calcId="124519" calcMode="manual" iterate="1" calcOnSave="0"/>"#;

        assert_eq!(expected, got);
    }

    #[test]
    fn test_write_calc_pr_iterations_small_change() {
        let mut workbook = Workbook::default();
        workbook.set_calculation_mode(CalculationMode::Manual);
        workbook.set_calculation_iterations(100, 0.0001);

        workbook.write_calc_pr();

        let got = xmlwriter::cursor_to_str(&workbook.writer);
        let expected = r#"<calcPr calcId="124519" calcMode="manual" iterate="1" iterateDelta="1E-4" calcOnSave="0"/>"#;

        assert_eq!(expected, got);
    }

    #[test]
    fn test_write_calc_pr_iterations_invalid() {
        let mut workbook = Workbook::default();

        // Check for invalid values that are ignored.
        workbook.set_calculation_iterations(0, 0.001);
        workbook.set_calculation_iterations(32768, 0.001);
        workbook.set_calculation_iterations(100, -0.001);
        workbook.set_calculation_iterations(100, f64::NAN);
        workbook.set_calculation_iterations(100, f64::INFINITY);

        workbook.write_calc_pr();

        let got = xmlwriter::cursor_to_str(&workbook.writer);
        let expected = r#"<calcPr calcId="124519" fullCalcOnLoad="1"/>"#;

        assert_eq!(expected, got);
    }

    #[test]
    fn test_write_workbook_view_tab_ratio() {
        let mut workbook = Workbook::default();
        workbook.set_tab_ratio(50);
        workbook.first_sheet = 1;
        workbook.active_tab = 2;

        workbook.write_workbook_view();

        let got = xmlwriter::cursor_to_str(&workbook.writer);
        let expected = r#"<workbookView xWindow="240" yWindow="15" windowWidth="16095" windowHeight="9660" tabRatio="500" firstSheet="1" activeTab="2"/>"#;

        assert_eq!(expected, got);
    }

    #[test]
    fn test_write_workbook_view_tab_ratio_out_of_range() {
        let mut workbook = Workbook::default();
        workbook.set_tab_ratio(101);

        workbook.write_workbook_view();

        let got = xmlwriter::cursor_to_str(&workbook.writer);
        let expected =
            r#"<workbookView xWindow="240" yWindow="15" windowWidth="16095" windowHeight="9660"/>"#;

        assert_eq!(expected, got);
    }

    #[test]
    fn test_write_sheets_with_escapes() {
        let mut workbook = Workbook::new();
        workbook.add_worksheet().set_name("a_x0041_b").unwrap();

        workbook.write_sheets();

        let got = xmlwriter::cursor_to_str(&workbook.writer);
        let got = xml_to_vec(got);

        let expected = xml_to_vec(
            r#"
            <sheets>
              <sheet name="a_x005f_x0041_b" sheetId="1" r:id="rId1"/>
            </sheets>
            "#,
        );

        assert_eq!(expected, got);
    }

    #[test]
    fn test_write_defined_names_with_escapes() {
        let mut workbook = Workbook::new();
        workbook.define_name("a_x0041_b", "=Sheet1!$A$1").unwrap();
        workbook.defined_names = workbook.user_defined_names.clone();

        workbook.write_defined_names();

        let got = xmlwriter::cursor_to_str(&workbook.writer);
        let got = xml_to_vec(got);

        let expected = xml_to_vec(
            r#"
            <definedNames>
              <definedName name="a_x005f_x0041_b">Sheet1!$A$1</definedName>
            </definedNames>
            "#,
        );

        assert_eq!(expected, got);
    }
}
