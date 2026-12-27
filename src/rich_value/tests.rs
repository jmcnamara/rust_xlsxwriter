// RichValue unit tests.
//
// SPDX-License-Identifier: MIT OR Apache-2.0
//
// Copyright 2022-2026, John McNamara, jmcnamara@cpan.org

#[cfg(test)]
mod rich_value_tests {

    use crate::image::EmbeddedImageRegistry;
    use crate::rich_value::RichValue;
    use crate::rich_value_structure::RichValueStructure;
    use crate::test_functions::xml_to_vec;
    use crate::{xmlwriter, Image};
    use pretty_assertions::assert_eq;

    #[test]
    fn test_assemble_with_escapes() {
        let image = Image::new("tests/input/images/red.png")
            .unwrap()
            .set_alt_text("a_x0041_b");
        let mut registry = EmbeddedImageRegistry::default();
        registry.rich_value_id(&image);

        let mut rich_value = RichValue::new(&registry.values);

        rich_value.assemble_xml_file();

        let got = xmlwriter::cursor_to_str(&rich_value.writer);
        let got = xml_to_vec(got);

        let expected = xml_to_vec(
            r#"
            <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
            <rvData xmlns="http://schemas.microsoft.com/office/spreadsheetml/2017/richdata" count="1">
              <rv s="0">
                <v>0</v>
                <v>5</v>
                <v>a_x005F_x0041_b</v>
              </rv>
            </rvData>
            "#,
        );

        assert_eq!(expected, got);
    }

    #[test]
    fn test_assemble_with_mixed_alt_text() {
        // Check for a structure for each type of image, with and without alt
        // text, in the order they are first used.
        let image1 = Image::new("tests/input/images/red.png").unwrap();
        let image2 = Image::new("tests/input/images/blue.png")
            .unwrap()
            .set_alt_text("Some alt text");
        let image3 = Image::new("tests/input/images/grey.png").unwrap();
        let mut registry = EmbeddedImageRegistry::default();
        registry.rich_value_id(&image1);
        registry.rich_value_id(&image2);
        registry.rich_value_id(&image3);

        let mut rich_value = RichValue::new(&registry.values);

        rich_value.assemble_xml_file();

        let got = xmlwriter::cursor_to_str(&rich_value.writer);
        let got = xml_to_vec(got);

        let expected = xml_to_vec(
            r#"
            <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
            <rvData xmlns="http://schemas.microsoft.com/office/spreadsheetml/2017/richdata" count="3">
              <rv s="0">
                <v>0</v>
                <v>5</v>
              </rv>
              <rv s="1">
                <v>1</v>
                <v>5</v>
                <v>Some alt text</v>
              </rv>
              <rv s="0">
                <v>2</v>
                <v>5</v>
              </rv>
            </rvData>
            "#,
        );

        assert_eq!(expected, got);

        let mut rich_value_structure = RichValueStructure::new(&registry.values);

        rich_value_structure.assemble_xml_file();

        let got = xmlwriter::cursor_to_str(&rich_value_structure.writer);
        let got = xml_to_vec(got);

        let expected = xml_to_vec(
            r#"
            <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
            <rvStructures xmlns="http://schemas.microsoft.com/office/spreadsheetml/2017/richdata" count="2">
              <s t="_localImage">
                <k n="_rvRel:LocalImageIdentifier" t="i"/>
                <k n="CalcOrigin" t="i"/>
              </s>
              <s t="_localImage">
                <k n="_rvRel:LocalImageIdentifier" t="i"/>
                <k n="CalcOrigin" t="i"/>
                <k n="Text" t="s"/>
              </s>
            </rvStructures>
            "#,
        );

        assert_eq!(expected, got);
    }

    #[test]
    fn test_assemble_with_decorative() {
        // Check for a separate value when the same image and alt text is used
        // with a different decorative setting.
        let image1 = Image::new("tests/input/images/red.png")
            .unwrap()
            .set_alt_text("Some alt text");
        let image2 = image1.clone().set_decorative(true);
        let image3 = image1.clone();

        let mut registry = EmbeddedImageRegistry::default();
        assert_eq!(1, registry.rich_value_id(&image1));
        assert_eq!(2, registry.rich_value_id(&image2));
        assert_eq!(1, registry.rich_value_id(&image3));
        assert_eq!(1, registry.images.len());

        let mut rich_value = RichValue::new(&registry.values);

        rich_value.assemble_xml_file();

        let got = xmlwriter::cursor_to_str(&rich_value.writer);
        let got = xml_to_vec(got);

        let expected = xml_to_vec(
            r#"
            <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
            <rvData xmlns="http://schemas.microsoft.com/office/spreadsheetml/2017/richdata" count="2">
              <rv s="0">
                <v>0</v>
                <v>5</v>
                <v>Some alt text</v>
              </rv>
              <rv s="0">
                <v>0</v>
                <v>6</v>
                <v>Some alt text</v>
              </rv>
            </rvData>
            "#,
        );

        assert_eq!(expected, got);
    }
}
