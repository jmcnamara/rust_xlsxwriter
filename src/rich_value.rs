// RichValue - A module for creating the Excel rdrichvalue.xml file.
//
// SPDX-License-Identifier: MIT OR Apache-2.0
//
// Copyright 2022-2027, John McNamara, jmcnamara@cpan.org

mod tests;

use std::io::Cursor;

use crate::image::EmbeddedImage;

use crate::xmlwriter::{
    escape_xml_escapes, xml_data_element_only, xml_declaration, xml_end_tag, xml_start_tag,
};

pub struct RichValue<'a> {
    pub(crate) writer: Cursor<Vec<u8>>,
    pub(crate) embedded_images: &'a [EmbeddedImage],
}

impl RichValue<'_> {
    // -----------------------------------------------------------------------
    // Crate public methods.
    // -----------------------------------------------------------------------

    // Create a new RichValue struct.
    pub(crate) fn new(embedded_images: &[EmbeddedImage]) -> RichValue<'_> {
        let writer = Cursor::new(Vec::with_capacity(2048));

        RichValue {
            writer,
            embedded_images,
        }
    }

    // -----------------------------------------------------------------------
    // XML assembly methods.
    // -----------------------------------------------------------------------

    // Assemble and generate the XML file.
    pub(crate) fn assemble_xml_file(&mut self) {
        xml_declaration(&mut self.writer);

        // Write the <rvData> element.
        self.write_rv_data();

        // Close the final tag.
        xml_end_tag(&mut self.writer, "rvData");
    }

    // Write the <rvData> element.
    fn write_rv_data(&mut self) {
        let attributes = [
            (
                "xmlns",
                "http://schemas.microsoft.com/office/spreadsheetml/2017/richdata".to_string(),
            ),
            ("count", self.embedded_images.len().to_string()),
        ];

        xml_start_tag(&mut self.writer, "rvData", &attributes);

        // Images with and without alt text use different structures, in the
        // order they are first used. See RichValueStructure.
        let first_has_alt_text = self
            .embedded_images
            .first()
            .is_some_and(|value| !value.image.alt_text.is_empty());

        for value in self.embedded_images {
            let has_alt_text = !value.image.alt_text.is_empty();
            let structure = usize::from(has_alt_text != first_has_alt_text);

            // Write the <rv> element.
            self.write_rv(value, structure);
        }
    }

    // Write the <rv> element.
    fn write_rv(&mut self, value: &EmbeddedImage, structure: usize) {
        let image = &value.image;
        let attributes = [("s", structure.to_string())];
        let mut calc_origin = "5";

        if image.decorative {
            calc_origin = "6";
        }

        xml_start_tag(&mut self.writer, "rv", &attributes);

        // Write the <v> element.
        self.write_v(&value.image_index.to_string());
        self.write_v(calc_origin);

        if !image.alt_text.is_empty() {
            self.write_v(&escape_xml_escapes(&image.alt_text));
        }

        xml_end_tag(&mut self.writer, "rv");
    }

    // Write the <v> element.
    fn write_v(&mut self, value: &str) {
        xml_data_element_only(&mut self.writer, "v", value);
    }
}
