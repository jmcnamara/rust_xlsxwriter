// RichValueStructure - A module for creating the Excel rdrichvaluestructure.xml file.
//
// SPDX-License-Identifier: MIT OR Apache-2.0
//
// Copyright 2022-2027, John McNamara, jmcnamara@cpan.org

use std::io::Cursor;

use crate::image::EmbeddedImage;

use crate::xmlwriter::{xml_declaration, xml_empty_tag, xml_end_tag, xml_start_tag};

pub struct RichValueStructure {
    pub(crate) writer: Cursor<Vec<u8>>,
    structures: Vec<bool>,
}

impl RichValueStructure {
    // -----------------------------------------------------------------------
    // Crate public methods.
    // -----------------------------------------------------------------------

    // Create a new RichValueStructure struct.
    pub(crate) fn new(embedded_images: &[EmbeddedImage]) -> RichValueStructure {
        let writer = Cursor::new(Vec::with_capacity(2048));

        // Excel uses one structure for images with alt text and another for
        // images without, in the order they are first used.
        let mut structures = vec![];
        for value in embedded_images {
            let has_alt_text = !value.image.alt_text.is_empty();
            if !structures.contains(&has_alt_text) {
                structures.push(has_alt_text);
            }
        }

        RichValueStructure { writer, structures }
    }

    // -----------------------------------------------------------------------
    // XML assembly methods.
    // -----------------------------------------------------------------------

    // Assemble and generate the XML file.
    pub(crate) fn assemble_xml_file(&mut self) {
        xml_declaration(&mut self.writer);

        // Write the <rvStructures> element.
        self.write_rv_structures();

        // Close the final tag.
        xml_end_tag(&mut self.writer, "rvStructures");
    }

    // Write the <rvStructures> element.
    fn write_rv_structures(&mut self) {
        let attributes = [
            (
                "xmlns",
                "http://schemas.microsoft.com/office/spreadsheetml/2017/richdata",
            ),
            ("count", &self.structures.len().to_string()),
        ];

        xml_start_tag(&mut self.writer, "rvStructures", &attributes);

        for has_alt_text in self.structures.clone() {
            // Write the <s> element.
            self.write_s(has_alt_text);
        }
    }

    // Write the <s> element.
    fn write_s(&mut self, has_alt_text: bool) {
        let attributes = [("t", "_localImage")];

        xml_start_tag(&mut self.writer, "s", &attributes);

        // Write the <k> elements.
        self.write_k("_rvRel:LocalImageIdentifier", "i");
        self.write_k("CalcOrigin", "i");

        if has_alt_text {
            // Write the <k> element for embedded image descriptions.
            self.write_k("Text", "s");
        }

        xml_end_tag(&mut self.writer, "s");
    }

    // Write the <k> element.
    fn write_k(&mut self, name: &str, name_type: &str) {
        let attributes = [("n", name), ("t", name_type)];

        xml_empty_tag(&mut self.writer, "k", &attributes);
    }
}
