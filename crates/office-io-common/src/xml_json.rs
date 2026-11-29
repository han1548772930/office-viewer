//! JSON embedded in XML text must preserve values XML 1.0 cannot spell.
//! XML escaping is still the caller's responsibility after this serialization.
pub fn text<T: serde::Serialize + ?Sized>(value: &T) -> Result<String, serde_json::Error> {
    serde_json::to_string(value).map(|text| text.replace('\u{fffe}', "\\ufffe").replace('\u{ffff}', "\\uffff"))
}

#[cfg(test)]
mod tests {
    #[test]
    fn noncharacters_control_characters_and_literal_escape_sequences_roundtrip_through_real_xml_text() {
        let value = serde_json::json!({"noncharacters":"\u{fffe}\u{ffff}","literal":"\\ufffe","control":"\u{0000}\t\n","unicode":"😀 <&>"});
        let encoded = super::text(&value).unwrap();
        assert!(!encoded.contains('\u{fffe}')); assert!(!encoded.contains('\u{ffff}'));
        let mut element = crate::conditional_format_xml::Element::new("urn:office-studio:json-test", "state"); element.set_text(encoded);
        element.validate_fragment().unwrap();
        let parsed = crate::conditional_format_xml::parse(&element.render()).unwrap();
        assert_eq!(serde_json::from_str::<serde_json::Value>(&parsed.text).unwrap(), value);
    }
}
