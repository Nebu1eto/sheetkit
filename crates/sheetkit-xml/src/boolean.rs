//! Lenient `xsd:boolean` deserialization for OOXML attributes and elements.
//!
//! quick-xml accepts only `true`, `false`, `1` and `0`. Files from some
//! producers also write `True`, `yes`, `t` and similar spellings, which
//! quick-xml 0.36 and earlier accepted. These helpers keep accepting them so
//! such files still open. Surrounding XML whitespace is ignored, as the
//! `xsd:boolean` whitespace rule requires.

use serde::de::{Deserializer, Error, Visitor};

/// Parse one boolean value; `None` when the text is not a known spelling.
pub fn parse(text: &str) -> Option<bool> {
    match text.trim_matches(|c| matches!(c, ' ' | '\t' | '\n' | '\r')) {
        "1" | "true" | "True" | "TRUE" | "t" | "Yes" | "YES" | "yes" | "y" => Some(true),
        "0" | "false" | "False" | "FALSE" | "f" | "No" | "NO" | "no" | "n" => Some(false),
        _ => None,
    }
}

struct BoolVisitor;

impl Visitor<'_> for BoolVisitor {
    type Value = Option<bool>;

    fn expecting(&self, formatter: &mut std::fmt::Formatter) -> std::fmt::Result {
        formatter.write_str("a boolean")
    }

    fn visit_bool<E: Error>(self, value: bool) -> Result<Self::Value, E> {
        Ok(Some(value))
    }

    fn visit_str<E: Error>(self, value: &str) -> Result<Self::Value, E> {
        if value.chars().all(|c| matches!(c, ' ' | '\t' | '\n' | '\r')) {
            return Ok(None);
        }
        parse(value)
            .map(Some)
            .ok_or_else(|| E::custom(format_args!("invalid boolean: {value:?}")))
    }
}

/// Deserialize a required boolean; an empty value is an error.
pub fn deserialize<'de, D: Deserializer<'de>>(deserializer: D) -> Result<bool, D::Error> {
    deserializer
        .deserialize_str(BoolVisitor)?
        .ok_or_else(|| D::Error::custom("invalid boolean: empty value"))
}

/// Deserialize an optional boolean; an empty value reads as `None`.
pub fn deserialize_option<'de, D: Deserializer<'de>>(
    deserializer: D,
) -> Result<Option<bool>, D::Error> {
    deserializer.deserialize_str(BoolVisitor)
}

#[cfg(test)]
mod tests {
    use super::parse;
    use serde::Deserialize;

    const TRUE_SPELLINGS: [&str; 9] = ["true", "1", "True", "TRUE", "t", "Yes", "YES", "yes", "y"];
    const FALSE_SPELLINGS: [&str; 9] = ["false", "0", "False", "FALSE", "f", "No", "NO", "no", "n"];
    const WHITESPACE: [char; 4] = [' ', '\t', '\n', '\r'];

    /// Every padding made of zero to two copies of each XML whitespace
    /// character, in a fixed order.
    fn paddings() -> Vec<String> {
        let mut output = vec![String::new()];
        for ch in WHITESPACE {
            output = output
                .iter()
                .flat_map(|prefix| {
                    (0..=2).map(move |count| format!("{prefix}{}", ch.to_string().repeat(count)))
                })
                .collect();
        }
        output
    }

    fn accepted() -> Vec<(&'static str, bool)> {
        TRUE_SPELLINGS
            .iter()
            .map(|text| (*text, true))
            .chain(FALSE_SPELLINGS.iter().map(|text| (*text, false)))
            .collect()
    }

    /// Every ASCII case permutation of true/false/yes/no that is not an
    /// accepted spelling, plus other values that must be rejected.
    fn rejected() -> Vec<String> {
        let mut output = Vec::new();
        for word in ["true", "false", "yes", "no"] {
            let letters: Vec<char> = word.chars().collect();
            for mask in 0..(1u32 << letters.len()) {
                let candidate: String = letters
                    .iter()
                    .enumerate()
                    .map(|(index, ch)| {
                        if mask & (1 << index) != 0 {
                            ch.to_ascii_uppercase()
                        } else {
                            *ch
                        }
                    })
                    .collect();
                if parse_reference(&candidate).is_none() {
                    output.push(candidate);
                }
            }
        }
        for text in [
            "2",
            "on",
            "off",
            "yes!",
            "\u{a0}1",
            "1\u{a0}",
            "\u{a0}1\u{a0}",
            "-1",
            "01",
            "T",
            "Y",
            "N",
            "F",
            "1 0",
        ] {
            output.push(text.to_string());
        }
        output
    }

    fn parse_reference(text: &str) -> Option<bool> {
        accepted()
            .into_iter()
            .find(|(spelling, _)| *spelling == text)
            .map(|(_, value)| value)
    }

    #[test]
    fn parse_accepts_every_spelling_with_xml_whitespace() {
        let paddings = paddings();
        assert_eq!(paddings.len(), 81);
        for (spelling, expected) in accepted() {
            for prefix in &paddings {
                for suffix in &paddings {
                    let text = format!("{prefix}{spelling}{suffix}");
                    assert_eq!(parse(&text), Some(expected), "{text:?}");
                }
            }
        }
    }

    #[test]
    fn parse_rejects_other_values() {
        let rejected = rejected();
        // 16 + 32 + 8 + 4 permutations minus the 12 accepted ones, plus extras.
        assert_eq!(rejected.len(), 60 - 12 + 14);
        for text in rejected.iter().map(String::as_str).chain(["", " ", "\t\n"]) {
            assert_eq!(parse(text), None, "{text:?}");
        }
    }

    #[derive(Debug, Deserialize)]
    struct AttributeProbe {
        #[serde(rename = "@required", deserialize_with = "super::deserialize")]
        required: bool,
        #[serde(
            rename = "@optional",
            default,
            deserialize_with = "super::deserialize_option"
        )]
        optional: Option<bool>,
    }

    #[derive(Debug, Deserialize)]
    struct ElementProbe {
        #[serde(rename = "required", deserialize_with = "super::deserialize")]
        required: bool,
        #[serde(
            rename = "optional",
            default,
            deserialize_with = "super::deserialize_option"
        )]
        optional: Option<bool>,
    }

    /// The same fields read by quick-xml's own boolean parser.
    #[derive(Debug, Deserialize)]
    struct NativeAttributeProbe {
        #[serde(rename = "@required")]
        required: bool,
        #[serde(rename = "@optional", default)]
        optional: Option<bool>,
    }

    #[derive(Debug, Deserialize)]
    struct NativeElementProbe {
        #[serde(rename = "required")]
        required: bool,
        #[serde(rename = "optional", default)]
        optional: Option<bool>,
    }

    fn escape(text: &str) -> String {
        text.chars()
            .map(|ch| match ch {
                '\t' => "&#9;".to_string(),
                '\n' => "&#10;".to_string(),
                '\r' => "&#13;".to_string(),
                other => other.to_string(),
            })
            .collect()
    }

    fn attribute_xml(value: &str) -> String {
        let value = escape(value);
        format!(r#"<probe required="{value}" optional="{value}"/>"#)
    }

    fn element_xml(value: &str) -> String {
        let value = escape(value);
        format!("<probe><required>{value}</required><optional>{value}</optional></probe>")
    }

    #[test]
    fn quick_xml_reads_every_spelling_in_attributes_and_elements() {
        let paddings = paddings();
        for (spelling, expected) in accepted() {
            for prefix in &paddings {
                for suffix in &paddings {
                    let text = format!("{prefix}{spelling}{suffix}");
                    let probe: AttributeProbe = quick_xml::de::from_str(&attribute_xml(&text))
                        .unwrap_or_else(|error| panic!("{text:?}: {error}"));
                    assert_eq!(
                        (probe.required, probe.optional),
                        (expected, Some(expected)),
                        "{text:?}"
                    );
                    let probe: ElementProbe = quick_xml::de::from_str(&element_xml(&text))
                        .unwrap_or_else(|error| panic!("{text:?}: {error}"));
                    assert_eq!(
                        (probe.required, probe.optional),
                        (expected, Some(expected)),
                        "{text:?}"
                    );
                }
            }
        }
    }

    #[test]
    fn quick_xml_rejects_other_values_in_attributes_and_elements() {
        for text in rejected() {
            let required_only = format!(r#"<probe required="{}"/>"#, escape(&text));
            assert!(
                quick_xml::de::from_str::<AttributeProbe>(&required_only).is_err(),
                "{text:?}"
            );
            let optional_only = format!(r#"<probe required="1" optional="{}"/>"#, escape(&text));
            assert!(
                quick_xml::de::from_str::<AttributeProbe>(&optional_only).is_err(),
                "{text:?}"
            );
            let required_only = format!("<probe><required>{}</required></probe>", escape(&text));
            assert!(
                quick_xml::de::from_str::<ElementProbe>(&required_only).is_err(),
                "{text:?}"
            );
            let optional_only = format!(
                "<probe><required>1</required><optional>{}</optional></probe>",
                escape(&text)
            );
            assert!(
                quick_xml::de::from_str::<ElementProbe>(&optional_only).is_err(),
                "{text:?}"
            );
        }
    }

    #[test]
    fn absent_and_empty_values_keep_their_previous_meaning() {
        // An absent optional value is unset; an absent required value is an error.
        let probe: AttributeProbe = quick_xml::de::from_str(r#"<probe required="1"/>"#).unwrap();
        assert_eq!(probe.optional, None);
        assert!(quick_xml::de::from_str::<AttributeProbe>("<probe/>").is_err());
        assert!(quick_xml::de::from_str::<NativeAttributeProbe>("<probe/>").is_err());
        let probe: ElementProbe =
            quick_xml::de::from_str("<probe><required>0</required></probe>").unwrap();
        assert_eq!(probe.optional, None);
        assert!(quick_xml::de::from_str::<ElementProbe>("<probe/>").is_err());
        assert!(quick_xml::de::from_str::<NativeElementProbe>("<probe/>").is_err());

        // An empty optional value is unset (quick-xml's own parser rejects
        // it); an empty required value is still an error.
        let probe: AttributeProbe =
            quick_xml::de::from_str(r#"<probe required="1" optional=""/>"#).unwrap();
        assert_eq!(probe.optional, None);
        assert!(quick_xml::de::from_str::<NativeAttributeProbe>(
            r#"<probe required="1" optional=""/>"#
        )
        .is_err());
        let probe: ElementProbe =
            quick_xml::de::from_str("<probe><required>1</required><optional/></probe>").unwrap();
        assert_eq!(probe.optional, None);
        let probe: ElementProbe =
            quick_xml::de::from_str("<probe><required>1</required><optional></optional></probe>")
                .unwrap();
        assert_eq!(probe.optional, None);
        assert!(quick_xml::de::from_str::<AttributeProbe>(r#"<probe required=""/>"#).is_err());
        assert!(quick_xml::de::from_str::<ElementProbe>("<probe><required/></probe>").is_err());
    }

    /// Everything quick-xml's own parser accepts reads the same way here.
    #[test]
    fn lenient_reads_agree_with_quick_xml_where_it_succeeds() {
        let mut inputs: Vec<String> = rejected();
        inputs.extend(accepted().into_iter().map(|(text, _)| text.to_string()));
        inputs.extend(["", " ", " 1 ", "\ttrue\n", " false\r"].map(str::to_string));
        for text in inputs {
            if let Ok(native) =
                quick_xml::de::from_str::<NativeAttributeProbe>(&attribute_xml(&text))
            {
                let probe: AttributeProbe = quick_xml::de::from_str(&attribute_xml(&text)).unwrap();
                assert_eq!(
                    (probe.required, probe.optional),
                    (native.required, native.optional),
                    "{text:?}"
                );
            }
            if let Ok(native) = quick_xml::de::from_str::<NativeElementProbe>(&element_xml(&text)) {
                let probe: ElementProbe = quick_xml::de::from_str(&element_xml(&text)).unwrap();
                assert_eq!(
                    (probe.required, probe.optional),
                    (native.required, native.optional),
                    "{text:?}"
                );
            }
        }
    }
}
