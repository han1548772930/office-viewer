//! Worksheet value-sort state shared by the native XLSX reader and writer.
//! See ONLYOFFICE Table/Autofilter.cpp (CSortState / CSortCondition).

use std::collections::BTreeSet;

use serde::{Deserialize, Serialize};

use crate::{OfficeFilterNode, sheet_table_source};

#[derive(Clone, Copy, Debug, Deserialize, PartialEq, Eq, Serialize)]
#[serde(rename_all = "camelCase")]
#[non_exhaustive]
pub enum Orientation {
    TopToBottom,
    LeftToRight,
}

#[derive(Clone, Copy, Debug, Deserialize, PartialEq, Eq, Serialize)]
#[serde(rename_all = "camelCase")]
#[non_exhaustive]
pub enum Direction {
    Ascending,
    Descending,
}

#[derive(Clone, Copy, Debug, Deserialize, PartialEq, Eq, Serialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
#[non_exhaustive]
pub struct Bounds {
    pub start_row: u32,
    pub start_col: u32,
    pub end_row: u32,
    pub end_col: u32,
}

impl From<[u32; 4]> for Bounds {
    fn from([start_row, start_col, end_row, end_col]: [u32; 4]) -> Self {
        Self {
            start_row,
            start_col,
            end_row,
            end_col,
        }
    }
}

#[derive(Clone, Copy, Debug, Deserialize, PartialEq, Eq, Serialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
#[non_exhaustive]
pub struct Criterion {
    /// Key column when sorting rows, key row when sorting columns.
    pub column: u32,
    pub direction: Direction,
}

/// Applied worksheet sort; never indicates that opening a document should reorder it.
#[derive(Clone, Debug, Deserialize, PartialEq, Eq, Serialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
#[non_exhaustive]
pub struct WorksheetSort {
    pub range: Bounds,
    pub orientation: Orientation,
    pub criteria: Vec<Criterion>,
    pub case_sensitive: bool,
}

fn flag(node: &OfficeFilterNode, name: &str) -> Result<bool, String> {
    match node.attributes.get(name).map(String::as_str).unwrap_or("0") {
        "0" | "false" => Ok(false),
        "1" | "true" => Ok(true),
        _ => Err("invalid native sort flag".into()),
    }
}

impl WorksheetSort {
    /// Validate limits and key axis before writing a native sort region.
    pub fn validate(&self) -> Result<(), String> {
        let range = self.range;
        if range.start_row > range.end_row
            || range.start_col > range.end_col
            || range.end_row >= 1_048_576
            || range.end_col >= 16_384
            || !(1..=64).contains(&self.criteria.len())
        {
            return Err("invalid native sort range or key count".into());
        }
        let limits = match self.orientation {
            Orientation::TopToBottom => range.start_col..=range.end_col,
            Orientation::LeftToRight => range.start_row..=range.end_row,
        };
        let mut seen = BTreeSet::new();
        if self
            .criteria
            .iter()
            .any(|criterion| !limits.contains(&criterion.column) || !seen.insert(criterion.column))
        {
            return Err("native sort keys must be unique and inside the region".into());
        }
        Ok(())
    }

    /// Decode a standard value sort. Custom sequences and non-value predicates are not coerced.
    pub fn from_office(node: &OfficeFilterNode) -> Result<Self, String> {
        let invalid = || "non-value or invalid native sort settings".to_owned();
        if !node.is_standard("sortState")
            || !node.text.trim().is_empty()
            || node.children.len() > 64
            || node.attributes.keys().any(|key| {
                !matches!(
                    key.as_str(),
                    "ref" | "columnSort" | "caseSensitive" | "sortMethod"
                )
            })
            || node
                .attributes
                .get("sortMethod")
                .is_some_and(|value| !matches!(value.as_str(), "none" | "pinYin"))
        {
            return Err(invalid());
        }
        let bounds = |source: &OfficeFilterNode| {
            source
                .attributes
                .get("ref")
                .and_then(|value| sheet_table_source::range(value))
                .ok_or_else(invalid)
        };
        let [top, left, bottom, right] = bounds(node)?;
        let columns = flag(node, "columnSort")?;
        let mut criteria = Vec::with_capacity(node.children.len());
        for child in &node.children {
            if !child.is_standard("sortCondition")
                || !child.children.is_empty()
                || !child.text.trim().is_empty()
                || child
                    .attributes
                    .keys()
                    .any(|key| !matches!(key.as_str(), "ref" | "descending" | "sortBy"))
                || child
                    .attributes
                    .get("sortBy")
                    .is_some_and(|value| value != "value")
            {
                return Err(invalid());
            }
            let [r1, c1, r2, c2] = bounds(child)?;
            let column = if columns {
                if r1 != r2 || c1 != left || c2 != right {
                    return Err(invalid());
                }
                r1
            } else {
                if c1 != c2 || r1 != top || r2 != bottom {
                    return Err(invalid());
                }
                c1
            };
            criteria.push(Criterion {
                column,
                direction: if flag(child, "descending")? {
                    Direction::Descending
                } else {
                    Direction::Ascending
                },
            });
        }
        let state = Self {
            range: Bounds::from([top, left, bottom, right]),
            criteria,
            orientation: if columns {
                Orientation::LeftToRight
            } else {
                Orientation::TopToBottom
            },
            case_sensitive: flag(node, "caseSensitive")?,
        };
        state.validate()?;
        Ok(state)
    }

    /// Generate the standard native worksheet sortState and ordered sortConditions.
    pub fn to_xml(&self, cell: impl Fn(u32, u32) -> String) -> Result<String, String> {
        self.validate()?;
        let range = self.range;
        let reference = |r1, c1, r2, c2| format!("{}:{}", cell(r1, c1), cell(r2, c2));
        let horizontal = self.orientation == Orientation::LeftToRight;
        let mut xml = format!(
            "<sortState ref=\"{}\" columnSort=\"{}\" caseSensitive=\"{}\">",
            reference(
                range.start_row,
                range.start_col,
                range.end_row,
                range.end_col
            ),
            u8::from(horizontal),
            u8::from(self.case_sensitive)
        );
        for key in &self.criteria {
            let i = key.column;
            let address = if horizontal {
                reference(i, range.start_col, i, range.end_col)
            } else {
                reference(range.start_row, i, range.end_row, i)
            };
            xml.push_str(&format!(
                "<sortCondition ref=\"{address}\" descending=\"{}\"/>",
                u8::from(key.direction == Direction::Descending)
            ));
        }
        xml.push_str("</sortState>");
        Ok(xml)
    }
}
