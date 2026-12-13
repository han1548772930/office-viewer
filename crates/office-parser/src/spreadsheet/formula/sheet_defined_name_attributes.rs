//! Keep native defined-name attributes separate from the reader's expressions.
//! Chart sheets occupy localSheetId slots even when no grid is imported for them.
use crate::{model::WorkbookPayload, xlsx_parts::WorkbookParts};
use office_io_common::conditional_format_xml::{self as xml, XmlSelectionLimits};
use std::collections::BTreeMap;

#[derive(Default)]
pub(crate) struct NameAttributes {
    names: BTreeMap<(Option<String>, String), Option<Attributes>>,
}

struct Attributes {
    hidden: Option<bool>,
    comment: Option<String>,
}

impl NameAttributes {
    pub(crate) fn read(source: &str, parts: &WorkbookParts) -> Result<Self, String> {
        let mut result = Self::default();
        if !source.contains("definedName")
            || !(source.contains("comment") || source.contains("hidden"))
        {
            return Ok(result);
        }
        let owners: BTreeMap<_, _> = parts
            .sheets
            .iter()
            .chain(&parts.chart_sheets)
            .map(|part| (part.workbook_index, part.name.as_str()))
            .collect();
        xml::extract(
            source.as_bytes(),
            XmlSelectionLimits::default(),
            |path, node| {
                if path.len() != 3
                    || !path[0].is_main("workbook")
                    || !path[1].is_main("definedNames")
                    || !node.is_main("definedName")
                {
                    return Ok(false);
                }
                let Some(name) = node.attribute_ns("", "name") else {
                    return Ok(false);
                };
                let sheet = if let Some(id) = node.attribute_ns("", "localSheetId") {
                    let Some(owner) = id
                        .parse::<usize>()
                        .ok()
                        .and_then(|index| owners.get(&index))
                    else {
                        return Ok(false);
                    };
                    Some(owner.to_lowercase())
                } else {
                    None
                };
                let hidden = match node.attribute_ns("", "hidden") {
                    Some("true" | "1") => Some(true),
                    Some("false" | "0") => Some(false),
                    _ => None,
                };
                let comment = node.attribute_ns("", "comment").map(str::to_owned);
                // Never lend attributes to a second definition with the same identity.
                if result.names.len() >= 65_536 {
                    return Err("Defined-name attributes exceed the import limit".into());
                }
                result
                    .names
                    .entry((sheet, name.to_lowercase()))
                    .and_modify(|entry| *entry = None)
                    .or_insert(Some(Attributes { hidden, comment }));
                Ok(false)
            },
        )?;
        Ok(result)
    }

    pub(crate) fn restore(mut self, workbook: &mut WorkbookPayload) {
        for name in &mut workbook.defined_names {
            if let Some(Some(attrs)) = self.names.remove(&(None, name.name.to_lowercase())) {
                name.hidden = attrs.hidden;
                name.comment = attrs.comment;
            }
        }
        for name in &mut workbook.local_defined_names {
            if let Some(Some(attrs)) = self
                .names
                .remove(&(Some(name.sheet.to_lowercase()), name.name.to_lowercase()))
            {
                name.hidden = attrs.hidden;
                name.comment = attrs.comment;
            }
        }
    }
}

#[cfg(test)]
mod tests {
    use serde_json::json;

    #[test]
    fn native_bindings_and_same_name_scopes_survive_reopen() {
        let source = json!({"kind":"workbook", "name":"Names", "sheets":[{"id":"a","name":"First"},{"id":"b","name":"Second"}],
            "metadata":{"definedNames":[
                {"name":"Quote", "formulaOrRefString":"=LAMBDA(item,item+1)","hidden":true,"comment":"Global & shared"},
                {"name":"Quote", "refersTo":"=LET(item,2,item)","sheetId":"b","comment":"Local\nonly"}]},
            "externalLinks":{"links":[{"sheetNames":["Remote"],"relationships":[],"sheets":[],
                "definedNames":[{"name":"RemoteQuote","sheetId":0,"refersTo":"=LAMBDA(item,item+1)"}]}]}});
        let (bytes, _) = office_writer::export_xlsx_bytes(&source.to_string()).unwrap();
        let parsed =
            serde_json::to_value(crate::parser::parse_office_bytes(&bytes, "names.xlsx").unwrap())
                .unwrap();
        let book = &parsed["payload"]["data"];
        let global = &book["definedNames"][0];
        let local = &book["localDefinedNames"][0];
        assert_eq!(global["comment"], "Global & shared");
        assert_eq!(global["hidden"], true);
        assert!(
            global["refersTo"]
                .as_str()
                .unwrap()
                .contains("_xlfn.LAMBDA(_xlpm.item,_xlpm.item+1)")
        );
        assert_eq!(local["sheet"], "Second");
        assert_eq!(local["comment"], "Local\nonly");
        assert!(local.get("hidden").is_none());
        assert!(
            local["refersTo"]
                .as_str()
                .unwrap()
                .contains("_xlfn.LET(_xlpm.item,2,_xlpm.item)")
        );
        assert_eq!(
            book["externalLinks"]["links"][0]["definedNames"][0]["refersTo"],
            "=_xlfn.LAMBDA(_xlpm.item,_xlpm.item+1)"
        );
    }
}
