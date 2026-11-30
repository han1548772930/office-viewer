//! Resolve editor text points through stable paragraph, table and container IDs.

use serde_json::{Value, json};

use crate::mutations;
use crate::protocol::{Path, Segment};

pub(crate) struct Paragraph {
    pub path: Path,
    pub point: Value,
}

#[derive(Clone)]
struct Cell {
    table: String,
    row: usize,
    column: usize,
}

struct Search<'a> {
    owner: &'a str,
    remaining: usize,
    found: Option<Paragraph>,
    ambiguous: bool,
}

fn key(value: &str) -> Segment {
    Segment::Key(value.into())
}

fn identity(value: &Value) -> Option<Segment> {
    Some(Segment::Id(value.get("id")?.as_str()?.into()))
}

impl Search<'_> {
    fn blocks(&mut self, blocks: &Value, path: &[Segment], cell: Option<&Cell>) -> Option<()> {
        if path.len() > 120 {
            return None;
        }
        for block in blocks.as_array()? {
            self.remaining = self.remaining.checked_sub(1)?;
            let mut author = path.to_vec();
            author.push(identity(block)?);
            let id = block.get("id")?.as_str()?;
            let kind = block.get("type").and_then(Value::as_str);
            if kind == Some("table") {
                self.table(block, &author)?;
            } else if kind == Some("columns") {
                let columns = block.get("columns")?.get("columns")?.as_array()?;
                for column in columns {
                    let mut content = author.clone();
                    content.extend([
                        key("columns"),
                        key("columns"),
                        identity(column)?,
                        key("blocks"),
                    ]);
                    self.blocks(column.get("blocks")?, &content, cell)?;
                }
            } else if let Some(children) = block.get("children") {
                author.push(key("children"));
                self.blocks(children, &author, cell)?;
            } else if id == self.owner && block.get("runs").is_some_and(Value::is_array) {
                author.push(key("runs"));
                let point = if let Some(cell) = cell {
                    json!({"blockId": cell.table, "row": cell.row, "col": cell.column, "cellBlockId": id})
                } else {
                    json!({"blockId": id})
                };
                if self.found.is_some() {
                    self.ambiguous = true;
                } else {
                    self.found = Some(Paragraph {
                        path: author,
                        point,
                    });
                }
            }
        }
        Some(())
    }

    fn table(&mut self, block: &Value, path: &[Segment]) -> Option<()> {
        let table = block.get("metadata")?.get("table")?;
        let rows = table.get("rows")?.as_array()?;
        for (row_index, row) in rows.iter().enumerate() {
            for (column, cell) in row.get("cells")?.as_array()?.iter().enumerate() {
                let mut content = path.to_vec();
                content.extend([
                    key("metadata"),
                    key("table"),
                    key("rows"),
                    identity(row)?,
                    key("cells"),
                    identity(cell)?,
                ]);
                let host = Cell {
                    table: block.get("id")?.as_str()?.into(),
                    row: row_index,
                    column,
                };
                let mut primary = content.clone();
                primary.push(key("blocks"));
                self.blocks(cell.get("blocks")?, &primary, Some(&host))?;
                if let Some(continuations) = cell
                    .get("style")
                    .and_then(|style| style.get("nativeContinuationContent"))
                    .and_then(Value::as_object)
                {
                    for (offset, continuation) in continuations {
                        let mut continued = content.clone();
                        continued.extend([
                            key("style"),
                            key("nativeContinuationContent"),
                            key(offset),
                            key("blocks"),
                        ]);
                        self.blocks(continuation.get("blocks")?, &continued, Some(&host))?;
                    }
                }
            }
        }
        Some(())
    }
}

pub(crate) fn find(model: &Value, root: &[Segment], owner: &str) -> Option<Paragraph> {
    let mut search = Search {
        owner,
        remaining: 2_000_000,
        found: None,
        ambiguous: false,
    };
    search.blocks(mutations::read(model, root).ok()?, root, None)?;
    if search.ambiguous { None } else { search.found }
}

pub(crate) fn resolve(model: &Value, root: &[Segment], point: &Value) -> Option<Paragraph> {
    let id = point
        .get("cellBlockId")
        .or_else(|| point.get("blockId"))?
        .as_str()?;
    let paragraph = find(model, root, id)?;
    for field in ["blockId", "row", "col", "cellBlockId"] {
        if paragraph.point.get(field) != point.get(field) {
            return None;
        }
    }
    Some(paragraph)
}
