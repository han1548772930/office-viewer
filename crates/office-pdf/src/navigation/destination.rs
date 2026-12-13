//! Explicit destination data, adapted from fixed x2t core/PdfFile/lib/xpdf/Link.cc.
//! Coordinates are normalized against the visible unrotated page box; no UI state
//! or viewport decisions belong in this parser. See PDF-PORT-NOTICE.
//! Source copyright 1996-2003 Glyph & Cog, LLC; GPL v3 adaptation.

use lopdf::{Document, Object, ObjectId};
use serde::{Deserialize, Serialize};

use crate::document::page_tree::{self, PdfError};

/// A local destination's view components. Null XYZ components preserve the view.
#[derive(Debug, Clone, Copy, Deserialize, Serialize)]
#[serde(tag = "kind", rename_all = "kebab-case", deny_unknown_fields)]
#[non_exhaustive]
pub enum PdfDestination {
    Xyz {
        left: Option<f64>,
        top: Option<f64>,
        zoom: Option<f64>,
    },
    Fit,
    FitBounds,
    FitBoundsWidth { top: Option<f64> },
    FitBoundsHeight { left: Option<f64> },
    FitWidth {
        top: Option<f64>,
    },
    FitHeight {
        left: Option<f64>,
    },
    FitRectangle {
        bounds: [f64; 4],
    },
}

/// Convert normalized destination components back to the target page's PDF space.
pub(crate) fn write(
    document: &Document,
    page: ObjectId,
    destination: &PdfDestination,
) -> Result<Object, PdfError> {
    if matches!(destination, PdfDestination::Fit) {
        return Ok(Object::Array(vec![
            Object::Reference(page),
            Object::from("Fit"),
        ]));
    }
    let [left, bottom, right, top] = page_tree::visible_page_box(document, page)?;
    let coordinate = |value: Option<f64>, origin: f64, dimension: f64| {
        let Some(value) = value else {
            return Ok(Object::Null);
        };
        let result = origin + value * dimension;
        if !value.is_finite() || !result.is_finite() {
            return Err(PdfError::Invalid("Invalid PDF destination coordinate"));
        }
        Ok(Object::Real(result))
    };
    let mut output = vec![Object::Reference(page)];
    match destination {
        PdfDestination::Xyz {
            left: x,
            top: y,
            zoom,
        } => {
            if zoom.is_some_and(|value| !value.is_finite() || value < 0.0) {
                return Err(PdfError::Invalid("Invalid PDF destination zoom"));
            }
            output.extend([
                Object::from("XYZ"),
                coordinate(*x, left, right - left)?,
                coordinate(*y, bottom, top - bottom)?,
                zoom.filter(|zoom| *zoom > 0.0)
                    .map_or(Object::Null, Object::Real),
            ]);
        }
        PdfDestination::Fit => output.push(Object::from("Fit")),
        PdfDestination::FitBounds => output.push(Object::from("FitB")),
        PdfDestination::FitBoundsWidth { top: y } => {
            output.extend([Object::from("FitBH"), coordinate(*y, bottom, top - bottom)?])
        }
        PdfDestination::FitBoundsHeight { left: x } => {
            output.extend([Object::from("FitBV"), coordinate(*x, left, right - left)?])
        }
        PdfDestination::FitWidth { top: y } => {
            output.extend([Object::from("FitH"), coordinate(*y, bottom, top - bottom)?])
        }
        PdfDestination::FitHeight { left: x } => {
            output.extend([Object::from("FitV"), coordinate(*x, left, right - left)?])
        }
        PdfDestination::FitRectangle { bounds } => {
            if bounds[0] >= bounds[2]
                || bounds[1] >= bounds[3]
                || !(bounds[2] - bounds[0]).is_finite()
                || !(bounds[3] - bounds[1]).is_finite()
            {
                return Err(PdfError::Invalid("Invalid PDF destination rectangle"));
            }
            output.extend([
                Object::from("FitR"),
                coordinate(Some(bounds[0]), left, right - left)?,
                coordinate(Some(bounds[1]), bottom, top - bottom)?,
                coordinate(Some(bounds[2]), left, right - left)?,
                coordinate(Some(bounds[3]), bottom, top - bottom)?,
            ]);
        }
    }
    Ok(Object::Array(output))
}

fn number(document: &Document, values: &[Object], index: usize) -> Option<Option<f64>> {
    let Some(value) = values.get(index) else {
        return Some(None);
    };
    let (_, value) = document.dereference(value).ok()?;
    if matches!(value, Object::Null) {
        return Some(None);
    }
    let value = value.as_float_f64().ok()?;
    value.is_finite().then_some(Some(value))
}

pub(crate) fn read(
    document: &Document,
    page: ObjectId,
    values: &[Object],
) -> Option<PdfDestination> {
    let mode = document
        .dereference(values.get(1)?)
        .ok()?
        .1
        .as_name()
        .ok()?;
    let [left, bottom, right, top] = page_tree::visible_page_box(document, page).ok()?;
    let width = right - left;
    let height = top - bottom;
    if !width.is_finite() || !height.is_finite() || width <= 0.0 || height <= 0.0 {
        return None;
    }
    let coordinate = |index, origin, dimension| {
        let value = number(document, values, index)?.map(|value| (value - origin) / dimension);
        value.is_none_or(f64::is_finite).then_some(value)
    };
    match mode {
        b"XYZ" => {
            let zoom = number(document, values, 4)?;
            if zoom.is_some_and(|zoom| zoom < 0.0) {
                return None;
            }
            Some(PdfDestination::Xyz {
                left: coordinate(2, left, width)?,
                top: coordinate(3, bottom, height)?,
                zoom: zoom.filter(|zoom| *zoom > 0.0),
            })
        }
        b"Fit" => Some(PdfDestination::Fit),
        b"FitH" => Some(PdfDestination::FitWidth {
            top: coordinate(2, bottom, height)?,
        }),
        b"FitV" => Some(PdfDestination::FitHeight {
            left: coordinate(2, left, width)?,
        }),
        b"FitR" => {
            let bounds = [
                coordinate(2, left, width)??,
                coordinate(3, bottom, height)??,
                coordinate(4, left, width)??,
                coordinate(5, bottom, height)??,
            ];
            (bounds[0] < bounds[2]
                && bounds[1] < bounds[3]
                && (bounds[2] - bounds[0]).is_finite()
                && (bounds[3] - bounds[1]).is_finite())
            .then_some(PdfDestination::FitRectangle { bounds })
        }
        b"FitB" => Some(PdfDestination::FitBounds),
        b"FitBH" => Some(PdfDestination::FitBoundsWidth {
            top: coordinate(2, bottom, height)?,
        }),
        b"FitBV" => Some(PdfDestination::FitBoundsHeight {
            left: coordinate(2, left, width)?,
        }),
        _ => None,
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use lopdf::dictionary;

    fn fixture() -> (Document, ObjectId) {
        let mut document = Document::new();
        let parent = document
            .add_object(dictionary! { "Type" => "Pages", "MediaBox" => vec![10.into(), 20.into(), 610.into(), 820.into()] });
        let page = document.add_object(dictionary! { "Type" => "Page", "Parent" => parent,
        "CropBox" => vec![110.into(), 220.into(), 510.into(), 620.into()], "Rotate" => 90, "UserUnit" => 2 });
        (document, page)
    }

    #[test]
    fn normalized_destinations_roundtrip_the_visible_box_with_null_axes() {
        let (document, page) = fixture();
        for destination in [
            PdfDestination::Xyz {
                left: None,
                top: Some(0.75),
                zoom: Some(2.0),
            },
            PdfDestination::Fit,
            PdfDestination::FitWidth { top: Some(0.25) },
            PdfDestination::FitHeight { left: None },
            PdfDestination::FitRectangle {
                bounds: [0.0, 0.25, 0.75, 1.0],
            },
        ] {
            let value = write(&document, page, &destination).expect("valid view serializes");
            let reopened = read(
                &document,
                page,
                value.as_array().expect("explicit destination array"),
            )
            .expect("valid view reopens");
            assert_eq!(
                serde_json::to_value(reopened).expect("serialize result"),
                serde_json::to_value(destination).expect("serialize source"),
                "rotation and user units must not alter normalized author axes"
            );
        }
        let value = write(
            &document,
            page,
            &PdfDestination::Xyz {
                left: Some(0.5),
                top: Some(0.75),
                zoom: None,
            },
        )
        .expect("valid destination");
        let values = value.as_array().expect("array");
        assert_eq!(values[2].as_float_f64().expect("left"), 310.0);
        assert_eq!(values[3].as_float_f64().expect("top"), 520.0);
    }

    #[test]
    fn invalid_coordinates_reject_and_content_bbox_modes_remain_unclaimed() {
        let (document, page) = fixture();
        for destination in [
            PdfDestination::Xyz {
                left: Some(f64::NAN),
                top: None,
                zoom: None,
            },
            PdfDestination::Xyz {
                left: None,
                top: None,
                zoom: Some(-1.0),
            },
            PdfDestination::FitRectangle {
                bounds: [0.5, 0.0, 0.25, 1.0],
            },
        ] {
            assert!(
                write(&document, page, &destination).is_err(),
                "invalid view must fail before publication"
            );
        }
        for mode in ["FitB", "FitBH", "FitBV"] {
            for operand in [Object::Real(300.0), Object::Null] {
                let view = read(&document, page, &[page.into(), Object::from(mode), operand.clone()])
                    .expect("painted bounds destination");
                let saved = write(&document, page, &view).expect("write painted bounds destination");
                let items = saved.as_array().expect("destination array");
                assert_eq!(items[1].as_name().unwrap(), mode.as_bytes());
                if mode == "FitB" {
                    assert_eq!(items.len(), 2);
                } else if matches!(operand, Object::Null) {
                    assert!(matches!(items[2], Object::Null));
                } else {
                    assert!((items[2].as_float_f64().unwrap() - 300.0).abs() < 1e-6);
                }
            }
        }
        let parsed = read(
            &document,
            page,
            &[
                page.into(),
                Object::from("XYZ"),
                Object::Null,
                Object::Null,
                Object::Integer(0),
            ],
        )
        .expect("zero zoom is allowed");
        assert!(
            matches!(
                parsed,
                PdfDestination::Xyz {
                    left: None,
                    top: None,
                    zoom: None
                }
            ),
            "zero zoom preserves the current scale"
        );
    }
}
