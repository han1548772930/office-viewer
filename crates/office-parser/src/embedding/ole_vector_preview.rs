//! Bounded vector-only Office previews. MS-EMF sections 2.3.5 and 2.3.7,
//! MS-WMF sections 2.3.3 and 2.3.4. Only numeric geometry and colors reach SVG.
//! Input order cross-checked with ONLYOFFICE 17bd0351 CEmfParser and CWmfParser.
use std::fmt::Write;

const MAX_BYTES: usize = 3 * 1024 * 1024;
const MAX_HANDLES: usize = 1024;

fn word(data: &[u8], at: usize) -> Option<u16> {
    Some(u16::from_le_bytes(data.get(at..at + 2)?.try_into().ok()?))
}

fn dword(data: &[u8], at: usize) -> Option<u32> {
    Some(u32::from_le_bytes(data.get(at..at + 4)?.try_into().ok()?))
}

fn coordinate(data: &[u8], at: usize, wide: bool) -> Option<i32> {
    let value = if wide {
        dword(data, at)? as i32
    } else {
        i32::from(word(data, at)? as i16)
    };
    (value.unsigned_abs() <= 1_000_000).then_some(value)
}

fn color(value: u32) -> Option<String> {
    if value >> 24 != 0 {
        return None;
    }
    Some(format!("#{:06x}", value.swap_bytes() >> 8))
}

#[derive(Clone)]
enum Tool {
    Brush(String),
    Pen(String, i32),
}

fn stock(id: usize) -> Option<Tool> {
    match id {
        0..=5 => Some(Tool::Brush(
            [
                "#ffffff", "#c0c0c0", "#808080", "#404040", "#000000", "none",
            ][id]
                .into(),
        )),
        6..=8 => Some(Tool::Pen(["#ffffff", "#000000", "none"][id - 6].into(), 1)),
        _ => None,
    }
}

#[derive(Clone)]
struct DrawingState {
    fill: String,
    stroke: String,
    width: i32,
    cursor: (i32, i32),
    transform: Option<[f32; 6]>,
    winding: bool,
}

struct Drawing {
    tools: Vec<Option<Tool>>,
    state: DrawingState,
    saved: Vec<DrawingState>,
    origin: (i32, i32),
    extent: (i32, i32),
    svg: String,
}

impl Drawing {
    fn insert(&mut self, record: &[u8], emf: bool, value: Tool) -> Option<()> {
        let slot = if emf {
            let index = dword(record, 0)? as usize;
            if index == 0 {
                return None;
            }
            self.tools.get_mut(index)?
        } else {
            self.tools.iter_mut().find(|slot| slot.is_none())?
        };
        if slot.is_some() {
            return None;
        }
        *slot = Some(value);
        Some(())
    }

    fn draw(&mut self, op: u32, data: &[u8], emf: bool) -> Option<()> {
        let step = if emf { 4 } else { 2 };
        let coord = |index: usize| coordinate(data, index * step, emf);
        let pair = || {
            if emf {
                Some((coord(0)?, coord(1)?))
            } else {
                Some((coord(1)?, coord(0)?))
            }
        };
        let header = if emf { 4 } else { 0 };
        match (emf, op) {
            (true, 33) | (false, 0x001e) if data.is_empty() && self.saved.len() < 128 => {
                self.saved.push(self.state.clone());
            }
            (true, 34) | (false, 0x0127) if data.len() == step => {
                let relative = coord(0)?;
                if relative >= 0 {
                    return None;
                }
                let index = self
                    .saved
                    .len()
                    .checked_sub(relative.unsigned_abs() as usize)?;
                self.state = self.saved.get(index)?.clone();
                self.saved.truncate(index);
            }
            (true, 35) if data.len() == 24 => {
                let mut matrix = [0.0; 6];
                for (value, bytes) in matrix.iter_mut().zip(data.chunks_exact(4)) {
                    *value = f32::from_le_bytes(bytes.try_into().ok()?);
                    if !value.is_finite() || value.abs() > 1e6 {
                        return None;
                    }
                }
                self.state.transform = Some(matrix);
            }
            (true, 19) | (false, 0x0106) if data.len() == step => {
                self.state.winding = match coord(0)? {
                    1 => false,
                    2 => true,
                    _ => return None,
                };
            }
            (true, 39) | (false, 0x02fc) if data.len() == 4 * step => {
                let style = if emf {
                    dword(data, header)?
                } else {
                    u32::from(word(data, 0)?)
                };
                let fill = match style {
                    0 => color(dword(data, header + step)?)?,
                    1 => "none".into(),
                    _ => return None,
                };
                self.insert(data, emf, Tool::Brush(fill))?;
            }
            (true, 38) | (false, 0x02fa) if data.len() == 5 * step => {
                let style = if emf {
                    dword(data, header)?
                } else {
                    u32::from(word(data, 0)?)
                };
                let stroke = match style {
                    0 => color(dword(data, header + step * 3)?)?,
                    5 => "none".into(),
                    _ => return None,
                };
                let width = coordinate(data, header + step, emf)?;
                if !(0..=8192).contains(&width) {
                    return None;
                }
                self.insert(data, emf, Tool::Pen(stroke, width.max(1)))?;
            }
            (true, 37 | 40) | (false, 0x012d | 0x01f0) if data.len() == step => {
                let index = if emf {
                    dword(data, 0)?
                } else {
                    u32::from(word(data, 0)?)
                };
                let stock_flag = if emf { 0x8000_0000 } else { 0x8000 };
                if op == 40 || op == 0x01f0 {
                    self.tools.get_mut(index as usize)?.take()?;
                    return Some(());
                }
                let tool = if index & stock_flag != 0 {
                    stock((index ^ stock_flag) as usize)?
                } else {
                    self.tools.get(index as usize)?.clone()?
                };
                match tool {
                    Tool::Brush(fill) => self.state.fill = fill,
                    Tool::Pen(stroke, width) => {
                        self.state.stroke = stroke;
                        self.state.width = width;
                    }
                }
            }
            (false, 0x0103) if data.len() == 2 && matches!(word(data, 0)?, 1 | 8) => {}
            (true, 17) if data.len() == 4 && dword(data, 0)? == 1 => {}
            (false, 0x020b) if data.len() == 4 && self.svg.is_empty() && self.saved.is_empty() => {
                self.origin = pair()?
            }
            (false, 0x020c) if data.len() == 4 && self.svg.is_empty() && self.saved.is_empty() => {
                self.extent = pair()?
            }
            (true, 27) | (false, 0x0214) if data.len() == step * 2 => self.state.cursor = pair()?,
            (true, 54) | (false, 0x0213) if data.len() == step * 2 => {
                let (x, y) = self.state.cursor;
                let (x2, y2) = pair()?;
                write!(self.svg, r#"<line x1="{x}" y1="{y}" x2="{x2}" y2="{y2}""#).ok()?;
                self.finish(false)?;
                self.state.cursor = (x2, y2);
            }
            (true, 42 | 43) | (false, 0x0418 | 0x041b) if data.len() == step * 4 => {
                let (x, y, right, bottom) = if emf {
                    (coord(0)?, coord(1)?, coord(2)?, coord(3)?)
                } else {
                    (coord(3)?, coord(2)?, coord(1)?, coord(0)?)
                };
                let (w, h) = (right - x, bottom - y);
                if w <= 0 || h <= 0 {
                    return None;
                }
                if op == 43 || op == 0x041b {
                    write!(
                        self.svg,
                        r#"<rect x="{x}" y="{y}" width="{w}" height="{h}""#
                    )
                    .ok()?;
                } else {
                    let (rx, ry) = (f64::from(w) * 0.5, f64::from(h) * 0.5);
                    write!(
                        self.svg,
                        r#"<ellipse cx="{}" cy="{}" rx="{rx}" ry="{ry}""#,
                        f64::from(x) + rx,
                        f64::from(y) + ry
                    )
                    .ok()?;
                }
                self.finish(true)?;
            }
            (true, 3 | 4 | 86 | 87) | (false, 0x0324 | 0x0325) => {
                let count = if emf {
                    dword(data, 16)? as usize
                } else {
                    usize::from(word(data, 0)?)
                };
                let points = data.get(if emf { 20 } else { 2 }..)?;
                let wide = emf && op < 86;
                let stride = if wide { 8 } else { 4 };
                if !(2..=16384).contains(&count) || points.len() != count * stride {
                    return None;
                }
                let polygon = matches!(op, 3 | 86 | 0x0324);
                self.svg.push_str(if polygon && self.state.winding {
                    r#"<polygon fill-rule="nonzero" points=""#
                } else if polygon {
                    r#"<polygon fill-rule="evenodd" points=""#
                } else {
                    r#"<polyline points=""#
                });
                for point in points.chunks_exact(stride) {
                    write!(
                        self.svg,
                        "{},{} ",
                        coordinate(point, 0, wide)?,
                        coordinate(point, stride / 2, wide)?
                    )
                    .ok()?;
                }
                self.svg.push('"');
                self.finish(polygon)?;
            }
            _ => return None,
        }
        Some(())
    }

    fn finish(&mut self, closed: bool) -> Option<()> {
        let fill = if closed {
            self.state.fill.as_str()
        } else {
            "none"
        };
        if let Some([a, b, c, d, e, f]) = self.state.transform {
            write!(self.svg, r#" transform="matrix({a} {b} {c} {d} {e} {f})""#).ok()?;
        }
        write!(
            self.svg,
            r#" fill="{fill}" stroke="{}" stroke-width="{}"/>"#,
            self.state.stroke, self.state.width
        )
        .ok()?;
        (self.svg.len() < MAX_BYTES).then_some(())
    }
}

pub(crate) fn project(data: &[u8], mime: &str) -> Option<Vec<u8>> {
    if data.len() > MAX_BYTES {
        return None;
    }
    let emf = matches!(mime, "image/emf" | "image/x-emf");
    if !emf && !matches!(mime, "image/wmf" | "image/x-wmf") {
        return None;
    }
    let (mut bytes, origin, extent, handles, count) = if emf {
        let size = dword(data, 4)? as usize;
        if dword(data, 0)? != 1
            || size < 88
            || size % 4 != 0
            || dword(data, 40)? != 0x464d_4520
            || dword(data, 48)? as usize != data.len()
        {
            return None;
        }
        let x = coordinate(data, 8, true)?;
        let y = coordinate(data, 12, true)?;
        (
            data.get(size..)?,
            (x, y),
            (
                coordinate(data, 16, true)? - x + 1,
                coordinate(data, 20, true)? - y + 1,
            ),
            word(data, 56)?,
            Some(dword(data, 52)?),
        )
    } else {
        let (data, origin, extent) = if dword(data, 0)? == 0x9ac6_cdd7 {
            let checksum = data
                .get(..22)?
                .chunks_exact(2)
                .fold(0, |sum, b| sum ^ u16::from_le_bytes([b[0], b[1]]));
            if checksum != 0 || word(data, 14)? == 0 {
                return None;
            }
            let x = coordinate(data, 6, false)?;
            let y = coordinate(data, 8, false)?;
            (
                data.get(22..)?,
                (x, y),
                (
                    coordinate(data, 10, false)? - x,
                    coordinate(data, 12, false)? - y,
                ),
            )
        } else {
            (data, (0, 0), (0, 0))
        };
        if !matches!(word(data, 0)?, 1 | 2)
            || word(data, 2)? != 9
            || !matches!(word(data, 4)?, 0x100 | 0x300)
            || (dword(data, 6)? as usize).checked_mul(2)? != data.len()
        {
            return None;
        }
        (data.get(18..)?, origin, extent, word(data, 10)?, None)
    };
    if usize::from(handles) > MAX_HANDLES {
        return None;
    }
    let mut drawing = Drawing {
        tools: vec![None; usize::from(handles)],
        saved: Vec::new(),
        state: DrawingState {
            fill: "#ffffff".into(),
            stroke: "#000000".into(),
            width: 1,
            cursor: (0, 0),
            transform: None,
            winding: false,
        },
        origin,
        extent,
        svg: String::new(),
    };
    for index in 0..4096 {
        let (op, size, header) = if emf {
            let size = dword(bytes, 4)? as usize;
            if size % 4 != 0 {
                return None;
            }
            (dword(bytes, 0)?, size, 8)
        } else {
            (
                u32::from(word(bytes, 4)?),
                (dword(bytes, 0)? as usize).checked_mul(2)?,
                6,
            )
        };
        let payload = bytes.get(header..size)?;
        bytes = bytes.get(size..)?;
        if (emf && op == 14) || (!emf && op == 0) {
            if !bytes.is_empty()
                || drawing.svg.is_empty()
                || count.is_some_and(|n| n != index + 2)
                || emf && (size != 20 || dword(payload, 0)? != 0 || dword(payload, 8)? != 20)
                || !emf && size != 6
            {
                return None;
            }
            let (x, y) = drawing.origin;
            let (w, h) = drawing.extent;
            if !(1..=8192).contains(&w) || !(1..=8192).contains(&h) || w * h > 4_194_304 {
                return None;
            }
            let svg = format!(
                r#"<svg xmlns="http://www.w3.org/2000/svg" width="{w}" height="{h}" viewBox="{x} {y} {w} {h}">{}</svg>"#,
                drawing.svg
            );
            return (svg.len() <= MAX_BYTES).then(|| svg.into_bytes());
        }
        drawing.draw(op, payload, emf)?;
    }
    None
}

#[cfg(test)]
mod tests {
    #[test]
    fn emf_transform_and_cursor_are_scoped_to_the_saved_context() {
        let mut header = [0_u32; 22];
        header[..6].copy_from_slice(&[1, 88, 0, 0, 79, 39]);
        let records = [
            33,
            8,
            35,
            32,
            1_f32.to_bits(),
            0,
            0,
            1_f32.to_bits(),
            4_f32.to_bits(),
            0,
            54,
            16,
            8,
            9,
            34,
            12,
            u32::MAX,
            54,
            16,
            7,
            8,
            14,
            20,
            0,
            0,
            20,
        ];
        header[10..15].copy_from_slice(&[
            0x464d_4520,
            0x10000,
            88 + 4 * records.len() as u32,
            7,
            1,
        ]);
        let mut data: Vec<_> = header
            .into_iter()
            .chain(records)
            .flat_map(u32::to_le_bytes)
            .collect();
        let svg = String::from_utf8(super::project(&data, "image/emf").expect("valid EMF"))
            .expect("UTF-8");
        assert_eq!(
            svg.matches("matrix(1 0 0 1 4 0)").count(),
            1,
            "only the first line is translated"
        );
        assert_eq!(
            svg.matches(r#"x1="0" y1="0""#).count(),
            2,
            "cursor is restored"
        );
        data[104..108].copy_from_slice(&f32::NAN.to_le_bytes());
        assert!(
            super::project(&data, "image/emf").is_none(),
            "invalid matrix falls back"
        );
    }

    #[test]
    fn emf_records_are_all_or_nothing() {
        let mut header = [0_u32; 22];
        header[..6].copy_from_slice(&[1, 88, 0, 0, 79, 39]);
        header[10..15].copy_from_slice(&[0x464d_4520, 0x10000, 164, 5, 1]);
        let records = [
            27, 16, 1, 2, 54, 16, 78, 35, 42, 24, 4, 5, 20, 19, 14, 20, 0, 0, 20,
        ];
        let mut data: Vec<_> = header
            .into_iter()
            .chain(records)
            .flat_map(u32::to_le_bytes)
            .collect();
        let svg = String::from_utf8(super::project(&data, "image/x-emf").expect("complete EMF"))
            .expect("UTF-8");
        assert!(
            svg.contains(r#"<line x1="1" y1="2" x2="78" y2="35""#)
                && svg.contains(r#"<ellipse cx="12" cy="12" rx="8" ry="7""#),
            "preserve drawing order and geometry"
        );
        data[120] = 0xff;
        assert!(
            super::project(&data, "image/emf").is_none(),
            "never return a partial preview"
        );
        data[120] = 42;
        data[124] = 0;
        assert!(
            super::project(&data, "image/emf").is_none(),
            "reject a zero-length record"
        );
    }
}
