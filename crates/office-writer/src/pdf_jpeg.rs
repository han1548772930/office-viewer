use super::invalid;
use crate::ExportError;

/// Checks the complete marker/scan envelope. Entropy decoding belongs to the
/// PDF reader's DCT decoder; a SOF-only synthetic fixture is rejected.
pub(super) fn dimensions(bytes: &[u8]) -> Result<(u16, u16, u8), ExportError> {
    if !bytes.starts_with(&[0xff, 0xd8]) { return Err(invalid("page is not a JPEG")); }
    let mut cursor = 2usize;
    let mut frame = None;
    let mut component_ids = [0u8; 3];
    let mut quantizers = [0u8; 3];
    let mut quantization_tables = 0u8;
    let mut dc_tables = 0u8;
    let mut ac_tables = 0u8;
    let mut scans = 0usize;
    let mut pending_marker = None;
    loop {
        let marker = if let Some(marker) = pending_marker.take() { marker } else {
            if bytes.get(cursor) != Some(&0xff) { return Err(invalid("JPEG marker sequence is invalid")); }
            while bytes.get(cursor) == Some(&0xff) { cursor += 1; }
            let marker = *bytes.get(cursor).ok_or_else(|| invalid("JPEG marker is truncated"))?;
            cursor += 1; marker
        };
        if marker == 0xd9 {
            if scans == 0 || cursor != bytes.len() { return Err(invalid("JPEG has no complete scan or has trailing bytes")); }
            return frame.map(|(w, h, n, _)| (w, h, n)).ok_or_else(|| invalid("JPEG has no supported frame"));
        }
        if matches!(marker, 0x00 | 0xd8 | 0xd0..=0xd7) { return Err(invalid("JPEG contains an unexpected standalone marker")); }
        if marker == 0x01 { continue; }
        let length = bytes.get(cursor..cursor.saturating_add(2))
            .map(|value| usize::from(u16::from_be_bytes([value[0], value[1]])))
            .filter(|length| *length >= 2).ok_or_else(|| invalid("JPEG segment length is invalid"))?;
        let end = cursor.checked_add(length).filter(|end| *end <= bytes.len()).ok_or_else(|| invalid("JPEG segment is truncated"))?;
        let segment = &bytes[cursor + 2..end]; cursor = end;
        match marker {
            0xc0..=0xc3 | 0xc5..=0xc7 | 0xc9..=0xcb | 0xcd..=0xcf => {
                if !matches!(marker, 0xc0..=0xc2) || frame.is_some() || segment.len() < 6 || segment[0] != 8 {
                    return Err(invalid("PDF page JPEG must have one supported eight-bit frame"));
                }
                let height = u16::from_be_bytes([segment[1], segment[2]]);
                let width = u16::from_be_bytes([segment[3], segment[4]]);
                let components = segment[5];
                if width == 0 || height == 0 || !matches!(components, 1 | 3) || segment.len() != 6 + usize::from(components) * 3 {
                    return Err(invalid("JPEG dimensions or color space are invalid"));
                }
                for index in 0..usize::from(components) {
                    let fields = &segment[6 + index * 3..9 + index * 3];
                    if component_ids[..index].contains(&fields[0]) || fields[2] > 3
                        || !(1..=4).contains(&(fields[1] >> 4)) || !(1..=4).contains(&(fields[1] & 15)) {
                        return Err(invalid("JPEG component or sampling declaration is invalid"));
                    }
                    component_ids[index] = fields[0]; quantizers[index] = fields[2];
                }
                frame = Some((width, height, components, marker == 0xc2));
            }
            0xdb => {
                let mut at = 0usize;
                while at < segment.len() {
                    let spec = segment[at]; at += 1;
                    if spec >> 4 > 1 || spec & 15 > 3 { return Err(invalid("JPEG quantization table identity is invalid")); }
                    at = at.checked_add(if spec >> 4 == 0 { 64 } else { 128 }).filter(|end| *end <= segment.len())
                        .ok_or_else(|| invalid("JPEG quantization table is truncated"))?;
                    quantization_tables |= 1 << (spec & 15);
                }
                if segment.is_empty() { return Err(invalid("JPEG quantization table is empty")); }
            }
            0xc4 => {
                let mut at = 0usize;
                while at < segment.len() {
                    let spec = segment[at]; at += 1;
                    if spec >> 4 > 1 || spec & 15 > 3 { return Err(invalid("JPEG Huffman table identity is invalid")); }
                    let counts = segment.get(at..at.saturating_add(16)).ok_or_else(|| invalid("JPEG Huffman table is truncated"))?;
                    let count: usize = counts.iter().map(|value| usize::from(*value)).sum();
                    if count == 0 || count > 256 { return Err(invalid("JPEG Huffman table size is invalid")); }
                    at = at.checked_add(16 + count).filter(|end| *end <= segment.len()).ok_or_else(|| invalid("JPEG Huffman symbols are truncated"))?;
                    if spec >> 4 == 0 { dc_tables |= 1 << (spec & 15); } else { ac_tables |= 1 << (spec & 15); }
                }
                if segment.is_empty() { return Err(invalid("JPEG Huffman table is empty")); }
            }
            0xdd if segment.len() != 2 => return Err(invalid("JPEG restart interval is invalid")),
            0xda => {
                let (_, _, components, progressive) = frame.ok_or_else(|| invalid("JPEG scan precedes its frame"))?;
                let count = usize::from(*segment.first().ok_or_else(|| invalid("JPEG scan header is empty"))?);
                if count == 0 || count > usize::from(components) || segment.len() != 4 + count * 2 { return Err(invalid("JPEG scan header size is invalid")); }
                let start = segment[1 + count * 2]; let end = segment[2 + count * 2]; let approximation = segment[3 + count * 2];
                if start > end || end > 63 || approximation >> 4 > 13 || approximation & 15 > 13
                    || (!progressive && (start != 0 || end != 63 || approximation != 0))
                    || (progressive && start == 0 && end != 0) || (start > 0 && count != 1) {
                    return Err(invalid("JPEG scan parameters are invalid"));
                }
                let mut used = 0u8;
                for index in 0..count {
                    let id = segment[1 + index * 2]; let tables = segment[2 + index * 2];
                    let component = component_ids[..usize::from(components)].iter().position(|value| *value == id)
                        .ok_or_else(|| invalid("JPEG scan references an unknown component"))?;
                    if used & (1 << component) != 0 || tables >> 4 > 3 || tables & 15 > 3
                        || quantization_tables & (1 << quantizers[component]) == 0
                        || (start == 0 && approximation >> 4 == 0 && dc_tables & (1 << (tables >> 4)) == 0)
                        || (end > 0 && ac_tables & (1 << (tables & 15)) == 0) {
                        return Err(invalid("JPEG scan references a missing or duplicate table/component"));
                    }
                    used |= 1 << component;
                }
                let scan_start = cursor;
                loop {
                    let value = *bytes.get(cursor).ok_or_else(|| invalid("JPEG entropy scan is truncated"))?; cursor += 1;
                    if value != 0xff { continue; }
                    while bytes.get(cursor) == Some(&0xff) { cursor += 1; }
                    let next = *bytes.get(cursor).ok_or_else(|| invalid("JPEG entropy marker is truncated"))?; cursor += 1;
                    if next == 0 || matches!(next, 0xd0..=0xd7) { continue; }
                    if cursor - scan_start <= 2 { return Err(invalid("JPEG entropy scan is empty")); }
                    pending_marker = Some(next); break;
                }
                scans += 1;
            }
            _ => {}
        }
    }
}
