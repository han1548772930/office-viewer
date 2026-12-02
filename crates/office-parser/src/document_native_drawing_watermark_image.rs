//! Native source crop, stretched fill and image tiling remain editable fields.
use super::*;

fn fraction(node: &Node, name: &str, default: f64) -> Result<f64,String> {
    let Some(value) = node.attribute_ns("",name) else { return Ok(default); };
    measurement::percentage(value).ok().filter(|value| value.is_finite() && value.abs() <= 100_000.0)
        .ok_or_else(|| invalid("drawingImageFillPercentage"))
}
fn rect(node: &Node) -> Result<Value,String> {
    let left = fraction(node,"l",0.0)?; let top = fraction(node,"t",0.0)?;
    let right = fraction(node,"r",0.0)?; let bottom = fraction(node,"b",0.0)?;
    if [left,top,right,bottom].iter().any(|value| value.abs() > 100.0) || 1.0-left-right <= 0.0 || 1.0-top-bottom <= 0.0 {
        return Err(invalid("drawingImageFillRectExtent"));
    }
    Ok(json!({"left":left,"top":top,"right":right,"bottom":bottom}))
}
fn density(bytes: &[u8]) -> Option<(f64,f64)> {
    if bytes.starts_with(b"\x89PNG\r\n\x1a\n") {
        let mut at = 8usize;
        while at.checked_add(12).is_some_and(|end| end <= bytes.len()) {
            let length = u32::from_be_bytes(bytes[at..at+4].try_into().ok()?) as usize;
            let end = at.checked_add(12)?.checked_add(length)?; if end > bytes.len() { return None; }
            if &bytes[at+4..at+8] == b"pHYs" && length == 9 && bytes[at+16] == 1 {
                let x = u32::from_be_bytes(bytes[at+8..at+12].try_into().ok()?) as f64 * 0.0254;
                let y = u32::from_be_bytes(bytes[at+12..at+16].try_into().ok()?) as f64 * 0.0254;
                if (1.0..=96000.0).contains(&x) && (1.0..=96000.0).contains(&y) { return Some((x,y)); }
            }
            if &bytes[at+4..at+8] == b"IDAT" { break; } at = end;
        }
    } else if bytes.starts_with(&[0xff,0xd8]) {
        let mut at = 2usize;
        while at.checked_add(4).is_some_and(|end| end <= bytes.len()) {
            if bytes[at] != 0xff { return None; }
            while bytes.get(at) == Some(&0xff) { at += 1; }
            let marker = *bytes.get(at)?; at += 1;
            if matches!(marker,0xd9 | 0xda) { break; } if matches!(marker,0x01 | 0xd0..=0xd8) { continue; }
            let length = u16::from_be_bytes(bytes.get(at..at+2)?.try_into().ok()?) as usize;
            if length < 2 { return None; } let end = at.checked_add(length)?; let payload = bytes.get(at+2..end)?;
            if marker == 0xe0 && payload.starts_with(b"JFIF\0") && payload.len() >= 12 {
                let scale = match payload[7] { 1 => 1.0, 2 => 2.54, _ => return None };
                let x = u16::from_be_bytes(payload[8..10].try_into().ok()?) as f64*scale;
                let y = u16::from_be_bytes(payload[10..12].try_into().ok()?) as f64*scale;
                if (1.0..=96000.0).contains(&x) && (1.0..=96000.0).contains(&y) { return Some((x,y)); }
            }
            at = end;
        }
    }
    None
}
pub(super) fn fill(node: &Node, bytes: &[u8], profile: &mut Value) -> Result<(),String> {
    let crops = node.children.iter().filter(|node| main(node,"srcRect")).collect::<Vec<_>>();
    match crops.as_slice() { [] => {}, [crop] => { profile["crop"] = rect(crop)?; }, _ => return Err(invalid("drawingAmbiguousImageCrop")) }
    let tiles = node.children.iter().filter(|node| main(node,"tile")).collect::<Vec<_>>();
    let stretches = node.children.iter().filter(|node| main(node,"stretch")).collect::<Vec<_>>();
    if tiles.len() > 1 || stretches.len() > 1 || !tiles.is_empty() && !stretches.is_empty() { return Err(invalid("drawingAmbiguousImageFillMode")); }
    if let Some(stretch) = stretches.first() {
        let rectangles = stretch.children.iter().filter(|node| main(node,"fillRect")).collect::<Vec<_>>();
        match rectangles.as_slice() { [] => {}, [fill] if !fill.attrs.is_empty() => { profile["fillRect"] = rect(fill)?; }, [_] => {},
            _ => return Err(invalid("drawingAmbiguousImageFillRect")) }
    }
    if let Some(tile) = tiles.first() {
        let scale_x = fraction(tile,"sx",1.0)?; let mut scale_y = fraction(tile,"sy",1.0)?;
        let dpi = numeric(node,"dpi",Some(0.0))?;
        let density = if dpi == 0.0 { density(bytes) } else { Some((dpi,dpi)) };
        let dpi = if let Some((x,y)) = density { scale_y *= x/y; x } else { 96.0 };
        if !(1.0..=96000.0).contains(&dpi) || !(0.000001..=100_000.0).contains(&scale_x)
            || !(0.000001..=100_000.0).contains(&scale_y) { return Err(invalid("drawingImageTileScaleOrDensity")); }
        let align = tile.attribute_ns("","algn").unwrap_or("tl"); let flip = tile.attribute_ns("","flip").unwrap_or("none");
        if !["tl","t","tr","l","ctr","r","bl","b","br"].contains(&align) || !["none","x","y","xy"].contains(&flip) { return Err(invalid("drawingImageTileAlignmentOrFlip")); }
        let x = numeric(tile,"tx",Some(0.0))?/9525.0; let y = numeric(tile,"ty",Some(0.0))?/9525.0;
        if x.abs() > 100_000.0 || y.abs() > 100_000.0 { return Err(invalid("drawingImageTileOffset")); }
        profile["tile"] = json!({"offsetX":x,"offsetY":y,"scaleX":scale_x,"scaleY":scale_y,"align":align,"flip":flip,"dpi":dpi});
    }
    Ok(())
}
