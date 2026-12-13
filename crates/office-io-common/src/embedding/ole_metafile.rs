//! A single rendered Office preview in an EMF or placeable WMF container.
//! MS-EMF EMR_STRETCHDIBITS and MS-WMF META_STRETCHDIB. No records from the input file are replayed.

const SRCCOPY: u32 = 0x00cc_0020;

fn dwords(out: &mut Vec<u8>, values: &[u32]) {
    for value in values {
        out.extend_from_slice(&value.to_le_bytes());
    }
}
fn words(out: &mut Vec<u8>, values: &[u16]) {
    for value in values {
        out.extend_from_slice(&value.to_le_bytes());
    }
}

fn emf_header(out: &mut Vec<u8>, w: u32, h: u32, bits: u32) {
    // Express CSS pixel dimensions in hundredths of a millimetre. A reference
    // device of 960 pixels per 254 mm keeps the ratio exact for small images.
    let frame = |n: u32| (n * 2540 + 48) / 96;
    dwords(
        out,
        &[
            1,
            88,
            0,
            0,
            w - 1,
            h - 1,
            0,
            0,
            frame(w),
            frame(h),
            0x464d_4520,
            0x10000,
            228 + bits,
            3,
            1,
            0,
            0,
            0,
            960,
            960,
            254,
            254,
        ],
    );
    dwords(
        out,
        &[
            0x51,
            120 + bits,
            0,
            0,
            w - 1,
            h - 1,
            0,
            0,
            0,
            0,
            w,
            h,
            80,
            40,
            120,
            bits,
            0,
            SRCCOPY,
            w,
            h,
        ],
    );
}

fn wmf_header(out: &mut Vec<u8>, w: u16, h: u16, bits: u32) {
    let placeable = [0xcdd7, 0x9ac6, 0, 0, 0, w, h, 96, 0, 0];
    words(out, &placeable);
    words(out, &[placeable.iter().fold(0, |a, v| a ^ v)]);
    // WMF lengths count 16-bit words and exclude the placeable header.
    let largest = (68 + bits) / 2;
    words(out, &[1, 9, 0x0300]);
    dwords(out, &[(120 + bits) / 2]);
    words(out, &[0]);
    dwords(out, &[largest]);
    words(out, &[0]);
    // MM_ANISOTROPIC, window origin, window extents, META_STRETCHDIB.
    words(
        out,
        &[4, 0, 0x0103, 8, 5, 0, 0x020b, 0, 0, 5, 0, 0x020c, h, w],
    );
    dwords(out, &[largest]);
    words(out, &[0x0f43]);
    dwords(out, &[SRCCOPY]);
    words(out, &[0, h, w, 0, 0, h, w, 0, 0]);
}

pub fn encode(
    rgb: &[u8],
    w: u32,
    h: u32,
    mime: &str,
    limit: usize,
) -> Result<Vec<u8>, &'static str> {
    let emf = match mime {
        "image/emf" | "image/x-emf" => true,
        "image/wmf" | "image/x-wmf" => false,
        _ => return Err("Unknown OLE metafile type"),
    };
    if !(1..=8192).contains(&w) || !(1..=8192).contains(&h) || rgb.len() != (w * h * 3) as usize {
        return Err("Invalid OLE metafile dimensions");
    }
    let stride = (w * 3).next_multiple_of(4);
    let bits = stride * h;
    let total = bits as usize + if emf { 228 } else { 142 };
    if total > limit {
        return Err("OLE metafile exceeds output budget");
    }
    let mut out = Vec::with_capacity(total);
    header(&mut out, emf, w, h, bits);
    // BI_RGB stores bottom-up rows of BGR triples padded to DWORD alignment.
    for row in rgb.chunks_exact((w * 3) as usize).rev() {
        let end = out.len() + stride as usize;
        for pixel in row.chunks_exact(3) {
            out.extend_from_slice(&[pixel[2], pixel[1], pixel[0]]);
        }
        out.resize(end, 0);
    }
    if emf {
        dwords(&mut out, &[14, 20, 0, 0, 20]);
    } else {
        words(&mut out, &[3, 0, 0]);
    }
    debug_assert_eq!(out.len(), total);
    Ok(out)
}

fn header(out: &mut Vec<u8>, emf: bool, w: u32, h: u32, bits: u32) {
    if emf {
        emf_header(out, w, h, bits);
    } else {
        wmf_header(out, w as u16, h as u16, bits);
    }
    dwords(out, &[40, w, h, 0x0018_0001, 0, bits, 3780, 3780, 0, 0]);
}

/// Recover the browser projection only for our single-DIB layout. Do not
/// execute records, guess offsets or rewrite the retained native media.
pub fn bitmap(input: &[u8], mime: &str) -> Option<Vec<u8>> {
    let (emf, dib, trailer): (bool, usize, &[u8]) = match mime {
        "image/emf" | "image/x-emf" => (
            true,
            168,
            &[
                14, 0, 0, 0, 20, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 20, 0, 0, 0,
            ],
        ),
        "image/wmf" | "image/x-wmf" => (false, 96, &[3, 0, 0, 0, 0, 0]),
        _ => return None,
    };
    let data = input.strip_suffix(trailer)?;
    let w = u32::from_le_bytes(data.get(dib + 4..dib + 8)?.try_into().ok()?);
    let h = u32::from_le_bytes(data.get(dib + 8..dib + 12)?.try_into().ok()?);
    if !(1..=8192).contains(&w) || !(1..=8192).contains(&h) {
        return None;
    }
    let bits = (w * 3).next_multiple_of(4) * h;
    if input.len() > 3 * 1024 * 1024 || data.len() != dib + 40 + bits as usize {
        return None;
    }
    let mut expected = Vec::with_capacity(dib + 40);
    header(&mut expected, emf, w, h, bits);
    if !data.starts_with(&expected) {
        return None;
    }
    let mut bmp = Vec::with_capacity(54 + bits as usize);
    bmp.extend_from_slice(b"BM");
    dwords(&mut bmp, &[54 + bits, 0, 54]);
    bmp.extend_from_slice(&data[dib..]);
    Some(bmp)
}

#[cfg(test)]
mod tests {
    use super::{bitmap, encode};
    #[test]
    fn recover_only_complete_single_dib_records_and_preserve_row_order() {
        for mime in ["image/x-emf", "image/wmf"] {
            let mut file = encode(&[1, 2, 3, 4, 5, 6], 1, 2, mime, 4096).unwrap();
            let bmp = bitmap(&file, mime).unwrap();
            assert_eq!(&bmp[54..], &[6, 5, 4, 0, 3, 2, 1, 0]);
            assert!(bitmap(&file[..file.len() - 1], mime).is_none());
            file[if mime.ends_with("emf") { 136 } else { 72 }] ^= 1;
            assert!(bitmap(&file, mime).is_none());
        }
    }
}
