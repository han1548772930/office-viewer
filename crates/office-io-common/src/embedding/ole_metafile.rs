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

/// Project one full-frame BI_RGB or BI_BITFIELDS record. Metadata can differ between producers,
/// but every record, source offset, raster operation and payload size must match.
pub fn bitmap(input: &[u8], mime: &str) -> Option<Vec<u8>> {
    if input.len() > 3 * 1024 * 1024 {
        return None;
    }
    let emf = match mime {
        "image/emf" | "image/x-emf" => true,
        "image/wmf" | "image/x-wmf" => false,
        _ => return None,
    };
    let (data, dib, header_start) = if emf {
        let trailer = [
            14, 0, 0, 0, 20, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 20, 0, 0, 0,
        ];
        (input.strip_suffix(&trailer)?, 168, 0)
    } else {
        let skip = if input.starts_with(&[1, 0, 9, 0]) {
            22
        } else {
            0
        };
        (input.strip_suffix(&[3, 0, 0, 0, 0, 0])?, 96 - skip, skip)
    };
    let info = data.get(dib..dib + 40)?;
    let word =
        |at: usize| u32::from_le_bytes(info[at..at + 4].try_into().expect("bounded DIB field"));
    let w = word(4);
    let signed_height = word(8) as i32;
    let h = signed_height.unsigned_abs();
    let depth = word(12) >> 16;
    if word(12) & 0xffff != 1 || !matches!(depth, 1 | 4 | 8 | 16 | 24 | 32) {
        return None;
    }
    let colors = match (depth, word(32)) {
        (1..=8, 0) => 1 << depth,
        (1..=8, count) if count <= 1 << depth => count,
        (_, 0) => 0,
        _ => return None,
    };
    let (palette_bytes, masks) = match (word(16), depth) {
        (0, 16) => (0, Some([0x1f, 0x3e0, 0x7c00])),
        (0, _) => (colors * 4, None),
        (3, 16 | 32) => {
            let mut channels = [0_u32; 3];
            let mut used = 0;
            for (channel, bytes) in channels
                .iter_mut()
                .rev()
                .zip(data.get(dib + 40..dib + 52)?.chunks_exact(4))
            {
                let mask = u32::from_le_bytes(bytes.try_into().ok()?);
                if mask == 0 || mask & used != 0 || mask.leading_zeros() < 32 - depth {
                    return None;
                }
                let range = mask >> mask.trailing_zeros();
                if range & range.wrapping_add(1) != 0 {
                    return None;
                }
                used |= mask;
                *channel = mask;
            }
            (12, Some(channels))
        }
        _ => return None,
    };
    if !(1..=8192).contains(&w) || !(1..=8192).contains(&h) {
        return None;
    }
    let stride = (w * depth).div_ceil(32) * 4;
    let bits = stride * h;
    let offset = dib + 40 + palette_bytes as usize;
    if data.len() != offset + bits as usize
        || word(0) != 40
        || word(20) != 0 && word(20) != bits
        || word(36) > colors
    {
        return None;
    }
    let mut expected = Vec::with_capacity(dib + header_start);
    if emf {
        emf_header(&mut expected, w, h, bits + palette_bytes);
        expected[140..144].copy_from_slice(&(40 + palette_bytes).to_le_bytes());
        expected[144..148].copy_from_slice(&(120 + palette_bytes).to_le_bytes());
        expected[148..152].copy_from_slice(&bits.to_le_bytes());
    } else {
        wmf_header(&mut expected, w as u16, h as u16, bits + palette_bytes);
    }
    if data[..dib] != expected[header_start..] {
        return None;
    }
    // Use a positive height and remove the reserved high byte in BGRX.
    let out_stride = (w * 3).next_multiple_of(4);
    let size = out_stride * h;
    if size > 3 * 1024 * 1024 {
        return None;
    }
    let palette = &data[dib + 40..offset];
    let mut bmp = Vec::with_capacity(54 + size as usize);
    bmp.extend_from_slice(b"BM");
    dwords(
        &mut bmp,
        &[
            54 + size,
            0,
            54,
            40,
            w,
            h,
            0x0018_0001,
            0,
            size,
            word(24),
            word(28),
            0,
            0,
        ],
    );
    for y in 0..h {
        let row = if signed_height < 0 { h - y - 1 } else { y };
        let start = offset + (stride * row) as usize;
        let pixels = &data[start..start + (w * depth).div_ceil(8) as usize];
        let end = bmp.len() + out_stride as usize;
        if depth <= 8 {
            for x in 0..w {
                let bit = x * depth;
                let shift = 8 - depth - bit % 8;
                let index = (pixels[(bit / 8) as usize] >> shift) & (255 >> (8 - depth));
                let at = usize::from(index) * 4;
                bmp.extend_from_slice(palette.get(at..at + 3)?);
            }
        } else if let Some(channels) = masks {
            for pixel in pixels.chunks_exact((depth / 8) as usize) {
                let mut bytes = [0; 4];
                bytes[..pixel.len()].copy_from_slice(pixel);
                let value = u32::from_le_bytes(bytes);
                for mask in channels {
                    let shift = mask.trailing_zeros();
                    let max = u64::from(mask >> shift);
                    let sample = u64::from((value & mask) >> shift);
                    bmp.push(((sample * 255 + max / 2) / max) as u8);
                }
            }
        } else if depth == 24 {
            bmp.extend_from_slice(pixels);
        } else {
            for pixel in pixels.chunks_exact(4) {
                bmp.extend_from_slice(&pixel[..3]);
            }
        }
        bmp.resize(end, 0);
    }
    Some(bmp)
}

#[cfg(test)]
mod tests {
    use super::{bitmap, encode};
    #[test]
    fn rgb555_and_explicit_rgb565_previews_validate_channel_masks() {
        for (mime, dib) in [("image/emf", 168), ("image/wmf", 96)] {
            let mut rgb = encode(&[0; 3], 1, 1, mime, 4096).expect("one padded row");
            rgb[dib + 14] = 16;
            rgb[dib + 40..dib + 42].copy_from_slice(&0x7c10u16.to_le_bytes());
            assert_eq!(
                &bitmap(&rgb, mime).expect("RGB555")[54..],
                &[132, 0, 255, 0]
            );
            let mut file = Vec::new();
            if dib == 168 {
                super::emf_header(&mut file, 2, 1, 16);
                file[140..152].copy_from_slice(&[52, 0, 0, 0, 132, 0, 0, 0, 4, 0, 0, 0]);
            } else {
                super::wmf_header(&mut file, 2, 1, 16);
            }
            super::dwords(
                &mut file,
                &[40, 2, 1, 0x100001, 3, 4, 0, 0, 0, 0, 0xf800, 0x07e0, 0x1f],
            );
            super::words(&mut file, &[0x07e0, 0x001f]);
            if dib == 168 {
                super::dwords(&mut file, &[14, 20, 0, 0, 20]);
            } else {
                super::words(&mut file, &[3, 0, 0]);
            }
            assert_eq!(
                &bitmap(&file, mime).expect("RGB565")[54..],
                &[0, 255, 0, 255, 0, 0, 0, 0]
            );
            for bad in [0_u32, 0x11, 0x3f, 0x10000] {
                file[dib + 48..dib + 52].copy_from_slice(&bad.to_le_bytes());
                assert!(
                    bitmap(&file, mime).is_none(),
                    "reject invalid blue mask {bad:x}"
                );
            }
        }
    }

    #[test]
    fn indexed_previews_use_high_bits_first_and_validate_palette_indices() {
        for (mime, dib) in [("image/emf", 168), ("image/wmf", 96)] {
            for depth in [1u8, 4, 8] {
                let mut file = Vec::new();
                if dib == 168 {
                    super::emf_header(&mut file, 3, 1, 12);
                    file[140..152].copy_from_slice(&[48, 0, 0, 0, 128, 0, 0, 0, 4, 0, 0, 0]);
                } else {
                    super::wmf_header(&mut file, 3, 1, 12);
                }
                super::dwords(
                    &mut file,
                    &[40, 3, 1, 1 + (u32::from(depth) << 16), 0, 4, 0, 0, 2, 0],
                );
                file.extend_from_slice(&[1, 2, 3, 0, 4, 5, 6, 0]);
                file.extend_from_slice(match depth {
                    1 => &[0xa0, 0, 0, 0],
                    4 => &[0x10, 0x10, 0, 0],
                    _ => &[1, 0, 1, 0],
                });
                if dib == 168 {
                    super::dwords(&mut file, &[14, 20, 0, 0, 20]);
                } else {
                    super::words(&mut file, &[3, 0, 0]);
                }
                let bmp = bitmap(&file, mime).expect("indexed DIB");
                assert_eq!(
                    &bmp[54..],
                    &[4, 5, 6, 1, 2, 3, 4, 5, 6, 0, 0, 0],
                    "RGBQUAD indices"
                );
                if depth != 1 {
                    file[dib + 48] = 255;
                    assert!(bitmap(&file, mime).is_none(), "palette index overflow");
                }
            }
        }
    }
    #[test]
    fn unprefixed_wmf_and_emf_accept_top_down_rgbx_with_implicit_image_size() {
        for (mime, dib, skip) in [("image/wmf", 96, 22), ("image/emf", 168, 0)] {
            let mut file = encode(&[0; 6], 1, 2, mime, 4096).unwrap();
            file[dib + 8..dib + 12].copy_from_slice(&(-2i32).to_le_bytes());
            file[dib + 14] = 32;
            file[dib + 20..dib + 24].fill(0);
            file[dib + 40..dib + 48].copy_from_slice(&[1, 2, 3, 9, 4, 5, 6, 9]);
            let bmp = bitmap(&file[skip..], mime).expect("one RGBX preview");
            assert_eq!(&bmp[54..], &[4, 5, 6, 0, 1, 2, 3, 0]);
            file[dib + 16] = 1;
            assert!(
                bitmap(&file[skip..], mime).is_none(),
                "reject compressed DIBs"
            );
        }
    }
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
