//! ISO 32000-1 §7.4.6. Decode a single bounded bit plane into the same
//! MSB-first row layout used by lossless stencils. See PDF-PORT-NOTICE.

use hayro_ccitt::{DecodeSettings, Decoder, DecoderContext, EncodingMode};
use lopdf::{Dictionary, Object};

use super::{ImageBudget, MAX_PIXELS, MAX_SIDE, UNSUPPORTED};
use crate::document::page_tree::PdfError;

struct PackedRows {
    data: Vec<u8>,
    width: usize,
    column: usize,
    offset: usize,
    invalid: bool,
}

impl Decoder for PackedRows {
    fn push_pixels(&mut self, one: bool, count: u32) {
        let count = count as usize;
        if self.offset >= self.data.len() || count > self.width - self.column {
            self.invalid = true;
            return;
        }
        let end = self.column + count;
        if one {
            for column in self.column..end {
                self.data[self.offset + column / 8] |= 0x80 >> (column % 8);
            }
        }
        self.column = end;
    }

    fn next_line(&mut self) {
        self.invalid |= self.column != self.width || self.offset >= self.data.len();
        self.column = 0;
        self.offset += self.width.div_ceil(8);
    }
}

pub(super) fn decode(
    data: &[u8],
    parameters: Option<&Object>,
    width: usize,
    height: usize,
    budget: &mut ImageBudget,
) -> Result<Vec<u8>, PdfError> {
    if !(1..=MAX_SIDE).contains(&width) || !(1..=MAX_SIDE).contains(&height)
        || width * height > MAX_PIXELS
    {
        return Err(PdfError::Limit);
    }
    let empty = Dictionary::new();
    let fields = parameters.map(Object::as_dict).transpose()?.unwrap_or(&empty);
    if fields.iter().any(|(name, _)| !matches!(name.as_slice(), b"K" | b"EndOfLine"
        | b"EncodedByteAlign" | b"Columns" | b"Rows" | b"EndOfBlock" | b"BlackIs1"
        | b"DamagedRowsBeforeError"))
    {
        return Err(UNSUPPORTED);
    }
    let number = |key: &[u8], default: i64| -> Result<i64, PdfError> {
        fields.get(key).map_or(Ok(default), |value| Ok(value.as_i64()?))
    };
    let flag = |key: &[u8], default: bool| -> Result<bool, PdfError> {
        fields.get(key).map_or(Ok(default), |value| Ok(value.as_bool()?))
    };
    let rows = number(b"Rows", 0)?;
    if number(b"Columns", 1728)? != width as i64 || rows != 0 && rows != height as i64
        || number(b"DamagedRowsBeforeError", 0)? != 0 || data.is_empty()
    {
        return Err(UNSUPPORTED);
    }
    let encoding = match number(b"K", 0)? {
        ..=-1 => EncodingMode::Group4,
        0 => EncodingMode::Group3_1D,
        k => EncodingMode::Group3_2D { k: u32::try_from(k).map_err(|_| UNSUPPORTED)? },
    };
    let settings = DecodeSettings {
        columns: width as u32,
        rows: height as u32,
        encoding,
        end_of_block: flag(b"EndOfBlock", true)?,
        end_of_line: flag(b"EndOfLine", false)?,
        rows_are_byte_aligned: flag(b"EncodedByteAlign", false)?,
        invert_black: flag(b"BlackIs1", false)?,
    };
    // The caller already charged the packed output. Allow for both changing
    // element vectors, capacity growth and the encoded input bit walk.
    let work = data.len().checked_mul(8).and_then(|n| n.checked_add(width * height)).ok_or(PdfError::Limit)?;
    budget.visits_left = budget.visits_left.checked_sub(work).ok_or(PdfError::Limit)?;
    budget.bytes_left = budget.bytes_left.checked_sub(64 * width.max(4)).ok_or(PdfError::Limit)?;
    let mut plane = PackedRows {
        data: vec![0; width.div_ceil(8) * height], width, column: 0, offset: 0, invalid: false,
    };
    let mut context = DecoderContext::new(settings);
    hayro_ccitt::decode(data, &mut plane, &mut context).map_err(|_| UNSUPPORTED)?;
    if plane.invalid || plane.column != 0 || plane.offset != plane.data.len() {
        return Err(UNSUPPORTED);
    }
    Ok(plane.data)
}

#[cfg(test)]
mod tests {
    use lopdf::{Object, dictionary};

    use super::{ImageBudget, decode};

    #[test]
    fn group_three_runs_and_invalid_rows() {
        let mut budget = ImageBudget::new(1 << 20);
        let params = Object::Dictionary(dictionary! {
            "K" => 0, "Columns" => 8, "Rows" => 1, "EndOfBlock" => false,
        });
        // White run 4 (1011), black run 4 (011).
        assert_eq!(decode(&[0xb6], Some(&params), 8, 1, &mut budget).unwrap(), [0xf0]);
        assert!(decode(&[0xb6], Some(&params), 8, 2, &mut budget).is_err());
        assert!(decode(&[0xb6], Some(&params), 7, 1, &mut budget).is_err());
        assert!(decode(&[0xb6], Some(&params), 8, 1, &mut ImageBudget::new(16)).is_err());
        let short = Object::Dictionary(dictionary! { "K" => -1, "Columns" => 8, "Rows" => 9 });
        assert!(decode(&[0xff], Some(&short), 8, 9, &mut budget).is_err());
    }
}
