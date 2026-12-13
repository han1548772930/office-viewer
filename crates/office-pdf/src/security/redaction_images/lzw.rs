//! Strict PDF LZW decoding, ISO 32000-1 §7.4.4.2–3. See PDF-PORT-NOTICE.

use std::mem;

use super::{ImageBudget, UNSUPPORTED};
use crate::document::page_tree::PdfError;

const CLEAR: usize = 256;
const END: usize = 257;
const FIRST: usize = 258;
const CAPACITY: usize = 1 << 12;

struct Codes<'a> {
    bytes: &'a [u8],
    pending: usize,
    count: usize,
}

impl Codes<'_> {
    fn read(&mut self, width: usize) -> Result<usize, PdfError> {
        while self.count < width {
            let (&byte, rest) = self.bytes.split_first().ok_or(UNSUPPORTED)?;
            self.bytes = rest;
            self.pending = (self.pending << 8) | usize::from(byte);
            self.count += 8;
        }
        self.count -= width;
        let code = self.pending >> self.count;
        self.pending &= (1 << self.count) - 1;
        Ok(code)
    }
}

/// The previous phrase plus the first byte of the next one is a contiguous span
/// of already decoded output. Keep offsets instead of expanding a prefix chain.
pub(super) fn decode(
    input: &[u8],
    expected: usize,
    early_change: usize,
    budget: &mut ImageBudget,
) -> Result<Vec<u8>, PdfError> {
    decode_bounded(input, Some(expected), early_change, budget)
}

pub(super) fn decode_bounded(
    input: &[u8],
    exact: Option<usize>,
    early_change: usize,
    budget: &mut ImageBudget,
) -> Result<Vec<u8>, PdfError> {
    let mut codes = Codes {
        bytes: input,
        pending: 0,
        count: 0,
    };
    if early_change > 1 || codes.read(9)? != CLEAR {
        return Err(UNSUPPORTED);
    }
    // There cannot be more dictionary insertions than input bytes or decoded bytes.
    let entries = CAPACITY.min(
        input
            .len()
            .min(exact.unwrap_or(budget.bytes_left))
            .saturating_add(FIRST),
    );
    let cost = entries * mem::size_of::<(usize, usize)>();
    budget.bytes_left = budget.bytes_left.checked_sub(cost).ok_or(PdfError::Limit)?;
    budget.visits_left = budget
        .visits_left
        .checked_sub(input.len())
        .ok_or(PdfError::Limit)?;
    let mut table = vec![(0usize, 0usize); entries];
    let expected = exact.unwrap_or(budget.bytes_left.min(budget.visits_left));
    let mut output = Vec::<u8>::with_capacity(exact.unwrap_or(0));
    let mut next = FIRST;
    let mut width = 9;
    let mut previous: Option<usize> = None;
    loop {
        let code = codes.read(width)?;
        match code {
            CLEAR => {
                next = FIRST;
                width = 9;
                previous = None;
                continue;
            }
            END => {
                if codes.bytes.is_empty()
                    && codes.pending == 0
                    && exact.is_none_or(|length| output.len() == length)
                {
                    return Ok(output);
                }
                return Err(UNSUPPORTED);
            }
            _ if next >= CAPACITY || code > next => return Err(UNSUPPORTED),
            _ => {}
        }
        let start = output.len();
        let count = if code < CLEAR {
            1
        } else if code == next {
            start - previous.ok_or(UNSUPPORTED)? + 1
        } else {
            let (from, end) = table[code];
            end - from
        };
        if count > expected - start {
            return Err(if exact.is_some() {
                UNSUPPORTED
            } else {
                PdfError::Limit
            });
        }
        if exact.is_none() {
            super::predictor::reserve_chunk(&mut output, count, budget)?;
        }
        if code < CLEAR {
            output.push(code as u8);
        } else if code == next {
            // The new dictionary entry is itself the next phrase.
            let from = previous.ok_or(UNSUPPORTED)?;
            output.extend_from_within(from..start);
            output.push(output[from]);
        } else {
            let (from, end) = table[code];
            output.extend_from_within(from..end);
        }
        if let Some(from) = previous {
            table[next] = (from, start + 1);
            next += 1;
            if width < 12 && next + early_change == 1 << width {
                width += 1;
            }
        }
        previous = Some(start);
    }
}

#[cfg(test)]
mod tests {
    use super::{CLEAR, END, ImageBudget, decode};

    fn pack(words: &[(usize, usize)]) -> Vec<u8> {
        let mut bytes = Vec::new();
        let mut count = 0;
        for &(word, width) in words {
            for shift in (0..width).rev() {
                if count % 8 == 0 {
                    bytes.push(0);
                }
                bytes[count / 8] |= (((word >> shift) & 1) as u8) << (7 - count % 8);
                count += 1;
            }
        }
        bytes
    }

    #[test]
    fn pdf_reference_sequence_and_restart() {
        let sample = [0x80, 0x0b, 0x60, 0x50, 0x22, 0x0c, 0x0c, 0x85, 0x01];
        let mut budget = ImageBudget::new(1 << 20);
        assert_eq!(decode(&sample, 10, 1, &mut budget).unwrap(), b"-----A---B");
        let reset = pack(&[
            (CLEAR, 9),
            (7, 9),
            (258, 9),
            (CLEAR, 9),
            (8, 9),
            (258, 9),
            (END, 9),
        ]);
        assert_eq!(
            decode(&reset, 6, 1, &mut budget).unwrap(),
            [7, 7, 7, 8, 8, 8]
        );
    }

    #[test]
    fn both_early_change_modes_reach_twelve_bits_and_reset_mid_byte() {
        for early in [0, 1] {
            let mut words = vec![(CLEAR, 9)];
            for index in 0..2000 {
                let width = match index + early {
                    0..=254 => 9,
                    255..=766 => 10,
                    767..=1790 => 11,
                    _ => 12,
                };
                words.push((index % 251, width));
            }
            words.extend([(CLEAR, 12), (17, 9), (END, 9)]);
            let mut expected: Vec<_> = (0..2000).map(|i| (i % 251) as u8).collect();
            expected.push(17);
            let bytes = pack(&words);
            let mut budget = ImageBudget::new(4 << 20);
            assert_eq!(decode(&bytes, 2001, early, &mut budget).unwrap(), expected);
            assert!(decode(&bytes, 2001, 1 - early, &mut budget).is_err());
        }
    }

    #[test]
    fn reject_invalid_dictionary_padding_length_and_budget() {
        let invalid = |data: &[u8]| decode(data, 1, 1, &mut ImageBudget::new(1 << 20)).is_err();
        for codes in [
            vec![7, END],
            vec![CLEAR, 258, END],
            vec![CLEAR, 7, 259, END],
            vec![CLEAR, 7],
            vec![CLEAR, END],
            vec![CLEAR, 7, 258, END],
        ] {
            assert!(invalid(&pack(
                &codes.into_iter().map(|c| (c, 9)).collect::<Vec<_>>()
            )));
        }
        let mut good = pack(&[(CLEAR, 9), (7, 9), (END, 9)]);
        assert!(decode(&good, 1, 1, &mut ImageBudget::new(64)).is_err());
        good.push(0);
        assert!(invalid(&good));
        good.pop();
        *good.last_mut().unwrap() |= 1;
        assert!(invalid(&good));
    }
}
