//! Worker-owned Hunspell-format dictionary. The only persistent data is the parsed lexicon.

use js_sys::{Uint8Array, Uint32Array};
use office_wasm_bridge::{
    BoundaryCopyStats, BridgeError, copy_bytes_in, copy_bytes_out, copy_indices_in, error_to_js,
    to_control,
};
use spellbook::Dictionary;
use wasm_bindgen::prelude::*;

const MAX_AFF_BYTES: u32 = 2 * 1024 * 1024;
const MAX_DIC_BYTES: u32 = 16 * 1024 * 1024;
const MAX_BATCH_WORDS: u32 = 512;
const MAX_WORD_BYTES: usize = 256;

fn invalid(message: impl Into<String>) -> JsValue {
    error_to_js(BridgeError::new("DOCUMENT_SPELLING_DATA", message))
}

fn read_utf8(bytes: &[u8]) -> Result<&str, JsValue> {
    std::str::from_utf8(bytes).map_err(|_| invalid("Dictionary is not UTF-8"))
}

/// Owns a compiled dictionary; free it when its worker evicts the language.
#[wasm_bindgen]
pub struct DocumentSpellingDictionary {
    dictionary: Dictionary,
    transfer: BoundaryCopyStats,
}

/// Load original UTF-8 dictionary files using one copy per buffer into WASM.
#[wasm_bindgen]
pub fn create_document_spelling_dictionary(
    aff: Uint8Array,
    dic: Uint8Array,
) -> Result<DocumentSpellingDictionary, JsValue> {
    let mut transfer = BoundaryCopyStats::default();
    let aff = copy_bytes_in(&aff, MAX_AFF_BYTES, &mut transfer)?;
    let dic = copy_bytes_in(&dic, MAX_DIC_BYTES, &mut transfer)?;
    let dictionary = Dictionary::new(read_utf8(&aff)?, read_utf8(&dic)?)
        .map_err(|error| invalid(format!("Cannot read spelling dictionary: {error}")))?;
    Ok(DocumentSpellingDictionary {
        dictionary,
        transfer,
    })
}

#[wasm_bindgen]
impl DocumentSpellingDictionary {
    /// Check packed UTF-8 words. The offsets start at zero and end at the buffer length.
    /// Each result is 0 (misspelled) or 1 (valid), in input order.
    pub fn check_batch(
        &mut self,
        text: Uint8Array,
        offsets: Uint32Array,
    ) -> Result<Uint8Array, JsValue> {
        if !(2..=MAX_BATCH_WORDS + 1).contains(&offsets.length()) {
            return Err(invalid("Invalid spelling batch size"));
        }
        let text = copy_bytes_in(
            &text,
            MAX_BATCH_WORDS * MAX_WORD_BYTES as u32,
            &mut self.transfer,
        )?;
        let offsets = copy_indices_in(&offsets, (MAX_BATCH_WORDS + 1) * 4, &mut self.transfer)?;
        let text = std::str::from_utf8(&text).map_err(|_| invalid("Invalid word encoding"))?;
        if offsets.first() != Some(&0) || offsets.last().copied() != Some(text.len() as u32) {
            return Err(invalid("Invalid spelling batch boundaries"));
        }
        let checker = self.dictionary.checker();
        let checked: Result<Vec<_>, _> = offsets
            .windows(2)
            .map(|window| {
                let start = window[0] as usize;
                let end = window[1] as usize;
                if start >= end || end - start > MAX_WORD_BYTES {
                    return Err(invalid("Invalid spelling word length"));
                }
                let word = text
                    .get(start..end)
                    .ok_or_else(|| invalid("Invalid UTF-8 word boundaries"))?;
                Ok(u8::from(checker.check(word)))
            })
            .collect();
        copy_bytes_out(&checked?, &mut self.transfer)
    }

    /// Compute suggestions only for the word being reviewed, retaining dictionary order.
    pub fn suggest(&mut self, word: Uint8Array) -> Result<JsValue, JsValue> {
        let word = copy_bytes_in(&word, MAX_WORD_BYTES as u32, &mut self.transfer)?;
        let word = std::str::from_utf8(&word).map_err(|_| invalid("Invalid word encoding"))?;
        if word.is_empty() {
            return Err(invalid("Invalid spelling word length"));
        }
        let mut suggestions = Vec::new();
        self.dictionary.suggest(word, &mut suggestions);
        suggestions.truncate(16);
        self.transfer.control_dto_conversions += 1;
        to_control(&suggestions)
    }

    /// Actual copies between JavaScript and WASM, cumulative for this dictionary owner.
    pub fn transfer_stats(&mut self) -> Result<JsValue, JsValue> {
        self.transfer.control_dto_conversions += 1;
        to_control(&self.transfer)
    }
}

#[cfg(test)]
mod browser_tests {
    use super::*;
    use wasm_bindgen_test::*;

    wasm_bindgen_test_configure!(run_in_browser);

    #[wasm_bindgen_test]
    fn hunspell_affixes_and_suggestions_through_wasm_buffers() {
        let mut dictionary = create_document_spelling_dictionary(
            Uint8Array::from(
                &include_bytes!("../../../../../public/document-spelling/en_US/en_US.aff")[..],
            ),
            Uint8Array::from(
                &include_bytes!("../../../../../public/document-spelling/en_US/en_US.dic")[..],
            ),
        )
        .expect("bundled English aff/dic must parse");
        let words = Uint8Array::from(&b"walkingspeling"[..]);
        let starts = Uint32Array::from(&[0, 7, 14][..]);
        let flags = dictionary
            .check_batch(words, starts)
            .expect("valid word boundaries");
        let suggestions: Vec<String> = office_wasm_bridge::from_control(
            dictionary
                .suggest(Uint8Array::from(&b"speling"[..]))
                .expect("dictionary returns suggestions"),
        )
        .expect("the suggestions are an array of strings");
        drop(dictionary);
        assert_eq!(flags.to_vec(), [1, 0], "output must survive owner release");
        assert!(
            suggestions.iter().any(|word| word == "spelling"),
            "expected spelling"
        );
    }
}
