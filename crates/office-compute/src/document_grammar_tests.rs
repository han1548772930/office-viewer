//! Deferred native contracts for the actual pinned engine, not a replacement JS rule set.

use crate::DocumentGrammar;
use crate::document_grammar::DOCUMENT_GRAMMAR_MAX_UNITS;
use crate::document_grammar::{DocumentGrammarExclusions, DocumentGrammarIgnoredRange};

#[test]
fn curated_repetition_retains_original_utf16_after_astral_text() {
    let text = "🙂 This is the the example.";
    let units: Vec<u16> = text.encode_utf16().collect();
    let result = DocumentGrammar::new("en-US")
        .expect("supported dialect")
        .check(&units)
        .expect("valid source");
    let issue = result
        .issues
        .iter()
        .find(|issue| issue.rule_id == "RepeatedWords")
        .expect("curated repeated-word rule must run");
    assert_eq!(
        String::from_utf16(&units[issue.start..issue.end]).expect("valid span"),
        "the the"
    );
    assert_eq!(
        issue.replacements,
        ["the"],
        "suggestion replaces the entire repeated span"
    );
    assert_eq!(
        issue.start,
        text[..text.find("the the").expect("source phrase")]
            .encode_utf16()
            .count(),
        "the diagnostic must be authored UTF-16, not scalar coordinates"
    );
    assert!(
        result
            .issues
            .iter()
            .all(|issue| issue.rule_id != "SpellCheck"),
        "Hunspell remains the authority for personal-dictionary spelling"
    );
}

#[test]
fn unavailable_language_and_invalid_unicode_are_explicit_errors() {
    assert!(
        DocumentGrammar::new("fr-FR").is_err(),
        "unsupported grammar cannot claim a clean result"
    );
    let mut grammar = DocumentGrammar::new("en-GB").expect("British dialect");
    assert!(
        grammar.check(&[0xd800]).is_err(),
        "unpaired authored surrogates cannot move offsets silently"
    );
    assert!(
        grammar.check(&[]).is_err(),
        "empty jobs have no meaningful analysis"
    );
    assert!(
        grammar
            .check(&vec![b'a' as u16; DOCUMENT_GRAMMAR_MAX_UNITS + 1])
            .is_err(),
        "long sentences are reported by the host before admission"
    );
}

#[test]
fn cached_rule_group_never_reuses_prior_source_coordinates() {
    let mut grammar = DocumentGrammar::new("en-US").expect("supported dialect");
    for text in [
        "This is this this example.",
        "🙂🙂 This is this this example.",
    ] {
        let units: Vec<u16> = text.encode_utf16().collect();
        let result = grammar.check(&units).expect("valid source");
        let issue = result
            .issues
            .iter()
            .find(|issue| issue.rule_id == "RepeatedWords")
            .expect("repetition diagnostic");
        assert_eq!(
            String::from_utf16(&units[issue.start..issue.end]).expect("valid span"),
            "this this"
        );
        assert!(
            issue.replacements.iter().all(|value| !value.contains('🙂')),
            "upstream chunk caches must remain in the current source coordinate space"
        );
    }
}

#[test]
fn ignored_occurrences_are_filtered_before_bounded_result_capacity() {
    let mut grammar = DocumentGrammar::new("en-US").expect("supported dialect");
    let units: Vec<u16> = "This is this this example. This is this this example."
        .encode_utf16()
        .collect();
    let initial = grammar.check(&units).expect("valid text");
    let first = initial
        .issues
        .iter()
        .find(|issue| issue.rule_id == "RepeatedWords")
        .expect("repeated word");
    let once = DocumentGrammarExclusions {
        rules: Vec::new(),
        ranges: vec![DocumentGrammarIgnoredRange {
            start: first.start,
            end: first.end,
            rule_id: first.rule_id.clone(),
        }],
    };
    let next = grammar
        .check_excluding(&units, &once)
        .expect("valid ignore");
    assert!(
        next.issues
            .iter()
            .any(|issue| issue.rule_id == "RepeatedWords" && issue.start > first.start),
        "ignoring one occurrence must leave the second reviewable"
    );
    assert!(
        next.issues
            .iter()
            .all(|issue| issue.rule_id != first.rule_id || issue.start != first.start),
        "ignored occurrences cannot consume output capacity again"
    );
    let all = DocumentGrammarExclusions {
        rules: vec!["RepeatedWords".into()],
        ranges: Vec::new(),
    };
    assert!(
        grammar
            .check_excluding(&units, &all)
            .expect("valid rule ignore")
            .issues
            .iter()
            .all(|issue| issue.rule_id != "RepeatedWords"),
        "rule ignores are independent of source text"
    );
}
