//! Local English grammar/style analysis using Harper 3.0.0's curated rules.
//! Source and license: third_party/harper/NOTICE. Spelling remains with Hunspell.

use harper_core::linting::{LintGroup, LintKind, Suggestion};
use harper_core::parsers::PlainEnglish;
use harper_core::spell::FstDictionary;
use harper_core::{Dialect, Document};
use serde::{Deserialize, Serialize};
use std::sync::Arc;

use crate::ComputeError;

/// Maximum authored UTF-16 units in one bounded paragraph job.
pub const DOCUMENT_GRAMMAR_MAX_UNITS: usize = 16_384;
/// Admission estimate includes the compiled lexicon and curated rules. This is not a heap measure.
pub const DOCUMENT_GRAMMAR_WORKING_ESTIMATE: usize = 256 * 1024 * 1024;
/// Serialized diagnostics are bounded separately from the engine working estimate.
pub const DOCUMENT_GRAMMAR_MAX_OUTPUT: usize = 1024 * 1024;
const MAX_ISSUES: usize = 256;
const MAX_REPLACEMENT_UNITS: usize = 4096;

#[derive(Default, Deserialize)]
#[serde(deny_unknown_fields)]
pub(crate) struct DocumentGrammarExclusions {
    pub(crate) rules: Vec<String>,
    pub(crate) ranges: Vec<DocumentGrammarIgnoredRange>,
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub(crate) struct DocumentGrammarIgnoredRange {
    pub(crate) start: usize,
    pub(crate) end: usize,
    pub(crate) rule_id: String,
}

/// One diagnostic in original authored UTF-16 coordinates, never normalized text coordinates.
#[derive(Debug, Serialize)]
#[serde(rename_all = "camelCase")]
#[non_exhaustive]
pub struct DocumentGrammarIssue {
    /// Inclusive source offset.
    pub start: usize,
    /// Exclusive source offset.
    pub end: usize,
    /// Stable upstream rule identifier for rule-scoped ignore.
    pub rule_id: String,
    /// Upstream category, such as Agreement, Punctuation, or Style.
    pub category: String,
    /// Original rule explanation, kept separate from the replacement.
    pub message: String,
    /// Replacements for the entire source span. Empty strings mean removal.
    pub replacements: Vec<String>,
    /// Smaller values are considered higher priority by Harper.
    pub priority: u8,
}

/// Bounded diagnostics. Truncation is explicit and must not be displayed as a clean document.
#[derive(Debug, Serialize)]
#[serde(rename_all = "camelCase")]
#[non_exhaustive]
pub struct DocumentGrammarResult {
    /// Curated engine version, distinct from the protocol version.
    pub engine: &'static str,
    /// Diagnostics sorted by source offset and priority.
    pub issues: Vec<DocumentGrammarIssue>,
    /// True when the result capacity was reached.
    pub truncated: bool,
}

/// A Worker owns one dialect and its caches. Dropping the Worker also drops retained text.
pub struct DocumentGrammar {
    // Harper requires the same shared dictionary for its document and curated rule group.
    dictionary: Arc<FstDictionary>,
    rules: LintGroup,
}

impl DocumentGrammar {
    /// Construct a supported English dialect; other languages are reported as unsupported.
    ///
    /// ```
    /// let mut grammar = office_compute::DocumentGrammar::new("en-US")?;
    /// let result = grammar.check(&"This is an test.".encode_utf16().collect::<Vec<_>>())?;
    /// # Ok::<(), office_compute::ComputeError>(())
    /// ```
    pub fn new(language: &str) -> Result<Self, ComputeError> {
        let dialect = match language {
            "en" | "en-US" => Dialect::American,
            "en-GB" => Dialect::British,
            "en-CA" => Dialect::Canadian,
            "en-AU" => Dialect::Australian,
            "en-IN" => Dialect::Indian,
            _ => {
                return Err(ComputeError::new(
                    "DOCUMENT_GRAMMAR_LANGUAGE",
                    "Unsupported grammar language",
                ));
            }
        };
        let dictionary = FstDictionary::curated();
        let mut rules = LintGroup::new_curated(Arc::clone(&dictionary), dialect);
        rules.config.set_rule_enabled("SpellCheck", false);
        Ok(Self { dictionary, rules })
    }

    /// Check one complete paragraph or sentence chunk. This upstream call is synchronous:
    /// the host must terminate the Worker for in-flight cancellation, never claim soft interruption.
    pub fn check(&mut self, text: &[u16]) -> Result<DocumentGrammarResult, ComputeError> {
        self.check_excluding(text, &DocumentGrammarExclusions::default())
    }

    pub(crate) fn check_excluding(
        &mut self,
        text: &[u16],
        exclusions: &DocumentGrammarExclusions,
    ) -> Result<DocumentGrammarResult, ComputeError> {
        if text.is_empty() || text.len() > DOCUMENT_GRAMMAR_MAX_UNITS {
            return Err(ComputeError::invalid(
                "Grammar paragraph exceeds the UTF-16 job limit",
            ));
        }
        if exclusions.rules.len() > 2000
            || exclusions.ranges.len() > 2000
            || exclusions
                .rules
                .iter()
                .any(|rule| rule.is_empty() || rule.len() > 255)
            || exclusions.ranges.iter().any(|range| {
                range.start > range.end
                    || range.end > text.len()
                    || range.rule_id.is_empty()
                    || range.rule_id.len() > 255
            })
        {
            return Err(ComputeError::invalid("Invalid grammar ignore boundaries"));
        }
        let source = String::from_utf16(text)
            .map_err(|_| ComputeError::invalid("Grammar input contains an unpaired surrogate"))?;
        let chars: Vec<char> = source.chars().collect();
        let mut units = Vec::with_capacity(chars.len() + 1);
        units.push(0);
        for ch in &chars {
            units.push(units.last().copied().unwrap_or(0) + ch.len_utf16());
        }
        let document = Document::new(&source, &PlainEnglish, self.dictionary.as_ref());
        let mut result = DocumentGrammarResult {
            engine: "harper-core/3.0.0",
            issues: Vec::new(),
            truncated: false,
        };
        let mut output_bytes = 0;
        for (rule_id, lints) in self.rules.organized_lints(&document) {
            if exclusions.rules.contains(&rule_id) {
                continue;
            }
            for lint in lints {
                if lint.lint_kind == LintKind::Spelling {
                    continue;
                }
                let start = lint.span.start;
                let end = lint.span.end;
                if start > end || end > chars.len() {
                    return Err(ComputeError::new(
                        "DOCUMENT_GRAMMAR_RANGE",
                        "Grammar engine returned an invalid source span",
                    ));
                }
                if exclusions.ranges.iter().any(|range| {
                    range.rule_id == rule_id
                        && range.start == units[start]
                        && range.end == units[end]
                }) {
                    continue;
                }
                let original: String = chars[start..end].iter().collect();
                let mut replacements = Vec::new();
                for suggestion in lint.suggestions.into_iter().take(12) {
                    let replacement = match suggestion {
                        Suggestion::ReplaceWith(value) => value.into_iter().collect::<String>(),
                        Suggestion::InsertAfter(value) => {
                            format!("{original}{}", value.into_iter().collect::<String>())
                        }
                        Suggestion::Remove => String::new(),
                    };
                    if replacement == original
                        || replacement.encode_utf16().count() > MAX_REPLACEMENT_UNITS
                        || replacement.chars().any(forbidden_replacement_char)
                        || replacements.contains(&replacement)
                    {
                        continue;
                    }
                    replacements.push(replacement);
                }
                let category = lint.lint_kind.to_string_key();
                let bytes = 128
                    + rule_id.len()
                    + category.len()
                    + lint.message.len()
                    + replacements.iter().map(String::len).sum::<usize>();
                if result.issues.len() == MAX_ISSUES
                    || output_bytes + bytes > DOCUMENT_GRAMMAR_MAX_OUTPUT
                {
                    result.truncated = true;
                    break;
                }
                output_bytes += bytes;
                result.issues.push(DocumentGrammarIssue {
                    start: units[start],
                    end: units[end],
                    rule_id: rule_id.clone(),
                    category,
                    message: lint.message,
                    replacements,
                    priority: lint.priority,
                });
            }
            if result.truncated {
                break;
            }
        }
        result.issues.sort_by(|a, b| {
            (a.start, a.priority, a.end, &a.rule_id).cmp(&(b.start, b.priority, b.end, &b.rule_id))
        });
        Ok(result)
    }
}

fn forbidden_replacement_char(ch: char) -> bool {
    ch.is_control() || matches!(ch, '\u{2028}' | '\u{2029}' | '\u{fffc}' | '\u{fffd}')
}
