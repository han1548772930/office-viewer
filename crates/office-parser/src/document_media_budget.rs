//! Admit native image media before Duke allocates document assets. The actual
//! decompressed byte counts share one budget across body and auxiliary stories.

use std::io::{self, Cursor, Read};

use duke_pages::OoxmlPackage;
use zip::ZipArchive;

use crate::document_custom_xml::{ContentTypes, PackageNames};

const MAX_IMAGE_BYTES: u64 = 16 * 1024 * 1024;
const MAX_MEDIA_BYTES: u64 = 64 * 1024 * 1024;
const MAX_MEDIA_COUNT: usize = 1000;

#[derive(Default)]
struct Budget {
    bytes: u64,
    count: usize,
}

impl Budget {
    fn account(&mut self, name: &str, bytes: u64) -> Result<(), String> {
        let total = self.bytes.checked_add(bytes).ok_or("DOCUMENT_MEDIA_LIMIT: byte count overflow")?;
        let count = self.count.checked_add(1).ok_or("DOCUMENT_MEDIA_LIMIT: resource count overflow")?;
        if bytes > MAX_IMAGE_BYTES || total > MAX_MEDIA_BYTES || count > MAX_MEDIA_COUNT {
            return Err(format!("DOCUMENT_MEDIA_LIMIT: {name}; one image exceeds 16 MiB, or document images exceed 64 MiB / 1000 resources"));
        }
        self.bytes = total;
        self.count = count;
        Ok(())
    }
}

pub(crate) fn preflight(bytes: &[u8]) -> Result<(), String> {
    let mut archive = ZipArchive::new(Cursor::new(bytes)).map_err(|error| error.to_string())?;
    let names = PackageNames::read(&mut archive)?;
    let types = ContentTypes::read(&mut archive, &names)?;
    let mut budget = Budget::default();
    for index in 0..archive.len() {
        let entry = archive.by_index(index).map_err(|error| error.to_string())?;
        if entry.is_dir() { continue; }
        let name = entry.name().map_err(|error| error.to_string())?.into_owned();
        if name == "[Content_Types].xml" || !types.for_part(&name)?.starts_with("image/") { continue; }
        if entry.size() > MAX_IMAGE_BYTES || entry.size() > MAX_MEDIA_BYTES.saturating_sub(budget.bytes) {
            return Err(format!("DOCUMENT_MEDIA_LIMIT: declared image {name} exceeds the remaining native media budget"));
        }
        // Stream to a sink: do not retain another image buffer for the preflight.
        // This bounded extra decode is recorded separately in parser benchmarks.
        let count = io::copy(&mut entry.take(MAX_IMAGE_BYTES + 1), &mut io::sink()).map_err(|error| error.to_string())?;
        budget.account(&name, count)?;
    }
    Ok(())
}

pub(crate) fn validate_assets(package: &OoxmlPackage) -> Result<(), String> {
    let types = package.parts.get("[Content_Types].xml").map(|part| ContentTypes::from_xml(&part.content)).transpose()?;
    let mut budget = Budget::default();
    for (name, bytes) in &package.binary_assets {
        let image = match &types {
            Some(types) => types.for_part(name)?.starts_with("image/"),
            // A synthesized DOC without content types still has a bounded
            // binary allocation; no native asset is exempted by its extension.
            None => true,
        };
        if image { budget.account(name, bytes.len() as u64)?; }
    }
    Ok(())
}

#[cfg(test)]
mod tests {
    use super::{Budget, MAX_IMAGE_BYTES, MAX_MEDIA_BYTES, MAX_MEDIA_COUNT};

    #[test]
    fn cumulative_image_budget_does_not_reset_between_stories() {
        let mut budget = Budget::default();
        for name in ["word/media/body.png", "word/media/header.png", "word/media/footer.png", "word/media/note.png"] {
            budget.account(name, MAX_IMAGE_BYTES).expect("four bounded images fit the document budget");
        }
        assert_eq!(budget.bytes, MAX_MEDIA_BYTES, "all story resources share the same document counter");
        assert!(budget.account("word/media/extra.png", 1).is_err(), "a fifth story must not restart admission");
        assert_eq!(budget.bytes, MAX_MEDIA_BYTES, "failed admission leaves the budget unchanged");
    }

    #[test]
    fn resource_count_and_one_image_are_bounded_before_copy() {
        let mut budget = Budget::default();
        assert!(budget.account("huge.png", MAX_IMAGE_BYTES + 1).is_err(), "oversized source must fail");
        for _ in 0..MAX_MEDIA_COUNT { budget.account("small.png", 1).expect("small resource must fit"); }
        assert!(budget.account("extra.png", 1).is_err(), "many small images still require a resource limit");
    }
}
