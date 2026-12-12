//! Standard PDF security handler, corresponding to ONLYOFFICE x2t 17bd0351
//! PdfFile/PdfEditor.cpp::_ChangePassword and SaveNewWithPassword.

use std::collections::BTreeMap;
use std::sync::Arc;

use lopdf::encryption::crypt_filters::{Aes256CryptFilter, CryptFilter};
use lopdf::encryption::{EncryptionState, EncryptionVersion, Permissions};
use lopdf::{Document, LoadOptions, Object};
use serde::{Deserialize, Serialize};
use zeroize::Zeroizing;

use crate::document::page_tree::{self, PdfError, PdfPageSpec};

pub(crate) const MAX_PASSWORD_BYTES: usize = 127;

/// Effective operations granted by the PDF file's security handler.
#[derive(Clone, Copy, Debug, Serialize)]
#[serde(rename_all = "camelCase")]
#[non_exhaustive]
pub struct PdfFilePermissions {
    pub owner: bool,
    pub modify: bool,
    pub assemble: bool,
    pub annotate: bool,
    pub fill: bool,
    pub copy: bool,
    pub print: bool,
    pub high_quality_print: bool,
}

/// Security handler permissions to assign to readers with the opening password.
#[derive(Clone, Copy, Debug, Deserialize, Serialize)]
#[serde(default, rename_all = "camelCase", deny_unknown_fields)]
#[non_exhaustive]
pub struct PdfPermissionSettings {
    pub modify: bool,
    pub assemble: bool,
    pub annotate: bool,
    pub fill: bool,
    pub copy: bool,
    pub print: bool,
    pub high_quality_print: bool,
}

impl Default for PdfPermissionSettings {
    fn default() -> Self {
        Self {
            modify: true,
            assemble: true,
            annotate: true,
            fill: true,
            copy: true,
            print: true,
            high_quality_print: true,
        }
    }
}

impl PdfPermissionSettings {
    fn bits(self) -> Permissions {
        let mut bits = Permissions::COPYABLE_FOR_ACCESSIBILITY;
        bits.set(Permissions::MODIFIABLE, self.modify);
        bits.set(Permissions::ASSEMBLABLE, self.assemble);
        bits.set(Permissions::ANNOTABLE, self.annotate);
        bits.set(Permissions::FILLABLE, self.fill);
        bits.set(Permissions::COPYABLE, self.copy);
        bits.set(Permissions::PRINTABLE, self.print);
        bits.set(
            Permissions::PRINTABLE_IN_HIGH_QUALITY,
            self.print && self.high_quality_print,
        );
        bits
    }
}

#[derive(Clone, Copy, PartialEq, Eq)]
pub(crate) enum PdfAccess {
    View,
    Copy,
    Save,
    Export,
    Edit,
    EditAndAnnotate,
    Assemble,
    CopyPage,
    Owner,
}

impl PdfFilePermissions {
    pub(crate) fn grant(&self, access: PdfAccess) -> bool {
        match access {
            PdfAccess::View | PdfAccess::Save => true,
            PdfAccess::Copy | PdfAccess::Export => self.copy,
            PdfAccess::Edit => self.modify,
            PdfAccess::EditAndAnnotate => self.modify && self.annotate,
            PdfAccess::Assemble => self.assemble,
            PdfAccess::CopyPage => self.assemble && self.copy,
            PdfAccess::Owner => self.owner,
        }
    }
}

fn validate_password(password: &str) -> Result<(), PdfError> {
    if password.len() > MAX_PASSWORD_BYTES || password.contains('\0') {
        return Err(PdfError::Invalid("Invalid PDF password"));
    }
    Ok(())
}

pub(crate) fn reader_permissions(document: &Document) -> Option<PdfPermissionSettings> {
    let state = document.encryption_state.as_ref()?;
    let bits = state.permissions();
    let modify = bits.contains(Permissions::MODIFIABLE);
    let annotate = bits.contains(Permissions::ANNOTABLE);
    let print = bits.contains(Permissions::PRINTABLE);
    let legacy = state.revision() < 3;
    Some(PdfPermissionSettings {
        modify,
        annotate,
        print,
        assemble: if legacy {
            modify
        } else {
            bits.contains(Permissions::ASSEMBLABLE)
        },
        fill: if legacy {
            annotate
        } else {
            bits.contains(Permissions::FILLABLE)
        },
        copy: bits.contains(Permissions::COPYABLE),
        high_quality_print: print
            && (legacy || bits.contains(Permissions::PRINTABLE_IN_HIGH_QUALITY)),
    })
}

fn authenticated_permissions(
    document: &Document,
    password: &str,
) -> Result<Option<PdfFilePermissions>, PdfError> {
    let Some(state) = &document.encryption_state else {
        return Ok(None);
    };
    // The reader has already removed the encryption object. To distinguish an
    // owner credential from an opening credential, authenticate against the
    // same security dictionary and first file ID without loading pages again.
    let mut security = Document::new();
    if let Ok(id) = document.trailer.get(b"ID") {
        security.trailer.set("ID", id.clone());
    }
    let id = security.try_add_object(state.encode().map_err(lopdf::Error::from)?)?;
    security.trailer.set("Encrypt", id);
    let owner = security.authenticate_owner_password(password).is_ok();
    let reader = reader_permissions(document).ok_or(PdfError::Protected)?;
    Ok(Some(PdfFilePermissions {
        owner,
        modify: owner || reader.modify,
        annotate: owner || reader.annotate,
        print: owner || reader.print,
        assemble: owner || reader.assemble,
        fill: owner || reader.annotate || reader.fill,
        copy: owner || reader.copy,
        high_quality_print: owner || reader.high_quality_print,
    }))
}

pub(crate) fn load_authenticated(
    bytes: &[u8],
    password: Option<&str>,
    working_bytes: usize,
) -> Result<(Document, Option<PdfFilePermissions>), PdfError> {
    if bytes.len() > working_bytes / 6 {
        return Err(PdfError::Limit);
    }
    if let Some(password) = password {
        validate_password(password)?;
    }
    let options = LoadOptions {
        password: password.map(str::to_owned),
        ..LoadOptions::with_max_decompressed_size(working_bytes / 8)
    };
    let document =
        Document::load_mem_with_options(bytes, options).map_err(|error| match error {
            lopdf::Error::InvalidPassword if password.is_none() => PdfError::PasswordRequired,
            lopdf::Error::InvalidPassword => PdfError::PasswordIncorrect,
            lopdf::Error::Decryption(_) => PdfError::Protected,
            other => other.into(),
        })?;
    if document.trailer.has(b"Encrypt") {
        return Err(if password.is_some() {
            PdfError::PasswordIncorrect
        } else {
            PdfError::PasswordRequired
        });
    }
    let access = authenticated_permissions(&document, password.unwrap_or_default())?;
    Ok((document, access))
}

pub(crate) struct UnlockedPdf {
    pub bytes: Vec<u8>,
    pub protection: Option<EncryptionState>,
    pub original: Option<Vec<u8>>,
}

/// Temporary clear input for the native renderer and editor. The caller
/// restores the security handler before releasing an edited PDF.
pub(crate) fn unlock_pdf(
    bytes: Vec<u8>,
    password: &str,
    working_bytes: usize,
    access: PdfAccess,
    plan: Option<&[PdfPageSpec]>,
) -> Result<UnlockedPdf, PdfError> {
    let (mut document, permissions) = load_authenticated(&bytes, Some(password), working_bytes)?;
    if let Some(permissions) = permissions {
        if !permissions.grant(access) {
            return Err(PdfError::PermissionDenied);
        }
        if let Some(plan) = plan {
            check_write_plan(&document, permissions, access, plan)?;
        }
    }
    let protection = document.encryption_state.take();
    if protection.is_none() {
        return Ok(UnlockedPdf {
            bytes,
            protection,
            original: None,
        });
    }
    let original = matches!(access, PdfAccess::Save | PdfAccess::Export).then_some(bytes);
    let bytes = page_tree::serialize(&mut document, working_bytes / 6)?;
    Ok(UnlockedPdf {
        bytes,
        protection,
        original,
    })
}

fn check_write_plan(
    document: &Document,
    permissions: PdfFilePermissions,
    access: PdfAccess,
    plan: &[PdfPageSpec],
) -> Result<(), PdfError> {
    if plan.iter().any(|page| {
        !permissions.modify
            && (!page.text_edits.is_empty()
                || !page.links.is_empty()
                || !page.remove_link_ordinals.is_empty()
                || page.content_objects.is_some())
            || !permissions.annotate
                && (!page.annotations.is_empty() || !page.remove_annotation_ordinals.is_empty()
                    || !page.annotation_order.is_empty())
            || !permissions.fill && !page.form_values.is_empty()
    }) {
        return Err(PdfError::PermissionDenied);
    }
    if !permissions.modify || !permissions.annotate {
        let source = page_tree::source_pages(document, page_tree::page_root(document)?)?;
        for page in plan {
            let previous = page.source_index.and_then(|index| source.get(index))
                .and_then(|id| crate::content::content_objects::element_stack(document, *id));
            if page.element_stack.as_deref() != previous && (page.element_stack.is_some()
                || page.content_objects.is_some() || !page.annotations.is_empty()
                || !page.remove_annotation_ordinals.is_empty() || !page.annotation_order.is_empty()) {
                return Err(PdfError::PermissionDenied);
            }
        }
    }
    if permissions.assemble {
        return Ok(());
    }
    let source = page_tree::source_pages(document, page_tree::page_root(document)?)?;
    let extraction = access == PdfAccess::Export;
    if !extraction && plan.len() != source.len() {
        return Err(PdfError::PermissionDenied);
    }
    for (position, page) in plan.iter().enumerate() {
        let source_index = page.source_index.ok_or(PdfError::PermissionDenied)?;
        let id = *source.get(source_index).ok_or(PdfError::PermissionDenied)?;
        if (!extraction && source_index != position)
            || page.rotation != page_tree::page_geometry(document, id)?.rotation
        {
            return Err(PdfError::PermissionDenied);
        }
    }
    Ok(())
}

pub(crate) fn restore_pdf_protection(
    clear: Vec<u8>,
    protection: Option<&EncryptionState>,
    working_bytes: usize,
    output_bytes: usize,
) -> Result<Vec<u8>, PdfError> {
    let Some(protection) = protection else {
        return Ok(clear);
    };
    let mut document = page_tree::load_pdf(&clear, working_bytes)?;
    drop(clear);
    document.encrypt(protection)?;
    page_tree::serialize(&mut document, output_bytes.min(working_bytes / 6))
}

/// Export a PDF protected by the standard AES-256 revision 6 handler.
/// The owner password controls protection changes and full access.
pub fn protect_pdf(
    bytes: Vec<u8>,
    open_password: &str,
    owner_password: &str,
    permissions: PdfPermissionSettings,
    working_bytes: usize,
    output_bytes: usize,
) -> Result<Vec<u8>, PdfError> {
    validate_password(open_password)?;
    validate_password(owner_password)?;
    if owner_password.is_empty() {
        return Err(PdfError::Invalid("A PDF owner password is required"));
    }
    if open_password == owner_password
        && permissions.bits() != PdfPermissionSettings::default().bits()
    {
        return Err(PdfError::Invalid(
            "Use a distinct owner password to restrict PDF permissions",
        ));
    }
    let mut document = page_tree::load_pdf(&bytes, working_bytes)?;
    drop(bytes);
    if page_tree::has_signatures(&document) {
        return Err(PdfError::Signed);
    }
    let mut key = Zeroizing::new([0u8; 32]);
    let mut file_id = [0u8; 16];
    getrandom::fill(key.as_mut())
        .map_err(|_| PdfError::Invalid("PDF encryption randomness is unavailable"))?;
    getrandom::fill(&mut file_id)
        .map_err(|_| PdfError::Invalid("PDF encryption randomness is unavailable"))?;
    if !document.trailer.has(b"ID") {
        document.trailer.set(
            "ID",
            vec![
                Object::string_literal(file_id.to_vec()),
                Object::string_literal(file_id.to_vec()),
            ],
        );
    }
    let filter = b"StdCF".to_vec();
    let filters: BTreeMap<_, Arc<dyn CryptFilter>> = BTreeMap::from([(
        filter.clone(),
        Arc::new(Aes256CryptFilter) as Arc<dyn CryptFilter>,
    )]);
    let state = EncryptionState::try_from(EncryptionVersion::V5 {
        encrypt_metadata: true,
        crypt_filters: filters,
        file_encryption_key: key.as_ref(),
        stream_filter: filter.clone(),
        string_filter: filter,
        owner_password,
        user_password: open_password,
        permissions: permissions.bits(),
    })?;
    document.version = "2.0".into();
    document.encrypt(&state)?;
    page_tree::serialize(&mut document, output_bytes.min(working_bytes / 6))
}

#[cfg(test)]
mod tests {
    use super::{
        PdfAccess, PdfPermissionSettings, load_authenticated, protect_pdf, restore_pdf_protection,
        unlock_pdf,
    };
    use crate::document::document_info;
    use crate::document::page_tree::{self, PdfError, PdfPageSpec};

    const WORKING: usize = 32 * 1024 * 1024;
    const LIMIT: usize = 4 * 1024 * 1024;

    #[test]
    fn covered_annotation_removal_needs_both_native_permissions() {
        for (modify, annotate) in [(false, true), (true, false), (false, false), (true, true)] {
            let plain = page_tree::write_pdf(
                None,
                &[PdfPageSpec::new(None, 240.0, 320.0, 0)],
                WORKING,
                LIMIT,
            ).unwrap();
            let settings = PdfPermissionSettings { modify, annotate, ..Default::default() };
            let encrypted = protect_pdf(plain, "reader", "owner", settings, WORKING, LIMIT).unwrap();
            let access = PdfAccess::EditAndAnnotate;
            let reader = unlock_pdf(encrypted.clone(), "reader", WORKING, access, None);
            if modify && annotate {
                assert!(reader.is_ok());
            } else {
                assert!(matches!(reader, Err(PdfError::PermissionDenied)));
            }
            assert!(unlock_pdf(encrypted, "owner", WORKING, access, None).is_ok());
        }
    }

    #[test]
    fn copying_a_native_page_requires_both_reader_copy_and_assembly_permissions() {
        let plan = [PdfPageSpec::new(Some(0), 240.0, 320.0, 0)];
        for (copy, assemble) in [(false, true), (true, false), (false, false), (true, true)] {
            let plain = page_tree::write_pdf(
                None,
                &[PdfPageSpec::new(None, 240.0, 320.0, 0)],
                WORKING,
                LIMIT,
            )
            .expect("build native security fixture");
            let settings = PdfPermissionSettings {
                copy,
                assemble,
                ..Default::default()
            };
            let encrypted =
                protect_pdf(plain, "copy-reader", "copy-owner", settings, WORKING, LIMIT)
                    .expect("protect the source with independent operation permissions");
            let reader = unlock_pdf(
                encrypted.clone(),
                "copy-reader",
                WORKING,
                PdfAccess::CopyPage,
                Some(&plan),
            );
            if copy && assemble {
                assert!(
                    reader.is_ok(),
                    "both reader permissions authorize page copying"
                );
            } else {
                assert!(
                    matches!(reader, Err(PdfError::PermissionDenied)),
                    "either missing permission rejects native page copying"
                );
            }
            assert!(
                unlock_pdf(
                    encrypted,
                    "copy-owner",
                    WORKING,
                    PdfAccess::CopyPage,
                    Some(&plan)
                )
                .is_ok(),
                "an authenticated owner retains full native file access"
            );
        }
    }

    #[test]
    fn authenticate_reader_and_owner_preserves_native_aes_security_after_edit() {
        let plain = page_tree::write_pdf(
            None,
            &[PdfPageSpec::new(None, 240.0, 320.0, 0)],
            WORKING,
            LIMIT,
        )
        .expect("build plaintext test PDF");
        let permissions = PdfPermissionSettings {
            copy: false,
            print: false,
            modify: false,
            ..Default::default()
        };
        let encrypted = protect_pdf(plain, "reader-23", "owner-42", permissions, WORKING, LIMIT)
            .expect("protect file with separate passwords");
        assert!(
            matches!(
                load_authenticated(&encrypted, None, WORKING),
                Err(PdfError::PasswordRequired)
            ),
            "protected input must request a credential"
        );
        assert!(
            matches!(
                load_authenticated(&encrypted, Some("wrong"), WORKING),
                Err(PdfError::PasswordIncorrect)
            ),
            "wrong reader input must be rejected"
        );
        let info = document_info::inspect_pdf_document_with_password(
            &encrypted,
            Some("reader-23"),
            WORKING,
        )
        .expect("open with reader password");
        let access = info
            .information
            .permissions
            .expect("native file permissions");
        assert!(
            !access.owner && !access.modify && !access.copy && !access.print,
            "opening password must retain native restrictions"
        );
        assert!(
            matches!(
                unlock_pdf(
                    encrypted.clone(),
                    "reader-23",
                    WORKING,
                    PdfAccess::Copy,
                    None
                ),
                Err(PdfError::PermissionDenied)
            ),
            "restricted opening password must deny extraction"
        );

        let original = unlock_pdf(encrypted, "owner-42", WORKING, PdfAccess::Edit, None)
            .expect("owner may edit");
        let updated = page_tree::write_pdf(
            Some(&original.bytes),
            &[PdfPageSpec::new(Some(0), 240.0, 320.0, 90)],
            WORKING,
            LIMIT,
        )
        .expect("rotate the decrypted staging PDF");
        let output = restore_pdf_protection(updated, original.protection.as_ref(), WORKING, LIMIT)
            .expect("restore the original security handler");
        let read =
            document_info::inspect_pdf_document_with_password(&output, Some("reader-23"), WORKING)
                .expect("reopen edited ciphertext with its original password");
        assert_eq!(read.pages[0].rotation, 90);
        assert!(
            !read
                .information
                .permissions
                .expect("file still encrypted")
                .copy,
            "native restrictions still apply after editing"
        );
    }
}
