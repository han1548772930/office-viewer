use super::*;
const PAGE: &[u8] = include_bytes!("../../tests/fixtures/pdf-page.jpg");

#[test]
fn physical_pages_keep_order_sizes_jpeg_and_exact_cross_reference_offsets() {
    let mut writer = PdfDocument::new("中文 (title) 😀".into(), 1_000_000, 4_000_000).unwrap();
    assert_eq!(jpeg::dimensions(PAGE).unwrap(), (16, 24, 3));
    writer.append_page(794.0, 1124.0, 16, 24, PAGE).unwrap();
    writer.append_page(1124.0, 794.0, 16, 24, PAGE).unwrap();
    assert_eq!(writer.page_count(), 2);
    let result = writer.finish().unwrap();
    let text = String::from_utf8_lossy(&result);
    assert!(result.starts_with(b"%PDF-1.7"));
    assert!(text.contains("/Count 2"));
    assert!(text.contains("/MediaBox [0 0 595.5 843]"));
    assert!(text.contains("/MediaBox [0 0 843 595.5]"));
    assert!(text.contains("/Title <FEFF4E2D6587") && text.contains("D83DDE00>"));
    assert_eq!(
        result
            .windows(PAGE.len())
            .filter(|bytes| *bytes == PAGE)
            .count(),
        2
    );
    let marker = b"startxref\n";
    let at = result
        .windows(marker.len())
        .rposition(|bytes| bytes == marker)
        .unwrap()
        + marker.len();
    let xref = std::str::from_utf8(&result[at..])
        .unwrap()
        .lines()
        .next()
        .unwrap()
        .parse::<usize>()
        .unwrap();
    assert!(result[xref..].starts_with(b"xref\n0 10\n"));
    let table = std::str::from_utf8(&result[xref..]).unwrap();
    for (index, line) in table.lines().skip(3).take(9).enumerate() {
        let offset = line[..10].parse::<usize>().unwrap();
        assert!(result[offset..].starts_with(format!("{} 0 obj\n", index + 1).as_bytes()));
    }
}

#[test]
fn sof_only_truncation_and_dimension_mismatch_cannot_publish_a_partial_stream() {
    let synthetic = [
        0xff, 0xd8, 0xff, 0xc0, 0, 17, 8, 0, 24, 0, 16, 3, 1, 0x11, 0, 2, 0x11, 1, 3, 0x11, 1,
        0xff, 0xd9,
    ];
    for bytes in [&synthetic[..], &PAGE[..PAGE.len() - 2], &[]] {
        let mut writer = PdfDocument::new(String::new(), 1_000_000, 4_000_000).unwrap();
        assert_eq!(
            writer
                .append_page(100.0, 200.0, 16, 24, bytes)
                .unwrap_err()
                .code,
            "PDF_INVALID_INPUT"
        );
        assert_eq!(
            writer
                .append_page(100.0, 200.0, 16, 24, PAGE)
                .unwrap_err()
                .code,
            "PDF_WRITER_FAILED"
        );
        assert_eq!(writer.finish().unwrap_err().code, "PDF_WRITER_FAILED");
    }
    let mut writer = PdfDocument::new(String::new(), 1_000_000, 4_000_000).unwrap();
    assert_eq!(
        writer
            .append_page(100.0, 200.0, 17, 24, PAGE)
            .unwrap_err()
            .code,
        "PDF_INVALID_INPUT"
    );
    assert!(
        PdfDocument::new(String::new(), 1_000_000, 4_000_000)
            .unwrap()
            .finish()
            .is_err()
    );
}

#[test]
fn budget_errors_have_stable_codes_and_poison_the_stream() {
    let mut writer = PdfDocument::new(String::new(), 100, 100_000).unwrap();
    assert_eq!(
        writer
            .append_page(100.0, 200.0, 16, 24, PAGE)
            .unwrap_err()
            .code,
        "WASM_MEMORY_LIMIT"
    );
    assert_eq!(writer.finish().unwrap_err().code, "PDF_WRITER_FAILED");
    assert_eq!(
        PdfDocument::new("title".repeat(100), 1_000_000, 100)
            .err()
            .unwrap()
            .code,
        "WASM_MEMORY_LIMIT"
    );
}

#[test]
fn a_many_page_stream_admits_input_and_growth_under_one_working_budget() {
    let maximum = 2_000_000;
    let mut writer = PdfDocument::new("页流预算".into(), 1_000_000, maximum).unwrap();
    for _ in 0..512 {
        writer.append_page(794.0, 1124.0, 16, 24, PAGE).unwrap();
        assert!(writer.retained_bytes() + PAGE.len() <= maximum);
        assert!(writer.peak_working_bytes() <= maximum);
    }
    assert_eq!(writer.page_count(), 512);
    let result = writer.finish().unwrap();
    assert!(String::from_utf8_lossy(&result).contains("/Count 512"));
}

#[test]
fn external_title_and_page_sources_are_counted_through_stream_growth() {
    let maximum = 2_000_000;
    let title = "中文 😀".repeat(32);
    let title_bytes = title.len();
    let pointer = title.as_ptr();
    let mut writer =
        PdfDocument::new_with_external_input(title, 1_000_000, maximum, title_bytes).unwrap();
    assert_eq!(
        writer.title.as_ptr(),
        pointer,
        "construction moves the original title allocation"
    );
    assert!(
        writer.peak_working_bytes() >= writer.retained_bytes() + title_bytes,
        "constructor tracks the external UTF-8 input while growing the stream"
    );
    for _ in 0..32 {
        writer
            .append_page_with_external_input(794.0, 1124.0, 16, 24, PAGE, PAGE.len())
            .unwrap();
        assert!(
            writer.peak_working_bytes() >= writer.retained_bytes() + 2 * PAGE.len(),
            "each growth keeps both JPEG allocations live"
        );
        assert!(
            writer.peak_working_bytes() <= maximum,
            "every known growth allocation is budgeted"
        );
    }
    let output = writer.finish().unwrap();
    assert!(
        String::from_utf8_lossy(&output).contains("/Count 32"),
        "accounting must preserve complete page output"
    );
}

#[test]
fn external_input_budget_failure_poisoning_prevents_partial_pdf_publication() {
    let mut writer = PdfDocument::new(String::new(), 1_000_000, 4_000_000).unwrap();
    assert_eq!(
        writer
            .append_page_with_external_input(794.0, 1124.0, 16, 24, PAGE, 4_000_000)
            .unwrap_err()
            .code,
        "WASM_MEMORY_LIMIT"
    );
    assert_eq!(writer.finish().unwrap_err().code, "PDF_WRITER_FAILED");
    assert_eq!(
        PdfDocument::new_with_external_input("title".into(), 1_000_000, 100, 100)
            .err()
            .unwrap()
            .code,
        "WASM_MEMORY_LIMIT"
    );
}
