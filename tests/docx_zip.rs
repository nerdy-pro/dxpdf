//! Round-trip tests for dxpdf::docx::zip::PackageContents (NER21: zip 9 upgrade).

use std::io::{Cursor, Write};

use dxpdf::docx::zip::PackageContents;
use zip::write::SimpleFileOptions;

/// Build a minimal in-memory ZIP with a single deflated entry.
fn build_single_entry_zip(name: &str, content: &[u8]) -> Vec<u8> {
    let options = SimpleFileOptions::default().compression_method(zip::CompressionMethod::Deflated);
    let mut writer = zip::ZipWriter::new(Cursor::new(Vec::new()));
    writer.start_file(name, options).unwrap();
    writer.write_all(content).unwrap();
    writer.finish().unwrap().into_inner()
}

fn find_first(bytes: &[u8], needle: &[u8]) -> usize {
    bytes
        .windows(needle.len())
        .position(|w| w == needle)
        .unwrap_or_else(|| panic!("signature {needle:02x?} not found"))
}

/// Offset of the (single) local file header.
fn local_header_offset(bytes: &[u8]) -> usize {
    find_first(bytes, b"PK\x03\x04")
}

/// Offset of the (single) central directory header.
fn central_header_offset(bytes: &[u8]) -> usize {
    find_first(bytes, b"PK\x01\x02")
}

fn u16_le(bytes: &[u8], offset: usize) -> u16 {
    u16::from_le_bytes([bytes[offset], bytes[offset + 1]])
}

fn u32_le(bytes: &[u8], offset: usize) -> u32 {
    u32::from_le_bytes([
        bytes[offset],
        bytes[offset + 1],
        bytes[offset + 2],
        bytes[offset + 3],
    ])
}

/// Assert the header at `header` carries `name` at `name_offset`,
/// and return the name offset. Also verifies the declared filename length.
fn assert_header_name(
    bytes: &[u8],
    header: usize,
    name_offset: usize,
    len_offset: usize,
    name: &[u8],
) -> usize {
    assert_eq!(
        u16_le(bytes, header + len_offset) as usize,
        name.len(),
        "header filename length must match {name:?}"
    );
    let start = header + name_offset;
    assert_eq!(
        &bytes[start..start + name.len()],
        name,
        "header filename bytes must be {name:?}"
    );
    start
}

#[test]
fn valid_deflated_contents_and_names_round_trip() {
    let content_types: &[u8] = b"Content_Types payload \x00\xff\xfe plain";
    let document: &[u8] = b"document payload \x01\x02\x80 end";
    let options = SimpleFileOptions::default().compression_method(zip::CompressionMethod::Deflated);

    let mut writer = zip::ZipWriter::new(Cursor::new(Vec::new()));
    writer.start_file("[Content_Types].xml", options).unwrap();
    writer.write_all(content_types).unwrap();
    writer.start_file("/Word/Document.XML", options).unwrap();
    writer.write_all(document).unwrap();
    let bytes = writer.finish().unwrap().into_inner();

    let contents = PackageContents::from_bytes(&bytes).unwrap();

    assert_eq!(
        contents.get_part("[Content_Types].xml"),
        Some(content_types),
        "normal path must return exact payload bytes"
    );
    assert_eq!(
        contents.get_part("word/document.xml"),
        Some(document),
        "normalized (lowercase, no leading slash) lookup must return exact payload bytes"
    );
    assert_eq!(
        contents.get_part("/Word/Document.XML"),
        Some(document),
        "lookup with original leading slash and mixed case must also resolve"
    );
}

/// NER21-T2 red driver: the local file header's raw filename differs
/// (same length, so offsets stay stable) from the central directory
/// filename. `validate_header_consistency` is not called by
/// `PackageContents::from_bytes` yet, so this is expected to FAIL (red)
/// until that validation is wired in: currently `from_bytes` returns Ok.
#[test]
fn local_central_name_mismatch_is_rejected() {
    let name: &[u8] = b"word/document.xml";
    let patched_local_name: &[u8] = b"word/documenz.xml";
    assert_eq!(
        name.len(),
        patched_local_name.len(),
        "patched name must be same length to keep offsets stable"
    );
    let content: &[u8] = b"<w:document>payload</w:document>";
    let mut bytes = build_single_entry_zip("word/document.xml", content);

    // Non-vacuity: the unpatched archive is valid and round-trips.
    let ok =
        PackageContents::from_bytes(&bytes).expect("unpatched single-entry ZIP must be accepted");
    assert_eq!(ok.get_part("word/document.xml"), Some(content));

    let local = local_header_offset(&bytes);
    let central = central_header_offset(&bytes);
    let local_name_start = assert_header_name(&bytes, local, 30, 26, name);
    let central_name_start = assert_header_name(&bytes, central, 46, 28, name);

    // Patch ONLY the local header filename; central directory is untouched.
    bytes[local_name_start..local_name_start + patched_local_name.len()]
        .copy_from_slice(patched_local_name);
    assert_eq!(
        &bytes[local_name_start..local_name_start + name.len()],
        patched_local_name,
        "local header filename must be patched"
    );
    assert_eq!(
        &bytes[central_name_start..central_name_start + name.len()],
        name,
        "central directory filename must remain unpatched"
    );

    let result = PackageContents::from_bytes(&bytes);
    assert!(
        result.is_err(),
        "local/central filename mismatch must be rejected, but from_bytes returned Ok"
    );
}

/// Actual decompressed output exceeds the declared uncompressed size.
/// Both local and central uncompressed-size fields are patched
/// consistently to a small value, so only the size-vs-output check
/// (zip 9.0.1+ upstream behaviour) can reject it.
#[test]
fn output_exceeding_declared_size_is_rejected() {
    let content: &[u8] =
        b"declared-size patch payload: decompressed output is longer than four bytes";
    let declared_size: u32 = 4;
    assert!(
        (content.len() as u32) > declared_size,
        "fixture content must be larger than the patched declared size"
    );
    let mut bytes = build_single_entry_zip("word/document.xml", content);

    // Non-vacuity: the unpatched archive is valid and round-trips.
    let ok =
        PackageContents::from_bytes(&bytes).expect("unpatched single-entry ZIP must be accepted");
    assert_eq!(ok.get_part("word/document.xml"), Some(content));

    let local = local_header_offset(&bytes);
    let central = central_header_offset(&bytes);

    // Local header: uncompressed size at +22. Central: at +24.
    // Verify the original declared sizes match the real content length first.
    assert_eq!(u32_le(&bytes, local + 22), content.len() as u32);
    assert_eq!(u32_le(&bytes, central + 24), content.len() as u32);

    bytes[local + 22..local + 26].copy_from_slice(&declared_size.to_le_bytes());
    bytes[central + 24..central + 28].copy_from_slice(&declared_size.to_le_bytes());
    assert_eq!(u32_le(&bytes, local + 22), declared_size);
    assert_eq!(u32_le(&bytes, central + 24), declared_size);

    let result = PackageContents::from_bytes(&bytes);
    assert!(
        result.is_err(),
        "decompressed output exceeding declared uncompressed size must be rejected, but from_bytes returned Ok"
    );
}

/// NER21-T3 red driver (optional hardening): a tiny deflated entry whose
/// declared uncompressed size is inflated to 8 MiB in BOTH the local and
/// central headers (so header consistency passes and zip accepts a
/// declared size larger than the actual output) must not cause
/// `PackageContents::from_bytes` to preallocate the attacker-declared
/// 8 MiB. Extraction must succeed with the exact payload, and the
/// extracted `Vec` capacity must stay at actual-data scale (<= 64 KiB).
///
/// Expected red until `Vec::with_capacity(file.size())` is removed:
/// extraction succeeds but capacity is ~8 MiB.
#[test]
fn declared_size_does_not_preallocate_output() {
    let content: &[u8] = b"tiny";
    let declared_size: u32 = 8 * 1024 * 1024;
    assert!(
        (content.len() as u32) < declared_size,
        "fixture content must be much smaller than the patched declared size"
    );
    let mut bytes = build_single_entry_zip("word/document.xml", content);

    // Non-vacuity: the unpatched archive is valid and round-trips.
    let ok =
        PackageContents::from_bytes(&bytes).expect("unpatched single-entry ZIP must be accepted");
    assert_eq!(ok.get_part("word/document.xml"), Some(content));

    let local = local_header_offset(&bytes);
    let central = central_header_offset(&bytes);

    // Local header: uncompressed size at +22. Central: at +24.
    // Verify the original declared sizes match the real content length first.
    assert_eq!(u32_le(&bytes, local + 22), content.len() as u32);
    assert_eq!(u32_le(&bytes, central + 24), content.len() as u32);

    // Patch BOTH headers consistently to the inflated declared size.
    bytes[local + 22..local + 26].copy_from_slice(&declared_size.to_le_bytes());
    bytes[central + 24..central + 28].copy_from_slice(&declared_size.to_le_bytes());
    assert_eq!(u32_le(&bytes, local + 22), declared_size);
    assert_eq!(u32_le(&bytes, central + 24), declared_size);

    // Declared size larger than actual output must be accepted: zip 9.0.5
    // only rejects output exceeding the declared size, not the reverse.
    // If this fails, that is a blocking observation, not a weakened test.
    let mut contents = PackageContents::from_bytes(&bytes)
        .expect("archive with declared size (8 MiB) larger than actual output must be accepted");

    assert_eq!(
        contents.get_part("word/document.xml"),
        Some(content),
        "payload bytes must be exact despite inflated declared size"
    );

    let payload = contents
        .take_part("word/document.xml")
        .expect("part must be present");
    assert_eq!(
        payload.as_slice(),
        content,
        "taken payload bytes must be exact despite inflated declared size"
    );
    assert!(
        payload.capacity() <= 64 * 1024,
        "extracted Vec capacity must reflect actual data scale (<= 64 KiB), \
         not the attacker-declared 8 MiB; got capacity {}",
        payload.capacity()
    );
}

/// Tester verification gap: `validate_header_consistency` must reject a
/// local/central *size* mismatch, not only a filename mismatch. Here ONLY
/// the central uncompressed-size field (+24) is inflated, so the declared
/// size still exceeds the actual output (which zip 9.0.5 accepts per the
/// T3 test) and only header-consistency validation can reject it.
#[test]
fn central_only_size_mismatch_is_rejected() {
    let content: &[u8] = b"central size mismatch payload";
    let mut bytes = build_single_entry_zip("word/document.xml", content);
    let ok =
        PackageContents::from_bytes(&bytes).expect("unpatched single-entry ZIP must be accepted");
    assert_eq!(ok.get_part("word/document.xml"), Some(content));

    let local = local_header_offset(&bytes);
    let central = central_header_offset(&bytes);
    assert_eq!(u32_le(&bytes, local + 22), content.len() as u32);
    assert_eq!(u32_le(&bytes, central + 24), content.len() as u32);

    let inflated = (content.len() as u32) + 100;
    bytes[central + 24..central + 28].copy_from_slice(&inflated.to_le_bytes());
    assert_eq!(u32_le(&bytes, central + 24), inflated);
    assert_eq!(
        u32_le(&bytes, local + 22),
        content.len() as u32,
        "local declared size must remain unpatched"
    );

    let result = PackageContents::from_bytes(&bytes);
    assert!(
        result.is_err(),
        "central-only uncompressed-size mismatch must be rejected, but from_bytes returned Ok"
    );
}

/// Tester verification gap: a non-UTF-8 entry name (first byte patched
/// to 0xFF in BOTH headers, so local/central names stay byte-identical
/// and header consistency passes) must not panic and must not silently
/// alias to the original part name. NOTE: zip 9 `file.name()?` does NOT
/// error here — it CP437-decodes non-UTF-8 names (types.rs `name()`),
/// so this asserts no-aliasing rather than rejection. (An earlier draft
/// asserted Err and was red against current logic for that wrong premise;
/// corrected to the upstream contract.)
#[test]
fn invalid_utf8_filename_is_not_aliased_to_original_name() {
    let name: &[u8] = b"word/document.xml";
    let content: &[u8] = b"payload";
    let mut bytes = build_single_entry_zip("word/document.xml", content);
    let ok =
        PackageContents::from_bytes(&bytes).expect("unpatched single-entry ZIP must be accepted");
    assert_eq!(ok.get_part("word/document.xml"), Some(content));

    let local = local_header_offset(&bytes);
    let central = central_header_offset(&bytes);
    let local_name_start = assert_header_name(&bytes, local, 30, 26, name);
    let central_name_start = assert_header_name(&bytes, central, 46, 28, name);

    bytes[local_name_start] = 0xff;
    bytes[central_name_start] = 0xff;
    assert_eq!(bytes[local_name_start], 0xff);
    assert_eq!(bytes[central_name_start], 0xff);

    let contents = PackageContents::from_bytes(&bytes)
        .expect("CP437-decodable non-UTF-8 name must not panic or error in file.name()?");
    assert_eq!(contents.parts.len(), 1, "single entry must be stored once");
    assert_eq!(
        contents.get_part("word/document.xml"),
        None,
        "corrupted filename must not alias to the original part name"
    );
}

/// Every committed DOCX fixture (and, when present, local test-cases)
/// must still extract successfully after the zip 9 upgrade.
#[test]
fn corpus_remains_compatible() {
    fn collect_docx(dir_name: &str) -> Vec<std::path::PathBuf> {
        let dir = std::path::Path::new(env!("CARGO_MANIFEST_DIR")).join(dir_name);
        let Ok(entries) = std::fs::read_dir(&dir) else {
            return Vec::new();
        };
        let mut paths: Vec<std::path::PathBuf> = entries
            .filter_map(|e| e.ok())
            .map(|e| e.path())
            .filter(|p| {
                p.extension()
                    .and_then(|ext| ext.to_str())
                    .is_some_and(|ext| ext.eq_ignore_ascii_case("docx"))
            })
            .collect();
        paths.sort();
        paths
    }

    let committed = collect_docx("test-files");
    // 49 committed fixtures at NER21 verification time; a floor (not exact
    // count) so collection returning only a subset cannot pass vacuously
    // while future fixture additions remain allowed.
    assert!(
        committed.len() >= 49,
        "committed corpus test-files/*.docx must contain at least 49 files, got {}",
        committed.len()
    );

    // test-cases/ is local-only; include it only if the directory exists.
    let local_cases = collect_docx("test-cases");

    for path in committed.iter().chain(local_cases.iter()) {
        let bytes = std::fs::read(path)
            .unwrap_or_else(|e| panic!("failed to read {}: {e}", path.display()));
        let result = PackageContents::from_bytes(&bytes);
        assert!(
            result.is_ok(),
            "corpus file {} must extract successfully, got: {:?}",
            path.display(),
            result.err()
        );
    }
}
