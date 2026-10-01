use std::io::{Cursor, Read};

use docu_core::crypto::{
    PptPasswordVerifier, WordPasswordVerifier, decrypt_ppt_document, decrypt_word95_document,
};
use sha2::{Digest, Sha256};

fn sample(hash: &str) -> Vec<u8> {
    super::read_sample_bytes(&super::load_case(
        super::public_root().join(hash),
        hash.into(),
    ))
}

fn stream(raw: &[u8], path: &str) -> Vec<u8> {
    let mut cfb = cfb::CompoundFile::open_strict(Cursor::new(raw)).unwrap();
    let mut bytes = Vec::new();
    cfb.open_stream(path)
        .unwrap()
        .read_to_end(&mut bytes)
        .unwrap();
    bytes
}

#[test]
fn encrypted_xls_emulation_uses_hash_mapped_password() {
    for (hash, password) in [
        (
            "0f237a64ff686766f47ec95d4cda2180ec40edc9ec5d625be4194b991eaacc9a",
            "encrypted",
        ),
        (
            "c7e40628fb6beb52d9d73a3b3afd1dca5d2335713593b698637e1a47b42bfc71",
            "2021",
        ),
        (
            "a3ae85b8d05f80ce038b2345cf2deaf465c7209570345304ae6f9b4ea587a277",
            "22977",
        ),
    ] {
        let raw = sample(hash);
        let mut options = docu::DocumentEmulationOptions {
            strict: true,
            strict_semantics: true,
            password: Some(password.into()),
            ..Default::default()
        };
        let direct =
            docu::render_document_emulation_bytes_output(hash, hash, &raw, &options).unwrap();
        options.password = None;
        options.passwords.insert(hash.into(), password.into());
        let mapped =
            docu::render_document_emulation_bytes_output(hash, hash, &raw, &options).unwrap();
        assert_eq!(direct.trace(), mapped.trace(), "{hash}");
        assert!(mapped.trace().contains("XLM workbook loaded"), "{hash}");
    }
}

#[test]
fn biff4_encrypted_workbook_loads_after_decryption() {
    let hash = "13d7a509463aa86ec67e509d4a01ccfe5a93731d324338d688d6775780d9b25c";
    let raw = sample(hash);
    let plain = docu_core::crypto::decrypt_xls_workbook_stream(&raw, "VelvetSweatshop").unwrap();
    assert_eq!(&plain[..10], &raw[..10]);
    let sheets = docu_core::biff::parse_biff4_workbook_sheets(
        &plain,
        0x517,
        docu_core::biff::BiffTextEncoding::from_codepage(1251),
    )
    .unwrap();
    assert_eq!(sheets.len(), 16);
    for (index, sheet) in sheets.iter().enumerate() {
        assert_eq!(
            sheet.name,
            format!("\u{041b}\u{0438}\u{0441}\u{0442}{}", index + 1)
        );
        assert_eq!(
            &plain[sheet.offset..sheet.offset + 10],
            &raw[sheet.offset..sheet.offset + 10]
        );
    }
    let case = super::load_case(super::public_root().join(hash), hash.into());
    let output = super::render_case(&case);
    assert!(output.trace().contains("XLM workbook loaded"));
}

#[test]
fn word95_decrypts_fib_and_text_preserving_other_streams() {
    let raw = sample("794075626eb600f4febf6ef5b920dca537c99c4eb145803302b631d647729007");
    let plain = decrypt_word95_document(&raw, "infected").unwrap();
    let word = stream(&plain, "/WordDocument");
    assert_eq!(
        u16::from_le_bytes(word[10..12].try_into().unwrap()) & 0x100,
        0
    );
    assert_eq!(&word[14..18], &[0; 4]);
    assert_eq!(u32::from_le_bytes(word[52..56].try_into().unwrap()), 5);
    assert_eq!(&word[768..773], b"asdf\r");
    assert_eq!(&word[18..52], &stream(&raw, "/WordDocument")[18..52]);
    assert_eq!(
        stream(&raw, "/\u{0001}CompObj"),
        stream(&plain, "/\u{0001}CompObj")
    );
    assert!(WordPasswordVerifier::from_bytes(&plain).is_err());
    assert!(decrypt_word95_document(&raw, "wrong").is_err());
}

#[test]
fn ppt_decrypts_pictures_and_encrypted_properties() {
    for (hash, password) in [
        (
            "3c465729e75c3c644ad1c1e4fe621314fda5e3204b900a04c6f39af42777bc05",
            "123456",
        ),
        (
            "1a8638aad9c2305c68bb9e95ddeeb2e50c6c24d62fa73c9d0d311997bc9d0f40",
            "encrypted",
        ),
    ] {
        let raw = sample(hash);
        let verifier = PptPasswordVerifier::from_bytes(&raw).unwrap();
        let decrypted = verifier.decrypt_document(password).unwrap();
        let plain = decrypt_ppt_document(&raw, password).unwrap();
        assert_eq!(
            stream(&plain, "/PowerPoint Document"),
            decrypted.document_stream
        );
        assert_eq!(
            stream(&plain, "/Current User"),
            decrypted.current_user_stream
        );
        assert!(PptPasswordVerifier::from_bytes(&plain).is_err());
        assert!(decrypt_ppt_document(&raw, "wrong").is_err());
        let cfb = cfb::CompoundFile::open_strict(Cursor::new(plain.as_slice())).unwrap();
        assert!(!cfb.is_stream("/EncryptedSummary"));
        assert_eq!(
            &stream(&plain, "/\u{0005}SummaryInformation")[..2],
            &[0xfe, 0xff]
        );
        if let Some(pictures) = decrypted.pictures_stream {
            assert_eq!(stream(&plain, "/Pictures"), pictures);
            assert_eq!(&pictures[25..33], b"\x89PNG\r\n\x1a\n");
            assert_eq!(&pictures[..8], &[0, 0x6e, 0x1e, 0xf0, 0x8b, 0x77, 0x06, 0]);
            // Pinned after independent PNG chunk CRC verification in the PoC.
            assert_eq!(
                format!("{:x}", Sha256::digest(&pictures)),
                "c3f919ccc695d47daf64466307b600b3994bebf8c5b8bc95cdf53211342f7425"
            );
            assert_eq!(
                stream(&raw, "/\u{0005}SummaryInformation"),
                stream(&plain, "/\u{0005}SummaryInformation")
            );
        } else {
            let text = "No other contents"
                .encode_utf16()
                .flat_map(u16::to_le_bytes)
                .collect::<Vec<_>>();
            assert!(
                decrypted
                    .document_stream
                    .windows(text.len())
                    .any(|w| w == text)
            );
        }
    }
}
