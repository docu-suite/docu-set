use std::env;
use std::fs::{self, File};
use std::io::{self, Write};
use std::path::{Path, PathBuf};

use zip::unstable::write::FileOptionsExt;
use zip::write::SimpleFileOptions;
use zip::{CompressionMethod, ZipWriter};

const ARCHIVE_PASSWORD: &[u8] = b"infected";

fn main() {
    if let Err(error) = run() {
        eprintln!("error: {error}");
        std::process::exit(1);
    }
}

fn run() -> io::Result<()> {
    let root = env::args()
        .nth(1)
        .map(PathBuf::from)
        .unwrap_or_else(|| docu_set_root().join("tests").join("public"));
    let mut packed = 0usize;
    for entry in fs::read_dir(&root)? {
        let entry = entry?;
        let case_dir = entry.path();
        if !case_dir.is_dir() {
            continue;
        }
        let Some(sha256) = case_dir.file_name().and_then(|name| name.to_str()) else {
            continue;
        };
        if !is_sha256(sha256) {
            continue;
        }
        let raw_path = case_dir.join(sha256);
        if !raw_path.is_file() {
            continue;
        }
        let sample = fs::read(&raw_path)?;
        write_sample_zip(&case_dir.join("sample.zip"), sha256, &sample)?;
        fs::remove_file(&raw_path)?;
        packed += 1;
    }
    println!("packed={packed}");
    Ok(())
}

fn docu_set_root() -> PathBuf {
    Path::new(env!("CARGO_MANIFEST_DIR")).to_path_buf()
}

fn write_sample_zip(path: &Path, sha256: &str, sample: &[u8]) -> io::Result<()> {
    let file = File::create(path)?;
    let mut archive = ZipWriter::new(file);
    let options = SimpleFileOptions::default()
        .compression_method(CompressionMethod::Deflated)
        .with_deprecated_encryption(ARCHIVE_PASSWORD);
    archive.start_file(sha256, options)?;
    archive.write_all(sample)?;
    archive.finish()?;
    Ok(())
}

fn is_sha256(value: &str) -> bool {
    value.len() == 64 && value.as_bytes().iter().all(u8::is_ascii_hexdigit)
}
