use std::env;
use std::fs::{self, File};
use std::io::{self, Write};
use std::path::{Path, PathBuf};

use docu_core::analyze_document_bytes;
use sha2::{Digest, Sha256};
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
    let options = Options::parse(env::args().skip(1))?;
    let sample = fs::read(&options.input)?;
    if sample.is_empty() {
        return Err(invalid_input("input sample is empty"));
    }

    let sha256 = hex_digest(&sample);
    let format = match options.format.as_deref() {
        Some(format) => format.to_string(),
        None => infer_format(&sample)?,
    };

    let case_dir = options.tests_dir.join(&sha256);
    if case_dir.exists() && !options.force {
        return Err(already_exists(format!(
            "{} already exists; pass --force to replace generated files",
            case_dir.display()
        )));
    }

    fs::create_dir_all(&case_dir)?;
    write_case_yml(&case_dir, &sha256, &format, &options)?;
    write_sample_zip(&case_dir.join("sample.zip"), &sha256, &sample)?;
    write_expected_placeholder(&case_dir.join("file-info.yml"), &sha256, &format)?;
    write_expected_placeholder(&case_dir.join("trace.txt"), &sha256, &format)?;

    println!("created {}", case_dir.display());
    println!("sha256: {sha256}");
    println!("format: {format}");
    println!(
        "next: cargo test --manifest-path docu-set/Cargo.toml --test public generate_public_document_snapshots -- --ignored --nocapture"
    );
    Ok(())
}

#[derive(Debug)]
struct Options {
    input: PathBuf,
    tests_dir: PathBuf,
    format: Option<String>,
    description: String,
    references: Vec<String>,
    password: Option<String>,
    day: Option<u32>,
    max_emulation_steps: Option<usize>,
    force: bool,
}

impl Options {
    fn parse(args: impl Iterator<Item = String>) -> io::Result<Self> {
        let mut input = None;
        let mut tests_dir = docu_set_root().join("tests").join("public");
        let mut format = None;
        let mut description = String::from("Corpus sample added for parser/evaluator research.");
        let mut references = Vec::new();
        let mut password = None;
        let mut day = None;
        let mut max_emulation_steps = None;
        let mut force = false;

        let mut args = args.peekable();
        while let Some(arg) = args.next() {
            match arg.as_str() {
                "-h" | "--help" => {
                    print_help();
                    std::process::exit(0);
                }
                "--tests-dir" => tests_dir = PathBuf::from(next_value(&mut args, "--tests-dir")?),
                "--format" => format = Some(next_value(&mut args, "--format")?),
                "--description" => description = next_value(&mut args, "--description")?,
                "--reference" => references.push(next_value(&mut args, "--reference")?),
                "--password" => password = Some(next_value(&mut args, "--password")?),
                "--day" => day = Some(parse_value(&mut args, "--day")?),
                "--max-emulation-steps" => {
                    max_emulation_steps = Some(parse_value(&mut args, "--max-emulation-steps")?)
                }
                "--force" => force = true,
                _ if arg.starts_with('-') => {
                    return Err(invalid_input(format!("unknown option {arg}")));
                }
                _ => {
                    if input.replace(PathBuf::from(arg)).is_some() {
                        return Err(invalid_input("only one input file is supported"));
                    }
                }
            }
        }

        let input = input.ok_or_else(|| invalid_input("missing input file"))?;
        Ok(Self {
            input,
            tests_dir,
            format,
            description,
            references,
            password,
            day,
            max_emulation_steps,
            force,
        })
    }
}

fn next_value(
    args: &mut std::iter::Peekable<impl Iterator<Item = String>>,
    option: &str,
) -> io::Result<String> {
    args.next()
        .ok_or_else(|| invalid_input(format!("{option} requires a value")))
}

fn parse_value<T: std::str::FromStr>(
    args: &mut std::iter::Peekable<impl Iterator<Item = String>>,
    option: &str,
) -> io::Result<T>
where
    T::Err: std::fmt::Display,
{
    let value = next_value(args, option)?;
    value
        .parse()
        .map_err(|error| invalid_input(format!("{option} has invalid value {value:?}: {error}")))
}

fn print_help() {
    println!(
        "\
Create a public corpus case from a raw Office/document file.

Usage:
  cargo run --manifest-path docu-set/Cargo.toml --bin add_corpus_case -- <file> [options]

Options:
  --description TEXT        case.yml description
  --reference URL           repeatable case.yml reference
  --format FORMAT           override detected format
  --password TEXT           workbook password for analyzer
  --day N                   day override for analyzer
  --max-emulation-steps N   per-case emulation step cap
  --tests-dir PATH          corpus root, default docu-set/tests/public/
  --force                   replace generated files for an existing case
"
    );
}

fn docu_set_root() -> PathBuf {
    Path::new(env!("CARGO_MANIFEST_DIR")).to_path_buf()
}

fn infer_format(sample: &[u8]) -> io::Result<String> {
    let summary = analyze_document_bytes("sample", sample)
        .map_err(|error| invalid_input(format!("unable to detect file type: {error}")))?;
    summary
        .format
        .corpus_format_label()
        .map(str::to_string)
        .ok_or_else(|| invalid_input("unsupported file type; pass --format if this is expected"))
}

fn write_case_yml(
    case_dir: &Path,
    sha256: &str,
    format: &str,
    options: &Options,
) -> io::Result<()> {
    let mut text = String::new();
    text.push_str("sha256: ");
    text.push_str(&yaml_double_quoted(sha256));
    text.push('\n');
    text.push_str("format: ");
    text.push_str(&yaml_double_quoted(format));
    text.push('\n');
    if !options.references.is_empty() {
        text.push_str("references:\n");
        for reference in &options.references {
            text.push_str("  - ");
            text.push_str(&yaml_double_quoted(reference));
            text.push('\n');
        }
    }
    if let Some(password) = &options.password {
        text.push_str("passwords:\n  ");
        text.push_str(sha256);
        text.push_str(": ");
        text.push_str(&yaml_double_quoted(password));
        text.push('\n');
    }
    if let Some(day) = options.day {
        text.push_str(&format!("day: {day}\n"));
    }
    if let Some(max_emulation_steps) = options.max_emulation_steps {
        text.push_str(&format!("max_emulation_steps: {max_emulation_steps}\n"));
    }
    text.push_str("description: ");
    text.push_str(&yaml_double_quoted(&options.description));
    text.push('\n');
    fs::write(case_dir.join("case.yml"), text)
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

fn write_expected_placeholder(path: &Path, sha256: &str, format: &str) -> io::Result<()> {
    let text = format!(
        "sha256: {sha256}\nformat: {format}\nstatus: error\nerror: expected output has not been generated yet\n"
    );
    fs::write(path, text)
}

fn yaml_double_quoted(value: &str) -> String {
    let mut quoted = String::from("\"");
    for ch in value.chars() {
        match ch {
            '\\' => quoted.push_str("\\\\"),
            '"' => quoted.push_str("\\\""),
            '\n' => quoted.push_str("\\n"),
            '\r' => quoted.push_str("\\r"),
            '\t' => quoted.push_str("\\t"),
            ch if ch.is_control() => quoted.push_str(&format!("\\x{:02x}", ch as u32)),
            ch => quoted.push(ch),
        }
    }
    quoted.push('"');
    quoted
}

fn hex_digest(bytes: &[u8]) -> String {
    let mut hasher = Sha256::new();
    hasher.update(bytes);
    format!("{:x}", hasher.finalize())
}

fn invalid_input(message: impl Into<String>) -> io::Error {
    io::Error::new(io::ErrorKind::InvalidInput, message.into())
}

fn already_exists(message: impl Into<String>) -> io::Error {
    io::Error::new(io::ErrorKind::AlreadyExists, message.into())
}
