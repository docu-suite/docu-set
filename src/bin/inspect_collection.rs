use std::collections::{BTreeMap, BTreeSet, HashMap};
use std::env;
use std::fs::{self, File};
use std::io::{self, Write};
use std::path::{Path, PathBuf};

use docu::{DocumentEmulationOptions, render_document_emulation_bytes_output};
use docu_core::clsid::lookup_clsid;
use serde_json::Value;
use sha2::{Digest, Sha256};

const DEFAULT_OUTPUT_DIR: &str = "collection-inspection";

fn main() {
    if let Err(error) = run() {
        eprintln!("error: {error}");
        std::process::exit(1);
    }
}

fn run() -> io::Result<()> {
    let options = Options::parse(env::args().skip(1))?;
    fs::create_dir_all(&options.output_dir)?;
    let references = options
        .reference_dir
        .as_deref()
        .map(load_reference_index)
        .unwrap_or_default();
    let source_map = load_source_map(&options.root.join("_source-map.csv"));

    let mut rows = Vec::new();
    let mut files = walk_files(&options.root);
    files.retain(|path| {
        path.file_name()
            .and_then(|name| name.to_str())
            .is_none_or(|name| !name.starts_with('_'))
    });
    files.sort();

    eprintln!(
        "inventorying {} files under {}",
        files.len(),
        options.root.display()
    );
    for (index, path) in files.iter().enumerate() {
        if (index + 1) % 25 == 0 {
            eprintln!("processed {} / {}", index + 1, files.len());
        }
        rows.push(inventory_file(path, &options, &references, &source_map));
    }

    let mut clsid_first = BTreeMap::<String, usize>::new();
    for (index, row) in rows.iter().enumerate() {
        for clsid in &row.clsids {
            clsid_first.entry(clsid.clone()).or_insert(index);
        }
    }
    for index in clsid_first.values().copied() {
        if let Some(row) = rows.get_mut(index) {
            row.score += 25;
            row.tags.insert("first-clsid".to_string());
        }
    }

    rows.sort_by(|left, right| {
        right
            .score
            .cmp(&left.score)
            .then_with(|| left.sha256.cmp(&right.sha256))
    });

    write_all(&options.output_dir.join("all.tsv"), &rows)?;
    write_candidates(&options.output_dir.join("candidates.tsv"), &rows)?;
    write_clsids(&options.output_dir.join("clsids.tsv"), &rows)?;
    write_summary(&options.output_dir.join("summary.txt"), &rows)?;

    eprintln!("wrote {}", options.output_dir.display());
    Ok(())
}

#[derive(Debug)]
struct Options {
    root: PathBuf,
    output_dir: PathBuf,
    reference_dir: Option<PathBuf>,
    max_vba_steps: usize,
    max_xlm_steps: usize,
    strict: bool,
}

impl Options {
    fn parse(args: impl Iterator<Item = String>) -> io::Result<Self> {
        let mut max_vba_steps = 2_000usize;
        let mut max_xlm_steps = 20_000usize;
        let mut reference_dir = None;
        let mut strict = false;
        let mut positionals = Vec::new();
        let mut args = args.peekable();
        while let Some(arg) = args.next() {
            match arg.as_str() {
                "-h" | "--help" => {
                    print_help();
                    std::process::exit(0);
                }
                "--max-vba-steps" => max_vba_steps = parse_next(&mut args, "--max-vba-steps")?,
                "--max-xlm-steps" => max_xlm_steps = parse_next(&mut args, "--max-xlm-steps")?,
                "--reference-dir" => {
                    reference_dir = Some(PathBuf::from(next_string(&mut args, "--reference-dir")?));
                }
                "--strict" => strict = true,
                _ if arg.starts_with('-') => {
                    return Err(invalid_input(format!("unknown option {arg}")));
                }
                _ => positionals.push(arg),
            }
        }
        let root = positionals
            .first()
            .map(PathBuf::from)
            .unwrap_or_else(|| env::current_dir().unwrap_or_else(|_| PathBuf::from(".")));
        let output_dir = positionals
            .get(1)
            .map(PathBuf::from)
            .unwrap_or_else(|| PathBuf::from(DEFAULT_OUTPUT_DIR));
        Ok(Self {
            root,
            output_dir,
            reference_dir,
            max_vba_steps,
            max_xlm_steps,
            strict,
        })
    }
}

fn parse_next<T: std::str::FromStr>(
    args: &mut std::iter::Peekable<impl Iterator<Item = String>>,
    option: &str,
) -> io::Result<T>
where
    T::Err: std::fmt::Display,
{
    let value = args
        .next()
        .ok_or_else(|| invalid_input(format!("{option} requires a value")))?;
    value
        .parse()
        .map_err(|error| invalid_input(format!("{option} has invalid value {value:?}: {error}")))
}

fn next_string(
    args: &mut std::iter::Peekable<impl Iterator<Item = String>>,
    option: &str,
) -> io::Result<String> {
    args.next()
        .ok_or_else(|| invalid_input(format!("{option} requires a value")))
}

fn print_help() {
    println!(
        "\
Inspect a directory of arbitrary files and rank Office-document corpus candidates.

Usage:
  cargo run --manifest-path docu-set/Cargo.toml --bin inspect_collection -- [root] [output-dir] [options]

Options:
  --reference-dir PATH  optional directory with JSON/Markdown reference indexes
  --max-vba-steps N     per-document VBA trace cap, default 2000
  --max-xlm-steps N     per-document XLM trace cap, default 20000
  --strict              fail unknown parser/extractor fallback paths during render
"
    );
}

#[derive(Clone, Debug, Default)]
struct ReferenceInfo {
    sources: BTreeSet<String>,
    reasons: BTreeSet<String>,
}

#[derive(Clone, Debug, Default)]
struct Row {
    path: String,
    sha256: String,
    size: u64,
    container: String,
    format: String,
    office_family: String,
    encrypted: bool,
    vba_project: bool,
    xlm_macros: String,
    dde_indicators: bool,
    embedded_objects: usize,
    external_relationships: usize,
    clsids: BTreeSet<String>,
    known_clsids: usize,
    unknown_clsids: usize,
    cfb_warnings: usize,
    rtf_objects: usize,
    ole_packages: usize,
    malformed_ole: usize,
    structure_warnings: usize,
    trace_lines: usize,
    host_actions: usize,
    runtime_warnings: usize,
    semantic_violations: usize,
    errors: usize,
    payload_terms: BTreeSet<String>,
    tags: BTreeSet<String>,
    score: usize,
    references: BTreeSet<String>,
    reasons: BTreeSet<String>,
    error: String,
}

fn inventory_file(
    path: &Path,
    options: &Options,
    references: &HashMap<String, ReferenceInfo>,
    source_map: &HashMap<String, Vec<String>>,
) -> Row {
    let path_text = path.display().to_string();
    let raw = match fs::read(path) {
        Ok(raw) => raw,
        Err(error) => {
            return Row {
                path: path_text,
                error: error.to_string(),
                score: 100,
                ..Row::default()
            };
        }
    };
    let sha256 = sha256_hex(&raw);
    let mut row = Row {
        path: path_text,
        sha256: sha256.clone(),
        size: raw.len() as u64,
        ..Row::default()
    };
    enrich_references(&mut row, &sha256, path, references, source_map);

    let file_name = path
        .file_name()
        .and_then(|name| name.to_str())
        .unwrap_or("document");
    let summary = match docu_core::analyze_document_bytes(file_name, &raw) {
        Ok(summary) => summary,
        Err(error) => {
            row.error = error.to_string();
            row.score += 90;
            row.tags.insert("summary-error".to_string());
            return row;
        }
    };
    row.container = summary.container.to_string();
    row.format = summary.format.to_string();
    row.office_family = summary.office_family.to_string();
    row.encrypted = summary.encrypted;
    row.vba_project = summary.vba_project;
    row.xlm_macros = summary
        .xlm_macros
        .map(|value| value.to_string())
        .unwrap_or_else(|| "unknown".to_string());
    row.dde_indicators = summary.dde_indicators;
    row.embedded_objects = summary.embedded_objects;
    row.external_relationships = summary.external_relationships;

    let output = match render_document_emulation_bytes_output(
        &sha256,
        file_name,
        &raw,
        &DocumentEmulationOptions {
            max_vba_steps: Some(options.max_vba_steps),
            max_emulation_steps: Some(options.max_xlm_steps),
            strict: options.strict,
            timeout: 0,
            ..DocumentEmulationOptions::default()
        },
    ) {
        Ok(output) => output,
        Err(error) => {
            row.error = error.to_string();
            row.score += 90;
            row.tags.insert("render-error".to_string());
            return row;
        }
    };

    collect_structure_signals(&mut row, output.file_info());
    collect_trace_signals(&mut row, output.trace());
    score_row(&mut row);
    row
}

fn enrich_references(
    row: &mut Row,
    sha256: &str,
    path: &Path,
    references: &HashMap<String, ReferenceInfo>,
    source_map: &HashMap<String, Vec<String>>,
) {
    let mut keys = vec![sha256.to_string()];
    if let Some(name) = path.file_name().and_then(|name| name.to_str()) {
        keys.push(name.to_ascii_lowercase());
    }
    if let Some(names) = source_map.get(sha256) {
        keys.extend(names.iter().map(|name| name.to_ascii_lowercase()));
    }
    for key in keys {
        if let Some(info) = references.get(&key) {
            row.references.extend(info.sources.iter().cloned());
            row.reasons.extend(info.reasons.iter().cloned());
        }
    }
}

fn collect_structure_signals(row: &mut Row, structure: &str) {
    let mut in_warnings = false;
    for line in structure.lines() {
        let trimmed = line.trim();
        if trimmed == "warnings:" {
            in_warnings = true;
            continue;
        }
        if in_warnings {
            if trimmed.starts_with("- ") {
                row.structure_warnings += 1;
                continue;
            }
            if !trimmed.is_empty() {
                in_warnings = false;
            }
        }
        if let Some(value) = trimmed.strip_prefix("root_clsid:") {
            let clsid = value.trim().trim_matches('"').to_ascii_uppercase();
            row.clsids.insert(clsid);
        } else if trimmed.contains("CFB strict reader rejected input")
            || trimmed.contains("malformed CFB directory")
        {
            row.cfb_warnings += 1;
        } else if trimmed.starts_with("package:") {
            row.ole_packages += 1;
        } else if trimmed.starts_with("malformed_ole:") {
            row.malformed_ole += 1;
        } else if let Some(value) = trimmed.strip_prefix("object_groups:") {
            row.rtf_objects += value.trim().parse::<usize>().unwrap_or(0);
        }
    }
    row.known_clsids = row
        .clsids
        .iter()
        .filter(|clsid| lookup_clsid(clsid).is_some())
        .count();
    row.unknown_clsids = row.clsids.len().saturating_sub(row.known_clsids);
}

fn collect_trace_signals(row: &mut Row, trace: &str) {
    row.trace_lines = trace.lines().filter(|line| !line.trim().is_empty()).count();
    let lower = trace.to_ascii_lowercase();
    row.host_actions = trace.matches("HostAction").count() + trace.matches("CallDLL").count();
    row.runtime_warnings = trace.matches("RuntimeWarning").count();
    row.semantic_violations = trace.matches("SemanticViolation").count();
    row.errors = trace.matches(" , Error").count()
        + trace.matches("PARSE.ERROR").count()
        + trace.matches("UNKNOWN.CETAB").count()
        + trace.matches("Unsupported ptg").count()
        + trace.matches("error: deobfuscation emitted").count();
    for term in [
        "http://",
        "https://",
        "powershell",
        "cmd.exe",
        "rundll32",
        "regsvr32",
        "wscript",
        "shell32",
        "urlmon",
        "urldownloadtofile",
        "createobject",
        "executeexcel4macro",
        "dde",
    ] {
        if lower.contains(term) {
            row.payload_terms.insert(term.to_string());
        }
    }
}

fn score_row(row: &mut Row) {
    if row.error.is_empty() {
        row.score += row.errors * 40;
        row.score += row.runtime_warnings * 20;
        row.score += row.semantic_violations * 15;
    }
    row.score += row.unknown_clsids * 35;
    row.score += row.known_clsids * 12;
    row.score += row.cfb_warnings * 30;
    row.score += row.ole_packages * 20;
    row.score += row.malformed_ole * 25;
    row.score += row.structure_warnings.min(10) * 4;
    row.score += row.rtf_objects.min(5) * 8;
    row.score += row.host_actions.min(20) * 4;
    row.score += row.payload_terms.len() * 10;
    if row.vba_project {
        row.score += 12;
        row.tags.insert("vba".to_string());
    }
    if row.xlm_macros == "true" {
        row.score += 20;
        row.tags.insert("xlm".to_string());
    }
    if row.dde_indicators {
        row.score += 15;
        row.tags.insert("dde".to_string());
    }
    if row.embedded_objects > 0 {
        row.score += row.embedded_objects.min(5) * 10;
        row.tags.insert("embedded-object".to_string());
    }
    if row.external_relationships > 0 {
        row.score += row.external_relationships.min(5) * 8;
        row.tags.insert("external-rel".to_string());
    }
    if row.encrypted {
        row.score += 20;
        row.tags.insert("encrypted".to_string());
    }
    if row.unknown_clsids > 0 {
        row.tags.insert("unknown-clsid".to_string());
    }
    if row.cfb_warnings > 0 {
        row.tags.insert("cfb-warning".to_string());
    }
    if row.ole_packages > 0 {
        row.tags.insert("ole-package".to_string());
    }
    if row.malformed_ole > 0 {
        row.tags.insert("malformed-ole".to_string());
    }
    if row.structure_warnings > 0 {
        row.tags.insert("structure-warning".to_string());
    }
    if !row.payload_terms.is_empty() {
        row.tags.insert("payload-term".to_string());
    }
}

fn write_all(path: &Path, rows: &[Row]) -> io::Result<()> {
    let mut file = File::create(path)?;
    writeln!(file, "{}", Row::header())?;
    for row in rows {
        writeln!(file, "{}", row.to_tsv())?;
    }
    Ok(())
}

fn write_candidates(path: &Path, rows: &[Row]) -> io::Result<()> {
    let mut file = File::create(path)?;
    writeln!(file, "{}", Row::header())?;
    for row in rows.iter().filter(|row| row.score >= 45).take(80) {
        writeln!(file, "{}", row.to_tsv())?;
    }
    Ok(())
}

fn write_clsids(path: &Path, rows: &[Row]) -> io::Result<()> {
    let mut file = File::create(path)?;
    writeln!(
        file,
        "clsid\tknown\tname\tsha256\tpath\tformat\ttags\treferences"
    )?;
    let mut seen = BTreeSet::new();
    for row in rows {
        for clsid in &row.clsids {
            if !seen.insert(clsid.clone()) {
                continue;
            }
            let info = lookup_clsid(clsid);
            writeln!(
                file,
                "{}\t{}\t{}\t{}\t{}\t{}\t{}\t{}",
                tsv(clsid),
                info.is_some(),
                tsv(info.map(|info| info.name).unwrap_or("")),
                tsv(&row.sha256),
                tsv(&row.path),
                tsv(&row.format),
                tsv_join(&row.tags),
                tsv_join(&row.references),
            )?;
        }
    }
    Ok(())
}

fn write_summary(path: &Path, rows: &[Row]) -> io::Result<()> {
    let mut file = File::create(path)?;
    let mut formats = BTreeMap::<&str, usize>::new();
    let mut tags = BTreeMap::<&str, usize>::new();
    let mut clsids = BTreeSet::<&str>::new();
    for row in rows {
        *formats.entry(row.format.as_str()).or_default() += 1;
        for tag in &row.tags {
            *tags.entry(tag.as_str()).or_default() += 1;
        }
        for clsid in &row.clsids {
            clsids.insert(clsid.as_str());
        }
    }
    writeln!(file, "files: {}", rows.len())?;
    writeln!(file, "distinct clsids: {}", clsids.len())?;
    writeln!(file, "\nformats:")?;
    for (format, count) in formats {
        writeln!(file, "- {format}: {count}")?;
    }
    writeln!(file, "\ntags:")?;
    for (tag, count) in tags {
        writeln!(file, "- {tag}: {count}")?;
    }
    Ok(())
}

impl Row {
    fn header() -> &'static str {
        "score\tsha256\tpath\tsize\tcontainer\tformat\toffice_family\tencrypted\tvba_project\txlm_macros\tdde_indicators\tembedded_objects\texternal_relationships\tclsids\tknown_clsids\tunknown_clsids\tcfb_warnings\trtf_objects\tole_packages\tmalformed_ole\tstructure_warnings\ttrace_lines\thost_actions\truntime_warnings\tsemantic_violations\terrors\tpayload_terms\ttags\treferences\treasons\terror"
    }

    fn to_tsv(&self) -> String {
        [
            self.score.to_string(),
            tsv(&self.sha256),
            tsv(&self.path),
            self.size.to_string(),
            tsv(&self.container),
            tsv(&self.format),
            tsv(&self.office_family),
            self.encrypted.to_string(),
            self.vba_project.to_string(),
            tsv(&self.xlm_macros),
            self.dde_indicators.to_string(),
            self.embedded_objects.to_string(),
            self.external_relationships.to_string(),
            tsv_join(&self.clsids),
            self.known_clsids.to_string(),
            self.unknown_clsids.to_string(),
            self.cfb_warnings.to_string(),
            self.rtf_objects.to_string(),
            self.ole_packages.to_string(),
            self.malformed_ole.to_string(),
            self.structure_warnings.to_string(),
            self.trace_lines.to_string(),
            self.host_actions.to_string(),
            self.runtime_warnings.to_string(),
            self.semantic_violations.to_string(),
            self.errors.to_string(),
            tsv_join(&self.payload_terms),
            tsv_join(&self.tags),
            tsv_join(&self.references),
            tsv_join(&self.reasons),
            tsv(&self.error),
        ]
        .join("\t")
    }
}

fn load_reference_index(inventory_dir: &Path) -> HashMap<String, ReferenceInfo> {
    let mut index = HashMap::<String, ReferenceInfo>::new();
    let Ok(entries) = fs::read_dir(inventory_dir) else {
        return index;
    };
    for entry in entries.flatten() {
        let path = entry.path();
        if path.extension().and_then(|ext| ext.to_str()) != Some("json") {
            continue;
        }
        let Ok(text) = fs::read_to_string(&path) else {
            continue;
        };
        let Ok(value) = serde_json::from_str::<Value>(&text) else {
            continue;
        };
        let Some(items) = value.as_array() else {
            continue;
        };
        for item in items {
            let source = json_string(item, "source")
                .or_else(|| json_string(item, "url"))
                .unwrap_or_else(|| path.display().to_string());
            let reason = json_string(item, "reason").unwrap_or_default();
            for key_name in ["sha256", "sha1", "md5"] {
                if let Some(key) = json_string(item, key_name) {
                    insert_reference(&mut index, &key, &source, &reason);
                }
            }
            if let Some(local_path) = json_string(item, "local_path") {
                if let Some(name) = Path::new(&local_path)
                    .file_stem()
                    .and_then(|name| name.to_str())
                {
                    insert_reference(&mut index, name, &source, &reason);
                }
            }
        }
    }
    load_markdown_reference_index(
        &mut index,
        &inventory_dir.join("document-sample-inventory.md"),
    );
    load_markdown_reference_index(
        &mut index,
        &inventory_dir.join("curated-document-samples.md"),
    );
    index
}

fn load_markdown_reference_index(index: &mut HashMap<String, ReferenceInfo>, path: &Path) {
    let Ok(text) = fs::read_to_string(path) else {
        return;
    };
    for line in text.lines() {
        if !line.starts_with('|') || line.starts_with("| ---") {
            continue;
        }
        let columns = line
            .trim_matches('|')
            .split('|')
            .map(|column| column.trim())
            .collect::<Vec<_>>();
        if columns.len() < 3 {
            continue;
        }
        let source = strip_markdown_code(columns.get(1).copied().unwrap_or_default());
        let hash = strip_markdown_code(columns.get(2).copied().unwrap_or_default());
        if !is_hash_like(&hash) {
            continue;
        }
        let reason = columns
            .last()
            .map(|value| strip_markdown_code(value))
            .unwrap_or_default();
        for source in source.split("<br>") {
            insert_reference(index, &hash, source.trim(), &reason);
        }
    }
}

fn strip_markdown_code(value: &str) -> String {
    value
        .replace('`', "")
        .replace("&lt;", "<")
        .replace("&gt;", ">")
        .trim()
        .to_string()
}

fn is_hash_like(value: &str) -> bool {
    matches!(value.len(), 32 | 40 | 64) && value.chars().all(|ch| ch.is_ascii_hexdigit())
}

fn insert_reference(
    index: &mut HashMap<String, ReferenceInfo>,
    key: &str,
    source: &str,
    reason: &str,
) {
    let entry = index.entry(key.to_ascii_lowercase()).or_default();
    if !source.is_empty() {
        entry.sources.insert(source.to_string());
    }
    if !reason.is_empty() {
        entry.reasons.insert(reason.to_string());
    }
}

fn json_string(item: &Value, key: &str) -> Option<String> {
    item.get(key)?.as_str().map(str::to_string)
}

fn load_source_map(path: &Path) -> HashMap<String, Vec<String>> {
    let mut map = HashMap::<String, Vec<String>>::new();
    let Ok(text) = fs::read_to_string(path) else {
        return map;
    };
    for (index, line) in text.lines().enumerate() {
        if index == 0 {
            continue;
        }
        let columns = parse_simple_csv_line(line);
        if columns.len() < 3 {
            continue;
        }
        let source_name = columns[0].to_ascii_lowercase();
        let sha256 = columns[2].to_ascii_lowercase();
        map.entry(sha256).or_default().push(source_name);
    }
    map
}

fn parse_simple_csv_line(line: &str) -> Vec<String> {
    let mut columns = Vec::new();
    let mut current = String::new();
    let mut chars = line.chars().peekable();
    let mut quoted = false;
    while let Some(ch) = chars.next() {
        match ch {
            '"' if quoted && chars.peek() == Some(&'"') => {
                current.push('"');
                chars.next();
            }
            '"' => quoted = !quoted,
            ',' if !quoted => {
                columns.push(current);
                current = String::new();
            }
            _ => current.push(ch),
        }
    }
    columns.push(current);
    columns
}

fn walk_files(root: &Path) -> Vec<PathBuf> {
    let mut files = Vec::new();
    let mut stack = vec![root.to_path_buf()];
    while let Some(path) = stack.pop() {
        let Ok(metadata) = fs::metadata(&path) else {
            continue;
        };
        if metadata.is_file() {
            files.push(path);
            continue;
        }
        if metadata.is_dir() {
            if let Ok(entries) = fs::read_dir(&path) {
                for entry in entries.flatten() {
                    stack.push(entry.path());
                }
            }
        }
    }
    files
}

fn invalid_input(message: impl Into<String>) -> io::Error {
    io::Error::new(io::ErrorKind::InvalidInput, message.into())
}

fn sha256_hex(bytes: &[u8]) -> String {
    format!("{:x}", Sha256::digest(bytes))
}

fn tsv(value: &str) -> String {
    value
        .replace('\\', "\\\\")
        .replace('\t', "\\t")
        .replace('\r', "\\r")
        .replace('\n', "\\n")
}

fn tsv_join(values: &BTreeSet<String>) -> String {
    tsv(&values.iter().cloned().collect::<Vec<_>>().join("|"))
}
