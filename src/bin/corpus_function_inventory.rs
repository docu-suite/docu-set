use std::collections::{BTreeMap, BTreeSet};
use std::fs;
use std::io::{Cursor, Read};
use std::path::{Path, PathBuf};

use docu_core::excel::{Cell, parse_cell_addr};
use xlm_macro::parser::{Expr, ExprKind, parse_formula};
use xlm_macro::semantics::function_spec;
use xlm_macro::{
    LoadOptions, Workbook, has_explicit_evaluator_handler, load_workbook_bytes,
    registered_alias_names,
};

const ARCHIVE_PASSWORD: &str = "infected";

#[derive(Clone, Debug)]
struct Case {
    dir: PathBuf,
    sha256: String,
    password: Option<String>,
}

#[derive(Default)]
struct Args {
    root: PathBuf,
    interesting_only: bool,
}

#[derive(Default)]
struct FunctionStats {
    calls: usize,
    cases: BTreeSet<String>,
    arg_counts: BTreeMap<usize, usize>,
    coverage_counts: BTreeMap<String, usize>,
    coverage_examples: BTreeMap<String, Vec<String>>,
    examples: Vec<String>,
}

fn main() {
    let args = parse_args();
    let mut inventory = BTreeMap::<String, FunctionStats>::new();
    let mut load_errors = Vec::new();
    let mut parse_errors = 0usize;

    for case in load_cases(&args.root) {
        let sample = read_sample_bytes(&case)
            .unwrap_or_else(|error| panic!("unable to read sample for {}: {error}", case.sha256));
        let load_options = LoadOptions {
            password: case.password.clone(),
        };
        let workbook = match load_workbook_bytes(&case.sha256, &sample, &load_options) {
            Ok(workbook) => workbook,
            Err(error) => {
                load_errors.push(format!("{}: {error}", case.sha256));
                continue;
            }
        };
        let registered_aliases = registered_alias_names(&workbook);
        parse_errors += collect_workbook_functions(
            &case.sha256,
            &workbook,
            &registered_aliases,
            &mut inventory,
        );
    }

    println!("corpus function inventory:");
    for (name, stats) in inventory {
        if args.interesting_only && !is_interesting(&stats) {
            continue;
        }
        let arg_counts = stats
            .arg_counts
            .iter()
            .map(|(arity, count)| format!("{arity}:{count}"))
            .collect::<Vec<_>>()
            .join(",");
        let coverage = stats
            .coverage_counts
            .iter()
            .map(|(kind, count)| format!("{kind}:{count}"))
            .collect::<Vec<_>>()
            .join(",");
        let examples = if args.interesting_only {
            interesting_examples(&stats)
        } else {
            stats.examples.join(", ")
        };
        println!(
            "  {name}: calls={} cases={} arg_counts={} coverage={} examples={}",
            stats.calls,
            stats.cases.len(),
            arg_counts,
            coverage,
            examples
        );
    }
    if parse_errors > 0 {
        println!("parse_errors: {parse_errors}");
    }
    if !load_errors.is_empty() {
        println!("load_errors:");
        for error in load_errors {
            println!("  {error}");
        }
    }
}

fn parse_args() -> Args {
    let mut args = Args {
        root: docu_set_root().join("tests").join("public"),
        interesting_only: false,
    };
    let mut raw = std::env::args().skip(1);
    while let Some(arg) = raw.next() {
        match arg.as_str() {
            "--interesting" => args.interesting_only = true,
            "--root" => {
                args.root = raw
                    .next()
                    .map(PathBuf::from)
                    .unwrap_or_else(|| panic!("--root expects a corpus directory"));
            }
            "--help" | "-h" => {
                eprintln!(
                    "usage: cargo run --manifest-path docu-set/Cargo.toml --bin corpus_function_inventory -- [--root docu-set/tests/public] [--interesting]"
                );
                std::process::exit(0);
            }
            value if !value.starts_with('-') => args.root = PathBuf::from(value),
            other => panic!("unknown argument: {other}"),
        }
    }
    args
}

fn docu_set_root() -> PathBuf {
    Path::new(env!("CARGO_MANIFEST_DIR")).to_path_buf()
}

fn is_interesting(stats: &FunctionStats) -> bool {
    stats.coverage_counts.keys().any(|coverage| {
        coverage == "unknown"
            || coverage == "known-unhandled"
            || coverage.starts_with("arity-mismatch")
    })
}

fn interesting_examples(stats: &FunctionStats) -> String {
    stats
        .coverage_examples
        .iter()
        .filter(|(coverage, _)| {
            coverage.as_str() == "unknown"
                || coverage.as_str() == "known-unhandled"
                || coverage.starts_with("arity-mismatch")
        })
        .flat_map(|(_, examples)| examples.iter().cloned())
        .collect::<Vec<_>>()
        .join(", ")
}

fn collect_workbook_functions(
    sha256: &str,
    workbook: &Workbook,
    registered_aliases: &BTreeSet<String>,
    inventory: &mut BTreeMap<String, FunctionStats>,
) -> usize {
    let mut parse_errors = 0usize;
    for sheet in workbook.sheets() {
        for cell in sheet.cells.values() {
            let Some(formula) = cell.formula.as_deref() else {
                continue;
            };
            match parse_formula(formula) {
                Ok(expr) => collect_function_calls(
                    sha256,
                    workbook,
                    registered_aliases,
                    &sheet.name,
                    cell,
                    &expr,
                    inventory,
                ),
                Err(_) => parse_errors += 1,
            }
        }
    }
    parse_errors
}

fn collect_function_calls(
    sha256: &str,
    workbook: &Workbook,
    registered_aliases: &BTreeSet<String>,
    sheet_name: &str,
    cell: &Cell,
    expr: &Expr,
    inventory: &mut BTreeMap<String, FunctionStats>,
) {
    match &expr.kind {
        ExprKind::FunctionCall { name, args } => {
            let function_name = name.text.trim().to_ascii_uppercase();
            let coverage =
                function_coverage(&function_name, args.len(), workbook, registered_aliases);
            let stats = inventory.entry(function_name).or_default();
            stats.calls += 1;
            stats.cases.insert(sha256.to_string());
            *stats.arg_counts.entry(args.len()).or_default() += 1;
            *stats.coverage_counts.entry(coverage.clone()).or_default() += 1;
            let coverage_examples = stats.coverage_examples.entry(coverage).or_default();
            if coverage_examples.len() < 6 {
                coverage_examples.push(format!("{sha256}:{}!{}", sheet_name, cell.local_addr()));
            }
            if stats.examples.len() < 6 {
                stats
                    .examples
                    .push(format!("{sha256}:{}!{}", sheet_name, cell.local_addr()));
            }
            collect_function_calls(
                sha256,
                workbook,
                registered_aliases,
                sheet_name,
                cell,
                name,
                inventory,
            );
            for arg in args {
                collect_function_calls(
                    sha256,
                    workbook,
                    registered_aliases,
                    sheet_name,
                    cell,
                    arg,
                    inventory,
                );
            }
        }
        ExprKind::Array(items) => {
            for item in items {
                collect_function_calls(
                    sha256,
                    workbook,
                    registered_aliases,
                    sheet_name,
                    cell,
                    item,
                    inventory,
                );
            }
        }
        ExprKind::Group(inner) => collect_function_calls(
            sha256,
            workbook,
            registered_aliases,
            sheet_name,
            cell,
            inner,
            inventory,
        ),
        ExprKind::Unary { expr, .. } => collect_function_calls(
            sha256,
            workbook,
            registered_aliases,
            sheet_name,
            cell,
            expr,
            inventory,
        ),
        ExprKind::Binary { left, right, .. } => {
            collect_function_calls(
                sha256,
                workbook,
                registered_aliases,
                sheet_name,
                cell,
                left,
                inventory,
            );
            collect_function_calls(
                sha256,
                workbook,
                registered_aliases,
                sheet_name,
                cell,
                right,
                inventory,
            );
        }
        ExprKind::Empty
        | ExprKind::Number(_)
        | ExprKind::Text(_)
        | ExprKind::Bool(_)
        | ExprKind::Error(_)
        | ExprKind::Name(_)
        | ExprKind::DefinedName { .. }
        | ExprKind::Cell(_)
        | ExprKind::Range { .. } => {}
    }
}

fn function_coverage(
    name: &str,
    arity: usize,
    workbook: &Workbook,
    registered_aliases: &BTreeSet<String>,
) -> String {
    if parse_cell_addr(name).is_some() {
        "cell-call".to_string()
    } else if let Some(spec) = function_spec(name) {
        if !spec.accepts_arity(arity) {
            format!("arity-mismatch expected {}", spec.arity_text())
        } else if has_explicit_evaluator_handler(name) {
            format!("known-handled {}", spec.arity_text())
        } else {
            "known-unhandled".to_string()
        }
    } else if workbook.has_external_function_name(name) {
        "external-function".to_string()
    } else if registered_aliases.contains(name) {
        "registered-alias".to_string()
    } else if workbook.has_defined_name(&name.to_ascii_lowercase()) {
        "defined-name".to_string()
    } else {
        "unknown".to_string()
    }
}

fn load_cases(root: &Path) -> Vec<Case> {
    let mut cases = fs::read_dir(root)
        .unwrap_or_else(|error| {
            panic!(
                "unable to read corpus directory {}: {error}",
                root.display()
            )
        })
        .filter_map(|entry| {
            let entry =
                entry.unwrap_or_else(|error| panic!("unable to read corpus entry: {error}"));
            let path = entry.path();
            if !path.is_dir() {
                return None;
            }
            let name = entry.file_name().to_string_lossy().into_owned();
            if !is_sha256(&name) {
                return None;
            }
            let metadata_path = path.join("case.yml");
            let metadata = fs::read_to_string(&metadata_path).unwrap_or_else(|error| {
                panic!("unable to read {}: {error}", metadata_path.display())
            });
            Some(Case {
                dir: path,
                password: yaml_mapping_value(&metadata, "passwords", &name)
                    .filter(|value| !value.is_empty()),
                sha256: name,
            })
        })
        .collect::<Vec<_>>();
    cases.sort_by(|left, right| left.sha256.cmp(&right.sha256));
    cases
}

fn read_sample_bytes(case: &Case) -> Result<Vec<u8>, String> {
    let archive_path = case.dir.join("sample.zip");
    let archive_bytes = fs::read(&archive_path).map_err(|error| error.to_string())?;
    let mut archive =
        zip::ZipArchive::new(Cursor::new(archive_bytes)).map_err(|error| error.to_string())?;
    let mut entry = archive
        .by_name_decrypt(&case.sha256, ARCHIVE_PASSWORD.as_bytes())
        .map_err(|error| error.to_string())?;
    let mut sample = Vec::new();
    entry
        .read_to_end(&mut sample)
        .map_err(|error| error.to_string())?;
    Ok(sample)
}

fn yaml_mapping_value(text: &str, key: &str, wanted_name: &str) -> Option<String> {
    let prefix = format!("{key}:");
    let mut in_mapping = false;
    for line in text.lines() {
        let trimmed = line.trim();
        if trimmed.is_empty() || trimmed.starts_with('#') {
            continue;
        }
        if !in_mapping {
            in_mapping = trimmed == prefix;
            continue;
        }
        if !line.starts_with(' ') && !line.starts_with('\t') {
            break;
        }
        let Some((name, value)) = trimmed.split_once(':') else {
            continue;
        };
        if name.trim().eq_ignore_ascii_case(wanted_name) {
            return Some(unquote_yaml_scalar(value.trim()));
        }
    }
    None
}

fn unquote_yaml_scalar(value: &str) -> String {
    if value.len() >= 2 {
        let bytes = value.as_bytes();
        if (bytes[0] == b'"' && bytes[value.len() - 1] == b'"')
            || (bytes[0] == b'\'' && bytes[value.len() - 1] == b'\'')
        {
            return value[1..value.len() - 1].replace("\\\"", "\"");
        }
    }
    value.to_string()
}

fn is_sha256(value: &str) -> bool {
    value.len() == 64 && value.bytes().all(|byte| byte.is_ascii_hexdigit())
}
