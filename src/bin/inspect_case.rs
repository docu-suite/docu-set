use std::collections::BTreeMap;
use std::io::{Cursor, Read};
use std::path::{Path, PathBuf};

use base64::Engine;
use docu_core::excel::{Cell, CellRef, Sheet, parse_cell_addr};
use docu_core::report::escape_report_text;
use xlm_macro::parser::{Expr, ExprKind, parse_formula};
use xlm_macro::semantics::function_spec;
use xlm_macro::{
    AnalyzeOptions, EnvironmentConfig, Interpreter, LoadOptions, Workbook, analyze_bytes,
    has_explicit_evaluator_handler, load_workbook_bytes, registered_alias_names,
};

const ARCHIVE_PASSWORD: &str = "infected";

#[derive(Debug)]
struct Args {
    case: String,
    cells: Vec<String>,
    cell_find: Vec<String>,
    post_cells: Vec<String>,
    names: Vec<String>,
    all_names: bool,
    records: usize,
    tail: usize,
    find: Vec<String>,
    statuses: Vec<String>,
    functions: bool,
    cfb_entries: bool,
    summary_json: bool,
    include_sample: bool,
    strict_static: bool,
    password: Option<String>,
    max_steps: Option<usize>,
    trace_environment: bool,
    strict_semantics: bool,
    environment_assignments: Vec<String>,
    biff_record_types: Vec<u16>,
    biff_record_limit: usize,
    eval_at: Option<String>,
    eval_formulas: Vec<String>,
}

fn main() {
    let args = parse_args().unwrap_or_else(|error| {
        eprintln!("{error}\n");
        print_usage();
        std::process::exit(2);
    });

    let input = read_input_sample(&args.case);
    let sha256 = input.name;
    let sample = input.bytes;
    if args.summary_json {
        let result = docu_core::analyze_document_bytes_with_options(
            &sha256,
            &sample,
            &docu_core::AnalysisOptions {
                strict: args.strict_static,
            },
        );
        let mut output = serde_json::json!({ "name": sha256, "strict": args.strict_static });
        match result {
            Ok(summary) => {
                output["output"] =
                    docu_core::report::render_document_summary(&sha256, &summary).into();
                output["summary"] = serde_json::to_value(summary).unwrap();
            }
            Err(error) => output["error"] = error.to_string().into(),
        }
        if args.include_sample {
            output["sample_base64"] = base64::engine::general_purpose::STANDARD
                .encode(&sample)
                .into();
        }
        println!("{}", serde_json::to_string(&output).unwrap());
        return;
    }
    if args.cfb_entries {
        print_cfb_entries(&sample);
        return;
    }
    let case_metadata_path = input
        .case_dir
        .as_ref()
        .map(|case_dir| case_dir.join("case.yml"));
    let workbook_password = args.password.clone().or_else(|| {
        case_metadata_path
            .as_ref()
            .and_then(|path| read_case_password(path, &sha256))
    });
    let load_options = LoadOptions {
        password: workbook_password,
    };

    let workbook = match load_workbook_bytes(&sha256, &sample, &load_options) {
        Ok(workbook) => workbook,
        Err(error) => {
            if !args.biff_record_types.is_empty() {
                print_biff_records(&sample, &args.biff_record_types, args.biff_record_limit);
            }
            eprintln!("error: unable to load workbook: {error}");
            std::process::exit(1);
        }
    };
    print_workbook_summary(&sha256, &workbook);

    if !args.biff_record_types.is_empty() {
        print_biff_records(&sample, &args.biff_record_types, args.biff_record_limit);
    }

    if args.all_names {
        print_defined_names(&workbook, None);
    } else if !args.names.is_empty() {
        print_defined_names(&workbook, Some(&args.names));
    }

    if !args.cells.is_empty() {
        print_cells(&workbook, &args.cells);
    }
    if !args.cell_find.is_empty() {
        print_cell_matches(&workbook, &args.cell_find);
    }
    if args.functions {
        print_function_inventory(&workbook);
    }

    let mut environment = case_metadata_path
        .as_ref()
        .map(|path| read_case_environment(path))
        .unwrap_or_default();
    environment.trace |= args.trace_environment;
    for assignment in &args.environment_assignments {
        if let Err(error) = environment.apply_assignment(assignment) {
            eprintln!("error: invalid --env {assignment:?}: {error}");
            std::process::exit(1);
        }
    }
    let analysis = match analyze_bytes(
        &sha256,
        &sample,
        &load_options,
        AnalyzeOptions {
            environment,
            rng_seed: Some(0),
            max_emulation_steps: args.max_steps,
            strict_semantics: args.strict_semantics,
            ..AnalyzeOptions::default()
        },
    ) {
        Ok(analysis) => analysis,
        Err(error) => {
            eprintln!("error: unable to analyze workbook: {error}");
            std::process::exit(1);
        }
    };

    println!("records: {}", analysis.records().len());
    if !analysis.diagnostics().is_empty() {
        println!("diagnostics: {:?}", analysis.diagnostics());
    }
    if !args.post_cells.is_empty() {
        println!("post-analysis cells:");
        print_cells(analysis.workbook(), &args.post_cells);
    }
    if !args.eval_formulas.is_empty() {
        print_eval_probe(
            analysis.workbook(),
            args.eval_at.as_deref(),
            &args.eval_formulas,
        );
    }
    if args.find.is_empty() && args.statuses.is_empty() {
        print_record_window(analysis.records(), args.records, args.tail);
    } else {
        print_record_matches(analysis.records(), &args.find, &args.statuses);
    }
}

fn parse_args() -> Result<Args, String> {
    let mut raw = std::env::args().skip(1);
    let Some(case) = raw.next() else {
        return Err("missing case hash or case directory".to_string());
    };
    if matches!(case.as_str(), "--help" | "-h") {
        print_usage();
        std::process::exit(0);
    }

    let mut args = Args {
        case,
        cells: Vec::new(),
        cell_find: Vec::new(),
        post_cells: Vec::new(),
        names: Vec::new(),
        all_names: false,
        records: 40,
        tail: 20,
        find: Vec::new(),
        statuses: Vec::new(),
        functions: false,
        cfb_entries: false,
        summary_json: false,
        include_sample: false,
        strict_static: false,
        password: None,
        max_steps: None,
        trace_environment: false,
        strict_semantics: false,
        environment_assignments: Vec::new(),
        biff_record_types: Vec::new(),
        biff_record_limit: 80,
        eval_at: None,
        eval_formulas: Vec::new(),
    };

    while let Some(arg) = raw.next() {
        match arg.as_str() {
            "--cells" => args
                .cells
                .extend(split_csv(next_value(&mut raw, "--cells")?)),
            "--cell-find" => args.cell_find.push(next_value(&mut raw, "--cell-find")?),
            "--post-cells" => args
                .post_cells
                .extend(split_csv(next_value(&mut raw, "--post-cells")?)),
            "--names" => args
                .names
                .extend(split_csv(next_value(&mut raw, "--names")?)),
            "--all-names" => args.all_names = true,
            "--records" => args.records = parse_usize(next_value(&mut raw, "--records")?)?,
            "--tail" => args.tail = parse_usize(next_value(&mut raw, "--tail")?)?,
            "--find" => args.find.push(next_value(&mut raw, "--find")?),
            "--status" => args.statuses.push(next_value(&mut raw, "--status")?),
            "--functions" => args.functions = true,
            "--cfb-entries" => args.cfb_entries = true,
            "--summary-json" => args.summary_json = true,
            "--include-sample" => args.include_sample = true,
            "--strict-static" => args.strict_static = true,
            "--password" => args.password = Some(next_value(&mut raw, "--password")?),
            "--max-steps" => {
                args.max_steps = Some(parse_usize(next_value(&mut raw, "--max-steps")?)?)
            }
            "--trace-environment" => args.trace_environment = true,
            "--strict-semantics" => args.strict_semantics = true,
            "--env" => args
                .environment_assignments
                .push(next_value(&mut raw, "--env")?),
            "--eval-at" => args.eval_at = Some(next_value(&mut raw, "--eval-at")?),
            "--eval" => args.eval_formulas.push(next_value(&mut raw, "--eval")?),
            "--biff-record" => args
                .biff_record_types
                .push(parse_u16(next_value(&mut raw, "--biff-record")?)?),
            "--biff-record-limit" => {
                args.biff_record_limit = parse_usize(next_value(&mut raw, "--biff-record-limit")?)?
            }
            "--help" | "-h" => {
                print_usage();
                std::process::exit(0);
            }
            other => return Err(format!("unknown argument: {other}")),
        }
    }

    if (args.include_sample || args.strict_static) && !args.summary_json {
        return Err("--include-sample and --strict-static require --summary-json".to_owned());
    }
    Ok(args)
}

fn next_value(raw: &mut impl Iterator<Item = String>, flag: &str) -> Result<String, String> {
    raw.next().ok_or_else(|| format!("{flag} expects a value"))
}

fn parse_usize(value: String) -> Result<usize, String> {
    value
        .parse::<usize>()
        .map_err(|error| format!("invalid numeric value `{value}`: {error}"))
}

fn parse_u16(value: String) -> Result<u16, String> {
    if let Some(hex) = value
        .strip_prefix("0x")
        .or_else(|| value.strip_prefix("0X"))
    {
        return u16::from_str_radix(hex, 16)
            .map_err(|error| format!("invalid hex record type `{value}`: {error}"));
    }
    value
        .parse::<u16>()
        .map_err(|error| format!("invalid record type `{value}`: {error}"))
}

fn split_csv(value: String) -> Vec<String> {
    value
        .split(',')
        .map(str::trim)
        .filter(|part| !part.is_empty())
        .map(ToOwned::to_owned)
        .collect()
}

fn print_usage() {
    eprintln!(
        "usage: cargo run --manifest-path docu-set/Cargo.toml --bin inspect_case -- <sha-or-case-dir> [options]\n\
           options:\n\
           --cells A1,B2,S!C3      print parsed cells by address\n\
           --cell-find TEXT         print workbook cells containing TEXT, repeatable\n\
           --post-cells A1,B2      print cells after emulation by address\n\
           --names auto_open,x     print selected defined names\n\
           --all-names             print every defined name\n\
           --records N             print first N records, default 40\n\
           --tail N                print last N records when truncated, default 20\n\
           --find TEXT             print records containing TEXT, repeatable\n\
           --status NAME           print records with status NAME, repeatable\n\
           --functions             print parsed workbook function inventory and arity coverage\n\
           --cfb-entries           print CFB storage/stream entries and exit\n\
           --summary-json          print a static summary (or parse error) as JSON and exit\n\
           --include-sample        include sample_base64 in --summary-json (contains the raw sample)\n\
           --strict-static         enable strict parsing for --summary-json\n\
           --max-steps N           override emulation step limit for this inspection\n\
           --trace-environment     include EnvEmulation records for runtime host values\n\
           --strict-semantics      stop emulation after the first SemanticViolation\n\
           --env KEY=VALUE         override one environment value, repeatable\n\
           --eval-at CELL          evaluate --eval formulas in this post-analysis cell context\n\
           --eval FORMULA          evaluate a formula against the post-analysis workbook, repeatable\n\
           --biff-record TYPE       print raw BIFF records of this type, decimal or 0xHEX\n\
           --biff-record-limit N    cap raw BIFF record output, default 80\n\
           --password TEXT         workbook password, overrides case.yml"
    );
}

struct InputSample {
    name: String,
    bytes: Vec<u8>,
    case_dir: Option<PathBuf>,
}

fn read_input_sample(case: &str) -> InputSample {
    let path = PathBuf::from(case);
    if path.is_file() {
        let bytes = std::fs::read(&path).expect("unable to read input workbook");
        if bytes.is_empty() {
            panic!("input workbook {} is empty", path.display());
        }
        let name = path
            .file_name()
            .and_then(|name| name.to_str())
            .unwrap_or(case)
            .to_string();
        return InputSample {
            name,
            bytes,
            case_dir: None,
        };
    }

    let case_dir = resolve_case_dir(case);
    let name = case_dir
        .file_name()
        .and_then(|name| name.to_str())
        .unwrap_or(case)
        .to_string();
    let archive = case_dir.join("sample.zip");
    let bytes = read_sample_bytes(&archive, &name);
    InputSample {
        name,
        bytes,
        case_dir: Some(case_dir),
    }
}

fn resolve_case_dir(case: &str) -> PathBuf {
    let path = PathBuf::from(case);
    if path.is_dir() {
        path
    } else {
        docu_set_root().join("tests").join("public").join(case)
    }
}

fn docu_set_root() -> PathBuf {
    Path::new(env!("CARGO_MANIFEST_DIR")).to_path_buf()
}

fn read_sample_bytes(archive: &Path, sha256: &str) -> Vec<u8> {
    let archive_bytes = std::fs::read(archive).unwrap_or_else(|error| {
        eprintln!("error: unable to read {}: {error}", archive.display());
        std::process::exit(1);
    });
    let mut archive_reader =
        zip::ZipArchive::new(Cursor::new(archive_bytes)).unwrap_or_else(|error| {
            eprintln!("error: unable to open {}: {error}", archive.display());
            std::process::exit(1);
        });
    let mut entry = archive_reader
        .by_name_decrypt(sha256, ARCHIVE_PASSWORD.as_bytes())
        .unwrap_or_else(|error| {
            eprintln!(
                "error: unable to decrypt entry {sha256} from {}: {error}",
                archive.display()
            );
            std::process::exit(1);
        });
    let mut sample = Vec::new();
    entry.read_to_end(&mut sample).unwrap_or_else(|error| {
        eprintln!(
            "error: unable to read entry {sha256} from {}: {error}",
            archive.display()
        );
        std::process::exit(1);
    });
    if sample.is_empty() {
        eprintln!(
            "error: zip entry {sha256} in {} is empty",
            archive.display()
        );
        std::process::exit(1);
    }
    sample
}

fn print_cfb_entries(sample: &[u8]) {
    println!("cfb entries:");
    let input = match cfb::CompoundFile::open(Cursor::new(sample)) {
        Ok(input) => input,
        Err(error) => {
            println!("  error: {error}");
            return;
        }
    };
    for entry in input.walk() {
        let kind = if entry.is_stream() {
            "stream"
        } else if entry.is_storage() {
            "storage"
        } else {
            "entry"
        };
        println!("  {kind:7} {}", entry.path().display());
    }
}

fn print_biff_records(sample: &[u8], record_types: &[u16], limit: usize) {
    let stream = read_workbook_stream(sample).expect("unable to read CFB workbook stream");
    println!("raw BIFF records:");
    let mut count = 0usize;
    let mut offset = 0usize;
    while offset + 4 <= stream.len() {
        let typ = u16::from_le_bytes([stream[offset], stream[offset + 1]]);
        let len = u16::from_le_bytes([stream[offset + 2], stream[offset + 3]]) as usize;
        let data_offset = offset + 4;
        if data_offset + len > stream.len() {
            println!("  @{offset:08X}: truncated typ=0x{typ:04X} len={len}");
            break;
        }
        if record_types.contains(&typ) {
            let data = &stream[data_offset..data_offset + len];
            println!(
                "  @{offset:08X}: typ=0x{typ:04X} len={len} data={}",
                hex_bytes(data)
            );
            count += 1;
            if count >= limit {
                println!("  ... stopped after {limit} matching records");
                break;
            }
        }
        offset = data_offset + len;
    }
    if count == 0 {
        println!(
            "  no matching records for {}",
            record_types
                .iter()
                .map(|typ| format!("0x{typ:04X}"))
                .collect::<Vec<_>>()
                .join(", ")
        );
    }
}

fn read_workbook_stream(sample: &[u8]) -> Result<Vec<u8>, String> {
    let mut input =
        cfb::CompoundFile::open(Cursor::new(sample)).map_err(|error| error.to_string())?;
    for name in ["/Workbook", "/Book", "/WORKBOOK", "/BOOK"] {
        if !input.is_stream(name) {
            continue;
        }
        let mut stream = Vec::new();
        input
            .open_stream(name)
            .map_err(|error| error.to_string())?
            .read_to_end(&mut stream)
            .map_err(|error| error.to_string())?;
        return Ok(stream);
    }
    Err("CFB workbook stream not found".to_string())
}

fn hex_bytes(data: &[u8]) -> String {
    data.iter()
        .map(|byte| format!("{byte:02X}"))
        .collect::<Vec<_>>()
        .join(" ")
}

fn read_case_password(path: &Path, sha256: &str) -> Option<String> {
    let text = std::fs::read_to_string(path).ok()?;
    yaml_mapping_value(&text, "passwords", sha256)
}

fn read_case_environment(path: &Path) -> EnvironmentConfig {
    let text = std::fs::read_to_string(path).unwrap_or_default();
    let mut environment = EnvironmentConfig::default();
    if let Some(day) = yaml_scalar(&text, "day") {
        match day.parse::<u32>() {
            Ok(day) => environment.day = Some(day),
            Err(error) => eprintln!(
                "warning: ignoring invalid day value {:?} in {}: {error}",
                day,
                path.display()
            ),
        }
    }
    for assignment in yaml_mapping_assignments(&text, "environment") {
        if let Err(error) = environment.apply_assignment(&assignment) {
            eprintln!(
                "warning: ignoring invalid environment setting {:?} in {}: {error}",
                assignment,
                path.display()
            );
        }
    }
    environment
}

fn yaml_mapping_assignments(text: &str, key: &str) -> Vec<String> {
    let mut assignments = Vec::new();
    let mut in_mapping = false;
    let prefix = format!("{key}:");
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
        assignments.push(format!(
            "{}={}",
            name.trim(),
            unquote_yaml_scalar(value.trim())
        ));
    }
    assignments
}

fn yaml_mapping_value(text: &str, key: &str, wanted_name: &str) -> Option<String> {
    let mut in_mapping = false;
    let prefix = format!("{key}:");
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

fn yaml_scalar(text: &str, key: &str) -> Option<String> {
    let prefix = format!("{key}:");
    text.lines().find_map(|line| {
        let trimmed = line.trim().trim_start_matches('\u{feff}');
        trimmed
            .strip_prefix(&prefix)
            .map(|value| unquote_yaml_scalar(value.trim()))
    })
}

fn unquote_yaml_scalar(value: &str) -> String {
    if value == "[]" {
        return String::new();
    }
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

fn print_workbook_summary(sha256: &str, workbook: &Workbook) {
    println!("case: {sha256}");
    println!(
        "sheets: macros={} worksheets={} defined_names={} external_functions={}",
        workbook.macro_sheet_count(),
        workbook.worksheet_count(),
        workbook.defined_name_count(),
        workbook.external_function_name_count()
    );
    println!(
        "macrosheets: {}",
        workbook
            .macro_sheets()
            .map(|sheet| sheet.name.as_str())
            .collect::<Vec<_>>()
            .join(", ")
    );
    println!(
        "worksheets: {}",
        workbook
            .worksheet_sheets()
            .map(|sheet| sheet.name.as_str())
            .collect::<Vec<_>>()
            .join(", ")
    );
}

fn print_defined_names(workbook: &Workbook, selected: Option<&[String]>) {
    println!("defined names:");
    match selected {
        Some(names) => {
            for name in names {
                let key = name.to_ascii_lowercase();
                match workbook.defined_name(&key) {
                    Some(value) => println!("  {name} = {}", value.display_text()),
                    None => println!("  {name} = <missing>"),
                }
            }
        }
        None => {
            for (name, value) in workbook.defined_names() {
                println!("  {name} = {}", value.display_text());
            }
        }
    }
}

fn print_cells(workbook: &Workbook, specs: &[String]) {
    println!("cells:");
    for spec in specs {
        let matches = find_cells(workbook, spec);
        if matches.is_empty() {
            println!("  {spec}: <missing>");
            continue;
        }
        for (sheet_name, cell) in matches {
            println!(
                "  {}!{}: formula={:?} value={:?} attrs={:?}",
                sheet_name,
                cell.local_addr(),
                cell.formula,
                cell.value,
                cell.attributes
            );
        }
    }
}

fn print_cell_matches(workbook: &Workbook, needles: &[String]) {
    println!("cell matches:");
    let needles = needles
        .iter()
        .map(|needle| needle.to_ascii_lowercase())
        .collect::<Vec<_>>();
    for sheet in workbook.sheets() {
        for cell in sheet.cells.values() {
            let haystack = format!(
                "{}\n{}",
                cell.formula.as_deref().unwrap_or_default(),
                cell.value.as_deref().unwrap_or_default()
            )
            .to_ascii_lowercase();
            if needles.iter().all(|needle| haystack.contains(needle)) {
                println!(
                    "  {}!{}: formula={:?} value={:?} attrs={:?}",
                    sheet.name,
                    cell.local_addr(),
                    cell.formula,
                    cell.value,
                    cell.attributes
                );
            }
        }
    }
}

fn print_eval_probe(workbook: &Workbook, eval_at: Option<&str>, formulas: &[String]) {
    let current = eval_at
        .and_then(parse_cell_addr)
        .or_else(|| first_formula_cell(workbook));
    let Some(current) = current else {
        println!("eval probe: no current cell available");
        return;
    };
    println!("eval probe at {}:", current);
    let mut interpreter = Interpreter::new(workbook.clone(), 0);
    for formula in formulas {
        match parse_formula(formula) {
            Ok(expr) => {
                let result = interpreter.evaluate(&current, &expr, false);
                println!(
                    "  {} => status={:?} value={:?} text={}",
                    formula,
                    result.status(),
                    result.value(),
                    result.text()
                );
            }
            Err(error) => println!("  {} => parse error: {}", formula, error),
        }
    }
}

fn first_formula_cell(workbook: &Workbook) -> Option<CellRef> {
    workbook
        .sheets()
        .flat_map(|sheet| sheet.cells.values())
        .find(|cell| cell.formula.is_some())
        .map(Cell::reference)
}

#[derive(Default)]
struct FunctionStats {
    calls: usize,
    min_args: usize,
    max_args: usize,
    arg_counts: BTreeMap<usize, usize>,
    cells: Vec<String>,
    parse_errors: usize,
}

fn print_function_inventory(workbook: &Workbook) {
    let mut stats = BTreeMap::<String, FunctionStats>::new();
    let registered_aliases = registered_alias_names(workbook);
    let mut parse_errors = 0usize;
    for sheet in workbook.sheets() {
        for cell in sheet.cells.values() {
            let Some(formula) = cell.formula.as_deref() else {
                continue;
            };
            match parse_formula(formula) {
                Ok(expr) => collect_function_calls(&expr, &sheet.name, cell, &mut stats),
                Err(_) => {
                    parse_errors += 1;
                    let item =
                        stats
                            .entry("<parse-error>".to_string())
                            .or_insert_with(|| FunctionStats {
                                min_args: usize::MAX,
                                ..FunctionStats::default()
                            });
                    item.parse_errors += 1;
                    if item.cells.len() < 8 {
                        item.cells
                            .push(format!("{}!{}", sheet.name, cell.local_addr()));
                    }
                }
            }
        }
    }

    println!("function inventory:");
    for (name, item) in stats {
        if name == "<parse-error>" {
            let examples = item
                .cells
                .iter()
                .take(4)
                .cloned()
                .collect::<Vec<_>>()
                .join(", ");
            println!(
                "  <parse-error>: {} examples={}",
                item.parse_errors, examples
            );
            continue;
        }
        let arity = if item.min_args == item.max_args {
            item.min_args.to_string()
        } else {
            format!("{}..{}", item.min_args, item.max_args)
        };
        let counts = item
            .arg_counts
            .iter()
            .map(|(arity, count)| format!("{arity}:{count}"))
            .collect::<Vec<_>>()
            .join(",");
        let coverage = if parse_cell_addr(&name).is_some() {
            "cell-call".to_string()
        } else {
            function_spec(&name)
                .map(|spec| {
                    let rejected = item
                        .arg_counts
                        .keys()
                        .copied()
                        .filter(|arity| !spec.accepts_arity(*arity))
                        .map(|arity| arity.to_string())
                        .collect::<Vec<_>>();
                    if !rejected.is_empty() {
                        format!(
                            "arity-mismatch expected {} bad={}",
                            spec.arity_text(),
                            rejected.join(",")
                        )
                    } else if has_explicit_evaluator_handler(&name) {
                        format!("known-handled {}", spec.arity_text())
                    } else {
                        "known-unhandled".to_string()
                    }
                })
                .unwrap_or_else(|| {
                    if workbook.has_external_function_name(&name) {
                        "external-function".to_string()
                    } else if registered_aliases.contains(&name) {
                        "registered-alias".to_string()
                    } else if workbook.has_defined_name(&name.to_ascii_lowercase()) {
                        "defined-name".to_string()
                    } else {
                        "unknown".to_string()
                    }
                })
        };
        let examples = item
            .cells
            .iter()
            .take(4)
            .cloned()
            .collect::<Vec<_>>()
            .join(", ");
        println!(
            "  {name}: calls={} args={} arg_counts={} semantics={} examples={}",
            item.calls, arity, counts, coverage, examples
        );
    }
    if parse_errors > 0 {
        println!("  parse_errors: {parse_errors}");
    }
}

fn collect_function_calls(
    expr: &Expr,
    sheet_name: &str,
    cell: &Cell,
    stats: &mut BTreeMap<String, FunctionStats>,
) {
    match &expr.kind {
        ExprKind::FunctionCall { name, args } => {
            let function_name = name.text.trim().to_ascii_uppercase();
            let item = stats.entry(function_name).or_insert_with(|| FunctionStats {
                min_args: usize::MAX,
                ..FunctionStats::default()
            });
            item.calls += 1;
            item.min_args = item.min_args.min(args.len());
            item.max_args = item.max_args.max(args.len());
            *item.arg_counts.entry(args.len()).or_default() += 1;
            if item.cells.len() < 8 {
                item.cells
                    .push(format!("{sheet_name}!{}", cell.local_addr()));
            }
            collect_function_calls(name, sheet_name, cell, stats);
            for arg in args {
                collect_function_calls(arg, sheet_name, cell, stats);
            }
        }
        ExprKind::Array(items) => {
            for item in items {
                collect_function_calls(item, sheet_name, cell, stats);
            }
        }
        ExprKind::Group(inner) => collect_function_calls(inner, sheet_name, cell, stats),
        ExprKind::Unary { expr, .. } => collect_function_calls(expr, sheet_name, cell, stats),
        ExprKind::Binary { left, right, .. } => {
            collect_function_calls(left, sheet_name, cell, stats);
            collect_function_calls(right, sheet_name, cell, stats);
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

fn find_cells<'a>(workbook: &'a Workbook, spec: &str) -> Vec<(&'a str, &'a Cell)> {
    let (sheet_filter, addr) = split_sheet_addr(spec);
    let mut matches = Vec::new();
    collect_cell_matches(workbook.sheets(), sheet_filter, addr, &mut matches);
    matches
}

fn split_sheet_addr(spec: &str) -> (Option<&str>, &str) {
    match spec.split_once('!') {
        Some((sheet, addr)) => (Some(sheet.trim_matches('\'')), addr),
        None => (None, spec),
    }
}

fn collect_cell_matches<'a>(
    sheets: impl IntoIterator<Item = &'a Sheet>,
    sheet_filter: Option<&str>,
    addr: &str,
    matches: &mut Vec<(&'a str, &'a Cell)>,
) {
    let addr = addr.trim().trim_start_matches('$').replace('$', "");
    for sheet in sheets {
        let sheet_name = sheet.name.as_str();
        if sheet_filter
            .map(|wanted| !wanted.eq_ignore_ascii_case(sheet_name))
            .unwrap_or(false)
        {
            continue;
        }
        if let Some(cell) = sheet.cells.get(&addr.to_ascii_uppercase()) {
            matches.push((sheet_name, cell));
        }
    }
}

fn print_record_window(records: &[xlm_macro::InterpretationRecord], head: usize, tail: usize) {
    for record in records.iter().take(head) {
        println!("{}", format_record(record));
    }
    if records.len() > head.saturating_add(tail) {
        println!("...");
        for record in records.iter().skip(records.len() - tail) {
            println!("{}", format_record(record));
        }
    } else {
        for record in records.iter().skip(head) {
            println!("{}", format_record(record));
        }
    }
}

fn print_record_matches(
    records: &[xlm_macro::InterpretationRecord],
    needles: &[String],
    statuses: &[String],
) {
    let lowered = needles
        .iter()
        .map(|needle| needle.to_ascii_lowercase())
        .collect::<Vec<_>>();
    let statuses = statuses
        .iter()
        .map(|status| status.to_ascii_lowercase())
        .collect::<Vec<_>>();
    for record in records {
        let haystack = record.formula().to_ascii_lowercase();
        let text_matches =
            lowered.is_empty() || lowered.iter().any(|needle| haystack.contains(needle));
        let status_matches = statuses.is_empty()
            || statuses
                .iter()
                .any(|status| record.status().name().eq_ignore_ascii_case(status));
        if text_matches && status_matches {
            println!("{}", format_record(record));
        }
    }
}

fn format_record(record: &xlm_macro::InterpretationRecord) -> String {
    format!(
        "CELL:{:10}, {:20}, {}{}",
        record.cell().local_addr(),
        record.status().name(),
        "\t".repeat(record.indent()),
        escape_report_text(record.formula())
    )
}
