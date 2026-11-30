use std::collections::{BTreeMap, BTreeSet};
use std::fs;
use std::io::{Cursor, Read};
use std::path::{Path, PathBuf};
use std::sync::Arc;
use std::thread;

use docu::{
    DocumentEmulationOptions, DocumentEmulationOutput, DocumentRuntime, FileInfoOptions,
    VbaExecutionSource, prepare_module_pcode_artifacts, render_document_emulation_bytes_output,
    render_file_info_bytes,
};
use serde::{Deserialize, Serialize};
use serde_yaml::Value;

#[path = "support/crypto.rs"]
mod crypto;

#[path = "support/pcode.rs"]
mod pcode;

const ARCHIVE_PASSWORD: &str = "infected";
const FILE_INFO_FILE: &str = "file-info.yml";
const TRACE_FILE: &str = "trace.txt";
const VBA_PCODE_DIR: &str = "vba-pcode";
const LEGACY_PCODE_DIR: &str = "pcode";
const PCODE_DEBUG_ARTIFACTS_ENV: &str = "DOCU_PUBLIC_PCODE_DEBUG";
const PUBLIC_CASE_FILTER_ENV: &str = "DOCU_TEST_CASE";
const PUBLIC_TEST_CMD: &str = "cargo test --manifest-path docu-set/Cargo.toml --test public";

#[derive(Clone, Debug)]
struct Case {
    dir: PathBuf,
    metadata: CaseMetadata,
}

#[derive(Clone, Debug, Deserialize)]
struct CaseMetadata {
    sha256: String,
    passwords: Option<BTreeMap<String, String>>,
    vba_entrypoints: Option<Vec<String>>,
    xlm_start_point: Option<String>,
    environment: Option<Value>,
    day: Option<u32>,
    max_emulation_steps: Option<usize>,
    max_vba_steps: Option<usize>,
    max_vba_loop_iterations: Option<usize>,
    vba_execution_source: Option<String>,
    #[serde(default)]
    pcode_disassembly_modules: BTreeSet<String>,
    strict_semantics: Option<bool>,
}

#[test]
fn public_document_traces_match() {
    for case in run_cases_parallel(load_cases(), assert_case_match) {
        case.unwrap_or_else(|error| panic!("{error}"));
    }
}

#[test]
fn public_pcode_trace_snapshots_have_no_marker_rendering() {
    for case in run_cases_parallel(load_cases(), assert_expected_pcode_trace_markers_clean) {
        case.unwrap_or_else(|error| panic!("{error}"));
    }
}

fn assert_case_match(case: Case) -> Result<(), String> {
    let expected_file_info_path = case.dir.join(FILE_INFO_FILE);
    let expected_trace_path = case.dir.join(TRACE_FILE);
    let expected_file_info = fs::read_to_string(&expected_file_info_path).map_err(|error| {
        format!(
            "unable to read {} for case {}: {error}\nrun `{PUBLIC_TEST_CMD} generate_public_file_info_snapshots -- --ignored --nocapture` to refresh file-info snapshots, or `{PUBLIC_TEST_CMD} generate_public_document_snapshots -- --ignored --nocapture` for a full refresh",
            expected_file_info_path.display(),
            case.metadata.sha256,
        )
    })?;
    let expected_trace = fs::read_to_string(&expected_trace_path).map_err(|error| {
        format!(
            "unable to read {} for case {}: {error}\nrun `{PUBLIC_TEST_CMD} generate_public_trace_snapshots -- --ignored --nocapture` to refresh trace snapshots, or `{PUBLIC_TEST_CMD} generate_public_document_snapshots -- --ignored --nocapture` for a full refresh",
            expected_trace_path.display(),
            case.metadata.sha256,
        )
    })?;
    let actual = render_case(&case);
    assert_eq!(
        normalize_snapshot_text(actual.file_info()),
        normalize_snapshot_text(&expected_file_info),
        "case {} file info",
        case.metadata.sha256
    );
    assert_eq!(
        normalize_snapshot_text(actual.trace()),
        normalize_snapshot_text(&expected_trace),
        "case {} trace",
        case.metadata.sha256
    );
    assert_pcode_artifacts_match(&case)?;
    Ok(())
}

fn normalize_snapshot_text(text: &str) -> String {
    text.replace("\r\n", "\n")
}

#[test]
#[ignore = "updates docu-set/tests/public/<sha256>/{file-info.yml,trace.txt,vba-pcode/trace.txt} snapshots from current docu output"]
fn generate_public_document_snapshots() {
    for case in run_cases_parallel(load_cases(), render_case_output) {
        let (case, output) = case.unwrap_or_else(|error| panic!("{error}"));
        write_file_info_snapshot(&case, output.file_info());
        write_trace_snapshot(&case, output.trace());
        write_pcode_snapshot(&case);
    }
}

fn render_case_output(case: Case) -> Result<(Case, DocumentEmulationOutput), String> {
    let output = render_case(&case);
    Ok((case, output))
}

#[test]
#[ignore = "updates only docu-set/tests/public/<sha256>/file-info.yml snapshots from current docu output"]
fn generate_public_file_info_snapshots() {
    for case in run_cases_parallel(load_cases(), render_case_file_info_output) {
        let (case, file_info) = case.unwrap_or_else(|error| panic!("{error}"));
        write_file_info_snapshot(&case, &file_info);
    }
}

#[test]
#[ignore = "updates only docu-set/tests/public/<sha256>/trace.txt snapshots from current docu output"]
fn generate_public_trace_snapshots() {
    for case in run_cases_parallel(load_cases(), render_case_output) {
        let (case, output) = case.unwrap_or_else(|error| panic!("{error}"));
        write_trace_snapshot(&case, output.trace());
    }
}

#[test]
#[ignore = "updates only docu-set/tests/public/<sha256>/vba-pcode/trace.txt artifacts from current p-code decoder output; set DOCU_PUBLIC_PCODE_DEBUG=1 for developer artifacts"]
fn generate_public_pcode_artifacts() {
    for case in run_cases_parallel(load_cases(), |case| {
        write_pcode_snapshot(&case);
        Ok::<(), String>(())
    }) {
        case.unwrap_or_else(|error| panic!("{error}"));
    }
}

fn write_file_info_snapshot(case: &Case, file_info: &str) {
    let file_info_path = case.dir.join(FILE_INFO_FILE);
    if !fs::read_to_string(&file_info_path).is_ok_and(|current| current == file_info) {
        fs::write(&file_info_path, file_info).unwrap_or_else(|error| {
            panic!(
                "unable to write file-info output for {}: {error}",
                case.metadata.sha256
            )
        });
    }
}

fn write_trace_snapshot(case: &Case, trace: &str) {
    let trace_path = case.dir.join(TRACE_FILE);
    if !fs::read_to_string(&trace_path).is_ok_and(|current| current == trace) {
        fs::write(&trace_path, trace).unwrap_or_else(|error| {
            panic!(
                "unable to write trace output for {}: {error}",
                case.metadata.sha256
            )
        });
    }
}

fn write_pcode_snapshot(case: &Case) {
    write_case_pcode_artifacts(
        case,
        build_case_pcode_artifacts(case, public_pcode_debug_artifacts_enabled()),
    );
}

#[test]
#[ignore = "compatibility alias for older refresh command name"]
fn generate_public_document_traces() {
    generate_public_trace_snapshots();
}

fn render_case(case: &Case) -> DocumentEmulationOutput {
    let sample = read_sample_bytes(case);
    let options = DocumentEmulationOptions {
        password: None,
        passwords: case.metadata.passwords.clone().unwrap_or_default(),
        vba_entrypoints: case.metadata.vba_entrypoints.clone().unwrap_or_default(),
        xlm_start_point: case.metadata.xlm_start_point.clone().unwrap_or_default(),
        trace_environment: false,
        environment: environment_overrides(&case.metadata),
        timeout: 0,
        max_emulation_steps: case.metadata.max_emulation_steps,
        max_vba_steps: case.metadata.max_vba_steps,
        max_vba_loop_iterations: case.metadata.max_vba_loop_iterations,
        vba_execution_source: case
            .metadata
            .vba_execution_source
            .as_deref()
            .map(VbaExecutionSource::parse)
            .transpose()
            .unwrap_or_else(|error| panic!("{}: {error}", case.metadata.sha256))
            .unwrap_or_default(),
        strict: true,
        strict_semantics: case.metadata.strict_semantics.unwrap_or(true),
        file_info_offsets: true,
    };
    render_document_emulation_bytes_output(
        &case.metadata.sha256,
        &case.metadata.sha256,
        &sample,
        &options,
    )
    .unwrap_or_else(|error| {
        panic!(
            "unable to render document trace for {}: {error}",
            case.metadata.sha256
        )
    })
}

fn render_case_file_info_output(case: Case) -> Result<(Case, String), String> {
    let sample = read_sample_bytes(&case);
    let file_info = render_file_info_bytes(
        &case.metadata.sha256,
        &sample,
        &FileInfoOptions {
            password: None,
            passwords: case.metadata.passwords.clone().unwrap_or_default(),
            strict: true,
            offsets: true,
            full: false,
        },
    )
    .map_err(|error| {
        format!(
            "unable to render file-info for {}: {error}",
            case.metadata.sha256
        )
    })?;
    Ok((case, file_info))
}

fn environment_overrides(metadata: &CaseMetadata) -> Vec<String> {
    let mut overrides = Vec::new();
    if let Some(day) = metadata.day {
        overrides.push(format!("day={day}"));
    }
    let Some(value) = &metadata.environment else {
        return overrides;
    };
    match value {
        Value::Sequence(items) => {
            for item in items {
                if let Some(text) = yaml_value_to_string(item) {
                    overrides.push(text);
                }
            }
        }
        Value::Mapping(items) => {
            for (key, value) in items {
                let Some(key) = yaml_value_to_string(key) else {
                    continue;
                };
                let Some(value) = yaml_value_to_string(value) else {
                    continue;
                };
                overrides.push(format!("{key}={value}"));
            }
        }
        _ => {}
    }
    overrides
}

fn yaml_value_to_string(value: &Value) -> Option<String> {
    match value {
        Value::Null => Some(String::new()),
        Value::Bool(value) => Some(value.to_string()),
        Value::Number(value) => Some(value.to_string()),
        Value::String(value) => Some(value.clone()),
        _ => None,
    }
}

fn read_sample_bytes(case: &Case) -> Vec<u8> {
    let archive_path = case.dir.join("sample.zip");
    let archive_bytes = fs::read(&archive_path)
        .unwrap_or_else(|error| panic!("unable to read {}: {error}", archive_path.display()));
    let mut archive = zip::ZipArchive::new(Cursor::new(archive_bytes))
        .unwrap_or_else(|error| panic!("unable to open {}: {error}", archive_path.display()));
    let mut entry = archive
        .by_name_decrypt(&case.metadata.sha256, ARCHIVE_PASSWORD.as_bytes())
        .unwrap_or_else(|error| {
            panic!(
                "unable to decrypt entry {} in {}: {error}",
                case.metadata.sha256,
                archive_path.display()
            )
        });
    let mut sample = Vec::new();
    entry.read_to_end(&mut sample).unwrap_or_else(|error| {
        panic!(
            "unable to read entry {} in {}: {error}",
            case.metadata.sha256,
            archive_path.display()
        )
    });
    assert!(
        !sample.is_empty(),
        "zip entry {} in {} is empty",
        case.metadata.sha256,
        archive_path.display(),
    );
    sample
}

#[derive(Debug, Serialize)]
struct PcodeModuleArtifact {
    project_index: usize,
    module_index: usize,
    module_name: String,
    module_kind: String,
    stream_name: String,
    stream_size: usize,
    stream_sha256: String,
    source_offset: usize,
    compiled_file: String,
    ir_file: String,
    cfg_file: String,
    compiled_size: usize,
    compiled_sha256: String,
    version: Option<u16>,
    vba_version: Option<u8>,
    big_endian: bool,
    is_64bit: bool,
    line_count: Option<usize>,
    line_table_offset: Option<usize>,
    pcode_start: Option<usize>,
    identifier_count: usize,
    lines: Vec<PcodeLineArtifact>,
    cfg: PcodeCfgArtifact,
    warnings: Vec<String>,
    pcode_procedures: Vec<PcodeProcedureArtifact>,
    source_procedures: Vec<PcodeSourceProcedureArtifact>,
}

#[derive(Debug, Serialize)]
struct PcodeCfgArtifact {
    procedure_count: usize,
    procedure_entry_count: usize,
    control_line_count: usize,
    block_count: usize,
    unowned_block_count: usize,
    reachable_block_count: usize,
    unreachable_block_count: usize,
    unresolved_runtime_edge_count: usize,
    edge_count: usize,
    resolved_edge_count: usize,
}

#[derive(Debug, Serialize)]
struct PcodeLineArtifact {
    index: usize,
    flags: u32,
    length: usize,
    extra: u16,
    relative_offset: Option<usize>,
    offset: Option<usize>,
}

#[derive(Debug, Serialize)]
struct PcodeSourceProcedureArtifact {
    line: usize,
    end_line: Option<usize>,
    name: String,
    kind: String,
    visibility: String,
    is_static: bool,
    parameters: Vec<PcodeSourceParameterArtifact>,
    return_type: Option<String>,
}

#[derive(Debug, Serialize)]
struct PcodeSourceParameterArtifact {
    name: String,
    mode: Option<String>,
    optional: bool,
    param_array: bool,
    typ: Option<String>,
}

#[derive(Debug, Serialize)]
struct PcodeProcedureArtifact {
    line: usize,
    operand: String,
    source_name: Option<String>,
    source_kind: Option<String>,
}

fn assert_pcode_artifacts_match(case: &Case) -> Result<(), String> {
    let include_debug = public_pcode_debug_artifacts_enabled();
    let expected = read_expected_pcode_artifacts(case, include_debug)?;
    let actual = build_case_pcode_artifacts(case, include_debug);
    assert_pcode_trace_has_no_public_marker_rendering(case, &actual)?;
    assert_eq!(
        actual.keys().collect::<Vec<_>>(),
        expected.keys().collect::<Vec<_>>(),
        "case {} p-code artifact file list",
        case.metadata.sha256
    );
    for (path, actual_bytes) in actual {
        let expected_bytes = expected
            .get(&path)
            .expect("file list assertion should ensure key exists");
        assert_eq!(
            &actual_bytes, expected_bytes,
            "case {} p-code artifact {}",
            case.metadata.sha256, path
        );
    }
    Ok(())
}

fn assert_expected_pcode_trace_markers_clean(case: Case) -> Result<(), String> {
    let expected = read_expected_pcode_artifacts(&case, false)?;
    assert_pcode_trace_has_no_public_marker_rendering(&case, &expected)
}

fn assert_pcode_trace_has_no_public_marker_rendering(
    case: &Case,
    artifacts: &BTreeMap<String, Vec<u8>>,
) -> Result<(), String> {
    let Some(trace_bytes) = artifacts.get("trace.txt") else {
        return Ok(());
    };
    let trace = std::str::from_utf8(trace_bytes).map_err(|error| {
        format!(
            "case {} p-code trace is not valid UTF-8: {error}",
            case.metadata.sha256
        )
    })?;
    for (index, line) in trace.lines().enumerate() {
        let Some(rendered) = line.split("Decompiled      , ").nth(1) else {
            continue;
        };
        if let Some(marker) = pcode_trace_rendering_public_marker(rendered) {
            return Err(format!(
                "case {} p-code trace line {} leaked public P-code marker {marker}: {}",
                case.metadata.sha256,
                index + 1,
                rendered
            ));
        }
    }
    Ok(())
}

fn pcode_trace_rendering_public_marker(rendered: &str) -> Option<&'static str> {
    if rendered.starts_with("db ") {
        return Some("raw db row");
    }
    if rendered.contains("id(0x") {
        return Some("unresolved id");
    }
    if rendered.contains("unresolved_type(") {
        return Some("unresolved type");
    }
    if rendered.to_ascii_lowercase().contains("fallback marker") {
        return Some("fallback marker");
    }
    let stale_prefixes = [
        "EndIf",
        "ExitSub",
        "ExitFunc",
        "ExitFor",
        "ExitDo",
        "OnError",
        "Label",
        "LineNum",
        "LoopUntil",
        "LoopWhile",
        "DoWhile",
        "DoUntil",
    ];
    stale_prefixes
        .iter()
        .any(|prefix| {
            rendered == *prefix
                || rendered
                    .strip_prefix(prefix)
                    .is_some_and(|rest| rest.starts_with(' '))
        })
        .then_some("stale opcode")
}

#[test]
fn pcode_trace_public_marker_guard_only_checks_trace_markers() {
    assert_eq!(
        pcode_trace_rendering_public_marker("EndIf"),
        Some("stale opcode")
    );
    assert_eq!(
        pcode_trace_rendering_public_marker("OnError handler"),
        Some("stale opcode")
    );
    assert_eq!(
        pcode_trace_rendering_public_marker("LoopUntil ready"),
        Some("stale opcode")
    );
    assert_eq!(
        pcode_trace_rendering_public_marker("value = id(0x1234)"),
        Some("unresolved id")
    );
    assert_eq!(
        pcode_trace_rendering_public_marker("new unresolved_type(0x1234)"),
        Some("unresolved type")
    );
    assert_eq!(
        pcode_trace_rendering_public_marker("db 00 ff"),
        Some("raw db row")
    );
    assert_eq!(
        pcode_trace_rendering_public_marker("trace fallback marker"),
        Some("fallback marker")
    );
    assert_eq!(
        pcode_trace_rendering_public_marker(
            "comment \" Create VBS launcher - With multiple fallback paths and self-repair\""
        ),
        None
    );
    assert_eq!(pcode_trace_rendering_public_marker("End If"), None);
    assert_eq!(
        pcode_trace_rendering_public_marker(
            "ShowWindow = (ShowWindow + \"  <Actions Context=\\'Author\\'>\")"
        ),
        None
    );
    assert_eq!(
        pcode_trace_rendering_public_marker("payload = \"dbe\""),
        None
    );
}

fn read_expected_pcode_artifacts(
    case: &Case,
    include_debug: bool,
) -> Result<BTreeMap<String, Vec<u8>>, String> {
    let pcode_dir = readable_pcode_artifact_dir(case);
    if !pcode_dir.exists() {
        return Ok(BTreeMap::new());
    }
    let mut files = BTreeMap::new();
    read_expected_pcode_artifact_dir(&pcode_dir, &pcode_dir, include_debug, &mut files).map_err(
        |error| {
            format!(
                "unable to read p-code artifact directory for {}: {error}",
                case.metadata.sha256
            )
        },
    )?;
    Ok(files)
}

fn read_expected_pcode_artifact_dir(
    root: &Path,
    dir: &Path,
    include_debug: bool,
    files: &mut BTreeMap<String, Vec<u8>>,
) -> std::io::Result<()> {
    for entry in fs::read_dir(dir)? {
        let entry = entry?;
        let path = entry.path();
        if path.is_dir() {
            read_expected_pcode_artifact_dir(root, &path, include_debug, files)?;
            continue;
        }
        let relative = path
            .strip_prefix(root)
            .expect("artifact path should be under pcode root")
            .to_string_lossy()
            .replace('\\', "/");
        if !include_debug && pcode_artifact_is_debug(&relative) {
            continue;
        }
        files.insert(relative, fs::read(path)?);
    }
    Ok(())
}

fn build_case_pcode_artifacts(case: &Case, include_debug: bool) -> BTreeMap<String, Vec<u8>> {
    let sample = read_sample_bytes(case);
    let runtime = DocumentRuntime::from_bytes(&case.metadata.sha256, &sample).ok();
    let project_codepage_hint = docu_core::analyze_document_bytes(&case.metadata.sha256, &sample)
        .ok()
        .and_then(|summary| summary.metadata.codepage);
    let vba_options = docu_core::vba::VbaExtractionOptions {
        project_codepage_hint,
    };
    let projects = docu_core::vba::extract_vba_projects_bytes_with_options(
        &case.metadata.sha256,
        &sample,
        &vba_options,
    )
    .unwrap_or_else(|error| {
        assert!(
            case.metadata.pcode_disassembly_modules.is_empty(),
            "cannot extract requested P-code modules for {}: {error}",
            case.metadata.sha256
        );
        Vec::new()
    });
    let mut files = BTreeMap::new();
    let mut pcode_trace = String::new();
    let mut missing_modules = case.metadata.pcode_disassembly_modules.clone();
    for (project_index, project) in projects.iter().enumerate() {
        let mut project_has_pcode = false;
        for (module_index, module) in project.modules.iter().enumerate() {
            let Some(pcode) = &module.pcode else {
                continue;
            };
            if !project_has_pcode {
                pcode_trace.push_str(&format!(
                    "{:<48} , {:<15} , project={} source={}\n",
                    "PCODE:project",
                    "Decode",
                    project_index + 1,
                    project.source_path
                ));
                project_has_pcode = true;
            }
            let prepared = prepare_module_pcode_artifacts(project, module, pcode, runtime.as_ref())
                .unwrap_or_else(|error| {
                    panic!(
                        "unable to decode p-code artifact for {} module {}: {error}",
                        case.metadata.sha256, module.name
                    )
                });
            prepared.validate_decoding().unwrap_or_else(|error| {
                panic!(
                    "strict p-code artifact validation failed for {}: {error}",
                    case.metadata.sha256
                )
            });
            let source_procedures = source_procedure_artifacts(&module.source);
            let source_labels_trusted = prepared.source_labels_trusted();
            if case
                .metadata
                .pcode_disassembly_modules
                .contains(&pcode.compiled_sha256)
            {
                missing_modules.remove(&pcode.compiled_sha256);
                assert!(
                    !pcode.identifier_table_readable,
                    "identifier table is now readable for {}",
                    module.name
                );
                pcode_trace.push_str(&format!(
                    "PCODE:{}: project identifier names unavailable; disassembly follows\n",
                    module.name
                ));
                pcode_trace.push_str(&prepared.render_disassembly());
            } else {
                pcode_trace.push_str(&prepared.render_decompiled_trace());
            }
            let runtime_trace = prepared.standalone_runtime_trace_text();
            if !runtime_trace.is_empty() {
                pcode_trace.push_str(&runtime_trace);
                pcode_trace.push('\n');
            }
            let file_stem = format!(
                "{:02}-{:02}-{}",
                project_index + 1,
                module_index + 1,
                artifact_name(&module.name)
            );
            let compiled_file = format!("modules/{file_stem}.bin");
            let disassembly_file = format!("modules/{file_stem}.disasm.txt");
            let ir_file = format!("modules/{file_stem}.ir.txt");
            let cfg_file = format!("modules/{file_stem}.cfg.txt");
            let strings_file = format!("modules/{file_stem}.strings.yml");
            let ids_file = format!("modules/{file_stem}.ids.yml");
            let meta_file = format!("modules/{file_stem}.meta.yml");
            let cfg = prepared.control_flow_summary();
            let metadata = PcodeModuleArtifact {
                project_index: project_index + 1,
                module_index: module_index + 1,
                module_name: module.name.clone(),
                module_kind: module.kind.label().to_string(),
                stream_name: module.stream_name.clone(),
                stream_size: module.stream_size,
                stream_sha256: module.stream_sha256.clone(),
                source_offset: module.source_offset,
                compiled_file: compiled_file.clone(),
                ir_file: ir_file.clone(),
                cfg_file: cfg_file.clone(),
                compiled_size: pcode.compiled_size,
                compiled_sha256: pcode.compiled_sha256.clone(),
                version: pcode.version,
                vba_version: pcode.vba_version,
                big_endian: pcode.big_endian,
                is_64bit: pcode.is_64bit,
                line_count: pcode.line_count,
                line_table_offset: pcode.line_table_offset,
                pcode_start: pcode.pcode_start,
                identifier_count: pcode.identifiers.len(),
                lines: pcode
                    .lines
                    .iter()
                    .map(|line| PcodeLineArtifact {
                        index: line.index,
                        flags: line.flags,
                        length: line.length,
                        extra: line.extra,
                        relative_offset: line.relative_offset,
                        offset: line.offset,
                    })
                    .collect(),
                cfg: pcode_cfg_artifact(&cfg),
                warnings: pcode.warnings.clone(),
                pcode_procedures: pcode_procedure_artifacts(
                    &prepared.procedure_start_operands(),
                    &source_procedures,
                    source_labels_trusted,
                ),
                source_procedures,
            };
            if include_debug {
                files.insert(compiled_file, pcode.compiled_bytes.clone());
                files.insert(disassembly_file, prepared.render_disassembly().into_bytes());
                files.insert(ir_file, prepared.render_lifted_ir().into_bytes());
                files.insert(
                    cfg_file,
                    prepared.render_control_flow_summary().into_bytes(),
                );
            }
            if include_debug && let Some(strings) = prepared.string_state_summary() {
                files.insert(
                    strings_file,
                    serde_yaml::to_string(&strings)
                        .expect("p-code string state artifact should serialize")
                        .into_bytes(),
                );
            }
            let id_references = prepared.id_references();
            if include_debug && let Some(ids) = &id_references {
                files.insert(
                    ids_file,
                    serde_yaml::to_string(&ids)
                        .expect("p-code id reference artifact should serialize")
                        .into_bytes(),
                );
            }
            if include_debug {
                files.insert(
                    meta_file,
                    serde_yaml::to_string(&metadata)
                        .expect("p-code module artifact metadata should serialize")
                        .into_bytes(),
                );
            }
        }
    }
    assert!(
        missing_modules.is_empty(),
        "requested P-code module was not found: {missing_modules:?}"
    );
    if !pcode_trace.is_empty() {
        files.insert("trace.txt".to_string(), pcode_trace.into_bytes());
    }
    files
}

fn public_pcode_debug_artifacts_enabled() -> bool {
    std::env::var(PCODE_DEBUG_ARTIFACTS_ENV).is_ok_and(|value| {
        matches!(
            value.trim().to_ascii_lowercase().as_str(),
            "1" | "true" | "yes" | "on"
        )
    })
}

fn pcode_artifact_is_debug(relative: &str) -> bool {
    relative.starts_with("modules/")
}

fn source_procedure_artifacts(source: &str) -> Vec<PcodeSourceProcedureArtifact> {
    if source.trim().is_empty() {
        return Vec::new();
    }
    let parsed = vba_macro::parse_module(source, &vba_macro::ParseOptions::default());
    parsed
        .items
        .into_iter()
        .filter_map(|item| {
            let vba_macro::ModuleItem::Procedure { procedure } = item else {
                return None;
            };
            Some(PcodeSourceProcedureArtifact {
                line: procedure.line,
                end_line: procedure.end_line,
                name: procedure.name,
                kind: source_procedure_kind(procedure.kind).to_string(),
                visibility: source_visibility(procedure.visibility).to_string(),
                is_static: procedure.is_static,
                parameters: procedure
                    .parameters
                    .into_iter()
                    .map(|parameter| PcodeSourceParameterArtifact {
                        name: parameter.name,
                        mode: parameter
                            .mode
                            .map(|mode| source_parameter_mode(mode).to_string()),
                        optional: parameter.optional,
                        param_array: parameter.param_array,
                        typ: parameter.typ,
                    })
                    .collect(),
                return_type: procedure.return_type,
            })
        })
        .collect()
}

fn pcode_procedure_artifacts(
    procedure_starts: &[(usize, u32)],
    source_procedures: &[PcodeSourceProcedureArtifact],
    source_labels_trusted: bool,
) -> Vec<PcodeProcedureArtifact> {
    let mut procedures = Vec::new();
    for (line, operand) in procedure_starts {
        let source = source_procedures.get(procedures.len());
        let source = source_labels_trusted.then_some(source).flatten();
        procedures.push(PcodeProcedureArtifact {
            line: *line,
            operand: format!("0x{operand:08x}"),
            source_name: source.map(|procedure| procedure.name.clone()),
            source_kind: source.map(|procedure| procedure.kind.clone()),
        });
    }
    if procedures.len() != source_procedures.len() {
        for procedure in &mut procedures {
            procedure.source_name = None;
            procedure.source_kind = None;
        }
    }
    procedures
}

fn pcode_cfg_artifact(summary: &vba_pcode::PcodeControlFlowSummary) -> PcodeCfgArtifact {
    let edge_count = summary.blocks.iter().map(|block| block.edges.len()).sum();
    let resolved_edge_count = summary
        .blocks
        .iter()
        .flat_map(|block| &block.edges)
        .filter(|edge| edge.target_block.is_some())
        .count();
    let procedure_entry_count = summary
        .procedures
        .iter()
        .filter(|procedure| procedure.entry_block.is_some())
        .count();
    let unowned_block_count = summary
        .blocks
        .iter()
        .filter(|block| block.procedure_index.is_none())
        .count();
    let reachable_block_count = summary
        .execution_plan
        .procedures
        .iter()
        .map(|procedure| procedure.reachable_blocks.len())
        .sum();
    let unreachable_block_count = summary.execution_plan.unreachable_blocks.len();
    let unresolved_runtime_edge_count = summary
        .execution_plan
        .procedures
        .iter()
        .map(|procedure| procedure.unresolved_edges.len())
        .sum();
    PcodeCfgArtifact {
        procedure_count: summary.procedures.len(),
        procedure_entry_count,
        control_line_count: summary.controls.len(),
        block_count: summary.blocks.len(),
        unowned_block_count,
        reachable_block_count,
        unreachable_block_count,
        unresolved_runtime_edge_count,
        edge_count,
        resolved_edge_count,
    }
}

fn source_procedure_kind(kind: vba_macro::ProcedureKind) -> &'static str {
    match kind {
        vba_macro::ProcedureKind::Sub => "sub",
        vba_macro::ProcedureKind::Function => "function",
        vba_macro::ProcedureKind::PropertyGet => "property_get",
        vba_macro::ProcedureKind::PropertyLet => "property_let",
        vba_macro::ProcedureKind::PropertySet => "property_set",
    }
}

fn source_visibility(visibility: vba_macro::Visibility) -> &'static str {
    match visibility {
        vba_macro::Visibility::Public => "public",
        vba_macro::Visibility::Private => "private",
        vba_macro::Visibility::Friend => "friend",
        vba_macro::Visibility::Default => "default",
    }
}

fn source_parameter_mode(mode: vba_macro::ast::ParameterMode) -> &'static str {
    match mode {
        vba_macro::ast::ParameterMode::ByVal => "by_val",
        vba_macro::ast::ParameterMode::ByRef => "by_ref",
    }
}

fn write_case_pcode_artifacts(case: &Case, artifacts: BTreeMap<String, Vec<u8>>) {
    let pcode_dir = writable_pcode_artifact_dir(case);
    if pcode_dir.exists() {
        fs::remove_dir_all(&pcode_dir).unwrap_or_else(|error| {
            panic!(
                "unable to remove stale p-code artifacts for {}: {error}",
                case.metadata.sha256
            )
        });
    }
    remove_legacy_pcode_artifacts(case);

    if artifacts.is_empty() {
        return;
    }

    fs::create_dir_all(pcode_dir.join("modules")).unwrap_or_else(|error| {
        panic!(
            "unable to create p-code artifacts directory for {}: {error}",
            case.metadata.sha256
        )
    });
    for (relative, bytes) in artifacts {
        let path = pcode_dir.join(&relative);
        if let Some(parent) = path.parent() {
            fs::create_dir_all(parent)
                .unwrap_or_else(|error| panic!("unable to create {}: {error}", parent.display()));
        }
        fs::write(&path, bytes)
            .unwrap_or_else(|error| panic!("unable to write {}: {error}", path.display()));
    }
}

fn readable_pcode_artifact_dir(case: &Case) -> PathBuf {
    let current = case.dir.join(VBA_PCODE_DIR);
    if current.exists() || !case.dir.join(LEGACY_PCODE_DIR).exists() {
        current
    } else {
        case.dir.join(LEGACY_PCODE_DIR)
    }
}

fn writable_pcode_artifact_dir(case: &Case) -> PathBuf {
    case.dir.join(VBA_PCODE_DIR)
}

fn remove_legacy_pcode_artifacts(case: &Case) {
    let legacy = case.dir.join(LEGACY_PCODE_DIR);
    if legacy.exists() {
        fs::remove_dir_all(&legacy).unwrap_or_else(|error| {
            panic!(
                "unable to remove legacy p-code artifacts for {}: {error}",
                case.metadata.sha256
            )
        });
    }
}

fn artifact_name(value: &str) -> String {
    let sanitized = value
        .chars()
        .map(|ch| {
            if ch.is_ascii_alphanumeric() || matches!(ch, '-' | '_') {
                ch
            } else {
                '_'
            }
        })
        .collect::<String>();
    let trimmed = sanitized.trim_matches('_');
    if trimmed.is_empty() {
        "module".to_string()
    } else {
        trimmed.to_string()
    }
}

fn load_cases() -> Vec<Case> {
    let root = public_root();
    assert!(
        root.is_dir(),
        "public corpus is missing: {}",
        root.display()
    );
    let filter = std::env::var(PUBLIC_CASE_FILTER_ENV).ok();
    let mut cases = fs::read_dir(&root)
        .unwrap_or_else(|error| {
            panic!(
                "unable to read public document corpus directory {}: {error}",
                root.display()
            )
        })
        .filter_map(|entry| {
            let entry =
                entry.unwrap_or_else(|error| panic!("unable to read public corpus entry: {error}"));
            let path = entry.path();
            if !path.is_dir() {
                return None;
            }
            let name = entry.file_name().to_string_lossy().into_owned();
            if !is_sha256(&name) {
                return None;
            }
            if filter
                .as_deref()
                .is_some_and(|filter| !name.contains(filter))
            {
                return None;
            }
            let case = load_case(path, name);
            assert!(
                case.dir.join("sample.zip").is_file(),
                "sample.zip is missing in {}",
                case.dir.display()
            );
            Some(case)
        })
        .collect::<Vec<_>>();
    cases.sort_by(|left, right| left.metadata.sha256.cmp(&right.metadata.sha256));
    assert!(
        !cases.is_empty(),
        "no public cases selected; check DOCU_TEST_CASE"
    );
    cases
}

fn load_case(dir: PathBuf, dir_sha256: String) -> Case {
    let metadata_path = dir.join("case.yml");
    let metadata_text = fs::read_to_string(&metadata_path)
        .unwrap_or_else(|error| panic!("unable to read {}: {error}", metadata_path.display()));
    let metadata: CaseMetadata = serde_yaml::from_str(&metadata_text)
        .unwrap_or_else(|error| panic!("unable to parse {}: {error}", metadata_path.display()));
    assert_eq!(
        metadata.sha256,
        dir_sha256,
        "case.yml sha256 must match directory name for {}",
        dir.display(),
    );
    Case { dir, metadata }
}

fn public_root() -> PathBuf {
    Path::new(env!("CARGO_MANIFEST_DIR"))
        .join("tests")
        .join("public")
}

fn is_sha256(value: &str) -> bool {
    value.len() == 64 && value.as_bytes().iter().all(u8::is_ascii_hexdigit)
}

fn run_cases_parallel<F, R>(cases: Vec<Case>, worker: F) -> Vec<R>
where
    F: Fn(Case) -> R + Send + Sync + 'static,
    R: Send + 'static,
{
    let jobs = test_jobs().max(1).min(cases.len().max(1));
    if jobs == 1 || cases.len() <= 1 {
        return cases.into_iter().map(worker).collect();
    }

    let worker = Arc::new(worker);
    let mut buckets = vec![Vec::new(); jobs];
    for (index, case) in cases.into_iter().enumerate() {
        buckets[index % jobs].push(case);
    }

    let mut handles = Vec::new();
    for bucket in buckets {
        if bucket.is_empty() {
            continue;
        }
        let worker = Arc::clone(&worker);
        handles.push(thread::spawn(move || {
            bucket
                .into_iter()
                .map(|case| worker(case))
                .collect::<Vec<_>>()
        }));
    }

    let mut results = Vec::new();
    for handle in handles {
        results.extend(handle.join().expect("public corpus worker panicked"));
    }
    results
}

fn test_jobs() -> usize {
    std::env::var("DOCU_TEST_JOBS")
        .ok()
        .and_then(|value| value.parse::<usize>().ok())
        .filter(|value| *value > 0)
        .unwrap_or_else(|| {
            thread::available_parallelism()
                .map(usize::from)
                .unwrap_or(1)
        })
}
