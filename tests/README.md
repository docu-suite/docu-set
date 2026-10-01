# Public Test Samples

This collection stores public or article-backed sample bodies shared by the suite-level public harness and format-specific asset checks.

Every public case stores the original body in `sample.zip`. `file-info.yml` is the static document inventory and top-level summary, and `trace.txt` is the unified dynamic `docu-emul` trace. For XLM samples this means executed cells are rendered with the `XLM:<cell>` prefix, and cross-surface behavior can appear in one ordered trace. The trace schema is defined in `docu/proto/docu/trace.proto`; the text file is the review-friendly projection of that model.

Public `file-info.yml` snapshots are generated in detailed mode and keep byte locator fields such as object offsets, VBA source offsets, P-code table offsets, and OneNote binding offsets. Normal `docu-file` CLI output hides those fields unless `--offsets` is passed, because offsets are mostly useful for parser debugging and external-tool comparison. Normal `docu-emul` CLI output is trace-only.

If a sample contains VBA, source-side assets live under `vba-macro/`: extracted modules in `vba-macro/scripts/`, parser snapshot `vba-macro/ast.yml`, and the isolated source VBA emulator trace in `vba-macro/trace.txt`. Compiled VBA P-code artifacts live under `vba-pcode/`. These side artifacts are checked by their format crates, but root `trace.txt` remains the unified whole-document trace.

Layout:

```text
docu-set/tests/public/<sha256>/
  case.yml
  sample.zip # encrypted archive containing exactly one <sha256> entry
  file-info.yml # static parts/streams/projects/forms inventory
  trace.txt  # unified dynamic docu-emul trace
  vba-macro/ # source VBA assets, for VBA cases
    scripts/
    ast.yml
    trace.txt
  vba-pcode/ # compiled VBA P-code artifacts, for P-code cases
    trace.txt
  xlm-macro/ # reserved for XLM-specific side artifacts when needed
```

`sample.zip` contains one entry named exactly `<sha256>` and uses archive password `infected`. Public tests read and decrypt the entry in memory.

`case.yml` should include:

- `sha256`: original body SHA-256 and directory name.
- `format`: short source format label.
- `description`: why the sample is useful for the suite.
- Optional `references`: links to the concrete sample, its generator, or an article identifying it. Leave absent or empty when no public reference is available; do not invent provenance. General vulnerability references belong in the detector code, not every case.
- Optional emulation controls such as `vba_entrypoints`, `xlm_start_point`, `passwords`, `environment`, `max_emulation_steps`, `max_vba_steps`, `vba_execution_source`, and `strict_semantics`. `vba_execution_source` may be `auto`, `source`, or `pcode`; use `pcode` only when the case should force compiled VBA P-code to drive the shared trace.
- `passwords` is a SHA-256-to-password map. Store root document passwords under the root sample hash and embedded document passwords under the embedded raw object hash.
- Public tests run document `strict` mode for both static `file-info.yml` generation and dynamic `trace.txt` generation. Strict mode fails when parser, extractor, structure, or runtime input-preparation code would otherwise guess, skip, or silently synthesize output for an unknown/unimplemented construct. Documented malware-tolerant recovery paths are allowed, but their warnings should remain visible in `file-info.yml` or `trace.txt`.
- Incomplete P-code decoding also fails document `strict` processing and isolated P-code artifact generation, even if entrypoint selection would skip the affected procedure. Unresolved host state remains an explicit partial evaluation, not a decoder error.
- `strict_semantics` is separate from document `strict` mode. It defaults to `true` and currently controls XLM evaluator semantic diagnostics. Set it to `false` only for a documented malformed or unsupported macro-semantics case that must stay in the corpus before the evaluator is complete.

Run unified public cases:

```sh
cargo test --manifest-path docu-set/Cargo.toml --test public
```

Public corpus and snapshot tests run independent cases in parallel by default. Set `DOCU_TEST_JOBS=1` to force serial execution while debugging one suspicious failure, or set it to a smaller number when memory pressure is more important than wall-clock speed. Set `DOCU_TEST_CASE=<sha-prefix>` to select public document, VBA, or XLM cases. A missing corpus, missing selected sample, or empty selection is an error, not a successful check.

Regenerate unified public `file-info.yml` and `trace.txt` after intentional structure or emulation/reporting changes:

```sh
cargo test --manifest-path docu-set/Cargo.toml --test public generate_public_document_snapshots -- --ignored --nocapture
```

Run VBA public parser asset checks:

```sh
cargo test -p vba-macro --test public public_parser_snapshots_match -- --ignored --exact
cargo test -p vba-macro --test public public_emulator_traces_match -- --ignored --exact
```

Regenerate public VBA extracted scripts and parser snapshots after intentional extraction/parser changes:

```sh
cargo test -p vba-macro --test public generate_public_extracted_scripts -- --ignored --nocapture
cargo test -p vba-macro --test public generate_public_parser_snapshots -- --ignored --nocapture
```

Run the XLM public smoke check:

```sh
cargo test -p xlm-macro --test corpus public_xlm_cases_are_processable -- --ignored --exact
```

## Candidate Workflow

Triage output is only a queue, not a request to add every file. Work each candidate with errors, anomalies, timeouts, or unusually noisy output through this loop:

1. Generate temporary output from the raw file or copied triage sample. Do not add it to the corpus yet.
2. Inspect the output and document structure. Decide whether the file is valid enough to prove a real bug or distinct coverage value. If it is junk, unsupported non-Office data, an invalid document, or duplicate noise without a new mechanism, stop and leave it out of the corpus.
3. If it proves a bug, add exactly one representative public case with a `description` explaining the parser/evaluator/format-trick value. Generate initial snapshots even if they still show the current failure, so the failing behavior is visible while fixing.
4. Research the surrounding document flow before patching. Prefer fixing the deeper parser, loader, evaluator, or control-flow bug over adding a sample-shaped workaround.
5. Regenerate the affected case and then the coherent public snapshot set. Review changed `file-info.yml` and `trace.txt` files; changed flags, warnings, and recovered structure are behavior changes.
6. Add a generated fixture when the mechanism can be represented as synthetic XLM or VBA inputs. Use Rust unit tests for internal parser/loader pieces that cannot naturally live in a document fixture.
7. Finish by running the relevant marker scans and targeted crate tests.

Use `inspect_collection` for arbitrary directories of candidate files. It writes ranked TSV output for static structure, unified trace signals, CLSIDs, host actions, DDE indicators, embedded objects, warnings, and parser/runtime errors. Re-run collection inspection after fixes so already-covered samples fall out of the error/limit queue.

## Reviewing Cases Processing Results

Case outputs are the review surface for almost everything the suite can produce:

1. Static structure and inventory in `file-info.yml`.
2. Extracted side artifacts, such as:
   - VBA Macro: raw source in `vba-macro/scripts/`, parsed AST in `vba-macro/ast.yml`, isolated source emulation in `vba-macro/trace.txt`.
   - VBA P-code: compiled-code emulation in `vba-pcode/trace.txt`.
   - XLM Macro: isolated XLM emulation in `xlm-macro/trace.txt`.
3. Unified document dynamic execution in root `trace.txt`.

The corpus intentionally does not unpack every embedded object as a raw file, to keep the repository as small as possible. Embedded object hashes, offsets, types, and ownership metadata should be visible in `file-info.yml`; extracted source code and p-code artifacts are stored only when they are useful review targets.

When adding a case or changing processing code, review outputs for two classes of evidence:

1. Expected evidence: the specific thing the case exists to prove, such as a payload action in `trace.txt`, a recovered VBA module, a DDE field, an OLE object, an exploit flag, or a precise parser warning.
2. Wrong-looking evidence: markers that usually mean incomplete parsing, rendering, or emulation, such as `error`, `unknown`, `unsupported`, `SemanticViolation`, stale opcode/id forms, unexpected `RuntimeWarning`, or a final payload stuck inside low-fidelity `PartialEvaluation` text.

Strict processing makes this less dependent on manual eye-checking, but it does not replace review. Public tests enable document `strict` mode by default for both static parsing (`file-info.yml`) and dynamic emulation (`trace.txt`). Public tests also enable macro `strict_semantics` by default for macro semantic diagnostics. A case should opt out only when its `description` explains why the malformed or unsupported behavior must stay visible.
