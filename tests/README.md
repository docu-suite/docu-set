# Public test samples

Run the commands in this guide from the parent `docu/` checkout, not from `docu-set/`. Read the [handling warning](../README.md) before obtaining sample files.

## Case layout

Each directory under `docu-set/tests/public/` is named for the SHA-256 of the original document.

| Path inside the case | Contents |
| --- | --- |
| `case.yml` | Sample identity, reason for inclusion, provenance, and optional analysis settings. |
| `sample.zip` | One entry named exactly for the SHA-256. The archive password is `infected`; this is separate from any password needed by the document. |
| `file-info.yml` | Recursive static findings. Snapshots use compact YAML **with byte offsets** where available (like `docu-file --strict --offsets`, not `--full`). |
| `trace.txt` | Unified whole-document emulation trace, including transitions between macro runtimes. |
| `vba-macro/` | Optional extracted source in `scripts/`, parser snapshot in `ast.yml`, and isolated source trace in `trace.txt`. |
| `vba-pcode/trace.txt` | Compiled VBA P-code trace, when applicable. The corpus harness checks this alongside the two root snapshots. |

XLM execution appears in the root trace. `xlm-macro/` is reserved for optional side artifacts; the public XLM smoke check does not generate a per-case trace. Embedded objects are generally represented by their metadata and findings rather than additional raw files.

## Case metadata

- Set `sha256`, `format`, and a `description` that explains what the case demonstrates. Optional `references` identify this sample, its generator, or an article naming it. General vulnerability references belong with the detector.
- For encrypted documents, map each raw document's SHA-256 to its password in `passwords`, including the root document when needed.
- Set `vba_entrypoints` or `xlm_start_point` to override entry selection in the unified trace. `vba_execution_source` accepts `auto`, `source`, or `pcode`. The isolated source-VBA harness reads `emulator_entrypoints` instead.
- When a recovered module has no project identifier names, `pcode_disassembly_modules` can select its compiled SHA-256 for an instruction listing instead of pseudocode. Document the missing evidence in the case description. Strict instruction validation and snapshot comparison still apply.
- Use `environment` or `day` for simulated host values. Available limits include `max_emulation_steps` for XLM, `max_vba_steps`, and `max_vba_loop_iterations`.
- Public tests enable document `strict` mode for static parsing and emulation input. Incomplete P-code decoding fails strict processing; an unresolved runtime value is not a decoder error. The separate `strict_semantics` check defaults to true for XLM. Set it to false only when the description explains the malformed or unsupported behavior under review.

## Checking and regenerating snapshots

To compare existing snapshots without rewriting them:

```sh
cargo test --locked --manifest-path docu-set/Cargo.toml --test public
```

After an intentional change, select the case first. Set `DOCU_TEST_CASE` to its SHA-256 (or a unique substring); an empty match fails. For example, in PowerShell use `$env:DOCU_TEST_CASE = '<sha256>'`. Set `DOCU_TEST_JOBS=1` for serial case processing.

Choose the writer for the affected artifact. For example, to regenerate only static output:

```sh
cargo test --locked --manifest-path docu-set/Cargo.toml --test public generate_public_file_info_snapshots -- --ignored --exact --nocapture
```

| Test name for the same command | What it writes |
| --- | --- |
| `generate_public_file_info_snapshots` | Root `file-info.yml` only. |
| `generate_public_trace_snapshots` | Root `trace.txt` only. |
| `generate_public_pcode_artifacts` | P-code artifacts only. |
| `generate_public_document_snapshots` | Root static report, unified trace, and P-code artifacts. Does not regenerate source-VBA artifacts. |

Never run all ignored tests together. Review the diff inside `docu-set`, then compare the selected case without running unrelated tests:

```sh
cargo test --locked --manifest-path docu-set/Cargo.toml --test public public_document_traces_match -- --exact
```

Keep `DOCU_TEST_CASE` set for this command. The filter applies to tests that enumerate the corpus, not to standalone regressions with fixed sample hashes. Unset it before a full run (PowerShell: `Remove-Item Env:DOCU_TEST_CASE`).

For source-VBA scripts, ASTs, and isolated traces, use the exact check or regeneration command in the [VBA fixture guide](https://github.com/docu-suite/docu/blob/master/vba-macro/tests/README.md#rust-checks). The separate XLM check loads and analyzes public workbooks; it does not compare golden traces:

```sh
cargo test --locked -p xlm-macro --test corpus public_xlm_cases_are_processable -- --ignored --exact
```

## Reviewing a case

Start with the claim in `case.yml`. Find the object, field, or trace event that supports it. Check both additions and losses: a missing host action, a new warning, or an exact entrypoint becoming inferred can all matter even when regeneration succeeds. Preserve evidence of recovery and uncertainty. A matching snapshot alone does not prove the analysis is correct.

Add a case for a distinct finding, parser behavior, or regression, not for its position in a triage queue. Use a synthetic fixture in the owning crate when it can express the same mechanism. The [case investigation](../.agents/skills/investigate-case/SKILL.md) and [snapshot review](../.agents/skills/review-snapshots/SKILL.md) skills describe those workflows.
