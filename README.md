# docu-set

`docu-set` is the companion corpus for [docu](https://github.com/docu-suite/docu). Each [public case](tests/public/) pairs a document with saved analysis results. You can read its `case.yml`, `file-info.yml`, and `trace.txt` on GitHub without downloading the sample.

To reproduce the current snapshots, use [docu commit `5fc9115`](https://github.com/docu-suite/docu/commit/5fc911515d21fac5eadd720a93b5fbb50bc91455).

> [!CAUTION]
> This repository contains real malware. Antivirus software may block or quarantine both samples and extracted artifacts. Use an isolated research environment. Any necessary, narrowly scoped exclusions are the operator's decision; never disable protection on a general-purpose workstation or let a tool change antivirus settings. Do not execute corpus macros, payloads, or commands shown in traces.

## Local setup

Use Rust 1.99 or newer. The corpus tools depend on the local suite crates. Clone the repositories in this order:

```sh
git clone https://github.com/docu-suite/docu.git
cd docu
git clone https://github.com/docu-suite/docu-set.git docu-set
```

Run the commands below from the parent `docu/` checkout. The parent ignores `docu-set/`; use `git -C docu-set status` to review corpus changes.

## Inspecting cases

For example, inspect the saved VBA stomping case in static mode, or run the corpus comparisons:

```sh
cargo run --locked --manifest-path docu-set/Cargo.toml --bin inspect_case -- e52c64d6ae0b0d46d3209697fac915754c5918577c5d1a15d814cc151b4ed121 --summary-json
cargo test --locked --manifest-path docu-set/Cargo.toml --test public
```

`inspect_case` accepts a case hash, case directory, or file path. Use `--summary-json` for static analysis of any supported document; the default inspection is workbook-specific. With `--strict-static`, the JSON can contain a parse error rather than a summary. Do not share output produced with `--include-sample`: it includes the original bytes.

| Tool | Role |
| --- | --- |
| `inspect_collection` | Rank candidate files from a directory and write TSV reports. |
| `corpus_function_inventory` | Summarize XLM function usage; `--interesting` selects unknown, unhandled, or arity-mismatched functions. |
| `add_corpus_case` | Create a case from a raw document. The initial report files are placeholders until you generate snapshots. |
| `pack_public_raw_samples` | Maintenance only: replace each matching case's `sample.zip` with an archive of its loose hash-named file, then delete that loose file. Not part of normal setup or testing. |

See the [case and snapshot guide](tests/README.md) for metadata, exact regeneration commands, and review criteria. The [suite contributor guide](https://github.com/docu-suite/docu/blob/master/CONTRIBUTING.md) covers engine builds and tests that do not require the corpus.
