# docu-set

`docu-set` is the public corpus and corpus tooling companion for `docu`. It is intentionally kept outside the main repository history because samples and generated review artifacts are large and may trigger antivirus products.

This repository contains malicious samples and generated artifacts derived from them. Antivirus software will likely detect, quarantine, or block files in this tree. Use an isolated research environment; any necessary, narrowly scoped exclusions must be configured deliberately by its operator before cloning. Do not disable protection on a general-purpose workstation, and never execute corpus macros or payloads. The tools and agents must not change antivirus settings automatically.

Expected checkout layout for local development:

```text
docu/
  docu-set/
    tests/public/
```

Use Rust 1.99 or newer and clone the [main suite](https://github.com/docu-suite/docu) first. Setup and self-contained checks are documented in its CONTRIBUTING.md; corpus metadata and regeneration commands are in [tests/README.md](tests/README.md).

Code roles:

- `docu` and sibling crates own parsers, emulators, report models, and reusable CLI/library APIs.
- `docu-set` owns public case layout, `case.yml`, `sample.zip`, generated corpus artifacts, regeneration tests, and corpus inspection tools.
- Synthetic generated fixtures stay in the language crates because they are parser/evaluator fixtures rather than public sample cases.

Useful commands from the main `docu` checkout:

```sh
cargo run --manifest-path docu-set/Cargo.toml --bin inspect_case -- <sha256>
cargo run --manifest-path docu-set/Cargo.toml --bin add_corpus_case -- <file>
cargo run --manifest-path docu-set/Cargo.toml --bin corpus_function_inventory -- --interesting
cargo run --manifest-path docu-set/Cargo.toml --bin inspect_collection -- <root>
cargo run --manifest-path docu-set/Cargo.toml --bin pack_public_raw_samples
cargo test --manifest-path docu-set/Cargo.toml --test public
```

`inspect_case --summary-json` inspects any supported document without emulation. Add `--strict-static` to reject strict parsing failures, or `--include-sample` to include the original bytes as base64 for in-memory cross-runtime comparisons. That export contains the actual sample; do not publish it as a website fixture.

The main repository ignores this directory. Run `git status` inside `docu-set` when reviewing corpus changes.
