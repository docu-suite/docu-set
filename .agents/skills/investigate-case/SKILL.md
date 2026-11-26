---
name: investigate-case
description: Triage a document or corpus sample, establish a parser or emulation defect, and add a justified regression case without executing malware. Use for sample hashes, suspect CVE labels, and collection-inspection candidates.
---

# Investigate one mechanism

1. Read AGENTS.md, README.md safety guidance, and tests/README.md. Identify the sample's hash, format, and the behavior to verify.
2. Start with a static summary from the parent suite: `cargo run --locked --manifest-path docu-set/Cargo.toml --bin inspect_case -- <sha> --summary-json`. Without `--summary-json`, the default path expects a workbook. Use `--help` for targeted CFB or workbook inspection. For arbitrary directories use `inspect_collection`.
3. Keep temporary analysis separate from accepted snapshots. Locate the first structural or runtime divergence, including nested object ownership. Do not execute or fetch a reported payload.
4. Check public specifications and writeups. Compare tools only as black boxes. A vendor label, CLSID, or generic violation is not proof of an exact CVE.
5. Reject duplicate noise or irrelevant input. Add one representative case only if it proves a distinct mechanism, with sample-specific provenance and an explanation of the coverage value.
6. Fix the owning suite layer and add an inert unit/generated fixture where possible. Keep root and child document passwords in the hash-keyed map.
7. Use the review-snapshots skill to regenerate narrowly, inspect differences, and validate. Report residual uncertainty explicitly; do not broaden heuristics just to match an external verdict.
