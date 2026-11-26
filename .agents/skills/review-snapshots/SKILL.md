---
name: review-snapshots
description: Regenerate and review docu-set structure, unified trace, and macro side artifacts after an intentional analysis change. Use when changing case metadata or accepting new parser, emulator, or reporting output.
---

# Review evidence, not just text

1. Read the [case and snapshot guide](../../../tests/README.md). State what should change and select cases with `DOCU_TEST_CASE`; bound workers with `DOCU_TEST_JOBS` when needed.
2. Run the exact regeneration function for the affected artifact from the documented commands. Never run all ignored tests. Do not lower strict settings to obtain new reference output.
3. Review every changed `file-info.yml` and root `trace.txt`, plus relevant `vba-macro/`, `vba-pcode/`, or `xlm-macro/` artifacts. Check lost evidence as carefully as new evidence.
4. Confirm the motivating finding remains present, ownership is correct, and inferred flow is not presented as an exact Office entrypoint. Inspect changed warnings, flags, limits, unresolved values, and partial evaluation.
5. Run comparison tests against the proposed output and targeted tests in the owning crate. Clear `DOCU_TEST_CASE` for a full run. Broaden corpus verification for shared behavior changes only after the narrow result is understood.
6. Report cases and commands checked, intentional changes, and unresolved regressions. Do not commit unrelated regenerated artifacts or treat a green snapshot comparison as an independent oracle.
