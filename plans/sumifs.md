# Plan: support `SUMIFS` (#1110)

Modeled on the `SUMIF` work in #1103 / PR #1112 (commits `6b37eda`, `ee9700d`,
`ae353a3`, `0d30f4c`, `65335d3`, `65e8749`). Same three layers, same order,
same TDD rhythm: a shared `core/` reduction first, then the evaluator, then
inverted-tree export, then live-Excel parity.

```text
SUMIFS(sum_range, criteria_range1, criteria1, [criteria_range2, criteria2], ...)
```

## Excel semantics to match

Most of the matching rules come from `SUMIF`. Two rules are different, and they
make `SUMIFS` *simpler* than `SUMIF`:

| Behaviour | `SUMIF` (shipped) | `SUMIFS` (this plan) |
| --- | --- | --- |
| Argument order | `range, criteria, [sum_range]` | `sum_range` first, then 1–127 `(criteria_range, criteria)` pairs |
| `sum_range` omitted | defaults to `range` | required |
| Shape mismatch | Excel resizes from top-left → we fail closed (`NotImplementedError` / `InvertedTreeExportError`, #1113) | Excel returns `#VALUE!`, with **no resizing**, so precedents equal the syntactic references. We return `#VALUE!` too. |
| Row matches when | the one criterion matches | **every** criterion matches its own range at the same `(row, col)` (AND) |
| Values added | real numbers only; text (incl. `"3"`), bools and blanks skipped | same |
| Errors | ignored in unmatched rows; propagate from a matched sum cell | same: an error in *any* criteria range just fails to match unless the criterion matches errors (`"<>x"`, `"#N/A"`), as `_value_matches_criteria` already does |
| Criteria syntax | `COUNTIF` matcher (operators, wildcards, `"<>"` vs text, error literals) | same matcher, unchanged |

Because a mismatch returns `#VALUE!` instead of resizing, `SUMIFS` does **not**
depend on #1113, and the graph builder needs no change: every reference
argument is already a real precedent.

### Facts to confirm in live Excel before relying on them

These go into the parity test (step 5). Write the test early, run it on a
machine with Excel, and adjust the core tests if Excel disagrees:

1. A shape mismatch between `sum_range` and any `criteria_rangeN` (including
   the same size in a different orientation, e.g. `A1:A4` vs `B1:E1`) gives
   `#VALUE!`.
2. Error-valued criteria (`=SUMIFS(B1:B3, A1:A3, NA())`) propagate the error,
   as with `SUMIF`.
3. Order of checks: if the shapes mismatch *and* the criteria is an error,
   which error wins?
4. Two pairs can share one criteria range (`SUMIFS(C:C, A:A, ">1", A:A, "<5")`,
   a range test).
5. Single-cell ranges (`SUMIFS(B1, A1, 1)`) behave as 1×1.

## Step 1: core reduction (`feat(core): add sumifs_cells criteria reduction`)

**File:** `excel_grapher/core/math_funcs.py` (next to `sumif_cells`; export it in `__all__`).

```python
def sumifs_cells(
    sum_range: CellValue,
    *criteria_pairs: CellValue,
) -> float | XlError: ...
```

- Validate the arity: an even number of pairs, at least one, else
  `XlError.VALUE`. Excel rejects these at entry, so this is only a safeguard.
- If any criterion is an `XlError`, return it (subject to fact 3).
- Wrap `sum_range` and each criteria range with `_as_grid`. If any shape
  differs from `sum_range`'s, return `XlError.VALUE`. Do **not** raise, unlike
  `SUMIF`.
- For each flat index, short-circuit through the pairs with
  `all(_value_matches_criteria(grid.at_flat(i), crit) ...)`. Read the sum cell
  only once every pair matches, so lazy `Range` cells in unmatched rows are
  never resolved. This follows the "avoid double reads" fix in `65335d3`.
- Add the matched value only if it is a real number and not a `bool`. Return a
  matched `XlError` at once.
- Refactor: pull the per-row "add if real number, propagate if error" step out
  of `sumif_cells` into a small private helper that both functions share. Leave
  `sumif_cells`'s public behaviour unchanged. Factor out the matching step too
  (`_rows_matching_all(grids, criteria) -> Iterator[int]`), so that
  `COUNTIFS` / `AVERAGEIFS` later need only a few lines.

**Tests:** `tests/unit/core/test_sumifs.py`, mirroring `test_sumif.py`:

- the basic two-pair AND match; a single pair equal to `SUMIF` with the
  arguments reordered (a property-style check over the `SUMIF` cases)
- no match → `0.0`
- text, wildcard, `"<>"`, comparison operators, and error-literal criteria (parametrized)
- errors in unmatched rows are ignored, in the sum range and in every criteria range
- an error in a matched sum cell propagates
- an error-valued criterion propagates
- matched text, bool and blank sum cells are skipped
- blank criteria cells match `""` criteria
- scalar (1×1) arguments and flat tuples from exports
- a shape mismatch between `sum_range` and any criteria range, including a
  transposed one → `XlError.VALUE` (parametrized over which pair mismatches)
- the same range used in two pairs
- laziness: a `Range` whose resolver counts calls shows that sum cells in
  unmatched rows are never read, and that later criteria ranges are not read
  for rows an earlier pair rejected
- bad arity → `XlError.VALUE`

## Step 2: evaluator (`feat(evaluator): support SUMIFS`)

Use the same touch points as `ee9700d`:

| File | Change |
| --- | --- |
| `core/excel_function_meta.py` | `GRID_RANGE_ARG_INDICES["SUMIFS"] = frozenset({0} \| set(range(1, 255, 2)))`. Only `sum_range` and the odd (criteria range) indices stay lazy `Range`; criteria arguments resolve to scalars. Do not use `_ALL_ARGS`: it stops at 32, and it would leave criteria as ranges. |
| `evaluator/evaluator.py` | Add `"SUMIFS"` to the criteria-consumer set that skips the AST error precheck (next to `COUNTIF` / `AVERAGEIF` / `SUMIF`, around line 120). |
| `runtime/math.py` | `xl_sumifs(sum_range, *criteria_pairs) -> float \| XlError`, added to `__all__`. |
| `exporter/export_runtime/math.py` | `xl_sumifs` wrapper using `raise_if_sentinel_float`, added to `__all__`. |
| `evaluator/functions/__init__.py` | Import it and register `"SUMIFS": xl_sumifs`. |

**Tests:**

- `tests/unit/evaluator/test_sumifs_evaluator.py`, mirroring
  `test_sumif_evaluator.py` and parametrized over `shaped` (the AST and
  shape-compiled paths): a two-pair match, errors in unmatched rows, a matched
  error propagating, and a mismatch returning `#VALUE!` (not raising).
- `tests/unit/exporter/test_export_runtime_boundary.py`: check that
  `emit_export_runtime({"xl_sumifs"})` carries its core helpers and raises
  `XlErrorException` on a matched error, as
  `test_export_sumif_runtime_sums_and_raises_on_matched_error` does.

## Step 3: inverted-tree export (`feat(export): lower SUMIFS in inverted-tree exports`)

**`exporter/inverted_tree/ast_emit.py`:**

- Dispatch `if name == "SUMIFS": return _emit_sumifs(node, ctx)` next to `SUMIF`.
- `_emit_sumifs` checks the arity (odd and ≥ 3, else `_host_export_error`).
  Lower `sum_range` and every odd argument with `_emit_criteria_range`, which
  keeps geometry: `_emit_range_table` under `restore_lookup_types`, with blank
  cells kept as `None` so positions stay paired. Lower criteria with
  `emit_expr`.
- **Shape mismatch:** the shapes are static (`_criteria_range_shape` is O(1)
  for `RangeNode`), so a mismatch is known at generation time. Excel's answer
  is `#VALUE!`, not "unsupported", so do **not** raise
  `InvertedTreeExportError`. Emit the call as usual and let the shared runtime
  return or raise `#VALUE!`. The evaluator and the export then agree because
  both use the same runtime (see the Parity section of `AGENTS.md`).
  Alternative: emit a constant `#VALUE!` raise to skip building the tables.
  Only worth it if profiling shows a need.
- Generalize `_criteria_range_shape` and `_emit_criteria_range` so their error
  messages name the calling function (pass `func_name`) instead of hard-coding
  `"SUMIF"`. This is a small refactor, and `test_sumif_export.py` should stay
  green without changes.

**`exporter/inverted_tree/excel.py`:** import `xl_sumifs as _shared_sumifs` and
add `def xl_sumifs(*args): return _shared_value(_shared_sumifs, *args)`.
`_shared_operand` already turns stored and raised errors in `Range` operands
into `CoreXlError` (`65e8749`), so it needs no change.

**Tests:** `tests/unit/exporter/inverted_tree/test_sumifs_export.py`, mirroring
`test_sumif_export.py`:

- parametrized formulas: two pairs; one pair; wildcard, operator and
  error-literal criteria
- blank cells in *each* criteria range keep rows paired. Mutation check: with
  `_emit_range_values` (which drops blanks) patched in for one criteria range,
  the test must fail.
- a mismatched shape exports, and the exported model gives `#VALUE!`, equal to
  `FormulaEvaluator`
- the runtime helper ignores errors in unmatched rows
- `SUMIFS` copied down an output series, with a relative criterion cell per row
- a bound-series `view(...)` propagates a matched error and skips unmatched ones
- a horizontal series view paired with a blank-bearing range
- a 2D matrix view paired with a multi-series range
- an unbound empty Excel cell in a criteria range exports as blank
- a bound-series `SUMIFS` folds and uses views (no per-cell tuple fallback)

## Step 4: integration and smoke check

- Rerun the #1103 repro script rewritten as `SUMIFS(B1:B3, A1:A3, 2)` and as a
  two-pair formula. Check the evaluator and an inverted-tree export both give
  the expected values.
- If a local-corpus workbook uses `SUMIFS`, run `-m local_corpus` against it.

## Step 5: live-Excel parity (`test(evaluator): add SUMIFS live-Excel parity`)

Add `tests/integration/evaluator/test_sumifs_excel_parity.py`, marked
`@pytest.mark.slow`, using `assert_evaluator_matches_live_excel`. It skips when
there is no xlwings or COM. Cover:

- multi-pair AND matching, including `"<>"`, wildcard and comparison criteria
- errors in unmatched sum and criteria cells; matched text, bool and `"3"` cells
- error-literal criteria matching error cells
- shape mismatch: a longer criteria range, a transposed one, and an anchor-only
  1×1 `sum_range` → `#VALUE!` (facts 1, 3, 5)
- an error-valued criterion (fact 2) and a shared criteria range (fact 4)

Run it on Windows or macOS with Excel before merging, and record the result in
the PR description, as #1112 did.

## Step 6: docs and changelog

- Do not edit `CHANGELOG.md` by hand: python-semantic-release writes it from
  the `feat(...)` commits.
- If the docs site lists supported functions, add `SUMIFS` there.

## Out of scope (list in the PR's "Not in this PR")

- `COUNTIFS` and `AVERAGEIFS`. Step 1's shared row matcher makes each one a
  small follow-up: `COUNTIFS` has no `sum_range`; `AVERAGEIFS` returns
  `#DIV/0!` on zero matches. Open an issue when the PR merges.
- `SUMIFS` in formula-driven axis labels (`exporter/inverted_tree/labels.py`
  `_DIRECT_FUNC_HELPERS`), which `SUMIF` also leaves out.
- Array or expression arguments as criteria ranges (e.g.
  `SUMIFS(B:B, A:A*1, 2)`). Excel rejects them, and we keep failing closed
  with "range arguments must be worksheet references".
- Excel's top-left resizing for `SUMIF` / `AVERAGEIF` (#1113). It does not
  apply to `SUMIFS`.

## Delivery

- Branch: `feat/1110-sumifs`.
- One commit per step, using Conventional Commits (check each message with
  `uvx --from commitizen==4.10.0 cz check --message "..."`).
- Before pushing: `uv run ruff check .`, `uv run ruff format --check .`,
  `uv run ty check`, `uv run pytest`, and
  `test_shipped_support_modules_pass_ty_and_pyright` (it covers `excel.py`).
- PR title: `feat: support SUMIFS in the evaluator and inverted-tree exports`.
  The body says `Closes #1110` and follows #1112's sections: Summary,
  Mismatched shapes, Not in this PR, Test plan.
