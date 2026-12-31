# Test suite layout

## Choosing a run

Run from the repository root after `uv sync --all-extras --dev`.

| Goal | Command |
| --- | --- |
| Check a specific formula | `uv run pytest tests/integration/evaluator/test_abs_parity.py` |
| Select tests for working tree edits | `uv run pytest --changed-since HEAD` |
| Preview selection against a branch | `uv run pytest --changed-since origin/main --collect-only -q` |
| Run the default correctness suite | `uv run pytest` |
| Run only large correctness cases and process diagnostics | `uv run pytest -m "stress or diagnostics"` |
| Match the full CI selection | `uv run pytest -m "not local_corpus and (not slow or stress)"` |
| Investigate runtime emission without the test cache | `uv run pytest --no-runtime-cache tests/unit/exporter/inverted_tree` |

The default skips `slow`, `diagnostics` and `local_corpus`. The 10,000-row lookup and
SUMPRODUCT variants carry both `slow` and `stress`. Smaller checks keep the same
result and cell-count assertions where applicable. Diagnostics cover CLI startup in a
fresh interpreter and type checking the standalone support modules. Live Excel,
benchmarks and the local workbook pool keep their existing opt-in markers.

### Selection and CI

`--changed-since REV` compares the current tree to its merge base with REV, including
staged, unstaged and untracked files. Renames contribute both paths. The
[selection rules](utils/selection.py) combine known documentation, CLI, visualization and
inverted-tree changes. Export changes also run the evaluator, binding and other tests that
generate packages. Shared code, unrecognized paths, an empty diff or unavailable history
leave the normal selection intact. Explicit path and marker filters still apply.

Both CI environments use the PR base commit for selection. Main and release builds
run the full CI selection, and the weekly run disables the runtime cache. The
repository-wide Quarto check runs separately with `uv run python scripts/format_qmd.py --check`.
Keep the canonical authoring skill and its consumer package copy in sync when editing
them. Tests compare the two trees read-only.

### Writing export tests

For independent scalar formulas with identical input cells, use a module fixture
with `compute_scalar_cases` in [helpers.py](unit/exporter/inverted_tree/helpers.py).
Keep one parameterized assertion per formula and separate cases whose behavior
depends on position, graph isolation, or different bindings. Inspect the package
returned by `assert_package_matches_evaluator` when checking generated source too.

The test process reuses the generated standalone runtime source for identical
adapter strings. Each export gets a fresh file mapping and still emits its own
workbook-specific code. Embedded files must remain unchanged during a cached run.
Use `--no-runtime-cache` for experiments that edit them during a session.

## Directory structure

Tests are grouped **by kind first**, then by package mirror:

- [`tests/unit/`](unit/) — narrow, refactor-friendly tests (`core/`, `evaluator/`, `grapher/`, `exporter/`, plus root `test_package_boundaries.py`).
- [`tests/integration/`](integration/) — behavior and contract tests (same subdirs, plus `examples/`, `utils/`).

Shared helpers live in [`tests/utils/`](utils/) or a `utils/` subdir near the tests they serve.

## Unit vs integration

- **`unit`**: Narrow tests over a single component or small synthetic graph. Safe to refactor heavily; prefer these for fast feedback.
- **`integration`**: Behavior-level checks—workbooks, evaluator↔Excel cache parity, codegen integration, example contracts, smoke coverage of the public API, Excel automation helpers.
