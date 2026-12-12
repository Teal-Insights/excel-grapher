# Tiny DSA with staged runtime axis labels

Copy of `../tiny_dsa` whose `TIME_PERIOD` header rows (`Inputs!C15:G15`,
`Engine!C5:G5`, `Engine!C13:G13`, `Engine!C19:G19`, and `Outputs!B11:F11`) are
formulas driven by `first_projection_year` (`Inputs!B3`).

Export compiles those header cells directly into `labels.py` and exposes a
two-stage constructor (`Model.stage(first_projection_year=...).bind(...)` /
`OutputBaselineInputs.stage(first_projection_year=...).bind(...)`) while
keeping `internals.py` on static layout coordinates.

The literal-header workbook in `../tiny_dsa` stays the static single-stage canary.
