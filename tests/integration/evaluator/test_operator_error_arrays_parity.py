"""Evaluator ↔ inverted-tree parity for per-cell error arrays in element-wise operators (#285)."""

from __future__ import annotations

from pathlib import Path

import pytest

from excel_grapher import create_dependency_graph
from excel_grapher.core.types import XlError
from tests.integration.utils.parity_harness import evaluate_targets
from tests.unit.exporter.inverted_tree.helpers import write_workbook


def _build_error_array_workbook(path: Path) -> Path:
    return write_workbook(
        path,
        {
            "S": {
                # Source columns with embedded errors and mixed types.
                "A1": "alpha",
                "A2": "=1/0",
                "A3": "beta",
                "A4": "=NA()",
                "A5": "alpha",
                "B1": 10,
                "B2": 20,
                "B3": 30,
                "B4": 40,
                "B5": 50,
                "C1": 10,
                "C2": "=1/0",
                "C3": "abc",
                "C4": 40,
                "C5": -5,
                "D1": "x",
                "D2": "y",
                "D3": "z",
                "D4": "w",
                "D5": "v",
                "E1": "=INDEX(A1:A2,5)",
                "E2": "=NA()",
                "F1": "=NA()",
                "F2": "=1/0",
                "G1": "=1/0",
                "K1": "#N",
                "K2": "ok",
                "L1": "/A",
                "L2": "!",
                # Compare with embedded errors.
                "H1": '=INDEX(A1:A5="alpha",1)',
                "H2": '=INDEX(A1:A5="alpha",2)',
                "H3": '=INDEX(A1:A5="alpha",3)',
                "H4": '=INDEX(A1:A5="alpha",4)',
                "H5": '=INDEX(A1:A5="alpha",5)',
                "H6": '=INDEX(A1:A5<>"alpha",3)',
                "H7": "=INDEX(C1:C5>5,1)",
                "H8": "=INDEX(C1:C5>5,2)",
                "H9": "=INDEX(C1:C5>5,5)",
                "H10": "=INDEX(E1:E2=F1:F2,1)",
                "H11": "=INDEX(E1:E2=F1:F2,2)",
                "H12": '=LOOKUP(2,1/(A1:A5="alpha"),B1:B5)',
                "H13": '=MATCH(TRUE,A1:A5="beta",0)',
                "H14": '=SUMPRODUCT(--(A1:A5="alpha"),B1:B5)',
                "H15": '=SUMPRODUCT(--(D1:D5="z"),B1:B5)',
                # Scalar error broadcasts (bound cell and inline raising expressions).
                "H16": "=INDEX(A1:A5=G1,1)",
                "H17": "=INDEX(E1:E2=G1,1)",
                "H18": "=INDEX(E1:E2=G1,2)",
                "H19": "=INDEX(G1=E1:E2,1)",
                "H20": "=INDEX(E1:E2=(1/0),1)",
                "H21": "=INDEX((1/0)=E1:E2,1)",
                "H22": "=INDEX(E1:E2+G1,1)",
                "H23": "=INDEX(E1:E2+(1/0),1)",
                # Unary with embedded errors and non-numeric text.
                "I1": "=INDEX(-C1:C5,1)",
                "I2": "=INDEX(-C1:C5,2)",
                "I3": "=INDEX(-C1:C5,3)",
                "I4": "=INDEX(-C1:C5,4)",
                "I5": "=INDEX(-C1:C5,5)",
                "I6": "=INDEX(C1:C5%,1)",
                "I7": "=INDEX(C1:C5%,2)",
                "I8": "=INDEX(C1:C5%,3)",
                "I9": "=INDEX(C1:C5%,4)",
                "I10": '=INDEX(--(A1:A5="alpha"),1)',
                "I11": '=INDEX(--(A1:A5="alpha"),2)',
                "I12": '=INDEX(--(A1:A5="alpha"),3)',
                "I13": '=INDEX(--(A1:A5="alpha"),5)',
                "I14": "=LOOKUP(2,1/((-C1:C5)>0),B1:B5)",
                # Concat with embedded errors.
                "J1": '=INDEX(A1:A5&"!",1)',
                "J2": '=INDEX(A1:A5&"!",2)',
                "J3": '=INDEX(A1:A5&"!",3)',
                "J4": '=INDEX(A1:A5&"!",4)',
                "J5": "=INDEX(D1:D5&A1:A5,1)",
                "J6": "=INDEX(D1:D5&A1:A5,2)",
                "J7": "=INDEX(E1:E2&F1:F2,1)",
                "J8": "=INDEX(E1:E2&F1:F2,2)",
                "J9": '=MATCH("betaz",A1:A5&D1:D5,0)',
                "J10": '=MATCH("#DIV/0!y",A1:A5&D1:D5,0)',
                # Scalar error broadcasts for concat (bound cell and inline raising expr).
                "J11": "=INDEX(A1:A5&G1,1)",
                "J12": "=INDEX(G1&A1:A5,1)",
                "J13": "=INDEX(E1:E2&G1,1)",
                "J14": "=INDEX(E1:E2&NA(),1)",
                # Computed intermediate string "#N/A" must not be misread as an error.
                "J15": '=INDEX((K1:K2&L1:L2)&"!",1)',
                "J16": "=INDEX(K1:K2&L1:L2,1)",
                "J17": "=SUMPRODUCT(K1:K2&L1:L2,B1:B2)",
            }
        },
    )


def test_operator_error_arrays_evaluator_export_parity(tmp_path: Path) -> None:
    workbook = _build_error_array_workbook(tmp_path / "operator_error_arrays.xlsx")
    targets = [
        *(f"S!H{i}" for i in range(1, 24)),
        *(f"S!I{i}" for i in range(1, 15)),
        *(f"S!J{i}" for i in range(1, 18)),
    ]
    graph = create_dependency_graph(
        workbook,
        targets,
        load_values=True,
        use_cached_dynamic_refs=True,
    )
    results = evaluate_targets(graph, targets)

    # Compare
    assert results["S!H1"] is True
    assert results["S!H2"] == XlError.DIV
    assert results["S!H3"] is False
    assert results["S!H4"] == XlError.NA
    assert results["S!H5"] is True
    assert results["S!H6"] is True
    assert results["S!H7"] is True
    assert results["S!H8"] == XlError.DIV
    assert results["S!H9"] is False
    assert results["S!H10"] == XlError.REF
    assert results["S!H11"] == XlError.NA
    assert results["S!H12"] == pytest.approx(50.0)
    assert results["S!H13"] == 3
    assert results["S!H14"] == XlError.DIV
    assert results["S!H15"] == pytest.approx(30.0)
    assert results["S!H16"] == XlError.DIV
    assert results["S!H17"] == XlError.REF
    assert results["S!H18"] == XlError.NA
    assert results["S!H19"] == XlError.DIV
    assert results["S!H20"] == XlError.REF
    assert results["S!H21"] == XlError.DIV
    assert results["S!H22"] == XlError.REF
    assert results["S!H23"] == XlError.REF

    # Unary
    assert results["S!I1"] == pytest.approx(-10.0)
    assert results["S!I2"] == XlError.DIV
    assert results["S!I3"] == XlError.VALUE
    assert results["S!I4"] == pytest.approx(-40.0)
    assert results["S!I5"] == pytest.approx(5.0)
    assert results["S!I6"] == pytest.approx(0.1)
    assert results["S!I7"] == XlError.DIV
    assert results["S!I8"] == XlError.VALUE
    assert results["S!I9"] == pytest.approx(0.4)
    assert results["S!I10"] == pytest.approx(1.0)
    assert results["S!I11"] == XlError.DIV
    assert results["S!I12"] == pytest.approx(0.0)
    assert results["S!I13"] == pytest.approx(1.0)
    assert results["S!I14"] == pytest.approx(50.0)

    # Concat
    assert results["S!J1"] == "alpha!"
    assert results["S!J2"] == XlError.DIV
    assert results["S!J3"] == "beta!"
    assert results["S!J4"] == XlError.NA
    assert results["S!J5"] == "xalpha"
    assert results["S!J6"] == XlError.DIV
    assert results["S!J7"] == XlError.REF
    assert results["S!J8"] == XlError.NA
    assert results["S!J9"] == 3
    assert results["S!J10"] == XlError.NA
    assert results["S!J11"] == XlError.DIV
    assert results["S!J12"] == XlError.DIV
    assert results["S!J13"] == XlError.REF
    assert results["S!J14"] == XlError.REF
    assert results["S!J15"] == "#N/A!"
    assert results["S!J16"] == "#N/A"
    assert not isinstance(results["S!J16"], XlError)
    assert results["S!J17"] == pytest.approx(0.0)


def test_large_range_scalar_error_broadcast_parity(tmp_path: Path) -> None:
    """64-cell range (at NumPy fastpath threshold) broadcasts scalar errors without stringifying."""
    cells: dict[str, object] = {f"A{row}": row for row in range(1, 65)}
    cells["B1"] = "=1/0"
    cells["C1"] = "=INDEX(A1:A64=B1,1)"
    cells["C2"] = "=INDEX(A1:A64&B1,1)"
    cells["C3"] = "=INDEX(A1:A64+B1,1)"
    cells["C4"] = "=INDEX(B1=A1:A64,1)"
    cells["C5"] = "=INDEX(B1&A1:A64,1)"
    cells["C6"] = "=INDEX(B1+A1:A64,1)"
    workbook = write_workbook(tmp_path / "large_scalar_error_broadcast.xlsx", {"S": cells})
    targets = [f"S!C{i}" for i in range(1, 7)]
    graph = create_dependency_graph(
        workbook,
        targets,
        load_values=True,
        use_cached_dynamic_refs=True,
    )
    results = evaluate_targets(graph, targets)
    for target in targets:
        assert results[target] is XlError.DIV
