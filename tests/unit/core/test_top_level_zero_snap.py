"""Unit tests for Excel KB 78113 top-level +/- close-to-zero snapping and AST tracking."""

from __future__ import annotations

import math

import pytest

from excel_grapher.core.formula_ast import (
    BinaryOpNode,
    parse,
    parse_preserving_axes,
    unparse_normalized_formula,
)
from excel_grapher.core.formula_ast_json import ast_from_json, ast_to_json
from excel_grapher.core.formula_shape import clear_shape_parse_cache, fingerprint_formula_shape
from excel_grapher.core.operators import xl_add, xl_sub
from excel_grapher.core.operators_reference import apply_arithmetic


class TestApplyArithmeticZeroSnap:
    def test_default_keeps_ieee_residue(self) -> None:
        left = 0.1 + 0.2
        assert apply_arithmetic("-", left, 0.3) == pytest.approx(
            5.551115123125783e-17, rel=0, abs=0
        )
        assert apply_arithmetic("-", left, 0.3) != 0.0

    @pytest.mark.parametrize(
        ("op", "left", "right"),
        [
            ("-", 0.1 + 0.2, 0.3),
            ("-", 33.33333333333332, 33.333333333333336),
            ("+", -33.33333333333332, 33.333333333333336),
            ("-", (1.333 + 1.225) - 1.333, 1.225),
            ("-", 0.5 - 0.4, 0.1),
            ("-", 1.0 + 2.0**-50, 1.0),
            ("-", 3300.0 + 2.0**-39, 3300.0),
            ("-", 140737488355328.0 + 0.1, 140737488355328.0),
            ("-", (1e-300 + 2e-300), 3e-300),
        ],
    )
    def test_snap_near_zero_snaps_cancellation_residue_to_positive_zero(
        self, op: str, left: float, right: float
    ) -> None:
        result = apply_arithmetic(op, left, right, snap_near_zero=True)
        assert result == 0.0
        assert isinstance(result, float)
        assert math.copysign(1.0, result) == 1.0

    @pytest.mark.parametrize(
        ("op", "left", "right", "expected"),
        [
            # Exact Excel 50-binary-exponent boundary: gap == 49 survives
            ("-", 1.0 + 2.0**-49, 1.0, 2.0**-49),
            ("-", 3300.0 + 2.0**-38, 3300.0, 2.0**-38),
            # Left operand exponent decides when operands straddle a power of two (2^46)
            (
                "-",
                70368744177664.0 - 0.1,
                70368744177664.0,
                (70368744177664.0 - 0.1) - 70368744177664.0,
            ),
            # Adding or subtracting 0 never snaps a small value
            ("+", 5.551115123125783e-17, 0.0, 5.551115123125783e-17),
            ("+", 0.0, 5.551115123125783e-17, 5.551115123125783e-17),
            ("-", 5.551115123125783e-17, 0.0, 5.551115123125783e-17),
            ("-", 0.0, 5.551115123125783e-17, -5.551115123125783e-17),
            # Genuine non-zero differences survive
            ("-", 1.0, 0.5, 0.5),
            ("+", 1.0, 2.0, 3.0),
        ],
    )
    def test_snap_near_zero_preserves_values_above_threshold_or_with_zero_operand(
        self, op: str, left: float, right: float, expected: float
    ) -> None:
        result = apply_arithmetic(op, left, right, snap_near_zero=True)
        assert result == expected

    def test_xl_add_and_xl_sub_support_snap_near_zero_scalar_and_arrays(self) -> None:
        assert xl_sub(0.1 + 0.2, 0.3) != 0.0
        assert xl_sub(0.1 + 0.2, 0.3, snap_near_zero=True) == 0.0
        assert xl_add(-(0.1 + 0.2), 0.3, snap_near_zero=True) == 0.0

        # Small array (< 64 cells, operator_maps path)
        small_left = [[0.1 + 0.2, 33.33333333333332]]
        small_right = [[0.3, 33.333333333333336]]
        assert xl_sub(small_left, small_right, snap_near_zero=True) == [[0.0, 0.0]]

        # Large array (>= 64 cells, bypasses non-snapping NumPy fastpath)
        large_left = [[0.1 + 0.2] * 8 for _ in range(8)]
        large_right = [[0.3] * 8 for _ in range(8)]
        assert xl_sub(large_left, large_right, snap_near_zero=True) == [[0.0] * 8 for _ in range(8)]


class TestParenthesizedRootBinaryOpAst:
    def test_unparenthesized_root_add_sub_is_not_marked_parenthesized(self) -> None:
        for formula in (
            "=S!A1+S!A2-S!A3",
            "=(S!A1+S!A2)-S!A3",
            "=S!A1+(S!A2-S!A3)",
            "=+S!A1+S!A2-S!A3",
        ):
            ast = parse(formula)
            assert isinstance(ast, BinaryOpNode)
            assert ast.parenthesized is False

    def test_parenthesized_root_add_sub_is_marked_parenthesized(self) -> None:
        for formula in (
            "=(S!A1+S!A2-S!A3)",
            "=((S!A1+S!A2-S!A3))",
            "=+(S!A1+S!A2-S!A3)",
            "= ( S!A1 + S!A2 - S!A3 ) ",
        ):
            ast = parse(formula)
            assert isinstance(ast, BinaryOpNode)
            assert ast.parenthesized is True
            rendered = unparse_normalized_formula(ast)
            assert rendered == "=(S!A1+S!A2-S!A3)"
            assert parse(rendered) == ast

    def test_parse_preserving_axes_keeps_parenthesized_flag_through_shape_cache(self) -> None:
        clear_shape_parse_cache()
        first = parse_preserving_axes("=(A1+A2-A3)", anchor="S!B1")
        second = parse_preserving_axes("=(C1+C2-C3)", anchor="S!D1")
        plain = parse_preserving_axes("=A1+A2-A3", anchor="S!B1")
        assert isinstance(first, BinaryOpNode) and first.parenthesized is True
        assert isinstance(second, BinaryOpNode) and second.parenthesized is True
        assert isinstance(plain, BinaryOpNode) and plain.parenthesized is False

    def test_ast_json_and_shape_keys_distinguish_parenthesized_root(self) -> None:
        plain = parse("=S!A1+S!A2-S!A3")
        wrapped = parse("=(S!A1+S!A2-S!A3)")

        assert plain != wrapped
        assert ast_from_json(ast_to_json(plain)) == plain
        assert ast_from_json(ast_to_json(wrapped)) == wrapped
        assert "p" not in ast_to_json(plain)
        assert ast_to_json(wrapped).get("p") is True

        plain_shape = fingerprint_formula_shape(plain)
        wrapped_shape = fingerprint_formula_shape(wrapped)
        assert plain_shape.shape_key != wrapped_shape.shape_key
