"""Unit tests for the argument-coercion layer and color parsing added after a real
end-to-end run surfaced two gaps: a tool-calling model sent `{"bold": "true"}`
(a string, not a JSON boolean) and `{"fill_rgb": "FFC7CE"}` (a hex string) for
parameters typed `bool` and `int` respectively. No live engine needed - pure
function tests.
"""

from __future__ import annotations

import pytest

from server.tools.excel import get_tool
from server.tools.excel.colors import parse_color
from server.tools.excel.contracts import coerce_arguments


def test_parse_color_accepts_hex_string_with_and_without_hash():
    assert parse_color("FFC7CE") == 0xFFC7CE
    assert parse_color("#FFC7CE") == 0xFFC7CE
    assert parse_color("ffc7ce") == 0xFFC7CE


def test_parse_color_passes_through_plain_int():
    assert parse_color(0xFFC7CE) == 0xFFC7CE


def test_parse_color_rejects_wrong_length():
    with pytest.raises(ValueError, match="6-digit hex color"):
        parse_color("FFF")


def test_parse_color_rejects_non_hex_characters():
    with pytest.raises(ValueError, match="hex color"):
        parse_color("ZZZZZZ")


def test_parse_color_rejects_bool():
    with pytest.raises(TypeError):
        parse_color(True)


def test_coerce_arguments_converts_string_true_to_bool():
    spec = get_tool("set_font_style")
    coerced = coerce_arguments(
        spec, {"workbook_id": "w", "sheet": "s", "range_ref": "A1", "bold": "true"}
    )
    assert coerced["bold"] is True


def test_coerce_arguments_converts_string_false_to_bool_not_truthy_string():
    # This is exactly the latent bug a real run would have hit: without coercion,
    # a non-empty string "false" is truthy in Python and would have set bold=True.
    spec = get_tool("set_font_style")
    coerced = coerce_arguments(
        spec, {"workbook_id": "w", "sheet": "s", "range_ref": "A1", "bold": "false"}
    )
    assert coerced["bold"] is False


def test_coerce_arguments_leaves_native_bool_untouched():
    spec = get_tool("set_font_style")
    coerced = coerce_arguments(
        spec, {"workbook_id": "w", "sheet": "s", "range_ref": "A1", "bold": True}
    )
    assert coerced["bold"] is True


def test_coerce_arguments_converts_numeric_strings():
    spec = get_tool("set_row_height")
    coerced = coerce_arguments(
        spec, {"workbook_id": "w", "sheet": "s", "row": "3", "height_points": "18.5"}
    )
    assert coerced["row"] == 3 and isinstance(coerced["row"], int)
    assert coerced["height_points"] == 18.5 and isinstance(coerced["height_points"], float)


def test_coerce_arguments_leaves_non_numeric_string_untouched_for_downstream_error():
    spec = get_tool("set_row_height")
    coerced = coerce_arguments(
        spec, {"workbook_id": "w", "sheet": "s", "row": "not-a-number", "height_points": 18.0}
    )
    assert coerced["row"] == "not-a-number"  # unchanged, so the tool itself surfaces a clear error


def test_coerce_arguments_leaves_string_params_untouched():
    spec = get_tool("set_fill_color")
    coerced = coerce_arguments(
        spec, {"workbook_id": "w", "sheet": "s", "range_ref": "A1", "color_rgb": "FFC7CE"}
    )
    assert coerced["color_rgb"] == "FFC7CE"
