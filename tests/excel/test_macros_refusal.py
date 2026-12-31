"""Proves the concrete enforcement mechanism behind plan.md constraint #2 for the
macros feature group: `run_macro_template` can only ever run a pre-reviewed
template by name with typed parameters. There is no code/script parameter to pass,
so an agent literally cannot submit new macro logic through this tool - a request
for an unsupported macro must fail closed (KeyError) rather than improvise.
"""

from __future__ import annotations

import inspect

import pytest

from server.tools.excel.macro_templates.registry import TEMPLATES, get_template
from server.tools.excel import macros


def test_run_macro_template_has_no_source_or_script_parameter():
    sig = inspect.signature(macros.run_macro_template)
    forbidden = {"source", "script", "code", "basic_source"}
    assert forbidden.isdisjoint(sig.parameters), (
        "run_macro_template must never accept raw macro source/code - only a "
        "template name and typed params."
    )


def test_get_template_rejects_unknown_name():
    with pytest.raises(KeyError, match="No reviewed macro template"):
        get_template("delete_all_data_no_confirmation")


def test_template_validate_rejects_missing_params():
    template = TEMPLATES["autofit_and_house_style"]
    with pytest.raises(ValueError, match="Missing required parameter"):
        template.validate({"sheet_name": "Sales"})


def test_template_validate_rejects_unknown_params():
    template = TEMPLATES["autofit_and_house_style"]
    with pytest.raises(ValueError, match="Unknown parameter"):
        template.validate({"sheet_name": "Sales", "header_fill_rgb": 123, "extra": "nope"})


def test_template_validate_rejects_wrong_type():
    template = TEMPLATES["autofit_and_house_style"]
    # sheet_name has no converter, so this exercises the plain isinstance check.
    with pytest.raises(TypeError):
        template.validate({"sheet_name": 123, "header_fill_rgb": "D9E1F2"})


def test_template_validate_rejects_malformed_hex_color():
    template = TEMPLATES["autofit_and_house_style"]
    with pytest.raises(ValueError, match="hex color"):
        template.validate({"sheet_name": "Sales", "header_fill_rgb": "not-a-color"})


def test_template_validate_returns_positional_args_in_declared_order():
    template = TEMPLATES["autofit_and_house_style"]
    args = template.validate({"sheet_name": "Sales", "header_fill_rgb": 0xFFCC00})
    assert args == ["Sales", 0xFFCC00]


def test_template_validate_converts_hex_string_color():
    template = TEMPLATES["autofit_and_house_style"]
    args = template.validate({"sheet_name": "Sales", "header_fill_rgb": "#FFCC00"})
    assert args == ["Sales", 0xFFCC00]


def test_list_macro_templates_tool_reflects_registry():
    result = macros.list_macro_templates(workbook_id="unused")
    for name in TEMPLATES:
        assert name in result.details
