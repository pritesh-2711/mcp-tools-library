"""CI doc-lint: every registered Excel tool must satisfy the docstring contract
from the excel-analytics sandbox's plan.md (section 5) and expose a valid
OpenAI-style function-calling schema. A tool missing a required section fails at
import time already (see server/tools/excel/contracts.py::excel_tool), so
importing `server.tools.excel` here is itself the primary check; the assertions
below make the contract explicit and catch regressions in the extraction logic.
"""

from __future__ import annotations

import server.tools.excel as tools_pkg
from server.tools.excel.contracts import REQUIRED_SECTIONS, get_registry


def test_at_least_one_tool_per_feature_group():
    groups = {spec.group for spec in get_registry().values()}
    expected = {"formatting", "formulas", "pivots", "charts", "macros", "whatif", "forecast"}
    assert expected.issubset(groups), f"Missing tool groups: {expected - groups}"


def test_every_tool_has_non_empty_contract_sections():
    registry = get_registry()
    assert registry, "No tools registered - did tool modules fail to import?"
    for spec in registry.values():
        assert spec.description.strip(), f"{spec.name}: empty Description"
        assert spec.navigation_flow.strip(), f"{spec.name}: empty Navigation Flow"
        assert spec.keyboard_shortcut.strip(), f"{spec.name}: empty Keyboard Shortcut"


def test_every_tool_produces_a_valid_openai_schema():
    for spec in get_registry().values():
        schema = spec.openai_schema
        assert schema["type"] == "function"
        fn = schema["function"]
        assert fn["name"] == spec.name
        assert fn["description"]
        params = fn["parameters"]
        assert params["type"] == "object"
        assert "workbook_id" in params["properties"], f"{spec.name}: missing workbook_id parameter"


def test_registering_a_tool_without_required_sections_raises():
    from server.tools.excel.contracts import excel_tool

    with_missing_sections = False
    try:
        @excel_tool(group="test")
        def broken_tool(workbook_id: str) -> None:
            """Description: does something. Missing the other sections."""

        with_missing_sections = True
    except ValueError as exc:
        assert "missing required docstring sections" in str(exc)

    assert not with_missing_sections, "excel_tool should have rejected an incomplete docstring"


def test_list_tool_specs_matches_registry_size():
    assert len(tools_pkg.list_tool_specs()) == len(get_registry())


def test_required_sections_constant_matches_plan_contract():
    assert REQUIRED_SECTIONS == ("Description:", "Navigation Flow:", "Keyboard Shortcut:", "Args:")


def test_optional_bool_and_float_params_get_correct_json_schema_type():
    """Regression test for a real bug: every tool module uses modern `X | None`
    unions, which typing.get_origin() reports as types.UnionType rather than
    typing.Union. Missing that case silently fell back to {"type": "string"} for
    every Optional parameter - confirmed live when a tool-calling model sent
    {"bold": "true"} (a string) for set_font_style's `bold: bool | None` param,
    because that's exactly what the (buggy) schema told it to send.
    """
    spec = get_registry()["set_font_style"]
    props = spec.openai_schema["function"]["parameters"]["properties"]
    assert props["bold"] == {"type": "boolean"}
    assert props["italic"] == {"type": "boolean"}
    assert props["size"] == {"type": "number"}
