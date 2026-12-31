"""Macro tools - the concrete enforcement point for "no agent-authored code, ever."

`run_macro_template` is the *only* way an agent can trigger macro-shaped behavior,
and it only accepts a template name plus keyword arguments validated against that
template's declared parameter schema (`macro_templates/registry.py`). There is no
"source" or "script" parameter anywhere in this module - an agent cannot submit
code through this tool even if it tried. If no template matches a request, the
correct behavior is to say so, not to improvise (see tests/test_macros_refusal.py).
"""

from __future__ import annotations

from typing import Any

from .engine.base import ToolResult
from .macro_templates.registry import TEMPLATES, get_template
from .contracts import excel_tool
from .runtime import get_engine

_LIBRARY = "ExcelAnalyticsMacros"
_installed_on_engine: set[tuple[int, str]] = set()  # (id(engine), template_name)


@excel_tool(group="macros")
def list_macro_templates(workbook_id: str) -> ToolResult:
    """
    List the reviewed macro templates available to run.

    Description: Returns the names and descriptions of every pre-reviewed macro
        template this system can run - the closed catalog that stands in for "any
        VBA macro a human might write." If a request doesn't match one of these,
        say so instead of improvising a new macro.
    Navigation Flow: Developer > Macros > Macro Name list (read-only equivalent)
    Keyboard Shortcut: Alt+F8 (opens the Macros dialog)
    Args:
        workbook_id: Live session key from WorkbookSessionManager (present for
            signature consistency with other tools; this listing itself is
            workbook-independent).
    Returns:
        ToolResult listing template name -> description pairs.
    """
    listing = {t.name: t.description for t in TEMPLATES.values()}
    return ToolResult(ok=True, summary="; ".join(f"{k}: {v}" for k, v in listing.items()), details=listing)


@excel_tool(group="macros")
def run_macro_template(workbook_id: str, template_name: str, params: dict[str, Any]) -> ToolResult:
    """
    Run a pre-reviewed macro template by name.

    Description: Executes one of the fixed, human-reviewed macro templates listed
        by list_macro_templates, exactly as running a recorded macro would. This
        tool has no way to accept new or modified macro code - only a template
        name and its declared parameters.
    Navigation Flow: Developer > Macros > Run Macro
    Keyboard Shortcut: F5 (with the macro selected in the Basic IDE), or Alt+F8 then Run
    Args:
        workbook_id: Live session key from WorkbookSessionManager.
        template_name: One of the names returned by list_macro_templates.
        params: Keyword arguments required by that template, e.g.
            {"sheet_name": "Sales", "header_fill_rgb": "D9E1F2"}.
    Returns:
        ToolResult describing what the macro did.
    """
    template = get_template(template_name)
    args = template.validate(params)
    engine = get_engine(workbook_id)

    install_key = (id(engine), template.name)
    if install_key not in _installed_on_engine:
        engine.install_macro_module(_LIBRARY, template.module, template.basic_source)
        _installed_on_engine.add(install_key)

    engine.run_macro(_LIBRARY, template.module, template.macro_name, args)
    return ToolResult(ok=True, summary=f"Ran macro template {template_name!r} with params {params}")
