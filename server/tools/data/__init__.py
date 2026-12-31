"""Data tools: get a whole table from the web, keep it on the server, and compute, draw or open it in Excel.

The rows never pass through a language model. It sees names, columns, a few rows
and results, and refers to a table by its name.
"""

from .tools import register_data_tools

__all__ = ["register_data_tools"]
