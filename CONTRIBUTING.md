# Contributing

sheetforge grows by adding workbook operations. One operation is one function in `sheetforge/sheets.py` plus one CLI subcommand.

Rules:

- One function does one thing. Few comments, and only where the code is not obvious.
- Never break the JSON contract: `sheetforge read` must keep working on any .xlsx.
- A new feature touches code, test, README, MCP description and example in the same commit.
- Add a test in `tests/test_sheets.py` for anything new.
- Run `python -m unittest discover -s tests` before opening a PR.
- One commit per change, with a message that says why, not just what.
