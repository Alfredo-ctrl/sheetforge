# Contributing

sheetforge grows by adding workbook operations or read/write options. An operation is one function in `sheetforge/sheets.py` plus one CLI command and one MCP tool when it makes sense.

Rules:

- One operation does one thing. Keep it under 30 lines if you can.
- Never break the JSON contract: `sheetforge read` and `sheetforge describe` must keep working on every workbook the tool creates.
- Add a test in `tests/test_sheets.py` that exercises the new operation.
- Run `python -m unittest` before opening a PR.

That's it.
