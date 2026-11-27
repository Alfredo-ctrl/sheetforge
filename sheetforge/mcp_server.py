"""MCP server over stdio. Hand-rolled JSON-RPC, no MCP SDK.

Tools: create_workbook, read_workbook, describe_workbook, list_sheets,
edit_cell, add_sheet, workbook_from_csv.
"""

import json
import sys

from . import (
    __version__,
    add_sheet,
    create_workbook,
    describe,
    edit_cell,
    list_sheets,
    read_workbook,
    workbook_from_csv,
)

TOOLS = [
    {
        "name": "create_workbook",
        "description": "Build an .xlsx from a spec dict: sheets with name, rows (lists of text/numbers/true/false, strings starting with '=' are formulas), optional freeze cell and column widths.",
        "inputSchema": {
            "type": "object",
            "properties": {
                "structure": {"type": "object", "description": "Spec dict with a 'sheets' list"},
                "output": {"type": "string", "description": "Output .xlsx path"},
            },
            "required": ["structure", "output"],
        },
    },
    {
        "name": "read_workbook",
        "description": "Read rows from one sheet, or every sheet when no sheet is given. Formulas come back as text, e.g. '=SUM(B2:B3)'. Optional cell range like 'A1:C3'.",
        "inputSchema": {
            "type": "object",
            "properties": {
                "path": {"type": "string", "description": "Input .xlsx path"},
                "sheet": {"type": "string", "description": "Sheet name (default: all sheets)"},
                "range": {"type": "string", "description": "Cell range, e.g. 'A1:C3'"},
            },
            "required": ["path"],
        },
    },
    {
        "name": "describe_workbook",
        "description": "Get file size plus one entry per sheet with row count, column count and dimensions.",
        "inputSchema": {
            "type": "object",
            "properties": {"path": {"type": "string", "description": "Input .xlsx path"}},
            "required": ["path"],
        },
    },
    {
        "name": "list_sheets",
        "description": "List the sheet names in a workbook.",
        "inputSchema": {
            "type": "object",
            "properties": {"path": {"type": "string", "description": "Input .xlsx path"}},
            "required": ["path"],
        },
    },
    {
        "name": "edit_cell",
        "description": "Set one cell in place: a value or a formula like '=SUM(A1:A2)'.",
        "inputSchema": {
            "type": "object",
            "properties": {
                "path": {"type": "string", "description": "Input .xlsx path"},
                "sheet": {"type": "string", "description": "Sheet name"},
                "cell": {"type": "string", "description": "Cell ref, e.g. 'B2'"},
                "value": {"description": "New value or formula string"},
            },
            "required": ["path", "sheet", "cell", "value"],
        },
    },
    {
        "name": "add_sheet",
        "description": "Add a new sheet to a workbook, optionally with rows.",
        "inputSchema": {
            "type": "object",
            "properties": {
                "path": {"type": "string", "description": "Input .xlsx path"},
                "name": {"type": "string", "description": "New sheet name"},
                "rows": {"type": "array", "description": "Optional rows, lists of values"},
            },
            "required": ["path", "name"],
        },
    },
    {
        "name": "workbook_from_csv",
        "description": "Turn a CSV file into an .xlsx: first row is the header, numbers come back as numbers.",
        "inputSchema": {
            "type": "object",
            "properties": {
                "path": {"type": "string", "description": "CSV file path"},
                "output": {"type": "string", "description": "Output .xlsx path"},
                "sheet": {"type": "string", "description": "Sheet name (default Sheet1)"},
            },
            "required": ["path", "output"],
        },
    },
]


def _text_result(payload):
    return {"content": [{"type": "text", "text": json.dumps(payload)}]}


def _dispatch_tool(name, args):
    if name == "list_sheets":
        return _text_result(list_sheets(args["path"]))
    if name == "describe_workbook":
        return _text_result(describe(args["path"]))
    if name == "read_workbook":
        return _text_result(read_workbook(args["path"], sheet=args.get("sheet"), cell_range=args.get("range")))
    if name == "create_workbook":
        return _text_result(create_workbook(args["structure"], args["output"]))
    if name == "edit_cell":
        return _text_result(edit_cell(args["path"], args["sheet"], args["cell"], args["value"]))
    if name == "add_sheet":
        return _text_result(add_sheet(args["path"], args["name"], rows=args.get("rows")))
    if name == "workbook_from_csv":
        return _text_result(workbook_from_csv(args["path"], args["output"], sheet=args.get("sheet", "Sheet1")))
    raise ValueError(f"unknown tool '{name}'")


def run():
    for line in sys.stdin:
        line = line.strip()
        if not line:
            continue
        try:
            req = json.loads(line)
        except json.JSONDecodeError:
            continue
        method = req.get("method", "")
        req_id = req.get("id")
        if method in ("notifications/initialized", "notifications/cancelled"):
            continue
        if method == "initialize":
            result = {
                "protocolVersion": req.get("params", {}).get("protocolVersion", "2024-11-05"),
                "capabilities": {"tools": {}},
                "serverInfo": {"name": "sheetforge", "version": __version__},
            }
            resp = {"result": result}
        elif method == "ping":
            resp = {"result": {}}
        elif method == "tools/list":
            resp = {"result": {"tools": TOOLS}}
        elif method == "tools/call":
            try:
                resp = {"result": _dispatch_tool(req["params"]["name"], req["params"].get("arguments", {}))}
            except Exception as e:
                resp = {"result": {"content": [{"type": "text", "text": json.dumps({"error": str(e)})}], "isError": True}}
        else:
            resp = {"error": {"code": -32601, "message": f"method not found: {method}"}}
        if req_id is not None:
            print(json.dumps({"jsonrpc": "2.0", "id": req_id, **resp}), flush=True)
