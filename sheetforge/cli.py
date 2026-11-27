"""sheetforge command line. JSON in, JSON out."""

import argparse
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


def _exit_error(msg):
    print(json.dumps({"error": msg}), file=sys.stderr)
    raise SystemExit(1)


def _print_result(payload):
    print(json.dumps(payload))


def cmd_create(args):
    try:
        if args.csv:
            result = workbook_from_csv(args.csv, args.output, sheet=args.sheet or "Sheet1")
        else:
            structure = json.loads(args.structure)
            result = create_workbook(structure, args.output)
    except (ValueError, FileNotFoundError, OSError) as e:
        _exit_error(str(e))
    _print_result(result)


def cmd_read(args):
    try:
        result = read_workbook(args.input, sheet=args.sheet, cell_range=args.range)
    except ValueError as e:
        _exit_error(str(e))
    _print_result(result)


def cmd_describe(args):
    try:
        result = describe(args.input)
    except ValueError as e:
        _exit_error(str(e))
    _print_result(result)


def cmd_sheets(args):
    try:
        result = list_sheets(args.input)
    except ValueError as e:
        _exit_error(str(e))
    _print_result(result)


def cmd_edit(args):
    try:
        value = json.loads(args.value)
    except json.JSONDecodeError:
        value = args.value
    try:
        result = edit_cell(args.input, args.sheet, args.cell, value)
    except ValueError as e:
        _exit_error(str(e))
    _print_result(result)


def cmd_add_sheet(args):
    try:
        rows = json.loads(args.rows) if args.rows else None
        result = add_sheet(args.input, args.name, rows=rows)
    except (ValueError, json.JSONDecodeError) as e:
        _exit_error(str(e))
    _print_result(result)


def cmd_mcp(args):
    from .mcp_server import run

    run()


def main(argv=None):
    parser = argparse.ArgumentParser(prog="sheetforge", description="Create, read and edit .xlsx files.")
    parser.add_argument("--version", action="version", version=f"%(prog)s {__version__}")
    sub = parser.add_subparsers(dest="command", required=True)

    p_create = sub.add_parser("create", help="Build an .xlsx from a JSON structure or a CSV file.")
    p_create.add_argument("-o", "--output", required=True, help="Output .xlsx path")
    p_create.add_argument("--structure", help='JSON spec, e.g. \'{"sheets": [{"name": "Sales", "rows": [["Jan", 12]]}]}\'')
    p_create.add_argument("--csv", help="CSV file to turn into a workbook")
    p_create.add_argument("--sheet", help="Sheet name when using --csv (default Sheet1)")
    p_create.set_defaults(func=cmd_create)

    p_read = sub.add_parser("read", help="Read rows from a sheet (or every sheet).")
    p_read.add_argument("-i", "--input", required=True, help="Input .xlsx path")
    p_read.add_argument("--sheet", help="Sheet name (default: all sheets)")
    p_read.add_argument("--range", help="Cell range, e.g. A1:C3")
    p_read.set_defaults(func=cmd_read)

    p_desc = sub.add_parser("describe", help="Print workbook info as JSON.")
    p_desc.add_argument("-i", "--input", required=True, help="Input .xlsx path")
    p_desc.set_defaults(func=cmd_describe)

    p_sheets = sub.add_parser("sheets", help="List the sheet names.")
    p_sheets.add_argument("-i", "--input", required=True, help="Input .xlsx path")
    p_sheets.set_defaults(func=cmd_sheets)

    p_edit = sub.add_parser("edit", help="Set one cell (value or '=FORMULA').")
    p_edit.add_argument("-i", "--input", required=True, help="Input .xlsx path")
    p_edit.add_argument("--sheet", required=True, help="Sheet name")
    p_edit.add_argument("--cell", required=True, help="Cell ref, e.g. B2")
    p_edit.add_argument("--value", required=True, help="New value; JSON for numbers/true/false, plain text otherwise, '=SUM(A1:A2)' for a formula")
    p_edit.set_defaults(func=cmd_edit)

    p_add = sub.add_parser("add-sheet", help="Add a new sheet, optionally with rows.")
    p_add.add_argument("-i", "--input", required=True, help="Input .xlsx path")
    p_add.add_argument("--name", required=True, help="New sheet name")
    p_add.add_argument("--rows", help="JSON rows, e.g. '[[\"a\", 1]]'")
    p_add.set_defaults(func=cmd_add_sheet)

    p_mcp = sub.add_parser("mcp", help="Start the MCP server on stdio.")
    p_mcp.set_defaults(func=cmd_mcp)

    args = parser.parse_args(argv)
    if args.command == "create" and not args.csv and not args.structure:
        parser.error("create needs --structure or --csv")
    args.func(args)


if __name__ == "__main__":
    main()
