"""Tests run against workbooks built on the fly, no fixtures needed."""

import json
import os
import subprocess
import sys
import tempfile
import unittest

sys.path.insert(0, os.path.join(os.path.dirname(__file__), ".."))

from sheetforge import (  # noqa: E402
    add_sheet,
    create_workbook,
    describe,
    edit_cell,
    list_sheets,
    read_workbook,
    workbook_from_csv,
)

STRUCTURE = {
    "sheets": [
        {"name": "Sales", "rows": [["Month", "Units"], ["Jan", 12], ["Feb", 19], ["Total", "=SUM(B2:B3)"]],
         "freeze": "A2", "widths": {"A": 12, "B": 8}},
        {"name": "Notes", "rows": [["hello", "world"]]},
    ]
}
CSV = "month,units\nJan,12\nFeb,19\nMar,8\n"


class TestSheetforge(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.tmp = tempfile.mkdtemp()
        cls.csv = os.path.join(cls.tmp, "sales.csv")
        with open(cls.csv, "w", encoding="utf-8") as f:
            f.write(CSV)

    def out(self, name):
        return os.path.join(self.tmp, name)

    def _check_file(self, path):
        self.assertTrue(os.path.isfile(path))
        self.assertGreater(os.path.getsize(path), 100)

    def test_create_two_sheets(self):
        result = create_workbook(STRUCTURE, self.out("two.xlsx"))
        self.assertEqual(result["sheets"], ["Sales", "Notes"])
        self._check_file(self.out("two.xlsx"))

    def test_read_back_values_and_formula(self):
        create_workbook(STRUCTURE, self.out("read.xlsx"))
        data = read_workbook(self.out("read.xlsx"), sheet="Sales")
        self.assertEqual(data["rows"][0], ["Month", "Units"])
        self.assertEqual(data["rows"][1], ["Jan", 12])
        self.assertEqual(data["rows"][3], ["Total", "=SUM(B2:B3)"])
        self.assertEqual(data["dimensions"], "A1:B4")

    def test_read_all_sheets(self):
        create_workbook(STRUCTURE, self.out("all.xlsx"))
        data = read_workbook(self.out("all.xlsx"))
        self.assertEqual(set(data["sheets"]), {"Sales", "Notes"})
        self.assertEqual(data["sheets"]["Notes"]["rows"], [["hello", "world"]])

    def test_read_range(self):
        create_workbook(STRUCTURE, self.out("range.xlsx"))
        data = read_workbook(self.out("range.xlsx"), sheet="Sales", cell_range="A1:B2")
        self.assertEqual(data["rows"], [["Month", "Units"], ["Jan", 12]])

    def test_describe(self):
        create_workbook(STRUCTURE, self.out("desc.xlsx"))
        info = describe(self.out("desc.xlsx"))
        self.assertEqual([s["name"] for s in info["sheets"]], ["Sales", "Notes"])
        self.assertEqual(info["sheets"][0]["rows"], 4)
        self.assertEqual(info["sheets"][0]["columns"], 2)
        self.assertGreater(info["size_bytes"], 100)

    def test_list_sheets(self):
        create_workbook(STRUCTURE, self.out("list.xlsx"))
        self.assertEqual(list_sheets(self.out("list.xlsx")), ["Sales", "Notes"])

    def test_edit_cell_value(self):
        create_workbook(STRUCTURE, self.out("edit.xlsx"))
        result = edit_cell(self.out("edit.xlsx"), "Sales", "B2", 99)
        self.assertEqual(result["value"], 99)
        self.assertEqual(read_workbook(self.out("edit.xlsx"), sheet="Sales")["rows"][1], ["Jan", 99])

    def test_edit_cell_formula(self):
        create_workbook(STRUCTURE, self.out("editf.xlsx"))
        edit_cell(self.out("editf.xlsx"), "Sales", "B4", "=SUM(B2:B3)")
        self.assertEqual(read_workbook(self.out("editf.xlsx"), sheet="Sales")["rows"][3][1], "=SUM(B2:B3)")

    def test_add_sheet(self):
        create_workbook(STRUCTURE, self.out("add.xlsx"))
        result = add_sheet(self.out("add.xlsx"), "Extra", rows=[["a", 1], ["b", 2]])
        self.assertEqual(result["sheets"], ["Sales", "Notes", "Extra"])
        self.assertEqual(read_workbook(self.out("add.xlsx"), sheet="Extra")["rows"], [["a", 1], ["b", 2]])

    def test_add_empty_sheet(self):
        create_workbook(STRUCTURE, self.out("adde.xlsx"))
        add_sheet(self.out("adde.xlsx"), "Blank")
        self.assertIn("Blank", list_sheets(self.out("adde.xlsx")))

    def test_from_csv_numbers(self):
        result = workbook_from_csv(self.csv, self.out("csv.xlsx"), sheet="Data")
        self.assertEqual(result["sheets"], ["Data"])
        data = read_workbook(self.out("csv.xlsx"), sheet="Data")
        self.assertEqual(data["rows"][0], ["month", "units"])
        self.assertEqual(data["rows"][1], ["Jan", 12])
        self.assertIsInstance(data["rows"][1][1], int)

    def test_bad_output_extension(self):
        with self.assertRaises(ValueError):
            create_workbook(STRUCTURE, self.out("bad.csv"))

    def test_no_sheets(self):
        with self.assertRaises(ValueError):
            create_workbook({"sheets": []}, self.out("bad.xlsx"))

    def test_duplicate_sheet_name(self):
        with self.assertRaises(ValueError):
            create_workbook({"sheets": [{"name": "A", "rows": []}, {"name": "A", "rows": []}]}, self.out("bad.xlsx"))

    def test_bad_sheet_name(self):
        with self.assertRaises(ValueError):
            create_workbook({"sheets": [{"name": "A/B", "rows": []}]}, self.out("bad.xlsx"))

    def test_bad_cell_value(self):
        with self.assertRaises(ValueError):
            create_workbook({"sheets": [{"name": "A", "rows": [[{"x": 1}]]}]}, self.out("bad.xlsx"))

    def test_missing_file(self):
        with self.assertRaises(ValueError):
            read_workbook(self.out("nope.xlsx"))
        with self.assertRaises(ValueError):
            describe(self.out("nope.xlsx"))
        with self.assertRaises(ValueError):
            list_sheets(self.out("nope.xlsx"))

    def test_unknown_sheet(self):
        create_workbook(STRUCTURE, self.out("unk.xlsx"))
        with self.assertRaises(ValueError):
            read_workbook(self.out("unk.xlsx"), sheet="Nope")
        with self.assertRaises(ValueError):
            edit_cell(self.out("unk.xlsx"), "Nope", "A1", 1)

    def test_bad_cell_ref(self):
        create_workbook(STRUCTURE, self.out("cell.xlsx"))
        with self.assertRaises(ValueError):
            edit_cell(self.out("cell.xlsx"), "Sales", "ZZ", 1)
        with self.assertRaises(ValueError):
            edit_cell(self.out("cell.xlsx"), "Sales", "A0", 1)

    def test_add_existing_sheet(self):
        create_workbook(STRUCTURE, self.out("dup.xlsx"))
        with self.assertRaises(ValueError):
            add_sheet(self.out("dup.xlsx"), "Sales")

    def test_bad_range(self):
        create_workbook(STRUCTURE, self.out("rng.xlsx"))
        with self.assertRaises(ValueError):
            read_workbook(self.out("rng.xlsx"), sheet="Sales", cell_range="A1")

    def test_cli_create_read_describe(self):
        env = dict(os.environ, PYTHONPATH=os.path.join(os.path.dirname(__file__), ".."))
        spec = json.dumps(STRUCTURE)
        out = self.out("cli.xlsx")
        run = subprocess.run([sys.executable, "-m", "sheetforge.cli", "create", "-o", out, "--structure", spec],
                             capture_output=True, text=True, env=env)
        self.assertEqual(run.returncode, 0, run.stderr)
        self.assertEqual(json.loads(run.stdout)["sheets"], ["Sales", "Notes"])
        run = subprocess.run([sys.executable, "-m", "sheetforge.cli", "read", "-i", out, "--sheet", "Sales"],
                             capture_output=True, text=True, env=env)
        self.assertEqual(json.loads(run.stdout)["rows"][1], ["Jan", 12])
        run = subprocess.run([sys.executable, "-m", "sheetforge.cli", "describe", "-i", out],
                             capture_output=True, text=True, env=env)
        self.assertEqual(len(json.loads(run.stdout)["sheets"]), 2)

    def test_cli_csv_and_edit(self):
        env = dict(os.environ, PYTHONPATH=os.path.join(os.path.dirname(__file__), ".."))
        out = self.out("cli_csv.xlsx")
        run = subprocess.run([sys.executable, "-m", "sheetforge.cli", "create", "-o", out, "--csv", self.csv],
                             capture_output=True, text=True, env=env)
        self.assertEqual(run.returncode, 0, run.stderr)
        self._check_file(out)
        run = subprocess.run([sys.executable, "-m", "sheetforge.cli", "edit", "-i", out,
                              "--sheet", "Sheet1", "--cell", "B2", "--value", "42"],
                             capture_output=True, text=True, env=env)
        self.assertEqual(run.returncode, 0, run.stderr)
        self.assertEqual(json.loads(run.stdout)["value"], 42)

    def test_cli_bad_spec_fails(self):
        env = dict(os.environ, PYTHONPATH=os.path.join(os.path.dirname(__file__), ".."))
        run = subprocess.run([sys.executable, "-m", "sheetforge.cli", "create", "-o", self.out("x.xlsx"),
                              "--structure", '{"sheets": []}'],
                             capture_output=True, text=True, env=env)
        self.assertNotEqual(run.returncode, 0)
        self.assertIn("error", run.stderr)

    def test_mcp_tools_list_and_create(self):
        env = dict(os.environ, PYTHONPATH=os.path.join(os.path.dirname(__file__), ".."))
        reqs = [
            {"jsonrpc": "2.0", "id": 1, "method": "initialize", "params": {"protocolVersion": "2024-11-05"}},
            {"jsonrpc": "2.0", "id": 2, "method": "tools/list"},
            {"jsonrpc": "2.0", "id": 3, "method": "tools/call", "params": {
                "name": "create_workbook",
                "arguments": {"structure": STRUCTURE, "output": self.out("mcp.xlsx")}}},
        ]
        proc = subprocess.run([sys.executable, "-m", "sheetforge.cli", "mcp"],
                              input="\n".join(json.dumps(r) for r in reqs),
                              capture_output=True, text=True, env=env)
        self.assertEqual(proc.returncode, 0, proc.stderr)
        lines = [json.loads(l) for l in proc.stdout.strip().splitlines()]
        tools = [t["name"] for t in lines[1]["result"]["tools"]]
        self.assertIn("create_workbook", tools)
        self.assertIn("edit_cell", tools)
        payload = json.loads(lines[2]["result"]["content"][0]["text"])
        self.assertEqual(payload["sheets"], ["Sales", "Notes"])
        self._check_file(self.out("mcp.xlsx"))


if __name__ == "__main__":
    unittest.main()
