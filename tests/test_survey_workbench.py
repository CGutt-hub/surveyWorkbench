"""GUI-free regression tests for Survey Workbench (unittest, stdlib only).

Optional dependencies (pyarrow, openpyxl, pypdf, PyQt5) are skipped honestly
when absent. All fixtures live in temporary directories; no participant data.
Run: python -m unittest discover -s tests -v
"""

import csv
import json
import os
import sys
import tempfile
import unittest

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

import config_utils
import exporters
from config_utils import (
    VERSION,
    backup_directory_with_timestamp,
    is_ignored_field_name,
    match_canonical_field,
    match_con_field,
)
from data_extraction import prepare_data_for_extraction, resolve_condition_slot
from exporters import (
    HAS_OPENPYXL,
    HAS_PYARROW,
    MasterfileReadError,
    get_existing_masterfile_pids,
    readout_batch,
    sanitize_formula_value,
    unique_excel_sheet_name,
)
from pdf_handler import PdfExtractionError, extract_pdf_form_fields, extract_pdf_form_fields_batch, unknown_field_names


def sheet_data(pid="P001", sheet="nasa", **fields):
    row = {"participant_id": pid}
    row.update(fields)
    return {pid: {sheet: row}}


class GrammarTests(unittest.TestCase):
    def test_canonical_check_text(self):
        m = match_canonical_field("Check1_3")
        self.assertEqual((m.group(2), m.group(3), m.group(4)), ("Check", "1", "3"))
        m = match_canonical_field("Text13")
        self.assertEqual((m.group(2), m.group(3)), ("Text", "13"))

    def test_not_operator(self):
        for name in ("_Text13", "Text13_n", "_Check5_1", "Check5_n", "_con", "con_n"):
            self.assertTrue(is_ignored_field_name(name), name)
        for name in ("Text13", "Check5_1", "con"):
            self.assertFalse(is_ignored_field_name(name), name)

    def test_con_field(self):
        self.assertIsNotNone(match_con_field("con"))
        self.assertIsNotNone(match_con_field("_con"))
        self.assertEqual(match_con_field("con_sf").group(2), "sf")

    def test_unknown_fields_reported_not_dropped(self):
        fields = {"Text1": "a", "con": "1", "_Text9": "x", "FreeNote": "hi", "participant_id": "P1"}
        self.assertEqual(unknown_field_names(fields), ["FreeNote"])

    def test_version(self):
        self.assertEqual(VERSION, "2.1.0")


class ConRoutingTests(unittest.TestCase):
    def test_resolve_condition_slot(self):
        ordering = {"mode": "custom", "mappings": [
            {"survey": "*", "code": "bl", "order": 1, "meaning": ""},
            {"survey": "*", "code": "sf", "order": 2, "meaning": ""},
        ]}
        self.assertEqual(resolve_condition_slot("nasa", "sf", ordering), 2)
        self.assertEqual(resolve_condition_slot("nasa", "bl", ordering), 1)
        self.assertIsNone(resolve_condition_slot("nasa", "xx", ordering))
        self.assertEqual(
            resolve_condition_slot("nasa", "3", {"mode": "numerical", "mappings": []}), 3)

    def test_prepare_routes_by_con_and_consolidates_checks(self):
        with tempfile.TemporaryDirectory() as tmp:
            folder = os.path.join(tmp, "P001")
            os.makedirs(folder)
            cache = {}
            # File copy 1 carries condition 2, copy 2 carries condition 1:
            # routing must swap them into nasa_2_* / nasa_1_* blocks.
            for fname, fields in (
                ("P001_nasa_1.pdf", {"con": "2", "Check1_1": "", "Check1_3": "Yes",
                                     "Text1": "second", "_Text9": "ignored"}),
                ("P001_nasa_2.pdf", {"con": "1", "Check1_2": "Yes", "Text1": "first"}),
            ):
                path = os.path.join(folder, fname)
                open(path, "wb").close()  # never read: fields come from cache
                cache[path] = fields
            result = prepare_data_for_extraction(
                tmp, "P001", ["nasa"], {"nasa": 2},
                {"mode": "numerical", "mappings": []}, fields_cache=cache)
            nasa = result["nasa"]
            self.assertEqual(nasa["nasa_1_Text1"], "first")
            self.assertEqual(nasa["nasa_2_Text1"], "second")
            self.assertEqual(nasa["nasa_1_Check1"], "2")
            self.assertEqual(nasa["nasa_2_Check1"], "3")
            self.assertNotIn("nasa_1__Text9", nasa)


class FormulaInjectionTests(unittest.TestCase):
    def test_sanitize(self):
        self.assertEqual(sanitize_formula_value("=SUM(A1:A2)"), "'=SUM(A1:A2)")
        self.assertEqual(sanitize_formula_value("+cmd"), "'+cmd")
        self.assertEqual(sanitize_formula_value("-cmd"), "'-cmd")
        self.assertEqual(sanitize_formula_value("@cmd"), "'@cmd")
        self.assertEqual(sanitize_formula_value("\t=cmd"), "'\t=cmd")
        self.assertEqual(sanitize_formula_value("\r=cmd"), "'\r=cmd")
        self.assertEqual(sanitize_formula_value(" =cmd"), "' =cmd")

    def test_numeric_values_untouched(self):
        for value in ("-3", "+2.5", "42", "-0.5e3"):
            self.assertEqual(sanitize_formula_value(value), value)
        self.assertEqual(sanitize_formula_value(7), 7)
        self.assertEqual(sanitize_formula_value("hello"), "hello")
        self.assertEqual(sanitize_formula_value(""), "")


class SheetNameTests(unittest.TestCase):
    def test_collision_suffix_deterministic(self):
        long_a = "a" * 31 + "_alpha"
        long_b = "a" * 31 + "_beta"
        first = unique_excel_sheet_name(long_a, [])
        second = unique_excel_sheet_name(long_b, [first])
        self.assertEqual(len(first), 31)
        self.assertTrue(second.endswith("_2"))
        self.assertEqual(len(second), 31)
        self.assertEqual(unique_excel_sheet_name(long_b, [first, second])[-2:], "_3")
        # Case-insensitive collision also suffixes.
        self.assertEqual(unique_excel_sheet_name("NASA", ["nasa"]), "NASA_2")


class BackupTests(unittest.TestCase):
    def test_backup_instead_of_delete(self):
        with tempfile.TemporaryDirectory() as tmp:
            folder = os.path.join(tmp, "P001")
            os.makedirs(folder)
            with open(os.path.join(folder, "keep.txt"), "w") as f:
                f.write("participant data")
            backup = backup_directory_with_timestamp(folder, timestamp="20261226-120000")
            self.assertFalse(os.path.exists(folder))
            self.assertTrue(os.path.isfile(os.path.join(backup, "keep.txt")))
            self.assertTrue(backup.endswith("P001.backup-20261226-120000"))
            # Second backup at same timestamp gets a deterministic suffix.
            os.makedirs(folder)
            backup2 = backup_directory_with_timestamp(folder, timestamp="20261226-120000")
            self.assertTrue(backup2.endswith("-2"))


class ExporterTests(unittest.TestCase):
    def test_json_export_and_provenance_log(self):
        with tempfile.TemporaryDirectory() as tmp:
            master = os.path.join(tmp, "master.json")
            log = readout_batch(master, ["P001"], sheet_data(Text1="hello"), ["nasa"], {})
            with open(os.path.join(tmp, "master_nasa.json")) as f:
                rows = json.load(f)
            self.assertEqual(rows[0]["participant_id"], "P001")
            self.assertEqual(rows[0]["Text1"], "hello")
            self.assertTrue(log and os.path.isfile(log))
            entry = json.loads(open(log).readline())
            self.assertEqual(entry["tool_version"], VERSION)
            self.assertEqual(entry["participant_ids"], ["P001"])
            self.assertEqual(get_existing_masterfile_pids(master), {"P001"})

    def test_csv_export_sanitizes_formulas(self):
        with tempfile.TemporaryDirectory() as tmp:
            master = os.path.join(tmp, "master.csv")
            readout_batch(master, ["P001"], sheet_data(Text1="=HYPERLINK(1)", Text2="-3"),
                          ["nasa"], {})
            with open(os.path.join(tmp, "master_nasa.csv"), newline="") as f:
                rows = list(csv.DictReader(f))
            self.assertEqual(rows[0]["Text1"], "'=HYPERLINK(1)")
            self.assertEqual(rows[0]["Text2"], "-3")

    def test_corrupt_json_aborts_and_file_unchanged(self):
        with tempfile.TemporaryDirectory() as tmp:
            target = os.path.join(tmp, "master_nasa.json")
            with open(target, "w") as f:
                f.write("{not json")
            before = open(target, "rb").read()
            with self.assertRaises(MasterfileReadError):
                readout_batch(os.path.join(tmp, "master.json"), ["P001"],
                              sheet_data(Text1="x"), ["nasa"], {})
            self.assertEqual(open(target, "rb").read(), before)
            with self.assertRaises(MasterfileReadError):
                get_existing_masterfile_pids(os.path.join(tmp, "master.json"))

    def test_corrupt_csv_aborts_and_file_unchanged(self):
        with tempfile.TemporaryDirectory() as tmp:
            target = os.path.join(tmp, "master_nasa.csv")
            with open(target, "wb") as f:
                f.write(b"participant_id,Text1\nP001,ok,extra-field\n")
            before = open(target, "rb").read()
            with self.assertRaises(MasterfileReadError):
                readout_batch(os.path.join(tmp, "master.csv"), ["P002"],
                              sheet_data(pid="P002", Text1="x"), ["nasa"], {})
            self.assertEqual(open(target, "rb").read(), before)

    def test_corrupt_parquet_aborts_and_file_unchanged(self):
        with tempfile.TemporaryDirectory() as tmp:
            target = os.path.join(tmp, "master_nasa.parquet")
            with open(target, "wb") as f:
                f.write(b"PAR1-not-a-real-parquet")
            before = open(target, "rb").read()
            with self.assertRaises((MasterfileReadError, ValueError)):
                readout_batch(os.path.join(tmp, "master.parquet"), ["P001"],
                              sheet_data(Text1="x"), ["nasa"], {})
            self.assertEqual(open(target, "rb").read(), before)

    def test_parquet_typing(self):
        rows = [
            {"participant_id": "P1", "nasa_1_Check1": "3", "Text1": ""},
            {"participant_id": "P2", "nasa_1_Check1": "", "Text1": "hi"},
        ]
        typed = exporters._parquet_typed_rows(rows, ["participant_id", "nasa_1_Check1", "Text1"])
        self.assertEqual(typed[0]["nasa_1_Check1"], 3)
        self.assertIsNone(typed[1]["nasa_1_Check1"])
        self.assertIsNone(typed[0]["Text1"])

    @unittest.skipUnless(HAS_PYARROW, "pyarrow not installed")
    def test_parquet_export_roundtrip(self):
        import pyarrow.parquet as pq
        with tempfile.TemporaryDirectory() as tmp:
            master = os.path.join(tmp, "master.parquet")
            readout_batch(master, ["P001"], sheet_data(Check1="3", Text1=""),
                          ["nasa"], {})
            table = pq.read_table(os.path.join(tmp, "master_nasa.parquet"))
            row = table.to_pylist()[0]
            self.assertEqual(row["Check1"], 3)
            self.assertIsNone(row["Text1"])
            self.assertEqual(table.schema.metadata[b"survey_workbench_version"].decode(), VERSION)

    @unittest.skipUnless(HAS_OPENPYXL, "openpyxl not installed")
    def test_excel_export_without_installed_excel(self):
        import openpyxl
        with tempfile.TemporaryDirectory() as tmp:
            master = os.path.join(tmp, "master.xlsx")
            data = sheet_data(pid="P002", Text1="=2+2", Check1="1")
            readout_batch(master, ["P002"], data, ["nasa"], {})
            wb = openpyxl.load_workbook(master)
            ws = wb["nasa"]
            headers = [c.value for c in ws[1]]
            self.assertIn("participant_id", headers)
            # Participant 2 -> preassigned row x+1 = 3.
            self.assertEqual(ws.cell(row=3, column=1).value, "P002")
            text_col = headers.index("Text1") + 1
            self.assertEqual(ws.cell(row=3, column=text_col).value, "'=2+2")
            wb.close()
            self.assertEqual(get_existing_masterfile_pids(master), {"P002"})

    @unittest.skipUnless(HAS_OPENPYXL, "openpyxl not installed")
    def test_excel_sheet_collision_and_corrupt_abort(self):
        import openpyxl
        long_a, long_b = "a" * 31 + "_alpha", "a" * 31 + "_beta"
        with tempfile.TemporaryDirectory() as tmp:
            master = os.path.join(tmp, "master.xlsx")
            data = {"P001": {long_a: {"participant_id": "P001", "Text1": "a"},
                             long_b: {"participant_id": "P001", "Text1": "b"}}}
            readout_batch(master, ["P001"], data, [long_a, long_b], {})
            wb = openpyxl.load_workbook(master)
            self.assertEqual(len(wb.sheetnames), 2)
            self.assertTrue(wb.sheetnames[1].endswith("_2"))
            wb.close()

            with open(master, "wb") as f:
                f.write(b"not a workbook")
            before = open(master, "rb").read()
            with self.assertRaises(MasterfileReadError):
                readout_batch(master, ["P001"], sheet_data(Text1="x"), ["nasa"], {})
            self.assertEqual(open(master, "rb").read(), before)
            with self.assertRaises(MasterfileReadError):
                get_existing_masterfile_pids(master)


class PdfErrorTests(unittest.TestCase):
    def test_unreadable_pdf_names_file(self):
        with tempfile.TemporaryDirectory() as tmp:
            bad = os.path.join(tmp, "broken.pdf")
            with open(bad, "wb") as f:
                f.write(b"this is not a pdf")
            with self.assertRaises(PdfExtractionError) as ctx:
                extract_pdf_form_fields(bad)
            self.assertIn("broken.pdf", str(ctx.exception))
            results, errors = extract_pdf_form_fields_batch([bad])
            self.assertEqual(results, {})
            self.assertIn(bad, errors)


class ConfigLoggingTests(unittest.TestCase):
    def test_corrupt_mapping_logged_not_silent(self):
        with tempfile.TemporaryDirectory() as tmp:
            cfg_path = os.path.join(tmp, "survey_workbench.config")
            with open(cfg_path, "w") as f:
                f.write("[study]\nfield_mapping_json = {broken\n")
            original = config_utils.get_config_path
            config_utils.get_config_path = lambda: cfg_path
            try:
                with self.assertLogs("config_utils", level="ERROR"):
                    self.assertEqual(config_utils.load_mapping_from_config("study"), {})
            finally:
                config_utils.get_config_path = original


if __name__ == "__main__":
    unittest.main()
