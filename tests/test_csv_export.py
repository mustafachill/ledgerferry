"""Tests of the CSV export (format v1). Synthetic data only.

Every expected file below is written out by hand from the v1 rules, never
produced by the exporter. Run from the repository root:

    py -3.12 -m unittest tests.test_csv_export
"""

import contextlib
import hashlib
import io
import json
import os
import shutil
import sys
import tempfile
import unittest
from unittest import mock

_HERE = os.path.dirname(os.path.abspath(__file__))
_SRC = os.path.join(os.path.dirname(_HERE), "src")
if _SRC not in sys.path:
    sys.path.insert(0, _SRC)
try:
    from ledgerferry import csv_export
except ImportError:  # the flat layout: the module sits next to its siblings
    sys.path.insert(0, os.path.join(_SRC, "ledgerferry"))
    import csv_export  # noqa: E402

BOM = b"\xef\xbb\xbf"


def rec(data, ret="Ret"):
    return {"ret": ret, "data": data}


class CsvExportCase(unittest.TestCase):
    def setUp(self):
        self.root = tempfile.mkdtemp(prefix="lf-csv-")
        self.addCleanup(shutil.rmtree, self.root, ignore_errors=True)

    # -- building a root --------------------------------------------------
    def ndjson(self, type_name, records):
        # `rec()` leaves the element name as "Ret"; a real record carries the
        # type's own (`InvoiceRet`), and the schema list is keyed by it.
        records = [dict(r, ret=type_name + "Ret") if r["ret"] == "Ret" else r
                   for r in records]
        folder = os.path.join(self.root, "json")
        os.makedirs(folder, exist_ok=True)
        with open(os.path.join(folder, type_name + ".ndjson"), "w",
                  encoding="utf-8") as handle:
            for record in records:
                handle.write(json.dumps(record, ensure_ascii=False) + "\n")

    def report(self, key, payload):
        folder = os.path.join(self.root, "reports")
        os.makedirs(folder, exist_ok=True)
        with open(os.path.join(folder, key + ".json"), "w",
                  encoding="utf-8") as handle:
            json.dump(payload, handle, ensure_ascii=False)

    # -- reading the output -----------------------------------------------
    def raw(self, name):
        with open(os.path.join(self.root, "csv", *name.split("/")),
                  "rb") as handle:
            return handle.read()

    def text(self, name):
        data = self.raw(name)
        self.assertTrue(data.startswith(BOM), name + " has no BOM")
        return data[len(BOM):].decode("utf-8")

    def csv_names(self):
        out = []
        base = os.path.join(self.root, "csv")
        for folder, _dirs, files in os.walk(base):
            for name in files:
                out.append(os.path.relpath(os.path.join(folder, name), base)
                           .replace(os.sep, "/"))
        return sorted(out)


class RecordShapeTests(CsvExportCase):
    def test_flat_records_quote_and_blank_cells(self):
        self.ndjson("Customer", [
            rec({"ListID": "80000001-1", "Name": "Acme, Inc.",
                 "Balance": "10.00"}),
            rec({"ListID": "80000002-1", "Name": "Zoë \"Z\" Ltd",
                 "Phone": "555"}),
        ])
        summary = csv_export.export_root(self.root)
        self.assertEqual(
            self.text("Customer.csv"),
            "ListID,Name,Balance,Phone\r\n"
            "80000001-1,\"Acme, Inc.\",10.00,\r\n"
            "80000002-1,\"Zoë \"\"Z\"\" Ltd\",,555\r\n")
        self.assertEqual(summary["files"], {"csv/Customer.csv": 2})
        self.assertEqual(summary["total_files"], 1)

    def test_key_columns_come_first_then_first_seen_order(self):
        self.ndjson("Customer", [
            rec({"Name": "N1", "ListID": "L1"}),
            rec({"Name": "N2", "Email": "e", "ListID": "L2"}),
        ])
        csv_export.export_root(self.root)
        self.assertEqual(self.text("Customer.csv"),
                         "ListID,Name,Email\r\nL1,N1,\r\nL2,N2,e\r\n")

    def test_nested_single_objects_flatten_to_dotted_columns(self):
        self.ndjson("Invoice", [
            rec({"TxnID": "TX1", "CustomerRef": {"ListID": "C1",
                                                "FullName": "Acme"},
                 "ShipAddress": {"City": "Austin"}}),
            rec({"TxnID": "TX2", "Memo": "m"}),
        ])
        csv_export.export_root(self.root)
        self.assertEqual(
            self.text("Invoice.csv"),
            "TxnID,CustomerRef.ListID,CustomerRef.FullName,ShipAddress.City,"
            "Memo\r\n"
            "TX1,C1,Acme,Austin,\r\n"
            "TX2,,,,m\r\n")
        self.assertEqual(self.csv_names(), ["Invoice.csv"])

    def test_repeated_children_get_their_own_files(self):
        self.ndjson("Invoice", [
            rec({"TxnID": "TX1",
                 "CustomerRef": {"ListID": "C1", "FullName": "Acme"},
                 "InvoiceLineRet": [
                     {"TxnLineID": "L1", "Quantity": "2", "Desc": "x"},
                     {"TxnLineID": "L2", "Amount": "5.00"}],
                 "LinkedTxn": {"TxnID": "PM1", "TxnType": "ReceivePayment"}}),
            # one line is an object, not a list, in the converted JSON
            rec({"TxnID": "TX2",
                 "InvoiceLineRet": {"TxnLineID": "L3", "Desc": "one"}}),
        ])
        summary = csv_export.export_root(self.root)
        self.assertEqual(
            self.text("Invoice.csv"),
            "TxnID,CustomerRef.ListID,CustomerRef.FullName\r\n"
            "TX1,C1,Acme\r\nTX2,,\r\n")
        self.assertEqual(
            self.text("Invoice.InvoiceLineRet.csv"),
            "ParentID,LineNo,TxnLineID,Quantity,Desc,Amount\r\n"
            "TX1,1,L1,2,x,\r\n"
            "TX1,2,L2,,,5.00\r\n"
            "TX2,1,L3,,one,\r\n")
        self.assertEqual(
            self.text("Invoice.LinkedTxn.csv"),
            "ParentID,LineNo,TxnID,TxnType\r\nTX1,1,PM1,ReceivePayment\r\n")
        self.assertEqual(summary["files"], {
            "csv/Invoice.InvoiceLineRet.csv": 3,
            "csv/Invoice.LinkedTxn.csv": 1,
            "csv/Invoice.csv": 2})

    def test_a_list_anywhere_makes_the_name_a_child_kind(self):
        # `Note` does not end in Ret, but it is a list in one record, so the
        # record that has it once must still go to the same child file.
        self.ndjson("Customer", [
            rec({"ListID": "C1", "Note": [{"Text": "a"}, {"Text": "b"}]}),
            rec({"ListID": "C2", "Note": {"Text": "c"}}),
        ])
        csv_export.export_root(self.root)
        self.assertEqual(self.text("Customer.csv"),
                         "ListID\r\nC1\r\nC2\r\n")
        self.assertEqual(
            self.text("Customer.Note.csv"),
            "ParentID,LineNo,Text\r\nC1,1,a\r\nC1,2,b\r\nC2,1,c\r\n")

    def test_single_item_group_line_still_gets_its_child_file(self):
        # One ItemGroupLine is an object in the JSON, not a list. The schema
        # says ItemGroupRet.ItemGroupLine repeats, so it is a child file, not
        # a flattened `ItemGroupLine.*` column set.
        self.ndjson("ItemGroup", [rec({
            "ListID": "G1", "Name": "Kit",
            "ItemGroupLine": {"Quantity": "1",
                              "ItemRef": {"ListID": "I1"}}})])
        csv_export.export_root(self.root)
        self.assertEqual(self.text("ItemGroup.csv"),
                         "ListID,Name\r\nG1,Kit\r\n")
        self.assertEqual(
            self.text("ItemGroup.ItemGroupLine.csv"),
            "ParentID,LineNo,Quantity,ItemRef.ListID\r\nG1,1,1,I1\r\n")

    def test_file_set_does_not_depend_on_how_many_lines_a_company_has(self):
        # Only single-line invoices here: the line file must exist anyway.
        self.ndjson("Invoice", [
            rec({"TxnID": "TX1", "InvoiceLineRet": {"TxnLineID": "L1"}}),
            rec({"TxnID": "TX2", "InvoiceLineRet": {"TxnLineID": "L2"}})])
        csv_export.export_root(self.root)
        self.assertEqual(self.csv_names(),
                         ["Invoice.InvoiceLineRet.csv", "Invoice.csv"])

    def test_single_occurrence_ret_flattens_into_the_parent(self):
        # CashBackInfoRet is one child of a deposit, not a repeated kind.
        self.ndjson("Deposit", [rec({
            "TxnID": "D1",
            "CashBackInfoRet": {"TxnLineID": "c1", "Amount": "5.00"},
            "DepositLineRet": {"TxnLineID": "d1"}})])
        csv_export.export_root(self.root)
        self.assertEqual(
            self.text("Deposit.csv"),
            "TxnID,CashBackInfoRet.TxnLineID,CashBackInfoRet.Amount\r\n"
            "D1,c1,5.00\r\n")
        self.assertEqual(self.csv_names(),
                         ["Deposit.DepositLineRet.csv", "Deposit.csv"])

    def test_same_name_is_split_only_where_the_schema_repeats_it(self):
        # AccountRef repeats inside a CategoryAccountMapping but is one child
        # of an ExpenseLineRet: there it stays a column.
        self.ndjson("Bill", [rec({
            "TxnID": "B1", "ExpenseLineRet": {
                "TxnLineID": "e1", "AccountRef": {"FullName": "Rent"}}})])
        csv_export.export_root(self.root)
        self.assertEqual(
            self.text("Bill.ExpenseLineRet.csv"),
            "ParentID,LineNo,TxnLineID,AccountRef.FullName\r\n"
            "B1,1,e1,Rent\r\n")
        self.assertEqual(self.csv_names(),
                         ["Bill.ExpenseLineRet.csv", "Bill.csv"])

    def test_schema_list_loads_with_and_without_importlib_resources(self):
        self.assertIn("InvoiceRet.InvoiceLineRet",
                      csv_export.repeatable_pairs())
        with mock.patch.object(csv_export, "_resources", None):
            text = csv_export._repeatable_text()
        self.assertIn("\nInvoiceRet.InvoiceLineRet\n", text)

    def test_nested_repeated_grandchildren_item_group_lines(self):
        self.ndjson("Invoice", [rec({
            "TxnID": "TX9",
            "InvoiceLineGroupRet": [
                {"TxnLineID": "G1", "ItemGroupRef": {"FullName": "Kit"},
                 "InvoiceLineRet": [{"TxnLineID": "G1a", "Desc": "p"},
                                    {"TxnLineID": "G1b", "Desc": "q"}]},
                {"TxnLineID": "G2",
                 "InvoiceLineRet": {"TxnLineID": "G2a", "Desc": "r"}}],
            "InvoiceLineRet": {"TxnLineID": "L1"}})])
        summary = csv_export.export_root(self.root)
        self.assertEqual(self.text("Invoice.csv"), "TxnID\r\nTX9\r\n")
        self.assertEqual(
            self.text("Invoice.InvoiceLineGroupRet.csv"),
            "ParentID,LineNo,TxnLineID,ItemGroupRef.FullName\r\n"
            "TX9,1,G1,Kit\r\nTX9,2,G2,\r\n")
        self.assertEqual(
            self.text("Invoice.InvoiceLineGroupRet.InvoiceLineRet.csv"),
            "ParentID,ParentLineNo,LineNo,TxnLineID,Desc\r\n"
            "TX9,1,1,G1a,p\r\nTX9,1,2,G1b,q\r\nTX9,2,1,G2a,r\r\n")
        self.assertEqual(self.text("Invoice.InvoiceLineRet.csv"),
                         "ParentID,LineNo,TxnLineID\r\nTX9,1,L1\r\n")
        self.assertEqual(sorted(summary["files"]), [
            "csv/Invoice.InvoiceLineGroupRet.InvoiceLineRet.csv",
            "csv/Invoice.InvoiceLineGroupRet.csv",
            "csv/Invoice.InvoiceLineRet.csv",
            "csv/Invoice.csv"])

    def test_list_type_children_are_keyed_by_list_id(self):
        self.ndjson("Customer", [rec({
            "ListID": "C1", "Name": "Acme",
            "AdditionalNotesRet": [{"NoteID": "1", "Note": "a"},
                                   {"NoteID": "2", "Note": "b"}]})])
        csv_export.export_root(self.root)
        self.assertEqual(self.text("Customer.csv"),
                         "ListID,Name\r\nC1,Acme\r\n")
        self.assertEqual(
            self.text("Customer.AdditionalNotesRet.csv"),
            "ParentID,LineNo,NoteID,Note\r\nC1,1,1,a\r\nC1,2,2,b\r\n")

    def test_record_without_an_id_is_keyed_by_its_position(self):
        self.ndjson("Preferences", [
            rec({"Mode": "x", "ColorRet": [{"Name": "red"}]}),
            rec({"Mode": "y", "ColorRet": {"Name": "blue"}})])
        csv_export.export_root(self.root)
        self.assertEqual(self.text("Preferences.ColorRet.csv"),
                         "ParentID,LineNo,Name\r\n#1,1,red\r\n#2,1,blue\r\n")

    def test_data_ext_children_single_and_repeated(self):
        self.ndjson("Invoice", [
            rec({"TxnID": "TX1", "DataExtRet": [
                {"OwnerID": "0", "DataExtName": "A",
                 "DataExtType": "STR255TYPE", "DataExtValue": "1"},
                {"OwnerID": "0", "DataExtName": "B",
                 "DataExtType": "STR255TYPE", "DataExtValue": "2"}]}),
            rec({"TxnID": "TX2", "DataExtRet": {
                "OwnerID": "0", "DataExtName": "A",
                "DataExtType": "STR255TYPE", "DataExtValue": "3"}}),
        ])
        csv_export.export_root(self.root)
        self.assertEqual(
            self.text("Invoice.DataExtRet.csv"),
            "ParentID,LineNo,OwnerID,DataExtName,DataExtType,DataExtValue\r\n"
            "TX1,1,0,A,STR255TYPE,1\r\n"
            "TX1,2,0,B,STR255TYPE,2\r\n"
            "TX2,1,0,A,STR255TYPE,3\r\n")

    def test_attributes_text_and_empty_records_lose_nothing(self):
        self.ndjson("Customer", [
            rec({"ListID": "C1", "Name": {"@src": "web", "#text": "Acme"}}),
            rec(""),  # a counted record whose Ret had no children
        ])
        summary = csv_export.export_root(self.root)
        self.assertEqual(
            self.text("Customer.csv"),
            "ListID,Name.@src,Name.#text\r\nC1,web,Acme\r\n,,\r\n")
        self.assertEqual(summary["files"]["csv/Customer.csv"], 2)


class FidelityTests(CsvExportCase):
    def test_unicode_comma_quote_newline_and_formula_text_unchanged(self):
        values = ["café 中文", "a,b", "say \"hi\"", "l1\nl2",
                  "=SUM(A1)", "  padded  ", "ü\r\nx"]
        self.ndjson("Customer", [rec(dict(
            [("ListID", "C1")] + [("F%d" % i, v)
                                  for i, v in enumerate(values)]))])
        csv_export.export_root(self.root)
        data = self.raw("Customer.csv")
        self.assertTrue(data.startswith(BOM))
        self.assertEqual(
            data[len(BOM):].decode("utf-8"),
            "ListID,F0,F1,F2,F3,F4,F5,F6\r\n"
            "C1,café 中文,\"a,b\",\"say \"\"hi\"\"\",\"l1\nl2\","
            "=SUM(A1),  padded  ,\"ü\r\nx\"\r\n")
        # and read back with a CSV reader the cells are the originals
        import csv
        rows = list(csv.reader(io.StringIO(
            data[len(BOM):].decode("utf-8"), newline="")))
        self.assertEqual(rows[1][1:], values)

    def test_two_runs_are_byte_identical_and_rerun_overwrites(self):
        self.ndjson("Invoice", [
            rec({"TxnID": "TX1", "Memo": "m",
                 "InvoiceLineRet": [{"TxnLineID": "L1"}]}),
            rec({"TxnID": "TX2", "Extra": "e"})])
        self.ndjson("Customer", [rec({"ListID": "C1", "Name": "N"})])
        self.report("R1", {"ret": "ReportRet", "data": {
            "ColDesc": [{"@colID": "1", "ColType": "Label",
                         "ColTitle": {"@titleRow": "1", "@value": ""}}]}})
        first = csv_export.export_root(self.root)
        snapshot = {n: self.raw(n) for n in self.csv_names()}
        second = csv_export.export_root(self.root)
        self.assertEqual(first, second)
        self.assertEqual(snapshot, {n: self.raw(n) for n in self.csv_names()})
        self.assertEqual(self.csv_names(), [
            "Customer.csv", "Invoice.InvoiceLineRet.csv", "Invoice.csv",
            "reports/R1.csv"])
        # no temp files are left behind
        self.assertFalse([n for n in self.csv_names() if n.endswith(".tmp")])

    def test_only_csv_is_written(self):
        self.ndjson("Customer", [rec({"ListID": "C1"})])
        self.report("R1", {"ret": "ReportRet", "data": {}})
        with open(os.path.join(self.root, "manifest.json"), "w") as handle:
            handle.write("{}")
        os.makedirs(os.path.join(self.root, "raw"))
        with open(os.path.join(self.root, "raw", "x.xml"), "w") as handle:
            handle.write("<x/>")

        def digest():
            out = {}
            for folder, _d, files in os.walk(self.root):
                if os.path.relpath(folder, self.root).split(os.sep)[0] \
                        == "csv":
                    continue
                for name in files:
                    path = os.path.join(folder, name)
                    with open(path, "rb") as handle:
                        out[path] = hashlib.sha256(handle.read()).hexdigest()
            return out

        before = digest()
        csv_export.export_root(self.root)
        self.assertEqual(before, digest())
        self.assertEqual(sorted(os.listdir(self.root)),
                         ["csv", "json", "manifest.json", "raw", "reports"])


class HousekeepingTests(CsvExportCase):
    def seed_stale(self, listed=True):
        """An earlier export's files (listed in its csv/summary.json, one
        with a killed run's .tmp beside it) plus files that are the user's:
        a CSV of their own, a note, and a file outside csv/ that a
        hand-edited summary names."""
        csv_dir = os.path.join(self.root, "csv")
        os.makedirs(os.path.join(csv_dir, "reports"))
        for name in ("Old.csv", "Old.InvoiceLineRet.csv.tmp",
                     os.path.join("reports", "Gone.csv"), "notes.txt",
                     "Mine.csv"):
            with open(os.path.join(csv_dir, name), "w") as handle:
                handle.write("x")
        with open(os.path.join(self.root, "outside.csv"), "w") as handle:
            handle.write("x")
        if listed:
            with open(os.path.join(csv_dir, "summary.json"), "w",
                      encoding="utf-8") as handle:
                json.dump({"format": 1, "files": {
                    "csv/Old.csv": 1, "csv/Old.InvoiceLineRet.csv": 1,
                    "csv/reports/Gone.csv": 1, "csv/Customer.csv": 1,
                    "csv/../outside.csv": 1, "csv/C:/outside.csv": 1,
                    "csv/notes.txt": 1}}, handle)

    def test_only_files_the_last_summary_listed_are_removed(self):
        """The break: deleting every `*.csv` this run did not write (the
        old rule) removes Mine.csv, which the user put there."""
        self.ndjson("Customer", [rec({"ListID": "C1"})])
        self.seed_stale()
        summary = csv_export.export_root(self.root)
        self.assertEqual(summary["removed"], [
            "csv/Old.InvoiceLineRet.csv.tmp", "csv/Old.csv",
            "csv/reports/Gone.csv"])
        self.assertEqual(self.csv_names(), [
            "Customer.csv", "Mine.csv", "notes.txt", "summary.json"])
        self.assertTrue(os.path.exists(os.path.join(self.root,
                                                    "outside.csv")))

    def test_without_a_summary_no_earlier_file_is_removed(self):
        self.ndjson("Customer", [rec({"ListID": "C1"})])
        self.seed_stale(listed=False)
        summary = csv_export.export_root(self.root)
        self.assertEqual(summary["removed"], [])
        self.assertEqual(self.csv_names(), [
            "Customer.csv", "Mine.csv", "Old.InvoiceLineRet.csv.tmp",
            "Old.csv", "notes.txt", "reports/Gone.csv"])

    def test_a_refused_run_removes_nothing(self):
        self.ndjson("Bad;Name", [rec({"ListID": "X"})])
        self.seed_stale()
        with self.assertRaises(csv_export.CsvExportError):
            csv_export.export_root(self.root)
        self.assertEqual(self.csv_names(), [
            "Mine.csv", "Old.InvoiceLineRet.csv.tmp", "Old.csv",
            "notes.txt", "reports/Gone.csv", "summary.json"])

    def test_type_with_only_slice_parts_is_listed_as_skipped(self):
        self.ndjson("Customer", [rec({"ListID": "C1"})])
        parts = os.path.join(self.root, "json", "parts", "Invoice")
        os.makedirs(parts)
        with open(os.path.join(parts, "a.ndjson"), "w") as handle:
            handle.write(json.dumps(rec({"TxnID": "TX1"})) + "\n")
        # a type that has both its file and parts is not skipped
        os.makedirs(os.path.join(self.root, "json", "parts", "Customer"))
        summary = csv_export.export_root(self.root)
        self.assertEqual(summary["skipped"], [
            "json/parts/Invoice (no json/Invoice.ndjson; the slice parts "
            "are not read)"])
        self.assertEqual(self.csv_names(), ["Customer.csv"])

    def test_failed_start_of_a_type_discards_the_files_already_opened(self):
        node = csv_export._Node("InvoiceRet")
        csv_export._observe_item(node, {
            "TxnID": "TX1", "InvoiceLineRet": {"TxnLineID": "L1"}})
        tables = csv_export._tables_of("Invoice", node)
        real = csv_export._CsvFile
        calls = []

        def flaky(path, header):
            calls.append(path)
            if len(calls) == 2:
                raise OSError("disk full")
            return real(path, header)

        csv_dir = os.path.join(self.root, "csv")
        with mock.patch.object(csv_export, "_CsvFile", flaky):
            with self.assertRaises(OSError):
                csv_export._TypeWriter(csv_dir, "Invoice", tables)
        self.assertEqual(len(calls), 2)
        self.assertEqual(os.listdir(csv_dir), [])


class ReportTests(CsvExportCase):
    def label_column(self):
        return {"@colID": "1", "@dataType": "STRTYPE",
                "ColTitle": {"@titleRow": "1", "@value": ""},
                "ColType": "Label"}

    def test_report_rows_in_row_number_order_with_row_types(self):
        self.report("ProfitAndLoss", {"ret": "ReportRet", "data": {
            "ReportTitle": "P&L",
            "ColDesc": [
                self.label_column(),
                {"@colID": "2", "@dataType": "AMTTYPE",
                 "ColTitle": [{"@titleRow": "1", "@value": "Jan"},
                              {"@titleRow": "2", "@value": "2026"}],
                 "ColType": "Amount"}],
            "ReportData": {
                "DataRow": {"@rowNumber": "2", "ColData": [
                    {"@colID": "1", "@value": "Sales, net"},
                    {"@colID": "2", "@value": "10.00"}]},
                "TextRow": {"@rowNumber": "1", "@value": "Income"},
                "SubtotalRow": {
                    "@rowNumber": "3",
                    "RowData": {"@rowType": "total",
                                "@value": "Total Income"},
                    "ColData": {"@colID": "2", "@value": "10.00"}},
                "TotalRow": {"@rowNumber": "4", "ColData": [
                    {"@colID": "1", "@value": "Net"},
                    {"@colID": "2", "@value": "7.50"}]}}}})
        summary = csv_export.export_root(self.root)
        self.assertEqual(
            self.text("reports/ProfitAndLoss.csv"),
            "RowType,Label,Jan 2026\r\n"
            "text,Income,\r\n"
            "data,\"Sales, net\",10.00\r\n"
            "subtotal,Total Income,10.00\r\n"
            "total,Net,7.50\r\n")
        self.assertEqual(summary["files"],
                         {"csv/reports/ProfitAndLoss.csv": 4})

    def test_cell_without_a_declared_column_is_kept(self):
        self.report("R.c12", {"ret": "ReportRet", "data": {
            "ColDesc": [self.label_column()],
            "ReportData": {"DataRow": {"@rowNumber": "1", "ColData": [
                {"@colID": "1", "@value": "a"},
                {"@colID": "9", "@value": "z"}]}}}})
        csv_export.export_root(self.root)
        self.assertEqual(self.text("reports/R.c12.csv"),
                         "RowType,Label,Column9\r\ndata,a,z\r\n")

    def test_header_only_and_unreadable_reports(self):
        self.report("Empty", {"ret": "ReportRet", "data": {
            "ColDesc": [self.label_column()]}})
        self.report("Refused", None)
        summary = csv_export.export_root(self.root)
        self.assertEqual(self.text("reports/Empty.csv"),
                         "RowType,Label\r\n")
        self.assertEqual(self.csv_names(), ["reports/Empty.csv"])
        self.assertEqual(summary["skipped"],
                         ["reports/Refused.json (not a readable report)"])

    def test_unsafe_report_file_name_is_refused(self):
        self.report("bad name", {"ret": "ReportRet", "data": {}})
        with self.assertRaises(csv_export.CsvExportError):
            csv_export.export_root(self.root)
        self.assertFalse(os.path.exists(os.path.join(self.root, "csv")))


class RefusalTests(CsvExportCase):
    def test_unsafe_type_name_is_refused_before_anything_is_written(self):
        self.ndjson("Customer", [rec({"ListID": "C1"})])
        self.ndjson("Bad;Name", [rec({"ListID": "X"})])
        with self.assertRaises(csv_export.CsvExportError) as caught:
            csv_export.export_root(self.root)
        self.assertIn("record type name", str(caught.exception))
        self.assertFalse(os.path.exists(os.path.join(self.root, "csv")))

    def test_path_traversal_type_name_is_refused(self):
        self.ndjson("a..b", [rec({"ListID": "X"})])
        with self.assertRaises(csv_export.CsvExportError):
            csv_export.export_root(self.root)

    def test_unsafe_child_kind_name_is_refused(self):
        self.ndjson("Customer", [rec({
            "ListID": "C1", "..\\evil": [{"A": "1"}]})])
        with self.assertRaises(csv_export.CsvExportError) as caught:
            csv_export.export_root(self.root)
        self.assertIn("child kind", str(caught.exception))
        self.assertFalse(os.path.exists(os.path.join(self.root, "csv")))

    def test_line_that_is_not_a_record_is_refused(self):
        folder = os.path.join(self.root, "json")
        os.makedirs(folder)
        with open(os.path.join(folder, "Customer.ndjson"), "w") as handle:
            handle.write(json.dumps(rec({"ListID": "C1"})) + "\n{broken\n")
        with self.assertRaises(csv_export.CsvExportError) as caught:
            csv_export.export_root(self.root)
        self.assertIn("line 2", str(caught.exception))

    def test_not_an_extract_root(self):
        with self.assertRaises(csv_export.CsvExportError):
            csv_export.export_root(self.root)  # empty directory
        with self.assertRaises(csv_export.CsvExportError):
            csv_export.export_root(os.path.join(self.root, "missing"))


class MainTests(CsvExportCase):
    def run_main(self, argv):
        out, err = io.StringIO(), io.StringIO()
        with contextlib.redirect_stdout(out), contextlib.redirect_stderr(err):
            code = csv_export.main(argv)
        return code, out.getvalue(), err.getvalue()

    def test_ok_exits_zero(self):
        self.ndjson("Customer", [rec({"ListID": "C1"})])
        code, out, err = self.run_main([self.root])
        self.assertEqual(code, 0)
        self.assertIn("1 files, 1 rows", out)
        self.assertEqual(err, "")

    def test_bad_arguments_and_bad_root_exit_two(self):
        self.assertEqual(self.run_main([])[0], 2)
        self.assertEqual(self.run_main(["a", "b"])[0], 2)
        code, _out, err = self.run_main([self.root])  # empty dir
        self.assertEqual(code, 2)
        self.assertEqual(len(err.strip().splitlines()), 1)

    def test_unexpected_error_is_one_line_without_traceback(self):
        self.ndjson("Customer", [rec({"ListID": "C1"})])
        with mock.patch.object(csv_export, "export_root",
                               side_effect=RuntimeError("boom\nsecond")):
            code, _out, err = self.run_main([self.root])
        self.assertEqual(code, 1)
        self.assertEqual(err.strip().splitlines(),
                         ["csv_export: unexpected error: RuntimeError: boom"])


if __name__ == "__main__":
    unittest.main()
