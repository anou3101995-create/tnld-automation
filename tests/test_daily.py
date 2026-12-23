"""Synthetic tests for the daily-sheet parser and validators."""
from __future__ import annotations

import os
import tempfile
import unittest
from datetime import date

from openpyxl import Workbook

from worker.tnld_lib.daily import (
    StructureError,
    fingerprint,
    norm_product,
    parse_daily_sheet,
    parse_sheet_name,
    read_delivery_rows,
    to_date,
    to_number,
    validate_row,
)


HEADERS = [
    "No.", "Truck no.", "Refinery", "Delivery no.", "Invoice No.", "Product",
    "Quantity (ltrs)", "Lrt 30°C", "Temp.Orig.", "Den.obs", "Loaded date",
    "Received date", "Temp. (receive)", "Den.obs", "REMARK", "PO", "IM4 no.", "Date", "tank",
]


def grid_for(*data_rows):
    grid = [[None] * len(HEADERS) for _ in range(4)]
    grid.append(HEADERS)
    grid.extend([list(row) + [None] * (len(HEADERS) - len(row)) for row in data_rows])
    return grid


def row_values(
    serial="1", truck="TEST-0001", refinery="Thailoil", delivery="DEL-00001",
    invoice="1234567890", product="REGULAR91", quantity=42000, lrt30=42000,
    temp_orig=30, den_orig=0.8231, loaded="21.12.2026", received="21.12.2026",
    temp_recv=29, den_recv=0.8230, remark="Synthetic", po="PO-1", im4="IM4-1",
    date_s="21.12.2026", tank="TEST-TANK",
):
    return [serial, truck, refinery, delivery, invoice, product, quantity, lrt30,
            temp_orig, den_orig, loaded, received, temp_recv, den_recv, remark,
            po, im4, date_s, tank]


def codes(flags):
    return {item["code"] for item in flags}


class DailyParsingTests(unittest.TestCase):
    def test_sheet_name_parsing_and_station(self):
        parsed = parse_sheet_name("  TNLD 21.12.2026 Thailoil  ")
        self.assertTrue(parsed["is_daily"])
        self.assertEqual(parsed["sheet_date"], date(2026, 12, 21))
        self.assertEqual(parsed["station"], "Thailoil")
        self.assertFalse(parse_sheet_name("SUMMERY TNLD 21.12.2026")["is_daily"])
        self.assertFalse(parse_sheet_name("TNLD 32.12.2026 invalid")["is_daily"])

    def test_extra_tank_column_and_header_text_mapping(self):
        row = parse_daily_sheet("TNLD 21.12.2026 Test", grid_for(row_values()))[0]
        self.assertEqual(row["truck"], "TEST-0001")
        self.assertEqual(row["lrt30_l"], 42000.0)
        self.assertEqual(row["den_orig"], 0.8231)
        self.assertEqual(row["den_recv"], 0.823)
        self.assertEqual(row["source_row"], 6)
        self.assertNotIn("tank", row)

    def test_header_mapping_tolerates_case_and_spaces(self):
        headers = [f" {item.upper()} " if item != "Den.obs" else item for item in HEADERS]
        grid = grid_for(row_values())
        grid[4] = headers
        row = parse_daily_sheet("TNLD 21.12.2026 Test", grid)[0]
        self.assertEqual(row["product"], "REGULAR91")

    def test_carry_forward_merged_group_cells(self):
        first = row_values()
        second = row_values(serial="2", truck="TEST-0002", delivery="DEL-00002", invoice="1234567891",
                            refinery=None, po=None, im4=None, date_s=None)
        rows = parse_daily_sheet("TNLD 21.12.2026 Test", grid_for(first, second))
        self.assertEqual(len(rows), 2)
        for field, expected in (("refinery", "Thailoil"), ("po", "PO-1"), ("im4", "IM4-1"), ("date_s", "2026-12-21")):
            self.assertEqual(rows[1][field], expected)

    def test_stop_at_total_and_first_blank_row(self):
        first = row_values()
        second = row_values(serial="2", truck="TEST-0002", delivery="DEL-00002", invoice="1234567891")
        total = ["TOTAL"] + [None] * (len(HEADERS) - 1)
        self.assertEqual(len(parse_daily_sheet("TNLD 21.12.2026 Test", grid_for(first, total, second))), 1)
        grid = grid_for(first, [None] * len(HEADERS), second)
        self.assertEqual(len(parse_daily_sheet("TNLD 21.12.2026 Test", grid)), 1)

    def test_structure_error_for_missing_required_header(self):
        grid = grid_for(row_values())
        grid[4] = [header for header in HEADERS if header != "Truck no."]
        with self.assertRaises(StructureError):
            parse_daily_sheet("TNLD 21.12.2026 Test", grid)

    def test_product_normalization(self):
        expected = {"REGULAR91": "REGULAR91", "regular 91": "REGULAR91", "REGULAR": "REGULAR", "Gasoil": "Gasoil"}
        for source, canonical in expected.items():
            with self.subTest(source=source):
                self.assertEqual(norm_product(source), canonical)
        self.assertIsNone(norm_product("unknown fuel"))

    def test_number_and_known_date_parsing(self):
        self.assertEqual(to_number("\t0.8227"), 0.8227)
        self.assertEqual(to_number(" 71,713 "), 71713.0)
        self.assertEqual(to_number("n/a"), None)
        self.assertEqual(to_date("21.12.2026"), date(2026, 12, 21))
        self.assertEqual(to_date("21/12/2026"), date(2026, 12, 21))

    def test_text_number_normalised_warning_is_preserved(self):
        row = parse_daily_sheet(
            "TNLD 21.12.2026 Test",
            grid_for(row_values(quantity="42,000", den_orig="\t0.8227")),
        )[0]
        self.assertEqual(row["den_orig"], 0.8227)
        self.assertEqual(row["raw"]["den_orig"], "\t0.8227")
        warnings = [flag for flag in row["flags"] if flag["code"] == "TEXT_NUMBER_NORMALISED"]
        self.assertIn("den_orig", {warning["field"] for warning in warnings})
        self.assertEqual(next(w for w in warnings if w["field"] == "den_orig")["value"], "\t0.8227")

    def test_validation_missing_required_and_invalid_product_date(self):
        missing = {"truck": "", "refinery": "R", "delivery_no": "D", "invoice_no": "1234567890",
                   "product": "Gasoil", "quantity_l": 1, "lrt30_l": 1, "den_orig": 0.8,
                   "loaded_date": None, "received_date": "2026-12-21", "date_s": "2026-12-21", "remark": "x"}
        self.assertIn("MISSING_REQUIRED", codes(validate_row(missing)))
        invalid_product = dict(missing, truck="T", loaded_date="2026-12-20", product=None,
                               raw={"product": "diesel", "loaded_date": "31/31/2026"})
        found = codes(validate_row(invalid_product))
        self.assertIn("INVALID_PRODUCT", found)
        self.assertIn("INVALID_DATE", found)

    def test_validation_lrt_invoice_density_and_period(self):
        base = {
            "truck": "TEST-0001", "refinery": "Thailoil", "delivery_no": "DEL-00001",
            "invoice_no": "880437035", "product": "REGULAR", "quantity_l": 42000,
            "lrt30_l": 71713, "den_orig": 0.8321, "loaded_date": "2026-12-21",
            "received_date": "2026-12-21", "date_s": "2026-12-21", "remark": "Synthetic",
            "serial_no": "1", "raw": {},
        }
        found = codes(validate_row(base, period="2026-12", density_peers=[0.8231]))
        self.assertTrue({"LRT30_QTY_MISMATCH", "INVOICE_LENGTH", "DENSITY_OUTLIER"}.issubset(found))
        self.assertIn("INVALID_DATE", codes(validate_row(base, period="2027-01")))

    def test_zero_quantity_with_nonzero_lrt30_is_a_mismatch(self):
        base = {
            "truck": "TEST-0001", "refinery": "Thailoil", "delivery_no": "DEL-00001",
            "invoice_no": "1234567890", "product": "REGULAR", "quantity_l": 0,
            "lrt30_l": 1, "den_orig": 0.8231, "loaded_date": "2026-12-21",
            "received_date": "2026-12-21", "date_s": "2026-12-21", "remark": "Synthetic",
        }
        self.assertIn("LRT30_QTY_MISMATCH", codes(validate_row(base)))

    def test_duplicate_serial_invoice_delivery_and_existing_invoice(self):
        base = {"serial_no": "1", "invoice_no": "1234567890", "delivery_no": "D-1"}
        flags = validate_row(base, duplicate_serial=True, duplicate_invoice=True, duplicate_delivery=True)
        self.assertTrue({"DUPLICATE_SERIAL", "DUPLICATE_INVOICE", "DUPLICATE_DELIVERY"}.issubset(codes(flags)))
        existing = validate_row(base, summary_existing_invoices={"1234567890"})
        self.assertIn("DUPLICATE_INVOICE", codes(existing))

    def test_parser_marks_duplicate_values_on_each_affected_row(self):
        first = row_values(serial="5", invoice="1234567890", delivery="SAME")
        second = row_values(serial="5", truck="TEST-0002", invoice="1234567890", delivery="SAME")
        rows = parse_daily_sheet("TNLD 21.12.2026 Test", grid_for(first, second))
        self.assertEqual(len(rows), 2)
        for row in rows:
            self.assertTrue({"DUPLICATE_SERIAL", "DUPLICATE_INVOICE", "DUPLICATE_DELIVERY"}.issubset(codes(row["flags"])))

    def test_fingerprint_is_stable_and_sensitive_to_source_identity(self):
        row = parse_daily_sheet("TNLD 21.12.2026 Test", grid_for(row_values()))[0]
        self.assertEqual(fingerprint(row), fingerprint(dict(row)))
        changed = dict(row, source_row=7)
        self.assertNotEqual(fingerprint(row), fingerprint(changed))
        self.assertEqual(row["source_fingerprint"], fingerprint(row))

    def test_read_delivery_rows_filters_by_date_s_and_reports_other_period(self):
        wb = Workbook()
        ws = wb.active
        ws.title = " TNLD 21.12.2026 Test "
        for row in grid_for(row_values(), row_values(serial="2", truck="TEST-0002", delivery="DEL-00002",
                                                      invoice="1234567891", date_s="01.01.2027", received="01.01.2027")):
            ws.append(row)
        with tempfile.TemporaryDirectory() as directory:
            path = os.path.join(directory, "synthetic.xlsx")
            wb.save(path)
            wb.close()
            result = read_delivery_rows(path, "2026-12")
        self.assertEqual(len(result["rows"]), 1)
        self.assertEqual(result["rows"][0]["date_s"], "2026-12-21")
        self.assertEqual(result["sheets"][0]["name"], " TNLD 21.12.2026 Test ")
        self.assertTrue(any("outside requested period" in error for error in result["errors"]))


if __name__ == "__main__":
    unittest.main()
