"""Black-box contract checks for AUTO-1; optional lane modules skip until merged."""
from __future__ import annotations

import importlib
import inspect
import json
import re
import sys
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
INTERFACES = ROOT / "docs" / "INTERFACES.md"
ACCEPTANCE = ROOT / "docs" / "ACCEPTANCE-TESTS.md"

# Public callable -> required leading parameter names from docs/INTERFACES.md.
PUBLIC_CALLS = {
    "worker.tnld_lib.store": {
        "Store.__init__": ["self", "db_path"],
        "Store.init_schema": ["self"],
        "Store.known_fingerprints": ["self", "period"],
        "Store.begin_batch": ["self", "trigger", "period"],
        "Store.finish_batch": ["self", "batch_id", "status", "rows_in", "rows_added", "backup_paths", "verify_ok", "message"],
        "Store.put_rows": ["self", "batch_id", "period", "rows", "status"],
        "Store.set_status": ["self", "fingerprint", "status", "flags_json"],
        "Store.get_rows": ["self", "period", "status"],
        "Store.get_batch": ["self", "batch_id"],
        "Store.export_csv": ["self", "csv_path", "period"],
    },
    "worker.tnld_lib.rollover": {
        "period_for_date": ["d"], "resolve_period": ["config", "received_date"],
        "split_rows_by_period": ["rows"], "check_template": ["template_path", "period"],
        "new_month": ["config", "period", "template_path"], "close_month": ["config", "period"],
    },
    "worker.tnld_lib.daily": {
        "norm_product": ["v"], "to_number": ["v"], "to_date": ["v"],
        "parse_sheet_name": ["name"], "parse_daily_sheet": ["name", "grid"],
        "read_delivery_rows": ["delivery_path", "period", "summary_existing_invoices"],
        "validate_row": ["row"], "fingerprint": ["row"],
    },
    "worker.tnld_lib.delivery": {
        "find_summary_sheet": ["wb_sheetnames", "prefix"],
        "append_summary_rows": ["delivery_path", "period", "rows", "config", "backup_path"],
    },
    "worker.tnld_lib.excel": {
        "sha256_file": ["path"], "backup_file": ["src", "backup_dir"],
        "sync_copy": ["src", "dst", "backup_dir"], "is_open_in_excel": ["path"],
        "excel_usable": [], "excel_app": ["visible"], "open_saved_workbook": ["app", "path", "read_only"],
        "ensure_automatic_calculation": ["app"],
    },
    "worker.tnld_lib.transit": {
        "append_operation_and_transit": ["transit_path", "period", "rows", "config", "backup_dir"],
    },
    "worker.tnld_lib.verify": {
        "verify_after_write": ["delivery_path", "transit_path", "period", "expected_rows", "row_map", "pre_hashes"],
    },
}


class ContractTests(unittest.TestCase):
    def test_required_docs_exist_and_acceptance_covers_all_cases(self):
        self.assertTrue(INTERFACES.is_file(), "docs/INTERFACES.md is required")
        self.assertTrue(ACCEPTANCE.is_file(), "docs/ACCEPTANCE-TESTS.md is required")
        text = ACCEPTANCE.read_text(encoding="utf-8")
        for number in range(1, 12):
            self.assertRegex(text, rf"(?m)^## T{number} —", f"Acceptance case T{number} is missing")
        for expected in ("146–164", "149–167", "148–166", "7–147", "71,713", "42,000", "880437035", "17:40", "2027-01"):
            self.assertIn(expected, text)

    def test_config_period_contract_when_config_is_available(self):
        path = ROOT / "config.example.json"
        if not path.is_file():
            self.skipTest("config.example.json not merged yet (L2 deliverable)")
        data = json.loads(path.read_text(encoding="utf-8"))
        periods = data.get("periods")
        self.assertIsInstance(periods, dict, "config.example.json must define a periods object")
        self.assertIn("2026-12", periods)
        self.assertIn("2027-01", periods)

    def test_schema_contract_when_schema_is_available(self):
        path = ROOT / "worker" / "tnld_lib" / "schema.sql"
        if not path.is_file():
            self.skipTest("worker/tnld_lib/schema.sql not merged yet (L2 deliverable)")
        sql = path.read_text(encoding="utf-8")
        for table in ("batches", "daily_rows"):
            self.assertRegex(sql, rf"(?is)CREATE\s+TABLE\s+(?:IF\s+NOT\s+EXISTS\s+)?[\"`]?{table}\b")
        self.assertRegex(sql, r"(?is)source_fingerprint\s+TEXT\s+(?:UNIQUE\s+NOT\s+NULL|NOT\s+NULL\s+UNIQUE)")

    def test_flags_match_interface_contract(self):
        text = INTERFACES.read_text(encoding="utf-8")
        section = re.search(r"(?ms)^Validation codes.*?(?=^`parse_delivery_sheet|\Z)", text)
        self.assertIsNotNone(section, "Could not locate Validation codes section in INTERFACES")
        codes = set(re.findall(r"`([A-Z][A-Z0-9_]+)`", section.group(0)))
        expected = {
            "MISSING_REQUIRED", "INVALID_PRODUCT", "INVALID_DATE", "LRT30_QTY_MISMATCH",
            "INVOICE_LENGTH", "DENSITY_OUTLIER", "DUPLICATE_SERIAL", "DUPLICATE_INVOICE",
            "DUPLICATE_DELIVERY", "TEXT_NUMBER_NORMALISED",
        }
        self.assertEqual(codes, expected, "Flag code set changed; update contract deliberately")
        doc = ACCEPTANCE.read_text(encoding="utf-8")
        for code in expected:
            self.assertIn(code, doc, f"Acceptance document does not mention {code}")

    def test_row_dictionary_keys_are_documented(self):
        text = INTERFACES.read_text(encoding="utf-8")
        section = re.search(r"(?ms)^## 1\. Row dictionary.*?(?=^## 2\.)", text)
        self.assertIsNotNone(section, "Could not locate TxRow dictionary")
        first_cells = re.findall(r"(?m)^\|\s*([^|]+?)\s*\|", section.group(0))
        documented = set()
        for cell in first_cells:
            documented.update(re.findall(r"\b[a-z][a-z0-9_]*\b", cell))
        required = {
            "truck", "refinery", "delivery_no", "invoice_no", "product", "remark", "po", "im4",
            "quantity_l", "lrt30_l", "temp_orig", "den_orig", "temp_recv", "den_recv",
            "loaded_date", "received_date", "date_s", "source_sheet", "source_row",
            "source_fingerprint", "raw",
        }
        self.assertTrue(required <= documented, f"Undocumented TxRow keys: {sorted(required - documented)}")

    def test_optional_public_modules_and_signatures(self):
        checked = 0
        absent = []
        for module_name, symbols in PUBLIC_CALLS.items():
            module_file = ROOT.joinpath(*module_name.split("." )).with_suffix(".py")
            if not module_file.is_file():
                absent.append(module_name)
                continue
            module = importlib.import_module(module_name)
            checked += 1
            for public_name, expected_params in symbols.items():
                target = module
                for part in public_name.split("."):
                    target = getattr(target, part, None)
                    self.assertIsNotNone(target, f"{module_name}.{public_name} is missing")
                actual = list(inspect.signature(target).parameters)
                self.assertEqual(actual[:len(expected_params)], expected_params,
                                 f"Signature mismatch for {module_name}.{public_name}")
        if not checked:
            self.skipTest("No contract modules merged yet; absent: " + ", ".join(absent))

    def test_optional_n8n_workflows_are_valid_and_secret_free(self):
        paths = [ROOT / "n8n" / "tnld-daily-workflow.json", ROOT / "n8n" / "tnld-error-workflow.json"]
        present = [p for p in paths if p.is_file()]
        if not present:
            self.skipTest("n8n workflow JSON files not merged yet (L1 deliverable)")
        for path in present:
            raw = path.read_text(encoding="utf-8")
            workflow = json.loads(raw)
            self.assertIsInstance(workflow, dict)
            nodes = workflow.get("nodes", [])
            self.assertIsInstance(nodes, list)
            type_names = [str(node.get("type", "")).lower() for node in nodes]
            lowered = re.sub(r'(:\s*")=', r"\1", raw.lower())  # n8n expressions may start with ={{ ... }}
            self.assertNotRegex(lowered, r'"(?:token|secret|password|api[_-]?key)"\s*:\s*"(?!\{\{|\$env)[^"\n]{6,}"',
                                f"Possible hardcoded credential in {path.relative_to(ROOT)}")
            if path.name == "tnld-daily-workflow.json":
                for required_type in ("scheduletrigger", "manualtrigger", "webhook", "executecommand"):
                    self.assertTrue(any(required_type in kind for kind in type_names), f"Missing node type {required_type}")
                self.assertEqual(workflow.get("name"), "TNLD Daily Auto", "Unexpected workflow name")
                self.assertTrue(any("tnld_webhook_token" in str(node).lower() for node in nodes),
                                "Webhook token must be sourced from TNLD_WEBHOOK_TOKEN environment")
            if path.name == "tnld-error-workflow.json":
                self.assertTrue(any("errortrigger" in kind for kind in type_names), "Missing Error Trigger node")

    def test_optional_power_query_files_are_nonempty_let_bodies(self):
        paths = sorted((ROOT / "reports" / "queries").glob("*.m")) if (ROOT / "reports" / "queries").is_dir() else []
        if not paths:
            self.skipTest("Power Query .m files not merged yet (L5 deliverable)")
        for path in paths:
            body = path.read_text(encoding="utf-8-sig").strip()
            self.assertTrue(body, f"{path.name} is empty")
            self.assertRegex(body, r"(?is)^let\b", f"{path.name} must start with let")


if __name__ == "__main__":
    unittest.main(verbosity=2)
