"""Gaps an independent review found: split views, renamed sheets, ranges beside explicit checks."""
import tempfile
import unittest
from pathlib import Path

from openpyxl import Workbook
from openpyxl.worksheet.views import Pane

from scoring.evaluators import structure, values


class ReviewGapTests(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.root = Path(tmp.name)

    def book(self, name, build):
        wb = Workbook()
        ws = wb.active
        ws.title = "Data"
        ws.append(["Name", "Amount"])
        ws.append(["Ana", 10])
        build(wb)
        wb.save(self.root / name)
        return self.root / name

    def test_a_split_view_is_not_a_frozen_column(self):
        spec = {"workbookChecks": {"sheetProperties": [{"sheet": "Data", "freezePane": "B1"}]}}
        def frozen(wb):
            wb.active.freeze_panes = "B1"
        def split(wb):
            wb.active.sheet_view.pane = Pane(xSplit=1500, topLeftCell="B1", activePane="topRight", state="split")
        self.assertEqual(structure.evaluate(spec, self.book("frozen.xlsx", frozen))["score"], 1)
        self.assertLess(structure.evaluate(spec, self.book("split.xlsx", split))["score"], 1)

    def test_undecided_native_sheets_checks_say_why(self):
        spec = {"_nativeSheets": {}, "workbookChecks": {
            "sheetProperties": [{"sheet": "Data", "protected": True}],
            "checkboxChecks": [{"sheet": "Data", "range": "C2"}]}}
        checks = structure.evaluate(spec, self.book("export.xlsx", lambda wb: None))["checks"]
        undecided = {c["property"]: c["reason"] for c in checks if c["passed"] is None}
        self.assertEqual(set(undecided), {"protected", "checkbox"})
        self.assertIn("omit sheet protection", undecided["protected"])
        self.assertIn("omit checkbox controls", undecided["checkbox"])

    def test_a_removed_sheet_kept_under_another_name_fails(self):
        def with_petty(wb):
            ws = wb.create_sheet("Petty Cashbook")
            ws.append(["Item", "Cost"])
            ws.append(["Pens", 4])
        source = self.book("input.xlsx", with_petty)
        spec = {"workbookChecks": {"removedSheets": ["Petty Cashbook"], "forbiddenSheets": ["Petty Cashbook"]}}
        def renamed(wb):
            with_petty(wb)
            wb["Petty Cashbook"].title = "Petty Cashbook old"
        deleted = self.book("deleted.xlsx", lambda wb: None)
        self.assertEqual(structure.evaluate(spec, deleted, input_workbook_path=source)["score"], 1)
        self.assertLess(structure.evaluate(spec, self.book("renamed.xlsx", renamed), input_workbook_path=source)["score"], 1)

    def test_answer_ranges_count_beside_explicit_checks(self):
        expected = self.book("expected.xlsx", lambda wb: None)
        spec = {"answerRanges": [{"sheet": "Data", "range": "A1:A2"}],
                "valueChecks": [{"sheet": "Data", "cell": "B2", "expected": 10}]}
        def garbage(wb):
            wb.active["A2"] = "garbage"
        self.assertEqual(values.evaluate(spec, self.book("same.xlsx", lambda wb: None), expected)["score"], 1)
        self.assertLess(values.evaluate(spec, self.book("garbage.xlsx", garbage), expected)["score"], 1)

    def test_preserved_records_allow_revised_columns_and_numeric_text(self):
        from scoring.evaluators import task_requirements
        source = self.book("source.xlsx", lambda wb: wb.active.append(["Ben", "4,200,000"]))
        def revised(wb):
            wb.active.append(["Ben", 4200000])
            wb.active["A2"] = "Anna"
        candidate = self.book("candidate.xlsx", revised)
        rule = {"sheet": "Data", "lastColumn": "B"}
        self.assertFalse(task_requirements.preserved_records(rule, source, candidate)["passed"])
        spec = {"preservedRecords": rule, "answerIntegrity": {"revisedColumns": {"Data": ["A"]}}}
        checks = task_requirements.evaluate({**spec, "answerIntegrity": {**spec["answerIntegrity"], "preservedInput": False,
                                                                       "visibleAnswers": False}},
                                            source, candidate, None, None)
        self.assertTrue(next(c for c in checks if c["property"] == "preservedRecords")["passed"])


if __name__ == "__main__":
    unittest.main()
