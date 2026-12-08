import json
import tempfile
import unittest
from pathlib import Path
from dataguard_rule_check import load_comparison, monday_message

class RuleCheckTests(unittest.TestCase):
    def test_multi_group_and_old_approval(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            projects = {"019": {"name": "테스트", "source_workbook": "검사결과서.xlsx", "groups": {}}}
            for gid in (1, 2):
                file = f"group_{gid}.json"
                projects["019"]["groups"][str(gid)] = {"file": file}
                group = {"dataset_group_name": f"그룹{gid}", "rules": [],
                         "source": {"company_rule_sheet": f"{gid}. 구축기업 구문규칙",
                                    "inspection_rule_sheet": f"{gid}. 검사 구문규칙",
                                    "sheet_values_equal": False,
                                    "sheet_differences": [{"cell": "K15", "company": None, "inspection": "값"}]}}
                (root / file).write_text(json.dumps(group), encoding="utf-8")
            (root / "catalog.json").write_text(json.dumps({"projects": projects}), encoding="utf-8")
            old = root / "rule_approvals.json"
            old.write_text("legacy contents must not be read", encoding="utf-8")
            ps, rows = load_comparison(root)
            self.assertEqual(len(rows), 2)
            msg = monday_message(ps[0], rows)
            self.assertIn("불일치 2건", msg)
            self.assertIn("2. 검사 구문규칙", msg)
            self.assertIn("(빈 셀)", msg)
            self.assertEqual(old.read_text(), "legacy contents must not be read")
            self.assertEqual(monday_message(ps[0], []), "")
            self.assertEqual(load_comparison(root / "missing"), ([], []))

if __name__ == "__main__":
    unittest.main()
