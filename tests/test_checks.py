import contextlib
import io
import json
import tempfile
import unittest
from pathlib import Path
from audit_csv_checks.checks import journal, trial_balance, reconcile, amount
from audit_csv_checks.cli import main

class ChecksTest(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
    def file(self, text, name="input.csv"):
        path = Path(self.temp.name) / name
        path.write_text(text, encoding="utf-8")
        return path
    def codes(self, result):
        return {f["code"] for f in result["findings"]}
    def journal_file(self, data):
        return self.file("entry_id,line_id,account,debit,credit\n" + data)
    def test_decimal_exact(self):
        p=self.journal_file("E,1,A,0.1,0\nE,2,A,0.2,0\nE,3,B,0,0.3\n")
        self.assertTrue(journal(p)["passed"])
    def test_journal_unbalanced(self):
        self.assertIn("UNBALANCED_ENTRY", self.codes(journal(self.journal_file("E,1,A,5,0\n"))))
    def test_duplicate_line(self):
        self.assertIn("DUPLICATE_LINE", self.codes(journal(self.journal_file("E,1,A,5,0\nE,1,B,0,5\n"))))
    def test_journal_invalid_sides(self):
        self.assertIn("INVALID_SIDES", self.codes(journal(self.journal_file("E,1,A,5,5\n"))))
    def test_invalid_amounts(self):
        for value in ("NaN", "Infinity", "-1", "abc", "", "1e30", "0.0000001"):
            with self.subTest(value=value), self.assertRaises(ValueError): amount(value)
    def test_empty(self):
        self.assertIn("EMPTY_FILE", self.codes(journal(self.journal_file(""))))
    def test_missing_id(self):
        self.assertIn("MISSING_ID", self.codes(journal(self.journal_file(",1,A,5,0\n"))))
    def test_missing_headers(self):
        with self.assertRaises(ValueError): journal(self.file("account,debit\nA,5\n"))
    def test_duplicate_header(self):
        with self.assertRaises(ValueError): trial_balance(self.file("account,debit,credit,debit\nA,5,0,5\n"))
    def test_extra_field(self):
        with self.assertRaises(ValueError): trial_balance(self.file("account,debit,credit\nA,5,0,extra\n"))
    def test_trial_balance_pass(self):
        self.assertTrue(trial_balance(self.file("account,debit,credit\nA,5,0\nB,0,5\n"))["passed"])
    def test_trial_balance_unbalanced(self):
        self.assertIn("UNBALANCED_TB", self.codes(trial_balance(self.file("account,debit,credit\nA,5,0\n"))))
    def test_trial_balance_duplicate(self):
        self.assertIn("DUPLICATE_ACCOUNT", self.codes(trial_balance(self.file("account,debit,credit\nA,5,0\nA,0,5\n"))))
    def test_reconcile_pass(self):
        a=self.file("transaction_id,amount\nA,5.00\n", "a.csv")
        b=self.file("transaction_id,amount\nA,5\n", "b.csv")
        self.assertEqual(reconcile(a,b)["metrics"]["matched"],1)
        self.assertTrue(reconcile(a,b)["passed"])
    def test_reconcile_exceptions(self):
        a=self.file("transaction_id,amount\nA,5\nB,1\nD,7\nD,7\n", "a.csv")
        b=self.file("transaction_id,amount\nA,6\nC,1\nD,7\n", "b.csv")
        self.assertEqual(self.codes(reconcile(a,b)), {"AMOUNT_MISMATCH","ONLY_LEFT","ONLY_RIGHT","DUPLICATE_ID"})
    def test_cli_codes(self):
        p=self.journal_file("E,1,A,5,0\n")
        with contextlib.redirect_stdout(io.StringIO()) as output:
            self.assertEqual(main(["journal",str(p)]),1)
        self.assertFalse(json.loads(output.getvalue())["passed"])
        with contextlib.redirect_stderr(io.StringIO()):
            self.assertEqual(main(["journal",str(p)+"missing"]),2)
        p=self.journal_file("E,1,A,5,0\nE,2,B,0,5\n")
        with contextlib.redirect_stdout(io.StringIO()):
            self.assertEqual(main(["journal",str(p)]),0)

if __name__ == "__main__": unittest.main()
