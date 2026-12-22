import csv
import json
import os
import subprocess
import sys
import unittest

sys.path.insert(0, os.path.join(os.path.dirname(__file__), ".."))
from excel_formula_doctor import diagnose  # noqa: E402
from excel_formula_doctor.doctor import range_width, split_args  # noqa: E402

ROOT = os.path.join(os.path.dirname(__file__), "..")


def codes(formula, **kw):
    return {i.code for i in diagnose(formula, **kw).issues}


class TestStructural(unittest.TestCase):
    def test_ok_formula(self):
        d = diagnose("=SUM(A1:A10)")
        self.assertTrue(d.ok)
        self.assertEqual(d.issues, [])
        self.assertIsNone(d.fixed_formula)

    def test_missing_bracket_fixed(self):
        d = diagnose("=SUM(A1:A10")
        self.assertIn("MISSING_BRACKET", codes("=SUM(A1:A10"))
        self.assertEqual(d.fixed_formula, "=SUM(A1:A10)")

    def test_extra_bracket(self):
        self.assertIn("EXTRA_BRACKET", codes('=IF(A1>1,"a","b"))'))

    def test_missing_equals(self):
        d = diagnose("SUM(A1:A10)")
        self.assertIn("MISSING_EQUALS", codes("SUM(A1:A10)"))
        self.assertEqual(d.fixed_formula, "=SUM(A1:A10)")

    def test_semicolon_separator_not_in_string(self):
        d = diagnose('=IF(A1>1;"a;b";"c")')
        self.assertIn("SEMICOLON_SEPARATOR", {i.code for i in d.issues})
        self.assertEqual(d.fixed_formula, '=IF(A1>1,"a;b","c")')

    def test_unbalanced_quotes(self):
        self.assertIn("UNBALANCED_QUOTES", codes('=IF(A1>1,"Yes)'))

    def test_empty(self):
        self.assertFalse(diagnose("").ok)

    def test_trailing_operator_and_empty_arg(self):
        self.assertIn("TRAILING_OPERATOR", codes("=A1+"))
        self.assertIn("EMPTY_ARGUMENT", codes("=SUM(A1,,A2)"))

    def test_error_literal(self):
        self.assertIn("ERROR_LITERAL", codes("=SUM(#REF!)"))

    def test_invalid_cell_and_incomplete_range(self):
        self.assertIn("INVALID_CELL", codes("=A0+B1"))
        self.assertIn("RANGE_INCOMPLETE", codes("=SUM(A1:)"))

    def test_reversed_range(self):
        self.assertIn("RANGE_REVERSED", codes("=SUM(A10:A2)"))

    def test_circular(self):
        self.assertIn("CIRCULAR", codes("=B2+1", cell="B2"))
        self.assertNotIn("CIRCULAR", codes("=B3+1", cell="B2"))


class TestValueRisks(unittest.TestCase):
    def test_text_in_arithmetic(self):
        self.assertIn("TEXT_IN_ARITHMETIC", codes('=A1+"Rs 500"'))

    def test_quoted_number_fixed(self):
        d = diagnose('="100"+A1')
        self.assertIn("QUOTED_NUMBER", {i.code for i in d.issues})
        self.assertEqual(d.fixed_formula, "=100+A1")

    def test_text_plus(self):
        self.assertIn("TEXT_PLUS", codes('="Ram"+" Kumar"'))

    def test_divide_by_zero_literal(self):
        self.assertIn("DIVIDE_BY_ZERO", codes("=A1/0"))

    def test_unguarded_division_gets_iferror(self):
        d = diagnose("=A1/B1")
        self.assertIn("DIVIDE_UNGUARDED", {i.code for i in d.issues})
        self.assertEqual(d.fixed_formula, "=IFERROR(A1/B1,0)")
        self.assertTrue(d.ok)  # warning, not hard error

    def test_guarded_division_no_warning(self):
        self.assertNotIn("DIVIDE_UNGUARDED", codes("=IFERROR(A1/B1,0)"))


class TestFunctions(unittest.TestCase):
    def test_function_typo_fixed(self):
        d = diagnose("=VLOKUP(A2,A:D,2,FALSE)")
        self.assertIn("FUNCTION_TYPO", {i.code for i in d.issues})
        self.assertIn("VLOOKUP(", d.fixed_formula)

    def test_if_missing_else_fixed(self):
        d = diagnose('=IF(A1>100,"Bada")')
        self.assertIn("IF_MISSING_ELSE", {i.code for i in d.issues})
        self.assertEqual(d.fixed_formula, '=IF(A1>100,"Bada","")')

    def test_vlookup_col_too_big(self):
        self.assertIn("VLOOKUP_COL_TOO_BIG",
                      codes("=VLOOKUP(A2,Sheet1!A:D,5,FALSE)"))

    def test_vlookup_col_ok(self):
        self.assertNotIn("VLOOKUP_COL_TOO_BIG",
                         codes("=VLOOKUP(A2,Sheet1!A:D,4,FALSE)"))

    def test_vlookup_missing_false_fixed(self):
        d = diagnose("=VLOOKUP(A2,Sheet1!A:D,3)")
        self.assertIn("VLOOKUP_APPROXIMATE", {i.code for i in d.issues})
        self.assertTrue(d.fixed_formula.endswith(",FALSE)"))

    def test_arity(self):
        self.assertIn("TOO_FEW_ARGS", codes("=ROUND(A1)"))
        self.assertIn("TOO_MANY_ARGS", codes('=COUNTIF(A1:A10,">5","x")'))

    def test_range_width(self):
        self.assertEqual(range_width("A:D"), 4)
        self.assertEqual(range_width("$B$2:$E$50"), 4)
        self.assertEqual(range_width("Sheet1!A:Z"), 26)
        self.assertIsNone(range_width("A1"))

    def test_split_args_nested(self):
        self.assertEqual(split_args('A1,IF(B1>1,"x,y","z"),3'),
                         ["A1", 'IF(B1>1,"x,y","z")', "3"])


class TestCorpusAndCli(unittest.TestCase):
    def test_corpus_csv(self):
        path = os.path.join(ROOT, "examples", "corpus.csv")
        with open(path, newline="", encoding="utf-8") as fh:
            for row in csv.DictReader(fh):
                got = codes(row["formula"])
                if row["expected_code"] == "OK":
                    self.assertEqual(got, set(), row)
                else:
                    self.assertIn(row["expected_code"], got, row)

    def test_cli_json_and_exit_code(self):
        proc = subprocess.run(
            [sys.executable, "-m", "excel_formula_doctor", "--json",
             "=VLOOKUP(A2,Sheet1!A:D,5,FALSE)"],
            cwd=ROOT, capture_output=True, text=True)
        self.assertEqual(proc.returncode, 1)  # hard error present
        data = json.loads(proc.stdout)
        self.assertEqual(data[0]["issues"][0]["code"], "VLOOKUP_COL_TOO_BIG")

    def test_cli_ok_exit_zero(self):
        proc = subprocess.run(
            [sys.executable, "-m", "excel_formula_doctor", "=SUM(A1:A10)"],
            cwd=ROOT, capture_output=True, text=True)
        self.assertEqual(proc.returncode, 0)
        self.assertIn("Koi galti nahi mili", proc.stdout)


if __name__ == "__main__":
    unittest.main()
