"""Tests for the text, CSV, TSV and JSON output."""

import json
import unittest

from xlsxpeek.render import render_preview, render_sheet_list, to_delimited, to_json
from xlsxpeek.workbook import Sheet, Workbook

ROWS = [
    ["claim_id", "payer", "billed"],
    ["C-1001", "Aetna", "4800"],
    ["C-1002", 'Smith, "Jr"', ""],
]


class RenderTests(unittest.TestCase):
    def test_csv(self):
        text = to_delimited(ROWS)
        self.assertEqual(
            text,
            'claim_id,payer,billed\nC-1001,Aetna,4800\nC-1002,"Smith, ""Jr""",\n',
        )

    def test_tsv(self):
        text = to_delimited(ROWS, delimiter="\t")
        self.assertIn("claim_id\tpayer\tbilled", text)

    def test_csv_without_header(self):
        text = to_delimited(ROWS, header=False)
        self.assertTrue(text.startswith("C-1001,"))

    def test_csv_without_header_keeps_quoted_newline(self):
        rows = [["header"], ['two\nlines']]
        text = to_delimited(rows, header=False)
        self.assertEqual(text, '"two\nlines"\n')

    def test_json_with_header(self):
        payload = json.loads(to_json(ROWS))
        self.assertEqual(payload[0]["claim_id"], "C-1001")
        self.assertEqual(payload[1]["payer"], 'Smith, "Jr"')
        self.assertEqual(payload[1]["billed"], "")

    def test_json_without_header(self):
        payload = json.loads(to_json(ROWS, header=False))
        self.assertEqual(payload[0], ["claim_id", "payer", "billed"])

    def test_json_empty(self):
        self.assertEqual(to_json([]), "[]")

    def test_ragged_rows_are_padded(self):
        text = to_delimited([["a", "b", "c"], ["1"]])
        self.assertEqual(text, "a,b,c\n1,,\n")

    def test_sheet_list(self):
        book = Workbook(path="book.xlsx", sheets=[Sheet(name="Sales", part="p", rows=ROWS), Sheet(name="Notes", part="q", rows=[], hidden=True)])
        text = render_sheet_list(book)
        self.assertIn("sheets: 2", text)
        self.assertIn("Sales  3 rows x 3 cols", text)
        self.assertIn("Notes  0 rows x 0 cols hidden", text)

    def test_preview(self):
        sheet = Sheet(name="Sales", part="p", rows=ROWS)
        text = render_preview(sheet)
        self.assertIn("sheet: Sales  (3 rows x 3 cols)", text)
        self.assertIn("claim_id", text)
        self.assertIn("-----", text)

    def test_preview_limit(self):
        sheet = Sheet(name="Sales", part="p", rows=ROWS)
        text = render_preview(sheet, limit=2)
        self.assertIn("... 1 more rows", text)

    def test_preview_empty(self):
        sheet = Sheet(name="Empty", part="p", rows=[])
        self.assertIn("(no rows)", render_preview(sheet))


if __name__ == "__main__":
    unittest.main()
