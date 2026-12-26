"""測試 b000／b100 共用的漢字儲存格掃描規則。"""

import unittest
from types import SimpleNamespace
from unittest.mock import Mock

from b000_抄寫到SRT漢字注音工作表 import (
    DEFAULT_TOTAL_LINES,
    HAN_JI_OFFSET,
    ROWS_PER_LINE,
    START_COL,
    START_ROW_NO,
    build_sentences,
    collect_source_cells,
)


class FakeSheet:
    name = "漢字注音"

    def __init__(self, values, formulas=None):
        self.values = values
        self.formulas = formulas or {}
        self.used_range = SimpleNamespace(last_cell=SimpleNamespace(row=max(values)))

    def range(self, first, last=None):
        if last is None:
            return SimpleNamespace(color=None)
        row, start_col = first
        count = last[1] - start_col + 1
        return SimpleNamespace(
            value=self.values.get(row, [None] * count),
            formula=self.formulas.get(row, [None] * count),
        )


class SourceScanTest(unittest.TestCase):
    def test_scans_past_newline_and_empty_rows_to_first_han_ji_end_mark(self):
        sheet = FakeSheet(
            {5: ["甲", "。"], 9: ["\n", None], 12: ["φ", None], 17: ["乙", "φ"], 21: ["丙", "φ"]},
            {9: ["=CHAR(10)", None]},
        )
        cells = collect_source_cells(sheet, START_COL, START_COL + 1)
        sentences = build_sentences(cells, Mock(**{"convert.return_value": ""}))

        self.assertEqual([han_text for han_text, _ in sentences], ["甲。", "乙"])
        self.assertEqual(cells[-1]["han_ji"], "φ")
        self.assertEqual(cells[-1]["han_ji_row"], 17)

    def test_scans_beyond_former_default_row_limit(self):
        last_row = START_ROW_NO + HAN_JI_OFFSET + DEFAULT_TOTAL_LINES * ROWS_PER_LINE
        sheet = FakeSheet({last_row: ["φ", None]})

        cells = collect_source_cells(sheet, START_COL, START_COL + 1)

        self.assertEqual(cells[-1]["han_ji_row"], last_row)

    def test_missing_end_mark_reports_an_error(self):
        sheet = FakeSheet({5: ["甲", None]})

        with self.assertRaisesRegex(ValueError, "找不到文章終止符號【φ】"):
            collect_source_cells(sheet, START_COL, START_COL + 1)


if __name__ == "__main__":
    unittest.main()
