"""驗證 a100、a200 的《選音規則》及 a399 更新 V3。"""

import contextlib
import importlib
import io
import tempfile
import unittest
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import patch

import openpyxl

import mod_選音規則 as rules
from mod_字庫 import JiKhooDict
from mod_標音 import PiauIm

a100 = importlib.import_module("a100_作業中活頁檔填入漢字")
a200 = importlib.import_module("a200_查找及填入漢字標音")
a399 = importlib.import_module("a399_更新漢字注音工作表V3儲存格")

HEADERS = ["辭彙", "漢字", "語音類型", "台語音標", "附註"]
TEMPLATE_ROWS = [
    HEADERS,
    ["行伍", "行", "文讀音", "hang5", "軍隊"],
    ["行樂", "行", "文讀音", "hing5", ""],
    ["田螺趖有行", "行", "白話音", "tsua7", ""],
    ["行路", "行", "白話音", "kiann5", ""],
    ["浩浩湯湯", "湯", "文讀音", "siong1", ""],
    ["連", "連", "文讀音", "lian5", ""],
]


class FakeRange:
    def __init__(self, sheet, row, col, end_row=None, end_col=None):
        self.sheet = sheet
        self.row = row
        self.column = col
        self.end_row = end_row or row
        self.end_col = end_col or col

    @property
    def value(self):
        if (self.row, self.column) == (self.end_row, self.end_col):
            return self.sheet.data.get((self.row, self.column))
        return [
            [self.sheet.data.get((r, c)) for c in range(self.column, self.end_col + 1)]
            for r in range(self.row, self.end_row + 1)
        ]

    @value.setter
    def value(self, value):
        # 模擬 Excel 計算換行公式
        self.sheet.data[(self.row, self.column)] = "\n" if value == "=CHAR(10)" else value

    def options(self, **kwargs):
        return self

    def offset(self, row, col):
        return FakeRange(self.sheet, self.row + row, self.column + col)

    def select(self):
        pass

    @property
    def last_cell(self):
        rows = [r for r, _ in self.sheet.data] or [1]
        cols = [c for _, c in self.sheet.data] or [1]
        return FakeRange(self.sheet, max(rows), max(cols))


class FakeSheet:
    def __init__(self, name):
        self.name = name
        self.data = {}

    @property
    def used_range(self):
        return FakeRange(self, 1, 1)

    def range(self, start, end=None):
        if isinstance(start, str):
            col = ord(start[0].upper()) - 64
            return FakeRange(self, int(start[1:]), col)
        if isinstance(start, tuple):
            if end is not None:
                return FakeRange(self, start[0], start[1], end[0], end[1])
            return FakeRange(self, start[0], start[1])
        return FakeRange(self, start, end)

    def cells(self, row, col):
        return FakeRange(self, row, col)

    def activate(self):
        pass


class FakeSheets(dict):
    def __iter__(self):
        return iter(self.values())


class FakeBook:
    def __init__(self, rule_rows=None, fullname="work.xlsx"):
        self.sheets = FakeSheets({"漢字注音": FakeSheet("漢字注音")})
        self.fullname = str(fullname)
        self.name = Path(self.fullname).name
        if rule_rows is not None:
            sheet = FakeSheet("選音規則")
            for r, row in enumerate(rule_rows, 1):
                for c, value in enumerate(row, 1):
                    sheet.data[(r, c)] = value
            self.sheets["選音規則"] = sheet


class TestSelectionRules(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.template = Path(self.temp.name) / "_Template.xlsx"
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "選音規則"
        for row in TEMPLATE_ROWS:
            ws.append(row)
        wb.save(self.template)
        patcher = patch.object(rules, "TEMPLATE_PATH", self.template)
        patcher.start()
        self.addCleanup(patcher.stop)
        apps = patch.object(rules.xw, "apps", [])
        apps.start()
        self.addCleanup(apps.stop)

    def make_processor(self, module, book, voice="文讀音"):
        processor = module.CellProcessor.__new__(module.CellProcessor)
        processor.program = SimpleNamespace(
            wb=book,
            ue_im_lui_piat=voice,
            han_ji_start_row=5,
            ROWS_PER_LINE=4,
            start_col=4,
            end_col=18,
            han_ji_khoo_name="河洛話",
            piau_im=PiauIm(han_ji_khoo="河洛話"),
            piau_im_huat="台羅拼音",
            ji_tian=SimpleNamespace(han_ji_ca_piau_im=lambda **kwargs: None),
        )
        processor.piau_im_ji_khoo_dict = JiKhooDict()
        processor.khuat_ji_piau_ji_khoo_dict = JiKhooDict()
        processor.jin_kang_piau_im_ji_khoo_dict = JiKhooDict()
        processor._reset_cell_style = lambda cell: None
        processor._process_non_han_ji = lambda cell: None
        processor._show_msg = lambda *args: None
        return processor

    def fill(self, book, text):
        sheet = book.sheets["漢字注音"]
        with contextlib.redirect_stdout(io.StringIO()):
            a100.fill_in_han_ji(book, text.splitlines())
        sheet.range("V3").value = "".join(line + "\n" for line in text.splitlines())
        return sheet

    def test_voice_types_and_repeated_characters(self):
        book = FakeBook()
        text = "行伍行樂浩浩湯湯連行路田螺趖有行"
        literary = rules.match_rules(text, rules.load_rules(book, "文讀音"))
        self.assertEqual(
            {i: m.rule.tai_gi_im_piau for i, m in literary.items()},
            {0: "hang5", 2: "hing5", 6: "siong1", 7: "siong1", 8: "lian5"},
        )
        colloquial = rules.match_rules(text, rules.load_rules(book, "白話音"))
        self.assertEqual([m.rule.tai_gi_im_piau for m in colloquial.values()], ["kiann5", "tsua7"])

    def test_workbook_overrides_template_and_phrase_overrides_single(self):
        book = FakeBook(
            [
                HEADERS,
                ["行伍", "行", "文讀音", "hing5", ""],
                ["連", "連", "文讀音", "liam5", ""],
            ]
        )
        loaded = rules.load_rules(book, "文讀音")
        loaded.append(rules.SelectionRule("連結", "連", "文讀音", "lian5", rules.SOURCE_TEMPLATE, 20))
        matches = rules.match_rules("行伍行樂連結連", loaded)
        self.assertEqual(matches[0].rule.tai_gi_im_piau, "hing5")
        self.assertEqual(matches[0].rule.source, rules.SOURCE_WORKBOOK)
        self.assertEqual(matches[2].rule.source, rules.SOURCE_TEMPLATE)
        self.assertEqual(matches[4].rule.tai_gi_im_piau, "lian5")
        self.assertEqual(matches[6].rule.tai_gi_im_piau, "liam5")

    def test_a100_and_a200_apply_rules_across_wrapped_lines(self):
        book = FakeBook()
        text = "一二三四五六七八九十甲乙丙丁行\n".replace("行\n", "行伍\n") + "行樂，行，伍\n"
        path = Path(self.temp.name) / "text.txt"
        path.write_text(text, encoding="utf-8")
        p100 = self.make_processor(a100, book)
        with contextlib.redirect_stdout(io.StringIO()):
            a100._fill_han_ji_into_sheet(book, p100.program, str(path), processor=p100)
            sheet = book.sheets["漢字注音"]
            first = sheet.range((5, 18))
            self.assertEqual(first.value, "行")
            p100._process_cell(first)
        self.assertEqual(first.offset(-1, 0).value, "hang5")

        p200 = self.make_processor(a200, book)
        p200.piau_im_ji_khoo_dict.add_entry("行", "hing5", "N/A", (5, 18))
        with contextlib.redirect_stdout(io.StringIO()):
            rules.prepare_a200(p200, book, sheet)
            p200._process_cell(first)
        self.assertEqual(first.offset(-1, 0).value, "hang5")
        self.assertEqual(
            [(e["tai_gi_im_piau"], e["coordinates"]) for e in p200.piau_im_ji_khoo_dict.ji_khoo_dict["行"]],
            [("hang5", [(5, 18)])],
        )
        # 「行，伍」被標點隔開，不應命中
        self.assertEqual(len(p200.selection_rule_records), 2)

        manual = []
        p200._process_jin_kang_piau_im = lambda cell: manual.append(cell.value)
        first.offset(-2, 0).value = "kiann5"
        with contextlib.redirect_stdout(io.StringIO()):
            p200._process_cell(first)
        self.assertEqual(manual, ["行"])

    def test_unmatched_character_uses_dictionary(self):
        book = FakeBook()
        sheet = self.fill(book, "行")
        processor = self.make_processor(a200, book)
        with contextlib.redirect_stdout(io.StringIO()):
            rules.prepare_a200(processor, book, sheet)
            processor._process_han_ji(sheet.range((5, 4)))
        self.assertIn("行", processor.khuat_ji_piau_ji_khoo_dict.ji_khoo_dict)

    def test_mismatch_keeps_only_aligned_matches(self):
        book = FakeBook()
        sheet = self.fill(book, "甲行伍行樂")
        sheet.range("V3").value = "甲行伍，行樂\n"
        sheet.range((5, 5)).value = "山"
        processor = self.make_processor(a200, book)
        output = io.StringIO()
        with contextlib.redirect_stdout(output):
            rules.prepare_a200(processor, book, sheet)
        self.assertIn("a399", output.getvalue())
        self.assertEqual(list(processor.selection_rule_records), [(5, 7)])

    def test_invalid_rule_reports_row(self):
        with self.assertRaisesRegex(ValueError, "第 2 列"):
            rules.parse_rules([HEADERS, ["行伍", "樂", "文讀音", "hang5", ""]], "測試")

    def test_a399_writes_exported_text_to_v3(self):
        book = FakeBook(fullname=Path(self.temp.name) / "book.xlsx")
        sheet = self.fill(book, "行伍。\n行樂")
        for key, value in list(sheet.data.items()):
            if value == "=CHAR(10)":
                sheet.data[key] = "\n"
        sheet.range("V3").value = "舊文字"
        names = {"每頁總列數": 3, "每列總字數": 15, "OUTPUT_PATH": self.temp.name}

        def named(wb, name):
            return SimpleNamespace(refers_to_range=SimpleNamespace(value=names[name]))

        output = io.StringIO()
        with patch.object(a399, "workbook_name", side_effect=named), contextlib.redirect_stdout(output):
            self.assertEqual(a399.process(book), 0)
        self.assertEqual(sheet.range("V3").value, "行伍。\n行樂\n")
        self.assertIn("【V3】儲存格將填入的內容", output.getvalue())
        self.assertIn("行伍。\n行樂\n", output.getvalue())
        self.assertFalse((Path(self.temp.name) / "book.txt").exists())


if __name__ == "__main__":
    unittest.main()
