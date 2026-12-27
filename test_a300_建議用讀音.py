"""驗證 a300 空白鍵與 D 鍵查字典時提報建議讀音。"""

import contextlib
import importlib
import io
import unittest
from types import SimpleNamespace
from unittest.mock import patch

import test_選音規則 as fixtures

a300 = importlib.import_module("a300_漢字注音工作表校對")
a250 = importlib.import_module("a250_更換漢字讀音")
a251 = importlib.import_module("a251_三合一字典更換漢字讀音")


class TestA300Suggestions(unittest.TestCase):
    def setUp(self):
        self.fixture = fixtures.TestSelectionRules()
        self.fixture.setUp()
        self.addCleanup(self.fixture.doCleanups)
        self.book = fixtures.FakeBook(
            [fixtures.HEADERS, ["永和", "和", "文讀音", "ho5", "年號"], ["行路", "行", "白話音", "kiann5", ""]]
        )
        self.sheet = self.fixture.fill(self.book, "永和九年，田螺趖有行，和")
        self.controller = a300.NavigationController.__new__(a300.NavigationController)
        self.controller.wb = self.book
        self.controller.sheet = self.sheet
        self.controller.current_row = 5
        self.controller.current_col = 5
        self.controller.console_hwnd = None
        self.controller.listener = None
        self.controller.select_current_cell = lambda: None
        self.controller.focus_console = lambda: None

        names = {"每列總字數": 15, "語音類型": "文讀音"}
        with patch.object(
            a300,
            "workbook_name",
            side_effect=lambda wb, name: SimpleNamespace(refers_to_range=SimpleNamespace(value=names[name])),
        ), contextlib.redirect_stdout(io.StringIO()):
            self.controller.load_selection_rule_records()

    def run_query(self, key, readings, col=5):
        self.controller.current_col = col
        cell = self.sheet.range((5, col))
        module = a250 if key == "space" else a251
        output = io.StringIO()
        before_input = []

        entries = []
        for reading in readings:
            rule = fixtures.rules.SelectionRule(cell.value, cell.value, "文讀音", reading, "測試", 2)
            entries.append(fixtures.rules.rule_entry(rule))

        def fake_input(prompt=""):
            before_input.append(output.getvalue())
            return ""

        def process(wb, args):
            processor = self.fixture.make_processor(module, self.book)
            processor.program.args = args
            processor.program.ji_tian = SimpleNamespace(han_ji_ca_piau_im=lambda **kwargs: entries)
            processor._prepare_console_input = lambda: None
            processor._han_ji_ca_piau_im_kap_cu_tik(cell)
            self.assertNotIn("display_all_piau_im_for_a_han_ji", processor.__dict__)
            return 0

        target = "ca_han_ji_thok_im_a250" if key == "space" else "ca_han_ji_thok_im_a251"
        with contextlib.redirect_stdout(output), patch.object(a300, target, side_effect=process), patch.object(
            a300, "activate_excel_window", lambda wb: None
        ), patch.object(a251, "han_ji_ca_piau_im_from_api", return_value=entries), patch("builtins.input", side_effect=fake_input):
            if key == "space":
                self.controller.query_dictionary_and_replace_han_ji_thok_im()
            else:
                self.controller.query_san_hap_it_and_replace_han_ji_thok_im()
        self.assertTrue(before_input, output.getvalue())
        return before_input[0]

    def test_space_and_d_show_suggestion_before_input(self):
        for key in ("space", "d"):
            with self.subTest(key=key):
                output = self.run_query(key, ["ho7", "ho5"])
                self.assertIn("【建議用讀音】：E5【和】", output)
                self.assertIn("[ho5]", output)
                self.assertIn("選擇編號：2", output)
                self.assertIn("附註：年號", output)

    def test_no_suggestion_when_dictionary_or_rule_does_not_match(self):
        for key in ("space", "d"):
            with self.subTest(key=key):
                self.assertNotIn("【建議用讀音】", self.run_query(key, ["ho7", "he5"]))
                # 最後一個【和】沒有對應的辭彙規則
                last_col = 4 + len("永和九年，田螺趖有行，")
                self.assertEqual(self.sheet.range((5, last_col)).value, "和")
                self.assertNotIn("【建議用讀音】", self.run_query(key, ["ho7", "ho5"], col=last_col))

    def test_other_keys_do_not_receive_records(self):
        self.assertFalse(hasattr(self.controller.build_query_args(), "selection_rule_records"))


if __name__ == "__main__":
    unittest.main()
