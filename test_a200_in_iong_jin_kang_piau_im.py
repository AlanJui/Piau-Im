"""驗證【人工標音】為【=】時，引用人工標音字庫的回傳行為。"""

import unittest
from types import SimpleNamespace
from unittest.mock import patch

from mod_字庫 import JiKhooDict
from mod_程式 import ExcelCell


class FakeOffset:
    def __init__(self, store, key):
        self._store = store
        self._key = key

    @property
    def value(self):
        return self._store.get(self._key)

    @value.setter
    def value(self, new_value):
        self._store[self._key] = new_value


class FakeCell:
    def __init__(self, row, col, han_ji, jin_kang_piau_im="", tai_gi_im_piau="", han_ji_piau_im=""):
        self.row = row
        self.column = col
        self._store = {
            (0, 0): han_ji,
            (-2, 0): jin_kang_piau_im,
            (-1, 0): tai_gi_im_piau,
            (1, 0): han_ji_piau_im,
        }

    @property
    def value(self):
        return self._store[(0, 0)]

    def offset(self, row_offset, col_offset):
        return FakeOffset(self._store, (row_offset, col_offset))


def _make_processor(jin_kang_dict, piau_im_dict):
    processor = ExcelCell.__new__(ExcelCell)
    processor.program = SimpleNamespace(piau_im=object(), piau_im_huat="方音符號")
    processor.jin_kang_piau_im_ji_khoo_dict = jin_kang_dict
    processor.piau_im_ji_khoo_dict = piau_im_dict
    processor.khuat_ji_piau_ji_khoo_dict = JiKhooDict()
    processor.program.khuat_ji_piau_ji_khoo_dict = processor.khuat_ji_piau_ji_khoo_dict
    return processor


class TestInIongJinKangPiauIm(unittest.TestCase):
    def test_equals_falls_back_to_piau_im_ji_khoo_when_not_in_manual_dict(self):
        """【=】但漢字尚未收入人工標音字庫時，應改用標音字庫並回傳標音。"""
        jin_kang_dict = JiKhooDict()
        piau_im_dict = JiKhooDict()
        piau_im_dict.add_or_update_entry(
            han_ji="仰",
            tai_gi_im_piau="giong2",
            hau_ziann_im_piau="N/A",
            coordinates=(81, 10),
        )
        processor = _make_processor(jin_kang_dict, piau_im_dict)
        cell = FakeCell(row=85, col=10, han_ji="仰", jin_kang_piau_im="=", tai_gi_im_piau="giong2")

        with patch("mod_程式.tlpa_tng_han_ji_piau_im", return_value="gióng") as convert:
            tai_gi_im_piau, han_ji_piau_im = processor.in_iong_jin_kang_piau_im_ji_khoo(
                han_ji="仰",
                jin_kang_piau_im="=",
                cell=cell,
                row=85,
                col=10,
            )

        convert.assert_called_once()
        self.assertEqual(tai_gi_im_piau, "giong2")
        self.assertEqual(han_ji_piau_im, "gióng")
        self.assertEqual(cell.offset(-2, 0).value, "")
        self.assertEqual(cell.offset(-1, 0).value, "giong2")
        self.assertEqual(cell.offset(1, 0).value, "gióng")
        self.assertEqual(piau_im_dict.get_tai_gi_im_piau_by_han_ji_and_coordinate("仰", (85, 10)), "giong2")

    def test_equals_uses_manual_dict_when_han_ji_exists(self):
        """【=】且漢字已在人工標音字庫時，沿用人工標音字庫。"""
        jin_kang_dict = JiKhooDict()
        jin_kang_dict.add_or_update_entry(
            han_ji="向",
            tai_gi_im_piau="hiong3",
            hau_ziann_im_piau="N/A",
            coordinates=(81, 4),
        )
        piau_im_dict = JiKhooDict()
        piau_im_dict.add_or_update_entry(
            han_ji="向",
            tai_gi_im_piau="hiong3",
            hau_ziann_im_piau="N/A",
            coordinates=(85, 4),
        )
        processor = _make_processor(jin_kang_dict, piau_im_dict)
        processor.show_msg_in_iong_jin_kang_piau_im = lambda **kwargs: None
        cell = FakeCell(row=85, col=4, han_ji="向", jin_kang_piau_im="=")

        with patch("mod_程式.tlpa_tng_han_ji_piau_im", return_value="hiòng"):
            tai_gi_im_piau, han_ji_piau_im = processor.in_iong_jin_kang_piau_im_ji_khoo(
                han_ji="向",
                jin_kang_piau_im="=",
                cell=cell,
                row=85,
                col=4,
            )

        self.assertEqual(tai_gi_im_piau, "hiong3")
        self.assertEqual(han_ji_piau_im, "hiòng")
        self.assertEqual(cell.offset(-2, 0).value, "=")
        self.assertEqual(cell.offset(-1, 0).value, "hiong3")
        self.assertEqual(cell.offset(1, 0).value, "hiòng")
        self.assertEqual(jin_kang_dict.get_tai_gi_im_piau_by_han_ji_and_coordinate("向", (85, 4)), "hiong3")


if __name__ == "__main__":
    unittest.main()
