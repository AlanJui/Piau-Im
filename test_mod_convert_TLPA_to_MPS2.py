# -*- coding: utf-8 -*-
"""
單元測試：TLPA → MPS2 轉換（含 CR001 齒音聲母）

執行方式：
    python test_mod_convert_TLPA_to_MPS2.py
"""
import importlib.util
import sys
import unittest
from pathlib import Path

MODULE_PATH = Path(__file__).resolve().parent / "mod_convert_TLPA_to_MPS2.py"

# 將模組所在資料夾加入 sys.path 以便 import
if str(MODULE_PATH.parent) not in sys.path:
    sys.path.insert(0, str(MODULE_PATH.parent))

# 動態載入模組
spec = importlib.util.spec_from_file_location("mod_convert_TLPA_to_MPS2", str(MODULE_PATH))
mod = importlib.util.module_from_spec(spec)
spec.loader.exec_module(mod)  # type: ignore

convert_func = getattr(mod, "convert_TLPA_to_MPS2", None)
convert_rev = getattr(mod, "convert_MPS2_to_TLPA", None)

if not callable(convert_func):
    raise AttributeError("在 mod_convert_TLPA_to_MPS2.py 找不到 convert_TLPA_to_MPS2")

TEST_CASES = [
    # ----------------------------------------------
    ("尖", "ziam1", "jiam1"),  # ㄐ：z+i -> j+i
    # 台羅音標（TL）
    ("熱", "jiat8", "jjiat8"),  # ㆢ：ji → jj+i
    ("入", "jip4", "jjip4"),  # ㆢ：ji → jj+i
    ("熱", "juah8", "zzuah8"),  # ㆡ：j -> zz
    ("曾", "tsan1", "tzan1"),  # ㄗ：ts -> tz（CR001）
    ("尖", "tsiam1", "jiam1"),  # ㄐ：ts+i -> j+i
    ("出", "tshut4", "tsut4"),  # ㄘ：tsh -> ts（CR001）
    ("手", "tshiu2", "chiu2"),  # ㄑ：tsh+i -> ch+i
    # ----------------------------------------------
    # 台語音標（TLPA）
    ("邊", "pian1", "bian1"),  # ㄅ：p -> b
    ("文", "bun5", "bbun5"),  # ㆠ：b -> bb
    ("頗", "pho7", "por7"),  # ㄆ：ph -> p
    ("毛", "moo7", "moo7"),  # ㄇ：m -> m
    # ----------------------------------------------
    ("地", "te2", "de2"),  # ㄉ：t -> d
    ("他", "thann1", "tann1"),  # ㄊ：th -> t
    ("耐", "nai2", "nai2"),  # ㄋ：n -> n
    ("柳", "liu2", "liu2"),  # ㄌ：l -> l
    # ----------------------------------------------
    ("曾", "zan1", "tzan1"),  # ㄗ：z -> tz（CR001）
    ("熱", "juah8", "zzuah8"),  # ㆡ：j -> zz
    ("出", "cut4", "tsut4"),  # ㄘ：c -> ts（CR001）
    ("衫", "sann1", "sann1"),  # ㄙ：s -> s
    # ----------------------------------------------
    ("尖", "ziam1", "jiam1"),  # ㄐ：z+i -> j+i
    ("入", "jip4", "jjip4"),  # ㆢ：j+i → jj+i
    ("手", "ciu2", "chiu2"),  # ㄑ：c+i -> ch+i
    ("寫", "sia2", "shia2"),  # ㄒ：s+i -> sh+i
    # ----------------------------------------------
    ("求", "kiu5", "giu5"),  # ㄍ：k -> g
    ("語", "gi2", "ggi2"),  # ㆣ：g -> gg
    ("去", "khi2", "ki2"),  # ㄎ：kh -> k
    ("雅", "nga2", "nga2"),  # ㄫ：ng -> ng
]

# 反轉換：MPS2 → TLPA+（聲母還原為台語音標形）
REV_CASES = [
    ("tzan1", "zan1"),
    ("tsut4", "cut4"),
    ("jiam1", "ziam1"),
    ("chiu2", "ciu2"),
    ("jjip4", "jip4"),
    ("shia2", "sia2"),
    ("zzuah8", "juah8"),
]


class TestConvertTLPAtoMPS2(unittest.TestCase):
    def test_cases(self):
        print("\n開始執行 TLPA → MPS2 轉換測試...")
        for han_ji, tlpa, expected in TEST_CASES:
            with self.subTest(han_ji=han_ji, tlpa=tlpa):
                got = convert_func(tlpa)
                self.assertEqual(expected, got, f"{han_ji}：{tlpa} → {got}（應為 {expected}）")
                print(f"測試通過：{han_ji}：{tlpa} → {got}")

    def test_reverse_cases(self):
        self.assertTrue(callable(convert_rev))
        for mps2, expected_tlpa in REV_CASES:
            with self.subTest(mps2=mps2):
                got = convert_rev(mps2)
                self.assertEqual(
                    expected_tlpa, got, f"{mps2} → {got}（應為 {expected_tlpa}）"
                )


if __name__ == "__main__":
    unittest.main(verbosity=2)
