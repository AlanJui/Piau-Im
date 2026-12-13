"""c100_漢字標音儲存格改用變調標示格式.py v0.2.3

自【漢字注音【模版】】複製製作【漢字注音【標變調】】。
目標已存在時先刪除再重製。原文【漢字注音】維持不變。
新表沿用模版的版面與公式；注音格內容改抄自【漢字注音】。
模版裡比這篇文章更長的漢字灰底，會在抄入後清掉。

【漢字標音】儲存格改以【變調標準格式】寫入（標音系統取【標音方法】）：
- 漢字儲存格底色為淺灰 #E8E8E8 → 變調（例：duan⁵⁻³）
- 其餘漢字儲存格 → 本調（例：duan⁵）

掃描與灰底判斷沿用 b000。每個漢字各自一格，不加入詞與詞之間的連字號。

更新紀錄：
- v0.2.3 2026-12-13: 抄入後清掉模版殘留在文章結尾之後的漢字灰底。
- v0.2.2 2026-12-13: 改以【漢字注音【模版】】製作新表，工作表名稱為【漢字注音【標變調】】。
- v0.2.1 2026-12-11: 掃描改跟 b000 一樣掃到 φ，避免長文超出【每頁總列數】時尾段未改寫。
- v0.2.0 2026-12-06: 改製作【漢字注音【標變調模版】】，漢字標音一律用變調標準格式。
- v0.1.2: 於【漢字注音【標變調】】依灰底改寫本調／變調。
"""

# =========================================================================
# 載入程式所需套件/模組/函式庫
# =========================================================================
import re
import sys
from pathlib import Path
from typing import Optional

# 載入第三方套件
import xlwings as xw

# 載入自訂模組/函式
from mod_excel_access import (
    END_COL,
    HAN_JI_OFFSET,
    ROWS_PER_LINE,
    START_COL,
    START_ROW_NO,
    get_value_by_name,
)
from mod_logging import (
    init_logging,
    logging_exc_error,
    logging_exception,
    logging_process_step,
    logging_warning,
)
from mod_標音 import (
    PiauIm,
    convert_tl_with_tiau_hu_to_tlpa,
    im_piau_iong_tiau_ho,
    is_han_ji,
    split_tai_gi_im_piau,
)
from mod_程式 import Program

# =========================================================================
# 常數定義
# =========================================================================
EXIT_CODE_SUCCESS = 0
EXIT_CODE_NO_FILE = 1
EXIT_CODE_INVALID_INPUT = 2
EXIT_CODE_SAVE_FAILURE = 3
EXIT_CODE_PROCESS_FAILURE = 10
EXIT_CODE_UNKNOWN_ERROR = 99

# 變調標示底色（淺灰）
BIAN_TIAU_FILL_COLOR = (232, 232, 232)  # #E8E8E8

# 原文工作表提供注音內容；模版提供版面；新表寫入變調標準格式
SOURCE_SHEET_NAME = "漢字注音"
TEMPLATE_SHEET_NAME = "漢字注音【模版】"
TARGET_SHEET_NAME = "漢字注音【標變調】"
PLAIN_TEXT_CELL = "V3"
SYLLABLE_FORMAT = "變調標準格式"
DEFAULT_TOTAL_LINES = 120
DEFAULT_CHARS_PER_ROW = 15
# 漢字列的下一列是漢字標音
HAN_JI_PIAU_IM_DELTA = 1

# Excel Range.Find
XL_VALUES = -4163
XL_PART = 2
XL_BY_ROWS = 1
XL_PREVIOUS = 2

# 上標數字
SUPERSCRIPT_DIGITS = str.maketrans("0123456789", "⁰¹²³⁴⁵⁶⁷⁸⁹")
SUPERSCRIPT_MINUS = "\u207b"  # ⁻

# 十五音／雅俗通用中文調號
CHINESE_TONE_MARKS = {
    1: "一",
    2: "二",
    3: "三",
    4: "四",
    5: "五",
    7: "七",
    8: "八",
}

# 台羅調號 → 閩拼調號
TL_TO_BP_TONE = {
    0: 0,
    1: 1,  # 陰平
    2: 3,  # 上聲
    3: 5,  # 陰去
    4: 7,  # 陰入
    5: 2,  # 陽平
    7: 6,  # 陽去
    8: 8,  # 陽入
}

# 舒聲變調（台羅調號）
SANDHI_SHU_SIANN = {
    1: 7,  # 高變中
    2: 1,  # 高降取高
    3: 2,  # 低變高降
    5: 7,  # 低升取升／取中
    7: 3,  # 中變低
}

# 使用閩拼調號系統顯示之本調／變調標音法
BP_TONE_PIAU_IM_HUAT = {"閩拼調號", "閩拼調符", "閩拼注音"}

# 方音符號齒音連 i 特殊轉換（與 TPS_piau_im 相同）
TPS_REMAP = {
    "ㄗㄧ": "ㄐㄧ",
    "ㄘㄧ": "ㄑㄧ",
    "ㄙㄧ": "ㄒㄧ",
    "ㆡㄧ": "ㆢㄧ",
}

# =========================================================================
# 設定日誌
# =========================================================================
init_logging()


# =========================================================================
# 變調／本調格式輔助函式
# =========================================================================
def to_superscript(tone: int) -> str:
    """將調號轉為上標數字。"""
    return str(tone).translate(SUPERSCRIPT_DIGITS)


def normalize_tl_tone(tiau_ho: str | int) -> int:
    """正規化台羅調號（6 → 7）。"""
    tiau = int(str(tiau_ho).strip())
    return 7 if tiau == 6 else tiau


def get_sandhi_tone_tl(tiau_ho: int, un_bu: str) -> int:
    """
    依台羅八音變調規則，求變調後調號。

    舒聲：1→7、2→1、3→2、5→7、7→3
    入聲 -p/t/k：4→8、8→4
    入聲 -h：4→2、8→3
    """
    if tiau_ho in SANDHI_SHU_SIANN:
        return SANDHI_SHU_SIANN[tiau_ho]

    if tiau_ho in (4, 8):
        if un_bu.endswith(("p", "t", "k")):
            return {4: 8, 8: 4}[tiau_ho]
        # 入聲韻尾 h／ㆷ
        return {4: 2, 8: 3}[tiau_ho]

    return tiau_ho


def to_display_tone(tl_tone: int, piau_im_huat: str) -> int:
    """依標音法，將台羅調號轉為顯示用調號。"""
    if piau_im_huat in BP_TONE_PIAU_IM_HUAT:
        return TL_TO_BP_TONE.get(tl_tone, tl_tone)
    return tl_tone


def is_bian_tiau_fill(cell) -> bool:
    """判斷漢字儲存格是否塗成變調標示淺灰底色。"""
    return cell.color == BIAN_TIAU_FILL_COLOR


def _normalize_siann_bu(siann_bu: Optional[str]) -> str:
    if siann_bu in ("", None, "Ø", "ø"):
        return ""
    return siann_bu


def get_syllable_body(
    piau_im: PiauIm,
    piau_im_huat: str,
    siann_bu: str,
    un_bu: str,
    tiau_ho: str,
) -> str:
    """
    取得不含調號的音節主體（本調／變調格式共用）。

    十五音、雅俗通之本調／變調皆採十五音順序：聲＋韻。
    """
    siann_bu = _normalize_siann_bu(siann_bu)

    if piau_im_huat in BP_TONE_PIAU_IM_HUAT:
        result = piau_im._get_BP_syllable(
            siann_bu, un_bu, tiau_ho, with_tone_number=False
        )
        if not result or not isinstance(result, tuple):
            return ""
        return f"{result[0]}{result[1]}"

    if piau_im_huat in ("十五音", "雅俗通"):
        if siann_bu == "":
            siann = "英"
        else:
            siann = piau_im.Siann_Bu_Dict[siann_bu]["十五音"]
        un = piau_im.Un_Bu_Dict[un_bu]["十五音"]
        return f"{siann}{un}"

    if piau_im_huat == "方音符號":
        key_siann = "ø" if siann_bu == "" else siann_bu
        siann = piau_im.Siann_Bu_Dict[key_siann]["方音符號"]
        un = piau_im.Un_Bu_Dict[un_bu]["方音符號"]
        body = f"{siann}{un}"
        for src, dst in TPS_REMAP.items():
            body = body.replace(src, dst)
        return body

    if piau_im_huat in ("注音二式", "台語注音二式"):
        mps2 = piau_im.MPS2_piau_im(siann_bu, un_bu, tiau_ho)
        return re.sub(r"\d+$", "", mps2 or "")

    if piau_im_huat == "台語音標":
        dict_key = "台語音標"
    elif piau_im_huat == "台羅拼音":
        dict_key = "台羅拼音"
    elif piau_im_huat == "白話字":
        dict_key = "白話字"
    else:
        logging_warning(f"尚未支援之標音方法本調／變調格式：{piau_im_huat}")
        return ""

    if siann_bu == "":
        siann = ""
    else:
        siann = piau_im.Siann_Bu_Dict[siann_bu][dict_key] or ""
    un = piau_im.Un_Bu_Dict[un_bu][dict_key]
    return f"{siann}{un}"


def format_bun_tiau(
    body: str,
    display_tone: int,
    piau_im_huat: str,
) -> str:
    """組出本調標音格式。"""
    if piau_im_huat in ("十五音", "雅俗通"):
        return f"{body}{CHINESE_TONE_MARKS[display_tone]}"
    return f"{body}{to_superscript(display_tone)}"


def format_bian_tiau(
    body: str,
    display_orig: int,
    display_sandhi: int,
    piau_im_huat: str,
) -> str:
    """組出變調標音格式。"""
    if piau_im_huat in ("十五音", "雅俗通"):
        # 十五音／雅俗通使用半形連字號
        return (
            f"{body}{CHINESE_TONE_MARKS[display_orig]}"
            f"-{CHINESE_TONE_MARKS[display_sandhi]}"
        )
    return (
        f"{body}{to_superscript(display_orig)}"
        f"{SUPERSCRIPT_MINUS}{to_superscript(display_sandhi)}"
    )


def convert_to_bun_or_bian_tiau_format(
    piau_im: PiauIm,
    piau_im_huat: str,
    tai_gi_im_piau: str,
    use_bian_tiau: bool,
) -> str:
    """
    將台語音標轉換為本調或變調標音格式。

    Args:
        piau_im: 標音轉換物件
        piau_im_huat: 漢字標音法（env【標音方法】）
        tai_gi_im_piau: 台語音標（TLPA+）
        use_bian_tiau: True=變調格式；False=本調格式
    """
    if not tai_gi_im_piau or str(tai_gi_im_piau).strip() == "":
        return ""

    im_piau = str(tai_gi_im_piau).strip()
    if not im_piau_iong_tiau_ho(im_piau):
        im_piau = convert_tl_with_tiau_hu_to_tlpa(im_piau)

    siann_bu, un_bu, tiau_ho = split_tai_gi_im_piau(im_piau)
    tl_tone = normalize_tl_tone(tiau_ho)
    sandhi_tone = get_sandhi_tone_tl(tl_tone, un_bu)

    body = get_syllable_body(
        piau_im=piau_im,
        piau_im_huat=piau_im_huat,
        siann_bu=siann_bu,
        un_bu=un_bu,
        tiau_ho=str(tl_tone),
    )
    if not body:
        return ""

    display_orig = to_display_tone(tl_tone, piau_im_huat)
    display_sandhi = to_display_tone(sandhi_tone, piau_im_huat)

    if use_bian_tiau:
        return format_bian_tiau(body, display_orig, display_sandhi, piau_im_huat)
    return format_bun_tiau(body, display_orig, piau_im_huat)


def _int_named_value(wb, name: str, default: int) -> int:
    """讀取活頁簿名稱為整數；缺值時回傳 default。"""
    value = get_value_by_name(wb, name)
    if value is None or str(value).strip() == "":
        return default
    return int(value)


def _named_text(wb, name: str) -> str:
    value = get_value_by_name(wb, name)
    if value is None:
        return ""
    text = str(value).strip()
    return "" if text == "None" else text


def copy_bian_tiau_sheet(wb):
    """自【漢字注音【模版】】複製【漢字注音【標變調】】。目標已存在時先刪除。"""
    sheet_names = [sheet.name for sheet in wb.sheets]
    missing = [
        name
        for name in (TEMPLATE_SHEET_NAME, SOURCE_SHEET_NAME)
        if name not in sheet_names
    ]
    if missing:
        raise ValueError(
            f"找不到工作表【{'、'.join(missing)}】，無法製作【{TARGET_SHEET_NAME}】。"
            f"現有工作表：{sheet_names}"
        )

    app = wb.app
    previous_alerts = app.display_alerts
    app.display_alerts = False
    try:
        if TARGET_SHEET_NAME in sheet_names:
            logging_process_step(
                f"工作表【{TARGET_SHEET_NAME}】已存在，先刪除後自【{TEMPLATE_SHEET_NAME}】重新製作。"
            )
            wb.sheets[TARGET_SHEET_NAME].delete()
        template = wb.sheets[TEMPLATE_SHEET_NAME]
        target = template.copy(after=template, name=TARGET_SHEET_NAME)
    finally:
        app.display_alerts = previous_alerts

    logging_process_step(f"已自【{TEMPLATE_SHEET_NAME}】複製製作【{target.name}】。")
    template_last_row = last_block_value_row(target)
    source = wb.sheets[SOURCE_SHEET_NAME]
    copy_article_values(source, target)
    clear_through_row = max(template_last_row, last_block_value_row(source))
    return target, clear_through_row


def last_block_value_row(sheet) -> int:
    """注音區塊 D 欄起，最後一個有值的列。找不到時回傳起始列。"""
    try:
        used_last = int(sheet.used_range.last_cell.row)
    except Exception:
        return START_ROW_NO
    if used_last < START_ROW_NO:
        return START_ROW_NO
    block = sheet.range((START_ROW_NO, START_COL), (used_last, END_COL))
    found = block.api.Find(
        What="*",
        After=block.api.Cells(1),
        LookIn=XL_VALUES,
        LookAt=XL_PART,
        SearchOrder=XL_BY_ROWS,
        SearchDirection=XL_PREVIOUS,
        MatchCase=False,
    )
    if found is None:
        return START_ROW_NO
    return int(found.Row)


def copy_article_values(source, target):
    """把【漢字注音】的注音格內容抄到新表，模版上的公式與欄列版面維持不動。"""
    last_row = max(
        int(source.used_range.last_cell.row),
        int(target.used_range.last_cell.row),
        START_ROW_NO,
    )
    article = source.range((START_ROW_NO, START_COL), (last_row, END_COL))
    target.range((START_ROW_NO, START_COL), (last_row, END_COL)).value = article.value

    plain_text = target.range(PLAIN_TEXT_CELL)
    formula = plain_text.formula
    if not (isinstance(formula, str) and formula.startswith("=")):
        plain_text.value = source.range(PLAIN_TEXT_CELL).value

    logging_process_step(f"已將【{SOURCE_SHEET_NAME}】的注音內容抄入【{target.name}】。")


def clear_hanji_fills(sheet, last_row: int, end_col: int) -> None:
    """把漢字列底色改回無填滿，清掉模版留在文章結尾後的灰底。人工標音列的黃底不動。"""
    row = START_ROW_NO + HAN_JI_OFFSET
    while row <= last_row:
        sheet.range((row, START_COL), (row, end_col)).color = None
        row += ROWS_PER_LINE


def mark_sandhi_cells(target, source_cells):
    """依來源灰底，在新表漢字儲存格重塗變調淺灰。"""
    for cell in source_cells:
        if not cell["sandhi"]:
            continue
        target.range((cell["han_ji_row"], cell["col"])).color = BIAN_TIAU_FILL_COLOR


def fill_bian_tiau_annotations(wb, target, clear_through_row: int) -> tuple[int, int]:
    """依灰底，把目標表的【漢字標音】寫成變調標準格式。回傳（寫入字數, 其中變調字數）。"""
    from b000_抄寫到SRT漢字注音工作表 import HanJiPiauImConverter, collect_source_cells

    piau_im_huat = _named_text(wb, "標音方法")
    if not piau_im_huat:
        raise ValueError("無法讀取名稱【標音方法】。")

    total_lines = _int_named_value(wb, "每頁總列數", DEFAULT_TOTAL_LINES)
    chars_per_row = _int_named_value(wb, "每列總字數", DEFAULT_CHARS_PER_ROW)
    end_col = min(START_COL + chars_per_row - 1, END_COL)
    han_ji_khoo = _named_text(wb, "漢字庫") or "河洛話"
    converter = HanJiPiauImConverter(
        PiauIm(han_ji_khoo=han_ji_khoo),
        piau_im_huat,
        SYLLABLE_FORMAT,
    )
    source = wb.sheets[SOURCE_SHEET_NAME]
    source_cells = collect_source_cells(source, total_lines, START_COL, end_col)
    page_last_row = START_ROW_NO + total_lines * ROWS_PER_LINE - 1
    clear_hanji_fills(target, max(clear_through_row, page_last_row), END_COL)
    mark_sandhi_cells(target, source_cells)

    written = 0
    sandhi_count = 0
    for cell in source_cells:
        han_ji = "" if cell["han_ji"] is None else str(cell["han_ji"]).strip()
        if not han_ji or not is_han_ji(han_ji):
            continue
        tai_gi = "" if cell["tai_gi_im_piau"] is None else str(cell["tai_gi_im_piau"]).strip()
        if not tai_gi:
            logging_warning(f"【{han_ji}】台語音標為空，略過漢字標音。")
            continue
        sandhi = bool(cell["sandhi"])
        piau_im = converter.convert(tai_gi, sandhi=sandhi)
        target.range((cell["han_ji_row"] + HAN_JI_PIAU_IM_DELTA, cell["col"])).value = piau_im
        written += 1
        if sandhi:
            sandhi_count += 1
    logging_process_step(f"【標音方法】：{piau_im_huat}")
    logging_process_step(f"【音節標音格式】：{SYLLABLE_FORMAT}")
    return written, sandhi_count


def process(wb, args) -> int:
    """製作【漢字注音【標變調】】，並填入變調標準格式的漢字標音。"""
    logging_process_step("<=========== 作業開始！==========>")
    sheet_name = TARGET_SHEET_NAME
    _ = args

    try:
        target, clear_through_row = copy_bian_tiau_sheet(wb)
        written, sandhi_count = fill_bian_tiau_annotations(wb, target, clear_through_row)
        target.activate()
        logging_process_step(
            f"已完成【{sheet_name}】：寫入 {written} 個漢字標音，其中 {sandhi_count} 個為變調（灰底）。"
        )
        return EXIT_CODE_SUCCESS
    except Exception as e:
        logging_exception(
            msg=f"製作【{sheet_name}】並寫入變調標準格式時發生例外！",
            error=e,
        )
        raise


def main(args) -> int:
    """主程式 - 從 Excel 呼叫或直接執行。"""
    current_file_path = Path(__file__).resolve()
    project_root = current_file_path.parent
    program_name = current_file_path.stem

    logging_process_step(f"《========== 程式開始執行：{program_name} ==========》")
    logging_process_step(f"專案根目錄為: {project_root}")

    wb = None
    try:
        wb = xw.Book.caller()
    except Exception:
        try:
            wb = xw.apps.active.books.active
        except Exception as e:
            logging_exc_error(msg="無法找到作用中的 Excel 工作簿！", error=e)
            return EXIT_CODE_NO_FILE

    if not wb:
        logging_exc_error(msg="無法取得 Excel 活頁簿！", error=None)
        return EXIT_CODE_NO_FILE

    try:
        exit_code = process(wb, args)
    except Exception as e:
        logging_exception(msg=f"作業程序發生異常，終止執行：{program_name}", error=e)
        return EXIT_CODE_PROCESS_FAILURE

    if exit_code != EXIT_CODE_SUCCESS:
        logging_exc_error(
            msg=f"處理作業發生異常，終止程式執行：{program_name}",
            error=None,
        )
        return EXIT_CODE_PROCESS_FAILURE

    try:
        if not Program.save_workbook_as_new_file(wb=wb):
            return EXIT_CODE_SAVE_FAILURE
    except Exception as e:
        logging_exception(msg="儲存檔案失敗！", error=e)
        return EXIT_CODE_SAVE_FAILURE

    print("\n")
    print("=" * 80)
    logging_process_step(f"《========== 程式終止執行：{program_name} ==========》")
    return EXIT_CODE_SUCCESS


def test_format_conversion() -> None:
    """單元測試：對照說明文件之閩拼變調／本調範例。"""
    piau_im = PiauIm("河洛話")
    piau_im_huat = "閩拼調符"

    expected = {
        ("tuan3", True): "duan⁵⁻³",
        ("hong5", False): "hong²",
        ("ze3", True): "ze⁵⁻³",
        ("u2", False): "wu³",
        ("zing7", True): "zing⁶⁻⁵",
        ("ciu1", True): "ciu¹⁻⁶",
        ("khong1", False): "kong¹",
        ("san1", True): "san¹⁻⁶",
        ("liam2", False): "liam³",
        ("siu1", True): "siu¹⁻⁶",
        ("bi5", False): "bbi²",
        ("sin1", True): "sin¹⁻⁶",
        ("liok8", False): "liok⁸",
    }

    print("=" * 70)
    print("測試本調／變調標音格式轉換（閩拼調符）")
    print("=" * 70)

    failed = 0
    for (tl, use_bian), want in expected.items():
        got = convert_to_bun_or_bian_tiau_format(
            piau_im=piau_im,
            piau_im_huat=piau_im_huat,
            tai_gi_im_piau=tl,
            use_bian_tiau=use_bian,
        )
        fmt = "變調" if use_bian else "本調"
        ok = got == want
        if not ok:
            failed += 1
        print(f"{'OK' if ok else 'NG'} {tl:8} ({fmt}) → {got!r}  期望 {want!r}")

    # 十五音格式抽樣
    sni_bian = convert_to_bun_or_bian_tiau_format(
        piau_im, "十五音", "tuan3", use_bian_tiau=True
    )
    sni_bun = convert_to_bun_or_bian_tiau_format(
        piau_im, "十五音", "tuan3", use_bian_tiau=False
    )
    print(f"十五音 本調 tuan3 → {sni_bun!r}（期望含「地觀三」）")
    print(f"十五音 變調 tuan3 → {sni_bian!r}（期望含「地觀三-二」）")

    print("=" * 70)
    if failed:
        print(f"測試失敗：{failed} 筆")
        raise SystemExit(1)
    print("測試完成：全部通過")


if __name__ == "__main__":
    import argparse

    parser = argparse.ArgumentParser(
        description="將【漢字標音】改寫為本調／變調標示格式",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
使用範例：
  python c100_漢字標音儲存格改用變調標示格式.py
  python c100_漢字標音儲存格改用變調標示格式.py --test
""",
    )
    parser.add_argument(
        "--test",
        action="store_true",
        help="執行格式轉換單元測試",
    )
    args = parser.parse_args()

    if args.test:
        test_format_conversion()
    else:
        exit_code = main(args)
        if exit_code != EXIT_CODE_SUCCESS:
            print(f"程式異常終止，錯誤代碼為: {exit_code}")
            sys.exit(exit_code)
