"""b100_字幕加注漢字標音.py v0.2.0

自【漢字注音】工作表，依與 b000 相同的斷句與標音規則
（【SRT漢字標音】、【音節標音格式】、【省略陰平與陰入調號】、【連字號】），
在 Console 輸出可複製的【漢字】與【漢字標音】。不寫入 Excel、不存檔。

Console：
 - 預設：每組為【漢字】、【漢字標音】、空白行。
 - --han_ji：只輸出漢字列（每列後接空白行）。
 - --lo_ma：只輸出漢字標音列（每列後接空白行）。

更新紀錄：
 - v0.2.0 2026-12-06: 改以 b000 的斷句與標音輸出 Console，供複製到其他程式。
 - v0.1.4 2026-03-02: Console 每組改為漢字／標音後接空白行。
 - v0.1.3 2026-11-29: 新增 --tiau_ho，輸出輸入式台羅拼音（數字調號；1、4 調可略）。
 - v0.1.0 2026-09-12: 初版。自字幕工作表 Q 欄讀漢文，將漢字標音寫入 R 欄。
"""

# =========================================================================
# 載入程式所需套件/模組/函式庫
# =========================================================================
import contextlib
import io
import logging
import sys
from pathlib import Path

from b000_抄寫到SRT漢字注音工作表 import (
    DEFAULT_CHARS_PER_ROW,
    DEFAULT_TOTAL_LINES,
    HanJiPiauImConverter,
    _int_named_value,
    _named_text,
    build_sentences,
    collect_source_cells,
    get_workbook,
    load_srt_settings,
    print_sentences,
    resolve_console_mode,
    resolve_source_sheet,
)
from mod_excel_access import END_COL, START_COL
from mod_logging import (
    init_logging,
    logging_exc_error,
    logging_exception,
)
from mod_標音 import PiauIm

# =========================================================================
# 常數定義
# =========================================================================
EXIT_CODE_SUCCESS = 0
EXIT_CODE_NO_FILE = 1
EXIT_CODE_INVALID_INPUT = 2
EXIT_CODE_SAVE_FAILURE = 3
EXIT_CODE_PROCESS_FAILURE = 10
EXIT_CODE_UNKNOWN_ERROR = 99

# =========================================================================
# 設定日誌
# =========================================================================
init_logging()


def build_console_sentences(wb):
    """依 b000 規則，自【漢字注音】組成（漢字, 漢字標音）列。準備過程不印到 Console。"""
    with contextlib.redirect_stdout(io.StringIO()) as captured:
        source_sheet = resolve_source_sheet(wb)
        settings = load_srt_settings(wb)
        total_lines = _int_named_value(wb, "每頁總列數", DEFAULT_TOTAL_LINES)
        chars_per_row = _int_named_value(wb, "每列總字數", DEFAULT_CHARS_PER_ROW)
        start_col = START_COL
        end_col = min(START_COL + chars_per_row - 1, END_COL)
        han_ji_khoo = _named_text(wb, "漢字庫", "河洛話") or "河洛話"
        converter = HanJiPiauImConverter(
            PiauIm(han_ji_khoo=han_ji_khoo),
            settings.piau_im_huat,
            settings.syllable_format,
            omit_yin_ping_jip=settings.omit_yin_ping_jip,
        )
        source_sheet.activate()
        source_cells = collect_source_cells(source_sheet, total_lines, start_col, end_col)
        sentences = build_sentences(
            source_cells,
            converter,
            link_mark=settings.link_mark,
            use_sandhi_link=settings.use_sandhi_link,
        )
    for line in captured.getvalue().splitlines():
        logging.info(line)
    return sentences


def process(wb, args) -> int:
    """在 Console 輸出【漢字注音】的漢字與漢字標音。"""
    try:
        sentences = build_console_sentences(wb)
        print_sentences(sentences, mode=resolve_console_mode(args))
        return EXIT_CODE_SUCCESS
    except Exception as e:
        logging_exception(msg="輸出【漢字注音】的漢字與漢字標音時發生例外！", error=e)
        raise


def _log_captured(captured: str) -> None:
    """把準備過程的訊息寫入日誌，不佔用可複製的 Console 輸出。"""
    for line in captured.splitlines():
        logging.info(line)


def main(args) -> int:
    """主程式：預設處理作用中活頁簿。Console 只印可複製的漢字與標音。"""
    current_file_path = Path(__file__).resolve()
    project_root = current_file_path.parent
    program_name = current_file_path.stem
    logging.info(f"《========== 程式開始執行：{program_name} ==========》")
    logging.info(f"專案根目錄為: {project_root}")

    prep = io.StringIO()
    try:
        with contextlib.redirect_stdout(prep):
            wb = get_workbook(getattr(args, "file", None), project_root)
    except FileNotFoundError as e:
        _log_captured(prep.getvalue())
        logging_exc_error(msg=str(e), error=e)
        return EXIT_CODE_NO_FILE
    except Exception as e:
        _log_captured(prep.getvalue())
        logging_exc_error(msg="無法開啟 Excel 活頁簿！", error=e)
        return EXIT_CODE_NO_FILE

    _log_captured(prep.getvalue())
    if not wb:
        logging_exc_error(msg="無法取得 Excel 活頁簿！請先開啟活頁簿，或使用 --file 指定檔名。", error=None)
        return EXIT_CODE_NO_FILE

    try:
        exit_code = process(wb, args)
    except Exception as e:
        logging_exception(msg=f"作業程序發生異常，終止執行：{program_name}", error=e)
        return EXIT_CODE_PROCESS_FAILURE

    if exit_code != EXIT_CODE_SUCCESS:
        logging_exc_error(msg=f"處理作業發生異常，終止程式執行：{program_name}", error=None)
        return EXIT_CODE_PROCESS_FAILURE

    logging.info(f"《========== 程式終止執行：{program_name} ==========》")
    return EXIT_CODE_SUCCESS


if __name__ == "__main__":
    import argparse

    parser = argparse.ArgumentParser(
        description="自【漢字注音】輸出可複製的【漢字】與【漢字標音】到 Console",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
使用範例：
  python b100_字幕加注漢字標音.py
      # 【漢字】與【漢字標音】各一行，組與組之間空一行
  python b100_字幕加注漢字標音.py --han_ji
      # 只輸出漢字
  python b100_字幕加注漢字標音.py --lo_ma
      # 只輸出漢字標音（拼音字母／注音符號）
""",
    )
    parser.add_argument(
        "--file",
        dest="file",
        default=None,
        help="活頁簿檔名或路徑。未指定則使用作用中活頁簿",
    )
    console_group = parser.add_mutually_exclusive_group()
    console_group.add_argument(
        "--han_ji",
        action="store_true",
        help="Console 只輸出漢字",
    )
    console_group.add_argument(
        "--lo_ma",
        action="store_true",
        help="Console 只輸出漢字標音（拼音字母／注音符號）",
    )
    args = parser.parse_args()

    exit_code = main(args)
    if exit_code != EXIT_CODE_SUCCESS:
        print(f"程式異常終止，錯誤代碼為: {exit_code}")
        sys.exit(exit_code)
