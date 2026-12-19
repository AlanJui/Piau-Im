"""b200_製作字幕檔.py v0.2.6

自【SRT漢字注音】工作表第 4 列起，依 Q 欄漢字列自動填寫 A:E，再讀取：
 - A 欄：編號
 - B 欄：顯示時刻（Show）
 - C 欄：隱藏時刻（Hide）
 - Q 欄：漢字
 - R 欄：漢字標音（b000 已依【音節標音格式】、【連字號】、
   【省略陰平與陰入調號】寫入，本程式原樣放入字幕）

組合成標準 SRT 區塊後輸出文字檔。預設輸出路徑：%USERPROFILE%\\_tmp\\_tmp.srt
可單獨執行；b000 完成【SRT漢字注音】並存檔後，也會呼叫本程式。

A:E 自動填寫由 mod_srt_timing.fill_timing_columns 處理（與 b000 共用）。

SRT 區塊格式：
  {編號}
  {顯示時刻} --> {隱藏時刻}
  {漢字}
  {漢字標音}

更新紀錄：
 - v0.2.6 2026-12-19: 由 b000 接續呼叫時，過程訊息只寫入日誌；Console 只顯示字幕與輸出路徑。
 - v0.2.5 2026-12-06: 可單獨執行；b000 存檔後也會呼叫本程式。R 欄沿用 b000 已寫入的漢字標音。
 - v0.2.3 2026-03-02: A:E 填寫改呼叫共用模組 mod_srt_timing。
 - v0.2.2 2026-03-02: 匯出前依 Q 欄自動填寫 A:E（編號／顯示／隱藏／持續／間距）。
 - v0.2.1 2026-03-02: B／C 時刻缺漏時改為停止並警告（不中止）；A 欄非數字時改用序號。
 - v0.2.0 2026-03-02: 改自【SRT漢字注音】A／B／C／Q／R 欄組裝 SRT（漢字＋漢字標音）。
 - v0.1.0 2026-09-12: 初版。自 I 欄【可匯出SRT】匯出，預設使用作用中活頁簿。
"""

# =========================================================================
# 載入程式所需套件/模組/函式庫
# =========================================================================
import os
import sys
from pathlib import Path

import xlwings as xw

from mod_logging import (
    init_logging,
    logging_detail,
    logging_exc_error,
    logging_exception,
    logging_process_step,
    logging_warning,
)
from mod_srt_timing import (
    HAN_JI_COL,
    HIDE_COL,
    INDEX_COL,
    SHOW_COL,
    START_ROW,
    cell_text,
    fill_timing_columns,
    format_srt_time,
)

# =========================================================================
# 常數定義
# =========================================================================
EXIT_CODE_SUCCESS = 0
EXIT_CODE_NO_FILE = 1
EXIT_CODE_INVALID_INPUT = 2
EXIT_CODE_SAVE_FAILURE = 3
EXIT_CODE_PROCESS_FAILURE = 10
EXIT_CODE_UNKNOWN_ERROR = 99

DEFAULT_SHEET_NAME = "SRT漢字注音"
PIAU_IM_COL = 18  # R 欄：漢字標音
DEFAULT_OUTPUT_DIR = "output9"
DEFAULT_SRT_PATH = Path.home() / "_tmp" / "_tmp.srt"

# =========================================================================
# 設定日誌
# =========================================================================
init_logging()


# =========================================================================
# 作業協助函數
# =========================================================================
def ensure_xlsx_extension(file_name: str) -> str:
    """檔名若無 .xlsx 則補上。"""
    return file_name if file_name.lower().endswith(".xlsx") else f"{file_name}.xlsx"


def resolve_workbook_path(file_arg: str, project_root: Path) -> Path:
    """解析 --file：絕對路徑照用；僅檔名時預設在 output9 尋找。"""
    raw = ensure_xlsx_extension(file_arg.strip())
    path = Path(raw).expanduser()

    if path.is_absolute():
        if path.exists():
            return path
        raise FileNotFoundError(f"找不到指定的 Excel 檔案：{path}")

    candidates = [
        path,
        project_root / path,
        project_root / DEFAULT_OUTPUT_DIR / path.name,
        project_root / DEFAULT_OUTPUT_DIR / path,
    ]
    for candidate in candidates:
        if candidate.exists():
            return candidate.resolve()

    searched = project_root / DEFAULT_OUTPUT_DIR / path.name
    raise FileNotFoundError(f"找不到指定的 Excel 檔案：{file_arg}（已於預設目錄尋找：{searched}）")


def resolve_srt_output_path(output_arg: str | None) -> Path:
    """解析輸出 SRT 路徑；未指定時使用 %USERPROFILE%\\_tmp\\_tmp.srt。"""
    if not output_arg:
        return DEFAULT_SRT_PATH

    raw = os.path.expandvars(output_arg.strip())
    path = Path(raw).expanduser()
    if path.suffix.lower() != ".srt":
        path = path.with_suffix(".srt") if not path.suffix else path
    return path


def get_workbook(file_arg: str | None, project_root: Path):
    """預設使用作用中活頁簿；僅在指定 --file 時才依 output9 開啟檔案。"""
    if file_arg:
        path = resolve_workbook_path(file_arg, project_root)
        logging_process_step(f"依 --file 開啟活頁簿：{path}")
        return xw.Book(str(path))

    try:
        return xw.Book.caller()
    except Exception:
        pass

    try:
        wb = xw.apps.active.books.active
        if wb:
            logging_process_step(f"使用作用中活頁簿：{wb.fullname}")
            return wb
    except Exception as e:
        logging_exc_error(msg="無法找到作用中的 Excel 工作簿！請先開啟活頁簿，或使用 --file 指定檔名。", error=e)
        return None

    return None


def resolve_srt_sheet(wb, sheet_arg: str | None):
    """取得【SRT漢字注音】工作表。"""
    sheet_name = sheet_arg or DEFAULT_SHEET_NAME
    sheet_names = [s.name for s in wb.sheets]
    if sheet_name not in sheet_names:
        raise ValueError(f"活頁簿找不到工作表【{sheet_name}】，現有工作表：{sheet_names}")
    return wb.sheets[sheet_name]


def build_srt_block(index: str, show: str, hide: str, han_ji: str, piau_im: str) -> str:
    """組裝單一 SRT 區塊（編號／時間軸／漢字／漢字標音）。"""
    lines = [index, f"{show} --> {hide}", han_ji]
    if piau_im:
        lines.append(piau_im)
    return "\n".join(lines)


def collect_srt_blocks(sheet) -> list[str]:
    """自第 4 列起讀取 A／B／C／Q／R，遇 Q 欄空白即停。"""
    blocks: list[str] = []
    row = START_ROW
    seq = 1
    while True:
        han_ji = cell_text(sheet.range((row, HAN_JI_COL)).value)
        if not han_ji:
            break

        show = format_srt_time(sheet.range((row, SHOW_COL)).value)
        hide = format_srt_time(sheet.range((row, HIDE_COL)).value)
        if not show or not hide:
            logging_warning(
                f"第 {row} 列起缺少顯示時刻（B）或隱藏時刻（C），"
                f"已匯出前 {len(blocks)} 則；其餘漢字列略過。"
            )
            break

        index = str(seq)
        raw_index = sheet.range((row, INDEX_COL)).value
        if raw_index is not None and str(raw_index).strip() != "":
            try:
                index = str(int(float(raw_index)))
            except (TypeError, ValueError):
                index = str(seq)

        piau_im = cell_text(sheet.range((row, PIAU_IM_COL)).value)
        blocks.append(build_srt_block(index, show, hide, han_ji, piau_im))
        seq += 1
        row += 1
    return blocks


def write_srt_file(blocks: list[str], output_path: Path) -> Path:
    """將 SRT 區塊寫入文字檔。"""
    output_path.parent.mkdir(parents=True, exist_ok=True)
    content = "\n\n".join(blocks)
    if content and not content.endswith("\n"):
        content += "\n"
    output_path.write_text(content, encoding="utf-8", newline="\n")
    return output_path


def process(wb, args, console_detail: bool = True) -> int:
    """自【SRT漢字注音】組裝 SRT 並輸出文字檔。

    console_detail 為 False 時（由 b000 接續呼叫），過程訊息只寫入日誌；
    Console 在 === 下方先顯示輸出路徑，再顯示字幕內容。
    """
    detail = logging_process_step if console_detail else logging_detail
    detail("<=========== 作業開始！==========>")

    try:
        sheet = resolve_srt_sheet(wb, getattr(args, "sheet", None))
        output_path = resolve_srt_output_path(getattr(args, "output", None))

        detail(f"活頁簿：{wb.fullname}")
        detail(f"工作表：{sheet.name}")
        detail(
            "來源欄：A 編號／B 顯示時刻／C 隱藏時刻／"
            f"Q 漢字／R 漢字標音（自第 {START_ROW} 列起；R 欄沿用 b000 已寫入的標音）"
        )
        detail(f"輸出檔：{output_path}")

        sheet.activate()
        fill_timing_columns(sheet, console=console_detail)
        blocks = collect_srt_blocks(sheet)
        if not blocks:
            raise ValueError(f"【{sheet.name}】工作表 Q 欄自 Q{START_ROW} 起沒有可匯出的漢字內容。")

        write_srt_file(blocks, output_path)
        content = output_path.read_text(encoding="utf-8")

        print("=" * 80)
        if console_detail:
            print(content, end="")
            print("=" * 80)
            logging_process_step(f"已輸出 {len(blocks)} 則字幕至：{output_path}")
        else:
            logging_process_step(f"輸出 {len(blocks)} 則字幕至：{output_path}")
            print(content, end="")
        return EXIT_CODE_SUCCESS

    except Exception as e:
        logging_exception(msg="匯出 SRT 字幕檔時發生例外！", error=e)
        raise


def main(args) -> int:
    """主程式：預設處理作用中活頁簿。"""
    current_file_path = Path(__file__).resolve()
    project_root = current_file_path.parent
    program_name = current_file_path.stem

    logging_process_step(f"《========== 程式開始執行：{program_name} ==========》")
    logging_process_step(f"專案根目錄為: {project_root}")

    try:
        wb = get_workbook(getattr(args, "file", None), project_root)
    except FileNotFoundError as e:
        logging_exc_error(msg=str(e), error=e)
        return EXIT_CODE_NO_FILE
    except Exception as e:
        logging_exc_error(msg="無法開啟 Excel 活頁簿！", error=e)
        return EXIT_CODE_NO_FILE

    if not wb:
        logging_exc_error(msg="無法取得 Excel 活頁簿！請先開啟活頁簿，或使用 --file 指定檔名。", error=None)
        return EXIT_CODE_NO_FILE

    try:
        exit_code = process(wb, args)
    except Exception as e:
        msg = f"作業程序發生異常，終止執行：{program_name}"
        logging_exception(msg=msg, error=e)
        return EXIT_CODE_PROCESS_FAILURE

    if exit_code != EXIT_CODE_SUCCESS:
        msg = f"處理作業發生異常，終止程式執行：{program_name}（處理作業程序，返回失敗碼）"
        logging_exc_error(msg=msg, error=None)
        return EXIT_CODE_PROCESS_FAILURE

    print("\n")
    print("=" * 80)
    logging_process_step(f"《========== 程式終止執行：{program_name} ==========》")
    return EXIT_CODE_SUCCESS


if __name__ == "__main__":
    import argparse

    parser = argparse.ArgumentParser(
        description="自【SRT漢字注音】A／B／C／Q／R 欄組裝並輸出 SRT 文字檔",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog=f"""
使用範例：
  python b200_製作字幕檔.py
      # 預設：作用中活頁簿【SRT漢字注音】，輸出至 {DEFAULT_SRT_PATH}
  python b200_製作字幕檔.py --file 【字幕】帛書版道德經。第十一章.xlsx
  python b200_製作字幕檔.py --sheet SRT漢字注音
  python b200_製作字幕檔.py --output %USERPROFILE%\\_tmp\\道德經.srt
""",
    )
    parser.add_argument(
        "--file",
        dest="file",
        default=None,
        help=f"活頁簿檔名或路徑；僅檔名時預設於 {DEFAULT_OUTPUT_DIR} 尋找。未指定則使用作用中活頁簿",
    )
    parser.add_argument(
        "--sheet",
        dest="sheet",
        default=None,
        help=f"工作表名稱（預設：{DEFAULT_SHEET_NAME}）",
    )
    parser.add_argument(
        "--output",
        dest="output",
        default=None,
        help=f"輸出 SRT 路徑（預設：{DEFAULT_SRT_PATH}）",
    )
    args = parser.parse_args()

    exit_code = main(args)
    if exit_code != EXIT_CODE_SUCCESS:
        print(f"程式異常終止，錯誤代碼為: {exit_code}")
        sys.exit(exit_code)
