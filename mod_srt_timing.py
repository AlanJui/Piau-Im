"""mod_srt_timing.py

【SRT漢字注音】工作表 A:E 欄自動填寫（供 b000／b200 共用）。

規則（自第 4 列起、依 Q 欄連續有漢字之列）：
 - A：1, 2, 3, …
 - B4 預設 00:00:00,000；Bn = B(n-1) + E(n-1)（秒）
 - Cn = Bn + Dn（秒）
 - D4 預設 20；D5 預設 2；D6 起抄 D5
 - E4 預設 25；E5 預設 5；E6 起抄 E5
"""

from __future__ import annotations

import re
from datetime import datetime, time

from mod_logging import logging_detail, logging_process_step

INDEX_COL = 1  # A 欄：編號
SHOW_COL = 2  # B 欄：顯示時刻
HIDE_COL = 3  # C 欄：隱藏時刻
DURATION_COL = 4  # D 欄：持續時間（秒）
GAP_COL = 5  # E 欄：到下個顯示時刻時長（秒）
HELPER_END_COL = 16  # P 欄：時刻輔助計算欄末端
HAN_JI_COL = 17  # Q 欄：漢字
ANNOTATION_COL = 20  # T 欄：上下注音文
START_ROW = 4
CLEAR_END_COL = ANNOTATION_COL  # 清除殘列時涵蓋 A:T

DEFAULT_SHOW_B4 = "00:00:00,000"
DEFAULT_DURATION_D4 = 20
DEFAULT_GAP_E4 = 25
DEFAULT_DURATION_D5 = 2
DEFAULT_GAP_E5 = 5


def cell_text(value) -> str:
    """儲存格值轉成去除首尾空白的字串；空值回傳空字串。"""
    if value is None:
        return ""
    return str(value).replace("\r\n", "\n").replace("\r", "\n").strip()


def format_srt_time(value) -> str:
    """將顯示／隱藏時刻轉成 SRT 時間字串 HH:MM:SS,mmm。"""
    if value is None:
        return ""

    if isinstance(value, datetime):
        return (
            f"{value.hour:02d}:{value.minute:02d}:{value.second:02d},"
            f"{value.microsecond // 1000:03d}"
        )

    if isinstance(value, time):
        return (
            f"{value.hour:02d}:{value.minute:02d}:{value.second:02d},"
            f"{value.microsecond // 1000:03d}"
        )

    text = str(value).strip()
    if not text:
        return ""

    # 容許 00:00:07.000 → 00:00:07,000
    text = text.replace(".", ",", 1) if re.fullmatch(r"\d{2}:\d{2}:\d{2}\.\d{1,3}", text) else text
    if re.fullmatch(r"\d{1,2}:\d{2}:\d{2},\d{1,3}", text):
        hh, mm, rest = text.split(":")
        ss, ms = rest.split(",")
        return f"{int(hh):02d}:{int(mm):02d}:{int(ss):02d},{int(ms):03d}"

    return text


def srt_time_to_ms(value) -> int:
    """SRT 時間字串轉毫秒。"""
    text = format_srt_time(value)
    if not text or not re.fullmatch(r"\d{2}:\d{2}:\d{2},\d{3}", text):
        raise ValueError(f"無法解析 SRT 時間：{value!r}")
    hh, mm, rest = text.split(":")
    ss, ms = rest.split(",")
    return ((int(hh) * 3600 + int(mm) * 60 + int(ss)) * 1000) + int(ms)


def ms_to_srt_time(ms: int) -> str:
    """毫秒轉 SRT 時間字串。"""
    if ms < 0:
        ms = 0
    hh, rem = divmod(ms, 3600000)
    mm, rem = divmod(rem, 60000)
    ss, milli = divmod(rem, 1000)
    return f"{hh:02d}:{mm:02d}:{ss:02d},{milli:03d}"


def as_seconds(value, default: float) -> float:
    """將儲存格值轉成秒數；空白或無效時用 default。"""
    if value is None or str(value).strip() == "":
        return float(default)
    try:
        return float(value)
    except (TypeError, ValueError):
        return float(default)


def count_han_ji_rows(sheet, start_row: int = START_ROW, han_ji_col: int = HAN_JI_COL) -> int:
    """計算 Q 欄自 start_row 起連續有漢字的列數。"""
    count = 0
    row = start_row
    while True:
        if not cell_text(sheet.range((row, han_ji_col)).value):
            break
        count += 1
        row += 1
    return count


def clear_timing_rows_after(sheet, after_row: int, start_row: int = START_ROW) -> int:
    """清除 after_row 之後仍殘留的 A:T（含 F:P 輔助欄、Q/R/T；例如模版多於實際句數）。"""
    last_row = max(sheet.used_range.last_cell.row, after_row)
    clear_from = after_row + 1
    if clear_from < start_row:
        clear_from = start_row
    if last_row < clear_from:
        return 0
    sheet.range((clear_from, INDEX_COL), (last_row, CLEAR_END_COL)).clear_contents()
    return last_row - clear_from + 1


def fill_timing_columns(
    sheet,
    start_row: int = START_ROW,
    han_ji_col: int = HAN_JI_COL,
    console: bool = True,
) -> int:
    """依 Q 欄漢字列自動填寫 A:E；回傳填寫列數。console 為 False 時，完成訊息只寫入日誌。"""
    row_count = count_han_ji_rows(sheet, start_row=start_row, han_ji_col=han_ji_col)
    if row_count <= 0:
        clear_timing_rows_after(sheet, start_row - 1, start_row=start_row)
        return 0

    end_row = start_row + row_count - 1

    # 種子列：空白才套預設，保留使用者已填的 B4／D4／E4／D5／E5
    b4_cell = sheet.range((start_row, SHOW_COL))
    if not format_srt_time(b4_cell.value):
        b4_cell.value = DEFAULT_SHOW_B4

    d4_cell = sheet.range((start_row, DURATION_COL))
    e4_cell = sheet.range((start_row, GAP_COL))
    d4_cell.value = as_seconds(d4_cell.value, DEFAULT_DURATION_D4)
    e4_cell.value = as_seconds(e4_cell.value, DEFAULT_GAP_E4)

    if row_count >= 2:
        d5_cell = sheet.range((start_row + 1, DURATION_COL))
        e5_cell = sheet.range((start_row + 1, GAP_COL))
        d5_cell.value = as_seconds(d5_cell.value, DEFAULT_DURATION_D5)
        e5_cell.value = as_seconds(e5_cell.value, DEFAULT_GAP_E5)

    d5 = as_seconds(
        sheet.range((start_row + 1, DURATION_COL)).value if row_count >= 2 else None,
        DEFAULT_DURATION_D5,
    )
    e5 = as_seconds(
        sheet.range((start_row + 1, GAP_COL)).value if row_count >= 2 else None,
        DEFAULT_GAP_E5,
    )

    # D6／E6 起抄 D5／E5
    for row in range(start_row + 2, end_row + 1):
        sheet.range((row, DURATION_COL)).value = d5
        sheet.range((row, GAP_COL)).value = e5

    # A／B／C
    show_ms = srt_time_to_ms(sheet.range((start_row, SHOW_COL)).value)
    for offset, row in enumerate(range(start_row, end_row + 1)):
        sheet.range((row, INDEX_COL)).value = offset + 1

        if offset > 0:
            prev_gap = as_seconds(
                sheet.range((row - 1, GAP_COL)).value,
                DEFAULT_GAP_E5 if row - 1 > start_row else DEFAULT_GAP_E4,
            )
            show_ms += int(round(prev_gap * 1000))
            sheet.range((row, SHOW_COL)).value = ms_to_srt_time(show_ms)
        else:
            sheet.range((row, SHOW_COL)).value = ms_to_srt_time(show_ms)

        duration = as_seconds(
            sheet.range((row, DURATION_COL)).value,
            DEFAULT_DURATION_D4 if row == start_row else DEFAULT_DURATION_D5,
        )
        hide_ms = show_ms + int(round(duration * 1000))
        sheet.range((row, HIDE_COL)).value = ms_to_srt_time(hide_ms)

    clear_timing_rows_after(sheet, end_row, start_row=start_row)
    fill_msg = f"已自動填寫 A{start_row}:E{end_row}（共 {row_count} 列）。"
    if console:
        logging_process_step(fill_msg)
    else:
        logging_detail(fill_msg)
    return row_count
