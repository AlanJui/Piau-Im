"""a100、a200 共用的《選音規則》：載入規則、預先比對全文，並記錄各漢字儲存格的讀音。"""

import os
from dataclasses import dataclass
from pathlib import Path

import openpyxl
import xlwings as xw

from mod_logging import logging_warning
from mod_標音 import split_tai_gi_im_piau

RULE_SHEET_NAME = "選音規則"
TEMPLATE_PATH = Path(__file__).resolve().parent / "_Template.xlsx"
REQUIRED_HEADERS = ("辭彙", "漢字", "語音類型", "台語音標")
GENERIC_TYPES = ("通用", "全部")
VOICE_TYPES = ("文讀音", "白話音", "其它") + GENERIC_TYPES
SOURCE_WORKBOOK = "作用中活頁簿"
SOURCE_TEMPLATE = "_Template.xlsx"


@dataclass(frozen=True)
class SelectionRule:
    phrase: str
    han_ji: str
    voice_type: str
    tai_gi_im_piau: str
    source: str
    source_row: int
    note: str = ""


@dataclass(frozen=True)
class RuleMatch:
    rule: SelectionRule
    start: int
    end: int


def _text(value) -> str:
    return "" if value is None else str(value).strip()


def _same_path(a, b) -> bool:
    try:
        return os.path.normcase(str(Path(a).resolve())) == os.path.normcase(str(Path(b).resolve()))
    except (OSError, TypeError, ValueError):
        return False


def parse_rules(rows, source: str) -> list[SelectionRule]:
    """解析《選音規則》表格。【附註】僅供人閱讀，不參與比對。"""
    rows = list(rows)
    if not rows or all(value is None for value in rows[0]):
        if all(all(value is None or str(value).strip() == "" for value in row) for row in rows):
            return []
        raise ValueError(f"{source} 的【{RULE_SHEET_NAME}】工作表缺少標題列。")

    headers = [_text(value) for value in rows[0]]
    missing = [name for name in REQUIRED_HEADERS if name not in headers]
    if missing:
        raise ValueError(f"{source} 的【{RULE_SHEET_NAME}】工作表缺少欄位：{'、'.join(missing)}")
    columns = {name: headers.index(name) for name in REQUIRED_HEADERS}

    rules = []
    for row_no, row in enumerate(rows[1:], start=2):
        values = {name: _text(row[idx]) if idx < len(row) else "" for name, idx in columns.items()}
        if not any(values.values()):
            continue
        empty = [name for name in REQUIRED_HEADERS if not values[name]]
        location = f"{source} 的【{RULE_SHEET_NAME}】第 {row_no} 列"
        if empty:
            raise ValueError(f"{location}未填寫：{'、'.join(empty)}")
        phrase, han_ji = values["辭彙"], values["漢字"]
        if len(han_ji) != 1 or han_ji not in phrase:
            raise ValueError(f"{location}的【漢字】【{han_ji}】須為【辭彙】【{phrase}】中的單一漢字。")
        if values["語音類型"] not in VOICE_TYPES:
            raise ValueError(f"{location}的【語音類型】【{values['語音類型']}】無效，請填寫：{'、'.join(VOICE_TYPES)}。")
        rules.append(
            SelectionRule(
                phrase=phrase,
                han_ji=han_ji,
                voice_type=values["語音類型"],
                tai_gi_im_piau=values["台語音標"],
                source=source,
                source_row=row_no,
                note=(
                    _text(row[headers.index("附註")])
                    if "附註" in headers and headers.index("附註") < len(row)
                    else ""
                ),
            )
        )
    return rules


def read_excel_rules(wb, source: str) -> list[SelectionRule]:
    """讀取已開啟活頁簿中的《選音規則》；沒有此工作表時回傳空清單。"""
    if RULE_SHEET_NAME not in [sheet.name for sheet in wb.sheets]:
        return []
    sheet = wb.sheets[RULE_SHEET_NAME]
    last = sheet.used_range.last_cell
    rows = sheet.range((1, 1), (last.row, last.column)).options(ndim=2).value
    return parse_rules(rows or [], source)


def read_template_rules(wb=None, template_path: Path | None = None) -> list[SelectionRule]:
    """固定讀取專案根目錄的 _Template.xlsx。模版已在 Excel 開啟時，讀取開啟中的內容。"""
    path = Path(template_path) if template_path is not None else TEMPLATE_PATH
    if wb is not None:
        try:
            for app in xw.apps:
                for book in app.books:
                    if _same_path(book.fullname, path):
                        return read_excel_rules(book, SOURCE_TEMPLATE)
        except ValueError:
            raise
        except Exception as e:
            logging_warning(f"無法讀取 Excel 中已開啟的【{path.name}】，改讀磁碟檔案：{e}")

    if not path.is_file():
        logging_warning(f"找不到選音規則模版：{path}")
        return []
    template = openpyxl.load_workbook(path, read_only=True, data_only=True)
    try:
        if RULE_SHEET_NAME not in template.sheetnames:
            logging_warning(f"【{path}】沒有【{RULE_SHEET_NAME}】工作表。")
            return []
        return parse_rules(template[RULE_SHEET_NAME].iter_rows(values_only=True), SOURCE_TEMPLATE)
    finally:
        template.close()


def load_rules(wb, voice_type: str, template_path: Path | None = None) -> list[SelectionRule]:
    """合併作用中活頁簿與模版的規則，並篩選適用的語音類型。"""
    voice_type = _text(voice_type)
    workbook_rules = read_excel_rules(wb, SOURCE_WORKBOOK)
    template_rules = read_template_rules(wb, template_path)

    def applicable(rule: SelectionRule) -> bool:
        return rule.voice_type == voice_type or rule.voice_type in GENERIC_TYPES or voice_type == "全部"

    return [rule for rule in workbook_rules + template_rules if applicable(rule)]


def match_rules(text: str, rules: list[SelectionRule]) -> dict[int, RuleMatch]:
    """比對全文，回傳「文字索引 → 命中規則」。

    多字辭彙優先於單字；同一類別中，作用中活頁簿優先於模版；
    同一來源內，較長的辭彙優先。
    """
    candidates: dict[int, list[RuleMatch]] = {}
    for rule in rules:
        start = text.find(rule.phrase)
        while start != -1:
            for offset, char in enumerate(rule.phrase):
                if char == rule.han_ji:
                    candidates.setdefault(start + offset, []).append(RuleMatch(rule, start, start + len(rule.phrase)))
            start = text.find(rule.phrase, start + 1)

    def priority(match: RuleMatch):
        rule = match.rule
        return (
            1 if len(rule.phrase) > 1 else 0,
            1 if rule.source == SOURCE_WORKBOOK else 0,
            len(rule.phrase),
            0 if rule.voice_type in GENERIC_TYPES else 1,
        )

    result = {}
    for index in sorted(candidates):
        matches = candidates[index]
        best_priority = max(priority(match) for match in matches)
        best = [match for match in matches if priority(match) == best_priority]
        readings = {match.rule.tai_gi_im_piau for match in best}
        if len(readings) > 1:
            details = "；".join(
                f"{m.rule.source} 第 {m.rule.source_row} 列【{m.rule.phrase}】={m.rule.tai_gi_im_piau}" for m in best
            )
            logging_warning(f"⚠️ 【{text[index]}】的選音規則衝突：{details}。此字改用字典讀音。")
            continue
        result[index] = best[0]
    return result


def _cell_text(value) -> str:
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value)


def read_sheet_text(sheet, program) -> tuple[str, list[tuple[int, int]]]:
    """批次讀取【漢字注音】的漢字儲存格及其座標。"""
    start_row = int(program.han_ji_start_row)
    step = int(program.ROWS_PER_LINE)
    start_col, end_col = int(program.start_col), int(program.end_col)
    last_row = max(int(sheet.used_range.last_cell.row), start_row)
    data = sheet.range((start_row, start_col), (last_row, end_col)).options(ndim=2).value

    chars, coordinates = [], []
    for offset in range(0, len(data), step):
        for col_offset, value in enumerate(data[offset]):
            char = _cell_text(value)
            if char == "φ":
                return "".join(chars), coordinates
            if char == "\n":
                chars.append(char)
                coordinates.append((start_row + offset, start_col + col_offset))
                break
            if char == "":
                continue
            for single in char:
                chars.append(single)
                coordinates.append((start_row + offset, start_col + col_offset))
    return "".join(chars), coordinates


def report_matches(text: str, matches: dict[int, RuleMatch]) -> None:
    print("=" * 80)
    print(f"【{RULE_SHEET_NAME}】預先比對結果：共 {len(matches)} 個漢字命中。")
    for index, match in matches.items():
        rule = match.rule
        print(
            f"  【{rule.phrase}】→【{rule.han_ji}】：{rule.tai_gi_im_piau}"
            f"（{rule.source} 第 {rule.source_row} 列）"
        )


def prepare_a100(processor, wb, text: str) -> None:
    """a100 填入漢字前，先比對讀入的純文字。"""
    program = processor.program
    rules = load_rules(wb, program.ue_im_lui_piat)
    matches = match_rules(text, rules)
    report_matches(text, matches)
    processor.selection_rules_pending = (text, matches)


def bind_a100(processor, sheet) -> None:
    """漢字填入後，將預先比對結果對應到工作表座標。"""
    text, matches = processor.selection_rules_pending
    processor.selection_rule_records = _bind(sheet, processor.program, text, matches)


def prepare_a200(processor, wb, sheet) -> None:
    """a200 開始時，以 V3 全文重新比對最新的《選音規則》。"""
    program = processor.program
    rules = load_rules(wb, program.ue_im_lui_piat)
    value = sheet.range("V3").value
    text = "" if value is None else str(value)
    text = text.replace("\r\n", "\n").replace("\r", "\n")
    if not text:
        if rules:
            logging_warning(
                f"⚠️ 【漢字注音】V3 沒有內容，改以漢字儲存格比對【{RULE_SHEET_NAME}】。"
                "可執行 a399_更新漢字注音工作表V3儲存格.py 更新 V3。"
            )
            text, _ = read_sheet_text(sheet, program)
        else:
            processor.selection_rule_records = {}
            return
    matches = match_rules(text, rules)
    report_matches(text, matches)
    processor.selection_rule_records = _bind(sheet, program, text, matches)


def _bind(sheet, program, text: str, matches: dict[int, RuleMatch]) -> dict[tuple[int, int], SelectionRule]:
    if not matches:
        return {}
    actual_text, actual_coordinates = read_sheet_text(sheet, program)
    if actual_text == text:
        return {actual_coordinates[index]: match.rule for index, match in matches.items()}
    else:
        logging_warning(
            "⚠️ 【漢字注音】的文字與 V3（或讀入的文字）不一致。"
            "僅套用能確定位置的選音規則；請執行 a399_更新漢字注音工作表V3儲存格.py 更新 V3 後，再執行 a200。"
        )
        # 對齊兩段文字，保留內容相同且連續的區段
        from difflib import SequenceMatcher

        mapping = {}
        matcher = SequenceMatcher(None, text, actual_text, autojunk=False)
        for block in matcher.get_matching_blocks():
            for offset in range(block.size):
                mapping[block.a + offset] = block.b + offset
        records = {}
        for index, match in matches.items():
            span = range(match.start, match.end)
            if all(i in mapping for i in span):
                positions = [mapping[i] for i in span]
                if positions == list(range(positions[0], positions[0] + len(positions))):
                    records[actual_coordinates[mapping[index]]] = match.rule
        return records


def rule_entry(rule: SelectionRule) -> dict:
    """將選音規則轉成與字典查詢結果相同的格式。"""
    initial, final, tone = split_tai_gi_im_piau(rule.tai_gi_im_piau)
    return {
        "漢字": rule.han_ji,
        "台語音標": f"{initial}{final}{tone}",
        "標音": rule.tai_gi_im_piau,
        "聲母": initial,
        "韻母": final,
        "聲調": tone,
    }


def apply_selection_rule(processor, cell) -> bool:
    """若此儲存格命中預先記錄的選音規則，寫入該讀音並回傳 True。"""
    records = getattr(processor, "selection_rule_records", None)
    if not records:
        return False
    coordinate = (cell.row, cell.column)
    rule = records.get(coordinate)
    han_ji = cell.value
    if rule is None or rule.han_ji != han_ji:
        return False

    entry = rule_entry(rule)
    program = processor.program
    if program.han_ji_khoo_name == "河洛話":
        tai_gi_im_piau, han_ji_piau_im = processor._convert_piau_im_by_entry(entry)
    else:
        tai_gi_im_piau, han_ji_piau_im = processor._convert_piau_im(rule.tai_gi_im_piau)

    if not tai_gi_im_piau or not han_ji_piau_im:
        logging_warning(
            f"⚠️ 【{RULE_SHEET_NAME}】【{rule.phrase}】的【{han_ji}】讀音【{rule.tai_gi_im_piau}】轉換失敗，改用字典讀音。"
        )
        return False

    # 移除同一座標先前的自動標音或缺字紀錄，避免字庫重複記錄
    for dictionary in (processor.piau_im_ji_khoo_dict, processor.khuat_ji_piau_ji_khoo_dict):
        _remove_coordinate(dictionary, han_ji, coordinate)

    cell.offset(-1, 0).value = tai_gi_im_piau
    cell.offset(1, 0).value = han_ji_piau_im
    processor.piau_im_ji_khoo_dict.add_entry(
        han_ji=han_ji,
        tai_gi_im_piau=tai_gi_im_piau,
        hau_ziann_im_piau="N/A",
        coordinate=coordinate,
    )
    print(
        f"【{han_ji}】： [{tai_gi_im_piau}] /【{han_ji_piau_im}】"
        f" <== 【{RULE_SHEET_NAME}】【{rule.phrase}】（{rule.source}）"
    )
    return True


def _normalize_reading(value) -> str:
    text = _text(value)
    if not text:
        return ""
    try:
        initial, final, tone = split_tai_gi_im_piau(text)
    except (TypeError, ValueError, IndexError):
        return text.lower()
    if tone == "6":
        tone = "7"
    return f"{initial}{final}{tone}"


def report_suggested_reading(cell, han_ji: str, options: list[tuple[str, str]], records: dict) -> bool:
    """啟動時的選音規則與本次字典查詢結果吻合時，在 Console 提報建議讀音。"""
    rule = records.get((cell.row, cell.column))
    if rule is None or rule.han_ji != han_ji:
        return False

    expected = _normalize_reading(rule.tai_gi_im_piau)
    matched = [
        (index, tai_gi_im_piau, han_ji_piau_im)
        for index, (tai_gi_im_piau, han_ji_piau_im) in enumerate(options, start=1)
        if tai_gi_im_piau and _normalize_reading(tai_gi_im_piau) == expected
    ]
    if not matched:
        return False

    _, tai_gi_im_piau, han_ji_piau_im = matched[0]
    address = f"{xw.utils.col_name(cell.column)}{cell.row}"
    choices = "、".join(str(index) for index, _, _ in matched)
    display = f"[{tai_gi_im_piau}]"
    if han_ji_piau_im:
        display += f" /【{han_ji_piau_im}】"
    print(f"\n💡 【建議用讀音】：{address}【{han_ji}】→ {display}（選擇編號：{choices}）")
    print(f"   依據：《{RULE_SHEET_NAME}》【{rule.phrase}】（{rule.source} 第 {rule.source_row} 列）")
    if rule.note:
        print(f"   附註：{rule.note}")
    return True


def _remove_coordinate(dictionary, han_ji: str, coordinate: tuple[int, int]) -> None:
    entries = dictionary.ji_khoo_dict.get(han_ji)
    if not entries:
        return
    remaining = []
    for entry in entries:
        coordinates = entry.get("coordinates", [])
        if coordinate in coordinates:
            entry["coordinates"] = [item for item in coordinates if item != coordinate]
            if not entry["coordinates"]:
                continue
        remaining.append(entry)
    dictionary.ji_khoo_dict[han_ji] = remaining
