"""
a301_復核檢視意見.py

用途：復核《漢字注音【AI檢視】》工作表中的 Excel【註解】，
由使用者決定改用建議讀音或保留原音。
繼承 a300 的導航及校對功能鍵，並新增：
  N 鍵      : 瀏覽作用儲存格的【註解】並決定讀音
  Ctrl+N    : 回覆作用儲存格的【註解】，寫入備忘註記
  Tab       : 跳到下一個有【註解】的漢字儲存格
  Shift+Tab : 跳到上一個有【註解】的漢字儲存格

使用範例：
  python a301_復核檢視意見.py
  python a301_復核檢視意見.py --start E5
  python a301_復核檢視意見.py --pian-tiau
"""

import argparse
import builtins
import logging
import os
import re
import sys
import time
import unicodedata
from contextlib import contextmanager
from dataclasses import dataclass, field

import xlwings as xw

import a300_漢字注音工作表校對 as a300

SHEET_NAME = "漢字注音【AI檢視】"
PIAN_TIAU_SHEET_NAME = "漢字注音【AI標變調】"
CATEGORIES = ("本調明確錯誤", "本調待確認")
PIAN_TIAU_CATEGORIES = CATEGORIES + ("選音待確認", "拼寫待確認", "節奏待確認", "變調明確錯誤", "變調待確認", "體例彈性／待確認")

_VALUE = r"[「『`【\[]?\s*([^\s，,。；;、」』`】\]）)]+)"
_CHANGE = re.compile(r"(?<![A-Za-z0-9])\$?([A-Za-z]{1,3})\$?(\d+)\s*(?:改為|改成|修改為|修正為|更改為)\s*" + _VALUE)
_GENERIC_CHANGE = re.compile(r"建議(?:改為|改成|讀音\s*[：:]|使用)\s*" + _VALUE)
_ORIGINAL = re.compile(r"目前本調\s*[：:]?\s*" + _VALUE)
_ORIGINAL_LOWER = re.compile(r"目前本調\s*[：:]?\s*[^，,。；;\n]+[，,]\s*(?:台羅拼音|台羅|漢字標音|方音符號|白話字|閩拼|下方標音)\s*[：:]?\s*" + _VALUE)
_CHARACTER = re.compile(r"之「([^」]+)」\s*[：:]")


def _text(value) -> str:
    return "" if value is None else str(value).strip()


def _same(a, b) -> bool:
    return unicodedata.normalize("NFC", _text(a)) == unicodedata.normalize("NFC", _text(b))


def _address(row: int, col: int) -> str:
    return f"{xw.utils.col_name(col)}{row}"


@dataclass
class CommentData:
    row: int
    col: int
    text: str
    threaded: object = None
    legacy: object = None
    replies: list[str] = field(default_factory=list)
    author: str = ""
    resolved: bool = False


@dataclass
class ReviewDecision:
    category: str
    original: str
    original_lower: str
    suggested: str
    suggested_lower: str
    change_upper: bool = True
    change_lower: bool = True


def _comment_text(comment) -> str:
    value = comment.Text
    if callable(value):
        value = value()
    return _text(value)


def read_comment(sheet, row: int, col: int) -> CommentData | None:
    """讀取新版 Excel【註解】及其回覆，亦支援舊版【附註】。"""
    api = sheet.range((row, col)).api
    threaded = api.CommentThreaded
    if threaded is not None:
        data = CommentData(row=row, col=col, text=_comment_text(threaded), threaded=threaded)
        try:
            data.author = _text(threaded.Author.Name)
        except Exception:
            pass
        try:
            data.resolved = bool(threaded.Resolved)
        except Exception:
            pass
        replies = threaded.Replies
        for index in range(1, int(replies.Count) + 1):
            reply = replies.Item(index)
            content = _comment_text(reply)
            try:
                author = _text(reply.Author.Name)
            except Exception:
                author = ""
            data.replies.append(f"{author}：{content}" if author else content)
        return data

    legacy = api.Comment
    if legacy is not None:
        return CommentData(row=row, col=col, text=_comment_text(legacy), legacy=legacy)
    return None


def parse_comment(text: str, row: int, col: int, current: str = "", current_lower: str = "") -> ReviewDecision | None:
    """依註解內容解析決擇選項；建議修改的位址必須屬於目前漢字。"""
    category = next((name for name in CATEGORIES if f"【{name}】" in text), "")
    if not category:
        return None

    upper = _address(row - 1, col)
    lower = _address(row + 1, col)
    changes = {}
    for letters, number, value in _CHANGE.findall(text):
        address = f"{letters.upper()}{int(number)}"
        if address not in (upper, lower):
            raise ValueError(f"註解建議修改 {address}，但目前漢字對應的標音儲存格為 {upper}、{lower}。")
        if address in changes and not _same(changes[address], value):
            raise ValueError(f"註解對 {address} 提出了不同的建議讀音。")
        changes[address] = value

    if not changes:
        generic = _GENERIC_CHANGE.search(text)
        if not generic:
            raise ValueError("註解中找不到可套用的建議讀音，可使用空白鍵、D、J 或 E 鍵修改讀音。")
        changes[upper] = generic.group(1)

    original_match = _ORIGINAL.search(text)
    lower_match = _ORIGINAL_LOWER.search(text)
    original = original_match.group(1) if original_match else current
    original_lower = lower_match.group(1) if lower_match else ""

    change_upper = upper in changes
    return ReviewDecision(
        category=category,
        original=original,
        original_lower=original_lower,
        suggested=changes.get(upper, current),
        suggested_lower=changes.get(lower, ""),
        change_upper=change_upper,
        change_lower=lower in changes or change_upper,
    )


def _sandhi_lower(converter, reading: str, sandhi: bool) -> str:
    """將台語音標轉為變調工作表使用的上標調號格式。"""
    match = re.fullmatch(r"(.+?)([0-9])", reading.strip())
    if not match:
        raise ValueError(f"無法辨識變調讀音：{reading}")
    base, tone = match.groups()
    converted = unicodedata.normalize("NFD", converter(reading))
    letters = "".join(ch for ch in converted if ch not in "\u0300\u0301\u0302\u0304\u030d\u030f")
    letters = unicodedata.normalize("NFC", letters)
    superscript = str.maketrans("0123456789", "⁰¹²³⁴⁵⁶⁷⁸⁹")
    result = letters + tone.translate(superscript)
    if sandhi:
        changes = {"1": "7", "2": "1", "3": "2", "5": "7", "7": "3"}
        if base.endswith(("p", "t", "k")):
            changes.update({"4": "8", "8": "4"})
        elif base.endswith("h"):
            changes.update({"4": "2", "8": "3"})
        if tone in changes:
            result += "⁻" + changes[tone].translate(superscript)
    return result


def parse_pian_tiau_comment(text: str, row: int, col: int, current: str = "", current_lower: str = "") -> ReviewDecision | None:
    """解析《漢字注音【AI標變調】》的選音、拼寫及節奏建議。"""
    if any(f"【{name}】" in text for name in CATEGORIES):
        return parse_comment(text, row, col, current, current_lower)
    category = next((name for name in PIAN_TIAU_CATEGORIES if f"【{name}】" in text), "")
    if not category:
        return None

    upper = _address(row - 1, col)
    lower = _address(row + 1, col)
    normalized = re.sub(r"修正為|修改為", "改為", text)

    if category == "節奏待確認":
        rhythm = re.search(r"此時「([^」]+)」標為\s*" + _VALUE, text)
        if not rhythm:
            return None
        original = re.search(r"目前「[^」]+」[^。]*?標為\s*" + _VALUE, text)
        return ReviewDecision(
            category=category,
            original=current,
            original_lower=original.group(1) if original else current_lower,
            suggested=current,
            suggested_lower=rhythm.group(2),
            change_upper=False,
            change_lower=True,
        )

    decision = parse_comment(normalized.replace(f"【{category}】", "【本調待確認】", 1), row, col, current, current_lower)
    if decision is None:
        return None
    decision.category = category
    lower_match = re.search(r"下方標音(?:應為|改為|建議為)\s*" + _VALUE, text)
    if lower_match and decision.change_upper:
        decision.suggested_lower = lower_match.group(1)
    original_lower = re.search(r"本表(?:標為|保留原拼寫並標為)\s*" + _VALUE, text)
    if original_lower:
        decision.original_lower = original_lower.group(1)
    elif not decision.original_lower and not decision.change_upper:
        decision.original_lower = current_lower
    return decision


class _ExitProgram(BaseException):
    """Ctrl+C 結束 a301；避免被繼承功能當成取消單次輸入。"""


class _StoppedListener:
    def start(self):
        pass

    def stop(self):
        pass


def _clipboard_text() -> str:
    try:
        import win32clipboard

        win32clipboard.OpenClipboard()
        try:
            if win32clipboard.IsClipboardFormatAvailable(win32clipboard.CF_UNICODETEXT):
                return win32clipboard.GetClipboardData(win32clipboard.CF_UNICODETEXT) or ""
        finally:
            win32clipboard.CloseClipboard()
    except Exception as e:
        logging.debug(f"無法讀取剪貼簿：{e}")
    return ""


def _display_width(text: str) -> int:
    return sum(
        0 if unicodedata.combining(ch) else 2 if unicodedata.east_asian_width(ch) in ("W", "F") else 1
        for ch in text
    )


def _read_windows_console_line(prompt: str = "") -> str | None:
    """使用 Windows 原生整行輸入，讓倉頡等中文輸入法可連續輸入；無法使用時傳回 None。"""
    import ctypes
    import msvcrt
    import threading
    from ctypes import wintypes as w

    kernel32 = ctypes.WinDLL("kernel32", use_last_error=True)
    user32 = ctypes.WinDLL("user32", use_last_error=True)

    class _KeyEvent(ctypes.Structure):
        _fields_ = [
            ("bKeyDown", w.BOOL),
            ("wRepeatCount", w.WORD),
            ("wVirtualKeyCode", w.WORD),
            ("wVirtualScanCode", w.WORD),
            ("UnicodeChar", w.WORD),
            ("dwControlKeyState", w.DWORD),
        ]

    class _Event(ctypes.Union):
        _fields_ = [("KeyEvent", _KeyEvent), ("padding", ctypes.c_byte * 16)]

    class _InputRecord(ctypes.Structure):
        _fields_ = [("EventType", w.WORD), ("Event", _Event)]

    class _ReadControl(ctypes.Structure):
        _fields_ = [
            ("nLength", w.ULONG),
            ("nInitialChars", w.ULONG),
            ("dwCtrlWakeupMask", w.ULONG),
            ("dwControlKeyState", w.ULONG),
        ]

    kernel32.GetConsoleMode.argtypes = [w.HANDLE, ctypes.POINTER(w.DWORD)]
    kernel32.GetConsoleMode.restype = w.BOOL
    kernel32.SetConsoleMode.argtypes = [w.HANDLE, w.DWORD]
    kernel32.SetConsoleMode.restype = w.BOOL
    kernel32.ReadConsoleW.argtypes = [w.HANDLE, w.LPVOID, w.DWORD, ctypes.POINTER(w.DWORD), ctypes.POINTER(_ReadControl)]
    kernel32.ReadConsoleW.restype = w.BOOL
    kernel32.WriteConsoleInputW.argtypes = [w.HANDLE, ctypes.POINTER(_InputRecord), w.DWORD, ctypes.POINTER(w.DWORD)]
    kernel32.WriteConsoleInputW.restype = w.BOOL
    kernel32.GetConsoleWindow.restype = w.HWND
    user32.GetAsyncKeyState.argtypes = [ctypes.c_int]
    user32.GetAsyncKeyState.restype = ctypes.c_short
    user32.GetForegroundWindow.restype = w.HWND
    user32.GetAncestor.argtypes = [w.HWND, w.UINT]
    user32.GetAncestor.restype = w.HWND

    try:
        handle = msvcrt.get_osfhandle(sys.stdin.fileno())
    except (AttributeError, OSError, ValueError):
        return None
    old_mode = w.DWORD()
    if not kernel32.GetConsoleMode(handle, ctypes.byref(old_mode)):
        return None

    # 整段輸入期間維持原生編輯模式，不在每個字元之間切換主控台模式。
    mode = (old_mode.value | 0x0001 | 0x0002 | 0x0004 | 0x0020) & ~0x0200
    if not kernel32.SetConsoleMode(handle, mode):
        return None

    cancel_code = 0x1E
    parts: list[str] = []
    errors: list[BaseException] = []

    def read():
        try:
            while True:
                size = 4096
                buffer = (ctypes.c_uint16 * size)()
                count = w.DWORD()
                control = _ReadControl(ctypes.sizeof(_ReadControl), 0, (1 << cancel_code) | (1 << 3), 0)
                ctypes.set_last_error(0)
                ok = kernel32.ReadConsoleW(handle, buffer, size, ctypes.byref(count), ctypes.byref(control))
                if not ok:
                    raise ctypes.WinError(ctypes.get_last_error())
                if count.value == 0:
                    raise KeyboardInterrupt
                text = bytes(buffer)[: count.value * 2].decode("utf-16-le", errors="surrogatepass")
                parts.append(text)
                if text.endswith(("\r", "\n", chr(cancel_code), "\x03")):
                    return
        except BaseException as e:
            errors.append(e)

    def wake(code: int = cancel_code):
        record = _InputRecord()
        record.EventType = 1  # KEY_EVENT
        record.Event.KeyEvent.bKeyDown = True
        record.Event.KeyEvent.wRepeatCount = 1
        record.Event.KeyEvent.UnicodeChar = code
        written = w.DWORD()
        kernel32.WriteConsoleInputW(handle, ctypes.byref(record), 1, ctypes.byref(written))

    def console_focused() -> bool:
        foreground = user32.GetForegroundWindow()
        if not foreground:
            return False
        windows = {kernel32.GetConsoleWindow()}
        controller = _active_controller
        if controller is not None:
            windows.add(controller.console_hwnd)
        windows.discard(None)
        windows.discard(0)
        root = user32.GetAncestor(foreground, 2)  # GA_ROOT
        if foreground in windows or root in windows:
            return True
        # 終端機視窗可能在啟動後改變；Excel 不應觸發文字輸入的取消。
        try:
            from mod_window_focus import _is_console_window

            return bool(_is_console_window(foreground))
        except Exception:
            return False

    cancelled = threading.Event()
    listener = None
    thread = threading.Thread(target=read, daemon=True)
    started = False

    def cancel():
        if thread.is_alive() and not cancelled.is_set():
            cancelled.set()
            wake()

    try:
        print(prompt, end="", flush=True)
        thread.start()
        started = True

        if a300.HAS_PYNPUT:
            from pynput import keyboard as native_keyboard

            def on_press(key):
                if key == native_keyboard.Key.esc and console_focused():
                    cancel()

            try:
                listener = native_keyboard.Listener(on_press=on_press, suppress=False)
                listener.start()
            except Exception as e:
                logging.debug(f"無法啟動 Esc 監聽：{e}")
                listener = None

        escape_down = bool(user32.GetAsyncKeyState(0x1B) & 0x8000)
        while thread.is_alive():
            thread.join(0.02)
            if listener is None or not listener.is_alive():
                down = bool(user32.GetAsyncKeyState(0x1B) & 0x8000)
                if down and not escape_down and console_focused():
                    cancel()
                escape_down = down
    except KeyboardInterrupt:
        if started and thread.is_alive():
            wake(3)
            thread.join(1)
        print()
        raise
    finally:
        if listener is not None:
            listener.stop()
        kernel32.SetConsoleMode(handle, old_mode.value)

    result = "".join(parts)
    if cancelled.is_set() and chr(cancel_code) in result:
        print("Esc")
        return ""
    if errors:
        error = errors[0]
        if isinstance(error, KeyboardInterrupt):
            print()
        raise error
    if "\x03" in result:
        print()
        raise KeyboardInterrupt
    if chr(cancel_code) in result:
        print("Esc")
        return ""

    result = result.rstrip("\r\n")
    if "\x16" in result:
        result = result.replace("\x16", _clipboard_text())
    cleaned = []
    for ch in result:
        if ch in ("\r", "\n", "\t"):
            cleaned.append(" ")
        elif ch.isprintable() or "\ud800" <= ch <= "\udfff":
            cleaned.append(ch)
    return "".join(cleaned).encode("utf-16", "surrogatepass").decode("utf-16", "replace")


def _read_console_line(prompt: str = "") -> str:
    """讀取文字；Esc 立即取消，Ctrl+C 結束程式。"""
    import msvcrt

    if sys.platform == "win32":
        native_result = _read_windows_console_line(prompt)
        if native_result is not None:
            return native_result

    print(prompt, end="", flush=True)
    chars: list[str] = []

    def append(text: str):
        for ch in text:
            if ch in ("\r", "\n", "\t"):
                ch = " "
            if ch.isprintable() or "\ud800" <= ch <= "\udfff":
                chars.append(ch)
                print(ch, end="", flush=True)

    while True:
        if not msvcrt.kbhit():
            time.sleep(0.03)
            continue
        ch = msvcrt.getwch()
        if ch in ("\x00", "\xe0"):
            msvcrt.getwch()
            continue
        if ch == "\x1b":
            print("Esc")
            return ""
        if ch == "\x03":
            print()
            raise KeyboardInterrupt
        if ch in ("\r", "\n"):
            print()
            result = "".join(chars)
            return result.encode("utf-16", "surrogatepass").decode("utf-16", "replace")
        if ch == "\b":
            if chars:
                removed = chars.pop()
                if "\udc00" <= removed <= "\udfff" and chars and "\ud800" <= chars[-1] <= "\udbff":
                    removed = chars.pop() + removed
                    removed = removed.encode("utf-16", "surrogatepass").decode("utf-16", "replace")
                width = _display_width(removed)
                print("\b" * width + " " * width + "\b" * width, end="", flush=True)
            continue
        if ch == "\x16":  # Ctrl+V
            append(_clipboard_text())
            continue
        append(ch)


class _KeyboardProxy:
    """讓 a300 每次重新啟動鍵盤監聽時，都能追蹤 Ctrl 鍵的放開事件。"""

    def __init__(self, original):
        self._original = original

    def __getattr__(self, name):
        return getattr(self._original, name)

    def Listener(self, *args, **kwargs):
        owner = getattr(kwargs.get("on_press"), "__self__", None)
        if isinstance(owner, ReviewController):
            if not owner.running:
                return _StoppedListener()
            owner._ctrl_keys.clear()
            owner._shift_keys.clear()
            owner._held_review_keys.clear()
            kwargs.setdefault("on_release", owner.on_key_release)
        return self._original.Listener(*args, **kwargs)


_pending_review_keys: list[tuple[str, bool]] = []


def _console_review_reader():
    """讀取 Console 按鍵，並保留按下 Tab 當下的 Shift 狀態。"""
    import ctypes
    import msvcrt
    from ctypes import wintypes as w

    class KeyEvent(ctypes.Structure):
        _fields_ = [
            ("bKeyDown", w.BOOL),
            ("wRepeatCount", w.WORD),
            ("wVirtualKeyCode", w.WORD),
            ("wVirtualScanCode", w.WORD),
            ("UnicodeChar", w.WORD),
            ("dwControlKeyState", w.DWORD),
        ]

    class Event(ctypes.Union):
        _fields_ = [("KeyEvent", KeyEvent), ("padding", ctypes.c_byte * 16)]

    class InputRecord(ctypes.Structure):
        _fields_ = [("EventType", w.WORD), ("Event", Event)]

    kernel32 = ctypes.WinDLL("kernel32", use_last_error=True)
    user32 = ctypes.WinDLL("user32", use_last_error=True)
    kernel32.GetConsoleMode.argtypes = [w.HANDLE, ctypes.POINTER(w.DWORD)]
    kernel32.GetConsoleMode.restype = w.BOOL
    kernel32.GetNumberOfConsoleInputEvents.argtypes = [w.HANDLE, ctypes.POINTER(w.DWORD)]
    kernel32.GetNumberOfConsoleInputEvents.restype = w.BOOL
    kernel32.ReadConsoleInputW.argtypes = [w.HANDLE, ctypes.POINTER(InputRecord), w.DWORD, ctypes.POINTER(w.DWORD)]
    kernel32.ReadConsoleInputW.restype = w.BOOL
    user32.GetAsyncKeyState.argtypes = [ctypes.c_int]
    user32.GetAsyncKeyState.restype = ctypes.c_short

    try:
        handle = msvcrt.get_osfhandle(sys.stdin.fileno())
    except (AttributeError, OSError, ValueError):
        return None
    mode = w.DWORD()
    if not kernel32.GetConsoleMode(handle, ctypes.byref(mode)):
        return None

    shift_down = False
    pending = _pending_review_keys

    def read_key() -> tuple[str, bool]:
        nonlocal shift_down
        if pending:
            return pending.pop(0)
        while True:
            count = w.DWORD()
            if not kernel32.GetNumberOfConsoleInputEvents(handle, ctypes.byref(count)):
                raise ctypes.WinError(ctypes.get_last_error())
            if not count.value:
                time.sleep(0.03)
                continue
            record = InputRecord()
            read = w.DWORD()
            if not kernel32.ReadConsoleInputW(handle, ctypes.byref(record), 1, ctypes.byref(read)):
                raise ctypes.WinError(ctypes.get_last_error())
            if not read.value or record.EventType != 1:
                continue
            key = record.Event.KeyEvent
            if key.wVirtualKeyCode in (0x10, 0xA0, 0xA1):
                shift_down = bool(key.bKeyDown)
                continue
            if not key.bKeyDown:
                continue
            if key.wVirtualKeyCode == 0x09 or key.UnicodeChar == ord("\t"):
                shift = bool(key.dwControlKeyState & 0x0010) or shift_down
                if not shift:
                    shift = bool(user32.GetAsyncKeyState(0x10) & 0x8000)
                pending.extend([("\t", shift)] * max(0, int(key.wRepeatCount) - 1))
                return "\t", shift
            if key.UnicodeChar:
                value = (chr(key.UnicodeChar), False)
                pending.extend([value] * max(0, int(key.wRepeatCount) - 1))
                return value

    return read_key


class ReviewController(a300.NavigationController):
    EXTRA_HELP = (
        "  N 鍵            : 瀏覽【作用儲存格】的【註解】並決定讀音",
        "  Ctrl+N          : 回覆【作用儲存格】的【註解】（備忘註記）",
        "  Ctrl+D          : 刪除【作用儲存格】的【註解】（標示為已處理）",
        "  Ctrl+A          : 輸入 Excel 儲存格位址（如 K45），切換【作用儲存格】",
        "  Tab             : 跳到下一個有【註解】的漢字儲存格並顯示註解",
        "  Shift+Tab       : 跳到上一個有【註解】的漢字儲存格並顯示註解",
        "  Esc             : 取消目前功能或待執行工作，返回導航",
    )
    EXIT_HELP = "  Ctrl+C          : 結束程式"

    def __init__(self, wb, sheet, edit_mode=False, console_hwnd=None):
        global _active_controller
        super().__init__(wb, sheet, edit_mode=edit_mode, console_hwnd=console_hwnd)
        _active_controller = self
        self._ctrl_keys = set()
        self._shift_keys = set()
        self._held_review_keys = set()
        self._selected_comment_position = None
        self._manual_snapshots = {}
        self._converter = None
        self._next_review_direction = None

    def build_query_args(self, manual_input: bool = False):
        args = super().build_query_args(manual_input=manual_input)
        args.review_sheet_name = self.sheet.name
        return args

    @staticmethod
    def _is_ctrl(key) -> bool:
        if not a300.HAS_PYNPUT:
            return False
        keys = a300.keyboard.Key
        return key in (keys.ctrl, keys.ctrl_l, keys.ctrl_r)

    @staticmethod
    def _is_shift(key) -> bool:
        if not a300.HAS_PYNPUT:
            return False
        keys = a300.keyboard.Key
        return key in (keys.shift, keys.shift_l, keys.shift_r)

    def on_key_release(self, key):
        if self._is_ctrl(key):
            self._ctrl_keys.discard(key)
        if self._is_shift(key):
            self._shift_keys.discard(key)
        if getattr(key, "vk", None) == 0x4E or _text(getattr(key, "char", None)).lower() == "n":
            self._held_review_keys.discard("n")
        if getattr(key, "vk", None) == 0x44 or _text(getattr(key, "char", None)).lower() == "d":
            self._held_review_keys.discard("d")
        if getattr(key, "vk", None) == 0x41 or _text(getattr(key, "char", None)).lower() == "a":
            self._held_review_keys.discard("a")

    def request_exit(self):
        if self.running:
            print("\n按下 Ctrl+C，程式結束")
        self.running = False
        self.pending_action = None
        self.last_move_time = None
        self._next_review_direction = None

    def on_key_press(self, key):
        if not self.running:
            return False
        if a300.HAS_PYNPUT and key == a300.keyboard.Key.esc:
            self.pending_action = "cancel"
            self.last_move_time = None
            return
        if self._is_ctrl(key):
            self._ctrl_keys.add(key)
            return
        if self._is_shift(key):
            self._shift_keys.add(key)
            return
        if a300.HAS_PYNPUT and key == a300.keyboard.Key.tab:
            shift = bool(self._shift_keys)
            if not shift and sys.platform == "win32":
                import ctypes

                shift = bool(ctypes.windll.user32.GetAsyncKeyState(0x10) & 0x8000)
            self.pending_action = "previous_comment" if shift else "next_comment"
            return

        char = getattr(key, "char", None)
        vk = getattr(key, "vk", None)
        ctrl = bool(self._ctrl_keys)
        if not ctrl and sys.platform == "win32":
            try:
                import ctypes

                ctrl = bool(ctypes.windll.user32.GetAsyncKeyState(0x11) & 0x8000)
            except Exception:
                pass

        if char == "\x03" or (ctrl and (vk == 0x43 or (isinstance(char, str) and char.lower() == "c"))):
            self.request_exit()
            return False

        if char == "\x01" or (ctrl and (vk == 0x41 or (isinstance(char, str) and char.lower() == "a"))):
            if "a" not in self._held_review_keys:
                self._held_review_keys.add("a")
                self.pending_action = "jump_to_cell"
            return

        if char == "\x04" or (ctrl and (vk == 0x44 or (isinstance(char, str) and char.lower() == "d"))):
            if "d" not in self._held_review_keys:
                self._held_review_keys.add("d")
                self.pending_action = "delete_comment"
            return

        is_n = (isinstance(char, str) and char.lower() == "n") or char == "\x0e" or (ctrl and vk == 0x4E)
        if is_n:
            if "n" in self._held_review_keys:
                return
            self._held_review_keys.add("n")
            self.pending_action = "reply_comment" if ctrl or char == "\x0e" else "review_comment"
            return
        return super().on_key_press(key)

    def sync_active_cell(self) -> bool:
        """以 Excel 目前的作用儲存格為準，支援鍵盤導航及滑鼠選取。"""
        try:
            active = self.wb.api.Application.ActiveCell
            if active is None:
                print("⚠️ 無法取得 Excel 作用儲存格。")
                return False
            parent = active.Parent
            if os.path.normcase(str(parent.Parent.FullName)) != os.path.normcase(str(self.wb.fullname)) or parent.Name != self.sheet.name:
                print(f"⚠️ 請先切換至目前活頁簿的《{self.sheet.name}》工作表，或按 A 鍵切換作用儲存格。")
                return False
            row, col = int(active.Row), int(active.Column)
        except Exception as e:
            print(f"⚠️ 無法讀取 Excel 作用儲存格：{e}")
            return False

        han_ji_row = a300.snap_to_han_ji_row(row)
        last_row = a300.get_row_from_line(max(1, self.total_lines))
        if row < a300.START_ROW - 2 or han_ji_row > last_row or not a300.START_COL <= col <= a300.END_COL:
            print(f"⚠️ {_address(row, col)} 不在漢字注音範圍內，請選取漢字儲存格。")
            return False

        if (han_ji_row, col) != (self.current_row, self.current_col):
            self.current_row, self.current_col = han_ji_row, col
            self.last_move_time = None
        self._selected_comment_position = (row, col)
        return True

    def _find_comment(self) -> CommentData | None:
        selected = self._selected_comment_position
        if selected and selected[1] == self.current_col and a300.snap_to_han_ji_row(selected[0]) == self.current_row:
            if selected != (self.current_row, self.current_col):
                data = read_comment(self.sheet, *selected)
                if data is not None:
                    return data
        return read_comment(self.sheet, self.current_row, self.current_col)

    def jump_to_comment(self, forward: bool = True):
        """依閱讀順序，跳到目前位置前一個或後一個有註解的漢字儲存格。"""
        self.last_move_time = None
        try:
            positions = set()
            last_row = a300.get_row_from_line(max(1, self.total_lines))
            for collection_name in ("CommentsThreaded", "Comments"):
                collection = getattr(self.sheet.api, collection_name)
                for index in range(1, int(collection.Count) + 1):
                    cell = collection.Item(index).Parent
                    row, col = int(cell.Row), int(cell.Column)
                    if (
                        a300.START_ROW <= row <= last_row
                        and (row - a300.START_ROW) % a300.ROWS_PER_LINE == 0
                        and a300.START_COL <= col <= a300.END_COL
                    ):
                        positions.add((row, col))

            if not positions:
                print(f"\n《{self.sheet.name}》沒有含【註解】的漢字儲存格。")
                return

            ordered = sorted(positions)
            current = (self.current_row, self.current_col)
            if forward:
                target = next((pos for pos in ordered if pos > current), None)
            else:
                target = next((pos for pos in reversed(ordered) if pos < current), None)

            if target is None:
                if forward:
                    print(f"\n{self.current_cell_address()}：已無下一個【註解】，無法再往後移動。")
                else:
                    print(f"\n{self.current_cell_address()}：已無上一個【註解】，無法再往前移動。")
                return False

            row, col = target
            self.move_to_cell(row, col, reset_timer=False, center_vertically=row != self.current_row)
            self.last_move_time = None
            print(f"  【註解】{ordered.index(target) + 1} / {len(ordered)}")
            return True
        except Exception as e:
            logging.exception(f"切換註解儲存格失敗：{e}")
            print(f"❌ 切換註解儲存格失敗：{e}")
        return False

    def process_pending_action(self):
        global _active_controller
        _active_controller = self
        if not self.running:
            self.pending_action = None
            return
        if self.pending_action in ("cancel", "esc"):
            self.pending_action = None
            self.last_move_time = None
            self._next_review_direction = None
            self._selected_comment_position = None
            print(">> 已取消待執行的操作，返回導航。")
            return
        try:
            return self._process_pending_action()
        except (_ExitProgram, KeyboardInterrupt):
            self.request_exit()
            if self.listener:
                self.listener.stop()

    def _process_pending_action(self):
        action = self.pending_action
        if action is None:
            return
        if action == "jump_to_cell":
            self._selected_comment_position = None
            return super().process_pending_action()

        self.pending_action = None
        if not self.sync_active_cell():
            return

        fallback_modules = {
            "query_and_replace_thok_im": ("HAS_A250", "a250"),
            "query_san_hap_it_and_replace": ("HAS_A251", "a251"),
            "query_and_assign_thok_im": ("HAS_A260", "a260"),
            "fill_manual_mark": ("HAS_A224", "a224"),
        }
        if action in fallback_modules:
            flag, name = fallback_modules[action]
            if not getattr(a300, flag, False):
                print(f"❌ 無法載入 {name}，本次未變更《{self.sheet.name}》。")
                return

        if action in ("next_comment", "previous_comment"):
            self._selected_comment_position = None
            if not self.jump_to_comment(forward=action == "next_comment"):
                return
            action = "review_comment"

        if action in ("review_comment", "reply_comment", "delete_comment"):
            self.last_move_time = None
            try:
                if action == "review_comment":
                    self.review_comment()
                elif action == "delete_comment":
                    data = self._find_comment()
                    if data is None:
                        print(f"\n{self.current_cell_address()} 沒有【註解】。")
                    else:
                        self._delete_comment(data)
                else:
                    self.reply_comment()
            except Exception as e:
                logging.exception(f"處理註解失敗：{e}")
                print(f"❌ 處理註解失敗：{e}")
            finally:
                self._selected_comment_position = None
            return

        self._selected_comment_position = None
        self.pending_action = action
        return super().process_pending_action()

    @contextmanager
    def _console_input(self):
        if getattr(self, "_console_depth", 0):
            self._console_depth += 1
            try:
                yield
            finally:
                self._console_depth -= 1
            return

        had_listener = self.listener is not None
        if had_listener:
            self.listener.stop()
            time.sleep(0.3)
        self._console_depth = 1
        try:
            self.focus_console(quiet=True)
            yield
        except (_ExitProgram, KeyboardInterrupt):
            self.request_exit()
            raise
        finally:
            self._console_depth = 0
            self.select_current_cell()
            a300.activate_excel_window(self.wb)
            if had_listener and self.running:
                self.listener = a300.keyboard.Listener(on_press=self.on_key_press, suppress=True)
                self.listener.start()
                time.sleep(0.3)
            if self.running:
                print("✓ 已恢復導航模式\n")

    def _read_review_choice(self, prompt: str) -> str:
        """R 鍵立即回覆註解；其他決擇沿用輸入後按 Enter 確認。"""
        if sys.platform != "win32" or not sys.stdin or not sys.stdin.isatty():
            return input(prompt).strip().lstrip("\ufeff")

        import msvcrt

        read_key = _console_review_reader()
        print(prompt, end="", flush=True)
        chars = []
        while True:
            shift = False
            if read_key is not None:
                ch, shift = read_key()
            else:
                if not msvcrt.kbhit():
                    time.sleep(0.03)
                    continue
                ch = msvcrt.getwch()
                if ch in ("\x00", "\xe0"):
                    extended = msvcrt.getwch()
                    if extended == "\x0f":  # Shift+Tab
                        print("Shift+Tab")
                        return "shift+tab"
                    continue
            if ch.lower() == "r" or ch == "\x0e":
                print("R")
                return "r"
            if ch.lower() == "d":
                print("D")
                return "d"
            if ch == "\x04":
                print("Ctrl+D")
                return "d"
            if ch == "\t":
                if shift:
                    print("Shift+Tab")
                    return "shift+tab"
                print("Tab")
                return "tab"
            if ch == "\x1b":
                print("Esc")
                return "esc"
            if ch == "\x03":
                print()
                raise KeyboardInterrupt
            if ch in ("\r", "\n"):
                print()
                return "".join(chars).strip().lstrip("\ufeff")
            if ch == "\b":
                if chars:
                    chars.pop()
                    print("\b \b", end="", flush=True)
                continue
            if ch.isprintable():
                chars.append(ch)
                print(ch, end="", flush=True)

    def _handle_review_navigation(self, choice: str) -> bool:
        if choice == "esc":
            print(">> 已取消，返回導航。")
            return True
        if choice in ("tab", "shift+tab"):
            self._next_review_direction = choice == "tab"
            return True
        return False

    def _show_comment(self, data: CommentData):
        han_ji = _text(self.sheet.range((self.current_row, self.current_col)).value)
        print("\n" + "=" * 70)
        print(f"《{self.sheet.name}》 {_address(data.row, data.col)}【{han_ji}】的【註解】")
        print("=" * 70)
        if data.author:
            print(f"作者：{data.author}" + ("（已解決）" if data.resolved else ""))
        print(data.text)
        for index, reply in enumerate(data.replies, start=1):
            print(f"  回覆 {index}｜{reply}")
        print("-" * 70)

    def _convert(self, reading: str) -> str:
        from mod_excel_access import workbook_name
        from mod_標音 import PiauIm
        from mod_程式 import tlpa_tng_han_ji_piau_im

        if self._converter is None:
            dictionary = workbook_name(self.wb, "漢字庫").refers_to_range.value
            method = workbook_name(self.wb, "標音方法").refers_to_range.value
            self._converter = (PiauIm(han_ji_khoo=dictionary), method)
        converter, method = self._converter
        result = tlpa_tng_han_ji_piau_im(piau_im=converter, piau_im_huat=method, tai_gi_im_piau=reading)
        if not result:
            raise ValueError(f"無法將讀音【{reading}】轉換為漢字標音。")
        return result

    def review_comment(self):
        """顯示註解，並允許在瀏覽時直接切換前一個或後一個註解。"""
        data = self._find_comment()
        if data is None:
            print(f"\n{self.current_cell_address()} 沒有【註解】。")
            return

        self._next_review_direction = None
        with self._console_input():
            while self.running:
                self._review_current_comment()
                if not self.running or self._next_review_direction is None:
                    break
                forward = self._next_review_direction
                self._next_review_direction = None
                self._selected_comment_position = None
                if not self.jump_to_comment(forward=forward):
                    break
            self._next_review_direction = None
            _pending_review_keys.clear()

    def _review_current_comment(self):
        data = self._find_comment()
        if data is None:
            print(f"\n{self.current_cell_address()} 沒有【註解】。")
            return

        row, col = self.current_row, self.current_col
        manual = self.sheet.range((row - 2, col))
        upper = self.sheet.range((row - 1, col))
        han_ji_cell = self.sheet.range((row, col))
        lower = self.sheet.range((row + 1, col))
        han_ji = han_ji_cell.value
        self._show_comment(data)

        try:
            parser = parse_pian_tiau_comment if self.sheet.name == PIAN_TIAU_SHEET_NAME else parse_comment
            decision = parser(data.text, row, col, _text(upper.value), _text(lower.value))
            character = _CHARACTER.search(data.text)
            if decision and decision.category == "節奏待確認":
                character = re.search(r"此時「([^」]+)」標為", data.text)
            if decision and character and not _same(character.group(1), han_ji):
                raise ValueError(f"註解所指漢字為【{character.group(1)}】，目前儲存格為【{_text(han_ji)}】。")
        except ValueError as e:
            print(f"⚠️ {e}")
            decision = None

        with self._console_input():
            if decision is None:
                choice = self._read_review_choice("此註解沒有讀音決擇選項。R：回覆註解　　D：刪除註解　　Tab／Shift+Tab：切換註解　　Esc：取消，返回導航：")
                if self._handle_review_navigation(choice):
                    return
                if choice.lower() == "r" or choice == "\x0e":
                    self._write_reply(data)
                elif choice.lower() == "d" or choice == "\x04":
                    self._delete_comment(data)
                return

            suggested_display = decision.suggested if decision.change_upper else f"{_address(row + 1, col)} = {decision.suggested_lower}"
            original_display = decision.original if decision.change_upper else f"{_address(row + 1, col)} = {decision.original_lower or _text(lower.value)}"
            if self.sheet.name == PIAN_TIAU_SHEET_NAME and decision.change_upper:
                if decision.suggested_lower:
                    suggested_display += f" / {decision.suggested_lower}"
                if decision.original_lower:
                    original_display += f" / {decision.original_lower}"

            print(f"目前儲存格讀音：{_text(upper.value)} / {_text(lower.value)}")
            print(f"請決擇【{decision.category}】：")
            print(f"  （1）改用建議：{suggested_display}")
            print(f"  （2）保留原音：{original_display}")
            print("  R：回覆註解　　D：刪除註解　　Esc：取消，返回導航")
            print("  Tab／Shift+Tab：下一個／上一個註解")

            while True:
                choice = self._read_review_choice("請輸入決擇（1／2）：")
                choice = {"１": "1", "２": "2"}.get(choice, choice)
                if self._handle_review_navigation(choice):
                    return
                if choice == "":
                    print(">> 已取消，未變更讀音。")
                    return
                if choice.lower() == "r" or choice == "\x0e":
                    self._write_reply(data)
                    return
                if choice.lower() == "d" or choice == "\x04":
                    self._delete_comment(data)
                    return
                if choice in ("1", "2"):
                    break
                print("⚠️ 請輸入 1 或 2；Esc：取消，返回導航。")

            if not _same(han_ji_cell.value, han_ji):
                raise ValueError("漢字儲存格內容已變更，本次未修改讀音。")

            cells = [manual, upper, lower]
            before = [cell.value for cell in cells]
            after = list(before)
            key = (row, col)

            if choice == "1":
                if decision.change_upper:
                    after[1] = decision.suggested
                    if not decision.suggested_lower and self.sheet.name == PIAN_TIAU_SHEET_NAME:
                        after[2] = _sandhi_lower(self._convert, decision.suggested, "⁻" in _text(before[2]))
                    else:
                        after[2] = decision.suggested_lower or self._convert(decision.suggested)
                    if _text(before[0]):
                        after[0] = decision.suggested
                else:
                    after[2] = decision.suggested_lower
            else:
                if decision.change_upper:
                    if not decision.original:
                        raise ValueError("無法取得原音，本次未修改讀音。")
                    after[1] = decision.original
                    if decision.original_lower:
                        after[2] = decision.original_lower
                    elif not _same(before[1], decision.original):
                        if self.sheet.name == PIAN_TIAU_SHEET_NAME:
                            after[2] = _sandhi_lower(self._convert, decision.original, "⁻" in _text(before[2]))
                        else:
                            after[2] = self._convert(decision.original)
                    if key in self._manual_snapshots and _text(before[0]) and _same(before[0], decision.suggested):
                        after[0] = self._manual_snapshots[key]
                    elif _text(before[0]) and not _same(before[1], decision.original) and _same(before[0], decision.suggested):
                        after[0] = decision.original
                else:
                    if not decision.original_lower:
                        raise ValueError("無法取得原本的漢字標音，本次未修改讀音。")
                    after[2] = decision.original_lower

            try:
                for cell, old, new in zip(cells, before, after):
                    if not _same(old, new):
                        cell.value = new
            except Exception:
                for cell, old in zip(cells, before):
                    try:
                        cell.value = old
                    except Exception:
                        logging.exception("還原標音失敗")
                raise

            if choice == "1" and decision.change_upper and key not in self._manual_snapshots:
                self._manual_snapshots[key] = before[0]
            elif choice == "2":
                self._manual_snapshots.pop(key, None)

            label = "已改用建議" if choice == "1" else "已保留原音"
            print(f"✓ {self.current_cell_address()}【{han_ji}】{label}：{_text(after[1])} / {_text(after[2])}")

    def _write_reply(self, data: CommentData | None):
        row, col = (data.row, data.col) if data is not None else (self.current_row, self.current_col)
        address = _address(row, col)
        if data is None:
            print(f"{address} 沒有【註解】，可新增一則備忘註解。")
            prompt = "請輸入新註解（Esc：取消，返回導航）："
        else:
            prompt = f"請輸入 {address} 的回覆註解（Esc：取消，返回導航）："
        reply = input(prompt).strip().lstrip("\ufeff")
        if not reply:
            print(">> 未輸入內容，已取消。")
            return

        if data is None:
            self.sheet.range((row, col)).api.AddCommentThreaded(reply)
            print(f"✓ 已在 {address} 新增【註解】：{reply}")
        elif data.threaded is not None:
            data.threaded.AddReply(reply)
            data.replies.append(reply)
            print(f"✓ 已回覆 {address} 的【註解】：{reply}")
        else:
            content = f"{data.text}\n\n回覆：{reply}"
            data.legacy.Text(content)
            data.text = content
            print(f"✓ 已將回覆附加至 {address} 的舊版【附註】：{reply}")

    def _delete_comment(self, data: CommentData):
        """刪除註解及其回覆，並清除該字的紅、黃色檢視標記。"""
        address = _address(data.row, data.col)
        comment = data.threaded if data.threaded is not None else data.legacy
        if comment is None:
            print(f"{address} 沒有【註解】。")
            return
        comment.Delete()
        print(f"✓ 已刪除 {address} 的【註解】，此【檢視意見】已處理完。")

        cell = self.sheet.range((self.current_row, self.current_col))
        color = cell.color
        if isinstance(color, tuple) and len(color) >= 3:
            rgb = tuple(int(round(value)) for value in color[:3])
            if rgb in ((255, 107, 107), (255, 235, 156)):
                lower_text = _text(self.sheet.range((self.current_row + 1, self.current_col)).value)
                if self.sheet.name == PIAN_TIAU_SHEET_NAME and "⁻" in lower_text:
                    cell.color = a300.BIAN_TIAU_FILL_COLOR
                    print(f"✓ 已清除 {self.current_cell_address()} 的檢視底色，恢復變調灰底。")
                else:
                    cell.color = None
                    print(f"✓ 已清除 {self.current_cell_address()} 的檢視底色。")

    def reply_comment(self):
        data = self._find_comment()
        if data is not None:
            self._show_comment(data)
        with self._console_input():
            self._write_reply(data)


def _com_error_codes(error) -> set:
    codes = set()
    for arg in getattr(error, "args", ()):
        if isinstance(arg, int):
            codes.add(arg & 0xFFFFFFFF)
        elif isinstance(arg, tuple):
            for item in arg:
                if isinstance(item, int):
                    codes.add(item & 0xFFFFFFFF)
    return codes


def _review_style_operation(wb, operation):
    """活頁簿沒有人工標音樣式時略過；Excel 忙碌時稍候重試。"""
    for attempt in range(5):
        try:
            wb.api.Styles("人工標音儲存格")
        except Exception as e:
            codes = _com_error_codes(e)
            if 0x8002000B in codes:  # DISP_E_BADINDEX：工作簿未定義此樣式
                return
            if codes & {0x80010001, 0x8001010A} and attempt < 4:
                time.sleep(0.2)
                continue
            logging.warning(f"無法讀取【人工標音儲存格】樣式，跳過樣式操作：{e}")
            return
        operation(wb)
        return


_active_controller = None
_original_input = builtins.input


def _review_input(prompt="") -> str:
    """a301 所有功能共用的輸入處理，包含繼承的查字典及切換儲存格功能。"""
    controller = _active_controller
    prompt = str(prompt)
    for old in ("直接按 Enter 跳過", "直接按 Enter 返回導航", "直接按 Enter 取消"):
        prompt = prompt.replace(old, "Esc：取消，返回導航")
    if "Esc" not in prompt:
        print("  Esc：取消，返回導航")

    try:
        if sys.platform == "win32" and sys.stdin and sys.stdin.isatty():
            value = _read_console_line(prompt)
        else:
            value = _original_input(prompt)
    except KeyboardInterrupt:
        if controller is not None:
            controller.request_exit()
            raise _ExitProgram() from None
        raise

    if value == "\x1b" or not value.strip().lstrip("\ufeff"):
        return ""
    return value


class _ReviewOutput:
    """統一 a301 繼承功能顯示的取消提示。"""

    def __init__(self, original):
        self._original = original

    def __getattr__(self, name):
        return getattr(self._original, name)

    def write(self, text):
        controller = _active_controller
        if controller is not None and not controller.running:
            if text.strip() in ("返回導航模式", "✓ 已恢復導航模式"):
                return len(text)
        replacements = {
            "直接按 Enter 返回導航。": "Esc：取消，返回導航。",
            "按 Enter 確認輸入，直接按 Enter 則放棄輸入": "按 Enter 確認輸入；Esc：取消，返回導航",
            "✓ 已恢復導航模式": "✓ 已恢復導航模式\n可用 Ctrl+C 結束程式",
        }
        for old, new in replacements.items():
            text = text.replace(old, new)
        return self._original.write(text)


@contextmanager
def _review_environment(sheet_name: str | None = None):
    global _active_controller, _original_input, SHEET_NAME
    previous_review_sheet = SHEET_NAME
    if sheet_name:
        SHEET_NAME = sheet_name
    previous_stdout = sys.stdout
    sys.stdout = _ReviewOutput(previous_stdout)
    previous_input = builtins.input
    _original_input = previous_input
    _active_controller = None
    builtins.input = _review_input
    previous = (a300.SHEET_NAME, a300.NavigationController, getattr(a300, "keyboard", None))
    previous_restore = a300.restore_manual_annotation_style
    previous_hide = a300.hide_manual_annotation_style
    a300.SHEET_NAME = SHEET_NAME
    a300.NavigationController = ReviewController
    a300.restore_manual_annotation_style = lambda wb: _review_style_operation(wb, previous_restore)
    a300.hide_manual_annotation_style = lambda wb: _review_style_operation(wb, previous_hide)
    if a300.HAS_PYNPUT:
        a300.keyboard = _KeyboardProxy(previous[2])
    try:
        yield
    finally:
        SHEET_NAME = previous_review_sheet
        sys.stdout = previous_stdout
        builtins.input = previous_input
        _original_input = builtins.input
        _active_controller = None
        a300.SHEET_NAME, a300.NavigationController = previous[0], previous[1]
        a300.restore_manual_annotation_style = previous_restore
        a300.hide_manual_annotation_style = previous_hide
        if a300.HAS_PYNPUT:
            a300.keyboard = previous[2]


def read_review_sheet_with_input(wb, start_cell=None) -> int:
    """未安裝 pynput 時使用的輸入模式。"""
    if SHEET_NAME not in [sheet.name for sheet in wb.sheets]:
        print(f"錯誤：找不到工作表 '{SHEET_NAME}'")
        return a300.EXIT_CODE_NO_FILE
    sheet = wb.sheets[SHEET_NAME]
    sheet.activate()
    controller = ReviewController(wb, sheet)
    controller.load_selection_rule_records()
    row, col = a300.resolve_start_cell(start_cell, controller.total_lines)
    controller.move_to_cell(row, col, reset_timer=False)
    print("輸入模式：← / → / ↑ / ↓、pgup / pgdn、a、空白（輸入 space）、d、j、e、c、r、=、del、n、ctrl+n、ctrl+d、ctrl+a、tab、shift+tab、esc（取消）、ctrl+c（結束程式）")
    actions = {
        "←": "left", "<-": "left", "left": "left", "l": "left",
        "→": "right", "->": "right", "right": "right",
        "↑": "up", "up": "up", "↓": "down", "down": "down",
        "pgup": "page_up", "pgdn": "page_down",
        "a": "jump_to_cell", "ctrl+a": "jump_to_cell", "space": "query_and_replace_thok_im",
        "d": "query_san_hap_it_and_replace", "j": "query_and_assign_thok_im",
        "e": "manual_input", "c": "toggle_bian_tiau", "r": "toggle_red_box",
        "=": "fill_manual_mark", "del": "clear_manual_annotation",
        "n": "review_comment", "ctrl+n": "reply_comment", "ctrl+d": "delete_comment",
        "tab": "next_comment", "shift+tab": "previous_comment",
    }
    while controller.running:
        raw = _original_input(f"{controller.current_cell_address()} > ").strip().lower()
        if not raw:
            continue
        if raw == "ctrl+c":
            controller.request_exit()
            break
        if raw == "esc":
            controller.pending_action = "cancel"
            controller.process_pending_action()
            continue
        if raw not in actions:
            print(f"無效的輸入：{raw}")
            continue
        controller.pending_action = actions[raw]
        controller.process_pending_action()
        controller.check_and_skip_newline()
    return a300.EXIT_CODE_SUCCESS


def main(args) -> int:
    sheet_name = PIAN_TIAU_SHEET_NAME if getattr(args, "pian_tiau", False) else SHEET_NAME
    with _review_environment(sheet_name):
        print(f"復核工作表：《{sheet_name}》")
        if a300.HAS_PYNPUT:
            return a300.main(args)
        try:
            wb = xw.apps.active.books.active
            if not wb:
                print("無法取得 Excel 活頁簿")
                return a300.EXIT_CODE_NO_FILE
            return read_review_sheet_with_input(wb, start_cell=getattr(args, "start", None))
        except KeyboardInterrupt:
            print("\n使用者中斷程式。")
            return a300.EXIT_CODE_SUCCESS


if __name__ == "__main__":
    parser = argparse.ArgumentParser(
        description="復核《漢字注音【AI檢視】》工作表的檢視意見",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
使用範例：
python a301_復核檢視意見.py
python a301_復核檢視意見.py --start E5
python a301_復核檢視意見.py --start E5 --view
python a301_復核檢視意見.py --pian-tiau
        """,
    )
    parser.add_argument("--view", action="store_true", help="啟用瀏覽模式（隱藏人工標音文字顏色）")
    parser.add_argument("--pian-tiau", action="store_true", help="復核《漢字注音【AI標變調】》工作表（預設為《漢字注音【AI檢視】》）")
    parser.add_argument("--start", metavar="CELL", default=None, type=a300.argparse_start_cell, help="復核起始儲存格（例如 E5）。未指定時自 D5 開始。")
    exit_code = main(parser.parse_args())
    if exit_code != a300.EXIT_CODE_SUCCESS:
        print(f"程式異常終止，返回代碼：{exit_code}")
        sys.exit(exit_code)
