"""
mod_程式.py V0.2.22

本系統各功能之程式架構模版。
模版中包含程式配置類別 Program 及儲存格處理器類別 ExcelCell。

更新紀錄：
- v0.2.8 2026-02-15: 修正 ExcelCell 類別中 _cu_jin_kang_piau_im 方法，當成功取得【台語音標】與【漢字標音】後，更新【漢字注音】工作表的對應儲存格。
- v0.2.9 2026-02-17: 修正 _process_han_ji 方法，將 han_ji, row 和 col 參數移除，改為直接從 cell 物件中取得。
- v0.2.10 2026-02-26: 改善漢字查注音作業方法，避免當【聲母】資料為 None 時，導致後續由【台語音標】轉【漢字標音】的函式發生錯誤。
- v0.2.11 2026-02-27: 將原 a223 中的 _resolve_manual_annotation() 方法納入，以便未來參考其作法，令現有的 _process_jin_kang_piau_im() 方法，其程式碼可以更模組結構化，以便未來之維護。
- v0.2.12 2026-02-28: 函數除錯 _process_jin_kang_piau_im()，對【人工標音字庫】工作表更新紀錄時，為處理【人工標音】更新之情況，需先移除【人工標音字庫】中已有的紀錄（同【漢字】、所處【座標】）；
然後再新增紀錄，確保【人工標音字庫】工作表中，不會出現同【漢字】、所處【座標】的資料，發生重複且資料內容不一致之問題。
- v0.2.13 2026-03-18: 改善 _bo_thok_im() 方法，當【台語音標】或【漢字標音】為空值時，均屬標音異常，很可能起因於字典當無該漢字之讀音資料，或其它原因，故要求使用者重新輸入。
- v0.2.14 2026-03-21: 修正 end_col 的計算方式，原為 start_col + CHARS_PER_ROW，修正為 start_col + CHARS_PER_ROW - 1，以確保 end_col 為最後一個字的正確欄位。
- v0.2.16 2026-09-13: Program 初始化先保存作用儲存格；get_han_ji_cell_with_active_cell 優先使用 args.cell，避免讀取命名範圍後誤用第 1 列查字。
- v0.2.17 2026-09-13: 手動補入缺字讀音後，填【缺字表】台語音標並在【標音字庫】補入該座標紀錄。
- v0.2.18 2026-10-28: 空白鍵／E 鍵查字前，顯示【標音字庫】中同一漢字、同一台語音標所指向的【漢字注音】儲存格。
- v0.2.19 2026-10-29: 空白鍵手動補入缺字讀音時，【標音字庫】若無該座標，仍寫入【台語音標】與【漢字標音】，並補入字庫紀錄。
- v0.2.20 2026-10-31: 另存新檔若目標就是目前開啟的活頁簿，改為直接儲存，避免 Excel SaveAs 失敗。
- v0.2.21 2026-11-09: 相對的【OUTPUT_PATH】改接在專案根目錄下。活頁簿在專案根目錄時，不再存到上一層的 output 目錄。
- v0.2.22 2026-12-07: 讀取範圍名稱改走活頁簿範圍。同名的工作表區域名稱若指到已關閉的活頁簿，不再讓 Program 初始化失敗。
- v0.2.23 2026-12-27: 修正【人工標音】為【=】、且漢字尚未收入【人工標音字庫】時，改用【標音字庫】後未回傳【漢字標音】而中止的問題。
"""

# =========================================================================
# 載入程式所需套件/模組/函式庫
# =========================================================================
import logging
import os
import re
import sys
import types
from datetime import datetime
from pathlib import Path
from typing import Tuple

# 載入第三方套件
import xlwings as xw
from dotenv import load_dotenv

# =========================================================================
# 載入自訂模組/函式
# =========================================================================
from mod_ca_ji_tian import HanJiTian
from mod_database import DatabaseManager
from mod_excel_access import (
    convert_coord_list_str_to_tuples,
    convert_coord_str_to_excel_address,
    convert_row_col_to_excel_address,
    delete_sheet_by_name,
    excel_address_to_row_col,
    get_active_cell_address,
    get_current_directory_from_workbook,
    get_line_no_by_row,
    get_row_by_line_no,
    workbook_name,
)
from mod_logging import (  # 設定日誌
    init_logging,
    logging_exc_error,
    logging_exception,
    logging_process_step,
    logging_warning,
)
from mod_字庫 import JiKhooDict
from mod_帶調符音標 import kam_si_u_tiau_hu, tng_im_piau, tng_tiau_ho
from mod_標音 import (  # 台語音標轉台語音標; 漢字標音物件
    PiauIm,
    ca_ji_tng_piau_im,
    convert_tl_with_tiau_hu_to_tlpa,
    convert_tlpa_to_tl,
    format_han_ji_piau_im,
    is_han_ji,
    is_punctuation,
    split_hong_im_hu_ho,
    split_tai_gi_im_piau,
    tlpa_tng_han_ji_piau_im,
)

# =========================================================================
# 設置作業環境
# =========================================================================
# 啟用日誌
init_logging()
# 載入環境變數
load_dotenv()

# 預設檔案名稱從環境變數讀取
DB_HO_LOK_UE = os.getenv("DB_HO_LOK_UE", "Ho_Lok_Ue.db")
DB_KONG_UN = os.getenv("DB_KONG_UN", "Kong_Un.db")

# =========================================================================
# 常數定義
# =========================================================================
# 定義 Exit Code
EXIT_CODE_SUCCESS = 0  # 成功
EXIT_CODE_NO_FILE = 1  # 無法找到檔案
EXIT_CODE_INVALID_INPUT = 2  # 輸入錯誤
EXIT_CODE_SAVE_FAILURE = 3  # 儲存失敗
EXIT_CODE_PROCESS_FAILURE = 10  # 過程失敗
EXIT_CODE_UNKNOWN_ERROR = 99  # 未知錯誤


# =========================================================================
# 資料層類別：存放配置參數(configurations)
# =========================================================================
class Program:
    """處理配置資料類別"""

    def __init__(self, wb, args, hanji_piau_im_sheet_name: str = "漢字注音"):
        self.wb = wb
        self.args = args
        # 先記下呼叫當下的作用儲存格，避免後續讀取命名範圍時，Excel 選取位置被帶走
        self._remember_active_cell()
        # =========================================================================
        # 載入環境變數
        # =========================================================================
        load_dotenv()
        # 預設檔案名稱從環境變數讀取
        DB_HO_LOK_UE = os.getenv("DB_HO_LOK_UE", "Ho_Lok_Ue.db")
        DB_KONG_UN = os.getenv("DB_KONG_UN", "Kong_Un.db")
        # 初始化字典物件
        # self.db_path = 'Ho_Lok_Ue.db' if self.han_ji_khoo_name == '河洛話' else 'Khong_Un.db'
        self.han_ji_khoo_name = workbook_name(wb, "漢字庫").refers_to_range.value  # Table: 漢字庫
        self.db_path = DB_HO_LOK_UE if self.han_ji_khoo_name == "河洛話" else DB_KONG_UN
        self.db_name = Path(self.db_path).name
        # 【注意】活頁簿命名範圍【漢字庫】存放的是「字典名稱」（河洛話/廣韻），用以決定連接哪個資料庫；
        # 兩個資料庫中，存放漢字讀音的資料表，名稱皆固定為【漢字庫】，切勿誤用字典名稱當資料表名稱。
        # self.table_name = workbook_name(wb, "漢字庫").refers_to_range.value # 不要指定為【河洛話】
        self.table_name = "漢字庫"
        self.ji_tian = HanJiTian(self.db_name)
        self.piau_im = PiauIm(han_ji_khoo=self.han_ji_khoo_name)
        # 【漢字注音】工作表描述
        self.hanji_piau_im_sheet_name = getattr(self.args, "review_sheet_name", None) or hanji_piau_im_sheet_name
        self.TOTAL_LINES = int(workbook_name(wb, "每頁總列數").refers_to_range.value)
        self.ROWS_PER_LINE = 4
        self.line_start_row = 3  # 第一行【標音儲存格】所在 Excel 列號: 3
        self.line_end_row = self.line_start_row + (self.TOTAL_LINES * self.ROWS_PER_LINE)
        self.CHARS_PER_ROW = int(workbook_name(wb, "每列總字數").refers_to_range.value)
        self.start_col = 4
        self.end_col = self.start_col + self.CHARS_PER_ROW - 1
        self.han_ji_orgin_cell = "V3"  # 原始漢字儲存格位置
        # 每一行【漢字標音行】組成結構
        self.jin_kang_piau_im_row_offset = 0  # 人工標音儲存格
        self.tai_gi_im_piau_row_offset = 1  # 台語音標儲存格
        self.han_ji_row_offset = 2  # 漢字儲存格
        self.han_ji_piau_im_row_offset = 3  # 漢字標音儲存格
        # 漢字起始列號
        self.han_ji_start_row = self.line_start_row + self.han_ji_row_offset
        # 標音相關
        self.piau_im_huat = workbook_name(wb, "標音方法").refers_to_range.value
        self.ue_im_lui_piat = workbook_name(wb, "語音類型").refers_to_range.value  # 文讀音或白話音
        # =========================================================================
        # 網頁相關設定
        # =========================================================================
        self.title = workbook_name(wb, "TITLE").refers_to_range.value
        self.image_url = workbook_name(wb, "IMAGE_URL").refers_to_range.value
        self.web_page_format = workbook_name(wb, "網頁格式").refers_to_range.value
        self.han_ji_piau_im_format = workbook_name(wb, "標音方式").refers_to_range.value
        self.siong_pinn_piau_im = workbook_name(wb, "上邊標音").refers_to_range.value
        self.zian_pinn_piau_im = workbook_name(wb, "右邊標音").refers_to_range.value
        # =========================================================================
        # 程式初始化
        # =========================================================================
        # 取得專案根目錄。
        self.current_file_path = Path(__file__).resolve()
        self.project_root = self.current_file_path.parent
        # 取得程式名稱
        self.program_name = self.current_file_path.stem
        # 取得 Excel 檔案名稱（不含路徑及副檔名）
        self.excel_workbook_file_name = Path(wb.fullname).name
        self.excel_file_stem = Path(wb.fullname).stem
        # Excel 檔案儲存路徑
        self.output_path = workbook_name(wb, "OUTPUT_PATH").refers_to_range.value

    def _remember_active_cell(self) -> None:
        """
        在讀取活頁簿命名範圍之前，先保存目前作用儲存格位址。

        透過 xlwings 讀取 ``wb.names[...].refers_to_range`` 時，Excel 有時會
        把選取位置移到該命名範圍（常見於 env 工作表第 1 列）。後續若再依
        【作用儲存格】查字，就會誤判列號而失敗。
        """
        if self.args is None:
            self.args = types.SimpleNamespace()
        if getattr(self.args, "cell", None):
            return
        try:
            selection = self.wb.app.selection
            if selection is None:
                return
            address = selection.address.replace("$", "")
            row, _col = excel_address_to_row_col(address)
            # 命名範圍常落在第 1 列；這種位址不是漢字儲存格，不可當成查字座標
            if row >= 3:
                self.args.cell = address
        except Exception:
            pass

    def connect_db(self):
        """建立持續性資料庫連線"""
        if self.ji_tian:
            self.ji_tian.connect()

    def disconnect_db(self):
        """關閉持續性資料庫連線"""
        if self.ji_tian:
            self.ji_tian.disconnect()

    def __enter__(self):
        """Context Manager 進入點：建立資料庫連線"""
        self.connect_db()
        return self

    def __exit__(self, exc_type, exc_val, exc_tb):
        """Context Manager 離開點：關閉資料庫連線"""
        self.disconnect_db()

    @staticmethod
    def msg_program_start(program_name: str, project_root: str) -> None:
        """顯取示得程式開始訊息"""
        logging_process_step(f"《========== 程式開始執行：{program_name} ==========》")
        logging_process_step(f"專案根目錄為: {project_root}")

    @staticmethod
    def msg_program_end(program_name: str) -> None:
        """顯示程式結束訊息"""
        logging_process_step(f"《========== 程式終止執行：{program_name} ==========》")

    @staticmethod
    def save_workbook(wb) -> bool:
        """儲存活頁簿"""
        try:
            wb.save()
            file_path = wb.fullname
            logging_process_step(f"儲存檔案至路徑：{file_path}")
        except Exception as e:
            logging_exc_error(msg="儲存檔案異常！", error=e)
            return False
        return True

    @staticmethod
    def get_current_dir_from_wb(wb) -> str:
        """取得活頁簿所在目錄"""
        try:
            current_dir = get_current_directory_from_workbook(wb)
            return current_dir
        except Exception as e:
            logging_exception("取得活頁簿所在目錄時發生錯誤", e)
            return None

    @staticmethod
    def ensure_xlsx_extension(file_name):
        """ ""
        自動補上 Excel 檔案的副檔名 .xlsx (單個檔案處理)
        """
        return file_name if file_name.lower().endswith(".xlsx") else file_name + ".xlsx"

    @staticmethod
    def get_file_stem_from_env_wb(wb) -> str:
        """從 env 工作表取得【Excel檔案名稱】（不含路徑及副檔名）"""
        try:
            title = workbook_name(wb, "TITLE").refers_to_range.value
            piau_im_huat = workbook_name(wb, "標音方法").refers_to_range.value
            ue_im_lui_piat = workbook_name(wb, "語音類型").refers_to_range.value
            im_piat = ue_im_lui_piat[:2]  # 取 hue_im_lui_piat 前兩個字元

            # 主檔名格式
            file_stem = f"【河洛{im_piat}注音-{piau_im_huat}】《{title}》"
            return file_stem

        except Exception as e:
            logging_exception("欲從 env 工作表，建構 Excel 檔案新名稱時發生錯誤", e)
            return None

    @staticmethod
    def generate_new_excel_file_name(wb) -> str:
        """產生新的 Excel 檔案名稱"""
        # 自 env 工作表取得檔案名稱
        try:
            new_file_stem = Program.get_file_stem_from_env_wb(wb)
            new_file_name = f"{new_file_stem}.xlsx"
            # 將 Excel 檔案名稱寫回 env 工作表
            workbook_name(wb, "FILE_NAME").refers_to_range.value = f"{new_file_name}"
            return new_file_name
        except Exception as error:
            logging_exception("生成【新活頁簿檔名】，發生錯誤", error=error)
            return None

    @staticmethod
    def _normalize_workbook_path(file_path: str) -> str:
        """將活頁簿路徑正規化，供 Windows 路徑比對。"""
        if not file_path:
            return ""
        return os.path.normcase(os.path.abspath(os.path.normpath(str(file_path))))

    @staticmethod
    def _is_same_workbook_path(left: str, right: str) -> bool:
        """兩個路徑是否指向同一個活頁簿檔。"""
        if not left or not right:
            return False
        if Program._normalize_workbook_path(left) == Program._normalize_workbook_path(right):
            return True
        try:
            return os.path.samefile(left, right)
        except OSError:
            return False

    @staticmethod
    def _other_open_book(wb, file_path: str):
        """若同一個 Excel 已開啟目標檔、且不是目前這本，回傳該活頁簿。"""
        if not file_path:
            return None
        try:
            books = wb.app.books
        except Exception:
            return None
        for book in books:
            if book == wb:
                continue
            try:
                fullname = book.fullname or ""
            except Exception:
                continue
            if Program._is_same_workbook_path(fullname, file_path):
                return book
        return None

    @staticmethod
    def save_workbook_as_new_file(wb, new_file_path: str = None) -> bool:
        """將活頁簿另存新檔。

        若目標路徑就是目前開啟的活頁簿，Excel 的 SaveAs 會失敗
        （錯誤：Class Workbook 的 SaveAs 方法失敗）。此時改為直接儲存。
        """
        try:
            # 檢查與設定儲存時，使用之【路徑】（目錄與檔名）
            if not new_file_path:
                new_excel_file_name = Program.generate_new_excel_file_name(wb)
                if not new_excel_file_name:
                    logging_exc_error(msg="無法產生新活頁簿檔名，未儲存檔案", error=None)
                    return False

                current_dir = Program.get_current_dir_from_wb(wb)
                if not current_dir:
                    logging_exc_error(msg="無法取得活頁簿所在目錄，未儲存檔案", error=None)
                    return False
                # 【OUTPUT_PATH】若是相對路徑，接在專案根目錄下。
                # 不可再用活頁簿目錄的上一層：範本 Template.xlsx 就在專案根目錄，
                # 再往上會存成 C:\Users\AlanJui\work\output7，而不是專案裡的 output7。
                project_root = Path(__file__).resolve().parent
                output_dir = str(workbook_name(wb, "OUTPUT_PATH").refers_to_range.value or "").strip()
                output_path = Path(output_dir)
                if output_path.is_absolute():
                    new_dir_path = output_path
                else:
                    new_dir_path = project_root / output_dir
                new_dir_path.mkdir(parents=True, exist_ok=True)
                new_file_path = str(new_dir_path / new_excel_file_name)

            logging_process_step(f"準備儲存活頁簿：{new_file_path}")
            current_fullname = ""
            try:
                current_fullname = wb.fullname or ""
            except Exception:
                current_fullname = ""

            if Program._is_same_workbook_path(current_fullname, new_file_path):
                wb.save()
                logging_process_step(
                    f"目標與目前開啟的活頁簿相同，已直接儲存：{current_fullname}"
                )
                return True

            wb.save(new_file_path)
            logging_process_step(f"已將活頁簿另存為新檔：{new_file_path}")
            return True
        except Exception as e:
            current_fullname = ""
            try:
                current_fullname = wb.fullname or ""
            except Exception:
                current_fullname = ""
            if new_file_path and Program._is_same_workbook_path(current_fullname, new_file_path):
                try:
                    wb.save()
                    logging_process_step(
                        f"另存新檔失敗，已改為直接儲存目前活頁簿：{current_fullname}"
                    )
                    return True
                except Exception as save_error:
                    logging_exception("直接儲存目前活頁簿時發生錯誤", save_error)
                    return False
            if new_file_path and Program._other_open_book(wb, new_file_path):
                logging_exception(
                    f"儲存活頁簿為新檔時發生錯誤：{new_file_path}。"
                    "此檔已在 Excel 開啟，請先關閉該活頁簿後再執行。",
                    e,
                )
            else:
                logging_exception(f"儲存活頁簿為新檔時發生錯誤：{new_file_path}", e)
            return False

    @staticmethod
    def generate_new_html_file_stem(wb) -> str:
        """從 env 工作表取得【網頁檔案名稱】（不含路徑及副檔名）"""
        try:
            # 生成輸出檔案名稱
            # 語音類型：ue_im_lui_piat
            # 標音方法：piau_im_huat
            # 網頁格式：web_page_format
            # 檟音方式：piau_im_format
            # 上邊標音：siong_pinn_piau_im
            # 右邊標音：zian_pinn_piau_im
            # 漢字標音格式：han_ji_piau_im_format

            title = workbook_name(wb, "TITLE").refers_to_range.value
            ue_im_lui_piat = workbook_name(wb, "語音類型").refers_to_range.value
            siong_pinn_piau_im = workbook_name(wb, "上邊標音").refers_to_range.value
            zian_pinn_piau_im = workbook_name(wb, "右邊標音").refers_to_range.value

            piau_im_huat = workbook_name(wb, "標音方法").refers_to_range.value
            piau_im_format = workbook_name(wb, "標音方式").refers_to_range.value
            if piau_im_format == "無預設":
                han_ji_piau_im_format = piau_im_huat
            elif piau_im_format == "上":
                han_ji_piau_im_format = siong_pinn_piau_im
            elif piau_im_format == "右":
                han_ji_piau_im_format = zian_pinn_piau_im
            else:
                han_ji_piau_im_format = f"{siong_pinn_piau_im}＋{zian_pinn_piau_im}"

            file_stem = f"《{title}》【{ue_im_lui_piat}】{han_ji_piau_im_format}"
            return file_stem

        except Exception as e:
            logging_exception("欲從 env 工作表，建構 Excel 檔案新名稱時發生錯誤", e)
            return None

    def get_image_url(self) -> str:
        """取得完整圖片 URL"""
        image_url = self.image_url.strip()
        if image_url.lower().startswith(("http://", "https://")):
            full_image_url = image_url
        else:
            full_image_url = f"https://alanjui.github.io/Piau-Im/assets/images/{image_url}"
        return full_image_url


# =========================================================================
# 作業層類別：處理儲存格存放內容
# =========================================================================
class ExcelCell:
    """儲存格處理器"""

    def __init__(
        self,
        program: Program,
        new_jin_kang_piau_im_ji_khoo_sheet: bool = False,
        new_piau_im_ji_khoo_sheet: bool = False,
        new_khuat_ji_piau_sheet: bool = False,
    ):
        self.program = program
        # 初始化資料庫管理器
        self.db_manager = DatabaseManager()
        self.db_manager.connect(program.db_name)
        # ---------------------------------------------------------------------------
        # 初始化標音字庫
        # ---------------------------------------------------------------------------
        # 人工標音字庫
        self.jin_kang_piau_im_ji_khoo_dict: JiKhooDict = self._initialize_ji_khoo(
            sheet_name="人工標音字庫",
            new_sheet=new_jin_kang_piau_im_ji_khoo_sheet,
        )
        # 標音字庫
        self.piau_im_ji_khoo_dict: JiKhooDict = self._initialize_ji_khoo(
            sheet_name="標音字庫",
            new_sheet=new_piau_im_ji_khoo_sheet,
        )
        # 缺字表
        self.khuat_ji_piau_ji_khoo_dict: JiKhooDict = self._initialize_ji_khoo(
            sheet_name="缺字表",
            new_sheet=new_khuat_ji_piau_sheet,
        )

    def _show_separtor_line(self, msg: str):
        print("\n")
        print("=" * 80)
        print(msg)

    def _show_msg(self, row: int, col: int, msg: str):
        """顯示處理訊息"""
        # 顯示處理進度
        print("-" * 80)
        col_name = xw.utils.col_name(col)
        print(f"【{col_name}{row}】({row}, {col}) = {msg}")

    def _show_same_reading_in_piau_im_ji_khoo(self, han_ji: str, tai_gi_im_piau) -> None:
        """顯示【標音字庫】裡，與作用儲存格相同漢字、相同台語音標的座標清單。

        空白鍵會一次改掉這份清單裡的全部儲存格；若只要改目前這一格，應改按 E 鍵。
        """
        sheet_name = "標音字庫"
        im_piau = tai_gi_im_piau if isinstance(tai_gi_im_piau, str) else ""
        im_piau = im_piau.strip()
        if not im_piau or im_piau == "N/A":
            print(f"📌 【{sheet_name}】工作表尚無【{han_ji}】的台語音標可對照。")
            return

        try:
            ji_khoo = self.piau_im_ji_khoo_dict
            row_no = ji_khoo.get_row_by_han_ji_and_tai_gi_im_piau(han_ji, im_piau)
            coords = ji_khoo.get_coordinates_by_han_ji_and_tai_gi_im_piau(han_ji, im_piau) or []
        except Exception as e:
            logging.warning(f"查詢【{sheet_name}】【{han_ji}】／{im_piau} 失敗：{e}")
            print(f"📌 【{sheet_name}】工作表查詢【{han_ji}】／{im_piau} 失敗。")
            return

        addresses = []
        for coord in coords:
            if not coord or len(coord) < 2:
                continue
            row, col = int(coord[0]), int(coord[1])
            addresses.append(f"{xw.utils.col_name(col)}{row}")

        if row_no == -1 or not addresses:
            print(f"📌 【{sheet_name}】工作表尚無【{han_ji}】／{im_piau} 的紀錄。")
            return

        cell_addr = f"A{row_no}"
        joined = ", ".join(addresses)
        print(f"📌 【{sheet_name}】工作表 {cell_addr} 儲存格有 {len(addresses)} 筆紀錄，指向【漢字注音】工作表！")
        print(f"    {cell_addr} ==> [{joined}]")

    def _get_title_from_sheet(self, sheet) -> str:
        """
        從工作表中取得文章標題

        Args:
            sheet: Excel 工作表物件

        Returns:
            文章標題字串
        """
        wb = self.program.wb
        sheet = wb.sheets[self.program.han_ji_piau_im_sheet_name] if sheet is None else sheet
        title_chars = ""
        row, col = 5, 4

        if sheet.range((row, col)).value == "《":
            while True:
                cell_val = sheet.range((row, col)).value
                if cell_val is None:
                    break
                title_chars += cell_val
                if cell_val == "》":
                    break
                col += 1
                if col > 18:  # 超出一列最大值（R欄=18），換行至下一列
                    row += 1
                    col = 4

        return title_chars

    def get_active_cell_from_sheet(self, sheet) -> Tuple[xw.main.Range, int, int]:
        """自工作表取得作用儲存格"""
        program = self.program

        # 自【作用儲存格】取得【Excel 儲存格座標】(列,欄) 座標
        active_cell = sheet.api.Application.ActiveCell
        if active_cell:
            # 顯示【作用儲存格】位置
            active_row = active_cell.Row
            active_col = active_cell.Column
            active_col_name = xw.utils.col_name(active_col)
            print(f"作用儲存格：{active_col_name}{active_row}（{active_cell.Row}, {active_cell.Column}）")

            # 調整 row 值至【漢字】列（每 4 列為一組，漢字在第 3 列：5, 9, 13, ... ）
            line_start_row = 3  # 第一行【標音儲存格】所在 Excel 列號: 3
            line_no = ((active_row - line_start_row + 1) // program.ROWS_PER_LINE) + 1
            row = (line_no * program.ROWS_PER_LINE) + self.program.han_ji_row_offset - 1
            col = active_cell.Column
            cell = sheet.range((row, col))
            return cell, row, col
        else:
            print("無作用儲存格，請先選取一個儲存格後再執行本程式！")
            return None, None, None

    def get_han_ji_cell_with_active_cell(self):
        # 取得【漢字標音】工作表的【作用儲存格】(Excel 儲存格位址)
        source_sheet_name = self.program.hanji_piau_im_sheet_name
        source_sheet = self.program.wb.sheets[source_sheet_name]
        source_sheet.activate()
        active_cell_address = self._resolve_han_ji_cell_address()
        # 將 Excel 儲存格地址轉換為【座標】的列號與欄號
        row, col = excel_address_to_row_col(active_cell_address)
        current_line_no = get_line_no_by_row(current_row_no=row)  # 計算行號
        jin_kang_piau_im_row, tai_gi_im_piau_row, han_ji_row, han_ji_piau_im_row = get_row_by_line_no(current_line_no)
        han_ji_cell = source_sheet.range((han_ji_row, col))

        return han_ji_cell

    def _resolve_han_ji_cell_address(self) -> str:
        """
        解析【漢字】儲存格位址，優先使用呼叫端指定的 cell，
        避免另開 COM 連線讀到錯誤的作用儲存格。
        """
        args = getattr(self.program, "args", None)
        cell_address = getattr(args, "cell", None) if args is not None else None
        if cell_address:
            return str(cell_address).replace("$", "")

        try:
            selection = self.program.wb.app.selection
            if selection is not None:
                return selection.address.replace("$", "")
        except Exception:
            pass

        cell_address = get_active_cell_address()
        if cell_address:
            return cell_address

        raise ValueError("無法取得作用儲存格，請先選取【漢字注音】工作表中的漢字儲存格。")

    def get_han_ji_cell(self, sheet) -> Tuple[xw.main.Range, int, int]:
        """取得【漢字】儲存格，避兔使用者選取到非【漢字】儲存格，導致後續處理發生錯誤"""
        active_cell, row, col = self.get_active_cell_from_sheet(sheet)
        if active_cell is None:
            return None, None, None
        # 檢查作用儲存格是否在【漢字】列
        sheet.range((row, col)).select()  # 選取作用儲存格所在列
        sheet.activate()  # 激活工作表

        return active_cell, row, col

    def convert_tai_gi_im_piau_to_han_ji_piau_im(self, tai_gi_im_piau: str) -> str:
        """依指定之【標音方法】，將【台語音標】轉換成其所需之【漢字標音】"""
        han_ji_piau_im = tlpa_tng_han_ji_piau_im(
            piau_im=self.program.piau_im,
            piau_im_huat=self.program.piau_im_huat,
            tai_gi_im_piau=tai_gi_im_piau,
        )
        return han_ji_piau_im

    def _cu_jin_kang_piau_im(
        self,
        jin_kang_piau_im: str,
        piau_im: PiauIm,
        piau_im_huat: str,
    ) -> Tuple[str, str]:
        """
        取人工標音【台語音標】
        """

        tai_gi_im_piau = ""
        han_ji_piau_im = ""

        # 清除使用者輸入前後的空白，避免後續拆解時產生「空白聲母」導致注音前多一格空白
        jin_kang_piau_im = (jin_kang_piau_im or "").strip()

        if "〔" in jin_kang_piau_im and "〕" in jin_kang_piau_im:  # 〔台語音標/台羅拼音〕
            # 將人工輸入的〔台語音標〕轉換成【方音符號】
            im_piau = jin_kang_piau_im.split("〔")[1].split("〕")[0].strip()
            tai_gi_im_piau = convert_tl_with_tiau_hu_to_tlpa(im_piau)
            # 依使用者指定之【標音方法】，將【台語音標】轉換成其所需之【漢字標音】
            han_ji_piau_im = tlpa_tng_han_ji_piau_im(
                piau_im=piau_im,
                piau_im_huat=piau_im_huat,
                tai_gi_im_piau=tai_gi_im_piau,
            )
        elif "【" in jin_kang_piau_im and "】" in jin_kang_piau_im:  # 【方音符號/注音符號】
            # 將人工輸入的【方音符號】轉換成【台語音標】
            han_ji_piau_im = jin_kang_piau_im.split("【")[1].split("】")[0].strip()
            siann, un, tiau = split_hong_im_hu_ho(han_ji_piau_im)
            # 依使用者指定之【標音方法】，將【台語音標】轉換成其所需之【漢字標音】
            tai_gi_im_piau = piau_im.hong_im_tng_tai_gi_im_piau(siann=siann, un=un, tiau=tiau)["台語音標"]
        else:  # 直接輸入【人工標音】
            # 查檢輸入的【人工標音】是否為帶【調號】的【台語音標】或【台羅拼音】
            if kam_si_u_tiau_hu(jin_kang_piau_im):
                # 將帶【聲調符號】的【人工標音】，轉換為帶【調號】的【台語音標】
                tai_gi_im_piau = convert_tl_with_tiau_hu_to_tlpa(jin_kang_piau_im)
            else:
                tai_gi_im_piau = jin_kang_piau_im
            # 依指定之【標音方法】，將【台語音標】轉換成其所需之【漢字標音】
            han_ji_piau_im = tlpa_tng_han_ji_piau_im(
                piau_im=piau_im,
                piau_im_huat=piau_im_huat,
                tai_gi_im_piau=tai_gi_im_piau,
            )

        return tai_gi_im_piau, han_ji_piau_im

    def _jin_kang_piau_im_bue_iong_kue(self, cell) -> Tuple[str, str]:
        """人工標音未用過

        在【人工標音字庫】工作表，查找【漢字】的【台語音標】
        若找不到：視作【使用者認知錯誤】，該【漢字】未曾以【人工標音】校正過。
        漢字未曾以【人工標音】校正過，則自【標音字庫】工作表，嚐試查找【台語音標】
        漢字在【標音字庫】工作表，若是也找不到，則記錄在【缺字表】工作表中。
        """

        han_ji = cell.offset(0, 0).value  # 漢字儲存格的值
        # cell.offset(-2, 0).value = ""  # 清空【人工標音】欄【=】
        jin_kang_piau_im = cell.offset(-2, 0).value  # 人工標音儲存格的值
        row = cell.row
        col = cell.column

        # 無法依【漢字】在【人工標音字庫】找到對映的【台語音標】，則自【標音字庫】工作表查找
        tai_gi_im_piau = self.piau_im_ji_khoo_dict.get_tai_gi_im_piau_by_han_ji(han_ji=han_ji)
        if not tai_gi_im_piau:  # 在【標音字庫】亦找不到對映的【台語音標】
            # 找不到對映的【台語音標】，在【缺字表】記錄此【漢字】
            self.program.khuat_ji_piau_ji_khoo_dict.add_entry(
                han_ji=han_ji,
                tai_gi_im_piau="N/A",
                hau_ziann_im_piau="N/A",
                coordinate=(row, col),
            )
            print(f"⚠️ 【人工標音字庫】找不到：漢字：【{han_ji}】，座標：（{row}, {col}）")
            print(f"⚠️ 【標音字庫】亦找不到：漢字：【{han_ji}】，座標：（{row}, {col}）")
            print(f"⚠️ 【缺字表】新增紀錄：漢字：【{han_ji}】，座標：（{row}, {col}）")
            return "", ""
        else:  # 在【標音字庫】找到對映的【台語音標】
            # 將【台語音標】依指定之【標音方法】，轉換成【漢字標音】
            han_ji_piau_im = tlpa_tng_han_ji_piau_im(
                piau_im=self.program.piau_im,
                piau_im_huat=self.program.piau_im_huat,
                tai_gi_im_piau=tai_gi_im_piau,
            )
            # 記錄到標音字庫
            self.piau_im_ji_khoo_dict.add_or_update_entry(
                han_ji=han_ji,
                tai_gi_im_piau=tai_gi_im_piau,
                hau_ziann_im_piau="N/A",
                coordinates=(row, col),
            )
            row_no_piau_im_ji_khoo = self.piau_im_ji_khoo_dict.get_row_by_han_ji_and_coordinate(
                han_ji=han_ji,
                coordinate=(row, col),
            )
            # 更新【漢字注音】工作表的【台語音標】與【漢字標音】
            if tai_gi_im_piau and han_ji_piau_im:
                cell.offset(-2, 0).value = ""  # 清除【人工標音】儲存格的【=】
                cell.offset(-1, 0).value = tai_gi_im_piau  # 更新【台語音標】儲存格
                cell.offset(1, 0).value = han_ji_piau_im  # 更新【漢字標音】儲存格
            # 顯示處理訊息
            excel_addr = convert_row_col_to_excel_address(row, col)
            target = f"{excel_addr}（{row}, {col}）：{han_ji}【{tai_gi_im_piau}】，【人工標音】：{jin_kang_piau_im}"
            print(f"在【人工標音字庫】找不到漢字【{han_ji}】，改用【標音字庫】（A{row_no_piau_im_ji_khoo}）的【台語音標】替代。")
            print(f"==>【漢字注音】工作表：{target}。")
            return tai_gi_im_piau, han_ji_piau_im

    def in_iong_jin_kang_piau_im_ji_khoo(
        self,
        han_ji: str,
        jin_kang_piau_im: str,
        cell: xw.main.Range,
        row: int,
        col: int,
    ) -> tuple[str, str]:
        """
        引用【人工標音字庫】中已有之【漢字】的【台語音標】

        【人工標音】欄輸入【=】，表使用者欲引用【人工標音字庫】中已有之【漢字】的【台語音標】。
        但需查檢是否使用者犯有【認知錯誤】之問題：漢字尚未曾以【人工標音】校正過。
        若使用者犯【認知錯誤】問題，改自【標音字庫】工作表，嚐試查找【台語音標】。

        """

        # 暫存【作用儲存格】的【台語音標】==》【原台語音標】
        org_tai_gi_im_piau = cell.offset(-1, 0).value

        # =========================================================================================================
        # 查檢及確認【引用人工標音】作業確實可行
        # =========================================================================================================
        tai_gi_im_piau = self.jin_kang_piau_im_ji_khoo_dict.get_tai_gi_im_piau_by_han_ji(han_ji=han_ji)
        han_ji_piau_im = ""
        if not tai_gi_im_piau:  # 在【人工標音字庫】找不到對映的【台語音標】
            # 漢字未曾以【人工標音】校正過，改自【標音字庫】查找並回傳其標音
            tai_gi_im_piau, han_ji_piau_im = self._jin_kang_piau_im_bue_iong_kue(cell=cell)
        else:  # 在【人工標音字庫】找到對映的【台語音標】
            # 依指定之【標音方法】，將【台語音標】轉換成【漢字標音】
            han_ji_piau_im = tlpa_tng_han_ji_piau_im(
                piau_im=self.program.piau_im,
                piau_im_huat=self.program.piau_im_huat,
                tai_gi_im_piau=tai_gi_im_piau,
            )
            # 依據【人工標音字庫】的資料紀錄，更新【漢字注音】工作表的【台語音標】與【漢字標音】
            if tai_gi_im_piau and han_ji_piau_im:
                cell.offset(-2, 0).value = "="  # 設定【人工標音】儲存格為【=】：表取自【人工標音字庫】
                cell.offset(-1, 0).value = tai_gi_im_piau  # 更新【台語音標】儲存格
                cell.offset(1, 0).value = han_ji_piau_im  # 更新【漢字標音】儲存格
            # 因【漢字注音】工作表，【作用儲存格】的【人工標音】為：【=】，表【漢字】之【台語音標】取自【人工標音字庫】；
            # 故【標音字庫】工作表對映【漢字】的紀錄，需將原【座標】資料移除
            self.piau_im_ji_khoo_dict.remove_coordinate_by_han_ji_and_coordinate(han_ji=han_ji, coordinate=(row, col))
            # 在【人工標音字庫】工作表，記錄【漢字注音】工作表對映之【漢字】及【座標】
            self.jin_kang_piau_im_ji_khoo_dict.add_or_update_entry(
                han_ji=han_ji,
                tai_gi_im_piau=tai_gi_im_piau,
                hau_ziann_im_piau="N/A",
                coordinates=(row, col),
            )

            # 顯示【人工標音字庫】及【標音字庫】變更後之處理訊息
            self.show_msg_in_iong_jin_kang_piau_im(
                han_ji=han_ji,
                jin_kang_piau_im=jin_kang_piau_im,
                tai_gi_im_piau=tai_gi_im_piau,
                org_tai_gi_im_piau=org_tai_gi_im_piau,
                row=row,
                col=col,
            )

        return tai_gi_im_piau, han_ji_piau_im

    def in_iong_piau_im_ji_khoo(
        self,
        han_ji: str,
        jin_kang_piau_im: str,
        cell: xw.main.Range,
        row: int,
        col: int,
    ) -> Tuple[str, str]:
        """
        已用【人工標音】，手動更改【漢字】之【台語音標】的儲存格，可再改回【自動標音】。
        即：【漢字】的標音，套用【標音字庫】中已有的【台語音標】，並據此轉換所需之【漢字標音】；

        但需查檢是否使用者犯有【認知錯誤】之問題：漢字尚未曾以【人工標音】校正過。
        但若【標音字庫】己找不到對映之【漢字】，則重新自【個人字典】查詢【台語音標】和轉換【漢字標音】。
        """

        # 在【人工標音字庫】工作表，查找與【漢字】對映之紀錄，取其【列號】（row_no），以確認是否有紀錄

        # 暫存【作用儲存格】之【漢字】的【原台語音標】
        org_tai_gi_im_piau = cell.offset(-1, 0).value

        # 以【漢字】及【座標】，在【人工標音字庫】工作表查找對映之紀錄，取其【列號】（row_no）
        row_no = self.jin_kang_piau_im_ji_khoo_dict.get_row_by_han_ji_and_coordinate(han_ji=han_ji, coordinate=(row, col))
        if row_no != -1:  # 在【人工標音字庫】工作表找到【漢字】對映之紀錄
            # 自【人工標音字庫】移除目前處理的座標
            self.jin_kang_piau_im_ji_khoo_dict.remove_coordinate_by_han_ji_and_coordinate(han_ji=han_ji, coordinate=(row, col))
            self.jin_kang_piau_im_ji_khoo_dict.save_to_sheet(
                wb=self.program.wb,
                sheet_name=self.jin_kang_piau_im_ji_khoo_dict.name,
            )

        # 依【標音字庫】工作表，取得對應的【台語音標】和【漢字標音】
        han_ji_piau_im = ""
        row_no_piau_im_ji_khoo = None

        # 依據【漢字】及【座標】，在【標音字庫】工作表查找對映之【台語音標】
        tai_gi_im_piau = self.piau_im_ji_khoo_dict.get_tai_gi_im_piau_by_han_ji_and_coordinate(han_ji=han_ji, coordinate=(row, col))
        if not tai_gi_im_piau:  # 在【標音字庫】工作表找不到對應的【台語音標】，則自【個人字典】查詢
            # 自【個人字典】查詢【台語音標】
            results = self.program.ji_tian.han_ji_ca_piau_im(
                han_ji=han_ji,
                ue_im_lui_piat=self.program.ue_im_lui_piat,
            )
            # 依查詢結果之第一筆紀錄，取得【台語音標】
            tai_gi_im_piau = results[0]["台語音標"]
            if tai_gi_im_piau:  # 在【個人字典】找到【台語音標】
                # 依【標音方法】，將【台語音標】轉換成【漢字標音】
                han_ji_piau_im = tlpa_tng_han_ji_piau_im(
                    piau_im=self.program.piau_im,
                    piau_im_huat=self.program.piau_im_huat,
                    tai_gi_im_piau=tai_gi_im_piau,
                )
                # 在【標音字庫】新增一筆紀錄
                self.piau_im_ji_khoo_dict.add_or_update_entry(
                    han_ji=han_ji,
                    tai_gi_im_piau=tai_gi_im_piau,
                    hau_ziann_im_piau="N/A",
                    coordinates=(row, col),
                )
                row_no = self.piau_im_ji_khoo_dict.get_row_by_han_ji_and_coordinate(han_ji=han_ji, coordinate=(row, col))
                self.piau_im_ji_khoo_dict.save_to_sheet(
                    wb=self.program.wb,
                    sheet_name=self.piau_im_ji_khoo_dict.name,
                )
        else:  # 在【標音字庫】工作表找到對應的【台語音標】
            # 依【標音方法】，將【台語音標】轉換成【漢字標音】
            han_ji_piau_im = tlpa_tng_han_ji_piau_im(
                piau_im=self.program.piau_im,
                piau_im_huat=self.program.piau_im_huat,
                tai_gi_im_piau=tai_gi_im_piau,
            )
            # 在【標音字庫】新增一筆紀錄
            self.piau_im_ji_khoo_dict.add_or_update_entry(
                han_ji=han_ji,
                tai_gi_im_piau=tai_gi_im_piau,
                hau_ziann_im_piau="N/A",
                coordinates=(row, col),
            )
            self.piau_im_ji_khoo_dict.save_to_sheet(
                wb=self.program.wb,
                sheet_name=self.piau_im_ji_khoo_dict.name,
            )

        # 更新【漢字注音】工作表的【台語音標】與【漢字標音】
        if tai_gi_im_piau and han_ji_piau_im:
            cell.offset(-2, 0).value = ""  # 設定【人工標音】儲存格為【=】：表取自【人工標音字庫】
            cell.offset(-1, 0).value = tai_gi_im_piau  # 更新【台語音標】儲存格
            cell.offset(1, 0).value = han_ji_piau_im  # 更新【漢字標音】儲存格

        # 顯示處理訊息
        excel_addr = convert_row_col_to_excel_address(row, col)
        print(f"處理【漢字注音】工作表 {excel_addr}（{row} ,{col}）之漢字：【{han_ji}】的人工標音...")

        # 顯示處理訊息
        excel_addr = convert_row_col_to_excel_address(row, col)
        source_msg = f"【漢字注音】工作表作用儲存格： {excel_addr}（{row} ,{col}）漢字：{han_ji}【{org_tai_gi_im_piau}】，人工標音：【{jin_kang_piau_im}】"
        print(f"{source_msg} ...")

        # 取得新增紀錄在【標音字庫】工作表之【列號】（row_no）
        row_no_piau_im_ji_khoo = self.piau_im_ji_khoo_dict.get_row_by_han_ji_and_coordinate(han_ji=han_ji, coordinate=(row, col))
        # 檢查是否成功取得列號
        if row_no_piau_im_ji_khoo:
            result = self.piau_im_ji_khoo_dict.get_entry_by_row_no(row_no=row_no_piau_im_ji_khoo)
            if result:
                _, entry = result
                coordinate_list = entry.get("coordinates", [])
                coordinate_str = "; ".join([f"({r}, {c})" for r, c in coordinate_list]) if coordinate_list else "無"
            else:
                coordinate_str = "無"
        else:
            coordinate_str = "無"
        target_msg = f"在【標音字庫】工作表 A{row_no_piau_im_ji_khoo} 新增一筆紀錄......"
        target_msg2 = f"==> 漢字：【{han_ji}】，台語音標：【{tai_gi_im_piau}】，座標：（{row}, {col}）-->【{coordinate_str}】"
        print(f"{target_msg}")
        print(f"{target_msg2}")

        return tai_gi_im_piau, han_ji_piau_im

    def show_msg_in_iong_jin_kang_piau_im(
        self,
        han_ji: str,
        jin_kang_piau_im: str,
        tai_gi_im_piau: str,
        org_tai_gi_im_piau: str,
        row: int,
        col: int,
    ):
        """顯示人工標音處理訊息"""
        excel_addr = convert_row_col_to_excel_address(row, col)
        print(f"處理【漢字注音】工作表 {excel_addr}（{row} ,{col}）之漢字：【{han_ji}】的人工標音...")
        # 顯示處理訊息
        coordinate_str = None
        excel_addr = convert_row_col_to_excel_address(row, col)
        source_msg = f"【漢字注音】工作表作用儲存格： {excel_addr}（{row} ,{col}）漢字：{han_ji}【{org_tai_gi_im_piau}】，人工標音：【{jin_kang_piau_im}】"
        print(f"{source_msg} ...")

        # 顯示【人工標音字庫】工作表新增之紀錄
        row_no_jin_kang_piau_im = self.jin_kang_piau_im_ji_khoo_dict.get_row_by_han_ji_and_coordinate(han_ji=han_ji, coordinate=(row, col))
        if row_no_jin_kang_piau_im:
            result = self.jin_kang_piau_im_ji_khoo_dict.get_entry_by_row_no(row_no=row_no_jin_kang_piau_im)
            if result:
                _, entry = result
                # tai_gi_im_piau = entry.get('tai_gi_im_piau', '')
                coordinate_list = entry.get("coordinates", [])
                # 使用 join 轉換（推薦，格式化後的字串）
                coordinate_str = "; ".join([f"({r}, {c})" for r, c in coordinate_list]) if coordinate_list else "無"
            else:
                coordinate_str = "無"
        else:
            coordinate_str = "無"
        target_msg = f"在【人工標音字庫】工作表 A{row_no_jin_kang_piau_im} 新增一筆紀錄......"
        target_msg2 = f"==> 漢字：【{han_ji}】，台語音標：【{tai_gi_im_piau}】，座標：（{row}, {col}）-->【{coordinate_str}】"
        print(f"{target_msg}")
        print(f"{target_msg2}")

        # 顯示【標音字庫】工作表移除的紀錄
        row_no_piau_im_ji_khoo = self.piau_im_ji_khoo_dict.get_row_by_han_ji_and_coordinate(han_ji=han_ji, coordinate=(row, col))
        if row_no_piau_im_ji_khoo:
            result = self.piau_im_ji_khoo_dict.get_entry_by_row_no(row_no=row_no_piau_im_ji_khoo)
            if result:
                _, entry = result
                coordinate_list = entry.get("coordinates", [])
                # 使用 join 轉換（推薦，格式化後的字串）
                coordinate_str = "; ".join([f"({r}, {c})" for r, c in coordinate_list]) if coordinate_list else "無"
            else:
                coordinate_str = "無"
        else:
            coordinate_str = "無"
        if row_no_piau_im_ji_khoo == -1:
            target_msg2 = f"【標音字庫】工作表，已無漢字：【{han_ji}】之【台語音標】紀錄。"
        else:
            target_msg2 = f"【標音字庫】工作表 A{row_no_piau_im_ji_khoo} 之紀錄，移除 ==> 漢字：【{han_ji}】，座標：（{row}, {col}）"
        print(f"{target_msg2}")

    def _resolve_manual_annotation(self, cell) -> str | None:
        """
        解析人工標音內容，處理特殊符號 (=, #) 與一般標音。

        依據 PRG-a210 規則：
        1. 若內容為 '#'：取消人工指定，回傳 None (後續將回歸資料庫查找)。
        2. 若內容為 '='：自【人工標音字庫】查找該漢字的音標。
        3. 若為其他內容：直接回傳該內容作為音標。
        4. 若為空：回傳 None。

        Args:
            cell (ExcelCell): 當前處理的儲存格。

        Returns:
            str | None: 決定的台語音標。若為 None，表示需進行資料庫查找。
        """
        han_ji = cell.value.strip() if cell.value is not None else ""
        jin_kang_piau_im = cell.offset(-2, 0).value  # 人工標音
        # 轉為字串並去除前後空白，若為 None 則變為空字串
        jin_kang_piau_im_str = str(jin_kang_piau_im).strip() if jin_kang_piau_im is not None else ""

        # Case 0: 無內容 -> 回歸資料庫查找
        if not jin_kang_piau_im_str:
            return None

        # Case 1: 內容為 '#' -> 強制取消人工指定，回歸資料庫查找
        if jin_kang_piau_im_str == "#":
            # TODO:
            # 1. 清空【人工標音】儲存格內容
            # 2. 查找【漢字】之【台語音標】並寫回【台語音標】儲存格
            # 3. 依據【台語音標】轉換【漢字標音】並寫回【漢字標音】儲存格
            # 4. 自【人工標音字庫】dict移除該漢字的記錄（若存在；尤需注意【座標】欄，應移除此漢字之儲存格座標）
            # 5. 在【標音字庫】dict增添或更新該漢字的記錄（尤需注意【座標】欄，應增添此漢字之儲存格座標）
            # 6. 將【人工標音字庫】、【標音字庫】及【缺字表】各 dict 回存工作表
            cell.offset(-2, 0).value = ""  # 清空人工標音儲存格
            logging.debug(f"漢字 '{han_ji}' 人工標音為 '#'，強制回歸資料庫查找。")
            return None

        # Case 2: 內容為 '=' -> 引用人工標音工作表 (從已載入的字庫中查找)
        if jin_kang_piau_im_str == "=":
            # 檢查字庫中是否有此漢字
            # jin_kang_ji_khoo 預期是 JiKhooDict 物件
            if han_ji in self.jin_kang_piau_im_ji_khoo_dict:
                # 取得該漢字的所有標音紀錄
                # 結構預期為: {漢字: {音標: [次數, 座標列表], ...}}
                piau_im_variants = self.jin_kang_piau_im_ji_khoo_dict[han_ji]

                if piau_im_variants:
                    # 策略：取用第一個找到的音標 (或可依需求改為取用頻率最高的)
                    # piau_im_variants 為 list of dict, e.g. [{'tai_gi_im_piau': '...', ...}, ...]
                    first_entry = piau_im_variants[0]

                    if isinstance(first_entry, dict) and "tai_gi_im_piau" in first_entry:
                        target_piau_im = first_entry["tai_gi_im_piau"]
                    else:
                        # Fallback for unexpected structure
                        target_piau_im = str(first_entry)

                    logging.info(f"漢字 '{han_ji}' 引用人工標音 '='，查得: {target_piau_im}")
                    return target_piau_im
                else:
                    logging.warning(f"漢字 '{han_ji}' 設為 '='，但在人工標音字庫中無音標資料，將回歸資料庫查找。")
                    return None
            else:
                logging.warning(f"漢字：【{han_ji}】之【人工標音儲存格】設為 '='，但在【人工標音字庫】工作表中查無此字，將回歸資料庫查找。")
                return None

        # Case 3: 一般內容 -> 直接使用該內容作為音標
        return jin_kang_piau_im_str

    def _process_jin_kang_piau_im(self, cell) -> None:
        """處理人工標音內容"""
        han_ji = cell.value
        jin_kang_piau_im = cell.offset(-2, 0).value
        row = cell.row
        col = cell.column

        # 預設未能依【人工標音】欄，找到對應的【台語音標】和【漢字標音】
        # org_tai_gi_im_piau = cell.offset(-1, 0).value

        # 取得【漢字】儲存格之【座標】位址（row, col）
        han_ji_row, han_ji_col = self.get_han_ji_coordinate_by_row_and_col(row=row, col=col)

        # 判斷【人工標音】是要【引用既有標音】還是【手動輸入標音】
        if jin_kang_piau_im == "=":  # 引用既有的人工標音
            tai_gi_im_piau, han_ji_piau_im = self.in_iong_jin_kang_piau_im_ji_khoo(
                han_ji=han_ji,
                jin_kang_piau_im=jin_kang_piau_im,
                cell=cell,
                row=han_ji_row,
                col=han_ji_col,
            )
        elif jin_kang_piau_im == "#":  # 清除人工標音，回復自動標音（使用【標音字庫】）
            # 自【標音字庫】工作表，取得對應的【台語音標】和【漢字標音】
            tai_gi_im_piau, han_ji_piau_im = self.in_iong_piau_im_ji_khoo(
                han_ji=han_ji,
                jin_kang_piau_im=jin_kang_piau_im,
                cell=cell,
                row=han_ji_row,
                col=han_ji_col,
            )
        else:  # 自【人工標音】儲存格，解析【人工標音】輸入之【台語音標】或【台羅拼音】
            tai_gi_im_piau, han_ji_piau_im = self._cu_jin_kang_piau_im(
                jin_kang_piau_im=str(jin_kang_piau_im),
                piau_im=self.program.piau_im,
                piau_im_huat=self.program.piau_im_huat,
            )
            if tai_gi_im_piau != "" and han_ji_piau_im != "":
                # 更新【漢字注音】工作表的【台語音標】與【漢字標音】
                cell.offset(-1, 0).value = tai_gi_im_piau  # 更新【台語音標】儲存格
                cell.offset(1, 0).value = han_ji_piau_im  # 更新【漢字標音】儲存格

                # 在【人工標音字庫】新增一筆資料，記錄：【漢字】、【台語音標】及指向【漢字注音】之【座標】
                self.jin_kang_piau_im_ji_khoo_dict.remove_coordinate(
                    han_ji=han_ji,
                    coordinate=(han_ji_row, han_ji_col),
                )
                self.jin_kang_piau_im_ji_khoo_dict.add_or_update_entry(
                    han_ji=han_ji,
                    tai_gi_im_piau=tai_gi_im_piau,
                    hau_ziann_im_piau="N/A",
                    coordinates=(han_ji_row, han_ji_col),
                )
                # ---------------------------------------------------------------------------------
                # 顯示處理訊息
                # ---------------------------------------------------------------------------------
                coordinate_str = None
                # excel_addr = convert_row_col_to_excel_address(row, col)
                # source_msg = f"【漢字注音】工作表 {excel_addr}（{row} ,{col}）==》漢字：【{han_ji}】，人工標音：【{jin_kang_piau_im}】"
                source_msg = f"==》漢字：【{han_ji}】，人工標音：【{jin_kang_piau_im}】"
                print(f"{source_msg} ...")

                # # 自【人工標音字庫】移除目前處理的座標
                # self.jin_kang_piau_im_ji_khoo_dict.remove_coordinate(
                #     han_ji=han_ji,
                #     coordinate=(han_ji_row, han_ji_col),
                # )

                # 顯示【人工標音字庫】工作表新增之紀錄
                row_no_jin_kang_piau_im = self.jin_kang_piau_im_ji_khoo_dict.get_row_by_han_ji_and_coordinate(han_ji=han_ji, coordinate=(row, col))
                if row_no_jin_kang_piau_im:
                    result = self.jin_kang_piau_im_ji_khoo_dict.get_entry_by_row_no(row_no=row_no_jin_kang_piau_im)
                    if result:
                        _, entry = result
                        tai_gi_im_piau = entry.get("tai_gi_im_piau", "")
                        coordinate_list = entry.get("coordinates", [])
                        # 使用 join 轉換（推薦，格式化後的字串）
                        coordinate_str = "; ".join([f"({r}, {c})" for r, c in coordinate_list]) if coordinate_list else "無"
                    else:
                        coordinate_str = "無"
                else:
                    coordinate_str = "無"
                target_msg = f"在【人工標音字庫】工作表 {row_no_jin_kang_piau_im}A（{row_no_jin_kang_piau_im}, 1）新增一筆紀錄 ==> 漢字：【{han_ji}】，台語音標：【{tai_gi_im_piau}】，座標：【{coordinate_str}】"
                print(f"{target_msg}")

                # 顯示【標音字庫】工作表移除的紀錄
                row_no_piau_im_ji_khoo = self.piau_im_ji_khoo_dict.get_row_by_han_ji_and_coordinate(han_ji=han_ji, coordinate=(row, col))
                if row_no_piau_im_ji_khoo:
                    result = self.piau_im_ji_khoo_dict.get_entry_by_row_no(row_no=row_no_piau_im_ji_khoo)
                    if result:
                        _, entry = result
                        coordinate_list = entry.get("coordinates", [])
                        # 使用 join 轉換（推薦，格式化後的字串）
                        coordinate_str = "; ".join([f"({r}, {c})" for r, c in coordinate_list]) if coordinate_list else "無"
                    else:
                        coordinate_str = "無"
                else:
                    coordinate_str = "無"
                if row_no_piau_im_ji_khoo == -1:
                    target_msg2 = f"原【標音字庫】工作表無漢字：【{han_ji}】之紀錄。"
                else:
                    # 自【標音字庫】工作表，移除【漢字】及指向【漢字注音】工作表之【座標】
                    self.piau_im_ji_khoo_dict.remove_coordinate_by_han_ji_and_coordinate(han_ji=han_ji, coordinate=(han_ji_row, han_ji_col))
                    target_msg2 = f"原【標音字庫】工作表 {row_no_piau_im_ji_khoo}A（{row_no_piau_im_ji_khoo}, 1）移除其【座標】紀錄 ==> 漢字：【{han_ji}】，座標：【{coordinate_str}】"
                print(f"{target_msg2}")

        # 將結果儲存回標音字庫工作表
        self.save_all_piau_im_ji_khoo_dicts()

    def _convert_piau_im(self, tai_lo_ping_im: str) -> Tuple[str, str]:
        """
        將查詢結果轉換為音標

        Args:
            result: 查詢結果列表

        Returns:
            (tai_gi_im_piau, han_ji_piau_im)
        """

        # 將【台羅拼音】轉換成【台語音標】
        # tlpa_im_piau = convert_tl_with_tiau_hu_to_tlpa(tai_lo_ping_im)
        # 將【台語音標】分解為【聲母】、【韻母】、【聲調】
        # siann_bu, un_bu, tiau_ho = split_tai_gi_im_piau(tlpa_im_piau)
        tlpa_im_piau = tai_lo_ping_im
        siann_bu, un_bu, tiau_ho = split_tai_gi_im_piau(tlpa_im_piau)

        # 將【聲母】、【韻母】、【聲調】，合併成【台語音標】
        # tai_gi_im_piau = siann_bu + un_bu + tiau_ho
        tai_gi_im_piau = "".join([siann_bu, un_bu, tiau_ho])

        # 標音法為：【十五音】或【雅俗通】，且【聲母】為空值，則將【聲母】設為【ø】
        piau_im_huat = self.program.piau_im_huat
        piau_im = self.program.piau_im
        if (piau_im_huat == "十五音" or piau_im_huat == "雅俗通") and (siann_bu == "" or siann_bu is None):
            siann_bu = "ø"

        ok = False
        han_ji_piau_im = ""
        try:
            han_ji_piau_im = piau_im.han_ji_piau_im_tng_huan(
                piau_im_huat=piau_im_huat,
                siann_bu=siann_bu,
                un_bu=un_bu,
                tiau_ho=tiau_ho,
            )
            if han_ji_piau_im:  # 傳回非空字串，表示【漢字標音】之轉換成功
                ok = True
            else:
                logging_warning(f"【台語音標】：[{tai_gi_im_piau}]，轉換成【{piau_im_huat}漢字標音】拚音/注音系統失敗！")
        except Exception as e:
            logging_exception(
                f"piau_im.han_ji_piau_im_tng_huan() 發生執行時期錯誤: 【台語音標】：{tai_gi_im_piau}",
                e,
            )
            han_ji_piau_im = ""
            ok = False

        # 若 ok 為 False，表示轉換失敗，則將【台語音標】直接傳回
        if not ok:
            return tai_gi_im_piau, ""
        else:
            return tai_gi_im_piau, format_han_ji_piau_im(han_ji_piau_im)

    def _convert_piau_im_by_entry(self, entry) -> Tuple[str, str]:
        """
        將查詢結果轉換為音標

        Args:
            result: 查詢結果列表

        Returns:
            (tai_gi_im_piau, han_ji_piau_im)
        """
        # 使用原有的轉換邏輯
        # 這裡需要適配 result 的格式
        # 假設 result 是從 HanJiSuTian 回傳的格式
        tai_gi_im_piau, han_ji_piau_im = ca_ji_tng_piau_im(
            entry=entry,
            han_ji_khoo=self.program.han_ji_khoo_name,
            piau_im=self.program.piau_im,
            piau_im_huat=self.program.piau_im_huat,
        )
        return tai_gi_im_piau, han_ji_piau_im

    def _process_one_entry(self, cell, entry):
        """顯示漢字庫查找結果的單一讀音選項

        Args:
            cell (_type_): _description_
            entry (_type_): _description_

        Returns:
            _type_: _description_
        """
        # 轉換音標
        tai_gi_im_piau, han_ji_piau_im = self._convert_piau_im_by_entry(entry)

        # 寫入儲存格
        cell.offset(-1, 0).value = tai_gi_im_piau  # 上方儲存格：台語音標
        cell.offset(1, 0).value = han_ji_piau_im  # 下方儲存格：漢字標音

        # 在【標音字庫】新增一筆紀錄
        row, col = cell.row, cell.column
        han_ji = cell.value
        self.piau_im_ji_khoo_dict.add_or_update_entry(
            han_ji=han_ji,
            tai_gi_im_piau=tai_gi_im_piau,
            hau_ziann_im_piau="N/A",
            coordinates=(row, col),
        )

        # 顯示處理進度
        han_ji_thok_im = f" [{tai_gi_im_piau}] /【{han_ji_piau_im}】"

        # 結束處理
        return han_ji_thok_im

    def _reset_cell_style(self, cell):
        """重置儲存格樣式"""
        cell.font.color = (0, 0, 0)  # 黑色
        cell.color = None  # 【漢字】儲存格，無填滿
        cell.offset(-2, 0).color = (255, 255, 204)  # 【人工標音】儲存格：鵝黃色
        cell.offset(-1, 0).color = None  # 【台語音標】儲存格：黑色
        cell.offset(1, 0).color = None  # 【漢字標音】儲存格：黑色

    def _process_non_han_ji(self, cell) -> None:
        """處理非漢字內容"""
        cell_value = cell.value

        if cell_value is None or str(cell_value).strip() == "":
            msg = "【空白字元】"
            print(f"【{cell_value}】：{msg}")
            return

        str_value = str(cell_value).strip()

        if is_punctuation(str_value):
            msg = "【標點符號】"
        elif isinstance(cell_value, float) and cell_value.is_integer():
            msg = f"【英/數半形字元】（{int(cell_value)}）"
        else:
            msg = "【非漢字之其餘字元】"
        print(f"【{cell_value}】：{msg}")

        return

    def get_all_piau_im_for_a_han_ji(self, han_ji: str, result: list[dict]) -> list[tuple[str, str]]:
        """顯示【漢字典】資料庫查得之所有標音
        Args:
            han_ji: 要查詢的漢字
            result: 自資料庫查詢所得之結果 (由多組 dictionary 所構成的 list)
        Returns:
            piau_im_options: 所有標音選項清單 (list[tuple[str, str]])
            【用例】：[('jint', 'zzin2'), ('lin5', 'lin2')]
        """
        # 顯示【漢字】的所有讀音選項：【台羅音標】
        piau_im_options = []
        # for idx, tai_lo_ping_im in enumerate(result):
        for idx, entry in enumerate(result):
            siong_iong_to = entry.get("常用度", "N/A")
            # 依據【台羅音標】轉換，生成：【台語音標】及【漢字標音】
            # tai_gi_im_piau, han_ji_piau_im = self._convert_piau_im_by_entry(
            #     tai_lo_ping_im
            # )
            tai_gi_im_piau, han_ji_piau_im = self._convert_piau_im_by_entry(entry)
            piau_im_options.append((tai_gi_im_piau, han_ji_piau_im))
            # 列出選項
            # print(f"{idx + 1}. {han_ji}： [{tai_gi_im_piau}] /【{han_ji_piau_im}】")
            print(f"  {idx + 1}. 台語音標：{tai_gi_im_piau:<8} 漢字標音：[{han_ji_piau_im}] (常用度: {siong_iong_to})")
        return piau_im_options

    def display_all_piau_im_for_a_han_ji(self, han_ji: str, result: list[dict]):
        """顯示【漢字典】資料庫查得之所有標音
        Args:
            han_ji: 要查詢的漢字
            result: 自資料庫查詢所得之結果 (由多組 dictionary 所構成的 list)
        Returns:
            piau_im_options: 所有標音選項清單
        """

        # 顯示字典查找所得結果，共：N 個讀音
        # print(f"【{han_ji}】有 {len(result)} 個讀音：{result}")
        print(f"【{han_ji}】有 {len(result)} 個讀音：")

        # 顯示【漢字】的所有讀音選項：【台羅音標】
        piau_im_options = self.get_all_piau_im_for_a_han_ji(han_ji, result)
        return piau_im_options

    def update_piau_im_worksheet_entry(
        self,
        coordinate: tuple[int, int],
        han_ji: str,
        tai_gi_im_piau: str,
        han_ji_piau_im: str,
        piau_im_ji_khoo_dict: JiKhooDict,
        row_no: int,
    ) -> bool:
        """當使用者選用某【漢字】在【漢字典】之【讀音選項】後，在【漢字注音】工作表，除需完成【台語音標】、【漢字標音】之更新
        ；亦需更新【標音字庫】工作表（【標音字庫】或【人工標音字庫】）中，【座標】欄所指向之所有【漢字】對映之【台語音標】與
        【漢字標音】。
        Args:
            piau_im_options: 使用者所選用之【讀音選項】清單
            piau_im_ji_khoo_dict: 標音字庫【資料表物件】
            han_ji: 要查詢的漢字
            row_no: 標音字庫工作表中，該漢字所在列號
            tai_gi_im_piau: 更新時使用之新【台語音標】
            hau_ziann_im_piau: 更新時使用之新【漢字標音】
        Returns:
            bool: 是否更新成功
        """
        # 依【列號】，自【標音字庫】工作表，取得【字庫資料表】中的單筆【資料紀錄】(entry)
        # 即：取得【漢字】所在列的【各欄】資料
        _, entry = piau_im_ji_khoo_dict.get_entry_by_row_no(row_no)

        #------------------------------------------------------------------------------
        # 開發/測試階段，暫時不檢查【台語音標】是否相同，直接更新【標音字庫】工作表之【台語音標】欄位
        #------------------------------------------------------------------------------
        # # 檢查尋得之【漢字】，其【台語音標】是否與欲更新之【台語音標】不同
        # existing_tai_gi_im_piau = entry.get("tai_gi_im_piau", "")
        # if existing_tai_gi_im_piau == tai_gi_im_piau:
        #     print(f"\n【{han_ji}】在【標音字庫】工作表之【台語音標】：【{tai_gi_im_piau}】，同字典選用之標音，無需更新！\n")
        #     return False  # 無需更新

        # 查驗傳入之【漢字】儲存格【座標】，在【標音字庫】工作表的【資料紀錄】，可於【座標】欄儲存的【座標清單】找到
        row, col = coordinate
        exist = self.check_coordinate_exists(
            row=row,
            col=col,
            coord_list=entry["coordinates"],
        )
        if not exist:
            return False  # 在【標音字庫】工作表無此【漢字】之紀錄
        else:
            print(f"\n【{han_ji}】在【標音字庫】工作表已有 {len(entry['coordinates'])} 筆紀錄，指向【漢字注音】工作表！")
            print(f"({row}, {col}) ==> {entry['coordinates']}\n")

            # 依據【座標】儲存格取得之【座標清單】，逐一變更各組座標所指向【漢字注音】工作表
            # 之漢字所對映之讀音為【台語音標】、【漢字標音】
            sheet = self.program.wb.sheets[self.program.hanji_piau_im_sheet_name]
            i = 1
            for coordinate in entry["coordinates"]:
                row, col = coordinate
                target_cell = sheet.range((row, col))
                # target_cell.select()
                target_cell.offset(-1, 0).value = tai_gi_im_piau  # 台語音標
                target_cell.offset(1, 0).value = han_ji_piau_im  # 漢字標音
                excel_addr = xw.utils.col_name(col) + str(row)
                print("-" * 80)
                print(f"已更新 ==> 第 {i} 個： {excel_addr}  ({row}, {col}) 【{han_ji}】：【{tai_gi_im_piau}] /【{han_ji_piau_im}】")
                i += 1

            # 更新【標音字庫】工作表之【台語音標】
            self.piau_im_ji_khoo_dict.update_whole_entry(
                row_no=row_no,
                tai_gi_im_piau=tai_gi_im_piau,
                hau_ziann_im_piau="N/A",
                coordinates=entry["coordinates"],
            )
            # 儲存回標音字庫工作表
            # self.save_all_piau_im_ji_khoo_dicts()
            self.piau_im_ji_khoo_dict.write_to_excel_sheet(wb=self.program.wb, sheet_name=self.piau_im_ji_khoo_dict.name)
            return True  # 已完成【標音字庫】資料表物件之更新，並回存工作表

    def _update_khuat_ji_piau_worksheet(self, cell) -> None:
        """
        更新【缺字表】工作表
        """
        row = cell.row
        col = cell.column
        han_ji = cell.value
        tai_gi_im_piau = cell.offset(-1, 0).value
        han_ji_piau_im = cell.offset(1, 0).value

        # 在【缺字表】工作表查找此【漢字】之 Excel 的 Row No
        row_no = self.khuat_ji_piau_ji_khoo_dict.get_row_by_han_ji_and_coordinate(
            han_ji=han_ji,
            coordinate=(row, col),
        )
        if row_no != -1:
            # 找到【漢字】所在之 Row No 後，依據【座標】欄儲存格之【座標清單】，逐一更新指向
            # 【漢字注音】工作表之【漢字】的【台語音標】及【漢字標音】。
            # 之【台語音標】及【漢字標音】。
            self.update_piau_im_worksheet_entry(
                coordinate=(row, col),
                han_ji=han_ji,
                tai_gi_im_piau=tai_gi_im_piau,
                han_ji_piau_im=han_ji_piau_im,
                piau_im_ji_khoo_dict=self.khuat_ji_piau_ji_khoo_dict,
                row_no=row_no,
            )
            # ----------------------------------------------------------------------
            # 將【缺字表】之【字庫表】，寫回 Excel 工作表
            # ----------------------------------------------------------------------
            self.piau_im_ji_khoo_dict.write_to_excel_sheet(wb=self.program.wb, sheet_name=self.khuat_ji_piau_ji_khoo_dict.name)

    def _update_all_piau_im_in_han_ji_zu_im_sheet(self, cell) -> None:
        """
        更新【標音字庫】工作表，依據【漢字注音】工作表之【漢字】的變更後【台語音標】，
        並參照【標音字庫】工作表之【座標】欄位，更新指向【漢字注音】工作表之【漢字】的
        【台語音標】及【漢字標音】。
        """
        row = cell.row  # 漢字儲存格所在之 Row
        col = cell.column
        han_ji = cell.value
        tai_gi_im_piau = cell.offset(-1, 0).value
        han_ji_piau_im = cell.offset(1, 0).value

        # 在【標音字庫】工作表查找此【漢字】之 Excel 的 Row No
        row_no = self.piau_im_ji_khoo_dict.get_row_by_han_ji_and_coordinate(
            han_ji=han_ji,
            coordinate=(row, col),
        )
        if row_no != -1:
            # 找到【漢字】所在之 Row No 後，依據【座標】欄儲存格之【座標清單】，逐一更新指向
            # 【漢字注音】工作表之【漢字】的【台語音標】及【漢字標音】。
            self.update_piau_im_worksheet_entry(
                coordinate=(row, col),
                han_ji=han_ji,
                tai_gi_im_piau=tai_gi_im_piau,
                han_ji_piau_im=han_ji_piau_im,
                piau_im_ji_khoo_dict=self.piau_im_ji_khoo_dict,
                row_no=row_no,
            )
            # ----------------------------------------------------------------------
            # 將【標音字庫】之【字庫表】，寫回 Excel 工作表
            # ----------------------------------------------------------------------
            self.piau_im_ji_khoo_dict.write_to_excel_sheet(
                wb=self.program.wb,
                sheet_name=self.piau_im_ji_khoo_dict.name,
            )

    def _update_piau_im_ji_khoo_worksheet(self, cell) -> None:
        """
        更新【標音字庫】工作表
        """
        row = cell.row  # 漢字儲存格所在之 Row
        col = cell.column
        han_ji = cell.value

        # 在【標音字庫】工作表查找此【漢字】之 Excel 的 Row No
        row_no = self.piau_im_ji_khoo_dict.get_row_by_han_ji_and_coordinate(
            han_ji=han_ji,
            coordinate=(row, col),
        )
        if row_no != -1:
            # 將【標音字庫】中對映之【漢字】，自紀錄中【座標】欄位已有之資料移除。
            self.piau_im_ji_khoo_dict.remove_coordinate_by_han_ji_and_coordinate(
                han_ji=han_ji,
                coordinate=(row, col),
            )
            # ----------------------------------------------------------------------
            # 將【標音字庫】之【字庫表】，寫回 Excel 工作表
            # ----------------------------------------------------------------------
            self.piau_im_ji_khoo_dict.write_to_excel_sheet(
                wb=self.program.wb,
                sheet_name=self.piau_im_ji_khoo_dict.name,
            )

    def _update_piau_im_ji_khoo_worksheet_by_active_cell(
        self,
        row: int,
        col: int,
        han_ji: str,
        jin_kang_piau_im: str,
    ):
        """
        將【漢字標音】工作表，原本引用【台語音標】作為讀音之【漢字】，改成引用
        【人工標音】。

        1. 在【人工標音字庫】工作表，依傳入之【漢字】、【人工標音】，查檢是否
           資料來源取自【漢字注音】工作表的【作用儲存格】；
        2. 自已登錄之【資料紀錄】，自【台語音標】欄，取出先前登錄之【原人工標音】；
        3. 在【人工標音字庫】工作表，登錄【資料紀錄】（在【人工標音字庫】字典，新增
           一筆紀錄：
           以下資料之來源為：【漢字注音】工作表，之【作用儲存格】座標...
           - 漢字= 取自【作用儲存格】的【漢字】儲存格 (han_ji)
           - 台語音標= 取自【作用儲存格】的【人工標音】儲存格 (jin_kang_piau_im)
           - 校正音標= "N/A"
           - 音標=取自【作用儲存格】的【漢字座標】(row, col)
        4. 自已登錄之【資料紀錄】，從【座標】欄記錄的【座標清單】，移除傳入之
           座標= (row, col)
        """

        # Step 1
        old_jin_kang_entry = self.jin_kang_piau_im_ji_khoo_dict.get_entry_by_han_ji_and_coordinate(
            han_ji=han_ji,
            coordinate=(row, col),
        )

        # Step 2
        old_jin_kang_tai_gi_im_piau = old_jin_kang_entry.get("tai_gi_im_piau") if old_jin_kang_entry else None

        # Step 3
        self.jin_kang_piau_im_ji_khoo_dict.add_entry(
            han_ji=han_ji,
            tai_gi_im_piau=jin_kang_piau_im,
            hau_ziann_im_piau="N/A",
            coordinate=(row, col),
        )

        # Step 4
        if old_jin_kang_tai_gi_im_piau and old_jin_kang_tai_gi_im_piau != jin_kang_piau_im:
            self.jin_kang_piau_im_ji_khoo_dict.remove_coordinate_by_han_ji_and_tai_gi_im_piau(
                han_ji=han_ji,
                tai_gi_im_piau=old_jin_kang_tai_gi_im_piau,
                coordinate=(row, col),
                entry_to_delete_if_empty=True,
            )

        # 將【人工標音】字典，寫入 Excel 工作表
        self.jin_kang_piau_im_ji_khoo_dict.write_to_excel_sheet(
            wb=self.program.wb,
            sheet_name=self.jin_kang_piau_im_ji_khoo_dict.name,
        )

    def _update_one_entry_in_piau_im_ji_khoo_worksheet(
        self,
        han_ji: str,
        tai_gi_im_piau: str,
        row: int,
        col: int,
    ):
        """
        更新【標音字庫】已登錄之【資料紀錄】
        1. 以查得之【台語音標】（新輸入之【人工標音】），更新【標音字庫】工作表，
           原登錄之【資料紀錄】；原【資料紀錄】中的【台語音標】欄，以查得之【台語音標】
           代；
        2. 依原【資料紀錄】在【座標】欄之資料（座標清單），依每個【座標】，更新
           指向【漢字注音】工作表【漢字】儲存格之【台語音標】及【漢字標音】。
        """
        # 在【標音字庫】字典，依【作用儲存格】之【漢字】、【座標】，找出【原登錄資料紀錄】。
        piau_im_ji_khoo_entry = self.piau_im_ji_khoo_dict.get_entry_by_han_ji_and_coordinate(
            han_ji=han_ji,
            coordinate=(row, col),
        )
        if not piau_im_ji_khoo_entry:
            return None

        # 自已登錄之【資料紀錄】，取得原有的【台語音標】。
        old_tai_gi_im_piau = piau_im_ji_khoo_entry.get("tai_gi_im_piau")
        if old_tai_gi_im_piau == tai_gi_im_piau:
            return None

        # 在【標音字庫】字典，先【新登錄資料紀錄】（新增一筆）。
        self.piau_im_ji_khoo_dict.add_entry(
            han_ji=han_ji,
            tai_gi_im_piau=tai_gi_im_piau,
            hau_ziann_im_piau="N/A",
            coordinate=(row, col),
        )
        # 然後將傳入函數之【座標】，自【原登錄資料紀錄】，【座標】欄內的【座標清單】中移除。
        self.piau_im_ji_khoo_dict.remove_coordinate_by_han_ji_and_tai_gi_im_piau(
            han_ji=han_ji,
            tai_gi_im_piau=old_tai_gi_im_piau,
            coordinate=(row, col),
            entry_to_delete_if_empty=True,
        )
        # 將【標音字庫】字典，寫入【標音字庫】工作表
        self.piau_im_ji_khoo_dict.write_to_excel_sheet(
            wb=self.program.wb,
            sheet_name=self.piau_im_ji_khoo_dict.name,
        )

    def _update_jin_kang_piau_im_ji_khoo_worksheet(self, cell) -> None:
        """
        更新【人工標音字庫】工作表
        """
        row = cell.row
        col = cell.column
        han_ji = cell.value
        tai_gi_im_piau = cell.offset(-1, 0).value

        # -------------------------------------------------------------------------
        # 確認【漢字】在【人工標音字庫】之【字庫表】，沒有留下舊記錄
        # -------------------------------------------------------------------------
        row_no = self.jin_kang_piau_im_ji_khoo_dict.get_row_by_han_ji_and_coordinate(
            han_ji=han_ji,
            coordinate=(row, col),
        )
        # 若是在【人工標音字庫】字庫中，已有登錄之舊【資料記錄】，需將【座標】欄位內
        # 儲存的【座標清單】中，將【作用儲存格】所指【漢字】的座標移除
        if row_no != -1:
            self.jin_kang_piau_im_ji_khoo_dict.remove_coordinate_by_han_ji_and_coordinate(
                han_ji=han_ji,
                coordinate=(row, col),
            )
        # -------------------------------------------------------------------------
        # 在【人工標音字庫】之【字庫表】(dict)，新增該【漢字】之記錄
        # -------------------------------------------------------------------------
        self.jin_kang_piau_im_ji_khoo_dict.add_entry(
            han_ji=han_ji,
            tai_gi_im_piau=tai_gi_im_piau,
            hau_ziann_im_piau="N/A",
            coordinate=(row, col),
        )
        # ----------------------------------------------------------------------
        # 將【人工標音字庫】之【字庫表】，寫回 Excel 工作表
        # ----------------------------------------------------------------------
        self.jin_kang_piau_im_ji_khoo_dict.write_to_excel_sheet(wb=self.program.wb, sheet_name=self.jin_kang_piau_im_ji_khoo_dict.name)

    def _write_missing_piau_im_for_active_cell(
        self,
        row: int,
        col: int,
        han_ji: str,
        tai_gi_im_piau: str,
        han_ji_piau_im: str,
    ) -> None:
        """【標音字庫】沒有此座標時，仍把讀音寫入目前這一格，並補入字庫。

        空白鍵遇到字典無此字時，【台語音標】與【漢字標音】都是空的，
        【標音字庫】也不會有該座標。此時不能略過寫入，否則 Console
        已顯示變更，工作表卻仍是空白。
        """
        sheet_name = self.program.hanji_piau_im_sheet_name
        source_sheet = self.program.wb.sheets[sheet_name]
        han_ji_cell = source_sheet.range((row, col))
        han_ji_cell.offset(-1, 0).value = tai_gi_im_piau
        han_ji_cell.offset(1, 0).value = han_ji_piau_im
        excel_addr = xw.utils.col_name(col) + str(row)
        print(
            f"✓ 已寫入【漢字注音】{excel_addr}【{han_ji}】："
            f"[{tai_gi_im_piau}] /【{han_ji_piau_im}】"
        )
        self._sync_khuat_ji_piau_and_piau_im_ji_khoo_after_manual_input(
            row=row,
            col=col,
            han_ji=han_ji,
            tai_gi_im_piau=tai_gi_im_piau,
        )

    def _replace_han_ji_thok_im_by_active_cell(
        self,
        row: int,
        col: int,
        han_ji: str,
        tai_gi_im_piau: str,
        han_ji_piau_im: str,
    ) -> None:
        """
        使用【作用儲存格】之【人工標音】，變更【標音字庫】已登錄【資料紀錄】之
        【台語音標】；並同步【漢字注音】工作表，所有相同【漢字】之【台語音標】。

        1. 依【漢字】與作用儲存格【座標】，在【標音字庫】找到既有資料紀錄
           （該紀錄仍保留訂正前之【台語音標】）。
        2. 將該紀錄之【台語音標】更新為使用者選定／輸入之新音標。
        3. 取出該紀錄【座標】欄之【座標清單】，逐一更新【漢字注音】工作表
           對應儲存格之【台語音標】與【漢字標音】。
        4. 若【標音字庫】沒有此座標（字典原本無此字），仍把新音標寫入目前
           這一格的【台語音標】與【漢字標音】，並補入【標音字庫】紀錄。
        """

        # ------------------------------------------------------------------
        # 步驟 1：依【漢字】與【座標】，在【標音字庫】找到既有資料紀錄
        # ------------------------------------------------------------------
        row_no = self.piau_im_ji_khoo_dict.get_row_by_han_ji_and_coordinate(
            han_ji=han_ji,
            coordinate=(row, col),
        )
        if row_no == -1:
            self._write_missing_piau_im_for_active_cell(
                row=row,
                col=col,
                han_ji=han_ji,
                tai_gi_im_piau=tai_gi_im_piau,
                han_ji_piau_im=han_ji_piau_im,
            )
            return

        # ------------------------------------------------------------------
        # 步驟 2–3：更新【台語音標】，並依【座標清單】同步【漢字注音】工作表
        # ------------------------------------------------------------------
        self.update_piau_im_worksheet_entry(
            coordinate=(row, col),
            han_ji=han_ji,
            tai_gi_im_piau=tai_gi_im_piau,
            han_ji_piau_im=han_ji_piau_im,
            piau_im_ji_khoo_dict=self.piau_im_ji_khoo_dict,
            row_no=row_no,
        )

    def _register_one_entry_jin_kang_piau_im_ji_khoo_worksheet(
        self,
        row: int,
        col: int,
        han_ji: str,
        jin_kang_piau_im: str,
    ) -> None:
        """
        將【漢字標音】工作表，原本引用【台語音標】作為讀音之【漢字】，改成引用
        【人工標音】。

        1. 在【人工標音字庫】工作表，依傳入之【漢字】、【人工標音】，查檢是否
           資料來源取自【漢字注音】工作表的【作用儲存格】；
        2. 自已登錄之【資料紀錄】，自【台語音標】欄，取出先前登錄之【原人工標音】；
        3. 在【人工標音字庫】工作表，登錄【資料紀錄】（在【人工標音字庫】字典，新增
           一筆紀錄：
           以下資料之來源為：【漢字注音】工作表，之【作用儲存格】座標...
           - 漢字= 取自【作用儲存格】的【漢字】儲存格 (han_ji)
           - 台語音標= 取自【作用儲存格】的【人工標音】儲存格 (jin_kang_piau_im)
           - 校正音標= "N/A"
           - 音標=取自【作用儲存格】的【漢字座標】(row, col)
        4. 自已登錄之【資料紀錄】，從【座標】欄記錄的【座標清單】，移除傳入之
           座標= (row, col)
        """

        # Step 1: 依【漢字】、【座標】在【人工標音字庫】工作表，搜尋有無已登錄之
        # 【資料紀錄】
        old_jin_kang_entry = self.jin_kang_piau_im_ji_khoo_dict.get_entry_by_han_ji_and_coordinate(
            han_ji=han_ji,
            coordinate=(row, col),
        )

        # Step 2: 若是找到已登錄之【資料紀錄】，則記下【原有之人工標音】
        old_jin_kang_tai_gi_im_piau = old_jin_kang_entry.get("tai_gi_im_piau") if old_jin_kang_entry else None

        # Step 3: 在【人工標音字庫】工作表，先用【人工標音】、【座標】（指向【漢字】）
        # ，登錄新的【資料紀錄】
        self.jin_kang_piau_im_ji_khoo_dict.add_entry(
            han_ji=han_ji,
            tai_gi_im_piau=jin_kang_piau_im,
            hau_ziann_im_piau="N/A",
            coordinate=(row, col),
        )

        # Step 4: 若是【人工標音字庫】工作表，已登錄有【資料紀錄】；且【原有之人工標音】
        # 與新指定之【人工標音】不相同，則已登錄之【資料紀錄】，需將【座標】欄儲存之
        # 【座標清單】，移除指向【漢字標音】工作表之【座標】。
        if old_jin_kang_tai_gi_im_piau and old_jin_kang_tai_gi_im_piau != jin_kang_piau_im:
            self.jin_kang_piau_im_ji_khoo_dict.remove_coordinate_by_han_ji_and_tai_gi_im_piau(
                han_ji=han_ji,
                tai_gi_im_piau=old_jin_kang_tai_gi_im_piau,
                coordinate=(row, col),
                entry_to_delete_if_empty=True,
            )

        # 將【人工標音字庫】字典，寫入 Excel 工作表
        self.jin_kang_piau_im_ji_khoo_dict.write_to_excel_sheet(
            wb=self.program.wb,
            sheet_name=self.jin_kang_piau_im_ji_khoo_dict.name,
        )

    def _sync_khuat_ji_piau_and_piau_im_ji_khoo_after_manual_input(
        self,
        row: int,
        col: int,
        han_ji: str,
        tai_gi_im_piau: str,
    ) -> None:
        """
        字典查無此字時，a200 會在【缺字表】留下紀錄（台語音標常為 N/A），且【標音字庫】
        不會有該座標。使用者以空白鍵或 E 鍵手動補入讀音後：

        1. 在【缺字表】對應紀錄的【台語音標】欄（B 欄）填入音標；
        2. 若【標音字庫】尚無此座標，補入【漢字＋台語音標＋座標】。
        """
        coordinate = (row, col)
        khuat_entry = self.khuat_ji_piau_ji_khoo_dict.get_entry_by_han_ji_and_coordinate(
            han_ji=han_ji,
            coordinate=coordinate,
        )
        piau_im_entry = self.piau_im_ji_khoo_dict.get_entry_by_han_ji_and_coordinate(
            han_ji=han_ji,
            coordinate=coordinate,
        )

        if khuat_entry:
            old_im_piau = khuat_entry.get("tai_gi_im_piau") or "N/A"
            khuat_entry["tai_gi_im_piau"] = tai_gi_im_piau
            self.khuat_ji_piau_ji_khoo_dict.write_to_excel_sheet(
                wb=self.program.wb,
                sheet_name=self.khuat_ji_piau_ji_khoo_dict.name,
            )
            print(f"✓ 已更新【缺字表】【{han_ji}】之【台語音標】：{old_im_piau} → {tai_gi_im_piau}，座標：{coordinate}")
        elif not piau_im_entry:
            print(f"⚠️  【缺字表】查無【{han_ji}】座標 {coordinate} 之紀錄，略過缺字表更新。")

        if piau_im_entry:
            return

        self.piau_im_ji_khoo_dict.add_entry(
            han_ji=han_ji,
            tai_gi_im_piau=tai_gi_im_piau,
            hau_ziann_im_piau="N/A",
            coordinate=coordinate,
        )
        self.piau_im_ji_khoo_dict.write_to_excel_sheet(
            wb=self.program.wb,
            sheet_name=self.piau_im_ji_khoo_dict.name,
        )
        print(f"✓ 已在【標音字庫】補入【{han_ji}】／{tai_gi_im_piau}，座標：{coordinate}")

    def _assign_han_ji_thok_im_by_active_cell(
        self,
        row: int,
        col: int,
        han_ji: str,
        jin_kang_piau_im: str,
        tai_gi_im_piau: str,
        han_ji_piau_im: str,
    ) -> None:
        """
        將【漢字標音】工作表，某【漢字】自動查得之【台灣音標】，改用【人工標音】標注。

        1. 在【標音字庫】工作表，該【漢字】已登錄之資料，原指向【漢字標音】工作表之
           【座標】需要移除；
        2. 若原為【缺字】（字典無此字），補填【缺字表】台語音標，並在【標音字庫】補入紀錄；
        3. 在【人工標音字庫】工作表，登錄該【漢字】之【台語音標】及【座標】。
        """
        # -------------------------------------------------------------------------
        # 更新【標音字庫】原登錄之【資料紀錄】（若原本就在字庫中）
        # -------------------------------------------------------------------------
        self._update_one_entry_in_piau_im_ji_khoo_worksheet(
            han_ji=han_ji,
            tai_gi_im_piau=tai_gi_im_piau,
            row=row,
            col=col,
        )
        # -------------------------------------------------------------------------
        # 缺字補音：填【缺字表】B 欄，並在【標音字庫】補入此座標
        # -------------------------------------------------------------------------
        self._sync_khuat_ji_piau_and_piau_im_ji_khoo_after_manual_input(
            row=row,
            col=col,
            han_ji=han_ji,
            tai_gi_im_piau=tai_gi_im_piau,
        )
        # -------------------------------------------------------------------------
        # 在【人工標音字庫】工作表，登錄【資料紀錄】：自【標音字庫】搬至【人工標音字庫】
        # -------------------------------------------------------------------------
        self._register_one_entry_jin_kang_piau_im_ji_khoo_worksheet(
            han_ji=han_ji,
            jin_kang_piau_im=jin_kang_piau_im,
            row=row,
            col=col,
        )
        # -------------------------------------------------------------------------
        # 更新【漢字注音】工作表【作用儲存格】，【漢字】上方之【人工標音】、【台語音標】，及下方
        # 之【漢字標音】
        # -------------------------------------------------------------------------
        sheet_name = self.program.hanji_piau_im_sheet_name
        source_sheet = self.program.wb.sheets(sheet_name)
        han_ji_cell = source_sheet.range((row, col))
        han_ji_cell.offset(-2, 0).value = jin_kang_piau_im  # 人工標音
        han_ji_cell.offset(-1, 0).value = tai_gi_im_piau  # 台語音標
        han_ji_cell.offset(1, 0).value = han_ji_piau_im  # 漢字標音

    def _han_ji_ca_piau_im_kap_cu_tik(self, cell):
        """
        漢字查標音與取得： 依【漢字】從【字典】查得【台語音標】，供使用者挑選：
        （1）字典裡已有的讀音選項；或（2）直接輸入【台語音標】或【台羅拼音】。
        """
        han_ji = cell.value
        tai_gi_im_piau = ""

        if han_ji == "":
            return tai_gi_im_piau

        # (1) 查字典：使用 HanJiTian 類別查詢漢字讀音
        result = self.program.ji_tian.han_ji_ca_piau_im(
            han_ji=han_ji,
            ue_im_lui_piat=self.program.ue_im_lui_piat,
            display_all_piau_im=True,
        )

        # 查無此字：改請使用者手動輸入，避免回傳空字串後續轉換時崩潰
        if not result:
            print(f">> 漢字【{han_ji}】查不到讀音資料！")
            print("改為手動輸入【台語音標】或【台羅拼音】。")
            return self.get_user_input_piau_im(han_ji=han_ji)

        # (2) 在 console 列出字典中，查詢之漢字有那些讀音選項及其常用程度

        # 顯示所有讀音選項
        piau_im_options = self.display_all_piau_im_for_a_han_ji(han_ji, result)

        # (3) 供使用者輸入選擇（Excel COM 常把焦點搶走，先切回終端機）
        self._prepare_console_input()
        user_input = input("\n請輸入【選擇編號】；或【台語音標/台羅拼音】 (直接按 Enter 跳過): ").strip().lstrip("\ufeff")

        if not user_input:
            print(">> 放棄變更！")
            return None

        try:
            # 取得使用者之輸入，並【解析】其輸入是要：（1）引用字典的查找結果；
            # （2）直接輸入【台語音標】或【台羅拼音】
            if user_input.isdigit():
                choice = int(user_input)
                case = 1
            else:
                case = 2

            if case == 1:
                # （1）引用字典查找結果
                if 1 <= choice <= len(piau_im_options):
                    # 顯示使用者輸入之讀音選項
                    print(f"【{han_ji}】讀音，選用：第 {choice} 個選項。")

                    # 依據輸入之【數值】，自讀音選項清單(piau_im_options)，取得對映之【台語音標】及【漢字標音】
                    selected_im_piau, selected_han_ji_piau_im = piau_im_options[choice - 1]

                    # return [selected_im_piau, selected_han_ji_piau_im]
                    return selected_im_piau
                else:
                    print(f">> 輸入錯誤：{choice} 超出範圍！")
                    return None
            elif case == 2:
                # （2）直接輸入【台語音標】或【台羅拼音】
                raw_im_piau = user_input.lower()
                import re

                if re.match(r"^[a-zâîûêôáéíóúàèìòùāēīōūǎěǐǒǔ]+[1-8]?$", raw_im_piau, re.I):
                    print(f"【{han_ji}】讀音，採用直接輸入：【{raw_im_piau}】")

                    # -------------------------------------------------------------
                    # 確保使用者的輸入為【台語音標】
                    # -------------------------------------------------------------
                    tai_gi_im_piau = raw_im_piau
                    if kam_si_u_tiau_hu(raw_im_piau):
                        # 將帶【聲調符號】的【人工標音】，轉換為帶【調號】的【台語音標】
                        tai_gi_im_piau = convert_tl_with_tiau_hu_to_tlpa(raw_im_piau)
                    return tai_gi_im_piau
                else:
                    print(f">> 輸入格式有誤：【{raw_im_piau}】不是有效的羅馬拼音格式！")
                    return None
        except ValueError:
            print(f">> 使用者輸入格式有誤：{user_input}")
            return None

        return tai_gi_im_piau

    def _convert_tai_gi_im_piau_to_han_ji_piau_im(
        self,
        tai_gi_im_piau: str,
    ) -> str:
        piau_im_huat = self.program.piau_im_huat
        piau_im = self.program.piau_im
        han_ji_piau_im = None

        # 依指定之【標音方法】，將【台語音標】轉換成其所需之【漢字標音】
        han_ji_piau_im = tlpa_tng_han_ji_piau_im(
            piau_im=piau_im,
            piau_im_huat=piau_im_huat,
            tai_gi_im_piau=tai_gi_im_piau,
        )
        return han_ji_piau_im

    def _ca_ji_tian_au_thiam_jin_kang_piau_im(self, active_cell):
        """查字典後填入工標音"""
        piau_im_huat = self.program.piau_im_huat
        piau_im = self.program.piau_im
        tai_gi_im_piau = ""

        # 依據【作用儲存格】之【漢字】，從【自用字典】查詢【台語音標】
        tai_gi_im_piau = self._han_ji_ca_piau_im_kap_cu_tik(active_cell)
        if not tai_gi_im_piau:
            return None, None

        # 依指定之【標音方法】，將【台語音標】轉換成其所需之【漢字標音】
        han_ji_piau_im = tlpa_tng_han_ji_piau_im(
            piau_im=piau_im,
            piau_im_huat=piau_im_huat,
            tai_gi_im_piau=tai_gi_im_piau,
        )

        return tai_gi_im_piau, han_ji_piau_im

    def _prepare_console_input(self) -> None:
        """input() 前把焦點搶回啟動本程式的終端機（含 WezTerm）。"""
        args = getattr(self.program, "args", None)
        hwnd = getattr(args, "console_hwnd", None) if args is not None else None
        try:
            from mod_window_focus import activate_console_window

            activate_console_window(hwnd, quiet=True)
        except Exception:
            pass

    def get_user_input_piau_im(self, han_ji: str) -> str | None:
        """供使用者直接輸入漢字之標音"""
        self._prepare_console_input()
        prompt_han_ji = f"【{han_ji}】" if han_ji else "漢字"
        user_input = input(f"\n請輸入{prompt_han_ji}之標音（如：Tông 或 Tong5；直接按 Enter 跳過）: ").strip()

        if not user_input:
            print(">> 放棄變更！")
            return None

        return user_input

    def _process_han_ji(
        self,
        cell,
        show_all_options: bool = False,
    ) -> str:
        """處理漢字"""

        row = cell.row  # 取得【漢字】儲存格的列號
        col = cell.column  # 取得【漢字】儲存格的欄號

        han_ji = cell.value
        if han_ji == "":
            return "【空白】"

        # 使用 HanJiTian 查詢漢字讀音
        result = self.program.ji_tian.han_ji_ca_piau_im(han_ji=han_ji, ue_im_lui_piat=self.program.ue_im_lui_piat)

        # 查無此字
        if not result:
            self.khuat_ji_piau_ji_khoo_dict.add_entry(
                han_ji=han_ji,
                tai_gi_im_piau="",
                hau_ziann_im_piau="N/A",
                coordinate=(row, col),
            )
            return f"【{han_ji}】查無此字！"

        # 顯示所有讀音選項
        if show_all_options:
            msg = f"【{han_ji}】有 {len(result)} 個讀音...\n"
            for idx, entry in enumerate(cell, result):
                han_ji_piau_im = self._process_one_entry(cell, entry)
                msg += f"{idx + 1}. 【{han_ji}】：{han_ji_piau_im}\n"
        else:
            # 預設只處理第一個讀音選項
            han_ji_piau_im = self._process_one_entry(cell, result[0])
            msg = f"【{han_ji}】：{han_ji_piau_im}"
        print(msg)

        return

    def _process_bo_thok_im(self, cell):
        """處理【無標音漢字】的【台語音標】及【漢字標音】儲存格內容"""
        row = cell.row  # 取得【漢字】儲存格的列號
        col = cell.column  # 取得【漢字】儲存格的欄號
        # 取得【漢字】儲存格內容
        han_ji = cell.value

        tai_gi_im_piau = self.get_user_input_piau_im(han_ji=han_ji)
        if not tai_gi_im_piau:
            return
        cell.offset(-1, 0).value = tai_gi_im_piau  # 台語音標

        # 將使用者輸入之【台語音標】轉換為【漢字標音】
        han_ji_piau_im = self.convert_tai_gi_im_piau_to_han_ji_piau_im(
            tai_gi_im_piau=tai_gi_im_piau,
        )
        if not han_ji_piau_im:
            print(">> 無法將輸入之【台語音標】轉換為【漢字標音】！")
            return
        cell.offset(1, 0).value = han_ji_piau_im  # 漢字標音

        # 在【缺字表】工作表查找此【漢字】之 Excel 的 Row No
        row_no = self.khuat_ji_piau_ji_khoo_dict.get_row_by_han_ji_and_coordinate(
            han_ji=han_ji,
            coordinate=(row, col),
        )
        if row_no != -1:
            # 找到【漢字】所在之 Row No 後，依據【座標】欄儲存格之【座標清單】，逐一更新指向
            # 【漢字注音】工作表之【漢字】的【台語音標】及【漢字標音】。
            # 之【台語音標】及【漢字標音】。
            self.update_piau_im_worksheet_entry(
                coordinate=(row, col),
                han_ji=han_ji,
                tai_gi_im_piau=tai_gi_im_piau,
                han_ji_piau_im=han_ji_piau_im,
                piau_im_ji_khoo_dict=self.khuat_ji_piau_ji_khoo_dict,
                row_no=row_no,
            )
            # 因【標音字庫】依【漢字】之【座標】紀錄，更新【漢字注音】工作表中對映之【台語音標】及【漢字標音】；導致
            # 【作用儲存格】之 Excel Address 已變更，需將之校正回歸。
            cell.select()  # 選取【作用儲存格】，以確保游標位置正確

    def _process_cell(
        self,
        cell,
    ) -> int:
        """
        處理單一儲存格

        Returns:
            status_code: 儲存格內容代碼
                0 = 漢字
                1 = 文字終結符號
                2 = 換行符號
                3 = 空白、標點符號等非漢字字元
        """
        row = cell.row  # 取得【漢字】儲存格的列號
        col = cell.column  # 取得【漢字】儲存格的欄號

        cell_value = cell.value
        jin_kang_piau_im = cell.offset(-2, 0).value  # 人工標音
        # tai_gi_im_piau = cell.offset(-1, 0).value or ""  # 台語音標
        # han_ji_piau_im = cell.offset(1, 1).value or ""  # 漢字標音

        # 初始化樣式
        self._reset_cell_style(cell)

        # 確保 cell_value 務必是【漢字】，故需篩飾【特殊字元】
        if cell_value == "φ":
            # 【文字終結】
            print("【文字終結】")
            return 1  # 文章終結符號
        elif cell_value == "\n":
            # 【換行】
            print("【換行】")
            return 2  # 【換行】
        elif cell_value is None or str(cell_value).strip() == "":
            print("【空白】")
            return 3  # 空白或標點符號
        elif not is_han_ji(cell_value):
            # 處理【標點符號】、【英數字元】、【其他字元】
            self._process_non_han_ji(cell)
            return 3  # 空白或標點符號

        # ======================================================================
        # 自此以下，儲存格存放【漢字】。每個【漢字】儲存格有三種可能：
        # 1. 【無標音漢字】：在【個人字典】找不到讀音，故【台語音標】、【漢字標音】
        #     儲存格為空白。在【缺字表】工作表有紀錄登錄；
        # 2. 【自動標音漢字】：在【個人字典】找到讀音，故【台語音標】、【漢字標音】
        #     儲存格已有讀音標注。在【標音字庫】有紀錄登錄；
        # 3. 【人工標音漢字】：在【人工標音】儲存格，有手動輸入之【台羅拼音】、【TLPA音標】
        #     。或是【=】（引用【人工標音】）。在【人工標音字庫】有紀錄登錄。
        # ======================================================================

        # 檢查是否為【人工標音漢字】
        if jin_kang_piau_im and str(jin_kang_piau_im).strip() != "":
            msg = f"【{cell_value}】==> 使用【人工標音】：【{jin_kang_piau_im}】"
            self._show_msg(row, col, msg)
            self._process_jin_kang_piau_im(cell=cell)
            return 0  # 漢字

        # 處理【自動標音漢字】
        # self._process_han_ji(cell=cell, show_all_options=True)
        self._process_han_ji(cell)
        return 0  # 漢字

    def _initialize_ji_khoo(
        self,
        sheet_name: str,
        new_sheet: bool,
    ) -> tuple[JiKhooDict]:
        """
        初始化字庫工作表

        :param sheet_name: 工作表名稱
        :param new_ji_khoo_sheet: 是否建立新的字庫工作表

        :return: JiKhooDict 物件
        """
        # 標音字庫
        if new_sheet:
            delete_sheet_by_name(wb=self.program.wb, sheet_name=sheet_name)
        ji_khoo_dict = JiKhooDict.create_ji_khoo_dict_from_sheet(wb=self.program.wb, sheet_name=sheet_name, ignore_empty=True)

        return ji_khoo_dict

    def initialize_all_piau_im_ji_khoo_dict(
        self,
        new_jin_kang_piau_im_ji_khoo_sheet: bool,
        new_piau_im_ji_khoo_sheet: bool,
        new_khuat_ji_piau_sheet: bool,
    ) -> tuple[JiKhooDict, JiKhooDict, JiKhooDict]:
        """初始化字庫工作表"""
        # 人工標音字庫
        jin_kang_piau_im_ji_khoo_dict = self._initialize_ji_khoo(
            sheet_name="人工標音字庫",
            new_sheet=new_jin_kang_piau_im_ji_khoo_sheet,
        )
        # 標音字庫
        piau_im_ji_khoo_dict = self._initialize_ji_khoo(
            sheet_name="標音字庫",
            new_sheet=new_piau_im_ji_khoo_sheet,
        )
        # 缺字表
        khuat_ji_piau_ji_khoo_dict = self._initialize_ji_khoo(
            sheet_name="缺字表",
            new_sheet=new_khuat_ji_piau_sheet,
        )

        self.jin_kang_piau_im_ji_khoo_dict = jin_kang_piau_im_ji_khoo_dict
        self.piau_im_ji_khoo_dict = piau_im_ji_khoo_dict
        self.khuat_ji_piau_ji_khoo_dict = khuat_ji_piau_ji_khoo_dict
        return (
            jin_kang_piau_im_ji_khoo_dict,
            piau_im_ji_khoo_dict,
            khuat_ji_piau_ji_khoo_dict,
        )

    def save_all_piau_im_ji_khoo_dicts(self):
        """將【字庫 Dict】存到 Excel 工作表中"""
        wb = self.program.wb
        self.jin_kang_piau_im_ji_khoo_dict.write_to_excel_sheet(wb=wb, sheet_name="人工標音字庫")
        self.piau_im_ji_khoo_dict.write_to_excel_sheet(wb=wb, sheet_name="標音字庫")
        self.khuat_ji_piau_ji_khoo_dict.write_to_excel_sheet(wb=wb, sheet_name="缺字表")

    def get_piau_im_dict_by_name(self, sheet_name: str) -> JiKhooDict:
        """依字庫名稱取得對應的 JiKhooDict 物件"""
        if sheet_name == "人工標音字庫":
            return self.jin_kang_piau_im_ji_khoo_dict
        elif sheet_name == "標音字庫":
            return self.piau_im_ji_khoo_dict
        elif sheet_name == "缺字表":
            return self.khuat_ji_piau_ji_khoo_dict
        else:
            raise ValueError(f"未知的字庫名稱：{sheet_name}")

    def new_entry_in_ji_khoo_dict(
        self,
        han_ji: str,
        tai_gi_im_piau: str,
        hau_ziann_im_piau: str,
        row: int,
        col: int,
    ):
        """更新字典內容"""
        self.piau_im_ji_khoo_dict.add_or_update_entry(
            han_ji=han_ji,
            tai_gi_im_piau=tai_gi_im_piau,
            hau_ziann_im_piau=hau_ziann_im_piau,
            coordinates=(row, col),
        )

    def update_entry_in_ji_khoo_dict(
        self,
        wb,
        ji_khoo_dict: JiKhooDict,
        han_ji: str,
        tai_gi_im_piau: str,
        hau_ziann_im_piau: str,
        row: int,
        col: int,
    ):
        """更新字典內容"""
        ji_khoo_name = ji_khoo_dict.name if hasattr(ji_khoo_dict, "name") else "標音字庫"
        target = f"（{row}, {col}）：{han_ji}【{tai_gi_im_piau}】"
        print(f"更新【{ji_khoo_name}】：{target}")
        # 取得該筆資料在【標音字庫】的 Row 號
        piau_im_ji_khoo_dict = ji_khoo_dict
        row_no = piau_im_ji_khoo_dict.get_row_by_han_ji_and_tai_gi_im_piau(han_ji=han_ji, tai_gi_im_piau=tai_gi_im_piau)
        print(f"{target}落在【標音字庫】工作表的列號：{row_no}")
        # 依【漢字】與【台語音標】取得在【標音字庫】工作表中的【座標】清單
        coord_list = piau_im_ji_khoo_dict.get_coordinates_by_han_ji_and_tai_gi_im_piau(han_ji=han_ji, tai_gi_im_piau=tai_gi_im_piau)
        print(f"{target}對映的座標清單：{coord_list}")
        # 自座標清單中，移除目前處理的座標
        coord_to_remove = (row, col)
        if coord_to_remove in coord_list:
            # (row, col)座標落在座標清單中
            print(f"座標 {coord_to_remove} 有在座標清單之中。")
            # 自座標清單中移除該座標
            piau_im_ji_khoo_dict.remove_coordinate(han_ji=han_ji, tai_gi_im_piau=tai_gi_im_piau, coordinate=coord_to_remove)
            print(f"{target}已自座標清單中移除。")
            # 儲存回 Excel
            print("將更新後的【標音字庫】寫回 Excel 工作表...")
            piau_im_ji_khoo_dict.write_to_excel_sheet(wb=wb, sheet_name="標音字庫")
        else:
            print(f"座標 {coord_to_remove} 不在座標清單之中。")
        return

    def insert_or_update_to_db(
        self,
        table_name: str,
        han_ji: str,
        tai_gi_im_piau: str,
        ue_im_lui_piat: str,
        siong_iong_too: float,
    ) -> None:
        """
        將【漢字】與【台語音標】插入或更新至資料庫。
        使用 DatabaseManager 來管理資料庫連線和交易。

        :param db_manager: DatabaseManager 實例
        :param table_name: 資料表名稱。
        :param han_ji: 漢字。
        :param tai_gi_im_piau: 台語音標。
        :param ue_im_lui_piat: 標音方法（用於設定常用度）。
        """
        # 確保資料表存在
        self.db_manager.execute(
            f"""
        CREATE TABLE IF NOT EXISTS {table_name} (
            識別號 INTEGER NOT NULL UNIQUE PRIMARY KEY AUTOINCREMENT,
            漢字 TEXT,
            台羅音標 TEXT,
            常用度 REAL,
            摘要說明 TEXT,
            建立時間 TEXT NOT NULL DEFAULT (DATETIME('now', 'localtime')),
            更新時間 TEXT NOT NULL DEFAULT (DATETIME('now', 'localtime')),
            最近揀用時間 TEXT
        );
        """
        )

        # 確保【最近揀用時間】欄位存在（既有之舊資料表自動升級）
        existing_cols = [row[1] for row in self.db_manager.fetchall(f"PRAGMA table_info({table_name})")]
        if "最近揀用時間" not in existing_cols:
            self.db_manager.execute(f"ALTER TABLE {table_name} ADD COLUMN 最近揀用時間 TEXT")
            self.db_manager.commit()
            print(f"  ℹ️ 已為【{table_name}】資料表自動新增【最近揀用時間】欄位。")
        self.db_manager.execute(f"CREATE INDEX IF NOT EXISTS idx_漢字庫_查音 ON {table_name}(漢字, 常用度 DESC, 最近揀用時間 DESC)")
        self.db_manager.commit()

        # ---------------------------------------------------------------------------------------------------------
        # 插入或更新資料
        # ---------------------------------------------------------------------------------------------------------
        # Determine 常用度 based on 標音方法 if not provided
        if siong_iong_too is None:
            siong_iong_too_to_use = 0.8 if ue_im_lui_piat == "文讀音" else 0.6
        else:
            siong_iong_too_to_use = siong_iong_too

        # 將【台語音標】轉換成【台羅拼音（TL）】（TLPA 調號）
        tai_gi_im_piau_cleanned = tng_tiau_ho(tai_gi_im_piau).lower()  # 將【音標調符號】轉換成【數值調號】
        tl_im_piau = convert_tlpa_to_tl(tai_gi_im_piau_cleanned)  # 使用轉換後的【台羅拼音】作為資料庫存放的音標

        # 檢查是否已存在該漢字和音標的組合。
        # 【注意】需以「轉換後」的台羅音標查對，因資料庫存放者為轉換後之音標；
        # 若以原始輸入（可能帶調符）查對，將因查不到既有紀錄而重複新增。
        row = self.db_manager.fetchone(
            f"SELECT 識別號 FROM {table_name} WHERE 漢字 = ? AND 台羅音標 = ?",
            (han_ji, tl_im_piau),
        )
        try:
            with self.db_manager.transaction():
                now_time = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                if row:
                    # 更新資料（同步更新【最近揀用時間】：此讀音最近一次被人工揀用/校正之時間，
                    # 供查音時於常用度相同之讀音間排定優先順序）
                    self.db_manager.execute(
                        f"""
                    UPDATE {table_name}
                    SET 常用度 = ?, 更新時間 = ?, 最近揀用時間 = ?
                    WHERE 識別號 = ?;
                    """,
                        (
                            siong_iong_too_to_use,
                            now_time,
                            now_time,
                            row[0],
                        ),
                    )
                    print(f"  ✅ 已更新：{han_ji} - {tl_im_piau}（原【台語音標】：{tai_gi_im_piau}），常用度：{siong_iong_too_to_use}")
                else:
                    # 新增資料
                    self.db_manager.execute(
                        f"""
                    INSERT INTO {table_name} (漢字, 台羅音標, 常用度, 摘要說明, 最近揀用時間)
                    VALUES (?, ?, ?, NULL, ?);
                    """,
                        (han_ji, tl_im_piau, siong_iong_too_to_use, now_time),
                    )
                    print(f"  ✅ 已新增：{han_ji} -  {tl_im_piau}（原【台語音標】：{tai_gi_im_piau}），常用度：{siong_iong_too_to_use}")
        except Exception as e:
            print(f"  ❌ 資料庫操作失敗：{han_ji} - {tl_im_piau}（原【台語音標】：{tai_gi_im_piau}），錯誤：{e}")
            raise

    def update_han_ji_khoo_db_by_ji_khoo_worksheet(
        self,
        sheet_name: str,
    ) -> int:
        """
        以【標音字庫】/【人工標音字庫】工作表中的【資料紀錄】，更新【漢字庫】資料庫，調整【漢字】之預設【讀音】：
        1. 由 A 欄讀取漢字，從 C 欄取得原始輸入之【校正音標】，並轉換為 TLPA+ 格式，然後更新 B 欄（台語音標）。
        2. 從 D 欄讀取座標字串（可能含有多組座標），每組座標指向【漢字注音】工作表中該漢字儲存格，
            將【標音字庫】取得之【校正音標】，填入【漢字注音】工作表之【台語音標】欄位（於【漢字】儲存格上方一列（row - 1））;
            並在【漢字】儲存格下方一列（row + 1）填入【漢字標音】。
        """
        # 取得【標音方法】
        wb = self.program.wb

        # -------------------------------------------------------------------------
        # 檢驗工作表是否存在
        # -------------------------------------------------------------------------
        try:
            # 來源、目標工作表
            source_sheet = wb.sheets[sheet_name]
        except Exception as e:
            logging_exc_error(msg="找不到工作表 ！", error=e)
            return EXIT_CODE_PROCESS_FAILURE

        # -------------------------------------------------------------------------
        # 在【來源工作表】，逐列讀取資料進行處理：【校正音標】欄（C）有填音標者，
        # 將【校正音標】正規化為 TLPA+ 格式，並更新【台語音標】欄（B）；
        # 並依據【座標】欄（D）內容，將【校正音標】填入【漢字注音】工作表中相對應之【台語音標】儲存格，
        # 以及使用【校正音標】轉換後之【漢字標音】填入【漢字注音】工作表中相對應之【漢字標音】儲存格。
        # -------------------------------------------------------------------------
        # source_sheet.activate()
        source_sheet.select()
        row = 2  # 從第 2 列開始（跳過標題列）
        while True:
            source_sheet.range(f"A{row}").api.Select()  # 選取目前處理的列
            han_ji = source_sheet.range(f"A{row}").value  # 讀取 A 欄（漢字）
            if not han_ji:  # 若 A 欄為空，則結束迴圈
                break

            # 依【來源工作表】（標音字庫）中【校正音標】欄（C 欄）之【台語音標/台羅音標】，及
            # 【台語音標】欄（B 欄）之【原始台語音標/台羅音標】，判斷是否需更新【漢字注音】工作表
            tai_gi_im_piau = source_sheet.range(f"B{row}").value
            hau_ziann_im_piau = source_sheet.range(f"C{row}").value
            if hau_ziann_im_piau == "N/A" or not hau_ziann_im_piau:  # 若 C 欄為空，則結束迴圈
                # 若 C 欄（校正音標）為 'N/A' 或空白，則無需更新，跳至下一列：w
                row += 1
                continue
            elif tai_gi_im_piau == hau_ziann_im_piau:
                # 若 B 欄（台語音標）與 C 欄（校正音標）相同，則無需更新，跳至下一列
                row += 1
                continue
            org_tai_gi_im_piau = tai_gi_im_piau

            if kam_si_u_tiau_hu(hau_ziann_im_piau):
                tlpa_im_piau = tng_im_piau(hau_ziann_im_piau)  # 將【音標】使用之【拼音字母】轉換成【TLPA拼音字母】；【音標調符】仍保持
                tlpa_im_piau = tng_tiau_ho(tlpa_im_piau).lower()  # 將【音標調符】轉換成【數值調號】
            else:
                tlpa_im_piau = hau_ziann_im_piau  # 若非帶調符音標，則直接使用原音標

            # 更新【台語音標】（B欄）、【校正音標】（C欄）
            source_sheet.range(f"B{row}").value = tlpa_im_piau
            source_sheet.range(f"C{row}").value = "N/A"  # 更新後，將 C 欄（校正音標）設為 'N/A'

            # 讀取【缺字表】中【座標】欄（D 欄）的內容
            # 欄中內容可能含有多組座標，如 "(5, 17); (33, 8); (77, 5)"，表【漢字注音】工作表中有多處需要更新
            coord_list_str = source_sheet.range(f"D{row}").value
            print("\n")
            print(f"{row - 1}. (A{row}) 【{han_ji}】：台語音標：{org_tai_gi_im_piau}，校正音標：{hau_ziann_im_piau}，座標：{coord_list_str}")
            # -------------------------------------------------------------------------
            # 更新資料庫中【漢字庫】資料表
            # -------------------------------------------------------------------------
            tai_gi_im_piau = tlpa_im_piau
            siong_iong_too_to_use = 0.8 if self.program.ue_im_lui_piat == "文讀音" else 0.6  # 根據語音類型設定常用度
            self.insert_or_update_to_db(
                table_name=self.program.table_name,
                han_ji=han_ji,
                tai_gi_im_piau=tai_gi_im_piau,
                ue_im_lui_piat=self.program.ue_im_lui_piat,
                siong_iong_too=siong_iong_too_to_use,
            )
            # 讀取下一列
            row += 1

        return EXIT_CODE_SUCCESS

    def update_han_ji_khoo_db_by_sheet(self, sheet_name: str) -> int:
        """
        依據工作表中的【漢字】、【校正音標】欄位，更新資料庫中的【漢字庫】資料表。

        :param sheet_name: Excel 工作表名稱。
        """
        wb = self.program.wb
        sheet = wb.sheets[sheet_name]
        ue_im_lui_piat = self.program.piau_im_huat
        hue_im = self.program.ue_im_lui_piat
        db_path = self.program.db_path  # 資料庫檔案路徑。
        table_name = "漢字庫"  # 資料表名稱。
        siong_iong_too = 0.8 if hue_im == "文讀音" else 0.6  # 根據語音類型設定常用度

        # 讀取資料表範圍
        data = sheet.range("A2").expand("table").value

        # 若完全無資料或只有空列，視為異常處理
        if not data or data == [[]]:
            raise ValueError(f"【{sheet_name}】工作表內無任何資料，略過後續處理作業。")

        # 若只有一列資料（如一筆記錄），資料可能不是 2D list，要包成 list
        if not isinstance(data[0], list):
            data = [data]

        idx = 0
        for row in data:
            han_ji = row[0]  # 漢字
            org_tai_gi_im_piau = row[1]  # 台語音標
            hau_ziann_im_piau = row[2]  # 校正音標
            zo_piau = row[3]  # (儲存格位置)座標

            if han_ji and org_tai_gi_im_piau and org_tai_gi_im_piau != "N/A":
                # 將 Excel 工作表存放的【台語音標（TLPA）】，改成資料庫保存的【台羅拼音（TL）】
                tlpa_im_piau = tng_im_piau(im_piau=org_tai_gi_im_piau, po_ci=False)  # 將【音標】使用之【拼音字母】轉換成【TLPA拼音字母】；【音標調符】仍保持
                tlpa_im_piau_cleanned = tng_tiau_ho(tlpa_im_piau).lower()  # 將【音標調符】轉換成【數值調號】
                tl_im_piau = convert_tlpa_to_tl(tlpa_im_piau_cleanned)

                self.insert_or_update_to_db(
                    table_name=table_name,
                    han_ji=han_ji,
                    tai_gi_im_piau=tl_im_piau,
                    ue_im_lui_piat=ue_im_lui_piat,
                    siong_iong_too=siong_iong_too,
                )
                print(
                    f"\n📌 {idx + 1}. 【{han_ji}】：台語音標=【{org_tai_gi_im_piau}】，台羅音標：【{tl_im_piau}】，校正音標：【{hau_ziann_im_piau}】，座標：{zo_piau}"
                )
                idx += 1

        logging_process_step(f"\n【{sheet_name}】中的資料已成功回填至資料庫： {db_path} 的【{table_name}】資料表中。")
        return EXIT_CODE_SUCCESS

    def tiau_zing_piau_im_ji_khoo_dict(
        self,
        han_ji: str,
        tai_gi_im_piau: str,
        hau_ziann_im_piau: str,
        coordinate: tuple[int, int],
    ) -> bool:
        """
        重整【標音字庫】字典物件：重整【標音字庫】工作表使用之 Dict
        依據【缺字表】工作表之【漢字】+【台語音標】資料，在【標音字庫】工作表【添增】此筆資料紀錄

        Args:
            han_ji (str): 漢字
            tai_gi_im_piau (str): 台語音標
            hau_ziann_im_piau (str): 校正音標
            coordinates (tuple[int, int]): 儲存格座標 (row, col)
        Returns:
            bool: 是否在【標音字庫】找到該筆資料並移除
        """
        try:
            # 將此筆資料於【標音字庫】底端新增
            piau_im_ji_khoo_dict: JiKhooDict = self.piau_im_ji_khoo_dict
            hau_ziann_im_piau_to_be = "N/A" if hau_ziann_im_piau == "" else hau_ziann_im_piau
            piau_im_ji_khoo_dict.add_entry(
                han_ji=han_ji,
                tai_gi_im_piau=tai_gi_im_piau,
                hau_ziann_im_piau=hau_ziann_im_piau_to_be,
                coordinate=coordinate,
            )
        except Exception as e:
            msg = f"重整【標音字庫】字典物件時發生錯誤：{e}"
            logging_warning(msg=msg)
            return False

        return True

    def remove_coordinate_from_piau_im_ji_khoo_dict(self, han_ji: str, tai_gi_im_piau: str, row: int, col: int):
        """更新【標音工作表】內容（標音字庫）"""
        wb = self.program.wb
        piau_im_ji_khoo_dict = self.piau_im_ji_khoo_dict
        # 取得該筆資料在【標音字庫】的 Row 號
        piau_im_ji_khoo_sheet_name = piau_im_ji_khoo_dict.name if hasattr(piau_im_ji_khoo_dict, "name") else "標音字庫"
        target = f"（{row}, {col}）：{han_ji}【{tai_gi_im_piau}】"
        print(f"更新【{piau_im_ji_khoo_sheet_name}】工作表：{target}")

        # 【標音字庫】字典物件（target_dict）
        row_no = piau_im_ji_khoo_dict.get_row_by_han_ji_and_tai_gi_im_piau(han_ji=han_ji, tai_gi_im_piau=tai_gi_im_piau)
        print(f"{target}落在【標音字庫】工作表的列號：{row_no}")

        # 依【漢字】與【台語音標】，取得【標音字庫】工作表中的【座標】清單
        coord_list = piau_im_ji_khoo_dict.get_coordinates_by_han_ji_and_tai_gi_im_piau(han_ji=han_ji, tai_gi_im_piau=tai_gi_im_piau)
        print(f"{target}對映的座標清單：{coord_list}")

        # ------------------------------------------------------------------------
        # 自【標音字庫】工作表的【座標】欄，移除目前處理的座標
        # ------------------------------------------------------------------------
        # 生成待移除的座標
        coord_to_remove = (row, col)
        if coord_to_remove in coord_list:
            # 待移除的座標落在【標音字庫】工作表的【座標】欄中
            print(f"座標 {coord_to_remove} 有在座標清單之中。")
            # 移除該座標
            piau_im_ji_khoo_dict.remove_coordinate(han_ji=han_ji, tai_gi_im_piau=tai_gi_im_piau, coordinate=coord_to_remove)
            print(f"{target}已自座標清單中移除。")

            # 回存更新後的【標音字庫】工作表
            print(f"將更新後的【{piau_im_ji_khoo_sheet_name}】寫回 Excel 工作表...")
            piau_im_ji_khoo_dict.write_to_excel_sheet(wb=wb, sheet_name="標音字庫")
        else:
            print(f"座標 {coord_to_remove} 不在座標清單之中。")
        return

    def update_han_ji_zu_im_sheet_by_ji_khoo_sheet(
        self,
        source_sheet_name: str,
        target_sheet_name: str,
    ) -> int:
        """
        以【標音字庫】/【人工標音字庫】工作表中的【資料紀錄】，更新【漢字注音】工作表：
        1. 由 A 欄讀取漢字，從 C 欄取得原始輸入之【校正音標】，並轉換為 TLPA+ 格式，然後更新 B 欄（台語音標）。
        2. 從 D 欄讀取座標字串（可能含有多組座標），每組座標指向【漢字注音】工作表中該漢字儲存格，
            將【標音字庫】取得之【校正音標】，填入【漢字注音】工作表之【台語音標】欄位（於【漢字】儲存格上方一列（row - 1））;
            並在【漢字】儲存格下方一列（row + 1）填入【漢字標音】。
        """
        # 取得【標音方法】
        wb = self.program.wb
        piau_im_huat = self.program.piau_im_huat
        # 取得【漢字標音】物件
        piau_im = self.program.piau_im

        # -------------------------------------------------------------------------
        # 檢驗工作表是否存在
        # -------------------------------------------------------------------------
        try:
            # 來源、目標工作表
            source_sheet = wb.sheets[source_sheet_name]
            target_sheet = wb.sheets[target_sheet_name]
        except Exception as e:
            logging_exc_error(msg="找不到工作表 ！", error=e)
            return EXIT_CODE_PROCESS_FAILURE

        # -------------------------------------------------------------------------
        # 在【來源工作表】，逐列讀取資料進行處理：【校正音標】欄（C）有填音標者，
        # 將【校正音標】正規化為 TLPA+ 格式，並更新【台語音標】欄（B）；
        # 並依據【座標】欄（D）內容，將【校正音標】填入【漢字注音】工作表中相對應之【台語音標】儲存格，
        # 以及使用【校正音標】轉換後之【漢字標音】填入【漢字注音】工作表中相對應之【漢字標音】儲存格。
        # -------------------------------------------------------------------------
        # source_sheet.activate()
        source_sheet.select()
        row = 2  # 從第 2 列開始（跳過標題列）
        while True:
            source_sheet.range(f"A{row}").api.Select()  # 選取目前處理的列
            han_ji = source_sheet.range(f"A{row}").value  # 讀取 A 欄（漢字）
            if not han_ji:  # 若 A 欄為空，則結束迴圈
                break

            # 依【來源工作表】（標音字庫）中【校正音標】欄（C 欄）之【台語音標/台羅音標】，及
            # 【台語音標】欄（B 欄）之【原始台語音標/台羅音標】，判斷是否需更新【漢字注音】工作表
            org_tai_gi_im_piau = source_sheet.range(f"B{row}").value
            hau_ziann_im_piau = source_sheet.range(f"C{row}").value
            if hau_ziann_im_piau == "N/A" or not hau_ziann_im_piau:  # 若 C 欄為空，則結束迴圈
                # 若 C 欄（校正音標）為 'N/A' 或空白，則無需更新，跳至下一列：w
                row += 1
                continue
            elif org_tai_gi_im_piau == hau_ziann_im_piau:
                # 若 B 欄（台語音標）與 C 欄（校正音標）相同，則無需更新，跳至下一列
                row += 1
                continue

            if kam_si_u_tiau_hu(hau_ziann_im_piau):
                tlpa_im_piau = tng_im_piau(hau_ziann_im_piau)  # 將【音標】使用之【拼音字母】轉換成【TLPA拼音字母】；【音標調符】仍保持
                tlpa_im_piau = tng_tiau_ho(tlpa_im_piau).lower()  # 將【音標調符】轉換成【數值調號】
            else:
                tlpa_im_piau = hau_ziann_im_piau  # 若非帶調符音標，則直接使用原音標

            # 轉換【台語音標】，取得【漢字標音】
            tai_gi_im_piau = tlpa_im_piau
            han_ji_piau_im = tlpa_tng_han_ji_piau_im(
                piau_im=piau_im,
                piau_im_huat=piau_im_huat,
                tai_gi_im_piau=tai_gi_im_piau,
            )

            # 更新【台語音標】（B欄）、【校正音標】（C欄）
            source_sheet.range(f"B{row}").value = tlpa_im_piau
            source_sheet.range(f"C{row}").value = "N/A"  # 更新後，將 C 欄（校正音標）設為 'N/A'

            # 讀取【缺字表】中【座標】欄（D 欄）的內容
            # 欄中內容可能含有多組座標，如 "(5, 17); (33, 8); (77, 5)"，表【漢字注音】工作表中有多處需要更新
            coord_list_str = source_sheet.range(f"D{row}").value
            excel_address = convert_coord_str_to_excel_address(coord_str=coord_list_str)  # B欄（台語音標）儲存格位置
            print("\n")
            print(
                f"{row - 1}. (A{row}) 【{han_ji}】：台語音標：{org_tai_gi_im_piau}, 校正音標：{hau_ziann_im_piau} ==> 【{target_sheet_name}】工作表，儲存格：{excel_address} {coord_list_str}"
            )

            if coord_list_str:
                # 將【座標】欄內存值，解析成多個【單一座標】 (row, col)
                coordinate_tuples = convert_coord_list_str_to_tuples(
                    coord_list=coord_list_str,
                )
                # 解析【單一座標】 (row, col) ：指向【漢字注音】工作表中之【漢字】儲存格位置
                for tup in coordinate_tuples:
                    try:
                        row = int(tup[0])
                        col = int(tup[1])
                    except ValueError:
                        continue  # 若轉換失敗，跳過該組座標

                    # 令【漢字儲存格】指向【漢字注音】工作表之【漢字】儲存格
                    han_ji_cell = target_sheet.range((row, col))
                    # 在【漢字儲存格】上方，填入【台語音標】
                    han_ji_cell.offset(-1, 0).value = tai_gi_im_piau
                    # 在【漢字儲存格】下方，填入【漢字標音】
                    han_ji_cell.offset(1, 0).value = han_ji_piau_im

                    # 回報已完工項目
                    tai_gi_im_piau_addr = han_ji_cell.offset(-1, 0).address.replace("$", "")  # 去除 "$" 符號
                    print(f"   台語音標：【{tai_gi_im_piau}】，填入【{target_sheet_name}】工作表之儲存格： {tai_gi_im_piau_addr} ({row - 1}, {col})")
                    han_ji_piau_im_addr = han_ji_cell.offset(+1, 0).address.replace("$", "")  # 去除 "$" 符號
                    print(f"   台語音標：【{han_ji_piau_im}】，填入【{target_sheet_name}】工作表之儲存格： {han_ji_piau_im_addr} ({row + 1}, {col})")

                    # 將【漢字注音】工作表之【漢字】儲存格之底色，重置為【無底色】
                    target_sheet.range(han_ji_cell).color = None

            row += 1  # 讀取下一列
            # -------------------------------------------------------------------------
            # 更新資料庫中【漢字庫】資料表
            # -------------------------------------------------------------------------
            siong_iong_too_to_use = 0.8 if self.program.ue_im_lui_piat == "文讀音" else 0.6  # 根據語音類型設定常用度
            self.insert_or_update_to_db(
                table_name=self.program.table_name,
                han_ji=han_ji,
                tai_gi_im_piau=tai_gi_im_piau,
                ue_im_lui_piat=self.program.ue_im_lui_piat,
                siong_iong_too=siong_iong_too_to_use,
            )

        return EXIT_CODE_SUCCESS

    def update_hanji_zu_im_sheet_by_khuat_ji_piau(self, source_sheet_name: str, target_sheet_name: str) -> int:
        """
        讀取 Excel 檔案，依據【缺字表】工作表中的資料執行下列作業：
        1. 由 A 欄讀取漢字，從 C 欄取得原始輸入之【校正音標】，並轉換為 TLPA+ 格式，然後更新 B 欄（台語音標）。
        2. 從 D 欄讀取座標字串（可能含有多組座標），每組座標指向【漢字注音】工作表中該漢字儲存格，
            將【缺字表】取得之【台語音標】，填入【漢字注音】工作表之【台語音標】欄位（於【漢字】儲存格上方一列（row - 1））;
            並在【漢字】儲存格下方一列（row + 1）填入【漢字標音】。
        """
        # 取得【標音方法】
        wb = self.program.wb
        piau_im_huat = self.program.piau_im_huat
        # 取得【漢字標音】物件
        piau_im = self.program.piau_im

        # -------------------------------------------------------------------------
        # 檢驗工作表是否存在
        # -------------------------------------------------------------------------
        try:
            # 來源、目標工作表
            source_sheet = wb.sheets[source_sheet_name]
            target_sheet = wb.sheets[target_sheet_name]
            # 取得【來源工作表】：【標音字庫】查詢表（dict）
            source_dict = self.get_piau_im_dict_by_name(sheet_name=source_sheet_name)
            target_dict = self.get_piau_im_dict_by_name(sheet_name="標音字庫")
        except Exception as e:
            logging_exc_error(msg="找不到工作表 ！", error=e)
            return EXIT_CODE_PROCESS_FAILURE

        # -------------------------------------------------------------------------
        # 在【缺字表】工作表中，逐列讀取資料進行處理：【校正音標】欄（C）有填音標者，
        # 將【校正音標】正規化為 TLPA+ 格式，並更新【台語音標】欄（B）；
        # 並依據【座標】欄（D）內容，將【校正音標】填入【漢字注音】工作表中相對應之【台語音標】儲存格，
        # 以及使用【校正音標】轉換後之【漢字標音】填入【漢字注音】工作表中相對應之【漢字標音】儲存格。
        # -------------------------------------------------------------------------
        row = 2  # 從第 2 列開始（跳過標題列）
        while True:
            han_ji = source_sheet.range(f"A{row}").value  # 讀取 A 欄（漢字）
            if not han_ji:  # 若 A 欄為空，則結束迴圈
                break

            # 取得原始【台語音標】並轉換為 TLPA+ 格式
            # org_tai_gi_im_piau = source_sheet.range(f"B{row}").value
            tai_gi_im_piau = source_sheet.range(f"B{row}").value

            # 將【校正音標】欄（C 欄）填入之音標，視作【漢字】之【台語音標】，
            # 此音標需符合 TLPA+ 格式（無調符，使用數值調號；沒有台羅拼音的聲母：ts/tsh），
            # 剛取得使用者輸入之【校正音標】，視作【原始台語音標】，需經：（1）轉換成 TLPA 拼音字母；
            # （2）去調符轉調號，依此作業方式，達成符合 TLPA+ 格式。
            org_tai_gi_im_piau = source_sheet.range(f"C{row}").value
            if org_tai_gi_im_piau == "N/A" or not org_tai_gi_im_piau:  # 若【台語音標】欄為空，則結束迴圈
                row += 1
                continue

            # 確保【原始台語音標】為 TLPA+ 格式（無調符，使用數值調號；沒有台羅拼音的聲母：ts/tsh）
            if org_tai_gi_im_piau and kam_si_u_tiau_hu(org_tai_gi_im_piau):  # 有【調符】時轉換成【TLPA+格式拼音字母】
                tlpa_im_piau = tng_im_piau(org_tai_gi_im_piau)
                tlpa_im_piau = tng_tiau_ho(tlpa_im_piau).lower()
            else:  # 若非帶調符音標，則直接使用原音標
                tlpa_im_piau = org_tai_gi_im_piau

            # 以此符合 TLPA+ 格式之拼音字母，作為真正使用之【校正音標】。
            hau_ziann_im_piau = tlpa_im_piau

            # 讀取【缺字表】中【座標】欄（D 欄），取得指向【漢字注音】工作表【漢字】之【座標清單】。
            # 欄中內容【格式】，如： "(5, 17); (33, 8); (77, 5)"
            coordinates_str = source_sheet.range(f"D{row}").value
            excel_address_str = convert_coord_str_to_excel_address(coord_str=coordinates_str)  # B欄（台語音標）儲存格位置
            print("\n")
            print(
                f"{row - 1}. (A{row}) 【{han_ji}】：台語音標：{tai_gi_im_piau}, 校正音標：{hau_ziann_im_piau} ==> 【{target_sheet_name}】工作表，儲存格：{excel_address_str} {coordinates_str}"
            )

            # 將【座標】欄位內容解析成 (row, col) 座標：此座標指向【漢字注音】工作表中之【漢字】儲存格位置
            if coordinates_str:
                # 利用正規表達式解析所有形如 (row, col) 的座標
                coordinate_tuples = re.findall(r"\((\d+)\s*,\s*(\d+)\)", coordinates_str)
                for tup in coordinate_tuples:
                    try:
                        r_coord = int(tup[0])
                        c_coord = int(tup[1])
                    except ValueError:
                        continue  # 若轉換失敗，跳過該組座標

                    # 指向【漢字注音】工作表，【漢字儲存格】座標
                    han_ji_cell = (r_coord, c_coord)

                    # 根據說明，【台語音標】應填入漢字儲存格上方一列 (row - 1)，相同欄位
                    target_row = r_coord - 1
                    tai_gi_im_piau_cell = (target_row, c_coord)

                    # 對指向【漢字注音】工作表之【漢字儲存格】，填入漢字之【台語音標】
                    tai_gi_im_piau = hau_ziann_im_piau  # 以【校正音標】作為【台語音標】，【漢字注音】工作表之【台語音標】欄位
                    target_sheet.range(tai_gi_im_piau_cell).value = tai_gi_im_piau
                    excel_address_str = target_sheet.range(tai_gi_im_piau_cell).address
                    excel_address_str = excel_address_str.replace("$", "")  # 去除 "$" 符號
                    print(f"   台語音標：【{tai_gi_im_piau}】，填入【{target_sheet_name}】工作表之儲存格： {excel_address_str} {tai_gi_im_piau_cell}")

                    # 轉換【台語音標】，取得【漢字標音】
                    han_ji_piau_im = tlpa_tng_han_ji_piau_im(
                        piau_im=piau_im,
                        piau_im_huat=piau_im_huat,
                        tai_gi_im_piau=tai_gi_im_piau,
                    )

                    # 將【漢字標音】填入【漢字注音】工作表，【漢字】儲存格下之【漢字標音】儲存格（即：row + 1)
                    target_row = r_coord + 1
                    han_ji_piau_im_cell = (target_row, c_coord)

                    # 將【校正音標】填入【漢字注音】工作表漢字之【台語音標】儲存格
                    target_sheet.range(han_ji_piau_im_cell).value = han_ji_piau_im
                    excel_address_str = target_sheet.range(han_ji_piau_im_cell).address
                    excel_address_str = excel_address_str.replace("$", "")  # 去除 "$" 符號
                    print(f"   漢字標音：【{han_ji_piau_im}】，填入【{target_sheet_name}】工作表之儲存格： {excel_address_str} {han_ji_piau_im_cell}\n")

                    # 將【漢字注音】工作表之【漢字】儲存格之底色，重置為【無底色】
                    target_sheet.range(han_ji_cell).color = None

                    # ------------------------------------------------------------------------
                    # 以【缺字表】工作表之【漢字】+【台語音標】作為【資料紀錄索引】，
                    # ------------------------------------------------------------------------
                    # 在【標音字庫】工作表【添增】此筆資料紀錄
                    # hau_ziann_im_piau_to_be = 'N/A' if hau_ziann_im_piau == '' else hau_ziann_im_piau
                    # hau_ziann_im_piau_to_be = "N/A"
                    self.tiau_zing_piau_im_ji_khoo_dict(
                        han_ji=han_ji,
                        tai_gi_im_piau=hau_ziann_im_piau,  # 以【校正音標】作為【台語音標】，【漢字注音】工作表之【台語音標】欄位
                        hau_ziann_im_piau="N/A",  # 更新【校正音標】為 'N/A'
                        coordinate=(r_coord, c_coord),
                    )

                    # 將【座標】自【來源工作表】工作表（缺字表）的【座標】欄移除
                    # source_dict.remove_coordinate_by_hau_ziann_im_piau(
                    #     han_ji=han_ji,
                    #     hau_ziann_im_piau=hau_ziann_im_piau,
                    #     coordinate=(r_coord, c_coord)
                    # )
                    # source_dict.remove_coordinate(
                    #     han_ji=han_ji,
                    #     tai_gi_im_piau=org_tai_gi_im_piau,
                    #     coordinate=(r_coord, c_coord)
                    # )

                    # 更新【缺字表】工作表之【台語音標】欄（B欄）、【校正音標】欄（C欄）、【座標】欄（D欄）
                    source_dict.update_entry(
                        han_ji=han_ji,
                        tai_gi_im_piau="N/A",  # 更新【台語音標】為 'N/A'
                        hau_ziann_im_piau=hau_ziann_im_piau,
                        coordinates=(r_coord, c_coord),
                    )
            # 讀取下一列
            row += 1

        # 依據 Dict 內容，更新【標音字庫】、【缺字表】工作表之資料紀錄
        if row > 2:
            # 更新【標音字庫】工作表（【目標工作表】）
            sheet_name = "標音字庫"
            target_dict.write_to_excel_sheet(wb=wb, sheet_name=sheet_name)
            # 更新【缺字表】工作表（【來源工作表】）
            sheet_name = source_sheet_name
            source_dict.write_to_excel_sheet(wb=wb, sheet_name=sheet_name)
            return EXIT_CODE_SUCCESS
        else:
            logging_warning(msg=f"【{sheet_name}】工作表內，無任何資料，略過後續處理作業。")
            return EXIT_CODE_INVALID_INPUT

    def update_hanji_zu_im_sheet_by_jin_kang_piau_im_ji_khoo(
        self,
        source_sheet_name: str = "人工標音字庫",
        target_sheet_name: str = "漢字注音",
    ) -> int:
        """
        讀取 Excel 檔案，依據【來源工作表】（如：【人工標音字庫】）中的資料執行下列作業：
        1. 由 A 欄讀取漢字，從 B 欄取得原始輸入之【台語音標】，並轉換為 TLPA+ 格式，然後更新 C 欄（校正音標）。
        2. 從 D 欄讀取座標字串（可能含有多組座標），每組座標指向【漢字注音】工作表中該漢字儲存格，
            將【缺字表】取得之【台語音標】，填入【漢字注音】工作表之【台語音標】欄位（於【漢字】儲存格上方一列（row - 1））;
            並在【漢字】儲存格下方一列（row + 1）填入【漢字標音】。
        """
        # 取得本函式所需之【選項】參數
        wb = self.program.wb
        piau_im_huat = self.program.piau_im_huat
        piau_im = self.program.piau_im
        try:
            # 取得【來源工作表】（人工標音字庫）
            source_sheet = wb.sheets[source_sheet_name]
            # 取得【目標工作表】（漢字注音）
            target_sheet = wb.sheets[target_sheet_name]
            # # 建立【標音字庫】查詢表（dict）
            # piau_im_ji_khoo_dict  = self.piau_im_ji_khoo_dict
            # 取得【來源工作表】：【標音字庫】查詢表（dict）
            source_dict_sheet_name = source_sheet_name
            source_dict = self.get_piau_im_dict_by_name(sheet_name=source_sheet_name)
            target_dict_sheet_name = "標音字庫"
            target_dict = self.get_piau_im_dict_by_name(sheet_name=target_dict_sheet_name)
        except Exception as e:
            logging_exc_error("找不到工作表！", e)
            return EXIT_CODE_INVALID_INPUT

        # -------------------------------------------------------------------------
        # 在【人工標音字庫】工作表中，逐列讀取資料進行處理：【校正音標】欄（C）有填音標者，
        # 將【校正音標】正規化為 TLPA+ 格式，並更新【台語音標】欄（B）；
        # 並依據【座標】欄（D）內容，將【校正音標】填入【漢字注音】工作表中相對應之【台語音標】儲存格，
        # 以及使用【校正音標】轉換後之【漢字標音】填入【漢字注音】工作表中相對應之【漢字標音】儲存格。
        # -------------------------------------------------------------------------
        row = 2  # 從第 2 列開始（跳過標題列）
        while True:
            han_ji = source_sheet.range(f"A{row}").value  # 讀取 A 欄（漢字）
            if not han_ji:  # 若 A 欄為空，則結束迴圈
                break

            # 取得原始【台語音標】並轉換為 TLPA+ 格式
            org_tai_gi_im_piau = source_sheet.range(f"B{row}").value
            if org_tai_gi_im_piau == "N/A" or not org_tai_gi_im_piau:  # 若【台語音標】欄為空，則結束迴圈
                row += 1
                continue
            if org_tai_gi_im_piau and kam_si_u_tiau_hu(org_tai_gi_im_piau):
                tlpa_im_piau = tng_im_piau(org_tai_gi_im_piau)  # 將【音標】使用之【拼音字母】轉換成【TLPA拼音字母】；【音標調符】仍保持
                tlpa_im_piau = tng_tiau_ho(tlpa_im_piau).lower()  # 將【音標調符】轉換成【數值調號】
            else:
                tlpa_im_piau = org_tai_gi_im_piau  # 若非帶調符音標，則直接使用原音標

            # 讀取【缺字表】中【座標】欄（D 欄）的內容
            # 欄中內容可能含有多組座標，如 "(5, 17); (33, 8); (77, 5)"，表【漢字注音】工作表中有多處需要更新
            hau_ziann_im_piau = tlpa_im_piau  # 預設【校正音標】為 TLPA+ 格式
            coordinates_str = source_sheet.range(f"D{row}").value
            print(f"{row - 1}. (A{row}) 【{han_ji}】==> {coordinates_str} ： 台語音標：{org_tai_gi_im_piau}, 校正音標：{hau_ziann_im_piau}\n")

            # 將【座標】欄位內容解析成 (row, col) 座標：此座標指向【漢字注音】工作表中之【漢字】儲存格位置
            # tai_gi_im_piau = tlpa_im_piau
            tai_gi_im_piau = hau_ziann_im_piau  # 使用【校正音標】填入【漢字注音】工作表之【台語音標】欄位
            if coordinates_str:
                # 利用正規表達式解析所有形如 (row, col) 的座標
                coordinate_tuples = re.findall(r"\((\d+)\s*,\s*(\d+)\)", coordinates_str)
                for tup in coordinate_tuples:
                    try:
                        r_coord = int(tup[0])
                        c_coord = int(tup[1])
                    except ValueError:
                        continue  # 若轉換失敗，跳過該組座標

                    han_ji_cell = (r_coord, c_coord)  # 漢字儲存格座標

                    # 根據說明，【台語音標】應填入漢字儲存格上方一列 (row - 1)，相同欄位
                    target_row = r_coord - 1
                    tai_gi_im_piau_cell = (target_row, c_coord)

                    # 將【校正音標】填入【漢字注音】工作表漢字之【台語音標】儲存格
                    target_sheet.range(tai_gi_im_piau_cell).value = tai_gi_im_piau
                    excel_address = target_sheet.range(tai_gi_im_piau_cell).address
                    excel_address = excel_address.replace("$", "")  # 去除 "$" 符號
                    print(f"   台語音標：【{tai_gi_im_piau}】，填入【漢字注音】工作表之 {excel_address} 儲存格 = {tai_gi_im_piau_cell}")

                    # 轉換【台語音標】，取得【漢字標音】
                    han_ji_piau_im = tlpa_tng_han_ji_piau_im(
                        piau_im=piau_im,
                        piau_im_huat=piau_im_huat,
                        tai_gi_im_piau=tai_gi_im_piau,
                    )

                    # 將【漢字標音】填入【漢字注音】工作表，【漢字】儲存格下之【漢字標音】儲存格（即：row + 1)
                    target_row = r_coord + 1
                    han_ji_piau_im_cell = (target_row, c_coord)

                    # 將【校正音標】填入【漢字注音】工作表漢字之【台語音標】儲存格
                    target_sheet.range(han_ji_piau_im_cell).value = han_ji_piau_im
                    excel_address = target_sheet.range(han_ji_piau_im_cell).address
                    excel_address = excel_address.replace("$", "")  # 去除 "$" 符號
                    print(f"   漢字標音：【{han_ji_piau_im}】，填入【漢字注音】工作表之 {excel_address} 儲存格 = {han_ji_piau_im_cell}\n")

                    # 將【漢字注音】工作表之【漢字】儲存格之底色，重置為【無底色】
                    target_sheet.range(han_ji_cell).color = None

                    # 更新【標音字庫】工作表之資料紀錄
                    hau_ziann_im_piau_to_be = "N/A" if hau_ziann_im_piau == "" else hau_ziann_im_piau
                    self.tiau_zing_piau_im_ji_khoo_dict(
                        han_ji=han_ji,
                        tai_gi_im_piau=org_tai_gi_im_piau,
                        hau_ziann_im_piau=hau_ziann_im_piau_to_be,
                        coordinate=(r_coord, c_coord),
                    )

                    # 在【標音字庫】工作表中，更新該筆資料之座標清單，移除目前處理的座標
                    self.remove_coordinate_from_piau_im_ji_khoo_dict(
                        han_ji=han_ji,
                        tai_gi_im_piau=tai_gi_im_piau,
                        row=r_coord,
                        col=c_coord,
                    )

            row += 1  # 讀取下一列

        # 依據 Dict 內容，更新來源：【人工標音字庫】工作表；目標：【標音字庫】工作表
        if row > 2:
            source_dict.write_to_excel_sheet(wb, sheet_name=source_dict_sheet_name)
            target_dict.write_to_excel_sheet(wb, sheet_name=target_dict_sheet_name)
            return EXIT_CODE_SUCCESS
        else:
            logging_warning(msg=f"【{source_sheet_name}】工作表內，無任何資料，略過後續處理作業。")
            return EXIT_CODE_INVALID_INPUT

    def jin_kang_piau_im_cu_han_ji_piau_im(self, jin_kang_piau_im: str) -> Tuple[str, str]:
        """
        自【人工標音】儲存格，取：【台語音標】/【方音符號】，並轉換成【漢字標音】。
        """
        piau_im = self.program.piau_im
        piau_im_huat = self.program.piau_im_huat

        if "〔" in jin_kang_piau_im and "〕" in jin_kang_piau_im:
            # 將人工輸入的〔台語音標〕轉換成【方音符號】
            im_piau = jin_kang_piau_im.split("〔")[1].split("〕")[0]
            tai_gi_im_piau = convert_tl_with_tiau_hu_to_tlpa(im_piau)
            # 依使用者指定之【標音方法】，將【台語音標】轉換成其所需之【漢字標音】
            han_ji_piau_im = tlpa_tng_han_ji_piau_im(
                piau_im=piau_im,
                piau_im_huat=piau_im_huat,
                tai_gi_im_piau=tai_gi_im_piau,
            )
        elif "【" in jin_kang_piau_im and "】" in jin_kang_piau_im:
            # 將人工輸入的【方音符號】轉換成【台語音標】
            han_ji_piau_im = jin_kang_piau_im.split("【")[1].split("】")[0]
            siann, un, tiau = split_hong_im_hu_ho(han_ji_piau_im)
            # 依使用者指定之【標音方法】，將【台語音標】轉換成其所需之【漢字標音】
            tai_gi_im_piau = piau_im.hong_im_tng_tai_gi_im_piau(siann=siann, un=un, tiau=tiau)["台語音標"]
        else:
            # 將人工輸入的【台語音標】，解構為【聲母】、【韻母】、【聲調】
            tai_gi_im_piau = convert_tl_with_tiau_hu_to_tlpa(jin_kang_piau_im)
            # 依指定之【標音方法】，將【台語音標】轉換成其所需之【漢字標音】
            han_ji_piau_im = tlpa_tng_han_ji_piau_im(
                piau_im=piau_im,
                piau_im_huat=piau_im_huat,
                tai_gi_im_piau=tai_gi_im_piau,
            )

        return tai_gi_im_piau, han_ji_piau_im

    def get_han_ji_coordinate_by_row_and_col(self, row: int, col: int) -> tuple[int, int]:
        """
        依據指定之列號、欄號，計算【漢字】儲存格座標。
        Args:
            row: 列號
            col: 欄號
        Returns:
            tuple[int, int]: 漢字儲存格座標 (row, col)
        """
        program = self.program
        # 計算所屬【列群】編號
        line_group_index = (row - program.line_start_row) // program.ROWS_PER_LINE
        # line_no = line_group_index + 1  # 第 n 行
        line_no = line_group_index  # 第 n 行
        # 計算【漢字】所在列號
        han_ji_row = program.line_start_row + (line_no * program.ROWS_PER_LINE) + program.han_ji_row_offset

        # print(f"目前活動儲存格位置：({row}, {col})，對應漢字儲存格位置：({han_ji_row}, {col})")
        return han_ji_row, col

    def get_han_ji_coordinate_by_active_cell(self, sheet) -> tuple[int, int]:
        """
        取得目前工作表中【活動儲存格】之【漢字】儲存格座標。
        Args:
            sheet: 工作表物件
        Returns:
            tuple[int, int]: 漢字儲存格座標 (row, col)
        """
        program = self.program
        active_cell = sheet.api.Application.ActiveCell
        active_row = active_cell.Row
        active_col = active_cell.Column

        # 計算所屬【列群】編號
        line_group_index = (active_row - program.line_start_row) // program.ROWS_PER_LINE
        line_no = line_group_index + 1  # 第 n 行
        # 計算【漢字】所在列號
        han_ji_row = program.line_start_row + (line_no * program.ROWS_PER_LINE) + program.han_ji_row_offset

        print(f"目前活動儲存格位置：({active_row}, {active_col})，對應漢字儲存格位置：({han_ji_row}, {active_col})")
        return han_ji_row, active_col

    def check_coordinate_exists(
        self,
        row: int,
        col: int,
        coord_list,
    ) -> bool:
        """
        檢查指定座標是否存在於座標列表中。
        Args:
            row (int): 要檢查的列號
            col (int): 要檢查的欄號
            coord_list: 座標列表（可以是 list 或 str）
        Returns:
            bool: 如果座標存在則返回 True，否則返回 False
        """
        # 如果是字串格式，先解析成 list
        if isinstance(coord_list, str):
            # coord_str = '(61, 13); (69, 8); (89, 13); (125, 11); (125, 16)'
            coordinate_tuples = re.findall(r"\((\d+)\s*,\s*(\d+)\)", coord_list)
            coordinate_list = [(int(r), int(c)) for r, c in coordinate_tuples]
        else:
            # 已經是 list 格式：[(61, 13), (69, 8), (89, 13), (125, 11), (125, 16)]
            coordinate_list = coord_list

        # 判斷是否存在
        coordinate = (row, col)
        exists = coordinate in coordinate_list

        # print(f"座標 {coordinate} 存在: {exists}")  # True
        # print(f"所有座標: {coordinate_list}")
        return exists

    def convert_string_to_coordinates_list(self, coord_str: str) -> list[tuple[int, int]]:
        """
        將座標字串轉換為座標列表。
        Args:
            coord_str (str): 座標字串，格式如 "(1, 2); (3, 4)"
        Returns:
            list[tuple[int, int]]: 座標列表
        """
        coordinates = []
        if coord_str:
            coords_list = coord_str.split("; ")
            for coord in coords_list:
                coord = coord.strip("()")
                row_col = tuple(map(int, coord.split(", ")))
                coordinates.append(row_col)
        return coordinates

    def convert_string_coordinates_to_tuples(self, coord_str: str) -> list[tuple[int, int]]:
        """
        將座標字串轉換為座標元組列表。
        Args:
            coord_str (str): 座標字串，格式如 "(1, 2); (3, 4)"
        Returns:
            list[tuple[int, int]]: 座標元組列表
        """
        coordinates = []
        if coord_str:
            coords_list = coord_str.split("; ")
            for coord in coords_list:
                coord = coord.strip("()")
                row_col = tuple(map(int, coord.split(", ")))
                coordinates.append(row_col)
        return coordinates

    def _process_sheet(self, sheet, show_cell_address: bool = False):
        """處理整個工作表"""
        # 初始化變數
        config = self.program
        total_lines = config.TOTAL_LINES
        rows_per_line = config.ROWS_PER_LINE
        line_start_row = config.line_start_row
        # start_row = line_start_row + 2  # 調整為實際起始列
        # end_row = start_row + (config.TOTAL_LINES * config.ROWS_PER_LINE)
        start_col = config.start_col
        end_col = config.end_col
        han_ji_row_offset = config.han_ji_row_offset

        # --------------------------------------------------------------------------
        # 處理作用中列(row)的所有儲存格
        # --------------------------------------------------------------------------
        active_cell = sheet.range(f"{xw.utils.col_name(start_col)}{line_start_row}")
        active_cell.select()

        is_eof = False
        for line_no in range(1, total_lines + 1):
            # 檢查是否到達結尾
            if is_eof or line_no > total_lines:
                break

            # 顯示目前處理【第 n 行】
            self._show_separtor_line(f"處理第 {line_no} 行...")

            # 調整 row 值至【漢字】儲存格所在列
            # （每【行（line）】由 4【列（row）】所構成，漢字在第 3 列：5, 9, 13, ... ）
            row = line_start_row + (line_no - 1) * rows_per_line + han_ji_row_offset

            # ----------------------------------------------------------------------
            # 處理列中所有欄(col)儲存格
            # ----------------------------------------------------------------------
            for c in range(start_col, end_col + 1):
                # 將目前處理之儲存格，設為作用中儲存格
                row = row
                col = c
                active_cell = sheet.range((row, col))
                active_cell.select()

                # 顯示正要處理的儲存格座標位置
                if show_cell_address:
                    print("-" * 80)
                    print(f"儲存格：{xw.utils.col_name(col)}{row}（{row}, {col}）")

                # ------------------------------------------------------------------
                # 處理儲存格
                # ------------------------------------------------------------------
                # status_code:
                # 0 = 儲存格內容為：漢字
                # 1 = 儲存格內容為：文字終結符號
                # 2 = 儲存格內容為：換行符號
                # 3 = 儲存格內容為：空白、標點符號等非漢字字元
                status_code = 0
                status_code = self._process_cell(active_cell)

                # 檢查是否需因：換行、文章終結，而跳出內層迴圈
                if status_code == 1:
                    is_eof = True
                    break
                elif status_code == 2:
                    break

        # 將字庫 dict 回存 Excel 工作表
        self.save_all_piau_im_ji_khoo_dicts()


# =========================================================================
# 本程式主要處理作業程序
# =========================================================================
def process(wb, args) -> int:
    """
    更新【漢字注音】表中【台語音標】儲存格的內容，依據【標音字庫】中的【校正音標】欄位進行更新，並將【校正音標】覆蓋至原【台語音標】。
    Args:
        wb: Excel Workbook 物件
        args: 命令列參數

    Returns:
        處理結果代碼
    """
    # ------------------------------------------------------------------------------
    # 作業初始化
    # ------------------------------------------------------------------------------
    logging_process_step("<=========== 作業開始！==========>")

    try:
        # --------------------------------------------------------------------------
        # 初始化 process config
        # --------------------------------------------------------------------------
        program = Program(wb, args, hanji_piau_im_sheet_name="漢字注音")

        # 建立儲存格處理器
        # xls_cell = ExcelCell(program=program)
        xls_cell = ExcelCell(
            program=program,
            new_jin_kang_piau_im_ji_khoo_sheet=False,
            new_piau_im_ji_khoo_sheet=False,
            new_khuat_ji_piau_sheet=False,
        )
    except Exception as e:
        logging_exc_error(msg="處理作業異常！", error=e)
        return EXIT_CODE_PROCESS_FAILURE

    # --------------------------------------------------------------------------
    # 作業處理中
    # --------------------------------------------------------------------------
    try:
        # 處理工作表
        sheet_name = "漢字注音"
        sheet = wb.sheets[sheet_name]
        sheet.activate()

        # 逐列處理
        xls_cell._process_sheet(sheet=sheet)

    except Exception as e:
        logging_exc_error(msg="處理作業異常！", error=e)
        return EXIT_CODE_PROCESS_FAILURE

    # --------------------------------------------------------------------------
    # 處理作業結束
    # --------------------------------------------------------------------------
    print("\n")
    logging_process_step("<=========== 作業結束！==========>")
    return EXIT_CODE_SUCCESS


# =========================================================================
# 主程式
# =========================================================================
def main(args) -> int:
    # =========================================================================
    # (0) 程式初始化
    # =========================================================================
    # 取得專案根目錄。
    current_file_path = Path(__file__).resolve()
    project_root = current_file_path.parent
    # 取得程式名稱
    program_name = current_file_path.stem

    # =========================================================================
    # (1) 開始執行程式
    # =========================================================================
    logging_process_step(f"《========== 程式開始執行：{program_name} ==========》")
    logging_process_step(f"專案根目錄為: {project_root}")

    # =========================================================================
    # (2) 設定【作用中活頁簿】：偵測及獲取 Excel 已開啟之活頁簿檔案。
    # =========================================================================
    # 取得【作用中活頁簿】
    wb = None
    try:
        wb = xw.apps.active.books.active  # 取得 Excel 作用中的活頁簿檔案
    except Exception as e:
        msg = "無法找到作用中的 Excel 工作簿！"
        logging_exception(msg=msg, error=e)
        return EXIT_CODE_NO_FILE

    # 若無法取得【作用中活頁簿】，則因無法繼續作業，故返回【作業異常終止代碼】結束。
    if not wb:
        return EXIT_CODE_NO_FILE

    # =========================================================================
    # (3) 執行【處理作業】
    # =========================================================================
    try:
        exit_code = process(wb, args)
    except Exception as e:
        msg = f"作業程序發生異常，終止執行：{program_name}"
        logging_exception(msg=msg, error=e)
        return EXIT_CODE_PROCESS_FAILURE

    if exit_code != EXIT_CODE_SUCCESS:
        msg = f"處理作業發生異常，終止程式執行：{program_name}（處理作業程序，返回失敗碼）"
        logging_exc_error(msg)
        return EXIT_CODE_PROCESS_FAILURE

    # =========================================================================
    # (4) 儲存檔案
    # =========================================================================
    try:
        # 儲存檔案
        if not Program.save_workbook_as_new_file(wb=wb):
            return EXIT_CODE_SAVE_FAILURE  # 作業異當終止：無法儲存檔案
    except Exception as e:
        logging_exception(msg="儲存檔案失敗！", error=e)
        return EXIT_CODE_SAVE_FAILURE  # 作業異當終止：無法儲存檔案

    # =========================================================================
    # (5) 結束程式
    # =========================================================================
    logging_process_step(f"《========== 程式終止執行：{program_name} ==========》")
    return EXIT_CODE_SUCCESS


# =============================================================================
# 測試程式
# =============================================================================
def test_01():
    """
    測試程式主要作業流程
    """
    print("\n\n")
    print("=" * 100)
    print("執行測試：test_01()")
    # 執行主要作業流程
    return EXIT_CODE_SUCCESS


# =============================================================================
# 程式作業模式切換
# =============================================================================
if __name__ == "__main__":
    import argparse
    import sys

    # 解析命令行參數
    parser = argparse.ArgumentParser(
        description="缺字表修正後續作業程式",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
使用範例：
  python a000.py          # 執行一般模式
  python a000.py -new     # 建立新的字庫工作表
  python a000.py -test    # 執行測試模式
""",
    )
    parser.add_argument(
        "--test",
        action="store_true",
        help="執行測試模式",
    )
    parser.add_argument(
        "--new",
        action="store_true",
        help="建立新的標音字庫工作表",
    )
    args = parser.parse_args()

    if args.test:
        # 執行測試
        test_01()
    else:
        # 從 Excel 呼叫
        exit_code = main(args)
        if exit_code != EXIT_CODE_SUCCESS:
            print(f"程式異常終止，返回代碼：{exit_code}")
            sys.exit(exit_code)
