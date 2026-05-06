import datetime
import json
import os
import sqlite3
import sys
import tempfile
from pathlib import Path
import tkinter as tk
from tkinter import filedialog, messagebox

import customtkinter as ctk
from docx import Document
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Pt

try:
    import win32com.client as win32
except Exception:
    win32 = None


def get_resource_path(filename: str) -> Path:
    if getattr(sys, "frozen", False) and hasattr(sys, "_MEIPASS"):
        return Path(sys._MEIPASS) / filename
    return Path(__file__).resolve().parent / filename


def get_app_data_path(filename: str) -> Path:
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent / filename
    return Path(__file__).resolve().parent / filename


TEMPLATE_FILE = get_resource_path("薪資明細表_張月惠.docx")
MAX_ROWS = 11
PDF_FORMAT_CODE = 17
DEFAULT_COMPANY_STAMP_FILE = get_resource_path("公司章.png")
DEFAULT_PERSON_STAMP_FILE = get_resource_path("負責人章.png")
COMPANY_STAMP_SIZE_CM = 3.6
PERSON_STAMP_SIZE_CM = 1.6
DATABASE_FILE = get_app_data_path("salary_history.db")
HISTORY_ROOT_DIR = get_app_data_path("薪資明細表")
PDF_RECORDS_FILE = HISTORY_ROOT_DIR / "pdf_records.json"
UNIFIED_DATA_FILE = get_app_data_path("salary_data.json")

COMMON_PROJECTS = [
    "115年基隆市中正區行政大樓清潔維護工作",
    "114年度臺中管理處辦公大樓環境清潔委託服務工作",
    "115年苗栗縣政府青年創業指揮部及勞動會館清潔委外工作",
    "114年度中部航務中心辦公場所清潔與綠地維護作業",
    "臺中高等行政法院環境清潔維護勞務採購案",
    "114年第一大隊機動中隊清潔勞務委外",
]

EXCLUDED_PROJECTS = {"崇實自助里活動中心清潔"}

DEFAULT_ITEMS_A = [
    "底薪",
    "伙食津貼",
    "全勤獎金",
    "職務津貼",
    "",
    "",
    "",
    "",
    "",
    "",
    "",
]

DEFAULT_ITEMS_B = [
    "平日加班費",
    "休假日加班費",
    "休息日加班費",
    "代墊材料費",
    "",
    "",
    "",
    "",
    "",
    "",
    "",
]

DEFAULT_ITEMS_C = [
    "勞保費",
    "健保費",
    "職工福利金",
    "勞工自願提繳退休金",
    "事假",
    "病假",
    "",
    "",
    "",
    "",
    "",
]


def parse_amount(raw: str, strict: bool = False) -> int:
    text = (raw or "").strip().replace(",", "")
    if not text:
        return 0
    try:
        return int(float(text))
    except ValueError:
        if strict:
            raise
        return 0


def format_amount(value: int) -> str:
    return f"{value:,}"


def set_cell_text(cell, text: str) -> None:
    cell.text = text
    cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
    for paragraph in cell.paragraphs:
        paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER


def set_paragraph_text(paragraph, text: str) -> None:
    paragraph.text = text


def set_paragraph_size_and_alignment(paragraph, size_pt: int, alignment) -> None:
    paragraph.alignment = alignment
    for run in paragraph.runs:
        run.font.size = Pt(size_pt)


def cm_to_points(cm_value: float) -> float:
    return cm_value * 28.3464567


class SalarySlipApp(ctk.CTk):
    def __init__(self):
        super().__init__()
        self._recalc_after_id = None
        self._suspend_auto_recalc = False
        self._unified_data_cache = None
        self._rows_cache_dirty = True
        self._rows_cache_all = []
        self.title("薪資明細表自動產生程式")
        self.geometry("1320x860")
        self.minsize(1180, 760)
        ctk.set_appearance_mode("System")
        ctk.set_default_color_theme("blue")
        self._init_database()

        self._build_ui()
        self._refresh_employee_values()
        # 將舊資料同步延後到視窗顯示後，避免啟動初期卡頓。
        self.after(60, self._run_initial_data_sync)
        # 套用兩次可避免部分環境在啟動後又被還原成一般視窗。
        self.after(10, self._apply_startup_window_state)
        self.after(250, self._apply_startup_window_state)

    def _run_initial_data_sync(self):
        self._sync_json_records_to_database()
        self._refresh_employee_values()

    def _apply_startup_window_state(self):
        try:
            # Windows 的 zoomed 會最大化且保留工作列可見。
            self.update_idletasks()
            self.state("zoomed")
        except Exception:
            pass

    def _build_ui(self):
        self.grid_columnconfigure(0, weight=0)
        self.grid_columnconfigure(1, weight=1)
        self.grid_rowconfigure(1, weight=1)

        sidebar = ctk.CTkFrame(self, width=340)
        sidebar.grid(row=0, column=0, rowspan=3, sticky="nsew", padx=(16, 8), pady=(16, 16))
        sidebar.grid_propagate(False)
        sidebar.grid_columnconfigure(0, weight=1)
        sidebar.grid_rowconfigure(2, weight=1)

        top_frame = ctk.CTkFrame(self)
        top_frame.grid(row=0, column=1, sticky="ew", padx=(8, 16), pady=(16, 8))
        for col in range(6):
            top_frame.grid_columnconfigure(col, weight=1)

        now = datetime.date.today()

        self.company_var = tk.StringVar(value="國煌有限公司")
        self.project_var = tk.StringVar(value=COMMON_PROJECTS[0])
        self.year_var = tk.StringVar(value=str(now.year - 1911))
        self.month_var = tk.StringVar(value=str(now.month))
        self.name_var = tk.StringVar()
        self.employee_pick_var = tk.StringVar(value="")
        self.account_var = tk.StringVar()
        self.need_stamp_var = tk.BooleanVar(value=True)
        self.sidebar_project_var = tk.StringVar(value="")

        ctk.CTkLabel(sidebar, text="標案總覽", font=ctk.CTkFont(size=18, weight="bold")).grid(
            row=0, column=0, sticky="w", padx=12, pady=(10, 6)
        )

        self.sidebar_project_combo = ctk.CTkComboBox(
            sidebar,
            values=self._get_sidebar_projects(),
            variable=self.sidebar_project_var,
            command=self._on_sidebar_project_changed,
        )
        self.sidebar_project_combo.grid(row=1, column=0, sticky="ew", padx=12, pady=(0, 8))

        self.sidebar_list = ctk.CTkScrollableFrame(sidebar)
        self.sidebar_list.grid(row=2, column=0, sticky="nsew", padx=10, pady=(0, 10))

        if not self.sidebar_project_var.get() and self.sidebar_project_combo.cget("values"):
            values = self.sidebar_project_combo.cget("values")
            if values:
                self.sidebar_project_var.set(values[0])
        self._render_sidebar_records()

        self._add_label(top_frame, 0, 0, "公司名稱")
        ctk.CTkEntry(top_frame, textvariable=self.company_var).grid(
            row=1, column=0, sticky="ew", padx=6, pady=(0, 8)
        )

        self._add_label(top_frame, 0, 1, "標案名稱")
        self.project_combo = ctk.CTkComboBox(
            top_frame,
            values=COMMON_PROJECTS,
            variable=self.project_var,
        )
        self.project_combo.grid(row=1, column=1, sticky="ew", padx=6, pady=(0, 8))

        self._add_label(top_frame, 0, 2, "薪資年(民國)")
        year_values = [str(y) for y in range(110, 131)]
        self.year_combo = ctk.CTkComboBox(top_frame, values=year_values, variable=self.year_var)
        self.year_combo.grid(row=1, column=2, sticky="ew", padx=6, pady=(0, 8))

        self._add_label(top_frame, 0, 3, "薪資月")
        month_values = [str(m) for m in range(1, 13)]
        self.month_combo = ctk.CTkComboBox(top_frame, values=month_values, variable=self.month_var)
        self.month_combo.grid(row=1, column=3, sticky="ew", padx=6, pady=(0, 8))

        self._add_label(top_frame, 0, 4, "員工姓名")
        ctk.CTkEntry(top_frame, textvariable=self.name_var).grid(
            row=1, column=4, sticky="ew", padx=6, pady=(0, 8)
        )

        self._add_label(top_frame, 0, 5, "入帳帳號")
        ctk.CTkEntry(top_frame, textvariable=self.account_var).grid(
            row=1, column=5, sticky="ew", padx=6, pady=(0, 8)
        )

        stamp_frame = ctk.CTkFrame(top_frame)
        stamp_frame.grid(row=2, column=0, columnspan=6, sticky="ew", padx=6, pady=(0, 8))
        stamp_frame.grid_columnconfigure(0, weight=0)

        ctk.CTkCheckBox(
            stamp_frame,
            text="使用印章",
            variable=self.need_stamp_var,
            command=self._on_stamp_option_changed,
        ).grid(row=0, column=0, sticky="w", padx=(8, 6), pady=6)

        history_frame = ctk.CTkFrame(top_frame)
        history_frame.grid(row=3, column=0, columnspan=6, sticky="ew", padx=6, pady=(0, 8))
        history_frame.grid_columnconfigure(1, weight=1)

        ctk.CTkLabel(history_frame, text="歷史員工").grid(row=0, column=0, sticky="w", padx=8, pady=6)
        self.employee_combo = ctk.CTkComboBox(
            history_frame,
            values=[""],
            variable=self.employee_pick_var,
            command=self._on_employee_selected,
        )
        self.employee_combo.grid(row=0, column=1, sticky="ew", padx=6, pady=6)

        ctk.CTkButton(
            history_frame,
            text="儲存員工資料",
            width=120,
            command=self.save_employee_profile,
        ).grid(row=0, column=2, sticky="e", padx=6, pady=6)

        ctk.CTkButton(
            history_frame,
            text="刪除員工資料",
            width=120,
            fg_color="#C0392B",
            hover_color="#A93226",
            command=self.delete_employee_profile,
        ).grid(row=0, column=3, sticky="e", padx=6, pady=6)

        ctk.CTkButton(
            history_frame,
            text="載入預設空薪資明細表",
            width=190,
            command=self.load_default_empty_slip,
        ).grid(row=0, column=4, sticky="e", padx=(6, 8), pady=6)

        self._on_stamp_option_changed()

        middle_frame = ctk.CTkFrame(self)
        middle_frame.grid(row=1, column=1, sticky="nsew", padx=(8, 16), pady=8)
        middle_frame.grid_columnconfigure(0, weight=1)
        middle_frame.grid_rowconfigure(0, weight=1)

        scroll = ctk.CTkScrollableFrame(middle_frame)
        scroll.grid(row=0, column=0, sticky="nsew", padx=6, pady=6)
        for col in range(3):
            scroll.grid_columnconfigure(col, weight=1)

        self.agreed_entries, self.agreed_subtotal_var = self._build_item_block(
            scroll, 0, "約定薪資結構", DEFAULT_ITEMS_A, "小計(A)"
        )
        self.extra_entries, self.extra_subtotal_var = self._build_item_block(
            scroll, 1, "非固定支付項目", DEFAULT_ITEMS_B, "小計(B)"
        )
        self.deduct_entries, self.deduct_subtotal_var = self._build_item_block(
            scroll, 2, "應代扣項目", DEFAULT_ITEMS_C, "小計(C)"
        )

        self.net_var = tk.StringVar(value="0")
        net_frame = ctk.CTkFrame(scroll)
        net_frame.grid(row=1, column=2, sticky="ew", padx=8, pady=(2, 8))
        net_frame.grid_columnconfigure(0, weight=1)

        ctk.CTkLabel(
            net_frame,
            text="實領金額\n(A)+(B)-(C)",
            justify="center",
            anchor="center",
            font=ctk.CTkFont(size=14, weight="bold"),
        ).grid(row=0, column=0, sticky="ew", padx=8, pady=(8, 2))
        ctk.CTkLabel(
            net_frame,
            textvariable=self.net_var,
            anchor="center",
            font=ctk.CTkFont(size=18, weight="bold"),
        ).grid(row=1, column=0, sticky="ew", padx=8, pady=(0, 10))

        # 金額輸入即時觸發重算，不需要額外按鈕才更新。
        self._bind_auto_recalc(self.agreed_entries)
        self._bind_auto_recalc(self.extra_entries)
        self._bind_auto_recalc(self.deduct_entries)

        bottom_frame = ctk.CTkFrame(self)
        bottom_frame.grid(row=2, column=1, sticky="ew", padx=(8, 16), pady=(8, 16))

        gen_word_btn = ctk.CTkButton(bottom_frame, text="生成 Word", command=self.generate_word)
        gen_word_btn.pack(side="left", padx=8, pady=8)

        gen_pdf_btn = ctk.CTkButton(bottom_frame, text="生成 PDF", command=self.generate_pdf)
        gen_pdf_btn.pack(side="left", padx=8, pady=8)

        self.calculate_totals()

    def _add_label(self, parent, row: int, col: int, text: str):
        ctk.CTkLabel(parent, text=text).grid(row=row, column=col, sticky="w", padx=6, pady=(8, 2))

    def _on_stamp_option_changed(self):
        # 印章已內嵌在 exe 中，僅需切換是否使用。
        pass

    def _init_database(self):
        UNIFIED_DATA_FILE.parent.mkdir(parents=True, exist_ok=True)
        if not UNIFIED_DATA_FILE.exists():
            self._save_unified_data({"version": 1, "records": []})

    def _load_unified_data(self):
        if self._unified_data_cache is not None:
            return self._unified_data_cache
        try:
            data = json.loads(UNIFIED_DATA_FILE.read_text(encoding="utf-8"))
        except Exception:
            data = {}
        if not isinstance(data, dict):
            data = {}
        records = data.get("records")
        if not isinstance(records, list):
            records = []
        self._unified_data_cache = {"version": 1, "records": records}
        return self._unified_data_cache

    def _invalidate_rows_cache(self):
        self._rows_cache_dirty = True
        self._rows_cache_all = []

    def _save_unified_data(self, data):
        normalized = {
            "version": 1,
            "records": data.get("records", []) if isinstance(data, dict) else [],
        }
        UNIFIED_DATA_FILE.write_text(json.dumps(normalized, ensure_ascii=False, indent=2), encoding="utf-8")
        self._unified_data_cache = normalized
        self._invalidate_rows_cache()

    def _record_key(self, record):
        return (
            (record.get("employee_name") or "").strip(),
            str(record.get("year") or "").strip(),
            str(record.get("month") or "").strip(),
        )

    def _normalize_record(self, record):
        project = (record.get("project") or record.get("project_name") or "").strip()
        employee_name = (record.get("employee_name") or "").strip()
        year = str(record.get("year") or "").strip()
        month = str(record.get("month") or "").strip()
        if not employee_name or not year or not month or not project or project in EXCLUDED_PROJECTS:
            return None

        items = record.get("items")
        if not isinstance(items, dict):
            raw_items = record.get("items_json")
            if isinstance(raw_items, str):
                try:
                    items = json.loads(raw_items)
                except Exception:
                    items = {"A": [], "B": [], "C": []}
            else:
                items = {"A": [], "B": [], "C": []}

        return {
            "employee_name": employee_name,
            "year": year,
            "month": month,
            "company": (record.get("company") or record.get("company_name") or "").strip(),
            "project": project,
            "account": (record.get("account") or "").strip(),
            "use_stamp": 1 if bool(record.get("use_stamp", 1)) else 0,
            "items": items,
            "updated_at": (record.get("updated_at") or datetime.datetime.now().isoformat(timespec="seconds")),
        }

    def _refresh_employee_values(self):
        data = self._load_unified_data()
        names = sorted({(r.get("employee_name") or "").strip() for r in data["records"] if (r.get("employee_name") or "").strip()})
        self.employee_combo.configure(values=names if names else [""])

        if hasattr(self, "sidebar_project_combo"):
            current_selected = self.sidebar_project_var.get().strip()
            sidebar_projects = self._get_sidebar_projects()
            self.sidebar_project_combo.configure(values=sidebar_projects)
            if current_selected and current_selected in sidebar_projects:
                self.sidebar_project_var.set(current_selected)
            elif sidebar_projects:
                self.sidebar_project_var.set(sidebar_projects[0])
        self._render_sidebar_records()

    def _get_sidebar_projects(self):
        projects = [p for p in COMMON_PROJECTS if p not in EXCLUDED_PROJECTS]

        data = self._load_unified_data()
        for row in data["records"]:
            project_name = (row.get("project") or "").strip()
            if project_name and project_name not in EXCLUDED_PROJECTS and project_name not in projects:
                projects.append(project_name)
        return projects if projects else [""]

    def _load_pdf_json_records(self):
        if not PDF_RECORDS_FILE.exists():
            return []
        try:
            data = json.loads(PDF_RECORDS_FILE.read_text(encoding="utf-8"))
        except Exception:
            return []
        if isinstance(data, list):
            return data
        return []

    def _sync_json_records_to_database(self):
        data = self._load_unified_data()
        existing = {self._record_key(r): r for r in data["records"]}

        # 先匯入舊 SQLite 資料，保留既有編輯成果。
        if DATABASE_FILE.exists():
            try:
                with sqlite3.connect(DATABASE_FILE) as conn:
                    rows = conn.execute(
                        """
                        SELECT employee_name, year, month, company, project, account, use_stamp, items_json, created_at
                        FROM salary_records
                        """
                    ).fetchall()
                for row in rows:
                    normalized = self._normalize_record(
                        {
                            "employee_name": row[0],
                            "year": row[1],
                            "month": row[2],
                            "company": row[3],
                            "project": row[4],
                            "account": row[5],
                            "use_stamp": row[6],
                            "items_json": row[7],
                            "updated_at": row[8],
                        }
                    )
                    if normalized is None:
                        continue
                    key = self._record_key(normalized)
                    if key not in existing:
                        existing[key] = normalized
            except Exception:
                pass

        # 再匯入歷史 json，僅補缺不覆蓋。
        for record in self._load_pdf_json_records():
            normalized = self._normalize_record(record)
            if normalized is None:
                continue
            key = self._record_key(normalized)
            if key not in existing:
                existing[key] = normalized

        data["records"] = list(existing.values())
        self._save_unified_data(data)

    def _on_sidebar_project_changed(self, _):
        selected = self.sidebar_project_var.get().strip()
        if selected:
            self.project_var.set(selected)
        self._render_sidebar_records()

    def _filter_project_match(self, project_text: str, selected_project: str) -> bool:
        p = (project_text or "").strip()
        s = (selected_project or "").strip()
        if not s:
            return True
        return (s in p) or (p in s)

    def _clear_sidebar_records(self):
        for child in self.sidebar_list.winfo_children():
            child.destroy()

    def _load_db_records_for_project(self, selected_project: str):
        if self._rows_cache_dirty:
            data = self._load_unified_data()
            rows = []
            for record in data["records"]:
                rows.append(
                    (
                        record.get("employee_name") or "",
                        str(record.get("year") or ""),
                        str(record.get("month") or ""),
                        record.get("project") or "",
                        record.get("account") or "",
                        record.get("company") or "",
                        1 if bool(record.get("use_stamp", 1)) else 0,
                        json.dumps(record.get("items") or {"A": [], "B": [], "C": []}, ensure_ascii=False),
                    )
                )
            rows.sort(
                key=lambda x: (
                    int(x[1]) if str(x[1]).isdigit() else -1,
                    int(x[2]) if str(x[2]).isdigit() else -1,
                    x[0],
                ),
                reverse=True,
            )
            self._rows_cache_all = rows
            self._rows_cache_dirty = False

        if not selected_project:
            return list(self._rows_cache_all)

        return [r for r in self._rows_cache_all if self._filter_project_match(r[3], selected_project)]

    def _apply_snapshot_to_form(self, row, advance_month: bool):
        _, year, month, project, account, company, use_stamp, items_json = row
        if advance_month:
            next_year, next_month = self._advance_roc_month(year, month)
            self.year_var.set(next_year)
            self.month_var.set(next_month)
        else:
            self.year_var.set(year)
            self.month_var.set(month)

        self.project_var.set(project)
        self.account_var.set(account)
        self.company_var.set(company)
        self.need_stamp_var.set(bool(use_stamp))

        items = json.loads(items_json)
        self._set_rows_from_payload(self.agreed_entries, items.get("A", []))
        self._set_rows_from_payload(self.extra_entries, items.get("B", []))
        self._set_rows_from_payload(self.deduct_entries, items.get("C", []))
        self.calculate_totals()

    def _handle_sidebar_db_pick(self, employee_name: str, row):
        self.name_var.set(employee_name)
        self.employee_pick_var.set(employee_name)
        self._apply_snapshot_to_form(row, advance_month=False)

    def _render_sidebar_records(self):
        if not hasattr(self, "sidebar_list"):
            return

        self._clear_sidebar_records()
        selected_project = self.sidebar_project_var.get().strip()

        ctk.CTkLabel(self.sidebar_list, text="員工紀錄", font=ctk.CTkFont(size=14, weight="bold")).pack(
            anchor="w", padx=6, pady=(4, 2)
        )
        db_records = self._load_db_records_for_project(selected_project)
        if not db_records:
            ctk.CTkLabel(self.sidebar_list, text="(無資料)").pack(anchor="w", padx=10, pady=(0, 6))
        else:
            for row in db_records:
                employee_name = row[0]
                y, m = row[1], row[2]
                ctk.CTkButton(
                    self.sidebar_list,
                    text=f"{employee_name} ({y}/{m})",
                    anchor="w",
                    command=lambda n=employee_name, r=row: self._handle_sidebar_db_pick(n, r),
                ).pack(fill="x", padx=6, pady=2)

    def _upsert_employee_profile(self):
        # 目前以「員工+年月」快照為主，員工主檔由最新快照推導，不需獨立寫入。
        return

    def _collect_items_payload(self):
        def collect_rows(rows):
            payload_rows = []
            for item_var, amount_var in rows:
                payload_rows.append(
                    {
                        "name": item_var.get().strip(),
                        "amount": amount_var.get().strip(),
                    }
                )
            return payload_rows

        return {
            "A": collect_rows(self.agreed_entries),
            "B": collect_rows(self.extra_entries),
            "C": collect_rows(self.deduct_entries),
        }

    def _save_current_snapshot(self):
        name = self.name_var.get().strip()
        if not name:
            return

        self._upsert_employee_profile()

        normalized = self._normalize_record(
            {
                "employee_name": name,
                "year": self.year_var.get().strip(),
                "month": self.month_var.get().strip(),
                "company": self.company_var.get().strip(),
                "project": self.project_var.get().strip(),
                "account": self.account_var.get().strip(),
                "use_stamp": 1 if self.need_stamp_var.get() else 0,
                "items": self._collect_items_payload(),
                "updated_at": datetime.datetime.now().isoformat(timespec="seconds"),
            }
        )
        if normalized is None:
            return

        data = self._load_unified_data()
        key = self._record_key(normalized)
        replaced = False
        for idx, rec in enumerate(data["records"]):
            if self._record_key(rec) == key:
                data["records"][idx] = normalized
                replaced = True
                break
        if not replaced:
            data["records"].append(normalized)
        self._save_unified_data(data)

        current_project = self.project_var.get().strip()
        if current_project:
            self.sidebar_project_var.set(current_project)
        self._refresh_employee_values()

    def save_employee_profile(self):
        if not self.name_var.get().strip():
            messagebox.showwarning("資料不足", "請先填寫員工姓名。")
            return
        self._save_current_snapshot()
        self.employee_pick_var.set(self.name_var.get().strip())
        messagebox.showinfo("完成", "員工資料已更新，且目前年月快照已儲存（同名同年月會自動更新）。")

    def delete_employee_profile(self):
        name = self.employee_pick_var.get().strip() or self.name_var.get().strip()
        if not name:
            messagebox.showwarning("資料不足", "請先選擇或輸入要刪除的員工姓名。")
            return

        if not messagebox.askyesno("確認刪除", f"確定要刪除員工「{name}」的資料嗎？\n將一併刪除其歷史薪資紀錄。"):
            return

        data = self._load_unified_data()
        data["records"] = [r for r in data["records"] if (r.get("employee_name") or "").strip() != name]
        self._save_unified_data(data)

        self.employee_pick_var.set("")
        self.name_var.set("")
        self.account_var.set("")
        self._refresh_employee_values()
        self._render_sidebar_records()
        messagebox.showinfo("完成", f"員工「{name}」資料已刪除。")

    def _on_employee_selected(self, choice: str):
        selected = (choice or "").strip()
        if not selected:
            return

        rows = [r for r in self._load_db_records_for_project("") if (r[0] or "").strip() == selected]
        row = rows[0] if rows else None
        if not row:
            return
        self.name_var.set(row[0])
        self.account_var.set(row[4])
        self.company_var.set(row[5])
        self.project_var.set(row[3])
        self.need_stamp_var.set(bool(row[6]))

    def _set_rows_from_payload(self, rows, payload_rows):
        prev_suspend = self._suspend_auto_recalc
        self._suspend_auto_recalc = True
        try:
            for idx, (item_var, amount_var) in enumerate(rows):
                data = payload_rows[idx] if idx < len(payload_rows) else {}
                item_var.set((data.get("name") or "").strip())
                amount_var.set((data.get("amount") or "").strip())
        finally:
            self._suspend_auto_recalc = prev_suspend

    def _advance_roc_month(self, year_text: str, month_text: str):
        try:
            year = int(year_text)
            month = int(month_text)
        except ValueError:
            today = datetime.date.today()
            year = today.year - 1911
            month = today.month
        month += 1
        if month > 12:
            month = 1
            year += 1
        return str(year), str(month)

    def load_default_empty_slip(self):
        default_a = [{"name": name, "amount": ""} for name in DEFAULT_ITEMS_A]
        default_b = [{"name": name, "amount": ""} for name in DEFAULT_ITEMS_B]
        default_c = [{"name": name, "amount": ""} for name in DEFAULT_ITEMS_C]

        self.employee_pick_var.set("")
        self.name_var.set("")
        self.account_var.set("")
        self.need_stamp_var.set(True)

        self._set_rows_from_payload(self.agreed_entries, default_a)
        self._set_rows_from_payload(self.extra_entries, default_b)
        self._set_rows_from_payload(self.deduct_entries, default_c)
        self.calculate_totals()
        messagebox.showinfo("完成", "已載入預設空薪資明細表。")

    def _build_item_block(self, parent, col: int, title: str, default_names, subtotal_label: str):
        frame = ctk.CTkFrame(parent)
        frame.grid(row=0, column=col, sticky="nsew", padx=8, pady=8)
        frame.grid_columnconfigure(0, weight=2)
        frame.grid_columnconfigure(1, weight=1)

        ctk.CTkLabel(frame, text=title, font=ctk.CTkFont(size=16, weight="bold")).grid(
            row=0, column=0, columnspan=2, sticky="w", padx=8, pady=(10, 4)
        )
        ctk.CTkLabel(frame, text="項目名稱").grid(row=1, column=0, sticky="w", padx=8)
        ctk.CTkLabel(frame, text="金額").grid(row=1, column=1, sticky="w", padx=8)

        rows = []
        for i in range(MAX_ROWS):
            item_var = tk.StringVar(value=default_names[i] if i < len(default_names) else "")
            amount_var = tk.StringVar()
            tk.Entry(frame, textvariable=item_var, relief="solid", bd=1).grid(
                row=i + 2, column=0, sticky="ew", padx=8, pady=4
            )
            tk.Entry(frame, textvariable=amount_var, relief="solid", bd=1).grid(
                row=i + 2, column=1, sticky="ew", padx=8, pady=4
            )
            rows.append((item_var, amount_var))

        subtotal_var = tk.StringVar(value=f"{subtotal_label}: 0")
        ctk.CTkLabel(
            frame,
            textvariable=subtotal_var,
            anchor="e",
            font=ctk.CTkFont(size=14, weight="bold"),
        ).grid(row=MAX_ROWS + 2, column=0, columnspan=2, sticky="ew", padx=8, pady=(6, 10))

        return rows, subtotal_var

    def _bind_auto_recalc(self, rows):
        for _, amount_var in rows:
            amount_var.trace_add("write", self._on_amount_changed)

    def _on_amount_changed(self, *_):
        if self._suspend_auto_recalc:
            return
        if self._recalc_after_id is not None:
            try:
                self.after_cancel(self._recalc_after_id)
            except Exception:
                pass
        self._recalc_after_id = self.after(80, self._run_debounced_recalc)

    def _run_debounced_recalc(self):
        self._recalc_after_id = None
        self.calculate_totals()

    def _collect_items(self, rows, strict: bool = False):
        data = []
        for item_var, amount_var in rows:
            name = item_var.get().strip()
            amount_raw = amount_var.get().strip()
            if not name and not amount_raw:
                data.append(("", 0, ""))
                continue
            amount = parse_amount(amount_raw, strict=strict)
            data.append((name, amount, format_amount(amount) if amount else ""))
        return data

    def _build_filename_stem(self) -> str:
        name = self.name_var.get().strip() or "未命名"
        project = self.project_var.get().strip() or "未命名標案"
        year = self.year_var.get().strip() or "0"
        month = self.month_var.get().strip() or "0"
        invalid_chars = '<>:"/\\|?*'
        translation = str.maketrans({ch: "_" for ch in invalid_chars})
        safe_project = project.translate(translation).strip(" .") or "未命名標案"
        safe_name = name.translate(translation).strip(" .") or "未命名"
        return f"{safe_project}_{safe_name}_{year}年{month}月"

    def _salary_period_text(self) -> str:
        year = self.year_var.get().strip() or "0"
        month = self.month_var.get().strip() or "0"
        return f"{year} 年 {month} 月薪資發放明細表"

    def calculate_totals(self, strict: bool = False):
        try:
            a_items = self._collect_items(self.agreed_entries, strict=strict)
            b_items = self._collect_items(self.extra_entries, strict=strict)
            c_items = self._collect_items(self.deduct_entries, strict=strict)

            a_total = sum(v for _, v, _ in a_items)
            b_total = sum(v for _, v, _ in b_items)
            c_total = sum(v for _, v, _ in c_items)
            net = a_total + b_total - c_total

            self.agreed_subtotal_var.set(f"小計(A): {format_amount(a_total)}")
            self.extra_subtotal_var.set(f"小計(B): {format_amount(b_total)}")
            self.deduct_subtotal_var.set(f"小計(C): {format_amount(c_total)}")
            self.net_var.set(format_amount(net))
            return a_items, b_items, c_items, a_total, b_total, c_total, net
        except ValueError:
            messagebox.showerror("金額格式錯誤", "請確認金額欄位為數字。")
            return None

    def _validate_before_generate(self) -> bool:
        if not self.project_var.get().strip():
            messagebox.showwarning("資料不足", "請填寫標案名稱。")
            return False
        if not self.name_var.get().strip():
            messagebox.showwarning("資料不足", "請填寫員工姓名。")
            return False
        if not self.account_var.get().strip():
            messagebox.showwarning("資料不足", "請填寫入帳帳號。")
            return False

        if self.need_stamp_var.get():
            if not DEFAULT_COMPANY_STAMP_FILE.exists():
                messagebox.showwarning("資料不足", "找不到內嵌公司章資源。")
                return False
            if not DEFAULT_PERSON_STAMP_FILE.exists():
                messagebox.showwarning("資料不足", "找不到內嵌負責人章資源。")
                return False
        return True

    def _apply_to_document(self, output_path: Path):
        template_path = TEMPLATE_FILE
        if not template_path.exists():
            raise FileNotFoundError(f"找不到範本檔：{template_path}")

        calc = self.calculate_totals(strict=False)
        if calc is None:
            raise ValueError("金額格式錯誤")

        a_items, b_items, c_items, a_total, b_total, c_total, net = calc
        doc = Document(template_path)

        if len(doc.paragraphs) >= 1:
            set_paragraph_text(doc.paragraphs[0], self.company_var.get().strip())
            set_paragraph_size_and_alignment(doc.paragraphs[0], 18, WD_ALIGN_PARAGRAPH.CENTER)
        if len(doc.paragraphs) >= 2:
            set_paragraph_text(doc.paragraphs[1], self.project_var.get().strip())
            set_paragraph_size_and_alignment(doc.paragraphs[1], 18, WD_ALIGN_PARAGRAPH.CENTER)
        if len(doc.paragraphs) >= 3:
            period_paragraph = doc.paragraphs[2]
            set_paragraph_text(period_paragraph, self._salary_period_text())
            set_paragraph_size_and_alignment(period_paragraph, 18, WD_ALIGN_PARAGRAPH.CENTER)

        if len(doc.tables) < 2:
            raise ValueError("範本格式不符：預期至少有 2 個表格。")

        basic = doc.tables[0]
        if len(basic.rows) < 1 or len(basic.rows[0].cells) < 6:
            raise ValueError("範本格式不符：基本資料表格欄位不足。")

        set_cell_text(basic.rows[0].cells[1], self.name_var.get().strip())
        set_cell_text(basic.rows[0].cells[3], self.account_var.get().strip())
        set_cell_text(basic.rows[0].cells[5], "")

        detail = doc.tables[1]
        required_rows = 15
        required_cols = 9
        if len(detail.rows) < required_rows or len(detail.rows[0].cells) < required_cols:
            raise ValueError("範本格式不符：薪資明細表欄位不足。")

        for i in range(MAX_ROWS):
            row = detail.rows[i + 1]
            a_name, _, a_amount_txt = a_items[i]
            b_name, _, b_amount_txt = b_items[i]
            c_name, _, c_amount_txt = c_items[i]

            set_cell_text(row.cells[1], a_name)
            set_cell_text(row.cells[2], a_amount_txt)
            set_cell_text(row.cells[4], b_name)
            set_cell_text(row.cells[5], b_amount_txt)
            set_cell_text(row.cells[7], c_name)
            set_cell_text(row.cells[8], c_amount_txt)

        subtotal_row = detail.rows[12]
        set_cell_text(subtotal_row.cells[2], format_amount(a_total))
        set_cell_text(subtotal_row.cells[5], format_amount(b_total))
        set_cell_text(subtotal_row.cells[8], format_amount(c_total))

        net_row = detail.rows[14]
        set_cell_text(net_row.cells[7], format_amount(net))
        set_cell_text(net_row.cells[8], format_amount(net))

        doc.save(output_path)

    def _open_output_file(self, path: Path):
        os.startfile(str(path))

    def _apply_stamp_options_to_opened_doc(self, doc, need_stamp: bool):
        company_path = str(DEFAULT_COMPANY_STAMP_FILE)
        person_path = str(DEFAULT_PERSON_STAMP_FILE)
        picture_shape_types = {11, 13}  # msoLinkedPicture, msoPicture

        inline_count = doc.InlineShapes.Count
        if not need_stamp:
            for i in range(inline_count, 0, -1):
                doc.InlineShapes.Item(i).Delete()

            # 有些範本印章是浮動圖片（Shapes），需要一併刪除。
            shape_collections = [doc.Shapes]
            for sec_idx in range(1, doc.Sections.Count + 1):
                section = doc.Sections.Item(sec_idx)
                for hdr_idx in range(1, section.Headers.Count + 1):
                    shape_collections.append(section.Headers.Item(hdr_idx).Shapes)
                for ftr_idx in range(1, section.Footers.Count + 1):
                    shape_collections.append(section.Footers.Item(ftr_idx).Shapes)

            for shapes in shape_collections:
                for i in range(shapes.Count, 0, -1):
                    shp = shapes.Item(i)
                    if shp.Type in picture_shape_types:
                        shp.Delete()
        else:
            replacement_targets = []
            if inline_count >= 2:
                replacement_targets = [inline_count - 1, inline_count]
            elif inline_count == 1:
                replacement_targets = [1]

            pairs = []
            if replacement_targets:
                pairs.append((replacement_targets[0], company_path))
                if len(replacement_targets) > 1:
                    pairs.append((replacement_targets[1], person_path))

            for idx, img_path in sorted(pairs, key=lambda x: x[0], reverse=True):
                if not Path(img_path).exists():
                    raise FileNotFoundError(f"找不到印章圖檔：{img_path}")
                target = doc.InlineShapes.Item(idx)
                rng = target.Range.Duplicate
                target.Delete()
                inserted = rng.InlineShapes.AddPicture(
                    FileName=str(Path(img_path).resolve()),
                    LinkToFile=False,
                    SaveWithDocument=True,
                )
                inserted.LockAspectRatio = False
                if idx == replacement_targets[0]:
                    stamp_size_pt = cm_to_points(COMPANY_STAMP_SIZE_CM)
                else:
                    stamp_size_pt = cm_to_points(PERSON_STAMP_SIZE_CM)
                inserted.Width = stamp_size_pt
                inserted.Height = stamp_size_pt

    def _apply_stamp_options_to_word(self, docx_path: Path):
        need_stamp = self.need_stamp_var.get()

        if win32 is None:
            raise RuntimeError("印章功能需要 pywin32 與 Microsoft Word。")

        word = win32.Dispatch("Word.Application")
        word.Visible = False
        doc = None
        try:
            doc = word.Documents.Open(str(docx_path.resolve()))
            self._apply_stamp_options_to_opened_doc(doc, need_stamp)

            doc.Save()
        finally:
            if doc is not None:
                doc.Close(False)
            word.Quit()

    def generate_word(self):
        if not self._validate_before_generate():
            return

        default_name = self._build_filename_stem() + ".docx"
        save_path = filedialog.asksaveasfilename(
            title="另存薪資明細 Word",
            defaultextension=".docx",
            initialfile=default_name,
            filetypes=[("Word 文件", "*.docx")],
        )
        if not save_path:
            return

        try:
            self._save_current_snapshot()
            self._apply_to_document(Path(save_path))
            if not self.need_stamp_var.get():
                # 需移除印章時才啟動 Word COM，減少一般輸出的等待時間。
                self._apply_stamp_options_to_word(Path(save_path))
            self._open_output_file(Path(save_path))
            messagebox.showinfo("完成", f"Word 檔案已產生:\n{save_path}")
        except Exception as exc:
            messagebox.showerror("產生失敗", str(exc))

    def _convert_word_to_pdf(self, docx_path: Path, pdf_path: Path, apply_stamp_option: bool = False):
        if win32 is None:
            raise RuntimeError("尚未安裝 pywin32 或無法載入 win32com。")

        word = win32.Dispatch("Word.Application")
        word.Visible = False
        doc = None
        try:
            doc = word.Documents.Open(str(docx_path.resolve()))
            if apply_stamp_option:
                self._apply_stamp_options_to_opened_doc(doc, self.need_stamp_var.get())
            doc.SaveAs(str(pdf_path.resolve()), FileFormat=PDF_FORMAT_CODE)
        finally:
            if doc is not None:
                doc.Close(False)
            word.Quit()

    def generate_pdf(self):
        if not self._validate_before_generate():
            return

        default_name = self._build_filename_stem() + ".pdf"
        pdf_path_str = filedialog.asksaveasfilename(
            title="另存薪資明細 PDF",
            defaultextension=".pdf",
            initialfile=default_name,
            filetypes=[("PDF 文件", "*.pdf")],
        )
        if not pdf_path_str:
            return

        pdf_path = Path(pdf_path_str)
        temp_docx = Path(tempfile.gettempdir()) / (self._build_filename_stem() + ".docx")

        try:
            self._save_current_snapshot()
            self._apply_to_document(temp_docx)
            # PDF 改為在同一個 Word 工作階段內完成印章處理與輸出，減少啟動耗時。
            self._convert_word_to_pdf(temp_docx, pdf_path, apply_stamp_option=True)
            self._open_output_file(pdf_path)
            messagebox.showinfo("完成", f"PDF 檔案已產生:\n{pdf_path}")
        except Exception as exc:
            messagebox.showerror("產生失敗", str(exc))
        finally:
            try:
                if temp_docx.exists():
                    temp_docx.unlink()
            except Exception:
                pass


if __name__ == "__main__":
    app = SalarySlipApp()
    app.mainloop()
