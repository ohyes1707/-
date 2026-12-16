# -*- coding: utf-8 -*-
"""WEHAGO 카드매입 변환기 v6

여신금융 홈페이지 로그인/조회 자동화 없이, 사용자가 직접 내려받은 여러 기간의
매입내역 Excel 파일을 등록된 WEHAGO 업로드 서식에 맞춰 하나로 변환합니다.
업체명/아이디는 설정파일에 저장하고 비밀번호는 Windows 자격 증명 관리자에 저장합니다.
"""
from __future__ import annotations

import json
import os
import re
import sys
import webbrowser
from copy import copy
from datetime import date, datetime, time
from pathlib import Path
from tkinter import filedialog, messagebox
import tkinter as tk
from tkinter import ttk

try:
    import pandas as pd
    from openpyxl import Workbook, load_workbook
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
except ImportError as exc:
    raise SystemExit(
        "필수 패키지가 없습니다. install.bat을 먼저 실행해 주세요.\n" + str(exc)
    )

try:
    import keyring
except Exception:
    keyring = None

APP_NAME = "WEHAGO 카드매입 변환기 v6"
SITE_URL = "https://www.cardsales.or.kr/"
HEADERS = [
    "거래일자", "승인번호", "카드사", "카드번호", "카드종류",
    "매출금액", "수수료", "지급금액", "지급예정일자",
]
# v4와 같은 폴더 및 서비스명을 사용해 기존 등록 업체/비밀번호를 이어받습니다.
BASE_DIR = Path(os.environ.get("APPDATA", str(Path.home()))) / "WEHAGO_카드매입자동수집기"
BASE_DIR.mkdir(parents=True, exist_ok=True)
CONFIG_PATH = BASE_DIR / "settings.json"
# Do not change: keeps credentials previously stored by v4 available in v6.
KEYRING_SERVICE = "WEHAGO_CARDSALES_V4"


def read_excel_any(path: str | Path) -> pd.DataFrame:
    path = str(path)
    ext = Path(path).suffix.lower()
    if ext == ".xls":
        return pd.read_excel(path, header=None, dtype=object, engine="xlrd")
    if ext == ".xlsx":
        return pd.read_excel(path, header=None, dtype=object, engine="openpyxl")
    raise ValueError(f"지원하지 않는 파일 형식입니다: {Path(path).name}")


def norm(value) -> str:
    if value is None:
        return ""
    text = str(value).strip()
    if text.lower() == "nan":
        return ""
    return re.sub(r"\s+", "", text)


def as_text(value) -> str:
    if value is None or pd.isna(value):
        return ""
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value).strip()


def as_number(value):
    if value is None or pd.isna(value) or value == "":
        return 0
    if isinstance(value, (int, float)):
        number = float(value)
    else:
        raw = str(value).replace(",", "").replace("원", "").strip()
        if raw in ("-", "－", "—"):
            return 0
        try:
            number = float(raw)
        except (TypeError, ValueError):
            raise ValueError(f"숫자로 읽을 수 없는 금액입니다: {value}")
    return int(number) if number.is_integer() else number


def as_date(value):
    if value is None or pd.isna(value) or value == "":
        return None
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    text = str(value).strip()
    for fmt in ("%Y-%m-%d", "%Y%m%d", "%Y/%m/%d", "%Y.%m.%d"):
        try:
            return datetime.strptime(text[:10], fmt).date()
        except ValueError:
            pass
    try:
        parsed = pd.to_datetime(value, errors="coerce")
        return None if pd.isna(parsed) else parsed.date()
    except Exception:
        return None


def find_header_row(frame: pd.DataFrame) -> int:
    required = {"거래일자", "승인번호", "카드사"}
    for row_index in range(min(len(frame), 40)):
        values = {norm(value) for value in frame.iloc[row_index].tolist() if pd.notna(value)}
        if required.issubset(values):
            return row_index
    raise ValueError("매입내역의 제목 행(거래일자/승인번호/카드사)을 찾지 못했습니다.")


def find_column(headers, candidates, file_name: str) -> int:
    normalized = [norm(value) for value in headers]
    for candidate in candidates:
        key = norm(candidate)
        if key in normalized:
            return normalized.index(key)
    raise ValueError(f"{file_name}: 필수 열을 찾지 못했습니다. ({' / '.join(candidates)})")


def transform(paths: list[str]):
    """Transform all selected files; do not silently remove rows or overlapping-period duplicates."""
    all_rows = []
    details = []
    for path in paths:
        file_name = Path(path).name
        frame = read_excel_any(path)
        header_row = find_header_row(frame)
        headers = frame.iloc[header_row].tolist()
        indexes = {
            "date": find_column(headers, ["거래일자"], file_name),
            "approval": find_column(headers, ["승인번호"], file_name),
            "card_company": find_column(headers, ["카드사"], file_name),
            "card_number": find_column(headers, ["카드번호"], file_name),
            "card_type": find_column(headers, ["카드종류"], file_name),
            "amount": find_column(headers, ["매입금액"], file_name),
            # Critical mapping: WEHAGO 수수료 = 여신금융 수수료합계(B).
            "fee": find_column(headers, ["수수료합계(B)", "수수료합계", "수수료 합계"], file_name),
            "paid": find_column(headers, ["지급금액(A-B-C)", "지급금액"], file_name),
            "due": find_column(headers, ["지급예정일", "지급예정일자"], file_name),
        }
        count = 0
        for _, source_row in frame.iloc[header_row + 1:].iterrows():
            transaction_date = as_date(source_row.iloc[indexes["date"]])
            approval = as_text(source_row.iloc[indexes["approval"]])
            if transaction_date is None and not approval:
                continue
            if transaction_date is None:
                # Non-data/footer lines are ignored; an approval row without a date is unsafe.
                continue
            record = [
                transaction_date,
                approval,
                as_text(source_row.iloc[indexes["card_company"]]),
                as_text(source_row.iloc[indexes["card_number"]]),
                as_text(source_row.iloc[indexes["card_type"]]),
                as_number(source_row.iloc[indexes["amount"]]),
                as_number(source_row.iloc[indexes["fee"]]),
                as_number(source_row.iloc[indexes["paid"]]),
                as_date(source_row.iloc[indexes["due"]]),
            ]
            all_rows.append(record)
            count += 1
        details.append((file_name, count))
    return all_rows, details


def find_template_header(workbook):
    expected = [norm(value) for value in HEADERS]
    for worksheet in workbook.worksheets:
        for row_index in range(1, min(worksheet.max_row, 40) + 1):
            values = [norm(worksheet.cell(row_index, col).value) for col in range(1, len(HEADERS) + 1)]
            if values == expected:
                return worksheet, row_index
    raise ValueError(
        "등록한 WEHAGO 서식에서 9개 열 제목을 찾지 못했습니다.\n"
        "거래일자, 승인번호, 카드사, 카드번호, 카드종류, 매출금액, 수수료, 지급금액, 지급예정일자 순서인지 확인해 주세요."
    )


def convert_legacy_xls_template(template_path: str | Path) -> str:
    """Convert a legacy .xls template to an .xlsx cache without overwriting the original."""
    try:
        import xlrd
        from openpyxl.styles import Font, PatternFill, Alignment
        from openpyxl.utils import get_column_letter
    except ImportError as exc:
        raise RuntimeError("구형 .xls 서식 변환에 필요한 xlrd가 없습니다. install.bat을 실행해 주세요.") from exc

    source = Path(template_path)
    if not source.exists():
        raise FileNotFoundError(f"WEHAGO 서식 파일을 찾을 수 없습니다: {source}")
    stat = source.stat()
    import hashlib
    sig = f"{source.resolve()}|{stat.st_size}|{stat.st_mtime_ns}".encode("utf-8", errors="ignore")
    cache_dir = BASE_DIR / "template_cache"
    cache_dir.mkdir(parents=True, exist_ok=True)
    cache_path = cache_dir / f"{safe_filename(source.stem)}_{hashlib.sha256(sig).hexdigest()[:10]}.xlsx"
    if cache_path.exists():
        return str(cache_path)

    try:
        legacy = xlrd.open_workbook(str(source), formatting_info=True)
    except Exception as exc:
        raise ValueError(f".xls 서식을 읽지 못했습니다. Excel에서 파일을 열 수 있는지 확인해 주세요.\n{exc}") from exc

    workbook = Workbook()
    first_sheet = True

    def color_for(index):
        try:
            rgb = legacy.colour_map.get(index)
            if rgb and len(rgb) == 3:
                return "FF" + "".join(f"{max(0, min(255, int(v))):02X}" for v in rgb)
        except Exception:
            pass
        return None

    for old_sheet in legacy.sheets():
        if first_sheet:
            sheet = workbook.active
            first_sheet = False
        else:
            sheet = workbook.create_sheet()
        sheet.title = (old_sheet.name or f"Sheet{len(workbook.worksheets)}")[:31]
        for row_index in range(old_sheet.nrows):
            for col_index in range(old_sheet.ncols):
                old_cell = old_sheet.cell(row_index, col_index)
                value = old_cell.value
                if old_cell.ctype in (xlrd.XL_CELL_EMPTY, xlrd.XL_CELL_BLANK, xlrd.XL_CELL_ERROR):
                    value = None
                elif old_cell.ctype == xlrd.XL_CELL_DATE:
                    value = xlrd.xldate_as_datetime(value, legacy.datemode)
                elif old_cell.ctype == xlrd.XL_CELL_BOOLEAN:
                    value = bool(value)
                elif old_cell.ctype == xlrd.XL_CELL_NUMBER and isinstance(value, float) and value.is_integer():
                    value = int(value)
                cell = sheet.cell(row_index + 1, col_index + 1, value)
                try:
                    xf = legacy.xf_list[old_cell.xf_index]
                    fmt = legacy.format_map.get(xf.format_key)
                    if fmt and getattr(fmt, "format_str", None):
                        cell.number_format = fmt.format_str
                    font = legacy.font_list[xf.font_index]
                    cell.font = Font(
                        name=getattr(font, "name", None) or "맑은 고딕",
                        sz=max(6, float(getattr(font, "height", 220)) / 20),
                        bold=bool(getattr(font, "bold", 0) or getattr(font, "weight", 400) >= 700),
                        italic=bool(getattr(font, "italic", 0)),
                        underline="single" if getattr(font, "underline_type", 0) else None,
                        strike=bool(getattr(font, "struck_out", 0)),
                        color=color_for(getattr(font, "colour_index", -1)),
                    )
                    bg = getattr(xf, "background", None)
                    pattern = getattr(bg, "fill_pattern", 0) if bg else 0
                    bg_color = color_for(getattr(bg, "pattern_colour_index", -1)) if bg else None
                    if pattern and bg_color:
                        cell.fill = PatternFill(fill_type="solid", fgColor=bg_color)
                    align = getattr(xf, "alignment", None)
                    if align:
                        hmap = {0:"general",1:"left",2:"center",3:"right",4:"fill",5:"justify",6:"centerContinuous",7:"distributed"}
                        vmap = {0:"bottom",1:"center",2:"top",3:"justify",4:"distributed"}
                        cell.alignment = Alignment(
                            horizontal=hmap.get(getattr(align,"hor_align",0),"general"),
                            vertical=vmap.get(getattr(align,"vert_align",0),"bottom"),
                            wrap_text=bool(getattr(align,"text_wrapped",0)),
                            text_rotation=getattr(align,"rotation",0) or 0,
                        )
                except Exception:
                    pass
        for rlo,rhi,clo,chi in getattr(old_sheet,"merged_cells",[]):
            if rhi>rlo and chi>clo:
                try: sheet.merge_cells(start_row=rlo+1,end_row=rhi,start_column=clo+1,end_column=chi)
                except Exception: pass
        for col_index, info in getattr(old_sheet,"colinfo_map",{}).items():
            try:
                dim=sheet.column_dimensions[get_column_letter(col_index+1)]
                dim.width=max(1,float(info.width)/256); dim.hidden=bool(getattr(info,"hidden",0))
            except Exception: pass
        for row_index, info in getattr(old_sheet,"rowinfo_map",{}).items():
            try:
                dim=sheet.row_dimensions[row_index+1]
                if getattr(info,"height",0): dim.height=float(info.height)/20
                dim.hidden=bool(getattr(info,"hidden",0))
            except Exception: pass
    if first_sheet:
        workbook.active.title="신용카드 매출"
    workbook.save(cache_path)
    return str(cache_path)


def ensure_xlsx_template(template_path: str | Path) -> str:
    suffix=Path(template_path).suffix.lower()
    if suffix==".xlsx": return str(template_path)
    if suffix==".xls": return convert_legacy_xls_template(template_path)
    raise ValueError("WEHAGO 업로드 서식은 .xls 또는 .xlsx 파일로 등록해 주세요.")


def save_output(template_path: str, rows: list[list], output_path: str):
    """Populate XLSX template; automatically convert a legacy XLS template first."""
    workbook = load_workbook(ensure_xlsx_template(template_path))
    worksheet, header_row = find_template_header(workbook)
    first_data_row = header_row + 1
    # Preserve the original template's first data-row styles as the style model.
    style_model = []
    if worksheet.max_row >= first_data_row:
        style_model = [copy(worksheet.cell(first_data_row, col)._style) for col in range(1, len(HEADERS) + 1)]
    # Clear any example rows in the uploaded template so old sample transactions cannot remain.
    for row_index in range(first_data_row, worksheet.max_row + 1):
        for col_index in range(1, max(worksheet.max_column, len(HEADERS)) + 1):
            worksheet.cell(row_index, col_index).value = None
    for row_offset, record in enumerate(rows):
        target_row = first_data_row + row_offset
        for col_index, value in enumerate(record, start=1):
            cell = worksheet.cell(target_row, col_index)
            if style_model:
                cell._style = copy(style_model[col_index - 1])
            cell.value = value
            if col_index in (1, 9):
                cell.number_format = "yyyy-mm-dd"
            elif col_index in (2, 4):
                cell.number_format = "@"
            elif col_index in (6, 7, 8):
                cell.number_format = "#,##0"
    last_row = max(header_row, first_data_row + len(rows) - 1)
    worksheet.freeze_panes = f"A{first_data_row}"
    worksheet.auto_filter.ref = f"A{header_row}:I{last_row}"
    workbook.save(output_path)


def safe_filename(text: str) -> str:
    cleaned = re.sub(r'[\\/:*?"<>|]+', "_", str(text).strip())
    cleaned = cleaned.rstrip(". ")
    return cleaned or "업체"


def keyring_set(company: str, username: str, password: str):
    if keyring is None:
        raise RuntimeError("Windows 자격 증명 관리자 모듈이 없습니다. install.bat을 실행해 주세요.")
    if password:
        keyring.set_password(KEYRING_SERVICE, company + "|" + username, password)


def keyring_get(company: str, username: str) -> str:
    if keyring is None or not company or not username:
        return ""
    try:
        return keyring.get_password(KEYRING_SERVICE, company + "|" + username) or ""
    except Exception:
        return ""


def keyring_delete(company: str, username: str):
    if keyring is None or not company or not username:
        return
    try:
        keyring.delete_password(KEYRING_SERVICE, company + "|" + username)
    except Exception:
        pass


def load_settings() -> dict:
    data = {"template_path": "", "companies": []}
    try:
        if CONFIG_PATH.exists():
            loaded = json.loads(CONFIG_PATH.read_text(encoding="utf-8"))
            if isinstance(loaded, dict):
                data.update(loaded)
    except Exception:
        # Keep a broken settings file as a backup rather than silently overwrite it.
        backup = CONFIG_PATH.with_suffix(".broken.json")
        try:
            if CONFIG_PATH.exists() and not backup.exists():
                CONFIG_PATH.replace(backup)
        except Exception:
            pass
    if not isinstance(data.get("companies"), list):
        data["companies"] = []
    return data


def save_settings(data: dict):
    temp = CONFIG_PATH.with_suffix(".tmp")
    temp.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")
    temp.replace(CONFIG_PATH)


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title(APP_NAME)
        self.geometry("1180x800")
        self.minsize(1000, 700)
        self.data = load_settings()
        self.file_paths: list[str] = []
        self.editing_original_name: str | None = None
        self.password_visible = False
        self.build_ui()
        self.refresh_company_list()
        self.refresh_template_status()
        if self.data.get("companies"):
            self.company_list.selection_set(0)
            self.on_company_select()
        self.protocol("WM_DELETE_WINDOW", self.on_close)

    def build_ui(self):
        outer = ttk.Frame(self, padding=12)
        outer.pack(fill="both", expand=True)
        ttk.Label(outer, text=APP_NAME, font=("맑은 고딕", 18, "bold")).pack(anchor="w")
        ttk.Label(
            outer,
            text="여신금융에서 직접 다운로드한 여러 기간의 매입 엑셀을 하나로 합쳐 WEHAGO 업로드 서식으로 변환합니다.",
            foreground="#555",
        ).pack(anchor="w", pady=(3, 10))

        body = ttk.Panedwindow(outer, orient="horizontal")
        body.pack(fill="both", expand=True)
        left = ttk.LabelFrame(body, text="등록 업체", padding=10)
        right = ttk.Frame(body)
        body.add(left, weight=1)
        body.add(right, weight=4)

        self.company_list = tk.Listbox(left, height=26, font=("맑은 고딕", 10), exportselection=False)
        self.company_list.pack(fill="both", expand=True)
        self.company_list.bind("<<ListboxSelect>>", self.on_company_select)
        company_actions = ttk.Frame(left)
        company_actions.pack(fill="x", pady=(8, 0))
        ttk.Button(company_actions, text="새 업체 등록", command=self.new_company).pack(fill="x", pady=2)
        ttk.Button(company_actions, text="선택 업체 삭제", command=self.delete_company).pack(fill="x", pady=2)

        self.company_name = tk.StringVar()
        self.company_user = tk.StringVar()
        self.company_password = tk.StringVar()

        info = ttk.LabelFrame(right, text="업체 정보 및 여신금융 접속 참고", padding=10)
        info.pack(fill="x", pady=(0, 8))
        ttk.Label(info, text="업체명 / 상호명").grid(row=0, column=0, sticky="w", padx=5, pady=4)
        ttk.Entry(info, textvariable=self.company_name, width=30).grid(row=0, column=1, sticky="ew", padx=5, pady=4)
        ttk.Label(info, text="여신금융 아이디").grid(row=1, column=0, sticky="w", padx=5, pady=4)
        ttk.Entry(info, textvariable=self.company_user, width=30).grid(row=1, column=1, sticky="ew", padx=5, pady=4)
        ttk.Label(info, text="여신금융 비밀번호").grid(row=2, column=0, sticky="w", padx=5, pady=4)
        self.password_entry = ttk.Entry(info, textvariable=self.company_password, show="•", width=30)
        self.password_entry.grid(row=2, column=1, sticky="ew", padx=5, pady=4)
        pw_actions = ttk.Frame(info)
        pw_actions.grid(row=0, column=2, rowspan=3, sticky="nsw", padx=6)
        self.reveal_button = ttk.Button(pw_actions, text="비밀번호 보기", command=self.toggle_password)
        self.reveal_button.pack(fill="x", pady=2)
        ttk.Button(pw_actions, text="아이디 복사", command=self.copy_username).pack(fill="x", pady=2)
        ttk.Button(pw_actions, text="비밀번호 복사", command=self.copy_password).pack(fill="x", pady=2)
        ttk.Button(pw_actions, text="여신금융 홈페이지 열기", command=lambda: webbrowser.open(SITE_URL)).pack(fill="x", pady=2)
        info.columnconfigure(1, weight=1)
        bottom_info = ttk.Frame(info)
        bottom_info.grid(row=3, column=0, columnspan=3, sticky="ew", pady=(7, 0))
        ttk.Button(bottom_info, text="업체 정보 저장", command=self.save_company).pack(side="left")
        ttk.Button(bottom_info, text="비밀번호 삭제", command=self.clear_password).pack(side="left", padx=6)
        ttk.Label(
            bottom_info,
            text="아이디는 설정에 저장하고, 비밀번호는 Windows 자격 증명 관리자에 암호화해 보관합니다.",
            foreground="#666",
        ).pack(side="left", padx=8)

        template_box = ttk.LabelFrame(right, text="WEHAGO 업로드 서식 (최초 1회 등록)", padding=10)
        template_box.pack(fill="x", pady=(0, 8))
        self.template_status = ttk.Label(template_box, text="등록된 서식이 없습니다.", wraplength=700)
        self.template_status.pack(side="left", fill="x", expand=True)
        ttk.Button(template_box, text="서식 등록 / 변경", command=self.choose_template).pack(side="right", padx=(8, 0))

        files_box = ttk.LabelFrame(right, text="여신금융 기간별 매입내역 엑셀 (여러 파일 선택 가능)", padding=10)
        files_box.pack(fill="both", expand=True)
        file_actions = ttk.Frame(files_box)
        file_actions.pack(fill="x")
        ttk.Button(file_actions, text="엑셀 파일 추가", command=self.add_files).pack(side="left")
        ttk.Button(file_actions, text="선택 파일 제거", command=self.remove_selected_files).pack(side="left", padx=6)
        ttk.Button(file_actions, text="전체 비우기", command=self.clear_files).pack(side="left")
        self.file_list = tk.Listbox(files_box, selectmode=tk.EXTENDED, height=12, font=("맑은 고딕", 9))
        self.file_list.pack(fill="both", expand=True, pady=8)
        self.file_summary = tk.StringVar(value="선택된 파일이 없습니다.")
        ttk.Label(files_box, textvariable=self.file_summary, foreground="#245b8f").pack(anchor="w")
        ttk.Label(
            files_box,
            text="※ 여러 기간 파일을 한 번에 선택할 수 있습니다. 기간이 겹치는 거래도 임의로 삭제하지 않고 원본대로 반영합니다.\n"
                 "※ WEHAGO의 '수수료'에는 원본 매입내역의 '수수료합계(B)'가 들어갑니다.",
            foreground="#555", justify="left", wraplength=850,
        ).pack(anchor="w", pady=(8, 2))

        convert_row = ttk.Frame(right)
        convert_row.pack(fill="x", pady=(10, 0))
        self.status_var = tk.StringVar(value="업체, WEHAGO 서식, 매입 엑셀 파일을 확인해 주세요.")
        ttk.Label(convert_row, textvariable=self.status_var, foreground="#245b8f").pack(side="left", fill="x", expand=True)
        ttk.Button(convert_row, text="WEHAGO 업로드 엑셀 생성", command=self.convert_files).pack(side="right", ipadx=16, ipady=7)

    def refresh_company_list(self):
        current = self.editing_original_name
        self.company_list.delete(0, "end")
        for company in self.data.get("companies", []):
            self.company_list.insert("end", company.get("name", ""))
        if current:
            for index, company in enumerate(self.data.get("companies", [])):
                if company.get("name") == current:
                    self.company_list.selection_set(index)
                    self.company_list.see(index)
                    break

    def selected_company_record(self):
        selection = self.company_list.curselection()
        if selection:
            return self.data["companies"][selection[0]]
        if self.editing_original_name:
            return next((c for c in self.data["companies"] if c.get("name") == self.editing_original_name), None)
        return None

    def on_company_select(self, _event=None):
        selection = self.company_list.curselection()
        if not selection:
            return
        company = self.data["companies"][selection[0]]
        self.editing_original_name = company.get("name", "")
        self.company_name.set(company.get("name", ""))
        self.company_user.set(company.get("username", ""))
        self.company_password.set(keyring_get(company.get("name", ""), company.get("username", "")))
        self.password_visible = False
        self.password_entry.configure(show="•")
        self.reveal_button.configure(text="비밀번호 보기")
        self.status_var.set(f"선택 업체: {company.get('name', '')}")

    def new_company(self):
        self.company_list.selection_clear(0, "end")
        self.editing_original_name = None
        self.company_name.set("")
        self.company_user.set("")
        self.company_password.set("")
        self.password_visible = False
        self.password_entry.configure(show="•")
        self.reveal_button.configure(text="비밀번호 보기")
        self.company_name_entry_focus()

    def company_name_entry_focus(self):
        # Focus first field without changing the current registered company list.
        try:
            self.focus_force()
        except Exception:
            pass

    def save_company(self):
        name = self.company_name.get().strip()
        username = self.company_user.get().strip()
        password = self.company_password.get()
        if not name or not username:
            messagebox.showwarning("입력 필요", "업체명(상호명)과 여신금융 아이디를 입력해 주세요.")
            return

        companies = self.data.setdefault("companies", [])
        original = self.editing_original_name
        old_record = next((c for c in companies if c.get("name") == original), None) if original else None
        collision = next((c for c in companies if c.get("name") == name and c is not old_record), None)
        if collision:
            messagebox.showwarning("업체명 중복", "같은 업체명이 이미 등록되어 있습니다. 기존 업체를 선택해 수정해 주세요.")
            return

        old_username = old_record.get("username", "") if old_record else ""
        old_password = keyring_get(original, old_username) if old_record else ""
        password_to_save = password or old_password
        credential_changed = old_record and (original != name or old_username != username)
        try:
            if password_to_save:
                keyring_set(name, username, password_to_save)
        except Exception as exc:
            messagebox.showerror("비밀번호 저장 실패", str(exc))
            return
        # Only delete the previous credential after the new entry is stored successfully.
        if credential_changed:
            keyring_delete(original, old_username)

        new_record = {"name": name, "username": username}
        if old_record:
            old_record.clear()
            old_record.update(new_record)
        else:
            companies.append(new_record)
        save_settings(self.data)
        self.editing_original_name = name
        self.refresh_company_list()
        self.select_company_by_name(name)
        self.status_var.set(f"업체 정보 저장 완료: {name}")
        messagebox.showinfo("저장 완료", f"{name} 업체 정보를 저장했습니다.\n비밀번호는 Windows 자격 증명 관리자에 보관됩니다.")

    def select_company_by_name(self, name: str):
        for index, company in enumerate(self.data.get("companies", [])):
            if company.get("name") == name:
                self.company_list.selection_clear(0, "end")
                self.company_list.selection_set(index)
                self.company_list.see(index)
                self.on_company_select()
                return

    def delete_company(self):
        selection = self.company_list.curselection()
        if not selection:
            messagebox.showwarning("업체 선택", "삭제할 업체를 왼쪽 목록에서 선택해 주세요.")
            return
        company = self.data["companies"][selection[0]]
        name, username = company.get("name", ""), company.get("username", "")
        if not messagebox.askyesno("업체 삭제", f"{name} 업체를 삭제할까요? 저장된 비밀번호도 삭제됩니다."):
            return
        keyring_delete(name, username)
        self.data["companies"].pop(selection[0])
        save_settings(self.data)
        self.editing_original_name = None
        self.new_company()
        self.refresh_company_list()

    def toggle_password(self):
        self.password_visible = not self.password_visible
        self.password_entry.configure(show="" if self.password_visible else "•")
        self.reveal_button.configure(text="비밀번호 숨기기" if self.password_visible else "비밀번호 보기")

    def copy_to_clipboard(self, value: str, label: str):
        if not value:
            messagebox.showwarning("복사할 내용 없음", f"{label}이(가) 등록되어 있지 않습니다.")
            return
        self.clipboard_clear()
        self.clipboard_append(value)
        self.update()
        self.status_var.set(f"{label}를 클립보드에 복사했습니다.")

    def copy_username(self):
        self.copy_to_clipboard(self.company_user.get().strip(), "아이디")

    def copy_password(self):
        name = self.company_name.get().strip()
        username = self.company_user.get().strip()
        password = self.company_password.get() or keyring_get(name, username)
        self.copy_to_clipboard(password, "비밀번호")

    def clear_password(self):
        name = self.company_name.get().strip()
        username = self.company_user.get().strip()
        if not name or not username:
            return
        if messagebox.askyesno("비밀번호 삭제", f"{name}의 저장된 여신금융 비밀번호를 삭제할까요?"):
            keyring_delete(name, username)
            self.company_password.set("")
            self.status_var.set(f"{name} 비밀번호를 삭제했습니다.")

    def choose_template(self):
        selected = filedialog.askopenfilename(
            title="WEHAGO 업로드 서식 선택",
            filetypes=[("Excel 통합문서 (*.xlsx, *.xls)", "*.xlsx *.xls")],
        )
        if not selected:
            return
        try:
            workbook = load_workbook(ensure_xlsx_template(selected), read_only=True, data_only=True)
            find_template_header(workbook)
            workbook.close()
        except Exception as exc:
            messagebox.showerror("서식 확인 실패", str(exc))
            return
        self.data["template_path"] = selected
        save_settings(self.data)
        self.refresh_template_status()

    def refresh_template_status(self):
        path = self.data.get("template_path", "")
        if path and Path(path).exists():
            note = " (.xls 자동 변환)" if Path(path).suffix.lower() == ".xls" else ""
            self.template_status.configure(text=f"등록된 서식: {path}{note}", foreground="#246b45")
        else:
            self.template_status.configure(text="WEHAGO 업로드 서식을 등록해 주세요. (.xlsx)", foreground="#a55")

    def add_files(self):
        selected = filedialog.askopenfilenames(
            title="여신금융 기간별 매입내역 엑셀 여러 개 선택",
            filetypes=[("Excel 파일", "*.xls *.xlsx")],
        )
        added = 0
        for path in selected:
            normalized = str(Path(path).resolve())
            if normalized not in self.file_paths:
                self.file_paths.append(normalized)
                self.file_list.insert("end", Path(path).name)
                added += 1
        self.file_summary.set(f"선택 파일: {len(self.file_paths)}개 (이번에 {added}개 추가)")

    def remove_selected_files(self):
        for index in reversed(self.file_list.curselection()):
            self.file_list.delete(index)
            self.file_paths.pop(index)
        self.file_summary.set(f"선택 파일: {len(self.file_paths)}개")

    def clear_files(self):
        self.file_paths.clear()
        self.file_list.delete(0, "end")
        self.file_summary.set("선택된 파일이 없습니다.")
        self.status_var.set("선택 파일을 비웠습니다.")

    def convert_files(self):
        company = self.selected_company_record()
        if not company:
            messagebox.showwarning("업체 선택", "왼쪽 목록에서 변환할 업체를 선택해 주세요.")
            return
        company_name = company.get("name", "").strip()
        template_path = self.data.get("template_path", "")
        if not template_path or not Path(template_path).exists():
            messagebox.showwarning("WEHAGO 서식 필요", "먼저 WEHAGO 업로드 서식을 등록해 주세요.")
            return
        if not self.file_paths:
            messagebox.showwarning("원본 파일 필요", "여신금융 기간별 매입내역 엑셀 파일을 추가해 주세요.")
            return
        try:
            rows, details = transform(self.file_paths)
            if not rows:
                messagebox.showwarning("변환 결과 없음", "선택한 파일에서 거래내역을 찾지 못했습니다.")
                return
            total_amount = sum(item[5] for item in rows)
            total_fee = sum(item[6] for item in rows)
            total_paid = sum(item[7] for item in rows)
            lines = [f"{name}: {count:,}건" for name, count in details]
            detail_text = "\n".join(lines)
            if not messagebox.askyesno(
                "변환 내역 확인",
                f"업체: {company_name}\n파일: {len(details)}개\n총 거래: {len(rows):,}건\n"
                f"매입금액: {total_amount:,.0f}원\n수수료합계(B): {total_fee:,.0f}원\n"
                f"지급금액: {total_paid:,.0f}원\n\n파일별 내역\n{detail_text}\n\nWEHAGO 업로드 엑셀을 생성할까요?",
            ):
                return
            suggested_name = f"{safe_filename(company_name)}_WEHAGO_카드매입_업로드.xlsx"
            downloads = Path.home() / "Downloads"
            initial_dir = downloads if downloads.exists() else Path.home()
            output_path = filedialog.asksaveasfilename(
                title="WEHAGO 업로드 파일 저장",
                initialdir=str(initial_dir),
                initialfile=suggested_name,
                defaultextension=".xlsx",
                filetypes=[("Excel 통합문서", "*.xlsx")],
            )
            if not output_path:
                return
            save_output(template_path, rows, output_path)
            self.status_var.set(f"변환 완료: {company_name} / {len(rows):,}건")
            messagebox.showinfo(
                "변환 완료",
                f"업체: {company_name}\n총 거래: {len(rows):,}건\n"
                f"매입금액: {total_amount:,.0f}원\n수수료: {total_fee:,.0f}원\n"
                f"지급금액: {total_paid:,.0f}원\n\n저장 파일:\n{output_path}",
            )
        except Exception as exc:
            messagebox.showerror("변환 오류", f"엑셀을 처리하는 중 오류가 발생했습니다.\n\n{exc}")
            self.status_var.set("변환 중 오류가 발생했습니다.")

    def on_close(self):
        self.destroy()


if __name__ == "__main__":
    App().mainloop()