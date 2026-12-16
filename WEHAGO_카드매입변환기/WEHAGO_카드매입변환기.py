# -*- coding: utf-8 -*-
"""
WEHAGO 카드매입 변환기
여신금융 '기간별 매입내역' XLS/XLSX 여러 개를 WEHAGO 업로드 양식으로 합칩니다.
"""
import os, sys, json, re, traceback
from datetime import datetime, date
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

try:
    import pandas as pd
    from openpyxl import Workbook, load_workbook
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter
except ImportError as e:
    raise SystemExit("필수 패키지가 없습니다. install.bat을 실행해 주세요.\n" + str(e))

APP_DIR = os.path.dirname(sys.executable if getattr(sys, "frozen", False) else os.path.abspath(__file__))
# One-file EXE는 임시 압축해제 폴더에서 실행되므로 설정은 사용자 AppData에 보관합니다.
CONFIG_DIR = os.path.join(os.environ.get("APPDATA", os.path.expanduser("~")), "WEHAGO_카드매입변환기")
os.makedirs(CONFIG_DIR, exist_ok=True)
CONFIG_PATH = os.path.join(CONFIG_DIR, "settings.json")
HEADERS = ["거래일자", "승인번호", "카드사", "카드번호", "카드종류",
           "매출금액", "수수료", "지급금액", "지급예정일자"]

def read_excel_any(path):
    ext = os.path.splitext(path)[1].lower()
    if ext == ".xls":
        return pd.read_excel(path, header=None, dtype=object, engine="xlrd")
    return pd.read_excel(path, header=None, dtype=object, engine="openpyxl")

def norm(v):
    return re.sub(r"\s+", "", str(v)).replace("(B)", "").replace("(A-B-C)", "")

def find_header_row(df):
    for i in range(min(len(df), 30)):
        vals = [norm(x) for x in df.iloc[i].tolist() if pd.notna(x)]
        if "거래일자" in vals and "승인번호" in vals and "카드사" in vals:
            return i
    raise ValueError("기간별 매입내역의 열 제목(거래일자/승인번호/카드사)을 찾지 못했습니다.")

def col_index(headers, candidates):
    normalized = [norm(x) for x in headers]
    for c in candidates:
        c = norm(c)
        if c in normalized:
            return normalized.index(c)
    raise ValueError("필수 열을 찾지 못했습니다: " + " / ".join(candidates))

def as_text(v):
    if pd.isna(v): return ""
    if isinstance(v, float) and v.is_integer(): return str(int(v))
    return str(v).strip()

def as_number(v):
    if pd.isna(v) or v == "": return 0
    if isinstance(v, (int, float)): return int(v) if float(v).is_integer() else float(v)
    s = str(v).replace(",", "").replace("원", "").strip()
    try:
        n = float(s)
        return int(n) if n.is_integer() else n
    except Exception:
        return 0

def as_date(v):
    if pd.isna(v) or v == "": return None
    if isinstance(v, (datetime, date)): return v.date() if isinstance(v, datetime) else v
    s = str(v).strip()
    for fmt in ("%Y-%m-%d", "%Y%m%d", "%Y/%m/%d"):
        try: return datetime.strptime(s[:10], fmt).date()
        except ValueError: pass
    try:
        d = pd.to_datetime(v, errors="coerce")
        return None if pd.isna(d) else d.date()
    except Exception:
        return None

def transform(paths):
    all_rows, details = [], []
    for path in paths:
        df = read_excel_any(path)
        hr = find_header_row(df)
        headers = df.iloc[hr].tolist()
        idx = {
            "date": col_index(headers, ["거래일자"]),
            "approval": col_index(headers, ["승인번호"]),
            "company": col_index(headers, ["카드사"]),
            "cardno": col_index(headers, ["카드번호"]),
            "kind": col_index(headers, ["카드종류"]),
            "amount": col_index(headers, ["매입금액"]),
            # WEHAGO의 '수수료'에는 건별 가맹점수수료가 아니라
            # 여신금융 원본의 '수수료합계(B)' 열을 우선·정확히 반영합니다.
            # 가맹점수수료는 수수료포인트/기타수수료 등을 합산한 값과 다를 수 있어
            # 대체 항목으로 사용하지 않습니다.
            "fee": col_index(headers, ["수수료합계(B)", "수수료합계", "수수료 합계"]),
            "paid": col_index(headers, ["지급금액(A-B-C)", "지급금액"]),
            "due": col_index(headers, ["지급예정일"]),
        }
        count = 0
        for _, row in df.iloc[hr+1:].iterrows():
            approval = as_text(row.iloc[idx["approval"]])
            transaction_date = as_date(row.iloc[idx["date"]])
            if not approval and transaction_date is None:
                continue
            if transaction_date is None:
                continue
            vals = [
                transaction_date,
                approval,
                as_text(row.iloc[idx["company"]]),
                as_text(row.iloc[idx["cardno"]]),
                as_text(row.iloc[idx["kind"]]),
                as_number(row.iloc[idx["amount"]]),
                as_number(row.iloc[idx["fee"]]),
                as_number(row.iloc[idx["paid"]]),
                as_date(row.iloc[idx["due"]]),
            ]
            all_rows.append(vals)
            count += 1
        details.append((os.path.basename(path), count))
    return all_rows, details

def save_output(template_path, rows, output_path):
    # 업로드 서식의 열 제목을 읽어 동일한 9개 열 구조로 작성합니다.
    template = read_excel_any(template_path)
    headers = None
    for i in range(min(len(template), 20)):
        vals = [as_text(x) for x in template.iloc[i].tolist()]
        if vals[:9] == HEADERS:
            headers = vals[:9]
            break
    if headers is None:
        raise ValueError("선택한 업로드 서식에서 9개 열 제목을 확인할 수 없습니다. WEHAGO 카드매출/매입 업로드 서식인지 확인해 주세요.")

    wb = Workbook()
    ws = wb.active
    ws.title = "신용카드 매출"
    ws.append(headers)
    # 헤더는 원본 서식과 비슷한 단순한 서식으로 재현
    fill = PatternFill("solid", fgColor="D9EAF7")
    for cell in ws[1]:
        cell.font = Font(name="맑은 고딕", bold=True)
        cell.fill = fill
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = Border(bottom=Side(style="thin", color="7F9DB9"))
    for row in rows:
        ws.append(row)
    widths = [14, 14, 16, 18, 12, 14, 12, 14, 16]
    for i, width in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = width
    for r in range(2, ws.max_row + 1):
        ws.cell(r, 1).number_format = "yyyy-mm-dd"
        ws.cell(r, 2).number_format = "@"
        ws.cell(r, 4).number_format = "@"
        for c in (6, 7, 8):
            ws.cell(r, c).number_format = '#,##0'
        ws.cell(r, 9).number_format = "yyyy-mm-dd"
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:I{ws.max_row}"
    wb.save(output_path)

class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("WEHAGO 카드매입 엑셀 변환기 v3")
        self.geometry("760x570")
        self.minsize(700, 520)
        self.template_path = ""
        self.input_paths = []
        self.load_settings()
        self.build_ui()
        self.refresh_template()

    def load_settings(self):
        try:
            with open(CONFIG_PATH, "r", encoding="utf-8") as f:
                self.template_path = json.load(f).get("template_path", "")
        except Exception: pass

    def save_settings(self):
        with open(CONFIG_PATH, "w", encoding="utf-8") as f:
            json.dump({"template_path": self.template_path}, f, ensure_ascii=False, indent=2)

    def build_ui(self):
        root = ttk.Frame(self, padding=18)
        root.pack(fill="both", expand=True)
        ttk.Label(root, text="WEHAGO 카드매입 엑셀 변환기 v3", font=("맑은 고딕", 17, "bold")).pack(anchor="w")
        ttk.Label(root, text="여신금융 기간별 매입내역 여러 개를 하나의 WEHAGO 업로드 파일로 합칩니다.",
                  font=("맑은 고딕", 10)).pack(anchor="w", pady=(3, 16))

        box1 = ttk.LabelFrame(root, text="1. WEHAGO 업로드 서식 (최초 1회 등록)", padding=12)
        box1.pack(fill="x", pady=5)
        self.template_label = ttk.Label(box1, text="등록된 서식이 없습니다.", wraplength=570)
        self.template_label.pack(side="left", fill="x", expand=True)
        ttk.Button(box1, text="서식 선택", command=self.choose_template).pack(side="right")

        box2 = ttk.LabelFrame(root, text="2. 여신금융 기간별 매입내역 (여러 파일 선택 가능)", padding=12)
        box2.pack(fill="both", expand=True, pady=8)
        bar = ttk.Frame(box2); bar.pack(fill="x")
        ttk.Button(bar, text="파일 추가", command=self.add_files).pack(side="left")
        ttk.Button(bar, text="선택 파일 제거", command=self.remove_selected).pack(side="left", padx=6)
        ttk.Button(bar, text="전체 비우기", command=self.clear_files).pack(side="left")
        self.listbox = tk.Listbox(box2, height=9, selectmode=tk.EXTENDED, font=("맑은 고딕", 9))
        self.listbox.pack(fill="both", expand=True, pady=(10, 4))

        note = ("변환 기준: 거래일자·승인번호·카드사·카드번호·카드종류·매입금액·수수료합계(B)·지급금액·지급예정일\n"
                "※ 승인번호 중복을 임의로 삭제하지 않고 원본 내역을 모두 반영합니다.")
        ttk.Label(root, text=note, foreground="#555", justify="left").pack(anchor="w", pady=7)
        self.status = ttk.Label(root, text="준비되었습니다.", foreground="#245b8f")
        self.status.pack(anchor="w", pady=(0, 8))
        ttk.Button(root, text="변환 후 WEHAGO 업로드 엑셀 저장", command=self.run_convert).pack(fill="x", ipady=8)

    def refresh_template(self):
        if self.template_path and os.path.exists(self.template_path):
            self.template_label.config(text=self.template_path)
        else:
            self.template_label.config(text="등록된 서식이 없습니다. 최초 1회 WEHAGO 업로드 서식을 선택하세요.")

    def choose_template(self):
        p = filedialog.askopenfilename(title="WEHAGO 업로드 서식 선택",
            filetypes=[("Excel 파일", "*.xls *.xlsx"), ("모든 파일", "*.*")])
        if p:
            self.template_path = p
            self.save_settings()
            self.refresh_template()

    def add_files(self):
        ps = filedialog.askopenfilenames(title="여신금융 기간별 매입내역 선택",
            filetypes=[("Excel 파일", "*.xls *.xlsx"), ("모든 파일", "*.*")])
        for p in ps:
            if p not in self.input_paths:
                self.input_paths.append(p)
                self.listbox.insert("end", os.path.basename(p))
        self.status.config(text=f"{len(self.input_paths)}개 파일이 선택되었습니다.")

    def remove_selected(self):
        indices = list(self.listbox.curselection())
        for i in reversed(indices):
            self.listbox.delete(i)
            self.input_paths.pop(i)

    def clear_files(self):
        self.input_paths.clear()
        self.listbox.delete(0, "end")
        self.status.config(text="선택 파일을 비웠습니다.")

    def run_convert(self):
        if not self.template_path or not os.path.exists(self.template_path):
            messagebox.showwarning("업로드 서식 필요", "먼저 WEHAGO 업로드 서식을 등록해 주세요.")
            return
        if not self.input_paths:
            messagebox.showwarning("원본 파일 필요", "여신금융 기간별 매입내역 파일을 추가해 주세요.")
            return
        try:
            rows, details = transform(self.input_paths)
            if not rows:
                messagebox.showwarning("변환 결과 없음", "변환할 거래내역이 없습니다. 원본 파일을 확인해 주세요.")
                return
            default_name = "WEHAGO_카드매입_변환완료.xlsx"
            out = filedialog.asksaveasfilename(title="WEHAGO 업로드 파일 저장",
                defaultextension=".xlsx", initialfile=default_name,
                filetypes=[("Excel 통합문서", "*.xlsx")])
            if not out: return
            save_output(self.template_path, rows, out)
            summary = "\n".join([f"• {name}: {count:,}건" for name, count in details])
            self.status.config(text=f"변환 완료: 총 {len(rows):,}건")
            messagebox.showinfo("변환 완료",
                f"WEHAGO 업로드 파일을 저장했습니다.\n\n{summary}\n\n총 {len(rows):,}건\n저장 위치:\n{out}")
        except Exception as e:
            messagebox.showerror("변환 오류", f"{e}\n\n원본 엑셀의 열 제목이 변경되었는지 확인해 주세요.")
            self.status.config(text="변환에 실패했습니다.")

if __name__ == "__main__":
    App().mainloop()