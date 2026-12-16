# -*- coding: utf-8 -*-
"""WEHAGO 카드매입 자동수집기 v4

- 업체별 여신금융 계정 관리 (비밀번호는 Windows 자격 증명 관리자에 저장)
- Chrome을 열어 사용자가 직접 로그인/추가인증을 마친 뒤 기간별 매입내역 화면에서 수집
- 1,000건 이상이면 조회 기간을 자동 재분할
- 구간별 이력 SQLite 저장 및 중단 후 재개
- 여신금융 상세 엑셀을 WEHAGO 업로드 서식으로 변환

사이트 화면은 변경될 수 있고 인증/보안문자는 우회하지 않습니다.
"""
from __future__ import annotations
import os, sys, json, re, sqlite3, threading, queue, time, traceback, webbrowser
from datetime import datetime, date, timedelta
from pathlib import Path
from typing import Optional
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

try:
    import pandas as pd
    from openpyxl import Workbook, load_workbook
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter
except ImportError as exc:
    raise SystemExit("필수 패키지가 없습니다. install.bat을 먼저 실행해 주세요.\n" + str(exc))

try:
    import keyring
except Exception:
    keyring = None

try:
    from playwright.sync_api import sync_playwright, TimeoutError as PlaywrightTimeoutError
except Exception:
    sync_playwright = None
    PlaywrightTimeoutError = Exception

APP_NAME = "WEHAGO 카드매입 자동수집기 v4"
SITE_URL = "https://www.cardsales.or.kr/"
MAX_DETAIL_ROWS = 999  # 공식 매뉴얼의 1,000건 이상 대용량 요청 팝업을 피하기 위한 안전 상한
HEADERS = ["거래일자", "승인번호", "카드사", "카드번호", "카드종류", "매출금액", "수수료", "지급금액", "지급예정일자"]
BASE_DIR = Path(os.environ.get("APPDATA", str(Path.home()))) / "WEHAGO_카드매입자동수집기"
BASE_DIR.mkdir(parents=True, exist_ok=True)
CONFIG_PATH = BASE_DIR / "settings.json"
DB_PATH = BASE_DIR / "collection.sqlite3"
DOWNLOAD_DIR = BASE_DIR / "downloads"
DOWNLOAD_DIR.mkdir(exist_ok=True)
KEYRING_SERVICE = "WEHAGO_CARDSALES_V4"

# --------------------------- Excel conversion ---------------------------
def read_excel_any(path):
    ext = os.path.splitext(path)[1].lower()
    if ext == ".xls":
        return pd.read_excel(path, header=None, dtype=object, engine="xlrd")
    return pd.read_excel(path, header=None, dtype=object, engine="openpyxl")

def norm(v):
    return re.sub(r"\s+", "", str(v)).replace("(B)", "").replace("(A-B-C)", "")

def find_header_row(df):
    for i in range(min(len(df), 35)):
        vals = [norm(x) for x in df.iloc[i].tolist() if pd.notna(x)]
        if "거래일자" in vals and "승인번호" in vals and "카드사" in vals:
            return i
    raise ValueError("기간별 매입내역의 열 제목(거래일자/승인번호/카드사)을 찾지 못했습니다.")

def col_index(headers, candidates):
    normalized = [norm(x) for x in headers]
    for candidate in candidates:
        key = norm(candidate)
        if key in normalized:
            return normalized.index(key)
    raise ValueError("필수 열을 찾지 못했습니다: " + " / ".join(candidates))

def as_text(v):
    if pd.isna(v): return ""
    if isinstance(v, float) and v.is_integer(): return str(int(v))
    return str(v).strip()

def as_number(v):
    if pd.isna(v) or v == "": return 0
    if isinstance(v, (int, float)):
        return int(v) if float(v).is_integer() else float(v)
    s = str(v).replace(",", "").replace("원", "").strip()
    try:
        n = float(s)
        return int(n) if n.is_integer() else n
    except Exception:
        return 0

def as_date(v):
    if pd.isna(v) or v == "": return None
    if isinstance(v, (datetime, date)):
        return v.date() if isinstance(v, datetime) else v
    s = str(v).strip()
    for fmt in ("%Y-%m-%d", "%Y%m%d", "%Y/%m/%d", "%Y.%m.%d"):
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
            "fee": col_index(headers, ["수수료합계(B)", "수수료합계", "수수료 합계"]),
            "paid": col_index(headers, ["지급금액(A-B-C)", "지급금액"]),
            "due": col_index(headers, ["지급예정일", "지급예정일자"]),
        }
        count = 0
        for _, row in df.iloc[hr + 1:].iterrows():
            approval = as_text(row.iloc[idx["approval"]])
            transaction_date = as_date(row.iloc[idx["date"]])
            if not approval and transaction_date is None: continue
            if transaction_date is None: continue
            vals = [transaction_date, approval, as_text(row.iloc[idx["company"]]),
                    as_text(row.iloc[idx["cardno"]]), as_text(row.iloc[idx["kind"]]),
                    as_number(row.iloc[idx["amount"]]), as_number(row.iloc[idx["fee"]]),
                    as_number(row.iloc[idx["paid"]]), as_date(row.iloc[idx["due"]])]
            all_rows.append(vals); count += 1
        details.append((os.path.basename(path), count))
    return all_rows, details

def save_output(template_path, rows, output_path):
    template = read_excel_any(template_path)
    headers = None
    for i in range(min(len(template), 25)):
        vals = [as_text(x) for x in template.iloc[i].tolist()]
        if vals[:9] == HEADERS:
            headers = vals[:9]; break
    if headers is None:
        # A template may contain leading metadata or styling; also accept an exact set in any row.
        for i in range(min(len(template), 25)):
            vals = [as_text(x) for x in template.iloc[i].tolist()]
            if len(vals) >= 9 and vals[:9] == HEADERS:
                headers = HEADERS; break
    if headers is None:
        raise ValueError("WEHAGO 업로드 서식에서 9개 열 제목을 찾지 못했습니다.")
    wb = Workbook(); ws = wb.active; ws.title = "신용카드 매출"
    ws.append(headers)
    fill = PatternFill("solid", fgColor="D9EAF7")
    for cell in ws[1]:
        cell.font = Font(name="맑은 고딕", bold=True)
        cell.fill = fill
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = Border(bottom=Side(style="thin", color="7F9DB9"))
    for row in rows: ws.append(row)
    for i, width in enumerate([14,14,16,18,12,14,12,14,16], 1):
        ws.column_dimensions[get_column_letter(i)].width = width
    for r in range(2, ws.max_row + 1):
        ws.cell(r, 1).number_format = "yyyy-mm-dd"
        ws.cell(r, 2).number_format = "@"; ws.cell(r, 4).number_format = "@"
        for c in (6,7,8): ws.cell(r,c).number_format = '#,##0'
        ws.cell(r,9).number_format = "yyyy-mm-dd"
    ws.freeze_panes = "A2"; ws.auto_filter.ref = f"A1:I{ws.max_row}"
    wb.save(output_path)

# --------------------------- Date partitioning ---------------------------
def split_inclusive(start: date, end: date):
    """Split an inclusive date interval into two contiguous, non-overlapping intervals."""
    if start >= end:
        return None
    days = (end - start).days
    mid = start + timedelta(days=days // 2)
    return (start, mid), (mid + timedelta(days=1), end)

def adaptive_partition(start: date, end: date, count_fn, limit=MAX_DETAIL_ROWS):
    """Probe intervals and recursively split until each has <= limit records.

    count_fn(start, end) must return the exact detail count for the inclusive interval.
    Raises if a single day itself exceeds the site limit.
    """
    pending = [(start, end)]
    accepted = []
    while pending:
        a, b = pending.pop(0)
        count = int(count_fn(a, b))
        if count < 0: raise ValueError("조회 건수를 확인할 수 없습니다.")
        if count > limit:
            halves = split_inclusive(a, b)
            if halves is None:
                raise ValueError(f"{a:%Y-%m-%d} 하루 데이터가 {count:,}건입니다. 기간 분할만으로는 처리할 수 없어 대용량 요청 또는 추가 조건이 필요합니다.")
            pending[0:0] = [halves[0], halves[1]]
        else:
            accepted.append((a, b, count))
    return accepted

# --------------------------- Local persistence ---------------------------
def db_connect():
    con = sqlite3.connect(DB_PATH)
    con.execute("PRAGMA journal_mode=WAL")
    con.execute("""CREATE TABLE IF NOT EXISTS jobs (
        job_id TEXT PRIMARY KEY, company TEXT, start_date TEXT, end_date TEXT,
        template_path TEXT, status TEXT, created_at TEXT, output_path TEXT DEFAULT ''
    )""")
    con.execute("""CREATE TABLE IF NOT EXISTS segments (
        segment_id INTEGER PRIMARY KEY AUTOINCREMENT, job_id TEXT, start_date TEXT,
        end_date TEXT, count INTEGER, status TEXT, file_path TEXT DEFAULT '', error TEXT DEFAULT '',
        UNIQUE(job_id,start_date,end_date)
    )""")
    con.commit(); return con

def keyring_set(company, username, password):
    if keyring is None: raise RuntimeError("Windows 자격 증명 저장 모듈이 없습니다. install.bat을 실행해 주세요.")
    if password:
        keyring.set_password(KEYRING_SERVICE, company + "|" + username, password)
    elif username:
        # Store a username-only marker without creating an empty password entry.
        return

def keyring_get(company, username):
    if keyring is None or not company or not username: return ""
    try: return keyring.get_password(KEYRING_SERVICE, company + "|" + username) or ""
    except Exception: return ""

def keyring_delete(company, username):
    if keyring is None: return
    try: keyring.delete_password(KEYRING_SERVICE, company + "|" + username)
    except Exception: pass

# --------------------------- Playwright website adapter ---------------------------
def find_chrome():
    candidates = []
    for env in ("PROGRAMFILES", "PROGRAMFILES(X86)", "LOCALAPPDATA"):
        base = os.environ.get(env)
        if base:
            candidates.append(Path(base) / "Google/Chrome/Application/chrome.exe")
            candidates.append(Path(base) / "Chromium/Application/chrome.exe")
    for p in candidates:
        if p.exists(): return str(p)
    return None

class CardsalesBrowser:
    """Visible-browser automation. Never bypasses CAPTCHA/OTP/certificate prompts."""
    def __init__(self, log):
        self.log = log
        self.play = None; self.context = None; self.page = None

    def open(self, username="", password=""):
        if sync_playwright is None:
            raise RuntimeError("브라우저 자동화를 위한 Playwright가 없습니다. install.bat을 실행해 주세요.")
        chrome = find_chrome()
        if not chrome:
            raise RuntimeError("Google Chrome을 찾지 못했습니다. Chrome을 설치한 후 다시 실행해 주세요.")
        self.play = sync_playwright().start()
        profile = str(BASE_DIR / "chrome_profile")
        self.context = self.play.chromium.launch_persistent_context(
            user_data_dir=profile, executable_path=chrome, headless=False,
            accept_downloads=True, args=["--start-maximized"], no_viewport=True)
        self.page = self.context.pages[0] if self.context.pages else self.context.new_page()
        self.page.goto(SITE_URL + "signin", wait_until="domcontentloaded", timeout=60000)
        # Best-effort credential prefill only. Login submit and any additional verification remain user-controlled.
        if username and password:
            try:
                visible = self.page.locator("input:visible")
                for i in range(visible.count()):
                    item = visible.nth(i)
                    typ = (item.get_attribute("type") or "text").lower()
                    if typ == "password":
                        item.fill(password, timeout=1500)
                    elif typ in ("text", "email") and not username_filled(item):
                        # Avoid overwriting hidden search fields; choose the first visible text field on sign-in.
                        name = " ".join(filter(None,[item.get_attribute("name"),item.get_attribute("id"),item.get_attribute("placeholder")])).lower()
                        if any(k in name for k in ("id", "user", "login", "member")):
                            item.fill(username, timeout=1500)
                self.log("아이디/비밀번호 자동 입력을 시도했습니다. 로그인 버튼과 추가 인증은 직접 완료해 주세요.")
            except Exception: pass
        self.log("Chrome이 열렸습니다. 여신금융에 로그인하고 [매입내역 > 기간별 매입내역 조회] 화면까지 이동한 다음 프로그램에서 '현재 화면에서 수집 시작'을 누르세요.")

    def close(self):
        try:
            if self.context: self.context.close()
        finally:
            if self.play: self.play.stop()

    def visible_inputs(self):
        loc = self.page.locator("input:visible")
        found=[]
        for i in range(loc.count()):
            el=loc.nth(i)
            try:
                typ=(el.get_attribute("type") or "text").lower()
                if typ in ("hidden","checkbox","radio","submit","button","file"): continue
                meta=" ".join(filter(None,[el.get_attribute("name"),el.get_attribute("id"),el.get_attribute("placeholder"),el.get_attribute("aria-label"),el.get_attribute("title")]))
                label=el.evaluate("e => {const l=e.labels && e.labels.length ? [...e.labels].map(x=>x.innerText).join(' ') : ''; const p=e.parentElement ? e.parentElement.innerText : ''; return (l+' '+p).slice(0,100)}")
                found.append((el,typ,(meta+" "+label).strip()))
            except Exception: continue
        return found

    def date_locators(self):
        fields=self.visible_inputs(); start=[]; end=[]; dates=[]
        for el,typ,meta in fields:
            m=meta.lower()
            if any(k in m for k in ("시작일","시작일자","조회시작","fromdate","startdate","start_date")): start.append(el)
            elif any(k in m for k in ("종료일","종료일자","조회종료","todate","enddate","end_date")): end.append(el)
            elif typ == "date": dates.append(el)
        if not start and len(dates)>=2: start=[dates[0]]
        if not end and len(dates)>=2: end=[dates[1]]
        if not start or not end:
            # Fallback: first two visible non-password text inputs in the query area, but refuse ambiguous cases.
            text_fields=[el for el,typ,_ in fields if typ in ("text","date")]
            if len(text_fields)>=2 and not start and not end:
                start=[text_fields[0]]; end=[text_fields[1]]
        if not start or not end:
            raise RuntimeError("시작일/종료일 입력칸을 자동으로 찾지 못했습니다. 기간별 매입내역 조회 화면인지 확인해 주세요.")
        return start[0],end[0]

    def set_max_page_size(self):
        """Prefer an all/max rows-per-page option so summary counts and selected rows are not truncated."""
        selects=self.page.locator("select:visible")
        allowed={10,20,30,50,100,200,300,500,999,1000}
        for i in range(selects.count()):
            sel=selects.nth(i)
            try:
                options=sel.locator("option").all()
                labels=[(o.inner_text() or "").strip() for o in options]
                all_opt=next((o for o,label in zip(options,labels) if label in ("전체","전체보기","All")),None)
                if all_opt is not None:
                    value=all_opt.get_attribute("value")
                    if value is not None: sel.select_option(value=value)
                    else: sel.select_option(label=all_opt.inner_text())
                    self.page.wait_for_timeout(500)
                    self.log("조회 결과 표시 건수를 전체로 설정했습니다.")
                    return
                numeric=[]
                for option,label in zip(options,labels):
                    m=re.search(r"^\s*(\d{1,4})\s*(?:건|개)?\s*$",label)
                    if m and int(m.group(1)) in allowed:
                        numeric.append((int(m.group(1)),option))
                # Avoid changing year/month/card selectors: the page-size selector normally offers multiple standard page counts.
                if len(numeric)>=2:
                    _,best=max(numeric,key=lambda pair:pair[0])
                    value=best.get_attribute("value")
                    if value is not None: sel.select_option(value=value)
                    else: sel.select_option(label=best.inner_text())
                    self.page.wait_for_timeout(500)
                    self.log(f"조회 결과 표시 건수를 최대 {max(numeric,key=lambda pair:pair[0])[0]}건으로 설정했습니다.")
                    return
            except Exception: continue

    def fill_query(self, start: date, end: date):
        # Select purchase date as the query basis where a visible select offers it.
        selects=self.page.locator("select:visible")
        for i in range(selects.count()):
            sel=selects.nth(i)
            try:
                opts=sel.locator("option").all_inner_texts()
                match = next((o for o in sel.locator("option").all() if "매입일" in (o.inner_text() or "")), None)
                if match is not None:
                    value = match.get_attribute("value")
                    if value is not None: sel.select_option(value=value)
                    else: sel.select_option(label=match.inner_text())
                    break
            except Exception: pass
        a,b=self.date_locators()
        def fmt(el,d):
            typ=(el.get_attribute("type") or "text").lower()
            meta=" ".join(filter(None,[el.get_attribute("placeholder"),el.get_attribute("value")]))
            if typ=="date" or "-" in meta or "." in meta: return d.strftime("%Y-%m-%d")
            if "yyyymmdd" in meta.lower(): return d.strftime("%Y%m%d")
            return d.strftime("%Y-%m-%d")
        a.fill(fmt(a,start)); b.fill(fmt(b,end))
        # Exact 조회 button preferred to avoid clicking navigation links.
        buttons=self.page.locator("button:visible, input[type=button]:visible, input[type=submit]:visible")
        target=None
        for i in range(buttons.count()):
            el=buttons.nth(i)
            label=(el.inner_text() if (el.evaluate("e=>e.tagName") or "")=="BUTTON" else (el.get_attribute("value") or "" )).strip()
            if label=="조회": target=el; break
        if target is None:
            for i in range(buttons.count()):
                el=buttons.nth(i)
                label=(el.get_attribute("value") or "") + " " + (el.inner_text() if el.evaluate("e=>e.tagName")=="BUTTON" else "")
                if "조회" in label and "상세" not in label: target=el; break
        if target is None:
            raise RuntimeError("조회 버튼을 찾지 못했습니다. 기간별 매입내역 페이지에서 다시 시도해 주세요.")
        target.click(); self.page.wait_for_timeout(1200)
        self.set_max_page_size()

    def result_count(self):
        body=self.page.locator("body").inner_text(timeout=10000)
        patterns=[r"(?:총\s*조회건수|조회\s*건수|총\s*건수|총)\s*[:：]?\s*([\d,]+)\s*건",r"조회결과\s*[:：]?\s*([\d,]+)\s*건"]
        for pattern in patterns:
            hits=re.findall(pattern,body)
            if hits:
                # Largest total-like count generally represents the summary result.
                return max(int(x.replace(",","")) for x in hits)
        # Many versions show daily/merchant summary tables with a 매입건수 column.
        table_counts=self.page.evaluate("""() => {
          const out=[];
          for(const t of document.querySelectorAll('table')){
            const rows=[...t.querySelectorAll('tr')].map(r=>[...r.querySelectorAll('th,td')].map(c=>(c.innerText||'').trim()));
            if(!rows.length) continue;
            let ci=-1, hi=-1;
            for(let r=0;r<Math.min(rows.length,3);r++) for(let c=0;c<rows[r].length;c++) if(rows[r][c].replace(/\\s/g,'').includes('매입건수')) {ci=c;hi=r;}
            if(ci<0) continue;
            const vals=[]; let total=null;
            for(let r=hi+1;r<rows.length;r++){
              const row=rows[r]; if(!row[ci]) continue;
              const n=Number(row[ci].replace(/[^0-9-]/g,''));
              if(!Number.isFinite(n)) continue;
              if(row.join(' ').includes('합계')||row.join(' ').includes('총계')) total=n;
              else if(n>=0) vals.push(n);
            }
            out.push(total!==null?total:vals.reduce((a,b)=>a+b,0));
          }
          return out;
        }""")
        if table_counts:
            return max(int(x) for x in table_counts)
        # Only infer zero when an explicit no-result message is visible.
        if any(x in body for x in ("조회된 내역이 없습니다", "조회 결과가 없습니다", "내역이 없습니다")):
            return 0
        raise RuntimeError("조회 결과에서 정확한 건수를 판독하지 못했습니다. 화면의 매입건수/총건수 표시를 확인해 주세요.")

    def download_detail(self, folder: Path, start: date, end: date):
        # Select every visible summary checkbox (if the page uses row selection).
        checks=self.page.locator("table input[type=checkbox]:visible")
        for i in range(checks.count()):
            try:
                if not checks.nth(i).is_checked(): checks.nth(i).check()
            except Exception: pass
        # Move to detailed list.
        btns=self.page.locator("button:visible, input[type=button]:visible, input[type=submit]:visible, a:visible")
        detail=None
        for i in range(btns.count()):
            el=btns.nth(i)
            try:
                txt=(el.inner_text() if el.evaluate("e=>e.tagName")=="BUTTON" or el.evaluate("e=>e.tagName")=="A" else el.get_attribute("value") or "").strip()
                if "상세조회" in txt or txt=="상세 조회": detail=el; break
            except Exception: pass
        if detail is None:
            raise RuntimeError("상세조회 버튼을 찾지 못했습니다. 자동 수집을 중단하고 화면을 확인해 주세요.")
        detail.click(); self.page.wait_for_timeout(1000)
        # Download from detail page.
        ex=self.page.locator("button:visible, input[type=button]:visible, input[type=submit]:visible, a:visible")
        excel=None
        for i in range(ex.count()):
            el=ex.nth(i)
            try:
                tag=el.evaluate("e=>e.tagName")
                txt=(el.inner_text() if tag in ("BUTTON","A") else el.get_attribute("value") or "").strip()
                if "엑셀" in txt: excel=el; break
            except Exception: pass
        if excel is None:
            raise RuntimeError("상세내역 화면에서 엑셀 다운로드 버튼을 찾지 못했습니다.")
        with self.page.expect_download(timeout=120000) as dlinfo:
            excel.click()
        download=dlinfo.value
        suggested=download.suggested_filename or "purchase.xlsx"
        ext=Path(suggested).suffix or ".xlsx"
        name=f"{start:%Y%m%d}_{end:%Y%m%d}_{int(time.time())}{ext}"
        target=folder/name
        download.save_as(str(target))
        return str(target)

    def collect_one(self, start, end, folder):
        self.fill_query(start,end)
        count=self.result_count()
        if count>MAX_DETAIL_ROWS:
            return count, "split", ""
        if count==0:
            return 0, "empty", ""
        path=self.download_detail(folder,start,end)
        return count, "downloaded", path

# --------------------------- Main GUI ---------------------------
def username_filled(locator):
    try: return bool(locator.input_value(timeout=100))
    except Exception: return False

class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title(APP_NAME); self.geometry("1100x780"); self.minsize(980,680)
        self.config_data={"template_path":"","companies":[]}
        self.load_config()
        self.browser=None; self.browser_thread=None; self.browser_ready=False
        self.browser_commands=queue.Queue(); self.browser_stop_event=threading.Event(); self.stop_event=threading.Event()
        self.events=queue.Queue(); self.worker_active=False; self.current_job_id=None
        # A previous application exit may have left a segment marked as probing.
        # Return these unfinished segments to the retry queue on the next launch.
        con=db_connect()
        con.execute("UPDATE segments SET status='retry' WHERE status='probing'")
        con.commit(); con.close()
        self.build_ui(); self.refresh_company_lists(); self.refresh_template(); self.refresh_jobs()
        self.after(150,self.poll_events)

    def load_config(self):
        try: self.config_data=json.loads(CONFIG_PATH.read_text(encoding="utf-8"))
        except Exception: pass
        self.config_data.setdefault("companies",[]); self.config_data.setdefault("template_path","")

    def save_config(self):
        CONFIG_PATH.write_text(json.dumps(self.config_data,ensure_ascii=False,indent=2),encoding="utf-8")

    def log(self,msg): self.events.put(("log",msg))
    def set_status(self,msg): self.events.put(("status",msg))
    def poll_events(self):
        try:
            while True:
                kind,payload=self.events.get_nowait()
                if kind=="log":
                    self.log_text.configure(state="normal"); self.log_text.insert("end",f"{datetime.now():%H:%M:%S}  {payload}\n"); self.log_text.see("end"); self.log_text.configure(state="disabled")
                elif kind=="status": self.status_var.set(payload)
                elif kind=="company_refresh": self.refresh_company_lists()
                elif kind=="finished": self.worker_active=False; self.start_collect_btn.configure(state="normal"); self.refresh_jobs()
                elif kind=="error": messagebox.showerror("자동수집 오류",payload)
        except queue.Empty: pass
        self.after(150,self.poll_events)

    def build_ui(self):
        top=ttk.Frame(self,padding=(14,12,14,5)); top.pack(fill="x")
        ttk.Label(top,text="WEHAGO 카드매입 자동수집기 v4",font=("맑은 고딕",18,"bold")).pack(anchor="w")
        ttk.Label(top,text="업체별 계정 관리 · 여신금융 기간 자동 분할 수집 · WEHAGO 엑셀 변환",foreground="#555").pack(anchor="w",pady=(3,4))
        self.nb=ttk.Notebook(self); self.nb.pack(fill="both",expand=True,padx=14,pady=8)
        self.company_tab=ttk.Frame(self.nb,padding=12); self.collect_tab=ttk.Frame(self.nb,padding=12); self.convert_tab=ttk.Frame(self.nb,padding=12)
        self.nb.add(self.company_tab,text="업체 관리"); self.nb.add(self.collect_tab,text="자동수집"); self.nb.add(self.convert_tab,text="기존 엑셀 변환")
        self.build_company_tab(); self.build_collect_tab(); self.build_convert_tab()
        bottom=ttk.Frame(self,padding=(14,2,14,12)); bottom.pack(fill="x")
        self.status_var=tk.StringVar(value="준비되었습니다.")
        ttk.Label(bottom,textvariable=self.status_var,foreground="#245b8f").pack(anchor="w")

    def build_company_tab(self):
        pane=ttk.Panedwindow(self.company_tab,orient="horizontal"); pane.pack(fill="both",expand=True)
        left=ttk.LabelFrame(pane,text="등록 업체",padding=10); right=ttk.LabelFrame(pane,text="업체 정보",padding=12)
        pane.add(left,weight=1); pane.add(right,weight=2)
        self.company_list=tk.Listbox(left,height=20,font=("맑은 고딕",10),exportselection=False)
        self.company_list.pack(fill="both",expand=True); self.company_list.bind("<<ListboxSelect>>",self.on_company_select)
        ttk.Button(left,text="새 업체",command=self.clear_company_form).pack(fill="x",pady=(8,0))
        self.company_name=tk.StringVar(); self.company_user=tk.StringVar(); self.company_pw=tk.StringVar()
        for label,var,show in [("업체명",self.company_name,""),("여신금융 아이디",self.company_user,""),("여신금융 비밀번호",self.company_pw,"•")]:
            ttk.Label(right,text=label).pack(anchor="w",pady=(5,2))
            ttk.Entry(right,textvariable=var,show=show).pack(fill="x")
        ttk.Label(right,text="비밀번호는 설정 파일에 저장하지 않고 Windows 자격 증명 관리자에 별도 보관합니다.",foreground="#666",wraplength=550).pack(anchor="w",pady=8)
        row=ttk.Frame(right); row.pack(fill="x",pady=8)
        ttk.Button(row,text="업체 저장/수정",command=self.save_company).pack(side="left")
        ttk.Button(row,text="선택 업체 삭제",command=self.delete_company).pack(side="left",padx=6)
        ttk.Button(row,text="비밀번호 지우기",command=self.clear_company_password).pack(side="left")

    def build_collect_tab(self):
        form=ttk.LabelFrame(self.collect_tab,text="수집 조건",padding=12); form.pack(fill="x")
        ttk.Label(form,text="업체").grid(row=0,column=0,sticky="w",padx=4,pady=4)
        self.collect_company=tk.StringVar(); self.company_combo=ttk.Combobox(form,textvariable=self.collect_company,state="readonly",width=30)
        self.company_combo.grid(row=0,column=1,sticky="w",padx=4,pady=4)
        ttk.Label(form,text="수집 시작일 (YYYY-MM-DD)").grid(row=1,column=0,sticky="w",padx=4,pady=4)
        self.start_var=tk.StringVar(value=date.today().replace(day=1).strftime("%Y-%m-%d"))
        ttk.Entry(form,textvariable=self.start_var,width=22).grid(row=1,column=1,sticky="w",padx=4,pady=4)
        ttk.Label(form,text="수집 종료일 (YYYY-MM-DD)").grid(row=2,column=0,sticky="w",padx=4,pady=4)
        self.end_var=tk.StringVar(value=date.today().strftime("%Y-%m-%d"))
        ttk.Entry(form,textvariable=self.end_var,width=22).grid(row=2,column=1,sticky="w",padx=4,pady=4)
        ttk.Label(form,text="조회 기준").grid(row=3,column=0,sticky="w",padx=4,pady=4)
        ttk.Label(form,text="매입일 (자동 선택 시도)",foreground="#555").grid(row=3,column=1,sticky="w",padx=4,pady=4)
        self.template_status=ttk.Label(form,text="WEHAGO 서식 미등록",foreground="#a55")
        self.template_status.grid(row=4,column=0,columnspan=3,sticky="w",padx=4,pady=6)
        tr=ttk.Frame(form); tr.grid(row=5,column=0,columnspan=3,sticky="w",padx=4,pady=3)
        ttk.Button(tr,text="WEHAGO 업로드 서식 등록/변경",command=self.choose_template).pack(side="left")
        act=ttk.LabelFrame(self.collect_tab,text="자동수집 실행",padding=12); act.pack(fill="x",pady=10)
        self.open_browser_btn=ttk.Button(act,text="1. 여신금융 로그인 화면 열기",command=self.open_browser); self.open_browser_btn.pack(side="left")
        self.start_collect_btn=ttk.Button(act,text="2. 현재 화면에서 수집 시작",command=self.start_collection); self.start_collect_btn.pack(side="left",padx=8)
        ttk.Button(act,text="일시중지",command=self.pause_collection).pack(side="left")
        ttk.Button(act,text="마지막 작업 이어하기",command=self.resume_job).pack(side="left",padx=8)
        ttk.Label(act,text="Chrome에서 로그인/추가인증 후 [매입내역 > 기간별 매입내역 조회]로 이동하고, 가맹점그룹과 카드사 선택을 확인한 다음 2번을 누르세요.",foreground="#555",wraplength=850).pack(anchor="w",pady=(10,0))
        hist=ttk.LabelFrame(self.collect_tab,text="수집 구간 이력",padding=8); hist.pack(fill="both",expand=True)
        cols=("start","end","count","state","file")
        self.segment_tree=ttk.Treeview(hist,columns=cols,show="headings",height=8)
        for c,t,w in [("start","시작일",105),("end","종료일",105),("count","조회 건수",90),("state","상태",110),("file","다운로드 파일",470)]:
            self.segment_tree.heading(c,text=t); self.segment_tree.column(c,width=w,anchor="w")
        self.segment_tree.pack(fill="both",expand=True)
        logf=ttk.LabelFrame(self.collect_tab,text="작업 로그",padding=8); logf.pack(fill="both",expand=True,pady=(8,0))
        self.log_text=tk.Text(logf,height=7,state="disabled",font=("Consolas",9)); self.log_text.pack(fill="both",expand=True)

    def build_convert_tab(self):
        box=ttk.LabelFrame(self.convert_tab,text="기존에 다운로드한 여신금융 엑셀 변환",padding=12); box.pack(fill="both",expand=True)
        ttk.Label(box,text="홈페이지 자동수집 없이 이미 가지고 있는 기간별 매입내역 파일도 기존처럼 여러 개 선택해 WEHAGO 업로드 파일로 변환할 수 있습니다.",wraplength=850).pack(anchor="w",pady=(0,8))
        row=ttk.Frame(box); row.pack(fill="x")
        ttk.Button(row,text="원본 엑셀 여러 개 선택",command=self.add_manual_files).pack(side="left")
        ttk.Button(row,text="선택 파일 제거",command=self.remove_manual_files).pack(side="left",padx=6)
        self.manual_list=tk.Listbox(box,selectmode=tk.EXTENDED,height=12,font=("맑은 고딕",9)); self.manual_list.pack(fill="both",expand=True,pady=10)
        ttk.Button(box,text="WEHAGO 업로드 엑셀로 변환 및 저장",command=self.convert_manual).pack(fill="x",ipady=8)
        self.manual_paths=[]

    # ----- company operations -----
    def refresh_company_lists(self):
        self.company_list.delete(0,"end")
        for c in self.config_data.get("companies",[]): self.company_list.insert("end",c.get("name",""))
        names=[c.get("name","") for c in self.config_data.get("companies",[])]
        self.company_combo["values"]=names
        if names and not self.collect_company.get(): self.collect_company.set(names[0])

    def selected_company(self):
        name=self.collect_company.get()
        return next((c for c in self.config_data["companies"] if c.get("name")==name),None)

    def on_company_select(self,_=None):
        sel=self.company_list.curselection()
        if not sel: return
        c=self.config_data["companies"][sel[0]]
        self.company_name.set(c.get("name","")); self.company_user.set(c.get("username",""))
        self.company_pw.set(keyring_get(c.get("name",""),c.get("username","")))

    def clear_company_form(self):
        self.company_list.selection_clear(0,"end"); self.company_name.set(""); self.company_user.set(""); self.company_pw.set("")

    def save_company(self):
        name=self.company_name.get().strip(); username=self.company_user.get().strip(); password=self.company_pw.get()
        if not name or not username:
            messagebox.showwarning("입력 필요","업체명과 여신금융 아이디를 입력해 주세요."); return
        companies=self.config_data["companies"]
        old=next((c for c in companies if c.get("name")==name),None)
        if old and old.get("username")!=username: keyring_delete(old["name"],old.get("username",""))
        if password:
            try: keyring_set(name,username,password)
            except Exception as e:
                messagebox.showerror("비밀번호 저장 실패",str(e)); return
        if old:
            old["username"]=username
        else:
            companies.append({"name":name,"username":username})
        self.save_config(); self.refresh_company_lists(); self.collect_company.set(name)
        self.log(f"업체 정보 저장: {name} (비밀번호는 Windows 자격 증명 관리자 보관)")
        messagebox.showinfo("저장 완료",f"{name} 업체 정보를 저장했습니다.")

    def delete_company(self):
        sel=self.company_list.curselection()
        if not sel: return
        c=self.config_data["companies"][sel[0]]
        if not messagebox.askyesno("업체 삭제",f"{c['name']} 업체를 삭제할까요? 저장된 비밀번호도 삭제합니다."): return
        keyring_delete(c["name"],c.get("username","")); self.config_data["companies"].pop(sel[0]); self.save_config(); self.refresh_company_lists(); self.clear_company_form()

    def clear_company_password(self):
        name=self.company_name.get().strip(); user=self.company_user.get().strip()
        keyring_delete(name,user); self.company_pw.set(""); self.log(f"{name} 비밀번호를 Windows 자격 증명 관리자에서 삭제했습니다.")

    # ----- template / manual conversion -----
    def choose_template(self):
        p=filedialog.askopenfilename(title="WEHAGO 업로드 서식 선택",filetypes=[("Excel 파일","*.xls *.xlsx")])
        if p: self.config_data["template_path"]=p; self.save_config(); self.refresh_template()

    def refresh_template(self):
        p=self.config_data.get("template_path","")
        label=f"등록된 WEHAGO 서식: {p}" if p and os.path.exists(p) else "WEHAGO 업로드 서식을 등록해 주세요."
        if hasattr(self,"template_status"): self.template_status.config(text=label,foreground="#246b45" if p and os.path.exists(p) else "#a55")

    def add_manual_files(self):
        paths=filedialog.askopenfilenames(title="기간별 매입내역 파일 선택",filetypes=[("Excel 파일","*.xls *.xlsx")])
        for p in paths:
            if p not in self.manual_paths: self.manual_paths.append(p); self.manual_list.insert("end",p)

    def remove_manual_files(self):
        for i in reversed(self.manual_list.curselection()): self.manual_list.delete(i); self.manual_paths.pop(i)

    def convert_paths(self,paths,company=""):
        template=self.config_data.get("template_path","")
        if not template or not os.path.exists(template): raise RuntimeError("먼저 WEHAGO 업로드 서식을 등록해 주세요.")
        rows,details=transform(paths)
        if not rows: raise RuntimeError("변환할 거래내역이 없습니다.")
        default=f"{company + '_' if company else ''}WEHAGO_카드매입_변환완료.xlsx"
        out=filedialog.asksaveasfilename(title="WEHAGO 업로드 파일 저장",defaultextension=".xlsx",initialfile=default,filetypes=[("Excel 통합문서","*.xlsx")])
        if not out: return
        save_output(template,rows,out)
        fee=sum(int(r[6] or 0) for r in rows); amount=sum(int(r[5] or 0) for r in rows); paid=sum(int(r[7] or 0) for r in rows)
        messagebox.showinfo("변환 완료",f"총 {len(rows):,}건\n매입금액: {amount:,}원\n수수료합계(B): {fee:,}원\n지급금액: {paid:,}원\n\n저장: {out}")
        self.set_status(f"변환 완료: {len(rows):,}건")

    def convert_manual(self):
        if not self.manual_paths: messagebox.showwarning("파일 필요","원본 엑셀을 먼저 선택해 주세요."); return
        try: self.convert_paths(self.manual_paths)
        except Exception as e: messagebox.showerror("변환 오류",str(e))

    # ----- browser / jobs -----
    def open_browser(self):
        if self.browser_thread and self.browser_thread.is_alive():
            messagebox.showinfo("브라우저 실행 중","열려 있는 Chrome에서 로그인과 화면 이동을 진행해 주세요."); return
        company=self.selected_company()
        if not company: messagebox.showwarning("업체 선택","업체 관리에서 업체와 계정을 먼저 등록해 주세요."); return
        pw=keyring_get(company["name"],company["username"])
        if not pw: messagebox.showwarning("비밀번호 필요","업체 관리에서 여신금융 비밀번호를 입력하고 저장해 주세요."); return
        if sync_playwright is None: messagebox.showerror("설치 필요","브라우저 자동수집 모듈이 없습니다. install.bat을 실행해 주세요."); return
        self.browser_stop_event.clear()
        self.browser_thread=threading.Thread(target=self._browser_session_worker,args=(company,pw),daemon=True)
        self.browser_thread.start()

    def _browser_session_worker(self,company,pw):
        """Own all Playwright calls on this one thread (Playwright sync API is thread-affine)."""
        try:
            self.browser=CardsalesBrowser(self.log); self.browser.open(company.get("username",""),pw)
            self.browser_ready=True; self.set_status("Chrome 로그인 준비 완료: 로그인 후 기간별 매입내역 화면으로 이동하세요.")
            while not self.browser_stop_event.is_set():
                try: command=self.browser_commands.get(timeout=0.5)
                except queue.Empty: continue
                if command[0]=="stop": break
                if command[0]=="collect":
                    _,jid,company_name,a,b,resume=command
                    self._collect_worker(jid,company_name,a,b,resume)
        except Exception as e:
            self.log(f"Chrome 실행/세션 오류: {e}"); self.events.put(("error",str(e)))
        finally:
            self.browser_ready=False
            try:
                if self.browser: self.browser.close()
            except Exception: pass
            self.browser=None

    def validate_dates(self):
        try:
            a=datetime.strptime(self.start_var.get().strip(),"%Y-%m-%d").date()
            b=datetime.strptime(self.end_var.get().strip(),"%Y-%m-%d").date()
        except ValueError: raise ValueError("날짜는 YYYY-MM-DD 형식으로 입력해 주세요.")
        if a>b: raise ValueError("시작일은 종료일보다 늦을 수 없습니다.")
        return a,b

    def create_job(self,company,a,b):
        import uuid
        jid=uuid.uuid4().hex
        con=db_connect()
        con.execute("INSERT INTO jobs(job_id,company,start_date,end_date,template_path,status,created_at) VALUES(?,?,?,?,?,?,?)",(jid,company,a.isoformat(),b.isoformat(),self.config_data.get("template_path",""),"running",datetime.now().isoformat(timespec="seconds")))
        con.execute("INSERT INTO segments(job_id,start_date,end_date,status) VALUES(?,?,?,?)",(jid,a.isoformat(),b.isoformat(),"queued"))
        con.commit(); con.close(); return jid

    def start_collection(self):
        if not self.browser_ready or not self.browser or not self.browser.page:
            messagebox.showwarning("브라우저 연결 필요","먼저 1번을 눌러 Chrome을 열고 로그인한 뒤 기간별 매입내역 조회 화면으로 이동해 주세요."); return
        if self.worker_active: return
        try: a,b=self.validate_dates()
        except ValueError as e: messagebox.showwarning("기간 확인",str(e)); return
        company=self.selected_company()
        if not company: messagebox.showwarning("업체 선택","수집할 업체를 선택해 주세요."); return
        if not self.config_data.get("template_path") or not os.path.exists(self.config_data["template_path"]):
            messagebox.showwarning("WEHAGO 서식 필요","WEHAGO 업로드 서식을 먼저 등록해 주세요."); return
        jid=self.create_job(company["name"],a,b); self.current_job_id=jid
        self.run_job_thread(jid,company["name"],a,b,resume=False)

    def latest_incomplete_job(self):
        con=db_connect(); row=con.execute("SELECT job_id,company,start_date,end_date FROM jobs WHERE status='running' ORDER BY created_at DESC LIMIT 1").fetchone(); con.close(); return row

    def resume_job(self):
        if not self.browser_ready or not self.browser or not self.browser.page:
            messagebox.showwarning("브라우저 연결 필요","먼저 Chrome에서 로그인하고 기간별 매입내역 조회 화면으로 이동해 주세요."); return
        if self.worker_active: return
        row=self.latest_incomplete_job()
        if not row: messagebox.showinfo("이어할 작업 없음","미완료된 수집 작업이 없습니다."); return
        jid,company,start,end=row; self.current_job_id=jid
        self.collect_company.set(company); self.start_var.set(start); self.end_var.set(end)
        self.run_job_thread(jid,company,date.fromisoformat(start),date.fromisoformat(end),resume=True)

    def run_job_thread(self,jid,company,a,b,resume):
        self.worker_active=True; self.start_collect_btn.configure(state="disabled"); self.stop_event.clear()
        self.nb.select(self.collect_tab)
        # Queue work to the same thread that owns the Playwright page.
        self.browser_commands.put(("collect",jid,company,a,b,resume))

    def pause_collection(self):
        self.stop_event.set(); self.log("일시중지를 요청했습니다. 현재 처리 중인 화면 작업이 끝나는 시점에 멈춥니다.")

    def _collect_worker(self,jid,company,a,b,resume):
        con=db_connect()
        try:
            self.log(f"{company}: {a} ~ {b} 수집 시작")
            while not self.stop_event.is_set():
                row=con.execute("SELECT segment_id,start_date,end_date FROM segments WHERE job_id=? AND status IN ('queued','retry') ORDER BY segment_id LIMIT 1",(jid,)).fetchone()
                if not row: break
                sid,ss,ee=row; ds=date.fromisoformat(ss); de=date.fromisoformat(ee)
                con.execute("UPDATE segments SET status='probing',error='' WHERE segment_id=?",(sid,)); con.commit()
                self.log(f"조회: {ds:%Y-%m-%d} ~ {de:%Y-%m-%d}")
                count,status,path=self.browser.collect_one(ds,de,DOWNLOAD_DIR)
                if status=="split":
                    halves=split_inclusive(ds,de)
                    if not halves:
                        raise RuntimeError(f"{ds} 하루 데이터가 {count:,}건입니다. 기간 분할로는 처리할 수 없습니다. 홈페이지의 대용량 데이터 요청 절차를 확인해 주세요.")
                    con.execute("UPDATE segments SET count=?,status='split' WHERE segment_id=?",(count,sid))
                    for x,y in halves:
                        con.execute("INSERT OR IGNORE INTO segments(job_id,start_date,end_date,status) VALUES(?,?,?,'queued')",(jid,x.isoformat(),y.isoformat()))
                    con.commit(); self.log(f"{count:,}건 확인 → {ds:%m-%d}~{de:%m-%d} 구간을 두 구간으로 자동 분할")
                    self.after(0,self.refresh_jobs); continue
                con.execute("UPDATE segments SET count=?,status=?,file_path=? WHERE segment_id=?",(count,status,path,sid)); con.commit()
                if status=="downloaded": self.log(f"다운로드 완료: {count:,}건 ({os.path.basename(path)})")
                else: self.log(f"데이터 없음: {ds}~{de}")
                self.after(0,self.refresh_jobs)
            pending=con.execute("SELECT COUNT(*) FROM segments WHERE job_id=? AND status IN ('queued','retry','probing')",(jid,)).fetchone()[0]
            if pending or self.stop_event.is_set():
                con.execute("UPDATE jobs SET status='running' WHERE job_id=?",(jid,)); con.commit()
                self.log("수집이 일시 중지되었습니다. Chrome 로그인 상태를 유지한 뒤 '마지막 작업 이어하기'를 누르면 미완료 구간부터 재개합니다.")
            else:
                paths=[r[0] for r in con.execute("SELECT file_path FROM segments WHERE job_id=? AND status='downloaded' ORDER BY segment_id",(jid,)).fetchall() if r[0] and os.path.exists(r[0])]
                if not paths:
                    con.execute("UPDATE jobs SET status='completed' WHERE job_id=?",(jid,)); con.commit()
                    self.log("해당 기간에 수집할 거래내역이 없습니다.")
                else:
                    job=con.execute("SELECT template_path FROM jobs WHERE job_id=?",(jid,)).fetchone(); template=job[0]
                    rows,details=transform(paths)
                    out=DOWNLOAD_DIR/f"{company}_{a:%Y%m%d}_{b:%Y%m%d}_WEHAGO_완료.xlsx"
                    save_output(template,rows,str(out))
                    con.execute("UPDATE jobs SET status='completed',output_path=? WHERE job_id=?",(str(out),jid)); con.commit()
                    fee=sum(int(r[6] or 0) for r in rows); amt=sum(int(r[5] or 0) for r in rows); paid=sum(int(r[7] or 0) for r in rows)
                    self.log(f"최종 WEHAGO 엑셀 생성: {len(rows):,}건 / 매입 {amt:,}원 / 수수료 {fee:,}원 / 지급 {paid:,}원")
                    self.log(f"저장 위치: {out}")
                    self.events.put(("status",f"수집 및 변환 완료: {len(rows):,}건"))
                    self.events.put(("finished",None))
                    self.after(0,lambda p=str(out): messagebox.showinfo("자동수집 및 변환 완료",f"총 {len(rows):,}건\n매입금액: {amt:,}원\n수수료합계(B): {fee:,}원\n지급금액: {paid:,}원\n\n저장 파일:\n{p}"))
        except Exception as e:
            try:
                con.execute("UPDATE segments SET status='retry',error=? WHERE job_id=? AND status IN ('probing','queued')",(str(e)[:1000],jid)); con.commit()
                con.execute("UPDATE jobs SET status='running' WHERE job_id=?",(jid,)); con.commit()
            except Exception: pass
            self.log(f"오류: {e}"); self.events.put(("error",f"{e}\n\n사이트 화면 구조가 변경되었거나 현재 페이지가 기간별 매입내역 화면이 아닐 수 있습니다."))
        finally:
            con.close(); self.events.put(("finished",None)); self.after(0,self.refresh_jobs)

    def refresh_jobs(self):
        if not hasattr(self,"segment_tree"): return
        for item in self.segment_tree.get_children(): self.segment_tree.delete(item)
        jid=self.current_job_id
        if not jid:
            row=self.latest_incomplete_job()
            if row: jid=row[0]
        if not jid: return
        con=db_connect()
        rows=con.execute("SELECT start_date,end_date,COALESCE(count,''),status,file_path FROM segments WHERE job_id=? ORDER BY segment_id",(jid,)).fetchall(); con.close()
        labels={"queued":"대기","probing":"조회 중","split":"분할 완료","downloaded":"다운로드 완료","empty":"데이터 없음","retry":"재시도 필요"}
        for row in rows: self.segment_tree.insert("","end",values=(row[0],row[1],row[2],labels.get(row[3],row[3]),row[4]))

    def on_close(self):
        self.stop_event.set(); self.browser_stop_event.set()
        try: self.browser_commands.put(("stop",))
        except Exception: pass
        # Leave downloaded files and SQLite history so a paused job can resume next time.
        self.destroy()

if __name__ == "__main__":
    app=App(); app.protocol("WM_DELETE_WINDOW",app.on_close); app.mainloop()