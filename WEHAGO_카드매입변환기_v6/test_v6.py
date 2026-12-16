from pathlib import Path
from datetime import date
from openpyxl import Workbook, load_workbook
from WEHAGO_카드매입변환기_v6 import transform, save_output, safe_filename, HEADERS


def make_source(path: Path):
    wb = Workbook()
    ws = wb.active
    ws.title = "기간별매입내역"
    ws.append(["기간별 매입내역 조회 - 세부내역"])
    ws.append(["건수", "30", "합계", "2,682,000"])
    ws.append(["No.", "거래일자", "매입일자", "승인번호", "카드사", "제휴카드사", "카드번호", "카드종류",
               "매입금액", "가맹점수수료", "수수료포인트", "수수료포인트률", "기타수수료",
               "수수료합계(B)", "부가세대리납부금액(C)", "지급금액(A-B-C)", "지급예정일", "MPM QR결제여부"])
    # Keep known test totals: amount 2,682,000 / fee 5,319 / payout 2,676,681.
    for i in range(30):
        if i == 0:
            amount, fee = 94_000, 141
        else:
            amount = 89_241 + (1 if i <= 11 else 0)
            fee = 178 + (1 if i <= 16 else 0)
        ws.append([i + 1, date(2026, 11, 30), date(2026, 12, 1), f"{42902420+i}", "농협NH카드", None,
                   "6243-63*-*-*", "체크카드", amount, fee, 0, 0, 0, fee, 0, amount-fee,
                   "20261202", "-"])
    wb.save(path)


def make_template(path: Path):
    wb = Workbook()
    ws = wb.active
    ws.title = "신용카드 매출"
    ws.append(HEADERS)
    ws.append([date(2026, 1, 1), "SAMPLE", "카드사", "1234", "체크카드", 100, 2, 98, date(2026, 1, 2)])
    for cell in ws[1]:
        cell.number_format = "@"
    wb.save(path)


def test_sample_fee_mapping_and_totals(tmp_path):
    source = tmp_path / "sample_period.xlsx"
    make_source(source)
    rows, details = transform([str(source)])
    assert len(rows) == 30
    assert details == [(source.name, 30)]
    assert sum(r[5] for r in rows) == 2_682_000
    assert sum(r[6] for r in rows) == 5_319  # 수수료합계(B) -> WEHAGO 수수료
    assert sum(r[7] for r in rows) == 2_676_681


def test_multiple_period_files_are_combined_without_silent_dedup(tmp_path):
    source = tmp_path / "period.xlsx"
    make_source(source)
    rows, details = transform([str(source), str(source)])
    assert len(rows) == 60
    assert len(details) == 2
    assert sum(r[6] for r in rows) == 10_638


def test_output_uses_registered_template_and_fee_column(tmp_path):
    source = tmp_path / "period.xlsx"
    template = tmp_path / "template.xlsx"
    output = tmp_path / "상호_WEHAGO_카드매입_업로드.xlsx"
    make_source(source)
    make_template(template)
    rows, _ = transform([str(source)])
    save_output(str(template), rows, str(output))
    wb = load_workbook(output, data_only=True)
    ws = wb["신용카드 매출"]
    assert [ws.cell(1, c).value for c in range(1, 10)] == HEADERS
    assert ws.max_row == 31
    assert ws.cell(2, 7).value == 141
    assert ws.cell(31, 7).value is not None
    assert sum(ws.cell(r, 7).value for r in range(2, 32)) == 5_319


def test_company_filename_sanitization():
    assert safe_filename("가나다상사") == "가나다상사"
    assert safe_filename("가나/다:상사") == "가나_다_상사"


def test_legacy_xls_template_is_automatically_converted(tmp_path, monkeypatch):
    import WEHAGO_카드매입변환기_v6 as app_module
    from openpyxl import Workbook

    legacy_path = tmp_path / "creditcard_sales_excel.xls"
    legacy_path.write_bytes(b"placeholder-xls")
    converted_path = tmp_path / "converted_template.xlsx"
    make_template(converted_path)
    monkeypatch.setattr(app_module, "convert_legacy_xls_template", lambda path: str(converted_path))
    assert app_module.ensure_xlsx_template(legacy_path) == str(converted_path)


def test_save_output_accepts_registered_xls_template(tmp_path, monkeypatch):
    import WEHAGO_카드매입변환기_v6 as app_module

    source = tmp_path / "period.xlsx"
    legacy_template = tmp_path / "creditcard_sales_excel.xls"
    converted_template = tmp_path / "converted_template.xlsx"
    output = tmp_path / "상호_WEHAGO_카드매입_업로드.xlsx"
    make_source(source)
    make_template(converted_template)
    legacy_template.write_bytes(b"placeholder-xls")
    monkeypatch.setattr(app_module, "convert_legacy_xls_template", lambda path: str(converted_template))
    rows, _ = transform([str(source)])
    save_output(str(legacy_template), rows, str(output))
    wb = load_workbook(output, data_only=True)
    ws = wb["신용카드 매출"]
    assert ws.max_row == 31
    assert sum(ws.cell(r, 7).value for r in range(2, 32)) == 5_319


def test_xls_converter_copies_template_headers_and_sheet(tmp_path, monkeypatch):
    import sys
    import types
    import WEHAGO_카드매입변환기_v6 as app_module

    legacy_file = tmp_path / "creditcard_sales_excel.xls"
    legacy_file.write_bytes(b"fake-biff-workbook")

    class FakeCell:
        def __init__(self, value):
            self.value = value
            self.ctype = 1  # XL_CELL_TEXT
            self.xf_index = 0

    class FakeSheet:
        name = "신용카드 매출"
        nrows = 1
        ncols = len(HEADERS)
        merged_cells = []
        colinfo_map = {}
        rowinfo_map = {}

        def cell(self, row, col):
            return FakeCell(HEADERS[col])

    fake_xlrd = types.ModuleType("xlrd")
    fake_xlrd.XL_CELL_EMPTY = 0
    fake_xlrd.XL_CELL_TEXT = 1
    fake_xlrd.XL_CELL_NUMBER = 2
    fake_xlrd.XL_CELL_DATE = 3
    fake_xlrd.XL_CELL_BOOLEAN = 4
    fake_xlrd.XL_CELL_ERROR = 5
    fake_xlrd.XL_CELL_BLANK = 6
    fake_xlrd.open_workbook = lambda *args, **kwargs: types.SimpleNamespace(
        sheets=lambda: [FakeSheet()],
        datemode=0,
        colour_map={},
        xf_list=[types.SimpleNamespace(font_index=0, format_key=0, background=None, alignment=None)],
        font_list=[types.SimpleNamespace(name="Arial", height=220, bold=0, weight=400,
                                         italic=0, underline_type=0, struck_out=0, colour_index=-1)],
        format_map={},
    )
    monkeypatch.setitem(sys.modules, "xlrd", fake_xlrd)

    converted = app_module.convert_legacy_xls_template(legacy_file)
    wb = load_workbook(converted, read_only=True, data_only=True)
    ws = wb["신용카드 매출"]
    assert [ws.cell(1, col).value for col in range(1, 10)] == HEADERS
    wb.close()