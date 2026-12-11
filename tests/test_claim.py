from dataclasses import replace
from openpyxl import Workbook
from openpyxl.styles import Alignment
import pytest
from sheetclaim import Claim, verify


@pytest.fixture
def accounts(tmp_path):
    path = tmp_path / "accounts.xlsx"
    book = Workbook()
    s = book.active
    s.title = "Report"
    for address, value in {"A1": "단위: 백만원", "B2": "3개월", "D2": "연간",
                           "B3": 2025, "D3": 2025, "A4": "매출", "B4": 77,
                           "D4": 282, "A5": "Earnings per share:", "A6": "Diluted",
                           "D6": 13.64, "A7": "마진", "D7": 0.25, "A8": "합계",
                           "D8": "=SUM(D4:D6)"}.items():
        s[address] = value
    s.merge_cells("B2:C2")
    s.merge_cells("D2:E2")
    s["D7"].number_format = "0%"
    book.save(path)
    return path


def test_period_with_evidence(accounts):
    c = Claim("Report", "B4", "매출", 77, "million", 2025, 12)
    result = verify(accounts, c)
    assert result.status == "mismatch" and result.evidence["B2"] == "3개월"
    assert verify(accounts, replace(c, months=3)).status == "match"
    assert verify(accounts, replace(c, value=282000000, unit="one", cell="D4")).status == "match"


@pytest.mark.parametrize("metric,cell,num,unit", [
    ("Earnings per share Diluted", "D6", 13.64, "per_share"),
    ("마진", "D7", 25, "percent"),
])
def test_units(accounts, metric, cell, num, unit):
    c = Claim("Report", cell, metric, num, unit, 2025, 12)
    assert verify(accounts, c).status == "match"
    assert verify(accounts, replace(c, unit="million")).status == "mismatch"


def test_missing_units_and_formula(accounts):
    c = Claim("Report", "D4", "매출", 282, "million", 2025, 12)
    assert verify(accounts, c, region="A2:D4").status == "insufficient"
    assert verify(accounts, replace(c, cell="D8")).status == "insufficient"
    assert verify(accounts, replace(c, metric="다른 항목")).status == "mismatch"


@pytest.mark.parametrize(("header", "merge", "months"), [
    ("당1분기", False, 3),
    ("당2분기", True, 6),
    ("당3분기", False, 9),
    ("당3분기", True, 9),
    ("당4분기", True, 12),
    ("당반기", True, 6),
    ("분기", True, None),
])
def test_korean_cumulative_period(tmp_path, header, merge, months):
    path = tmp_path / "quarter.xlsx"
    book = Workbook()
    sheet = book.active
    sheet.title = "손익계산서"
    for coordinate, value in {
        "A1": "(단위: 백만원)", "B3": header, "B4": "3개월", "C4": "누적",
        "B5": 2025, "C5": 2025, "A7": "매출액", "B7": 1000, "C7": 2900,
        "D7": 2900, "D5": 2025,
    }.items():
        sheet[coordinate] = value
    if merge:
        sheet.merge_cells("B3:D3")
    else:
        sheet["C3"] = header
    book.save(path)

    claim = Claim(sheet.title, "C7", "매출액", 2900, "million", 2025, 3)
    if months is None:
        assert verify(path, claim).status == "insufficient"
    else:
        result = verify(path, replace(claim, months=months))
        assert result.status == "match"
        assert result.evidence["C4"] == "누적"
        assert result.evidence["B3" if merge else "C3"] == header
        if months != 3:
            assert verify(path, claim).status == "mismatch"
    if header != "당반기":  # The existing parser treats 반기 as a separate six-month header.
        assert verify(path, replace(claim, cell="B7", value=1000)).status == "match"
        assert verify(path, replace(claim, cell="D7")).status == "match"


def test_cumulative_period_under_unmerged_centered_quarter(tmp_path):
    path = tmp_path / "centered-quarter.xlsx"
    book = Workbook()
    sheet = book.active
    for coordinate, value in {
        "A1": "(단위: 백만원)", "B3": "당3분기", "B4": "3개월", "C4": "누적",
        "B5": 2025, "C5": 2025, "A7": "매출액", "B7": 1000, "C7": 2900,
    }.items():
        sheet[coordinate] = value
    for coordinate in ("B3", "C3"):
        sheet[coordinate].alignment = Alignment(horizontal="centerContinuous")
    book.save(path)

    claim = Claim(sheet.title, "C7", "매출액", 2900, "million", 2025, 9)
    result = verify(path, claim)
    assert result.status == "match"
    assert result.evidence["B3"] == "당3분기"
    assert result.evidence["C4"] == "누적"
    assert verify(path, replace(claim, months=3)).status == "mismatch"
    assert verify(path, replace(claim, cell="B7", value=1000, months=3)).status == "match"
