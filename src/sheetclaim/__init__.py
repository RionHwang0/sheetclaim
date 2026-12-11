"""Check a structured numeric claim using only evidence in a local worksheet."""

from __future__ import annotations

import re
from dataclasses import asdict, dataclass
from decimal import Decimal, InvalidOperation
from pathlib import Path
from zipfile import ZipFile

from openpyxl import load_workbook
from openpyxl.utils.cell import coordinate_to_tuple, range_boundaries


@dataclass(frozen=True)
class Claim:
    sheet: str
    cell: str
    metric: str
    value: str | int | float
    unit: str
    year: int
    months: int


@dataclass(frozen=True)
class Result:
    status: str
    reasons: list[str]
    evidence: dict[str, str]

    def as_dict(self):
        return asdict(self)


SCALES = {"one": 1, "thousand": 1000, "million": 10**6, "billion": 10**9,
          "ten_thousand": 10**4, "hundred_million": 10**8}
UNITS = {
    "million": r"\bmillions?\b|백만\s*원",
    "thousand": r"\bthousands?\b|천\s*원",
    "billion": r"\bbillions?\b|십억\s*원",
    "hundred_million": r"(?<!십)억\s*원",
    "ten_thousand": r"(?<!백)만\s*원",
    "one": r"\bunits?\s*[:=]\s*(?:dollars|ones|units)\b|단위\s*[:：]\s*원(?:\s|\)|$)",
}
DURATIONS = {
    3: r"\b(?:three|3) months?\b|\bquarter(?:ly)?\b|\bq[1-4]\b|3\s*개월|분기",
    6: r"\b(?:six|6) months?\b|6\s*개월|반기",
    9: r"\b(?:nine|9) months?\b|9\s*개월",
    12: r"\b(?:twelve|12) months?\b|\b(?:fiscal year|year ended|annual)\b|12\s*개월|연간",
}


def _label(value):
    return " ".join(str(value or "").strip(" :：").casefold().split())


def verify(path: str | Path, claim: Claim, *, region: str | None = None) -> Result:
    """Verify one value; region optionally bounds the table including its headers."""
    if claim.unit not in {*SCALES, "per_share", "percent"} or claim.months not in DURATIONS:
        raise ValueError("Unsupported unit or period length")
    if not claim.metric.strip() or not re.fullmatch(r"[A-Za-z]{1,3}[1-9][0-9]{0,6}", claim.cell):
        raise ValueError("A metric and a single A1 cell address are required")
    try:
        expected = Decimal(str(claim.value))
    except InvalidOperation as exc:
        raise ValueError("value must be numeric") from exc
    if not expected.is_finite():
        raise ValueError("value must be finite")
    with ZipFile(path) as archive:
        if sum(f.file_size for f in archive.infolist()) > 128 * 1024 * 1024:
            raise ValueError("Workbook exceeds the 128 MiB uncompressed limit")
    book = load_workbook(path, data_only=False, keep_links=False)
    try:
        if claim.sheet not in book.sheetnames:
            return Result("insufficient", ["Sheet is absent"], {})
        return _verify_sheet(book[claim.sheet], claim, expected, region)
    finally:
        book.close()


def _verify_sheet(sheet, claim, expected, region):
    row, col = coordinate_to_tuple(claim.cell.upper())
    if row > 1048576 or col > 16384:
        raise ValueError("Cell is outside the Excel grid")
    left, top = 1, 1
    if region:
        left, top, right, bottom = range_boundaries(region.upper())
        if None in (left, top, right, bottom) or not (left <= col <= right and top <= row <= bottom):
            raise ValueError("region must contain the cited cell")
    if (row - top + 1) * (col - left + 1) > 100000:
        return Result("insufficient", ["Specify a smaller table region including all headers"], {})
    target = sheet.cell(row, col)
    evidence = {target.coordinate: str(target.value)}
    if target.data_type == "f" or type(target.value) not in (int, float):
        return Result("insufficient", ["Source must contain a literal number"], evidence)

    # Map the cited column's merged header cells to their real origins.
    anchors = {}
    for span in sheet.merged_cells.ranges:
        if left <= span.min_col <= col <= span.max_col and top <= span.min_row < row:
            anchors[span.min_row] = sheet.cell(span.min_row, span.min_col)
    years, periods, units = set(), set(), set()
    year_headers = []
    cumulative = False
    cumulative_periods = set()
    quarter_headers = {}
    section = None
    for ri in range(top, row):
        aligned = anchors.get(ri, sheet.cell(ri, col))
        # A cumulative label applies only to its own column or merged span.
        label = _label(aligned.value)
        if re.search(r"(?<!\w)누적(?!\w)", label):
            cumulative = True
            evidence[aligned.coordinate] = aligned.value
        year = re.fullmatch(r"(?:FY\s*)?((?:19|20)\d{2})(?:\s*년(?:도)?)?", str(aligned.value or "").strip(), re.I)
        if year:
            evidence[aligned.coordinate] = str(aligned.value)
            years.add(int(year[1]))
            year_headers.append(aligned.coordinate)
        cells = [sheet.cell(ri, ci) for ci in range(left, col + 1)]
        # Group headers can be centered across adjacent columns without a merge.
        for header in reversed(cells):
            if not isinstance(header.value, str) or not header.value.strip():
                continue
            text = _label(header.value)
            quarters = {int(n) * 3 for n in re.findall(r"(?<!\d)([1-4])\s*분기", text)}
            if re.search(r"(?:^|[\s당전상])반기(?!\w)", text):
                quarters.add(6)
            if quarters:
                cumulative_periods.update(quarters)
                quarter_headers[header.coordinate] = header.value
            matches = {n for n, pattern in DURATIONS.items() if re.search(pattern, text)}
            if matches:
                periods.update(matches)
                evidence[header.coordinate] = header.value
            break
        for header in cells:
            if not isinstance(header.value, str):
                continue
            text = header.value.casefold()
            if re.search(r"\b(?:in|unit[s]?\s*[:=])\s|단위\s*[:：]", text):
                found = {name for name, pattern in UNITS.items() if re.search(pattern, text)}
                if found:
                    units.update(found)
                    evidence[header.coordinate] = header.value
        first = cells[0]
        if isinstance(first.value, str) and first.value.rstrip().endswith((":", "：")):
            if not any(c.value is not None for c in cells[1:]):
                section = first

    if cumulative:
        periods = cumulative_periods
        evidence.update(quarter_headers)

    if len(set(year_headers)) > 1:
        return Result("insufficient", ["Multiple year headers; specify one table region"], evidence)

    labels = [sheet.cell(row, ci) for ci in range(left, col) if isinstance(sheet.cell(row, ci).value, str) and _label(sheet.cell(row, ci).value)]
    metric = _label(claim.metric)
    missing, errors = [], []
    row_names = {_label(c.value) for c in labels}
    if section:
        row_names.update(f"{_label(section.value)} {_label(c.value)}" for c in labels)
    for c in labels:
        evidence[c.coordinate] = c.value
    if section:
        evidence[section.coordinate] = section.value
    if not labels:
        missing.append("Metric label unavailable")
    elif metric not in row_names:
        errors.append("Metric label differs")
    for name, facts, wanted in (("year", years, claim.year), ("period length", periods, claim.months)):
        if len(facts) != 1:
            missing.append(f"Missing or ambiguous {name}")
        elif wanted not in facts:
            errors.append(f"Source {name} is {next(iter(facts))}")
    label_text = " ".join(_label(c.value) for c in labels)
    share_section = section is not None and re.search(r"per share|주당", _label(section.value))
    share_row = re.search(r"\b(?:basic|diluted)\b|기본|희석", label_text)
    if "%" in target.number_format:
        source = "percent"
    elif re.search(r"per share|주당", label_text) or (share_section and share_row):
        source = "per_share"
    else:
        source = next(iter(units)) if len(units) == 1 else None
    if source is None:
        missing.append("Missing or ambiguous unit")
    else:
        actual = Decimal(str(target.value))
        if source in SCALES and claim.unit in SCALES:
            equal = actual * SCALES[source] == expected * SCALES[claim.unit]
        elif source == claim.unit:
            equal = (actual * 100 if source == "percent" else actual) == expected
        else:
            equal = False
        if not equal:
            errors.append(f"Source value or unit differs ({target.value} in {source})")
        if source == "percent":
            evidence[target.coordinate] += f" [format {target.number_format}]"
    status = "mismatch" if errors else "insufficient" if missing else "match"
    return Result(status, errors + missing, evidence)
