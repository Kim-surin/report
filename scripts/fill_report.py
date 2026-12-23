"""
PPT Report Data Auto-Filler

데이터/*.txt 파일을 읽어 보고서/*.pptx 템플릿(플레이스홀더가 아직 채워지지 않은 원본 서식)의
표와 차트에 값을 채워 넣는다. PPT 변환은 하지 않고, 같은 파일 경로에 덮어쓴다.

사용법:
    python3 scripts/fill_report.py
    (데이터 폴더에 존재하는 전체 텍스트 파일을 대상으로 처리)
"""
from __future__ import annotations

import copy
import datetime
import glob
import logging
import os
import re

from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.oxml.ns import qn

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
)
log = logging.getLogger("fill_report")

REPO_ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DATA_DIR = os.path.join(REPO_ROOT, "데이터")
REPORT_DIR = os.path.join(REPO_ROOT, "보고서")

# 데이터 파일 내 각 블록(순서 고정)의 컬럼 정의 - 헤더 행이 없는 경우의 폴백으로 사용
BLOCK_HEADERS = [
    [
        "PRODUCT_COUNT", "COO_Y_COUNT", "COO_N_COUNT", "COO_ERR_COUNT",
        "COO_YT_RATIO", "COO_Y_RATIO", "COO_N_RATIO", "COO_ERROR_RATIO",
        "CTC_NO_COUNT", "RVC_NO_COUNT", "COMBINE_NO_COUNT", "COO_N_COUNT2",
        "CTC_NO_RATIO", "RVC_NO_RATIO", "COMBINE_NO_RATIO", "COO_NT_RATIO",
    ],
    ["ERROR_MSG", "CNT"],
    ["FTA_NAME", "PRODUCT_COUNT", "COO_Y_COUNT", "COO_N_COUNT", "COO_ERR_COUNT", "COO_Y_RATIO"],
    ["VENDOR_NAME", "ITEM_COUNT", "COO_T_COUNT", "COO_Y_COUNT", "COO_N_COUNT", "NOT_COUNT", "COO_RATIO", "PO_AMOUNT"],
    ["VENDOR_NAME", "ITEM_CODE", "HS_CODE", "UNIT_PRICE", "PO_AMOUNT", "COO_N"],
]

ERROR_CATEGORIES = ["BOM 누락", "HS코드 누락", "원재료 단가", "기타"]


def _looks_like_header(fields: list[str], expected: list[str]) -> bool:
    non_empty = [f for f in fields if f.strip()]
    if not non_empty:
        return False
    matches = sum(1 for f in non_empty if f.strip() in expected)
    return matches >= max(1, len(non_empty) // 2)


def split_blocks(text: str) -> list[list[str]]:
    blocks: list[list[str]] = []
    current: list[str] | None = None
    for line in text.splitlines():
        if line.startswith("<") and ">" in line:
            if current is not None:
                blocks.append(current)
            current = []
        elif current is not None:
            current.append(line)
    if current is not None:
        blocks.append(current)
    return blocks


def parse_block_rows(lines: list[str], expected_header: list[str]) -> list[dict]:
    rows = []
    for line in lines:
        if not line.strip():
            continue
        fields = line.split("\t")
        if _looks_like_header(fields, expected_header):
            continue
        # 첫 필드는 순번(인덱스) 컬럼 -> 제거
        values = [f.strip() for f in fields[1:]]
        if len(values) < len(expected_header):
            log.warning("데이터 컬럼 수 부족 (기대 %d, 실제 %d): %r", len(expected_header), len(values), line)
            continue
        row = dict(zip(expected_header, values))
        rows.append(row)
    return rows


def parse_data_file(path: str) -> dict:
    text = open(path, encoding="utf-8").read()
    blocks = split_blocks(text)
    if len(blocks) < 5:
        raise ValueError(f"예상된 5개 블록을 찾지 못했습니다 (발견: {len(blocks)}개): {path}")

    summary_rows = parse_block_rows(blocks[0], BLOCK_HEADERS[0])
    if not summary_rows:
        raise ValueError(f"'원산지 판정 및 비역내산 판정 상세' 데이터가 없습니다: {path}")
    summary = summary_rows[0]

    errors = parse_block_rows(blocks[1], BLOCK_HEADERS[1])
    fta = parse_block_rows(blocks[2], BLOCK_HEADERS[2])
    vendors = parse_block_rows(blocks[3], BLOCK_HEADERS[3])
    materials = parse_block_rows(blocks[4], BLOCK_HEADERS[4])

    return {
        "summary": summary,
        "errors": errors,
        "fta": fta,
        "vendors": vendors,
        "materials": materials,
    }


def _to_float(value: str, default: float = 0.0) -> float:
    try:
        return float(value.replace(",", ""))
    except (ValueError, AttributeError):
        return default


def _format_thousands(value: str) -> str:
    """정수 문자열에 천 단위 구분 쉼표를 붙인다. 정수로 해석되지 않으면 원본 그대로 둔다."""
    try:
        return f"{int(value.replace(',', '').strip()):,}"
    except (ValueError, AttributeError):
        return value


def set_paragraph_text(paragraph, text: str) -> None:
    """기존 Run의 서식(첫 Run 기준)을 유지하면서 문단 텍스트만 교체한다."""
    runs = paragraph.runs
    if runs:
        runs[0].text = text
        for r in runs[1:]:
            r._r.getparent().remove(r._r)
    else:
        paragraph.text = text


def set_cell_text(cell, text: str) -> None:
    """기존 Run의 서식을 유지하면서 셀 텍스트만 교체한다."""
    tf = cell.text_frame
    set_paragraph_text(tf.paragraphs[0], text)
    for extra_p in tf.paragraphs[1:]:
        extra_p._p.getparent().remove(extra_p._p)


def iter_all_tables(prs):
    for slide in prs.slides:
        for shape in slide.shapes:
            if shape.has_table:
                yield shape.table


def iter_all_charts(prs):
    for slide in prs.slides:
        for shape in slide.shapes:
            if shape.has_chart:
                yield shape.chart


def classify_table(table) -> str | None:
    """표의 헤더 행 텍스트로 표 종류를 판별한다.

    템플릿마다 슬라이드 구성(개수, FTA 표가 1장/2장으로 나뉘는지 등)이
    고객사별로 달라질 수 있으므로, 슬라이드 순번이 아니라 표 헤더 내용으로 찾는다.
    """
    try:
        header = [c.text.strip() for c in table.rows[0].cells]
    except Exception:
        return None
    if header == ["구분", "판정 건수", "비율 (%)"]:
        return "summary"
    if header and "FTA" in header[0]:
        return "fta"
    if header and header[0] == "협력사명":
        if len(header) == 8:
            return "vendor"
        if len(header) == 6:
            return "material"
    return None


def find_chart(charts, title_candidates: tuple[str, ...], category_candidates: tuple[str, ...]):
    for chart in charts:
        try:
            if chart.has_title and chart.chart_title.text_frame.text.strip() in title_candidates:
                return chart
        except Exception:
            pass
    for chart in charts:
        try:
            cats = set(chart.plots[0].categories)
        except Exception:
            continue
        if cats == set(category_candidates):
            return chart
    return None


def set_literal_percentage_labels(chart, label_texts: list[str]) -> None:
    """도넛 차트 각 포인트의 '백분율' 필드(PowerPoint가 값/전체합으로 자동 재계산)를
    표에 적는 것과 동일한 리터럴 비율 문자열로 바꿔치기한다.

    원본 비율의 합이 정확히 100이 아닌 경우(반올림 등으로 흔함) 차트가 자체 계산한
    상대 비율과 표에 적힌 비율이 서로 미세하게 달라 보이는 문제를 막기 위함이다.
    label_texts는 chart.replace_data()에 넘긴 categories와 같은 순서로 전달한다.
    """
    chart_space = chart._chartSpace
    for dLbl in chart_space.findall(".//" + qn("c:dLbl")):
        idx_el = dLbl.find(qn("c:idx"))
        if idx_el is None:
            continue
        idx = int(idx_el.get("val"))
        if idx >= len(label_texts):
            continue
        text = f"{label_texts[idx]}%"
        for fld in dLbl.findall(".//" + qn("a:fld") + "[@type='PERCENTAGE']"):
            parent = fld.getparent()
            pos = list(parent).index(fld)
            rPr = fld.find(qn("a:rPr"))
            run = parent.makeelement(qn("a:r"), {})
            if rPr is not None:
                run.append(copy.deepcopy(rPr))
            t = run.makeelement(qn("a:t"), {})
            t.text = text
            run.append(t)
            parent.insert(pos, run)
            parent.remove(fld)


def ensure_data_rows(table, needed: int) -> None:
    """표의 데이터 행(헤더 제외) 수를 needed 개로 맞춘다 (마지막 행을 복제/삭제)."""
    current = len(table.rows) - 1
    if current == needed:
        return
    tbl_elem = table._tbl
    if current < needed:
        last_tr = list(table.rows)[-1]._tr
        for _ in range(needed - current):
            tbl_elem.append(copy.deepcopy(last_tr))
    else:
        for _ in range(current - needed):
            last_tr = list(table.rows)[-1]._tr
            tbl_elem.remove(last_tr)


def normalize_column_fonts(table) -> None:
    """표의 각 열에서, 글꼴 크기가 지정되지 않은 셀의 서식을 같은 열의 정상 서식 셀로 맞춘다.

    원본 템플릿의 일부 셀이 처음부터 완전히 비어 있으면(Run 자체가 없음), 거기에 텍스트를
    채울 때 만들어지는 새 Run에는 sz(글꼴 크기)가 지정되지 않아 표 기본 테마 크기로 훨씬
    크게 렌더링된다 (예: HS CODE 열의 일부 행만 비정상적으로 큰 글씨로 보이는 문제).
    헤더 행은 제외하고 데이터 행만 대상으로 한다.
    """
    rows = list(table.rows)
    if len(rows) < 2:
        return
    for col in range(len(table.columns)):
        reference_rPr = None
        for row in rows[1:]:
            runs = row.cells[col].text_frame.paragraphs[0].runs
            if runs and runs[0].font.size is not None:
                rPr = runs[0]._r.find(qn("a:rPr"))
                if rPr is not None:
                    reference_rPr = rPr
                    break
        if reference_rPr is None:
            continue
        for row in rows[1:]:
            runs = row.cells[col].text_frame.paragraphs[0].runs
            if not runs or runs[0].font.size is not None:
                continue
            r_elem = runs[0]._r
            old_rPr = r_elem.find(qn("a:rPr"))
            new_rPr = copy.deepcopy(reference_rPr)
            if old_rPr is not None:
                r_elem.replace(old_rPr, new_rPr)
            else:
                r_elem.insert(0, new_rPr)


RAW_MATERIAL_PRICE_MESSAGES = (
    "소요량 또는 금액이 0 인 것이 존재합니다.",
    "2026년 월 월간 보고서 송부 드립니다.",
    "재료비가 존재하지 않는 자재 포함 되어있습니다.",
    "재료비가 존재하지 않는 자재 포함되어있습니다.",
)


def map_error_categories(errors: list[dict]) -> dict[str, float]:
    totals = {c: 0.0 for c in ERROR_CATEGORIES}
    for row in errors:
        msg = row.get("ERROR_MSG", "").strip()
        cnt = _to_float(row.get("CNT", "0"))
        if msg == "BOM 누락":
            totals["BOM 누락"] += cnt
        elif msg == "HS코드 누락":
            totals["HS코드 누락"] += cnt
        elif msg in RAW_MATERIAL_PRICE_MESSAGES:
            totals["원재료 단가"] += cnt
        else:
            totals["기타"] += cnt
    return totals


# 표지(슬라이드1)의 "YYYY년 MM월 (YYYY년 MM월 매출)"(월간보고서) 또는
# "YYYY년 N분기 (YYYY년 MM월 매출)"(분기보고서) 문구, 그리고 표지/2페이지의
# "YYYY.MM.DD" / "YYYY년 MM월 DD일" 형태의 보고서 작성일 문구를 찾아 교체하기 위한 패턴.
# 템플릿을 다른 고객사/월로 복제할 때 이 문구들이 이전 달 값 그대로 남아있는 경우가 있어
# 데이터 파일명(YYYYMM)과 오늘 날짜를 기준으로 항상 올바른 값으로 맞춘다.
TITLE_MONTH_RE = re.compile(r"^(\d{4})년\s*(\d{1,2})월\s*\(\s*(\d{4})년\s*(\d{1,2})월\s*매출\s*\)$")
TITLE_QUARTER_RE = re.compile(r"^(\d{4})년\s*\d분기\s*\(\s*(\d{4})년\s*(\d{1,2})월\s*매출\s*\)$")
DOT_DATE_RE = re.compile(r"^\d{4}\.\d{1,2}\.\d{1,2}$")
KOR_DATE_RE = re.compile(r"^(\d{4})년\s*(\d{1,2})월\s*(\d{1,2})일$")

# 2페이지 안내문처럼 "보고서 날짜: YYYY년 MM월 DD일"이 긴 문단 안에 섞여 있어 문단 전체가
# KOR_DATE_RE와 매치되지 않는 경우를 위한, 라벨 뒤에 바로 이어지는 날짜 값만 골라내는 패턴.
# "계약 체결일: ..."은 건드리지 않는다 (CLAUDE.md: "체결일: 변경하지 말 것").
LABEL_DATE_VALUE_RE = re.compile(r"^:\s*\d{4}년\s*\d{1,2}월\s*\d{1,2}일")


def fix_inline_label_date(paragraph, label: str, new_value: str) -> int:
    """문단 내 label 텍스트를 가진 Run 바로 뒤에 이어지는 ': YYYY년 MM월 DD일' 값을
    new_value로 교체한다. 그 값이 여러 Run으로 쪼개져 있어도 처리하며, 한 문단에
    라벨이 여러 번 나오면 전부 교체한다. 몇 개를 바꿨는지 반환한다."""
    runs = paragraph.runs
    replaced = 0
    i = 0
    while i < len(runs):
        if runs[i].text.strip() != label:
            i += 1
            continue
        j = i + 1
        acc = ""
        matched = False
        while j < len(runs) and len(acc) < 60:
            acc += runs[j].text
            m = LABEL_DATE_VALUE_RE.match(acc)
            if m:
                remainder = acc[m.end():]
                if j == i + 1:
                    runs[i + 1].text = f": {new_value}{remainder}"
                else:
                    runs[i + 1].text = f": {new_value}"
                    for k in range(i + 2, j):
                        runs[k].text = ""
                    runs[j].text = remainder
                replaced += 1
                matched = True
                i = j
                break
            j += 1
        if not matched:
            log.warning("'%s' 라벨 뒤 날짜 값 패턴을 찾지 못했습니다 (문단 일부: %r)", label, acc[:40])
        i += 1
    return replaced


def _title_month_text(ym: str) -> str:
    """월간보고서 표지 문구: 보고서 파일명의 년월 (전월 매출)."""
    year, month = int(ym[:4]), int(ym[4:6])
    if month == 1:
        sales_year, sales_month = year - 1, 12
    else:
        sales_year, sales_month = year, month - 1
    return f"{year}년 {month:02d}월 ({sales_year}년 {sales_month:02d}월 매출)"


def _title_quarter_text(ym: str) -> str:
    """분기보고서 표지 문구: 보고서 파일명의 년월에 해당하는 분기 (보고서 파일명의 년월 매출)."""
    year, month = int(ym[:4]), int(ym[4:6])
    quarter = (month - 1) // 3 + 1
    return f"{year}년 {quarter}분기 ({year}년 {month:02d}월 매출)"


def fix_report_date_placeholders(prs, ym: str) -> None:
    """표지/2페이지의 보고서 대상월(또는 분기)·작성일 문구를 데이터 파일명과 오늘 날짜 기준으로 맞춘다."""
    month_title_text = _title_month_text(ym)
    quarter_title_text = _title_quarter_text(ym)
    today = datetime.date.today()
    dot_text = f"{today.year}.{today.month:02d}.{today.day:02d}"
    kor_text = f"{today.year}년 {today.month:02d}월 {today.day:02d}일"

    for slide in prs.slides:
        for shape in slide.shapes:
            if not shape.has_text_frame:
                continue
            for para in shape.text_frame.paragraphs:
                text = "".join(r.text for r in para.runs).strip()
                if not text:
                    continue
                try:
                    if TITLE_QUARTER_RE.match(text):
                        set_paragraph_text(para, quarter_title_text)
                    elif TITLE_MONTH_RE.match(text):
                        set_paragraph_text(para, month_title_text)
                    elif DOT_DATE_RE.match(text):
                        set_paragraph_text(para, dot_text)
                    elif KOR_DATE_RE.match(text):
                        set_paragraph_text(para, kor_text)
                    elif "보고서 날짜" in text:
                        fix_inline_label_date(para, "보고서 날짜", kor_text)
                except Exception:
                    log.exception("보고서 날짜 문구 교체 중 오류 발생 (%r)", text)


def fill_report(template_path: str, data: dict, output_path: str, ym: str | None = None) -> None:
    prs = Presentation(template_path)

    all_tables = list(iter_all_tables(prs))
    all_charts = list(iter_all_charts(prs))
    summary_tables = [t for t in all_tables if classify_table(t) == "summary"]
    fta_tables = [t for t in all_tables if classify_table(t) == "fta"]
    vendor_tables = [t for t in all_tables if classify_table(t) == "vendor"]
    material_tables = [t for t in all_tables if classify_table(t) == "material"]

    # ---- 원산지 판정 및 비역내산 판정 상세 (표 2개 + 도넛 차트 2개) ----
    try:
        if len(summary_tables) < 2:
            raise ValueError(f"'구분/판정 건수/비율 (%)' 표를 2개 찾지 못했습니다 (발견: {len(summary_tables)}개)")
        table1, table2 = summary_tables[0], summary_tables[1]
        s = data["summary"]

        table1_rows = [
            ("전체 품목 수", s["PRODUCT_COUNT"], s["COO_YT_RATIO"]),
            ("역내산 판정 건수", s["COO_Y_COUNT"], s["COO_Y_RATIO"]),
            ("비역내산 판정 건수", s["COO_N_COUNT"], s["COO_N_RATIO"]),
            ("판정 실패 건수", s["COO_ERR_COUNT"], s["COO_ERROR_RATIO"]),
        ]
        for i, (name, cnt, ratio) in enumerate(table1_rows, start=1):
            row = table1.rows[i]
            set_cell_text(row.cells[0], name)
            set_cell_text(row.cells[1], cnt)
            set_cell_text(row.cells[2], ratio)
        normalize_column_fonts(table1)

        table2_rows = [
            ("세번변경기준 미충족", s["CTC_NO_COUNT"], s["CTC_NO_RATIO"]),
            ("부가가치기준 미충족", s["RVC_NO_COUNT"], s["RVC_NO_RATIO"]),
            ("조합기준 미충족", s["COMBINE_NO_COUNT"], s["COMBINE_NO_RATIO"]),
            ("비역내산 합계", s["COO_N_COUNT2"], s["COO_NT_RATIO"]),
        ]
        for i, (name, cnt, ratio) in enumerate(table2_rows, start=1):
            row = table2.rows[i]
            set_cell_text(row.cells[0], name)
            set_cell_text(row.cells[1], cnt)
            set_cell_text(row.cells[2], ratio)
        normalize_column_fonts(table2)

        chart1 = find_chart(all_charts, ("FTA 원산지 판정 현황",), ("역내산율", "역외산율", "판정실패"))
        chart2 = find_chart(all_charts, ("비역내산 판정 상세",), ("세번변경기준", "부가가치기준", "조합기준"))
        if chart1 is None or chart2 is None:
            raise ValueError("원산지 판정 현황/비역내산 판정 상세 도넛 차트를 찾지 못했습니다")

        cd1 = CategoryChartData()
        cd1.categories = ["역내산율", "역외산율", "판정실패"]
        cd1.add_series("", (
            _to_float(s["COO_Y_RATIO"]) / 100,
            _to_float(s["COO_N_RATIO"]) / 100,
            _to_float(s["COO_ERROR_RATIO"]) / 100,
        ))
        chart1.replace_data(cd1)
        set_literal_percentage_labels(chart1, [s["COO_Y_RATIO"], s["COO_N_RATIO"], s["COO_ERROR_RATIO"]])

        cd2 = CategoryChartData()
        cd2.categories = ["세번변경기준", "부가가치기준", "조합기준"]
        cd2.add_series("", (
            _to_float(s["CTC_NO_RATIO"]) / 100,
            _to_float(s["RVC_NO_RATIO"]) / 100,
            _to_float(s["COMBINE_NO_RATIO"]) / 100,
        ))
        chart2.replace_data(cd2)
        set_literal_percentage_labels(chart2, [s["CTC_NO_RATIO"], s["RVC_NO_RATIO"], s["COMBINE_NO_RATIO"]])
    except Exception:
        log.exception("원산지 판정 및 비역내산 판정 상세 처리 중 오류 발생: %s", template_path)

    # ---- 원산지 판정 에러 현황 (막대 차트) ----
    try:
        chart3 = find_chart(all_charts, ("원산지 판정 에러 현황",), tuple(ERROR_CATEGORIES))
        if chart3 is None:
            raise ValueError("원산지 판정 에러 현황 차트를 찾지 못했습니다")
        totals = map_error_categories(data["errors"])
        cd3 = CategoryChartData()
        cd3.categories = ERROR_CATEGORIES
        cd3.add_series("특혜", tuple(totals[c] for c in ERROR_CATEGORIES))
        chart3.replace_data(cd3)
    except Exception:
        log.exception("원산지 판정 에러 현황 처리 중 오류 발생: %s", template_path)

    # ---- 협정별 원산지 판정 현황 (FTA 표 - 1장 또는 여러 장에 걸쳐 있을 수 있음) ----
    try:
        if not fta_tables:
            raise ValueError("FTA 협정 표를 찾지 못했습니다")
        fta_rows = data["fta"]
        remaining = list(fta_rows)
        for idx, table in enumerate(fta_tables):
            is_last = idx == len(fta_tables) - 1
            capacity = len(table.rows) - 1
            take = len(remaining) if is_last else min(capacity, len(remaining))
            part, remaining = remaining[:take], remaining[take:]

            ensure_data_rows(table, len(part))
            # ensure_data_rows()가 표 내부 행을 복제/삭제하므로, 같은 위치의 FTA 표를 다시 조회해서 채운다.
            refreshed = [t for t in iter_all_tables(prs) if classify_table(t) == "fta"][idx]
            for i, row in enumerate(part, start=1):
                trow = refreshed.rows[i]
                set_cell_text(trow.cells[0], row["FTA_NAME"])
                set_cell_text(trow.cells[1], _format_thousands(row["PRODUCT_COUNT"]))
                set_cell_text(trow.cells[2], _format_thousands(row["COO_Y_COUNT"]))
                set_cell_text(trow.cells[3], _format_thousands(row["COO_N_COUNT"]))
                set_cell_text(trow.cells[4], _format_thousands(row["COO_ERR_COUNT"]))
                set_cell_text(trow.cells[5], row["COO_Y_RATIO"])
            normalize_column_fonts(refreshed)
        if remaining:
            log.warning("FTA 표 공간이 부족해 %d개 협정을 채우지 못했습니다: %s", len(remaining), template_path)
    except Exception:
        log.exception("협정별 원산지 판정 현황 처리 중 오류 발생: %s", template_path)

    # ---- 협력사별 원산지확인서 수취 현황 ----
    try:
        if not vendor_tables:
            raise ValueError("협력사별 원산지확인서 수취 현황 표를 찾지 못했습니다")
        table7 = vendor_tables[0]
        vendors = data["vendors"]
        ensure_data_rows(table7, len(vendors))
        table7 = [t for t in iter_all_tables(prs) if classify_table(t) == "vendor"][0]
        for i, row in enumerate(vendors, start=1):
            trow = table7.rows[i]
            set_cell_text(trow.cells[0], row["VENDOR_NAME"])
            set_cell_text(trow.cells[1], row["ITEM_COUNT"])
            set_cell_text(trow.cells[2], row["COO_T_COUNT"])
            set_cell_text(trow.cells[3], row["COO_Y_COUNT"])
            set_cell_text(trow.cells[4], row["COO_N_COUNT"])
            set_cell_text(trow.cells[5], row["NOT_COUNT"])
            set_cell_text(trow.cells[6], row["COO_RATIO"])
            set_cell_text(trow.cells[7], row["PO_AMOUNT"])
        normalize_column_fonts(table7)
    except Exception:
        log.exception("협력사별 원산지확인서 수취 현황 처리 중 오류 발생: %s", template_path)

    # ---- 협력사별 원산지확인서 수취/미수취 자재 내역 ----
    try:
        if not material_tables:
            raise ValueError("협력사별 원산지확인서 수취/미수취 자재 내역 표를 찾지 못했습니다")
        table8 = material_tables[0]
        materials = data["materials"]
        ensure_data_rows(table8, len(materials))
        table8 = [t for t in iter_all_tables(prs) if classify_table(t) == "material"][0]
        for i, row in enumerate(materials, start=1):
            trow = table8.rows[i]
            set_cell_text(trow.cells[0], row["VENDOR_NAME"])
            set_cell_text(trow.cells[1], row["ITEM_CODE"])
            set_cell_text(trow.cells[2], row["HS_CODE"])
            set_cell_text(trow.cells[3], row["UNIT_PRICE"])
            set_cell_text(trow.cells[4], row["PO_AMOUNT"])
            set_cell_text(trow.cells[5], row["COO_N"])
        normalize_column_fonts(table8)
    except Exception:
        log.exception("협력사별 원산지확인서 수취/미수취 자재 내역 처리 중 오류 발생: %s", template_path)

    # ---- 표지/2페이지의 보고서 대상월·작성일 문구 ----
    if ym:
        try:
            fix_report_date_placeholders(prs, ym)
        except Exception:
            log.exception("보고서 대상월/작성일 문구 처리 중 오류 발생: %s", template_path)

    prs.save(output_path)
    log.info("저장 완료: %s", output_path)


def find_report_path(ym: str) -> str | None:
    """보고서 폴더에서 파일명이 '_{ym}.pptx'로 끝나는 템플릿을 찾는다.

    회사명/보고서 종류(예: [디와이덕양]분기보고서_, [넥센타이어]월간보고서_)는
    고객사마다 달라질 수 있으므로 접두사에 의존하지 않고 월(YYYYMM) 접미사만으로 매칭한다.
    """
    suffix = f"_{ym}.pptx"
    candidates = [
        f for f in glob.glob(os.path.join(REPORT_DIR, "*.pptx"))
        if f.endswith(suffix)
    ]
    if len(candidates) > 1:
        log.warning("'%s'에 해당하는 보고서 템플릿이 여러 개 발견되어 첫 번째 파일을 사용합니다: %s", ym, candidates)
    return candidates[0] if candidates else None


def main() -> None:
    data_files = sorted(glob.glob(os.path.join(DATA_DIR, "*.txt")))
    if not data_files:
        log.warning("데이터 폴더에 텍스트 파일이 없습니다: %s", DATA_DIR)
        return

    for data_path in data_files:
        ym = os.path.splitext(os.path.basename(data_path))[0]
        if not re.fullmatch(r"\d{6}", ym):
            log.warning("파일명이 YYYYMM 형식이 아니어서 건너뜁니다: %s", data_path)
            continue

        report_path = find_report_path(ym)
        if not report_path:
            log.error("대응하는 보고서 템플릿을 찾지 못했습니다 (월: %s): %s", ym, REPORT_DIR)
            continue

        try:
            data = parse_data_file(data_path)
        except Exception:
            log.exception("데이터 파일 파싱 실패: %s", data_path)
            continue

        try:
            fill_report(report_path, data, report_path, ym=ym)
        except Exception:
            log.exception("보고서 채우기 실패: %s -> %s", data_path, report_path)


if __name__ == "__main__":
    main()
