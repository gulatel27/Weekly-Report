import argparse
import copy
import difflib
import datetime as dt
import json
import os
from pathlib import Path
import re
import sys
import urllib.error
import urllib.request

from openpyxl import load_workbook
from openpyxl.cell.cell import MergedCell
from openpyxl.styles import Border, Side


KEEP_SHEETS = ["DS-2팀"]
TEAM_NAME = "DS 2T"
TEMPLATE_GLOB = "락플레이스-지원부문_주간보고_*.xlsx"
PROJECT_DIR = Path(__file__).resolve().parent.parent
TEMPLATE_DIR = PROJECT_DIR / "Template"
OUTPUTS_DIR = PROJECT_DIR / "outputs"
DOWNLOADS_DIR = Path(os.environ.get("DOWNLOAD_DIR") or PROJECT_DIR / "downloads")
DEFAULT_LLM_CONFIG = Path("config/llm.local.json")
TIME_LABELS = ["주간", "야간", "심야", "휴일", "총합계"]
KIND_LABELS = ["설치", "지원", "점검", "Presales", "파견"]
LLM_USAGE_TOTALS = {"requests": 0, "prompt_tokens": 0, "completion_tokens": 0, "total_tokens": 0}
ISSUE_ROW_WRAP_UNITS = 190
ISSUE_ROW_BASE_HEIGHT = 18
ISSUE_ROW_MAX_HEIGHT = 240
ISSUE_HIGHLIGHT_COLOR = "FFFF0000"
# 한 행에 쓸 최대 폭(한글 1자=2, 영문·공백=1). 최종 제출본 기준 약 150 → 여유를 두고 140.
ISSUE_LINE_MAX_UNITS = 140
ISSUE_CONTINUATION_INDENT = " " * 16
# 주간 주요 이슈 출력 형식 (2026-12 부서장 가이드 + 팀 제출본 형식)
#   - 고객사 (엔지니어) - 12/2, 12/3                 (검은색)
#     락페이퍼 지원내용 제목 요약                      (검은색, 2칸 들여쓰기)
#                 · 지원내용 : 금주 수행 업무 및 주요 결과      (빨간색, 14칸 + '· ')
#                 · 상태 : 누적 진행 현황, 주요 문제, 조치 결과 및 리스크
#                 · 향후 계획 : 잔여 업무, 담당, 목표 일정    (원문에 있을 때만)
#                 · 요청 : 부서장 의사결정·지원 필요 사항     (원문에 있을 때만)
#                   (긴 줄은 다음 행으로 넘기고 16칸 들여쓰기)
ISSUE_TITLE_PREFIX = "  "
ISSUE_FIELD_PREFIX = " " * 14 + "· "
ISSUE_FIELDS = [("this_week", "지원내용"), ("status", "상태"), ("plan", "향후 계획"), ("request", "요청")]
ISSUE_STATUS_DEFAULT = "특이사항 없음"
ISSUE_DISPATCH_DATE_TEXT = "상주지원"
SKIPPED_DETAIL_SECTIONS = {"구성"}
NA_VALUES = {"N/A", "NA", "NO", "NONE", "없음", "-"}
SUB_ITEM_MARKERS = {":", "：", "ㄴ", "└"}
ITEM_MARKER_PATTERN = re.compile(r"^([-–>•·ㆍ*:：ㄴ└]|\.(?=[\s-])|\d+[.)](?=\s))\s*")
SQL_LINE_PATTERN = re.compile(
    r"^(GRANT|REVOKE|SELECT|SET|ALTER|CREATE|DROP|UPDATE|INSERT|DELETE|SHOW|CHANGE|START|STOP|RESET|FLUSH)\s",
    re.IGNORECASE,
)


def log(message: str) -> None:
    print(f"[{dt.datetime.now().strftime('%Y-%m-%d %H:%M:%S')}] {message}")


def this_week_range(today: dt.date | None = None) -> tuple[dt.date, dt.date]:
    today = today or dt.date.today()
    monday = today - dt.timedelta(days=today.weekday())
    sunday = monday + dt.timedelta(days=6)
    return monday, sunday


def parse_date_arg(value: str | None) -> dt.date | None:
    if not value:
        return None
    text = value.strip()
    for fmt in ("%Y-%m-%d", "%Y%m%d"):
        try:
            return dt.datetime.strptime(text, fmt).date()
        except ValueError:
            pass
    raise ValueError(f"날짜 형식은 YYYY-MM-DD 또는 YYYYMMDD 이어야 합니다: {value}")


def load_llm_config(config_path: Path | None = None) -> dict | None:
    summary_mode = str(os.environ.get("REPORT_SUMMARY_MODE") or "").strip().lower()
    if summary_mode in {"local", "2"}:
        log("요약 방식 선택: 상세내용 기반 출력을 사용합니다. LLM API는 호출하지 않습니다.")
        return None
    if summary_mode and summary_mode not in {"llm", "1"}:
        log(f"알 수 없는 요약 방식이라 상세내용 기반 출력을 사용합니다: {summary_mode}")
        return None

    raw_path = config_path or Path(os.environ.get("LLM_CONFIG_PATH") or DEFAULT_LLM_CONFIG)
    if not raw_path.exists():
        if summary_mode in {"llm", "1"}:
            log(f"LLM 요약을 선택했지만 설정 파일이 없어 상세내용 기반 출력을 사용합니다: {raw_path}")
        return None
    with raw_path.open("r", encoding="utf-8-sig") as file:
        config = json.load(file)
    if not config.get("enabled", False):
        return None
    api_key = str(config.get("api_key") or os.environ.get("OPENAI_API_KEY") or "").strip()
    if not api_key:
        log(f"LLM 설정 파일은 있으나 api_key가 비어 있어 상세내용 기반 출력을 사용합니다: {raw_path}")
        return None
    provider = str(config.get("provider") or "").strip().lower()
    if provider != "openai":
        log(f"지원하지 않는 LLM provider라 상세내용 기반 출력을 사용합니다: {provider}")
        return None
    config["api_key"] = api_key
    config["provider"] = provider
    config["base_url"] = str(config.get("base_url") or "https://api.openai.com/v1").rstrip("/")
    config["model"] = str(config.get("model") or "gpt-4o-mini")
    config["timeout_seconds"] = int(config.get("timeout_seconds") or 60)
    config["temperature"] = float(config.get("temperature", 0.2))
    # A JSON summary of several Korean lines gets cut off below ~1000 tokens.
    config["max_tokens"] = max(int(config.get("max_tokens") or 1500), 1000)
    return config


def find_latest_template() -> Path:
    candidates = sorted(
        TEMPLATE_DIR.glob(TEMPLATE_GLOB),
        key=lambda p: p.stat().st_mtime,
        reverse=True,
    )
    if not candidates:
        raise FileNotFoundError(f"템플릿 파일을 찾지 못했습니다: {TEMPLATE_DIR / TEMPLATE_GLOB}")
    return candidates[0]


def find_latest_download() -> Path:
    candidates = sorted(
        DOWNLOADS_DIR.glob("주간업무보고*.xlsx"),
        key=lambda p: p.stat().st_mtime,
        reverse=True,
    )
    if not candidates:
        raise FileNotFoundError(f"다운로드 파일을 찾지 못했습니다: {DOWNLOADS_DIR / '주간업무보고*.xlsx'}")
    return candidates[0]


def unique_output_path(path: Path) -> Path:
    timestamp = dt.datetime.now().strftime("%Y%m%d%H%M%S")
    for index in range(1, 100):
        suffix = f"_{timestamp}" if index == 1 else f"_{timestamp}_{index}"
        candidate = path.with_name(f"{path.stem}{suffix}{path.suffix}")
        if not candidate.exists():
            return candidate
    raise RuntimeError(f"사용 가능한 출력 파일명을 만들지 못했습니다: {path}")


def output_path_is_writable(path: Path) -> bool:
    if not path.exists():
        return True
    try:
        with path.open("r+b"):
            return True
    except PermissionError:
        return False


def prepare_output_path(path: Path) -> Path:
    path.parent.mkdir(parents=True, exist_ok=True)
    if output_path_is_writable(path):
        return path
    fallback_path = unique_output_path(path)
    log(f"저장 대상 파일이 열려 있어 새 파일명으로 저장합니다: {fallback_path}")
    return fallback_path


def save_workbook_with_fallback(wb, output_path: Path) -> Path:
    output_path.parent.mkdir(parents=True, exist_ok=True)
    try:
        wb.save(output_path)
        return output_path
    except PermissionError:
        fallback_path = unique_output_path(output_path)
        log(f"저장 대상 파일에 접근할 수 없어 새 파일명으로 저장합니다: {fallback_path}")
        wb.save(fallback_path)
        return fallback_path


def clear_cell(cell) -> None:
    if isinstance(cell, MergedCell):
        return
    cell.value = None


def clear_row(ws, row_number: int) -> None:
    for col in range(1, ws.max_column + 1):
        clear_cell(ws.cell(row_number, col))


def clear_whitespace_values(ws) -> None:
    for row in ws.iter_rows():
        for cell in row:
            if isinstance(cell, MergedCell):
                continue
            if isinstance(cell.value, str) and cell.value.strip() == "":
                cell.value = None


def find_section_rows(ws) -> dict[int, int]:
    sections: dict[int, int] = {}
    patterns = {
        1: re.compile(r"^\s*1[\.,](?=\s|$)"),
        2: re.compile(r"^\s*2[\.,](?=\s|$)"),
        3: re.compile(r"^\s*3[\.,](?=\s|$)"),
        4: re.compile(r"^\s*4[\.,](?=\s|$)"),
        5: re.compile(r"^\s*5[\.,](?=\s|$)"),
        6: re.compile(r"^\s*6[\.,](?=\s|$)"),
    }
    for row in range(1, ws.max_row + 1):
        value = ws.cell(row, 1).value
        if not isinstance(value, str):
            continue
        text = value.strip()
        for section_no, pattern in patterns.items():
            if section_no not in sections and pattern.search(text):
                sections[section_no] = row
                break
    return sections


def next_section_start(sections: dict[int, int], section_no: int, fallback: int) -> int:
    later = [row for no, row in sections.items() if no > section_no]
    return min(later) if later else fallback + 1


def row_values(ws, row_number: int) -> list:
    return [ws.cell(row_number, col).value for col in range(1, ws.max_column + 1)]


def is_summary_label_row(values: list) -> bool:
    non_empty = [value for value in values if value not in (None, "")]
    if not non_empty:
        return True
    return all(isinstance(value, str) and not value.startswith("=") for value in non_empty)


def is_section1_structure_row(value) -> bool:
    if not isinstance(value, str):
        return False
    text = value.strip()
    return (
        text.startswith("(1)")
        or text.startswith("(2)")
        or text.startswith("- 내부 기술 세미나")
        or text.startswith("- 자격증")
    )


def find_table_header_row(ws, start_row: int, end_row: int) -> int | None:
    for row in range(start_row + 1, end_row):
        values = row_values(ws, row)
        labels = {str(value).strip() for value in values if value not in (None, "")}
        if "일시" in labels and ("담당" in labels or "내용" in labels or "엔드유저" in labels):
            return row
    return None


def blank_report_sheet(ws) -> None:
    sections = find_section_rows(ws)
    missing = [section_no for section_no in range(1, 7) if section_no not in sections]
    if missing:
        raise ValueError(f"{ws.title} 시트에서 섹션을 찾지 못했습니다: {missing}")

    start = sections[1] + 1
    end = next_section_start(sections, 1, ws.max_row)
    for row in range(start, end):
        if not is_section1_structure_row(ws.cell(row, 1).value):
            clear_row(ws, row)

    start = sections[2] + 1
    end = next_section_start(sections, 2, ws.max_row)
    for row in range(start, end):
        clear_row(ws, row)

    start = sections[3] + 1
    end = next_section_start(sections, 3, ws.max_row)
    for row in range(start, end):
        if not is_summary_label_row(row_values(ws, row)):
            clear_row(ws, row)

    for section_no in (4, 5):
        start = sections[section_no] + 1
        end = next_section_start(sections, section_no, ws.max_row)
        header_row = find_table_header_row(ws, sections[section_no], end)
        for row in range(start, end):
            if row != header_row:
                clear_row(ws, row)

    start = sections[6] + 1
    for row in range(start, ws.max_row + 1):
        clear_row(ws, row)


def build_blank_report(template_path: Path):
    wb = load_workbook(template_path)
    for sheet_name in list(wb.sheetnames):
        if sheet_name not in KEEP_SHEETS:
            del wb[sheet_name]
    remove_external_references(wb)
    ws = wb["DS-2팀"]
    ws["A4"] = '= "보고일자 " & TEXT(NOW(), "yyyy-mm-dd")'
    ws["A4"].number_format = "General"
    set_sheet_zoom(ws)
    blank_report_sheet(ws)
    normalize_section_title_numbers(ws)
    clear_whitespace_values(ws)
    return wb


def remove_external_references(wb) -> None:
    """Drop links to other workbooks and names left broken by the deleted sheets.

    The template carries external links and defined names used only by other teams'
    sheets; kept as-is, Excel reports the file as damaged and repairs externalLink*.xml.
    """
    wb._external_links = []
    for name, defined in list(wb.defined_names.items()):
        text = str(defined.attr_text or "")
        if "#REF!" in text or re.search(r"\[\d+\]", text):
            del wb.defined_names[name]
    for ws in wb.worksheets:
        for name, defined in list(ws.defined_names.items()):
            text = str(defined.attr_text or "")
            if "#REF!" in text or re.search(r"\[\d+\]", text):
                del ws.defined_names[name]


def set_sheet_zoom(ws, zoom: int = 100) -> None:
    ws.sheet_view.zoomScale = zoom
    ws.sheet_view.zoomScaleNormal = zoom
    ws.sheet_view.zoomScalePageLayoutView = zoom


def normalize_section_title_numbers(ws) -> None:
    for row in range(1, ws.max_row + 1):
        cell = ws.cell(row, 1)
        if not isinstance(cell.value, str):
            continue
        cell.value = re.sub(r"^(\s*[23])\s*,", r"\1.", cell.value, count=1)


def apply_middle_vertical_alignment(ws) -> None:
    for row in ws.iter_rows():
        for cell in row:
            if isinstance(cell, MergedCell):
                continue
            alignment = copy.copy(cell.alignment)
            alignment.vertical = "center"
            cell.alignment = alignment


def normalize_header(value) -> str:
    return re.sub(r"\s+", "", str(value or "").strip())


def find_header_row(ws, required_headers: set[str]) -> tuple[int, dict[str, int]]:
    normalized_required = {normalize_header(header) for header in required_headers}
    for row in range(1, min(ws.max_row, 20) + 1):
        headers: dict[str, int] = {}
        for col in range(1, ws.max_column + 1):
            key = normalize_header(ws.cell(row, col).value)
            if key:
                headers[key] = col
        if normalized_required.issubset(headers):
            return row, headers
    raise ValueError(f"{ws.title} 시트에서 헤더를 찾지 못했습니다: {required_headers}")


def filter_downloaded_workbook(source_path: Path, team_name: str = TEAM_NAME) -> None:
    wb = load_workbook(source_path)

    weekly = wb["주간업무보고"]
    header_row, headers = find_header_row(weekly, {"부서명"})
    dept_col = headers["부서명"]
    for row in range(weekly.max_row, header_row, -1):
        if str(weekly.cell(row, dept_col).value or "").strip() != team_name:
            weekly.delete_rows(row, 1)

    if "근무-보상시간 통계" in wb.sheetnames:
        stats = wb["근무-보상시간 통계"]
        stats_header_row, stats_headers = find_header_row(stats, {"팀명"})
        team_col = stats_headers["팀명"]
        for row in range(stats.max_row, stats_header_row, -1):
            if str(stats.cell(row, team_col).value or "").strip() != team_name:
                stats.delete_rows(row, 1)

    wb.save(source_path)


def parse_datetime(value) -> dt.datetime | None:
    if isinstance(value, dt.datetime):
        return value
    if isinstance(value, dt.date):
        return dt.datetime.combine(value, dt.time())
    text = str(value or "").strip()
    if not text:
        return None
    for fmt in ("%Y-%m-%d %H:%M", "%Y-%m-%d %H:%M:%S", "%Y.%m.%d %H:%M"):
        try:
            return dt.datetime.strptime(text, fmt)
        except ValueError:
            pass
    match = re.search(r"(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})(?:\s+(\d{1,2}):(\d{2}))?", text)
    if not match:
        return None
    hour = int(match.group(4) or 0)
    minute = int(match.group(5) or 0)
    return dt.datetime(int(match.group(1)), int(match.group(2)), int(match.group(3)), hour, minute)


def extract_kind(text: str) -> str | None:
    match = re.search(r'종류\s*:\s*["“]?([^",\r\n]+)["”]?', text or "", re.IGNORECASE)
    if not match:
        return None
    raw = match.group(1).strip()
    if raw == "미팅":
        return "지원"
    for label in KIND_LABELS:
        if raw.lower() == label.lower():
            return label
    return None


def extract_support_content(text: str) -> str:
    if not text:
        return ""
    match = re.search(r'지원내용\s*:\s*"(.*?)"\s*,', text, re.DOTALL)
    if match:
        return re.sub(r"\s+", " ", match.group(1)).strip()
    lines = [line.strip() for line in str(text).splitlines() if line.strip()]
    return lines[0] if lines else ""


def has_issue_yes(text: str) -> bool:
    return bool(re.search(r'이슈\s*:\s*["“]?\s*yes\s*["”]?', text or "", re.IGNORECASE))


def extract_detail_content(text: str) -> str:
    if not text:
        return ""
    match = re.search(r'상세내용\s*:\s*"(.*?)"\s*,\s*이슈\s*:', text, re.DOTALL | re.IGNORECASE)
    if match:
        return match.group(1).strip()
    match = re.search(r'상세내용\s*:\s*"(.*?)"', text, re.DOTALL | re.IGNORECASE)
    return match.group(1).strip() if match else ""


def normalize_issue_key(value) -> str:
    return re.sub(r"\s+", " ", str(value or "").strip()).lower()


def detail_label(raw_label: str) -> str | None:
    normalized = re.sub(r"\s+", "", raw_label).lower()
    aliases = {
        "지원내용": "지원 내용",
        "구성": "구성",
        "이슈사항or요청사항": "요청/이슈",
        "이슈사항": "요청/이슈",
        "요청사항": "요청/이슈",
        "요청/이슈": "요청/이슈",
        "요청": "요청/이슈",
        "이슈": "이슈",
        "진행현황": "상태",
        "향후계획": "계획",
        "계획": "계획",
        "향후일정": "계획",
        "원인": "원인",
        "조치사항": "조치",
        "조치": "조치",
        "기타특이사항": "기타",
        "특이사항": "기타",
        "기타": "기타",
    }
    return aliases.get(normalized)


def clean_issue_title(title: str) -> str:
    """'키움증권_MySQL 업그레이드(파견)' -> '키움증권 MySQL 업그레이드'"""
    text = re.sub(r"\s*\(\s*파견\s*\)\s*", " ", str(title or ""))
    text = re.sub(r"(?<=[가-힣])_(?=\S)", " ", text)
    return re.sub(r"\s+", " ", text).strip()


def issue_group_title(records: list[dict]) -> tuple[str, list[str]]:
    """Return the cleaned group title and the raw titles used for de-duplication."""
    raw_titles = []
    titles = []
    for record in records:
        raw = extract_support_content(record["지원내역"])
        if not raw:
            continue
        raw_titles.append(raw)
        title = clean_issue_title(raw)
        if title and title not in titles:
            titles.append(title)
    return " / ".join(titles) or "지원 내역", raw_titles


def strip_item_markers(text: str) -> tuple[str | None, str]:
    """Remove leading bullet markers such as '-', '>', ':', '.', '1.' and return the first marker."""
    first_marker = None
    while True:
        match = ITEM_MARKER_PATTERN.match(text)
        if not match:
            break
        if first_marker is None:
            first_marker = match.group(1)
        text = text[match.end():]
    return first_marker, text.strip()


def tidy_item_text(text: str) -> str:
    text = re.sub(r"\s+", " ", str(text or "")).strip()
    text = re.sub(r"\s*-{1,2}>\s*", " → ", text)
    text = re.sub(r"(?<!\.)\.$", "", text).rstrip()
    missing = text.count("(") - text.count(")")
    return text + ")" * missing if missing > 0 else text


# A line ending like this continues on the next line ('... HA 절체 및' / '... 적용시').
CONTINUED_LINE_PATTERN = re.compile(r"(,|\s및|\s또는|적용\s*시|변경\s*시|경우)$")
TITLE_TRAILING_WORDS = re.compile(r"(요청|지원|수행|진행|확인|완료|작성|검토|회신|문의|에대한|관련|작업)+$")


def compact_title_key(text: str) -> str:
    key = re.sub(r"[\s()\[\]_.,\-·:/]", "", str(text or "").lower())
    return TITLE_TRAILING_WORDS.sub("", key) or key


def is_title_duplicate(text: str, titles) -> bool:
    """True when an item only restates the issue title (e.g. title + '수행', or a shorter part of it)."""
    item_key = compact_title_key(text)
    if not item_key:
        return False
    for title in titles:
        title_key = compact_title_key(title)
        if not title_key:
            continue
        if item_key == title_key or item_key in title_key:
            return True
        if title_key in item_key and len(item_key) <= len(title_key) * 1.3:
            return True
        if difflib.SequenceMatcher(None, item_key, title_key).ratio() >= 0.85:
            return True
    return False


def local_issue_items(records: list[dict], seen: set[str], titles=()) -> list[tuple[int, str, str | None]]:
    """Convert Rockpaper 상세내용 text into (level, text, section) items without an LLM.

    level 0 is a main item and level 1 belongs to the item above it. Labels such as
    구성/요청사항/조치사항 are removed (section keeps the label), 구성 values and N/A
    are dropped, and lines equal to the title are skipped.
    """
    items: list[tuple[int, str, str | None]] = []
    for record in records:
        raw_lines = [line for line in str(record.get("상세내용") or "").splitlines() if line.strip()]
        # Rockpaper editor style: first line ' : ...', following lines '    . ...'
        frame_style = bool(raw_lines) and bool(re.match(r"^\s*[:：](\s|$)", raw_lines[0])) and any(
            re.match(r"^\s*\.(\s|$)", line) for line in raw_lines[1:]
        )
        section = None
        has_top = False
        top_marker = None
        heading_open = False
        for raw_line in raw_lines:
            line = re.sub(r"\s+", " ", raw_line).strip()
            if frame_style:
                line = re.sub(r"^[:：.](\s+|$)", "", line)
            line = re.sub(r"^#+\s*", "", line)
            marker, text = strip_item_markers(line)
            if not text or re.fullmatch(r"\[[^\]]*\]", text):
                continue

            label_match = re.match(r"^(.{1,30}?)\s*[:：]\s*(.*)$", text)
            if label_match and detail_label(label_match.group(1)):
                new_section = detail_label(label_match.group(1))
                if new_section != section:
                    heading_open = False
                section = new_section
                marker, text = strip_item_markers(label_match.group(2))
                if not text:
                    continue
            elif label_match and not label_match.group(2).strip():
                continue  # bare sub-heading such as '작업 내용 :'
            if section in SKIPPED_DETAIL_SECTIONS:
                continue

            text = tidy_item_text(text)
            if not text or text.upper() in NA_VALUES:
                continue
            key = normalize_issue_key(text)
            if key in seen or is_title_duplicate(text, titles):
                continue
            seen.add(key)

            if items and CONTINUED_LINE_PATTERN.search(items[-1][1]):
                items[-1] = (items[-1][0], f"{items[-1][1]} {text}", items[-1][2])
                continue

            numbered = bool(marker and marker[0].isdigit())
            level = 0
            if has_top:
                if marker in SUB_ITEM_MARKERS or SQL_LINE_PATTERN.match(text):
                    level = 1
                elif numbered:
                    level = 0 if top_marker and top_marker[0].isdigit() else 1
                elif heading_open and marker is not None:
                    level = 1
            if level == 0:
                has_top = True
                top_marker = marker
                heading_open = marker is None and not text.endswith(".")
            items.append((level, text, section))
    return items


# 상세내용 줄을 새 보고 형식의 칸(이번주/상태/향후 계획/요청)으로 나누는 규칙 (LLM 미사용 모드)
LOCAL_PLAN_PATTERN = re.compile(
    r"예정|계획(?!\s*중)|추후|차주|향후|다음\s*주|재방문|재지원|하기로\s*함|진행\s*하기로|협의\s*(필요|중)"
)
LOCAL_REQUEST_PATTERN = re.compile(
    r"의사\s*결정|결정\s*필요|인력\s*(추가|지원|배정)|추가\s*배정|부서장|구매\s*필요|승인\s*필요"
)
LOCAL_PROBLEM_PATTERN = re.compile(r"캔슬|취소|연기|보류|실패|미완료|불가|남음|잔여|지연")
LOCAL_STATUS_PATTERN = re.compile(
    r"원인|리스크|위험|가능성|모니터링|진행\s*현황|진행률|\d+\s*/\s*\d+|\d+\s*%|특이사항|정상|해결|복구|"
    r"장애|이슈|에러|error|오류|현상|미\s*출력"
    r"|" + LOCAL_PROBLEM_PATTERN.pattern,
    re.IGNORECASE,
)
LOCAL_FRACTION_PATTERN = re.compile(r"\d+\s*/\s*\d+")


def classify_local_item(text: str, section: str | None) -> str:
    if LOCAL_REQUEST_PATTERN.search(text):
        return "request"
    if section == "계획" or LOCAL_PLAN_PATTERN.search(text):
        return "plan"
    if section in {"상태", "원인", "기타", "이슈"} or LOCAL_STATUS_PATTERN.search(text):
        return "status"
    return "this_week"


def local_issue_summary(group: dict, title: str, seen: set[str], titles=()) -> dict:
    """Rule-based (no LLM) version of the 이번주/상태/향후 계획/요청 summary."""
    entries = local_issue_items(group["records"], seen, titles)
    # Attach sub-items to their main item; a sub-item that is itself a plan/request moves out.
    blocks: list[dict] = []
    for level, text, section in entries:
        if level and blocks:
            field = classify_local_item(text, section)
            if field in {"plan", "request"} and field != blocks[-1]["field"]:
                blocks.append({"field": field, "text": text, "subs": []})
            else:
                blocks[-1]["subs"].append(text)
            continue
        blocks.append({"field": classify_local_item(text, section), "text": text, "subs": []})

    fields: dict[str, list[str]] = {key: [] for key, _ in ISSUE_FIELDS}
    for block in blocks:
        text = block["text"]
        if block["subs"]:
            text = f"{text.rstrip(':： ')}: {', '.join(block['subs'])}"
        fields[block["field"]].append(text)

    if not fields["this_week"]:
        fields["this_week"].append(title)
    if not fields["status"]:
        fields["status"].append(ISSUE_STATUS_DEFAULT)

    all_text = " ".join(f"{block['text']} {' '.join(block['subs'])}" for block in blocks)
    fractions = [
        tidy_item_text(re.sub(r"\s*[:：]\s*", " ", sub))
        for block in blocks
        for sub in [block["text"], *block["subs"]]
        if LOCAL_FRACTION_PATTERN.search(sub)
    ]
    records = group["records"]
    if fractions:
        headline = ", ".join(fractions[:2])
    elif LOCAL_PROBLEM_PATTERN.search(all_text):
        headline = "미완료 사항 있음"
    elif fields["plan"]:
        headline = "진행 중"
    elif records and all(record.get("종류") == "파견" for record in records):
        headline = "상주지원 진행 중"
    else:
        headline = "지원 완료"
    return {
        "title": issue_subject(group["customer"], title),
        "headline": headline,
        **{key: ". ".join(values) for key, values in fields.items()},
    }


def compact_name_key(text: str) -> str:
    text = re.sub(r"\(\s*주\s*\)|주식회사", "", str(text or ""))
    return re.sub(r"[\s_\-().·,/]", "", text).lower()


def issue_subject(customer: str, title: str) -> str:
    """'고객사 지원 업무' — prefix the customer unless the title already names it."""
    customer = str(customer or "").strip()
    title = str(title or "").strip()
    customer_key = compact_name_key(customer)
    if not customer_key or customer == "고객사 미기재" or customer_key in compact_name_key(title):
        return title or customer
    customer_name = re.sub(r"\s*\(\s*주\s*\)\s*", "", customer).strip()
    return f"{customer_name} {title}".strip()


def grouped_issue_records(issue_records: list[dict]) -> list[dict]:
    groups = []
    by_key = {}
    for record in issue_records:
        customer = str(record["고객사명"] or "").strip() or "고객사 미기재"
        support = extract_support_content(record["지원내역"])
        fallback_key = record["상세내용"] or record["지원내역"]
        key = (
            normalize_issue_key(customer),
            normalize_issue_key(support or fallback_key)[:120],
        )
        if key not in by_key:
            group = {
                "customer": customer,
                "engineers": [],
                "records": [],
            }
            by_key[key] = group
            groups.append(group)
        group = by_key[key]
        engineer = str(record["엔지니어"] or "").strip() or "담당 미기재"
        if engineer not in group["engineers"]:
            group["engineers"].append(engineer)
        group["records"].append(record)
    return groups


def issue_group_date_text(group: dict) -> str:
    records = group["records"]
    if records and all(record.get("종류") == "파견" for record in records):
        return ISSUE_DISPATCH_DATE_TEXT
    dates = sorted({record["작업시작일시"].date() for record in records if record.get("작업시작일시")})
    return ", ".join(f"{date.month}/{date.day}" for date in dates)


def issue_header_text(group: dict) -> str:
    """'- 고객사 (엔지니어1, 엔지니어2) - 12/2, 12/3'"""
    engineers = ", ".join(group["engineers"])
    date_text = issue_group_date_text(group)
    suffix = f" - {date_text}" if date_text else ""
    return f"- {group['customer']} ({engineers}){suffix}"


def issue_field_lines(summary: dict, title: str) -> list[str]:
    """지원내용·상태는 항상, 향후 계획·요청은 내용이 있을 때만 쓴다."""
    def value(key: str) -> str:
        text = str(summary.get(key) or "").strip()
        return "" if text.upper() in NA_VALUES or text.rstrip(".") in {"없음", "해당 없음"} else text

    lines = [
        f"{ISSUE_FIELD_PREFIX}지원내용 : {value('this_week') or title}",
        f"{ISSUE_FIELD_PREFIX}상태 : {value('status') or ISSUE_STATUS_DEFAULT}",
    ]
    if value("plan"):
        lines.append(f"{ISSUE_FIELD_PREFIX}향후 계획 : {value('plan')}")
    if value("request"):
        lines.append(f"{ISSUE_FIELD_PREFIX}요청 : {value('request')}")
    return lines


def issue_text_units(text: str) -> int:
    return sum(2 if ord(char) > 127 else 1 for char in str(text or ""))


def split_to_units(text: str, max_units: int) -> list[str]:
    """Split text at spaces so each piece fits max_units (a single long word is cut)."""
    pieces, current = [], ""
    for word in text.split(" "):
        candidate = f"{current} {word}" if current else word
        if issue_text_units(candidate) <= max_units:
            current = candidate
            continue
        if current:
            pieces.append(current)
        while issue_text_units(word) > max_units:
            cut = len(word)
            while cut > 1 and issue_text_units(word[:cut]) > max_units:
                cut -= 1
            pieces.append(word[:cut])
            word = word[cut:]
        current = word
    if current:
        pieces.append(current)
    # Avoid a tiny last piece such as '중)': move words from the previous piece down.
    while len(pieces) > 1 and issue_text_units(pieces[-1]) < 16 and " " in pieces[-2]:
        head, _, last_word = pieces[-2].rpartition(" ")
        pieces[-2], pieces[-1] = head, f"{last_word} {pieces[-1]}"
    return pieces


def wrap_issue_line(text: str, max_units: int = ISSUE_LINE_MAX_UNITS) -> list[str]:
    """Break a long issue line into several rows instead of one very wide row.

    Sentences ('. ') are packed greedily; the first row keeps its '· 상태 : ' head and the
    following rows are indented under the text.
    """
    if issue_text_units(text) <= max_units:
        return [text]
    match = re.match(r"^(\s*(?:[·.\-ㄴ]\s*)?(?:[^:：]{1,15}[:：]\s)?)", text)
    head = match.group(1) if match else ""
    body = text[len(head):]
    sentences = [part for part in re.split(r"(?<=[^\d])\.\s+", body) if part]
    rows: list[str] = []
    current = head
    current_has_text = False
    for sentence in sentences:
        joiner = ". " if current_has_text else ""
        candidate = f"{current}{joiner}{sentence}"
        if issue_text_units(candidate) <= max_units:
            current, current_has_text = candidate, True
            continue
        if current_has_text:
            rows.append(current)
            current, current_has_text = ISSUE_CONTINUATION_INDENT, False
        # Later pieces go after the continuation indent, so size every piece for the narrower row.
        room = min(max_units - issue_text_units(current), max_units - issue_text_units(ISSUE_CONTINUATION_INDENT))
        pieces = split_to_units(sentence, room) if issue_text_units(sentence) > room else [sentence]
        for piece in pieces[:-1]:
            rows.append(f"{current}{piece}")
            current = ISSUE_CONTINUATION_INDENT
        current, current_has_text = f"{current}{pieces[-1]}", True
    if current_has_text:
        rows.append(current)
    return rows


def estimate_issue_row_height(text: str) -> float:
    if not text:
        return ISSUE_ROW_BASE_HEIGHT
    units = issue_text_units(text)
    visual_lines = max(1, (units + ISSUE_ROW_WRAP_UNITS - 1) // ISSUE_ROW_WRAP_UNITS)
    explicit_lines = str(text).count("\n") + 1
    line_count = max(visual_lines, explicit_lines)
    return min(ISSUE_ROW_MAX_HEIGHT, max(ISSUE_ROW_BASE_HEIGHT, ISSUE_ROW_BASE_HEIGHT * line_count))


def truncate_text(value: str, max_chars: int = 1400) -> str:
    text = re.sub(r"\s+", " ", str(value or "")).strip()
    if len(text) > max_chars:
        return text[: max_chars - 3].rstrip() + "..."
    return text


def truncate_multiline(value: str, max_chars: int = 2500) -> str:
    # Keep line breaks and indentation hints so the LLM can see the item hierarchy.
    lines = [line.rstrip().expandtabs(4) for line in str(value or "").splitlines()]
    text = "\n".join(line for line in lines if line.strip())
    if len(text) > max_chars:
        return text[: max_chars - 3].rstrip() + "..."
    return text


def build_llm_issue_prompt(group: dict) -> str:
    title, _ = issue_group_title(group["records"])
    records_text = [f"보고서 제목(지원 내용): {title}"]
    for index, record in enumerate(group["records"], start=1):
        start_at = record.get("작업시작일시")
        date_text = format_month_day(start_at) if start_at else ""
        records_text.append(
            "\n".join(
                [
                    f"[지원건 {index}]",
                    f"일시: {date_text}",
                    f"고객사: {record.get('고객사명') or ''}",
                    f"엔지니어: {record.get('엔지니어') or ''}",
                    f"제품: {record.get('제품명') or ''}",
                    f"종류: {record.get('종류') or ''}",
                    f"지원내용: {truncate_text(extract_support_content(record.get('지원내역') or ''), 350)}",
                    "상세내용:",
                    truncate_multiline(record.get("상세내용") or ""),
                ]
            )
        )
    return "\n\n".join(records_text)


# Header/configuration facts the LLM sometimes repeats; the report header already shows them.
LLM_EXCLUDED_LABEL_PATTERN = re.compile(
    r"^(지원\s*내용|구성|담당(\s*엔지니어)?|엔지니어|지원\s*(기간|일시|일자)|작업\s*일시|일시)\s*[:：]"
)
LLM_FIELD_LABEL_PATTERN = re.compile(r"^(이번\s*주|금주|상태|향후\s*계획|계획|요청)\s*[:：]\s*")


def clean_llm_text(value) -> str:
    _, text = strip_item_markers(re.sub(r"\s+", " ", str(value or "")).strip())
    text = re.sub(r"\*\*|__", "", text)
    return tidy_item_text(text.strip().strip('"'))


def clean_llm_field(value) -> str:
    """A field may come back as a string or a list of sentences; return one line."""
    parts = value if isinstance(value, list) else [value]
    sentences = []
    for part in parts:
        text = LLM_FIELD_LABEL_PATTERN.sub("", clean_llm_text(part))
        if not text or LLM_EXCLUDED_LABEL_PATTERN.match(text):
            continue
        if text.upper() in NA_VALUES or text.rstrip(".") in {"없음", "해당 없음", "해당없음"}:
            continue
        if text not in sentences:
            sentences.append(text)
    return ". ".join(sentences)


def parse_llm_issue_json(content: str, group: dict, fallback_title: str) -> dict | None:
    """Parse {"title", "headline", "this_week", "status", "plan", "request"}."""
    match = re.search(r"\{.*\}", str(content or ""), re.DOTALL)
    if not match:
        return None
    data = json.loads(match.group(0))
    source_text = group_source_text(group)
    title = clean_issue_title(clean_llm_text(data.get("title")))
    unknown = title_words_not_in_source(title, source_text)
    if not title or unknown:
        if unknown:
            log(f"LLM 제목에 원문에 없는 단어가 있어 원래 제목 사용: {title} (없는 단어: {', '.join(unknown)})")
        title = fallback_title
    summary = {
        "title": issue_subject(group["customer"], title),
        "headline": clean_llm_field(data.get("headline")),
    }
    for key, _ in ISSUE_FIELDS:
        summary[key] = clean_llm_field(data.get(key))
    tidy_issue_summary_fields(summary)
    if not LOCAL_PLAN_PATTERN.search(source_text):
        # The source mentions no future work, so any plan / '예정' wording was made up by the LLM.
        if summary["plan"]:
            log(f"원문에 예정·계획 내용이 없어 LLM 향후 계획 제외: {group['customer']} ({summary['plan']})")
            summary["plan"] = ""
        if UNSUPPORTED_PLAN_WORDS.search(summary["headline"]):
            dispatch_only = all(record.get("종류") == "파견" for record in group["records"])
            summary["headline"] = "상주지원 진행 중" if dispatch_only else "지원 완료"
        for key in ("this_week", "status"):
            summary[key] = UNSUPPORTED_PLAN_WORDS.sub("", summary[key]).strip()
    if not summary["this_week"] and not summary["status"]:
        return None
    return summary


UNSUPPORTED_PLAN_WORDS = re.compile(r"\s*(예정|준비\s*중)")


def group_source_text(group: dict) -> str:
    parts = []
    for record in group["records"]:
        parts += [str(record.get(key) or "") for key in ("고객사명", "제품명", "지원내역")]
    return "\n".join(parts)


def title_words_not_in_source(title: str, source_text: str) -> list[str]:
    """Words of the LLM title that never appear in the Rockpaper text (e.g. an invented product name)."""
    source_key = re.sub(r"\s+", "", source_text).lower()
    unknown = []
    for word in re.findall(r"[A-Za-z][A-Za-z0-9.\-]*|[가-힣]{2,}", title):
        key = word.lower().rstrip(".")
        if key not in source_key and word not in unknown:
            unknown.append(word)
    return unknown


PLANNED_SENTENCE_PATTERN = re.compile(r"(예정|예정임|계획)$")
NO_ISSUE_SENTENCE_PATTERN = re.compile(r"^(특이\s*사항|이슈)\s*없음$")
STATUS_PROBLEM_PATTERN = re.compile(
    r"미\s*출력|미완료|불가|실패|취소|캔슬|연기|지연|중단|장애|오류|에러|리스크|가능성|필요|대기|않|못|문제|끊|이슈|복원|복구"
)


def tidy_issue_summary_fields(summary: dict) -> None:
    """Move '~ 예정' sentences into plan, and drop '특이사항 없음' next to a reported problem."""
    def sentences(text: str) -> list[str]:
        return [part.strip() for part in re.split(r"(?<=[^\d])\.\s+", text or "") if part.strip()]

    plan = sentences(summary.get("plan"))
    for key in ("this_week", "status"):
        kept = []
        for sentence in sentences(summary.get(key)):
            if PLANNED_SENTENCE_PATTERN.search(sentence):
                if sentence not in plan:
                    plan.append(sentence)
            else:
                kept.append(sentence)
        summary[key] = ". ".join(kept)
    summary["plan"] = ". ".join(plan)

    # Drop a sentence that repeats an earlier one in the same field ('오픈 이행 예정' / '오픈 예정').
    for key in ("this_week", "status", "plan", "request"):
        kept = []
        for sentence in sentences(summary.get(key)):
            sentence_key = compact_title_key(re.sub(r"(예정|계획|수행|진행|이행)", "", sentence))
            if any(
                difflib.SequenceMatcher(None, sentence_key, compact_title_key(re.sub(r"(예정|계획|수행|진행|이행)", "", other))).ratio() >= 0.85
                for other in kept
            ):
                continue
            kept.append(sentence)
        summary[key] = ". ".join(kept)

    status = sentences(summary.get("status"))
    others = [sentence for sentence in status if not NO_ISSUE_SENTENCE_PATTERN.match(sentence)]
    if others and len(others) < len(status) and any(STATUS_PROBLEM_PATTERN.search(item) for item in others):
        summary["status"] = ". ".join(others)


LLM_ISSUE_SYSTEM_PROMPT = """너는 DB 기술지원팀(DS-2팀) 주간보고의 '2. 주간 주요 이슈' 작성자다.
같은 고객사·같은 지원내용으로 묶인 지원건(여러 날짜·여러 엔지니어일 수 있음)을 받아, 부서장 보고용 문안으로 정리한다.
주간보고는 업무일지가 아니라 현황·리스크·향후 계획·의사결정 중심의 관리 보고다.

[출력 항목]
- title: 고객사 + 지원 업무. 입력에 없는 제품명·단어를 넣지 않는다. 지원내용 값을 거의 그대로 쓰되 '(파견)'과 '고객사_제품'의 밑줄만 정리한다. 예: 키움증권 MySQL 업그레이드
- headline: 핵심 진행 현황 한 구절(30자 안팎). 진행률이 있으면 수치로(예: 운영 13/15 서비스 완료), 끝난 건은 결과로(예: 복제 정상화 완료, 점검 완료·특이사항 없음), 미완료·리스크가 있으면 그 사실로(예: 하드웨어 문제로 작업 취소, 재일정 필요).
- this_week: 금주 수행 업무 및 주요 결과. 1~3문장.
- status: 누적 진행 현황, 주요 문제·원인, 조치 결과, 남은 리스크. 1~3문장. 문제가 없고 정상 완료면 '특이사항 없음'처럼 짧게 쓴다.
  문제·미완료·확인 필요 사항이 하나라도 있으면 '특이사항 없음'을 쓰지 않는다.
- plan: 잔여 업무, 담당, 목표 일정. 입력에 후속 작업·예정·잔여 업무가 있을 때만 쓴다. 없으면 빈 문자열("").
  '~ 예정'인 내용은 this_week나 status가 아니라 plan에 쓴다.
- request: 부서장의 의사결정이나 조직 차원의 지원(인력 배정, 일정 재협의 결정, 구매·승인 등)이 필요하다고 입력에 드러난 경우에만 쓴다. 고객 요청사항은 request가 아니다. 대부분 빈 문자열("").

[작성 원칙]
0. 입력된 지원건은 모두 해당 일시에 이미 수행한 업무다. '예정', '준비 중'으로 쓰지 않는다. 상세내용에 '예정/추후/차주' 등으로 적힌 내용만 plan이다.
   이미 수행한 조치(예: 'values.yaml 수정해서 다시 업그레이드 진행')는 this_week에 쓰고 '재진행 예정'으로 바꾸지 않는다.
1. 사실만 사용: 입력에 없는 계획, 일정, 수치, 원인, 리스크, 요청을 만들지 않는다. 명백한 오타만 교정한다(예: swpa -> swap).
2. 통합: 날짜·엔지니어별로 중복된 기록은 하나로 합친다. 같은 내용을 여러 항목에 되풀이하지 않는다.
3. 핵심 정보 보존: 버전, 대수/건수, 데이터 크기, 에러코드, 파라미터명과 값, 일정 날짜는 그대로 살린다.
   버전·설정값·방식 변경은 반드시 'A → B'로 쓴다('A에서 B로' 금지). 예: MySQL 8.0 → 8.4.11, mysql_native_password → caching_sha2_password
4. 특이사항 없이 끝난 업무는 짧게 쓴다. 장애, 미완료, 일정 지연, 잠재 리스크는 status와 plan에 분명하게 쓴다.
5. 고객사/엔지니어/작업 날짜, 구성 정보(Single, Master-Slave, 13EA 등), 라벨(구성/요청사항/조치사항)은 쓰지 않는다. 프로그램이 따로 붙인다.
6. SQL 문장은 그대로 옮기지 않고 의미로 쓴다(GRANT PROCESS ON *.* ... -> PROCESS 권한 부여).
7. 문체: 보고서 개조식, 명사형 종결(~ 수행, ~ 확인, ~ 완료, ~ 예정, ~ 필요). 문장 사이는 '. '로 잇고 마지막 마침표·따옴표·마크다운·번호는 쓰지 않는다.

[출력 형식] 아래 JSON 객체 하나만 출력한다. 값은 모두 문자열이다.
{"title": "", "headline": "", "this_week": "", "status": "", "plan": "", "request": ""}"""

LLM_ISSUE_EXAMPLE_INPUT = """보고서 제목(지원 내용): KT BOM-ADMIN MySQL 긴급 장애지원

[지원건 1]
일시: 11월 26일
고객사: kt
엔지니어: 고재훈
제품: MySQL Community
종류: 지원
지원내용: KT BOM-ADMIN MySQL 긴급 장애지원
상세내용:
구성 : Master - Slave
이슈사항 or 요청사항 :
  MySQL Replication 동기화 이슈로 인한 방문지원
조치사항 :
  상태 확인 결과 Master서버 Failover로 인한 Replication 중지
  Failover 원인은 스토리지 메인보드 교체작업으로 작업중 이슈로 인해
  발생하였으며 기존 엑티브서버가 리부팅이 되면서 binlog에트렌젝션 유실발생
  replicationDB는 master가 가지고있는 position보다 높은 값을 연결하고 있었으나
  실제 master쪽 binlog를 확인해보면 failover 후 다음 binlog파일에서 rollback을 수행했음
  rollback 포지션을 확인 후 repl서버에서 해당 값으로 설정 후 동기화 정상적으로 가져온 것 확인
기타 특이사항 : N/A"""

LLM_ISSUE_EXAMPLE_OUTPUT = json.dumps(
    {
        "title": "KT BOM-ADMIN MySQL 긴급 장애지원",
        "headline": "Replication 정상화 완료",
        "this_week": "Replication 동기화 장애로 긴급 방문. Master Binlog 분석으로 Rollback 지점 확인 후 Replica의 Replication Position 재설정",
        "status": "스토리지 메인보드 교체 중 Active 서버 재기동·Failover로 Binlog Transaction 유실 및 Replication 중지 발생. 조치 후 정상 동기화 확인",
        "plan": "",
        "request": "",
    },
    ensure_ascii=False,
)

LLM_ISSUE_EXAMPLE_INPUT_2 = """보고서 제목(지원 내용): A증권 MySQL 업그레이드

[지원건 1]
일시: 11월 3일
고객사: A증권
엔지니어: 홍길동
제품: MySQL Community
종류: 파견
지원내용: A증권_MySQL 업그레이드(파견)
상세내용:
A증권_MySQL 업그레이드(파견)
구성 :
    Single, Replication
요청사항 :
    MySQL8.0 -> MySQL8.4 버전 업그레이드
    : 총 20대 / 8개 서비스(운영+개발)
    : 제일 큰 datasize 약 2T
조치사항 :
    - 운영서버 expire_logs_days 3 -> 8 설정변경
    - 11월 08일(토) 3개 운영 서비스 업그레이드 작업 예정
    - 11월 1주차에 2개 운영 서비스 업그레이드 완료
    - 레거시 서버 1개 서비스는 OS 호환 문제로 업그레이드 가능 여부 고객사 결정 대기
    진행 현황
    - 운영 : 2/8 업그레이드 완료
    - 개발 : 5/6 업그레이드 완료"""

LLM_ISSUE_EXAMPLE_OUTPUT_2 = json.dumps(
    {
        "title": "A증권 MySQL 8.0 → 8.4 업그레이드",
        "headline": "운영 2/8, 개발 5/6 서비스 완료",
        "this_week": "운영 서비스 2개 업그레이드 완료. 운영 서버 expire_logs_days 3 → 8 변경",
        "status": "총 20대 / 8개 서비스(최대 Data Size 약 2TB) 중 운영 2/8, 개발 5/6 서비스 완료. 레거시 서버 1개 서비스는 OS 호환 문제로 고객사 결정 대기",
        "plan": "11/08(토) 운영 서비스 3개 업그레이드 예정",
        "request": "",
    },
    ensure_ascii=False,
)

LLM_ISSUE_EXAMPLE_INPUT_3 = """보고서 제목(지원 내용): D제조 MariaDB 4분기 정기점검

[지원건 1]
일시: 12월 3일
고객사: D제조
엔지니어: 홍길동
제품: MariaDB
종류: 점검
지원내용: D제조_MariaDB 4분기 정기점검
상세내용:
구성 : Master - Slave
조치사항 :
 - 4분기 정기점검 수행
 - DB 상태 및 Replication 정상 확인
기타 특이사항 : N/A"""

LLM_ISSUE_EXAMPLE_OUTPUT_3 = json.dumps(
    {
        "title": "D제조 MariaDB 4분기 정기점검",
        "headline": "점검 완료",
        "this_week": "MariaDB 4분기 정기점검 수행",
        "status": "DB 상태 및 Replication 정상 확인. 특이사항 없음",
        "plan": "",
        "request": "",
    },
    ensure_ascii=False,
)


def call_openai_chat(config: dict, messages: list[dict], json_mode: bool = False) -> str:
    url = f"{config['base_url']}/chat/completions"
    payload = {
        "model": config["model"],
        "messages": messages,
        "temperature": config["temperature"],
        "max_tokens": config["max_tokens"],
    }
    if json_mode and config.get("json_mode", True):
        payload["response_format"] = {"type": "json_object"}
    request = urllib.request.Request(
        url,
        data=json.dumps(payload, ensure_ascii=False).encode("utf-8"),
        headers={
            "Authorization": f"Bearer {config['api_key']}",
            "Content-Type": "application/json",
        },
        method="POST",
    )
    with urllib.request.urlopen(request, timeout=config["timeout_seconds"]) as response:
        data = json.loads(response.read().decode("utf-8"))
        log_llm_usage(data, response.headers)
    return data["choices"][0]["message"]["content"]


def log_llm_usage(data: dict, headers) -> None:
    usage = data.get("usage") or {}
    prompt_tokens = int(usage.get("prompt_tokens") or usage.get("input_tokens") or 0)
    completion_tokens = int(usage.get("completion_tokens") or usage.get("output_tokens") or 0)
    total_tokens = int(usage.get("total_tokens") or prompt_tokens + completion_tokens)

    if total_tokens:
        LLM_USAGE_TOTALS["requests"] += 1
        LLM_USAGE_TOTALS["prompt_tokens"] += prompt_tokens
        LLM_USAGE_TOTALS["completion_tokens"] += completion_tokens
        LLM_USAGE_TOTALS["total_tokens"] += total_tokens
        log(
            "LLM 토큰 사용: "
            f"입력={prompt_tokens}, 출력={completion_tokens}, 합계={total_tokens}, "
            f"누적={LLM_USAGE_TOTALS['total_tokens']}"
        )

    remaining_requests = headers.get("x-ratelimit-remaining-requests")
    remaining_tokens = headers.get("x-ratelimit-remaining-tokens")
    reset_requests = headers.get("x-ratelimit-reset-requests")
    reset_tokens = headers.get("x-ratelimit-reset-tokens")
    if remaining_requests or remaining_tokens:
        log(
            "LLM rate limit 잔여: "
            f"요청={remaining_requests or 'N/A'}, 토큰={remaining_tokens or 'N/A'}, "
            f"요청리셋={reset_requests or 'N/A'}, 토큰리셋={reset_tokens or 'N/A'}"
        )


def log_llm_usage_summary() -> None:
    if not LLM_USAGE_TOTALS["requests"]:
        return
    log(
        "LLM 토큰 사용 합계: "
        f"요청={LLM_USAGE_TOTALS['requests']}, "
        f"입력={LLM_USAGE_TOTALS['prompt_tokens']}, "
        f"출력={LLM_USAGE_TOTALS['completion_tokens']}, "
        f"합계={LLM_USAGE_TOTALS['total_tokens']}"
    )


def describe_llm_error(error: Exception) -> str:
    if isinstance(error, urllib.error.HTTPError):
        reason = f"HTTP {error.code} {error.reason}".strip()
        quota_hint = " - API 한도/토큰 부족 가능성" if error.code in (402, 429) else ""
        try:
            body = error.read().decode("utf-8", errors="replace")
            body = re.sub(r"\s+", " ", body).strip()
        except Exception:
            body = ""
        if body:
            return f"{reason}{quota_hint}: {body[:300]}"
        return f"{reason}{quota_hint}"
    return type(error).__name__


def llm_issue_summary(group: dict, llm_config: dict | None, title: str) -> dict | None:
    if not llm_config or llm_config.get("_disabled_after_error"):
        return None
    messages = [
        {"role": "system", "content": LLM_ISSUE_SYSTEM_PROMPT},
        {"role": "user", "content": LLM_ISSUE_EXAMPLE_INPUT},
        {"role": "assistant", "content": LLM_ISSUE_EXAMPLE_OUTPUT},
        {"role": "user", "content": LLM_ISSUE_EXAMPLE_INPUT_2},
        {"role": "assistant", "content": LLM_ISSUE_EXAMPLE_OUTPUT_2},
        {"role": "user", "content": LLM_ISSUE_EXAMPLE_INPUT_3},
        {"role": "assistant", "content": LLM_ISSUE_EXAMPLE_OUTPUT_3},
        {"role": "user", "content": build_llm_issue_prompt(group)},
    ]
    try:
        content = call_openai_chat(llm_config, messages, json_mode=True)
    except (urllib.error.URLError, urllib.error.HTTPError, TimeoutError, KeyError, ValueError, json.JSONDecodeError) as error:
        log(f"LLM 요약 실패. 이번 실행에서는 상세내용 기반 출력으로 전환합니다: {describe_llm_error(error)}")
        llm_config["_disabled_after_error"] = True
        return None
    try:
        summary = parse_llm_issue_json(content, group, title)
    except (json.JSONDecodeError, AttributeError, TypeError) as error:
        summary = None
        log(f"LLM 응답 해석 실패({type(error).__name__}): {group['customer']}")
    if summary is None:
        log(f"LLM 응답에 이번주/상태 내용이 없거나 형식이 달라 상세내용 기반 출력 사용: {group['customer']}")
    return summary


def classify_time(start_at: dt.datetime) -> str:
    if start_at.weekday() >= 5:
        return "휴일"
    time_value = start_at.time()
    if dt.time(6, 0) <= time_value < dt.time(18, 0):
        return "주간"
    if dt.time(18, 0) <= time_value < dt.time(22, 0):
        return "야간"
    return "심야"


def format_month_day(start_at: dt.datetime | None) -> str:
    if not start_at:
        return ""
    return f"{start_at.month}월 {start_at.day}일"


def load_records(source_path: Path, expected_start: dt.date, expected_end: dt.date) -> list[dict]:
    wb = load_workbook(source_path, data_only=True, read_only=True)
    ws = wb["주간업무보고"]
    header_row, headers = find_header_row(
        ws,
        {"부서명", "엔지니어", "제품명", "지원내역", "고객사명", "담당영업", "작업시작일시"},
    )
    records = []
    out_of_range = []

    def cell(row, header):
        return row[headers[normalize_header(header)] - 1]

    for row in ws.iter_rows(min_row=header_row + 1, values_only=True):
        if not row or not any(value is not None for value in row):
            continue
        if str(cell(row, "부서명") or "").strip() != TEAM_NAME:
            continue

        start_at = parse_datetime(cell(row, "작업시작일시"))
        if start_at:
            if start_at.date() < expected_start or start_at.date() > expected_end:
                out_of_range.append(start_at)

        content = str(cell(row, "지원내역") or "")
        kind = extract_kind(content)
        records.append(
            {
                "부서명": cell(row, "부서명"),
                "엔지니어": cell(row, "엔지니어"),
                "제품명": cell(row, "제품명"),
                "지원내역": content,
                "고객사명": cell(row, "고객사명"),
                "담당영업": cell(row, "담당영업"),
                "작업시작일시": start_at,
                "종류": kind,
                "이슈여부": has_issue_yes(content),
                "상세내용": extract_detail_content(content),
            }
        )

    if out_of_range:
        min_date = min(out_of_range).date()
        max_date = max(out_of_range).date()
        raise ValueError(
            f"다운로드 데이터가 요청 주간 밖 날짜를 포함합니다: 요청={expected_start}~{expected_end}, 실제 일부={min_date}~{max_date}"
        )

    return records


def find_label_row(ws, section_row: int, labels: list[str]) -> int:
    label_set = set(labels)
    for row in range(section_row + 1, min(ws.max_row, section_row + 12) + 1):
        values = {str(value).strip() for value in row_values(ws, row) if value not in (None, "")}
        if label_set.issubset(values):
            return row
    raise ValueError(f"{ws.title} 시트에서 라벨 행을 찾지 못했습니다: {labels}")


def write_values_under_labels(ws, label_row: int, values_by_label: dict[str, int]) -> None:
    for col in range(1, ws.max_column + 1):
        label = str(ws.cell(label_row, col).value or "").strip()
        if label in values_by_label and not isinstance(ws.cell(label_row + 1, col), MergedCell):
            ws.cell(label_row + 1, col).value = values_by_label[label]


def copy_row_style(ws, source_row: int, target_row: int) -> None:
    ws.row_dimensions[target_row].height = ws.row_dimensions[source_row].height
    for col in range(1, ws.max_column + 1):
        source = ws.cell(source_row, col)
        target = ws.cell(target_row, col)
        if source.has_style:
            target._style = copy.copy(source._style)
        target.font = copy.copy(source.font)
        target.fill = copy.copy(source.fill)
        target.border = copy.copy(source.border)
        target.alignment = copy.copy(source.alignment)
        target.number_format = source.number_format
        target.protection = copy.copy(source.protection)


def add_row_merges_like(ws, source_row: int, target_row: int) -> None:
    ranges_to_add = []
    for merged_range in list(ws.merged_cells.ranges):
        if merged_range.min_row == source_row and merged_range.max_row == source_row:
            ranges_to_add.append(
                (
                    target_row,
                    merged_range.min_col,
                    target_row,
                    merged_range.max_col,
                )
            )
    for min_row, min_col, max_row, max_col in ranges_to_add:
        coord = (
            f"{ws.cell(min_row, min_col).coordinate}:"
            f"{ws.cell(max_row, max_col).coordinate}"
        )
        if coord not in {str(rng) for rng in ws.merged_cells.ranges}:
            ws.merge_cells(coord)


def snapshot_tail(ws, start_row: int) -> dict:
    rows = []
    for row in range(start_row, ws.max_row + 1):
        cells = []
        for col in range(1, ws.max_column + 1):
            cell = ws.cell(row, col)
            cells.append(
                {
                    "value": None if isinstance(cell, MergedCell) else cell.value,
                    "style": copy.copy(cell._style) if cell.has_style else None,
                    "font": copy.copy(cell.font),
                    "fill": copy.copy(cell.fill),
                    "border": copy.copy(cell.border),
                    "alignment": copy.copy(cell.alignment),
                    "number_format": cell.number_format,
                    "protection": copy.copy(cell.protection),
                }
            )
        rows.append(
            {
                "height": ws.row_dimensions[row].height,
                "hidden": ws.row_dimensions[row].hidden,
                "cells": cells,
            }
        )

    merges = []
    for merged_range in list(ws.merged_cells.ranges):
        if merged_range.min_row >= start_row:
            merges.append(
                (
                    merged_range.min_row - start_row,
                    merged_range.min_col,
                    merged_range.max_row - start_row,
                    merged_range.max_col,
                )
            )

    return {"rows": rows, "merges": merges}


def restore_tail(ws, target_start_row: int, snapshot: dict) -> None:
    if not snapshot["rows"]:
        return

    target_end_row = target_start_row + len(snapshot["rows"]) - 1
    for merged_range in list(ws.merged_cells.ranges):
        if merged_range.max_row >= target_start_row and merged_range.min_row <= target_end_row:
            ws.unmerge_cells(str(merged_range))

    for row_offset, row_snapshot in enumerate(snapshot["rows"]):
        row = target_start_row + row_offset
        ws.row_dimensions[row].height = row_snapshot["height"]
        ws.row_dimensions[row].hidden = row_snapshot["hidden"]
        for col, cell_snapshot in enumerate(row_snapshot["cells"], start=1):
            cell = ws.cell(row, col)
            if isinstance(cell, MergedCell):
                continue
            cell.value = cell_snapshot["value"]
            if cell_snapshot["style"] is not None:
                cell._style = copy.copy(cell_snapshot["style"])
            cell.font = copy.copy(cell_snapshot["font"])
            cell.fill = copy.copy(cell_snapshot["fill"])
            cell.border = copy.copy(cell_snapshot["border"])
            cell.alignment = copy.copy(cell_snapshot["alignment"])
            cell.number_format = cell_snapshot["number_format"]
            cell.protection = copy.copy(cell_snapshot["protection"])

    for min_row, min_col, max_row, max_col in snapshot["merges"]:
        ws.merge_cells(
            start_row=target_start_row + min_row,
            start_column=min_col,
            end_row=target_start_row + max_row,
            end_column=max_col,
        )


def ensure_full_width_merge(ws, row: int, min_col: int = 1, max_col: int = 11) -> None:
    desired = (
        f"{ws.cell(row, min_col).coordinate}:"
        f"{ws.cell(row, max_col).coordinate}"
    )
    intersecting_ranges = []
    desired_exists = False
    for merged_range in list(ws.merged_cells.ranges):
        if str(merged_range) == desired:
            desired_exists = True
            continue
        if merged_range.min_row <= row <= merged_range.max_row:
            intersects = not (
                merged_range.max_col < min_col or merged_range.min_col > max_col
            )
            if intersects:
                intersecting_ranges.append(str(merged_range))
    for merged_range in intersecting_ranges:
        ws.unmerge_cells(merged_range)
    if not desired_exists:
        ws.merge_cells(desired)


def merged_ranges_overlap(left, right) -> bool:
    return not (
        left.max_row < right.min_row
        or right.max_row < left.min_row
        or left.max_col < right.min_col
        or right.max_col < left.min_col
    )


def validate_no_overlapping_merges(ws) -> None:
    ranges = list(ws.merged_cells.ranges)
    for left_index, left in enumerate(ranges):
        for right in ranges[left_index + 1 :]:
            if merged_ranges_overlap(left, right):
                raise ValueError(f"{ws.title} 시트에 겹치는 병합 범위가 있습니다: {left} / {right}")


def border_with_sides(border, left=None, right=None, top=None, bottom=None) -> Border:
    return Border(
        left=left if left is not None else copy.copy(border.left),
        right=right if right is not None else copy.copy(border.right),
        top=top if top is not None else copy.copy(border.top),
        bottom=bottom if bottom is not None else copy.copy(border.bottom),
        diagonal=copy.copy(border.diagonal),
        diagonal_direction=border.diagonal_direction,
        vertical=copy.copy(border.vertical),
        horizontal=copy.copy(border.horizontal),
        diagonalUp=border.diagonalUp,
        diagonalDown=border.diagonalDown,
        outline=border.outline,
        start=copy.copy(border.start),
        end=copy.copy(border.end),
    )


def first_border_side(ws, column: int, side_name: str):
    for row in range(1, ws.max_row + 1):
        side = getattr(ws.cell(row, column).border, side_name)
        if side and side.style:
            return copy.copy(side)
    return Side(style="medium", color="000000")


def apply_report_outer_border(ws, min_col: int = 1, max_col: int = 11) -> None:
    left_side = first_border_side(ws, min_col, "left")
    right_side = first_border_side(ws, max_col, "right")

    for row in range(1, ws.max_row + 1):
        left_cell = ws.cell(row, min_col)
        if not isinstance(left_cell, MergedCell):
            left_cell.border = border_with_sides(left_cell.border, left=left_side)

        right_cell = ws.cell(row, max_col)
        if not isinstance(right_cell, MergedCell):
            right_cell.border = border_with_sides(right_cell.border, right=right_side)

    for merged_range in ws.merged_cells.ranges:
        if merged_range.min_col <= max_col <= merged_range.max_col:
            anchor = ws.cell(merged_range.min_row, merged_range.min_col)
            anchor.border = border_with_sides(anchor.border, right=right_side)
            merged_range.format()


def clear_section_horizontal_borders(ws, start_row: int, end_row: int, min_col: int = 1, max_col: int = 11) -> None:
    no_side = Side(style=None)
    ranges_to_reset = []

    for merged_range in list(ws.merged_cells.ranges):
        if merged_range.max_row < start_row or merged_range.min_row > end_row:
            continue
        if merged_range.min_col > max_col or merged_range.max_col < min_col:
            continue
        ranges_to_reset.append(
            (
                str(merged_range),
                merged_range.min_row,
                merged_range.min_col,
                merged_range.max_row,
                merged_range.max_col,
            )
        )

    for coord, min_row_range, min_col_range, max_row_range, max_col_range in ranges_to_reset:
        ws.unmerge_cells(coord)
        for row in range(min_row_range, max_row_range + 1):
            for col in range(min_col_range, max_col_range + 1):
                cell = ws.cell(row, col)
                cell.border = border_with_sides(cell.border, top=no_side, bottom=no_side)
        ws.merge_cells(coord)

    for row in range(start_row, end_row + 1):
        for col in range(min_col, max_col + 1):
            cell = ws.cell(row, col)
            if isinstance(cell, MergedCell):
                continue
            cell.border = border_with_sides(cell.border, top=no_side, bottom=no_side)

    for merged_range in ws.merged_cells.ranges:
        if merged_range.max_row < start_row or merged_range.min_row > end_row:
            continue
        if merged_range.min_col > max_col or merged_range.max_col < min_col:
            continue
        anchor = ws.cell(merged_range.min_row, merged_range.min_col)
        anchor.border = border_with_sides(anchor.border, top=no_side, bottom=no_side)
        merged_range.format()


def unmerge_rows(ws, start_row: int, end_row: int) -> None:
    for merged_range in list(ws.merged_cells.ranges):
        if merged_range.max_row >= start_row and merged_range.min_row <= end_row:
            ws.unmerge_cells(str(merged_range))


def resize_section_rows(ws, section_end_row: int, first_content_row: int, needed_rows: int) -> int:
    available_rows = max(0, section_end_row - first_content_row)
    if needed_rows == available_rows:
        return section_end_row

    if needed_rows < available_rows:
        delete_start = first_content_row + needed_rows
        delete_count = available_rows - needed_rows
        unmerge_rows(ws, delete_start, section_end_row - 1)
        ws.delete_rows(delete_start, delete_count)
        return section_end_row - delete_count

    extra_rows = needed_rows - available_rows
    insert_at = section_end_row
    template_row = first_content_row
    ws.insert_rows(insert_at, extra_rows)
    for row in range(insert_at, insert_at + extra_rows):
        copy_row_style(ws, template_row, row)
        add_row_merges_like(ws, template_row, row)
        clear_row(ws, row)
    return section_end_row + extra_rows


def write_issue_rows(
    ws,
    section2_row: int,
    section3_row: int,
    issue_records: list[dict],
    llm_config: dict | None = None,
) -> None:
    first_content_row = section2_row + 1
    output_lines: list[tuple[str, bool, bool]] = []

    if issue_records:
        output_lines.append(("", False, False))
    else:
        output_lines.append(("", False, False))

    for group in grouped_issue_records(issue_records):
        title, raw_titles = issue_group_title(group["records"])
        seen = {normalize_issue_key(value) for value in [title, *raw_titles]}
        summary = llm_issue_summary(group, llm_config, title)
        if summary is None:
            summary = local_issue_summary(group, title, seen, [title, *raw_titles])
            if llm_config and llm_config.get("_disabled_after_error"):
                log(f"LLM 실패 후 상세내용 기반 출력 사용: {group['customer']} ({', '.join(group['engineers'])})")
        output_lines.append((issue_header_text(group), True, False))
        output_lines.append((f"{ISSUE_TITLE_PREFIX}{title}", False, False))
        for line in issue_field_lines(summary, title):
            output_lines.append((line, False, True))
        output_lines.append(("", False, False))

    render_issue_lines(ws, section2_row, section3_row, output_lines)


def render_issue_lines(ws, section2_row: int, section3_row: int, output_lines: list[tuple[str, bool, bool]]) -> None:
    """Write (text, is_header, is_highlight) lines into section 2, one row each; long lines wrap into extra rows."""
    first_content_row = section2_row + 1
    output_lines = [
        (piece, is_header, is_highlight)
        for text, is_header, is_highlight in output_lines
        for piece in (wrap_issue_line(text) if text else [text])
    ]
    tail_snapshot = snapshot_tail(ws, section3_row)
    section3_row = resize_section_rows(ws, section3_row, first_content_row, len(output_lines))
    restore_tail(ws, section3_row, tail_snapshot)
    for row in range(first_content_row, section3_row):
        ensure_full_width_merge(ws, row)
        clear_row(ws, row)
        ws.cell(row, 1).font = copy.copy(ws.cell(first_content_row, 1).font)
        ws.row_dimensions[row].height = 18

    for offset, (text, is_header, is_highlight) in enumerate(output_lines):
        row = first_content_row + offset
        cell = ws.cell(row, 1)
        cell.value = text
        ws.row_dimensions[row].height = estimate_issue_row_height(text)
        alignment = copy.copy(ws.cell(first_content_row, 1).alignment)
        alignment.wrap_text = True
        cell.alignment = alignment
        if is_header:
            font = copy.copy(ws.cell(section2_row, 1).font)
            font.bold = True
            cell.font = font
        else:
            font = copy.copy(ws.cell(first_content_row, 1).font)
            font.bold = True
            if is_highlight:
                font.color = ISSUE_HIGHLIGHT_COLOR
            cell.font = font

    clear_section_horizontal_borders(ws, first_content_row, section3_row - 1)


def ensure_presales_rows(ws, header_row: int, section5_row: int, needed_rows: int) -> int:
    available_rows = max(0, section5_row - header_row - 2)
    if needed_rows <= available_rows:
        return section5_row

    extra_rows = needed_rows - available_rows
    insert_at = section5_row - 1
    template_row = header_row + 1
    tail_snapshot = snapshot_tail(ws, insert_at)
    ws.insert_rows(insert_at, extra_rows)
    for row in range(insert_at, insert_at + extra_rows):
        copy_row_style(ws, template_row, row)
        add_row_merges_like(ws, template_row, row)
        clear_row(ws, row)
    restore_tail(ws, insert_at + extra_rows, tail_snapshot)
    return section5_row + extra_rows


def remove_merged_range_safely(ws, merged_range) -> None:
    coord = str(merged_range)
    min_row = merged_range.min_row
    min_col = merged_range.min_col
    max_row = merged_range.max_row
    max_col = merged_range.max_col
    try:
        ws.unmerge_cells(coord)
    except KeyError:
        pass

    for existing_range in list(ws.merged_cells.ranges):
        if str(existing_range) == coord:
            ws.merged_cells.ranges.remove(existing_range)

    for cleanup_row in range(min_row, max_row + 1):
        for cleanup_col in range(min_col, max_col + 1):
            key = (cleanup_row, cleanup_col)
            if isinstance(ws._cells.get(key), MergedCell):
                del ws._cells[key]


def reset_presales_data_row_merges(ws, row: int) -> None:
    for merged_range in list(ws.merged_cells.ranges):
        if merged_range.min_row <= row <= merged_range.max_row:
            remove_merged_range_safely(ws, merged_range)
    ws.merge_cells(start_row=row, start_column=4, end_row=row, end_column=6)


def write_presales_rows(ws, header_row: int, section5_row: int, presales_records: list[dict]) -> None:
    section5_row = ensure_presales_rows(ws, header_row, section5_row, len(presales_records))
    for row in range(header_row + 1, section5_row):
        reset_presales_data_row_merges(ws, row)
        clear_row(ws, row)

    for index, record in enumerate(presales_records, start=header_row + 1):
        current_height = ws.row_dimensions[index].height or 0
        ws.row_dimensions[index].height = max(current_height, 24)
        start_at = record["작업시작일시"]
        ws.cell(index, 1).value = format_month_day(start_at)
        ws.cell(index, 2).value = record["고객사명"]
        ws.cell(index, 3).value = "Presales"
        ws.cell(index, 4).value = extract_support_content(record["지원내역"])
        ws.cell(index, 7).value = record["엔지니어"]
        ws.cell(index, 8).value = record["담당영업"]
        ws.cell(index, 9).value = None
        ws.cell(index, 10).value = record["제품명"]


def populate_report(wb, records: list[dict]) -> dict:
    ws = wb["DS-2팀"]
    sections = find_section_rows(ws)
    issue_records = [record for record in records if record["이슈여부"]]
    llm_config = load_llm_config()
    if llm_config:
        log(f"LLM 요약 사용: provider={llm_config['provider']}, model={llm_config['model']}")
    write_issue_rows(ws, sections[2], sections[3], issue_records, llm_config)
    sections = find_section_rows(ws)

    support_records = [record for record in records if record["종류"] in KIND_LABELS]
    kind_counts = {label: 0 for label in KIND_LABELS}
    time_counts = {label: 0 for label in TIME_LABELS}
    presales_records = []

    for record in support_records:
        kind = record["종류"]
        kind_counts[kind] += 1
        if kind == "Presales":
            presales_records.append(record)
        start_at = record["작업시작일시"]
        if start_at is None:
            raise ValueError(f"작업시작일시가 비어 있어 시간대 집계를 할 수 없습니다: {record}")
        time_counts[classify_time(start_at)] += 1

    time_total = sum(time_counts[label] for label in TIME_LABELS[:-1])
    kind_total = sum(kind_counts.values())
    if time_total != kind_total:
        raise ValueError(f"집계 총합 불일치: 시간대={time_total}, 종류={kind_total}")

    time_counts["총합계"] = time_total
    kind_counts["총합계"] = kind_total

    time_label_row = find_label_row(ws, sections[3], TIME_LABELS)
    kind_label_row = find_label_row(ws, sections[3], KIND_LABELS)
    write_values_under_labels(ws, time_label_row, time_counts)
    write_values_under_labels(ws, kind_label_row, kind_counts)

    presales_header_row = find_table_header_row(ws, sections[4], sections[5])
    if presales_header_row is None:
        raise ValueError("Presales 지원사항 헤더 행을 찾지 못했습니다.")
    write_presales_rows(ws, presales_header_row, sections[5], presales_records)
    apply_middle_vertical_alignment(ws)
    # Keep counts numeric; preformat prose and blank editing cells as text.
    for row in ws.iter_rows():
        for cell in row:
            if cell.data_type == "f":
                continue
            if cell.value is None or isinstance(cell.value, str):
                cell.number_format = "@"
                if isinstance(cell.value, str):
                    cell.data_type = "s"
    apply_report_outer_border(ws)
    sections = find_section_rows(ws)
    clear_section_horizontal_borders(ws, sections[2] + 1, sections[3] - 1)

    return {
        "record_count": len(records),
        "support_record_count": len(support_records),
        "time_counts": time_counts,
        "kind_counts": kind_counts,
        "presales_count": len(presales_records),
        "issue_count": len(issue_records),
    }


def parse_args() -> argparse.Namespace:
    env_start = parse_date_arg(os.environ.get("REPORT_START_DATE"))
    env_end = parse_date_arg(os.environ.get("REPORT_END_DATE"))
    monday, sunday = this_week_range()
    default_start = (env_start or monday).strftime("%Y-%m-%d")
    default_end = (env_end or sunday).strftime("%Y-%m-%d")

    parser = argparse.ArgumentParser(description="Rockpaper 다운로드 엑셀로 DS-2팀 최종 주간보고 생성")
    parser.add_argument("--source", type=Path, default=None, help="Rockpaper 다운로드 xlsx")
    parser.add_argument(
        "--latest-download",
        action="store_true",
        help="프로젝트 downloads 폴더에서 최신 주간업무보고 xlsx를 사용",
    )
    parser.add_argument("--template", type=Path, default=None, help="최종 주간보고 템플릿 xlsx")
    parser.add_argument("--output", type=Path, default=None, help="생성할 최종 보고서 xlsx")
    parser.add_argument("--start", default=default_start, help="검증 시작일 YYYY-MM-DD")
    parser.add_argument("--end", default=default_end, help="검증 종료일 YYYY-MM-DD")
    return parser.parse_args()


def main() -> int:
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")

    args = parse_args()
    source_path = find_latest_download() if args.latest_download or args.source is None else args.source
    template_path = args.template or find_latest_template()
    start_date = parse_date_arg(args.start)
    end_date = parse_date_arg(args.end)
    if not source_path.exists():
        raise FileNotFoundError(f"다운로드 파일을 찾지 못했습니다: {source_path}")
    if not template_path.exists():
        raise FileNotFoundError(f"템플릿 파일을 찾지 못했습니다: {template_path}")
    if start_date is None or end_date is None:
        raise ValueError("시작일/종료일은 YYYY-MM-DD 형식이어야 합니다.")
    output_path = args.output or (
        OUTPUTS_DIR
        / f"락플레이스-DS2_주간보고_{end_date.strftime('%Y%m%d')}.xlsx"
    )
    output_path = prepare_output_path(output_path)

    log(f"다운로드 파일 DS 2T 필터링: {source_path}")
    filter_downloaded_workbook(source_path)

    records = load_records(source_path, start_date, end_date)
    log(f"DS 2T 레코드 수: {len(records)}")

    wb = build_blank_report(template_path)
    summary = populate_report(wb, records)
    for worksheet in wb.worksheets:
        validate_no_overlapping_merges(worksheet)

    output_path = save_workbook_with_fallback(wb, output_path)
    log(f"최종 보고서 생성 완료: {output_path}")
    log(f"지원 대상 레코드 수: {summary['support_record_count']}")
    log(f"시간대 집계: {summary['time_counts']}")
    log(f"종류 집계: {summary['kind_counts']}")
    log(f"Presales 건수: {summary['presales_count']}")
    log(f"주간 주요 이슈 건수: {summary['issue_count']}")
    log_llm_usage_summary()
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
