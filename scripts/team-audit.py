"""DS 2T 팀원별 락페이퍼 주간업무 작성현황 집계.

Rockpaper 주간업무보고 다운로드 엑셀을 읽어 팀원별로
  - 작성 건수 (종류별)
  - 평일 09:00~18:00 중 작성되지 않은 시간대(공백)
  - 작성 내역
을 outputs/team-audit_YYYYMMDD_YYYYMMDD.xlsx 로 만든다. 다운로드 파일은 수정하지 않는다.
"""
import argparse
import datetime as dt
import os
from pathlib import Path
import re
import sys

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

PROJECT_DIR = Path(__file__).resolve().parent.parent
DOWNLOADS_DIR = Path(os.environ.get("DOWNLOAD_DIR") or PROJECT_DIR / "downloads")
OUTPUTS_DIR = PROJECT_DIR / "outputs"
TEAM_NAME = "DS 2T"
# 기록이 한 건도 없는 팀원도 빠지지 않도록 기본 명단을 둔다 (TEAM_MEMBERS 환경변수로 바꿀 수 있음, 쉼표 구분).
# 다운로드의 '근무-보상시간 통계'에는 완료 처리된 기록이 있는 사람만 나온다.
DEFAULT_MEMBERS = ["임종민", "이소라", "한수현", "고재훈", "추건우", "배재준", "박재원"]
KIND_LABELS = ["설치", "지원", "점검", "Presales", "파견"]
WORK_START = dt.time(9, 0)
WORK_END = dt.time(18, 0)
HEADER_FILL = PatternFill("solid", fgColor="FFD9E1F2")
GAP_FILL = PatternFill("solid", fgColor="FFFCE4D6")


def parse_date(text: str) -> dt.date:
    return dt.datetime.strptime(re.sub(r"[-/.]", "", text.strip()), "%Y%m%d").date()


def parse_datetime(value) -> dt.datetime | None:
    if isinstance(value, dt.datetime):
        return value
    match = re.search(r"(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})(?:\s+(\d{1,2}):(\d{2}))?", str(value or ""))
    if not match:
        return None
    return dt.datetime(*(int(match.group(i)) for i in (1, 2, 3)), int(match.group(4) or 0), int(match.group(5) or 0))


def header_map(row) -> dict[str, int]:
    return {re.sub(r"\s+", "", str(value or "")): index for index, value in enumerate(row) if value}


def find_table(ws, required: set[str]):
    rows = list(ws.iter_rows(values_only=True))
    for index, row in enumerate(rows[:20]):
        headers = header_map(row)
        if required.issubset(headers):
            return headers, rows[index + 1 :]
    raise ValueError(f"{ws.title} 시트에서 헤더를 찾지 못했습니다: {required}")


def kind_of(content: str) -> str:
    match = re.search(r'종류\s*:\s*["“]?([^",\r\n]+)', content or "")
    raw = match.group(1).strip() if match else ""
    if raw == "미팅":
        return "지원"
    for label in KIND_LABELS:
        if raw.lower() == label.lower():
            return label
    return "기타"


def support_title(content: str) -> str:
    match = re.search(r'지원내용\s*:\s*"(.*?)"\s*,', content or "", re.DOTALL)
    if match:
        return re.sub(r"\s+", " ", match.group(1)).strip()
    lines = [line.strip() for line in str(content or "").splitlines() if line.strip()]
    return lines[0][:120] if lines else ""


def load(source: Path, start: dt.date, end: dt.date):
    wb = load_workbook(source, read_only=True, data_only=True)
    headers, rows = find_table(wb["주간업무보고"], {"부서명", "엔지니어", "작업시작일시"})

    def get(row, name):
        index = headers.get(name)
        return row[index] if index is not None and index < len(row) else None

    records = []
    for row in rows:
        if not row or str(get(row, "부서명") or "").strip() != TEAM_NAME:
            continue
        start_at = parse_datetime(get(row, "작업시작일시"))
        if not start_at or not (start <= start_at.date() <= end):
            continue
        end_at = parse_datetime(get(row, "작업종료일시")) or start_at
        content = str(get(row, "지원내역") or "")
        records.append(
            {
                "name": str(get(row, "엔지니어") or "").strip(),
                "start": start_at,
                "end": end_at,
                "kind": kind_of(content),
                "type": get(row, "지원유형") or get(row, "업무유형") or "",
                "customer": get(row, "고객사명") or "",
                "title": support_title(content),
            }
        )

    members = os.environ.get("TEAM_MEMBERS")
    roster = [name.strip() for name in members.split(",") if name.strip()] if members else list(DEFAULT_MEMBERS)
    if "근무-보상시간 통계" in wb.sheetnames:
        try:
            stats_headers, stats_rows = find_table(wb["근무-보상시간 통계"], {"팀명", "엔지니어"})
            for row in stats_rows:
                name = str(row[stats_headers["엔지니어"]] or "").strip() if row else ""
                if name and str(row[stats_headers["팀명"]] or "").strip() == TEAM_NAME and name not in roster:
                    roster.append(name)
        except ValueError:
            pass
    for record in records:
        if record["name"] and record["name"] not in roster:
            roster.append(record["name"])
    return records, roster


def day_gaps(records: list[dict], day: dt.date) -> list[tuple[dt.datetime, dt.datetime]]:
    """Parts of 09:00~18:00 on a weekday not covered by any record (lunch counted as covered)."""
    window_start = dt.datetime.combine(day, WORK_START)
    window_end = dt.datetime.combine(day, WORK_END)
    spans = sorted(
        (max(r["start"], window_start), min(r["end"], window_end))
        for r in records
        if r["start"] < window_end and r["end"] > window_start
    )
    gaps, cursor = [], window_start
    for span_start, span_end in spans:
        if span_start > cursor:
            gaps.append((cursor, span_start))
        cursor = max(cursor, span_end)
    if cursor < window_end:
        gaps.append((cursor, window_end))
    return gaps


def timing(gap_start: dt.datetime, gap_end: dt.datetime, now: dt.datetime) -> str:
    if gap_end <= now:
        return "지남(미작성)"
    if gap_start >= now:
        return "예정 시간"
    return "진행 중"


def style_header(ws, row: int = 1) -> None:
    for cell in ws[row]:
        cell.font = Font(bold=True)
        cell.fill = HEADER_FILL
        cell.alignment = Alignment(horizontal="center", vertical="center")


def autosize(ws, widths: dict[int, int] | None = None) -> None:
    for col in range(1, ws.max_column + 1):
        length = max((len(str(c.value)) * (2 if any(ord(ch) > 127 for ch in str(c.value)) else 1)
                      for c in ws[get_column_letter(col)] if c.value is not None), default=6)
        ws.column_dimensions[get_column_letter(col)].width = (widths or {}).get(col, min(max(length + 2, 8), 70))
    ws.freeze_panes = "A2"


def build(records, roster, start, end, source, now) -> Workbook:
    days = [start + dt.timedelta(days=i) for i in range((end - start).days + 1)]
    weekdays = [day for day in days if day.weekday() < 5]
    wb = Workbook()

    summary = wb.active
    summary.title = "작성현황"
    day_headers = [f"{d.month}/{d.day}({'월화수목금토일'[d.weekday()]})" for d in weekdays]
    summary.append(["엔지니어", "작성 건수", *KIND_LABELS, "기타", "미작성 시간(지남)", "미작성 시간(전체)", *day_headers])
    gap_rows = []
    for name in roster:
        mine = [r for r in records if r["name"] == name]
        counts = [sum(1 for r in mine if r["kind"] == label) for label in [*KIND_LABELS, "기타"]]
        past_hours = total_hours = 0.0
        day_cells = []
        for day in weekdays:
            gaps = day_gaps(mine, day)
            texts = []
            for gap_start, gap_end in gaps:
                hours = (gap_end - gap_start).total_seconds() / 3600
                total_hours += hours
                when = timing(gap_start, gap_end, now)
                if when == "지남(미작성)":
                    past_hours += hours
                elif when == "진행 중":
                    past_hours += max(0.0, (now - gap_start).total_seconds() / 3600)
                texts.append(f"{gap_start:%H:%M}~{gap_end:%H:%M}")
                gap_rows.append([name, f"{day:%Y-%m-%d}", f"{gap_start:%H:%M}", f"{gap_end:%H:%M}", round(hours, 2), when])
            day_cells.append("OK" if not gaps else ", ".join(texts))
        summary.append([name, len(mine), *counts, round(past_hours, 1), round(total_hours, 1), *day_cells])
    style_header(summary)
    first_day_col = 2 + len(KIND_LABELS) + 4
    for row in summary.iter_rows(min_row=2):
        for cell in row[first_day_col - 1 :]:
            if cell.value != "OK":
                cell.fill = GAP_FILL
    autosize(summary)

    gap_ws = wb.create_sheet("미작성 시간")
    gap_ws.append(["엔지니어", "날짜", "시작", "종료", "시간", "구분"])
    for row in gap_rows:
        gap_ws.append(row)
    style_header(gap_ws)
    autosize(gap_ws)

    detail = wb.create_sheet("작성 내역")
    detail.append(["엔지니어", "시작", "종료", "종류", "지원유형", "고객사", "지원내용"])
    for r in sorted(records, key=lambda r: (roster.index(r["name"]) if r["name"] in roster else 99, r["start"])):
        detail.append([r["name"], f"{r['start']:%Y-%m-%d %H:%M}", f"{r['end']:%Y-%m-%d %H:%M}", r["kind"], r["type"], r["customer"], r["title"]])
    style_header(detail)
    autosize(detail)

    notes = wb.create_sheet("기준")
    for row in [
        ("집계 기간", f"{start} ~ {end}"),
        ("집계 시각", f"{now:%Y-%m-%d %H:%M}"),
        ("원본", str(source)),
        ("미작성 기준", "평일 09:00~18:00 중 어떤 기록에도 포함되지 않은 시간 (점심시간 포함, 겹치는 기록은 합쳐서 계산)"),
        ("구분", "지남(미작성)=이미 지난 시간, 진행 중=지금 걸쳐 있는 시간, 예정 시간=아직 오지 않은 시간"),
        ("건수", "기록 1건 = 1건 (주말 포함). 종류는 지원내역 본문의 '종류', 미팅은 지원, 그 외는 기타(내부업무·휴가 등)"),
        ("팀원 명단", "기본 명단(" + ", ".join(DEFAULT_MEMBERS) + ") + '근무-보상시간 통계' DS 2T + 기록이 있는 엔지니어"),
    ]:
        notes.append(list(row))
    notes.column_dimensions["A"].width = 14
    notes.column_dimensions["B"].width = 110
    return wb


def main() -> int:
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")
    today = dt.date.today()
    monday = today - dt.timedelta(days=today.weekday())
    parser = argparse.ArgumentParser(description="DS 2T 팀원별 락페이퍼 작성현황 집계")
    parser.add_argument("--source", type=Path, help="Rockpaper 주간업무보고 xlsx (기본: downloads 최신 파일)")
    parser.add_argument("--start", default=f"{monday:%Y%m%d}")
    parser.add_argument("--end", default=f"{monday + dt.timedelta(days=6):%Y%m%d}")
    parser.add_argument("--output", type=Path)
    args = parser.parse_args()

    source = args.source or max(DOWNLOADS_DIR.glob("주간업무보고*.xlsx"), key=lambda p: p.stat().st_mtime)
    start, end = parse_date(args.start), parse_date(args.end)
    now = dt.datetime.now()
    records, roster = load(source, start, end)
    wb = build(records, roster, start, end, source, now)
    output = args.output or OUTPUTS_DIR / f"team-audit_{start:%Y%m%d}_{end:%Y%m%d}.xlsx"
    output.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output)

    print(f"원본: {source}")
    print(f"기간: {start} ~ {end}, DS 2T 기록 {len(records)}건, 팀원 {len(roster)}명")
    summary = wb["작성현황"]
    for row in summary.iter_rows(min_row=2, values_only=True):
        print(f"  {row[0]}: {row[1]}건, 미작성(지남) {row[8]}h / 전체 {row[9]}h")
    print(f"생성: {output}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
