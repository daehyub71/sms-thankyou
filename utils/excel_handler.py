"""엑셀 읽기/쓰기 유틸리티 — openpyxl 기반으로 엑셀 파일을 처리합니다."""

from pathlib import Path
from collections import Counter
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, Alignment, PatternFill
from openpyxl.utils import get_column_letter


def read_names_from_excel(file_path, name_column="이름"):
    """엑셀 파일에서 이름 목록을 읽어옵니다.

    Args:
        file_path: 엑셀 파일 경로
        name_column: 이름이 있는 컬럼명 (기본값: "이름")

    Returns:
        dict: {
            "names": list[str] - 전처리된 이름 목록,
            "duplicates": list[str] - 중복된 이름 목록,
            "skipped": int - 건너뛴 빈 행 수,
            "raw_count": int - 원본 행 수 (헤더 제외)
        }

    Raises:
        FileNotFoundError: 파일이 없는 경우
        ValueError: 지정한 컬럼명이 없는 경우
    """
    file_path = Path(file_path)
    if not file_path.exists():
        raise FileNotFoundError(f"엑셀 파일을 찾을 수 없습니다: {file_path}")

    wb = load_workbook(file_path, read_only=True)
    ws = wb.active

    # 헤더 행에서 이름 컬럼 인덱스 찾기
    header_row = next(ws.iter_rows(min_row=1, max_row=1, values_only=True))
    headers = [str(h).strip() if h else "" for h in header_row]

    if name_column not in headers:
        wb.close()
        raise ValueError(
            f"'{name_column}' 컬럼을 찾을 수 없습니다. "
            f"사용 가능한 컬럼: {headers}"
        )

    col_idx = headers.index(name_column)

    # 데이터 읽기
    names = []
    skipped = 0
    raw_count = 0

    for row in ws.iter_rows(min_row=2, values_only=True):
        raw_count += 1
        if col_idx >= len(row) or row[col_idx] is None:
            skipped += 1
            continue

        name = str(row[col_idx]).strip()
        if not name:
            skipped += 1
            continue

        names.append(name)

    wb.close()

    # 중복 이름 감지
    name_counts = Counter(names)
    duplicates = [name for name, count in name_counts.items() if count > 1]

    return {
        "names": names,
        "duplicates": duplicates,
        "skipped": skipped,
        "raw_count": raw_count,
    }


def write_matched_excel(file_path, data, columns, sheet_name="매칭완료"):
    """매칭 결과를 엑셀 파일로 저장합니다.

    Args:
        file_path: 저장할 엑셀 파일 경로
        data: list[dict] - 행 데이터 리스트
        columns: list[str] - 컬럼명 리스트
        sheet_name: 시트 이름
    """
    wb = Workbook()
    ws = wb.active
    ws.title = sheet_name

    # 헤더 스타일
    header_font = Font(bold=True, color="FFFFFF")
    header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
    header_align = Alignment(horizontal="center")

    # 헤더 작성
    for col_idx, col_name in enumerate(columns, 1):
        cell = ws.cell(row=1, column=col_idx, value=col_name)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = header_align

    # 데이터 작성
    for row_idx, row_data in enumerate(data, 2):
        for col_idx, col_name in enumerate(columns, 1):
            ws.cell(row=row_idx, column=col_idx, value=row_data.get(col_name, ""))

    # 컬럼 너비 자동 조정
    for col_idx, col_name in enumerate(columns, 1):
        max_length = len(col_name)
        for row in ws.iter_rows(min_row=2, min_col=col_idx, max_col=col_idx, values_only=True):
            val = str(row[0]) if row[0] else ""
            max_length = max(max_length, len(val))
        # 한글은 2배 너비 적용
        adjusted_width = min(max_length * 2 + 4, 50)
        ws.column_dimensions[get_column_letter(col_idx)].width = adjusted_width

    Path(file_path).parent.mkdir(parents=True, exist_ok=True)
    wb.save(file_path)


def write_match_results(output_dir, matched, duplicates, unmatched):
    """매칭 결과를 3개의 엑셀 파일로 저장합니다.

    Args:
        output_dir: 출력 폴더 경로
        matched: list[dict] - 1건 매칭 항목 ({name, phone, google_name, note})
        duplicates: list[dict] - 동명이인 항목 ({name, candidates: [...]})
        unmatched: list[dict] - 미매칭 항목 ({name, reason})

    Returns:
        dict: 생성된 파일 경로 {matched_path, duplicates_path, unmatched_path}
    """
    output_dir = Path(output_dir)
    output_dir.mkdir(parents=True, exist_ok=True)

    # 1) 매칭완료.xlsx
    matched_path = output_dir / "1_매칭완료.xlsx"
    matched_data = []
    for item in matched:
        matched_data.append({
            "이름": item["name"],
            "전화번호": item["phone"],
            "구글연락처_이름": item["google_name"],
            "비고": item["note"],
        })
    write_matched_excel(
        matched_path,
        matched_data,
        ["이름", "전화번호", "구글연락처_이름", "비고"],
        sheet_name="매칭완료",
    )

    # 2) 동명이인.xlsx
    dup_path = output_dir / "2_동명이인.xlsx"
    dup_data = []
    for item in duplicates:
        for idx, c in enumerate(item["candidates"], 1):
            org_note = c.get("organization", "")
            if c.get("note"):
                org_note = f"{org_note} / {c['note']}" if org_note else c["note"]
            dup_data.append({
                "이름": item["name"],
                "후보번호": idx,
                "전화번호": c["phone"],
                "구글연락처_이름": c["google_name"],
                "소속/메모": org_note,
                "선택(Y/N)": "",
            })
    write_matched_excel(
        dup_path,
        dup_data,
        ["이름", "후보번호", "전화번호", "구글연락처_이름", "소속/메모", "선택(Y/N)"],
        sheet_name="동명이인",
    )

    # 3) 미매칭.xlsx
    unmatched_path = output_dir / "3_미매칭.xlsx"
    unmatched_data = []
    for item in unmatched:
        unmatched_data.append({
            "이름": item["name"],
            "상태": item["reason"],
        })
    write_matched_excel(
        unmatched_path,
        unmatched_data,
        ["이름", "상태"],
        sheet_name="미매칭",
    )

    return {
        "matched_path": str(matched_path),
        "duplicates_path": str(dup_path),
        "unmatched_path": str(unmatched_path),
    }
