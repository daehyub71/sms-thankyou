"""STEP 1: 이름 → 구글 연락처 매칭 — 엑셀에서 이름을 읽어 구글 연락처와 매칭합니다."""

import sys
import argparse
from pathlib import Path

sys.path.insert(0, str(Path(__file__).parent))

from utils.excel_handler import read_names_from_excel, write_match_results
from utils.google_contacts import get_people_service, match_names
import config


def main():
    parser = argparse.ArgumentParser(description="STEP 1: 참석자 이름 → 구글 연락처 매칭")
    parser.add_argument("--input", required=True, help="입력 엑셀 파일 경로")
    parser.add_argument("--output-dir", default=None, help="출력 폴더 경로 (기본: data/output/)")
    parser.add_argument("--name-column", default="이름", help="이름 컬럼명 (기본: 이름)")
    args = parser.parse_args()

    input_path = Path(args.input)
    if not input_path.is_absolute():
        input_path = config.PROJECT_ROOT / input_path
    output_dir = Path(args.output_dir) if args.output_dir else config.OUTPUT_DIR

    # 1) 엑셀에서 이름 읽기
    print("=" * 55)
    print("  STEP 1: 참석자 이름 -> 구글 연락처 매칭")
    print("=" * 55)
    print()
    print(f"  입력 파일: {input_path}")
    print(f"  출력 폴더: {output_dir}")
    print()

    result = read_names_from_excel(input_path, name_column=args.name_column)
    names = result["names"]
    print(f"  총 {len(names)}명 이름 추출 완료", end="")
    if result["skipped"] > 0:
        print(f" (빈 행 {result['skipped']}건 건너뜀)", end="")
    if result["duplicates"]:
        print(f"\n  [주의] 중복 이름: {', '.join(result['duplicates'])}", end="")
    print()
    print()

    # 2) 구글 연락처 매칭
    print("  구글 연락처 검색 시작...")
    print("-" * 55)
    service = get_people_service()
    match_result = match_names(service, names)
    print("-" * 55)

    matched = match_result["matched"]
    duplicates = match_result["duplicates"]
    unmatched = match_result["unmatched"]

    print()
    m, d, u = len(matched), len(duplicates), len(unmatched)
    print(f"  매칭: {m}명 | 동명이인: {d}명 | 미매칭: {u}명")
    print()

    # 3) 결과 엑셀 저장
    paths = write_match_results(output_dir, matched, duplicates, unmatched)

    print("  결과 파일 생성 완료:")
    print(f"    - {paths['matched_path']}    ({m}명)")
    print(f"    - {paths['duplicates_path']}   ({d}명, 후보 {sum(len(d_item['candidates']) for d_item in duplicates)}건)")
    print(f"    - {paths['unmatched_path']}     ({u}명)")
    print()

    if duplicates:
        print("  [다음 단계] 2_동명이인.xlsx를 열어 올바른 연락처에 'Y'를 입력 후 저장해주세요.")
    print()
    print("=" * 55)
    print("  STEP 1 완료")
    print("=" * 55)


if __name__ == "__main__":
    main()
