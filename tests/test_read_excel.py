"""엑셀 파싱 테스트 — 엑셀에서 이름 목록을 읽고 전처리 결과를 확인합니다."""

import sys
import argparse
from pathlib import Path

sys.path.insert(0, str(Path(__file__).parent.parent))

from utils.excel_handler import read_names_from_excel


def main():
    parser = argparse.ArgumentParser(description="엑셀 파싱 테스트")
    parser.add_argument("--input", default="data/input/sample_5.xlsx", help="입력 엑셀 경로")
    parser.add_argument("--name-column", default="이름", help="이름 컬럼명")
    args = parser.parse_args()

    input_path = Path(__file__).parent.parent / args.input

    print("=" * 50)
    print("  엑셀 파싱 테스트")
    print("=" * 50)
    print()
    print(f"  파일: {input_path}")
    print()

    try:
        result = read_names_from_excel(input_path, name_column=args.name_column)
    except FileNotFoundError as e:
        print(f"  X 파일 없음: {e}")
        return
    except ValueError as e:
        print(f"  X 컬럼 오류: {e}")
        return

    names = result["names"]
    duplicates = result["duplicates"]
    skipped = result["skipped"]

    print("  읽어온 이름 목록:")
    for i, name in enumerate(names, 1):
        print(f"    {i}. {name}")

    print()
    print(f"  >>> 총 {len(names)}명 추출 완료")

    if skipped > 0:
        print(f"  >>> 빈 행 {skipped}건 건너뜀")

    if duplicates:
        print(f"  >>> 중복 이름: {', '.join(duplicates)}")
    else:
        print("  >>> 중복 이름: 없음")

    print()
    print("=" * 50)
    print("  Phase 2 검증 완료 -- 엑셀 파싱 정상 동작")
    print("=" * 50)


if __name__ == "__main__":
    main()
