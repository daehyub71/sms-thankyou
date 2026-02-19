"""연락처 매칭 테스트 — 이름으로 구글 연락처를 검색하고 3가지 분류를 확인합니다."""

import sys
import argparse
from pathlib import Path

sys.path.insert(0, str(Path(__file__).parent.parent))

from utils.google_contacts import get_people_service, match_names


def main():
    parser = argparse.ArgumentParser(description="연락처 매칭 테스트")
    parser.add_argument(
        "--names",
        required=True,
        help="쉼표로 구분된 이름 목록 (예: 홍길동,김철수,없는사람)",
    )
    args = parser.parse_args()

    names = [n.strip() for n in args.names.split(",") if n.strip()]

    print("=" * 55)
    print("  구글 연락처 매칭 테스트")
    print("=" * 55)
    print()
    print(f"  검색 대상: {len(names)}명")
    print()

    service = get_people_service()
    result = match_names(service, names)

    matched = result["matched"]
    duplicates = result["duplicates"]
    unmatched = result["unmatched"]

    print()
    print("-" * 55)
    print()

    # 매칭 결과 출력
    for item in matched:
        phone_display = item["phone"] or "(번호 없음)"
        print(f"  [{item['name']}] -> 매칭 1건: {phone_display}")

    for item in duplicates:
        print(f"  [{item['name']}] -> 동명이인 {len(item['candidates'])}건 발견")
        for c in item["candidates"]:
            org = f" - {c['organization']}" if c["organization"] else ""
            print(f"    - {c['phone']}{org} ({c['google_name']})")

    for item in unmatched:
        print(f"  [{item['name']}] -> 미매칭 ({item['reason']})")

    print()
    m = len(matched)
    d = len(duplicates)
    u = len(unmatched)
    print(f"  매칭: {m}명 | 동명이인: {d}명 | 미매칭: {u}명")
    print()
    print("=" * 55)
    print("  Phase 3 검증 완료")
    print("=" * 55)


if __name__ == "__main__":
    main()
