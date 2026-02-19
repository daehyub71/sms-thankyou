"""Google People API 인증 테스트 — OAuth 인증 및 연락처 접근 권한을 확인합니다."""

import sys
from pathlib import Path

# 프로젝트 루트를 path에 추가
sys.path.insert(0, str(Path(__file__).parent.parent))

from utils.google_contacts import authenticate, get_people_service, get_total_contacts_count


def main():
    print("=" * 50)
    print("  Google People API 인증 테스트")
    print("=" * 50)
    print()

    # 1. OAuth 인증 테스트
    print("[1/3] Google OAuth 인증 시도...")
    try:
        creds = authenticate()
        print("  ✅ Google OAuth 인증 성공")
    except FileNotFoundError as e:
        print(f"  ❌ 인증 파일 없음: {e}")
        print()
        print("👉 Google Cloud Console에서 OAuth 클라이언트 ID를 생성하고")
        print("   JSON 파일을 credentials/google_oauth.json에 저장해주세요.")
        print("   (개발계획서 부록 A 참고)")
        return
    except Exception as e:
        print(f"  ❌ 인증 실패: {e}")
        return

    # 2. People API 서비스 연결 테스트
    print("[2/3] People API 서비스 연결...")
    try:
        service = get_people_service()
        print("  ✅ People API 접근 권한 확인")
    except Exception as e:
        print(f"  ❌ People API 연결 실패: {e}")
        return

    # 3. 연락처 조회 테스트
    print("[3/3] 연락처 목록 조회...")
    try:
        # 연락처 목록 가져오기 (1건만 조회하여 총 개수 확인)
        results = service.people().connections().list(
            resourceName="people/me",
            pageSize=10,
            personFields="names,phoneNumbers",
        ).execute()

        connections = results.get("connections", [])
        total = results.get("totalPeople", 0) or results.get("totalItems", len(connections))

        print(f"  ✅ 내 연락처 총 {total}건 확인됨")

        # 처음 몇 건 미리보기
        if connections:
            print()
            print("  [연락처 미리보기 (최대 5건)]")
            for i, person in enumerate(connections[:5]):
                names = person.get("names", [])
                name = names[0].get("displayName", "(이름 없음)") if names else "(이름 없음)"
                phones = person.get("phoneNumbers", [])
                phone = phones[0].get("value", "(번호 없음)") if phones else "(번호 없음)"
                print(f"    {i + 1}. {name} — {phone}")
    except Exception as e:
        print(f"  ❌ 연락처 조회 실패: {e}")
        return

    print()
    print("=" * 50)
    print("  ✅ Phase 1 검증 완료 — Google API 정상 동작")
    print("=" * 50)


if __name__ == "__main__":
    main()
