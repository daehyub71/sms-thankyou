"""Google People API 연동 모듈 — OAuth 인증, 연락처 조회, 이름 매칭 기능을 제공합니다."""

import sys
import time
from pathlib import Path

from google.auth.transport.requests import Request
from google.oauth2.credentials import Credentials
from google_auth_oauthlib.flow import InstalledAppFlow
from googleapiclient.discovery import build

# 프로젝트 루트를 path에 추가
sys.path.insert(0, str(Path(__file__).parent.parent))
import config


def authenticate():
    """Google OAuth 2.0 인증을 수행하고 credentials 객체를 반환합니다.

    최초 실행 시 브라우저에서 구글 로그인/권한 승인이 필요하며,
    이후에는 저장된 토큰을 자동으로 사용합니다.

    Returns:
        google.oauth2.credentials.Credentials: 인증된 자격 증명
    """
    creds = None

    # 기존 토큰이 있으면 로드
    if config.GOOGLE_TOKEN_PATH.exists():
        creds = Credentials.from_authorized_user_file(
            str(config.GOOGLE_TOKEN_PATH), config.GOOGLE_SCOPES
        )

    # 토큰이 없거나 만료된 경우
    if not creds or not creds.valid:
        if creds and creds.expired and creds.refresh_token:
            creds.refresh(Request())
        else:
            if not config.GOOGLE_CREDENTIALS_PATH.exists():
                raise FileNotFoundError(
                    f"OAuth 클라이언트 JSON 파일이 없습니다: {config.GOOGLE_CREDENTIALS_PATH}\n"
                    "Google Cloud Console에서 OAuth 클라이언트 ID를 생성하고\n"
                    "JSON 파일을 다운로드하여 위 경로에 저장해주세요."
                )
            flow = InstalledAppFlow.from_client_secrets_file(
                str(config.GOOGLE_CREDENTIALS_PATH), config.GOOGLE_SCOPES
            )
            creds = flow.run_local_server(port=0)

        # 토큰 저장
        config.GOOGLE_TOKEN_PATH.parent.mkdir(parents=True, exist_ok=True)
        config.GOOGLE_TOKEN_PATH.write_text(creds.to_json())

    return creds


def get_people_service():
    """인증된 Google People API 서비스 객체를 반환합니다.

    Returns:
        googleapiclient.discovery.Resource: People API 서비스 객체
    """
    creds = authenticate()
    service = build("people", "v1", credentials=creds)
    return service


def get_total_contacts_count(service):
    """전체 연락처 수를 반환합니다.

    Args:
        service: People API 서비스 객체

    Returns:
        int: 전체 연락처 수
    """
    results = service.people().connections().list(
        resourceName="people/me",
        pageSize=1,
        personFields="names",
    ).execute()
    return results.get("totalPeople", 0) or results.get("totalItems", 0)


def search_contacts_by_name(service, name):
    """이름으로 구글 연락처를 검색합니다.

    Args:
        service: People API 서비스 객체
        name: 검색할 이름 문자열

    Returns:
        list[dict]: 검색 결과 리스트. 각 항목은 다음 키를 포함:
            - name (str): 구글 연락처에 저장된 이름
            - phone (str): 전화번호
            - organization (str): 소속/직장
            - note (str): 메모
    """
    results = service.people().searchContacts(
        query=name,
        readMask="names,phoneNumbers,organizations,biographies",
        pageSize=10,
    ).execute()

    contacts = []
    for result in results.get("results", []):
        person = result.get("person", {})

        # 이름 추출
        names = person.get("names", [])
        display_name = names[0].get("displayName", "") if names else ""

        # 전화번호 추출
        phones = person.get("phoneNumbers", [])
        phone = phones[0].get("value", "") if phones else ""

        # 소속 추출
        orgs = person.get("organizations", [])
        org = orgs[0].get("name", "") if orgs else ""

        # 메모 추출
        bios = person.get("biographies", [])
        note = bios[0].get("value", "") if bios else ""

        if display_name:
            contacts.append({
                "name": display_name,
                "phone": phone,
                "organization": org,
                "note": note,
            })

    return contacts


def _is_exact_match(query_name, contact_name):
    """입력 이름과 연락처 이름이 일치하는지 판단합니다.

    공백 제거 후 비교하며, 한쪽이 다른 쪽에 포함되는 경우도 매칭으로 판단합니다.
    예: "김철수" == "김철수", "김철수" in "김철수 (회사)"
    """
    q = query_name.replace(" ", "")
    c = contact_name.replace(" ", "")
    return q == c or q in c or c in q


def match_names(service, names, delay=0.3):
    """이름 목록을 구글 연락처와 매칭하여 3가지로 분류합니다.

    Args:
        service: People API 서비스 객체
        names: list[str] - 검색할 이름 목록
        delay: float - API 호출 간 대기 시간 (초), rate limit 방지

    Returns:
        dict: {
            "matched": list[dict] - 1건 매칭된 항목
                각 항목: {name, phone, google_name, note}
            "duplicates": list[dict] - 동명이인(다건 매칭) 항목
                각 항목: {name, candidates: [{phone, google_name, organization, note}]}
            "unmatched": list[dict] - 미매칭 항목
                각 항목: {name, reason}
        }
    """
    matched = []
    duplicates = []
    unmatched = []

    total = len(names)
    for i, name in enumerate(names, 1):
        print(f"  [{i}/{total}] '{name}' 검색 중...", end="", flush=True)

        try:
            contacts = search_contacts_by_name(service, name)
        except Exception as e:
            print(f" X API 오류: {e}")
            unmatched.append({"name": name, "reason": f"API 오류: {e}"})
            time.sleep(delay)
            continue

        # 정확히 이름이 일치하는 후보만 필터링
        exact_matches = [c for c in contacts if _is_exact_match(name, c["name"])]

        if len(exact_matches) == 1:
            c = exact_matches[0]
            print(f" -> 매칭: {c['phone']}")
            matched.append({
                "name": name,
                "phone": c["phone"],
                "google_name": c["name"],
                "note": "1건 매칭",
            })
        elif len(exact_matches) > 1:
            print(f" -> 동명이인 {len(exact_matches)}건")
            candidates = []
            for c in exact_matches:
                candidates.append({
                    "phone": c["phone"],
                    "google_name": c["name"],
                    "organization": c["organization"],
                    "note": c["note"],
                })
            duplicates.append({
                "name": name,
                "candidates": candidates,
            })
        else:
            print(f" -> 미매칭")
            unmatched.append({"name": name, "reason": "구글 연락처에 없음"})

        time.sleep(delay)

    return {
        "matched": matched,
        "duplicates": duplicates,
        "unmatched": unmatched,
    }
