# 행사 참석자 감사문자 자동발송 시스템 — 상세 개발 계획서

> **작성일**: 2026-02-19
> **버전**: v1.0
> **상위 문서**: [SMS_감사문자_개발계획서.md](SMS_감사문자_개발계획서.md)
> **목적**: 개발계획서를 기반으로 한 구체적 구현 명세 및 Phase별 실행 계획

---

## 1. 시스템 아키텍처 상세

### 1.1. 컴포넌트 구성도

```
┌─────────────────────────────────────────────────────────────────────┐
│                  SMS 감사문자 자동발송 시스템                          │
├─────────────────────────────────────────────────────────────────────┤
│                                                                     │
│  [입력]                                                             │
│  ┌──────────────┐                                                  │
│  │ 참석자.xlsx   │                                                  │
│  │ (이름 목록)   │                                                  │
│  └──────┬───────┘                                                  │
│         │                                                           │
│         ▼                                                           │
│  ┌─────────────────────────────────────────────────────────────┐   │
│  │               step1_match.py (매칭 엔진)                     │   │
│  │                                                             │   │
│  │  ┌──────────────┐    ┌──────────────┐    ┌──────────────┐  │   │
│  │  │ excel_handler│───▶│google_contacts│───▶│ excel_handler│  │   │
│  │  │   .read()    │    │  .search()   │    │  .write()    │  │   │
│  │  └──────────────┘    └──────┬───────┘    └──────────────┘  │   │
│  │                             │                               │   │
│  │                    ┌────────┴────────┐                      │   │
│  │                    │ Google People   │                      │   │
│  │                    │ API (OAuth2)    │                      │   │
│  │                    └─────────────────┘                      │   │
│  └─────────────────────────────────────────────────────────────┘   │
│         │                                                           │
│         ▼                                                           │
│  ┌──────────────┐  ┌──────────────┐  ┌──────────────┐             │
│  │1_매칭완료.xlsx│  │2_동명이인.xlsx│  │3_미매칭.xlsx  │             │
│  └──────────────┘  └──────┬───────┘  └──────────────┘             │
│                           │                                         │
│                    [사용자 수동 선택]                                 │
│                           │                                         │
│         ┌─────────────────┘                                         │
│         ▼                                                           │
│  ┌─────────────────────────────────────────────────────────────┐   │
│  │               step3_send.py (발송 엔진)                      │   │
│  │                                                             │   │
│  │  ┌──────────────┐    ┌──────────────┐    ┌──────────────┐  │   │
│  │  │ excel_handler│───▶│  sms_sender  │───▶│ excel_handler│  │   │
│  │  │ .read_merge()│    │  .send()     │    │ .write_report│  │   │
│  │  └──────────────┘    └──────┬───────┘    └──────────────┘  │   │
│  │                             │                               │   │
│  │                    ┌────────┴────────┐                      │   │
│  │                    │ CoolSMS API    │                      │   │
│  │                    │ (API Key)      │                      │   │
│  │                    └─────────────────┘                      │   │
│  └─────────────────────────────────────────────────────────────┘   │
│         │                                                           │
│         ▼                                                           │
│  ┌──────────────┐                                                  │
│  │4_발송결과.xlsx│                                                  │
│  └──────────────┘                                                  │
└─────────────────────────────────────────────────────────────────────┘
```

### 1.2. 데이터 흐름 상세

```
[참석자.xlsx]
      │
      │  excel_handler.read_names()
      ▼
┌─────────────┐
│ names: list │  ["홍길동", "김철수", "이영희", ...]
└──────┬──────┘
       │
       │  google_contacts.search_by_name(name) × N명
       ▼
┌───────────────────────────────────┐
│ MatchResult (per name)            │
│  status: MATCHED|MULTIPLE|NONE   │
│  candidates: [{                   │
│    name, phone, org, memo         │
│  }, ...]                          │
└──────────────┬────────────────────┘
               │
               │  classify()
               ▼
     ┌─────────┼─────────┐
     ▼         ▼         ▼
 [MATCHED]  [MULTIPLE]  [NONE]
     │         │         │
     ▼         ▼         ▼
 1_매칭완료  2_동명이인  3_미매칭
   .xlsx      .xlsx      .xlsx
     │         │
     │    [사용자 Y 선택]
     │         │
     ▼         ▼
┌─────────────────────┐
│ send_list: list     │  [(이름, 전화번호), ...]
└──────────┬──────────┘
           │
           │  sms_sender.send_sms(phone, message) × N건
           ▼
┌─────────────────────┐
│ SendResult          │
│  status: OK|FAIL    │
│  error_msg: str     │
│  timestamp: datetime│
└──────────┬──────────┘
           │
           ▼
      4_발송결과.xlsx
```

---

## 2. 모듈별 상세 설계

### 2.1. `config.py` — 공통 설정

```python
"""
설정 관리 모듈
- .env 파일에서 환경변수 로드
- 경로, API 키 등 공통 설정 집중 관리
"""
import os
from pathlib import Path
from dotenv import load_dotenv

# .env 로드
load_dotenv()

# ── 경로 설정 ──
PROJECT_ROOT = Path(__file__).parent
DATA_INPUT_DIR = PROJECT_ROOT / "data" / "input"
DATA_OUTPUT_DIR = PROJECT_ROOT / "data" / "output"
CREDENTIALS_DIR = PROJECT_ROOT / "credentials"

# ── Google API 설정 ──
GOOGLE_CREDENTIALS_PATH = CREDENTIALS_DIR / os.getenv(
    "GOOGLE_CREDENTIALS_PATH", "google_oauth.json"
)
GOOGLE_TOKEN_PATH = CREDENTIALS_DIR / "token.json"
GOOGLE_SCOPES = [
    "https://www.googleapis.com/auth/contacts.readonly"
]

# ── CoolSMS 설정 ──
COOLSMS_API_KEY = os.getenv("COOLSMS_API_KEY", "")
COOLSMS_API_SECRET = os.getenv("COOLSMS_API_SECRET", "")
COOLSMS_SENDER_PHONE = os.getenv("COOLSMS_SENDER_PHONE", "")

# ── SMS 발송 설정 ──
SMS_DELAY_SECONDS = 0.5          # 발송 간격 (초)
SMS_COST_PER_MSG = 20            # 건당 예상 비용 (원)

# ── 엑셀 파일명 설정 ──
OUTPUT_MATCHED = "1_매칭완료.xlsx"
OUTPUT_MULTIPLE = "2_동명이인.xlsx"
OUTPUT_UNMATCHED = "3_미매칭.xlsx"
OUTPUT_SEND_REPORT = "4_발송결과.xlsx"
```

---

### 2.2. `utils/google_contacts.py` — Google People API 연동

#### 2.2.1. 클래스 설계

```python
"""
Google 연락처 조회 모듈
- OAuth 2.0 인증 관리 (토큰 자동 갱신)
- 이름 기반 연락처 검색
- 검색 결과 분류 (단일 매칭 / 동명이인 / 미매칭)
"""
from dataclasses import dataclass, field
from enum import Enum
from typing import Optional

class MatchStatus(Enum):
    MATCHED = "matched"         # 1건 정확 매칭
    MULTIPLE = "multiple"       # 동명이인 (2건 이상)
    UNMATCHED = "unmatched"     # 매칭 없음


@dataclass
class ContactInfo:
    """구글 연락처 1건의 정보"""
    name: str                              # 구글에 저장된 이름
    phone: str                             # 전화번호
    organization: Optional[str] = None     # 소속 (회사/조직)
    memo: Optional[str] = None             # 메모/비고
    resource_name: str = ""                # People API 리소스 ID


@dataclass
class MatchResult:
    """이름 1건에 대한 매칭 결과"""
    query_name: str                        # 검색한 이름 (엑셀 원본)
    status: MatchStatus                    # 매칭 상태
    candidates: list[ContactInfo] = field(default_factory=list)


class GoogleContactsClient:
    """Google People API 클라이언트"""

    def __init__(self, credentials_path, token_path, scopes):
        """
        초기화 및 인증
        - credentials_path: OAuth 클라이언트 JSON 경로
        - token_path: 저장된 토큰 경로 (자동 갱신)
        - scopes: API 권한 범위
        """
        ...

    def authenticate(self) -> bool:
        """
        OAuth 2.0 인증 수행
        1. token.json 존재 → 토큰 로드 → 만료 시 자동 갱신
        2. token.json 없음 → 브라우저 인증 플로우 실행
        Returns: 인증 성공 여부
        """
        ...

    def get_total_contacts_count(self) -> int:
        """
        전체 연락처 수 조회 (연결 테스트용)
        API: people.connections.list (totalPeople)
        """
        ...

    def search_by_name(self, name: str) -> MatchResult:
        """
        이름으로 연락처 검색
        API: people.searchContacts

        처리 로직:
        1. People API searchContacts 호출 (query=name)
        2. 결과에서 phoneNumbers 있는 항목만 필터링
        3. 이름 정확 매칭 확인 (familyName + givenName vs 전체 이름)
        4. 결과 수에 따라 MatchStatus 분류:
           - 0건 → UNMATCHED
           - 1건 → MATCHED
           - 2건+ → MULTIPLE

        Args:
            name: 검색할 이름 (예: "홍길동")
        Returns:
            MatchResult
        """
        ...

    def _extract_contact_info(self, person: dict) -> Optional[ContactInfo]:
        """
        People API 응답에서 ContactInfo 추출

        추출 필드:
        - names[0].displayName → name
        - phoneNumbers[0].value → phone (정규화 적용)
        - organizations[0].name → organization
        - biographies[0].value → memo

        전화번호 정규화:
        - "+82 10-1234-5678" → "01012345678"
        - "010-1234-5678" → "01012345678"
        - "010 1234 5678" → "01012345678"
        """
        ...

    def _normalize_phone(self, phone: str) -> str:
        """
        전화번호 정규화
        - 국가코드 제거 (+82 → 0)
        - 하이픈, 공백 제거
        - 숫자만 남기기
        """
        ...

    def batch_search(self, names: list[str],
                     on_progress=None) -> list[MatchResult]:
        """
        여러 이름 일괄 검색

        Args:
            names: 이름 목록
            on_progress: 진행 콜백 fn(current, total, name, status)
        Returns:
            MatchResult 목록
        """
        ...
```

#### 2.2.2. Google People API 호출 상세

```
┌─────────────────────────────────────────────────────────┐
│ API: people.searchContacts                              │
│                                                         │
│ Endpoint: GET /v1/people:searchContacts                 │
│                                                         │
│ Parameters:                                             │
│   query       = "홍길동"                                 │
│   readMask    = "names,phoneNumbers,organizations,      │
│                  biographies"                            │
│   pageSize    = 10                                      │
│                                                         │
│ Response:                                               │
│ {                                                       │
│   "results": [                                          │
│     {                                                   │
│       "person": {                                       │
│         "resourceName": "people/c123456",               │
│         "names": [{                                     │
│           "displayName": "홍길동",                        │
│           "familyName": "홍",                            │
│           "givenName": "길동"                            │
│         }],                                             │
│         "phoneNumbers": [{                              │
│           "value": "010-1234-5678",                     │
│           "type": "mobile"                              │
│         }],                                             │
│         "organizations": [{                             │
│           "name": "ABC회사"                              │
│         }],                                             │
│         "biographies": [{                               │
│           "value": "대학 동기"                            │
│         }]                                              │
│       }                                                 │
│     }                                                   │
│   ]                                                     │
│ }                                                       │
└─────────────────────────────────────────────────────────┘
```

#### 2.2.3. 이름 매칭 알고리즘

```
입력: query_name = "홍길동"

1. API 검색 (query="홍길동")
      │
      ▼
2. 결과 필터링
   ├─ phoneNumbers가 없는 결과 → 제외
   └─ 남은 결과 목록
      │
      ▼
3. 이름 비교 (정확 매칭 우선)
   ├─ displayName == query_name → 정확 매칭 그룹
   ├─ familyName + givenName == query_name → 정확 매칭 그룹
   └─ 부분 매칭 (성 또는 이름만 일치) → 후보에서 제외
      │
      ▼
4. 분류
   ├─ 정확 매칭 0건 → UNMATCHED
   ├─ 정확 매칭 1건 → MATCHED
   └─ 정확 매칭 2건+ → MULTIPLE (동명이인)
```

#### 2.2.4. API 제한 및 대응

| 항목 | 제한 | 대응 |
|------|------|------|
| 일일 쿼터 | 요청 수 제한 (기본 1,000회/일) | 100명 검색 시 충분, 별도 대응 불필요 |
| 속도 제한 | 초당 약 10회 | 검색 간 0.1초 대기 적용 |
| searchContacts 결과 | 최대 10건/페이지 | 동명이인이 10명 초과할 가능성 극히 낮음 |
| 토큰 만료 | 1시간 | google-auth 라이브러리가 자동 갱신 처리 |

---

### 2.3. `utils/excel_handler.py` — 엑셀 처리

#### 2.3.1. 함수 설계

```python
"""
엑셀 파일 읽기/쓰기 유틸리티
- 입력 엑셀에서 이름 추출
- 매칭 결과 3개 엑셀 출력 (서식 포함)
- 발송 목록 병합 읽기
- 발송 결과 엑셀 출력
"""
from dataclasses import dataclass
from pathlib import Path
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment


# ── 엑셀 서식 상수 ──
HEADER_FONT = Font(bold=True, color="FFFFFF", size=11)
HEADER_FILL = PatternFill(start_color="4472C4", end_color="4472C4",
                          fill_type="solid")
HEADER_ALIGNMENT = Alignment(horizontal="center", vertical="center")
WARNING_FILL = PatternFill(start_color="FFF2CC", end_color="FFF2CC",
                           fill_type="solid")  # 동명이인 강조


def read_names(file_path: Path, column_name: str = "이름") -> list[str]:
    """
    입력 엑셀에서 이름 목록 추출

    처리 로직:
    1. openpyxl로 파일 로드
    2. 1행에서 column_name과 일치하는 열 탐색
    3. 해당 열의 2행부터 데이터 읽기
    4. 전처리:
       - 양쪽 공백 제거 (.strip())
       - 빈 문자열 스킵
       - None 스킵
    5. 중복 이름 감지 → 경고 메시지 출력 (제거하지는 않음)

    Args:
        file_path: 엑셀 파일 경로
        column_name: 이름이 있는 컬럼 헤더명

    Returns:
        이름 문자열 리스트

    Raises:
        FileNotFoundError: 파일 없음
        ValueError: 지정한 컬럼명을 찾을 수 없음
    """
    ...


def write_matched(results: list, output_path: Path) -> int:
    """
    1_매칭완료.xlsx 생성

    컬럼: 이름 | 전화번호 | 구글연락처_이름 | 비고
    서식: 헤더 강조 (파란 배경, 흰 글씨), 컬럼 너비 자동 조정

    Args:
        results: MATCHED 상태의 MatchResult 목록
        output_path: 출력 파일 경로
    Returns:
        기록된 행 수
    """
    ...


def write_multiple(results: list, output_path: Path) -> int:
    """
    2_동명이인.xlsx 생성

    컬럼: 이름 | 후보번호 | 전화번호 | 구글연락처_이름 | 소속/메모 | 선택(Y/N)
    서식:
    - 헤더 강조
    - "선택(Y/N)" 컬럼은 노란 배경으로 강조 (사용자 입력 유도)
    - 같은 이름의 후보 행들을 시각적으로 그룹핑 (교대 배경색)

    Args:
        results: MULTIPLE 상태의 MatchResult 목록
        output_path: 출력 파일 경로
    Returns:
        기록된 이름 수 (후보 행 수 아님)
    """
    ...


def write_unmatched(results: list, output_path: Path) -> int:
    """
    3_미매칭.xlsx 생성

    컬럼: 이름 | 상태
    서식: 헤더 강조

    Args:
        results: UNMATCHED 상태의 MatchResult 목록
        output_path: 출력 파일 경로
    Returns:
        기록된 행 수
    """
    ...


@dataclass
class SendTarget:
    """발송 대상 1건"""
    name: str
    phone: str


def read_send_list(output_dir: Path) -> list[SendTarget]:
    """
    발송 대상 목록 병합 읽기

    처리 로직:
    1. 1_매칭완료.xlsx 전체 행 읽기 → 발송 목록에 추가
    2. 2_동명이인.xlsx 읽기 → "선택(Y/N)" 컬럼이 "Y"인 행만 추가
    3. 전화번호 중복 제거 (같은 번호로 2건 발송 방지)
    4. 전화번호 유효성 검증 (01X로 시작, 10~11자리)

    Args:
        output_dir: 매칭 결과 엑셀이 있는 폴더
    Returns:
        SendTarget 리스트

    Raises:
        FileNotFoundError: 매칭완료 파일 없음
    """
    ...


def write_send_report(results: list, output_path: Path) -> dict:
    """
    4_발송결과.xlsx 생성

    컬럼: 이름 | 전화번호 | 발송상태 | 실패사유 | 발송시간
    서식:
    - 헤더 강조
    - "성공" → 초록 배경
    - "실패" → 빨간 배경 + 실패사유 표시
    - 마지막 행에 요약 (총 N건, 성공 N건, 실패 N건)

    Args:
        results: SendResult 목록
        output_path: 출력 파일 경로
    Returns:
        {"total": N, "success": N, "fail": N}
    """
    ...


def _apply_header_style(ws, headers: list[str]):
    """헤더 행에 공통 서식 적용"""
    ...


def _auto_adjust_column_width(ws):
    """컬럼 너비를 내용에 맞게 자동 조정"""
    ...
```

#### 2.3.2. 엑셀 서식 명세

```
┌─────────────────────────────────────────────────────────┐
│ 1_매칭완료.xlsx                                          │
├─────────────────────────────────────────────────────────┤
│                                                         │
│  ┌──────┬──────────────┬──────────────┬────────┐       │
│  │ 이름 │   전화번호    │구글연락처_이름│  비고  │       │
│  ├──────┼──────────────┼──────────────┼────────┤       │
│  │      │  ← 파란 배경, 흰색 볼드 글씨 →        │       │
│  ├──────┼──────────────┼──────────────┼────────┤       │
│  │홍길동│01012345678   │홍길동        │1건 매칭│       │
│  │이영희│01098765432   │이영희        │1건 매칭│       │
│  └──────┴──────────────┴──────────────┴────────┘       │
│                                                         │
└─────────────────────────────────────────────────────────┘

┌─────────────────────────────────────────────────────────┐
│ 2_동명이인.xlsx                                          │
├─────────────────────────────────────────────────────────┤
│                                                         │
│  ┌────┬────┬──────────┬────────┬────────┬──────────┐   │
│  │이름│후보│ 전화번호  │구글이름│소속/메모│선택(Y/N) │   │
│  ├────┼────┼──────────┼────────┼────────┼──────────┤   │
│  │    │    │← 파란 배경, 흰색 볼드 →     │← 노란배경│   │
│  ├────┼────┼──────────┼────────┼────────┼──────────┤   │
│  │김철│ 1  │0101111…  │김철수  │A회사   │          │   │
│  │  수│ 2  │0103333…  │김철수  │대학동기│    Y     │   │ ← 사용자 입력
│  │    │ 3  │0105555…  │김철수  │       │          │   │
│  ├────┼────┼──────────┼────────┼────────┼──────────┤   │
│  │박민│ 1  │0102222…  │박민수  │B회사   │    Y     │   │ ← 사용자 입력
│  │  수│ 2  │0104444…  │박민수  │       │          │   │
│  └────┴────┴──────────┴────────┴────────┴──────────┘   │
│                                                         │
└─────────────────────────────────────────────────────────┘
```

---

### 2.4. `utils/sms_sender.py` — CoolSMS 연동

#### 2.4.1. 클래스 설계

```python
"""
CoolSMS SMS 발송 모듈
- API 연동 및 인증
- 단건/다건 발송
- 발송 결과 추적
- 속도 제한 관리
"""
from dataclasses import dataclass
from datetime import datetime
from enum import Enum
from typing import Optional


class SendStatus(Enum):
    SUCCESS = "성공"
    FAIL = "실패"


@dataclass
class SendResult:
    """SMS 발송 결과 1건"""
    name: str
    phone: str
    status: SendStatus
    error_msg: Optional[str] = None
    timestamp: datetime = None

    def __post_init__(self):
        if self.timestamp is None:
            self.timestamp = datetime.now()


class SmsSender:
    """CoolSMS SMS 발송 클라이언트"""

    def __init__(self, api_key: str, api_secret: str, sender_phone: str):
        """
        초기화
        - CoolSMS SDK 클라이언트 생성
        - 발신번호 설정

        Args:
            api_key: CoolSMS API Key
            api_secret: CoolSMS API Secret
            sender_phone: 등록된 발신번호
        """
        ...

    def verify_credentials(self) -> bool:
        """
        API 인증 확인 (잔액 조회로 테스트)
        Returns: 인증 성공 여부
        """
        ...

    def get_balance(self) -> dict:
        """
        잔액 조회
        Returns: {"balance": 5000, "point": 0}
        """
        ...

    def send_one(self, to_phone: str, message: str) -> SendResult:
        """
        SMS 단건 발송

        처리 로직:
        1. 전화번호 형식 검증 (01X, 10~11자리)
        2. 메시지 길이 확인 (90바이트 초과 시 LMS 전환 알림)
        3. CoolSMS API 호출
        4. 응답 파싱 → SendResult 생성

        Args:
            to_phone: 수신 번호
            message: 발송 메시지

        Returns:
            SendResult
        """
        ...

    def send_batch(self, targets: list, message: str,
                   delay: float = 0.5,
                   on_progress=None) -> list[SendResult]:
        """
        SMS 다건 발송

        처리 로직:
        1. 대상 목록 순회
        2. 건당 send_one() 호출
        3. delay초 대기 (속도 제한 준수)
        4. 진행 상황 콜백 호출
        5. 실패 시에도 중단하지 않고 계속 진행

        Args:
            targets: SendTarget 목록 [(name, phone), ...]
            message: 발송 메시지 (전원 동일)
            delay: 발송 간격 (초)
            on_progress: 콜백 fn(current, total, result)

        Returns:
            SendResult 목록
        """
        ...

    def _validate_phone(self, phone: str) -> bool:
        """
        전화번호 유효성 검증
        - 숫자만 포함
        - 01X로 시작
        - 10~11자리
        """
        ...

    def _check_message_type(self, message: str) -> str:
        """
        메시지 타입 판별
        - 90바이트 이하 → "SMS"
        - 90바이트 초과 → "LMS" (비용 상이)
        """
        ...
```

#### 2.4.2. CoolSMS API 호출 상세

```
┌─────────────────────────────────────────────────────────┐
│ CoolSMS API v4 — 단건 발송                               │
│                                                         │
│ SDK 사용:                                                │
│   from coolsms_kakao.api import Messages                │
│                                                         │
│   client = Messages(api_key, api_secret)                │
│   response = client.send_one({                          │
│       "to": "01012345678",                              │
│       "from": "01087654321",    # 등록된 발신번호        │
│       "text": "감사 메시지 내용"                          │
│   })                                                    │
│                                                         │
│ 성공 응답:                                               │
│ {                                                       │
│   "groupId": "G4V...",                                  │
│   "messageId": "M4V...",                                │
│   "statusCode": "2000",                                 │
│   "statusMessage": "정상 접수"                           │
│ }                                                       │
│                                                         │
│ 실패 응답 (예시):                                        │
│ {                                                       │
│   "statusCode": "4000",                                 │
│   "statusMessage": "유효하지 않은 전화번호"               │
│ }                                                       │
└─────────────────────────────────────────────────────────┘
```

#### 2.4.3. SMS vs LMS 비용

| 타입 | 바이트 제한 | 건당 비용 | 비고 |
|------|-----------|----------|------|
| SMS | 90바이트 (한글 약 45자) | ~20원 | 기본 |
| LMS | 2,000바이트 (한글 약 1,000자) | ~50원 | 장문 시 자동 전환 |

> 감사 메시지가 45자 이내면 SMS, 초과하면 LMS로 자동 전환. 비용 차이 사전 고지.

---

### 2.5. `step1_match.py` — 매칭 실행 스크립트

```python
"""
STEP 1: 이름 → 구글 연락처 매칭
- 엑셀에서 이름 읽기
- Google People API로 연락처 검색
- 결과를 3개 엑셀 파일로 출력
"""
import argparse

def parse_args():
    """
    CLI 인자 파싱

    --input       : 입력 엑셀 경로 (필수)
    --output-dir  : 출력 폴더 (기본: data/output/)
    --name-column : 이름 컬럼명 (기본: "이름")
    """
    ...

def main():
    """
    메인 실행 흐름:

    1. CLI 인자 파싱
    2. 입력 파일 존재 확인
    3. 출력 폴더 생성 (없으면)
    4. 엑셀에서 이름 목록 읽기
       └→ 읽은 이름 수, 중복 여부 출력
    5. Google 인증
       └→ 실패 시 에러 메시지 + 가이드 안내 후 종료
    6. 이름별 구글 연락처 검색 (진행률 표시)
       ├→ [1/100] 홍길동 → ✅ 1건 매칭
       ├→ [2/100] 김철수 → ⚠️ 3건 동명이인
       └→ [3/100] 이영희 → ❌ 미매칭
    7. 결과 분류 및 엑셀 출력
    8. 요약 출력:
       ├→ ✅ 매칭 완료: N명 → 1_매칭완료.xlsx
       ├→ ⚠️ 동명이인: N명 → 2_동명이인.xlsx (검토 필요)
       └→ ❌ 미매칭: N명 → 3_미매칭.xlsx
    """
    ...
```

#### 2.5.1. 진행률 표시 형식

```
📋 입력: data/input/참석자.xlsx (100명)

🔍 구글 연락처 검색 중...
  [ 1/100] 홍길동         → ✅ 매칭 (010-1234-5678)
  [ 2/100] 김철수         → ⚠️ 동명이인 3건
  [ 3/100] 이영희         → ❌ 미매칭
  [ 4/100] 박민수         → ⚠️ 동명이인 2건
  ...
  [100/100] 최지현        → ✅ 매칭 (010-9999-8888)

━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
📊 매칭 결과 요약
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
  ✅ 매칭 완료:  72명
  ⚠️ 동명이인:  15명 (후보 총 38건)
  ❌ 미매칭:    13명
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

📁 결과 파일:
  ├─ data/output/1_매칭완료.xlsx    (72명)
  ├─ data/output/2_동명이인.xlsx   (15명) ← 검토 후 Y 표시 필요
  └─ data/output/3_미매칭.xlsx     (13명)
```

---

### 2.6. `step3_send.py` — SMS 발송 스크립트

```python
"""
STEP 3: SMS 감사문자 발송
- 매칭 결과 엑셀에서 발송 대상 병합
- 3중 안전장치 (dry-run / test-phone / send)
- 발송 결과 엑셀 출력
"""
import argparse

def parse_args():
    """
    CLI 인자 파싱

    --message    : 발송할 메시지 내용 (필수)
    --send       : 실발송 모드 (없으면 dry-run)
    --test-phone : 테스트 수신번호 (이 번호로만 발송)
    --limit      : 발송 건수 제한
    --input-dir  : 매칭 결과 폴더 (기본: data/output/)
    --delay      : 발송 간격 초 (기본: 0.5)
    """
    ...

def main():
    """
    메인 실행 흐름:

    1. CLI 인자 파싱
    2. 발송 대상 목록 병합 읽기
       └→ 1_매칭완료 + 2_동명이인(Y선택) 병합
    3. 메시지 타입 확인 (SMS/LMS)
    4. 모드 분기:
       ├─ [dry-run] 발송 목록 + 예상 비용 출력 후 종료
       ├─ [test-phone] 지정 번호로만 발송
       └─ [send] 확인 프롬프트 → 'yes' 입력 시 실발송
    5. 발송 실행 (진행률 표시)
    6. 발송 결과 엑셀 출력
    7. 요약 출력
    """
    ...

def display_dry_run(targets, message, cost_per_msg):
    """
    dry-run 모드 출력

    표시 내용:
    - 발송 대상 전체 목록 (이름 → 전화번호)
    - 메시지 내용 미리보기
    - 메시지 타입 (SMS/LMS)
    - 총 대상 수
    - 예상 비용
    """
    ...

def confirm_send(targets, message, cost_per_msg) -> bool:
    """
    실발송 전 최종 확인

    표시 내용:
    - 대상 수, 메시지 내용, 예상 비용
    - "정말 발송하시겠습니까? 'yes' 입력:"
    - 'yes' 외 입력 → 취소

    Returns: 사용자가 'yes' 입력했는지 여부
    """
    ...

def display_progress(current, total, result):
    """
    발송 진행률 표시

    형식: 📤 [████████░░░░] 45/87 | 홍길동 → ✅
    """
    ...
```

#### 2.6.1. 모드별 실행 흐름 상세

```
┌───────────────────────────────────────────────────────────────────┐
│                       step3_send.py 실행                          │
├───────────────────────────────────────────────────────────────────┤
│                                                                   │
│  1. 발송 목록 로드                                                │
│     ├─ 1_매칭완료.xlsx → 전체                                     │
│     └─ 2_동명이인.xlsx → "Y" 선택된 행만                           │
│     ※ 전화번호 중복 제거                                          │
│     ※ 전화번호 형식 검증 (실패 시 경고 후 제외)                     │
│                                                                   │
│  2. 모드 판별                                                     │
│     │                                                             │
│     ├─── --send 없음 & --test-phone 없음                          │
│     │    └→ [DRY-RUN]                                             │
│     │       ├ 발송 목록 전체 출력                                  │
│     │       ├ 메시지 미리보기                                      │
│     │       ├ 예상 비용 계산                                       │
│     │       └ 종료 (발송 안 함)                                    │
│     │                                                             │
│     ├─── --test-phone 010XXXXXXXX                                 │
│     │    └→ [TEST MODE]                                           │
│     │       ├ 모든 수신번호를 test-phone으로 치환                  │
│     │       ├ --limit 있으면 N건만 발송                            │
│     │       ├ CoolSMS API 실제 호출                               │
│     │       └ 결과 출력 (실제 수신 확인 요청)                      │
│     │                                                             │
│     └─── --send                                                   │
│          └→ [LIVE SEND]                                           │
│             ├ 확인 프롬프트 표시                                   │
│             ├ 'yes' 미입력 → 취소                                 │
│             ├ 'yes' 입력 → 실발송 시작                            │
│             ├ 진행률 표시 (프로그레스 바)                           │
│             └ 결과 엑셀 생성                                      │
│                                                                   │
│  3. 결과 출력                                                     │
│     ├ 성공/실패 건수 요약                                         │
│     └ 4_발송결과.xlsx 경로 안내                                    │
└───────────────────────────────────────────────────────────────────┘
```

---

## 3. 에러 처리 설계

### 3.1. 에러 분류 및 대응

| 에러 유형 | 발생 위치 | 에러 메시지 | 대응 |
|-----------|----------|-----------|------|
| 파일 없음 | excel_handler.read_names() | `❌ 파일을 찾을 수 없습니다: {path}` | 프로그램 종료 |
| 컬럼 없음 | excel_handler.read_names() | `❌ '{column}' 컬럼을 찾을 수 없습니다. 사용 가능한 컬럼: {list}` | 프로그램 종료 |
| 빈 엑셀 | excel_handler.read_names() | `❌ 엑셀에서 이름을 찾을 수 없습니다.` | 프로그램 종료 |
| Google 인증 실패 | google_contacts.authenticate() | `❌ Google 인증 실패. credentials/google_oauth.json 파일을 확인하세요.` | 프로그램 종료 + 가이드 안내 |
| Google 토큰 만료 | google_contacts.authenticate() | 자동 갱신 시도 → 실패 시 재인증 요청 | 자동 복구 |
| API 호출 실패 | google_contacts.search_by_name() | `⚠️ [{name}] 검색 실패: {error}` → UNMATCHED 처리 | 계속 진행 (해당 건만 미매칭) |
| API 쿼터 초과 | google_contacts.search_by_name() | `❌ Google API 일일 쿼터 초과. 내일 다시 시도하세요.` | 프로그램 종료 (진행 분까지 엑셀 저장) |
| CoolSMS 인증 실패 | sms_sender.verify_credentials() | `❌ CoolSMS 인증 실패. .env의 API Key를 확인하세요.` | 프로그램 종료 |
| CoolSMS 잔액 부족 | sms_sender.get_balance() | `❌ 잔액 부족 ({balance}원). 최소 {required}원 필요.` | 프로그램 종료 |
| SMS 발송 실패 (건별) | sms_sender.send_one() | SendResult에 실패 기록 | 계속 진행 (결과 엑셀에 기록) |
| 발신번호 미등록 | sms_sender.send_one() | `❌ 발신번호가 등록되지 않았습니다. CoolSMS에서 번호를 등록하세요.` | 프로그램 종료 |

### 3.2. 에러 처리 원칙

```
1. 치명적 에러 (프로그램 종료)
   ├─ 파일/설정 문제 → 즉시 종료 + 명확한 해결 가이드
   └─ API 인증 실패 → 즉시 종료 + 설정 방법 안내

2. 개별 건 에러 (계속 진행)
   ├─ 연락처 검색 실패 → 해당 건만 미매칭 처리
   └─ SMS 발송 실패 → 해당 건만 실패 기록

3. 중간 저장
   └─ API 쿼터 초과 등 중단 시 → 현재까지 결과 엑셀 저장
```

---

## 4. 테스트 명세

### 4.1. `tests/test_google_auth.py`

```python
"""
Phase 1 검증: Google API 인증 테스트

실행: python tests/test_google_auth.py
"""

def test_credentials_file_exists():
    """credentials/google_oauth.json 존재 확인"""
    ...

def test_authenticate():
    """OAuth 인증 수행 및 토큰 저장 확인"""
    ...

def test_contacts_access():
    """연락처 조회 권한 확인 (총 연락처 수 출력)"""
    ...

# 예상 출력:
# ✅ credentials/google_oauth.json 파일 확인
# ✅ Google OAuth 인증 성공
# ✅ People API 접근 권한 확인
# ✅ 내 연락처 총 523건 확인됨
```

### 4.2. `tests/test_read_excel.py`

```python
"""
Phase 2 검증: 엑셀 읽기 테스트

실행: python tests/test_read_excel.py --input data/input/sample_5.xlsx
"""

def test_read_sample():
    """샘플 엑셀 파싱 확인"""
    ...

def test_whitespace_handling():
    """이름 앞뒤 공백 제거 확인"""
    ...

def test_empty_row_skip():
    """빈 행 스킵 확인"""
    ...

def test_duplicate_detection():
    """중복 이름 감지 확인"""
    ...

def test_column_not_found():
    """잘못된 컬럼명 에러 확인"""
    ...

# 테스트 데이터 (sample_5.xlsx):
# | 이름   |
# |--------|
# | 홍길동  |
# |  김철수 |  ← 앞 공백
# | 이영희  |
# |        |  ← 빈 행
# | 박민수  |
# | 최지현  |
```

### 4.3. `tests/test_match.py`

```python
"""
Phase 3 검증: 구글 연락처 매칭 테스트

실행: python tests/test_match.py --names "홍길동,김철수,존재하지않는사람"
"""

def test_single_match():
    """1건 매칭 확인 (본인 이름)"""
    ...

def test_multiple_match():
    """동명이인 확인"""
    ...

def test_no_match():
    """미매칭 확인 (존재하지 않는 이름)"""
    ...

def test_phone_normalization():
    """전화번호 정규화 확인 (+82 → 0, 하이픈 제거 등)"""
    ...

def test_organization_extraction():
    """소속 정보 추출 확인"""
    ...
```

### 4.4. `tests/test_sms.py`

```python
"""
Phase 5 검증: CoolSMS 연동 테스트

실행: python tests/test_sms.py --phone 01012345678
"""

def test_credentials():
    """CoolSMS API 인증 확인"""
    ...

def test_balance():
    """잔액 조회 확인"""
    ...

def test_send_one(phone):
    """단건 테스트 발송 (본인 번호)"""
    ...

def test_message_type():
    """SMS/LMS 구분 확인"""
    ...

# 예상 출력:
# ✅ CoolSMS 인증 성공
# ✅ 잔액: 5,000원
# ✅ 테스트 메시지 발송 성공 → 핸드폰 확인
# ✅ 메시지 타입: SMS (38바이트)
```

---

## 5. Phase별 상세 구현 계획

### Phase 1: 환경 구축 + Google API 세팅

#### 5.1.1. 사전 준비 체크리스트

| # | 항목 | 완료 |
|---|------|------|
| 1 | Python 3.10+ 설치 확인 | ☐ |
| 2 | Google 계정 준비 (연락처가 저장된 계정) | ☐ |
| 3 | Google Cloud Console 접속 가능 확인 | ☐ |
| 4 | CoolSMS 가입 가능 확인 (Phase 5에서 필요) | ☐ |

#### 5.1.2. 작업 순서

```
1. 프로젝트 폴더 생성
   $ mkdir sms-thankyou
   $ cd sms-thankyou
   $ mkdir -p utils tests credentials data/input data/output

2. 가상환경 생성 및 활성화
   $ python -m venv venv
   $ venv\Scripts\activate          # Windows

3. requirements.txt 작성 및 설치
   $ pip install -r requirements.txt

4. config.py 작성

5. .env 파일 작성 (빈 템플릿)

6. .gitignore 작성
   → credentials/, .env, venv/, __pycache__/, data/output/

7. Google Cloud Console 설정 (부록 A 가이드 참조)
   → credentials/google_oauth.json 저장

8. utils/google_contacts.py — 인증 부분만 구현
   → GoogleContactsClient.__init__()
   → GoogleContactsClient.authenticate()
   → GoogleContactsClient.get_total_contacts_count()

9. tests/test_google_auth.py 작성 및 실행
   → 브라우저 인증 수행
   → 토큰 저장 확인
```

#### 5.1.3. 완료 기준

- [x] `python tests/test_google_auth.py` 실행 시 연락처 수 출력됨
- [x] `credentials/token.json` 자동 생성됨
- [x] 2회차 실행 시 브라우저 인증 없이 토큰으로 접근

---

### Phase 2: 엑셀 읽기 모듈

#### 5.2.1. 작업 순서

```
1. 테스트용 sample_5.xlsx 수동 생성
   → data/input/sample_5.xlsx
   → 정상 이름 3개 + 공백 이름 1개 + 빈 행 1개

2. utils/excel_handler.py — 읽기 함수 구현
   → read_names()

3. tests/test_read_excel.py 작성 및 실행
```

#### 5.2.2. 엣지 케이스 처리

| 입력 | 처리 |
|------|------|
| `" 홍길동 "` | `.strip()` → `"홍길동"` |
| `""` (빈 문자열) | 스킵 |
| `None` | 스킵 |
| `"홍길동"` 2건 중복 | 경고 출력, 둘 다 유지 (검색도 2회) |
| 엑셀에 "이름" 컬럼 없음 | ValueError + 사용 가능한 컬럼 목록 제시 |
| 엑셀 파일이 .xls (구형) | 에러 + ".xlsx로 변환 후 다시 시도" 안내 |

#### 5.2.3. 완료 기준

- [x] sample_5.xlsx에서 이름 정상 추출
- [x] 공백, 빈 행 처리 정상
- [x] 잘못된 컬럼명 시 명확한 에러 메시지

---

### Phase 3: 구글 연락처 매칭 모듈

#### 5.3.1. 작업 순서

```
1. utils/google_contacts.py — 검색 함수 구현
   → search_by_name()
   → _extract_contact_info()
   → _normalize_phone()
   → batch_search()

2. tests/test_match.py 작성 및 실행
   → 본인 이름으로 테스트 (MATCHED 확인)
   → 흔한 이름으로 테스트 (MULTIPLE 확인)
   → 없는 이름으로 테스트 (UNMATCHED 확인)
```

#### 5.3.2. 전화번호 정규화 규칙

```
입력                    →  출력
──────────────────────────────────
"+82 10-1234-5678"     →  "01012345678"
"+8210-1234-5678"      →  "01012345678"
"82-10-1234-5678"      →  "01012345678"
"010-1234-5678"        →  "01012345678"
"010 1234 5678"        →  "01012345678"
"01012345678"          →  "01012345678"
"(010) 1234-5678"      →  "01012345678"

규칙:
1. 모든 비숫자 문자 제거
2. "82"로 시작하면 "82" → "0"으로 치환
3. "0"으로 시작하지 않으면 "0" 접두어 추가
4. 결과가 10~11자리인지 검증
```

#### 5.3.3. 완료 기준

- [x] 본인 이름 검색 → 정확한 전화번호 반환
- [x] 동명이인 케이스 → 후보 목록 정상 반환
- [x] 없는 이름 → UNMATCHED 정상 분류
- [x] 전화번호 정규화 정상 동작

---

### Phase 4: 매칭 결과 엑셀 출력

#### 5.4.1. 작업 순서

```
1. utils/excel_handler.py — 쓰기 함수 구현
   → write_matched()
   → write_multiple()
   → write_unmatched()
   → _apply_header_style()
   → _auto_adjust_column_width()

2. step1_match.py 통합 구현
   → parse_args()
   → main()

3. sample_5.xlsx로 전체 파이프라인 테스트
   → 3개 엑셀 파일 생성 확인
   → 엑셀 열어서 서식 확인
```

#### 5.4.2. 엑셀 컬럼 너비 기준

| 컬럼 | 최소 너비 | 자동 조정 |
|------|----------|----------|
| 이름 | 10 | 최대 데이터 길이 + 2 |
| 전화번호 | 15 | 고정 |
| 구글연락처_이름 | 15 | 최대 데이터 길이 + 2 |
| 소속/메모 | 20 | 최대 데이터 길이 + 2 |
| 선택(Y/N) | 12 | 고정 |
| 비고 | 15 | 최대 데이터 길이 + 2 |

#### 5.4.3. 완료 기준

- [x] 3개 엑셀 파일 정상 생성
- [x] 헤더 서식 (파란 배경, 흰 글씨) 적용
- [x] 컬럼 너비 자동 조정
- [x] 동명이인 엑셀의 "선택(Y/N)" 컬럼 노란 배경
- [x] step1_match.py 진행률 및 요약 출력

---

### Phase 5: CoolSMS 연동 (안전모드)

#### 5.5.1. 사전 준비 체크리스트

| # | 항목 | 완료 |
|---|------|------|
| 1 | CoolSMS 회원가입 완료 | ☐ |
| 2 | API Key / Secret 발급 | ☐ |
| 3 | 발신번호 등록 및 인증 | ☐ |
| 4 | 테스트 금액 충전 (최소 1,000원) | ☐ |
| 5 | .env에 키 저장 | ☐ |

#### 5.5.2. 작업 순서

```
1. CoolSMS 계정 설정 (부록 B 가이드 참조)

2. .env 파일에 API 키 입력
   COOLSMS_API_KEY=...
   COOLSMS_API_SECRET=...
   COOLSMS_SENDER_PHONE=010...

3. utils/sms_sender.py 구현
   → SmsSender.__init__()
   → verify_credentials()
   → get_balance()
   → send_one()
   → send_batch()
   → _validate_phone()
   → _check_message_type()

4. tests/test_sms.py 작성 및 실행
   → 인증 테스트
   → 잔액 조회 테스트
   → 본인 번호로 1건 발송 테스트

5. utils/excel_handler.py — 발송 관련 함수 추가
   → read_send_list()
   → write_send_report()

6. step3_send.py 구현
   → parse_args()
   → display_dry_run()
   → confirm_send()
   → display_progress()
   → main()

7. 안전장치 테스트
   → dry-run 모드 실행 확인
   → test-phone 모드로 본인 번호 발송 확인
   → send 모드 확인 프롬프트 동작 확인
```

#### 5.5.3. 안전장치 테스트 시나리오

| # | 시나리오 | 실행 명령 | 기대 결과 |
|---|---------|----------|----------|
| 1 | 옵션 없이 실행 | `python step3_send.py --message "테스트"` | dry-run 출력, 발송 안 됨 |
| 2 | test-phone | `python step3_send.py --message "테스트" --test-phone 010...` | 본인 폰에 1건 수신 |
| 3 | test-phone + limit | `...--test-phone 010... --limit 3` | 본인 폰에 3건 수신 |
| 4 | send + 취소 | `...--send` → 프롬프트에서 'no' 입력 | 발송 안 됨 |
| 5 | send + 확인 | `...--send` → 프롬프트에서 'yes' 입력 | 실발송 수행 |
| 6 | send + test-phone 동시 | `...--send --test-phone 010...` | test-phone 우선 (안전) |

#### 5.5.4. 완료 기준

- [x] CoolSMS API 인증 성공
- [x] 본인 번호로 SMS 수신 확인
- [x] dry-run 모드 정상 동작 (발송 없음)
- [x] test-phone 모드 정상 동작
- [x] send 모드 확인 프롬프트 정상 동작
- [x] 발송 결과 엑셀 정상 생성

---

### Phase 6: 전체 통합 테스트 + 실발송

#### 5.6.1. 통합 테스트 절차

```
┌─────────────────────────────────────────────────────────┐
│ 통합 테스트 체크리스트                                     │
├─────────────────────────────────────────────────────────┤
│                                                         │
│ □ 1. 실제 참석자 엑셀을 data/input/에 복사               │
│                                                         │
│ □ 2. step1_match.py 실행                                │
│   → 에러 없이 완료되는지 확인                             │
│   → 매칭/동명이인/미매칭 비율이 합리적인지 확인            │
│                                                         │
│ □ 3. 1_매칭완료.xlsx 검토                                │
│   → 이름과 전화번호가 올바르게 매칭되었는지 확인           │
│   → 최소 10명 이상 수동 대조                              │
│                                                         │
│ □ 4. 2_동명이인.xlsx 검토 및 선택                         │
│   → 소속/메모를 참고하여 올바른 사람 "Y" 표시             │
│   → 확신이 없는 건은 선택하지 않음 (발송 제외)            │
│                                                         │
│ □ 5. 3_미매칭.xlsx 확인                                  │
│   → 별도 채널(직접 연락 등)로 처리 계획 수립              │
│                                                         │
│ □ 6. dry-run 실행                                       │
│   → 최종 발송 대상 수 확인                               │
│   → 예상 비용 확인                                       │
│                                                         │
│ □ 7. test-phone으로 메시지 수신 확인                      │
│   → 메시지 내용, 길이, 줄바꿈 등 확인                     │
│   → 발신번호 표시 확인                                    │
│                                                         │
│ □ 8. 최종 실발송                                         │
│   → --send 모드로 실행                                   │
│   → 확인 프롬프트에서 대상 수/비용 재확인                 │
│   → 'yes' 입력으로 발송 시작                              │
│                                                         │
│ □ 9. 발송 결과 확인                                      │
│   → 4_발송결과.xlsx 확인                                 │
│   → 실패 건이 있으면 사유 확인 후 재발송 여부 판단         │
│                                                         │
└─────────────────────────────────────────────────────────┘
```

#### 5.6.2. 실발송 전 최종 점검

```
⚠️ 실발송 전 반드시 확인할 사항:

1. 메시지 내용 최종 확인
   → 오탈자, 이름, 행사명 등 재확인
   → test-phone으로 수신한 메시지 한번 더 읽어보기

2. 발송 시간대 확인
   → 너무 이른 아침이나 늦은 밤은 피하기
   → 권장: 오전 10시 ~ 오후 6시

3. 잔액 확인
   → CoolSMS 잔액이 예상 비용 이상인지 확인

4. 네트워크 상태 확인
   → 안정적인 인터넷 연결 확인
   → 중간에 끊기면 일부만 발송될 수 있음
```

---

## 6. 프로젝트 파일 생성 순서 총정리

```
Phase 1:
  ├─ sms-thankyou/                      (폴더 구조 전체)
  ├─ requirements.txt
  ├─ .env                               (빈 템플릿)
  ├─ .gitignore
  ├─ config.py
  ├─ utils/__init__.py
  ├─ utils/google_contacts.py           (인증 부분만)
  └─ tests/test_google_auth.py

Phase 2:
  ├─ data/input/sample_5.xlsx           (테스트 데이터)
  ├─ utils/excel_handler.py             (read_names만)
  └─ tests/test_read_excel.py

Phase 3:
  ├─ utils/google_contacts.py           (검색 함수 추가)
  └─ tests/test_match.py

Phase 4:
  ├─ utils/excel_handler.py             (write 함수 추가)
  └─ step1_match.py                     (통합)

Phase 5:
  ├─ utils/sms_sender.py
  ├─ utils/excel_handler.py             (발송 관련 함수 추가)
  ├─ step3_send.py
  └─ tests/test_sms.py

Phase 6:
  └─ (신규 파일 없음, 실데이터로 통합 테스트)
```

---

## 7. 의존성 패키지 상세

### 7.1. `requirements.txt`

```
# Google API
google-api-python-client>=2.100.0
google-auth-oauthlib>=1.1.0
google-auth-httplib2>=0.2.0

# Excel
openpyxl>=3.1.0

# SMS
coolsms-python-sdk>=2.0.0

# 환경변수
python-dotenv>=1.0.0
```

### 7.2. 패키지 역할 상세

| 패키지 | 역할 | 사용 위치 |
|--------|------|----------|
| `google-api-python-client` | Google API 호출 (People API) | google_contacts.py |
| `google-auth-oauthlib` | OAuth 2.0 인증 플로우 | google_contacts.py |
| `google-auth-httplib2` | HTTP 전송 계층 | google_contacts.py |
| `openpyxl` | .xlsx 읽기/쓰기/서식 | excel_handler.py |
| `coolsms-python-sdk` | CoolSMS REST API 호출 | sms_sender.py |
| `python-dotenv` | .env 파일 로드 | config.py |

---

## 8. 보안 고려사항

### 8.1. 민감 정보 관리

| 파일 | 내용 | 보호 방법 |
|------|------|----------|
| `credentials/google_oauth.json` | Google OAuth 클라이언트 키 | .gitignore 등록 |
| `credentials/token.json` | Google 접근 토큰 | .gitignore 등록, 자동 생성 |
| `.env` | CoolSMS API 키, 발신번호 | .gitignore 등록 |
| `data/output/*.xlsx` | 개인 전화번호 포함 | .gitignore 등록, 사용 후 삭제 권장 |

### 8.2. `.gitignore`

```
# 인증/키
credentials/
.env

# 출력 데이터 (개인정보)
data/output/

# Python
venv/
__pycache__/
*.pyc
```

### 8.3. 개인정보 처리 유의

```
⚠️ 이 프로젝트는 개인 전화번호를 다룹니다.

- 결과 엑셀 파일은 사용 후 삭제를 권장합니다.
- 엑셀 파일을 타인과 공유하지 마세요.
- Git에 커밋하지 않도록 .gitignore를 반드시 유지하세요.
```
