# 행사 참석자 감사문자 자동발송 시스템 — 개발 계획서

> 작성일: 2026-02-19
> 버전: v1.0

---

## 1. 프로젝트 개요

### 1.1. 목적

행사에 참석한 사람들에게 감사 SMS를 발송하기 위해, **엑셀에 저장된 이름 목록**을 기반으로 **구글 연락처에서 전화번호를 자동 조회**하고, **CoolSMS API를 통해 감사문자를 일괄 발송**하는 CLI 도구를 개발한다.

### 1.2. 배경

- 행사 참석자의 이름은 알고 있으나, 전화번호를 일일이 찾기 어려움
- 구글 연락처에 대부분의 전화번호가 저장되어 있음
- 수작업으로 100명 이상의 번호를 찾아 문자를 보내는 것은 비효율적

### 1.3. 핵심 요구사항

| 구분 | 내용 |
|------|------|
| 입력 | 엑셀 파일 (이름 목록) |
| 전화번호 조회 | Google People API (구글 연락처) |
| 동명이인 처리 | 중간 엑셀 출력 → 사용자가 직접 선택 |
| 미매칭 처리 | 별도 엑셀 파일로 추출 |
| SMS 발송 | CoolSMS API |
| 메시지 형태 | 전체 동일 메시지 |
| 대상 규모 | 약 100명 |
| UI 방식 | CLI + Excel 입출력 |

---

## 2. 시스템 아키텍처

### 2.1. 전체 흐름도

```
━━━ STEP 1: 매칭 (step1_match.py) ━━━━━━━━━━━━━━━━━━━━━━

  참석자.xlsx ──→ Google People API 조회 ──→ 3개 엑셀 출력
                                               │
                            ┌──────────────────┼──────────────────┐
                            │                  │                  │
                     1_매칭완료.xlsx     2_동명이인.xlsx      3_미매칭.xlsx
                     (이름+번호 확정)   (후보 목록 포함)    (연락처 없음)

━━━ STEP 2: 사용자 검토 (수동) ━━━━━━━━━━━━━━━━━━━━━━━━━━

  사용자가 2_동명이인.xlsx를 열어서
  → 올바른 연락처에 "Y" 표시 후 저장

━━━ STEP 3: SMS 발송 (step3_send.py) ━━━━━━━━━━━━━━━━━━━━

  1_매칭완료.xlsx + 2_동명이인.xlsx(선택분) 병합
  → CoolSMS API로 발송
  → 4_발송결과.xlsx 출력 (성공/실패 표시)
```

### 2.2. 구성 요소

| 구성 요소 | 역할 | 기술 |
|-----------|------|------|
| 엑셀 파서 | 입력 엑셀에서 이름 추출, 결과 엑셀 생성 | openpyxl |
| 연락처 매칭 엔진 | 구글 연락처에서 이름 검색 및 분류 | Google People API |
| SMS 발송 엔진 | 문자 메시지 발송 및 결과 추적 | CoolSMS Python SDK |
| 설정 관리 | API 키, 경로 등 환경 설정 | python-dotenv |

---

## 3. 프로젝트 구조

```
sms-thankyou/
├── step1_match.py              # STEP 1: 이름 → 구글 연락처 매칭
├── step3_send.py               # STEP 3: SMS 발송
├── config.py                   # 공통 설정 (경로, API 설정)
├── utils/
│   ├── excel_handler.py        # 엑셀 읽기/쓰기 유틸리티
│   ├── google_contacts.py      # Google People API 연동
│   └── sms_sender.py           # CoolSMS 연동
├── tests/
│   ├── test_google_auth.py     # Google API 인증 테스트
│   ├── test_read_excel.py      # 엑셀 파싱 테스트
│   └── test_match.py           # 연락처 매칭 테스트
├── credentials/
│   └── google_oauth.json       # Google OAuth 클라이언트 (gitignore 대상)
├── data/
│   ├── input/                  # 입력 엑셀 저장소
│   │   └── (참석자.xlsx)
│   └── output/                 # 결과 엑셀 저장소
│       ├── (1_매칭완료.xlsx)
│       ├── (2_동명이인.xlsx)
│       ├── (3_미매칭.xlsx)
│       └── (4_발송결과.xlsx)
├── requirements.txt            # Python 의존성
├── .env                        # CoolSMS API 키 등 환경변수
├── .gitignore                  # credentials/, .env 등 제외
└── README.md                   # 사용 가이드
```

---

## 4. 엑셀 파일 설계

### 4.1. 입력: `참석자.xlsx`

| 컬럼 | 설명 | 필수 |
|-------|------|------|
| 이름 | 참석자 성명 | O |

### 4.2. 출력 1: `1_매칭완료.xlsx`

| 컬럼 | 설명 |
|-------|------|
| 이름 | 입력 엑셀의 원본 이름 |
| 전화번호 | 구글 연락처에서 조회된 번호 |
| 구글연락처_이름 | 구글에 저장된 이름 (대조용) |
| 비고 | "1건 매칭" 등 상태 표시 |

### 4.3. 출력 2: `2_동명이인.xlsx`

| 컬럼 | 설명 |
|-------|------|
| 이름 | 입력 엑셀의 원본 이름 |
| 후보번호 | 후보 순번 (1, 2, 3...) |
| 전화번호 | 후보 전화번호 |
| 구글연락처_이름 | 구글에 저장된 이름 |
| 소속/메모 | 구글 연락처의 조직/메모 정보 (구분 참고용) |
| 선택(Y/N) | 사용자가 "Y" 입력하여 선택 |

### 4.4. 출력 3: `3_미매칭.xlsx`

| 컬럼 | 설명 |
|-------|------|
| 이름 | 입력 엑셀의 원본 이름 |
| 상태 | "구글 연락처에 없음" |

### 4.5. 출력 4: `4_발송결과.xlsx`

| 컬럼 | 설명 |
|-------|------|
| 이름 | 수신자 이름 |
| 전화번호 | 수신 전화번호 |
| 발송상태 | 성공 / 실패 |
| 실패사유 | 실패 시 에러 메시지 |
| 발송시간 | YYYY-MM-DD HH:MM:SS |

---

## 5. 기술 스택

| 구분 | 기술 | 버전 | 용도 |
|------|------|------|------|
| 언어 | Python | 3.10+ | 전체 |
| Google API | google-api-python-client | latest | People API 호출 |
| Google 인증 | google-auth-oauthlib | latest | OAuth 2.0 인증 |
| 엑셀 처리 | openpyxl | latest | xlsx 읽기/쓰기 |
| SMS 발송 | coolsms-python-sdk | latest | CoolSMS API 연동 |
| 환경변수 | python-dotenv | latest | .env 파일 로드 |

---

## 6. 외부 서비스 설정

### 6.1. Google People API

| 항목 | 내용 |
|------|------|
| 서비스 | Google Cloud Console |
| API | People API (contacts.readonly 스코프) |
| 인증 방식 | OAuth 2.0 (데스크톱 애플리케이션) |
| 비용 | 무료 (일일 쿼터 내) |
| 설정 파일 | `credentials/google_oauth.json` |

**설정 절차:**

1. [Google Cloud Console](https://console.cloud.google.com/) 접속 → 새 프로젝트 생성
2. API 및 서비스 → 라이브러리 → "People API" 검색 → 활성화
3. API 및 서비스 → 사용자 인증 정보 → OAuth 2.0 클라이언트 ID 생성
   - 애플리케이션 유형: "데스크톱 앱"
4. JSON 다운로드 → `credentials/google_oauth.json`으로 저장
5. OAuth 동의 화면 설정
   - 사용자 유형: "외부"
   - 테스트 사용자에 본인 구글 계정 추가
6. 최초 실행 시 브라우저 인증 → 토큰 자동 저장 (이후 자동 갱신)

### 6.2. CoolSMS

| 항목 | 내용 |
|------|------|
| 서비스 | [CoolSMS](https://coolsms.co.kr/) |
| API 타입 | REST API v4 |
| 인증 방식 | API Key + API Secret |
| 비용 | SMS 약 20원/건 (100건 ≈ 2,000원) |
| 발신번호 | 사전 등록 필요 (본인 인증) |

**설정 절차:**

1. CoolSMS 회원가입
2. 개발자 콘솔 → API Key / Secret 발급
3. 발신번호 등록 (본인 명의 휴대폰 번호)
4. `.env` 파일에 키 저장

### 6.3. 환경변수 (`.env`)

```bash
# CoolSMS
COOLSMS_API_KEY=<your-api-key>
COOLSMS_API_SECRET=<your-api-secret>
COOLSMS_SENDER_PHONE=010XXXXXXXX    # 등록된 발신번호

# Google
GOOGLE_CREDENTIALS_PATH=credentials/google_oauth.json
```

---

## 7. CLI 명령어 설계

### 7.1. STEP 1 — 매칭 (`step1_match.py`)

```bash
# 기본 실행
python step1_match.py --input data/input/참석자.xlsx

# 출력 경로 지정
python step1_match.py --input data/input/참석자.xlsx --output-dir data/output/
```

| 옵션 | 설명 | 기본값 |
|------|------|--------|
| `--input` | 입력 엑셀 경로 | (필수) |
| `--output-dir` | 출력 폴더 경로 | `data/output/` |
| `--name-column` | 이름 컬럼명 | `이름` |

### 7.2. STEP 3 — SMS 발송 (`step3_send.py`)

```bash
# dry-run (기본값, 발송하지 않고 목록만 확인)
python step3_send.py --message "감사합니다"

# 본인 번호로 테스트 발송 (1건)
python step3_send.py --message "감사합니다" --test-phone 01012345678

# 본인 번호로 N건 테스트 (원래 수신자 대신 본인에게)
python step3_send.py --message "감사합니다" --test-phone 01012345678 --limit 3

# 실발송 (확인 프롬프트 표시)
python step3_send.py --message "감사합니다" --send
```

| 옵션 | 설명 | 기본값 |
|------|------|--------|
| `--message` | 발송할 메시지 내용 | (필수) |
| `--dry-run` | 발송 없이 목록만 출력 | 기본 동작 |
| `--test-phone` | 테스트 수신 번호 (해당 번호로만 발송) | - |
| `--limit` | 테스트 발송 건수 제한 | 전체 |
| `--send` | 실발송 모드 (확인 프롬프트 포함) | - |
| `--input-dir` | 매칭 결과 엑셀 폴더 | `data/output/` |
| `--delay` | 발송 간격 (초) | `0.5` |

---

## 8. 안전장치 설계

SMS는 발송 후 취소가 불가능하므로 **3중 안전장치**를 적용한다.

### 8.1. 안전장치 구조

```
┌─────────────────────────────────────────────────────────┐
│                                                         │
│  Level 1: --dry-run (기본 동작)                          │
│  ─────────────────────────────                           │
│  실제 발송 없이 발송 예정 목록과 예상 비용만 출력            │
│  --send 플래그 없이 실행하면 항상 이 모드                   │
│                                                         │
├─────────────────────────────────────────────────────────┤
│                                                         │
│  Level 2: --test-phone (테스트 모드)                      │
│  ─────────────────────────────                           │
│  모든 SMS를 지정한 1개 번호(본인)로만 발송                  │
│  실제 메시지 내용과 수신 상태를 확인 가능                    │
│  --limit과 조합하여 발송 건수도 제한 가능                   │
│                                                         │
├─────────────────────────────────────────────────────────┤
│                                                         │
│  Level 3: --send (실발송 모드)                            │
│  ─────────────────────────────                           │
│  최종 확인 프롬프트를 표시하고 'yes' 입력 시에만 발송        │
│  발송 대상 수, 메시지 내용, 예상 비용을 재확인               │
│                                                         │
└─────────────────────────────────────────────────────────┘
```

### 8.2. 실발송 확인 프롬프트 예시

```
⚠️  SMS 실발송 확인
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
  대상:    87명
  메시지:  "행사에 참석해 주셔서 진심으로 감사드립니다. - 홍길동"
  예상비용: 약 1,740원
  발송간격: 0.5초 (총 약 44초 소요)
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

정말 발송하시겠습니까? 계속하려면 'yes'를 입력하세요:
```

---

## 9. 개발 단계 (Phase별 상세)

### Phase 1: 환경 구축 + Google API 세팅

**목표**: 프로젝트 골격 생성, Google People API 연결 확인

**작업 내용**:
- 프로젝트 폴더 구조 생성
- `requirements.txt` 작성 및 패키지 설치
- Google Cloud Console에서 프로젝트 생성 및 People API 활성화
- OAuth 2.0 클라이언트 ID 발급 및 JSON 다운로드
- OAuth 인증 플로우 구현 (`utils/google_contacts.py` 기초)

**검증 방법**:
```bash
$ python tests/test_google_auth.py

✅ Google OAuth 인증 성공
✅ People API 접근 권한 확인
✅ 내 연락처 총 523건 확인됨
```

**완료 기준**: 구글 연락처 목록을 API로 조회할 수 있음

---

### Phase 2: 엑셀 읽기 모듈

**목표**: 입력 엑셀에서 이름 목록을 정확히 추출

**작업 내용**:
- `utils/excel_handler.py` 구현
  - 엑셀 파일 읽기 (이름 컬럼 지정 가능)
  - 이름 전처리 (공백 제거, 빈 행 스킵)
  - 중복 이름 감지 및 알림
- 테스트용 샘플 엑셀 생성

**검증 방법**:
```bash
$ python tests/test_read_excel.py --input data/input/sample_5.xlsx

읽어온 이름 목록:
  1. 홍길동
  2. 김철수
  3. 이영희
  4. 박민수
  5. 최지현
✅ 총 5명 추출 완료
⚠️ 중복 이름: 없음
```

**완료 기준**: 엑셀에서 이름 목록 정상 추출, 전처리 동작 확인

---

### Phase 3: 구글 연락처 매칭 모듈

**목표**: 이름으로 구글 연락처 검색 후 3가지 분류 (매칭/동명이인/미매칭)

**작업 내용**:
- `utils/google_contacts.py` 매칭 로직 구현
  - People API `searchContacts` 또는 `listConnections` 활용
  - 이름 매칭 (정확 일치 + 유사 매칭 고려)
  - 결과 분류: 1건 매칭 / 다건 매칭 / 미매칭
  - 전화번호, 소속(organization), 메모(biographyNotes) 추출

**검증 방법**:
```bash
$ python tests/test_match.py --names "본인이름,지인이름,존재하지않는사람"

[본인이름]         → ✅ 매칭 1건: 010-XXXX-XXXX
[지인이름]         → ⚠️ 동명이인 3건 발견
  ├─ 010-1111-2222 (지인이름 - A회사)
  ├─ 010-3333-4444 (지인이름 - B대학)
  └─ 010-5555-6666 (지인이름)
[존재하지않는사람] → ❌ 미매칭

✅ 매칭: 1명 | ⚠️ 동명이인: 1명 | ❌ 미매칭: 1명
```

**완료 기준**: 이름 검색 및 3가지 분류가 정상 동작

---

### Phase 4: 매칭 결과 엑셀 출력

**목표**: 매칭 결과를 3개 엑셀 파일로 정상 출력

**작업 내용**:
- `step1_match.py` 통합 구현
  - Phase 2 (엑셀 읽기) + Phase 3 (매칭) 결합
  - 3개 결과 엑셀 생성 (매칭완료, 동명이인, 미매칭)
  - 엑셀 서식 적용 (헤더 강조, 컬럼 너비 자동 조정)
  - 동명이인 엑셀에 "선택(Y/N)" 컬럼 포함
- `utils/excel_handler.py`에 쓰기 함수 추가

**검증 방법**:
```bash
$ python step1_match.py --input data/input/sample_5.xlsx

📁 결과 파일 생성 완료:
  ├─ data/output/1_매칭완료.xlsx    (3명)
  ├─ data/output/2_동명이인.xlsx   (1명, 후보 3건)
  └─ data/output/3_미매칭.xlsx     (1명)
```

그 후 엑셀 파일을 직접 열어 내용 및 서식 확인

**완료 기준**: 3개 엑셀 파일이 올바른 데이터와 서식으로 생성됨

---

### Phase 5: CoolSMS 연동 (안전모드)

**목표**: SMS 발송 기능 구현, 안전장치 적용, 본인 번호로 테스트

**작업 내용**:
- CoolSMS 회원가입 및 API Key 발급
- 발신번호 등록
- `utils/sms_sender.py` 구현
  - CoolSMS SDK 연동
  - 단건/다건 발송 함수
  - 발송 결과 수집 (성공/실패/에러 메시지)
- `step3_send.py` 구현
  - 3중 안전장치 (dry-run / test-phone / send)
  - 매칭 결과 엑셀 병합 로직
  - 발송 결과 엑셀 생성
  - 진행률 표시 (프로그레스 바)

**검증 방법**:
```bash
# 5-1. dry-run 확인 (발송 안 함)
$ python step3_send.py --message "감사합니다"

📋 발송 예정 목록:
  1. 홍길동 → 010-1234-5678
  2. 이영희 → 010-9876-5432
  ...
총 4명 | 예상 비용: 약 80원
⚠️ dry-run 모드: 실제 발송되지 않았습니다.

# 5-2. 본인 번호로 1건 테스트 발송
$ python step3_send.py --message "감사합니다" --test-phone 010XXXXXXXX

📱 테스트 발송: 010-XXXX-XXXX로 1건 발송
✅ 발송 성공 → 본인 핸드폰에서 메시지 확인

# 5-3. 본인 번호로 다건 테스트
$ python step3_send.py --message "감사합니다" --test-phone 010XXXXXXXX --limit 3

📱 테스트 발송: 010-XXXX-XXXX로 3건 발송 (원래 수신자 대신)
✅ 3건 발송 성공
```

**완료 기준**: 본인 번호로 SMS 수신 확인, 안전장치 3단계 모두 정상 동작

---

### Phase 6: 전체 통합 테스트 + 실발송

**목표**: 실제 참석자 데이터로 전 과정 실행 및 감사문자 발송

**실행 순서**:

```bash
# 6-1. 실제 엑셀로 매칭 실행
$ python step1_match.py --input data/input/참석자.xlsx

# 6-2. 사용자 검토 (수동)
#   → 1_매칭완료.xlsx: 이름-번호 정확한지 확인
#   → 2_동명이인.xlsx: 올바른 사람에 "Y" 표시
#   → 3_미매칭.xlsx: 별도 처리 대상 확인

# 6-3. dry-run으로 최종 발송 목록 확인
$ python step3_send.py --message "행사에 참석해 주셔서..." --dry-run

# 6-4. 본인 번호로 메시지 수신 확인
$ python step3_send.py --message "행사에 참석해 주셔서..." --test-phone 010XXXXXXXX

# 6-5. 실발송
$ python step3_send.py --message "행사에 참석해 주셔서..." --send

⚠️  SMS 실발송 확인
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
  대상:    87명
  메시지:  "행사에 참석해 주셔서..."
  예상비용: 약 1,740원
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
정말 발송하시겠습니까? 계속하려면 'yes'를 입력하세요: yes

📤 발송 중... [████████████████████] 87/87
✅ 성공: 85건 | ❌ 실패: 2건
📁 결과: data/output/4_발송결과.xlsx
```

**완료 기준**: 전체 파이프라인 정상 동작, 감사문자 발송 완료

---

## 10. 비용 요약

| 항목 | 비용 | 비고 |
|------|------|------|
| Google Cloud (People API) | 무료 | 일일 쿼터 내 사용 |
| CoolSMS SMS 발송 | 약 20원/건 | 100건 ≈ 2,000원 |
| CoolSMS 테스트 발송 | 약 20원/건 | 테스트 5~10건 ≈ 200원 |
| **합계** | **약 2,200원** | |

---

## 11. 리스크 및 대응 방안

| 리스크 | 영향도 | 대응 방안 |
|--------|--------|----------|
| Google API 인증 실패 | 높음 | 단계별 가이드 제공, OAuth 동의 화면 설정 확인 |
| 동명이인 과다 발생 | 중간 | 구글 연락처의 소속/메모 정보를 함께 표시하여 구분 지원 |
| 구글 연락처에 미등록자 많음 | 중간 | 미매칭 엑셀로 추출하여 수동 처리 가능하도록 함 |
| CoolSMS 발송 실패 (번호 오류 등) | 낮음 | 실패 건 별도 기록, 재발송 가능하도록 결과 엑셀 활용 |
| SMS 오발송 | 높음 | 3중 안전장치 (dry-run → test-phone → send 확인 프롬프트) |
| Google API 일일 쿼터 초과 | 낮음 | 100명 수준에서는 초과 가능성 거의 없음 |

---

## 12. 의존성 패키지 (`requirements.txt`)

```
google-api-python-client
google-auth-oauthlib
google-auth-httplib2
openpyxl
coolsms-python-sdk
python-dotenv
```

---

## 부록 A. Google Cloud Console 설정 가이드

### A.1. 프로젝트 생성

1. https://console.cloud.google.com/ 접속
2. 상단 프로젝트 선택 → "새 프로젝트" 클릭
3. 프로젝트 이름: `sms-thankyou` (자유) → 만들기

### A.2. People API 활성화

1. 좌측 메뉴 → API 및 서비스 → 라이브러리
2. "People API" 검색 → 클릭 → "사용" 버튼 클릭

### A.3. OAuth 동의 화면 설정

1. API 및 서비스 → OAuth 동의 화면
2. User Type: "외부" 선택 → 만들기
3. 앱 이름: `sms-thankyou`
4. 사용자 지원 이메일: 본인 이메일
5. 개발자 연락처: 본인 이메일
6. 범위(Scopes): 추가 불필요 (코드에서 지정)
7. 테스트 사용자: 본인 구글 계정 이메일 추가
8. 저장

### A.4. OAuth 클라이언트 ID 생성

1. API 및 서비스 → 사용자 인증 정보
2. "+ 사용자 인증 정보 만들기" → "OAuth 클라이언트 ID"
3. 애플리케이션 유형: "데스크톱 앱"
4. 이름: `sms-thankyou-client`
5. 만들기 → JSON 다운로드
6. 다운로드한 파일을 `credentials/google_oauth.json`으로 저장

### A.5. 최초 인증 실행

```bash
$ python tests/test_google_auth.py
# → 브라우저가 열리며 구글 계정 로그인/권한 승인
# → 승인 완료 시 토큰이 자동 저장됨 (이후 재인증 불필요)
```

---

## 부록 B. CoolSMS 설정 가이드

### B.1. 회원가입 및 API Key 발급

1. https://coolsms.co.kr/ 회원가입
2. 로그인 → 개발자 콘솔(또는 대시보드)
3. API Key 관리 → 새 API Key 생성
4. API Key와 API Secret을 `.env`에 저장

### B.2. 발신번호 등록

1. 대시보드 → 발신번호 관리
2. 본인 명의 휴대폰 번호 등록
3. 인증번호 수신 → 인증 완료

> **주의**: 발신번호 미등록 시 SMS 발송이 거부됩니다.
