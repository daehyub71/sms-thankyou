# SMS 감사문자 자동발송 시스템

행사 참석자 명단(엑셀)에서 이름을 읽어 Google 연락처와 매칭한 뒤, CoolSMS API로 감사 문자를 일괄 발송하는 CLI 도구입니다.

[English](README.md)

## 주요 기능

- **Google 연락처 자동 매칭** — 이름으로 연락처를 검색하여 전화번호를 자동 추출
- **동명이인 처리** — 후보 목록을 엑셀로 출력, 사용자가 직접 선택
- **SMS/LMS 자동 판별** — 메시지 길이(90바이트 기준)에 따라 자동 전환
- **3단계 안전 발송** — dry-run → 테스트 발송 → 실발송 확인
- **실패 재발송** — 발송 결과에서 실패 건만 골라 재발송

## 시스템 흐름

```
[엑셀 명단] → STEP 1: 구글 연락처 매칭 → [매칭 결과 엑셀 3종]
                                              ↓
                                      (사용자 검토/수정)
                                              ↓
[매칭완료.xlsx] → STEP 3: SMS 발송 → [발송결과.xlsx]
                                              ↓
                                      (실패 시) --retry로 재발송
```

## 프로젝트 구조

```
sms-thankyou/
├── step1_match.py          # STEP 1: 이름 → 구글 연락처 매칭
├── step3_send.py           # STEP 3: SMS/LMS 발송
├── config.py               # 경로 및 API 설정
├── requirements.txt        # Python 패키지 목록
├── .env.example            # 환경변수 템플릿
├── utils/
│   ├── google_contacts.py  # Google People API 연동
│   ├── excel_handler.py    # 엑셀 읽기/쓰기 유틸리티
│   └── sms_sender.py       # CoolSMS 발송 모듈
├── docs/
│   ├── 감사문자_내용_예시.md  # 메시지 예시 템플릿
│   └── SMS_감사문자_개발계획서.md
├── tests/                  # 테스트 코드
├── scripts/                # 유틸리티 스크립트
├── data/
│   ├── input/              # 입력 엑셀 파일
│   └── output/             # 매칭 결과 및 발송 결과
└── credentials/            # Google OAuth 인증 파일 (git 제외)
```

## 사전 준비

### 1. Python 패키지 설치

```bash
pip install -r requirements.txt
```

### 2. Google People API 설정

1. [Google Cloud Console](https://console.cloud.google.com/)에서 프로젝트 생성
2. People API 활성화
3. OAuth 2.0 클라이언트 ID 생성 (데스크톱 앱)
4. 클라이언트 JSON을 `credentials/google_oauth.json`으로 저장
5. OAuth 동의 화면에서 테스트 사용자 추가

### 3. CoolSMS 설정

1. [CoolSMS](https://coolsms.co.kr/) 회원가입
2. [콘솔](https://console.coolsms.co.kr/)에서 API Key / Secret 발급
3. 발신번호 등록 (본인 인증 필요)
4. 계정 충전

### 4. 환경변수 설정

```bash
cp .env.example .env
```

`.env` 파일을 열어 실제 값을 입력합니다:

```env
COOLSMS_API_KEY=발급받은_API_KEY
COOLSMS_API_SECRET=발급받은_API_SECRET
COOLSMS_SENDER_PHONE=등록한_발신번호
GOOGLE_CREDENTIALS_PATH=credentials/google_oauth.json
```

## 사용법

### STEP 1: 구글 연락처 매칭

```bash
# 기본 실행
python step1_match.py --input data/input/참석자명단.xlsx

# 이름 컬럼명 지정
python step1_match.py --input data/input/참석자명단.xlsx --name-column "성명"

# 출력 폴더 지정
python step1_match.py --input data/input/참석자명단.xlsx --output-dir data/output/
```

**출력 파일:**
| 파일 | 설명 |
|------|------|
| `1_매칭완료.xlsx` | 1건 매칭된 이름 + 전화번호 |
| `2_동명이인.xlsx` | 동명이인 후보 목록 (선택 필요) |
| `3_미매칭.xlsx` | 연락처에 없는 이름 |

> 동명이인 파일에서 올바른 연락처의 `선택(Y/N)` 열에 `Y`를 입력 후 저장하세요.

### STEP 3: SMS 발송

```bash
# 1) dry-run (발송 목록 확인만)
python step3_send.py --message "감사합니다."

# 2) 파일에서 메시지 로드 + dry-run
python step3_send.py --message-file docs/감사문자_내용.md

# 3) 테스트 발송 (본인 번호로 1건)
python step3_send.py --message-file docs/감사문자_내용.md --test-phone 01012345678

# 4) 테스트 발송 (본인 번호로 3건)
python step3_send.py --message-file docs/감사문자_내용.md --test-phone 01012345678 --limit 3

# 5) 실발송 (확인 프롬프트 표시)
python step3_send.py --message-file docs/감사문자_내용.md --send

# 6) 실패 건 재발송 (dry-run)
python step3_send.py --message-file docs/감사문자_내용.md --retry

# 7) 실패 건 재발송 (실행)
python step3_send.py --message-file docs/감사문자_내용.md --retry --send
```

**주요 옵션:**
| 옵션 | 설명 |
|------|------|
| `--message` | 메시지 직접 입력 |
| `--message-file` | 메시지 파일 경로 |
| `--test-phone` | 테스트 수신 번호 |
| `--limit` | 테스트 발송 건수 |
| `--send` | 실발송 모드 |
| `--retry` | 실패 건 재발송 |
| `--delay` | 발송 간격 초 (기본: 0.5) |
| `--input-dir` | 매칭 결과 폴더 (기본: data/output/) |

## SMS vs LMS

| 구분 | SMS | LMS |
|------|-----|-----|
| 기준 | 90바이트 이하 | 90바이트 초과 |
| 한글 | 약 45자 | 최대 약 1,000자 |
| 건당 비용 | ~20원 | ~50원 |

메시지 길이에 따라 자동으로 SMS/LMS가 결정됩니다.

## 비용 참고

- SMS: 약 20원/건
- LMS: 약 50원/건
- 100명 기준: SMS 약 2,000원 / LMS 약 5,000원

## 기술 스택

- **Python 3.8+**
- **Google People API** — 연락처 검색 (OAuth 2.0)
- **CoolSMS SDK** — SMS/LMS 발송
- **openpyxl** — 엑셀 파일 처리
- **python-dotenv** — 환경변수 관리

## 라이선스

MIT License
