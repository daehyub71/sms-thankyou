"""공통 설정 모듈 — 경로, API 설정 등을 관리합니다."""

import os
from pathlib import Path
from dotenv import load_dotenv

# .env 파일 로드
load_dotenv()

# 프로젝트 루트 경로
PROJECT_ROOT = Path(__file__).parent

# 데이터 경로
DATA_DIR = PROJECT_ROOT / "data"
INPUT_DIR = DATA_DIR / "input"
OUTPUT_DIR = DATA_DIR / "output"

# 인증 관련 경로
CREDENTIALS_DIR = PROJECT_ROOT / "credentials"
GOOGLE_CREDENTIALS_PATH = Path(
    os.getenv("GOOGLE_CREDENTIALS_PATH", "credentials/google_oauth.json")
)
# 절대경로가 아니면 프로젝트 루트 기준으로 변환
if not GOOGLE_CREDENTIALS_PATH.is_absolute():
    GOOGLE_CREDENTIALS_PATH = PROJECT_ROOT / GOOGLE_CREDENTIALS_PATH
GOOGLE_TOKEN_PATH = CREDENTIALS_DIR / "token.json"

# Google People API 설정
GOOGLE_SCOPES = ["https://www.googleapis.com/auth/contacts.readonly"]

# CoolSMS 설정
COOLSMS_API_KEY = os.getenv("COOLSMS_API_KEY", "")
COOLSMS_API_SECRET = os.getenv("COOLSMS_API_SECRET", "")
COOLSMS_SENDER_PHONE = os.getenv("COOLSMS_SENDER_PHONE", "")

# SMS 발송 기본 설정
SMS_DELAY_SECONDS = 0.5  # 발송 간격 (초)
SMS_COST_PER_MSG = 20    # SMS 건당 비용 (원)
LMS_COST_PER_MSG = 50    # LMS 건당 비용 (원)
