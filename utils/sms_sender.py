"""CoolSMS 연동 모듈 — SMS 발송 및 결과 수집 기능을 제공합니다."""

import sys
import time
from pathlib import Path

sys.path.insert(0, str(Path(__file__).parent.parent))
import config

from sdk.api.message import Message
from sdk.exceptions import CoolsmsException


def get_sms_client():
    """CoolSMS API 클라이언트를 반환합니다.

    Returns:
        sdk.api.message.Message: CoolSMS 메시지 클라이언트

    Raises:
        ValueError: API 키가 설정되지 않은 경우
    """
    if not config.COOLSMS_API_KEY or config.COOLSMS_API_KEY.startswith("<"):
        raise ValueError(
            "CoolSMS API 키가 설정되지 않았습니다.\n"
            ".env 파일에 COOLSMS_API_KEY, COOLSMS_API_SECRET을 입력해주세요."
        )
    return Message(config.COOLSMS_API_KEY, config.COOLSMS_API_SECRET)


def detect_msg_type(message):
    """메시지 길이에 따라 SMS/LMS 타입을 자동 결정합니다.

    SMS: 90바이트 이하 (한글 약 45자)
    LMS: 90바이트 초과 (최대 2000바이트)
    """
    byte_len = len(message.encode("euc-kr", errors="replace"))
    return "sms" if byte_len <= 90 else "lms"


def send_single_sms(client, to_phone, message, sender_phone=None):
    """메시지 1건을 발송합니다. 길이에 따라 SMS/LMS 자동 선택.

    Args:
        client: CoolSMS 메시지 클라이언트
        to_phone: 수신자 전화번호
        message: 발송할 메시지 내용
        sender_phone: 발신자 전화번호 (기본: .env의 COOLSMS_SENDER_PHONE)

    Returns:
        dict: {
            "success": bool,
            "group_id": str or None,
            "error": str or None
        }
    """
    sender = sender_phone or config.COOLSMS_SENDER_PHONE
    if not sender or sender.startswith("<"):
        return {"success": False, "group_id": None, "error": "발신번호 미설정"}

    # 전화번호 정규화 (하이픈, 공백 제거)
    to_clean = to_phone.replace("-", "").replace(" ", "").replace("+82", "0")

    msg_type = detect_msg_type(message)
    params = {
        "type": msg_type,
        "to": to_clean,
        "from": sender.replace("-", "").replace(" ", ""),
        "text": message,
    }

    try:
        response = client.send(params)
        if response.get("success_count", 0) > 0:
            return {
                "success": True,
                "group_id": response.get("group_id"),
                "error": None,
            }
        else:
            error_list = response.get("error_list", {})
            error_msg = str(error_list) if error_list else "알 수 없는 오류"
            return {"success": False, "group_id": None, "error": error_msg}
    except CoolsmsException as e:
        return {"success": False, "group_id": None, "error": f"[{e.code}] {e.msg}"}
    except Exception as e:
        return {"success": False, "group_id": None, "error": str(e)}


def send_bulk_sms(client, recipients, message, sender_phone=None, delay=0.5, on_progress=None):
    """SMS를 다건 발송합니다.

    Args:
        client: CoolSMS 메시지 클라이언트
        recipients: list[dict] - [{name, phone}, ...]
        message: 발송할 메시지 내용
        sender_phone: 발신자 전화번호
        delay: 발송 간격 (초)
        on_progress: 콜백 함수 (current, total, name, result)

    Returns:
        list[dict]: 발송 결과 리스트. 각 항목:
            {name, phone, success, error, timestamp}
    """
    from datetime import datetime

    results = []
    total = len(recipients)

    for i, recipient in enumerate(recipients):
        name = recipient["name"]
        phone = recipient["phone"]

        result = send_single_sms(client, phone, message, sender_phone)

        entry = {
            "name": name,
            "phone": phone,
            "success": result["success"],
            "error": result["error"] or "",
            "timestamp": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        }
        results.append(entry)

        if on_progress:
            on_progress(i + 1, total, name, result)

        if i < total - 1:
            time.sleep(delay)

    return results
