"""STEP 3: SMS 발송 — 매칭 결과를 기반으로 감사 문자를 발송합니다."""

import sys
import argparse
from pathlib import Path
from datetime import datetime

sys.path.insert(0, str(Path(__file__).parent))

from openpyxl import load_workbook
from utils.sms_sender import get_sms_client, send_bulk_sms, detect_msg_type
from utils.excel_handler import write_matched_excel
import config


def load_recipients(input_dir):
    """매칭완료 엑셀에서 발송 대상 목록을 로드합니다.

    Returns:
        list[dict]: [{name, phone}, ...]
    """
    input_dir = Path(input_dir)
    matched_path = input_dir / "1_매칭완료.xlsx"

    if not matched_path.exists():
        raise FileNotFoundError(f"매칭완료 파일이 없습니다: {matched_path}")

    wb = load_workbook(matched_path, read_only=True)
    ws = wb.active

    recipients = []
    for row in ws.iter_rows(min_row=2, values_only=True):
        name = str(row[0]).strip() if row[0] else ""
        phone = str(row[1]).strip() if row[1] else ""
        if name and phone:
            recipients.append({"name": name, "phone": phone})

    wb.close()
    return recipients


def load_failed_recipients(input_dir):
    """발송결과 엑셀에서 실패 항목만 로드합니다.

    Returns:
        list[dict]: [{name, phone}, ...]
    """
    input_dir = Path(input_dir)
    result_path = input_dir / "4_발송결과.xlsx"

    if not result_path.exists():
        raise FileNotFoundError(f"발송결과 파일이 없습니다: {result_path}")

    wb = load_workbook(result_path, read_only=True)
    ws = wb.active

    failed = []
    for row in ws.iter_rows(min_row=2, values_only=True):
        name = str(row[0]).strip() if row[0] else ""
        phone = str(row[1]).strip() if row[1] else ""
        status = str(row[2]).strip() if row[2] else ""
        reason = str(row[3]).strip() if len(row) > 3 and row[3] else ""
        if name and phone and status == "실패":
            failed.append({"name": name, "phone": phone, "reason": reason})

    wb.close()
    return failed


def _cost_per_msg(message):
    """메시지 타입에 따른 건당 비용을 반환합니다."""
    return config.LMS_COST_PER_MSG if detect_msg_type(message) == "lms" else config.SMS_COST_PER_MSG


def print_send_list(recipients, message, delay):
    """발송 예정 목록을 출력합니다."""
    cost = len(recipients) * _cost_per_msg(message)
    duration = len(recipients) * delay

    print()
    print("  발송 예정 목록:")
    for i, r in enumerate(recipients, 1):
        print(f"    {i}. {r['name']} -> {r['phone']}")
    print()
    print(f"  총 {len(recipients)}명 | 예상 비용: 약 {cost:,}원")
    print(f"  메시지: \"{message}\"")
    print(f"  발송간격: {delay}초 (총 약 {duration:.0f}초 소요)")
    print()


def save_results(output_dir, results):
    """발송 결과를 엑셀로 저장합니다."""
    output_dir = Path(output_dir)
    result_path = output_dir / "4_발송결과.xlsx"

    data = []
    for r in results:
        data.append({
            "이름": r["name"],
            "전화번호": r["phone"],
            "발송상태": "성공" if r["success"] else "실패",
            "실패사유": r["error"],
            "발송시간": r["timestamp"],
        })

    write_matched_excel(
        result_path,
        data,
        ["이름", "전화번호", "발송상태", "실패사유", "발송시간"],
        sheet_name="발송결과",
    )
    return str(result_path)


def main():
    parser = argparse.ArgumentParser(description="STEP 3: SMS 감사 문자 발송")
    msg_group = parser.add_mutually_exclusive_group(required=True)
    msg_group.add_argument("--message", help="발송할 메시지 내용 (직접 입력)")
    msg_group.add_argument("--message-file", help="메시지 파일 경로 (텍스트/마크다운)")
    parser.add_argument("--input-dir", default=None, help="매칭 결과 엑셀 폴더 (기본: data/output/)")
    parser.add_argument("--test-phone", default=None, help="테스트 수신 번호 (해당 번호로만 발송)")
    parser.add_argument("--limit", type=int, default=0, help="테스트 발송 건수 제한")
    parser.add_argument("--send", action="store_true", help="실발송 모드 (확인 프롬프트)")
    parser.add_argument("--retry", action="store_true", help="4_발송결과.xlsx에서 실패 항목만 재발송")
    parser.add_argument("--delay", type=float, default=0.5, help="발송 간격 초 (기본: 0.5)")
    args = parser.parse_args()

    # 메시지 로드
    if args.message_file:
        msg_path = Path(args.message_file)
        if not msg_path.is_absolute():
            msg_path = config.PROJECT_ROOT / msg_path
        if not msg_path.exists():
            print(f"  메시지 파일을 찾을 수 없습니다: {msg_path}")
            return
        message = msg_path.read_text(encoding="utf-8").strip()
    else:
        message = args.message

    msg_type = detect_msg_type(message)
    byte_len = len(message.encode("euc-kr", errors="replace"))

    input_dir = Path(args.input_dir) if args.input_dir else config.OUTPUT_DIR
    output_dir = input_dir

    print("=" * 55)
    print("  STEP 3: SMS 감사 문자 발송")
    print("=" * 55)
    print(f"\n  메시지 타입: {msg_type.upper()} ({byte_len}바이트)")
    if msg_type == "lms":
        print("  (장문 메시지 - LMS로 발송됩니다)")

    # ── MODE 0: retry (실패 재발송) ──
    if args.retry:
        failed = load_failed_recipients(input_dir)
        if not failed:
            print("\n  재발송할 실패 항목이 없습니다.")
            return

        cost = len(failed) * _cost_per_msg(message)
        print(f"\n  [재발송 모드] 실패 {len(failed)}건 재발송")
        print()
        for i, f in enumerate(failed, 1):
            print(f"    {i}. {f['name']} -> {f['phone']} (사유: {f['reason']})")
        print(f"\n  예상 비용: 약 {cost:,}원")

        if not args.send:
            print("\n  --retry --send 로 실행하면 재발송됩니다.")
            return

        print()
        confirm = input("  재발송하시겠습니까? 계속하려면 'yes'를 입력하세요: ")
        if confirm.strip().lower() != "yes":
            print("\n  재발송이 취소되었습니다.")
            return

        print()
        client = get_sms_client()
        retry_recipients = [{"name": f["name"], "phone": f["phone"]} for f in failed]

        def on_progress(cur, total, name, result):
            status = "성공" if result["success"] else f"실패({result['error']})"
            print(f"    [{cur}/{total}] {name}: {status}")

        retry_results = send_bulk_sms(
            client, retry_recipients, message,
            delay=args.delay, on_progress=on_progress,
        )

        success = sum(1 for r in retry_results if r["success"])
        fail = sum(1 for r in retry_results if not r["success"])

        # 기존 성공 항목 + 재발송 결과 병합하여 저장
        result_path = Path(output_dir) / "4_발송결과.xlsx"
        wb_old = load_workbook(result_path, read_only=True)
        ws_old = wb_old.active
        merged = []
        retry_phones = {f["phone"].replace("-", "").replace(" ", "") for f in failed}
        for row in ws_old.iter_rows(min_row=2, values_only=True):
            phone_clean = str(row[1]).replace("-", "").replace(" ", "") if row[1] else ""
            if str(row[2]).strip() == "성공" or phone_clean not in retry_phones:
                merged.append({
                    "name": str(row[0]), "phone": str(row[1]),
                    "success": str(row[2]).strip() == "성공",
                    "error": str(row[3]) if row[3] else "",
                    "timestamp": str(row[4]) if len(row) > 4 and row[4] else "",
                })
        wb_old.close()
        for r in retry_results:
            merged.append(r)
        save_results(output_dir, merged)

        print(f"\n  재발송 완료 - 성공: {success}건 | 실패: {fail}건")
        print(f"  결과: {result_path}")
        print()
        print("=" * 55)
        print("  재발송 완료")
        print("=" * 55)
        return

    # 1) 발송 대상 로드
    recipients = load_recipients(input_dir)
    if not recipients:
        print("\n  발송 대상이 없습니다.")
        return

    # ── MODE 1: dry-run (기본) ──
    if not args.test_phone and not args.send:
        print("\n  [dry-run 모드] 실제 발송되지 않습니다.")
        print_send_list(recipients, message, args.delay)
        print("  --test-phone <번호> : 테스트 발송")
        print("  --send               : 실발송")
        return

    # ── MODE 2: test-phone ──
    if args.test_phone and not args.send:
        limit = args.limit if args.limit > 0 else 1
        test_recipients = []
        for r in recipients[:limit]:
            test_recipients.append({"name": r["name"], "phone": args.test_phone})

        cost = len(test_recipients) * _cost_per_msg(message)
        print(f"\n  [테스트 모드] {args.test_phone}로 {len(test_recipients)}건 발송")
        print(f"  메시지: \"{message}\"")
        print(f"  예상 비용: 약 {cost:,}원")
        print()

        client = get_sms_client()

        def on_progress(cur, total, name, result):
            status = "성공" if result["success"] else f"실패({result['error']})"
            print(f"    [{cur}/{total}] {name} -> {args.test_phone} : {status}")

        results = send_bulk_sms(
            client, test_recipients, message,
            delay=args.delay, on_progress=on_progress,
        )

        success = sum(1 for r in results if r["success"])
        fail = sum(1 for r in results if not r["success"])
        print(f"\n  성공: {success}건 | 실패: {fail}건")
        print("  본인 핸드폰에서 메시지를 확인해주세요.")
        return

    # ── MODE 3: 실발송 ──
    if args.send:
        cost = len(recipients) * _cost_per_msg(message)
        duration = len(recipients) * args.delay

        print()
        print("  !! SMS 실발송 확인")
        print("  " + "=" * 40)
        print(f"    대상:      {len(recipients)}명")
        print(f"    메시지:    \"{message}\"")
        print(f"    예상비용:  약 {cost:,}원")
        print(f"    발송간격:  {args.delay}초 (총 약 {duration:.0f}초 소요)")
        print("  " + "=" * 40)
        print()

        confirm = input("  정말 발송하시겠습니까? 계속하려면 'yes'를 입력하세요: ")
        if confirm.strip().lower() != "yes":
            print("\n  발송이 취소되었습니다.")
            return

        print()
        client = get_sms_client()

        def on_progress(cur, total, name, result):
            status = "성공" if result["success"] else f"실패({result['error']})"
            bar_len = 30
            filled = int(bar_len * cur / total)
            bar = "#" * filled + "-" * (bar_len - filled)
            print(f"\r  [{bar}] {cur}/{total} {name}: {status}      ", end="", flush=True)

        results = send_bulk_sms(
            client, recipients, message,
            delay=args.delay, on_progress=on_progress,
        )
        print()

        success = sum(1 for r in results if r["success"])
        fail = sum(1 for r in results if not r["success"])

        # 결과 저장
        result_path = save_results(output_dir, results)

        print()
        print(f"  성공: {success}건 | 실패: {fail}건")
        print(f"  결과: {result_path}")
        print()
        print("=" * 55)
        print("  STEP 3 완료")
        print("=" * 55)


if __name__ == "__main__":
    main()
