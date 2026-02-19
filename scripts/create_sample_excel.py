"""테스트용 샘플 엑셀 파일을 생성합니다."""

import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).parent.parent))

from openpyxl import Workbook

def create_sample():
    wb = Workbook()
    ws = wb.active
    ws.title = "참석자"

    # 헤더
    ws.append(["이름"])

    # 테스트 데이터: 정상 5명 + 빈 행 1개 + 공백 이름 1개
    names = ["홍길동", "김철수", "이영희", "박민수", "최지현", None, "  "]
    for name in names:
        ws.append([name])

    output_path = Path(__file__).parent.parent / "data" / "input" / "sample_5.xlsx"
    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_path)
    print(f"sample_5.xlsx created: {output_path}")


if __name__ == "__main__":
    create_sample()
