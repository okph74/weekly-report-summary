#!/usr/bin/env python3
"""메일 파일(.eml)에서 본문과 엑셀 첨부를 꺼내 텍스트로 출력한다.

사용법: python3 -I extract_attachments.py <메일.eml> <출력폴더>
- 본문(text/plain)은 3,000자까지만 출력한다.
- 엑셀(.xlsx, .xlsm)은 보이는 시트만 읽고 숨김 시트는 건너뛴다.
- 첨부 이미지(서명 로고 등)는 저장하지 않는다.
"""
import email
import os
import sys
from email import policy

import openpyxl


def main(src, outdir):
    os.makedirs(outdir, exist_ok=True)
    with open(src, "rb") as f:
        msg = email.message_from_binary_file(f, policy=policy.default)

    print("FROM:", msg["from"])
    print("DATE:", msg["date"])
    print("SUBJECT:", msg["subject"])

    body = msg.get_body(preferencelist=("plain",))
    if body is not None:
        print("--- BODY ---")
        print(body.get_content()[:3000])

    for part in msg.walk():
        name = part.get_filename()
        if not name or not name.lower().endswith((".xlsx", ".xlsm")):
            continue
        path = os.path.join(outdir, "attachment.xlsx")
        with open(path, "wb") as f:
            f.write(part.get_payload(decode=True))
        print(f"--- EXCEL: {name} ---")
        wb = openpyxl.load_workbook(path, data_only=True)
        for ws in wb.worksheets:
            if ws.sheet_state != "visible":
                print(f"[숨김 시트 건너뜀: {ws.title}]")
                continue
            print(f"=== SHEET: {ws.title} ===")
            for row in ws.iter_rows():
                cells = [
                    str(c.value).replace("\n", " / ")
                    for c in row
                    if c.value is not None
                ]
                if cells:
                    print(f"r{row[0].row}: " + " | ".join(cells))


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    if len(sys.argv) != 3:
        sys.exit("사용법: python3 -I extract_attachments.py <메일.eml> <출력폴더>")
    main(sys.argv[1], sys.argv[2])
