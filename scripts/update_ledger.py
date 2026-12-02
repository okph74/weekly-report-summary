#!/usr/bin/env python3
"""누적 원장 엑셀을 갱신한다. 원본은 덮어쓰지 않고 새 파일로 저장하며 수식은 그대로 둔다.

사용법
  python3 -I update_ledger.py <갱신.json> <출력.xlsx> [--ledger <지난 원장.xlsx>]
  python3 -I update_ledger.py --template <출력.xlsx>        # 빈 원장 템플릿 만들기
  python3 -I update_ledger.py --check <원장.xlsx>           # 수식 점검 (LibreOffice가 있으면 재계산까지)
  python3 -I update_ledger.py --dump <원장.xlsx>            # 점검할 약속과 최근 추이 출력 (원장 읽기용)

--ledger가 없으면(첫 주) 빈 원장을 새로 만들어 이번 주 내용을 넣는다.

갱신 JSON 형식:
{
  "week": 5,                                     # 이번 주차 (정수)
  "checks": [{"id": "c7", "status": "완료", "evidence": "5주차 보고에 \\"12월 목표 확정\\""}],
  "new_commitments": [{"commitment": "...", "topic": "매출", "due": "12/11", "owner": ""}],
  "metrics": {"month": "2026-12", "period": "11/30~12/4", "status": "주의",
              "sales": 3.1, "target": 3.0, "mtd_reported": 3.1, "mtd_target": 13.0, "new_contracts": 0},
  "projects": [{"name": "신규 물류 시스템 도입", "actual": 60, "plan": 65}],
  "indicators": [{"name": "원자재 단가", "change_pct": 2.4}],
  "opening_mtd": 2.9                             # 선택. 원장 첫 행 이전의 월 누계(억원), 기본 0
}
규칙
- checks: 상태는 완료 / 진행 중 / 보고 누락 / 확인 필요 중 하나. 근거(evidence)가 비어 있으면 거부한다.
- 같은 주차의 수치를 두 번 넣으려 하면 거부한다(중복 누적 방지).
- 입력값은 파란 글씨, 수식은 검은 글씨, 가정은 노란 칸. 글꼴은 Arial.
"""
import json
import os
import shutil
import subprocess
import sys
import tempfile

from openpyxl import Workbook, load_workbook
from openpyxl.comments import Comment
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.worksheet.datavalidation import DataValidation

STATUSES = ["완료", "진행 중", "보고 누락", "확인 필요", "대기"]
CHECK_STATUSES = STATUSES[:-1]
ERRORS = ("#REF!", "#DIV/0!", "#VALUE!", "#NAME?", "#N/A", "#NUM!", "#NULL!")

F = "Arial"
base = Font(name=F, size=10)
bold = Font(name=F, size=10, bold=True)
blue = Font(name=F, size=10, color="0000FF")
head_font = Font(name=F, size=10, bold=True, color="FFFFFF")
head_fill = PatternFill("solid", start_color="1D4F6E")
note_font = Font(name=F, size=9, color="5F6B7A")
yellow = PatternFill("solid", start_color="FFFF00")
thin = Side(style="thin", color="DDE2E8")
box = Border(top=thin, bottom=thin, left=thin, right=thin)
wrap = Alignment(wrap_text=True, vertical="top")
center = Alignment(horizontal="center", vertical="center", wrap_text=True)
fill = lambda c: PatternFill("solid", start_color=c, end_color=c)  # noqa: E731

LEDGER_HEAD = ["번호", "만든 주차", "약속", "주제", "기한", "담당", "상태", "점검 주차", "근거"]
TREND_HEAD = ["주차", "월", "기간", "상태", "주간 매출(억)", "주간 목표(억)", "주간 달성률", "원문 월 누계(억)",
              "검산 월 누계(억)", "차이(억)", "판정", "월 목표(억)", "월 달성률(검산)", "신규 계약(건)"]
PROJ_HEAD = ["주차", "프로젝트", "실제(%)", "계획(%)", "차이(%p)", "판정"]
IND_HEAD = ["주차", "지표", "전주 대비 변화(%)", "연속 상승(주)"]
TREND_FIRST = 4  # 주간추이 데이터 시작 행


def header(ws, row, names, widths):
    for j, (t, w) in enumerate(zip(names, widths), 1):
        c = ws.cell(row=row, column=j, value=t)
        c.font, c.fill, c.alignment, c.border = head_font, head_fill, center, box
        ws.column_dimensions[c.column_letter].width = w
    ws.row_dimensions[row].height = 30


def new_ledger():
    wb = Workbook()
    g = wb.active
    g.title = "사용법"
    lines = [
        ("주간 보고 누적 원장", bold),
        ("주간 요약 스킬이 매주 약속 목록과 주간 수치를 이어 쌓는 파일입니다. 갱신된 파일을 다음 주 보고서와 함께 다시 첨부하세요.", base),
        ("", base),
        ("시트 구성", bold),
        ("현황: 약속 상태별 건수와 이행률. 수정할 것이 없습니다.", base),
        ("약속원장: 매주 '다음 주 약속'이 새 행으로 들어가고, 다음 주 보고서와 대조한 결과가 상태와 근거에 적힙니다.", base),
        ("주간추이: 주간 매출(또는 팀의 대표 실적)과 월 누계 검산. 월이 바뀌면 검산 누계가 새로 시작됩니다.", base),
        ("프로젝트: 프로젝트별 실제·계획 진행률과 지연 판정.", base),
        ("주시지표: 원자재 단가처럼 계속 지켜볼 지표의 전주 대비 변화와 연속 상승 주수.", base),
        ("", base),
        ("입력 규칙", bold),
        ("파란 글씨는 입력값, 검은 글씨는 수식 결과, 노란 칸은 가정입니다. 수식 칸은 고치지 마세요.", base),
        ("상태는 완료, 진행 중, 보고 누락, 확인 필요, 대기 중에서 고릅니다. 대기는 아직 다음 주 보고서와 대조하기 전입니다.", base),
        ("원문에 없는 기한과 담당자는 '미정'으로 적고 추측해서 채우지 않습니다.", base),
        ("이행률 = 완료 / (완료 + 확인 필요 + 보고 누락). 진행 중과 대기는 제외합니다.", base),
        ("", base),
        ("주의: 실제 업무 데이터가 담긴 원장은 공개 저장소에 올리지 마세요.", bold),
    ]
    for i, (t, f) in enumerate(lines, 1):
        c = g.cell(row=i, column=1, value=t)
        c.font, c.alignment = f, Alignment(wrap_text=True, vertical="top")
    g.column_dimensions["A"].width = 110

    # 현황
    wh = wb.create_sheet("현황")
    header(wh, 1, ["상태", "건수"], [14, 10])
    wh.append(["전체", "=COUNTA(약속원장!A2:A500)"])
    for s in STATUSES:
        wh.append([s, f"=COUNTIF(약속원장!G2:G500,A{wh.max_row + 1})"])
    for row in wh.iter_rows(min_row=2, max_row=wh.max_row):
        for c in row:
            c.font, c.border = base, box
    wh["A9"], wh["B9"] = "이행률", "=IFERROR(B3/(B3+B5+B6),0)"
    wh["A9"].font = wh["B9"].font = bold
    wh["B9"].number_format = "0%"
    wh["A10"] = "이행률은 점검이 끝난 약속(완료, 확인 필요, 보고 누락) 중 완료의 비율입니다. 진행 중과 대기는 제외합니다."
    wh["A10"].font = note_font

    # 약속원장
    ws = wb.create_sheet("약속원장")
    header(ws, 1, LEDGER_HEAD, [8, 10, 34, 14, 12, 10, 12, 10, 52])
    ws.freeze_panes = "A2"
    dv = DataValidation(type="list", formula1='"' + ",".join(STATUSES) + '"', allow_blank=True)
    dv.error, dv.errorTitle = "완료, 진행 중, 보고 누락, 확인 필요, 대기 중에서 고르세요.", "상태 확인"
    ws.add_data_validation(dv)
    dv.add("G2:G500")
    for text, color in (("완료", "E3F3EA"), ("진행 중", "E4EEF5"), ("확인 필요", "FDF0D9"),
                        ("보고 누락", "FBE5E3"), ("대기", "EEF1F5")):
        ws.conditional_formatting.add("G2:G500", CellIsRule(operator="equal", formula=[f'"{text}"'], fill=fill(color)))
    ws["G1"].comment = Comment("완료: 다음 주 보고서에서 이행 확인\n진행 중: 착수했으나 끝나지 않음\n"
                               "확인 필요: 원문만으로 이행 여부를 알 수 없음\n보고 누락: 다음 주 보고서에 언급 없음\n"
                               "대기: 아직 대조 전", "weekly-report-summary")

    # 주간추이
    wt = wb.create_sheet("주간추이")
    wt["A1"] = "가정: 원장 첫 행 이전의 월 누계(억원)"
    wt["A1"].font = bold
    wt["E1"] = 0
    wt["E1"].font, wt["E1"].fill, wt["E1"].number_format = blue, yellow, "0.0"
    wt["F1"] = "원장을 월 중간부터 시작할 때만 입력합니다. 원문 누계 − 이번 주 실적으로 역산합니다."
    wt["F1"].font = note_font
    header(wt, 3, TREND_HEAD, [8, 10, 14, 9] + [12] * 10)
    wt.freeze_panes = "D4"
    wt.conditional_formatting.add("K4:K500", CellIsRule(operator="equal", formula=['"불일치"'], fill=fill("FBE5E3")))
    for text, color in (("정상", "E3F3EA"), ("주의", "FDF0D9"), ("위험", "FBE5E3")):
        wt.conditional_formatting.add("D4:D500", CellIsRule(operator="equal", formula=[f'"{text}"'], fill=fill(color)))

    # 프로젝트
    wp = wb.create_sheet("프로젝트")
    header(wp, 1, PROJ_HEAD, [8, 30, 10, 10, 10, 10])
    wp.freeze_panes = "A2"
    for text, color in (("위험", "FBE5E3"), ("주의", "FDF0D9"), ("앞섬", "E3F3EA"), ("계획대로", "E3F3EA")):
        wp.conditional_formatting.add("F2:F500", CellIsRule(operator="equal", formula=[f'"{text}"'], fill=fill(color)))
    wp["H1"] = "판정: 앞섬 / 계획대로 / 지연(5%p 미만) / 주의(5%p 이상) / 위험(10%p 이상)"
    wp["H1"].font = note_font

    # 주시지표
    wi = wb.create_sheet("주시지표")
    header(wi, 1, IND_HEAD, [8, 24, 16, 14])
    wi.freeze_panes = "A2"
    wi.conditional_formatting.add("D2:D500", CellIsRule(operator="greaterThanOrEqual", formula=["3"], fill=fill("FBE5E3")))
    wi["F1"] = "연속 상승이 3주 이상이면 빨간 칸으로 표시됩니다."
    wi["F1"].font = note_font
    return wb


def style_row(ws, r, ncol, input_cols, fmt=None):
    for col in range(1, ncol + 1):
        c = ws.cell(row=r, column=col)
        c.border = box
        c.font = blue if col in input_cols else base
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        if fmt and col in fmt:
            c.number_format = fmt[col]


def last_row(ws, first, col=1):
    r = first - 1
    for row in range(first, ws.max_row + 1):
        if ws.cell(row=row, column=col).value not in (None, ""):
            r = row
    return r


def add_commitments(ws, week, items):
    ids = [str(ws.cell(row=r, column=1).value) for r in range(2, ws.max_row + 1) if ws.cell(row=r, column=1).value]
    n = max([int(i[1:]) for i in ids if i[1:].isdigit()] + [0])
    added = []
    for it in items:
        if not str(it.get("commitment", "")).strip():
            raise ValueError("new_commitments에 약속 내용이 빈 항목이 있습니다.")
        n += 1
        r = last_row(ws, 2) + 1
        vals = [f"c{n}", week, it["commitment"], it.get("topic") or "미정", it.get("due") or "미정",
                it.get("owner") or "미정", "대기", None, "다음 주 이행 점검 대상"]
        for j, v in enumerate(vals, 1):
            c = ws.cell(row=r, column=j, value=v)
            c.font, c.border, c.alignment = blue, box, wrap
        added.append(f"c{n}")
    return added


def apply_checks(ws, week, checks):
    rows = {str(ws.cell(row=r, column=1).value): r for r in range(2, ws.max_row + 1)}
    done = []
    for ch in checks:
        cid, st, ev = str(ch.get("id", "")), ch.get("status"), str(ch.get("evidence", "")).strip()
        if cid not in rows:
            raise ValueError(f"약속 번호 {cid}가 원장에 없습니다.")
        if st not in CHECK_STATUSES:
            raise ValueError(f"{cid}: 상태 '{st}'는 쓸 수 없습니다. {', '.join(CHECK_STATUSES)} 중 하나여야 합니다.")
        if not ev:
            raise ValueError(f"{cid}: 근거(evidence)가 없어 상태를 바꾸지 않았습니다. 원문 근거를 적어 주세요.")
        r = rows[cid]
        old = ws.cell(row=r, column=7).value
        if old not in ("대기", "진행 중"):
            print(f"[주의] {cid}는 이미 '{old}'로 점검된 약속입니다. '{st}'로 다시 바꿉니다.")
        ws.cell(row=r, column=7, value=st)
        ws.cell(row=r, column=8, value=week)
        ws.cell(row=r, column=9, value=ev)
        done.append(f"{cid}: {old} → {st}")
    waiting = [k for k, r in rows.items() if k != "None" and ws.cell(row=r, column=7).value == "대기"
               and (ws.cell(row=r, column=2).value or 0) < week and k not in [str(c.get("id")) for c in checks]]
    return done, waiting


def add_metrics(wt, week, m, opening):
    r = last_row(wt, TREND_FIRST) + 1
    weeks = [wt.cell(row=x, column=1).value for x in range(TREND_FIRST, r)]
    if week in weeks:
        raise ValueError(f"주간추이에 {week}주차가 이미 있습니다. 같은 주를 두 번 쌓지 않습니다.")
    if opening is not None:
        wt["E1"] = opening
    inputs = {1: week, 2: m.get("month"), 3: m.get("period"), 4: m.get("status"), 5: m.get("sales"),
              6: m.get("target"), 8: m.get("mtd_reported"), 12: m.get("mtd_target"), 14: m.get("new_contracts")}
    for col, v in inputs.items():
        wt.cell(row=r, column=col, value=v)
    prev = "$E$1" if r == TREND_FIRST else f"IF(B{r}=B{r - 1},I{r - 1},0)"
    formulas = {
        7: f'=IFERROR(E{r}/F{r},"")',
        9: f"={prev}+E{r}",
        10: f'=IF(H{r}="","",H{r}-I{r})',
        11: f'=IF(H{r}="","",IF(ABS(J{r})<0.05,"일치","불일치"))',
        13: f'=IFERROR(I{r}/L{r},"")',
    }
    for col, f in formulas.items():
        wt.cell(row=r, column=col, value=f)
    style_row(wt, r, len(TREND_HEAD), set(inputs),
              {5: "0.0", 6: "0.0", 8: "0.0", 9: "0.0", 12: "0.0", 10: "0.0;-0.0;0.0", 7: "0%", 13: "0%"})
    # 파이썬으로 같은 계산을 해서 요약에 쓸 값을 돌려준다(엑셀 수식과 같은 규칙)
    acc = wt["E1"].value or 0
    for x in range(TREND_FIRST, r + 1):
        if x > TREND_FIRST and wt.cell(row=x, column=2).value != wt.cell(row=x - 1, column=2).value:
            acc = 0
        acc += wt.cell(row=x, column=5).value or 0
    return r, round(acc, 2)


def add_projects(wp, week, items):
    for p in items:
        r = last_row(wp, 2) + 1
        wp.cell(row=r, column=1, value=week)
        wp.cell(row=r, column=2, value=p["name"])
        wp.cell(row=r, column=3, value=p.get("actual"))
        wp.cell(row=r, column=4, value=p.get("plan"))
        wp.cell(row=r, column=5, value=f'=IF(OR(C{r}="",D{r}=""),"",C{r}-D{r})')
        wp.cell(row=r, column=6, value=f'=IF(E{r}="","",IF(E{r}>0,"앞섬",IF(E{r}=0,"계획대로",'
                                             f'IF(E{r}<=-10,"위험",IF(E{r}<=-5,"주의","지연")))))')
        style_row(wp, r, len(PROJ_HEAD), {1, 2, 3, 4}, {5: "+0;-0;0"})
        wp.cell(row=r, column=2).alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)


def add_indicators(wi, week, items):
    streaks = {}
    for it in items:
        name = it["name"]
        r = last_row(wi, 2) + 1
        prev = None
        for x in range(r - 1, 1, -1):
            if wi.cell(row=x, column=2).value == name:
                prev = x
                break
        wi.cell(row=r, column=1, value=week)
        wi.cell(row=r, column=2, value=name)
        wi.cell(row=r, column=3, value=it.get("change_pct"))
        prev_streak = f"D{prev}" if prev else "0"
        wi.cell(row=r, column=4, value=f'=IF(C{r}="","",IF(C{r}>0,{prev_streak}+1,0))')
        style_row(wi, r, len(IND_HEAD), {1, 2, 3}, {3: "0.0"})
        wi.cell(row=r, column=2).alignment = Alignment(horizontal="left", vertical="center")
        # 같은 규칙으로 파이썬 계산
        s = 0
        for x in range(2, r + 1):
            if wi.cell(row=x, column=2).value == name:
                v = wi.cell(row=x, column=3).value
                s = s + 1 if isinstance(v, (int, float)) and v > 0 else 0
        streaks[name] = s
    return streaks


def status_counts(ws):
    counts = {s: 0 for s in STATUSES}
    for r in range(2, ws.max_row + 1):
        st = ws.cell(row=r, column=7).value
        if st in counts:
            counts[st] += 1
    checked = counts["완료"] + counts["확인 필요"] + counts["보고 누락"]
    rate = counts["완료"] / checked if checked else 0
    return counts, rate


def check(path):
    """수식 점검. LibreOffice가 있으면 재계산 후 오류 값을 센다. 없으면 정적 점검만 한다."""
    wb = load_workbook(path)
    sheets = set(wb.sheetnames)
    problems, nform = [], 0
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for c in row:
                v = c.value
                if isinstance(v, str) and v.startswith("="):
                    nform += 1
                    for e in ERRORS:
                        if e in v:
                            problems.append(f"{ws.title}!{c.coordinate}: {v}")
                    for name in ("약속원장", "주간추이", "프로젝트", "주시지표", "현황"):
                        if f"{name}!" in v and name not in sheets:
                            problems.append(f"{ws.title}!{c.coordinate}: 없는 시트 참조 {name}")
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    for cand in (r"C:\Program Files\LibreOffice\program\soffice.exe",
                 "/Applications/LibreOffice.app/Contents/MacOS/soffice"):
        if not soffice and os.path.exists(cand):
            soffice = cand
    recalculated = False
    if soffice:
        with tempfile.TemporaryDirectory() as tmp:
            try:
                subprocess.run([soffice, "--headless", "--calc", "--convert-to", "xlsx", "--outdir", tmp, path],
                               capture_output=True, timeout=120, check=True)
                out = os.path.join(tmp, os.path.basename(path))
                vb = load_workbook(out, data_only=True)
                for ws in vb.worksheets:
                    for row in ws.iter_rows():
                        for c in row:
                            if isinstance(c.value, str) and c.value.strip() in ERRORS:
                                problems.append(f"{ws.title}!{c.coordinate}: 계산 결과 {c.value}")
                recalculated = True
            except (OSError, subprocess.SubprocessError) as e:
                print(f"[안내] LibreOffice 재계산 실패: {e}")
    how = "LibreOffice 재계산" if recalculated else "정적 점검(LibreOffice 없음)"
    print(f"수식 {nform}개 · {how} · 오류 {len(problems)}건")
    for p in problems:
        print("  -", p)
    return len(problems)


def dump(path, recent=4):
    """원장 요약 출력: 점검할 약속, 최근 주간추이(파이썬 재계산), 프로젝트, 주시지표."""
    wb = load_workbook(path)
    ws = wb["약속원장"]
    print("== 점검할 약속 (대기·진행 중)")
    for r in range(2, ws.max_row + 1):
        v = [ws.cell(row=r, column=c).value for c in range(1, 10)]
        if v[0] and v[6] in ("대기", "진행 중"):
            print(f"{v[0]} | {v[1]}주차 | {v[2]} | 주제 {v[3]} | 기한 {v[4]} | 담당 {v[5]} | {v[6]}")
    print("== 지난 점검에서 확인 필요·보고 누락으로 남은 약속 (이번 주 보고에 결과가 있으면 새 근거로 갱신 가능)")
    for r in range(2, ws.max_row + 1):
        v = [ws.cell(row=r, column=c).value for c in range(1, 10)]
        if v[0] and v[6] in ("확인 필요", "보고 누락"):
            print(f"{v[0]} | {v[2]} | {v[6]} ({v[7]}주차) | {v[8]}")
    counts, rate = status_counts(ws)
    print("== 약속 현황:", ", ".join(f"{k} {n}" for k, n in counts.items()), f"· 이행률 {rate:.0%}")
    wt = wb["주간추이"]
    last = last_row(wt, TREND_FIRST)
    print(f"== 주간추이 최근 {recent}주 (원장 첫 행 이전 월 누계 가정: {wt['E1'].value or 0})")
    acc = wt["E1"].value or 0
    for x in range(TREND_FIRST, last + 1):
        if x > TREND_FIRST and wt.cell(row=x, column=2).value != wt.cell(row=x - 1, column=2).value:
            acc = 0
        g = lambda c: wt.cell(row=x, column=c).value  # noqa: E731
        acc += g(5) or 0
        if x > last - recent:
            print(f"{g(1)}주차 {g(2)} {g(3)} | 상태 {g(4)} | 주간 {g(5)}/{g(6)} | 원문 누계 {g(8)} · 검산 누계 {round(acc, 2)}"
                  f" | 월 목표 {g(12)} | 신규 계약 {g(14)}")
    for name, cols in (("프로젝트", 4), ("주시지표", 3)):
        s = wb[name]
        rows = [[s.cell(row=r, column=c).value for c in range(1, cols + 1)] for r in range(2, s.max_row + 1)]
        rows = [r for r in rows if r[0] is not None]
        weeks = sorted({r[0] for r in rows})[-recent:]
        print(f"== {name} (최근 {len(weeks)}주)")
        for r in rows:
            if r[0] in weeks:
                print(" | ".join(str(v) for v in r))
    return 0


def main(argv):
    if len(argv) == 2 and argv[0] == "--dump":
        return dump(argv[1])
    if len(argv) == 2 and argv[0] == "--template":
        new_ledger().save(argv[1])
        print("빈 원장 템플릿:", argv[1])
        return 0
    if len(argv) == 2 and argv[0] == "--check":
        return 1 if check(argv[1]) else 0

    ledger = None
    if "--ledger" in argv:
        i = argv.index("--ledger")
        ledger = argv[i + 1]
        argv = argv[:i] + argv[i + 2:]
    if len(argv) != 2:
        print(__doc__)
        return 1
    upd_path, out = argv
    if ledger and os.path.abspath(ledger) == os.path.abspath(out):
        print("[거부] 출력 파일이 원본 원장과 같습니다. 원본은 덮어쓰지 않습니다. 다른 이름을 주세요.")
        return 1
    if os.path.exists(out):
        print(f"[거부] {out} 파일이 이미 있습니다. 덮어쓰지 않으니 다른 이름을 주세요.")
        return 1
    with open(upd_path, encoding="utf-8") as f:
        u = json.load(f)
    week = int(u["week"])

    wb = load_workbook(ledger) if ledger else new_ledger()
    for name in ("약속원장", "주간추이", "프로젝트", "주시지표", "현황"):
        if name not in wb.sheetnames:
            print(f"[거부] 원장에 '{name}' 시트가 없습니다. 이 스킬이 만든 원장인지 확인하세요.")
            return 1
    try:
        mtd = None
        if u.get("metrics"):
            _, mtd = add_metrics(wb["주간추이"], week, u["metrics"], u.get("opening_mtd"))
        done, waiting = apply_checks(wb["약속원장"], week, u.get("checks") or [])
        added = add_commitments(wb["약속원장"], week, u.get("new_commitments") or [])
        add_projects(wb["프로젝트"], week, u.get("projects") or [])
        streaks = add_indicators(wb["주시지표"], week, u.get("indicators") or [])
    except (ValueError, KeyError) as e:
        print("[거부]", e, "\n원장은 저장하지 않았습니다.")
        return 1

    wb.save(out)
    counts, rate = status_counts(wb["약속원장"])
    print(f"원장 저장: {out}" + ("" if ledger else " (원장이 없어 새로 만듦: 전주 비교 불가)"))
    print("상태 변경:", "; ".join(done) if done else "없음")
    if waiting:
        print("[주의] 이번 주 점검하지 않은 지난 약속(대기 그대로):", ", ".join(waiting))
    print("새 약속:", ", ".join(added) if added else "없음")
    print("약속 현황:", ", ".join(f"{k} {v}" for k, v in counts.items()), f"· 이행률 {rate:.0%}")
    if mtd is not None:
        m = u["metrics"]
        line = f"검산 월 누계 {mtd:g}억"
        if m.get("mtd_reported") is not None:
            diff = round(m["mtd_reported"] - mtd, 2)
            line += f" · 원문 {m['mtd_reported']:g}억 · " + ("일치" if abs(diff) < 0.05 else f"불일치 {diff:+g}억")
        print(line)
    for k, v in streaks.items():
        print(f"주시지표 {k}: 연속 상승 {v}주" + (" [3주 이상]" if v >= 3 else ""))
    return 1 if check(out) else 0


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    sys.exit(main(sys.argv[1:]))
