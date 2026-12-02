#!/usr/bin/env python3
"""주간 요약 JSON을 A4 한 장 PDF로 만든다. 한글 폰트나 PDF 도구가 없으면 HTML로 대체 출력한다.

사용법: python3 -I make_pdf.py <요약.json> <출력.pdf> [--html-only]

- 렌더러 순서: Playwright(Chromium) → WeasyPrint → HTML 대체 출력.
- 한글 폰트(Noto Sans CJK KR, Noto Sans KR, 맑은 고딕, Apple SD 고딕 Neo, 나눔고딕)를 찾지 못하면
  글자가 깨진 PDF를 만들지 않고 같은 이름의 .html을 만든다. 브라우저에서 열어 인쇄 → PDF로 저장하면 된다.
- 내용이 A4 한 장을 넘으면 파일은 만들되 종료 코드 3과 함께 "한 장 초과"를 알린다. 항목을 줄여 다시 실행한다.

종료 코드: 0 PDF 생성, 2 HTML 대체 출력, 3 한 장 초과, 1 입력 오류

요약 JSON 형식 (없는 항목은 빼도 된다. 빈 목록은 "없음"으로 표시된다):
{
  "org": "한빛산업 사업기획팀",
  "period": "2026년 11월 4주차 · 11/23 – 11/27",
  "status": "주의",                       # 정상 / 주의 / 위험
  "status_reason": "월 누계 수치 오류, ...",
  "decisions": [{"tag": "결정", "text": "... **강조** ..."}],
  "kpis": [{"label": "월 누계 매출", "value": "12.0억", "original": "12.8억",
            "sub": "원문 107% → 검산 **100%**", "chip": "불일치", "tone": "bad"}],
  "projects": [{"name": "신규 물류 시스템 도입", "actual": 50, "plan": 55, "note": "..."}],
  "issues": [{"text": "원자재 단가 3주 연속 상승", "chip": "3주 연속", "tone": "bad"}],
  "issue_trend": {"title": "원자재 단가 상승률(%)", "labels": ["2주차", "3주차", "4주차"], "values": [1.5, 2.0, 2.4]},
  "last_week": [{"commitment": "...", "status": "확인 필요", "evidence": "..."}],   # null이면 "전주 비교 불가"
  "next_week": [{"commitment": "...", "due": "12월 초", "owner": ""}],
  "checks": ["월 누계 0.8억원 차이의 원인 (원문에 없음)"],
  "history": {"title": "주간 매출(억원)", "target": 3.0,
              "rows": [{"week": "2주차", "status": "정상", "value": 3.2, "note": "6.1억 · 51%"}]},
  "source": "출처: 사업기획팀 주간 업무 보고, 합계·달성률은 재계산"
}
tone은 ok / warn / bad / mute 중 하나. 텍스트 안의 **굵게**만 서식으로 바뀌고 나머지는 그대로 이스케이프된다.
"""
import html
import json
import os
import re
import shutil
import subprocess
import sys

KOREAN_FONTS = ["Noto Sans CJK KR", "Noto Sans KR", "Malgun Gothic", "맑은 고딕",
                "Apple SD Gothic Neo", "NanumGothic", "나눔고딕"]
FONT_FILES = [
    r"C:\Windows\Fonts\malgun.ttf",
    "/System/Library/Fonts/AppleSDGothicNeo.ttc",
    "/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc",
    "/usr/share/fonts/noto-cjk/NotoSansCJK-Regular.ttc",
    "/usr/share/fonts/truetype/nanum/NanumGothic.ttf",
]
TONE = {"정상": "ok", "완료": "ok", "앞섬": "ok", "계획대로": "ok",
        "주의": "warn", "확인 필요": "warn",
        "위험": "bad", "보고 누락": "bad",
        "진행 중": "mute", "대기": "mute"}
A4_PX = 1123  # 96dpi 기준 297mm


def esc(text):
    """HTML 이스케이프 후 **굵게**만 <b>로 바꾼다."""
    s = html.escape(str(text if text is not None else ""))
    return re.sub(r"\*\*(.+?)\*\*", r"<b>\1</b>", s)


def chip(text, tone=None):
    if not text:
        return ""
    tone = tone or TONE.get(text, "mute")
    return f'<span class="chip {tone}">{esc(text)}</span>'


def num(v):
    return f"{v:g}" if isinstance(v, (int, float)) else esc(v)


def empty(msg="없음"):
    return f'<p class="none">{esc(msg)}</p>'


def project_html(p):
    a, pl = p.get("actual"), p.get("plan")
    tag = ""
    if isinstance(a, (int, float)) and isinstance(pl, (int, float)):
        d = a - pl
        if d > 0:
            tag = chip("앞섬", "ok")
        elif d == 0:
            tag = chip("계획대로", "ok")
        else:
            tag = chip(f"{-d:g}%p 지연", "bad" if d <= -10 else "warn" if d <= -5 else "mute")
    bar = ""
    if isinstance(a, (int, float)):
        plan_mark = f'<b style="left:{min(max(pl, 0), 100)}%"></b>' if isinstance(pl, (int, float)) else ""
        bar = f'<div class="bar"><i style="width:{min(max(a, 0), 100)}%"></i>{plan_mark}</div>'
    plan_txt = f" / 계획 {num(pl)}%" if pl is not None else ""
    note = f'<p class="note">{esc(p["note"])}</p>' if p.get("note") else ""
    return (f'<div class="prog"><div class="row"><span>{esc(p.get("name"))}</span>'
            f'<span class="num"><b>{num(a)}%</b>{plan_txt} {tag}</span></div>{bar}{note}</div>')


def series_fmt(values):
    """계열 안에 소수가 하나라도 있으면 모두 소수 한 자리로 맞춘다 (2 → 2.0)."""
    vals = [v for v in values if isinstance(v, (int, float))]
    dec = any(float(v) != int(v) for v in vals)
    return lambda v: (f"{v:.1f}" if dec else f"{v:g}") if isinstance(v, (int, float)) else esc(v)


def bars(values, labels, cls):
    vals = [v for v in values if isinstance(v, (int, float))]
    top = max(vals) if vals else 1
    top = top if top > 0 else 1
    fmt = series_fmt(values)
    out = []
    for v, lb in zip(values, labels):
        h = (v / top * 88) if isinstance(v, (int, float)) and v > 0 else 2
        out.append(f'<div class="{cls}" style="height:{h:.0f}%"><span>{fmt(v)}</span><em>{esc(lb)}</em></div>')
    return "".join(out)


def build_html(d):
    status = d.get("status", "")
    tone = TONE.get(status, "mute")
    parts = []
    parts.append(f"""
  <header>
    <div>
      <p class="eyebrow">주간 요약 · WEEKLY SUMMARY</p>
      <h1>{esc(d.get("org", ""))}</h1>
      <p class="period num">{esc(d.get("period", ""))}</p>
    </div>
    <div class="status">
      <span class="pill {tone}">{esc(status)}</span>
      <p>{esc(d.get("status_reason", ""))}</p>
    </div>
  </header>""")

    dec = d.get("decisions") or []
    items = "".join(f'<li><span class="tag">{esc(x.get("tag", "결정"))}</span><span>{esc(x.get("text"))}</span></li>'
                    for x in dec)
    parts.append(f"""
  <section class="decide {'' if dec else 'calm'}">
    <h2>결정·조치 필요 <small>임원 확인 사항</small></h2>
    {f'<ul>{items}</ul>' if dec else empty()}
  </section>""")

    kpis = d.get("kpis") or []
    if kpis:
        cells = []
        for k in kpis:
            orig = f'<s>{esc(k["original"])}</s>' if k.get("original") else ""
            flag = " flag" if k.get("tone") == "bad" else ""
            cells.append(f'<div class="kpi{flag}"><p class="label">{esc(k.get("label"))}</p>'
                         f'<p class="big num">{orig}{esc(k.get("value"))}</p>'
                         f'<p class="sub num">{esc(k.get("sub", ""))} {chip(k.get("chip"), k.get("tone"))}</p></div>')
        parts.append(f'<section class="kpis" style="grid-template-columns:repeat({len(kpis)},1fr)">{"".join(cells)}</section>')
    else:
        parts.append(f'<section class="box"><h2>핵심 수치</h2>{empty()}</section>')

    projects = d.get("projects") or []
    proj = "".join(project_html(p) for p in projects) or empty()
    issues = d.get("issues") or []
    iss = "".join(f'<li><span class="n bad">!</span><span>{esc(x.get("text"))} {chip(x.get("chip"), x.get("tone"))}</span></li>'
                  for x in issues)
    trend = d.get("issue_trend")
    trend_html = ""
    if trend and trend.get("values"):
        trend_html = (f'<p class="note">{esc(trend.get("title", ""))}</p>'
                      f'<div class="mini num">{bars(trend["values"], trend.get("labels", []), "mb")}</div>')
    parts.append(f"""
  <section class="two">
    <div class="box"><h2>프로젝트 진행 <small>검은 선 = 계획</small></h2>{proj}</div>
    <div class="box"><h2>이슈·리스크</h2>{trend_html}{f'<ul class="list">{iss}</ul>' if iss else ('' if trend_html else empty())}</div>
  </section>""")

    lw = d.get("last_week")
    if lw is None:
        body = empty("전주 비교 불가 (누적 원장 없음, 이번 주부터 원장을 새로 쌓음)")
    elif not lw:
        body = empty("지난주 약속 없음")
    else:
        rows = "".join(f'<tr><td>{esc(x.get("commitment"))}</td><td>{chip(x.get("status"))}</td>'
                       f'<td>{esc(x.get("evidence"))}</td></tr>' for x in lw)
        body = f'<table><tr><th style="width:36%">지난주 약속</th><th style="width:14%">상태</th><th>근거</th></tr>{rows}</table>'
    parts.append(f'<section class="box"><h2>지난주 약속 이행 점검 <small>원장의 대기 약속 기준</small></h2>{body}</section>')

    nw = d.get("next_week") or []
    nwl = []
    for i, x in enumerate(nw, 1):
        meta = [m for m in ("기한 " + (x.get("due") or "미정"), x.get("owner")) if m]
        nwl.append(f'<li><span class="n">{i}</span><span>{esc(x.get("commitment"))} '
                   f'<span class="mute">({esc(" · ".join(meta))})</span></span></li>')
    ck = d.get("checks") or []
    ckl = "".join(f'<li><span class="n bad">!</span><span>{esc(x)}</span></li>' for x in ck)
    parts.append(f"""
  <section class="two">
    <div class="box"><h2>다음 주 약속 <small>다음 주 이행 점검에 사용</small></h2>{f'<ul class="list">{"".join(nwl)}</ul>' if nwl else empty()}</div>
    <div class="box"><h2>확인 필요</h2>{f'<ul class="list">{ckl}</ul>' if ckl else empty()}</div>
  </section>""")

    hist = d.get("history")
    if hist and hist.get("rows"):
        rows = hist["rows"]
        vals = [r.get("value") for r in rows]
        target = hist.get("target")
        top = max([v for v in vals if isinstance(v, (int, float))] + [target or 0]) or 1
        line = (f'<i class="tline" style="bottom:calc(4.4mm + 19.6mm * {target / top * .88:.3f})"></i>'
                if isinstance(target, (int, float)) and target > 0 else "")
        bar_html = []
        fmt = series_fmt(vals)
        for r in rows:
            v = r.get("value")
            h = (v / top * 88) if isinstance(v, (int, float)) and v > 0 else 2
            bar_html.append(f'<div class="sb" style="height:{h:.0f}%"><span>{fmt(v)}</span><em>{esc(r.get("week"))}</em></div>')
        trs = "".join(f'<tr><td>{esc(r.get("week"))}</td><td>{chip(r.get("status"))}</td><td>{esc(r.get("note", ""))}</td></tr>'
                      for r in rows)
        tgt = f" · 점선은 목표 {num(target)}" if isinstance(target, (int, float)) else ""
        parts.append(f"""
  <section class="box">
    <h2>최근 추이 <small>{esc(hist.get("title", ""))}{tgt}</small></h2>
    <div class="tgrid">
      <div class="sales num">{line}{"".join(bar_html)}</div>
      <table class="num"><tr><th>주차</th><th>상태</th><th>비고</th></tr>{trs}</table>
    </div>
  </section>""")

    parts.append(f'<footer><span>{esc(d.get("source", "출처: 주간 업무 보고, 합계·달성률은 재계산"))}</span>'
                 f'<span>weekly-report-summary</span></footer>')
    title = esc(f'주간 요약 {d.get("org", "")} {d.get("period", "")}')
    return HTML_HEAD.replace("{title}", title) + "\n".join(parts) + "\n</div>\n</body>\n</html>\n"


HTML_HEAD = """<!doctype html>
<html lang="ko">
<head>
<meta charset="utf-8">
<title>{title}</title>
<style>
  :root{ --ink:#16202e; --ink2:#4a5667; --mute:#7b8696; --line:#dfe4ea; --paper:#fff; --panel:#f4f6f9;
    --brand:#1d4f6e; --brand-soft:#e4eef5; --ok:#1f7a4d; --ok-soft:#e3f3ea; --warn:#a15c00; --warn-soft:#fdf0d9;
    --bad:#b3261e; --bad-soft:#fbe5e3 }
  @page{ size:A4; margin:0 }
  *{ box-sizing:border-box }
  html,body{ margin:0; padding:0 }
  body{ font-family:'Noto Sans CJK KR','Noto Sans KR','Malgun Gothic','Apple SD Gothic Neo','NanumGothic',sans-serif;
    color:var(--ink); background:var(--paper); font-size:8.6pt; line-height:1.45;
    -webkit-print-color-adjust:exact; print-color-adjust:exact }
  .page{ width:210mm; min-height:297mm; padding:12mm 13mm 10mm; display:flex; flex-direction:column; gap:3mm }
  h1,h2,p,ul{ margin:0; padding:0 } ul{ list-style:none }
  .num{ font-variant-numeric:tabular-nums } .mute{ color:var(--mute) }
  header{ display:flex; justify-content:space-between; align-items:flex-end; gap:8mm; padding-bottom:3.2mm; border-bottom:1.6px solid var(--ink) }
  .eyebrow{ font-size:7.4pt; letter-spacing:.14em; color:var(--mute) }
  h1{ font-size:19pt; font-weight:700; line-height:1.2; margin-top:1mm }
  .period{ color:var(--ink2); font-size:9pt; margin-top:.6mm }
  .status{ text-align:right; max-width:80mm }
  .status p{ color:var(--ink2); font-size:7.8pt; margin-top:1.4mm }
  .pill{ display:inline-block; padding:1.2mm 4mm; border-radius:99px; font-weight:700; font-size:10.5pt }
  .pill.ok{ background:var(--ok-soft); color:var(--ok) } .pill.warn{ background:var(--warn-soft); color:var(--warn) }
  .pill.bad{ background:var(--bad-soft); color:var(--bad) } .pill.mute{ background:var(--panel); color:var(--ink2) }
  h2{ font-size:9.4pt; font-weight:700; margin-bottom:1.6mm }
  h2 small{ font-weight:400; color:var(--mute); font-size:7.4pt; margin-left:1.6mm }
  .decide{ background:var(--warn-soft); border:1px solid #efc98a; border-radius:2mm; padding:3mm 3.6mm }
  .decide.calm{ background:var(--panel); border-color:var(--line) }
  .decide li{ display:flex; gap:2.4mm; padding:.7mm 0 }
  .decide .tag{ flex:none; font-size:7pt; font-weight:700; color:var(--warn); border:1px solid #d9a550; border-radius:1mm; padding:0 1.6mm; height:4.4mm; line-height:4.2mm; margin-top:.5mm }
  .kpis{ display:grid; gap:3mm }
  .kpi{ border:1px solid var(--line); border-radius:2mm; padding:2.8mm 3.2mm }
  .kpi.flag{ border-color:#e7a7a2; background:#fff8f7 }
  .kpi .label{ font-size:7.6pt; color:var(--mute) }
  .kpi .big{ font-size:15pt; font-weight:700; line-height:1.25; margin-top:.8mm }
  .kpi .big s{ font-size:9pt; font-weight:400; color:var(--mute); margin-right:1.4mm }
  .kpi .sub{ font-size:7.6pt; color:var(--ink2); margin-top:.8mm }
  .chip{ display:inline-block; font-size:7pt; font-weight:700; padding:0 1.8mm; border-radius:99px; line-height:4.4mm; height:4.4mm; white-space:nowrap }
  .chip.ok{ background:var(--ok-soft); color:var(--ok) } .chip.warn{ background:var(--warn-soft); color:var(--warn) }
  .chip.bad{ background:var(--bad-soft); color:var(--bad) } .chip.mute{ background:var(--panel); color:var(--ink2) }
  .two{ display:grid; grid-template-columns:1fr 1fr; gap:4mm }
  .box{ border:1px solid var(--line); border-radius:2mm; padding:3mm 3.4mm }
  .none{ color:var(--mute); font-size:8pt }
  .prog{ padding:1mm 0 }
  .prog .row{ display:flex; justify-content:space-between; gap:2mm; font-size:8pt }
  .bar{ position:relative; height:2.6mm; background:var(--panel); border-radius:1.3mm; margin:1mm 0 .8mm }
  .bar i{ position:absolute; left:0; top:0; bottom:0; border-radius:1.3mm; background:var(--brand) }
  .bar b{ position:absolute; top:-.7mm; bottom:-.7mm; width:1.4px; background:var(--ink) }
  .note{ font-size:7.4pt; color:var(--mute) }
  .mini{ display:flex; align-items:flex-end; gap:3mm; height:12mm; margin:4.6mm 0 5.2mm }
  .mb{ flex:1; position:relative; background:var(--warn-soft); border:1px solid #efc98a; border-bottom:0; border-radius:1mm 1mm 0 0 }
  .mb:last-child{ background:#f6d89c }
  .mb span,.sb span{ position:absolute; top:-4.2mm; left:0; right:0; text-align:center; font-size:7.8pt; font-weight:700 }
  .mb em,.sb em{ position:absolute; bottom:-4.4mm; left:0; right:0; text-align:center; font-style:normal; font-size:7pt; color:var(--mute) }
  table{ width:100%; border-collapse:collapse; font-size:8pt }
  th{ text-align:left; font-weight:500; color:var(--mute); font-size:7.2pt; padding:1mm 2mm; border-bottom:1px solid var(--line) }
  td{ padding:1.5mm 2mm; border-bottom:1px solid var(--line); vertical-align:top }
  tr:last-child td{ border-bottom:0 }
  .list li{ display:flex; gap:2mm; padding:.6mm 0 }
  .list .n{ flex:none; width:4.2mm; height:4.2mm; border-radius:50%; background:var(--brand-soft); color:var(--brand); font-size:7pt; font-weight:700; text-align:center; line-height:4.2mm; margin-top:.4mm }
  .list .n.bad{ background:var(--bad-soft); color:var(--bad) }
  .tgrid{ display:grid; grid-template-columns:62mm 1fr; gap:6mm; align-items:end }
  .sales{ position:relative; display:flex; align-items:flex-end; gap:4mm; height:24mm; padding-bottom:4.4mm; margin-top:4mm }
  .sb{ flex:1; position:relative; background:var(--brand-soft); border:1px solid #a9c4d6; border-bottom:0; border-radius:1mm 1mm 0 0 }
  .sb:last-of-type{ background:var(--brand); border-color:var(--brand) }
  .tline{ position:absolute; left:0; right:0; border-top:1.4px dashed #e08a00; z-index:2 }
  footer{ margin-top:auto; display:flex; justify-content:space-between; font-size:6.8pt; color:var(--mute); border-top:1px solid var(--line); padding-top:2mm }
</style>
</head>
<body>
<div class="page">"""


def korean_font_available():
    if shutil.which("fc-list"):
        try:
            out = subprocess.run(["fc-list", ":lang=ko", "family"], capture_output=True, text=True, timeout=20).stdout
            if out.strip():
                return True
        except (OSError, subprocess.SubprocessError):
            pass
    return any(os.path.exists(p) for p in FONT_FILES)


def render_playwright(html_path, pdf_path):
    from playwright.sync_api import sync_playwright
    with sync_playwright() as p:
        b = p.chromium.launch()
        pg = b.new_page(viewport={"width": 794, "height": A4_PX})
        pg.goto("file:///" + os.path.abspath(html_path).replace("\\", "/").lstrip("/"))
        pg.wait_for_timeout(300)
        height = pg.evaluate("document.querySelector('.page').getBoundingClientRect().height")
        pg.pdf(path=pdf_path, format="A4", print_background=True, prefer_css_page_size=True)
        b.close()
    return 1 if height <= A4_PX + 2 else 2


def render_weasyprint(html_path, pdf_path):
    from weasyprint import HTML
    doc = HTML(filename=html_path).render()
    doc.write_pdf(pdf_path)
    return len(doc.pages)


def main(argv):
    args = [a for a in argv if not a.startswith("--")]
    if len(args) != 2:
        print(__doc__)
        return 1
    src, pdf_path = args
    with open(src, encoding="utf-8") as f:
        data = json.load(f)
    html_path = os.path.splitext(pdf_path)[0] + ".html"
    os.makedirs(os.path.dirname(os.path.abspath(pdf_path)), exist_ok=True)
    with open(html_path, "w", encoding="utf-8") as f:
        f.write(build_html(data))

    def fallback(reason):
        print(f"[HTML 대체 출력] {reason}")
        print(f"HTML: {html_path}")
        print("브라우저에서 열고 인쇄 → 'PDF로 저장'(A4, 여백 없음, 배경 그래픽 켜기)을 고르면 PDF가 됩니다.")
        return 2

    if "--html-only" in argv:
        return fallback("--html-only 옵션")
    if not korean_font_available():
        return fallback("한글 폰트를 찾지 못해 PDF를 만들지 않았습니다 (글자 깨짐 방지).")

    pages, errors = None, []
    for name, fn in (("Playwright", render_playwright), ("WeasyPrint", render_weasyprint)):
        try:
            pages = fn(html_path, pdf_path)
            print(f"PDF: {pdf_path} ({name})")
            break
        except Exception as e:  # 도구가 없거나 실행 실패 → 다음 도구
            errors.append(f"{name}: {type(e).__name__}: {str(e).splitlines()[0] if str(e) else ''}")
    if pages is None:
        return fallback("PDF 도구를 쓸 수 없습니다. " + " / ".join(errors))

    os.remove(html_path)
    if pages > 1:
        print("[한 장 초과] 내용이 A4 한 장을 넘습니다. 중요도가 낮은 항목부터 줄여 다시 실행하세요.")
        return 3
    print("A4 한 장 확인")
    return 0


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    sys.exit(main(sys.argv[1:]))
