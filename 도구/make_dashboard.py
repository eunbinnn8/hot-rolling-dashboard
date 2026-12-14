"""생산·품질 엑셀을 읽어 기준일 하루치 현황을 집계하고 docs/index.html 을 만든다.

사용법: python 도구/make_dashboard.py 2026-11-24

지표 정의와 이상값 규칙은 prd.md 4·6절을 따른다.
데이터/ 는 읽기 전용으로만 연다.
"""
import html
import sys
from collections import Counter, defaultdict
from datetime import date
from pathlib import Path

import openpyxl

ROOT = Path(__file__).resolve().parent.parent
DATA = ROOT / "데이터"
OUT = ROOT / "docs" / "index.html"

F_PROD = "생산실적_2026-11.xlsx"
F_QUAL = "품질검사_2026-11.xlsx"
QUAL_SHEET = "검사결과"
F_DEFECT = "불량이력_2026-11.xlsx"
F_LIMIT = "관리기준.xlsx"

OVER_RATIO = 1.5  # 로트 달성률 150% 초과는 이상값


# ---------------------------------------------------------------- 읽기
def read_sheet(filename, sheet=None):
    """엑셀 시트를 {헤더: 값} 딕셔너리 목록으로 읽는다(읽기 전용)."""
    wb = openpyxl.load_workbook(DATA / filename, read_only=True, data_only=True)
    try:
        ws = wb[sheet] if sheet else wb.worksheets[0]
        rows = ws.iter_rows(values_only=True)
        header = [str(h).strip() if h is not None else "" for h in next(rows)]
        out = []
        for excel_row, values in enumerate(rows, start=2):
            if all(v is None for v in values):
                continue
            rec = dict(zip(header, values))
            rec["_행"] = excel_row
            out.append(rec)
        return out
    finally:
        wb.close()


def text(v):
    return "" if v is None else str(v).strip()


def is_number(v):
    return isinstance(v, (int, float)) and not isinstance(v, bool)


def ratio(num, den):
    return num / den * 100 if den else None


# ---------------------------------------------------------------- 집계
def aggregate(base_day):
    prod_all = read_sheet(F_PROD)
    qual_all = read_sheet(F_QUAL, QUAL_SHEET)
    defect_all = read_sheet(F_DEFECT)
    limits = {text(r["라인"]): r for r in read_sheet(F_LIMIT)}

    prod = [r for r in prod_all if text(r["일자"]) == base_day]
    if not prod:
        days = sorted({text(r["일자"]) for r in prod_all})
        raise SystemExit(f"오류: 생산실적에 {base_day} 데이터가 없습니다. "
                         f"있는 날짜: {days[0]} ~ {days[-1]}")

    checks = []      # 데이터 확인 필요 목록
    excluded = set()  # 합계에서 뺀 로트

    def flag(kind, rec, detail, exclude, label=None):
        checks.append({"유형": kind, "파일": rec.get("_파일"), "행": rec["_행"],
                       "라인": text(rec.get("라인")), "로트번호": text(rec.get("로트번호")),
                       "내용": detail,
                       "합계": label or ("제외" if exclude else "포함")})
        if exclude:
            excluded.add(text(rec.get("로트번호")))

    for r in prod_all:
        r["_파일"] = F_PROD
    for r in qual_all:
        r["_파일"] = F_QUAL
    for r in defect_all:
        r["_파일"] = F_DEFECT

    # --- 생산실적 행 단위 이상값
    lot_count = Counter(text(r["로트번호"]) for r in prod_all)
    for r in prod:
        lot = text(r["로트번호"])
        plan, qty = r["계획량(톤)"], r["생산량(톤)"]
        if lot_count[lot] > 1:
            flag("같은 로트 중복", r, f"생산실적에 {lot_count[lot]}회 등장", True)
        if qty is None or text(qty) == "":
            flag("생산량 빈칸", r, f"계획량 {plan}, 생산량 빈칸", True)
        elif not is_number(qty) or qty < 0:
            flag("생산량 비정상", r, f"생산량 {qty!r}", True)
        if not is_number(plan) or plan <= 0:
            flag("계획량 비정상", r, f"계획량 {plan!r}", True)
        elif is_number(qty) and qty >= 0 and qty / plan > OVER_RATIO:
            flag("달성률 150% 초과", r,
                 f"계획량 {plan}, 생산량 {qty} (달성률 {qty / plan * 100:,.1f}%)", True)
        if text(r["라인"]) not in limits:
            flag("관리기준 없는 라인", r, f"라인 {text(r['라인'])!r}", False)

    valid = [r for r in prod if text(r["로트번호"]) not in excluded]
    valid_lots = {text(r["로트번호"]): text(r["라인"]) for r in valid}

    # --- 품질검사 연결
    qual_by_lot = defaultdict(list)
    for q in qual_all:
        qual_by_lot[text(q["로트번호"])].append(q)
    qual_lots = {}  # 유효 로트 -> 판정
    for r in valid:
        lot = text(r["로트번호"])
        qs = qual_by_lot.get(lot, [])
        if not qs:
            flag("품질검사 누락", r, "검사결과 시트에 로트 없음 (합격률 분모에서 빠짐)", False)
        elif len(qs) > 1:
            flag("검사결과 중복", qs[0] | {"라인": r["라인"]},
                 f"검사결과에 {len(qs)}회 등장 (합격률에서 빠짐)", False)
        elif text(qs[0]["판정"]) not in ("합격", "불합격"):
            flag("판정값 비정상", qs[0] | {"라인": r["라인"]},
                 f"판정 {qs[0]['판정']!r} (합격률에서 빠짐)", False)
        else:
            qual_lots[lot] = text(qs[0]["판정"])

    # --- 불량이력 연결
    prod_lots = {text(r["로트번호"]) for r in prod_all}
    defect_by_lot = defaultdict(float)
    for d in defect_all:
        lot = text(d["로트번호"])
        if lot not in prod_lots:
            if text(d["발생일시"])[:10] == base_day:
                flag("생산에 없는 로트", d, "불량이력 로트가 생산실적에 없음", False, "집계 안 됨")
            continue
        if lot not in valid_lots:
            continue
        w = d["불량중량(톤)"]
        if not is_number(w) or w < 0:
            flag("불량중량 비정상", d, f"불량중량 {w!r} (합계에서 빠짐)", False)
            continue
        if text(d["라인"]) != valid_lots[lot]:
            flag("라인 불일치", d, f"불량이력 {text(d['라인'])} / 생산실적 {valid_lots[lot]}", False)
        defect_by_lot[lot] += w

    # --- 라인별·전체 지표
    line_order = list(limits) + sorted({text(r["라인"]) for r in prod} - set(limits))

    def metrics(rows):
        lots = [text(r["로트번호"]) for r in rows]
        plan = sum(r["계획량(톤)"] for r in rows)
        qty = sum(r["생산량(톤)"] for r in rows)
        inspected = [l for l in lots if l in qual_lots]
        passed = sum(1 for l in inspected if qual_lots[l] == "합격")
        dweight = sum(defect_by_lot.get(l, 0.0) for l in lots)
        return {"로트수": len(rows), "계획량": plan, "생산량": qty,
                "달성률": ratio(qty, plan), "검사수": len(inspected), "합격수": passed,
                "합격률": ratio(passed, len(inspected)), "불량중량": dweight,
                "불량률": ratio(dweight, qty),
                "비가동": sum(r["비가동(분)"] or 0 for r in rows)}

    lines = {}
    for line in line_order:
        m = metrics([r for r in valid if text(r["라인"]) == line])
        m["제외로트수"] = len({text(r["로트번호"]) for r in prod
                            if text(r["라인"]) == line and text(r["로트번호"]) in excluded})
        lines[line] = m
    total = metrics(valid)
    total["제외로트수"] = len(excluded)

    # --- 관리기준 이탈
    breaches = []
    for line, m in lines.items():
        lim = limits.get(line)
        if not lim:
            continue
        if m["달성률"] is not None and m["달성률"] < lim["목표달성률(%)"]:
            breaches.append({"라인": line, "항목": "달성률", "값": m["달성률"],
                             "기준": f"{lim['목표달성률(%)']}% 이상", "로트번호": ""})
        if m["합격률"] is not None and m["합격률"] < lim["목표합격률(%)"]:
            breaches.append({"라인": line, "항목": "합격률", "값": m["합격률"],
                             "기준": f"{lim['목표합격률(%)']}% 이상", "로트번호": ""})
        if m["불량률"] is not None and m["불량률"] > lim["불량률관리한계(%)"]:
            breaches.append({"라인": line, "항목": "불량률", "값": m["불량률"],
                             "기준": f"{lim['불량률관리한계(%)']}% 이하", "로트번호": ""})
    for r in prod:  # 비가동 사유 누락은 원본 행 기준(제외 로트 포함)
        lim = limits.get(text(r["라인"]))
        if lim and is_number(r["비가동(분)"]) and r["비가동(분)"] >= lim["비가동사유필수(분)"] \
                and not text(r["비가동사유"]):
            breaches.append({"라인": text(r["라인"]), "항목": "비가동사유 누락",
                             "값": r["비가동(분)"],
                             "기준": f"{lim['비가동사유필수(분)']}분 이상이면 사유 필수",
                             "로트번호": text(r["로트번호"])})

    return {"기준일": base_day, "전체": total, "라인별": lines,
            "관리기준이탈": breaches, "데이터확인필요": checks, "관리기준": limits}


# ---------------------------------------------------------------- 출력
def fmt(v, unit=""):
    if v is None:
        return "-"
    if isinstance(v, float):
        return f"{v:,.1f}{unit}"
    if is_number(v):
        return f"{v:,}{unit}"
    return f"{v}{unit}"


def print_report(res):
    print(f"기준일: {res['기준일']}")
    t = res["전체"]
    print(f"[전체] 생산량 {fmt(t['생산량'], '톤')} | 달성률 {fmt(t['달성률'], '%')} | "
          f"합격률 {fmt(t['합격률'], '%')} | 불량률 {fmt(t['불량률'], '%')} | "
          f"합계 제외 {t['제외로트수']}로트")
    print("\n[라인별]")
    cols = ["로트수", "제외로트수", "계획량", "생산량", "달성률", "검사수", "합격수",
            "합격률", "불량중량", "불량률", "비가동"]
    print("라인\t" + "\t".join(cols))
    for line, m in res["라인별"].items():
        print(line + "\t" + "\t".join(fmt(m[c]) for c in cols))
    print("\n[관리기준 이탈]")
    for b in res["관리기준이탈"] or [{"라인": "없음"}]:
        print("  " + " | ".join(fmt(v) for v in b.values()))
    print("\n[데이터 확인 필요]")
    for c in res["데이터확인필요"] or [{"유형": "없음"}]:
        print("  " + " | ".join(fmt(v) for v in c.values()))


# ---------------------------------------------------------------- HTML
def esc(v):
    return html.escape(fmt(v) if not isinstance(v, str) else v)


def uniform_limit(limits, key):
    """모든 라인의 기준값이 같으면 그 값, 다르면 None."""
    vals = {lim[key] for lim in limits.values()}
    return vals.pop() if len(vals) == 1 else None


def nice_step(span):
    for step in (1, 2, 5, 10, 20, 25, 50, 100, 200, 500, 1000):
        if span / step <= 6:
            return step
    return span / 5


def bar_chart(title, items, unit, ref=None, ref_name="", higher_is_good=True):
    """가로 막대 SVG. items = [(라인, 값, 기준값)], ref = 공통 기준선 값."""
    left, right, top, row_h, bar_h = 96, 56, 34, 46, 20
    width = 500
    plot_w = width - left - right
    vals = [v for _, v, _ in items if v is not None]
    vmax = max(vals + [ref or 0, 0.0001])
    step = nice_step(vmax * 1.1)
    dmax = step * (int(vmax * 1.08 // step) + 1)
    height = top + row_h * len(items) + 26

    def x(v):
        return left + plot_w * v / dmax

    p = [f'<svg viewBox="0 0 {width} {height}" role="img" aria-label="{esc(title)}" '
         f'class="chart">']
    # 격자·눈금
    t = 0
    while t <= dmax + 1e-9:
        xx = x(t)
        p.append(f'<line class="grid" x1="{xx:.1f}" y1="{top - 6}" x2="{xx:.1f}" '
                 f'y2="{height - 22}"/>')
        p.append(f'<text class="tick" x="{xx:.1f}" y="{height - 6}" '
                 f'text-anchor="middle">{t:g}{unit}</text>')
        t += step
    p.append(f'<line class="axis" x1="{left}" y1="{top - 6}" x2="{left}" y2="{height - 22}"/>')
    # 막대
    for i, (name, v, lim) in enumerate(items):
        y = top + i * row_h + (row_h - bar_h) / 2
        bad = (v is not None and lim is not None
               and (v < lim if higher_is_good else v > lim))
        status = ("⚠ 기준 미달" if higher_is_good else "⚠ 기준 초과") if bad else ""
        tip = f"{name}: {fmt(v)}{unit}" + (f" (기준 {lim}{unit})" if lim is not None else "")
        if status:
            tip += f" — {status}"
        p.append(f'<g><title>{esc(tip)}</title>')
        label_y = y + bar_h / 2 + (0 if not status else -5)
        p.append(f'<text class="row" x="{left - 10}" y="{label_y:.1f}" text-anchor="end" '
                 f'dominant-baseline="middle">{esc(name)}</text>')
        if status:
            p.append(f'<text class="row-status" x="{left - 10}" y="{label_y + 14:.1f}" '
                     f'text-anchor="end" dominant-baseline="middle">{esc(status)}</text>')
        if v is None:
            p.append(f'<text class="val" x="{left + 6}" y="{y + bar_h / 2:.1f}" '
                     f'dominant-baseline="middle">값 없음</text></g>')
            continue
        w = max(x(v) - left, 0)
        r = min(4, w / 2)
        x0, x1, y1 = left, left + w, y + bar_h
        d = (f"M{x0:.1f},{y:.1f} H{x1 - r:.1f} Q{x1:.1f},{y:.1f} {x1:.1f},{y + r:.1f} "
             f"V{y1 - r:.1f} Q{x1:.1f},{y1:.1f} {x1 - r:.1f},{y1:.1f} H{x0:.1f} Z")
        p.append(f'<path class="{"bar bad" if bad else "bar"}" d="{d}"/>')
        p.append(f'<rect class="hit" x="{left}" y="{y - 8:.1f}" width="{plot_w}" '
                 f'height="{bar_h + 16}"/>')
        p.append(f'<text class="val" x="{x1 + 6:.1f}" y="{y + bar_h / 2:.1f}" '
                 f'dominant-baseline="middle">{fmt(v)}{unit}</text></g>')
    # 기준선 (막대 위)
    if ref is not None:
        xr = x(ref)
        p.append(f'<line class="ref" x1="{xr:.1f}" y1="{top - 10}" x2="{xr:.1f}" '
                 f'y2="{height - 22}"/>')
        p.append(f'<text class="ref-label" x="{xr:.1f}" y="{top - 16}" '
                 f'text-anchor="middle">{esc(ref_name)} {ref:g}{unit}</text>')
    p.append("</svg>")
    return (f'<figure class="panel"><figcaption>{esc(title)}</figcaption>'
            + "".join(p) + "</figure>")


CSS = """
:root{color-scheme:light;--page:#f9f9f9;--surface:#fff;--ink:#191919;--ink2:#666;
--grid:#e7e7e7;--axis:#c2c2c2;--border:rgba(11,11,11,.10);--series:#257de0;
--critical:#dc3c3d;--crit-bg:#fdecec;--warn:#fbb315;--warn-bg:#fff6dd;--warn-ink:#7a5200;
--good:#006c10}
@media (prefers-color-scheme:dark){:root{color-scheme:dark;--page:#0b0b0b;--surface:#191919;
--ink:#efefef;--ink2:#9c9c9c;--grid:#303030;--axis:#474747;--border:rgba(255,255,255,.10);
--series:#338ced;--crit-bg:#3a1a1a;--warn-bg:#3a2f12;--warn-ink:#fbd27a;--good:#53c556}}
*{box-sizing:border-box}
body{margin:0;background:var(--page);color:var(--ink);
font-family:system-ui,-apple-system,"Segoe UI","Malgun Gothic",sans-serif;line-height:1.5}
main{max-width:1080px;margin:0 auto;padding:28px 20px 48px}
header h1{font-size:22px;margin:0 0 4px}
header p{margin:0;color:var(--ink2)}
h2{font-size:17px;margin:32px 0 10px}
.alert{margin:18px 0 0;padding:14px 16px;border-radius:8px;background:var(--warn-bg);
border:2px solid var(--warn);color:var(--warn-ink);font-weight:600}
.alert a{color:inherit}
.cards{display:grid;grid-template-columns:repeat(4,1fr);gap:12px;margin-top:18px}
.card{background:var(--surface);border:1px solid var(--border);border-radius:10px;padding:16px}
.card .label{color:var(--ink2);font-size:14px}
.card .value{font-size:34px;font-weight:600;margin:2px 0}
.card .sub{font-size:13px;color:var(--ink2)}
.card .sub.bad{color:var(--critical);font-weight:600}
.panel{background:var(--surface);border:1px solid var(--border);border-radius:10px;
padding:14px 16px;margin:0}
.panel figcaption{font-weight:600;margin-bottom:4px}
.charts{display:grid;grid-template-columns:1fr 1fr;gap:12px}
.chart{width:100%;height:auto;display:block;font-size:13px}
.chart .grid{stroke:var(--grid);stroke-width:1}
.chart .axis{stroke:var(--axis);stroke-width:1}
.chart .tick{fill:var(--ink2);font-variant-numeric:tabular-nums;font-size:12px}
.chart .row{fill:var(--ink)}
.chart .row-status{fill:var(--critical);font-size:11px;font-weight:600}
.chart .val{fill:var(--ink);font-variant-numeric:tabular-nums;stroke:var(--surface);
stroke-width:4px;stroke-linejoin:round;paint-order:stroke}
.chart .bar{fill:var(--series)}
.chart .bar.bad{fill:var(--critical)}
.chart .hit{fill:transparent}
.chart g:hover .bar{opacity:.8}
.chart .ref{stroke:var(--ink2);stroke-width:1.5;stroke-dasharray:6 4}
.chart .ref-label{fill:var(--ink2);font-size:12px}
.tablewrap{overflow-x:auto;background:var(--surface);border:1px solid var(--border);
border-radius:10px}
table{border-collapse:collapse;width:100%;font-size:14px}
th,td{padding:8px 10px;border-bottom:1px solid var(--grid);text-align:left;white-space:nowrap}
th{color:var(--ink2);font-weight:600}
td.num,th.num{text-align:right;font-variant-numeric:tabular-nums}
tr.total td{font-weight:600;border-top:2px solid var(--axis)}
td.bad{color:var(--critical);font-weight:600;background:var(--crit-bg)}
tr.check td{background:var(--warn-bg)}
.badge{display:inline-block;padding:1px 8px;border-radius:999px;font-size:12px;font-weight:600;
background:var(--warn);color:#0b0b0b}
.badge.crit{background:var(--critical);color:#fff}
.note{color:var(--ink2);font-size:13px;margin:8px 0 0}
footer{margin-top:36px;color:var(--ink2);font-size:12px}
@media (max-width:760px){.cards{grid-template-columns:1fr 1fr}.charts{grid-template-columns:1fr}}
"""


def render_html(res):
    t, lines, limits = res["전체"], res["라인별"], res["관리기준"]
    checks, breaches = res["데이터확인필요"], res["관리기준이탈"]
    g_ach = uniform_limit(limits, "목표달성률(%)")
    g_pass = uniform_limit(limits, "목표합격률(%)")
    g_def = uniform_limit(limits, "불량률관리한계(%)")

    def card(label, value, unit, sub="", bad=False):
        return (f'<div class="card"><div class="label">{esc(label)}</div>'
                f'<div class="value">{esc(fmt(value))}<small>{esc(unit)}</small></div>'
                f'<div class="sub{" bad" if bad else ""}">{esc(sub)}</div></div>')

    def target_sub(v, lim, higher_is_good, word):
        if lim is None or v is None:
            return "", False
        bad = v < lim if higher_is_good else v > lim
        if bad:
            return f"⚠ {word} {lim}% {'미달' if higher_is_good else '초과'}", True
        return f"{word} {lim}% {'이상' if higher_is_good else '이하'}", False

    s_ach = target_sub(t["달성률"], g_ach, True, "목표")
    s_pass = target_sub(t["합격률"], g_pass, True, "목표")
    s_def = target_sub(t["불량률"], g_def, False, "한계")
    cards = "".join([
        card("전체 생산량", t["생산량"], "톤", f"계획 {fmt(t['계획량'])}톤 · {t['로트수']}로트"),
        card("달성률", t["달성률"], "%", *s_ach),
        card("합격률", t["합격률"], "%", *s_pass),
        card("불량률", t["불량률"], "%", *s_def),
    ])

    alert = ""
    if checks:
        alert = (f'<div class="alert" role="alert">⚠ 데이터 확인 필요 {len(checks)}건 — '
                 f'이상값 {t["제외로트수"]}로트는 합계에서 제외했습니다. '
                 f'<a href="#checks">아래 목록</a>에서 원래 값을 확인하세요.</div>')

    # 라인별 표
    def cell(v, lim=None, higher_is_good=True, unit=""):
        bad = v is not None and lim is not None and (v < lim if higher_is_good else v > lim)
        return f'<td class="num{" bad" if bad else ""}">{"⚠ " if bad else ""}{esc(fmt(v))}{unit}</td>'

    head = ("<tr><th>라인</th><th class='num'>로트</th><th class='num'>합계 제외</th>"
            "<th class='num'>계획량(톤)</th><th class='num'>생산량(톤)</th>"
            "<th class='num'>달성률(%)</th><th class='num'>검사 로트</th>"
            "<th class='num'>합격률(%)</th><th class='num'>불량중량(톤)</th>"
            "<th class='num'>불량률(%)</th><th class='num'>비가동(분)</th></tr>")
    body = []
    for name, m in list(lines.items()) + [("전체", t)]:
        lim = limits.get(name, {})
        excl = m["제외로트수"]
        body.append(
            f'<tr class="{"total" if name == "전체" else ""}"><td>{esc(name)}</td>'
            + cell(m["로트수"])
            + (f'<td class="num"><span class="badge">{excl}</span></td>' if excl
               else '<td class="num">0</td>')
            + cell(m["계획량"]) + cell(m["생산량"])
            + cell(m["달성률"], lim.get("목표달성률(%)"))
            + f'<td class="num">{m["합격수"]} / {m["검사수"]}</td>'
            + cell(m["합격률"], lim.get("목표합격률(%)"))
            + cell(m["불량중량"])
            + cell(m["불량률"], lim.get("불량률관리한계(%)"), higher_is_good=False)
            + cell(m["비가동"]) + "</tr>")
    line_table = f'<div class="tablewrap"><table>{head}{"".join(body)}</table></div>'

    # 차트
    ach_items = [(n, m["달성률"], limits.get(n, {}).get("목표달성률(%)")) for n, m in lines.items()]
    def_items = [(n, m["불량률"], limits.get(n, {}).get("불량률관리한계(%)"))
                 for n, m in lines.items()]
    charts = ('<div class="charts">'
              + bar_chart("라인별 달성률", ach_items, "%", g_ach, "목표", True)
              + bar_chart("라인별 불량률", def_items, "%", g_def, "한계", False)
              + "</div>")

    # 관리기준 이탈
    if breaches:
        rows = "".join(
            f'<tr><td>{esc(b["라인"])}</td><td><span class="badge crit">⚠ {esc(b["항목"])}</span></td>'
            f'<td>{esc(b["로트번호"])}</td>'
            f'<td class="num">{esc(fmt(b["값"]))}{"분" if b["항목"] == "비가동사유 누락" else "%"}</td>'
            f'<td>{esc(b["기준"])}</td></tr>' for b in breaches)
        breach_html = ('<div class="tablewrap"><table><tr><th>라인</th><th>항목</th><th>로트번호</th>'
                       f'<th class="num">값</th><th>기준</th></tr>{rows}</table></div>')
    else:
        breach_html = '<p class="note">이탈 없음</p>'

    # 데이터 확인 필요
    if checks:
        rows = "".join(
            f'<tr class="check"><td><span class="badge">⚠ {esc(c["유형"])}</span></td>'
            f'<td>{esc(c["라인"])}</td><td>{esc(c["로트번호"])}</td><td>{esc(c["내용"])}</td>'
            f'<td>{esc(c["합계"])}</td><td>{esc(c["파일"])} {c["행"]}행</td></tr>' for c in checks)
        check_html = ('<div class="tablewrap"><table><tr><th>유형</th><th>라인</th><th>로트번호</th>'
                      '<th>원래 값</th><th>합계</th><th>위치</th></tr>'
                      f'{rows}</table></div>'
                      '<p class="note">값은 고치지 않고 원본 그대로 보여 줍니다. '
                      '원본 파일에서 확인이 필요합니다.</p>')
    else:
        check_html = '<p class="note">없음</p>'

    day = esc(res["기준일"])
    return f"""<!DOCTYPE html>
<html lang="ko">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>열연 일일 생산·품질 현황 {day}</title>
<style>{CSS}</style>
</head>
<body>
<main>
<header>
<h1>열연 일일 생산·품질 현황</h1>
<p>기준일 <strong>{day}</strong> · 가상 데이터로 만든 예시입니다</p>
</header>
{alert}
<section class="cards">{cards}</section>
<h2>라인별 현황</h2>
{line_table}
<p class="note">달성률 = 생산량÷계획량, 합격률 = 합격 로트÷검사 로트, 불량률 = 불량중량÷생산량.
품질검사·불량이력은 로트번호로 생산일에 연결했습니다. 합계 제외 로트는 모든 지표에서 빠집니다.</p>
<h2>라인별 달성률 · 불량률</h2>
{charts}
<h2>관리기준 이탈</h2>
{breach_html}
<h2 id="checks">⚠ 데이터 확인 필요</h2>
{check_html}
<footer>python 도구/make_dashboard.py {day} 로 생성 · 원본: {esc(F_PROD)}, {esc(F_QUAL)}({esc(QUAL_SHEET)}), {esc(F_DEFECT)}, {esc(F_LIMIT)}</footer>
</main>
</body>
</html>
"""


def main(argv):
    if len(argv) != 2:
        raise SystemExit("사용법: python 도구/make_dashboard.py YYYY-MM-DD")
    try:
        base_day = date.fromisoformat(argv[1]).isoformat()
    except ValueError:
        raise SystemExit(f"오류: 날짜 형식이 아닙니다: {argv[1]!r} (예: 2026-11-24)")
    res = aggregate(base_day)
    print_report(res)
    OUT.parent.mkdir(parents=True, exist_ok=True)
    OUT.write_text(render_html(res), encoding="utf-8")
    print(f"\n생성: {OUT.relative_to(ROOT)}")
    return res


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    main(sys.argv)
