"""생산·품질 엑셀을 읽어 기준일 하루치 현황을 집계하고 docs/index.html 을 만든다.

사용법: python 도구/make_dashboard.py 2026-11-24

지표 정의와 이상값 규칙은 prd.md 4·6절을 따른다.
데이터/ 는 읽기 전용으로만 연다.
화면의 모든 수치는 여기(파이썬)에서 계산·서식화한다. HTML 안의 스크립트는
보이기/숨기기·강조·툴팁만 하고 계산하지 않는다.
"""
import html
import json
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
ALL = "전체"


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
    defect_rows = defaultdict(list)   # 로트 -> 불량 기록(툴팁용, 제외 로트 포함)
    counted_defects = []              # 집계에 들어간 불량 기록
    for d in defect_all:
        lot = text(d["로트번호"])
        if lot not in prod_lots:
            if text(d["발생일시"])[:10] == base_day:
                flag("생산에 없는 로트", d, "불량이력 로트가 생산실적에 없음", False, "집계 안 됨")
            continue
        defect_rows[lot].append(d)
        if lot not in valid_lots:
            continue
        w = d["불량중량(톤)"]
        if not is_number(w) or w < 0:
            flag("불량중량 비정상", d, f"불량중량 {w!r} (합계에서 빠짐)", False)
            continue
        if text(d["라인"]) != valid_lots[lot]:
            flag("라인 불일치", d, f"불량이력 {text(d['라인'])} / 생산실적 {valid_lots[lot]}", False)
        defect_by_lot[lot] += w
        counted_defects.append(d)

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

    # --- 불량유형별 불량중량 (집계에 들어간 기록만, 범위별)
    defect_types = {}
    for scope in [ALL] + line_order:
        acc = {}
        for d in counted_defects:
            line = valid_lots[text(d["로트번호"])]
            if scope != ALL and line != scope:
                continue
            k = text(d["불량유형"])
            a = acc.setdefault(k, {"유형": k, "불량중량": 0.0, "건수": 0, "로트": []})
            a["불량중량"] += d["불량중량(톤)"]
            a["건수"] += 1
            a["로트"].append(text(d["로트번호"]))
        defect_types[scope] = sorted(acc.values(), key=lambda a: (-a["불량중량"], a["유형"]))

    # --- 로트별 상세 (기준일 생산실적의 모든 행, 제외 로트 포함)
    checks_by_lot = defaultdict(list)
    for c in checks:
        if c["유형"] not in checks_by_lot[c["로트번호"]]:
            checks_by_lot[c["로트번호"]].append(c["유형"])
    lot_rows = []
    for r in sorted(prod, key=lambda r: (line_order.index(text(r["라인"])),
                                          text(r["로트번호"]), r["_행"])):
        lot = text(r["로트번호"])
        plan, qty = r["계획량(톤)"], r["생산량(톤)"]
        qs = qual_by_lot.get(lot, [])
        lot_rows.append({
            "행": r["_행"], "라인": text(r["라인"]), "로트번호": lot,
            "강종": text(r["강종"]), "교대조": text(r["교대조"]), "근무": text(r["근무"]),
            "계획량": plan, "생산량": qty,
            "달성률": (qty / plan * 100 if is_number(qty) and is_number(plan) and plan > 0
                    else None),
            "비가동": r["비가동(분)"], "비가동사유": text(r["비가동사유"]),
            "판정": ", ".join(text(q["판정"]) for q in qs) if qs else "검사결과 없음",
            "불량": [(text(d["불량유형"]), d["불량중량(톤)"], text(d["조치"]))
                   for d in defect_rows.get(lot, [])],
            "제외": lot in excluded,
            "확인": checks_by_lot.get(lot, []),
        })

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
            "관리기준이탈": breaches, "데이터확인필요": checks, "관리기준": limits,
            "로트별": lot_rows, "불량유형별": defect_types}


# ---------------------------------------------------------------- 출력
def fmt(v, unit=""):
    if v is None:
        return "-"
    if isinstance(v, float):
        return f"{v:,.1f}{unit}"
    if is_number(v):
        return f"{v:,}{unit}"
    return f"{v}{unit}"


def fmt2(v, unit=""):
    """로트·불량 중량처럼 원본 정밀도(소수 둘째 자리)로 보일 값."""
    if v is None:
        return "빈칸"
    if is_number(v):
        return f"{v:,.2f}{unit}"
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
    print("\n[불량유형별 불량중량 - 전체]")
    for a in res["불량유형별"][ALL] or [{"유형": "없음", "불량중량": 0, "건수": 0}]:
        print(f"  {a['유형']} {fmt2(a['불량중량'])}톤 {a['건수']}건")


# ---------------------------------------------------------------- HTML 조각
def esc(v):
    return html.escape(fmt(v) if not isinstance(v, str) else v)


def tip_attr(title, rows, status=""):
    """툴팁 내용(모두 파이썬에서 서식화된 문자열)을 data-tip 속성으로."""
    data = {"t": title, "r": [[k, v] for k, v in rows], "s": status}
    return f'data-tip="{html.escape(json.dumps(data, ensure_ascii=False), quote=True)}"'


def short_line(name):
    return name.replace("열연", "")


def uniform_limit(limits, key):
    """모든 라인의 기준값이 같으면 그 값, 다르면 None."""
    vals = {lim[key] for lim in limits.values()}
    return vals.pop() if len(vals) == 1 else None


def nice_step(span):
    for step in (0.1, 0.2, 0.25, 0.5, 1, 2, 5, 10, 20, 25, 50, 100, 200, 500, 1000):
        if span / step <= 6:
            return step
    return span / 5


def axis(left, plot_w, dmax, step, top, bottom, unit):
    """세로 격자선과 아래 눈금."""
    out, t = [], 0.0
    while t <= dmax + 1e-9:
        xx = left + plot_w * t / dmax
        out.append(f'<line class="grid" x1="{xx:.1f}" y1="{top}" x2="{xx:.1f}" y2="{bottom}"/>')
        out.append(f'<text class="tick" x="{xx:.1f}" y="{bottom + 16}" '
                   f'text-anchor="middle">{t:g}{unit}</text>')
        t += step
    out.append(f'<line class="axis" x1="{left}" y1="{top}" x2="{left}" y2="{bottom}"/>')
    return out


def domain(vmax):
    vmax = max(vmax, 1e-9)
    step = nice_step(vmax * 1.1)
    return step * (int(vmax * 1.08 // step) + 1), step


def bar_path(x0, y, w, h):
    """기준선 쪽은 각지고 끝은 4px 둥근 가로 막대."""
    r = min(4, w / 2)
    x1, y1 = x0 + w, y + h
    return (f"M{x0:.1f},{y:.1f} H{x1 - r:.1f} Q{x1:.1f},{y:.1f} {x1:.1f},{y + r:.1f} "
            f"V{y1 - r:.1f} Q{x1:.1f},{y1:.1f} {x1 - r:.1f},{y1:.1f} H{x0:.1f} Z")


def figure(title, body, sub="", attrs=""):
    sub_html = f'<p class="figsub">{esc(sub)}</p>' if sub else ""
    return (f'<figure class="panel" {attrs}><figcaption>{esc(title)}</figcaption>'
            f'{sub_html}{body}</figure>')


# ---------------------------------------------------------------- 차트
def line_chart(key, title, items, unit, ref, ref_name, higher_is_good):
    """라인별 가로 막대. items = [(라인, 값, 기준값, 툴팁행[])]. 막대 클릭 = 라인 선택."""
    left, right, top, row_h, bar_h = 96, 56, 34, 46, 20
    width = 500
    plot_w = width - left - right
    vals = [v for _, v, _, _ in items if v is not None]
    dmax, step = domain(max(vals + [ref or 0]))
    height = top + row_h * len(items) + 26
    bottom = height - 22

    def x(v):
        return left + plot_w * v / dmax

    p = [f'<svg data-chart="{key}" viewBox="0 0 {width} {height}" role="group" '
         f'aria-label="{esc(title)}" class="chart">']
    p += axis(left, plot_w, dmax, step, top - 6, bottom, unit)
    for i, (name, v, lim, rows) in enumerate(items):
        y = top + i * row_h + (row_h - bar_h) / 2
        bad = (v is not None and lim is not None
               and (v < lim if higher_is_good else v > lim))
        status = ("⚠ 기준 미달" if higher_is_good else "⚠ 기준 초과") if bad else ""
        label = f"{name} {title} {fmt(v)}{unit}" + (f", {status}" if status else "")
        p.append(f'<g class="mark" data-line="{esc(name)}" data-select="{esc(name)}" '
                 f'tabindex="0" role="button" aria-label="{esc(label)}" '
                 f'{tip_attr(name, rows, status)}>')
        p.append(f'<rect class="hit" x="0" y="{y - 12:.1f}" width="{width}" height="{bar_h + 24}"/>')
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
        p.append(f'<path class="{"bar bad" if bad else "bar"}" d="{bar_path(left, y, w, bar_h)}"/>')
        p.append(f'<text class="val" x="{left + w + 6:.1f}" y="{y + bar_h / 2:.1f}" '
                 f'dominant-baseline="middle">{fmt(v)}{unit}</text></g>')
    if ref is not None:
        xr = x(ref)
        p.append(f'<line class="ref" x1="{xr:.1f}" y1="{top - 10}" x2="{xr:.1f}" y2="{bottom}"/>')
        p.append(f'<text class="ref-label" x="{xr:.1f}" y="{top - 16}" '
                 f'text-anchor="middle">{esc(ref_name)} {ref:g}{unit}</text>')
    p.append("</svg>")
    return figure(title, "".join(p), "막대를 누르면 그 라인만 봅니다")


def lot_chart(rows, scope):
    """로트별 생산량(막대)과 계획량(눈금). 합계 제외 로트는 비율대로 그리지 않고 표시만."""
    if not rows:
        return '<p class="note">로트 없음</p>'
    left, right, top, row_h, bar_h = 168, 64, 40, 30, 14
    width = 640
    plot_w = width - left - right
    ok = [r for r in rows if not r["제외"]]
    dmax, step = domain(max([max(r["계획량"], r["생산량"]) for r in ok] + [1]))
    height = top + row_h * len(rows) + 26
    bottom = height - 22

    def x(v):
        return left + plot_w * v / dmax

    p = [f'<svg data-chart="lot" data-scope="{esc(scope)}" viewBox="0 0 {width} {height}" '
         f'role="group" aria-label="로트별 계획 대비 생산 ({esc(scope)})" class="chart">']
    # 범례
    p.append(f'<rect class="bar" x="{left}" y="8" width="18" height="10" rx="2"/>'
             f'<text class="legend" x="{left + 24}" y="13" dominant-baseline="middle">생산량</text>'
             f'<line class="plan" x1="{left + 92}" y1="5" x2="{left + 92}" y2="21"/>'
             f'<text class="legend" x="{left + 100}" y="13" dominant-baseline="middle">계획량</text>')
    p += axis(left, plot_w, dmax, step, top - 6, bottom, "톤")
    for i, r in enumerate(rows):
        y0 = top + i * row_h
        y = y0 + (row_h - bar_h) / 2
        mid = y + bar_h / 2
        name = r["로트번호"] if scope != ALL else f"{short_line(r['라인'])} · {r['로트번호']}"
        warn = bool(r["확인"])
        tip_rows = [("라인", r["라인"]), ("강종", r["강종"]),
                    ("교대조·근무", f"{r['교대조']} {r['근무']}"),
                    ("계획량", fmt2(r["계획량"], "톤")), ("생산량", fmt2(r["생산량"], "톤")),
                    ("로트 달성률", fmt(r["달성률"], "%")),
                    ("비가동", f"{r['비가동']}분" + (f" ({r['비가동사유']})" if r["비가동사유"]
                                                 else (" (사유 빈칸)" if r["비가동"] else ""))),
                    ("검사 판정", r["판정"])]
        for t, w, act in r["불량"]:
            tip_rows.append(("불량", f"{t} {fmt2(w, '톤')} · {act}"))
        if r["제외"]:
            tip_rows.append(("합계", "제외"))
        status = ("⚠ 데이터 확인 필요: " + ", ".join(r["확인"])) if warn else ""
        p.append(f'<g class="mark lotrow" data-line="{esc(r["라인"])}" data-lot="{esc(r["로트번호"])}" '
                 f'data-excluded="{"1" if r["제외"] else "0"}" tabindex="0" '
                 f'aria-label="{esc(name)} 생산량 {esc(fmt2(r["생산량"], "톤"))} 계획량 '
                 f'{esc(fmt2(r["계획량"], "톤"))}{(", " + esc(status)) if status else ""}" '
                 f'{tip_attr(r["로트번호"], tip_rows, status)}>')
        p.append(f'<rect class="hit" x="0" y="{y0:.1f}" width="{width}" height="{row_h}"/>')
        p.append(f'<text class="row" x="{left - 10}" y="{mid:.1f}" text-anchor="end" '
                 f'dominant-baseline="middle">'
                 + ('<tspan class="row-warn">⚠ </tspan>' if warn else "")
                 + f'{esc(name)}</text>')
        if r["제외"]:
            p.append(f'<rect class="warnrow" x="{left + 1}" y="{y0 + 3:.1f}" '
                     f'width="{plot_w + right - 4}" height="{row_h - 6}" rx="4"/>')
            p.append(f'<text class="warntext" x="{left + 10}" y="{mid:.1f}" dominant-baseline="middle">'
                     f'⚠ {esc(r["확인"][0])} — 원래 값: 생산량 {esc(text(r["생산량"]) or "빈칸")}, '
                     f'계획량 {esc(text(r["계획량"]) or "빈칸")} (합계 제외)</text></g>')
            continue
        w = max(x(r["생산량"]) - left, 0)
        xp = x(r["계획량"])
        p.append(f'<path class="bar" d="{bar_path(left, y, w, bar_h)}"/>')
        p.append(f'<line class="plan" x1="{xp:.1f}" y1="{y - 4:.1f}" x2="{xp:.1f}" '
                 f'y2="{y + bar_h + 4:.1f}"/>')
        p.append(f'<text class="val" x="{max(left + w, xp) + 6:.1f}" y="{mid:.1f}" '
                 f'dominant-baseline="middle">{fmt2(r["생산량"])}</text></g>')
    p.append("</svg>")
    return "".join(p)


def defect_chart(items, scope):
    """불량유형별 불량중량, 큰 것부터."""
    if not items:
        return f'<p class="note" data-chart="defect" data-scope="{esc(scope)}">불량 기록 없음</p>'
    left, right, top, row_h, bar_h = 92, 64, 14, 38, 18
    width = 460
    plot_w = width - left - right
    dmax, step = domain(max(a["불량중량"] for a in items))
    height = top + row_h * len(items) + 26
    bottom = height - 22

    p = [f'<svg data-chart="defect" data-scope="{esc(scope)}" viewBox="0 0 {width} {height}" '
         f'role="group" aria-label="불량유형별 불량중량 ({esc(scope)})" class="chart">']
    p += axis(left, plot_w, dmax, step, top - 6, bottom, "톤")
    for i, a in enumerate(items):
        y = top + i * row_h + (row_h - bar_h) / 2
        w = plot_w * a["불량중량"] / dmax
        rows = [("불량중량", fmt2(a["불량중량"], "톤")), ("건수", f"{a['건수']}건"),
                ("로트", ", ".join(a["로트"]))]
        p.append(f'<g class="mark" tabindex="0" aria-label="{esc(a["유형"])} '
                 f'{esc(fmt2(a["불량중량"], "톤"))}" {tip_attr(a["유형"], rows)}>')
        p.append(f'<rect class="hit" x="0" y="{y - 10:.1f}" width="{width}" height="{bar_h + 20}"/>')
        p.append(f'<text class="row" x="{left - 10}" y="{y + bar_h / 2:.1f}" text-anchor="end" '
                 f'dominant-baseline="middle">{esc(a["유형"])}</text>')
        p.append(f'<path class="bar" d="{bar_path(left, y, w, bar_h)}"/>')
        p.append(f'<text class="val" x="{left + w + 6:.1f}" y="{y + bar_h / 2:.1f}" '
                 f'dominant-baseline="middle">{fmt2(a["불량중량"])}톤</text></g>')
    p.append("</svg>")
    return "".join(p)


# ---------------------------------------------------------------- 페이지
CSS = """
:root{color-scheme:light;--page:#f9f9f9;--surface:#fff;--ink:#191919;--ink2:#666;
--grid:#e7e7e7;--axis:#c2c2c2;--border:rgba(11,11,11,.10);--series:#257de0;--sel-bg:#e8f1fc;
--critical:#dc3c3d;--crit-bg:#fdecec;--warn:#fbb315;--warn-bg:#fff6dd;--warn-ink:#7a5200}
@media (prefers-color-scheme:dark){:root{color-scheme:dark;--page:#0b0b0b;--surface:#191919;
--ink:#efefef;--ink2:#9c9c9c;--grid:#303030;--axis:#474747;--border:rgba(255,255,255,.10);
--series:#338ced;--sel-bg:#16283f;--crit-bg:#3a1a1a;--warn-bg:#3a2f12;--warn-ink:#fbd27a}}
*{box-sizing:border-box}
body{margin:0;background:var(--page);color:var(--ink);
font-family:system-ui,-apple-system,"Segoe UI","Malgun Gothic",sans-serif;line-height:1.5}
main{max-width:1080px;margin:0 auto;padding:28px 20px 48px}
header h1{font-size:22px;margin:0 0 4px}
header p{margin:0;color:var(--ink2)}
h2{font-size:17px;margin:32px 0 10px}
.filters{position:sticky;top:0;z-index:5;background:var(--page);padding:12px 0;margin-top:14px;
display:flex;flex-wrap:wrap;gap:8px;align-items:center;border-bottom:1px solid var(--grid)}
.filters .flabel{color:var(--ink2);font-size:14px;margin-right:4px}
.filters button{font:inherit;font-size:14px;padding:5px 14px;border-radius:999px;cursor:pointer;
border:1px solid var(--border);background:var(--surface);color:var(--ink)}
.filters button:hover{background:var(--grid)}
.filters button[aria-pressed="true"]{background:var(--ink);color:var(--surface);border-color:var(--ink);
font-weight:600}
.filters button:focus-visible{outline:2px solid var(--series);outline-offset:2px}
.filters .scope-now{margin-left:auto;color:var(--ink2);font-size:13px}
.nojs .filters{display:none}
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
padding:14px 16px;margin:0;min-width:0}
.panel figcaption{font-weight:600}
.figsub{margin:0 0 4px;color:var(--ink2);font-size:12px}
.charts{display:grid;grid-template-columns:1fr 1fr;gap:12px}
.charts.wide{grid-template-columns:3fr 2fr;align-items:start}
.chart{width:100%;height:auto;display:block;font-size:13px;overflow:visible}
.chart .grid{stroke:var(--grid);stroke-width:1}
.chart .axis{stroke:var(--axis);stroke-width:1}
.chart .tick{fill:var(--ink2);font-variant-numeric:tabular-nums;font-size:12px}
.chart .row{fill:var(--ink)}
.chart .row-status,.chart .row-warn{fill:var(--critical);font-size:11px;font-weight:600}
.chart .row-warn{font-size:13px}
.chart .legend{fill:var(--ink2);font-size:12px}
.chart .val{fill:var(--ink);font-variant-numeric:tabular-nums;stroke:var(--surface);
stroke-width:4px;stroke-linejoin:round;paint-order:stroke}
.chart .bar{fill:var(--series);transition:opacity .15s}
.chart .bar.bad{fill:var(--critical)}
.chart .plan{stroke:var(--ink);stroke-width:2;stroke-linecap:round}
.chart .warnrow{fill:var(--warn-bg);stroke:var(--warn);stroke-width:1.5}
.chart .warntext{fill:var(--warn-ink);font-size:12px;font-weight:600}
.chart .hit{fill:transparent}
.chart .mark{cursor:default;outline:none;transition:opacity .15s}
.chart .mark[data-select]{cursor:pointer}
.chart .mark:hover .hit,.chart .mark:focus-visible .hit{fill:var(--grid);fill-opacity:.55}
.chart .mark:focus-visible .row{font-weight:700}
.chart .mark.dim{opacity:.28}
.chart .ref{stroke:var(--ink2);stroke-width:1.5;stroke-dasharray:6 4;pointer-events:none}
.chart .ref-label{fill:var(--ink2);font-size:12px}
.tablewrap{overflow-x:auto;background:var(--surface);border:1px solid var(--border);
border-radius:10px}
table{border-collapse:collapse;width:100%;font-size:14px}
th,td{padding:8px 10px;border-bottom:1px solid var(--grid);text-align:left;white-space:nowrap}
th{color:var(--ink2);font-weight:600}
td.num,th.num{text-align:right;font-variant-numeric:tabular-nums}
tr.total td{font-weight:600;border-top:2px solid var(--axis)}
tr.sel td{background:var(--sel-bg)}
tr.sel td:first-child{box-shadow:inset 4px 0 0 var(--series)}
td.bad{color:var(--critical);font-weight:600;background:var(--crit-bg)}
tr.check td{background:var(--warn-bg)}
.badge{display:inline-block;padding:1px 8px;border-radius:999px;font-size:12px;font-weight:600;
background:var(--warn);color:#0b0b0b}
.badge.crit{background:var(--critical);color:#fff}
.note{color:var(--ink2);font-size:13px;margin:8px 0 0}
#tip{position:fixed;z-index:20;pointer-events:none;max-width:320px;background:var(--surface);
color:var(--ink);border:1px solid var(--border);border-radius:8px;padding:10px 12px;font-size:13px;
box-shadow:0 6px 24px rgba(0,0,0,.18)}
#tip .tt{font-weight:600;margin-bottom:4px}
#tip .tr{display:flex;justify-content:space-between;gap:16px}
#tip .tr span{color:var(--ink2)}
#tip .tr b{font-weight:600;text-align:right;font-variant-numeric:tabular-nums}
#tip .ts{color:var(--critical);font-weight:600;margin-top:4px}
footer{margin-top:36px;color:var(--ink2);font-size:12px}
@media (max-width:760px){.cards{grid-template-columns:1fr 1fr}.charts,.charts.wide{grid-template-columns:1fr}}
"""

# 계산하지 않는다: 파이썬이 넣어 둔 문자열을 보이고/숨기고/강조만 한다.
JS = """
(function(){
  document.documentElement.classList.remove('nojs');
  var ALL = '전체';
  var cards = JSON.parse(document.getElementById('scope-data').textContent);
  var tip = document.getElementById('tip');
  var current = ALL;

  function setScope(s){
    current = s;
    document.querySelectorAll('[data-scope-btn]').forEach(function(b){
      b.setAttribute('aria-pressed', String(b.getAttribute('data-scope-btn') === s));
    });
    document.getElementById('scope-now').textContent = s === ALL ? '전체 라인' : s;
    var c = cards[s];
    document.querySelectorAll('.card[data-card]').forEach(function(card){
      var d = c[card.getAttribute('data-card')];
      card.querySelector('.v').textContent = d.v;
      var sub = card.querySelector('.sub');
      sub.textContent = d.sub;
      sub.classList.toggle('bad', d.bad);
    });
    document.querySelectorAll('svg[data-chart="ach"] .mark, svg[data-chart="def"] .mark')
      .forEach(function(m){
        m.classList.toggle('dim', s !== ALL && m.getAttribute('data-line') !== s);
        m.setAttribute('aria-pressed', String(m.getAttribute('data-line') === s));
      });
    document.querySelectorAll('#line-table tr[data-line]').forEach(function(tr){
      tr.classList.toggle('sel', s !== ALL && tr.getAttribute('data-line') === s);
    });
    document.querySelectorAll('[data-filter]').forEach(function(box){
      var shown = 0;
      box.querySelectorAll('tr[data-line]').forEach(function(tr){
        var hide = s !== ALL && tr.getAttribute('data-line') !== s;
        tr.hidden = hide;
        if (!hide) shown++;
      });
      var empty = box.querySelector('.empty');
      if (empty) empty.hidden = shown > 0;
      var table = box.querySelector('table');
      if (table) table.hidden = shown === 0;
    });
    document.querySelectorAll('.scope-panel').forEach(function(p){
      p.hidden = p.getAttribute('data-scope') !== s;
    });
    hideTip();
  }

  function showTip(el, x, y){
    var d = JSON.parse(el.getAttribute('data-tip'));
    tip.replaceChildren();
    var t = document.createElement('div'); t.className = 'tt'; t.textContent = d.t; tip.appendChild(t);
    d.r.forEach(function(row){
      var r = document.createElement('div'); r.className = 'tr';
      var k = document.createElement('span'); k.textContent = row[0];
      var v = document.createElement('b'); v.textContent = row[1];
      r.appendChild(k); r.appendChild(v); tip.appendChild(r);
    });
    if (d.s){ var s = document.createElement('div'); s.className = 'ts'; s.textContent = d.s; tip.appendChild(s); }
    tip.hidden = false;
    var w = tip.offsetWidth, h = tip.offsetHeight;
    var left = x + 16, top = y + 16;
    if (left + w > window.innerWidth - 8) left = Math.max(8, x - w - 16);
    if (top + h > window.innerHeight - 8) top = Math.max(8, y - h - 16);
    tip.style.left = left + 'px'; tip.style.top = top + 'px';
  }
  function hideTip(){ tip.hidden = true; }

  document.addEventListener('pointermove', function(e){
    var el = e.target.closest && e.target.closest('[data-tip]');
    if (el) showTip(el, e.clientX, e.clientY); else hideTip();
  });
  document.addEventListener('pointerleave', hideTip);
  window.addEventListener('scroll', hideTip, {passive: true});
  document.addEventListener('focusin', function(e){
    var el = e.target.closest && e.target.closest('[data-tip]');
    if (!el) { hideTip(); return; }
    var b = el.getBoundingClientRect();
    showTip(el, b.left + Math.min(b.width, 260), b.top);
  });
  document.addEventListener('focusout', hideTip);
  document.addEventListener('keydown', function(e){
    if (e.key === 'Escape') { hideTip(); return; }
    var el = e.target.closest && e.target.closest('[data-select]');
    if (el && (e.key === 'Enter' || e.key === ' ')) { e.preventDefault(); toggle(el); }
  });
  function toggle(el){
    var s = el.getAttribute('data-select');
    setScope(current === s ? ALL : s);
  }
  document.addEventListener('click', function(e){
    var b = e.target.closest && e.target.closest('[data-scope-btn]');
    if (b) { setScope(b.getAttribute('data-scope-btn')); return; }
    var el = e.target.closest && e.target.closest('[data-select]');
    if (el) toggle(el);
  });
  setScope(ALL);
})();
"""


def render_html(res):
    t, lines, limits = res["전체"], res["라인별"], res["관리기준"]
    checks, breaches = res["데이터확인필요"], res["관리기준이탈"]
    scopes = [ALL] + list(lines)
    g_ach = uniform_limit(limits, "목표달성률(%)")
    g_def = uniform_limit(limits, "불량률관리한계(%)")

    def target_sub(v, lim, higher_is_good, word):
        if lim is None or v is None:
            return "", False
        bad = v < lim if higher_is_good else v > lim
        if bad:
            return f"⚠ {word} {lim:g}% {'미달' if higher_is_good else '초과'}", True
        return f"{word} {lim:g}% {'이상' if higher_is_good else '이하'}", False

    # --- 카드 값: 범위(전체/라인)별로 파이썬이 서식화해 둔다
    card_data = {}
    for s in scopes:
        m = t if s == ALL else lines[s]
        lim = {k: uniform_limit(limits, k) for k in
               ("목표달성률(%)", "목표합격률(%)", "불량률관리한계(%)")} if s == ALL \
            else limits.get(s, {})
        sa = target_sub(m["달성률"], lim.get("목표달성률(%)"), True, "목표")
        sp = target_sub(m["합격률"], lim.get("목표합격률(%)"), True, "목표")
        sd = target_sub(m["불량률"], lim.get("불량률관리한계(%)"), False, "한계")
        card_data[s] = {
            "생산량": {"v": fmt(m["생산량"]),
                    "sub": f"계획 {fmt(m['계획량'])}톤 · {m['로트수']}로트"
                           + (f" · 제외 {m['제외로트수']}" if m["제외로트수"] else ""),
                    "bad": False},
            "달성률": {"v": fmt(m["달성률"]), "sub": sa[0], "bad": sa[1]},
            "합격률": {"v": fmt(m["합격률"]), "sub": sp[0], "bad": sp[1]},
            "불량률": {"v": fmt(m["불량률"]), "sub": sd[0], "bad": sd[1]},
        }

    def card(key, label, unit):
        d = card_data[ALL][key]
        return (f'<div class="card" data-card="{key}"><div class="label">{esc(label)}</div>'
                f'<div class="value"><span class="v">{esc(d["v"])}</span><small>{esc(unit)}</small></div>'
                f'<div class="sub{" bad" if d["bad"] else ""}">{esc(d["sub"])}</div></div>')

    cards = "".join([card("생산량", "생산량", "톤"), card("달성률", "달성률", "%"),
                     card("합격률", "합격률", "%"), card("불량률", "불량률", "%")])

    alert = ""
    if checks:
        alert = (f'<div class="alert" role="alert">⚠ 데이터 확인 필요 {len(checks)}건 — '
                 f'이상값 {t["제외로트수"]}로트는 합계에서 제외했습니다. '
                 f'<a href="#checks">아래 목록</a>에서 원래 값을 확인하세요.</div>')

    buttons = "".join(
        f'<button type="button" data-scope-btn="{esc(s)}" aria-pressed="{"true" if s == ALL else "false"}">'
        f'{esc(s)}</button>' for s in scopes)
    filters = (f'<nav class="filters" aria-label="라인 선택"><span class="flabel">라인</span>{buttons}'
               f'<span class="scope-now">보는 범위: <b id="scope-now">전체 라인</b></span></nav>')

    # --- 라인별 표
    def cell(v, lim=None, higher_is_good=True):
        bad = v is not None and lim is not None and (v < lim if higher_is_good else v > lim)
        return f'<td class="num{" bad" if bad else ""}">{"⚠ " if bad else ""}{esc(fmt(v))}</td>'

    head = ("<tr><th>라인</th><th class='num'>로트</th><th class='num'>합계 제외</th>"
            "<th class='num'>계획량(톤)</th><th class='num'>생산량(톤)</th>"
            "<th class='num'>달성률(%)</th><th class='num'>검사 로트</th>"
            "<th class='num'>합격률(%)</th><th class='num'>불량중량(톤)</th>"
            "<th class='num'>불량률(%)</th><th class='num'>비가동(분)</th></tr>")
    body = []
    for name, m in list(lines.items()) + [(ALL, t)]:
        lim = limits.get(name, {})
        excl = m["제외로트수"]
        body.append(
            f'<tr data-line="{esc(name)}" class="{"total" if name == ALL else ""}"><td>{esc(name)}</td>'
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
    line_table = f'<div class="tablewrap" id="line-table"><table>{head}{"".join(body)}</table></div>'

    # --- 라인별 막대 (툴팁 문구도 파이썬에서)
    def diff(v, lim):
        return "-" if v is None or lim is None else f"{v - lim:+.1f}%p"

    ach_items, def_items = [], []
    for n, m in lines.items():
        lim = limits.get(n, {})
        la, ld = lim.get("목표달성률(%)"), lim.get("불량률관리한계(%)")
        ach_items.append((n, m["달성률"], la, [
            ("계획량", fmt(m["계획량"], "톤")), ("생산량", fmt(m["생산량"], "톤")),
            ("달성률", fmt(m["달성률"], "%")),
            ("목표", "-" if la is None else f"{la:g}%"), ("목표 대비", diff(m["달성률"], la)),
            ("합계 제외", f"{m['제외로트수']}로트")]))
        def_items.append((n, m["불량률"], ld, [
            ("불량중량", fmt(m["불량중량"], "톤")), ("생산량", fmt(m["생산량"], "톤")),
            ("불량률", fmt(m["불량률"], "%")),
            ("한계", "-" if ld is None else f"{ld:g}%"), ("한계 대비", diff(m["불량률"], ld))]))
    charts = ('<div class="charts">'
              + line_chart("ach", "라인별 달성률", ach_items, "%", g_ach, "목표", True)
              + line_chart("def", "라인별 불량률", def_items, "%", g_def, "한계", False)
              + "</div>")

    # --- 로트별 / 불량유형별 (범위별로 미리 그려 두고 하나만 보인다)
    def panels(builder):
        out = []
        for s in scopes:
            hidden = "" if s == ALL else " hidden"
            out.append(f'<div class="scope-panel" data-scope="{esc(s)}"{hidden}>{builder(s)}</div>')
        return "".join(out)

    lot_html = panels(lambda s: lot_chart(
        [r for r in res["로트별"] if s == ALL or r["라인"] == s], s))
    defect_html = panels(lambda s: defect_chart(res["불량유형별"][s], s))
    detail = ('<div class="charts wide">'
              + figure("로트별 계획 대비 생산", lot_html,
                       "막대 = 생산량, 눈금 = 계획량. ⚠ 로트는 아래 '데이터 확인 필요' 참고")
              + figure("불량유형별 불량중량", defect_html, "합계에 들어간 로트의 불량만, 큰 것부터")
              + "</div>")

    # --- 관리기준 이탈
    empty = '<p class="note empty" hidden>선택한 라인에는 해당 없음</p>'
    if breaches:
        rows = "".join(
            f'<tr data-line="{esc(b["라인"])}"><td>{esc(b["라인"])}</td>'
            f'<td><span class="badge crit">⚠ {esc(b["항목"])}</span></td>'
            f'<td>{esc(b["로트번호"])}</td>'
            f'<td class="num">{esc(fmt(b["값"]))}{"분" if b["항목"] == "비가동사유 누락" else "%"}</td>'
            f'<td>{esc(b["기준"])}</td></tr>' for b in breaches)
        breach_html = ('<div data-filter><div class="tablewrap"><table><tr><th>라인</th><th>항목</th>'
                       f'<th>로트번호</th><th class="num">값</th><th>기준</th></tr>{rows}</table></div>'
                       f'{empty}</div>')
    else:
        breach_html = '<p class="note">이탈 없음</p>'

    # --- 데이터 확인 필요
    if checks:
        rows = "".join(
            f'<tr class="check" data-line="{esc(c["라인"])}">'
            f'<td><span class="badge">⚠ {esc(c["유형"])}</span></td>'
            f'<td>{esc(c["라인"])}</td><td>{esc(c["로트번호"])}</td><td>{esc(c["내용"])}</td>'
            f'<td>{esc(c["합계"])}</td><td>{esc(c["파일"])} {c["행"]}행</td></tr>' for c in checks)
        check_html = ('<div data-filter><div class="tablewrap"><table><tr><th>유형</th><th>라인</th>'
                      '<th>로트번호</th><th>원래 값</th><th>합계</th><th>위치</th></tr>'
                      f'{rows}</table></div>{empty}</div>'
                      '<p class="note">값은 고치지 않고 원본 그대로 보여 줍니다. '
                      '원본 파일에서 확인이 필요합니다.</p>')
    else:
        check_html = '<p class="note">없음</p>'

    scope_json = json.dumps(card_data, ensure_ascii=False).replace("</", "<\\/")
    day = esc(res["기준일"])
    return f"""<!DOCTYPE html>
<html lang="ko" class="nojs">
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
{filters}
<section class="cards">{cards}</section>
<h2>라인별 현황</h2>
{line_table}
<p class="note">달성률 = 생산량÷계획량, 합격률 = 합격 로트÷검사 로트, 불량률 = 불량중량÷생산량.
품질검사·불량이력은 로트번호로 생산일에 연결했습니다. 합계 제외 로트는 모든 지표에서 빠집니다.</p>
<h2>라인별 달성률 · 불량률</h2>
{charts}
<h2>로트 상세</h2>
{detail}
<h2>관리기준 이탈</h2>
{breach_html}
<h2 id="checks">⚠ 데이터 확인 필요</h2>
{check_html}
<footer>python 도구/make_dashboard.py {day} 로 생성 · 원본: {esc(F_PROD)}, {esc(F_QUAL)}({esc(QUAL_SHEET)}), {esc(F_DEFECT)}, {esc(F_LIMIT)}</footer>
</main>
<div id="tip" role="tooltip" hidden></div>
<script type="application/json" id="scope-data">{scope_json}</script>
<script>{JS}</script>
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
    OUT.write_text(render_html(res), encoding="utf-8", newline="\n")
    print(f"\n생성: {OUT.relative_to(ROOT)}")
    return res


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    main(sys.argv)
