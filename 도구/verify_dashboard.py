"""docs/index.html 의 수치를 원본 엑셀에서 독립적으로 다시 계산해 대조한다.

사용법: python 도구/verify_dashboard.py 2026-11-24

make_dashboard.py 를 import 하지 않는다. prd.md 4·6절 정의만 보고 다시 구현했다.
"""
import html
import json
import re
import sys
from html.parser import HTMLParser
from pathlib import Path

import openpyxl

ROOT = Path(__file__).resolve().parent.parent
DATA = ROOT / "데이터"
HTML = ROOT / "docs" / "index.html"


def rows_of(fname, sheet=None):
    wb = openpyxl.load_workbook(DATA / fname, read_only=True, data_only=True)
    ws = wb[sheet] if sheet else wb.active
    it = ws.iter_rows(values_only=True)
    head = next(it)
    out = [dict(zip(head, r)) for r in it if any(v is not None for v in r)]
    wb.close()
    return out


# ------------------------------------------------------------ 1. 독립 재계산
def expected(day):
    prod = rows_of("생산실적_2026-11.xlsx")
    qual = rows_of("품질검사_2026-11.xlsx", "검사결과")
    dfx = rows_of("불량이력_2026-11.xlsx")
    lim = rows_of("관리기준.xlsx")

    lots_all = [r["로트번호"] for r in prod]
    today = [r for r in prod if r["일자"] == day]

    bad_lots = set()
    for r in today:
        q, p = r["생산량(톤)"], r["계획량(톤)"]
        if q is None:                       # 생산량 빈칸
            bad_lots.add(r["로트번호"])
        elif q / p > 1.5:                   # 달성률 150% 초과
            bad_lots.add(r["로트번호"])
        if lots_all.count(r["로트번호"]) > 1:  # 같은 로트 중복
            bad_lots.add(r["로트번호"])

    ok = [r for r in today if r["로트번호"] not in bad_lots]
    verdict = {}
    for q in qual:
        verdict.setdefault(q["로트번호"], []).append(q["판정"])
    weight = {}
    for d in dfx:
        weight[d["로트번호"]] = weight.get(d["로트번호"], 0) + d["불량중량(톤)"]

    def calc(rs):
        plan = sum(r["계획량(톤)"] for r in rs)
        qty = sum(r["생산량(톤)"] for r in rs)
        insp = [verdict[r["로트번호"]][0] for r in rs if len(verdict.get(r["로트번호"], [])) == 1]
        npass = insp.count("합격")
        dw = sum(weight.get(r["로트번호"], 0) for r in rs)
        return {"로트": len(rs), "계획량": plan, "생산량": qty,
                "달성률": qty / plan * 100, "합격": npass, "검사": len(insp),
                "합격률": npass / len(insp) * 100 if insp else None,
                "불량중량": dw, "불량률": dw / qty * 100,
                "비가동": sum(r["비가동(분)"] for r in rs)}

    lines = [l["라인"] for l in lim]
    per = {ln: calc([r for r in ok if r["라인"] == ln]) for ln in lines}
    for ln in lines:
        per[ln]["제외"] = len({r["로트번호"] for r in today if r["라인"] == ln} & bad_lots)
    tot = calc(ok)
    tot["제외"] = len(bad_lots)

    breaches = []
    for l in lim:
        m = per[l["라인"]]
        if m["달성률"] < l["목표달성률(%)"]:
            breaches.append((l["라인"], "달성률"))
        if m["합격률"] is not None and m["합격률"] < l["목표합격률(%)"]:
            breaches.append((l["라인"], "합격률"))
        if m["불량률"] > l["불량률관리한계(%)"]:
            breaches.append((l["라인"], "불량률"))
    need = {l["라인"]: l["비가동사유필수(분)"] for l in lim}
    for r in today:
        if r["비가동(분)"] >= need[r["라인"]] and not r["비가동사유"]:
            breaches.append((r["라인"], "비가동사유 누락"))

    # 이상값 목록에 나와야 할 로트(행 수 포함)
    checks = [r["로트번호"] for r in today if r["로트번호"] in bad_lots]
    checks += [r["로트번호"] for r in ok if r["로트번호"] not in verdict]
    prod_set = set(lots_all)
    checks += [d["로트번호"] for d in dfx
               if d["로트번호"] not in prod_set and str(d["발생일시"]).startswith(day)]
    raw_qty = sum(r["생산량(톤)"] or 0 for r in today)

    # 로트별: 기준일 전 행 (로트번호 -> [(계획, 생산, 제외여부)])
    lots = {}
    for r in today:
        lots.setdefault(r["로트번호"], []).append(
            (r["라인"], r["계획량(톤)"], r["생산량(톤)"], r["로트번호"] in bad_lots))
    # 불량유형별: 합계에 들어간 로트의 불량만, 범위별 {유형: 중량합}
    ok_line = {r["로트번호"]: r["라인"] for r in ok}
    dtypes = {"전체": {}}
    for ln in lines:
        dtypes[ln] = {}
    for d in dfx:
        ln = ok_line.get(d["로트번호"])
        if ln is None:
            continue
        for scope in ("전체", ln):
            dtypes[scope][d["불량유형"]] = dtypes[scope].get(d["불량유형"], 0) + d["불량중량(톤)"]
    return per, tot, breaches, sorted(checks), raw_qty, lots, dtypes


# ------------------------------------------------------------ 2. HTML 읽기
class Tables(HTMLParser):
    def __init__(self):
        super().__init__()
        self.tables, self.cards, self._cell, self._cls = [], [], None, []
        self.text = []

    def handle_starttag(self, tag, attrs):
        a = dict(attrs)
        self._cls.append(a.get("class", ""))
        if tag == "table":
            self.tables.append([])
        elif tag == "tr" and self.tables:
            self.tables[-1].append([])
        elif tag in ("td", "th"):
            self._cell = []
        elif tag == "div" and a.get("class") == "value":
            self._cell = []

    def handle_endtag(self, tag):
        cls = self._cls.pop() if self._cls else ""
        if tag in ("td", "th") and self._cell is not None:
            self.tables[-1][-1].append("".join(self._cell).strip())
            self._cell = None
        elif tag == "div" and cls == "value" and self._cell is not None:
            self.cards.append("".join(self._cell).strip())
            self._cell = None

    def handle_data(self, data):
        self.text.append(data)
        if self._cell is not None:
            self._cell.append(data)


def num(s):
    s = s.replace("⚠", "").replace(",", "").replace("톤", "").replace("%", "").strip()
    return float(s)


# ------------------------------------------------------------ 3. 대조
def main(day):
    per, tot, breaches, checks, raw_qty, lots, dtypes = expected(day)
    src = HTML.read_text(encoding="utf-8")
    p = Tables()
    p.feed(src)
    fails, n = [], 0

    def check(name, got, want):
        nonlocal n
        n += 1
        if got != want:
            fails.append(f"{name}: HTML={got!r} 기대={want!r}")

    r1 = lambda v: None if v is None else round(v + 1e-9, 1)

    # 기준일
    check("기준일", f"기준일 {day}" in "".join(p.text), True)
    # 카드
    check("카드 개수", len(p.cards), 4)
    for (k, label), card in zip([("생산량", "생산량"), ("달성률", "달성률"),
                                 ("합격률", "합격률"), ("불량률", "불량률")], p.cards):
        check(f"카드 {label}", r1(num(card)), r1(tot[k]))
    # 라인별 표 (첫 번째 표)
    table = p.tables[0]
    head, body = table[0], table[1:]
    idx = {h: i for i, h in enumerate(head)}
    names = list(per) + ["전체"]
    check("라인별 표 행", [r[0] for r in body], names)
    for row in body:
        m = per.get(row[0], tot)
        for col, key in [("로트", "로트"), ("합계 제외", "제외"), ("계획량(톤)", "계획량"),
                         ("생산량(톤)", "생산량"), ("달성률(%)", "달성률"),
                         ("합격률(%)", "합격률"), ("불량중량(톤)", "불량중량"),
                         ("불량률(%)", "불량률"), ("비가동(분)", "비가동")]:
            check(f"{row[0]} {col}", r1(num(row[idx[col]])), r1(m[key]))
        check(f"{row[0]} 검사 로트", row[idx["검사 로트"]], f"{m['합격']} / {m['검사']}")
    # 관리기준 이탈 표
    got_b = sorted((r[0], r[1].replace("⚠", "").strip()) for r in p.tables[1][1:])
    check("관리기준 이탈", got_b, sorted(breaches))
    # 데이터 확인 필요 표
    got_c = sorted(r[2] for r in p.tables[2][1:])
    check("데이터 확인 필요 로트", got_c, checks)
    # 차트별 SVG 묶음
    svgs = re.findall(r'<svg data-chart="(\w+)"(?: data-scope="([^"]*)")?[^>]*>(.*?)</svg>',
                      src, re.S)
    by_chart = {(c, s or ""): body for c, s, body in svgs}
    val_re = r'class="val"[^>]*>([^<]+)<'
    # 라인별 달성률·불량률 막대 값
    check("달성률 차트 값", re.findall(val_re, by_chart[("ach", "")]),
          [f"{r1(per[l]['달성률']):.1f}%" for l in per])
    check("불량률 차트 값", re.findall(val_re, by_chart[("def", "")]),
          [f"{r1(per[l]['불량률']):.1f}%" for l in per])

    # 범위(라인) 선택 시 카드 값 (파이썬이 넣어 둔 JSON)
    js = re.search(r'<script type="application/json" id="scope-data">(.*?)</script>', src, re.S)
    cards = json.loads(js.group(1))
    check("카드 범위 목록", list(cards), ["전체"] + list(per))
    for scope, c in cards.items():
        m = tot if scope == "전체" else per[scope]
        for k in ("생산량", "달성률", "합격률", "불량률"):
            check(f"카드[{scope}] {k}", r1(num(c[k]["v"])), r1(m[k]))

    # 로트별 차트: 범위마다 해당 라인 로트 전부, 값은 원본 그대로
    lot_re = (r'<g class="mark lotrow" data-line="([^"]*)" data-lot="([^"]*)" '
              r'data-excluded="(\d)"[^>]*data-tip="([^"]*)">(.*?)</g>')
    for scope in ["전체"] + list(per):
        rows = re.findall(lot_re, by_chart[("lot", scope)], re.S)
        want = sorted((lot, i) for lot, recs in lots.items() for i, rec in enumerate(recs)
                      if scope == "전체" or rec[0] == scope)
        got_lots = sorted((lot, sum(1 for x in rows[:k] if x[1] == lot))
                          for k, (_, lot, _, _, _) in enumerate(rows))
        check(f"로트차트[{scope}] 로트 목록", got_lots, want)
        if scope != "전체":
            continue
        seen = {}
        for line, lot, exc, tip, inner in rows:
            i = seen.get(lot, 0)
            seen[lot] = i + 1
            ln, plan, qty, bad = lots[lot][i]
            t = dict(json.loads(html.unescape(tip))["r"])
            check(f"로트 {lot} 라인", line, ln)
            check(f"로트 {lot} 제외 표시", exc, "1" if bad else "0")
            check(f"로트 {lot} 툴팁 계획량", t["계획량"], f"{plan:,.2f}톤")
            check(f"로트 {lot} 툴팁 생산량", t["생산량"],
                  "빈칸" if qty is None else f"{qty:,.2f}톤")
            if bad:
                check(f"로트 {lot} 이상값 문구", "데이터 확인 필요" in tip and "합계 제외" in inner, True)
            else:
                check(f"로트 {lot} 막대 값", re.findall(val_re, inner), [f"{qty:,.2f}"])

    # 불량유형별 차트
    drow_re = r'class="row"[^>]*>([^<]+)</text><path[^>]*/><text class="val"[^>]*>([^<]+)<'
    for scope, want in dtypes.items():
        body = by_chart.get(("defect", scope))
        got = re.findall(drow_re, body) if body is not None else []
        exp = [(k, f"{v:,.2f}톤") for k, v in sorted(want.items(), key=lambda kv: (-kv[1], kv[0]))]
        check(f"불량유형[{scope}]", got, exp)
        if not want:
            check(f"불량유형[{scope}] 없음 문구",
                  f'data-chart="defect" data-scope="{scope}">불량 기록 없음' in src, True)

    # 외부 참조 (HTML 안에 직접 쓴 <script> 는 허용, src 로 불러오는 것은 금지)
    ext = re.findall(r'https?://|<script[^>]*\bsrc\s*=|<link|<img|<iframe|<object|<embed|'
                     r'\bsrc\s*=|@import|url\(|\bfetch\(|XMLHttpRequest|import\(', src, re.I)
    check("외부 참조 수", len(ext), 0)
    # 참고: 제외 전 생산량
    print(f"참고: 제외 전 기준일 생산량 합(빈칸=0) {raw_qty:,.2f}톤 → 제외 후 {tot['생산량']:,.2f}톤")

    print(f"검사 {n}개 중 실패 {len(fails)}개")
    for f in fails:
        print("  FAIL", f)
    return 1 if fails else 0


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    if len(sys.argv) != 2:
        raise SystemExit("사용법: python 도구/verify_dashboard.py YYYY-MM-DD")
    sys.exit(main(sys.argv[1]))
