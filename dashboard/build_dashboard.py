"""월간 경영실적 다크모드 대시보드 생성기.

사용법: python3 build_dashboard.py <경영실적.xlsx> [출력폴더] [--month YYYY-MM]

- 모든 수치·차트 좌표는 이 스크립트의 Decimal 계산 결과로 생성한다.
- 브라우저 JS는 미리 계산된 화면(월 × 사업부 × 비교)을 고르기만 한다.
- 별도 집계 경로(pandas + 0.1억원 정수)로 대사하고 결과를 검산 CSV/HTML에 남긴다.
"""
import csv
import hashlib
import html
import json
import re
import sys
from collections import OrderedDict
from datetime import datetime
from decimal import Decimal
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
from finance_math import number, total, deviation, rate, achievement, display, font_css  # noqa: E402

SHEET = "경영실적"
MEMO_SHEET = "업무메모"
HEADERS = ["기준월", "사업부", "매출목표_억원", "매출실적_억원", "영업이익목표_억원", "영업이익실적_억원",
           "신규수주액_억원", "월말매출채권_억원", "월말연체채권_억원"]
KEYS = ["sales_plan", "sales", "op_plan", "op", "orders", "ar", "overdue"]
COL = dict(zip(KEYS, "CDEFGHI"))
FLOW = ["sales_plan", "sales", "op_plan", "op", "orders"]
MAJOR_PLAN = Decimal(5)    # 스킬 기준: 계획 대비 절대 편차율 5% 이상
MAJOR_YOY = Decimal(10)    # 스킬 기준: 전년 동기 대비 절대 증감률 10% 이상
D = Decimal
esc = lambda s: html.escape(str(s), quote=True)


def fmt(v, p=1, sign=False):
    if v is None:
        return "산출 불가"
    s = display(v, p)
    if sign and number(v) > 0:
        s = "+" + s
    return s


def pct(v, p=1, sign=False):
    return "산출 불가" if v is None else fmt(v, p, sign) + "%"


# ---------------------------------------------------------------- 1. 입력 검증
def load(path):
    import openpyxl
    wb = openpyxl.load_workbook(path, data_only=False)
    wbv = openpyxl.load_workbook(path, data_only=True)
    checks = []
    for name in ["안내", "데이터사전", SHEET, MEMO_SHEET]:
        if name not in wb.sheetnames:
            raise SystemExit(f"필수 시트 없음: {name}")
    checks.append(("시트 구성", "안내·데이터사전·경영실적·업무메모 존재", "통과"))
    ws, wsv = wb[SHEET], wbv[SHEET]
    head = [c.value for c in ws[1]]
    if head[:9] != HEADERS:
        raise SystemExit(f"헤더 불일치: {head}")
    checks.append(("헤더", "9개 칼럼명·순서 일치", "통과"))
    formulas = sum(1 for r in ws.iter_rows(min_row=2) for c in r if isinstance(c.value, str) and c.value.startswith("="))
    checks.append(("수식 셀", f"경영실적 시트 수식 {formulas}개 (값 직접 입력)", "통과" if formulas == 0 else "확인 필요"))
    rows, seen = [], set()
    for i, r in enumerate(wsv.iter_rows(min_row=2, values_only=True), start=2):
        if all(v is None for v in r):
            continue
        m, div = r[0], r[1]
        if not isinstance(m, datetime) or not isinstance(div, str):
            raise SystemExit(f"{i}행 기준월/사업부 형식 오류")
        key = (m.strftime("%Y-%m"), div.strip())
        if key in seen:
            raise SystemExit(f"중복 키: {key}")
        seen.add(key)
        rec = {"m": key[0], "div": key[1], "row": i}
        for k, v in zip(KEYS, r[2:9]):
            if v is None or isinstance(v, (bool, str)):
                raise SystemExit(f"{i}행 {k} 결측/비숫자")
            rec[k] = number(v)
        if rec["overdue"] > rec["ar"]:
            raise SystemExit(f"{i}행 연체채권 > 매출채권")
        rows.append(rec)
    checks.append(("키 중복·결측", f"{len(rows)}행, 기준월×사업부 중복 0, 결측·비숫자 0", "통과"))
    months = sorted({r["m"] for r in rows})
    divs = sorted({r["div"] for r in rows})
    for m in months:
        have = {r["div"] for r in rows if r["m"] == m}
        if have != set(divs):
            raise SystemExit(f"{m} 사업부 누락: {set(divs) - have}")
    checks.append(("기간·사업부", f"{months[0]}~{months[-1]} {len(months)}개월 × {len(divs)}개 사업부, 누락 0", "통과"))
    checks.append(("연체 ⊂ 매출채권", "모든 행 월말연체채권 ≤ 월말매출채권", "통과"))
    neg = [f"{r['div']} {r['m']} 영업이익 {fmt(r['op'])}" for r in rows if r["op"] < 0]
    checks.append(("음수 값", ", ".join(neg) or "없음", "표시(영업손실)" if neg else "통과"))
    # 업무메모
    memos = []
    mws = wbv[MEMO_SHEET]
    mh = [c.value for c in mws[1]]
    for i, r in enumerate(mws.iter_rows(min_row=2, values_only=True), start=2):
        if all(v is None for v in r):
            continue
        memos.append({"m": str(r[0])[:7], "div": str(r[1]).strip(), "kind": r[2], "text": r[3], "note": r[4], "row": i})
    unit = ""
    for r in wbv["안내"].iter_rows(values_only=True):
        if r[0] == "금액 단위":
            unit = r[1]
    checks.append(("단위", unit or "안내 시트에서 확인 불가", "통과" if "억원" in (unit or "") else "확인 필요"))
    return rows, memos, months, divs, checks, mh


# ------------------------------------------------- 2. 독립 대사 경로(pandas, 정수)
def reconcile(path, rows, months, divs):
    import pandas as pd
    df = pd.read_excel(path, sheet_name=SHEET)
    df["m"] = pd.to_datetime(df["기준월"]).dt.strftime("%Y-%m")
    res = []
    ok = True
    for m in months:
        sub = df[df["m"] == m]
        for k, h in zip(KEYS, HEADERS[2:]):
            ints = sum(int(round(float(x) * 10)) for x in sub[h])  # 0.1억원 정수
            mine = total([r[k] for r in rows if r["m"] == m]) * 10
            if D(ints) != mine:
                ok = False
                res.append((m, h, ints, str(mine)))
    return ok, res


# ---------------------------------------------------------------- 3. 집계
def build(rows, memos, months, divs):
    by = {(r["m"], r["div"]): r for r in rows}
    scopes = ["ALL"] + divs
    short = {d: d.replace("사업부 ", "") for d in divs}
    short["ALL"] = "그룹"

    def rows_of(m, s):
        return [by[(m, d)] for d in (divs if s == "ALL" else [s])]

    def agg(m, s):
        rs = rows_of(m, s)
        a = {k: total([r[k] for r in rs]) for k in KEYS}
        a["src_rows"] = [r["row"] for r in rs]
        return a

    def shift(m, k):
        y, mo = map(int, m.split("-"))
        idx = y * 12 + mo - 1 + k
        return f"{idx // 12}-{idx % 12 + 1:02d}"

    def ytd(m, s):
        y = m[:4]
        ms = [x for x in months if x[:4] == y and x <= m]
        complete = ms[0] == f"{y}-01"
        a = {k: total([agg(x, s)[k] for x in ms]) for k in FLOW}
        a["months"] = ms
        a["complete"] = complete
        return a

    A = {(m, s): agg(m, s) for m in months for s in scopes}
    for v in A.values():
        v["sales_ach"] = achievement(v["sales"], v["sales_plan"])
        v["op_ach"] = achievement(v["op"], v["op_plan"]) if v["op_plan"] > 0 else None
        v["sales_dev"] = deviation(v["sales"], v["sales_plan"])
        v["op_dev"] = deviation(v["op"], v["op_plan"])
        v["margin"] = rate(v["op"], v["sales"])
        v["plan_margin"] = rate(v["op_plan"], v["sales_plan"])
        v["od_share"] = rate(v["overdue"], v["ar"])

    # 일회성(업무메모 '확인된 사실' 기준) 참고 조정: C 정산수익 차감, D 보상비 가산
    oneoff = {("2026-09", "사업부 C"): (D("-4.2"), D("-4.2")), ("2026-10", "사업부 C"): (D("-5.1"), D("-5.1")),
              ("2026-08", "사업부 D"): (D("0"), D("8.0"))}
    oneoff = {k: v for k, v in oneoff.items() if k in by}

    def adj_op(m, s):
        add = [oneoff[(m, d)][1] for d in (divs if s == "ALL" else [s]) if (m, d) in oneoff]
        return A[(m, s)]["op"] + (total(add) if add else D(0)), bool(add)

    def streak(m, s, key="op"):
        """선택 월부터 거꾸로 연속 계획 미달(또는 초과) 개월 수."""
        i = months.index(m)
        v = A[(m, s)]
        if v[key] == v[key + "_plan"]:
            return 0, 0
        below = v[key] < v[key + "_plan"]
        n = 0
        while i >= 0:
            w = A[(months[i], s)]
            if (w[key] < w[key + "_plan"]) == below and w[key] != w[key + "_plan"]:
                n += 1
                i -= 1
            else:
                break
        return (n, 0) if below else (0, n)

    return by, scopes, short, A, ytd, shift, adj_op, oneoff, streak


# ---------------------------------------------------------------- 4. SVG
def nice_ticks(lo, hi, n=5):
    lo, hi = float(lo), float(hi)
    if hi == lo:
        hi = lo + 1
    raw = (hi - lo) / n
    mag = 10 ** len(str(int(raw))) / 10 if raw >= 1 else 0.1
    for f in (1, 2, 2.5, 5, 10):
        step = f * mag
        if step >= raw:
            break
    import math
    a = math.floor(lo / step) * step
    b = math.ceil(hi / step) * step
    ticks, t = [], a
    while t <= b + 1e-9:
        ticks.append(round(t, 6))
        t += step
    return ticks


def mlabel(m):
    return f"{m[2:4]}.{m[5:]}"


def line_svg(months, series, sel_tip_unit, title):
    """series: list of (cls, label, [Decimal|None], dashed)"""
    W, H, L, R, T, B = 760, 300, 56, 22, 18, 40
    vals = [float(v) for _, _, s, _ in series for v in s if v is not None]
    lo, hi = min(vals + [0]) if min(vals) < 0 else min(vals), max(vals)
    pad = (hi - lo) * 0.12
    ticks = nice_ticks(lo - pad if lo != 0 else 0, hi + pad)
    y0, y1 = ticks[0], ticks[-1]
    X = lambda i: L + (W - L - R) * i / (len(months) - 1)
    Y = lambda v: T + (H - T - B) * (1 - (float(v) - y0) / (y1 - y0))
    o = [f'<svg viewBox="0 0 {W} {H}" role="img" aria-label="{esc(title)}">']
    for t in ticks:
        o.append(f'<line class="grid{" zero" if t == 0 else ""}" x1="{L}" x2="{W - R}" y1="{Y(t):.1f}" y2="{Y(t):.1f}"/>'
                 f'<text class="ax" x="{L - 8}" y="{Y(t) + 4:.1f}" text-anchor="end">{t:g}</text>')
    for i, m in enumerate(months):
        o.append(f'<rect class="mcol" data-m="{m}" x="{X(i) - 14:.1f}" y="{T}" width="28" height="{H - T - B}"/>')
        if i % 2 == 0 or i == len(months) - 1:
            o.append(f'<text class="ax" x="{X(i):.1f}" y="{H - 14}" text-anchor="middle">{mlabel(m)}</text>')
    for cls, label, s, dashed in series:
        pts, path = [], []
        for i, v in enumerate(s):
            if v is None:
                if path:
                    pts.append(path)
                path = []
                continue
            path.append(f"{X(i):.1f},{Y(v):.1f}")
        if path:
            pts.append(path)
        for p in pts:
            o.append(f'<polyline class="{cls}" points="{" ".join(p)}"/>')
    act = series[0]
    for i, v in enumerate(act[2]):
        if v is None:
            continue
        tip = f"{mlabel(months[i])} · " + " · ".join(
            f"{lab} {fmt(s[i])}{sel_tip_unit}" for _, lab, s, _ in series if s[i] is not None)
        o.append(f'<circle class="dot" data-m="{months[i]}" cx="{X(i):.1f}" cy="{Y(v):.1f}" r="5" tabindex="0" '
                 f'data-tip="{esc(tip)}" aria-label="{esc(tip)}"/>')
    o.append("</svg>")
    return "".join(o)


def mix(c1, c2, t):
    a = [int(c1[i:i + 2], 16) for i in (1, 3, 5)]
    b = [int(c2[i:i + 2], 16) for i in (1, 3, 5)]
    return "#" + "".join(f"{round(x + (y - x) * t):02x}" for x, y in zip(a, b))


def heat_color(dev, dark=True):
    """편차율(%) → 발산형 색. 0 근처 회색, 초과 파랑, 미달 빨강. ±25%에서 포화."""
    if dev is None:
        return "#2a2f3a" if dark else "#eeeeee"
    t = min(abs(float(dev)) / 25, 1) ** 0.8
    if dark:
        mid, pos, neg = "#2b313c", "#2370cd", "#c43c47"
    else:
        mid, pos, neg = "#f1f1f1", "#6aabf1", "#f19a9b"
    return mix(mid, pos if dev > 0 else neg, t)


# ---------------------------------------------------------------- 5. 화면 데이터
def main():
    args = [a for a in sys.argv[1:] if not a.startswith("--")]
    src = Path(args[0])
    out = Path(args[1]) if len(args) > 1 else HERE / "output"
    out.mkdir(parents=True, exist_ok=True)
    target = None
    if "--month" in sys.argv:
        target = sys.argv[sys.argv.index("--month") + 1]
    rows, memos, months, divs, checks, memo_head = load(src)
    sha = hashlib.sha256(src.read_bytes()).hexdigest()
    rec_ok, rec_bad = reconcile(src, rows, months, divs)
    checks.append(("독립 대사", f"pandas 재로드 + 0.1억원 정수 합산 vs Decimal 합산, {len(months)}개월×7개 지표",
                   "통과" if rec_ok else f"불일치 {len(rec_bad)}건"))
    if not rec_ok:
        raise SystemExit(f"대사 불일치로 게시 중단: {rec_bad[:5]}")
    by, scopes, short, A, ytd, shift, adj_op, oneoff, streak = build(rows, memos, months, divs)
    target = target or months[-1]
    if target not in months:
        raise SystemExit(f"대상월 없음: {target}")

    # 그룹 = 사업부 합 검증(다른 경로: 행 직접 합)
    for m in months:
        for k in KEYS:
            assert A[(m, "ALL")][k] == total([A[(m, d)][k] for d in divs])
    checks.append(("그룹 = 사업부 합", "모든 월·지표에서 사업부 집계 합 = 그룹 집계", "통과"))
    checks.append(("그룹 합산 방식", "내부거래·연결조정 정보 없음 → 사업부 단순합산", "표시"))

    cell = lambda m, d, k: f"{SHEET}!{COL[k]}{by[(m, d)]['row']}"

    def src_ref(m, s, k):
        rs = [by[(m, d)]["row"] for d in (divs if s == "ALL" else [s])]
        return f"{SHEET}!{COL[k]}{min(rs)}:{COL[k]}{max(rs)}" if len(rs) > 1 else f"{SHEET}!{COL[k]}{rs[0]}"

    views, audit_rows = {}, []
    for m in months:
        pm = shift(m, -1) if shift(m, -1) in months else None
        ym = shift(m, -12) if shift(m, -12) in months else None
        for s in scopes:
            v, P, Yr = A[(m, s)], A.get((pm, s)) if pm else None, A.get((ym, s)) if ym else None
            yt = ytd(m, s)
            yt_ach = achievement(yt["op"], yt["op_plan"]) if yt["op_plan"] > 0 else None
            yts_ach = achievement(yt["sales"], yt["sales_plan"])
            ytd_label = ("누계 " + yt["months"][0][5:].lstrip("0") + "~" + m[5:].lstrip("0") + "월") if yt["complete"] \
                else f"기간 누계({mlabel(yt['months'][0])}~, 파일 시작월)"

            def cmp(key, mode, unit="억", inverse=None):
                inverse = key in ("overdue", "ar") if inverse is None else inverse
                cur = v[key]
                if mode == "plan":
                    if key + "_plan" not in v:
                        return None
                    base, lab = v[key + "_plan"], "계획"
                elif mode == "month":
                    if not P:
                        return {"txt": "전월 자료 없음", "cls": "muted"}
                    base, lab = P[key], "전월"
                else:
                    if not Yr:
                        return {"txt": "전년 동월 자료 없음", "cls": "muted"}
                    base, lab = Yr[key], "전년"
                diff = cur - base
                dv = deviation(cur, base)
                cls = "up" if diff > 0 else ("down" if diff < 0 else "")
                if diff != 0:
                    cls += " pos" if (diff > 0) != inverse else " neg"
                name = {"plan": "계획비", "month": "전월비", "year": "전년비"}[mode]
                return {"txt": f"{lab} {fmt(base)}{unit} · {name} {fmt(diff, sign=True)}{unit} ({pct(dv, sign=True)})",
                        "cls": cls, "diff": fmt(diff, sign=True)}

            view = {}
            for mode in ("plan", "month", "year"):
                bal_mode = mode if mode != "plan" else "month"
                k_op = cmp("op", mode)
                # 이익률 비교(%p)
                if mode == "plan":
                    bm, lab = v["plan_margin"], "계획"
                elif mode == "month":
                    bm, lab = (P["margin"] if P else None), "전월"
                else:
                    bm, lab = (Yr["margin"] if Yr else None), "전년"
                if bm is None:
                    mtxt = {"txt": f"{lab} 자료 없음", "cls": "muted"}
                else:
                    dd = v["margin"] - bm
                    mtxt = {"txt": f"{lab} {pct(bm)} · {fmt(dd, sign=True)}%p", "cls": "up pos" if dd > 0 else ("down neg" if dd < 0 else "")}
                odc = cmp("overdue", bal_mode)
                arc = cmp("ar", bal_mode)
                if mode == "plan":
                    for c in (odc, arc):
                        c["txt"] = "계획 없음 · " + c["txt"]
                view[mode] = {
                    "op": {"v": fmt(v["op"]), "c": k_op,
                           "ach": pct(v["op_ach"]) if v["op_ach"] is not None else "계획 ≤ 0",
                           "bar": float(min(v["op_ach"], D(150))) if v["op_ach"] is not None else 0},
                    "margin": {"v": pct(v["margin"]), "c": mtxt},
                    "ytd": {"v": fmt(yt["op"]), "label": ytd_label,
                            "c": {"txt": f"누계 계획 {fmt(yt['op_plan'])}억 · 계획비 {fmt(yt['op'] - yt['op_plan'], sign=True)}억 "
                                         f"(달성 {pct(yt_ach)})" + ("" if mode == "plan" else " · 누계는 계획비만 산출"),
                                  "cls": "up pos" if yt["op"] > yt["op_plan"] else "down neg"}},
                    "overdue": {"v": fmt(v["overdue"]), "share": pct(v["od_share"]), "c": odc},
                    "sales": {"v": fmt(v["sales"]), "c": cmp("sales", mode)},
                    "ar": {"v": fmt(v["ar"]), "c": arc},
                    "orders": {"v": fmt(v["orders"]),
                               "c": cmp("orders", bal_mode) if mode != "plan" else {"txt": "계획 없음 · " + cmp("orders", "month")["txt"], "cls": cmp("orders", "month")["cls"]}},
                }
            views[f"{m}|{s}"] = view
            # 검산 기록
            def arow(metric, formula, inputs, srcs, val, places=1, unit="억원"):
                audit_rows.append({"월": m, "범위": short[s], "지표": metric, "산식": formula, "입력값": inputs,
                                   "출처": srcs, "계산값": str(val) if val is not None else "산출 불가",
                                   "표시값": (fmt(val, places) if val is not None else "산출 불가"), "단위": unit,
                                   "반올림": f"표시 시 소수 {places}자리 ROUND_HALF_UP, 계산은 Decimal 원정밀도"})
            arow("매출실적", "Σ 매출실적", fmt(v["sales"]), src_ref(m, s, "sales"), v["sales"])
            arow("영업이익실적", "Σ 영업이익실적", fmt(v["op"]), src_ref(m, s, "op"), v["op"])
            arow("영업이익계획", "Σ 영업이익목표", fmt(v["op_plan"]), src_ref(m, s, "op_plan"), v["op_plan"])
            arow("영업이익 달성률", "영업이익실적 ÷ 영업이익목표 × 100", f"{fmt(v['op'])} ÷ {fmt(v['op_plan'])}",
                 f"{src_ref(m, s, 'op')}, {src_ref(m, s, 'op_plan')}", v["op_ach"], 1, "%")
            arow("매출 달성률", "매출실적 ÷ 매출목표 × 100", f"{fmt(v['sales'])} ÷ {fmt(v['sales_plan'])}",
                 f"{src_ref(m, s, 'sales')}, {src_ref(m, s, 'sales_plan')}", v["sales_ach"], 1, "%")
            arow("영업이익률", "Σ영업이익 ÷ Σ매출 × 100 (단순평균 아님)", f"{fmt(v['op'])} ÷ {fmt(v['sales'])}",
                 f"{src_ref(m, s, 'op')}, {src_ref(m, s, 'sales')}", v["margin"], 1, "%")
            arow("월말매출채권", "Σ 당월 말 잔액(월 합산 안 함)", fmt(v["ar"]), src_ref(m, s, "ar"), v["ar"])
            arow("월말연체채권", "Σ 당월 말 잔액(매출채권에 포함)", fmt(v["overdue"]), src_ref(m, s, "overdue"), v["overdue"])
            arow("연체 비중", "월말연체채권 ÷ 월말매출채권 × 100", f"{fmt(v['overdue'])} ÷ {fmt(v['ar'])}",
                 f"{src_ref(m, s, 'overdue')}, {src_ref(m, s, 'ar')}", v["od_share"], 1, "%")
            arow("누계 영업이익", f"Σ 영업이익실적 ({yt['months'][0]}~{m})", fmt(yt["op"]),
                 f"{SHEET}!F열 {yt['months'][0]}~{m} 행", yt["op"])
            arow("누계 영업이익 달성률", "누계 실적 ÷ 누계 목표 × 100", f"{fmt(yt['op'])} ÷ {fmt(yt['op_plan'])}",
                 f"{SHEET}!E·F열 {yt['months'][0]}~{m} 행", yt_ach, 1, "%")
            if pm:
                arow("연체채권 전월비", "당월 말 잔액 − 전월 말 잔액", f"{fmt(v['overdue'])} − {fmt(P['overdue'])}",
                     f"{src_ref(m, s, 'overdue')}, {src_ref(pm, s, 'overdue')}", v["overdue"] - P["overdue"])

    # ---- 차트: 영업이익 추이(범위별)
    trend_svgs = {}
    for s in scopes:
        act = [A[(m, s)]["op"] for m in months]
        plan = [A[(m, s)]["op_plan"] for m in months]
        series = [("ln-act", "실적", act, False), ("ln-plan", "계획", plan, True)]
        adj = [adj_op(m, s) for m in months]
        if any(f for _, f in adj):
            series.append(("ln-adj", "일회성 조정(참고)", [a for a, _ in adj], True))
        trend_svgs[s] = {"svg": line_svg(months, series, "억", f"{short[s]} 월별 영업이익 실적과 계획"),
                         "adj": any(f for _, f in adj)}

    # ---- 차트: 수익성 × 회수 매트릭스(월별)
    def matrix_svg(m):
        W, H, L, R, T, B = 560, 380, 58, 24, 26, 52
        pts = [(d, A[(m, d)]["op_ach"], A[(m, d)]["od_share"], A[(m, d)]) for d in divs]
        xs = [float(p[1]) for p in pts if p[1] is not None] + [100]
        ys = [float(p[2]) for p in pts] + [float(A[(m, "ALL")]["od_share"])]
        xt = nice_ticks(min(xs) - 6, max(xs) + 6, 5)
        yt = nice_ticks(0, max(ys) * 1.15, 4)
        X = lambda v: L + (W - L - R) * (float(v) - xt[0]) / (xt[-1] - xt[0])
        Y = lambda v: T + (H - T - B) * (1 - (float(v) - yt[0]) / (yt[-1] - yt[0]))
        g = A[(m, "ALL")]["od_share"]
        o = [f'<svg viewBox="0 0 {W} {H}" role="img" aria-label="{mlabel(m)} 사업부별 영업이익 달성률과 연체 비중">']
        for t in xt:
            o.append(f'<line class="grid" x1="{X(t):.1f}" x2="{X(t):.1f}" y1="{T}" y2="{H - B}"/>'
                     f'<text class="ax" x="{X(t):.1f}" y="{H - B + 18}" text-anchor="middle">{t:g}%</text>')
        for t in yt:
            o.append(f'<line class="grid" x1="{L}" x2="{W - R}" y1="{Y(t):.1f}" y2="{Y(t):.1f}"/>'
                     f'<text class="ax" x="{L - 8}" y="{Y(t) + 4:.1f}" text-anchor="end">{t:g}%</text>')
        o.append(f'<line class="ref" x1="{X(100):.1f}" x2="{X(100):.1f}" y1="{T}" y2="{H - B}"/>'
                 f'<text class="ref-t" x="{X(100) + 6:.1f}" y="{T + 12}">계획 100%</text>'
                 f'<line class="ref" x1="{L}" x2="{W - R}" y1="{Y(g):.1f}" y2="{Y(g):.1f}"/>'
                 f'<text class="ref-t" x="{W - R}" y="{Y(g) - 6:.1f}" text-anchor="end">그룹 연체 비중 {pct(g)}</text>')
        o.append(f'<text class="ax" x="{(L + W - R) / 2}" y="{H - 10}" text-anchor="middle">영업이익 달성률(계획비) →</text>'
                 f'<text class="ax" transform="translate(16 {(T + H - B) / 2}) rotate(-90)" text-anchor="middle">연체 비중 →</text>')
        for d, x, y, v in pts:
            if x is None:
                continue
            warn = (v["op_dev"] is not None and v["op_dev"] <= -MAJOR_PLAN) or (y > g and x < 100)
            tip = f"{mlabel(m)} {d} · 영업이익 달성률 {pct(x)} · 연체 비중 {pct(y)} (연체 {fmt(v['overdue'])}억 / 채권 {fmt(v['ar'])}억)"
            o.append(f'<g class="pt{" warn" if warn else ""}" data-d="{esc(d)}"><circle cx="{X(x):.1f}" cy="{Y(y):.1f}" r="9" tabindex="0" '
                     f'data-tip="{esc(tip)}" aria-label="{esc(tip)}"/>'
                     f'<text x="{X(x) + 13:.1f}" y="{Y(y) + 5:.1f}">{esc(short[d])}</text></g>')
        o.append("</svg>")
        return "".join(o)

    # ---- 차트: 채권 구성(월별)
    armax = max(float(A[(m, d)]["ar"]) for m in months for d in divs)

    def ar_svg(m):
        pm = shift(m, -1) if shift(m, -1) in months else None
        W, rowh, L, R = 560, 54, 40, 150
        H = rowh * len(divs) + 30
        sc = lambda v: (W - L - R) * float(v) / armax
        o = [f'<svg viewBox="0 0 {W} {H}" role="img" aria-label="{mlabel(m)} 사업부별 월말 매출채권(정상·연체)">']
        for i, d in enumerate(divs):
            v = A[(m, d)]
            y = 10 + i * rowh
            normal = v["ar"] - v["overdue"]
            wn, wo = sc(normal), sc(v["overdue"])
            tip = (f"{mlabel(m)} {d} · 월말매출채권 {fmt(v['ar'])}억 = 정상 {fmt(normal)}억 + 연체 {fmt(v['overdue'])}억 "
                   f"(연체 비중 {pct(v['od_share'])})")
            if pm:
                pv = A[(pm, d)]
                tip += f" · 전월 채권 {fmt(pv['ar'])}억, 연체 {fmt(pv['overdue'])}억"
            o.append(f'<g class="arrow" data-d="{esc(d)}" tabindex="0" data-tip="{esc(tip)}" aria-label="{esc(tip)}">'
                     f'<text class="lbl" x="0" y="{y + 24}">{esc(short[d])}</text>'
                     f'<rect class="bar-n" x="{L}" y="{y + 8}" width="{max(wn - 1, 0):.1f}" height="22" rx="3"/>'
                     f'<rect class="bar-o" x="{L + wn + 1:.1f}" y="{y + 8}" width="{max(wo - 1, 0.5):.1f}" height="22" rx="3"/>')
            if pm:
                px = L + sc(A[(pm, d)]["ar"])
                o.append(f'<line class="prev" x1="{px:.1f}" x2="{px:.1f}" y1="{y + 3}" y2="{y + 35}"/>')
            o.append(f'<text class="val" x="{W - R + 10}" y="{y + 18}">{fmt(v["ar"])}억</text>'
                     f'<text class="sub{" red" if v["overdue"] == max(A[(m, x)]["overdue"] for x in divs) else ""}" x="{W - R + 10}" y="{y + 36}">연체 {fmt(v["overdue"])} · {pct(v["od_share"])}</text></g>')
        o.append("</svg>")
        return "".join(o)

    matrix = {m: matrix_svg(m) for m in months}
    arsvg = {m: ar_svg(m) for m in months}

    # ---- 히트맵(사업부 × 월, 영업이익 계획비 편차율)
    hm = ['<table class="heat"><thead><tr><th scope="col">사업부</th>']
    hm += [f'<th scope="col" data-m="{m}">{mlabel(m)}</th>' for m in months]
    hm.append("</tr></thead><tbody>")
    for s in divs + ["ALL"]:
        hm.append(f'<tr data-d="{esc(s)}"><th scope="row">{esc(short[s])}</th>')
        for m in months:
            v = A[(m, s)]
            dv = v["op_dev"]
            txt = pct(v["op_ach"], 0) if v["op_ach"] is not None else "손실"
            adj, flag = adj_op(m, s)
            tip = f"{mlabel(m)} {short[s]} · 영업이익 {fmt(v['op'])}억 / 계획 {fmt(v['op_plan'])}억 · 달성률 {pct(v['op_ach'])} · 계획비 편차 {pct(dv, sign=True)}"
            if flag:
                tip += f" · 일회성 조정 참고 {fmt(adj)}억"
            mark = "◆" if flag else ""
            hm.append(f'<td data-m="{m}" data-d="{esc(s)}" tabindex="0" style="--c:{heat_color(dv)};--cp:{heat_color(dv, False)}" '
                      f'data-tip="{esc(tip)}" aria-label="{esc(tip)}"{" class=strong" if dv is not None and abs(dv) >= MAJOR_PLAN else ""}>'
                      f'{txt}{mark}</td>')
        hm.append("</tr>")
    hm.append("</tbody></table>")
    heat_html = "".join(hm)

    # ---- 최근 3개월 표 + 연속 미달/초과
    def three(m):
        i = months.index(m)
        ms = months[max(0, i - 2): i + 1]
        o = ['<table class="t3"><thead><tr><th>사업부</th>']
        o += [f"<th>{mlabel(x)}<br><small>이익 달성률</small></th>" for x in ms]
        o.append("<th>연속 흐름</th><th>이익률<br><small>당월(계획)</small></th><th>연체 비중<br><small>3개월</small></th></tr></thead><tbody>")
        for s in divs + ["ALL"]:
            o.append(f'<tr data-d="{esc(s)}"><th>{esc(short[s])}</th>')
            for x in ms:
                v = A[(x, s)]
                bad = v["op_dev"] is not None and v["op_dev"] <= -MAJOR_PLAN
                o.append(f'<td class="{"red" if bad else ("good" if v["op_dev"] is not None and v["op_dev"] >= MAJOR_PLAN else "")}">{pct(v["op_ach"])}</td>')
            b, a = streak(m, s)
            st = f'<span class="red">{b}개월 연속 미달</span>' if b else (f"{a}개월 연속 초과" if a else "계획 일치")
            v = A[(m, s)]
            od = " → ".join(pct(A[(x, s)]["od_share"]) for x in ms)
            o.append(f"<td>{st}</td><td>{pct(v['margin'])} <small>({pct(v['plan_margin'])})</small></td><td>{od}</td></tr>")
        o.append("</tbody></table>")
        return "".join(o)

    threes = {m: three(m) for m in months}

    # ---- 주요 이슈 및 조치계획(사업부별 한 행) + 미결정 질문
    def issues(m):
        i = months.index(m)
        pm = months[i - 1] if i else None
        ym = shift(m, -12) if shift(m, -12) in months else None
        od_inc = {d: (A[(m, d)]["overdue"] - A[(pm, d)]["overdue"]) if pm else None for d in divs}
        top_od = max(divs, key=lambda d: (od_inc[d] if od_inc[d] is not None else D(-999)))
        rows_out, questions = [], []
        for d in divs:
            v = A[(m, d)]
            P = A[(pm, d)] if pm else None
            yt = ytd(m, d)
            facts, acts, score, fav = [], [], D(0), []
            b, a = streak(m, d)
            prev_major = P is not None and P["op_dev"] is not None and abs(P["op_dev"]) >= MAJOR_PLAN and \
                ((P["op_dev"] < 0) == (v["op_dev"] < 0))
            if v["op_dev"] is not None and abs(v["op_dev"]) >= MAJOR_PLAN:
                if v["op_dev"] < 0:
                    score += abs(v["op"] - v["op_plan"]) * 3
                    facts.append(f'<b class="red">영업이익 {fmt(v["op"])}억, 계획비 {fmt(v["op"] - v["op_plan"], sign=True)}억 ({pct(v["op_ach"])})</b>'
                                 + (f' · {b}개월 연속 미달' if b > 1 else ""))
                    if v["sales_dev"] is not None and v["sales_dev"] > 0:
                        facts.append(f'매출은 계획 {pct(v["sales_ach"])}인데 이익률 {pct(v["margin"])} (계획 {pct(v["plan_margin"])}) — 매출 증가가 이익으로 연결되지 않음')
                    if prev_major:
                        acts.append("반복 편차 → 계약·제품별 원가와 할인 영향 <b>근거자료 요청</b>")
                    else:
                        acts.append("첫 주요 편차 → 현업 원인 설명 우선 청취 후 가설 검증")
                else:
                    fav.append(f'영업이익 {fmt(v["op"])}억, 계획비 {fmt(v["op"] - v["op_plan"], sign=True)}억 ({pct(v["op_ach"])})'
                               + (f' · {a}개월 연속 초과' if a > 1 else ""))
                    acts.append("초과 요인을 경상·일회성으로 분리해 반복 가능성 확인")
            if P is not None and P["op_dev"] is not None and v["op_dev"] is not None and (P["op_dev"] >= 0) != (v["op_dev"] >= 0):
                facts.append(f'방향 전환: 전월 계획비 {pct(P["op_dev"], sign=True)} → 당월 {pct(v["op_dev"], sign=True)}')
            if v["sales_dev"] is not None and abs(v["sales_dev"]) >= MAJOR_PLAN and not (v["op_dev"] is not None and v["op_dev"] <= -MAJOR_PLAN):
                (facts if v["sales_dev"] < 0 else fav).append(f'매출 계획비 {pct(v["sales_dev"], sign=True)} ({fmt(v["sales"])}억)')
            ytd_dev = deviation(yt["op"], yt["op_plan"])
            if ytd_dev is not None and abs(ytd_dev) >= MAJOR_PLAN:
                (facts if ytd_dev < 0 else fav).append(f'누계 영업이익 {fmt(yt["op"])}억, 계획비 {fmt(yt["op"] - yt["op_plan"], sign=True)}억 ({pct(ytd_dev, sign=True)})')
                if ytd_dev < 0:
                    score += abs(yt["op"] - yt["op_plan"]) / 4
            if ym:
                yd = deviation(v["op"], A[(ym, d)]["op"])
                if yd is not None and abs(yd) >= MAJOR_YOY:
                    (facts if yd < 0 else fav).append(f'전년 동월 대비 영업이익 {pct(yd, sign=True)} ({fmt(A[(ym, d)]["op"])}→{fmt(v["op"])}억)')
            if pm and od_inc[d] is not None:
                if d == top_od and od_inc[d] > 0:
                    score += od_inc[d] * 2
                    facts.append(f'<b class="red">연체채권 {fmt(P["overdue"])}→{fmt(v["overdue"])}억 ({fmt(od_inc[d], sign=True)}억), 연체 비중 {pct(v["od_share"])}</b> · '
                                 f'매출채권 {fmt(P["ar"])}→{fmt(v["ar"])}억 · 그룹 연체의 {pct(rate(v["overdue"], A[(m, "ALL")]["overdue"]))}')
                    acts.append("고객별 연체 내역·회수 예정일·고객 확인서 확보, <b>주간 회수 점검</b>")
                elif od_inc[d] < 0 and v["overdue"] >= A[(m, "ALL")]["overdue"] / len(divs):
                    fav.append(f'연체채권 {fmt(P["overdue"])}→{fmt(v["overdue"])}억 ({fmt(od_inc[d], sign=True)}억) 감소, 잔액은 여전히 {fmt(v["overdue"])}억')
            # 업무메모(당월 + 직전 2개월)
            ms3 = months[max(0, i - 2): i + 1]
            notes = [x for x in memos if x["div"] == d and x["m"] in ms3]
            for x in sorted(notes, key=lambda z: z["m"], reverse=True):
                tag = "fact" if x["kind"] == "확인된 사실" else "est"
                facts.append(f'<span class="tag {tag}">{esc(x["kind"])} {mlabel(x["m"])}</span> {esc(x["text"])}')
            one = [(x, oneoff[(x, d)]) for x in ms3 if (x, d) in oneoff]
            if one:
                adjs = ", ".join(f"{mlabel(x)} {fmt(adj_op(x, d)[0])}억(공시 {fmt(A[(x, d)]['op'])}억)" for x, _ in one)
                facts.append(f'일회성 제외 참고 영업이익: {adjs}')
                acts.append("일회성 제외 경상 이익 기준으로 계획 달성 여부 재평가")
            if not facts and not fav:
                continue
            if not facts:
                score = D(0)
            rows_out.append((score, d, facts, fav, acts, prev_major))
        rows_out.sort(key=lambda r: (-r[0], r[1]))
        html_rows = []
        for rank, (score, d, facts, fav, acts, prev_major) in enumerate(rows_out, 1):
            pri = "즉시 대응" if score > 0 and rank <= 2 else ("점검" if score > 0 else "유리 편차 확인")
            ftxt = "".join(f"<li>{f}</li>" for f in facts) + "".join(f'<li class="fav">유리 · {f}</li>' for f in fav)
            atxt = "".join(f"<li>{a}</li>" for a in dict.fromkeys(acts)) or "<li>모니터링</li>"
            html_rows.append(f'<tr data-d="{esc(d)}"><td><b class="dv">{esc(short[d])}</b><span class="pri p{0 if pri == "즉시 대응" else 1 if pri == "점검" else 2}">{pri}</span></td>'
                             f'<td><ul>{ftxt}</ul></td><td><ul>{atxt}</ul><span class="tag sug">제안</span></td>'
                             f'<td>{esc(short[d])} 사업부장<br>{"다음 주 1차 보고" if pri == "즉시 대응" else "다음 월 리뷰 전"}<br><span class="tag sug">제안</span></td></tr>')
        # 미결정 질문(최대 5)
        for score, d, facts, fav, acts, prev_major in rows_out:
            v = A[(m, d)]
            if len(questions) >= 5:
                break
            if d == top_od and pm and od_inc[d] > 0:
                questions.append((d, f"{short[d]} 연체채권 {fmt(v['overdue'])}억 회수 관리 수준",
                                  "① 주간 회수 점검 + 책임자 지정 ② 월간 점검 유지 ③ 현업 설명 청취 후 결정",
                                  f"{SHEET}!I{by[(m, d)]['row']}, {cell(m, d, 'ar')}"))
            if v["op_dev"] is not None and v["op_dev"] <= -MAJOR_PLAN:
                questions.append((d, f"{short[d]} 영업이익 계획비 {fmt(v['op'] - v['op_plan'], sign=True)}억 원인 검증 방식",
                                  "① 계약·제품별 수익성 자료 요구 ② 현업 설명 우선 ③ 계획 재설정 검토",
                                  f"{cell(m, d, 'op')}, {cell(m, d, 'op_plan')}"))
            elif v["op_dev"] is not None and v["op_dev"] >= MAJOR_PLAN and len(questions) < 4:
                questions.append((d, f"{short[d]} 초과 이익({pct(v['op_ach'])})의 연간 전망 반영 여부",
                                  "① 반복 가능 요인만 반영 ② 반영 보류 ③ 전액 반영",
                                  f"{cell(m, d, 'op')}, {cell(m, d, 'op_plan')}"))
        questions = questions[:5]
        reqs = []
        for score, d, facts, fav, acts, prev_major in rows_out:
            for a in dict.fromkeys(acts):
                if "근거자료" in a or "연체 내역" in a:
                    reqs.append(f"{short[d]}: " + re.sub(r"<[^>]+>", "", a).split("→")[-1].strip())
            notes = [x for x in memos if x["div"] == d and x["m"] == m and x["note"] and "미제공" in x["note"]]
            for x in notes:
                reqs.append(f"{short[d]}: {x['note']} (업무메모)")
        return "".join(html_rows), questions, reqs

    iss, qs, reqs = {}, {}, {}
    for m in months:
        iss[m], qs[m], rq = issues(m)
        reqs[m] = "".join(f"<li>{esc(x)}</li>" for x in dict.fromkeys(rq))

    # ---- 경영진 한 줄 요약(월·범위별 코드 생성)
    def brief(m, s):
        v = A[(m, s)]
        i = months.index(m)
        pm = months[i - 1] if i else None
        parts = [f"{short[s]} 영업이익 <b>{fmt(v['op'])}억</b>, 계획비 {fmt(v['op'] - v['op_plan'], sign=True)}억 ({pct(v['op_ach'])})"]
        if s == "ALL":
            miss = [f"{short[d]} {pct(A[(m, d)]['op_ach'])}" for d in divs if A[(m, d)]["op_dev"] is not None and A[(m, d)]["op_dev"] <= -MAJOR_PLAN]
            if miss:
                parts.append('이익 주요 미달 <b class="red">' + ", ".join(miss) + "</b>")
            if pm:
                top = max(divs, key=lambda d: A[(m, d)]["overdue"])
                parts.append(f"연체채권 {fmt(v['overdue'])}억 (전월비 {fmt(v['overdue'] - A[(pm, s)]['overdue'], sign=True)}억), 최대 {short[top]} {fmt(A[(m, top)]['overdue'])}억")
        else:
            parts.append(f"이익률 {pct(v['margin'])} (계획 {pct(v['plan_margin'])})")
            if pm:
                parts.append(f"연체 {fmt(v['overdue'])}억 (전월비 {fmt(v['overdue'] - A[(pm, s)]['overdue'], sign=True)}억)")
        return " · ".join(parts)

    briefs = {f"{m}|{s}": brief(m, s) for m in months for s in scopes}

    # ---- 월별 수치표(범위별)
    def monthly_table(s):
        o = ['<table class="mt"><thead><tr><th>월</th><th>매출(계획)</th><th>영업이익(계획)</th><th>달성률</th><th>이익률</th>'
             '<th>신규수주</th><th>매출채권</th><th>연체(비중)</th></tr></thead><tbody>']
        for m in months:
            v = A[(m, s)]
            o.append(f'<tr data-m="{m}"><td>{mlabel(m)}</td><td>{fmt(v["sales"])} ({fmt(v["sales_plan"])})</td>'
                     f'<td>{fmt(v["op"])} ({fmt(v["op_plan"])})</td><td>{pct(v["op_ach"])}</td><td>{pct(v["margin"])}</td>'
                     f'<td>{fmt(v["orders"])}</td><td>{fmt(v["ar"])}</td><td>{fmt(v["overdue"])} ({pct(v["od_share"])})</td></tr>')
        o.append("</tbody></table>")
        return "".join(o)

    mtables = {s: monthly_table(s) for s in scopes}

    # ---- 검산 HTML(월·범위별)
    audit_html = {}
    for r in audit_rows:
        key = f"{r['월']}|{[k for k, v in short.items() if v == r['범위']][0]}"
        audit_html.setdefault(key, []).append(
            f"<tr><td>{esc(r['지표'])}</td><td>{esc(r['산식'])}</td><td>{esc(r['입력값'])}</td>"
            f"<td class='source'>{esc(r['출처'])}</td><td>{esc(r['표시값'])} {esc(r['단위'] if r['단위'] != '억원' else '억')}</td></tr>")
    audit_html = {k: "".join(v) for k, v in audit_html.items()}

    memo_html = "".join(f"<tr><td>{esc(x['m'])}</td><td>{esc(x['div'])}</td><td><span class='tag {'fact' if x['kind'] == '확인된 사실' else 'est'}'>{esc(x['kind'])}</span></td>"
                        f"<td>{esc(x['text'])}</td><td>{esc(x['note'])}</td><td class='source'>{MEMO_SHEET}!{x['row']}행</td></tr>" for x in memos)
    check_html = "".join(f"<tr><td>{esc(a)}</td><td>{esc(b)}</td><td>{esc(c)}</td></tr>" for a, b, c in checks)
    oneoff_html = "".join(f"<li>{esc(d)} {mlabel(m)}: 공시 영업이익 {fmt(A[(m, d)]['op'])}억 → 참고 {fmt(adj_op(m, d)[0])}억 "
                          f"({'정산수익 차감' if v[1] < 0 else '보상비 가산'} {fmt(abs(v[1]))}억, 업무메모 확인된 사실)</li>"
                          for (m, d), v in sorted(oneoff.items()))

    q_html = {m: "".join(f'<li data-d="{esc(d)}"><b>{esc(t)}</b><span>선택지 {esc(o)}</span><small class="source">근거 {esc(src_)}</small></li>'
                         for d, t, o, src_ in qs[m]) for m in months}

    # ---- 검산 CSV
    with open(out / "검산자료.csv", "w", newline="", encoding="utf-8-sig") as f:
        w = csv.DictWriter(f, fieldnames=list(audit_rows[0].keys()))
        w.writeheader()
        w.writerows(audit_rows)

    payload = {
        "months": months, "scopes": scopes, "short": short, "target": target,
        "views": views, "briefs": briefs, "trend": trend_svgs, "matrix": matrix, "ar": arsvg,
        "three": threes, "issues": iss, "reqs": reqs, "questions": q_html, "mtables": mtables, "audit": audit_html,
    }
    data_json = json.dumps(payload, ensure_ascii=False).replace("</", "<\\/")
    tpl = (HERE / "template.html").read_text(encoding="utf-8")
    page = (tpl.replace("/*FONTS*/", font_css(HERE / "fonts"))
               .replace("__DATA__", data_json)
               .replace("__HEAT__", heat_html)
               .replace("__CHECKS__", check_html)
               .replace("__MEMOS__", memo_html)
               .replace("__ONEOFF__", oneoff_html)
               .replace("__TITLE__", f"{target[:4]}/{target[5:]} 경영실적 관련")
               .replace("__SRC__", esc(f"{src.name} · SHA-256 {sha[:16]}… · 생성 {datetime.now():%Y-%m-%d %H:%M}"))
               .replace("__GEN__", esc(datetime.now().strftime("%Y-%m-%d"))))
    (out / "index.html").write_text(page, encoding="utf-8")
    print(f"OK {out / 'index.html'} ({len(page) // 1024} KB), 대상월 {target}, 검산행 {len(audit_rows)}")
    for c in checks:
        print(" -", " | ".join(c))


if __name__ == "__main__":
    main()
