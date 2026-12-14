"""검산: 엑셀 원본에서 독립적으로 다시 계산해 docs/index.html 의 숫자와 대조한다.

사용법: python 도구/check_dashboard.py 2026-11-24

make_dashboard.py 의 코드를 쓰지 않는다 (pandas 대신 openpyxl 로 셀을 직접 읽음).
데이터/ 는 읽기만 한다.
"""
import json
import re
import sys
from collections import Counter, defaultdict
from pathlib import Path

import openpyxl

ROOT = Path(__file__).resolve().parent.parent
DATA = ROOT / "데이터"
HTML = ROOT / "docs" / "index.html"


def rows(path, sheet=None):
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    ws = wb[sheet] if sheet else wb.worksheets[0]
    it = ws.iter_rows(values_only=True)
    head = next(it)
    return [dict(zip(head, r)) for r in it]


def d10(v):
    return str(v)[:10]


def main():
    sys.stdout.reconfigure(encoding="utf-8")
    day = sys.argv[1]
    m = day[:7]
    prod_all = rows(DATA / f"생산실적_{m}.xlsx")
    qc = {r["로트번호"]: r for r in rows(DATA / f"품질검사_{m}.xlsx", "검사결과")}
    spec = {r["강종"]: r for r in rows(DATA / f"품질검사_{m}.xlsx", "강종별규격")}
    defects = rows(DATA / f"불량이력_{m}.xlsx")
    std = {r["라인"]: r for r in rows(DATA / "관리기준.xlsx")}

    prod = [r for r in prod_all if d10(r["일자"]) == day]
    all_lots = {r["로트번호"] for r in prod_all}

    # ---- 오류 로트 (독립 구현)
    bad = set()
    cnt = Counter(r["로트번호"] for r in prod)
    bad |= {k for k, v in cnt.items() if v > 1}
    for r in prod:
        if r["생산량(톤)"] is None:
            bad.add(r["로트번호"])
        elif r["생산량(톤)"] > r["계획량(톤)"] * 1.5:
            bad.add(r["로트번호"])
        q = qc.get(r["로트번호"])
        if q is None:
            bad.add(r["로트번호"])
            continue
        s = spec[q["강종"]]
        in_spec = abs(q["실측두께(mm)"] - q["목표두께(mm)"]) <= s["두께공차(±mm)"] and \
            s["인장강도_하한(MPa)"] <= q["인장강도(MPa)"] <= s["인장강도_상한(MPa)"]
        if in_spec != (q["판정"] == "합격"):
            bad.add(r["로트번호"])
    orphans = [f for f in defects if d10(f["발생일시"]) == day and f["로트번호"] not in all_lots]
    n_issue_expected = len(bad) + len(orphans)

    # ---- 라인별 재계산
    seen = set()
    agg = defaultdict(lambda: dict(n=0, plan=0.0, out=0.0, q=0, ok=0, defw=0.0, down=0))
    used = set()
    for r in prod:
        lot = r["로트번호"]
        if lot in bad or lot in seen:
            continue
        seen.add(lot)
        used.add(lot)
        a = agg[r["라인"]]
        a["n"] += 1
        a["plan"] += r["계획량(톤)"]
        a["out"] += r["생산량(톤)"]
        a["down"] += r["비가동(분)"]
        a["q"] += 1
        a["ok"] += qc[lot]["판정"] == "합격"
    line_of = {r["로트번호"]: r["라인"] for r in prod}
    types = defaultdict(lambda: defaultdict(lambda: [0, 0.0]))  # 라인 → 유형 → [건수, 중량]
    for f in defects:
        if f["로트번호"] in used:
            ln = line_of[f["로트번호"]]
            agg[ln]["defw"] += f["불량중량(톤)"]
            types[ln][f["불량유형"]][0] += 1
            types[ln][f["불량유형"]][1] += f["불량중량(톤)"]

    expected_rows = []
    T = dict(n=0, plan=0.0, out=0.0, q=0, ok=0, defw=0.0, down=0)
    excl = Counter(line_of[l] for l in bad if l in line_of)
    for line in sorted(std):
        a = agg[line]
        for k in T:
            T[k] += a[k]
        expected_rows.append([line, str(a["n"]), f"{a['plan']:,.1f}", f"{a['out']:,.1f}",
                              f"{a['out'] / a['plan'] * 100:.1f}%", f"{a['ok']}/{a['q']}",
                              f"{a['ok'] / a['q'] * 100:.1f}%", f"{a['defw']:,.2f}",
                              f"{a['defw'] / a['out'] * 100:.2f}%", str(a["down"]), str(excl[line])])
    expected_rows.append(["전체", str(T["n"]), f"{T['plan']:,.1f}", f"{T['out']:,.1f}",
                          f"{T['out'] / T['plan'] * 100:.1f}%", f"{T['ok']}/{T['q']}",
                          f"{T['ok'] / T['q'] * 100:.1f}%", f"{T['defw']:,.2f}",
                          f"{T['defw'] / T['out'] * 100:.2f}%", str(T["down"]), str(len(bad & set(line_of)))])
    expected_cards = [f"{T['out']:,.1f}톤", f"{T['out'] / T['plan'] * 100:.1f}%",
                      f"{T['ok'] / T['q'] * 100:.1f}%", f"{T['defw'] / T['out'] * 100:.2f}%"]

    # 관리기준 이탈 수
    n_breach = 0
    for line in std:
        a, s = agg[line], std[line]
        n_breach += a["out"] / a["plan"] * 100 < s["목표달성률(%)"]
        n_breach += a["ok"] / a["q"] * 100 < s["목표합격률(%)"]
        n_breach += a["defw"] / a["out"] * 100 > s["불량률관리한계(%)"]
    n_breach += sum(1 for r in prod if r["로트번호"] in used and r["비가동(분)"] >= std[r["라인"]]["비가동사유필수(분)"]
                    and not r["비가동사유"])

    # ---- HTML 읽기
    h = HTML.read_text(encoding="utf-8")
    strip = lambda s: re.sub(r"\s*⚠\s*", "", re.sub(r"<[^>]+>", "", s)).strip()
    cards = [strip(c) for c in re.findall(r'<div class="cval">(.*?)</div>', h)]
    body = re.search(r"라인별 현황.*?<tbody>(.*?)</tbody>", h, re.S).group(1)
    got_rows = [[strip(c) for c in re.findall(r"<t[hd][^>]*>(.*?)</t[hd]>", tr)]
                for tr in re.findall(r"<tr[^>]*>(.*?)</tr>", body, re.S)]
    n_breach_html = int(re.search(r"관리기준 이탈 \((\d+)건\)", h).group(1))
    n_issue_html = int(re.search(r"데이터 확인 필요 \((\d+)건\)", h).group(1))
    issue_part = h[h.index("데이터 확인 필요 ("):]
    lots_listed = set(re.findall(r"HR\d{4}-\d{4}", issue_part))

    # ---- 대조
    fails = 0

    def check(name, exp, got):
        nonlocal fails
        ok = exp == got
        fails += not ok
        print(f"{'OK  ' if ok else 'FAIL'} {name}: 기대 {exp} / HTML {got}")

    check("기준일 표시", True, f"기준일 <strong>{day}</strong>" in h)
    check("카드 4개", expected_cards, cards)
    for e, g in zip(expected_rows, got_rows):
        check(f"표 {e[0]}", e, g)
    check("표 행 수", len(expected_rows), len(got_rows))
    check("관리기준 이탈 건수", n_breach, n_breach_html)
    check("데이터 확인 필요 건수", n_issue_expected, n_issue_html)
    check("확인 필요 로트 목록", sorted(bad | {f['로트번호'] for f in orphans}), sorted(lots_listed))

    # ---- 툴팁 데이터 대조
    tips = json.loads(re.search(r'<script type="application/json" id="tipdata">(.*?)</script>', h, re.S)
                      .group(1).replace("<\\/", "</"))
    for line in sorted(std):
        a, s = agg[line], std[line]
        rate, dr = a["out"] / a["plan"] * 100, a["defw"] / a["out"] * 100
        tr, td = tips[f"rate:{line}"], tips[f"def:{line}"]
        rr, dd = dict((x[0], x[1]) for x in tr["rows"]), dict((x[0], x[1]) for x in td["rows"])
        check(f"툴팁 {line} 달성률",
              [f"{rate:.1f}%", f"{rate - s['목표달성률(%)']:+.1f}%p (목표 {s['목표달성률(%)']}%)",
               f"{a['out']:,.1f}톤 / {a['plan']:,.1f}톤", f"{a['out'] - a['plan']:+,.1f}톤",
               f"{a['n']}개 (오류 제외 {excl[line]}개)", rate < s["목표달성률(%)"]],
              [tr["value"], rr["목표 대비"], rr["생산량 / 계획량"], rr["계획 대비"], rr["집계 로트"], tr["bad"]])
        exp_types = sorted([t, f"{n}건 · {w:,.2f}톤"] for t, (n, w) in types[line].items())
        got_types = sorted([x[0], x[1]] for x in td["rows"] if len(x) > 2)
        check(f"툴팁 {line} 불량률",
              [f"{dr:.2f}%", f"{dr - s['불량률관리한계(%)']:+.2f}%p (한계 {s['불량률관리한계(%)']}%)",
               f"{a['defw']:,.2f}톤 / {a['out']:,.1f}톤", f"{sum(n for n, _ in types[line].values())}건",
               exp_types, dr > s["불량률관리한계(%)"]],
              [td["value"], dd["한계 대비"], dd["불량중량 / 생산량"], dd["불량 건수"], got_types, td["bad"]])

    # 외부 참조 금지 (인라인 스크립트는 허용, src 로 불러오는 스크립트는 금지)
    ext = re.findall(r"https?://|\ssrc=|<link|@import|<script[^>]*\bsrc", h, re.I)
    check("외부 참조 0개", 0, len(ext))
    check("인라인 스크립트에 수치 계산 없음(툴팁 표시만)", False,
          bool(re.search(r"<script>(?:(?!</script>).)*?(toFixed|parseFloat|Number\()", h, re.S)))
    print(f"\n결과: {'전부 일치' if not fails else f'불일치 {fails}건'}")
    sys.exit(1 if fails else 0)


if __name__ == "__main__":
    main()
