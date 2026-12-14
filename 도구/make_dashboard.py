"""일일 생산·품질 현황 대시보드 생성기.

사용법: python 도구/make_dashboard.py 2026-11-24  →  docs/index.html

- 데이터/ 는 읽기만 한다.
- '데이터 확인 필요' 로 판정된 로트는 값을 고치지 않고 화면에 그대로 보여 주되,
  생산·검사·불량 집계에서는 로트 전체를 제외한다 (오류로 제외).
"""
import html
import json
import sys
from datetime import datetime
from pathlib import Path

import pandas as pd

ROOT = Path(__file__).resolve().parent.parent
DATA = ROOT / "데이터"
OUT = ROOT / "docs" / "index.html"

RATE_LIMIT = 150.0  # 행 단위 달성률(%) 이 이 값을 넘으면 오류


# ================================================================ 읽기
def _date_str(s):
    """날짜 열을 'YYYY-MM-DD' 문자열로 맞춘다 (원본 파일은 바꾸지 않음)."""
    return pd.to_datetime(s, errors="coerce").dt.strftime("%Y-%m-%d")


def load(month):
    prod = pd.read_excel(DATA / f"생산실적_{month}.xlsx")
    qc = pd.read_excel(DATA / f"품질검사_{month}.xlsx", sheet_name="검사결과")
    spec = pd.read_excel(DATA / f"품질검사_{month}.xlsx", sheet_name="강종별규격")
    defect = pd.read_excel(DATA / f"불량이력_{month}.xlsx")
    std = pd.read_excel(DATA / "관리기준.xlsx")

    prod["일자"] = _date_str(prod["일자"])
    prod["엑셀행"] = prod.index + 2  # 헤더가 1행
    qc["검사일"] = _date_str(qc["검사일"])
    defect["발생일"] = _date_str(defect["발생일시"])
    return prod, qc, spec, defect, std


# ================================================================ 집계
def find_issues(day, d, prod, qc, spec, defect):
    """'데이터 확인 필요' 목록. 각 항목의 로트는 집계에서 제외된다."""
    issues = []

    def add(구분, 파일, r_lot, 라인, 내용):
        issues.append(dict(구분=구분, 파일=파일, 로트=r_lot, 라인=라인, 내용=내용))

    rate = d["생산량(톤)"] / d["계획량(톤)"] * 100
    for _, r in d[d["생산량(톤)"].isna()].iterrows():
        add("생산량 빈칸", "생산실적", r["로트번호"], r["라인"],
            f"엑셀 {r['엑셀행']}행 생산량 빈칸 (계획 {r['계획량(톤)']}톤)")
    for i, r in d[rate > RATE_LIMIT].iterrows():
        add("달성률 150% 초과", "생산실적", r["로트번호"], r["라인"],
            f"엑셀 {r['엑셀행']}행 생산량 {r['생산량(톤)']:,}톤 / 계획 {r['계획량(톤)']}톤 = {rate[i]:,.1f}%")
    for lot, g in d[d["로트번호"].duplicated(keep=False)].groupby("로트번호"):
        add("로트 중복", "생산실적", lot, g["라인"].iloc[0],
            f"엑셀 {', '.join(map(str, g['엑셀행']))}행에 같은 로트 {len(g)}번 기록")

    lots_day = set(d["로트번호"])
    line_of = d.drop_duplicates("로트번호").set_index("로트번호")["라인"]
    q = qc[qc["로트번호"].isin(lots_day)].merge(spec, on="강종", how="left")
    ok_spec = ((q["실측두께(mm)"] - q["목표두께(mm)"]).abs() <= q["두께공차(±mm)"]) & \
        q["인장강도(MPa)"].between(q["인장강도_하한(MPa)"], q["인장강도_상한(MPa)"])
    for _, r in q[(q["판정"] == "합격") != ok_spec].iterrows():
        add("판정·규격 불일치", "품질검사", r["로트번호"], line_of[r["로트번호"]],
            f"판정 '{r['판정']}' / 실측두께 {r['실측두께(mm)']}mm (목표 {r['목표두께(mm)']} ±{r['두께공차(±mm)']}), "
            f"인장강도 {r['인장강도(MPa)']}MPa ({r['인장강도_하한(MPa)']}~{r['인장강도_상한(MPa)']})")
    for lot in sorted(lots_day - set(qc["로트번호"])):
        add("검사 기록 없음", "품질검사", lot, line_of[lot], "검사결과 시트에 이 로트가 없음")

    orphan = defect[(defect["발생일"] == day) & ~defect["로트번호"].isin(prod["로트번호"])]
    for _, r in orphan.iterrows():
        add("생산실적에 없는 로트", "불량이력", r["로트번호"], r["라인"],
            f"{r['발생일시']} {r['불량유형']} {r['불량중량(톤)']}톤")
    return pd.DataFrame(issues, columns=["구분", "파일", "로트", "라인", "내용"])


def aggregate(day, prod, qc, spec, defect, std):
    d = prod[prod["일자"] == day].copy()
    if d.empty:
        raise SystemExit(f"{day} 생산실적이 없습니다.")

    issues = find_issues(day, d, prod, qc, spec, defect)
    bad_lots = set(issues["로트"])
    used = d[~d["로트번호"].isin(bad_lots)]
    lots_used = set(used["로트번호"])
    q_used = qc[qc["로트번호"].isin(lots_used)].merge(used[["로트번호", "라인"]], on="로트번호")
    f_used = defect[defect["로트번호"].isin(lots_used)]

    rows = []
    for line in sorted(std["라인"].unique()):
        u = used[used["라인"] == line]
        ql = q_used[q_used["라인"] == line]
        fl = f_used[f_used["라인"] == line]
        plan, out = u["계획량(톤)"].sum(), u["생산량(톤)"].sum()
        n_q, n_ok = len(ql), int((ql["판정"] == "합격").sum())
        bad = fl["불량중량(톤)"].sum()
        rows.append({
            "라인": line,
            "로트수": len(u),
            "계획량(톤)": plan,
            "생산량(톤)": out,
            "달성률(%)": out / plan * 100 if plan else None,
            "검사로트": n_q,
            "합격": n_ok,
            "합격률(%)": n_ok / n_q * 100 if n_q else None,
            "불량건수": len(fl),
            "불량중량(톤)": bad,
            "불량률(%)": bad / out * 100 if out else None,
            "비가동(분)": int(u["비가동(분)"].sum()),
            "제외로트": len(set(d.loc[d["라인"] == line, "로트번호"]) & bad_lots),
            # 툴팁용: (불량유형, 건수, 중량) — 중량 큰 순
            "불량유형": sorted(((t, len(g), g["불량중량(톤)"].sum()) for t, g in fl.groupby("불량유형")),
                           key=lambda x: -x[2]),
        })
    lines = pd.DataFrame(rows)

    plan, out = lines["계획량(톤)"].sum(), lines["생산량(톤)"].sum()
    n_q, n_ok, bad = lines["검사로트"].sum(), lines["합격"].sum(), lines["불량중량(톤)"].sum()
    total = {
        "기준일": day,
        "생산량(톤)": out,
        "계획량(톤)": plan,
        "달성률(%)": out / plan * 100,
        "합격률(%)": n_ok / n_q * 100 if n_q else None,
        "불량률(%)": bad / out * 100 if out else None,
        "집계로트": len(lots_used),
        "제외로트": len(set(d["로트번호"]) & bad_lots),
        "확인필요건수": len(issues),
    }

    # 관리기준 이탈
    breaches = []
    s = std.set_index("라인")
    for _, r in lines.iterrows():
        b = s.loc[r["라인"]]
        if r["달성률(%)"] is not None and r["달성률(%)"] < b["목표달성률(%)"]:
            breaches.append(dict(라인=r["라인"], 로트="", 항목="달성률",
                                 내용=f"{r['달성률(%)']:.1f}% (목표 {b['목표달성률(%)']}% 미달)"))
        if r["합격률(%)"] is not None and r["합격률(%)"] < b["목표합격률(%)"]:
            breaches.append(dict(라인=r["라인"], 로트="", 항목="합격률",
                                 내용=f"{r['합격률(%)']:.1f}% (목표 {b['목표합격률(%)']}% 미달)"))
        if r["불량률(%)"] is not None and r["불량률(%)"] > b["불량률관리한계(%)"]:
            breaches.append(dict(라인=r["라인"], 로트="", 항목="불량률",
                                 내용=f"{r['불량률(%)']:.2f}% (한계 {b['불량률관리한계(%)']}% 초과)"))
    uu = used.merge(std[["라인", "비가동사유필수(분)"]], on="라인")
    for _, r in uu[(uu["비가동(분)"] >= uu["비가동사유필수(분)"]) & uu["비가동사유"].isna()].iterrows():
        breaches.append(dict(라인=r["라인"], 로트=r["로트번호"], 항목="비가동 사유 누락",
                             내용=f"비가동 {r['비가동(분)']}분인데 사유 빈칸 ({r['비가동사유필수(분)']}분 이상은 필수)"))

    return dict(total=total, lines=lines, std=s,
                issues=issues, breaches=pd.DataFrame(breaches, columns=["라인", "로트", "항목", "내용"]))


# ================================================================ HTML
E = html.escape


def fmt(v, nd=1, unit=""):
    if v is None or (isinstance(v, float) and pd.isna(v)):
        return "—"
    return f"{v:,.{nd}f}{unit}"


def bar_chart(title, items, ref, ref_label, bad_if, nd, unit, tip_prefix):
    """가로 막대그래프(인라인 SVG). items=[(라인, 값)], ref=기준선 값.
    각 막대는 data-tip="{tip_prefix}:{라인}" 으로 툴팁 데이터(JSON)와 연결된다."""
    W, row_h, left, right, top = 560, 44, 84, 110, 28
    H = top + row_h * len(items) + 30
    vals = [v for _, v in items if v is not None]
    vmax = max(vals + [ref]) * 1.15 or 1
    pw = W - left - right
    x = lambda v: left + pw * v / vmax

    out = [f'<svg viewBox="0 0 {W} {H}" role="img" aria-label="{E(title)}" class="chart">']
    # 눈금
    step = _nice_step(vmax)
    t = 0.0
    while t <= vmax + 1e-9:
        out.append(f'<line class="grid" x1="{x(t):.1f}" x2="{x(t):.1f}" y1="{top - 6}" y2="{H - 26}"/>')
        out.append(f'<text class="tick" x="{x(t):.1f}" y="{H - 10}" text-anchor="middle">{t:g}{unit}</text>')
        t += step
    for i, (name, v) in enumerate(items):
        y = top + i * row_h
        bh = 22
        out.append(f'<text class="cat" x="{left - 10}" y="{y + bh / 2 + 5}" text-anchor="end">{E(name)}</text>')
        if v is None:
            out.append(f'<text class="val" x="{left + 4}" y="{y + bh / 2 + 5}">값 없음</text>')
            continue
        bad = bad_if(v)
        w = max(x(v) - left, 1)
        r = min(4, w / 2)
        # 기준선 쪽(왼쪽)은 각지게, 데이터 끝(오른쪽)만 둥글게
        path = (f"M{left},{y} H{left + w - r} Q{left + w},{y} {left + w},{y + r} "
                f"V{y + bh - r} Q{left + w},{y + bh} {left + w - r},{y + bh} H{left} Z")
        summary = f'{name} {title.replace("라인별 ", "")} {fmt(v, nd, unit)}{" — 기준 이탈" if bad else ""}'
        out.append(f'<g class="mark{" bad" if bad else ""}" tabindex="0" data-tip="{E(tip_prefix)}:{E(name)}"'
                   f' aria-label="{E(summary)}"><title>{E(summary)}</title>'
                   f'<rect class="hit" x="{left}" y="{y - 8}" width="{pw + right}" height="{bh + 16}"/>'
                   f'<path class="bar" d="{path}"/></g>')
        label = fmt(v, nd, unit) + ("  ⚠ 이탈" if bad else "")
        out.append(f'<text class="val{" badtxt" if bad else ""}" x="{left + w + 6}" y="{y + bh / 2 + 5}">{E(label)}</text>')
    rx = x(ref)
    out.append(f'<line class="ref" x1="{rx:.1f}" x2="{rx:.1f}" y1="{top - 10}" y2="{H - 26}"/>')
    out.append(f'<text class="reflab" x="{rx:.1f}" y="{top - 14}" text-anchor="middle">{E(ref_label)}</text>')
    out.append("</svg>")
    return "\n".join(out)


def _nice_step(vmax):
    raw = vmax / 5
    mag = 10 ** len(str(int(raw))) / 10 if raw >= 1 else 0.1
    for m in (1, 2, 2.5, 5, 10):
        if raw <= m * mag:
            return m * mag
    return 10 * mag


def tip_data(L, s):
    """막대 툴팁 내용. 숫자·문구는 모두 여기(파이썬)서 계산·서식화하고 JS 는 표시만 한다.
    rows 항목: [이름, 값] 또는 [이름, 값, 1] (1 = 들여쓴 하위 항목)."""
    tips = {}
    for _, r in L.iterrows():
        line, b = r["라인"], s.loc[r["라인"]]
        rate, tgt = r["달성률(%)"], b["목표달성률(%)"]
        if rate is not None and not pd.isna(rate):
            bad = rate < tgt
            tips[f"rate:{line}"] = dict(
                head=f"{line} · 달성률", value=fmt(rate, 1, "%"), bad=bool(bad),
                status="⚠ 목표 미달" if bad else "목표 달성",
                rows=[["목표 대비", f"{rate - tgt:+.1f}%p (목표 {tgt}%)"],
                      ["생산량 / 계획량", f"{fmt(r['생산량(톤)'], 1)}톤 / {fmt(r['계획량(톤)'], 1)}톤"],
                      ["계획 대비", f"{r['생산량(톤)'] - r['계획량(톤)']:+,.1f}톤"],
                      ["집계 로트", f"{r['로트수']}개 (오류 제외 {r['제외로트']}개)"]])
        dr, lim = r["불량률(%)"], b["불량률관리한계(%)"]
        if dr is not None and not pd.isna(dr):
            bad = dr > lim
            rows = [["한계 대비", f"{dr - lim:+.2f}%p (한계 {lim}%)"],
                    ["불량중량 / 생산량", f"{fmt(r['불량중량(톤)'], 2)}톤 / {fmt(r['생산량(톤)'], 1)}톤"],
                    ["불량 건수", f"{r['불량건수']}건"]]
            rows += [[t, f"{n}건 · {w:,.2f}톤", 1] for t, n, w in r["불량유형"]]
            tips[f"def:{line}"] = dict(
                head=f"{line} · 불량률", value=fmt(dr, 2, "%"), bad=bool(bad),
                status="⚠ 관리한계 초과" if bad else "관리한계 이내", rows=rows)
    # </script> 로 끝나지 않도록 '</' 를 이스케이프
    return json.dumps(tips, ensure_ascii=False).replace("</", "<\\/")


# 툴팁 표시 스크립트 (외부 라이브러리 없음, 수치 계산 없음)
TIP_JS = r"""
(function () {
  var src = document.getElementById('tipdata');
  if (!src) return;
  var data = JSON.parse(src.textContent);
  var tip = document.createElement('div');
  tip.className = 'tip';
  tip.setAttribute('role', 'tooltip');
  tip.id = 'chart-tip';
  tip.hidden = true;
  document.body.appendChild(tip);

  function el(tag, cls, text) {
    var e = document.createElement(tag);
    if (cls) e.className = cls;
    if (text != null) e.textContent = text;   // 문구는 textContent 로만 넣는다
    return e;
  }
  function fill(d) {
    tip.textContent = '';
    tip.appendChild(el('div', 'tv', d.value));
    tip.appendChild(el('div', 'th', d.head));
    tip.appendChild(el('div', 'ts' + (d.bad ? ' tsbad' : ''), d.status));
    var dl = el('dl');
    d.rows.forEach(function (r) {
      dl.appendChild(el('dt', r[2] ? 'sub' : '', r[0]));
      dl.appendChild(el('dd', r[2] ? 'sub' : '', r[1]));
    });
    tip.appendChild(dl);
  }
  function place(x, y) {
    var pad = 14, w = tip.offsetWidth, h = tip.offsetHeight;
    var left = x + pad, top = y + pad;
    if (left + w > innerWidth - 8) left = x - w - pad;
    if (top + h > innerHeight - 8) top = y - h - pad;
    tip.style.left = Math.max(8, left) + 'px';
    tip.style.top = Math.max(8, top) + 'px';
  }
  var cur = null;
  function show(g, x, y) {
    var d = data[g.getAttribute('data-tip')];
    if (!d) return;
    if (cur !== g) { fill(d); cur = g; }
    tip.hidden = false;
    place(x, y);
  }
  function hide() { tip.hidden = true; cur = null; }

  document.querySelectorAll('.chart [data-tip]').forEach(function (g) {
    var t = g.querySelector('title');
    if (t) t.remove();                       // 브라우저 기본 툴팁과 겹치지 않게
    g.setAttribute('aria-describedby', 'chart-tip');
    function at(e) { show(g, e.clientX, e.clientY); }
    g.addEventListener('pointermove', at);
    g.addEventListener('pointerdown', at);
    g.addEventListener('pointerleave', function (e) { if (e.pointerType === 'mouse') hide(); });
    g.addEventListener('focus', function () {
      var r = g.querySelector('.bar').getBoundingClientRect();
      show(g, r.right, r.top);
    });
    g.addEventListener('blur', hide);
  });
  document.addEventListener('keydown', function (e) { if (e.key === 'Escape') hide(); });
  document.addEventListener('pointerdown', function (e) {
    if (!e.target.closest || !e.target.closest('.chart [data-tip]')) hide();
  });
  addEventListener('scroll', hide, { passive: true });
})();
"""


def render(res):
    t, L, s = res["total"], res["lines"], res["std"]
    # 기준값은 세 라인이 같을 때 카드에 표기 (다르면 라인별 표에서 확인)
    def one(col):
        u = s[col].unique()
        return u[0] if len(u) == 1 else None
    tgt_rate, tgt_pass, lim_def = one("목표달성률(%)"), one("목표합격률(%)"), one("불량률관리한계(%)")

    def card(label, value, sub, bad=False):
        return (f'<div class="card{" cardbad" if bad else ""}"><div class="clabel">{E(label)}</div>'
                f'<div class="cval">{E(value)}</div><div class="csub">{E(sub)}</div></div>')

    cards = "".join([
        card("전체 생산량", fmt(t["생산량(톤)"], 1, "톤"), f"계획 {fmt(t['계획량(톤)'], 1, '톤')} · 집계 로트 {t['집계로트']}개"),
        card("달성률", fmt(t["달성률(%)"], 1, "%"), f"목표 {tgt_rate}%" if tgt_rate is not None else "",
             tgt_rate is not None and t["달성률(%)"] < tgt_rate),
        card("합격률", fmt(t["합격률(%)"], 1, "%"), f"목표 {tgt_pass}%" if tgt_pass is not None else "",
             tgt_pass is not None and t["합격률(%)"] is not None and t["합격률(%)"] < tgt_pass),
        card("불량률", fmt(t["불량률(%)"], 2, "%"), f"관리한계 {lim_def}% · 불량중량÷생산량" if lim_def is not None else "",
             lim_def is not None and t["불량률(%)"] is not None and t["불량률(%)"] > lim_def),
    ])

    def cell_bad(line, col, v):
        b = s.loc[line]
        if v is None or pd.isna(v):
            return False
        return {"달성률(%)": v < b["목표달성률(%)"], "합격률(%)": v < b["목표합격률(%)"],
                "불량률(%)": v > b["불량률관리한계(%)"]}.get(col, False)

    trs = []
    for _, r in L.iterrows():
        def td(col, nd, unit=""):
            bad = cell_bad(r["라인"], col, r[col])
            return f'<td class="num{" tbad" if bad else ""}">{fmt(r[col], nd, unit)}{" ⚠" if bad else ""}</td>'
        trs.append(
            f"<tr><th scope=row>{E(r['라인'])}</th><td class=num>{r['로트수']}</td>"
            f"<td class=num>{fmt(r['계획량(톤)'], 1)}</td><td class=num>{fmt(r['생산량(톤)'], 1)}</td>{td('달성률(%)', 1, '%')}"
            f"<td class=num>{r['합격']}/{r['검사로트']}</td>{td('합격률(%)', 1, '%')}"
            f"<td class=num>{fmt(r['불량중량(톤)'], 2)}</td>{td('불량률(%)', 2, '%')}"
            f"<td class=num>{r['비가동(분)']}</td><td class=num>{r['제외로트']}</td></tr>")
    trs.append(
        f"<tr class=tot><th scope=row>전체</th><td class=num>{t['집계로트']}</td>"
        f"<td class=num>{fmt(t['계획량(톤)'], 1)}</td><td class=num>{fmt(t['생산량(톤)'], 1)}</td>"
        f"<td class=num>{fmt(t['달성률(%)'], 1, '%')}</td><td class=num>{L['합격'].sum()}/{L['검사로트'].sum()}</td>"
        f"<td class=num>{fmt(t['합격률(%)'], 1, '%')}</td><td class=num>{fmt(L['불량중량(톤)'].sum(), 2)}</td>"
        f"<td class=num>{fmt(t['불량률(%)'], 2, '%')}</td><td class=num>{L['비가동(분)'].sum()}</td>"
        f"<td class=num>{t['제외로트']}</td></tr>")

    chart_rate = bar_chart("라인별 달성률", list(zip(L["라인"], L["달성률(%)"])),
                           tgt_rate if tgt_rate is not None else 0, f"목표 {tgt_rate}%",
                           lambda v: tgt_rate is not None and v < tgt_rate, 1, "%", "rate")
    chart_def = bar_chart("라인별 불량률", list(zip(L["라인"], L["불량률(%)"])),
                          lim_def if lim_def is not None else 0, f"한계 {lim_def}%",
                          lambda v: lim_def is not None and v > lim_def, 2, "%", "def")
    tips = tip_data(L, s)

    def table(df, cols, empty):
        if df.empty:
            return f'<p class="empty">{E(empty)}</p>'
        head = "".join(f"<th>{E(c)}</th>" for c in cols)
        body = "".join("<tr>" + "".join(f"<td>{E(str(r[c]))}</td>" for c in cols) + "</tr>"
                       for _, r in df.iterrows())
        return f'<div class="tw"><table><thead><tr>{head}</tr></thead><tbody>{body}</tbody></table></div>'

    br = table(res["breaches"], ["라인", "로트", "항목", "내용"], "관리기준 이탈 없음")
    iss = res["issues"].copy()
    iss.insert(0, "처리", "오류 · 집계 제외")
    it = table(iss, ["처리", "구분", "파일", "로트", "라인", "내용"], "데이터 확인 필요 항목 없음")

    gen = datetime.now().strftime("%Y-%m-%d %H:%M")
    return f"""<!doctype html>
<html lang="ko">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>생산·품질 일일 현황 {E(t['기준일'])}</title>
<style>
:root {{
  --page:#f9f9f9; --surface:#ffffff; --ink:#191919; --ink2:#666666; --grid:#e7e7e7; --axis:#c2c2c2;
  --border:rgba(11,11,11,.10); --bar:#2370cd; --crit:#dc3c3d; --crit-ink:#b42324; --crit-bg:#fdeeee;
  --warn:#fbb315; --warn-bg:#fff6e0; --warn-ink:#7a5200;
}}
@media (prefers-color-scheme: dark) {{
  :root {{
    --page:#0b0b0b; --surface:#191919; --ink:#efefef; --ink2:#9c9c9c; --grid:#303030; --axis:#474747;
    --border:rgba(255,255,255,.10); --bar:#519ced; --crit:#dc3c3d; --crit-ink:#ff8a8a; --crit-bg:#3a1a1a;
    --warn-bg:#3a2e10; --warn-ink:#fbd36b;
  }}
}}
* {{ box-sizing:border-box; }}
body {{ margin:0; background:var(--page); color:var(--ink);
  font-family:system-ui,-apple-system,"Segoe UI","Malgun Gothic",sans-serif; line-height:1.5; }}
main {{ max-width:1100px; margin:0 auto; padding:24px 16px 48px; }}
h1 {{ font-size:1.5rem; margin:0 0 4px; }}
h2 {{ font-size:1.1rem; margin:0 0 12px; }}
.meta {{ color:var(--ink2); font-size:.9rem; margin:0 0 20px; }}
.notice {{ background:var(--warn-bg); color:var(--warn-ink); border:1px solid var(--warn); border-radius:8px;
  padding:10px 14px; margin:0 0 20px; font-weight:600; }}
.cards {{ display:grid; grid-template-columns:repeat(4,minmax(0,1fr)); gap:12px; margin-bottom:20px; }}
.card, section {{ background:var(--surface); border:1px solid var(--border); border-radius:10px; }}
.card {{ padding:14px 16px; }}
.cardbad {{ border-color:var(--crit); }}
.clabel {{ color:var(--ink2); font-size:.85rem; }}
.cval {{ font-size:1.9rem; font-weight:700; margin:2px 0; }}
.cardbad .cval {{ color:var(--crit-ink); }}
.cardbad .cval::after {{ content:" ⚠"; font-size:1.1rem; }}
.csub {{ color:var(--ink2); font-size:.8rem; }}
section {{ padding:16px; margin-bottom:20px; min-width:0; }}
.charts {{ display:grid; grid-template-columns:repeat(2,minmax(0,1fr)); gap:20px; }}
.charts section {{ margin:0; }}
.chart {{ width:100%; height:auto; display:block; font-size:13px; }}
.chart .grid {{ stroke:var(--grid); stroke-width:1; }}
.chart .tick {{ fill:var(--ink2); font-size:11px; font-variant-numeric:tabular-nums; }}
.chart .cat {{ fill:var(--ink); }}
.chart .val {{ fill:var(--ink); font-variant-numeric:tabular-nums; }}
.chart .badtxt {{ fill:var(--crit-ink); font-weight:700; }}
.chart .bar {{ fill:var(--bar); }}
.chart .bad .bar {{ fill:var(--crit); }}
.chart .hit {{ fill:transparent; }}
.chart .mark {{ cursor:pointer; outline:none; }}
.chart .mark:hover .bar, .chart .mark:focus .bar {{ opacity:.85; stroke:var(--ink); stroke-width:1.5; }}
.chart .mark:focus-visible .hit {{ fill:var(--grid); }}
.tip {{ position:fixed; z-index:10; pointer-events:none; min-width:210px; max-width:290px;
  background:var(--surface); color:var(--ink); border:1px solid var(--axis); border-radius:8px;
  box-shadow:0 6px 20px rgba(0,0,0,.18); padding:10px 12px; font-size:.82rem; line-height:1.4; }}
.tip .tv {{ font-size:1.35rem; font-weight:700; font-variant-numeric:tabular-nums; }}
.tip .th {{ color:var(--ink2); margin-bottom:4px; }}
.tip .ts {{ font-weight:600; margin-bottom:6px; }}
.tip .tsbad {{ color:var(--crit-ink); }}
.tip dl {{ display:grid; grid-template-columns:auto auto; gap:3px 12px; margin:0;
  border-top:1px solid var(--grid); padding-top:6px; }}
.tip dt {{ color:var(--ink2); }}
.tip dd {{ margin:0; text-align:right; font-variant-numeric:tabular-nums; }}
.tip .sub {{ font-size:.78rem; }}
.tip dt.sub {{ padding-left:10px; }}
.tip dt.sub::before {{ content:"· "; }}
.hint {{ color:var(--ink2); font-size:.8rem; margin:-6px 0 8px; }}
.chart .ref {{ stroke:var(--ink); stroke-width:1.5; stroke-dasharray:4 3; }}
.chart .reflab {{ fill:var(--ink2); font-size:11px; }}
.tw {{ overflow-x:auto; }}
table {{ border-collapse:collapse; width:100%; font-size:.9rem; }}
th, td {{ padding:8px 10px; border-bottom:1px solid var(--grid); text-align:left; white-space:nowrap; }}
thead th {{ color:var(--ink2); font-weight:600; border-bottom:1px solid var(--axis); }}
td.num {{ text-align:right; font-variant-numeric:tabular-nums; }}
td.tbad {{ color:var(--crit-ink); font-weight:700; background:var(--crit-bg); }}
tr.tot th, tr.tot td {{ font-weight:700; border-top:1px solid var(--axis); }}
.issues table {{ font-size:.85rem; }}
.issues td:last-child, .breach td:last-child {{ white-space:normal; min-width:16em; }}
.issues td:first-child {{ white-space:nowrap; font-weight:700; color:var(--warn-ink); }}
.issues tbody tr {{ background:var(--warn-bg); }}
.issues h2::before, .breach h2::before {{ content:"⚠ "; }}
.breach tbody tr {{ background:var(--crit-bg); }}
.empty {{ color:var(--ink2); margin:0; }}
.note {{ color:var(--ink2); font-size:.8rem; }}
@media (max-width:760px) {{
  .cards {{ grid-template-columns:repeat(2,minmax(0,1fr)); }}
  .charts {{ grid-template-columns:minmax(0,1fr); }}
  .cval {{ font-size:1.5rem; }}
}}
</style>
</head>
<body>
<main>
<h1>생산·품질 일일 현황</h1>
<p class="meta">기준일 <strong>{E(t['기준일'])}</strong> · 생성 {E(gen)} · 열연 1~3라인</p>
{f'<p class="notice">⚠ 데이터 확인 필요 {t["확인필요건수"]}건 — 해당 로트는 오류로 보고 아래 수치에서 제외했습니다 (맨 아래 목록 참조).</p>' if t["확인필요건수"] else ""}
<div class="cards">{cards}</div>

<section>
<h2>라인별 현황</h2>
<div class="tw"><table>
<thead><tr><th>라인</th><th>로트</th><th>계획량(톤)</th><th>생산량(톤)</th><th>달성률</th><th>합격/검사</th><th>합격률</th><th>불량중량(톤)</th><th>불량률</th><th>비가동(분)</th><th>제외 로트</th></tr></thead>
<tbody>{''.join(trs)}</tbody>
</table></div>
</section>

<div class="charts">
<section><h2>라인별 달성률</h2><p class="hint">막대에 마우스를 올리거나 Tab 키로 이동하면 상세가 보입니다.</p>{chart_rate}</section>
<section><h2>라인별 불량률</h2><p class="hint">막대에 마우스를 올리거나 Tab 키로 이동하면 상세가 보입니다.</p>{chart_def}</section>
</div>
<div style="height:20px"></div>

<section class="breach">
<h2>관리기준 이탈 ({len(res['breaches'])}건)</h2>
{br}
</section>

<section class="issues">
<h2>데이터 확인 필요 ({t['확인필요건수']}건)</h2>
{it}
<p class="note">원본 값은 고치지 않았습니다. 이 로트들은 생산량·달성률·합격률·불량률 계산에서 모두 제외됩니다.</p>
</section>

<p class="note">합격률 = 기준일 생산 로트 중 합격 ÷ 검사 로트(검사일이 다음 날이어도 포함) · 불량률 = 기준일 생산 로트의 불량중량 ÷ 생산량(불량 발생일이 다음 날이어도 포함) · 관리기준: 관리기준.xlsx</p>
</main>
<script type="application/json" id="tipdata">{tips}</script>
<script>{TIP_JS}</script>
</body>
</html>
"""


# ================================================================ 실행
def print_summary(res):
    pd.set_option("display.width", 250)
    pd.set_option("display.max_columns", 30)
    pd.set_option("display.max_colwidth", 120)
    pd.set_option("display.unicode.east_asian_width", True)
    print("\n[전체]")
    for k, v in res["total"].items():
        print(f"  {k}: {v:,.2f}" if isinstance(v, float) else f"  {k}: {v}")
    print("\n[라인별]")
    print(res["lines"].round(2).to_string(index=False))
    print("\n[관리기준 이탈]")
    print(res["breaches"].to_string(index=False) if len(res["breaches"]) else "  없음")
    print("\n[데이터 확인 필요 → 집계 제외]")
    print(res["issues"].to_string(index=False) if len(res["issues"]) else "  없음")


def main():
    sys.stdout.reconfigure(encoding="utf-8")
    if len(sys.argv) != 2:
        raise SystemExit("사용법: python 도구/make_dashboard.py YYYY-MM-DD")
    day = sys.argv[1]
    res = aggregate(day, *load(day[:7]))
    print_summary(res)
    OUT.parent.mkdir(exist_ok=True)
    OUT.write_text(render(res), encoding="utf-8")
    print(f"\n저장: {OUT}")


if __name__ == "__main__":
    main()
