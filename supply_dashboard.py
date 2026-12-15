#!/usr/bin/env python3
"""투자자별 수급강도 대시보드 생성기 (pykrx)

수급강도(%) = 순매수거래대금 ÷ 시가총액 × 100

준비
    pip install pykrx pandas openpyxl
    (KRX 로그인이 필요한 API가 있으면 환경변수 KRX_ID, KRX_PW 를 설정하세요)

실행
    python supply_dashboard.py                    # 가장 최근 거래일
    python supply_dashboard.py --date 20261211    # 날짜 지정
    python supply_dashboard.py --top 30 --min-cap 500 --open

결과 (out 폴더)
    수급강도_YYYYMMDD.html   브라우저로 열면 되는 대시보드
    수급강도_YYYYMMDD.xlsx   같은 내용을 엑셀로 정리

참고
    - 당일 최종 매매내역은 오후 6시 이후에 제공됩니다.
    - KRX 서버 부담을 줄이려고 호출 사이에 쉬는 시간을 둡니다. 전체 실행에 몇 분 걸려요.
    - 업종별 수급강도는 코스피 업종지수 구성종목 기준입니다.
    - 제공 데이터는 공식 데이터와 다를 수 있으니 참고용으로만 쓰세요.
"""
import argparse
import json
import os
import sys
import time
import webbrowser
from datetime import datetime, timedelta, timezone

import pandas as pd
from pykrx import stock

INVESTORS = ["사모", "연기금", "투신", "외국인"]
MARKETS = ["KOSPI", "KOSDAQ"]
PERIODS = {"1": 1, "5": 5}  # 키: 누적 영업일 수
SLEEP = 1.0


# ---------------------------------------------------------------- 날짜
def kst_now():
    return datetime.now(timezone(timedelta(hours=9)))  # 한국 시간 (서버가 UTC여도 동작)


def has_flow(ds):
    """그날 투자자별 순매수 데이터가 실제로 올라왔는지 확인 (장 마감 직후엔 아직 비어 있을 수 있음)."""
    try:
        df = stock.get_market_net_purchases_of_equities(ds, ds, "KOSPI", "외국인")
        return df is not None and len(df) > 0 and df["순매수거래대금"].abs().sum() > 0
    except Exception:
        return False


def find_last_date(arg, today_from="15:40"):
    """데이터가 있는 가장 최근 거래일(YYYYMMDD)을 찾는다.
    today_from(한국시간) 이후에는 당일부터 시도하고, 당일 수급이 아직 없으면 전 거래일로 물러난다."""
    if arg:
        return arg
    d = kst_now()
    hh, mm = (int(x) for x in today_from.split(":"))
    if (d.hour, d.minute) < (hh, mm):
        d -= timedelta(days=1)
    for _ in range(10):
        ds = d.strftime("%Y%m%d")
        try:
            df = stock.get_market_cap(ds)
            if df is not None and len(df) and df["시가총액"].sum() > 0 and has_flow(ds):
                return ds
        except Exception:
            pass
        d -= timedelta(days=1)
    sys.exit("최근 거래일을 찾지 못했어요. --date 로 날짜를 직접 지정해 주세요.")


def trading_days(end, span=30):
    """end 이전 거래일 목록 (삼성전자 일봉의 날짜를 거래일로 사용)."""
    start = (datetime.strptime(end, "%Y%m%d") - timedelta(days=span)).strftime("%Y%m%d")
    df = stock.get_market_ohlcv(start, end, "005930")
    return [pd.Timestamp(i).strftime("%Y%m%d") for i in df.index]


# ---------------------------------------------------------------- 데이터
def get_cap(date, market):
    try:
        df = stock.get_market_cap(date, market=market)
    except TypeError:
        df = stock.get_market_cap(date)
    return df["시가총액"]


def investor_table(start, end, market, inv, cap):
    """한 시장·투자자의 종목별 순매수대금과 수급강도 (시총 필터 전)."""
    df = stock.get_market_net_purchases_of_equities(start, end, market, inv)
    time.sleep(SLEEP)
    if df is None or df.empty:
        return pd.DataFrame()
    df = df.copy()
    df["시총"] = cap.reindex(df.index)
    df = df[df["시총"] > 0]
    df["강도"] = df["순매수거래대금"] / df["시총"] * 100
    df["시장"] = market
    return df


def sector_members(date):
    """코스피 업종지수(1005~1026)와 구성종목."""
    out = {}
    for code in stock.get_index_ticker_list(date, "KOSPI"):
        if str(code).isdigit() and 1005 <= int(code) <= 1026:
            name = stock.get_index_ticker_name(code)
            out[code] = {"name": name, "tickers": stock.get_index_portfolio_deposit_file(code, date)}
            time.sleep(0.5)
    return out


def sector_rows(table_kospi, cap_kospi, sectors):
    rows = []
    for info in sectors.values():
        t = info["tickers"]
        cap_sum = cap_kospi.reindex(t).sum()
        if not cap_sum:
            continue
        net = 0
        if not table_kospi.empty:
            net = table_kospi["순매수거래대금"].reindex(t).fillna(0).sum()
        rows.append({"n": info["name"], "mk": "KOSPI", "v": round(net / cap_sum * 100, 4),
                     "net": int(net), "cap": int(cap_sum)})
    rows.sort(key=lambda r: r["v"], reverse=True)
    return rows


def stock_rows(df):
    return [{"n": r["종목명"], "mk": r["시장"], "v": round(float(r["강도"]), 4),
             "net": int(r["순매수거래대금"]), "cap": int(r["시총"])} for _, r in df.iterrows()]


# ---------------------------------------------------------------- 출력
def to_excel(data, path):
    labels = {"sector": "업종", "buy": "매수강도", "sell": "매도강도"}
    recs = []
    for kind, byp in data["tabs"].items():
        for per, byi in byp.items():
            for inv, rows in byi.items():
                for i, r in enumerate(rows, 1):
                    recs.append({"구분": labels[kind], "기간": "당일" if per == "1" else f"{per}일 누적",
                                 "투자자": inv, "순위": i, "이름": r["n"], "시장": r["mk"],
                                 "수급강도(%)": r["v"], "순매수대금(억)": round(r["net"] / 1e8, 1),
                                 "시가총액(억)": round(r["cap"] / 1e8)})
    pd.DataFrame(recs).to_excel(path, index=False, sheet_name="수급강도")


def to_html(data, path):
    html = HTML.replace("__DATA__", json.dumps(data, ensure_ascii=False))
    with open(path, "w", encoding="utf-8") as f:
        f.write(html)


HTML = r"""<!doctype html>
<html lang="ko">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>투자자별 수급강도</title>
<style>
:root{color-scheme:light dark;
--bg:light-dark(#f4f5f8,#0e1016);--card:light-dark(#fff,#171a22);--ink:light-dark(#1a1d27,#e9ebf2);
--sub:light-dark(#757b8d,#8c92a4);--line:light-dark(#e8eaf0,#262a35);--track:light-dark(#edeff5,#222633);
--buy:light-dark(#d6303a,#ff6a73);--sell:light-dark(#2d5bdc,#7b9cff);--on:light-dark(#1a1d27,#e9ebf2);--onink:light-dark(#fff,#0e1016)}
*{box-sizing:border-box;min-width:0}
body{margin:0;background:var(--bg);color:var(--ink);font:15px/1.5 "Pretendard","Apple SD Gothic Neo","Malgun Gothic",system-ui,sans-serif}
.wrap{max-width:860px;margin:0 auto;padding:22px 16px 48px}
h1{font-size:26px;margin:0;letter-spacing:-.02em}
.asof{color:var(--sub);margin:4px 0 18px}
.bar{display:flex;flex-wrap:wrap;gap:8px;margin-bottom:10px}
.grp{display:flex;gap:4px;background:var(--card);border:1px solid var(--line);border-radius:12px;padding:4px}
button{font:inherit;color:var(--sub);background:none;border:0;border-radius:9px;padding:8px 14px;min-height:40px;cursor:pointer}
button[aria-pressed=true]{background:var(--on);color:var(--onink)}
button:focus-visible{outline:2px solid var(--sell);outline-offset:2px}
.card{background:var(--card);border:1px solid var(--line);border-radius:14px;padding:6px 16px;margin-top:6px}
.row{display:grid;grid-template-columns:26px minmax(0,1fr) auto;gap:10px;align-items:center;padding:9px 0;border-bottom:1px solid var(--line)}
.row:last-child{border-bottom:0}
.rk{color:var(--sub);text-align:center;font-size:13px}
.nm{font-size:16px;word-break:keep-all}
.mk{color:var(--sub);font-size:12px;margin-left:6px}
.trk{height:6px;border-radius:3px;background:var(--track);margin-top:6px;overflow:hidden}
.trk i{display:block;height:100%;border-radius:3px}
.val{text-align:right;font-variant-numeric:tabular-nums;font-size:15px}
.val small{display:block;color:var(--sub);font-size:12px}
.buy{color:var(--buy)}.sell{color:var(--sell)}
.note{color:var(--sub);font-size:13px;margin:12px 2px 0}
.empty{padding:28px 0;text-align:center;color:var(--sub)}
</style>
</head>
<body>
<div class="wrap">
<h1>투자자별 수급강도</h1>
<p class="asof" id="asof"></p>
<div class="bar">
 <div class="grp" id="tabs">
  <button data-tab="sector">업종별</button><button data-tab="buy">종목 매수강도</button><button data-tab="sell">종목 매도강도</button>
 </div>
 <div class="grp" id="invs"></div>
 <div class="grp" id="pers"><button data-per="1">당일</button><button data-per="5">5일 누적</button></div>
</div>
<div class="card" id="list"></div>
<p class="note">수급강도(%) = 순매수대금 ÷ 시가총액 × 100. 빨강은 순매수, 파랑은 순매도예요. 데이터는 KRX 기준이며 참고용이에요.</p>
</div>
<script>
const D=__DATA__;
const INV=D.investors;
let tab="sector",inv=INV[0],per="1";
const $=s=>document.querySelector(s);
const esc=s=>String(s).replace(/[&<>"]/g,c=>({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;"}[c]));
const eok=n=>Math.round(n/1e8).toLocaleString("ko-KR")+"억";
$("#invs").innerHTML=INV.map(i=>`<button data-inv="${i}">${i}</button>`).join("");
$("#asof").textContent="기준일 "+D.date.slice(0,4)+"."+D.date.slice(4,6)+"."+D.date.slice(6);
function render(){
  document.querySelectorAll("[data-tab]").forEach(b=>b.setAttribute("aria-pressed",b.dataset.tab===tab));
  document.querySelectorAll("[data-inv]").forEach(b=>b.setAttribute("aria-pressed",b.dataset.inv===inv));
  document.querySelectorAll("[data-per]").forEach(b=>b.setAttribute("aria-pressed",b.dataset.per===per));
  const rows=((D.tabs[tab]||{})[per]||{})[inv]||[];
  if(!rows.length){$("#list").innerHTML='<div class="empty">표시할 데이터가 없어요</div>';return}
  const max=Math.max(...rows.map(r=>Math.abs(r.v)),1e-9);
  $("#list").innerHTML=rows.map((r,i)=>{
    const cls=r.v>=0?"buy":"sell",w=Math.max(Math.abs(r.v)/max*100,1.5);
    const mk=tab==="sector"?"":`<span class="mk">${r.mk==="KOSPI"?"코스피":"코스닥"}</span>`;
    return `<div class="row"><span class="rk">${i+1}</span>
      <div><div class="nm">${esc(r.n)}${mk}</div><div class="trk"><i class="${cls}" style="width:${w}%;background:var(--${r.v>=0?"buy":"sell"})"></i></div></div>
      <div class="val ${cls}">${r.v>0?"+":""}${r.v.toFixed(3)}%<small>${eok(r.net)}</small></div></div>`}).join("");
}
document.addEventListener("click",e=>{
  const b=e.target.closest("button");if(!b)return;
  if(b.dataset.tab)tab=b.dataset.tab;if(b.dataset.inv)inv=b.dataset.inv;if(b.dataset.per)per=b.dataset.per;render()});
render();
</script>
</body>
</html>
"""


# ---------------------------------------------------------------- 실행
# ---------------------------------------------------------------- 동시 매수 (대시보드 매수강도 순위 안에서만)
def overlap_rows(buy_per):
    """각 투자자 매수강도 순위표(buy_per[inv] = 행 리스트)에서 종목별로 몇 곳에 올랐는지 집계 (1~4곳)."""
    seen = {}
    for inv in INVESTORS:
        for rank, r in enumerate(buy_per.get(inv, []), 1):
            key = (r["n"], r["mk"])
            seen.setdefault(key, {})[inv] = {"rank": rank, "v": r["v"]}
    rows = []
    for (name, mk), d in seen.items():
        if len(d) >= 1:
            rows.append({"n": name, "mk": mk, "cnt": len(d), "by": d,
                         "sum": round(sum(x["v"] for x in d.values()), 4)})
    rows.sort(key=lambda r: (r["cnt"], r["sum"]), reverse=True)
    return rows


def to_overlap_html(rows, end, top, label, per="5"):
    def cell(r, inv):
        x = r["by"].get(inv)
        if not x:
            return "<td class='no'>-</td>"
        return f"<td><b>{x['rank']}위</b><br><span class='buy'>{x['v']:+.3f}</span></td>"

    def table(sub, missing):
        if not sub:
            return "<p>해당 종목 없음</p>"
        head = "".join(f"<th>{i}</th>" for i in INVESTORS)
        extra = "<th>빠진 주체</th>" if missing else ""
        body = ""
        for r in sub:
            miss = "+".join(i for i in INVESTORS if i not in r["by"])
            body += (f"<tr><td class='nm'>{r['n']}<br><span class='mk'>{r['mk']}</span></td>"
                     + "".join(cell(r, i) for i in INVESTORS)
                     + f"<td><b>{r['sum']:.3f}</b></td>"
                     + (f"<td>{miss}</td>" if missing else "") + "</tr>")
        return (f"<div class='wrap'><table><thead><tr><th>종목</th>{head}<th>합산(%)</th>{extra}"
                f"</tr></thead><tbody>{body}</tbody></table></div>")

    pg = pager_html(per)
    st, note = stamp_note(end)
    secs, nav = "", ""
    for n in (4, 3, 2, 1):
        sub = [r for r in rows if r["cnt"] == n]
        nav += f'<a href="#c{n}">{n}곳 {len(sub)}</a> '
        secs += f'<h2 id="c{n}">{n}곳 동시 매수 ({len(sub)}종목)</h2>{table(sub, n == 3)}'
    return f"""<!doctype html><html lang="ko"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1"><title>동시 매수 종목</title>
<style>
body{{font-family:-apple-system,'Noto Sans KR',sans-serif;margin:16px;background:#fafafa;color:#222}}
h1{{font-size:20px}} h2{{font-size:16px;margin-top:26px}} .note{{color:#777;font-size:12px}}
.pgs{{margin:6px 0 4px}} a.pg{{display:inline-block;margin-right:8px;padding:6px 14px;border:1px solid #bbb;border-radius:16px;color:#333;text-decoration:none;font-size:14px}} a.pg.on{{background:#222;color:#fff;border-color:#222}}
nav a{{display:inline-block;margin:4px 8px 0 0;padding:4px 10px;border:1px solid #ccc;border-radius:14px;color:#333;text-decoration:none;font-size:13px}}
.wrap{{overflow-x:auto}} table{{border-collapse:collapse;font-size:13px;white-space:nowrap}}
th,td{{padding:6px 10px;border-bottom:1px solid #ddd;text-align:right}}
th:first-child,td.nm{{text-align:left}} .buy{{color:#d33}} .no{{color:#bbb}} .mk{{color:#999;font-size:11px}}
</style></head><body>
<h1>동시 매수 종목 <span class="note">({label})</span></h1>
<div class="pgs">{pg}</div>
<p class="note">기준일 {end} · 갱신 {st} · {note}</p>
<p class="note">대시보드 매수강도 상위 {top}위 안에서만 집계 · 셀: 순위 / 수급강도(%) · 합산 = 오른 주체들의 강도 합</p>
<nav>{nav}</nav>
{secs}
</body></html>"""


def stamp_note(end):
    """겹침 페이지에 표시할 갱신 시각과 안내 문구. 애프터마켓(~20:00) 거래는 20시 이후 갱신에 반영돼요."""
    d = kst_now(); st = d.strftime("%Y-%m-%d %H:%M")
    note = ""
    if end == d.strftime("%Y%m%d"):
        note = ("애프터마켓(~20:00) 거래가 다 반영되기 전일 수 있어요 · 20:30 갱신이 최종"
                if d.hour * 60 + d.minute < 20 * 60 + 10 else "장 종료 후 최종 갱신")
    return st, note


PAGES = [("5", "multi.html", "5일 누적"), ("1", "multi_1d.html", "당일"), ("b", "multi_both.html", "5일·당일 겹침")]


def pager_html(cur):
    return "".join(
        f'<a class="pg{" on" if k == cur else ""}" href="{u}">{t}</a>' for k, u, t in PAGES
    )


def both_rows(rows5, rows1):
    """5일 누적 순위권과 당일 순위권에 모두 오른 종목 (각 기간의 주체별 순위 포함)."""
    m1 = {(r["n"], r["mk"]): r for r in rows1}
    out = []
    for r5 in rows5:
        r1 = m1.get((r5["n"], r5["mk"]))
        if r1:
            out.append({"n": r5["n"], "mk": r5["mk"], "c5": r5["cnt"], "c1": r1["cnt"],
                        "by5": r5["by"], "by1": r1["by"], "sum": round(r5["sum"] + r1["sum"], 4)})
    out.sort(key=lambda r: (min(r["c5"], r["c1"]), r["c5"] + r["c1"], r["sum"]), reverse=True)
    return out


def to_both_html(rows, end, top):
    def cell(r, inv):
        a, b = r["by5"].get(inv), r["by1"].get(inv)
        if not a and not b:
            return "<td class='no'>-</td>"
        t = f"{a['rank'] if a else '-'}/{b['rank'] if b else '-'}"
        return f"<td class='{'buy' if a and b else ''}'>{t}</td>"

    def table(sub):
        if not sub:
            return "<p>해당 종목 없음</p>"
        head = "".join(f"<th>{i}</th>" for i in INVESTORS)
        body = ""
        for r in sub:
            body += (f"<tr><td class='nm'>{r['n']}<br><span class='mk'>{r['mk']}</span></td>"
                     f"<td><b>{r['c5']}곳</b></td><td><b>{r['c1']}곳</b></td>"
                     + "".join(cell(r, i) for i in INVESTORS) + f"<td>{r['sum']:.3f}</td></tr>")
        return (f"<div class='wrap'><table><thead><tr><th>종목</th><th>5일</th><th>당일</th>{head}<th>합산(%)</th>"
                f"</tr></thead><tbody>{body}</tbody></table></div>")

    st, note = stamp_note(end)
    strong = [r for r in rows if min(r["c5"], r["c1"]) >= 3]
    rest = [r for r in rows if min(r["c5"], r["c1"]) < 3]
    return f"""<!doctype html><html lang="ko"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1"><title>5일·당일 겹침</title>
<style>
body{{font-family:-apple-system,'Noto Sans KR',sans-serif;margin:16px;background:#fafafa;color:#222}}
h1{{font-size:20px}} h2{{font-size:16px;margin-top:26px}} .note{{color:#777;font-size:12px}}
.pgs{{margin:6px 0 4px}} a.pg{{display:inline-block;margin-right:8px;padding:6px 14px;border:1px solid #bbb;border-radius:16px;color:#333;text-decoration:none;font-size:14px}} a.pg.on{{background:#222;color:#fff;border-color:#222}}
.wrap{{overflow-x:auto}} table{{border-collapse:collapse;font-size:13px;white-space:nowrap}}
th,td{{padding:6px 10px;border-bottom:1px solid #ddd;text-align:right}}
th:first-child,td.nm{{text-align:left}} .buy{{color:#d33;font-weight:700}} .no{{color:#bbb}} .mk{{color:#999;font-size:11px}}
</style></head><body>
<h1>5일 누적 · 당일 겹침 <span class="note">({end} 기준)</span></h1>
<div class="pgs">{pager_html("b")}</div>
<p class="note">기준일 {end} · 갱신 {st} · {note}</p>
<p class="note">5일 누적 순위권과 당일 순위권에 모두 오른 종목 · 대시보드 매수강도 상위 {top}위 안 · 주체 칸: 5일순위/당일순위 (빨강 = 두 기간 모두 오름) · 5일·당일 = 각 기간에 몇 주체가 올랐는지</p>
<h2>양쪽 모두 3곳 이상 ({len(strong)}종목)</h2>{table(strong)}
<h2>그 외 양쪽 모두 등장 ({len(rest)}종목)</h2>{table(rest)}
</body></html>"""


def main():
    ap = argparse.ArgumentParser(description="투자자별 수급강도 대시보드 생성")
    ap.add_argument("--date", help="기준일 YYYYMMDD (기본: 가장 최근 거래일)")
    ap.add_argument("--today-from", default="15:40", help="이 시각(한국시간) 이후엔 당일 데이터를 먼저 시도 (기본 15:40)")
    ap.add_argument("--top", type=int, default=20, help="매수/매도 순위 개수 (기본 20)")
    ap.add_argument("--min-cap", type=float, default=1000, help="최소 시가총액, 억원 (기본 1000)")
    ap.add_argument("--out", default="out", help="저장 폴더 (기본 out)")
    ap.add_argument("--open", action="store_true", help="끝나면 브라우저로 열기")
    args = ap.parse_args()

    if not (os.environ.get("KRX_ID") and os.environ.get("KRX_PW")):
        print("알림: KRX_ID / KRX_PW 환경변수가 없어요. 로그인이 필요한 데이터에서 오류가 나면 설정해 주세요.")

    end = find_last_date(args.date, args.today_from)
    days = trading_days(end)
    print(f"기준일 {end}, 최근 거래일 {len(days)}개 확인")
    min_cap_won = args.min_cap * 1e8

    caps = {m: get_cap(end, m) for m in MARKETS}
    sectors = sector_members(end)
    print(f"업종 {len(sectors)}개 구성종목 불러옴")

    tabs = {"sector": {}, "buy": {}, "sell": {}}
    for per, n in PERIODS.items():
        start = days[-n] if len(days) >= n else days[0]
        for k in tabs:
            tabs[k][per] = {}
        for inv in INVESTORS:
            print(f"  {'당일' if per == '1' else per + '일 누적'} · {inv} ({start}~{end})")
            tables = {m: investor_table(start, end, m, inv, caps[m]) for m in MARKETS}
            # 업종은 시총 필터 없이 코스피 전체로 계산
            tabs["sector"][per][inv] = sector_rows(tables["KOSPI"], caps["KOSPI"], sectors)
            parts = [t[t["시총"] >= min_cap_won] for t in tables.values() if not t.empty]
            parts = [t for t in parts if not t.empty]
            if parts:
                all_df = pd.concat(parts)
                tabs["buy"][per][inv] = stock_rows(all_df.nlargest(args.top, "강도"))
                tabs["sell"][per][inv] = stock_rows(all_df.nsmallest(args.top, "강도"))
            else:
                tabs["buy"][per][inv] = tabs["sell"][per][inv] = []

    data = {"date": end, "investors": INVESTORS, "tabs": tabs}
    os.makedirs(args.out, exist_ok=True)
    html_path = os.path.join(args.out, f"수급강도_{end}.html")
    xlsx_path = os.path.join(args.out, f"수급강도_{end}.xlsx")
    to_html(data, html_path)
    to_excel(data, xlsx_path)
    multi = {"date": end, "top": args.top, "at": stamp_note(end)[0]}
    for per, label in (("5", "5일 누적"), ("1", "당일")):
        rows = overlap_rows(tabs["buy"].get(per, {}))
        multi["p" + per] = rows
        path = os.path.join(args.out, f"multi_buy_{per}d_{end}.html")
        with open(path, "w", encoding="utf-8") as f:
            f.write(to_overlap_html(rows, end, args.top, label, per))
        print(f"동시 매수({label}): " + " · ".join(f"{n}곳 {sum(r['cnt']==n for r in rows)}종목" for n in (4, 3, 2, 1)) + f" -> {path}")
    both = both_rows(multi.get("p5", []), multi.get("p1", []))
    bpath = os.path.join(args.out, f"multi_buy_both_{end}.html")
    with open(bpath, "w", encoding="utf-8") as f:
        f.write(to_both_html(both, end, args.top))
    print(f"5일·당일 겹침: {len(both)}종목 -> {bpath}")
    with open(os.path.join(args.out, f"multi_buy_{end}.json"), "w", encoding="utf-8") as f:
        json.dump(multi, f, ensure_ascii=False)
    print(f"완료: {html_path}\n      {xlsx_path}")
    if args.open:
        webbrowser.open("file://" + os.path.abspath(html_path))


if __name__ == "__main__":
    main()
