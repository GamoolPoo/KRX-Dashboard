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
import urllib.request
import webbrowser
from datetime import datetime, timedelta, timezone

try:
    import pandas as pd
    from pykrx import stock
    IMPORT_ERROR = None
except Exception as _e:  # import 단계 실패도 마지막 정상본 유지로 넘길 수 있게
    pd = None
    stock = None
    IMPORT_ERROR = _e

INVESTORS = ["사모", "연기금", "투신", "외국인"]
MARKETS = ["KOSPI", "KOSDAQ"]
PERIODS = {"1": 1, "5": 5}  # 키: 누적 영업일 수
SLEEP = 1.0


# ---------------------------------------------------------------- 날짜
def kst_now():
    return datetime.now(timezone(timedelta(hours=9)))  # 한국 시간 (서버가 UTC여도 동작)


# KRX 평일 휴장일 (주말은 따로 처리). 임시공휴일이 생기면 여기에 추가하세요.
KRX_HOLIDAYS = {
    # 2026
    "20260101", "20260216", "20260217", "20260218", "20260302", "20260501",
    "20260505", "20260525", "20260603", "20260717", "20260817", "20260924",
    "20260925", "20261005", "20261009", "20261225", "20261231",
    # 2027
    "20270101", "20270208", "20270209", "20270301", "20270503", "20270505",
    "20270513", "20270719", "20270816", "20270914", "20270915", "20270916",
    "20271004", "20271011", "20271227", "20271231",
}

LIVE_BASE = "https://gamoolpoo.github.io/KRX-Dashboard/"


def is_krx_holiday(d=None):
    """주말이거나 KRX 평일 휴장일이면 True."""
    d = d or kst_now()
    return d.weekday() >= 5 or d.strftime("%Y%m%d") in KRX_HOLIDAYS


def copy_live_pages(out_dir, reason):
    """새 데이터를 만들지 않고, 지금 공개 중인 마지막 정상본을 그대로 다시 배포할 수 있게
    워크플로가 기대하는 파일명으로 out 폴더에 복사한다.
    휴장일 건너뛰기와 KRX 일시 오류 때 실패 메일 없이 기존 화면을 유지하기 위한 용도다.
    페이지 안의 기준일·갱신 시각은 바뀌지 않으므로 오래된 데이터인지 화면에서 바로 알 수 있다."""
    files = [
        ("", "수급강도_latest.html"),
        ("latest.xlsx", "수급강도_latest.xlsx"),
        ("multi.html", "multi_buy_5d_latest.html"),
        ("multi_1d.html", "multi_buy_1d_latest.html"),
        ("multi_both.html", "multi_buy_both_latest.html"),
        ("multi.json", "multi_buy_latest.json"),
    ]
    os.makedirs(out_dir, exist_ok=True)
    for src, dst in files:
        req = urllib.request.Request(LIVE_BASE + src,
                                     headers={"User-Agent": "supply-dashboard-fallback"})
        with urllib.request.urlopen(req, timeout=30) as r:
            data = r.read()
        if not data:
            raise RuntimeError(f"공개 페이지가 비어 있어요: {src or 'index'}")
        if dst.endswith(".html") and b"<html" not in data[:2000].lower():
            raise RuntimeError(f"공개 페이지 형식이 아니에요: {src or 'index'}")
        if dst.endswith(".json"):
            json.loads(data.decode("utf-8"))
        if dst.endswith(".xlsx") and not data.startswith(b"PK"):
            raise RuntimeError("공개 엑셀 파일 형식이 아니에요: latest.xlsx")
        with open(os.path.join(out_dir, dst), "wb") as f:
            f.write(data)
    print(f"::warning::{reason} — 새 데이터 생성은 건너뛰고 마지막 정상본을 그대로 유지해요.",
          flush=True)


def has_flow(ds):
    """그날 투자자별 순매수 데이터가 실제로 올라왔는지 확인 (장 마감 직후엔 아직 비어 있을 수 있음)."""
    try:
        df = stock.get_market_net_purchases_of_equities(ds, ds, "KOSPI", "외국인")
        return df is not None and len(df) > 0 and df["순매수거래대금"].abs().sum() > 0
    except Exception as e:
        print(f"  {ds} 수급 확인 실패: {type(e).__name__}: {e}", flush=True)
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
        except Exception as e:
            print(f"  {ds} 시가총액 확인 실패: {type(e).__name__}: {e}", flush=True)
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


OVERLAP_TEMPLATE = r'''<!doctype html><html lang="ko"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1"><title>동시 매수 종목</title>
<style>
*{box-sizing:border-box}
body{font-family:-apple-system,'Noto Sans KR',sans-serif;margin:0;padding:14px;background:#f4f5f8;color:#1b1d22;max-width:760px;margin:0 auto}
h1{font-size:19px;margin:4px 0 6px} .note{color:#777;font-size:12px;margin:2px 0}
.pgs{margin:8px 0 6px} a.pg{display:inline-block;margin-right:8px;padding:6px 14px;border:1px solid #bbb;border-radius:16px;color:#333;text-decoration:none;font-size:14px;background:#fff}
a.pg.on{background:#222;color:#fff;border-color:#222}
.card{background:#fff;border:1px solid #e6e8ee;border-radius:16px;padding:14px;margin:10px 0}
.card h3{font-size:13px;font-weight:600;color:#6b7280;margin:0 0 10px}
.tabs{display:flex;gap:6px;flex-wrap:wrap;margin:8px 0}
.tab,.seg button{font:inherit;font-size:13px;padding:6px 12px;border-radius:16px;border:1px solid #cfd3dc;background:#fff;color:#333;cursor:pointer}
.tab.on,.seg button.on{background:#111;color:#fff;border-color:#111}
.seg{display:flex;gap:6px}
.bar{display:flex;gap:2px;height:26px;border-radius:13px;overflow:hidden;margin-bottom:10px}
.bar i{display:block;min-width:6px;background:#ccd0dc}.bar i.g{background:#ccd0dc}
.chips{display:flex;gap:6px;flex-wrap:wrap}
.chip{font:inherit;font-size:13px;padding:5px 11px;border-radius:15px;border:1px solid #d9dce4;background:#eef0f4;color:#6b7280;cursor:pointer;white-space:nowrap}
.chip em{font-style:normal;opacity:.7;margin-left:2px}
.chip.sel{outline:2px solid #111;outline-offset:1px}
.chip.th{background:#fff;border-radius:16px;color:#555}
.list{margin:8px 0}
.grp{display:flex;align-items:center;gap:8px;margin:16px 4px 6px;font-weight:700;font-size:15px}
.grp i{width:10px;height:10px;border-radius:50%;background:var(--c)}
.grp small{color:#888;font-weight:500}
.row{display:flex;align-items:center;gap:10px;background:#fff;border:1px solid #eceef3;border-radius:14px;padding:12px 14px 12px 10px;margin:8px 0;position:relative}
.row:before{content:"";position:absolute;left:0;top:10px;bottom:10px;width:4px;border-radius:2px;background:var(--c)}
.rk{width:22px;text-align:center;color:#8a8f9c;font-style:normal;font-size:14px;margin-left:6px}
.mid{flex:1;min-width:0}
.nm{font-size:17px;font-weight:700}
.nm small{font-size:11px;color:#9aa0ac;font-weight:500;margin-left:4px}
.cnt{display:inline-block;margin-left:6px;font-size:11px;font-weight:700;padding:1px 7px;border-radius:9px;background:#e8eaf0;color:#555;vertical-align:middle}
.cnt.c4{background:#d9534f;color:#fff}.cnt.c3{background:#f1c9c7;color:#a02925}
.rowchips{display:flex;gap:5px;flex-wrap:wrap;margin:6px 0 2px}
.rowchips .chip{font-size:12px;padding:2px 9px;cursor:default}
.rowchips .chip.th{border-radius:14px}
.add{font:inherit;font-size:12px;border:1px dashed #c4c8d2;background:transparent;color:#8a8f9c;border-radius:14px;padding:2px 8px;cursor:pointer}
.inv{font-size:12px;color:#888;margin-top:3px}
.val{font-size:19px;font-weight:600;color:#d33;white-space:nowrap}
.foot{margin:18px 0 8px}.foot button{font:inherit;font-size:13px;padding:6px 12px;border-radius:14px;border:1px solid #bbb;background:#fff;cursor:pointer}
.hint{color:#888;font-size:12px;line-height:1.5;margin:6px 0}
.wrap{overflow-x:auto}table{border-collapse:collapse;font-size:13px;white-space:nowrap}
th,td{padding:6px 10px;border-bottom:1px solid #ddd;text-align:right}th:first-child,td.nm2{text-align:left}
.buy{color:#d33}.no{color:#bbb}.mk{color:#999;font-size:11px}
#fallback h2{font-size:16px;margin-top:22px}#fallback nav a{display:inline-block;margin:4px 8px 0 0;padding:4px 10px;border:1px solid #ccc;border-radius:14px;color:#333;text-decoration:none;font-size:13px}
</style></head><body>
<h1>동시 매수 종목 <span class="note">(__LABEL__)</span></h1>
<div class="pgs">__PAGER__</div>
<p class="note">기준일 __END__ · 갱신 __STAMP__ · __NOTE__</p>
<p class="note">대시보드 매수강도 상위 __TOP__위 안에서만 집계 · 합산 = 오른 주체들의 수급강도(%) 합</p>
<div id="app"></div>
<div id="fallback">__FALLBACK__</div>
<script>
(function(){
var D = __DATA__, INV = D.inv, ROWS = D.rows, LS = 'krx_themes_v1';
var user = {}; try { user = JSON.parse(localStorage.getItem(LS) || '{}') || {}; } catch (e) {}
var PAL = ['#d9534f', '#3f6fd8', '#3f9b6e', '#e0922f', '#8e5bd0'], GRAY = '#d6d9e0';
var S = { cnt: 0, sec: null, th: null, view: 'rank' };
function esc(s) { return String(s).replace(/[&<>"']/g, function(c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]; }); }
function themes(r) { var a = (r.th || []).concat(user[r.n] || []); return a.filter(function(x, i) { return x && a.indexOf(x) === i; }); }
function rgba(h, a) { var n = parseInt(h.slice(1), 16); return 'rgba(' + (n >> 16) + ',' + ((n >> 8) & 255) + ',' + (n & 255) + ',' + a + ')'; }
function byRank(a, b) { return (b.cnt - a.cnt) || (b.sum - a.sum); }
function fmt(v) { return (v >= 0 ? '+' : '') + v.toFixed(2); }
var hasSec = ROWS.some(function(r) { return r.sec; });

function render() {
  var base = ROWS.filter(function(r) { return !S.cnt || r.cnt === S.cnt; });
  // 업종 구성 (곳수 필터까지만 적용 → 칩을 눌러 업종을 바꿔 볼 수 있게)
  var sc = {};
  base.forEach(function(r) { var k = r.sec || ''; (sc[k] = sc[k] || { n: 0, sum: 0 }); sc[k].n++; sc[k].sum += r.sum; });
  var keys = Object.keys(sc).filter(function(k) { return k; }).sort(function(a, b) { return (sc[b].n - sc[a].n) || (sc[b].sum - sc[a].sum); });
  var multi = keys.filter(function(k) { return sc[k].n >= 2; }).slice(0, PAL.length), col = {};
  multi.forEach(function(k, i) { col[k] = PAL[i]; });
  var bar = '';
  multi.forEach(function(k) { bar += '<i style="flex:' + sc[k].n + ';background:' + col[k] + '"></i>'; });
  keys.filter(function(k) { return !col[k]; }).concat(sc[''] ? [''] : []).forEach(function(k) { for (var i = 0; i < sc[k].n; i++) bar += '<i class="g" style="flex:1"></i>'; });
  var order = multi.concat(keys.filter(function(k) { return !col[k]; })).concat(sc[''] ? [''] : []);
  var secChips = order.map(function(k) {
    var c = col[k], sty = c ? ' style="color:' + c + ';background:' + rgba(c, .12) + ';border-color:' + rgba(c, .35) + '"' : '';
    return '<button class="chip' + (S.sec === k ? ' sel' : '') + '" data-sec="' + esc(k) + '"' + sty + '>' + esc(k || '미분류') + ' <em>' + sc[k].n + '</em></button>';
  }).join('');
  // 테마 구성
  var tc = {};
  base.forEach(function(r) { themes(r).forEach(function(t) { tc[t] = (tc[t] || 0) + 1; }); });
  var tk = Object.keys(tc).sort(function(a, b) { return (tc[b] - tc[a]) || (a < b ? -1 : 1); });
  var thChips = tk.map(function(t) { return '<button class="chip th' + (S.th === t ? ' sel' : '') + '" data-th="' + esc(t) + '">#' + esc(t) + ' <em>' + tc[t] + '</em></button>'; }).join('');
  // 목록
  var rows = base.filter(function(r) { return (S.sec === null || (r.sec || '') === S.sec) && (S.th === null || themes(r).indexOf(S.th) >= 0); });
  function rowHtml(r, rk) {
    var c = col[r.sec] || GRAY, th = themes(r);
    var chips = (r.sec ? '<span class="chip"' + (col[r.sec] ? ' style="color:' + c + ';background:' + rgba(c, .12) + ';border-color:' + rgba(c, .35) + '"' : '') + '>' + esc(r.sec) + '</span>' : '')
      + th.map(function(t) { return '<span class="chip th">#' + esc(t) + '</span>'; }).join('')
      + '<button class="add" data-add="' + esc(r.n) + '">＋테마</button>';
    var inv = INV.filter(function(i) { return r.by[i]; }).map(function(i) { return i + ' ' + r.by[i].rank + '위'; }).join(' · ');
    return '<div class="row" style="--c:' + c + '"><i class="rk">' + rk + '</i><div class="mid"><div class="nm">' + esc(r.n) + '<small>' + esc(r.mk) + '</small><span class="cnt c' + r.cnt + '">' + r.cnt + '곳</span></div>'
      + '<div class="rowchips">' + chips + '</div><div class="inv">' + inv + '</div></div><div class="val">' + fmt(r.sum) + '</div></div>';
  }
  var list = '';
  if (!rows.length) list = '<p class="hint">조건에 맞는 종목이 없어요.</p>';
  else if (S.view === 'rank') list = rows.slice().sort(byRank).map(function(r, i) { return rowHtml(r, i + 1); }).join('');
  else {
    var g = {};
    rows.forEach(function(r) { (g[r.sec || ''] = g[r.sec || ''] || []).push(r); });
    var gk = Object.keys(g).sort(function(a, b) { if (!a) return 1; if (!b) return -1; return (g[b].length - g[a].length) || (g[b].reduce(function(s, r) { return s + r.sum; }, 0) - g[a].reduce(function(s, r) { return s + r.sum; }, 0)); });
    list = gk.map(function(k) {
      return '<div class="grp" style="--c:' + (col[k] || GRAY) + '"><i></i>' + esc(k || '미분류') + ' <small>' + g[k].length + '종목</small></div>'
        + g[k].sort(byRank).map(function(r, i) { return rowHtml(r, i + 1); }).join('');
    }).join('');
  }
  var cntTabs = [[0, '전체']].concat([4, 3, 2, 1].map(function(n) { return [n, n + '곳']; })).map(function(t) {
    var n = t[0] ? ROWS.filter(function(r) { return r.cnt === t[0]; }).length : ROWS.length;
    return '<button class="tab' + (S.cnt === t[0] ? ' on' : '') + '" data-cnt="' + t[0] + '">' + t[1] + ' ' + n + '</button>';
  }).join('');
  var multiTxt = multi.length ? '(' + multi.length + '개 업종에 2종목 이상)' : '';
  document.getElementById('app').innerHTML =
    '<div class="tabs">' + cntTabs + '</div>'
    + '<div class="card"><h3>업종 구성 · 같은 색 = 같은 업종 ' + multiTxt + '</h3>'
    + (hasSec ? '<div class="bar">' + bar + '</div><div class="chips">' + secChips + '</div>' : '<p class="hint">업종 정보를 가져오지 못했어요. 다음 갱신에 다시 시도해요.</p>') + '</div>'
    + '<div class="card"><h3>테마 구성</h3>' + (thChips ? '<div class="chips">' + thChips + '</div>' : '<p class="hint">아직 테마가 없어요. 종목 아래 「＋테마」로 직접 달 수 있어요.</p>') + '</div>'
    + '<div class="seg"><button class="' + (S.view === 'rank' ? 'on' : '') + '" data-view="rank">순위순</button><button class="' + (S.view === 'grp' ? 'on' : '') + '" data-view="grp">업종별 묶기</button></div>'
    + (S.sec !== null || S.th !== null ? '<p class="hint">필터: ' + (S.sec !== null ? esc(S.sec || '미분류') + ' ' : '') + (S.th !== null ? '#' + esc(S.th) : '') + ' · <a href="#" data-clear="1">해제</a></p>' : '')
    + '<div class="list">' + list + '</div>'
    + '<div class="foot"><button data-copy="1">내 테마 복사(JSON)</button><p class="hint">테마는 KRX가 제공하지 않아 직접 달아요. 「＋테마」로 추가하면 이 기기에 저장돼요. 모든 기기에 반영하려면 위 버튼으로 복사해 저장소의 themes.json에 붙여넣으세요.</p></div>';
}
document.getElementById('app').addEventListener('click', function(e) {
  var t = e.target.closest('[data-cnt],[data-sec],[data-th],[data-view],[data-add],[data-clear],[data-copy]'); if (!t) return;
  if (t.hasAttribute('data-clear')) { e.preventDefault(); S.sec = null; S.th = null; }
  else if (t.hasAttribute('data-cnt')) { S.cnt = +t.getAttribute('data-cnt'); }
  else if (t.hasAttribute('data-sec')) { var k = t.getAttribute('data-sec'); S.sec = S.sec === k ? null : k; }
  else if (t.hasAttribute('data-th')) { var h = t.getAttribute('data-th'); S.th = S.th === h ? null : h; }
  else if (t.hasAttribute('data-view')) { S.view = t.getAttribute('data-view'); }
  else if (t.hasAttribute('data-add')) {
    var name = t.getAttribute('data-add'), cur = (user[name] || []).join(', ');
    var v = prompt(name + ' 테마 (쉼표로 구분, 비우면 삭제)\n예: 보안, 양자보안', cur); if (v === null) return;
    var tags = v.split(/[,\s#]+/).map(function(s) { return s.trim(); }).filter(Boolean);
    if (tags.length) user[name] = tags; else delete user[name];
    try { localStorage.setItem(LS, JSON.stringify(user)); } catch (x) {}
  }
  else if (t.hasAttribute('data-copy')) {
    var out = {}; ROWS.forEach(function(r) { var th = themes(r); if (th.length) out[r.n] = th; });
    Object.keys(user).forEach(function(n) { if (!out[n]) out[n] = user[n]; });
    var txt = JSON.stringify(out, null, 1);
    if (navigator.clipboard && navigator.clipboard.writeText) navigator.clipboard.writeText(txt).then(function() { alert('복사했어요. 저장소의 themes.json에 붙여넣으세요.'); }, function() { prompt('복사해 주세요', txt); });
    else prompt('복사해 주세요', txt);
    return;
  }
  render();
});
var fb = document.getElementById('fallback'); if (fb) fb.parentNode.removeChild(fb);
render();
})();
</script></body></html>'''


def fetch_sectors(end):
    """KRX 업종 분류 현황 → {(종목명, 시장): 업종명}. 실패해도 페이지는 업종 없이 만들어요."""
    out = {}
    for mk in MARKETS:
        try:
            df = stock.get_market_sector_classifications(end, mk)
            if df is None or len(df) == 0:
                continue
            for _, r in df.iterrows():
                out[(str(r["종목명"]), mk)] = str(r["업종명"])
        except Exception as e:
            print(f"업종 정보를 가져오지 못했어요({mk}): {e}")
    print(f"업종 정보: {len(out)}종목")
    return out


def load_themes(path="themes.json"):
    """저장소의 themes.json ({"종목명": ["보안", "양자보안"]}) 이 있으면 읽어요. KRX는 테마를 제공하지 않아서 직접 관리해요."""
    try:
        with open(path, encoding="utf-8") as f:
            d = json.load(f)
        return {k: [str(x).lstrip("#").strip() for x in v if str(x).strip()] for k, v in d.items() if isinstance(v, list)}
    except FileNotFoundError:
        return {}
    except Exception as e:
        print(f"themes.json을 읽지 못했어요: {e}")
        return {}


def enrich(rows, secmap, thmap):
    for r in rows:
        r["sec"] = secmap.get((r["n"], r["mk"]), "")
        r["th"] = thmap.get(r["n"], [])


def to_overlap_html(rows, end, top, label, per="5"):
    # 표는 자바스크립트가 못 도는 곳(검색·요약 도구)에서도 읽히도록 그대로 남겨 두고, 화면에서는 분류 화면으로 바뀌어요.
    def cell(r, inv):
        x = r["by"].get(inv)
        if not x:
            return "<td class='no'>-</td>"
        return f"<td><b>{x['rank']}위</b><br><span class='buy'>{x['v']:+.3f}</span></td>"

    def table(sub, missing):
        if not sub:
            return "<p>해당 종목 없음</p>"
        head = "".join(f"<th>{i}</th>" for i in INVESTORS)
        extra = "<th>빠진 주체</th><th>업종</th>" if missing else "<th>업종</th>"
        body = ""
        for r in sub:
            miss = "+".join(i for i in INVESTORS if i not in r["by"])
            body += (f"<tr><td class='nm2'>{r['n']}<br><span class='mk'>{r['mk']}</span></td>"
                     + "".join(cell(r, i) for i in INVESTORS)
                     + f"<td><b>{r['sum']:.3f}</b></td>"
                     + (f"<td>{miss}</td>" if missing else "") + f"<td>{r.get('sec', '')}</td></tr>")
        return (f"<div class='wrap'><table><thead><tr><th>종목</th>{head}<th>합산(%)</th>{extra}"
                f"</tr></thead><tbody>{body}</tbody></table></div>")

    st, note = stamp_note(end)
    secs, nav = "", ""
    for n in (4, 3, 2, 1):
        sub = [r for r in rows if r["cnt"] == n]
        nav += f'<a href="#c{n}">{n}곳 {len(sub)}</a> '
        secs += f'<h2 id="c{n}">{n}곳 동시 매수 ({len(sub)}종목)</h2>{table(sub, n == 3)}'
    data = {"inv": INVESTORS, "rows": [
        {"n": r["n"], "mk": r["mk"], "cnt": r["cnt"], "sum": r["sum"], "sec": r.get("sec", ""), "th": r.get("th", []), "by": r["by"]} for r in rows]}
    js = json.dumps(data, ensure_ascii=False).replace("</", "<\\/")
    return (OVERLAP_TEMPLATE.replace("__LABEL__", label).replace("__PAGER__", pager_html(per)).replace("__END__", str(end))
            .replace("__STAMP__", st).replace("__NOTE__", note).replace("__TOP__", str(top))
            .replace("__FALLBACK__", f"<nav>{nav}</nav>{secs}").replace("__DATA__", js))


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
<p><input id="q" type="search" placeholder="종목명 검색" style="width:100%;max-width:360px;padding:10px 14px;font-size:15px;border:1px solid #bbb;border-radius:20px;box-sizing:border-box"></p>
<script>
document.getElementById('q').addEventListener('input',function(){{
 var q=this.value.trim().toLowerCase();
 document.querySelectorAll('tbody tr').forEach(function(tr){{
   tr.style.display=(!q||tr.textContent.toLowerCase().indexOf(q)>=0)?'':'none';
 }});
 document.querySelectorAll('h2').forEach(function(h){{
   var wrap=h.nextElementSibling, any=false;
   if(wrap){{wrap.querySelectorAll('tbody tr').forEach(function(tr){{if(tr.style.display!=='none')any=true;}});
   h.style.display=any?'':'none'; wrap.style.display=any?'':'none';}}
 }});
}});
</script>
<h2>양쪽 모두 3곳 이상 ({len(strong)}종목)</h2>{table(strong)}
<h2>그 외 양쪽 모두 등장 ({len(rest)}종목)</h2>{table(rest)}
</body></html>"""


def run_once():
    ap = argparse.ArgumentParser(description="투자자별 수급강도 대시보드 생성")
    ap.add_argument("--date", help="기준일 YYYYMMDD (기본: 가장 최근 거래일)")
    ap.add_argument("--today-from", default="15:40", help="이 시각(한국시간) 이후엔 당일 데이터를 먼저 시도 (기본 15:40)")
    ap.add_argument("--top", type=int, default=20, help="매수/매도 순위 개수 (기본 20)")
    ap.add_argument("--min-cap", type=float, default=1000, help="최소 시가총액, 억원 (기본 1000)")
    ap.add_argument("--out", default="out", help="저장 폴더 (기본 out)")
    ap.add_argument("--open", action="store_true", help="끝나면 브라우저로 열기")
    args = ap.parse_args()
    if stock is None or pd is None:
        raise RuntimeError(f"라이브러리 불러오기 실패: {IMPORT_ERROR}")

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
    secmap, thmap = fetch_sectors(end), load_themes()
    for per, label in (("5", "5일 누적"), ("1", "당일")):
        rows = overlap_rows(tabs["buy"].get(per, {}))
        enrich(rows, secmap, thmap)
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


def _out_dir():
    if "--out" in sys.argv:
        i = sys.argv.index("--out")
        if i + 1 < len(sys.argv):
            return sys.argv[i + 1]
    return "out"


def main():
    # 휴장일(주말·KRX 휴장일)에는 새 데이터를 만들지 않는다.
    # 워크플로 배포 단계가 out 폴더를 기대하므로, 마지막 정상본을 그대로 복사해
    # 실패 메일 없이 같은 화면을 유지한다. --date 를 직접 준 경우에만 강제 생성한다.
    if "--date" not in sys.argv and is_krx_holiday():
        try:
            copy_live_pages(_out_dir(), f"오늘({kst_now():%Y-%m-%d})은 KRX 휴장일")
            return
        except Exception as e:
            print(f"휴장일 정상본 복사에 실패해 일반 생성을 시도해요: {e}", flush=True)
    # KRX 응답이 일시적으로 비거나 막히면 몇 초 만에 종료하는 경우가 있어 최대 3회 재시도
    last_error = None
    for attempt in range(1, 4):
        try:
            run_once()
            return
        except (Exception, SystemExit) as e:
            last_error = e
            print(f"대시보드 생성 실패 (시도 {attempt}/3): {type(e).__name__}: {e}", flush=True)
            if attempt < 3:
                time.sleep(60)
    # 재시도까지 실패해도 마지막 정상본이 있으면 화면을 유지하고 성공으로 끝낸다.
    # (실패 메일이 반복되는 대신, 페이지의 갱신 시각이 멈춰 있어 오래된 데이터임이 드러난다)
    try:
        copy_live_pages(_out_dir(), f"KRX 데이터 생성 3회 실패({last_error})")
    except Exception:
        raise last_error


if __name__ == "__main__":
    main()
