"""두 분석 통합 문서의 차트와 시세표. 실행 명령은 streamlit run app.py"""
import json
import re
import xml.etree.ElementTree as ET
from zipfile import BadZipFile, ZipFile
from pathlib import Path

import pandas as pd
import streamlit as st


ROOT = Path(__file__).resolve().parent
ASSETS = {
    "나스닥종합지수": ("NASDAQ.xlsx", "NASDAQ Composite", "pt"),
    "SOXX": ("SOXX.xlsx", "iShares Semiconductor ETF", "USD"),
}
SHEETS = {"일봉": "01_일봉", "주봉": "02_주봉", "월봉": "03_월봉", "연봉": "04_연봉"}
PRICE = ["날짜", "시가", "고가", "저가", "종가", "거래량", "변동률(%)"]
MA = ["SMA5", "SMA20", "SMA60", "SMA120", "SMA200"]
OVERLAYS = MA + ["BB 상한", "BB 하한"]
ALL = "전체 열"


def read_xlsx_values(path, sheet):
    """외부 엑셀 엔진이 없는 환경에서 기존 통합 문서의 저장값만 읽는다."""
    import posixpath
    from functools import lru_cache

    ns = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
    rid = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"
    row_tag, cell_tag, value_tag = ns + "row", ns + "c", ns + "v"
    inline_tag, text_tag = ns + "is", ns + "t"

    @lru_cache(maxsize=256)
    def number(letters):
        col = 0
        for ch in letters:
            col = 26 * col + ord(ch) - 64
        if not 1 <= col <= 16384:
            raise ValueError("엑셀 열 주소가 유효하지 않습니다.")
        return col - 1

    def text(node):
        return "".join(t.text or "" for t in node.iter(text_tag))

    with ZipFile(path) as book:
        root = ET.fromstring(book.read("xl/workbook.xml"))
        links = ET.fromstring(book.read("xl/_rels/workbook.xml.rels"))
        targets = {link.get("Id"): posixpath.normpath(
            posixpath.join("xl", link.get("Target", ""))).lstrip("/")
            for link in links if link.get("TargetMode") != "External"}
        key = next((s.get(rid) for s in root.iter(ns + "sheet") if s.get("name") == sheet), None)
        if key not in targets:
            raise ValueError(f"엑셀에 {sheet} 시트가 없습니다.")
        strings = []
        if "xl/sharedStrings.xml" in book.namelist():
            strings = [text(s) for s in ET.fromstring(book.read("xl/sharedStrings.xml"))]
        rows = []
        with book.open(targets[key]) as xml:
            for _, row in ET.iterparse(xml, events=("end",)):
                if row.tag != row_tag:
                    continue
                values = []
                for cell in row.iterfind(cell_tag):
                    addr = cell.get("r")
                    col = number(addr.rstrip("0123456789")) if addr else len(values)
                    kind = cell.get("t", "n")
                    if kind == "inlineStr":
                        inline = cell.find(inline_tag)
                        value = text(inline) if inline is not None else None
                    else:
                        value = cell.findtext(value_tag)
                        if value in ("", None) or kind == "e":
                            continue
                        if kind == "s":
                            value = strings[int(value)]
                        elif kind == "n":
                            value = float(value)
                        elif kind == "b":
                            value = value == "1"
                    if col >= len(values):
                        values.extend([None] * (col + 1 - len(values)))
                    values[col] = value
                if values:
                    rows.append(values)
                row.clear()
    width = max(map(len, rows), default=0)
    for row in rows:
        if len(row) < width:
            row.extend([None] * (width - len(row)))
    return pd.DataFrame(rows, dtype=object)


def read_prices_sheet(path, sheet):
    # 설치되어 있으면 빠른 엔진을 사용하고 패키지 로딩 실패 시 기본 리더로 전환한다.
    try:
        return pd.read_excel(path, engine="calamine", sheet_name=sheet, header=None)
    except ImportError:
        return read_xlsx_values(path, sheet)


@st.cache_data(max_entries=8, show_spinner=False)
def load_prices(path: str, sheet: str, file_version: tuple[int, int]):
    """파일 수정 시각과 크기도 캐시 키에 포함한다. 1행은 그룹, 2행은 열 이름."""
    raw = read_prices_sheet(path, sheet)
    if len(raw) < 3:
        raise ValueError(f"{sheet} 시트에 데이터 행이 없습니다.")
    titles = raw.iloc[1].dropna().astype(str).str.strip()
    if titles.duplicated().any():
        raise ValueError(f"{sheet} 시트의 2행에 중복 열 이름이 있습니다.")
    groups = {}
    for idx, name in raw.iloc[0].ffill().fillna("기타").items():
        if idx in titles:
            label = re.sub(r"^\d+\s+", "", str(name).strip())
            groups.setdefault(label, []).append(titles[idx])
    data = raw.loc[2:, titles.index].copy().dropna(how="all")
    data.columns = titles.tolist()
    missing = [col for col in PRICE if col not in data]
    if missing:
        raise ValueError("2행에 다음 열이 필요합니다. " + ", ".join(missing))
    dates = data["날짜"]
    if pd.api.types.infer_dtype(dates, skipna=True) in {"integer", "floating", "mixed-integer-float"}:
        # 날짜 서식 없이 저장한 엑셀 일련번호도 허용한다.
        data["날짜"] = pd.to_datetime(pd.to_numeric(dates), unit="D", origin="1899-12-30")
    else:
        data["날짜"] = pd.to_datetime(dates, errors="coerce").dt.normalize()
    if data.empty or data["날짜"].isna().any() or data["날짜"].duplicated().any():
        raise ValueError(f"{sheet} 시트에서 누락되거나 중복된 날짜를 확인해 주세요.")
    for col in PRICE[1:] + OVERLAYS:
        if col in data:
            data[col] = pd.to_numeric(data[col], errors="coerce")
    if data["종가"].isna().any():
        raise ValueError(f"{sheet} 시트에 종가가 없는 행이 있습니다.")
    data = data.infer_objects().sort_values("날짜", ignore_index=True)
    # 문자와 숫자가 섞인 지표 열도 표에서 원래 값을 확인할 수 있도록 한다.
    for col, dtype in data.dtypes.items():
        if pd.api.types.is_object_dtype(dtype) or pd.api.types.is_string_dtype(dtype):
            data[col] = data[col].astype("string")
    return data, groups


def draw_chart(data, asset, period):
    """숫자와 ISO 날짜만 차트에 전달하고, 이동과 확대는 브라우저 안에서 처리한다."""
    _, description, unit = ASSETS[asset]
    opts = dict(asset=asset, name=description, unit=unit, period=period,
                status=str(data.iloc[-1].get("봉 상태", "")),
                available=[k in data for k in OVERLAYS])
    shown = data.reindex(columns=PRICE + OVERLAYS).copy()
    shown["날짜"] = shown["날짜"].dt.strftime("%Y-%m-%d")
    rows = shown.to_json(orient="values", double_precision=8)
    page = CHART.replace("__OPTIONS__", json.dumps(opts, ensure_ascii=False).replace("<", r"\u003c"))
    html = page.replace("__DATA__", rows.replace("<", r"\u003c"))
    if hasattr(st, "iframe"):
        st.iframe(html, height=602)
    else:
        import streamlit.components.v1 as components
        components.html(html, height=602, scrolling=False)


@st.fragment
def show_table(data, groups, asset, period):
    lo, hi = data["날짜"].iloc[[0, -1]].dt.date
    key = f"{asset}-{period}-{lo}-{hi}"
    with st.container(key="table_section"):
        st.markdown("#### 시세와 보조지표")
        a, b, c = st.columns([1.1, 1, 1], gap="small")
        group = a.selectbox("표시할 열", [ALL, *groups], key="group-" + key)
        start = b.date_input("시작일", lo, min_value=lo, max_value=hi, key="from-" + key)
        end = c.date_input("종료일", hi, min_value=lo, max_value=hi, key="until-" + key)
        if not start or not end or start > end:
            st.warning("시작일과 종료일을 순서대로 지정해 주세요.")
            return
        columns = list(data) if group == ALL else list(dict.fromkeys(
            ["날짜", "종가", "변동률(%)"] + groups[group]
        ))
        if group != ALL and "시가" in groups[group]:
            columns = groups[group]
        mask = data["날짜"].between(pd.Timestamp(start), pd.Timestamp(end))
        result = data.loc[mask, columns].iloc[::-1].reset_index(drop=True)
        if result.empty:
            st.info("선택한 날짜 범위에 해당하는 봉이 없습니다. 기간을 넓혀 주세요.")
            return
        result["날짜"] = result["날짜"].dt.strftime("%Y-%m-%d")
        st.caption(f"{asset}  ·  {period}  ·  최신순  ·  {len(result):,}행 × {len(columns)}열"
                   "　 |　기간은 표에만 적용됩니다. 표 오른쪽 위에서 CSV로 저장할 수 있습니다.")
        config = {"날짜": st.column_config.TextColumn(width=114, pinned=True)}
        for col in columns[1:]:
            if pd.api.types.is_numeric_dtype(result[col]):
                fmt = "localized" if col == "거래량" else ("%.4f" if col in ("BB %B", "MACD(12,26)", "MACD Signal9", "MACD Histogram") else "%.2f")
                config[col] = st.column_config.NumberColumn(width=max(101, 36 + len(col) * 12), format=fmt)
            else:
                config[col] = st.column_config.TextColumn(width=max(100, 35 + len(col) * 12))
        st.dataframe(result, column_config=config, width="stretch", hide_index=True,
                     height=min(505, 39 + len(result) * 35))
        st.caption("날짜는 미국 거래일 기준입니다. 주·월·연봉에는 해당 기간의 마지막 관측일을 표시합니다. "
                   "‘진행 중’인 봉의 수치는 바뀔 수 있습니다. 사후검증 열은 해당 날짜 이후의 실제 결과입니다.")


def keep_choice(key, current):
    # 선택한 버튼을 다시 눌러도 직전 선택을 유지한다.
    if st.session_state.get(key) is None:
        st.session_state[key] = current


def main():
    st.set_page_config(page_title="시장 기록 | 나스닥 · SOXX", page_icon="📊", layout="wide")
    st.html("""
    <style>
    .stMainBlockContainer {max-width:1520px; padding:4.3rem clamp(14px,3vw,55px) 2rem}
    .stMainBlockContainer div[data-testid="stVerticalBlock"] {gap:0.8rem}
    .st-key-marketbar {align-items:center!important}
    .st-key-marketbar button {font-weight:600; border-radius:8px}
    .st-key-marketbar button[aria-checked="true"],.st-key-marketbar button[aria-pressed="true"],.st-key-marketbar button[data-testid*="Active"] {
        border-color:#00796d!important; color:white!important; background:#00796d!important}
    .st-key-marketbar button:hover {border-color:#008a7c!important}
    .brand {font-size:20px;font-weight:750;display:flex;gap:10px;align-items:center;
        letter-spacing:-.7px;padding:0 10px 0 0; white-space:nowrap}
    .brand::before {content:"";display:block;border-radius:8px;width:30px;height:30px;background:linear-gradient(white,white) 7px 16px/3px 7px no-repeat,linear-gradient(white,white) 14px 11px/3px 12px no-repeat,linear-gradient(white,white) 21px 6px/3px 17px no-repeat,#00796d}
    .st-key-table_section h4 {padding:.4rem 0 0; letter-spacing:-.5px}
    @media(max-width:760px){.stMainBlockContainer{padding:4.1rem .75rem 2rem}
    .st-key-marketbar{gap:7px!important}.brand{font-size:18px; padding-right:2px}}
    </style>
    """)
    with st.container(horizontal=True, vertical_alignment="center", gap="medium", key="marketbar"):
        st.html("""<div class="brand">시장 기록</div>""", width="content")
        for label, options, key in [("종목", ASSETS, "asset"), ("차트 주기", SHEETS, "period")]:
            current = st.session_state.get(key) or next(iter(options))
            st.segmented_control(label, list(options), default=next(iter(options)), key=key,
                                 on_change=keep_choice, args=(key, current),
                                 label_visibility="collapsed")
    asset, period = st.session_state.asset, st.session_state.period
    path = ROOT / ASSETS[asset][0]
    try:
        stat = path.stat()
        with st.spinner(f"{asset} {period} 데이터를 읽고 있습니다."):
            data, groups = load_prices(str(path), SHEETS[period], (stat.st_mtime_ns, stat.st_size))
    except FileNotFoundError:
        st.error(f"앱과 같은 폴더에 {path.name} 파일을 넣어 주세요. 대소문자도 확인해 주세요.")
        st.stop()
    except (BadZipFile, ET.ParseError, KeyError, IndexError):
        st.error(f"{path.name}의 엑셀 구조를 확인해 주세요. 저장소에 원본 .xlsx 파일을 올려 주세요.")
        st.stop()
    except (OSError, ValueError, ImportError) as exc:
        st.error(f"{path.name} 파일을 읽지 못했습니다. {exc}")
        st.stop()
    draw_chart(data, asset, period)
    show_table(data, groups, asset, period)


# 차트가 외부 서버나 별도 JS 패키지에 의존하지 않도록 한 파일에 포함했다.
CHART = r"""<!doctype html>
<html lang="ko">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<style>
*{box-sizing:border-box}
:root{--ink:#172d43;--muted:#65778c;--line:#dce5ec;--brand:#00796d;--soft:#e6f5f3}
body{margin:0;overflow:hidden;background:transparent;color:var(--ink);font:13px/1.4 system-ui,"Noto Sans KR",sans-serif;font-variant-numeric:tabular-nums}
main{background:white;display:flex;flex-direction:column;border-radius:16px;border:1px solid var(--line);padding:15px 20px 10px;height:100vh}
.flex{display:flex;align-items:center;gap:10px;flex-wrap:wrap}
.between{justify-content:space-between}
.heading{gap:16px;margin-bottom:12px}
h1{font-size:19px;letter-spacing:-.6px;margin:0}
small,.muted{color:var(--muted);font-size:12px}
#last{font-size:25px;letter-spacing:-.8px;line-height:1.1}
.change{border-radius:5px;padding:3px 7px;font-weight:700;font-size:14px}
#stamp{text-align:right;line-height:1.6}
#state{color:var(--brand);font-weight:650}
.tools{padding:10px 0;border-top:1px solid #e8edf2;gap:9px}
.group{display:flex;gap:3px;align-items:center}
button{font-family:inherit;font-weight:550;font-size:12px; white-space:nowrap;cursor:pointer;border:1px solid transparent;padding:5px 9px;background:#fff;color:#53677c;border-radius:6px;line-height:17px}
button:hover:not(:disabled){background:#f1f5f9;color:var(--ink)}
button:focus-visible,canvas:focus-visible{outline:2px solid var(--brand);outline-offset:1px}
button:disabled{cursor:default;opacity:.4}
button[aria-pressed=true],button[aria-pressed=true]:hover{background:var(--soft);color:var(--brand)}
.seg{padding:2px;background:#f1f5f9;border-radius:8px;gap:0}
.seg button{background:transparent}
.seg button[aria-pressed=true]{background:white;color:var(--ink);box-shadow:0 1px 3px #14294122}
#log[aria-pressed=true]{color:var(--brand);background:var(--soft);box-shadow:0 0 0 1px #9fd3c9}
#averages{flex-wrap:wrap;gap:4px}
#averages button{padding:4px 7px;color:#8392a0;font-weight:500}
#averages button[aria-pressed=true]{border-color:var(--line);color:var(--ink);background:white;font-weight:650}
i{display:inline-block;height:3px;width:12px;border-radius:3px;vertical-align:middle;background:var(--color);margin-right:5px}
[aria-pressed=false] i{opacity:.35}
#reading{gap:6px 14px;min-height:26px;font-size:12px;padding:2px 0 5px}
#reading span{white-space:nowrap}
#reading b{font-weight:600}
.plot{min-height:0;position:relative;flex:1}
canvas{display:block;width:100%;height:100%;touch-action:pan-y;user-select:none}
#graph{position:absolute;inset:0;cursor:crosshair}
#nav{height:46px;cursor:grab}
#graph.drag,#nav.drag{cursor:grabbing}
.foot{gap:5px;padding:7px 0 0}
.actions{gap:4px}
.actions button{border-color:var(--line);padding:4px 8px;min-width:29px}
#span{font-size:12px;font-weight:600;white-space:nowrap}
#note{font-size:12px;color:var(--muted)}
@media(max-width:1000px){.heading{gap:6px}.tools{gap:6px}#note{order:3;width:100%;font-size:11px}#reading{gap:4px 10px}}
@media(max-width:700px){
 main{padding:10px}#caption{display:none}#stamp{font-size:11px;text-align:left;display:flex;gap:6px}h1{font-size:16px}
 #last{font-size:20px}.heading{margin-bottom:6px}.change{font-size:12px}.flex{gap:6px}
 #reading{font-size:11px;min-height:41px;align-content:flex-start}.tools{padding:6px 0}
 #averages{order:3;gap:1px}#averages button,button{font-size:11px;padding:4px 5px}
 #averages span{font-size:11px}i{width:8px;margin-right:3px}#nav{height:37px}
 .actions button{padding:4px 8px}#span{font-size:11px}#note{font-size:10px}
}
</style>
</head>
<body>
<main>
 <div class="flex between heading">
  <div class="flex" style="gap:16px">
   <div><h1 id="asset"></h1><small id="caption"></small></div>
   <div class="flex"><strong id="last"></strong><small id="unit"></small><span class="change" id="delta"></span></div>
  </div>
  <div id="stamp" class="muted"><div id="asof"></div><div id="state"></div></div>
 </div>
 <div class="flex between tools">
  <div class="group seg">
   <button id="candle" aria-pressed="true">캔들</button>
   <button id="line" aria-pressed="false">종가선</button>
   <button id="log" title="같은 비율의 등락을 같은 높이로 표시" aria-pressed="false">로그</button>
  </div>
  <div class="group" id="averages"><span class="muted">이동평균</span></div>
  <div class="group seg" id="presets"></div>
 </div>
 <div id="reading" class="flex"></div>
 <div class="plot"><canvas id="graph" role="img" tabindex="0" aria-label="가격과 거래량. 좌우 방향키로 이동하고 더하기와 빼기로 확대하거나 축소합니다."></canvas></div>
 <canvas id="nav" tabindex="0" aria-label="전체 기간 종가. 원하는 시점을 누르거나 선택 구간을 끌어 이동하세요."></canvas>
 <div class="flex between foot">
  <div id="span"></div>
  <div id="note"></div>
  <div class="group actions">
   <button id="first" title="첫 구간">처음</button>
   <button id="prev" aria-label="이전 구간">←</button>
   <button id="minus" aria-label="축소">−</button>
   <button id="plus" aria-label="확대">＋</button>
   <button id="next" aria-label="다음 구간">→</button>
   <button id="end" title="최신 구간">최신</button>
  </div>
 </div>
</main>
<script>
"use strict";
// 열 순서는 Python의 PRICE와 OVERLAYS를 따른다.
const cfg = __OPTIONS__, rows = __DATA__;
const el = id => document.getElementById(id);
const graph = el("graph"), nav = el("nav"), n = rows.length, last = rows[n-1];
const up="#e34a52", down="#2871d9", neutral="#62778b", teal="#00796d";
const clamp=(x,min,max)=>Math.max(min,Math.min(max,x));
const color=v=>v>0?up:v<0?down:neutral;
const priceFmt=new Intl.NumberFormat("en-US",{minimumFractionDigits:2,maximumFractionDigits:2});
const intFmt=new Intl.NumberFormat("en-US",{maximumFractionDigits:0});
const fmt=v=>v==null?"—":priceFmt.format(v);
const pct=v=>v==null?"—":(v>0?"+":"")+fmt(v)+"%";
const full=r=>r.slice(1,5).every(Number.isFinite)&&r[2]>=Math.max(r[1],r[4],r[3])&&r[3]<=Math.min(r[1],r[4]);
const valid=rows.map(full);
const barColor=r=>color(r[4]-r[1]);
el("asset").textContent=cfg.asset;
el("caption").textContent=cfg.name;
el("last").textContent=fmt(last[4]);
el("unit").textContent=cfg.unit;
el("delta").textContent=pct(last[6]);
el("delta").style.color=color(last[6]);
el("delta").style.backgroundColor=color(last[6])+"10";
el("asof").textContent=last[0]+"  미국 장 마감";
el("state").textContent=cfg.period+"  ·  "+cfg.status+"  ·  "+intFmt.format(n)+"개 봉";
const ranges=cfg.period==="연봉"?[10,20]:cfg.period==="월봉"?[24,60,120]:[60,120,250];
let count=Math.min(n,cfg.period==="연봉"?n:(window.innerWidth<520?60:120)), start=n-count, candles=true;
let logMode=cfg.period==="연봉";
let cursor=null, drag=null, pending=false, plotWidth=1, wheel=0;
const series=[
 {label:"5",id:7,c:"#dd8c15",show:false},
 {label:"20",id:8,c:"#009789",show:true},
 {label:"60",id:9,c:"#8c61cf",show:true},
 {label:"120",id:10,c:"#bc617a",show:false},
 {label:"200",id:11,c:"#915b31",show:false},
 {label:"BB",id:12,c:"#50799c",show:false}
];
function setRange(value, index){
 count=clamp(Math.round(value),Math.min(n,6),n);
 start=clamp(Math.round(index),0,n-count);
 cursor=null;
 schedule();
}
function zoom(factor,anchor=1){
 const length=clamp(Math.round(count*factor),Math.min(n,6),n);
 setRange(length,start+(count-length)*anchor);
}
function shift(fraction){setRange(count,start+Math.round(fraction*count))}
function mode(value){
 candles=value;
 el("candle").setAttribute("aria-pressed",value);
 el("line").setAttribute("aria-pressed",!value);
 schedule();
}
el("log").onclick=()=>{logMode=!logMode;schedule()};
el("candle").onclick=()=>mode(true);
el("line").onclick=()=>mode(false);
el("first").onclick=()=>setRange(count,0);
el("end").onclick=()=>setRange(count,n-count);
el("prev").onclick=()=>shift(-.8);
el("next").onclick=()=>shift(.8);
el("minus").onclick=()=>zoom(1.6);
el("plus").onclick=()=>zoom(.625);
for(const s of series){
 if(!rows.some(r=>r[s.id]!=null) || !cfg.available[s.id-7] || (s.id===12&&!cfg.available[6])){s.show=false;continue}
 const b=document.createElement("button");
 b.title=s.id===12?"볼린저밴드 상한·하한":s.label+"봉 단순 이동평균";
 b.innerHTML="<i></i>"+s.label;
 b.style.setProperty("--color",s.c);
 b.setAttribute("aria-pressed",s.show);
 b.onclick=()=>{s.show=!s.show;b.setAttribute("aria-pressed",s.show);schedule()};
 el("averages").append(b);
}
for(const amount of [...ranges.filter(x=>x<n),n]){
 const b=document.createElement("button");
 b.dataset.amount=amount;
 b.textContent=amount===n?"전체":amount+"봉";
 b.onclick=()=>setRange(amount,n-amount);
 el("presets").append(b);
}
function setup(canvas){
 const w=canvas.clientWidth,h=canvas.clientHeight,d=Math.min(3,window.devicePixelRatio||1);
 if(canvas.width!==Math.round(w*d)||canvas.height!==Math.round(h*d)){
  canvas.width=Math.round(w*d);canvas.height=Math.round(h*d);
 }
 const ctx=canvas.getContext("2d");
 ctx.setTransform(d,0,0,d,0,0);ctx.clearRect(0,0,w,h);
 ctx.font='11px system-ui,sans-serif';ctx.textBaseline="middle";
 ctx.lineCap="round";ctx.lineJoin="round";
 return [ctx,w,h];
}
function stroke(ctx,x1,y1,x2,y2,ink,thick=1){
 ctx.beginPath();ctx.moveTo(x1,y1);ctx.lineTo(x2,y2);ctx.strokeStyle=ink;ctx.lineWidth=thick;ctx.stroke();
}
function readout(i){
 const r=rows[i], ok=valid[i];
 const values=[["시",ok?fmt(r[1]):"—"],["고",ok?fmt(r[2]):"—"],["저",ok?fmt(r[3]):"—"],["종",fmt(r[4])],["거래량",r[5]==null?"—":intFmt.format(r[5])]];
 el("reading").innerHTML="<b>"+r[0]+"</b>"+values.map(([name,value])=>
  "<span><span class='muted'>"+name+"</span> <b>"+value+"</b></span>").join("")+
  "<b style='color:"+color(r[6])+"'>"+pct(r[6])+"</b>";
}
function schedule(){
 if(!pending){pending=true;requestAnimationFrame(()=>{pending=false;draw()})}
}
const whole=rows.map(r=>r[4]), low=Math.min(...whole),high=Math.max(...whole);
function navigatorChart(){
 const [ctx,w,h]=setup(nav),left=w*start/n,win=w*count/n;
 ctx.fillStyle="#f4f7fa";ctx.fillRect(0,0,w,h);
 ctx.beginPath();
 for(let i=0;i<n;i++)ctx.lineTo(w*(i+.5)/n,h-4-(h-9)*(whole[i]-low)/(high-low||1));
 ctx.strokeStyle="#82a0b2";ctx.lineWidth=1;ctx.stroke();
 ctx.lineTo(w*(n-.5)/n,h);ctx.lineTo(w*.5/n,h);ctx.closePath();ctx.fillStyle="#82a0b220";ctx.fill();
 ctx.fillStyle="#009a8925";ctx.fillRect(left,0,win,h);
 ctx.strokeStyle=teal;ctx.strokeRect(left+.5,.5,Math.max(1,win-1),h-1);
 if(win>20){for(let x of [left,left+win-4]){ctx.fillStyle=teal;ctx.fillRect(x,0,4,h)}}
}
function draw(){
 const [ctx,w,h]=setup(graph);
 if(w<20||h<20)return;
 const margin=w<500?66:81, W=plotWidth=Math.max(5,w-margin), dx=W/count;
 const top=10, bottom=h-25, priceH=Math.max(20,(bottom-top)*.735);
 const volumeH=(bottom-top)*.19, end=start+count-1;
 const bars=candles&&dx>=1.9;
 const layers=series.filter(s=>s.show).flatMap(s=>s.id===12?[s,{...s,id:13}]:[s]);
 let min=Infinity,max=-Infinity,vol=0,incomplete=false;
 for(let i=start;i<=end;i++){
  const r=rows[i];
  max=Math.max(max,bars&&valid[i]?r[2]:r[4]);
  min=Math.min(min,bars&&valid[i]?r[3]:r[4]);
  vol=Math.max(vol,r[5]||0);incomplete=incomplete||!valid[i];
  for(const s of layers){
   if(r[s.id]!=null){max=Math.max(max,r[s.id]);min=Math.min(min,r[s.id])}
  }
 }
 const useLog=logMode&&min>0;
 el("log").disabled=min<=0;
 el("log").setAttribute("aria-pressed",useLog);
 const scale=useLog?Math.log:v=>v;
 const valueAt=useLog?Math.exp:v=>v;
 const positive=min>=0;
 min=scale(min);max=scale(max);
 const padding=(max-min||Math.abs(max)||1)*.07;
 max+=padding;min-=padding;
 if(positive&&!useLog)min=Math.max(0,min);
 const x=i=>(i-start+.5)*dx, y=value=>top+priceH*(max-scale(value))/(max-min);
 const i=cursor==null?end:clamp(start+Math.floor(cursor/dx),start,end),r=rows[i];
 const mark=y(r[4]),ink=color(r[6]);
 const steps=h<275?3:5;
 ctx.setLineDash([3,4]);
 for(let j=0;j<=steps;j++){
  const yy=top+priceH*j/steps;
  stroke(ctx,0,yy,W,yy,"#dee6ed");
  ctx.textAlign="right";ctx.fillStyle=neutral;if(Math.abs(yy-mark)>18)ctx.fillText(fmt(valueAt(max-(max-min)*j/steps)),w-5,yy);
 }
 const labels=Math.min(count,Math.max(2,Math.floor(W/114)));
 for(let j=0;j<labels;j++){
  const i=start+Math.round((count-1)*j/(labels-1));
  stroke(ctx,x(i),top,x(i),bottom,"#e9eef3");
  const date=rows[i][0],txt=cfg.period==="연봉"?date.slice(0,4):cfg.period==="월봉"?date.slice(0,7):date;
  ctx.fillStyle=neutral;ctx.textAlign="center";
  ctx.fillText(txt,clamp(x(i),34,W-34),h-11);
 }
 ctx.setLineDash([]);
 stroke(ctx,0,bottom,W,bottom,"#d9e3eb");stroke(ctx,W,0,W,bottom,"#d9e3eb");
 if(vol>0){
  ctx.fillStyle=neutral;ctx.textAlign="right";ctx.fillText("거래량",w-5,bottom-volumeH*.55);
  ctx.globalAlpha=.49;
  for(let i=start;i<=end;i++){
   const r=rows[i];if(r[5]==null)continue;
   const size=volumeH*r[5]/vol,width=Math.max(.65,dx*.69);
   ctx.fillStyle=valid[i]?barColor(r):color(r[6]);ctx.fillRect(x(i)-width/2,bottom-size,width,size);
  }
  ctx.globalAlpha=1;
 }
 function line(id,ink,weight){
  ctx.beginPath();let active=false;
  for(let i=start;i<=end;i++){
   const v=rows[i][id];
   if(v==null){active=false;continue}
   if(active)ctx.lineTo(x(i),y(v));else ctx.moveTo(x(i),y(v));
   active=true;
  }
  ctx.strokeStyle=ink;ctx.lineWidth=weight;ctx.stroke();
 }
 if(!bars){line(4,"#176197",1.65)}
 else for(let i=start;i<=end;i++){
  const r=rows[i],xx=x(i);
  if(!valid[i]){
   if(i>start&&!valid[i-1])stroke(ctx,x(i-1),y(rows[i-1][4]),xx,y(r[4]),"#176197",1.65);
   else{ctx.beginPath();ctx.arc(xx,y(r[4]),1.9,0,Math.PI*2);ctx.fillStyle="#176197";ctx.fill()}
   continue;
  }
  const ink=barColor(r),bw=Math.max(1,Math.min(45,.7*dx));
  stroke(ctx,xx,y(r[2]),xx,y(r[3]),ink,1);
  ctx.fillStyle=ink;
  ctx.fillRect(xx-bw/2,Math.min(y(r[1]),y(r[4])),bw,Math.max(1,Math.abs(y(r[1])-y(r[4]))));
 }
 for(const s of layers){
  if(s.id>=12)ctx.setLineDash([4,3]);
  line(s.id,s.c,s.id>=12?1.1:1.55);ctx.setLineDash([]);
 }
 if(cursor!==null){
  ctx.setLineDash([3,3]);stroke(ctx,x(i),0,x(i),bottom,"#496277");
  ctx.setLineDash([]);ctx.beginPath();ctx.arc(x(i),y(r[4]),3.6,0,Math.PI*2);ctx.fillStyle=teal;ctx.fill();
  const cx=clamp(x(i),38,W-38);ctx.clearRect(0,h-23,W,23);ctx.fillStyle="#253f55";ctx.fillRect(cx-38,h-22,76,22);
  ctx.fillStyle="#fff";ctx.textAlign="center";ctx.fillText(r[0],cx,h-11);
 }
 ctx.setLineDash([3,3]);stroke(ctx,0,mark,W,mark,ink+"b0");ctx.setLineDash([]);
 ctx.fillStyle=ink;ctx.fillRect(W,mark-10,margin,20);ctx.fillStyle="white";ctx.textAlign="center";ctx.fillText(fmt(r[4]),W+margin/2,mark);
 readout(i);navigatorChart();
 el("span").textContent=rows[start][0]+" – "+rows[end][0]+"  ·  "+intFmt.format(count)+"봉";
 el("note").textContent=!bars&&candles?"봉이 조밀해 종가선으로 표시합니다. ＋로 확대하세요.":bars&&incomplete?"시가·고가·저가가 불완전한 봉은 종가만 표시합니다.":"차트를 좌우로 끌거나 아래 전체 구간을 눌러 이동하세요.";
 for(const b of el("presets").children)b.setAttribute("aria-pressed",Number(b.dataset.amount)===count);
 el("first").disabled=el("prev").disabled=start===0;
 el("end").disabled=el("next").disabled=end===n-1;
 el("minus").disabled=count===n;el("plus").disabled=count<=6;
}
for(const canvas of [graph,nav]){
 const overview=canvas===nav;
 const pos=e=>e.clientX-canvas.getBoundingClientRect().left;
 canvas.onpointerdown=e=>{
  if(!e.isPrimary||e.button!==0)return;
  const x=pos(e);
  if(overview){
   const focus=x*n/nav.clientWidth;
   if(focus<start||focus>=start+count)setRange(count,focus-count/2);
  }
  drag={x,initial:start,pid:e.pointerId,canvas};
  canvas.setPointerCapture(e.pointerId);canvas.classList.add("drag");
  cursor=overview?null:x;schedule();
 };
 canvas.onpointermove=e=>{
  if(drag&&drag.canvas===canvas&&e.pointerId===drag.pid){
   const delta=pos(e)-drag.x;
   if(Math.abs(delta)>2||start!==drag.initial)setRange(count,drag.initial+delta*(overview?n/nav.clientWidth:-count/plotWidth));
  }else if(!overview&&!drag){cursor=pos(e);schedule()}
 };
 canvas.onlostpointercapture=()=>{drag=null;canvas.classList.remove("drag")};
 canvas.onpointerleave=e=>{if(!drag&&e.pointerType==="mouse"){cursor=null;schedule()}};
 canvas.onwheel=e=>{
  const horiz=Math.abs(e.deltaX)>Math.abs(e.deltaY);
  if(!horiz&&!e.shiftKey)return;
  e.preventDefault();
  wheel+=(horiz?e.deltaX:e.deltaY)*(e.deltaMode===1?20:1)*count/plotWidth;
  const bars=Math.trunc(wheel);
  if(bars){setRange(count,start+bars);wheel-=bars}
 };
 canvas.onkeydown=e=>{
  const action={ArrowLeft:()=>setRange(count,start-1),ArrowRight:()=>setRange(count,start+1),
   Home:()=>el("first").click(),End:()=>el("end").click(),"+":()=>zoom(.625),"-":()=>zoom(1.6)}[e.key];
  if(action){e.preventDefault();action()}
 };
}
new ResizeObserver(schedule).observe(graph.parentElement);
schedule();
</script>
</body>
</html>
"""


if __name__ == "__main__":
    main()
