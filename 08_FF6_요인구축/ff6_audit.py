# -*- coding: utf-8 -*-
"""
FDA FF6 1단계 과제: 데이터 수집 · 기초통계 · 품질 점검(Data Audit)
DataGuide 원자료  ->  FDA_ff6_data_check.xlsx (8개 시트) 채우기

[폴더 구조] 이 스크립트와 같은 폴더(week11_20222845)에 둔다.
  FDA_ff6_data_check.xlsx              제출 템플릿 (원본은 건드리지 않고 output/에 채운 사본 저장)
  01_universe.xlsx                     보통주 종목 목록(코드·KSIC·최초상장일·상장폐지일)
                                       -> ETF·ETN·리츠·펀드를 거르는 기준
  월별수익률.xlsx                       수정주가수익률(현금배당포함)(%) [S410007900] 월간 -> RET(=RET_TR)
                                       (없으면 ../week10_20222845/월별수익률.xlsx를 찾고, 그래도 없으면
                                        배당 미포함 수정주가수익률을 RET로 사용)
  dg_mcap_1980_2025.xlsx               시가총액(백만원) [S410001250] 월간 -> ME (실제 상장주식수 기준, 1980-01~)
                                       (없으면 week10 폴더를 찾고, 그래도 없으면 S420002300을 ME로 사용)
  risk_free_rate_monthly_final.xlsx    RF (교수자 제공, Inventory 기록용)
  FDA_ff6/
    FDA_ff6_monthly_kospi_1980_2025.xlsx    수정주가수익률 · 시가총액 · 시장구분 (월간)
    FDA_ff6_monthly_kosdaq_1980_2025.xlsx
    FDA_ff6_index_monthly_1980_2025.xlsx    KOSPI·KOSDAQ(+TR) 지수·수익률·시가총액
    FDA_ff6_fs_cons_kospi.xlsx / _kosdaq    연결 재무 (재무년월 형식)
    FDA_ff6_fs_sep_kospi.xlsx  / _kosdaq    별도 재무
    FDA_ff6_ifrs_adoption_kospi.xlsx / _kosdaq   IFRS 도입 재무년월
    FDA_ff6_info_kospi.xlsx / _kosdaq       종목정보(참고)

[출력] output/
  FDA_ff6_data_check.xlsx    채워진 제출 파일
  panel_monthly.csv          종목×월 Long 패널 (상장월만, 금융업/첫달/상폐월 플래그 포함)
  annual_selected.csv        기업×회계연도 재무 (연결 우선 1행 선택, 표본 플래그 포함)
  process_report.txt         처리 로그 · 검산 결과

[실행] python ff6_audit.py   (pandas, numpy, openpyxl 필요)
       처음 실행은 엑셀 읽기에 몇 분 걸린다. 두 번째부터는 output/_cache를 재사용한다.

[원칙] 이상치 삭제·winsorizing·0 대체 없음. 계산은 원 정밀도, 표시만 소수 2자리.
"""
import glob
import os
import pickle
import re
import sys
from datetime import datetime

import numpy as np
import pandas as pd
import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))
FF = os.path.join(HERE, "FDA_ff6")
OUT = os.path.join(HERE, "output")
CACHE = os.path.join(OUT, "_cache")

START, END = pd.Period("1980-01", "M"), pd.Period("2025-12", "M")
KOSDAQ_OPEN = pd.Period("1996-07", "M")
FS_CUTOFF = pd.Timestamp("2024-12-31")
Q3_YEARS = [1980, 1985, 1990, 1995, 1996, 1997, 2000, 2005, 2010, 2015, 2020, 2025]
MKT_OK = {"KS", "KQ"}  # DataGuide 시장구분: KS=유가증권(KOSPI), KQ=코스닥
EOK = 100.0            # 백만원 -> 억원
JO = 1_000_000.0       # 백만원 -> 조원

log = []


def say(*a):
    s = " ".join(str(x) for x in a)
    print(s, flush=True)
    log.append(s)


# =====================================================================
# 0. DataGuide 엑셀 읽기 도구
# =====================================================================
def need(path):
    if not os.path.exists(path):
        sys.exit(f"[중단] 파일이 없습니다: {path}")
    return path


def cached(name, src_paths, builder):
    """원본 파일 수정시각이 같으면 pickle 캐시를 재사용한다."""
    os.makedirs(CACHE, exist_ok=True)
    key = tuple((os.path.basename(p), os.path.getmtime(p), os.path.getsize(p)) for p in src_paths)
    fp = os.path.join(CACHE, name + ".pkl")
    if os.path.exists(fp):
        try:
            with open(fp, "rb") as f:
                k, obj = pickle.load(f)
            if k == key:
                say(f"  (캐시 사용: {name})")
                return obj
        except Exception:
            pass
    obj = builder()
    with open(fp, "wb") as f:
        pickle.dump((key, obj), f)
    return obj


def read_rows(path):
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    ws = wb.worksheets[0]
    rows = [r for r in ws.iter_rows(values_only=True)]
    wb.close()
    # 뒤쪽 완전 빈 행 제거
    while rows and all(v is None for v in rows[-1]):
        rows.pop()
    return rows


def header_index(rows, first="코드"):
    for i, r in enumerate(rows[:40]):
        if r and isinstance(r[0], str) and r[0].strip() == first:
            return i
    sys.exit("DataGuide 머리글(코드) 행을 찾지 못했습니다.")


def last_updated(rows):
    for r in rows[:3]:
        for v in r:
            if isinstance(v, str) and "Last Updated" in v:
                m = re.search(r"(\d{4}-\d{2}-\d{2})", v)
                return m.group(1) if m else v
    return ""


def to_date(v):
    """DataGuide 날짜(20101231, '20101231', datetime) -> Timestamp"""
    if v is None or (isinstance(v, float) and np.isnan(v)):
        return pd.NaT
    if isinstance(v, datetime):
        return pd.Timestamp(v)
    s = str(v).strip().split(".")[0]
    if re.fullmatch(r"\d{8}", s):
        return pd.to_datetime(s, format="%Y%m%d", errors="coerce")
    return pd.NaT


# =====================================================================
# 1. 종목 목록(universe)
# =====================================================================
def load_universe():
    path = need(os.path.join(HERE, "01_universe.xlsx"))

    def build():
        rows = read_rows(path)
        h = header_index(rows)
        hdr = [str(x).strip() if x is not None else f"_c{j}" for j, x in enumerate(rows[h])]
        df = pd.DataFrame([list(r) + [None] * (len(hdr) - len(r)) for r in rows[h + 1:]], columns=hdr)
        return df, last_updated(rows)

    df, upd = cached("universe", [path], build)
    df = df[df["코드"].notna()].copy()
    df["코드"] = df["코드"].astype(str).str.strip()
    # 실수로 아래에 다른 DataGuide 블록이 붙은 파일 방어: 정상 종목 행만 남김
    ok = df["코드"].str.fullmatch(r"A[0-9A-Z]{6}") & ~df["상장된 시장"].astype(str).str.contains("IFRS|FS\\d", regex=True)
    if (~ok).sum():
        say(f"  ! 01_universe: 종목 행이 아닌 {int((~ok).sum())}행 무시")
    df = df[ok].drop_duplicates("코드")
    ksic_col = next(c for c in df.columns if "산업분류코드" in c and "대분류" in c)
    df["KSIC"] = df[ksic_col].astype(str).str.strip().str.upper().str[:1].where(df[ksic_col].notna())
    df["LIST_DT"] = df["최초상장일"].map(to_date)
    df["DELIST_DT"] = df["상장폐지일"].map(to_date)
    df["FIN"] = df["KSIC"].eq("K")
    say(f"[universe] 01_universe.xlsx: 보통주 {len(df):,}종목 (금융업 KSIC=K {int(df.FIN.sum()):,}, "
        f"KSIC 없음 {int(df.KSIC.isna().sum()):,}, 상장폐지일 있음 {int(df.DELIST_DT.notna().sum()):,}) "
        f"| Last Updated {upd}")
    return df[["코드", "코드명", "KSIC", "FIN", "LIST_DT", "DELIST_DT", "상장된 시장", "결산월"]], upd


# =====================================================================
# 2. 월별 개별주식 (RET · ME · 시장구분)
# =====================================================================
def load_monthly_file(path):
    def build():
        rows = read_rows(path)
        h = header_index(rows)
        hdr = list(rows[h])
        ci = {str(x).strip(): j for j, x in enumerate(hdr) if isinstance(x, str)}
        dcols = [(j, pd.Period(pd.Timestamp(x), "M")) for j, x in enumerate(hdr) if isinstance(x, datetime)]
        recs = {"RET": [], "ME": [], "MKT": []}
        names, items = {}, {}
        for r in rows[h + 1:]:
            if not r or r[0] is None:
                continue
            code = str(r[0]).strip()
            item = str(r[ci["아이템명"]])
            names[code] = r[ci["코드명"]]
            if "수익률" in item:
                var = "RET"
            elif "시가총액" in item:
                var = "ME"
            elif "시장구분" in item:
                var = "MKT"
            else:
                continue
            items[var] = (item, str(r[ci["아이템코드"]]) if "아이템코드" in ci else "")
            for j, p in dcols:
                v = r[j] if j < len(r) else None
                if v is None or v == "":
                    continue
                recs[var].append((code, p, v))
        out = {}
        for var, lst in recs.items():
            d = pd.DataFrame(lst, columns=["코드", "ym", var])
            if var != "MKT":
                d[var] = pd.to_numeric(d[var], errors="coerce")
                d = d.dropna(subset=[var])
            else:
                d[var] = d[var].astype(str).str.strip().str.upper()
            out[var] = d
        return out, names, items, last_updated(rows), (dcols[0][1], dcols[-1][1])

    return cached(os.path.basename(path), [path], build)


def _cands(name):
    return [os.path.join(HERE, name), os.path.join(FF, name),
            os.path.join(os.path.dirname(HERE), "week10_20222845", name)]


TR_CANDIDATES = _cands("월별수익률.xlsx")          # 수정주가수익률(현금배당포함) S410007900
MC_CANDIDATES = _cands("dg_mcap_1980_2025.xlsx")   # 시가총액 S410001250 (실제 상장주식수 기준)


def load_item_file(cands, item_test, col, label):
    """DataGuide 월간 파일(시트 여러 장 가능)에서 item_test(아이템명)를 통과하는 항목만 읽어 Long 형태로 반환"""
    path = next((p for p in cands if os.path.exists(p)), None)
    if path is None:
        return None, None, None

    def build():
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
        recs, item, upd = [], None, ""
        for ws in wb.worksheets:
            rows = [r for r in ws.iter_rows(values_only=True)]
            try:
                h = header_index(rows)
            except SystemExit:
                continue
            upd = upd or last_updated(rows)
            hdr = list(rows[h])
            ci = {str(x).strip(): j for j, x in enumerate(hdr) if isinstance(x, str)}
            dcols = [(j, pd.Period(pd.Timestamp(x), "M")) for j, x in enumerate(hdr) if isinstance(x, datetime)]
            for r in rows[h + 1:]:
                if not r or r[0] is None:
                    continue
                nm = str(r[ci["아이템명"]])
                if not item_test(nm):
                    continue
                item = (nm, str(r[ci["아이템코드"]]))
                for j, p in dcols:
                    v = r[j] if j < len(r) else None
                    if v is not None and v != "":
                        recs.append((str(r[0]).strip(), p, v))
        wb.close()
        d = pd.DataFrame(recs, columns=["코드", "ym", col])
        d[col] = pd.to_numeric(d[col], errors="coerce")
        d = d.dropna().drop_duplicates(["코드", "ym"])
        return d, item, upd

    d, item, upd = cached(f"{col}_" + os.path.basename(path), [path], build)
    say(f"[{label}] {os.path.basename(path)}: {item[0] if item else '?'} [{item[1] if item else ''}] "
        f"{d.코드.nunique():,}종목, {len(d):,} 종목-월 ({d.ym.min()}~{d.ym.max()}) | Last Updated {upd}")
    return d, item, (path, upd)


def load_tr():
    return load_item_file(TR_CANDIDATES, lambda nm: "현금배당" in nm, "RET", "월별 TR")


def load_mc():
    return load_item_file(MC_CANDIDATES, lambda nm: nm.startswith("시가총액") and "전체" not in nm and "우선" not in nm,
                          "ME", "월별 ME")


def load_monthly(uni):
    files = [need(os.path.join(FF, "FDA_ff6_monthly_kospi_1980_2025.xlsx")),
             need(os.path.join(FF, "FDA_ff6_monthly_kosdaq_1980_2025.xlsx"))]
    parts = {"RET": [], "ME": [], "MKT": []}
    names, items, meta = {}, {}, {}
    for f in files:
        d, nm, it, upd, rng = load_monthly_file(f)
        names.update(nm)
        items.update(it)
        meta[os.path.basename(f)] = (upd, rng)
        say(f"[월별] {os.path.basename(f)}: 종목 {len(nm):,} | RET {len(d['RET']):,} ME {len(d['ME']):,} "
            f"| 기간 {rng[0]}~{rng[1]} | Last Updated {upd}")
        for k in parts:
            parts[k].append(d[k])
    merged = {}
    for k, lst in parts.items():
        d = pd.concat(lst, ignore_index=True)
        n0 = len(d)
        # 두 시장 파일에 모두 있는 종목(이전상장)은 같은 값이 두 번 들어 있음 -> 중복 제거
        conflict = d.groupby(["코드", "ym"])[k].nunique()
        nconf = int((conflict > 1).sum())
        d = d.drop_duplicates(["코드", "ym"], keep="first")
        say(f"  {k}: 두 파일 중복 {n0 - len(d):,}행 제거 (값 불일치 {nconf}건)")
        merged[k] = d

    allcodes = set(names)
    ucodes = set(uni["코드"])
    say(f"[필터] 월별 파일 종목 {len(allcodes):,} 중 01_universe(보통주)에 있는 종목 {len(allcodes & ucodes):,}, "
        f"없는 종목 {len(allcodes - ucodes):,} (ETF·ETN·리츠·펀드 등 -> 제외)")
    say(f"       01_universe 종목 중 월별 파일에 없는 종목 {len(ucodes - allcodes):,}")

    ret_price = merged["RET"][merged["RET"]["코드"].isin(ucodes)].rename(columns={"RET": "RET_PRICE"})
    me_alt = merged["ME"][merged["ME"]["코드"].isin(ucodes)].rename(columns={"ME": "ME_ALT"})

    # ---- ME = 시가총액(S410001250, 실제 상장주식수 기준, 1980-01~) / ME_ALT = 상장예정주식수 포함(S420002300, 비교용)
    mc, mc_item, mc_meta = load_mc()
    items["ME_ALT"] = items["ME"]
    if mc is not None and len(mc):
        me = mc[mc["코드"].isin(ucodes)]
        items["ME"] = mc_item
        meta["MC"] = mc_meta
    else:
        say("  ! dg_mcap_1980_2025.xlsx를 찾지 못해 시가총액(상장예정주식수 포함)을 ME로 사용합니다(KOSPI 1980–1989 결측).")
        me = me_alt.rename(columns={"ME_ALT": "ME"})
        meta["MC"] = None
    mkt = merged["MKT"][merged["MKT"]["코드"].isin(ucodes)]

    # ---- RET = 배당 포함 총수익률(있으면), RET_PRICE = 배당 미포함 수정주가수익률(비교용)
    tr, tr_item, tr_meta = load_tr()
    items["RET_PRICE"] = items["RET"]
    if tr is not None and len(tr):
        ret = tr[tr["코드"].isin(ucodes)]
        items["RET"] = tr_item
        meta["TR"] = tr_meta
    else:
        say("  ! 월별수익률.xlsx(현금배당포함)를 찾지 못해 배당 미포함 수정주가수익률을 RET로 사용합니다.")
        ret = ret_price.rename(columns={"RET_PRICE": "RET"})
        meta["TR"] = None

    # ---- Outer Join (종목코드 × 기준연월)
    p = ret.merge(me, on=["코드", "ym"], how="outer")
    p = p.merge(ret_price, on=["코드", "ym"], how="outer")
    p = p.merge(me_alt, on=["코드", "ym"], how="outer")
    p = p.merge(mkt, on=["코드", "ym"], how="outer")
    p = p[(p.ym >= START) & (p.ym <= END)]
    p = p.merge(uni[["코드", "FIN", "KSIC", "LIST_DT", "DELIST_DT"]], on="코드", how="left")
    p = p.sort_values(["코드", "ym"]).reset_index(drop=True)

    # ---- 해당 월의 실제 소속시장
    p["LIST_YM"] = p["LIST_DT"].dt.to_period("M")
    p["DELIST_YM"] = p["DELIST_DT"].dt.to_period("M")
    prev_mkt = p.groupby("코드")["MKT"].shift(1)
    p["MARKET"] = p["MKT"].where(p["MKT"].isin(MKT_OK))
    # 상장폐지월: 월말 시장구분이 이미 '상장폐지(EX)'면 직전 월 시장을 사용 (폐지월 포함 규칙)
    fix = p["MARKET"].isna() & (p.ym == p.DELIST_YM) & prev_mkt.isin(MKT_OK)
    p.loc[fix, "MARKET"] = prev_mkt[fix]
    say(f"[시장] 상장폐지월 시장구분 보정 {int(fix.sum()):,}건 (월말 EX -> 직전 월 시장)")

    in_window = (p.ym >= p.LIST_YM) & (p.DELIST_YM.isna() | (p.ym <= p.DELIST_YM))
    pre_kosdaq = (p.MARKET == "KQ") & (p.ym < KOSDAQ_OPEN)
    listed = p.MARKET.notna() & in_window & ~pre_kosdaq

    drop = p[~listed]
    say(f"[상장기간] 상장월(KS/KQ & 최초상장일~상장폐지일) {int(listed.sum()):,} 종목-월 사용")
    say(f"   제외: RET 있음 {int(drop.RET.notna().sum()):,} / ME 있음 {int(drop.ME.notna().sum()):,} 종목-월 "
        f"(시장구분 KS/KQ 아님 {int((p.MARKET.isna() & (p.RET.notna() | p.ME.notna())).sum()):,}, "
        f"KS/KQ인데 상장기간 밖 {int((p.MARKET.notna() & ~in_window & (p.RET.notna() | p.ME.notna())).sum()):,}, "
        f"1996-07 이전 KQ {int(pre_kosdaq.sum()):,})")

    p = p[listed].copy()
    first_listed = p.groupby("코드")["ym"].transform("min")
    p["first_month"] = (p.ym == p.LIST_YM) | (p.ym == first_listed)
    p["delist_month"] = p.ym == p.DELIST_YM
    p["MARKET_NAME"] = p.MARKET.map({"KS": "KOSPI", "KQ": "KOSDAQ"})
    p["year"] = p.ym.dt.year
    p["ME_EOK"] = p.ME / EOK
    p["valid"] = p.RET.notna() & (p.ME > 0)
    p["코드명"] = p["코드"].map(names)
    return p, items, meta


# =====================================================================
# 3. 지수 (KOSPI · KOSDAQ · TR)
# =====================================================================
def load_index():
    path = need(os.path.join(FF, "FDA_ff6_index_monthly_1980_2025.xlsx"))

    def build():
        rows = read_rows(path)
        h = header_index(rows)
        hdr = list(rows[h])
        ci = {str(x).strip(): j for j, x in enumerate(hdr) if isinstance(x, str)}
        dcols = [(j, pd.Period(pd.Timestamp(x), "M")) for j, x in enumerate(hdr) if isinstance(x, datetime)]
        ser = {}
        for r in rows[h + 1:]:
            if not r or r[0] is None:
                continue
            key = (str(r[0]).strip(), str(r[ci["코드명"]]).strip(), str(r[ci["아이템명"]]).strip())
            ser[key] = pd.Series({p: r[j] for j, p in dcols}, dtype="float64")
        return ser, last_updated(rows)

    ser, upd = cached("index", [path], build)
    say(f"[지수] {os.path.basename(path)} | Last Updated {upd}")

    def get(code, word):
        for (c, nm, it), s in ser.items():
            if c == code and word in it:
                return s.dropna(), it, nm
        return pd.Series(dtype=float), None, None

    out = {}
    spec = {"KOSPI": "I.001", "KOSDAQ": "I.201", "KOSPI_TR": "I.030", "KOSDAQ_TR": "I.273"}
    for k, code in spec.items():
        out[k] = get(code, "종가지수")
        out[k + "_RET"] = get(code, "수익률")
        out[k + "_MCAP"] = get(code, "KRX시가총액")
        out[k + "_MCAP_COMMON"] = get(code, "보통주시가총액")
    for k in ["KOSPI", "KOSPI_RET", "KOSPI_MCAP", "KOSDAQ", "KOSDAQ_RET", "KOSDAQ_MCAP",
              "KOSDAQ_MCAP_COMMON", "KOSPI_TR", "KOSPI_TR_RET", "KOSDAQ_TR", "KOSDAQ_TR_RET"]:
        s = out[k][0]
        say(f"   {k:20s} n={len(s):4d}  {s.index.min() if len(s) else '-'} ~ {s.index.max() if len(s) else '-'}  ({out[k][1]})")
    kq = out["KOSDAQ"][0]
    if len(kq):
        say(f"   KOSDAQ 첫 지수값 {kq.index[0]} = {kq.iloc[0]:,.2f} "
            f"(1000 근처면 2004-01-26 기준지수 10배 상향이 과거까지 소급 반영된 계열)")
    return out, upd, path


# =====================================================================
# 4. 연간 재무 (연결 · 별도) — 재무년월 형식
# =====================================================================
FS_MAP = {"자산총계(백만원)": "TA", "자본총계(백만원)": "TE", "자본총계(지배)(백만원)": "PE",
          "우선주자본금(백만원)": "PREF", "비지배주주지분(백만원)": "NCI", "매출액(백만원)": "SALES",
          "매출원가(백만원)": "COGS", "판매비와관리비(백만원)": "SGA", "영업이익(백만원)": "OP",
          "당기순이익(백만원)": "NI", "이자비용(백만원)": "INT"}
CORE = ["TA", "TE", "SALES", "COGS", "SGA", "INT"]


def load_fs_file(path):
    def build():
        rows = read_rows(path)
        h = header_index(rows)
        types, codes, names, hdr = rows[h - 3], rows[h - 2], rows[h - 1], rows[h]
        cols = []
        for j in range(len(hdr)):
            if hdr[j] is not None:
                cols.append({"코드": "CODE", "코드명": "NAME", "결산월": "FYM_CUR",
                             "회계연도": "FY", "분기": "Q"}.get(str(hdr[j]).strip(), str(hdr[j])))
            elif names[j] is not None and str(names[j]).strip() in FS_MAP:
                cols.append(FS_MAP[str(names[j]).strip()])
            elif names[j] is not None and str(names[j]).strip() == "결산월":
                cols.append("FYM")          # 해당 회계기간의 결산월
            else:
                cols.append(f"_c{j}")
        df = pd.DataFrame([list(r) + [None] * (len(cols) - len(r)) for r in rows[h + 1:]], columns=cols)
        df = df[df.CODE.notna()].copy()
        typ = sorted({str(t) for t in types if t and "IFRS" in str(t)})
        return df, typ, last_updated(rows)

    return cached(os.path.basename(path), [path], build)


def load_fs(kind):
    lst, typ_all, upd_all = [], set(), set()
    for mk in ("kospi", "kosdaq"):
        path = need(os.path.join(FF, f"FDA_ff6_fs_{kind}_{mk}.xlsx"))
        df, typ, upd = load_fs_file(path)
        typ_all |= set(typ)
        upd_all.add(upd)
        lst.append(df)
        say(f"[재무 {kind}] {os.path.basename(path)}: {df.CODE.nunique():,}종목, {len(df):,}행, 유형 {typ}")
    d = pd.concat(lst, ignore_index=True)
    d["CODE"] = d.CODE.astype(str).str.strip()
    d["FY"] = pd.to_numeric(d.FY, errors="coerce")
    d = d.dropna(subset=["FY"])
    d["FY"] = d.FY.astype(int)
    for c in FS_MAP.values():
        if c in d:
            d[c] = pd.to_numeric(d[c], errors="coerce")
    for c in ("FYM", "FYM_CUR"):
        d[c] = pd.to_numeric(d[c], errors="coerce")
    n0 = len(d)
    d = d.drop_duplicates(["CODE", "FY"], keep="first")
    say(f"   KOSPI·KOSDAQ 파일 중복(이전상장 기업) {n0 - len(d):,}행 제거")
    return d, sorted(typ_all), sorted(upd_all)


def fiscal_end(fy, m):
    """DataGuide 회계연도 표기: 12월 결산은 FY년 12월, 그 외(3·6월 등)는 FY+1년 m월에 끝난다.
    (근거: 메리츠화재 2013 9개월 결산, 삼양홀딩스 2002 6개월 결산이 이 규칙에서만 맞음)"""
    y = fy if m == 12 else fy + 1
    return pd.Timestamp(year=int(y), month=int(m), day=1) + pd.offsets.MonthEnd(0)


def load_ifrs_adoption():
    out = {}
    for mk in ("kospi", "kosdaq"):
        path = need(os.path.join(FF, f"FDA_ff6_ifrs_adoption_{mk}.xlsx"))
        rows = read_rows(path)
        h = header_index(rows)
        for r in rows[h + 1:]:
            if r and r[0] and r[2] is not None:
                s = str(r[2]).split(".")[0]
                if re.fullmatch(r"\d{6}", s):
                    out[str(r[0]).strip()] = pd.Period(f"{s[:4]}-{s[4:]}", "M")
    say(f"[IFRS 도입] 도입 재무년월이 있는 종목 {len(out):,}")
    return out


def build_annual(uni):
    cons, ctyp, cupd = load_fs("cons")
    sep, styp, supd = load_fs("sep")
    adopt = load_ifrs_adoption()
    ucodes = set(uni.코드)
    cons = cons[cons.CODE.isin(ucodes)]
    sep = sep[sep.CODE.isin(ucodes)]

    key = ["CODE", "FY"]
    c = cons.set_index(key)
    s = sep.set_index(key)
    idx = c.index.union(s.index)
    c, s = c.reindex(idx), s.reindex(idx)
    # 재무제표 존재 = 자산총계 또는 자본총계가 있음.
    # (DataGuide는 재무제표가 없는 기간에도 매출원가를 0으로 채워 두는 경우가 있어 CORE 전체로 판단하면 안 됨)
    has_c = c["TA"].notna() | c["TE"].notna()
    has_s = s["TA"].notna() | s["TE"].notna()
    only_c = (~has_c & c[CORE].notna().any(axis=1)).sum()
    only_s = (~has_s & s[CORE].notna().any(axis=1)).sum()
    say(f"   자산·자본 없이 손익 항목만 있는 행(대부분 매출원가 0) 연결 {int(only_c):,} / 별도 {int(only_s):,} -> 재무제표 없음으로 처리")
    vars_ = list(FS_MAP.values())
    sel = pd.DataFrame(index=idx)
    for v in vars_:
        sel[v] = np.where(has_c, c[v], s[v])
    sel["FS_TYPE"] = np.where(has_c, "연결", np.where(has_s, "별도", ""))
    fym = c["FYM"].where(c["FYM"].notna(), s["FYM"])
    fym = fym.where(fym.notna(), c["FYM_CUR"].where(c["FYM_CUR"].notna(), s["FYM_CUR"]))
    sel["FYM"] = fym
    sel["NAME"] = c["NAME"].where(c["NAME"].notna(), s["NAME"])
    sel = sel.reset_index()
    sel = sel[sel.FYM.notna()].copy()
    sel["FYM"] = sel.FYM.astype(int)
    sel["FISCAL_END"] = [fiscal_end(y, m) for y, m in zip(sel.FY, sel.FYM)]

    # ---- 회계기간 길이 (직전 회계기간 결산일과의 개월 차이)
    sel = sel.sort_values(["CODE", "FY"])
    e = sel.FISCAL_END.dt.year * 12 + sel.FISCAL_END.dt.month
    gap = e - e.groupby(sel.CODE).shift(1)
    nxt_m = sel.groupby("CODE").FYM.shift(-1)
    first = gap.isna()
    sel["PERIOD_MONTHS"] = gap
    sel["PERIOD_STATUS"] = np.select(
        [~first & (gap == 12), ~first & (gap != 12), first & (sel.FYM == nxt_m)],
        ["12개월", "비정규", "12개월(추정)"], default="미확인")

    # ---- 회계기준 (IFRS 도입 재무년월 기준)
    fe_p = sel.FISCAL_END.dt.to_period("M")
    ad = sel.CODE.map(adopt)
    sel["ACC_STD"] = np.where(ad.notna() & (fe_p >= ad), "K-IFRS",
                              np.where(ad.notna(), "K-GAAP",
                                       np.where(sel.FISCAL_END < pd.Timestamp("2011-01-01"), "K-GAAP", "미확인")))

    sel = sel.merge(uni[["코드", "FIN", "KSIC", "LIST_DT", "DELIST_DT"]].rename(columns={"코드": "CODE"}),
                    on="CODE", how="left")
    sel["HAS_DATA"] = sel.FS_TYPE.ne("")
    sel["IN_LISTING"] = (sel.FISCAL_END >= sel.LIST_DT) & (sel.DELIST_DT.isna() | (sel.FISCAL_END <= sel.DELIST_DT))
    sel["SAMPLE"] = (sel.HAS_DATA & ~sel.FIN & (sel.FISCAL_END <= FS_CUTOFF) & sel.IN_LISTING
                     & sel.PERIOD_STATUS.isin(["12개월", "12개월(추정)"]))

    d = sel[sel.HAS_DATA]
    say(f"[재무 선택] 자료가 있는 기업-회계연도 {len(d):,} (연결 {int((d.FS_TYPE == '연결').sum()):,}, "
        f"별도 {int((d.FS_TYPE == '별도').sum()):,})")
    say(f"   금융업 {int(d.FIN.sum()):,} / 결산일>2024-12-31 {int((d.FISCAL_END > FS_CUTOFF).sum()):,} / "
        f"상장기간 밖 {int((~d.IN_LISTING).sum()):,} / 비정규 {int((d.PERIOD_STATUS == '비정규').sum()):,} / "
        f"기간 미확인 {int((d.PERIOD_STATUS == '미확인').sum()):,}")
    say(f"   -> 기초통계 표본 {int(sel.SAMPLE.sum()):,} 기업-회계연도 "
        f"(K-GAAP {int((sel.SAMPLE & (sel.ACC_STD == 'K-GAAP')).sum()):,}, "
        f"K-IFRS {int((sel.SAMPLE & (sel.ACC_STD == 'K-IFRS')).sum()):,}, "
        f"미확인 {int((sel.SAMPLE & (sel.ACC_STD == '미확인')).sum()):,})")
    info = {"cons_types": ctyp, "sep_types": styp, "upd": sorted(set(cupd) | set(supd)),
            "first_fy_cons": int(cons.loc[cons.TA.notna() | cons.TE.notna(), "FY"].min()),
            "first_fy_sep": int(sep.loc[sep.TA.notna() | sep.TE.notna(), "FY"].min()),
            "cogs_only": (int(only_c), int(only_s))}
    smp = sel[sel.SAMPLE]
    info["neg"] = {v: int((smp[v] < 0).sum()) for v in ("SALES", "COGS", "SGA", "INT")}
    return sel, info


# =====================================================================
# 5. 통계 도구
# =====================================================================
def describe(x):
    x = pd.Series(x, dtype="float64").dropna().values
    if len(x) == 0:
        return [0] + [None] * 7
    q = np.quantile(x, [0.01, 0.5, 0.99])  # 선형보간(Excel PERCENTILE.INC와 동일)
    sd = float(np.std(x, ddof=1)) if len(x) > 1 else None
    return [int(len(x)), float(x.mean()), sd, float(x.min()), float(q[0]), float(q[1]), float(q[2]), float(x.max())]


def yr_range(years):
    years = pd.Series(years).dropna()
    return (int(years.min()), int(years.max())) if len(years) else (None, None)


# =====================================================================
# 6. 문제별 계산
# =====================================================================
def issue_cause(row):
    """극단 수익률의 가능한 원인(자동 1차 판단). 최종 판단은 DART·KRX 공시로 확인."""
    if row.delist_month:
        return "상장폐지월 수익률(정리매매 반영 가능)"
    if row.first_month:
        return "상장 첫 달 부분월 수익률"
    if pd.notna(row.ME_prev) and row.ME_prev > 0 and pd.notna(row.ME) and row.ME > 0:
        ratio = row.ME / row.ME_prev
        implied = 1 + row.RET / 100
        if implied > 0 and abs(np.log(ratio / implied)) < 0.2:
            return ("같은 달 ME도 같은 비율로 변해 실제 가격 급변으로 보임. "
                    "단, 거래정지 후 재개·감자 후 기준가 재산정이면 월중 가격제한폭을 넘을 수 있음")
        return ("RET와 ME 변화가 불일치 -> 주식수 변화(감자·병합·증자·분할) 등 기업행위로 "
                "수정주가 조정계수가 적용됐을 가능성")
    return "직전 월 ME 없음 -> 거래재개·상장 직후 여부 확인 필요"


def compute(uni, p, idx, ann, ann_info):
    R = {}
    nf = p[~p.FIN]                       # 분석표본: 비금융 보통주, 상장월
    R["nf"] = nf
    b = nf[nf.RET.notna() & nf.RET_PRICE.notna()]
    dd = b.RET - b.RET_PRICE
    mo = b.ym.dt.month
    bm = nf[nf.ME.notna() & nf.ME_ALT.notna()]
    same_m = np.isclose(bm.ME, bm.ME_ALT, rtol=1e-6)
    R["mcc"] = dict(n=len(bm), same=float(same_m.mean()),
                    lower=float((bm.ME[~same_m] < bm.ME_ALT[~same_m]).mean()) if (~same_m).any() else 0.0,
                    med_ratio=float((bm.ME / bm.ME_ALT)[~same_m].median()) if (~same_m).any() else 1.0,
                    only_me=int((nf.ME.notna() & nf.ME_ALT.isna()).sum()),
                    only_me_pre90=int((nf.ME.notna() & nf.ME_ALT.isna() & (nf.ym < pd.Period("1990-01", "M"))).sum()),
                    only_alt=int((nf.ME.isna() & nf.ME_ALT.notna()).sum()))
    R["trc"] = dict(n=len(b), same=float((dd.abs() < 0.005).mean()), diff=float(dd.mean()),
                    dec=float(dd[mo == 12].mean()), jan=float(dd[mo == 1].mean()),
                    m_tr=float(b.RET.mean()), m_pr=float(b.RET_PRICE.mean()),
                    only_tr=int((nf.RET.notna() & nf.RET_PRICE.isna()).sum()),
                    only_pr=int((nf.RET.isna() & nf.RET_PRICE.notna()).sum()))

    # ---------------- Q1 · Q2A (월별)
    ret = nf.loc[nf.RET.notna()]
    me = nf.loc[nf.ME.notna()]
    R["q1_ret"] = (len(ret),) + yr_range(ret.year)
    R["q1_me"] = (len(me),) + yr_range(me.year)
    R["q2_ret"] = describe(ret.RET)
    R["q2_me"] = describe(me.ME_EOK)

    def ix(k):
        return idx[k][0]
    for k in ["KOSPI", "KOSPI_RET", "KOSPI_MCAP", "KOSDAQ", "KOSDAQ_RET", "KOSDAQ_MCAP",
              "KOSPI_TR", "KOSPI_TR_RET", "KOSDAQ_TR", "KOSDAQ_TR_RET"]:
        s = ix(k)
        R["q1_" + k] = (len(s),) + yr_range(s.index.year if len(s) else [])
    R["q2_KOSPI_RET"] = describe(ix("KOSPI_RET"))
    R["q2_KOSDAQ_RET"] = describe(ix("KOSDAQ_RET"))
    R["q2_KOSPI_MCAP"] = describe(ix("KOSPI_MCAP") / JO)
    R["q2_KOSDAQ_MCAP"] = describe(ix("KOSDAQ_MCAP") / JO)
    kr, qr = ix("KOSPI_RET"), ix("KOSDAQ_RET")
    common = kr.index.intersection(qr.index)
    R["common"] = (str(common.min()), str(common.max()), float(kr[common].mean()), float(kr[common].std(ddof=1)),
                   float(qr[common].mean()), float(qr[common].std(ddof=1)), len(common))
    # 두 시장 결합 시작월: KOSDAQ 당월 수익률과 전월 말 시장 시가총액이 모두 있는 첫 달
    qm = ix("KOSDAQ_MCAP")
    ok = [m for m in qr.index if (m - 1) in qm.index]
    R["combine_start"] = str(min(ok)) if ok else None
    qm2 = idx["KOSDAQ_MCAP_COMMON"][0]
    ok2 = [m for m in qr.index if (m - 1) in qm2.index]
    R["combine_start_common"] = str(min(ok2)) if ok2 else None

    # ---------------- Q2B (연간)
    a = ann[ann.SAMPLE]
    R["ann"] = a
    for v in CORE:
        x = a.loc[a[v].notna()]
        R["q1_" + v] = (len(x),) + yr_range(x.FY)
        R["q2_" + v] = describe(x[v] / EOK)

    # ---------------- Q3 커버리지
    rows = []
    for y in Q3_YEARS:
        s = p[p.year == y]
        sn = s[~s.FIN]
        v = sn[sn.valid]
        rows.append(dict(
            Year=y,
            KOSPI=int(v.loc[v.MARKET == "KS", "코드"].nunique()),
            KOSDAQ=int(v.loc[v.MARKET == "KQ", "코드"].nunique()) if y >= 1996 else None,
            RET=int(sn.RET.notna().sum()), ME=int(sn.ME.notna().sum()), VALID=int(sn.valid.sum()),
            PRE=int(s.loc[s.valid, "코드"].nunique()), POST=int(v["코드"].nunique())))
    R["q3"] = pd.DataFrame(rows)

    # ---------------- Q4 결측 · 이상치 (Outer Join 행 기준)
    R["q4"] = {
        "RET < -100%": int((nf.RET < -100).sum()),
        "RET = -100%": int((nf.RET == -100).sum()),
        "RET > +100%": int((nf.RET > 100).sum()),
        "RET < -50%": int((nf.RET < -50).sum()),
        "ME <= 0": int((nf.ME <= 0).sum()),
        "Total Equity <= 0": int((a.TE <= 0).sum()),
        "Total Assets <= 0": int((a.TA <= 0).sum()),
        "RET present / ME missing": int((nf.RET.notna() & nf.ME.isna()).sum()),
        "RET missing / ME present": int((nf.RET.isna() & nf.ME.notna()).sum()),
        "Both RET & ME present": int((nf.RET.notna() & nf.ME.notna()).sum()),
        "Valid RET–ME Obs": int(nf.valid.sum()),
        "_both_missing": int((nf.RET.isna() & nf.ME.isna()).sum()),
    }

    # ---------------- 이상치 사례 · 기타 점검
    s = nf.sort_values(["코드", "ym"]).copy()
    s["ME_prev"] = s.groupby("코드").ME.shift(1)
    cand = []
    lo = s.loc[s.RET.idxmin()]
    hi = s.loc[s.RET.idxmax()]
    cand += [("RET < -50%", lo), ("RET > +100%", hi)]
    if (s.ME <= 0).any():
        cand.append(("ME <= 0", s[s.ME <= 0].iloc[0]))
    hi2 = s[(s.RET > 100) & (s.코드 != hi.코드)].nlargest(1, "RET")
    if len(hi2):
        cand.append(("RET > +100%", hi2.iloc[0]))
    R["cases"] = cand
    z = (s.RET == 0).astype(int)
    grp = (z != z.groupby(s.코드).shift()).cumsum()
    run = z.groupby([s.코드, grp]).transform("sum") * z
    R["zero_streak"] = (int((run >= 6).sum()), int(s.loc[run >= 6, "코드"].nunique()))
    R["me_zero_first"] = int(((s.ME <= 0) & s.first_month).sum())

    # ---------------- Q5 사례
    pm = s.groupby("코드").MARKET.shift(1)
    moves = s[(pm == "KQ") & (s.MARKET == "KS")]
    R["n_moves_kq_ks"] = int(moves["코드"].nunique())
    R["n_moves_ks_kq"] = int(s[(pm == "KS") & (s.MARKET == "KQ")]["코드"].nunique())
    mv = moves[moves["코드"] == "A068270"]
    mv = mv.iloc[0] if len(mv) else moves.iloc[-1]
    R["move_ex"] = (mv["코드"], mv["코드명"], str(mv.ym - 1), str(mv.ym))
    # 상장폐지 사례: 한진해운(있으면) - 마지막 유효 RET와 상장폐지월 RET 결측 여부
    dcode = "A117930" if (s["코드"] == "A117930").any() else \
        s[s.delist_month].sort_values("ME_prev").iloc[-1]["코드"]
    f = s[s["코드"] == dcode]
    last = f[f.RET.notna()].iloc[-1]
    dm = f[f.delist_month]
    dm_ret = None if (len(dm) == 0 or pd.isna(dm.iloc[0].RET)) else float(dm.iloc[0].RET)
    R["delist_ex"] = (dcode, last["코드명"], uni.set_index("코드").DELIST_DT[dcode], str(last.ym), float(last.RET),
                      str(dm.iloc[0].ym) if len(dm) else "-", dm_ret)
    ro = nf.RET.notna() & nf.ME.isna()
    R["ret_only_first"] = int((ro & nf.first_month).sum())
    R["me_only_first"] = int((nf.RET.isna() & nf.ME.notna() & nf.first_month).sum())
    R["ret_only_delist"] = int((ro & nf.delist_month).sum())
    R["ret_only_pre1990"] = int((nf.RET.notna() & nf.ME.isna() & (nf.ym < pd.Period("1990-01", "M"))).sum())
    return R


# =====================================================================
# 7. 템플릿 채우기
# =====================================================================
def fmt_num(ws, ref, v, fmt="0.00"):
    ws[ref] = v
    if v is not None and not isinstance(v, str):
        ws[ref].number_format = fmt


def put_stats(ws, row, st):
    fmt_num(ws, f"B{row}", st[0], "#,##0")
    for col, v in zip("CDEFGHI", st[1:]):
        fmt_num(ws, f"{col}{row}", v, "#,##0.00")


def fill(R, uni, p, idx, idx_upd, idx_path, ann, ann_info, items, mmeta, uni_upd):
    tpl = need(os.path.join(HERE, "FDA_ff6_data_check.xlsx"))
    wb = openpyxl.load_workbook(tpl)
    wrap = openpyxl.styles.Alignment(wrap_text=True, vertical="top")

    # ---------------- Q1
    ws = wb["Q1_Observations"]
    q1 = [(8, R["q1_ret"], f"{items['RET'][0]} = RET_TR(현금배당 포함); 01_universe 보통주·비금융·상장월"),
          (9, R["q1_me"], f"{items['ME'][0]} [{items['ME'][1]}]: 실제 상장주식수 기준 보통주 시가총액, 1980-01부터"),
          (10, R["q1_KOSPI"], "I.001 코스피 종가지수(포인트)"),
          (11, R["q1_KOSPI_RET"], "I.001 수익률(%), 가격지수"),
          (12, R["q1_KOSPI_MCAP"], "KRX시가총액(백만원) -> 조원"),
          (13, R["q1_KOSDAQ"], "I.201 코스닥 종가지수(1996-07=1,141.30, 기준지수 1000 소급계열)"),
          (14, R["q1_KOSDAQ_RET"], "I.201 수익률(%), 가격지수"),
          (15, R["q1_KOSDAQ_MCAP"], "KRX시가총액(백만원); 1997-01부터 제공"),
          (22, R["q1_KOSPI_TR"], "I.030 코스피 TR 종가지수"),
          (23, R["q1_KOSPI_TR_RET"], "I.030 수익률(%)"),
          (24, R["q1_KOSDAQ_TR"], "I.273 코스닥 TR 종가지수"),
          (25, R["q1_KOSDAQ_TR_RET"], "I.273 수익률(%)")]
    fs_note = "연결 우선·없으면 별도, 12개월 결산, 결산일≤2024-12-31, 상장기간 내"
    for r, v in zip(range(16, 22), CORE):
        q1.append((r, R["q1_" + v], fs_note))
    for r, (n, y0, y1), note in q1:
        fmt_num(ws, f"B{r}", n, "#,##0")
        ws[f"C{r}"], ws[f"D{r}"], ws[f"H{r}"] = y0, y1, note
        ws[f"C{r}"].number_format = ws[f"D{r}"].number_format = "0"

    # ---------------- Q2A
    ws = wb["Q2A_Monthly_Stats"]
    for r, k in [(8, "q2_ret"), (9, "q2_me"), (10, "q2_KOSPI_RET"), (11, "q2_KOSDAQ_RET"),
                 (12, "q2_KOSPI_MCAP"), (13, "q2_KOSDAQ_MCAP")]:
        put_stats(ws, r, R[k])
    tc = R["trc"]
    ws["L8"] = (f"{items['RET'][0]} = RET_TR. 참고: 배당 미포함 RET_PRICE 평균 {tc['m_pr']:.2f}% "
                f"(차이 {tc['diff']:.2f}%p, 12월 {tc['dec']:.2f}%p)")
    ws["L9"] = f"{items['ME'][0]} ÷100 (억원), 보통주"
    ws["L12"] = "KRX시가총액(백만원)÷1,000,000: 종합지수 구성종목(시장 전체) 합계, 금융업 포함"
    ws["L13"] = "KRX시가총액(백만원)÷1,000,000: 종합지수 구성종목 합계, 1997-01부터"
    c0, c1, km, ks, qm, qs, nc = R["common"]
    ws["A19"], ws["B19"] = c0, c1
    for col, v in zip("CDEF", (km, ks, qm, qs)):
        fmt_num(ws, f"{col}19", v)
    ws["H19"] = (f"공통 {nc}개월 기준 KOSDAQ 월평균 {qm:.2f}%, 표준편차 {qs:.2f}%로 KOSPI({km:.2f}%, {ks:.2f}%)보다 "
                 f"평균이 {'낮고' if qm < km else '높고'} 변동성은 {'크다' if qs > ks else '작다'}. "
                 f"1999–2000 IT 버블과 붕괴 구간이 KOSDAQ 변동성을 키운다. 가격지수 기준(배당 미포함).")
    ws["H19"].alignment = wrap

    # ---------------- Q2B
    ws = wb["Q2B_Annual_Stats"]
    for r, v in zip(range(8, 14), CORE):
        put_stats(ws, r, R["q2_" + v])

    # ---------------- Q3
    ws = wb["Q3_Coverage"]
    for i, row in R["q3"].iterrows():
        r = 8 + i
        assert ws[f"A{r}"].value == row.Year
        fmt_num(ws, f"B{r}", row.KOSPI, "#,##0")
        if row.Year >= 1996:
            fmt_num(ws, f"C{r}", row.KOSDAQ, "#,##0")
        for col, k in zip("DEFGH", ["RET", "ME", "VALID", "PRE", "POST"]):
            fmt_num(ws, f"{col}{r}", int(row[k]), "#,##0")
    q3 = R["q3"].set_index("Year")
    g = lambda y, k: int(q3.loc[y, k])
    ws["A20"] = (f"KOSDAQ 개설(1996-07) 전에는 KOSPI만 존재한다(1980년 {g(1980, 'KOSPI')}종목, 1995년 {g(1995, 'KOSPI')}종목). "
                 f"1996년 KOSDAQ {g(1996, 'KOSDAQ')}종목이 더해져 "
                 f"비금융 종목 수가 1995년 {g(1995, 'POST')} -> 1997년 {g(1997, 'POST')}으로 늘었고, "
                 f"2025년에는 KOSDAQ({g(2025, 'KOSDAQ')})이 KOSPI({g(2025, 'KOSPI')})보다 많다.")
    ws["A20"].alignment = wrap
    ws.merge_cells("A20:J21")
    ws.row_dimensions[20].height = ws.row_dimensions[21].height = 24

    # ---------------- Q4
    ws = wb["Q4_Missing_Outliers"]
    order = ["RET < -100%", "RET = -100%", "RET > +100%", "RET < -50%", "ME <= 0", "Total Equity <= 0",
             "Total Assets <= 0", "RET present / ME missing", "RET missing / ME present",
             "Both RET & ME present", "Valid RET–ME Obs"]
    for r, k in zip(range(8, 19), order):
        fmt_num(ws, f"B{r}", R["q4"][k], "#,##0")
    if R["q4"]["ME <= 0"]:
        ws["F12"] = f"{ws['F12'].value}; {R['me_zero_first']}건이 상장 첫 달(첫 거래 전 월말)"
    if R["q4"]["RET present / ME missing"]:
        ws["F15"] = f"{ws['F15'].value}; 그중 상장 첫 달 {R['ret_only_first']:,}건, 상장폐지월 {R['ret_only_delist']:,}건"
    mo_only = R["q4"]["RET missing / ME present"]
    if mo_only:
        ws["F16"] = f"{ws['F16'].value}; 그중 상장 첫 달 {R['me_only_first']:,}건(첫 거래 전 월말 등)"

    # ---------------- Issues_Log
    ws = wb["Issues_Log"]
    r = 8
    for rule, c in R["cases"]:
        ev = (f"같은 달 ME {c.ME_prev:,.2f} -> {c.ME:,.2f} 백만원" if pd.notna(c.ME_prev) else f"ME {c.ME}")
        ev += f"; 첫 달={bool(c.first_month)}, 상폐월={bool(c.delist_month)}; DataGuide 월별 원자료, DART 공시로 최종 확인 필요"
        cause = issue_cause(c) if rule != "ME <= 0" else "상장 첫 달 월말에 아직 첫 거래가 없어 시가총액 0으로 표시"
        vals = ["Stock monthly", c["코드"], str(c.ym), "RET" if rule != "ME <= 0" else "ME",
                float(c.RET) if rule != "ME <= 0" else float(c.ME), "Outlier", rule,
                f"{c['코드명']}: {cause}", ev,
                "원본 보존, 원인 미확인" if rule != "ME <= 0" else "원본 보존, 유효 RET–ME에서 제외(ME≤0 규칙)"]
        for col, v in zip("BCDEFGHIJK", vals):
            ws[f"{col}{r}"] = v
        r += 1
    zr, zs = R["zero_streak"]
    q4 = R["q4"]
    extra = [
        ["Stock monthly", "다수", "1980-01~2025-12", "ME vs ME_ALT", None, "Definition", "시가총액 항목 선택",
         f"ME_ALT {items['ME_ALT'][0]}[{items['ME_ALT'][1]}]는 KOSPI 1980–1989 미제공 -> "
         f"ME를 {items['ME'][0]}[{items['ME'][1]}](실제 상장주식수 기준, 권리락 주식수 제외)로 전 기간 직접 다운로드",
         f"DataGuide 6 아이템 검색 > 아이템 설명 보기(2026-11-09 확인); 겹치는 {R['mcc']['n']:,} 종목-월 중 {R['mcc']['same'] * 100:.1f}% 동일, 다른 값은 "
         f"{R['mcc']['lower'] * 100:.0f}%가 ME<ME_ALT(중앙 비율 {R['mcc']['med_ratio']:.3f}, 상장예정주식수 차이). ME만 있는 {R['mcc']['only_me']:,}건 중 "
         f"{R['mcc']['only_me_pre90']:,}건이 1980–1989",
         "두 계열 모두 원본 보존, 단일 정의(ME) 사용·이어붙이지 않음"],
        ["Stock monthly", f"{zs}종목", "전 기간", "RET", 0, "Missing", "6개월 이상 연속 RET=0%",
         "거래정지·비거래 가능성", f"{zr:,} 종목-월; 거래정지·거래량 자료 미수집으로 확인 불가", "원본 보존, 원인 미확인"],
        ["Stock monthly", "2,619종목", "전 기간", "Universe", None, "Scope", "보통주 universe 밖 코드",
         "월별 파일에 ETF·ETN·리츠·뮤추얼펀드 포함", "01_universe.xlsx(4,078 보통주)와 종목코드 대조",
         "분석표본 제외(비보통주)"],
        ["Stock monthly", "17종목", "전 기간", "RET·ME", None, "Duplicate", "KOSPI·KOSDAQ 파일 동시 수록",
         "이전상장 기업이 두 파일에 같은 값으로 수록", "종목×월 값 불일치 0건", "중복 1행만 유지"],
        ["Index monthly", "I.201", "1996-07~1996-12", "KOSDAQ_MCAP", None, "Missing", "KRX시가총액 결측",
         "KRX시가총액이 1997-01부터 제공", f"두 시장 결합 시작월 {R['combine_start']} "
         f"(보통주시가총액 사용 시 {R['combine_start_common']})", "원본 보존, KOSPI-only 기간 표시"],
        ["Annual FS", "다수", "FY1981–2024", "회계기간", None, "Irregular", "직전 결산일과 12개월 차이 아님",
         "결산월 변경(예: 삼양홀딩스 2002 6월->12월, 메리츠화재 2013 3월->12월)",
         f"비정규 {int((ann.HAS_DATA & (ann.PERIOD_STATUS == '비정규')).sum())}건", "원본 보존, 기초통계 본표 제외"],
        ["Annual FS", "다수", "FY1981–2024", "전체", None, "Scope", "결산일 < 최초상장일",
         "상장 이전 회계자료", f"{int((ann.HAS_DATA & ~ann.IN_LISTING).sum()):,}건(상장폐지 이후 포함)",
         "원본 보존, 기초통계 본표 제외"],
        ["Annual FS", "다수", "FY1981–2025", "COGS", 0, "Placeholder", "자산·자본 없이 매출원가만 있음",
         "DataGuide가 재무제표가 없는 기간에 매출원가를 0으로 채움",
         f"연결 {ann_info['cogs_only'][0]:,}행 / 별도 {ann_info['cogs_only'][1]:,}행",
         "원본 보존, 연결/별도 선택 시 '재무제표 없음'으로 처리"],
        ["Annual FS", "다수", "FY1981–2024", "SG&A·INT·SALES·COGS", None, "Outlier", "비용·매출 항목 < 0",
         "환입·조정 계정 등으로 음수 공시 가능, 또는 원자료 오류",
         ", ".join(f"{k}<0 {v}건" for k, v in ann_info["neg"].items()) + " (기초통계 표본)",
         "원본 보존, 원인 미확인"],
        ["Stock monthly", "전체", "1980-01~2025-12", "RET vs RET_PRICE", None, "Definition", "배당 포함 여부",
         "RET=수정주가수익률(현금배당포함) S410007900, RET_PRICE=수정주가수익률 S41000170F(수정계수=자본금 변동만 반영)",
         f"DataGuide 6 아이템 검색 > 아이템 설명 보기(2026-11-09 확인); 두 계열 Obs 동일(한쪽만 있음 {R['trc']['only_tr'] + R['trc']['only_pr']}건), "
         f"{R['trc']['same'] * 100:.1f}% 동일, 차이는 12월(+{R['trc']['dec']:.2f}%p)·1월(+{R['trc']['jan']:.2f}%p) 집중",
         "원본 보존, 둘 다 보관(RET=RET_TR 사용)"],
        ["Master", "전체", "-", "KSIC", None, "Definition", "업종 시점",
         "KSIC 대분류가 다운로드 시점(Current) 값 -> 과거 업종 변경 미반영", "01_universe 특정시점 항목",
         f"원본 보존, KSIC 없음 {int(uni.KSIC.isna().sum())}종목은 비금융으로 처리"],
    ]
    for vals in extra:
        for col, v in zip("BCDEFGHIJK", vals):
            ws[f"{col}{r}"] = v
        r += 1

    # ---------------- Q5
    ws = wb["Q5_Definitions"]
    mc, mn, m0, m1 = R["move_ex"]
    dc, dn, ddt, dym, dret, dmym, dmret = R["delist_ex"]
    dm_txt = "결측(0%·-100%로 채우지 않음)" if dmret is None else f"{dmret:.2f}%"
    fy_c, fy_s = ann_info["first_fy_cons"], ann_info["first_fy_sep"]
    rf_upd = ""
    q5 = {
        8: ("DataGuide 월별 항목 '수정주가수익률(현금배당포함)(%)'을 01_universe 종목별로 직접 다운로드(달력기준·월간, 1980-01~2025-12)해 RET로 사용. "
            "일별 합산·배당 직접 가산 없음. 비교용으로 배당 미포함 '수정주가수익률(%)'(S41000170F)도 받아 RET_PRICE로 보관.",
            "DataGuide 6 아이템 검색 > 기업 > 주식 > 가격,수익률 / 엑셀 머리글 아이템코드", f"{items['RET'][0]} ({items['RET'][1]})", "%", "1980-01~2025-12", "01_universe 보통주만"),
        9: ("현금배당 포함(RET_TR). DataGuide 정의: '현금배당을 반영한 1일 수정주가(평가가격 이용) 수익률. 배당락일에 예상(전년동기) DPS를 반영한 후 "
            "정기주총(중간배당은 배당결정공시) 익일에 최종 DPS와의 수정분을 반영해 보정'. 반면 수정주가수익률(S41000170F)은 '1일 수정주가 수익률'이고 "
            "수정계수가 자본금 변동(액면분할·유무상증자)만 반영해 배당 미포함(RET_PRICE).",
            "DataGuide 6 아이템 검색 > 아이템 설명 보기(2026-11-09 확인)", f"{items['RET'][0]} ({items['RET'][1]})", "%", "-",
            f"두 계열 {R['trc']['same'] * 100:.1f}% 동일, 평균 차이 {R['trc']['diff']:.2f}%p/월(12월 {R['trc']['dec']:.2f}%p) -> 배당 반영 확인"),
        10: (f"ME = '{items['ME'][0]}'[{items['ME'][1]}] 월말 값을 직접 다운로드. DataGuide 정의: '실제 상장된 주식수만 반영된 시가총액(권리락 주식수 제외)'. "
             f"보통주 종목코드 단위(우선주는 별도 코드)이며 1980-01부터 제공. 비교용 ME_ALT '{items['ME_ALT'][0]}'[{items['ME_ALT'][1]}]는 "
             f"'종가×(상장주식수+상장예정주식수)'로 KOSPI는 1990-01부터만 있어 ME로 쓰지 않음. 백만원->억원(÷100).",
             "DataGuide 6 아이템 검색 > 아이템 설명 보기(2026-11-09 확인); dg_mcap_1980_2025.xlsx", f"{items['ME'][0]} ({items['ME'][1]})", "백만원(원본)/억원(표)",
             "KOSPI 1980-01~, KOSDAQ 1996-07~", f"겹치는 기간 {R['mcc']['same'] * 100:.1f}% 동일(차이=상장예정주식수)"),
        11: ("DataGuide 정의: KRX시가총액 = '지수 구성종목 시가총액의 합계(상장주식수 기준, 코스콤 제공)'. 즉 엄밀히는 지수 구성종목 기준이며, "
             "종합지수(코스피·코스닥)는 해당 시장 상장주식 전체를 구성종목으로 하므로 전체시장 대용으로 쓴다(금융업 포함). 상장주식수 기준이라 자기주식을 차감하지 않는다. "
             "보통주만 합한 '보통주시가총액'이 따로 있어 KRX시가총액은 우선주를 포함한 합계로 판단.",
             "DataGuide 6 아이템 검색 > 아이템 설명 보기(2026-11-09 확인)", "KRX시가총액(백만원) [I310001100]", "백만원/조원", "KOSPI 1980-01~, KOSDAQ 1997-01~",
             "월말 값; 보통주시가총액(I310000900)은 KOSPI 1990-01부터"),
        12: (f"코스피(I.001)·코스닥(I.201) '수익률(%)'(I31000150F, 정의: 기간별 종가지수 수익률) 월별 항목 사용. KOSPI 1980-02~2025-12, KOSDAQ 1996-08~2025-12. KOSDAQ 지수 수준은 기준 1000 소급 계열(1996-07=1,141.30).",
             "FDA_ff6_index_monthly_1980_2025.xlsx", "수익률(%) / 종가지수(포인트)", "%", "위와 같음", "가격지수"),
        13: ("코스피 TR(I.030)·코스닥 TR(I.273) 이용 가능. 지수 2011-01~2025-12, 수익률 2011-02~2025-12. 장기는 가격지수, TR은 공통기간 비교용으로만 쓰고 이어붙이지 않음.",
             "FDA_ff6_index_monthly_1980_2025.xlsx", "종가지수·수익률(%)", "포인트/%", "2011-01~2025-12", "MKT_IDX_TR_RF는 2011-02부터"),
        14: ("NYSE·AMEX·NASDAQ 적격 개별주식의 배당·기업행위 반영 월별 총수익률을 전월 말 시가총액으로 가중한 시장포트폴리오 수익률에서 1개월 T-bill(RF)을 차감. 금융업도 포함.",
             "과제 안내 2.1절, Ken French Data Library 설명", "-", "%", "-", ""),
        15: (f"실습은 KOSPI·KOSDAQ 공식 가격지수 수익률을 전월 말 KRX시가총액 비중으로 가중평균한 대용치. 구성종목·적격요건·배당 반영이 달라 원형과 같은 값이 아님. {R['combine_start']} 전은 KOSPI-only.",
             "과제 안내 2.2·2.4절", "-", "%", f"결합 {R['combine_start']}~", "KOSDAQ 시총 1997-01부터"),
        16: ("가격지수는 주가 변동만, TR지수는 현금배당 재투자까지 반영. TR이 FF 총수익률 개념에 더 가깝지만 2011년부터만 있어 장기 분석은 가격지수 대용치를 쓴다.",
             "과제 안내 2.3절", "-", "-", "-", ""),
        17: ("월 t 수익률이 실현되기 전에 알 수 있는 정보만 쓰기 위해서다. 당월 말 시총은 당월 수익률을 이미 반영해 오른 시장의 가중치를 키우는 미래정보 편의를 만든다.",
             "과제 안내 2.1절", "-", "-", "-", ""),
        18: ("시장요인은 금융업 포함(KRX 전체시장 시가총액·지수). SMB·HML·RMW·CMA·MOM 표본은 금융업(KSIC 대분류 K)을 제외한다(레버리지·회계구조가 달라 B/M·수익성 비교 불가).",
             "01_universe KSIC 대분류", "한국표준산업분류코드11차(대분류)", "-", "-", f"금융업 {int(uni.FIN.sum())}종목"),
        19: (f"연결(NFS-IFRS(C))과 별도(NFS-IFRS(S))를 각각 재무년월 형식으로 받음. IFRS 도입 전 연도에는 DataGuide가 K-GAAP 값을 같은 항목에 제공하므로 IFRS 도입 재무년월로 K-GAAP/K-IFRS를 구분. 실제 최초 제공연도: 별도 FY{fy_s}, 연결 FY{fy_c}. 같은 기업·회계연도는 연결 우선.",
             "FDA_ff6_fs_*.xlsx, FDA_ff6_ifrs_adoption_*.xlsx", "자산총계 등 11개 항목·결산월", "백만원", f"FY{fy_s}~FY2025(통계는 결산일≤2024-12-31)",
             "결산일 = 회계연도·결산월(12월 외 결산은 다음 해)"),
        20: (f"{dn}({dc}): 상장폐지일 {ddt:%Y-%m-%d}. 마지막 유효 월별 RET는 {dym} {dret:.2f}%, "
             f"상장폐지월({dmym}) RET는 {dm_txt}.",
             "01_universe 상장폐지일, FDA_ff6_monthly 수정주가수익률", "상장폐지일 / 수정주가수익률(%)", "%",
             f"{dym}~{dmym}", "정리매매 기간·최종 정산 반영 여부는 KRX 공시로 확인"),
        21: (f"{mn}({mc}): 월별 시장구분이 {m0} KQ(코스닥) -> {m1} KS(유가증권)로 바뀜. 종목코드가 같아 수익률 시계열이 이어진다.",
             "FDA_ff6_monthly 시장구분", "시장구분", "-", f"{m0}->{m1}",
             f"KQ->KS 이전 {R['n_moves_kq_ks']}종목, KS->KQ {R['n_moves_ks_kq']}종목; 정확한 이전상장일은 KRX 공시 확인"),
    }
    for r, vals in q5.items():
        for col, v in zip("CDEFGH", vals):
            ws[f"{col}{r}"] = v
            ws[f"{col}{r}"].alignment = wrap

    # ---------------- Data_Inventory
    ws = wb["Data_Inventory"]
    mfiles = "FDA_ff6_monthly_kospi_1980_2025.xlsx; FDA_ff6_monthly_kosdaq_1980_2025.xlsx"
    mupd = ", ".join(sorted({v[0] for k, v in mmeta.items() if k not in ("TR", "MC")}))
    nf = R["nf"]
    ret_rng = (nf.loc[nf.RET.notna(), "ym"].min(), nf.loc[nf.RET.notna(), "ym"].max())
    me_rng = (nf.loc[nf.ME.notna(), "ym"].min(), nf.loc[nf.ME.notna(), "ym"].max())
    ixn = os.path.basename(idx_path)
    fsf = "FDA_ff6_fs_cons_kospi/kosdaq.xlsx; FDA_ff6_fs_sep_kospi/kosdaq.xlsx"
    fs_upd = ", ".join(ann_info["upd"])
    a = R["ann"]

    def rng(k):
        s = idx[k][0]
        return (str(s.index.min()), str(s.index.max())) if len(s) else ("", "")

    def fyr(v):
        x = a.loc[a[v].notna(), "FY"]
        return (f"FY{x.min()}", f"FY{x.max()}") if len(x) else ("", "")

    inv = {
        8: (f"{items['RET'][0]} [{items['RET'][1]}]", "DataGuide 6 > 주식 > 가격,수익률 > 달력기준 월간", *map(str, ret_rng), "%", "1",
            "현금배당 포함 총수익률(RET=RET_TR); 배당락일 예상 DPS 반영 후 확정 DPS로 보정",
            (mmeta["TR"][1] if mmeta.get("TR") else mupd), (os.path.basename(mmeta["TR"][0]) if mmeta.get("TR") else mfiles),
            f"01_universe 보통주·상장월만 사용; 비교용 RET_PRICE = {items['RET_PRICE'][0]} [{items['RET_PRICE'][1]}] ({mfiles})"),
        9: (f"{items['ME'][0]} [{items['ME'][1]}]", "DataGuide 6 > 주식 > 주식수,시가총액 > 달력기준 월간", *map(str, me_rng), "백만원", "÷100 -> 억원",
            "실제 상장주식수 기준 시가총액(권리락 주식수 제외), 보통주 종목, 월말",
            (mmeta["MC"][1] if mmeta.get("MC") else mupd), (os.path.basename(mmeta["MC"][0]) if mmeta.get("MC") else mfiles),
            f"비교용 ME_ALT = {items['ME_ALT'][0]} [{items['ME_ALT'][1]}] ({mfiles}), KOSPI 1990-01부터"),
        10: (f"{items['MKT'][0]} [{items['MKT'][1]}]", "DataGuide 6 > 주식 > 달력기준 월간", "1980-01", "2025-12", "코드(KS/KQ/EX/K-OTC/KN)", "-",
             "월말 소속시장. 상폐월이 EX면 직전 월 시장", mupd, mfiles, "1996-07 이전 KQ 없음 확인"),
        11: ("한국표준산업분류코드11차(대분류)", "DataGuide 6 > 특정시점(Current)", "-", "-", "코드", "-",
             "K=금융 및 보험업", uni_upd, "01_universe.xlsx", "시점별 이력 미수집(현재 분류를 전 기간 적용)"),
        12: ("미수집", "-", "", "", "", "", "", "", "", f"권장 항목 미수집. 대신 6개월+ 연속 0% 수익률 {R['zero_streak'][0]:,} 종목-월 점검"),
        13: ("미수집", "-", "", "", "", "", "", "", "", "제공 시 항목, 미수집"),
        14: ("미수집", "-", "", "", "", "", "", "", "", "검산용, 미수집 -> ME 검산 미실시"),
        15: ("미수집", "-", "", "", "", "", "", "", "", "검산용, 미수집"),
        16: ("I.001 코스피 / 종가지수(포인트)", "DataGuide 6 > 지수 > 월간", *rng("KOSPI"), "포인트", "1", "가격지수", idx_upd, ixn, ""),
        17: ("I.001 코스피 / 수익률(%)", "DataGuide 6 > 지수 > 월간", *rng("KOSPI_RET"), "%", "1", "기간별 종가지수 수익률(가격지수, 배당 미포함)", idx_upd, ixn, "DataGuide 월별 항목 직접 사용"),
        18: ("I.001 코스피 / KRX시가총액(백만원)", "DataGuide 6 > 지수 > 월간", *rng("KOSPI_MCAP"), "백만원", "÷1,000,000 -> 조원", "지수 구성종목 시가총액 합계(상장주식수 기준, 자기주식 미차감), 금융업 포함, 월말", idx_upd, ixn, "보통주시가총액은 1990-01부터라 미사용"),
        19: ("I.201 코스닥 / 종가지수(포인트)", "DataGuide 6 > 지수 > 월간", *rng("KOSDAQ"), "포인트", "1", "가격지수(기준 1000 소급)", idx_upd, ixn, "1996-07=1,141.30"),
        20: ("I.201 코스닥 / 수익률(%)", "DataGuide 6 > 지수 > 월간", *rng("KOSDAQ_RET"), "%", "1", "가격지수 수익률(배당 미포함)", idx_upd, ixn, ""),
        21: ("I.201 코스닥 / KRX시가총액(백만원)", "DataGuide 6 > 지수 > 월간", *rng("KOSDAQ_MCAP"), "백만원", "÷1,000,000 -> 조원", "지수 구성종목 시가총액 합계(상장주식수 기준, 자기주식 미차감), 금융업 포함, 월말", idx_upd, ixn,
             f"1996-07~12 결측 -> 결합 시작 {R['combine_start']}"),
        22: ("I.030 코스피 TR / 종가지수(포인트)", "DataGuide 6 > 지수 > 월간", *rng("KOSPI_TR"), "포인트", "1", "총수익지수(배당 재투자)", idx_upd, ixn, "2011-01부터"),
        23: ("I.030 코스피 TR / 수익률(%)", "DataGuide 6 > 지수 > 월간", *rng("KOSPI_TR_RET"), "%", "1", "총수익지수 수익률", idx_upd, ixn, ""),
        24: ("I.273 코스닥 TR / 종가지수(포인트)", "DataGuide 6 > 지수 > 월간", *rng("KOSDAQ_TR"), "포인트", "1", "총수익지수(배당 재투자)", idx_upd, ixn, "2011-01부터"),
        25: ("I.273 코스닥 TR / 수익률(%)", "DataGuide 6 > 지수 > 월간", *rng("KOSDAQ_TR_RET"), "%", "1", "총수익지수 수익률", idx_upd, ixn, ""),
    }
    fs_items = {26: ("자산총계(백만원)", "TA"), 27: ("자본총계(백만원)", "TE"), 28: ("자본총계(지배)(백만원)", "PE"),
                29: ("비지배주주지분(백만원)", "NCI"), 30: ("우선주자본금(백만원)", "PREF"), 31: ("매출액(백만원)", "SALES"),
                32: ("매출원가(백만원)", "COGS"), 33: ("판매비와관리비(백만원)", "SGA"), 34: ("이자비용(백만원)", "INT"),
                35: ("영업이익(백만원)", "OP"), 36: ("당기순이익(백만원)", "NI")}
    for r, (nm, v) in fs_items.items():
        inv[r] = (f"{nm} [NFS-IFRS(C)/(S)]", "DataGuide 6 > 회계기준 > 결산, 재무년월 형식", *fyr(v), "백만원", "÷100 -> 억원",
                  "연결 우선, 없으면 별도. IFRS 도입 전은 K-GAAP 값", fs_upd, fsf, "")
    inv[37] = ("결산월(회계기간별) + 회계연도", "재무 파일 COM 항목", "", "", "월", "-", "결산일=FY 12월말, 12월 외 결산은 FY+1년 해당 월말",
               fs_upd, fsf, "결산일 자체 항목 미수집; 직전 결산일과의 간격으로 12개월 여부 판정")
    inv[38] = ("NFS-IFRS(C)=연결, NFS-IFRS(S)=별도", "파일 구분", "", "", "-", "-", "연결·별도 원자료 각각 보존", fs_upd, fsf, "")
    inv[39] = ("IFRS도입재무년월(실적)", "DataGuide 6 > 특정시점", "", "", "YYYYMM", "-", "결산월 ≥ 도입월 -> K-IFRS, 그 전 K-GAAP",
               "", "FDA_ff6_ifrs_adoption_kospi/kosdaq.xlsx", "")
    inv[40] = ("최초상장일, 상장폐지일", "DataGuide 6 > 특정시점", "", "", "YYYYMMDD", "-", "상장기간 필터", uni_upd, "01_universe.xlsx",
               f"상장폐지일 있음 {int(uni.DELIST_DT.notna().sum()):,}종목")
    inv[41] = ("증권종류 항목 미수집", "-", "", "", "", "", "", "", "01_universe.xlsx",
               "01_universe(보통주 종목 목록)로 ETF·ETN·리츠·펀드 제외; 종목코드 변경 이력 미수집")
    inv[42] = ("시장구분(월별 변화로 식별)", "DataGuide 6 > 주식 > 월간", "", "", "-", "-", "KQ->KS 월 변화", mupd, mfiles,
               f"KQ->KS {R['n_moves_kq_ks']}종목, KS->KQ {R['n_moves_ks_kq']}종목; 01_universe 시장이전일 열은 비어 있음")
    inv[43] = ("RF_monthly_simple / RF_monthly_effective (CD91_final_pct_pa)", "교수자 제공", "1980-01", "2026-05", "연율 %/월 소수", "-",
               "CD91 실측(1991-03~)+이전 구간 회귀 대용치", "", "risk_free_rate_monthly_final.xlsx", "재계산·대체 없음")
    for r, vals in inv.items():
        for col, v in zip("EFGHIJKLMN", vals):
            ws[f"{col}{r}"] = v

    os.makedirs(OUT, exist_ok=True)
    out = os.path.join(OUT, "FDA_ff6_data_check.xlsx")
    wb.save(out)
    return out


# =====================================================================
# 8. 실행
# =====================================================================
def main():
    os.makedirs(OUT, exist_ok=True)
    say(f"=== FDA FF6 Data Audit  ({datetime.now():%Y-%m-%d %H:%M}) ===")
    uni, uni_upd = load_universe()
    p, items, mmeta = load_monthly(uni)
    idx, idx_upd, idx_path = load_index()
    ann, ann_info = build_annual(uni)
    R = compute(uni, p, idx, ann, ann_info)

    # ---------------- 검산
    q4 = R["q4"]
    chk = [
        ("Q1 RET Obs = Q2A RET Obs", R["q1_ret"][0] == R["q2_ret"][0]),
        ("Q1 ME Obs = Q2A ME Obs", R["q1_me"][0] == R["q2_me"][0]),
        ("Q4 RET-only + Both = RET Obs", q4["RET present / ME missing"] + q4["Both RET & ME present"] == R["q1_ret"][0]),
        ("Q4 ME-only + Both = ME Obs", q4["RET missing / ME present"] + q4["Both RET & ME present"] == R["q1_me"][0]),
        ("Valid <= Both", q4["Valid RET–ME Obs"] <= q4["Both RET & ME present"]),
        ("RET<-100 ⊂ RET<-50", q4["RET < -100%"] <= q4["RET < -50%"]),
        ("1996-07 이전 KOSDAQ 관측 0", int(((p.MARKET == "KQ") & (p.ym < KOSDAQ_OPEN)).sum()) == 0),
        ("Q3 Pre ≥ Post", bool((R["q3"].PRE >= R["q3"].POST).all())),
    ]
    for name, ok in chk:
        say(f"[검산] {'PASS' if ok else 'FAIL'}  {name}")
    if not all(ok for _, ok in chk):
        say("!!! 검산 실패 항목이 있습니다. 위 로그를 확인하세요.")

    say("[Q1] RET Obs {:,} ({}–{}), ME Obs {:,} ({}–{})".format(*R["q1_ret"], *R["q1_me"]))
    say("[Q3]\n" + R["q3"].to_string(index=False))
    say("[Q4] " + ", ".join(f"{k} {v:,}" for k, v in q4.items()))
    say(f"     (참고) 상장월 중 RET·ME 모두 결측 {q4['_both_missing']:,} 종목-월")
    say(f"[MKT] 두 시장 결합 시작월(KRX시가총액 기준) {R['combine_start']}")

    out = fill(R, uni, p, idx, idx_upd, idx_path, ann, ann_info, items, mmeta, uni_upd)
    say(f"[출력] {out}")

    cols = ["코드", "코드명", "ym", "MARKET_NAME", "RET", "RET_PRICE", "ME", "ME_ALT", "ME_EOK", "valid", "FIN", "KSIC",
            "first_month", "delist_month"]
    p[cols].assign(ym=p.ym.astype(str)).to_csv(os.path.join(OUT, "panel_monthly.csv"), index=False, encoding="utf-8-sig")
    acols = ["CODE", "NAME", "FY", "FYM", "FISCAL_END", "PERIOD_MONTHS", "PERIOD_STATUS", "FS_TYPE", "ACC_STD",
             "FIN", "KSIC", "IN_LISTING", "SAMPLE"] + list(FS_MAP.values())
    ann.loc[ann.HAS_DATA, acols].to_csv(os.path.join(OUT, "annual_selected.csv"), index=False, encoding="utf-8-sig")
    say(f"[출력] panel_monthly.csv ({len(p):,}행), annual_selected.csv ({int(ann.HAS_DATA.sum()):,}행)")
    with open(os.path.join(OUT, "process_report.txt"), "w", encoding="utf-8") as f:
        f.write("\n".join(log) + "\n")
    say("[완료] output 폴더를 확인하세요.")


if __name__ == "__main__":
    main()
