# -*- coding: utf-8 -*-
"""
FDA 중간고사 처리 스크립트: DataGuide 원자료 -> 제출 CSV 3개

같은 폴더에 있는 파일을 읽는다.
  01_universe*.xlsx                 종목정보 (코드, KSIC 대분류)
  02_acct_consolidated*.xlsx        연결 TA·SALES·EQ (GAAP/IFRS 파일 여러 개 가능)
  03_acct_separate*.xlsx            별도 TA·SALES·EQ (GAAP/IFRS 파일 여러 개 가능)
  04_market_dec*.xlsx               12월 말 종가(원)·시장구분 (조각 여러 개 가능)

출력 (output 폴더):
  FDA_midterm_counts.csv, FDA_midterm_stats.csv, FDA_midterm_hist.csv,
  FDA_midterm_submission.zip, process_report.txt

실행: python fda_midterm.py   (pandas, numpy, openpyxl 필요)
"""
import glob
import math
import os
import re
import sys
import zipfile
from collections import defaultdict

import numpy as np
import pandas as pd
import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))
OUT = os.path.join(HERE, "output")

YEARS = list(range(1981, 2026))
VARS = ["TA", "SALES", "EQ"]
HIST_YEARS = [1990, 2000, 2010, 2025]
BINS = ["NONPOS", "LT0"] + [f"B{k}" for k in range(8)] + ["GE8"]
MARKETS_OK = {"KS", "KQ"}          # DataGuide 시장구분 코드: KS=유가증권(KOSPI), KQ=코스닥
# 같은 종목-연도에 IFRS 값과 GAAP 값이 둘 다 있을 때(2009–2012 겹침) 어느 쪽을 쓸지.
# 세 변수 중 하나라도 IFRS 값이 있으면 그 종목-연도는 IFRS 세트를 쓴다(D5처럼 섞지 않음).
PREFER_STD = "IFRS"

ITEM_MAP = [("자산총계", "TA"), ("총자산", "TA"),
            ("매출액", "SALES"), ("영업수익", "SALES"),
            ("자본총계", "EQ"), ("총자본", "EQ")]
UNIT_DIV = {"원": 1e6, "천원": 1e3, "백만원": 1.0, "십억원": 1e-3}

log = []


def say(*a):
    s = " ".join(str(x) for x in a)
    print(s)
    log.append(s)


# ---------------------------------------------------------------- 읽기 도구
def to_num(v):
    """숫자만 값으로 인정(D7). 빈칸·문자·오류값은 결측."""
    if v is None or isinstance(v, bool):
        return np.nan
    if isinstance(v, (int, float, np.integer, np.floating)):
        return float(v) if math.isfinite(float(v)) else np.nan
    if isinstance(v, str):
        s = v.strip().replace(",", "")
        if re.fullmatch(r"-?\d+(\.\d+)?([eE][-+]?\d+)?", s):
            return float(s)
    return np.nan


def read_dg_sheet(ws):
    """DataGuide 시트 한 장 -> (메타 텍스트, 머리글 행 이전 행, 머리글 행, 데이터 행들)."""
    rows = list(ws.iter_rows(values_only=True))
    hdr = None
    for i, r in enumerate(rows[:40]):
        if r and isinstance(r[0], str) and r[0].strip() in ("코드", "Symbol"):
            hdr = i
            break
    if hdr is None:
        return None
    meta = " ".join(str(c) for r in rows[:hdr] for c in r if c is not None)
    return meta, (rows[hdr - 1] if hdr > 0 else ()), rows[hdr], rows[hdr + 1:]


def files(pattern):
    fs = sorted(f for f in glob.glob(os.path.join(HERE, pattern))
                if not os.path.basename(f).startswith("~$"))
    return fs


def item_var(name):
    for key, var in ITEM_MAP:
        if key in str(name):
            return var
    return None


def unit_div(item_name, meta):
    m = re.search(r"\((원|천원|백만원|십억원)\)", str(item_name))
    if m:
        return UNIT_DIV[m.group(1)]
    for u in ("십억원", "백만원", "천원"):
        if u in meta:
            return UNIT_DIV[u]
    return None


# ---------------------------------------------------------------- 01 종목정보
def load_universe():
    fs = files("01_universe*.xlsx")
    if not fs:
        sys.exit("01_universe*.xlsx 가 없습니다.")
    wb = openpyxl.load_workbook(fs[0], read_only=True, data_only=True)
    parsed = read_dg_sheet(wb.worksheets[0])
    wb.close()
    _, _, hdr, data = parsed
    hdr = [str(h).strip() if h is not None else "" for h in hdr]
    df = pd.DataFrame([list(r) + [None] * (len(hdr) - len(r)) for r in data], columns=hdr)
    df = df[df["코드"].notna()].copy()
    df["코드"] = df["코드"].astype(str).str.strip()
    ksic_col = next((c for c in hdr if "산업분류코드" in c and "대분류" in c), None) \
        or next((c for c in hdr if "KSIC" in c.upper()), None)
    if ksic_col is None:
        sys.exit("01 파일에서 KSIC 대분류 코드 열을 찾지 못했습니다.")
    df["KSIC"] = df[ksic_col].astype(str).str.strip().str.upper().str[:1]
    say(f"[01] {os.path.basename(fs[0])}: 종목 {len(df):,}개 "
        f"(상장폐지일 있는 종목 {df['상장폐지일'].notna().sum() if '상장폐지일' in df else '?'}개)")
    nk = df["KSIC"].eq("K").sum()
    nnan = df[ksic_col].isna().sum()
    say(f"     KSIC=K(금융) {nk:,}개 제외, KSIC 없음 {nnan:,}개(제외하지 않음)")
    return df


# ---------------------------------------------------------------- 02·03 회계자료
def load_acct(pattern, basis):
    """-> dict[(sym, fy, std)] = {var: value}  (std = IFRS/GAAP)"""
    out = defaultdict(dict)
    conflicts = 0
    syms = set()
    for f in files(pattern):
        name = os.path.basename(f)
        wb = openpyxl.load_workbook(f, read_only=True, data_only=True)
        for ws in wb.worksheets:
            parsed = read_dg_sheet(ws)
            if parsed is None:
                continue
            meta, yrow, hdr, data = parsed
            hdr = [str(h).strip() if h is not None else "" for h in hdr]
            ci = {h: i for i, h in enumerate(hdr) if h}
            ycols = [(j, int(v)) for j, v in enumerate(yrow)
                     if isinstance(v, (int, float)) and 1900 < v < 2100]
            if not ycols:
                say(f"  ! {name}/{ws.title}: 연도 머리글을 못 찾아 건너뜀")
                continue
            nrow = 0
            for r in data:
                if not r or r[0] is None:
                    continue
                sym = str(r[0]).strip()
                var = item_var(r[ci["아이템명"]])
                if var is None:
                    continue
                typ = str(r[ci["유형"]]) if "유형" in ci else ""
                if "IFRS" in typ.upper() or "IFRS" in name.upper():
                    std = "IFRS"
                elif "GAAP" in name.upper() or typ.upper().startswith("FS"):
                    std = "GAAP"
                else:
                    std = "IFRS"
                div = unit_div(r[ci["아이템명"]], meta)
                if div is None:
                    sys.exit(f"{name}/{ws.title}: 단위를 알 수 없습니다 ({r[ci['아이템명']]}).")
                syms.add(sym)
                nrow += 1
                for j, fy in ycols:
                    if j >= len(r):
                        continue
                    x = to_num(r[j])
                    if np.isnan(x):
                        continue
                    x = x / div
                    cell = out[(sym, fy, std)]
                    if var in cell and abs(cell[var] - x) > 1e-6 * max(1, abs(x)):
                        conflicts += 1
                    cell.setdefault(var, x)
            say(f"[{basis}] {name}/{ws.title}: 행 {nrow:,}, 연도 {ycols[0][1]}–{ycols[-1][1]}")
        wb.close()
    if not syms:
        sys.exit(f"{pattern} 파일이 없거나 읽을 행이 없습니다.")
    if conflicts:
        say(f"  ! {basis}: 같은 종목-연도-변수에 서로 다른 값 {conflicts}건 (먼저 읽은 값 사용)")
    return out, syms


def pick_standard(acct):
    """종목-연도마다 IFRS 세트 또는 GAAP 세트 하나만 고른다."""
    res, n_both, n_diff = {}, 0, 0
    keys = {(s, y) for (s, y, _) in acct}
    other = "GAAP" if PREFER_STD == "IFRS" else "IFRS"
    for k in keys:
        a = acct.get((k[0], k[1], PREFER_STD), {})
        b = acct.get((k[0], k[1], other), {})
        if a and b:
            n_both += 1
            if set(a) != set(b):
                n_diff += 1
        res[k] = a if a else b
    return res, n_both, n_diff


# ---------------------------------------------------------------- 04 시장자료
def load_market():
    """-> obs: dict[year] = set(sym), syms"""
    price, mkt = {}, {}
    syms = set()
    for f in files("04_market_dec*.xlsx"):
        name = os.path.basename(f)
        wb = openpyxl.load_workbook(f, read_only=True, data_only=True)
        for ws in wb.worksheets:
            parsed = read_dg_sheet(ws)
            if parsed is None:
                continue
            meta, _, hdr, data = parsed
            dcols = [(j, h) for j, h in enumerate(hdr) if hasattr(h, "year")]
            if not dcols:
                say(f"  ! {name}/{ws.title}: 날짜 머리글이 없어 건너뜀")
                continue
            months = {h.month for _, h in dcols}
            if months != {12}:
                # 월간으로 받은 경우: 각 연도의 12월 열만 사용 (같은 해 여러 개면 마지막 날짜)
                say(f"  · {name}/{ws.title}: 월간 자료 -> 12월 열만 사용")
            last = {}
            for j, h in dcols:
                if h.month == 12 and (h.year not in last or h > last[h.year][1]):
                    last[h.year] = (j, h)
            ci = {str(h).strip(): i for i, h in enumerate(hdr) if isinstance(h, str)}
            n = 0
            for r in data:
                if not r or r[0] is None:
                    continue
                sym = str(r[0]).strip()
                item = str(r[ci["아이템명"]])
                syms.add(sym)
                n += 1
                for y, (j, _) in last.items():
                    v = r[j] if j < len(r) else None
                    if "종가" in item:
                        price[(sym, y)] = to_num(v)
                    elif "시장" in item:
                        mkt[(sym, y)] = str(v).strip().upper() if v is not None else None
            say(f"[04] {name}/{ws.title}: 행 {n:,}, 연도 {min(last)}–{max(last)}")
        wb.close()
    if not syms:
        sys.exit("04_market_dec*.xlsx 파일이 없습니다.")
    obs = defaultdict(set)
    for (sym, y), p in price.items():
        if p > 0 and mkt.get((sym, y)) in MARKETS_OK:
            obs[y].add(sym)
    codes = pd.Series([v for v in mkt.values() if v]).value_counts()
    say("     시장구분 코드 분포: " + ", ".join(f"{k} {v:,}" for k, v in codes.items()))
    return obs, syms, mkt


# ---------------------------------------------------------------- 계산
def fmt(x, integer=False):
    if x is None or (isinstance(x, float) and np.isnan(x)):
        return "NA"
    if integer:
        return str(int(x))
    return repr(float(x))


def hist_bin(x):
    if x <= 0:
        return "NONPOS"
    if x < 1:
        return "LT0"
    if x >= 1e8:
        return "GE8"
    for k in range(8):
        if 10 ** k <= x < 10 ** (k + 1):
            return f"B{k}"
    raise ValueError(x)


def main():
    os.makedirs(OUT, exist_ok=True)
    uni = load_universe()
    keep = set(uni.loc[~uni["KSIC"].eq("K"), "코드"])
    universe = set(uni["코드"])

    cons_raw, cons_syms = load_acct("02_acct_consolidated*.xlsx", "02 연결")
    sep_raw, sep_syms = load_acct("03_acct_separate*.xlsx", "03 별도")
    obs, mkt_syms, mkt = load_market()

    # ---- 종목 집합 점검
    for label, s in (("02 연결", cons_syms), ("03 별도", sep_syms), ("04 시장", mkt_syms)):
        miss = universe - s
        extra = s - universe
        say(f"[점검] {label}: 종목 {len(s):,}개 / 01에 있는데 빠진 종목 {len(miss):,}개 / 01에 없는 종목 {len(extra):,}개")
        if label == "04 시장" and miss:
            dl = uni[uni["코드"].isin(miss)]
            n_dl = dl["상장폐지일"].notna().sum() if "상장폐지일" in dl else 0
            say(f"  !!! 04에 빠진 종목 {len(miss):,}개 (그중 상장폐지 {n_dl:,}개). "
                f"N_DEC·N_LISTED·통계가 모두 틀립니다. 04를 마저 받으세요.")

    # ---- 회계기준 선택(IFRS/GAAP) 후 D5(연결/별도)
    cons, cb, cd = pick_standard(cons_raw)
    sep, sb, sd = pick_standard(sep_raw)
    say(f"[IFRS/GAAP] 같은 종목-연도에 둘 다 있는 경우: 연결 {cb:,}건(변수 구성 다름 {cd:,}), "
        f"별도 {sb:,}건(다름 {sd:,}) -> {PREFER_STD} 사용")
    final = {}
    n_cons = n_sep = 0
    for k in set(cons) | set(sep):
        c = cons.get(k, {})
        if c:
            final[k] = c
            n_cons += 1
        elif sep.get(k):
            final[k] = sep[k]
            n_sep += 1
    say(f"[D5] 종목-연도 {len(final):,}개: 연결 {n_cons:,} / 별도 {n_sep:,}")

    # ---- 변수별·연도별 값
    vals = defaultdict(dict)  # (fy, var) -> {sym: x}
    for (sym, fy), cell in final.items():
        if sym not in keep or fy not in YEARS:
            continue
        for var, x in cell.items():
            vals[(fy, var)][sym] = x

    counts, stats, hist = [], [], []
    for fy in YEARS:
        dec = obs.get(fy, set()) & keep
        for var in VARS:
            db = vals.get((fy, var), {})
            listed = {s: x for s, x in db.items() if s in dec}
            cov = len(listed) / len(dec) if dec else np.nan
            counts.append([fy, var, len(db), len(listed), len(dec), cov])
            x = np.array(sorted(listed.values()), dtype=float)
            n = len(x)
            if n == 0:
                stats.append([fy, var, 0] + [np.nan] * 7)
            else:
                q = np.quantile(x, [0.25, 0.5, 0.75], method="linear")
                sd = np.std(x, ddof=1) if n > 1 else np.nan
                stats.append([fy, var, n, x.mean(), sd, x.min(), q[0], q[1], q[2], x.max()])
            if fy in HIST_YEARS:
                c = dict.fromkeys(BINS, 0)
                for v in x:
                    c[hist_bin(v)] += 1
                assert sum(c.values()) == n
                for b in BINS:
                    hist.append([fy, var, b, c[b]])

    # ---- 템플릿 순서대로 쓰기
    def write(name, header, rows, keyn, ints):
        tpl = os.path.join(HERE, name)
        if os.path.exists(tpl):
            t = pd.read_csv(tpl, dtype=str, keep_default_na=False)
            order = [tuple(r) for r in t.iloc[:, :keyn].values]
            idx = {tuple(str(v) for v in r[:keyn]): r for r in rows}
            missing = [k for k in order if k not in idx]
            if missing:
                sys.exit(f"{name}: 템플릿 키 {len(missing)}개를 계산하지 못했습니다: {missing[:3]}")
            rows = [idx[k] for k in order]
        with open(os.path.join(OUT, name), "w", encoding="utf-8", newline="") as f:
            f.write(",".join(header) + "\n")
            for r in rows:
                cells = [str(r[i]) if i < keyn else fmt(r[i], integer=(i in ints))
                         for i in range(len(header))]
                f.write(",".join(cells) + "\n")
        say(f"[출력] {name}: {len(rows)}행")

    write("FDA_midterm_counts.csv",
          ["fiscal_year", "variable_code", "N_DB", "N_LISTED", "N_DEC", "COVERAGE"],
          counts, 2, {2, 3, 4})
    write("FDA_midterm_stats.csv",
          ["fiscal_year", "variable_code", "n", "mean", "std", "min", "p25", "median", "p75", "max"],
          stats, 2, {2})
    write("FDA_midterm_hist.csv", ["fiscal_year", "variable_code", "bin", "count"],
          hist, 3, {3})

    # ---- 검산
    cdf = pd.DataFrame(counts, columns=["fy", "var", "N_DB", "N_LISTED", "N_DEC", "COV"])
    say("[검산] N_DEC 일부: " + ", ".join(f"{y} {int(cdf[(cdf.fy == y)].N_DEC.iloc[0]):,}"
                                        for y in (1981, 1990, 1996, 2000, 2010, 2020, 2025)))
    kq_early = sum(1 for y in range(1981, 1996) for s in obs.get(y, ()) if mkt.get((s, y)) == "KQ")
    say(f"[검산] 1981–1995 시장관측 중 KOSDAQ(KQ) {kq_early}건 (0이어야 정상)")
    ta25 = final.get(("A005930", 2025), {}).get("TA")
    if ta25 is not None:
        say(f"[검산] 삼성전자 2025 TA = {ta25:,.0f} 백만원 (약 {ta25 / 1e6:,.0f}조원)")
    say("[검산] hist 합 = stats n: 확인됨 (assert)")

    with zipfile.ZipFile(os.path.join(OUT, "FDA_midterm_submission.zip"), "w",
                         zipfile.ZIP_DEFLATED) as z:
        for n in ("FDA_midterm_counts.csv", "FDA_midterm_stats.csv", "FDA_midterm_hist.csv"):
            z.write(os.path.join(OUT, n), n)
    with open(os.path.join(OUT, "process_report.txt"), "w", encoding="utf-8") as f:
        f.write("\n".join(log) + "\n")
    say(f"[완료] {OUT}")


if __name__ == "__main__":
    main()
