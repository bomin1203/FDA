# -*- coding: utf-8 -*-
"""
FDA 중간고사 원자료 조각 검사기

같은 폴더의 raw 폴더 안에 받은 DataGuide 엑셀 조각들을 읽어서
  - 파일이 있는지
  - 종목 수가 01_universe 와 같은지
  - 구간 연도가 빠짐없이 들어 있는지
  - 오류 셀(#N/A 등)이 없는지
  - 받아야 할 항목(총자산·매출액·자본총계 / 종가·시장구분)이 들어 있는지
를 확인하고 "다시 받을 것" 목록을 알려준다.

DataGuide 는 전혀 건드리지 않고, 저장된 파일만 읽는다.
실행: check_raw.bat 더블클릭  (또는  python check_raw.py)
"""
import os
import re
import sys
import datetime as dt

try:
    import openpyxl
except ImportError:
    print("openpyxl 이 없습니다. 명령 프롬프트에서  pip install openpyxl  후 다시 실행하세요.")
    sys.exit(1)

HERE = os.path.dirname(os.path.abspath(__file__))
RAW = os.path.join(HERE, "raw")

# ---- 받을 조각 목록 (구간을 바꾸면 여기만 고치면 됨) -----------------------
ACCT_CHUNKS = [(1981, 1999), (2000, 2012), (2013, 2025)]
MKT_CHUNKS = [(1981, 1995), (1996, 2010), (2011, 2025)]

ACCT_ITEMS = {"TA": ["자산총계", "총자산"],
              "SALES": ["매출액", "영업수익"],
              "EQ": ["자본총계", "총자본"]}
MKT_ITEMS = {"종가": ["종가"],
             "시장구분": ["시장구분", "거래소", "시장"]}

DATASETS = [
    # (접두어, 설명, 조각 구간, 필수 항목)
    ("02_acct_consolidated", "연결 TA·SALES·EQ", ACCT_CHUNKS, ACCT_ITEMS),
    ("03_acct_separate", "별도 TA·SALES·EQ", ACCT_CHUNKS, ACCT_ITEMS),
    ("04_market_dec", "12월 원종가·시장구분", MKT_CHUNKS, MKT_ITEMS),
]
UNIVERSE = "01_universe"
# ----------------------------------------------------------------------------

SYM_RE = re.compile(r"^A[0-9A-Z]{6}$")
YEAR_RE = re.compile(r"^\s*(?:FY\s*)?(19[89]\d|20[0-4]\d)(?:\b|[/.\-년]|$)")
ERR_RE = re.compile(r"^#(N/A|VALUE!|REF!|DIV/0!|NAME\?|NUM!|NULL!|SPILL!|CALC!)")
HEAD_ROWS = 25   # 위쪽 머리글을 찾을 범위
HEAD_COLS = 12   # 왼쪽 머리글(종목코드·항목명 등)을 찾을 범위


def year_of(v):
    if isinstance(v, (dt.datetime, dt.date)):
        return v.year if 1980 <= v.year <= 2049 else None
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        iv = int(v)
        return iv if v == iv and 1980 <= iv <= 2049 else None
    if isinstance(v, str):
        m = YEAR_RE.match(v)
        return int(m.group(1)) if m else None
    return None


def scan_workbook(path):
    """파일 전체를 한 번 훑어 종목코드·연도·오류·머리글 텍스트를 모은다."""
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    symbols, header_text = set(), []
    errors, cells = 0, 0
    years_row, years_col = {}, {}  # 행=종목 배열의 연도 / 행=날짜 배열의 연도
    sheets = []
    for ws in wb.worksheets:
        sheets.append(ws.title)
        header_text.append(ws.title)
        row_year_hits = {}   # 머리글 행 번호 -> 연도 집합
        col_year_hits = {}   # 왼쪽 열 번호 -> 연도 집합
        for r, row in enumerate(ws.iter_rows(values_only=True), start=1):
            for c, v in enumerate(row, start=1):
                if v is None:
                    continue
                cells += 1
                if isinstance(v, str):
                    s = v.strip()
                    if SYM_RE.match(s):
                        symbols.add(s)
                        continue
                    if ERR_RE.match(s):
                        errors += 1
                        continue
                    if r <= HEAD_ROWS or c <= HEAD_COLS:
                        header_text.append(s)
                y = None
                if r <= HEAD_ROWS or c <= 3:
                    y = year_of(v)
                if y is not None:
                    if r <= HEAD_ROWS:
                        row_year_hits.setdefault(r, set()).add(y)
                    if c <= 3:
                        col_year_hits.setdefault(c, set()).add(y)
        if row_year_hits:
            best = max(row_year_hits.values(), key=len)
            years_row[ws.title] = best
        if col_year_hits:
            best = max(col_year_hits.values(), key=len)
            years_col[ws.title] = best
    wb.close()
    # 시트마다 더 많이 잡힌 방향을 연도로 본다
    years = set()
    for name in sheets:
        a, b = years_row.get(name, set()), years_col.get(name, set())
        years |= a if len(a) >= len(b) else b
    return {"symbols": symbols, "years": years, "errors": errors,
            "cells": cells, "header": " | ".join(header_text), "sheets": sheets}


def safe_scan(path):
    """열려 있거나 깨진 파일은 None 대신 오류 표시를 돌려준다."""
    try:
        return scan_workbook(path)
    except Exception as e:
        return {"broken": f"파일을 못 읽음({type(e).__name__}) — 엑셀에서 닫았는지 확인, 아니면 저장 중 끊긴 것"}


def find_file(prefix, a=None, b=None):
    """raw 폴더에서 조각 파일을 찾는다. 구간 없이 통째로 받은 파일도 인정."""
    if not os.path.isdir(RAW):
        return None
    names = [n for n in os.listdir(RAW)
             if n.lower().endswith((".xlsx", ".xlsm")) and not n.startswith("~$")]
    if a is not None:
        pat = re.compile(re.escape(prefix) + r"[_\- ]*" + str(a) + r"\s*[-~_]\s*" + str(b), re.I)
        for n in names:
            if pat.search(n):
                return os.path.join(RAW, n)
        return None
    for n in names:
        stem = os.path.splitext(n)[0]
        if stem.lower() in (prefix.lower(), prefix.lower() + "_values", prefix.lower() + "_값"):
            return os.path.join(RAW, n)
    return None


def fmt_years(ys):
    if not ys:
        return "-"
    ys = sorted(ys)
    return str(ys[0]) if ys[0] == ys[-1] else f"{ys[0]}–{ys[-1]}"


def main():
    print("=" * 70)
    print(" FDA 중간고사 원자료 검사   폴더:", RAW)
    print("=" * 70)
    if not os.path.isdir(RAW):
        os.makedirs(RAW)
        print("raw 폴더가 없어서 새로 만들었습니다. 받은 파일을 여기에 저장하세요.")

    lines, todo = [], []

    # 01 종목정보
    uni_syms = None
    p = find_file(UNIVERSE)
    if p is None:
        todo.append("01_universe.xlsx  (종목정보)")
        lines.append(("01_universe", "없음", "받아야 함"))
    else:
        info = safe_scan(p)
        if "broken" in info:
            info = {"symbols": set(), "header": "", "errors": 0}
        uni_syms = info["symbols"]
        notes = []
        if not uni_syms:
            notes.append("종목코드(A######)를 못 찾음")
        if not re.search(r"KSIC|산업분류|업종", info["header"]):
            notes.append("KSIC 대분류 열이 안 보임")
        if not re.search(r"폐지", info["header"]):
            notes.append("상장폐지일 열 없음(선택 항목)")
        if info["errors"]:
            notes.append(f"오류 셀 {info['errors']}개")
        status = "완료" if "KSIC" not in " ".join(notes) else "확인 필요"
        if not uni_syms:
            status = "다시 받기"
            todo.append("01_universe.xlsx  (종목코드가 안 읽힘)")
        lines.append(("01_universe", f"종목 {len(uni_syms):,}개", status + ("  · " + "; ".join(notes) if notes else "")))

    # 02~04 조각
    for prefix, desc, chunks, items in DATASETS:
        whole = find_file(prefix)
        whole_info = safe_scan(whole) if whole else None
        for a, b in chunks:
            label = f"{prefix}_{a}-{b}"
            p = find_file(prefix, a, b)
            info = safe_scan(p) if p else None
            if info is None and whole_info is not None:
                info = whole_info          # 통째로 받은 파일로 대신 확인
                label += "  (통합본)"
            if info is None:
                lines.append((label, "없음", "받아야 함"))
                todo.append(f"{prefix}_{a}-{b}.xlsx  ({desc})")
                continue
            if "broken" in info:
                lines.append((label, "읽기 실패", "다시 받기 · " + info["broken"]))
                todo.append(f"{prefix}_{a}-{b}.xlsx  ({info['broken']})")
                continue
            problems, warns = [], []
            need = set(range(a, b + 1))
            missing_years = sorted(need - info["years"])
            if missing_years:
                problems.append(f"연도 빠짐 {fmt_years(missing_years)} ({len(missing_years)}개)")
            if not info["symbols"]:
                problems.append("종목코드를 못 찾음")
            elif uni_syms:
                miss = len(uni_syms - info["symbols"])
                extra = len(info["symbols"] - uni_syms)
                if miss:
                    problems.append(f"01보다 종목 {miss:,}개 적음")
                if extra:
                    warns.append(f"01에 없는 종목 {extra:,}개")
            if info["errors"]:
                warns.append(f"오류 셀 {info['errors']:,}개")
            for code, words in items.items():
                if not any(w in info["header"] for w in words):
                    problems.append(f"{code} 항목이 안 보임")
            if problems:
                status = "다시 받기 · " + "; ".join(problems)
                todo.append(f"{prefix}_{a}-{b}.xlsx  ({'; '.join(problems)})")
            else:
                status = "완료"
            if warns:
                status += "  · 참고: " + "; ".join(warns)
            lines.append((label, f"종목 {len(info['symbols']):,} / 연도 {fmt_years(info['years'] & need)}", status))

    w = max(len(l[0]) for l in lines) + 2
    for name, size, status in lines:
        print(f" {name:<{w}} {size:<28} {status}")
    print("-" * 70)
    if todo:
        print(f" 남은 조각 {len(todo)}개 — 위에서부터 이어서 받으면 됩니다:")
        for t in todo:
            print("   □", t)
    else:
        print(" 10개 조각 모두 완료. 처리 단계로 넘어가면 됩니다.")
    print()

    with open(os.path.join(HERE, "check_report.txt"), "w", encoding="utf-8") as f:
        f.write(f"검사 시각: {dt.datetime.now():%Y-%m-%d %H:%M}\n")
        for name, size, status in lines:
            f.write(f"{name}\t{size}\t{status}\n")
        f.write("\n남은 조각:\n" + ("\n".join(todo) if todo else "없음") + "\n")


if __name__ == "__main__":
    try:
        main()
    except Exception as e:  # 파일이 열려 있거나 깨졌을 때
        print("검사 중 오류:", e)
        print("받던 엑셀 파일을 닫고 다시 실행해 보세요.")
