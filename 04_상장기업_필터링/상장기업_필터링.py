"""
연도별 기업 수 파악 스크립트 (요인모형 구축 1단계)

- 매년 6월 말(직전 영업일) 기준 KOSPI/KOSDAQ 상장 종목을 pykrx로 수집
- 그 시점에 상장돼 있던 종목을 가져오므로, 이후 상장폐지된 기업도 포함됨 (생존편향 방지)
- 필터를 하나씩 누적 적용하며 연도별 기업 수 표(funnel)를 만든다

사용법
    pip install -U pykrx pandas
    python firm_count.py                    # 기본: 2015~2025
    python firm_count.py 2013 2025          # 기간 지정

출력 (./output 폴더)
    snapshot_YYYY.csv       연도별 종목 원자료 + 필터 플래그 (다음 단계에서 재사용)
    funnel_ALL.csv          연도별 필터 누적 기업 수 (KOSPI+KOSDAQ)
    funnel_KOSPI.csv, funnel_KOSDAQ.csv
"""
import sys
import time
from pathlib import Path

import pandas as pd

START_YEAR = int(sys.argv[1]) if len(sys.argv) > 2 else 2015
END_YEAR = int(sys.argv[2]) if len(sys.argv) > 2 else 2025
MARKETS = ["KOSPI", "KOSDAQ"]
OUT = Path("output")

# 업종명이 이 중 하나면 무조건 금융업
FIN_SECTORS_STRICT = {"은행", "보험", "증권"}
# KRX는 2018년부터 일반 지주회사(SK, LG, CJ, 에코프로 등)를 '기타금융'(KOSPI)/'금융'(KOSDAQ)으로 옮겼다.
# 그래서 이 두 업종은 종목명이 금융회사·투자기구로 보일 때만 금융업으로 본다.
FIN_SECTORS_MIXED = {"기타금융", "금융"}
FIN_NAME_RE = (
    r"금융|은행|캐피탈|카드|증권|종금|신탁|인베스트|투자|창투|벤처|IB|에셋|자산|"
    r"리얼티|인프라|리츠|파트너스|페이|저축|유전|니켈|개발\d|패러랠|신한지주|CNH|팍스넷|"
    r"정다운|플루토스|린드먼|컴퍼니케이"
)
SPAC_RE = r"스팩|기업인수목적|SPAC"
REIT_FUND_RE = r"(?<!메)(?<!블)리츠|맥쿼리인프라|발해인프라|\d+호$"


def retry(fn, *args, tries=4, wait=3, **kwargs):
    """KRX 호출은 간헐적으로 실패하므로 재시도."""
    last = None
    for i in range(tries):
        try:
            return fn(*args, **kwargs)
        except Exception as e:  # noqa: BLE001
            last = e
            time.sleep(wait * (i + 1))
    raise RuntimeError(f"호출 실패: {last}")


def fetch_snapshot(stock, date: str, market: str) -> pd.DataFrame:
    """한 시장·한 날짜의 종목 스냅샷을 만든다."""
    cap = retry(stock.get_market_cap, date, market=market)
    fund = retry(stock.get_market_fundamental, date, market=market)
    sect = retry(stock.get_market_sector_classifications, date, market)

    if cap.empty:
        raise RuntimeError(f"{date} {market}: 시가총액 데이터가 비어 있음 (pykrx 업데이트/KRX 접속 확인)")

    df = cap[["종가", "시가총액", "거래량", "상장주식수"]].join(
        fund[["BPS", "PER", "PBR", "EPS", "DIV", "DPS"]], how="left"
    )
    df = df.join(sect[["종목명", "업종명"]], how="left")
    df["시장"] = market
    df.index.name = "종목코드"
    return df.reset_index()


def add_flags(df: pd.DataFrame) -> pd.DataFrame:
    """필터용 플래그 (True = 제외 대상)."""
    code = df["종목코드"].astype(str)
    name = df["종목명"].fillna("").astype(str)
    sector = df["업종명"].fillna("").astype(str)

    # 보통주 코드는 끝자리가 0, 우선주는 5·7·9 등
    df["ex_우선주"] = (~code.str.endswith("0")) | name.str.contains(r"우(?:B|C|\(전환\))?$", regex=True)
    df["ex_스팩리츠"] = name.str.contains(SPAC_RE, regex=True) | name.str.contains(REIT_FUND_RE, regex=True)
    df["ex_금융업"] = sector.isin(FIN_SECTORS_STRICT) | (
        sector.isin(FIN_SECTORS_MIXED) & name.str.contains(FIN_NAME_RE, regex=True)
    )
    df["ex_거래정지"] = df["거래량"].fillna(0) <= 0          # 당일 거래량 0 (근사치)
    df["ex_BE무효"] = ~(df["BPS"].fillna(0) > 0)             # BPS<=0 또는 결측 (자본잠식 포함)
    df["ex_시총무효"] = ~(df["시가총액"].fillna(0) > 0)
    return df


STEPS = [
    ("전체 상장", None),
    ("-우선주", "ex_우선주"),
    ("-스팩/리츠", "ex_스팩리츠"),
    ("-금융업", "ex_금융업"),
    ("-거래정지(근사)", "ex_거래정지"),
    ("-BPS<=0/결측", "ex_BE무효"),
    ("-시총 무효", "ex_시총무효"),
]


def funnel(df: pd.DataFrame) -> dict:
    """필터를 순서대로 누적 적용했을 때 남는 기업 수."""
    keep = pd.Series(True, index=df.index)
    row = {}
    for label, flag in STEPS:
        if flag is not None:
            keep &= ~df[flag]
        row[label] = int(keep.sum())
    row["최종 표본"] = int(keep.sum())
    return row


def main():
    OUT.mkdir(exist_ok=True)
    rows_all, rows_by_market = [], {m: [] for m in MARKETS}
    stock = None

    # 1) 연도별 스냅샷 수집 (이미 받은 연도는 캐시 사용 → KRX 재접속 없음)
    snaps = {}
    for year in range(START_YEAR, END_YEAR + 1):
        path = OUT / f"snapshot_{year}.csv"
        if path.exists():
            snap = pd.read_csv(path, dtype={"종목코드": str})
            print(f"{year}: 캐시 사용 ({len(snap)}개)")
        else:
            if stock is None:
                from pykrx import stock  # 새로 받을 연도가 있을 때만 필요
            date = retry(stock.get_nearest_business_day_in_a_week, f"{year}0630")
            parts = []
            for m in MARKETS:
                parts.append(fetch_snapshot(stock, date, m))
                time.sleep(1)
            snap = pd.concat(parts, ignore_index=True)
            snap.insert(0, "기준일", date)
            snap.insert(0, "연도", year)
            print(f"{year}: {date} 기준 {len(snap)}개 수집")
        # 업종 테이블 중복으로 같은 종목이 두 줄 생기는 경우 제거
        snaps[year] = snap.drop_duplicates("종목코드").reset_index(drop=True)

    # 2) 종목명 결측은 다른 연도의 같은 종목코드 이름으로 채움
    name_map = (
        pd.concat(snaps.values()).dropna(subset=["종목명"]).drop_duplicates("종목코드", keep="last")
        .set_index("종목코드")["종목명"]
    )

    # 3) 플래그 (재)계산 후 저장 → 기준을 바꾸고 다시 실행해도 일관됨
    for year, snap in snaps.items():
        snap["종목명"] = snap["종목명"].fillna(snap["종목코드"].map(name_map))
        snap = add_flags(snap.drop(columns=[c for c in snap.columns if c.startswith("ex_")]))
        snap.to_csv(OUT / f"snapshot_{year}.csv", index=False, encoding="utf-8-sig")
        snaps[year] = snap

    for year, snap in snaps.items():
        rows_all.append({"연도": year, **funnel(snap)})
        for m in MARKETS:
            rows_by_market[m].append({"연도": year, **funnel(snap[snap["시장"] == m])})

    pd.DataFrame(rows_all).to_csv(OUT / "funnel_ALL.csv", index=False, encoding="utf-8-sig")
    for m in MARKETS:
        pd.DataFrame(rows_by_market[m]).to_csv(OUT / f"funnel_{m}.csv", index=False, encoding="utf-8-sig")

    # 금융업 판정 검토용: 혼합 업종(기타금융/금융) 종목이 어느 쪽으로 분류됐는지
    allsnap = pd.concat(snaps.values())
    chk = allsnap[allsnap["업종명"].isin(FIN_SECTORS_MIXED) & ~allsnap["ex_우선주"] & ~allsnap["ex_스팩리츠"]]
    chk = chk.drop_duplicates("종목코드", keep="last")[["종목코드", "종목명", "시장", "업종명", "ex_금융업"]]
    chk.sort_values(["ex_금융업", "시장", "종목명"]).to_csv(
        OUT / "check_금융업분류.csv", index=False, encoding="utf-8-sig"
    )

    print("\n=== 연도별 기업 수 (KOSPI+KOSDAQ) ===")
    print(pd.DataFrame(rows_all).to_string(index=False))
    print("\n완료: output 폴더의 funnel_*.csv 와 snapshot_*.csv 를 보내주세요.")


if __name__ == "__main__":
    main()