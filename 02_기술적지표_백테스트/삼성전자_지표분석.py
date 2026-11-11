# ============================================================
# Part 1. 삼성전자(005930) 20년 종가 시계열 — 연 2회(8월 말·12월 말 마지막 거래일), yfinance
# Part 2. 삼성전자 vs KOSPI200 일별 수익률 기초통계 & 상관관계 (yfinance, 2015~)
# ============================================================
from pathlib import Path
import numpy as np
import pandas as pd
import matplotlib.pyplot as plt
import matplotlib.dates as mdates
import yfinance as yf

# --- 한글 폰트 (Windows: 맑은 고딕) ---
plt.rcParams["font.family"] = "Malgun Gothic"
plt.rcParams["axes.unicode_minus"] = False
pd.set_option("display.width", 200)
pd.set_option("display.max_columns", 20)

# 실행 위치(cwd)와 무관하게 이 파일(test.py) 기준으로 경로 지정
BASE_DIR = Path(__file__).resolve().parent
DATA_DIR = BASE_DIR / "data"
OUTPUT_DIR = BASE_DIR / "output"         # 그래프 저장 폴더


def save_fig(fig, name: str) -> None:
    """그래프를 output 폴더에 PNG로 저장"""
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    path = OUTPUT_DIR / name
    fig.savefig(path, dpi=150, bbox_inches="tight")
    print(f"  그래프 저장 → {path.relative_to(BASE_DIR)}")

STOCK, INDEX = "005930.KS", "^KS200"
TRADING_DAYS = 252
MIN_OBS = 500                            # 이보다 적으면 다운로드 이상으로 판단


# ============================================================
# 공통 함수
# ============================================================
def to_daily_index(s: pd.Series) -> pd.Series:
    """날짜 인덱스를 '시각 없는 날짜'로 통일 (시간대/시각 차이로 join이 어긋나는 것 방지)"""
    idx = pd.to_datetime(s.index)
    if idx.tz is not None:
        idx = idx.tz_convert("Asia/Seoul").tz_localize(None)
    s = s.copy()
    s.index = idx.normalize()
    s = s[~s.index.duplicated(keep="last")].dropna()
    return s.astype(float)


def download_close(ticker: str, start: str) -> pd.Series:
    """yfinance 수정종가(auto_adjust=True) 다운로드 → Close Series"""
    x = yf.download(ticker, start=start, auto_adjust=True, progress=False)
    if x.empty:
        raise ValueError(f"{ticker}: empty data")
    if isinstance(x.columns, pd.MultiIndex):
        x.columns = x.columns.get_level_values(0)
    s = to_daily_index(x["Close"])
    print(f"  {ticker:10s} (yfinance): {len(s):5d}일  {s.index.min().date()} ~ {s.index.max().date()}")
    return s


def load_with_cache(fetch, cache_file: Path) -> pd.DataFrame:
    """fetch() 성공 시 CSV cache 저장, 실패 시 기존 cache 사용"""
    try:
        df = fetch()
        if len(df) < MIN_OBS:
            raise ValueError(f"관측치가 {len(df)}일뿐입니다")
        DATA_DIR.mkdir(parents=True, exist_ok=True)
        df.to_csv(cache_file)
        print("  저장 →", cache_file.name)
    except Exception as exc:
        if not cache_file.exists():
            raise RuntimeError(f"Download failed and no cache exists: {cache_file.name}") from exc
        print(f"  Download failed ({exc}) → using local cache")
        df = pd.read_csv(cache_file, parse_dates=["Date"], index_col="Date")
        if len(df) < MIN_OBS:
            raise RuntimeError(f"cache({cache_file.name})도 {len(df)}일뿐입니다. 파일을 삭제 후 다시 실행하세요.")
    return df.sort_index().dropna()


# ============================================================
# Part 1. 삼성전자 20년 종가 시계열 (연 2회)
# ============================================================
P1_START = "2006-01-01"
P1_FIRST, P1_LAST = "2006-08-01", "2026-08-31"   # 2006년 8월 말 ~ 2026년 8월 말 (41개 시점)
P1_CACHE = DATA_DIR / "FDA_week03_samsung_2006.csv"

print("=" * 70)
print("[Part 1] 삼성전자 20년 종가 (yfinance 수정주가, 연 2회)")
print("=" * 70)


def fetch_samsung_long() -> pd.DataFrame:
    s = download_close(STOCK, P1_START)
    out = s.to_frame("Close")
    out.index.name = "Date"
    return out


daily = load_with_cache(fetch_samsung_long, P1_CACHE)["Close"]

# 8월·12월 각 월의 마지막 거래일 종가 추출
d = daily.loc[P1_FIRST:P1_LAST]
d = d[d.index.month.isin([8, 12])]
semi = d.groupby([d.index.year, d.index.month]).tail(1).to_frame("Close")

print(f"조회 시점 수: {len(semi)}  ({semi.index.min():%Y-%m-%d} ~ {semi.index.max():%Y-%m-%d})")
print(semi.to_string(formatters={"Close": "{:,.0f}".format}))

fig, ax = plt.subplots(figsize=(12, 5))
ax.plot(semi.index, semi["Close"], marker="o", ms=4, lw=1.5, color="tab:blue")
ax.set_title(f"삼성전자(005930) 수정종가 — {semi.index.min():%Y.%m} ~ {semi.index.max():%Y.%m}, {len(semi)}개 시점",
             fontsize=13, fontweight="bold")
ax.set_xlabel("조회 시점 (연 2회: 8월·12월 마지막 거래일)")
ax.set_ylabel("수정종가 (원)")
ax.yaxis.set_major_formatter(plt.FuncFormatter(lambda v, _: f"{v:,.0f}"))
ax.xaxis.set_major_locator(mdates.YearLocator(2))
ax.xaxis.set_major_formatter(mdates.DateFormatter("%Y"))
ax.grid(alpha=0.3)
fig.tight_layout()
save_fig(fig, "week03_part1_samsung_close_20y.png")


# ============================================================
# Part 2. 삼성전자 vs KOSPI200 — 일별 수익률 기초통계 & 상관관계
# ============================================================
START_DATE = "2015-01-01"
ROLL_WIN = 252                           # 롤링 상관계수 창(약 1년)
CACHE_FILE = DATA_DIR / "FDA_week03_samsung_kospi200.csv"


def download_kospi200() -> pd.Series:
    """KOSPI200: yfinance(^KS200) 우선. Yahoo 지수 이력이 비정상적으로 짧으면 FinanceDataReader로 보완"""
    try:
        s = download_close(INDEX, START_DATE)
        if len(s) >= MIN_OBS:
            return s
        print(f"  [WARN] {INDEX} 관측치 {len(s)}일 — Yahoo 지수 이력 부족 → FinanceDataReader(KS200)로 대체")
    except Exception as exc:
        print(f"  [WARN] {INDEX} 다운로드 실패 ({exc}) → FinanceDataReader(KS200)로 대체")
    import FinanceDataReader as fdr
    s = to_daily_index(fdr.DataReader("KS200", START_DATE)["Close"])
    print(f"  {'KS200':10s} (FDR)     : {len(s):5d}일  {s.index.min().date()} ~ {s.index.max().date()}")
    return s


def fetch_pair() -> pd.DataFrame:
    sam = download_close(STOCK, START_DATE)
    k200 = download_kospi200()
    px = pd.concat({"SAMSUNG": sam, "KOSPI200": k200}, axis=1, join="inner")
    px.index.name = "Date"
    print(f"  공통 거래일(inner join): {len(px)}일")
    return px


print("\n" + "=" * 70)
print("[Part 2] 삼성전자 vs KOSPI200 일별 수익률")
print("=" * 70)
px = load_with_cache(fetch_pair, CACHE_FILE)

# --- 데이터 점검: 0 이하 가격, 지수 값이 전일과 동일(결측을 이전 값으로 채운 흔적) ---
bad = (px <= 0).any(axis=1)
stale = px["KOSPI200"].diff().eq(0)
print(f"가격 관측치: {len(px)}일 ({px.index.min().date()} ~ {px.index.max().date()})")
print(f"0 이하 가격: {int(bad.sum())}일, KOSPI200 전일과 동일 값: {int(stale.sum())}일")
px = px.loc[~bad]

# --- 수익률 (Week03과 동일하게 simple return) ---
ret = px.pct_change().dropna()

# 극단값 확인 (|일수익률| > 10%) — 제거하지 않고 원인 확인용으로 출력
ext = ret[(ret.abs() > 0.10).any(axis=1)]
print(f"\n|일수익률| > 10% 인 날: {len(ext)}일")
if not ext.empty:
    print(ext.to_string(float_format="{:.2%}".format))

# --- 1) 기초통계 ---
def describe_returns(r: pd.Series) -> dict:
    return {
        "N": int(r.count()),
        "Mean(일)": r.mean(),
        "Std(일)": r.std(ddof=1),
        "Mean(연율)": r.mean() * TRADING_DAYS,
        "Vol(연율)": r.std(ddof=1) * np.sqrt(TRADING_DAYS),
        "Min": r.min(),
        "25%": r.quantile(0.25),
        "Median": r.median(),
        "75%": r.quantile(0.75),
        "Max": r.max(),
        "Skew": r.skew(),
        "Kurtosis(excess)": r.kurt(),
    }

stats_tbl = pd.DataFrame({c: describe_returns(ret[c]) for c in ret.columns})
print("\n[1] 일별 수익률 기초통계")
print(stats_tbl.to_string(float_format="{:.4f}".format))

# --- 2) 상관관계 · 공분산 · 베타 ---
s, k = ret["SAMSUNG"], ret["KOSPI200"]
pearson = s.corr(k, method="pearson")
spearman = s.rank().corr(k.rank())       # Spearman = 순위의 Pearson 상관 (scipy 불필요)
cov_d = s.cov(k)
beta = cov_d / k.var(ddof=1)
alpha_d = s.mean() - beta * k.mean()
n = len(ret)
t_stat = pearson * np.sqrt((n - 2) / (1 - pearson ** 2))   # H0: ρ = 0

corr_tbl = pd.Series({
    "Pearson 상관계수": pearson,
    "Spearman 순위상관": spearman,
    "t-stat (H0: ρ=0)": t_stat,
    "공분산(일)": cov_d,
    "공분산(연율)": cov_d * TRADING_DAYS,
    "Beta (삼성 on K200)": beta,
    "Alpha(일)": alpha_d,
    "R² (=ρ²)": pearson ** 2,
    "N": n,
})
print("\n[2] 상관관계 요약")
print(corr_tbl.to_string(float_format="{:.4f}".format))

# --- 3) 연도별 상관계수 · 변동성 ---
by_year = ret.groupby(ret.index.year).apply(lambda g: pd.Series({
    "N": len(g),
    "Corr": g["SAMSUNG"].corr(g["KOSPI200"]),
    "Beta": g["SAMSUNG"].cov(g["KOSPI200"]) / g["KOSPI200"].var(ddof=1),
    "Vol_SAMSUNG": g["SAMSUNG"].std(ddof=1) * np.sqrt(TRADING_DAYS),
    "Vol_KOSPI200": g["KOSPI200"].std(ddof=1) * np.sqrt(TRADING_DAYS),
}))
by_year.index.name = "Year"
print("\n[3] 연도별 상관계수 · 베타 · 연율 변동성")
print(by_year.to_string(float_format="{:.4f}".format))

# --- 4) 롤링 상관계수 ---
roll_corr = s.rolling(ROLL_WIN).corr(k)

# --- 그래프 ---
fig, axes = plt.subplots(2, 2, figsize=(15, 10))

# (a) 누적수익 (시작=1)
ax = axes[0, 0]
wealth = (1 + ret).cumprod()
ax.plot(wealth.index, wealth["SAMSUNG"], label="삼성전자")
ax.plot(wealth.index, wealth["KOSPI200"], label="KOSPI200")
ax.set_title("누적 수익 (시작 = 1)")
ax.legend(); ax.grid(alpha=0.3)

# (b) 산점도 + 회귀선
ax = axes[0, 1]
ax.scatter(k, s, s=6, alpha=0.3)
xs = np.linspace(k.min(), k.max(), 100)
ax.plot(xs, alpha_d + beta * xs, color="tab:red", lw=1.5,
        label=f"β = {beta:.2f}, ρ = {pearson:.2f}")
ax.axhline(0, color="gray", lw=0.5); ax.axvline(0, color="gray", lw=0.5)
ax.set_xlabel("KOSPI200 일수익률"); ax.set_ylabel("삼성전자 일수익률")
ax.set_title("일수익률 산점도")
ax.legend(); ax.grid(alpha=0.3)

# (c) 롤링 상관계수
ax = axes[1, 0]
ax.plot(roll_corr.index, roll_corr, color="tab:purple")
ax.axhline(pearson, ls="--", color="gray", label=f"전체기간 ρ = {pearson:.2f}")
ax.set_ylim(0, 1)
ax.set_title(f"{ROLL_WIN}일 롤링 상관계수")
ax.legend(); ax.grid(alpha=0.3)

# (d) 수익률 분포
ax = axes[1, 1]
bins = np.linspace(-0.1, 0.1, 81)
ax.hist(s.clip(-0.1, 0.1), bins=bins, alpha=0.5, density=True, label="삼성전자")
ax.hist(k.clip(-0.1, 0.1), bins=bins, alpha=0.5, density=True, label="KOSPI200")
ax.set_title("일수익률 분포 (±10%에서 절단 표시)")
ax.legend(); ax.grid(alpha=0.3)

fig.suptitle(f"삼성전자 vs KOSPI200 — {ret.index.min():%Y.%m.%d} ~ {ret.index.max():%Y.%m.%d}, N = {n}",
             fontsize=13, fontweight="bold")
fig.tight_layout()
save_fig(fig, "week03_part2_samsung_vs_kospi200.png")

# ============================================================
# Part 3. 삼성전자 · KOSPI200 핵심 기술적 지표 (Week03 정의와 동일)
#   SMA20/60, Momentum20, Wilder RSI14, Bollinger Bands(20, 2σ, ddof=0)
#   입력: Part 2의 px (컬럼 SAMSUNG, KOSPI200 — 공통 거래일 종가)
# ============================================================
def sma(price, n):
    return price.rolling(n, min_periods=n).mean()


def momentum(price, n=20):
    return price / price.shift(n) - 1


def rsi_wilder(price, n=14):
    d = price.diff(); gain = d.clip(lower=0.0); loss = -d.clip(upper=0.0)
    out = pd.Series(np.nan, index=price.index, dtype=float)
    if len(price) <= n:
        return out
    ag = gain.iloc[1:n + 1].mean(); al = loss.iloc[1:n + 1].mean()

    def calc(g, l):
        if g == 0 and l == 0: return 50.0
        if l == 0: return 100.0
        if g == 0: return 0.0
        return 100 - 100 / (1 + g / l)

    out.iloc[n] = calc(ag, al)
    for i in range(n + 1, len(price)):
        ag = ((n - 1) * ag + gain.iloc[i]) / n
        al = ((n - 1) * al + loss.iloc[i]) / n
        out.iloc[i] = calc(ag, al)
    return out


def bollinger(price, n=20, k=2.0):
    mid = price.rolling(n, min_periods=n).mean()
    sd = price.rolling(n, min_periods=n).std(ddof=0)
    return pd.DataFrame({"BB_MID": mid, "BB_UPPER": mid + k * sd, "BB_LOWER": mid - k * sd}, index=price.index)


def compute_indicators(price: pd.Series) -> pd.DataFrame:
    out = pd.DataFrame({"Close": price})
    out["SMA20"] = sma(price, 20)
    out["SMA60"] = sma(price, 60)
    out["MOM20"] = momentum(price, 20)
    out["RSI14"] = rsi_wilder(price, 14)
    out = pd.concat([out, bollinger(price, 20, 2.0)], axis=1)
    out["%B"] = (price - out["BB_LOWER"]) / (out["BB_UPPER"] - out["BB_LOWER"])   # 밴드 내 위치(0=하단, 1=상단)
    return out


print("\n" + "=" * 70)
print("[Part 3] 핵심 기술적 지표 — 삼성전자 vs KOSPI200")
print("=" * 70)

ind = {name: compute_indicators(px[name]) for name in ["SAMSUNG", "KOSPI200"]}
for name, x in ind.items():
    assert x["RSI14"].dropna().between(0, 100).all(), f"{name}: RSI 범위 오류"

# 공통 평가 시작일: 모든 지표가 계산 가능한 첫 날 (SMA60 때문에 약 60거래일 이후)
req = ["SMA20", "SMA60", "MOM20", "RSI14", "BB_MID", "BB_UPPER", "BB_LOWER"]
start_ind = max(x.index[x[req].notna().all(axis=1)][0] for x in ind.values())
ind = {name: x.loc[start_ind:] for name, x in ind.items()}
print(f"지표 평가 기간: {start_ind.date()} ~ {px.index.max().date()}  ({len(ind['SAMSUNG'])}일)")

# --- (1) 최근 5일 지표값 ---
fmt = {"Close": "{:,.2f}".format, "SMA20": "{:,.2f}".format, "SMA60": "{:,.2f}".format,
       "MOM20": "{:.2%}".format, "RSI14": "{:.1f}".format, "BB_MID": "{:,.2f}".format,
       "BB_UPPER": "{:,.2f}".format, "BB_LOWER": "{:,.2f}".format, "%B": "{:.2f}".format}
for name, x in ind.items():
    print(f"\n[3-1] {name} 최근 5일 지표")
    print(x.tail().to_string(formatters=fmt))

# --- (2) 지표 기초통계 & 신호 상태 비율 ---
def indicator_summary(x: pd.DataFrame) -> dict:
    bw = (x["BB_UPPER"] - x["BB_LOWER"]) / x["BB_MID"]          # 밴드폭(변동성 대용)
    return {
        "MOM20 평균": x["MOM20"].mean(),
        "MOM20 표준편차": x["MOM20"].std(ddof=1),
        "RSI14 평균": x["RSI14"].mean(),
        "RSI14 표준편차": x["RSI14"].std(ddof=1),
        "BB 밴드폭 평균": bw.mean(),
        "SMA20>SMA60 비율": (x["SMA20"] > x["SMA60"]).mean(),
        "MOM20>0 비율": (x["MOM20"] > 0).mean(),
        "RSI>70 비율(과매수)": (x["RSI14"] > 70).mean(),
        "RSI<30 비율(과매도)": (x["RSI14"] < 30).mean(),
        "종가>상단밴드 비율": (x["Close"] > x["BB_UPPER"]).mean(),
        "종가<하단밴드 비율": (x["Close"] < x["BB_LOWER"]).mean(),
    }

ind_summary = pd.DataFrame({name: indicator_summary(x) for name, x in ind.items()})
print("\n[3-2] 지표 기초통계 · 신호 상태 비율")
print(ind_summary.to_string(float_format="{:.4f}".format))

# --- (3) 두 자산 지표 간 관계 ---
S, K = ind["SAMSUNG"], ind["KOSPI200"]
ind_rel = pd.Series({
    "MOM20 상관계수": S["MOM20"].corr(K["MOM20"]),
    "RSI14 상관계수": S["RSI14"].corr(K["RSI14"]),
    "%B 상관계수": S["%B"].corr(K["%B"]),
    "SMA 추세신호 일치율": ((S["SMA20"] > S["SMA60"]) == (K["SMA20"] > K["SMA60"])).mean(),
    "MOM 부호 일치율": ((S["MOM20"] > 0) == (K["MOM20"] > 0)).mean(),
})
print("\n[3-3] 삼성전자 vs KOSPI200 지표 간 관계")
print(ind_rel.to_string(float_format="{:.4f}".format))

# 지표 전체를 CSV로 저장
OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
pd.concat(ind, axis=1).to_csv(OUTPUT_DIR / "week03_part3_indicators.csv", encoding="utf-8-sig")
print("  지표 저장 → output/week03_part3_indicators.csv")

# --- 그래프: 행 = 지표, 열 = 자산 ---
LAST_N = 500                              # 볼린저밴드는 최근 500일만 표시
fig, axes = plt.subplots(4, 2, figsize=(16, 16), sharex="row")
for j, (name, label) in enumerate([("SAMSUNG", "삼성전자"), ("KOSPI200", "KOSPI200")]):
    x = ind[name]

    ax = axes[0, j]
    ax.plot(x.index, x["Close"], label="Close", alpha=0.6)
    ax.plot(x.index, x["SMA20"], label="SMA20")
    ax.plot(x.index, x["SMA60"], label="SMA60")
    ax.set_title(f"{label} — 가격 & SMA20/60"); ax.legend(); ax.grid(alpha=0.3)

    ax = axes[1, j]
    ax.plot(x.index, x["MOM20"], color="tab:green")
    ax.axhline(0, ls="--", color="gray")
    ax.yaxis.set_major_formatter(plt.FuncFormatter(lambda v, _: f"{v:.0%}"))
    ax.set_title(f"{label} — Momentum20"); ax.grid(alpha=0.3)

    ax = axes[2, j]
    ax.plot(x.index, x["RSI14"], color="tab:purple")
    ax.axhline(70, ls="--", color="tab:red"); ax.axhline(30, ls="--", color="tab:blue")
    ax.set_ylim(0, 100); ax.set_title(f"{label} — RSI14 (Wilder)"); ax.grid(alpha=0.3)

    ax = axes[3, j]
    y = x.tail(LAST_N)
    ax.plot(y.index, y["Close"], label="Close", color="black", lw=1)
    ax.plot(y.index, y["BB_MID"], label="BB_MID", color="tab:orange")
    ax.fill_between(y.index, y["BB_LOWER"], y["BB_UPPER"], alpha=0.2, label="BB ±2σ")
    ax.set_title(f"{label} — Bollinger Bands (최근 {LAST_N}일)"); ax.legend(); ax.grid(alpha=0.3)

fig.suptitle(f"핵심 기술적 지표 — 삼성전자 vs KOSPI200 ({start_ind:%Y.%m.%d} ~ {px.index.max():%Y.%m.%d})",
             fontsize=14, fontweight="bold")
fig.tight_layout()
save_fig(fig, "week03_part3_indicators.png")


# 모든 그래프 한 번에 표시
plt.show()