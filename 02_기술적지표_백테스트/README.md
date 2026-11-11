# 02. 기술적 지표와 투자전략 백테스트

## 목표
삼성전자(005930) 일별 주가로 `Price → Indicator → Signal → Position → Return → Performance` 흐름을 직접 구현하고,
**좋은 백테스트 성과 ≠ 예측력의 증거**임을 검증합니다.

## 방법
- 지표: SMA20/60, Momentum20, Wilder RSI14, Bollinger Bands(20, 2σ)
- 신호는 t일 종가 기준, 포지션은 t+1일부터 (`shift(1)`), 편도 거래비용 0.15%
- 성과: CAGR, Volatility, Sharpe, MDD, Turnover, Trades, Exposure
- **Train 70% / Test 30%**: Train에서만 후보 4개 비교 → 규칙 고정 → Test 1회 평가
- 진단: always-long = Buy&Hold 복제 확인, `shift(1)` 제거 시 look-ahead bias, **circular-shift benchmark 500회**

## 내 전략
`Signal = 1(SMA20 > SMA60) × 1(RSI14 < 70)` — 상승 추세를 따르되 단기 과매수 구간은 피함

## 주요 결과 (Test 2023-04 ~ 2026-09, Net)
| | CAGR | Sharpe | MDD | Exposure |
|---|---|---|---|---|
| Buy & Hold | 57.3% | 1.187 | −42.8% | 100% |
| 내 전략 | 23.6% | 0.777 | −32.9% | 53.8% |

- 위험 감소는 타이밍이 아니라 노출 축소 효과였음 (보유일 수익률 < 비보유일 수익률)
- `shift(1)` 제거 시 Sharpe 0.777 → −0.318: 미래 정보가 섞이면 결과가 어느 방향으로든 왜곡됨
- circular-shift 분포에서 **48 percentile** → 무작위 타이밍과 구별되지 않아 예측력이 있다고 볼 수 없음

## 파일
| 파일 | 내용 |
|---|---|
| `기술적지표_백테스트.ipynb` | Lab + Assignment(A1–A5) 노트북 |
| `삼성전자_지표분석.py` | 사전 실습: 삼성전자 20년 종가, KOSPI200 대비 수익률 통계, 지표 계산 |
| `data/` | Yahoo Finance 수정주가 캐시 CSV |
| `output/` | 지표·자산곡선·낙폭·circular-shift 그래프와 성과표 |
