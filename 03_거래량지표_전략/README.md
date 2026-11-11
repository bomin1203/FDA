# 03. 거래량 지표 · 상태기계 전략 · 거래량 이벤트 스터디

## 목표
수정 OHLCV로 거래량 지표를 계산하고, 진입·청산·손절 규칙을 가진 상태기계(state machine) 전략과
KOSPI200 전체를 대상으로 한 거래량 급증 이벤트 스터디로 **거래량이 가격지표에 추가 정보를 주는지** 검증합니다.

## 방법
- 종목: 아모레퍼시픽홀딩스(002790), 2001–2025 (거래정지 2회, 10:1 액면분할 포함)
- 지표: VolumeRatio20, TradingValueRatio20, OBV, MFI14, ATR%, SMA gap, MACD histogram, RSI14 (trading-day clock)
- 지표 중복성: Pearson·Spearman 상관행렬, 기간별 안정성
- **COMP 전략**: 점수 ≥ 2 & RSI < 70 진입, t+1 시가 체결, 왕복비용 0.25%, burn-in 120일
- **COMP_RM**: 고변동성 진입 금지, ATR 손절(갭/장중), 손절 후 재진입 reset 규칙
- 수업 제공 toy test로 상태기계 구현 검증 (PASS)
- 거래비용 0×/1×/2×, 노출 맞춤 Buy&Hold, IS/OOS(마지막 2년)
- **이벤트 스터디**: KOSPI200 PIT 전 종목에서 VolumeRatio20 > 1.5 첫날, +5일 CAR, Newey–West t (lag 4)

## 주요 결과
- RSI14 ↔ MFI14 상관 0.75로 사실상 중복, VolumeRatio20은 가격지표와 |ρ| ≤ 0.03으로 비중복
- 하지만 거래량 정보는 **방향이 아닌 크기**: 절대수익률과 상관 0.40, 수익률과 0.06
- COMP 전체기간 CAGR −8.3% (비용 0에서도 −4.7%), 노출 맞춤 B&H보다 열위
- 거래량 급증 후 +5일 CAR: UP −0.10% (t = −1.25), DOWN 0.00% → 유의한 초과수익 없음

## 파일
| 파일 | 내용 |
|---|---|
| `거래량지표_전략.ipynb` | Task 1–12 노트북 (실행 결과 포함) |
| `reference.py` | 수업 제공 참고 코드 (노트북에서 import) |

실행에 필요한 수업 제공 데이터(`FDA_kospi200_daily.parquet`)와 toy test CSV는 포함하지 않았습니다.
