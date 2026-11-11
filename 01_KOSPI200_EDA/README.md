# 01. KOSPI200 데이터 수집 · EDA · 산업구조 분석

## 목표
KOSPI200 구성종목의 가격을 직접 내려받아 분석 가능한 패널로 만들고, 데이터 무결성을 점검한 뒤 산업구조와 구성종목 변화를 분석합니다.

## 방법
- **수집**: KRX 구성종목 CSV(CP949) → Yahoo Finance 종목별 최대 history, FinanceDataReader로 KOSPI200 지수 (기준일 2026-08-31)
- **패널 구축**: Date × Symbol long panel, schema 명시 검증, pre-listing NaN 행 제거, 실패 ticker는 추측 대체 없이 기록
- **결측 분류**: 상장 전 / 거래정지 / 휴장일을 구분 (무분별한 `ffill` 금지)
- **극단수익률 진단**: |RET| > 35% 138건을 삭제하지 않고 원인(감자·지주회사 전환 등 vendor adjustment anomaly) 분류
- **EDA**: 지수·전 종목·시총 상위·대표 6개 시계열 비교 (개별 EDA는 각자 전체 기간, 비교 EDA는 공통 기간)
- **Assignment 1**: KRX 업종분류를 결합해 산업별 종목 수·구성비·동일가중 수익률 계산
- **Assignment 2**: 2006–2026 구성종목 스냅샷 41개로 편입·편출·turnover 계산 (survivorship bias 확인)

## 주요 결과
- 산업별 종목 수는 화학(36개, 17.9%)이 가장 많지만, 시가총액 비중은 전기·전자(22개)가 61.6%로 압도적
- 2006-08 ~ 2026-08 구성종목 변경 40회, 편입 누적 274건, 평균 turnover 3.4%
- 분석기간 내 극단값은 이수스페셜티케미컬 1건(액면분할 미반영)으로, 해당 관측치만 제외한 결과를 병기

## 파일
| 파일 | 내용 |
|---|---|
| `KOSPI200_분석.ipynb` | 전체 분석 노트북 (실행 결과 포함) |
| `requirements.txt` | 패키지 목록 |
| `data/raw/` | KRX 구성종목(`history/`)·업종분류 CSV |
| `outputs/figures/` | 그래프 13개 |
| `outputs/tables/` | 산업 표, 편입·편출 표, 커버리지, 극단수익률 진단 등 |

실행: `pip install -r requirements.txt` 후 노트북을 위에서부터 실행 (가격은 실행 시점에 다시 내려받으므로 수치가 소폭 달라질 수 있음)
