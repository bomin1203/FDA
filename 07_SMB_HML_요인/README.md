# 07. 한국 주식시장 SMB · HML 직접 구축 (1980–2025)

## 목표
Ken French Data Library의 *6 Portfolios Formed on Size and Book-to-Market (2×3)* 방식을 한국 DataGuide 실제 자료에 적용해
월별 SMB·HML 요인을 처음부터 계산합니다.

## 방법
- **표본**: 비금융 보통주(KSIC K·스팩·신주 보조코드 제외), 매년 6월 말 KS/KQ 상장, ME > 0, BE > 0
- **BE**: 자본총계, 연결 → 별도 순서, 2009–2012 중복 구간은 IFRS 우선
- **시점 규칙**: Size = t년 6월 말 ME, B/M = (t−1 회계연도 BE) ÷ (t−1년 12월 말 ME)
- **분기점**: 유가증권(KS) 종목으로 Size 중위수, B/M 30/70% → 코스닥 포함 전체에 적용 (French의 NYSE 분기점과 같은 논리)
- **수익률**: t년 7월 ~ t+1년 6월, 전월 말 시가총액 가중, 상장폐지 종목은 마지막 수익률까지 포함
- 빈 포트폴리오가 있는 달은 계산하지 않음, Newey–West t
- 검증: 시점 규칙 원자료 대조, 함수와 무관한 독립 재계산으로 SMB·HML 일치 확인

## 주요 결과 (1982-07 ~ 2025-12, 522개월)
| 요인 | 월평균 | NW t | 연율 Sharpe |
|---|---|---|---|
| SMB | 0.18% | 0.63 | 0.10 |
| HML | 0.87% | 3.83 | 0.65 |

- 한국에서 가치 프리미엄(HML)은 뚜렷하고, 규모 프리미엄(SMB)은 유의하지 않음
- HML은 2000년대(월 1.82%, t = 4.94)에 특히 강했고, SMB는 2020년 이후 음(−)

## 파일
| 파일 | 내용 |
|---|---|
| `SMB_HML_구축.ipynb` | 구축 노트북 (실행 결과 포함) |
| `output_smb_hml/KR_FF_Factors_monthly.csv`, `_annual.csv` | 월별·연간 SMB, HML (%) — French 형식 |
| `output_smb_hml/KR_6_Portfolios_*.csv` | 6개 포트폴리오 VW·EW 수익률, 종목 수, 평균 규모 |
| `output_smb_hml/breakpoints_by_year.csv` 등 | 연도별 분기점, 형성 표본 수, 표본 이탈 |
| `output_smb_hml/SMB_HML_results.xlsx` | 요약·하위기간·강건성 등 전체 결과 |
| `output_smb_hml/smb_hml_plot.png` | 누적 요인 수익률 그래프 |

DataGuide 원자료와 종목별 배정표는 라이선스상 포함하지 않았습니다.
