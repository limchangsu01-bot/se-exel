# 견적서 검수 시스템 — 레퍼런스

## 1. 시스템 개요

- **목적**: SE Trade 수입대행 견적서(PURCHASE INVOICE) 자동 검수
- **워크플로우**: `.xls` → `convert_to_xlsm.py` → `.xlsm`(VBA 포함) → 유저가 버튼 클릭 → "검수결과" 시트 생성

## 2. 파일 구조

```
01-엑셀-검토/
├── CLAUDE.md                    # 프로젝트 가이드
├── .gitignore
├── 견적서/                      # 견적서 검수 모듈
│   ├── SPEC.md                  # 이 문서
│   ├── convert_to_xlsm.py      # 빌드 스크립트
│   ├── vba_modules/
│   │   └── modValidator.bas    # 검수 로직 (VBA)
│   └── samples/
│       ├── DPL260312B.xls      # 원본 견적서 (입력)
│       └── DPL260312B_견적서.xlsx
└── shared/                      # 공통 모듈
```

## 3. 견적서 레이아웃 맵

| 영역 | 위치 | 설명 |
|------|------|------|
| 헤더 | Row 1~ | PURCHASE INVOICE, 로고 |
| Invoice No | Row 1~5 | "Invoice No:" 텍스트에서 파싱 |
| 바이어 정보 | `gBuyerInfoRow` | A열에 "바이어" 텍스트가 있는 행. B=상호, D=연락처, G=송금방식, I=주소 |
| 제품 헤더 | `gHeaderRow` | A열에 "No" 텍스트가 있는 행 |
| 제품 목록 | `gFirstProdRow` ~ `gSubtotalRow-1` | F=수량, G=단가, H=운임, I=합계, L=인건비 |
| 소계 | `gSubtotalRow` (= 물품값행 - 1) | F=수량합, H=운임합, I=합계합, L=인건비합 |
| 물품값 | `gTotalGoodsRow` | F열에 "물품값" 텍스트. I=물품값 합계 |
| 수수료금액 | `gFeeAmountRow` | F열에 "수수료"+"금액" 텍스트. I=수수료금액 합계 |
| 수수료내역 | `gFeeDetailRow` (= 수수료금액행 + 1) | F=수수료, G=인건비, H=운임 |
| 총 위안화 | `gTotalCNYRow` | F열에 "총 위안화" 또는 "총위안화". I=총위안화 금액 |
| 환율 | `gRateRow` | F열에 "환율" (정확히 일치). I=환율값 |
| 입금하실 금액 | `gFinalKRWRow` | F열에 "입금하실" 텍스트. I=최종 원화 금액 |

> 레이아웃 탐색 범위: Row 1~50, A열(행 식별) 및 F열(금액 행 식별)

## 4. 검수 항목 목록 (8개)

| # | 검수 항목 | VBA 함수 | 검증 내용 | 허용오차 | 등급 |
|---|----------|----------|----------|---------|------|
| 1 | 바이어 정보 | `CheckBuyerInfo` | 상호(B, len≥5), 연락처(D), 송금방식(G), 주소(I) 입력 여부 | - | WARNING |
| 2 | 제품 계산 | `CheckProductCalcs` | 수량(F) × 단가(G) = 합계(I) — 행별 검증 | 0.1 | ERROR |
| 3 | 소계 | `CheckSubtotals` | 수량(F)/운임(H)/합계(I)/인건비(L) 열별 합산 일치 + 물품값 행 일치 + 수수료내역 행 운임·인건비 일치 | 0.1 | ERROR |
| 4 | 수수료율 | `CheckFeeRate` | KRW 환산액(물품값×환율) 기준 수수료 구간 적용 | 0.1 | WARNING |
| 5 | 수수료 합계 | `CheckFeeTotal` | 수수료(F) + 인건비(G) + 운임(H) = 수수료금액(I) — `gFeeDetailRow` vs `gFeeAmountRow` | 0.1 | ERROR |
| 6 | 총 위안화 | `CheckTotalCNY` | 물품값(I) + 수수료금액(I) = 총위안화(I) | 0.1 | ERROR |
| 7 | 환율 | `CheckExchangeRate` | 견적서 환율 vs 실시간 환율(서버/네이버) 비교 | 5.0 | WARNING |
| 8 | 최종 원화 | `CheckFinalKRW` | 총위안화 × 환율 = 입금금액 | 1.0 | ERROR |

## 5. 설정값 (상수)

| 상수 | 값 | 설명 |
|------|---|------|
| `TOL_PRODUCT` | 0.1 | 제품/소계/수수료 계산 허용오차 (CNY) |
| `TOL_RATE` | 5.0 | 환율 차이 허용오차 (KRW) |
| `TOL_KRW` | 1.0 | 최종 원화 허용오차 (KRW) |
| `SE_MARKUP` | 5.0 | SE 환율 마크업 (네이버 CNY 환율 + 5원) |

## 6. 수수료율 구간표

| KRW 환산액 (물품값 × 환율) | 수수료율 |
|---------------------------|---------|
| ≤ 499만 (4,990,000) | 9% |
| ~999만 (9,990,000) | 8% |
| ~1,990만 (19,900,000) | 7% |
| ~2,999만 (29,990,000) | 6% |
| 3,000만 초과 | 5% |

> 수수료 = 물품값(CNY) × 수수료율. 수수료금액 행의 F열 값과 비교.

## 7. 환율 조회 경로

1. **로컬 서버** (우선): `http://localhost:8000/api/exchange_rate`
   - `se_rate` 필드 > 0 이면 사용
   - 없으면 `cny` 필드 + `SE_MARKUP`(5)
   - 타임아웃: 연결 3s / 수신 5s
2. **네이버 금융** (fallback): `https://finance.naver.com/marketindex/exchangeDailyTable.nhn?marketindexCd=FX_CNYKRW`
   - HTML에서 `class="num"` 첫 번째 값 파싱 + `SE_MARKUP`(5)
   - 타임아웃: 연결 3s / 수신 5s

## 8. 빌드 방법

```bash
python convert_to_xlsm.py [input.xls] [output.xlsm]
# 기본값: DPL260312B.xls → 견적서_검수_템플릿.xlsm
```

**요구사항:**
- Python 3 + `pywin32` (`pip install pywin32`)
- Excel 설치 (COM Automation 사용)
- Excel 설정: 파일 > 옵션 > 보안 센터 > 매크로 설정 > "VBA 프로젝트 개체 모델에 대한 안전하게 액세스할 수 있도록 신뢰" 체크

**빌드 과정:**
1. `.xls` → `.xlsm`(FileFormat=52)으로 변환 저장
2. `vba_modules/modValidator.bas` 모듈 삽입
3. 견적서 시트에 버튼 2개 추가
4. `ThisWorkbook` 모듈에 단축키 등록 코드 삽입
5. 잔여 시트(검수결과, DebugLog) 정리

## 9. UX

| 항목 | 내용 |
|------|------|
| 검수 시작 버튼 | I열, Row1 영역 (Left=I열 시작점, Top=5, 180×28) |
| 바이어 발송용 저장 버튼 | I열, Row1 영역 (Left=I열 시작점, Top=37, 180×28) |
| 단축키 — 검수 | `Ctrl+Shift+V` → `modValidator.RunValidation` |
| 단축키 — 바이어 저장 | `Ctrl+Shift+B` → `modValidator.ExportForBuyer` |
| 검수 결과 | "검수결과" 시트 자동 생성 + 오류 셀 빨간 배경(`RGB(255,200,200)`), 경고 셀 노란 배경(`RGB(255,255,200)`) |
| 바이어 발송용 저장 | `.xlsx`(매크로 없음)로 복사 저장, 검수결과 시트 제거, 하이라이트 색상 제거. 파일명: `{InvoiceNo}_견적서.xlsx` |
| 에러 로그 | 런타임 에러 시 "DebugLog" 시트에 시각/에러번호/설명 기록 |

## 10. 미구현 / 개선 가능 항목

- (향후 추가할 검수 항목이나 개선사항을 여기에 기록)
