# 01-엑셀-검토

SE Trade 엑셀 문서 자동 검수 시스템.
견적서, 발주서, 인보이스 등 다양한 엑셀 템플릿의 검수를 자동화한다.

## 폴더 구조

```
01-엑셀-검토/
├── CLAUDE.md
├── .gitignore
├── 견적서/          # 견적서 검수 모듈 (완성)
│   ├── SPEC.md
│   ├── convert_to_xlsm.py
│   ├── vba_modules/
│   │   └── modValidator.bas
│   └── samples/
├── shared/          # 공통 모듈 (향후)
└── {새 템플릿}/     # 추가 시 동일 구조
```

## 폴더 컨벤션

각 템플릿 서브폴더는 동일한 구조를 따른다:

```
{템플릿명}/
├── SPEC.md                # 검수 항목·레이아웃 레퍼런스
├── convert_to_xlsm.py     # 빌드 스크립트 (.xls → .xlsm)
├── vba_modules/
│   └── mod{Name}.bas      # 검수 로직 VBA 모듈
└── samples/               # 테스트용 원본 파일
```

## 빌드 방법

```bash
cd 견적서
python convert_to_xlsm.py [input.xls] [output.xlsm]
# 기본값: samples/DPL260312B.xls → 견적서_검수_템플릿.xlsm
```

빌드 결과물(`.xlsm`)은 `.gitignore`에 의해 추적되지 않는다.

## 새 템플릿 추가 가이드

1. `01-엑셀-검토/` 아래에 템플릿명 폴더 생성 (예: `발주서/`)
2. 위 폴더 컨벤션에 따라 파일 배치
3. `SPEC.md`에 레이아웃 맵·검수 항목 정의
4. `convert_to_xlsm.py` 작성 (견적서 버전 참고)
5. `samples/`에 테스트용 원본 파일 배치

## 환경 요구사항

- Python 3
- `pywin32` (`pip install pywin32`)
- Microsoft Excel (COM Automation 사용)
- Excel 설정: 파일 > 옵션 > 보안 센터 > 매크로 설정 > "VBA 프로젝트 개체 모델에 대한 안전하게 액세스할 수 있도록 신뢰" 체크
