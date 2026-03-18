"""
견적서 .xls → .xlsm 변환 스크립트
- DPL260312B.xls를 .xlsm으로 변환
- VBA 모듈(modValidator.bas) 자동 삽입
- "검수 시작" / "바이어 발송용 저장" 버튼 추가

사용법: python convert_to_xlsm.py [input.xls] [output.xlsm]
기본값: DPL260312B.xls → 견적서_검수_템플릿.xlsm

요구사항: pywin32 (pip install pywin32)
※ Excel이 설치되어 있어야 합니다 (COM Automation 사용)
"""
import os
import sys
import time
import win32com.client as win32
from win32com.client import constants

# ── 경로 설정 ──
SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
DEFAULT_INPUT = os.path.join(SCRIPT_DIR, "samples", "DPL260312B.xls")
DEFAULT_OUTPUT = os.path.join(SCRIPT_DIR, "견적서_검수_템플릿.xlsm")
VBA_MODULE = os.path.join(SCRIPT_DIR, "vba_modules", "modValidator.bas")


def convert_to_xlsm(input_path: str, output_path: str):
    """xls → xlsm 변환 + VBA 모듈 삽입 + 버튼 추가"""

    input_path = os.path.abspath(input_path)
    output_path = os.path.abspath(output_path)

    if not os.path.exists(input_path):
        print(f"❌ 입력 파일 없음: {input_path}")
        return False

    if not os.path.exists(VBA_MODULE):
        print(f"❌ VBA 모듈 없음: {VBA_MODULE}")
        return False

    # 출력 파일이 이미 존재하면 삭제
    if os.path.exists(output_path):
        os.remove(output_path)

    print(f"📂 입력: {input_path}")
    print(f"📂 출력: {output_path}")

    excel = None
    wb = None
    try:
        # Excel COM 인스턴스 생성
        excel = win32.Dispatch("Excel.Application")
        excel.Visible = False
        excel.DisplayAlerts = False

        # .xls 파일 열기
        print("📖 .xls 파일 열기...")
        wb = excel.Workbooks.Open(input_path)

        # .xlsm 형식으로 저장 (xlOpenXMLWorkbookMacroEnabled = 52)
        print("💾 .xlsm으로 변환 저장...")
        wb.SaveAs(output_path, FileFormat=52)

        # VBA 모듈 삽입
        print("🔧 VBA 모듈 삽입...")
        vba_project = wb.VBProject
        vba_project.VBComponents.Import(VBA_MODULE)
        print(f"   ✅ modValidator 모듈 추가 완료")

        # 견적서 시트 찾기
        invoice_sheet = None
        for s in wb.Worksheets:
            if "견적" in s.Name:
                invoice_sheet = s
                break
        if invoice_sheet is None:
            for s in wb.Worksheets:
                for r in range(1, 5):
                    for c in range(1, 15):
                        v = str(s.Cells(r, c).Value or "")
                        if "PURCHASE INVOICE" in v or "수입대행" in v:
                            invoice_sheet = s
                            break
                    if invoice_sheet:
                        break
                if invoice_sheet:
                    break

        if invoice_sheet is None:
            print("⚠️ 견적서 시트를 찾을 수 없어 첫 번째 시트에 버튼을 추가합니다.")
            invoice_sheet = wb.Worksheets(1)

        print(f"📋 대상 시트: {invoice_sheet.Name}")

        # 버튼 추가
        add_buttons(invoice_sheet, wb)

        # 단축키 등록 (ThisWorkbook 모듈)
        add_shortcut_code(wb)

        # 이전 테스트 잔여 시트 정리 (검수결과, DebugLog)
        cleanup_sheets(wb)

        # 저장
        wb.Save()
        print("✅ 변환 완료!")
        print(f"   📁 {output_path}")
        return True

    except Exception as e:
        print(f"❌ 변환 실패: {e}")
        import traceback
        traceback.print_exc()
        return False

    finally:
        if wb:
            try:
                wb.Close(SaveChanges=False)
            except:
                pass
        if excel:
            try:
                excel.Quit()
            except:
                pass
        # COM 해제
        time.sleep(1)


def add_buttons(sheet, wb):
    """검수 시작 / 바이어 발송용 저장 버튼 추가 — I열 Row1 영역 (확실히 화면 안)"""
    try:
        # 버튼 위치: I열(9), Row1 — Row1은 높이 69px, H~K열이 비어있어 버튼 배치 적합
        # I열 Left=958, 화면 중앙부에 확실히 보임
        btn_left = sheet.Cells(1, 9).Left  # I열 시작점

        # 버튼1: 검수 시작 (Ctrl+Shift+V)
        btn1 = sheet.Shapes.AddFormControl(0, btn_left, 5, 180, 28)
        btn1.OnAction = "modValidator.RunValidation"
        btn1.TextFrame.Characters().Text = "\uac80\uc218 \uc2dc\uc791 (Ctrl+Shift+V)"
        btn1.TextFrame.Characters().Font.Size = 10
        btn1.TextFrame.Characters().Font.Bold = True
        btn1.Name = "btnValidate"
        print("   \u2705 '\uac80\uc218 \uc2dc\uc791' \ubc84\ud2bc \ucd94\uac00 (I1 \uc601\uc5ed)")

        # 버튼2: 바이어 발송용 저장 (Ctrl+Shift+B)
        btn2 = sheet.Shapes.AddFormControl(0, btn_left, 37, 180, 28)
        btn2.OnAction = "modValidator.ExportForBuyer"
        btn2.TextFrame.Characters().Text = "\ubc14\uc774\uc5b4 \ubc1c\uc1a1\uc6a9 \uc800\uc7a5 (Ctrl+Shift+B)"
        btn2.TextFrame.Characters().Font.Size = 10
        btn2.TextFrame.Characters().Font.Bold = True
        btn2.Name = "btnExport"
        print("   \u2705 '\ubc14\uc774\uc5b4 \ubc1c\uc1a1\uc6a9' \ubc84\ud2bc \ucd94\uac00 (I1 \uc601\uc5ed)")

    except Exception as e:
        print(f"\u26a0\ufe0f \ubc84\ud2bc \ucd94\uac00 \uc2e4\ud328 (\uc218\ub3d9 \ucd94\uac00 \ud544\uc694): {e}")


def add_shortcut_code(wb):
    """ThisWorkbook 모듈에 Ctrl+Shift+V / Ctrl+Shift+B 단축키 등록 코드 삽입"""
    try:
        # ThisWorkbook 컴포넌트 찾기 — 한글 Excel에서는 이름이 다를 수 있음
        this_wb = None
        for comp in wb.VBProject.VBComponents:
            # Type 100 = vbext_ct_Document, ThisWorkbook은 Workbook 문서 모듈
            if comp.Type == 100 and comp.Properties("Name").Value == wb.CodeName:
                this_wb = comp
                break
        if this_wb is None:
            # fallback: Type 100인 컴포넌트 중 Sheet가 아닌 것
            for comp in wb.VBProject.VBComponents:
                if comp.Type == 100:
                    try:
                        # Sheet 모듈이면 .CodeName이 Sheet* 형태
                        if not comp.Name.startswith("Sheet") and "견적" not in comp.Name:
                            this_wb = comp
                            break
                    except Exception:
                        pass
        if this_wb is None:
            print("   ⚠️ ThisWorkbook 모듈을 찾을 수 없음 — 단축키 미등록")
            return

        code = (
            "Private Sub Workbook_Open()\n"
            "    Application.OnKey \"^+v\", \"modValidator.RunValidation\"\n"
            "    Application.OnKey \"^+b\", \"modValidator.ExportForBuyer\"\n"
            "End Sub\n"
            "\n"
            "Private Sub Workbook_BeforeClose(Cancel As Boolean)\n"
            "    Application.OnKey \"^+v\"\n"
            "    Application.OnKey \"^+b\"\n"
            "End Sub\n"
        )
        this_wb.CodeModule.AddFromString(code)
        print(f"   ✅ 단축키 등록 (Ctrl+Shift+V / Ctrl+Shift+B) — 모듈: {this_wb.Name}")
    except Exception as e:
        print(f"   ⚠️ 단축키 등록 실패: {e}")


def cleanup_sheets(wb):
    """이전 Python 테스트로 생성된 잔여 시트(검수결과, DebugLog) 삭제"""
    remove_names = ["검수결과", "DebugLog"]
    for s in list(wb.Worksheets):
        if s.Name in remove_names:
            try:
                s.Delete()
                print(f"   🗑️ '{s.Name}' 시트 삭제")
            except Exception:
                pass


def check_vba_trust_settings():
    """VBA 프로젝트 접근 신뢰 설정 안내"""
    print()
    print("=" * 60)
    print("⚠️ VBA 프로젝트 접근 설정이 필요합니다:")
    print("   Excel > 파일 > 옵션 > 보안 센터 > 보안 센터 설정")
    print("   > 매크로 설정 > 'VBA 프로젝트 개체 모델에 대한")
    print("   안전하게 액세스할 수 있도록 신뢰' 체크")
    print("=" * 60)
    print()


if __name__ == "__main__":
    input_file = sys.argv[1] if len(sys.argv) > 1 else DEFAULT_INPUT
    output_file = sys.argv[2] if len(sys.argv) > 2 else DEFAULT_OUTPUT

    print("=" * 50)
    print("  견적서 .xls → .xlsm 변환 도구")
    print("=" * 50)
    print()

    check_vba_trust_settings()

    success = convert_to_xlsm(input_file, output_file)

    if success:
        print()
        print("🎉 다음 단계:")
        print("   1. 견적서_검수_템플릿.xlsm 파일을 엽니다")
        print("   2. 매크로 사용 허용을 클릭합니다")
        print("   3. '검수 시작' 버튼(P1)을 클릭하거나 Ctrl+Shift+V")
        print("   4. '검수결과' 시트에서 결과를 확인합니다")
        print("   * 바이어 발송용 저장: Ctrl+Shift+B")
    else:
        print()
        print("💡 문제 해결:")
        print("   - Excel이 설치되어 있는지 확인")
        print("   - VBA 프로젝트 개체 모델 접근 신뢰 설정 확인")
        print("   - 다른 Excel 인스턴스가 열려있으면 닫기")

    sys.exit(0 if success else 1)
