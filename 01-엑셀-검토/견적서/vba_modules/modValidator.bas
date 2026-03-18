Attribute VB_Name = "modValidator"
Option Explicit

' ========================================================================
'  Purchase Invoice Validator - SE Trade
' ========================================================================

Private Const TOL_PRODUCT As Double = 0.1
Private Const TOL_RATE As Double = 5
Private Const TOL_KRW As Double = 1
Private Const SE_MARKUP As Double = 5

' Results stored as delimited strings in a Collection
' Format: "LEVEL|ITEM|RESULT|DETAIL|ROW|COL"
Private gResults As Collection
Private gWs As Worksheet
Private gHeaderRow As Long
Private gFirstProdRow As Long
Private gSubtotalRow As Long
Private gTotalGoodsRow As Long
Private gFeeAmountRow As Long
Private gFeeDetailRow As Long
Private gTotalCNYRow As Long
Private gRateRow As Long
Private gFinalKRWRow As Long
Private gBuyerInfoRow As Long

' ========================================================================
'  Main Entry
' ========================================================================
Public Sub RunValidation()
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual
    On Error GoTo ErrHandler

    Set gWs = FindInvoiceSheet()
    If gWs Is Nothing Then GoTo Cleanup

    If Not DetectLayout() Then GoTo Cleanup

    Set gResults = New Collection
    ClearPreviousColors

    CheckBuyerInfo
    CheckProductCalcs
    CheckSubtotals
    CheckFeeRate
    CheckFeeTotal
    CheckTotalCNY
    CheckExchangeRate
    CheckFinalKRW

    WriteResultSheet
    ColorCells

    Dim errCnt As Long, warnCnt As Long
    Dim itm As Variant
    For Each itm In gResults
        If Left(CStr(itm), 5) = "ERROR" Then errCnt = errCnt + 1
        If Left(CStr(itm), 4) = "WARN" Then warnCnt = warnCnt + 1
    Next itm

    Dim msg As String
    If errCnt = 0 And warnCnt = 0 Then
        msg = ChrW(9989) & " " & ChrW(44160) & ChrW(49688) & " " & ChrW(50756) & ChrW(47308) & " - " & ChrW(47784) & ChrW(46160) & " " & ChrW(54637) & ChrW(47785) & " " & ChrW(51221) & ChrW(49345) & "(OK)"
    Else
        msg = ChrW(44160) & ChrW(49688) & " " & ChrW(44208) & ChrW(44284) & ": " & ChrW(50724) & ChrW(47084) & "(ERROR) " & errCnt & " / " & ChrW(44221) & ChrW(44256) & "(WARN) " & warnCnt & vbCrLf & vbCrLf & _
              "'" & ChrW(44160) & ChrW(49688) & ChrW(44208) & ChrW(44284) & "' " & ChrW(49884) & ChrW(53944) & ChrW(50640) & ChrW(49436) & " " & ChrW(49345) & ChrW(49464) & " " & ChrW(45236) & ChrW(50857) & ChrW(51012) & " " & ChrW(54869) & ChrW(51064) & ChrW(54616) & ChrW(49464) & ChrW(50836) & "."
    End If
    MsgBox msg, vbInformation, ChrW(44204) & ChrW(51201) & ChrW(49436) & " " & ChrW(44160) & ChrW(49688)

Cleanup:
    Application.ScreenUpdating = True
    Application.Calculation = xlCalculationAutomatic
    Application.StatusBar = False
    Exit Sub

ErrHandler:
    Dim errDesc As String: errDesc = Err.Description
    Dim errNum As Long: errNum = Err.Number
    On Error Resume Next
    Dim wsErr As Worksheet
    Set wsErr = Nothing
    Set wsErr = ThisWorkbook.Worksheets("DebugLog")
    If wsErr Is Nothing Then
        Set wsErr = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        wsErr.Name = "DebugLog"
        wsErr.Cells(1, 1).Value = ChrW(49884) & ChrW(44036)   ' "시각"
        wsErr.Cells(1, 2).Value = ChrW(50724) & ChrW(47084) & ChrW(48264) & ChrW(54840)  ' "에러번호"
        wsErr.Cells(1, 3).Value = ChrW(49444) & ChrW(47749)   ' "설명"
    End If
    Dim logRow As Long: logRow = wsErr.Cells(wsErr.Rows.Count, 1).End(xlUp).Row + 1
    wsErr.Cells(logRow, 1).Value = Format(Now, "yyyy-mm-dd hh:nn:ss")
    wsErr.Cells(logRow, 2).Value = errNum
    wsErr.Cells(logRow, 3).Value = errDesc
    On Error GoTo 0
    MsgBox ChrW(44160) & ChrW(49688) & " " & ChrW(51473) & " " & ChrW(50724) & ChrW(47084) & " " & ChrW(48156) & ChrW(49373) & ":" & vbCrLf & vbCrLf & _
           ChrW(50724) & ChrW(47084) & "(Error) " & errNum & ": " & errDesc & vbCrLf & vbCrLf & _
           "'DebugLog' " & ChrW(49884) & ChrW(53944) & ChrW(50640) & " " & ChrW(49345) & ChrW(49464) & " " & ChrW(45236) & ChrW(50857) & " " & ChrW(44592) & ChrW(47197) & ChrW(46120) & ".", _
           vbCritical, ChrW(44160) & ChrW(49688) & " " & ChrW(50724) & ChrW(47084)
    Resume Cleanup
End Sub

' ========================================================================
Private Sub AddResult(Level As String, Item As String, Result As String, _
                      Detail As String, Optional ErrRow As Long = 0, Optional ErrCol As Long = 0)
    gResults.Add Level & "|" & Item & "|" & Result & "|" & Detail & "|" & ErrRow & "|" & ErrCol
End Sub

Private Function GetPart(entry As String, idx As Long) As String
    Dim parts() As String
    parts = Split(entry, "|")
    If idx <= UBound(parts) Then GetPart = parts(idx) Else GetPart = ""
End Function

' ========================================================================
'  Find Invoice Sheet
' ========================================================================
Private Function FindInvoiceSheet() As Worksheet
    Dim s As Worksheet
    For Each s In ThisWorkbook.Worksheets
        If InStr(s.Name, ChrW(44204) & ChrW(51201)) > 0 Then  ' "견적" in Unicode
            Set FindInvoiceSheet = s
            Exit Function
        End If
    Next s
    For Each s In ThisWorkbook.Worksheets
        Dim r As Long, c As Long
        For r = 1 To 5
            For c = 1 To 10
                If InStr(UCase(CStr(s.Cells(r, c).Value)), "PURCHASE INVOICE") > 0 Then
                    Set FindInvoiceSheet = s
                    Exit Function
                End If
            Next c
        Next r
    Next s
End Function

' ========================================================================
'  Detect Layout
' ========================================================================
Private Function DetectLayout() As Boolean
    Dim r As Long, v As String
    DetectLayout = False
    gHeaderRow = 0: gSubtotalRow = 0: gBuyerInfoRow = 0

    For r = 1 To 50
        v = CStr(gWs.Cells(r, 1).Value)
        If gBuyerInfoRow = 0 And InStr(v, ChrW(48148) & ChrW(51060) & ChrW(50612)) > 0 Then gBuyerInfoRow = r  ' "바이어"
        If gHeaderRow = 0 And Trim(v) = "No" Then
            gHeaderRow = r
            gFirstProdRow = r + 1
        End If

        v = CStr(gWs.Cells(r, 6).Value)
        If InStr(v, ChrW(47932) & ChrW(54408) & ChrW(44050)) > 0 Then gTotalGoodsRow = r  ' "물품값"
        If InStr(v, ChrW(49688) & ChrW(49688) & ChrW(47308)) > 0 And InStr(v, ChrW(44552) & ChrW(50529)) > 0 Then gFeeAmountRow = r  ' "수수료" + "금액"
        If InStr(v, ChrW(52509) & " " & ChrW(50948) & ChrW(50504) & ChrW(54868)) > 0 Then gTotalCNYRow = r  ' "총 위안화"
        If InStr(v, ChrW(52509) & ChrW(50948) & ChrW(50504) & ChrW(54868)) > 0 Then gTotalCNYRow = r  ' "총위안화"
        If v = ChrW(54872) & ChrW(50984) Then gRateRow = r  ' "환율"
        If InStr(v, ChrW(51077) & ChrW(44552) & ChrW(54616) & ChrW(49892)) > 0 Then gFinalKRWRow = r  ' "입금하실"
    Next r

    If gTotalGoodsRow > 0 Then gSubtotalRow = gTotalGoodsRow - 1
    If gFeeAmountRow > 0 Then gFeeDetailRow = gFeeAmountRow + 1

    If gHeaderRow > 0 And gTotalGoodsRow > 0 And gTotalCNYRow > 0 And gRateRow > 0 And gFinalKRWRow > 0 Then
        DetectLayout = True
    Else
        Dim missing As String
        If gHeaderRow = 0 Then missing = missing & vbCrLf & "  - 'No' " & ChrW(54756) & ChrW(45908) & " (" & ChrW(49345) & ChrW(54408) & " " & ChrW(47785) & ChrW(47197) & " " & ChrW(54665) & ")"
        If gTotalGoodsRow = 0 Then missing = missing & vbCrLf & "  - '" & ChrW(47932) & ChrW(54408) & ChrW(44050) & "' " & ChrW(54665)
        If gTotalCNYRow = 0 Then missing = missing & vbCrLf & "  - '" & ChrW(52509) & " " & ChrW(50948) & ChrW(50504) & ChrW(54868) & "' " & ChrW(54665)
        If gRateRow = 0 Then missing = missing & vbCrLf & "  - '" & ChrW(54872) & ChrW(50984) & "' " & ChrW(54665)
        If gFinalKRWRow = 0 Then missing = missing & vbCrLf & "  - '" & ChrW(51077) & ChrW(44552) & ChrW(54616) & ChrW(49892) & "' " & ChrW(54665)
        MsgBox ChrW(44204) & ChrW(51201) & ChrW(49436) & " " & ChrW(47112) & ChrW(51060) & ChrW(50500) & ChrW(50883) & " " & ChrW(51064) & ChrW(49885) & " " & ChrW(49892) & ChrW(54056) & ":" & vbCrLf & _
               ChrW(45796) & ChrW(51020) & " " & ChrW(54637) & ChrW(47785) & ChrW(51012) & " " & ChrW(52286) & ChrW(51012) & " " & ChrW(47803) & ChrW(54664) & ChrW(49845) & ChrW(45768) & ChrW(45796) & ":" & missing, _
               vbExclamation, ChrW(44160) & ChrW(49688) & " " & ChrW(49892) & ChrW(54056)
    End If
End Function

' ========================================================================
'  Check 1: Buyer Info  ->  바이어 정보
' ========================================================================
Private Sub CheckBuyerInfo()
    If gBuyerInfoRow = 0 Then
        AddResult "WARNING", ChrW(48148) & ChrW(51060) & ChrW(50612) & " " & ChrW(51221) & ChrW(48372) & "(Buyer Info)", ChrW(54665) & " " & ChrW(48120) & ChrW(48156) & ChrW(44204) & "(Row not found)", ""
        Exit Sub
    End If
    Dim r As Long: r = gBuyerInfoRow
    Dim buyerText As String: buyerText = CStr(gWs.Cells(r, 2).Value)

    If Len(Trim(buyerText)) < 5 Then
        AddResult "WARNING", ChrW(49345) & ChrW(54840) & "/" & ChrW(48148) & ChrW(51060) & ChrW(50612) & ChrW(47749) & "(Buyer Name)", ChrW(45572) & ChrW(46973) & "(Missing)", "", r, 2
    Else
        AddResult "OK", ChrW(48148) & ChrW(51060) & ChrW(50612) & " " & ChrW(51221) & ChrW(48372) & "(Buyer Info)", ChrW(54869) & ChrW(51064) & ChrW(46120) & "(Present)", Left(buyerText, 40)
    End If

    If Len(Trim(CStr(gWs.Cells(r, 4).Value))) = 0 Then
        AddResult "WARNING", ChrW(50672) & ChrW(46973) & ChrW(52376) & "(Contact)", ChrW(45572) & ChrW(46973) & "(Missing)", "", r, 4
    Else
        AddResult "OK", ChrW(50672) & ChrW(46973) & ChrW(52376) & "(Contact)", CStr(gWs.Cells(r, 4).Value), ""
    End If

    If Len(Trim(CStr(gWs.Cells(r, 7).Value))) = 0 Then
        AddResult "WARNING", ChrW(49569) & ChrW(44552) & ChrW(48169) & ChrW(49885) & "(Payment)", ChrW(45572) & ChrW(46973) & "(Missing)", "", r, 7
    Else
        AddResult "OK", ChrW(49569) & ChrW(44552) & ChrW(48169) & ChrW(49885) & "(Payment)", CStr(gWs.Cells(r, 7).Value), ""
    End If

    If Len(Trim(CStr(gWs.Cells(r, 9).Value))) = 0 Then
        AddResult "WARNING", ChrW(51452) & ChrW(49548) & "(Address)", ChrW(45572) & ChrW(46973) & "(Missing)", "", r, 9
    Else
        AddResult "OK", ChrW(51452) & ChrW(49548) & "(Address)", Left(CStr(gWs.Cells(r, 9).Value), 30), ""
    End If
End Sub

' ========================================================================
'  Check 2: Product Calculations  ->  제품 계산
' ========================================================================
Private Sub CheckProductCalcs()
    If gFirstProdRow = 0 Or gSubtotalRow = 0 Then Exit Sub
    Dim r As Long, pNum As Long
    For r = gFirstProdRow To gSubtotalRow - 1
        Dim qty As Variant, price As Variant, total As Variant
        qty = gWs.Cells(r, 6).Value
        price = gWs.Cells(r, 7).Value
        total = gWs.Cells(r, 9).Value
        If IsNumeric(qty) And IsNumeric(price) Then
            If CDbl(qty) > 0 And CDbl(price) > 0 Then
                pNum = pNum + 1
                Dim expected As Double: expected = CDbl(qty) * CDbl(price)
                If IsNumeric(total) And CDbl(total) > 0 Then
                    If Abs(expected - CDbl(total)) > TOL_PRODUCT Then
                        AddResult "ERROR", ChrW(51228) & ChrW(54408) & pNum & " " & ChrW(44228) & ChrW(49328) & "(Product Calc)", _
                                  Format(CDbl(total), "#,##0.##") & "<>" & Format(expected, "#,##0.##"), _
                                  ChrW(49688) & ChrW(47049) & CDbl(qty) & " x " & CDbl(price), r, 9
                    Else
                        AddResult "OK", ChrW(51228) & ChrW(54408) & pNum & " " & ChrW(44228) & ChrW(49328) & "(Product Calc)", Format(CDbl(total), "#,##0.##") & " " & ChrW(51221) & ChrW(49345) & "(OK)", ""
                    End If
                End If
            End If
        End If
    Next r
    If pNum = 0 Then AddResult "WARNING", ChrW(51228) & ChrW(54408) & "(Products)", ChrW(51228) & ChrW(54408) & " " & ChrW(54665) & " " & ChrW(50630) & ChrW(51020) & "(No rows found)", ""
End Sub

' ========================================================================
'  Check 3: Subtotals  ->  소계
' ========================================================================
Private Sub CheckSubtotals()
    If gFirstProdRow = 0 Or gSubtotalRow = 0 Then Exit Sub
    Dim r As Long
    Dim sumQty As Double, sumShip As Double, sumTotal As Double, sumLabor As Double

    For r = gFirstProdRow To gSubtotalRow - 1
        If IsNumeric(gWs.Cells(r, 6).Value) Then
            If CDbl(gWs.Cells(r, 6).Value) > 0 Then sumQty = sumQty + CDbl(gWs.Cells(r, 6).Value)
        End If
        If IsNumeric(gWs.Cells(r, 8).Value) Then
            If CDbl(gWs.Cells(r, 8).Value) > 0 Then sumShip = sumShip + CDbl(gWs.Cells(r, 8).Value)
        End If
        If IsNumeric(gWs.Cells(r, 9).Value) Then
            If CDbl(gWs.Cells(r, 9).Value) > 0 Then sumTotal = sumTotal + CDbl(gWs.Cells(r, 9).Value)
        End If
        If IsNumeric(gWs.Cells(r, 12).Value) Then
            If CDbl(gWs.Cells(r, 12).Value) > 0 Then sumLabor = sumLabor + CDbl(gWs.Cells(r, 12).Value)
        End If
    Next r

    CompareValues ChrW(49548) & ChrW(44228) & " " & ChrW(49688) & ChrW(47049) & "(Subtotal Qty)", sumQty, SafeDbl(gWs.Cells(gSubtotalRow, 6).Value), TOL_PRODUCT, gSubtotalRow, 6
    CompareValues ChrW(49548) & ChrW(44228) & " " & ChrW(50868) & ChrW(51076) & "(Subtotal Ship)", sumShip, SafeDbl(gWs.Cells(gSubtotalRow, 8).Value), TOL_PRODUCT, gSubtotalRow, 8
    CompareValues ChrW(49548) & ChrW(44228) & " " & ChrW(54633) & ChrW(44228) & "(Subtotal Total)", sumTotal, SafeDbl(gWs.Cells(gSubtotalRow, 9).Value), TOL_PRODUCT, gSubtotalRow, 9
    CompareValues ChrW(49548) & ChrW(44228) & " " & ChrW(51064) & ChrW(44148) & ChrW(48708) & "(Subtotal Labor)", sumLabor, SafeDbl(gWs.Cells(gSubtotalRow, 12).Value), TOL_PRODUCT, gSubtotalRow, 12

    If gTotalGoodsRow > 0 Then
        CompareValues ChrW(47932) & ChrW(54408) & ChrW(44050) & " " & ChrW(54633) & ChrW(44228) & "(Goods Total)", SafeDbl(gWs.Cells(gSubtotalRow, 9).Value), _
                      SafeDbl(gWs.Cells(gTotalGoodsRow, 9).Value), TOL_PRODUCT, gTotalGoodsRow, 9
    End If

    If gFeeDetailRow > 0 Then
        CompareValues ChrW(50868) & ChrW(51076) & " " & ChrW(51068) & ChrW(52824) & "(Ship Match)", SafeDbl(gWs.Cells(gSubtotalRow, 8).Value), _
                      SafeDbl(gWs.Cells(gFeeDetailRow, 8).Value), TOL_PRODUCT, gFeeDetailRow, 8
        CompareValues ChrW(51064) & ChrW(44148) & ChrW(48708) & " " & ChrW(51068) & ChrW(52824) & "(Labor Match)", SafeDbl(gWs.Cells(gSubtotalRow, 12).Value), _
                      SafeDbl(gWs.Cells(gFeeDetailRow, 7).Value), TOL_PRODUCT, gFeeDetailRow, 7
    End If
End Sub

' ========================================================================
'  Check 4: Fee Rate  ->  수수료율
' ========================================================================
Private Sub CheckFeeRate()
    If gTotalGoodsRow = 0 Or gRateRow = 0 Or gFeeDetailRow = 0 Then Exit Sub

    Dim goodsTotal As Double: goodsTotal = SafeDbl(gWs.Cells(gTotalGoodsRow, 9).Value)
    Dim rate As Double: rate = SafeDbl(gWs.Cells(gRateRow, 9).Value)
    Dim feeAmt As Double: feeAmt = SafeDbl(gWs.Cells(gFeeDetailRow, 6).Value)

    If goodsTotal = 0 Or rate = 0 Then Exit Sub

    Dim krwValue As Double: krwValue = goodsTotal * rate
    Dim feeRate As Double
    If krwValue <= 4990000 Then feeRate = 0.09
    If krwValue > 4990000 And krwValue <= 9990000 Then feeRate = 0.08
    If krwValue > 9990000 And krwValue <= 19900000 Then feeRate = 0.07
    If krwValue > 19900000 And krwValue <= 29990000 Then feeRate = 0.06
    If krwValue > 29990000 Then feeRate = 0.05

    Dim expectedFee As Double: expectedFee = goodsTotal * feeRate
    If Abs(expectedFee - feeAmt) > TOL_PRODUCT Then
        AddResult "WARNING", ChrW(49688) & ChrW(49688) & ChrW(47308) & ChrW(50984) & "(Fee Rate)", _
                  Format(feeAmt, "#,##0.##") & " vs " & Format(expectedFee, "#,##0.##"), _
                  Format(krwValue, "#,##0") & ChrW(50896) & " -> " & Format(feeRate * 100, "0") & "%", gFeeDetailRow, 6
    Else
        AddResult "OK", ChrW(49688) & ChrW(49688) & ChrW(47308) & ChrW(50984) & "(Fee Rate)", Format(feeRate * 100, "0") & "% " & ChrW(51221) & ChrW(49345) & "(OK)", Format(krwValue, "#,##0") & ChrW(50896)
    End If
End Sub

' ========================================================================
'  Check 5: Fee Total  ->  수수료 합계
' ========================================================================
Private Sub CheckFeeTotal()
    If gFeeAmountRow = 0 Or gFeeDetailRow = 0 Then Exit Sub
    Dim fee As Double: fee = SafeDbl(gWs.Cells(gFeeDetailRow, 6).Value)
    Dim labor As Double: labor = SafeDbl(gWs.Cells(gFeeDetailRow, 7).Value)
    Dim ship As Double: ship = SafeDbl(gWs.Cells(gFeeDetailRow, 8).Value)
    Dim feeTotal As Double: feeTotal = SafeDbl(gWs.Cells(gFeeAmountRow, 9).Value)
    CompareValues ChrW(49688) & ChrW(49688) & ChrW(47308) & " " & ChrW(54633) & ChrW(44228) & "(Fee Total)", fee + labor + ship, feeTotal, TOL_PRODUCT, gFeeAmountRow, 9
End Sub

' ========================================================================
'  Check 6: Total CNY  ->  총 위안화
' ========================================================================
Private Sub CheckTotalCNY()
    If gTotalGoodsRow = 0 Or gFeeAmountRow = 0 Or gTotalCNYRow = 0 Then Exit Sub
    Dim goods As Double: goods = SafeDbl(gWs.Cells(gTotalGoodsRow, 9).Value)
    Dim feeTotal As Double: feeTotal = SafeDbl(gWs.Cells(gFeeAmountRow, 9).Value)
    Dim totalCNY As Double: totalCNY = SafeDbl(gWs.Cells(gTotalCNYRow, 9).Value)
    CompareValues ChrW(52509) & " " & ChrW(50948) & ChrW(50504) & ChrW(54868) & "(Total CNY)", goods + feeTotal, totalCNY, TOL_PRODUCT, gTotalCNYRow, 9
End Sub

' ========================================================================
'  Check 7: Exchange Rate  ->  환율
' ========================================================================
Private Sub CheckExchangeRate()
    If gRateRow = 0 Then Exit Sub
    Dim contractRate As Double: contractRate = SafeDbl(gWs.Cells(gRateRow, 9).Value)
    If contractRate = 0 Then Exit Sub

    Dim actualRate As Double: actualRate = FetchRate()
    If actualRate = 0 Then
        AddResult "WARNING", ChrW(54872) & ChrW(50984) & "(Exchange Rate)", ChrW(51312) & ChrW(54924) & " " & ChrW(49892) & ChrW(54056) & "(Fetch failed)", ChrW(49688) & ChrW(46041) & " " & ChrW(54869) & ChrW(51064) & " " & ChrW(54596) & ChrW(50836) & "(Manual check)"
        Exit Sub
    End If

    Dim diff As Double: diff = Abs(contractRate - actualRate)
    If diff > TOL_RATE Then
        AddResult "WARNING", ChrW(54872) & ChrW(50984) & "(Exchange Rate)", _
                  Format(contractRate, "#,##0.00") & " vs " & Format(actualRate, "#,##0.00"), _
                  ChrW(52264) & ChrW(51060) & "(Diff) " & Format(diff, "#,##0.00"), gRateRow, 9
    Else
        AddResult "OK", ChrW(54872) & ChrW(50984) & "(Exchange Rate)", Format(contractRate, "#,##0.00") & " " & ChrW(51221) & ChrW(49345) & "(OK)", _
                  ChrW(52280) & ChrW(44256) & "(Ref): " & Format(actualRate, "#,##0.00")
    End If
End Sub

' ========================================================================
'  Check 8: Final KRW  ->  최종 원화
' ========================================================================
Private Sub CheckFinalKRW()
    If gTotalCNYRow = 0 Or gRateRow = 0 Or gFinalKRWRow = 0 Then Exit Sub
    Dim totalCNY As Double: totalCNY = SafeDbl(gWs.Cells(gTotalCNYRow, 9).Value)
    Dim rate As Double: rate = SafeDbl(gWs.Cells(gRateRow, 9).Value)
    Dim finalKRW As Double: finalKRW = SafeDbl(gWs.Cells(gFinalKRWRow, 9).Value)
    Dim expected As Double: expected = totalCNY * rate

    If Abs(expected - finalKRW) > TOL_KRW Then
        AddResult "ERROR", ChrW(52572) & ChrW(51333) & " " & ChrW(50896) & ChrW(54868) & "(Final KRW)", _
                  Format(finalKRW, "#,##0") & "<>" & Format(expected, "#,##0"), _
                  Format(totalCNY, "#,##0.##") & " x " & Format(rate, "#,##0.00"), gFinalKRWRow, 9
    Else
        AddResult "OK", ChrW(52572) & ChrW(51333) & " " & ChrW(50896) & ChrW(54868) & "(Final KRW)", Format(finalKRW, "#,##0") & " " & ChrW(51221) & ChrW(49345) & "(OK)", ""
    End If
End Sub

' ========================================================================
'  Exchange Rate Fetch (Server -> Naver fallback)
' ========================================================================
Public Function FetchRate() As Double
    FetchRate = FetchRateFromServer()
    If FetchRate > 0 Then Exit Function
    FetchRate = FetchRateFromNaver()
End Function

Private Function FetchRateFromServer() As Double
    On Error GoTo Fail
    FetchRateFromServer = 0
    Dim http As Object
    Set http = CreateObject("MSXML2.ServerXMLHTTP")
    http.setTimeouts 3000, 3000, 3000, 5000
    http.Open "GET", "http://localhost:8000/api/exchange_rate", False
    http.send
    If http.Status = 200 Then
        Dim seRate As Double: seRate = ExtractJsonNumber(http.responseText, "se_rate")
        If seRate > 0 Then FetchRateFromServer = seRate: Exit Function
        Dim cnyRate As Double: cnyRate = ExtractJsonNumber(http.responseText, "cny")
        If cnyRate > 0 Then FetchRateFromServer = cnyRate + SE_MARKUP
    End If
    Exit Function
Fail:
    FetchRateFromServer = 0
End Function

Private Function FetchRateFromNaver() As Double
    On Error GoTo Fail
    FetchRateFromNaver = 0
    Dim http As Object
    Set http = CreateObject("MSXML2.ServerXMLHTTP")
    http.setTimeouts 3000, 3000, 3000, 5000
    http.Open "GET", "https://finance.naver.com/marketindex/exchangeDailyTable.nhn?marketindexCd=FX_CNYKRW", False
    http.setRequestHeader "User-Agent", "Mozilla/5.0"
    http.send
    If http.Status = 200 Then
        Dim html As String: html = http.responseText
        Dim pos As Long: pos = InStr(html, "class=""num""")
        If pos > 0 Then
            pos = InStr(pos, html, ">")
            If pos > 0 Then
                Dim numStr As String, i As Long
                For i = pos + 1 To pos + 20
                    Dim ch As String: ch = Mid(html, i, 1)
                    If ch = "<" Then Exit For
                    If ch <> "," And ch <> " " Then numStr = numStr & ch
                Next i
                If IsNumeric(numStr) Then FetchRateFromNaver = CDbl(numStr) + SE_MARKUP
            End If
        End If
    End If
    Exit Function
Fail:
    FetchRateFromNaver = 0
End Function

Private Function ExtractJsonNumber(json As String, key As String) As Double
    On Error GoTo Fail
    ExtractJsonNumber = 0
    Dim pos As Long: pos = InStr(json, """" & key & """")
    If pos = 0 Then Exit Function
    pos = InStr(pos, json, ":")
    If pos = 0 Then Exit Function
    Dim numStr As String, i As Long
    For i = pos + 1 To pos + 20
        Dim ch As String: ch = Mid(json, i, 1)
        If ch = "," Or ch = "}" Then Exit For
        If ch <> " " And ch <> """" Then numStr = numStr & ch
    Next i
    If IsNumeric(numStr) Then ExtractJsonNumber = CDbl(numStr)
    Exit Function
Fail:
    ExtractJsonNumber = 0
End Function

' ========================================================================
'  Helpers
' ========================================================================
Private Sub CompareValues(ItemName As String, expected As Double, actual As Double, _
                          tolerance As Double, ErrRow As Long, ErrCol As Long)
    If Abs(expected - actual) > tolerance Then
        AddResult "ERROR", ItemName, _
                  Format(actual, "#,##0.##") & "<>" & Format(expected, "#,##0.##"), _
                  ChrW(52264) & ChrW(51060) & "(Diff):" & Format(Abs(expected - actual), "#,##0.##"), ErrRow, ErrCol
    Else
        AddResult "OK", ItemName, Format(actual, "#,##0.##") & " " & ChrW(51221) & ChrW(49345) & "(OK)", ""
    End If
End Sub

Private Function SafeDbl(v As Variant) As Double
    If IsNumeric(v) Then SafeDbl = CDbl(v) Else SafeDbl = 0
End Function

' ========================================================================
'  Clear previous highlight colors
' ========================================================================
Private Sub ClearPreviousColors()
    If gWs Is Nothing Then Exit Sub
    Dim lastRow As Long: lastRow = gFinalKRWRow + 2
    If lastRow < 30 Then lastRow = 30
    gWs.Range(gWs.Cells(1, 1), gWs.Cells(lastRow, 15)).Interior.ColorIndex = xlNone
End Sub

' ========================================================================
'  Color error/warning cells on original sheet
' ========================================================================
Private Sub ColorCells()
    Dim itm As Variant
    For Each itm In gResults
        Dim entry As String: entry = CStr(itm)
        Dim parts() As String: parts = Split(entry, "|")
        If UBound(parts) >= 5 Then
            Dim Level As String: Level = parts(0)
            Dim ErrRow As Long: ErrRow = CLng(parts(4))
            Dim ErrCol As Long: ErrCol = CLng(parts(5))
            If ErrRow > 0 And ErrCol > 0 Then
                If Level = "ERROR" Then
                    gWs.Cells(ErrRow, ErrCol).Interior.Color = RGB(255, 200, 200)
                ElseIf Left(Level, 4) = "WARN" Then
                    gWs.Cells(ErrRow, ErrCol).Interior.Color = RGB(255, 255, 200)
                End If
            End If
        End If
    Next itm
End Sub

' ========================================================================
'  Write Results Sheet  ->  검수결과 시트 작성
' ========================================================================
Private Sub WriteResultSheet()
    On Error Resume Next
    Application.DisplayAlerts = False
    ThisWorkbook.Worksheets(ChrW(44160) & ChrW(49688) & ChrW(44208) & ChrW(44284)).Delete  ' "검수결과"
    Application.DisplayAlerts = True
    On Error GoTo 0

    Dim wsR As Worksheet
    Set wsR = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
    wsR.Name = ChrW(44160) & ChrW(49688) & ChrW(44208) & ChrW(44284)  ' "검수결과"

    wsR.Cells(1, 1).Value = ChrW(44204) & ChrW(51201) & ChrW(49436) & " " & ChrW(44160) & ChrW(49688) & " " & ChrW(44208) & ChrW(44284) & "(Validation Results)"
    wsR.Cells(1, 1).Font.Size = 14
    wsR.Cells(1, 1).Font.Bold = True
    wsR.Cells(2, 1).Value = ChrW(44160) & ChrW(49688) & ChrW(51068) & ChrW(49884) & "(Date): " & Format(Now, "yyyy-mm-dd hh:nn")

    ' Invoice No
    Dim invNo As String
    Dim r As Long, c As Long
    For r = 1 To gHeaderRow
        For c = 1 To 10
            Dim cv As String: cv = CStr(gWs.Cells(r, c).Value)
            If InStr(cv, "Invoice No") > 0 Or InStr(cv, "Invoice no") > 0 Then
                Dim colonPos As Long: colonPos = InStr(cv, ":")
                If colonPos > 0 Then invNo = Trim(Mid(cv, colonPos + 1))
            End If
        Next c
    Next r
    wsR.Cells(3, 1).Value = ChrW(49569) & ChrW(47448) & ChrW(48264) & ChrW(54840) & "(Invoice No): " & IIf(Len(invNo) > 0, invNo, ChrW(50630) & ChrW(51020) & "(N/A)")

    ' Exchange rate
    Dim fetchedRate As Double: fetchedRate = FetchRate()
    If fetchedRate > 0 Then
        wsR.Cells(4, 1).Value = ChrW(52280) & ChrW(44256) & ChrW(54872) & ChrW(50984) & "(Ref Rate): " & Format(fetchedRate, "#,##0.00") & " (SE+" & ChrW(47560) & ChrW(53356) & ")"
    Else
        wsR.Cells(4, 1).Value = ChrW(52280) & ChrW(44256) & ChrW(54872) & ChrW(50984) & "(Ref Rate): " & ChrW(51312) & ChrW(54924) & " " & ChrW(49892) & ChrW(54056) & "(fetch failed)"
    End If

    wsR.Cells(5, 1).Value = String(60, "-")

    ' Header
    wsR.Cells(6, 1).Value = ChrW(46321) & ChrW(44553) & "(Level)"
    wsR.Cells(6, 2).Value = ChrW(54637) & ChrW(47785) & "(Item)"
    wsR.Cells(6, 3).Value = ChrW(44208) & ChrW(44284) & "(Result)"
    wsR.Cells(6, 4).Value = ChrW(49345) & ChrW(49464) & "(Detail)"
    wsR.Range(wsR.Cells(6, 1), wsR.Cells(6, 4)).Font.Bold = True
    wsR.Range(wsR.Cells(6, 1), wsR.Cells(6, 4)).Interior.Color = RGB(200, 200, 200)

    ' Results
    Dim outRow As Long: outRow = 7
    Dim errCnt As Long, warnCnt As Long
    Dim itm As Variant
    For Each itm In gResults
        Dim entry As String: entry = CStr(itm)
        Dim parts() As String: parts = Split(entry, "|")
        Dim lvl As String: lvl = parts(0)

        If lvl = "ERROR" Then
            wsR.Cells(outRow, 1).Value = ChrW(10060) & " " & ChrW(50724) & ChrW(47084) & "(ERROR)"
            wsR.Cells(outRow, 1).Font.Color = RGB(200, 0, 0)
            wsR.Range(wsR.Cells(outRow, 1), wsR.Cells(outRow, 4)).Interior.Color = RGB(255, 230, 230)
            errCnt = errCnt + 1
        ElseIf Left(lvl, 4) = "WARN" Then
            wsR.Cells(outRow, 1).Value = ChrW(9888) & " " & ChrW(44221) & ChrW(44256) & "(WARN)"
            wsR.Cells(outRow, 1).Font.Color = RGB(180, 130, 0)
            wsR.Range(wsR.Cells(outRow, 1), wsR.Cells(outRow, 4)).Interior.Color = RGB(255, 255, 230)
            warnCnt = warnCnt + 1
        Else
            wsR.Cells(outRow, 1).Value = ChrW(9989) & " " & ChrW(51221) & ChrW(49345) & "(OK)"
            wsR.Cells(outRow, 1).Font.Color = RGB(0, 128, 0)
        End If

        If UBound(parts) >= 1 Then wsR.Cells(outRow, 2).Value = parts(1)
        If UBound(parts) >= 2 Then wsR.Cells(outRow, 3).Value = parts(2)
        If UBound(parts) >= 3 Then wsR.Cells(outRow, 4).Value = parts(3)
        outRow = outRow + 1
    Next itm

    ' Summary
    outRow = outRow + 1
    wsR.Cells(outRow, 1).Value = String(60, "-")
    outRow = outRow + 1
    If errCnt = 0 And warnCnt = 0 Then
        wsR.Cells(outRow, 1).Value = ChrW(53685) & ChrW(44284) & "(PASS) - " & ChrW(47784) & ChrW(46160) & " " & ChrW(44160) & ChrW(49688) & " " & ChrW(51221) & ChrW(49345)
        wsR.Cells(outRow, 1).Font.Color = RGB(0, 128, 0)
    Else
        wsR.Cells(outRow, 1).Value = ChrW(44208) & ChrW(44284) & ": " & ChrW(50724) & ChrW(47084) & "(ERROR) " & errCnt & " / " & ChrW(44221) & ChrW(44256) & "(WARN) " & warnCnt
        If errCnt > 0 Then
            wsR.Cells(outRow, 1).Font.Color = RGB(200, 0, 0)
        Else
            wsR.Cells(outRow, 1).Font.Color = RGB(180, 130, 0)
        End If
    End If
    wsR.Cells(outRow, 1).Font.Bold = True
    wsR.Cells(outRow, 1).Font.Size = 12

    wsR.Columns(1).ColumnWidth = 16
    wsR.Columns(2).ColumnWidth = 28
    wsR.Columns(3).ColumnWidth = 35
    wsR.Columns(4).ColumnWidth = 50
End Sub

' ========================================================================
'  Export for Buyer (clean .xlsx without macros)
' ========================================================================
Public Sub ExportForBuyer()
    On Error GoTo ErrHandler

    Set gWs = FindInvoiceSheet()
    If gWs Is Nothing Then
        MsgBox ChrW(44204) & ChrW(51201) & ChrW(49436) & " " & ChrW(49884) & ChrW(53944) & ChrW(47484) & " " & ChrW(52286) & ChrW(51012) & " " & ChrW(47803) & ChrW(54664) & ChrW(49845) & ChrW(45768) & ChrW(45796) & ".", vbExclamation
        Exit Sub
    End If

    Dim invNo As String
    Dim r As Long, c As Long
    For r = 1 To 5
        For c = 1 To 10
            Dim cv As String: cv = CStr(gWs.Cells(r, c).Value)
            If InStr(cv, "Invoice No") > 0 Then
                Dim colonPos As Long: colonPos = InStr(cv, ":")
                If colonPos > 0 Then invNo = Trim(Mid(cv, colonPos + 1))
            End If
        Next c
    Next r
    If Len(invNo) = 0 Then invNo = "Invoice"

    Dim savePath As String
    savePath = ThisWorkbook.Path & "\" & invNo & "_" & ChrW(44204) & ChrW(51201) & ChrW(49436) & ".xlsx"

    Application.ScreenUpdating = False
    Application.DisplayAlerts = False

    ThisWorkbook.Sheets.Copy
    Dim wbNew As Workbook: Set wbNew = ActiveWorkbook

    ' Delete validation result sheet
    Dim s As Worksheet
    For Each s In wbNew.Worksheets
        If s.Name = ChrW(44160) & ChrW(49688) & ChrW(44208) & ChrW(44284) Then
            s.Delete
            Exit For
        End If
    Next s

    ' Clear highlight colors
    For Each s In wbNew.Worksheets
        On Error Resume Next
        s.Cells.Interior.ColorIndex = xlNone
        On Error GoTo 0
    Next s

    wbNew.SaveAs savePath, 51  ' xlOpenXMLWorkbook = 51
    wbNew.Close False

    Application.DisplayAlerts = True
    Application.ScreenUpdating = True

    MsgBox ChrW(51200) & ChrW(51109) & " " & ChrW(50756) & ChrW(47308) & ": " & savePath, vbInformation, ChrW(48148) & ChrW(51060) & ChrW(50612) & " " & ChrW(48156) & ChrW(49569) & ChrW(50857)
    Exit Sub

ErrHandler:
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    MsgBox ChrW(48148) & ChrW(51060) & ChrW(50612) & ChrW(50857) & " " & ChrW(51200) & ChrW(51109) & " " & ChrW(49892) & ChrW(54056) & ":" & vbCrLf & Err.Description, vbCritical
End Sub
