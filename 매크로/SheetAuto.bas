Attribute VB_Name = "SheetAuto"
'==========================================================================
' 아산 시트관리팀 - 일일재고 / 과부족 자동화 매크로 (1단계)
'
'  [1] 새 날짜 시트 만들기   : 일일재고현황 파일에 다음 날짜 시트 생성
'                               (시작재고 = 전날 금일재고, 입고/출고/반출 칸 비움)
'  [2] 계획·재고 불러오기    : 과부족 파일에
'                               - RPS 생산계획(D0~D12)  -> 고객사계획 위쪽(2~310행)
'                               - 28일 계획(D12~D27)    -> 고객사계획 아래쪽(401~734행)
'                               - 일일재고 금일재고      -> 재고현황 시트
'  [3] 음영·소요량 표시      : 과부족 마이너스 칸 빨간 음영 + 소요량요약 시트
'
'  * 매크로는 파일을 저장하지 않습니다. 결과를 확인한 뒤 직접 저장하세요.
'  * 확인이 필요한 항목은 이 파일의 [작업기록] 시트에 남습니다.
'==========================================================================
Option Explicit

Private Const SH_SET As String = "설정"
Private Const SH_LOG As String = "작업기록"

' 일일재고현황 열 위치
Private Const COL_START As Long = 9      ' I  시작재고 (I:L)
Private Const COL_IN As Long = 13        ' M  금일입고 (M:P)
Private Const COL_INPUT_END As Long = 24 ' X  금일반출 끝 (M:X 입력칸)
Private Const COL_END As Long = 25       ' Y  금일재고 (Y:AB)

' 고객사계획 시트 영역
Private Const RPS_FIRST As Long = 2
Private Const RPS_LAST As Long = 310     ' 이 아래(311행~)는 비정규/CKD 수기 입력 영역
Private Const BLK_FIRST As Long = 401
Private Const BLK_LAST As Long = 734     ' 735행~ 평균실적 영역

Private gSilent As Boolean
Private gLogRow As Long

'--------------------------------------------------------------------------
' 처음 한 번: 설정 시트와 버튼 만들기
'--------------------------------------------------------------------------
Public Sub Setup()
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(SH_SET)
    On Error GoTo 0
    If ws Is Nothing Then
        Set ws = ThisWorkbook.Worksheets.Add(Before:=ThisWorkbook.Worksheets(1))
        ws.Name = SH_SET
    End If
    ws.Cells.Clear
    ws.Range("A1").Value = "아산 시트관리팀 자동화 (1단계)"
    ws.Range("A1").Font.Size = 16: ws.Range("A1").Font.Bold = True
    ws.Range("A3").Value = "일일재고현황 파일"
    ws.Range("A4").Value = "과부족현황 파일"
    ws.Range("A5").Value = "RPS 생산계획 파일 (생산계획 시트)"
    ws.Range("A6").Value = "자동차 생산계획 파일 (28일 계획 시트)"
    ws.Range("A3:A6").Font.Bold = True
    ws.Range("B3:B6").Interior.Color = RGB(242, 242, 242)
    ws.Range("A8").Value = "※ B열 경로가 비어 있거나 파일이 없으면 실행할 때 파일을 고르는 창이 뜹니다."
    ws.Range("A9").Value = "※ 매크로는 파일을 저장하지 않습니다. 결과 확인 후 직접 저장하세요."
    ws.Range("A10").Value = "※ 28일 계획 규칙: 1열=Code Serial 120, 2·3열=122 한 줄만 사용, 차종(GZ·HC 등)은 합산"
    ws.Columns("A").ColumnWidth = 38
    ws.Columns("B").ColumnWidth = 90

    Dim specs, i As Long, btn As Object, top As Double
    specs = Array( _
        Array("① 새 날짜 시트 만들기", "SheetAuto.MakeNewDaySheet"), _
        Array("② 계획·재고 불러오기", "SheetAuto.LoadPlanAndStock"), _
        Array("③ 음영·소요량 표시", "SheetAuto.ShadeAndSummary"), _
        Array("파일 경로 다시 고르기", "SheetAuto.ChooseFiles"))
    For Each btn In ws.Buttons: btn.Delete: Next btn
    top = ws.Range("A12").Top
    For i = 0 To UBound(specs)
        Set btn = ws.Buttons.Add(ws.Range("A12").Left, top + i * 36, 240, 30)
        btn.Caption = specs(i)(0)
        btn.OnAction = specs(i)(1)
        btn.Font.Size = 11
    Next i
    GetLogSheet
    ws.Activate
    MsgBox "설정 시트와 버튼을 만들었습니다." & vbCrLf & "이 파일을 '매크로 사용 통합 문서(*.xlsm)'로 저장하세요.", vbInformation
End Sub

Public Sub ChooseFiles()
    Dim i As Long
    For i = 3 To 6
        SettingsSheet.Cells(i, 2).Value = ""
        GetPath i
    Next i
End Sub

'--------------------------------------------------------------------------
' 테스트용(대화상자 없이 실행)
'--------------------------------------------------------------------------
Public Sub RunSilent(ByVal which As String, Optional ByVal arg As String = "")
    gSilent = True
    Select Case which
        Case "newday": MakeNewDaySheet arg
        Case "load": LoadPlanAndStock arg
        Case "shade": ShadeAndSummary
    End Select
    gSilent = False
End Sub

'==========================================================================
' [1] 새 날짜 시트 만들기
'==========================================================================
Public Sub MakeNewDaySheet(Optional ByVal newName As String = "")
    Dim wb As Workbook, src As Worksheet, dst As Worksheet
    Dim srcDate As Date, newDate As Date, s As String
    Dim blocks As Collection, rr As Variant, r As Long, c As Long
    Dim sumPrevEnd As Double, sumNewStart As Double, nRows As Long, nCleared As Long, nSkipFx As Long

    On Error GoTo Fail
    StartLog "① 새 날짜 시트 만들기"
    Set wb = OpenBook(3, False)
    If wb Is Nothing Then Exit Sub

    Set src = LatestDaySheet(wb, srcDate)
    If src Is Nothing Then Err.Raise vbObjectError + 1, , "'MM-DD' 형식의 날짜 시트를 찾지 못했습니다."

    newDate = NextWorkday(srcDate)
    If newName = "" Then
        s = Format(newDate, "mm-dd")
        If Not gSilent Then
            s = InputBox("가장 최근 시트: " & src.Name & vbCrLf & vbCrLf & _
                         "새로 만들 시트 이름(MM-DD)을 확인하세요." & vbCrLf & "(토·일은 건너뛰고 다음 근무일로 제안합니다)", _
                         "새 날짜 시트", s)
            If s = "" Then WriteLog "취소됨": Exit Sub
        End If
        newName = s
    End If
    If Not (newName Like "##-##") Then Err.Raise vbObjectError + 2, , "시트 이름은 MM-DD 형식이어야 합니다: " & newName
    If SheetExists(wb, newName) Then Err.Raise vbObjectError + 3, , "이미 같은 이름의 시트가 있습니다: " & newName

    SpeedUp True
    src.Copy Before:=wb.Worksheets(1)
    Set dst = wb.Worksheets(1)
    dst.Name = newName

    Set blocks = DataRows(src)
    For Each rr In blocks
        r = rr
        nRows = nRows + 1
        For c = 0 To 3
            ' 시작재고 = 전날 금일재고
            If dst.Cells(r, COL_START + c).HasFormula Then
                nSkipFx = nSkipFx + 1
            Else
                If IsEmpty(src.Cells(r, COL_END + c).Value) Then
                    dst.Cells(r, COL_START + c).ClearContents
                Else
                    dst.Cells(r, COL_START + c).Value = src.Cells(r, COL_END + c).Value
                End If
            End If
            sumPrevEnd = sumPrevEnd + Num(src.Cells(r, COL_END + c).Value)
            sumNewStart = sumNewStart + Num(dst.Cells(r, COL_START + c).Value)
        Next c
        ' 입고/출고/반출 입력칸 비우기 (수식은 그대로)
        For c = COL_IN To COL_INPUT_END
            If Not dst.Cells(r, c).HasFormula Then
                If Not IsEmpty(dst.Cells(r, c).Value) Then dst.Cells(r, c).ClearContents: nCleared = nCleared + 1
            End If
        Next c
    Next rr
    dst.Calculate
    SpeedUp False

    WriteLog "원본 시트: " & src.Name & "  →  새 시트: " & dst.Name
    WriteLog "처리한 품목 행: " & nRows & "행,  비운 입고/출고/반출 칸: " & nCleared & "칸"
    WriteLog "대조: 전날 금일재고 합계 " & Format(sumPrevEnd, "#,##0") & "  /  새 시작재고 합계 " & Format(sumNewStart, "#,##0") & _
        IIf(Abs(sumPrevEnd - sumNewStart) < 0.001, "  → 일치", "  → 불일치! 확인 필요")
    If nSkipFx > 0 Then WriteLog "확인 필요: 시작재고 칸에 수식이 있어 건드리지 않은 칸 " & nSkipFx & "개"
    WriteLog "※ 파일은 저장하지 않았습니다. 입고·출고를 입력한 뒤 저장하세요."
    dst.Activate
    Done "새 시트 '" & dst.Name & "'를 만들었습니다."
    Exit Sub
Fail:
    SpeedUp False
    Failed
End Sub

'==========================================================================
' [2] 계획·재고 불러오기
'==========================================================================
Public Sub LoadPlanAndStock(Optional ByVal daySheetName As String = "")
    Dim wbG As Workbook, wbD As Workbook, wbR As Workbook, wbP As Workbook
    Dim wsPlan As Worksheet, wsStock As Worksheet, wsDay As Worksheet
    Dim dayDate As Date

    On Error GoTo Fail
    StartLog "② 계획·재고 불러오기"
    Set wbG = OpenBook(4, False): If wbG Is Nothing Then Exit Sub
    Set wbR = OpenBook(5, True): If wbR Is Nothing Then Exit Sub
    Set wbP = OpenBook(6, True): If wbP Is Nothing Then Exit Sub
    Set wbD = OpenBook(3, True): If wbD Is Nothing Then Exit Sub

    Set wsPlan = wbG.Worksheets("고객사계획")
    Set wsStock = wbG.Worksheets("재고현황")
    If daySheetName = "" Then
        Set wsDay = LatestDaySheet(wbD, dayDate)
    Else
        Set wsDay = wbD.Worksheets(daySheetName)
        dayDate = SheetDate(wsDay.Name, Date)
    End If
    If wsDay Is Nothing Then Err.Raise vbObjectError + 1, , "일일재고현황에서 날짜 시트를 찾지 못했습니다."
    If Not gSilent Then
        If MsgBox("다음 내용을 과부족 파일에 불러옵니다." & vbCrLf & vbCrLf & _
                  "· RPS 생산계획 → 고객사계획 2~" & RPS_LAST & "행" & vbCrLf & _
                  "· 28일 계획 → 고객사계획 " & BLK_FIRST & "~" & BLK_LAST & "행" & vbCrLf & _
                  "· 일일재고 [" & wsDay.Name & "] 금일재고 → 재고현황" & vbCrLf & vbCrLf & "진행할까요?", _
                  vbQuestion + vbOKCancel) <> vbOK Then WriteLog "취소됨": Exit Sub
    End If

    SpeedUp True
    LoadRps wbR, wsPlan
    Load28 wbP, wsPlan
    LoadStock wsDay, wsStock, dayDate, wbG
    wbG.Application.Calculate
    SpeedUp False
    WriteLog "※ 파일은 저장하지 않았습니다. '생산'(입고예정) 칸과 날짜를 확인한 뒤 저장하세요."
    wsStock.Parent.Worksheets("1열").Activate
    Done "계획과 재고를 불러왔습니다. 작업기록 시트에서 대조 결과를 확인하세요."
    Exit Sub
Fail:
    SpeedUp False
    Failed
End Sub

' RPS 생산계획 -> 고객사계획 A2:BR
Private Sub LoadRps(wbR As Workbook, wsPlan As Worksheet)
    Dim src As Worksheet, lastR As Long, n As Long, data As Variant
    Dim srcSum As Double, dstSum As Double, r As Long, rng As Range
    Set src = wbR.Worksheets("생산계획")
    lastR = src.Cells(src.Rows.Count, 3).End(xlUp).Row
    n = lastR - 1
    If n < 1 Then Err.Raise vbObjectError + 10, , "RPS 파일의 생산계획 시트가 비어 있습니다."
    If n > RPS_LAST - RPS_FIRST + 1 Then Err.Raise vbObjectError + 11, , _
        "RPS 행 수(" & n & ")가 고객사계획 영역(2~" & RPS_LAST & "행)보다 많습니다. 담당자 확인이 필요합니다."
    data = src.Range(src.Cells(2, 1), src.Cells(lastR, 70)).Value

    ' 기존 값(수식 제외) 지우기
    Set rng = wsPlan.Range(wsPlan.Cells(RPS_FIRST, 1), wsPlan.Cells(RPS_LAST, 70))
    On Error Resume Next
    rng.SpecialCells(xlCellTypeConstants).ClearContents
    On Error GoTo 0
    wsPlan.Cells(RPS_FIRST, 1).Resize(n, 70).Value = data

    For r = 2 To lastR: srcSum = srcSum + Num(src.Cells(r, 17).Value) + Num(src.Cells(r, 28).Value): Next r
    For r = RPS_FIRST To RPS_FIRST + n - 1: dstSum = dstSum + Num(wsPlan.Cells(r, 17).Value) + Num(wsPlan.Cells(r, 28).Value): Next r
    WriteLog "RPS 생산계획: " & n & "행 붙여넣음 (" & wbR.Name & ")"
    WriteLog "   대조: D0+D1 합계 원본 " & Format(srcSum, "#,##0") & " / 붙여넣은 값 " & Format(dstSum, "#,##0") & _
        IIf(srcSum = dstSum, "  → 일치", "  → 불일치! 확인 필요")
End Sub

' 28일 계획 -> 고객사계획 401~734행 (열별 Code Serial 1개, 차종 합산)
Private Sub Load28(wbP As Workbook, wsPlan As Worksheet)
    Dim src As Worksheet, lastR As Long, r As Long, k As Long, alc As String, yeol As String, ser As String
    Dim dict As Object, order As Collection, rec As Variant, v As Variant, key As Variant
    Dim nUsed As Long, nSkip As Long, srcSum As Double, dstSum As Double, outR As Long
    Set src = wbP.Worksheets("28일 계획")
    Set dict = CreateObject("Scripting.Dictionary")
    Set order = New Collection
    lastR = src.Cells(src.Rows.Count, 9).End(xlUp).Row
    v = src.Range(src.Cells(1, 1), src.Cells(lastR, 51)).Value

    For r = 3 To lastR
        If Trim(CStr(v(r, 2))) = "MQ4" And Trim(CStr(v(r, 9))) <> "" Then
            yeol = Trim(CStr(v(r, 3))): ser = Trim(CStr(v(r, 6))): alc = Trim(CStr(v(r, 9)))
            If ser = SerialFor(yeol) Then
                If Not dict.Exists(alc) Then
                    ReDim rec(0 To 20)
                    dict.Add alc, rec
                    order.Add alc
                End If
                rec = dict(alc)
                For k = 0 To 15: rec(k) = Num(rec(k)) + Num(v(r, 26 + k)): Next k   ' Z(D12)~AO(D27)
                rec(16) = Num(rec(16)) + Num(v(r, 43))   ' AQ 확정물량합계
                rec(17) = Num(rec(17)) + Num(v(r, 46))   ' AT 당일미반영잔량
                rec(18) = Num(rec(18)) + Num(v(r, 47))   ' AU 차월생산오더량
                rec(19) = Num(rec(19)) + Num(v(r, 48))   ' AV 총합계
                If CStr(rec(20)) = "" Then rec(20) = v(r, 51)   ' AY 지역
                dict(alc) = rec
                nUsed = nUsed + 1
                For k = 26 To 41: srcSum = srcSum + Num(v(r, k)): Next k
            Else
                nSkip = nSkip + 1
            End If
        End If
    Next r
    If order.Count > BLK_LAST - BLK_FIRST + 1 Then Err.Raise vbObjectError + 20, , _
        "28일 계획 ALC 수(" & order.Count & ")가 고객사계획 영역(" & BLK_FIRST & "~" & BLK_LAST & "행)보다 많습니다."

    ' 기존 블록 비우기: B, C, BU:CS (값만)
    ClearConstants wsPlan.Range(wsPlan.Cells(BLK_FIRST, 2), wsPlan.Cells(BLK_LAST, 3))
    wsPlan.Range(wsPlan.Cells(BLK_FIRST, 2), wsPlan.Cells(BLK_LAST, 2)).ClearContents
    ClearConstants wsPlan.Range(wsPlan.Cells(BLK_FIRST, 73), wsPlan.Cells(BLK_LAST, 97))

    outR = BLK_FIRST
    For Each key In order
        rec = dict(key)
        wsPlan.Cells(outR, 2).Formula = "=LEFT(C" & outR & ",1)"
        wsPlan.Cells(outR, 3).Value = key
        For k = 0 To 15
            If rec(k) <> 0 Then wsPlan.Cells(outR, 73 + k).Value = rec(k)   ' BU(D+12)~CJ(D+27)
            dstSum = dstSum + rec(k)
        Next k
        If rec(16) <> 0 Then wsPlan.Cells(outR, 90).Value = rec(16)   ' CL 당월 확정
        If rec(17) <> 0 Then wsPlan.Cells(outR, 93).Value = rec(17)   ' CO 미반영
        If rec(18) <> 0 Then wsPlan.Cells(outR, 94).Value = rec(18)   ' CP 오더
        If rec(19) <> 0 Then wsPlan.Cells(outR, 95).Value = rec(19)   ' CQ 합계
        wsPlan.Cells(outR, 97).Value = rec(20)                         ' CS 지역
        outR = outR + 1
    Next key
    WriteLog "28일 계획: ALC " & order.Count & "개 → " & BLK_FIRST & "~" & (outR - 1) & "행 (" & wbP.Name & ")"
    WriteLog "   사용한 줄 " & nUsed & "줄 / 다른 Code Serial이라 제외한 줄 " & nSkip & "줄 (규칙: 1열=120, 2·3열=122)"
    WriteLog "   대조: D12~D27 합계 원본(사용 줄) " & Format(srcSum, "#,##0") & " / 붙여넣은 값 " & Format(dstSum, "#,##0") & _
        IIf(srcSum = dstSum, "  → 일치", "  → 불일치! 확인 필요")
End Sub

' 일일재고 금일재고 -> 재고현황 E:H (같은 행, 같은 품목코드일 때만)
Private Sub LoadStock(wsDay As Worksheet, wsStock As Worksheet, dayDate As Date, wbG As Workbook)
    Dim rows As Collection, rr As Variant, r As Long, c As Long
    Dim codeD As String, codeS As String, nOk As Long, nMis As Long, nFx As Long
    Dim sumSrc As Double, sumDst As Double, ws1 As Worksheet
    Set rows = DataRows(wsDay)
    For Each rr In rows
        r = rr
        codeD = Trim(CStr(wsDay.Cells(r, 3).Value))
        codeS = Trim(CStr(wsStock.Cells(r, 3).Value))
        If codeD <> codeS Then
            nMis = nMis + 1
            WriteLog "   확인 필요: " & r & "행 품목코드 다름 (일일재고 " & codeD & " / 재고현황 " & codeS & ") → 옮기지 않음"
        Else
            For c = 0 To 3
                If wsStock.Cells(r, 5 + c).HasFormula Then
                    nFx = nFx + 1
                Else
                    If IsEmpty(wsDay.Cells(r, COL_END + c).Value) Then
                        wsStock.Cells(r, 5 + c).ClearContents
                    Else
                        wsStock.Cells(r, 5 + c).Value = wsDay.Cells(r, COL_END + c).Value
                    End If
                End If
                sumSrc = sumSrc + Num(wsDay.Cells(r, COL_END + c).Value)
                sumDst = sumDst + Num(wsStock.Cells(r, 5 + c).Value)
            Next c
            nOk = nOk + 1
        End If
    Next rr
    Set ws1 = wbG.Worksheets("1열")
    ws1.Range("F1").Value = dayDate
    WriteLog "재고: 일일재고 [" & wsDay.Name & "] 금일재고 → 재고현황  옮긴 행 " & nOk & " / 코드 달라 건너뛴 행 " & nMis
    WriteLog "   대조: 옮긴 행 금일재고 합계 " & Format(sumSrc, "#,##0") & " / 재고현황 합계 " & Format(sumDst, "#,##0") & _
        IIf(sumSrc = sumDst, "  → 일치", "  → 불일치! 확인 필요")
    If nFx > 0 Then WriteLog "   확인 필요: 재고현황에 수식이 있어 건드리지 않은 칸 " & nFx & "개"
    WriteLog "기준일: 1열!F1 = " & Format(dayDate, "yyyy-mm-dd (aaa)")
    CheckDates ws1
End Sub

' 1열 2행 날짜가 토·일이면 알려주기 (날짜 칸은 기존 수식 그대로 둠)
Private Sub CheckDates(ws As Worksheet)
    Dim c As Long, v As Variant, msg As String
    ws.Calculate
    For c = 11 To 46 Step 3   ' K2, N2, ... AR2 (D0~D11)
        v = ws.Cells(2, c).Value
        If IsDate(v) Or (IsNumeric(v) And Num(v) > 40000) Then
            If Weekday(CDate(v), vbMonday) >= 6 Then msg = msg & " " & ws.Cells(2, c).Address(False, False) & "=" & Format(CDate(v), "mm/dd(aaa)")
        End If
    Next c
    If msg <> "" Then
        WriteLog "   확인 필요: 1열 날짜 중 주말이 있습니다 →" & msg & "  (2행 날짜 수식의 +1/+3을 확인하세요)"
    Else
        WriteLog "   1열 D0~D11 날짜에 주말 없음"
    End If
End Sub

'==========================================================================
' [3] 음영·소요량 표시
'==========================================================================
Public Sub ShadeAndSummary()
    Dim wbG As Workbook, sh As Variant, ws As Worksheet, out As Worksheet
    Dim lastR As Long, c As Long, r As Long, rng As Range, fc As FormatCondition
    Dim outR As Long, nShort As Long, nmName As String

    On Error GoTo Fail
    StartLog "③ 음영·소요량 표시"
    Set wbG = OpenBook(4, False): If wbG Is Nothing Then Exit Sub
    SpeedUp True
    wbG.Application.Calculate

    ' 소요량요약 시트 준비
    On Error Resume Next
    Set out = wbG.Worksheets("소요량요약")
    On Error GoTo Fail
    If out Is Nothing Then
        Set out = wbG.Worksheets.Add(After:=wbG.Worksheets(wbG.Worksheets.Count))
        out.Name = "소요량요약"
    End If
    out.Cells.Clear
    out.Range("A1").Value = "소요량 요약 (실행: " & Format(Now, "yyyy-mm-dd hh:nn") & ")  ※ 발주 판단은 담당자가 합니다"
    out.Range("A1").Font.Bold = True
    out.Range("A2:N2").Value = Array("열", "ALC CODE", "사양", "구분", "LH/RH", "PART", "현재 재고", _
        "일간 소요(D0)", "주간 소요(D0~D4)", "D0~D11 계획 합", "월간 소요(기존 파일)", "재고 ÷ 일간평균(일)", "첫 부족 예상일", "그날 과부족")
    out.Range("A2:N2").Font.Bold = True
    out.Range("A2:N2").Interior.Color = RGB(217, 225, 242)
    outR = 3

    For Each sh In Array("1열", "2열", "3열")
        Set ws = wbG.Worksheets(CStr(sh))
        lastR = ws.Cells(ws.Rows.Count, 8).End(xlUp).Row   ' H열(PART) 기준

        ' 1) 과부족 마이너스 음영 (한 번만 추가)
        nmName = "자동화_음영_" & ws.Index
        If Not NameExists(wbG, nmName) Then
            Set rng = Nothing
            For c = 11 To 120
                If Trim(CStr(ws.Cells(3, c).Value)) = "과부족" Then
                    If rng Is Nothing Then
                        Set rng = ws.Range(ws.Cells(4, c), ws.Cells(lastR, c))
                    Else
                        Set rng = Union(rng, ws.Range(ws.Cells(4, c), ws.Cells(lastR, c)))
                    End If
                End If
            Next c
            If Not rng Is Nothing Then
                Set fc = rng.FormatConditions.Add(Type:=xlCellValue, Operator:=xlLess, Formula1:="=0")
                fc.Interior.Color = RGB(255, 199, 206)
                fc.Font.Color = RGB(156, 0, 6)
                fc.Font.Bold = True
                fc.SetFirstPriority
                fc.StopIfTrue = False
                wbG.Names.Add Name:=nmName, RefersTo:="=TRUE"
                WriteLog CStr(sh) & ": 과부족 마이너스 음영 규칙 추가 (" & rng.Areas.Count & "개 열)"
            End If
        Else
            WriteLog CStr(sh) & ": 음영 규칙은 이미 있습니다 (값이 바뀌면 자동으로 다시 칠해집니다)"
        End If

        ' 2) 소요량 요약
        Dim alc As String, spec As String, monthCol As Long, colPlan As Variant, i As Long
        Dim d0 As Double, wk As Double, mo As Double, total4 As Double, stock As Double, firstDate As Variant, firstVal As Variant
        monthCol = FindHeader(ws, 2, "월간소요")
        For r = 4 To lastR
            If Trim(CStr(ws.Cells(r, 8).Value)) <> "" And Trim(CStr(ws.Cells(r, 8).Value)) <> "NO." Then
                If Trim(CStr(ws.Cells(r, 4).Value)) <> "" Then alc = Trim(CStr(ws.Cells(r, 4).Value)): spec = CStr(ws.Cells(r, 5).Value)
                stock = Num(ws.Cells(r, 10).Value)
                d0 = Num(ws.Cells(r, 12).Value)
                wk = 0: total4 = 0
                For i = 0 To 4: wk = wk + Num(ws.Cells(r, 12 + i * 3).Value): Next i
                For i = 0 To 11: total4 = total4 + Num(ws.Cells(r, 12 + i * 3).Value): Next i   ' L(D0)~AS(D11)
                mo = 0
                If monthCol > 0 Then mo = Num(ws.Cells(r, monthCol).Value)
                firstDate = Empty: firstVal = Empty
                For c = 13 To 120
                    If Trim(CStr(ws.Cells(3, c).Value)) = "과부족" Then
                        If IsNumeric(ws.Cells(r, c).Value) And Not IsEmpty(ws.Cells(r, c).Value) Then
                            If ws.Cells(r, c).Value < 0 Then
                                firstVal = ws.Cells(r, c).Value
                                If IsDate(ws.Cells(2, c - 2).Value) Or Num(ws.Cells(2, c - 2).Value) > 40000 Then firstDate = CDate(ws.Cells(2, c - 2).Value)
                                Exit For
                            End If
                        End If
                    End If
                Next c
                out.Cells(outR, 1).Value = sh
                out.Cells(outR, 2).Value = alc
                out.Cells(outR, 3).Value = spec
                out.Cells(outR, 4).Value = ws.Cells(r, 6).Value
                out.Cells(outR, 5).Value = ws.Cells(r, 7).Value
                out.Cells(outR, 6).Value = ws.Cells(r, 8).Value
                out.Cells(outR, 7).Value = stock
                out.Cells(outR, 8).Value = d0
                out.Cells(outR, 9).Value = wk
                out.Cells(outR, 10).Value = total4
                If monthCol > 0 Then out.Cells(outR, 11).Value = mo
                If wk > 0 Then out.Cells(outR, 12).Value = Round(stock / (wk / 5), 1)
                If Not IsEmpty(firstVal) Then
                    If Not IsEmpty(firstDate) Then out.Cells(outR, 13).Value = firstDate: out.Cells(outR, 13).NumberFormat = "mm/dd(aaa)"
                    out.Cells(outR, 14).Value = firstVal
                    out.Range(out.Cells(outR, 1), out.Cells(outR, 14)).Interior.Color = RGB(255, 199, 206)
                    nShort = nShort + 1
                End If
                outR = outR + 1
            End If
        Next r
    Next sh
    out.Columns("A:N").AutoFit
    out.Columns("C").ColumnWidth = 40
    out.Range("A2").AutoFilter
    SpeedUp False
    WriteLog "소요량요약: " & (outR - 3) & "개 품번 / 부족 예상 품번 " & nShort & "개 (빨간 행)"
    WriteLog "   일간 = D0 계획, 주간 = D0~D4 계획 합(5근무일), 월간 = 기존 '월간소요' 열 값"
    WriteLog "※ 파일은 저장하지 않았습니다."
    out.Activate
    Done "음영과 소요량요약을 만들었습니다. 부족 예상 품번: " & nShort & "개"
    Exit Sub
Fail:
    SpeedUp False
    Failed
End Sub

'==========================================================================
' 공통 도우미
'==========================================================================
Private Function SettingsSheet() As Worksheet
    On Error Resume Next
    Set SettingsSheet = ThisWorkbook.Worksheets(SH_SET)
    On Error GoTo 0
    If SettingsSheet Is Nothing Then
        Setup
        Set SettingsSheet = ThisWorkbook.Worksheets(SH_SET)
    End If
End Function

Private Function GetPath(ByVal rowNo As Long) As String
    Dim p As Variant, ws As Worksheet
    Set ws = SettingsSheet
    p = Trim(CStr(ws.Cells(rowNo, 2).Value))
    If p = "" Or Dir(CStr(p)) = "" Then
        If gSilent Then GetPath = "": Exit Function
        p = Application.GetOpenFilename("Excel 파일 (*.xls*),*.xls*", , ws.Cells(rowNo, 1).Value & " 선택")
        If VarType(p) = vbBoolean Then GetPath = "": Exit Function
        ws.Cells(rowNo, 2).Value = p
    End If
    GetPath = CStr(p)
End Function

Private Function OpenBook(ByVal rowNo As Long, ByVal readOnly As Boolean) As Workbook
    Dim p As String, wb As Workbook, nm As String
    p = GetPath(rowNo)
    If p = "" Then WriteLog "취소됨: " & SettingsSheet.Cells(rowNo, 1).Value & " 경로가 없습니다": Exit Function
    nm = Mid(p, InStrRev(p, "\") + 1)
    For Each wb In Application.Workbooks
        If LCase(wb.FullName) = LCase(p) Then Set OpenBook = wb: Exit Function
        If LCase(wb.Name) = LCase(nm) Then
            Err.Raise vbObjectError + 30, , "같은 이름의 다른 파일이 이미 열려 있습니다: " & wb.FullName
        End If
    Next wb
    Set OpenBook = Workbooks.Open(Filename:=p, UpdateLinks:=0, ReadOnly:=readOnly)
End Function

' 'MM-DD' 이름 시트 중 가장 최근 날짜
Private Function LatestDaySheet(wb As Workbook, ByRef outDate As Date) As Worksheet
    Dim ws As Worksheet, d As Date, best As Date, refDate As Date
    refDate = Date
    For Each ws In wb.Worksheets
        If ws.Name Like "##-##" Then
            d = SheetDate(ws.Name, refDate)
            If LatestDaySheet Is Nothing Or d > best Then Set LatestDaySheet = ws: best = d
        End If
    Next ws
    outDate = best
End Function

' 시트 이름(MM-DD) -> 날짜. 연도는 기준일에 가장 가까운 해로 봄
Private Function SheetDate(ByVal nm As String, ByVal refDate As Date) As Date
    Dim m As Long, d As Long, y As Long
    m = CLng(Left(nm, 2)): d = CLng(Mid(nm, 4, 2)): y = Year(refDate)
    SheetDate = DateSerial(y, m, d)
    If SheetDate > refDate + 60 Then SheetDate = DateSerial(y - 1, m, d)
End Function

Private Function NextWorkday(ByVal d As Date) As Date
    NextWorkday = d + 1
    Do While Weekday(NextWorkday, vbMonday) >= 6
        NextWorkday = NextWorkday + 1
    Loop
End Function

' 일일재고/재고현황의 품목 데이터 행: '품목코드' 머리글 2행 아래부터 'TOTAL' 행 전까지
Private Function DataRows(ws As Worksheet) As Collection
    Dim col As New Collection, r As Long, inBlk As Boolean, a As String, cc As String
    For r = 1 To 300
        a = CStr(ws.Cells(r, 1).Value): cc = Trim(CStr(ws.Cells(r, 3).Value))
        If cc = "품목코드" Then
            inBlk = True: r = r + 1          ' 다음 행(1/C LH 머리글) 건너뜀
        ElseIf InStr(1, a, "TOTAL", vbTextCompare) > 0 Then
            inBlk = False
        ElseIf inBlk And cc <> "" Then
            col.Add r
        End If
    Next r
    Set DataRows = col
End Function

Private Function SerialFor(ByVal yeol As String) As String
    Select Case UCase(yeol)
        Case "1FRT": SerialFor = "120"
        Case "2ND", "3RD": SerialFor = "122"
        Case Else: SerialFor = "#없음#"
    End Select
End Function

Private Function FindHeader(ws As Worksheet, ByVal rowNo As Long, ByVal key As String) As Long
    Dim c As Long
    For c = 1 To 330
        If InStr(1, CStr(ws.Cells(rowNo, c).Value), key) > 0 Then FindHeader = c: Exit Function
    Next c
End Function

Private Sub ClearConstants(rng As Range)
    On Error Resume Next
    rng.SpecialCells(xlCellTypeConstants).ClearContents
    On Error GoTo 0
End Sub

Private Function SheetExists(wb As Workbook, ByVal nm As String) As Boolean
    Dim ws As Worksheet
    For Each ws In wb.Worksheets
        If ws.Name = nm Then SheetExists = True: Exit Function
    Next ws
End Function

Private Function NameExists(wb As Workbook, ByVal nm As String) As Boolean
    Dim n As Name
    For Each n In wb.Names
        If n.Name = nm Then NameExists = True: Exit Function
    Next n
End Function

Private Function Num(ByVal v As Variant) As Double
    If IsError(v) Then Exit Function
    If IsNumeric(v) And Not IsEmpty(v) And VarType(v) <> vbString Then Num = CDbl(v): Exit Function
    If VarType(v) = vbString Then
        If IsNumeric(v) Then Num = CDbl(v)
    End If
End Function

Private Sub SpeedUp(ByVal onOff As Boolean)
    Application.ScreenUpdating = Not onOff
    Application.EnableEvents = Not onOff
    Application.DisplayAlerts = Not onOff
    Application.Calculation = IIf(onOff, xlCalculationManual, xlCalculationAutomatic)
End Sub

'--- 작업기록 -------------------------------------------------------------
Private Function GetLogSheet() As Worksheet
    On Error Resume Next
    Set GetLogSheet = ThisWorkbook.Worksheets(SH_LOG)
    On Error GoTo 0
    If GetLogSheet Is Nothing Then
        Set GetLogSheet = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        GetLogSheet.Name = SH_LOG
        GetLogSheet.Range("A1:B1").Value = Array("시각", "내용")
        GetLogSheet.Range("A1:B1").Font.Bold = True
        GetLogSheet.Columns("A").ColumnWidth = 18
        GetLogSheet.Columns("B").ColumnWidth = 120
    End If
End Function

Private Sub StartLog(ByVal title As String)
    Dim ws As Worksheet
    Set ws = GetLogSheet
    gLogRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row + 2
    ws.Cells(gLogRow, 1).Value = Now
    ws.Cells(gLogRow, 1).NumberFormat = "yyyy-mm-dd hh:nn"
    ws.Cells(gLogRow, 2).Value = "■ " & title
    ws.Cells(gLogRow, 2).Font.Bold = True
End Sub

Private Sub WriteLog(ByVal msg As String)
    Dim ws As Worksheet
    Set ws = GetLogSheet
    If gLogRow = 0 Then gLogRow = ws.Cells(ws.Rows.Count, 2).End(xlUp).Row
    gLogRow = gLogRow + 1
    ws.Cells(gLogRow, 2).Value = msg
    If InStr(msg, "확인 필요") > 0 Or InStr(msg, "불일치") > 0 Then ws.Cells(gLogRow, 2).Font.Color = RGB(192, 0, 0)
End Sub

Private Sub Done(ByVal msg As String)
    If Not gSilent Then MsgBox msg & vbCrLf & vbCrLf & "자세한 내용: [" & SH_LOG & "] 시트", vbInformation
End Sub

Private Sub Failed()
    Dim m As String
    m = "오류: " & Err.Description
    WriteLog "확인 필요: " & m
    If Not gSilent Then MsgBox m, vbExclamation
End Sub
