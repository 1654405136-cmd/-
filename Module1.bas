' Module1.bas
Option Explicit

Sub RunCalculations()
    Dim ws As Worksheet
    Dim lk As Worksheet
    Dim lastRow As Long
    Dim i As Long
    Dim key As Variant
    Dim valC As Variant
    Dim valD As Variant
    Dim lookupResult As Variant
    Dim sumVal As Double
    Dim cnt As Long
    
    On Error GoTo ErrHandler
    
    Set ws = ThisWorkbook.Worksheets("Data")       ' 主表，按需改名
    Set lk = ThisWorkbook.Worksheets("Lookup")     ' 查找表，按需改名
    
    ' 自动查最后一行（以 B 列为准）
    lastRow = ws.Cells(ws.Rows.Count, "B").End(xlUp).Row
    If lastRow < 2 Then
        MsgBox "Data 表中没有数据（B 列无记录）。", vbExclamation
        Exit Sub
    End If
    
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual
    
    For i = 2 To lastRow
        key = ws.Cells(i, "B").Value
        valC = ws.Cells(i, "C").Value
        valD = ws.Cells(i, "D").Value
        
        ' 1) AND + IF 示例逻辑
        '    如果 C 列 > 100 且 D 列 = "Yes"（不区分大小写），写 "通过"，否则写 "不通过"
        If IsNumeric(valC) Then
            If (valC > 100) And (LCase(Trim(CStr(valD))) = "yes") Then
                ws.Cells(i, "E").Value = "通过"
            Else
                ws.Cells(i, "E").Value = "不通过"
            End If
        Else
            ws.Cells(i, "E").Value = "数据异常"
        End If
        
        ' 2) XLOOKUP（优先）/ VLOOKUP（回退）
        lookupResult = Empty
        On Error Resume Next
        lookupResult = Application.WorksheetFunction.XLookup(key, lk.Range("A:A"), lk.Range("B:B"))
        If Err.Number <> 0 Then
            Err.Clear
            lookupResult = Empty
            lookupResult = Application.WorksheetFunction.VLookup(key, lk.Range("A:B"), 2, False)
            If Err.Number <> 0 Then
                Err.Clear
                lookupResult = CVErr(xlErrNA)
            End If
        End If
        On Error GoTo ErrHandler
        
        If IsError(lookupResult) Then
            ws.Cells(i, "F").Value = "未找到"
        Else
            ws.Cells(i, "F").Value = lookupResult
        End If
        
        ' 3) SUMIF：对 Data 表中 B 列等于当前 key 的行，对 C 列求和
        On Error Resume Next
        sumVal = Application.WorksheetFunction.SumIf(ws.Range("B:B"), key, ws.Range("C:C"))
        If Err.Number <> 0 Then
            sumVal = 0
            Err.Clear
        End If
        On Error GoTo ErrHandler
        ws.Cells(i, "G").Value = sumVal
        
        ' 4) COUNTIF：统计 Data 表中 B 列等于当前 key 的行数
        On Error Resume Next
        cnt = Application.WorksheetFunction.CountIf(ws.Range("B:B"), key)
        If Err.Number <> 0 Then
            cnt = 0
            Err.Clear
        End If
        On Error GoTo ErrHandler
        ws.Cells(i, "H").Value = cnt
    Next i
    
    Application.Calculation = xlCalculationAutomatic
    Application.ScreenUpdating = True
    
    MsgBox "计算完成！处理行数：" & (lastRow - 1), vbInformation
    Exit Sub

ErrHandler:
    Application.Calculation = xlCalculationAutomatic
    Application.ScreenUpdating = True
    MsgBox "发生错误: " & Err.Number & " - " & Err.Description, vbCritical
End Sub
