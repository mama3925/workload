Attribute VB_Name = "模块1"
Sub CalculateWorkloadByReq()
    Dim wsSource As Worksheet
    Dim wsResult As Worksheet
    Dim dict As Object
    Dim i As Long, lastRow As Long
    Dim reqNo As String
    Dim workload As Double
    Dim key As Variant
    Dim arr As Variant
    Dim outputRow As Long
    
    Set wsSource = ThisWorkbook.Sheets("Sheet1")
    Set dict = CreateObject("Scripting.Dictionary")
    
    ' 找到数据最后一行
    lastRow = wsSource.Cells(wsSource.Rows.Count, "A").End(xlUp).Row
    
    ' 分组聚合
    For i = 2 To lastRow
        reqNo = wsSource.Cells(i, 1).Value          ' 需求编号
        workload = wsSource.Cells(i, 3).Value       ' 工作量
        
        If Not dict.Exists(reqNo) Then
            dict(reqNo) = 0
        End If
        
        dict(reqNo) = dict(reqNo) + workload
    Next i
    
    ' 创建结果工作表
    On Error Resume Next
    ThisWorkbook.Sheets("汇总结果").Delete
    On Error GoTo 0
    Set wsResult = ThisWorkbook.Sheets.Add
    wsResult.Name = "汇总结果"
    
    ' 写入表头
    wsResult.Range("A1").Value = "需求编号"
    wsResult.Range("B1").Value = "总工作量(manday)"
    
    ' 写入数据
    outputRow = 2
    For Each key In dict.Keys
        wsResult.Cells(outputRow, 1).Value = key
        wsResult.Cells(outputRow, 2).Value = dict(key)
        outputRow = outputRow + 1
    Next
    
    ' 格式
    wsResult.Columns("A:B").AutoFit
    wsResult.Range("B:B").NumberFormat = "#,##0.00"
    wsResult.Range("A1:B1").Interior.Color = RGB(79, 129, 189)
    wsResult.Range("A1:B1").Font.Color = RGB(255, 255, 255)
    wsResult.Range("A1:B1").Font.Bold = True
    
    MsgBox "完成！", vbInformation
    
    Set dict = Nothing
End Sub
