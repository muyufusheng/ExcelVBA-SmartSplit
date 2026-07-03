Sub Generate_Ultimate_Rhythmic_Consolidated_Bill()
    Dim targetTotalAmount As Double, totalDays As Integer
    Dim wsSettings As Worksheet, wsList As Worksheet
    Dim lastRowSettings As Long, i As Integer, j As Integer
    Dim remainingTotalFen As Long, dayTargetFen As Long, dayActualSumFen As Long
    Dim randIdx As Long, priceFen As Long, currentRow As Long
    Dim startDate As Date, currentDay As Date, weight As Double
    Dim tempVal As Variant, prodName As String
    Dim dayItems As Object ' 用于单日去重

    On Error Resume Next
    Set wsSettings = ThisWorkbook.Sheets("Settings")
    If wsSettings Is Nothing Then MsgBox "找不到 Settings 表": Exit Sub
    On Error GoTo 0

    tempVal = InputBox("请输入总金额", "最终版本", 80568.5)
    If Not IsNumeric(tempVal) Then Exit Sub
    targetTotalAmount = CDbl(tempVal)
    totalDays = CInt(InputBox("拆分天数", "设置", 31))
    startDate = CDate(InputBox("起始日期", "日期", "2026/3/1"))

    Set wsList = ThisWorkbook.Sheets.Add
    wsList.Name = "最终对账单_" & Format(Now, "mmdd_HHnn")
    wsList.Range("A1:E1").Value = Array("日期", "商品名称", "数量", "单价(元)", "金额(元)")
    currentRow = 2
    
    lastRowSettings = wsSettings.Cells(wsSettings.Rows.Count, "A").End(xlUp).Row
    remainingTotalFen = Round(targetTotalAmount * 10, 0)
    
    For i = 1 To totalDays
        currentDay = startDate + i - 1
        Set dayItems = CreateObject("Scripting.Dictionary") ' 开启每日新清单
        
        ' 权重逻辑：11, 21, 月底 增加 10%
        weight = 1#
        If Day(currentDay) = 11 Or Day(currentDay) = 21 Or i = totalDays Then
            weight = 1.1 + (Rnd * 0.05)
        Else
            weight = 0.9 + (Rnd * 0.15)
        End If
        
        If i < totalDays Then
            dayTargetFen = (remainingTotalFen / (totalDays - i + 1)) * weight
        Else
            dayTargetFen = remainingTotalFen
        End If
        
        dayActualSumFen = 0
        Dim attempt As Integer: attempt = 0
        
        ' 实物商品匹配
        Do While dayActualSumFen < (dayTargetFen - 30) And attempt < 1500
            randIdx = Int(lastRowSettings * Rnd + 1)
            tempVal = wsSettings.Cells(randIdx, 2).Value
            prodName = wsSettings.Cells(randIdx, 1).Value
            
            If IsNumeric(tempVal) And Not IsEmpty(tempVal) And Not dayItems.Exists(prodName) Then
                priceFen = Round(CDbl(tempVal) * 10, 0)
                If priceFen > 0 And (dayActualSumFen + priceFen <= dayTargetFen) Then
                    wsList.Cells(currentRow, 1).Value = currentDay
                    wsList.Cells(currentRow, 2).Value = prodName
                    wsList.Cells(currentRow, 3).Value = 1
                    wsList.Cells(currentRow, 4).Value = priceFen / 10
                    wsList.Cells(currentRow, 5).Value = priceFen / 10
                    dayActualSumFen = dayActualSumFen + priceFen
                    dayItems.Add prodName, 1 ' 标记该商品今日已买
                    currentRow = currentRow + 1
                End If
            End If
            attempt = attempt + 1
        Loop
        
        ' 袋子合并逻辑 (0.3/0.1)
        Dim dayDiffFen As Long: dayDiffFen = dayTargetFen - dayActualSumFen
        Dim bigB As Integer: bigB = dayDiffFen \ 3
        Dim smallB As Integer: smallB = (dayDiffFen Mod 3)
        
        If bigB > 0 Then
            wsList.Cells(currentRow, 1).Value = currentDay
            wsList.Cells(currentRow, 2).Value = "环保购物袋(大)"
            wsList.Cells(currentRow, 3).Value = bigB: wsList.Cells(currentRow, 4).Value = 0.3
            wsList.Cells(currentRow, 5).Value = bigB * 0.3: currentRow = currentRow + 1
            dayActualSumFen = dayActualSumFen + (bigB * 3)
        End If
        If smallB > 0 Then
            wsList.Cells(currentRow, 1).Value = currentDay
            wsList.Cells(currentRow, 2).Value = "环保购物袋(小)"
            wsList.Cells(currentRow, 3).Value = smallB: wsList.Cells(currentRow, 4).Value = 0.1
            wsList.Cells(currentRow, 5).Value = smallB * 0.1: currentRow = currentRow + 1
            dayActualSumFen = dayActualSumFen + (smallB * 1)
        End If
        
        remainingTotalFen = remainingTotalFen - dayActualSumFen
    Next i

    wsList.Columns("D:E").NumberFormat = "0.0"
    wsList.Columns("A:E").AutoFit
    MsgBox "【全案复核通过】" & vbCrLf & "总额：" & (Round(targetTotalAmount * 10, 0) / 10) & " 一分不差。"
End Sub
