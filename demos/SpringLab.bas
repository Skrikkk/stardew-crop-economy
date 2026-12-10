Attribute VB_Name = "SpringLab"
Option Explicit
' 261208 AMD#1. Fixed-route expected cash flow; no simulator or add-in required.
Private Function CropValue(ByVal sale As Double, Optional ByVal extra As Double = 0) As Double
    CropValue = 0.6942 * sale + 0.1958 * Int(1.25 * sale) + 0.11 * Int(1.5 * sale) + sale * extra
End Function

Public Sub RefreshModel()
    Dim panel As Worksheet, daily As Worksheet, s As Long, row As Long, x As Variant
    Set panel = ThisWorkbook.Worksheets(1)
    Set daily = ThisWorkbook.Worksheets(2)
    On Error GoTo Invalid
    For row = 5 To 7
        x = panel.Cells(row, 2).Value2
        If IsError(x) Then GoTo Invalid
        If IsEmpty(x) Or Not IsNumeric(x) Then GoTo Invalid
        If CDbl(x) <> Int(CDbl(x)) Or CDbl(x) < 0 Or CDbl(x) > 500 Then GoTo Invalid
    Next row
    If panel.Cells(7, 2).Value2 > 14 Then GoTo Invalid
    For s = 0 To 2
        CalculateRoute panel, daily, s
    Next s
    panel.Range("B8").Value2 = "已刷新"
    Exit Sub
Invalid:
    panel.Range("B8").Value2 = "参数无效，请检查输入"
    panel.Range("F5:I7").ClearContents
    daily.Range("A3:AE30").ClearContents
End Sub

Private Sub CalculateRoute(ByVal panel As Worksheet, ByVal daily As Worksheet, ByVal s As Long)
    Dim seed(0 To 28) As Double, sale(0 To 28) As Double, minimum(0 To 28) As Double
    Dim fish(0 To 28) As Long, quest(0 To 28) As Double, reserve(0 To 28) As Double
    Dim output(1 To 28, 1 To 10) As Variant
    Dim kale As Long, price As Double, base As Double, early As Long, late As Long
    Dim d As Long, first As Long, second As Long, cash As Double, earned As Double
    Dim farm As Double, bag As Double, arrivals As Double, col As Long, cropBuy As Double
    kale = panel.Range("B7").Value2: price = panel.Range("B5").Value2: base = panel.Range("B6").Value2
    If s = 0 Then kale = 0
    early = 5: late = 11
    If s = 2 Then early = 9: late = 5
    ' early = potato/kale sowing day; late = purchased parsnip sowing day.
    seed(early) = (15 - kale) * 50 + kale * price
    seed(late) = 15 * 20
    seed(13) = 14 * 100: seed(15) = 80
    sale(5) = 15 * CropValue(35): minimum(5) = 15 * 35
    d = early + 6
    sale(d) = sale(d) + (15 - kale) * CropValue(80, 0.25) + kale * CropValue(base)
    minimum(d) = minimum(d) + (15 - kale) * 80 + kale * base
    d = late + 4
    sale(d) = sale(d) + 15 * CropValue(35): minimum(d) = minimum(d) + 15 * 35
    For d = 23 To 27 Step 4
        sale(d) = 14 * CropValue(120, 0.02 / 0.98): minimum(d) = 14 * 120
    Next d
    quest(5) = 100: quest(11) = 250: quest(27) = 350
    For d = 2 To 28
        fish(d) = 15
        If (d >= 10 And d <= 12) Or (d >= 21 And d <= 23) Then fish(d) = 20
        If d = 13 Or d = 24 Then fish(d) = 0
    Next d
    For d = 27 To 1 Step -1
        reserve(d) = Application.Max(0, reserve(d + 1) - (30 * fish(d) + minimum(d) + quest(d + 1) - seed(d + 1)))
    Next d
    cash = 500
    For d = 1 To 28
        arrivals = fish(d - 1) * 57.1 + sale(d - 1)
        cash = cash + arrivals + quest(d) - seed(d)
        If cash < -0.000001 Then Err.Raise vbObjectError + 1, , "资金不足"
        bag = 0
        Select Case d
        Case 3, 10, 13, 17, 24
        Case Else
            If first = 0 And cash >= 2000 + reserve(d) Then
                first = d: cash = cash - 2000: bag = 2000
            End If
            If first > 0 And second = 0 And cash >= 10000 + reserve(d) Then
                second = d: cash = cash - 10000: bag = bag + 10000
            End If
        End Select
        farm = farm + sale(d) - seed(d)
        earned = earned + fish(d) * 57.1 + sale(d) + quest(d) - seed(d)
        output(d, 1) = seed(d): output(d, 2) = sale(d): output(d, 3) = fish(d) * 57.1
        output(d, 4) = quest(d): output(d, 5) = arrivals: output(d, 6) = reserve(d)
        output(d, 7) = bag: output(d, 8) = farm: output(d, 9) = cash: output(d, 10) = earned
        daily.Cells(d + 2, 1).Value2 = d
    Next d
    col = 2 + 10 * s
    daily.Cells(3, col).Resize(28, 10).Value2 = output
    panel.Cells(5 + s, 6).Value2 = farm: panel.Cells(5 + s, 7).Value2 = earned
    panel.Cells(5 + s, 8).Value2 = first: panel.Cells(5 + s, 9).Value2 = second
End Sub
