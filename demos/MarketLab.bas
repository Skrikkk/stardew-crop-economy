Attribute VB_Name = "MarketLab"
Option Explicit
' 261208 AMD#5
Private Type Crop
    title As String
    grow As Long
    again As Long
    units As Double
    extra As Double
    seed As Double
    price As Double
    firstDay As Long
    giant As Double
    giantUnits As Double
    wait As Long
    target As Double
    premium As Double
End Type
Private Const DAYS As Long = 28
Private Const PLOTS As Long = 50
Private Const BLOCKS As Long = 5
Private Function ReadNum(ByVal x As Variant, ByVal lo As Double, ByVal hi As Double, ByVal field As String, Optional whole As Boolean = False) As Double
    If IsEmpty(x) Or Not IsNumeric(x) Then Err.Raise 5, , field & " 需要数字"
    Dim a As Double: a = CDbl(x)
    If a < lo Or a > hi Or (whole And a <> Fix(a)) Then Err.Raise 5, , field & " 超出范围"
    ReadNum = a
End Function
Private Sub Schedule(ByRef c As Crop, ByRef cropQty() As Double, ByRef cost() As Double, ByVal idx As Long)
    Dim sow As Long, h As Long, cycle As Long, ordinary As Double, p As Double
    ordinary = PLOTS * (c.units + c.extra / (1 - c.extra))
    p = 1 - (1 - c.giant) ^ (c.wait + 1)
    cycle = c.grow + c.wait
    sow = c.firstDay
    Do While sow + cycle <= DAYS
        cost(idx, sow) = PLOTS * c.seed
        h = sow + cycle
        cropQty(idx, h) = ordinary + BLOCKS * p * (c.giantUnits - 9 * ordinary / PLOTS)
        If c.again > 0 Then
            For h = h + c.again To DAYS Step c.again
                cropQty(idx, h) = ordinary
            Next h
            Exit Do
        End If
        sow = sow + cycle
    Loop
End Sub
Private Function Revenue(ByVal qty As Double, ByVal quote As Double, ByVal premium As Double, ByVal fee As Double, ByRef away As Boolean) As Double
    Dim homeProceeds As Double: homeProceeds = qty * quote
    away = (qty > 0 And homeProceeds * premium > fee)
    Revenue = homeProceeds
    If away Then Revenue = homeProceeds * (1 + premium) - fee
End Function
Private Function Diversity(ByRef shares() As Double, ByVal n As Long) As Double
    Dim i As Long, sumSq As Double
    For i = 1 To n: sumSq = sumSq + shares(i) ^ 2: Next
    Diversity = 1 / sumSq
End Function
Public Sub RunMarket()
    Dim dash As Worksheet, cfg As Worksheet, journal As Worksheet, res As Worksheet, curve As Worksheet
    Dim wasEvents As Boolean, updating As Boolean, msg As String, where As String
    Set dash = ThisWorkbook.Worksheets("市场实验")
    Set cfg = ThisWorkbook.Worksheets("作物配置")
    Set journal = ThisWorkbook.Worksheets("逐日报价")
    Set res = ThisWorkbook.Worksheets("季末对比")
    Set curve = ThisWorkbook.Worksheets("曲线数据")
    wasEvents = Application.EnableEvents: updating = Application.ScreenUpdating
    Dim previousCalc As XlCalculation: previousCalc = Application.Calculation
    On Error GoTo Failed
    Application.EnableEvents = False: Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual
    Dim season As String, period As Long, strength As Double, cap As Double, disc As Double, temp As Double, fee As Double, goal As Double
    where = "市场实验"
    season = dash.Range("B4").Value2
    If Len(season) <> 1 Or InStr("春夏秋冬", season) = 0 Then Err.Raise 5, , "请选择季节"
    If cfg.Range("B2").Value2 <> season Then cfg.Range("B2").Value2 = season
    cfg.ListObjects("CropParameters").Range.AutoFilter Field:=1, Criteria1:=season
    period = ReadNum(dash.Range("B5"), 1, 28, "更新间隔", True)
    strength = ReadNum(dash.Range("B6"), 0, 5, "调节强度")
    cap = ReadNum(dash.Range("B7"), 0, 0.9, "调幅上限")
    disc = ReadNum(dash.Range("B8"), 0, 0.5, "日折现率")
    temp = ReadNum(dash.Range("B9"), 0.1, 1000, "选择温度")
    fee = ReadNum(dash.Range("B10"), 0, 10000, "异地交易费")
    goal = ReadNum(dash.Range("B11"), 0, 1000000, "目标净收益")
    Dim last As Long, n As Long, i As Long, r As Long, d As Long, h As Long, k As Long
    last = cfg.Cells(cfg.Rows.Count, 1).End(xlUp).Row
    Dim c() As Crop: ReDim c(1 To last)
    Dim seen As Object: Set seen = CreateObject("Scripting.Dictionary")
    Dim weight As Double
    Dim firstRow As Long, inputs As Variant
    firstRow = cfg.ListObjects("CropParameters").HeaderRowRange.Row + 1
    inputs = cfg.Range(cfg.Cells(firstRow, 1), cfg.Cells(last, 14)).Value2
    For r = 1 To UBound(inputs, 1)
        If inputs(r, 1) = season Then
            where = "作物配置第" & (firstRow + r - 1) & "行"
            n = n + 1
            With c(n)
                .title = Trim(inputs(r, 2))
                If .title = "" Or seen.Exists(.title) Then Err.Raise 5, , "名称为空或重复"
                seen.Add .title, True
                .grow = ReadNum(inputs(r, 3), 1, 28, "首熟", True)
                .again = ReadNum(inputs(r, 4), 0, 28, "再收", True)
                .units = ReadNum(inputs(r, 5), 1, 100, "基础件数", True)
                .extra = ReadNum(inputs(r, 6), 0, 0.95, "额外连掉率")
                .seed = ReadNum(inputs(r, 7), 0, 10000, "种价")
                .price = ReadNum(inputs(r, 8), 1, 10000, "售价")
                .firstDay = ReadNum(inputs(r, 9), 1, 28, "首次播日", True)
                .giant = ReadNum(inputs(r, 10), 0, 1, "巨大概率")
                .giantUnits = ReadNum(inputs(r, 11), 0, 1000, "巨大总件数")
                .wait = ReadNum(inputs(r, 12), 0, 27, "候收天数", True)
                If .giant > 0 And (.again > 0 Or .giantUnits <= 0) Then Err.Raise 5, , "巨大模式需要单收及正的整块产量"
                If .giant = 0 And .wait > 0 Then Err.Raise 5, , "候收用于巨大模式"
                If .firstDay + .grow + .wait > 28 Then Err.Raise 5, , "季内无法首次收获"
                .target = ReadNum(inputs(r, 13), 0.001, 1000, "目标权重")
                .premium = ReadNum(inputs(r, 14), 0, 2, "异地溢价")
                weight = weight + .target
            End With
        End If
    Next
    If n = 0 Or n > 24 Then Err.Raise 5, , "每季支持1–24个品种"
    Dim qty() As Double, buy() As Double, sh() As Double, prev() As Double, mult() As Double
    Dim fixedSh() As Double, score() As Double, net() As Double, baseNet() As Double, totalQty() As Double, totalBuy() As Double
    Dim pay() As Long, harvest() As Long, awayDays() As Long, avgShare() As Double
    ReDim qty(1 To n, 1 To DAYS), buy(1 To n, 1 To DAYS), sh(1 To n), prev(1 To n), mult(1 To n), fixedSh(1 To n), score(1 To n)
    ReDim net(1 To n), baseNet(1 To n), totalQty(1 To n), totalBuy(1 To n), pay(1 To n), harvest(1 To n), awayDays(1 To n), avgShare(1 To n)
    Dim series() As Variant, detail() As Variant, summary() As Variant
    ReDim series(1 To DAYS, 1 To 1 + n * 3), detail(1 To n * DAYS, 1 To 13), summary(1 To n, 1 To 11)
    For i = 1 To n
        Schedule c(i), qty, buy, i
        mult(i) = 1
    Next
    Dim j As Long, peak As Double, denom As Double, away As Boolean, away0 As Boolean, inc As Double, inc0 As Double
    Dim discount(1 To DAYS) As Double
    For h = 1 To DAYS: discount(h) = (1 + disc) ^ (h - 1): Next
    For d = 1 To DAYS
        If (d - 1) Mod period = 0 Then
            peak = -1E+30: denom = 0
            For i = 1 To n
                If d > 1 Then mult(i) = 1 + Application.Max(-cap, Application.Min(cap, strength * (c(i).target / weight - prev(i))))
                score(i) = 0
                For h = 1 To DAYS
                    inc = Revenue(qty(i, h), c(i).price * mult(i), c(i).premium, fee, away)
                    score(i) = score(i) + (inc - buy(i, h)) / discount(h)
                Next
                score(i) = score(i) / (PLOTS * DAYS)
                If score(i) > peak Then peak = score(i)
            Next
            For i = 1 To n
                sh(i) = Exp((score(i) - peak) / temp): denom = denom + sh(i)
            Next
            For i = 1 To n
                sh(i) = sh(i) / denom: prev(i) = sh(i)
                If d = 1 Then fixedSh(i) = sh(i)
            Next
        End If
        series(d, 1) = d
        For i = 1 To n
            inc = Revenue(qty(i, d), c(i).price * mult(i), c(i).premium, fee, away)
            inc0 = Revenue(qty(i, d), c(i).price, c(i).premium, fee, away0)
            net(i) = net(i) + inc - buy(i, d): baseNet(i) = baseNet(i) + inc0 - buy(i, d)
            If qty(i, d) > 0 Then
                If harvest(i) = 0 Then harvest(i) = d
                If away Then awayDays(i) = awayDays(i) + 1
            End If
            If harvest(i) > 0 And net(i) >= 0 And pay(i) = 0 Then pay(i) = d
            avgShare(i) = avgShare(i) + sh(i) / DAYS
            totalQty(i) = totalQty(i) + qty(i, d): totalBuy(i) = totalBuy(i) + buy(i, d)
            series(d, i + 1) = net(i): series(d, n + i + 1) = baseNet(i): series(d, 2 * n + i + 1) = mult(i)
            j = (d - 1) * n + i
            detail(j, 1) = d: detail(j, 2) = c(i).title: detail(j, 3) = mult(i)
            detail(j, 4) = mult(i) * c(i).price: detail(j, 5) = detail(j, 4) * (1 + c(i).premium)
            detail(j, 6) = sh(i): detail(j, 7) = qty(i, d): detail(j, 8) = buy(i, d)
            If qty(i, d) > 0 Then detail(j, 9) = IIf(away, "异地", "本地")
            detail(j, 10) = inc: detail(j, 11) = net(i): detail(j, 12) = baseNet(i): detail(j, 13) = fixedSh(i)
        Next
    Next
    For i = 1 To n
        summary(i, 1) = c(i).title: summary(i, 2) = harvest(i)
        summary(i, 3) = IIf(pay(i) > 0, CStr(pay(i)), "未回本")
        summary(i, 4) = baseNet(i): summary(i, 5) = net(i): summary(i, 6) = net(i) - baseNet(i)
        summary(i, 7) = fixedSh(i): summary(i, 8) = avgShare(i): summary(i, 9) = awayDays(i)
        summary(i, 10) = (goal + totalBuy(i)) / totalQty(i)
        summary(i, 11) = net(i) - goal
    Next
    res.Range("A4:K27").ClearContents: journal.Range("A4:M675").ClearContents: curve.Range("A3:BU31").ClearContents
    res.Range("A4").Resize(n, 11) = summary: journal.Range("A4").Resize(n * DAYS, 13) = detail
    curve.Range("A4").Resize(DAYS, n * 3 + 1) = series
    For i = 1 To n
        curve.Cells(3, i + 1) = c(i).title: curve.Cells(3, n + i + 1) = c(i).title & "·固定": curve.Cells(3, 2 * n + i + 1) = c(i).title & "·价格指数"
    Next
    curve.Cells(3, 1) = "日序"
    Dim chart As Chart, plotSeries As Series, mode As Long
    Dim axisLow As Double, axisHigh As Double
    axisLow = Application.Min(0, curve.Cells(4, 2).Resize(DAYS, 2 * n))
    axisHigh = Application.Max(0, curve.Cells(4, 2).Resize(DAYS, 2 * n))
    Dim spacing As Double
    spacing = 10 ^ Int(Log(Application.Max(1, (axisHigh - axisLow) / 5)) / Log(10))
    For mode = 0 To 2
        Set chart = dash.ChartObjects(mode + 1).Chart
        Dim rebuild As Boolean
        rebuild = chart.SeriesCollection.Count <> n
        If Not rebuild Then
            For i = 1 To n
                If chart.SeriesCollection(i).Name <> c(i).title Then rebuild = True: Exit For
            Next
        End If
        If rebuild Then
            Do While chart.SeriesCollection.Count > 0: chart.SeriesCollection(1).Delete: Loop
            For i = 1 To n
                Set plotSeries = chart.SeriesCollection.NewSeries
                plotSeries.Name = c(i).title: plotSeries.XValues = curve.Range("A4:A31")
                plotSeries.Values = curve.Cells(4, 2 + mode * n + i - 1).Resize(DAYS)
                plotSeries.Format.Line.Weight = 2: plotSeries.MarkerSize = 4
            Next
            Dim palette As Variant
            palette = Array(RGB(17, 117, 108), RGB(190, 117, 49), RGB(81, 110, 155), RGB(143, 91, 123), RGB(105, 128, 77))
            For i = 1 To n
                With chart.SeriesCollection(i)
                    .MarkerStyle = xlMarkerStyleNone
                    .Format.Line.ForeColor.RGB = palette((i - 1) Mod 5)
                    .Format.Line.Weight = 1.8
                    If i > 5 Then .Format.Line.DashStyle = 2 + ((i - 1) \ 5)
                End With
            Next
            FormatProfitChart chart
            chart.Axes(xlCategory).TickLabelSpacing = 3
            chart.Axes(xlCategory).TickLabelPosition = xlLow
        End If
        If mode < 2 Then
            chart.Axes(xlValue).MinimumScale = Int(axisLow / spacing) * spacing
            chart.Axes(xlValue).MaximumScale = (1 - Int(-axisHigh / spacing)) * spacing
            chart.Axes(xlValue).TickLabels.NumberFormat = "#,##0"
        Else
            chart.Axes(xlValue).TickLabels.NumberFormat = "0%"
        End If
    Next
    dash.Range("E5") = Diversity(fixedSh, n): dash.Range("E6") = Diversity(avgShare, n)
    Dim fixedTurnover As Double, dynamicTurnover As Double
    For i = 1 To n
        fixedTurnover = fixedTurnover + baseNet(i) + totalBuy(i)
        dynamicTurnover = dynamicTurnover + net(i) + totalBuy(i)
    Next
    If fixedTurnover > 0 Then dash.Range("E10") = dynamicTurnover / fixedTurnover - 1
    dash.Range("E7") = Application.Max(avgShare): dash.Range("E8") = n
    dash.Range("E9") = season & "季 · 已刷新"
    RefreshComparison
    GoTo Finish
Failed:
    msg = where & "：" & Err.Description
    res.Range("A4:K27").ClearContents: journal.Range("A4:M675").ClearContents: curve.Range("A4:BU31").ClearContents
    dash.Range("E5:E10").ClearContents: dash.Range("E9") = msg
    ClearComparison msg
Finish:
    Application.Calculation = previousCalc
    Application.EnableEvents = wasEvents: Application.ScreenUpdating = updating
End Sub

' Stable schedule shared by the dashboard and the local-price experiment.
' src is one A:N configuration row. Overrides: buy, sell, maturity, extra-roll.
Public Function FarmValue(ByVal src As Range, ByVal buy As Variant, ByVal sell As Variant, ByVal grow As Variant, ByVal extra As Variant, ByVal day As Long, Optional ByVal metric As Long = 0) As Variant
    On Error GoTo Invalid
    Dim c As Crop, qty() As Double, cost() As Double, i As Long
    Dim receipts As Double, spent As Double, units As Double
    Dim params As Variant: params = src.Cells(1, 1).Resize(1, 12).Value2
    If Len(params(1, 2)) = 0 Then FarmValue = "": Exit Function
    c.seed = ReadNum(buy, 0, 10000, "种价")
    c.price = ReadNum(sell, 1, 10000, "售价")
    c.grow = ReadNum(grow, 1, 28, "生长", True)
    c.extra = ReadNum(extra, 0, 0.95, "概率")
    c.again = ReadNum(params(1, 4), 0, 28, "再收", True)
    c.units = ReadNum(params(1, 5), 1, 100, "基础收获件数", True)
    c.firstDay = ReadNum(params(1, 9), 1, 28, "播种日", True)
    c.giant = ReadNum(params(1, 10), 0, 1, "巨大概率")
    c.giantUnits = ReadNum(params(1, 11), 0, 1000, "巨大件数")
    c.wait = ReadNum(params(1, 12), 0, 27, "候收天数", True)
    If day < 1 Or day > DAYS Then GoTo Invalid
    If c.giant > 0 And (c.again > 0 Or c.giantUnits <= 0) Then GoTo Invalid
    If c.giant = 0 And c.wait > 0 Then GoTo Invalid
    ReDim qty(1 To 1, 1 To DAYS), cost(1 To 1, 1 To DAYS)
    Schedule c, qty, cost, 1
    For i = 1 To day
        spent = spent + cost(1, i)
        units = units + qty(1, i)
    Next
    receipts = units * c.price
    Select Case metric
        Case 0: FarmValue = receipts - spent
        Case 1: FarmValue = units
        Case 2: FarmValue = receipts
        Case 3: FarmValue = spent
        Case Else: GoTo Invalid
    End Select
    Exit Function
Invalid:
    FarmValue = CVErr(xlErrValue)
End Function

Public Sub ApplyCropTrial()
    Dim ws As Worksheet, cfg As Worksheet, rowID As Long, previousEvents As Boolean
    Dim before As Variant, touched As Boolean, j As Long, cols As Variant
    Set ws = ThisWorkbook.Worksheets("作物期望收益")
    Set cfg = ThisWorkbook.Worksheets("作物配置")
    previousEvents = Application.EnableEvents
    On Error GoTo Failed
    ws.Calculate
    If IsError(ws.Range("E9").Value) Or IsError(ws.Range("V2").Value) Then Err.Raise 5, , "检查作物或输入值"
    rowID = ws.Range("V2").Value2
    If ws.Range("D6").Value2 + cfg.Cells(rowID, 9).Value2 + cfg.Cells(rowID, 12).Value2 > DAYS Then Err.Raise 5, , "本季无法成熟"
    Application.EnableEvents = False
    before = cfg.Cells(rowID, 3).Resize(1, 6).Value2
    cols = Array(7, 8, 3, 6)
    For j = 0 To 3
        cfg.Cells(rowID, cols(j)).Value2 = ws.Cells(4 + j, 4).Value2
    Next
    touched = True
    RunMarket
    If InStr(ThisWorkbook.Worksheets("市场实验").Range("E9").Text, "已刷新") = 0 Then Err.Raise 5, , "市场模型参数有误"
    ws.Range("C4:C7").ClearContents
    ws.Range("A13").Value2 = "已应用至作物配置"
    RefreshComparison
    GoTo Finish
Failed:
    If touched Then cfg.Cells(rowID, 3).Resize(1, 6).Value2 = before: RunMarket
    ws.Range("A13").Value2 = "未应用：" & Err.Description
Finish:
    Application.EnableEvents = previousEvents
End Sub

Private Function SnapshotStart(ByVal season As String) As Long
    SnapshotStart = 2 + (InStr("春夏秋冬", season) - 1) * 25
End Function

Public Sub SaveSeasonSnapshot()
    Dim dash As Worksheet, db As Worksheet, res As Worksheet, curve As Worksheet, cfg As Worksheet
    Set dash = ThisWorkbook.Worksheets("市场实验")
    Set db = ThisWorkbook.Worksheets("快照底稿")
    Set res = ThisWorkbook.Worksheets("季末对比")
    Set curve = ThisWorkbook.Worksheets("曲线数据")
    Set cfg = ThisWorkbook.Worksheets("作物配置")
    RunMarket
    Dim season As String, first As Long, i As Long, k As Long, d As Long, n As Long
    season = dash.Range("B4").Text
    If dash.Range("E9").Value2 <> season & "季 · 已刷新" Then Exit Sub
    first = SnapshotStart(season)
    n = dash.Range("E8").Value2
    Dim records(1 To 25, 1 To 55) As Variant, stamp As Date
    stamp = Now
    For i = 1 To n
        records(i, 1) = res.Cells(i + 3, 1).Value2
        records(i, 2) = stamp
        records(i, 3) = res.Cells(i + 3, 2).Value2
        For d = 1 To DAYS
            records(i, 3 + d) = curve.Cells(d + 3, i + 1).Value2
        Next
        Dim rowID As Variant
        rowID = Application.Match(season & " / " & records(i, 1), cfg.Columns(17), 0)
        If IsError(rowID) Then Err.Raise 5, , "找不到作物配置"
        For k = 1 To 16
            records(i, 31 + k) = cfg.Cells(rowID, k).Value2
        Next
        For k = 1 To 8
            records(i, 47 + k) = dash.Cells(3 + k, 2).Value2
        Next
    Next
    db.Cells(first, 1).Resize(25, 55).Value2 = records
    RefreshComparison
End Sub

Private Sub ClearComparison(ByVal reason As String)
    Dim ws As Worksheet, ob As ChartObject
    Set ws = ThisWorkbook.Worksheets("快照对比")
    ws.Range("A7:F55").ClearContents
    ws.Range("B3").Value2 = reason
    For Each ob In ThisWorkbook.Worksheets("作物配置").ChartObjects
        Do While ob.Chart.SeriesCollection.Count > 0
            ob.Chart.SeriesCollection(1).Delete
        Loop
    Next
End Sub

Public Sub RefreshComparison()
    Dim ws As Worksheet, dash As Worksheet, db As Worksheet, res As Worksheet, curve As Worksheet
    Set ws = ThisWorkbook.Worksheets("快照对比")
    Set dash = ThisWorkbook.Worksheets("市场实验")
    Set db = ThisWorkbook.Worksheets("快照底稿")
    Set res = ThisWorkbook.Worksheets("季末对比")
    Set curve = ThisWorkbook.Worksheets("曲线数据")
    Dim season As String, first As Long, n As Long, i As Long, r As Long, oldRow As Variant
    season = dash.Range("B4").Text
    If dash.Range("E9").Value2 <> season & "季 · 已刷新" Then
        ClearComparison dash.Range("E9").Text
        Exit Sub
    End If
    first = SnapshotStart(season)
    n = dash.Range("E8").Value2
    Dim keys As Range, sel As Variant, sb As Series, ch As Chart, dayChart As Chart
    Dim currentNames As Range, d As Long
    Set keys = db.Cells(first, 1).Resize(24)
    Set currentNames = res.Cells(4, 1).Resize(n)
    Dim panel As Worksheet: Set panel = ThisWorkbook.Worksheets("作物配置")
    Set ch = panel.ChartObjects("ProfitSlope").Chart
    Set dayChart = panel.ChartObjects("ProfitDays").Chart
    ws.Range("B3").Value2 = season & "季  /  尚无快照"
    If Len(keys.Cells(1).Value2) Then ws.Range("B3").Value2 = season & "季  /  " & Format(db.Cells(first, 2).Value, "yyyy-mm-dd hh:nn:ss")
    sel = Application.Match(panel.Range("D2").Value2, currentNames, 0)
    If IsError(sel) Then
        sel = 1
        If panel.Range("D2").Value2 <> currentNames.Cells(1).Value2 Then panel.Range("D2").Value2 = currentNames.Cells(1).Value2
    End If
    Dim result(1 To 49, 1 To 6) As Variant, oldData As Variant, newData As Variant
    oldData = db.Cells(first, 1).Resize(24, 31).Value2
    newData = res.Cells(4, 1).Resize(n, 5).Value2
    For i = 1 To n
        r = i + 6
        result(r - 6, 1) = newData(i, 1)
        result(r - 6, 3) = newData(i, 5)
        result(r - 6, 6) = newData(i, 2)
        oldRow = Application.Match(newData(i, 1), keys, 0)
        If Not IsError(oldRow) Then
            result(r - 6, 2) = oldData(oldRow, 31)
            result(r - 6, 4) = result(r - 6, 3) - result(r - 6, 2)
            result(r - 6, 5) = oldData(oldRow, 3)
        End If
    Next
    r = n + 7
    For i = 1 To 24
        If Len(keys.Cells(i).Value2) = 0 Then Exit For
        If IsError(Application.Match(keys.Cells(i).Value2, currentNames, 0)) Then
            result(r - 6, 1) = keys.Cells(i).Value2
            result(r - 6, 2) = db.Cells(first + i - 1, 31).Value2
            result(r - 6, 5) = db.Cells(first + i - 1, 3).Value2
            r = r + 1
        End If
    Next
    ws.Range("A7:F55").Value2 = result
    DrawCropDays dayChart, curve, keys, db, CLng(sel), CStr(newData(sel, 1))
    For i = 1 To 2
        Set sb = ChartSeries(ch, i)
        sb.Name = IIf(i = 1, "快照", "当前")
        sb.XValues = ws.Range("A7").Resize(r - 7)
        sb.Values = ws.Cells(7, 1 + i).Resize(r - 7)
        sb.Format.Line.Visible = msoFalse
        sb.MarkerStyle = xlMarkerStyleCircle
        sb.MarkerSize = IIf(i = 1, 11, 6)
        sb.MarkerForegroundColor = IIf(i = 1, RGB(104, 111, 133), RGB(10, 116, 106))
        sb.MarkerBackgroundColor = IIf(i = 1, RGB(255, 255, 255), RGB(10, 116, 106))
    Next
    ch.ChartGroups(1).HasHiLoLines = True
    ch.ChartGroups(1).HiLoLines.Format.Line.ForeColor.RGB = RGB(143, 172, 168)
    ch.ChartGroups(1).HiLoLines.Format.Line.Weight = 2
    FormatProfitChart ch
End Sub

Public Sub RefreshSelectedCrop()
    Dim panel As Worksheet, dash As Worksheet, res As Worksheet, db As Worksheet
    Set panel = ThisWorkbook.Worksheets("作物配置")
    Set dash = ThisWorkbook.Worksheets("市场实验")
    Set res = ThisWorkbook.Worksheets("季末对比")
    Set db = ThisWorkbook.Worksheets("快照底稿")
    Dim season As String, title As String, idx As Variant, names As Range
    season = dash.Range("B4").Value2
    If dash.Range("E9").Value2 <> season & "季 · 已刷新" Then Exit Sub
    Set names = res.Range("A4").Resize(dash.Range("E8").Value2)
    title = panel.Range("D2").Value2
    idx = Application.Match(title, names, 0)
    If IsError(idx) Then
        idx = 1: title = names.Cells(1).Value2: panel.Range("D2").Value2 = title
    End If
    DrawCropDays panel.ChartObjects("ProfitDays").Chart, ThisWorkbook.Worksheets("曲线数据"), _
                 db.Cells(SnapshotStart(season), 1).Resize(24), db, CLng(idx), title
End Sub

Private Sub DrawCropDays(ByVal ch As Chart, ByVal curve As Worksheet, ByVal keys As Range, _
                         ByVal db As Worksheet, ByVal idx As Long, ByVal title As String)
    Dim oldRow As Variant, points As Variant, daily(1 To DAYS) As Double, d As Long
    Dim sb As Series, liveSeries As Long
    oldRow = Application.Match(title, keys, 0)
    liveSeries = 1
    If Not IsError(oldRow) Then
        points = db.Cells(keys.Row + oldRow - 1, 4).Resize(1, DAYS).Value2
        For d = 1 To DAYS: daily(d) = points(1, d): Next
        Set sb = ChartSeries(ch, 1)
        sb.Name = "快照": SetSteps sb, daily
        sb.Format.Line.ForeColor.RGB = RGB(110, 117, 134)
        sb.Format.Line.DashStyle = msoLineDash: sb.Format.Line.Weight = 2.5
        liveSeries = 2
    End If
    Do While ch.SeriesCollection.Count > liveSeries
        ch.SeriesCollection(ch.SeriesCollection.Count).Delete
    Loop
    points = curve.Cells(4, idx + 1).Resize(DAYS).Value2
    For d = 1 To DAYS: daily(d) = points(d, 1): Next
    Set sb = ChartSeries(ch, liveSeries)
    sb.Name = "当前": SetSteps sb, daily
    sb.Format.Line.DashStyle = msoLineSolid
    sb.Format.Line.ForeColor.RGB = RGB(20, 121, 119): sb.Format.Line.Weight = 1.75
    ch.HasTitle = True: ch.ChartTitle.Text = title & "  ·  逐日累计净收益 (g)"
    FormatProfitChart ch
End Sub

Private Function ChartSeries(ByVal ch As Chart, ByVal position As Long) As Series
    If position > ch.SeriesCollection.Count Then
        Set ChartSeries = ch.SeriesCollection.NewSeries
    Else
        Set ChartSeries = ch.SeriesCollection(position)
    End If
End Function

Private Sub SetSteps(ByVal s As Series, ByRef profit() As Double)
    Dim x(1 To 55) As Double, y(1 To 55) As Double, d As Long
    x(1) = 1: y(1) = profit(1)
    For d = 2 To DAYS
        x(2 * d - 2) = d: y(2 * d - 2) = profit(d - 1)
        x(2 * d - 1) = d: y(2 * d - 1) = profit(d)
    Next
    s.XValues = x: s.Values = y: s.MarkerStyle = xlMarkerStyleNone
End Sub

Private Sub FormatProfitChart(ByVal ch As Chart)
    With ch
        .HasLegend = True
        .Legend.Position = xlLegendPositionBottom
        .Legend.Font.Size = 10
        .ChartArea.Format.Line.Visible = msoFalse
        .ChartTitle.Font.Size = 14
        .ChartTitle.Font.Color = RGB(32, 55, 58)
        With .Axes(xlValue)
            .HasMajorGridlines = True
            .MajorGridlines.Format.Line.ForeColor.RGB = RGB(225, 232, 233)
            .TickLabels.NumberFormat = "#,##0"
            .TickLabels.Font.Size = 9
            .Format.Line.Visible = msoFalse
            .MajorTickMark = xlTickMarkNone
        End With
        With .Axes(xlCategory)
            .TickLabelPosition = xlLow
            .TickLabels.Font.Size = 10
            .MajorTickMark = xlTickMarkNone
            .Format.Line.ForeColor.RGB = RGB(209, 218, 219)
            If ch.ChartType = xlXYScatterLinesNoMarkers Then
                .MinimumScale = 1: .MaximumScale = 28: .MajorUnit = 3
                .TickLabels.NumberFormat = "0""日"""
                .HasMajorGridlines = False
            End If
        End With
    End With
End Sub