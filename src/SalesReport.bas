Attribute VB_Name = "SalesReport"
Option Explicit

' 売上集計マクロ：「データ」シートから「店舗別売上」と「月別推移」のシートを作る
' 「データ」シートの「集計する」ボタンから SummarizeByStore を実行する
Sub SummarizeByStore()
    Dim wsData As Worksheet
    Dim wsOut As Worksheet
    Dim lastRow As Long
    Dim data As Variant
    Dim qty As Object      ' 店舗 → 数量の合計
    Dim sales As Object    ' 店舗 → 売上の合計
    Dim i As Long
    Dim store As String
    Dim key As Variant
    Dim r As Long
    Dim co As ChartObject
    Dim lastCol As Long
    Dim colStore As Long
    Dim colPrice As Long
    Dim colQty As Long
    Dim colDate As Long

    ' 1. データをまとめて配列に読み込む
    Set wsData = ThisWorkbook.Worksheets("データ")
    lastRow = wsData.Cells(wsData.Rows.Count, "A").End(xlUp).Row
    lastCol = wsData.Cells(1, wsData.Columns.Count).End(xlToLeft).Column
    data = wsData.Range(wsData.Cells(2, 1), wsData.Cells(lastRow, lastCol)).Value

    ' 見出しの名前で、何列目にあるかを探す
    colStore = FindCol(wsData, "店舗")
    colPrice = FindCol(wsData, "単価")
    colQty = FindCol(wsData, "数量")
    colDate = FindCol(wsData, "日付")

    ' 2. 店舗ごとに足し上げる
    Set qty = CreateObject("Scripting.Dictionary")
    Set sales = CreateObject("Scripting.Dictionary")

    For i = 1 To UBound(data, 1)
        store = data(i, colStore)
        qty(store) = qty(store) + data(i, colQty)
        sales(store) = sales(store) + data(i, colPrice) * data(i, colQty)
    Next i

    ' 3. 前回の「店舗別売上」シートがあれば消す
    Application.DisplayAlerts = False
    On Error Resume Next
    ThisWorkbook.Worksheets("店舗別売上").Delete
    On Error GoTo 0
    Application.DisplayAlerts = True

    ' 4. 新しいシートを作って書き出す
    Set wsOut = ThisWorkbook.Worksheets.Add(After:=wsData)
    wsOut.Name = "店舗別売上"

    wsOut.Range("A1:C1").Value = Array("店舗", "数量", "売上")
    r = 2
    For Each key In sales.Keys
        wsOut.Cells(r, 1).Value = key
        wsOut.Cells(r, 2).Value = qty(key)
        wsOut.Cells(r, 3).Value = sales(key)
        r = r + 1
    Next key

    ' 5. 売上の多い順に並べ替える（見出しの1行目は動かさない）
    wsOut.Range("A1:C" & r - 1).Sort _
        Key1:=wsOut.Range("C1"), Order1:=xlDescending, Header:=xlYes

    ' 6. 合計行を入れる（値ではなくSUM関数）
    wsOut.Cells(r, 1).Value = "合計"
    wsOut.Cells(r, 2).Formula = "=SUM(B2:B" & r - 1 & ")"
    wsOut.Cells(r, 3).Formula = "=SUM(C2:C" & r - 1 & ")"

    ' 7. 見た目を整える
    With wsOut.Range("A1:C1")
        .Font.Bold = True
        .Font.Color = RGB(255, 255, 255)
        .Interior.Color = RGB(68, 114, 196)
    End With
    wsOut.Range("A" & r & ":C" & r).Font.Bold = True
    wsOut.Range("B2:B" & r).NumberFormat = "#,##0"
    wsOut.Range("C2:C" & r).NumberFormat = "#,##0""円"""
    wsOut.Columns("A:C").AutoFit

    ' 8. 棒グラフを作る（合計行は入れない）
    Set co = wsOut.ChartObjects.Add( _
        Left:=wsOut.Range("E2").Left, Top:=wsOut.Range("E2").Top, _
        Width:=420, Height:=260)
    With co.Chart
        .ChartType = xlColumnClustered
        .SetSourceData Source:=wsOut.Range("A1:A" & r - 1 & ",C1:C" & r - 1)
        .HasTitle = True
        .ChartTitle.Text = "店舗別売上"
        .HasLegend = False
    End With

    ' 9. 月別推移のシートも作る（下の MakeMonthlySheet を呼ぶ）
    MakeMonthlySheet data, colDate, colStore, colPrice, colQty

    MsgBox "店舗別売上と月別推移を作りました"
End Sub

' 1行目から見出しを探して、その列番号を返す。見つからなければ止める
Private Function FindCol(ws As Worksheet, headerName As String) As Long
    Dim found As Range
    Set found = ws.Rows(1).Find(What:=headerName, LookAt:=xlWhole)
    If found Is Nothing Then
        MsgBox "「" & ws.Name & "」シートの1行目に、見出し「" & headerName & "」がありません。", vbExclamation
        End
    End If
    FindCol = found.Column
End Function

' 月ごと・店舗ごとの売上を「月別推移」シートに書き出し、折れ線グラフを付ける
Private Sub MakeMonthlySheet(data As Variant, colDate As Long, colStore As Long, _
        colPrice As Long, colQty As Long)
    Dim months As Object   ' 月 → 書き出す行番号
    Dim stores As Object   ' 店舗 → 書き出す列番号
    Dim total As Object    ' "月|店舗" → 売上の合計
    Dim ws As Worksheet
    Dim co As ChartObject
    Dim i As Long
    Dim m As String
    Dim s As String
    Dim k As Variant
    Dim lastR As Long
    Dim lastC As Long

    Set months = CreateObject("Scripting.Dictionary")
    Set stores = CreateObject("Scripting.Dictionary")
    Set total = CreateObject("Scripting.Dictionary")

    ' 1. 月と店舗の組み合わせごとに足し上げる
    For i = 1 To UBound(data, 1)
        m = Format(data(i, colDate), "yyyy/mm")
        s = data(i, colStore)
        If Not months.Exists(m) Then months.Add m, months.Count + 2   ' 2行目から下へ
        If Not stores.Exists(s) Then stores.Add s, stores.Count + 2   ' B列から右へ
        total(m & "|" & s) = total(m & "|" & s) + data(i, colPrice) * data(i, colQty)
    Next i

    ' 2. 前回の「月別推移」シートがあれば消して、いちばん右に作り直す
    Application.DisplayAlerts = False
    On Error Resume Next
    ThisWorkbook.Worksheets("月別推移").Delete
    On Error GoTo 0
    Application.DisplayAlerts = True
    Set ws = ThisWorkbook.Worksheets.Add( _
        After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
    ws.Name = "月別推移"

    ' 3. 見出し（1行目に店舗、A列に月）
    ws.Columns(1).NumberFormat = "@"   ' A列は文字として扱う（2026/08 が日付に化けないように）
    ws.Cells(1, 1).Value = "月"
    For Each k In stores.Keys
        ws.Cells(1, stores(k)).Value = k
    Next k
    For Each k In months.Keys
        ws.Cells(months(k), 1).Value = k
    Next k

    ' 4. 中身（"月|店舗" を分けて、行と列の番号を引く）
    For Each k In total.Keys
        m = Split(k, "|")(0)
        s = Split(k, "|")(1)
        ws.Cells(months(m), stores(s)).Value = total(k)
    Next k

    ' 5. 見た目を整える
    lastR = months.Count + 1
    lastC = stores.Count + 1
    With ws.Range(ws.Cells(1, 1), ws.Cells(1, lastC))
        .Font.Bold = True
        .Font.Color = RGB(255, 255, 255)
        .Interior.Color = RGB(68, 114, 196)
    End With
    ws.Range(ws.Cells(2, 2), ws.Cells(lastR, lastC)).NumberFormat = "#,##0""円"""
    ws.Range(ws.Cells(1, 1), ws.Cells(lastR, lastC)).Columns.AutoFit

    ' 6. 折れ線グラフ（表の2列右に置く）
    Set co = ws.ChartObjects.Add( _
        Left:=ws.Cells(2, lastC + 2).Left, Top:=ws.Cells(2, lastC + 2).Top, _
        Width:=420, Height:=260)
    With co.Chart
        .ChartType = xlLineMarkers
        .SetSourceData Source:=ws.Range(ws.Cells(1, 1), ws.Cells(lastR, lastC)), PlotBy:=xlColumns
        .HasTitle = True
        .ChartTitle.Text = "月別売上の推移"
        .HasLegend = True
    End With
End Sub
