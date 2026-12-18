' Case A fixed version, adapted ONLY for LibreOffice execution.
' Difference from original: Scripting.Dictionary (COM, unavailable on Linux
' LibreOffice, error 323) replaced with parallel arrays + FindKey helper.
' The fix itself (skip quantity-0 / cancelled rows before aggregating,
' guard the average division) is identical to the original fixed.bas.
Option VBASupport 1
Option Compatible
Option Explicit

Function FindKey(keys() As String, n As Long, key As String) As Long
    Dim j As Long
    For j = 1 To n
        If keys(j) = key Then
            FindKey = j
            Exit Function
        End If
    Next j
    FindKey = -1
End Function

Sub AggregateSales()
    Dim wsData As Worksheet, wsOut As Worksheet
    Set wsData = ThisWorkbook.Worksheets("売上データ")
    Set wsOut = ThisWorkbook.Worksheets("集計")

    Dim lastRow As Long
    lastRow = wsData.Cells(wsData.Rows.Count, 1).End(xlUp).Row

    Dim keys() As String, qtys() As Long, amts() As Long, n As Long
    n = 0

    Dim i As Long
    For i = 2 To lastRow
        Dim product As String, qty As Long, price As Long, status As String
        product = wsData.Cells(i, 2).Value
        qty = wsData.Cells(i, 3).Value
        price = wsData.Cells(i, 4).Value
        status = wsData.Cells(i, 5).Value
        ' Skip rows that are out of scope for aggregation.
        If qty = 0 Or status = "キャンセル" Then GoTo NextRow
        Dim idx As Long
        idx = FindKey(keys, n, product)
        If idx < 0 Then
            n = n + 1
            ReDim Preserve keys(1 To n)
            ReDim Preserve qtys(1 To n)
            ReDim Preserve amts(1 To n)
            idx = n
            keys(idx) = product
            qtys(idx) = 0
            amts(idx) = 0
        End If
        qtys(idx) = qtys(idx) + qty
        amts(idx) = amts(idx) + qty * price
NextRow:
    Next i

    wsOut.Cells.Clear
    wsOut.Cells(1, 1).Value = "商品名"
    wsOut.Cells(1, 2).Value = "合計数量"
    wsOut.Cells(1, 3).Value = "合計金額"
    wsOut.Cells(1, 4).Value = "平均単価"

    Dim r As Long
    For r = 1 To n
        wsOut.Cells(r + 1, 1).Value = keys(r)
        wsOut.Cells(r + 1, 2).Value = qtys(r)
        wsOut.Cells(r + 1, 3).Value = amts(r)
        If qtys(r) <> 0 Then
            wsOut.Cells(r + 1, 4).Value = amts(r) / qtys(r)
        Else
            wsOut.Cells(r + 1, 4).Value = 0
        End If
    Next r
End Sub
