Attribute VB_Name = "Test_mBorder"
Option Explicit
'===============================================================================
' db (選択範囲の各セルの指定辺の罫線を消す) のテスト。
'
' LibreOffice では Borders(...).LineStyle = xlNone で罫線を消せない (docs/TESTING.md の
' 「再現度の限界」) ので、実際に消えるかは確かめられない。ここでは、どの罫線を消すか
' (BordersToClear) と、db が例外を出さずに終わることを確かめる。
'===============================================================================

Public Sub Run()
    Dim edges() As Long
    Dim n As Long
    Dim ws As Object

    ' ---- 指定の解釈 ----
    n = mBorder.ParseSides("pl", edges)
    TestLib.Eq "ParseSides: p と l で 2 辺", n, 2
    TestLib.Eq "ParseSides: oprl 以外の文字は無視する", mBorder.ParseSides("xyz", edges), 0
    TestLib.Eq "ParseSides: 重複しても 1 辺", mBorder.ParseSides("pp", edges), 1

    ' ---- 消す罫線 ----
    n = mBorder.ParseSides("p", edges)
    TestLib.Eq "上辺 (3x3): 上端と内側の横線", Indices(mBorder.BordersToClear(edges, n, 3, 3)), _
        Indices(Array(xlEdgeTop, xlInsideHorizontal))
    n = mBorder.ParseSides("o", edges)
    TestLib.Eq "下辺 (3x3): 下端と内側の横線", Indices(mBorder.BordersToClear(edges, n, 3, 3)), _
        Indices(Array(xlEdgeBottom, xlInsideHorizontal))
    n = mBorder.ParseSides("lr", edges)
    TestLib.Eq "左右 (3x3): 左端・右端と内側の縦線", Indices(mBorder.BordersToClear(edges, n, 3, 3)), _
        Indices(Array(xlEdgeLeft, xlEdgeRight, xlInsideVertical))
    n = mBorder.ParseSides("oprl", edges)
    TestLib.Eq "全 4 辺 (3x3): 外周と内側の線すべて", Indices(mBorder.BordersToClear(edges, n, 3, 3)), _
        Indices(Array(xlEdgeTop, xlEdgeBottom, xlEdgeLeft, xlEdgeRight, xlInsideHorizontal, xlInsideVertical))
    TestLib.Eq "全 4 辺 (1 行): 内側の横線はない", Indices(mBorder.BordersToClear(edges, n, 1, 3)), _
        Indices(Array(xlEdgeTop, xlEdgeBottom, xlEdgeLeft, xlEdgeRight, xlInsideVertical))
    TestLib.Eq "全 4 辺 (1 セル): 内側の線はない", Indices(mBorder.BordersToClear(edges, n, 1, 1)), _
        Indices(Array(xlEdgeTop, xlEdgeBottom, xlEdgeLeft, xlEdgeRight))

    ' ---- コマンド全体 ----
    Set ws = ActiveWorkbook.Worksheets.Add
    ws.Range("B2:D4").Select
    TestLib.Eq "db p: 例外を投げずに完了する", CallDb("p"), 0
    ws.Range("B2:D4,F2:H4").Select
    TestLib.Eq "db lr: 複数の領域でも例外を投げない", CallDb("lr"), 0
End Sub

' Borders のインデックスの並び (Collection か配列) を "a,b,c" にする
Private Function Indices(ByVal items As Variant) As String
    Dim x As Variant
    Dim s As String
    For Each x In items
        s = s & IIf(Len(s) = 0, "", ",") & CStr(x)
    Next x
    Indices = s
End Function

' db を呼び、呼び出し元まで伝播した実行時エラー番号を返す (0 = 正常)
Private Function CallDb(ByVal sides As String) As Long
    On Error GoTo Trapped
    mBorder.db sides
    CallDb = 0
    Exit Function
Trapped:
    CallDb = Err.Number
End Function
