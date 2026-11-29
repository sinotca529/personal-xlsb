Attribute VB_Name = "Test_mMisc"
Option Explicit
'===============================================================================
' mt (表の罫線を引き直す) の結合テスト。
'
' 線を引く範囲は TableSeparators の結果のアドレスで確かめる。
' 実際に引かれた罫線は Python 側 (tests/run.py の check_mt_borders) で UNO から読み戻す
' (LibreOffice の Borders(...).LineStyle は読み出しが常に xlContinuous を返すため)。
' ただし LibreOffice は、複数の領域からなる範囲に罫線を一度に引くと最初の領域にしか
' 引かないので、UNO で確かめるのは外枠・ヘッダーの下・各範囲の最初の領域と色だけにする。
'
' 表 (MtCase シートの A1:E8)。B 列と D 列は方眼紙の余白の列 (ヘッダーに値がない)。
'     |  A   | B |  C  | D |  E   |
'   1 | 部署 |   | 課  |   | 担当 |
'   2 | 営業 |   | 1課 |   | 田中 |
'   3 |      |   |     |   | 鈴木 |   担当だけ変わる → E3 から右に線
'   4 |      |   | 2課 |   | 佐藤 |   課が変わる → C4 から右に線
'   5 |      |   |     |   |      |   空の行 → 線を引かない
'   6 | 開発 |   | 1課 |   | 高橋 |   部署が変わる → A6 から右に線
'   7 |      |   |     |   | 伊藤 |   → E7 から右に線
'   8 |      |   |     | x |      |   余白の列 D に値 → D が属する C のまとまりから線
'===============================================================================

Public Const MT_SHEET As String = "MtCase"

Public Sub Run()
    Dim ws As Object
    Set ws = ActiveWorkbook.Worksheets.Add
    ws.Name = MT_SHEET
    ws.Activate

    ws.Range("A1").Value = "部署": ws.Range("C1").Value = "課": ws.Range("E1").Value = "担当"
    ws.Range("A2").Value = "営業": ws.Range("C2").Value = "1課": ws.Range("E2").Value = "田中"
    ws.Range("E3").Value = "鈴木"
    ws.Range("C4").Value = "2課": ws.Range("E4").Value = "佐藤"
    ws.Range("A6").Value = "開発": ws.Range("C6").Value = "1課": ws.Range("E6").Value = "高橋"
    ws.Range("E7").Value = "伊藤"
    ws.Range("D8").Value = "x"

    ' 範囲外のセルに前から罫線があっても、mt はそれに触らない
    With ws.Range("A10").Borders(xlEdgeTop)
        .LineStyle = xlContinuous
        .Weight = xlThin
    End With

    ' ---- 線を引く範囲 ----
    Dim colOdd As Object, colEven As Object, rowOdd As Object, rowEven As Object
    mMisc.TableSeparators ws.Range("A1:E8"), 1, colOdd, colEven, rowOdd, rowEven
    TestLib.Eq "列の区切り (1 本目、3 本目…): 値のある列 C", Addr(colOdd), "C1:C8"
    TestLib.Eq "列の区切り (2 本目、4 本目…): 値のある列 E", Addr(colEven), "E1:E8"
    TestLib.Eq "行の区切り (奇数行): 担当だけ変わる行は E から", Addr(rowOdd), "E3,E7"
    TestLib.Eq "行の区切り (偶数行): 課・部署の変わる行と、余白の列に値のある行", Addr(rowEven), "C4:E4,A6:E6,C8:E8"

    mMisc.TableSeparators ws.Range("A1:E8"), 3, colOdd, colEven, rowOdd, rowEven
    TestLib.Eq "ヘッダー 3 行: データの 2 行目 (6 行目) から", Addr(rowEven), "A6:E6,C8:E8"
    TestLib.Eq "ヘッダー 3 行: 奇数行は 7 行目だけ", Addr(rowOdd), "E7"

    ws.Range("A1:E8").Select
    TestLib.Eq "mt 1: 例外を投げずに完了する", CallMt(1), 0

    ' ---- ガード条件: 何もせずに抜ける (例外も出さない) ----
    ws.Range("A20:C23").Select
    TestLib.Eq "mt 0: headerRows < 1 でも例外にならない", CallMt(0), 0
    TestLib.Eq "mt 4: headerRows = 行数 (データ行なし) でも例外にならない", CallMt(4), 0
    TestLib.Eq "mt 99: headerRows > 行数 でも例外にならない", CallMt(99), 0
End Sub

' 範囲のアドレス ($ なし)。Nothing なら空文字列
Private Function Addr(ByVal rng As Object) As String
    If rng Is Nothing Then Exit Function
    Addr = rng.Address(False, False)
End Function

' mt を呼び、呼び出し元まで伝播した実行時エラー番号を返す (0 = 正常)
Private Function CallMt(ByVal headerRows As Long) As Long
    On Error GoTo Trapped
    mMisc.mt headerRows
    CallMt = 0
    Exit Function
Trapped:
    CallMt = Err.Number
End Function
