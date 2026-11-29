Attribute VB_Name = "mMisc"
Option Explicit
'===============================================================================
' NAME
'     mg, mt - Excel 方眼紙の作成・テーブル風の罫線整形
'
' SYNOPSIS
'     mg [SizePt]
'     mt [headerRows]
'
' DESCRIPTION
'     mg は全列・全行を SizePt (既定 20pt) 四方のマス目に揃える。
'
'     mt は選択範囲を、ヘッダー行数 headerRows (既定 1) の表とみなして罫線を引き直す。
'     線はすべて細い実線。外枠とヘッダーの下は黒、内側の区切り線はグレー (gray400)。
'
'     - 列の区切り: ヘッダーの1行目に値のある列の左に縦線を引く。値のない列 (Excel
'       方眼紙の余白の列) は、左にある値のある列とひとまとまりとみなす。
'     - 行の区切り: データの各行で最初に値のある列を探し、その列が属するまとまりの
'       左端から表の右端まで、行の上に横線を引く。階層のある表 (上と同じ値は空欄に
'       する書き方) で、切れ目の階層に応じた長さの線になる。全部の列が空の行には
'       引かない (上の行の続きとみなす)。
'
'     Excel の罫線の処理は重いので、線は種類ごとに範囲をまとめて一度に引く。隣り合う
'     行・列をまとめると1つの範囲になり内側の線が引かれないため、偶奇に分けてまとめる。
'
' NOTES
'     - ヘッダーの行数は表の行数より小さくする (データ行が1行もなければ何もしない)。
'     - 複数領域の選択には対応しない。
'     - 線の色は先頭の定数 OUTER_COLOR / INNER_HUE_STEP で変えられる。
'
' COMPLETIONS
'     mg              Excel 方眼紙を作成
'     mt              テーブル風の罫線を適用
'===============================================================================

' mt の線の色。外枠とヘッダーの下は黒、内側の区切り線は Tailwind の gray (この段階)
Private Const OUTER_COLOR As Long = 0          ' RGB(0, 0, 0)
Private Const INNER_HUE_STEP As String = "400" ' gray400 (#99A1AF)

Sub mg(Optional SizePt As Long = 20): MakeGrid (SizePt): End Sub
Sub mt(Optional ByVal headerRows As Long = 1): MakeTable (headerRows): End Sub


' -------------------------------------------------------------------

' Excel 方眼紙を作成
Public Sub MakeGrid(Optional SizePt As Long = 20)
    Dim booster As cBooster: Set booster = New cBooster
    On Error GoTo FINALLY

    Columns("A").ColumnWidth = 1
    Columns("A:XFD").ColumnWidth = SizePt / Columns("A").Width
    Rows("1:1048576").RowHeight = Columns("A").Width
    Exit Sub

FINALLY:
    Application.StatusBar = "[mg] E" & Err.Number & ": " & Err.Description
End Sub

Public Sub MakeTable(Optional ByVal headerRows As Long = 1)
    Dim booster As cBooster: Set booster = New cBooster
    On Error GoTo FINALLY

    Dim rng As Range
    Dim colOdd As Range, colEven As Range ' 列の区切り (左端の縦線)。隣り合わないよう偶奇に分ける
    Dim rowOdd As Range, rowEven As Range ' 行の区切り (上端の横線)。同上
    Dim gray As Long

    If TypeName(Selection) <> "Range" Then Exit Sub
    Set rng = Selection
    If rng.Areas.Count > 1 Then Exit Sub
    If headerRows < 1 Or headerRows >= rng.Rows.Count Then Exit Sub
    If Not mColorUtil.TryParseHexColor(mPalette.LookupHex("gray", INNER_HUE_STEP), gray) Then Exit Sub

    TableSeparators rng, headerRows, colOdd, colEven, rowOdd, rowEven

    ' ---- 罫線の適用: 内側 (グレー) → ヘッダーの下と外枠 (黒) の順に、まとめて引く ----
    rng.Borders.LineStyle = xlNone
    ApplyBorder rowOdd, xlEdgeTop, gray
    ApplyBorder rowEven, xlEdgeTop, gray
    ApplyBorder colOdd, xlEdgeLeft, gray
    ApplyBorder colEven, xlEdgeLeft, gray
    ApplyBorder rng.Rows(headerRows), xlEdgeBottom, OUTER_COLOR
    rng.BorderAround LineStyle:=xlContinuous, Weight:=xlThin, Color:=OUTER_COLOR
    Exit Sub

FINALLY:
    Application.StatusBar = "[mt] E" & Err.Number & ": " & Err.Description
End Sub

' 表 rng の区切り線を引く範囲を求める。列の区切りは左端に、行の区切りは上端に線を引く範囲。
' どれも、隣り合う範囲が1つにまとまらないよう偶奇に分けてある (該当がなければ Nothing)
Public Sub TableSeparators(ByVal rng As Range, ByVal headerRows As Long, _
                           ByRef colOdd As Range, ByRef colEven As Range, _
                           ByRef rowOdd As Range, ByRef rowEven As Range)
    Dim vals As Variant
    Dim nRows As Long, nCols As Long
    Dim r As Long, c As Long, k As Long
    Dim fieldStart() As Long          ' 各列が属するまとまり (列) の左端の列番号

    Set colOdd = Nothing: Set colEven = Nothing
    Set rowOdd = Nothing: Set rowEven = Nothing

    nRows = rng.Rows.Count
    nCols = rng.Columns.Count
    vals = rng.Value2
    If Not IsArray(vals) Then Exit Sub ' 1 セルは表にならない

    ' ---- 列のまとまり: ヘッダー1行目に値のある列から、次に値のある列の手前まで ----
    ReDim fieldStart(1 To nCols)
    fieldStart(1) = 1
    For c = 2 To nCols
        If HasValue(vals(1, c)) Then
            fieldStart(c) = c
            k = k + 1
            If k Mod 2 = 0 Then
                Set colEven = UnionSafe(colEven, rng.Columns(c))
            Else
                Set colOdd = UnionSafe(colOdd, rng.Columns(c))
            End If
        Else
            fieldStart(c) = fieldStart(c - 1)
        End If
    Next c

    ' ---- 行の区切り: 最初に値のある列のまとまりの左端から右端まで。空の行には引かない ----
    ' (データの1行目の上はヘッダーの下の線なので、2行目から)
    For r = headerRows + 2 To nRows
        For c = 1 To nCols
            If HasValue(vals(r, c)) Then
                k = fieldStart(c)
                If r Mod 2 = 0 Then
                    Set rowEven = UnionSafe(rowEven, rng.Cells(r, k).Resize(1, nCols - k + 1))
                Else
                    Set rowOdd = UnionSafe(rowOdd, rng.Cells(r, k).Resize(1, nCols - k + 1))
                End If
                Exit For
            End If
        Next c
    Next r
End Sub

' 値があるか (空文字列・空白だけは値なし。エラー値は値あり)
Private Function HasValue(ByVal v As Variant) As Boolean
    If IsError(v) Then
        HasValue = True
    Else
        HasValue = (Len(Trim$(CStr(v))) > 0)
    End If
End Function


' ---- 共通ユーティリティ ----
Private Function UnionSafe(baseRng As Range, addRng As Range) As Range
    If baseRng Is Nothing Then
        Set UnionSafe = addRng
    Else
        Set UnionSafe = Union(baseRng, addRng)
    End If
End Function

' target の各領域の edge に、細い実線を color で引く (複数の領域でも1回の呼び出しで引ける)
Private Sub ApplyBorder(ByVal target As Range, ByVal edge As XlBordersIndex, ByVal color As Long)
    If target Is Nothing Then Exit Sub
    With target.Borders(edge)
        .LineStyle = xlContinuous
        .Weight = xlThin
        .Color = color
    End With
End Sub

