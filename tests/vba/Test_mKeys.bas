Attribute VB_Name = "Test_mKeys"
Option Explicit
'===============================================================================
' mKeys (Ctrl+W / Ctrl+S の割り当て) のテスト。
'
' 「名前を付けて保存」の画面を出すかの判定 (NeedsSaveAs) だけを確かめる。
' 画面そのもの (Application.Dialogs) は LibreOffice で出すと応答待ちで止まるおそれが
' あり、キーの割り当て (Application.OnKey) は LibreOffice では失敗するので動かさない。
' 読み取り専用のブックは LibreOffice で作れない (ReadOnly もない) ので確かめない。
'
' 判定には別のブックを作って使い、後のテストに影響しないよう必ず閉じて元のブックに戻る。
'===============================================================================

Public Sub Run()
    Dim orig As Object, wb As Object
    Dim file As String
    Dim finished As Boolean

    Set orig = ActiveWorkbook
    Set wb = Workbooks.Add
    On Error GoTo CLEANUP

    TestLib.IsTrue "一度も保存していないブックは名前を付けて保存", mKeys.NeedsSaveAs(wb)

    file = Environ$("TMPDIR")
    If Len(file) = 0 Then file = "/tmp"
    file = file & "/keys_test_" & CStr(CLng(Timer)) & ".xlsx"
    wb.SaveAs file
    TestLib.IsFalse "保存済みのブックは上書き保存", mKeys.NeedsSaveAs(wb)
    finished = True

CLEANUP:
    ' (Err.Number は使わない。LibreOffice では中で握りつぶしたエラーが残るため)
    If Not finished Then TestLib.Failed "Test_mKeys が途中で失敗した", "E" & Err.Number & ": " & Err.Description
    On Error Resume Next
    wb.Close False
    orig.Activate
    If Len(file) > 0 Then Kill file
End Sub
