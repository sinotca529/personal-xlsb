Attribute VB_Name = "Test_mKeys"
Option Explicit
'===============================================================================
' mKeys (Ctrl+W の無効化) のテスト。
'
' キーの割り当て (Application.OnKey) は LibreOffice では失敗し、ステータスバーは読み戻せない
' ので、Ctrl+W に割り当てるマクロが例外を出さずに終わることだけを確かめる。
'===============================================================================

Public Sub Run()
    TestLib.Eq "Ctrl+W に割り当てるマクロが例外を出さない", CallCtrlW(), ""
End Sub

Private Function CallCtrlW() As String
    On Error GoTo FAILED
    mKeys.CtrlWDisabled
    Exit Function
FAILED:
    CallCtrlW = "E" & Err.Number & " " & Err.Description
End Function
