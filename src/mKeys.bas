Attribute VB_Name = "mKeys"
Option Explicit
Option Private Module
'===============================================================================
' Excel 本来のキーの動きを変える。PERSONAL.XLSB を開いたとき (Workbook_Open) に
' ActivateKeys で設定する。
'
'     Ctrl+W   無効にし、押したらステータスバーにその旨を出す。単語を消すつもりで
'              押してウィンドウを閉じてしまう事故を防ぐ。ウィンドウを閉じるときは
'              Ctrl+F4 を使う。
'
' NOTES
'     - Application.OnKey の割り当ては、セルの編集中には効かない (はず。未確認)。
'     - 押したときに動くマクロはブックを変更しないので、undo の履歴は消えない (はず。未確認)。
'===============================================================================

Public Sub ActivateKeys()
    Application.OnKey "^w", "'" & ThisWorkbook.Name & "'!mKeys.CtrlWDisabled"
End Sub

' キーを Excel 本来の動きに戻す
Public Sub DeactivateKeys()
    Application.OnKey "^w"
End Sub

' Ctrl+W に割り当てる。ウィンドウは閉じず、無効にしていることを知らせる
Public Sub CtrlWDisabled()
    Application.StatusBar = "[keys] Ctrl+W is disabled. Use Ctrl+F4 to close the window."
End Sub
