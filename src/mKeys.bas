Attribute VB_Name = "mKeys"
Option Explicit
Option Private Module
'===============================================================================
' Excel 本来のキーの動きを変える。PERSONAL.XLSB を開いたとき (Workbook_Open) に
' ActivateKeys で設定する。
'
'     Ctrl+W   無効にする (押しても何も起きない)。単語を消すつもりで押して
'              ウィンドウを閉じてしまう事故を防ぐ。
'     Ctrl+S   一度も保存していないブック・読み取り専用のブックでは、F12 と同じ
'              「名前を付けて保存」の画面を出す。それ以外はこれまでどおり上書き保存。
'              新規のブックで Ctrl+S を押すと出る簡易な保存画面 (SharePoint の
'              場所などが出るもの) を避けるため。
'
' NOTES
'     - Application.OnKey の割り当ては、セルの編集中には効かない (はず。未確認)。
'     - Ctrl+F4 (ウィンドウを閉じる) はそのまま。
'===============================================================================

Public Sub ActivateKeys()
    Application.OnKey "^w", ""
    Application.OnKey "^s", "'" & ThisWorkbook.Name & "'!mKeys.SaveOrSaveAs"
End Sub

' キーを Excel 本来の動きに戻す
Public Sub DeactivateKeys()
    Application.OnKey "^w"
    Application.OnKey "^s"
End Sub

' Ctrl+S に割り当てる。上書きできないブックは「名前を付けて保存」の画面を出す
Public Sub SaveOrSaveAs()
    Dim wb As Workbook
    Set wb = ActiveWorkbook
    If wb Is Nothing Then Exit Sub

    On Error GoTo FAILED
    If NeedsSaveAs(wb) Then
        Application.Dialogs(xlDialogSaveAs).Show
    Else
        wb.Save
    End If
    Exit Sub

FAILED:
    Application.StatusBar = "[save] E" & Err.Number & ": " & Err.Description
End Sub

' 上書き保存できず、名前を付けて保存する必要があるか (一度も保存していない・読み取り専用)
Public Function NeedsSaveAs(ByVal wb As Workbook) As Boolean
    NeedsSaveAs = (Len(wb.Path) = 0) Or IsReadOnly(wb)
End Function

' 読み取り専用か。読めなければ (LibreOffice には ReadOnly がない) 読み取り専用ではないとする
Private Function IsReadOnly(ByVal wb As Workbook) As Boolean
    On Error Resume Next
    IsReadOnly = wb.ReadOnly
End Function
