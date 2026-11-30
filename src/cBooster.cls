VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "cBooster"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' マクロの実行中だけ、画面の更新・イベント・自動計算を止める (終わったら元に戻す)。
' セルを書き換えるたびに再計算や描画が走るのを防いで速くする。

Private c As XlCalculation
Private s As Boolean
Private e As Boolean
Private calcSaved As Boolean ' 計算の設定を読めたか (ブックが開かれていないと読めないことがある)

Private Sub Class_Initialize()
    s = Application.ScreenUpdating
    e = Application.EnableEvents
    Application.ScreenUpdating = False
    Application.EnableEvents = False

    On Error Resume Next
    c = Application.Calculation
    calcSaved = (Err.Number = 0)
    If calcSaved Then Application.Calculation = xlCalculationManual
    On Error GoTo 0
End Sub

Private Sub Class_Terminate()
    On Error Resume Next
    If calcSaved Then Application.Calculation = c
    Application.ScreenUpdating = s
    Application.EnableEvents = e
End Sub
