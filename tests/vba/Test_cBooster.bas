Attribute VB_Name = "Test_cBooster"
Option Explicit
'===============================================================================
' cBooster (マクロの実行中だけ画面の更新・イベント・自動計算を止める) のテスト。
'===============================================================================

Public Sub Run()
    Dim before As Long, during As Long, afterUse As Long
    Dim beforeEvents As Boolean

    before = Application.Calculation
    beforeEvents = Application.EnableEvents
    during = CalculationWhileBoosted()
    afterUse = Application.Calculation

    TestLib.Eq "使っている間は計算を手動にする", during, xlCalculationManual
    TestLib.Eq "使い終わったら計算の設定を元に戻す", afterUse, before
    TestLib.Eq "使い終わったらイベントの設定を元に戻す", Application.EnableEvents, beforeEvents
End Sub

' cBooster を作っている間の計算の設定 (この関数を抜けると cBooster は破棄される)
Private Function CalculationWhileBoosted() As Long
    Dim booster As cBooster
    Set booster = New cBooster
    CalculationWhileBoosted = Application.Calculation
End Function
