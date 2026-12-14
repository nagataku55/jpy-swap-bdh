Attribute VB_Name = "DailyUpdateV2"
Option Explicit

' v2の日次更新。v1の DailyUpdate(スポット取り込み→フォワード計算)をそのまま実行し、
' その後にBOJスワップ・JGBのシートをDBへ取り込む(ExportMarketDataV2.bas)。
' v1の DailyUpdate.bas は変更せず、モジュールとして残したまま呼び出す。
'
'   - RunDailyUpdateV2_Manual : シート上のボタンに割り当てる(MsgBoxで結果表示)
'   - RunDailyUpdateV2_Silent : run_daily_update_v2.ps1(タスクスケジューラ)から呼ぶ
'
' BOJスワップ/JGBの取り込みは、v1側の結果(スポット取り込みの成否)に関係なく実行する
' (別のシート・別のテーブルなので、片方の失敗でもう片方を止める理由が無いため)。
' 再計算はv1側(CalculateFullRebuild)で済んでいるので、ここでは再計算を掛け直さず、
' 完了を待つだけにする(BDHを二重に取得しないため)。
' シートにエラー値やBDH取得待ちのセルがあれば、そのシートだけ送信を中止する。

Private Const RECALC_TIMEOUT_SEC As Long = 60
Private Const CONFIG_SHEET As String = "config_db_v2"


Public Sub RunDailyUpdateV2_Manual()
    DailyUpdate.RunDailyUpdate_Manual
    RunMarketDataStep False
End Sub

Public Sub RunDailyUpdateV2_Silent()
    DailyUpdate.RunDailyUpdate_Silent
    RunMarketDataStep True
End Sub


Private Sub RunMarketDataStep(silent As Boolean)
    Dim msg As String

    If Not SheetExists(CONFIG_SHEET) Then
        DailyUpdate.LogStatus "v2 BOJスワップ/JGB: シート'" & CONFIG_SHEET & "'が無いためスキップしました"
        If Not silent Then MsgBox "シート'" & CONFIG_SHEET & "'が無いため、BOJスワップ/JGBの取り込みはスキップしました。" & _
            vbCrLf & "ExportMarketDataV2.CreateConfigSheetV2 で作成してください。", vbExclamation
        Exit Sub
    End If

    If Not WaitForCalculationDone(RECALC_TIMEOUT_SEC) Then
        DailyUpdate.LogStatus "v2 BOJスワップ/JGB: 中止(再計算が" & RECALC_TIMEOUT_SEC & "秒以内に完了しませんでした)"
        If Not silent Then MsgBox "再計算が完了しないため、BOJスワップ/JGBの取り込みを中止しました。", vbExclamation
        Exit Sub
    End If

    msg = ExportMarketDataV2.RunExportMarketDataV2_Silent()
    DailyUpdate.LogStatus "v2 BOJスワップ/JGB DB取り込み: " & msg

    If Not silent Then
        If InStr(1, msg, "エラー", vbTextCompare) > 0 Then
            MsgBox "BOJスワップ/JGBの取り込みで問題がありました。" & vbCrLf & msg, vbExclamation
        Else
            MsgBox "BOJスワップ/JGBの取り込みが完了しました。" & vbCrLf & msg, vbInformation
        End If
    End If
End Sub


' 再計算は掛けずに、計算中であれば完了を待つ(最大timeoutSec秒)。
Private Function WaitForCalculationDone(timeoutSec As Long) As Boolean
    Dim startTime As Double
    startTime = Timer
    Do While Application.CalculationState <> xlDone
        DoEvents
        If Timer - startTime > timeoutSec Then
            WaitForCalculationDone = False
            Exit Function
        End If
    Loop
    WaitForCalculationDone = True
End Function


Private Function SheetExists(sheetName As String) As Boolean
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Sheets(sheetName)
    On Error GoTo 0
    SheetExists = Not ws Is Nothing
End Function
