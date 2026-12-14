<#
.SYNOPSIS
    Excelをバックグラウンドで開き、DailyUpdateV2.RunDailyUpdateV2_Silent を実行する(v2)。
    Bloombergの引け値更新後(16:30頃)にWindowsタスクスケジューラから起動する想定。

.DESCRIPTION
    - Excelを非表示(Visible=$false)で起動し、指定ワークブックを開く
    - AutomationSecurityをmsoAutomationSecurityLow(1)にして、
      マクロ有効化の確認ダイアログを出さずにマクロを実行できるようにする(無人実行のため)
    - DailyUpdateV2.RunDailyUpdateV2_Silent を実行(v1のDailyUpdate一式
      (再計算待ち→エラーチェック→保存→CSV監査出力→スポット取り込み→フォワード計算)の後に、
      BOJスワップ・JGBのシートをSQLiteに取り込む(ExportMarketDataV2.bas)。
      結果はワークブック内のUpdateLogシートに記録される)
    - 処理後は必ずExcelを終了させる(COMオブジェクトが残りEXCEL.EXEが
      ゾンビ化しないよう、tryブロックの外でも確実にQuitする)

.PARAMETER WorkbookPath
    v1の各.bas に加えて DailyUpdateV2.bas / ExportMarketDataV2.bas を組み込んだ
    マクロ有効ブック(.xlsm)のフルパス。

.NOTES
    - 事前に v2フォルダで `uvicorn main_v2:app` を起動しておくこと(start_api_server_v2.ps1)
      (タスクスケジューラの別タスクとして常駐起動するか、このスクリプトの前段で起動する)。
    - Bloomberg Terminalは対話ログインが前提のため、このタスクは
      「ユーザーがログオンしているときのみ実行する」設定でタスクスケジューラに登録すること
      (ユーザー未ログオン状態でのBloomberg接続は別製品(B-PIPE/Server API)が必要)。

.EXAMPLE
    powershell -ExecutionPolicy Bypass -File v2\run_daily_update_v2.ps1 -WorkbookPath "C:\python\swap\jpy_tona_data.xlsm"
#>
param(
    [Parameter(Mandatory = $true)]
    [string]$WorkbookPath
)

$ErrorActionPreference = "Stop"

if (-not (Test-Path -LiteralPath $WorkbookPath)) {
    Write-Error "workbook not found: $WorkbookPath"
    exit 1
}
$WorkbookPath = (Resolve-Path -LiteralPath $WorkbookPath).Path

$excel = $null
$workbook = $null
$exitCode = 0

try {
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $excel.AutomationSecurity = 1   # msoAutomationSecurityLow: 確認ダイアログなしでマクロを実行する

    $workbook = $excel.Workbooks.Open($WorkbookPath)
    $excel.Run("DailyUpdateV2.RunDailyUpdateV2_Silent")
    $workbook.Save()

    Write-Output "done: $WorkbookPath"
}
catch {
    Write-Error "run_daily_update_v2 failed: $($_.Exception.Message)"
    $exitCode = 1
}
finally {
    if ($workbook) {
        $workbook.Close($false)
        [System.Runtime.InteropServices.Marshal]::ReleaseComObject($workbook) | Out-Null
    }
    if ($excel) {
        $excel.Quit()
        [System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel) | Out-Null
    }
    [System.GC]::Collect()
    [System.GC]::WaitForPendingFinalizers()
}

exit $exitCode

