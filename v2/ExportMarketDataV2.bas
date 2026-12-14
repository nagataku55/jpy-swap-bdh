Attribute VB_Name = "ExportMarketDataV2"
Option Explicit

' v2: BOJスワップ・JGBのシート(ワイド形式)を読み、FastAPI(v2/main_v2.py)の
' /v2/marketdata エンドポイントへJSONでPOSTしてSQLite(swap_history.db)に取り込む。
'
' どのシートをどのデータセットとして送るかは config_db_v2 シートで指定する
' (シート名・列位置をコードに埋め込まない)。初回は CreateConfigSheetV2 を実行すると
' 雛形ができるので、実際のシート名・レイアウトに合わせて書き換える。
'
'   config_db_v2 の列:
'     A: SheetName     データのあるシート名
'     B: Dataset       BOJ_SWAP または JGB
'     C: DateCol       日付のある列(列記号。例: B)
'     D: HeaderRow     列名(2027Jan / JGB20 など)のある行番号
'     E: DataStartRow  データの先頭行番号
'     F: FirstValueCol 最初のレート列(列記号。例: C)。ここから列名のある最終列までを読む
'     G: Active        TRUE=送信する / FALSE=送信しない
'
' セルの扱い:
'   - 数値      : そのまま%表記で送る(小数への変換はサーバー側で行う)
'   - 空欄      : null として送り、DBには rate=NULL の行として保存される
'   - 文字列    : null として送る(件数をメッセージに出す)。ただし "Requesting" を含む
'                 (BDHの取得待ち)場合は、そのシートの送信を中止する
'   - エラー値  : そのシートの送信を中止する(中途半端なデータを残さないため。v1と同じ考え方)
'   - 日付が入っていない行は読み飛ばす。日付の並び(降順/昇順)は問わない
'
' 列名のセルが日付型(書式で 2027Jan と表示しているだけ)の場合も、"2027Jan" の形に
' 変換して送る(Excelの言語設定に関係なく英語の月名にする)。
'
' 事前に v2 フォルダで `uvicorn main_v2:app` を起動しておくこと。

Private Const API_URL As String = "http://127.0.0.1:8000/v2/marketdata"
Public Const CONFIG_SHEET As String = "config_db_v2"
Private Const CCY As String = "JPY"


' シート上のボタンに割り当てる(結果をMsgBoxで表示し、UpdateLogシートにも記録する)
Public Sub RunExportMarketDataV2_Manual()
    Dim msg As String
    msg = DoExportAll()
    DailyUpdate.LogStatus "BOJスワップ/JGB DB取り込み(手動実行): " & msg

    If InStr(1, msg, "エラー", vbTextCompare) > 0 Then
        MsgBox msg, vbExclamation
    Else
        MsgBox msg, vbInformation
    End If
End Sub

' DailyUpdateV2.bas 等の無人実行から呼ぶ静音版。結果メッセージを返す(ログは呼び出し側で書く)。
' 1シートでも失敗があれば、メッセージは "エラー" で始まる。
Public Function RunExportMarketDataV2_Silent() As String
    RunExportMarketDataV2_Silent = DoExportAll()
End Function


' config_db_v2 の Active な行を順に送信し、シートごとの結果を " / " でつないで返す。
Private Function DoExportAll() As String
    Dim cfg As Worksheet
    Dim r As Long, lastRow As Long
    Dim results As String, oneMsg As String
    Dim nSheets As Long, nErrors As Long

    On Error Resume Next
    Set cfg = ThisWorkbook.Sheets(CONFIG_SHEET)
    On Error GoTo 0
    If cfg Is Nothing Then
        DoExportAll = "エラー: シート'" & CONFIG_SHEET & "'がありません(CreateConfigSheetV2で作成してください)"
        Exit Function
    End If

    lastRow = cfg.Cells(cfg.Rows.Count, 1).End(xlUp).Row
    For r = 2 To lastRow
        If IsActiveRow(cfg, r) Then
            nSheets = nSheets + 1
            oneMsg = ExportOneSheet( _
                Trim(CStr(cfg.Cells(r, 1).Value)), _
                UCase(Trim(CStr(cfg.Cells(r, 2).Value))), _
                Trim(CStr(cfg.Cells(r, 3).Value)), _
                CLng(Val(cfg.Cells(r, 4).Value)), _
                CLng(Val(cfg.Cells(r, 5).Value)), _
                Trim(CStr(cfg.Cells(r, 6).Value)))
            If InStr(1, oneMsg, "エラー", vbTextCompare) > 0 Then nErrors = nErrors + 1
            If results <> "" Then results = results & " / "
            results = results & oneMsg
        End If
    Next r

    If nSheets = 0 Then
        DoExportAll = "エラー: " & CONFIG_SHEET & "にActive=TRUEの行がありません"
    ElseIf nErrors > 0 Then
        DoExportAll = "エラーあり(" & nErrors & "/" & nSheets & "シート): " & results
    Else
        DoExportAll = "取り込み完了(" & nSheets & "シート): " & results
    End If
End Function


' 1行目(見出し)や注記行を除き、A列にシート名がありG列がTRUEの行だけを対象にする。
Private Function IsActiveRow(cfg As Worksheet, r As Long) As Boolean
    Dim sheetName As String, act As Variant
    sheetName = Trim(CStr(cfg.Cells(r, 1).Value))
    If sheetName = "" Or Left(sheetName, 1) = "※" Then Exit Function

    act = cfg.Cells(r, 7).Value
    If VarType(act) = vbBoolean Then
        IsActiveRow = act
    Else
        IsActiveRow = (UCase(Trim(CStr(act))) = "TRUE")
    End If
End Function


' 1シート分を読み、/v2/marketdata へPOSTする。結果メッセージ(1行)を返す。
Private Function ExportOneSheet(sheetName As String, dataset As String, dateColLetter As String, _
                                headerRow As Long, dataStartRow As Long, firstColLetter As String) As String
    Dim ws As Worksheet
    Dim dateCol As Long, firstCol As Long, lastCol As Long, lastRow As Long
    Dim r As Long, c As Long, n As Long, nNull As Long, nText As Long
    Dim labels() As String
    Dim parts() As String
    Dim v As Variant, d As Variant
    Dim dateStr As String, rateStr As String
    Dim body As String, resp As Variant
    Dim prefix As String

    prefix = "[" & sheetName & "→" & dataset & "] "

    If dataset <> "BOJ_SWAP" And dataset <> "JGB" Then
        ExportOneSheet = prefix & "エラー: DatasetはBOJ_SWAPかJGBを指定してください"
        Exit Function
    End If

    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(sheetName)
    On Error GoTo 0
    If ws Is Nothing Then
        ExportOneSheet = prefix & "エラー: シートが見つかりません"
        Exit Function
    End If

    ' 列記号(B, C, AA など)を列番号に変換する。不正な記号なら0のまま
    On Error Resume Next
    dateCol = ws.Range(dateColLetter & "1").Column
    firstCol = ws.Range(firstColLetter & "1").Column
    On Error GoTo 0
    If dateCol = 0 Or firstCol = 0 Or headerRow < 1 Or dataStartRow <= headerRow Then
        ExportOneSheet = prefix & "エラー: " & CONFIG_SHEET & "の列/行の指定が不正です"
        Exit Function
    End If

    lastCol = ws.Cells(headerRow, ws.Columns.Count).End(xlToLeft).Column
    lastRow = ws.Cells(ws.Rows.Count, dateCol).End(xlUp).Row
    If lastCol < firstCol Or lastRow < dataStartRow Then
        ExportOneSheet = prefix & "エラー: データ範囲が見つかりません"
        Exit Function
    End If

    ' 列名を先に読んでおく(空欄の列は送らない)
    ReDim labels(firstCol To lastCol)
    For c = firstCol To lastCol
        labels(c) = HeaderLabel(ws.Cells(headerRow, c).Value)
    Next c

    ReDim parts(1 To (lastRow - dataStartRow + 1) * (lastCol - firstCol + 1))
    n = 0

    For r = dataStartRow To lastRow
        d = ws.Cells(r, dateCol).Value
        If IsError(d) Then
            ExportOneSheet = prefix & "エラー: 日付セル" & ws.Cells(r, dateCol).Address(False, False) & _
                             "がエラー値のため中止しました"
            Exit Function
        End If
        If IsDate(d) And Not IsEmpty(d) Then
            dateStr = Format(CDate(d), "yyyy-mm-dd")
            For c = firstCol To lastCol
                If labels(c) <> "" Then
                    v = ws.Cells(r, c).Value
                    If IsError(v) Then
                        ExportOneSheet = prefix & "エラー: " & ws.Cells(r, c).Address(False, False) & _
                                         "がエラー値のため中止しました(このシートは送信していません)"
                        Exit Function
                    ElseIf IsEmpty(v) Then
                        rateStr = "null"
                        nNull = nNull + 1
                    ElseIf IsNumeric(v) And VarType(v) <> vbString And VarType(v) <> vbBoolean Then
                        rateStr = Replace(CStr(v), ",", ".")
                    Else
                        If InStr(1, CStr(v), "Requesting", vbTextCompare) > 0 Then
                            ExportOneSheet = prefix & "エラー: " & ws.Cells(r, c).Address(False, False) & _
                                             "がBDH取得待ちのため中止しました"
                            Exit Function
                        End If
                        If Trim(CStr(v)) <> "" Then nText = nText + 1
                        rateStr = "null"
                        nNull = nNull + 1
                    End If
                    n = n + 1
                    parts(n) = "{""as_of_date"":""" & dateStr & """,""label"":""" & JsonEscape(labels(c)) & _
                               """,""rate_pct"":" & rateStr & "}"
                End If
            Next c
        End If
    Next r

    If n = 0 Then
        ExportOneSheet = prefix & "エラー: 送信するデータがありません"
        Exit Function
    End If
    ReDim Preserve parts(1 To n)

    body = "{""dataset"":""" & dataset & """,""ccy"":""" & CCY & """,""source"":""EXCEL_VBA""," & _
           """sheet"":""" & JsonEscape(sheetName) & """,""rows"":[" & Join(parts, ",") & "]}"

    resp = HttpPostJson(API_URL, body)
    If IsError(resp) Then
        ExportOneSheet = prefix & "エラー: FastAPIサーバー(v2: uvicorn main_v2:app)への送信に失敗しました"
    Else
        ExportOneSheet = prefix & n & "件送信(うち空欄" & nNull & "件"
        If nText > 0 Then ExportOneSheet = ExportOneSheet & "、文字列→null " & nText & "件"
        ExportOneSheet = ExportOneSheet & "): " & resp
    End If
End Function


' 列名セルの値を文字列にする。日付型なら "2027Jan" の形(英語の月名)にする。
Private Function HeaderLabel(v As Variant) As String
    Dim mon As Variant
    If IsError(v) Or IsEmpty(v) Then
        HeaderLabel = ""
    ElseIf VarType(v) = vbDate Then
        mon = Array("Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec")
        HeaderLabel = CStr(Year(v)) & mon(Month(v) - 1)
    Else
        HeaderLabel = Trim(CStr(v))
    End If
End Function


Private Function JsonEscape(s As String) As String
    JsonEscape = Replace(Replace(s, "\", "\\"), """", "\""")
End Function


' 成功時はレスポンス本文(String)、失敗時はCVErr(...)を返す
Private Function HttpPostJson(url As String, jsonBody As String) As Variant
    Dim http As Object

    On Error GoTo ErrHandler
    Set http = CreateObject("WinHttp.WinHttpRequest.5.1")
    http.SetTimeouts 2000, 2000, 10000, 60000
    http.Open "POST", url, False
    http.SetRequestHeader "Content-Type", "application/json; charset=utf-8"
    http.Send jsonBody

    If http.Status <> 200 Then
        HttpPostJson = CVErr(xlErrValue)
        Exit Function
    End If

    HttpPostJson = http.responseText
    Exit Function

ErrHandler:
    HttpPostJson = CVErr(xlErrNA)
End Function


' config_db_v2 シートの雛形を作る(既にあれば何もしない)。
' シート名・列位置は例なので、実際のシートに合わせて書き換えること。
Public Sub CreateConfigSheetV2()
    Dim ws As Worksheet

    On Error Resume Next
    Set ws = ThisWorkbook.Sheets(CONFIG_SHEET)
    On Error GoTo 0
    If Not ws Is Nothing Then
        MsgBox "シート'" & CONFIG_SHEET & "'は既にあります。", vbInformation
        Exit Sub
    End If

    Set ws = ThisWorkbook.Sheets.Add(After:=ThisWorkbook.Sheets(ThisWorkbook.Sheets.Count))
    ws.Name = CONFIG_SHEET

    ws.Range("A1:G1").Value = Array("SheetName", "Dataset", "DateCol", "HeaderRow", "DataStartRow", "FirstValueCol", "Active")
    ws.Range("A1:G1").Font.Bold = True
    ws.Range("A2:G2").Value = Array("BOJ_Swap_Hist", "BOJ_SWAP", "B", 2, 3, "C", True)
    ws.Range("A3:G3").Value = Array("JGB_Hist", "JGB", "B", 2, 3, "C", True)

    ws.Range("A5").Value = "※ 2・3行目は例です。実際のシート名・日付列・列名の行・データ開始行・最初のレート列に書き換えてください。"
    ws.Range("A6").Value = "※ DatasetはBOJ_SWAP(列名例: 2027Jan)かJGB(列名例: JGB20)。空欄セルはDBにNULLとして保存されます。"
    ws.Range("A7").Value = "※ 送信を止めたいシートはActiveをFALSEにしてください。"
    ws.Columns("A:G").AutoFit
    ws.Columns("A").ColumnWidth = 18

    MsgBox "シート'" & CONFIG_SHEET & "'を作成しました。例の行を実際のシートに合わせて書き換えてください。", vbInformation
End Sub
