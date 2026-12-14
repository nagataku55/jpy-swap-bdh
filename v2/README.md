# v2: BOJスワップ・JGBのDB保存とPower Query取り込み

v1(リポジトリ直下)のスポット取り込み・フォワード計算はそのままに、Excel(BDH)にある
**BOJスワップ**(列名例 `2027Jan`)と**JGB**(列名例 `JGB20`)のシートを、同じSQLite
(`swap_history.db`)に保存し、分析ExcelのPower Queryから読めるようにする。

**v1のファイルは一切変更していない。** v2はv1のモジュールを読み込んで機能を足す形なので、
v1のエンドポイント・VBA・Power Queryの接続先(`http://127.0.0.1:8000/...`)はそのまま使える。

## 追加したファイル

| ファイル | 役割 |
|---|---|
| `main_v2.py` | FastAPIアプリ。v1の`main.app`を読み込み、`/v2/...`のエンドポイントを追加したもの。v1の`uvicorn main:app`の代わりに`uvicorn main_v2:app`で起動する |
| `market_store.py` | `boj_swap_history` / `jgb_history` テーブルの作成・UPSERT・読み出し。DBはv1と同じ`swap_history.db`(リポジトリ直下) |
| `ExportMarketDataV2.bas` | `config_db_v2`シートに書いたシートを読み、`/v2/marketdata`へPOSTする。`CreateConfigSheetV2`で設定シートの雛形を作れる |
| `DailyUpdateV2.bas` | v1の`DailyUpdate`一式を実行した後に、BOJスワップ/JGBを取り込む |
| `run_daily_update_v2.ps1` | タスクスケジューラ用。`DailyUpdateV2.RunDailyUpdateV2_Silent`を実行する |
| `start_api_server_v2.ps1` | ログオン時用。`v2`フォルダで`uvicorn main_v2:app`を起動する(多重起動チェックはv1と同じ) |
| `test_market_store.py` | `market_store.py`の動作確認(QuantLib・FastAPI不要、一時DBを使う) |

## セットアップ

1. **サーバーをv2に切り替える**
   v1のサーバー(`uvicorn main:app`)を止め、`v2`フォルダで起動する。ポートは同じ8000。
   ```
   cd v2
   uvicorn main_v2:app
   ```
   タスクスケジューラに登録している場合は、`SwapHistory_ApiServer`の実行ファイルを差し替える:
   ```
   schtasks /Create /F /TN "SwapHistory_ApiServer" /TR "powershell -ExecutionPolicy Bypass -File C:\python\swap\v2\start_api_server_v2.ps1 -ProjectDir C:\python\swap" /SC ONLOGON /RL LIMITED
   ```
2. **VBAモジュールを追加する**(v1のモジュールは残したまま)
   `.xlsm`のVBEditorで「ファイルのインポート」→ `v2\ExportMarketDataV2.bas`、`v2\DailyUpdateV2.bas`
3. **設定シートを作る**
   `ExportMarketDataV2.CreateConfigSheetV2`を実行 → `config_db_v2`シートができる。
   例の2行を、実際のシートに合わせて書き換える。

   | SheetName | Dataset | DateCol | HeaderRow | DataStartRow | FirstValueCol | Active |
   |---|---|---|---|---|---|---|
   | (BOJスワップのシート名) | BOJ_SWAP | B | 2 | 3 | C | TRUE |
   | (JGBのシート名) | JGB | B | 2 | 3 | C | TRUE |

   - `DateCol` / `FirstValueCol` は列記号、`HeaderRow` / `DataStartRow` は行番号
   - `FirstValueCol`から、`HeaderRow`の最終列(列名のある最後の列)までを読む。列名が空欄の列は送らない
   - 日付の並びは降順・昇順どちらでもよい。日付が空欄の行は読み飛ばす
4. **動作確認**: `ExportMarketDataV2.RunExportMarketDataV2_Manual`を実行 → 件数がMsgBoxに出る
5. **日次の自動実行を切り替える**: `SwapHistory_DailyUpdate`の実行ファイルを差し替える
   ```
   schtasks /Create /F /TN "SwapHistory_DailyUpdate" /TR "powershell -ExecutionPolicy Bypass -File C:\python\swap\v2\run_daily_update_v2.ps1 -WorkbookPath C:\python\swap\jpy_tona_data.xlsm" /SC DAILY /ST 16:30 /RL LIMITED
   ```
   手動のボタンは`DailyUpdateV2.RunDailyUpdateV2_Manual`に割り当て直す。

CSV監査ログも残したい場合は、v1の`config_csv`シートにBOJスワップ/JGBのシートの行を追加するだけでよい
(`ExportHistLevels`は設定シート駆動なのでコード変更不要)。

## セルの扱い

| セル | 送信 | DB |
|---|---|---|
| 数値(%表記) | そのまま | 小数で保存(`0.751` → `0.00751`。v1と同じ単位) |
| 空欄 | `null` | `rate = NULL` の行として保存 |
| 文字列(`#N/A N/A`など) | `null` | `rate = NULL`(件数をメッセージに表示) |
| `Requesting`を含む文字列(BDH取得待ち) | そのシートは送信中止 | 変更なし |
| エラー値(`#N/A`など) | そのシートは送信中止 | 変更なし |

- 同じ(日付, 列名)は**UPSERT**。Excelのシートが正データなので、再取り込みすると空欄だったセルに値が入れば値で、
  値があったセルが空欄になっていればNULLで上書きされる
- シートの取得期間から外れた古い日付の行は、DBに残ったまま(削除しない)
- 列名のセルが日付型(表示形式で`2027Jan`に見せている)の場合も、`2027Jan`の形(英語の月名)に変換して送る

## 分析ExcelへのPower Query取り込み

「データ」→「データの取得」→「Web」で以下のURLを指定し、`rows`をテーブルに変換する(v1の`/swaphistory`と同じ手順)。

| URL | 列 |
|---|---|
| `http://127.0.0.1:8000/v2/bojswaphistory` | `as_of_date, meeting, meeting_month, ccy, rate` |
| `http://127.0.0.1:8000/v2/jgbhistory` | `as_of_date, tenor, tenor_years, ccy, rate` |

- `rate`は**小数**。空欄だったセルは`null`
- `meeting_month`は会合月の1日(`2027Jan` → `2027-01-01`)、`tenor_years`は年限(`JGB20` → `20`)。
  ピボットで列名を文字列のまま並べると`2027Apr`が`2027Jan`より前、`JGB10`が`JGB2`より前に来てしまうので、並べ替えのキーに使う
- `?since=YYYY-MM-DD`・`?until=YYYY-MM-DD`で期間を絞り込める

詳細エディターに貼る場合の例(BOJスワップ):

```
let
    Source = Json.Document(Web.Contents("http://127.0.0.1:8000/v2/bojswaphistory")),
    Rows = Table.FromRecords(Source[rows]),
    Typed = Table.TransformColumnTypes(Rows, {
        {"as_of_date", type date}, {"meeting", type text}, {"meeting_month", type date},
        {"ccy", type text}, {"rate", type number}})
in
    Typed
```

JGBは URL を `/v2/jgbhistory` に、列を `{"tenor", type text}, {"tenor_years", type number}` に替える。

## DBテーブル構造(追加分)

### `boj_swap_history`

| 列名 | 型 | 内容 |
|---|---|---|
| `as_of_date` | TEXT | 観測日(`YYYY-MM-DD`) |
| `meeting` | TEXT | Excelの列名そのまま(例`2027Jan`) |
| `meeting_month` | TEXT | 会合月の1日(例`2027-01-01`)。列名を解釈できなければNULL |
| `ccy` | TEXT | `JPY` |
| `rate` | REAL | レート(小数)。空欄はNULL |
| `source` / `inserted_at` | TEXT | `EXCEL_VBA` / 取り込み日時(UTC) |

`UNIQUE(as_of_date, meeting)`。`meeting_month`が解釈できる列名: `2027Jan`, `2027 Jan`, `Jan2027`, `Jan27`, `2027-01`, `202701`。

### `jgb_history`

`meeting` / `meeting_month` の代わりに `tenor`(例`JGB20`) / `tenor_years`(例`20`)を持つ。それ以外は同じ。
`UNIQUE(as_of_date, tenor)`。

並べ替えキーを解釈できない列名があった場合、`/v2/marketdata`の応答の`unparsed_labels`に列名が出る
(保存はされる。キーがNULLになるだけ)。

## v1に戻すには

サーバーを`uvicorn main:app`(v1の`start_api_server.ps1`)、タスクを`run_daily_update.ps1`に戻すだけでよい。
追加したテーブルはv1からは参照されないので、残っていても影響しない。
