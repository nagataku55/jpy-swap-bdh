"""v2のFastAPIアプリ本体。

v1(リポジトリ直下のmain.py)のアプリをそのまま読み込み、BOJスワップとJGBの
エンドポイントを追加したものを `app` として公開する。v1のファイルは一切変更しない。

    cd v2
    uvicorn main_v2:app            # v1の `uvicorn main:app` の代わりにこちらを起動する

v1のエンドポイント(/history, /forwardspec/sync, /forwardhistory/refresh, /swaphistory,
/forwardhistory, *_short)は同じURLのまま使えるので、既存のVBAマクロや分析Excelの
Power Queryは変更不要。DBもv1と同じswap_history.db(リポジトリ直下)を使う。

追加エンドポイント:
    POST /v2/marketdata        ExportMarketDataV2.basから。BOJ_SWAP / JGB のワイド形式シートを
                               ロング形式にしたものを受け取り、UPSERTする(空欄はNULLで保存)
    GET  /v2/bojswaphistory    Power Query用(1行=1日×1会合)
    GET  /v2/jgbhistory        Power Query用(1行=1日×1年限)
"""
import sys
from pathlib import Path
from typing import Optional

from fastapi import HTTPException
from pydantic import BaseModel

# v1のモジュール(main.py, history_store.py, forward_history.py, ...)をimportできるように
# リポジトリ直下をパスに追加する。v1側は __file__ 基準でDB・csv_audit の場所を決めているので、
# どこから起動してもv1と同じファイルを使う。
# v2フォルダ自身も追加しておく(リポジトリ直下から `uvicorn v2.main_v2:app` で起動した場合でも
# market_storeをimportできるように)。
_V2_DIR = Path(__file__).resolve().parent
_REPO_ROOT = _V2_DIR.parent
for _p in (str(_V2_DIR), str(_REPO_ROOT)):
    if _p not in sys.path:
        sys.path.insert(0, _p)

from main import app  # noqa: E402  (v1のアプリ。ここにv2のルートを足す)

import market_store  # noqa: E402

app.title = "jpy-swap-bdh v2"


class MarketDataRow(BaseModel):
    """1セル分(1日×1列)。rate_pctはExcel表記の%のまま。空欄セルはnull。"""

    as_of_date: str
    label: str                       # BOJ_SWAP: 2027Jan など / JGB: JGB20 など
    rate_pct: Optional[float] = None


class MarketDataIngestRequest(BaseModel):
    dataset: str                     # "BOJ_SWAP" または "JGB"
    ccy: str = "JPY"
    source: str = "EXCEL_VBA"
    sheet: Optional[str] = None      # 送信元のシート名(ログ用。保存はしない)
    rows: list[MarketDataRow]


@app.post("/v2/marketdata")
def ingest_market_data(payload: MarketDataIngestRequest):
    """ExportMarketDataV2.basからのPOSTを受け、datasetに対応するテーブルへUPSERTする。
    戻り値は件数・NULL件数・日付数と、並べ替えキー(会合月/年限)を解釈できなかった列名。"""
    try:
        result = market_store.upsert_rows(
            dataset=payload.dataset,
            rows=[r.model_dump() for r in payload.rows],
            ccy=payload.ccy,
            source=payload.source,
        )
    except ValueError as e:
        raise HTTPException(status_code=400, detail=str(e))
    result["sheet"] = payload.sheet
    return result


@app.get("/v2/bojswaphistory")
def get_boj_swap_history(since: Optional[str] = None, until: Optional[str] = None):
    """Power Query用。ロング形式: as_of_date, meeting, meeting_month, ccy, rate(小数, 空欄はnull)。"""
    return {"rows": market_store.load_long("BOJ_SWAP", since=since, until=until)}


@app.get("/v2/jgbhistory")
def get_jgb_history(since: Optional[str] = None, until: Optional[str] = None):
    """Power Query用。ロング形式: as_of_date, tenor, tenor_years, ccy, rate(小数, 空欄はnull)。"""
    return {"rows": market_store.load_long("JGB", since=since, until=until)}
