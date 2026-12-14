"""v2: BOJスワップ(会合別)とJGB利回りのヒストリカルデータをSQLiteに保存/読み出す。

v1(history_store.py)には一切手を加えず、同じDBファイル(リポジトリ直下の
swap_history.db)に新しいテーブルを2つ追加する形にしている。
  - boj_swap_history : BOJスワップ(Excelの列名例: 2027Jan)
  - jgb_history      : JGB利回り(Excelの列名例: JGB20)

設計のポイント:
  - Excel上の空欄セルは、行を作らずに捨てるのではなく rate = NULL の行として保存する
    (「その日のその列は空欄だった」こともそのままDBに残す)。
  - UNIQUE(as_of_date, label) でUPSERTする。再取り込みすると、空欄だったセルに
    値が入っていれば値で、値があったセルが空欄になっていればNULLで上書きされる
    (Excelのシートが正データ、DBはそのミラーという位置づけはv1と同じ)。
  - レートはExcel/Bloomberg表記の%で受け取り、小数(0.751% → 0.00751)で保存する
    (v1のswap_history / forward_historyと単位を揃えるため)。
  - 並べ替え用のキーをサーバー側で付ける。BOJスワップは会合月(meeting_month)、
    JGBは年限(tenor_years)。文字列のままピボットに並べると 2027Apr が 2027Jan より前に、
    JGB10 が JGB2 より前に来てしまうため。
"""
import re
import sqlite3
from datetime import datetime, timezone
from pathlib import Path
from typing import Optional

# v1と同じDBファイルを使う(v1のhistory_store.DB_PATHと同じ場所)。
# v1のモジュールを読み込まずに済むよう(QuantLib等に依存しないよう)、パスはここで直接組み立てる。
REPO_ROOT = Path(__file__).resolve().parent.parent
DB_PATH = REPO_ROOT / "swap_history.db"

# データセット名 → テーブル定義。テーブル名・列名はSQLに直接埋め込むので、
# 必ずこの辞書経由で決める(外部入力をそのままSQLに使わない)。
DATASETS = {
    "BOJ_SWAP": {
        "table": "boj_swap_history",
        "label_col": "meeting",       # 例: 2027Jan
        "sort_col": "meeting_month",  # 例: 2027-01-01(会合月の1日)
    },
    "JGB": {
        "table": "jgb_history",
        "label_col": "tenor",         # 例: JGB20
        "sort_col": "tenor_years",    # 例: 20.0
    },
}

_SCHEMAS = [
    """
    CREATE TABLE IF NOT EXISTS boj_swap_history (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        as_of_date TEXT NOT NULL,
        meeting TEXT NOT NULL,
        meeting_month TEXT,
        ccy TEXT NOT NULL,
        rate REAL,
        source TEXT NOT NULL,
        inserted_at TEXT NOT NULL,
        UNIQUE(as_of_date, meeting)
    )
    """,
    """
    CREATE TABLE IF NOT EXISTS jgb_history (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        as_of_date TEXT NOT NULL,
        tenor TEXT NOT NULL,
        tenor_years REAL,
        ccy TEXT NOT NULL,
        rate REAL,
        source TEXT NOT NULL,
        inserted_at TEXT NOT NULL,
        UNIQUE(as_of_date, tenor)
    )
    """,
]

_MONTHS = {
    "JAN": 1, "FEB": 2, "MAR": 3, "APR": 4, "MAY": 5, "JUN": 6,
    "JUL": 7, "AUG": 8, "SEP": 9, "OCT": 10, "NOV": 11, "DEC": 12,
}


def connect(db_path: Optional[Path] = None) -> sqlite3.Connection:
    conn = sqlite3.connect(db_path or DB_PATH)
    for ddl in _SCHEMAS:
        conn.execute(ddl)
    return conn


def _dataset(name: str) -> dict:
    key = (name or "").strip().upper()
    if key not in DATASETS:
        raise ValueError(f"Unknown dataset: {name!r} (supported: {', '.join(DATASETS)})")
    return DATASETS[key]


def meeting_month(label: str) -> Optional[str]:
    """会合の列名から会合月(YYYY-MM-01)を返す。解釈できなければNone。

    対応する表記: 2027Jan / 2027-Jan / 2027 Jan / Jan2027 / Jan27 / Jan-27 / 2027-01 / 202701
    """
    s = (label or "").strip().upper().replace("-", "").replace(" ", "").replace("/", "")
    m = re.fullmatch(r"(\d{4})([A-Z]{3})", s)            # 2027JAN
    if m and m.group(2) in _MONTHS:
        return f"{int(m.group(1)):04d}-{_MONTHS[m.group(2)]:02d}-01"
    m = re.fullmatch(r"([A-Z]{3})(\d{4}|\d{2})", s)      # JAN2027 / JAN27
    if m and m.group(1) in _MONTHS:
        y = int(m.group(2))
        y = y + 2000 if y < 100 else y
        return f"{y:04d}-{_MONTHS[m.group(1)]:02d}-01"
    m = re.fullmatch(r"(\d{4})(\d{2})", s)               # 202701
    if m and 1 <= int(m.group(2)) <= 12:
        return f"{int(m.group(1)):04d}-{int(m.group(2)):02d}-01"
    return None


def jgb_tenor_years(label: str) -> Optional[float]:
    """JGBの列名(JGB20, JGB2, JGB10Y, JGB0.5 等)から年限を返す。解釈できなければNone。"""
    m = re.search(r"(\d+(?:\.\d+)?)\s*Y?\s*$", (label or "").strip().upper())
    return float(m.group(1)) if m else None


def _sort_key(dataset: str, label: str):
    return meeting_month(label) if dataset == "BOJ_SWAP" else jgb_tenor_years(label)


def upsert_rows(dataset: str, rows: list[dict], ccy: str = "JPY", source: str = "EXCEL_VBA",
                db_path: Optional[Path] = None) -> dict:
    """rows: [{"as_of_date": "YYYY-MM-DD", "label": "2027Jan", "rate_pct": 0.751 or None}, ...]

    rate_pctがNone(Excelの空欄)の行も、rate=NULLとして保存する。
    戻り値: {"ingested": 件数, "null_values": NULLの件数, "dates": 日付数,
             "unparsed_labels": 並べ替えキーを解釈できなかった列名の一覧}
    """
    ds_key = dataset.strip().upper()
    ds = _dataset(ds_key)
    table, label_col, sort_col = ds["table"], ds["label_col"], ds["sort_col"]
    now = datetime.now(timezone.utc).isoformat()

    params = []
    unparsed = set()
    n_null = 0
    for r in rows:
        label = str(r["label"]).strip()
        rate_pct = r.get("rate_pct")
        rate = None if rate_pct is None else float(rate_pct) / 100.0
        if rate is None:
            n_null += 1
        key = _sort_key(ds_key, label)
        if key is None:
            unparsed.add(label)
        params.append((r["as_of_date"], label, key, ccy, rate, source, now))

    conn = connect(db_path)
    try:
        conn.executemany(
            f"""
            INSERT INTO {table} (as_of_date, {label_col}, {sort_col}, ccy, rate, source, inserted_at)
            VALUES (?, ?, ?, ?, ?, ?, ?)
            ON CONFLICT(as_of_date, {label_col}) DO UPDATE SET
                {sort_col} = excluded.{sort_col},
                ccy = excluded.ccy,
                rate = excluded.rate,
                source = excluded.source,
                inserted_at = excluded.inserted_at
            """,
            params,
        )
        conn.commit()
    finally:
        conn.close()

    return {
        "dataset": ds_key,
        "ingested": len(params),
        "null_values": n_null,
        "dates": len({p[0] for p in params}),
        "unparsed_labels": sorted(unparsed),
    }


def load_long(dataset: str, since: Optional[str] = None, until: Optional[str] = None,
              db_path: Optional[Path] = None) -> list[dict]:
    """GET /v2/bojswaphistory・/v2/jgbhistory用。ロング形式(1行=1日×1列)で返す。
    rateは小数(NULLはNoneのまま。Power Queryではnullとして読み込まれる)。
    並び順: 日付昇順 → 会合月/年限の昇順(解釈できない列名は末尾)。
    """
    ds_key = dataset.strip().upper()
    ds = _dataset(ds_key)
    table, label_col, sort_col = ds["table"], ds["label_col"], ds["sort_col"]

    sql = f"SELECT as_of_date, {label_col}, {sort_col}, ccy, rate FROM {table} WHERE 1=1"
    params: list = []
    if since:
        sql += " AND as_of_date >= ?"
        params.append(since)
    if until:
        sql += " AND as_of_date <= ?"
        params.append(until)
    sql += f" ORDER BY as_of_date ASC, {sort_col} IS NULL, {sort_col} ASC, {label_col} ASC"

    conn = connect(db_path)
    try:
        cur = conn.execute(sql, params)
        return [
            {
                "as_of_date": r[0],
                label_col: r[1],
                sort_col: r[2],
                "ccy": r[3],
                "rate": r[4],
            }
            for r in cur.fetchall()
        ]
    finally:
        conn.close()


if __name__ == "__main__":
    # 動作確認用: python market_store.py → 各テーブルの件数を表示
    conn = connect()
    try:
        for name, ds in DATASETS.items():
            n = conn.execute(f"SELECT COUNT(*), SUM(rate IS NULL) FROM {ds['table']}").fetchone()
            print(f"{name:9s} {ds['table']:18s} rows={n[0]} null={n[1] or 0}")
    finally:
        conn.close()
