"""market_store.py の動作確認(QuantLib・FastAPI不要)。

    cd v2
    python test_market_store.py      (pytestがあれば `pytest test_market_store.py` でも可)

一時ファイルのDBを使うので、本番のswap_history.dbには触らない。
"""
import sqlite3
import tempfile
from pathlib import Path

import market_store as ms


def test_meeting_month():
    assert ms.meeting_month("2027Jan") == "2027-01-01"
    assert ms.meeting_month("2027 Dec") == "2027-12-01"
    assert ms.meeting_month("Mar2027") == "2027-03-01"
    assert ms.meeting_month("Jul27") == "2027-07-01"
    assert ms.meeting_month("2027-04") == "2027-04-01"
    assert ms.meeting_month("foo") is None


def test_jgb_tenor_years():
    assert ms.jgb_tenor_years("JGB20") == 20.0
    assert ms.jgb_tenor_years("JGB2") == 2.0
    assert ms.jgb_tenor_years("JGB10Y") == 10.0
    assert ms.jgb_tenor_years("JGB") is None


def test_upsert_and_load():
    with tempfile.TemporaryDirectory() as d:
        db = Path(d) / "t.db"
        # 日付降順・空欄あり(Excelのシートと同じ並び)
        rows = [
            {"as_of_date": "2026-12-14", "label": "2027Apr", "rate_pct": 0.912},
            {"as_of_date": "2026-12-14", "label": "2027Jan", "rate_pct": 0.801},
            {"as_of_date": "2026-12-11", "label": "2027Apr", "rate_pct": None},
            {"as_of_date": "2026-12-11", "label": "2027Jan", "rate_pct": 0.795},
        ]
        res = ms.upsert_rows("boj_swap", rows, db_path=db)
        assert res["ingested"] == 4 and res["null_values"] == 1 and res["dates"] == 2
        assert res["unparsed_labels"] == []

        out = ms.load_long("BOJ_SWAP", db_path=db)
        assert [(r["as_of_date"], r["meeting"]) for r in out] == [
            ("2026-12-11", "2027Jan"), ("2026-12-11", "2027Apr"),
            ("2026-12-14", "2027Jan"), ("2026-12-14", "2027Apr"),
        ]
        assert out[1]["rate"] is None                    # 空欄はNULLのまま保存される
        assert abs(out[0]["rate"] - 0.00795) < 1e-12     # %→小数

        # 再取り込み: 空欄だったセルに値が入れば上書き、値があったセルが空欄になればNULL
        ms.upsert_rows("BOJ_SWAP", [
            {"as_of_date": "2026-12-11", "label": "2027Apr", "rate_pct": 0.9},
            {"as_of_date": "2026-12-11", "label": "2027Jan", "rate_pct": None},
        ], db_path=db)
        out = {(r["as_of_date"], r["meeting"]): r["rate"] for r in ms.load_long("BOJ_SWAP", db_path=db)}
        assert abs(out[("2026-12-11", "2027Apr")] - 0.009) < 1e-12
        assert out[("2026-12-11", "2027Jan")] is None
        assert len(out) == 4                             # 重複行はできない

        # JGB: 年限順(JGB2 < JGB10 < JGB20)に並ぶ
        ms.upsert_rows("JGB", [
            {"as_of_date": "2026-12-14", "label": "JGB20", "rate_pct": 2.1},
            {"as_of_date": "2026-12-14", "label": "JGB10", "rate_pct": 1.5},
            {"as_of_date": "2026-12-14", "label": "JGB2", "rate_pct": None},
        ], db_path=db)
        jgb = ms.load_long("JGB", since="2026-12-14", db_path=db)
        assert [r["tenor"] for r in jgb] == ["JGB2", "JGB10", "JGB20"]
        assert jgb[0]["rate"] is None and jgb[2]["tenor_years"] == 20.0

        # v1のテーブルには触れていない
        tables = {r[0] for r in sqlite3.connect(db).execute("SELECT name FROM sqlite_master WHERE type='table'")}
        assert tables >= {"boj_swap_history", "jgb_history"} and "swap_history" not in tables


def test_unknown_dataset():
    try:
        ms.upsert_rows("TONA", [], db_path=Path(tempfile.gettempdir()) / "unused.db")
    except ValueError:
        return
    raise AssertionError("ValueError expected")


if __name__ == "__main__":
    for name, fn in list(globals().items()):
        if name.startswith("test_") and callable(fn):
            fn()
            print("ok", name)
