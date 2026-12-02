"""サンプル用の売上CSV（sample_sales.csv）を生成するスクリプト。

店舗名・商品名・数値はすべて架空です。乱数は固定シードなので毎回同じデータになります。
不正な行（日付・数量の不備）も数件わざと混ぜ、レポート側の検証を確認できるようにしています。
"""
import csv
import random
from datetime import date, timedelta
from pathlib import Path

BASE_DIR = Path(__file__).resolve().parent

STORES = {"渋谷店": 1.3, "梅田店": 1.1, "名駅店": 0.9, "博多店": 0.8}
PRODUCTS = {  # 商品名: (単価, 人気度)
    "ブレンドコーヒー": (480, 5),
    "カフェラテ": (560, 4),
    "紅茶セット": (650, 2),
    "ケーキセット": (890, 3),
    "季節のパフェ": (1100, 1),
    "サンドイッチ": (780, 2),
}


def build_rows(days: int = 60, end: date = date(2026, 12, 1)):
    rnd = random.Random(20261202)
    rows = []
    for i in range(days):
        d = end - timedelta(days=days - 1 - i)
        weekend = 1.35 if d.weekday() >= 5 else 1.0
        trend = 1.0 + i / days * 0.25  # 少しずつ伸びている設定
        for store, sf in STORES.items():
            for product, (price, pop) in PRODUCTS.items():
                lam = pop * sf * weekend * trend * 3
                qty = max(0, int(rnd.gauss(lam, lam * 0.35)))
                if qty:
                    rows.append([d.isoformat(), store, product, qty, price])
    return rows


def main() -> None:
    rows = build_rows()
    # 不正行（検証確認用）
    rows.insert(10, ["2026-13-45", "渋谷店", "カフェラテ", 3, 560])      # 日付不正
    rows.insert(200, ["2026-11-20", "梅田店", "紅茶セット", "多数", 650])  # 数量不正
    rows.insert(300, ["2026-11-25", "名駅店", "カフェラテ", -2, 560])     # 数量が負
    out = BASE_DIR / "sample_sales.csv"
    with open(out, "w", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f)
        w.writerow(["日付", "店舗", "商品", "数量", "単価"])
        w.writerows(rows)
    print(f"作成しました: {out}（{len(rows)}行）")


if __name__ == "__main__":
    main()
