"""動作確認用の見本データを sample_input/ に作る（店舗ごとに書式がバラバラな想定）"""
import random
from datetime import date, timedelta
from pathlib import Path

import pandas as pd

random.seed(0)
out = Path("sample_input")
out.mkdir(exist_ok=True)
items = ["商品A", "商品B", "商品C", "サービスD"]


def rows(people, days=90):
    start = date(2026, 9, 1)
    for i in range(days):
        d = start + timedelta(days=i)
        for _ in range(random.randint(2, 5)):
            q = random.randint(1, 5)
            yield d, random.choice(people), random.choice(items), q, q * random.choice([2000, 3500, 8000])


# 店舗1: UTF-8 CSV・標準的な列名
pd.DataFrame(rows(["佐藤", "鈴木"]), columns=["日付", "担当者", "商品", "数量", "金額"]) \
    .to_csv(out / "tokyo.csv", index=False, encoding="utf-8-sig")

# 店舗2: Shift_JIS CSV・列名が違う・金額に「円」やカンマ
df = pd.DataFrame(rows(["高橋", "田中"]), columns=["売上日", "担当", "商品名", "個数", "売上金額"])
df["売上金額"] = df["売上金額"].map(lambda v: f"{v:,}円")
df.loc[3, "売上日"] = "不明"  # 読めない日付（除外されるはず）
df.to_csv(out / "osaka.csv", index=False, encoding="cp932")

# 店舗3: Excel・英語の列名
pd.DataFrame(rows(["伊藤"]), columns=["date", "staff", "product", "qty", "amount"]) \
    .to_excel(out / "nagoya.xlsx", index=False)

# 壊れたファイル（必要な列がない）→ ログにエラーとして残るはず
pd.DataFrame({"メモ": ["これは売上データではありません"]}).to_csv(out / "memo.csv", index=False)

print(f"見本データを {out}/ に作成しました")
