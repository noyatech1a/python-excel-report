"""
複数のCSV／Excelファイルを1つにまとめ、集計レポート（Excel）を作るツール

使い方:
    python merge_report.py input/ -o report.xlsx
    python merge_report.py input/ -o report.xlsx --dedup   # 重複行を除外

- input/ フォルダ内の .csv / .xlsx / .xls をすべて読み込みます
- 列名の表記ゆれ（例: 「売上金額」「金額」「amount」）を統一します
- 文字コード（UTF-8 / Shift_JIS）を自動判定します
- --dedup を付けると、完全一致する重複行を除外します
- 出力: 「全データ」「月別」「商品別」「担当者別」「取り込みログ」シート＋月別グラフ
"""
from __future__ import annotations

import argparse
import sys
from pathlib import Path

import pandas as pd
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

# 列名の表記ゆれ → 統一名
COLUMN_ALIASES = {
    "日付": ["日付", "売上日", "date", "Date", "取引日"],
    "担当者": ["担当者", "担当", "営業", "person", "staff"],
    "商品": ["商品", "商品名", "品目", "item", "product"],
    "数量": ["数量", "個数", "qty", "quantity"],
    "金額": ["金額", "売上", "売上金額", "合計", "amount", "sales"],
}
REQUIRED = ["日付", "金額"]


def read_any(path: Path) -> pd.DataFrame:
    """CSV（UTF-8/Shift_JIS）またはExcelを読み込む"""
    if path.suffix.lower() in (".xlsx", ".xls"):
        return pd.read_excel(path)
    for enc in ("utf-8-sig", "cp932"):
        try:
            return pd.read_csv(path, encoding=enc)
        except UnicodeDecodeError:
            continue
    raise ValueError("文字コードを判定できませんでした")


def normalize_columns(df: pd.DataFrame) -> pd.DataFrame:
    rename = {}
    for std, aliases in COLUMN_ALIASES.items():
        for col in df.columns:
            if str(col).strip() in aliases and std not in rename.values():
                rename[col] = std
                break
    df = df.rename(columns=rename)
    missing = [c for c in REQUIRED if c not in df.columns]
    if missing:
        raise ValueError(f"必要な列がありません: {', '.join(missing)}")
    for c in ("担当者", "商品"):
        if c not in df.columns:
            df[c] = "（未入力）"
    if "数量" not in df.columns:
        df["数量"] = pd.NA
    return df[["日付", "担当者", "商品", "数量", "金額"]]


def clean(df: pd.DataFrame) -> tuple[pd.DataFrame, int]:
    """型をそろえ、日付や金額が読めない行を除く。除いた行数も返す"""
    df = df.copy()
    df["日付"] = pd.to_datetime(df["日付"], errors="coerce")
    df["金額"] = pd.to_numeric(
        df["金額"].astype(str).str.replace(r"[¥,円\s]", "", regex=True), errors="coerce"
    )
    df["数量"] = pd.to_numeric(df["数量"], errors="coerce")
    df["担当者"] = df["担当者"].fillna("（未入力）").astype(str).str.strip()
    df["商品"] = df["商品"].fillna("（未入力）").astype(str).str.strip()
    before = len(df)
    df = df.dropna(subset=["日付", "金額"])
    return df, before - len(df)


def load_folder(folder: Path, dedup: bool = False) -> tuple[pd.DataFrame, pd.DataFrame]:
    frames, log = [], []
    files = sorted(p for p in folder.iterdir()
                   if p.suffix.lower() in (".csv", ".xlsx", ".xls") and not p.name.startswith("~$"))
    if not files:
        raise SystemExit(f"{folder} に CSV / Excel ファイルがありません")
    for p in files:
        try:
            df, dropped = clean(normalize_columns(read_any(p)))
            df["元ファイル"] = p.name
            frames.append(df)
            log.append({"ファイル": p.name, "結果": "OK", "取り込み行数": len(df),
                        "除外行数": dropped, "メモ": ""})
        except Exception as e:  # 1ファイルの失敗で全体を止めない
            log.append({"ファイル": p.name, "結果": "エラー", "取り込み行数": 0,
                        "除外行数": 0, "メモ": str(e)})
    data = pd.concat(frames, ignore_index=True) if frames else pd.DataFrame()
    if not data.empty:
        before = len(data)
        if dedup:  # 同じデータが別ファイルに重複して入っている場合のみ使う
            data = data.drop_duplicates(subset=["日付", "担当者", "商品", "数量", "金額"])
        if before != len(data):
            log.append({"ファイル": "（全体）", "結果": "重複除外", "取り込み行数": len(data),
                        "除外行数": before - len(data), "メモ": "複数ファイル間の完全一致行を除外"})
        data = data.sort_values("日付").reset_index(drop=True)
    return data, pd.DataFrame(log)


def summarize(data: pd.DataFrame) -> dict[str, pd.DataFrame]:
    monthly = (data.assign(月=data["日付"].dt.strftime("%Y-%m"))
               .groupby("月").agg(件数=("金額", "size"), 売上合計=("金額", "sum")).reset_index())
    by_item = (data.groupby("商品").agg(件数=("金額", "size"), 数量=("数量", "sum"),
                                       売上合計=("金額", "sum"))
               .sort_values("売上合計", ascending=False).reset_index())
    by_item["構成比"] = by_item["売上合計"] / by_item["売上合計"].sum()
    by_person = (data.groupby("担当者").agg(件数=("金額", "size"), 売上合計=("金額", "sum"),
                                         平均単価=("金額", "mean"))
                 .sort_values("売上合計", ascending=False).reset_index())
    return {"月別": monthly, "商品別": by_item, "担当者別": by_person}


def style_sheet(ws, money_cols=(), pct_cols=(), date_cols=()):
    header_fill = PatternFill("solid", fgColor="1F4E78")
    for cell in ws[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = header_fill
    ws.freeze_panes = "A2"
    headers = [c.value for c in ws[1]]
    for i, h in enumerate(headers, start=1):
        letter = get_column_letter(i)
        width = max(len(str(h)) * 2 + 2, 12)
        ws.column_dimensions[letter].width = width
        fmt = ("#,##0" if h in money_cols else "0.0%" if h in pct_cols
               else "yyyy/mm/dd" if h in date_cols else None)
        if fmt:
            for row in ws.iter_rows(min_row=2, min_col=i, max_col=i):
                row[0].number_format = fmt


def write_report(data: pd.DataFrame, log: pd.DataFrame, out: Path) -> None:
    sheets = summarize(data) if not data.empty else {}
    with pd.ExcelWriter(out, engine="openpyxl") as xw:
        for name, df in sheets.items():
            df.to_excel(xw, sheet_name=name, index=False)
        data.to_excel(xw, sheet_name="全データ", index=False)
        log.to_excel(xw, sheet_name="取り込みログ", index=False)

        wb = xw.book
        money = ("金額", "売上合計", "平均単価")
        for name in wb.sheetnames:
            style_sheet(wb[name], money_cols=money, pct_cols=("構成比",), date_cols=("日付",))

        if "月別" in sheets and len(sheets["月別"]) > 0:
            ws = wb["月別"]
            n = len(sheets["月別"])
            chart = BarChart()
            chart.title = "月別売上"
            chart.y_axis.title = "円"
            chart.add_data(Reference(ws, min_col=3, min_row=1, max_row=n + 1), titles_from_data=True)
            chart.set_categories(Reference(ws, min_col=1, min_row=2, max_row=n + 1))
            chart.height, chart.width = 8, 16
            ws.add_chart(chart, "F2")


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description="複数のCSV/Excelを集計してレポートを作成")
    ap.add_argument("folder", type=Path, help="入力ファイルのあるフォルダ")
    ap.add_argument("-o", "--output", type=Path, default=Path("report.xlsx"), help="出力ファイル名")
    ap.add_argument("--dedup", action="store_true",
                    help="日付・担当者・商品・数量・金額が完全一致する行を1行にまとめる")
    args = ap.parse_args(argv)

    data, log = load_folder(args.folder, dedup=args.dedup)
    write_report(data, log, args.output)

    ok = (log["結果"] == "OK").sum()
    err = (log["結果"] == "エラー").sum()
    print(f"完了: {args.output}（{ok}ファイル取り込み / エラー{err}件 / {len(data)}行）")
    if err:
        print("エラーの詳細は「取り込みログ」シートを確認してください。", file=sys.stderr)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
