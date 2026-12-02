"""日次売上レポート自動作成ツール。

売上CSV（日付, 店舗, 商品, 数量, 単価）を読み込み、集計して
  - グラフ入りExcel（sales_report_YYYYMMDD.xlsx）
  - 1枚のPDFレポート（sales_report_YYYYMMDD.pdf）
を出力します。

使い方:
    python sales_report.py sample_sales.csv
    python sales_report.py data.csv --out-dir output --as-of 2026-12-01
"""
from __future__ import annotations

import argparse
import sys
from dataclasses import dataclass, field
from datetime import date, timedelta
from pathlib import Path

import pandas as pd

REQUIRED = ["日付", "店舗", "商品", "数量", "単価"]


# ---------------------------------------------------------------- 読み込み・検証
@dataclass
class LoadResult:
    df: pd.DataFrame
    total_rows: int
    dropped: list[str] = field(default_factory=list)  # 除外した行の説明


def read_csv_any_encoding(path: Path) -> pd.DataFrame:
    for enc in ("utf-8-sig", "cp932"):
        try:
            return pd.read_csv(path, encoding=enc, dtype=str, keep_default_na=False)
        except UnicodeDecodeError:
            continue
    raise ValueError("文字コードを判別できません（UTF-8 / Shift_JIS に対応）")


def load_sales(path: Path) -> LoadResult:
    raw = read_csv_any_encoding(path)
    raw.columns = [str(c).strip() for c in raw.columns]
    missing = [c for c in REQUIRED if c not in raw.columns]
    if missing:
        raise ValueError(f"必要な列がありません: {', '.join(missing)}（必要: {', '.join(REQUIRED)}）")

    df = raw[REQUIRED].copy()
    df.insert(0, "行", range(2, len(df) + 2))  # CSV上の行番号（見出しが1行目）
    total = len(df)
    dropped: list[str] = []

    df["日付"] = pd.to_datetime(df["日付"].str.strip(), errors="coerce", format="mixed")
    for col in ("数量", "単価"):
        df[col] = pd.to_numeric(df[col].str.replace(",", "", regex=False).str.strip(), errors="coerce")

    reasons = {
        "日付が不正": df["日付"].isna(),
        "数量が不正（数値でない/0以下）": df["数量"].isna() | (df["数量"] <= 0),
        "単価が不正（数値でない/負）": df["単価"].isna() | (df["単価"] < 0),
        "店舗または商品が空": (df["店舗"].str.strip() == "") | (df["商品"].str.strip() == ""),
    }
    bad = pd.Series(False, index=df.index)
    for label, mask in reasons.items():
        for _, r in df[mask & ~bad].iterrows():
            dropped.append(f"{int(r['行'])}行目: {label}")
        bad |= mask
    df = df[~bad].copy()
    df["店舗"] = df["店舗"].str.strip()
    df["商品"] = df["商品"].str.strip()
    df["日付"] = df["日付"].dt.normalize()
    df["売上"] = (df["数量"] * df["単価"]).round().astype(int)
    df["数量"] = df["数量"].astype(int)
    df["単価"] = df["単価"].astype(int)
    return LoadResult(df=df.drop(columns="行").reset_index(drop=True), total_rows=total, dropped=dropped)


# ---------------------------------------------------------------- 集計
@dataclass
class Summary:
    as_of: date
    period: tuple[date, date]
    total_sales: int
    total_qty: int
    last7: int
    prev7: int
    wow: float | None  # 前週比（%）。比較対象がなければ None
    daily: pd.DataFrame
    by_store: pd.DataFrame
    by_product: pd.DataFrame
    by_weekday: pd.DataFrame


WEEKDAYS = ["月", "火", "水", "木", "金", "土", "日"]


def summarize(df: pd.DataFrame, as_of: date | None = None) -> Summary:
    if df.empty:
        raise ValueError("有効なデータがありません")
    as_of = as_of or df["日付"].max().date()
    df = df[df["日付"].dt.date <= as_of]
    if df.empty:
        raise ValueError(f"{as_of} 以前のデータがありません")

    daily = df.groupby("日付", as_index=False).agg(売上=("売上", "sum"), 数量=("数量", "sum"))
    # 売上のない日も0で埋める（グラフの途切れ防止）
    full = pd.date_range(daily["日付"].min(), pd.Timestamp(as_of), freq="D")
    daily = daily.set_index("日付").reindex(full, fill_value=0).rename_axis("日付").reset_index()

    end = pd.Timestamp(as_of)
    last7 = int(daily[daily["日付"] > end - pd.Timedelta(days=7)]["売上"].sum())
    prev_mask = (daily["日付"] > end - pd.Timedelta(days=14)) & (daily["日付"] <= end - pd.Timedelta(days=7))
    prev7 = int(daily[prev_mask]["売上"].sum())
    has_prev = daily["日付"].min() <= end - pd.Timedelta(days=13)
    wow = (last7 / prev7 - 1) * 100 if has_prev and prev7 > 0 else None

    total = int(df["売上"].sum())
    by_store = df.groupby("店舗", as_index=False).agg(売上=("売上", "sum"), 数量=("数量", "sum")) \
        .sort_values("売上", ascending=False).reset_index(drop=True)
    by_store["構成比"] = (by_store["売上"] / total).round(4)
    by_product = df.groupby("商品", as_index=False).agg(売上=("売上", "sum"), 数量=("数量", "sum")) \
        .sort_values("売上", ascending=False).reset_index(drop=True)
    by_product["構成比"] = (by_product["売上"] / total).round(4)

    wd = df.assign(曜日=df["日付"].dt.day_of_week)
    by_weekday = wd.groupby("曜日", as_index=False).agg(売上=("売上", "sum"))
    by_weekday = by_weekday.set_index("曜日").reindex(range(7), fill_value=0).reset_index()
    by_weekday["曜日"] = [WEEKDAYS[i] for i in by_weekday["曜日"]]

    return Summary(
        as_of=as_of, period=(df["日付"].min().date(), as_of), total_sales=total, total_qty=int(df["数量"].sum()),
        last7=last7, prev7=prev7, wow=wow, daily=daily, by_store=by_store, by_product=by_product,
        by_weekday=by_weekday,
    )


def yen(n: float) -> str:
    return f"¥{int(round(n)):,}"


# ---------------------------------------------------------------- Excel出力
def write_excel(s: Summary, df: pd.DataFrame, path: Path, dropped: list[str]) -> None:
    from openpyxl import Workbook
    from openpyxl.chart import BarChart, LineChart, Reference
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    head_fill = PatternFill("solid", fgColor="1F4E78")
    head_font = Font(bold=True, color="FFFFFF")

    def write_table(ws, frame: pd.DataFrame, start_row: int = 1, money_cols=(), pct_cols=()):
        for j, col in enumerate(frame.columns, 1):
            c = ws.cell(row=start_row, column=j, value=col)
            c.fill, c.font = head_fill, head_font
            c.alignment = Alignment(horizontal="center")
        for i, row in enumerate(frame.itertuples(index=False), start_row + 1):
            for j, v in enumerate(row, 1):
                if isinstance(v, pd.Timestamp):
                    v = v.to_pydatetime().date()
                elif hasattr(v, "item"):
                    v = v.item()
                c = ws.cell(row=i, column=j, value=v)
                name = frame.columns[j - 1]
                if name in money_cols:
                    c.number_format = '"¥"#,##0'
                elif name in pct_cols:
                    c.number_format = "0.0%"
                elif name == "数量":
                    c.number_format = "#,##0"
                elif name == "日付":
                    c.number_format = "yyyy-mm-dd"
        for j, col in enumerate(frame.columns, 1):
            width = max([len(str(col)) * 2] + [len(str(v)) * 1.3 for v in frame[col].head(200)]) + 2
            ws.column_dimensions[get_column_letter(j)].width = min(max(width, 10), 40)
        ws.freeze_panes = ws.cell(row=start_row + 1, column=1)

    wb = Workbook()
    ws = wb.active
    ws.title = "サマリ"
    ws["A1"] = "日次売上レポート"
    ws["A1"].font = Font(size=16, bold=True, color="1F4E78")
    ws["A2"] = f"対象期間: {s.period[0]} 〜 {s.period[1]}（基準日 {s.as_of}）"
    kpis = [
        ("売上合計", s.total_sales, '"¥"#,##0'),
        ("販売数量", s.total_qty, "#,##0"),
        ("直近7日の売上", s.last7, '"¥"#,##0'),
        ("前7日の売上", s.prev7, '"¥"#,##0'),
        ("前週比", (s.wow / 100) if s.wow is not None else "比較不可", "+0.0%;-0.0%"),
    ]
    for i, (label, value, fmt) in enumerate(kpis, 4):
        ws.cell(row=i, column=1, value=label).font = Font(bold=True)
        c = ws.cell(row=i, column=2, value=value)
        c.number_format = fmt
        c.alignment = Alignment(horizontal="right")
    ws.column_dimensions["A"].width = 18
    ws.column_dimensions["B"].width = 18
    if dropped:
        ws.cell(row=10, column=1, value=f"※ 不正な行を{len(dropped)}件除外しました（詳細は「除外行」シート）").font = Font(color="C00000")

    ws_d = wb.create_sheet("日次")
    write_table(ws_d, s.daily, money_cols=("売上",))
    ws_s = wb.create_sheet("店舗別")
    write_table(ws_s, s.by_store, money_cols=("売上",), pct_cols=("構成比",))
    ws_p = wb.create_sheet("商品別")
    write_table(ws_p, s.by_product, money_cols=("売上",), pct_cols=("構成比",))
    ws_w = wb.create_sheet("曜日別")
    write_table(ws_w, s.by_weekday, money_cols=("売上",))
    ws_m = wb.create_sheet("明細")
    write_table(ws_m, df[["日付", "店舗", "商品", "数量", "単価", "売上"]], money_cols=("単価", "売上"))
    ws_m.auto_filter.ref = ws_m.dimensions
    if dropped:
        ws_x = wb.create_sheet("除外行")
        ws_x.cell(row=1, column=1, value="除外した行").font = Font(bold=True)
        for i, msg in enumerate(dropped, 2):
            ws_x.cell(row=i, column=1, value=msg)
        ws_x.column_dimensions["A"].width = 50

    # グラフ（Excelネイティブ。Excel上で編集可能）
    n = len(s.daily)
    line = LineChart()
    line.title = "日次売上の推移"
    line.height, line.width = 7.5, 16
    line.y_axis.title = "売上（円）"
    line.add_data(Reference(ws_d, min_col=2, min_row=1, max_row=n + 1), titles_from_data=True)
    line.set_categories(Reference(ws_d, min_col=1, min_row=2, max_row=n + 1))
    line.legend = None
    line.x_axis.number_format = "m/d"
    line.x_axis.delete = False
    line.y_axis.delete = False
    ws.add_chart(line, "D3")

    ns = len(s.by_store)
    bar = BarChart()
    bar.type = "col"
    bar.title = "店舗別売上"
    bar.height, bar.width = 7.5, 11
    bar.add_data(Reference(ws_s, min_col=2, min_row=1, max_row=ns + 1), titles_from_data=True)
    bar.set_categories(Reference(ws_s, min_col=1, min_row=2, max_row=ns + 1))
    bar.legend = None
    bar.x_axis.delete = False
    bar.y_axis.delete = False
    ws.add_chart(bar, "A20")

    npd = len(s.by_product)
    hbar = BarChart()
    hbar.type = "bar"
    hbar.title = "商品別売上"
    hbar.height, hbar.width = 7.5, 11
    hbar.add_data(Reference(ws_p, min_col=2, min_row=1, max_row=npd + 1), titles_from_data=True)
    hbar.set_categories(Reference(ws_p, min_col=1, min_row=2, max_row=npd + 1))
    hbar.legend = None
    hbar.x_axis.delete = False
    hbar.y_axis.delete = False
    ws.add_chart(hbar, "H20")

    wb.save(path)


# ---------------------------------------------------------------- PDF出力
def _setup_font() -> None:
    import matplotlib
    from matplotlib import font_manager

    matplotlib.use("Agg")
    candidates = ["Meiryo", "Yu Gothic", "MS Gothic", "Hiragino Sans", "IPAexGothic", "Noto Sans CJK JP", "TakaoGothic"]
    installed = {f.name for f in font_manager.fontManager.ttflist}
    for name in candidates:
        if name in installed:
            matplotlib.rcParams["font.family"] = name
            break
    matplotlib.rcParams["axes.unicode_minus"] = False


def write_pdf(s: Summary, path: Path, dropped: list[str]) -> None:
    _setup_font()
    import matplotlib.pyplot as plt
    from matplotlib.ticker import FuncFormatter, MaxNLocator

    navy, gray = "#1F4E78", "#8A8F98"
    money = FuncFormatter(lambda v, _: f"{int(v):,}")

    fig = plt.figure(figsize=(8.27, 11.69))  # A4
    fig.text(0.07, 0.955, "日次売上レポート", fontsize=22, fontweight="bold", color=navy)
    fig.text(0.07, 0.932, f"対象期間 {s.period[0]} 〜 {s.period[1]}　（基準日 {s.as_of}）", fontsize=10, color=gray)
    fig.add_artist(plt.Line2D([0.07, 0.93], [0.925, 0.925], color=navy, linewidth=2))

    wow_txt = "比較不可" if s.wow is None else f"{s.wow:+.1f}%"
    wow_color = gray if s.wow is None else ("#2E7D32" if s.wow >= 0 else "#C62828")
    tiles = [("売上合計", yen(s.total_sales), navy), ("販売数量", f"{s.total_qty:,}", navy),
             ("直近7日", yen(s.last7), navy), ("前週比", wow_txt, wow_color)]
    for i, (label, value, color) in enumerate(tiles):
        x = 0.07 + i * 0.2275
        fig.patches.append(plt.Rectangle((x, 0.845), 0.21, 0.065, transform=fig.transFigure,
                                         facecolor="#F2F5F9", edgecolor="#D5DCE6"))
        fig.text(x + 0.012, 0.893, label, fontsize=8.5, color=gray)
        fig.text(x + 0.012, 0.858, value, fontsize=15, fontweight="bold", color=color)

    ax1 = fig.add_axes([0.10, 0.60, 0.83, 0.20])
    recent = s.daily.tail(30)
    ax1.plot(recent["日付"], recent["売上"], color=navy, linewidth=1.8, marker="o", markersize=3)
    ax1.fill_between(recent["日付"], recent["売上"], color=navy, alpha=0.08)
    ax1.set_title("日次売上の推移（直近30日）", loc="left", fontsize=11, color=navy)
    ax1.yaxis.set_major_formatter(money)
    ax1.tick_params(labelsize=8)
    ax1.grid(axis="y", alpha=0.3)
    fig.autofmt_xdate(rotation=0, ha="center")
    ax1.xaxis.set_major_formatter(__import__("matplotlib.dates", fromlist=["DateFormatter"]).DateFormatter("%m/%d"))

    ax2 = fig.add_axes([0.10, 0.34, 0.38, 0.19])
    ax2.bar(s.by_store["店舗"], s.by_store["売上"], color=navy)
    ax2.set_title("店舗別売上", loc="left", fontsize=11, color=navy)
    ax2.yaxis.set_major_formatter(money)
    ax2.tick_params(labelsize=8)
    ax2.grid(axis="y", alpha=0.3)

    ax3 = fig.add_axes([0.62, 0.34, 0.31, 0.19])
    p = s.by_product.sort_values("売上")
    ax3.barh(p["商品"], p["売上"], color=navy)
    ax3.set_title("商品別売上", loc="left", fontsize=11, color=navy)
    ax3.xaxis.set_major_locator(MaxNLocator(3))
    ax3.xaxis.set_major_formatter(money)
    ax3.tick_params(labelsize=8)
    ax3.grid(axis="x", alpha=0.3)

    ax4 = fig.add_axes([0.10, 0.10, 0.38, 0.16])
    colors = ["#C62828" if w in ("土", "日") else navy for w in s.by_weekday["曜日"]]
    ax4.bar(s.by_weekday["曜日"], s.by_weekday["売上"], color=colors)
    ax4.set_title("曜日別売上（累計）", loc="left", fontsize=11, color=navy)
    ax4.yaxis.set_major_formatter(money)
    ax4.tick_params(labelsize=8)
    ax4.grid(axis="y", alpha=0.3)

    top = s.by_store.iloc[0]
    best = s.daily.loc[s.daily["売上"].idxmax()]
    notes = [
        "ポイント",
        f"・売上トップ店舗: {top['店舗']}（構成比 {top['構成比']:.1%}）",
        f"・売上トップ商品: {s.by_product.iloc[0]['商品']}（構成比 {s.by_product.iloc[0]['構成比']:.1%}）",
        f"・最高売上日: {best['日付'].date()}（{yen(best['売上'])}）",
        f"・前週比: {wow_txt}",
    ]
    for i, t in enumerate(notes):
        fig.text(0.56, 0.235 - i * 0.026, t, fontsize=10.5 if i else 11, color=navy if i == 0 else "#222",
                 fontweight="bold" if i == 0 else "normal")
    foot = "※ サンプルデータ（架空）から自動生成" + (f"　／　不正な行を{len(dropped)}件除外" if dropped else "")
    fig.text(0.07, 0.04, foot, fontsize=8, color=gray)

    fig.savefig(path)  # 拡張子（.pdf）から形式を判定
    plt.close(fig)


# ---------------------------------------------------------------- CLI
def main(argv: list[str] | None = None) -> int:
    ap = argparse.ArgumentParser(description="売上CSVからグラフ入りExcelとPDFレポートを自動作成します")
    ap.add_argument("csv", type=Path, help="売上CSV（列: 日付, 店舗, 商品, 数量, 単価）")
    ap.add_argument("--out-dir", type=Path, default=Path("output"), help="出力先フォルダ（既定: output）")
    ap.add_argument("--as-of", type=date.fromisoformat, default=None, help="基準日 YYYY-MM-DD（既定: データの最終日）")
    args = ap.parse_args(argv)

    try:
        res = load_sales(args.csv)
        s = summarize(res.df, args.as_of)
    except (ValueError, FileNotFoundError) as e:
        print(f"エラー: {e}", file=sys.stderr)
        return 1

    args.out_dir.mkdir(parents=True, exist_ok=True)
    stamp = s.as_of.strftime("%Y%m%d")
    xlsx = args.out_dir / f"sales_report_{stamp}.xlsx"
    pdf = args.out_dir / f"sales_report_{stamp}.pdf"
    write_excel(s, res.df[res.df["日付"].dt.date <= s.as_of], xlsx, res.dropped)
    write_pdf(s, pdf, res.dropped)

    print(f"読み込み: {res.total_rows}行 → 有効 {len(res.df)}行 / 除外 {len(res.dropped)}行")
    for d in res.dropped:
        print(f"  除外 {d}")
    print(f"売上合計 {yen(s.total_sales)} / 直近7日 {yen(s.last7)} / 前週比 {'比較不可' if s.wow is None else f'{s.wow:+.1f}%'}")
    print(f"出力: {xlsx}\n出力: {pdf}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
