"""経費分析・経常利益分析ツール

5つのPDF（経費分析_YYYY / 経費分析_当月 / アシスタントタスクリスト /
案件一覧 / 損益レポート）と指定コード（YYYYMM）を入力すると、
財務CFO視点での経費分析・経常利益分析結果をグラフと表で出力する。

使い方:
    python expense_profit_analyzer.py \
        --yearly      path/to/経費分析_YYYY.pdf \
        --monthly-exp path/to/経費分析_当月.pdf \
        --assistants  path/to/アシスタントタスクリスト.pdf \
        --projects    path/to/案件一覧.pdf \
        --pl          path/to/損益レポート.pdf \
        --code 202603 \
        --outdir ./out
"""

from __future__ import annotations

import argparse
import re
import sys
from dataclasses import dataclass, field
from pathlib import Path

import matplotlib
import matplotlib.pyplot as plt
import pandas as pd
import pdfplumber
from matplotlib import rcParams


# ---------- Japanese font ----------
def setup_japanese_font() -> None:
    for f in ["IPAexGothic", "Noto Sans CJK JP", "Hiragino Sans",
              "Yu Gothic", "Meiryo", "TakaoPGothic"]:
        try:
            matplotlib.font_manager.findfont(f, fallback_to_default=False)
            rcParams["font.family"] = f
            break
        except Exception:
            continue
    rcParams["axes.unicode_minus"] = False


# ---------- utilities ----------
AMOUNT_RE = re.compile(r"-?[\d,]+")


def to_amount(s: str) -> float | None:
    if s is None:
        return None
    s = str(s).replace(",", "").replace("¥", "").replace("￥", "").strip()
    if s in {"", "-", "ー"}:
        return 0.0
    m = re.fullmatch(r"-?\d+(?:\.\d+)?", s)
    return float(m.group()) if m else None


def extract_tables(pdf_path: Path) -> list[pd.DataFrame]:
    """PDF中の全テーブルをDataFrameリストで返す。"""
    if not pdf_path.exists():
        raise FileNotFoundError(pdf_path)
    dfs: list[pd.DataFrame] = []
    with pdfplumber.open(str(pdf_path)) as pdf:
        for page in pdf.pages:
            for tbl in page.extract_tables() or []:
                if not tbl or len(tbl) < 2:
                    continue
                header, *rows = tbl
                header = [(c or f"col{i}").strip() for i, c in enumerate(header)]
                df = pd.DataFrame(rows, columns=header)
                dfs.append(df)
    return dfs


def extract_text(pdf_path: Path) -> str:
    with pdfplumber.open(str(pdf_path)) as pdf:
        return "\n".join((p.extract_text() or "") for p in pdf.pages)


def yyyymm_key(code: str) -> str:
    code = str(code)
    if not re.fullmatch(r"\d{6}", code):
        raise ValueError(f"指定コードはYYYYMMの6桁で指定してください: {code}")
    return code[:4] + "-" + code[4:]


# ---------- data containers ----------
@dataclass
class AnalysisResult:
    code: str
    expense_table: pd.DataFrame = field(default_factory=pd.DataFrame)
    assistant_table: pd.DataFrame = field(default_factory=pd.DataFrame)
    project_table: pd.DataFrame = field(default_factory=pd.DataFrame)
    pl_table: pd.DataFrame = field(default_factory=pd.DataFrame)
    cash_sim: pd.DataFrame = field(default_factory=pd.DataFrame)
    warnings: list[str] = field(default_factory=list)
    cfo_comments: list[str] = field(default_factory=list)


# ---------- parsers ----------
def parse_expense_pdfs(yearly_pdf: Path, monthly_pdf: Path,
                       code: str) -> tuple[pd.DataFrame, pd.DataFrame]:
    """経費分析_YYYY（年次推移）と経費分析_当月（当月内訳）をパース。

    戻り値:
        monthly_history: 列=分類、行=YYYY-MM、値=金額
        current_detail:  分類 / 取引先 / 内容 / 金額
    """
    yearly_dfs = extract_tables(yearly_pdf)
    monthly_hist = pd.DataFrame()
    for df in yearly_dfs:
        cols = [c for c in df.columns if re.search(r"\d{4}[-/]?\d{2}", c)]
        if cols and "分類" in "".join(df.columns):
            df = df.set_index(df.columns[0])
            df = df.apply(lambda s: s.map(to_amount))
            monthly_hist = df.transpose()
            monthly_hist.index = [re.sub(r"[^\d]", "", i)[:6] for i in monthly_hist.index]
            break

    cur_dfs = extract_tables(monthly_pdf)
    current_detail = pd.DataFrame(columns=["分類", "取引先", "内容", "金額"])
    for df in cur_dfs:
        cols = {c: c for c in df.columns}
        needed = {"分類", "金額"}
        if needed.issubset(set(cols)):
            keep = [c for c in ["分類", "取引先", "内容", "金額", "摘要"] if c in df.columns]
            tmp = df[keep].copy()
            tmp["金額"] = tmp["金額"].map(to_amount)
            tmp = tmp.dropna(subset=["金額"])
            for c in ["取引先", "内容", "摘要"]:
                if c not in tmp.columns:
                    tmp[c] = ""
            tmp["内容"] = tmp.get("内容", "").fillna("") + tmp.get("摘要", "").fillna("")
            current_detail = pd.concat(
                [current_detail, tmp[["分類", "取引先", "内容", "金額"]]],
                ignore_index=True,
            )
    return monthly_hist, current_detail


def parse_assistants(pdf: Path) -> pd.DataFrame:
    """アシスタントタスクリスト: 氏名 / 年月 / 金額（タスク内容含む場合あり）"""
    records: list[dict] = []
    for df in extract_tables(pdf):
        name_col = next((c for c in df.columns if re.search(r"氏名|担当|アシスタント", c)), None)
        amt_col = next((c for c in df.columns if re.search(r"金額|報酬|合計", c)), None)
        date_col = next((c for c in df.columns if re.search(r"日付|年月|支払", c)), None)
        task_col = next((c for c in df.columns if re.search(r"タスク|内容|業務", c)), None)
        if not (name_col and amt_col):
            continue
        for _, row in df.iterrows():
            amt = to_amount(row.get(amt_col))
            if amt is None:
                continue
            ym = ""
            if date_col:
                m = re.search(r"(\d{4})[-/]?(\d{2})", str(row.get(date_col, "")))
                if m:
                    ym = m.group(1) + m.group(2)
            records.append({
                "氏名": str(row.get(name_col, "")).strip(),
                "年月": ym,
                "タスク": str(row.get(task_col, "")).strip() if task_col else "",
                "金額": amt,
            })
    return pd.DataFrame(records)


def parse_projects(pdf: Path) -> pd.DataFrame:
    """案件一覧: 案件名 / 取引先 / 入金日 / 売上 / 原価 / 粗利率"""
    rows: list[dict] = []
    for df in extract_tables(pdf):
        cols = df.columns.tolist()
        def find(patt: str) -> str | None:
            return next((c for c in cols if re.search(patt, c)), None)

        name = find(r"案件|プロジェクト")
        client = find(r"取引先|顧客|クライアント")
        pay_date = find(r"入金日|入金予定|支払")
        sales = find(r"売上|売上高|請求")
        cost = find(r"原価|仕入|費用|コスト")
        if not (name and sales):
            continue
        for _, r in df.iterrows():
            s = to_amount(r.get(sales))
            c = to_amount(r.get(cost)) if cost else 0.0
            if s is None:
                continue
            gm = (s - (c or 0)) / s if s else 0.0
            rows.append({
                "案件名": str(r.get(name, "")).strip(),
                "取引先": str(r.get(client, "")).strip() if client else "",
                "入金日": re.sub(r"[^\d]", "", str(r.get(pay_date, "")))[:6] if pay_date else "",
                "売上": s or 0.0,
                "原価": c or 0.0,
                "粗利": (s or 0) - (c or 0),
                "粗利率": gm,
            })
    return pd.DataFrame(rows)


def parse_pl(pdf: Path) -> pd.DataFrame:
    """損益レポート: 年月ごとの売上・売上原価・粗利・販管費・営業利益・経常利益"""
    records: list[dict] = []
    keys = ["売上高", "売上原価", "売上総利益", "販管費", "営業利益", "経常利益", "当期純利益"]
    for df in extract_tables(pdf):
        ym_cols = [c for c in df.columns if re.search(r"\d{4}[-/]?\d{2}", c)]
        label_col = df.columns[0]
        if not ym_cols or df[label_col].isna().all():
            continue
        for _, r in df.iterrows():
            label = str(r[label_col]).strip()
            if not any(k in label for k in keys):
                continue
            for col in ym_cols:
                ym = re.sub(r"[^\d]", "", col)[:6]
                val = to_amount(r[col])
                if val is None:
                    continue
                records.append({"年月": ym, "項目": label, "金額": val})
    return pd.DataFrame(records)


# ---------- analysis ----------
def analyze_expenses(monthly_hist: pd.DataFrame, current_detail: pd.DataFrame,
                     code: str, threshold: float = 0.20) -> pd.DataFrame:
    """各分類の平均値乖離分析。±threshold以上を抽出。"""
    if monthly_hist.empty:
        return pd.DataFrame(columns=["分類", "当月金額", "平均値", "乖離率", "差額", "原因取引先"])

    means = monthly_hist.mean(axis=0)
    if code not in monthly_hist.index and current_detail.empty:
        return pd.DataFrame()

    # 当月金額: まず年次推移PDFから、無ければ当月PDFの集計
    if code in monthly_hist.index:
        current = monthly_hist.loc[code]
    else:
        current = current_detail.groupby("分類")["金額"].sum()

    rows = []
    for cat, mean in means.items():
        cur = float(current.get(cat, 0) or 0)
        if mean in (0, None) or pd.isna(mean):
            continue
        dev = (cur - mean) / mean if mean else 0
        if abs(dev) < threshold:
            continue
        reason = ""
        if not current_detail.empty:
            sub = current_detail[current_detail["分類"] == cat]
            if not sub.empty:
                top = sub.loc[sub["金額"].idxmax()]
                reason = f"{top['取引先']} / {top['内容']} ({int(top['金額']):,}円)"
        rows.append({
            "分類": cat,
            "当月金額": int(cur),
            "平均値": int(mean),
            "乖離率": round(dev * 100, 1),
            "差額": int(cur - mean),
            "原因取引先": reason,
        })
    return pd.DataFrame(rows).sort_values("乖離率", key=abs, ascending=False)


def analyze_assistants(assistants: pd.DataFrame, code: str,
                       threshold: float = 0.20) -> pd.DataFrame:
    if assistants.empty:
        return pd.DataFrame()
    pivot = assistants.pivot_table(index="年月", columns="氏名",
                                    values="金額", aggfunc="sum").fillna(0)
    means = pivot.mean(axis=0)
    if code not in pivot.index:
        return pd.DataFrame()
    cur = pivot.loc[code]
    rows = []
    for name, mean in means.items():
        c = cur.get(name, 0)
        if mean == 0:
            continue
        dev = (c - mean) / mean
        if abs(dev) < threshold:
            continue
        rows.append({
            "氏名": name,
            "当月金額": int(c),
            "平均値": int(mean),
            "乖離率": round(dev * 100, 1),
            "差額": int(c - mean),
        })
    return pd.DataFrame(rows).sort_values("乖離率", key=abs, ascending=False)


def analyze_projects(projects: pd.DataFrame, code: str) -> pd.DataFrame:
    if projects.empty:
        return pd.DataFrame()
    cur = projects[projects["入金日"].str.startswith(code)]
    if cur.empty:
        return pd.DataFrame()
    cur = cur.copy()
    cur["警告"] = cur["粗利率"].apply(
        lambda r: "赤字案件" if r < 0 else ("低粗利" if r < 0.30 else "")
    )
    cur["粗利率表示"] = (cur["粗利率"] * 100).round(1).astype(str) + "%"
    return cur.sort_values("粗利率")


def simulate_cash(pl: pd.DataFrame, code: str, horizon: int = 6) -> pd.DataFrame:
    if pl.empty:
        return pd.DataFrame()
    piv = pl.pivot_table(index="年月", columns="項目",
                          values="金額", aggfunc="sum").sort_index()
    profit_cols = [c for c in ["経常利益", "当期純利益", "営業利益"] if c in piv.columns]
    if not profit_cols:
        return pd.DataFrame()
    profit = piv[profit_cols[0]]
    sales = piv.get("売上高", pd.Series(dtype=float))
    rate = (profit / sales.replace(0, pd.NA)).dropna()
    avg_profit = profit.tail(6).mean()

    cur_idx = profit.index.get_loc(code) if code in profit.index else len(profit) - 1
    sim_rows = []
    running = 0.0
    for i in range(horizon):
        ym_int = int(profit.index[cur_idx]) + i + 1
        running += avg_profit
        sim_rows.append({
            "年月(予測)": str(ym_int),
            "予測経常利益": int(avg_profit),
            "累計キャッシュ増減": int(running),
        })
    return pd.DataFrame(sim_rows)


# ---------- plotting ----------
def plot_expense_trend(monthly_hist: pd.DataFrame, outfile: Path) -> None:
    if monthly_hist.empty:
        return
    top = monthly_hist.sum(axis=0).sort_values(ascending=False).head(8).index
    ax = monthly_hist[top].plot(kind="line", marker="o", figsize=(11, 5))
    ax.set_title("経費分類別 月次推移 (上位8分類)")
    ax.set_xlabel("年月")
    ax.set_ylabel("金額(円)")
    ax.grid(alpha=0.3)
    ax.legend(loc="upper left", bbox_to_anchor=(1.02, 1), fontsize=8)
    plt.tight_layout()
    plt.savefig(outfile, dpi=140)
    plt.close()


def plot_pl_trend(pl: pd.DataFrame, outfile: Path) -> None:
    if pl.empty:
        return
    piv = pl.pivot_table(index="年月", columns="項目",
                          values="金額", aggfunc="sum").sort_index()
    fig, ax1 = plt.subplots(figsize=(11, 5))
    for col in ["売上高", "売上総利益", "経常利益"]:
        if col in piv.columns:
            ax1.plot(piv.index, piv[col], marker="o", label=col)
    ax1.set_xlabel("年月")
    ax1.set_ylabel("金額(円)")
    ax1.grid(alpha=0.3)
    ax1.legend(loc="upper left")

    if "売上高" in piv.columns and "経常利益" in piv.columns:
        ax2 = ax1.twinx()
        rate = (piv["経常利益"] / piv["売上高"].replace(0, pd.NA) * 100)
        ax2.plot(piv.index, rate, color="red", linestyle="--", label="経常利益率(%)")
        ax2.axhline(10, color="gray", linestyle=":", linewidth=1)
        ax2.set_ylabel("経常利益率 (%)")
        ax2.legend(loc="upper right")
    plt.title("損益推移と経常利益率")
    plt.tight_layout()
    plt.savefig(outfile, dpi=140)
    plt.close()


# ---------- report ----------
def build_cfo_comments(exp_dev: pd.DataFrame, prj: pd.DataFrame,
                        pl: pd.DataFrame, code: str) -> list[str]:
    c: list[str] = []
    if not exp_dev.empty:
        over = exp_dev[exp_dev["乖離率"] > 20]
        if not over.empty:
            cats = "、".join(over["分類"].head(3))
            c.append(f"経費：{cats} が平均比+20%超。該当分類の取引先と発注量を棚卸しし、代替見積りで即時コスト最適化を検討。")
    if not prj.empty:
        loss = prj[prj["粗利率"] < 0]
        low = prj[(prj["粗利率"] >= 0) & (prj["粗利率"] < 0.30)]
        if not loss.empty:
            c.append(f"案件：赤字{len(loss)}件。工数超過/値付け誤り/追加請求漏れを即検証し、次回から下限粗利30%をルール化。")
        if not low.empty:
            c.append(f"案件：低粗利(30%未満){len(low)}件。原価構成の再交渉と、代替外注先/内製化で粗利底上げ。")
    if not pl.empty:
        piv = pl.pivot_table(index="年月", columns="項目",
                              values="金額", aggfunc="sum").sort_index()
        if "売上高" in piv.columns and "経常利益" in piv.columns and code in piv.index:
            r = piv.loc[code, "経常利益"] / (piv.loc[code, "売上高"] or 1) * 100
            if r < 10:
                c.append(f"収益性：{code}の経常利益率{r:.1f}%。10%目標に対し未達。固定費圧縮と高粗利案件比率向上を短期施策に。")
            else:
                c.append(f"収益性：{code}の経常利益率{r:.1f}%。目標10%を維持。現水準のオペレーションと粗利管理を継続。")
    c.append("全体方針：月次の粗利率KPI(案件別30%)、経常利益率10%、経費分類±20%の3指標をダッシュボード化し早期是正。")
    return c


def write_report(result: AnalysisResult, outdir: Path) -> Path:
    outdir.mkdir(parents=True, exist_ok=True)
    md = outdir / f"report_{result.code}.md"
    with md.open("w", encoding="utf-8") as f:
        f.write(f"# 経費・経常利益分析レポート ({result.code})\n\n")

        if result.warnings:
            f.write("## 注意事項\n")
            for w in result.warnings:
                f.write(f"- {w}\n")
            f.write("\n")

        f.write("## 1. 経費分析 (平均±20%乖離)\n\n")
        if result.expense_table.empty:
            f.write("_データなし_\n\n")
        else:
            f.write(result.expense_table.to_markdown(index=False) + "\n\n")

        f.write("## 2. アシスタントタスク分析\n\n")
        if result.assistant_table.empty:
            f.write("_データなし_\n\n")
        else:
            f.write(result.assistant_table.to_markdown(index=False) + "\n\n")

        f.write("## 3. 案件分析 (粗利率昇順 / 赤字・低粗利警告)\n\n")
        if result.project_table.empty:
            f.write("_当月の入金案件なし_\n\n")
        else:
            cols = ["案件名", "取引先", "売上", "原価", "粗利率表示", "警告"]
            f.write(result.project_table[cols].to_markdown(index=False) + "\n\n")

        f.write("## 4. 損益推移・キャッシュシミュレーション\n\n")
        f.write("![損益推移](pl_trend.png)\n\n")
        f.write("![経費推移](expense_trend.png)\n\n")
        if not result.cash_sim.empty:
            f.write(result.cash_sim.to_markdown(index=False) + "\n\n")

        f.write("## 5. CFO視点の改善アクション\n\n")
        for c in result.cfo_comments:
            f.write(f"- {c}\n")
    return md


# ---------- orchestrator ----------
def run(args: argparse.Namespace) -> int:
    setup_japanese_font()
    outdir = Path(args.outdir)
    result = AnalysisResult(code=args.code)

    # --- parse PDFs ---
    try:
        monthly_hist, cur_detail = parse_expense_pdfs(
            Path(args.yearly), Path(args.monthly_exp), args.code)
    except FileNotFoundError as e:
        print(f"[ERROR] 経費PDFが見つかりません: {e}", file=sys.stderr)
        return 2

    assistants = parse_assistants(Path(args.assistants))
    projects = parse_projects(Path(args.projects))
    pl = parse_pl(Path(args.pl))

    # --- existence check ---
    code_found = any([
        args.code in monthly_hist.index,
        (not cur_detail.empty),
        (not assistants.empty and args.code in set(assistants["年月"])),
        (not projects.empty and projects["入金日"].str.startswith(args.code).any()),
        (not pl.empty and args.code in set(pl["年月"])),
    ])
    if not code_found:
        result.warnings.append(f"指定コード {args.code} が全PDFに存在しません。")

    # --- analyses ---
    result.expense_table = analyze_expenses(monthly_hist, cur_detail, args.code)
    result.assistant_table = analyze_assistants(assistants, args.code)
    result.project_table = analyze_projects(projects, args.code)
    result.cash_sim = simulate_cash(pl, args.code)

    if monthly_hist.empty:
        result.warnings.append("経費分析_YYYYから月次推移を抽出できませんでした。")
    if assistants.empty:
        result.warnings.append("アシスタントタスクリストを抽出できませんでした。")
    if projects.empty:
        result.warnings.append("案件一覧を抽出できませんでした。")
    if pl.empty:
        result.warnings.append("損益レポートを抽出できませんでした。")

    # --- plots ---
    outdir.mkdir(parents=True, exist_ok=True)
    plot_expense_trend(monthly_hist, outdir / "expense_trend.png")
    plot_pl_trend(pl, outdir / "pl_trend.png")

    # --- CFO comments ---
    result.cfo_comments = build_cfo_comments(
        result.expense_table, result.project_table, pl, args.code)

    md_path = write_report(result, outdir)
    print(f"レポート出力: {md_path}")
    print(f"図: {outdir / 'pl_trend.png'}, {outdir / 'expense_trend.png'}")
    return 0


def main() -> int:
    p = argparse.ArgumentParser(description="経費分析・経常利益分析")
    p.add_argument("--yearly", required=True, help="経費分析_YYYY.pdf")
    p.add_argument("--monthly-exp", required=True, help="経費分析_当月.pdf")
    p.add_argument("--assistants", required=True, help="アシスタントタスクリスト.pdf")
    p.add_argument("--projects", required=True, help="案件一覧.pdf")
    p.add_argument("--pl", required=True, help="損益レポート.pdf")
    p.add_argument("--code", required=True, help="分析対象YYYYMM (例: 202603)")
    p.add_argument("--outdir", default="./out", help="出力ディレクトリ")
    args = p.parse_args()
    try:
        yyyymm_key(args.code)
    except ValueError as e:
        print(f"[ERROR] {e}", file=sys.stderr)
        return 2
    return run(args)


if __name__ == "__main__":
    sys.exit(main())
