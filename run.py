"""
CSV Data Explorer
=================
A simple interactive tool to load, explore, clean, chart, and export CSV/Excel data.
Usage: python explorer.py
"""

import os
import sys

# ── dependency check ──────────────────────────────────────────────────────────
def check_deps():
    missing = []
    for pkg in ["pandas", "numpy", "matplotlib", "plotly"]:
        try:
            __import__(pkg)
        except ImportError:
            missing.append(pkg)
    if missing:
        print(f"\n⚠  Missing packages: {', '.join(missing)}")
        print(f"   Run: pip install {' '.join(missing)}\n")
        sys.exit(1)

check_deps()

import pandas as pd
import numpy as np
import matplotlib
matplotlib.use("Agg")          # no GUI window needed
import matplotlib.pyplot as plt
from dataclasses import dataclass, field
from typing import Optional
import datetime, webbrowser

IMAGE_OUTPUT_DIR = "image_output"
HTML_OUTPUT_DIR = "outputs_html"

# ─────────────────────────────────────────────────────────────────────────────
# Helpers
# ─────────────────────────────────────────────────────────────────────────────

def clear():
    os.system("cls" if os.name == "nt" else "clear")

def banner():
    print("\n" + "═"*52)
    print("   📊  CSV DATA EXPLORER")
    print("═"*52)

def hr():
    print("─"*52)

def pause():
    input("\nPress Enter to continue…")

def pick(prompt: str, options: list[str]) -> int:
    """Show numbered menu, return 1-based index."""
    for i, o in enumerate(options, 1):
        print(f"  [{i}] {o}")
    while True:
        try:
            choice = int(input(f"\n{prompt}: "))
            if 1 <= choice <= len(options):
                return choice
        except ValueError:
            pass
        print(f"  Please enter a number between 1 and {len(options)}.")

def pick_column(df: pd.DataFrame, prompt: str, only_numeric=False) -> str:
    cols = [c for c in df.columns if (pd.api.types.is_numeric_dtype(df[c]) if only_numeric else True)]
    if not cols:
        print("  No suitable columns found.")
        return ""
    print()
    for i, c in enumerate(cols, 1):
        dtype = "num" if pd.api.types.is_numeric_dtype(df[c]) else "text"
        print(f"  [{i}] {c}  ({dtype})")
    while True:
        try:
            idx = int(input(f"\n{prompt}: ")) - 1
            if 0 <= idx < len(cols):
                return cols[idx]
        except ValueError:
            pass
        print("  Invalid choice.")

# ─────────────────────────────────────────────────────────────────────────────
# DataExplorer class
# ─────────────────────────────────────────────────────────────────────────────

@dataclass
class DataExplorer:
    filepath: str = ""
    df_original: pd.DataFrame = field(default_factory=pd.DataFrame)
    df: pd.DataFrame = field(default_factory=pd.DataFrame)
    charts: list[str] = field(default_factory=list)

    def __post_init__(self):
        os.makedirs(IMAGE_OUTPUT_DIR, exist_ok=True)
        os.makedirs(HTML_OUTPUT_DIR, exist_ok=True)

    # ── 1. LOAD ───────────────────────────────────────────────────────────────

    def load(self):
        clear(); banner()
        print("\n📂  Load a CSV or Excel file")
        hr()
        path = input("  File path (or drag-and-drop here): ").strip().strip("'\"")
        if not os.path.isfile(path):
            print(f"  ❌  File not found: {path}")
            pause(); return

        try:
            ext = os.path.splitext(path)[1].lower()
            if ext in (".xlsx", ".xls"):
                self.df_original = pd.read_excel(path)
            else:
                self.df_original = pd.read_csv(path)
            self.df = self.df_original.copy()
            self.filepath = path
            self.charts.clear()
            print(f"\n  ✅  Loaded  →  {self.df.shape[0]:,} rows × {self.df.shape[1]} columns")
            hr()
            print(self.df.head(5).to_string(index=False))
            hr()
            print("  Column types:")
            for col in self.df.columns:
                dtype = "numeric" if pd.api.types.is_numeric_dtype(self.df[col]) else \
                        "date" if pd.api.types.is_datetime64_any_dtype(self.df[col]) else "text"
                nulls = self.df[col].isna().sum()
                print(f"    • {col:30s}  {dtype:8s}  ({nulls} nulls)")
        except Exception as e:
            print(f"  ❌  Error reading file: {e}")
        pause()

    # ── 2. STATS ──────────────────────────────────────────────────────────────

    def stats(self):
        self._require_data()
        clear(); banner()
        print("\n📈  Auto Statistics Summary")
        hr()

        num_cols = self.df.select_dtypes(include="number").columns.tolist()
        txt_cols = self.df.select_dtypes(exclude="number").columns.tolist()

        if num_cols:
            print("\n  Numeric columns:")
            desc = self.df[num_cols].describe().T
            desc["nulls"] = self.df[num_cols].isna().sum()
            desc["median"] = self.df[num_cols].median()
            print(desc[["count","min","max","mean","median","std","nulls"]].to_string())

        if txt_cols:
            print("\n  Text columns:")
            for col in txt_cols:
                vc = self.df[col].value_counts()
                top = vc.index[0] if len(vc) else "—"
                print(f"    • {col}: {self.df[col].nunique()} unique  |  most common → '{top}' ({vc.iloc[0] if len(vc) else 0}×)")

        pause()

    # ── 3. FILTER ─────────────────────────────────────────────────────────────

    def filter_data(self):
        self._require_data()
        clear(); banner()
        print("\n🔍  Filter & Group Data")
        hr()
        print(f"  Current rows: {len(self.df):,}")

        # pick column
        col = pick_column(self.df, "Filter by column (number)")
        if not col:
            pause(); return

        if pd.api.types.is_numeric_dtype(self.df[col]):
            mn = self.df[col].min(); mx = self.df[col].max()
            print(f"\n  Range: {mn} – {mx}")
            try:
                lo = float(input(f"  Min value [{mn}]: ") or mn)
                hi = float(input(f"  Max value [{mx}]: ") or mx)
                self.df = self.df[(self.df[col] >= lo) & (self.df[col] <= hi)]
            except ValueError:
                print("  Invalid input, filter skipped.")
        else:
            vals = self.df[col].unique().tolist()
            print(f"\n  Unique values ({len(vals)}):", ", ".join(str(v) for v in vals[:20]))
            keep = input("  Keep only (comma-separated, blank = keep all): ").strip()
            if keep:
                keep_list = [v.strip() for v in keep.split(",")]
                self.df = self.df[self.df[col].astype(str).isin(keep_list)]

        # optional sort
        sort = input("\n  Sort by column? (Enter column name or blank to skip): ").strip()
        if sort and sort in self.df.columns:
            asc = input("  Ascending? [Y/n]: ").strip().lower() != "n"
            self.df = self.df.sort_values(sort, ascending=asc)

        print(f"\n  ✅  Rows after filter: {len(self.df):,}")
        print(self.df.head(10).to_string(index=False))
        pause()

    # ── 4. CHART ──────────────────────────────────────────────────────────────

    def make_chart(self):
        self._require_data()
        clear(); banner()
        print("\n📊  Chart Generator")
        hr()

        chart_types = ["Bar", "Line", "Histogram", "Scatter", "Pie"]
        choice = pick("Chart type", chart_types)
        ctype = chart_types[choice - 1].lower()

        fig, ax = plt.subplots(figsize=(9, 5))
        fig.patch.set_facecolor("#f8f9fa")
        ax.set_facecolor("#f8f9fa")

        try:
            if ctype == "histogram":
                col = pick_column(self.df, "Column (number)", only_numeric=True)
                if not col: pause(); return
                ax.hist(self.df[col].dropna(), bins=20, color="#4A90D9", edgecolor="white")
                ax.set_title(f"Histogram – {col}", fontsize=14, fontweight="bold")
                ax.set_xlabel(col); ax.set_ylabel("Count")

            elif ctype == "pie":
                col = pick_column(self.df, "Category column (number)")
                if not col: pause(); return
                counts = self.df[col].value_counts().head(8)
                ax.pie(counts.values, labels=counts.index, autopct="%1.1f%%", startangle=140)
                ax.set_title(f"Pie – {col}", fontsize=14, fontweight="bold")

            else:
                print("\n  X-axis:"); xcol = pick_column(self.df, "X column")
                print("\n  Y-axis:"); ycol = pick_column(self.df, "Y column (numeric)", only_numeric=True)
                if not xcol or not ycol: pause(); return

                if ctype == "bar":
                    data = self.df.groupby(xcol)[ycol].mean()
                    ax.bar(data.index.astype(str), data.values, color="#4A90D9", edgecolor="white")
                    ax.set_title(f"Bar – {ycol} by {xcol}", fontsize=14, fontweight="bold")
                    plt.xticks(rotation=45, ha="right")
                elif ctype == "line":
                    ax.plot(self.df[xcol], self.df[ycol], color="#E05252", linewidth=2)
                    ax.set_title(f"Line – {ycol} vs {xcol}", fontsize=14, fontweight="bold")
                elif ctype == "scatter":
                    ax.scatter(self.df[xcol], self.df[ycol], alpha=0.6, color="#4A90D9")
                    ax.set_title(f"Scatter – {ycol} vs {xcol}", fontsize=14, fontweight="bold")
                ax.set_xlabel(xcol); ax.set_ylabel(ycol)

            ax.grid(axis="y", linestyle="--", alpha=0.5)
            plt.tight_layout()

            ts = datetime.datetime.now().strftime("%H%M%S")
            outfile = os.path.join(IMAGE_OUTPUT_DIR, f"chart_{ctype}_{ts}.png")
            fig.savefig(outfile, dpi=150, bbox_inches="tight")
            plt.close()
            self.charts.append(outfile)
            print(f"\n  ✅  Chart saved → {os.path.abspath(outfile)}")

        except Exception as e:
            print(f"  ❌  Chart error: {e}")
        pause()

    # ── 5. CLEAN ─────────────────────────────────────────────────────────────

    def clean_data(self):
        self._require_data()
        clear(); banner()
        print("\n🧹  Data Cleaning Helpers")
        hr()

        nulls = self.df.isna().sum()
        total_nulls = nulls.sum()
        dups = self.df.duplicated().sum()

        print(f"  Missing values : {total_nulls:,}")
        print(f"  Duplicate rows : {dups:,}")

        if total_nulls > 0:
            print("\n  Null columns:")
            for col, n in nulls[nulls > 0].items():
                print(f"    • {col}: {n} nulls")

            action = pick("Handle missing values",
                          ["Drop rows with any null",
                           "Fill numeric nulls with mean",
                           "Fill numeric nulls with median",
                           "Flag nulls (add _missing columns)",
                           "Skip"])
            if action == 1:
                before = len(self.df)
                self.df = self.df.dropna()
                print(f"  ✅  Dropped {before - len(self.df):,} rows.")
            elif action in (2, 3):
                for col in self.df.select_dtypes(include="number").columns:
                    fill_val = self.df[col].mean() if action == 2 else self.df[col].median()
                    self.df[col] = self.df[col].fillna(fill_val)
                print("  ✅  Numeric nulls filled.")
            elif action == 4:
                for col in nulls[nulls > 0].index:
                    self.df[f"{col}_missing"] = self.df[col].isna().astype(int)
                print("  ✅  Missing-flag columns added.")

        if dups > 0:
            if input(f"\n  Remove {dups} duplicate rows? [y/N]: ").lower() == "y":
                self.df = self.df.drop_duplicates()
                print(f"  ✅  Duplicates removed.")

        # rename column
        if input("\n  Rename a column? [y/N]: ").lower() == "y":
            col = pick_column(self.df, "Column to rename")
            if col:
                new_name = input(f"  New name for '{col}': ").strip()
                if new_name:
                    self.df = self.df.rename(columns={col: new_name})
                    print(f"  ✅  '{col}' → '{new_name}'")

        pause()

    # ── 6. EXPORT ─────────────────────────────────────────────────────────────

    def export_report(self):
        self._require_data()
        clear(); banner()
        print("\n📄  Export Report")
        hr()

        ts = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
        outfile = os.path.join(HTML_OUTPUT_DIR, f"report_{ts}.html")

        # build stats HTML
        num_cols = self.df.select_dtypes(include="number").columns.tolist()
        stats_html = ""
        if num_cols:
            stats_html = self.df[num_cols].describe().T.to_html(classes="tbl", border=0)

        # encode charts as base64
        import base64
        chart_tags = ""
        for c in self.charts:
            if os.path.isfile(c):
                with open(c, "rb") as f:
                    b64 = base64.b64encode(f.read()).decode()
                chart_tags += f'<img src="data:image/png;base64,{b64}" style="max-width:100%;margin:1rem 0;border-radius:8px;box-shadow:0 2px 8px #0002">'

        data_html = self.df.head(200).to_html(classes="tbl", index=False, border=0)

        html = f"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="utf-8">
<title>CSV Data Explorer Report</title>
<style>
  body {{ font-family: system-ui, sans-serif; max-width: 960px; margin: 2rem auto; padding: 0 1rem; color: #222; }}
  h1 {{ font-size: 1.8rem; border-bottom: 3px solid #4A90D9; padding-bottom: .5rem; }}
  h2 {{ font-size: 1.1rem; margin-top: 2rem; color: #4A90D9; }}
  .meta {{ color: #666; font-size: .9rem; margin-bottom: 2rem; }}
  .tbl {{ border-collapse: collapse; width: 100%; font-size: .85rem; }}
  .tbl th {{ background: #4A90D9; color: #fff; padding: 6px 10px; text-align: left; }}
  .tbl td {{ border-bottom: 1px solid #eee; padding: 5px 10px; }}
  .tbl tr:hover td {{ background: #f5f8ff; }}
</style>
</head>
<body>
<h1>📊 CSV Data Explorer Report</h1>
<p class="meta">
  File: <b>{os.path.basename(self.filepath)}</b> &nbsp;|&nbsp;
  Rows: <b>{len(self.df):,}</b> &nbsp;|&nbsp;
  Columns: <b>{self.df.shape[1]}</b> &nbsp;|&nbsp;
  Generated: <b>{datetime.datetime.now().strftime('%Y-%m-%d %H:%M')}</b>
</p>

<h2>Statistics Summary</h2>
{stats_html or "<p>No numeric columns.</p>"}

{"<h2>Charts</h2>" + chart_tags if chart_tags else ""}

<h2>Data Preview (first 200 rows)</h2>
{data_html}
</body>
</html>"""

        with open(outfile, "w", encoding="utf-8") as f:
            f.write(html)

        abs_outfile = os.path.abspath(outfile)
        print(f"\n  ✅  Report saved → {abs_outfile}")
        print(f"  🔗  Clickable file URL → file://{abs_outfile}")
        if input("  Open in browser? [Y/n]: ").lower() != "n":
            webbrowser.open(abs_outfile)
        pause()

    # ── RESET ────────────────────────────────────────────────────────────────

    def reset_filters(self):
        self._require_data()
        self.df = self.df_original.copy()
        print("\n  ✅  Data reset to original.")
        pause()

    # ── UTILS ────────────────────────────────────────────────────────────────

    def _require_data(self):
        if self.df.empty:
            print("\n  ⚠  No data loaded. Please load a file first.")
            pause()
            raise SystemExit(0)      # caught by main loop

    def status(self):
        if self.df.empty:
            return "(no file loaded)"
        name = os.path.basename(self.filepath)
        return f"{name}  |  {len(self.df):,} rows × {self.df.shape[1]} cols  |  {len(self.charts)} chart(s)"


# ─────────────────────────────────────────────────────────────────────────────
# Main loop
# ─────────────────────────────────────────────────────────────────────────────

def main():
    explorer = DataExplorer()

    MENU = [
        ("📂  Load file",               explorer.load),
        ("📈  View statistics",          explorer.stats),
        ("🔍  Filter & group data",      explorer.filter_data),
        ("🧹  Clean data",               explorer.clean_data),
        ("📊  Make a chart",             explorer.make_chart),
        ("📄  Export HTML report",       explorer.export_report),
        ("🔄  Reset filters",            explorer.reset_filters),
        ("🚪  Quit",                     None),
    ]

    while True:
        clear(); banner()
        print(f"\n  Status: {explorer.status()}\n")
        hr()
        for i, (label, _) in enumerate(MENU, 1):
            print(f"  [{i}] {label}")
        hr()

        try:
            raw = input("\n  Choose an option: ").strip()
            choice = int(raw)
            if choice < 1 or choice > len(MENU):
                raise ValueError
        except ValueError:
            continue

        label, fn = MENU[choice - 1]

        if fn is None:          # Quit
            print("\n  Goodbye! 👋\n")
            break

        try:
            fn()
        except SystemExit:
            pass                # _require_data raised — loop back to menu

if __name__ == "__main__":
    main()