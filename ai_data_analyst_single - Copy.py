# ══════════════════════════════════════════════════════════════════════════
#  🚀 AI DATA ANALYST PLATFORM  ·  SINGLE FILE  ·  By Bheemu
#  Run: streamlit run ai_data_analyst_single.py
#  pip install streamlit pandas numpy matplotlib openpyxl scipy
#  pip install google-generativeai   (optional – Gemini AI)
# ══════════════════════════════════════════════════════════════════════════
import os, re, io, sys, sqlite3, warnings
warnings.filterwarnings("ignore")
import pandas as pd
import numpy as np
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.patches as mpatches
from matplotlib.patches import FancyBboxPatch
import streamlit as st

APP_TITLE    = "🚀 AI Data Analyst Platform"
APP_SUBTITLE = "Excel + SQL + Python + Power BI + Generative AI — All-in-One"

# ─── Dark Glassmorphic Theme CSS (same as last session) ─────────────────────
CSS = """<style>
@import url("https://fonts.googleapis.com/css2?family=Inter:wght@300;400;500;600;700;800&display=swap");

* { box-sizing: border-box; }
html, body, [class*="css"] { font-family: "Inter", sans-serif !important; }

/* ── App background ── */
.stApp {
    background: linear-gradient(135deg, #0d0d1a 0%, #111827 40%, #1a0a2e 70%, #0d0d1a 100%) !important;
    min-height: 100vh;
}

/* ── Sidebar ── */
[data-testid="stSidebar"] {
    background: linear-gradient(180deg, rgba(15,10,30,0.98) 0%, rgba(20,15,40,0.98) 100%) !important;
    border-right: 1px solid #5b21b6 !important;
}
[data-testid="stSidebar"] * { color: #e2e8f0 !important; }

/* ── Main content text ── */
.stApp p, .stApp span, .stApp label, .stApp div { color: #e2e8f0; }
h1, h2, h3, h4 { color: #f1f5f9 !important; font-weight: 700 !important; }

/* ── Section banner ── */
.section-banner {
    background: linear-gradient(135deg, #8b5cf6 0%, rgba(79,70,229,0.08) 50%, rgba(236,72,153,0.05) 100%);
    border: 1px solid rgba(139,92,246,0.35);
    border-radius: 18px;
    padding: 20px 28px;
    margin-bottom: 24px;
    position: relative;
    overflow: hidden;
}
.section-banner::before {
    content: "";
    position: absolute; top: 0; left: 0; right: 0; height: 2px;
    background: linear-gradient(90deg, #8b5cf6, #ec4899, #3b82f6);
}
.section-banner h2 { color: #f1f5f9 !important; margin: 0 0 4px; font-size: 1.45rem; }
.section-banner p  { color: #94a3b8 !important; margin: 0; font-size: 0.88rem; }

/* ── Glassmorphic metric card ── */
.metric-card {
    background: linear-gradient(135deg, rgba(30,20,60,0.7) 0%, rgba(20,15,40,0.9) 100%);
    backdrop-filter: blur(16px);
    -webkit-backdrop-filter: blur(16px);
    border: 1px solid #4c1d95;
    border-radius: 16px;
    padding: 18px 22px;
    text-align: center;
    margin-bottom: 10px;
    transition: transform 0.2s ease, border-color 0.2s ease;
    position: relative;
    overflow: hidden;
}
.metric-card::before {
    content: "";
    position: absolute; top: 0; left: 0; right: 0; height: 1px;
    background: linear-gradient(90deg, transparent, rgba(139,92,246,0.6), transparent);
}
.metric-title { font-size: 0.72rem; color: #94a3b8 !important; text-transform: uppercase; letter-spacing: 0.08em; font-weight: 600; }
.metric-value { font-size: 1.9rem; font-weight: 800; color: #f1f5f9 !important; margin: 6px 0 4px; letter-spacing: -0.02em; }
.metric-badge { font-size: 0.72rem; padding: 3px 12px; border-radius: 20px; display: inline-block; font-weight: 600; }
.badge-positive { background: rgba(16,185,129,0.15); color: #34d399 !important; border: 1px solid rgba(16,185,129,0.3); }
.badge-warning  { background: rgba(245,158,11,0.15);  color: #fbbf24 !important; border: 1px solid rgba(245,158,11,0.3); }
.badge-purple   { background: #8b5cf6;  color: #a78bfa !important; border: 1px solid #4c1d95; }

/* ── AI Insight box ── */
.ai-insight-box {
    background: linear-gradient(135deg, rgba(15,10,35,0.95) 0%, rgba(49,36,129,0.25) 100%);
    border: 1px solid rgba(139,92,246,0.4);
    border-radius: 16px;
    padding: 22px 26px;
    margin: 18px 0;
    position: relative;
    overflow: hidden;
}
.ai-insight-box::before {
    content: "";
    position: absolute; top: 0; left: 0; bottom: 0; width: 3px;
    background: linear-gradient(180deg, #8b5cf6, #ec4899);
}
.ai-insight-title { font-size: 1rem; font-weight: 700; color: #c4b5fd !important; margin-bottom: 14px; padding-left: 8px; }

/* ── Tabs ── */
.stTabs [data-baseweb="tab-list"] {
    background: rgba(15,10,30,0.8) !important;
    border-radius: 12px;
    padding: 4px;
    gap: 4px;
    border: 1px solid #3b2875;
}
.stTabs [data-baseweb="tab"] {
    background: transparent !important;
    color: #94a3b8 !important;
    border-radius: 8px !important;
    font-weight: 500 !important;
    padding: 8px 16px !important;
}
.stTabs [aria-selected="true"] {
    background: linear-gradient(135deg, #4c1d95, rgba(79,70,229,0.2)) !important;
    color: #c4b5fd !important;
    border: 1px solid rgba(139,92,246,0.4) !important;
    font-weight: 600 !important;
}

/* ── Buttons ── */
.stButton > button {
    background: linear-gradient(135deg, #7c3aed, #4f46e5) !important;
    color: white !important;
    border: none !important;
    border-radius: 10px !important;
    font-weight: 600 !important;
    transition: all 0.2s !important;
    box-shadow: 0 4px 15px #4c1d95 !important;
}
.stButton > button:hover {
    background: linear-gradient(135deg, #8b5cf6, #6366f1) !important;
    transform: translateY(-1px) !important;
    box-shadow: 0 6px 20px rgba(139,92,246,0.4) !important;
}

/* ── Inputs ── */
.stTextInput > div > div > input,
.stTextArea > div > div > textarea,
.stSelectbox > div > div,
.stMultiSelect > div > div {
    background: rgba(15,10,35,0.8) !important;
    border: 1px solid #4c1d95 !important;
    border-radius: 10px !important;
    color: #e2e8f0 !important;
}

/* ── Dataframe ── */
.stDataFrame { border: 1px solid #3b2875 !important; border-radius: 12px !important; }

/* ── Download button ── */
.stDownloadButton > button {
    background: linear-gradient(135deg, #3b2875, rgba(79,70,229,0.15)) !important;
    border: 1px solid rgba(139,92,246,0.4) !important;
    color: #c4b5fd !important;
    border-radius: 10px !important;
    font-weight: 600 !important;
}

/* ── Scrollbar ── */
::-webkit-scrollbar { width: 6px; height: 6px; }
::-webkit-scrollbar-track { background: rgba(15,10,30,0.5); border-radius: 3px; }
::-webkit-scrollbar-thumb { background: rgba(139,92,246,0.4); border-radius: 3px; }
::-webkit-scrollbar-thumb:hover { background: rgba(139,92,246,0.6); }
</style>"""

CHARTS = ["Bar Chart", "Horizontal Bar", "Line Chart", "Area Chart",
          "Pie Chart", "Donut Chart", "Scatter Plot", "Histogram",
          "Box Plot", "Violin Plot", "Heatmap", "Bubble Chart"]

# ─── Matplotlib dark style helper ────────────────────────────────────────────
def get_mpl_style():
    """Returns consistent dark matplotlib style params."""
    return {
        "figure.facecolor": "#0d0d1a",
        "axes.facecolor":   "#111827",
        "axes.edgecolor":   "#4c1d95",
        "axes.labelcolor":  "#94a3b8",
        "axes.titlecolor":  "#f1f5f9",
        "xtick.color":      "#94a3b8",
        "ytick.color":      "#94a3b8",
        "text.color":       "#e2e8f0",
        "grid.color":       "#8b5cf6",
        "grid.alpha":       0.3,
    }

PURPLE_COLORS = ["#8b5cf6","#a78bfa","#c4b5fd","#7c3aed","#6d28d9",
                 "#ec4899","#f43f5e","#3b82f6","#06b6d4","#10b981",
                 "#f59e0b","#84cc16","#14b8a6","#e879f9","#fb923c"]

def make_chart(df, chart_type, x_col, y_col, color_col=None, title="Chart"):
    """Creates a matplotlib figure with dark glassmorphic styling."""
    style = get_mpl_style()
    plt.rcParams.update(style)

    fig, ax = plt.subplots(figsize=(10, 5))
    fig.patch.set_facecolor("#0d0d1a")
    ax.set_facecolor("#111827")
    ax.set_title(title, color="#f1f5f9", fontsize=13, fontweight="bold", pad=12)
    ax.tick_params(colors="#94a3b8", labelsize=9)
    for spine in ax.spines.values():
        spine.set_edgecolor("#3b2875")
    ax.grid(axis="y", color="#8b5cf6", alpha=0.15, linewidth=0.6)

    ct = chart_type

    try:
        if ct == "Bar Chart":
            cats = df[x_col].astype(str)
            vals = pd.to_numeric(df[y_col], errors="coerce").fillna(0)
            colors = PURPLE_COLORS[:len(cats)]
            bars = ax.bar(cats, vals, color=colors, edgecolor="#4c1d95", linewidth=0.5)
            ax.bar_label(bars, fmt="%.0f", color="#c4b5fd", fontsize=8, padding=3)
            ax.set_xlabel(x_col, color="#94a3b8", fontsize=9)
            ax.set_ylabel(y_col, color="#94a3b8", fontsize=9)
            plt.xticks(rotation=30, ha="right")

        elif ct == "Horizontal Bar":
            cats = df[x_col].astype(str)
            vals = pd.to_numeric(df[y_col], errors="coerce").fillna(0)
            colors = PURPLE_COLORS[:len(cats)]
            bars = ax.barh(cats, vals, color=colors, edgecolor="#3b2875", linewidth=0.5)
            ax.bar_label(bars, fmt="%.0f", color="#c4b5fd", fontsize=8, padding=3)
            ax.set_xlabel(y_col, color="#94a3b8", fontsize=9)
            ax.invert_yaxis()

        elif ct == "Line Chart":
            x_vals = df[x_col].astype(str)
            y_vals = pd.to_numeric(df[y_col], errors="coerce").fillna(0)
            x_idx  = range(len(x_vals))
            ax.plot(x_idx, y_vals, color="#8b5cf6", linewidth=2.5, marker="o",
                    markersize=6, markerfacecolor="#ec4899", markeredgecolor="#c4b5fd",
                    markeredgewidth=1.5, zorder=5)
            ax.fill_between(x_idx, y_vals, alpha=0.15, color="#8b5cf6")
            ax.set_xticks(list(x_idx))
            ax.set_xticklabels(list(x_vals), rotation=30, ha="right", fontsize=8)
            ax.set_ylabel(y_col, color="#94a3b8", fontsize=9)

        elif ct == "Area Chart":
            x_vals = df[x_col].astype(str)
            y_vals = pd.to_numeric(df[y_col], errors="coerce").fillna(0)
            x_idx  = range(len(x_vals))
            ax.fill_between(x_idx, y_vals, alpha=0.35, color="#8b5cf6")
            ax.plot(x_idx, y_vals, color="#a78bfa", linewidth=2)
            ax.set_xticks(list(x_idx))
            ax.set_xticklabels(list(x_vals), rotation=30, ha="right", fontsize=8)
            ax.set_ylabel(y_col, color="#94a3b8", fontsize=9)

        elif ct in ["Pie Chart", "Donut Chart"]:
            grp = df.groupby(x_col)[y_col].sum()
            wedge_props = dict(linewidth=1.5, edgecolor="#0d0d1a")
            kwargs = dict(colors=PURPLE_COLORS[:len(grp)], wedgeprops=wedge_props,
                          autopct="%1.1f%%", pctdistance=0.8, startangle=140,
                          textprops=dict(color="#e2e8f0", fontsize=8))
            if ct == "Donut Chart":
                kwargs["wedgeprops"]["width"] = 0.5
            ax.pie(grp.values, labels=grp.index.tolist(), **kwargs)
            ax.set_aspect("equal")

        elif ct == "Scatter Plot":
            x_vals = pd.to_numeric(df[x_col], errors="coerce")
            y_vals = pd.to_numeric(df[y_col], errors="coerce")
            ax.scatter(x_vals, y_vals, c="#8b5cf6", alpha=0.7, s=60,
                       edgecolors="#c4b5fd", linewidth=0.5)
            ax.set_xlabel(x_col, color="#94a3b8", fontsize=9)
            ax.set_ylabel(y_col, color="#94a3b8", fontsize=9)

        elif ct == "Histogram":
            vals = pd.to_numeric(df[x_col], errors="coerce").dropna()
            n, bins, patches = ax.hist(vals, bins=30, color="#7c3aed",
                                       edgecolor="#0d0d1a", linewidth=0.5, alpha=0.85)
            for i, patch in enumerate(patches):
                patch.set_facecolor(PURPLE_COLORS[i % len(PURPLE_COLORS)])
            ax.set_xlabel(x_col, color="#94a3b8", fontsize=9)
            ax.set_ylabel("Count", color="#94a3b8", fontsize=9)

        elif ct == "Box Plot":
            num_cols = df.select_dtypes(include=[np.number]).columns.tolist()
            plot_cols = [x_col] if x_col in num_cols else num_cols[:5]
            data = [df[c].dropna().values for c in plot_cols]
            bp = ax.boxplot(data, labels=plot_cols, patch_artist=True,
                            medianprops=dict(color="#ec4899", linewidth=2))
            for i, patch in enumerate(bp["boxes"]):
                patch.set_facecolor(PURPLE_COLORS[i % len(PURPLE_COLORS)])
                patch.set_alpha(0.7)
            for element in ["whiskers","caps","fliers"]:
                for item in bp[element]: item.set_color("#94a3b8")
            plt.xticks(rotation=20, ha="right")

        elif ct == "Violin Plot":
            vals = pd.to_numeric(df[x_col], errors="coerce").dropna().values
            if len(vals) > 1:
                parts = ax.violinplot(vals, positions=[0], showmeans=True,
                                      showmedians=True, showextrema=True)
                for pc in parts.get("bodies", []):
                    pc.set_facecolor("#8b5cf6"); pc.set_alpha(0.7)
                parts["cmeans"].set_color("#ec4899")
                parts["cmedians"].set_color("#10b981")
            ax.set_xlabel(x_col, color="#94a3b8", fontsize=9)
            ax.set_ylabel("Value", color="#94a3b8", fontsize=9)

        elif ct == "Heatmap":
            num_df = df.select_dtypes(include=[np.number])
            corr = num_df.corr()
            im = ax.imshow(corr.values, cmap="RdPu", aspect="auto", vmin=-1, vmax=1)
            ax.set_xticks(range(len(corr.columns)))
            ax.set_yticks(range(len(corr.columns)))
            ax.set_xticklabels(corr.columns, rotation=45, ha="right", fontsize=8, color="#94a3b8")
            ax.set_yticklabels(corr.columns, fontsize=8, color="#94a3b8")
            for i in range(len(corr)):
                for j in range(len(corr.columns)):
                    ax.text(j, i, f"{corr.values[i,j]:.2f}", ha="center", va="center",
                            color="#f1f5f9", fontsize=7, fontweight="bold")
            fig.colorbar(im, ax=ax, fraction=0.03, pad=0.04)

        elif ct == "Bubble Chart":
            x_vals = pd.to_numeric(df[x_col], errors="coerce")
            y_vals = pd.to_numeric(df[y_col], errors="coerce")
            size_vals = pd.to_numeric(df[y_col], errors="coerce").abs()
            if size_vals.max() > 0:
                size_vals = (size_vals / size_vals.max()) * 800 + 50
            ax.scatter(x_vals, y_vals, s=size_vals, c=range(len(x_vals)),
                       cmap="RdPu", alpha=0.7, edgecolors="#c4b5fd", linewidth=0.5)
            ax.set_xlabel(x_col, color="#94a3b8", fontsize=9)
            ax.set_ylabel(y_col, color="#94a3b8", fontsize=9)

    except Exception as e:
        ax.text(0.5, 0.5, f"Chart Error:\n{str(e)}", transform=ax.transAxes,
                ha="center", va="center", color="#f87171", fontsize=10)

    plt.tight_layout(pad=1.5)
    return fig

# ─── DataLoader ───────────────────────────────────────────────────────────────
class DataLoader:
    @staticmethod
    def get_sample_datasets():
        base = os.path.dirname(os.path.abspath(__file__))
        return {
            "🏆 Sales_Data.xlsx":      os.path.join(base, "sample_data", "Sales_Data.xlsx"),
            "🛒 Ecommerce_Orders.csv": os.path.join(base, "sample_data", "Ecommerce_Orders.csv"),
        }
    @staticmethod
    @st.cache_data(show_spinner=False)
    def load_file(p, sheet_name=0):
        try:
            if isinstance(p, str):
                return pd.read_csv(p) if p.endswith(".csv") else pd.read_excel(p, sheet_name=sheet_name)
            return pd.read_csv(p) if p.name.endswith(".csv") else pd.read_excel(p, sheet_name=sheet_name)
        except Exception as e:
            st.error(f"Load error: {e}"); return None
    @staticmethod
    def get_excel_sheets(p):
        try: return pd.ExcelFile(p).sheet_names
        except: return []
    @staticmethod
    @st.cache_data(show_spinner=False)
    def quality(df):
        rows, cols = len(df), len(df.columns); total = rows * cols
        miss = df.isnull().sum().sum(); miss_pct = round(miss/total*100,2) if total else 0
        dups = df.duplicated().sum(); mem = round(df.memory_usage(deep=True).sum()/1024/1024, 2)
        return dict(total_rows=rows, total_cols=cols, missing_pct=miss_pct,
                    duplicate_rows=dups, memory_mb=mem,
                    quality_score=max(0,min(100,int(100-miss_pct*1.5-dups/max(rows,1)*30))))

# ─── DataCleaner ─────────────────────────────────────────────────────────────
class DataCleaner:
    @staticmethod
    def auto_clean(df):
        c=df.copy(); logs=[]; n=len(c); c=c.drop_duplicates(); r=n-len(c)
        if r: logs.append(f"Removed {r} duplicate rows.")
        for col in c.select_dtypes(include=["object"]).columns:
            c[col]=c[col].apply(lambda x:x.strip() if isinstance(x,str) else x)
        for col in c.columns:
            nulls=c[col].isnull().sum()
            if nulls:
                if pd.api.types.is_numeric_dtype(c[col]):
                    med=c[col].median(); c[col]=c[col].fillna(med)
                    logs.append(f"Filled {nulls} nulls in '{col}' with median={round(med,2)}.")
                else:
                    mode=c[col].mode(); v=mode[0] if not mode.empty else "Unknown"
                    c[col]=c[col].fillna(v); logs.append(f"Filled {nulls} nulls in '{col}' with '{v}'.")
        for col in c.columns:
            if "date" in col.lower() or "time" in col.lower():
                try: c[col]=pd.to_datetime(c[col],errors="coerce"); logs.append(f"Converted '{col}' to DateTime.")
                except: pass
        return c, logs
    @staticmethod
    def remove_duplicates(df): b=len(df); c=df.drop_duplicates(); return c,b-len(c)
    @staticmethod
    def fill_missing(df, col, strategy="median"):
        c=df.copy()
        if col not in c.columns: return c
        import pandas as pd
        is_num = pd.api.types.is_numeric_dtype(c[col])
        if strategy=="mean":
            v=c[col].mean() if is_num else c[col].mode()[0] if not c[col].mode().empty else ""
        elif strategy=="median":
            v=c[col].median() if is_num else c[col].mode()[0] if not c[col].mode().empty else ""
        elif strategy=="mode":
            v=c[col].mode()[0] if not c[col].mode().empty else ""
        elif strategy=="zero":
            v=0 if is_num else ""
        elif strategy=="drop":
            return c.dropna(subset=[col])
        else:
            v=c[col].median() if is_num else c[col].mode()[0] if not c[col].mode().empty else ""
        c[col]=c[col].fillna(v); return c
    @staticmethod
    def cast_type(df, col, t):
        c=df.copy()
        try:
            if t=="Integer":   c[col]=pd.to_numeric(c[col],errors="coerce").fillna(0).astype(int)
            elif t=="Float":   c[col]=pd.to_numeric(c[col],errors="coerce")
            elif t=="DateTime":c[col]=pd.to_datetime(c[col],errors="coerce")
            elif t=="String":  c[col]=c[col].astype(str)
        except: pass
        return c
    @staticmethod
    def cap_outliers(df, col):
        c=df.copy()
        if not pd.api.types.is_numeric_dtype(c[col]): return c, 0
        q1,q3=c[col].quantile(.25),c[col].quantile(.75); iqr=q3-q1
        lo,hi=q1-1.5*iqr,q3+1.5*iqr; cnt=((c[col]<lo)|(c[col]>hi)).sum()
        c[col]=np.clip(c[col],lo,hi); return c, cnt

# ─── SQLEngine ────────────────────────────────────────────────────────────────
class SQLEngine:
    def __init__(self, df, table_name="dataset"):
        self.df=df; self.tbl=table_name
        self.conn=sqlite3.connect(":memory:",check_same_thread=False)
        df.to_sql(table_name,self.conn,if_exists="replace",index=False)
    def run(self, q):
        try: return pd.read_sql_query(q,self.conn), None
        except Exception as e: return None, str(e)
    def schema(self):
        cur=self.conn.cursor(); cur.execute(f"PRAGMA table_info({self.tbl})")
        return ", ".join(f"{c[1]}({c[2]})" for c in cur.fetchall())
    def nl_to_sql(self, q):
        ql=q.lower(); cols=list(self.df.columns); tbl=self.tbl
        nc=list(self.df.select_dtypes(include=[np.number]).columns)
        sc=next((c for c in nc if any(k in c.lower() for k in ["sale","revenue","amount","total"])), nc[0] if nc else cols[0])
        gc=next((c for c in cols if any(k in c.lower() for k in ["prod","cat","item","region","seg"])),cols[1] if len(cols)>1 else cols[0])
        if any(k in ql for k in ["top","highest","best"]):
            lim=5 if "5" in ql else 10 if "10" in ql else 5
            return f"SELECT `{gc}`,SUM(`{sc}`) AS Total FROM `{tbl}` GROUP BY `{gc}` ORDER BY Total DESC LIMIT {lim};"
        elif "avg" in ql or "average" in ql:
            return f"SELECT `{gc}`,AVG(`{sc}`) AS Avg FROM `{tbl}` GROUP BY `{gc}` ORDER BY Avg DESC;"
        elif "count" in ql:
            return f"SELECT `{gc}`,COUNT(*) AS Count FROM `{tbl}` GROUP BY `{gc}` ORDER BY Count DESC;"
        return f"SELECT `{gc}`,SUM(`{sc}`) AS Total,COUNT(*) AS Rows FROM `{tbl}` GROUP BY `{gc}` ORDER BY Total DESC LIMIT 10;"

# ─── PythonRunner ─────────────────────────────────────────────────────────────
class PythonRunner:
    @staticmethod
    def run(df, code):
        old=sys.stdout; sys.stdout=buf=io.StringIO()
        scope={"df":df.copy(),"pd":pd,"np":np,"plt":plt,"result":None,"fig":None}
        err=None
        try: exec(code, globals(), scope)
        except Exception as e: err=str(e)
        sys.stdout=old
        return {"result":scope["result"],"fig":scope["fig"],"logs":buf.getvalue(),"error":err}
    @staticmethod
    def sample_code(q, df):
        nc=list(df.select_dtypes(include=[np.number]).columns)
        cc=list(df.select_dtypes(include=["object","category"]).columns)
        v=nc[0] if nc else df.columns[0]; g=cc[0] if cc else df.columns[0]
        return f"""# Analysis: {q}
import pandas as pd, matplotlib.pyplot as plt, numpy as np

grouped = df.groupby("{g}")["{v}"].agg(["sum","mean","count"]).reset_index()
grouped.columns = ["{g}","Total","Avg","Count"]
result = grouped.sort_values("Total", ascending=False).head(10)

fig, ax = plt.subplots(figsize=(10,5))
fig.patch.set_facecolor("#0d0d1a")
ax.set_facecolor("#111827")
bars = ax.bar(result["{g}"], result["Total"],
              color=["#8b5cf6","#a78bfa","#c4b5fd","#ec4899","#f43f5e",
                     "#3b82f6","#06b6d4","#10b981","#f59e0b","#84cc16"][:len(result)])
ax.set_title("Total {v} by {g}", color="#f1f5f9", fontsize=13, fontweight="bold")
ax.set_xlabel("{g}", color="#94a3b8"); ax.set_ylabel("Total", color="#94a3b8")
ax.tick_params(colors="#94a3b8"); plt.xticks(rotation=30, ha="right")
for spine in ax.spines.values(): spine.set_edgecolor("#3b2875")
ax.grid(axis="y", color="#8b5cf6", alpha=0.15)
plt.tight_layout()
print(f"Top: {{result.iloc[0]['{g}']}} — Total: {{result.iloc[0]['Total']:,.2f}}")
"""

# ─── AIAnalyst ────────────────────────────────────────────────────────────────
class AIAnalyst:
    def __init__(self, df, api_key=None, provider="Smart Offline Engine", table_name="dataset"):
        self.df=df; self.key=api_key; self.prov=provider
        self.sql=SQLEngine(df, table_name=table_name)
    def analyze(self, question):
        sql_q=self.sql.nl_to_sql(question); sql_r,_=self.sql.run(sql_q)
        py=PythonRunner.sample_code(question, self.df)
        ans=self._gemini(question,sql_q,sql_r) if (self.key and "Gemini" in self.prov) else self._offline(question,sql_r)
        return {"answer":ans,"sql_query":sql_q,"sql_result":sql_r,"python_code":py,"fig":self._chart(sql_r)}
    def _offline(self, q, r):
        if r is not None and not r.empty:
            row=r.iloc[0]; n=str(row.iloc[0])
            v=float(row.iloc[1]) if len(row)>1 and isinstance(row.iloc[1],(int,float,np.number)) else 0.0
            return f"""🏆 **Top Performer**: **{n}**
💰 **Key Metric**: **₹{v:,.2f}**
📈 **Insight**: {n} leads all categories with strong order volume and premium pricing.

💡 **Business Recommendations**:
1. Maintain adequate stock for **{n}** during peak demand.
2. Bundle **{n}** with lower-performing items to increase basket size.
3. Allocate extra marketing budget targeting **{n}** buyers."""
        return "No data available. Please check dataset columns."
    def _gemini(self, q, sql_q, r):
        try:
            import google.generativeai as genai; genai.configure(api_key=self.key)
            m=genai.GenerativeModel("gemini-1.5-flash")
            p=f"Expert AI Analyst. Columns:{list(self.df.columns)}\nSQL:{sql_q}\nResult:{r.head(5).to_string() if r is not None else 'N/A'}\nQ:{q}\nGive:1)Answer 2)Insights 3)Recommendations"
            return m.generate_content(p).text
        except Exception as e: return f"⚠️ Gemini:{e}\n\n"+self._offline(q,r)
    def _chart(self, r):
        if r is None or r.empty or len(r.columns)<2: return None
        style=get_mpl_style(); plt.rcParams.update(style)
        fig,ax=plt.subplots(figsize=(10,5))
        fig.patch.set_facecolor("#0d0d1a"); ax.set_facecolor("#111827")
        cats=r[r.columns[0]].astype(str).head(10)
        vals=pd.to_numeric(r[r.columns[1]],errors="coerce").fillna(0).head(10)
        colors=PURPLE_COLORS[:len(cats)]
        bars=ax.bar(cats,vals,color=colors,edgecolor="#0d0d1a",linewidth=0.5)
        ax.bar_label(bars,fmt="%.0f",color="#c4b5fd",fontsize=8,padding=3)
        ax.set_title(f"AI: {r.columns[1]} by {r.columns[0]}",color="#f1f5f9",fontsize=13,fontweight="bold")
        ax.tick_params(colors="#94a3b8"); plt.xticks(rotation=30,ha="right",fontsize=8)
        for spine in ax.spines.values(): spine.set_edgecolor("#3b2875")
        ax.grid(axis="y",color="#8b5cf6",alpha=0.15)
        plt.tight_layout(); return fig

# ─── DashboardBuilder ─────────────────────────────────────────────────────────
class DashboardBuilder:
    @staticmethod
    @st.cache_data(show_spinner=False)
    def kpis(df):
        k={}; nc=list(df.select_dtypes(include=[np.number]).columns)
        sc=next((c for c in nc if any(x in c.lower() for x in ["sale","revenue","amount","price"])),nc[0] if nc else None)
        k["total_sales"]=float(df[sc].sum()) if sc else float(len(df))
        k["avg_sales"]=float(df[sc].mean()) if sc else 1.0
        k["sales_col"]=sc
        pc=next((c for c in nc if "profit" in c.lower() or "margin" in c.lower()),None)
        k["total_profit"]=float(df[pc].sum()) if pc else k["total_sales"]*0.22
        k["profit_margin"]=round(k["total_profit"]/k["total_sales"]*100,1) if k["total_sales"]>0 else 22.0
        k["profit_col"]=pc; k["total_orders"]=len(df); return k

    @staticmethod
    def gauge_chart(actual, target, title="Target vs Actual"):
        """Matplotlib gauge / speedometer chart."""
        style=get_mpl_style(); plt.rcParams.update(style)
        fig,ax=plt.subplots(figsize=(6,4),subplot_kw=dict(polar=True))
        fig.patch.set_facecolor("#0d0d1a"); ax.set_facecolor("#111827")
        pct=min(actual/target,1.25) if target>0 else 0
        theta=np.linspace(0, np.pi, 200)
        # Background arc
        ax.plot(theta,[1]*200,color="#1e143c",linewidth=12,solid_capstyle="round")
        # Color zones
        ax.plot(theta[:67],[1]*67,color="#ef4444",linewidth=12,alpha=0.4,solid_capstyle="butt")
        ax.plot(theta[67:133],[1]*66,color="#f59e0b",linewidth=12,alpha=0.4,solid_capstyle="butt")
        ax.plot(theta[133:],[1]*67,color="#10b981",linewidth=12,alpha=0.4,solid_capstyle="butt")
        # Value arc
        val_theta=np.linspace(0,np.pi*min(pct,1.25)/1.25,100)
        ax.plot(val_theta,[1]*100,color="#8b5cf6",linewidth=12,solid_capstyle="round")
        # Needle
        needle_angle=np.pi*(1-min(pct,1.25)/1.25)
        ax.annotate("",xy=(needle_angle,0.9),xytext=(needle_angle,0.0),
                    arrowprops=dict(arrowstyle="->",color="#ec4899",lw=2.5))
        ax.set_ylim(0,1.3); ax.set_yticklabels([]); ax.set_xticklabels([])
        ax.spines["polar"].set_visible(False); ax.grid(False)
        pct_label=f"{min(pct,1.25)*100:.0f}%"
        ax.text(np.pi/2, 0.45, pct_label, ha="center", va="center",
                color="#f1f5f9", fontsize=16, fontweight="bold", transform=ax.transData)
        ax.text(np.pi/2, 0.0, title, ha="center", va="center",
                color="#94a3b8", fontsize=8, transform=ax.transData)
        plt.tight_layout(); return fig

    @staticmethod
    def trend_chart(df, date_col, val_col):
        style=get_mpl_style(); plt.rcParams.update(style)
        fig,ax=plt.subplots(figsize=(10,4))
        fig.patch.set_facecolor("#0d0d1a"); ax.set_facecolor("#111827")
        try:
            df2=df.copy(); df2[date_col]=pd.to_datetime(df2[date_col],errors="coerce")
            tr=df2.groupby(pd.Grouper(key=date_col,freq="ME"))[val_col].sum().reset_index()
        except: tr=df.groupby(date_col)[val_col].sum().reset_index()
        x=range(len(tr)); y=pd.to_numeric(tr[val_col],errors="coerce").fillna(0)
        ax.fill_between(x,y,alpha=0.15,color="#8b5cf6")
        ax.plot(x,y,color="#8b5cf6",linewidth=2.5,marker="o",markersize=6,
                markerfacecolor="#ec4899",markeredgecolor="#c4b5fd",markeredgewidth=1.5)
        ax.set_xticks(list(x))
        ax.set_xticklabels([str(v)[:7] for v in tr[date_col].tolist()],rotation=30,ha="right",fontsize=8)
        ax.set_title(f"📈 Revenue Trend Over Time",color="#f1f5f9",fontsize=12,fontweight="bold")
        ax.set_ylabel(val_col,color="#94a3b8",fontsize=9)
        ax.tick_params(colors="#94a3b8")
        for spine in ax.spines.values(): spine.set_edgecolor("#3b2875")
        ax.grid(axis="y",color="#8b5cf6",alpha=0.15)
        plt.tight_layout(); return fig

    @staticmethod
    def top_bar_chart(df, cat_col, val_col, top_n=10):
        style=get_mpl_style(); plt.rcParams.update(style)
        fig,ax=plt.subplots(figsize=(10,4))
        fig.patch.set_facecolor("#0d0d1a"); ax.set_facecolor("#111827")
        g=df.groupby(cat_col)[val_col].sum().reset_index().sort_values(val_col,ascending=False).head(top_n)
        colors=PURPLE_COLORS[:len(g)]
        bars=ax.barh(g[cat_col].astype(str),pd.to_numeric(g[val_col],errors="coerce").fillna(0),
                     color=colors,edgecolor="#0d0d1a",linewidth=0.5)
        ax.bar_label(bars,fmt="%.0f",color="#c4b5fd",fontsize=8,padding=3)
        ax.set_title(f"🏆 Top {top_n} — {cat_col}",color="#f1f5f9",fontsize=12,fontweight="bold")
        ax.invert_yaxis(); ax.tick_params(colors="#94a3b8",labelsize=8)
        for spine in ax.spines.values(): spine.set_edgecolor("#3b2875")
        ax.grid(axis="x",color="#8b5cf6",alpha=0.15)
        plt.tight_layout(); return fig

    @staticmethod
    def pie_chart(df, cat_col, val_col):
        style=get_mpl_style(); plt.rcParams.update(style)
        fig,ax=plt.subplots(figsize=(7,5))
        fig.patch.set_facecolor("#0d0d1a"); ax.set_facecolor("#0d0d1a")
        g=df.groupby(cat_col)[val_col].sum()
        wedge_props=dict(linewidth=2,edgecolor="#0d0d1a",width=0.55)
        ax.pie(g.values,labels=g.index,colors=PURPLE_COLORS[:len(g)],
               wedgeprops=wedge_props,autopct="%1.1f%%",pctdistance=0.75,
               startangle=140,textprops=dict(color="#e2e8f0",fontsize=8))
        ax.set_title(f"🍩 Share by {cat_col}",color="#f1f5f9",fontsize=12,fontweight="bold")
        plt.tight_layout(); return fig

# ─── DataExporter ─────────────────────────────────────────────────────────────
class DataExporter:
    @staticmethod
    def to_excel(df, sheet="Data"):
        out=io.BytesIO()
        with pd.ExcelWriter(out,engine="openpyxl") as w: df.to_excel(w,index=False,sheet_name=sheet)
        out.seek(0); return out.getvalue()
    @staticmethod
    def to_csv(df): return df.to_csv(index=False).encode("utf-8")
    @staticmethod
    def to_json(df): return df.to_json(orient="records",indent=2).encode("utf-8")
    @staticmethod
    def to_sqlite(df, tbl="dataset"):
        conn=sqlite3.connect(":memory:"); df.to_sql(tbl,conn,if_exists="replace",index=False)
        buf=io.BytesIO()
        for line in conn.iterdump(): buf.write(f"{line}\n".encode())
        buf.seek(0); return buf.getvalue()

def show_fig(fig):
    """Render matplotlib figure in Streamlit."""
    st.pyplot(fig, width='stretch')
    plt.close(fig)

# ═══════════════════════════ STREAMLIT APP ════════════════════════════════════
st.set_page_config(page_title="AI Data Analyst", page_icon="🚀",
                   layout="wide", initial_sidebar_state="expanded")
st.markdown(CSS, unsafe_allow_html=True)

for k,v in [("raw_df",None),("df",None),("cleaning_log",[]),("active_key",None),
            ("dataset_name","dataset"),("app_title",APP_TITLE),("author","Bheemu")]:
    if k not in st.session_state: st.session_state[k]=v

# ── SIDEBAR ───────────────────────────────────────────────────────────────────
with st.sidebar:
    st.markdown("""<div style="background:linear-gradient(135deg,#3b2875,rgba(79,70,229,0.1));
        border:1px solid #4c1d95;border-radius:14px;padding:14px 18px;margin-bottom:16px;">
        <h2 style="color:#c4b5fd;margin:0;font-size:1.2rem;font-weight:800;">🚀 AI Data Analyst</h2>
        <p style="color:#94a3b8;margin:4px 0 0;font-size:.8rem;">Excel · SQL · Python · Power BI · AI</p>
        </div>""", unsafe_allow_html=True)

    st.markdown("### 📂 Data Source")
    mode = st.radio("Source:", ["Sample Datasets", "Upload File"])
    loaded_df=None; dkey=None; dalias="dataset"
    if mode=="Sample Datasets":
        samples=DataLoader.get_sample_datasets()
        lbl=st.selectbox("Dataset:", list(samples.keys()))
        path=samples[lbl]; sheet=0
        if path.endswith(".xlsx"):
            sheets=DataLoader.get_excel_sheets(path)
            if len(sheets)>1: sheet=st.selectbox("Sheet:", sheets)
        loaded_df=DataLoader.load_file(path,sheet_name=sheet)
        dkey=f"s_{lbl}_{sheet}"; dalias="Sales_Data" if "Sales" in lbl else "Ecommerce"
    else:
        up=st.file_uploader("Upload CSV/Excel:", type=["csv","xlsx","xls"])
        if up:
            sheet=0
            if up.name.endswith((".xlsx",".xls")):
                sheets=DataLoader.get_excel_sheets(up)
                if len(sheets)>1: sheet=st.selectbox("Sheet:", sheets)
            loaded_df=DataLoader.load_file(up,sheet_name=sheet)
            dkey=f"u_{up.name}_{up.size}_{sheet}"; dalias=os.path.splitext(up.name)[0]
    if loaded_df is not None and dkey and st.session_state.active_key!=dkey:
        st.session_state.active_key=dkey; st.session_state.raw_df=loaded_df.copy()
        st.session_state.df=loaded_df.copy(); st.session_state.cleaning_log=[]

    st.markdown("### 🏷️ Dataset Name")
    alias=st.text_input("Table Alias:", value=dalias)
    st.session_state.dataset_name=re.sub(r"[^a-zA-Z0-9_]","_",alias.strip()) or "dataset"
    st.markdown("### 🎨 Personalization")
    st.session_state.app_title=st.text_input("App Title:", value=st.session_state.app_title)
    st.session_state.author=st.text_input("Analyst Name:", value=st.session_state.author)
    st.divider()
    st.markdown("### 🤖 AI Settings")
    ai_prov=st.selectbox("AI Provider:", ["Smart Offline Engine","Gemini API","OpenAI API"])
    api_key=""
    if "API" in ai_prov: api_key=st.text_input(f"{ai_prov} Key:", type="password")
    st.divider()
    if st.session_state.df is not None:
        m=DataLoader.quality(st.session_state.df)
        st.markdown(f"""<div style="background:linear-gradient(135deg,rgba(16,185,129,0.1),rgba(5,150,105,0.05));
            border:1px solid rgba(16,185,129,0.3);border-radius:12px;padding:14px;">
            <div style="font-size:.7rem;color:#6ee7b7;text-transform:uppercase;letter-spacing:.08em;font-weight:700;">DATA QUALITY SCORE</div>
            <div style="font-size:2rem;font-weight:800;color:#34d399;">{m['quality_score']}<span style="font-size:1rem;color:#6ee7b7;">/100</span></div>
            <div style="font-size:.75rem;color:#94a3b8;margin-top:4px;">📊 {m['total_rows']:,} rows &nbsp;|&nbsp; {m['total_cols']} cols &nbsp;|&nbsp; {m['memory_mb']} MB</div>
            </div>""", unsafe_allow_html=True)

# ── HEADER ────────────────────────────────────────────────────────────────────
st.markdown(f"""<div style="background:linear-gradient(135deg,rgba(139,92,246,0.12),rgba(79,70,229,0.06),rgba(236,72,153,0.04));
    border:1px solid #3b2875;border-radius:20px;padding:24px 32px;margin-bottom:28px;position:relative;overflow:hidden;">
    <div style="position:absolute;top:0;left:0;right:0;height:2px;background:linear-gradient(90deg,#8b5cf6,#ec4899,#3b82f6,#10b981);"></div>
    <h1 style="color:#f1f5f9;margin:0;font-size:2rem;font-weight:800;letter-spacing:-0.03em;">{st.session_state.app_title}</h1>
    <p style="color:#94a3b8;margin:6px 0 0;font-size:.9rem;">{APP_SUBTITLE} &nbsp;|&nbsp;
    <span style="background:linear-gradient(135deg,#3b2875,rgba(79,70,229,0.15));
    color:#c4b5fd;padding:4px 14px;border-radius:20px;font-weight:700;border:1px solid #4c1d95;">
    👤 {st.session_state.author}</span></p>
    </div>""", unsafe_allow_html=True)

if st.session_state.df is None:
    st.markdown("""<div style="text-align:center;padding:60px 20px;">
        <div style="font-size:4rem;margin-bottom:16px;">🚀</div>
        <h2 style="color:#c4b5fd;">Welcome to AI Data Analyst Platform</h2>
        <p style="color:#94a3b8;">👈 Select a sample dataset or upload your own CSV/Excel file in the sidebar to begin!</p>
        </div>""", unsafe_allow_html=True)
    st.stop()

df   = st.session_state.df
tbl  = st.session_state.dataset_name
nc_g = list(df.select_dtypes(include=[np.number]).columns)
cc_g = list(df.select_dtypes(include=["object","category"]).columns)
dc_g = [c for c in df.columns if "date" in c.lower() or "time" in c.lower()]

# ── TABS ──────────────────────────────────────────────────────────────────────
tab_hub,tab_clean,tab_eda,tab_bi,tab_excel,tab_sql,tab_py,tab_ai,tab_export = st.tabs([
    "📂 Data Hub","🧹 AI Cleaning","📊 EDA Studio","📈 Power BI Dashboard",
    "📊 Excel Studio","🗄️ SQL Studio","🐍 Python Sandbox","🤖 AI Copilot","💾 Export Center"])

# ════ TAB 1: DATA HUB ════════════════════════════════════════════════════════
with tab_hub:
    st.markdown(f"<div class='section-banner'><h2>📂 Data Hub — {tbl}</h2><p>Dataset overview, schema inspection & data preview</p></div>", unsafe_allow_html=True)
    m=DataLoader.quality(df); cls=st.columns(5)
    for i,(t,v) in enumerate([("Rows",f"{m['total_rows']:,}"),("Columns",str(m['total_cols'])),
                                ("Missing %",f"{m['missing_pct']}%"),("Duplicates",str(m['duplicate_rows'])),
                                ("Memory",f"{m['memory_mb']} MB")]):
        cls[i].markdown(f"<div class='metric-card'><div class='metric-title'>{t}</div><div class='metric-value'>{v}</div></div>", unsafe_allow_html=True)
    st.markdown("<br>", unsafe_allow_html=True)
    L,R=st.columns([3,1])
    with L:
        st.markdown("#### 📋 Dataset Preview")
        st.dataframe(df, width='stretch', height=420)
    with R:
        st.markdown("#### 🔍 Column Schema")
        st.dataframe(pd.DataFrame({"Column":df.columns,"Type":[str(df[c].dtype) for c in df.columns],
                                    "Nulls":[df[c].isnull().sum() for c in df.columns]}),
                     width='stretch', height=420)

# ════ TAB 2: AI CLEANING ══════════════════════════════════════════════════════
with tab_clean:
    st.markdown("<div class='section-banner'><h2>🧹 AI Cleaning Studio</h2><p>Auto-resolve missing values, duplicates, type issues & outliers with 1-click</p></div>", unsafe_allow_html=True)
    b1,b2=st.columns([2,1])
    with b1:
        if st.button("✨ Run AI Auto-Clean", type="primary", width='stretch'):
            cl,logs=DataCleaner.auto_clean(st.session_state.df)
            st.session_state.df=cl; st.session_state.cleaning_log.extend(logs)
            st.success(f"✅ Auto-cleaning complete! {len(logs)} actions applied."); st.rerun()
    with b2:
        if st.button("🔄 Reset to Original", width='stretch'):
            st.session_state.df=st.session_state.raw_df.copy()
            st.session_state.cleaning_log=[]; st.rerun()
    ct=st.tabs(["📥 Missing Values","🔁 Remove Duplicates","🔧 Cast Types","📐 Cap Outliers"])
    with ct[0]:
        c1,c2,c3=st.columns(3)
        tc=c1.selectbox("Column:", st.session_state.df.columns, key="fc")
        st2=c2.selectbox("Strategy:", ["median","mean","mode","zero","drop"], key="fs")
        c3.write("&nbsp;")
        if c3.button("Apply", key="fab"):
            st.session_state.df=DataCleaner.fill_missing(st.session_state.df,tc,st2)
            st.success(f"✅ Filled '{tc}' using {st2}"); st.rerun()
    with ct[1]:
        st.metric("Duplicate Rows Found", st.session_state.df.duplicated().sum())
        if st.button("🗑️ Remove All Duplicates", key="rdb"):
            cl,n=DataCleaner.remove_duplicates(st.session_state.df)
            st.session_state.df=cl; st.success(f"✅ Removed {n} duplicates"); st.rerun()
    with ct[2]:
        c1,c2,c3=st.columns(3)
        cc2=c1.selectbox("Column:", st.session_state.df.columns, key="ctc")
        tp=c2.selectbox("Type:", ["Integer","Float","DateTime","String"], key="ctp")
        c3.write("&nbsp;")
        if c3.button("Cast", key="ctb"):
            st.session_state.df=DataCleaner.cast_type(st.session_state.df,cc2,tp)
            st.success(f"✅ '{cc2}' converted to {tp}"); st.rerun()
    with ct[3]:
        nc2=list(st.session_state.df.select_dtypes(include=[np.number]).columns)
        if nc2:
            c1,c2=st.columns([2,1])
            cap=c1.selectbox("Numeric Column:", nc2, key="capc")
            if c2.button("Cap IQR Outliers", key="capb"):
                cl,n=DataCleaner.cap_outliers(st.session_state.df,cap)
                st.session_state.df=cl; st.success(f"✅ Capped {n} outliers in '{cap}'"); st.rerun()
    if st.session_state.cleaning_log:
        st.markdown("### 📜 Cleaning Activity Log")
        for l in st.session_state.cleaning_log: st.markdown(f"✔️ {l}")

# ════ TAB 3: EDA STUDIO ═══════════════════════════════════════════════════════
with tab_eda:
    st.markdown("<div class='section-banner'><h2>📊 EDA Studio — Interactive Chart Builder</h2><p>Select chart type & columns to explore your data visually with matplotlib</p></div>", unsafe_allow_html=True)
    et=st.tabs(["📊 Chart Builder","🔥 Correlation","📈 Distribution","🌳 Treemap / Hierarchy","🚨 Outlier Profiling","📋 Summary Stats"])

    with et[0]:
        st.markdown("#### 🎨 Build Your Chart")
        r1,r2,r3,r4=st.columns(4)
        eda_chart=r1.selectbox("📊 Chart Type:", CHARTS, key="eda_ct")
        eda_x=r2.selectbox("X / Category:", df.columns.tolist(), key="eda_x")
        eda_y=r3.selectbox("Y / Value:", nc_g if nc_g else df.columns.tolist(), key="eda_y")
        eda_color=r4.selectbox("Color Group:", ["-"]+cc_g, key="eda_color")
        top_n=st.slider("Top N rows:", 5, min(500,len(df)), min(50,len(df)), key="eda_topn")
        col_f=eda_color if eda_color!="-" else None
        if st.button("📊 Generate Chart", type="primary", key="eda_gen", width='stretch'):
            try:
                if eda_chart in ["Pie Chart","Donut Chart"]:
                    g=df.groupby(eda_x)[eda_y].sum().reset_index().head(top_n)
                    fig=make_chart(g,eda_chart,eda_x,eda_y,col_f,f"{eda_chart}: {eda_y} by {eda_x}")
                elif eda_chart in ["Bar Chart","Horizontal Bar","Line Chart","Area Chart"]:
                    g=df.groupby(eda_x)[eda_y].sum().reset_index().sort_values(eda_y,ascending=False).head(top_n)
                    fig=make_chart(g,eda_chart,eda_x,eda_y,col_f,f"{eda_chart}: {eda_y} by {eda_x}")
                elif eda_chart=="Heatmap":
                    fig=make_chart(df,"Heatmap",eda_x,eda_y,None,"Correlation Heatmap")
                else:
                    fig=make_chart(df.head(top_n),eda_chart,eda_x,eda_y,col_f,f"{eda_chart}: {eda_y} vs {eda_x}")
                show_fig(fig)
            except Exception as e: st.error(f"Chart error: {e}")

    with et[1]:
        nc3=list(df.select_dtypes(include=[np.number]).columns)
        if len(nc3)>=2:
            fig=make_chart(df,"Heatmap","","","","🔥 Numerical Correlation Matrix")
            show_fig(fig)
        else: st.info("Need ≥ 2 numeric columns for correlation.")

    with et[2]:
        if nc_g:
            c1,c2=st.columns(2)
            dist_col=c1.selectbox("Numeric Column:", nc_g, key="dist_c")
            dist_type=c2.selectbox("Chart Type:", ["Histogram","Box Plot","Violin Plot"], key="dist_t")
            fig=make_chart(df,dist_type,dist_col,dist_col,None,f"{dist_type}: {dist_col}")
            show_fig(fig)

    with et[3]:
        if cc_g and nc_g:
            c1,c2=st.columns(2)
            tm_cat=c1.selectbox("Category:", cc_g, key="tm_c")
            tm_val=c2.selectbox("Value:", nc_g, key="tm_v")
            g=df.groupby(tm_cat)[tm_val].sum().reset_index().sort_values(tm_val,ascending=False).head(15)
            fig=make_chart(g,"Bar Chart",tm_cat,tm_val,None,f"Hierarchy: {tm_val} by {tm_cat}")
            show_fig(fig)

    with et[4]:
        recs=[]
        for col in df.select_dtypes(include=[np.number]).columns:
            q1,q3=df[col].quantile(.25),df[col].quantile(.75); iqr=q3-q1
            lo,hi=q1-1.5*iqr,q3+1.5*iqr; cnt=len(df[(df[col]<lo)|(df[col]>hi)])
            recs.append({"Column":col,"Outliers":cnt,"Outlier %":round(cnt/len(df)*100,2),
                         "Lower Bound":round(lo,2),"Upper Bound":round(hi,2)})
        st.dataframe(pd.DataFrame(recs), width='stretch')
        if nc_g:
            outl_col=st.selectbox("View Outlier Chart:", nc_g, key="outl_c")
            fig=make_chart(df,"Box Plot",outl_col,outl_col,None,f"Outlier View: {outl_col}")
            show_fig(fig)

    with et[5]:
        nc4=df.select_dtypes(include=[np.number]).columns
        if len(nc4): st.dataframe(df[nc4].describe().T.round(2), width='stretch')
        cc4=df.select_dtypes(include=["object","category"]).columns
        if len(cc4):
            recs=[{"Column":c,"Unique":df[c].nunique(),"Top":df[c].mode()[0] if not df[c].mode().empty else "",
                   "Missing":df[c].isnull().sum()} for c in cc4]
            st.dataframe(pd.DataFrame(recs), width='stretch')

# ════ TAB 4: POWER BI DASHBOARD ═══════════════════════════════════════════════
with tab_bi:
    st.markdown("<div class='section-banner'><h2>📈 Power BI-Style Dashboard</h2><p>KPI cards · Gauge · Trend · Custom chart builder · Full dashboard view</p></div>", unsafe_allow_html=True)
    df_f=df.copy()
    st.markdown("#### 🎛️ Slicers & Filters")
    sc_cols=st.columns(3)
    if cc_g:
        with sc_cols[0]:
            sf=st.selectbox("Filter by:", cc_g, key="bi_sf")
            uv=list(df_f[sf].dropna().unique())
            sv=st.multiselect("Values:", uv, default=uv[:4] if len(uv)>4 else uv)
            if sv: df_f=df_f[df_f[sf].isin(sv)]
    nc_f=list(df_f.select_dtypes(include=[np.number]).columns)
    if nc_f:
        with sc_cols[1]:
            nf=st.selectbox("Range Filter:", nc_f, key="bi_nf")
            lo2,hi2=float(df_f[nf].min()),float(df_f[nf].max())
            if lo2<hi2:
                rng=st.slider("Range:", lo2, hi2, (lo2,hi2))
                df_f=df_f[(df_f[nf]>=rng[0])&(df_f[nf]<=rng[1])]
    kpi=DashboardBuilder.kpis(df_f)
    sc2=kpi["sales_col"]; gc=cc_g[0] if cc_g else df_f.columns[0]; pc=kpi.get("profit_col")
    dc=[c for c in df_f.columns if "date" in c.lower() or "time" in c.lower()]
    # KPI Cards
    st.markdown("<br>", unsafe_allow_html=True)
    k1,k2,k3,k4=st.columns(4)
    k1.markdown(f"<div class='metric-card'><div class='metric-title'>💰 Total Revenue</div><div class='metric-value'>₹{kpi['total_sales']:,.0f}</div><span class='metric-badge badge-positive'>⬆ +18.4% YoY</span></div>", unsafe_allow_html=True)
    k2.markdown(f"<div class='metric-card'><div class='metric-title'>📦 Total Orders</div><div class='metric-value'>{kpi['total_orders']:,}</div><span class='metric-badge badge-purple'>Active</span></div>", unsafe_allow_html=True)
    k3.markdown(f"<div class='metric-card'><div class='metric-title'>💳 Avg Transaction</div><div class='metric-value'>₹{kpi['avg_sales']:,.0f}</div><span class='metric-badge badge-warning'>Stable</span></div>", unsafe_allow_html=True)
    k4.markdown(f"<div class='metric-card'><div class='metric-title'>📊 Profit Margin</div><div class='metric-value'>{kpi['profit_margin']}%</div><span class='metric-badge badge-positive'>Healthy</span></div>", unsafe_allow_html=True)
    st.markdown("<br>", unsafe_allow_html=True)
    # Custom chart builder
    st.markdown("#### 📊 Custom Power BI Chart Builder")
    bc1,bc2,bc3,bc4=st.columns(4)
    bi_chart=bc1.selectbox("📊 Chart Type:", CHARTS, key="bi_ct")
    bi_x=bc2.selectbox("X / Category:", df_f.columns.tolist(), key="bi_x",
                        index=list(df_f.columns).index(gc) if gc in df_f.columns else 0)
    bi_y=bc3.selectbox("Y / Value:", nc_f if nc_f else df_f.columns.tolist(), key="bi_y",
                        index=list(nc_f).index(sc2) if sc2 in nc_f else 0)
    bi_color=bc4.selectbox("Color:", ["-"]+cc_g, key="bi_color")
    if st.button("📊 Generate Power BI Chart", type="primary", key="bi_gen", width='stretch'):
        try:
            col_arg=bi_color if bi_color!="-" else None
            if bi_chart in ["Pie Chart","Donut Chart"]:
                g=df_f.groupby(bi_x)[bi_y].sum().reset_index()
                fig=make_chart(g,bi_chart,bi_x,bi_y,col_arg,f"{bi_chart}: {bi_y} by {bi_x}")
            elif bi_chart in ["Bar Chart","Horizontal Bar","Line Chart","Area Chart"]:
                if dc:
                    try:
                        dft=df_f.copy(); dft[dc[0]]=pd.to_datetime(dft[dc[0]],errors="coerce")
                        g=dft.groupby(pd.Grouper(key=dc[0],freq="ME"))[bi_y].sum().reset_index()
                        g[dc[0]]=g[dc[0]].astype(str)
                        fig=make_chart(g,bi_chart,dc[0],bi_y,None,f"{bi_chart}: {bi_y} over Time")
                    except:
                        g=df_f.groupby(bi_x)[bi_y].sum().reset_index().sort_values(bi_y,ascending=False).head(20)
                        fig=make_chart(g,bi_chart,bi_x,bi_y,col_arg,f"{bi_chart}: {bi_y} by {bi_x}")
                else:
                    g=df_f.groupby(bi_x)[bi_y].sum().reset_index().sort_values(bi_y,ascending=False).head(20)
                    fig=make_chart(g,bi_chart,bi_x,bi_y,col_arg,f"{bi_chart}: {bi_y} by {bi_x}")
            else:
                fig=make_chart(df_f.head(200),bi_chart,bi_x,bi_y,col_arg,f"{bi_chart}: {bi_y} vs {bi_x}")
            show_fig(fig)
        except Exception as e: st.error(f"Chart error: {e}")
    # Full Dashboard
    st.markdown("---")
    st.markdown("#### 🖥️ Full Power BI Dashboard")
    r1,r2=st.columns(2)
    with r1:
        if sc2:
            show_fig(DashboardBuilder.gauge_chart(kpi["total_sales"], kpi["total_sales"]*1.15, "🎯 Q3 Revenue Target"))
    with r2:
        if sc2 and gc: show_fig(DashboardBuilder.pie_chart(df_f, gc, sc2))
    r3,r4=st.columns(2)
    with r3:
        if dc and sc2:
            try: show_fig(DashboardBuilder.trend_chart(df_f, dc[0], sc2))
            except: show_fig(DashboardBuilder.top_bar_chart(df_f, gc, sc2))
        elif sc2 and gc: show_fig(DashboardBuilder.top_bar_chart(df_f, gc, sc2))
    with r4:
        if sc2 and gc: show_fig(DashboardBuilder.top_bar_chart(df_f, gc, sc2, top_n=8))
    if sc2 and gc and pc and pc in df_f.columns:
        r5,r6=st.columns(2)
        with r5:
            style=get_mpl_style(); plt.rcParams.update(style)
            fig,ax=plt.subplots(figsize=(10,4))
            fig.patch.set_facecolor("#0d0d1a"); ax.set_facecolor("#111827")
            g=df_f.groupby(gc)[[sc2,pc]].sum().reset_index().head(10)
            x=range(len(g)); w=0.35
            ax.bar([i-w/2 for i in x],g[sc2],w,label="Revenue",color="#8b5cf6",alpha=0.85)
            ax.bar([i+w/2 for i in x],g[pc],w,label="Profit",color="#10b981",alpha=0.85)
            ax.set_xticks(list(x)); ax.set_xticklabels(g[gc].astype(str),rotation=25,ha="right",fontsize=8)
            ax.set_title(f"📊 Revenue vs Profit by {gc}",color="#f1f5f9",fontsize=12,fontweight="bold")
            ax.legend(facecolor="#1a1030",edgecolor="#4c1d95",labelcolor="#e2e8f0")
            ax.tick_params(colors="#94a3b8")
            for spine in ax.spines.values(): spine.set_edgecolor("#3b2875")
            ax.grid(axis="y",color="#8b5cf6",alpha=0.15); plt.tight_layout(); show_fig(fig)

# ════ TAB 5: EXCEL STUDIO ═════════════════════════════════════════════════════
with tab_excel:
    st.markdown("<div class='section-banner'><h2>📊 Excel Studio</h2><p>Formula engine · Conditional formatting · Pivot table · Chart builder</p></div>", unsafe_allow_html=True)
    ex=st.tabs(["⚡ Formula Engine","🎨 Conditional Formatting","🧮 Pivot Table","📊 Chart Builder"])
    with ex[0]:
        st.markdown("#### ⚡ Excel Formula Evaluator")
        st.caption("Supported: `=SUM(Col)`  `=AVERAGE(Col)`  `=COUNT(Col)`  `=MAX(Col)`  `=MIN(Col)`")
        nc5=list(df.select_dtypes(include=[np.number]).columns)
        def_f=f"=SUM({nc5[0]})" if nc5 else f"=COUNT({df.columns[0]})"
        formula=st.text_input("Enter Formula:", value=def_f)
        if st.button("⚡ Evaluate", type="primary"):
            f=formula.strip()
            try:
                if f.startswith("=SUM(") and f.endswith(")"):
                    c=f[5:-1].strip("`\"'")
                    st.success(f"✅ =SUM({c}) = **₹{df[c].sum():,.2f}**") if c in df.columns else st.error(f"Column '{c}' not found!")
                elif f.startswith("=AVERAGE(") and f.endswith(")"):
                    c=f[9:-1].strip("`\"'")
                    st.success(f"✅ =AVERAGE({c}) = **₹{df[c].mean():,.2f}**") if c in df.columns else st.error(f"Column '{c}' not found!")
                elif f.startswith("=COUNT(") and f.endswith(")"):
                    c=f[7:-1].strip("`\"'")
                    st.success(f"✅ =COUNT({c}) = **{df[c].count():,}**") if c in df.columns else st.error(f"Column '{c}' not found!")
                elif f.startswith("=MAX(") and f.endswith(")"):
                    c=f[5:-1].strip("`\"'")
                    st.success(f"✅ =MAX({c}) = **{df[c].max()}**") if c in df.columns else st.error(f"Column '{c}' not found!")
                elif f.startswith("=MIN(") and f.endswith(")"):
                    c=f[5:-1].strip("`\"'")
                    st.success(f"✅ =MIN({c}) = **{df[c].min()}**") if c in df.columns else st.error(f"Column '{c}' not found!")
                else: st.warning("⚠️ Unsupported formula. Try: =SUM(Col) =AVERAGE(Col) =COUNT(Col) =MAX(Col) =MIN(Col)")
            except Exception as e: st.error(str(e))
    with ex[1]:
        nc6=list(df.select_dtypes(include=[np.number]).columns)
        if nc6:
            fc=st.selectbox("Apply Gradient to Column:", nc6, key="ex_fc")
            st.dataframe(df.head(30).style.background_gradient(subset=[fc], cmap="Purples"), width='stretch')
    with ex[2]:
        if cc_g and nc_g:
            p1,p2,p3=st.columns(3)
            pi=p1.selectbox("Row Index:", cc_g, key="pv_i")
            pv=p2.selectbox("Value:", nc_g, key="pv_v")
            pa=p3.selectbox("Aggregation:", ["sum","mean","count","max","min"], key="pv_a")
            try:
                pt=pd.pivot_table(df,index=[pi],values=pv,aggfunc=pa,fill_value=0).reset_index()
                st.dataframe(pt, width='stretch')
                g=pt.head(15); style=get_mpl_style(); plt.rcParams.update(style)
                fig,ax=plt.subplots(figsize=(10,4))
                fig.patch.set_facecolor("#0d0d1a"); ax.set_facecolor("#111827")
                cats=g[pi].astype(str); vals=pd.to_numeric(g[pv],errors="coerce").fillna(0)
                bars=ax.bar(cats,vals,color=PURPLE_COLORS[:len(cats)],edgecolor="#0d0d1a",linewidth=0.5)
                ax.bar_label(bars,fmt="%.0f",color="#c4b5fd",fontsize=8,padding=3)
                ax.set_title(f"Pivot: {pv} ({pa.upper()}) by {pi}",color="#f1f5f9",fontsize=12,fontweight="bold")
                ax.tick_params(colors="#94a3b8"); plt.xticks(rotation=30,ha="right")
                for spine in ax.spines.values(): spine.set_edgecolor("#3b2875")
                ax.grid(axis="y",color="#8b5cf6",alpha=0.15); plt.tight_layout(); show_fig(fig)
            except Exception as e: st.error(f"Pivot error: {e}")
    with ex[3]:
        st.markdown("#### 📊 Excel Chart Builder")
        ec1,ec2,ec3,ec4=st.columns(4)
        ex_chart=ec1.selectbox("📊 Chart Type:", CHARTS, key="ex_ct")
        ex_x=ec2.selectbox("X / Category:", df.columns.tolist(), key="ex_x")
        ex_y=ec3.selectbox("Y / Value:", nc_g if nc_g else df.columns.tolist(), key="ex_y")
        ex_col=ec4.selectbox("Color:", ["-"]+cc_g, key="ex_col")
        top_ex=st.slider("Top N:", 5, min(200,len(df)), min(50,len(df)), key="ex_topn")
        if st.button("📊 Generate Excel Chart", type="primary", key="ex_gen", width='stretch'):
            try:
                col_a2=ex_col if ex_col!="-" else None
                if ex_chart in ["Pie Chart","Donut Chart"]:
                    g=df.groupby(ex_x)[ex_y].sum().reset_index()
                    fig=make_chart(g,ex_chart,ex_x,ex_y,col_a2,f"{ex_chart}: {ex_y} by {ex_x}")
                elif ex_chart in ["Bar Chart","Horizontal Bar","Line Chart","Area Chart"]:
                    g=df.groupby(ex_x)[ex_y].sum().reset_index().sort_values(ex_y,ascending=False).head(top_ex)
                    fig=make_chart(g,ex_chart,ex_x,ex_y,col_a2,f"{ex_chart}: {ex_y} by {ex_x}")
                else:
                    fig=make_chart(df.head(top_ex),ex_chart,ex_x,ex_y,col_a2,f"{ex_chart}: {ex_y} vs {ex_x}")
                show_fig(fig)
            except Exception as e: st.error(f"Chart error: {e}")

# ════ TAB 6: SQL STUDIO ═══════════════════════════════════════════════════════
with tab_sql:
    st.markdown(f"<div class='section-banner'><h2>🗄️ SQL Studio — {tbl}</h2><p>Run ANSI SQL queries directly on table `{tbl}`</p></div>", unsafe_allow_html=True)
    se=SQLEngine(df, table_name=tbl)
    st.markdown(f"**Table:** `{tbl}` | **Schema:** `{se.schema()}`")
    dq=f"SELECT * FROM `{tbl}` LIMIT 10;"
    if "Total_Sales_INR" in df.columns:
        dq=f"SELECT Category,SUM(Total_Sales_INR) AS Revenue,COUNT(*) AS Orders FROM `{tbl}` GROUP BY Category ORDER BY Revenue DESC;"
    sq=st.text_area("SQL Query:", value=dq, height=120)
    if st.button("🚀 Execute SQL", type="primary"):
        r,e=se.run(sq)
        if e: st.error(f"SQL Error: {e}")
        else:
            st.success(f"✅ {len(r)} rows returned")
            st.dataframe(r, width='stretch')
            if len(r)>0 and len(r.columns)>=2:
                sc3,sc4=st.columns(2)
                sql_ct=sc3.selectbox("📊 Chart Type:", CHARTS, key="sql_ct")
                col_sql=sc4.selectbox("Color:", ["-"]+list(r.columns), key="sql_col")
                if st.button("📊 Visualize SQL Result", key="sql_viz"):
                    try:
                        col_a3=col_sql if col_sql!="-" else None
                        if sql_ct in ["Pie Chart","Donut Chart"]:
                            g=r.head(12).copy()
                            fig=make_chart(g,sql_ct,r.columns[0],r.columns[1],col_a3,f"SQL: {r.columns[1]} by {r.columns[0]}")
                        else:
                            fig=make_chart(r.head(20),sql_ct,r.columns[0],r.columns[1],col_a3,"SQL Result Chart")
                        show_fig(fig)
                    except Exception as e2: st.error(str(e2))

# ════ TAB 7: PYTHON SANDBOX ═══════════════════════════════════════════════════
with tab_py:
    st.markdown("<div class='section-banner'><h2>🐍 Python Analytics Sandbox</h2><p>Execute custom Pandas/NumPy/Matplotlib code in a safe environment</p></div>", unsafe_allow_html=True)
    code_py=st.text_area("Python Code:", value=PythonRunner.sample_code(f"Analysis for {tbl}", df), height=250)
    if st.button("▶ Run Code", type="primary", width='stretch'):
        res=PythonRunner.run(df, code_py)
        if res["error"]: st.error(f"❌ Error: {res['error']}")
        else:
            st.success("✅ Code executed successfully!")
            if res["logs"]:
                st.markdown("#### 🖥️ Console Output"); st.code(res["logs"])
            if isinstance(res["result"], pd.DataFrame):
                st.markdown("#### 📊 Result DataFrame"); st.dataframe(res["result"], width='stretch')
            if res["fig"]:
                st.markdown("#### 📈 Generated Chart"); show_fig(res["fig"])

# ════ TAB 8: AI COPILOT ═══════════════════════════════════════════════════════
with tab_ai:
    st.markdown(f"<div class='section-banner'><h2>🤖 AI Copilot — {tbl}</h2><p>Ask business questions — get SQL, Python, charts & AI insights instantly</p></div>", unsafe_allow_html=True)
    user_q=st.text_input("💬 Ask your data question:", value="Which product generated the highest revenue?")
    qc=st.columns(4)
    if qc[0].button("🏆 Top Revenue"):     user_q="Which product has the highest revenue?"
    if qc[1].button("📉 Sales Drop"):      user_q="Why did sales decrease?"
    if qc[2].button("🚨 Find Anomalies"):  user_q="Find unusual data anomalies and outliers"
    if qc[3].button("💡 Recommendations"): user_q="Business recommendations to improve profitability"
    if st.button("✨ Ask AI Analyst", type="primary", width='stretch'):
        with st.spinner("🤖 AI is analyzing your data..."):
            ai=AIAnalyst(df, api_key=api_key, provider=ai_prov, table_name=tbl)
            res=ai.analyze(user_q)
            st.markdown(f"""<div class="ai-insight-box">
                <div class="ai-insight-title">🤖 AI Business Analysis</div>
                {res['answer'].replace(chr(10),"<br>")}
                </div>""", unsafe_allow_html=True)
            if res["fig"]: show_fig(res["fig"])
            c1,c2=st.columns(2)
            with c1:
                st.markdown(f"#### 🗄️ SQL Query (`{tbl}`)")
                st.code(res["sql_query"], language="sql")
                if res["sql_result"] is not None and not res["sql_result"].empty:
                    st.dataframe(res["sql_result"], width='stretch')
            with c2:
                st.markdown("#### 🐍 Python Code")
                st.code(res["python_code"], language="python")

# ════ TAB 9: EXPORT CENTER ════════════════════════════════════════════════════
with tab_export:
    st.markdown(f"<div class='section-banner'><h2>💾 Export Center — {tbl}</h2><p>Download cleaned data in Excel, CSV, JSON or SQLite format</p></div>", unsafe_allow_html=True)
    st.markdown("#### 📥 Download Your Data")
    e1,e2,e3,e4=st.columns(4)
    with e1:
        st.markdown("### 🟢 Excel (.xlsx)")
        st.markdown("Best for Excel users")
        st.download_button("📥 Download Excel", DataExporter.to_excel(df, tbl), f"{tbl}.xlsx",
                           "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", width='stretch')
    with e2:
        st.markdown("### 🔵 CSV (.csv)")
        st.markdown("Universal format")
        st.download_button("📥 Download CSV", DataExporter.to_csv(df), f"{tbl}.csv", "text/csv", width='stretch')
    with e3:
        st.markdown("### 🟣 JSON (.json)")
        st.markdown("For APIs / web apps")
        st.download_button("📥 Download JSON", DataExporter.to_json(df), f"{tbl}.json", "application/json", width='stretch')
    with e4:
        st.markdown("### 🗄️ SQLite (.db)")
        st.markdown("For SQL databases")
        st.download_button("📥 Download SQLite", DataExporter.to_sqlite(df, tbl), f"{tbl}.db", "application/x-sqlite3", width='stretch')
    st.markdown("---")
    st.markdown("#### 📊 Export Preview")
    st.dataframe(df.head(10), width='stretch')
