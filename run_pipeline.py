import json
import os
import joblib
import numpy as np
import pandas as pd
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.patches import Patch
import seaborn as sns
import sklearn
import nbformat
from nbclient import NotebookClient
from sklearn.model_selection import train_test_split
from sklearn.pipeline import make_pipeline
from sklearn.impute import SimpleImputer
from sklearn.preprocessing import StandardScaler
from sklearn.linear_model import LinearRegression
from sklearn.ensemble import RandomForestRegressor, GradientBoostingRegressor
from sklearn.metrics import (
    mean_absolute_error,
    mean_squared_error,
    mean_absolute_percentage_error,
    r2_score,
)

# =========================================================
# CONFIG & UNIFIED PALETTE
# =========================================================
RAW_FILE = "ai_benchmark_raw.csv"
SOURCE_URL = "https://benchlm.ai/#full-rankings"
TARGET_COL = "overallScore"
NAME_COL = "model"
GROUP_COL = "creator"
SOURCE_TYPE_COL = "sourceType"
COST_COL = "avg_price"
FEATURE_COLS = [
    "coding",
    "agentic",
    "reasoning",
    "knowledge",
    "math",
    "multimodalGrounded",
    "multilingual",
    "instructionFollowing",
    "inputPrice",
    "outputPrice",
]

CREATOR_COLORS = {
    "OpenAI": "#1E3A8A",
    "Anthropic": "#EA580C",
    "Google": "#2563EB",
    "Meta": "#7C3AED",
    "DeepSeek": "#0D9488",
}
FALLBACK_CREATOR_COLOR = "#64748B"

SOURCE_TYPE_COLORS = {
    "Proprietary": "#2563EB",
    "Open Weight": "#0D9488",
    "Pending": "#D97706",
}

PRICE_TICKS = [0, 0.5, 1, 2, 5, 10, 25, 50, 100]
PRICE_TICK_LABELS = ["$0", "$0.5", "$1", "$2", "$5", "$10", "$25", "$50", "$100"]

sns.set_theme(style="whitegrid")
plt.rcParams["axes.unicode_minus"] = False


def compute_pareto(df_in, x_col=COST_COL, y_col=TARGET_COL):
    sub = df_in.dropna(subset=[x_col, y_col]).sort_values(
        [x_col, y_col], ascending=[True, False]
    )
    rows = []
    best_y = -np.inf
    for _, row in sub.iterrows():
        if row[y_col] > best_y:
            rows.append(row)
            best_y = row[y_col]
    return pd.DataFrame(rows)


def plot_scatter_with_pareto(ax, scatter_df, pareto_df, title, annotate=True):
    for stype in ["Proprietary", "Open Weight", "Pending"]:
        sub = scatter_df[scatter_df[SOURCE_TYPE_COL] == stype]
        if len(sub):
            ax.scatter(
                sub[COST_COL],
                sub[TARGET_COL],
                color=SOURCE_TYPE_COLORS[stype],
                s=78,
                alpha=0.88,
                edgecolors="white",
                linewidths=0.6,
                label=stype,
                zorder=3,
            )

    if len(pareto_df):
        ax.plot(
            pareto_df[COST_COL],
            pareto_df[TARGET_COL],
            color="#EA580C",
            linestyle="--",
            linewidth=2.0,
            label="Pareto Frontier",
            zorder=2,
        )
        ax.scatter(
            pareto_df[COST_COL],
            pareto_df[TARGET_COL],
            facecolors="none",
            edgecolors="#EA580C",
            s=140,
            linewidths=1.4,
            zorder=4,
        )

    ax.set_xscale("symlog", linthresh=1.0)
    ax.set_xlim(-0.15, 165)
    ax.set_ylim(60.5, 99.5)
    ax.set_xticks(PRICE_TICKS)
    ax.set_xticklabels(PRICE_TICK_LABELS)
    ax.set_title(title, fontsize=13, fontweight="bold")
    ax.set_xlabel("Average Price (USD / 1M Tokens, symlog scale)")
    ax.set_ylabel(TARGET_COL)
    ax.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.92)

    if annotate:
        annotations = {
            "GPT-6.3 Astra": (0, 9, "center"),
            "Gemini 4 Neon": (-10, 8, "right"),
            "Gemini Helium": (-10, 5, "right"),
            "DeepSeek V4.1 Flash 1214": (0, 13, "center"),
            "Muse Ember 1.1": (0, -16, "center"),
            "GPT-5.5 Pro": (0, 10, "center"),
            "GPT-5.2 Pro": (-10, -15, "right"),
        }
        for model_name, (dx, dy, ha) in annotations.items():
            m = scatter_df[scatter_df[NAME_COL] == model_name]
            if len(m):
                x_val = float(m.iloc[0][COST_COL])
                y_val = float(m.iloc[0][TARGET_COL])
                ax.annotate(
                    model_name,
                    xy=(x_val, y_val),
                    xytext=(dx, dy),
                    textcoords="offset points",
                    fontsize=8.2,
                    fontweight="bold",
                    ha=ha,
                    color="#0F172A",
                    bbox=dict(
                        boxstyle="round,pad=0.2",
                        facecolor="white",
                        edgecolor="#CBD5E1",
                        alpha=0.88,
                    ),
                    arrowprops=dict(arrowstyle="-", color="#64748B", lw=0.7),
                    zorder=5,
                )


# =========================================================
# 1. Data Ingestion
# =========================================================
df_raw = pd.read_csv(RAW_FILE)
print(f"Raw shape: {df_raw.shape}")

# =========================================================
# 2. Data Preparation & Feature Engineering
# =========================================================
df = df_raw.copy()
df.columns = [str(c).replace("\n", " ").strip() for c in df.columns]

valid_features = [c for c in FEATURE_COLS if c in df.columns and c != TARGET_COL]
num_cols = [TARGET_COL] + valid_features

for col in num_cols:
    if df[col].dtype == "object":
        df[col] = (
            df[col]
            .astype(str)
            .str.replace(",", "", regex=False)
            .str.replace("$", "", regex=False)
            .str.replace("%", "", regex=False)
            .str.strip()
        )
    df[col] = pd.to_numeric(df[col], errors="coerce")

missing_df = pd.DataFrame(
    {
        "Missing Count": df[num_cols].isnull().sum(),
        "Missing (%)": (df[num_cols].isnull().sum() / len(df)) * 100,
    }
)
missing_df = missing_df[missing_df["Missing Count"] > 0].sort_values(
    by="Missing Count", ascending=False
)
print("\n=== Missing Values ===")
print(missing_df.round(2).to_string())

df = df.dropna(subset=[TARGET_COL])
df = df[df[TARGET_COL] > 0].drop_duplicates().reset_index(drop=True)

# Feature Engineering for Visualization (NOT used as training features)
if {"inputPrice", "outputPrice"}.issubset(df.columns):
    df["avg_price"] = (df["inputPrice"] + df["outputPrice"]) / 2.0
    df["value_index"] = np.where(
        df["avg_price"] > 0,
        df[TARGET_COL] / df["avg_price"],
        np.nan,
    )

if GROUP_COL in df.columns:
    df[GROUP_COL] = df[GROUP_COL].fillna("Unknown").astype(str)
if NAME_COL in df.columns:
    df[NAME_COL] = df[NAME_COL].fillna("Model").astype(str)

df.to_csv("ai_benchmark_prepared.csv", index=False, encoding="utf-8-sig")
print(f"\nSaved ai_benchmark_prepared.csv ({len(df)} rows, {df.shape[1]} cols)")

# =========================================================
# 3. Exploratory Data Analysis (EDA) & Required Graphs
# =========================================================
# 3.1 Bar Chart: Top 15 Models colored by Creator + value labels
top_df = df.sort_values(TARGET_COL, ascending=False).head(15).iloc[::-1]
bar_colors = [CREATOR_COLORS.get(c, FALLBACK_CREATOR_COLOR) for c in top_df[GROUP_COL]]

fig, ax = plt.subplots(figsize=(11, 6.6))
bars = ax.barh(top_df[NAME_COL], top_df[TARGET_COL], color=bar_colors, edgecolor="none")
ax.set_xlim(0, 104)
for bar, score in zip(bars, top_df[TARGET_COL]):
    ax.text(
        score + 0.8,
        bar.get_y() + bar.get_height() / 2,
        f"{score:.1f}",
        va="center",
        ha="left",
        fontsize=9,
        fontweight="bold",
        color="#0F172A",
    )
present_creators = [c for c in list(CREATOR_COLORS.keys()) if c in top_df[GROUP_COL].values]
legend_handles = [Patch(facecolor=CREATOR_COLORS[c], label=c) for c in present_creators]
if any(c not in CREATOR_COLORS for c in top_df[GROUP_COL].values):
    legend_handles.append(Patch(facecolor=FALLBACK_CREATOR_COLOR, label="Other"))
ax.legend(handles=legend_handles, title="Creator", loc="lower right", frameon=True, facecolor="white")
ax.set_title(f"Top 15 AI Models by {TARGET_COL}", fontsize=14, fontweight="bold")
ax.set_xlabel(TARGET_COL)
ax.set_ylabel("Model")
fig.tight_layout()
fig.savefig("chart_top15_models.png", dpi=180)
plt.close(fig)

# 3.2 Correlation Heatmap (diverging -1 to +1)
corr = df[num_cols].corr()
fig, ax = plt.subplots(figsize=(10.5, 8.2))
sns.heatmap(
    corr,
    annot=True,
    fmt=".2f",
    cmap="RdBu_r",
    center=0,
    vmin=-1,
    vmax=1,
    square=True,
    linewidths=0.4,
    linecolor="white",
    ax=ax,
)
ax.set_title("Correlation Heatmap (AI Benchmark Features)", fontsize=14, fontweight="bold")
plt.setp(ax.get_xticklabels(), rotation=35, ha="right")
plt.setp(ax.get_yticklabels(), rotation=0)
fig.tight_layout()
fig.savefig("chart_correlation_heatmap.png", dpi=180)
plt.close(fig)

# 3.3 Scatter Plot: Performance vs Average Price + Pareto Frontier
scatter_df = df.dropna(subset=[COST_COL, TARGET_COL]).copy()
pareto_df = compute_pareto(scatter_df, COST_COL, TARGET_COL)
fig, ax = plt.subplots(figsize=(11, 6.6))
plot_scatter_with_pareto(
    ax,
    scatter_df,
    pareto_df,
    f"{TARGET_COL} vs Average Price & Pareto Frontier",
    annotate=True,
)
fig.tight_layout()
fig.savefig("chart_scatter_value.png", dpi=180)
plt.close(fig)

# =========================================================
# 4. Model Training & Evaluation (Train 80% / Test 20%)
# =========================================================
X = df[valid_features]
y = df[TARGET_COL]

X_train, X_test, y_train, y_test, idx_train, idx_test = train_test_split(
    X, y, df.index, test_size=0.2, random_state=42
)

models = {
    "Linear Regression": make_pipeline(
        SimpleImputer(strategy="median"),
        StandardScaler(),
        LinearRegression(),
    ),
    "Random Forest Regressor": make_pipeline(
        SimpleImputer(strategy="median"),
        RandomForestRegressor(n_estimators=200, max_depth=8, random_state=42),
    ),
    "Gradient Boosting Regressor": make_pipeline(
        SimpleImputer(strategy="median"),
        GradientBoostingRegressor(
            n_estimators=200, max_depth=4, learning_rate=0.05, random_state=42
        ),
    ),
}

os.makedirs("saved_models", exist_ok=True)
results = []
predictions = {}
trained_models = {}

for name, model in models.items():
    model.fit(X_train, y_train)
    pred = model.predict(X_test)
    predictions[name] = pred

    mae = mean_absolute_error(y_test, pred)
    rmse = np.sqrt(mean_squared_error(y_test, pred))
    mape = mean_absolute_percentage_error(y_test, pred) * 100
    r2 = r2_score(y_test, pred)

    results.append(
        {
            "Model": name,
            "MAE": round(mae, 4),
            "RMSE": round(rmse, 4),
            "MAPE (%)": round(mape, 4),
            "R2 Score": round(r2, 4),
        }
    )

    filename = name.lower().replace(" ", "_") + ".pkl"
    joblib.dump(model, f"saved_models/{filename}")
    trained_models[name] = model
    print(f"Saved saved_models/{filename}")

results_df = pd.DataFrame(results).sort_values("RMSE").reset_index(drop=True)
results_df.to_csv("model_comparison.csv", index=False, encoding="utf-8-sig")
print("\n=== Model Performance Comparison ===")
print(results_df.to_string(index=False))

best_model_name = results_df.loc[0, "Model"]
best_model = trained_models[best_model_name]
best_pred = predictions[best_model_name]
joblib.dump(best_model, "saved_models/best_model.pkl")

feature_stats = {}
for c in valid_features:
    s = X_train[c].dropna()
    feature_stats[c] = {
        "min": float(s.min()),
        "max": float(s.max()),
        "median": float(s.median()),
    }

best_model_info = {
    "model_name": str(best_model_name),
    "target": TARGET_COL,
    "evaluation_metric": "RMSE",
    "rmse": float(results_df.loc[0, "RMSE"]),
    "mae": float(results_df.loc[0, "MAE"]),
    "mape": float(results_df.loc[0, "MAPE (%)"]),
    "r2_score": float(results_df.loc[0, "R2 Score"]),
    "feature_cols": valid_features,
    "feature_stats": feature_stats,
    "name_col": NAME_COL,
    "group_col": GROUP_COL,
    "cost_col": COST_COL,
}
joblib.dump(best_model_info, "saved_models/best_model_info.pkl")

eval_df = pd.DataFrame(
    {
        "model_label": df.loc[idx_test, NAME_COL].values,
        "actual": y_test.values,
        "predicted": best_pred,
    }
)
eval_df["error"] = np.abs(eval_df["actual"] - eval_df["predicted"])
eval_df = eval_df.sort_values("actual").reset_index(drop=True)
eval_df.to_csv("eval_predictions.csv", index=False, encoding="utf-8-sig")

print(
    f"\n=== Best Model: {best_model_name} | "
    f"RMSE: {best_model_info['rmse']} | "
    f"R2: {best_model_info['r2_score']*100:.2f}% ==="
)

# Actual vs Predicted (3 Models Comparison) with real model names
order = np.argsort(y_test.values)
x_idx = np.arange(len(y_test))
test_labels = df.loc[idx_test, NAME_COL].values[order]

fig, ax = plt.subplots(figsize=(12, 5.8))
ax.plot(x_idx, y_test.values[order], color="#0F172A", linewidth=2.4, marker="o", label="Actual")
palette = ["#2563EB", "#0D9488", "#EA580C"]
for (name, pred), c in zip(predictions.items(), palette):
    ax.plot(x_idx, pred[order], color=c, linestyle="--", linewidth=1.9, marker="x", alpha=0.9, label=name)
ax.set_xticks(x_idx)
ax.set_xticklabels(test_labels, rotation=28, ha="right", fontsize=9.5)
ax.set_title(f"Actual vs Predicted ({TARGET_COL}) - 3 Models Comparison", fontsize=14, fontweight="bold")
ax.set_xlabel("Test Model (Sorted by Actual Score)")
ax.set_ylabel(TARGET_COL)
ax.legend(loc="upper left", frameon=True, facecolor="white")
fig.tight_layout()
fig.savefig("chart_actual_vs_predicted.png", dpi=180)
plt.close(fig)

# =========================================================
# 5. Data Storytelling 1-Page Summary (2x2 High-Res)
# =========================================================
fig, axes = plt.subplots(2, 2, figsize=(18, 12))

# Panel 1: Top 10 Models with creator colors + value labels
top10 = df.sort_values(TARGET_COL, ascending=False).head(10).iloc[::-1]
t10_colors = [CREATOR_COLORS.get(c, FALLBACK_CREATOR_COLOR) for c in top10[GROUP_COL]]
bars10 = axes[0, 0].barh(top10[NAME_COL], top10[TARGET_COL], color=t10_colors)
axes[0, 0].set_xlim(0, 105)
for bar, score in zip(bars10, top10[TARGET_COL]):
    axes[0, 0].text(
        score + 0.8,
        bar.get_y() + bar.get_height() / 2,
        f"{score:.1f}",
        va="center",
        ha="left",
        fontsize=9,
        fontweight="bold",
        color="#0F172A",
    )
present10 = [c for c in list(CREATOR_COLORS.keys()) if c in top10[GROUP_COL].values]
axes[0, 0].legend(
    handles=[Patch(facecolor=CREATOR_COLORS[c], label=c) for c in present10],
    title="Creator",
    loc="lower right",
    frameon=True,
    facecolor="white",
    fontsize=8.5,
)
axes[0, 0].set_title(f"1) Top 10 Models ({TARGET_COL})", fontsize=13, fontweight="bold")
axes[0, 0].set_xlabel(TARGET_COL)

# Panel 2: Correlation Heatmap (-1 to +1)
sns.heatmap(
    corr,
    annot=True,
    fmt=".2f",
    cmap="RdBu_r",
    center=0,
    vmin=-1,
    vmax=1,
    square=True,
    annot_kws={"size": 8},
    linewidths=0.3,
    linecolor="white",
    ax=axes[0, 1],
)
axes[0, 1].set_title("2) Correlation Heatmap (-1 to +1)", fontsize=13, fontweight="bold")
plt.setp(axes[0, 1].get_xticklabels(), rotation=35, ha="right", fontsize=8.5)
plt.setp(axes[0, 1].get_yticklabels(), rotation=0, fontsize=8.5)

# Panel 3: Performance vs Cost (symlog + Pareto + key callouts)
plot_scatter_with_pareto(
    axes[1, 0],
    scatter_df,
    pareto_df,
    "3) Performance vs Average Price (Pareto Frontier)",
    annotate=True,
)

# Panel 4: Actual vs Best Model Predicted with model names
axes[1, 1].plot(
    eval_df.index,
    eval_df["actual"],
    color="#0F172A",
    linewidth=2.3,
    marker="o",
    label="Actual",
)
axes[1, 1].plot(
    eval_df.index,
    eval_df["predicted"],
    color="#EA580C",
    linestyle="--",
    linewidth=2.0,
    marker="x",
    label=best_model_name,
)
axes[1, 1].set_xticks(eval_df.index)
axes[1, 1].set_xticklabels(eval_df["model_label"], rotation=28, ha="right", fontsize=8.8)
axes[1, 1].set_title(
    f"4) Best Model: {best_model_name} (R2={best_model_info['r2_score']:.3f}, RMSE={best_model_info['rmse']:.2f})",
    fontsize=13,
    fontweight="bold",
)
axes[1, 1].set_ylabel(TARGET_COL)
axes[1, 1].legend(loc="upper left", frameon=True, facecolor="white")

plt.suptitle("AI Benchmark Data Storytelling Summary", fontsize=19, fontweight="bold", color="#0F172A")
plt.tight_layout(rect=[0, 0, 1, 0.96])
plt.savefig("storytelling_dashboard.png", dpi=200)
plt.close(fig)

# =========================================================
# 6. requirements.txt
# =========================================================
reqs = [
    "streamlit",
    "pandas",
    "numpy",
    "plotly",
    f"scikit-learn=={sklearn.__version__}",
    "joblib",
]
with open("requirements.txt", "w", encoding="utf-8") as f:
    f.write("\n".join(reqs) + "\n")
print(f"\nSaved requirements.txt (scikit-learn=={sklearn.__version__})")

# =========================================================
# 7. Generate & Execute Jupyter Notebook (.ipynb)
# =========================================================
def md_cell(text):
    return nbformat.v4.new_markdown_cell(text)

def code_cell(code):
    return nbformat.v4.new_code_cell(code)

nb = nbformat.v4.new_notebook(
    metadata={
        "kernelspec": {
            "display_name": "Python 3",
            "language": "python",
            "name": "python3",
        },
        "language_info": {"name": "python", "version": "3.13"},
    }
)

nb.cells = [
    md_cell(
        "# Mini Project: AI Benchmark Analysis & Prediction\n"
        f"- **Source URL:** {SOURCE_URL}\n"
        "- **Target User:** นักพัฒนา / ทีมวิศวกรซอฟต์แวร์ / องค์กรที่กำลังเลือกโมเดล AI (LLM) ให้คุ้มค่า\n"
        "- **Story Topic:**\n"
        "  1. โมเดลไหนคุ้มค่าที่สุดเมื่อเทียบคะแนนความสามารถกับต้นทุน API (Pareto Frontier)\n"
        "  2. ปัจจัยด้านความสามารถใดสัมพันธ์กับ `overallScore` มากที่สุด\n"
        "  3. ความสามารถและราคาของโมเดลแตกต่างกันอย่างไรตามผู้พัฒนา (Creator) และประเภท (Proprietary vs Open Weight)"
    ),
    md_cell("## 1. Data Ingestion (การนำเข้าข้อมูล)"),
    code_cell(
        "import os, joblib\n"
        "import numpy as np\n"
        "import pandas as pd\n"
        "import matplotlib.pyplot as plt\n"
        "from matplotlib.patches import Patch\n"
        "import seaborn as sns\n"
        "from sklearn.model_selection import train_test_split\n"
        "from sklearn.pipeline import make_pipeline\n"
        "from sklearn.impute import SimpleImputer\n"
        "from sklearn.preprocessing import StandardScaler\n"
        "from sklearn.linear_model import LinearRegression\n"
        "from sklearn.ensemble import RandomForestRegressor, GradientBoostingRegressor\n"
        "from sklearn.metrics import mean_absolute_error, mean_squared_error, mean_absolute_percentage_error, r2_score\n\n"
        "df_raw = pd.read_csv('ai_benchmark_raw.csv')\n"
        "print('Raw shape:', df_raw.shape)\n"
        "print('Columns:', df_raw.columns.tolist())\n"
        "display(df_raw.head())"
    ),
    md_cell("## 2. Data Preparation & Feature Engineering (การเตรียมข้อมูล)"),
    code_cell(
        "TARGET_COL = 'overallScore'\n"
        "NAME_COL = 'model'\n"
        "GROUP_COL = 'creator'\n"
        "SOURCE_TYPE_COL = 'sourceType'\n"
        "COST_COL = 'avg_price'\n"
        "FEATURE_COLS = [\n"
        "    'coding', 'agentic', 'reasoning', 'knowledge', 'math',\n"
        "    'multimodalGrounded', 'multilingual', 'instructionFollowing',\n"
        "    'inputPrice', 'outputPrice'\n"
        "]\n\n"
        "df = df_raw.copy()\n"
        "num_cols = [TARGET_COL] + FEATURE_COLS\n"
        "for col in num_cols:\n"
        "    df[col] = pd.to_numeric(df[col], errors='coerce')\n\n"
        "missing_df = pd.DataFrame({\n"
        "    'Missing Count': df[num_cols].isnull().sum(),\n"
        "    'Missing (%)': (df[num_cols].isnull().sum() / len(df)) * 100\n"
        "})\n"
        "print('=== Missing Values ===')\n"
        "display(missing_df[missing_df['Missing Count'] > 0].sort_values('Missing Count', ascending=False).round(2))\n\n"
        "df = df.dropna(subset=[TARGET_COL])\n"
        "df = df[df[TARGET_COL] > 0].drop_duplicates().reset_index(drop=True)\n"
        "df['avg_price'] = (df['inputPrice'] + df['outputPrice']) / 2.0\n"
        "df['value_index'] = np.where(df['avg_price'] > 0, df[TARGET_COL] / df['avg_price'], np.nan)\n"
        "df[GROUP_COL] = df[GROUP_COL].fillna('Unknown').astype(str)\n"
        "df[NAME_COL] = df[NAME_COL].fillna('Model').astype(str)\n"
        "df.to_csv('ai_benchmark_prepared.csv', index=False, encoding='utf-8-sig')\n"
        "print('Prepared shape:', df.shape)\n"
        "display(df[[NAME_COL, GROUP_COL, SOURCE_TYPE_COL, TARGET_COL, 'avg_price', 'value_index']].head(10))"
    ),
    md_cell("## 3. Exploratory Data Analysis & Required Graphs (การวิเคราะห์ด้วยภาพ)"),
    code_cell(
        "sns.set_theme(style='whitegrid')\n"
        "plt.rcParams['axes.unicode_minus'] = False\n"
        "CREATOR_COLORS = {'OpenAI': '#1E3A8A', 'Anthropic': '#EA580C', 'Google': '#2563EB', 'Meta': '#7C3AED', 'DeepSeek': '#0D9488'}\n"
        "SOURCE_TYPE_COLORS = {'Proprietary': '#2563EB', 'Open Weight': '#0D9488', 'Pending': '#D97706'}\n\n"
        "# Summary tables (Story Topic #3: Creator & SourceType)\n"
        "print('=== Summary by Source Type ===')\n"
        "display(df.groupby(SOURCE_TYPE_COL).agg(\n"
        "    count=(NAME_COL, 'count'),\n"
        "    mean_score=(TARGET_COL, 'mean'),\n"
        "    max_score=(TARGET_COL, 'max'),\n"
        "    mean_price=('avg_price', 'mean'),\n"
        "    median_price=('avg_price', 'median')\n"
        ").round(2))\n\n"
        "print('=== Summary by Creator (Top 10 by Mean Score) ===')\n"
        "display(df.groupby(GROUP_COL).agg(\n"
        "    count=(NAME_COL, 'count'),\n"
        "    mean_score=(TARGET_COL, 'mean'),\n"
        "    max_score=(TARGET_COL, 'max'),\n"
        "    mean_price=('avg_price', 'mean')\n"
        ").sort_values('mean_score', ascending=False).head(10).round(2))\n\n"
        "# 3.1 Top 15 Models colored by Creator\n"
        "top_df = df.sort_values(TARGET_COL, ascending=False).head(15).iloc[::-1]\n"
        "bar_colors = [CREATOR_COLORS.get(c, '#64748B') for c in top_df[GROUP_COL]]\n"
        "fig, ax = plt.subplots(figsize=(11, 6.4))\n"
        "bars = ax.barh(top_df[NAME_COL], top_df[TARGET_COL], color=bar_colors)\n"
        "ax.set_xlim(0, 104)\n"
        "for bar, score in zip(bars, top_df[TARGET_COL]):\n"
        "    ax.text(score + 0.8, bar.get_y() + bar.get_height()/2, f'{score:.1f}', va='center', fontsize=9, fontweight='bold')\n"
        "present = [c for c in CREATOR_COLORS if c in top_df[GROUP_COL].values]\n"
        "handles = [Patch(facecolor=CREATOR_COLORS[c], label=c) for c in present] + [Patch(facecolor='#64748B', label='Other')]\n"
        "ax.legend(handles=handles, title='Creator', loc='lower right', frameon=True, facecolor='white')\n"
        "ax.set_title(f'Top 15 AI Models by {TARGET_COL}', fontsize=14, fontweight='bold')\n"
        "ax.set_xlabel(TARGET_COL)\n"
        "ax.set_ylabel('Model')\n"
        "fig.tight_layout()\n"
        "plt.show()\n\n"
        "# 3.2 Correlation Heatmap (-1 to +1)\n"
        "corr = df[num_cols].corr()\n"
        "fig, ax = plt.subplots(figsize=(10, 8))\n"
        "sns.heatmap(corr, annot=True, fmt='.2f', cmap='RdBu_r', center=0, vmin=-1, vmax=1, square=True, linewidths=0.4, linecolor='white', ax=ax)\n"
        "ax.set_title('Correlation Heatmap (AI Benchmark Features)', fontsize=14, fontweight='bold')\n"
        "plt.setp(ax.get_xticklabels(), rotation=35, ha='right')\n"
        "fig.tight_layout()\n"
        "plt.show()\n\n"
        "# 3.3 Scatter Plot: Performance vs Average Price (symlog + Pareto Frontier)\n"
        "scatter_df = df.dropna(subset=[COST_COL, TARGET_COL]).copy()\n"
        "sub_sorted = scatter_df.sort_values([COST_COL, TARGET_COL], ascending=[True, False])\n"
        "pareto_rows, best_y = [], -np.inf\n"
        "for _, r in sub_sorted.iterrows():\n"
        "    if r[TARGET_COL] > best_y:\n"
        "        pareto_rows.append(r)\n"
        "        best_y = r[TARGET_COL]\n"
        "pareto_df = pd.DataFrame(pareto_rows)\n"
        "print('=== Pareto-Optimal Models ===')\n"
        "display(pareto_df[['rank', NAME_COL, GROUP_COL, SOURCE_TYPE_COL, TARGET_COL, COST_COL]])\n\n"
        "fig, ax = plt.subplots(figsize=(11, 6.4))\n"
        "for stype, col in SOURCE_TYPE_COLORS.items():\n"
        "    s = scatter_df[scatter_df[SOURCE_TYPE_COL] == stype]\n"
        "    if len(s):\n"
        "        ax.scatter(s[COST_COL], s[TARGET_COL], color=col, s=75, alpha=0.88, edgecolors='white', label=stype)\n"
        "ax.plot(pareto_df[COST_COL], pareto_df[TARGET_COL], color='#EA580C', linestyle='--', linewidth=2, label='Pareto Frontier')\n"
        "ax.set_xscale('symlog', linthresh=1.0)\n"
        "ax.set_xlim(-0.15, 165)\n"
        "ax.set_xticks([0, 0.5, 1, 2, 5, 10, 25, 50, 100])\n"
        "ax.set_xticklabels(['$0', '$0.5', '$1', '$2', '$5', '$10', '$25', '$50', '$100'])\n"
        "ax.set_title(f'{TARGET_COL} vs Average Price & Pareto Frontier', fontsize=14, fontweight='bold')\n"
        "ax.set_xlabel('Average Price (USD / 1M Tokens, symlog scale)')\n"
        "ax.set_ylabel(TARGET_COL)\n"
        "ax.legend(loc='upper left', frameon=True, facecolor='white')\n"
        "fig.tight_layout()\n"
        "plt.show()"
    ),
    md_cell("## 4. Model Training & Evaluation (Train 80% / Test 20%)"),
    code_cell(
        "X = df[FEATURE_COLS]\n"
        "y = df[TARGET_COL]\n"
        "X_train, X_test, y_train, y_test, idx_train, idx_test = train_test_split(\n"
        "    X, y, df.index, test_size=0.2, random_state=42\n"
        ")\n\n"
        "models = {\n"
        "    'Linear Regression': make_pipeline(SimpleImputer(strategy='median'), StandardScaler(), LinearRegression()),\n"
        "    'Random Forest Regressor': make_pipeline(SimpleImputer(strategy='median'), RandomForestRegressor(n_estimators=200, max_depth=8, random_state=42)),\n"
        "    'Gradient Boosting Regressor': make_pipeline(SimpleImputer(strategy='median'), GradientBoostingRegressor(n_estimators=200, max_depth=4, learning_rate=0.05, random_state=42)),\n"
        "}\n\n"
        "os.makedirs('saved_models', exist_ok=True)\n"
        "results, predictions, trained_models = [], {}, {}\n"
        "for name, model in models.items():\n"
        "    model.fit(X_train, y_train)\n"
        "    pred = model.predict(X_test)\n"
        "    predictions[name] = pred\n"
        "    results.append({\n"
        "        'Model': name,\n"
        "        'MAE': round(mean_absolute_error(y_test, pred), 4),\n"
        "        'RMSE': round(np.sqrt(mean_squared_error(y_test, pred)), 4),\n"
        "        'MAPE (%)': round(mean_absolute_percentage_error(y_test, pred) * 100, 4),\n"
        "        'R2 Score': round(r2_score(y_test, pred), 4),\n"
        "    })\n"
        "    joblib.dump(model, f'saved_models/{name.lower().replace(\" \", \"_\")}.pkl')\n"
        "    trained_models[name] = model\n\n"
        "results_df = pd.DataFrame(results).sort_values('RMSE').reset_index(drop=True)\n"
        "results_df.to_csv('model_comparison.csv', index=False, encoding='utf-8-sig')\n"
        "print('=== Model Performance Comparison ===')\n"
        "display(results_df)\n\n"
        "best_model_name = results_df.loc[0, 'Model']\n"
        "best_model = trained_models[best_model_name]\n"
        "best_pred = predictions[best_model_name]\n"
        "joblib.dump(best_model, 'saved_models/best_model.pkl')\n\n"
        "feature_stats = {c: {'min': float(X_train[c].min()), 'max': float(X_train[c].max()), 'median': float(X_train[c].median())} for c in FEATURE_COLS}\n"
        "best_model_info = {\n"
        "    'model_name': str(best_model_name),\n"
        "    'target': TARGET_COL,\n"
        "    'evaluation_metric': 'RMSE',\n"
        "    'rmse': float(results_df.loc[0, 'RMSE']),\n"
        "    'mae': float(results_df.loc[0, 'MAE']),\n"
        "    'mape': float(results_df.loc[0, 'MAPE (%)']),\n"
        "    'r2_score': float(results_df.loc[0, 'R2 Score']),\n"
        "    'feature_cols': FEATURE_COLS,\n"
        "    'feature_stats': feature_stats,\n"
        "    'name_col': NAME_COL,\n"
        "    'group_col': GROUP_COL,\n"
        "    'cost_col': COST_COL,\n"
        "}\n"
        "joblib.dump(best_model_info, 'saved_models/best_model_info.pkl')\n\n"
        "eval_df = pd.DataFrame({'model_label': df.loc[idx_test, NAME_COL].values, 'actual': y_test.values, 'predicted': best_pred})\n"
        "eval_df['error'] = np.abs(eval_df['actual'] - eval_df['predicted'])\n"
        "eval_df = eval_df.sort_values('actual').reset_index(drop=True)\n"
        "eval_df.to_csv('eval_predictions.csv', index=False, encoding='utf-8-sig')\n"
        "print(f'Best Model: {best_model_name} | RMSE={best_model_info[\"rmse\"]:.4f} | R2={best_model_info[\"r2_score\"]:.4f}')\n"
        "display(eval_df)\n\n"
        "# Actual vs Predicted (3 Models) with test model names\n"
        "order = np.argsort(y_test.values)\n"
        "x_idx = np.arange(len(y_test))\n"
        "test_labels = df.loc[idx_test, NAME_COL].values[order]\n"
        "fig, ax = plt.subplots(figsize=(12, 5.6))\n"
        "ax.plot(x_idx, y_test.values[order], color='#0F172A', linewidth=2.4, marker='o', label='Actual')\n"
        "for (name, pred), c in zip(predictions.items(), ['#2563EB', '#0D9488', '#EA580C']):\n"
        "    ax.plot(x_idx, pred[order], color=c, linestyle='--', linewidth=1.9, marker='x', alpha=0.9, label=name)\n"
        "ax.set_xticks(x_idx)\n"
        "ax.set_xticklabels(test_labels, rotation=28, ha='right')\n"
        "ax.set_title(f'Actual vs Predicted ({TARGET_COL}) - 3 Models Comparison', fontsize=14, fontweight='bold')\n"
        "ax.set_ylabel(TARGET_COL)\n"
        "ax.legend(loc='upper left', frameon=True, facecolor='white')\n"
        "fig.tight_layout()\n"
        "plt.show()"
    ),
    md_cell(
        "## 5. Data Storytelling (สรุป 4 กราฟในหน้าเดียวและ Insight หลัก)\n"
        "- **Insight 1:** ราคาไม่เท่ากับความฉลาด (`r = 0.004`) โมเดลแพงสุดอย่าง GPT-5.4 Pro / GPT-5.5 Pro ($105/1M) ได้คะแนนต่ำกว่า Gemini 4 Neon ($9/1M) ถึง 22–24 คะแนน\n"
        "- **Insight 2:** คะแนนย่อยทุกด้านสัมพันธ์กับ `overallScore` สูงมาก (`instructionFollowing` 0.984, `math` 0.979, `agentic` 0.971) จึงเหมาะใช้เป็นฟีเจอร์ทำนายคะแนนรวม\n"
        "- **Insight 3:** กลุ่ม Proprietary ทำคะแนนเฉลี่ยสูงกว่า Open Weight (75.38 vs 68.11) แต่ราคาเฉลี่ยแพงกว่าเกือบ 9 เท่า ($18.00 vs $2.10) โดยมี DeepSeek V4.1 Flash 1214 ($0.75, คะแนน 78.8) เป็นตัวเลือก Open Weight ที่คุ้มที่สุดบนเส้น Pareto"
    ),
    code_cell(
        "from IPython.display import Image, display\n"
        "display(Image(filename='storytelling_dashboard.png'))"
    ),
]

nb_path = "AI_Benchmark_Analysis_Model.ipynb"
with open(nb_path, "w", encoding="utf-8") as f:
    nbformat.write(nb, f)

print("Executing AI_Benchmark_Analysis_Model.ipynb ...")
client = NotebookClient(nb, timeout=120, kernel_name="python3")
client.execute()
with open(nb_path, "w", encoding="utf-8") as f:
    nbformat.write(nb, f)
print("Saved executed AI_Benchmark_Analysis_Model.ipynb")
