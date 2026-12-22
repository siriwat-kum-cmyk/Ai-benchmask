import joblib
import numpy as np
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
from plotly.subplots import make_subplots
import streamlit as st

st.set_page_config(
    page_title="AI Benchmark Dashboard",
    page_icon="🤖",
    layout="wide",
)

SOURCE_TYPE_COLORS = {
    "Proprietary": "#2563EB",
    "Open Weight": "#0D9488",
    "Pending": "#D97706",
}


def compute_pareto(df_in, x_col, y_col):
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


@st.cache_data
def load_data():
    df = pd.read_csv("ai_benchmark_prepared.csv")
    eval_df = pd.read_csv("eval_predictions.csv")
    comp_df = pd.read_csv("model_comparison.csv")
    return df, eval_df, comp_df


@st.cache_resource
def load_model():
    model = joblib.load("saved_models/best_model.pkl")
    info = joblib.load("saved_models/best_model_info.pkl")
    return model, info


df, eval_df, comp_df = load_data()
best_model, info = load_model()

target_col = info["target"]
feature_cols = info["feature_cols"]
name_col = info.get("name_col")
group_col = info.get("group_col")
cost_col = info.get("cost_col")

# ---------- Sidebar: Best Model Info + Filters ----------
st.sidebar.header("🏆 ประสิทธิภาพโมเดลที่ดีที่สุด")
st.sidebar.markdown(f"**model_name:** `{info['model_name']}`")
st.sidebar.markdown(f"**target:** `{target_col}`")
st.sidebar.markdown(f"**evaluation_metric:** `{info['evaluation_metric']}`")
st.sidebar.markdown(f"**rmse:** `{info['rmse']:.4f}`")
st.sidebar.markdown(f"**mae:** `{info['mae']:.4f}`")
st.sidebar.markdown(f"**mape:** `{info['mape']:.4f}%`")
st.sidebar.markdown(f"**r2_score:** `{info['r2_score']:.4f}`")

st.sidebar.divider()
st.sidebar.header("🔎 ตัวกรองข้อมูล")
filtered_df = df.copy()

if group_col and group_col in df.columns:
    groups = sorted(df[group_col].dropna().unique().tolist())
    selected_groups = st.sidebar.multiselect(
        f"เลือกผู้พัฒนา ({group_col})",
        groups,
        default=groups,
    )
    filtered_df = filtered_df[filtered_df[group_col].isin(selected_groups)]

if "sourceType" in df.columns:
    src_types = sorted(df["sourceType"].dropna().unique().tolist())
    selected_src = st.sidebar.multiselect(
        "ประเภทโมเดล (sourceType)",
        src_types,
        default=src_types,
    )
    filtered_df = filtered_df[filtered_df["sourceType"].isin(selected_src)]

min_s, max_s = float(df[target_col].min()), float(df[target_col].max())
score_range = st.sidebar.slider(
    f"ช่วงคะแนน {target_col}",
    min_s,
    max_s,
    (min_s, max_s),
)
filtered_df = filtered_df[
    (filtered_df[target_col] >= score_range[0])
    & (filtered_df[target_col] <= score_range[1])
]

# ---------- Header & KPIs ----------
st.title("🤖 แดชบอร์ดวิเคราะห์และพยากรณ์ผล AI Benchmark")
st.caption(
    "ช่วยนักพัฒนา ทีมวิศวกร และองค์กรเปรียบเทียบความคุ้มค่าระหว่างคะแนนความสามารถและต้นทุน API "
    "(แหล่งข้อมูล: https://benchlm.ai/#full-rankings)"
)

c1, c2, c3, c4 = st.columns(4)
c1.metric("จำนวนโมเดลที่แสดง", f"{len(filtered_df):,}")
c2.metric(
    f"{target_col} สูงสุด",
    f"{filtered_df[target_col].max():.2f}" if len(filtered_df) else "-",
)
c3.metric(
    f"{target_col} เฉลี่ย",
    f"{filtered_df[target_col].mean():.2f}" if len(filtered_df) else "-",
)
if cost_col and cost_col in filtered_df.columns and filtered_df[cost_col].notna().any():
    c4.metric(f"{cost_col} มัธยฐาน (USD/1M)", f"${filtered_df[cost_col].median():.2f}")
else:
    c4.metric("จำนวน Feature ที่ใช้เทรน", f"{len(feature_cols)}")

# ---------- Interactive Data Visualization ----------
col_left, col_right = st.columns(2)

with col_left:
    st.subheader(f"📊 Top 15 โมเดลตาม {target_col}")
    if len(filtered_df):
        top_df = filtered_df.sort_values(target_col, ascending=False).head(15).iloc[::-1]
        y_lbl = (
            name_col
            if (name_col and name_col in top_df.columns)
            else top_df.index.astype(str)
        )
        fig_bar = px.bar(
            top_df,
            x=target_col,
            y=y_lbl,
            orientation="h",
            color=group_col if (group_col and group_col in top_df.columns) else None,
            text=top_df[target_col].round(1),
            labels={target_col: target_col, "y": "Model"},
        )
        fig_bar.update_traces(textposition="outside")
        fig_bar.update_layout(
            height=440,
            margin=dict(l=10, r=20, t=30, b=10),
            xaxis_range=[0, 105],
        )
        st.plotly_chart(fig_bar, width="stretch")
    else:
        st.info("ไม่มีข้อมูลตามเงื่อนไขตัวกรองที่เลือก")

with col_right:
    x_axis_col = (
        cost_col
        if (cost_col and cost_col in filtered_df.columns)
        else feature_cols[0]
    )
    st.subheader(f"🎯 {target_col} vs {x_axis_col} (Pareto Frontier)")
    zoom_cost = st.checkbox("ซูมช่วงราคา $0–$35 (ซ่อน Outlier > $50)", value=False)
    scatter_df = filtered_df.dropna(subset=[x_axis_col, target_col]).copy()
    if zoom_cost:
        scatter_df = scatter_df[scatter_df[x_axis_col] <= 35]

    if len(scatter_df):
        hover_cols = [c for c in ["creator", "inputPrice", "outputPrice", "value_index"] if c in scatter_df.columns]
        fig_sc = px.scatter(
            scatter_df,
            x=x_axis_col,
            y=target_col,
            color="sourceType" if "sourceType" in scatter_df.columns else None,
            color_discrete_map=SOURCE_TYPE_COLORS,
            hover_name=name_col if (name_col and name_col in scatter_df.columns) else None,
            hover_data=hover_cols if hover_cols else None,
            labels={x_axis_col: f"{x_axis_col} (USD / 1M tokens)", target_col: target_col},
        )
        pareto_df = compute_pareto(scatter_df, x_axis_col, target_col)
        if len(pareto_df) >= 2:
            fig_sc.add_trace(
                go.Scatter(
                    x=pareto_df[x_axis_col],
                    y=pareto_df[target_col],
                    mode="lines+markers",
                    name="Pareto Frontier",
                    line=dict(color="#EA580C", dash="dash", width=2),
                    marker=dict(size=9, symbol="diamond-open", color="#EA580C"),
                    hovertext=pareto_df[name_col] if (name_col and name_col in pareto_df.columns) else None,
                )
            )
        fig_sc.update_layout(height=405, margin=dict(l=10, r=10, t=20, b=10))
        st.plotly_chart(fig_sc, width="stretch")
    else:
        st.info("ไม่มีข้อมูลราคาและคะแนนเพียงพอสำหรับกราฟนี้")

# ---------- Creator & SourceType Comparison (Story Topic #3) ----------
st.subheader("🏢 เปรียบเทียบตามผู้พัฒนา (Creator) และประเภทโมเดล (Source Type)")
cmp_left, cmp_right = st.columns(2)

with cmp_left:
    if group_col and group_col in filtered_df.columns and len(filtered_df):
        creator_stats = (
            filtered_df.groupby(group_col, as_index=False)
            .agg(mean_score=(target_col, "mean"), model_count=(target_col, "count"))
            .sort_values("mean_score", ascending=False)
            .head(10)
            .iloc[::-1]
        )
        fig_creator = px.bar(
            creator_stats,
            x="mean_score",
            y=group_col,
            orientation="h",
            text=creator_stats["mean_score"].round(1),
            hover_data=["model_count"],
            color_discrete_sequence=["#2563EB"],
            title="คะแนนเฉลี่ยตามผู้พัฒนา (Top 10)",
            labels={"mean_score": f"Mean {target_col}", group_col: "Creator"},
        )
        fig_creator.update_traces(textposition="outside")
        fig_creator.update_layout(height=360, margin=dict(l=10, r=20, t=40, b=10), xaxis_range=[0, 100])
        st.plotly_chart(fig_creator, width="stretch")
    else:
        st.info("ไม่มีข้อมูลเพียงพอสำหรับกราฟผู้พัฒนา")

with cmp_right:
    if "sourceType" in filtered_df.columns and len(filtered_df):
        fig_src = px.box(
            filtered_df,
            x="sourceType",
            y=target_col,
            color="sourceType",
            color_discrete_map=SOURCE_TYPE_COLORS,
            points="all",
            hover_name=name_col if (name_col and name_col in filtered_df.columns) else None,
            title=f"การกระจายคะแนน {target_col} ตามประเภทโมเดล",
            labels={"sourceType": "Source Type", target_col: target_col},
        )
        fig_src.update_layout(height=360, margin=dict(l=10, r=10, t=40, b=10), showlegend=False)
        st.plotly_chart(fig_src, width="stretch")
    else:
        st.info("ไม่มีข้อมูลเพียงพอสำหรับกราฟประเภทโมเดล")

# ---------- Correlation Heatmap ----------
st.subheader("🔥 Correlation Heatmap ระหว่างตัวแปร")
heatmap_cols = [target_col] + [c for c in feature_cols if c in df.columns]
corr = df[heatmap_cols].corr()
fig_hm = px.imshow(
    corr,
    text_auto=".2f",
    color_continuous_scale="RdBu_r",
    zmin=-1,
    zmax=1,
    aspect="auto",
)
fig_hm.update_layout(height=440)
st.plotly_chart(fig_hm, width="stretch")

# ---------- Playground: Predict from Best Model ----------
st.divider()
st.subheader(f"🔮 ทดลองพยากรณ์ {target_col} ด้วย {info['model_name']}")
st.caption("ปรับค่าสเปกและคะแนนย่อยด้านล่าง แล้วกดปุ่มเพื่อจำลองผลคะแนนรวมจากโมเดลที่ดีที่สุด")

cols_per_row = 5
user_inputs = {}
for i, f in enumerate(feature_cols):
    if i % cols_per_row == 0:
        row_cols = st.columns(cols_per_row)
    stats = info["feature_stats"][f]
    with row_cols[i % cols_per_row]:
        user_inputs[f] = st.number_input(
            label=f,
            value=round(stats["median"], 2),
            min_value=0.0 if stats["min"] >= 0 else None,
            format="%.2f",
        )

if st.button("พยากรณ์ผลลัพธ์", type="primary"):
    input_df = pd.DataFrame([user_inputs])
    pred_val = float(best_model.predict(input_df)[0])
    avg_val = float(df[target_col].mean())
    diff = pred_val - avg_val
    st.metric(
        label=f"ค่า {target_col} ที่พยากรณ์ได้",
        value=f"{pred_val:.2f}",
        delta=f"{diff:+.2f} เทียบค่าเฉลี่ยชุดข้อมูล ({avg_val:.2f})",
    )

# ---------- Model Performance (Actual vs Predicted + Error) ----------
st.divider()
st.subheader("📈 ประสิทธิภาพการพยากรณ์ของโมเดล (Test Set 20%)")
m1, m2, m3, m4 = st.columns(4)
m1.metric("R² Score", f"{info['r2_score']:.4f}")
m2.metric("MAE", f"{info['mae']:.4f}")
m3.metric("RMSE", f"{info['rmse']:.4f}")
m4.metric("MAPE", f"{info['mape']:.2f}%")

fig_eval = make_subplots(
    rows=2,
    cols=1,
    shared_xaxes=True,
    vertical_spacing=0.12,
    row_heights=[0.65, 0.35],
    subplot_titles=(
        f"เปรียบเทียบค่าจริง vs ค่าพยากรณ์ ({target_col})",
        "ส่วนต่างความคลาดเคลื่อน (Absolute Error)",
    ),
)
fig_eval.add_trace(
    go.Scatter(
        x=eval_df["model_label"],
        y=eval_df["actual"],
        mode="lines+markers",
        name="ค่าจริง",
        line=dict(color="#FACC15", width=2.5),
    ),
    row=1,
    col=1,
)
fig_eval.add_trace(
    go.Scatter(
        x=eval_df["model_label"],
        y=eval_df["predicted"],
        mode="lines+markers",
        name="ค่าพยากรณ์",
        line=dict(color="#3B82F6", width=2.5, dash="dash"),
    ),
    row=1,
    col=1,
)
fig_eval.add_trace(
    go.Bar(
        x=eval_df["model_label"],
        y=eval_df["error"],
        name="ความคลาดเคลื่อน",
        marker_color="#10B981",
    ),
    row=2,
    col=1,
)
fig_eval.update_layout(
    height=550,
    legend=dict(orientation="h", yanchor="bottom", y=1.05, xanchor="right", x=1),
)
st.plotly_chart(fig_eval, width="stretch")

st.markdown("**ตารางเปรียบเทียบทั้ง 3 โมเดล (เรียงตาม RMSE ต่ำสุด)**")
st.dataframe(comp_df, width="stretch")

# ---------- Table & CSV Download ----------
st.divider()
st.subheader("📋 ตารางข้อมูล AI Benchmark")
st.dataframe(filtered_df, width="stretch")
st.download_button(
    label="📥 ดาวน์โหลดข้อมูลที่กรองแล้ว (CSV)",
    data=filtered_df.to_csv(index=False).encode("utf-8-sig"),
    file_name="ai_benchmark_filtered.csv",
    mime="text/csv",
)
