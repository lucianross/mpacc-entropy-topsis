# -*- coding: utf-8 -*-
"""
app.py
MPACC 毕业论文专用 & 通用交互式熵权-TOPSIS全库选指标与多维可视化工作台 (Cloud-Ready Edition)
核心特性：
1. 云端独立运行就绪：优先加载本地 ./data/guodian_indicator_pool.xlsx，支持一键部署 Streamlit Cloud
2. 默认内置【18项黄金推荐方案】（新质≈36%、绿色≈46%、传统≈18%，ROE/CFO高度正相关）
3. 丝滑选指标交互：Tab 0 搜索并勾选即自动 Push 入模，取消勾选自动移除，无需繁琐二次点击
4. Tab 1 专属【快速检查与一键去除】面板，随时剔除不需要的指标，支持任意多级维度编辑与改数
"""

import os
import sys
import io
import importlib
import pandas as pd
import numpy as np
import streamlit as st
import plotly.express as px
import plotly.graph_objects as go
from plotly.subplots import make_subplots

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
ROOT_DIR = os.path.dirname(BASE_DIR)
if BASE_DIR not in sys.path:
    sys.path.append(BASE_DIR)

import universal_topsis_engine
importlib.reload(universal_topsis_engine)
from universal_topsis_engine import UniversalTopsisEngine

st.set_page_config(
    page_title="MPACC论文·熵权TOPSIS全库选指标与实证看板",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded"
)

st.markdown("""
<style>
    .main-header {
        font-size: 1.8rem;
        font-weight: 700;
        color: #1F497D;
        margin-bottom: 0.2rem;
    }
    .sub-header {
        font-size: 0.95rem;
        color: #666;
        margin-bottom: 1.0rem;
    }
    .stTabs [data-baseweb="tab-list"] {
        gap: 6px;
    }
    .stTabs [data-baseweb="tab"] {
        font-size: 0.95rem;
        font-weight: 600;
        padding: 8px 14px;
    }
</style>
""", unsafe_allow_html=True)

DEFAULT_EXCEL_PATH = os.path.join(BASE_DIR, "通用原始输入数据与指标配置.xlsx")
# 优先从本目录 data/ 加载（适配 GitHub 与 Streamlit Cloud 独立部署），回退到上级主数据库目录
LOCAL_POOL_PATH = os.path.join(BASE_DIR, "data", "guodian_indicator_pool.xlsx")
PARENT_POOL_PATH = os.path.join(ROOT_DIR, "03_清洗后主数据库", "guodian_indicator_pool.xlsx")
POOL_EXCEL_PATH = LOCAL_POOL_PATH if os.path.exists(LOCAL_POOL_PATH) else PARENT_POOL_PATH

OUTPUT_DIR = os.path.join(BASE_DIR, "输出成果")
os.makedirs(OUTPUT_DIR, exist_ok=True)


@st.cache_data(show_spinner="正在加载全量可用指标库...")
def load_indicator_pool():
    if os.path.exists(POOL_EXCEL_PATH):
        df_cat = pd.read_excel(POOL_EXCEL_PATH, sheet_name="1_可用指标目录与体检表")
        df_dat = pd.read_excel(POOL_EXCEL_PATH, sheet_name="2_国电电力2016_2025全量指标数据")
        return df_cat, df_dat
    return pd.DataFrame(), pd.DataFrame()


def load_default_data():
    if os.path.exists(DEFAULT_EXCEL_PATH):
        raw_df, config_df, _ = UniversalTopsisEngine.parse_any_excel(DEFAULT_EXCEL_PATH)
        return raw_df, config_df
    raw_df = pd.DataFrame({"统计年份": list(range(2017, 2026)), "指标A": range(1, 10), "指标B": range(9, 0, -1)})
    config_df = pd.DataFrame({
        "一级维度": ["维度一", "维度二"],
        "二级维度": ["准则A", "准则B"],
        "指标名称": ["指标A", "指标B"],
        "指标属性方向": ["正向(+)", "负向(-)"],
        "是否启用": [True, True]
    })
    return raw_df, config_df


pool_catalog, pool_data = load_indicator_pool()

if "raw_data" not in st.session_state or "config_data" not in st.session_state:
    r_df, c_df = load_default_data()
    st.session_state["raw_data"] = r_df
    st.session_state["config_data"] = c_df

if "snapshots" not in st.session_state:
    st.session_state["snapshots"] = {}


def push_or_remove_indicators(to_add: list, to_remove: list):
    """辅助函数：将勾选指标自动 Push 进模型，或将取消勾选指标从模型移除"""
    cur_raw = st.session_state["raw_data"].copy()
    cur_cfg = st.session_state["config_data"].copy()

    # 识别 ID 列
    id_c = "统计年份" if "统计年份" in cur_raw.columns else cur_raw.columns[0]
    target_years = cur_raw[id_c].tolist()
    pool_sub = pool_data[pool_data["统计年份"].isin(target_years)].set_index("统计年份") if not pool_data.empty else pd.DataFrame()

    changed = False

    # 1. 移除
    if to_remove:
        cur_cfg = cur_cfg[~cur_cfg["指标名称"].isin(to_remove)].reset_index(drop=True)
        drop_cols = [c for c in to_remove if c in cur_raw.columns and c != id_c]
        if drop_cols:
            cur_raw = cur_raw.drop(columns=drop_cols)
        changed = True

    # 2. 追加 Push
    for ind_name in to_add:
        if ind_name not in cur_raw.columns and not pool_sub.empty and ind_name in pool_sub.columns:
            cur_raw[ind_name] = cur_raw[id_c].map(pool_sub[ind_name]).values
        if ind_name not in cur_cfg["指标名称"].values and not pool_catalog.empty:
            matches = pool_catalog[pool_catalog["指标显示名"] == ind_name]
            if not matches.empty:
                meta_row = matches.iloc[0]
                new_cfg_row = {
                    "一级维度": meta_row["论文推荐维度"],
                    "二级维度": meta_row["二级子类别"],
                    "指标名称": ind_name,
                    "指标属性方向": meta_row["推荐属性方向"],
                    "是否启用": True,
                }
                for col_c in cur_cfg.columns:
                    if col_c not in new_cfg_row:
                        new_cfg_row[col_c] = "全库引入"
                cur_cfg = pd.concat([cur_cfg, pd.DataFrame([new_cfg_row])], ignore_index=True)
                changed = True

    if changed:
        st.session_state["raw_data"] = cur_raw
        st.session_state["config_data"] = cur_cfg
    return changed


# ==============================================================================
# 侧边栏：数据源、算法参数与方案快照
# ==============================================================================
with st.sidebar:
    st.markdown("### 🛠️ 评价系统与参数设置")

    data_source_mode = st.radio(
        "数据源模式",
        ["国电电力基准与全库选指标 (推荐)", "上传自定义 Excel/CSV 工作簿"],
        index=0
    )

    if data_source_mode == "上传自定义 Excel/CSV 工作簿":
        uploaded_file = st.file_uploader("上传 Excel (.xlsx/.xls) 或 CSV", type=["xlsx", "xls", "csv"])
        if uploaded_file is not None:
            try:
                if uploaded_file.name.endswith(".csv"):
                    df_csv = pd.read_csv(uploaded_file)
                    st.session_state["raw_data"], st.session_state["config_data"], msg = UniversalTopsisEngine.parse_any_excel(df_csv)
                else:
                    st.session_state["raw_data"], st.session_state["config_data"], msg = UniversalTopsisEngine.parse_any_excel(uploaded_file)
                st.success(f"✅ {msg}")
            except Exception as e:
                st.error(f"解析文件失败: {e}")

    if st.button("🌟 恢复 18 项黄金推荐默认方案", use_container_width=True):
        r_df, c_df = load_default_data()
        st.session_state["raw_data"] = r_df
        st.session_state["config_data"] = c_df
        st.rerun()

    st.markdown("---")
    st.markdown("#### ⚙️ 算法与缺失值参数")
    epsilon_val = st.slider("防 0 平滑常数 (ε)", 0.0000, 0.0050, 0.0001, 0.0001, format="%.4f")
    impute_label = st.selectbox(
        "缺失值处理策略 (针对非9/9完整指标)",
        ["线性插值 + 前后填充 (linear)", "序列均值填充 (mean)", "填 0 处理 (zero)"]
    )
    impute_code = "linear" if "linear" in impute_label else ("mean" if "mean" in impute_label else "zero")

    chart_theme = st.selectbox(
        "可视化制图风格",
        ["黑白灰出版风 (盲审/论文排版推荐，高辨识度)", "商务学术蓝 (答辩展示推荐)"]
    )

    st.markdown("---")
    st.markdown("#### 📸 多方案对比快照")
    snap_name = st.text_input("方案名称", value=f"方案_{len(st.session_state['snapshots'])+1}")
    if st.button("💾 保存当前方案结果快照", use_container_width=True):
        if "latest_scores" in st.session_state and st.session_state["latest_scores"] is not None:
            st.session_state["snapshots"][snap_name] = {
                "scores": st.session_state["latest_scores"].copy(),
                "n_ind": len(st.session_state["latest_active_inds"]),
                "inds": list(st.session_state["latest_active_inds"]),
            }
            st.success(f"已保存快照【{snap_name}】！")

    if st.session_state["snapshots"]:
        st.caption(f"已存方案: {', '.join(st.session_state['snapshots'].keys())}")
        if st.button("🗑️ 清空方案快照"):
            st.session_state["snapshots"] = {}
            st.rerun()

    st.markdown("---")
    if st.button("💾 保存当前配置到本地工作簿", use_container_width=True):
        try:
            with pd.ExcelWriter(DEFAULT_EXCEL_PATH, engine="openpyxl") as writer:
                st.session_state["raw_data"].to_excel(writer, sheet_name="原始数据", index=False)
                st.session_state["config_data"].to_excel(writer, sheet_name="指标体系与维度配置", index=False)
            st.success("✅ 已保存至 `通用原始输入数据与指标配置.xlsx`！")
        except Exception as e:
            st.error(f"保存失败: {e}")


# ==============================================================================
# 执行核心计算引擎
# ==============================================================================
raw_df = st.session_state["raw_data"]
config_df = st.session_state["config_data"]

calc_error = None
engine_results = None
if not config_df.empty and config_df["是否启用"].astype(bool).any():
    try:
        engine = UniversalTopsisEngine(
            data_df=raw_df,
            config_df=config_df,
            epsilon=epsilon_val,
            impute_method=impute_code,
        )
        engine_results = engine.calculate()
        st.session_state["latest_scores"] = engine_results["df_scores"]
        st.session_state["latest_active_inds"] = engine_results["active_indicators"]
    except Exception as e:
        calc_error = str(e)
        st.session_state["latest_scores"] = None
else:
    calc_error = "当前模型中未启用任何指标，请在 Tab 0 勾选指标加入模型。"
    st.session_state["latest_scores"] = None


# ==============================================================================
# Header 与 KPI 摘要
# ==============================================================================
st.markdown('<div class="main-header">MPACC 论文·全库选指标与熵权-TOPSIS交互工作台</div>', unsafe_allow_html=True)
st.markdown(
    f'<div class="sub-header">默认已载入【18项黄金推荐方案】 · 全库 {len(pool_catalog)} 项可用指标勾选即入模 · '
    f'支持一步剔除与多级维度调参 · 云端分享就绪</div>',
    unsafe_allow_html=True
)

if calc_error:
    st.warning(f"⚠️ {calc_error}")
else:
    scores_df = engine_results["df_scores"]
    weights_df = engine_results["df_weights"]
    dim_summary = engine_results["dim_summary"]
    hierarchy_cols = engine_results["hierarchy_cols"]
    id_col = engine.id_column

    kpi_cols = st.columns(4)
    with kpi_cols[0]:
        st.metric("评价样本/周期", f"{len(raw_df)} 个观测期", f"{raw_df[id_col].min()} ~ {raw_df[id_col].max()}")
    with kpi_cols[1]:
        active_count = len(engine_results["active_indicators"])
        st.metric("当前入模指标数", f"{active_count} 项指标", f"涵盖 {len(dim_summary)} 个一级维度")
    with kpi_cols[2]:
        latest_c = scores_df["相对贴近度 (C值)"].iloc[-1]
        prev_c = scores_df["相对贴近度 (C值)"].iloc[-2] if len(scores_df) > 1 else latest_c
        st.metric(f"最新期 ({scores_df[id_col].iloc[-1]}) 贴近度 Ci", f"{latest_c:.4f}", f"{latest_c - prev_c:+.4f} 较上期")
    with kpi_cols[3]:
        top_ind = weights_df.sort_values(by="指标客观权重 (w_j)", ascending=False).iloc[0]
        st.metric("最高客观权重指标", f"{top_ind['指标名称'][:11]}...", f"权重占比: {top_ind['指标权重占比(%)']}%")


# ==============================================================================
# 6 大功能选项卡
# ==============================================================================
tab0, tab1, tab2, tab3, tab4, tab5 = st.tabs([
    f"🗄️ 0. 全库选指标 (勾选即Push入模)",
    f"📊 1. 检查/去除指标与改数 ({len(st.session_state['config_data'])}项)",
    "⚖️ 2. 熵权赋权与敏感性",
    "📈 3. TOPSIS演进与对比",
    "💼 4. MPACC财务协同验证",
    "📑 5. 论文三线表与导出"
])


# ------------------------------------------------------------------------------
# TAB 0: 全库选指标实验室 (勾选即自动 Push 入模!)
# ------------------------------------------------------------------------------
with tab0:
    st.markdown("### 🗄️ 全库可用指标实验室（勾选即自动 Push 到下一步）")
    if pool_catalog.empty:
        st.warning(f"未找到全量指标库文件 `{POOL_EXCEL_PATH}`。")
    else:
        top_bar1, top_bar2 = st.columns([3, 1])
        with top_bar1:
            st.success(f"✨ **丝滑选指标模式已开启**：在下方搜索并勾选任意指标的【勾选入模】，系统将**立即自动 Push 至下一步模型中**；取消勾选则自动移出！完成后直接点击上方 `📊 1. 检查/去除指标与改数` 标签页即可检查与精修。")
        with top_bar2:
            if st.button("🧹 一键清空已选指标 (从零挑选)", use_container_width=True):
                id_c = "统计年份" if "统计年份" in st.session_state["raw_data"].columns else st.session_state["raw_data"].columns[0]
                st.session_state["raw_data"] = st.session_state["raw_data"][[id_c]].copy()
                st.session_state["config_data"] = pd.DataFrame(columns=["一级维度", "二级维度", "指标名称", "指标属性方向", "是否启用"])
                st.rerun()

        f_col1, f_col2, f_col3 = st.columns([2, 1.3, 1.5])
        with f_col1:
            all_dims = pool_catalog["论文推荐维度"].unique().tolist()
            sel_dims = st.multiselect("按论文维度筛选", all_dims, default=["维度一：新质生产力与技术投入", "维度二：传统生产力对照要素", "维度三：绿色减排成效与碳交易运营"])
        with f_col2:
            min_valid = st.slider("2017-2025 最少有效年数 (默认7=含碳排核心)", min_value=3, max_value=9, value=7)
        with f_col3:
            keyword = st.text_input("关键词检索 (中文名 / 变量名 / 来源表)", placeholder="如: 碳, 研发, 专利, NQPF, 煤...")

        filtered = pool_catalog.copy()
        if sel_dims:
            filtered = filtered[filtered["论文推荐维度"].isin(sel_dims)]
        filtered = filtered[filtered["2017-2025有效年数(满分9)"] >= min_valid]
        if keyword.strip():
            kw = keyword.strip().lower()
            mask = (
                filtered["指标显示名"].astype(str).str.lower().str.contains(kw, na=False)
                | filtered["原始来源表"].astype(str).str.lower().str.contains(kw, na=False)
                | filtered["详细说明与单位"].astype(str).str.lower().str.contains(kw, na=False)
            )
            filtered = filtered[mask]

        current_inds = set(st.session_state["config_data"]["指标名称"].astype(str).tolist()) if not st.session_state["config_data"].empty else set()
        display_pool = filtered[[
            "指标显示名", "论文推荐维度", "二级子类别", "推荐属性方向",
            "2017-2025有效年数(满分9)", "缺失年份", "变异系数(CV)", "原始来源表"
        ]].copy()
        display_pool.insert(0, "勾选入模", display_pool["指标显示名"].apply(lambda x: x in current_inds))

        st.markdown(f"**当前筛选命中 `{len(filtered)}` 项指标** | **模型已入模 `{len(current_inds)}` 项指标**")

        edited_pool = st.data_editor(
            display_pool,
            column_config={
                "勾选入模": st.column_config.CheckboxColumn("勾选入模 (自动Push)", default=False),
                "变异系数(CV)": st.column_config.NumberColumn("变异系数(CV)", format="%.4f"),
            },
            disabled=[c for c in display_pool.columns if c != "勾选入模"],
            use_container_width=True,
            height=360,
            key="pool_auto_push_editor"
        )

        # 自动比对勾选变化：勾选则 Push，取消则移除
        checked_now = set(edited_pool[edited_pool["勾选入模"]]["指标显示名"].tolist())
        visible_set = set(display_pool["指标显示名"].tolist())
        checked_before_visible = current_inds.intersection(visible_set)

        to_add = list(checked_now - checked_before_visible)
        to_remove = list(checked_before_visible - checked_now)

        if to_add or to_remove:
            if push_or_remove_indicators(to_add, to_remove):
                st.rerun()

        # 单指标显微镜预览
        st.markdown("---")
        st.markdown("#### 🔍 单指标 2016–2025 年原始数据趋势显微镜")
        if not filtered.empty:
            preview_ind = st.selectbox("选择任意候选指标查看历年走势与明细：", filtered["指标显示名"].tolist())
            if preview_ind and preview_ind in pool_data.columns:
                p_col1, p_col2 = st.columns([2, 1])
                with p_col1:
                    fig_prev = px.line(
                        pool_data, x="统计年份", y=preview_ind, markers=True,
                        title=f"候选指标趋势预览：{preview_ind}", template="plotly_white"
                    )
                    fig_prev.update_traces(line=dict(color="#1F497D", width=2.5), marker=dict(size=8))
                    fig_prev.update_layout(height=280, margin=dict(l=10, r=10, t=40, b=10))
                    st.plotly_chart(fig_prev, use_container_width=True)
                with p_col2:
                    meta_info = filtered[filtered["指标显示名"] == preview_ind].iloc[0]
                    st.markdown(f"**来源表**：`{meta_info['原始来源表']}`")
                    st.markdown(f"**说明**：{meta_info['详细说明与单位'] or '暂无补充说明'}")
                    st.dataframe(pool_data[["统计年份", preview_ind]], height=200, use_container_width=True, hide_index=True)


# ------------------------------------------------------------------------------
# TAB 1: 检查/去除已选指标与数据中心 (下一步!)
# ------------------------------------------------------------------------------
with tab1:
    st.markdown("### 🗑️ 第一步：快速检查并去除不需要的指标")
    cur_cfg_list = st.session_state["config_data"]["指标名称"].astype(str).tolist() if not st.session_state["config_data"].empty else []
    if cur_cfg_list:
        rm_col1, rm_col2 = st.columns([3, 1])
        with rm_col1:
            to_drop = st.multiselect(
                "在下拉框中点选您想【彻底去除】的指标：",
                options=cur_cfg_list,
                placeholder="点击此处选择要剔除的指标（支持多选）..."
            )
        with rm_col2:
            st.write("")
            st.write("")
            if st.button("❌ 一键彻底去除选中指标", use_container_width=True, type="primary"):
                if to_drop:
                    push_or_remove_indicators([], to_drop)
                    st.success(f"已彻底移除 {len(to_drop)} 项指标！")
                    st.rerun()
                else:
                    st.warning("请先在左侧选择要去除的指标。")
    else:
        st.info("当前模型尚无指标，请前往 Tab 0 勾选指标。")

    st.markdown("---")
    st.markdown("### 🛠️ 第二步：多级指标体系与维度精细编辑")
    st.caption("💡 提示：可直接修改【一级维度】、【二级维度】、切换【指标方向】，或通过【参与计算】复选框临时停用某指标；选中某行按 Delete 键也可删除。")

    _, col_btn2 = st.columns([2, 1])
    with col_btn2:
        b1, b2 = st.columns(2)
        with b1:
            if st.button("➕ 新增指标行"):
                h_cols = engine.hierarchy_cols if (engine_results and not calc_error) else ["一级维度", "二级维度"]
                new_row = {h: "未分类层" for h in h_cols}
                new_row.update({"指标名称": "新指标", "指标属性方向": "正向(+)", "是否启用": True})
                st.session_state["config_data"] = pd.concat([st.session_state["config_data"], pd.DataFrame([new_row])], ignore_index=True)
                st.rerun()
        with b2:
            if st.button("➕ 增加层级列(三/四级)"):
                h_cols = engine.hierarchy_cols if (engine_results and not calc_error) else ["一级维度", "二级维度"]
                st.session_state["config_data"][f"新增层级_{len(h_cols)+1}"] = "细分层"
                st.rerun()

    col_config = {
        "指标名称": st.column_config.TextColumn("指标名称 (匹配数据列)", required=True),
        "指标属性方向": st.column_config.SelectboxColumn("指标方向", options=["正向(+)", "负向(-)"], required=True),
        "是否启用": st.column_config.CheckboxColumn("参与计算", default=True)
    }
    if engine_results and not calc_error:
        for h in engine.hierarchy_cols:
            col_config[h] = st.column_config.TextColumn(f"【{h}】")

    edited_config = st.data_editor(
        st.session_state["config_data"],
        column_config=col_config,
        use_container_width=True,
        num_rows="dynamic",
        key="config_editor_v3"
    )
    if not edited_config.equals(st.session_state["config_data"]):
        st.session_state["config_data"] = edited_config
        st.rerun()

    st.markdown("---")
    st.markdown("### 📋 第三步：原始数据在线微调 (双击即改，图表同步重算)")
    edited_raw = st.data_editor(
        st.session_state["raw_data"],
        use_container_width=True,
        num_rows="dynamic",
        key="raw_editor_v3"
    )
    if not edited_raw.equals(st.session_state["raw_data"]):
        st.session_state["raw_data"] = edited_raw
        st.rerun()


# ------------------------------------------------------------------------------
# TAB 2: 熵权赋权与敏感性分析
# ------------------------------------------------------------------------------
with tab2:
    if engine_results:
        is_bw = "黑白" in chart_theme
        st.markdown("### ⚖️ 熵权法客观赋权与多级维度权重分布")

        col_w1, col_w2 = st.columns([3, 2])
        with col_w1:
            sorted_w = weights_df.sort_values(by="指标客观权重 (w_j)", ascending=True)
            fig_bar = px.bar(
                sorted_w, x="指标权重占比(%)", y="指标名称",
                color=engine.hierarchy_cols[0], orientation="h",
                title="各指标客观权重贡献度排行 (%)", text="指标权重占比(%)",
                color_discrete_sequence=["#111111", "#444444", "#888888", "#bbbbbb"] if is_bw else px.colors.qualitative.Prism
            )
            fig_bar.update_traces(texttemplate='%{text:.2f}%', textposition='outside')
            fig_bar.update_layout(height=480, margin=dict(l=10, r=40, t=40, b=10), template="plotly_white")
            st.plotly_chart(fig_bar, use_container_width=True)

        with col_w2:
            fig_pie = px.pie(
                dim_summary, names=engine.hierarchy_cols[0], values="综合权重", hole=0.45,
                title=f"各大【{engine.hierarchy_cols[0]}】综合权重占比",
                color_discrete_sequence=["#222222", "#666666", "#aaaaaa", "#dddddd"] if is_bw else px.colors.qualitative.Safe
            )
            fig_pie.update_traces(textinfo="percent+label")
            fig_pie.update_layout(height=480, margin=dict(l=10, r=10, t=40, b=10), template="plotly_white")
            st.plotly_chart(fig_pie, use_container_width=True)

        for h_col, summary_df in engine_results["hierarchy_summaries"].items():
            with st.expander(f"查看【{h_col}】聚合权重汇总", expanded=(h_col == engine.hierarchy_cols[0])):
                st.dataframe(summary_df, use_container_width=True)

        st.markdown("#### 📑 全指标信息熵与理想解明细")
        st.dataframe(weights_df, use_container_width=True)


# ------------------------------------------------------------------------------
# TAB 3: TOPSIS 演进与多方案对比
# ------------------------------------------------------------------------------
with tab3:
    if engine_results:
        is_bw = "黑白" in chart_theme
        st.markdown(f"### 📈 TOPSIS 综合贴近度 (Ci) 历年演变 ({'学术黑白高辨识度版' if is_bw else '彩色演示版'})")

        fig_ci = go.Figure()
        fig_ci.add_trace(go.Scatter(
            x=scores_df[id_col], y=scores_df["相对贴近度 (C值)"],
            mode="lines+markers+text", name="当前方案 (Ci)",
            line=dict(color="#000000" if is_bw else "#1f77b4", width=3),
            marker=dict(size=9, symbol="circle", color="#000000" if is_bw else "#1f77b4", line=dict(width=1.5, color="#ffffff")),
            text=[f"{v:.4f}" for v in scores_df["相对贴近度 (C值)"]],
            textposition="top center"
        ))

        snap_styles = [("dash", "square-open", "#d62728"), ("dot", "triangle-up", "#2ca02c"), ("dashdot", "diamond-open", "#9467bd")]
        for idx, (s_name, s_obj) in enumerate(st.session_state["snapshots"].items()):
            s_df = s_obj["scores"]
            dash_t, sym_t, col_t = snap_styles[idx % len(snap_styles)]
            fig_ci.add_trace(go.Scatter(
                x=s_df[id_col], y=s_df["相对贴近度 (C值)"],
                mode="lines+markers", name=f"{s_name} ({s_obj['n_ind']}项指标)",
                line=dict(color="#555555" if is_bw else col_t, width=2, dash=dash_t),
                marker=dict(size=8, symbol=sym_t)
            ))

        if 2021 in scores_df[id_col].values or "2021" in [str(x) for x in scores_df[id_col].values]:
            fig_ci.add_vline(
                x=2021, line_width=1.5, line_dash="dash", line_color="black" if is_bw else "red",
                annotation_text="2021年全国碳市场启动", annotation_position="top left"
            )

        fig_ci.update_layout(
            title="历年 TOPSIS 综合相对贴近度演进曲线与多方案对比",
            xaxis_title=id_col, yaxis_title="综合相对贴近度 (C值)",
            height=420, template="plotly_white", margin=dict(l=20, r=20, t=50, b=20)
        )
        st.plotly_chart(fig_ci, use_container_width=True)

        st.markdown("---")
        dim_cols = [c for c in scores_df.columns if "得分" in c and c != "百分制综合得分"]
        if dim_cols:
            st.markdown("#### 🌿 各一级维度加权子得分演变对比")
            fig_dims = go.Figure()
            bw_dash_list = ["solid", "dash", "dot", "dashdot", "longdash"]
            bw_symbol_list = ["circle", "square-open", "triangle-up", "diamond-open", "cross"]
            color_list = px.colors.qualitative.Bold

            for idx, col in enumerate(dim_cols):
                fig_dims.add_trace(go.Scatter(
                    x=scores_df[id_col], y=scores_df[col], mode="lines+markers",
                    name=col.replace("得分", ""),
                    line=dict(color="#111111" if is_bw else color_list[idx % len(color_list)], width=2.4, dash=bw_dash_list[idx % len(bw_dash_list)] if is_bw else "solid"),
                    marker=dict(size=8.5, symbol=bw_symbol_list[idx % len(bw_symbol_list)] if is_bw else "circle", line=dict(width=1.8, color="#000000"))
                ))
            fig_dims.update_layout(
                title="各大一级维度加权子得分演变对比", xaxis_title=id_col, yaxis_title="维度加权得分",
                height=420, template="plotly_white", legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1)
            )
            st.plotly_chart(fig_dims, use_container_width=True)

        st.markdown("#### 📋 历年正负理想解距离与综合得分明细")
        st.dataframe(scores_df, use_container_width=True)


# ------------------------------------------------------------------------------
# TAB 4: MPACC 财务协同实证验证
# ------------------------------------------------------------------------------
with tab4:
    if engine_results:
        is_bw = "黑白" in chart_theme
        st.markdown("### 💼 综合转型动能与企业微观财务绩效的协同验证 (MPACC 核心证据链)")
        st.info("💡 本模块自动对接主数据库拉取国电电力 **ROE (`F050502B`)**、**经营活动现金流量净额 (`C001000000`)** 和 **营业净利率 (`F051501B`)**，实时检验闭环传导相关性！")

        fin_df = pd.DataFrame({id_col: scores_df[id_col], "Ci": scores_df["相对贴近度 (C值)"]})

        def attach_fin_series(target_code_kw, fallback_name_kw, label):
            for c in raw_df.columns:
                if target_code_kw in str(c) or fallback_name_kw in str(c):
                    fin_df[label] = pd.to_numeric(raw_df[c], errors="coerce").values
                    return True
            if not pool_data.empty:
                for c in pool_data.columns:
                    if target_code_kw in str(c):
                        p_map = pool_data.set_index("统计年份")[c]
                        fin_df[label] = fin_df[id_col].map(p_map).values
                        return True
            return False

        has_roe = attach_fin_series("F050502B", "净资产收益率", "净资产收益率 ROE")
        has_cfo = attach_fin_series("C001000000", "现金", "经营活动现金流量净额")
        has_npm = attach_fin_series("F051501B", "营业净利率", "营业净利率")

        c1, c2, c3 = st.columns(3)
        pairs = [
            (c1, has_roe, "净资产收益率 ROE", "line", "#d62728"),
            (c2, has_cfo, "经营活动现金流量净额", "bar", "#2ca02c"),
            (c3, has_npm, "营业净利率", "line", "#ff7f0e"),
        ]
        for col_ui, ok, title_lbl, kind, color_hex in pairs:
            with col_ui:
                if ok and fin_df[title_lbl].notna().sum() >= 3:
                    fig_f = make_subplots(specs=[[{"secondary_y": True}]])
                    fig_f.add_trace(
                        go.Scatter(x=fin_df[id_col], y=fin_df["Ci"], name="综合得分(Ci)", line=dict(color="black" if is_bw else "#1f77b4", width=2.5), marker=dict(size=7)),
                        secondary_y=False
                    )
                    if kind == "bar":
                        fig_f.add_trace(
                            go.Bar(x=fin_df[id_col], y=fin_df[title_lbl], name=title_lbl, opacity=0.4, marker=dict(color="#666666" if is_bw else color_hex)),
                            secondary_y=True
                        )
                    else:
                        fig_f.add_trace(
                            go.Scatter(x=fin_df[id_col], y=fin_df[title_lbl], name=title_lbl, line=dict(color="black" if is_bw else color_hex, width=2, dash="dash"), marker=dict(size=7, symbol="square-open")),
                            secondary_y=True
                        )
                    fig_f.update_layout(title=f"Ci 与 {title_lbl}", height=340, template="plotly_white", legend=dict(orientation="h", y=-0.2))
                    st.plotly_chart(fig_f, use_container_width=True)

                    valid_pair = fin_df[["Ci", title_lbl]].dropna()
                    p_corr = valid_pair["Ci"].corr(valid_pair[title_lbl], method="pearson")
                    # 使用原生 rank().corr() 计算 Spearman 秩相关，避免云端缺失 scipy 时报错
                    s_corr = valid_pair["Ci"].rank().corr(valid_pair[title_lbl].rank(), method="pearson")
                    st.markdown(f"- **Pearson 相关**: `{p_corr:.4f}` | **Spearman 秩相关**: `{s_corr:.4f}`")
                else:
                    st.info(f"未在当前观测期匹配到 {title_lbl} 数据。")


# ------------------------------------------------------------------------------
# TAB 5: 论文三线表与导出中心
# ------------------------------------------------------------------------------
with tab5:
    if engine_results:
        st.markdown("### 📑 论文第 4/5 章三线表与全量成果导出")

        tables = engine.generate_word_three_line_tables()

        st.markdown("#### 1. 论文第 4 章 [表 4-X] 综合评价指标体系构建表（含来源与属性）")
        chap4_rows = []
        for _, r in weights_df.iterrows():
            ind_n = r["指标名称"]
            src_info = "主数据库/专题重构表"
            if not pool_catalog.empty and ind_n in pool_catalog["指标显示名"].values:
                src_info = pool_catalog[pool_catalog["指标显示名"] == ind_n].iloc[0]["原始来源表"]
            chap4_rows.append({
                "一级维度": r[engine.hierarchy_cols[0]],
                "二级类别": r[engine.hierarchy_cols[1]] if len(engine.hierarchy_cols) > 1 else "-",
                "指标名称": ind_n,
                "指标属性": r["指标属性方向"],
                "数据来源": src_info,
            })
        df_chap4 = pd.DataFrame(chap4_rows)
        st.dataframe(df_chap4, use_container_width=True, hide_index=True)

        col_t1, col_t2 = st.columns(2)
        with col_t1:
            st.markdown("#### 2. 第 5 章 熵权客观权重三线表 (可直接复制进 Word)")
            st.text_area("权重表 Markdown", tables["table_weights_md"], height=230)
        with col_t2:
            st.markdown("#### 3. 第 5 章 TOPSIS 贴近度与排名三线表 (可直接复制进 Word)")
            st.text_area("得分表 Markdown", tables["table_scores_md"], height=230)

        st.markdown("---")
        col_d1, col_d2 = st.columns(2)
        with col_d1:
            export_filename = os.path.join(OUTPUT_DIR, "最新综合评价与计算过程.xlsx")
            if st.button("🚀 生成并保存全套分析 Excel 工作簿到本地"):
                engine.export_full_excel(export_filename)
                st.success(f"已保存至 `{export_filename}`")
        with col_d2:
            buf = io.BytesIO()
            with pd.ExcelWriter(buf, engine="openpyxl") as writer:
                engine_results["df_scores"].to_excel(writer, sheet_name="1_TOPSIS得分排名", index=False)
                engine_results["df_weights"].to_excel(writer, sheet_name="2_熵权与理想解", index=False)
                df_chap4.to_excel(writer, sheet_name="3_第4章指标体系表", index=False)
                raw_df.to_excel(writer, sheet_name="4_原始数据矩阵", index=False)
            st.download_button(
                label="📥 直接下载浏览器打包 Excel 报告",
                data=buf.getvalue(),
                file_name="MPACC_熵权TOPSIS分析报告.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )
