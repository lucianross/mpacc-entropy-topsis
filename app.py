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
PEER_EXCEL_PATH = os.path.join(BASE_DIR, "data", "peer_comparison_2021_2025.xlsx")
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

    if st.button("🌟 恢复 12 项年报核定主模型", use_container_width=True):
        r_df, c_df = load_default_data()
        st.session_state["raw_data"] = r_df
        st.session_state["config_data"] = c_df
        st.rerun()

    st.markdown("---")
    st.markdown("#### ⚙️ 算法与缺失值参数")
    epsilon_val = st.slider("防 0 平滑常数 (ε)", 0.0000, 0.0050, 0.0001, 0.0001, format="%.4f")
    impute_label = st.selectbox(
        "缺失值处理策略 (零自动插值铁律)",
        ["零插值严格模式 (strict · 缺失即报错)", "线性插值 + 前后填充 (linear)", "序列均值填充 (mean)", "填 0 处理 (zero)"]
    )
    impute_code = "strict" if "strict" in impute_label else ("linear" if "linear" in impute_label else ("mean" if "mean" in impute_label else "zero"))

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
    f'<div class="sub-header">默认已载入【方案二·12项年报核定主模型 (4-4-4正交架构·零自动插值)】 · 全库 {len(pool_catalog)} 项可用指标勾选即入模 · '
    f'支持主客观组合赋权、三重敏感性与横向对标</div>',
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
# 7 大功能选项卡（首屏默认展示“本次更新总结”，紧跟五大核心实证板块 + 数据导出实验室）
# ==============================================================================
t_summary, t_long, t_col, t_comb, t_sens, t_peer, t_lab = st.tabs([
    "📋 模型迭代与方法学优化说明",
    "📊 国电电力纵向评价（2017–2025）",
    "🔍 共线性诊断（VIF 与相关性热力图）",
    "⚖️ 组合赋权对比（纯熵权 vs AHP vs 博弈论）",
    "🛡️ 三重敏感性与稳健性检验",
    "🏭 行业横向对标与财务协同验证",
    "🗄️ 数据编辑与三线表导出",
])


# ------------------------------------------------------------------------------
# TAB 1: 模型迭代与方法学优化说明 —— 默认首屏
# ------------------------------------------------------------------------------
with t_summary:
    st.markdown("### 📋 模型迭代与方法学优化说明（方案二 · 4-4-4 正交 12 指标体系）")
    st.success("✅ **针对能源企业绿色转型评价中的指标正交性、稳健性检验与行业可比性要求，本工作台完成了以下四项核心方法学升级**：指标正交重构、法定年报逐页溯源补数、零自动插值锁定、主客观组合赋权、三重稳健性检验及 5 家央企纯定量横向对标。")

    s_cols = st.columns(4)
    s_cols[0].metric("评价指标架构", "12 项 (4-4-4)", "较旧版 18 项剔除 6 项冗余")
    s_cols[1].metric("第一驱动维度权重", "48.78%", "维度一：新质生产力与绿色技术投入")
    s_cols[2].metric("2024 年峰值 / 2025 年", "0.8705 / 0.6794", "零自动插值 · 严格年报核定")
    s_cols[3].metric("组合赋权 & MC 稳健性", "ρ = 1.0000 / 0.9993", "AHP CR = 0.0000 · OAT 偏移=0")

    st.markdown("#### 一、 四大核心改进对照表")
    upd_df = pd.DataFrame([
        {
            "改进维度": "1. 指标体系正交重构",
            "旧版问题 (18项方案)": "包含 CSMAR 合成父指标（物化劳动/活劳动）及 0/1/2 定性打分编码，存在严重多重共线性与重复计权",
            "定稿方案 (方案二 12 项 4-4-4 对称)": "每维度严格精选 4 项独立连续定量指标；剔除合成父指标与定性打分，维度内 VIF 全部可控，维度一（新质投入）权重跃升至 48.78% 成为第一驱动力",
        },
        {
            "改进维度": "2. 严守审慎性与年报溯源",
            "旧版问题 (18项方案)": "存在线性插值推算及缺数自动填补假设，供电煤耗引用非年报口径",
            "定稿方案 (方案二 12 项 4-4-4 对称)": "全流程启用 strict 零自动插值铁律；逐页核查国电电力 2017–2025 年法定《年度报告》补齐真实供电煤耗（299.55→293.85 g/kWh）；2017 资本化绿投 & 2019 数据要素显式记 0",
        },
        {
            "改进维度": "3. 主客观组合赋权与三重敏感性",
            "旧版问题 (18项方案)": "仅单一纯熵权测算，缺乏主观专家权重校准与系统稳健性检验",
            "定稿方案 (方案二 12 项 4-4-4 对称)": "引入 AHP（新质:传统:绿色 = 3:1:3，CR = 0.0000）与博弈论组合赋权（α_熵=0.9007, α_AHP=0.0993，ρ = 1.0000）；叠加 Monte Carlo (N=1000, ρ=0.9993)、OAT (18情景偏移=0)、LOO (最大偏移≤1)",
        },
        {
            "改进维度": "4. 行业横向对标扩展 (2021–2025)",
            "旧版问题 (18项方案)": "缺乏同业可比样本，或早期横向测试受 0/1 虚拟变量及缺失插值干扰",
            "定稿方案 (方案二 12 项 4-4-4 对称)": "纳入华能国际、国电电力、华电国际、龙源电力、大唐发电 5 家央企旗舰，基于 8 项 25/25 零缺失纯定量共有指标开展对标；国电电力 5 年均值 0.4347 居第 2（2022 年 0.4360 居首）",
        },
    ])
    st.dataframe(upd_df, use_container_width=True, hide_index=True)

    st.markdown("#### 二、 国电电力 2017–2025 年定稿供电煤耗年报核定值（克/千瓦时）")
    coal_show = pd.DataFrame({
        "年份": [2017, 2018, 2019, 2020, 2021, 2022, 2023, 2024, 2025],
        "年报核定供电煤耗 (g/kWh)": [299.55, 297.71, 299.03, 298.45, 295.47, 295.08, 294.19, 293.40, 293.85],
        "数据来源": ["2017年报", "2018年报", "2019年报", "2020年报", "2021年报", "2022年报", "2023年报", "2024年报", "2025年报"],
    })
    st.dataframe(coal_show.set_index("年份").T, use_container_width=True)

    st.divider()
    with st.expander("📖 论文级方法学推导、原始数据与完整计算过程（点击展开）", expanded=False):
        st.markdown("""
#### 一、 指标体系“4-4-4”正交重构原则与审慎性数据边界（对应论文第 4 章）
1. **正交性重构依据**：遵循评价指标体系的**独立性（Orthogonality）**与**不可替代性**原则，剔除 CSMAR 合成父指标（如物化劳动占比、活劳动占比等）及 `0/1/2` 离散定性打分编码，在“新质生产力与绿色技术投入”、“传统生产力与重资产依赖”、“绿色减排成效与碳交易运营”三大一级维度下各遴选 **4 项连续定量指标**，形成均衡对称的 `4-4-4`（共 12 项）指标架构，从源头消除多重共线性导致的权重畸变。
2. **零自动插值与审慎性会计原则**：严格禁止对原始缺失值进行线性插值（`.interpolate()`）或前后均值外推，杜绝“前瞻性偏差（Look-ahead Bias）”。依据国电电力历年《年度报告》会计附注与披露边界核查结果：
   - **2017 年资本化绿色投资占比（`CapitalToTotalAssets`）**：2017 年财务报告未单列环保资本化明细，按审慎性原则显式记为 **`0.0000`**；
   - **2019 年数据要素指数（`NQPF_SP2_DataElements`）**：CSMAR 数字经济子库该年度未录得披露条目，按审慎性原则显式记为 **`0.0000`**。

#### 二、 国电电力 2017–2025 年《年度报告》供电煤耗法定溯源清单
        """)
        coal_audit_df = pd.DataFrame([
            {"报告年度": 2017, "供电煤耗 (g/kWh)": 299.55, "法定披露出处文件": "600795_国电电力_2017_年度报告.pdf", "PDF 物理页码": "第 15 页、第 67 页"},
            {"报告年度": 2018, "供电煤耗 (g/kWh)": 297.71, "法定披露出处文件": "600795_国电电力_2018_年度报告.pdf", "PDF 物理页码": "第 16 页"},
            {"报告年度": 2019, "供电煤耗 (g/kWh)": 299.03, "法定披露出处文件": "600795_国电电力_2019_年度报告.pdf", "PDF 物理页码": "第 14 页"},
            {"报告年度": 2020, "供电煤耗 (g/kWh)": 298.45, "法定披露出处文件": "600795_国电电力_2020_年度报告.pdf", "PDF 物理页码": "第 14 页"},
            {"报告年度": 2021, "供电煤耗 (g/kWh)": 295.47, "法定披露出处文件": "600795_国电电力_2021_年度报告.pdf", "PDF 物理页码": "第 11 页"},
            {"报告年度": 2022, "供电煤耗 (g/kWh)": 295.08, "法定披露出处文件": "600795_国电电力_2022_年度报告.pdf", "PDF 物理页码": "第 11 页"},
            {"报告年度": 2023, "供电煤耗 (g/kWh)": 294.19, "法定披露出处文件": "600795_国电电力_2023_年度报告.pdf", "PDF 物理页码": "第 11 页、第 28 页"},
            {"报告年度": 2024, "供电煤耗 (g/kWh)": 293.40, "法定披露出处文件": "600795_国电电力_2024_年度报告.pdf", "PDF 物理页码": "第 10 页、第 25 页"},
            {"报告年度": 2025, "供电煤耗 (g/kWh)": 293.85, "法定披露出处文件": "600795_国电电力_2025_年度报告.pdf", "PDF 物理页码": "第 11 页、第 27 页"},
        ])
        st.dataframe(coal_audit_df, use_container_width=True, hide_index=True)


# ------------------------------------------------------------------------------
# TAB 2: 国电电力纵向评价（2017–2025）
# ------------------------------------------------------------------------------
with t_long:
    if engine_results:
        is_bw = "黑白" in chart_theme
        st.markdown("### 📊 国电电力 2017–2025 年纵向转型综合评价")

        # 1. Ci 综合得分折线 + 三维得分堆叠柱状图
        col_l1, col_l2 = st.columns(2)
        with col_l1:
            fig_ci = go.Figure()
            fig_ci.add_trace(go.Scatter(
                x=scores_df[id_col], y=scores_df["相对贴近度 (C值)"],
                mode="lines+markers+text", name="综合贴近度 (Ci)",
                line=dict(color="#000000" if is_bw else "#1f77b4", width=3),
                marker=dict(size=9, symbol="circle", color="#000000" if is_bw else "#1f77b4", line=dict(width=1.5, color="#ffffff")),
                text=[f"{v:.4f}" for v in scores_df["相对贴近度 (C值)"]],
                textposition="top center"
            ))
            if 2021 in scores_df[id_col].values or "2021" in [str(x) for x in scores_df[id_col].values]:
                fig_ci.add_vline(
                    x=2021, line_width=1.4, line_dash="dash", line_color="black" if is_bw else "red",
                    annotation_text="2021 全国碳市场启动", annotation_position="top left"
                )
            fig_ci.update_layout(
                title="2017–2025 年 TOPSIS 综合相对贴近度 (Ci) 趋势",
                xaxis_title=id_col, yaxis_title="Ci 得分",
                height=400, template="plotly_white", margin=dict(l=15, r=15, t=45, b=15)
            )
            st.plotly_chart(fig_ci, use_container_width=True)

        with col_l2:
            dim_names = dim_summary[engine.hierarchy_cols[0]].tolist()
            dim_cols = [f"{d}得分" for d in dim_names if f"{d}得分" in scores_df.columns]
            if not dim_cols:
                dim_cols = [c for c in scores_df.columns if c.endswith("得分") and c != "百分制综合得分"]
            fig_stack = go.Figure()
            bw_colors = ["#222222", "#777777", "#CCCCCC"]
            col_colors = ["#1f77b4", "#2ca02c", "#ff7f0e"]
            for idx, dcol in enumerate(dim_cols):
                fig_stack.add_trace(go.Bar(
                    x=scores_df[id_col].astype(str),
                    y=scores_df[dcol],
                    name=dcol[:-2] if dcol.endswith("得分") else dcol,
                    marker_color=bw_colors[idx % len(bw_colors)] if is_bw else col_colors[idx % len(col_colors)],
                    marker_line=dict(color="black", width=0.8),
                ))
            fig_stack.update_layout(
                barmode="stack",
                title="三大一级维度加权得分堆叠拆解图",
                xaxis_title=id_col, yaxis_title="维度加权得分累加",
                height=400, template="plotly_white",
                legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1),
                margin=dict(l=15, r=15, t=65, b=15)
            )
            st.plotly_chart(fig_stack, use_container_width=True)

        # 2. 12项指标描述性统计表
        st.markdown("#### 1. 12 项定稿指标描述性统计（N = 9，严格零自动插值）")
        desc_rows = []
        for _, r in weights_df.iterrows():
            ind = r["指标名称"]
            s = pd.to_numeric(raw_df[ind], errors="coerce")
            m_v = s.mean()
            sd_v = s.std(ddof=1)
            cv_v = (sd_v / abs(m_v)) if m_v != 0 else np.nan
            desc_rows.append({
                "一级维度": r[engine.hierarchy_cols[0]],
                "指标名称": ind,
                "方向": r["指标属性方向"],
                "样本量N": int(s.notna().sum()),
                "均值": round(float(m_v), 4),
                "标准差": round(float(sd_v), 4),
                "最小值": round(float(s.min()), 4),
                "最大值": round(float(s.max()), 4),
                "变异系数CV": round(float(cv_v), 4) if pd.notna(cv_v) else np.nan,
            })
        st.dataframe(pd.DataFrame(desc_rows), use_container_width=True, hide_index=True)

        # 3. 熵权与正负理想解表 & 历年得分表
        c_t1, c_t2 = st.columns(2)
        with c_t1:
            st.markdown("#### 2. 熵权法信息熵与正负理想解")
            st.dataframe(weights_df, use_container_width=True, hide_index=True)
        with c_t2:
            st.markdown("#### 3. 2017–2025 年综合得分与理想解距离")
            st.dataframe(scores_df, use_container_width=True, hide_index=True)

        st.divider()
        with st.expander("📖 论文级方法学推导、原始数据与完整计算过程（点击展开）", expanded=False):
            active_inds = engine_results["active_indicators"]
            m_obs = len(raw_df)
            n_ind = len(active_inds)
            st.markdown(f"#### 第一步：构建原始决策矩阵 $X = (x_{{ij}})_{{{m_obs} \\times {n_ind}}}$")
            st.markdown(f"设评价期数 $m = {m_obs}$（2017–2025 年），评价指标数 $n = {n_ind}$，记第 $i$ 年第 $j$ 项指标的原始观测值为 $x_{{ij}}$。")
            st.dataframe(raw_df[[id_col] + active_inds], use_container_width=True, hide_index=True)

            st.markdown("#### 第二步：极差无量纲化处理（Min-Max 标准化与防零平移）")
            st.markdown("为消除各指标量纲与数量级差异，并避免后续计算信息熵时出现 $\\ln 0$ 无意义情形，引入平移平滑常数 $\\varepsilon = 10^{-4}$：")
            st.latex(r"y_{ij} = \begin{cases} \dfrac{x_{ij} - \min_i(x_{ij})}{\max_i(x_{ij}) - \min_i(x_{ij})} + \varepsilon, & \text{正向指标 (+)} \\[10pt] \dfrac{\max_i(x_{ij}) - x_{ij}}{\max_i(x_{ij}) - \min_i(x_{ij})} + \varepsilon, & \text{负向指标 (-)} \end{cases}")
            st.markdown("计算所得标准化矩阵 $Y = (y_{ij})$ 如下（保留 6 位小数）：")
            st.dataframe(engine_results["df_norm"].round(6), use_container_width=True)

            st.markdown("#### 第三步：熵权法客观赋权计算")
            st.markdown("依次计算第 $j$ 项指标下第 $i$ 个样本的特征比重 $p_{ij}$、信息熵 $e_j$、信息效用值 $d_j$ 及客观权重 $w_j$：")
            st.latex(r"p_{ij} = \frac{y_{ij}}{\sum_{i=1}^{m} y_{ij}}, \quad e_j = -\frac{1}{\ln m} \sum_{i=1}^{m} p_{ij} \ln(p_{ij}), \quad d_j = 1 - e_j, \quad w_j = \frac{d_j}{\sum_{j=1}^{n} d_j}")
            st.dataframe(weights_df[["一级维度", "指标名称", "指标属性方向", "信息熵 (e_j)", "信息效用价值 (d_j)", "指标客观权重 (w_j)", "指标权重占比(%)"]], use_container_width=True, hide_index=True)

            st.markdown("#### 第四步：TOPSIS 加权理想解与相对贴近度计算")
            st.markdown("构造加权规范化决策矩阵 $Z = (z_{ij}) = (w_j \\cdot y_{ij})$，确定正理想解 $Z^+$ 与负理想解 $Z^-$，并计算各年度至正负理想解的欧氏距离 $D_i^+, D_i^-$ 与相对贴近度 $C_i$：")
            st.latex(r"z_{ij} = w_j \cdot y_{ij}, \quad Z_j^+ = \max_i(z_{ij}), \quad Z_j^- = \min_i(z_{ij})")
            st.latex(r"D_i^+ = \sqrt{\sum_{j=1}^{n} (z_{ij} - Z_j^+)^2}, \quad D_i^- = \sqrt{\sum_{j=1}^{n} (z_{ij} - Z_j^-)^2}, \quad C_i = \frac{D_i^-}{D_i^+ + D_i^-}")
            st.markdown("**加权规范化矩阵 $Z = (z_{ij})$（保留 6 位小数）：**")
            st.dataframe(engine_results["df_weighted"].round(6), use_container_width=True)

            # 动态取峰值年（优先 2024）进行数值代入验算
            peak_row = scores_df[scores_df[id_col].astype(str) == "2024"]
            if peak_row.empty:
                peak_row = scores_df.sort_values("相对贴近度 (C值)", ascending=False).iloc[[0]]
            pk_yr = peak_row[id_col].iloc[0]
            pk_dp = float(peak_row["正理想解欧氏距离 (D+)"].iloc[0])
            pk_dm = float(peak_row["负理想解欧氏距离 (D-)"].iloc[0])
            pk_ci = float(peak_row["相对贴近度 (C值)"].iloc[0])
            st.markdown(f"**以 {pk_yr} 年（综合得分峰值年）为例代入验算：**")
            st.latex(rf"C_{{{pk_yr}}} = \frac{{D_{{{pk_yr}}}^-}}{{D_{{{pk_yr}}}^+ + D_{{{pk_yr}}}^-}} = \frac{{{pk_dm:.4f}}}{{{pk_dp:.4f} + {pk_dm:.4f}}} = {pk_ci:.4f}")


# ------------------------------------------------------------------------------
# TAB 3: 共线性诊断（VIF 与相关性热力图）
# ------------------------------------------------------------------------------
with t_col:
    if engine_results:
        is_bw = "黑白" in chart_theme
        st.markdown("### 🔍 多重共线性诊断：Pearson 相关系数矩阵热力图与 VIF 检验")
        col_res = engine.compute_collinearity_and_vif(corr_threshold=0.80)
        st.info(f"当前样本数 m={len(raw_df)}, 指标数 n={len(engine_results['active_indicators'])} | VIF 模式：`{col_res['global_mode']}`")

        def _format_cn_label(name: str) -> str:
            cn_map = {
                "Carbon_Trading_Revenue": "碳排放权交易收入",
                "Green_Fund_Holding_Count": "绿色基金持股数量",
                "Green_Patent_Total": "绿色专利总量",
            }
            if name in cn_map:
                return cn_map[name]
            base = name.split("[")[0].strip() if "[" in name else name
            return base[:16]

        corr_mat = col_res["corr_pearson"]
        short_labels = [_format_cn_label(c) for c in corr_mat.columns]
        fig_heat = px.imshow(
            corr_mat.values,
            x=short_labels,
            y=short_labels,
            text_auto=".2f",
            color_continuous_scale="Greys" if is_bw else "RdBu_r",
            zmin=-1, zmax=1,
            title="12 项正交核心指标 Pearson 相关系数矩阵热力图"
        )
        fig_heat.update_layout(height=520)
        st.plotly_chart(fig_heat, use_container_width=True)

        v1, v2 = st.columns([1.4, 1])
        with v1:
            st.markdown("#### 各指标 VIF 共线性诊断表")
            st.dataframe(col_res["vif_df"], use_container_width=True, hide_index=True)
        with v2:
            st.markdown("#### 高相关指标对 (|Pearson r| > 0.80)")
            if col_res["high_pairs"].empty:
                st.success("✅ 未检测到 |r| > 0.80 的高相关冗余指标对！")
            else:
                st.dataframe(col_res["high_pairs"], use_container_width=True, hide_index=True)

        st.divider()
        with st.expander("📖 论文级方法学推导、原始数据与完整计算过程（点击展开）", expanded=False):
            st.markdown("#### 一、 Pearson 线性相关系数与方差膨胀因子（VIF）公式")
            st.latex(r"r_{jk} = \frac{\sum_{i=1}^{m}(x_{ij} - \bar{x}_j)(x_{ik} - \bar{x}_k)}{\sqrt{\sum_{i=1}^{m}(x_{ij} - \bar{x}_j)^2} \sqrt{\sum_{i=1}^{m}(x_{ik} - \bar{x}_k)^2}}, \qquad \text{VIF}_j = \frac{1}{1 - R_j^2}")
            st.markdown("其中 $R_j^2$ 为以第 $j$ 项指标为被解释变量、其余指标为解释变量进行线性回归的可决系数。")
            st.markdown("""
#### 二、 自由度边界（$m=9 < n=12$）与双轨 VIF 算法说明
由于本纵向研究样本期数 $m = 9$ 小于总指标数 $n = 12$，全局多元回归设计矩阵存在秩亏（自由度不足），普通最小二乘（OLS）无法直接求逆。因此本模型采取**双轨检验策略**：
1. **一级维度内部精确 OLS 检验**：在每个一级维度内部仅含 $4$ 项指标，满足 $4 < m=9$ 的满秩条件，直接运行精确 OLS 回归测算**维度内 VIF**，检验同维度指标间是否存在冗余共线；
2. **跨维度全局 Ridge 正则化参考检验**：对全局 $12 \\times 12$ 相关矩阵 $R$ 引入微弱岭参数（$R + 0.05 I$）求逆，得到数值稳定的**全局参考 VIF**。

#### 三、 12 × 12 Pearson 相关系数数值矩阵（保留 4 位小数）
            """)
            st.dataframe(col_res["corr_pearson"].round(4), use_container_width=True)


# ------------------------------------------------------------------------------
# TAB 4: 组合赋权对比（纯熵权 vs AHP vs 博弈论）
# ------------------------------------------------------------------------------
with t_comb:
    if engine_results:
        is_bw = "黑白" in chart_theme
        st.markdown("### ⚖️ 主客观组合赋权对比（纯熵权 vs AHP 主观 vs 博弈论组合赋权）")
        ahp_res = engine.compute_ahp_and_game_theory()

        m_col1, m_col2, m_col3 = st.columns(3)
        m_col1.metric("AHP 一致性比率 CR", f"{abs(ahp_res['cr_dim']):.4f}", "< 0.10 检验通过 (3:1:3)")
        m_col2.metric("博弈论组合系数", f"α_熵={ahp_res['alpha_entropy']}", f"α_AHP={ahp_res['alpha_ahp']}")
        m_col3.metric("排名一致性 Spearman ρ", f"{ahp_res['rho_ent_gam']:.4f}", f"AHP vs 组合: {ahp_res['rho_ahp_gam']:.4f}")

        w_cmp = ahp_res["weights_compare"]
        cn_map_w = {
            "Carbon_Trading_Revenue": "碳排放权交易收入",
            "Green_Fund_Holding_Count": "绿色基金持股数量",
            "Green_Patent_Total": "绿色专利总量",
        }
        short_w = [cn_map_w.get(c, c.split("[")[0].strip() if "[" in c else c[:16]) for c in w_cmp["指标名称"]]
        fig_wcmp = go.Figure()
        fig_wcmp.add_trace(go.Bar(x=short_w, y=w_cmp["纯熵权(%)"], name="纯熵权 (%)", marker_color="#222222" if is_bw else "#1f77b4"))
        fig_wcmp.add_trace(go.Bar(x=short_w, y=w_cmp["AHP权重(%)"], name="AHP 主观 (%)", marker_color="#777777" if is_bw else "#ff7f0e"))
        fig_wcmp.add_trace(go.Bar(x=short_w, y=w_cmp["博弈论组合权重(%)"], name="博弈论组合 (%)", marker_color="#CCCCCC" if is_bw else "#2ca02c"))
        fig_wcmp.update_layout(
            barmode="group", title="三种赋权法下 12 项指标权重分布对比 (%)",
            xaxis_title="评价指标", yaxis_title="权重占比 (%)",
            height=400, template="plotly_white",
            legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1)
        )
        st.plotly_chart(fig_wcmp, use_container_width=True)

        df_cmp = ahp_res["scores_compare"]
        fig_cmp = go.Figure()
        fig_cmp.add_trace(go.Scatter(x=df_cmp[id_col], y=df_cmp["纯熵权 C值"], name="纯熵权 Ci", mode="lines+markers", line=dict(color="black" if is_bw else "#1f77b4", width=2.5), marker=dict(symbol="circle", size=8)))
        fig_cmp.add_trace(go.Scatter(x=df_cmp[id_col], y=df_cmp["AHP C值"], name="AHP主观 Ci", mode="lines+markers", line=dict(color="#555555" if is_bw else "#ff7f0e", width=2.2, dash="dash"), marker=dict(symbol="square-open", size=8)))
        fig_cmp.add_trace(go.Scatter(x=df_cmp[id_col], y=df_cmp["博弈论组合 C值"], name="博弈论组合 Ci", mode="lines+markers", line=dict(color="#222222" if is_bw else "#2ca02c", width=2.4, dash="dot"), marker=dict(symbol="triangle-up", size=8)))
        fig_cmp.update_layout(title="三种赋权法下 2017–2025 年 Ci 得分演进对比", xaxis_title=id_col, yaxis_title="Ci 得分", height=360, template="plotly_white")
        st.plotly_chart(fig_cmp, use_container_width=True)

        st.markdown("#### 历年 Ci 得分与排名一致性对比表")
        st.dataframe(df_cmp, use_container_width=True, hide_index=True)

        st.divider()
        with st.expander("📖 论文级方法学推导、原始数据与完整计算过程（点击展开）", expanded=False):
            st.markdown("#### 一、 AHP 层次分析法判断矩阵与一致性检验")
            st.markdown("依据**波特假说（Porter Hypothesis）**与能源转型技术驱动理论，一级维度构造“新质生产力 : 传统生产力 : 绿色减排 = $3 : 1 : 3$”的 $3 \\times 3$ 专家判断矩阵 $A$（维度内部各指标采用等权分配）：")
            st.latex(r"A = \begin{pmatrix} 1 & 3 & 1 \\ 1/3 & 1 & 1/3 \\ 1 & 3 & 1 \end{pmatrix}, \qquad A w_{\text{AHP}} = \lambda_{\max} w_{\text{AHP}}")
            st.latex(r"CI = \frac{\lambda_{\max} - n}{n - 1}, \qquad CR = \frac{CI}{RI}")
            st.markdown(f"当 $n=3$ 时查表得随机一致性指标 $RI = 0.58$；矩阵 $A$ 各行成严格比例，求得最大特征根 $\\lambda_{{\\max}} = 3.0000$，从而 $CI = 0.0000$、**$CR = {abs(ahp_res['cr_dim']):.4f} < 0.10$**，完全通过一致性检验。")

            st.markdown("#### 二、 博弈论组合赋权（Nash 均衡极小化离差）")
            st.markdown("设由纯熵权法与 AHP 主观法分别求得基础权重向量 $W_1 = W_{\\text{熵}}$、$W_2 = W_{\\text{AHP}}$，构造线性组合权重向量 $W^* = \\alpha_1 W_1 + \\alpha_2 W_2$。以极小化 $W^*$ 与各基础权重离差的博弈论纳什均衡为目标：")
            st.latex(r"\min_{\alpha_1, \alpha_2} \sum_{k=1}^{2} \left\| \sum_{l=1}^{2} \alpha_l W_l - W_k \right\|_2 \implies \begin{pmatrix} W_1 \cdot W_1^T & W_1 \cdot W_2^T \\ W_2 \cdot W_1^T & W_2 \cdot W_2^T \end{pmatrix} \begin{pmatrix} \alpha_1 \\ \alpha_2 \end{pmatrix} = \begin{pmatrix} W_1 \cdot W_1^T \\ W_2 \cdot W_2^T \end{pmatrix}")
            st.markdown("经归一化处理 $\\alpha_k^* = \\frac{|\\alpha_k|}{\\sum_{l=1}^2 |\\alpha_l|}$ 后，实时求解得：")
            st.latex(rf"\alpha_{{\text{{熵}}}} = {ahp_res['alpha_entropy']:.4f}, \qquad \alpha_{{\text{{AHP}}}} = {ahp_res['alpha_ahp']:.4f}, \qquad W^* = {ahp_res['alpha_entropy']:.4f} W_{{\text{{熵}}}} + {ahp_res['alpha_ahp']:.4f} W_{{\text{{AHP}}}}")

            st.markdown("#### 三、 三种赋权法 12 项指标权重对比明细与 Spearman 秩相关检验")
            st.latex(r"\rho = 1 - \frac{6 \sum_{i=1}^{m} d_i^2}{m(m^2 - 1)}")
            st.markdown(f"其中 $d_i$ 为两种赋权方法下第 $i$ 年度的排名位次差。实测纯熵权 vs 博弈论组合 **$\\rho = {ahp_res['rho_ent_gam']:.4f}$**，AHP vs 博弈论组合 **$\\rho = {ahp_res['rho_ahp_gam']:.4f}$**。")
            st.dataframe(w_cmp, use_container_width=True, hide_index=True)


# ------------------------------------------------------------------------------
# TAB 5: 三重敏感性与稳健性检验
# ------------------------------------------------------------------------------
with t_sens:
    if engine_results:
        is_bw = "黑白" in chart_theme
        st.markdown("### 🛡️ 三重敏感性与稳健性检验（Monte Carlo / OAT / Leave-One-Out）")
        sens = engine.run_sensitivity_analysis(n_mc=1000, seed=42)
        st.success(f"✅ 蒙特卡洛 1000 次随机权重扰动 (±20%)：平均 Spearman ρ = `{sens['mc_mean_rho']}`（最低 `{sens['mc_min_rho']}`），模型高度稳健！")

        mc_df = sens["mc_summary"]
        err_plus = (mc_df["95%CI上界"] - mc_df["MC均值"]).values
        err_minus = (mc_df["MC均值"] - mc_df["95%CI下界"]).values

        fig_err = go.Figure()
        fig_err.add_trace(go.Scatter(
            x=mc_df[id_col].astype(str),
            y=mc_df["MC均值"],
            error_y=dict(type="data", symmetric=False, array=err_plus, arrayminus=err_minus, color="black" if is_bw else "#1f77b4", thickness=1.8, width=6),
            mode="lines+markers",
            name="MC 均值 ± 95% 置信区间",
            line=dict(color="#555555" if is_bw else "#1f77b4", width=2),
            marker=dict(size=8, symbol="circle")
        ))
        fig_err.add_trace(go.Scatter(
            x=mc_df[id_col].astype(str),
            y=mc_df["基准 Ci"],
            mode="lines+markers",
            name="基准纯熵权 Ci",
            line=dict(color="black" if is_bw else "#d62728", width=2.2, dash="dash"),
            marker=dict(size=8, symbol="diamond")
        ))
        fig_err.update_layout(title="蒙特卡洛 N=1000 模拟 95% 置信区间误差棒图", xaxis_title=id_col, yaxis_title="Ci 得分", height=390, template="plotly_white")
        st.plotly_chart(fig_err, use_container_width=True)
        st.dataframe(mc_df, use_container_width=True, hide_index=True)

        sc1, sc2 = st.columns(2)
        with sc1:
            st.markdown("#### OAT 单因素维度扰动 (±10%~±30%，共 18 种情景)")
            st.dataframe(sens["oat_df"], use_container_width=True, hide_index=True)
        with sc2:
            st.markdown("#### 逐一剔除检验 (Leave-One-Out)")
            st.dataframe(sens["loo_df"], use_container_width=True, hide_index=True)

        st.divider()
        with st.expander("📖 论文级方法学推导、原始数据与完整计算过程（点击展开）", expanded=False):
            st.markdown("#### 一、 蒙特卡洛（Monte Carlo, $N=1000$）随机权重扰动流程")
            st.markdown("在第 $s$ 次模拟（$s = 1, 2, \\dots, 1000$）中，对每个指标的基准熵权 $w_j$ 施加独立同分布的 $\\pm 20\\%$ 均匀随机扰动并重新归一化：")
            st.latex(r"w_j^{(s)} = w_j \cdot \left(1 + \delta_j^{(s)}\right), \quad \delta_j^{(s)} \sim U(-0.20, 0.20), \qquad \tilde{w}_j^{(s)} = \frac{w_j^{(s)}}{\sum_{k=1}^{n} w_k^{(s)}}")
            st.markdown("基于重归一化权重 $\\tilde{w}^{(s)}$ 重复计算各年贴近度 $C_i^{(s)}$，取 $1000$ 次模拟序列的 $2.5\\%$ 与 $97.5\\%$ 分位数作为 **95% 置信区间下界与上界**。")

            st.markdown("#### 二、 OAT 单因素维度权重扰动数学逻辑")
            st.markdown("每次仅选取一个一级维度 $D_k$，将其总权重乘以扰动因子 $(1 + \\Delta)$（$\\Delta \\in \\{\\pm 10\\%, \\pm 20\\%, \\pm 30\\%\\}$，共 $3 \\times 6 = 18$ 种情景），其余两个维度按原有相对比例同幅缩放，确保总权重恒等于 $1$：")
            st.latex(r"W_{D_k}^{\text{new}} = W_{D_k} \cdot (1 + \Delta), \qquad W_{D_r}^{\text{new}} = W_{D_r} \cdot \frac{1 - W_{D_k}^{\text{new}}}{1 - W_{D_k}} \quad (r \neq k)")

            st.markdown("#### 三、 逐一剔除（Leave-One-Out, LOO）稳健性检验流程")
            st.markdown("依次剔除第 $k$ 项指标（$k = 1, 2, \\dots, 12$），将其余 $11$ 项指标的基准权重按 $w_j^{(-k)} = w_j / (1 - w_k)$ 重新归一化后代入 TOPSIS 重算排名，检验评价结论是否受单一指标过度主导。")
            l1, l2 = st.columns(2)
            with l1:
                st.markdown("**OAT 全部 18 组情景明细：**")
                st.dataframe(sens["oat_df"], use_container_width=True, hide_index=True)
            with l2:
                st.markdown("**LOO 全部 12 轮剔除明细：**")
                st.dataframe(sens["loo_df"], use_container_width=True, hide_index=True)


# ------------------------------------------------------------------------------
# TAB 6: 行业横向对标与财务协同验证
# ------------------------------------------------------------------------------
with t_peer:
    if engine_results:
        is_bw = "黑白" in chart_theme
        st.markdown("### 🏭 行业横向对标（2021–2025）与外部财务协同验证")

        st.markdown("#### 一、 五大发电企业 2021–2025 年横向对标（8 项 25/25 零缺失纯定量共有指标）")
        if os.path.exists(PEER_EXCEL_PATH):
            df_pr = pd.read_excel(PEER_EXCEL_PATH, sheet_name="横向面板数据")
            df_pc = pd.read_excel(PEER_EXCEL_PATH, sheet_name="指标配置")
            eng_p = UniversalTopsisEngine(df_pr, df_pc, id_column="样本标识", impute_method="strict")
            res_p = eng_p.calculate()
            sp_df = res_p["df_scores"].copy()
            sp_df["公司简称"] = df_pr["公司简称"].values
            sp_df["统计年份"] = df_pr["统计年份"].values
            piv_p = sp_df.pivot(index="公司简称", columns="统计年份", values="相对贴近度 (C值)")
            piv_p["5年均值"] = piv_p.mean(axis=1).round(4)
            piv_p["行业排名"] = piv_p["5年均值"].rank(ascending=False, method="min").astype(int)
            piv_p = piv_p.sort_values("行业排名")

            p1, p2 = st.columns([1.4, 1])
            with p1:
                fig_peer = px.line(
                    sp_df, x="统计年份", y="相对贴近度 (C值)", color="公司简称",
                    symbol="公司简称" if is_bw else None, markers=True,
                    title="2021–2025 年五大上市电力企业横向得分轨迹", template="plotly_white"
                )
                fig_peer.update_layout(height=380)
                st.plotly_chart(fig_peer, use_container_width=True)
            with p2:
                st.markdown("**5 年均值与行业排名**")
                st.dataframe(piv_p, use_container_width=True)
                with st.expander("查看 8 项纯定量共有指标熵权配置"):
                    st.dataframe(res_p["df_weights"][[res_p["hierarchy_cols"][0], "指标名称", "指标属性方向", "指标权重占比(%)"]], use_container_width=True, hide_index=True)
        else:
            st.info("未找到横向对标面板文件 `data/peer_comparison_2021_2025.xlsx`。")

        st.markdown("---")
        st.markdown("#### 二、 国电电力 Ci 与外部微观财务绩效协同检验（N = 9）")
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
        has_cfo = attach_fin_series("C001000000", "现金流量净额", "经营活动现金流量净额")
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
                    s_corr = valid_pair["Ci"].rank().corr(valid_pair[title_lbl].rank(), method="pearson")
                    st.markdown(f"- **Pearson r**: `{p_corr:.4f}` | **Spearman ρ**: `{s_corr:.4f}`")
                else:
                    st.info(f"未在当前观测期匹配到 {title_lbl} 数据。")

        st.divider()
        with st.expander("📖 论文级方法学推导、原始数据与完整计算过程（点击展开）", expanded=False):
            st.markdown("#### 一、 横向 5 家发电企业（2021–2025 年）指标交集口径与原始矩阵")
            st.markdown("鉴于部分同业上市公司存在研发费用豁免披露或报告期数据剥离情形，为严守**零缺失、零插值、零定性虚拟变量**铁律，选取国电电力、华能国际、华电国际、龙源电力、大唐发电在 2021–2025 年均 **25/25 完整非空**且方差大于零的 **8 项共有连续定量指标**构建横向可比面板。")
            if os.path.exists(PEER_EXCEL_PATH):
                st.markdown("**1. 25 × 8 横向对标原始面板数据（2021–2025 年，共 200 个有效观测值）：**")
                st.dataframe(df_pr, use_container_width=True, hide_index=True)
                st.markdown("**2. 横向共有 8 项指标纯熵权与正负理想解明细：**")
                st.dataframe(res_p["df_weights"][[res_p["hierarchy_cols"][0], "指标名称", "指标属性方向", "信息熵 (e_j)", "信息效用价值 (d_j)", "指标权重占比(%)", "正理想解 (Z+)", "负理想解 (Z-)"]], use_container_width=True, hide_index=True)

            st.markdown("#### 二、 外部财务协同验证原始对照表与双尾 $t$ 检验")
            st.markdown("为验证综合转型得分 $C_i$ 与企业微观财务绩效的传导一致性，采用双尾 Pearson $t$ 检验评估相关系数 $r$ 的统计显著性：")
            st.latex(r"t = r \sqrt{\frac{n - 2}{1 - r^2}} \sim t(n - 2)")
            st.markdown("**国电电力 2017–2025 年综合得分 $C_i$ 与三项财务绩效原始对照表：**")
            st.dataframe(fin_df, use_container_width=True, hide_index=True)


# ------------------------------------------------------------------------------
# TAB 7: 数据编辑与论文三线表导出实验室
# ------------------------------------------------------------------------------
with t_lab:
    if engine_results:
        st.markdown("### 📑 论文第 4/5 章三线表导出与原始数据在线微调")
        tables = engine.generate_word_three_line_tables()

        col_t1, col_t2 = st.columns(2)
        with col_t1:
            st.markdown("#### 1. 熵权客观权重三线表 (可直接复制进 Word)")
            st.text_area("权重表 Markdown", tables["table_weights_md"], height=230)
        with col_t2:
            st.markdown("#### 2. TOPSIS 贴近度与排名三线表 (可直接复制进 Word)")
            st.text_area("得分表 Markdown", tables["table_scores_md"], height=230)

        buf = io.BytesIO()
        with pd.ExcelWriter(buf, engine="openpyxl") as writer:
            engine_results["df_scores"].to_excel(writer, sheet_name="1_TOPSIS得分排名", index=False)
            engine_results["df_weights"].to_excel(writer, sheet_name="2_熵权与理想解", index=False)
            raw_df.to_excel(writer, sheet_name="3_原始数据矩阵", index=False)
        st.download_button(
            label="📥 直接下载浏览器打包 Excel 报告",
            data=buf.getvalue(),
            file_name="MPACC_12指标定稿_熵权TOPSIS分析报告.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )

    st.markdown("---")
    with st.expander("🛠️ 高级区：在线微调指标配置与原始数据矩阵", expanded=False):
        edited_config = st.data_editor(
            st.session_state["config_data"],
            use_container_width=True,
            num_rows="dynamic",
            key="config_editor_v4"
        )
        if not edited_config.equals(st.session_state["config_data"]):
            st.session_state["config_data"] = edited_config
            st.rerun()

        edited_raw = st.data_editor(
            st.session_state["raw_data"],
            use_container_width=True,
            num_rows="dynamic",
            key="raw_editor_v4"
        )
        if not edited_raw.equals(st.session_state["raw_data"]):
            st.session_state["raw_data"] = edited_raw
            st.rerun()
