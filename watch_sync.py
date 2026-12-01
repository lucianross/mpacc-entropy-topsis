# -*- coding: utf-8 -*-
"""
watch_sync.py
本地 Excel 热重载监听与自动重算服务 (Local Excel Watcher - High-Readability Academic Edition)
支持：
1. 监听 WPS/Excel 保存事件 (0.3秒响应)
2. 自动输出【学术黑白出版版 (超强辨识度几何标记+虚实线+斜线网格)】与【彩色展示版】双套300DPI图表
3. 全自动生成标准全流程多Sheet结果 Excel
"""

import os
import sys
import time
import pandas as pd
import numpy as np
import matplotlib.pyplot as plt
import matplotlib

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
if BASE_DIR not in sys.path:
    sys.path.append(BASE_DIR)

from universal_topsis_engine import UniversalTopsisEngine

# 设置中文与学术字体
matplotlib.rcParams['font.sans-serif'] = ['SimHei', 'Microsoft YaHei', 'DejaVu Sans']
matplotlib.rcParams['axes.unicode_minus'] = False

INPUT_EXCEL = os.path.join(BASE_DIR, "通用原始输入数据与指标配置.xlsx")
OUTPUT_DIR = os.path.join(BASE_DIR, "输出成果")
FIG_DIR = os.path.join(OUTPUT_DIR, "figures")
FIG_BW_DIR = os.path.join(FIG_DIR, "学术黑白版")
FIG_COLOR_DIR = os.path.join(FIG_DIR, "彩色演示版")
OUTPUT_EXCEL = os.path.join(OUTPUT_DIR, "最新综合评价与计算过程.xlsx")

os.makedirs(FIG_BW_DIR, exist_ok=True)
os.makedirs(FIG_COLOR_DIR, exist_ok=True)


def draw_high_readability_figures(engine_results: dict, raw_df: pd.DataFrame, id_col: str):
    """
    绘制极强辨识度的 300 DPI 学术黑白出版图与彩色展示图
    遵循中文顶刊/权威出版物标准：
    - 绝不用单纯模糊的灰色！
    - 依靠【线型】(实线/虚线/点线) 与【几何标记点】(实心圆/空心方/实心三角/空心菱形) 达成 100% 辨识度
    - 柱状图采用斜线网格纹理 (Hatching)
    """
    scores_df = engine_results["df_scores"]
    x_axis = scores_df[id_col].astype(str)

    # =========================================================================
    # 图 1: TOPSIS 综合相对贴近度 (Ci) 历年演进趋势图
    # =========================================================================
    # --- 1.1 学术黑白版 ---
    fig, ax = plt.subplots(figsize=(8.5, 4.8), dpi=300)
    ax.plot(
        x_axis, scores_df["相对贴近度 (C值)"],
        marker="o", color="black", linewidth=2.4, markersize=8,
        markerfacecolor="black", markeredgecolor="white", markeredgewidth=1.2,
        label="综合贴近度得分 (C值)"
    )
    for x, y in zip(x_axis, scores_df["相对贴近度 (C值)"]):
        ax.annotate(
            f"{y:.4f}", (x, y), textcoords="offset points", xytext=(0, 9),
            ha="center", fontsize=9.5, fontweight="bold",
            bbox=dict(boxstyle="round,pad=0.2", facecolor="white", edgecolor="#cccccc", alpha=0.9)
        )
    if "2021" in list(x_axis):
        ax.axvline(x="2021", color="black", linestyle="--", linewidth=1.5, alpha=0.75)
        ax.text("2021", ax.get_ylim()[1] * 0.92, " 2021年全国碳市场启动", fontsize=9, fontweight="bold", color="black")

    ax.set_title("国电电力 TOPSIS 综合转型动能 (C值) 历年演进趋势 (学术黑白版)", fontsize=12, fontweight="bold", pad=12)
    ax.set_xlabel(id_col, fontsize=10.5, fontweight="bold")
    ax.set_ylabel("综合相对贴近度 (C值)", fontsize=10.5, fontweight="bold")
    ax.grid(True, linestyle=":", color="#bbbbbb", alpha=0.7)
    ax.legend(frameon=True, facecolor="white", edgecolor="black", fontsize=9.5)
    plt.tight_layout()
    fig.savefig(os.path.join(FIG_BW_DIR, "图1_TOPSIS综合贴近度演化趋势图_黑白版.png"), dpi=300)
    plt.close(fig)

    # --- 1.2 彩色演示版 ---
    fig, ax = plt.subplots(figsize=(8.5, 4.8), dpi=300)
    ax.plot(x_axis, scores_df["相对贴近度 (C值)"], marker="o", color="#1F497D", linewidth=2.5, markersize=7, label="综合贴近度 (C值)")
    for x, y in zip(x_axis, scores_df["相对贴近度 (C值)"]):
        ax.annotate(f"{y:.4f}", (x, y), textcoords="offset points", xytext=(0, 8), ha="center", fontsize=9, fontweight="bold", color="#1F497D")
    if "2021" in list(x_axis):
        ax.axvline(x="2021", color="#d62728", linestyle="--", linewidth=1.5, label="2021年全国碳市场上线运行")
    ax.set_title("国电电力 TOPSIS 综合转型动能 (C值) 历年演进趋势 (彩色演示版)", fontsize=12, fontweight="bold", pad=12)
    ax.set_xlabel(id_col, fontsize=10)
    ax.set_ylabel("综合相对贴近度 (C值)", fontsize=10)
    ax.grid(True, linestyle=":", alpha=0.6)
    ax.legend(frameon=True, facecolor="white", edgecolor="#cccccc")
    plt.tight_layout()
    fig.savefig(os.path.join(FIG_COLOR_DIR, "图1_TOPSIS综合贴近度演化趋势图_彩色版.png"), dpi=300)
    plt.close(fig)

    # =========================================================================
    # 图 2: 各维度子得分纵向演变对比图 (极强可读性黑白对比)
    # =========================================================================
    dim_cols = [c for c in scores_df.columns if "得分" in c and c != "百分制综合得分"]
    if dim_cols:
        # 顶级黑白学术线型与标记点设计
        bw_styles = [
            {"ls": "-",  "marker": "o", "mfc": "black", "mec": "white", "mew": 1.2, "ms": 8.0, "lw": 2.4}, # 实线 + 实心圆
            {"ls": "--", "marker": "s", "mfc": "white", "mec": "black", "mew": 2.0, "ms": 7.5, "lw": 2.2}, # 虚线 + 空心方块
            {"ls": ":",  "marker": "^", "mfc": "black", "mec": "white", "mew": 1.2, "ms": 8.5, "lw": 2.4}, # 点线 + 实心三角
            {"ls": "-.", "marker": "D", "mfc": "white", "mec": "black", "mew": 2.0, "ms": 7.5, "lw": 2.2}, # 点划线 + 空心菱形
            {"ls": "--", "marker": "X", "mfc": "black", "mec": "white", "mew": 1.2, "ms": 8.0, "lw": 2.2}, # 双划线 + 叉号
        ]

        # --- 2.1 学术黑白版 ---
        fig, ax = plt.subplots(figsize=(9, 5), dpi=300)
        for idx, col in enumerate(dim_cols):
            st_cfg = bw_styles[idx % len(bw_styles)]
            ax.plot(
                x_axis, scores_df[col],
                linestyle=st_cfg["ls"],
                marker=st_cfg["marker"],
                markerfacecolor=st_cfg["mfc"],
                markeredgecolor=st_cfg["mec"],
                markeredgewidth=st_cfg["mew"],
                markersize=st_cfg["ms"],
                linewidth=st_cfg["lw"],
                color="black",
                label=col.replace("得分", "")
            )
        ax.set_title("综合评价各大维度得分纵向演变趋势对比 (学术黑白高辨识度版)", fontsize=12, fontweight="bold", pad=12)
        ax.set_xlabel(id_col, fontsize=10.5, fontweight="bold")
        ax.set_ylabel("维度加权得分", fontsize=10.5, fontweight="bold")
        ax.grid(True, linestyle=":", color="#bbbbbb", alpha=0.7)
        ax.legend(frameon=True, facecolor="white", edgecolor="black", fontsize=9.5, loc="upper left")
        plt.tight_layout()
        fig.savefig(os.path.join(FIG_BW_DIR, "图2_各大维度得分演变对比图_黑白版.png"), dpi=300)
        plt.close(fig)

        # --- 2.2 彩色演示版 ---
        fig, ax = plt.subplots(figsize=(9, 5), dpi=300)
        color_list = ["#2ca02c", "#ff7f0e", "#1f77b4", "#9467bd", "#8c564b"]
        for idx, col in enumerate(dim_cols):
            ax.plot(x_axis, scores_df[col], marker="o", linewidth=2.2, color=color_list[idx % len(color_list)], label=col.replace("得分", ""))
        ax.set_title("综合评价各大维度得分纵向演变趋势对比 (彩色演示版)", fontsize=12, fontweight="bold", pad=12)
        ax.set_xlabel(id_col, fontsize=10)
        ax.set_ylabel("维度加权得分", fontsize=10)
        ax.grid(True, linestyle=":", alpha=0.6)
        ax.legend(frameon=True, facecolor="white", edgecolor="#cccccc", loc="upper left")
        plt.tight_layout()
        fig.savefig(os.path.join(FIG_COLOR_DIR, "图2_各大维度得分演变对比图_彩色版.png"), dpi=300)
        plt.close(fig)

    # =========================================================================
    # 图 3: 综合得分与净资产收益率 (ROE) 双 Y 轴联动图
    # =========================================================================
    roe_candidates = [c for c in raw_df.columns if "ROE" in c or "净资产收益率" in c]
    if roe_candidates:
        roe_col = roe_candidates[0]
        # --- 3.1 学术黑白版 ---
        fig, ax1 = plt.subplots(figsize=(8.8, 4.8), dpi=300)
        ax2 = ax1.twinx()

        l1 = ax1.plot(
            x_axis, scores_df["相对贴近度 (C值)"],
            marker="o", color="black", linewidth=2.4, markersize=8,
            markerfacecolor="black", markeredgecolor="white", markeredgewidth=1.2,
            label="TOPSIS综合得分 (C值)"
        )
        l2 = ax2.plot(
            x_axis, raw_df[roe_col],
            marker="^", color="black", linestyle="--", linewidth=2.2, markersize=8.5,
            markerfacecolor="white", markeredgecolor="black", markeredgewidth=2.0,
            label=f"{roe_col}"
        )

        ax1.set_xlabel(id_col, fontsize=10.5, fontweight="bold")
        ax1.set_ylabel("TOPSIS 综合相对贴近度 (C值)", fontsize=10.5, fontweight="bold")
        ax2.set_ylabel(f"{roe_col}", fontsize=10.5, fontweight="bold")
        lines = l1 + l2
        labels = [l.get_label() for l in lines]
        ax1.legend(lines, labels, loc="upper left", frameon=True, facecolor="white", edgecolor="black")
        ax1.grid(True, linestyle=":", color="#bbbbbb", alpha=0.6)
        plt.title("综合转型动能 (C值) 与净资产收益率 ROE 协同演进图 (学术黑白版)", fontsize=12, fontweight="bold", pad=12)
        plt.tight_layout()
        fig.savefig(os.path.join(FIG_BW_DIR, "图3_综合得分与ROE双轴对比图_黑白版.png"), dpi=300)
        plt.close(fig)

    # =========================================================================
    # 图 4: 综合得分与经营活动现金流量净额双 Y 轴联动图 (斜线网格纹理)
    # =========================================================================
    cfo_candidates = [c for c in raw_df.columns if "现金" in c]
    if cfo_candidates:
        cfo_col = cfo_candidates[0]
        # --- 4.1 学术黑白版 (黑白条纹 Hatching) ---
        fig, ax1 = plt.subplots(figsize=(8.8, 4.8), dpi=300)
        ax2 = ax1.twinx()

        b1 = ax2.bar(
            x_axis, raw_df[cfo_col],
            width=0.42, facecolor="#f0f0f0", edgecolor="black", linewidth=1.3,
            hatch="///", label=f"{cfo_col}"
        )
        l1 = ax1.plot(
            x_axis, scores_df["相对贴近度 (C值)"],
            marker="o", color="black", linewidth=2.4, markersize=8,
            markerfacecolor="black", markeredgecolor="white", markeredgewidth=1.2,
            label="TOPSIS综合得分 (C值)"
        )

        ax1.set_xlabel(id_col, fontsize=10.5, fontweight="bold")
        ax1.set_ylabel("TOPSIS 综合相对贴近度 (C值)", fontsize=10.5, fontweight="bold")
        ax2.set_ylabel(f"{cfo_col}", fontsize=10.5, fontweight="bold")

        ax1.legend(loc="upper left", frameon=True, facecolor="white", edgecolor="black")
        ax2.legend(loc="upper right", frameon=True, facecolor="white", edgecolor="black")
        ax1.grid(True, linestyle=":", color="#bbbbbb", alpha=0.6)
        plt.title("综合转型动能 (C值) 与经营现金流量净额协同演进图 (学术黑白斜纹版)", fontsize=12, fontweight="bold", pad=12)
        plt.tight_layout()
        fig.savefig(os.path.join(FIG_BW_DIR, "图4_综合得分与经营现金流双轴对比图_黑白版.png"), dpi=300)
        plt.close(fig)


def run_recalculation():
    """读取 Excel 执行一次完整的重算与双套图表导出"""
    print(f"\n[{time.strftime('%H:%M:%S')}] 正在读取输入文件: {os.path.basename(INPUT_EXCEL)} ...")
    try:
        df_raw, df_config, parse_msg = UniversalTopsisEngine.parse_any_excel(INPUT_EXCEL)
        print(f"ℹ️  {parse_msg}")

        engine = UniversalTopsisEngine(data_df=df_raw, config_df=df_config)
        results = engine.calculate()

        # 导出 Excel
        engine.export_full_excel(OUTPUT_EXCEL)

        # 绘制极强辨识度的高清图表 (黑白 + 彩色)
        draw_high_readability_figures(results, df_raw, engine.id_column)

        scores = results["df_scores"]
        latest_row = scores.iloc[-1]
        print(f"✅ 计算与导出完成！")
        print(f"📊 最新评价期 ({latest_row[engine.id_column]}) 综合得分 Ci: {latest_row['相对贴近度 (C值)']:.4f}")
        print(f"📁 结果表格: {OUTPUT_EXCEL}")
        print(f"🖼️  学术黑白版高清图表已更新: {FIG_BW_DIR}")
        print(f"🎨 彩色演示版高清图表已更新: {FIG_COLOR_DIR}")
    except Exception as e:
        print(f"❌ 计算或绘图时发生错误: {e}")


def main():
    print("=" * 75)
    print("🚀 熵权-TOPSIS 本地 Excel 热监听服务已启动 (高辨识度学术版)")
    print(f"📂 正在监听文件: {INPUT_EXCEL}")
    print("💡 提示：在 WPS 或 Excel 中修改并按 Ctrl+S 保存，程序将立即自动重算并输出黑白+彩色双套图表！")
    print("🛑 按 Ctrl + C 退出服务")
    print("=" * 75)

    if not os.path.exists(INPUT_EXCEL):
        print(f"错误: 找不到输入文件 {INPUT_EXCEL}")
        return

    run_recalculation()

    last_mtime = os.path.getmtime(INPUT_EXCEL)
    while True:
        try:
            time.sleep(0.5)
            if not os.path.exists(INPUT_EXCEL):
                continue
            curr_mtime = os.path.getmtime(INPUT_EXCEL)
            if curr_mtime != last_mtime:
                last_mtime = curr_mtime
                time.sleep(0.2)
                run_recalculation()
        except KeyboardInterrupt:
            print("\n监听服务已安全停止。")
            break
        except Exception as e:
            time.sleep(1)


if __name__ == "__main__":
    main()
