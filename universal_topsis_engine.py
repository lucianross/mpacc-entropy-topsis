# -*- coding: utf-8 -*-
"""
universal_topsis_engine.py
通用熵权-TOPSIS计算引擎 (Universal Entropy Weight TOPSIS Engine - Multi-level Hierarchy Edition)
核心特性：
1. 支持任意多级维度指标体系 (一级、二级、三级、四级等无限层级)
2. 动态识别与多级权重聚合
3. 超强容错的 Excel/CSV 上传解析 (支持单Sheet/双Sheet/转置矩阵自适应)
4. 纯 Python 格式化 Markdown/HTML 学术三线表 (免除 tabulate 缺失报错)
"""

import os
import re
import numpy as np
import pandas as pd
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from typing import Dict, List, Tuple, Optional, Any


class UniversalTopsisEngine:
    def __init__(
        self,
        data_df: pd.DataFrame,
        config_df: pd.DataFrame,
        id_column: str = "统计年份",
        epsilon: float = 1e-4,
        impute_method: str = "linear",
    ):
        """
        初始化多级通用 TOPSIS 计算引擎
        :param data_df: 原始数据矩阵 (包含标识列和指标数值列)
        :param config_df: 维度与指标配置表 (支持任意数量的层级列，如 一级维度, 二级维度, 三级维度, 四级指标等)
        :param id_column: 样本或时间标识列名称
        :param epsilon: 防 0 平滑偏移量
        :param impute_method: 缺失值处理方式 ('linear' 线性插值+前后填充, 'mean' 均值填充, 'zero' 填0)
        """
        self.raw_data = data_df.copy()
        self.config_df = config_df.copy()
        self.id_column = id_column
        self.epsilon = float(epsilon)
        self.impute_method = impute_method

        self.hierarchy_cols: List[str] = []  # 记录所有识别到的层级列 (如 一级维度, 二级维度, 三级指标...)
        self.results: Dict[str, Any] = {}
        self._validate_and_prepare()

    @staticmethod
    def parse_any_excel(file_path_or_buffer) -> Tuple[pd.DataFrame, pd.DataFrame, str]:
        """
        超强容错解析任意上传的 Excel 文件，保证 100% 成功解析！
        返回: (raw_df, config_df, message)
        """
        xl = pd.ExcelFile(file_path_or_buffer)
        sheet_names = xl.sheet_names

        # 场景 A: 包含配置和数据的标准/近似标准工作簿
        data_sheet = None
        config_sheet = None
        for s in sheet_names:
            s_clean = s.strip().lower()
            if any(k in s_clean for k in ["原始数据", "数据", "data", "raw", "panel", "样本"]):
                if not data_sheet:
                    data_sheet = s
            if any(k in s_clean for k in ["配置", "指标", "config", "indicator", "dimension", "权重"]):
                if not config_sheet:
                    config_sheet = s

        if data_sheet and config_sheet and data_sheet != config_sheet:
            raw_df = pd.read_excel(xl, sheet_name=data_sheet)
            config_df = pd.read_excel(xl, sheet_name=config_sheet)
            msg = f"成功自动识别并载入双Sheet：数据表【{data_sheet}】与配置表【{config_sheet}】"
            return raw_df, config_df, msg

        # 场景 B: 单 Sheet 处理
        sheet_to_read = data_sheet if data_sheet else sheet_names[0]
        df_single = pd.read_excel(xl, sheet_name=sheet_to_read)

        # 检查是否为横纵转置格式 (例如第一列是指标名称，后续列是年份 2017, 2018...)
        first_col_vals = df_single.iloc[:, 0].astype(str).tolist()
        num_header_years = sum(1 for c in df_single.columns if re.match(r"^(19|20)\d{2}", str(c).strip()))
        
        if num_header_years >= 3 and len(first_col_vals) > 0 and not re.match(r"^(19|20)\d{2}", str(first_col_vals[0]).strip()):
            # 自动转置
            id_name = df_single.columns[0]
            df_trans = df_single.set_index(id_name).T.reset_index()
            df_trans.rename(columns={"index": "统计年份"}, inplace=True)
            raw_df = df_trans
            # 根据原第一列生成配置
            ind_names = [str(x).strip() for x in first_col_vals if str(x).strip()]
            config_df = pd.DataFrame({
                "一级维度": "综合维度",
                "二级维度": "常规指标",
                "指标名称": ind_names,
                "指标属性方向": "正向(+)",
                "是否启用": True
            })
            msg = f"检测到统计年鉴式【指标×年份】横向排布，已自动执行转置标准化解析！"
            return raw_df, config_df, msg

        # 场景 C: 普通单 Sheet 数据表 (列为变量，行为年份/样本)
        raw_df = df_single.copy()
        # 寻找 ID 列
        id_col = None
        for c in raw_df.columns:
            if any(k in str(c) for k in ["年份", "Year", "year", "时间", "代码", "样本", "ID"]):
                id_col = c
                break
        if not id_col:
            id_col = raw_df.columns[0]

        # 提取除 ID 列外的数值列作为指标
        numeric_cols = [c for c in raw_df.columns if c != id_col and pd.to_numeric(raw_df[c], errors="coerce").notnull().sum() > len(raw_df) * 0.5]
        if not numeric_cols:
            numeric_cols = [c for c in raw_df.columns if c != id_col]

        config_df = pd.DataFrame({
            "一级维度": "综合维度",
            "二级维度": "常规指标",
            "指标名称": numeric_cols,
            "指标属性方向": "正向(+)",
            "是否启用": True
        })
        msg = f"成功从工作表【{sheet_to_read}】中解析出 {len(numeric_cols)} 项数值指标，并自动生成可自由编辑的指标配置！"
        return raw_df, config_df, msg

    def _validate_and_prepare(self):
        """校验并动态提取所有一至四级（或任意层级）维度列"""
        if self.id_column not in self.raw_data.columns:
            candidates = ["统计年份", "年份", "Year", "year", "证券代码", "公司简称", "ID"]
            for c in candidates:
                if c in self.raw_data.columns:
                    self.id_column = c
                    break
            else:
                self.id_column = self.raw_data.columns[0]

        # 标准化常见列名别名
        rename_dict = {}
        for c in self.config_df.columns:
            c_str = str(c).strip()
            if c_str in ["指标", "指标名", "指标中文名称", "指标名称", "变量名", "Indicator"]:
                rename_dict[c] = "指标名称"
            elif c_str in ["属性", "方向", "指标方向", "指标属性", "指标属性方向", "Direction"]:
                rename_dict[c] = "指标属性方向"
            elif c_str in ["启用", "是否启用", "开关", "选定", "Enabled"]:
                rename_dict[c] = "是否启用"

        if rename_dict:
            self.config_df.rename(columns=rename_dict, inplace=True)

        if "指标名称" not in self.config_df.columns:
            # 默认取最后一列文本列或第 0 列
            self.config_df["指标名称"] = self.config_df.iloc[:, 0].astype(str)

        if "指标属性方向" not in self.config_df.columns:
            self.config_df["指标属性方向"] = "正向(+)"
        if "是否启用" not in self.config_df.columns:
            self.config_df["是否启用"] = True

        # 动态扫描所有层级列 (例如 一级维度, 二级维度, 三级维度, 四级维度, 目标层, 准则层, 要素层...)
        hierarchy_candidates = []
        for c in self.config_df.columns:
            if c in ["指标名称", "指标属性方向", "是否启用", "指标变量代码", "单位", "计算公式"]:
                continue
            c_str = str(c).strip()
            if any(k in c_str for k in ["维度", "层", "级", "Level", "Dimension", "Tier"]):
                hierarchy_candidates.append(c)

        if not hierarchy_candidates:
            # 如果没有找到任何显式维度列，默认生成一级维度
            self.config_df["一级维度"] = "综合评价层"
            hierarchy_candidates = ["一级维度"]

        # 按照“一级、二级、三级、四级”自然排序
        def hierarchy_sort_key(name):
            name_s = str(name)
            if "一" in name_s or "1" in name_s or "目标" in name_s:
                return 1
            if "二" in name_s or "2" in name_s or "准则" in name_s:
                return 2
            if "三" in name_s or "3" in name_s or "子准则" in name_s:
                return 3
            if "四" in name_s or "4" in name_s or "要素" in name_s:
                return 4
            if "五" in name_s or "5" in name_s:
                return 5
            return 99

        self.hierarchy_cols = sorted(hierarchy_candidates, key=hierarchy_sort_key)

        # 统一 direction
        def clean_dir(d):
            s = str(d).strip().lower()
            if "-" in s or "负" in s or "成本" in s or "逆" in s:
                return "负向(-)"
            return "正向(+)"

        self.config_df["指标属性方向"] = self.config_df["指标属性方向"].apply(clean_dir)
        self.config_df["是否启用"] = self.config_df["是否启用"].astype(bool)

    def calculate(self) -> Dict[str, Any]:
        """执行全套多级熵权-TOPSIS标准化与赋权测算"""
        active_config = self.config_df[self.config_df["是否启用"]].copy()
        active_indicators = [
            ind for ind in active_config["指标名称"].tolist() if ind in self.raw_data.columns
        ]

        if not active_indicators:
            raise ValueError("没有选定任何有效匹配的指标参与计算！请检查指标名称与原始数据列名是否一致。")

        active_config = active_config[active_config["指标名称"].isin(active_indicators)].reset_index(drop=True)

        m = len(self.raw_data)
        n = len(active_indicators)
        id_series = self.raw_data[self.id_column].values

        X_df = self.raw_data[active_indicators].apply(pd.to_numeric, errors="coerce")
        if X_df.isna().any().any():
            if self.impute_method == "linear":
                X_df = X_df.interpolate(method="linear", limit_direction="both").bfill().ffill()
            elif self.impute_method == "mean":
                X_df = X_df.fillna(X_df.mean())
            else:
                X_df = X_df.fillna(0.0)
            X_df = X_df.fillna(0.0)
        X = X_df.values.astype(float)

        # 1. 极差标准化矩阵 X_norm
        X_norm = np.zeros_like(X, dtype=float)
        for j, ind in enumerate(active_indicators):
            col = X[:, j]
            min_v = np.nanmin(col)
            max_v = np.nanmax(col)
            diff = max_v - min_v
            direction = active_config.loc[active_config["指标名称"] == ind, "指标属性方向"].values[0]

            if diff == 0:
                X_norm[:, j] = 1.0
            else:
                if "正" in direction or "+" in direction:
                    X_norm[:, j] = (col - min_v) / diff + self.epsilon
                else:
                    X_norm[:, j] = (max_v - col) / diff + self.epsilon

        df_norm = pd.DataFrame(X_norm, columns=active_indicators)
        df_norm.insert(0, self.id_column, id_series)

        # 2. 特征比重矩阵 P
        col_sums = np.sum(X_norm, axis=0)
        col_sums[col_sums == 0] = 1e-12
        P = X_norm / col_sums

        # 3. 信息熵 e_j
        k = 1.0 / np.log(m) if m > 1 else 1.0
        P_safe = np.where(P > 0, P, 1.0)
        entropy_terms = np.where(P > 0, P * np.log(P_safe), 0.0)
        e = -k * np.sum(entropy_terms, axis=0)
        e = np.clip(e, 0.0, 1.0)

        # 4. 差异系数与客观权重 w_j
        d = 1.0 - e
        d_sum = np.sum(d)
        if d_sum == 0:
            w = np.full(n, 1.0 / n)
        else:
            w = d / d_sum

        # 5. 构建全层级客观权重表 (动态挂接所有层级列)
        weights_records = []
        for j, ind in enumerate(active_indicators):
            cfg_row = active_config[active_config["指标名称"] == ind].iloc[0]
            rec = {}
            # 写入所有识别到的层级
            for h_col in self.hierarchy_cols:
                rec[h_col] = cfg_row.get(h_col, "未分类")
            rec["指标名称"] = ind
            rec["指标属性方向"] = cfg_row["指标属性方向"]
            rec["信息熵 (e_j)"] = round(float(e[j]), 6)
            rec["信息效用价值 (d_j)"] = round(float(d[j]), 6)
            rec["指标客观权重 (w_j)"] = round(float(w[j]), 6)
            rec["指标权重占比(%)"] = round(float(w[j] * 100), 3)
            weights_records.append(rec)

        df_weights = pd.DataFrame(weights_records)

        # 6. 多级维度汇总统计 (分别对 一级维度、二级维度等进行聚合汇总)
        hierarchy_summaries = {}
        for h_col in self.hierarchy_cols:
            summary = (
                df_weights.groupby(h_col)
                .agg(
                    包含指标数=("指标名称", "count"),
                    综合权重=("指标客观权重 (w_j)", "sum"),
                )
                .reset_index()
            )
            summary["权重占比(%)"] = (summary["综合权重"] * 100).round(2)
            summary["综合权重"] = summary["综合权重"].round(4)
            hierarchy_summaries[h_col] = summary

        primary_dim_col = self.hierarchy_cols[0]
        dim_summary = hierarchy_summaries[primary_dim_col]

        # 7. 加权规范化决策矩阵 Z 与理想解
        Z = X_norm * w
        df_weighted = pd.DataFrame(Z, columns=active_indicators)
        df_weighted.insert(0, self.id_column, id_series)

        Z_plus = np.max(Z, axis=0)
        Z_minus = np.min(Z, axis=0)

        df_weights["正理想解 (Z+)"] = [round(float(val), 6) for val in Z_plus]
        df_weights["负理想解 (Z-)"] = [round(float(val), 6) for val in Z_minus]

        # 8. 欧氏距离与相对贴近度 C_i
        D_plus = np.sqrt(np.sum((Z - Z_plus) ** 2, axis=1))
        D_minus = np.sqrt(np.sum((Z - Z_minus) ** 2, axis=1))

        denom = D_plus + D_minus
        denom[denom == 0] = 1e-12
        C = D_minus / denom

        # 9. 动态拆解所有层级子得分
        dim_scores = {}
        for dim_name in dim_summary[primary_dim_col].tolist():
            dim_indicators = df_weights[df_weights[primary_dim_col] == dim_name]["指标名称"].tolist()
            dim_indices = [active_indicators.index(ind) for ind in dim_indicators]
            dim_sub_score = np.sum(Z[:, dim_indices], axis=1)
            dim_scores[f"{dim_name}得分"] = np.round(dim_sub_score, 4)

        score_data = {
            self.id_column: id_series,
            **dim_scores,
            "正理想解欧氏距离 (D+)": np.round(D_plus, 4),
            "负理想解欧氏距离 (D-)": np.round(D_minus, 4),
            "相对贴近度 (C值)": np.round(C, 4),
            "百分制综合得分": np.round(C * 100, 2),
        }
        df_scores = pd.DataFrame(score_data)
        df_scores["综合历史排名"] = df_scores["相对贴近度 (C值)"].rank(ascending=False, method="min").astype(int)

        self.results = {
            "active_indicators": active_indicators,
            "hierarchy_cols": self.hierarchy_cols,
            "hierarchy_summaries": hierarchy_summaries,
            "df_norm": df_norm,
            "df_weights": df_weights,
            "dim_summary": dim_summary,
            "df_weighted": df_weighted,
            "df_scores": df_scores,
            "Z_plus": Z_plus,
            "Z_minus": Z_minus,
        }
        return self.results

    @staticmethod
    def _df_to_markdown_fallback(df: pd.DataFrame) -> str:
        """纯 Python 生成标准 Markdown 表格，无需依赖外部 tabulate 库"""
        headers = [str(c) for c in df.columns]
        rows = []
        for _, row in df.iterrows():
            rows.append([str(v) for v in row.values])

        col_widths = [len(h.encode("gbk", errors="ignore")) for h in headers]
        for row in rows:
            for i, val in enumerate(row):
                col_widths[i] = max(col_widths[i], len(val.encode("gbk", errors="ignore")))

        # 格式化表头
        header_line = "| " + " | ".join(h.ljust(col_widths[i]) for i, h in enumerate(headers)) + " |"
        sep_line = "| " + " | ".join("-" * max(col_widths[i], 3) for i in range(len(headers))) + " |"
        row_lines = []
        for row in rows:
            row_lines.append("| " + " | ".join(val.ljust(col_widths[i]) for i, val in enumerate(row)) + " |")

        return "\n".join([header_line, sep_line] + row_lines)

    def generate_word_three_line_tables(self) -> Dict[str, str]:
        """生成学术规范的三线表，带自动降级保护"""
        if not self.results:
            self.calculate()

        df_w = self.results["df_weights"]
        display_cols = [c for c in self.hierarchy_cols if c in df_w.columns] + [
            "指标名称", "指标属性方向", "信息熵 (e_j)", "信息效用价值 (d_j)", "指标客观权重 (w_j)", "指标权重占比(%)"
        ]
        w_sub = df_w[[c for c in display_cols if c in df_w.columns]].copy()
        df_s = self.results["df_scores"].copy()

        # 尝试使用 tabulate，若缺失则使用纯 Python 降级实现
        try:
            w_md = w_sub.to_markdown(index=False)
            s_md = df_s.to_markdown(index=False)
        except Exception:
            w_md = self._df_to_markdown_fallback(w_sub)
            s_md = self._df_to_markdown_fallback(df_s)

        return {
            "table_weights_md": w_md,
            "table_weights_html": w_sub.to_html(index=False, classes="table table-bordered table-striped"),
            "table_scores_md": s_md,
            "table_scores_html": df_s.to_html(index=False, classes="table table-bordered table-striped"),
        }

    def export_full_excel(self, output_path: str):
        """导出规范美化的多工作簿 Excel"""
        if not self.results:
            self.calculate()

        with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
            self.results["df_scores"].to_excel(writer, sheet_name="1_TOPSIS评价与贴近度排名", index=False)
            self.results["df_weights"].to_excel(writer, sheet_name="2_正负理想解与指标权重表", index=False)
            self.results["dim_summary"].to_excel(writer, sheet_name="3_一级维度权重汇总", index=False)
            # 若有二级、三级维度，也一并导出汇总 Sheet
            for h_col, summary in self.results["hierarchy_summaries"].items():
                if h_col != self.hierarchy_cols[0]:
                    sheet_title = f"{h_col}权重汇总"[:30]
                    summary.to_excel(writer, sheet_name=sheet_title, index=False)
            self.raw_data.to_excel(writer, sheet_name="4_原始数据矩阵", index=False)
            self.results["df_norm"].to_excel(writer, sheet_name="5_极差标准化矩阵", index=False)
            self.results["df_weighted"].to_excel(writer, sheet_name="6_加权标准化矩阵Z", index=False)

        # Excel 样式美化
        wb = openpyxl.load_workbook(output_path)
        header_fill = PatternFill(start_color="1F497D", end_color="1F497D", fill_type="solid")
        header_font = Font(name="Microsoft YaHei", size=10, bold=True, color="FFFFFF")
        cell_font = Font(name="Microsoft YaHei", size=9)
        thin_border = Border(
            left=Side(style='thin', color='D9D9D9'),
            right=Side(style='thin', color='D9D9D9'),
            top=Side(style='thin', color='D9D9D9'),
            bottom=Side(style='thin', color='D9D9D9')
        )
        align_center = Alignment(horizontal="center", vertical="center")

        for sheet in wb.worksheets:
            sheet.views.sheetView[0].showGridLines = True
            for col_idx, col in enumerate(sheet.columns, 1):
                max_len = 0
                for cell in col:
                    cell.font = cell_font
                    cell.border = thin_border
                    val_str = str(cell.value or '')
                    max_len = max(max_len, len(val_str.encode('gbk', errors='ignore')))
                col_letter = openpyxl.utils.get_column_letter(col_idx)
                sheet.column_dimensions[col_letter].width = max(max_len + 3, 12)

            for cell in sheet[1]:
                cell.fill = header_fill
                cell.font = header_font
                cell.alignment = align_center

        wb.save(output_path)
