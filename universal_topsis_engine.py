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
        超强容错解析任意上传的 Excel/CSV 文件，保证 100% 成功解析！
        返回: (raw_df, config_df, message)
        """
        if isinstance(file_path_or_buffer, pd.DataFrame):
            df_single = file_path_or_buffer.copy()
            sheet_to_read = "CSV上传数据"
        else:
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

        X_df = self._get_imputed_matrix(active_indicators)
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
        df_weights["_w_exact"] = w

        # 6. 多级维度汇总统计 (使用全精度 float64 w 聚合汇总，再做展示舍入)
        hierarchy_summaries = {}
        for h_col in self.hierarchy_cols:
            summary = (
                df_weights.groupby(h_col)
                .agg(
                    包含指标数=("指标名称", "count"),
                    综合权重=("_w_exact", "sum"),
                )
                .reset_index()
            )
            summary["权重占比(%)"] = (summary["综合权重"] * 100).round(2)
            summary["综合权重"] = summary["综合权重"].round(4)
            hierarchy_summaries[h_col] = summary
        df_weights.drop(columns=["_w_exact"], inplace=True)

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
            "w_raw": w,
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

    # ==========================================================================
    # 高级学术扩展模块：共线性诊断、AHP+博弈论组合赋权、三重敏感性分析
    # ==========================================================================
    def _get_imputed_matrix(self, indicators: List[str]) -> pd.DataFrame:
        """提取原始数据矩阵；若为 strict 模式且含 NaN 则直接报错，严禁静默插值"""
        X_df = self.raw_data[indicators].apply(pd.to_numeric, errors="coerce")
        if X_df.isna().any().any():
            if self.impute_method == "strict":
                na_cols = X_df.columns[X_df.isna().any()].tolist()
                raise ValueError(f"严格零插值模式拦截：以下指标存在原始空缺值 (NaN)，请人工核定后填报：{na_cols}")
            elif self.impute_method == "linear":
                X_df = X_df.interpolate(method="linear", limit_direction="both").bfill().ffill()
            elif self.impute_method == "mean":
                X_df = X_df.fillna(X_df.mean())
            else:
                X_df = X_df.fillna(0.0)
            X_df = X_df.fillna(0.0)
        return X_df

    def compute_collinearity_and_vif(self, corr_threshold: float = 0.85) -> Dict[str, Any]:
        """计算 Pearson 相关矩阵、高相关对以及各指标 VIF (自动处理 m <= n 时的自由度)"""
        if not self.results:
            self.calculate()
        inds = self.results["active_indicators"]
        df_w = self.results["df_weights"]
        dim_col = self.hierarchy_cols[0]

        X_df = self._get_imputed_matrix(inds)
        corr_p = X_df.corr(method="pearson")
        corr_s = X_df.rank().corr(method="pearson")

        high_pairs = []
        for i in range(len(inds)):
            for j in range(i + 1, len(inds)):
                r_val = float(corr_p.iloc[i, j])
                if abs(r_val) > corr_threshold:
                    high_pairs.append({
                        "指标A": inds[i],
                        "指标B": inds[j],
                        "Pearson r": round(r_val, 4),
                        "Spearman rho": round(float(corr_s.iloc[i, j]), 4),
                    })

        m, n = X_df.shape
        X_std = (X_df - X_df.mean()) / X_df.std(ddof=0).replace(0, 1.0)

        # 计算维度内精确 OLS VIF（当样本量 m > 维度内指标数时满秩）
        dim_vif_map = {}
        for _, grp in df_w.groupby(dim_col):
            d_inds = grp["指标名称"].tolist()
            if len(d_inds) <= 1 or m <= len(d_inds):
                for ind in d_inds:
                    dim_vif_map[ind] = 1.0 if len(d_inds) == 1 else np.inf
                continue
            Xd = X_std[d_inds].values
            for k, ind in enumerate(d_inds):
                y = Xd[:, k]
                Xo = np.column_stack([np.ones(m), np.delete(Xd, k, axis=1)])
                beta, _, _, _ = np.linalg.lstsq(Xo, y, rcond=None)
                ss_res = np.sum((y - Xo @ beta) ** 2)
                ss_tot = np.sum((y - np.mean(y)) ** 2)
                r2 = 1.0 - ss_res / ss_tot if ss_tot > 0 else 0.0
                dim_vif_map[ind] = round(1.0 / (1.0 - r2), 2) if r2 < 0.999999 else np.inf

        # 计算全局 VIF（若 m > n 用精确 OLS；若 m <= n 则用无截距/岭正则化相关矩阵求逆给出参考 VIF）
        global_vif_map = {}
        global_mode = "精确OLS" if m > n else "自由度受限(m<=n, 维度内精确VIF + 全局Ridge参考)"
        if m > n:
            Xv = X_std.values
            for k, ind in enumerate(inds):
                y = Xv[:, k]
                Xo = np.column_stack([np.ones(m), np.delete(Xv, k, axis=1)])
                beta, _, _, _ = np.linalg.lstsq(Xo, y, rcond=None)
                ss_res = np.sum((y - Xo @ beta) ** 2)
                ss_tot = np.sum((y - np.mean(y)) ** 2)
                r2 = 1.0 - ss_res / ss_tot if ss_tot > 0 else 0.0
                global_vif_map[ind] = round(1.0 / (1.0 - r2), 2) if r2 < 0.999999 else np.inf
        else:
            # 全局相关阵加微小岭扰动 (lambda=0.05) 避免秩亏奇异，同时给出各指标对其他全部指标的共线参考强度
            R = corr_p.values
            R_reg_inv = np.linalg.inv(R + 0.05 * np.eye(n))
            for k, ind in enumerate(inds):
                global_vif_map[ind] = round(float(R_reg_inv[k, k]), 2)

        vif_rows = []
        for _, r in df_w.iterrows():
            ind = r["指标名称"]
            vif_rows.append({
                "所属维度": r[dim_col],
                "指标名称": ind,
                "维度内VIF": dim_vif_map.get(ind, np.nan),
                "全局VIF(参考)": global_vif_map.get(ind, np.nan),
            })

        return {
            "corr_pearson": corr_p,
            "corr_spearman": corr_s,
            "high_pairs": pd.DataFrame(high_pairs),
            "vif_df": pd.DataFrame(vif_rows),
            "global_mode": global_mode,
        }

    def calculate_topsis_with_weights(self, weights: np.ndarray) -> Tuple[np.ndarray, np.ndarray]:
        """给定任意权重向量 w，快速求解 TOPSIS 相对贴近度 Ci 及排名"""
        if not self.results:
            self.calculate()
        inds = self.results["active_indicators"]
        X_norm = self.results["df_norm"][inds].values.astype(float)
        w = np.asarray(weights, dtype=float)
        w = w / np.sum(w)

        Z = X_norm * w
        Z_plus = np.max(Z, axis=0)
        Z_minus = np.min(Z, axis=0)
        D_plus = np.sqrt(np.sum((Z - Z_plus) ** 2, axis=1))
        D_minus = np.sqrt(np.sum((Z - Z_minus) ** 2, axis=1))
        denom = D_plus + D_minus
        denom[denom == 0] = 1e-12
        C = D_minus / denom
        ranks = pd.Series(C).rank(ascending=False, method="min").astype(int).values
        return np.round(C, 4), ranks

    @staticmethod
    def solve_ahp_matrix(matrix: np.ndarray) -> Tuple[np.ndarray, float]:
        """求解 AHP 判断矩阵权重与一致性比率 CR"""
        RI_TABLE = {1: 0.0, 2: 0.0, 3: 0.58, 4: 0.90, 5: 1.12, 6: 1.24, 7: 1.32, 8: 1.41, 9: 1.45, 10: 1.49}
        n = matrix.shape[0]
        if n <= 1:
            return np.array([1.0]), 0.0
        eigvals, eigvecs = np.linalg.eig(matrix)
        max_idx = int(np.argmax(np.real(eigvals)))
        lambda_max = float(np.real(eigvals[max_idx]))
        w = np.real(eigvecs[:, max_idx])
        w = np.abs(w) / np.sum(np.abs(w))
        if n <= 2:
            return w, 0.0
        ci = (lambda_max - n) / (n - 1)
        ri = RI_TABLE.get(n, 1.49)
        cr = ci / ri if ri > 0 else 0.0
        if abs(cr) < 1e-12:
            cr = 0.0
        return w, float(cr)

    def compute_ahp_and_game_theory(
        self,
        dim_matrix: Optional[np.ndarray] = None,
        sub_matrices: Optional[Dict[str, np.ndarray]] = None,
    ) -> Dict[str, Any]:
        """
        执行 AHP 主观赋权 + 博弈论组合赋权 + 三种赋权方法 TOPSIS 结果对比
        """
        if not self.results:
            self.calculate()
        df_w = self.results["df_weights"]
        inds = self.results["active_indicators"]
        dim_col = self.hierarchy_cols[0]
        dims = self.results["dim_summary"][dim_col].tolist()
        w_entropy = self.results.get("w_raw", df_w["指标客观权重 (w_j)"].values).astype(float).copy()
        w_entropy = w_entropy / np.sum(w_entropy)

        # 若未显式传入一级维度矩阵，构建默认专家判断矩阵 (新质与绿色同等重要，显著高于传统)
        if dim_matrix is None:
            k_d = len(dims)
            dim_matrix = np.ones((k_d, k_d), dtype=float)
            if k_d == 3:
                # 假设顺序为 维度一、维度二(传统)、维度三(绿色) -> 维度一/三比维度二重要 3 倍
                # 先按名称判定
                is_trad = ["传统" in d for d in dims]
                for i in range(k_d):
                    for j in range(k_d):
                        if is_trad[i] == is_trad[j]:
                            dim_matrix[i, j] = 1.0
                        elif not is_trad[i] and is_trad[j]:
                            dim_matrix[i, j] = 3.0
                        else:
                            dim_matrix[i, j] = 1.0 / 3.0

        w_dim_ahp, cr_dim = self.solve_ahp_matrix(dim_matrix)

        # 各维度内部指标权重（默认均等或基于用户传入矩阵）
        w_ahp = np.zeros(len(inds), dtype=float)
        sub_crs = {}
        for d_idx, d_name in enumerate(dims):
            mask = (df_w[dim_col] == d_name).values
            cnt = int(np.sum(mask))
            if sub_matrices and d_name in sub_matrices:
                w_sub, cr_s = self.solve_ahp_matrix(sub_matrices[d_name])
            else:
                w_sub, cr_s = np.full(cnt, 1.0 / cnt), 0.0
            w_ahp[mask] = w_dim_ahp[d_idx] * w_sub
            sub_crs[d_name] = round(cr_s, 4)

        w_ahp = w_ahp / np.sum(w_ahp)

        # 博弈论组合赋权求解：A * alpha = b
        W_mat = np.vstack([w_entropy, w_ahp])  # 2 x n
        A = W_mat @ W_mat.T
        b = np.array([np.dot(w_entropy, w_entropy), np.dot(w_ahp, w_ahp)])
        alpha_raw = np.linalg.solve(A, b)
        alpha_star = np.abs(alpha_raw) / np.sum(np.abs(alpha_raw))
        w_game = alpha_star[0] * w_entropy + alpha_star[1] * w_ahp
        w_game = w_game / np.sum(w_game)

        # 分别运行 TOPSIS
        c_ent, r_ent = self.calculate_topsis_with_weights(w_entropy)
        c_ahp, r_ahp = self.calculate_topsis_with_weights(w_ahp)
        c_gam, r_gam = self.calculate_topsis_with_weights(w_game)

        id_series = self.results["df_scores"][self.id_column].values
        df_compare = pd.DataFrame({
            self.id_column: id_series,
            "纯熵权 C值": c_ent,
            "纯熵权排名": r_ent,
            "AHP C值": c_ahp,
            "AHP排名": r_ahp,
            "博弈论组合 C值": c_gam,
            "组合赋权排名": r_gam,
        })

        df_weights_cmp = df_w[[dim_col, "指标名称"]].copy()
        df_weights_cmp["纯熵权(%)"] = np.round(w_entropy * 100, 2)
        df_weights_cmp["AHP权重(%)"] = np.round(w_ahp * 100, 2)
        df_weights_cmp["博弈论组合权重(%)"] = np.round(w_game * 100, 2)

        rho_ent_gam = float(pd.Series(c_ent).rank().corr(pd.Series(c_gam).rank()))
        rho_ahp_gam = float(pd.Series(c_ahp).rank().corr(pd.Series(c_gam).rank()))

        return {
            "cr_dim": 0.0 if abs(round(cr_dim, 4)) == 0 else round(cr_dim, 4),
            "sub_crs": sub_crs,
            "alpha_entropy": round(float(alpha_star[0]), 4),
            "alpha_ahp": round(float(alpha_star[1]), 4),
            "weights_compare": df_weights_cmp,
            "scores_compare": df_compare,
            "rho_ent_gam": round(rho_ent_gam, 4),
            "rho_ahp_gam": round(rho_ahp_gam, 4),
        }

    def run_sensitivity_analysis(self, n_mc: int = 1000, seed: int = 42) -> Dict[str, Any]:
        """
        执行三重敏感性分析：
        1. OAT 单因素权重扰动 (±10%, ±20%, ±30%)
        2. 蒙特卡洛模拟 (N=1000, ±20%随机扰动)
        3. 逐一剔除检验 (Leave-One-Out)
        """
        if not self.results:
            self.calculate()
        inds = self.results["active_indicators"]
        df_w = self.results["df_weights"]
        dim_col = self.hierarchy_cols[0]
        dims = self.results["dim_summary"][dim_col].tolist()
        w_base = self.results.get("w_raw", df_w["指标客观权重 (w_j)"].values).astype(float).copy()
        w_base = w_base / np.sum(w_base)
        c_base, r_base = self.calculate_topsis_with_weights(w_base)
        id_series = self.results["df_scores"][self.id_column].values

        # 1. OAT 单因素维度/指标扰动（单纯形比例重缩：确保目标维度增减 ±pct，其余维度按原比例缩放且权重和恒为 1）
        oat_records = []
        for target in dims:
            mask = (df_w[dim_col] == target).values
            W_d = float(np.sum(w_base[mask]))
            for pct in [-0.30, -0.20, -0.10, 0.10, 0.20, 0.30]:
                W_d_new = float(np.clip(W_d * (1.0 + pct), 1e-8, 1.0 - 1e-8))
                scale_other = (1.0 - W_d_new) / (1.0 - W_d) if (1.0 - W_d) > 1e-12 else 1.0
                w_pert = w_base.copy()
                w_pert[mask] = w_base[mask] * (W_d_new / W_d) if W_d > 1e-12 else w_base[mask]
                w_pert[~mask] = w_base[~mask] * scale_other
                c_p, r_p = self.calculate_topsis_with_weights(w_pert)
                max_shift = int(np.max(np.abs(r_p - r_base)))
                rho = float(pd.Series(c_p).rank().corr(pd.Series(c_base).rank()))
                oat_records.append({
                    "扰动对象": target,
                    "扰动幅度": f"{pct*100:+.0f}%",
                    "最大排名偏移": max_shift,
                    "Spearman rho": round(rho, 4),
                })

        # 2. 蒙特卡洛模拟 (N=1000, ±20%随机扰动)
        rng = np.random.default_rng(seed)
        mc_c_mat = np.zeros((n_mc, len(id_series)), dtype=float)
        mc_rhos = []
        for i in range(n_mc):
            factors = rng.uniform(0.80, 1.20, size=len(w_base))
            w_mc = w_base * factors
            c_mc, _ = self.calculate_topsis_with_weights(w_mc)
            mc_c_mat[i, :] = c_mc
            mc_rhos.append(float(pd.Series(c_mc).rank().corr(pd.Series(c_base).rank())))

        mc_summary = pd.DataFrame({
            self.id_column: id_series,
            "基准 Ci": c_base,
            "基准排名": r_base,
            "MC均值": np.round(np.mean(mc_c_mat, axis=0), 4),
            "MC标准差": np.round(np.std(mc_c_mat, axis=0, ddof=1), 4),
            "95%CI下界": np.round(np.percentile(mc_c_mat, 2.5, axis=0), 4),
            "95%CI上界": np.round(np.percentile(mc_c_mat, 97.5, axis=0), 4),
        })

        # 3. 逐一剔除检验 (Leave-One-Out)
        loo_records = []
        for idx_drop, drop_ind in enumerate(inds):
            sub_cfg = self.config_df[self.config_df["是否启用"]].copy()
            sub_cfg.loc[sub_cfg["指标名称"] == drop_ind, "是否启用"] = False
            sub_eng = UniversalTopsisEngine(
                data_df=self.raw_data,
                config_df=sub_cfg,
                id_column=self.id_column,
                epsilon=self.epsilon,
                impute_method=self.impute_method,
            )
            sub_res = sub_eng.calculate()
            c_sub = sub_res["df_scores"]["相对贴近度 (C值)"].values
            r_sub = sub_res["df_scores"]["综合历史排名"].values
            max_shift = int(np.max(np.abs(r_sub - r_base)))
            rho = float(pd.Series(c_sub).rank().corr(pd.Series(c_base).rank()))
            loo_records.append({
                "剔除指标": drop_ind,
                "最大排名偏移": max_shift,
                "Spearman rho": round(rho, 4),
            })

        return {
            "oat_df": pd.DataFrame(oat_records),
            "mc_summary": mc_summary,
            "mc_c_mat": mc_c_mat,
            "mc_mean_rho": round(float(np.mean(mc_rhos)), 4),
            "mc_min_rho": round(float(np.min(mc_rhos)), 4),
            "loo_df": pd.DataFrame(loo_records),
        }
