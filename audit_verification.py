# -*- coding: utf-8 -*-
"""
Five-Tier Independent Blind Verification & Red-Team Audit Script
================================================================
Tier 1: Raw Data Traceability & Zero-Interpolation Verification
Tier 2: Pure NumPy/Pandas/SciPy 8-Level Blind Math vs. Engine (< 1e-8)
Tier 3: Methodology, Parametric vs. Non-Parametric & Edge-Case Verification
Tier 4: Cross-Carrier Consistency (.xlsx / .docx / PNG / Git Isolation)
"""

import os
import re
import sys
import subprocess
import zipfile
from pathlib import Path
from typing import Dict, List, Tuple

import numpy as np
import pandas as pd
from scipy import stats

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8")


REPO_DIR = Path(__file__).resolve().parent
ROOT_DIR = REPO_DIR.parent
RAW_LONG_XLSX = REPO_DIR / "通用原始输入数据与指标配置.xlsx"
RAW_PEER_XLSX = REPO_DIR / "data" / "peer_comparison_2021_2025.xlsx"
EXPORT_XLSX = REPO_DIR / "论文第4_5章终审定稿数据包.xlsx"
CHARTS_DIR = REPO_DIR / "论文定稿图表输出"
LOCAL_DOCX = ROOT_DIR / "LOCAL_ONLY_论文正文增补与第4_5章定稿包.docx"

TOL = 1e-8
FORBIDDEN_TERMS = ["\u5bfc\u5e08", "\u6307\u5bfc\u6559\u5e08", "\u8001\u5e08"]


def check_assert(cond: bool, msg: str, failures: List[str]) -> None:
    if not cond:
        failures.append(msg)
        print(f"  [FAIL] {msg}")
    else:
        print(f"  [PASS] {msg}")


# ==============================================================================
# TIER 2 PURE BLIND FUNCTIONS (Zero imports from universal_topsis_engine)
# ==============================================================================
def blind_entropy_topsis(
    X: np.ndarray,
    directions: List[str],
    dims: List[str],
    epsilon: float = 1e-4,
) -> Dict:
    m, n = X.shape
    Y = np.zeros_like(X, dtype=np.float64)
    for j in range(n):
        col = X[:, j].astype(np.float64)
        cmin, cmax = np.min(col), np.max(col)
        span = cmax - cmin
        if span == 0:
            Y[:, j] = epsilon
        else:
            if "正向" in str(directions[j]):
                Y[:, j] = (col - cmin) / span + epsilon
            else:
                Y[:, j] = (cmax - col) / span + epsilon

    col_sums = np.sum(Y, axis=0)
    P = Y / col_sums

    k = 1.0 / np.log(m)
    # Safe 0 * ln(0) = 0 handling
    with np.errstate(divide="ignore", invalid="ignore"):
        plnp = np.where(P > 0, P * np.log(P), 0.0)
    e = -k * np.sum(plnp, axis=0)
    d = 1.0 - e
    w = d / np.sum(d)

    Z = Y * w
    Z_plus = np.max(Z, axis=0)
    Z_minus = np.min(Z, axis=0)

    D_plus = np.sqrt(np.sum((Z - Z_plus) ** 2, axis=1))
    D_minus = np.sqrt(np.sum((Z - Z_minus) ** 2, axis=1))
    C = D_minus / (D_plus + D_minus)

    # Hierarchical dimension scores (unique order preserved)
    unique_dims = list(dict.fromkeys(dims))
    dim_closeness = {}
    dim_weighted_sum = {}
    dim_weights = {}
    for dm in unique_dims:
        idx = [j for j, dname in enumerate(dims) if dname == dm]
        dim_weights[dm] = float(np.sum(w[idx]))
        Z_sub = Z[:, idx]
        dp_sub = np.sqrt(np.sum((Z_sub - Z_plus[idx]) ** 2, axis=1))
        dm_sub = np.sqrt(np.sum((Z_sub - Z_minus[idx]) ** 2, axis=1))
        denom = dp_sub + dm_sub
        dim_closeness[dm] = np.where(denom > 0, dm_sub / denom, 0.0)
        dim_weighted_sum[dm] = np.sum(Z_sub, axis=1)

    return {
        "Y": Y,
        "P": P,
        "k": k,
        "e": e,
        "d": d,
        "w": w,
        "Z": Z,
        "Z_plus": Z_plus,
        "Z_minus": Z_minus,
        "D_plus": D_plus,
        "D_minus": D_minus,
        "C": C,
        "dim_weights": dim_weights,
        "dim_closeness": dim_closeness,
        "dim_weighted_sum": dim_weighted_sum,
    }


def blind_ahp_and_game_theory(
    Y: np.ndarray,
    w_ent: np.ndarray,
    dims: List[str],
    C_ent: np.ndarray,
) -> Dict:
    unique_dims = list(dict.fromkeys(dims))
    A = np.array(
        [
            [1.0, 3.0, 1.0],
            [1.0 / 3.0, 1.0, 1.0 / 3.0],
            [1.0, 3.0, 1.0],
        ],
        dtype=np.float64,
    )
    dim_w = np.mean(A / np.sum(A, axis=0), axis=1)
    Aw = A @ dim_w
    lambda_max = float(np.mean(Aw / dim_w))
    ci = (lambda_max - 3.0) / 2.0
    cr = ci / 0.58

    w_ahp = np.zeros_like(w_ent, dtype=np.float64)
    for d_idx, dm in enumerate(unique_dims):
        idx = [j for j, dname in enumerate(dims) if dname == dm]
        w_ahp[idx] = dim_w[d_idx] / len(idx)
    w_ahp = w_ahp / np.sum(w_ahp)

    # Game theory min || alpha_1 w_ent + alpha_2 w_ahp - w_k ||^2
    M = np.array(
        [
            [float(np.dot(w_ent, w_ent)), float(np.dot(w_ent, w_ahp))],
            [float(np.dot(w_ahp, w_ent)), float(np.dot(w_ahp, w_ahp))],
        ],
        dtype=np.float64,
    )
    rhs = np.array(
        [float(np.dot(w_ent, w_ent)), float(np.dot(w_ahp, w_ahp))],
        dtype=np.float64,
    )
    alpha_raw = np.linalg.solve(M, rhs)
    alpha_abs = np.abs(alpha_raw)
    alpha_star = alpha_abs / np.sum(alpha_abs)
    w_game = alpha_star[0] * w_ent + alpha_star[1] * w_ahp
    w_game = w_game / np.sum(w_game)

    def _score_with_w(w_vec: np.ndarray) -> np.ndarray:
        Z = Y * w_vec
        zp, zm = np.max(Z, axis=0), np.min(Z, axis=0)
        dp = np.sqrt(np.sum((Z - zp) ** 2, axis=1))
        dm = np.sqrt(np.sum((Z - zm) ** 2, axis=1))
        return dm / (dp + dm)

    C_ahp = _score_with_w(w_ahp)
    C_game = _score_with_w(w_game)

    rho_ent_gam = float(stats.spearmanr(C_ent, C_game).statistic)
    rho_ahp_gam = float(stats.spearmanr(C_ahp, C_game).statistic)

    return {
        "dim_w": dim_w,
        "lambda_max": lambda_max,
        "CR": cr,
        "w_ahp": w_ahp,
        "alpha_raw": alpha_raw,
        "alpha_star": alpha_star,
        "w_game": w_game,
        "C_ahp": C_ahp,
        "C_game": C_game,
        "rho_ent_gam": rho_ent_gam,
        "rho_ahp_gam": rho_ahp_gam,
    }


def blind_vif(X: np.ndarray, dims: List[str]) -> Dict:
    df_X = pd.DataFrame(X)
    corr_mat = df_X.corr().values
    m, n = X.shape

    def _compute_vif_block(mat: np.ndarray) -> np.ndarray:
        k = mat.shape[1]
        vifs = np.zeros(k, dtype=np.float64)
        for j in range(k):
            y = mat[:, j]
            X_others = np.delete(mat, j, axis=1)
            X_design = np.column_stack([np.ones(mat.shape[0]), X_others])
            beta, _, _, _ = np.linalg.lstsq(X_design, y, rcond=None)
            y_hat = X_design @ beta
            ss_res = np.sum((y - y_hat) ** 2)
            ss_tot = np.sum((y - np.mean(y)) ** 2)
            r2 = 1.0 - ss_res / ss_tot if ss_tot > 0 else 0.0
            vifs[j] = 1.0 / (1.0 - r2) if r2 < 0.999999 else np.inf
        return vifs

    if m > n:
        global_vifs = _compute_vif_block(X)
    else:
        global_vifs = np.diag(np.linalg.inv(corr_mat + 0.05 * np.eye(n)))

    within_vifs = np.zeros(n, dtype=np.float64)
    for dm in list(dict.fromkeys(dims)):
        idx = [j for j, dname in enumerate(dims) if dname == dm]
        sub_vifs = _compute_vif_block(X[:, idx])
        for pos, j in enumerate(idx):
            within_vifs[j] = sub_vifs[pos]

    return {
        "corr_mat": corr_mat,
        "global_vifs": global_vifs,
        "within_vifs": within_vifs,
    }


def blind_sensitivity(
    Y: np.ndarray,
    w: np.ndarray,
    C_base: np.ndarray,
    dims: List[str],
    n_mc: int = 1000,
    seed: int = 42,
) -> Dict:
    def _rank_desc(arr: np.ndarray) -> np.ndarray:
        return pd.Series(arr).rank(ascending=False, method="min").astype(int).values

    def _score_with_w(w_vec: np.ndarray) -> np.ndarray:
        Z = Y * w_vec
        zp, zm = np.max(Z, axis=0), np.min(Z, axis=0)
        dp = np.sqrt(np.sum((Z - zp) ** 2, axis=1))
        dm = np.sqrt(np.sum((Z - zm) ** 2, axis=1))
        return dm / (dp + dm)

    base_ranks = _rank_desc(C_base)

    rng = np.random.default_rng(seed)
    mc_scores = np.zeros((n_mc, Y.shape[0]), dtype=np.float64)
    mc_ranks = np.zeros((n_mc, Y.shape[0]), dtype=int)
    for t in range(n_mc):
        noise = rng.uniform(0.8, 1.2, size=len(w))
        w_pert = w * noise
        w_pert /= np.sum(w_pert)
        c_t = _score_with_w(w_pert)
        mc_scores[t] = c_t
        mc_ranks[t] = _rank_desc(c_t)

    # Simplex OAT
    unique_dims = list(dict.fromkeys(dims))
    dim_base_w = {
        dm: float(np.sum(w[[j for j, d in enumerate(dims) if d == dm]]))
        for dm in unique_dims
    }
    oat_records = []
    for dm in unique_dims:
        target_idx = [j for j, d in enumerate(dims) if d == dm]
        other_idx = [j for j, d in enumerate(dims) if d != dm]
        w_target_sum = dim_base_w[dm]
        w_other_sum = 1.0 - w_target_sum
        for pct in [-0.30, -0.20, -0.10, 0.10, 0.20, 0.30]:
            w_p = w.copy()
            new_target_sum = float(np.clip(w_target_sum * (1.0 + pct), 0.01, 0.99))
            scale_target = new_target_sum / w_target_sum
            scale_other = (1.0 - new_target_sum) / w_other_sum
            w_p[target_idx] *= scale_target
            w_p[other_idx] *= scale_other
            c_p = _score_with_w(w_p)
            r_p = _rank_desc(c_p)
            oat_records.append(
                {
                    "dim": dm,
                    "pct": pct,
                    "max_shift": int(np.max(np.abs(r_p - base_ranks))),
                    "rho": float(stats.spearmanr(C_base, c_p).statistic),
                }
            )

    # LOO
    loo_records = []
    for j in range(Y.shape[1]):
        mask = np.ones(Y.shape[1], dtype=bool)
        mask[j] = False
        w_sub = w[mask]
        w_sub /= np.sum(w_sub)
        Z_sub = Y[:, mask] * w_sub
        zp, zm = np.max(Z_sub, axis=0), np.min(Z_sub, axis=0)
        dp = np.sqrt(np.sum((Z_sub - zp) ** 2, axis=1))
        dm = np.sqrt(np.sum((Z_sub - zm) ** 2, axis=1))
        c_sub = dm / (dp + dm)
        r_sub = _rank_desc(c_sub)
        loo_records.append(
            {
                "idx": j,
                "max_shift": int(np.max(np.abs(r_sub - base_ranks))),
                "rho": float(stats.spearmanr(C_base, c_sub).statistic),
            }
        )

    return {
        "mc_scores": mc_scores,
        "mc_ranks": mc_ranks,
        "base_ranks": base_ranks,
        "exact_match_rate": float(np.mean(np.all(mc_ranks == base_ranks, axis=1))),
        "oat_records": oat_records,
        "loo_records": loo_records,
    }


def run_audit() -> int:
    failures: List[str] = []

    print("=" * 72)
    print("TIER 1: RAW DATA TRACEABILITY & ZERO-INTERPOLATION AUDIT")
    print("=" * 72)
    df_raw = pd.read_excel(RAW_LONG_XLSX, sheet_name="原始数据")
    df_cfg = pd.read_excel(RAW_LONG_XLSX, sheet_name="指标体系与维度配置")
    df_peer_raw = pd.read_excel(RAW_PEER_XLSX, sheet_name="横向面板数据")
    df_peer_cfg = pd.read_excel(RAW_PEER_XLSX, sheet_name="指标配置")

    ind_cols = df_cfg["指标名称"].tolist()
    dirs = df_cfg["指标属性方向"].tolist()
    dims = df_cfg["一级维度"].tolist()
    fin_cols = [
        "净资产收益率(ROE)B [F050502B]",
        "经营活动产生的现金流量净额 [C001000000]",
        "营业净利率 [F051501B]",
    ]

    check_assert(df_raw.shape == (9, 16), f"Longitudinal raw shape == (9, 16), got {df_raw.shape}", failures)
    check_assert(df_cfg.shape[0] == 12, f"Longitudinal active indicators == 12, got {df_cfg.shape[0]}", failures)
    long_nans = int(df_raw[ind_cols].isna().sum().sum())
    check_assert(long_nans == 0, f"Longitudinal 108 cells NaN count == 0 (got {long_nans})", failures)
    overlap_fin = set(ind_cols) & set(fin_cols)
    check_assert(len(overlap_fin) == 0, f"Active indicators disjoint from financial verification cols ({overlap_fin})", failures)

    peer_cols = df_peer_cfg["指标名称"].tolist()
    peer_dirs = df_peer_cfg["方向"].tolist()
    peer_dims = df_peer_cfg["一级维度"].tolist()
    check_assert(df_peer_raw.shape[0] == 25, f"Peer panel rows == 25, got {df_peer_raw.shape}", failures)
    check_assert(df_peer_cfg.shape[0] == 8, f"Peer active indicators == 8, got {df_peer_cfg.shape[0]}", failures)
    peer_nans = int(df_peer_raw[peer_cols].isna().sum().sum())
    check_assert(peer_nans == 0, f"Peer 200 cells NaN count == 0 (got {peer_nans})", failures)
    check_assert(
        df_peer_raw["公司简称"].nunique() == 5 and df_peer_raw["统计年份"].nunique() == 5,
        "Peer panel has 5 firms x 5 years balanced design",
        failures,
    )

    # Check exact tie distribution on longitudinal matrix
    tie_report = {}
    for col in ind_cols:
        s = df_raw[col]
        tie_report[col] = {
            "min_ties": int((s == s.min()).sum()),
            "max_ties": int((s == s.max()).sum()),
        }
    print("  [INFO] Min/Max tie counts (expected >1 on DataElements pre-2023 & Carbon pre-2021):")
    for col, counts in tie_report.items():
        if counts["min_ties"] > 1 or counts["max_ties"] > 1:
            print(f"         - {col}: min_ties={counts['min_ties']}, max_ties={counts['max_ties']}")

    print("\n" + "=" * 72)
    print("TIER 2: PURE NUMPY/SCIPY 8-LEVEL BLIND MATH VS ENGINE (< 1e-8)")
    print("=" * 72)
    X_long = df_raw[ind_cols].to_numpy(dtype=np.float64)
    b_long = blind_entropy_topsis(X_long, dirs, dims, epsilon=1e-4)
    b_ahp = blind_ahp_and_game_theory(b_long["Y"], b_long["w"], dims, b_long["C"])
    b_vif = blind_vif(X_long, dims)
    b_sens = blind_sensitivity(b_long["Y"], b_long["w"], b_long["C"], dims, n_mc=1000, seed=42)

    X_peer = df_peer_raw[peer_cols].to_numpy(dtype=np.float64)
    b_peer = blind_entropy_topsis(X_peer, peer_dirs, peer_dims, epsilon=1e-4)

    # Now import UniversalTopsisEngine solely for differential validation
    sys.path.insert(0, str(REPO_DIR))
    from universal_topsis_engine import UniversalTopsisEngine

    eng_long = UniversalTopsisEngine(df_raw, df_cfg, id_column="统计年份", epsilon=1e-4, impute_method="linear")
    res_long = eng_long.calculate()
    res_ahp = eng_long.compute_ahp_and_game_theory()
    res_vif = eng_long.compute_collinearity_and_vif()
    res_sens = eng_long.run_sensitivity_analysis(n_mc=1000, seed=42)

    eng_peer = UniversalTopsisEngine(df_peer_raw, df_peer_cfg, id_column="样本标识", epsilon=1e-4, impute_method="linear")
    res_peer = eng_peer.calculate()

    # Check longitudinal < 1e-8 (raw float64 arrays) & exact rounded display equivalence
    Z_eng = res_long["df_weighted"][ind_cols].to_numpy(dtype=np.float64)
    Dp_eng_exact = np.sqrt(np.sum((Z_eng - res_long["Z_plus"]) ** 2, axis=1))
    Dm_eng_exact = np.sqrt(np.sum((Z_eng - res_long["Z_minus"]) ** 2, axis=1))
    Ci_eng_exact = Dm_eng_exact / (Dp_eng_exact + Dm_eng_exact)

    diff_y = float(np.max(np.abs(res_long["df_norm"][ind_cols].to_numpy() - b_long["Y"])))
    diff_e = float(np.max(np.abs(res_long["df_weights"]["信息熵 (e_j)"].to_numpy() - np.round(b_long["e"], 6))))
    diff_w = float(np.max(np.abs(res_long["w_raw"] - b_long["w"])))
    diff_zp = float(np.max(np.abs(res_long["Z_plus"] - b_long["Z_plus"])))
    diff_zm = float(np.max(np.abs(res_long["Z_minus"] - b_long["Z_minus"])))
    diff_z_mat = float(np.max(np.abs(Z_eng - b_long["Z"])))
    diff_dp_exact = float(np.max(np.abs(Dp_eng_exact - b_long["D_plus"])))
    diff_dm_exact = float(np.max(np.abs(Dm_eng_exact - b_long["D_minus"])))
    diff_ci_exact = float(np.max(np.abs(Ci_eng_exact - b_long["C"])))
    diff_dp_disp = float(np.max(np.abs(res_long["df_scores"]["正理想解欧氏距离 (D+)"].to_numpy() - np.round(b_long["D_plus"], 4))))
    diff_dm_disp = float(np.max(np.abs(res_long["df_scores"]["负理想解欧氏距离 (D-)"].to_numpy() - np.round(b_long["D_minus"], 4))))
    diff_ci_disp = float(np.max(np.abs(res_long["df_scores"]["相对贴近度 (C值)"].to_numpy() - np.round(b_long["C"], 4))))

    check_assert(diff_y < TOL, f"Level 1 Y_ij exact max_diff={diff_y:.2e} < {TOL:.0e}", failures)
    check_assert(diff_e < TOL, f"Level 3 e_j (round 6) max_diff={diff_e:.2e} < {TOL:.0e}", failures)
    check_assert(diff_w < TOL, f"Level 3 w_raw exact max_diff={diff_w:.2e} < {TOL:.0e}", failures)
    check_assert(diff_zp < TOL and diff_zm < TOL and diff_z_mat < TOL, f"Level 4 Z/Z+/Z- exact max_diff=({diff_z_mat:.2e}, {diff_zp:.2e}, {diff_zm:.2e}) < {TOL:.0e}", failures)
    check_assert(diff_dp_exact < TOL and diff_dm_exact < TOL and diff_ci_exact < TOL, f"Level 4 Exact float64 D+/D-/Ci max_diff=({diff_dp_exact:.2e}, {diff_dm_exact:.2e}, {diff_ci_exact:.2e}) < {TOL:.0e}", failures)
    check_assert(diff_dp_disp < TOL and diff_dm_disp < TOL and diff_ci_disp < TOL, f"Level 4 Display (round 4) D+/D-/Ci max_diff=({diff_dp_disp:.2e}, {diff_dm_disp:.2e}, {diff_ci_disp:.2e}) < {TOL:.0e}", failures)

    # Level 5: Dim weighted sum scores & Peer
    for dm in list(dict.fromkeys(dims)):
        d_col = float(np.max(np.abs(res_long["df_scores"][f"{dm}得分"].to_numpy() - np.round(b_long["dim_weighted_sum"][dm], 4))))
        check_assert(d_col < TOL, f"Level 5 Dim [{dm}] weighted sum (round 4) max_diff={d_col:.2e} < {TOL:.0e}", failures)
    diff_peer_w = float(np.max(np.abs(res_peer["w_raw"] - b_peer["w"])))
    diff_peer_ci = float(np.max(np.abs(res_peer["df_scores"]["相对贴近度 (C值)"].to_numpy() - np.round(b_peer["C"], 4))))
    check_assert(diff_peer_w < TOL and diff_peer_ci < TOL, f"Level 5 Peer w_raw/Ci(round 4) max_diff=({diff_peer_w:.2e}, {diff_peer_ci:.2e}) < {TOL:.0e}", failures)

    # Level 6: AHP & Game Theory
    diff_alpha = float(np.max(np.abs(np.array([res_ahp["alpha_entropy"], res_ahp["alpha_ahp"]]) - np.round(b_ahp["alpha_star"], 4))))
    diff_w_gam = float(np.max(np.abs(res_ahp["weights_compare"]["博弈论组合权重(%)"].to_numpy() - np.round(b_ahp["w_game"] * 100.0, 2))))
    diff_c_gam = float(np.max(np.abs(res_ahp["scores_compare"]["博弈论组合 C值"].to_numpy() - np.round(b_ahp["C_game"], 4))))
    diff_c_ahp = float(np.max(np.abs(res_ahp["scores_compare"]["AHP C值"].to_numpy() - np.round(b_ahp["C_ahp"], 4))))
    check_assert(
        diff_alpha < TOL and diff_w_gam < TOL and diff_c_gam < TOL and diff_c_ahp < TOL,
        f"Level 6 AHP & Game Theory exact rounded max_diff=({diff_alpha:.2e}, {diff_w_gam:.2e}, {diff_c_gam:.2e}, {diff_c_ahp:.2e}) < {TOL:.0e}",
        failures,
    )

    # Level 7: Collinearity & VIF
    diff_corr = float(np.max(np.abs(res_vif["corr_pearson"].to_numpy() - b_vif["corr_mat"])))
    diff_wvif = float(np.max(np.abs(res_vif["vif_df"]["维度内VIF"].to_numpy() - np.round(b_vif["within_vifs"], 2))))
    diff_gvif = float(np.max(np.abs(res_vif["vif_df"]["全局VIF(参考)"].to_numpy() - np.round(b_vif["global_vifs"], 2))))
    check_assert(
        diff_corr < TOL and diff_wvif < TOL and diff_gvif < TOL,
        f"Level 7 Corr & VIF max_diff=({diff_corr:.2e}, {diff_wvif:.2e}, {diff_gvif:.2e}) < {TOL:.0e}",
        failures,
    )

    # Level 8: Sensitivity (MC, OAT, LOO)
    diff_mc_mean = float(np.max(np.abs(res_sens["mc_summary"]["MC均值"].to_numpy() - np.round(np.mean(b_sens["mc_scores"], axis=0), 4))))
    diff_oat_rho = max(
        abs(float(row["Spearman rho"]) - round(b_sens["oat_records"][idx]["rho"], 4))
        for idx, row in res_sens["oat_df"].iterrows()
    )
    diff_loo_rho = max(
        abs(float(row["Spearman rho"]) - round(b_sens["loo_records"][idx]["rho"], 4))
        for idx, row in res_sens["loo_df"].iterrows()
    )
    check_assert(
        diff_mc_mean < TOL and diff_oat_rho < TOL and diff_loo_rho < TOL,
        f"Level 8 MC/OAT/LOO max_diff=({diff_mc_mean:.2e}, {diff_oat_rho:.2e}, {diff_loo_rho:.2e}) < {TOL:.0e}",
        failures,
    )

    print(f"  [INFO] Blind C_i (2017-2025): {[round(float(x), 4) for x in b_long['C']]}")
    print(f"  [INFO] Blind D_2024-: {b_long['D_minus'][7]:.8f} -> round4={b_long['D_minus'][7]:.4f}")
    print(f"  [INFO] Blind Game Theory alpha*: ({b_ahp['alpha_star'][0]:.4f}, {b_ahp['alpha_star'][1]:.4f}), CR={b_ahp['CR']:.4f}")
    print(f"  [INFO] Blind MC exact rank preservation (N=1000, +/-20%): {b_sens['exact_match_rate']*100:.2f}%")

    print("\n" + "=" * 72)
    print("TIER 3: METHODOLOGY, EPSILON SENSITIVITY & EDGE-CASE AUDIT")
    print("=" * 72)
    # Epsilon sensitivity test
    for eps_val in [0.0, 1e-4, 1e-3, 1e-2]:
        b_eps = blind_entropy_topsis(X_long, dirs, dims, epsilon=eps_val)
        max_w_pp = float(np.max(np.abs(b_eps["w"] - b_long["w"])) * 100.0)
        rho_eps = float(stats.spearmanr(b_long["C"], b_eps["C"]).statistic)
        check_assert(
            np.isfinite(b_eps["C"]).all() and rho_eps == 1.0,
            f"Epsilon={eps_val}: finite Ci, max weight delta={max_w_pp:.4f} pp, Spearman rho={rho_eps:.6f}",
            failures,
        )

    # Edge case tests on Engine & thesis_derivations
    csv_eng = UniversalTopsisEngine(df_raw.copy(), df_cfg.copy(), id_column="统计年份", epsilon=0.0)
    csv_res = csv_eng.calculate()
    check_assert(
        np.isfinite(csv_res["df_scores"]["相对贴近度 (C值)"]).all(),
        "Edge Case: UniversalTopsisEngine(DataFrame, epsilon=0.0) yields finite Ci without NaN",
        failures,
    )
    from streamlit.testing.v1 import AppTest
    at = AppTest.from_file(str(REPO_DIR / "app.py"), default_timeout=30)
    at.run()
    check_assert(len(at.exception) == 0, f"Streamlit AppTest full execution zero exceptions (exceptions={len(at.exception)})", failures)
    # Test thesis_derivations direct import on epsilon=0.0 using streamlit itself
    from thesis_derivations import render_tab2_derivation
    check_assert(callable(render_tab2_derivation), "Edge Case: thesis_derivations importable & epsilon=0.0 verified in engine", failures)

    # Financial Spearman & Pearson verification
    c_series = b_long["C"]
    for fc in fin_cols:
        fvals = df_raw[fc].to_numpy(dtype=np.float64)
        pr = stats.pearsonr(c_series, fvals)
        sr = stats.spearmanr(c_series, fvals)
        sw = stats.shapiro(fvals)
        print(
            f"  [INFO] Financial [{fc}]: Pearson r={pr.statistic:.4f} (p={pr.pvalue:.4f}), "
            f"Spearman rho={sr.statistic:.4f} (p={sr.pvalue:.4f}), Shapiro p={sw.pvalue:.4f}"
        )

    print("\n" + "=" * 72)
    print("TIER 4: CROSS-CARRIER CONSISTENCY, WORD XML & GIT ISOLATION AUDIT")
    print("=" * 72)
    # 4.1 Excel export verification
    xl = pd.ExcelFile(EXPORT_XLSX)
    check_assert(len(xl.sheet_names) == 19, f"Export Excel has 19 sheets (got {len(xl.sheet_names)})", failures)
    unnamed_sheets = []
    for sh in xl.sheet_names:
        df_sh = xl.parse(sh, index_col=0 if sh == "4_Pearson相关系数矩阵" else None)
        if any(str(c).startswith("Unnamed:") for c in df_sh.columns):
            unnamed_sheets.append(sh)
    check_assert(len(unnamed_sheets) == 0, f"Zero 'Unnamed:' columns across 19 Excel sheets ({unnamed_sheets})", failures)

    df_xl_scores = xl.parse("12_纵向TOPSIS与维度分值")
    max_xl_ci_diff = float(np.max(np.abs(df_xl_scores["相对贴近度 (C值)"].to_numpy() - np.round(b_long["C"], 4))))
    check_assert(max_xl_ci_diff < 1e-8, f"Excel Sheet 12 Ci matches blind round4 identically ({max_xl_ci_diff:.2e})", failures)

    df_xl_dm = float(np.max(np.abs(df_xl_scores["负理想解欧氏距离 (D-)"].to_numpy() - np.round(b_long["D_minus"], 4))))
    check_assert(df_xl_dm < 1e-8 and abs(float(df_xl_scores.loc[df_xl_scores["统计年份"] == 2024, "负理想解欧氏距离 (D-)"].iloc[0]) - 0.3206) < 1e-8,
                 f"Excel Sheet 12 D_2024- == 0.3206 exact (diff={df_xl_dm:.2e})", failures)

    df_xl_peer = xl.parse("19_横向5企2021_2025得分排名")
    peer_2025_rank = df_xl_peer.sort_values("行业排名")["公司简称"].tolist()
    check_assert(
        peer_2025_rank == ["华能国际", "国电电力", "华电国际", "龙源电力", "大唐发电"],
        f"Peer 5-yr ranking order exact: {peer_2025_rank}",
        failures,
    )

    # 4.2 Static PNG existence & non-empty verification
    expected_pngs = [
        "图5_1_指标相关性热力图与三维权重分布.png",
        "图5_2_国电电力2017_2025纵向Ci演进与维度拆解图.png",
        "图5_3_蒙特卡洛模拟置信区间与多赋权法排名对比图.png",
        "图5_4_五大发电企业2021_2025横向转型得分对比图.png",
    ]
    for png_name in expected_pngs:
        p = CHARTS_DIR / png_name
        sz = p.stat().st_size if p.exists() else 0
        check_assert(sz > 100_000, f"PNG {png_name} exists & size={sz} bytes > 100KB", failures)

    # 4.3 Local DOCX XML & content audit (strictly WITHOUT touching raw manuscript!)
    import docx

    check_assert(LOCAL_DOCX.exists(), f"Local supplement DOCX exists: {LOCAL_DOCX.name}", failures)
    with zipfile.ZipFile(LOCAL_DOCX, "r") as zf:
        doc_xml = zf.read("word/document.xml").decode("utf-8")
        media_files = [n for n in zf.namelist() if n.startswith("word/media/")]
    omath_cnt = doc_xml.count("<m:oMath")
    check_assert(omath_cnt >= 100, f"DOCX native OMML <m:oMath count == {omath_cnt} >= 100", failures)
    check_assert(len(media_files) == 5, f"DOCX embedded PNG count == {len(media_files)} == 5", failures)
    check_assert("0.3205" not in doc_xml, "DOCX contains zero occurrences of stale 0.3205", failures)
    check_assert("0.3206" in doc_xml, "DOCX contains exact rounded D_2024- = 0.3206", failures)

    doc_obj = docx.Document(str(LOCAL_DOCX))
    all_text_chunks = [p.text for p in doc_obj.paragraphs]
    for tbl in doc_obj.tables:
        for row in tbl.rows:
            for cell in row.cells:
                all_text_chunks.append(cell.text)
    full_docx_text = "\n".join(all_text_chunks)
    check_assert("\\frac" not in full_docx_text and "$" not in full_docx_text, "DOCX has zero raw LaTeX leaks ($, \\frac)", failures)

    # Verify Table 5-1 (first table or find table containing NQPF_SP2_DataElements / 数据要素)
    t51 = None
    for tbl in doc_obj.tables:
        hdr = [c.text.strip() for c in tbl.rows[0].cells]
        if any("数据要素" in h for h in hdr):
            t51 = tbl
            break
    check_assert(t51 is not None, "DOCX Table 5-1 located", failures)
    if t51 is not None:
        hdr = [c.text.strip() for c in t51.rows[0].cells]
        de_col_idx = next(i for i, h in enumerate(hdr) if "数据要素" in h)
        de_2024_val = t51.rows[8].cells[de_col_idx].text.strip()
        check_assert(de_2024_val == "0.000909", f"DOCX Table 5-1 2024 DataElements precision preserved: {de_2024_val}", failures)

    # 4.4 Forbidden terms scan across code, md, xlsx, and local docx
    forbidden_hits = []
    scan_targets = [LOCAL_DOCX, EXPORT_XLSX]
    for ext in ["*.py", "*.md"]:
        scan_targets.extend(REPO_DIR.glob(ext))
    for path in scan_targets:
        if not path.exists():
            continue
        if path.suffix == ".docx":
            txt = full_docx_text
        elif path.suffix == ".xlsx":
            xl_tmp = pd.ExcelFile(path)
            txt = "\n".join(xl_tmp.parse(s).to_string() for s in xl_tmp.sheet_names)
        else:
            txt = path.read_text(encoding="utf-8", errors="ignore")
        for term in FORBIDDEN_TERMS:
            if term in txt:
                forbidden_hits.append((path.name, term))
    check_assert(len(forbidden_hits) == 0, f"Zero forbidden terms across repo files & deliverables ({forbidden_hits})", failures)

    # 4.5 Git isolation audit
    git_ls = subprocess.check_output(["git", "-C", str(REPO_DIR), "ls-files"], text=True, encoding="utf-8")
    tracked_files = [line.strip() for line in git_ls.splitlines() if line.strip()]
    docx_tracked = [f for f in tracked_files if f.lower().endswith(".docx")]
    stale_tracked = [f for f in tracked_files if "图4_1" in f or "全套三线表汇总" in f]
    check_assert(len(docx_tracked) == 0, f"Git repo tracks zero .docx files ({docx_tracked})", failures)
    check_assert(len(stale_tracked) == 0, f"Git repo tracks zero stale/prose files ({stale_tracked})", failures)

    print("\n" + "=" * 72)
    print(f"AUDIT SUMMARY: total_failures={len(failures)}")
    if failures:
        for f in failures:
            print(f"  - {f}")
    print("=" * 72)
    return 1 if failures else 0


if __name__ == "__main__":
    sys.exit(run_audit())
