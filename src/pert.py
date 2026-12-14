"""PERT 三点估算与标准 Beta-PERT 概率分布模块。"""
from typing import Optional, Tuple
import numpy as np
from scipy.stats import beta as scipy_beta


def pert_expected(a: float, m: float, b: float, lam: float = 4.0) -> float:
    """计算 PERT 期望工期 E(T) = (a + λm + b) / (λ + 2)，默认 λ=4。"""
    return (a + lam * m + b) / (lam + 2.0)


def pert_variance(a: float, m: float, b: float, lam: float = 4.0) -> float:
    """计算 Beta-PERT 理论方差：((μ - a)(b - μ)) / (λ + 3)。"""
    if b <= a:
        return 0.0
    mu = pert_expected(a, m, b, lam=lam)
    return (mu - a) * (b - mu) / (lam + 3.0)


def pert_alpha_beta(
    a: float, m: float, b: float, lam: float = 4.0
) -> Tuple[Optional[float], Optional[float]]:
    """计算标准 Beta-PERT 分布形状参数 α 和 β；当 a=m=b 时返回 (None, None) 避免除零。"""
    if not (0.0 < a <= m <= b):
        raise ValueError(f"非法三点工期参数: a={a}, m={m}, b={b}")
    if b == a:
        return None, None
    span = b - a
    alpha = 1.0 + lam * (m - a) / span
    beta_param = 1.0 + lam * (b - m) / span
    return float(alpha), float(beta_param)


def sample_beta_pert_from_uniform(
    u_matrix: np.ndarray,
    a_arr: np.ndarray,
    m_arr: np.ndarray,
    b_arr: np.ndarray,
    lam: float = 4.0,
) -> np.ndarray:
    """基于给定均匀随机数矩阵 U ∈ (0,1)^(N×K)，通过 Beta 逆 CDF 向量化生成任务工期矩阵。

    采用统一均匀随机数逆变换以便 E2 基线与 E4 干预情景共享共同随机数（CRN）。
    """
    u = np.asarray(u_matrix, dtype=np.float64)
    a = np.asarray(a_arr, dtype=np.float64)
    m = np.asarray(m_arr, dtype=np.float64)
    b = np.asarray(b_arr, dtype=np.float64)

    if u.ndim != 2 or u.shape[1] != a.shape[0]:
        raise ValueError("均匀随机数矩阵维度与任务数不匹配")

    n_sim, n_tasks = u.shape
    durations = np.empty((n_sim, n_tasks), dtype=np.float64)

    for j in range(n_tasks):
        aj, mj, bj = float(a[j]), float(m[j]), float(b[j])
        alpha, beta_param = pert_alpha_beta(aj, mj, bj, lam=lam)
        if alpha is None or beta_param is None:
            # 确定性任务（a=m=b）直接赋值，避免除零
            durations[:, j] = aj
        else:
            x = scipy_beta.ppf(u[:, j], alpha, beta_param)
            d = aj + (bj - aj) * x
            # 消除极端浮点舍入越界
            durations[:, j] = np.clip(d, aj, bj)

    return durations
