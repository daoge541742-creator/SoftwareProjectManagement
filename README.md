# SoftwareProjectManagement

研究生《软件工程管理》课程期末研究项目（题目一：基于蒙特卡洛模拟的软件项目工期风险评估）。

研究主题：**《基于蒙特卡洛模拟的工业数字化管理平台项目工期风险评估研究》**

---

## 1. 项目介绍

本项目面向工业数字化管理平台（涵盖需求与设计、登录认证、RBAC 权限、项目管理、任务管理、告警管理、前后端联调、功能及安全专项测试与上线验收）的中小型前后端分离研发交付情景，构建了包含 **18 项 WBS 工作任务** 与 **23 条完成—开始（FS）依赖关系** 的任务网络模型，用于量化评估软件项目工期不确定性、识别高风险瓶颈任务并对比不同风险管控策略的效果。

> **数据边界说明**：本项目中的 WBS 任务拆解、依赖关系与 PERT 三点工期（`data/tasks.csv`）均基于工业数字化管理平台业务场景构造，属于教学情景估算假设，**并非真实历史开发工时日志**，亦未引入原平台 Java/Vue 源码或个人敏感信息。

---

## 2. 研究方法

本项目依次开展 **E1～E5** 五组定量实验：

1. **E1 · 传统 CPM 基准实验（`src/cpm.py`）**：沿有向无环图（DAG）拓扑序执行正/反向递推，分别以最可能工期 `m`（主基准）和 PERT 期望工期 `E(T) = (a + 4m + b) / 6`（辅助基准）计算 `ES/EF/LS/LF/TF`，并完整枚举所有关键路径。
2. **E2 · Beta-PERT 蒙特卡洛仿真（`src/pert.py`, `src/monte_carlo.py`）**：采用标准 Beta-PERT 分布（权重参数 `λ = 4`，`α = 1 + λ(m-a)/(b-a)`，`β = 1 + λ(b-m)/(b-a)`，对 `a=m=b` 单独处理防除零），基于固定随机种子 `20261214` 生成 `50,000 × 18` 均匀随机矩阵并通过逆 CDF 抽样；使用 NumPy 对全部 50,000 轮随机工期执行全矩阵拓扑重算，统计均值、标准差、分位数（P50/P80/P90/P95）及多截止工期下的按期完工概率与 Wilson 95% 置信区间。
3. **E3 · 敏感度与关键度联合分析（`src/sensitivity.py`）**：计算全部 18 项任务的 Pearson 线性相关系数 `r`、Spearman 秩相关系数 `ρ` 及动态关键度指数 `CI`（每轮零总时差频率），区分“波动驱动敏感度”与“瓶颈关键频率”。
4. **E4 · 风险管控与缓解对比（`src/risk_control.py`）**：使用独立筛选样本（`seed = 20261215`, `N = 50,000`）按 Spearman `|ρ|` 选出前三高敏感度任务，保持原始 `data/tasks.csv` 不变，利用共同随机数（CRN）配对对比四类情景：`S0`（原始基准）、`S1`（仅设置期限缓冲）、`S2`（高风险任务不确定性区间缩减 50%）与 `S3`（联合策略）。
5. **E5 · 模拟稳定性检验（`src/monte_carlo.py`）**：考察 `1,000 / 5,000 / 10,000 / 50,000` 嵌套前缀统计量波动，并以独立随机种子 `20261216`（50,000 次）进行经验交叉复核。

---

## 3. 目录结构

```text
SoftwareProjectManagement/
├── configs/
│   └── experiment_config.yaml        # 仿真参数、截止期限规则与风险情景配置
├── data/
│   └── tasks.csv                     # 冻结的 18 项 WBS 任务、依赖及 PERT 三点估算
├── docs/                             # 案例定义、WBS 设计、实验协议与审计报告
├── report/
│   └── build_report.py               # 基于实测结果表格与图表生成学术报告脚本
├── results/
│   ├── figures/                      # E1–E5 高清图表（300 DPI PNG + 矢量 SVG）
│   └── tables/                       # E1–E5 完整统计表格（CSV）与汇总（JSON）
├── src/
│   ├── task_validation.py            # 任务表读取与 DAG 结构校验
│   ├── cpm.py                        # E1 通用 CPM 正反向递推与多关键路径枚举
│   ├── pert.py                       # Beta-PERT 参数与逆 CDF 向量化抽样
│   ├── monte_carlo.py                # E2/E5 向量化蒙特卡洛引擎与稳定性检验
│   ├── sensitivity.py                # E3 Pearson/Spearman 敏感度与关键度 CI
│   ├── risk_control.py               # E4 独立筛选与 CRN 风险缓解情景对比
│   └── visualization.py              # 全部实验图表绘制（支持中文与 300 DPI）
├── tests/
│   ├── test_task_validation.py       # 11 项数据结构与边界校验测试
│   └── test_experiments.py           # 6 项人工可核验网络与算法性质测试
├── main.py                           # 一键实验入口（校验 + E1～E5 全部实验与绘图）
├── requirements.txt                  # Python 依赖列表
├── .gitignore                        # 排除缓存、参考资料及提交打包文件
└── README.md
```

---

## 4. 环境配置与运行命令

- **Python 环境**：建议 Python 3.10+（已于 Linux Python 3.13.5 与 Windows Python 3.14.7 验证）。
- **安装依赖**：

```bash
python -m pip install -r requirements.txt
```

- **一键运行全部实验（E1～E5）**：

```bash
python main.py
```

- **运行全部 17 项单元测试**：

```bash
python -m unittest discover -s tests -v
```

---

## 5. 主要实验结果

### 5.1 E1 与 E2 核心对比

| 评估方法 | 总工期/均值（工作日） | 标准差 | P50 | P90 | 主期限 `D0=41` 按期率 |
|---|---:|---:|---:|---:|---:|
| 传统 CPM（最可能工期 `m`） | 36.00 | 0.00 | 36.00 | 36.00 | —（点估计 100%） |
| PERT 期望工期 CPM（`E(T)`） | 38.33 | 0.00 | 38.33 | 38.33 | —（点估计 100%） |
| Beta-PERT 蒙特卡洛（`N=50,000`） | **38.78** | **2.74** | **38.72** | **42.36** | **78.91%**（延期风险 21.09%） |

- 若按 `CPM(m)=36` 天直接承诺交付，实际按期完工概率仅为 **15.62%**；`D=39` 天为 **53.96%**；`D0=41` 天为 **78.91%**（Wilson 95% CI `[78.55%, 79.26%]`）；`D=46` 天为 **99.52%**。

### 5.2 E3 敏感度与关键度前五任务（主样本 `seed=20261214`）

| 排名 | 任务编号与名称 | Spearman `ρ` | Pearson `r` | 关键度指数 `CI` |
|---:|---|---:|---:|---:|
| 1 | `P` 缺陷修复与复测 | 0.4440 | 0.4592 | 100.00% |
| 2 | `M` 前后端联调 | 0.3898 | 0.4004 | 100.00% |
| 3 | `E` 登录认证开发 | 0.3345 | 0.3435 | 99.996% |
| 4 | `H` 任务管理开发 | 0.3303 | 0.3397 | 99.82% |
| 5 | `G` 项目管理开发 | 0.3290 | 0.3370 | 99.82% |

> 说明：`F（RBAC 权限开发，3/5/9）` 虽跨度达 6 天，但因与 `G→H→I` 并行具备 5 天时差，实际 `CI` 仅 **0.17%**（`ρ=-0.0022`），表明高波动非关键任务并不主导总体延期风险。

### 5.3 E4 风险管控情景对比（独立筛选 `P, M, G` + CRN 配对）

| 情景 | 承诺期限 | 均值（天） | 标准差（天） | P90（天） | 承诺期按期率 |
|---|---:|---:|---:|---:|---:|
| `S0` 原始基准情景 | 41 天 | 38.78 | 2.74 | 42.36 | 78.91% |
| `S1` 仅设置工期缓冲 | 43 天 | 38.78 | 2.74 | 42.36 | 93.56% |
| `S2` 降低高风险任务不确定性（50%） | 41 天 | 38.27 | 2.18 | 41.11 | 89.12% |
| `S3` 缓解措施 + 工期缓冲联合 | 43 天 | 38.27 | 2.18 | 41.11 | 98.35% |

---

## 6. 主要可视化图表

- **WBS 任务依赖网络图**：`results/figures/task_network.png`
- **E1 CPM 关键路径网络图**：`results/figures/cpm_critical_path.png`
- **E2 工期概率分布直方图与 CDF**：`results/figures/mc_duration_distribution.png`
- **E2 不同截止期限按期完工概率曲线**：`results/figures/deadline_probability_curve.png`
- **E3 任务敏感度排名条形图**：`results/figures/sensitivity_ranking.png`
- **E3 任务关键度指数分布图**：`results/figures/criticality_index.png`
- **E4 风险缓解对比图**：`results/figures/risk_control_comparison.png`
- **E5 模拟经验稳定性趋势图**：`results/figures/simulation_stability.png`

![E2 工期分布与 CDF](results/figures/mc_duration_distribution.png)
![E3 任务敏感度排名](results/figures/sensitivity_ranking.png)
![E4 风险管控效果对比](results/figures/risk_control_comparison.png)

---

## 7. 可复现性说明

1. 全部代码仅使用基于 `Path(__file__).resolve().parent` 的相对路径，无硬编码系统路径，支持 Windows 与 Linux 跨平台运行。
2. 正式仿真采用固定随机种子：`20261214`（E2/E3 主仿真与 E4 基线）、`20261215`（E4 独立任务筛选）与 `20261216`（E5 跨种子稳定性复核），通过 `numpy.random.default_rng` 与 `scipy.stats.beta.ppf` 保证结果严格可复现。
3. 全部数值结果保存在 `results/tables/`（CSV/JSON），环境版本记录于 `results/tables/environment.json`，核验结论见 `docs/final_audit_report.md`。
