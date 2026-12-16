<div align="center">

<img src="assets/banner.svg" alt="agent-eval-pipeline banner" width="100%" />

# agent-eval-pipeline

**把复杂办公与财务文档任务转化为抗作弊冻结基准、机械对抗门禁、办公工作区快照复现与 Harbor / DPO 训练数据——零模型密钥即可离线验证全链路。**

[![CI](https://github.com/zizhengpeng-code/agent-eval-pipeline/actions/workflows/ci.yml/badge.svg)](https://github.com/zizhengpeng-code/agent-eval-pipeline/actions/workflows/ci.yml)
[![Python 3.9+](https://img.shields.io/badge/python-3.9+-3776AB?logo=python&logoColor=white)](https://www.python.org/)
[![Offline Excel AST](https://img.shields.io/badge/verifier-offline%20Excel%20AST-0ea5e9)](scripts/pack_gate.py)
[![Gate 1-5 Mill](https://img.shields.io/badge/mill-Gate%201--5%20adversarial-8b5cf6)](expert_forge/mill_gate.py)
[![Companion to RepoForge](https://img.shields.io/badge/companion-RepoForge-10b981)](https://github.com/zizhengpeng-code/RepoForge)
[![License: MIT](https://img.shields.io/badge/license-MIT-green.svg)](LICENSE)

**简体中文** · [English](README.md) · [方法论文档](docs/methodology.md) · [单表审题示例](examples/circular_audit/) · [姊妹仓 RepoForge](https://github.com/zizhengpeng-code/RepoForge)

</div>

---

<p align="center">
  <img src="assets/pipeline_zh.svg" alt="agent-eval-pipeline 全链路架构图" width="100%" />
</p>

## 为什么做 agent-eval-pipeline？

评测和训练处理复杂办公文件（`.xlsx` / `.docx` / `.pdf` / `.csv`）的专业 Agent 时，传统方案会撞上三堵硬墙：

1. **只读 Excel 缓存极易被“表面正确”欺骗。** 单元格缓存值显示完全正确，背后公式却可能存在自引用 `#CIRC!`、范围越界或被硬编码写死，而 CI 与沙盒容器通常没有 Excel / LibreOffice。
2. **办公岗位没有现成单元测试，纯静态审题防不住 Reward Hacking。** 仅靠人工扫一眼 Rubric，既拦不住“带循环报错却拿高分”的假正样本（FP），也容易因表述歧义误杀合理替代写法（FN）。
3. **评测结果与训练数据两张皮。** 跑完多模型盲测只剩几份报告，没法自动分桶入池、无法抽取脱敏失败模式反哺下一轮搜题与工作区快照复现，也无法直接导出给 Harbor / TRL / verl 消费。

| 能力维度 | 常见人工 / 朴素脚本评测 | `agent-eval-pipeline` + `expert_forge` |
| :--- | :--- | :--- |
| **公式真实性校验** | 仅读单元格缓存或依赖本机 Excel/LibreOffice | **离线 Excel AST 重算引擎**（25+ 财务/查找函数、数组广播、精准捕获 `#CIRC!` 与缓存造假） |
| **任务包防剧透与防漂移** | 题面泄露提示、事后改题无痕 | **Gate 1–2 自动防剧透拦截** + **SHA-256 先冻结后盲测**（篡改 1 字节立即阻断） |
| **验题去噪（Mill）** | 纯静态看 Rubric 放行，无法保证判分有效 | **Gate 5 机械对抗门禁**：自动实测 `golden` 0错、`nop` 必败、`traps` 3/3 必拦、`alt` 1/1 必过 |
| **规则治理与分桶** | 阈值硬编码在脚本里，靠肉眼挑题 | 单源真值 **`rules_registry.py`**（12 条不变量自检）+ **`bucket`** 自动分流（仅 `disputed` 交专家） |
| **数据飞轮与训练导出** | 评测结束即止步 | 零实体泄露 **`failure_cards.jsonl`** + **`target-rank`** 靶向重排 + **`snapshot`** 办公快照复现 + **Harbor / 0 报错 DPO** |

---

## 双轨架构：与 RepoForge 互补拼齐 MiniMax-M4 §6

本仓库与代码工程轨姊妹仓库 [**RepoForge**](https://github.com/zizhengpeng-code/RepoForge) 共享同一套顶层范式（参考 *MiniMax-M4*, `arXiv:2612.11484` Section 6 的 **Harbor 三元组 + MSynth 四通道数据飞轮 + Mill 验题闭环**），分别攻克两类截然不同的 Agent 环境：

| 层次 | 编码轨：[**RepoForge**](https://github.com/zizhengpeng-code/RepoForge) | 办公 / 财务轨：**`agent-eval-pipeline`（本仓库）** |
| :--- | :--- | :--- |
| **核心场景** | Coding / SWE（强确定性代码世界） | Cowork / Finance / Office（弱结构化专业办公世界） |
| **执行沙盒（`World`）** | Air-gapped Docker 代码容器 | 仓外隔离多格式文档沙盒（`.pdf` / `.xlsx` / `.docx` / `.csv` / `.txt`） |
| **MSynth 数据飞轮** | 仓库挖掘 + 失败卡回流 + `repoforge snapshot` | 公开素材挖掘 + **`target-rank` 失败卡靶向重排** + **`snapshot` 办公工作区快照复现** |
| **验证神谕（`Verifier`）** | 确定性单测（`BranchCov-Reset` + 官方单测 Oracle） | **混合验证**：离线 Excel AST 重算断言 + 原子二元 100 分 Rubric |
| **验题闭环（`Mill`）** | `Author → Solver → Reviewer` + 离线单测自进化 | **Gate 1–5 机械对抗门禁** + 拒绝纯静态放行 + 争议路由领域专家 |
| **下游生态协议** | Harbor 目录 + `dpo_pairs.jsonl` + `failure_cards` | **完全同构**：Harbor 三元组（含独立可执行 `tests/verify.py`）+ `dpo_pairs.jsonl` + `failure_cards.jsonl` |

---

## 30 秒快速体验（无需任何 API Key）

仅需 Python 3.9+ 与 `openpyxl`（零模型密钥，100% 合成数据，3 秒跑完）：

```bash
git clone https://github.com/zizhengpeng-code/agent-eval-pipeline.git
cd agent-eval-pipeline
python3 -m pip install -r requirements.txt

# 1. 从一道 Excel 题开始：缓存显示 600，AST 重算抓出 Expenses!B5 自引用（40 分 vs 100 分）
python3 examples/circular_audit/run.py

# 2. 全链路端到端合成演示：Gate 1–5 对抗验题 -> 遥测惩罚 -> 脱敏失败卡 -> 分桶 -> Harbor/DPO -> target-rank -> snapshot 快照复现
python3 examples/run_expert_forge_demo.py

# 3. 校验全部 4 套 Profile × 12 条形式化不变量，并运行 18 项完整单元测试
python3 -m expert_forge verify-rules
python3 -m unittest discover -s tests -v
```

*(也可单独运行 `python3 examples/build_toy_demo.py` 生成最小多文件对账任务包。)*

---

## 真实运行输出展示

以下均来自本仓库零密钥示例的真实输出（无虚构数字）：

### 1. 离线 AST 抓出“缓存正确但公式自引用”的隐蔽错误（`examples/circular_audit/run.py`）

费用表三笔明细合计 `600`，合计格 `Expenses!B5` 缓存也显示 `600`，但实际公式为 `=SUM(B2:B5)`：

```json
{
  "errors": [
    {
      "sheet": "Expenses",
      "coord": "B5",
      "formula": "=SUM(B2:B5)",
      "error": "#CIRC!（检测到公式循环引用）"
    }
  ],
  "reference":  { "score": 100, "circular_cells": 60, "corrected_total": 40 },
  "cache_only": { "score":  40, "circular_cells":  0, "corrected_total": 40 }
}
```

### 2. Gate 5 机械对抗门禁 + 遥测塑形 + 失败卡靶向重排 + 快照复现（`examples/run_expert_forge_demo.py`）

```text
✅ Gate 1 & 2 验收通过 & SHA-256 冻结指纹 10 个文件逐字节一致
✅ Gate 5 对抗门禁：golden=True · nop拦截=True · traps捕获=3/3 · alternatives通过=1/1
✅ 自动分桶：bucket=gold_pool（tier_gap=56.0 分，0 越界）
✅ DPO 导出：共 1 对（model_alpha[100分, 0错] vs model_gamma[44分, 超时+缺件]；
             自动排除 89 分但暗藏 11 处 #CIRC! 的 model_beta 进入 chosen 池）
Harbor verify (ground_truth):       rc=0 | mechanical_passed=True  reward=1.0  checks=4/4
Harbor verify (model_beta #CIRC!):  rc=1 | mechanical_passed=False reward=0.75 checks=3/4
Targeted Rank order:                ['C2', 'C1', 'C3'] (matched=2/3，强档靶向置顶且弱档不越级)
Snapshot Harbor verify:             rc=0 | mechanical_passed=True  reward=1.0  checks=4/4
```

| 批次 | 模型标签 | 引擎 | 耗时(s) | 缓存命中率 | 截断 | 修补连击 | 公式/报错/缓存 | 原始分 | 行为惩罚 | 塑形分 |
| :--- | :--- | :--- | ---: | ---: | ---: | ---: | :---: | ---: | ---: | ---: |
| `run_01` | `model_alpha` | `codex` | 312.4 | 92.9% | 0 | 1 | `42 / 0 / 42` | **100.0** | `-0` | **100.0** |
| `run_01` | `model_beta` | `codex` | 365.0 | 90.8% | 0 | 1 | `42 / 11 / 31` | **89.0** | `-0` | **89.0** |
| `run_01` | `model_gamma` | `openai_compat` | 1801.5 | 95.0% | 1 | 10 | `42 / 6 / 0` | **44.0** | `-25.0` | **19.0** |

### 3. 零实体泄露的脱敏失败回流提示（`targeting_hints.json`）

```json
{
  "deidentified": true,
  "card_count": 4,
  "recommended_search_modifiers": ["多表勾稽", "调整分录", "税会联动", "税会差异", "核查意见", "差错更正"],
  "recommended_trap_blueprints": [
    {
      "pattern_id": "EXCEL_CIRCULAR_RANGE_DEPENDENCY",
      "category": "formula_engineering",
      "blueprint": "在调整分录表同时包含业务分录与税会派生分录，检验模型是否主动切片隔离汇总区间。"
    }
  ]
}
```

---

## CLI 速查表

### 基础门禁、公式重算与公平盲测（`scripts/`）

| 命令 | 用途 |
| :--- | :--- |
| `python3 scripts/pack_gate.py validate-task <task_dir>` | Gate 1 & 2 验收（防剧透、多格式材料、100 分 Rubric、GT 0 报错） |
| `python3 scripts/pack_gate.py freeze-task <task_dir> --out <freeze.json>` | 对任务包生成 SHA-256 冻结指纹 |
| `python3 scripts/pack_gate.py verify-freeze <task_dir> --freeze <freeze.json>` | 逐字节核验任务包未发生篡改 |
| `python3 scripts/pack_gate.py recalc-xlsx <file.xlsx> [--json-out <out.json>]` | 离线 AST 重算任意 `.xlsx` 公式并校验缓存一致性 |
| `python3 scripts/run_blind_eval.py --task-pack ... --freeze ... --runs-dir ... --models-config models.json` | 校验冻结后启动多模型隔离盲测并自动审计落盘 |
| `python3 scripts/pack_gate.py validate-eval <eval_dir> --rubric <rubric.xlsx>` | Gate 3 & 4 验收评测包与交付记录 |

### 对抗验题、数据飞轮与生态导出（`python3 -m expert_forge`）

| 命令 | 用途 |
| :--- | :--- |
| `python3 -m expert_forge profiles` / `verify-rules` | 列出声明式规则 Profile，并校验 12 条形式化不变量 |
| `python3 -m expert_forge mill <task_dir> [--freeze <freeze.json>] [--profile ...]` | Gate 1–2 + 冻结核验 + Gate 5 机械对抗 + Rubric 只读建议单与三态路由 |
| `python3 -m expert_forge telemetry <task_root>` | 解析 OpenAI 兼容 / Codex CLI 运行日志，提取截断、修补循环与行为惩罚 |
| `python3 -m expert_forge failure-cards <task_root> --out <cards.jsonl> --hints-out <hints.json>` | 抽取严格脱敏失败卡片与定向挖掘建议 |
| `python3 -m expert_forge target-rank --cards <cards.jsonl> --candidates <cand.jsonl> [--out <ranked.json>]` | 用脱敏失败卡 / 靶向提示 / 分桶报告对上游候选素材做确定性靶向加权重排 |
| `python3 -m expert_forge snapshot <ws_dir> --query "..." --out-dir <out> [--redact-terms ... --export-harbor ...]` | 本地办公目录快照复现：前置防剧透与敏感词零残留门禁 -> 打包 / Gate 5 / 冻结 / Harbor 导出 |
| `python3 -m expert_forge bucket <task_root> [--profile ...]` | 综合门禁、梯队分差与跨次漂移自动分桶入池 |
| `python3 -m expert_forge export-harbor <task_dir> --out <harbor_dir>` | 只读导出标准 Harbor 三元组（内嵌自包含可执行 `tests/verify.py`） |
| `python3 -m expert_forge export-dpo <task_root> --out <dpo.jsonl>` | 导出高纯度 DPO 偏好对（严格要求 `chosen` 为 0 报错完整交付） |
| `python3 -m expert_forge pipeline <task_root> --out-dir <dir>` | 一键只读执行全链路体检、报告生成与 Harbor / DPO 导出 |

<details>
<summary><strong>展开查看多模型在线盲测配置与产物目录说明</strong></summary>

```bash
export OPENAI_API_KEY="你的密钥"
cp models.example.json models.json
```

单模型落盘结构：

```text
<runs-dir>/<run_id>/<label>/
├── input_manifest.json   # 输入文件 SHA-256 核对记录
├── prompt_used.txt       # 实际下发的中性提示词快照
├── 运行事件.jsonl         # 完整多轮交互与工具调用轨迹
├── 最终回复.md            # 模型最终总结回复
├── workspace/output/     # 模型产出的全部交付文件
├── audit_summary.json    # 越界/联网关键词扫描 + .xlsx AST 重算审计
└── meta.json             # 起止时间、耗时、退出码与 token 统计
```

</details>

<details>
<summary><strong>展开查看仓库目录结构</strong></summary>

```text
.
├── .github/workflows/ci.yml         # Python 3.10 / 3.11 / 3.12 自动 CI（代码兼容 3.9+）
├── assets/                          # Banner 与中英文全链路矢量架构图
├── docs/methodology.md              # 任务构建、五道门禁、公平盲测与双轨方法论
├── expert_forge/                    # 对抗验题、遥测、数据飞轮、分桶与 Harbor/DPO 导出引擎
│   ├── rules_registry.py            # 声明式规则单源真值与 12 条不变量校验
│   ├── mill_gate.py                 # Gate 5 机械对抗门禁与三态审题路由
│   ├── telemetry.py                 # 双格式轨迹遥测、行为惩罚与脱敏 Failure Cards
│   ├── targeting.py                 # MSynth Targeted #1/#2 失败卡靶向重排与脱敏校验
│   ├── snapshot.py                  # MSynth Targeted #3 本地办公工作区快照复现器
│   ├── bucketing.py                 # 任务自动分桶与准入治理
│   ├── exporters.py                 # 标准 Harbor 三元组与 DPO JSONL 导出器
│   └── cli.py / __main__.py         # 统一 CLI 入口
├── scripts/
│   ├── pack_gate.py                 # Gate 1–4 验收、SHA-256 冻结与离线 Excel AST 重算
│   ├── openai_compat_agent.py       # OpenAI 兼容多轮 Function Calling 隔离 Agent
│   └── run_blind_eval.py            # 统一公平盲测编排器
├── examples/
│   ├── circular_audit/              # 单工作簿循环引用审题、冻结输入与逐项判分示例
│   ├── build_toy_demo.py            # 多文件对账合成任务包示例
│   └── run_expert_forge_demo.py     # 零密钥全链路对抗验题、飞轮重排、快照复现与 Harbor/DPO 示例
├── tests/
│   ├── test_circular_audit.py       # 审题示例与冻结判分单测
│   ├── test_pack_gate_recalc.py     # Excel 公式与数组运算单测
│   ├── test_security_and_gates.py   # 循环引用、缓存造假、冻结篡改与路径逃逸负向测试
│   └── test_expert_forge.py         # 规则不变量、Gate 5 对抗、target-rank、snapshot 与 Harbor/DPO 测试
├── models.example.json
├── requirements.txt
└── LICENSE
```

</details>

---

## Anti-Contamination

本仓库仅包含通用评测与质控框架及 100% 合成示例，不包含任何真实业务题库、私有 `ground_truth` 或真实模型盲测日志。建议将生产题库存放在独立私有仓库中管理，避免基准泄露。

---

Released under the [MIT License](LICENSE).
