# 专家级 Agent 任务构建与公平盲测方法论

本文档总结了这套管线背后的核心工程原则：如何从真实专业场景出发，构造**可自动验证、抗泄题、具备区分度**的复杂文件处理任务，并以统一口径完成多模型公平盲测。

---

## 一、核心设计原则

1. **证据闭环，不凭空编题**
   - 每个考点都必须能回溯到真实业务流程或公开操作规范；不考察模棱两可、缺乏唯一判定标准的主观题。
2. **完全虚构化，杜绝记忆作弊**
   - 公司名、人名、合同号、具体金额全部重构虚构，但前后明细账、汇总表、合同条款、邮件沟通之间保持严格的勾稽一致性。
3. **材料只给事实，题面不泄解法**
   - `reference_files/` 中只放原始业务事实（含合理噪声和跨文件冲突），绝不出现最终结论。
   - `task/task.md` 以真实同事交代工作的口吻书写，不替模型拆分解题步骤、不提示具体法规条文或公式写法。
4. **上下游耦合与二元评分点**
   - 高质量任务应包含跨文件核对（如 PDF 合同/函件 vs Excel 明细表）以及上下游联动计算（上游差错会传导至下游报表）。
   - `rubric` 采用二元客观判定（达标得满分，否则 0 分），每条只评一件事；对存在上下游依赖的评分项，注明“上游已失分时按答题人自身上游结果复核”，避免同一错误重复扣分。
   - 配套独立扣分项（如伪造不存在的依据、出现循环引用或大面积公式错误等）。

---

## 二、标准任务包与四道门禁（Gate 1 – Gate 4）

### 任务包目录约定

```text
任务包_<编号>_<名称>/
├── task/
│   └── task.md                # 任务说明（仅投放给被测模型）
├── reference_files/           # 多格式参考材料（.xlsx/.csv/.docx/.pdf/.txt）
├── ground_truth/              # 标准答案交付物（绝不投放给被测模型）
└── rubric/
    ├── rubric.xlsx            # 评分表（含动态合计公式）
    └── rubric.csv             # 结构化评分表
```

### 四道自动化门禁

| 门禁 | 阶段 | 核心检查项 |
| --- | --- | --- |
| **Gate 1** | 任务包交付前 | 目录结构完整性、多格式材料可读性、`.xlsx`/`.docx`/`.pdf` 封装合法性 |
| **Gate 2** | 任务包冻结前 | Rubric 分值精确合计 100 分、无模板占位符、GT Excel 全表 AST 重算 0 错误且 100% 匹配缓存值 |
| **Freeze** | 盲测前 | 对 `task/task.md` 与全部 `reference_files/*` 生成 SHA-256 冻结指纹，盲测前强校验 |
| **Gate 3 & 4** | 盲测评测后 | 校验评测报告完整性、被测产物（或超时缺失说明）完整落盘、Excel 重算结果与评分明细一致 |

---

## 三、公平盲测的工程纪律

1. **物理目录隔离**：运行器在 git 仓库之外新建临时隔离目录，仅拷贝 `task/task.md` 与 `reference_files/*`，并二次比对 SHA-256 与冻结指纹。
2. **中性一致提示词**：所有被测模型使用完全相同的 `USER_PROMPT`，不针对单一模型做额外提示词调优。
3. **强制审计与全量落盘**：
   - 无论正常退出、报错还是超时（`rc=124`），均在 `finally` 阶段将工作区完整归档；
   - 自动扫描工具调用轨迹是否触碰 `rubric`、`ground_truth`、`curl`、`wget` 等敏感词；
   - 自动对模型输出的 `.xlsx` 执行离线 AST 公式重算，记录真实公式数、错误数、循环引用数及缓存不一致数。
4. **如实记录部分交付**：当模型在超时上限内仅完成部分文件时，严禁人工补齐或伪造缺失文件，应如实归档已有产物并附 `缺失交付物说明.txt`，按客观 Rubric 打分。

---

## 四、进阶闭环：Gate 5 对抗验题、分桶治理与 Harbor / DPO 互通

为对齐 *MiniMax-M4*（`arXiv:2612.11484` Section 6）的数据质量闭环并与编码轨 [**RepoForge**](https://github.com/zizhengpeng-code/RepoForge) 保持下游接口同构，`expert_forge/` 在 Gate 1–4 之上补充四层工程机制：

1. **声明式规则单源真值（`rules_registry.py`）**
   - 将 Gate 1–5 门槛、分桶阈值与行为惩罚权重集中声明为可切换 Profile，并内置 12 条不变量自检，避免代码、文档与测试口径漂移。
2. **Gate 5 机械对抗门禁与三态审题（`mill_gate.py`）**
   - **拒绝纯静态放行**：在冻结前对原始任务包只读克隆到临时目录，强制实测四类对抗样本——① `golden`（0 报错、0 缓存差）、② `nop`（空交付与参考表直交均必败）、③ `traps`（缓存造假、隐蔽自引用 `#CIRC!`、去公式硬编码 100% 被拦，压低 FP）、④ `alternatives`（等价公式改写与工作表顺序重排 0 报错且核心值一致，压低 FN）。
   - 对 Rubric 歧义与红线缺口仅生成只读建议单，输出 `clean / disputed / unrecoverable` 三态结论；**绝不未经领域专家批复自动改写冻结评分标准**。
3. **过程遥测、自动分桶与脱敏失败回流（`telemetry.py` & `bucketing.py`）**
   - 统一解析 OpenAI 兼容与 Codex CLI 双格式 `运行事件.jsonl`，提取缓存命中率、单轮输出截断（`finish_reason=length`）、连续脚本修补循环与零缓存交卷等行为惩罚信号；
   - 按梯队分差、饱和天花板、跨次漂移与越界记录自动分桶（`gold_pool` / `rubric_disputed` / `saturated_drop` / `flaky_or_env_fail` / `pending_blind_eval` / `unrecoverable`）；
   - 将真实工程与跨文档失误抽象为严格脱敏的 `failure_cards.jsonl` 与 `targeting_hints.json`（零实体名、零答案泄露），反哺下一轮定向构题。
4. **MSynth 靶向数据飞轮：失败卡加权回流与办公工作区快照复现（`targeting.py` & `snapshot.py`）**
   - **Targeted #1/#2（`target-rank`）**：统一消费严格脱敏的 `failure_cards.jsonl`、`targeting_hints.json` 或 `bucket_report.json`（强制拦截 `deidentified=false`），在不改变候选素材原有质量分档的前提下，对命中高频失误模式（如跨表勾稽、税会差异、双文件一致性）的候选素材做确定性置顶重排，把盲测暴露的短板闭环反哺回上游搜题。
   - **Targeted #3（`snapshot`）**：对标编码轨 `repoforge snapshot` 与 MiniMax-M4 Workspace Snapshot Replay，将任意本地脱敏办公目录一键封装为标准任务包——打包前自动扫描剧透文件名、禁示表头与 `--redact-terms` 敏感词残留（命中即硬阻断），补齐标准答案与 Rubric 后自动执行 Gate 1–5 Mill 对抗验题、生成 SHA-256 冻结指纹并支持一键导出 Harbor 三元组；暂缺答案时输出 `draft_pending_verifier` 合规草稿骨架供专家填充，绝不虚构答案。
5. **Harbor 三元组与高纯度 DPO 导出（`exporters.py`）**
   - `export-harbor` 输出 `instruction.md + task.toml + environment/ + solution/ + tests/verify.py`（内嵌离线 Excel AST 重算引擎，可脱离主仓独立运行），与 RepoForge 编码轨 Harbor 包接口一致；
   - `export-dpo` 强制要求 `chosen` 满足 0 越界、0 公式报错、双文件完整交付，防止“高分但隐含循环引用”的样本污染偏好训练集。
