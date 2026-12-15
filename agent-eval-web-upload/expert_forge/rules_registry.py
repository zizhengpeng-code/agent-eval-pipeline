# -*- coding: utf-8 -*-
"""
声明式规则单源真值与 Profile 注册表（单源管理 Gate 1~5、分桶与行为惩罚阈值，
并内置 12 条零依赖形式化不变量校验，防止规则散落或口径漂移）。
"""

from dataclasses import asdict, dataclass, field
from typing import Any, Dict, List, Tuple


# 标准 9 大评价维度
OFFICIAL_DIMENSIONS: Tuple[str, ...] = (
    "1 关键事实准确性",
    "2 关键指标与计算准确性",
    "3 方法与业务逻辑正确性",
    "4 需求覆盖与完成度",
    "5 证据依据与可追溯性",
    "6 数据与内容的一致性",
    "7 专业判断与建议质量",
    "8 交付物可用性与适用条件",
    "9 交付规范与表达质量",
)

# Rubric 中存在歧义风险的常见主观模糊词（缺少具体数字/要件时提示专家复核）
AMBIGUOUS_RUBRIC_WORDS: Tuple[str, ...] = (
    "酌情",
    "基本合理",
    "大致正确",
    "适当说明",
    "较为充分",
    "尽量",
    "视情况",
)


@dataclass(frozen=True)
class GateThresholds:
    """Gate 1 / Gate 2 / Gate 5 机械门禁阈值。"""

    min_ref_files: int = 5
    min_ref_formats: int = 3
    min_rubric_pos_items: int = 12
    max_rubric_pos_items: int = 30
    rubric_total_points: int = 100
    max_single_item_points: int = 8
    min_deduction_items: int = 3
    max_dim9_points: int = 4
    min_instruction_rows: int = 7
    min_gt_sheets: int = 5
    min_gt_formulas: int = 30
    min_gt_docx_cn_chars: int = 2200
    min_gt_docx_tables: int = 2
    # Gate 5 对抗机械验证边界
    require_nop_fail: bool = True
    require_trap_catch: bool = True
    require_alternative_pass: bool = True
    min_traps_checked: int = 2
    max_allowed_golden_formula_errors: int = 0
    max_allowed_golden_cache_mismatch: int = 0
    forbidden_ref_filename_words: Tuple[str, ...] = (
        "复核口径",
        "解题口径",
        "答题口径",
        "评分口径",
        "解题指南",
        "参考答案",
    )
    forbidden_ref_header_words: Tuple[str, ...] = (
        "选修组",
        "计划计入",
        "是否计入",
        "计入系数",
        "复核结论",
        "建议更正",
    )


@dataclass(frozen=True)
class BucketingThresholds:
    """自动分桶（Task Bucketing）与稳定性准入阈值。"""

    min_tier_gap: float = 20.0
    saturated_all_models_floor: float = 95.0
    min_top_tier_score: float = 75.0
    max_cross_run_drift: float = 5.0
    disputed_sensitivity_gap: float = 5.0
    max_env_violations: int = 0
    max_all_timeout_ratio: float = 0.67


@dataclass(frozen=True)
class TelemetryPenaltyWeights:
    """过程遥测行为惩罚权重（只作为辅助塑形信号，不覆盖原始 Rubric 得分）。"""

    truncation_penalty_per_hit: float = 2.0
    max_truncation_penalty: float = 6.0
    patch_loop_trigger_streak: int = 8
    patch_loop_penalty: float = 5.0
    zero_cache_formula_penalty: float = 3.0
    timeout_penalty: float = 10.0
    missing_deliverable_penalty: float = 10.0
    env_violation_penalty: float = 20.0
    max_total_behavioral_penalty: float = 25.0


@dataclass(frozen=True)
class ExpertRuleProfile:
    """专家办公任务统一规则配置 Profile。"""

    name: str
    description: str
    gates: GateThresholds = field(default_factory=GateThresholds)
    bucketing: BucketingThresholds = field(default_factory=BucketingThresholds)
    telemetry: TelemetryPenaltyWeights = field(default_factory=TelemetryPenaltyWeights)
    dpo_min_score_margin: float = 15.0

    def to_dict(self) -> Dict[str, Any]:
        return asdict(self)


PROFILE_REGISTRY: Dict[str, ExpertRuleProfile] = {
    "flagship_default": ExpertRuleProfile(
        name="flagship_default",
        description="默认旗舰办公/专业岗位任务标准（Gate 1~5、先冻结后盲测与 Mill 对抗门禁）",
    ),
    "flagship_finance": ExpertRuleProfile(
        name="flagship_finance",
        description="财务/会计/审计高复杂度多表联动任务标准（更高材料多样性与公式下限）",
        gates=GateThresholds(
            min_ref_files=6,
            min_ref_formats=4,
            min_gt_sheets=6,
            min_gt_formulas=100,
        ),
        bucketing=BucketingThresholds(
            min_tier_gap=20.0,
            saturated_all_models_floor=96.0,
            min_top_tier_score=80.0,
        ),
    ),
    "flagship_office": ExpertRuleProfile(
        name="flagship_office",
        description="综合办公/运营/教务多文档跨页核对任务标准（兼容 5+ 份多格式材料与长文档暗坑）",
        gates=GateThresholds(
            min_ref_files=5,
            min_ref_formats=3,
            min_gt_sheets=5,
            min_gt_formulas=80,
        ),
    ),
    "synthetic_demo": ExpertRuleProfile(
        name="synthetic_demo",
        description="合成示例与轻量 CI 验收用 Profile（保留全部对抗机械门禁，放宽篇幅与公式下限）",
        gates=GateThresholds(
            min_ref_files=5,
            min_ref_formats=3,
            min_rubric_pos_items=12,
            max_rubric_pos_items=30,
            max_single_item_points=10,
            min_deduction_items=3,
            max_dim9_points=8,
            min_instruction_rows=5,
            min_gt_sheets=5,
            min_gt_formulas=30,
            min_gt_docx_cn_chars=2000,
            min_gt_docx_tables=2,
            min_traps_checked=2,
        ),
        bucketing=BucketingThresholds(
            min_tier_gap=15.0,
            min_top_tier_score=75.0,
        ),
        dpo_min_score_margin=15.0,
    ),
}


def get_profile(name: str = "flagship_default") -> ExpertRuleProfile:
    """按名称获取规则 Profile；未注册则显式报错，避免静默回退。"""
    if name not in PROFILE_REGISTRY:
        valid = ", ".join(sorted(PROFILE_REGISTRY))
        raise ValueError(f"未知规则 Profile「{name}」，可选值：{valid}")
    return PROFILE_REGISTRY[name]


def list_profiles() -> List[Dict[str, str]]:
    """列出全部已注册 Profile 摘要。"""
    return [
        {"name": p.name, "description": p.description}
        for _, p in sorted(PROFILE_REGISTRY.items())
    ]


def verify_rule_invariants(profile: ExpertRuleProfile) -> List[Dict[str, Any]]:
    """
    轻量形式化不变量校验（纯标准库零依赖），在规则变更和 CI 阶段防退化。
    """
    g = profile.gates
    b = profile.bucketing
    t = profile.telemetry

    checks: List[Tuple[str, bool, str]] = [
        (
            "INV-01_rubric_item_bounds",
            1 <= g.min_rubric_pos_items <= g.max_rubric_pos_items,
            f"得分项条数区间 [{g.min_rubric_pos_items}, {g.max_rubric_pos_items}] 须合法",
        ),
        (
            "INV-02_rubric_reachable_total",
            g.max_rubric_pos_items * g.max_single_item_points >= g.rubric_total_points > 0,
            "最大条数 × 单条最高分 必须能覆盖满分",
        ),
        (
            "INV-03_dim9_non_diluting",
            0 <= g.max_dim9_points < g.rubric_total_points,
            "规范分上限必须严格小于满分，避免稀释核心专业判断",
        ),
        (
            "INV-04_golden_zero_error_strict",
            g.max_allowed_golden_formula_errors == 0 and g.max_allowed_golden_cache_mismatch == 0,
            "标准答案底稿必须保持 0 公式报错与 0 缓存不一致",
        ),
        (
            "INV-05_mill_adversarial_enabled",
            g.require_nop_fail and g.require_trap_catch and g.require_alternative_pass and g.min_traps_checked >= 1,
            "Mill 机械对抗门禁必须同时开启 NOP 必败、Trap 必拒、Alternative 必过",
        ),
        (
            "INV-06_ref_diversity_consistent",
            g.min_ref_files >= g.min_ref_formats >= 1,
            "最少参考文件数必须不少于最少格式数",
        ),
        (
            "INV-07_bucket_score_ordering",
            0 < b.min_tier_gap < b.min_top_tier_score < b.saturated_all_models_floor <= float(g.rubric_total_points),
            "分桶阈值须满足 0 < 最小梯队差 < 强模型底线 < 全员饱和线 <= 满分",
        ),
        (
            "INV-08_drift_smaller_than_tier_gap",
            0.0 <= b.max_cross_run_drift < b.min_tier_gap,
            "跨批次允许波动必须严格小于梯队区分度阈值，防止噪声掩盖能力差",
        ),
        (
            "INV-09_zero_env_violation_policy",
            b.max_env_violations == 0,
            "正式入池标准必须强制 0 越界违规",
        ),
        (
            "INV-10_telemetry_penalty_bounded",
            0.0 <= t.max_truncation_penalty <= t.max_total_behavioral_penalty < float(g.rubric_total_points),
            "行为惩罚上限必须受控且小于满分",
        ),
        (
            "INV-11_dpo_margin_positive",
            0.0 < profile.dpo_min_score_margin <= float(g.rubric_total_points),
            "DPO 偏好对最小分差必须为正且不超过满分",
        ),
        (
            "INV-12_anti_spoiler_lists_nonempty",
            len(g.forbidden_ref_filename_words) >= 3 and len(g.forbidden_ref_header_words) >= 3,
            "防剧透文件名与辅助列表头禁用词表不可为空",
        ),
    ]

    return [
        {"id": cid, "passed": bool(ok), "rule": desc}
        for cid, ok, desc in checks
    ]


def verify_all_profiles() -> Tuple[bool, Dict[str, List[Dict[str, Any]]]]:
    """校验注册表中全部 Profile 的形式化不变量。"""
    report: Dict[str, List[Dict[str, Any]]] = {}
    all_ok = True
    for name, prof in sorted(PROFILE_REGISTRY.items()):
        items = verify_rule_invariants(prof)
        report[name] = items
        if not all(x["passed"] for x in items):
            all_ok = False
    return all_ok, report
