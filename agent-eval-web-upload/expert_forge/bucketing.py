# -*- coding: utf-8 -*-
"""
任务包自动分桶与准入治理引擎（对齐 MiniMax-M4 状态分流与 RepoForge Task Bucketing）。

输出标准分桶标签：
- gold_pool：Gate 1~2、冻结指纹与 Gate 5 对抗验题全过，梯队分差达标，0 越界且跨次稳定
- rubric_disputed：机械门禁通过，但存在 Rubric 审题警告、区分度偏弱或口径争议，路由给领域专家
- saturated_drop：全部受测模型均达到饱和线（如 >= 95 分），缺乏区分度
- flaky_or_env_fail：存在沙盒越界违规、大面积超时退出或跨次漂移超限
- pending_blind_eval：通过机械门禁但尚无足够多模型盲测得分
- unrecoverable：Gate 1~2 / 冻结指纹 / Gate 5 机械对抗门禁未通过，阻断入池
"""

from datetime import datetime, timedelta, timezone
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

from .mill_gate import review_task_pack
from .rules_registry import ExpertRuleProfile, get_profile
from .telemetry import load_eval_spec_scores, scan_task_telemetry


def _now_iso() -> str:
    return datetime.now(timezone(timedelta(hours=8))).isoformat(timespec="seconds")


def discover_task_paths(task_root: Path) -> Tuple[Path, Optional[Path]]:
    """
    自动定位任务包目录与冻结指纹文件。
    同时兼容：<root>/执行记录/冻结指纹.json 与 <root>/冻结指纹.json。
    """
    if (task_root / "task").is_dir() and (task_root / "reference_files").is_dir():
        for cand in (task_root.parent / "执行记录" / "冻结指纹.json", task_root.parent / "冻结指纹.json"):
            if cand.is_file():
                return task_root, cand
        return task_root, None

    pack_dirs = sorted(
        p for p in task_root.iterdir()
        if p.is_dir() and (p / "task").is_dir() and (p / "reference_files").is_dir()
    )
    if not pack_dirs:
        raise FileNotFoundError(f"在 {task_root} 下未找到包含 task/ 与 reference_files/ 的任务包目录")
    for cand in (task_root / "执行记录" / "冻结指纹.json", task_root / "冻结指纹.json"):
        if cand.is_file():
            return pack_dirs[0], cand
    return pack_dirs[0], None


def bucket_task(
    task_root: Path,
    profile_name: str = "flagship_default",
    explicit_run_scores: Optional[Dict[str, List[float]]] = None,
    adversarial_dir: Optional[Path] = None,
) -> Dict[str, Any]:
    """执行单任务全维分桶评估。"""
    profile: ExpertRuleProfile = get_profile(profile_name)
    b = profile.bucketing
    task_pack_dir, freeze_json = discover_task_paths(task_root)

    mill_res = review_task_pack(
        task_pack_dir,
        profile_name=profile.name,
        freeze_json=freeze_json,
        adversarial_dir=adversarial_dir,
    )

    tele = scan_task_telemetry(task_root, profile_name=profile.name)
    spec_scores = load_eval_spec_scores(task_root)

    model_scores: Dict[str, List[float]] = {}
    if explicit_run_scores:
        for k, vals in explicit_run_scores.items():
            if vals:
                model_scores[k] = [float(v) for v in vals]
    else:
        for label, sdata in spec_scores.items():
            model_scores[label] = [float(sdata["total_score"])]

    avg_by_model: Dict[str, float] = {
        k: round(sum(vs) / len(vs), 2) for k, vs in sorted(model_scores.items())
    }
    drift_by_model: Dict[str, float] = {
        k: round(max(vs) - min(vs), 2) for k, vs in sorted(model_scores.items()) if len(vs) >= 2
    }

    max_score = max(avg_by_model.values()) if avg_by_model else None
    min_score = min(avg_by_model.values()) if avg_by_model else None
    tier_gap = round(max_score - min_score, 2) if (max_score is not None and min_score is not None and len(avg_by_model) >= 2) else None
    max_drift = max(drift_by_model.values()) if drift_by_model else 0.0

    total_runs = len(tele["runs"])
    total_violations = sum(int(r.get("violation_count") or 0) for r in tele["runs"])
    timeout_runs = sum(1 for r in tele["runs"] if r.get("timed_out"))
    timeout_ratio = round(timeout_runs / total_runs, 4) if total_runs > 0 else 0.0

    reasons: List[str] = []
    pending_expert_checks: List[str] = [
        "领域专家对业务场景真实性、专业口径与最终难度分档的终审确认（机械脚本不可替代）。"
    ]

    if mill_res["decision"] == "unrecoverable":
        bucket = "unrecoverable"
        reasons.extend(mill_res["blocking_reasons"])
    elif total_violations > b.max_env_violations:
        bucket = "flaky_or_env_fail"
        reasons.append(f"盲测存在 {total_violations} 次沙盒越界或联网违规（上限 {b.max_env_violations}）")
    elif total_runs > 0 and timeout_ratio > b.max_all_timeout_ratio:
        bucket = "flaky_or_env_fail"
        reasons.append(
            f"盲测超时占比过高（{timeout_runs}/{total_runs} = {timeout_ratio:.1%} > {b.max_all_timeout_ratio:.1%}）"
        )
    elif max_drift > b.max_cross_run_drift:
        bucket = "flaky_or_env_fail"
        reasons.append(f"跨批次同模型得分最大漂移 {max_drift} 分 > 允许上限 {b.max_cross_run_drift} 分")
    elif len(avg_by_model) < 2:
        bucket = "pending_blind_eval"
        reasons.append(f"当前仅有 {len(avg_by_model)} 个模型评测分，需至少 2 个不同梯队模型完成统一公平盲测后方可定桶")
    elif min_score is not None and min_score >= b.saturated_all_models_floor:
        bucket = "saturated_drop"
        reasons.append(
            f"全部受测模型均达到饱和线（最低分 {min_score} >= {b.saturated_all_models_floor}），缺乏能力区分度"
        )
    elif max_score is not None and max_score < b.min_top_tier_score:
        bucket = "rubric_disputed"
        reasons.append(
            f"最强模型得分仅 {max_score} < 强模型底线 {b.min_top_tier_score}，需排查题面歧义或不可解缺陷"
        )
    elif tier_gap is not None and tier_gap < b.min_tier_gap:
        bucket = "rubric_disputed"
        reasons.append(
            f"受测模型最大分差仅 {tier_gap} 分 < 最低梯队区分度 {b.min_tier_gap} 分，建议核查考点梯度或扩充对照梯队"
        )
    elif mill_res["decision"] == "disputed":
        bucket = "rubric_disputed"
        warn_cnt = len([p for p in mill_res["rubric_proposals"] if p.get("severity") == "warning"])
        reasons.append(
            f"盲测区分度达标（分差 {tier_gap} 分），但 Rubric 静态审查发现 {warn_cnt} 条警告项待专家确认"
        )
        for p in mill_res["rubric_proposals"]:
            if p.get("severity") == "warning":
                pending_expert_checks.append(f"[{p['target']}] {p['message']}")
    else:
        bucket = "gold_pool"
        reasons.append(
            f"Gate 1~2、冻结指纹与 Gate 5 机械对抗门禁全部通过；"
            f"多模型盲测拉开 {tier_gap} 分梯队差（最高 {max_score} / 最低 {min_score}），"
            f"0 越界且跨次漂移 {max_drift} 分 <= {b.max_cross_run_drift} 分"
        )

    distinct_run_ids = sorted({str(r.get("run_id", "")) for r in tele["runs"] if r.get("run_id")})
    if not drift_by_model and len(avg_by_model) >= 2:
        if len(distinct_run_ids) >= 2:
            pending_expert_checks.append(
                f"已检测到多轮盲测原始轨迹（{', '.join(distinct_run_ids)}），但当前仅入库 1 轮结构化 eval_spec 评分，"
                "建议补充其余轮次结构化评分或传入 explicit_run_scores 以自动核验跨次漂移。"
            )
        else:
            pending_expert_checks.append(
                "当前仅有单轮盲测评分（run_01），如用于正式基准交付建议追加 run_02 校验跨次稳定性。"
            )

    return {
        "evaluated_at": _now_iso(),
        "task_root": task_root.as_posix(),
        "task_pack_dir": task_pack_dir.as_posix(),
        "profile": profile.name,
        "bucket": bucket,
        "reasons": reasons,
        "verified_metrics": {
            "mill_decision": mill_res["decision"],
            "gate5_summary": mill_res["gate5_mechanical_adversarial"].get("summary", {}),
            "freeze_passed": mill_res["freeze_check"].get("passed", False)
            if mill_res["freeze_check"].get("checked")
            else None,
            "model_avg_scores": avg_by_model,
            "model_cross_run_drift": drift_by_model,
            "tier_gap": tier_gap,
            "blind_run_records": total_runs,
            "env_violations": total_violations,
            "timeout_runs": timeout_runs,
        },
        "pending_expert_confirmations": pending_expert_checks,
        "mill_report": mill_res,
    }
