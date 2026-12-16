# -*- coding: utf-8 -*-
"""
MSynth Targeted #1/#2 靶向回流引擎（对齐 MiniMax-M4 §6.1 与 RepoForge failure_pattern_targeting）。

功能：
1. 统一读取脱敏 `failure_cards.jsonl`、`targeting_hints.json` 或 `bucket_report.json`；
2. 零模型调用计算候选素材/候选任务对目标失败模式的命中得分；
3. 对素材列表（如 trace_cards.jsonl 或自定义候选列表）做确定性靶向重排，
   供上游定向搜题管线与 `expert_forge target-rank` 直接消费。
"""

from datetime import datetime, timedelta, timezone
import json
from pathlib import Path
from typing import Any, Dict, List, Optional


def _now_iso() -> str:
    return datetime.now(timezone(timedelta(hours=8))).isoformat(timespec="seconds")


def load_targeting_context(path: Path) -> Dict[str, Any]:
    """
    从 failure_cards.jsonl、targeting_hints.json 或 bucket_report.json 加载脱敏靶向回流上下文。
    """
    if not path.is_file():
        raise FileNotFoundError(f"找不到失败卡片/靶向提示文件：{path}")

    raw_text = path.read_text(encoding="utf-8").strip()
    if not raw_text:
        raise ValueError(f"靶向提示文件为空：{path}")

    patterns: List[Dict[str, Any]] = []
    modifiers: List[str] = []
    blueprints: List[Dict[str, Any]] = []
    source_type = "unknown"

    def _add_modifier(m: str) -> None:
        m = str(m).strip()
        if m and m not in modifiers:
            modifiers.append(m)

    if path.suffix.lower() == ".jsonl":
        source_type = "failure_cards_jsonl"
        for idx, line in enumerate(raw_text.splitlines(), start=1):
            line = line.strip()
            if not line:
                continue
            obj = json.loads(line)
            if not isinstance(obj, dict):
                raise ValueError(f"{path.name} 第 {idx} 行不是合法 JSON 对象")
            if obj.get("deidentified") is False:
                raise ValueError(f"{path.name} 第 {idx} 行未通过脱敏标记（deidentified=false），拒绝注入上游搜题")
            pid = str(obj.get("pattern_id") or obj.get("card_id") or f"PATTERN_{idx}")
            hints = [str(h).strip() for h in (obj.get("search_hints") or []) if str(h).strip()]
            for h in hints:
                _add_modifier(h)
            bp = str(obj.get("trap_blueprint") or "").strip()
            if bp:
                blueprints.append({
                    "pattern_id": pid,
                    "category": str(obj.get("category") or "general"),
                    "blueprint": bp,
                })
            patterns.append({
                "pattern_id": pid,
                "category": str(obj.get("category") or "general"),
                "title": str(obj.get("title") or pid),
                "weight": max(1, int(obj.get("observed_count") or 1)),
                "search_hints": hints,
            })
    else:
        obj = json.loads(raw_text)
        if not isinstance(obj, dict):
            raise ValueError(f"{path.name} 必须为 JSON 对象或 .jsonl 文件")
        if "recommended_search_modifiers" in obj or "recommended_trap_blueprints" in obj:
            source_type = "targeting_hints_json"
            if obj.get("deidentified") is False:
                raise ValueError(f"{path.name} 标记为未脱敏（deidentified=false），拒绝注入上游搜题")
            for m in obj.get("recommended_search_modifiers") or []:
                _add_modifier(str(m))
            for bp_item in obj.get("recommended_trap_blueprints") or []:
                if isinstance(bp_item, dict):
                    pid = str(bp_item.get("pattern_id") or "TARGET_PATTERN")
                    blueprints.append({
                        "pattern_id": pid,
                        "category": str(bp_item.get("category") or "general"),
                        "blueprint": str(bp_item.get("blueprint") or ""),
                    })
                    patterns.append({
                        "pattern_id": pid,
                        "category": str(bp_item.get("category") or "general"),
                        "title": pid,
                        "weight": 1,
                        "search_hints": list(modifiers),
                    })
            if not patterns and modifiers:
                patterns.append({
                    "pattern_id": "TARGET_MODIFIERS",
                    "category": "general",
                    "title": "定向检索加权词",
                    "weight": 1,
                    "search_hints": list(modifiers),
                })
        elif "bucket" in obj and "verified_metrics" in obj:
            # 兼容 MSynth Targeted #1：从 bucket_report.json 弱项信号生成定向建议
            source_type = "bucket_report_json"
            bucket = str(obj.get("bucket") or "")
            if bucket in ("saturated_drop", "rubric_disputed"):
                for m in ("跨表勾稽", "多文档冲突", "口径界定", "专项核查意见"):
                    _add_modifier(m)
            else:
                for m in ("多表勾稽", "调整分录汇总", "双文件正式交付"):
                    _add_modifier(m)
            patterns.append({
                "pattern_id": f"BUCKET_FEEDBACK_{bucket.upper()}",
                "category": "weak_category_targeting",
                "title": f"分桶反馈定向增强（{bucket}）",
                "weight": 1,
                "search_hints": list(modifiers),
            })
        else:
            raise ValueError(f"无法识别的靶向提示结构：{path.name}")

    return {
        "loaded_at": _now_iso(),
        "source_path": path.as_posix(),
        "source_type": source_type,
        "deidentified": True,
        "card_count": len(patterns),
        "pattern_ids": [p["pattern_id"] for p in patterns],
        "recommended_search_modifiers": modifiers,
        "recommended_trap_blueprints": blueprints,
        "patterns": patterns,
    }


def score_candidate_against_targeting(
    candidate_text: str,
    targeting: Optional[Dict[str, Any]],
) -> Dict[str, Any]:
    """
    计算单条候选文本（标题 + 摘要 + 抽取要点或正文）与脱敏失败模式的命中情况。
    """
    if not targeting or not candidate_text:
        return {
            "target_pattern_hits": [],
            "matched_modifiers": [],
            "target_hit_count": 0,
            "target_score": 0,
        }

    low = candidate_text.lower()
    matched_patterns: List[str] = []
    matched_modifiers: List[str] = []
    score = 0

    for pat in targeting.get("patterns") or []:
        pid = str(pat.get("pattern_id") or "")
        weight = max(1, int(pat.get("weight") or 1))
        pat_hits = []
        for hint in pat.get("search_hints") or []:
            h = str(hint).strip()
            if not h:
                continue
            if h.lower() in low:
                pat_hits.append(h)
        if pat_hits:
            if pid and pid not in matched_patterns:
                matched_patterns.append(pid)
            for h in pat_hits:
                if h not in matched_modifiers:
                    matched_modifiers.append(h)
            score += weight * len(pat_hits)

    # 兜底检查全局修饰词表（防止只有 recommended_search_modifiers 的精简文件）
    for mod in targeting.get("recommended_search_modifiers") or []:
        m = str(mod).strip()
        if m and m.lower() in low and m not in matched_modifiers:
            matched_modifiers.append(m)
            score += 1

    return {
        "target_pattern_hits": matched_patterns,
        "matched_modifiers": matched_modifiers,
        "target_hit_count": len(matched_modifiers),
        "target_score": score,
    }


def _candidate_to_text(item: Dict[str, Any]) -> str:
    parts: List[str] = []
    for key in (
        "title",
        "summary",
        "expert_role",
        "judgment",
        "method",
        "evidence",
        "reason",
        "content",
        "query",
        "description",
    ):
        val = item.get(key)
        if isinstance(val, str) and val.strip():
            parts.append(val)
    passages = item.get("selected_passages")
    if isinstance(passages, list):
        for p in passages:
            if isinstance(p, dict) and isinstance(p.get("text"), str):
                parts.append(p["text"])
    return "\n".join(parts)


def rank_candidates_by_targeting(
    candidates_path: Path,
    targeting_path: Path,
) -> Dict[str, Any]:
    """
    读取候选素材/候选任务（.jsonl 或 .json 列表）并按失败模式靶向加权重排。
    若条目包含原有分档（grade: 强/中/弱），严格保持分档优先，同档内按 target_score + 原得分排序。
    """
    targeting = load_targeting_context(targeting_path)
    raw = candidates_path.read_text(encoding="utf-8").strip()
    if candidates_path.suffix.lower() == ".jsonl":
        items = [json.loads(line) for line in raw.splitlines() if line.strip()]
    else:
        parsed = json.loads(raw)
        if not isinstance(parsed, list):
            raise ValueError(f"候选文件 {candidates_path.name} 必须为 JSON 列表或 JSONL")
        items = parsed

    grade_order = {"强": 0, "中": 1, "弱": 2, "打分失败": 3}
    enriched: List[Dict[str, Any]] = []
    for idx, item in enumerate(items):
        if not isinstance(item, dict):
            continue
        match = score_candidate_against_targeting(_candidate_to_text(item), targeting)
        row = dict(item)
        row.update(match)
        row["_orig_index"] = idx
        enriched.append(row)

    def _sort_key(row: Dict[str, Any]) -> Any:
        g_rank = grade_order.get(str(row.get("grade", "")), 9)
        orig_total = float(row.get("total") or 0)
        return (g_rank, -int(row["target_score"]), -orig_total, int(row["_orig_index"]))

    ranked = sorted(enriched, key=_sort_key)
    for rank_i, row in enumerate(ranked, start=1):
        row.pop("_orig_index", None)
        row["target_rank"] = rank_i

    hit_rows = sum(1 for r in ranked if r["target_score"] > 0)
    return {
        "ranked_at": _now_iso(),
        "candidates_source": candidates_path.as_posix(),
        "targeting_source": targeting_path.as_posix(),
        "total_candidates": len(ranked),
        "matched_candidates": hit_rows,
        "pattern_ids": targeting["pattern_ids"],
        "ranked_items": ranked,
    }
