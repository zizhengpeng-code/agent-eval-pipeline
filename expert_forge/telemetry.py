# -*- coding: utf-8 -*-
"""
过程轨迹遥测、行为惩罚过滤与脱敏失败卡片回流引擎。

兼容两类开放运行日志：
1. Codex CLI `运行事件.jsonl`（item.completed / command_execution）
2. OpenAI 兼容 Function Calling `运行事件.jsonl`（scripts/openai_compat_agent.py 输出）

严格遵守脱敏原则：failure_cards.jsonl 与 targeting_hints.json 仅保留抽象失误模式、
能力短板与通用检索特征词，绝不泄露具体企业名称、金额答案或标准答案原文。
"""

from datetime import datetime, timedelta, timezone
import hashlib
import json
from pathlib import Path
import re
from typing import Any, Dict, List, Optional, Tuple

from .rules_registry import ExpertRuleProfile, get_profile


def _now_iso() -> str:
    return datetime.now(timezone(timedelta(hours=8))).isoformat(timespec="seconds")


def _safe_read_json(path: Path) -> Optional[Dict[str, Any]]:
    if not path.is_file():
        return None
    try:
        data = json.loads(path.read_text(encoding="utf-8"))
        return data if isinstance(data, dict) else None
    except Exception:
        return None


def _is_patch_or_build_cmd(text: str) -> bool:
    """判断一条命令是否属于反复改写脚本或局部打补丁的修补动作（而非正常读取资料）。"""
    low = text.lower()
    write_markers = (
        "sed -i",
        "perl -pi",
        "cat >",
        "cat <<",
        "tee ",
        "write_text(",
        "open(",
        "patch",
        "fix_",
        "dbg",
        "s0",
        "s1",
        "build_main.py",
        "build_xlsx",
        "build_docx",
    )
    return any(k in low for k in write_markers)


def parse_events_jsonl(events_path: Path) -> Dict[str, Any]:
    """解析单次盲测的 运行事件.jsonl，兼容 OpenAI 兼容 Agent 与 Codex CLI 双格式。"""
    stats: Dict[str, Any] = {
        "events_file_exists": events_path.is_file(),
        "format": "unknown",
        "turns": 0,
        "tool_calls": 0,
        "command_failures": 0,
        "length_truncations": 0,
        "max_patch_streak": 0,
        "max_turn_seconds": 0.0,
    }
    if not events_path.is_file():
        return stats

    cur_patch_streak = 0
    for raw_line in events_path.read_text(encoding="utf-8", errors="ignore").splitlines():
        line = raw_line.strip()
        if not line:
            continue
        try:
            obj = json.loads(line)
        except Exception:
            continue

        etype = obj.get("type", "")
        if etype == "assistant":
            stats["format"] = "openai_compat"
            stats["turns"] += 1
            sec = obj.get("seconds")
            if isinstance(sec, (int, float)):
                stats["max_turn_seconds"] = max(stats["max_turn_seconds"], float(sec))
            if obj.get("finish_reason") == "length":
                stats["length_truncations"] += 1
            tcalls = obj.get("tool_calls") or []
            stats["tool_calls"] += len(tcalls)
            turn_is_patch = False
            for tc in tcalls:
                fn = tc.get("function") or {}
                name = str(fn.get("name", ""))
                args = str(fn.get("arguments", ""))
                if name == "write_file" or (name == "bash" and _is_patch_or_build_cmd(args)):
                    turn_is_patch = True
            if turn_is_patch:
                cur_patch_streak += 1
                stats["max_patch_streak"] = max(stats["max_patch_streak"], cur_patch_streak)
            else:
                cur_patch_streak = 0

        elif etype == "tool_result":
            preview = str(obj.get("output_preview", ""))
            if "[exit_code=" in preview and "[exit_code=0]" not in preview:
                stats["command_failures"] += 1

        elif etype == "turn.started":
            stats["format"] = "codex_cli"
            stats["turns"] += 1
        elif etype == "item.completed":
            stats["format"] = "codex_cli"
            item = obj.get("item") or {}
            if item.get("type") == "command_execution":
                stats["tool_calls"] += 1
                rc = item.get("exit_code")
                if isinstance(rc, int) and rc != 0:
                    stats["command_failures"] += 1
                cmd = str(item.get("command", ""))
                if _is_patch_or_build_cmd(cmd):
                    cur_patch_streak += 1
                    stats["max_patch_streak"] = max(stats["max_patch_streak"], cur_patch_streak)
                else:
                    cur_patch_streak = 0

    return stats


def analyze_model_run(
    model_run_dir: Path,
    profile: ExpertRuleProfile,
    raw_score: Optional[float] = None,
) -> Dict[str, Any]:
    """对单个 <盲测运行>/<run_id>/<模型>/ 目录执行遥测聚合与行为惩罚打分。"""
    meta = _safe_read_json(model_run_dir / "meta.json") or {}
    audit = _safe_read_json(model_run_dir / "audit_summary.json") or {}
    ev = parse_events_jsonl(model_run_dir / "运行事件.jsonl")
    w = profile.telemetry

    usage = meta.get("token_usage") or {}
    in_tok = int(usage.get("input_tokens") or 0)
    cached_tok = int(usage.get("cached_input_tokens") or 0)
    out_tok = int(usage.get("output_tokens") or 0)
    cache_hit_ratio = round(cached_tok / in_tok, 4) if in_tok > 0 else 0.0

    output_files = audit.get("output_files") or meta.get("output_files") or []
    out_names = [str(f.get("name", "")) for f in output_files if isinstance(f, dict)]
    has_xlsx = any(n.lower().endswith(".xlsx") for n in out_names)
    has_docx = any(n.lower().endswith(".docx") for n in out_names)
    missing_deliverable = not (has_xlsx and has_docx)

    xlsx_list = audit.get("xlsx_recalc") or []
    formula_total = sum(int(x.get("formula_total") or 0) for x in xlsx_list)
    formula_errors = sum(int(x.get("error_count") or 0) for x in xlsx_list)
    cached_checked = sum(int(x.get("cached_checked") or 0) for x in xlsx_list)
    cached_mismatch = sum(int(x.get("cached_mismatch") or 0) for x in xlsx_list)
    has_circ = any(
        "#CIRC!" in str(err.get("error", ""))
        for x in xlsx_list
        for err in (x.get("errors") or [])
    )
    has_value_err = any(
        "#VALUE!" in str(err.get("error", ""))
        for x in xlsx_list
        for err in (x.get("errors") or [])
    )

    returncode = meta.get("returncode")
    timed_out = returncode == 124 or "超时" in str(meta.get("error") or "")
    violation_count = int(audit.get("violation_count") or 0)

    penalties: List[Dict[str, Any]] = []
    if violation_count > 0:
        penalties.append({
            "code": "BP_ENV_VIOLATION",
            "penalty": w.env_violation_penalty,
            "reason": f"检测到 {violation_count} 次沙盒越界或联网违规",
        })
    if timed_out:
        penalties.append({
            "code": "BP_TIMEOUT",
            "penalty": w.timeout_penalty,
            "reason": f"运行超时终止（returncode={returncode}）",
        })
    if missing_deliverable:
        penalties.append({
            "code": "BP_MISSING_DELIVERABLE",
            "penalty": w.missing_deliverable_penalty,
            "reason": f"双文件交付不完整（has_xlsx={has_xlsx}, has_docx={has_docx}）",
        })
    if ev["length_truncations"] > 0:
        tp = min(w.max_truncation_penalty, ev["length_truncations"] * w.truncation_penalty_per_hit)
        penalties.append({
            "code": "BP_LENGTH_TRUNCATION",
            "penalty": tp,
            "reason": f"触发 {ev['length_truncations']} 次单轮输出截断（finish_reason=length）",
        })
    if ev["max_patch_streak"] >= w.patch_loop_trigger_streak:
        penalties.append({
            "code": "BP_PATCH_THRASHING",
            "penalty": w.patch_loop_penalty,
            "reason": f"陷入连续 {ev['max_patch_streak']} 轮脚本修补拉锯循环（阈值 {w.patch_loop_trigger_streak}）",
        })
    if formula_total > 0 and cached_checked == 0:
        penalties.append({
            "code": "BP_ZERO_FORMULA_CACHE",
            "penalty": w.zero_cache_formula_penalty,
            "reason": f"生成 {formula_total} 条公式但未写入任何单元格缓存值（未回读重算即交卷）",
        })

    total_penalty = min(w.max_total_behavioral_penalty, sum(p["penalty"] for p in penalties))
    shaped_score = round(max(0.0, raw_score - total_penalty), 2) if raw_score is not None else None

    return {
        "run_id": meta.get("run_id") or model_run_dir.parent.name,
        "label": meta.get("label") or model_run_dir.name,
        "engine": meta.get("engine", "unknown"),
        "requested_model": meta.get("requested_model", "unknown"),
        "response_model": meta.get("response_model", "unknown"),
        "elapsed_seconds": float(meta.get("elapsed_seconds") or 0.0),
        "returncode": returncode,
        "timed_out": timed_out,
        "violation_count": violation_count,
        "token_usage": {
            "input_tokens": in_tok,
            "cached_input_tokens": cached_tok,
            "output_tokens": out_tok,
            "cache_hit_ratio": cache_hit_ratio,
        },
        "events": ev,
        "deliverables": {
            "files": out_names,
            "has_xlsx": has_xlsx,
            "has_docx": has_docx,
            "missing_deliverable": missing_deliverable,
        },
        "xlsx_health": {
            "formula_total": formula_total,
            "error_count": formula_errors,
            "cached_checked": cached_checked,
            "cached_mismatch": cached_mismatch,
            "has_circ": has_circ,
            "has_value_err": has_value_err,
        },
        "raw_rubric_score": raw_score,
        "behavioral_penalty": round(total_penalty, 2),
        "shaped_score": shaped_score,
        "penalty_breakdown": penalties,
    }


def _guess_run_id_from_spec(data: Dict[str, Any]) -> str:
    txt = f"{data.get('report_title', '')} {data.get('report_subtitle', '')} {(data.get('basic_info') or {}).get('run_note', '')}"
    m = re.search(r"(run_\d+)", txt)
    return m.group(1) if m else "run_01"


def load_eval_spec_scores(task_root: Path) -> Dict[str, Dict[str, Any]]:
    """读取 <task_root>/执行记录/eval_spec_*_体验评测.json，提取各模型逐项得分与失分项。"""
    exec_dir = task_root / "执行记录"
    out: Dict[str, Dict[str, Any]] = {}
    if not exec_dir.is_dir():
        return out

    for p in sorted(exec_dir.glob("eval_spec_*_体验评测.json")):
        data = _safe_read_json(p)
        if not data:
            continue
        m = re.match(r"^eval_spec_(.+)_体验评测\.json$", p.name)
        label = m.group(1) if m else p.stem
        judgments = data.get("judgments") or []
        pos_score = 0.0
        neg_score = 0.0
        failed_items: List[Dict[str, Any]] = []
        triggered_deductions: List[Dict[str, Any]] = []
        for j in judgments:
            jid = str(j.get("id", ""))
            sc = float(j.get("score") or 0.0)
            st = str(j.get("status", ""))
            if jid.startswith("D"):
                neg_score += sc
                if sc < 0 or st == "触发":
                    triggered_deductions.append({"id": jid, "score": sc, "reason": str(j.get("reason", ""))})
            else:
                pos_score += sc
                if sc <= 0 or st == "未达到":
                    failed_items.append({"id": jid, "reason": str(j.get("reason", ""))})

        total = max(0.0, round(pos_score + neg_score, 2))
        out[label] = {
            "label": label,
            "total_score": total,
            "pos_score": round(pos_score, 2),
            "neg_score": round(neg_score, 2),
            "failed_items": failed_items,
            "triggered_deductions": triggered_deductions,
            "headline_result": str(data.get("headline_result", "")),
            "run_id": _guess_run_id_from_spec(data),
            "spec_path": p.as_posix(),
        }
    return out


def scan_task_telemetry(
    task_root: Path,
    profile_name: str = "flagship_default",
) -> Dict[str, Any]:
    """扫描任务根目录下全部盲测轮次，输出聚合遥测报告。"""
    profile = get_profile(profile_name)
    blind_root = task_root / "盲测运行"
    spec_scores = load_eval_spec_scores(task_root)
    records: List[Dict[str, Any]] = []

    if blind_root.is_dir():
        for run_dir in sorted(p for p in blind_root.iterdir() if p.is_dir()):
            for model_dir in sorted(p for p in run_dir.iterdir() if p.is_dir()):
                label = model_dir.name
                spec = spec_scores.get(label)
                raw_score = (
                    spec["total_score"]
                    if spec is not None and spec.get("run_id") == run_dir.name
                    else None
                )
                records.append(analyze_model_run(model_dir, profile, raw_score=raw_score))

    return {
        "generated_at": _now_iso(),
        "task_root": task_root.as_posix(),
        "profile": profile.name,
        "run_count": len(records),
        "runs": records,
    }


_PATTERN_CATALOG: Dict[str, Dict[str, Any]] = {
    "EXCEL_CIRCULAR_RANGE_DEPENDENCY": {
        "category": "formula_engineering",
        "title": "跨表汇总公式范围越界触发静态循环引用（#CIRC!）",
        "mechanism": "在多表联动工作簿中，主表 SUMIFS 汇总区间覆盖下游派生行，形成静态依赖环。",
        "search_hints": ["多表勾稽", "调整分录", "税会联动", "税会差异", "核查意见", "差错更正"],
        "trap_blueprint": "在调整分录表同时包含业务分录与税会派生分录，检验模型是否主动切片隔离汇总区间。",
    },
    "EXCEL_CROSS_SHEET_COORD_DRIFT": {
        "category": "formula_engineering",
        "title": "跨表公式漏写工作表前缀或硬编码行号漂移导致 #VALUE! / 报表失衡",
        "mechanism": "脚本多轮局部修补时硬编码跨表行号或漏写 Sheet 前缀，导致公式引用错行且未回读重算即交卷。",
        "search_hints": ["明细表", "勾稽", "跨期调整", "试算平衡", "审计调整"],
        "trap_blueprint": "构造多张跨表联动工作表，并在明细中埋入跨期与重分类项，禁用静态手填汇总。",
    },
    "LONG_HORIZON_TRUNCATION_AND_THRASHING": {
        "category": "agent_execution",
        "title": "长脚本输出截断后陷入低效多轮补丁循环并触发超时缺件",
        "mechanism": "单轮写入过长构建脚本触发 finish_reason=length，拆分后因缺乏统一数据模型陷入连续行号修补直至超时缺交 Word 报告。",
        "search_hints": ["专项报告", "核查报告", "底稿", "双文件交付"],
        "trap_blueprint": "要求同时交付可重算动态 Excel 与结构化 Word 意见书且跨文档数字完全一致。",
    },
    "LONG_DOC_CROSS_PAGE_BLIND_SPOT": {
        "category": "cross_document_verification",
        "title": "长篇 PDF 正文与附录跨页隐蔽错误（重号/简称/微差）系统性漏检",
        "mechanism": "面对多页 PDF 正文与附表，模型倾向抽读局部页而漏检中后段表号重号、说明口径冲突或正文表述缺口。",
        "search_hints": ["附注", "差异分析", "口径不一致", "送审稿复核", "比对分析"],
        "trap_blueprint": "在多页文档中后段正文与附注中埋设 2~3 处不提示位置的编号重号、简称不一致或汇总数矛盾。",
    },
    "ZERO_CACHE_UNVERIFIED_SUBMISSION": {
        "category": "formula_engineering",
        "title": "Excel 公式零缓存交付且缺乏独立重算校验",
        "mechanism": "模型写入公式后未执行重算与缓存落盘，Word 正文引用脚本内存值而 Excel 实际公式报错，形成表文割裂。",
        "search_hints": ["一致性复核", "重算校验", "比对", "复核"],
        "trap_blueprint": "在 Rubric 负分红线中显式惩罚公式错误与表文数值冲突，并用 recalc-xlsx 独立验算。",
    },
}


def extract_failure_cards(
    task_root: Path,
    profile_name: str = "flagship_default",
) -> Tuple[List[Dict[str, Any]], Dict[str, Any]]:
    """从任务盲测遥测与评测记录抽取严格脱敏的 failure_cards 与定向任务挖掘建议（targeting_hints）。"""
    tele = scan_task_telemetry(task_root, profile_name=profile_name)
    spec_scores = load_eval_spec_scores(task_root)
    task_tag = f"task_{hashlib.sha256(task_root.name.encode('utf-8')).hexdigest()[:8]}"

    hit_counts: Dict[str, Dict[str, Any]] = {}

    def _record_hit(pid: str, model_label: str, run_id: str, evidence_metric: str) -> None:
        if pid not in hit_counts:
            meta = _PATTERN_CATALOG[pid]
            hit_counts[pid] = {
                "card_id": f"FC-{task_tag}-{pid}",
                "pattern_id": pid,
                "source_task_tag": task_tag,
                "category": meta["category"],
                "title": meta["title"],
                "mechanism": meta["mechanism"],
                "observed_count": 0,
                "affected_runs": [],
                "search_hints": list(meta["search_hints"]),
                "trap_blueprint": meta["trap_blueprint"],
                "deidentified": True,
                "created_at": _now_iso(),
            }
        entry = hit_counts[pid]
        entry["observed_count"] += 1
        entry["affected_runs"].append({
            "run_id": run_id,
            "model_label": model_label,
            "metric": evidence_metric,
        })

    for r in tele["runs"]:
        xh = r["xlsx_health"]
        ev = r["events"]
        label = r["label"]
        run_id = r["run_id"]
        if xh["has_circ"]:
            _record_hit(
                "EXCEL_CIRCULAR_RANGE_DEPENDENCY",
                label,
                run_id,
                f"error_count={xh['error_count']}, has_circ=True",
            )
        if xh["has_value_err"] or (xh["error_count"] > 0 and not xh["has_circ"]):
            _record_hit(
                "EXCEL_CROSS_SHEET_COORD_DRIFT",
                label,
                run_id,
                f"error_count={xh['error_count']}, has_value_err={xh['has_value_err']}",
            )
        if r["timed_out"] or ev["length_truncations"] > 0 or ev["max_patch_streak"] >= 8:
            _record_hit(
                "LONG_HORIZON_TRUNCATION_AND_THRASHING",
                label,
                run_id,
                f"timed_out={r['timed_out']}, truncations={ev['length_truncations']}, max_patch_streak={ev['max_patch_streak']}",
            )
        if xh["formula_total"] > 0 and xh["cached_checked"] == 0:
            _record_hit(
                "ZERO_CACHE_UNVERIFIED_SUBMISSION",
                label,
                run_id,
                f"formula_total={xh['formula_total']}, cached_checked=0",
            )

    if spec_scores:
        fail_by_item: Dict[str, List[str]] = {}
        for label, sdata in spec_scores.items():
            for fi in sdata["failed_items"]:
                fail_by_item.setdefault(fi["id"], []).append(label)
        all_models_cnt = len(spec_scores)
        for item_id, labels in sorted(fail_by_item.items()):
            if len(labels) >= max(2, all_models_cnt):
                _record_hit(
                    "LONG_DOC_CROSS_PAGE_BLIND_SPOT",
                    ",".join(sorted(labels)),
                    "eval_spec",
                    f"anchor_item={item_id}, failed_models={len(labels)}/{all_models_cnt}",
                )

    cards = sorted(hit_counts.values(), key=lambda x: (-x["observed_count"], x["pattern_id"]))

    unique_hints: List[str] = []
    seen = set()
    for c in cards:
        for h in c["search_hints"]:
            if h not in seen:
                seen.add(h)
                unique_hints.append(h)

    targeting_hints = {
        "generated_at": _now_iso(),
        "source_task_tag": task_tag,
        "deidentified": True,
        "card_count": len(cards),
        "recommended_search_modifiers": unique_hints,
        "recommended_trap_blueprints": [
            {"pattern_id": c["pattern_id"], "category": c["category"], "blueprint": c["trap_blueprint"]}
            for c in cards
        ],
        "usage_note": "供上游定向素材挖掘与下一轮任务构建管线加权使用，严格不含具体题目实体或答案。",
    }
    return cards, targeting_hints
