# -*- coding: utf-8 -*-
"""
生态互通导出器：
1. Harbor 标准三元组 (Query, World, Verifier) 导出（对齐 MiniMax-M4 Harbor 与 RepoForge harbor_export）；
2. 多模型对比 DPO / Hard Negatives JSONL 导出（对齐 RepoForge dpo-jsonl）。

对原始冻结任务包与盲测目录全程严格只读。
"""

from datetime import datetime, timedelta, timezone
import hashlib
import json
from pathlib import Path
import shutil
from typing import Any, Dict, List, Optional

from ._pack_gate_bridge import load_pack_gate
from .bucketing import discover_task_paths
from .rules_registry import ExpertRuleProfile, get_profile
from .telemetry import load_eval_spec_scores, scan_task_telemetry


def _now_iso() -> str:
    return datetime.now(timezone(timedelta(hours=8))).isoformat(timespec="seconds")


def _file_sha256(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def _copy_tree_clean(src: Path, dst: Path) -> List[str]:
    """拷贝目录并过滤隐藏文件与 .ndjson，返回相对路径列表。"""
    dst.mkdir(parents=True, exist_ok=True)
    copied: List[str] = []
    for p in sorted(src.rglob("*")):
        if p.is_file() and not p.name.startswith(".") and not p.name.endswith(".ndjson"):
            rel = p.relative_to(src)
            target = dst / rel
            target.parent.mkdir(parents=True, exist_ok=True)
            shutil.copy2(p, target)
            copied.append(rel.as_posix())
    return copied


_HARBOR_VERIFY_PY = '''#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Harbor 标准混合验证脚本（Cowork / Finance / Office 轨）。
执行两层校验：
1. 客观机械断言层：校验双文件交付完整性、离线 Excel AST 公式重算（0 报错、缓存一致性、最少公式数）；
2. Rubric 评分衔接层：读取同目录 rubric.csv 输出结构化评分清单，支持对接外部 Judge 或领域专家裁定。

用法：
  python3 tests/verify.py --output-dir <被测交付物目录> [--result-out <verifier_result.json>] [--reward-out <reward.txt>]
"""

import argparse
import csv
import importlib.util
import json
from pathlib import Path
import sys
from typing import Any, Dict, List


DEFAULT_MIN_FORMULAS = __DEFAULT_MIN_FORMULAS__


def _load_vendored_pack_gate() -> Any:
    pg_path = Path(__file__).resolve().parent / "_vendor" / "pack_gate.py"
    spec = importlib.util.spec_from_file_location("vendored_pack_gate", str(pg_path))
    if spec is None or spec.loader is None:
        raise RuntimeError(f"无法加载内嵌校验引擎：{pg_path}")
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)
    return mod


def verify_deliverables(output_dir: Path, min_formulas: int = DEFAULT_MIN_FORMULAS) -> Dict[str, Any]:
    pg = _load_vendored_pack_gate()
    xlsx_files = sorted(p for p in output_dir.glob("*.xlsx") if not p.name.startswith("."))
    docx_files = sorted(p for p in output_dir.glob("*.docx") if not p.name.startswith("."))

    checks: List[Dict[str, Any]] = []
    has_xlsx = len(xlsx_files) > 0
    has_docx = len(docx_files) > 0
    checks.append({
        "id": "M01_deliverable_completeness",
        "passed": has_xlsx and has_docx,
        "detail": f"xlsx={[p.name for p in xlsx_files]}, docx={[p.name for p in docx_files]}",
    })

    formula_total = 0
    error_count = 0
    cached_checked = 0
    cached_mismatch = 0
    xlsx_reports: List[Dict[str, Any]] = []

    for xp in xlsx_files:
        res = pg.recalc_workbook(xp)
        formula_total += res["formula_total"]
        error_count += res["error_count"]
        cached_checked += res["cached_checked"]
        cached_mismatch += res["cached_mismatch"]
        xlsx_reports.append({
            "file": xp.name,
            "sheets": res["sheets"],
            "formula_total": res["formula_total"],
            "error_count": res["error_count"],
            "cached_checked": res["cached_checked"],
            "cached_mismatch": res["cached_mismatch"],
            "errors_sample": res["errors"][:10],
        })

    checks.append({
        "id": "M02_dynamic_formulas_sufficient",
        "passed": formula_total >= min_formulas,
        "detail": f"formula_total={formula_total} (要求 >= {min_formulas})",
    })
    checks.append({
        "id": "M03_zero_formula_errors",
        "passed": has_xlsx and error_count == 0,
        "detail": f"error_count={error_count}",
    })
    checks.append({
        "id": "M04_cache_consistency",
        "passed": has_xlsx and cached_mismatch == 0,
        "detail": f"cached_checked={cached_checked}, cached_mismatch={cached_mismatch}",
    })

    docx_reports: List[Dict[str, Any]] = []
    for dp in docx_files:
        dinfo = pg.read_docx_info(dp)
        docx_reports.append({
            "file": dp.name,
            "body_chinese_chars": dinfo["body_chinese_chars"],
            "table_count": len(dinfo["tables"]),
        })

    rubric_csv = Path(__file__).resolve().parent / "rubric.csv"
    rubric_items = 0
    if rubric_csv.is_file():
        with rubric_csv.open("r", encoding="utf-8-sig") as f:
            rubric_items = max(0, sum(1 for _ in csv.reader(f)) - 1)

    mechanical_passed = all(c["passed"] for c in checks)
    passed_cnt = sum(1 for c in checks if c["passed"])
    mechanical_reward = round(passed_cnt / len(checks), 4) if checks else 0.0

    return {
        "verifier_mode": "hybrid_mechanical_and_rubric",
        "output_dir": output_dir.as_posix(),
        "mechanical_passed": mechanical_passed,
        "mechanical_reward": mechanical_reward,
        "rubric_item_rows": rubric_items,
        "rubric_eval_status": "pending_rubric_judge_or_expert",
        "checks": checks,
        "xlsx_reports": xlsx_reports,
        "docx_reports": docx_reports,
    }


def main() -> int:
    parser = argparse.ArgumentParser(description="Harbor 专家办公任务包独立机械验证脚本")
    parser.add_argument("--output-dir", type=Path, required=True)
    parser.add_argument("--min-formulas", type=int, default=DEFAULT_MIN_FORMULAS)
    parser.add_argument("--result-out", type=Path, default=None)
    parser.add_argument("--reward-out", type=Path, default=None)
    args = parser.parse_args()

    res = verify_deliverables(args.output_dir, min_formulas=args.min_formulas)
    if args.result_out is not None:
        args.result_out.parent.mkdir(parents=True, exist_ok=True)
        args.result_out.write_text(json.dumps(res, ensure_ascii=False, indent=2) + "\\n", encoding="utf-8")
    if args.reward_out is not None:
        args.reward_out.parent.mkdir(parents=True, exist_ok=True)
        args.reward_out.write_text(f"{res['mechanical_reward']}\\n", encoding="utf-8")

    print(
        f"harbor-verify: mechanical_passed={res['mechanical_passed']} "
        f"reward={res['mechanical_reward']} checks={sum(1 for c in res['checks'] if c['passed'])}/{len(res['checks'])}"
    )
    return 0 if res["mechanical_passed"] else 1


if __name__ == "__main__":
    sys.exit(main())
'''


def export_harbor_task(
    task_pack_dir: Path,
    out_dir: Path,
    profile_name: str = "flagship_default",
    freeze_json: Optional[Path] = None,
) -> Dict[str, Any]:
    """将专家办公任务包只读导出为标准 Harbor 三元组目录。"""
    profile = get_profile(profile_name)
    pg = load_pack_gate()
    repo_root = Path(__file__).resolve().parent.parent
    pg_src = repo_root / "scripts" / "pack_gate.py"

    if out_dir.exists():
        shutil.rmtree(out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)

    task_md = task_pack_dir / "task" / "task.md"
    shutil.copy2(task_md, out_dir / "instruction.md")

    ref_copied = _copy_tree_clean(task_pack_dir / "reference_files", out_dir / "environment" / "reference_files")
    gt_copied = _copy_tree_clean(task_pack_dir / "ground_truth", out_dir / "solution" / "ground_truth")
    rubric_copied = _copy_tree_clean(task_pack_dir / "rubric", out_dir / "tests")

    vendor_dir = out_dir / "tests" / "_vendor"
    vendor_dir.mkdir(parents=True, exist_ok=True)
    shutil.copy2(pg_src, vendor_dir / "pack_gate.py")
    verify_py = out_dir / "tests" / "verify.py"
    rendered_verify = _HARBOR_VERIFY_PY.replace(
        "__DEFAULT_MIN_FORMULAS__", str(int(profile.gates.min_gt_formulas))
    )
    verify_py.write_text(rendered_verify, encoding="utf-8")
    verify_py.chmod(0o755)

    source_hashes = pg._collect_task_hashes(task_pack_dir)
    bundle_digest = hashlib.sha256(
        json.dumps(source_hashes, sort_keys=True, ensure_ascii=False).encode("utf-8")
    ).hexdigest()
    freeze_git = "unknown"
    if freeze_json is not None and freeze_json.is_file():
        fdata = json.loads(freeze_json.read_text(encoding="utf-8"))
        freeze_git = str(fdata.get("git_head", "unknown"))

    exts = sorted({Path(p).suffix.lower() for p in ref_copied})
    task_toml = (
        'schema = "harbor-expert-v1"\n'
        f'task_id = "{task_pack_dir.name}"\n'
        f'profile = "{profile.name}"\n'
        'verifier_mode = "hybrid_mechanical_and_rubric"\n'
        f'exported_at = "{_now_iso()}"\n'
        f'source_git_head = "{freeze_git}"\n'
        f'source_bundle_sha256 = "{bundle_digest}"\n'
        f'min_formulas = {profile.gates.min_gt_formulas}\n'
        "\n"
        "[world]\n"
        f"reference_file_count = {len(ref_copied)}\n"
        f"reference_formats = {json.dumps(exts, ensure_ascii=False)}\n"
        "\n"
        "[verifier]\n"
        'entrypoint = "python3 tests/verify.py --output-dir <output_dir>"\n'
        'rubric_csv = "tests/rubric.csv"\n'
        'rubric_xlsx = "tests/rubric.xlsx"\n'
    )
    (out_dir / "task.toml").write_text(task_toml, encoding="utf-8")

    return {
        "exported_at": _now_iso(),
        "task_id": task_pack_dir.name,
        "out_dir": out_dir.as_posix(),
        "source_bundle_sha256": bundle_digest,
        "reference_files": ref_copied,
        "ground_truth_files": gt_copied,
        "verifier_files": sorted(rubric_copied + ["verify.py", "_vendor/pack_gate.py"]),
    }


def export_dpo_pairs(
    task_root: Path,
    out_jsonl: Path,
    profile_name: str = "flagship_default",
    min_score_margin: Optional[float] = None,
) -> Dict[str, Any]:
    """
    从同一冻结任务包的多模型公平盲测结果抽取偏好对（dpo_pairs.jsonl）。
    硬约束：chosen 必须满足 0 越界、0 公式报错、双文件完整交付，避免“高分带循环报错”混入正样本。
    """
    profile: ExpertRuleProfile = get_profile(profile_name)
    margin = float(min_score_margin if min_score_margin is not None else profile.dpo_min_score_margin)
    task_pack_dir, freeze_json = discover_task_paths(task_root)
    task_md_text = (task_pack_dir / "task" / "task.md").read_text(encoding="utf-8")

    freeze_sha = _file_sha256(freeze_json) if (freeze_json is not None and freeze_json.is_file()) else None
    tele = scan_task_telemetry(task_root, profile_name=profile.name)
    spec_scores = load_eval_spec_scores(task_root)

    candidates: List[Dict[str, Any]] = []
    for label, sdata in sorted(spec_scores.items()):
        run_id = sdata.get("run_id", "run_01")
        matched_tele = None
        for r in tele["runs"]:
            if r["label"] == label and r["run_id"] == run_id:
                matched_tele = r
                break
        model_dir = task_root / "盲测运行" / run_id / label
        final_reply = ""
        reply_path = model_dir / "最终回复.md"
        if reply_path.is_file():
            final_reply = reply_path.read_text(encoding="utf-8", errors="ignore")[:4000]

        candidates.append({
            "label": label,
            "run_id": run_id,
            "score": float(sdata["total_score"]),
            "headline_result": sdata.get("headline_result", ""),
            "failed_items": sdata.get("failed_items", []),
            "triggered_deductions": sdata.get("triggered_deductions", []),
            "telemetry": matched_tele,
            "final_reply_excerpt": final_reply,
            "model_dir": model_dir.as_posix(),
        })

    pairs: List[Dict[str, Any]] = []
    for ch in candidates:
        ch_t = ch["telemetry"]
        if ch_t is None:
            continue
        ch_clean = not (
            ch_t["violation_count"] > 0
            or ch_t["xlsx_health"]["error_count"] > 0
            or ch_t["xlsx_health"]["cached_mismatch"] > 0
            or ch_t["deliverables"]["missing_deliverable"]
            or ch_t["timed_out"]
        )
        if not ch_clean:
            continue

        for rj in candidates:
            if ch["label"] == rj["label"]:
                continue
            gap = round(ch["score"] - rj["score"], 2)
            if gap < margin:
                continue
            rj_t = rj["telemetry"]
            neg_tags: List[str] = []
            if rj_t is not None:
                if rj_t["timed_out"]:
                    neg_tags.append("timeout_incomplete")
                if rj_t["deliverables"]["missing_deliverable"]:
                    neg_tags.append("missing_deliverable")
                if rj_t["xlsx_health"]["has_circ"]:
                    neg_tags.append("excel_circular_ref")
                if rj_t["xlsx_health"]["error_count"] > 0:
                    neg_tags.append("excel_formula_errors")
                if rj_t["xlsx_health"]["cached_checked"] == 0 and rj_t["xlsx_health"]["formula_total"] > 0:
                    neg_tags.append("zero_formula_cache")
            if rj["triggered_deductions"]:
                neg_tags.append("rubric_redline_triggered")
            if not neg_tags:
                neg_tags.append("lower_rubric_coverage")

            pairs.append({
                "pair_id": f"dpo_{task_pack_dir.name}_{ch['run_id']}_{ch['label']}_vs_{rj['label']}",
                "task_id": task_pack_dir.name,
                "profile": profile.name,
                "freeze_sha256": freeze_sha,
                "score_margin": gap,
                "prompt": task_md_text,
                "chosen": {
                    "label": ch["label"],
                    "run_id": ch["run_id"],
                    "model": (ch_t or {}).get("requested_model", ch["label"]),
                    "rubric_score": ch["score"],
                    "shaped_score": (ch_t or {}).get("shaped_score"),
                    "formula_errors": (ch_t or {}).get("xlsx_health", {}).get("error_count", 0),
                    "deliverables": (ch_t or {}).get("deliverables", {}).get("files", []),
                    "headline_result": ch["headline_result"],
                    "final_reply_excerpt": ch["final_reply_excerpt"],
                    "artifact_dir": ch["model_dir"],
                },
                "rejected": {
                    "label": rj["label"],
                    "run_id": rj["run_id"],
                    "model": (rj_t or {}).get("requested_model", rj["label"]),
                    "rubric_score": rj["score"],
                    "shaped_score": (rj_t or {}).get("shaped_score"),
                    "formula_errors": (rj_t or {}).get("xlsx_health", {}).get("error_count"),
                    "deliverables": (rj_t or {}).get("deliverables", {}).get("files", []),
                    "negative_tags": sorted(set(neg_tags)),
                    "failed_item_ids": [x["id"] for x in rj["failed_items"]],
                    "triggered_deductions": rj["triggered_deductions"],
                    "behavioral_penalty": (rj_t or {}).get("behavioral_penalty"),
                    "headline_result": rj["headline_result"],
                    "final_reply_excerpt": rj["final_reply_excerpt"],
                    "artifact_dir": rj["model_dir"],
                },
                "exported_at": _now_iso(),
            })

    out_jsonl.parent.mkdir(parents=True, exist_ok=True)
    with out_jsonl.open("w", encoding="utf-8") as f:
        for item in pairs:
            f.write(json.dumps(item, ensure_ascii=False) + "\n")

    return {
        "exported_at": _now_iso(),
        "task_id": task_pack_dir.name,
        "out_jsonl": out_jsonl.as_posix(),
        "min_score_margin": margin,
        "candidate_count": len(candidates),
        "pair_count": len(pairs),
        "pair_ids": [p["pair_id"] for p in pairs],
    }
