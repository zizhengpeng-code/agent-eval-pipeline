# -*- coding: utf-8 -*-
"""
expert_forge 统一命令行入口（与编码轨 RepoForge CLI 同构，支持单步调用与一键 pipeline）。
"""

import argparse
import json
from pathlib import Path
import sys
from typing import Any, Dict, List, Optional

from .bucketing import bucket_task, discover_task_paths
from .exporters import export_dpo_pairs, export_harbor_task
from .mill_gate import review_task_pack
from .rules_registry import list_profiles, verify_all_profiles
from .snapshot import capture_office_snapshot
from .targeting import rank_candidates_by_targeting
from .telemetry import extract_failure_cards, scan_task_telemetry


def _write_json(path: Path, data: Any) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(data, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")


def _write_jsonl(path: Path, rows: List[Dict[str, Any]]) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    with path.open("w", encoding="utf-8") as f:
        for r in rows:
            f.write(json.dumps(r, ensure_ascii=False) + "\n")


def _render_pipeline_markdown(
    task_root: Path,
    bucket_res: Dict[str, Any],
    tele_res: Dict[str, Any],
    cards: List[Dict[str, Any]],
    harbor_res: Dict[str, Any],
    dpo_res: Dict[str, Any],
) -> str:
    """生成可直接审阅的中文全链路体检与导出报告。"""
    vm = bucket_res["verified_metrics"]
    g5 = vm.get("gate5_summary") or {}
    lines: List[str] = [
        f"# expert_forge 全链路体检与导出报告｜{task_root.name}",
        "",
        f"- **任务根目录**：`{task_root.as_posix()}`",
        f"- **规则 Profile**：`{bucket_res['profile']}`",
        f"- **自动分桶结论**：`{bucket_res['bucket']}`（Mill 结论：`{vm['mill_decision']}`）",
        f"- **冻结指纹校验**：`{vm['freeze_passed']}`（全程严格只读）",
        "",
        "## 一、门禁与机械对抗结果",
        "",
        f"- **Gate 1~2**：`passed={bucket_res['mill_report']['gate1_gate2']['passed']}`（问题数 `{bucket_res['mill_report']['gate1_gate2']['error_count']}`）",
        f"- **Gate 5 对抗验题（Mill Mechanical Gate）**："
        f"golden=`{g5.get('golden_ok')}` · nop拦截=`{g5.get('nop_ok')}` · "
        f"traps捕获=`{g5.get('traps_caught')}` · alternatives通过=`{g5.get('alternatives_passed')}`",
        "",
        "## 二、多模型盲测遥测与行为惩罚",
        "",
        "| 批次 | 模型标签 | 引擎 | 耗时(s) | 缓存命中率 | 截断 | 最大修补连击 | 公式/报错/缓存 | 原始分 | 行为惩罚 | 塑形分 |",
        "| --- | --- | --- | ---: | ---: | ---: | ---: | --- | ---: | ---: | ---: |",
    ]
    for r in tele_res["runs"]:
        xh = r["xlsx_health"]
        ev = r["events"]
        tu = r["token_usage"]
        raw_s = "-" if r["raw_rubric_score"] is None else f"{r['raw_rubric_score']}"
        shp_s = "-" if r["shaped_score"] is None else f"{r['shaped_score']}"
        lines.append(
            f"| {r['run_id']} | {r['label']} | {r['engine']} | {r['elapsed_seconds']:.1f} | "
            f"{tu['cache_hit_ratio']:.1%} | {ev['length_truncations']} | {ev['max_patch_streak']} | "
            f"{xh['formula_total']}/{xh['error_count']}/{xh['cached_checked']} | "
            f"{raw_s} | -{r['behavioral_penalty']} | {shp_s} |"
        )

    lines.extend([
        "",
        "## 三、脱敏失败卡片（Failure Cards）与回流资产",
        "",
        f"- 共提取 **{len(cards)}** 张脱敏失败卡片（零实体/零答案泄露）：",
    ])
    for c in cards:
        lines.append(f"  - `{c['pattern_id']}`（观测 {c['observed_count']} 次）：{c['title']}")

    lines.extend([
        "",
        "## 四、生态导出产物",
        "",
        f"- **Harbor 三元组目录**：`{harbor_res['out_dir']}`（Bundle SHA-256：`{harbor_res['source_bundle_sha256'][:16]}...`）",
        f"- **DPO 偏好对文件**：`{dpo_res['out_jsonl']}`（共 `{dpo_res['pair_count']}` 对，最小分差 `{dpo_res['min_score_margin']}`）",
        "",
        "## 五、分桶依据与待领域专家确认事项",
        "",
        "### 已验证分桶依据",
    ])
    for reason in bucket_res["reasons"]:
        lines.append(f"- {reason}")
    lines.append("")
    lines.append("### 待领域专家确认")
    for item in bucket_res["pending_expert_confirmations"]:
        lines.append(f"- {item}")
    lines.append("")
    return "\n".join(lines)


def main(argv: Optional[List[str]] = None) -> int:
    parser = argparse.ArgumentParser(
        prog="python3 -m expert_forge",
        description="专家办公任务对抗验题、遥测分桶与 Harbor/DPO 导出工具（Cowork / Finance 轨）",
    )
    sub = parser.add_subparsers(dest="cmd", required=True)

    sub.add_parser("profiles", help="列出全部声明式规则 Profile")
    sub.add_parser("verify-rules", help="校验全部规则 Profile 的 12 条形式化不变量")

    p_mill = sub.add_parser("mill", help="执行 Gate 1~2 + 冻结核验 + Gate 5 机械对抗 + Rubric 审题")
    p_mill.add_argument("task_dir", type=Path)
    p_mill.add_argument("--profile", default="flagship_default")
    p_mill.add_argument("--freeze", type=Path, default=None)
    p_mill.add_argument("--adversarial-dir", type=Path, default=None)
    p_mill.add_argument("--json-out", type=Path, default=None)

    p_tele = sub.add_parser("telemetry", help="扫描任务盲测日志，输出过程遥测与行为惩罚报告")
    p_tele.add_argument("task_root", type=Path)
    p_tele.add_argument("--profile", default="flagship_default")
    p_tele.add_argument("--json-out", type=Path, default=None)

    p_fc = sub.add_parser("failure-cards", help="提取脱敏失败卡片与上游定向挖掘建议")
    p_fc.add_argument("task_root", type=Path)
    p_fc.add_argument("--profile", default="flagship_default")
    p_fc.add_argument("--out", type=Path, required=True)
    p_fc.add_argument("--hints-out", type=Path, default=None)

    p_bk = sub.add_parser("bucket", help="综合门禁与多模型盲测自动分桶入池")
    p_bk.add_argument("task_root", type=Path)
    p_bk.add_argument("--profile", default="flagship_default")
    p_bk.add_argument("--json-out", type=Path, default=None)

    p_hb = sub.add_parser("export-harbor", help="只读导出标准 Harbor (Query, World, Verifier) 目录")
    p_hb.add_argument("task_pack_dir", type=Path)
    p_hb.add_argument("--out", type=Path, required=True)
    p_hb.add_argument("--profile", default="flagship_default")
    p_hb.add_argument("--freeze", type=Path, default=None)

    p_dpo = sub.add_parser("export-dpo", help="从多模型公平盲测导出 DPO / Hard Negatives JSONL")
    p_dpo.add_argument("task_root", type=Path)
    p_dpo.add_argument("--out", type=Path, required=True)
    p_dpo.add_argument("--profile", default="flagship_default")
    p_dpo.add_argument("--min-margin", type=float, default=None)

    p_pipe = sub.add_parser("pipeline", help="一键只读运行 Mill + 遥测 + Failure Cards + 分桶 + Harbor/DPO 导出")
    p_pipe.add_argument("task_root", type=Path)
    p_pipe.add_argument("--out-dir", type=Path, required=True)
    p_pipe.add_argument("--profile", default="flagship_default")

    p_snap = sub.add_parser("snapshot", help="将本地脱敏办公目录拍快照并封装为任务包 / Harbor 候选")
    p_snap.add_argument("workspace_dir", type=Path)
    p_snap.add_argument("--query", required=True, help="自然语言任务目标（禁止泄露解法）")
    p_snap.add_argument("--out-dir", type=Path, required=True)
    p_snap.add_argument("--task-name", default=None)
    p_snap.add_argument("--profile", default="flagship_default")
    p_snap.add_argument("--redact-terms", nargs="*", default=None, help="严禁残留的敏感词（如真实公司名、人名）")
    p_snap.add_argument("--ground-truth-dir", type=Path, default=None)
    p_snap.add_argument("--rubric-spec", type=Path, default=None)
    p_snap.add_argument("--rubric-dir", type=Path, default=None)
    p_snap.add_argument("--export-harbor", type=Path, default=None)

    p_tr = sub.add_parser("target-rank", help="用脱敏 Failure Cards / Targeting Hints 对候选素材列表做靶向加权重排")
    p_tr.add_argument("--cards", type=Path, required=True, help="failure_cards.jsonl / targeting_hints.json / bucket_report.json")
    p_tr.add_argument("--candidates", type=Path, required=True, help="候选素材或任务 JSONL / JSON 列表")
    p_tr.add_argument("--out", type=Path, default=None)

    args = parser.parse_args(argv)

    if args.cmd == "profiles":
        for p in list_profiles():
            print(f"- {p['name']}: {p['description']}")
        return 0

    if args.cmd == "verify-rules":
        ok, rep = verify_all_profiles()
        for pname, items in rep.items():
            passed = sum(1 for x in items if x["passed"])
            mark = "✅" if passed == len(items) else "❌"
            print(f"{mark} profile={pname}: {passed}/{len(items)} invariants passed")
            for x in items:
                if not x["passed"]:
                    print(f"   FAIL {x['id']}: {x['rule']}")
        return 0 if ok else 1

    if args.cmd == "mill":
        res = review_task_pack(
            args.task_dir,
            profile_name=args.profile,
            freeze_json=args.freeze,
            adversarial_dir=args.adversarial_dir,
        )
        if args.json_out is not None:
            _write_json(args.json_out, res)
        g5 = res["gate5_mechanical_adversarial"].get("summary", {})
        print(
            f"mill: decision={res['decision']} gate12_ok={res['gate1_gate2']['passed']} "
            f"gate5={g5} proposals={len(res['rubric_proposals'])}"
        )
        return 0 if res["decision"] != "unrecoverable" else 1

    if args.cmd == "telemetry":
        res = scan_task_telemetry(args.task_root, profile_name=args.profile)
        if args.json_out is not None:
            _write_json(args.json_out, res)
        print(f"telemetry: task_root={args.task_root.name} runs={res['run_count']}")
        for r in res["runs"]:
            print(
                f"  - {r['run_id']}/{r['label']}: elapsed={r['elapsed_seconds']:.1f}s "
                f"raw={r['raw_rubric_score']} penalty=-{r['behavioral_penalty']} "
                f"shaped={r['shaped_score']} errs={r['xlsx_health']['error_count']}"
            )
        return 0

    if args.cmd == "failure-cards":
        cards, hints = extract_failure_cards(args.task_root, profile_name=args.profile)
        _write_jsonl(args.out, cards)
        if args.hints_out is not None:
            _write_json(args.hints_out, hints)
        print(f"failure-cards: extracted={len(cards)} -> {args.out}")
        return 0

    if args.cmd == "bucket":
        res = bucket_task(args.task_root, profile_name=args.profile)
        if args.json_out is not None:
            _write_json(args.json_out, res)
        print(f"bucket: task={args.task_root.name} bucket={res['bucket']}")
        for r in res["reasons"]:
            print("  -", r)
        return 0 if res["bucket"] != "unrecoverable" else 1

    if args.cmd == "export-harbor":
        res = export_harbor_task(
            args.task_pack_dir,
            args.out,
            profile_name=args.profile,
            freeze_json=args.freeze,
        )
        print(
            f"export-harbor: task={res['task_id']} out={res['out_dir']} "
            f"sha256={res['source_bundle_sha256'][:16]}..."
        )
        return 0

    if args.cmd == "export-dpo":
        res = export_dpo_pairs(
            args.task_root,
            args.out,
            profile_name=args.profile,
            min_score_margin=args.min_margin,
        )
        print(f"export-dpo: task={res['task_id']} pairs={res['pair_count']} -> {res['out_jsonl']}")
        return 0

    if args.cmd == "pipeline":
        out_dir: Path = args.out_dir
        out_dir.mkdir(parents=True, exist_ok=True)
        task_pack_dir, freeze_json = discover_task_paths(args.task_root)
        bucket_res = bucket_task(args.task_root, profile_name=args.profile)
        tele_res = scan_task_telemetry(args.task_root, profile_name=args.profile)
        cards, hints = extract_failure_cards(args.task_root, profile_name=args.profile)
        harbor_res = export_harbor_task(
            task_pack_dir,
            out_dir / "harbor_task",
            profile_name=args.profile,
            freeze_json=freeze_json,
        )
        dpo_res = export_dpo_pairs(
            args.task_root,
            out_dir / "dpo_pairs.jsonl",
            profile_name=args.profile,
        )
        _write_json(out_dir / "mill_report.json", bucket_res["mill_report"])
        _write_json(out_dir / "telemetry.json", tele_res)
        _write_jsonl(out_dir / "failure_cards.jsonl", cards)
        _write_json(out_dir / "targeting_hints.json", hints)
        _write_json(out_dir / "bucket_report.json", bucket_res)
        md = _render_pipeline_markdown(args.task_root, bucket_res, tele_res, cards, harbor_res, dpo_res)
        (out_dir / "report.md").write_text(md, encoding="utf-8")
        print(
            f"✅ pipeline 完成：task={args.task_root.name} bucket={bucket_res['bucket']} "
            f"cards={len(cards)} dpo_pairs={dpo_res['pair_count']} -> {out_dir}"
        )
        return 0 if bucket_res["bucket"] != "unrecoverable" else 1

    if args.cmd == "snapshot":
        res = capture_office_snapshot(
            workspace_dir=args.workspace_dir,
            query=args.query,
            out_dir=args.out_dir,
            task_name=args.task_name,
            profile_name=args.profile,
            redact_terms=args.redact_terms,
            ground_truth_dir=args.ground_truth_dir,
            rubric_spec_json=args.rubric_spec,
            rubric_dir=args.rubric_dir,
            export_harbor_dir=args.export_harbor,
        )
        print(
            f"snapshot: status={res['status']} precheck_passed={res['precheck']['passed']} "
            f"pack={res['task_pack_dir']}"
        )
        if res["status"] in ("blocked_precheck", "failed_mill_gate"):
            return 1
        return 0

    if args.cmd == "target-rank":
        res = rank_candidates_by_targeting(args.candidates, args.cards)
        if args.out is not None:
            _write_json(args.out, res)
        print(
            f"target-rank: total={res['total_candidates']} matched={res['matched_candidates']} "
            f"patterns={res['pattern_ids']}"
        )
        return 0

    return 0


if __name__ == "__main__":
    sys.exit(main())
