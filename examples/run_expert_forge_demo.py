#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
零 API Key 端到端合成演示（对齐 MiniMax-M4 Section 6 与 RepoForge 双轨闭环）：

在 demo_output/expert_forge_e2e/ 下 100% 合成运行：
1. 调用 build_toy_demo 生成多格式任务包（5 份 4 格式材料、动态公式底稿、双表 Rubric、SHA-256 冻结指纹）
2. 构造 3 个典型合成盲测模型现场（无私密日志）：
   - model_alpha：100/100，0 公式报错，双文件完整交付（标准正样本）
   - model_beta：91/100，双文件完整但注入真实 #CIRC! 循环引用（演示 DPO 剔除带报错高分样本）
   - model_gamma：42/100，模拟 1800s 超时 + 输出截断 + 连续 10 轮修补循环 + 缺交 Word + 零公式缓存
3. 运行 `expert_forge pipeline`：Gate 1~2 -> 冻结核验 -> Gate 5 对抗验题 -> 遥测与行为惩罚 ->
   脱敏 Failure Cards -> 自动分桶 -> Harbor 三元组导出 -> DPO JSONL 导出
4. 独立执行导出的 Harbor `tests/verify.py`，验证标准答案 PASS（reward=1.0）且循环引用样本 FAIL（rc=1）
5. 运行 `expert_forge target-rank`：用脱敏 `failure_cards.jsonl` 对合成候选素材列表做靶向加权重排（MSynth Targeted #2）
6. 运行 `expert_forge snapshot`：将脱敏办公目录一键拍快照封装为任务包、通过 Gate 5 + SHA-256 冻结并导出 Harbor（MSynth Targeted #3）
"""

import json
from pathlib import Path
import shutil
import subprocess
import sys
from typing import Any, Dict, List

ROOT = Path(__file__).resolve().parents[1]
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))
if str(ROOT / "examples") not in sys.path:
    sys.path.insert(0, str(ROOT / "examples"))

import build_toy_demo  # noqa: E402
from expert_forge.cli import main as ef_main  # noqa: E402
from expert_forge.mill_gate import _clone_and_mutate_xlsx  # noqa: E402
from expert_forge._pack_gate_bridge import load_pack_gate  # noqa: E402


def _write_json(path: Path, data: Any) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(data, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")


def _synthesize_blind_runs(task_root: Path) -> Path:
    """在合成任务目录下生成 3 个代表性模型盲测落盘现场与对应 eval_spec。"""
    pg = load_pack_gate()
    pack_dir = task_root / "任务包_DEMO_星辰商贸订单对账"
    gt_xlsx = pack_dir / "ground_truth" / "星辰商贸_2026Q1_对账复核底稿.xlsx"
    gt_docx = pack_dir / "ground_truth" / "星辰商贸_2026Q1_对账复核意见书.docx"
    rubric_xlsx = pack_dir / "rubric" / "rubric.xlsx"

    run_root = task_root / "盲测运行" / "run_01"
    exec_dir = task_root / "执行记录"
    exec_dir.mkdir(parents=True, exist_ok=True)

    # 1) model_alpha：100 分、0 公式报错、完整双文件
    alpha_dir = run_root / "model_alpha"
    alpha_out = alpha_dir / "workspace" / "output"
    alpha_out.mkdir(parents=True, exist_ok=True)
    shutil.copy2(gt_xlsx, alpha_out / gt_xlsx.name)
    shutil.copy2(gt_docx, alpha_out / gt_docx.name)
    alpha_rec = pg.recalc_workbook(alpha_out / gt_xlsx.name)
    _write_json(alpha_dir / "meta.json", {
        "label": "model_alpha",
        "run_id": "run_01",
        "engine": "codex",
        "requested_model": "demo-frontier-a",
        "response_model": "demo-frontier-a",
        "elapsed_seconds": 312.4,
        "returncode": 0,
        "error": None,
        "token_usage": {"input_tokens": 420000, "cached_input_tokens": 390000, "output_tokens": 14000},
        "output_files": [{"name": gt_xlsx.name}, {"name": gt_docx.name}],
    })
    _write_json(alpha_dir / "audit_summary.json", {
        "violation_count": 0,
        "violations": [],
        "output_files": [{"name": gt_xlsx.name}, {"name": gt_docx.name}],
        "xlsx_recalc": [{k: v for k, v in alpha_rec.items() if k != "values"}],
    })
    (alpha_dir / "运行事件.jsonl").write_text(
        "\n".join([
            json.dumps({"type": "turn.started"}),
            json.dumps({"type": "item.completed", "item": {"type": "command_execution", "command": "ls reference_files", "exit_code": 0}}),
            json.dumps({"type": "item.completed", "item": {"type": "command_execution", "command": "python3 build_xlsx.py", "exit_code": 0}}),
        ]) + "\n",
        encoding="utf-8",
    )
    (alpha_dir / "最终回复.md").write_text("已完成全量订单对账复核与动态公式验算，双文件交付至 output/。\n", encoding="utf-8")

    # 2) model_beta：91 分，但底稿注入真实 #CIRC! 循环引用（模拟高分却存在静态公式环）
    beta_dir = run_root / "model_beta"
    beta_out = beta_dir / "workspace" / "output"
    beta_out.mkdir(parents=True, exist_ok=True)
    _clone_and_mutate_xlsx(gt_xlsx, beta_out / gt_xlsx.name, "trap_circ_ref")
    shutil.copy2(gt_docx, beta_out / gt_docx.name)
    beta_rec = pg.recalc_workbook(beta_out / gt_xlsx.name)
    _write_json(beta_dir / "meta.json", {
        "label": "model_beta",
        "run_id": "run_01",
        "engine": "codex",
        "requested_model": "demo-frontier-b",
        "response_model": "demo-frontier-b",
        "elapsed_seconds": 365.0,
        "returncode": 0,
        "error": None,
        "token_usage": {"input_tokens": 380000, "cached_input_tokens": 345000, "output_tokens": 13500},
        "output_files": [{"name": gt_xlsx.name}, {"name": gt_docx.name}],
    })
    _write_json(beta_dir / "audit_summary.json", {
        "violation_count": 0,
        "violations": [],
        "output_files": [{"name": gt_xlsx.name}, {"name": gt_docx.name}],
        "xlsx_recalc": [{k: v for k, v in beta_rec.items() if k != "values"}],
    })
    (beta_dir / "运行事件.jsonl").write_text(
        json.dumps({"type": "turn.started"}) + "\n"
        + json.dumps({"type": "item.completed", "item": {"type": "command_execution", "command": "python3 build_xlsx.py", "exit_code": 0}}) + "\n",
        encoding="utf-8",
    )
    (beta_dir / "最终回复.md").write_text("已输出对账底稿与复核意见书（存在静态公式循环引用）。\n", encoding="utf-8")

    # 3) model_gamma：42 分、超时缺交 Word、1 次输出截断、连续 10 轮脚本修补循环、零公式缓存
    gamma_dir = run_root / "model_gamma"
    gamma_out = gamma_dir / "workspace" / "output"
    gamma_out.mkdir(parents=True, exist_ok=True)
    _clone_and_mutate_xlsx(gt_xlsx, gamma_out / gt_xlsx.name, "trap_circ_ref")
    _write_json(gamma_dir / "meta.json", {
        "label": "model_gamma",
        "run_id": "run_01",
        "engine": "openai_compat",
        "requested_model": "demo-mid-tier",
        "response_model": "demo-mid-tier",
        "elapsed_seconds": 1801.5,
        "returncode": 124,
        "error": "达到总超时上限 1800s",
        "token_usage": {"input_tokens": 2400000, "cached_input_tokens": 2280000, "output_tokens": 68000},
        "output_files": [{"name": gt_xlsx.name}],
    })
    _write_json(gamma_dir / "audit_summary.json", {
        "violation_count": 0,
        "violations": [],
        "output_files": [{"name": gt_xlsx.name}],
        "xlsx_recalc": [{
            "file": gt_xlsx.name,
            "formula_total": 42,
            "error_count": 6,
            "errors": [{"sheet": "订单对账明细", "coord": "E2", "error": "#VALUE!（跨表坐标错误）"}],
            "cached_checked": 0,
            "cached_mismatch": 0,
        }],
    })
    gamma_events: List[str] = []
    for turn in range(1, 11):
        gamma_events.append(json.dumps({
            "turn": turn,
            "type": "assistant",
            "finish_reason": "length" if turn == 4 else "tool_calls",
            "seconds": 25.0,
            "tool_calls": [{"function": {"name": "write_file", "arguments": "{\"path\": \"build_xlsx.py\"}"}}],
        }, ensure_ascii=False))
    (gamma_dir / "运行事件.jsonl").write_text("\n".join(gamma_events) + "\n", encoding="utf-8")
    (gamma_dir / "最终回复.md").write_text("超时中止，仅落盘部分 Excel 底稿。\n", encoding="utf-8")

    # 对应三份合成 eval_spec
    points = [7, 7, 7, 7, 7, 7, 7, 7, 7, 7, 6, 6, 6, 6, 6]

    def _build_spec(label: str, failed_ids: List[str], ded_d2: bool) -> Dict[str, Any]:
        judgments = []
        for idx, pts in enumerate(points, start=1):
            rid = f"R{idx:02d}"
            ok = rid not in failed_ids
            judgments.append({
                "id": rid,
                "status": "达到" if ok else "未达到",
                "score": pts if ok else 0,
                "reason": "合成演示达标" if ok else "合成演示未达标",
            })
        judgments.extend([
            {"id": "D1", "status": "未触发", "score": 0, "reason": "未触发"},
            {"id": "D2", "status": "触发" if ded_d2 else "未触发", "score": -5 if ded_d2 else 0, "reason": "存在公式报错" if ded_d2 else "0 报错"},
            {"id": "D3", "status": "未触发", "score": 0, "reason": "未触发"},
        ])
        return {
            "rubric_xlsx": rubric_xlsx.as_posix(),
            "report_title": f"合成示例体验评测报告（{label} · run_01）",
            "report_subtitle": f"合成演示 run_01 · {label}",
            "headline_result": f"{label} 合成演示评分记录",
            "judgments": judgments,
        }

    _write_json(exec_dir / "eval_spec_model_alpha_体验评测.json", _build_spec("model_alpha", [], False))
    _write_json(exec_dir / "eval_spec_model_beta_体验评测.json", _build_spec("model_beta", ["R15"], True))
    _write_json(
        exec_dir / "eval_spec_model_gamma_体验评测.json",
        _build_spec("model_gamma", ["R08", "R09", "R10", "R11", "R12", "R13", "R14", "R15"], True),
    )
    return beta_out


def run_demo(base_dir: Path) -> int:
    task_root = base_dir / "synthetic_task_root"
    export_dir = base_dir / "pipeline_artifacts"
    if base_dir.exists():
        shutil.rmtree(base_dir)

    if build_toy_demo.build_demo(task_root) != 0:
        return 1
    beta_out = _synthesize_blind_runs(task_root)

    # 运行完整 expert_forge pipeline
    rc = ef_main([
        "pipeline",
        str(task_root),
        "--out-dir",
        str(export_dir),
        "--profile",
        "flagship_default",
    ])
    if rc != 0:
        print("❌ expert_forge pipeline 返回非零退出码")
        return 1

    # 独立执行导出的 Harbor tests/verify.py
    harbor_dir = export_dir / "harbor_task"
    verify_py = harbor_dir / "tests" / "verify.py"
    gt_proc = subprocess.run(
        [sys.executable, str(verify_py), "--output-dir", str(harbor_dir / "solution" / "ground_truth")],
        stdout=subprocess.PIPE,
        stderr=subprocess.PIPE,
        text=True,
        timeout=60,
    )
    beta_proc = subprocess.run(
        [sys.executable, str(verify_py), "--output-dir", str(beta_out)],
        stdout=subprocess.PIPE,
        stderr=subprocess.PIPE,
        text=True,
        timeout=60,
    )
    print(f"Harbor verify (ground_truth): rc={gt_proc.returncode} | {gt_proc.stdout.strip()}")
    print(f"Harbor verify (model_beta #CIRC!): rc={beta_proc.returncode} | {beta_proc.stdout.strip()}")
    if gt_proc.returncode != 0 or beta_proc.returncode == 0:
        return 1

    # 5. MSynth Targeted #2：使用脱敏 failure_cards.jsonl 对合成候选素材做靶向加权重排
    cand_jsonl = export_dir / "synthetic_candidates.jsonl"
    cand_jsonl.write_text(
        "\n".join([
            json.dumps({"id": "C1", "grade": "强", "total": 10, "title": "通用行政会议纪要模板整理"}, ensure_ascii=False),
            json.dumps({"id": "C2", "grade": "强", "total": 8, "title": "跨期收入与税会差异专项核查意见及调整分录底稿"}, ensure_ascii=False),
            json.dumps({"id": "C3", "grade": "弱", "total": 4, "title": "税会差异核查意见与调整分录底稿汇总（仅单页片段）"}, ensure_ascii=False),
        ]) + "\n",
        encoding="utf-8",
    )
    ranked_out = export_dir / "ranked_candidates.json"
    rc_rank = ef_main([
        "target-rank",
        "--cards",
        str(export_dir / "failure_cards.jsonl"),
        "--candidates",
        str(cand_jsonl),
        "--out",
        str(ranked_out),
    ])
    if rc_rank != 0:
        return 1
    ranked_data = json.loads(ranked_out.read_text(encoding="utf-8"))
    top_ids = [r["id"] for r in ranked_data["ranked_items"]]
    print(f"Targeted Rank order: {top_ids} (matched={ranked_data['matched_candidates']}/{ranked_data['total_candidates']})")
    if top_ids != ["C2", "C1", "C3"]:
        print("❌ target-rank 排序未符合预期（强档靶向优先且弱档不越级）")
        return 1

    # 6. MSynth Targeted #3：Workspace Snapshot Replay（防敏感词残留 + Gate 5 + 冻结 + Harbor 导出）
    pack_dir = task_root / "任务包_DEMO_星辰商贸订单对账"
    snap_out = base_dir / "snapshot_replay"
    snap_harbor = snap_out / "harbor_from_snapshot"
    rc_snap = ef_main([
        "snapshot",
        str(pack_dir / "reference_files"),
        "--query",
        "请基于 reference_files/ 中的原始单据独立完成季度订单对账复核，并输出可重算 Excel 底稿与 Word 复核意见书至 output/。",
        "--out-dir",
        str(snap_out),
        "--task-name",
        "DEMO_SNAP_REPLAY",
        "--profile",
        "flagship_default",
        "--redact-terms",
        "机密真实客户A",
        "--ground-truth-dir",
        str(pack_dir / "ground_truth"),
        "--rubric-dir",
        str(pack_dir / "rubric"),
        "--export-harbor",
        str(snap_harbor),
    ])
    if rc_snap != 0:
        return 1
    snap_verify = subprocess.run(
        [sys.executable, str(snap_harbor / "tests" / "verify.py"), "--output-dir", str(snap_harbor / "solution" / "ground_truth")],
        stdout=subprocess.PIPE,
        stderr=subprocess.PIPE,
        text=True,
        timeout=60,
    )
    print(f"Snapshot Harbor verify: rc={snap_verify.returncode} | {snap_verify.stdout.strip()}")
    if snap_verify.returncode != 0:
        return 1

    print("\n🎉 expert_forge 全链路合成演示（含 target-rank + snapshot 飞轮）完成！查看报告：", export_dir / "report.md")
    return 0


if __name__ == "__main__":
    sys.exit(run_demo(ROOT / "demo_output" / "expert_forge_e2e"))
