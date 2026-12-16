# -*- coding: utf-8 -*-
"""
expert_forge 纯合成单元测试与端到端集成测试（零私密数据、零 API Key、兼容 Python 3.9+）。
"""

import json
from pathlib import Path
import subprocess
import sys
import tempfile
import unittest

ROOT = Path(__file__).resolve().parents[1]
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))
if str(ROOT / "examples") not in sys.path:
    sys.path.insert(0, str(ROOT / "examples"))

import build_toy_demo  # noqa: E402
import run_expert_forge_demo  # noqa: E402
from expert_forge.bucketing import bucket_task  # noqa: E402
from expert_forge.cli import main as ef_main  # noqa: E402
from expert_forge.exporters import export_dpo_pairs, export_harbor_task  # noqa: E402
from expert_forge.mill_gate import review_task_pack  # noqa: E402
from expert_forge.rules_registry import get_profile, verify_all_profiles  # noqa: E402
from expert_forge.snapshot import capture_office_snapshot  # noqa: E402
from expert_forge.targeting import load_targeting_context, rank_candidates_by_targeting  # noqa: E402
from expert_forge.telemetry import extract_failure_cards, parse_events_jsonl  # noqa: E402


class TestExpertForgeRules(unittest.TestCase):
    def test_all_profiles_pass_12_invariants(self) -> None:
        ok, report = verify_all_profiles()
        self.assertTrue(ok, f"规则不变量存在失败项：{report}")
        self.assertEqual(len(report), 4)
        for pname, items in report.items():
            self.assertEqual(len(items), 12, f"{pname} 应包含 12 条不变量")

    def test_unknown_profile_raises(self) -> None:
        with self.assertRaises(ValueError):
            get_profile("invalid_profile_name")


class TestExpertForgeEndToEndSynthetic(unittest.TestCase):
    def test_dual_format_event_parser(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            tdir = Path(tmp)
            oc_log = tdir / "openai_compat.jsonl"
            lines = [
                json.dumps({
                    "turn": i,
                    "type": "assistant",
                    "finish_reason": "length" if i == 2 else "tool_calls",
                    "seconds": 8.0,
                    "tool_calls": [{"function": {"name": "write_file", "arguments": "{\"path\": \"build_xlsx.py\"}"}}],
                })
                for i in range(1, 10)
            ]
            oc_log.write_text("\n".join(lines) + "\n", encoding="utf-8")
            st = parse_events_jsonl(oc_log)
            self.assertEqual(st["format"], "openai_compat")
            self.assertEqual(st["turns"], 9)
            self.assertEqual(st["length_truncations"], 1)
            self.assertEqual(st["max_patch_streak"], 9)

    def test_synthetic_pipeline_mill_bucket_harbor_dpo(self) -> None:
        """在 100% 合成多格式任务包上端到端验证 Gate 5、分桶、脱敏失败卡、Harbor 验算与 DPO 过滤。"""
        with tempfile.TemporaryDirectory() as tmp:
            base = Path(tmp)
            task_root = base / "synthetic_task_root"
            out_dir = base / "pipeline_out"

            self.assertEqual(build_toy_demo.build_demo(task_root), 0)
            beta_out = run_expert_forge_demo._synthesize_blind_runs(task_root)

            # 1. 全链路 CLI 执行
            rc = ef_main(["pipeline", str(task_root), "--out-dir", str(out_dir), "--profile", "flagship_default"])
            self.assertEqual(rc, 0)

            bucket_rep = json.loads((out_dir / "bucket_report.json").read_text(encoding="utf-8"))
            self.assertEqual(bucket_rep["bucket"], "gold_pool")
            g5 = bucket_rep["verified_metrics"]["gate5_summary"]
            self.assertTrue(g5["golden_ok"])
            self.assertTrue(g5["nop_ok"])
            self.assertEqual(g5["traps_caught"], "3/3")
            self.assertEqual(g5["alternatives_passed"], "1/1")
            self.assertTrue(bucket_rep["verified_metrics"]["freeze_passed"])

            # 2. 验证脱敏失败卡不泄露实体名
            cards, hints = extract_failure_cards(task_root, profile_name="flagship_default")
            self.assertGreaterEqual(len(cards), 3)
            blob = json.dumps({"cards": cards, "hints": hints}, ensure_ascii=False)
            self.assertNotIn("星辰商贸", blob)

            # 3. 验证 DPO 严格排除带 #CIRC! 的高分样本 model_beta 作为 chosen
            dpo_rows = [
                json.loads(line)
                for line in (out_dir / "dpo_pairs.jsonl").read_text(encoding="utf-8").splitlines()
                if line.strip()
            ]
            self.assertEqual(len(dpo_rows), 1)
            self.assertEqual(dpo_rows[0]["chosen"]["label"], "model_alpha")
            self.assertEqual(dpo_rows[0]["chosen"]["formula_errors"], 0)
            self.assertEqual(dpo_rows[0]["rejected"]["label"], "model_gamma")

            # 4. 验证导出的 Harbor verify.py 独立执行：GT 过、带循环引用的 model_beta 必败
            verify_py = out_dir / "harbor_task" / "tests" / "verify.py"
            gt_proc = subprocess.run(
                [
                    sys.executable,
                    str(verify_py),
                    "--output-dir",
                    str(out_dir / "harbor_task" / "solution" / "ground_truth"),
                    "--reward-out",
                    str(out_dir / "gt_reward.txt"),
                ],
                stdout=subprocess.PIPE,
                stderr=subprocess.PIPE,
                text=True,
                timeout=60,
            )
            self.assertEqual(gt_proc.returncode, 0, gt_proc.stdout + gt_proc.stderr)
            self.assertEqual((out_dir / "gt_reward.txt").read_text(encoding="utf-8").strip(), "1.0")

            beta_proc = subprocess.run(
                [sys.executable, str(verify_py), "--output-dir", str(beta_out)],
                stdout=subprocess.PIPE,
                stderr=subprocess.PIPE,
                text=True,
                timeout=60,
            )
            self.assertEqual(beta_proc.returncode, 1)

            # 5. 验证饱和分桶、高漂移分桶与篡改冻结强制阻断
            sat = bucket_task(
                task_root,
                profile_name="flagship_default",
                explicit_run_scores={"model_alpha": [99.0], "model_beta": [97.0], "model_gamma": [96.0]},
            )
            self.assertEqual(sat["bucket"], "saturated_drop")

            flaky = bucket_task(
                task_root,
                profile_name="flagship_default",
                explicit_run_scores={"model_alpha": [100.0, 82.0], "model_gamma": [42.0, 44.0]},
            )
            self.assertEqual(flaky["bucket"], "flaky_or_env_fail")

            bad_freeze = base / "bad_freeze.json"
            bad_freeze.write_text(json.dumps({"files": {"task/task.md": "0" * 64}}), encoding="utf-8")
            pack_dir = task_root / "任务包_DEMO_星辰商贸订单对账"
            mill_bad = review_task_pack(pack_dir, profile_name="flagship_default", freeze_json=bad_freeze)
            self.assertEqual(mill_bad["decision"], "unrecoverable")


class TestFlywheelSnapshotAndTargeting(unittest.TestCase):
    def test_snapshot_blocks_redaction_leak_and_spoiler(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            base = Path(tmp)
            ws_leak = base / "ws_leak"
            ws_leak.mkdir()
            (ws_leak / "01_纪要.txt").write_text("待审主体：涉密真实公司甲 2026Q1 账务底稿", encoding="utf-8")
            res_leak = capture_office_snapshot(
                ws_leak,
                query="请复核涉密真实公司甲的季度数据",
                out_dir=base / "out_leak",
                redact_terms=["涉密真实公司甲"],
            )
            self.assertEqual(res_leak["status"], "blocked_precheck")
            self.assertFalse(res_leak["precheck"]["passed"])
            self.assertGreaterEqual(len(res_leak["precheck"]["redaction_leaks"]), 2)

            ws_spoiler = base / "ws_spoiler"
            ws_spoiler.mkdir()
            (ws_spoiler / "01_参考答案汇总.txt").write_text("示例内容", encoding="utf-8")
            res_spoiler = capture_office_snapshot(
                ws_spoiler,
                query="请复核业务材料",
                out_dir=base / "out_spoiler",
            )
            self.assertEqual(res_spoiler["status"], "blocked_precheck")
            self.assertGreaterEqual(len(res_spoiler["precheck"]["spoiler_hits"]), 1)

    def test_snapshot_draft_and_full_verified_harbor_replay(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            base = Path(tmp)
            # 1) 仅提供原始办公目录 -> 输出待专家补全草稿骨架
            ws_draft = base / "ws_draft"
            ws_draft.mkdir()
            (ws_draft / "01_合同摘要.txt").write_text("甲方：星河科技；年度采购对账条款。", encoding="utf-8")
            (ws_draft / "02_台账.csv").write_text("单号,金额\nORD-1,1000\n", encoding="utf-8")
            draft_res = capture_office_snapshot(
                ws_draft,
                query="请核对台账与合同条款差异并输出复核底稿。",
                out_dir=base / "out_draft",
                task_name="SYN_DRAFT",
                redact_terms=["禁止残留实体"],
            )
            self.assertEqual(draft_res["status"], "draft_pending_verifier")
            draft_pack = Path(draft_res["task_pack_dir"])
            self.assertTrue((draft_pack / "task" / "task.md").is_file())
            self.assertTrue((draft_pack / "rubric" / "rubric_spec_template.json").is_file())

            # 2) 使用 build_toy_demo 的多格式材料 + GT + Rubric -> Gate 5 + SHA-256 冻结 + Harbor 独立验算
            toy_root = base / "toy_root"
            self.assertEqual(build_toy_demo.build_demo(toy_root), 0)
            toy_pack = toy_root / "任务包_DEMO_星辰商贸订单对账"
            snap_out = base / "snap_full"
            harbor_out = base / "snap_harbor"
            rc = ef_main([
                "snapshot",
                str(toy_pack / "reference_files"),
                "--query",
                "请独立完成星辰商贸订单对账复核并输出动态公式 Excel 底稿与 Word 意见书。",
                "--out-dir",
                str(snap_out),
                "--task-name",
                "SYN_FULL_SNAP",
                "--redact-terms",
                "绝密原名公司",
                "--ground-truth-dir",
                str(toy_pack / "ground_truth"),
                "--rubric-dir",
                str(toy_pack / "rubric"),
                "--export-harbor",
                str(harbor_out),
            ])
            self.assertEqual(rc, 0)
            manifest = json.loads((snap_out / "snapshot_manifest.json").read_text(encoding="utf-8"))
            self.assertEqual(manifest["status"], "verified_clean")
            self.assertIsNotNone(manifest["freeze_json"])
            proc = subprocess.run(
                [sys.executable, str(harbor_out / "tests" / "verify.py"), "--output-dir", str(harbor_out / "solution" / "ground_truth")],
                stdout=subprocess.PIPE,
                stderr=subprocess.PIPE,
                text=True,
                timeout=60,
            )
            self.assertEqual(proc.returncode, 0, proc.stdout + proc.stderr)

    def test_targeting_rejects_non_deidentified_and_ranks_candidates(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            base = Path(tmp)
            # 1) 未脱敏文件必须被拒绝
            bad_cards = base / "bad_cards.jsonl"
            bad_cards.write_text(json.dumps({"pattern_id": "P1", "deidentified": False}) + "\n", encoding="utf-8")
            with self.assertRaises(ValueError):
                load_targeting_context(bad_cards)

            # 2) 合法脱敏失败卡加权重排：强档靶向优先，弱档不得越级
            cards_path = base / "failure_cards.jsonl"
            cards_path.write_text(
                "\n".join([
                    json.dumps({
                        "pattern_id": "EXCEL_CIRCULAR_RANGE_DEPENDENCY",
                        "category": "formula_engineering",
                        "observed_count": 3,
                        "search_hints": ["税会差异", "调整分录", "核查意见"],
                        "trap_blueprint": "隔离业务分录与税会派生行。",
                        "deidentified": True,
                    }, ensure_ascii=False),
                ]) + "\n",
                encoding="utf-8",
            )
            cand_path = base / "candidates.jsonl"
            cand_path.write_text(
                "\n".join([
                    json.dumps({"id": "A", "grade": "强", "total": 10, "title": "普通行政通知归档"}, ensure_ascii=False),
                    json.dumps({"id": "B", "grade": "强", "total": 8, "title": "税会差异专项核查意见与调整分录明细"}, ensure_ascii=False),
                    json.dumps({"id": "C", "grade": "弱", "total": 3, "title": "税会差异核查意见与调整分录摘录"}, ensure_ascii=False),
                ]) + "\n",
                encoding="utf-8",
            )
            ranked = rank_candidates_by_targeting(cand_path, cards_path)
            self.assertEqual(ranked["matched_candidates"], 2)
            self.assertEqual([x["id"] for x in ranked["ranked_items"]], ["B", "A", "C"])
            self.assertGreater(ranked["ranked_items"][0]["target_score"], 0)

            # 3) 兼容 bucket_report.json 作为 MSynth Targeted #1 输入
            bk_path = base / "bucket_report.json"
            bk_path.write_text(json.dumps({"bucket": "saturated_drop", "verified_metrics": {}}), encoding="utf-8")
            bk_ctx = load_targeting_context(bk_path)
            self.assertEqual(bk_ctx["source_type"], "bucket_report_json")
            self.assertIn("跨表勾稽", bk_ctx["recommended_search_modifiers"])


class TestAuditBugRegressions(unittest.TestCase):
    def test_snapshot_blocks_pdf_redaction_leak_and_unreadable_pdf(self) -> None:
        import zlib
        with tempfile.TemporaryDirectory() as tmp:
            base = Path(tmp)
            ws1 = base / "ws_pdf_zlib"
            ws1.mkdir()
            compressed = zlib.compress("绝密实体甲公司 2026Q1 审计底稿".encode("utf-8"))
            pdf_bytes = b"%PDF-1.4\n1 0 obj\n<< /Filter /FlateDecode >>\nstream\n" + compressed + b"\nendstream\nendobj\n%%EOF"
            (ws1 / "01_audit.pdf").write_bytes(pdf_bytes)
            r1 = capture_office_snapshot(ws1, query="请复核报告", out_dir=base / "out1", redact_terms=["绝密实体甲公司"])
            self.assertEqual(r1["status"], "blocked_precheck")
            self.assertTrue(any(x["term"] == "绝密实体甲公司" for x in r1["precheck"]["redaction_leaks"]))

            ws2 = base / "ws_pdf_bin"
            ws2.mkdir()
            (ws2 / "01_scan.pdf").write_bytes(b"\x00\x01\x02\x03\x04")
            r2 = capture_office_snapshot(ws2, query="请复核扫描件", out_dir=base / "out2", redact_terms=["绝密实体甲公司"])
            self.assertEqual(r2["status"], "blocked_precheck")
            self.assertTrue(any("unreadable" in x["term"] for x in r2["precheck"]["redaction_leaks"]))

    def test_harbor_verify_syncs_profile_min_formulas_and_missing_freeze_blocks_mill(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            base = Path(tmp)
            toy_root = base / "toy_root"
            self.assertEqual(build_toy_demo.build_demo(toy_root), 0)
            toy_pack = toy_root / "任务包_DEMO_星辰商贸订单对账"

            # verify.py 默认公式下限必须严格同步各自 Profile 的 min_gt_formulas（非硬编码 30）
            for pname in ("synthetic_demo", "flagship_finance"):
                hb_dir = base / f"hb_{pname}"
                export_harbor_task(toy_pack, hb_dir, profile_name=pname)
                expected_min = get_profile(pname).gates.min_gt_formulas
                self.assertIn(
                    f"DEFAULT_MIN_FORMULAS = {expected_min}",
                    (hb_dir / "tests" / "verify.py").read_text(encoding="utf-8"),
                )
            self.assertNotEqual(
                get_profile("flagship_finance").gates.min_gt_formulas,
                get_profile("flagship_default").gates.min_gt_formulas,
            )

            # 显式传入不存在的 --freeze 必须阻断 clean
            mill_missing = review_task_pack(
                toy_pack,
                profile_name="flagship_default",
                freeze_json=base / "nonexistent_freeze.json",
            )
            self.assertEqual(mill_missing["decision"], "unrecoverable")
            self.assertTrue(mill_missing["blocking_reasons"])

    def test_dpo_rejects_missing_telemetry_and_failure_cards_hash_task_tag(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            base = Path(tmp)
            t_root = base / "敏感实体公司_T99"
            pdir = t_root / "任务包_敏感实体公司"
            (pdir / "task").mkdir(parents=True)
            (pdir / "reference_files").mkdir(parents=True)
            (pdir / "task" / "task.md").write_text("demo task", encoding="utf-8")
            (t_root / "执行记录").mkdir(parents=True)
            (t_root / "执行记录" / "eval_spec_ghost_体验评测.json").write_text(
                json.dumps({"report_title": "评测", "judgments": [{"id": "R01", "status": "达到", "score": 95}]}),
                encoding="utf-8",
            )
            (t_root / "执行记录" / "eval_spec_low_体验评测.json").write_text(
                json.dumps({"report_title": "评测", "judgments": [{"id": "R01", "status": "达到", "score": 40}]}),
                encoding="utf-8",
            )
            dpo_res = export_dpo_pairs(t_root, base / "dpo.jsonl")
            self.assertEqual(dpo_res["pair_count"], 0)

            cards, hints = extract_failure_cards(t_root)
            blob = json.dumps({"cards": cards, "hints": hints}, ensure_ascii=False)
            self.assertNotIn("敏感实体公司", blob)
            self.assertNotIn("T99", blob)
            self.assertTrue(hints["source_task_tag"].startswith("task_"))


if __name__ == "__main__":
    unittest.main()
