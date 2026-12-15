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
from expert_forge.mill_gate import review_task_pack  # noqa: E402
from expert_forge.rules_registry import get_profile, verify_all_profiles  # noqa: E402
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


if __name__ == "__main__":
    unittest.main()
