<p align="center">
  <img src="assets/banner.svg" alt="agent-eval-pipeline — Offline RL Verifier & Blind Evaluation Harness for Office-File LLM Agents" width="100%" />
</p>

# agent-eval-pipeline

<p align="center">
  <strong>English</strong> · <a href="README_CN.md">简体中文</a>
</p>

**`agent-eval-pipeline`** is a lightweight Python 3.9+ **offline RL verifier and isolated blind-evaluation harness** for LLM agents that read, audit, and edit office files (`.xlsx`, `.docx`, `.pdf`, `.csv`). It requires only `openpyxl`—no Microsoft Excel, LibreOffice, or heavy SDKs in CI/sandbox environments—and makes every evaluation step auditable: how a benchmark task is validated and frozen, which exact files a model receives, and how every rubric point is verified.

### Why This Exists
- **Catch Excel Cached-Value Reward Hacking**: Evaluating `.xlsx` outputs by reading cached cell values misses broken formulas and hidden circular references. Our offline **OOXML AST formula recalculator** recomputes formulas directly from workbook XML and flags cache mismatches and `#CIRC!` errors.
- **Prevent Benchmark Drift & Leakage**: **Gate 1–4** automated checks and **SHA-256 task-package freezing** verify byte-level integrity of prompts and reference files before every blind run.
- **Enforce Fair Multi-Model Blind Evaluation**: Models run inside isolated out-of-repo workspaces with path-escape guards, neutral prompts, timeout-safe trajectory logging (`rc=124`), and automatic violation/recalc audits.

---

## Start with a Concrete Excel Audit Example

Three expense line items sum to `600`, and the cached total cell also displays `600`. However, offline OOXML AST recalculation detects a hidden self-reference `=SUM(B2:B5)` in `Expenses!B5`. A submission reporting only the cached total scores **40/100**; identifying the circular reference scores **100/100**.

[Task Prompt](examples/circular_audit/pack/task/task.md) · [Simulated Review & Scoring Rubric](examples/circular_audit/) · [Ground Truth](examples/circular_audit/pack/ground_truth/answer.json)

---

## Quick Start

Runs on **Python 3.9+** with zero model API keys required (synthetic demo data).

```bash
python3 -m pip install -r requirements.txt
python3 examples/circular_audit/run.py
```

The demo verifies the SHA-256 task freeze, delivers the prompt and workbook under blind-eval isolation, and prints item-by-item rubric scores for both submissions.

Run the full unit test suite (formula AST engine, circular reference detection, cache forgery, freeze tampering, and path-escape negative tests) and multi-file reconciliation demo:

```bash
python3 -m unittest discover -s tests -v
python3 examples/build_toy_demo.py
```

---

## Architecture

<img src="assets/pipeline.svg" alt="Office-file LLM Agent Evaluation Pipeline Architecture" width="100%" />

See [`docs/methodology.md`](docs/methodology.md) for the full task-construction methodology, Gate 1–4 specification, and fair blind-evaluation protocol.

---

## CLI Reference

| Command | Purpose |
| :--- | :--- |
| `python3 scripts/pack_gate.py validate-task <task_dir>` | Gate 1 & 2 validation (anti-spoiler checks, multi-format readability, 100-pt rubric sum, zero-error GT recalculation) |
| `python3 scripts/pack_gate.py freeze-task <task_dir> --out <freeze.json>` | Generate SHA-256 freeze manifest for `task.md` and `reference_files/` |
| `python3 scripts/pack_gate.py verify-freeze <task_dir> --freeze <freeze.json>` | Byte-level tamper verification against a frozen task manifest |
| `python3 scripts/pack_gate.py recalc-xlsx <file.xlsx> [--json-out <out.json>]` | Offline OOXML AST formula recalculation and cached-value consistency audit |
| `python3 scripts/run_blind_eval.py --task-pack ... --freeze ... --runs-dir ... --models-config models.json` | Verify freeze, launch isolated multi-model function-calling blind runs, and archive full audit artifacts |
| `python3 scripts/pack_gate.py validate-eval <eval_dir> --rubric <rubric.xlsx>` | Gate 3 & 4 post-eval validation of delivery artifacts and scoring consistency |

<details>
<summary>Multi-model blind evaluation setup & archived artifact layout</summary>

### 1. Configure Model Matrix

```bash
export OPENAI_API_KEY="your-api-key"
cp models.example.json models.json
```

Edit `models.json` with your target OpenAI-compatible endpoints and model names.

### 2. Per-Model Run Artifact Layout

```text
<runs-dir>/<run_id>/<label>/
├── input_manifest.json   # SHA-256 verification of delivered input files
├── prompt_used.txt       # Exact neutral prompt snapshot sent to the model
├── 运行事件.jsonl         # Full multi-turn conversation and tool-call trajectory
├── 最终回复.md            # Final model summary response
├── workspace/output/     # All deliverable files produced by the model
├── audit_summary.json    # Path/network violation scan + offline .xlsx AST recalc audit
└── meta.json             # Timestamps, latency, exit code, and token usage
```

</details>

---

## Repository Layout

```text
.
├── assets/                        # SVG banner and pipeline architecture diagram
├── docs/methodology.md            # Task design, Gate 1–4 criteria, and blind-eval discipline (CN)
├── scripts/
│   ├── pack_gate.py               # Gate 1–4 validator, SHA-256 freeze, and offline Excel AST recalculator
│   ├── openai_compat_agent.py     # Isolated OpenAI-compatible multi-turn Function-Calling agent
│   └── run_blind_eval.py          # Multi-model blind evaluation orchestrator
├── examples/
│   ├── circular_audit/            # End-to-end frozen audit & rubric scoring example
│   └── build_toy_demo.py          # Multi-file reconciliation demo
├── tests/
│   ├── test_pack_gate_recalc.py   # Formula & array-broadcasting unit tests
│   └── test_security_and_gates.py # Negative tests: circular refs, forged caches, freeze tampering, path escape
├── models.example.json
├── README.md                      # English documentation
├── README_CN.md                   # Chinese documentation
└── LICENSE
```

---

## Anti-Contamination

This repository contains only the general evaluation framework and synthetic examples—no proprietary business tasks, production ground truths, or private benchmark trajectories. Store production task packs in a separate private repository to prevent benchmark contamination.

---

Released under the [MIT License](LICENSE).
