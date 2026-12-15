<div align="center">

<img src="assets/banner.svg" alt="agent-eval-pipeline banner" width="100%" />

# agent-eval-pipeline

**Turn complex office & finance document tasks into SHA-256 frozen benchmarks, Gate 1–5 adversarial checks, and Harbor / DPO training data — verifiable offline with zero API keys.**

[![CI](https://github.com/zizhengpeng-code/agent-eval-pipeline/actions/workflows/ci.yml/badge.svg)](https://github.com/zizhengpeng-code/agent-eval-pipeline/actions/workflows/ci.yml)
[![Python 3.9+](https://img.shields.io/badge/python-3.9+-3776AB?logo=python&logoColor=white)](https://www.python.org/)
[![Offline Excel AST](https://img.shields.io/badge/verifier-offline%20Excel%20AST-0ea5e9)](scripts/pack_gate.py)
[![Gate 1-5 Mill](https://img.shields.io/badge/mill-Gate%201--5%20adversarial-8b5cf6)](expert_forge/mill_gate.py)
[![Companion to RepoForge](https://img.shields.io/badge/companion-RepoForge-10b981)](https://github.com/zizhengpeng-code/RepoForge)
[![License: MIT](https://img.shields.io/badge/license-MIT-green.svg)](LICENSE)

[简体中文](README_CN.md) · **English** · [Methodology (ZH)](docs/methodology.md) · [Circular Audit Demo](examples/circular_audit/) · [Sister Repo: RepoForge](https://github.com/zizhengpeng-code/RepoForge)

</div>

---

<p align="center">
  <img src="assets/pipeline.svg" alt="agent-eval-pipeline architecture" width="100%" />
</p>

## Why `agent-eval-pipeline`?

Evaluating and training real-world office / finance agents (`.xlsx` / `.docx` / `.pdf` / `.csv`) hits three walls that code-only harnesses do not solve:

1. **Cached spreadsheet values lie.** A workbook can display completely accurate cached numbers while hiding `#CIRC!` circular references, broken cross-sheet ranges, or hardcoded static values — and CI sandboxes rarely ship Excel or LibreOffice.
2. **Static rubric reviews let reward hacking through.** Without executable adversarial checks, rubrics fail to reject broken high-scoring submissions (FP) or mistakenly penalize valid alternative layouts (FN).
3. **Evaluation logs rarely close the RL data loop.** Blind evaluation artifacts stay siloed instead of flowing into automated task bucketing, de-identified failure cards, Harbor triplets, and clean DPO preference pairs.

---

## Dual-Track Companion to RepoForge (MiniMax-M4 §6 Paradigm)

Together with [**RepoForge**](https://github.com/zizhengpeng-code/RepoForge), the two repositories cover both major agentic RL tracks under the shared **Harbor `(Query, World, Verifier)` + Targeted Failure Feedback + Mill Verification** architecture (*MiniMax-M4*, `arXiv:2612.11484` Section 6):

| Layer | Coding Track: [**RepoForge**](https://github.com/zizhengpeng-code/RepoForge) | Cowork / Finance Track: **`agent-eval-pipeline`** |
| :--- | :--- | :--- |
| **Domain** | Deterministic Python repositories & bugfix PRs | Non-deterministic multi-format office & finance deliverables |
| **World** | Air-gapped Docker code containers | Out-of-repo isolated document sandbox (`.pdf`/`.xlsx`/`.docx`/`.csv`/`.txt`) |
| **Verifier** | Unit test suites (`BranchCov-Reset` + offline oracle) | **Hybrid**: Offline Excel AST recalculation + atomic binary 100-pt Rubric |
| **Mill Gate** | `Author → Solver → Reviewer` + oracle co-evolution | **Gate 1–5 Adversarial Mill** (`golden / nop / traps / alternatives`) + human-in-the-loop `disputed` routing |
| **Exports** | Harbor tasks + `dpo_pairs.jsonl` + `failure_cards` | **Drop-in isomorphic**: Harbor triplet (with standalone `tests/verify.py`) + `dpo_pairs.jsonl` + `failure_cards.jsonl` |

---

## 30-Second Quickstart (Zero API Keys)

Requires only Python 3.9+ and `openpyxl`:

```bash
git clone https://github.com/zizhengpeng-code/agent-eval-pipeline.git
cd agent-eval-pipeline
python3 -m pip install -r requirements.txt

# 1. Single-workbook self-reference audit demo (cached 600 vs hidden =SUM(B2:B5) #CIRC!)
python3 examples/circular_audit/run.py

# 2. Full synthetic end-to-end demo: Gate 1–5 Mill -> Telemetry -> Failure Cards -> Bucketing -> Harbor & DPO
python3 examples/run_expert_forge_demo.py

# 3. Verify all 4 declarative rule profiles (12 invariants each) & run all 15 tests
python3 -m expert_forge verify-rules
python3 -m unittest discover -s tests -v
```

---

## Live Synthetic Output Highlights

* **Gate 5 Adversarial Mill** (`examples/run_expert_forge_demo.py`):
  * `golden_recalc`: `formulas=42, errors=0, cached_mismatch=0` -> **PASS**
  * `nop_passthrough_rejected`: empty output & raw reference spreadsheet -> **REJECTED**
  * `traps` (`trap_cache_spoof`, `trap_circ_ref`, `trap_static_hardcode`): **3/3 CAUGHT**
  * `alternative_equiv_layout_and_formula`: sheet reorder + equivalent formula -> **1/1 PASS (0 numeric diffs)**
* **Anti-Reward-Hacking DPO Filter**: automatically drops a high-scoring (`89/100`) submission containing 11 `#CIRC!` circular formula errors from the `chosen` pool, exporting only verified 0-error chosen trajectories against defective rejected runs.
* **Standalone Harbor Verifier**: exported `harbor_task/tests/verify.py` bundles an offline Excel AST engine and executes cleanly anywhere (`ground_truth` -> `rc=0, reward=1.0`; `#CIRC!` submission -> `rc=1, reward=0.75`).

---

## Anti-Contamination

This public repository contains only the generic evaluation/verification harness and 100% synthetic examples. No proprietary business datasets, private ground truths, or real model logs are included.

Released under the [MIT License](LICENSE).
