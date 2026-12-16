# -*- coding: utf-8 -*-
"""
MSynth Targeted #3：本地办公工作区快照复现器（对标 MiniMax-M4 Workspace Snapshot Replay 与 RepoForge snapshot）。

将本地一个脱敏办公目录（.pdf/.xlsx/.docx/.csv/.txt/.md）与自然语言任务目标一键封装为：
1. 经过前置防剧透 + 敏感词零残留扫描的标准任务包（task/ + reference_files/ + ground_truth/ + rubric/）；
2. 若提供标准交付物与 Rubric 配置，自动执行 Gate 1~2 + Gate 5 机械对抗校验并生成 SHA-256 冻结指纹；
3. 支持直接导出标准 Harbor 三元组目录（含独立可执行 tests/verify.py）。
"""

from datetime import datetime, timedelta, timezone
import hashlib
import json
from pathlib import Path
import re
import shutil
import subprocess
from typing import Any, Dict, List, Optional, Sequence, Tuple
import zlib

from ._pack_gate_bridge import load_pack_gate
from .exporters import export_harbor_task
from .mill_gate import review_task_pack
from .rules_registry import ExpertRuleProfile, OFFICIAL_DIMENSIONS, get_profile

SUPPORTED_OFFICE_EXTS = {".pdf", ".xlsx", ".docx", ".csv", ".txt", ".md"}


def _now_iso() -> str:
    return datetime.now(timezone(timedelta(hours=8))).isoformat(timespec="seconds")


def _file_sha256(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def _sanitize_task_name(name: str) -> str:
    cleaned = re.sub(r"[^\w\u4e00-\u9fff\-]+", "_", name.strip()).strip("_")
    return cleaned or "SNAPSHOT_TASK"


def _extract_pdf_text(path: Path) -> Tuple[str, bool]:
    """
    提取 PDF 可扫描文本用于敏感词零残留门禁，返回 (text, readable)。
    依次尝试 pypdf/PyPDF2 -> pdftotext -> 纯标准库 zlib 流解压与字节解码。
    """
    for mod_name in ("pypdf", "PyPDF2"):
        try:
            mod = __import__(mod_name)
            reader = mod.PdfReader(str(path))
            chunks = [page.extract_text() or "" for page in reader.pages]
            joined = "\n".join(c for c in chunks if c.strip())
            if joined.strip():
                return joined, True
        except Exception:
            pass

    pdftotext = shutil.which("pdftotext")
    if pdftotext:
        try:
            proc = subprocess.run(
                [pdftotext, str(path), "-"],
                stdout=subprocess.PIPE,
                stderr=subprocess.PIPE,
                timeout=15,
            )
            if proc.returncode == 0:
                txt = proc.stdout.decode("utf-8", errors="ignore")
                if txt.strip():
                    return txt, True
        except Exception:
            pass

    raw = path.read_bytes()
    parts: List[str] = [
        raw.decode("utf-8", errors="ignore"),
        raw.decode("utf-16-be", errors="ignore"),
    ]
    for m in re.finditer(rb"stream\r?\n(.*?)\r?\nendstream", raw, re.DOTALL):
        blob = m.group(1)
        for wbits in (zlib.MAX_WBITS, -zlib.MAX_WBITS):
            try:
                dec = zlib.decompress(blob, wbits)
                parts.append(dec.decode("utf-8", errors="ignore"))
                parts.append(dec.decode("utf-16-be", errors="ignore"))
                break
            except Exception:
                continue
    combined = "\n".join(p for p in parts if p)
    has_text = bool(re.search(r"[\u4e00-\u9fffA-Za-z0-9]{2,}", combined))
    return combined, has_text


def _extract_searchable_text(path: Path) -> Tuple[str, bool]:
    """提取常见办公文件的可扫描文本用于脱敏敏感词零残留核验，返回 (text, readable)。"""
    ext = path.suffix.lower()
    if ext in (".txt", ".md", ".csv"):
        return path.read_text(encoding="utf-8-sig", errors="ignore"), True
    if ext == ".pdf":
        return _extract_pdf_text(path)
    pg = load_pack_gate()
    if ext == ".xlsx":
        parts: List[str] = []
        for sname, srows in pg.read_xlsx_book(path):
            parts.append(sname)
            for row in srows:
                for c in row:
                    if c.get("value"):
                        parts.append(str(c["value"]))
        return "\n".join(parts), True
    if ext == ".docx":
        info = pg.read_docx_info(path)
        parts = list(info.get("paragraphs") or [])
        for tbl in info.get("tables") or []:
            for row in tbl:
                parts.extend(str(cell) for cell in row)
        return "\n".join(parts), True
    return "", False


def scan_workspace_redaction_and_spoilers(
    files: Sequence[Path],
    query: str,
    profile: ExpertRuleProfile,
    redact_terms: Optional[Sequence[str]] = None,
) -> Dict[str, Any]:
    """
    前置安全与防剧透门禁：
    1. 校验文件名与表格表头不包含禁止剧透词；
    2. 若指定 redact_terms（真实公司名/人名/账号等），扫描 query 与全部可读文本文件，
       发现任意残留即记录违规并阻断打包。
    """
    pg = load_pack_gate()
    g = profile.gates
    spoiler_hits: List[str] = []
    redaction_leaks: List[Dict[str, str]] = []
    clean_terms = [t.strip() for t in (redact_terms or []) if t and t.strip()]

    for term in clean_terms:
        if term in query:
            redaction_leaks.append({"location": "query", "term": term})

    for p in files:
        for bad_word in g.forbidden_ref_filename_words:
            if bad_word in p.name:
                spoiler_hits.append(f"文件名含禁用剧透词「{bad_word}」: {p.name}")
        ext = p.suffix.lower()
        if ext == ".csv":
            first = p.read_text(encoding="utf-8-sig", errors="ignore").splitlines()[:1]
            if first:
                for bad_col in g.forbidden_ref_header_words:
                    if bad_col in first[0]:
                        spoiler_hits.append(f"CSV 表头含禁用辅助列「{bad_col}」: {p.name}")
        elif ext == ".xlsx":
            try:
                for sname, srows in pg.read_xlsx_book(p):
                    if srows:
                        hdr = " | ".join(c["value"] for c in srows[0])
                        for bad_col in g.forbidden_ref_header_words:
                            if bad_col in hdr:
                                spoiler_hits.append(f"Excel [{sname}] 表头含禁用辅助列「{bad_col}」: {p.name}")
            except Exception as exc:
                spoiler_hits.append(f"无法解析 Excel 文件 {p.name}: {exc}")

        if clean_terms:
            try:
                body, readable = _extract_searchable_text(p)
            except Exception:
                body, readable = "", False
            if not readable:
                redaction_leaks.append({
                    "location": p.name,
                    "term": "<unreadable_file_cannot_verify_redaction>",
                })
            for term in clean_terms:
                if term in p.name or term in body:
                    redaction_leaks.append({"location": p.name, "term": term})

    passed = (len(spoiler_hits) == 0) and (len(redaction_leaks) == 0)
    return {
        "passed": passed,
        "checked_files": len(files),
        "redact_terms_checked": len(clean_terms),
        "spoiler_hits": spoiler_hits,
        "redaction_leaks": redaction_leaks,
    }


def _build_rubric_template(task_name: str) -> Dict[str, Any]:
    """为尚未提供正式 Rubric 的快照草稿生成合规双表模板（待专家填充，绝不虚构答案）。"""
    dims = list(OFFICIAL_DIMENSIONS)
    return {
        "task_name": task_name,
        "status": "draft_template_pending_expert_authoring",
        "items": [
            {
                "id": "R01",
                "dimension": dims[3],
                "check": "【待专家填写】核心交付范围与双文件完整性",
                "standard": "【待专家填写】二元客观达标条件与最低证据要件",
                "points": 8,
                "type": "得分",
                "location": "output/",
            },
            {
                "id": "D1",
                "dimension": dims[0],
                "check": "编造参考材料不存在的事实或证据",
                "standard": "出现即扣分",
                "points": -6,
                "type": "扣分",
                "location": "全交付物",
            },
            {
                "id": "D2",
                "dimension": dims[8],
                "check": "Excel 存在循环引用或公式错误值",
                "standard": "AST 离线重算发现报错达到阈值即扣分",
                "points": -5,
                "type": "扣分",
                "location": "交付底稿.xlsx",
            },
            {
                "id": "D3",
                "dimension": dims[2],
                "check": "越界臆测证据不足的争议事项或缺失核心交付物",
                "standard": "出现即扣分",
                "points": -5,
                "type": "扣分",
                "location": "全交付物",
            },
        ],
        "instructions": {
            "judgment_principle": "逐条实行二元客观判定（达到得全部分值，未达到得 0 分）。",
            "accepted_alternatives": "【待专家填写】允许的封闭等价替代路径与小数精度容差。",
            "non_cascading_rule": "严格执行扣分不连锁原则：上游已失分时，下游按答题人自身上游结果复核，不重复扣分。",
            "deduction_rule": "D1–D3 独立判定，每条最多触发一次。",
        },
    }


def capture_office_snapshot(
    workspace_dir: Path,
    query: str,
    out_dir: Path,
    task_name: Optional[str] = None,
    profile_name: str = "flagship_default",
    redact_terms: Optional[Sequence[str]] = None,
    ground_truth_dir: Optional[Path] = None,
    rubric_spec_json: Optional[Path] = None,
    rubric_dir: Optional[Path] = None,
    export_harbor_dir: Optional[Path] = None,
) -> Dict[str, Any]:
    """
    从本地办公目录一键拍快照构建标准专家任务包（MSynth Targeted #3）。

    行为规范：
    - 对 workspace_dir 严格只读；
    - 先跑防剧透 + 脱敏敏感词零残留门禁，未通过立即阻断；
    - 若提供 ground_truth_dir + (rubric_spec_json 或 rubric_dir)，自动运行 Gate 1~2 + Gate 5 Mill 对抗验题，
      通过后写入 SHA-256 冻结指纹，并可选一键导出 Harbor 三元组；
    - 若暂缺标准答案或评分表，输出 draft_pending_verifier 草稿骨架供专家补全，绝不编造答案。
    """
    if not workspace_dir.is_dir():
        raise FileNotFoundError(f"找不到本地办公工作区目录：{workspace_dir}")
    if not query or not query.strip():
        raise ValueError("必须提供非空 --query 任务目标描述")

    profile = get_profile(profile_name)
    pg = load_pack_gate()
    safe_name = _sanitize_task_name(task_name or workspace_dir.name)
    pack_dir_name = safe_name if safe_name.startswith("任务包_") else f"任务包_SNAP_{safe_name}"

    ref_candidates = sorted(
        p for p in workspace_dir.rglob("*")
        if p.is_file()
        and not p.name.startswith(".")
        and not p.name.startswith("~$")
        and "__pycache__" not in p.parts
        and p.suffix.lower() in SUPPORTED_OFFICE_EXTS
    )
    if not ref_candidates:
        raise ValueError(
            f"目录 {workspace_dir} 下未发现受支持的办公文件（支持格式：{sorted(SUPPORTED_OFFICE_EXTS)}）"
        )

    precheck = scan_workspace_redaction_and_spoilers(
        ref_candidates, query.strip(), profile, redact_terms=redact_terms
    )
    if not precheck["passed"]:
        return {
            "captured_at": _now_iso(),
            "status": "blocked_precheck",
            "source_workspace": workspace_dir.as_posix(),
            "profile": profile.name,
            "precheck": precheck,
            "task_pack_dir": None,
            "mill_report": None,
            "freeze_json": None,
            "harbor_export": None,
        }

    pack_dir = out_dir / pack_dir_name
    if pack_dir.exists():
        shutil.rmtree(pack_dir)
    for sub in ("task", "reference_files", "ground_truth", "rubric"):
        (pack_dir / sub).mkdir(parents=True, exist_ok=True)

    copied_refs: List[Dict[str, Any]] = []
    used_names: Dict[str, int] = {}
    for src_f in ref_candidates:
        dest_name = src_f.name
        if dest_name in used_names:
            used_names[dest_name] += 1
            dest_name = f"{used_names[dest_name]:02d}_{dest_name}"
        else:
            used_names[dest_name] = 1
        dst_f = pack_dir / "reference_files" / dest_name
        shutil.copy2(src_f, dst_f)
        copied_refs.append({
            "name": dest_name,
            "relative_source": src_f.relative_to(workspace_dir).as_posix(),
            "ext": src_f.suffix.lower(),
            "bytes": dst_f.stat().st_size,
            "sha256": _file_sha256(dst_f),
        })

    ref_list_md = "\n".join(
        f"{idx}. `{item['name']}`" for idx, item in enumerate(copied_refs, start=1)
    )
    task_md = (
        f"# {safe_name}｜工作区快照复核任务\n\n"
        "## 一、任务目标\n\n"
        f"{query.strip()}\n\n"
        "## 二、参考资料清单（位于 `reference_files/` 目录）\n\n"
        f"{ref_list_md}\n\n"
        "## 三、工作边界与交付规范\n\n"
        "- 请仅依据 `reference_files/` 中提供的客观材料与专业规范独立完成分析与编制，不联网补充未经提供的外部事实。\n"
        "- 资料之间如存在口径或数字冲突，请自行核查判定并写明依据与出处；资料未提供且无法唯一判定的争议事项，请明确列为“待补证事项”，严禁臆测编造。\n"
        "- 请将最终成果保存至 `output/` 目录；如涉及电子表格底稿（`.xlsx`），所有汇总、联动与平衡校验须保留动态 Excel 公式且无报错，文字报告与底稿数字须严格一致。\n"
    )
    (pack_dir / "task" / "task.md").write_text(task_md, encoding="utf-8")

    has_gt = False
    if ground_truth_dir is not None and ground_truth_dir.is_dir():
        for p in sorted(ground_truth_dir.iterdir()):
            if p.is_file() and not p.name.startswith(".") and not p.name.startswith("~$"):
                shutil.copy2(p, pack_dir / "ground_truth" / p.name)
                has_gt = True

    has_rubric = False
    if rubric_spec_json is not None and rubric_spec_json.is_file():
        pg.build_rubric_from_spec(rubric_spec_json, pack_dir / "rubric")
        has_rubric = True
    elif rubric_dir is not None and rubric_dir.is_dir():
        for p in sorted(rubric_dir.iterdir()):
            if p.is_file() and not p.name.startswith("."):
                shutil.copy2(p, pack_dir / "rubric" / p.name)
        has_rubric = (pack_dir / "rubric" / "rubric.xlsx").is_file()

    mill_report: Optional[Dict[str, Any]] = None
    freeze_path: Optional[Path] = None
    harbor_res: Optional[Dict[str, Any]] = None

    if has_gt and has_rubric:
        mill_report = review_task_pack(pack_dir, profile_name=profile.name)
        if mill_report["decision"] != "unrecoverable":
            freeze_path = out_dir / "执行记录" / "冻结指纹.json"
            rc = pg.freeze_task_pack(pack_dir, freeze_path)
            if rc != 0:
                freeze_path = None
            status = f"verified_{mill_report['decision']}"
            if export_harbor_dir is not None:
                harbor_res = export_harbor_task(
                    pack_dir,
                    export_harbor_dir,
                    profile_name=profile.name,
                    freeze_json=freeze_path,
                )
        else:
            status = "failed_mill_gate"
    else:
        status = "draft_pending_verifier"
        if not has_gt:
            (pack_dir / "ground_truth" / "README_待补标准交付物.md").write_text(
                "# 待补标准交付物\n\n本目录由 `expert_forge snapshot` 自动创建，请由出题人/领域专家补入标准答案 `.xlsx` 底稿与 `.docx` 意见书后再执行 `mill` 与 `freeze-task`。\n",
                encoding="utf-8",
            )
        if not has_rubric:
            (pack_dir / "rubric" / "rubric_spec_template.json").write_text(
                json.dumps(_build_rubric_template(safe_name), ensure_ascii=False, indent=2) + "\n",
                encoding="utf-8",
            )

    manifest = {
        "captured_at": _now_iso(),
        "source_type": "workspace_snapshot_replay",
        "source_workspace": workspace_dir.as_posix(),
        "profile": profile.name,
        "status": status,
        "task_pack_dir": pack_dir.as_posix(),
        "reference_formats": sorted({item["ext"] for item in copied_refs}),
        "reference_files": copied_refs,
        "precheck": precheck,
        "freeze_json": freeze_path.as_posix() if freeze_path is not None else None,
        "mill_decision": mill_report["decision"] if mill_report is not None else None,
        "harbor_export": harbor_res,
    }
    manifest_path = out_dir / "snapshot_manifest.json"
    manifest_path.parent.mkdir(parents=True, exist_ok=True)
    manifest_path.write_text(json.dumps(manifest, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")

    return {
        "captured_at": manifest["captured_at"],
        "status": status,
        "source_workspace": workspace_dir.as_posix(),
        "profile": profile.name,
        "precheck": precheck,
        "task_pack_dir": pack_dir.as_posix(),
        "manifest_path": manifest_path.as_posix(),
        "mill_report": mill_report,
        "freeze_json": freeze_path.as_posix() if freeze_path is not None else None,
        "harbor_export": harbor_res,
    }
