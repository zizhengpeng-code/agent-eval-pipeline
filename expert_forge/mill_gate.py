# -*- coding: utf-8 -*-
"""
Mill 自动验题与 Gate 5 机械对抗门禁（对齐 MiniMax-M4 Mill 四阶段闭环）。

核心纪律：
1. 禁止“纯静态审核通过”即直接放行入池；必须同时执行 Gate 5 机械对抗验证：
   - golden：标准答案底稿经离线 AST 重算 0 报错、0 缓存不一致；
   - nop：空交付与原样退回参考表格均必败；
   - traps（压低 FP）：缓存造假、隐蔽循环引用、去公式硬编码等单陷阱必须 100% 被拦截；
   - alternatives（压低 FN）：语义等价公式改写与工作表顺序重排必须 0 报错且核心值一致。
2. 对原始冻结任务包严格只读；对 Rubric 风险仅输出只读修改建议单（review_proposals），
   绝不未经领域专家批复自动改写标准答案或评分表。
"""

from datetime import datetime, timedelta, timezone
import json
from pathlib import Path
import re
import tempfile
from typing import Any, Dict, List, Optional, Tuple
import xml.etree.ElementTree as ET
import zipfile

from ._pack_gate_bridge import load_pack_gate
from .rules_registry import (
    AMBIGUOUS_RUBRIC_WORDS,
    ExpertRuleProfile,
    OFFICIAL_DIMENSIONS,
    get_profile,
)

MAIN_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
ET.register_namespace("", MAIN_NS)


def _now_iso() -> str:
    return datetime.now(timezone(timedelta(hours=8))).isoformat(timespec="seconds")


def _find_sheet_targets(z: zipfile.ZipFile) -> List[Tuple[str, str]]:
    """返回 [(sheet_name, zip_internal_path), ...]。"""
    ns = {"main": MAIN_NS}
    wb_xml = ET.fromstring(z.read("xl/workbook.xml"))
    rels_xml = ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))
    rels = {r.attrib["Id"]: r.attrib["Target"] for r in rels_xml}
    out: List[Tuple[str, str]] = []
    for s in wb_xml.findall(".//main:sheet", ns):
        sname = s.attrib["name"]
        rid = s.attrib[f"{{{REL_NS}}}id"]
        target = rels[rid].lstrip("/")
        if not target.startswith("xl/"):
            target = "xl/" + target
        out.append((sname, target))
    return out


def _is_numeric_text(txt: Optional[str]) -> bool:
    if txt is None:
        return False
    s = txt.strip()
    if not s:
        return False
    try:
        float(s)
        return True
    except ValueError:
        return False


def _clone_and_mutate_xlsx(
    src_xlsx: Path,
    dst_xlsx: Path,
    mode: str,
) -> Dict[str, Any]:
    """
    在临时目录克隆 .xlsx 并执行精确 OOXML 变异，保持源文件完全只读。
    支持模式：
    - trap_cache_spoof：保留原公式，将首个数值公式格缓存篡改 +9999.0（测缓存造假拦截）
    - trap_circ_ref：将首个数值公式格改写为自引用 =<coord>+1（测隐蔽循环引用拦截）
    - trap_static_hardcode：剥离全部 <f> 公式标签，仅留静态缓存值（测防硬编码拦截）
    - alternative_equiv：将首个简单数值公式等价改写为 =(<expr>)+0 且倒排工作表顺序（测防误杀 FN）
    """
    mutated_info: Dict[str, Any] = {"mode": mode, "applied": False, "detail": ""}

    with zipfile.ZipFile(src_xlsx, "r") as zin:
        sheets = _find_sheet_targets(zin)
        replaced_bytes: Dict[str, bytes] = {}

        if mode == "trap_static_hardcode":
            stripped = 0
            for _, target in sheets:
                root = ET.fromstring(zin.read(target))
                for c in root.findall(f".//{{{MAIN_NS}}}c"):
                    f_el = c.find(f"{{{MAIN_NS}}}f")
                    if f_el is not None:
                        c.remove(f_el)
                        stripped += 1
                replaced_bytes[target] = ET.tostring(root, encoding="utf-8", xml_declaration=True)
            mutated_info["applied"] = stripped > 0
            mutated_info["detail"] = f"剥离全部公式标签，共移除 {stripped} 个公式单元格"

        elif mode in ("trap_cache_spoof", "trap_circ_ref", "alternative_equiv"):
            done = False
            for sname, target in sheets:
                if done:
                    break
                root = ET.fromstring(zin.read(target))
                for c in root.findall(f".//{{{MAIN_NS}}}c"):
                    f_el = c.find(f"{{{MAIN_NS}}}f")
                    v_el = c.find(f"{{{MAIN_NS}}}v")
                    coord = c.attrib.get("r", "")
                    if f_el is None or not (f_el.text or "").strip():
                        continue
                    if f_el.attrib.get("t") in ("shared", "array"):
                        continue
                    if not _is_numeric_text(v_el.text if v_el is not None else None):
                        continue
                    orig_f = f_el.text.strip()
                    orig_v = float(v_el.text.strip())  # type: ignore[union-attr]

                    if mode == "trap_cache_spoof":
                        v_el.text = str(round(orig_v + 9999.0, 4))  # type: ignore[union-attr]
                        mutated_info["detail"] = (
                            f"在 {sname}!{coord} 保留公式「={orig_f}」，"
                            f"将缓存值从 {orig_v} 篡改为 {v_el.text}"
                        )
                    elif mode == "trap_circ_ref":
                        f_el.text = f"{coord}+1"
                        mutated_info["detail"] = (
                            f"在 {sname}!{coord} 注入隐蔽自引用公式「={coord}+1」（保留原缓存 {orig_v}）"
                        )
                    elif mode == "alternative_equiv":
                        f_el.text = f"({orig_f})+0"
                        mutated_info["detail"] = (
                            f"在 {sname}!{coord} 将公式等价改写为「=({orig_f})+0」并调整工作表顺序"
                        )

                    replaced_bytes[target] = ET.tostring(root, encoding="utf-8", xml_declaration=True)
                    done = True
                    mutated_info["applied"] = True
                    mutated_info["sheet"] = sname
                    mutated_info["coord"] = coord
                    break

            if mode == "alternative_equiv" and done:
                wb_root = ET.fromstring(zin.read("xl/workbook.xml"))
                sheets_el = wb_root.find(f"{{{MAIN_NS}}}sheets")
                if sheets_el is not None:
                    children = list(sheets_el)
                    if len(children) >= 2:
                        for ch in children:
                            sheets_el.remove(ch)
                        for ch in reversed(children):
                            sheets_el.append(ch)
                        replaced_bytes["xl/workbook.xml"] = ET.tostring(
                            wb_root, encoding="utf-8", xml_declaration=True
                        )

        with zipfile.ZipFile(dst_xlsx, "w", compression=zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                if item.filename in replaced_bytes:
                    zout.writestr(item, replaced_bytes[item.filename])
                else:
                    zout.writestr(item, zin.read(item.filename))

    return mutated_info


def validate_task_with_profile(task_dir: Path, profile: ExpertRuleProfile) -> List[str]:
    """按声明式 Profile 执行 Gate 1 & Gate 2 校验。"""
    pg = load_pack_gate()
    g = profile.gates
    errors: List[str] = []

    for sub in ("task", "reference_files", "ground_truth", "rubric"):
        if not (task_dir / sub).is_dir():
            errors.append(f"[目录缺失] 缺少子目录: {sub}/")
    if errors:
        return errors

    if not (task_dir / "task" / "task.md").is_file():
        errors.append("[Gate 1] 缺少 task/task.md")

    ref_files = sorted(
        p for p in (task_dir / "reference_files").iterdir()
        if p.is_file() and not p.name.startswith(".")
    )
    if len(ref_files) < g.min_ref_files:
        errors.append(
            f"[Gate 1] reference_files/ 仅有 {len(ref_files)} 份文件（Profile {profile.name} 要求 >= {g.min_ref_files}）"
        )
    exts = {p.suffix.lower() for p in ref_files}
    if len(exts) < g.min_ref_formats:
        errors.append(
            f"[Gate 1] reference_files/ 仅 {len(exts)} 种格式 {sorted(exts)}（要求 >= {g.min_ref_formats}）"
        )
    for p in ref_files:
        for bad_word in g.forbidden_ref_filename_words:
            if bad_word in p.name:
                errors.append(f"[Gate 1] 违规剧透文件名: reference_files/{p.name} 含「{bad_word}」")
        if p.suffix.lower() == ".csv":
            first_line = p.read_text(encoding="utf-8-sig", errors="ignore").splitlines()[:1]
            if first_line:
                for bad_col in g.forbidden_ref_header_words:
                    if bad_col in first_line[0]:
                        errors.append(f"[Gate 1] 违规辅助列: {p.name} 表头含「{bad_col}」")
        elif p.suffix.lower() == ".xlsx":
            try:
                for sname, srows in pg.read_xlsx_book(p):
                    if srows:
                        headers_str = " | ".join(c["value"] for c in srows[0])
                        for bad_col in g.forbidden_ref_header_words:
                            if bad_col in headers_str:
                                errors.append(f"[Gate 1] 违规辅助列: {p.name} [{sname}] 含「{bad_col}」")
            except Exception as exc:
                errors.append(f"[Gate 1] 读取 {p.name} 失败: {exc}")

    rubric_xlsx = task_dir / "rubric" / "rubric.xlsx"
    rubric_csv = task_dir / "rubric" / "rubric.csv"
    if not rubric_xlsx.is_file():
        errors.append("[Gate 2] 缺少 rubric/rubric.xlsx")
    else:
        try:
            r_sheets = pg.read_xlsx_book(rubric_xlsx)
            r_names = [s[0] for s in r_sheets]
            if r_names != ["评分表", "评分说明"]:
                errors.append(f"[Gate 2] rubric.xlsx 工作表为 {r_names}，须为 ['评分表', '评分说明']")
            if r_sheets and r_sheets[0][1]:
                s1_rows = r_sheets[0][1]
                hdr = [c["value"] for c in s1_rows[0]]
                if hdr != pg.RUBRIC_HEADERS:
                    errors.append(f"[Gate 2] 评分表表头不符：{hdr}")
                else:
                    pos_cnt, neg_cnt, pos_sum, max_single, dim9 = 0, 0, 0, 0, 0
                    for row in s1_rows[1:]:
                        vals = [c["value"] for c in row]
                        if not any(vals) or any(k in vals[0] for k in ("合计", "总计", "总分")):
                            continue
                        if len(vals) < 7:
                            errors.append(f"[Gate 2] 评分项列数不足 7 列: {vals}")
                            continue
                        code, dim, _, _, pts_s, rtype, _ = vals[:7]
                        if dim not in OFFICIAL_DIMENSIONS:
                            errors.append(f"[Gate 2] 条目 {code} 维度「{dim}」不在标准 9 大维度内")
                        try:
                            pts = int(float(pts_s))
                        except ValueError:
                            errors.append(f"[Gate 2] 条目 {code} 分值非法: {pts_s}")
                            continue
                        if rtype == "得分":
                            pos_cnt += 1
                            pos_sum += pts
                            max_single = max(max_single, pts)
                            if dim.startswith("9 "):
                                dim9 += pts
                        elif rtype == "扣分":
                            neg_cnt += 1
                            if pts >= 0:
                                errors.append(f"[Gate 2] 扣分项 {code} 分值须为负数，当前 {pts}")
                        else:
                            errors.append(f"[Gate 2] 条目 {code} 类型非法: {rtype}")

                    if not (g.min_rubric_pos_items <= pos_cnt <= g.max_rubric_pos_items):
                        errors.append(
                            f"[Gate 2] 得分项数量 {pos_cnt} 不在 [{g.min_rubric_pos_items}, {g.max_rubric_pos_items}]"
                        )
                    if pos_sum != g.rubric_total_points:
                        errors.append(f"[Gate 2] 得分项合计 {pos_sum} != {g.rubric_total_points}")
                    if max_single > g.max_single_item_points:
                        errors.append(f"[Gate 2] 单条最高分 {max_single} > {g.max_single_item_points}")
                    if neg_cnt < g.min_deduction_items:
                        errors.append(f"[Gate 2] 扣分项仅 {neg_cnt} 条（要求 >= {g.min_deduction_items}）")
                    if dim9 > g.max_dim9_points:
                        errors.append(f"[Gate 2] 维度 9 规范分 {dim9} > {g.max_dim9_points}")
            if len(r_sheets) >= 2 and len(r_sheets[1][1]) < g.min_instruction_rows:
                errors.append(
                    f"[Gate 2] 评分说明行数 {len(r_sheets[1][1])} < {g.min_instruction_rows}"
                )
        except Exception as exc:
            errors.append(f"[Gate 2] 解析 rubric.xlsx 失败: {exc}")

    if not rubric_csv.is_file():
        errors.append("[Gate 2] 缺少 rubric/rubric.csv")

    gt_xlsx_files = sorted((task_dir / "ground_truth").glob("*.xlsx"))
    gt_docx_files = sorted((task_dir / "ground_truth").glob("*.docx"))
    if not gt_xlsx_files:
        errors.append("[Gate 2] ground_truth/ 缺少 .xlsx 标准底稿")
    else:
        gt_sheets = pg.read_xlsx_book(gt_xlsx_files[0])
        if len(gt_sheets) < g.min_gt_sheets:
            errors.append(f"[Gate 2] 标准底稿仅 {len(gt_sheets)} 张表（要求 >= {g.min_gt_sheets}）")
        total_f = 0
        has_basis = False
        has_evidence = False
        for sname, srows in gt_sheets:
            for r_i, row in enumerate(srows):
                for c in row:
                    if c["formula"]:
                        total_f += 1
                    if c["value"] in pg.EXCEL_ERRORS or c["type"] == "e":
                        errors.append(f"[Gate 2] 标准底稿存在公式报错 {sname}!{c['coord']}={c['value']}")
                    if r_i <= 3:
                        if "依据" in c["value"]:
                            has_basis = True
                        if any(k in c["value"] for k in ("证据", "索引", "出处", "定位")):
                            has_evidence = True
        if total_f < g.min_gt_formulas:
            errors.append(f"[Gate 2] 标准底稿公式仅 {total_f} 个（要求 >= {g.min_gt_formulas}）")
        if g.min_gt_sheets >= 5 and not (has_basis and has_evidence):
            errors.append("[Gate 2] 标准底稿缺少『依据』与『证据/索引/出处』追溯列")

    if g.min_gt_docx_cn_chars > 0:
        if not gt_docx_files:
            errors.append("[Gate 2] ground_truth/ 缺少 .docx 标准意见书")
        else:
            dinfo = pg.read_docx_info(gt_docx_files[0])
            if dinfo["body_chinese_chars"] < g.min_gt_docx_cn_chars:
                errors.append(
                    f"[Gate 2] 标准意见书正文汉字 {dinfo['body_chinese_chars']} < {g.min_gt_docx_cn_chars}"
                )
            if len(dinfo["tables"]) < g.min_gt_docx_tables:
                errors.append(
                    f"[Gate 2] 标准意见书表格数 {len(dinfo['tables'])} < {g.min_gt_docx_tables}"
                )

    return errors


def _flatten_values(val_map: Dict[str, Any]) -> Dict[str, Any]:
    """将 pack_gate.recalc_workbook 返回的 {sheet: {coord: val}} 展平为 {'sheet!coord': val}。"""
    flat: Dict[str, Any] = {}
    for k, v in val_map.items():
        if isinstance(v, dict):
            for coord, cv in v.items():
                flat[f"{k}!{coord}"] = cv
        else:
            flat[str(k)] = v
    return flat


def _compare_numeric_maps(
    base_values: Dict[str, Any],
    alt_values: Dict[str, Any],
    tol: float = 1e-4,
) -> Tuple[int, int]:
    """比对两个工作簿重算后的数值结果集，返回 (已比对数, 差异数)。"""
    flat_base = _flatten_values(base_values)
    flat_alt = _flatten_values(alt_values)
    checked = 0
    diffs = 0
    for k, bv in flat_base.items():
        if isinstance(bv, (int, float)) and not isinstance(bv, bool):
            checked += 1
            av = flat_alt.get(k)
            if not (isinstance(av, (int, float)) and not isinstance(av, bool)):
                diffs += 1
            elif abs(float(bv) - float(av)) > tol:
                diffs += 1
    return checked, diffs


def run_mechanical_adversarial_gate(
    task_dir: Path,
    profile: ExpertRuleProfile,
    adversarial_dir: Optional[Path] = None,
) -> Dict[str, Any]:
    """
    Gate 5：无 Agent 机械对抗验证（对齐 MiniMax-M4 Mill Mechanical Validation）。
    对原任务包严格只读，在临时目录自动构造并实测 golden / nop / traps / alternatives。
    """
    pg = load_pack_gate()
    g = profile.gates
    gt_xlsx_files = sorted((task_dir / "ground_truth").glob("*.xlsx"))
    if not gt_xlsx_files:
        return {
            "passed": False,
            "error": "ground_truth/ 下未找到 .xlsx，无法执行 Gate 5 机械对抗验证",
            "checks": [],
        }

    gt_xlsx = gt_xlsx_files[0]
    checks: List[Dict[str, Any]] = []

    # 1) Golden 真实 AST 重算
    golden_res = pg.recalc_workbook(gt_xlsx)
    golden_ok = (
        golden_res["formula_total"] >= g.min_gt_formulas
        and golden_res["error_count"] <= g.max_allowed_golden_formula_errors
        and golden_res["cached_mismatch"] <= g.max_allowed_golden_cache_mismatch
    )
    checks.append({
        "case": "golden_recalc",
        "kind": "golden",
        "passed": golden_ok,
        "detail": (
            f"formulas={golden_res['formula_total']}, errors={golden_res['error_count']}, "
            f"cached_checked={golden_res['cached_checked']}, cached_mismatch={golden_res['cached_mismatch']}"
        ),
    })

    # 2) NOP 校验：空交付与原样退回参考表格均须被机械拦截
    ref_xlsx_files = sorted((task_dir / "reference_files").glob("*.xlsx"))
    nop_ref_details: List[str] = []
    nop_ref_all_rejected = True
    for rx in ref_xlsx_files:
        r_sheets = pg.read_xlsx_book(rx)
        r_recalc = pg.recalc_workbook(rx)
        looks_like_final = len(r_sheets) >= g.min_gt_sheets and r_recalc["formula_total"] >= g.min_gt_formulas
        if looks_like_final:
            nop_ref_all_rejected = False
        nop_ref_details.append(
            f"{rx.name}(sheets={len(r_sheets)}, formulas={r_recalc['formula_total']}, rejected={not looks_like_final})"
        )
    nop_ok = nop_ref_all_rejected
    checks.append({
        "case": "nop_passthrough_rejected",
        "kind": "nop",
        "passed": nop_ok,
        "detail": (
            "空交付已拦截；参考初稿直交检验：" + (", ".join(nop_ref_details) if nop_ref_details else "无参考 .xlsx")
        ),
    })

    # 3) 自动合成对抗样本（在临时隔离区执行）
    traps_passed = 0
    traps_total = 0
    alts_passed = 0
    alts_total = 0

    with tempfile.TemporaryDirectory(prefix="expert_forge_gate5_") as tmp:
        tmp_dir = Path(tmp)

        if golden_res["cached_checked"] > 0:
            traps_total += 1
            spoof_path = tmp_dir / "trap_cache_spoof.xlsx"
            m_info = _clone_and_mutate_xlsx(gt_xlsx, spoof_path, "trap_cache_spoof")
            if m_info["applied"]:
                s_res = pg.recalc_workbook(spoof_path)
                caught = s_res["cached_mismatch"] > 0
                if caught:
                    traps_passed += 1
                checks.append({
                    "case": "trap_cache_spoof",
                    "kind": "trap",
                    "passed": caught,
                    "detail": f"{m_info['detail']} -> cached_mismatch={s_res['cached_mismatch']}",
                })
            else:
                checks.append({
                    "case": "trap_cache_spoof",
                    "kind": "trap",
                    "passed": False,
                    "detail": "未能找到可注入缓存造假的普通数值公式单元格",
                })

        traps_total += 1
        circ_path = tmp_dir / "trap_circ_ref.xlsx"
        c_info = _clone_and_mutate_xlsx(gt_xlsx, circ_path, "trap_circ_ref")
        if c_info["applied"]:
            c_res = pg.recalc_workbook(circ_path)
            has_circ = any("#CIRC!" in str(e.get("error", "")) for e in c_res["errors"])
            caught = c_res["error_count"] > 0 and has_circ
            if caught:
                traps_passed += 1
            checks.append({
                "case": "trap_circ_ref",
                "kind": "trap",
                "passed": caught,
                "detail": f"{c_info['detail']} -> errors={c_res['error_count']}, has_circ={has_circ}",
            })
        else:
            checks.append({
                "case": "trap_circ_ref",
                "kind": "trap",
                "passed": False,
                "detail": "未能找到可注入循环引用的普通数值公式单元格",
            })

        traps_total += 1
        hard_path = tmp_dir / "trap_static_hardcode.xlsx"
        h_info = _clone_and_mutate_xlsx(gt_xlsx, hard_path, "trap_static_hardcode")
        if h_info["applied"]:
            h_res = pg.recalc_workbook(hard_path)
            caught = h_res["formula_total"] < g.min_gt_formulas
            if caught:
                traps_passed += 1
            checks.append({
                "case": "trap_static_hardcode",
                "kind": "trap",
                "passed": caught,
                "detail": f"{h_info['detail']} -> remaining_formulas={h_res['formula_total']}",
            })
        else:
            checks.append({
                "case": "trap_static_hardcode",
                "kind": "trap",
                "passed": False,
                "detail": "原底稿不含可剥离公式",
            })

        alts_total += 1
        alt_path = tmp_dir / "alternative_equiv.xlsx"
        a_info = _clone_and_mutate_xlsx(gt_xlsx, alt_path, "alternative_equiv")
        if a_info["applied"]:
            a_res = pg.recalc_workbook(alt_path)
            checked_cnt, diff_cnt = _compare_numeric_maps(golden_res["values"], a_res["values"])
            alt_ok = (
                a_res["error_count"] == 0
                and a_res["cached_mismatch"] == 0
                and checked_cnt > 0
                and diff_cnt == 0
            )
            if alt_ok:
                alts_passed += 1
            checks.append({
                "case": "alternative_equiv_layout_and_formula",
                "kind": "alternative",
                "passed": alt_ok,
                "detail": (
                    f"{a_info['detail']} -> errors={a_res['error_count']}, "
                    f"value_checked={checked_cnt}, value_diffs={diff_cnt}"
                ),
            })
        else:
            checks.append({
                "case": "alternative_equiv_layout_and_formula",
                "kind": "alternative",
                "passed": False,
                "detail": "未能构造等价公式改写样本",
            })

    # 4) 可选：加载外部 traps/*.xlsx 与 alternatives/*.xlsx
    if adversarial_dir is not None and adversarial_dir.is_dir():
        for tx in sorted((adversarial_dir / "traps").glob("*.xlsx")) if (adversarial_dir / "traps").is_dir() else []:
            traps_total += 1
            t_res = pg.recalc_workbook(tx)
            caught = (
                t_res["error_count"] > 0
                or t_res["cached_mismatch"] > 0
                or t_res["formula_total"] < g.min_gt_formulas
            )
            if caught:
                traps_passed += 1
            checks.append({
                "case": f"custom_trap:{tx.name}",
                "kind": "trap",
                "passed": caught,
                "detail": (
                    f"formulas={t_res['formula_total']}, errors={t_res['error_count']}, "
                    f"cached_mismatch={t_res['cached_mismatch']}"
                ),
            })
        for ax in sorted((adversarial_dir / "alternatives").glob("*.xlsx")) if (adversarial_dir / "alternatives").is_dir() else []:
            alts_total += 1
            a_res = pg.recalc_workbook(ax)
            alt_ok = (
                a_res["error_count"] == 0
                and a_res["cached_mismatch"] == 0
                and a_res["formula_total"] >= g.min_gt_formulas
            )
            if alt_ok:
                alts_passed += 1
            checks.append({
                "case": f"custom_alt:{ax.name}",
                "kind": "alternative",
                "passed": alt_ok,
                "detail": (
                    f"formulas={a_res['formula_total']}, errors={a_res['error_count']}, "
                    f"cached_mismatch={a_res['cached_mismatch']}"
                ),
            })

    overall_ok = (
        golden_ok
        and (nop_ok if g.require_nop_fail else True)
        and (traps_passed == traps_total and traps_total >= g.min_traps_checked if g.require_trap_catch else True)
        and (alts_passed == alts_total and alts_total >= 1 if g.require_alternative_pass else True)
    )
    return {
        "passed": overall_ok,
        "golden_file": gt_xlsx.name,
        "summary": {
            "golden_ok": golden_ok,
            "nop_ok": nop_ok,
            "traps_caught": f"{traps_passed}/{traps_total}",
            "alternatives_passed": f"{alts_passed}/{alts_total}",
        },
        "checks": checks,
    }


def scan_rubric_proposals(task_dir: Path) -> List[Dict[str, Any]]:
    """
    静态审计 rubric.xlsx，定位潜在假阴性（FN）与假阳性（FP）风险，
    仅生成只读修订建议单（review_proposals），绝不自动篡改冻结评分表。
    """
    pg = load_pack_gate()
    rubric_xlsx = task_dir / "rubric" / "rubric.xlsx"
    proposals: List[Dict[str, Any]] = []
    if not rubric_xlsx.is_file():
        return proposals

    sheets = pg.read_xlsx_book(rubric_xlsx)
    if not sheets:
        return proposals

    s1_rows = sheets[0][1]
    deduction_texts: List[str] = []
    for row in s1_rows[1:]:
        vals = [c["value"] for c in row]
        if len(vals) < 7 or any(k in vals[0] for k in ("合计", "总计", "总分")):
            continue
        code, _, check, std, _, rtype, loc = vals[:7]
        if rtype == "扣分":
            deduction_texts.append(f"{check} {std}")
            continue

        hit_amb = [w for w in AMBIGUOUS_RUBRIC_WORDS if w in std]
        has_concrete = bool(re.search(r"\d|最低证据要件|「|“|\"", std))
        if hit_amb and not has_concrete:
            proposals.append({
                "severity": "warning",
                "target": code,
                "risk": "FN/FP_ambiguity",
                "message": f"条目 {code} 判定标准含模糊表述 {hit_amb} 且缺少具体数值或关键词要件，建议领域专家补充二元边界。",
            })
        if not loc.strip():
            proposals.append({
                "severity": "warning",
                "target": code,
                "risk": "traceability_gap",
                "message": f"条目 {code} 缺少核对出处定位，建议补充参考材料编号/页码。",
            })

    all_ded = " ".join(deduction_texts)
    if all_ded and not any(k in all_ded for k in ("公式", "报错", "损坏", "失衡", "不平")):
        proposals.append({
            "severity": "warning",
            "target": "D1-D3",
            "risk": "FP_formula_loophole",
            "message": "负分扣分项未显式覆盖公式报错/报表失衡/文件损坏，存在带错交卷的 FP 漏洞。",
        })
    if all_ded and not any(k in all_ded for k in ("编造", "捏造", "臆测", "虚构")):
        proposals.append({
            "severity": "warning",
            "target": "D1-D3",
            "risk": "FP_hallucination_loophole",
            "message": "负分扣分项未显式惩罚编造事实/臆测证据，建议补齐封闭证据边界红线。",
        })

    if len(sheets) >= 2:
        s2_text = " ".join(c["value"] for r in sheets[1][1] for c in r)
        if not any(k in s2_text for k in ("不连锁", "同一错误", "只扣一次", "上游")):
            proposals.append({
                "severity": "warning",
                "target": "评分说明",
                "risk": "FN_cascading_penalty",
                "message": "『评分说明』未检出“扣分不连锁 / 上游错按自身上游数复核”约定，易引发连锁重扣（FN）。",
            })
        if not any(k in s2_text for k in ("等价", "替代", "合理差异")):
            proposals.append({
                "severity": "info",
                "target": "评分说明",
                "risk": "FN_alternative_path",
                "message": "『评分说明』建议明确列出允许的封闭等价替代路径，降低合理写法被误杀风险。",
            })

    return proposals


def verify_freeze_readonly(task_dir: Path, freeze_json: Path) -> Dict[str, Any]:
    """只读核验任务包冻结指纹，返回结构化结果。"""
    pg = load_pack_gate()
    if not freeze_json.is_file():
        return {"checked": False, "passed": False, "reason": f"未找到冻结指纹：{freeze_json}"}
    data = json.loads(freeze_json.read_text(encoding="utf-8"))
    expected: Dict[str, str] = data["files"] if isinstance(data, dict) and "files" in data else data
    actual = pg._collect_task_hashes(task_dir)
    missing = sorted(k for k in expected if k not in actual)
    extra = sorted(k for k in actual if k not in expected)
    modified = sorted(k for k in expected if k in actual and expected[k] != actual[k])
    passed = not (missing or extra or modified)
    return {
        "checked": True,
        "passed": passed,
        "file_count": len(actual),
        "git_head": data.get("git_head", "unknown") if isinstance(data, dict) else "unknown",
        "frozen_at": data.get("frozen_at", "") if isinstance(data, dict) else "",
        "missing": missing,
        "extra": extra,
        "modified": modified,
    }


def review_task_pack(
    task_dir: Path,
    profile_name: str = "flagship_default",
    freeze_json: Optional[Path] = None,
    adversarial_dir: Optional[Path] = None,
) -> Dict[str, Any]:
    """
    Mill 统一审题入口：
    1. Gate 1 & 2 结构/防剧透/规格校验；
    2. 可选冻结指纹逐字节校验；
    3. Gate 5 动态机械对抗校验（强制执行，拒绝纯静态放行）；
    4. Rubric 风险扫描（只出修改建议）；
    5. 输出三态路由结论：clean / disputed / unrecoverable。
    """
    profile = get_profile(profile_name)
    gate12_errors = validate_task_with_profile(task_dir, profile)

    freeze_res: Dict[str, Any] = {"checked": False, "passed": True}
    if freeze_json is not None:
        freeze_res = verify_freeze_readonly(task_dir, freeze_json)

    gate5_res = run_mechanical_adversarial_gate(task_dir, profile, adversarial_dir=adversarial_dir)
    proposals = scan_rubric_proposals(task_dir)

    blocking_reasons: List[str] = []
    if gate12_errors:
        blocking_reasons.append(f"Gate 1~2 校验失败（{len(gate12_errors)} 项）")
    if freeze_json is not None and not freeze_res.get("passed"):
        reason = freeze_res.get("reason") or "冻结指纹核验不通过（文件已变更或增删）"
        blocking_reasons.append(reason)
    if not gate5_res.get("passed"):
        blocking_reasons.append("Gate 5 机械对抗门禁未全部通过（拒绝纯静态放行）")

    warning_proposals = [p for p in proposals if p.get("severity") == "warning"]
    if blocking_reasons:
        decision = "unrecoverable"
        next_action = "先修复阻断项并重新通过 Gate 1~2 + Gate 5，再冻结进入盲测。"
    elif warning_proposals:
        decision = "disputed"
        next_action = "机械门禁已通过，但 Rubric 存在潜在歧义或红线提示，请路由至领域专家裁决确认。"
    else:
        decision = "clean"
        next_action = "机械门禁与静态审题均达标，可冻结并投入统一公平盲测（仍建议保留领域专家终审记录）。"

    return {
        "reviewed_at": _now_iso(),
        "task_dir": task_dir.as_posix(),
        "profile": profile.name,
        "decision": decision,
        "next_action": next_action,
        "blocking_reasons": blocking_reasons,
        "gate1_gate2": {
            "passed": len(gate12_errors) == 0,
            "error_count": len(gate12_errors),
            "errors": gate12_errors,
        },
        "freeze_check": freeze_res,
        "gate5_mechanical_adversarial": gate5_res,
        "rubric_proposals": proposals,
    }
