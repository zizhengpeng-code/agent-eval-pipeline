# -*- coding: utf-8 -*-
"""
安全桥接仓库内 scripts/pack_gate.py，避免硬编码 sys.path 污染。
"""

import importlib.util
from pathlib import Path
from types import ModuleType
from typing import Optional

_CACHED_MOD: Optional[ModuleType] = None


def load_pack_gate() -> ModuleType:
    """按相对仓库根路径加载 scripts/pack_gate.py 并缓存。"""
    global _CACHED_MOD
    if _CACHED_MOD is not None:
        return _CACHED_MOD
    repo_root = Path(__file__).resolve().parent.parent
    pg_path = repo_root / "scripts" / "pack_gate.py"
    if not pg_path.is_file():
        raise FileNotFoundError(f"找不到核心校验脚本：{pg_path}")
    spec = importlib.util.spec_from_file_location("agent_eval_pack_gate", str(pg_path))
    if spec is None or spec.loader is None:
        raise RuntimeError(f"无法构造模块加载规范：{pg_path}")
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)
    _CACHED_MOD = mod
    return mod
