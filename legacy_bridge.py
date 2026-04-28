# -*- coding: utf-8 -*-
"""Locate and load legacy single-file implementation safely."""

from __future__ import annotations

import importlib.util
from pathlib import Path
import sys

_LEGACY_INTERNAL_MODULE_NAME = "_legacy_extract_notes_impl"


def _looks_like_compat_shim(path: Path) -> bool:
    try:
        text = path.read_text(encoding="utf-8", errors="ignore")
    except Exception:
        return False
    return (
        "Compatibility shim for legacy single-file entry" in text
        and "from legacy_bridge import legacy as _legacy" in text
    )


def _load_legacy_module():
    cached = sys.modules.get(_LEGACY_INTERNAL_MODULE_NAME)
    if cached is not None:
        return cached

    script_dir = Path(__file__).resolve().parent
    primary = script_dir / "extract_notes_to_excel_auto.py"
    fallback = script_dir.parent / "review" / "extract_notes_to_excel_auto.py"

    if primary.exists() and not _looks_like_compat_shim(primary):
        legacy_path = primary
    elif fallback.exists():
        legacy_path = fallback
    elif primary.exists():
        # 仅剩 shim 时给出明确错误，避免循环导入。
        raise ModuleNotFoundError(
            f"Legacy module points to compatibility shim, cannot load as implementation: {primary}"
        )
    else:
        raise ModuleNotFoundError(
            f"Legacy module file not found: {primary}"
        )

    spec = importlib.util.spec_from_file_location(
        _LEGACY_INTERNAL_MODULE_NAME,
        str(legacy_path),
    )
    if spec is None or spec.loader is None:
        raise ModuleNotFoundError(
            f"Cannot create module spec from: {legacy_path}"
        )

    mod = importlib.util.module_from_spec(spec)
    # 仅注册内部模块名，禁止覆盖外部 `extract_notes_to_excel_auto` 解析。
    sys.modules[_LEGACY_INTERNAL_MODULE_NAME] = mod
    spec.loader.exec_module(mod)
    return mod


legacy = _load_legacy_module()

__all__ = ["legacy"]
