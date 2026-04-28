# -*- coding: utf-8 -*-
"""Configuration facade.

Safe split layer:
- Keep behavior unchanged by re-exporting constants from legacy single-file script.
"""

from __future__ import annotations

from legacy_bridge import legacy as _legacy


def _export_legacy_constants() -> list[str]:
    exported = []
    for name in dir(_legacy):
        if name.isupper():
            globals()[name] = getattr(_legacy, name)
            exported.append(name)
    return sorted(exported)


__all__ = _export_legacy_constants()
