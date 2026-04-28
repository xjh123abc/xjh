# -*- coding: utf-8 -*-
"""Word extraction layer facade."""

from __future__ import annotations

from legacy_bridge import legacy as _legacy


contains_target_keyword = _legacy.contains_target_keyword
is_target_heading = _legacy.is_target_heading
should_stop_after_target_heading = _legacy.should_stop_after_target_heading
extract_chapter_from_docx = _legacy.extract_chapter_from_docx


__all__ = [
    "contains_target_keyword",
    "is_target_heading",
    "should_stop_after_target_heading",
    "extract_chapter_from_docx",
]
