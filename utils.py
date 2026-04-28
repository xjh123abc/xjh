# -*- coding: utf-8 -*-
"""General utility facade."""

from __future__ import annotations

from legacy_bridge import legacy as _legacy


normalize_subject_name = _legacy.normalize_subject_name
normalize_numeric_value = _legacy.normalize_numeric_value
_numeric_equal = _legacy._numeric_equal
_to_text = _legacy._to_text
_col_to_letter = _legacy._col_to_letter
_a1 = _legacy._a1
_normalize_no_space = _legacy._normalize_no_space
_strip_existing_prefix = _legacy._strip_existing_prefix
_normalize_special_title = _legacy._normalize_special_title
_sheet_ref_for_formula = _legacy._sheet_ref_for_formula


__all__ = [
    "normalize_subject_name",
    "normalize_numeric_value",
    "_numeric_equal",
    "_to_text",
    "_col_to_letter",
    "_a1",
    "_normalize_no_space",
    "_strip_existing_prefix",
    "_normalize_special_title",
    "_sheet_ref_for_formula",
]
