# -*- coding: utf-8 -*-
"""Review sheet parsing facade."""

from __future__ import annotations

from legacy_bridge import legacy as _legacy
from models import TableBlock, table_block_from_dict


extract_review_table_blocks = _legacy.extract_review_table_blocks
extract_review_check_targets = _legacy.extract_review_check_targets
extract_review_total_targets = _legacy.extract_review_total_targets
_detect_value_columns_in_row = _legacy._detect_value_columns_in_row
_pick_total_label_in_row = _legacy._pick_total_label_in_row


def extract_review_table_blocks_dc(ws_review, table_regions=None) -> list[TableBlock]:
    """Typed adapter; keeps legacy parser as source of truth."""
    blocks = extract_review_table_blocks(ws_review, table_regions=table_regions)
    return [table_block_from_dict(x) for x in blocks]


__all__ = [
    "TableBlock",
    "extract_review_table_blocks",
    "extract_review_table_blocks_dc",
    "extract_review_check_targets",
    "extract_review_total_targets",
    "_detect_value_columns_in_row",
    "_pick_total_label_in_row",
]
