# -*- coding: utf-8 -*-
"""Excel write layer facade with split internal stages.

Safe split notes:
- Keep legacy behavior/logs by reusing legacy helpers and writer pipeline.
- Preserve external compatibility API: write_content_to_excel(...)
"""

from __future__ import annotations

import os
import shutil

import matcher as _matcher  # noqa: F401  # ensure matcher-side special-rule hook is registered
from legacy_bridge import legacy as _legacy


CellData = _legacy.CellData
MergeRange = _legacy.MergeRange
TableRegion = _legacy.TableRegion
SheetPayload = _legacy.SheetPayload

_write_via_com = _legacy._write_via_com
write_retained_earnings_results_on_right = _legacy.write_retained_earnings_results_on_right

_ORIGINAL_WRITE_ZERO_CHECK_RESULTS_OUTSIDE_TABLE = _legacy.write_zero_check_results_outside_table


def _is_blank_non_merged_cell(ws_review, row: int, col: int) -> bool:
    cell = ws_review.Cells(int(row), int(col))
    try:
        if bool(cell.MergeCells):
            return False
    except Exception:
        pass
    val = cell.Value
    return val is None or (isinstance(val, str) and not val.strip())


def _write_cashflow_right_result_formulas(ws_review, match_results, error_state: dict) -> int:
    """模仿 write_retained_earnings_results_on_right 的固定双列写法。

    - period=="end"  写到右侧第一列 (base_col + 0)
    - period=="begin" 写到右侧第二列 (base_col + 1)
    - 每个科目按自己的 review_row 写在对应行，不做 safe_row 迁移。
    """
    written = 0
    for item in match_results:
        table_block = item.get("table_block", {})
        formula_items = item.get("formula_items", [])
        if not formula_items:
            continue

        # --- 按 review_row 分组 ---
        row_items_map: dict[int, list] = {}
        for f in formula_items:
            row = int(f.get("review_row", 0) or 0)
            if row <= 0:
                continue
            row_items_map.setdefault(row, []).append(f)

        for row, row_items in row_items_map.items():
            # 排序：end 在前, begin 在后
            sorted_items = sorted(
                row_items,
                key=lambda x: (
                    0 if x.get("period", "") == "end" else 1 if x.get("period", "") == "begin" else 2
                ),
            )

            # 在表右侧找到连续 2 个空白未合并单元格作为写入起点
            base_col = _legacy._find_right_write_base_col_by_row(
                ws_review,
                table_block,
                review_row=row,
                needed_cols=max(1, len(sorted_items)),
            )

            for idx, f in enumerate(sorted_items):
                formula = f.get("direct_formula", "")
                if not formula:
                    statement_sheet = item.get("statement_sheet", "")
                    statement_cell = f.get("statement_cell", "")
                    if not statement_sheet or not statement_cell:
                        continue
                    formula = f"={_legacy._sheet_ref_for_formula(statement_sheet)}{statement_cell}"

                col = base_col + idx
                try:
                    cell = ws_review.Cells(row, col)
                    cell.Formula = formula
                    cell.NumberFormat = "0.00"
                    cell.HorizontalAlignment = -4152
                    written += 1
                except Exception as exc:
                    error_state["had_com_error"] = True
                    error_state["failed_items"] = int(error_state.get("failed_items", 0)) + 1
                    print(f"[警告] 现金流量表专项结果写入失败，已跳过单条：{exc}")
                    continue
    return written


def write_zero_check_results_outside_table(ws_review, match_results, error_state: dict | None = None):
    """Compatibility wrapper: keep legacy diff-check logic and add right-result mode."""
    if error_state is None:
        error_state = {}
    error_state.setdefault("had_com_error", False)
    error_state.setdefault("failed_items", 0)

    right_result_items = []
    normal_items = []
    for item in match_results or []:
        if item.get("result_mode", "") == "right_result":
            right_result_items.append(item)
        else:
            normal_items.append(item)

    written = 0
    if normal_items:
        written += _ORIGINAL_WRITE_ZERO_CHECK_RESULTS_OUTSIDE_TABLE(
            ws_review,
            normal_items,
            error_state=error_state,
        )
    if right_result_items:
        written += _write_cashflow_right_result_formulas(
            ws_review,
            right_result_items,
            error_state=error_state,
        )
    return written


if not getattr(_legacy, "_codex_cashflow_right_result_writer_patched", False):
    _legacy.write_zero_check_results_outside_table = write_zero_check_results_outside_table
    _legacy._codex_cashflow_right_result_writer_patched = True


def _delete_existing_output_if_needed(abs_out: str):
    if os.path.exists(abs_out):
        try:
            os.remove(abs_out)
            print(f"[信息] 已删除旧输出文件: {abs_out}")
        except Exception as exc:
            print(f"[警告] 删除旧输出文件失败 ({exc})，将尝试覆盖")


def _copy_source_to_output(abs_src: str, abs_out: str):
    shutil.copy2(abs_src, abs_out)
    print(f"[信息] 已复制原始 Excel 到输出文件: {abs_out}")


def prepare_output_file(excel_path: str, output_path: str) -> tuple[str, str, set]:
    """Stage a) prepare_output_file."""
    abs_src = os.path.abspath(excel_path)
    abs_out = os.path.abspath(output_path)

    _legacy._create_backup(abs_src)
    _delete_existing_output_if_needed(abs_out)
    _copy_source_to_output(abs_src, abs_out)

    existing_names = _legacy._get_existing_sheet_names_via_com(abs_out)
    return abs_src, abs_out, existing_names


def build_sheet_payload(content: list, existing_sheet_names: set) -> SheetPayload:
    """Stage b) build_sheet_payload."""
    return _legacy._build_sheet_payload(content, existing_sheet_names)


def run_reconciliation_after_write(payload: SheetPayload) -> SheetPayload:
    """Stage d) run_reconciliation_after_write (legacy spacing check before COM write)."""
    _legacy._enforce_min_gap_between_tables(payload, min_gap_rows=_legacy.BLOCK_GAP_ROWS)
    return payload


def write_review_sheet_via_com(output_path: str, payload: SheetPayload, report_mode: str = ""):
    """Stage c) write_review_sheet_via_com."""
    return _write_via_com(output_path, payload, report_mode=report_mode)


def _print_write_stats(payload: SheetPayload, output_path: str):
    st = payload.stats or {}
    print(f"[成功] 内容已写入 Excel 新 sheet '{payload.sheet_name}'")
    print(f"[信息] 共 {st.get('total_rows', 0)} 行, {st.get('para_count', 0)} 个段落, {st.get('table_count', 0)} 个表格")
    print(f"[信息] 共识别 {st.get('main_seq_count', 0)} 个主科目标题并已编号")
    print(f"[信息] 共识别 {st.get('total_sub_blocks', 0)} 个主科目内部子块")
    print(f"[信息] 输出文件: {output_path}")


def _execute_write_pipeline(excel_path: str, content: list, output_path: str, report_mode: str = "") -> SheetPayload:
    _abs_src, abs_out, existing_names = prepare_output_file(excel_path, output_path)
    payload = build_sheet_payload(content, existing_names)
    run_reconciliation_after_write(payload)
    write_review_sheet_via_com(abs_out, payload, report_mode=report_mode)
    return payload


def write_content_to_excel(excel_path: str, content: list, output_path: str, report_mode: str = ""):
    """Compatibility API, now split by stages a/b/c/d."""
    payload = _execute_write_pipeline(excel_path, content, output_path, report_mode=report_mode)
    _print_write_stats(payload, output_path)


__all__ = [
    "CellData",
    "MergeRange",
    "TableRegion",
    "SheetPayload",
    "prepare_output_file",
    "build_sheet_payload",
    "write_review_sheet_via_com",
    "run_reconciliation_after_write",
    "write_zero_check_results_outside_table",
    "write_retained_earnings_results_on_right",
    "write_content_to_excel",
]
