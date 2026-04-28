# -*- coding: utf-8 -*-
"""Main orchestrator (layered entry)."""

from __future__ import annotations

import argparse
import os
import sys
import time
from pathlib import Path

from banner import print_banner, print_finish_banner
from config import TARGET_KEYWORD_PARENT_COMPANY
from excel_writer import write_content_to_excel
from legacy_bridge import legacy as _legacy
from word_extractor import extract_chapter_from_docx


def _get_entry_base_dir() -> str:
    """Entry script directory (py / pyinstaller compatible)."""
    if getattr(sys, "frozen", False):
        return os.path.dirname(sys.executable)
    return os.path.dirname(os.path.abspath(__file__))


def _parse_args(argv: list[str] | None = None):
    parser = argparse.ArgumentParser(description="财务报表附注复核入口")
    parser.add_argument(
        "--base-dir",
        default="",
        help="公司资料目录（包含财务报表与财务报表附注）。不传则沿用当前默认目录逻辑。",
    )
    return parser.parse_args(argv)


def main(argv: list[str] | None = None):
    args = _parse_args(argv)

    _t0 = time.perf_counter()
    print_banner(mode="single")

    script_dir = Path(_get_entry_base_dir()).resolve()
    if args.base_dir:
        scan_dir = Path(args.base_dir).expanduser().resolve()
    else:
        scan_dir = script_dir.parent.resolve()

    print(f"[信息] 当前脚本目录: {script_dir}")
    print(f"[信息] 实际扫描目录(公司文件夹): {scan_dir}")

    try:
        word_file, excel_file = _legacy.auto_detect_files(str(scan_dir))
    except SystemExit:
        print(f"[错误] 当前脚本目录: {script_dir}")
        print(f"[错误] 实际扫描目录(公司文件夹): {scan_dir}")
        raise
    except Exception as exc:
        print(f"[错误] 当前脚本目录: {script_dir}")
        print(f"[错误] 实际扫描目录(公司文件夹): {scan_dir}")
        print(f"[错误] 自动识别文件失败: {exc}")
        sys.exit(1)

    word_path = Path(word_file)
    excel_path = Path(excel_file)
    if not word_path.is_absolute():
        word_path = scan_dir / word_path
    if not excel_path.is_absolute():
        excel_path = scan_dir / excel_path
    word_file = str(word_path.resolve())
    excel_file = str(excel_path.resolve())

    print(f"[信息] Word 文件: {word_file}")
    print(f"[信息] Excel 文件: {excel_file}")

    try:
        docx_path, temp_docx = _legacy._prepare_word_path(word_file)
    except SystemExit:
        raise
    except Exception as exc:
        print(f"[错误] 处理 Word 文件时失败: {exc}")
        sys.exit(1)

    try:
        xlsx_path, temp_xlsx = _legacy._prepare_excel_path(excel_file)
    except SystemExit:
        raise
    except Exception as exc:
        print(f"[错误] 处理 Excel 文件时失败: {exc}")
        sys.exit(1)

    out_path = _legacy._resolve_output_path(excel_file, "")
    print(f"[信息] 输出文件: {out_path}")

    print("\n[信息] 正在从 Word 中提取目标章节...")
    try:
        content, chapter_mode = extract_chapter_from_docx(docx_path)
        if chapter_mode == "consolidated":
            parent_content, _ = extract_chapter_from_docx(
                docx_path,
                target_heading_keywords=(TARGET_KEYWORD_PARENT_COMPANY,),
                forced_report_mode="single",
            )
            if parent_content:
                for parent_item in parent_content:
                    parent_item["report_mode"] = "single"
                    parent_item["source_scope"] = "parent_company"
                for parent_item in parent_content:
                    if parent_item.get("type") == "paragraph" and _legacy._is_main_title(parent_item):
                        parent_item["reset_main_seq"] = True
                        break
                content.extend(parent_content)
                print(f"[信息] 已附加母公司章节: {TARGET_KEYWORD_PARENT_COMPANY}")
    except Exception as exc:
        print(f"[错误] 从 Word 提取内容时失败: {exc}")
        sys.exit(1)

    if content:
        para_count = sum(1 for it in content if it.get("type") == "paragraph")
        table_count = sum(1 for it in content if it.get("type") == "table")
        print(f"[信息] 提取完成: {para_count} 个段落, {table_count} 个表格")
        print(f"[信息] 本次章节模式: {chapter_mode}")
    else:
        print("[警告] 未在 Word 中找到包含「财务报表重要项目的说明」的章节标题！")

    print("\n[信息] 正在写入 Excel ...")
    try:
        write_content_to_excel(xlsx_path, content, out_path, report_mode=chapter_mode)
    except PermissionError:
        print(f"[错误] 无法保存 Excel 文件，请关闭占用该文件的程序后重试: {out_path}")
        sys.exit(1)
    except Exception as exc:
        print(f"[错误] 写入 Excel 时失败: {exc}")
        sys.exit(1)

    _legacy._cleanup_temp_file(docx_path, temp_docx)
    _legacy._cleanup_temp_file(xlsx_path, temp_xlsx)

    _elapsed = time.perf_counter() - _t0
    print_finish_banner(success=True, elapsed_seconds=_elapsed)


if __name__ == "__main__":
    main()
