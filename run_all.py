# -*- coding: utf-8 -*-
"""Batch dispatcher for multi-company review runs."""

from __future__ import annotations

import os
import subprocess
import sys
import time
from pathlib import Path

# banner 模块位于 script/ 目录下
sys.path.insert(0, str(Path(__file__).resolve().parent / "script"))
from banner import print_banner, print_finish_banner

SKIP_DIRS = {"script", ".git", "__pycache__", ".idea", ".vscode"}


def _find_company_dirs(root_dir: Path) -> list[Path]:
    company_dirs: list[Path] = []
    for entry in sorted(root_dir.iterdir(), key=lambda p: p.name):
        if not entry.is_dir():
            continue
        if entry.name in SKIP_DIRS:
            continue
        company_dirs.append(entry)
    return company_dirs


def _run_one_company(root_dir: Path, script_main: Path, company_dir: Path) -> tuple[bool, str]:
    cmd = [
        sys.executable,
        str(script_main),
        "--base-dir",
        str(company_dir.resolve()),
    ]

    print("-" * 80)
    print(f"[批量] 开始处理公司: {company_dir.name}")
    print(f"[批量] 公司目录: {company_dir}")
    print(f"[批量] 执行命令: {' '.join(cmd)}")

    env = os.environ.copy()
    env["PYTHONIOENCODING"] = "utf-8"

    try:
        proc = subprocess.run(
            cmd,
            cwd=str(company_dir),
            capture_output=True,
            text=True,
            encoding="utf-8",
            env=env,
        )
    except Exception as exc:
        err_msg = f"subprocess 异常: {exc}"
        print(f"[批量] 失败: {company_dir.name}")
        print(f"[批量] 异常信息: {err_msg}")
        return False, err_msg

    if proc.stdout:
        print("[批量] stdout:")
        print(proc.stdout.rstrip())

    if proc.returncode == 0:
        print(f"[批量] 成功: {company_dir.name}")
        return True, ""

    print(f"[批量] 失败: {company_dir.name} (exit_code={proc.returncode})")
    if proc.stderr:
        print("[批量] stderr:")
        print(proc.stderr.rstrip())
    else:
        print("[批量] stderr: (空)")

    err_text = proc.stderr.strip() if proc.stderr else f"exit_code={proc.returncode}"
    return False, err_text


def main() -> int:
    root_dir = Path(__file__).resolve().parent
    script_main = root_dir / "script" / "main.py"

    _t0 = time.perf_counter()
    print_banner(mode="batch")

    print(f"[批量] 总目录: {root_dir}")
    print(f"[批量] 脚本入口: {script_main}")

    if not script_main.exists():
        print(f"[错误] 未找到入口脚本: {script_main}")
        return 1

    company_dirs = _find_company_dirs(root_dir)
    print(f"[批量] 待处理公司目录数: {len(company_dirs)}")
    if company_dirs:
        for d in company_dirs:
            print(f"       - {d.name}")
    else:
        print("[批量] 未发现可处理的公司目录。")
        return 0

    success_count = 0
    failed: list[tuple[str, str]] = []

    for company_dir in company_dirs:
        ok, err = _run_one_company(root_dir, script_main, company_dir)
        if ok:
            success_count += 1
        else:
            failed.append((company_dir.name, err))

    fail_count = len(failed)
    total = len(company_dirs)

    _elapsed = time.perf_counter() - _t0

    print("\n" + "─" * 62)
    print(f"  [汇总] 总公司数: {total}  |  成功: {success_count}  |  失败: {fail_count}")
    if failed:
        print("  [汇总] 失败公司名单:")
        for name, err in failed:
            print(f"         - {name}: {err}")
    print("─" * 62)

    print_finish_banner(success=(fail_count == 0), elapsed_seconds=_elapsed)

    return 0 if fail_count == 0 else 1


if __name__ == "__main__":
    sys.exit(main())
