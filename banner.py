# -*- coding: utf-8 -*-
"""
熊俊豪复核系统 -- CLI 启动横幅
"""

from __future__ import annotations
import sys
import unicodedata

def _display_width(text: str) -> int:
    """计算字符串在终端中的视觉宽度（处理全角和 Emoji）"""
    w = 0
    for ch in text:
        if ch in ('🚀', '✅', '❌'):
            w += 2
        else:
            eaw = unicodedata.east_asian_width(ch)
            # W: Wide (全角), F: Fullwidth (全角), A: Ambiguous (在中文终端下通常为全角)
            if eaw in ("W", "F", "A"): 
                w += 2
            else:
                w += 1
    return w

def _pad_center(text: str, total_width: int) -> str:
    dw = _display_width(text)
    pad = max(0, total_width - dw)
    left = pad // 2
    right = pad - left
    return " " * left + text + " " * right

def _safe_print(text: str) -> None:
    try:
        print(text)
    except UnicodeEncodeError:
        # 当在不支持 Emoji 的终端中运行 (如老版本 Windows CMD GBK) 时安全降级
        safe_text = text.replace('🚀', '>>').replace('✅', '[OK]').replace('❌', '[ERROR]')
        encoded = safe_text.encode(sys.stdout.encoding or "utf-8", errors="replace")
        print(encoded.decode(sys.stdout.encoding or "utf-8", errors="replace"))

def print_banner(*, mode: str = "single") -> None:
    W = 74
    top    = "  ╔" + "═" * W + "╗"
    bottom = "  ╚" + "═" * W + "╝"
    
    line1 = "🚀 【熊俊豪复核系统】 v1.0 🚀"
    line2 = "[自动化财务附注提取与公式防篡改复核引擎]"
    
    lines = [
        "",
        top,
        "  ║" + " " * W + "║",
        "  ║" + _pad_center(line1, W) + "║",
        "  ║" + " " * W + "║",
        "  ║" + _pad_center(line2, W) + "║",
        bottom,
        "",
    ]
    for line in lines:
        _safe_print(line)

def print_finish_banner(*, success: bool = True, elapsed_seconds: float | None = None) -> None:
    W = 74
    top    = "  ╔" + "═" * W + "╗"
    bottom = "  ╚" + "═" * W + "╝"
    
    if success:
        text = "✅ 复核处理完成"
    else:
        text = "❌ 处理过程中存在错误"
        
    if elapsed_seconds is not None:
        text += f" (耗时: {elapsed_seconds:.1f}s)"

    lines = [
        "",
        top,
        "  ║" + _pad_center(text, W) + "║",
        bottom,
        "",
    ]
    for line in lines:
        _safe_print(line)
