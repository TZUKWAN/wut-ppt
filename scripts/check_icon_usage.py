#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""wut-ppt 图标使用质检

规则（依据 references/admin_icon_semantics.md §七）：
  错误：单页图标 >8；同页混用风格库（simple-icons 除外）；data-icon 无库前缀。
  警告：fill 在调色板外；尺寸 <16 或 >64；全稿 ≥2 个风格库；tabler-outline 缺 stroke-width 或值非法。

用法：python scripts/check_icon_usage.py <项目目录>
退出码：0=通过（可含警告），1=存在错误。
"""
from __future__ import annotations

import re
import sys
from pathlib import Path

PALETTE = {
    "00469A", "003371", "3D6FB0", "0B5CAD", "2E6DC4", "7BA3D8",
    "FBC540", "9A7300", "C00000", "262626", "595959",
    "FFFFFF", "F4F7FB", "EAF1F9", "D9D9D9", "DCE6F5",
}
STYLE_LIBS = {"tabler-outline", "tabler-filled", "chunk-filled", "phosphor-duotone"}
BRAND_LIB = "simple-icons"
ALLOWED_STROKE = {"1.5", "2", "3"}

USE_RE = re.compile(
    r'<use\b[^>]*\bdata-icon="([^"]+)"[^>]*>', re.IGNORECASE
)
ATTR_RE = re.compile(r'([a-zA-Z_:.-]+)\s*=\s*"([^"]*)"')


def parse_use(tag: str) -> dict:
    attrs = dict(ATTR_RE.findall(tag))
    return attrs


def main() -> int:
    if len(sys.argv) < 2:
        print("用法: python scripts/check_icon_usage.py <项目目录>")
        return 2
    project = Path(sys.argv[1])
    svg_dir = project / "svg_output"
    if not svg_dir.is_dir():
        print(f"[ERROR] 未找到 {svg_dir}")
        return 2

    errors: list[str] = []
    warnings: list[str] = []
    deck_libs: set[str] = set()

    svg_files = sorted(svg_dir.glob("*.svg"))
    for svg in svg_files:
        text = svg.read_text(encoding="utf-8", errors="replace")
        page_libs: set[str] = set()
        page_icons: list[dict] = []
        for m in USE_RE.finditer(text):
            attrs = parse_use(m.group(0))
            icon_id = attrs.get("data-icon", "").strip()
            if "/" not in icon_id:
                errors.append(f"{svg.name}: data-icon 缺库前缀 '{icon_id}'（须为 <lib>/<name>）")
                continue
            lib = icon_id.split("/", 1)[0]
            page_libs.add(lib)
            deck_libs.add(lib)
            page_icons.append(attrs)

        if len(page_icons) > 8:
            errors.append(f"{svg.name}: 单页图标 {len(page_icons)} 个 > 8 上限")

        style_page = page_libs & STYLE_LIBS
        if len(style_page) > 1:
            errors.append(
                f"{svg.name}: 同页混用风格库 {sorted(style_page)}（simple-icons 除外）"
            )

        for attrs in page_icons:
            icon_id = attrs.get("data-icon", "")
            lib = icon_id.split("/", 1)[0] if "/" in icon_id else ""
            fill = (attrs.get("fill") or "").strip().lstrip("#").upper()
            if fill and fill not in PALETTE:
                warnings.append(f"{svg.name}: {icon_id} fill=#{fill} 在调色板外")
            if not fill:
                warnings.append(f"{svg.name}: {icon_id} 未写 fill（必须指定调色板色值）")
            try:
                w = float(attrs.get("width", "0"))
                h = float(attrs.get("height", "0"))
                if w and (w < 16 or w > 64):
                    warnings.append(f"{svg.name}: {icon_id} 宽度 {w:g}px 超出 16–64 范围")
                if h and (h < 16 or h > 64):
                    warnings.append(f"{svg.name}: {icon_id} 高度 {h:g}px 超出 16–64 范围")
            except ValueError:
                warnings.append(f"{svg.name}: {icon_id} width/height 非数值")
            if lib == "tabler-outline":
                sw = (attrs.get("stroke-width") or "").strip()
                if sw not in ALLOWED_STROKE:
                    warnings.append(
                        f"{svg.name}: {icon_id} stroke-width='{sw or '缺失'}'，"
                        f"tabler-outline 统一要求 3（允许 1.5/2/3）"
                    )

    style_deck = deck_libs & STYLE_LIBS
    if len(style_deck) > 1:
        warnings.append(f"全稿出现 {len(style_deck)} 个风格库 {sorted(style_deck)}，建议锁定一个主库")

    for w in warnings:
        print(f"[WARN] {w}")
    for e in errors:
        print(f"[ERROR] {e}")

    total = sum(1 for svg in svg_files for _ in USE_RE.finditer(svg.read_text(encoding='utf-8', errors='replace')))
    print(f"[ICON] 共 {len(svg_files)} 页，图标引用 {total} 处；错误 {len(errors)}，警告 {len(warnings)}")
    if errors:
        print("[FAIL] 图标使用检查未通过")
        return 1
    print("[OK] 图标使用检查通过")
    return 0


if __name__ == "__main__":
    sys.exit(main())
