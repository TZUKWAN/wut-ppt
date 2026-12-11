# -*- coding: utf-8 -*-
"""
export_preview.py — 把 PPTX 每页导出为 PNG，供逐页视觉自检。

支持平台：
- Windows：本机 Microsoft PowerPoint（COM 自动化）
- macOS：自动检测并使用 LibreOffice（soffice）→ Microsoft PowerPoint for Mac → Apple Keynote
- Linux：LibreOffice（soffice）

用法:
  python scripts/export_preview.py 输出.pptx [预览目录] [宽] [高] [--backend auto|libreoffice|powerpoint|keynote]
默认: 预览目录=./_preview, 1280x720
"""
from __future__ import annotations

import argparse
import os
from pathlib import Path
import re
import shutil
import subprocess
import sys
import tempfile

from PIL import Image

WINDOWS_PS = r"""
param($pptx, $outdir, $w, $h)
$ppt = New-Object -ComObject PowerPoint.Application
$pres = $ppt.Presentations.Open($pptx, $true, $false, $false)
New-Item -ItemType Directory -Force -Path $outdir | Out-Null
foreach ($slide in $pres.Slides) {
  $n = $slide.SlideIndex.ToString("00")
  $slide.Export((Join-Path $outdir ("slide_" + $n + ".png")), "PNG", $w, $h)
}
$pres.Close()
$ppt.Quit()
"""

MACOS_SWIFT_PDF_RENDER = r"""
import Foundation
import PDFKit
import AppKit

let args = CommandLine.arguments
guard args.count >= 5,
      let width = Int(args[3]),
      let height = Int(args[4]),
      let doc = PDFDocument(url: URL(fileURLWithPath: args[1])) else {
    fputs("Failed to open PDF for rendering\n", stderr)
    exit(1)
}
let outDir = URL(fileURLWithPath: args[2], isDirectory: true)
try FileManager.default.createDirectory(at: outDir, withIntermediateDirectories: true)

for i in 0..<doc.pageCount {
    guard let page = doc.page(at: i) else { continue }
    let targetSize = NSSize(width: width, height: height)
    let rep = NSBitmapImageRep(
        bitmapDataPlanes: nil,
        pixelsWide: width,
        pixelsHigh: height,
        bitsPerSample: 8,
        samplesPerPixel: 4,
        hasAlpha: true,
        isPlanar: false,
        colorSpaceName: .deviceRGB,
        bytesPerRow: 0,
        bitsPerPixel: 0
    )!
    rep.size = targetSize
    NSGraphicsContext.saveGraphicsState()
    let ctx = NSGraphicsContext(bitmapImageRep: rep)!
    NSGraphicsContext.current = ctx
    NSColor.white.setFill()
    NSRect(origin: .zero, size: targetSize).fill()

    let bounds = page.bounds(for: .mediaBox)
    let scale = min(CGFloat(width) / bounds.width, CGFloat(height) / bounds.height)
    let drawW = bounds.width * scale
    let drawH = bounds.height * scale
    let offsetX = (CGFloat(width) - drawW) / 2.0
    let offsetY = (CGFloat(height) - drawH) / 2.0

    ctx.cgContext.saveGState()
    ctx.cgContext.translateBy(x: offsetX, y: offsetY)
    ctx.cgContext.scaleBy(x: scale, y: scale)
    ctx.cgContext.translateBy(x: -bounds.origin.x, y: -bounds.origin.y)
    page.draw(with: .mediaBox, to: ctx.cgContext)
    ctx.cgContext.restoreGState()
    NSGraphicsContext.restoreGraphicsState()

    guard let pngData = rep.representation(using: .png, properties: [:]) else {
        fputs("Failed to encode PNG for page \(i + 1)\n", stderr)
        exit(1)
    }
    let filename = String(format: "page_%03d.png", i + 1)
    try pngData.write(to: outDir.appendingPathComponent(filename))
}
"""

MACOS_POWERPOINT_APPLESCRIPT = r"""
on run argv
    set pptxPath to item 1 of argv
    set pdfPath to item 2 of argv
    tell application "Microsoft PowerPoint"
        open (POSIX file pptxPath)
        set pres to active presentation
        save pres in (POSIX file pdfPath) as save as PDF
        close pres saving no
    end tell
end run
"""

MACOS_KEYNOTE_APPLESCRIPT = r"""
on run argv
    set pptxPath to item 1 of argv
    set outDir to item 2 of argv
    tell application "Keynote"
        set doc to open (POSIX file pptxPath)
        export doc to (POSIX file outDir) as slide images with properties {image format:PNG, skipped slides:false}
        close doc saving no
    end tell
end run
"""


def natural_key(path: Path):
    return [int(part) if part.isdigit() else part.lower() for part in re.split(r"(\d+)", path.name)]


def find_soffice() -> str | None:
    candidates = [
        shutil.which("soffice"),
        shutil.which("libreoffice"),
        "/Applications/LibreOffice.app/Contents/MacOS/soffice",
        "/opt/homebrew/bin/soffice",
        "/usr/local/bin/soffice",
    ]
    for candidate in candidates:
        if candidate and os.path.isfile(candidate) and os.access(candidate, os.X_OK):
            return candidate
    return None


def normalize_pngs(src_files: list[Path], outdir: Path, width: int, height: int) -> int:
    if not src_files:
        raise RuntimeError("导出过程未生成任何 PNG 页面")
    outdir.mkdir(parents=True, exist_ok=True)
    for old in outdir.glob("slide_*.png"):
        old.unlink()
    sorted_files = sorted(src_files, key=natural_key)
    for index, src in enumerate(sorted_files, 1):
        with Image.open(src) as img:
            rgb = img.convert("RGB")
            if rgb.size != (width, height):
                src_ratio = rgb.width / max(1, rgb.height)
                dst_ratio = width / max(1, height)
                if abs(src_ratio - dst_ratio) <= 0.02:
                    out_img = rgb.resize((width, height), Image.Resampling.LANCZOS)
                else:
                    rgb.thumbnail((width, height), Image.Resampling.LANCZOS)
                    out_img = Image.new("RGB", (width, height), "white")
                    out_img.paste(rgb, ((width - rgb.width) // 2, (height - rgb.height) // 2))
            else:
                out_img = rgb
            out_img.save(outdir / f"slide_{index:02d}.png", format="PNG")
    return len(sorted_files)


def pdf_to_pngs(pdf_path: Path, raw_dir: Path, width: int, height: int) -> list[Path]:
    raw_dir.mkdir(parents=True, exist_ok=True)

    pdftoppm = shutil.which("pdftoppm")
    if pdftoppm:
        subprocess.run(
            [pdftoppm, "-png", "-r", "150", str(pdf_path), str(raw_dir / "page")],
            check=True,
        )
        files = sorted(raw_dir.glob("page*.png"), key=natural_key)
        if files:
            return files

    gs = shutil.which("gs")
    if gs:
        subprocess.run(
            [
                gs,
                "-dSAFER",
                "-dBATCH",
                "-dNOPAUSE",
                "-dQUIET",
                "-sDEVICE=png16m",
                "-r150",
                f"-sOutputFile={raw_dir / 'page_%03d.png'}",
                str(pdf_path),
            ],
            check=True,
        )
        files = sorted(raw_dir.glob("page_*.png"), key=natural_key)
        if files:
            return files

    try:
        import fitz  # type: ignore

        doc = fitz.open(str(pdf_path))
        files: list[Path] = []
        for idx, page in enumerate(doc, 1):
            zoom_x = width / max(1.0, page.rect.width)
            zoom_y = height / max(1.0, page.rect.height)
            scale = max(zoom_x, zoom_y)
            pix = page.get_pixmap(matrix=fitz.Matrix(scale, scale), alpha=False)
            out_file = raw_dir / f"page_{idx:03d}.png"
            pix.save(str(out_file))
            files.append(out_file)
        if files:
            return files
    except ImportError:
        pass

    if sys.platform == "darwin" and shutil.which("swift"):
        swift_script = raw_dir / "_render_pdf.swift"
        swift_script.write_text(MACOS_SWIFT_PDF_RENDER, encoding="utf-8")
        subprocess.run(
            ["swift", str(swift_script), str(pdf_path), str(raw_dir), str(width), str(height)],
            check=True,
        )
        files = sorted(raw_dir.glob("page_*.png"), key=natural_key)
        if files:
            return files

    raise SystemExit(
        "已生成 PDF，但未找到可用的 PDF 转 PNG 工具。\n"
        "请安装任意一项：brew install poppler（提供 pdftoppm）或 brew install ghostscript（提供 gs）或 pip install PyMuPDF。"
    )


def export_windows(pptx: Path, outdir: Path, width: int, height: int) -> None:
    fd, ps1 = tempfile.mkstemp(suffix=".ps1")
    with os.fdopen(fd, "w", encoding="ascii") as f:
        f.write(WINDOWS_PS)
    try:
        subprocess.run(
            ["powershell", "-NoProfile", "-File", ps1, str(pptx), str(outdir), str(width), str(height)],
            check=True,
        )
    finally:
        os.unlink(ps1)


def export_with_libreoffice(soffice: str, pptx: Path, outdir: Path, width: int, height: int) -> int:
    with tempfile.TemporaryDirectory(prefix="wut-preview-lo-") as tmp:
        tmp_path = Path(tmp)
        profile_uri = (tmp_path / "lo_profile").as_uri()
        subprocess.run(
            [
                soffice,
                f"-env:UserInstallation={profile_uri}",
                "--headless",
                "--nologo",
                "--nofirststartwizard",
                "--convert-to",
                "pdf",
                "--outdir",
                str(tmp_path),
                str(pptx),
            ],
            check=True,
        )
        pdfs = list(tmp_path.glob("*.pdf"))
        if not pdfs:
            raise RuntimeError("LibreOffice 未输出 PDF 文件")
        raw_pngs = pdf_to_pngs(pdfs[0], tmp_path / "pages", width, height)
        return normalize_pngs(raw_pngs, outdir, width, height)


def export_with_macos_powerpoint(pptx: Path, outdir: Path, width: int, height: int) -> int:
    with tempfile.TemporaryDirectory(prefix="wut-preview-ppt-") as tmp:
        tmp_path = Path(tmp)
        pdf_path = tmp_path / "deck.pdf"
        script_path = tmp_path / "export_ppt.applescript"
        script_path.write_text(MACOS_POWERPOINT_APPLESCRIPT, encoding="utf-8")
        subprocess.run(["osascript", str(script_path), str(pptx), str(pdf_path)], check=True)
        if not pdf_path.is_file():
            raise RuntimeError("Microsoft PowerPoint for Mac 未输出 PDF 文件")
        raw_pngs = pdf_to_pngs(pdf_path, tmp_path / "pages", width, height)
        return normalize_pngs(raw_pngs, outdir, width, height)


def export_with_macos_keynote(pptx: Path, outdir: Path, width: int, height: int) -> int:
    with tempfile.TemporaryDirectory(prefix="wut-preview-keynote-") as tmp:
        tmp_path = Path(tmp)
        export_dir = tmp_path / "slides"
        export_dir.mkdir(parents=True, exist_ok=True)
        script_path = tmp_path / "export_keynote.applescript"
        script_path.write_text(MACOS_KEYNOTE_APPLESCRIPT, encoding="utf-8")
        subprocess.run(["osascript", str(script_path), str(pptx), str(export_dir)], check=True)
        raw_pngs = list(export_dir.rglob("*.png"))
        return normalize_pngs(raw_pngs, outdir, width, height)


def export_macos(pptx: Path, outdir: Path, width: int, height: int, backend: str) -> str:
    soffice = find_soffice()
    has_ppt = Path("/Applications/Microsoft PowerPoint.app").exists()
    has_keynote = Path("/Applications/Keynote.app").exists()

    if backend == "libreoffice":
        if not soffice:
            raise SystemExit("未找到 LibreOffice（soffice），请先安装：brew install --cask libreoffice")
        count = export_with_libreoffice(soffice, pptx, outdir, width, height)
        return f"LibreOffice ({count} 页)"

    if backend == "powerpoint":
        if not has_ppt:
            raise SystemExit("未找到 /Applications/Microsoft PowerPoint.app")
        count = export_with_macos_powerpoint(pptx, outdir, width, height)
        return f"Microsoft PowerPoint for Mac ({count} 页)"

    if backend == "keynote":
        if not has_keynote:
            raise SystemExit("未找到 /Applications/Keynote.app")
        count = export_with_macos_keynote(pptx, outdir, width, height)
        return f"Keynote ({count} 页)"

    if soffice:
        count = export_with_libreoffice(soffice, pptx, outdir, width, height)
        return f"LibreOffice ({count} 页)"
    if has_ppt:
        count = export_with_macos_powerpoint(pptx, outdir, width, height)
        return f"Microsoft PowerPoint for Mac ({count} 页)"
    if has_keynote:
        count = export_with_macos_keynote(pptx, outdir, width, height)
        return f"Keynote ({count} 页)"

    raise SystemExit(
        "macOS 未检测到可用的 PPTX 渲染引擎。\n"
        "请安装以下任意一种后重试：\n"
        "  1. LibreOffice（推荐，无头批量渲染）：brew install --cask libreoffice\n"
        "  2. Microsoft PowerPoint for Mac（/Applications/Microsoft PowerPoint.app）\n"
        "  3. Apple Keynote（App Store 安装，/Applications/Keynote.app）"
    )


def main() -> None:
    parser = argparse.ArgumentParser(
        description="把 PPTX 每页导出为 PNG（支持 Windows PowerPoint / macOS LibreOffice·PowerPoint·Keynote / Linux LibreOffice）"
    )
    parser.add_argument("pptx", help="输入 PPTX 文件路径")
    parser.add_argument("outdir", nargs="?", default="_preview", help="预览 PNG 输出目录（默认 ./_preview）")
    parser.add_argument("width", nargs="?", type=int, default=1280, help="导出宽度（默认 1280）")
    parser.add_argument("height", nargs="?", type=int, default=720, help="导出高度（默认 720）")
    parser.add_argument(
        "--backend",
        choices=("auto", "libreoffice", "powerpoint", "keynote"),
        default=os.environ.get("WUT_PREVIEW_BACKEND", "auto"),
        help="macOS 下指定渲染后端（默认 auto）",
    )
    args = parser.parse_args()

    pptx = Path(args.pptx).resolve()
    outdir = Path(args.outdir).resolve()
    if not pptx.is_file():
        print(f"文件不存在: {pptx}")
        sys.exit(2)

    if sys.platform == "win32":
        export_windows(pptx, outdir, args.width, args.height)
        backend_label = "Windows PowerPoint COM"
    elif sys.platform == "darwin":
        backend_label = export_macos(pptx, outdir, args.width, args.height, args.backend)
    else:
        soffice = find_soffice()
        if not soffice:
            raise SystemExit("未找到 LibreOffice（soffice），请安装 LibreOffice 后重试。")
        count = export_with_libreoffice(soffice, pptx, outdir, args.width, args.height)
        backend_label = f"LibreOffice ({count} 页)"

    print(f"OK 已通过 {backend_label} 导出到 {outdir}（逐页检查：字号/密度/引导/空白/占位符）")


if __name__ == "__main__":
    main()
