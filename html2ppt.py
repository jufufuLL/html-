#!/usr/bin/env python3
"""
HTML 转 PPT 工具
将 HTML 文件截图后嵌入 PowerPoint，支持单文件和批量转换。

用法:
  单文件:  python html2ppt.py input.html output.pptx
  批量:    python html2ppt.py *.html -o output_dir/
  指定宽度: python html2ppt.py input.html output.pptx --width 1920 --height 1080
"""

import argparse
import os
import sys
import tempfile
from pathlib import Path

from playwright.sync_api import sync_playwright
from pptx import Presentation
from pptx.util import Inches, Emu


# 默认 PPT 16:9 尺寸（英寸）
DEFAULT_WIDTH = 13.333
DEFAULT_HEIGHT = 7.5
# 默认截图分辨率
DEFAULT_PX_WIDTH = 1920
DEFAULT_PX_HEIGHT = 1080


def html_to_screenshot(html_path: str, output_png: str, px_width: int, px_height: int):
    """用 Playwright 无头浏览器截取 HTML 页面截图"""
    file_path = Path(html_path).resolve()
    url = file_path.as_uri()

    with sync_playwright() as p:
        browser = p.chromium.launch(headless=True)
        page = browser.new_page(viewport={"width": px_width, "height": px_height})
        page.goto(url, wait_until="networkidle")
        # 等待渲染完成
        page.wait_for_timeout(500)
        # 截取整个页面
        page.screenshot(path=output_png, full_page=True)
        browser.close()


def create_pptx(screenshot_png: str, output_pptx: str, ppt_width: float, ppt_height: float):
    """将截图嵌入 PPT"""
    prs = Presentation()
    # 设置 16:9 宽屏尺寸
    prs.slide_width = Emu(int(ppt_width * 914400))  # 1 英寸 = 914400 EMU
    prs.slide_height = Emu(int(ppt_height * 914400))

    # 使用空白布局
    blank_layout = prs.slide_layouts[6]  # 通常是空白布局
    slide = prs.slides.add_slide(blank_layout)

    # 计算图片尺寸，保持比例居中
    from PIL import Image
    img = Image.open(screenshot_png)
    img_w, img_h = img.size
    img_ratio = img_w / img_h
    ppt_ratio = ppt_width / ppt_height

    if img_ratio > ppt_ratio:
        # 图片更宽，以宽度为准
        pic_width = ppt_width
        pic_height = ppt_width / img_ratio
    else:
        # 图片更高，以高度为准
        pic_height = ppt_height
        pic_width = ppt_height * img_ratio

    # 居中放置
    left = (ppt_width - pic_width) / 2
    top = (ppt_height - pic_height) / 2

    slide.shapes.add_picture(
        screenshot_png,
        Inches(left), Inches(top),
        Inches(pic_width), Inches(pic_height)
    )

    prs.save(output_pptx)


def convert_file(html_path: str, output_path: str, px_width: int, px_height: int,
                 ppt_width: float, ppt_height: float):
    """转换单个 HTML 文件"""
    html_name = Path(html_path).stem
    print(f"  转换中: {html_path}")

    with tempfile.NamedTemporaryFile(suffix=".png", delete=False) as tmp:
        tmp_png = tmp.name

    try:
        # 截图
        html_to_screenshot(html_path, tmp_png, px_width, px_height)
        # 生成 PPT
        create_pptx(tmp_png, output_path, ppt_width, ppt_height)
        print(f"  完成: {output_path}")
    finally:
        if os.path.exists(tmp_png):
            os.unlink(tmp_png)


def main():
    parser = argparse.ArgumentParser(
        description="HTML 转 PPT 工具 — 将 HTML 截图嵌入 PowerPoint",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
示例:
  python html2ppt.py input.html output.pptx
  python html2ppt.py *.html -o output_dir/
  python html2ppt.py input.html output.pptx --width 1920 --height 1080
        """
    )
    parser.add_argument("input", nargs="+", help="HTML 文件路径，支持多个文件或通配符")
    parser.add_argument("-o", "--output", help="输出路径（单文件时为 .pptx 路径，批量时为目录）")
    parser.add_argument("--width", type=int, default=DEFAULT_PX_WIDTH, help=f"截图宽度像素（默认 {DEFAULT_PX_WIDTH}）")
    parser.add_argument("--height", type=int, default=DEFAULT_PX_HEIGHT, help=f"截图高度像素（默认 {DEFAULT_PX_HEIGHT}）")

    args = parser.parse_args()

    # 收集所有 HTML 文件
    html_files = []
    for pattern in args.input:
        p = Path(pattern)
        if p.is_dir():
            html_files.extend(sorted(p.glob("*.html")))
        elif p.is_file():
            html_files.append(p)
        else:
            # 尝试 glob 展开
            import glob
            html_files.extend(sorted(Path(f) for f in glob.glob(pattern) if f.endswith(".html")))

    if not html_files:
        print("错误: 未找到 HTML 文件")
        sys.exit(1)

    print(f"找到 {len(html_files)} 个 HTML 文件")

    # 确定输出路径
    if len(html_files) == 1 and not args.output:
        # 单文件：默认同名 .pptx
        output = str(html_files[0].with_suffix(".pptx"))
    elif args.output:
        out_path = Path(args.output)
        if len(html_files) == 1:
            # 单文件指定输出
            output = str(out_path)
        else:
            # 批量输出到目录
            out_path.mkdir(parents=True, exist_ok=True)
            output = None  # 后面逐个生成
    else:
        output = None

    # 逐个转换
    for i, html_file in enumerate(html_files):
        if output:
            out_file = output
        else:
            out_file = str(Path(args.output) / (html_file.stem + ".pptx"))

        convert_file(str(html_file), out_file, args.width, args.height,
                     DEFAULT_WIDTH, DEFAULT_HEIGHT)

    print(f"\n全部完成！共转换 {len(html_files)} 个文件")


if __name__ == "__main__":
    main()
