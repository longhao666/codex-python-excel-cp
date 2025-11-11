#!/usr/bin/env python3
"""
批量把本地图片按顺序写入 Excel 单个工作表，并把每页缩放到指定厘米。

示例：
    python image_excel_export.py ./photos output.xlsx --width-cm 8 --height-cm 6
"""
from __future__ import annotations

import argparse
import math
import sys
from pathlib import Path
from typing import Iterable, List

from PIL import Image as PILImage
from openpyxl import Workbook
from openpyxl.drawing.image import Image as XLImage
from openpyxl.worksheet.pagebreak import Break
SUPPORTED_SUFFIXES = {".png", ".jpg", ".jpeg", ".bmp", ".gif", ".tif", ".tiff"}
DEFAULT_CM = 10.0
DEFAULT_DPI = 96.0
BASE_ROW_HEIGHT_PT = 15.0
ROW_GAP = 4


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="把目录中的图片按顺序导出到 Excel 单个工作表，分页一图并缩放到指定厘米（保持原始纵横比）。",
    )
    parser.add_argument(
        "source",
        type=Path,
        help="包含图片的本地目录（不递归）。",
    )
    parser.add_argument(
        "output",
        type=Path,
        help="要生成的 .xlsx 文件路径。",
    )
    parser.add_argument(
        "--width-cm",
        type=float,
        default=DEFAULT_CM,
        help=f"目标宽度（厘米），默认 {DEFAULT_CM}cm。",
    )
    parser.add_argument(
        "--height-cm",
        type=float,
        default=DEFAULT_CM,
        help=f"目标高度（厘米），默认 {DEFAULT_CM}cm。",
    )
    parser.add_argument(
        "--dpi",
        type=float,
        default=DEFAULT_DPI,
        help=f"厘米转像素使用的 DPI，默认 {DEFAULT_DPI}。修改可匹配打印设置。",
    )
    return parser.parse_args()


def gather_images(directory: Path) -> List[Path]:
    if not directory.exists():
        raise FileNotFoundError(f"目录不存在: {directory}")
    if not directory.is_dir():
        raise NotADirectoryError(f"需要目录路径: {directory}")

    files = [
        path
        for path in directory.iterdir()
        if path.is_file() and path.suffix.lower() in SUPPORTED_SUFFIXES
    ]
    files.sort(key=lambda path: path.name.lower())
    if not files:
        raise FileNotFoundError(
            f"在 {directory} 中没有找到受支持的图片 ({', '.join(sorted(SUPPORTED_SUFFIXES))})",
        )
    return files


def cm_to_pixels(cm: float, dpi: float) -> int:
    return max(1, int(round(cm / 2.54 * dpi)))


def cm_to_points(cm: float) -> float:
    return cm / 2.54 * 72.0


def pixels_to_cm(px: int, dpi: float) -> float:
    return px / dpi * 2.54


def px_to_column_width(px: int) -> float:
    # Excel 大致以 7px 为 1 列宽字符，这里取近似，足以覆盖图片。
    return round(px / 7.0, 2)


def calculate_scaled_dimensions(image_path: Path, max_width_px: int, max_height_px: int) -> tuple[int, int]:
    with PILImage.open(image_path) as pil_image:
        orig_width, orig_height = pil_image.size

    if orig_width <= 0 or orig_height <= 0:
        raise ValueError(f"无法确定图片尺寸: {image_path}")

    scale = min(max_width_px / orig_width, max_height_px / orig_height)
    if scale <= 0:
        raise ValueError("计算得到的缩放比例无效。")

    scaled_width = max(1, int(round(orig_width * scale)))
    scaled_height = max(1, int(round(orig_height * scale)))
    return min(scaled_width, max_width_px), min(scaled_height, max_height_px)


def rows_needed(height_cm: float) -> int:
    height_points = cm_to_points(height_cm)
    consumed_rows = max(1, int(math.ceil(height_points / BASE_ROW_HEIGHT_PT)))
    return consumed_rows + ROW_GAP


def add_image_block(
    sheet,
    image_path: Path,
    width_px: int,
    height_px: int,
    width_cm: float,
    height_cm: float,
    start_row: int,
    index: int,
    total_images: int,
) -> int:
    img = XLImage(str(image_path))
    img.width = width_px
    img.height = height_px

    anchor = f"A{start_row}"
    sheet.add_image(img, anchor)
    sheet.row_dimensions[start_row].height = cm_to_points(height_cm) + 10

    next_row = start_row + rows_needed(height_cm)
    if index < total_images:
        sheet.row_breaks.append(Break(id=next_row - 1))
    return next_row


def build_workbook(images: Iterable[Path], width_cm: float, height_cm: float, dpi: float) -> Workbook:
    max_width_px = cm_to_pixels(width_cm, dpi)
    max_height_px = cm_to_pixels(height_cm, dpi)

    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Images"
    sheet.column_dimensions["A"].width = px_to_column_width(max_width_px)
    orientation = "landscape" if width_cm >= height_cm else "portrait"
    sheet.page_setup.orientation = orientation
    sheet.page_setup.fitToWidth = 1
    sheet.page_setup.fitToHeight = 0

    image_list = list(images)
    current_row = 1
    for idx, image_path in enumerate(image_list, start=1):
        scaled_width_px, scaled_height_px = calculate_scaled_dimensions(
            image_path,
            max_width_px,
            max_height_px,
        )
        scaled_width_cm = pixels_to_cm(scaled_width_px, dpi)
        scaled_height_cm = pixels_to_cm(scaled_height_px, dpi)
        current_row = add_image_block(
            sheet,
            image_path,
            scaled_width_px,
            scaled_height_px,
            scaled_width_cm,
            scaled_height_cm,
            current_row,
            idx,
            len(image_list),
        )
    return workbook


def validate_dimensions(width_cm: float, height_cm: float, dpi: float) -> None:
    if width_cm <= 0 or height_cm <= 0:
        raise ValueError("宽度和高度必须大于 0。")
    if dpi <= 0:
        raise ValueError("DPI 必须大于 0。")


def main() -> None:
    args = parse_args()
    try:
        validate_dimensions(args.width_cm, args.height_cm, args.dpi)
        images = gather_images(args.source)
        workbook = build_workbook(images, args.width_cm, args.height_cm, args.dpi)
        args.output.parent.mkdir(parents=True, exist_ok=True)
        workbook.save(args.output)
        print(f"已写入 {len(images)} 张图片到 {args.output}")
    except Exception as exc:  # noqa: BLE001 - 直接向用户回显即可
        print(f"错误: {exc}", file=sys.stderr)
        sys.exit(1)


if __name__ == "__main__":
    main()
