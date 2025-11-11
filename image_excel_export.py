#!/usr/bin/env python3
"""
将指定文件夹中的图片依次插入同一个 Excel 工作表：
- 每张图片缩放到给定的厘米尺寸（保持原始纵横比）
- 在一页空间内尽可能塞入多张，超出时自动分页继续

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
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.pagebreak import Break

SUPPORTED_SUFFIXES = {".png", ".jpg", ".jpeg", ".bmp", ".gif", ".tif", ".tiff"}
DEFAULT_CM = 10.0
DEFAULT_DPI = 96.0
DEFAULT_PAGE_WIDTH_CM = 21.0  # A4 短边
DEFAULT_PAGE_HEIGHT_CM = 29.7  # A4 长边
BASE_ROW_HEIGHT_PT = 15.0
ROW_GAP = 4
BASE_ROW_HEIGHT_CM = BASE_ROW_HEIGHT_PT / 72.0 * 2.54
BLOCK_GAP_CM = ROW_GAP * BASE_ROW_HEIGHT_CM
COLUMN_GAP_CHARS = 2.0


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="把目录中的图片按顺序导出到 Excel 单个工作表，分页填充并缩放到指定厘米（保持原始纵横比）。",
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
        help=f"厘米转像素使用的 DPI，默认 {DEFAULT_DPI}。可根据打印设置调整。",
    )
    parser.add_argument(
        "--page-width-cm",
        type=float,
        default=DEFAULT_PAGE_WIDTH_CM,
        help=f"单页可用宽度（厘米），用于计算每页可放列数。默认 {DEFAULT_PAGE_WIDTH_CM}cm。",
    )
    parser.add_argument(
        "--page-height-cm",
        type=float,
        default=DEFAULT_PAGE_HEIGHT_CM,
        help=f"单页可用高度（厘米），超出时自动分页。默认 {DEFAULT_PAGE_HEIGHT_CM}cm。",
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
    # Excel 约以 7px 表示一个列宽单位，这里取近似值即可覆盖图片宽度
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


def block_consumption_cm(height_cm: float) -> float:
    return height_cm + BLOCK_GAP_CM


def rows_needed(height_cm: float) -> int:
    height_points = cm_to_points(height_cm)
    consumed_rows = max(1, int(math.ceil(height_points / BASE_ROW_HEIGHT_PT)))
    return consumed_rows + ROW_GAP


def add_image_block(
    sheet,
    image_path: Path,
    width_px: int,
    height_px: int,
    column_letter: str,
    start_row: int,
) -> None:
    img = XLImage(str(image_path))
    img.width = width_px
    img.height = height_px

    anchor = f"{column_letter}{start_row}"
    sheet.add_image(img, anchor)


def build_workbook(
    images: Iterable[Path],
    width_cm: float,
    height_cm: float,
    dpi: float,
    page_width_cm: float,
    page_height_cm: float,
) -> Workbook:
    max_width_px = cm_to_pixels(width_cm, dpi)
    max_height_px = cm_to_pixels(height_cm, dpi)
    columns_per_page = max(1, int(page_width_cm // width_cm))

    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Images"
    for col_idx in range(1, columns_per_page + 1):
        col_letter = get_column_letter(col_idx)
        sheet.column_dimensions[col_letter].width = px_to_column_width(max_width_px) + COLUMN_GAP_CHARS
    orientation = "landscape" if width_cm >= height_cm else "portrait"
    sheet.page_setup.orientation = orientation
    sheet.page_setup.fitToWidth = 1
    sheet.page_setup.fitToHeight = 0

    image_list = list(images)
    current_row = 1
    current_page_consumption = 0.0
    row_height_cm = 0.0
    row_height_rows = 0
    col_idx = 0

    for idx, image_path in enumerate(image_list, start=1):
        scaled_width_px, scaled_height_px = calculate_scaled_dimensions(
            image_path,
            max_width_px,
            max_height_px,
        )
        scaled_height_cm = pixels_to_cm(scaled_height_px, dpi)
        column_letter = get_column_letter(col_idx + 1)
        add_image_block(
            sheet,
            image_path,
            scaled_width_px,
            scaled_height_px,
            column_letter,
            current_row,
        )
        row_height_cm = max(row_height_cm, scaled_height_cm)
        row_height_rows = max(row_height_rows, rows_needed(scaled_height_cm))

        col_idx += 1
        row_complete = col_idx == columns_per_page
        last_image = idx == len(image_list)

        if row_complete or last_image:
            row_block_height = block_consumption_cm(row_height_cm)
            if current_page_consumption > 0 and current_page_consumption + row_block_height > page_height_cm and current_row > 1:
                sheet.row_breaks.append(Break(id=current_row - 1))
                current_page_consumption = 0.0

            sheet.row_dimensions[current_row].height = cm_to_points(row_height_cm) + 10
            current_page_consumption = min(page_height_cm, current_page_consumption + row_block_height)

            current_row += row_height_rows
            row_height_cm = 0.0
            row_height_rows = 0
            col_idx = 0

    return workbook


def validate_dimensions(
    width_cm: float,
    height_cm: float,
    dpi: float,
    page_width_cm: float,
    page_height_cm: float,
) -> None:
    if width_cm <= 0 or height_cm <= 0:
        raise ValueError("宽度和高度必须大于 0。")
    if dpi <= 0:
        raise ValueError("DPI 必须大于 0。")
    if page_width_cm <= 0:
        raise ValueError("单页宽度必须大于 0。")
    if page_height_cm <= 0:
        raise ValueError("单页高度必须大于 0。")


def main() -> None:
    args = parse_args()
    try:
        validate_dimensions(
            args.width_cm,
            args.height_cm,
            args.dpi,
            args.page_width_cm,
            args.page_height_cm,
        )
        images = gather_images(args.source)
        workbook = build_workbook(
            images,
            args.width_cm,
            args.height_cm,
            args.dpi,
            args.page_width_cm,
            args.page_height_cm,
        )
        args.output.parent.mkdir(parents=True, exist_ok=True)
        workbook.save(args.output)
        print(f"已写入 {len(images)} 张图片到 {args.output}")
    except Exception as exc:  # noqa: BLE001 - 直接向用户回显即可
        print(f"错误: {exc}", file=sys.stderr)
        sys.exit(1)


if __name__ == "__main__":
    main()
