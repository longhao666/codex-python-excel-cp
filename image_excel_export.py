


#!/usr/bin/env python3
"""
将指定文件夹中的图片依次插入同一个 Excel 工作表：
- 每张图片缩放到给定的厘米尺寸（首先锁定纵横比，高度优先）
- 在一页空间内尽可能塞入多张，超出时自动分页继续
- 当同时提供宽度和高度时，优先使用高度进行缩放

示例：
    python image_excel_export.py ./photos output.xlsx --width-cm 8 --height-cm 6
    python image_excel_export.py ./photos output.xlsx --height-cm 6  # 仅高度约束
    python image_excel_export.py ./photos output.xlsx --width-cm 10  # 仅宽度约束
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
from openpyxl.drawing.spreadsheet_drawing import (
    AnchorMarker,
    OneCellAnchor,
    cm_to_EMU,
    pixels_to_EMU,
)
from openpyxl.drawing.xdr import XDRPositiveSize2D
from openpyxl.worksheet.pagebreak import Break

SUPPORTED_SUFFIXES = {".png", ".jpg", ".jpeg", ".bmp", ".gif", ".tif", ".tiff"}
DEFAULT_CM = 10.0
DEFAULT_DPI = 96.0
DEFAULT_PAGE_WIDTH_CM = 21.0  # A4 ??
DEFAULT_PAGE_HEIGHT_CM = 29.7  # A4 ??
DEFAULT_VERTICAL_SPACING_CM = 0.2
DEFAULT_HORIZONTAL_SPACING_CM = 0.2
BASE_ROW_HEIGHT_PT = 15.0
BASE_ROW_HEIGHT_CM = BASE_ROW_HEIGHT_PT / 72.0 * 2.54
DEFAULT_COLUMN_WIDTH_PX = 64.0  # Excel ?? 8.43 ?? ?64px
DEFAULT_COLUMN_WIDTH_CM = DEFAULT_COLUMN_WIDTH_PX / DEFAULT_DPI * 2.54
DEFAULT_COLUMN_WIDTH_PX = 64.0  # Excel ?? 8.43 ?? ?64px


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="将图片批量导出到Excel工作表，支持纵横比锁定和高度优先缩放",
    )
    parser.add_argument(
        "source",
        type=Path,
        help="包含图片的源目录路径",
    )
    parser.add_argument(
        "output",
        type=Path,
        help="输出Excel文件路径 (.xlsx)",
    )
    parser.add_argument(
        "--width-cm",
        type=float,
        default=DEFAULT_CM,
        help=f"目标图片宽度，单位厘米 (默认: {DEFAULT_CM}cm)。当同时指定宽度和高度时，优先使用高度",
    )
    parser.add_argument(
        "--height-cm",
        type=float,
        default=DEFAULT_CM,
        help=f"目标图片高度，单位厘米 (默认: {DEFAULT_CM}cm)。当同时指定宽度和高度时，优先使用此约束",
    )
    parser.add_argument(
        "--dpi",
        type=float,
        default=DEFAULT_DPI,
        help=f"???????? DPI??? {DEFAULT_DPI}???????????",
    )
    parser.add_argument(
        "--page-width-cm",
        type=float,
        default=DEFAULT_PAGE_WIDTH_CM,
        help=f"????????????????? 0?????????????????? {DEFAULT_PAGE_WIDTH_CM}cm?",
    )
    parser.add_argument(
        "--page-height-cm",
        type=float,
        default=DEFAULT_PAGE_HEIGHT_CM,
        help=f"????????????????? 0???????????? {DEFAULT_PAGE_HEIGHT_CM}cm?",
    )
    parser.add_argument(
        "--horizontal-spacing-cm",
        type=float,
        default=DEFAULT_HORIZONTAL_SPACING_CM,
        help=f"??????????????????????? {DEFAULT_HORIZONTAL_SPACING_CM}cm?",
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


def pixels_to_cm(px: int, dpi: float) -> float:
    return px / dpi * 2.54


def calculate_scaled_dimensions(image_path: Path, target_width_cm: float, target_height_cm: float, dpi: float) -> tuple[int, int]:
    """
    计算图片缩放尺寸，首先锁定纵横比，然后应用尺寸约束。

    当同时提供宽度和高度时，优先使用高度作为约束。
    保持原始纵横比不变。

    Args:
        image_path: 图片文件路径
        target_width_cm: 目标宽度（厘米），0表示无约束
        target_height_cm: 目标高度（厘米），0表示无约束
        dpi: 每英寸像素数

    Returns:
        tuple[int, int]: 缩放后的宽度和高度（像素）
    """
    with PILImage.open(image_path) as pil_image:
        orig_width, orig_height = pil_image.size

    if orig_width <= 0 or orig_height <= 0:
        raise ValueError(f"无法确定图片尺寸: {image_path}")

    # 计算原始纵横比
    aspect_ratio = orig_width / orig_height

    # 将目标尺寸转换为像素
    target_width_px = cm_to_pixels(target_width_cm, dpi) if target_width_cm > 0 else 0
    target_height_px = cm_to_pixels(target_height_cm, dpi) if target_height_cm > 0 else 0

    # 确定主要约束（当同时提供时优先高度）
    if target_height_cm > 0:
        # 使用高度作为主要约束
        scaled_height_px = min(target_height_px, orig_height)
        scaled_width_px = int(round(scaled_height_px * aspect_ratio))

        # 如果提供了宽度约束，则进行验证
        if target_width_cm > 0 and scaled_width_px > target_width_px:
            # 缩放到适合宽度约束
            scaled_width_px = target_width_px
            scaled_height_px = int(round(scaled_width_px / aspect_ratio))

    elif target_width_cm > 0:
        # 使用宽度作为主要约束
        scaled_width_px = min(target_width_px, orig_width)
        scaled_height_px = int(round(scaled_width_px / aspect_ratio))

    else:
        # 未提供约束，使用原始尺寸
        scaled_width_px, scaled_height_px = orig_width, orig_height

    return max(1, scaled_width_px), max(1, scaled_height_px)


def rows_for_height(height_cm: float) -> int:
    return max(1, int(math.ceil(height_cm / BASE_ROW_HEIGHT_CM)))


def rows_for_spacing(spacing_cm: float = DEFAULT_VERTICAL_SPACING_CM) -> int:
    if spacing_cm <= 0:
        return 0
    return max(1, int(math.ceil(spacing_cm / BASE_ROW_HEIGHT_CM)))


def column_index_and_offset(x_cm: float) -> tuple[int, float]:
    if x_cm <= 0:
        return 0, 0.0
    col_index = int(x_cm // DEFAULT_COLUMN_WIDTH_CM)
    offset_cm = x_cm - col_index * DEFAULT_COLUMN_WIDTH_CM
    return col_index, offset_cm


def add_image_with_offset(
    sheet,
    image_path: Path,
    target_width_cm: float,
    target_height_cm: float,
    row_index: int,
    x_cm: float,
    dpi: float,
) -> None:
    """
    使用Excel的图片工具功能插入图片：
    1. 先启用锁定纵横比
    2. 只设置一个维度（高度优先）
    3. 让Excel自动保持比例
    """
    img = XLImage(str(image_path))

    # 第一步：启用Excel的锁定纵横比功能
    img.drawing.lockAspectRatio = True
    img.drawing.lockDrawing = True

    # 第二步：只设置一个维度，让Excel自动保持比例
    # 优先使用高度约束，如果没有高度约束则使用宽度
    if target_height_cm > 0:
        # 只设置高度，宽度由Excel自动计算保持比例
        img.height = cm_to_pixels(target_height_cm, dpi)
        # 不设置宽度，保持原始比例
    elif target_width_cm > 0:
        # 只设置宽度，高度由Excel自动计算保持比例
        img.width = cm_to_pixels(target_width_cm, dpi)
        # 不设置高度，保持原始比例
    else:
        # 如果没有指定尺寸，保持原始大小
        pass

    # 第三步：定位图片（使用原始尺寸计算位置）
    col_index, col_offset_cm = column_index_and_offset(x_cm)
    anchor = OneCellAnchor(
        _from=AnchorMarker(
            col=col_index,
            colOff=int(round(cm_to_EMU(col_offset_cm))),
            row=max(0, row_index - 1),
            rowOff=0,
        ),
        ext=XDRPositiveSize2D(
            pixels_to_EMU(img.width if hasattr(img, 'width') and img.width else img._size[0]),
            pixels_to_EMU(img.height if hasattr(img, 'height') and img.height else img._size[1]),
        ),
    )
    img.anchor = anchor
    sheet.add_image(img)


def build_workbook(
    images: Iterable[Path],
    width_cm: float,
    height_cm: float,
    dpi: float,
    page_width_cm: float,
    page_height_cm: float,
    vertical_spacing_cm: float = DEFAULT_VERTICAL_SPACING_CM,
    horizontal_spacing_cm: float = DEFAULT_HORIZONTAL_SPACING_CM,
) -> Workbook:
    max_width_px = cm_to_pixels(width_cm, dpi)
    max_height_px = cm_to_pixels(height_cm, dpi)
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Images"
    sheet.page_margins.top = 0
    sheet.page_margins.bottom = 0
    sheet.page_margins.left = 0
    sheet.page_margins.right = 0
    sheet.page_margins.header = 0
    sheet.page_margins.footer = 0
    sheet.page_setup.orientation = "portrait"
    sheet.page_setup.fitToWidth = 1
    sheet.page_setup.fitToHeight = 0

    image_list = list(images)
    current_row = 1
    current_page_consumption = 0.0
    row_height_cm = 0.0
    row_height_rows = 0
    row_width_consumption = 0.0
    images_in_row = 0
    row_spacing_rows = rows_for_spacing(vertical_spacing_cm)

    def finalize_row(has_more_images: bool) -> None:
        nonlocal current_row, row_height_cm, row_height_rows, current_page_consumption, row_width_consumption, images_in_row
        if row_height_cm <= 0:
            return
        spacing_to_apply_cm = vertical_spacing_cm if has_more_images else 0.0
        row_total_height = row_height_cm + spacing_to_apply_cm
        if (
            current_page_consumption > 0
            and current_page_consumption + row_total_height > page_height_cm
            and current_row > 1
        ):
            sheet.row_breaks.append(Break(id=current_row - 1))
            current_page_consumption = 0.0
            spacing_to_apply_cm = 0.0
            row_total_height = row_height_cm
        current_page_consumption = min(page_height_cm, current_page_consumption + row_total_height)
        spacing_rows_to_apply = row_spacing_rows if spacing_to_apply_cm else 0
        current_row += row_height_rows + spacing_rows_to_apply
        row_height_cm = 0.0
        row_height_rows = 0
        row_width_consumption = 0.0
        images_in_row = 0

    for idx, image_path in enumerate(image_list, start=1):
        # 使用目标尺寸作为布局参考（让Excel处理实际缩放）
        target_width_cm = width_cm if width_cm > 0 else DEFAULT_CM
        target_height_cm = height_cm if height_cm > 0 else DEFAULT_CM

        # 优先使用高度进行布局计算
        if height_cm > 0:
            layout_height_cm = target_height_cm
            layout_width_cm = target_height_cm  # 暂时按正方形估算，实际由Excel处理
        else:
            layout_width_cm = target_width_cm
            layout_height_cm = target_width_cm  # 暂时按正方形估算，实际由Excel处理

        # 计算布局位置
        required_width_cm = layout_width_cm if images_in_row == 0 else layout_width_cm + horizontal_spacing_cm
        if images_in_row > 0 and row_width_consumption + required_width_cm > page_width_cm:
            finalize_row(has_more_images=True)
            required_width_cm = layout_width_cm

        x_position_cm = row_width_consumption if images_in_row == 0 else row_width_consumption + horizontal_spacing_cm

        # 插入图片（让Excel处理实际尺寸）
        add_image_with_offset(
            sheet,
            image_path,
            width_cm,  # 原始参数传递
            height_cm,  # 原始参数传递
            current_row,
            x_position_cm,
            dpi,
        )

        # 更新布局状态（使用估算尺寸）
        row_height_cm = max(row_height_cm, layout_height_cm)
        row_height_rows = max(row_height_rows, rows_for_height(layout_height_cm))
        row_width_consumption = x_position_cm + layout_width_cm
        images_in_row += 1

        if idx == len(image_list):
            finalize_row(has_more_images=False)

    return workbook


def validate_dimensions(
    width_cm: float,
    height_cm: float,
    dpi: float,
    page_width_cm: float,
    page_height_cm: float,
    horizontal_spacing_cm: float = DEFAULT_HORIZONTAL_SPACING_CM,
) -> None:
    """
    验证输入参数的有效性，包括新纵横比锁定逻辑的验证。
    """
    # 基本参数验证
    if width_cm <= 0 or height_cm <= 0:
        raise ValueError("宽度和高度必须大于 0。")
    if dpi <= 0:
        raise ValueError("DPI 必须大于 0。")
    if page_width_cm <= 0:
        raise ValueError("page-width-cm 必须大于 0。")
    if page_height_cm <= 0:
        raise ValueError("page-height-cm 必须大于 0。")
    if horizontal_spacing_cm < 0:
        raise ValueError("horizontal-spacing-cm 不能为负数。")

    # 纵横比锁定特定的验证
    if width_cm > 0 and height_cm > 0:
        # 当同时提供宽度和高度时，验证纵横比是否合理
        if width_cm / height_cm > 10:  # 过于扁平的图像
            print(f"警告：图片纵横比过大 ({width_cm:.1f}:{height_cm:.1f})，将优先使用高度约束")
        if height_cm / width_cm > 10:  # 过于细长的图像
            print(f"警告：图片纵横比过高 ({height_cm:.1f}:{width_cm:.1f})，将优先使用高度约束")

    # 页面尺寸验证
    if page_width_cm < width_cm:
        raise ValueError("page-width-cm 小于图片宽度，请增大 page-width-cm 或减小 --width-cm。")
    if horizontal_spacing_cm > 0 and page_width_cm < width_cm + horizontal_spacing_cm:
        raise ValueError("page-width-cm 无法同时容纳图片宽度与指定的水平间距，请调整参数。")
    if page_height_cm < height_cm:
        raise ValueError("page-height-cm 小于图片高度，请增大 page-height-cm 或减小 --height-cm。")


def main() -> None:
    args = parse_args()
    try:
        validate_dimensions(
            args.width_cm,
            args.height_cm,
            args.dpi,
            args.page_width_cm,
            args.page_height_cm,
            horizontal_spacing_cm=args.horizontal_spacing_cm,
        )
        images = gather_images(args.source)
        workbook = build_workbook(
            images,
            args.width_cm,
            args.height_cm,
            args.dpi,
            args.page_width_cm,
            args.page_height_cm,
            horizontal_spacing_cm=args.horizontal_spacing_cm,
        )
        args.output.parent.mkdir(parents=True, exist_ok=True)
        workbook.save(args.output)
        print(f"Wrote {len(images)} images to {args.output}")
    except Exception as exc:  # noqa: BLE001 - 直接回显给用户即可
        print(f"Error: {exc}", file=sys.stderr)
        sys.exit(1)


if __name__ == "__main__":
    main()

