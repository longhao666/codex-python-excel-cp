#!/usr/bin/env python3
"""
验证Excel文件中图片的纵横比
"""
from openpyxl import load_workbook
from pathlib import Path
import sys


def verify_excel_aspect_ratio(excel_path: str):
    """验证Excel文件中图片的纵横比"""
    try:
        workbook = load_workbook(excel_path)
        sheet = workbook.active

        print(f"\n=== 验证文件: {excel_path} ===")

        if not sheet._images:
            print("未找到图片")
            return

        for i, image in enumerate(sheet._images):
            width = image.width
            height = image.height
            aspect_ratio = width / height if height > 0 else 0

            print(f"图片 {i+1}: {width}x{height} 像素, 纵横比: {aspect_ratio:.3f}")

        workbook.close()

    except Exception as e:
        print(f"验证失败: {e}")


if __name__ == "__main__":
    # 验证生成的文件
    test_files = [
        "test_aspect_ratio.xlsx",
        "test_height_only.xlsx",
        "test_width_only.xlsx"
    ]

    for file in test_files:
        if Path(file).exists():
            verify_excel_aspect_ratio(file)
        else:
            print(f"文件 {file} 不存在")