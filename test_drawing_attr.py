#!/usr/bin/env python3
"""测试openpyxl的Image对象属性"""

from openpyxl.drawing.image import Image as XLImage
from pathlib import Path

# 测试image对象有哪些属性
test_image = Path("./iamge")
if test_image.exists():
    # 获取第一张图片
    image_files = list(test_image.glob("*.jpg"))
    if image_files:
        img_path = image_files[0]
        print(f"测试图片: {img_path}")

        img = XLImage(str(img_path))

        print(f"\nImage对象属性:")
        print(f"  - width: {hasattr(img, 'width')}")
        print(f"  - height: {hasattr(img, 'height')}")
        print(f"  - _size: {hasattr(img, '_size')}")
        print(f"  - anchor: {hasattr(img, 'anchor')}")
        print(f"  - drawing: {hasattr(img, 'drawing')}")

        if hasattr(img, 'drawing'):
            print(f"\n drawing对象: {img.drawing}")
            print(f" drawing属性: {dir(img.drawing)}")
        else:
            print(f"\n img对象的所有属性:")
            attrs = [attr for attr in dir(img) if not attr.startswith('_')]
            for attr in attrs[:20]:  # 只显示前20个
                print(f"  - {attr}")
