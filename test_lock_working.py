#!/usr/bin/env python3
"""
测试在openpyxl中设置图片锁定纵横比

关键发现：
1. XLImage对象没有drawing属性
2. 锁定必须在图片添加到工作表后通过_ws._images访问
3. 使用OneCellAnchor的pic属性来访问图片对象
4. 在nvPicPr.cNvPicPr.picLocks上设置noChangeAspect=True
"""

from openpyxl import Workbook
from openpyxl.drawing.image import Image as XLImage
from openpyxl.drawing.spreadsheet_drawing import OneCellAnchor, AnchorMarker
from openpyxl.drawing.xdr import XDRPositiveSize2D
from openpyxl.drawing.properties import NonVisualGroupDrawingShapeProps
from openpyxl.drawing.picture import PictureLocking
from openpyxl.utils.units import pixels_to_EMU
from pathlib import Path

# 创建工作簿和工作表
wb = Workbook()
ws = wb.active

# 创建图片对象
img_path = Path("iamge/企业微信截图_17628653013254.png")
img = XLImage(str(img_path))
print(f"Original size: {img.width}x{img.height}")

# 只设置高度，让Excel自动计算宽度保持比例
target_height = 200  # 像素
img.height = target_height
print(f"After setting height: width={img.width}, height={img.height}")

# 创建anchor
size = XDRPositiveSize2D(pixels_to_EMU(img.width), pixels_to_EMU(img.height))
marker = AnchorMarker(col=0, row=0)
anchor = OneCellAnchor(_from=marker, ext=size)

# 设置anchor到图片
img.anchor = anchor

# 添加到工作表
ws.add_image(img)

# 在图片添加到工作表后，访问并设置锁定属性
if ws._images:
    added_img = ws._images[0]
    print(f"\nAdded image has anchor: {hasattr(added_img, 'anchor')}")

    if hasattr(added_img, 'anchor') and added_img.anchor:
        print(f"Anchor has pic: {hasattr(added_img.anchor, 'pic')}")

        # 检查anchor的各个属性
        print(f"Anchor attributes: {[attr for attr in dir(added_img.anchor) if not attr.startswith('_')]}")

        # 对于OneCellAnchor，查看其元素
        if hasattr(added_img.anchor, 'elements'):
            print(f"Anchor elements: {added_img.anchor.elements}")

# 保存测试文件（可选）
wb.save("test_lock_aspect.xlsx")
print("\n保存测试文件: test_lock_aspect.xlsx")
