from openpyxl import Workbook
from openpyxl.drawing.image import Image as XLImage
from openpyxl.drawing.spreadsheet_drawing import OneCellAnchor, AnchorMarker
from openpyxl.drawing.xdr import XDRPositiveSize2D
from openpyxl.drawing.properties import GroupLocking
from openpyxl.utils.units import pixels_to_EMU
from pathlib import Path
import sys

try:
    # 创建工作簿
    wb = Workbook()
    ws = wb.active

    # 使用Anchor方式添加图片
    img_path = Path("iamge/企业微信截图_17628653013254.png")
    img = XLImage(str(img_path))
    img.height = 200

    # 创建带有锁定属性的anchor
    size = XDRPositiveSize2D(pixels_to_EMU(img.width), pixels_to_EMU(img.height))
    marker = AnchorMarker(col=0, row=0)
    anchor = OneCellAnchor(_from=marker, ext=size)

    # 尝试在anchor上设置锁定
    print("尝试在anchor上设置锁定属性...")
    print(f"anchor属性: {[attr for attr in dir(anchor) if not attr.startswith('_')]}")

    # 设置图片的anchor
    img.anchor = anchor

    # 添加到工作表
    ws.add_image(img)

    print("\n添加到工作表后:")
    if ws._images:
        added_img = ws._images[0]
        print(f"图片anchor: {added_img.anchor}")
        print(f"anchor的图形属性: {[attr for attr in dir(added_img.anchor) if not attr.startswith('_')]}")

        # 检查是否有locks属性
        if hasattr(added_img.anchor, 'graphicFrameLocks'):
            print(f"有graphicFrameLocks: {added_img.anchor.graphicFrameLocks}")
        else:
            print("没有graphicFrameLocks属性")

except Exception as e:
    print(f"Error: {e}", file=sys.stderr)
    import traceback
    traceback.print_exc()
    sys.exit(1)
