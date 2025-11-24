from openpyxl.drawing.image import Image as XLImage
from openpyxl.drawing.spreadsheet_drawing import OneCellAnchor, AnchorMarker
from openpyxl.drawing.xdr import XDRPositiveSize2D
from openpyxl.drawing.properties import NonVisualGroupDrawingShapeProps, GroupLocking
from openpyxl.utils.units import pixels_to_EMU
from pathlib import Path
import sys

try:
    # 测试图片
    img_path = Path("iamge/企业微信截图_17628653013254.png")
    img = XLImage(str(img_path))

    # 设置尺寸
    img.height = 200

    print("创建GroupLocking...")
    pic_locks = GroupLocking(noChangeAspect=True)
    print(f"GroupLocking: {pic_locks}")
    print(f"noChangeAspect: {pic_locks.noChangeAspect}")

    print("\n创建NonVisualGroupDrawingShapeProps...")
    nv_props = NonVisualGroupDrawingShapeProps()
    print(f"Props created: {nv_props}")

    # 如何应用锁定？
    print(f"\nimg对象: {img}")
    print(f"img属性: {[attr for attr in dir(img) if not attr.startswith('_')]}")

except Exception as e:
    print(f"Error: {e}", file=sys.stderr)
    import traceback
    traceback.print_exc()
    sys.exit(1)
