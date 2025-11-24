from openpyxl import Workbook
from openpyxl.drawing.image import Image as XLImage
from openpyxl.drawing.properties import GroupLocking
from pathlib import Path
import sys

try:
    # 创建工作簿
    wb = Workbook()
    ws = wb.active

    # 添加图片
    img_path = Path("iamge/企业微信截图_17628653013254.png")
    img = XLImage(str(img_path))
    img.height = 200

    # 添加到工作表
    ws.add_image(img, "A1")

    print("图片已添加到工作表")
    print(f"工作表中的图片数量: {len(ws._images) if hasattr(ws, '_images') else 'no _images'}")

    # 尝试访问工作表中的图片
    if hasattr(ws, '_images') and ws._images:
        added_img = ws._images[0]
        print(f"工作表中的图片对象: {added_img}")
        print(f"图片对象类型: {type(added_img)}")
        print(f"图片对象属性: {[attr for attr in dir(added_img) if not attr.startswith('_')]}")

        # 尝试从工作表图片对象中访问drawing
        if hasattr(added_img, 'drawing'):
            print(f"有drawing属性: {added_img.drawing}")
        else:
            print("工作表中的图片对象也没有drawing属性")

except Exception as e:
    print(f"Error: {e}", file=sys.stderr)
    import traceback
    traceback.print_exc()
    sys.exit(1)
