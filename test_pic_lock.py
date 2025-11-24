from openpyxl import Workbook
from openpyxl.drawing.image import Image as XLImage
from openpyxl.drawing.spreadsheet_drawing import OneCellAnchor, AnchorMarker
from openpyxl.drawing.xdr import XDRPositiveSize2D
from openpyxl.drawing.picture import Picture
from openpyxl.drawing.properties import NonVisualGroupDrawingShapeProps
from openpyxl.utils.units import pixels_to_EMU
from pathlib import Path
import sys

try:
    wb = Workbook()
    ws = wb.active

    img_path = Path("iamge/企业微信截图_17628653013254.png")
    img = XLImage(str(img_path))
    img.height = 200

    size = XDRPositiveSize2D(pixels_to_EMU(img.width), pixels_to_EMU(img.height))
    marker = AnchorMarker(col=0, row=0)
    anchor = OneCellAnchor(_from=marker, ext=size)

    print("创建Picture对象...")
    pic = Picture()
    print(f"Picture对象: {pic}")
    print(f"Picture属性: {[attr for attr in dir(pic) if not attr.startswith('_')]}")

    # 检查nvGraphicFramePr属性
    if hasattr(pic, 'nvGraphicFramePr'):
        print(f"nvGraphicFramePr: {pic.nvGraphicFramePr}")

    # 检查nvPicPr属性
    if hasattr(pic, 'nvPicPr'):
        print(f"nvPicPr: {pic.nvPicPr}")

    img.anchor = anchor
    ws.add_image(img)

    print("\n添加到工作表后:")
    if ws._images:
        added_img = ws._images[0]
        if hasattr(added_img.anchor, 'pic'):
            print(f"pic: {added_img.anchor.pic}")
            if added_img.anchor.pic is not None:
                print(f"pic属性: {[attr for attr in dir(added_img.anchor.pic) if not attr.startswith('_')]}")

                # 获取nvPicPr
                if hasattr(added_img.anchor.pic, 'nvPicPr'):
                    nv_pic_pr = added_img.anchor.pic.nvPicPr
                    print(f"nvPicPr: {nv_pic_pr}")
                    print(f"nvPicPr属性: {[attr for attr in dir(nv_pic_pr) if not attr.startswith('_')]}")

except Exception as e:
    print(f"Error: {e}", file=sys.stderr)
    import traceback
    traceback.print_exc()
    sys.exit(1)
