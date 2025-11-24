from openpyxl.drawing.image import Image as XLImage
from openpyxl.drawing.spreadsheet_drawing import OneCellAnchor, AnchorMarker
from openpyxl.drawing.xdr import XDRPositiveSize2D
from openpyxl.drawing.properties import NonVisualGroupShapeProperties, GroupLocking
from openpyxl.utils.units import pixels_to_EMU
from pathlib import Path

# 测试正确的锁定方法
img_path = Path("iamge/企业微信截图_17628653013254.png")
img = XLImage(str(img_path))

# 设置尺寸
img.height = 200

# 创建锚点
size = XDRPositiveSize2D(pixels_to_EMU(img.height), pixels_to_EMU(img.height))
marker = AnchorMarker(col=0, row=0)

# 尝试不同的锁定方法
print("Testing GroupLocking...")
try:
    pic_locks = GroupLocking(noChangeAspect=True)
    print(f"GroupLocking created: {pic_locks}")
    print(f"GroupLocking attributes: {dir(pic_locks)}")
except Exception as e:
    print(f"Error creating GroupLocking: {e}")

print("\nTesting NonVisualGroupShapeProperties...")
try:
    props = NonVisualGroupShapeProperties()
    print(f"Props created: {props}")
    print(f"Props attributes: {dir(props)}")
except Exception as e:
    print(f"Error creating props: {e}")

# 检查img对象的结构
print(f"\nimg attributes: {dir(img)}")
