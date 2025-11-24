from openpyxl.drawing.image import Image as XLImage
import sys

# Try to create an image object and check attributes
try:
    img = XLImage("iamge/企业微信截图_17628653013254.png")
    print("Successfully created Image object")
    print(f"Has 'drawing' attribute: {hasattr(img, 'drawing')}")
    print(f"Has 'width' attribute: {hasattr(img, 'width')}")
    print(f"Has 'height' attribute: {hasattr(img, 'height')}")
    print(f"Has '_size' attribute: {hasattr(img, '_size')}")
    print(f"Has 'anchor' attribute: {hasattr(img, 'anchor')}")

    # Try to access drawing
    if hasattr(img, 'drawing'):
        print(f"drawing object: {img.drawing}")
    else:
        print("\nAll attributes:")
        attrs = [attr for attr in dir(img) if not attr.startswith('_')]
        for attr in attrs:
            print(f"  - {attr}")

except Exception as e:
    print(f"Error: {e}", file=sys.stderr)
    sys.exit(1)
