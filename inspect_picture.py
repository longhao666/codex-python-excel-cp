import openpyxl.drawing.picture as pic

print("openpyxl.drawing.picture module contents:")
attrs = [attr for attr in dir(pic) if not attr.startswith('_')]
for attr in attrs:
    print(f"  - {attr}")
