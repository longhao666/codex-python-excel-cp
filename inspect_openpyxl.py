import openpyxl.drawing.properties as props

print("openpyxl.drawing.properties module contents:")
attrs = [attr for attr in dir(props) if not attr.startswith('_')]
for attr in attrs:
    print(f"  - {attr}")
