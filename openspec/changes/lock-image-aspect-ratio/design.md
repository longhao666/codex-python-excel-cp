# 设计：图片纵横比锁定

## 当前实现分析

现有的`calculate_scaled_dimensions()`函数在`image_excel_export.py:128-141`中使用简单的缩放方法：

```python
def calculate_scaled_dimensions(image_path: Path, max_width_px: int, max_height_px: int) -> tuple[int, int]:
    with PILImage.open(image_path) as pil_image:
        orig_width, orig_height = pil_image.size

    if orig_width <= 0 or orig_height <= 0:
        raise ValueError(f"无法确定图片尺寸: {image_path}")

    scale = min(max_width_px / orig_width, max_height_px / orig_height)
    if scale <= 0:
        raise ValueError("计算得到的缩放比例无效。")

    scaled_width = max(1, int(round(orig_width * scale)))
    scaled_height = max(1, int(round(orig_height * scale)))
    return min(scaled_width, max_width_px), min(scaled_height, max_height_px)
```

这种方法同时考虑宽度和高度约束，不符合首先锁定纵横比然后优先考虑高度的要求。

## 建议的设计

### 增强缩放算法

新算法将遵循以下步骤：

1. **计算原始纵横比**：从原始尺寸确定宽度与高度的比例
2. **确定主要约束**：
   - 如果同时提供宽度和高度：优先考虑高度
   - 如果仅提供高度：使用高度约束
   - 如果仅提供宽度：使用宽度约束
3. **计算主要维度**：将主要维度缩放到约束值
4. **计算次要维度**：使用纵横比确定次要维度
5. **验证约束**：确保次要维度不超过任何提供的约束

### 实施策略

```python
def calculate_scaled_dimensions_with_aspect_ratio_lock(
    image_path: Path,
    target_width_cm: float,
    target_height_cm: float,
    dpi: float
) -> tuple[int, int]:
    with PILImage.open(image_path) as pil_image:
        orig_width, orig_height = pil_image.size

    if orig_width <= 0 or orig_height <= 0:
        raise ValueError(f"无法确定图片尺寸: {image_path}")

    # 计算纵横比
    aspect_ratio = orig_width / orig_height

    # 将目标尺寸转换为像素
    target_width_px = cm_to_pixels(target_width_cm, dpi)
    target_height_px = cm_to_pixels(target_height_cm, dpi)

    # 确定主要约束（当同时提供时优先高度）
    if target_height_cm > 0:
        # 使用高度作为主要约束
        scaled_height_px = min(target_height_px, orig_height)
        scaled_width_px = int(round(scaled_height_px * aspect_ratio))

        # 如果提供了宽度约束，则进行验证
        if target_width_cm > 0 and scaled_width_px > target_width_px:
            # 缩放到适合宽度约束
            scaled_width_px = target_width_px
            scaled_height_px = int(round(scaled_width_px / aspect_ratio))

    elif target_width_cm > 0:
        # 使用宽度作为主要约束
        scaled_width_px = min(target_width_px, orig_width)
        scaled_height_px = int(round(scaled_width_px / aspect_ratio))

    else:
        # 未提供约束，使用原始尺寸
        scaled_width_px, scaled_height_px = orig_width, orig_height

    return max(1, scaled_width_px), max(1, scaled_height_px)
```

### 集成点

1. **函数签名更新**：修改`calculate_scaled_dimensions()`以接受新参数
2. **调用者更新**：更新`build_workbook()`函数以传递新参数
3. **验证更新**：增强`validate_dimensions()`以处理新逻辑

### 错误处理

- 保持对无效图像尺寸的现有错误处理
- 添加纵横比计算的验证
- 确保像素尺寸始终为正整数

### 测试考虑

- 测试各种纵横比（宽、高、方形）
- 测试单约束（仅宽度、仅高度）
- 测试双约束（高度优先）
- 测试边缘情况（零尺寸、非常小/大的图像）

## 兼容性

此设计在保持向后兼容的同时添加了新的纵横比锁定行为。调用该函数的现有代码需要更新以传递新参数。