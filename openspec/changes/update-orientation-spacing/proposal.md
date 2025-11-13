# 变更概述
- 名称：update-orientation-spacing
- 目标：强制生成的 Excel 工作表使用纵向纸张方向，并允许用户通过参数调节左右图片间距。

## 背景
目前 CLI 会根据图片目标宽高自动切换 page setup 的方向（宽图采用横向），而用户要求“页面纸张方向必须是纵向”。此外，我们已经保证图片上下间距≥3cm，但水平间距仍然写死为 3cm，无法根据纸张/图片尺寸灵活调整，需要新增 CLI 参数来控制左右间距。

## 方案
1. 将 `sheet.page_setup.orientation` 固定设置为 `portrait`，无论图片尺寸如何。
2. 新增 CLI 参数（例如 `--horizontal-spacing-cm`，默认 3cm），用于控制同一行相邻图片之间的最小距离；现有纵向间距保持 3cm 默认值。
3. 排版算法中把水平间距替换为用户传值（含参数校验），并确保列位移和换行逻辑引用新的间距。
4. 更新 image-excel-export 规范要求：增加“强制纵向页面”与“可配置水平间距”两条 requirement。

## 风险与验证
- 横向间距调大可能导致单页只能放 1 张图，需要提前抛错（如页宽不足）。
- orientation 固定后，宽图在 A4 纵向上可能分页更多，但符合用户强制要求。
- 验证：运行 CLI 生成示例，检查 Excel Page Layout -> Orientation 恒为 Portrait，水平间距根据参数变化。
