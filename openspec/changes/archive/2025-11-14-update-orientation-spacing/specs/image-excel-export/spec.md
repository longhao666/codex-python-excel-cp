## ADDED Requirements
### Requirement: Portrait Page Orientation
导出的工作表 MUST 始终将 page setup orientation 设为 portrait，即使单张图片宽度大于高度，也不得切换为横向方向。

#### Scenario: Orientation locked
- **GIVEN** CLI 生成的 xlsx 在 Excel 中打开
- **WHEN** 查看 Page Layout -> Orientation
- **THEN** 显示的方向始终是 Portrait，且打印预览中每一页都使用纵向纸张。

### Requirement: Configurable Horizontal Spacing
导出 CLI MUST 提供参数用于设置同一页内相邻图片之间的最小水平间距，默认值 3cm；排版计算必须使用该参数来判断换列/换行，确保图片边到边距离不少于该值。

#### Scenario: Spacing parameter honored
- **GIVEN** 运行 CLI 时传入 --horizontal-spacing-cm 4
- **WHEN** 检查同一行的任意两张图片
- **THEN** 其左右边缘之间的距离不少于 4cm（允许 ±1mm），若页面宽度不足以容纳指定间距和图片宽度，则在执行前给出明确错误。
