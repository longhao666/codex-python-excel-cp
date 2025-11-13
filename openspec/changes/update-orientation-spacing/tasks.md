# Tasks
1. [x] 为 CLI 增加 `--horizontal-spacing-cm` 参数（默认 3cm），并在排版算法中使用该值计算列间距与换行条件。
2. [x] 将 page setup orientation 强制设置为 portrait，并在参数校验中检测 page width 是否能容纳宽度+水平间距。
3. [x] 更新 image-excel-export 规范，新增“纵向页面”和“可调水平间距”两个 requirement。
4. [x] 运行示例导出与 openspec validate，确认 page layout 与水平间距符合预期。
