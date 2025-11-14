# image-excel-export Specification

## Purpose
TBD - created by archiving change add-image-excel-export. Update Purpose after archive.
## Requirements
### Requirement: Image Workbook Export CLI
The CLI MUST import supported images from a local directory into an Excel workbook and place them on a single worksheet in file-name order, packing as many images as possible on each printed page before continuing on the next page.

#### Scenario: Ordered export
- **GIVEN** a directory path and an output .xlsx file
- **WHEN** the command finishes
- **THEN** the workbook contains one worksheet that holds every image, arranged lexicographically by file name, and each printed page contains as many images as fit before a manual page break pushes the remaining ones to the next page

#### Scenario: Page overflow
- **GIVEN** there are more images than the first page can accommodate at the target size
- **WHEN** the workbook is produced
- **THEN** the exporter inserts manual page breaks so the remaining images continue on subsequent pages in filename order, continuing to pack each page before breaking

### Requirement: Centimeter scaling
Images MUST be resized to a target width/height expressed in centimeters before insertion; a default of 10cm x 10cm applies when arguments are omitted, and resizing MUST preserve each image's aspect ratio while fitting inside the requested bounds.

#### Scenario: Set target size
- **GIVEN** the user provides width/height in centimeters or relies on the default 10 x 10 cm
- **WHEN** the image is embedded into Excel
- **THEN** the stored picture fits within the requested width/height bounds, the longer side lands within a +/-1mm tolerance of its bound, and the shorter side preserves the original aspect ratio

### Requirement: 3cm Inter-Image Spacing
?? CLI MUST ??????????????????????????? 3cm ???????????????????????????????????????

#### Scenario: Spacing enforced per page
- **GIVEN** ??? xlsx ??? Excel ?
- **WHEN** ??????????????????????????
- **THEN** ???????????? 3cm??? ?1mm ???????????????????????

### Requirement: Zero Page Margins
?????? MUST ? page setup ????????????? 0cm?????????????????????

#### Scenario: Margins disabled
- **GIVEN** CLI ????
- **WHEN** ?????? Page Layout -> Margins ??
- **THEN** top?bottom?left?right ?? header/footer ?????? 0??? Excel ??????? ?1mm ????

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

