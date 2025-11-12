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

