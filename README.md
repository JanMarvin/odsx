# odsx

Converts [openxlsx2](https://github.com/JanMarvin/openxlsx2) workbooks to and from OpenDocument spreadsheets (`.ods` and `.fods`).

- `write_ods()` writes a `wbWorkbook` to a file
- `load_ods()` loads a file into a `wbWorkbook`
- `read_ods()` reads a sheet into a data frame
- `ods_open()` opens a file or workbook in the system's spreadsheet software

```r
# remotes::install_github("JanMarvin/odsx")
library(odsx)

wb <- openxlsx2::wb_workbook()$add_worksheet()$add_data(x = mtcars)
fl <- tempfile(fileext = ".ods")

write_ods(wb, fl)
df <- read_ods(fl)
```

## Status

This package is provided as is. I do not intend to develop it any further.
