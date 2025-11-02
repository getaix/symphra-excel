# Worksheet API

Worksheet 类API参考文档。

## 类定义

```python
class Worksheet:
    """工作表类"""
```

## 主要方法

### set_cell_value(cell, value)

设置单元格值。

**参数:**
- `cell` (str): 单元格地址,如 "A1"
- `value` (Any): 单元格值

**示例:**
```python
sheet.set_cell_value("A1", "Hello")
sheet.set_cell_value("B2", 123)
```

### get_cell_value(cell)

获取单元格值。

**参数:**
- `cell` (str): 单元格地址

**返回:**
- Any: 单元格值

### insert_rows(row, count)

插入行。

### delete_rows(row, count)

删除行。

### set_column_width(column, width)

设置列宽。

### set_row_height(row, height)

设置行高。

### merge_cells(range)

合并单元格。

**参数:**
- `range` (str): 单元格范围,如 "A1:C1"

## 完整示例

```python
from symphra_excel import Workbook

wb = Workbook()
sheet = wb.create_worksheet("示例")

sheet.set_cell_value("A1", "标题")
sheet.set_column_width("A", 15)
sheet.merge_cells("A1:C1")

wb.save("output.xlsx")
```

## 相关文档

- [Workbook API](workbook.md)
- [工作表操作指南](../../guide/basics/worksheet.md)
