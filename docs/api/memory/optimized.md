# MemoryOptimizedWorkbook API

MemoryOptimizedWorkbook 类API参考文档。

## 类定义

```python
class MemoryOptimizedWorkbook:
    """内存优化工作簿类"""
```

## 使用场景

处理大型Excel文件时使用。

## 示例

```python
from symphra_excel.utils import MemoryOptimizedWorkbook

with MemoryOptimizedWorkbook() as wb:
    sheet = wb.create_worksheet("大数据")
    for row in range(100000):
        sheet.set_cell_value(f"A{row}", row)
    wb.save("large.xlsx")
```

## 相关文档

- [内存管理指南](../../guide/memory/management.md)
