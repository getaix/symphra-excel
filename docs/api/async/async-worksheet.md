# AsyncWorksheet API

AsyncWorksheet 类API参考文档。

## 类定义

```python
class AsyncWorksheet:
    """异步工作表类"""
```

## 主要方法

### async set_cell_value(cell, value)

异步设置单元格值。

### async get_cell_value(cell)

异步获取单元格值。

## 示例

```python
async with AsyncWorkbook() as wb:
    sheet = await wb.create_worksheet("数据")
    await sheet.set_cell_value("A1", "Hello")
```
