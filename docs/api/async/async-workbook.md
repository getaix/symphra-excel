# AsyncWorkbook API

AsyncWorkbook 类API参考文档。

## 类定义

```python
class AsyncWorkbook:
    """异步工作簿类"""
```

## 主要方法

### async create_worksheet(name)

异步创建工作表。

### async save(path)

异步保存文件。

## 示例

```python
import asyncio
from symphra_excel.async_support import AsyncWorkbook

async def create():
    async with AsyncWorkbook() as wb:
        sheet = await wb.create_worksheet("数据")
        await wb.save("output.xlsx")

asyncio.run(create())
```

## 相关文档

- [异步API指南](../../guide/async/api.md)
