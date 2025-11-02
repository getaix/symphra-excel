# 异常处理 API

异常类API参考文档。

## 异常类

### WorksheetNotFoundError

工作表未找到异常。

### InvalidCellAddressError

无效单元格地址异常。

### FileFormatError

文件格式错误异常。

## 示例

```python
from symphra_excel.utils.exceptions import WorksheetNotFoundError

try:
    sheet = wb.get_worksheet("不存在")
except WorksheetNotFoundError:
    print("工作表不存在")
```

## 相关文档

- [错误处理最佳实践](../../best-practices/error-handling.md)
