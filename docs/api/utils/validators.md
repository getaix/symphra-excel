# 验证器 API

验证器函数API参考文档。

## 函数

### validate_cell_address(address)

验证单元格地址。

**参数:**
- `address` (str): 单元格地址

**返回:**
- bool: 是否有效

### validate_range(range_str)

验证范围字符串。

## 示例

```python
from symphra_excel.utils import validate_cell_address

if validate_cell_address("A1"):
    print("有效地址")
```
