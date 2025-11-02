# 辅助函数 API

辅助函数API参考文档。

## 函数

### column_letter_to_index(letter)

列字母转索引。

### index_to_column_letter(index)

索引转列字母。

### parse_cell_address(address)

解析单元格地址。

## 示例

```python
from symphra_excel.utils.helpers import column_letter_to_index

index = column_letter_to_index("A")
```
