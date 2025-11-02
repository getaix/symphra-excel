# TemplateWorkbook API

TemplateWorkbook 类API参考文档。

## 类定义

```python
class TemplateWorkbook:
    """模板工作簿类"""
```

## 主要方法

### __init__(template_path)

初始化模板工作簿。

**参数:**
- `template_path` (str): 模板文件路径

### render(data)

渲染模板数据。

**参数:**
- `data` (dict): 数据字典

### save(output_path)

保存渲染后的文件。

## 示例

```python
from symphra_excel.templates import TemplateWorkbook

with TemplateWorkbook("template.xlsx") as template:
    template.render({"name": "张三"})
    template.save("output.xlsx")
```

## 相关文档

- [模板指南](../../guide/templates/overview.md)
