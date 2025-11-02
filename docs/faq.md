# 常见问题 (FAQ)

本页面收集了Symphra Excel使用过程中的常见问题和解答。

## 安装相关

### Q: 如何安装Symphra Excel?

**A:** 使用pip安装最新版本：

```bash
pip install symphra-excel
```

### Q: 支持哪些Python版本?

**A:** Symphra Excel要求Python 3.11或更高版本。推荐使用Python 3.11或3.12。

### Q: 需要安装Microsoft Excel吗?

**A:** 不需要。Symphra Excel是纯Python库，不依赖Microsoft Excel。生成的Excel文件可以在任何支持.xlsx格式的软件中打开（如WPS、LibreOffice等）。

### Q: 安装时出现依赖错误怎么办?

**A:** 首先确保pip是最新版本：

```bash
pip install --upgrade pip
```

如果仍有问题，尝试使用国内镜像：

```bash
pip install symphra-excel -i https://pypi.tuna.tsinghua.edu.cn/simple
```

## 基础使用

### Q: 如何创建一个简单的Excel文件?

**A:** 最简单的示例：

```python
from symphra_excel import Workbook

with Workbook() as wb:
    sheet = wb.create_worksheet("数据")
    sheet.set_cell_value("A1", "Hello")
    wb.save("output.xlsx")
```

### Q: 如何读取现有的Excel文件?

**A:** 加载现有文件并修改：

```python
from symphra_excel import Workbook

wb = Workbook("existing.xlsx")
sheet = wb.get_worksheet("Sheet1")
value = sheet.get_cell_value("A1")
print(value)
wb.close()
```

### Q: 支持哪些数据类型?

**A:** Symphra Excel支持以下数据类型：

- 字符串 (str)
- 整数 (int)
- 浮点数 (float)
- 布尔值 (bool)
- 日期时间 (datetime)
- None (空值)

### Q: 单元格引用格式是什么?

**A:** 使用Excel标准的A1格式：

- `"A1"` - 第1列第1行
- `"B5"` - 第2列第5行
- `"AA100"` - 第27列第100行

## 样式相关

### Q: 如何设置单元格颜色?

**A:** 使用CellStyle设置背景色：

```python
from symphra_excel import CellStyle
from symphra_excel.styles import Color

style = CellStyle()
style.set_background_color(Color.LIGHT_BLUE)
sheet.apply_style("A1", style)
```

### Q: 如何设置字体大小和颜色?

**A:** 使用set_font方法：

```python
style = CellStyle()
style.set_font(name="微软雅黑", size=14, bold=True, color=Color.RED)
sheet.apply_style("A1", style)
```

### Q: 有预定义的样式吗?

**A:** 有！Symphra Excel提供多种预定义样式：

```python
from symphra_excel.styles import PredefinedStyles

sheet.apply_style("A1", PredefinedStyles.header_style())
sheet.apply_style("A2", PredefinedStyles.title_style())
sheet.apply_style("A3", PredefinedStyles.warning_style())
```

### Q: 如何合并单元格?

**A:** 使用merge_cells方法：

```python
sheet.set_cell_value("A1", "标题")
sheet.merge_cells("A1:C1")  # 合并A1到C1
```

## 性能相关

### Q: 如何处理大量数据?

**A:** 使用内存优化版本：

```python
from symphra_excel.memory_ops import MemoryOptimizedWorkbook

with MemoryOptimizedWorkbook() as wb:
    sheet = wb.create_worksheet("大数据")
    for i in range(100000):
        sheet.set_cell_value(f"A{i+1}", f"Data {i}")
    wb.save("large_file.xlsx")
```

### Q: 生成Excel文件很慢怎么办?

**A:** 几个优化建议：

1. 使用MemoryOptimizedWorkbook处理大文件
2. 批量操作而不是逐个单元格处理
3. 复用样式对象，不要重复创建
4. 减少不必要的样式应用

```python
# ❌ 慢速方式
for i in range(1000):
    style = CellStyle()  # 重复创建
    sheet.apply_style(f"A{i}", style)

# ✅ 快速方式
style = CellStyle()  # 创建一次
for i in range(1000):
    sheet.apply_style(f"A{i}", style)
```

### Q: 生成的文件太大怎么办?

**A:** 减小文件大小的方法：

1. 避免过多不同的样式
2. 不要在空单元格上应用样式
3. 使用数字格式而不是格式化字符串
4. 移除不必要的工作表

## 模板相关

### Q: 如何使用模板?

**A:** 使用TemplateWorkbook：

```python
from symphra_excel import TemplateWorkbook

wb = TemplateWorkbook("template.xlsx")
data = {
    "title": "报表标题",
    "items": [
        {"name": "项目1", "value": 100},
        {"name": "项目2", "value": 200},
    ]
}
wb.render(data)
wb.save("output.xlsx")
```

### Q: 模板支持哪些语法?

**A:** 基于Jinja2语法：

- 变量: `{{ variable }}`
- 循环: `{% for item in items %} ... {% endfor %}`
- 条件: `{% if condition %} ... {% endif %}`
- 图片: `{{ image:path/to/image.png }}`

## 异步相关

### Q: 什么时候应该使用异步API?

**A:** 在以下场景使用异步API：

- 批量生成多个Excel文件
- 与异步框架集成（如FastAPI）
- IO密集型任务
- 需要并发处理的场景

### Q: 异步API如何使用?

**A:** 使用AsyncWorkbook：

```python
import asyncio
from symphra_excel.async_support import AsyncWorkbook

async def create_file():
    async with AsyncWorkbook() as wb:
        sheet = await wb.create_worksheet("数据")
        await sheet.set_cell_value("A1", "Hello")
        await wb.save("output.xlsx")

asyncio.run(create_file())
```

## 图片相关

### Q: 如何在Excel中插入图片?

**A:** 使用ExcelImage：

```python
from symphra_excel.images import ExcelImage

img = ExcelImage("logo.png")
sheet.add_image(img, "A1")
```

### Q: 支持哪些图片格式?

**A:** 支持常见的图片格式：

- PNG
- JPEG/JPG
- GIF
- BMP

### Q: 如何调整图片大小?

**A:** 设置图片的宽度和高度：

```python
img = ExcelImage("photo.jpg")
img.width = 200
img.height = 150
sheet.add_image(img, "A1")
```

## 错误处理

### Q: 如何处理工作表不存在的错误?

**A:** 使用try-except捕获异常：

```python
from symphra_excel.utils.exceptions import WorksheetNotFoundError

try:
    sheet = wb.get_worksheet("不存在的表")
except WorksheetNotFoundError:
    sheet = wb.create_worksheet("不存在的表")
```

### Q: 保存文件失败怎么办?

**A:** 检查以下几点：

1. 文件路径是否正确
2. 是否有写入权限
3. 文件是否被其他程序占用
4. 磁盘空间是否充足

```python
try:
    wb.save("output.xlsx")
except PermissionError:
    print("没有写入权限")
except OSError as e:
    print(f"保存失败: {e}")
```

## 兼容性

### Q: 生成的Excel文件兼容性如何?

**A:** Symphra Excel生成标准的.xlsx格式文件，兼容：

- Microsoft Excel 2007及更高版本
- WPS Office
- LibreOffice Calc
- Google Sheets（导入后）
- Apple Numbers

### Q: 可以生成.xls格式吗?

**A:** 不支持。Symphra Excel只支持现代的.xlsx格式（Excel 2007+）。如需.xls格式，请使用其他工具转换。

### Q: 与openpyxl的关系是什么?

**A:** Symphra Excel基于openpyxl构建，提供了更高级的API和额外功能：

- 更简洁的API设计
- 模板引擎支持
- 异步API
- 内存优化
- 预定义样式
- 更好的错误处理

## 开发相关

### Q: 如何参与开发?

**A:** 查看[贡献指南](about/contributing.md)了解详情。基本步骤：

```bash
# 克隆仓库
git clone https://github.com/getaix/symphra-excel.git

# 安装开发依赖
pip install -e ".[dev]"

# 运行测试
pytest
```

### Q: 如何报告Bug?

**A:** 在GitHub上提交Issue：

1. 访问 https://github.com/getaix/symphra-excel/issues
2. 点击"New Issue"
3. 描述问题并提供复现代码

### Q: 有类型提示吗?

**A:** 有！Symphra Excel提供完整的类型注解，支持IDE自动补全和mypy类型检查。

## 其他问题

### Q: 可以用于商业项目吗?

**A:** 可以！Symphra Excel采用MIT许可证，允许商业使用。

### Q: 性能如何?

**A:** 在大多数场景下性能优秀：

- 小文件(<1000行): 几乎瞬间完成
- 中等文件(1000-10000行): 数秒完成
- 大文件(10000-100000行): 使用MemoryOptimizedWorkbook可在分钟级完成

### Q: 有完整的示例代码吗?

**A:** 有！查看：

- [基础示例](examples/basic.md)
- [样式示例](examples/styling.md)
- [模板示例](examples/templates.md)
- [异步示例](examples/async.md)
- [综合示例](examples/comprehensive.md)

### Q: 文档在哪里?

**A:** 完整文档位于：

- 在线文档: https://getaix.github.io/symphra-excel
- GitHub: https://github.com/getaix/symphra-excel
- API参考: [API文档](api/core/workbook.md)

## 还有问题?

如果您的问题没有在这里找到答案：

1. 查看[完整文档](index.md)
2. 浏览[示例代码](examples/basic.md)
3. 访问[GitHub Issues](https://github.com/getaix/symphra-excel/issues)
4. 提交新的Issue获取帮助
