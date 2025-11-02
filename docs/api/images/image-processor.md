# ImageProcessor API

ImageProcessor 类API参考文档。

## 类定义

```python
class ImageProcessor:
    """图片处理器"""
```

## 主要方法

### compress(path, quality)

压缩图片。

### resize(path, width, height)

调整图片大小。

### convert_to_png(path)

转换为PNG格式。

## 示例

```python
from symphra_excel.images import ImageProcessor

processor = ImageProcessor()
compressed = processor.compress("large.jpg", quality=80)
```
