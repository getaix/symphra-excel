#!/usr/bin/env python3
"""
Symphra Excel 库 - 图片处理示例
演示如何插入和处理Excel中的图片
"""

from src.symphra_excel import Workbook, ImageProcessor, ImageFormat
from PIL import Image
import io
import base64


def create_sample_image(width=200, height=150, color="blue"):
    """创建示例图片"""
    img = Image.new("RGB", (width, height), color)
    return img


def basic_image_insertion():
    """基本图片插入"""
    print("执行基本图片插入...")

    # 创建工作簿
    workbook = Workbook()
    sheet = workbook.create_worksheet("图片示例")

    # 创建示例图片
    sample_img = create_sample_image(200, 150, "lightblue")

    # 保存到字节数据
    img_buffer = io.BytesIO()
    sample_img.save(img_buffer, format="PNG")
    img_data = img_buffer.getvalue()

    # 插入图片到单元格
    sheet.insert_image("B2", img_data, width=200, height=150)

    # 设置单元格值
    sheet.set_cell_value("A1", "产品图片展示")
    sheet.set_cell_value("A2", "产品A")
    sheet.set_cell_value("A3", "产品B")
    sheet.set_cell_value("A4", "产品C")

    # 插入更多图片
    red_img = create_sample_image(150, 120, "lightcoral")
    green_img = create_sample_image(180, 140, "lightgreen")

    red_buffer = io.BytesIO()
    red_img.save(red_buffer, format="PNG")

    green_buffer = io.BytesIO()
    green_img.save(green_buffer, format="PNG")

    sheet.insert_image("B3", red_buffer.getvalue(), width=150, height=120)
    sheet.insert_image("B4", green_buffer.getvalue(), width=180, height=140)

    # 保存工作簿
    workbook.save("基本图片插入.xlsx")
    print("基本图片插入完成: 基本图片插入.xlsx")


def image_with_formatting():
    """带格式的图片处理"""
    print("\n带格式的图片处理...")

    workbook = Workbook()
    sheet = workbook.create_worksheet("格式化图片")

    # 创建不同格式的图片
    formats = ["PNG", "JPEG", "BMP"]
    colors = ["red", "green", "blue"]

    for i, (fmt, color) in enumerate(zip(formats, colors)):
        # 创建图片
        img = create_sample_image(120, 100, color)

        # 转换为不同格式
        img_buffer = io.BytesIO()
        if fmt == "JPEG":
            # JPEG需要RGB模式
            img = img.convert("RGB")
        img.save(img_buffer, format=fmt)

        # 插入图片
        row = i + 2
        sheet.set_cell_value(f"A{row}", f"{fmt}格式图片")
        sheet.insert_image(
            f"B{row}",
            img_buffer.getvalue(),
            width=120,
            height=100,
            format_type=ImageFormat.PNG if fmt == "PNG" else ImageFormat.JPEG,
        )

    # 设置标题
    sheet.set_cell_value("A1", "不同格式的图片展示")
    sheet.merge_cells("A1:C1")

    workbook.save("格式化图片.xlsx")
    print("格式化图片处理完成: 格式化图片.xlsx")


def image_in_cells():
    """图片嵌入单元格"""
    print("\n图片嵌入单元格...")

    workbook = Workbook()
    sheet = workbook.create_worksheet("嵌入图片")

    # 设置表头
    headers = ["产品ID", "产品名称", "产品图片", "价格", "库存"]
    for col, header in enumerate(headers, 1):
        sheet.set_cell_value(f"{chr(64 + col)}1", header)

    # 创建产品数据
    products = [
        {"id": "P001", "name": "智能手机", "price": 2999, "stock": 50, "color": "blue"},
        {
            "id": "P002",
            "name": "笔记本电脑",
            "price": 5999,
            "stock": 25,
            "color": "green",
        },
        {"id": "P003", "name": "平板电脑", "price": 1999, "stock": 75, "color": "red"},
        {
            "id": "P004",
            "name": "智能手表",
            "price": 1299,
            "stock": 100,
            "color": "purple",
        },
    ]

    # 为每个产品创建图片并嵌入
    for i, product in enumerate(products, 2):
        # 创建产品图片
        img = create_sample_image(80, 60, product["color"])
        img_buffer = io.BytesIO()
        img.save(img_buffer, format="PNG")

        # 设置产品信息
        sheet.set_cell_value(f"A{i}", product["id"])
        sheet.set_cell_value(f"B{i}", product["name"])
        sheet.set_cell_value(f"D{i}", product["price"])
        sheet.set_cell_value(f"E{i}", product["stock"])

        # 嵌入图片到单元格
        sheet.embed_image_in_cell(
            f"C{i}", img_buffer.getvalue(), width=80, height=60, fit_to_cell=True
        )

    # 调整列宽
    sheet.set_column_width("C", 12)
    sheet.set_column_width("B", 15)

    workbook.save("图片嵌入单元格.xlsx")
    print("图片嵌入单元格完成: 图片嵌入单元格.xlsx")


def image_processor_demo():
    """图片处理器演示"""
    print("\n图片处理器演示...")

    # 创建图片处理器
    processor = ImageProcessor()

    # 创建示例图片
    original_img = create_sample_image(300, 200, "orange")

    # 转换为字节数据
    img_buffer = io.BytesIO()
    original_img.save(img_buffer, format="PNG")
    original_data = img_buffer.getvalue()

    # 调整图片大小
    resized_data = processor.resize_image(original_data, 150, 100)

    # 压缩图片
    compressed_data = processor.compress_image(original_data, quality=70)

    # 转换格式
    jpeg_data = processor.convert_format(original_data, ImageFormat.JPEG)

    # 创建工作簿展示结果
    workbook = Workbook()
    sheet = workbook.create_worksheet("图片处理")

    # 设置标题
    sheet.set_cell_value("A1", "图片处理演示")
    sheet.merge_cells("A1:D1")

    # 展示不同处理结果
    sheet.set_cell_value("A3", "原始图片")
    sheet.insert_image("B3", original_data, width=300, height=200)

    sheet.set_cell_value("A8", "调整大小")
    sheet.insert_image("B8", resized_data, width=150, height=100)

    sheet.set_cell_value("A12", "压缩图片")
    sheet.insert_image("B12", compressed_data, width=300, height=200)

    sheet.set_cell_value("A17", "JPEG格式")
    sheet.insert_image("B17", jpeg_data, width=300, height=200)

    # 显示文件大小对比
    sheet.set_cell_value("D3", f"原始大小: {len(original_data)} 字节")
    sheet.set_cell_value("D8", f"调整后: {len(resized_data)} 字节")
    sheet.set_cell_value("D12", f"压缩后: {len(compressed_data)} 字节")
    sheet.set_cell_value("D17", f"JPEG格式: {len(jpeg_data)} 字节")

    workbook.save("图片处理器演示.xlsx")
    print("图片处理器演示完成: 图片处理器演示.xlsx")


def base64_image_example():
    """Base64图片处理"""
    print("\nBase64图片处理...")

    # 创建图片
    img = create_sample_image(100, 80, "teal")
    img_buffer = io.BytesIO()
    img.save(img_buffer, format="PNG")
    img_data = img_buffer.getvalue()

    # 转换为Base64
    base64_string = base64.b64encode(img_data).decode("utf-8")

    # 从Base64创建图片
    decoded_data = base64.b64decode(base64_string)

    # 创建工作簿
    workbook = Workbook()
    sheet = workbook.create_worksheet("Base64图片")

    sheet.set_cell_value("A1", "Base64图片处理")
    sheet.merge_cells("A1:B1")

    sheet.set_cell_value("A3", "从Base64插入")
    sheet.insert_image("B3", decoded_data, width=100, height=80)

    # 显示Base64字符串（截取部分）
    truncated_base64 = (
        base64_string[:50] + "..." if len(base64_string) > 50 else base64_string
    )
    sheet.set_cell_value("A5", "Base64字符串:")
    sheet.set_cell_value("B5", truncated_base64)

    workbook.save("Base64图片处理.xlsx")
    print("Base64图片处理完成: Base64图片处理.xlsx")


def batch_image_processing():
    """批量图片处理"""
    print("\n批量图片处理...")

    workbook = Workbook()
    sheet = workbook.create_worksheet("批量图片")

    # 设置表头
    sheet.set_cell_value("A1", "图片编号")
    sheet.set_cell_value("B1", "原始图片")
    sheet.set_cell_value("C1", "调整大小")
    sheet.set_cell_value("D1", "压缩图片")

    # 创建图片处理器
    processor = ImageProcessor()

    # 批量处理多个图片
    for i in range(1, 6):
        # 创建不同颜色的图片
        colors = ["red", "green", "blue", "yellow", "purple"]
        img = create_sample_image(80, 60, colors[i - 1])

        img_buffer = io.BytesIO()
        img.save(img_buffer, format="PNG")
        original_data = img_buffer.getvalue()

        # 处理图片
        resized_data = processor.resize_image(original_data, 40, 30)
        compressed_data = processor.compress_image(original_data, quality=50)

        # 插入到工作表
        row = i + 1
        sheet.set_cell_value(f"A{row}", f"图片{i}")
        sheet.insert_image(f"B{row}", original_data, width=80, height=60)
        sheet.insert_image(f"C{row}", resized_data, width=40, height=30)
        sheet.insert_image(f"D{row}", compressed_data, width=80, height=60)

    workbook.save("批量图片处理.xlsx")
    print("批量图片处理完成: 批量图片处理.xlsx")


def advanced_image_features():
    """高级图片功能"""
    print("\n高级图片功能...")

    workbook = Workbook()
    sheet = workbook.create_worksheet("高级功能")

    # 创建图片处理器
    processor = ImageProcessor()

    # 创建原始图片
    original_img = create_sample_image(200, 150, "skyblue")
    img_buffer = io.BytesIO()
    original_img.save(img_buffer, format="PNG")
    original_data = img_buffer.getvalue()

    # 应用不同效果
    effects = {
        "原始": original_data,
        "灰度": processor.apply_grayscale(original_data),
        "旋转90度": processor.rotate_image(original_data, 90),
        "旋转180度": processor.rotate_image(original_data, 180),
        "裁剪": processor.crop_image(original_data, 50, 50, 100, 100),
        "镜像": processor.flip_image(original_data, horizontal=True),
    }

    # 设置标题
    sheet.set_cell_value("A1", "高级图片功能演示")
    sheet.merge_cells("A1:F1")

    # 展示不同效果
    col = 1
    for effect_name, img_data in effects.items():
        col_letter = chr(64 + col)

        # 设置效果名称
        sheet.set_cell_value(f"{col_letter}3", effect_name)

        # 插入图片
        sheet.insert_image(f"{col_letter}4", img_data, width=100, height=75)

        # 显示文件大小
        sheet.set_cell_value(f"{col_letter}10", f"{len(img_data)} 字节")

        col += 1

    workbook.save("高级图片功能.xlsx")
    print("高级图片功能演示完成: 高级图片功能.xlsx")


if __name__ == "__main__":
    print("开始执行图片处理示例...")

    basic_image_insertion()
    image_with_formatting()
    image_in_cells()
    image_processor_demo()
    base64_image_example()
    batch_image_processing()
    advanced_image_features()

    print("\n所有图片处理示例执行完成！")
