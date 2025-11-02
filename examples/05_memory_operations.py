#!/usr/bin/env python3
"""
Symphra Excel 库 - 内存操作示例
演示如何使用内存操作功能处理Excel文件
"""

from src.symphra_excel import (
    InMemoryWorkbook,
    InMemoryTemplateWorkbook,
    MemoryOptimizedWorkbook,
)
from src.symphra_excel.utils.memory_manager import MemoryManager, MemoryStrategy
from src.symphra_excel.utils.large_data_processor import LargeDataProcessor
import time
import io


def basic_inmemory_operations() -> None:
    """基本内存操作"""
    print("执行基本内存操作...")

    # 创建内存工作簿
    workbook = InMemoryWorkbook()

    # 创建工作表
    sheet = workbook.create_worksheet("内存数据")

    # 设置数据
    sheet.set_cell_value("A1", "内存中的数据")
    sheet.set_cell_value("B1", 123.45)
    sheet.set_cell_value("C1", True)

    # 批量设置数据
    data = [
        ["产品", "数量", "价格"],
        ["产品A", 100, 50.5],
        ["产品B", 150, 75.25],
        ["产品C", 200, 60.75],
    ]
    sheet.set_range_values("A3:C6", data)  # type: ignore

    # 转换为字节数据
    file_data = workbook.to_bytes()
    print(f"内存工作簿大小: {len(file_data)} 字节")

    # 从字节数据重新加载
    loaded_workbook = InMemoryWorkbook.from_bytes(file_data)
    loaded_sheet = loaded_workbook.get_worksheet("内存数据")

    if loaded_sheet is not None:
        # 验证数据
        value = loaded_sheet.get_cell_value("A1")
        print(f"验证数据: {value}")
    else:
        print("无法获取工作表")

    # 保存到文件（可选）
    loaded_workbook.to_file("内存操作结果.xlsx")
    print("基本内存操作完成: 内存操作结果.xlsx")


def inmemory_template_usage() -> None:
    """内存模板使用"""
    print("\n内存模板使用...")

    # 首先创建一个模板文件
    from src.symphra_excel import Workbook

    template_workbook = Workbook()
    template_sheet = template_workbook.create_worksheet("模板")

    # 设置模板内容
    template_sheet.merge_cells("A1:C1")
    template_sheet.set_cell_value("A1", "产品库存报告")
    template_sheet.set_cell_value("A3", "产品名称:")
    template_sheet.set_cell_value("B3", "{{ product_name }}")
    template_sheet.set_cell_value("A4", "库存数量:")
    template_sheet.set_cell_value("B4", "{{ stock_quantity }}")
    template_sheet.set_cell_value("A5", "最后更新:")
    template_sheet.set_cell_value("B5", "{{ last_update }}")

    # 保存模板到临时文件
    template_workbook.save("temp_template.xlsx")
    template_workbook.save_to_memory()

    # 使用内存模板
    template = InMemoryTemplateWorkbook("temp_template.xlsx")

    # 渲染模板
    context = {
        "product_name": "示例产品",
        "stock_quantity": 1500,
        "last_update": "2025-01-15",
    }

    result_workbook = template.render(context)

    # 获取结果字节数据
    result_data = result_workbook.to_bytes()
    print(f"模板渲染结果大小: {len(result_data)} 字节")

    # 保存结果
    result_workbook.to_file("内存模板结果.xlsx")
    print("内存模板使用完成: 内存模板结果.xlsx")


def memory_optimized_large_data() -> None:
    """内存优化的大数据处理"""
    print("\n内存优化的大数据处理...")

    # 创建内存优化工作簿
    workbook = MemoryOptimizedWorkbook()

    def data_generator():
        """生成大量数据的生成器"""
        for i in range(10000):
            yield [
                f"产品{i + 1}",
                f"SKU-{i + 1:06d}",
                f"类别{(i % 10) + 1}",
                i + 1,
                (i % 100) + 10,
                (i % 50) + 5,
                f"供应商{(i % 20) + 1}",
                "有库存" if i % 3 == 0 else "缺货",
            ]

    # 使用流式处理创建大数据表
    start_time = time.time()

    workbook.create_sheet_with_streaming(
        "大数据表",
        data_iterator=data_generator(),
        batch_size=500,
    )

    processing_time = time.time() - start_time
    print(f"流式处理完成，耗时: {processing_time:.2f} 秒")

    # 保存文件
    with open("内存优化大数据.xlsx", "wb") as f:
        f.write(workbook.to_bytes())
    print("内存优化大数据处理完成: 内存优化大数据.xlsx")

    # 清理资源
    workbook.cleanup()


def memory_management_demo() -> None:
    """内存管理演示"""
    print("\n内存管理演示...")

    # 创建内存管理器
    memory_manager = MemoryManager(
        strategy=MemoryStrategy.BATCHED,
        max_memory_usage=100,  # 100MB
    )

    # 创建多个工作簿
    workbooks = []
    for i in range(5):
        workbook = InMemoryWorkbook()
        sheet = workbook.create_worksheet(f"工作表{i + 1}")

        # 添加一些数据
        for row in range(1, 101):
            sheet.set_cell_value(f"A{row}", f"数据{i + 1}_{row}")
            sheet.set_cell_value(f"B{row}", row * (i + 1))

        # 注册到内存管理器
        memory_manager.register_object(workbook, f"workbook_{i + 1}")
        workbooks.append(workbook)

    # 获取内存统计
    stats = memory_manager.get_memory_stats()
    print(f"当前内存使用: {stats['current_usage']:.2f} MB")
    print(f"峰值内存使用: {stats['peak_usage']:.2f} MB")
    print(f"对象数量: {stats['object_count']}")

    # 优化内存
    memory_manager.optimize_memory()

    # 获取优化后的统计
    optimized_stats = memory_manager.get_memory_stats()
    print(f"优化后内存使用: {optimized_stats['current_usage']:.2f} MB")

    # 保存第一个工作簿作为示例
    workbooks[0].save("内存管理示例.xlsx")
    print("内存管理演示完成: 内存管理示例.xlsx")


def large_data_export_demo() -> None:
    """大数据导出演示"""
    print("\n大数据导出演示...")

    # 创建大数据处理器
    processor = LargeDataProcessor()

    def large_data_generator() -> None:
        """生成大量数据"""
        for i in range(50000):
            yield {
                "ID": i + 1,
                "Name": f"Product_{i + 1}",
                "Category": f"Category_{(i % 50) + 1}",
                "Price": (i % 1000) + 10.99,
                "Stock": (i % 500) + 50,
                "Description": f"This is product number {i + 1}",
                "Created_Date": f"2025-01-{(i % 30) + 1:02d}",
            }

    # 导出大数据集
    start_time = time.time()

    stats = processor.export_large_dataset(
        data_iterator=large_data_generator(),
        output_path="大数据导出结果.xlsx",
        batch_size=2000,
        memory_strategy=MemoryStrategy.STREAMING,
        enable_compression=True,
        max_file_size=50 * 1024 * 1024,  # 50MB
    )

    processing_time = time.time() - start_time

    print("大数据导出完成:")
    print(f"  - 总行数: {stats['total_rows']:,}")
    print(f"  - 处理时间: {processing_time:.2f} 秒")
    print(f"  - 内存峰值: {stats['peak_memory']:.2f} MB")
    print(f"  - 文件大小: {stats['file_size']:.2f} MB")
    print(f"  - 处理速度: {stats['total_rows'] / processing_time:.0f} 行/秒")


def memory_streaming_demo() -> None:
    """内存流式处理演示"""
    print("\n内存流式处理演示...")

    # 创建内存工作簿
    workbook = InMemoryWorkbook()

    # 创建多个工作表
    for i in range(3):
        sheet = workbook.create_worksheet(f"流式数据{i + 1}")

        # 每表添加1000行数据
        data = []
        for row in range(1, 1001):
            data.append(
                [f"数据{i + 1}_{row}", row * 2.5, f"类别{(row % 10) + 1}", row % 100]
            )

        # 批量设置数据
        sheet.set_range_values(f"A{row}:D{row}", [data[row - 1]])

    # 转换为字节流
    file_stream = io.BytesIO()
    file_data = workbook.to_bytes()
    file_stream.write(file_data)

    # 验证流数据
    file_stream.seek(0)
    loaded_data = file_stream.read()

    print(f"内存流大小: {len(loaded_data)} 字节")
    print(f"流式处理完成，包含 {len(loaded_data)} 字节数据")

    # 从流重新加载
    loaded_workbook = InMemoryWorkbook.from_bytes(loaded_data)
    sheet_count = len(loaded_workbook.worksheets)

    print(f"从流重新加载，包含 {sheet_count} 个工作表")

    # 保存为文件
    loaded_workbook.save("内存流式处理结果.xlsx")
    print("内存流式处理演示完成: 内存流式处理结果.xlsx")


def performance_comparison() -> None:
    """性能对比测试"""
    print("\n性能对比测试...")

    # 测试数据量
    test_sizes = [100, 500, 1000]

    for size in test_sizes:
        print(f"\n测试数据量: {size} 行")

        # 普通工作簿测试
        from src.symphra_excel import Workbook

        start_time = time.time()
        normal_workbook = Workbook()
        normal_sheet = normal_workbook.create_worksheet("普通数据")

        for row in range(1, size + 1):
            normal_sheet.set_cell_value(f"A{row}", f"数据{row}")
            normal_sheet.set_cell_value(f"B{row}", row * 1.5)
            normal_sheet.set_cell_value(f"C{row}", f"类别{row % 10}")

        normal_time = time.time() - start_time

        # 内存工作簿测试
        start_time = time.time()
        memory_workbook = InMemoryWorkbook()
        memory_sheet = memory_workbook.create_worksheet("内存数据")

        for row in range(1, size + 1):
            memory_sheet.set_cell_value(f"A{row}", f"数据{row}")
            memory_sheet.set_cell_value(f"B{row}", row * 1.5)
            memory_sheet.set_cell_value(f"C{row}", f"类别{row % 10}")

        memory_time = time.time() - start_time

        # 内存优化工作簿测试
        start_time = time.time()

        def data_generator() -> None:
            for row in range(1, size + 1):
                yield [f"数据{row}", row * 1.5, f"类别{row % 10}"]

        optimized_workbook = MemoryOptimizedWorkbook()
        optimized_workbook.create_sheet_with_streaming(
            "优化数据", data_generator(), batch_size=100
        )

        optimized_time = time.time() - start_time

        print(f"  普通工作簿: {normal_time:.3f} 秒")
        print(f"  内存工作簿: {memory_time:.3f} 秒")
        print(f"  优化工作簿: {optimized_time:.3f} 秒")

        if normal_time > 0:
            memory_improvement = ((normal_time - memory_time) / normal_time) * 100
            optimized_improvement = ((normal_time - optimized_time) / normal_time) * 100
            print(f"  内存工作簿性能提升: {memory_improvement:.1f}%")
            print(f"  优化工作簿性能提升: {optimized_improvement:.1f}%")


if __name__ == "__main__":
    print("开始执行内存操作示例...")

    basic_inmemory_operations()
    inmemory_template_usage()
    memory_optimized_large_data()
    memory_management_demo()
    large_data_export_demo()
    memory_streaming_demo()
    performance_comparison()

    print("\n所有内存操作示例执行完成！")
