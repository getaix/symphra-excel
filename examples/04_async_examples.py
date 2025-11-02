#!/usr/bin/env python3
"""
Symphra Excel 库 - 异步处理示例
演示如何使用异步API处理Excel文件
"""

import asyncio
import time
from src.symphra_excel import AsyncWorkbook


async def basic_async_operations() -> None:
    """基本异步操作"""
    print("执行基本异步操作...")

    # 创建异步工作簿
    workbook = AsyncWorkbook()
    await workbook.create()

    # 创建异步工作表
    sheet = await workbook.create_worksheet("异步数据")

    # 异步设置数据
    await sheet.set_cell_value("A1", "异步处理的数据")
    await sheet.set_cell_value("B1", 123.45)
    await sheet.set_cell_value("C1", "=A1&B1")

    # 异步批量设置数据
    data = [
        ["产品", "数量", "单价", "总价"],
        ["产品A", 100, 50.5, 5050],
        ["产品B", 150, 75.25, 11287.5],
        ["产品C", 200, 60.75, 12150],
    ]
    await sheet.set_range_values("A3:D6", data)  # type: ignore

    # 异步保存
    await workbook.save("异步基本示例.xlsx")
    print("基本异步操作完成: 异步基本示例.xlsx")


async def async_multiple_sheets() -> None:
    """异步创建多个工作表"""
    print("\n异步创建多个工作表...")

    workbook = AsyncWorkbook()
    await workbook.create()

    # 创建多个工作表
    create_sheet_tasks = []
    sheet_names = ["销售数据", "库存数据", "财务数据", "客户数据"]

    for name in sheet_names:
        task = workbook.create_worksheet(name)
        create_sheet_tasks.append(task)

    sheets = await asyncio.gather(*create_sheet_tasks)

    # 为每个工作表设置数据
    # 创建所有设置任务
    import asyncio

    set_value_tasks = []
    for i, sheet in enumerate(sheets):
        # 设置表头
        set_value_tasks.append(sheet.set_cell_value("A1", f"{sheet_names[i]} - 表头"))
        set_value_tasks.append(sheet.set_cell_value("B1", "数据1"))
        set_value_tasks.append(sheet.set_cell_value("C1", "数据2"))

        # 添加一些数据
        for row in range(2, 6):
            set_value_tasks.append(sheet.set_cell_value(f"A{row}", f"记录{row - 1}"))
            set_value_tasks.append(sheet.set_cell_value(f"B{row}", row * 10))
            set_value_tasks.append(sheet.set_cell_value(f"C{row}", row * 25.5))

    # 等待所有任务完成
    await asyncio.gather(*set_value_tasks)

    # 保存
    await workbook.save("异步多表示例.xlsx")
    print("异步多表操作完成: 异步多表示例.xlsx")


async def async_batch_processing() -> None:
    """异步批量处理文件"""
    print("\n异步批量处理文件...")

    # 模拟多个文件处理任务
    file_tasks = []

    async def create_sample_file(file_id: int) -> str:
        """创建示例文件"""
        workbook = AsyncWorkbook()
        await workbook.create()

        sheet = await workbook.create_worksheet(f"数据_{file_id}")

        # 设置数据
        await sheet.set_cell_value("A1", f"文件编号: {file_id}")
        await sheet.set_cell_value("A2", "产品")
        await sheet.set_cell_value("B2", "数量")
        await sheet.set_cell_value("C2", "金额")

        # 添加随机数据
        import random

        for i in range(3, 8):
            await sheet.set_cell_value(f"A{i}", f"产品{chr(65 + i - 3)}")
            await sheet.set_cell_value(f"B{i}", random.randint(10, 100))
            await sheet.set_cell_value(f"C{i}", random.uniform(100, 1000))

        # 添加汇总
        await sheet.set_cell_value("A9", "总计")
        await sheet.set_cell_value("C9", "=SUM(C3:C7)")

        filename = f"批量文件_{file_id}.xlsx"
        await workbook.save(filename)
        return filename

    # 创建多个文件处理任务
    for i in range(1, 6):
        task = create_sample_file(i)
        file_tasks.append(task)

    # 并行处理所有任务
    results = await asyncio.gather(*file_tasks)

    print(f"批量处理完成，生成 {len(results)} 个文件:")
    for filename in results:
        print(f"  - {filename}")


async def async_with_timing() -> None:
    """异步处理性能测试"""
    print("\n异步处理性能测试...")

    start_time = time.time()

    # 创建异步工作簿
    workbook = AsyncWorkbook()
    await workbook.create()
    sheet = await workbook.create_worksheet("性能测试")

    # 批量异步操作

    # 设置大量数据
    set_value_tasks = []
    for row in range(1, 101):  # 100行
        for col in range(1, 11):  # 10列
            cell_ref = f"{chr(64 + col)}{row}"
            value = f"数据_{row}_{col}"
            set_value_tasks.append(sheet.set_cell_value(cell_ref, value))

    # 等待所有设置完成
    await asyncio.gather(*set_value_tasks)

    # 添加公式
    formula_tasks = []
    for row in range(1, 101):
        formula_tasks.append(sheet.set_cell_value(f"K{row}", f"=SUM(A{row}:J{row})"))

    # 等待所有公式设置完成
    await asyncio.gather(*formula_tasks)

    await asyncio.gather(*formula_tasks)

    # 保存
    await workbook.save("异步性能测试.xlsx")

    end_time = time.time()
    processing_time = end_time - start_time

    print("异步处理完成:")
    print(f"  - 处理时间: {processing_time:.2f} 秒")
    print("  - 单元格数量: 1000 个")
    print(f"  - 平均速度: {1000 / processing_time:.0f} 单元格/秒")


async def async_vs_sync_comparison() -> None:
    """异步与同步性能对比"""
    print("\n异步与同步性能对比...")

    # 同步处理
    def sync_processing() -> None:
        from src.symphra_excel import Workbook

        workbook = Workbook()
        sheet = workbook.create_worksheet("同步数据")

        for row in range(1, 51):
            for col in range(1, 6):
                cell_ref = f"{chr(64 + col)}{row}"
                value = f"数据_{row}_{col}"
                sheet.set_cell_value(cell_ref, value)

        workbook.save("同步性能测试.xlsx")

    # 测试同步处理
    sync_start = time.time()
    sync_processing()
    sync_time = time.time() - sync_start

    # 测试异步处理
    async def async_processing() -> None:
        workbook = AsyncWorkbook()
        await workbook.create()
        sheet = await workbook.create_worksheet("异步数据")

        tasks = []
        for row in range(1, 51):
            for col in range(1, 6):
                cell_ref = f"{chr(64 + col)}{row}"
                value = f"数据_{row}_{col}"
                tasks.append(sheet.set_cell_value(cell_ref, value))

        await asyncio.gather(*tasks)
        await workbook.save("异步性能测试对比.xlsx")

    async_start = time.time()
    await async_processing()
    async_time = time.time() - async_start

    print("性能对比结果:")
    print(f"  - 同步处理时间: {sync_time:.2f} 秒")
    print(f"  - 异步处理时间: {async_time:.2f} 秒")
    print(f"  - 性能提升: {((sync_time - async_time) / sync_time * 100):.1f}%")


async def async_memory_optimization() -> None:
    """异步内存优化处理"""
    print("\n异步内存优化处理...")

    from src.symphra_excel.utils.memory_manager import MemoryManager, MemoryStrategy

    # 创建内存管理器
    memory_manager = MemoryManager(strategy=MemoryStrategy.BATCHED)

    # 创建异步工作簿
    workbook = AsyncWorkbook()
    await workbook.create()

    # 注册到内存管理器
    memory_manager.register_object(workbook)

    sheet = await workbook.create_worksheet("内存优化数据")

    # 分批处理大量数据
    batch_size = 100
    total_rows = 1000

    for batch_start in range(0, total_rows, batch_size):
        print(
            f"处理批次: {batch_start // batch_size + 1}/{(total_rows - 1) // batch_size + 1}"
        )

        tasks = []
        for row in range(
            batch_start + 1, min(batch_start + batch_size + 1, total_rows + 1)
        ):
            tasks.append(sheet.set_cell_value(f"A{row}", f"行{row}"))
            tasks.append(sheet.set_cell_value(f"B{row}", row * 2))
            tasks.append(sheet.set_cell_value(f"C{row}", f"=B{row}*1.1"))

        # 等待当前批次完成
        await asyncio.gather(*tasks)

        # 优化内存
        memory_manager.optimize_memory()

        # 获取内存统计
        memory_usage = memory_manager.get_memory_usage_mb()
        print(f"  内存使用: {memory_usage:.2f} MB")

    # 保存文件
    await workbook.save("异步内存优化.xlsx")
    print("异步内存优化处理完成: 异步内存优化.xlsx")


async def error_handling_in_async() -> None:
    """异步错误处理示例"""
    print("\n异步错误处理示例...")

    async def risky_operation() -> str:
        """可能失败的操作"""
        workbook = AsyncWorkbook()
        await workbook.create()
        sheet = await workbook.create_worksheet("错误处理测试")

        # 正常操作
        await sheet.set_cell_value("A1", "正常数据")

        # 模拟可能的错误
        try:
            # 尝试加载不存在的文件
            await workbook.load("不存在的文件.xlsx")
        except FileNotFoundError as e:
            print(f"捕获到文件错误: {e}")
            # 继续处理，创建新文件
            await sheet.set_cell_value("A2", "文件未找到，创建新文件")

        # 模拟数据错误
        try:
            # 尝试设置无效数据（这里只是示例）
            invalid_data = None
            if invalid_data is None:
                raise ValueError("无效数据")
        except ValueError as e:
            print(f"捕获到数据错误: {e}")
            await sheet.set_cell_value("A3", "使用默认数据")

        await workbook.save("异步错误处理结果.xlsx")
        return "操作完成"

    try:
        result = await risky_operation()
        print(f"结果: {result}")
    except Exception as e:
        print(f"未预期的错误: {e}")


async def main() -> None:
    """主函数"""
    print("开始执行异步示例...")

    # 执行所有异步示例
    await basic_async_operations()
    await async_multiple_sheets()
    await async_batch_processing()
    await async_with_timing()
    await async_vs_sync_comparison()
    await async_memory_optimization()
    await error_handling_in_async()

    print("\n所有异步示例执行完成！")


if __name__ == "__main__":
    # 运行异步主函数
    asyncio.run(main())
