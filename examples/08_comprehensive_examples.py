#!/usr/bin/env python3
"""
Symphra Excel 库 - 综合示例
展示如何结合使用多个模块创建复杂的Excel应用
"""

from src.symphra_excel import (
    Workbook,
    TemplateEngine,
    AsyncWorkbook,
    MemoryOptimizedWorkbook,
)
import asyncio
import time
import random
from datetime import datetime, timedelta


def generate_sales_data(num_records=1000):
    """生成销售数据"""
    products = [
        "笔记本电脑",
        "智能手机",
        "平板电脑",
        "智能手表",
        "耳机",
        "键盘",
        "鼠标",
        "显示器",
    ]
    regions = ["华北", "华东", "华南", "西南", "东北"]
    salespeople = ["张三", "李四", "王五", "赵六", "钱七", "孙八", "周九", "吴十"]

    data = []
    base_date = datetime(2024, 1, 1)

    for i in range(num_records):
        date = base_date + timedelta(days=random.randint(0, 365))
        data.append(
            {
                "ID": i + 1,
                "Date": date.strftime("%Y-%m-%d"),
                "Product": random.choice(products),
                "Region": random.choice(regions),
                "Salesperson": random.choice(salespeople),
                "Quantity": random.randint(1, 50),
                "Unit_Price": round(random.uniform(100, 5000), 2),
                "Total_Amount": 0,  # 将计算
                "Status": random.choice(["已完成", "处理中", "已取消"]),
            }
        )

    # 计算总金额
    for record in data:
        record["Total_Amount"] = round(record["Quantity"] * record["Unit_Price"], 2)

    return data


def _generate_comprehensive_sales_data(sales_sheet, sales_data):
    """生成综合销售数据"""
    # 设置表头
    headers = ["ID", "日期", "产品", "地区", "销售员", "数量", "单价", "总金额", "状态"]
    for col, header in enumerate(headers, 1):
        sales_sheet.set_cell_value(f"{chr(64 + col)}1", header)

    # 批量设置数据
    data_rows = []
    for record in sales_data:
        data_rows.append(
            [
                record["ID"],
                record["Date"],
                record["Product"],
                record["Region"],
                record["Salesperson"],
                record["Quantity"],
                record["Unit_Price"],
                record["Total_Amount"],
                record["Status"],
            ]
        )

    sales_sheet.set_range_values("A2", data_rows)


def _create_comprehensive_summary_sheet(summary_sheet, sales_data):
    """创建综合汇总统计工作表"""
    # 计算统计数据
    total_sales = sum(record["Total_Amount"] for record in sales_data)
    total_quantity = sum(record["Quantity"] for record in sales_data)
    avg_price = total_sales / total_quantity if total_quantity > 0 else 0

    # 设置汇总数据
    summary_sheet.set_cell_value("A1", "销售汇总报告")
    summary_sheet.merge_cells("A1:C1")

    summary_sheet.set_cell_value("A3", "总销售额:")
    summary_sheet.set_cell_value("B3", f"¥{total_sales:,.2f}")

    summary_sheet.set_cell_value("A4", "总销售数量:")
    summary_sheet.set_cell_value("B4", total_quantity)

    summary_sheet.set_cell_value("A5", "平均单价:")
    summary_sheet.set_cell_value("B5", f"¥{avg_price:,.2f}")

    summary_sheet.set_cell_value("A6", "记录总数:")
    summary_sheet.set_cell_value("B6", len(sales_data))


def _add_region_statistics(summary_sheet, sales_data):
    """添加地区统计"""
    region_stats = {}
    for record in sales_data:
        region = record["Region"]
        if region not in region_stats:
            region_stats[region] = {"amount": 0, "count": 0}
        region_stats[region]["amount"] += record["Total_Amount"]
        region_stats[region]["count"] += 1

    summary_sheet.set_cell_value("A8", "地区销售统计")
    summary_sheet.set_cell_value("A9", "地区")
    summary_sheet.set_cell_value("B9", "销售额")
    summary_sheet.set_cell_value("C9", "订单数")

    row = 10
    for region, stats in region_stats.items():
        summary_sheet.set_cell_value(f"A{row}", region)
        summary_sheet.set_cell_value(f"B{row}", f"¥{stats['amount']:,.2f}")
        summary_sheet.set_cell_value(f"C{row}", stats["count"])
        row += 1


def _add_product_statistics(summary_sheet, sales_data):
    """添加产品统计"""
    product_stats = {}
    for record in sales_data:
        product = record["Product"]
        if product not in product_stats:
            product_stats[product] = {"amount": 0, "quantity": 0}
        product_stats[product]["amount"] += record["Total_Amount"]
        product_stats[product]["quantity"] += record["Quantity"]

    summary_sheet.set_cell_value("E8", "产品销售统计")
    summary_sheet.set_cell_value("E9", "产品")
    summary_sheet.set_cell_value("F9", "销售额")
    summary_sheet.set_cell_value("G9", "销售数量")

    row = 10
    for product, stats in product_stats.items():
        summary_sheet.set_cell_value(f"E{row}", product)
        summary_sheet.set_cell_value(f"F{row}", f"¥{stats['amount']:,.2f}")
        summary_sheet.set_cell_value(f"G{row}", stats["quantity"])
        row += 1


def create_comprehensive_report():
    """创建综合报告"""
    print("创建综合销售报告...")

    # 创建工作簿
    workbook = Workbook()

    # 1. 销售数据工作表
    sales_sheet = workbook.create_worksheet("销售数据")

    # 生成销售数据
    sales_data = generate_sales_data(2000)

    # 生成销售数据
    _generate_comprehensive_sales_data(sales_sheet, sales_data)

    # 2. 汇总统计工作表
    summary_sheet = workbook.create_worksheet("汇总统计")

    # 创建汇总统计工作表
    _create_comprehensive_summary_sheet(summary_sheet, sales_data)

    # 添加地区统计
    _add_region_statistics(summary_sheet, sales_data)

    # 添加产品统计
    _add_product_statistics(summary_sheet, sales_data)

    # 保存工作簿
    workbook.save("综合销售报告.xlsx")
    print("综合销售报告创建完成: 综合销售报告.xlsx")


def _setup_template_structure(template_sheet):
    """设置模板结构"""
    # 设置模板结构
    template_sheet.merge_cells("A1:H1")
    template_sheet.set_cell_value("A1", "{{ report_title }}")

    template_sheet.set_cell_value("A3", "报告日期: {{ report_date }}")
    template_sheet.set_cell_value("A4", "报告人: {{ reporter }}")

    template_sheet.set_cell_value("A6", "销售数据:")
    template_sheet.set_cell_value("A7", "ID")
    template_sheet.set_cell_value("B7", "日期")
    template_sheet.set_cell_value("C7", "产品")
    template_sheet.set_cell_value("D7", "地区")
    template_sheet.set_cell_value("E7", "销售员")
    template_sheet.set_cell_value("F7", "数量")
    template_sheet.set_cell_value("G7", "单价")
    template_sheet.set_cell_value("H7", "总金额")


def create_template_based_report():
    """基于模板的报告"""
    print("\n创建基于模板的报告...")

    # 创建模板工作簿
    template_workbook = Workbook()
    template_sheet = template_workbook.create_worksheet("模板")

    # 设置模板结构
    _setup_template_structure(template_sheet)

    # 保存模板到内存
    template_data = template_workbook.save_to_memory()

    # 创建模板引擎
    template_engine = TemplateEngine()
    template_engine.load_template(template_data)

    # 准备数据
    sales_data = generate_sales_data(100)

    context = {
        "report_title": "月度销售报告",
        "report_date": datetime.now().strftime("%Y年%m月%d日"),
        "reporter": "销售部门",
        "sales_data": sales_data,
    }

    # 渲染模板
    result_workbook = template_engine.render(context)
    result_workbook.save("模板化销售报告.xlsx")
    print("模板化销售报告创建完成: 模板化销售报告.xlsx")


async def _create_async_sales_sheet(async_workbook):
    """创建异步销售数据工作表"""
    sheet = await async_workbook.create_worksheet_async("销售数据")
    sales_data = generate_sales_data(500)

    # 设置表头
    headers = ["ID", "日期", "产品", "地区", "销售员", "数量", "单价", "总金额"]
    for col, header in enumerate(headers, 1):
        await sheet.set_cell_value_async(f"{chr(64 + col)}1", header)

    # 批量设置数据
    data_rows = []
    for record in sales_data:
        data_rows.append(
            [
                record["ID"],
                record["Date"],
                record["Product"],
                record["Region"],
                record["Salesperson"],
                record["Quantity"],
                record["Unit_Price"],
                record["Total_Amount"],
            ]
        )

    await sheet.set_range_values_async("A2", data_rows)
    return sheet


async def _create_async_inventory_sheet(async_workbook):
    """创建异步库存数据工作表"""
    sheet = await async_workbook.create_worksheet_async("库存数据")

    # 设置表头
    headers = ["产品ID", "产品名称", "当前库存", "安全库存", "状态"]
    for col, header in enumerate(headers, 1):
        await sheet.set_cell_value_async(f"{chr(64 + col)}1", header)

    # 生成库存数据
    products = ["笔记本电脑", "智能手机", "平板电脑", "智能手表", "耳机"]
    inventory_data = []
    for i, product in enumerate(products, 2):
        current_stock = random.randint(10, 200)
        safety_stock = random.randint(20, 50)
        status = "充足" if current_stock > safety_stock else "需要补货"

        inventory_data.append(
            [f"P{i - 1:03d}", product, current_stock, safety_stock, status]
        )

    await sheet.set_range_values_async("A2", inventory_data)
    return sheet


async def _create_async_summary_sheet(async_workbook):
    """创建异步汇总分析工作表"""
    sheet = await async_workbook.create_worksheet_async("汇总分析")

    # 设置汇总数据
    await sheet.set_cell_value_async("A1", "销售与库存汇总")
    await sheet.merge_cells_async("A1:D1")

    await sheet.set_cell_value_async("A3", "总销售额:")
    await sheet.set_cell_value_async("B3", f"¥{random.randint(100000, 1000000):,}")

    await sheet.set_cell_value_async("A4", "总库存价值:")
    await sheet.set_cell_value_async("B4", f"¥{random.randint(50000, 500000):,}")

    await sheet.set_cell_value_async("A5", "库存周转率:")
    await sheet.set_cell_value_async("B5", f"{random.randint(5, 15)}次/年")

    return sheet


async def create_async_comprehensive_report():
    """异步创建综合报告"""
    print("\n异步创建综合报告...")

    # 创建异步工作簿
    async_workbook = AsyncWorkbook()

    # 并行创建所有工作表
    tasks = [
        _create_async_sales_sheet(async_workbook),
        _create_async_inventory_sheet(async_workbook),
        _create_async_summary_sheet(async_workbook),
    ]

    start_time = time.time()
    await asyncio.gather(*tasks)
    processing_time = time.time() - start_time

    # 保存工作簿
    await async_workbook.save_async("异步综合报告.xlsx")
    print(f"异步综合报告创建完成: 异步综合报告.xlsx (耗时: {processing_time:.3f} 秒)")


def _create_large_data_generator():
    """创建大数据生成器"""

    def large_data_generator():
        """生成大量数据"""
        for i in range(10000):
            yield [
                i + 1,
                f"Product_{i + 1:06d}",
                f"Category_{(i % 50) + 1}",
                f"Region_{(i % 10) + 1}",
                round(random.uniform(10, 1000), 2),
                random.randint(1, 100),
                round(random.uniform(100, 5000), 2),
                "Active" if i % 10 != 0 else "Inactive",
            ]

    return large_data_generator


def _create_memory_summary_sheet(memory_workbook):
    """创建内存优化报告的汇总表"""
    summary_sheet = memory_workbook.create_worksheet("汇总")

    # 设置汇总数据
    summary_sheet.set_cell_value("A1", "大数据汇总")
    summary_sheet.merge_cells("A1:C1")

    summary_sheet.set_cell_value("A3", "总记录数:")
    summary_sheet.set_cell_value("B3", "10,000")

    summary_sheet.set_cell_value("A4", "平均价格:")
    summary_sheet.set_cell_value("B4", "¥505.00")

    summary_sheet.set_cell_value("A5", "数据生成时间:")
    summary_sheet.set_cell_value("B5", datetime.now().strftime("%Y-%m-%d %H:%M:%S"))

    return summary_sheet


def create_memory_optimized_report():
    """内存优化报告"""
    print("\n创建内存优化报告...")

    # 创建内存优化工作簿
    memory_workbook = MemoryOptimizedWorkbook()

    # 获取大数据生成器
    large_data_generator = _create_large_data_generator()

    # 使用流式处理创建大数据表
    memory_workbook.create_sheet_with_streaming(
        "大数据表",
        data_iterator=large_data_generator(),
        batch_size=1000,
        memory_strategy="streaming",
    )

    # 创建汇总表
    _create_memory_summary_sheet(memory_workbook)

    # 保存工作簿
    memory_workbook.save("内存优化大数据报告.xlsx")
    print("内存优化大数据报告创建完成: 内存优化大数据报告.xlsx")


def _create_styled_sales_data(sales_sheet, sales_data):
    """创建带样式的销售数据"""
    # 设置样式表头
    headers = ["ID", "日期", "产品", "地区", "销售员", "数量", "单价", "总金额", "状态"]
    for col, header in enumerate(headers, 1):
        cell = f"{chr(64 + col)}1"
        sales_sheet.set_cell_value(cell, header)
        # 设置表头样式（这里简化处理，实际可以设置更复杂的样式）

    # 设置数据
    data_rows = []
    for record in sales_data:
        data_rows.append(
            [
                record["ID"],
                record["Date"],
                record["Product"],
                record["Region"],
                record["Salesperson"],
                record["Quantity"],
                record["Unit_Price"],
                record["Total_Amount"],
                record["Status"],
            ]
        )

    sales_sheet.set_range_values("A2", data_rows)


def _create_chart_analysis_sheet(chart_sheet):
    """创建图表分析工作表"""
    # 设置图表数据
    chart_sheet.set_cell_value("A1", "产品销售对比")
    chart_sheet.merge_cells("A1:C1")

    chart_sheet.set_cell_value("A3", "产品")
    chart_sheet.set_cell_value("B3", "销售额")
    chart_sheet.set_cell_value("C3", "数量")

    # 简化的产品统计
    products = ["笔记本电脑", "智能手机", "平板电脑", "智能手表", "耳机"]
    for i, product in enumerate(products, 4):
        chart_sheet.set_cell_value(f"A{i}", product)
        chart_sheet.set_cell_value(f"B{i}", random.randint(10000, 100000))
        chart_sheet.set_cell_value(f"C{i}", random.randint(50, 500))

    # 创建图片
    try:
        from PIL import Image
        import io

        # 创建示例图表图片
        img = Image.new("RGB", (400, 300), "lightblue")
        img_buffer = io.BytesIO()
        img.save(img_buffer, format="PNG")

        # 插入图片
        chart_sheet.insert_image("E3", img_buffer.getvalue(), width=400, height=300)

    except ImportError:
        chart_sheet.set_cell_value("E3", "图表图片 (需要PIL库)")


def create_styled_comprehensive_report():
    """创建带样式的综合报告"""
    print("\n创建带样式的综合报告...")

    # 创建工作簿
    workbook = Workbook()

    # 创建销售数据工作表
    sales_sheet = workbook.create_worksheet("销售数据")

    # 生成数据
    sales_data = generate_sales_data(100)

    # 创建带样式的销售数据
    _create_styled_sales_data(sales_sheet, sales_data)

    # 创建图表工作表
    chart_sheet = workbook.create_worksheet("图表分析")

    # 创建图表分析工作表
    _create_chart_analysis_sheet(chart_sheet)

    # 保存工作簿
    workbook.save("带样式的综合报告.xlsx")
    print("带样式的综合报告创建完成: 带样式的综合报告.xlsx")


def _prepare_test_data(test_data):
    """准备测试数据"""
    headers = ["ID", "日期", "产品", "地区", "销售员", "数量", "单价", "总金额"]
    data_rows = []
    for record in test_data:
        data_rows.append(
            [
                record["ID"],
                record["Date"],
                record["Product"],
                record["Region"],
                record["Salesperson"],
                record["Quantity"],
                record["Unit_Price"],
                record["Total_Amount"],
            ]
        )
    return headers, data_rows


def _create_normal_workbook_test(test_data):
    """创建普通工作簿测试"""
    start_time = time.time()
    normal_workbook = Workbook()
    normal_sheet = normal_workbook.create_worksheet("普通数据")

    # 设置数据
    headers, data_rows = _prepare_test_data(test_data)
    normal_sheet.set_range_values("A1", [headers] + data_rows)

    normal_time = time.time() - start_time
    return normal_time


def _create_memory_optimized_test(test_data):
    """创建内存优化工作簿测试"""
    start_time = time.time()

    def data_generator():
        for record in test_data:
            yield [
                record["ID"],
                record["Date"],
                record["Product"],
                record["Region"],
                record["Salesperson"],
                record["Quantity"],
                record["Unit_Price"],
                record["Total_Amount"],
            ]

    memory_workbook = MemoryOptimizedWorkbook()
    memory_workbook.create_sheet_with_streaming(
        "内存优化数据", data_generator(), batch_size=100
    )

    memory_time = time.time() - start_time
    return memory_time


def performance_comparison_comprehensive():
    """综合性能对比"""
    print("\n综合性能对比...")

    # 测试数据量
    data_sizes = [100, 500, 1000]

    for size in data_sizes:
        print(f"\n测试数据量: {size} 条记录")

        # 生成测试数据
        test_data = generate_sales_data(size)

        # 普通工作簿测试
        normal_time = _create_normal_workbook_test(test_data)

        # 内存优化工作簿测试
        memory_time = _create_memory_optimized_test(test_data)

        print(f"  普通工作簿: {normal_time:.3f} 秒")
        print(f"  内存优化工作簿: {memory_time:.3f} 秒")

        if normal_time > 0:
            improvement = ((normal_time - memory_time) / normal_time) * 100
            print(f"  性能提升: {improvement:.1f}%")


async def run_async_examples():
    """运行异步示例"""
    print("运行异步示例...")
    await create_async_comprehensive_report()


if __name__ == "__main__":
    print("开始执行综合示例...")

    # 运行基本示例
    create_comprehensive_report()
    create_template_based_report()
    create_memory_optimized_report()
    create_styled_comprehensive_report()
    performance_comparison_comprehensive()

    # 运行异步示例
    asyncio.run(run_async_examples())

    print("\n所有综合示例执行完成！")
