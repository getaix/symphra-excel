#!/usr/bin/env python3
"""
Symphra Excel 库 - 模板示例
演示如何使用模板引擎生成Excel文件
"""

from src.symphra_excel import TemplateWorkbook, Workbook
from datetime import datetime, timedelta
from pathlib import Path
import base64
import random

LOGO_PLACEHOLDER_PNG = b"iVBORw0KGgoAAAANSUhEUgAAAAIAAAACCAYAAABytg0kAAAAE0lEQVR4nGMAAQAABQABDQottAAAAABJRU5ErkJggg=="


def _setup_budget_template(sheet) -> None:
    """设置预算报告模板结构"""
    # 设置模板结构
    sheet.merge_cells("A1:F1")
    sheet.set_cell_value("A1", "{{ report_title }}")

    sheet.merge_cells("A2:F2")
    sheet.set_cell_value("A2", "报告日期: {{ report_date }}")

    # 设置表头
    headers = ["项目", "预算", "实际", "差异", "完成率", "状态"]
    for i, header in enumerate(headers):
        sheet.set_cell_value(f"{chr(65 + i)}4", header)

    # 循环模板块
    sheet.set_cell_value("A5", "{% for item in items %}")
    sheet.set_cell_value("A6", "{{ item.name }}")
    sheet.set_cell_value("B6", "{{ item.budget }}")
    sheet.set_cell_value("C6", "{{ item.actual }}")
    sheet.set_cell_value("D6", "{{ item.difference }}")
    sheet.set_cell_value("E6", "{{ item.completion_rate }}")
    sheet.set_cell_value("F6", "{{ item.status }}")
    sheet.set_cell_value("A7", "{% endfor %}")

    # 添加汇总行
    sheet.set_cell_value("A9", "{% if show_total %}")
    sheet.set_cell_value("A10", "总计")
    sheet.set_cell_value("B10", "{{ total_budget }}")
    sheet.set_cell_value("C10", "{{ total_actual }}")
    sheet.set_cell_value("D10", "{{ total_difference }}")
    sheet.set_cell_value("A11", "{% endif %}")


def create_template_file() -> None:
    """创建模板文件"""
    print("创建模板文件...")

    workbook = Workbook()
    sheet = workbook.create_worksheet("报告模板")

    # 设置模板结构
    _setup_budget_template(sheet)

    # 保存模板
    workbook.save("预算报告模板.xlsx")
    print("模板文件已创建: 预算报告模板.xlsx")


def _prepare_budget_data() -> list:
    """准备预算数据"""
    from typing import TypedDict

    class BudgetItem(TypedDict):
        name: str
        budget: int
        actual: int
        difference: int
        completion_rate: str
        status: str

    budget_items: list[BudgetItem] = [
        {
            "name": "市场推广",
            "budget": 50000,
            "actual": 45000,
            "difference": 5000,
            "completion_rate": "90%",
            "status": "正常",
        },
        {
            "name": "研发投入",
            "budget": 80000,
            "actual": 85000,
            "difference": -5000,
            "completion_rate": "106%",
            "status": "超支",
        },
        {
            "name": "人员成本",
            "budget": 120000,
            "actual": 115000,
            "difference": 5000,
            "completion_rate": "96%",
            "status": "正常",
        },
        {
            "name": "办公费用",
            "budget": 30000,
            "actual": 25000,
            "difference": 5000,
            "completion_rate": "83%",
            "status": "节约",
        },
    ]
    return budget_items


def _calculate_budget_totals(budget_items) -> tuple:
    """计算预算汇总数据"""
    total_budget = sum(item["budget"] for item in budget_items)
    total_actual = sum(item["actual"] for item in budget_items)
    total_difference = total_budget - total_actual
    return total_budget, total_actual, total_difference


def generate_budget_report() -> None:
    """使用模板生成预算报告"""
    print("\n使用模板生成预算报告...")

    # 创建模板文件（如果不存在）
    try:
        template = TemplateWorkbook.load_template("预算报告模板.xlsx")
    except FileNotFoundError:
        create_template_file()
        template = TemplateWorkbook.load_template("预算报告模板.xlsx")

    # 准备数据
    budget_items = _prepare_budget_data()
    total_budget, total_actual, total_difference = _calculate_budget_totals(
        budget_items
    )

    # 渲染模板
    context = {
        "report_title": "2024年第一季度预算执行报告",
        "report_date": datetime.now().strftime("%Y年%m月%d日"),
        "items": budget_items,
        "show_total": True,
        "total_budget": total_budget,
        "total_actual": total_actual,
        "total_difference": total_difference,
    }

    workbook = template.render(context)

    # 保存结果
    output_filename = f"预算报告_{datetime.now().strftime('%Y%m%d')}.xlsx"
    workbook.save(output_filename)
    print(f"预算报告已生成: {output_filename}")


def _setup_sales_template(sheet) -> None:
    """设置销售报告模板结构"""
    # 设置模板结构
    sheet.merge_cells("A1:H1")
    sheet.set_cell_value("A1", "{{ company_name }}")

    sheet.merge_cells("A2:H2")
    sheet.set_cell_value("A2", "{{ report_title }}")

    sheet.merge_cells("A3:H3")
    sheet.set_cell_value("A3", "报告期间: {{ start_date }} 至 {{ end_date }}")

    # 设置统计信息
    sheet.set_cell_value("A5", "总销售额:")
    sheet.set_cell_value("B5", "{{ total_sales }}")

    sheet.set_cell_value("A6", "总订单数:")
    sheet.set_cell_value("B6", "{{ total_orders }}")

    sheet.set_cell_value("A7", "平均订单金额:")
    sheet.set_cell_value("B7", "{{ avg_order_amount }}")

    # 设置详细数据表头
    sheet.set_cell_value("A9", "日期")
    sheet.set_cell_value("B9", "销售员")
    sheet.set_cell_value("C9", "客户")
    sheet.set_cell_value("D9", "产品")
    sheet.set_cell_value("E9", "数量")
    sheet.set_cell_value("F9", "单价")
    sheet.set_cell_value("G9", "金额")
    sheet.set_cell_value("H9", "状态")

    # 设置数据行模板
    sheet.set_cell_value("A10", "{% for sale in sales %}")
    sheet.set_cell_value("A11", "{{ sale.date }}")
    sheet.set_cell_value("B11", "{{ sale.salesperson }}")
    sheet.set_cell_value("C11", "{{ sale.customer }}")
    sheet.set_cell_value("D11", "{{ sale.product }}")
    sheet.set_cell_value("E11", "{{ sale.quantity }}")
    sheet.set_cell_value("F11", "{{ sale.unit_price }}")
    sheet.set_cell_value("G11", "{{ sale.amount }}")
    sheet.set_cell_value("H11", "{{ sale.status }}")
    sheet.set_cell_value("A12", "{% endfor %}")


def _calculate_sales_statistics(sales_data) -> tuple:
    """计算销售统计数据"""
    total_sales = sum(
        float(sale["amount"]) if isinstance(sale["amount"], (int, float)) else 0
        for sale in sales_data
    )
    total_orders = len(sales_data)
    avg_order_amount = total_sales / total_orders if total_orders > 0 else 0
    return total_sales, total_orders, avg_order_amount


def generate_sales_report_with_template() -> None:
    """使用模板生成销售报告"""
    print("\n使用模板生成销售报告...")

    # 创建销售报告模板
    workbook = Workbook()
    sheet = workbook.create_worksheet("销售报告")

    # 设置模板结构
    _setup_sales_template(sheet)

    # 保存模板
    workbook.save("销售报告模板.xlsx")

    # 生成示例数据
    sales_data = generate_sales_data()

    # 计算统计信息
    total_sales, total_orders, avg_order_amount = _calculate_sales_statistics(
        sales_data
    )

    # 加载模板并渲染
    template = TemplateWorkbook.load_template("销售报告模板.xlsx")

    context = {
        "company_name": "示例科技有限公司",
        "report_title": "月度销售报告",
        "start_date": "2025-01-01",
        "end_date": "2025-01-31",
        "total_sales": f"¥{total_sales:,.2f}",
        "total_orders": total_orders,
        "avg_order_amount": f"¥{avg_order_amount:,.2f}",
        "sales": sales_data,
    }

    workbook = template.render(context)
    workbook.save("生成的销售报告.xlsx")
    print("销售报告已生成: 生成的销售报告.xlsx")


def generate_sales_data() -> list[dict[str, object]]:
    """生成销售数据"""
    salespeople = ["张三", "李四", "王五", "赵六", "钱七"]
    customers = ["客户A", "客户B", "客户C", "客户D", "客户E"]
    products = ["产品A", "产品B", "产品C", "产品D", "产品E"]
    statuses = ["已完成", "处理中", "已发货"]

    sales_data = []
    start_date = datetime(2024, 1, 1)

    for i in range(20):
        date = start_date + timedelta(days=i)
        quantity = random.randint(1, 10)
        unit_price = random.uniform(50, 200)
        amount = quantity * unit_price

        sale = {
            "date": date.strftime("%Y-%m-%d"),
            "salesperson": random.choice(salespeople),
            "customer": random.choice(customers),
            "product": random.choice(products),
            "quantity": quantity,
            "unit_price": f"¥{unit_price:.2f}",
            "amount": amount,
            "status": random.choice(statuses),
        }
        sales_data.append(sale)

    return sales_data


def _setup_advanced_template(sheet) -> None:
    """设置高级模板结构"""
    # 使用复杂的模板语法
    sheet.merge_cells("A1:E1")
    sheet.set_cell_value("A1", "{{ title | upper }}")

    sheet.merge_cells("A2:E2")
    sheet.set_cell_value(
        "A2", '生成时间: {{ current_time.strftime("%Y-%m-%d %H:%M:%S") }}'
    )

    # 条件显示
    sheet.set_cell_value("A4", "{% if show_summary %}")
    sheet.set_cell_value("A5", "汇总信息:")
    sheet.set_cell_value("B5", "{{ summary.total }}")
    sheet.set_cell_value("A6", "{% endif %}")

    # 循环处理
    sheet.set_cell_value("A8", "{% for item in items %}")
    sheet.set_cell_value("A9", "{{ loop.index }}")
    sheet.set_cell_value("B9", "{{ item.name }}")
    sheet.set_cell_value("C9", "{{ item.value }}")
    sheet.set_cell_value("D9", "{{ item.value * 1.1 }}")  # 增加10%
    sheet.set_cell_value("E9", "{% if item.value > 50 %}高{% else %}低{% endif %}")
    sheet.set_cell_value("A10", "{% endfor %}")

    # 图片占位符示例
    sheet.set_cell_value("A12", "{{ insert_image(logo_path, width=80, height=40) }}")

    # 数学统计（由上下文预计算）
    sheet.set_cell_value("A14", "统计:")
    sheet.set_cell_value("B14", "总和: {{ stats.sum }}")
    sheet.set_cell_value("B15", "平均: {{ stats.avg }}")
    sheet.set_cell_value("B16", "最大: {{ stats.max }}")
    sheet.set_cell_value("B17", "最小: {{ stats.min }}")


def _prepare_advanced_data() -> list:
    """准备高级模板数据"""
    from typing import TypedDict

    class Item(TypedDict):
        name: str
        value: int

    items: list[Item] = [
        {"name": "项目A", "value": 45},
        {"name": "项目B", "value": 78},
        {"name": "项目C", "value": 23},
        {"name": "项目D", "value": 89},
        {"name": "项目E", "value": 56},
    ]
    return items


def _calculate_advanced_stats(items) -> dict:
    """计算高级模板统计数据"""
    return {
        "sum": sum(item["value"] for item in items),
        "avg": round(sum(item["value"] for item in items) / len(items), 2),
        "max": max(item["value"] for item in items),
        "min": min(item["value"] for item in items),
    }


def advanced_template_features() -> None:
    """高级模板功能示例"""
    print("\n高级模板功能示例...")

    # 创建高级模板
    workbook = Workbook()
    sheet = workbook.create_worksheet("高级模板")

    # 设置模板结构
    _setup_advanced_template(sheet)

    # 保存模板
    workbook.save("高级模板.xlsx")

    # 准备复杂数据
    items = _prepare_advanced_data()
    stats = _calculate_advanced_stats(items)

    # 渲染模板
    template = TemplateWorkbook.load_template("高级模板.xlsx")

    logo_path = Path("logo.png")
    if not logo_path.exists():
        logo_path.write_bytes(base64.b64decode(LOGO_PLACEHOLDER_PNG))

    context = {
        "title": "高级模板演示",
        "current_time": datetime.now(),
        "show_summary": True,
        "summary": {"total": sum(item["value"] for item in items)},
        "items": items,
        "stats": stats,
        "logo_path": str(logo_path),
    }

    workbook = template.render(context)
    workbook.save("高级模板结果.xlsx")
    print("高级模板结果已生成: 高级模板结果.xlsx")


if __name__ == "__main__":
    generate_budget_report()
    generate_sales_report_with_template()
    advanced_template_features()
    print("\n所有模板示例创建完成！")
