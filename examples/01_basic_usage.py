#!/usr/bin/env python3
"""
Symphra Excel 库 - 简单示例
演示基本的Excel文件创建和数据写入
"""

from src.symphra_excel import Workbook


def create_simple_excel() -> None:
    """创建简单的Excel文件"""
    print("创建简单Excel文件...")

    # 创建工作簿
    workbook = Workbook()

    # 创建工作表
    sheet = workbook.create_worksheet("员工信息")

    # 设置表头
    sheet.set_cell_value("A1", "姓名")
    sheet.set_cell_value("B1", "年龄")
    sheet.set_cell_value("C1", "部门")
    sheet.set_cell_value("D1", "工资")

    # 设置数据
    employees = [
        ["张三", 28, "技术部", 15000],
        ["李四", 32, "销售部", 12000],
        ["王五", 25, "市场部", 10000],
        ["赵六", 30, "人事部", 11000],
        ["钱七", 29, "财务部", 13000],
    ]

    for i, employee in enumerate(employees, start=2):
        sheet.set_cell_value(f"A{i}", employee[0])
        sheet.set_cell_value(f"B{i}", employee[1])
        sheet.set_cell_value(f"C{i}", employee[2])
        sheet.set_cell_value(f"D{i}", employee[3])

    # 保存文件
    workbook.save("简单示例.xlsx")
    print("简单Excel文件已创建: 简单示例.xlsx")


def create_with_formulas() -> None:
    """创建带公式的Excel文件"""
    print("\n创建带公式的Excel文件...")

    workbook = Workbook()
    sheet = workbook.create_worksheet("销售统计")

    # 设置产品数据
    sheet.set_cell_value("A1", "产品名称")
    sheet.set_cell_value("B1", "单价")
    sheet.set_cell_value("C1", "数量")
    sheet.set_cell_value("D1", "销售额")

    products = [
        ["产品A", 100, 50],
        ["产品B", 200, 30],
        ["产品C", 150, 40],
        ["产品D", 80, 60],
    ]

    for i, product in enumerate(products, start=2):
        sheet.set_cell_value(f"A{i}", product[0])
        sheet.set_cell_value(f"B{i}", product[1])
        sheet.set_cell_value(f"C{i}", product[2])
        # 设置公式计算销售额
        sheet.set_cell_value(f"D{i}", f"=B{i}*C{i}")

    # 添加总计
    sheet.set_cell_value("A6", "总计")
    sheet.set_cell_value("D6", "=SUM(D2:D5)")

    workbook.save("公式示例.xlsx")
    print("带公式的Excel文件已创建: 公式示例.xlsx")


def create_with_range() -> None:
    """使用范围操作创建Excel文件"""
    print("\n使用范围操作创建Excel文件...")

    workbook = Workbook()
    sheet = workbook.create_worksheet("数据表")

    # 批量设置数据
    data = [
        ["月份", "收入", "支出", "利润"],
        ["1月", 50000, 30000, 20000],
        ["2月", 60000, 35000, 25000],
        ["3月", 55000, 32000, 23000],
        ["4月", 70000, 40000, 30000],
        ["5月", 65000, 38000, 27000],
        ["6月", 80000, 45000, 35000],
    ]

    # 使用范围设置数据
    sheet.set_range_values("A1:D7", data)  # type: ignore

    # 添加平均行
    sheet.set_cell_value("A8", "平均")
    sheet.set_cell_value("B8", "=AVERAGE(B2:B7)")
    sheet.set_cell_value("C8", "=AVERAGE(C2:C7)")
    sheet.set_cell_value("D8", "=AVERAGE(D2:D7)")

    workbook.save("范围操作示例.xlsx")
    print("范围操作Excel文件已创建: 范围操作示例.xlsx")


if __name__ == "__main__":
    create_simple_excel()
    create_with_formulas()
    create_with_range()
    print("\n所有示例文件创建完成！")
