#!/usr/bin/env python3
"""
Symphra Excel 库 - 样式示例
演示如何使用各种样式功能
"""

from src.symphra_excel import Workbook, CellStyle, Color, PredefinedStyles


def _setup_styled_report_header(sheet) -> None:
    """设置带样式报告的标题"""
    # 设置标题
    sheet.merge_cells("A1:F1")
    sheet.set_cell_value("A1", "2024年第一季度销售报告")

    # 创建标题样式
    title_style = CellStyle()
    title_style.set_font(name="微软雅黑", size=18, bold=True, color=Color.RED)
    title_style.set_alignment(horizontal="center", vertical="center")
    sheet.apply_style("A1", title_style)


def _setup_styled_report_headers(sheet) -> None:
    """设置带样式报告的表头"""
    headers = ["日期", "产品", "地区", "数量", "单价", "销售额"]
    for i, header in enumerate(headers):
        cell_ref = f"{chr(65 + i)}3"
        sheet.set_cell_value(cell_ref, header)
        sheet.apply_style(cell_ref, PredefinedStyles.header_style())


def _add_styled_report_data(sheet, sales_data) -> None:
    """添加带样式报告的数据"""
    # 设置数据
    for row_idx, row_data in enumerate(sales_data, start=4):
        for col_idx, value in enumerate(row_data):
            cell_ref = f"{chr(65 + col_idx)}{row_idx}"
            sheet.set_cell_value(cell_ref, value)

            # 应用适当的样式
            if col_idx in [3, 4, 5]:  # 数量、单价、销售额
                sheet.apply_style(cell_ref, PredefinedStyles.currency_style())
            else:
                # 创建数据样式
                data_style = CellStyle()
                data_style.set_font(name="Arial", size=10)
                data_style.set_alignment(horizontal="center", vertical="center")
                sheet.apply_style(cell_ref, data_style)


def _add_styled_report_summary(sheet, sales_data) -> None:
    """添加带样式报告的汇总行"""
    last_row = len(sales_data) + 4
    sheet.set_cell_value(f"A{last_row}", "总计")
    sheet.apply_style(f"A{last_row}", PredefinedStyles.header_style())

    # 计算总计
    sheet.set_cell_value(f"F{last_row}", f"=SUM(F4:F{last_row - 1})")
    sheet.apply_style(f"F{last_row}", PredefinedStyles.currency_style())


def create_styled_report() -> None:
    """创建带样式的报告"""
    print("创建带样式的报告...")

    workbook = Workbook()
    sheet = workbook.create_worksheet("销售报告")

    # 设置标题
    _setup_styled_report_header(sheet)

    # 设置表头
    _setup_styled_report_headers(sheet)

    # 添加示例数据
    sales_data = [
        ["2025-01-15", "产品A", "华北", 150, 120.50, 18075],
        ["2025-01-16", "产品B", "华东", 200, 85.30, 17060],
        ["2025-01-17", "产品C", "华南", 120, 95.80, 11496],
        ["2025-01-18", "产品D", "西南", 180, 110.20, 19836],
        ["2025-01-19", "产品E", "东北", 90, 150.40, 13536],
    ]

    # 设置数据
    _add_styled_report_data(sheet, sales_data)

    # 添加汇总行
    _add_styled_report_summary(sheet, sales_data)

    # 设置列宽
    column_widths = [12, 12, 8, 8, 10, 12]
    for i, width in enumerate(column_widths):
        # sheet.set_column_width(chr(65 + i), width)  # 暂时注释掉，因为方法不存在
        pass

    workbook.save("样式报告示例.xlsx")
    print("带样式的报告已创建: 样式报告示例.xlsx")


def _setup_conditional_styling_headers(sheet) -> None:
    """设置条件样式示例的表头"""
    headers = ["产品", "目标", "实际", "完成率", "状态"]
    for i, header in enumerate(headers):
        cell_ref = f"{chr(65 + i)}1"
        sheet.set_cell_value(cell_ref, header)
        sheet.apply_style(cell_ref, PredefinedStyles.header_style())


def _get_status_style(completion_rate: float) -> tuple[str, CellStyle]:
    """根据完成率获取状态样式"""
    if completion_rate >= 1.0:
        status_text = "超额完成"
        status_style = CellStyle()
        status_style.set_font(name="Arial", size=10, bold=True, color=Color.WHITE)
        status_style.set_background_color(Color.YELLOW)
        status_style.set_alignment(horizontal="center", vertical="center")
    elif completion_rate >= 0.8:
        status_text = "完成良好"
        status_style = CellStyle()
        status_style.set_font(name="Arial", size=10, bold=True)
        status_style.set_background_color(Color.LIGHT_BLUE)
        status_style.set_alignment(horizontal="center", vertical="center")
    else:
        status_text = "需要改进"
        status_style = CellStyle()
        status_style.set_font(name="Arial", size=10, bold=True, color=Color.WHITE)
        status_style.set_background_color(Color.RED)
        status_style.set_alignment(horizontal="center", vertical="center")

    return status_text, status_style


def _add_conditional_styling_data(sheet, performance_data) -> None:
    """添加条件样式示例的数据"""
    # 设置数据和应用条件样式
    for row_idx, row_data in enumerate(performance_data, start=2):
        # 基本数据
        for col_idx, value in enumerate(row_data):
            cell_ref = f"{chr(65 + col_idx)}{row_idx}"
            sheet.set_cell_value(cell_ref, value)

        # 根据完成率设置状态样式
        completion_rate = (
            float(row_data[3]) if isinstance(row_data[3], (int, float)) else 0.0
        )
        status_cell = f"E{row_idx}"

        status_text, status_style = _get_status_style(completion_rate)
        sheet.set_cell_value(status_cell, status_text)
        sheet.apply_style(status_cell, status_style)


def create_conditional_styling() -> None:
    """创建条件样式示例"""
    print("\n创建条件样式示例...")

    workbook = Workbook()
    sheet = workbook.create_worksheet("条件样式")

    # 设置表头
    _setup_conditional_styling_headers(sheet)

    # 示例数据
    performance_data = [
        ["产品A", 1000, 1200, 1.2],
        ["产品B", 800, 600, 0.75],
        ["产品C", 1200, 1500, 1.25],
        ["产品D", 600, 400, 0.67],
        ["产品E", 1000, 1000, 1.0],
    ]

    # 设置数据和应用条件样式
    _add_conditional_styling_data(sheet, performance_data)

    # 设置列宽
    for i in range(5):
        # sheet.set_column_width(chr(65 + i), 12)  # 暂时注释掉，因为方法不存在
        pass

    workbook.save("条件样式示例.xlsx")
    print("条件样式示例已创建: 条件样式示例.xlsx")


def _setup_theme_styling_header(sheet, primary_color) -> None:
    """设置主题样式示例的标题"""
    # 设置标题
    sheet.merge_cells("A1:D1")
    sheet.set_cell_value("A1", "主题样式演示")

    # 创建基于主题的标题样式
    theme_title_style = CellStyle()
    theme_title_style.set_font(name="微软雅黑", size=16, bold=True, color=Color.WHITE)
    theme_title_style.set_background_color(primary_color)
    theme_title_style.set_alignment(horizontal="center", vertical="center")
    sheet.apply_style("A1", theme_title_style)


def _setup_theme_styling_subheaders(
    sheet, primary_color, secondary_color, accent_color
) -> tuple:
    """设置主题样式示例的副标题和样式"""
    # 设置副标题
    sheet.set_cell_value("A2", "主要信息")
    sheet.set_cell_value("C2", "次要信息")

    # 主要信息样式
    primary_style = CellStyle()
    primary_style.set_font(name="Arial", size=12, bold=True)
    primary_style.set_background_color(secondary_color)
    primary_style.set_alignment(horizontal="center", vertical="center")
    sheet.apply_range_style("A2:B2", primary_style)

    # 次要信息样式
    secondary_style = CellStyle()
    secondary_style.set_font(name="Arial", size=10)
    secondary_style.set_background_color(accent_color)
    secondary_style.set_alignment(horizontal="center", vertical="center")
    sheet.apply_range_style("C2:D2", secondary_style)

    return primary_style, secondary_style


def _add_theme_styling_data(sheet, primary_style, secondary_style) -> None:
    """添加主题样式示例的数据"""
    # 添加数据区域
    for i in range(3, 8):
        # 主要数据
        sheet.set_cell_value(f"A{i}", f"项目{i - 2}")
        sheet.set_cell_value(f"B{i}", f"值{i - 2}")

        # 次要数据
        sheet.set_cell_value(f"C{i}", f"备注{i - 2}")
        sheet.set_cell_value(f"D{i}", f"说明{i - 2}")

        # 应用样式
        sheet.apply_range_style(f"A{i}:B{i}", primary_style)
        sheet.apply_range_style(f"C{i}:D{i}", secondary_style)


def _apply_theme_styling_borders(sheet) -> None:
    """应用主题样式示例的边框"""
    # 设置边框
    border_style = CellStyle()
    border_style.set_border(
        left="thin",
        right="thin",
        top="thin",
        bottom="thin",
        left_color=Color.BLACK,
        right_color=Color.BLACK,
        top_color=Color.BLACK,
        bottom_color=Color.BLACK,
    )
    sheet.apply_range_style("A1:D7", border_style)


def create_theme_based_styling() -> None:
    """创建基于主题的样式"""
    print("\n创建基于主题的样式...")

    workbook = Workbook()
    sheet = workbook.create_worksheet("主题样式")

    # 获取主题颜色
    primary_color = Color.RED
    secondary_color = Color.LIGHT_BLUE
    accent_color = Color.BLACK

    # 设置标题
    _setup_theme_styling_header(sheet, primary_color)

    # 设置副标题
    primary_style, secondary_style = _setup_theme_styling_subheaders(
        sheet, primary_color, secondary_color, accent_color
    )

    # 添加数据区域
    _add_theme_styling_data(sheet, primary_style, secondary_style)

    # 设置边框
    _apply_theme_styling_borders(sheet)

    workbook.save("主题样式示例.xlsx")
    print("主题样式示例已创建: 主题样式示例.xlsx")


if __name__ == "__main__":
    create_styled_report()
    create_conditional_styling()
    create_theme_based_styling()
    print("\n所有样式示例创建完成！")
