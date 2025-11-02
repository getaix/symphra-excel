"""
修复版到货验收单模板渲染示例

问题分析:
1. 原模板缺少 {% for %}...{% endfor %} 循环标记
2. 图片语法不匹配: 模板用 {% img var %}, 代码期望 {{ insert_image(var) }}
3. delete_rows 导致样式丢失

解决方案:
暂时使用手动渲染方式，逐个单元格替换变量并保留样式
"""

import json
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).parent.parent))

from openpyxl import load_workbook
from openpyxl.drawing.image import Image as OpenpyxlImage
from jinja2 import Template


def render_arrival_inspection_manual():
    """使用手动方式渲染模板（保留样式）"""

    # 路径
    data_file = Path("examples/templates/data.json")
    template_file = Path("examples/templates/到货验收单.xlsx")
    output_file = Path("examples/templates/到货验收单_手动渲染.xlsx")
    image_file = Path("examples/templates/img.png")

    print("=" * 60)
    print("到货验收单手动渲染示例（保留样式）")
    print("=" * 60)

    # 读取数据
    print(f"\n1. 读取数据: {data_file}")
    with open(data_file, "r", encoding="utf-8") as f:
        data = json.load(f)

    print(f"   ✓ 到货明细: {len(data['arrival_details'])} 项")
    print(f"   ✓ 验收情况: {len(data['acceptance_details'])} 项")

    # 加载模板
    print(f"\n2. 加载模板: {template_file}")
    wb = load_workbook(str(template_file))
    sheet = wb.active
    print(f"   ✓ 工作表: {sheet.title}")

    # 渲染简单变量（第1-2行）
    print("\n3. 渲染简单变量...")
    simple_vars = {
        "project_name": data["project_name"],
        "arrival_time": data["arrival_time"],
        "receiver": data["receiver"],
        "supplier_opinion": data["supplier_opinion"],
        "construction_opinion": data["construction_opinion"],
        "supervision_opinion": data["supervision_opinion"],
        "owner_opinion": data["owner_opinion"],
        "supplier_acceptance_time": data["supplier_acceptance_time"],
        "construction_acceptance_time": data["construction_acceptance_time"],
        "supervision_acceptance_time": data["supervision_acceptance_time"],
        "owner_acceptance_time": data["owner_acceptance_time"],
    }

    for row in sheet.iter_rows():
        for cell in row:
            if cell.value and isinstance(cell.value, str):
                if "{{" in cell.value and "}}" in cell.value:
                    # 跳过循环变量
                    if "loop.index" in cell.value or "item." in cell.value:
                        continue
                    # 渲染 Jinja2 变量
                    try:
                        template = Template(cell.value)
                        cell.value = template.render(**simple_vars)
                    except:
                        pass  # 跳过无法渲染的变量

    print("   ✓ 已渲染标题、时间、收货人等字段")

    # 渲染到货明细循环（第4行为模板行）
    print("\n4. 渲染到货明细循环...")
    template_row = 4  # 第4行是到货明细的模板
    num_items = len(data["arrival_details"])

    # 复制模板行样式
    for i in range(num_items - 1):
        sheet.insert_rows(template_row + 1)
        # 复制样式和公式
        for col_idx, cell in enumerate(sheet[template_row], 1):
            new_cell = sheet.cell(row=template_row + 1, column=col_idx)
            if cell.has_style:
                new_cell._style = cell._style
            new_cell.value = cell.value

    # 填充数据
    for idx, item in enumerate(data["arrival_details"]):
        row_idx = template_row + idx
        row_data = {"loop": {"index": idx + 1}, "item": item}

        for cell in sheet[row_idx]:
            if cell.value and isinstance(cell.value, str) and "{{" in cell.value:
                template = Template(cell.value)
                cell.value = template.render(**row_data)

    print(f"   ✓ 已插入 {num_items} 行到货明细")

    # 渲染验收情况循环（原第7行，现在需要重新定位）
    print("\n5. 渲染验收情况循环...")
    acceptance_template_row = 7 + (num_items - 1)  # 加上插入的行数
    num_acceptance = len(data["acceptance_details"])

    # 复制验收情况模板行
    for i in range(num_acceptance - 1):
        sheet.insert_rows(acceptance_template_row + 1)
        for col_idx, cell in enumerate(sheet[acceptance_template_row], 1):
            new_cell = sheet.cell(row=acceptance_template_row + 1, column=col_idx)
            if cell.has_style:
                new_cell._style = cell._style
            new_cell.value = cell.value

    # 填充验收数据
    for idx, item in enumerate(data["acceptance_details"]):
        row_idx = acceptance_template_row + idx
        row_data = {"item": item}

        for cell in sheet[row_idx]:
            if cell.value and isinstance(cell.value, str) and "{{" in cell.value:
                template = Template(cell.value)
                cell.value = template.render(**row_data)

    print(f"   ✓ 已插入 {num_acceptance} 行验收情况")

    # 插入图片
    print("\n6. 处理签字图片...")
    signature_row = 10 + (num_items - 1) + (num_acceptance - 1)

    # 查找图片占位符并替换
    for row in sheet.iter_rows(min_row=signature_row, max_row=signature_row + 2):
        for cell in row:
            if cell.value and isinstance(cell.value, str) and "{% img" in cell.value:
                # 提取变量名
                import re

                match = re.search(r"{%\s*img\s+(\w+)\s*%}", cell.value)
                if match:
                    var_name = match.group(1)
                    image_path = data.get(var_name)

                    if image_path and image_file.exists():
                        # 清空单元格
                        cell.value = ""

                        # 插入图片
                        img = OpenpyxlImage(str(image_file))
                        img.width = 80
                        img.height = 40

                        # 锚定到单元格
                        img.anchor = cell.coordinate
                        sheet.add_image(img)
                        print(f"   ✓ 已插入图片到 {cell.coordinate}")
                    else:
                        # 没有图片时清空占位符
                        cell.value = ""

    # 保存
    print(f"\n7. 保存文件: {output_file}")
    wb.save(str(output_file))
    print("   ✓ 保存成功")

    print("\n" + "=" * 60)
    print("渲染完成！")
    print("=" * 60)
    print(f"\n输出文件: {output_file.absolute()}")
    print("\n检查结果:")
    print("  ✓ 样式是否保留")
    print("  ✓ 到货明细是否正确循环（3行）")
    print("  ✓ 验收情况是否正确循环（4行）")
    print("  ✓ 后续内容是否自动下移")
    print("  ✓ 签字图片是否插入")
    print()


if __name__ == "__main__":
    render_arrival_inspection_manual()
