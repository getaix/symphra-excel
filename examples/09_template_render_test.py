"""
到货验收单模板渲染示例

基于 examples/templates/ 中的模板、数据和图片生成渲染后的 Excel 文件
"""

import json
import sys
from pathlib import Path

from symphra_excel.utils.format_fix import fix_xlsx

sys.path.insert(0, str(Path(__file__).parent.parent))

from symphra_excel.templates.template_workbook import TemplateWorkbook


def render_arrival_inspection():
    """渲染到货验收单模板"""

    # 加载数据
    data_file = Path("examples/templates/data.json")
    template_file = Path("examples/templates/到货验收单.xlsx")
    output_file = Path("examples/templates/到货验收单_渲染结果.xlsx")

    print("=" * 60)
    print("到货验收单模板渲染示例")
    print("=" * 60)

    # 读取 JSON 数据
    print(f"\n1. 读取数据文件: {data_file}")
    with open(data_file, "r", encoding="utf-8") as f:
        data = json.load(f)

    print(f"   - 到货单号: {data['id']}")
    print(f"   - 项目名称: {data['project_name']}")
    print(f"   - 到货明细: {len(data['arrival_details'])} 项")
    print(f"   - 验收情况: {len(data['acceptance_details'])} 项")

    # 加载并渲染模板
    print(f"\n2. 加载模板文件: {template_file}")
    with TemplateWorkbook(str(template_file)) as wb:
        print("   - 模板加载成功")

        print("\n3. 渲染模板数据...")
        print("   - 设置循环变量: arrival_details")
        print("   - 设置循环变量: acceptance_details")

        # 渲染模板
        wb.render(data)  # type: ignore[attr-defined]
        print("   - 模板渲染完成")

        # 保存结果
        print(f"\n4. 保存渲染结果: {output_file}")
        wb.save(str(output_file))
        fix_xlsx(str(output_file), str(output_file))
        print("   - 文件保存成功")

    print("\n" + "=" * 60)
    print("渲染完成！")
    print("=" * 60)
    print(f"\n输出文件: {output_file.absolute()}")
    print("\n请打开文件检查以下内容:")
    print("  ✓ 标题是否包含项目名称")
    print("  ✓ 到货明细表格是否正确循环渲染")
    print("  ✓ 验收情况表格是否正确循环渲染")
    print("  ✓ 签字图片是否正确插入")
    print("  ✓ 所有变量是否正确替换")
    print()


if __name__ == "__main__":
    render_arrival_inspection()
