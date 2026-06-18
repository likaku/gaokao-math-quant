#!/usr/bin/env python3
"""Create the gold-standard annotation workbook for Gaokao math questions."""
import json
from pathlib import Path
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

TAXONOMY_PATH = Path(__file__).parent / "taxonomy_2017.json"
OUTPUT_PATH = Path(__file__).parent.parent / "annotation_template.xlsx"

HEADER_FILL = PatternFill("solid", fgColor="1B4332")
HEADER_FONT = Font(name="Arial", bold=True, color="FFFFFF", size=10)
SUBHEADER_FILL = PatternFill("solid", fgColor="40916C")
SUBHEADER_FONT = Font(name="Arial", bold=True, color="FFFFFF", size=10)
SECTION_FILL = PatternFill("solid", fgColor="D8F3DC")
SECTION_FONT = Font(name="Arial", bold=True, color="1B4332", size=10)
NORMAL_FONT = Font(name="Arial", size=9)
LINK_FONT = Font(name="Arial", size=9, color="0563C1", underline="single")
THIN_BORDER = Border(
    left=Side(style="thin", color="B7B7B7"),
    right=Side(style="thin", color="B7B7B7"),
    top=Side(style="thin", color="B7B7B7"),
    bottom=Side(style="thin", color="B7B7B7"),
)
CENTER = Alignment(horizontal="center", vertical="center")
WRAP = Alignment(vertical="top", wrap_text=True)


def build_taxonomy_flat(taxonomy):
    """Flatten taxonomy into (code, name, level) tuples for dropdowns."""
    items = []
    cats = taxonomy["categories"]
    for cat_key, cat_val in cats.items():
        for theme_code, theme in cat_val["themes"].items():
            items.append((theme_code, f"[{cat_val['name']}] {theme['name']}", 2))
            for unit_code, unit in theme["units"].items():
                items.append((unit_code, f"  {unit['name']}", 3))
                for topic in unit["topics"]:
                    items.append((topic["code"], f"    {topic['name']}", 4))
    return items


def main():
    with open(TAXONOMY_PATH, encoding="utf-8") as f:
        taxonomy = json.load(f)

    flat = build_taxonomy_flat(taxonomy)

    wb = Workbook()

    # ── Sheet 1: Annotation Instructions ──
    ws0 = wb.active
    ws0.title = "使用说明"
    ws0.column_dimensions["A"].width = 60

    instructions = [
        ("高考数学真题标注模板", True, HEADER_FILL, HEADER_FONT),
        ("", False, None, None),
        ("标注目标：为每道高考真题标注知识点（可多选）、题型、难度", False, None, None),
        ("", False, None, None),
        ("标注字段说明：", True, None, None),
        ("  A. 试卷年份：四位数字，如 2024", False, None, None),
        ("  B. 试卷名称：从PDF文件名复制的完整名称，如 2024新高考1(山东,广东,...)", False, None, None),
        ("  C. 题号：试卷中的原始题号（如 1, 2, 3...），大题用整数，小题用 17(1) 格式", False, None, None),
        ("  D. 题型：选择题/多选题/填空题/解答题", False, None, None),
        ("  E. 分值：该题分值（选择5分、填空5分、解答13-17分等）", False, None, None),
        ("  F. 题目文本：完整抄录或OCR导出题目内容（含数学公式用LaTeX格式 $...$）", False, None, None),
        ("  G. 主要知识点（三级）：选择该题最核心的1-3个知识点代码（三级代码如C2.3.5）", False, None, None),
        ("  H. 次要知识点（可选）：辅助考察的知识点", False, None, None),
        ("  I. 难度：1-基础 / 2-中等 / 3-较难 / 4-压轴", False, None, None),
        ("  J. 备注：标注人姓名、标注日期、任何疑问", False, None, None),
        ("", False, None, None),
        ("标注流程：", True, None, None),
        ("  1. 打开PDF，阅读题目", False, None, None),
        ("  2. 在「知识分类体系」sheet中找到最匹配的知识点代码", False, None, None),
        ("  3. 在「标注数据」sheet中逐题填写", False, None, None),
        ("  4. 每条记录必须填满A-J列，不可留空", False, None, None),
        ("  5. 不确定的知识点标注最近的代码，并在备注中注明", False, None, None),
        ("", False, None, None),
        ("质量标准：先在2024新高考1卷（共19题）上完成标注，作为Gold Standard", False, None, None),
    ]

    for i, (text, bold, fill, font) in enumerate(instructions, 1):
        cell = ws0.cell(row=i, column=1, value=text)
        if fill:
            cell.fill = fill
        if font:
            cell.font = font
        elif bold:
            cell.font = Font(name="Arial", bold=True, size=10)

    # ── Sheet 2: Complete Taxonomy ──
    ws1 = wb.create_sheet("知识分类体系")
    ws1.column_dimensions["A"].width = 12
    ws1.column_dimensions["B"].width = 15
    ws1.column_dimensions["C"].width = 50
    ws1.column_dimensions["D"].width = 40

    headers1 = ["知识点代码", "层级", "名称", "关键词"]
    for c, h in enumerate(headers1, 1):
        cell = ws1.cell(row=1, column=c, value=h)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = CENTER
        cell.border = THIN_BORDER

    row = 2
    for code, name, level in flat:
        ws1.cell(row=row, column=1, value=code).font = NORMAL_FONT
        ws1.cell(row=row, column=2, value=level).font = NORMAL_FONT
        ws1.cell(row=row, column=2).alignment = CENTER
        name_cell = ws1.cell(row=row, column=3, value=name.strip())
        if level <= 2:
            name_cell.font = Font(name="Arial", bold=True, size=10)
            if level == 2:
                name_cell.fill = SECTION_FILL
        else:
            name_cell.font = NORMAL_FONT

        topics = [t for t in flat if t[0] == code and t[2] == 4]
        if not topics:
            for t2 in taxonomy["categories"]["compulsory"]["themes"].values():
                for u in t2["units"].values():
                    for tp in u["topics"]:
                        if tp["code"] == code:
                            ws1.cell(row=row, column=4, value=", ".join(tp["keywords"])).font = Font(name="Arial", size=8, color="666666")
                            break
            for t2 in taxonomy["categories"]["selective_compulsory"]["themes"].values():
                for u in t2["units"].values():
                    for tp in u["topics"]:
                        if tp["code"] == code:
                            ws1.cell(row=row, column=4, value=", ".join(tp["keywords"])).font = Font(name="Arial", size=8, color="666666")
                            break

        for c in range(1, 5):
            ws1.cell(row=row, column=c).border = THIN_BORDER
        row += 1

    # ── Sheet 3: Annotation Data ──
    ws2 = wb.create_sheet("标注数据")
    headers2 = ["试卷年份", "试卷名称", "题号", "题型", "分值", "题目文本", "主要知识点(三级)", "次要知识点", "难度", "备注"]
    widths2 = [10, 45, 8, 12, 8, 60, 20, 20, 8, 25]
    for c, (h, w) in enumerate(zip(headers2, widths2), 1):
        cell = ws2.cell(row=1, column=c, value=h)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = CENTER
        cell.border = THIN_BORDER
        ws2.column_dimensions[get_column_letter(c)].width = w

    # Add 30 template rows
    for r in range(2, 32):
        for c in range(1, 11):
            ws2.cell(row=r, column=c).border = THIN_BORDER
            ws2.cell(row=r, column=c).font = NORMAL_FONT
            if c in (1, 3, 4, 6, 7, 8, 9):
                ws2.cell(row=r, column=c).alignment = WRAP

    # Add data validation for 题型
    from openpyxl.worksheet.datavalidation import DataValidation
    dv_type = DataValidation(type="list", formula1='"单选题,多选题,填空题,解答题"', allow_blank=True)
    dv_type.error = "请选择：单选题/多选题/填空题/解答题"
    dv_type.errorTitle = "无效题型"
    ws2.add_data_validation(dv_type)
    dv_type.add(f"D2:D200")

    # Add data validation for 难度
    dv_diff = DataValidation(type="list", formula1='"1-基础,2-中等,3-较难,4-压轴"', allow_blank=True)
    dv_diff.error = "请选择1-4"
    ws2.add_data_validation(dv_diff)
    dv_diff.add(f"I2:I200")

    # Add dropdowns for 知识点 (list of all level-3 codes)
    l3_codes = [item[0] for item in flat if item[2] == 4]
    l3_formula = '"' + ",".join(l3_codes) + '"'
    dv_kp = DataValidation(type="list", formula1=l3_formula, allow_blank=True)
    dv_kp.error = "请从知识分类体系中选择三级代码"
    ws2.add_data_validation(dv_kp)
    dv_kp.add(f"G2:H200")

    # Freeze panes
    ws2.freeze_panes = "A2"
    ws1.freeze_panes = "A2"

    wb.save(OUTPUT_PATH)
    print(f"Annotation template saved to: {OUTPUT_PATH}")


if __name__ == "__main__":
    main()
