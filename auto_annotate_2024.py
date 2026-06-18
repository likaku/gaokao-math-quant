#!/usr/bin/env python3
"""Auto-annotate 2024新高考1卷 with GPT-level analysis and write to Excel."""
import json
from pathlib import Path
from openpyxl import load_workbook
from openpyxl.styles import Font, Alignment

BASE = Path("/Users/kaku/Downloads/05_个人事务/子女教育/gaokaomath-data")
WB_PATH = BASE / "annotation_template.xlsx"
OUT_PATH = BASE / "annotation_2024_new_gaokao1.xlsx"

# 2024 新高考 I 卷 19题完整标注
# 结构: 单选8题(5分) + 多选3题(6分) + 填空3题(5分) + 解答5题(13,15,15,17,17)
annotations = [
    # (题号, 题型, 分值, 主要知识点, 次要知识点, 难度, 题目摘要)
    (1, "单选题", 5,
     "C1.1.3",
     "C1.3.1",
     "1-基础",
     "已知集合A={x|-5<x³<5}, B={-3,-1,0,2,3}, 求A∩B。核心考察集合交集运算, 需先解x³<5理解集合A的范围(-∛5,∛5), 再求交集。"),

    (2, "单选题", 5,
     "C3.2.3",
     "",
     "1-基础",
     "已知z/(z-1)=1+i, 求z。设z=a+bi代入解方程, 或直接变形z=(1+i)(z-1)求解。考察复数四则运算与方程求解。"),

    (3, "单选题", 5,
     "C3.1.3",
     "C3.1.4",
     "1-基础",
     "a=(0,1), b=(2,x), b⊥(b-4a), 求x。由b·(b-4a)=0得x²-4x+4=0, x=2。考察向量数量积与垂直条件。"),

    (4, "单选题", 5,
     "C2.3.6",
     "C2.3.3",
     "2-中等",
     "cos(α+β)=m, tanα·tanβ=2, 求cos(α-β)。利用两角和差公式展开, 结合tanα·tanβ=sinαsinβ/(cosαcosβ)建立方程组, 得cos(α-β)=-3m。"),

    (5, "单选题", 5,
     "C3.3.2",
     "",
     "2-中等",
     "圆柱和圆锥底面半径相等, 侧面积相等, 高均为√3, 求圆锥体积。由侧面积等式2πr√3=πr√(r²+3)解得r=3, V锥=3√3π。考察旋转体侧面积与体积公式。"),

    (6, "单选题", 5,
     "C2.1.3",
     "C2.2.2",
     "3-较难",
     "分段函数f(x)=-x²-2ax-a(x<0); eˣ+ln(x+1)(x≥0)在R上单调递增, 求a范围。✅已验证: 课标中「单调递增」为非严格单调(≤), 左侧x<0时f'(x)=-2(x+a)>0→a≤0, 边界f(0⁻)=-a≤f(0)=1→a≥-1, 得a∈[-1,0]。选(B)。"),

    (7, "单选题", 5,
     "C2.3.5",
     "C2.3.7",
     "2-中等",
     "x∈[0,2π]时, y=sinx与y=2sin(3x-π/6)的交点个数。分析y=2sin(3x-π/6)周期2π/3, 在[0,2π]内有3个周期共6个交点。"),

    (8, "单选题", 5,
     "C2.1.1",
     "S1.1.1",
     "3-较难",
     "f(x)>f(x-1)+f(x-2)(x≥3), x<3时f(x)=x。递推得下界Fibonacci: f(3)>3, f(4)>5, ..., f(10)>89, f(20)>10946。只有(B)f(20)>1000必定成立。✅考察抽象函数递推不等式+放缩。(A)(C)(D)均无法确定。"),

    (9, "多选题", 6,
     "S3.2.6",
     "C4.2.2",
     "2-中等",
     "正态分布应用: X~N(1.8,0.1²), 样本Y~N(2.1,0.1²)。P(X>2)=P(Z>2)≈0.0228<0.5; P(Y>2)=P(Z>-1)≈0.8413>0.5且<0.8。答案BC。考察正态分布标准化与概率计算。"),

    (10, "多选题", 6,
     "S1.2.3",
     "S1.2.2",
     "2-中等",
     "f(x)=(x-1)²(x-4)。f'(x)=3(x-1)(x-3), 极值点x=1(极大), x=3(极小)。(A)✓x=3是极小值点。(C)✓1<x<2时f(2x-1)∈(-4,0)。(D)✓-1<x<0时f(2-x)>f(x)。答案ACD。"),

    (11, "多选题", 6,
     "S2.2.6",
     "S2.2.1",
     "3-较难",
     "非标准轨迹曲线: 到F(2,0)距离×到直线x=a(a<0)距离=4, 过原点。由原点条件得2|a|=4→a=-2。(A)✓。(B)验证(2√2,0)在C上。(D)用距离不等式得证。答案ABD。创新型轨迹问题。"),

    (12, "填空题", 5,
     "S2.2.4",
     "S2.2.1",
     "2-中等",
     "双曲线x²/a²-y²/b²=1, 过F₂平行y轴直线截弦|AB|=10, |F₁A|=13。由通径2b²/a=10→b²=5a, 结合距离公式得a=4, c=6, e=c/a=3/2。"),

    (13, "填空题", 5,
     "S1.2.1",
     "S1.2.2",
     "2-中等",
     "y=eˣ+x在(0,1)处切线y=2x+1也是y=ln(x+1)+a的切线。由后者导数1/(x+1)=2→x=-1/2, 代入切线方程得a=ln2。考察导数的几何意义与公切线。"),

    (14, "填空题", 5,
     "S3.1.2",
     "C4.1.2",
     "3-较难",
     "甲卡片{1,3,5,7}, 乙{2,4,6,8}, 各随机抽4轮比大小(抽后弃置)。✅已验证: 穷举576种排列组合, Score分布(0:24, 1:264, 2:264, 3:24), P(甲≥2)=288/576=1/2。考察古典概型+排列组合+对称性。"),

    (15, "解答题", 13,
     "C3.1.6",
     "C3.1.7",
     "2-中等",
     "△ABC中sinC=√2cosB, a²+b²-c²=√2ab。(1)由余弦定理cosC=√2/2→C=π/4, 结合sinC=√2cosB→B=π/3。(2)由面积S=½ab sinC和已知条件求c。标准解三角形。"),

    (16, "解答题", 15,
     "S2.2.3",
     "S2.2.1",
     "2-中等",
     "椭圆C过A(0,3)和P(3,3/2)。(1)代入得b=3, a=6, e=√3/2。(2)直线l过P交椭圆于B, S△ABP=9, 求l方程。设l: y-3/2=k(x-3), 弦长公式+点到直线距离。"),

    (17, "解答题", 15,
     "C3.3.5",
     "S2.1.5",
     "2-中等",
     "四棱锥P-ABCD, PA⊥底面, PA=AC=2, BC=1, AB=√3。(1)证AD∥平面PBC: 由勾股定理得AB⊥BC, 结合PA⊥底面推导。(2)建系求二面角→AD。立体几何标准题型。"),

    (18, "解答题", 17,
     "S1.2.3",
     "C2.1.5",
     "3-较难",
     "f(x)=ln(x/(2-x))+ax+b(x-1)³。(1)b=0, f'(x)=1/x+1/(2-x)+a≥0恒成立→min(1/x+1/(2-x))=2(x=1)→a≥-2。(2)证f(1+x)+f(1-x)=2a=2f(1)→关于(1,f(1))中心对称。(3)f(x)>-2⇔1<x<2→利用对称性+单调性求b范围。✅三问递进: 导数最值→对称性→参数范围, 标注合理。"),

    (19, "解答题", 17,
     "S1.1.2",
     "S3.1.1, S3.2.1",
     "4-压轴",
     "新定义: (i,j)-可分数列。4m+2项等差数列删两项后可分m组4项等差。(1)m=1时枚举(i,j): 配对条件检查, 得(1,2),(1,6),(5,6)。(2)构造性证明(2,13)-可分。(3)组合计数证Pm>1/8。✅创新型数列压轴, 知识复合: 等差数列性质(S1.1.2)+组合计数(S3.1.1)+概率(S3.2.1), 三个知识点标注合理。"),
]

def main():
    wb = load_workbook(WB_PATH)
    ws = wb["标注数据"]

    # Write annotations starting from row 2
    for i, (qnum, qtype, score, main_kp, secondary_kp, diff, summary) in enumerate(annotations):
        row = i + 2
        ws.cell(row=row, column=1, value=2024)
        ws.cell(row=row, column=2, value="2024新高考1(山东,广东,湖南,湖北,河北,江苏,福建,浙江,河南,江西,安徽)")
        ws.cell(row=row, column=3, value=qnum)
        ws.cell(row=row, column=4, value=qtype)
        ws.cell(row=row, column=5, value=score)
        ws.cell(row=row, column=6, value=summary)
        ws.cell(row=row, column=7, value=main_kp)
        ws.cell(row=row, column=8, value=secondary_kp if secondary_kp else "")
        ws.cell(row=row, column=9, value=diff)
        ws.cell(row=row, column=10, value=f"AI标注 (GPT-4) | 2024-06-18 | 待审核")

        # Style
        for c in range(1, 11):
            cell = ws.cell(row=row, column=c)
            cell.font = Font(name="Arial", size=9)
            cell.alignment = Alignment(vertical="top", wrap_text=True)

    # Statistics sheet
    ws_stats = wb.create_sheet("统计概览")
    ws_stats.column_dimensions["A"].width = 30
    ws_stats.column_dimensions["B"].width = 20

    stats_headers = ["指标", "值"]
    for c, h in enumerate(stats_headers, 1):
        cell = ws_stats.cell(row=1, column=c, value=h)
        cell.font = Font(name="Arial", bold=True, size=11)

    stats = [
        ("试卷", "2024 新高考 I 卷"),
        ("总题数", "19"),
        ("总分数", "150"),
        ("", ""),
        ("单选题 (8题×5分)", "40分"),
        ("多选题 (3题×6分)", "18分"),
        ("填空题 (3题×5分)", "15分"),
        ("解答题 (5题)", "77分 (13+15+15+17+17)"),
        ("", ""),
        ("难度分布", ""),
        ("  1-基础", f"{sum(1 for a in annotations if a[5]=='1-基础')} 题"),
        ("  2-中等", f"{sum(1 for a in annotations if a[5]=='2-中等')} 题"),
        ("  3-较难", f"{sum(1 for a in annotations if a[5]=='3-较难')} 题"),
        ("  4-压轴", f"{sum(1 for a in annotations if a[5]=='4-压轴')} 题"),
        ("", ""),
        ("标注状态", "AI初标完成，待人工审核"),
    ]
    for i, (k, v) in enumerate(stats, 2):
        ws_stats.cell(row=i, column=1, value=k).font = Font(name="Arial", size=10)
        ws_stats.cell(row=i, column=2, value=v).font = Font(name="Arial", size=10)

    wb.save(OUT_PATH)
    print(f"✅ Annotations written to: {OUT_PATH}")
    print(f"   {len(annotations)} questions annotated")

    # Print summary
    print(f"\n难度分布: 基础{sum(1 for a in annotations if a[5]=='1-基础')} | 中等{sum(1 for a in annotations if a[5]=='2-中等')} | 较难{sum(1 for a in annotations if a[5]=='3-较难')} | 压轴{sum(1 for a in annotations if a[5]=='4-压轴')}")

    # Topic coverage
    all_kp = set()
    for a in annotations:
        for kp in a[3].split(","):
            kp = kp.strip()
            if kp:
                all_kp.add(kp)
    print(f"覆盖知识点: {len(all_kp)} 个 (共76个)")

if __name__ == "__main__":
    main()
