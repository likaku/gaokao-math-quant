# Gaokao Math Quantitative Analysis

> 高考数学真题量化回测引擎 — 用系统化方法把押题从玄学变成有回测框架支撑的概率判断。

## 项目状态

- [x] Phase 0: 数据基建 — PDF 质量评估（全部 7 个采样 PDF 文字层完好，提取质量 excellent）
- [x] Phase 0: 知识分类体系 — 基于 2017 版课标的完整 taxonomy（76 个三级知识点）
- [x] Phase 0: 标注模板 — Excel 黄金标准标注工作簿（含数据验证下拉菜单）
- [x] Phase 0: 提取管线 — PyMuPDF 文字提取 + 题目分段（v0.1）
- [ ] Phase 1: Gold Standard — 2024 新高考 1 卷完整标注
- [ ] Phase 1: 探索性分析 — 知识点频率矩阵、转移矩阵、缺口分析
- [ ] Phase 2: 回测框架 — Walk-forward 滚动预测 + 命中率评估
- [ ] Phase 3: 可视化平台 — 交互式考点热力图

## 数据源

基础数据来自 [deekur/gaokaomath](https://github.com/deekur/gaokaomath) — 1952-2026 全部高考数学真题 PDF（775 份）。

## 项目结构

```
gaokaomath-data/
├── 普通高考/          # 1952-2026 分年目录，775 份 PDF
├── 春季高考/          # 2000-2026 春季高考
├── taxonomy/          # 知识分类体系
│   ├── taxonomy_2017.json              # 完整知识分类（JSON）
│   └── create_annotation_template.py   # 标注模板生成
├── extracted/         # 提取的题目数据（JSON）
├── annotation_template.xlsx            # 黄金标准标注工作簿
├── analyze_pdfs.py    # PDF 质量评估工具
├── extract_questions.py # 题目提取管线
└── pdf_quality_report.json  # PDF 质量报告
```

## 知识分类体系

基于《普通高中数学课程标准(2017年版 2020年修订)》：

- **必修课程** (5 个主题, 21 个单元, 46 个知识点)
  - C1 预备知识 (集合、常用逻辑用语、等式与不等式、二次函数)
  - C2 函数 (函数性质、幂指对、三角函数、函数应用)
  - C3 几何与代数 (平面向量、复数、立体几何初步)
  - C4 概率与统计 (概率、统计)
  - C5 数学建模

- **选择性必修课程** (4 个主题, 8 个单元, 30 个知识点)
  - S1 函数 (数列、导数)
  - S2 几何与代数 (空间向量、解析几何)
  - S3 概率与统计 (计数原理、概率分布、回归与检验)
  - S4 数学建模深化

## PDF 质量评估结论

| 年代 | 采样文件 | 文字层 | 提取质量 |
|------|---------|--------|---------|
| 1952 | 1952.pdf | ✅ 原生文字层 | Excellent |
| 1977 | 1977北京文.pdf | ✅ 原生文字层 | Good |
| 1985 | 1985全国文.pdf | ✅ 原生文字层 | Excellent |
| 2008 | 2008新课标文.pdf | ✅ 原生文字层 | Excellent |
| 2016 | 2016全国1文.pdf | ✅ 原生文字层 | Excellent |
| 2024 | 2024新高考1.pdf | ✅ 原生文字层 | Excellent |
| 2024 | 2024上海.pdf | ✅ 原生文字层 | Excellent |

**关键发现**：全部 PDF 均为数字原生文本（非扫描件），无需 OCR，PyMuPDF 可直接提取完整文字。

## 快速开始

```bash
# 安装依赖
pip install pymupdf openpyxl

# 分析 PDF 质量
python analyze_pdfs.py

# 生成标注模板
cd taxonomy && python create_annotation_template.py

# 提取题目
python extract_questions.py --pdf "普通高考/2024/2024新高考1(山东,...).pdf"
python extract_questions.py --batch 2020 2024
```

## 量化方法论

将高考预测建模为 **央行利率决策预测** 类比：
- 离散选择空间（有限知识点 × 有限题型）
- 结构化约束（课标 = 政策框架）
- 适应性对手（命题组 = 有反预测意识的决策者）
- 小样本高维问题（~300 套试卷 × ~22 题）

核心方法：
1. **知识点频率矩阵** — N 年窗口滚动统计
2. **一阶马尔可夫转移矩阵** — P(知识点_j at t+1 | 知识点_i at t)
3. **缺口生存分析** — 知识点 N 年未出现后的重现概率
4. **Walk-forward 回测** — 滚动训练-预测-评估循环

预期天花板：考点命中率从随机基线 ~15-20% 提升至 ~50-60%。

## License

MIT
