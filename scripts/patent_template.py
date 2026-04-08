"""
patent_template.py
Skeleton for a Chinese patent specification (.docx). Copy this file into
your working directory, customize the content sections, and run.

Standard patent structure (5 Heading 1 sections):
    1. 技术领域       Technical Field
    2. 背景技术       Background
    3. 发明内容       Summary of Invention
    4. 附图说明       Brief Description of Drawings
    5. 具体实施方式   Detailed Implementation
"""
from patent_helpers import (
    PatentDoc,
    mr, m_sub, m_sup, m_subsup, m_frac, m_delim,
    m_nary, m_norm, m_abs, m_bar,
    imath, wrap,
    SUM_OP,
)
# from figure_helpers import ...   # if you also need to generate figures
# import gen_figures               # or run a separate figure generation script first


# ==================================================================
# 1. Define equations (display blocks for use with EQ)
# ==================================================================
# Example: K-means objective
eq1 = wrap(
    mr("L") + mr("=") +
    m_nary(SUM_OP, mr("k") + mr("=") + mr("1"), mr("K"),
           m_nary(SUM_OP,
                  mr("x") + mr("\u2208") + m_sub(mr("S"), mr("k")),
                  mr(""),
                  m_sup(m_norm(mr("x") + mr("-") + m_sub(mr("\u03bc"), mr("k"))),
                        mr("2"))))
)


# ==================================================================
# 2. Define inline symbol library (for use with MP and TABLE cells)
# ==================================================================
S_xt    = imath(m_sub(mr("x"), mr("t")))
S_ht    = imath(m_sub(mr("h"), mr("t")))
S_ct    = imath(m_sub(mr("c"), mr("t")))
S_phis  = imath(m_sub(mr("\u03c6"), mr("s")))
S_LBC   = imath(m_sub(mr("L"), mr("BC")))
S_LIRL  = imath(m_sub(mr("L"), mr("IRL")))
S_eta   = imath(mr("\u03b7"))
S_beta  = imath(mr("\u03b2"))
S_delta = imath(mr("\u03b4"))
# ... add more as needed


# ==================================================================
# 3. Build the document
# ==================================================================
doc = PatentDoc()

# ----- Title -----
doc.title('一种【发明名称】的方法')

# ===== 技术领域 =====
doc.H('技术领域')
doc.P('本发明属于【技术领域】，具体涉及【具体应用】。')

# ===== 背景技术 =====
doc.H('背景技术')
doc.P('【现有技术第一段：领域现状概述】')
doc.P('【现有技术第二段：现有方法分类与代表性工作】')
doc.P('【现有技术第三段：现有方法的不足，三点以上】')

# ===== 发明内容 =====
doc.H('发明内容')
doc.P('本发明提出一种【方法名称】，包括【主要模块】。')
doc.P('为达到上述目的，本发明要求【硬件/前提条件】。')
doc.P('一种【方法名称】通过以下步骤实现：')

doc.P('步骤一：【步骤一标题】', bold=True)
doc.P('（1）【子步骤说明】')
doc.P('（2）【子步骤说明】')

doc.P('步骤二：【步骤二标题】', bold=True)
doc.P('（1）【子步骤说明】')

doc.P('与现有技术相比，本发明的有益效果是：')
doc.P('（1）【效益一】')
doc.P('（2）【效益二】')
doc.P('（3）【效益三】')

# ===== 附图说明 =====
doc.H('附图说明')
doc.P('图1 本发明总体结构框图', indent=False)
doc.P('图2 【模块二名称】结构框图', indent=False)
doc.P('图3 【模块三名称】结构框图', indent=False)

# ===== 具体实施方式 =====
doc.H('具体实施方式')
doc.P('为使本发明的目的、特征与优势更加清晰易懂，下面结合附图和具体实施方式对本发明作出进一步详细的说明。')

doc.FIG('figure1.png', '图1 本发明总体结构框图')

doc.P('S10：【第一阶段标题】', bold=True)

doc.P('S11：【子步骤标题】', bold=True)
doc.MP('【段落开头】', S_xt, '【段落中间】', S_ht,
       '【段落结尾，引出公式】，公式如下：')
doc.EQ(eq1, '（1）')
doc.MP('其中，', S_xt, '为【参数解释】，', S_ht, '为【参数解释】。')

# ----- Tables (with inline OMML in cells) -----
doc.P('表1 【表格标题】', indent=False)
doc.TABLE(
    headers=['符号', '说明'],
    rows=[
        [S_xt,    '自车特征向量'],
        [S_ht,    '交互特征向量'],
        [S_eta,   '学习率'],
        [S_beta,  '温度系数'],
        [S_delta, '阈值参数'],
    ],
)
doc.blank()

# ----- Final remarks -----
doc.P('需要注意的是，公布实施例的目的在于帮助进一步理解本发明，但是本领域的技术人员可以理解：在不脱离本发明及所附权利要求的精神和范围内，各种替换和修改都是可能的。因此，本发明不应局限于实施例所公开的内容，本发明要求保护的范围以权利要求书界定的范围为准。')

# ==================================================================
# 4. Save
# ==================================================================
doc.save('专利说明书.docx')
