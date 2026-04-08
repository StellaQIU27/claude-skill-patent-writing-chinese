"""
example_patent.py
A minimal end-to-end example showing how to use patent_helpers and
figure_helpers to produce a complete (small) Chinese patent docx.

Run from this directory after copying patent_helpers.py and figure_helpers.py
into the same folder, or after adding the skill scripts dir to PYTHONPATH:

    PYTHONPATH=~/.claude/skills/patent-writing-chinese/scripts python3 example_patent.py
"""
import os
import sys

# Add skill scripts to path so this example runs from anywhere
SKILL_DIR = os.path.join(os.path.dirname(__file__), '..', 'scripts')
sys.path.insert(0, SKILL_DIR)

import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt

from patent_helpers import (
    PatentDoc,
    mr, m_sub, m_sup, m_frac, m_delim, m_nary, m_norm,
    imath, wrap,
    SUM_OP,
)
from figure_helpers import (
    rect, para, diamond, dashed_rect,
    vline, hline, arrow_to,
    connect_v, connect_h,
    fork, merge,
)


# ==================================================================
# 1. Generate a tiny example figure
# ==================================================================
OUT_DIR = os.path.dirname(os.path.abspath(__file__))
fig_path = os.path.join(OUT_DIR, 'example_figure1.png')

fig, ax = plt.subplots(figsize=(10, 6))
ax.set_xlim(0, 10)
ax.set_ylim(0, 6)
ax.axis('off')

# Outer dashed module group
dashed_rect(ax, 0.3, 0.3, 9.4, 5.4, '示例算法模块', fontsize=14)

# Input parallelogram
data_in = para(ax, 2.0, 4.7, 3.0, 0.6, '输入数据', fontsize=14)

# Processing rect
proc = rect(ax, 5.0, 4.7, 2.6, 0.6, '特征提取', fontsize=14, bold=True)

# Decision diamond
dec = diamond(ax, 8.0, 4.7, 1.8, 0.9, '是否合格?', fontsize=12)

# Output paras
ok = para(ax, 7.0, 2.5, 2.0, 0.55, '保留', fontsize=14)
no = para(ax, 9.0, 2.5, 2.0, 0.55, '丢弃', fontsize=14)

# Connect: data -> proc -> decision
connect_h(ax, data_in, proc)
connect_h(ax, proc, dec)

# Decision branches: yes/no
fork(ax, dec, [ok, no], junction_y=3.4)
ax.text(7.0, 3.5, '是', fontsize=12)
ax.text(9.0, 3.5, '否', fontsize=12)

plt.tight_layout(pad=0.3)
plt.savefig(fig_path, dpi=200, bbox_inches='tight', facecolor='white')
plt.close()
print(f'Figure saved: {fig_path}')


# ==================================================================
# 2. Build the patent document
# ==================================================================
doc = PatentDoc()

# ----- Inline math symbols -----
S_x = imath(mr("x"))
S_y = imath(mr("y"))
S_f = imath(mr("f"))
S_xi = imath(m_sub(mr("x"), mr("i")))
S_yi = imath(m_sub(mr("y"), mr("i")))

# ----- Title -----
doc.title('一种基于特征提取的示例方法')

# ----- 技术领域 -----
doc.H('技术领域')
doc.P('本发明属于数据处理领域，具体涉及一种基于特征提取的示例方法。')

# ----- 背景技术 -----
doc.H('背景技术')
doc.P('现有的数据处理方法往往依赖手工特征，难以适应复杂多变的输入数据。本发明提出一种简单的特征提取与判定方法，作为本技能演示用例。')

# ----- 发明内容 -----
doc.H('发明内容')
doc.P('本发明提出一种基于特征提取的示例方法，包括输入数据预处理、特征提取与合格性判定三大模块。')
doc.P('一种示例方法通过以下步骤实现：')
doc.P('步骤一：输入数据预处理。', bold=True)
doc.P('步骤二：特征提取与合格性判定。', bold=True)

# ----- 附图说明 -----
doc.H('附图说明')
doc.P('图1 示例算法模块结构框图', indent=False)

# ----- 具体实施方式 -----
doc.H('具体实施方式')
doc.P('为使本发明的目的、特征与优势更加清晰易懂，下面结合附图和具体实施方式对本发明作出进一步详细的说明。')

doc.FIG(fig_path, '图1 示例算法模块结构框图')

doc.P('S10：输入数据预处理。', bold=True)
doc.MP('对每个输入样本', S_xi, '进行规范化处理，得到', S_yi, '。规范化函数', S_f,
       '定义如下：')

# Display equation (1) - build from raw OMML primitives, then wrap()
# Note: do NOT use the inline imath() symbols here. wrap() expects an oMath
# fragment, not an oMathPara, so we build directly from mr/m_sub/m_delim.
eq1 = wrap(
    m_sub(mr("y"), mr("i")) + mr("=") + mr("f") +
    m_delim(m_sub(mr("x"), mr("i")))
)
doc.EQ(eq1, '（1）')

doc.MP('其中，', S_xi, '为原始样本，', S_yi, '为规范化后的样本。')

# Example table with inline math
doc.P('表1 符号说明', indent=False)
doc.TABLE(
    headers=['符号', '说明'],
    rows=[
        [S_xi, '原始输入样本'],
        [S_yi, '规范化输出'],
        [S_f,  '规范化函数'],
    ],
)
doc.blank()

doc.P('需要注意的是，公布实施例的目的在于帮助进一步理解本发明，本发明要求保护的范围以权利要求书界定的范围为准。')

# ----- Save -----
out_path = os.path.join(OUT_DIR, 'example_patent.docx')
doc.save(out_path)
