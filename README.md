# Patent Writing - Chinese (中国专利说明书)

A [Claude Code](https://claude.com/claude-code) skill for generating professional **Chinese patent specifications** (中国专利说明书) as Word `.docx` files.

Encapsulates years of trial-and-error around the messy parts of producing CNIPA-style patent documents:
- ✅ **OMML inline equations** (no more literal `x_t` underscores)
- ✅ **FangSong + Times New Roman** fonts (Chinese + English mixed correctly)
- ✅ **Black headings** (overrides Word's blue `Heading 1` default)
- ✅ **Equation-aware tables** (inline math inside cells)
- ✅ **Patent-style block diagrams** with parallelograms for data, dashed module groups, and orthogonal arrow routing — pure black-and-white
- ✅ **Standard 5-section structure** (技术领域 / 背景技术 / 发明内容 / 附图说明 / 具体实施方式)

## Installation

### As a Claude Code skill (recommended)

Clone into your user-level skills directory:

```bash
git clone https://github.com/StellaQIU27/claude-skill-patent-writing-chinese.git \
  ~/.claude/skills/patent-writing-chinese
```

Once installed, Claude Code will automatically discover the skill and use it whenever you ask to write a Chinese patent. Try prompts like:

- "帮我把这篇论文改写成专利说明书"
- "Write a Chinese patent for this lane-change algorithm"
- "Generate a 专利申请书 based on the methodology in paper.pdf"

Claude will read the skill instructions, copy the helpers into your working directory, and produce a properly-formatted `.docx`.

### As standalone Python helpers

If you don't use Claude Code, you can still use the helper modules directly:

```bash
git clone https://github.com/StellaQIU27/claude-skill-patent-writing-chinese.git
cd claude-skill-patent-writing-chinese
pip install python-docx lxml matplotlib

# Try the example
cd examples
python3 example_patent.py
# -> example_patent.docx
```

## Repository layout

```
patent-writing-chinese/
├── SKILL.md                      Instructions Claude reads to know how to use this skill
├── README.md                     This file
├── scripts/
│   ├── patent_helpers.py         PatentDoc class + OMML builders + table/figure helpers
│   ├── figure_helpers.py         B&W matplotlib primitives (rect, para, diamond, ...)
│   └── patent_template.py        Skeleton patent script you can copy and customize
└── examples/
    ├── example_patent.py         Minimal end-to-end example
    ├── example_patent.docx       Generated output (commit for reference)
    └── example_figure1.png       Generated figure (commit for reference)
```

## Quick start (manual usage)

```python
from patent_helpers import (
    PatentDoc, mr, m_sub, m_sup, m_frac, m_delim, m_nary,
    imath, wrap, SUM_OP,
)

doc = PatentDoc()
doc.title('一种基于深度学习的图像分类方法')

doc.H('技术领域')
doc.P('本发明属于计算机视觉技术领域，具体涉及一种基于深度学习的图像分类方法。')

doc.H('背景技术')
doc.P('现有的图像分类方法通常依赖手工特征...')

doc.H('发明内容')
doc.P('本发明提出一种...')

# Define inline math symbols once, reuse everywhere
S_xi = imath(m_sub(mr("x"), mr("i")))
S_yi = imath(m_sub(mr("y"), mr("i")))

# Mixed paragraph: text + inline math
doc.MP('对于训练集中的每个样本', S_xi, '及其标签', S_yi, '，损失函数定义为：')

# Display equation
eq1 = wrap(
    mr("L") + mr("=") +
    m_nary(SUM_OP, mr("i") + mr("=") + mr("1"), mr("N"),
           m_sub(mr("\u2113"), mr("i")))
)
doc.EQ(eq1, '（1）')

# Equation-aware table
doc.TABLE(
    headers=['符号', '说明'],
    rows=[
        [S_xi, '第i个训练样本'],
        [S_yi, '第i个样本的标签'],
    ],
)

doc.save('专利说明书.docx')
```

## Key conventions

### Never use plain-text math symbols

❌ **Wrong** (renders as literal underscores in Word):
```python
doc.P('其中，x_t为自车特征，c_t^*为协作评分。')
```

✅ **Right** (proper italic math):
```python
S_xt = imath(m_sub(mr("x"), mr("t")))
S_ct = imath(m_sup(m_sub(mr("c"), mr("t")), mr("*")))
doc.MP('其中，', S_xt, '为自车特征，', S_ct, '为协作评分。')
```

### Display equations need `wrap()`, inline equations need `imath()`

- `wrap(...)` produces an `<m:oMathPara>` block — pass to `doc.EQ()` for centered display equations.
- `imath(...)` produces an `<m:oMath>` element — embed inside `doc.MP()` or `doc.TABLE()` cells alongside text.
- **Never** put a raw `wrap()` result inside a paragraph that has text — Word will report a corrupt file. The `EQ()` method handles this correctly by extracting the inner `oMath` from the wrapper.

### Figures: orthogonal arrows only, B&W only

- Use `rect` for processing modules, `para` for data items, `diamond` for decisions, `dashed_rect` for module groups.
- For multi-segment paths (forks, merges), use plain `vline` / `hline` for the segments and a single `arrow_to` only at the **final destination**. Never put an arrow head in the middle of a continuous path.
- The `fork()` and `merge()` helpers automate the common patterns.

### Standard patent structure

Every Chinese patent has these 5 Heading 1 sections, in order:

1. **技术领域** — Technical field (1 paragraph)
2. **背景技术** — Background and prior art (3–5 paragraphs)
3. **发明内容** — Summary of invention with numbered steps + benefits
4. **附图说明** — One-line description per figure
5. **具体实施方式** — Detailed implementation indexed by S10/S11/S20/...

The title is centered 16pt bold (NOT a Heading style). Body paragraphs use a 0.74cm first-line indent.

## Common pitfalls

| Symptom | Cause | Fix |
|---|---|---|
| "This file contains content that can't be read" in Word | `<m:oMathPara>` mixed with `<w:r>` text run in same paragraph | Use `imath()` for inline math, `wrap()` only via `EQ()` |
| Math symbols show as `x_t`, `c_t^*` literal text | Plain text in `P()` calls | Use `MP()` with inline `imath()` symbols |
| Headings rendered in blue | Word's default `Heading 1` theme color | The skill's `_setup_styles()` already overrides — don't bypass it |
| Diagonal arrows in figures | Non-orthogonal `arrow_to` | Use `vline` + `hline` + single `arrow_to` at destination |
| Text overflows rectangle | Too narrow box for fontsize 14 | Use multi-line label (`'驾驶风格\n聚类与识别'`) and increase `h` |
| Parallelogram extends past dashed group | The 0.15 skew adds ~`0.15 × w_eff` beyond bounding box | Move parallelogram inward or reduce `w` |

## Requirements

- Python 3.8+
- `python-docx`
- `lxml`
- `matplotlib`
- A system font that supports Simplified Chinese (FangSong, Songti SC, SimSun, PingFang SC — at least one)

## Credits

Developed by [Stella QIU (StellaQIU27)](https://github.com/StellaQIU27) while writing automotive perception/decision-making patents at HKUST(GZ).

If you use this skill in published patents or papers, a citation or star is appreciated but not required.

## License

MIT
