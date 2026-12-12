import pypandoc
import docx

md_content = """---
title: "Academic Paper"
author: "Jane Doe"
---

# Heading 1 Test

Here is inline math: $E=mc^2$.

And here is a block equation:
$$
\\frac{-b \\pm \\sqrt{b^2-4ac}}{2a}
$$

## Table Section

| Parameter | Default | Description |
| :--- | :---: | ---: |
| Alpha | 0.05 | Significance level |
| Beta | 0.80 | Statistical power |

### List Section

- Main Bullet 1
  - Sub Bullet 1a
  - Sub Bullet 1b
- Main Bullet 2
  1. Nested Numbered 1
  2. Nested Numbered 2
"""

pypandoc.convert_text(md_content, 'docx', format='markdown', outputfile='test_out.docx')
doc = docx.Document('test_out.docx')
print(f"Generated docx successfully. Paragraph count: {len(doc.paragraphs)}, Tables: {len(doc.tables)}")

for i, p in enumerate(doc.paragraphs):
    if 'oMath' in p._p.xml:
        print(f"Paragraph {i} contains native Word Equation (oMath)!")
        print(p._p.xml[:200])

for s in doc.styles:
    if 'Heading' in s.name:
        print("Style in doc:", s.name)
