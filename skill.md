---
name: thesis-anonymizer
description: 集美大学（及同模板高校）本科毕业论文匿名版自动生成。从正常版 docx 出发，用黑块覆盖封面/诚信书/授权书/页眉/致谢中的身份信息，生成与正常版页数完全一致的匿名 docx + 匿名 PDF，用于学信网抽查。当用户提到"匿名版""学信网抽查""盲审版""归档系统上传""黑块覆盖个人信息"时触发。
---

# 论文匿名版生成 Skill

学校上传系统通常要求归档 4 份论文文件：

```
学号-姓名-正常版.docx
学号-姓名-正常版.pdf
学号-姓名-匿名版.docx   ← 本 skill 生成
学号-姓名-匿名版.pdf   ← 本 skill 生成
```

匿名版要求**隐去学位授予单位、指导老师、论文作者**等可识别身份的信息，覆盖范围：封面、页眉、诚信书、版权使用授权书、致谢章节。学校提供的"匿名处理示例"图通常展示用**黑色矩形覆盖**敏感字段，本 skill 即按此规则实现。

---

## 核心原则（避坑）

1. **页数必须与正常版一致** — 匿名 PDF 页数若与正常版不同，意味着分页飘了，目录失效，会被打回。
2. **不要用 LibreOffice 转 PDF** — LO 与 Word 的字体度量不同，会导致分页漂移（实测 69 页变 75 页）。Mac 上**必须用 Microsoft Word 转 PDF**。
3. **黑块字符 = 原字符长度** — 用 `█`（U+2588，全角实心方块）替换敏感字符，**保持等长**，docx 的 run 格式和分页规则不变。
4. **单元格盖黑用 OOXML `<w:shd>` shading**，配合清空文字 + 移除图片，等效真黑块。
5. **页眉里"集美大学"** — 偶数页页眉有"集美大学学士学位论文"字样，必须替换。
6. **Linked headers 只需改一次** — 多个 section 共享同一个 header XML（`is_linked_to_previous=True` 或缺省 headerReference），脚本里看到"只替换了 3/20 节"是正常的，因为剩下 17 节渲染时引用同一份 XML。
7. **致谢里的人名** — 必然提到导师、同学，需逐个查找替换。

---

## 输入参数

把以下信息填到脚本顶部的 `IDENTITY` 字典：

```python
IDENTITY = {
    "school":   "集美大学",          # 中文校名
    "school_en": "JIMEI UNIVERSITY", # 英文校名（封面 logo 区可能用）
    "college":  "计算机工程学院",
    "major":    "计算机科学与技术",  # 不需要盖（属于专业，匿名示例保留）
    "grade":    "2022级",
    "class":    "计算2211",
    "name":     "学生A",
    "id":       "2022XXXXXXXX",
    "advisor":  "教授A",
    "advisor_title": "讲师",         # 不需要盖
    "co_advisors": ["教授B"],          # 致谢里可能提到的其他老师
}
INPUT_DOCX  = "/path/to/正常版.docx"
OUTPUT_DOCX = "/path/to/匿名版.docx"
```

---

## 流程（5 步）

### Step 1：扫描 docx 结构

先了解模板长什么样，不要凭空假设表格结构。用 python-docx 打印所有表格和段落里出现身份关键词的位置：

```python
from docx import Document
d = Document(INPUT_DOCX)

keywords = list(IDENTITY.values())
keywords = [k for k in keywords if isinstance(k, str)]  # 过滤掉 list

# 找段落
for i, p in enumerate(d.paragraphs):
    for k in keywords:
        if k in p.text:
            print(f"p{i} [{k}]: {p.text[:120]!r}")
            break

# 找表格
for ti, t in enumerate(d.tables):
    for ri, row in enumerate(t.rows):
        for ci, cell in enumerate(row.cells):
            for k in keywords:
                if k in cell.text:
                    print(f"T{ti}r{ri}c{ci} [{k}]: {cell.text[:120]!r}")
                    break

# 找偶数页页眉
for si, sec in enumerate(d.sections):
    for p in sec.even_page_header.paragraphs:
        if p.text.strip():
            print(f"S{si} even-header: {p.text!r}")
```

集美大学模板下，通常会看到：
- **Table 0**：封面顶部学校 LOGO 区（2x2）
- **Table 1**：封面信息表（5x5），含学院/年级/班级/姓名/学号/导师
- **Table 2**：题目+诚信书复合表（5x6），含姓名/学号/导师/学院 + 诚信书正文
- **Table 3**：版权使用授权书表（4x7），结构与 Table 2 类似 + 授权书正文（含 "集美大学" × 2 和 "手写签名" × 2）
- **段落 p22 / p26**：诚信书 / 授权书 标题，含 "集美大学"
- **致谢段落**：含 "教授A"、"教授B"、"集美大学"、"计算机工程学院"
- **偶数页页眉**：每节都是 "集美大学学士学位论文"

### Step 2：决定保留 vs 黑块

参考学校提供的"匿名处理示例"图。集美大学的规则是：

| 项目 | 处理 |
|---|---|
| 学校名 (集美大学 / JIMEI UNIVERSITY) | **黑块** |
| 学院 | **黑块** |
| 年级 + 班级 | **黑块** |
| 姓名 | **黑块** |
| 学号 | **黑块** |
| 指导老师姓名 | **黑块** |
| 题目 | **保留** |
| 专业（如"计算机科学与技术"） | **保留** |
| 职称（如"讲师"） | **保留** |
| 日期 | **保留** |
| 诚信书/授权书正文条款 | **保留**（但其中"集美大学"和"手写签名"要 inline 替换） |

### Step 3：跑匿名脚本

完整脚本见文末 `anonymize_thesis.py`。它做三件事：
1. 给指定 cell 加 `<w:shd>` 黑底，清空文字，移除内部图片（学校 logo）
2. 用 `█ × len(原文)` 等长替换段落里的身份字符串
3. 遍历所有 section 的偶数页页眉，inline 替换 "集美大学"

```bash
uv run --with python-docx --with lxml python anonymize_thesis.py
```

### Step 4：用 Microsoft Word 转 PDF（Mac）

**不要用 LibreOffice。** 必须用 Word，因为正常版 PDF 也是 Word 渲染的，只有同引擎才保证页数一致。

```bash
osascript <<'AS'
tell application "Microsoft Word"
    set inDoc to open file name (POSIX file "/path/to/匿名版.docx" as string)
    save as inDoc file name "/path/to/匿名版.pdf" file format format PDF
    close inDoc saving no
end tell
AS
```

Windows 用户可用 `docx2pdf` Python 包，它会调本机 Word COM。

### Step 5：验证

跑两个检查：

```python
# 1. 残留身份扫描（应全部 0 命中）
from docx import Document
d = Document(OUTPUT_DOCX)
for k in keywords:
    for p in d.paragraphs:
        assert k not in p.text, f"残留: {k}"
    for t in d.tables:
        for row in t.rows:
            for cell in row.cells:
                assert k not in cell.text, f"残留 in cell: {k}"

# 2. PDF 页数对齐（匿名版必须等于正常版）
from pypdf import PdfReader
n_normal  = len(PdfReader("正常版.pdf").pages)
n_anon    = len(PdfReader("匿名版.pdf").pages)
assert n_normal == n_anon, f"页数不一致: {n_normal} vs {n_anon}"
```

如果 PDF 页数不一致，**最可能的原因是用了 LibreOffice 转 PDF**。改用 Word。

---

## 完整脚本

```python
# anonymize_thesis.py
"""集美大学本科毕业论文匿名版生成（黑块覆盖法）"""
from docx import Document
from docx.oxml.ns import qn
from lxml import etree

# ============ 用户配置 ============
IDENTITY = {
    "school":   "集美大学",
    "school_en": "JIMEI UNIVERSITY",
    "college":  "计算机工程学院",
    "grade":    "2022级",
    "class":    "计算2211",
    "name":     "学生A",
    "id":       "2022XXXXXXXX",
    "advisor":  "教授A",
    "co_advisors": ["教授B"],
}
INPUT_DOCX  = "/path/to/正常版.docx"
OUTPUT_DOCX = "/path/to/匿名版.docx"

BLOCK = "█"

# ============ 工具函数 ============
def blackout_cell(cell):
    """单元格变纯黑：清文字 + 清图片 + 黑底纹"""
    tc = cell._tc
    tc_pr = tc.get_or_add_tcPr()
    for shd in tc_pr.findall(qn("w:shd")):
        tc_pr.remove(shd)
    shd = etree.SubElement(tc_pr, qn("w:shd"))
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), "000000")
    for p in cell.paragraphs:
        for r in p.runs:
            r.text = ""
    # 移除学校 logo 图片
    for tag in ("w:drawing", "w:pict"):
        for el in tc.iter(qn(tag)):
            el.getparent().remove(el)

def inline_replace_in_paragraph(paragraph, old, new):
    """段落内联替换 old → new，等长时保留 run 格式"""
    runs = paragraph.runs
    full = "".join(r.text or "" for r in runs)
    if old not in full:
        return 0
    count = full.count(old)
    new_full = full.replace(old, new)
    if len(old) == len(new) and runs:
        offset = 0
        for r in runs:
            n = len(r.text or "")
            r.text = new_full[offset:offset + n]
            offset += n
    elif runs:
        runs[0].text = new_full
        for r in runs[1:]:
            r.text = ""
    return count

def inline_replace_anywhere(container, old, new):
    return sum(inline_replace_in_paragraph(p, old, new)
               for p in container.paragraphs)

# ============ 主流程 ============
doc = Document(INPUT_DOCX)

# Table 0：学校 LOGO 区全黑
for row in doc.tables[0].rows:
    for cell in row.cells:
        blackout_cell(cell)

# Table 1：封面信息表（保留 学院/年级/姓名/学号/导师 的 label，盖掉值）
t1 = doc.tables[1]
for r, c in [(0,1),(0,2),(1,1),(1,2),(1,4),(2,1),(2,2),(2,4),(3,2)]:
    blackout_cell(t1.cell(r, c))

# Table 2：题目+诚信书复合表
t2 = doc.tables[2]
for r, c in [(1,1),(1,5),(2,1),(2,2),(3,1),(3,2),(3,3),(3,4),(3,5)]:
    blackout_cell(t2.cell(r, c))

# Table 3：授权书表 + 正文里的 inline 替换
t3 = doc.tables[3]
for r, c in [(1,1),(1,2),(1,4),(1,6),
             (2,1),(2,2),(2,3),(2,5),(2,6)]:
    blackout_cell(t3.cell(r, c))
inline_replace_anywhere(t3.cell(3, 0), IDENTITY["school"],   BLOCK * len(IDENTITY["school"]))
inline_replace_anywhere(t3.cell(3, 0), "手写签名",            BLOCK * 4)

# 段落 p22 / p26：诚信书 / 授权书标题
for i in (22, 26):
    inline_replace_in_paragraph(doc.paragraphs[i],
                                IDENTITY["school"],
                                BLOCK * len(IDENTITY["school"]))

# 致谢段落：扫所有段落，先定位标题"致谢"，再处理紧随其后的正文
for i, p in enumerate(doc.paragraphs):
    if p.text.strip() == "致  谢" or p.text.strip() == "致谢":
        # 处理后续 1~5 个段落，直到下一个 Heading
        for j in range(i + 1, min(i + 6, len(doc.paragraphs))):
            tgt = doc.paragraphs[j]
            for k in [IDENTITY["advisor"], *IDENTITY["co_advisors"],
                      IDENTITY["school"], IDENTITY["college"]]:
                inline_replace_in_paragraph(tgt, k, BLOCK * len(k))
        break

# 偶数页页眉：每节都换
for sec in doc.sections:
    try:
        for p in sec.even_page_header.paragraphs:
            inline_replace_in_paragraph(p, IDENTITY["school"],
                                        BLOCK * len(IDENTITY["school"]))
    except Exception:
        pass

doc.save(OUTPUT_DOCX)
print(f"✓ 匿名 docx 已生成: {OUTPUT_DOCX}")
```

---

## 文件命名 & 归档清单

学校要求的命名格式（**严格遵守**）：

```
学号-姓名-正常版.docx
学号-姓名-正常版.pdf
学号-姓名-匿名版.docx
学号-姓名-匿名版.pdf
查重报告简洁版.pdf          ← 知网，且必须是归档前最终版（不能用答辩前那次）
源代码.zip
```

如果**学校 AIGC 系统检测 > 30%**，还要把自费的知网 AIGC 报告塞进源代码 zip 一起传。低于 30% 不用。

---

## 常见坑

| 现象 | 原因 | 解决 |
|---|---|---|
| 匿名 PDF 比正常版多 6 页 | 用了 LibreOffice 转 PDF | 改用 Word（AppleScript 或手动 File → Save As → PDF） |
| 偶数页页眉只换了几节 | linked headers 共享 XML，count 是"实际修改的 XML 节点数"而非"section 数"，渲染时已全覆盖 | 不是 bug，跑完去 docx 里逐节验证下即可 |
| 单元格盖了黑但能看到学校 logo | logo 是独立图片，cell shading 盖不住 | `blackout_cell` 里加了移除 `<w:drawing>` 和 `<w:pict>` 的逻辑 |
| 黑块字符长度跟原文不等长 | 漏数了汉字数 | 严格用 `BLOCK * len(原字符串)` |
| 题目和教务系统不一致 | 论文里改过题目但教务系统没改 | 登录新教务系统核对，必须完全一致，否则学信网抽查会拒 |
| 关键词数量不对 | 学校要求 3-5 个 | 跑前检查 `[关键词]` 那一行 |

---

## 提交前自检清单

- [ ] 4 份文件命名完全匹配 `学号-姓名-{正常版,匿名版}.{docx,pdf}`
- [ ] 匿名版 PDF 页数 == 正常版 PDF 页数
- [ ] 匿名版 docx 里 grep 不到任何身份关键词（学校/学院/姓名/学号/班级/年级/导师/JIMEI）
- [ ] 章节顺序：封面 → 诚信书 → 授权书 → 中外文摘要 → 关键词 → 目录 → 引言 → 正文 → 结论 → **致谢** → 参考文献 → 附录
- [ ] 关键词 3-5 个
- [ ] 题目与教务系统字字一致
- [ ] 查重报告是归档前最终版的知网报告（不是答辩前那次）
- [ ] 学校官方 AIGC 检测 < 30%（否则补传自费知网 AIGC）
- [ ] 源代码 zip 内不含 `.git`、不含构建产物、不含本地凭证
