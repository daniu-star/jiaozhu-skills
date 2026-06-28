---
name: "jiaozhu-skills"
description: "使用 python-docx 生成含真实 OOXML 脚注的 Word 文档。Invoke when user needs to generate docx with footnotes from markdown, or when footnotes are missing/not displaying in Word, or when Word reports unreadable content errors."
---

# 脚注生成技能 jiaozhu-skills

本技能记录使用 python-docx 生成含真实 OOXML 脚注（`w:footnoteReference`）的 Word 文档的完整方法，解决脚注不显示、Word 报错"发现无法读取的内容"等常见问题。参考实现为 `generate_v15.py`，已验证可正常工作。

## 核心问题与根因

### 问题一：脚注不显示（页面底端空白或残缺）

**根因**：对同一 Markdown 脚注的多次引用复用同一 docx 脚注 ID。Word 仅在首次引用所在页渲染脚注文本，后续页面的重复引用不渲染内容。

**示例**：`[^1]` 在导论和第四章各出现一次，若复用 ID=1，第四章页面底端无脚注内容。

**解决方案**：每次引用分配唯一 ID，footnotes.xml 为每个唯一 ID 创建独立条目。

### 问题二：Word 报错"发现无法读取的内容"

**根因**（多重）：
1. 用字符串拼接构造 footnotes.xml，易产生 XML 转义不完整、命名空间格式偏差
2. 未设置 theme1.xml 主题字体，Word 无法解析字体引用
3. 仅在 sectPr 注入 footnotePr，未在 settings.xml 注入文档级 footnotePr
4. 用原始 OxmlElement 拼装脚注样式后追加到 `<w:styles>`，样式结构可能不符合 OOXML schema

**解决方案**：改用 lxml.etree 构造 XML，调用 setup_theme_fonts 设置主题字体，在 settings.xml 注入 footnotePr，用 styles.add_style() API 创建样式。

## 完整实现架构

### 1. 全局脚注 ID 映射

```python
_fn_id_counter = 1
_fn_new_id_to_original = {}  # new_id -> original_fn number

def reset_fn_mapping():
    global _fn_id_counter, _fn_new_id_to_original
    _fn_id_counter = 1
    _fn_new_id_to_original = {}

def get_next_fn_id(original_fn):
    """为每处引用分配唯一 ID"""
    global _fn_id_counter, _fn_new_id_to_original
    new_id = _fn_id_counter
    _fn_id_counter += 1
    _fn_new_id_to_original[new_id] = original_fn
    return new_id
```

### 2. 脚注引用标记函数

```python
def add_footnote_ref(paragraph, footnote_id):
    """在段落中插入 w:footnoteReference。
    rPr 元素顺序：rStyle → rFonts → sz（OOXML schema 要求）"""
    run = paragraph.add_run()
    rPr = run._element.get_or_add_rPr()
    rStyle = OxmlElement('w:rStyle')
    rStyle.set(qn('w:val'), 'FootnoteReference')
    rPr.append(rStyle)
    rFonts = OxmlElement('w:rFonts')
    rFonts.set(qn('w:ascii'), 'Times New Roman')
    rFonts.set(qn('w:hAnsi'), 'Times New Roman')
    rFonts.set(qn('w:eastAsia'), '宋体')
    rFonts.set(qn('w:cs'), 'Times New Roman')
    rFonts.set(qn('w:hint'), 'eastAsia')
    rPr.append(rFonts)
    sz = OxmlElement('w:sz')
    sz.set(qn('w:val'), '21')  # 10.5pt
    rPr.append(sz)
    footnoteRef = OxmlElement('w:footnoteReference')
    footnoteRef.set(qn('w:id'), str(footnote_id))
    run._element.append(footnoteRef)
```

### 3. 正文脚注解析

```python
def add_text_with_footnotes(paragraph, text, font_name='宋体', size=Pt(10.5), bold=False):
    """用 re.split 切分文本，[^N] 标记替换为脚注引用。
    每处 [^N] 调用 get_next_fn_id 分配唯一 ID。"""
    parts = re.split(r'\[\^(\d+)\]', text)
    for i, part in enumerate(parts):
        if i % 2 == 0:
            if part:
                run = paragraph.add_run(part)
                set_run_font(run, font_name, size, bold=bold)
        else:
            fn_original = int(part)
            new_id = get_next_fn_id(fn_original)
            add_footnote_ref(paragraph, new_id)
```

### 4. 主题字体设置（关键）

```python
def setup_theme_fonts(doc):
    """修改 theme1.xml，设置 majorFont/minorFont。
    latin=Times New Roman, ea=宋体。
    缺失此步骤会导致 Word 报错。"""
    theme_part = doc.part.part_related_by(
        'http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme'
    )
    theme_xml = etree.fromstring(theme_part.blob)
    nsmap = {'a': A_NS}
    for font_type in ['majorFont', 'minorFont']:
        font_elem = theme_xml.find(f'.//a:fontScheme/a:{font_type}', nsmap)
        if font_elem is not None:
            latin = font_elem.find('a:latin', nsmap)
            if latin is not None:
                latin.set('typeface', 'Times New Roman')
            ea = font_elem.find('a:ea', nsmap)
            if ea is not None:
                ea.set('typeface', '宋体')
    theme_part._blob = etree.tostring(
        theme_xml, xml_declaration=True, encoding='UTF-8', standalone=True
    )
```

### 5. 脚注样式创建（关键）

```python
def setup_styles(doc):
    """用 styles.add_style() API 创建脚注样式。
    必须显式设置 styleId 为无空格形式（FootnoteText、FootnoteReference）。"""
    styles = doc.styles
    # Normal 样式
    normal = styles['Normal']
    normal.font.name = '宋体'
    normal.font.size = Pt(10.5)
    normal.paragraph_format.line_spacing = 1.5
    normal.paragraph_format.first_line_indent = Cm(0.74)
    # ... rFonts 设置 ...

    # FootnoteText 段落样式
    try:
        fn_text = styles['Footnote Text']
    except KeyError:
        fn_text = styles.add_style('Footnote Text', WD_STYLE_TYPE.PARAGRAPH)
    fn_text.font.name = '宋体'
    fn_text.font.size = Pt(9)
    # ... 字体设置 ...
    fn_text.element.set(qn('w:styleId'), 'FootnoteText')  # 强制无空格 styleId

    # FootnoteReference 字符样式
    try:
        fn_ref = styles['Footnote Reference']
    except KeyError:
        fn_ref = styles.add_style('Footnote Reference', WD_STYLE_TYPE.CHARACTER)
    fn_ref.font.superscript = True
    fn_ref.element.set(qn('w:styleId'), 'FootnoteReference')  # 强制无空格 styleId
```

### 6. settings.xml 注入 footnotePr（关键）

```python
def setup_footnote_settings(doc):
    """在 settings.xml 的 <w:settings> 注入 <w:footnotePr>。
    注意：是 settings.xml 不是 sectPr！"""
    settings = doc.settings.element
    existing = settings.find(qn('w:footnotePr'))
    if existing is None:
        footnotePr = OxmlElement('w:footnotePr')
        settings.append(footnotePr)
```

### 7. footnotes.xml 构造（关键）

```python
def create_footnotes_part(doc, fn_new_id_to_original, footnote_definitions):
    """用 lxml.etree 构造 footnotes.xml 并注册为 Part。
    绝不要用字符串拼接！"""
    root = etree.Element(qn('w:footnotes'), nsmap={'w': W_NS})

    # 分隔符脚注（必须存在）
    sep = etree.SubElement(root, qn('w:footnote'))
    sep.set(qn('w:type'), 'separator')
    sep.set(qn('w:id'), '-1')
    sep_p = etree.SubElement(sep, qn('w:p'))
    sep_r = etree.SubElement(sep_p, qn('w:r'))
    etree.SubElement(sep_r, qn('w:separator'))

    # 续分隔符脚注（必须存在）
    cont_sep = etree.SubElement(root, qn('w:footnote'))
    cont_sep.set(qn('w:type'), 'continuationSeparator')
    cont_sep.set(qn('w:id'), '0')
    cont_p = etree.SubElement(cont_sep, qn('w:p'))
    cont_r = etree.SubElement(cont_p, qn('w:r'))
    etree.SubElement(cont_r, qn('w:continuationSeparator'))

    # 内容脚注——每个唯一 ID 一条
    for new_id in sorted(fn_new_id_to_original.keys()):
        original_fn = fn_new_id_to_original[new_id]
        text = footnote_definitions.get(original_fn, "[缺失脚注内容]")
        text = chineseize_quotes(text)

        fn = etree.SubElement(root, qn('w:footnote'))
        fn.set(qn('w:id'), str(new_id))
        p = etree.SubElement(fn, qn('w:p'))
        pPr = etree.SubElement(p, qn('w:pPr'))
        pStyle = etree.SubElement(pPr, qn('w:pStyle'))
        pStyle.set(qn('w:val'), 'FootnoteText')

        # 脚注引用标记 run
        r1 = etree.SubElement(p, qn('w:r'))
        rPr1 = etree.SubElement(r1, qn('w:rPr'))
        rStyle1 = etree.SubElement(rPr1, qn('w:rStyle'))
        rStyle1.set(qn('w:val'), 'FootnoteReference')
        rFonts1 = etree.SubElement(rPr1, qn('w:rFonts'))
        rFonts1.set(qn('w:ascii'), 'Times New Roman')
        rFonts1.set(qn('w:hAnsi'), 'Times New Roman')
        rFonts1.set(qn('w:eastAsia'), '宋体')
        rFonts1.set(qn('w:cs'), 'Times New Roman')
        rFonts1.set(qn('w:hint'), 'eastAsia')
        etree.SubElement(r1, qn('w:footnoteRef'))

        # 脚注文本 run
        r2 = etree.SubElement(p, qn('w:r'))
        rPr2 = etree.SubElement(r2, qn('w:rPr'))
        rFonts2 = etree.SubElement(rPr2, qn('w:rFonts'))
        rFonts2.set(qn('w:ascii'), 'Times New Roman')
        rFonts2.set(qn('w:hAnsi'), 'Times New Roman')
        rFonts2.set(qn('w:eastAsia'), '宋体')
        rFonts2.set(qn('w:cs'), 'Times New Roman')
        rFonts2.set(qn('w:hint'), 'eastAsia')
        sz = etree.SubElement(rPr2, qn('w:sz'))
        sz.set(qn('w:val'), '18')  # 9pt
        szCs = etree.SubElement(rPr2, qn('w:szCs'))
        szCs.set(qn('w:val'), '18')
        t = etree.SubElement(r2, qn('w:t'))
        t.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')
        t.text = ' ' + text

    # 序列化
    xml_bytes = etree.tostring(
        root, xml_declaration=True, encoding='UTF-8', standalone=True
    )

    # 注册为 Part
    partname = PackURI('/word/footnotes.xml')
    content_type = 'application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml'
    footnotes_part = Part(partname, content_type, xml_bytes, doc.part.package)
    doc.part.relate_to(footnotes_part, RT.FOOTNOTES)

    # 验证关系建立
    for rel in doc.part.rels.values():
        if rel.reltype == RT.FOOTNOTES:
            return footnotes_part
    print("WARNING: footnotes part relationship NOT established!")
    return footnotes_part
```

### 8. 主流程调用顺序

```python
def generate_docx():
    elements, footnotes = parse_markdown(MD_PATH)
    reset_fn_mapping()  # 重置脚注映射

    doc = Document()
    # 页面设置 ...

    setup_styles(doc)           # 1. 创建样式
    setup_theme_fonts(doc)      # 2. 设置主题字体
    setup_footnote_settings(doc)  # 3. 注入 settings.xml footnotePr

    # 解析正文，调用 add_text_with_footnotes ...

    create_footnotes_part(doc, _fn_new_id_to_original, footnotes)  # 4. 创建脚注部件
    doc.save(DOCX_PATH)
```

## 必须遵守的规范

1. **唯一 ID 策略**：每处 `[^N]` 引用分配唯一 docx ID，不复用
2. **lxml 构造 XML**：用 `etree.Element` + `etree.tostring`，不用字符串拼接
3. **三件套设置**：`setup_styles` + `setup_theme_fonts` + `setup_footnote_settings` 缺一不可
4. **样式 API**：用 `styles.add_style()` 创建，显式设置无空格 styleId
5. **分隔符脚注**：footnotes.xml 必须包含 id=-1（separator）和 id=0（continuationSeparator）
6. **Part 注册**：用 `Part(partname, content_type, blob, package)` + `doc.part.relate_to(part, RT.FOOTNOTES)`
7. **rPr 顺序**：rStyle → rFonts → sz → szCs → vertAlign（OOXML schema 要求）
8. **rFonts hint**：设置 `w:hint='eastAsia'` 确保中文字符使用东亚字体

## 常见错误对照表

| 症状 | 根因 | 修复 |
|------|------|------|
| 脚注 13/17/18/19 不显示 | 重复引用复用同一 ID | 改用唯一 ID 策略 |
| Word 报错"无法读取的内容" | 字符串拼接 XML 格式错误 | 改用 lxml.etree 构造 |
| Word 报错"无法读取的内容" | 未设置 theme1.xml 字体 | 调用 setup_theme_fonts |
| 脚注样式不生效 | 用 OxmlElement 拼装样式 | 用 styles.add_style() API |
| 脚注渲染引擎未初始化 | 仅在 sectPr 注入 footnotePr | 在 settings.xml 注入 footnotePr |
| 中文字符字体异常 | 未设置 w:hint='eastAsia' | 在 rFonts 中添加 hint |

## 自检清单

生成 docx 后执行以下验证：
- [ ] word/footnotes.xml 存在
- [ ] [Content_Types].xml 含 footnotes Override
- [ ] word/_rels/document.xml.rels 含 footnotes Relationship
- [ ] document.xml 中 w:footnoteReference 数量 == footnotes.xml 中内容脚注数量
- [ ] theme1.xml majorFont/minorFont latin=Times New Roman, ea=宋体
- [ ] settings.xml 含 w:footnotePr
- [ ] styles.xml 含 styleId=FootnoteText 和 styleId=FootnoteReference
- [ ] Word 打开不报错
- [ ] 所有脚注在对应页面底端正确渲染
