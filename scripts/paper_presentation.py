"""论文共用配色与术语；只调整呈现，不改动计算结果。"""
from pathlib import Path
import json
import re

COLORS=json.loads((Path(__file__).with_name('research_theme.json')).read_text(encoding='utf-8'))


def citation_number(document, original_number):
    """章节旧脚本保留来源编号；扩写背景加入前两条文献后映射到现行编号。"""
    expanded = any(p.text.startswith('[1] 国家林业和草原局. “关于防控外来林业有害生物')
                   for p in document.paragraphs)
    return original_number + 2 if expanded and 1 <= original_number <= 8 else original_number


def citation_text(document, value):
    return re.sub(r'\[(\d+)\]', lambda m: '[' + str(citation_number(document, int(m[1]))) + ']', value)


def workflow_in_introduction(document):
    return any(re.match(r'^图1-1\s+研究技术路线',p.text) for p in document.paragraphs)


def map_original_figure_text(value):
    """初版技术路线移至引言后，将原图号转换为现行图号；不改源图片文件名。"""
    value=value.replace('图3-1、3-2','图3-1、图3-2').replace('图3-5、3-6','图3-5、图3-6')
    return re.sub(r'图3-([1-6])(?![\d_])',
                  lambda m:'图1-1' if m[1]=='1' else '图3-'+str(int(m[1])-1),value)


def figure_text(document, value):
    return map_original_figure_text(value) if workflow_in_introduction(document) else value


def replace_text_nodes(paragraph, old, new):
    """Replace visible Word text across runs, preserving run properties and other XML."""
    if old==new:return 0
    if not old:raise ValueError('待替换文本不能为空')
    count=0
    while True:
        nodes=paragraph.xpath('.//w:t')
        full=''.join(n.text or '' for n in nodes)
        begin=full.find(old)
        if begin<0:break
        finish=begin+len(old)
        offset=0;first=None;last=None
        for i,node in enumerate(nodes):
            next_offset=offset+len(node.text or '')
            if first is None and offset<=begin<next_offset:first=(i,begin-offset)
            if offset<finish<=next_offset:last=(i,finish-offset);break
            offset=next_offset
        if first is None or last is None:raise ValueError('找不到术语的文本节点范围')
        i,left=first;j,right=last
        prefix=(nodes[i].text or '')[:left]
        suffix=(nodes[j].text or '')[right:]
        nodes[i].text=prefix+new+(suffix if i==j else '')
        if i!=j:
            for k in range(i+1,j):nodes[k].text=''
            nodes[j].text=suffix
        count+=1
    return count


def apply_word_presentation(document):
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    from docx.shared import RGBColor
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    changes=0
    for p in document.element.xpath('//w:p'):
        changes+=replace_text_nodes(p,'发生面积在小班（发生疫情的林地地块）层面统计','发生面积以发生疫情的林地地块为单位统计（下文简称“地块”）')
        changes+=replace_text_nodes(p,'小班（发生疫情的林地地块）','发生疫情的林地地块（下文简称“地块”）')
        changes+=replace_text_nodes(p,'林地小班','发生疫情的林地地块')
        changes+=replace_text_nodes(p,'小班','地块')
    for name in ['Heading 1','Heading 2','Heading 3']:
        if name in document.styles:document.styles[name].font.color.rgb=RGBColor.from_string(COLORS['navy'][1:])
    for name,key in [('研究步骤','teal'),('研究图注','navy'),('研究代码','ink')]:
        if name in document.styles:document.styles[name].font.color.rgb=RGBColor.from_string(COLORS[key][1:])
    for p in document.paragraphs:
        if p.style.name.startswith('Heading'):
            for r in p.runs:r.font.color.rgb=RGBColor.from_string(COLORS['navy'][1:])
    for table in document.tables:
        borders=table._tbl.tblPr.find(qn('w:tblBorders'))
        if borders is not None:
            for edge in borders:edge.set(qn('w:color'),COLORS['border'][1:])
        for i,row in enumerate(table.rows):
            for cell in row.cells:
                pr=cell._tc.get_or_add_tcPr();shading=pr.find(qn('w:shd'))
                if shading is None:shading=OxmlElement('w:shd');pr.append(shading)
                fill=COLORS['navy'] if i==0 else COLORS['pale_blue'] if i%2==0 else '#FFFFFF'
                shading.set(qn('w:val'),'clear');shading.set(qn('w:fill'),fill[1:])
                for p in cell.paragraphs:
                    p.alignment=WD_ALIGN_PARAGRAPH.LEFT
                    for r in p.runs:
                        r.font.color.rgb=RGBColor.from_string('FFFFFF' if i==0 else COLORS['ink'][1:])
                        if i==0:r.bold=True
    document.core_properties.title=document.core_properties.title.replace('小班','地块')
    return {'terminology_changes':changes,'palette':COLORS['name'],'styled_tables':len(document.tables)}
