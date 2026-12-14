# -*- coding: utf-8 -*-
"""用标准库手搓一个最小 docx，不依赖 python-docx。"""
import zipfile
import os

NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'


def r(text, b=False, i=False, sz=None, color=None):
    pr = ''
    if b:
        pr += '<w:b/>'
    if i:
        pr += '<w:i/>'
    if sz:
        pr += '<w:sz w:val="%d"/>' % sz
    if color:
        pr += '<w:color w:val="%s"/>' % color
    pr = '<w:rPr>%s</w:rPr>' % pr if pr else ''
    return '<w:r>%s<w:t xml:space="preserve">%s</w:t></w:r>' % (pr, text)


def p(runs, style=None, align=None):
    ppr = ''
    if style:
        ppr += '<w:pStyle w:val="%s"/>' % style
    if align:
        ppr += '<w:jc w:val="%s"/>' % align
    ppr = '<w:pPr>%s</w:pPr>' % ppr if ppr else ''
    return '<w:p>%s%s</w:p>' % (ppr, runs)


body = []
body.append(p(r('第一章 总则', b=True, sz=32), style='Heading1'))
body.append(p(r('本方案用于验证 docx 解析、排版与 AI 读写的可行性。')))
body.append(p(r('这是一个') + r('加粗', b=True) + r('、') + r('斜体', i=True) + r('和')
                + r('红色文字', color='FF0000')
                + r('的混排段落。中文标点、英文 ABC 与数字 12345 必须正确断行。')))
body.append(p(r('第二章 表格', b=True, sz=32), style='Heading1'))

rows = []
for row in [['项目', '数量', '备注'], ['苹果', '12', '新鲜'], ['香蕉', '30', '带皮的']]:
    cells = ''.join(
        '<w:tc><w:tcPr><w:tcW w:w="2400" w:type="dxa"/></w:tcPr>%s</w:tc>' % p(r(c))
        for c in row
    )
    rows.append('<w:tr>%s</w:tr>' % cells)
table = (
    '<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/><w:tblBorders>'
    '<w:top w:val="single" w:sz="4"/><w:left w:val="single" w:sz="4"/>'
    '<w:bottom w:val="single" w:sz="4"/><w:right w:val="single" w:sz="4"/>'
    '<w:insideH w:val="single" w:sz="4"/><w:insideV w:val="single" w:sz="4"/>'
    '</w:tblBorders></w:tblPr>%s</w:tbl>' % ''.join(rows)
)
body.append(table)
body.append(p(r('表格之后的一段正文，用来检查分页与间距。')))
body.append(p(r('第三章 结尾', b=True, sz=32), style='Heading1'))
body.append(p(r('结束。')))

document = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
    '<w:document %s xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><w:body>\n%s\n'
    '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1800" '
    'w:bottom="1440" w:left="1800" w:header="851" w:footer="992" w:gutter="0"/></w:sectPr>\n'
    '</w:body></w:document>' % (NS, ''.join(body))
)

styles = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
    '<w:styles %s>\n'
    '<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Times New Roman" '
    'w:eastAsia="宋体" w:hAnsi="Times New Roman"/><w:sz w:val="21"/></w:rPr></w:rPrDefault>'
    '<w:pPrDefault><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr>'
    '</w:pPrDefault></w:docDefaults>\n'
    '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>\n'
    '<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/>'
    '<w:basedOn w:val="Normal"/><w:pPr><w:keepNext/><w:spacing w:before="240" w:after="120"/>'
    '<w:outlineLvl w:val="0"/></w:pPr><w:rPr><w:rFonts w:eastAsia="黑体"/><w:b/>'
    '<w:sz w:val="32"/></w:rPr></w:style>\n'
    '</w:styles>' % NS
)

content_types = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">\n'
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>\n'
    '<Default Extension="xml" ContentType="application/xml"/>\n'
    '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>\n'
    '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>\n'
    '</Types>'
)

rels = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">\n'
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>\n'
    '</Relationships>'
)

doc_rels = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">\n'
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>\n'
    '</Relationships>'
)

out = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'sample1.docx')
with zipfile.ZipFile(out, 'w', zipfile.ZIP_DEFLATED) as z:
    z.writestr('[Content_Types].xml', content_types)
    z.writestr('_rels/.rels', rels)
    z.writestr('word/document.xml', document)
    z.writestr('word/styles.xml', styles)
    z.writestr('word/_rels/document.xml.rels', doc_rels)
print('wrote', out)
