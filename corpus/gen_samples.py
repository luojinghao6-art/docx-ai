# -*- coding: utf-8 -*-
"""生成表格与 PDF 的样例文件。"""
import os
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

HERE = os.path.dirname(os.path.abspath(__file__))


def gen_xlsx():
    wb = Workbook()
    ws = wb.active
    ws.title = '销售'

    ws.merge_cells('A1:D1')
    c = ws['A1']
    c.value = '2026 年销售数据'
    c.font = Font(name='微软雅黑', size=16, bold=True)
    c.alignment = Alignment(horizontal='center', vertical='center')
    c.fill = PatternFill('solid', fgColor='DCE6F1')
    ws.row_dimensions[1].height = 30

    headers = ['地区', '季度', '销售额', '增长率']
    thin = Side(style='thin', color='999999')
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    for i, h in enumerate(headers, start=1):
        c = ws.cell(row=2, column=i, value=h)
        c.font = Font(name='宋体', size=11, bold=True)
        c.fill = PatternFill('solid', fgColor='EEEEEE')
        c.alignment = Alignment(horizontal='center')
        c.border = border

    data = [
        ('华东', 'Q1', 128000, 0.12),
        ('华东', 'Q2', 143500, 0.121),
        ('华北', 'Q1', 96200, -0.03),
        ('华北', 'Q2', 101800, 0.058),
        ('华南', 'Q1', 118400, 0.09),
        ('华南', 'Q2', 130200, 0.0997),
        ('西南', 'Q1', 75400, 0.02),
        ('西南', 'Q2', 81200, 0.077),
    ]
    for r, row in enumerate(data, start=3):
        for col, val in enumerate(row, start=1):
            cell = ws.cell(row=r, column=col, value=val)
            cell.border = border
            cell.font = Font(name='宋体', size=11)
            if col == 3:
                cell.number_format = '#,##0'
            if col == 4:
                cell.number_format = '0.0%'

    total_row = 3 + len(data)
    ws.cell(row=total_row, column=1, value='合计').font = Font(name='宋体', bold=True)
    ws.cell(row=total_row, column=3, value=f'=SUM(C3:C{total_row - 1})')
    ws.cell(row=total_row, column=3).number_format = '#,##0'
    ws.cell(row=total_row, column=3).font = Font(name='宋体', bold=True)

    widths = [12, 10, 14, 12]
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w

    ws2 = wb.create_sheet('说明')
    ws2['A1'] = '这是一份用于验证 xlsx 解析、渲染与 AI 读写的样例。'
    ws2['A2'] = '包含合并单元格、加粗表头、数字格式和 SUM 公式。'
    ws2.column_dimensions['A'].width = 60

    out = os.path.join(HERE, 'sample1.xlsx')
    wb.save(out)
    print('wrote', out)


def gen_pdf():
    from reportlab.lib.pagesizes import A4
    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfbase.cidfonts import UnicodeCIDFont
    from reportlab.pdfgen import canvas

    pdfmetrics.registerFont(UnicodeCIDFont('STSong-Light'))
    out = os.path.join(HERE, 'sample1.pdf')
    c = canvas.Canvas(out, pagesize=A4)
    W, H = A4

    def page_one():
        c.setFont('STSong-Light', 20)
        c.drawString(72, H - 90, '季度经营分析报告')
        c.setFont('STSong-Light', 11)
        y = H - 130
        lines = [
            '本报告用于验证 PDF 的渲染、文本提取与 AI 直接读取能力。',
            'PDF 是绝对定位的字形绘制指令，没有段落和行的语义模型，',
            '所以文本提取需要按基线和坐标重建阅读顺序。',
            '',
            '核心结论：',
            '  1. 华东与华南两区贡献了超过六成的销售额。',
            '  2. 华北二季度环比转正，但仍低于去年同期。',
            '  3. 西南基数小，增速最快但绝对额有限。',
        ]
        for line in lines:
            c.drawString(72, y, line)
            y -= 22
        c.setFont('STSong-Light', 12)
        c.drawString(72, y - 20, '表 1  各区域销售额（单位：元）')
        y -= 50
        rows = [('地区', 'Q1', 'Q2'), ('华东', '128,000', '143,500'),
                ('华北', '96,200', '101,800'), ('华南', '118,400', '130,200')]
        for row in rows:
            c.drawString(90, y, row[0])
            c.drawString(220, y, row[1])
            c.drawString(340, y, row[2])
            y -= 20
        c.showPage()

    def page_two():
        c.setFont('STSong-Light', 16)
        c.drawString(72, H - 90, '第二章 方法说明')
        c.setFont('STSong-Light', 11)
        y = H - 130
        for i in range(1, 16):
            c.drawString(72, y, f'第 {i} 段：这里是用于验证分页与多页文本提取的正文内容。')
            y -= 24
        c.showPage()

    page_one()
    page_two()
    c.save()
    print('wrote', out)


if __name__ == '__main__':
    gen_xlsx()
    gen_pdf()
