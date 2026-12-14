"""生成 100 页 PDF，每页 50 行英文正文（用于首屏/翻页/缩放基准）。"""
import sys, os
from reportlab.pdfgen import canvas
from reportlab.lib.pagesizes import A4

pages = int(sys.argv[1]) if len(sys.argv) > 1 else 100
out = sys.argv[2] if len(sys.argv) > 2 else os.path.join(os.path.dirname(__file__), 'big.pdf')

c = canvas.Canvas(out, pagesize=A4)
W, H = A4
line = ("Performance baseline line for document viewer: the quick brown fox jumps "
        "over the lazy dog while the renderer measures each glyph run. ")
for p in range(pages):
    c.setFont('Helvetica-Bold', 16)
    c.drawString(50, H - 60, f'Performance Baseline — Page {p + 1} / {pages}')
    c.setFont('Helvetica', 10)
    y = H - 100
    for i in range(50):
        c.drawString(50, y, (line * 3)[:110] + f' [{p + 1}-{i + 1}]')
        y -= 14
    c.showPage()
c.save()
print({'out': out, 'pages': pages, 'bytes': os.path.getsize(out)})
