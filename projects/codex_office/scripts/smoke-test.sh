#!/usr/bin/env bash
set -euo pipefail

# Offline, no login, no model requests, no writes to the mounted project.
test "$(id -u)" = 0
test "$HOME" = /root
test "$CODEX_HOME" = /root/.codex
uname -m
dpkg --print-architecture
node --version
npm --version
codex --version
python --version
python -m pip check
libreoffice --version
pandoc --version
pdfinfo -v
fc-match 'Noto Sans CJK SC'
test -n "$(fc-list :lang=zh)"

test_dir=$(mktemp -d /tmp/codex-office-smoke.XXXXXX)
trap 'rm -rf -- "$test_dir"' EXIT
export OFFICE_SMOKE_DIR="$test_dir"
python - <<'PY'
import os, sys
from pathlib import Path
import docx, pptx, openpyxl, pandas, numpy, matplotlib, PIL, pypdf, reportlab, requests
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from matplotlib import pyplot as plt
from reportlab.pdfgen import canvas
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.cidfonts import UnicodeCIDFont
assert sys.prefix == '/opt/venv', sys.prefix
p = Path(os.environ['OFFICE_SMOKE_DIR'])
d = docx.Document()
r = d.add_paragraph().add_run('中文办公测试 Office smoke test')
r.font.name = 'Noto Sans CJK SC'
fonts = OxmlElement('w:rFonts')
fonts.set(qn('w:eastAsia'), 'Noto Sans CJK SC')
r._element.get_or_add_rPr().append(fonts)
d.save(p / 'document.docx')
assert '中文' in docx.Document(p / 'document.docx').paragraphs[0].text
deck = pptx.Presentation()
slide = deck.slides.add_slide(deck.slide_layouts[1])
slide.shapes.title.text = '中文演示测试'
for paragraph in slide.shapes.title.text_frame.paragraphs:
    for run in paragraph.runs:
        run.font.name = 'Noto Sans CJK SC'
deck.save(p / 'slides.pptx')
assert len(pptx.Presentation(p / 'slides.pptx').slides) == 1
df = pandas.DataFrame({'项目': ['甲', '乙'], '数值': numpy.array([1, 2])})
df.to_excel(p / 'table.xlsx', index=False)
assert pandas.read_excel(p / 'table.xlsx')['数值'].sum() == 3
plt.rcParams['font.sans-serif'] = ['Noto Sans CJK SC']
plt.rcParams['axes.unicode_minus'] = False
plt.plot([1, 2], [-1, 2])
plt.title('中文图表测试')
plt.savefig(p / 'chart.png')
plt.close()
with PIL.Image.open(p / 'chart.png') as im:
    im.verify()
pdfmetrics.registerFont(UnicodeCIDFont('STSong-Light'))
c = canvas.Canvas(str(p / 'reportlab.pdf'))
c.setFont('STSong-Light', 14)
c.drawString(50, 750, '中文 PDF 测试')
c.save()
assert len(pypdf.PdfReader(p / 'reportlab.pdf').pages) == 1
PY

mkdir "$test_dir/pdf"
for source in document.docx table.xlsx slides.pptx; do
    timeout 120s libreoffice "-env:UserInstallation=file://$test_dir/lo-profile" \
        --headless --convert-to pdf --outdir "$test_dir/pdf" "$test_dir/$source"
    # LibreOffice can exit 0 even when conversion fails; verify output separately.
    test -s "$test_dir/pdf/${source%.*}.pdf"
    pdfinfo "$test_dir/pdf/${source%.*}.pdf" >/dev/null
done
pdftotext "$test_dir/pdf/document.pdf" "$test_dir/document.txt"
grep -q '中文办公测试' "$test_dir/document.txt"
pdftoppm -f 1 -singlefile -scale-to 800 -png \
    "$test_dir/pdf/document.pdf" "$test_dir/rendered" >/dev/null 2>&1
test -s "$test_dir/rendered.png"
printf '# Smoke test\n' | pandoc -f markdown -t docx -o "$test_dir/pandoc.docx"
test -s "$test_dir/pandoc.docx"
echo 'PASS: CLI、Python 办公文件、中文提取及 Writer/Calc/Impress PDF 转换通过。'
