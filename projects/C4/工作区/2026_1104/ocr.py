import pymupdf,concurrent.futures,subprocess,pathlib
base=pathlib.Path('/workspace/C4/工作区/2026_1104');d=pymupdf.open(base/'公交绩效.pdf')
for i,p in enumerate(d):
 if i<6:continue
 p.get_pixmap(matrix=pymupdf.Matrix(1.8,1.8)).save(base/f'p{i+1:03}.png')
def work(p):
 r=subprocess.run(['tesseract',str(p),'stdout','-l','chi_sim+eng','--psm','3'],capture_output=True,text=True);p.with_suffix('.ocr').write_text(r.stdout);return p.stem
with concurrent.futures.ThreadPoolExecutor(max_workers=6) as ex:
 for n in ex.map(work,sorted(base.glob('p*.png'))):print(n,flush=True)
with open(base/'公交OCR.txt','w') as f:
 for p in sorted(base.glob('p*.ocr')):f.write('\n【PDF '+p.stem+'】\n'+p.read_text())
