import fitz,subprocess,os,concurrent.futures
from pathlib import Path
base=Path('/workspace/C4/工作区/20261104_探索');d=fitz.open(base/'中山.pdf')
folder=base/'旧报告页';folder.mkdir(exist_ok=True)
for i,p in enumerate(d):p.get_pixmap(dpi=140).save(folder/f'{i+1:03}.png')
def run(p):
 out=subprocess.run(['tesseract',str(p),'stdout','-l','chi_sim+eng','--psm','3'],capture_output=True,text=True,env={**os.environ,'OMP_THREAD_LIMIT':'1'}).stdout
 p.with_suffix('.txt').write_text(out);return '\n【PDF第'+str(int(p.stem))+'页】\n'+out
with concurrent.futures.ThreadPoolExecutor(max_workers=6) as pool:text=list(pool.map(run,sorted(folder.glob('*.png'))))
(base/'中山OCR.txt').write_text('\n'.join(text));print('OCR complete')
