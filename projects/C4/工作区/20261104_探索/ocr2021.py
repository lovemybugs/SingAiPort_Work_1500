import fitz,subprocess,os,concurrent.futures
from pathlib import Path
b=Path('/workspace/C4/工作区/20261104_探索');folder=b/'2021页';folder.mkdir(exist_ok=True)
def run(i):
 d=fitz.open(b/'中山2021.pdf');p=folder/f'{i+1:03}.png';d[i].get_pixmap(dpi=160).save(p)
 out=subprocess.run(['tesseract',str(p),'stdout','-l','chi_sim+eng','--psm','3'],capture_output=True,text=True,env={**os.environ,'OMP_THREAD_LIMIT':'1'}).stdout
 p.with_suffix('.txt').write_text(out);return '\n【PDF第'+str(i+1)+'页】\n'+out
with concurrent.futures.ThreadPoolExecutor(max_workers=6) as pool:
 for t in pool.map(run,range(108)):
  with (b/'中山2021OCR.txt').open('a') as f:f.write(t)
print('OCR complete')
