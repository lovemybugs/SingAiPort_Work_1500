import requests,pymupdf as fitz,pathlib,concurrent.futures
p=pathlib.Path(__file__).parent
a=[('天台学校规划','https://zjjcmspublic.oss-cn-hangzhou-zwynet-d01-a.internet.cloud.zj.gov.cn/jcms_files/jcms1/web3221/site/attach/0/9f4e658c83a843e8a47c8820f10dcd27.pdf'),('嘉善学校规划','https://zjjcmspublic.oss-cn-hangzhou-zwynet-d01-a.internet.cloud.zj.gov.cn/jcms_files/jcms1/web3187/site/attach/old/-1/5c130fbd6e7b48f5b907a3967352a733.pdf'),('益阳基础教育规划','https://www.yiyang.gov.cn/xxgkpt/uploadfiles/201803/20180321170953592.pdf')]
def run(v):
 n,u=v
 try:
  r=requests.get(u,timeout=25);r.raise_for_status();d=fitz.open(stream=r.content,filetype='pdf');(p/'原件'/f'{n}.pdf').write_bytes(r.content);(p/'核读'/f'{n}.txt').write_text('\n'.join(f'\n【PDF第{i+1}页】\n'+x.get_text() for i,x in enumerate(d)));return(n,len(d),len(r.content))
 except Exception as e:return n,str(e)
with concurrent.futures.ThreadPoolExecutor(max_workers=3) as e:
 for x in e.map(run,a):print(x,flush=True)
