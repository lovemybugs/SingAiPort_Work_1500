from pathlib import Path
from datetime import datetime, timezone, timedelta
import hashlib, json, shutil, argparse

p=argparse.ArgumentParser();p.add_argument('round_name');a=p.parse_args()
b=Path('/root/Work/work261116/工作区/2026_1116_05')/a.round_name
frozen=json.loads((b/'SHA256清单.json').read_text())
entries = frozen.get('sha256') or {x['path']:x['sha256'] for x in frozen['files']}
for name,digest in entries.items():
    assert hashlib.sha256((b/name).read_bytes()).hexdigest()==digest, name
    if name.startswith('输入/'):
        assert hashlib.sha256((b/'学生作答'/name).read_bytes()).hexdigest()==digest, '学生副本/'+name
source=b/'学生作答/输出';dest=b/'答卷'
assert not list(dest.iterdir()), '原始答卷目录已非空，停止避免覆盖'
for item in source.iterdir():
    if item.is_dir():shutil.copytree(item,dest/item.name)
    else:shutil.copy2(item,dest/item.name)
manifest={str(x.relative_to(dest)):hashlib.sha256(x.read_bytes()).hexdigest()
          for x in sorted(dest.rglob('*')) if x.is_file()}
record={'preserved_at':datetime.now(timezone(timedelta(hours=8))).isoformat(),
        'original_output_dir':str(source),'preserved_dir':str(dest),
        'frozen_hashes_unchanged':True,'sha256':manifest,
        'note':'学生原始生成文件原样复制；评分角色须按学生最终消息识别实际交付文件。'}
(b/'答卷SHA256清单.json').write_text(json.dumps(record,ensure_ascii=False,indent=2))
print(json.dumps(record,ensure_ascii=False,indent=2))
