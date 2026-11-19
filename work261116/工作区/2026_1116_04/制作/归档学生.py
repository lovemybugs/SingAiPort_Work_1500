import json,shutil,hashlib,collections,datetime,sys
from pathlib import Path
root=Path('/root/Work/work261116/工作区/2026_1116_04');r=root/(sys.argv[1] if len(sys.argv)>1 else '第01轮');cfg=json.loads((r/'独立输入目录.json').read_text());base=Path(cfg['path']);sid=cfg['actual_id'];log=next(Path('/root/.codex/sessions/2026/11/16').glob(f'*{sid}.jsonl'));rows=[json.loads(l) for l in log.open()]
finished=[x for x in rows if x.get('type')=='event_msg' and x.get('payload',{}).get('type')=='task_complete']
print('log',log,'finished_event',bool(finished))
(r/'运行日志').mkdir(exist_ok=True);shutil.copy2(log,r/'运行日志/学生完整日志.jsonl')
for d in ['答卷','工作']:
 dest=r/('答卷' if d=='答卷' else '学生工作原件')
 shutil.copytree(base/d,dest,dirs_exist_ok=True)
calls=[];messages=[];commands=[]
for n,o in enumerate(rows,1):
 v=o.get('payload',{});typ=v.get('type');it=v.get('item',{})
 if o.get('type')=='response_item' and typ in ['custom_tool_call','function_call']:calls.append({'line':n,'timestamp':o['timestamp'],**v})
 if o.get('type')=='response_item' and typ in ['message','agent_message']:messages.append({'line':n,'timestamp':o['timestamp'],**v})
 if o.get('type')=='event_msg' and it.get('type')=='CommandExecution':commands.append({'line':n,'timestamp':o['timestamp'],**it})
(r/'运行日志/学生工具调用全量.json').write_text(json.dumps(calls,ensure_ascii=False,indent=2));(r/'运行日志/学生消息全量.json').write_text(json.dumps(messages,ensure_ascii=False,indent=2));(r/'运行日志/命令执行全量.json').write_text(json.dumps(commands,ensure_ascii=False,indent=2))
responses={o.get('payload',{}).get('response_id') for o in rows if o.get('type')=='token_usage_record'};responses.discard(None)
sha=[{'file':str(p.relative_to(r)),'sha256':hashlib.sha256(p.read_bytes()).hexdigest(),'bytes':p.stat().st_size} for p in (r/'答卷').rglob('*') if p.is_file()]
(r/'原答卷SHA256.json').write_text(json.dumps(sha,ensure_ascii=False,indent=2))
meta=rows[0]['payload'];summary={'student_id':sid,'parent_id':meta.get('parent_thread_id'),'start':meta.get('timestamp'),'last_log_time':rows[-1].get('timestamp'),'assistant_response_ids':len(responses),'top_level_tool_calls':len(calls),'tool_names':dict(collections.Counter(x['name'] for x in calls)),'command_events':len(commands),'raw_log_source':str(log),'raw_log_sha256':hashlib.sha256(log.read_bytes()).hexdigest(),'task_complete_event':bool(finished),'answer_files':sha}
(r/'运行日志/运行统计.json').write_text(json.dumps(summary,ensure_ascii=False,indent=2));print(json.dumps(summary,ensure_ascii=False,indent=2))
