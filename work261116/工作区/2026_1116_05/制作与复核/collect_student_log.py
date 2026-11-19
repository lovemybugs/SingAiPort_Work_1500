"""Copy the exact student rollout after completion; no content is filtered."""
from pathlib import Path
import argparse, json, hashlib, shutil

parser = argparse.ArgumentParser()
parser.add_argument('agent_path')
parser.add_argument('round_name')
args = parser.parse_args()
parent_id = '01a1e48b-3be6-7923-b426-bf2ed35135f6'
base = Path('/root/Work/work261116/工作区/2026_1116_05')
dest = base / args.round_name / '运行日志'
matches = []
for path in Path('/root/.codex/sessions').rglob('rollout-*.jsonl'):
    try:
        row = json.loads(path.open().readline())
        meta = row['payload']
        spawn = meta.get('source', {}).get('subagent', {}).get('thread_spawn', {})
        if spawn.get('parent_thread_id') == parent_id and spawn.get('agent_path') == args.agent_path:
            matches.append((path, meta))
    except (ValueError, KeyError, AttributeError):
        continue
assert len(matches) == 1, [(str(p),m.get('id')) for p,m in matches]
path, meta = matches[0]
dest.mkdir(parents=True, exist_ok=True)
raw = dest/'学生完整原始日志.jsonl'
shutil.copyfile(path, raw)
rows = [json.loads(line) for line in raw.read_text().splitlines() if line.strip()]
contexts = [r for r in rows if r.get('type') == 'turn_context']
responses = [r for r in rows if r.get('type') == 'response_item']
calls = [r for r in responses if r.get('payload',{}).get('type') in ('function_call','custom_tool_call')]
audit = {
    'source': str(path), 'copied_to': str(raw), 'session_id': meta.get('id'),
    'parent_id': parent_id, 'agent_path': args.agent_path,
    'sha256': hashlib.sha256(raw.read_bytes()).hexdigest(),
    'first_timestamp': rows[0].get('timestamp'), 'last_timestamp': rows[-1].get('timestamp'),
    'line_count': len(rows), 'turn_contexts': contexts,
    'response_item_count': len(responses), 'outer_call_count': len(calls),
    'audit_status': '原样完整留存，访问与代理行为有效性由角色2逐条审核；未将工具次数当决策轮数。',
}
(dest/'日志索引.json').write_text(json.dumps(audit, ensure_ascii=False, indent=2))
print(json.dumps({k:v for k,v in audit.items() if k != 'turn_contexts'}, ensure_ascii=False, indent=2))
