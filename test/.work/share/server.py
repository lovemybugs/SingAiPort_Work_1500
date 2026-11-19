import http.server,time,threading,secrets,json,shutil
from pathlib import Path
from urllib.parse import quote
base=Path('/root/Work/test/.work/share')
original=Path('/root/Work/test/2026_1109_01_南沙污水治理题包.zip')
copy=base/'package.zip';shutil.copyfile(original,copy)
route='/'+secrets.token_urlsafe(24)+'/question.zip'
state={'route':route,'expires':time.time()+600}
(base/'state.json').write_text(json.dumps(state))
class Handler(http.server.BaseHTTPRequestHandler):
 def do_GET(self):
  state=json.loads((base/'state.json').read_text())
  if time.time()>=state['expires']:self.send_error(410);return
  if self.path!=route:self.send_error(404);return
  self.send_response(200)
  self.send_header('Content-Type','application/zip')
  self.send_header('Content-Disposition',"attachment; filename=question-2026_1109_01.zip; filename*=UTF-8''"+quote(original.name))
  self.send_header('Cache-Control','no-store, no-cache, max-age=0')
  self.send_header('Content-Length',str(copy.stat().st_size));self.end_headers()
  with copy.open('rb') as f:shutil.copyfileobj(f,self.wfile)
 def log_message(self,*args):pass
srv=http.server.HTTPServer(('127.0.0.1',8765),Handler)
def expire():
 while time.time()<json.loads((base/'state.json').read_text())['expires']:time.sleep(.25)
 copy.unlink(missing_ok=True);srv.shutdown();srv.server_close()
threading.Thread(target=expire,daemon=True).start()
print('ready',flush=True);srv.serve_forever()
