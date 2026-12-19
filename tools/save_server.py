# Маленький локальный HTTP-сервер: принимает POST {name, text} из браузера и сохраняет текст в файл.
# Использовался, чтобы сохранить задания ЛР и тексты лекций из СДО (курс ПВС) в папку материалы/.
# Запуск: python tools/save_server.py <папка>
import http.server,json,os,sys
OUT=sys.argv[1]
class H(http.server.BaseHTTPRequestHandler):
    def _c(self):
        self.send_header('Access-Control-Allow-Origin','*');self.send_header('Access-Control-Allow-Headers','*')
        self.send_header('Access-Control-Allow-Private-Network','true')
    def do_OPTIONS(self): self.send_response(204);self._c();self.end_headers()
    def do_POST(self):
        n=int(self.headers['Content-Length']);d=json.loads(self.rfile.read(n))
        open(os.path.join(OUT,d['name']),'w',encoding='utf-8').write(d['text'])
        self.send_response(200);self._c();self.end_headers();self.wfile.write(b'ok')
http.server.HTTPServer(('127.0.0.1',8765),H).serve_forever()
