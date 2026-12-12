# © 2026 티쳐무 · 모든 권리 보유
# 녹음 → 엑셀 받아쓰기 — 내 PC 안에서만 도는 작은 서버
#
# 실행.bat 이 이 파일을 켠다. 서버는 127.0.0.1(이 컴퓨터 자신)에만 열려 있어
# 같은 와이파이의 다른 컴퓨터도 들어올 수 없고, 녹음은 PC 밖으로 나가지 않는다.
# 화면(static/)은 브라우저가 열고, 받아쓰기는 이 서버가 뒤에서 한 파일씩 한다.
import datetime as dt
import json
import os
import subprocess
import sys
import threading
import time
import traceback
import webbrowser
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path

import engine
import excel

STATIC = engine.ROOT / 'static'
TYPES = {'.html': 'text/html; charset=utf-8', '.js': 'text/javascript; charset=utf-8',
         '.css': 'text/css; charset=utf-8', '.svg': 'image/svg+xml'}


class Job:
    """받아쓰기 작업 하나. 화면은 1초마다 snapshot() 을 읽어 간다."""

    def __init__(self):
        self.lock = threading.Lock()
        self.thread = None
        self.stop_flag = False
        self.models = {}          # 한 번 불러온 모델은 다시 쓰기(불러오는 데 몇 초 걸린다)
        self.reset()

    def reset(self):
        self.phase = 'idle'       # idle · model · working · excel · done · stopped · error
        self.message = ''
        self.folder = None
        self.files = []           # [{rel, duration, state, pos, took, chars, error}]
        self.current = -1
        self.recent = []          # 지금 받아쓰는 파일의 최근 문장들
        self.started = None
        self.xlsx = None
        self.audio_done = 0.0     # 이번 작업에서 받아쓴 녹음 길이 합
        self.took_done = 0.0      # 그 받아쓰기에 걸린 시간 합
        self.speed = 1.0

    @property
    def running(self):
        return self.thread is not None and self.thread.is_alive()

    def snapshot(self):
        with self.lock:
            return {
                'running': self.running, 'phase': self.phase, 'message': self.message,
                'folder': str(self.folder) if self.folder else '',
                'files': [dict(f) for f in self.files], 'current': self.current,
                'recent': list(self.recent), 'xlsx': str(self.xlsx) if self.xlsx else '',
                'elapsed': time.time() - self.started if self.started else 0,
                'eta': self.eta(),
            }

    def eta(self):
        """남은 시간 어림 — 이번 작업에서 실제로 걸린 비율로 남은 녹음 길이를 곱한다."""
        if self.phase != 'working':
            return None
        ratio = self.took_done / self.audio_done if self.audio_done > 30 else self.speed
        known = [f['duration'] for f in self.files if f['duration']]
        avg = sum(known) / len(known) if known else 600
        left = 0.0
        for f in self.files:
            if f['state'] == 'waiting':
                left += f['duration'] or avg
            elif f['state'] == 'working':
                left += max(0.0, (f['duration'] or avg) - f['pos'])
        return left * ratio

    def start(self, folder, rels, model_name, prompt_kind, prompt, out_path, skip_done):
        if self.running:
            raise ValueError('이미 받아쓰는 중입니다.')
        folder = Path(folder)
        durations = {}
        for r in engine.scan(folder, recursive=True):
            durations[r['rel']] = r['duration']
        with self.lock:
            self.reset()
            self.folder = folder
            self.files = [{'rel': r, 'duration': durations.get(r), 'state': 'waiting',
                           'pos': 0.0, 'took': 0.0, 'chars': 0, 'error': ''} for r in rels]
            self.started = time.time()
            self.speed = engine.MODEL_INFO[model_name]['speed']
            self.stop_flag = False
        args = (folder, model_name, prompt_kind, prompt, Path(out_path), skip_done)
        self.thread = threading.Thread(target=self.run, args=args, daemon=True)
        self.thread.start()

    def set(self, **kw):
        with self.lock:
            for k, v in kw.items():
                setattr(self, k, v)

    def run(self, folder, model_name, prompt_kind, prompt, out_path, skip_done):
        try:
            self.set(phase='model', message='모델을 불러오는 중…')
            engine.ensure_model(model_name, lambda m: self.set(message=m))
            if model_name not in self.models:
                self.models[model_name] = engine.load_model(model_name)
            model = self.models[model_name]
            self.set(phase='working', message='')

            outdir = folder / engine.OUT_DIRNAME
            for i, f in enumerate(self.files):
                if self.stop_flag:
                    break
                path = folder / f['rel']
                out = outdir / engine.txt_name(folder, path)
                if skip_done and out.exists():
                    data = engine.read_txt(out)
                    with self.lock:
                        f['state'] = 'skipped'
                        f['chars'] = sum(len(t) for _, t in data['lines'])
                    continue
                with self.lock:
                    self.current, self.recent = i, []
                    f['state'] = 'working'
                t0 = time.time()

                def on_segment(end, duration, text, f=f):
                    with self.lock:
                        f['pos'] = end
                        f['duration'] = f['duration'] or duration
                        self.recent = (self.recent + [text])[-6:]

                try:
                    result = engine.transcribe_one(model, path, prompt, on_segment,
                                                   lambda: self.stop_flag)
                except Exception as e:      # 깨진 파일 하나 때문에 전체가 멈추지 않게
                    why = f'{type(e).__name__}: {e}'
                    if 'InvalidData' in type(e).__name__ or 'Invalid data' in str(e):
                        why = '파일이 깨졌거나 소리를 읽을 수 없는 형식입니다'
                    with self.lock:
                        f['state'], f['error'] = 'error', why
                    continue
                if result is None:          # 멈추기를 눌렀다 — 하던 파일은 다음에 처음부터
                    with self.lock:
                        f['state'], f['pos'] = 'waiting', 0.0
                    break
                lines, duration = result
                took = time.time() - t0
                engine.write_txt(out, path, folder, lines, duration, took, model_name, prompt_kind)
                with self.lock:
                    f.update(state='done', took=took, duration=duration, pos=duration,
                             chars=sum(len(t) for _, t in lines))
                    self.audio_done += duration
                    self.took_done += took

            stopped = self.stop_flag
            self.set(phase='excel', message='엑셀을 만드는 중…', current=-1)
            errors = {f['rel']: f['error'] for f in self.files if f['state'] == 'error'}
            saved, done, split = excel.build(folder, [f['rel'] for f in self.files], out_path, errors)
            note = f'엑셀에 받아쓴 글이 있는 녹음 {done}개를 담았습니다.'
            if split:
                note += f' 글이 길어 칸 한도를 넘은 {split}개는 옆 칸으로 이어 썼습니다.'
            if saved != out_path:
                note += ' (같은 이름의 엑셀이 열려 있어 새 이름으로 저장했습니다.)'
            if stopped:
                note = ('멈췄습니다. ' + note + ' 받아쓰던 파일은 버렸고, 다시 시작하면'
                        ' (「이미 받아쓴 녹음은 건너뛰기」를 켠 채로) 남은 파일부터 이어서 합니다.')
            self.set(phase='stopped' if stopped else 'done', message=note, xlsx=saved)
        except Exception as e:
            traceback.print_exc()
            self.set(phase='error', message=f'문제가 생겨 멈췄습니다 — {type(e).__name__}: {e}')


JOB = Job()


def pick_folder(initial):
    """윈도우 폴더 고르기 창을 띄운다. tkinter 는 서버 스레드에서 띄우면 불안정해 따로 실행한다."""
    code = ('import sys, tkinter as tk\n'
            'from tkinter import filedialog\n'
            'r = tk.Tk(); r.withdraw(); r.attributes("-topmost", True)\n'
            'p = filedialog.askdirectory(title="녹음 파일이 든 폴더를 고르세요", initialdir=sys.argv[1] or None, parent=r)\n'
            'sys.stdout.write(p or "")\n')
    env = dict(os.environ, PYTHONIOENCODING='utf-8')
    out = subprocess.run([sys.executable, '-c', code, initial or ''], capture_output=True,
                         env=env, timeout=600)
    return out.stdout.decode('utf-8').strip().replace('/', '\\')


def default_xlsx(folder):
    return str(Path(folder) / f'받아쓰기_{dt.date.today():%Y-%m-%d}.xlsx')


class Handler(BaseHTTPRequestHandler):
    def log_message(self, fmt, *args):   # 1초마다 오는 상태 묻기로 창이 어지럽지 않게
        pass

    def send_json(self, data, code=200):
        body = json.dumps(data, ensure_ascii=False).encode('utf-8')
        self.send_response(code)
        self.send_header('Content-Type', 'application/json; charset=utf-8')
        self.send_header('Cache-Control', 'no-store')
        self.send_header('Content-Length', str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def host_ok(self):
        # 다른 웹사이트가 이 서버를 몰래 부르지 못하게, 주소창이 이 컴퓨터일 때만 받는다
        host = (self.headers.get('Host') or '').split(':')[0]
        return host in ('127.0.0.1', 'localhost')

    def do_GET(self):
        if not self.host_ok():
            return self.send_error(403)
        path = self.path.split('?')[0]
        if path == '/api/status':
            return self.send_json(JOB.snapshot())
        if path == '/api/info':
            return self.send_json({
                'models': [{'name': k, 'label': v['label'], 'ready': engine.model_ready(k)}
                           for k, v in engine.MODEL_INFO.items()],
                'prompts': engine.PROMPTS, 'outdir': engine.OUT_DIRNAME,
            })
        name = 'index.html' if path == '/' else path.lstrip('/')
        f = (STATIC / name).resolve()
        if STATIC.resolve() not in f.parents or not f.is_file():
            return self.send_error(404)
        body = f.read_bytes()
        self.send_response(200)
        self.send_header('Content-Type', TYPES.get(f.suffix, 'application/octet-stream'))
        self.send_header('Cache-Control', 'no-store')
        self.send_header('Content-Length', str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def do_POST(self):
        # 사용자 정의 머리글을 요구하면, 다른 사이트에서 보낸 요청은 브라우저가 먼저 막는다
        if not self.host_ok() or self.headers.get('X-App') != 'voice-to-excel':
            return self.send_error(403)
        n = int(self.headers.get('Content-Length') or 0)
        try:
            data = json.loads(self.rfile.read(n) or b'{}')
        except ValueError:
            return self.send_json({'error': '요청을 읽지 못했습니다.'}, 400)
        try:
            return self.route(self.path, data)
        except ValueError as e:
            return self.send_json({'error': str(e)}, 400)
        except Exception as e:
            traceback.print_exc()
            return self.send_json({'error': f'{type(e).__name__}: {e}'}, 500)

    def route(self, path, data):
        if path == '/api/pick':
            return self.send_json({'folder': pick_folder(data.get('initial', ''))})
        if path == '/api/scan':
            folder = (data.get('folder') or '').strip().strip('"')
            rows = engine.scan(folder, bool(data.get('recursive', True)))
            return self.send_json({'folder': str(Path(folder)), 'files': rows,
                                   'xlsx': default_xlsx(folder)})
        if path == '/api/start':
            folder = (data.get('folder') or '').strip().strip('"')
            rels = data.get('files') or []
            if not rels:
                raise ValueError('받아쓸 파일을 하나 이상 고르세요.')
            model = data.get('model') or 'large-v3-turbo'
            if model not in engine.MODEL_INFO:
                raise ValueError('모르는 모델입니다.')
            out = (data.get('xlsx') or '').strip().strip('"') or default_xlsx(folder)
            if not out.lower().endswith('.xlsx'):
                out += '.xlsx'
            JOB.start(folder, rels, model, data.get('promptKind') or '직접 쓰기',
                      (data.get('prompt') or '').strip(), out, bool(data.get('skipDone', True)))
            return self.send_json({'ok': True})
        if path == '/api/stop':
            JOB.stop_flag = True
            return self.send_json({'ok': True})
        if path == '/api/open':
            # 이번 작업이 만든 엑셀과 그 폴더만 연다(아무 경로나 열게 하지 않는다)
            target = JOB.xlsx if data.get('what') == 'xlsx' else (JOB.xlsx.parent if JOB.xlsx else None)
            if not target or not Path(target).exists():
                raise ValueError('아직 만든 엑셀이 없습니다.')
            os.startfile(str(target))
            return self.send_json({'ok': True})
        if path == '/api/quit':
            if JOB.running:
                raise ValueError('받아쓰는 중에는 끌 수 없습니다. 먼저 멈추기를 누르세요.')
            self.send_json({'ok': True})
            threading.Thread(target=SERVER.shutdown, daemon=True).start()
            return
        self.send_error(404)


SERVER = None


def main():
    global SERVER
    sys.stdout.reconfigure(encoding='utf-8')
    port = int(os.environ.get('VTE_PORT', '8765'))
    for p in range(port, port + 20):          # 자리가 차 있으면 다음 번호로
        try:
            SERVER = ThreadingHTTPServer(('127.0.0.1', p), Handler)
            break
        except OSError:
            continue
    else:
        print('빈 포트를 찾지 못했습니다.')
        return
    url = f'http://127.0.0.1:{SERVER.server_port}/'
    print('녹음 → 엑셀 받아쓰기를 켰습니다.')
    print(f'브라우저에서 {url} 이 열립니다. (안 열리면 이 주소를 직접 여세요)')
    print('끝낼 때는 화면의 [끝내기] 를 누르거나 이 창을 닫으세요.')
    if not os.environ.get('VTE_NO_BROWSER'):
        threading.Timer(0.6, lambda: webbrowser.open(url)).start()
    try:
        SERVER.serve_forever()
    except KeyboardInterrupt:
        pass
    print('끝냈습니다.')


if __name__ == '__main__':
    main()
