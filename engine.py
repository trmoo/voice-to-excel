# © 2026 티쳐무 · 모든 권리 보유
# 녹음 → 엑셀 받아쓰기 — 받아쓰기 엔진
#
# faster-whisper 로 이 PC 안에서 녹음을 글로 바꾼다. 음성 파일은 PC 밖으로 나가지 않는다.
# 받아쓴 결과는 녹음 하나당 .txt 하나로 남기고, 엑셀은 그 .txt 들을 모아 만든다(excel.py).
# 그래서 중간에 멈춰도 다 끝난 파일은 남고, 다시 돌리면 이어서 받아쓴다.
import datetime as dt
import os
import re
from pathlib import Path

ROOT = Path(__file__).resolve().parent
MODELS = ROOT / 'models'

# 받아쓸 수 있는 녹음 종류(휴대폰 녹음기·통화 녹음·동영상 소리까지)
AUDIO = {'.m4a', '.mp3', '.wav', '.aac', '.ogg', '.opus', '.flac', '.wma',
         '.amr', '.3gp', '.mp4', '.webm'}

# 모델 두 가지 — 화면의 「정확 / 빠름」 고르기
MODEL_INFO = {
    'large-v3-turbo': {'label': '정확 (large-v3-turbo · 1.6GB)', 'speed': 1.0},
    'small': {'label': '빠름 (small · 0.5GB, 느린 PC용)', 'speed': 0.35},
}

# 낱말 힌트 — 녹음에 자주 나올 말을 미리 알려 주면 그 낱말을 더 잘 알아듣는다(첫 30초에만 쓰인다).
# 상담 녹음에 상담 힌트를 쓰면 좋지만, 연수 녹음에 쓰면 오히려 엉뚱한 낱말로 끌려간다.
PROMPTS = {
    '상담': ('고등학교 담임 선생님의 학생 상담과 학부모 상담 녹음입니다. '
             '교우관계, 학교폭력 예방, 생기부, 내신 등급, 수능 최저, 모의고사, '
             '수행평가, 학생부종합전형, 교과전형, 위클래스.'),
    '수업·연수': ('학교 수업과 교사 연수 녹음입니다. 선생님, 학생, 학습지, 활동지, '
                  '수행평가, 성취기준, 발표, 모둠 활동, 실습, 웹앱, 인공지능.'),
    '회의': ('학교 회의 녹음입니다. 협의회, 안건, 공문, 결재, 예산, 일정, '
             '업무 분장, 학년부, 교무부, 학부모회.'),
    '없음': '',
}

# 조용한 구간에서 위스퍼가 지어내는 것으로 잘 알려진 문장 — 실제 녹음에 나올 리 없어 버린다.
HALLUCINATIONS = ('시청해 주셔서 감사합니다', '시청해주셔서 감사합니다',
                  '구독과 좋아요', 'MBC 뉴스', '자막 제공',
                  '한글자막 by', '다음 영상에서 만나요')

OUT_DIRNAME = '받아쓰기_글'   # 녹음 폴더 안에 .txt 를 모아 두는 곳


def hms(sec):
    s = int(sec or 0)
    return f'{s // 3600:02d}:{s % 3600 // 60:02d}:{s % 60:02d}'


def parse_hms(text):
    h, m, s = (int(x) for x in text.split(':'))
    return h * 3600 + m * 60 + s


# 파일 이름에 녹음 시각이 들어 있으면 그것이 가장 믿을 만하다
# (파일 수정 시각은 복사한 때로 바뀌기 쉽다).
#   음성 261103_181044.m4a   → 2026-11-03 18:10:44  (삼성 녹음기)
#   통화 녹음 ..._20261025_143000 → 2026-10-25 14:30:00
_NAME_TIME = [
    (re.compile(r'(?<!\d)(20\d{2})(\d{2})(\d{2})[_\- ]?(\d{2})(\d{2})(\d{2})(?!\d)'), 4),
    (re.compile(r'(?<!\d)(\d{2})(\d{2})(\d{2})[_\- ](\d{2})(\d{2})(\d{2})(?!\d)'), 2),
]


def recorded_time(path):
    """(시각, 어디서 알았나) — 파일 이름에서 못 찾으면 파일 수정 시각을 쓴다."""
    for pat, ylen in _NAME_TIME:
        m = pat.search(path.stem)
        if m:
            y, mo, d, h, mi, s = (int(x) for x in m.groups())
            if ylen == 2:
                y += 2000
            try:
                return dt.datetime(y, mo, d, h, mi, s), '파일 이름'
            except ValueError:
                pass   # 숫자가 날짜가 아니면(예: 13월) 다음 방법으로
    return dt.datetime.fromtimestamp(path.stat().st_mtime), '파일 수정 시각'


def audio_duration(path):
    """녹음 길이(초). 받아쓰기 전에 목록을 보여 주려고 머리 부분만 읽는다."""
    try:
        import av
        with av.open(str(path)) as c:
            if c.duration:
                return c.duration / 1_000_000
            st = c.streams.audio[0]
            if st.duration and st.time_base:
                return float(st.duration * st.time_base)
    except Exception:
        pass
    return None


def txt_name(folder, path):
    """하위 폴더에 같은 이름이 있어도 결과가 덮이지 않게, 폴더 경로를 이름에 넣는다."""
    rel = path.relative_to(folder).with_suffix('')
    return '__'.join(rel.parts) + '.txt'


def scan(folder, recursive=True):
    folder = Path(folder)
    if not folder.is_dir():
        raise ValueError('폴더를 찾지 못했습니다.')
    it = folder.rglob('*') if recursive else folder.glob('*')
    files = sorted((f for f in it if f.is_file() and f.suffix.lower() in AUDIO),
                   key=lambda f: str(f.relative_to(folder)).lower())
    outdir = folder / OUT_DIRNAME
    rows = []
    for f in files:
        when, source = recorded_time(f)
        rel = f.relative_to(folder)
        rows.append({
            'rel': str(rel).replace('\\', '/'),
            'name': f.name,
            'sub': str(rel.parent).replace('\\', '/') if rel.parent != Path('.') else '',
            'size': f.stat().st_size,
            'duration': audio_duration(f),
            'recorded': when.strftime('%Y-%m-%d %H:%M'),
            'recorded_from': source,
            'done': (outdir / txt_name(folder, f)).exists(),
        })
    return rows


def model_path(name):
    return MODELS / name


def model_ready(name):
    return (model_path(name) / 'model.bin').exists()


def ensure_model(name, log):
    """모델이 없으면 처음 한 번만 인터넷에서 받는다(그 뒤로는 인터넷 없이 돈다)."""
    if model_ready(name):
        return
    log(f'모델({name})을 처음 한 번 내려받는 중입니다 — 인터넷이 필요하고 몇 분 걸립니다…')
    from faster_whisper.utils import download_model
    download_model(name, output_dir=str(model_path(name)))
    log('모델을 받았습니다. 다음부터는 인터넷 없이 돕니다.')


def load_model(name):
    from faster_whisper import WhisperModel   # 불러오는 데 몇 초 걸려 필요할 때만
    return WhisperModel(str(model_path(name)), device='cpu', compute_type='int8',
                        cpu_threads=os.cpu_count() or 4)


def transcribe_one(model, path, prompt, on_segment, should_stop):
    """한 파일을 받아쓴다. 다 끝나면 (줄 목록, 녹음 길이), 멈추면 None.
    줄은 (시작 초, 문장) 꼴."""
    segments, info = model.transcribe(
        str(path), language='ko', beam_size=5, vad_filter=True,
        initial_prompt=prompt or None, condition_on_previous_text=False)
    lines = []
    for s in segments:          # 받아쓰기는 여기서 한 토막씩 실제로 돈다
        if should_stop():
            return None
        text = s.text.strip()
        if not text or any(h in text for h in HALLUCINATIONS):
            continue
        lines.append((s.start, text))
        on_segment(s.end, info.duration, text)
    return lines, info.duration


def write_txt(out, path, folder, lines, duration, took, model_name, prompt_kind):
    when, source = recorded_time(path)
    head = [
        f'원본 파일: {path.relative_to(folder).as_posix()}',
        f'녹음 길이: {hms(duration)}',
        f'녹음 시각: {when:%Y-%m-%d %H:%M}  ({source}에서 읽음)',
        f'받아쓴 때: {dt.datetime.now():%Y-%m-%d %H:%M}',
        f'모델: {model_name}',
        f'낱말 힌트: {prompt_kind}',
        f'걸린 시간: {hms(took)}',
        '※ 기계가 받아쓴 글이라 틀린 낱말이 있을 수 있고, 누가 말했는지는 가르지 않았습니다.',
        '',
    ]
    body = [f'[{hms(t)}] {text}' for t, text in lines]
    out.parent.mkdir(parents=True, exist_ok=True)
    out.write_text('\n'.join(head + body) + '\n', encoding='utf-8')


def read_txt(path):
    """write_txt 로 쓴 파일을 다시 읽는다 → {'meta': {...}, 'lines': [(초, 문장)]}"""
    meta, lines, in_head = {}, [], True
    for raw in Path(path).read_text(encoding='utf-8').splitlines():
        if in_head:
            if raw.strip() == '':
                in_head = False
            elif ': ' in raw and not raw.startswith('※'):
                k, v = raw.split(': ', 1)
                meta[k.strip()] = v.strip()
            continue
        m = re.match(r'\[(\d+:\d{2}:\d{2})\]\s?(.*)', raw)
        if m:
            lines.append((parse_hms(m.group(1)), m.group(2)))
    return {'meta': meta, 'lines': lines}
