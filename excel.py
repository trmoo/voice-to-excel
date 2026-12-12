# © 2026 티쳐무 · 모든 권리 보유
# 녹음 → 엑셀 받아쓰기 — 엑셀 만들기
#
# 받아쓴 .txt 들을 모아 엑셀 하나로 만든다.
#   「목록」 시트  : 녹음 하나 = 한 줄 (파일 이름 · 녹음 시각 · 길이 · 글자 수 · 받아쓴 전문)
#   파일마다 시트 : [00:01:23] 시각과 문장을 한 줄씩 — 어디쯤에서 나온 말인지 찾아 듣기 쉽게
from pathlib import Path

from openpyxl import Workbook
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.hyperlink import Hyperlink

import engine

CELL_LIMIT = 32767          # 엑셀 칸 하나에 들어가는 글자 수의 한도
CHUNK = 32000               # 넘치면 이만큼씩 잘라 옆 칸으로 이어 쓴다(낱말 중간은 피한다)

HEAD_FILL = PatternFill('solid', fgColor='1F4E79')
HEAD_FONT = Font(bold=True, color='FFFFFF', size=11)
WRAP = Alignment(wrap_text=True, vertical='top')
TOP = Alignment(vertical='top')


def clean(text):
    """엑셀이 받지 못하는 제어 문자를 걷어 낸다(받아쓴 글에 아주 가끔 섞인다)."""
    return ILLEGAL_CHARACTERS_RE.sub('', text or '')


def split_long(text, size=CHUNK):
    """긴 글을 엑셀 칸 한도 안으로 자른다. 가능하면 띄어쓰기에서 자른다."""
    parts = []
    while len(text) > size:
        cut = text.rfind(' ', 0, size)
        if cut < size // 2:          # 띄어쓰기가 한참 앞에만 있으면 그냥 자른다
            cut = size
        parts.append(text[:cut])
        text = text[cut:].lstrip()
    parts.append(text)
    return parts


def sheet_title(n, name, used):
    """시트 이름 규칙: 31자 이하, [ ] : * ? / \\ 금지, 겹치면 안 된다."""
    base = f'{n:02d}_' + ''.join('_' if c in '[]:*?/\\' else c for c in Path(name).stem)
    base = base[:31].strip("'") or f'{n:02d}'
    title, k = base, 2
    while title.lower() in used:
        tail = f'~{k}'
        title, k = base[:31 - len(tail)] + tail, k + 1
    used.add(title.lower())
    return title


def link(cell, sheet, text):
    """같은 엑셀 안의 다른 시트로 가는 링크(주소가 아니라 「location」 에 넣어야 엑셀이 따라간다)."""
    cell.value = text
    cell.hyperlink = Hyperlink(ref=cell.coordinate, location=f"'{sheet}'!A1", display=text)
    cell.font = Font(color='0563C1', underline='single')


def head_row(ws, row, titles):
    for c, t in enumerate(titles, 1):
        cell = ws.cell(row=row, column=c, value=t)
        cell.fill, cell.font = HEAD_FILL, HEAD_FONT
        cell.alignment = Alignment(vertical='center', wrap_text=True)


def build(folder, rels, out_path, errors=None):
    """folder 안의 녹음 rels(상대 경로 목록) 차례대로 엑셀을 만든다.
    errors: {상대 경로: 못 읽은 까닭} — 이번에 받아쓰다 실패한 녹음
    돌려주는 값: (실제로 저장한 경로, 받아쓴 파일 수, 칸이 넘쳐 이어 쓴 파일 수)"""
    errors = errors or {}
    folder = Path(folder)
    outdir = folder / engine.OUT_DIRNAME
    items = []
    for rel in rels:
        f = folder / rel
        txt = outdir / engine.txt_name(folder, f)
        data = engine.read_txt(txt) if txt.exists() else None
        items.append((f, rel, data))

    wb = Workbook()
    ws = wb.active
    ws.title = '목록'

    # 받아쓴 전문을 미리 만들어 두고, 가장 긴 것에 맞춰 「이어서」 칸 수를 정한다
    texts = []
    for _, _, data in items:
        full = clean(' '.join(t for _, t in data['lines'])) if data else ''
        texts.append(split_long(full))
    extra = max((len(p) for p in texts), default=1) - 1

    titles = ['번호', '파일 이름', '하위 폴더', '녹음 시각', '길이', '글자 수',
              '상태', '자세히 보기', '받아쓴 글'] + [f'받아쓴 글 (이어서 {i + 2})' for i in range(extra)]
    head_row(ws, 1, titles)
    ws.freeze_panes = 'C2'
    widths = [6, 30, 14, 17, 10, 9, 14, 13, 100] + [100] * extra
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w

    used, done, split_count = {'목록'}, 0, 0
    for n, ((f, rel, data), parts) in enumerate(zip(items, texts), 1):
        r = n + 1
        sub = str(Path(rel).parent).replace('\\', '/')
        when, _ = engine.recorded_time(f) if f.exists() else (None, '')
        row = [n, f.name, '' if sub == '.' else sub,
               when.strftime('%Y-%m-%d %H:%M') if when else '']
        if data:
            done += 1
            meta = data['meta']
            chars = sum(len(p) for p in parts)
            state = '받아씀' if len(parts) == 1 else f'받아씀 · {len(parts)}칸에 나눔'
            if len(parts) > 1:
                split_count += 1
            row += [meta.get('녹음 길이', ''), chars, state]
        elif rel in errors:
            row += ['', 0, '⚠ 못 읽음']
        else:
            row += ['', 0, '받아쓰지 않음']
        for c, v in enumerate(row, 1):
            ws.cell(row=r, column=c, value=v).alignment = TOP

        if not data:
            if rel in errors:     # 까닭은 「받아쓴 글」 칸에 적어 둔다
                c = ws.cell(row=r, column=9, value=clean(f'녹음 파일을 읽지 못했습니다 — {errors[rel]}'))
                c.alignment, c.font = WRAP, Font(color='B3261E')
            continue
        # 받아쓴 전문(넘치면 옆 칸으로)
        for i, p in enumerate(parts):
            ws.cell(row=r, column=9 + i, value=p).alignment = WRAP
        # 칸 높이 — 한글은 칸 너비 100 에 한 줄 50자 남짓 들어간다. 엑셀 한도 409.
        ws.row_dimensions[r].height = min(409, max(30, 15 * (len(parts[0]) // 50 + 1)))

        # 파일마다 시트 하나
        title = sheet_title(n, f.name, used)
        link(ws.cell(row=r, column=8), title, '→ 시트로')
        ws.cell(row=r, column=8).alignment = TOP

        sh = wb.create_sheet(title)
        sh['A1'] = clean(f.name)
        sh['A1'].font = Font(bold=True, size=14)
        meta = data['meta']
        sh['A2'] = (f"녹음 시각 {meta.get('녹음 시각', '')} · 길이 {meta.get('녹음 길이', '')} · "
                    f"모델 {meta.get('모델', '')} · 낱말 힌트 {meta.get('낱말 힌트', '')}")
        link(sh['A3'], '목록', '← 목록으로')
        sh['A4'] = '※ 기계가 받아쓴 글이라 틀린 낱말이 있을 수 있고, 누가 말했는지는 가르지 않았습니다.'
        sh['A4'].font = Font(italic=True, color='7F7F7F')
        head_row(sh, 6, ['시각', '받아쓴 문장'])
        sh.freeze_panes = 'A7'
        sh.column_dimensions['A'].width = 11
        sh.column_dimensions['B'].width = 110
        for i, (t, text) in enumerate(data['lines'], 7):
            sh.cell(row=i, column=1, value=engine.hms(t)).alignment = TOP
            sh.cell(row=i, column=2, value=clean(text)[:CELL_LIMIT]).alignment = WRAP

    ws.auto_filter.ref = f'A1:{get_column_letter(len(titles))}{len(items) + 1}'
    return save(wb, Path(out_path)), done, split_count


def save(wb, path):
    """엑셀에서 같은 파일을 열어 둔 채면 덮어쓰지 못한다 — 그때는 _2, _3 을 붙여 새로 저장한다."""
    path.parent.mkdir(parents=True, exist_ok=True)
    cand, k = path, 2
    while True:
        try:
            wb.save(cand)
            return cand
        except PermissionError:
            cand = path.with_name(f'{path.stem}_{k}{path.suffix}')
            k += 1
            if k > 50:
                raise
