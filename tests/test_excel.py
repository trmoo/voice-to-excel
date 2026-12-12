# © 2026 티쳐무 · 모든 권리 보유
# 녹음 → 엑셀 받아쓰기 — 엑셀·글 파일 점검 (녹음·모델 없이 돈다)
#   .venv\Scripts\python.exe tests\test_excel.py
import datetime as dt
import sys
import tempfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
import openpyxl  # noqa: E402

import engine  # noqa: E402
import excel  # noqa: E402

passed = 0


def check(cond, what):
    global passed
    if not cond:
        raise SystemExit(f'✗ {what}')
    passed += 1


# ① 파일 이름에서 녹음 시각 읽기
with tempfile.TemporaryDirectory() as d:
    d = Path(d)
    cases = {
        '음성 261103_181044.m4a': dt.datetime(2026, 11, 3, 18, 10, 44),
        '통화 녹음 홍길동_20261025_143000.m4a': dt.datetime(2026, 10, 25, 14, 30),
        '회의20261202140000.wav': dt.datetime(2026, 12, 2, 14, 0),
    }
    for name, want in cases.items():
        (d / name).write_bytes(b'x')
        got, src = engine.recorded_time(d / name)
        check(got == want and src == '파일 이름', f'녹음 시각 {name} → {got}')
    (d / '그냥 녹음 991399_999999.m4a').write_bytes(b'x')     # 날짜가 아닌 숫자
    check(engine.recorded_time(d / '그냥 녹음 991399_999999.m4a')[1] == '파일 수정 시각',
          '날짜가 아닌 숫자는 파일 수정 시각으로')

# ② 엑셀 칸 한도를 넘는 긴 글은 옆 칸으로 잘라 넣는다
long = ' '.join(['가나다라마바사아자차'] * 7000)        # 약 7.7만 자
parts = excel.split_long(long)
check(len(parts) == 3, f'7.7만 자는 세 칸 (지금 {len(parts)})')
check(all(len(p) <= excel.CELL_LIMIT for p in parts), '칸마다 한도 안')
check(' '.join(parts) == long, '잘라도 글이 빠지거나 겹치지 않음')
nospace = '가' * 70000
check(''.join(excel.split_long(nospace)) == nospace, '띄어쓰기 없는 글도 그대로 이어짐')

# ③ 시트 이름 — 31자 한도, 금지 문자, 겹침
used = {'목록'}
a = excel.sheet_title(1, '아주 긴 녹음 파일 이름 [회의] 2026/12/01 이것저것 많이.m4a', used)
b = excel.sheet_title(1, '아주 긴 녹음 파일 이름 [회의] 2026/12/01 이것저것 많이.m4a', used)
check(len(a) <= 31 and not any(c in a for c in '[]:*?/\\'), f'시트 이름 규칙: {a}')
check(a != b and len(b) <= 31, f'겹치는 시트 이름은 다르게: {a} / {b}')

# ④ 글 파일을 쓰고 다시 읽고, 엑셀까지 — 긴 녹음 · 못 읽은 녹음 · 아직 안 한 녹음이 섞인 폴더
with tempfile.TemporaryDirectory() as d:
    d = Path(d)
    (d / '하위').mkdir()
    long_f = d / '하위' / '긴 연수 261103_181044.m4a'
    short_f = d / '짧은 상담.m4a'
    bad_f = d / '깨진.m4a'
    todo_f = d / '아직.m4a'
    for f in (long_f, short_f, bad_f, todo_f):
        f.write_bytes(b'x')
    lines = [(i * 3, f'{i}번째 문장입니다 가나다라마바사아자차카타파하') for i in range(4000)]
    engine.write_txt(d / engine.OUT_DIRNAME / engine.txt_name(d, long_f), long_f, d,
                     lines, 12000, 900, 'large-v3-turbo', '수업·연수')
    engine.write_txt(d / engine.OUT_DIRNAME / engine.txt_name(d, short_f), short_f, d,
                     [(0, '안녕하세요.'), (65, '\x07제어 문자가 섞인 문장')], 70, 50, 'small', '상담')
    back = engine.read_txt(d / engine.OUT_DIRNAME / engine.txt_name(d, long_f))
    check(back['lines'] == lines, '글 파일을 다시 읽으면 줄이 그대로')
    check(back['meta']['녹음 길이'] == '03:20:00', '머리말의 녹음 길이')

    rels = ['깨진.m4a', '아직.m4a', '짧은 상담.m4a', '하위/긴 연수 261103_181044.m4a']
    out, done, split = excel.build(d, rels, d / '결과.xlsx', {'깨진.m4a': 'InvalidDataError: 읽을 수 없음'})
    check(done == 2 and split == 1, f'받아쓴 2개, 나눠 쓴 1개 (지금 {done}, {split})')
    wb = openpyxl.load_workbook(out)
    ws = wb['목록']
    head = [c.value for c in ws[1]]
    whole = ' '.join(t for _, t in lines)
    n_parts = len(excel.split_long(whole))
    check(len(whole) > 100000 and n_parts == 4, f'12만 자 남짓은 네 칸 (지금 {n_parts})')
    check(head[-1] == f'받아쓴 글 (이어서 {n_parts})', f'「이어서」 칸이 생김: {head}')
    rows = {r[1]: r for r in ws.iter_rows(min_row=2, values_only=True)}
    check(rows['깨진.m4a'][6] == '⚠ 못 읽음' and 'InvalidDataError' in rows['깨진.m4a'][8],
          '못 읽은 녹음은 까닭과 함께')
    check(rows['아직.m4a'][6] == '받아쓰지 않음', '아직 안 한 녹음도 목록에')
    long_row = rows['긴 연수 261103_181044.m4a']
    check(long_row[2] == '하위' and long_row[3] == '2026-11-03 18:10', '하위 폴더·녹음 시각')
    cells = long_row[8:8 + n_parts]
    check(' '.join(cells) == whole, '칸들을 이으면 전문 그대로')
    check(long_row[5] == sum(len(c) for c in cells), '글자 수')
    check('\x07' not in rows['짧은 상담.m4a'][8], '제어 문자는 걷어 냄')
    # 링크가 같은 엑셀 안의 시트를 가리키는지
    for r in range(2, ws.max_row + 1):
        h = ws.cell(row=r, column=8).hyperlink
        if h:
            sheet = h.location.split('!')[0].strip("'")
            check(sheet in wb.sheetnames and not h.target, f'링크 → {sheet}')
            check(wb[sheet]['A3'].hyperlink.location == "'목록'!A1", '시트에서 목록으로 돌아가는 링크')
    detail = wb[[n for n in wb.sheetnames if '긴 연수' in n][0]]
    check(detail.max_row == 6 + len(lines) and detail['A7'].value == '00:00:00', '시트마다 시각과 문장 한 줄씩')

    # ⑤ 같은 이름의 엑셀이 열려 있어 덮어쓰지 못하면 새 이름으로
    real_save = openpyxl.Workbook.save
    calls = []

    def locked_once(self, path):
        calls.append(Path(path).name)
        if len(calls) == 1:
            raise PermissionError('열려 있음')
        return real_save(self, path)

    openpyxl.Workbook.save = locked_once
    try:
        out2, _, _ = excel.build(d, rels, d / '결과.xlsx')
    finally:
        openpyxl.Workbook.save = real_save
    check(out2.name == '결과_2.xlsx', f'잠긴 엑셀은 _2 로 저장: {out2.name}')

print(f'✓ {passed}가지 모두 통과')
