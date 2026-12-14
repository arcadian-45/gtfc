"""카톡 공유용 대시보드 PNG 만들기 (Claude 작업용 스크립트)

사용법:
  python3 render_card.py <시트값 폴더> <출력.png> [--dark]

<시트값 폴더>에는 구글 시트 각 탭을 get_values 로 읽은 결과(2차원 배열 JSON)를
경기.json / 기록.json / 회원.json / 설정.json (회칙.json·회비.json 선택) 으로 저장해 둔다.
웹앱 Code.gs 의 loadData_() 와 같은 규칙으로 데이터를 만들고, Index.html 을 ?view=card 화면으로 그린다.
필요: playwright(python), google-chrome, Pretendard 글꼴(~/.fonts, 없으면 npm 에서 받음).
"""
import json, os, re, subprocess, sys, datetime, pathlib

HERE = pathlib.Path(__file__).resolve().parent
INDEX = HERE.parent / 'Index.html'


def ensure_font():
    out = subprocess.run(['fc-list'], capture_output=True, text=True).stdout
    if 'Pretendard' in out:
        return
    tmp = pathlib.Path('/tmp/pretendard-dl'); tmp.mkdir(exist_ok=True)
    subprocess.run(['npm', 'pack', 'pretendard@1.3.9'], cwd=tmp, check=True, capture_output=True)
    subprocess.run(['tar', 'xzf', 'pretendard-1.3.9.tgz'], cwd=tmp, check=True)
    fonts = pathlib.Path.home() / '.fonts'; fonts.mkdir(exist_ok=True)
    (fonts / 'PretendardVariable.ttf').write_bytes((tmp / 'package/dist/public/variable/PretendardVariable.ttf').read_bytes())
    subprocess.run(['fc-cache', '-f'], check=True)


def table(folder, name):
    p = folder / f'{name}.json'
    if not p.exists():
        return []
    v = json.loads(p.read_text(encoding='utf-8'))
    if isinstance(v, dict):
        v = v.get('values', [])
    if len(v) < 2:
        return []
    head = [str(h).strip() for h in v[0]]
    rows = []
    for r in v[1:]:
        if not any(str(c).strip() for c in r):
            continue
        rows.append({h: (str(r[i]).strip() if i < len(r) else '') for i, h in enumerate(head)})
    return rows


def norm_date(s):
    m = re.search(r'(\d{4})\D+(\d{1,2})\D+(\d{1,2})', str(s or ''))
    return f'{m[1]}-{int(m[2]):02d}-{int(m[3]):02d}' if m else ''


def num(s):
    try:
        return float(s)
    except (TypeError, ValueError):
        return 0


def build(folder):
    cfg = {r['항목']: r.get('값', '') for r in table(folder, '설정') if r.get('항목')}
    members = [{'no': r.get('등번호', ''), 'name': r['이름'], 'pos': r.get('포지션', ''), 'role': r.get('역할', ''),
                'status': r.get('상태') or '활동'} for r in table(folder, '회원') if r.get('이름')]
    matches = [{'date': norm_date(r.get('날짜')), 'time': r.get('시간', ''), 'place': r.get('장소', ''), 'opp': r.get('상대', ''),
                'gf': r.get('득점', ''), 'ga': r.get('실점', ''), 'detail': r.get('세부스코어', ''), 'note': r.get('비고', '')}
               for r in table(folder, '경기')]
    records = [{'date': norm_date(r.get('날짜')), 'name': r.get('이름', ''),
                'att': 1 if r.get('출석', '') == '' else num(r.get('출석')),
                'goal': num(r.get('골')), 'assist': num(r.get('어시')), 'note': r.get('비고', '')}
               for r in table(folder, '기록')]
    rules = [{'sec': r.get('구분', ''), 'text': r.get('내용', '')} for r in table(folder, '회칙') if r.get('내용')]
    dues = [{'year': r.get('연도', ''), 'name': r.get('이름', ''), 'type': r.get('구분', ''), 'paid': r.get('납부', '')}
            for r in table(folder, '회비') if r.get('이름')]
    now = datetime.datetime.now(datetime.timezone.utc) + datetime.timedelta(hours=9)
    return {'config': cfg, 'members': members,
            'matches': [m for m in matches if m['date']],
            'records': [r for r in records if r['date'] and r['name']],
            'rules': rules, 'dues': dues, 'updated': now.strftime('%Y-%m-%d %H:%M')}


def main():
    folder, out = pathlib.Path(sys.argv[1]), sys.argv[2]
    dark = '--dark' in sys.argv
    ensure_font()
    payload = json.dumps(build(folder), ensure_ascii=False).replace('<', '\\u003c')
    html = INDEX.read_text(encoding='utf-8').replace('<?!= payload ?>', payload).replace('<?= view ?>', 'card')
    if dark:
        html = html.replace('@media (prefers-color-scheme: dark)', '@media all')
    tmp = pathlib.Path('/tmp/gtfc_card.html'); tmp.write_text(html, encoding='utf-8')
    from playwright.sync_api import sync_playwright
    with sync_playwright() as p:
        b = p.chromium.launch(executable_path='/usr/bin/google-chrome', args=['--no-sandbox'])
        pg = b.new_page(viewport={'width': 420, 'height': 900}, device_scale_factor=3)
        errs = []
        pg.on('pageerror', lambda e: errs.append(str(e)))
        pg.route('**/cdn.jsdelivr.net/**', lambda r: r.abort())
        pg.goto(tmp.as_uri()); pg.wait_for_timeout(400)
        pg.locator('main').screenshot(path=out)
        b.close()
    if errs:
        print('페이지 오류:', errs); sys.exit(1)
    print('저장:', out)


if __name__ == '__main__':
    main()
