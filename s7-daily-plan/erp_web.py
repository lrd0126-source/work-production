"""Download ERP exports through Edge page elements (not screen coordinates).

v1.0.55
- 'ERP 요소 등록': 자동화용 Edge에서 메뉴/버튼을 한 번씩 클릭하면 그 요소의
  id·name·글자·문서 경로를 ERP요소.json에 저장합니다. 화면 좌표가 아니므로
  모니터 해상도, 배율, 창 크기, 다른 PC와 관계없이 동작합니다.
- ERP요소.json이 없으면 이전 버전처럼 글자(PRODUCTION, 저장 등)로 찾습니다.
- 실패하면 진단 폴더에 화면 캡처와 ERP 화면 구조(HTML)를 저장합니다.
"""
import json
import os
import re
import time
from datetime import datetime
from pathlib import Path
from urllib.parse import urlparse

ROOT = Path(__file__).resolve().parent
ELEMENTS_FILE = ROOT / 'ERP요소.json'
DIAGNOSTIC_ROOT = ROOT / '진단'
ERP_URL = 'https://www.slele.co.kr/'
SAVE = re.compile(r'^\s*(?:엑셀\s*)?저장\s*$')

# 등록 순서. optional 단계는 브라우저 안내창의 '건너뛰기'로 넘길 수 있습니다.
LEARN_STEPS = [
    ('production', '상단 PRODUCTION 메뉴', False),
    ('planning_section', '왼쪽 "계획정보" 제목 (이미 펼쳐져 있으면 건너뛰기)', True),
    ('plan_menu', '왼쪽 "라인별생산계획정보" 메뉴', False),
    ('plan_line', 'LINE 선택칸', False),
    ('plan_save', '원본계획서 화면의 저장 버튼', False),
    ('stock_menu', '왼쪽 "라인별생산계획(NEW)" 메뉴', False),
    ('stock_s2', '재고 화면의 S2 체크박스', False),
    ('stock_s7', '재고 화면의 S7 체크박스', False),
    ('stock_save', '재고 화면의 저장 버튼', False),
]
STEP_LABELS = {key: label for key, label, _ in LEARN_STEPS}
NAV_STEPS = ('production', 'planning_section')


# ---------------------------------------------------------------- 공통

def _transient(exc):
    text = str(exc).lower()
    return 'detached' in text or 'execution context was destroyed' in text or 'navigat' in text


def visible_unique(frames, locate):
    matches = []
    for frame in frames:
        try:
            matches.extend(item for item in locate(frame).all() if item.is_visible())
        except Exception as exc:
            if not _transient(exc):
                raise
    return matches[0] if len(matches) == 1 else None


def find_control(page, locate, description, timeout=12):
    deadline = time.monotonic() + timeout
    while True:
        found = visible_unique(page.frames, locate)
        if found is not None:
            return found
        if time.monotonic() >= deadline:
            raise ValueError(f'ERP에서 {description} 요소를 하나로 찾지 못했습니다.')
        page.wait_for_timeout(200)


def menu(name):
    return lambda frame: frame.get_by_text(name, exact=True)


def check_line(frame, name):
    checkbox = frame.get_by_role('checkbox', name=name, exact=True)
    if checkbox.count():
        return checkbox
    row = frame.get_by_role('row').filter(has=frame.get_by_role('cell', name=name, exact=True))
    return row.get_by_role('checkbox')


def save_control(frame):
    return frame.get_by_role('button', name=SAVE).or_(frame.get_by_role('link', name=SAVE)).or_(
        frame.locator('input[type=image][alt="저장"], input[type=image][title="저장"]'))


def has_server_error(page):
    for frame in page.frames:
        try:
            if frame.get_by_text(re.compile(r'응용 프로그램에 서버 오류|Server Error in .+ Application')).first.is_visible():
                return True
        except Exception as exc:
            if not _transient(exc):
                raise
    return False


# ---------------------------------------------------------------- 등록한 요소 찾기

def load_elements():
    try:
        data = json.loads(ELEMENTS_FILE.read_text(encoding='utf-8'))
    except (OSError, ValueError):
        return {}
    steps = data.get('steps') if isinstance(data, dict) else None
    return steps if isinstance(steps, dict) else {}


def save_elements(steps):
    payload = {'version': 1, 'saved_at': datetime.now().isoformat(timespec='seconds'),
               'note': '다른 PC에서도 이 파일을 프로그램 폴더에 함께 두면 다시 등록할 필요가 없습니다.',
               'steps': steps}
    temp = ELEMENTS_FILE.with_suffix('.tmp')
    temp.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding='utf-8')
    os.replace(temp, ELEMENTS_FILE)


def _quote(value):
    return '"' + str(value).replace('\\', '\\\\').replace('"', '\\"') + '"'


GENERATED_ID = re.compile(r'(^ext-|^gen|^ui-id-|^jqg|\d{4,})', re.I)


def selector_candidates(desc):
    """Ordered (kind, selector) list built from a recorded element description."""
    tag = (desc.get('tag') or '*').lower()
    out = []
    element_id = desc.get('id') or ''
    if element_id and not GENERATED_ID.search(element_id):
        out.append(('id', f'{tag}[id={_quote(element_id)}]'))
    name = desc.get('name') or ''
    if name:
        selector = f'{tag}[name={_quote(name)}]'
        if desc.get('type') in ('checkbox', 'radio') and desc.get('value'):
            selector += f'[value={_quote(desc["value"])}]'
        out.append(('name', selector))
    for attribute in ('alt', 'title'):
        if desc.get(attribute):
            out.append((attribute, f'{tag}[{attribute}={_quote(desc[attribute])}]'))
    if tag == 'input' and desc.get('type') in ('button', 'submit', 'image', 'reset') and desc.get('value'):
        out.append(('value', f'input[value={_quote(desc["value"])}]'))
    if desc.get('onclick'):
        out.append(('onclick', f'{tag}[onclick={_quote(desc["onclick"])}]'))
    text = desc.get('text') or ''
    if text and len(text) <= 40:
        out.append(('text', text))
    if element_id and GENERATED_ID.search(element_id):
        out.append(('id', f'{tag}[id={_quote(element_id)}]'))
    if desc.get('css'):
        out.append(('css', desc['css']))
    if desc.get('xpath'):
        out.append(('xpath', 'xpath=' + desc['xpath']))
    return out


VERIFY_JS = """(el, want) => {
  const clean = s => (s || '').replace(/\\s+/g, ' ').trim();
  if (want.text) {
    const text = clean(el.innerText || el.textContent || el.value || el.getAttribute('alt') || el.getAttribute('title'));
    if (text !== want.text) return false;
  }
  if (want.row_token) {
    const row = el.closest('tr, li, [role=row]');
    const text = clean(row ? row.innerText : (el.parentElement && el.parentElement.innerText));
    if (!new RegExp('(^|[^A-Za-z0-9])' + want.row_token + '([^A-Za-z0-9]|$)').test(text)) return false;
  }
  return true;
}"""


def _ordered_frames(page, desc):
    frames = list(page.frames)
    wanted_name = desc.get('frame_name') or ''
    wanted_path = desc.get('frame_path') or ''

    def score(frame):
        try:
            path = urlparse(frame.url).path
        except Exception:
            path = ''
        return (0 if wanted_path and path.casefold() == wanted_path.casefold() else 1,
                0 if wanted_name and frame.name == wanted_name else 1)
    return sorted(frames, key=score)


def _row_token(step):
    return {'stock_s2': 'S2', 'stock_s7': 'S7'}.get(step, '')


def find_learned(page, step, desc, timeout=12):
    want = {'text': desc.get('text') if desc.get('text') and len(desc.get('text')) <= 40 else '',
            'row_token': _row_token(step) if _row_token(step) in (desc.get('row_text') or '') else ''}
    deadline = time.monotonic() + timeout
    while True:
        frames = _ordered_frames(page, desc)
        for kind, selector in selector_candidates(desc):
            for frame in frames:
                try:
                    if kind == 'text':
                        tag = (desc.get('tag') or '*').lower()
                        locator = frame.locator(tag).filter(
                            has_text=re.compile(r'^\s*' + re.escape(selector) + r'\s*$'))
                    else:
                        locator = frame.locator(selector)
                    items = [item for item in locator.all() if item.is_visible()]
                    if kind != 'text' and (want['text'] or want['row_token']):
                        items = [item for item in items if item.evaluate(VERIFY_JS, want)]
                except Exception as exc:
                    if _transient(exc):
                        continue
                    if 'selector' in str(exc).lower() or 'syntax' in str(exc).lower():
                        continue
                    raise
                if len(items) == 1:
                    return items[0]
        if time.monotonic() >= deadline:
            raise ValueError(f'ERP에서 등록한 "{STEP_LABELS.get(step, step)}" 요소를 찾지 못했습니다.\n'
                             'ERP 화면이 바뀌었으면 자료 받기 설정 > ERP 요소 등록을 다시 해 주세요.')
        page.wait_for_timeout(250)


class Locator:
    """Learned element first, text-based guess second."""

    HEURISTIC = {
        'production': (menu('PRODUCTION'), 'PRODUCTION'),
        'planning_section': (menu('계획정보'), '계획정보'),
        'plan_menu': (menu('라인별생산계획정보'), '라인별생산계획정보'),
        'stock_menu': (menu('라인별생산계획(NEW)'), '라인별생산계획(NEW)'),
        'plan_line': (lambda frame: frame.locator('select#line'), 'LINE 선택칸'),
        'plan_save': (save_control, '원본계획서 저장'),
        'stock_save': (save_control, '재고 저장'),
        'stock_s2': (lambda frame: check_line(frame, 'S2'), '재고 S2 체크박스'),
        'stock_s7': (lambda frame: check_line(frame, 'S7'), '재고 S7 체크박스'),
    }

    def __init__(self, learned):
        self.learned = learned

    def find(self, page, step, timeout=12):
        desc = self.learned.get(step)
        locate, label = self.HEURISTIC[step]
        if desc:
            try:
                return find_learned(page, step, desc, timeout=timeout)
            except ValueError as learned_error:
                found = visible_unique(page.frames, locate)
                if found is not None:
                    return found
                raise learned_error
        return find_control(page, locate, label, timeout=timeout)

    def try_find(self, page, step, timeout=1.5):
        try:
            return self.find(page, step, timeout=timeout)
        except ValueError:
            return None


# ---------------------------------------------------------------- 진단 자료

def write_diagnostics(context, stage, error):
    folder = DIAGNOSTIC_ROOT / f'ERP_{datetime.now():%Y%m%d_%H%M%S}'
    try:
        folder.mkdir(parents=True, exist_ok=True)
        notes = [f'단계: {stage}', f'오류: {error}', '']
        for page_index, page in enumerate(context.pages if context else []):
            if page.is_closed():
                continue
            try:
                page.screenshot(path=str(folder / f'탭{page_index+1}_화면.png'), full_page=True, timeout=8000)
            except Exception as exc:
                notes.append(f'탭{page_index+1} 화면 캡처 실패: {exc}')
            for frame_index, frame in enumerate(page.frames):
                notes.append(f'탭{page_index+1} 프레임{frame_index}: name={frame.name!r} url={frame.url}')
                try:
                    html = frame.content()
                except Exception as exc:
                    html = f'<!-- 읽기 실패: {exc} -->'
                (folder / f'탭{page_index+1}_프레임{frame_index}.html').write_text(html, encoding='utf-8')
        (folder / '요약.txt').write_text('\n'.join(notes), encoding='utf-8')
        return folder
    except Exception:
        return None


# ---------------------------------------------------------------- Edge 시작/접속

def _profile():
    return Path(os.environ.get('LOCALAPPDATA') or Path.home()) / 'S7_Automation' / 'ERP_Edge'


def _launch(driver):
    try:
        return driver.chromium.launch_persistent_context(
            str(_profile()), channel='msedge', headless=False, accept_downloads=True, no_viewport=True)
    except Exception as exc:
        text = str(exc)
        if 'msedge' in text.lower() or "executable doesn't exist" in text.lower():
            raise ValueError('Microsoft Edge를 찾지 못했습니다. 이 PC에 Edge가 설치되어 있는지 확인하세요.') from exc
        if 'user data directory is already in use' in text.lower() or 'processsingleton' in text.lower():
            raise ValueError('자동화용 Edge가 이미 열려 있습니다. 이전에 열린 자동화용 Edge 창을 모두 닫고 다시 누르세요.') from exc
        raise


def _open_erp(context, progress):
    from playwright.sync_api import TimeoutError as PlaywrightTimeout
    if not context.pages:
        context.new_page()
    page = context.new_page()
    try:
        response = page.goto(ERP_URL, wait_until='domcontentloaded', timeout=15000)
    except PlaywrightTimeout:
        response = None
    except Exception as exc:
        if not page.is_closed() and 'net::ERR_' not in str(exc):
            raise
        response = None
    server_error = bool(response and response.status >= 500)
    if server_error or (response is None and not page.is_closed()):
        progress('ERP 접속 오류 · 열린 Edge에서 평소 쓰는 ERP 로그인 주소로 접속하세요.')
    return server_error


def wait_for_erp(context, progress, locator, server_error=False, timeout=180):
    deadline = time.monotonic() + timeout
    while time.monotonic() < deadline:
        pages = [tab for tab in context.pages if not tab.is_closed()]
        if not pages:
            raise ValueError('ERP 연결 대기 중 Edge 탭이 닫혔습니다. 자료 받기를 다시 누른 뒤 자동으로 열린 Edge 창에서 ERP에 접속하세요.')
        for tab in reversed(pages):
            try:
                production = locator.find(tab, 'production', timeout=0.5)
            except ValueError:
                try:
                    if not server_error and has_server_error(tab):
                        server_error = True
                        progress('ERP 서버 오류 · 열린 Edge에서 평소 ERP 로그인 주소나 즐겨찾기로 접속하세요.')
                except Exception:
                    if not tab.is_closed():
                        raise
                continue
            except Exception:
                if tab.is_closed():
                    continue
                raise
            return tab, production
        pages[-1].wait_for_timeout(300)
    if server_error:
        raise ValueError('ERP 접속 화면에 서버 오류가 표시됐습니다. 자동으로 열린 Edge에서 평소 쓰는 ERP 로그인 주소로 접속하세요.')
    raise ValueError('ERP 로그인 후 PRODUCTION 메뉴를 3분 안에 찾지 못했습니다. 자동으로 열린 Edge에서 ERP 메인 화면까지 접속하세요.')


# ---------------------------------------------------------------- 다운로드

class DownloadCatcher:
    """Collect downloads from every tab, including popups opened by the save button."""

    def __init__(self, context):
        self.items = []
        self.context = context
        for page in context.pages:
            self._watch(page)
        context.on('page', self._watch)

    def _watch(self, page):
        page.on('download', self.items.append)

    def wait(self, page, start, timeout=45):
        deadline = time.monotonic() + timeout
        while time.monotonic() < deadline:
            if len(self.items) > start:
                return self.items[start]
            page.wait_for_timeout(250)
        raise ValueError('저장 버튼을 눌렀지만 다운로드가 시작되지 않았습니다.')


def _click(element):
    element.scroll_into_view_if_needed(timeout=5000)
    element.click(timeout=5000)


def open_menu(page, locator, step):
    found = locator.try_find(page, step)
    if found is not None:
        _click(found)
        return
    _click(locator.find(page, 'production'))
    page.wait_for_timeout(500)
    found = locator.try_find(page, step, timeout=2)
    if found is None:
        section = locator.try_find(page, 'planning_section', timeout=3)
        if section is not None:
            _click(section)
            page.wait_for_timeout(400)
        found = locator.find(page, step)
    _click(found)


def ensure_checked(element):
    kind = element.evaluate("el => el.tagName.toLowerCase() + ':' + (el.type || '')")
    if kind == 'input:checkbox':
        element.check(timeout=5000)
        return
    state = element.evaluate(
        "el => el.getAttribute('aria-checked') || (el.querySelector('input[type=checkbox]') || {}).checked")
    if str(state).lower() not in ('true', 'checked'):
        _click(element)


def choose_line(page, element, line):
    tag = element.evaluate('el => el.tagName.toLowerCase()')
    if tag == 'select':
        element.select_option(label=line, timeout=5000)
        return
    _click(element)
    option = find_control(page, lambda frame: frame.get_by_text(line, exact=True), f'LINE 목록의 {line}', timeout=6)
    _click(option)


def download_erp_web(today, line, target, progress, filename_matches):
    from playwright.sync_api import TimeoutError as PlaywrightTimeout, sync_playwright

    locator = Locator(load_elements())
    if not locator.learned:
        progress('ERP 요소가 등록되지 않아 글자로 찾습니다. 실패하면 자료 받기 설정 > ERP 요소 등록을 해 주세요.')
    stage = 'Edge 시작'
    with sync_playwright() as driver:
        context = None
        try:
            context = _launch(driver)
            stage = 'ERP 접속'
            progress('ERP · 열린 Edge 창에서 ERP에 로그인하세요.')
            server_error = _open_erp(context, progress)
            stage = 'ERP 로그인 및 메뉴 대기'
            page, production = wait_for_erp(context, progress, locator, server_error)
            catcher = DownloadCatcher(context)
            _click(production)
            page.wait_for_timeout(500)
            paths = {}
            for stock, key, step_menu, name in [(False, 'current', 'plan_menu', '라인별생산계획정보'),
                                                (True, 'inventory', 'stock_menu', '라인별생산계획(NEW)')]:
                stage = name
                progress(f'ERP · {name} 다운로드')
                open_menu(page, locator, step_menu)
                page.wait_for_timeout(800)
                if stock:
                    for step in ('stock_s2', 'stock_s7'):
                        stage = STEP_LABELS[step]
                        ensure_checked(locator.find(page, step))
                else:
                    stage = 'LINE 선택'
                    choose_line(page, locator.find(page, 'plan_line'), line)
                    page.wait_for_timeout(500)
                stage = f'{name} 저장'
                button = locator.find(page, 'stock_save' if stock else 'plan_save')
                start = len(catcher.items)
                _click(button)
                download = catcher.wait(page, start)
                filename = Path(download.suggested_filename).name
                if not filename_matches(filename, today, line, stock):
                    raise ValueError(f'{stage}에서 받은 파일명 {filename}의 날짜 또는 LINE이 예상과 다릅니다.')
                path = target / filename
                download.save_as(str(path))
                paths[key] = str(path)
            return paths
        except Exception as exc:
            closed = 'target page, context or browser has been closed' in str(exc).lower()
            if isinstance(exc, PlaywrightTimeout):
                message = f'ERP {stage} 단계에서 시간이 초과됐습니다.'
            elif closed:
                message = f'ERP {stage} 중 Edge 연결이 끊겼습니다. 자동화용 Edge 창을 열어둔 채 다시 진행하세요.'
            else:
                message = str(exc) or type(exc).__name__
            folder = None if closed or stage == 'Edge 시작' else write_diagnostics(context, stage, exc)
            if folder:
                message += (f'\n\n진단 자료를 저장했습니다: {folder}\n'
                            '이 폴더를 압축해서 보내주시면 정확한 원인을 바로 확인할 수 있습니다.')
            raise ValueError(message) from exc
        finally:
            if context is not None:
                try:
                    context.close()
                except Exception as exc:
                    if 'closed' not in str(exc).lower():
                        raise


# ---------------------------------------------------------------- 요소 등록 (학습)

LEARN_JS = r"""
(() => {
  if (window.__s7Learn) return;
  window.__s7Learn = true;
  const clean = s => (s || '').replace(/\s+/g, ' ').trim();
  const PICK = 'a,button,select,input,textarea,label,[onclick],[role=button],[role=menuitem],[role=treeitem],[role=tab],[role=checkbox],[role=option],[role=combobox]';
  function cssPath(el) {
    const parts = [];
    while (el && el.nodeType === 1 && el !== document.documentElement) {
      let sel = el.tagName.toLowerCase();
      if (el.id && /^[A-Za-z][\w:-]*$/.test(el.id) && document.querySelectorAll('[id="' + el.id + '"]').length === 1) {
        parts.unshift(sel + '[id="' + el.id + '"]');
        return parts.join(' > ');
      }
      const parent = el.parentElement;
      if (parent) {
        const same = Array.from(parent.children).filter(c => c.tagName === el.tagName);
        if (same.length > 1) sel += ':nth-of-type(' + (same.indexOf(el) + 1) + ')';
      }
      parts.unshift(sel);
      el = parent;
    }
    return parts.join(' > ');
  }
  function xpath(el) {
    const parts = [];
    while (el && el.nodeType === 1) {
      let i = 1, s = el.previousElementSibling;
      while (s) { if (s.tagName === el.tagName) i++; s = s.previousElementSibling; }
      parts.unshift(el.tagName.toLowerCase() + '[' + i + ']');
      el = el.parentElement;
    }
    return '/' + parts.join('/');
  }
  function target(raw) {
    let el = raw.closest ? (raw.closest(PICK) || raw) : raw;
    if (el.tagName === 'LABEL' && el.control) el = el.control;
    if (!/^(INPUT|SELECT|BUTTON|A)$/.test(el.tagName)) {
      const box = el.querySelectorAll ? el.querySelectorAll('input[type=checkbox]') : [];
      if (box.length === 1) el = box[0];
    }
    return el;
  }
  function describe(el) {
    let path = '';
    try { path = location.pathname; } catch (e) {}
    const row = el.closest('tr, li, [role=row]');
    const box = el.tagName === 'INPUT' && /^(checkbox|radio)$/i.test(el.type);
    return {
      tag: el.tagName.toLowerCase(), id: el.id || '', name: el.getAttribute('name') || '',
      type: (el.getAttribute('type') || '').toLowerCase(), value: el.tagName === 'INPUT' ? (el.value || '') : '',
      alt: el.getAttribute('alt') || '', title: el.getAttribute('title') || '',
      onclick: (el.getAttribute('onclick') || '').slice(0, 200),
      text: box ? '' : clean(el.innerText || el.textContent || (el.tagName === 'INPUT' ? el.value : '') || el.getAttribute('alt') || el.getAttribute('title')).slice(0, 80),
      row_text: row ? clean(row.innerText).slice(0, 120) : '',
      css: cssPath(el), xpath: xpath(el), frame_name: window.name || '', frame_path: path,
    };
  }
  document.addEventListener('mousedown', ev => {
    if (ev.button !== 0) return;
    if (ev.target.closest && ev.target.closest('#__s7banner')) return;
    try { window.s7Report({kind: 'click', desc: describe(target(ev.target))}); } catch (e) {}
  }, true);
  if (window !== window.top) return;
  function banner() {
    let box = document.getElementById('__s7banner');
    if (!box) {
      box = document.createElement('div');
      box.id = '__s7banner';
      box.style.cssText = 'position:fixed;z-index:2147483647;top:8px;right:8px;max-width:420px;padding:12px 14px;' +
        'background:#167F9E;color:#fff;font:bold 14px "맑은 고딕",sans-serif;border-radius:8px;box-shadow:0 4px 16px rgba(0,0,0,.35);line-height:1.45';
      const msg = document.createElement('div'); msg.id = '__s7msg'; box.appendChild(msg);
      const row = document.createElement('div'); row.style.marginTop = '8px'; box.appendChild(row);
      [['start', '등록 시작'], ['skip', '건너뛰기'], ['cancel', '등록 취소']].forEach(([kind, label]) => {
        const b = document.createElement('button'); b.textContent = label; b.dataset.kind = kind;
        b.style.cssText = 'margin-right:6px;padding:4px 10px;border:0;border-radius:4px;cursor:pointer;font:bold 13px "맑은 고딕"';
        b.addEventListener('click', ev => { ev.preventDefault(); ev.stopPropagation(); try { window.s7Report({kind}); } catch (e) {} }, true);
        row.appendChild(b);
      });
      (document.body || document.documentElement).appendChild(box);
    }
    return box;
  }
  window.__s7Show = state => {
    const box = banner();
    box.querySelector('#__s7msg').textContent = state.message;
    box.querySelectorAll('button').forEach(b => { b.style.display = (state.buttons || []).includes(b.dataset.kind) ? 'inline-block' : 'none'; });
  };
})();
"""


def _same_element(a, b):
    if not a or not b:
        return False
    if a.get('frame_path') != b.get('frame_path'):
        return False
    if a.get('id') and a.get('id') == b.get('id') and not GENERATED_ID.search(a['id']):
        return True
    return a.get('css') == b.get('css') and a.get('text') == b.get('text')


class LearnSession:
    def __init__(self):
        self.events = []
        self.index = -1  # -1: 로그인 대기
        self.awaiting_option = False
        self.steps = {}

    def current(self):
        return LEARN_STEPS[self.index] if 0 <= self.index < len(LEARN_STEPS) else None

    def state(self):
        if self.index < 0:
            return {'message': 'S7 ERP 요소 등록 · ERP에 로그인해서 메인 화면까지 들어간 뒤 [등록 시작]을 누르세요.',
                    'buttons': ['start', 'cancel']}
        if self.index >= len(LEARN_STEPS):
            return {'message': '등록 완료! 잠시 후 이 창은 자동으로 닫힙니다.', 'buttons': []}
        if self.awaiting_option:
            return {'message': '목록에서 S7(또는 S2)을 고르세요.', 'buttons': ['cancel']}
        key, label, optional = self.current()
        number = f'{self.index+1}/{len(LEARN_STEPS)}'
        hint = ''
        if key.startswith('stock_s'):
            hint = ' (체크가 풀리면 한 번 더 눌러 체크된 상태로 두세요)'
        elif key.endswith('_save'):
            hint = ' (파일이 하나 받아져도 괜찮습니다)'
        elif key == 'stock_menu':
            hint = ' (메뉴가 안 보이면 PRODUCTION·계획정보를 먼저 눌러도 됩니다)'
        return {'message': f'[{number}] {label} 을(를) 클릭하세요{hint}',
                'buttons': ['skip', 'cancel'] if optional else ['cancel']}

    def handle(self, event):
        kind = event.get('kind')
        if kind == 'cancel':
            raise ValueError('ERP 요소 등록을 취소했습니다. 기존 등록 내용은 바뀌지 않았습니다.')
        if kind == 'start' and self.index < 0:
            self.index = 0
            return
        if self.index < 0 or self.index >= len(LEARN_STEPS):
            return
        key, _, optional = self.current()
        if kind == 'skip' and optional:
            self.index += 1
            return
        if kind != 'click':
            return
        desc = event.get('desc') or {}
        if self.awaiting_option:
            self.awaiting_option = False
            self.index += 1
            return
        # 이미 등록한 요소를 다시 누른 것(메뉴 다시 열기, 체크 다시 하기)은 무시합니다.
        for other, saved in self.steps.items():
            if _same_element(saved, desc) and not (key.endswith('_save') and other.endswith('_save')):
                return
        self.steps[key] = desc
        if key == 'plan_line' and desc.get('tag') != 'select':
            self.awaiting_option = True
            return
        self.index += 1

    def done(self):
        return self.index >= len(LEARN_STEPS)


def learn_erp_elements(progress, timeout=900):
    """Open the automation Edge and record each control the user clicks."""
    from playwright.sync_api import sync_playwright

    session = LearnSession()
    with sync_playwright() as driver:
        context = _launch(driver)
        try:
            context.expose_binding('s7Report', lambda source, event: session.events.append(event))
            context.add_init_script(LEARN_JS)
            _open_erp(context, progress)
            for page in context.pages:
                try:
                    page.evaluate(LEARN_JS)
                except Exception:
                    pass
            progress('ERP 요소 등록 · 열린 Edge 오른쪽 위 파란 안내창을 따라 클릭하세요.')
            deadline = time.monotonic() + timeout
            last_message = None
            while not session.done():
                if time.monotonic() > deadline:
                    raise ValueError('ERP 요소 등록 시간(15분)이 지났습니다. 다시 시도하세요.')
                pages = [page for page in context.pages if not page.is_closed()]
                if not pages:
                    raise ValueError('등록 중 Edge 창이 닫혔습니다. 다시 시도하세요.')
                while session.events:
                    session.handle(session.events.pop(0))
                state = session.state()
                if state['message'] != last_message:
                    progress('ERP 요소 등록 · ' + state['message'])
                    last_message = state['message']
                for page in pages:
                    try:
                        page.evaluate('s => window.__s7Show && window.__s7Show(s)', state)
                    except Exception:
                        pass
                pages[-1].wait_for_timeout(250)
            save_elements(session.steps)
            for page in context.pages:
                try:
                    page.evaluate('s => window.__s7Show && window.__s7Show(s)', session.state())
                except Exception:
                    pass
            context.pages[-1].wait_for_timeout(1500)
            return session.steps
        finally:
            try:
                context.close()
            except Exception:
                pass
