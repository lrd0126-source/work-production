"""ERP 다운로드 · 평소 쓰는 Edge 창을 Windows UI 자동화로 조작합니다 (v1.0.61).

- 프로그램이 Edge를 따로 띄우지 않습니다. 사용자가 평소 Edge에서 ERP에 로그인해 두면
  그 창 안의 링크·버튼·체크박스·선택칸을 '이름과 종류'로 찾아 누릅니다.
- 화면 좌표를 쓰지 않으므로 해상도, 배율, 창 크기, PC가 달라도 동작합니다.
- 자동으로 못 찾는 항목만 자료 받기 설정에서 마우스를 올려 '요소'로 등록합니다.
  등록 결과(ERP요소.json)는 다른 PC에 그대로 복사해 쓸 수 있습니다.
- 실패하면 진단 폴더에 ERP 화면 구조와 캡처를 저장합니다.
- v1.0.60: ERP 창을 항상 최대화해서 씁니다(최소화된 창을 되살릴 때 작게 뜨던 문제 수정).
  창이 작아 메뉴·체크박스가 화면 밖(숨김)에 있어도 찾아서 누릅니다. 보이는 것이 있으면 그쪽을 먼저 씁니다.
  왼쪽 메뉴가 접혀 있으면 펼친 뒤 다시 찾습니다.
- v1.0.61: 실행 정지 버튼을 누르면 하던 클릭 하나를 마치고 멈춥니다(진단 폴더는 만들지 않습니다).
"""
import json
import os
import re
import time
from datetime import datetime
from pathlib import Path

from stop_flag import Stopped, nap

ROOT = Path(__file__).resolve().parent
ELEMENTS_FILE = ROOT / 'ERP요소.json'
DIAGNOSTIC_ROOT = ROOT / '진단'

NAMES = {
    'production': ['PRODUCTION'],
    'planning_section': ['계획정보'],
    'plan_menu': ['라인별생산계획정보'],
    'stock_menu': ['라인별생산계획(NEW)', '라인별생산계획 (NEW)', '라인별생산계획NEW'],
    'plan_save': ['저장', '엑셀저장', '엑셀 저장'],
    'stock_save': ['저장', '엑셀저장', '엑셀 저장'],
}
LINK_TYPES = ('Hyperlink', 'Button', 'MenuItem', 'TreeItem', 'ListItem', 'TabItem', 'SplitButton')
LINES = ('S1', 'S2', 'S3', 'S4', 'S5', 'S6', 'S7', 'STR')


def norm(text):
    return re.sub(r'\s+', '', text or '').casefold()


# ---------------------------------------------------------------- 순수 판단 함수 (테스트 가능)

def pick_named(items, names):
    """items: [(element, control_type, name)]. Link-like elements win over their inner Text."""
    wanted = {norm(name) for name in names}
    hits = [item for item in items if norm(item[2]) in wanted]
    strong = [item for item in hits if item[1] != 'Text']
    hits = strong or hits
    return hits


def row_has_token(names, token):
    token = norm(token)
    return any(norm(name) == token for name in names)


def combo_is_line(option_names, value=''):
    names = {norm(name) for name in option_names}
    if {'s2', 's7'} <= names:
        return True
    return norm(value) in {norm(line) for line in LINES}


def element_summary(desc):
    parts = [desc.get('control_type') or '?']
    if desc.get('name'):
        parts.append(f'"{desc["name"]}"')
    if desc.get('automation_id'):
        parts.append(f'id={desc["automation_id"]}')
    if not desc.get('name') and not desc.get('automation_id'):
        parts.append(f'이름 없는 그림 버튼 #{(desc.get("index") or 0)+1}' + (f' ({desc["doc"]})' if desc.get('doc') else ''))
    return ' '.join(parts)


# ---------------------------------------------------------------- 등록 파일

def load_elements():
    try:
        data = json.loads(ELEMENTS_FILE.read_text(encoding='utf-8'))
    except (OSError, ValueError):
        return {}
    if not isinstance(data, dict) or data.get('version') != 2 or not isinstance(data.get('steps'), dict):
        return {}
    return data['steps']


def save_elements(steps):
    payload = {'version': 2, 'saved_at': datetime.now().isoformat(timespec='seconds'),
               'note': '다른 PC에서도 이 파일을 프로그램 폴더에 두면 다시 등록할 필요가 없습니다.',
               'steps': steps}
    temp = ELEMENTS_FILE.with_suffix('.tmp')
    temp.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding='utf-8')
    os.replace(temp, ELEMENTS_FILE)


# ---------------------------------------------------------------- Windows UI 자동화

def _desktop():
    from pywinauto import Desktop
    return Desktop(backend='uia')


PLACEHOLDER = re.compile(r'누락된\s*이미지\s*설명|missing image description|이미지 설명이 없|unlabeled', re.I)
CONTAINERS = ('Group', 'DataItem', 'Table', 'Document', 'Pane', 'Custom', 'Image', 'Text', 'List', 'Window')


def clean_name(name):
    """Edge names unlabeled pictures with a placeholder sentence; treat it as no name."""
    name = name or ''
    return '' if PLACEHOLDER.search(name) else name


def _info(element):
    info = element.element_info
    return info.control_type or '', clean_name(info.name), getattr(info, 'automation_id', '') or ''


def _href(element):
    value = _safe(lambda: element.iface_value.CurrentValue, '') or ''
    if not value:
        value = (_safe(lambda: element.legacy_properties(), {}) or {}).get('Value', '') or ''
    return value


def _doc_name(element):
    node = _safe(lambda: element.parent(), None)
    for _ in range(40):
        if node is None:
            return ''
        if _info(node)[0] == 'Document':
            return _info(node)[1]
        node = _safe(lambda: node.parent(), None)
    return ''


def usable_learned(desc):
    """Old registrations that caught a whole row or a placeholder picture are ignored."""
    if not isinstance(desc, dict) or desc.get('control_type') in CONTAINERS:
        return False
    if PLACEHOLDER.search(desc.get('name') or ''):
        return False
    return bool(desc.get('name') or desc.get('automation_id') or desc.get('href') or desc.get('index') is not None)


def _visible(element):
    try:
        return element.is_visible()
    except Exception:
        return False


def prefer_visible(elements):
    """보이는 것이 있으면 보이는 것만, 하나도 없으면 화면 밖(숨김) 요소까지 돌려줍니다.
    창이 작아 메뉴가 스크롤 아래로 밀려나도 찾을 수 있게 합니다."""
    elements = list(elements)
    shown = [element for element in elements if _visible(element)]
    return shown or elements


def _safe(call, default=()):
    try:
        return call()
    except Exception:
        return default


def edge_windows(title_hint=''):
    windows = []
    for window in _safe(lambda: _desktop().windows(class_name='Chrome_WidgetWin_1', visible_only=False)):
        title = _safe(lambda: window.window_text(), '').replace('​', '')
        if not re.search(r'Microsoft\s*Edge', title):
            continue
        if title_hint and title_hint.casefold() not in title.casefold():
            continue
        windows.append(window)
    return windows


SW_MAXIMIZE = 3
SW_RESTORE = 9


def _show(window, command):
    handle = _safe(lambda: window.handle, None)
    if handle:
        try:
            import win32gui
            win32gui.ShowWindow(handle, command)
            return True
        except Exception:
            pass
    return False


def wake(window):
    """최소화된 창을 '최소화 전 크기'로 되살립니다. (pywinauto restore()는 최대화를 풀어 창이 작아집니다.)"""
    if _safe(lambda: window.is_minimized(), False):
        if not _show(window, SW_RESTORE):
            _safe(lambda: window.maximize(), None)
        nap(0.4)


def maximize(window):
    """ERP 창을 최대화합니다. 창이 작으면 ERP 왼쪽 메뉴가 잘리거나 접히기 때문입니다."""
    if _safe(lambda: window.is_maximized(), False):
        return
    if not _show(window, SW_MAXIMIZE):
        _safe(lambda: window.maximize(), None)
    nap(0.6)


def page_root(window):
    """Largest web document in the window = the active tab's page."""
    docs = prefer_visible(_safe(lambda: window.descendants(control_type='Document')))

    def area(doc):
        rect = _safe(lambda: doc.rectangle(), None)
        return rect.width() * rect.height() if rect is not None else 0
    return max(docs, key=area) if docs else window


def find_named(root, names):
    items = []
    for name in names:
        for element in _safe(lambda: root.descendants(title=name)):
            ct, element_name, _ = _info(element)
            items.append((element, ct, element_name))
    if not items:
        wanted = {norm(name) for name in names}
        for ct in LINK_TYPES + ('Text',):
            for element in _safe(lambda: root.descendants(control_type=ct)):
                name = _safe(lambda: element.window_text(), '')
                if norm(name) in wanted:
                    items.append((element, ct, name))
    shown = [item for item in items if _visible(item[0])]
    hits = pick_named(shown, names) or pick_named(items, names)
    unique = []
    for hit in hits:
        if not any(hit[0].element_info == other[0].element_info for other in unique):
            unique.append(hit)
    return [hit[0] for hit in unique]


def find_line_checkbox(root, token):
    tokens = (token,) if isinstance(token, str) else token
    boxes = list(_safe(lambda: root.descendants(control_type='CheckBox')))
    named = prefer_visible(box for box in boxes if norm(_safe(lambda: box.window_text(), '')) in {norm(label) for label in tokens})
    if len(named) == 1:
        return named
    hits = []
    for box in boxes:
        node = box
        for _ in range(4):
            node = _safe(lambda: node.parent(), None)
            if node is None:
                break
            inside = _safe(node.descendants)
            if sum(1 for item in inside if _info(item)[0] == 'CheckBox') > 1:
                break
            names = [_safe(lambda: item.window_text(), '') for item in inside]
            names.append(_safe(lambda: node.window_text(), ''))
            if any(row_has_token(names, label) for label in tokens):
                hits.append(box)
                break
    return prefer_visible(hits)


def find_line_combo(root):
    hits = []
    for combo in _safe(lambda: root.descendants(control_type='ComboBox')):
        options = [_safe(lambda: item.window_text(), '') for item in _safe(lambda: combo.descendants(control_type='ListItem'))]
        value = _safe(lambda: combo.iface_value.CurrentValue, '') or ''
        if combo_is_line(options, value):
            hits.append(combo)
    return prefer_visible(hits)


SAVE_HREF = re.compile(r'excel|xls|save|down|export|저장', re.I)


def image_links(root, doc_name=None):
    """Visible links/buttons with no text that show a picture (e.g. the ERP 엑셀 저장 image)."""
    out = []
    for ct in ('Hyperlink', 'Button'):
        for item in _safe(lambda: root.descendants(control_type=ct)):
            if _info(item)[1]:
                continue
            if not any(_info(kid)[0] == 'Image' for kid in _safe(lambda: item.descendants())):
                continue
            if doc_name is not None and _doc_name(item) != doc_name:
                continue
            out.append(item)
    return prefer_visible(out)


NOT_SAVE_HREF = re.compile(r'go_main|select_?all|search|조회|open|calendar|popup|print', re.I)


def pick_save_link(links, hrefs):
    """Among nameless picture buttons, drop the known non-save ones (OPEN=Go_Main, 전체선택=select_all)."""
    if len(links) <= 1:
        return links
    pairs = [(link, href or '') for link, href in zip(links, hrefs)]
    marked = [link for link, href in pairs if SAVE_HREF.search(href)]
    if marked:
        return marked
    rest = [link for link, href in pairs if not NOT_SAVE_HREF.search(href)]
    return rest if rest else links


def find_image_save(root, anchor_step):
    found = pick_save_link(links := image_links(root), [_href(link) for link in links])
    if len(found) == 1:
        return found
    anchor = candidates(root, anchor_step, {}) if anchor_step else []
    if anchor:
        scoped = image_links(root, _doc_name(anchor[0]))
        scoped = pick_save_link(scoped, [_href(link) for link in scoped])
        if len(scoped) == 1:
            return scoped
    return found


def find_learned(root, desc):
    if not usable_learned(desc):
        return []
    ct = desc.get('control_type') or None
    if not desc.get('name') and not desc.get('automation_id'):
        links = image_links(root, desc.get('doc') if desc.get('doc') is not None else None)
        if desc.get('href'):
            same = [link for link in links if _href(link) == desc['href']]
            if len(same) == 1:
                return same
        index = desc.get('index')
        if isinstance(index, int) and len(links) == desc.get('count') and 0 <= index < len(links):
            return [links[index]]
        return []
    if desc.get('automation_id'):
        found = prefer_visible(item for item in _safe(lambda: root.descendants(control_type=ct))
                               if _info(item)[2] == desc['automation_id'])
        if len(found) == 1:
            return found
    if desc.get('name'):
        found = prefer_visible(_safe(lambda: root.descendants(control_type=ct, title=desc['name'])))
        if len(found) == 1:
            return found
    return []


STEP_LABELS = {
    'production': 'ERP 상단 PRODUCTION',
    'planning_section': 'ERP 왼쪽 계획정보 제목',
    'plan_menu': '왼쪽 라인별생산계획정보',
    'plan_line': '원본계획서 LINE 선택칸',
    'plan_save': '원본계획서 저장 버튼',
    'stock_menu': '왼쪽 라인별생산계획(NEW)',
    'stock_s2': '재고 S2 체크박스',
    'stock_s7': '재고 S7 체크박스',
    'stock_dfz': '세탁기 재고 체크박스',
    'stock_save': '재고 저장 버튼',
}


STOCK_LABELS = {'stock_s2': ('S2',), 'stock_s7': ('S7',),
                'stock_dfz': ('세탁기 재고', '세탁기재고', 'STK_DFZ')}


def candidates(root, step, learned):
    desc = learned.get(step)
    if step in STOCK_LABELS:
        # 체크박스는 같은 id(CHK)를 여러 줄이 공유하므로 줄 글자(S2/S7)로 찾는 것을 우선합니다.
        found = find_line_checkbox(root, STOCK_LABELS[step])
        if len(found) == 1 or not desc:
            return found
    if desc:
        found = find_learned(root, desc)
        if found:
            return found
    if step == 'plan_line':
        return find_line_combo(root)
    if step in STOCK_LABELS:
        return find_line_checkbox(root, STOCK_LABELS[step])
    found = find_named(root, NAMES[step])
    if not found and step in ('plan_save', 'stock_save'):
        found = find_image_save(root, 'plan_line' if step == 'plan_save' else 'stock_s7')
    return found


class ErpWindow:
    def __init__(self, window, learned):
        self.window = window
        self.learned = learned

    def find(self, step, timeout=15):
        deadline = time.monotonic() + timeout
        found = []
        while True:
            found = candidates(page_root(self.window), step, self.learned)
            if len(found) == 1:
                return found[0]
            if time.monotonic() >= deadline:
                break
            nap(0.4)
        label = STEP_LABELS[step]
        if len(found) > 1:
            raise ValueError(f'ERP 화면에서 "{label}"이(가) {len(found)}개 보여서 구분하지 못했습니다.\n'
                             f'자료 받기 설정에서 "{label}" 항목을 등록해 주세요.')
        raise ValueError(f'ERP 화면에서 "{label}"을(를) 찾지 못했습니다.\n'
                         f'해당 화면이 열려 있는지 확인하고, 계속 안 되면 자료 받기 설정에서 "{label}" 항목을 등록해 주세요.')

    def try_find(self, step, timeout=2):
        try:
            return self.find(step, timeout)
        except ValueError:
            return None


def press(element):
    """Invoke without the mouse when possible; otherwise click the element where it is now."""
    name = norm(_safe(lambda: element.window_text(), ''))
    node = element
    for depth in range(3):
        if node is None:
            break
        ct = _info(node)[0]
        if depth == 0 or ct in LINK_TYPES or norm(_safe(lambda: node.window_text(), '')) == name:
            try:
                node.iface_invoke.Invoke()
                nap(0.6)
                return
            except Exception:
                pass
        node = _safe(lambda: node.parent(), None)
    _safe(lambda: element.iface_scroll_item.ScrollIntoView(), None)
    top = element.top_level_parent()
    wake(top)
    top.set_focus()
    element.click_input()
    nap(0.6)


def ensure_checked(box, label):
    for _ in range(2):
        if _safe(lambda: box.get_toggle_state(), None) == 1:
            return
        try:
            box.toggle()
        except Exception:
            press(box)
        nap(0.4)
    if _safe(lambda: box.get_toggle_state(), None) != 1:
        raise ValueError(f'{label}를 체크하지 못했습니다.')


def combo_value(combo):
    return _safe(lambda: combo.iface_value.CurrentValue, '') or _safe(lambda: combo.selected_text(), '') or ''


def choose_line(combo, line):
    if norm(combo_value(combo)) == norm(line):
        return
    attempts = [
        lambda: combo.select(line),
        lambda: _select_item(combo, line),
        lambda: (combo.top_level_parent().set_focus(), combo.set_focus(), combo.type_keys(line, pause=0.1)),
    ]
    for attempt in attempts:
        try:
            attempt()
        except Exception:
            pass
        nap(0.5)
        if norm(combo_value(combo)) == norm(line):
            return
    raise ValueError(f'LINE 선택칸에서 {line}을(를) 고르지 못했습니다. (현재 값: {combo_value(combo) or "알 수 없음"})')


def _select_item(combo, line):
    _safe(lambda: combo.expand(), None)
    nap(0.3)
    for item in combo.descendants(control_type='ListItem'):
        if norm(item.window_text()) == norm(line):
            item.select()
            break
    _safe(lambda: combo.collapse(), None)


def find_erp_window(config, learned, progress, timeout=120):
    hint = (config.get('erp_title') or '').strip()
    deadline = time.monotonic() + timeout
    warned = False
    while True:
        windows = edge_windows(hint)
        for window in windows:
            wake(window)
            if len(candidates(page_root(window), 'production', learned)) == 1:
                maximize(window)
                return ErpWindow(window, learned)
        if time.monotonic() >= deadline:
            break
        if not warned:
            progress('ERP 창을 기다리는 중 · 평소 쓰는 Edge에서 ERP에 로그인하고 ERP 탭을 앞에 띄워 두세요.')
            warned = True
        nap(1)
    if not windows:
        raise ValueError('열려 있는 Edge 창을 찾지 못했습니다.\n평소 쓰는 Edge에서 ERP에 로그인해 두고 다시 누르세요.')
    raise ValueError('Edge에서 ERP 화면(PRODUCTION 메뉴)을 찾지 못했습니다.\n'
                     'ERP에 로그인한 탭을 선택된 상태(앞에 보이는 탭)로 두고 다시 누르세요.\n'
                     '그래도 안 되면 자료 받기 설정에서 "ERP 상단 PRODUCTION"을 등록해 주세요.')


# ---------------------------------------------------------------- 등록 (마우스 올려두기)

def _contains(element, x, y):
    rect = _safe(lambda: element.rectangle(), None)
    return rect is not None and rect.left <= x <= rect.right and rect.top <= y <= rect.bottom


def _area(element):
    rect = _safe(lambda: element.rectangle(), None)
    return rect.width() * rect.height() if rect is not None else 10**9


ACTIONABLE = LINK_TYPES + ('CheckBox', 'ComboBox', 'RadioButton')


def actionable_at(element, x, y):
    """Turn whatever is under the mouse into the button/link/checkbox the user meant."""
    node = element
    for _ in range(4):
        if node is None:
            break
        if _info(node)[0] in ACTIONABLE:
            if _info(node)[0] == 'ListItem':
                combo = node
                for _ in range(3):
                    combo = _safe(lambda: combo.parent(), None)
                    if combo is not None and _info(combo)[0] == 'ComboBox':
                        return combo
            return node
        node = _safe(lambda: node.parent(), None)
    inside = [item for item in _safe(lambda: element.descendants())
              if _info(item)[0] in ACTIONABLE and _visible(item) and _contains(item, x, y)]
    return min(inside, key=_area) if inside else None


def describe_element(element, root):
    ct, name, automation_id = _info(element)
    desc = {'control_type': ct, 'name': name, 'automation_id': automation_id}
    if not name and not automation_id:
        doc = _doc_name(element)
        links = image_links(root, doc)
        same = [index for index, link in enumerate(links) if link.element_info == element.element_info]
        desc.update({'href': _href(element), 'doc': doc, 'count': len(links),
                     'index': same[0] if same else None})
    return desc


def describe_at_cursor():
    import win32api
    x, y = win32api.GetCursorPos()
    raw = _desktop().from_point(x, y)
    top = raw.top_level_parent()
    if not re.search(r'Microsoft\s*Edge', (_safe(lambda: top.window_text(), '') or '').replace('\u200b', '')):
        raise ValueError('Edge의 ERP 화면 위에 마우스를 올린 뒤 다시 등록하세요.')
    element = actionable_at(raw, x, y)
    if element is None:
        raise ValueError(f'마우스 아래에서 누를 수 있는 버튼·링크를 찾지 못했습니다 ({_info(raw)[0]}).\n'
                         '버튼 그림의 한가운데에 마우스를 올려 다시 등록하세요.')
    desc = describe_element(element, page_root(top))
    if not usable_learned(desc):
        raise ValueError('이 요소는 구분할 정보가 없어 등록할 수 없습니다. 버튼 한가운데에 다시 올려 주세요.')
    return desc


# ---------------------------------------------------------------- 진단

def dump_tree(root, limit=5000, depth_limit=30):
    lines = []

    def walk(node, depth):
        if len(lines) >= limit or depth > depth_limit:
            return
        ct, name, automation_id = _info(node)
        visible = '' if _visible(node) else ' (숨김)'
        extra = ''
        if ct in ('Hyperlink', 'Button') and not name:
            extra = f' href={_href(node)[:120]}'
        if ct == 'CheckBox':
            extra = f' checked={_safe(lambda: node.get_toggle_state(), "?")}'
        lines.append('  ' * depth + f'{ct} "{name[:60]}"' + (f' id={automation_id}' if automation_id else '') + extra + visible)
        for child in _safe(node.children):
            walk(child, depth + 1)
    walk(root, 0)
    return '\n'.join(lines)


def write_diagnostics(erp, stage, error):
    folder = DIAGNOSTIC_ROOT / f'ERP_{datetime.now():%Y%m%d_%H%M%S}'
    try:
        folder.mkdir(parents=True, exist_ok=True)
        notes = [f'단계: {stage}', f'오류: {error}', '',
                 '등록된 요소:'] + [f'  {k}: {element_summary(v)}' for k, v in load_elements().items()]
        windows = [erp.window] if erp else edge_windows()
        for index, window in enumerate(windows[:3], 1):
            notes.append(f'Edge 창 {index}: {_safe(lambda: window.window_text(), "")}')
            (folder / f'Edge{index}_화면구조.txt').write_text(dump_tree(page_root(window)), encoding='utf-8')
            image = _safe(lambda: window.capture_as_image(), None)
            if image is not None:
                _safe(lambda: image.save(folder / f'Edge{index}_화면.png'), None)
        (folder / '요약.txt').write_text('\n'.join(notes), encoding='utf-8')
        return folder
    except Exception:
        return None


# ---------------------------------------------------------------- 다운로드

def expand_left_menu(erp):
    """ERP 왼쪽 메뉴가 접혀 있으면(세로 '정보공유' 띠와 > 화살표만 보이는 상태) 펼칩니다."""
    root = page_root(erp.window)
    arrows = [item for item in _safe(lambda: root.descendants(control_type='Group'))
              if _info(item)[2] == 'arrowbutton']
    if not arrows:
        return False
    target = arrows[0]
    clickable = [kid for kid in _safe(target.descendants) if _info(kid)[0] == 'Image']
    try:
        press(target)
    except Exception:
        if clickable:
            press(clickable[0])
    nap(0.8)
    return True


def open_menu(erp, step):
    found = erp.try_find(step, timeout=1.5)
    if found is None:
        press(erp.find('production'))
        found = erp.try_find(step, timeout=2)
        if found is None:
            section = erp.try_find('planning_section', timeout=3)
            if section is not None:
                press(section)
            found = erp.try_find(step, timeout=3)
            if found is None and expand_left_menu(erp):
                found = erp.try_find(step, timeout=3)
                if found is None:
                    section = erp.try_find('planning_section', timeout=2)
                    if section is not None:
                        press(section)
            if found is None:
                found = erp.find(step)
    press(found)


def download_erp_uia(config, today, line, progress, *, filename_matches, snapshot, wait_file, folder):
    erp = None
    stage = 'ERP 창 찾기'
    paths = {}
    try:
        erp = find_erp_window(config, load_elements(), progress)
        for stock, key, step_menu, label in [(False, 'current', 'plan_menu', '당일 원본계획서'),
                                             (True, 'inventory', 'stock_menu', '당일 재고파일')]:
            stage = label
            progress(f'ERP · {label} 받는 중')
            open_menu(erp, step_menu)
            nap(1)
            if stock:
                for step in STOCK_LABELS:
                    stage = STEP_LABELS[step]
                    ensure_checked(erp.find(step), STEP_LABELS[step])
            else:
                stage = 'LINE 선택'
                choose_line(erp.find('plan_line'), line)
            stage = f'{label} 저장'
            button = erp.find('stock_save' if stock else 'plan_save')
            before = snapshot(folder)
            press(button)
            path = wait_file(folder, before, lambda name: filename_matches(name, today, line, stock), label)
            paths[key] = str(path)
        return paths
    except Stopped as exc:
        exc.paths = {key: str(value) for key, value in paths.items()}
        raise
    except Exception as exc:
        message = str(exc) or type(exc).__name__
        diagnostic = write_diagnostics(erp, stage, exc)
        if diagnostic:
            message += (f'\n\n진단 자료를 저장했습니다: {diagnostic}\n'
                        '이 폴더를 압축해서 보내주시면 정확한 원인을 바로 확인할 수 있습니다.')
        raise ValueError(message) from exc
