"""Download S7 inputs through the signed-in Windows applications."""
import asyncio
import re
import shutil
import tempfile
import time
from core import deadline
from difflib import SequenceMatcher
from pathlib import Path

from path_auto import EXTENSIONS, file_date, inventory_filename, known_folder
from source_inputs import closing_date
from stop_flag import Stopped, nap

ROOT = Path(__file__).resolve().parent
ROOM = '마감시트전달'
STEPS = {
    'production': 'ERP 상단 PRODUCTION',
    'planning_section': 'ERP 왼쪽 회색 계획정보 제목',
    'plan_menu': '왼쪽 라인별생산계획정보',
    'plan_line': '원본계획서 LINE ▼ 화살표',
    'plan_save': '원본계획서 상단 저장',
    'stock_menu': '왼쪽 라인별생산계획(NEW)',
    'stock_s2': '재고 S2 체크박스 가운데',
    'stock_s7': '재고 S7 체크박스 가운데',
    'stock_dfz': '세탁기 재고 체크박스 가운데',
    'stock_save': '재고 목록 하단 저장',
}


def compact(text):
    return re.sub(r'\s+', '', text)


def closing_matches(name, label, today, *, holidays=()):
    path = Path(name)
    if path.suffix.lower() not in EXTENSIONS or label not in compact(path.stem):
        return False
    expected = deadline(today, 1, holidays)
    return closing_date(path, today) == expected


def erp_matches(name, today, line, stock):
    path = Path(name)
    if path.suffix.lower() not in EXTENSIONS or file_date(path, today) != today:
        return False
    stem = compact(path.stem)
    if stock:
        return inventory_filename(path, today, require_dfz=True)
    return bool(re.fullmatch(rf'PLAN_LIST\(\d{{8}}\){line}(?:\(\d+\))?', stem, re.I))


def snapshot(folder):
    return {p.name: (p.stat().st_size, p.stat().st_mtime_ns)
            for p in folder.iterdir() if p.is_file() and p.suffix.lower() in EXTENSIONS}


def wait_file(folder, before, accepts, label, timeout=90):
    deadline = time.monotonic() + timeout
    previous = None
    while time.monotonic() < deadline:
        current = snapshot(folder)
        matches = [(name, info) for name, info in current.items()
                   if info != before.get(name) and info[0] and accepts(name)]
        if len(matches) > 1:
            raise ValueError(f'{label} 파일이 여러 개 생겼습니다. 저장 폴더를 확인하세요.')
        if matches and matches == previous:
            return folder / matches[0][0]
        previous = matches
        nap(0.75)
    raise ValueError(f'{label} 저장을 확인하지 못했습니다. 저장 창 또는 파일명을 확인하세요. 폴더: {folder}')


class CaptureBoundsError(ValueError):
    pass


def visible_capture_bounds(bounds, screen_size, window_label, *, origin=(0, 0)):
    left, top, right, bottom = bounds
    width, height = screen_size
    screen_x, screen_y = origin
    left, top = max(screen_x, left), max(screen_y, top)
    right, bottom = min(screen_x+width, right), min(screen_y+height, bottom)
    if right <= left or bottom <= top:
        raise CaptureBoundsError(f'{window_label}이 캡처할 수 있는 화면에 보이지 않습니다. 창 위치를 확인하세요.')
    return left, top, right, bottom


class WindowsScreen:
    def __init__(self):
        import pyautogui
        import win32gui
        self.mouse = pyautogui
        self.win = win32gui

    def windows(self, title):
        matches = []
        self.win.EnumWindows(lambda handle, _: matches.append(handle)
                             if self.win.IsWindowVisible(handle)
                             and title.casefold() in self.win.GetWindowText(handle).casefold()
                             else None, None)
        return matches

    def nate_list_windows(self):
        import ctypes
        from ctypes import wintypes
        import win32process

        kernel = ctypes.WinDLL('kernel32', use_last_error=True)
        kernel.OpenProcess.argtypes = [wintypes.DWORD, wintypes.BOOL, wintypes.DWORD]
        kernel.OpenProcess.restype = wintypes.HANDLE
        kernel.QueryFullProcessImageNameW.argtypes = [
            wintypes.HANDLE, wintypes.DWORD, wintypes.LPWSTR, ctypes.POINTER(wintypes.DWORD)]
        kernel.CloseHandle.argtypes = [wintypes.HANDLE]
        candidates = []
        for handle in self.windows(''):
            title = compact(self.win.GetWindowText(handle)).casefold()
            if title in ('네이트온', 'nateon', '네이트온대화목록', '대화목록'):
                candidates.insert(0, handle)
                continue
            if self.win.GetClassName(handle) == '#32770':
                continue
            _, pid = win32process.GetWindowThreadProcessId(handle)
            process = kernel.OpenProcess(0x1000, False, pid)
            if not process:
                continue
            try:
                path = ctypes.create_unicode_buffer(1024)
                length = wintypes.DWORD(len(path))
                if kernel.QueryFullProcessImageNameW(process, 0, path, ctypes.byref(length)):
                    if Path(path.value).stem.casefold().startswith('nateon'):
                        candidates.append(handle)
            finally:
                kernel.CloseHandle(process)
        return candidates

    def activate(self, handle):
        if self.win.IsIconic(handle):
            self.win.ShowWindow(handle, 9)
        if self.win.GetForegroundWindow() != handle:
            self.mouse.press('alt')
            self.win.SetForegroundWindow(handle)
        nap(0.25)
        self.require_foreground(handle)

    def require_foreground(self, handle):
        if self.win.GetForegroundWindow() != handle:
            raise ValueError('대상 창이 앞에 없습니다. ERP와 네이트온 창을 확인하세요.')

    def belongs(self, handle, point):
        child = self.win.WindowFromPoint(point)
        return handle in (self.win.GetAncestor(child, 2), self.win.GetAncestor(child, 3))

    def capture_point(self, handle):
        x, y = self.mouse.position()
        if not self.belongs(handle, (x, y)):
            raise ValueError('ERP 창 위에 마우스를 올린 뒤 다시 등록하세요.')
        left, top, right, bottom = self.win.GetWindowRect(handle)
        return [x-left, y-top, right-left, bottom-top]

    def point(self, handle, recorded):
        self.require_foreground(handle)
        left, top, right, bottom = self.win.GetWindowRect(handle)
        x, y, width, height = recorded
        if (right-left, bottom-top) != (width, height):
            raise ValueError('ERP 창 크기가 등록할 때와 다릅니다. 창 크기를 맞추거나 위치를 다시 등록하세요.')
        absolute = (left+x, top+y)
        if not self.belongs(handle, absolute):
            raise ValueError('ERP 클릭 위치가 다른 창에 가려졌습니다.')
        return absolute

    def click(self, handle, points, step):
        self.mouse.click(*self.point(handle, points[step]))
        nap(0.6)

    def checkbox(self, handle, points, step):
        x, y = self.point(handle, points[step])
        r, g, b = self.mouse.pixel(x-2, y-2)
        if b > r+45 and b > g+20:
            return
        if min(r, g, b) < 220:
            raise ValueError(f'{STEPS[step]} 상태를 확인할 수 없습니다. 위치를 다시 등록하세요.')
        self.click(handle, points, step)
        r, g, b = self.mouse.pixel(x-2, y-2)
        if b <= r+45 or b <= g+20:
            raise ValueError(f'{STEPS[step]} 선택을 확인할 수 없습니다.')

    def capture_desktop(self, handle, bounds, window_label):
        self.require_foreground(handle)
        from PIL import ImageGrab
        from win32api import GetSystemMetrics
        from win32con import (SM_CXVIRTUALSCREEN, SM_CYVIRTUALSCREEN,
                              SM_XVIRTUALSCREEN, SM_YVIRTUALSCREEN)

        size = (GetSystemMetrics(SM_CXVIRTUALSCREEN), GetSystemMetrics(SM_CYVIRTUALSCREEN))
        origin = (GetSystemMetrics(SM_XVIRTUALSCREEN), GetSystemMetrics(SM_YVIRTUALSCREEN))
        left, top, right, bottom = visible_capture_bounds(bounds, size, window_label, origin=origin)
        shot = ImageGrab.grab(bbox=(left, top, right, bottom), all_screens=True)
        return left, top, shot

    def ocr(self, handle, bounds=None, scale=1, window_label='ERP 창', *, all_monitors=False):
        self.require_foreground(handle)
        bounds = bounds or self.win.GetWindowRect(handle)
        if all_monitors:
            left, top, shot = self.capture_desktop(handle, bounds, window_label)
        else:
            left, top, right, bottom = visible_capture_bounds(bounds, self.mouse.size(), window_label)
            shot = self.mouse.screenshot(region=(left, top, right-left, bottom-top))
        with tempfile.TemporaryDirectory() as temp:
            image = Path(temp) / 'screen.png'
            if scale != 1:
                from PIL import Image
                shot = shot.resize((shot.width*scale, shot.height*scale), Image.Resampling.LANCZOS)
            shot.save(image)
            try:
                lines = asyncio.run(read_ocr_with_timeout(image))
            except asyncio.TimeoutError as exc:
                raise ValueError('Windows 화면 읽기 시간이 초과됐습니다. 다시 시도하세요.') from exc
            except OSError as exc:
                raise ValueError(f'Windows 화면 읽기 오류: {exc}') from exc
        return left, top, lines

    def planning_menu_visible(self, handle, points):
        x, y = self.point(handle, points['plan_menu'])
        left, top, right, bottom = self.win.GetWindowRect(handle)
        sidebar = (max(0, left), max(0, top, y-96),
                   min(right, self.mouse.size()[0], max(left+215, x+110)),
                   min(bottom, self.mouse.size()[1], y+115))
        _, crop_top, lines = self.ocr(handle, sidebar, scale=3)
        self.planning_scan = ' / '.join(row['text'] for row in lines)[:240]
        return planning_items_visible(lines, (y-crop_top)*3, scale=3)

    def select_plan_line(self, handle, points, line):
        # ERP list tail, in order, as shown in the line selector.
        tail = ('S2', 'S3', 'S4', 'S5', 'S6', 'S7', 'STR')
        up_count = len(tail)-1-tail.index(line)
        self.click(handle, points, 'plan_line')
        self.require_foreground(handle)
        self.mouse.press('end')
        self.mouse.press('up', presses=up_count, interval=0.12)
        self.require_foreground(handle)
        self.mouse.press('enter')
        nap(0.6)


async def read_ocr_with_timeout(image):
    return await asyncio.wait_for(read_ocr(image), timeout=30)


async def read_ocr(image):
    from winrt.windows.globalization import Language
    from winrt.windows.graphics.imaging import BitmapDecoder
    from winrt.windows.media.ocr import OcrEngine
    from winrt.windows.storage import FileAccessMode, StorageFile

    engine = OcrEngine.try_create_from_language(Language('ko-KR'))
    if engine is None:
        raise ValueError('Windows 한국어 OCR을 사용할 수 없습니다. Windows 언어 옵션에서 한국어 광학 문자 인식 기능을 확인하세요.')
    file = await StorageFile.get_file_from_path_async(str(image))
    stream = await file.open_async(FileAccessMode.READ)
    try:
        decoder = await BitmapDecoder.create_async(stream)
        bitmap = await decoder.get_software_bitmap_async()
        try:
            result = await engine.recognize_async(bitmap)
            return ocr_lines(result)
        finally:
            bitmap.close()
    finally:
        stream.close()


def ocr_lines(result):
    lines = []
    for line in result.lines:
        words = []
        for word in line.words:
            box = word.bounding_rect
            words.append({'text': word.text, 'x': round(box.x), 'y': round(box.y),
                          'width': round(box.width), 'height': round(box.height)})
        if words:
            lines.append({'text': line.text, 'y': words[0]['y'],
                          'height': words[0]['height'], 'words': words})
    return lines


def planning_items_visible(lines, target_y, scale):
    target = '라인별생산계획정보'
    nearby = [(re.sub(r'[^가-힣A-Z0-9]', '', row['text'].upper()), (row['y']-target_y)/scale)
              for row in lines]
    for name, dy in nearby:
        if abs(dy) <= 18 and SequenceMatcher(None, name, target).ratio() >= 0.82:
            return True
    before = any('품목관리' in name and -60 <= dy < -8 for name, dy in nearby)
    after = any(('계획NEW' in name or '계획정보2' in name) and 8 < dy <= 90 for name, dy in nearby)
    return before and after


def open_planning_section(screen, handle, points):
    if screen.planning_menu_visible(handle, points):
        return
    screen.click(handle, points, 'planning_section')
    for _ in range(3):
        if screen.planning_menu_visible(handle, points):
            return
        nap(0.4)
    scan = getattr(screen, 'planning_scan', '') or '(인식된 글자 없음)'
    raise ValueError('ERP 왼쪽 메뉴에서 라인별생산계획정보를 확인하지 못했습니다.\n'
                     f'화면에서 읽은 글자: {scan}')


def download_erp(screen, config, today, line, progress):
    points = config.get('points', {})
    if any(step not in points for step in STEPS):
        raise ValueError('자료 받기 설정에서 ERP 클릭 위치를 모두 등록하세요.')
    windows = screen.windows(config['erp_title'])
    if len(windows) != 1:
        raise ValueError('등록한 제목에 해당하는 ERP 창을 하나만 열어 주세요.')
    handle = windows[0]
    screen.activate(handle)
    folder = Path(config.get('downloads') or known_folder('Downloads'))
    paths = {}
    for stock, key, label in [(False, 'current', '당일 원본계획서'), (True, 'inventory', '당일 재고파일')]:
        progress(f'ERP · {label} 받는 중')
        page = 'stock' if stock else 'plan'
        screen.click(handle, points, 'production')
        open_planning_section(screen, handle, points)
        screen.click(handle, points, page+'_menu')
        if stock:
            screen.checkbox(handle, points, 'stock_s2')
            screen.checkbox(handle, points, 'stock_s7')
            screen.checkbox(handle, points, 'stock_dfz')
        else:
            screen.select_plan_line(handle, points, line)
        before = snapshot(folder)
        screen.click(handle, points, page+'_save')
        path = wait_file(folder, before, lambda name: erp_matches(name, today, line, stock), label)
        paths[key] = str(path)
    return paths


def attachment_label_visible(text, label):
    name = re.sub(r'[^가-힣]', '', text)
    if label in name or (label == '세테' and '세데마감' in name):
        return True
    if label == '이세놀행' and '마감시트' in name and name.startswith('이세'):
        return True
    if len(label) < 4 or '마감' not in name:
        return False
    return any(SequenceMatcher(None, name[i:i+len(label)], label).ratio() >= 0.75
               for i in range(len(name)-len(label)+1))


def direct_save_points(lines, label, scale):
    words = [word for row in lines for word in row['words']]
    points = set()
    for row in lines:
        if not attachment_label_visible(row['text'], label):
            continue
        # The save links sit below the attachment card, starting left of its filename.
        title_x = min((word['x'] for word in row['words']), default=None)
        candidates = [word for word in words
                      if compact(word['text']).startswith('저장')
                      and 18*scale <= word['y']-row['y'] <= 76*scale
                      and (title_x is None or word['x'] < title_x)]
        if not candidates:
            continue
        first_y = min(word['y'] for word in candidates)
        word = min((item for item in candidates if item['y'] <= first_y+6*scale),
                   key=lambda item: item['x'])
        save_center = word['width']/max(2, len(compact(word['text'])))
        points.add((round((word['x']+save_center)/scale),
                    round((word['y']+word['height']/2)/scale)))
    return sorted(points, key=lambda point: point[1], reverse=True)


def attachment_save_crops(area, label, scale, bounds):
    left, top, lines = area
    win_left, win_top, win_right, win_bottom = bounds
    crops = []
    for row in lines:
        if not attachment_label_visible(row['text'], label) or not row['words']:
            continue
        title_x = left+round(min(word['x'] for word in row['words'])/scale)
        title_y = top+round(row['y']/scale)
        crop = (max(win_left, title_x-105), max(win_top, title_y+28),
                min(win_right, title_x), min(win_bottom, title_y+78))
        if crop[2]-crop[0] >= 24 and crop[3]-crop[1] >= 15:
            crops.append(crop)
    return crops


def match_save_link(image, reference, crop):
    gray = image.convert('L').point(lambda value: 255 if value < 145 else 0)
    from PIL import ImageChops
    x, y = reference
    half_width, half_height = 12, 8
    if not (half_width <= x < gray.width-half_width and half_height <= y < gray.height-half_height):
        return None
    template = gray.crop((x-half_width, y-half_height, x+half_width, y+half_height))
    ink = template.histogram()[255]
    if ink < 15:
        return None
    left, top, right, bottom = crop
    if not left <= x < right:
        return None
    best = None
    for cy in range(max(half_height, top), min(gray.height-half_height, bottom)):
        if abs(cy-y) < 24:
            continue
        for cx in range(max(left, x-4, half_width), min(right, x+5, gray.width-half_width)):
            candidate = gray.crop((cx-half_width, cy-half_height, cx+half_width, cy+half_height))
            difference = ImageChops.difference(template, candidate).histogram()[255]
            if best is None or difference < best[0]:
                best = (difference, cx, cy)
    if best and best[0] <= ink*0.22:
        return best[1], best[2]
    return None


def regroup_ocr_rows(lines, scale):
    words = sorted((word for row in lines for word in row['words']),
                   key=lambda word: (word['y'], word['x']))
    groups = []
    for word in words:
        if not groups or abs(word['y']-groups[-1][0]['y']) > 5*scale:
            groups.append([word])
        else:
            groups[-1].append(word)
    return [{'text': ' '.join(word['text'] for word in sorted(group, key=lambda word: word['x'])),
             'y': min(word['y'] for word in group), 'words': group} for group in groups]


def saved_link_template(image, crop):
    from PIL import Image, ImageChops
    source = Image.open(ROOT/'nate_save.png').convert('L')
    gray = image.convert('L').point(lambda value: 255 if value < 145 else 0)
    left, top, right, bottom = map(round, crop)
    best = None
    for ratio in (1, 1.25, 1.5, 0.8, 2):
        template = source.resize((round(24*ratio), round(16*ratio))).point(lambda value: 255 if value < 145 else 0)
        ink = template.histogram()[255]
        if ink < 15:
            continue
        width, height = template.size
        for y in range(max(0, top), min(gray.height-height+1, bottom)):
            for x in range(max(0, left), min(gray.width-width+1, right)):
                candidate = gray.crop((x,y,x+width,y+height))
                score = ImageChops.difference(template,candidate).histogram()[255]/ink
                if best is None or score < best[0]:
                    best = (score,x+width//2,y+height//2)
    return best[1:] if best and best[0] <= 0.22 else None


def find_closing_save_points(screen, handle, area, label, scale, bounds):
    left, top, lines = area
    direct = [(left+x, top+y) for x,y in direct_save_points(lines, label, scale)]
    if direct:
        return direct
    points = []
    for crop in attachment_save_crops(area, label, scale, bounds):
        crop_left, crop_top, rows = screen.ocr(
            handle, crop, scale=3, window_label='네이트온 첨부파일 저장 링크', all_monitors=True)
        words = [word for row in rows for word in row['words']
                 if compact(word['text']).startswith('저장')]
        if words:
            word = min(words, key=lambda item: (item['x'], item['y']))
            points.append((crop_left+round((word['x']+word['width']/2)/3),
                           crop_top+round((word['y']+word['height']/2)/3)))
    if not points:
        references = [point for other in ('이세놀행', '직거래', '세테') if other != label
                      for point in direct_save_points(lines, other, scale)]
        if references:
            image_left, image_top, image = screen.capture_desktop(handle, bounds, '네이트온 대화방')
            for crop in attachment_save_crops(area, label, scale, bounds):
                local = (crop[0]-image_left, crop[1]-image_top, crop[2]-image_left, crop[3]-image_top)
                for x, y in references:
                    match = match_save_link(image, (left+x-image_left, top+y-image_top), local)
                    if match:
                        points.append((match[0]+image_left, match[1]+image_top))
                        break
    if not points:
        image_left, image_top, image = screen.capture_desktop(handle, bounds, '네이트온 대화방')
        for crop in attachment_save_crops(area, label, scale, bounds):
            local = (crop[0]-image_left, crop[1]-image_top, crop[2]-image_left, crop[3]-image_top)
            match = saved_link_template(image, local)
            if match:
                points.append((match[0]+image_left, match[1]+image_top))
    return list(dict.fromkeys(points))


def wait_nate_save(screen, handle, folders, before, accepts, label, timeout=35):
    deadline = time.monotonic() + timeout
    previous = None
    while time.monotonic() < deadline:
        foreground = screen.win.GetForegroundWindow()
        if foreground != handle:
            title = screen.win.GetWindowText(foreground)
            if '저장' in title or 'save' in title.casefold() or '폴더' in title:
                raise ValueError(f'네이트온 기본 저장에서 추가 창이 열렸습니다 ({title}). 네이트온의 기본 저장 설정을 확인해 주세요.')
        matches = []
        for folder in folders:
            for name, info in snapshot(folder).items():
                if info != before[folder].get(name) and info[0] and accepts(name):
                    matches.append((folder / name, info))
        if len(matches) > 1:
            raise ValueError(f'{label} 마감파일이 여러 개 저장됐습니다.')
        if matches and matches == previous:
            return matches[0][0]
        previous = matches
        nap(0.5)
    return None


def room_row_point(lines, scale):
    matches = set()
    for row in lines:
        words = sorted(row['words'], key=lambda word: word['x'])
        for index, word in enumerate(words):
            title = ''
            for part in words[index:index+len(ROOM)]:
                title += compact(part['text'])
                if title.startswith(ROOM):
                    suffix = title[len(ROOM):]
                    if not suffix or not suffix[0].isalpha():
                        matches.add((round((word['x']+word['width']/2)/scale),
                                     round((word['y']+word['height']/2)/scale)))
                    break
                if not ROOM.startswith(title):
                    break
    return next(iter(matches)) if len(matches) == 1 else None


def open_closing_room(screen):
    existing = screen.windows(ROOM)
    if len(existing) == 1:
        return existing[0]
    if existing:
        raise ValueError(f'{ROOM} 대화창이 여러 개 열려 있습니다.')
    for handle in screen.nate_list_windows():
        screen.activate(handle)
        left, top, right, bottom = screen.win.GetWindowRect(handle)
        scale = 2 if max(right-left, bottom-top) <= 1250 else 1
        try:
            left, top, rows = screen.ocr(handle, scale=scale, window_label='네이트온 대화목록 창',
                                         all_monitors=True)
        except CaptureBoundsError:
            continue
        relative = room_row_point(rows, scale)
        if relative is None:
            window_left, window_top, window_right, window_bottom = screen.win.GetWindowRect(handle)
            list_bounds = (window_left, window_top, (window_left+window_right)//2, window_bottom)
            try:
                left, top, rows = screen.ocr(handle, list_bounds, scale=2,
                                             window_label='네이트온 대화목록 창', all_monitors=True)
            except CaptureBoundsError:
                continue
            relative = room_row_point(regroup_ocr_rows(rows, 2), 2)
            if relative is None:
                continue
        point = (left+relative[0], top+relative[1])
        screen.require_foreground(handle)
        if not screen.belongs(handle, point):
            continue
        screen.mouse.doubleClick(*point, interval=0.12)
        for _ in range(20):
            matches = screen.windows(ROOM)
            if len(matches) == 1:
                return matches[0]
            nap(0.2)
        raise ValueError(f'대화목록에서 {ROOM}을 눌렀지만 대화창이 열리지 않았습니다.')
    raise ValueError(f'네이트온 대화목록에서 {ROOM}을 찾지 못했습니다. 대화목록 탭에 해당 방이 보이게 해 주세요.')


def close_closing_room(screen, handle):
    if handle in screen.windows(ROOM):
        screen.win.PostMessage(handle, 0x0010, 0, 0)  # WM_CLOSE
        for _ in range(15):
            if handle not in screen.windows(ROOM):
                return True
            nap(0.1)
        return False
    return True


def download_closing(screen, handle, label, today, folders, *, holidays=()):
    screen.activate(handle)
    left, top, right, bottom = screen.win.GetWindowRect(handle)
    center = ((left+right)//2, (top+bottom)//2)
    if screen.belongs(handle, center):
        screen.mouse.moveTo(*center)
        screen.mouse.scroll(-18)
        nap(0.4)
    clicked = False
    last_screen = None
    scan = []
    seen_dates = set()
    expected = deadline(today, 1, holidays)
    for _ in range(8):
        left, top, right, bottom = screen.win.GetWindowRect(handle)
        scale = 2 if max(right-left, bottom-top) <= 1250 else 1
        area = screen.ocr(handle, scale=scale, window_label='네이트온 마감시트전달 대화방 창',
                          all_monitors=True)
        area = (area[0], area[1], regroup_ocr_rows(area[2], scale))
        import json
        (ROOT/'네이트온_인식기록.json').write_text(
            json.dumps({'label':label,'scale':scale,'origin':area[:2],'rows':area[2]},
                       ensure_ascii=False,indent=2),encoding='utf-8')
        signature = [(row['text'], row['y']) for row in area[2]]
        if signature == last_screen:
            break
        last_screen = signature
        _, _, lines = area
        scan.extend(row['text'] for row in lines
                    if any(token in compact(row['text']).casefold() for token in ('저장', '마감', 'xls', '용량')))
        eligible_rows = []
        for row in lines:
            match = re.search(r'마감[^\d]{0,16}(\d{4})(?!\d)', compact(row['text']))
            if attachment_label_visible(row['text'], label) and match:
                seen_dates.add(match[1])
                if match[1] != expected.strftime('%m%d'):
                    continue
            eligible_rows.append(row)
        eligible_area = (*area[:2], eligible_rows)
        for point in find_closing_save_points(screen, handle, eligible_area, label, scale,
                                             (left, top, right, bottom)):
            screen.require_foreground(handle)
            if not screen.belongs(handle, point):
                raise ValueError('네이트온 첨부파일 영역이 가려졌습니다.')
            before = {folder: snapshot(folder) for folder in folders}
            screen.mouse.click(*point)
            clicked = True
            path = wait_nate_save(screen, handle, folders, before,
                                  lambda name: closing_matches(name, label, today, holidays=holidays), label)
            if path:
                return str(path)
        left, top, right, bottom = screen.win.GetWindowRect(handle)
        point = ((left+right)//2, (top+bottom)//2)
        screen.require_foreground(handle)
        if not screen.belongs(handle, point):
            break
        screen.mouse.moveTo(*point)
        screen.mouse.scroll(3)
        nap(0.4)
    if clicked:
        locations = '\n'.join(map(str, folders))
        raise ValueError(f'{expected:%Y-%m-%d} {label} 파일이 저장 폴더에서 확인되지 않았습니다.\n'
                         f'자료 받기 설정의 네이트온 기본 저장 폴더를 확인하세요.\n{locations}')
    if seen_dates and expected.strftime('%m%d') not in seen_dates:
        found = ', '.join(sorted(seen_dates, reverse=True))
        raise ValueError(f'{expected:%Y-%m-%d} {label} 마감 첨부파일을 찾지 못했습니다.\n'
                         f'대화창에서 확인한 {label} 마감일은 {found}입니다.\n'
                         '작성일과 그 전날의 마감 첨부파일을 확인하세요.')
    detected = ' / '.join(dict.fromkeys(scan))[:240] or '(첨부파일 관련 글자 없음)'
    raise ValueError(f'네이트온에서 {label} 첨부파일의 저장 버튼을 연결하지 못했습니다.\n'
                     f'화면에서 읽은 글자: {detected}')


def download_daily(config, today, line, second, progress, *, holidays=()):
    screen = WindowsScreen()
    configured = config.get('nate_downloads')
    defaults = [known_folder('Downloads'), Path.home()/'Documents'/'NATEON 받은 파일',
                Path.home()/'Documents'/'NateOn', Path.home()/'Documents'/'네이트온 받은 파일']
    folders = list(dict.fromkeys(p.resolve() for p in
                                 ([Path(configured)] if configured else defaults) if p.is_dir()))
    if not folders:
        raise ValueError('자료 받기 설정에서 네이트온 기본 저장 폴더를 지정하세요.')
    if config.get('erp_mode') == 'coordinates':
        paths = download_erp(screen, config, today, line, progress)
    else:
        from erp_uia import download_erp_uia
        folder = Path(config.get('downloads') or known_folder('Downloads'))
        if not folder.is_dir():
            raise ValueError(f'Edge 다운로드 폴더를 찾지 못했습니다: {folder}\n자료 받기 설정에서 Edge 다운로드 폴더를 확인하세요.')
        paths = download_erp_uia(config, today, line, progress, filename_matches=erp_matches,
                                 snapshot=snapshot, wait_file=wait_file, folder=folder)
    handle = None
    jobs = [('closing_other', '이세놀행'), ('closing_direct', second)]
    if second == '세테':
        jobs.reverse()
    stage = '마감파일 확인'
    started = time.monotonic()
    try:
        for key, label in jobs:
            existing = [folder / name for folder in folders for name, info in snapshot(folder).items()
                        if info[0] and closing_matches(name, label, today, holidays=holidays)]
            if existing:
                # 이미 받아둔 파일이 있으면(같은 파일이 여러 개여도) 가장 최근 것을 씁니다.
                newest = max(existing, key=lambda path: path.stat().st_mtime)
                progress(f'네이트온 · {label} 마감파일은 이미 받아둔 파일 사용: {newest.name}')
                paths[key] = str(newest)
                continue
            if handle is None:
                stage = f'{ROOM} 대화창 열기'
                progress(f'네이트온 · {ROOM} 대화창 여는 중')
                handle = open_closing_room(screen)
            stage = f'{label} 마감파일 받기'
            progress(f'네이트온 · {label} 마감파일 받는 중')
            paths[key] = download_closing(screen, handle, label, today, folders, holidays=holidays)
    except Stopped as exc:
        exc.paths = {key: str(value) for key, value in paths.items()}
        raise
    except Exception as exc:
        import traceback
        detail = traceback.format_exc()
        message = str(exc) or type(exc).__name__
        folder = write_nate_diagnostics(screen, stage, message, detail, folders, time.monotonic()-started)
        text = (f'ERP 자료 2개는 받았지만 네이트온 단계({stage})에서 멈췄습니다.\n\n{message}')
        if folder:
            text += (f'\n\n진단 자료를 저장했습니다: {folder}\n'
                     '이 폴더를 압축해서 보내주시면 원인을 바로 확인할 수 있습니다.')
        text += '\n\n급하면 네이트온에서 마감파일 2개를 직접 저장한 뒤 다시 자료 받기를 누르세요. 받아둔 파일을 그대로 씁니다.'
        error = PartialDownload(text)
        error.paths = {key: str(value) for key, value in paths.items()}
        raise error from exc
    return paths, handle is None or close_closing_room(screen, handle)


class PartialDownload(ValueError):
    paths = {}


def write_nate_diagnostics(screen, stage, message, detail, folders, elapsed):
    import json
    from datetime import datetime
    folder = ROOT / '진단' / f'NATE_{datetime.now():%Y%m%d_%H%M%S}'
    try:
        folder.mkdir(parents=True, exist_ok=True)
        notes = [f'단계: {stage}', f'경과: {elapsed:.0f}초', f'오류: {message}', '',
                 '확인한 저장 폴더:'] + [f'  {item}' for item in folders] + ['', detail]
        (folder / '요약.txt').write_text('\n'.join(notes), encoding='utf-8')
        record = ROOT / '네이트온_인식기록.json'
        if record.exists():
            shutil.copy2(record, folder / record.name)
        rows = []
        try:
            import win32gui, win32process
            def collect(handle, _):
                if win32gui.IsWindowVisible(handle) and win32gui.GetWindowText(handle):
                    _, pid = win32process.GetWindowThreadProcessId(handle)
                    rows.append(f'{win32gui.GetWindowText(handle)!r}  class={win32gui.GetClassName(handle)}  '
                                f'pid={pid}  rect={win32gui.GetWindowRect(handle)}')
            win32gui.EnumWindows(collect, None)
            rows.append('')
            rows.append('네이트온으로 인식한 창: ' + ', '.join(
                repr(win32gui.GetWindowText(handle)) for handle in screen.nate_list_windows()))
            rows.append(f'{ROOM} 제목 창: ' + ', '.join(
                repr(win32gui.GetWindowText(handle)) for handle in screen.windows(ROOM)))
        except Exception as exc:
            rows.append(f'창 목록 읽기 실패: {exc}')
        (folder / '창목록.txt').write_text('\n'.join(rows), encoding='utf-8')
        try:
            from PIL import ImageGrab
            ImageGrab.grab(all_screens=True).save(folder / '전체화면.png')
        except Exception as exc:
            (folder / '화면캡처_실패.txt').write_text(str(exc), encoding='utf-8')
        try:
            from erp_uia import dump_tree
            from pywinauto import Desktop
            for index, window in enumerate(Desktop(backend='uia').windows(), 1):
                title = window.window_text()
                if ROOM in title or '네이트온' in title or 'nateon' in title.casefold():
                    (folder / f'네이트온창{index}_구조.txt').write_text(dump_tree(window, limit=1500), encoding='utf-8')
        except Exception:
            pass
        return folder
    except Exception:
        return None
