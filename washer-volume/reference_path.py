import datetime as dt
import json
import os
import re
from pathlib import Path

INPUTS = Path(os.getenv('LOCALAPPDATA') or Path.home()) / 'WasherPlan' / 'inputs.json'
CLOSING_FOLDER_KEY = '네이트온받은파일'


def load_inputs():
    try:
        data = json.loads(INPUTS.read_text(encoding='utf-8'))
        if isinstance(data, dict):
            return {k: v for k, v in data.items() if isinstance(v, str)}
    except (OSError, ValueError):
        pass
    return {}


def save_inputs(**paths):
    INPUTS.parent.mkdir(parents=True, exist_ok=True)
    INPUTS.write_text(json.dumps(paths, ensure_ascii=False, indent=2), encoding='utf-8')


def _docs_dirs():
    """'문서' 폴더 후보 (윈도우 기본 / OneDrive로 옮겨진 경우 / 영문 이름)"""
    home = os.path.expanduser("~")
    out = []
    if os.name == "nt":
        try:
            import ctypes
            buf = ctypes.create_unicode_buffer(1024)
            if ctypes.windll.shell32.SHGetFolderPathW(None, 5, None, 0, buf) == 0 and buf.value:  # 5 = 내 문서
                out.append(buf.value)
        except Exception:
            pass
    for sub in ("Documents", "문서"):
        out.append(os.path.join(home, sub))
    try:
        for n in os.listdir(home):
            if n.lower().startswith("onedrive"):
                for sub in ("Documents", "문서"):
                    out.append(os.path.join(home, n, sub))
    except OSError:
        pass
    res = []
    for d in out:
        if d and os.path.isdir(d) and os.path.normcase(os.path.abspath(d)) not in [os.path.normcase(x) for x in res]:
            res.append(os.path.abspath(d))
    return res


def find_closing_dir(configured=None):
    """마감시트가 들어오는 폴더: 설정에 있으면 그것, 없으면 문서\\네이트온 받은 파일 자동 찾기"""
    if configured and os.path.isdir(configured):
        return os.path.abspath(configured)
    for base in _docs_dirs():
        try:
            names = os.listdir(base)
        except OSError:
            continue
        for n in names:
            if re.sub(r"\s+", "", n) == CLOSING_FOLDER_KEY and os.path.isdir(os.path.join(base, n)):
                return os.path.join(base, n)
    return None


def _mk_date(ref, m, d, y=None):
    try:
        if y is not None:
            return dt.date(y, m, d)
        x = dt.date(ref.year, m, d)
        if x > ref + dt.timedelta(days=3):     # 1월에 12월 파일을 읽는 경우
            x = dt.date(ref.year - 1, m, d)
        return x
    except ValueError:
        return None


def closing_date_from_name(name, ref):
    """파일 이름 속 날짜 → (date, 날짜 글자 위치). 1211 / (1211) / 20261211 / 12월11일 / 12.11 모두 인식"""
    stem = os.path.splitext(os.path.basename(name))[0]
    for pat, kind in ((r"(?<!\d)(20\d{2})[.\-_/]?(\d{2})[.\-_/]?(\d{2})(?!\d)", "ymd"),
                      (r"(?<!\d)(\d{1,2})\s*월\s*(\d{1,2})\s*일?", "md"),
                      (r"(?<!\d)(\d{1,2})[./\-](\d{1,2})(?!\d)", "md"),
                      (r"(?<!\d)(\d{2})(\d{2})(?!\d)", "md")):
        for m in reversed(list(re.finditer(pat, stem))):
            g = [int(x) for x in m.groups()]
            d = _mk_date(ref, g[1], g[2], g[0]) if kind == "ymd" else _mk_date(ref, g[0], g[1])
            if d:
                return d, stem[:m.start()] + stem[m.end():]
    return None, stem


def _stem_key(s):
    return re.sub(r"[\s_\-\(\)\[\]\.]+", "", s).upper()


def closing_files(folder, today=None):
    today = today or dt.date.today()
    latest = {}
    for path in Path(folder).iterdir():
        if path.name.startswith('~$') or path.suffix.lower() not in ('.xls', '.xlsx', '.xlsm'):
            continue
        if '마감' not in path.stem or not path.is_file():
            continue
        day, label = closing_date_from_name(path.name, today)
        if day is None or not 0 <= (today-day).days <= 14:
            continue
        key = _stem_key(re.sub(r'\s*\(\d{1,2}\)\s*$', '', label))
        candidate = (day, path.stat().st_mtime_ns, path)
        if key not in latest or candidate > latest[key]:
            latest[key] = candidate
    return [latest[k][2] for k in sorted(latest)]


def startup_paths(template, saved):
    """Prefer the two standard Downloads paths over previously saved selections."""
    downloads = Path.home() / 'Downloads'
    source = downloads / '세탁기물동_자동작성' / template.name
    if not source.is_file():
        previous = Path(saved.get('source', ''))
        source = previous if previous.is_file() else template

    plan = downloads / 'Week_Plan_List.xls'
    # Keep an unavailable saved path visible so a missing plan cannot silently
    # switch an existing workflow to the template's embedded data.
    return source, str(plan) if plan.is_file() else saved.get('plan', '')
