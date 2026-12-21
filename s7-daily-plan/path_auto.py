"""Bounded daily file discovery; no workbook opening or disk-wide scanning."""
import os
import re
from datetime import date, datetime
from pathlib import Path

EXTENSIONS={'.xls','.xlsx','.xlsm'}

PLAN_NAME = re.compile(r'^(\d{2})(\d{2})-?(s[27])(?:$|[_ (])', re.I)

def clean(value):
    value=str(value or '').strip().strip('\"')
    if not value:return ''
    return os.path.normpath(os.path.expandvars(os.path.expanduser(value)))

def file_date(path, reference):
    name=Path(path).stem
    m=re.search(r'(?<!\d)(20\d{6})(?!\d)',name)
    if m:
        try:return datetime.strptime(m[1],'%Y%m%d').date()
        except ValueError:return None
    m=PLAN_NAME.match(name)
    if not m:return None
    candidates=[]
    for year in (reference.year-1,reference.year,reference.year+1):
        try:candidates.append(date(year,int(m[1]),int(m[2])))
        except ValueError:pass
    return min(candidates,key=lambda d:abs((d-reference).days)) if candidates else None

def inventory_filename(path, today, *, require_dfz=False):
    path = Path(path)
    if path.suffix.lower() not in EXTENSIONS or file_date(path, today) != today:
        return False
    suffix = r'[,，_+ -]+STK_DFZ'
    if not require_dfz:
        suffix = rf'(?:{suffix})?'
    return bool(re.fullmatch(r'PLAN_LIST\(\d{8}\)S2[,，_+ -]*S7' + suffix
                             + r'(?:\s*\(\d+\))?', path.stem, re.I))


def known_folder(name):
    fallback=Path.home()/name
    if os.name=='nt':
        try:
            import winreg
            keyname='Desktop' if name=='Desktop' else '{374DE290-123F-4565-9164-39C4925E467B}'
            with winreg.OpenKey(winreg.HKEY_CURRENT_USER,r'Software\Microsoft\Windows\CurrentVersion\Explorer\User Shell Folders') as key:
                return Path(clean(winreg.QueryValueEx(key,keyname)[0]))
        except OSError:pass
    return fallback

def files_in(directories):
    seen=set()
    for rank,folder in enumerate(directories):
        if not folder:continue
        folder=Path(folder)
        identity=os.path.normcase(str(folder.absolute()))
        if identity in seen:continue
        seen.add(identity)
        try:
            for p in folder.iterdir():
                if not p.name.startswith('~$') and p.suffix.lower() in EXTENSIONS and p.is_file():
                    yield p,rank
        except OSError:continue

def discover(root, settings, today, downloads=None, desktop=None, *, line="S7", closing="직거래"):
    root=Path(root)
    downloads=Path(downloads) if downloads else known_folder('Downloads')
    desktop=Path(desktop) if desktop else known_folder('Desktop')
    def saved_parent(key):
        value=clean(settings.get(key))
        return Path(value).parent if value else None
    output=clean(settings.get('output')) or str(root/'결과')
    runs = []
    for base in dict.fromkeys((desktop/'S7_Automation', root)):
        day_folder = base/'받은자료'/today.isoformat()
        try:
            runs.extend(p for p in day_folder.iterdir() if p.is_dir() and p.name.startswith(f'{line}_{closing}_'))
        except OSError:
            continue
    current_dirs=[saved_parent('current'),downloads,root.parent,root]
    previous_dirs=[downloads,saved_parent('previous'),desktop/'필수파일'/'s7계획서',root.parent,Path(output),root/'결과',root]
    def pick(directories,kind, *, mixed_lines=False, equal_rank=False):
        candidates=[]
        for p,rank in files_in(directories):
            d=file_date(p,today)
            if kind=='current':
                valid=d==today and re.fullmatch(r'PLAN_LIST\(20\d{6}\)'+re.escape(line)+r'(?:\s*\(\d+\))?',p.stem,re.I)
            else:
                match=PLAN_NAME.match(p.stem)
                valid=d and 0<(today-d).days<=90 and match and (mixed_lines or match[3].upper()==line.upper())
            if valid:
                try:candidates.append((d, not mixed_lines or match[3].upper()==line.upper(), 0 if equal_rank else -rank,p.stat().st_mtime_ns,str(p)))
                except OSError:pass
        return max(candidates)[-1] if candidates else ''
    ratio=clean(settings.get('ratio'))
    if not ratio or not Path(ratio).is_file():ratio=str(root/'발주비율.xls')
    return {'current':pick([downloads],'current') or pick(runs,'current',equal_rank=True) or pick(current_dirs,'current'),'previous':pick([desktop/today.strftime('%m%d')],'previous',mixed_lines=True) or pick(previous_dirs,'previous'),'ratio':ratio,'output':output}


def discover_sources(root,settings,today,downloads=None,*,holidays=()):
    from source_inputs import closing_date
    from core import deadline
    closing_day=deadline(today,1,holidays)
    root=Path(root)
    downloads=Path(downloads) if downloads else known_folder('Downloads')

    folders=[Path(clean(v)).parent for k,v in settings.items() if k in ('closing_direct','closing_other') and v]
    folders += [Path.home()/'Documents'/'네이트온 받은 파일',downloads,root/'입력',root.parent,root]
    candidates=[]
    for p,rank in files_in(folders):
        if '마감' in p.stem and closing_date(p,today)==closing_day:
            candidates.append((rank,str(p)))
    paths=[p for _,p in sorted(candidates)]
    found={k:paths[i] if i<len(paths) else '' for i,k in enumerate(('closing_direct','closing_other'))}
    inventory=[]
    saved=clean(settings.get('inventory'))
    runs = (root/'받은자료'/today.isoformat()).glob('*')
    for p,rank in files_in([downloads, Path(saved).parent if saved else None, *runs, root/'입력', root.parent, root]):
        if inventory_filename(p, today):
            try:
                stat=p.stat()
            except OSError:
                continue
            if not stat.st_size:
                continue
            inventory.append((not inventory_filename(p, today, require_dfz=True),
                              rank != 0, -stat.st_mtime_ns, rank, str(p)))
    found['inventory']=min(inventory)[-1] if inventory else ''
    return found


def discover_receipt(settings,today,downloads=None):
    saved=clean(settings.get('receipt'))
    folders=[Path(saved).parent if saved else None,downloads or known_folder('Downloads')]
    candidates=[]
    for path,rank in files_in(folders):
        if not re.fullmatch(r'Stk_In_List(?:\s*\(\d+\)|_\d+)?\.xlsx?',path.name,re.I):
            continue
        try:
            modified=path.stat().st_mtime_ns
        except OSError:
            continue
        if datetime.fromtimestamp(modified/1e9).date()==today:
            candidates.append((modified,-rank,str(path)))
    return max(candidates)[2] if candidates else ''
