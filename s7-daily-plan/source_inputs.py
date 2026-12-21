"""Read separate daily source tables without editing any input workbook."""
import math
import re
from datetime import date
from pathlib import Path
from core import key, cell, closing_key
from path_auto import file_date


def closing_date(path, reference):
    full=file_date(path,reference)
    if full:return full
    match=re.search(r'(?<!\d)(\d{2})(\d{2})\s*\)?(?:\s*\(\d+\))?$',Path(path).stem)
    if not match:return None
    candidates=[]
    for year in (reference.year-1,reference.year,reference.year+1):
        try:candidates.append(date(year,int(match[1]),int(match[2])))
        except ValueError:pass
    return min(candidates,key=lambda d:abs((d-reference).days)) if candidates else None


def validate_sources(paths,today):
    labels={'closing_direct':'마감자료 1','closing_other':'마감자료 2','inventory':'오늘 재고 PLAN_LIST'}
    for name,label in labels.items():
        if not paths.get(name) or not Path(paths[name]).is_file():
            raise ValueError(label+' 파일을 선택하세요.')
    names=[n for n in ('closing_direct','closing_other') if paths.get(n)]
    if len({Path(paths[n]).resolve() for n in names})!=len(names):
        raise ValueError('마감자료에 같은 파일을 중복 선택했습니다.')
    dates=[closing_date(paths[n],today) for n in names]
    if any(d is None or d>=today for d in dates):
        raise ValueError('마감 파일명에 작성일 이전 날짜를 넣어주세요. 예: 마감(1111).xls')
    if len(set(dates))!=1:raise ValueError('마감자료 날짜가 서로 다릅니다.')
    if file_date(paths['inventory'],today)!=today:
        raise ValueError('재고 PLAN_LIST 파일명 날짜가 작성일과 다릅니다.')
    return dates[0]


def numeric(value,where):
    if value is None or str(value).strip()=='':return 0
    try:
        if isinstance(value,bool):raise ValueError()
        result=float(str(value).replace(',','').strip())
        if not math.isfinite(result):raise ValueError()
        return result
    except (ValueError,TypeError):
        raise ValueError(f'{where}: 숫자를 읽을 수 없습니다 ({value}).')


def closing_table(data):
    return bool(data and '제번' in str(cell(data[0],1)) and str(cell(data[0],10)).strip() in ('납입수량','차이'))


def inventory_table(data):
    return bool(data and key(cell(data[0],1)) in ('P/NO','P/N') and '총재고' in str(cell(data[0],16)))


def delivered_from_tables(tables):
    result={}
    for label,data in tables:
        if not closing_table(data):raise ValueError(label+': B열=P/NO&제번, K열=납입수량 또는 차이인지 확인하세요.')
        for i,row in enumerate(data[1:],2):
            k=closing_key(cell(row,1))
            if not k:continue
            v=numeric(cell(row,10),f'{label} K{i}')
            result[k]=result.get(k,0)+v
    return result


def stocks_from_table(data):
    if not inventory_table(data):raise ValueError('재고자료 B1=P/NO, Q1=총재고를 확인하세요.')
    result={}
    for i,row in enumerate(data[2:],3):
        pn=key(cell(row,1))
        if pn and pn not in result:result[pn]=numeric(cell(row,16),f'재고자료 Q{i}')
    return result


def select_table(book,kind,matrix):
    check=closing_table if kind=='closing' else inventory_table
    matches=[]
    for sheet in book.Worksheets:
        # Inspect only the header before reading large sales worksheets.
        header=[sheet.Cells(1,c).Value2 for c in range(1,18)]
        if check([header]):matches.append(sheet)
    if len(matches)!=1:
        raise ValueError(f'{book.Name}: {kind} 자료 시트를 하나로 특정할 수 없습니다 ({len(matches)}개).')
    return matrix(matches[0])
