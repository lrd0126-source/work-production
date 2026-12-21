"""S7 planning rules. Pure Python; no network and no Excel dependency."""
from __future__ import annotations
from collections import defaultdict
from datetime import date, datetime, timedelta
from calendar import monthrange
from math import ceil
import re

D3 = set('6877ER3003V EAD63647052 EAD63647053 EAD65931801 EAD65931803 EAD66001108 EAD66049716 EAD63887510 EAD65926061'.split())

def key(value):
    return str(value or '').strip().upper()

def closing_key(value):
    # Excel concatenation renders whole numeric cells without a decimal suffix.
    if isinstance(value, float) and value.is_integer():
        value = int(value)
    return re.sub(r'[\s\u200b\ufeff]+', '', str(value if value is not None else '')).upper()


def number(value):
    return isinstance(value, (float, int)) and not isinstance(value, bool) and value > -2_000_000_000

def cell(row, index):
    return row[index] if index < len(row) and row[index] != '' else None

def production_date(value):
    if isinstance(value, (date, datetime)):
        return value.date() if isinstance(value, datetime) else value
    match = re.match(r'(\d{4})(\d{2})(\d{2})', str(value or '').strip())
    if match:
        try:
            return date(*map(int, match.groups()))
        except ValueError:
            pass
    return None

def arrival_date(value, previous_date):
    """Day-only dates resolve to the closest valid month to the source plan date."""
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    if isinstance(value, str):
        for fmt in ('%Y-%m-%d', '%Y/%m/%d', '%Y%m%d'):
            try:
                return datetime.strptime(value.strip(), fmt).date()
            except ValueError:
                pass
        m = re.fullmatch(r'(\d{1,2})[/-](\d{1,2})', value.strip())
        if m:
            options = []
            for y in (previous_date.year-1, previous_date.year, previous_date.year+1):
                try:
                    options.append(date(y, int(m[1]), int(m[2])))
                except ValueError:
                    pass
            return min(options, key=lambda d: (abs((d-previous_date).days), d < previous_date)) if options else None
    if number(value) and float(value).is_integer() and 1 <= value <= 31:
        options = []
        for offset in (-1, 0, 1):
            ym = previous_date.year * 12 + previous_date.month - 1 + offset
            y, m = divmod(ym, 12)
            if value <= monthrange(y, m+1)[1]:
                options.append(date(y, m+1, int(value)))
        return min(options, key=lambda d: (abs((d-previous_date).days), d < previous_date))
    return None

def deadline(day, days, holidays):
    while days:
        day -= timedelta(days=1)
        if day.weekday() < 5 and day not in holidays:
            days -= 1
    return day

def build(raw, previous, rates, stocks, delivered, today, previous_date, holidays, lead_overrides=None):
    if len(raw) < 3 or key(cell(raw[0], 0)) != 'LVL' or key(cell(raw[0], 5)) != 'P/NO':
        raise ValueError('오늘 원본은 후가공 전 PLAN_LIST여야 합니다. 첫 행 A=LVL, F=P/NO를 확인하세요.')
    if not previous or key(cell(previous[0], 4)) not in ('P/NO', 'P/N'):
        raise ValueError('전날 파일의 E1이 P/NO인 계획 시트를 찾지 못했습니다.')
    first_day=cell(raw[1],10)
    if number(first_day) and int(first_day)!=today.month*100+today.day:
        raise ValueError(f'원본 첫 날짜({first_day})와 작성일({today})이 다릅니다. 작성일을 확인하세요.')
    groups = defaultdict(list)
    records, excluded, issues = [], [], []
    deleted = 0
    header = ['LG','WORK ORDER','MODEL','SUFFIX','P/NO',"Q'ty",'비율','재고','생산','납품']
    header += [cell(raw[1], c) for c in range(10,20)] + ['LG',None,None,None,'비고']
    for source, row in enumerate(raw[2:], 3):
        if key(cell(row,0)) in ('GRAND TOTAL','TOTAL','합계','총계'):
            continue
        if cell(row,8) is not None:
            deleted += 1
            continue
        pn = key(cell(row,5))
        if not pn:
            continue
        q = cell(row,6)
        if not number(q):
            raise ValueError(f'원본 {source}행 Q’ty가 숫자가 아닙니다: {q}')
        v = [cell(row,c) for c in range(1,22)]
        v.insert(6,None)
        v = v[:21]+[None,None,None,v[21]]
        v[8] = v[9] = None
        v[21] = closing_key(v[1])+closing_key(v[4])
        v[22] = delivered.get(v[21],0)
        v[23] = stocks.get(pn)
        rate = rates.get(pn)
        product = round(q*rate,10) if number(rate) else None
        g = (ceil(product) if product>=0 else -ceil(-product)) if product is not None else None
        v[6] = g
        groups[pn].append({'v':v,'g':g,'source':source,'entry':None,'extra':False,'date':production_date(v[20]),'rate':rate})
    if delivered and groups and not any(row['v'][21] in delivered for rows in groups.values() for row in rows):
        issues.append(('전체','마감자료 일치 0건','원본 B열 제번 + E열 품번과 마감자료 B열의 결합 키를 확인하세요.'))
    for pn, rows in groups.items():
        rows.sort(key=lambda r: str(r['v'][20] or ''))
        if not number(rates.get(pn)):
            issues.append((pn,'발주비율 미등록','G/H #N/A 표시. 발주비율 파일에 등록 후 재실행'))
        if pn not in stocks:
            issues.append((pn,'재고 미등록','X/H #N/A 표시. Sheet3 재고 확인'))
    plans = defaultdict(list)
    for source, row in enumerate(previous[1:], 2):
        q, memo, k = (cell(row,c) for c in (8,9,10))
        if q is None and memo is None:
            continue
        pn = key(cell(row,4))
        if not pn:
            raise ValueError(f'전날 {source}행에 I/J 입력이 있지만 P/NO가 없습니다.')
        shipping = number(q) and q >= 0 and isinstance(memo,str) and memo.startswith(('서','베','필','한'))
        arrival = arrival_date(k, previous_date) if shipping else None
        e = {'source':source,'pn':pn,'q':q,'memo':memo,'k':k if shipping else None,'arrival':arrival}
        e['kind'] = 'negative' if number(q) and q < 0 else 'assembly' if isinstance(memo,str) and memo.startswith('조') else 'supply' if number(q) else 'memo'
        records.append(e)
        if shipping and k is not None and arrival is None:
            issues.append((pn,'입고일 해석 불가',f'전날 {source}행 K={k}; 날짜 확인'))
        if arrival and arrival < today:
            e['excluded_reason'] = '지난 입고 제외'
            excluded.append(e)
        elif e['kind'] == 'assembly' and pn not in groups:
            e['excluded_reason'] = '오늘 생산계획 없는 전날 조립 기록 제외'
            excluded.append(e)
        else:
            plans[pn].append(e)
    def extra(pn):
        v=[None]*25
        v[4]=pn;v[22]=0;v[23]=stocks.get(pn)
        return {'v':v,'g':0,'source':None,'entry':None,'extra':True,'date':None,'rate':rates.get(pn)}
    for pn in plans:
        if pn not in groups:
            groups[pn] = [extra(pn)]
            issues.append((pn,'오늘 ERP 계획 없음','전날 기록 보존용 행으로 추가'))
    inserted, placements = 0, []
    for pn in sorted(groups):
        rows=groups[pn]
        base=stocks.get(pn)
        if number(base):
            base += sum(r['v'][22] for r in rows)
        else:
            base=None
        def balance_at(index):
            if base is None:
                return None
            balance=base
            for j,r in enumerate(rows[:index+1]):
                if j:
                    g=rows[j-1]['g']
                    if g is None:
                        return None
                    balance-=g
                e=r['entry']
                if e and number(e['q']):
                    balance+=e['q']
            return balance
        def shortage(start=0):
            for i in range(start,len(rows)):
                b=balance_at(i)
                if not rows[i]['extra'] and b is not None and rows[i]['g'] is not None and b<rows[i]['g']:
                    return i
            return None
        def write_entry(r,e):
            r.setdefault('plan_original',tuple(r['v'][8:11]))
            r['v'][8:11]=r['plan_original']
            r['entry']=e
            if e is not None:
                r['v'][8],r['v'][9]=e['q'],e['memo']
                if e['kind'] not in ('negative','memo'):
                    r['v'][10]=e['k']
        def fits_earlier(e,r):
            return (e['kind'] in ('assembly','supply') and not e.get('review')
                    and (not e['arrival'] or e.get('surplus_record')
                         or (r['date'] and e['arrival']<=deadline(r['date'],lead,holidays))))
        def reclaim_space(e,index):
            # Repack an ordered chain into an earlier hole before adding a row.
            # Plan all moves first: a failed deadline check must change nothing.
            for hole in range(min(index,len(rows))-1,-1,-1):
                if rows[hole]['entry'] is not None:
                    continue
                destination=hole
                moves=[]
                for source in range(hole+1,min(index,len(rows))):
                    old=rows[source]['entry']
                    if old is None:
                        continue
                    if not fits_earlier(old,rows[destination]):
                        break
                    moves.append((source,destination,old))
                    destination=source
                else:
                    if fits_earlier(e,rows[destination]):
                        for source,target,old in moves:
                            write_entry(rows[target],old)
                            write_entry(rows[source],None)
                        return destination
            return None
        def put(e,index):
            nonlocal inserted
            floor=0
            if e['kind'] in ('assembly','supply'):
                floor=max((i+1 for i,r in enumerate(rows) if r['entry'] and r['entry']['kind'] in ('assembly','supply')),default=0)
            index=min(max(floor,index),len(rows))
            if index==len(rows) or rows[index]['entry'] is not None:
                # Prefer existing space, including a skipped separator row.
                # Dated arrivals must still meet the row's lead-time deadline.
                candidates=list(range(index,len(rows)))+list(range(index-1,floor-1,-1))
                for candidate in candidates:
                    r=rows[candidate]
                    if r['entry'] is not None:
                        continue
                    if e['arrival'] and not e.get('surplus_record') and (not r['date'] or e['arrival']>deadline(r['date'],lead,holidays)):
                        continue
                    index=candidate
                    break
            if index==len(rows) or rows[index]['entry'] is not None:
                reclaimed=reclaim_space(e,index)
                if reclaimed is not None:
                    index=reclaimed
            if index==len(rows) or rows[index]['entry'] is not None:
                rows.insert(index,extra(pn));inserted+=1
            r=rows[index]
            write_entry(r,e)
            placements.append(e)
            return index
        lead=int((lead_overrides or {}).get(pn,3 if pn in D3 else 2))
        entries=plans.get(pn,[])
        neg=[e for e in entries if e['kind']=='negative']
        pending=[e for e in entries if e['kind'] in ('assembly','supply')]
        memos=[e for e in entries if e['kind']=='memo']
        for i,e in enumerate(neg):
            put(e,i)
        pending.sort(key=lambda e:(e['arrival'] is None,e['arrival'] or date.max,e['source']))
        cursor=0
        preferred=0
        for _ in range(len(pending)):
            # When every production row is covered already, remaining arrivals
            # are records, not shortage remedies. Reserve room for memos too.
            covered=all(balance_at(i) is not None and r['g'] is not None and balance_at(i)>=r['g'] for i,r in enumerate(rows) if not r['extra']) and any(not r['extra'] for r in rows)
            if covered:
                remaining=pending+memos
                floor=max((i+1 for i,r in enumerate(rows) if r['entry']),default=0)
                available=[i for i in range(floor,len(rows)) if rows[i]['entry'] is None]
                slots=available[-len(remaining):]
                for j,record in enumerate(remaining):
                    record['surplus_record']=True
                    put(record,slots[j] if j<len(slots) else len(rows))
                pending=[];memos=[]
                break
            target=shortage(cursor)
            if target is None:
                target=max(cursor,min(max(preferred,len(rows)-2),max(0,len(rows)-len(pending))))
            e=pending[0]
            target_day=rows[target]['date'] if target<len(rows) else None
            if e['arrival'] and target_day and e['arrival']>deadline(target_day,lead,holidays):
                domestic=next((x for x in pending if x['kind']=='assembly'),None)
                if domestic:
                    e=domestic
            pending.remove(e)
            if e['arrival']:
                candidates=[i for i in range(target,len(rows)) if rows[i]['date'] and e['arrival']<=deadline(rows[i]['date'],lead,holidays)]
                if candidates:
                    target=candidates[0]
                else:
                    reclaimed=reclaim_space(e,len(rows))
                    if reclaimed is not None:
                        target=reclaimed
                    else:
                        target=len(rows)
                        issues.append((pn,'선행일 충족 행 없음',f"{e['memo']} / 입고 {e['arrival']}: 별도 보존행, 앞선 부족 해결로 계산하지 않음"))
                        e['review']='선행일확인'
            pos=put(e,target)
            b=balance_at(pos);g=rows[pos]['g']
            cursor=pos+1
            preferred=pos+(2 if b is not None and g is not None and b>=g else 1)
        if memos:
            placed=[i for i,r in enumerate(rows) if r['entry']]
            pos=placed[-1]+1 if placed else shortage()
            if pos is None:
                pos=max(0,len(rows)-2)
            for e in memos:
                pos=put(e,pos)+1
        for i,r in enumerate(rows):
            r['expected_h']=balance_at(i)
    flat=[];bounds=[]
    for pn in sorted(groups):
        start=len(flat)+2
        for r in groups[pn]:
            r['row']=len(flat)+2
            if r['entry']:
                r['entry']['row']=r['row']
            flat.append(r)
        bounds.append((start,len(flat)+1,pn))
    assert len(records)==len(placements)+len(excluded), '계획기록 대조 실패'
    assert len({e['source'] for e in placements+excluded})==len(records), '계획 중복 이관'
    return {'header':header,'rows':flat,'bounds':bounds,'placements':placements,'excluded':excluded,'issues':issues,'inserted':inserted,'deleted':deleted,'source_records':len(records)}
