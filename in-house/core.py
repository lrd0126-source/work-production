"""Excel/GUI에 의존하지 않는 생산계획 규칙."""
import re
from datetime import date, datetime, timedelta
from collections import defaultdict, Counter

ERROR_NUMBERS = {-2146826288,-2146826281,-2146826273,-2146826265,-2146826259,-2146826252,-2146826246,-2146826245}
ERROR_TEXT = {'#N/A','#VALUE!','#REF!','#DIV/0!','#NUM!','#NAME?','#NULL!','#SPILL!','#CALC!'}
def error(v):
    return (isinstance(v,int) and v in ERROR_NUMBERS) or (isinstance(v,str) and v.strip() in ERROR_TEXT)
def number(v):
    return isinstance(v,(int,float)) and not isinstance(v,bool) and not error(v)
def part(v):
    return str(v or '').strip().upper()
def target_rows(rows):
    return [r for r,row in enumerate(rows) if r>=5 and re.fullmatch(r'[A-Z0-9]{8,}(?:-\d{1,2})?',part(row[3]))]
def calculate(rows, s2):
    bypart=defaultdict(list)
    for r,row in enumerate(s2[1:],1):
        if part(row[4]):bypart[part(row[4])].append(r)
    updates={}; audit=[]
    for r in target_rows(rows):
        row=rows[r]; key=part(row[3]); old=row[8]
        if error(old):
            audit.append((r,key,'오류 유지',old));continue
        note=part(row[9])
        if any(k in note for k in ('SVC','RX','마이컵')):
            updates[r]=9999;audit.append((r,key,'예외 9999',9999));continue
        match=re.fullmatch(r'(.+)-(\d{1,2})',key)
        if not match:
            audit.append((r,key,'매칭 불명확',old));continue
        pn,day=match.groups(); rr=bypart.get(pn,[]); incoming=[]
        for k in rr:
            qty,label=s2[k][8],str(s2[k][9] or '').strip()
            if number(qty) and label:
                dates=re.findall(r'(\d{1,2})\s*[-/.]\s*(\d{1,2})(?!\d)',label)
                incoming.append((k,qty,dates))
        found=[v for v in incoming if any(int(d)==int(day) for m,d in v[2])]
        if len(found)!=1 or not rr:
            audit.append((r,key,'매칭 불명확',old));continue
        # 오류 재고는 0으로 바꾸지 않고 기존 I열을 보존한다.
        if any(error(s2[k][22]) for k in rr) or error(s2[rr[0]][23]):
            audit.append((r,key,'S2 재고 오류',old));continue
        base=sum(s2[k][22] for k in rr if number(s2[k][22]))
        if number(s2[rr[0]][23]):base+=s2[rr[0]][23]
        value=base+sum(q for k,q,ds in incoming if k<found[0][0])
        updates[r]=value;audit.append((r,key,'재고 계산',value))
    return updates,audit
def groups(rows):
    result=[]
    for r in target_rows(rows):
        if not result or r!=result[-1][-1]+1:result.append([])
        result[-1].append(r)
    return result
def cumulative_shortage(row):
    if any(error(v) for v in row) or not number(row[8]):return float('inf')
    total=0
    for c in range(10,21):
        if number(row[c]):total+=row[c]
        if total>row[8]+1e-9:return c
    return float('inf')
def sort_mapping(rows, keys, fixed=()):
    fixed=set(fixed)|{r for r in target_rows(rows) if any(error(v) for v in rows[r])}
    mapping={}
    for group in groups(rows):
        movable=[r for r in group if r not in fixed]
        mapping.update(zip(movable,sorted(movable,key=lambda r:keys.get(r,float('inf')))))
        for r in group:
            if r in fixed:mapping[r]=r
    return mapping

def instruction_date(value):
    if isinstance(value,datetime):return value.date()
    if isinstance(value,date):return value
    if error(value):return None
    text=str(value or '').strip().split('.')[0]
    try:
        if re.fullmatch(r'\d{8}',text):return datetime.strptime(text,'%Y%m%d').date()
        if number(value) and 20000<value<100000:return date(1899,12,30)+timedelta(days=int(value))
    except (ValueError,OverflowError):pass
    return None

def completion_actions(rows, completion):
    """마지막 단계에서 최신 지시일을 대조해 삭제·잔량·확인사항을 반환한다."""
    index=defaultdict(list)
    for r,row in enumerate(completion[1:],1):
        pn=part(row[1]).split('-')[0];dt=instruction_date(row[3])
        if pn and dt:index[f'{pn}-{dt.day}'].append((dt,r,row[6]))
    delete=[];updates={};review=[];matched=[]
    for r in target_rows(rows):
        row=rows[r];key=part(row[3]);m=re.fullmatch(r'(.+)-(\d{1,2})',key)
        if not m:continue
        key=f'{m[1]}-{int(m[2])}';candidates=index.get(key,[])
        if not candidates:continue
        latest=max(v[0] for v in candidates);chosen=[v for v in candidates if v[0]==latest]
        if any(error(v) for v in row):review.append((r,key,'오류 행 유지'));continue
        if len(chosen)!=1:review.append((r,key,'최신 날짜에 여러 건: 완료량 확인 필요'));continue
        dt,source,done=chosen[0]
        if done is None or done=='':done=0
        if not number(row[5]) or not number(done) or done<0:review.append((r,key,'수량 확인 필요'));continue
        remaining=row[5]-done
        if remaining<0:review.append((r,key,'완료량이 F열보다 많음: 기존 값 유지'));continue
        matched.append((r,key,source,dt.isoformat(),row[5],done,remaining))
        if remaining==0:delete.append(r)
        elif remaining!=row[5]:updates[r]=remaining
    return delete,updates,review,matched
