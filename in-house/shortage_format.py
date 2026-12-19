"""날짜 구간의 부족 표시를 최종 행 위치에 맞춰 재설정하고 검증한다."""
from core import target_rows, error, number, cumulative_shortage

def yellow(color):
    if not isinstance(color,(int,float)): return False
    n=int(color); r=n&255; g=(n>>8)&255; b=(n>>16)&255
    return r>=220 and g>=180 and b<=210 and min(r,g)-b>=25

def repair(sheet, rows, color=65535, skip=()):
    skip=set(skip)
    for r in target_rows(rows):
        if r in skip or any(error(v) for v in rows[r]) or not number(rows[r][8]): continue
        n=r+1
        band=sheet.Range(f'K{n}:U{n}')
        band.FormatConditions.Delete()
        if not any(number(v) and v<0 for v in rows[r][10:21]):
            # K는 시작 열 고정, 오른쪽 끝 K는 상대 참조: L에서 K:L, U에서 K:U.
            formula=f'=IFERROR(SUM($K{n}:K{n})>$I{n},FALSE)'
            try:
                rule=band.FormatConditions.Add(2,0,formula)
                rule.Interior.Color=color
            except Exception as exc:
                raise RuntimeError(f'{n}행 조건부 서식 설정 실패: {exc}') from exc
        else:
            # 음수 계획이 있는 행만 이전 최대 누적량을 유지하는 호환 경로.
            terms=[]
            for c in range(10,21):
                col=chr(65+c)
                terms.append(f'SUM($K{n}:${col}{n})')
                cell=sheet.Cells(n,c+1)
                formula='=IFERROR(MAX('+','.join(terms)+f')>$I{n},FALSE)'
                rule=cell.FormatConditions.Add(2,0,formula)
                rule.Interior.Color=color

def verify(sheet, rows, skip=()):
    skip=set(skip)
    for r in target_rows(rows):
        if r in skip or any(error(v) for v in rows[r]) or not number(rows[r][8]): continue
        start=cumulative_shortage(rows[r])
        for c in range(10,21):
            shown=yellow(sheet.Cells(r+1,c+1).DisplayFormat.Interior.Color)
            if shown != (c>=start):
                raise RuntimeError(f'{r+1}행 {chr(65+c)}열 노란색 연속 표시 검증 실패. 결과를 저장하지 않습니다.')
