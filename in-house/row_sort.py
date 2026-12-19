"""Range.Copy 없이 Excel의 원래 범위 안에서 정렬한다."""
from core import groups

def ranks_for(group, mapping):
    sources=[mapping.get(dst,dst) for dst in group]
    if sorted(sources)!=list(group):
        raise ValueError('정렬 매핑이 구역 내 일대일 대응이 아닙니다.')
    rank={src:i for i,src in enumerate(sources)}
    return tuple((rank[src],) for src in group)

def reorder(sheet, rows, ncols, mapping, log):
    helper=ncols+1
    if helper>sheet.Columns.Count:
        raise ValueError('정렬용 빈 열을 확보할 수 없습니다.')
    for group in groups(rows):
        if all(mapping.get(r,r)==r for r in group):continue
        first,last=group[0]+1,group[-1]+1
        band=sheet.Range(sheet.Cells(first,1),sheet.Cells(last,ncols))
        if band.MergeCells:
            raise ValueError(f'{first}~{last}행에 병합 셀이 있어 원본 보호를 위해 정렬을 중단했습니다.')
        formulas=band.FormulaR1C1
        heights={r:sheet.Rows(r+1).RowHeight for r in group}
        keys=sheet.Range(sheet.Cells(first,helper),sheet.Cells(last,helper))
        # UsedRange 바로 다음 열이므로 데이터가 없는지 추가 확인한다.
        if any(v[0] is not None for v in keys.Value2):
            raise ValueError('정렬용 열이 비어 있지 않습니다.')
        try:
            keys.Value2=ranks_for(group,mapping)
            log(f'구역 정렬: {first}~{last}행')
            area=sheet.Range(sheet.Cells(first,1),sheet.Cells(last,helper))
            area.Sort(Key1=keys,Order1=1,Header=2,Orientation=1)
            # 행의 상대 수식을 목적 위치 기준으로 복원한다.
            for dst in group:
                src=mapping.get(dst,dst)
                if dst==src:continue
                target=sheet.Range(sheet.Cells(dst+1,1),sheet.Cells(dst+1,ncols))
                target.FormulaR1C1=(tuple(formulas[src-group[0]]),)
                sheet.Rows(dst+1).RowHeight=heights[dst]
        except Exception as exc:
            raise RuntimeError(f'{first}~{last}행 정렬 중 오류: {exc}') from exc
        finally:
            keys.ClearContents()
