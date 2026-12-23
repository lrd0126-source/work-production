from core import part, valid_part, rate, missing, reference_rates


def normalize(value):
    return ''.join(part(value).split())


def extract_rates(table):
    for index, row in enumerate(table[:10]):
        names = [normalize(v) for v in row]
        parts = [i for i,v in enumerate(names) if v in ('P/NO','P/N','PNO','P/NO.','품번')]
        ratios = [i for i,v in enumerate(names) if v in ('발주비율','발주비율(%)')]
        if len(parts) == len(ratios) == 1:
            break
    else:
        raise ValueError('첫 10행에서 품번(P/NO)과 발주비율 열을 확인할 수 없습니다.')
    rows = []
    for row in table[index+1:]:
        p, value = part(row[parts[0]]), row[ratios[0]]
        if not valid_part(p) or missing(value) or isinstance(value, bool):
            continue
        try:
            if str(value).strip() == '%':
                continue
            ratio = rate(value)
        except ValueError:
            continue
        if ratio >= 0:
            rows.append((p, None, None, ratio))
    return rows


def read_closings(excel, paths, raw, log):
    active = {part(r[1]) for r in raw}
    rows, warnings = [], []
    for path in paths:
        book = None
        try:
            book = excel.Workbooks.Open(str(path), UpdateLinks=0, ReadOnly=True,
                                        IgnoreReadOnlyRecommended=True, Password='')
            sheets = [s for s in book.Worksheets if normalize(s.Name) == '발주비율']
            if len(sheets) != 1:
                raise ValueError('발주비율 시트를 찾을 수 없습니다.')
            used = sheets[0].UsedRange
            if used.Rows.Count * used.Columns.Count > 2000000 or used.Columns.Count < 2:
                raise ValueError('발주비율 시트의 사용 범위를 확인하세요.')
            matched = [r for r in extract_rates(used.Value2) if r[0] in active]
            rows.extend(matched)
            log(f'{path.name} · 원본 계획서와 일치하는 품번 {len(set(r[0] for r in matched))}개')
        except Exception as exc:
            warnings.append(f'{path.name} 미반영: {exc}')
        finally:
            if book is not None:
                book.Close(SaveChanges=False)
    if not rows:
        raise ValueError('마감시트에서 원본 계획서와 일치하는 발주비율을 찾지 못했습니다.\n'+'\n'.join(warnings[:4]))
    for p, values in reference_rates(rows).items():
        if len(values) > 1:
            warnings.append(f'{p}: 마감시트 비율 충돌 {sorted(values)}. 자동 변경하지 않습니다.')
    return rows, warnings
