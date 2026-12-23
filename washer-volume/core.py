"""세탁기 물동 집계 규칙. Excel 조작과 분리하여 검증한다."""
import math
import re
from decimal import Decimal

DEFAULT_EXCLUDED_PARTS = (
    '6850EC3006V', 'EAD60852867', 'EAD62468222', 'EAD62468225',
    'EAD64587803', 'EAD60852813', 'EAD60852814', 'EAD60852841',
)

def number_format(value):
    """정수는 소수점 없이, 소수는 실제 자릿수만 표시한다."""
    digits = max(0, -Decimal(str(round(float(value), 8))).normalize().as_tuple().exponent)
    return '#,##0' + ('.' + '0' * digits if digits else '')

def part(value):
    return str(value or '').strip().upper()

def number(value):
    if value is None or str(value).strip() == '':
        return 0.0
    text = str(value).strip().replace(',', '')
    result = float(text)
    if not math.isfinite(result):
        raise ValueError('유효하지 않은 숫자: ' + text)
    return result

def missing(value):
    return value is None or (isinstance(value, str) and not value.strip())

def rate(value):
    if isinstance(value, str) and value.strip().endswith('%'):
        return number(value.strip()[:-1]) / 100
    return number(value)

def valid_part(p):
    return bool(re.search(r'[A-Z]', p) and re.search(r'\d', p))

def reference_rates(reference):
    references = {}
    for row in reference:
        p, value = part(row[0]), row[3]  # 마감시트에서 정리한 품번과 비율
        if not valid_part(p) or missing(value):
            continue
        try:
            ratio = rate(value)
        except ValueError:
            continue
        if ratio >= 0:
            references.setdefault(p, set()).add(ratio)
    return references

def enrich_model(raw, models, reference, overrides, excluded_parts=None):
    """Return the MODEL rows to use, cells to write, and exceptions to report."""
    excluded = {part(p) for p in (DEFAULT_EXCLUDED_PARTS if excluded_parts is None else excluded_parts)}
    fixed = {part(p): rate(v) for p, v in overrides.items()}
    model_rows = [list(row) for row in models]
    model_index = {}
    for i, row in enumerate(model_rows):
        model_index.setdefault(part(row[0]), []).append(i)
    references = reference_rates(reference)
    changes, warnings = [], []
    for p in dict.fromkeys(part(row[1]) for row in raw):
        if not valid_part(p) or p in excluded:
            continue
        positions = model_index.get(p, [])
        if any(not missing(model_rows[i][3]) for i in positions):
            continue
        candidates = {fixed[p]} if p in fixed else references.get(p, set())
        if len(candidates) != 1:
            reason = '참조 파일에 비율 없음' if not candidates else f'참조 파일에 서로 다른 비율 {sorted(candidates)}'
            warnings.append(f'{p}: {reason}. MODEL 미반영.')
            continue
        ratio = next(iter(candidates))
        if not positions:
            changes.append((len(model_rows) + 2, p, ratio, True))
            model_rows.append([p, None, None, ratio, None, None, None])
        else:
            for i in positions:
                model_rows[i][3] = ratio
                changes.append((i + 2, p, ratio, False))
    return model_rows, changes, warnings

def fill_model_details(raw, models, original_models, changes, excluded):
    """신규 행 및 기존 A/D 등록 행의 빈 항목만 채운다."""
    skip = {part(v) for v in (DEFAULT_EXCLUDED_PARTS if excluded is None else excluded)}
    weekly = {}
    for row in raw:
        weekly.setdefault(part(row[1]), []).append(row)
    edits, warnings = [], []
    for idx, row in enumerate(models, 2):
        p = part(row[0])
        if p not in weekly or p in skip or not valid_part(p):
            continue
        if not any(missing(row[k]) for k in (1, 2, 4, 5, 6)):
            continue
        prefix = p[:-2]
        family = [r for r in original_models if prefix and part(r[0]) != p
                  and part(r[0]).startswith(prefix)]
        for col, source, key in ((1, family, 1), (2, family, 2),
                                 (4, weekly[p], 14), (5, weekly[p], 16),
                                 (6, weekly[p], 17)):
            if not missing(row[col]):
                continue
            values = list(dict.fromkeys(r[key] for r in source if not missing(r[key])))
            if len(values) == 1:
                row[col] = values[0]
                edits.append((idx, 'ABCDEFG'[col], values[0]))
            elif values or col in (1, 2):
                warnings.append(f"{p}: MODEL {'ABCDEFG'[col]}열 참조값 {'불일치' if values else '없음'}. 공란 유지.")
    return edits, warnings

def build_rows(raw, models, overrides, excluded_parts=None):
    totals = {}
    warnings = []
    excluded = {part(p) for p in (DEFAULT_EXCLUDED_PARTS if excluded_parts is None else excluded_parts)}
    removed = set()
    for index, row in enumerate(raw, 3):
        p = part(row[1])
        if not p:
            continue
        if p in excluded:
            removed.add(p)
            continue
        if not valid_part(p):
            warnings.append(f'원본 {index}행 제외: 품번이 아닌 값 {p}')
            continue
        qty = totals.setdefault(p, [0.0, 0.0, 0.0])
        for j in range(3):
            try:
                qty[j] += number(row[j + 2])
            except ValueError:
                raise ValueError(f'Week_Plan_List {index}행 {"CDE"[j]}열 수량 확인: {row[j+2]}')
    lookup = {}
    for row in models:
        p = part(row[0])
        if p:
            lookup.setdefault(p, []).append(list(row[1:7]))
    overrides = {part(p): number(v) for p, v in overrides.items()}
    result = []
    for p, qty in totals.items():
        hits = lookup.get(p, [])
        info = []
        if not hits:
            warnings.append(f'{p}: MODEL에 없음. 미등록 기준정보와 비율 적용 물동은 0으로 표시.')
        for j, name in enumerate(('MODEL', '품명', '발주비율', 'Product Biz', 'Project', 'Size')):
            if j == 2 and p in overrides:
                info.append(overrides[p])
                continue
            unique = []
            for hit in hits:
                v = hit[j]
                if missing(v):
                    continue
                if j == 2:
                    if missing(v):
                        continue
                    v = rate(v)
                if v not in unique:
                    unique.append(v)
            if len(unique) > 1:
                info.append(None)
                warnings.append(f'{p}: {name} 중복 값 {unique}. 해당 항목은 0으로 표시.')
            else:
                info.append(unique[0] if unique else None)
        row = [p, info[0], info[1], info[2], *qty, None, None, None, None, *info[3:], None]
        result.append([0 if v is None or (isinstance(v, str) and not v.strip()) else v for v in row])
    if removed:
        warnings.append('작성 제외 품번: ' + ', '.join(sorted(removed)))
    if not result:
        raise ValueError('제외 품번을 뺀 후 작성할 품번이 없습니다. 원본은 변경하지 않았습니다.')
    return result, warnings

def formulas(count):
    weighted = []
    comparison = []
    for r in range(2, count + 2):
        weighted.append(tuple(f'={c}{r}*D{r}' for c in 'EFG'))
        comparison.append((f'=IFERROR(I{r}/H{r},0)',))
    return tuple(weighted), tuple(comparison)


def rate_differences(raw, models, reference, overrides, excluded=None):
    """Compare only unambiguous registered rates used by this plan."""
    skip = {part(p) for p in (DEFAULT_EXCLUDED_PARTS if excluded is None else excluded)}
    skip.update(part(p) for p in overrides)
    active = {part(row[1]) for row in raw} - skip
    refs = reference_rates(reference)
    current = {}
    for row in models:
        p = part(row[0])
        if p in active and not missing(row[3]):
            current.setdefault(p, set()).add(rate(row[3]))
    differences = {}
    for p, values in current.items():
        if len(values) == 1 and len(refs.get(p, ())) == 1:
            old, new = next(iter(values)), next(iter(refs[p]))
            if not math.isclose(old, new, abs_tol=1e-12):
                differences[p] = (old, new)
    return differences


def apply_selected(models, differences, selected):
    changes = []
    for idx, row in enumerate(models, 2):
        p = part(row[0])
        if p in selected and p in differences and not missing(row[3]):
            row[3] = differences[p][1]
            changes.append((idx, p, row[3], False))
    return changes
