"""Windows desktop Excel adapter. All source workbooks are read-only."""
import csv
import io
import os
from datetime import datetime
from pathlib import Path
from core import build, key, number, cell, closing_key

def color(hexvalue):
    h=hexvalue.lstrip('#')
    r,g,b=(int(h[i:i+2],16) for i in (0,2,4))
    return r+g*256+b*65536

def matrix(sheet):
    used=sheet.UsedRange
    # Explicit A1 origin: some used ranges begin after A1.
    nr=used.Row+used.Rows.Count-1
    nc=used.Column+used.Columns.Count-1
    if nr>150000 or nc>150:
        raise ValueError(f'{sheet.Name}: 사용 범위가 비정상적으로 큽니다. 불필요한 끝 행/열 서식을 정리하세요.')
    values=sheet.Range(sheet.Cells(1,1),sheet.Cells(nr,nc)).Value2
    if nr==nc==1:
        return [[values]]
    return [list(r) for r in values]

def find_sheet(book, kind):
    for sheet in book.Worksheets:
        if kind=='raw' and key(sheet.Cells(1,1).Value2)=='LVL' and key(sheet.Cells(1,6).Value2)=='P/NO':
            return sheet
        if kind=='previous' and key(sheet.Cells(1,5).Value2) in ('P/NO','P/N'):
            return sheet
    raise ValueError(f'{book.Name}: {"원본 PLAN_LIST" if kind=="raw" else "전날 계획"} 시트를 찾지 못했습니다.')

def rates_csv(path):
    data=Path(path).read_bytes()
    encodings=('utf-16',) if data.startswith((b'\xff\xfe',b'\xfe\xff')) else ('utf-8-sig','cp949')
    for encoding in encodings:
        try:
            contents=data.decode(encoding)
            break
        except UnicodeDecodeError:
            continue
    else:
        raise ValueError('발주비율 CSV의 문자 인코딩을 읽을 수 없습니다. Excel에서 CSV UTF-8 형식으로 다시 저장하세요.')
    rates={}
    with io.StringIO(contents,newline='') as f:
        reader=csv.DictReader(f)
        reader.fieldnames=[h.strip().lstrip('\ufeff') for h in (reader.fieldnames or [])]
        if not {'P/NO','발주비율'}.issubset(reader.fieldnames):
            raise ValueError('발주비율 CSV의 첫 행에 P/NO, 발주비율 열이 필요합니다.')
        for r in reader:
            pn=key(r.get('P/NO'));v=str(r.get('발주비율','')).strip()
            if not pn or pn in rates:
                continue
            try:
                rates[pn]=float(v[:-1])/100 if v.endswith('%') else float(v)
            except ValueError:
                raise ValueError(f'발주비율 CSV의 {pn} 값이 숫자가 아닙니다: {v}')
    if not rates:
        raise ValueError('발주비율 CSV에 품번과 비율 데이터가 없습니다.')
    return rates

def rates_table(data):
    for row_index,row in enumerate(data[:10]):
        headers=[str(v or '').strip().upper().replace(' ','') for v in row]
        pn_col=next((i for i,h in enumerate(headers) if h in ('P/NO','P/N','품번')),None)
        rate_col=next((i for i,h in enumerate(headers) if h in ('발주비율','비율')),None)
        if pn_col is None or rate_col is None:
            continue
        rates={}
        for line,r in enumerate(data[row_index+1:],row_index+2):
            pn=key(cell(r,pn_col))
            if not pn or pn in rates:
                continue
            v=cell(r,rate_col)
            try:
                value=str(v).strip()
                rate=float(value[:-1])/100 if value.endswith('%') else float(value)
                import math
                if not math.isfinite(rate) or rate<0:
                    raise ValueError()
            except (TypeError,ValueError):
                raise ValueError(f'발주비율 {line}행 {pn}: 비율을 숫자로 입력하세요 (예: 1, 0.5, 50%). 현재 값: {v}')
            rates[pn]=rate
        if not rates:
            raise ValueError('발주비율 표에 데이터가 없습니다.')
        return rates
    return None

def run(current_path, previous_path, ratio_path, output_dir, today, previous_date, holidays, mode, overrides, progress, sources=None):
    if mode=='external' and not sources:
        raise ValueError('마감자료와 오늘 재고 PLAN_LIST를 선택하세요.')
    import pythoncom
    import win32com.client
    pythoncom.CoInitialize()
    app=None;opened=[];dest=None;temp=None
    try:
        progress('Excel을 별도로 열고 원본을 읽는 중…')
        app=win32com.client.DispatchEx('Excel.Application')
        app.Visible=False;app.DisplayAlerts=False;app.ScreenUpdating=False
        app.EnableEvents=False;app.AskToUpdateLinks=False;app.AutomationSecurity=3
        def open_book(path):
            b=app.Workbooks.Open(str(Path(path).resolve()),UpdateLinks=0,ReadOnly=True,IgnoreReadOnlyRecommended=True)
            opened.append(b)
            return b
        current=open_book(current_path);previous=open_book(previous_path)
        raw_sheet=find_sheet(current,'raw');prev_sheet=find_sheet(previous,'previous')
        raw=matrix(raw_sheet);prev=matrix(prev_sheet)
        names={str(s.Name).lower():s for s in current.Worksheets}
        delivered={};source_label=''
        embedded=all(x in names for x in ('sheet1','sheet2'))
        if sources:
            from source_inputs import validate_sources, select_table, delivered_from_tables, stocks_from_table
            closing_day=validate_sources(sources,today)
            progress('마감자료와 오늘 재고자료를 자동 취합하는 중…')
            tables=[]
            for name in ('closing_direct','closing_other'):
                if not sources.get(name):continue
                book=open_book(sources[name])
                tables.append((Path(sources[name]).name,select_table(book,'closing',matrix)))
            delivered=delivered_from_tables(tables)
            stocks=stocks_from_table(select_table(open_book(sources['inventory']),'inventory',matrix))
            source_label=f'별도 마감자료 ({closing_day.isoformat()}) + 오늘 재고자료 자동 취합'
        else:
            if mode=='embedded' or mode=='auto' and embedded:
                if not embedded:
                    raise ValueError('오늘 원본에 Sheet1과 Sheet2가 모두 필요합니다. 또는 W열 기준을 전날 계획으로 바꾸세요.')
                for name in ('sheet1','sheet2'):
                    data=matrix(names[name])
                    if len(data[0])<11 or '제번' not in str(cell(data[0],1)):
                        raise ValueError(f'{name}: B열이 P/NO&제번인 마감자료인지 확인하세요.')
                    for r in data[1:]:
                        k=closing_key(cell(r,1));v=cell(r,10)
                        if k and number(v):
                            delivered[k]=delivered.get(k,0)+v
                source_label='오늘 Sheet1+Sheet2 마감자료'
            else:
                for r in prev[1:]:
                    k=closing_key(cell(r,21)) or closing_key(cell(r,1))+closing_key(cell(r,4))
                    v=cell(r,22)
                    if k and number(v):
                        if k in delivered and delivered[k]!=v:
                            raise ValueError(f'전날 W열 중복 KEY 값이 다릅니다: {k}. 마감자료 사용이 필요합니다.')
                        delivered[k]=v
                source_label='전날 계획 V/W열 (오늘 추가 납품분은 별도 확인)'
            if 'sheet3' not in names:
                raise ValueError('오늘 원본에 재고자료 Sheet3이 없습니다. B열=P/NO, Q열=총재고 자료를 넣어주세요.')
            inventory=matrix(names['sheet3'])
            if key(cell(inventory[0],1)) not in ('P/NO','P/N') or '재고' not in str(cell(inventory[0],16)):
                raise ValueError('Sheet3의 B1=P/NO, Q1=총재고를 확인하세요.')
            stocks={}
            for r in inventory[2:]:
                pn=key(cell(r,1));v=cell(r,16)
                if pn and pn not in stocks:
                    if v is None:
                        stocks[pn]=0
                    elif number(v):
                        stocks[pn]=v
        if str(ratio_path).lower().endswith('.csv'):
            rates=rates_csv(ratio_path)
        else:
            rb=open_book(ratio_path)
            matches=[]
            for sheet in rb.Worksheets:
                data=matrix(sheet)
                parsed=rates_table(data)
                if parsed is not None:
                    matches.append((sheet.Name,parsed))
            if not matches:
                raise ValueError('발주비율 파일의 첫 10행 안에 P/NO와 발주비율 제목을 넣어주세요. A/B열 또는 B/C열 모두 가능합니다.')
            if len(matches)>1:
                raise ValueError('발주비율 표가 여러 시트에 있습니다. 사용할 표 하나만 남겨주세요: '+', '.join(n for n,_ in matches))
            rates=matches[0][1]
        progress('품번별 재고 계산 및 전날 기록 배치 중…')
        result=build(raw,prev,rates,stocks,delivered,today,previous_date,holidays,overrides)
        result['issues'].insert(0,('전체','납품완료 기준',source_label))
        dest=app.Workbooks.Add(-4167)
        out=dest.Worksheets(1);out.Name='S7계획'
        app.Calculation=-4135
        n=len(result['rows'])+1
        values=[result['header']]+[r['v'] for r in result['rows']]
        for offset in range(0,len(values),2000):
            block=values[offset:offset+2000]
            out.Range(out.Cells(offset+1,1),out.Cells(offset+len(block),25)).Value2=tuple(tuple(r) for r in block)
        progress('계산식과 지정 서식 적용 중…')
        grid=out.Range(f'A1:Y{n}')
        grid.Font.Name='굴림';grid.Font.Size=9;grid.Font.Bold=False
        grid.Font.Color=color('000000');grid.Interior.Color=color('FFFFFF')
        grid.RowHeight=18;grid.VerticalAlignment=-4108
        # Keep the fresh workbook's native General format for I, X and headings.
        # Some Korean Excel installations reject NumberFormat='General'.
        # Format only numeric display columns instead of formatting all cells
        # and then trying to restore a locale-dependent General string.
        for address in (f'F2:H{n}',f'K2:T{n}',f'W2:W{n}'):
            out.Range(address).NumberFormat='#,##0;-#,##0;0'
        grid.WrapText=False
        for c in range(1,26):
            out.Columns(c).ColumnWidth=prev_sheet.Columns(c).ColumnWidth
        out.Columns('I:J').ColumnWidth=15
        out.Columns('V').ColumnWidth=9
        out.Columns('W:X').ColumnWidth=10
        out.Range(f'V1:V{n}').WrapText=True
        # Explicit original compact dotted style, including double J/K separator.
        for side in (7,8,9,10,11,12):
            border=grid.Borders(side);border.LineStyle=-4118;border.Weight=1;border.Color=0
        for side in (7,8,9,10):
            border=grid.Borders(side);border.LineStyle=1;border.Weight=-4138;border.Color=0
        out.Range(f'J1:J{n}').Borders(10).LineStyle=-4119
        header=out.Range('A1:Y1');header.RowHeight=120
        header.Interior.Color=color('D9D9D9');header.HorizontalAlignment=-4108
        out.Range('E1').HorizontalAlignment=-4108
        out.Range(f'E2:E{n}').HorizontalAlignment=-4131
        out.Range(f'I2:J{n}').Interior.Color=color('F2F2F2')
        out.Range(f'I2:K{n}').HorizontalAlignment=-4152
        out.Range(f'U2:U{n}').HorizontalAlignment=-4108
        try:
            dest.Windows(1).FreezePanes=False
            dest.Windows(1).DisplayGridlines=False
        except Exception:
            pass
        bounds={a:(a,b) for a,b,p in result['bounds']}
        formulas_g=[];formulas_h=[];formulas_v=[]
        for r in result['rows']:
            row=r['row'];pn=key(r['v'][4]);rate=r['rate']
            formulas_g.append(('=0' if r['extra'] else f'=ROUNDUP(F{row}*{rate:.15g},0)' if number(rate) else '=NA()',))
            if row in bounds:
                a,b=bounds[row]
                formulas_h.append((f'=X{row}+SUM(W{a}:W{b})+SUM(I{row})',))
                out.Range(f'A{row}:G{row}').Interior.Color=color('33CCCC')
            else:
                formulas_h.append((f'=H{row-1}+SUM(I{row})-IF(G{row-1}="",F{row-1},G{row-1})',))
            formulas_v.append((f'=B{row}&E{row}',))
            if pn not in stocks:
                out.Cells(row,24).Formula='=NA()'
        out.Range(f'G2:G{n}').Formula=tuple(formulas_g)
        out.Range(f'H2:H{n}').Formula=tuple(formulas_h)
        out.Range(f'V2:V{n}').Formula=tuple(formulas_v)
        for e in result['placements']:
            for c in (9,10,11):
                if c==11 and e['k'] is None:
                    continue
                source=prev_sheet.Cells(e['source'],c);target=out.Cells(e['row'],c)
                target.Font.Color=source.Font.Color
                fill=int(source.Interior.Color)
                if fill not in (color('FFFFFF'),color('C0C0C0'),color('F2F2F2')) and source.Interior.Pattern!=-4142:
                    target.Interior.Color=fill
            if e.get('review'):
                target=out.Cells(e['row'],25)
                target.Value2=str(target.Value2 or '')+' 선행일확인'
                target.Interior.Color=color('FFCC99')
        # Same-row G comparison, including first row (latest postprocessing rule).
        fc=out.Range(f'H2:H{n}').FormatConditions.Add(Type=1,Operator=6,Formula1='=G2')
        fc.Interior.Color=color('FF0000')
        fc=out.Range(f'W2:W{n}').FormatConditions.Add(Type=1,Operator=5,Formula1='=0')
        fc.Interior.Color=color('FFFF00')
        out.PageSetup.Orientation=2
        out.PageSetup.PrintTitleRows='$1:$1'
        out.PageSetup.PrintArea=f'$A$1:$Y${n}'
        app.Calculation=-4105
        app.CalculateFull()
        calculated=out.Range(f'H2:H{n}').Value2
        for r,v in zip(result['rows'],calculated):
            expected=r['expected_h']
            if expected is not None and (not number(v[0]) or abs(expected-v[0])>1e-7):
                row = r['row']
                entry = r.get('entry') or {}
                h = out.Cells(row, 8)
                refs = (f"X{row}={out.Cells(row, 24).Text}" if row in bounds else
                        f"H{row-1}={out.Cells(row-1, 8).Text}, G{row-1}={out.Cells(row-1, 7).Text}")
                raise ValueError(f"재고 검산 불일치: H{row}={h.Text}, 예상 {expected}, 품번 {r['v'][4]}\n"
                                 f"수식: {h.Formula}\n{refs}, I{row}={r['v'][8]!r}\n"
                                 f"오늘 원본 행: {r.get('source')}, 전날 이관 행: {entry.get('source')}")
        output_dir=Path(output_dir);output_dir.mkdir(parents=True,exist_ok=True)
        stem=today.strftime('%m%d')+'s7'
        target=output_dir/(stem+'.xlsx')
        if target.exists():
            target=output_dir/(stem+'_'+datetime.now().strftime('%H%M%S_%f')+'.xlsx')
        temp=output_dir/('~s7_'+datetime.now().strftime('%H%M%S_%f')+'.xlsx')
        progress('검산 완료. 결과와 확인 목록 저장 중…')
        dest.SaveAs(str(temp.resolve()),FileFormat=51)
        dest.Close(SaveChanges=False);dest=None
        os.replace(temp,target);temp=None
        report=target.with_name(target.stem+'_확인목록.csv')
        with report.open('w',encoding='utf-8-sig',newline='') as f:
            writer=csv.writer(f);writer.writerow(['구분','P/NO','전날행','결과행','수량','납품/메모','입고일','내용'])
            for pn,kind,desc in result['issues']:
                writer.writerow([kind,pn,'','','','','',desc])
            for status,entries in [('이관',result['placements']),('지난 입고 제외',result['excluded'])]:
                for e in entries:
                    # Avoid Excel interpreting user memo strings as formulas in CSV.
                    def safe(x):
                        return "'"+x if isinstance(x,str) and x.startswith(('=','+','-','@')) else x
                    writer.writerow([e.get('excluded_reason',status),e['pn'],e['source'],e.get('row',''),e['q'],safe(e['memo']),str(e['arrival'] or ''),e.get('review','')])
        return target,report,result
    finally:
        if dest is not None:
            try:dest.Close(SaveChanges=False)
            except Exception:pass
        for b in reversed(opened):
            try:b.Close(SaveChanges=False)
            except Exception:pass
        if app is not None:
            try:app.Quit()
            except Exception:pass
        if temp and Path(temp).exists():
            try:Path(temp).unlink()
            except OSError:pass
        pythoncom.CoUninitialize()
