"""BatchOps: local batch sales-data consolidation and exception reporting."""
from __future__ import annotations
import argparse, csv, hashlib, json, re, sys, tempfile
from collections import Counter, defaultdict
from datetime import datetime, date
from decimal import Decimal, InvalidOperation
from pathlib import Path
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.chart import BarChart, Reference
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo

VERSION = "1.0"
REQUIRED = ('order_id','date','product','region','quantity','unit_price','currency')
ALIASES = {'order_id':['order_id','order number','order no','order id','bestellnummer'],
'date':['date','order date','datum'],'product':['product','item','artikel','produkt'],
'region':['region','market','country','land'],'quantity':['quantity','qty','menge'],
'unit_price':['unit_price','unit price','price','stückpreis','preis'],
'currency':['currency','ccy','währung']}
CURRENCIES = {'EUR','USD','GBP','CHF','CAD','AUD','JPY','CNY','TRY','EGP'}
def norm(v): return re.sub(r'[\s_-]+',' ',str(v or '').strip().casefold())
def safe(v):
    return "'" + v if isinstance(v,str) and v.lstrip().startswith(('=','+','-','@')) else v
def rows(path):
    if path.suffix.lower()=='.csv':
        with path.open(encoding='utf-8-sig',newline='') as f:
            sample=f.read(4096); f.seek(0)
            try: dialect=csv.Sniffer().sniff(sample,delimiters=',;\t')
            except csv.Error: dialect=csv.excel
            for r in csv.reader(f,dialect): yield 'CSV',r
    elif path.suffix.lower()=='.xlsx':
        wb=load_workbook(path,read_only=True,data_only=True)
        try:
            for sheet in wb:
                if sheet.sheet_state!='visible': continue
                for r in sheet.iter_rows(values_only=True): yield sheet.title,list(r)
        finally: wb.close()
    else: raise ValueError('Unsupported file type')
def convert(row,m):
    v={k:row[i] if i<len(row) else None for k,i in m.items()}
    for k in REQUIRED:
        if v[k] is None or str(v[k]).strip()=='': raise ValueError('Missing '+k)
    oid=str(v['order_id']).strip().upper()
    d=v['date']
    if isinstance(d,datetime): d=d.date()
    elif not isinstance(d,date):
        raw=str(d).strip()
        for fmt in ('%Y-%m-%d','%d.%m.%Y','%Y/%m/%d'):
            try: d=datetime.strptime(raw,fmt).date();break
            except ValueError: continue
        else: raise ValueError('Invalid or ambiguous date; use YYYY-MM-DD or DD.MM.YYYY')
    try:
        q=Decimal(str(v['quantity']).strip()); price=Decimal(str(v['unit_price']).strip())
        if not(q.is_finite() and price.is_finite() and q==q.to_integral_value() and 0<q<=1000000 and 0<=price<=1000000000): raise ValueError()
    except (ValueError,InvalidOperation): raise ValueError('Invalid quantity or unit price')
    c=str(v['currency']).strip().upper()
    if c not in CURRENCIES: raise ValueError('Unknown currency')
    if price.as_tuple().exponent < -4: raise ValueError('Unit price precision exceeds 4 decimals')
    p=str(v['product']).strip(); region=str(v['region']).strip().title()
    return (oid,d,p,region,int(q),price,c,(q*price).quantize(Decimal('0.01')))
def run(inputs):
    accepted=[]; rejected=[]; files=[]; seen={}; conflicts=set(); raw_count=0
    for path in sorted({p.resolve() for p in inputs},key=str):
        if not path.is_file(): raise ValueError(f'Input file missing: {path.name}')
        if path.stat().st_size>30_000_000: raise ValueError(f'File exceeds 30 MB: {path.name}')
        n=0; headers={}; rownums=Counter()
        digest=hashlib.sha256(path.read_bytes()).hexdigest()
        try:
            for sheet,row in rows(path):
                rownums[sheet]+=1; line=rownums[sheet]
                if not any(x is not None and str(x).strip() for x in row): continue
                if sheet not in headers:
                    headers[sheet]={}
                    for key,alias in ALIASES.items():
                        hits=[i for i,x in enumerate(row) if norm(x) in {norm(y) for y in alias}]
                        if len(hits)!=1:
                            headers[sheet]=None; rejected.append([path.name,sheet,line,'Header error: '+key,'',' | '.join(str(x) for x in row)]);break
                        headers[sheet][key]=hits[0]
                    continue
                n+=1;raw_count+=1
                source=[path.name,sheet,line]
                if headers[sheet] is None: rejected.append(source+['Unmapped header','',' | '.join(str(x) for x in row)]);continue
                try: rec=convert(row,headers[sheet])
                except ValueError as ex: rejected.append(source+[str(ex),'',' | '.join(str(x) for x in row)]);continue
                oid=rec[0]
                if oid in seen:
                    prev=seen[oid]
                    if prev[0]==rec: reason='Exact duplicate'
                    else: reason='Conflicting duplicate — review both records'; conflicts.add(oid)
                    rejected.append(source+[reason,oid,' | '.join(str(x) for x in row)]);continue
                seen[oid]=(rec,source);accepted.append((rec,source))
            if not headers: rejected.append([path.name,'',0,'Empty file','',''])
        except Exception as e:
            # Do not silently include data from partially unreadable files.
            raise RuntimeError(f'Could not read {path.name}: {e}') from e
        files.append([path.name,digest,n])
    clean=[]
    for rec,src in accepted:
        if rec[0] in conflicts: rejected.append(src+['Conflicting original — excluded pending review',rec[0],' | '.join(map(str,rec))])
        else: clean.append(rec+tuple(src))
    return clean,rejected,files,raw_count
def write_csv(path,heads,records):
    with path.open('w',encoding='utf-8-sig',newline='') as f:
        w=csv.writer(f);w.writerow(heads);w.writerows([[safe(x) for x in r] for r in records])
def sheet(wb,name,heads,records):
    ws=wb.create_sheet(name);ws.append(heads)
    for r in records:
        ws.append([float(x) if isinstance(x,Decimal) else safe(x) for x in r])
    ws.freeze_panes='A2';ws.auto_filter.ref=ws.dimensions
    for c in ws[1]: c.fill=PatternFill('solid',fgColor='18304B');c.font=Font(color='FFFFFF',bold=True);c.alignment=Alignment(vertical='center')
    ws.row_dimensions[1].height=30
    for col in ws.columns:
        letter=col[0].column_letter
        ws.column_dimensions[letter].width=min(52,max(13,max(len(str(c.value or '')) for c in col)+3))
    for ri in range(2,ws.max_row+1):
        if ri%2==0:
            for c in ws[ri]:c.fill=PatternFill('solid',fgColor='EDF5F9')
    return ws
def export(out,clean,rejected,files,raw_count):
    out.mkdir(parents=True,exist_ok=False)
    headers=['Order ID','Date','Product','Region','Quantity','Unit price','Currency','Sales','Source file','Sheet','Row']
    exceptions=['Source file','Sheet','Row','Reason','Order ID','Original values']
    write_csv(out/'clean-orders.csv',headers,clean);write_csv(out/'exceptions.csv',exceptions,rejected)
    grouped=defaultdict(lambda:[0,0,Decimal(0)])
    for oid,d,p,reg,q,unit,c,total,*src in clean:
        a=grouped[(c,reg)];a[0]+=1;a[1]+=q;a[2]+=total
    summary=[[c,reg,*vals] for (c,reg),vals in sorted(grouped.items())]
    totals=defaultdict(Decimal)
    for r in clean:totals[r[6]]+=r[7]
    wb=Workbook();wb.remove(wb.active)
    cover=wb.create_sheet('Summary')
    cover.sheet_view.showGridLines=False
    cover.merge_cells('A1:F1');cover['A1']='BATCHOPS  /  SALES CONSOLIDATION';cover['A1'].font=Font(size=18,bold=True,color='FFFFFF');cover['A1'].fill=PatternFill('solid',fgColor='18304B');cover.row_dimensions[1].height=38
    cover.append(['Run summary','Value']);cover.append(['Source files',len(files)]);cover.append(['Input data rows',raw_count]);cover.append(['Accepted unique orders',len(clean)]);cover.append(['Exception entries',len(rejected)]);cover.append(['Coverage','Separate currency totals; no conversion'])
    cover.append([]);cover.append(['Currency','Region','Orders','Units','Sales'])
    for r in summary:cover.append([float(x) if isinstance(x,Decimal) else x for x in r])
    for row in [2,9]:
        for c in cover[row]:c.fill=PatternFill('solid',fgColor='147D83');c.font=Font(color='FFFFFF',bold=True)
    for r in range(10,10+len(summary)):cover.cell(r,5).number_format='#,##0.00;[Red](#,##0.00)'
    for i,w in enumerate([26,23,14,14,22,17],1):cover.column_dimensions[get_column_letter(i)].width=w
    cover.freeze_panes='A10'
    # Separate charts per currency to prevent mixing money units.
    if summary:
        for i,c in enumerate(sorted(totals)):
            indices=[10+j for j,row in enumerate(summary) if row[0]==c]
            chart=BarChart();chart.type='bar';chart.title=f'Sales by region · {c}';chart.y_axis.title='Region';chart.x_axis.title=c
            chart.add_data(Reference(cover,min_col=5,min_row=indices[0],max_row=indices[-1]),titles_from_data=False);chart.set_categories(Reference(cover,min_col=2,min_row=indices[0],max_row=indices[-1]));chart.legend=None;chart.height=6;chart.width=13
            cover.add_chart(chart,'G'+str(3+i*13))
    detail=sheet(wb,'Clean orders',headers,clean)
    for row in detail.iter_rows(min_row=2):
        row[1].number_format='yyyy-mm-dd';row[5].number_format='#,##0.0000';row[7].number_format='#,##0.00'
    sheet(wb,'Exceptions',exceptions,rejected);sheet(wb,'Input audit',['Source file','SHA-256','Data rows'],files)
    wb.save(out/'batchops-report.xlsx')
    manifest={'version':VERSION,'source_files':len(files),'input_rows':raw_count,'accepted_orders':len(clean),'exception_entries':len(rejected),'sales_by_currency':{k:str(v) for k,v in sorted(totals.items())},'source_hashes':files}
    (out/'run-manifest.json').write_text(json.dumps(manifest,indent=2),encoding='utf-8')
    return manifest
def main(argv=None):
    p=argparse.ArgumentParser(description='BatchOps | local CSV/XLSX consolidation. Original files are never modified.')
    p.add_argument('inputs',nargs='+',type=Path,help='CSV/XLSX files or input folders')
    p.add_argument('-o','--output',required=True,type=Path,help='New output directory (must not exist)')
    args=p.parse_args(argv)
    try:
        if args.output.exists():raise ValueError('Output directory already exists; choose a new folder')
        inputs=[]
        for path in args.inputs: inputs.extend(x for x in path.glob('*') if x.suffix.lower() in ['.csv','.xlsx']) if path.is_dir() else inputs.append(path)
        if not inputs:raise ValueError('No CSV/XLSX source files found')
        clean,rejected,files,count=run(inputs);m=export(args.output,clean,rejected,files,count)
        print('\nBATCHOPS  /  DATA WORKFLOW COMPLETE\n'+'─'*50)
        print(f"Sources        {m['source_files']:>6}\nInput rows     {m['input_rows']:>6}\nAccepted       {m['accepted_orders']:>6}\nExceptions     {m['exception_entries']:>6}")
        print('\nSales totals (currencies tracked separately)')
        for k,v in m['sales_by_currency'].items():print(f'  {k} {Decimal(v):>15,.2f}')
        print('\nOutput: '+str(args.output)+'\nExcel report • cleaned CSV • exceptions CSV • audit manifest')
        return 0
    except Exception as e: print('ERROR: '+str(e),file=sys.stderr);return 1
if __name__=='__main__':raise SystemExit(main())
