"""Independent NCR validation. No previous validation workbook is read."""
import argparse, hashlib, math, platform, sys, traceback
from collections import Counter
from datetime import datetime, date
from statistics import median
from pathlib import Path
import openpyxl as xl
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule
from openpyxl.utils import get_column_letter

START, END = datetime(2018,1,1), datetime(2022,1,1)
MISSING = '(Missing)'
CLASS = 'NCR Classification,_x000D_\n\teB_Proposed_Disposition AS [Proposed_Disposition'
MAP = {'NCR Classification': CLASS}
DATES = ('Date Initiated','Required Close Out Date','Closed Out Date')
FIELDS = ['PTR Number','Date Initiated','Required Close Out Date','Closed Out Date','Days Late','Project Area','Site Area','Discipline','NCR Classification','Root Cause','Final_Disposition','Estimated_Cost_of_NCR','Status','Organisation','Subject']
HEAD = ['Validation ID','Master Sheet','Cell Reference','Data Field','Master Data Value','Recalculated Value','Difference','Rule / Formula','Script Status','Notes','Source Excel Row','Human Validation Status','Human Notes']
ABS, REL = 1e-8, 1e-10

def blank(v): return v is None or v == ''
def dt(v):
    if blank(v): return None
    if isinstance(v,datetime): return v
    if isinstance(v,date): return datetime.combine(v,datetime.min.time())
    if isinstance(v,str):
        try: return datetime.fromisoformat(v.strip())
        except ValueError: return None
    return None

def num(v):
    if blank(v) or isinstance(v,bool): return None
    try:
        n=float(v)
        return n if math.isfinite(n) else None
    except (ValueError,TypeError): return None

def normalize(k,v):
    if blank(v): return None
    if k in DATES: return dt(v) if dt(v) is not None else ('INVALID DATE',str(v))
    if k in ('Days Late','Estimated_Cost_of_NCR'): return num(v) if num(v) is not None else ('INVALID NUMBER',str(v))
    return v

def equal(a,b,tol=ABS):
    if isinstance(a,bool) or isinstance(b,bool): return type(a)==type(b) and a==b
    if isinstance(a,(float,int)) and isinstance(b,(float,int)): return math.isclose(a,b,abs_tol=tol,rel_tol=REL)
    return a==b

def sha(p):
    h=hashlib.sha256()
    with p.open('rb') as f:
        for chunk in iter(lambda:f.read(1024*1024),b''): h.update(chunk)
    return h.hexdigest()

def table(w,name,required):
    s=w[name]; it=s.values; headers=list(next(it));
    if len(set(headers))!=len(headers) or not set(required)<=set(headers): raise ValueError(f'{name}: schema mismatch; actual={headers}; required={required}')
    return headers,[(i,dict(zip(headers,r))) for i,r in enumerate(it,2) if any(not blank(v) for v in r)]

class Report:
    def __init__(self):
        self.w=xl.Workbook(); self.w.active.title='Summary'; self.n=0; self.count=Counter(); self.details=[]
    def sheet(self,name):
        if name not in self.w: self.w.create_sheet(name).append(HEAD)
        return self.w[name]
    def add(self,s,ms,cell,field,old,new,rule,status=None,note='',source=None,tol=ABS):
        if status is None: status='PASS' if equal(old,new,tol) else 'FAIL'
        if status=='FAIL' and not note: note='Master value differs from independent result.'
        self.n+=1; self.count[status]+=1
        diff=new-old if all(isinstance(v,(int,float)) and not isinstance(v,bool) for v in (old,new)) else None
        def safe(v):
            if isinstance(v,(tuple,list,dict)): v=str(v)
            if isinstance(v,str) and v.startswith('='): return "'"+v
            return v
        self.sheet(s).append([f'V{self.n:06}',ms,cell,field,safe(old),safe(new),diff,rule,status,note,source,None,None])
        if status!='PASS' or s in ('Raw_Check','Filter','KPI'): self.details.append(f'{status} {ms}!{cell} {field}: master={old!r}; recalculated={new!r}; rule={rule}; {note}')
    def save(self,path,metadata):
        s=self.w['Summary']; s.append(['Independent NCR validation','Value']);
        names=self.w.sheetnames[1:]
        for status in ['PASS','FAIL','NOT TESTED']:
            s.append([status,'='+ '+'.join(f'COUNTIF(\'{n}\'!I2:I{self.w[n].max_row},"{status}")' for n in names)])
        s.append(['Human Correct','='+ '+'.join(f'COUNTIF(\'{n}\'!L2:L{self.w[n].max_row},"Correct")' for n in names)])
        s.append(['Total checks','=SUM(B2:B4)']); s.append(['Note','PASS is a script result, not human approval.']);
        for k,v in metadata.items(): s.append([k,v])
        for k,v in self.count.items(): s.append(['Run snapshot '+k,v])
        for ws in self.w:
            ws.freeze_panes='E2' if ws!=s else 'A2'; ws.auto_filter.ref=ws.dimensions if ws!=s else 'A1:B1'
            for c in ws[1]: c.fill=PatternFill('solid',fgColor='17365D'); c.font=Font(color='FFFFFF',bold=True); c.alignment=Alignment(wrap_text=True)
            ws.row_dimensions[1].height=30
            widths=[15,24,20,33,37,37,15,55,18,55,20,24,40] if ws!=s else [35,100]
            for i,width in enumerate(widths,1): ws.column_dimensions[get_column_letter(i)].width=width
            if ws!=s:
                dv=DataValidation(type='list',formula1='"Correct,Partially Correct,Incorrect,Insufficient Evidence"',allow_blank=True); dv.showErrorMessage=True; dv.errorTitle='Invalid status'; dv.error='Select a listed status.'; ws.add_data_validation(dv); dv.add(f'L2:L{ws.max_row}')
                for col,states in [('I',{'PASS':'DCFCE7','FAIL':'FEE2E2','NOT TESTED':'E2E8F0'}),('L',{'Correct':'DCFCE7','Partially Correct':'FEF3C7','Incorrect':'FEE2E2','Insufficient Evidence':'E2E8F0'})]:
                    for st,color in states.items(): ws.conditional_formatting.add(f'{col}2:{col}{ws.max_row}',FormulaRule(formula=[f'{col}2="{st}"'],fill=PatternFill('solid',fgColor=color)))
                ws.sheet_format.defaultRowHeight=32
                if ws.title != 'Records':
                    for row in ws.iter_rows(min_row=2):
                        for c in row: c.alignment=Alignment(vertical='top',wrap_text=True)
        self.w.save(path)

def raw_checks(w,r):
    h,allrows=table(w,'NCR Data',['Type',CLASS]+FIELDS[:0]+[MAP.get(k,k) for k in FIELDS])
    # Explicit NCR type identifies records; non-NCR rows are reported, not silently dropped.
    rows=[(i,d) for i,d in allrows if d['Type']=='NCR']; excluded=[(i,d) for i,d in allrows if d['Type']!='NCR']
    def profile(field,value,rule,note='',status='NOT TESTED'):
        r.add('Raw_Check','NCR Data','',field,None,value,rule,status,note)
    profile('Record count',len(rows),'Count Type=NCR','Descriptive; no independent Master benchmark.')
    profile('Column count',len(h),'Count header fields','Schema read directly; required mapped columns present.','PASS')
    for i,d in excluded: profile(f'Excluded row {i}',str({k:v for k,v in d.items() if not blank(v)}),'Type is not NCR','Inspect non-record rows.')
    for k in h:
        vals=[d[k] for _,d in rows]; profile(k+' missing',sum(blank(v) for v in vals),'Count None or empty string',str(Counter(type(v).__name__ for v in vals)))
    dup=len(rows)-len(set(tuple(d[k] for k in h) for _,d in rows)); profile('Exact duplicate excess',dup,'All original fields; count beyond first','No records removed.','PASS' if dup==0 else 'FAIL')
    ids=Counter(d['PTR Number'] for _,d in rows if not blank(d['PTR Number'])); profile('Repeated PTR excess',sum(v-1 for v in ids.values()),'Count beyond first; preserve rows','Anonymised identifiers not unique.')
    for k in DATES:
        bad=[i for i,d in rows if not blank(d[k]) and dt(d[k]) is None]; profile(k+' invalid',len(bad),'Nonblank dates must parse; no guessing','Rows: '+str(bad[:100]),'FAIL' if bad else 'PASS')
    bad=[i for i,d in rows if dt(d[DATES[0]]) and dt(d[DATES[2]]) and dt(d[DATES[2]])<dt(d[DATES[0]])]; profile('Closure before initiation',len(bad),'Closed Out Date >= Date Initiated','Rows: '+str(bad[:100]),'FAIL' if bad else 'PASS')
    return h,rows

def closed(d):
    a,b=dt(d[DATES[0]]),dt(d[DATES[2]])
    return bool(a and b and a<=b<END)
def late(d):
    b,due=dt(d[DATES[2]]),dt(d[DATES[1]])
    return bool(closed(d) and due and b.date()>due.date())

def compare_records(w,raw,r):
    name='01_NCR_2018_2021'; headers,master=table(w,name,['Source Excel row']+FIELDS+['Closed by 2021-12-31','Late among closed']); lookup=dict(raw); seen=Counter()
    r.add('Filter',name,'','Filtered count',len(master),len(raw),'START <= Date Initiated < END')
    for i,m in master:
        key=m['Source Excel row']; seen[key]+=1
        if key not in lookup:
            r.add('Records',name,f'A{i}','Source row',key,None,'Source Excel row must be in filtered source','FAIL','Unexpected row',key); continue
        d=lookup[key]; expected={k:normalize(k,d[MAP.get(k,k)]) for k in FIELDS}; expected.update({'Closed by 2021-12-31':closed(d),'Late among closed':late(d) if closed(d) and dt(d[DATES[1]]) else None})
        mismatches=0
        for k,v in expected.items():
            a=normalize(k,m[k]); cell=f'{get_column_letter(headers.index(k)+1)}{i}'
            if not equal(a,v,0.005 if k=='Estimated_Cost_of_NCR' else ABS):
                mismatches+=1
                r.add('Records',name,cell,k,m[k],v,'Compare normalized field by original Excel row; late flag is blank when not applicable','FAIL',source=key,tol=0.005 if k=='Estimated_Cost_of_NCR' else ABS)
        r.add('Records',name,f'A{i}:R{i}','Matched fields',len(expected),len(expected)-mismatches,'15 source fields + 2 flags; late flag blank if not closed or no valid due date; mismatches listed separately',source=key)
    for key in lookup.keys()-seen.keys(): r.add('Filter',name,'','Missing source row',None,key,'Every filtered source row must appear','FAIL','Missing record',key)
    for key,n in seen.items():
        if n>1:r.add('Filter',name,'','Repeated source row',n,1,'Each original row appears exactly once','FAIL',source=key)
    r.add('Filter',name,'','Missing rows',0,len(lookup.keys()-seen.keys()),'Set difference')
    r.add('Filter',name,'','Unexpected rows',0,len(seen.keys()-lookup.keys()),'Set difference')
    r.add('Filter',name,'','Duplicate source-row excess',0,sum(n-1 for n in seen.values()),'Count beyond first')

def category(v): return MISSING if blank(v) else v

def compare_groups(w,r,name,out,key,counts,pareto=False):
    cols=[key,'Count']+(['Share','Cumulative share'] if pareto else []); _,rows=table(w,name,cols); seen=Counter(); total=sum(counts.values()); cumulative=0; prev=math.inf
    for i,d in rows:
        k=d[key]; seen[k]+=1; n=counts.get(k,0); cumulative+=n
        r.add(out,name,f'B{i}',str(k),d['Count'],n,'Count all filtered rows grouped by source field; blanks separate', 'FAIL' if k not in counts or seen[k]>1 else None, 'Unknown or repeated category' if k not in counts or seen[k]>1 else '')
        if pareto:
            r.add(out,name,f'C{i}',str(k)+' share',d['Share'],n/total if total else None,'Group count / all filtered rows')
            r.add(out,name,f'D{i}',str(k)+' cumulative',d['Cumulative share'],cumulative/total if total else None,'Running sum in displayed order / all filtered rows')
            r.add(out,name,f'B{i}',str(k)+' order',True,n<=prev,'Descending frequency; ties allowed');prev=n
    for k in counts.keys()-seen.keys():r.add(out,name,'',str(k),None,counts[k],'All categories represented','FAIL','Missing category')

def monthly(w,r,raw):
    counts=Counter(dt(d[DATES[0]]).strftime('%Y-%m') for _,d in raw); _,rows=table(w,'03_Monthly',['Month','NCR count']); seen=Counter()
    for i,d in rows:
        k=d['Month'];seen[k]+=1;r.add('Monthly','03_Monthly',f'B{i}',k,d['NCR count'],counts[k],'Count Date Initiated by calendar month','FAIL' if seen[k]>1 or k not in {f'{y}-{m:02}' for y in range(START.year,END.year) for m in range(1,13)} else None)
    for y in range(START.year,END.year):
        keys=[f'{y}-{m:02}' for m in range(1,13)]
        for k in keys:
            if k not in seen:r.add('Monthly','03_Monthly','',k,None,counts[k],'All calendar months included','FAIL','Missing month')
        r.add('Monthly','03_Monthly','',str(y),sum(d['NCR count'] for _,d in rows if str(d['Month']).startswith(str(y))),sum(counts[k] for k in keys),'Sum of monthly counts by year')

def kpis(w,r,raw,h):
    ds=[d for _,d in raw]; c=[d for d in ds if closed(d)]; eligible=[d for d in c if dt(d[DATES[1]])]; l=sum(late(d) for d in c); costs=[num(d['Estimated_Cost_of_NCR']) for d in ds]; vals={
      'Records':(len(ds),'Count filtered rows'), 'Closed by 2021-12-31':(len(c),'Initiated <= closure < 2022-01-01'), 'Not closed by 2021-12-31':(len(ds)-len(c),'Total minus valid closures'), 'Late among closed (calendar dates)':(l,'Closed by cutoff and closure calendar date > due calendar date'), 'Estimated NCR costs':(math.fsum(v for v in costs if v is not None),'Sum numeric estimates; missing not imputed; not actual cost'), 'Missing root cause':(sum(blank(d['Root Cause']) for d in ds),'Count blanks'), 'Repeated PTR occurrences beyond first':(sum(n-1 for n in Counter(d['PTR Number'] for d in ds if not blank(d['PTR Number'])).values()),'Count repeated identifiers beyond first'), 'Exact duplicate rows':(len(ds)-len(set(tuple(d[k] for k in h) for d in ds)),'All 26 source fields')}
    _,rows=table(w,'06_KPI',['Metric','Value']);seen=set()
    for i,d in rows:
        k=d['Metric'];seen.add(k)
        if k in vals:r.add('KPI','06_KPI',f'B{i}',k,d['Value'],vals[k][0],vals[k][1],tol=0.005 if k=='Estimated NCR costs' else ABS)
        else:r.add('KPI','06_KPI',f'B{i}',k,d['Value'],None,'Unsupported KPI','NOT TESTED','No independent rule defined')
    for k,(v,rule) in vals.items():
        if k not in seen:r.add('KPI','06_KPI','',k,None,v,rule,'NOT TESTED','Not present in Master')
    extra=[('Closure rate',len(c)/len(ds) if ds else None,'Closed / filtered rows'),('Late closure rate',l/len(eligible) if eligible else None,'Late / closed with valid due date'),('Median processing days',median((dt(d[DATES[2]]).date()-dt(d[DATES[0]]).date()).days for d in c) if c else None,'Median calendar days, closed by cutoff'),('Closed without valid due date',len(c)-len(eligible),'Exclude from late rate denominator'),('Missing or invalid cost',sum(v is None for v in costs),'Count nonnumeric or missing estimates')]
    for k,v,rule in extra:r.add('KPI','06_KPI','',k,None,v,rule,'NOT TESTED','Independent result; no matching Master KPI.')
    r.add('KPI','06_KPI','','Historical state certainty',None,None,'Closure date proxy; no reopen history or due-date history','NOT TESTED','Snapshot cannot establish historical field values or actual expenditure.')

def main():
    p=argparse.ArgumentParser(description=__doc__);p.add_argument('--raw',type=Path,required=True);p.add_argument('--master',type=Path,required=True);p.add_argument('--out',type=Path,default=Path('validation_output'));a=p.parse_args();a.out.mkdir(parents=True,exist_ok=True)
    output=a.out/'Crossrail_Quality_Validation.xlsx'; log=a.out/'validation_log.txt'; meta={'Python':platform.python_version(),'OpenPyXL':xl.__version__,'Raw file':str(a.raw),'Master file':str(a.master),'Raw SHA256':sha(a.raw),'Master SHA256':sha(a.master),'Script SHA256':sha(Path(__file__)),'Window':'2018-01-01 inclusive; 2022-01-01 exclusive','Run UTC':datetime.now(__import__('datetime').timezone.utc).isoformat()}
    if output.resolve() in (a.raw.resolve(),a.master.resolve()) or log.resolve() in (a.raw.resolve(),a.master.resolve()):raise ValueError('Output would overwrite input')
    r=Report()
    try:
        rw=xl.load_workbook(a.raw,read_only=True,data_only=True);mw=xl.load_workbook(a.master,read_only=True,data_only=True)
        h,rows=raw_checks(rw,r);raw=[(i,d) for i,d in rows if (t:=dt(d[DATES[0]])) and START<=t<END];compare_records(mw,raw,r);monthly(mw,r,raw)
        for name,out,key,field in [('02_Pareto','Pareto','Classification',CLASS),('04_Root_Cause','Root_Cause','Root Cause','Root Cause'),('05_Disposition','Disposition','Final disposition (source snapshot)','Final_Disposition')]:compare_groups(mw,r,name,out,key,Counter(category(d[field]) for _,d in raw),name=='02_Pareto')
        kpis(mw,r,raw,h);rw.close();mw.close()
        assert sha(a.raw)==meta['Raw SHA256'] and sha(a.master)==meta['Master SHA256'], 'Input changed during run'
        r.save(output,meta)
        log.write_text('\n'.join([f'{k}: {v}' for k,v in meta.items()]+[f'Checks: {dict(r.count)}',f'Output: {output}']+r.details),encoding='utf-8');print(dict(r.count));return 1 if r.count['FAIL'] else 0
    except Exception:
        log.write_text('\n'.join(f'{k}: {v}' for k,v in meta.items())+'\n'+traceback.format_exc(),encoding='utf-8');raise
if __name__=='__main__': sys.exit(main())
