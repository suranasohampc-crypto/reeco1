from pathlib import Path
from io import BytesIO
from calendar import month_name
import re, math
import openpyxl as x
import xlrd

MONTHS=list(month_name)[4:]+list(month_name)[1:4]
TAX=['IGST','CGST','SGST','CESS']
def open_source(data, name):
    if name.lower().endswith('.xls'):
        sh=xlrd.open_workbook(file_contents=data).sheet_by_name('Offset Summary')
        return lambda r,c: sh.cell_value(r-1,c-1) if r<=sh.nrows and c<=sh.ncols else None
    sh=x.load_workbook(BytesIO(data),data_only=True)['Offset Summary']
    return lambda r,c: sh.cell(r,c).value

def fill(data, name):
    get=open_source(data, name)
    if str(get(1,2)).strip().lower()!='consolidated 3b offset summary':
        raise ValueError('Expected a Consolidated 3B Offset Summary export.')
    def check(r,c,labels):
        if [str(get(r,c+i)).strip().lower() for i in range(len(labels))]!=[v.lower() for v in labels]:
            raise ValueError(f'Unexpected source layout at row {r}, column {c}.')
    check(6,3,['Outward (NRC)','Outward (RC)','Non-Taxable','Total']+TAX)
    check(5,7,['Liability on Outward']); check(22,7,['Liability on Reverse Charge']); check(23,7,TAX)
    for c,label in zip([4,8,12,16,20],['ITC Eligible (NRC)','ITC Eligible (RC)','ITC Reversed','ITC Ineligible','ITC Reclaimed']):
        check(39,c,[label]); check(40,c,TAX)
    def months(start):
        d={str(get(r,2)).strip().lower():r for r in range(start,start+12)}
        if set(d)!={m.lower() for m in MONTHS}: raise ValueError(f'Expected 12 unique month rows starting at row {start}.')
        return d
    out,rc,itc=map(months,[7,24,41])
    def number(r,c):
        v=get(r,c)
        if v is None or v=='': return None
        if type(v) in (int,float) and math.isfinite(v): return v
        raise ValueError(f'Expected a numeric amount or blank at source row {r}, column {c}.')
    wb=x.load_workbook(Path(__file__).with_name('template.xlsx')); s=wb['Offset Summary']
    for r in (2,3):
        v=get(r,2)
        if not isinstance(v,str) or not v.strip() or v.lstrip().startswith('='): raise ValueError('Missing or invalid company / financial year header.')
        s.cell(r,2).value=v.strip()
    def copy(row,col,sr,sc,n):
        for j in range(n): s.cell(row,col+j).value=number(sr,sc+j)
    for i,m in enumerate(MONTHS):
        k=m.lower(); r=7+i
        copy(r,3,out[k],3,1); copy(r,4,out[k],5,1); copy(r,6,out[k],7,4)
        s[f'E{r}']=f'=IF(COUNT(C{r}:D{r})=0,"",SUM(C{r}:D{r}))'
        s[f'S{r}']=f'=SUM(E{r})-SUM(L{r})'
        copy(25+i,4,itc[k],4,4); copy(42+i,10,rc[k],7,4)
        s.cell(42+i,9).value=m
        copy(60+i,10,itc[k],8,4); copy(60+i,4,itc[k],12,4)
        copy(78+i,7,itc[k],16,4); copy(78+i,2,itc[k],20,4)
        s.cell(78+i,1).value=m
        for d in range(4):
            a,b,z=[x.utils.get_column_letter(c+d) for c in [10,14,18]]
            s[f'{z}{60+i}']=f'={a}{60+i}-{b}{60+i}'
    s['B54']='Grand Total'; s['A90']='Grand Total'
    for c in range(10,22):
        l=x.utils.get_column_letter(c); s.cell(72,c).value=f'=SUM({l}60:{l}71)'
    for c in range(18,22): s.cell(59,c).value=None
    for c in range(14,18): s.cell(71,c).value=None
    s['E19']='=SUM(E7:E18)'; s['P19']='=SUM(P7:P18)'; s['H37']='=SUM(H25:H36)'
    notes=wb.create_sheet('Import Notes'); notes.column_dimensions['A'].width=115
    for line in ['GSTR-3B Offset Summary import', 'Source: '+name, 'Matched months by name (April–March). Source blanks remain blank in imported input cells.', 'Outward total = Outward (NRC) + Non-Taxable; Outward (RC) is excluded as indicated by the REECO heading.', 'As per Books is not imported. Enter books figures before interpreting differences.', 'Totals and differences may show zero or treat blanks as zero; this is not proof that the underlying amounts were reported.', 'Imported: outward values and liability, reverse charge liability, ITC eligible (NRC/RC), reversed, reclaimed and ineligible.']:
        notes.append([line]); notes.cell(notes.max_row,1).data_type='s'
    buf=BytesIO(); wb.save(buf); return buf.getvalue()

HEADS=[('IGST','IGST'),('CGST','CGST'),('SGST','SGST'),('CESS','CESS')]
def metrics():
    m=[('Outward (NRC)',7,(3,),'C',7,'C19'),('Non-Taxable',7,(5,),'D',7,'D19'),
       ('Outward Total (NRC + Non-Taxable)',7,(3,5),'E',7,'E19')]
    groups=[('Liability on Outward',7,7,'FGHI',7,19),('Liability on Reverse Charge',24,7,'JKLM',42,54),
            ('ITC Eligible (NRC)',41,4,'DEFG',25,37),('ITC Eligible (RC)',41,8,'JKLM',60,72),
            ('ITC Reversed',41,12,'DEFG',60,72),('ITC Ineligible',41,16,'GHIJ',78,90),
            ('ITC Reclaimed',41,20,'BCDE',78,90)]
    for label,start,col,letters,first,tot in groups:
        for j,(h,_) in enumerate(HEADS):
            m.append((f'{label} - {h}',start,(col+j,),letters[j],first,f'{letters[j]}{tot}'))
    return m

def reco_value(ws, addr, depth=0):
    """Value a cell will show in Excel, worked out from the generated workbook's own cells and formulas.
    Returns '' for a formula that shows blank. A formula that Excel would turn into #VALUE! raises an error."""
    if depth>5: raise ValueError(f'Formula nesting too deep at {addr}.')
    v=ws[addr].value
    if isinstance(v,str) and v.startswith('='):
        f=v[1:]
        cells=lambda ref: [x.utils.get_column_letter(c)+str(r) for c1,r1,c2,r2 in [x.utils.range_boundaries(ref)]
                           for r in range(r1,r2+1) for c in range(c1,c2+1)]
        w=re.fullmatch(r'IF\(COUNT\(([A-Z0-9:]+)\)=0,"",(SUM\([A-Z0-9:]+\))\)',f)
        if w:
            def counted(a):
                raw=ws[a].value
                if isinstance(raw,str) and raw.startswith('='): return reco_value(ws,a,depth+1)!=''
                return type(raw) in (int,float)
            if not any(counted(a) for a in cells(w.group(1))): return ''
            f=w.group(2)
        term=r'(?:SUM\([A-Z]+\d+(?::[A-Z]+\d+)?\)|[A-Z]+\d+)'
        if not re.fullmatch(term+r'(?:\+'+term+')*',f): raise ValueError(f'Unsupported formula in {addr}: {v}')
        total=0
        for t in f.split('+'):
            if t.startswith('SUM('):
                for a in cells(t[4:-1]):
                    r=reco_value(ws,a,depth+1)
                    if r!='': total+=r
            else:
                r=reco_value(ws,t,depth+1)
                if r=='': raise ValueError(f'#VALUE! in {addr}: {t} is blank text, so the formula {v} fails in Excel.')
                total+=r
        return total
    if v is None or v=='': return 0
    if type(v) in (int,float): return v
    raise ValueError(f'Non-numeric value in {addr}.')

def verify(source_data, source_name, result):
    """Compare the generated workbook against the original offset summary. Returns (rows, month_errors)."""
    get=open_source(source_data, source_name)
    ws=x.load_workbook(BytesIO(result))['Offset Summary']
    def num(r,c):
        v=get(r,c)
        return v if type(v) in (int,float) else 0
    rows, month_errors = [], []
    for label,start,cols,letter,first,total in metrics():
        mrow={str(get(r,2)).strip().lower():r for r in range(start,start+12)}
        src_total=0
        for i,mn in enumerate(MONTHS):
            sv=sum(num(mrow[mn.lower()],c) for c in cols)
            src_total+=sv
            rv=reco_value(ws,f'{letter}{first+i}') or 0
            if abs(rv-sv)>0.005: month_errors.append(f'{label} - {mn}: reco sheet {rv:,.2f}, offset summary {sv:,.2f}')
        rv=reco_value(ws,total) or 0
        rows.append({'label':label,'reco':rv,'source':src_total,'match':abs(rv-src_total)<=0.005})
    return rows, month_errors

def indian(v):
    s=f'{abs(v):.2f}'; whole,dec=s.split('.')
    if len(whole)>3:
        head,tail=whole[:-3],whole[-3:]
        parts=[]
        while len(head)>2: parts.insert(0,head[-2:]); head=head[:-2]
        if head: parts.insert(0,head)
        whole=','.join(parts+[tail])
    return ('-' if v<0 and float(s)!=0 else '')+whole+'.'+dec

def compact_tables(rows):
    """Shrink the 31 checks into two small tables. Values shown are the reco sheet totals; status covers the match with the offset summary."""
    by={r['label']:r for r in rows}
    ok=lambda rs: '✓' if all(r['match'] for r in rs) else '✗ DIFF'
    t=[by['Outward (NRC)'],by['Non-Taxable'],by['Outward Total (NRC + Non-Taxable)']]
    turnover=[{'Outward (NRC)':indian(t[0]['reco']),'Non-Taxable':indian(t[1]['reco']),'Outward Total':indian(t[2]['reco']),'Match':ok(t)}]
    tax=[]
    for label in ['Liability on Outward','Liability on Reverse Charge','ITC Eligible (NRC)','ITC Eligible (RC)','ITC Reversed','ITC Ineligible','ITC Reclaimed']:
        rs=[by[f'{label} - {h}'] for h,_ in HEADS]
        tax.append({'Section':label,**{h:indian(r['reco']) for (h,_),r in zip(HEADS,rs)},'Match':ok(rs)})
    failures=[{'Metric':r['label'],'Reco sheet':indian(r['reco']),'Offset Summary':indian(r['source'])} for r in rows if not r['match']]
    return turnover,tax,failures

def fill_batch(inputs):
    files, errors, used = [], [], set()
    for source, data in inputs:
        try:
            result = fill(data, source)
            report = x.load_workbook(BytesIO(result), read_only=True)
            try:
                client = report['Offset Summary']['B2'].value
            finally:
                report.close()
            rows, month_errors = verify(data, source, result)
            client_name = client
            client = re.sub(r"\s*\([0-9A-Z]{15}\)\s*$", "", client, flags=re.I)
            client = re.sub(r'[<>:"/\\|?*\x00-\x1f]', '_', client)
            base = 'REECO - ' + (client[:120].strip(' .') or 'Client')
            name, n = base + '.xlsx', 2
            while name.casefold() in used:
                name = f'{base} ({n}).xlsx'
                n += 1
            used.add(name.casefold())
            files.append({'name':name,'data':result,'source':source,'client':client_name,'rows':rows,'month_errors':month_errors,
                          'ok':all(r['match'] for r in rows) and not month_errors})
        except Exception as exc:
            errors.append((source, str(exc)))
    return files, errors

if __name__=='__main__':
    import hashlib
    import hmac
    import streamlit as st
    st.title('GST REECO Sheet Automation')
    try:
        protection = st.secrets.get('PASSWORD_PROTECTION', True)
    except FileNotFoundError:
        protection = True
    if type(protection) is not bool:
        st.error('Set PASSWORD_PROTECTION to true or false in Streamlit Secrets, without quotes.')
        st.stop()
    if not protection:
        st.session_state.pop('login_token', None)
    if protection:
        try:
            password = st.secrets['APP_PASSWORD']
        except (FileNotFoundError, KeyError):
            password = None
        if not isinstance(password, str) or len(password.strip()) < 16 or password == 'REPLACE_WITH_YOUR_PASSWORD':
            st.error('The app is locked. Set APP_PASSWORD in Streamlit Secrets to a unique password of at least 16 characters.')
            st.stop()
        token = hashlib.sha256(password.encode()).digest()
        def sign_in():
            supplied = st.session_state.pop('login_password', '')
            if hmac.compare_digest(supplied.encode(), password.encode()):
                st.session_state['login_token'] = token
                st.session_state.pop('login_failed', None)
            else:
                st.session_state['login_failed'] = True
        if st.session_state.get('login_token') != token:
            with st.form('sign_in'):
                st.text_input('App password', type='password', key='login_password')
                st.form_submit_button('Sign in', on_click=sign_in)
            if st.session_state.get('login_failed'):
                st.error('Incorrect password.')
            st.stop()
        if st.sidebar.button('Sign out'):
            st.session_state.clear()
            st.rerun()
    from zipfile import ZipFile, ZIP_DEFLATED
    st.write('Upload one or more Consolidated 3B Offset Summaries. Each input produces its own REECO workbook.')
    uploaded = st.file_uploader('3B Offset Summaries', type=['xls', 'xlsx'], accept_multiple_files=True)
    if uploaded:
        files, errors = fill_batch([(f.name, f.getvalue()) for f in uploaded])
        for name, error in errors:
            st.error(f'{name}: {error}')
        if files:
            good=[f for f in files if f['ok']]
            st.success(f'{len(good)} of {len(uploaded)} workbooks verified and ready. Enter books figures before reviewing differences.')
            if len(good)>1:
                archive = BytesIO()
                with ZipFile(archive, 'w', ZIP_DEFLATED) as bundle:
                    for f in good:
                        bundle.writestr(f['name'], f['data'])
                st.download_button('Download all verified workbooks (ZIP)', archive.getvalue(), 'REECO Batch.zip', 'application/zip')
            for i, f in enumerate(files):
                st.divider()
                st.subheader(f['client'])
                st.caption(f"Source file: {f['source']}  |  Output: {f['name']}")
                if f['ok']:
                    st.download_button(f"Download {f['name']}", f['data'], f['name'], 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', key=f'download_{i}')
                else:
                    st.error('Verification failed: the reco sheet does not match the offset summary. Download is blocked.')
                turnover,tax,failures=compact_tables(f['rows'])
                st.table(turnover)
                st.table(tax)
                if failures:
                    st.table(failures)
                for e in f['month_errors']:
                    st.error(e)
                st.caption('Figures shown are reco sheet totals, read from the generated workbook itself (its input cells and total formulas). Offset Summary totals are the sum of the 12 month rows in your uploaded file. Outward Total = Outward (NRC) + Non-Taxable; Outward (RC) is excluded.')
