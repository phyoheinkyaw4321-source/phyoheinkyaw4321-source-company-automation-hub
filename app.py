from __future__ import annotations
import os, re, io, shutil, zipfile, tempfile, hashlib
from pathlib import Path
from io import BytesIO
import pandas as pd
import streamlit as st
from groq import Groq
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter
from pivot_refresh import refresh_workbook

st.set_page_config(page_title='Company Automation Hub', page_icon='🏢', layout='wide')

# ---------- Configuration ----------
APP_PASSWORD = st.secrets.get('APP_PASSWORD', os.getenv('APP_PASSWORD', ''))
GROQ_API_KEY = st.secrets.get('GROQ_API_KEY', os.getenv('GROQ_API_KEY', ''))
MODEL = st.secrets.get('GROQ_MODEL', os.getenv('GROQ_MODEL', 'llama-3.3-70b-versatile'))
TEMPLATE = Path(__file__).with_name('Auto_Pivot_Live_25-Nov_R1_Combined_FIXED.xlsx')
RAW_SHEETS = ['R1', 'R2', 'R6', 'R1 OC', 'R6 OC']
MISSING_FIELDS = ['LAN Engineer Name', 'Car ID', 'Task Status', 'City']
EXEMPT_REPAY = {'engr leave', 'route cancel', 're-assigned', 'no need to go'}
FINDING_COLUMNS = ['Category','Sheet','Excel Row','Task No','Field','Value','Repay Status','Details','Recommended Action']

# ---------- Shared helpers ----------
def norm(v):
    return '' if pd.isna(v) else str(v).strip()
def key(v):
    return re.sub(r'\s+', ' ', norm(v)).casefold()
def find_col(df, name):
    target = key(name)
    return next((c for c in df.columns if key(c) == target), None)
def is_missing(v):
    return pd.isna(v) or str(v).strip() == ''

def task_type(v):
    t = norm(v).upper()
    return 'TKT' if 'TKT' in t else ('POI' if 'POI' in t else '')
def classification(t, service, root):
    t,s,r = norm(t).upper(), norm(service).upper(), norm(root).upper()
    if t == 'TKT':
        if 'FR-SLA' in s or 'BIZ' in s or 'INSTALLATION TYPE CHANGE' in r: return 'FR-SLA / Biz TKT'
        if 'FT-SBS' in r: return 'FT-SBS'
        return 'Other TKT'
    if t == 'POI': return 'Install Express' if 'EXPRESS' in r else 'Install POI'
    return ''

# ---------- P P Safe-Mode Audit ----------
def audit_excel(upload):
    upload.seek(0)
    book = pd.ExcelFile(upload)
    findings, summary = [], []
    for sheet in book.sheet_names:
        upload.seek(0)
        # Inspect physical Row 1 headers separately; pandas mangles duplicate headers.
        wb = load_workbook(upload, read_only=True, data_only=True)
        ws = wb[sheet]
        for col in range(1, ws.max_column + 1):
            if is_missing(ws.cell(1, col).value):
                findings.append({'Category':'Blank Header Findings','Sheet':sheet,'Excel Row':1,'Task No':'','Field':get_column_letter(col),'Value':'','Repay Status':'','Details':f'Blank header at {get_column_letter(col)}1','Recommended Action':'Confirm the intended column header; do not guess.'})
        wb.close()
        upload.seek(0)
        df = pd.read_excel(book, sheet_name=sheet)
        task_col = find_col(df, 'Task No')
        repay_col = find_col(df, 'Repay Status')
        if task_col is None:
            summary.append({'Sheet':sheet,'Rows':len(df),'Task rows':0,'Missing Data':0,'Missing Task No':0,'Car ID Potential Error':0,'Notes':'Task No column not found'})
            continue
        task_valid = df[task_col].notna() & df[task_col].astype(str).str.strip().ne('')
        repay = df[repay_col].fillna('').astype(str).str.strip().str.casefold() if repay_col else pd.Series('', index=df.index)
        local_counts = {'Missing Data':0,'Missing Task No':0,'Car ID Potential Error':0}
        for field in MISSING_FIELDS:
            col = find_col(df, field)
            if col is None: continue
            for ix in df.index:
                if not bool(task_valid.loc[ix]) or not is_missing(df.at[ix,col]): continue
                rs = repay.loc[ix]
                if field != 'City' and rs in EXEMPT_REPAY: continue
                local_counts['Missing Data'] += 1
                findings.append({'Category':'Missing Data','Sheet':sheet,'Excel Row':int(df.index.get_loc(ix))+2,'Task No':df.at[ix,task_col],'Field':field,'Value':'(blank)','Repay Status':rs,'Details':f'{field} is blank while Task No exists.','Recommended Action':'Verify against the source record. Do not auto-fill.'})
        # Task Status exists but Task No is blank: a separate audit category.
        status_col = find_col(df, 'Task Status')
        if status_col:
            for ix in df.index:
                if not is_missing(df.at[ix,status_col]) and is_missing(df.at[ix,task_col]):
                    local_counts['Missing Task No'] += 1
                    findings.append({'Category':'Missing Task No Audit','Sheet':sheet,'Excel Row':int(df.index.get_loc(ix))+2,'Task No':'(blank)','Field':'Task No','Value':df.at[ix,status_col],'Repay Status':repay.loc[ix],'Details':'Task Status exists but Task No is blank.','Recommended Action':'Check whether the Task No should be TKT or POI; do not invent it.'})
        # Potentially conflicting Car IDs for the same Region + Engineer.
        car_col, eng_col, region_col = find_col(df,'Car ID'), find_col(df,'LAN Engineer Name'), find_col(df,'Region')
        if car_col and eng_col:
            groups = {}
            for ix in df.index:
                if not bool(task_valid.loc[ix]) or repay.loc[ix] in EXEMPT_REPAY: continue
                eng, car = norm(df.at[ix,eng_col]), norm(df.at[ix,car_col])
                region = norm(df.at[ix,region_col]) if region_col else ''
                if eng and car: groups.setdefault((key(region),key(eng)),set()).add(car)
            conflicts = {g:cars for g,cars in groups.items() if len(cars)>1}
            for ix in df.index:
                eng, car = norm(df.at[ix,eng_col]), norm(df.at[ix,car_col])
                region = norm(df.at[ix,region_col]) if region_col else ''
                cars = conflicts.get((key(region),key(eng)))
                if cars:
                    local_counts['Car ID Potential Error'] += 1
                    findings.append({'Category':'Car ID Potential Error','Sheet':sheet,'Excel Row':int(df.index.get_loc(ix))+2,'Task No':df.at[ix,task_col],'Field':'Car ID','Value':car or '(blank)','Repay Status':repay.loc[ix],'Details':f'{eng} / {region}: multiple Car IDs found ({", ".join(sorted(cars))}).','Recommended Action':'Verify the engineer assignment and Car ID with the responsible team.'})
        summary.append({'Sheet':sheet,'Rows':len(df),'Task rows':int(task_valid.sum()),**local_counts,'Notes':'Duplicate Task No is not flagged; City is always checked; exempt Repay Status applies only to Engineer, Car ID and Task Status.'})
    # Blank-header findings are counted in the audit result as a blocking category.
    return summary, findings

# ---------- Auto_Pivot logic from supplied app.py ----------
R2S_TOWNSHIPS = {'kamaryut','dagon myothit north','sanchaung','kyeemyindaing','lanmadaw','pabedan','pazundaung','kyauktada','latha','botahtaung'}
def process(df, is_r2=False):
    df = df.dropna(how='all').reset_index(drop=True).copy()
    for c in ['TKT / POI','Classification','RC','RE']:
        if c in df.columns: df.drop(columns=c,inplace=True)
    service, task, root = find_col(df,'Service Area'), find_col(df,'Task No'), find_col(df,'Root Cause')
    if task is None: raise ValueError('Task No column မတွေ့ပါ')
    tt = df[task].map(task_type)
    cc = [classification(t,s,r) for t,s,r in zip(tt, df[service].map(norm) if service else ['']*len(df), df[root].map(norm) if root else ['']*len(df))]
    pos = df.columns.get_loc(service)+1 if service else 0
    df.insert(pos,'TKT / POI',tt); df.insert(pos+1,'Classification',cc)
    car, eng, repay = find_col(df,'Car ID'), find_col(df,'LAN Engineer Name'), find_col(df,'Repay Status')
    if car is not None and eng is not None:
        eligible = df
        if repay is not None: eligible = eligible[~eligible[repay].map(key).isin(EXEMPT_REPAY)]
        tmp = pd.DataFrame({'car':eligible[car].map(norm),'eng':eligible[eng].map(norm)})
        tmp = tmp[(tmp.car!='')&(tmp.eng!='')]
        counts = tmp.groupby('car').eng.apply(lambda s:len(set(s))).to_dict()
        rc=[]
        for x in df[car].map(norm):
            n=counts.get(x,0); rc.append('' if not x else ('Car Share Plus' if n>=3 else 'Car Share' if n==2 else 'One Car' if n==1 else ''))
        df.insert(df.columns.get_loc(car),'RC',rc)
    if is_r2:
        township=find_col(df,'Township')
        if township is not None:
            vals=[]
            for x in df[township]:
                t=key(x)
                if not t: vals.append(''); continue
                base=re.split(r'\s*\(|\s+ward\b',t,maxsplit=1)[0].strip()
                vals.append('R2S' if t in R2S_TOWNSHIPS or base in R2S_TOWNSHIPS else 'R2')
            df.insert(df.columns.get_loc(township)+1,'RE',vals)
    else:
        # R1 and R1S share one source sheet; RE is based on Region.
        region, township = find_col(df,'Region'), find_col(df,'Township')
        if region is not None and township is not None:
            df.insert(df.columns.get_loc(township)+1,'RE',df[region].map(norm))
    return df

def build_workbook(raw_bytes):
    if not TEMPLATE.exists(): raise FileNotFoundError(f'Template Excel မတွေ့ပါ: {TEMPLATE.name}')
    raw = pd.ExcelFile(BytesIO(raw_bytes))
    required = ['R1','R2','R6','R1 OC','R6 OC']
    missing = [s for s in required if s not in raw.sheet_names and not (s=='R1 OC' and 'R1OC' in raw.sheet_names) and not (s=='R6 OC' and 'R6OC' in raw.sheet_names)]
    if missing: raise ValueError('Raw Excel မှာ လိုအပ်တဲ့ Sheet မတွေ့ပါ: '+', '.join(missing))
    out = Path(tempfile.mktemp(suffix='.xlsx'))
    shutil.copy2(TEMPLATE,out)
    wb=load_workbook(out); used={}
    aliases={'R1 OC':['R1 OC','R1OC'],'R6 OC':['R6 OC','R6OC']}
    for logical in RAW_SHEETS:
        actual = logical if logical in raw.sheet_names else next((a for a in aliases.get(logical,[]) if a in raw.sheet_names),None)
        if actual is None or logical not in wb.sheetnames: raise ValueError(f'Template သို့မဟုတ် Raw Excel တွင် {logical} Sheet မတွေ့ပါ')
        df=process(pd.read_excel(BytesIO(raw_bytes),sheet_name=actual),is_r2=(logical=='R2'))
        ws=wb[logical]
        hmap={key(ws.cell(1,c).value):c for c in range(1,ws.max_column+1) if ws.cell(1,c).value is not None}
        if ws.max_row>=2:
            for row in ws.iter_rows(min_row=2,max_row=ws.max_row,max_col=ws.max_column):
                for cell in row: cell.value=None
        for ri,row in enumerate(df.to_dict('records'),start=2):
            for col,val in row.items():
                ci=hmap.get(key(col))
                if ci:
                    cell=ws.cell(ri,ci); cell.value=val
                    if key(col)=='task status': cell.number_format='General'
        for h,ci in hmap.items():
            if h=='task status':
                for rr in range(2,max(2,len(df)+1)): ws.cell(rr,ci).number_format='General'
        ws.auto_filter.ref=f'A1:{get_column_letter(ws.max_column)}{max(2,len(df)+1)}'
        used[logical]=len(df)
    wb.save(out); wb.close()
    # Template uses 5 caches after R1/R1S were combined into one R1 sheet.
    tmp=out.with_suffix('.patched.xlsx')
    cache_map={1:'R1',3:'R2',4:'R6',5:'R1 OC',6:'R6 OC'}
    with zipfile.ZipFile(out,'r') as zin, zipfile.ZipFile(tmp,'w',zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data=zin.read(item.filename)
            m=re.fullmatch(r'xl/pivotCache/pivotCacheDefinition([1-6])\.xml',item.filename)
            if m and int(m.group(1)) in cache_map:
                sheet=cache_map[int(m.group(1))]
                check=load_workbook(out,read_only=True,data_only=False); sw=check[sheet]
                ref=f'A1:{get_column_letter(sw.max_column)}{sw.max_row}'; check.close()
                xml=data.decode('utf-8')
                xml=re.sub(r'<worksheetSource ref="[^"]+" sheet="([^"]+)"',lambda mm:f'<worksheetSource ref="{ref}" sheet="{mm.group(1)}"',xml,count=1)
                if 'refreshOnLoad=' not in xml: xml=xml.replace('<pivotCacheDefinition ','<pivotCacheDefinition refreshOnLoad="1" ',1)
                data=xml.encode('utf-8')
            zout.writestr(item,data)
    out.unlink(); tmp.replace(out)
    try: refresh_workbook(out)
    except Exception: pass
    result=out.read_bytes(); out.unlink(missing_ok=True)
    return result,used

# ---------- UI ----------
if 'authenticated' not in st.session_state: st.session_state.authenticated=False
if not APP_PASSWORD:
    st.error('APP_PASSWORD ကို Streamlit Secrets တွင် ထည့်ပါ။ Security အတွက် Password မရှိဘဲ App ကို မဖွင့်ပါ။')
    st.stop()
if not st.session_state.authenticated:
    st.markdown('<div class="hero"><h1>🏢 Company Automation Hub</h1><p>Secure company workspace</p></div>',unsafe_allow_html=True)
    pw=st.text_input('Password',type='password')
    if st.button('LOGIN',type='primary',use_container_width=True):
        if pw==APP_PASSWORD: st.session_state.authenticated=True; st.rerun()
        else: st.error('Password မမှန်ပါ။')
    st.stop()

st.markdown('''<style>
.block-container{max-width:1400px;padding-top:1rem;padding-bottom:2rem}
.stApp{background:#f2f5f9;color:#1e293b}
.hero{background:linear-gradient(120deg,#101b2d,#233b5b);color:white;padding:25px 30px;border-radius:16px;margin-bottom:20px}
.hero h1,.hero p{color:white!important;margin:0}.hero h1{font-size:30px;font-weight:900}.hero p{margin-top:6px;color:#dce6f2!important}
.section{font-size:19px;font-weight:900;color:#1b2d46;margin:18px 0 10px}
[data-testid="stFileUploader"]{background:white;border:1px solid #d4deea;border-radius:12px;padding:12px}
div.stButton>button,div.stDownloadButton>button{min-height:46px;border-radius:10px;font-weight:800}
</style><div class="hero"><h1>🏢 COMPANY AUTOMATION HUB</h1><p>P P AI Employee → Auto_Pivot → Daily Report · Safe workflow</p></div>''',unsafe_allow_html=True)

st.markdown('### Workflow Status')
status_cols=st.columns(3)
for c,(n,d) in zip(status_cols,[('01 · P P AI Agent','Raw Excel Audit'),('02 · Auto_Pivot','Prepare Pivot Workbook'),('03 · Daily Report','Final Report stage')]):
    c.markdown(f'**{n}**'); c.caption(d)

chat_tab, run_tab = st.tabs(['💬 P P Chat','⚙️ Automated Workflow'])
with chat_tab:
    with st.sidebar:
        st.header('P P Settings')
        department=st.selectbox('Department',['General Assistant','Excel Specialist','Daily Report Officer','Data Analyst','Reporting Officer','Office Assistant'])
    if 'messages' not in st.session_state: st.session_state.messages=[]
    top1,top2=st.columns([1,5])
    with top1:
        if st.button('➕ New Chat'): st.session_state.messages=[]; st.rerun()
    for msg in st.session_state.messages:
        with st.chat_message(msg['role']): st.markdown(msg['content'])
    prompt=st.chat_input('P P ကို အလုပ်တစ်ခုခိုင်းပါ...')
    if prompt:
        st.session_state.messages.append({'role':'user','content':prompt})
        answer='GROQ_API_KEY မထည့်ရသေးပါ။ Streamlit Secrets တွင် ထည့်ပါ။'
        if GROQ_API_KEY:
            try:
                client=Groq(api_key=GROQ_API_KEY)
                system=f'You are P P, a careful AI employee. Department: {department}. Answer in Burmese when appropriate. Be concise and precise. Never claim you audited, edited, uploaded, deployed or verified files unless actually done. Never guess missing Excel values. Preserve original files.'
                history=[{'role':'system','content':system}]+st.session_state.messages[-8:]
                response=client.chat.completions.create(model=MODEL,messages=history,temperature=0.1,max_tokens=700)
                answer=response.choices[0].message.content
            except Exception as e: answer=f'AI ချိတ်ဆက်မှု အမှား: {e}'
        st.session_state.messages.append({'role':'assistant','content':answer})
        with st.chat_message('assistant'): st.markdown(answer)

with run_tab:
    st.markdown('<div class="section">STEP 1 · Upload Raw Excel</div>',unsafe_allow_html=True)
    raw_file=st.file_uploader('Raw Excel Workbook (.xlsx / .xlsm)',type=['xlsx','xlsm'],key='workflow_raw')
    if raw_file:
        st.info(f'File: {raw_file.name} · {raw_file.size:,} bytes')
        if st.button('🔍 AUDIT RAW EXCEL',type='primary',use_container_width=True):
            try:
                summary,findings=audit_excel(BytesIO(raw_file.getvalue()))
                st.session_state.audit_summary=summary; st.session_state.audit_findings=findings
                st.session_state.audit_file_hash=hashlib.sha256(raw_file.getvalue()).hexdigest()
            except Exception as e:
                st.session_state.audit_summary=None; st.session_state.audit_findings=None
                st.error(f'Excel Audit အမှား: {e}')
        current_hash=hashlib.sha256(raw_file.getvalue()).hexdigest()
        if st.session_state.get('audit_file_hash')==current_hash and st.session_state.get('audit_summary') is not None:
            st.markdown('#### Audit Summary'); st.dataframe(pd.DataFrame(st.session_state.audit_summary),use_container_width=True)
            findings=st.session_state.audit_findings or []
            if findings:
                st.error(f'AUDIT FAILED · Findings {len(findings)} ခုရှိသည်။ Auto_Pivot ကို မလုပ်ဆောင်ပါ။')
                fdf=pd.DataFrame(findings,columns=FINDING_COLUMNS)
                for category in ['Missing Data','Car ID Potential Error','Blank Header Findings','Missing Task No Audit']:
                    part=fdf[fdf.Category==category]
                    if not part.empty:
                        st.markdown(f'**{category} · {len(part)}**'); st.dataframe(part,use_container_width=True)
                out=BytesIO()
                with pd.ExcelWriter(out,engine='openpyxl') as writer:
                    pd.DataFrame(st.session_state.audit_summary).to_excel(writer,sheet_name='Audit Summary',index=False)
                    fdf.to_excel(writer,sheet_name='All Findings',index=False)
                st.download_button('📥 Download Audit Findings',out.getvalue(),'PP_Excel_Audit_Findings.xlsx',mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
            else:
                st.success('AUDIT PASS · Finding မတွေ့ပါ။ Auto_Pivot ဆက်လုပ်နိုင်ပါပြီ။')
                st.markdown('<div class="section">STEP 2 · Auto_Pivot Processing</div>',unsafe_allow_html=True)
                if st.button('⚙️ RUN AUTO_PIVOT',type='primary',use_container_width=True):
                    try:
                        result,counts=build_workbook(raw_file.getvalue())
                        st.session_state.pivot_output=result; st.session_state.pivot_counts=counts
                        st.session_state.pivot_file_hash=current_hash
                        st.success('Auto_Pivot ပြီးပါပြီ။')
                    except Exception as e:
                        st.session_state.pivot_output=None; st.session_state.pivot_file_hash=None
                        st.error(f'Auto_Pivot အမှား · Workflow ရပ်ထားသည်: {e}')
                if st.session_state.get('pivot_file_hash')==current_hash and st.session_state.get('pivot_output'):
                    st.write('Processed row counts:',st.session_state.pivot_counts)
                    st.download_button('📥 DOWNLOAD AUTO_PIVOT EXCEL',st.session_state.pivot_output,'Auto_Pivot_Processed.xlsx',mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',use_container_width=True)
                    st.markdown('<div class="section">STEP 3 · Daily Report</div>',unsafe_allow_html=True)
                    st.warning('Auto_Pivot ပြီးပါပြီ။ Daily Report အဆင့်တွင် Report Excel ကို သီးခြားတင်ပြီး ဖြည့်သွင်းရပါမည်။')
                    daily_url=st.secrets.get('DAILY_REPORT_URL',os.getenv('DAILY_REPORT_URL',''))
                    if daily_url: st.link_button('OPEN DAILY REPORT',daily_url,use_container_width=True)
                    else: st.caption('DAILY_REPORT_URL ကို Secrets တွင် ထည့်ပါက Daily Report App ကို ဒီနေရာမှ ဖွင့်နိုင်ပါမည်။')
        else:
            st.caption('Raw Excel အသစ်တင်ပါက အရင် Audit ရလဒ်ကို အသုံးမပြုပါ။')
    else:
        st.caption('Raw Excel ကိုတင်ပြီး Audit လုပ်ပါ။ Audit PASS မဖြစ်မချင်း Auto_Pivot ကို မလုပ်ဆောင်ပါ။')

st.caption('Safe Mode · မူရင်း Raw Excel ကို မပြင်ပါ။ Audit finding တစ်ခုခုရှိလျှင် Workflow ကို ရပ်ထားသည်။')
