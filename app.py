from __future__ import annotations
import os, re, io, shutil, zipfile, tempfile, hashlib
from pathlib import Path
from datetime import date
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

# Backward-compatible helper name used by the PP Excel Audit routines.
def find_column(df, name):
    return find_col(df, name)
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
        blank_cols = [
            col for col in range(1, ws.max_column + 1)
            if is_missing(ws.cell(1, col).value)
        ]
        data_cols = set()
        if blank_cols:
            for row in ws.iter_rows(min_row=2, max_row=ws.max_row, values_only=True):
                for col in blank_cols:
                    if col <= len(row) and not is_missing(row[col - 1]):
                        data_cols.add(col)
                if len(data_cols) == len(blank_cols):
                    break
        for col in blank_cols:
            if col in data_cols:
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

def audit_multiple_car_ids(upload):
    """Flag engineers assigned multiple distinct Car IDs within the same Region."""
    upload.seek(0)
    book = pd.ExcelFile(upload)
    sheets = []

    for sheet in book.sheet_names:
        df = pd.read_excel(book, sheet_name=sheet)
        engineer_col = find_column(df, "LAN Engineer Name")
        car_col = find_column(df, "Car ID")
        region_col = find_column(df, "Region")
        task_col = find_column(df, "Task No")

        if engineer_col is None or car_col is None:
            continue

        working = pd.DataFrame({
            "_sheet": sheet,
            "_excel_row": range(2, len(df) + 2),
            "_engineer": df[engineer_col].map(
                lambda v: "" if is_missing(v) else str(v).strip()
            ),
            "_car": df[car_col].map(
                lambda v: "" if is_missing(v) else str(v).strip()
            ),
            "_region": (
                df[region_col].map(
                    lambda v: "" if is_missing(v) else str(v).strip()
                ) if region_col is not None else ""
            ),
            "_task_no": (
                df[task_col].map(lambda v: "" if is_missing(v) else v)
                if task_col is not None else ""
            ),
        })
        sheets.append(working)

    if not sheets:
        return []

    all_rows = pd.concat(sheets, ignore_index=True)
    non_car_labels = {"no car", "no car id fill", "missing car id"}
    valid = all_rows[
        all_rows["_engineer"].ne("")
        & all_rows["_car"].ne("")
        & ~all_rows["_car"].str.casefold().isin(non_car_labels)
    ]

    findings = []
    for (region, engineer), group in valid.groupby(
        ["_region", "_engineer"], dropna=False, sort=False
    ):
        cars = sorted(set(group["_car"].tolist()), key=str.casefold)
        if len(cars) < 2:
            continue

        for _, row in group.iterrows():
            findings.append({
                "Sheet": row["_sheet"],
                "Region": region or "(Region blank)",
                "Engineer Name": engineer,
                "Car IDs": ", ".join(cars),
                "Excel Row": int(row["_excel_row"]),
                "Task No": row["_task_no"],
                "Issue": "Potential Error",
                "Recommended Action": "Verify the Engineer's correct Car ID; do not auto-correct.",
            })

    return findings


def build_excel_chat_lookup(upload):
    """Keep workbook rows available for grounded Engineer/Car ID chat lookups."""
    upload.seek(0)
    book = pd.ExcelFile(upload)
    records = []

    for sheet in book.sheet_names:
        df = pd.read_excel(book, sheet_name=sheet)
        engineer_col = find_column(df, "LAN Engineer Name")
        car_col = find_column(df, "Car ID")
        if engineer_col is None and car_col is None:
            continue
        region_col = find_column(df, "Region")
        task_col = find_column(df, "Task No")
        status_col = find_column(df, "Task Status")
        repay_col = find_column(df, "Repay Status")

        for ix, row in df.iterrows():
            engineer = row[engineer_col] if engineer_col is not None else ""
            car = row[car_col] if car_col is not None else ""
            if is_missing(engineer) and is_missing(car):
                continue
            records.append({
                "Sheet": sheet,
                "Excel Row": int(df.index.get_loc(ix)) + 2,
                "Region": "" if region_col is None or is_missing(row[region_col]) else str(row[region_col]).strip(),
                "Engineer Name": "" if is_missing(engineer) else str(engineer).strip(),
                "Car ID": "" if is_missing(car) else str(car).strip(),
                "Task No": "" if task_col is None or is_missing(row[task_col]) else str(row[task_col]).strip(),
                "Task Status": "" if status_col is None or is_missing(row[status_col]) else str(row[status_col]).strip(),
                "Repay Status": "" if repay_col is None or is_missing(row[repay_col]) else str(row[repay_col]).strip(),
            })
    return records


def find_excel_chat_context(prompt, records):
    """Return only workbook rows relevant to Engineer/Car ID terms in the question."""
    if not records:
        return "Chat အတွက် Excel workbook data မရှိသေးပါ။ Excel Specialist မှာ workbook တင်ပြီး စစ်ဆေးပါ။"

    q = str(prompt).casefold()
    matched_names = sorted({
        r["Engineer Name"] for r in records
        if r["Engineer Name"] and r["Engineer Name"].casefold() in q
    }, key=len, reverse=True)

    matched = []
    if matched_names:
        matched = [r for r in records if r["Engineer Name"] in matched_names]
    else:
        # Also support direct Car ID questions if the exact ID appears in the prompt.
        matched = [
            r for r in records
            if r["Car ID"] and r["Car ID"].casefold() in q
        ]

    if not matched:
        return (
            "Workbook ထဲက Engineer Name သို့မဟုတ် Car ID နဲ့ တိတိကျကျကိုက်ညီတဲ့ "
            "အချက်အလက်ကို မတွေ့ပါ။ မတွေ့တဲ့အချက်ကို မခန့်မှန်းပါနှင့်။"
        )

    return (
        "အသုံးပြုသူမေးခွန်းနှင့် ကိုက်ညီသော Workbook အချက်အလက်များ "
        "(Sheet | Excel Row | Region | Engineer Name | Car ID | Task No | Task Status | Repay Status):\n"
        + pd.DataFrame(matched).to_string(index=False)
    )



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


# ---------- Integrated Daily Report calculation logic ----------
# ---------------- Report rules ----------------
RESOLVED = {'resolved', 'resolved (no kpi)', 'resolved (ap up)', 'resolved (onu up)'}
VISITED_TKT = {
    'engr visited pending', 'handover to fttx', 'handover to qc-wireless',
    'handover to s-combine', 'handover to sales', 'resolved',
    'resolved (no kpi)', 'resolved (ap up)', 'resolved (onu up)',
    'unresolved(cabling done)'
}
R2S_TOWNSHIPS = {
    'kamaryut', 'dagon myothit north', 'sanchaung', 'kyeemyindaing',
    'lanmadaw', 'pabedan', 'pazundaung', 'kyauktada', 'latha', 'botahtaung'
}


def clean(v):
    if v is None or pd.isna(v):
        return ''
    return str(v).strip()


def key(v):
    return re.sub(r'\s+', ' ', clean(v)).casefold()


def col(df, name):
    target = key(name)
    return next((c for c in df.columns if key(c) == target), None)


def task_kind(v):
    t = clean(v).upper()
    if 'TKT' in t:
        return 'TKT'
    if 'POI' in t:
        return 'POI'
    return ''


def report_classification(row):
    task = task_kind(row.get('_task', ''))
    service = clean(row.get('_service', '')).upper()
    root = clean(row.get('_root', '')).upper()
    if task == 'TKT':
        if 'FR-SLA' in service or 'BIZ' in service or 'INSTALLATION TYPE CHANGE' in root:
            return 'FR-SLA / Biz TKT'
        if 'FT-SBS' in root:
            return 'FT-SBS'
        return 'Other TKT'
    if task == 'POI':
        return 'Install Express' if 'EXPRESS' in root else 'Install POI'
    return ''


def prep_frame(df, area):
    df = df.dropna(how='all').copy()
    task_c = col(df, 'Task No')
    status_c = col(df, 'Task Status')
    eng_c = col(df, 'LAN Engineer Name')
    car_c = col(df, 'Car ID')
    labor_c = col(df, 'Contractor / Office Labour ID')
    town_c = col(df, 'Township')
    service_c = col(df, 'Service Area')
    root_c = col(df, 'Root Cause')
    repay_c = col(df, 'Repay Status')
    re_c = col(df, 'RE')
    out = pd.DataFrame(index=df.index)
    out['_task'] = df[task_c].map(clean) if task_c else ''
    out['_status'] = df[status_c].map(key) if status_c else ''
    out['_eng'] = df[eng_c].map(clean) if eng_c else ''
    out['_car'] = df[car_c].map(clean) if car_c else ''
    out['_labor'] = df[labor_c].map(clean) if labor_c else ''
    out['_town'] = df[town_c].map(key) if town_c else ''
    out['_service'] = df[service_c].map(clean) if service_c else ''
    out['_root'] = df[root_c].map(clean) if root_c else ''
    out['_repay'] = df[repay_c].map(key) if repay_c else ''
    out['_re'] = df[re_c].map(key) if re_c else ''
    out['_kind'] = out['_task'].map(task_kind)
    out['_class'] = out.apply(report_classification, axis=1)
    out['_task_present'] = out['_task'].ne('')
    out = out[out['_task_present']].copy()
    # Exclude rows explicitly marked as route cancelled from staffing/car counts.
    return out


def split_r2(df):
    d = df.copy()

    def is_r2s(t):
        base = re.split(r'\s*\(|\s+ward\b', t, maxsplit=1)[0].strip()
        return t in R2S_TOWNSHIPS or base in R2S_TOWNSHIPS

    d['_area'] = d['_town'].map(lambda t: 'R2S' if is_r2s(t) else 'R2')
    # Staffing and car ownership ignore leave/cancelled rows.
    staff = d[~d['_repay'].str.contains(
        r'engr\s*leave|route\s*cancel', regex=True, na=False
    )]

    # Each Car ID is one indivisible group, including One Car.
    # Assign the complete group to the side with more KPI-Resolved rows.
    # A tie is assigned to R2S.
    car_owner = {}
    for car, rows in staff[staff['_car'].ne('')].groupby('_car'):
        counts = rows.assign(
            _is_resolved=rows['_status'].isin(RESOLVED)
        ).groupby('_area')['_is_resolved'].sum().to_dict()
        if len(set(rows['_area'])) == 1:
            car_owner[car] = next(iter(set(rows['_area'])))
        else:
            car_owner[car] = (
                'R2S' if counts.get('R2S', 0) >= counts.get('R2', 0) else 'R2'
            )
    d['_car_owner'] = d['_car'].map(car_owner).fillna('')

    # Engineers with a Car ID follow their Car ID's owner. Engineers without
    # a Car ID are assigned individually by KPI-Resolved count; ties go R2S.
    eng_owner = {}
    with_car = staff[staff['_eng'].ne('') & staff['_car'].ne('')]
    for eng, rows in with_car.groupby('_eng'):
        owners = rows['_car'].map(car_owner).dropna()
        owners = owners[owners.ne('')]
        if not owners.empty:
            counts = owners.value_counts()
            eng_owner[eng] = (
                'R2S' if counts.get('R2S', 0) >= counts.get('R2', 0) else 'R2'
            )

    no_car = staff[staff['_eng'].ne('') & staff['_car'].eq('')]
    for eng, rows in no_car.groupby('_eng'):
        counts = rows.assign(
            _is_resolved=rows['_status'].isin(RESOLVED)
        ).groupby('_area')['_is_resolved'].sum().to_dict()
        if len(set(rows['_area'])) == 1:
            eng_owner[eng] = next(iter(set(rows['_area'])))
        else:
            eng_owner[eng] = (
                'R2S' if counts.get('R2S', 0) >= counts.get('R2', 0) else 'R2'
            )
    d['_eng_owner'] = d['_eng'].map(eng_owner).fillna('')

    # One common owner field drives R2/R2S Resolved, HC, Labor and Car KPIs.
    # Car ID rows follow the Car ID owner; no-Car rows follow the Engineer owner.
    d['_owner_area'] = d['_area']
    has_car_owner = d['_car'].ne('') & d['_car_owner'].ne('')
    d.loc[has_car_owner, '_owner_area'] = d.loc[has_car_owner, '_car_owner']
    no_car_owner = d['_car'].eq('') & d['_eng_owner'].ne('')
    d.loc[no_car_owner, '_owner_area'] = d.loc[no_car_owner, '_eng_owner']
    return d


def area_metrics(df, owner_area=None):
    # Blog / Visited / Unresolved remain with original Township.
    source_df = df
    if owner_area is not None and '_area' in df.columns:
        source_df = df[df['_area'].eq(owner_area)]

    status = source_df['_status']
    visited = int((source_df['_kind'].isin(['TKT', 'POI']) & status.isin(VISITED_TKT)).sum())
    remote = int(status.eq('resolved (auto)').sum())

    # Resolved and staffing metrics follow the shared Car ID / Engineer owner.
    owner_df = df
    if owner_area is not None and '_owner_area' in df.columns:
        owner_df = df[df['_owner_area'].eq(owner_area)]
    resolved = int(owner_df['_status'].isin(RESOLVED).sum())
    # Unresolved is the difference between the displayed Visited TKT and Resolved.
    unresolved = visited - resolved

    staff = owner_df[~owner_df['_repay'].str.contains(
        r'engr\s*leave|route\s*cancel', regex=True, na=False
    )]
    engs = set(staff['_eng'].replace('', pd.NA).dropna())
    cars = set(staff['_car'].replace('', pd.NA).dropna())
    labor_values = staff['_labor'].map(clean) if '_labor' in staff.columns else pd.Series(dtype=object)
    labor = {
        key(value) for value in labor_values
        if value and key(value) not in {'no cabler', 'no labor', 'no labour'}
    }

    by_class = {}
    for cat in ['FR-SLA / Biz TKT', 'Other TKT', 'FT-SBS', 'Install Express', 'Install POI']:
        subset = source_df[source_df['_class'].eq(cat)]
        resolved_subset = owner_df[owner_df['_class'].eq(cat)]
        by_class[cat] = {
            'blog': int(len(subset)),
            'visited': int((subset['_kind'].isin(['TKT', 'POI']) & subset['_status'].isin(VISITED_TKT)).sum()),
            'unresolved': int((subset['_kind'].isin(['TKT', 'POI']) & subset['_status'].isin(VISITED_TKT)).sum()) - int(resolved_subset['_status'].isin(RESOLVED).sum()),
            'resolved': int(resolved_subset['_status'].isin(RESOLVED).sum()),
            'remote': int(subset['_status'].eq('resolved (auto)').sum()),
        }
    return {'blog': len(source_df), 'visited': visited, 'unresolved': unresolved,
            'resolved': resolved, 'remote': remote, 'eng': len(engs),
            'car': len(cars), 'labor': len(labor), 'by_class': by_class}


def fill_area(ws, df, start_col, rows, categories, team_row, npt=False, owner_area=None):
    m = area_metrics(df, owner_area=owner_area)
    # Categories are mapped to the visible report's category columns in order.
    for offset, cat in enumerate(categories):
        c = start_col + offset
        values = [m['by_class'][cat][k] for k in ('blog', 'visited', 'unresolved', 'resolved', 'remote')]
        for row_index, (rr, value) in enumerate(zip(rows, values)):
            # Preserve Blog values from the uploaded Report Excel; update other metrics only.
            if row_index == 0:
                continue
            if row_index == 2:
                from openpyxl.utils import get_column_letter
                col_letter = get_column_letter(c)
                ws.cell(rr, c).value = f'={col_letter}{rows[1]}-{col_letter}{rows[3]}'
            else:
                ws.cell(rr, c).value = value
    # Naypyitaw (npt=True) must not collect or write Labor; preserve its Eng/Car/Resolved layout.
    ws.cell(team_row, start_col).value = m['eng']
    ws.cell(team_row, start_col + 1).value = m['car']
    if npt:
        ws.cell(team_row, start_col + 2).value = m['resolved']
    else:
        # Each distinct nonblank Contractor / Office Labour ID entry counts once.
        ws.cell(team_row, start_col + 2).value = m['labor']
        ws.cell(team_row, start_col + 3).value = m['resolved']




def car_type_metrics(df, area=None):
    """Return Cars, distinct Teams, and KPI-resolved TKT+POI by car-sharing type."""
    d = df.copy()
    if area is not None and '_area' in d.columns:
        if '_owner_area' in d.columns:
            d = d[d['_owner_area'].eq(area)].copy()
        else:
            d = d[d['_area'].eq(area)].copy()

    # Exclude staffing/car rows marked as Engr Leave or Route Cancel.
    staff = d[
        ~d['_repay'].str.contains(r'engr\s*leave|route\s*cancel', regex=True, na=False)
        & d['_car'].ne('')
        & d['_eng'].ne('')
    ].copy()

    if staff.empty:
        return {1: (0, 0, 0), 2: (0, 0, 0), 3: (0, 0, 0)}

    # Car type is based on the number of distinct engineers assigned to each Car ID.
    engineers_by_car = staff.groupby('_car')['_eng'].agg(lambda s: set(s.dropna()) - {''}).to_dict()
    car_type = {car: len(engs) for car, engs in engineers_by_car.items()}

    # Resolved TKT + POI: only KPI-resolved statuses and Task No containing TKT or POI.
    resolved_rows = d[
        d['_status'].isin(RESOLVED)
        & d['_kind'].isin(['TKT', 'POI'])
        & d['_car'].ne('')
    ].copy()
    resolved_by_car = resolved_rows.groupby('_car').size().to_dict()

    results = {}
    for n in (1, 2, 3):
        selected = {car for car, count in car_type.items() if count == n}
        teams = set()
        for car in selected:
            teams.update(engineers_by_car.get(car, set()))
        resolved_count = sum(int(resolved_by_car.get(car, 0)) for car in selected)
        results[n] = (len(selected), len(teams), resolved_count)
    return results


def fill_car_type_kpi(ws, areas):
    """Fill only the numeric cells in the existing 3 Car Type KPI table (rows 21:31)."""
    # Table columns B:H: R1, R1S, R2, R2S, MDY, R1Oth, R6Oth.
    # Each area entry is (dataframe, split-area-or-None).
    col_map = [
        ('R1', 2, None),
        ('R1S', 3, None),
        ('R2', 4, 'R2'),
        ('R2S', 5, 'R2S'),
        ('MDY', 6, None),
        ('R1Oth', 7, None),
        ('R6Oth', 8, None),
    ]
    for name, col_num, split_area in col_map:
        df = areas.get(name)
        if df is None:
            continue
        metrics = car_type_metrics(df, split_area)
        for n, rows in [(1, (21, 22, 23)), (2, (25, 26, 27)), (3, (29, 30, 31))]:
            cars, teams, resolved = metrics[n]
            for row_num, value in zip(rows, (cars, teams, resolved)):
                ws.cell(row_num, col_num).value = value



def fill_outer_city_kpi(ws, xls, r1oc_name=None, r6oc_name=None):
    """Fill only TKT Resolved, POI Resolved, and Teams for the seven outer-city rows."""
    city_rows = [
        ('Bago', 10, r1oc_name),
        ('Meikhtila', 11, r1oc_name),
        ('Taungoo', 12, r1oc_name),
        ('Magway', 13, r1oc_name),
        ('Taunggyi', 14, r6oc_name),
        ('Mawlamyine', 15, r6oc_name),
        ('Pyinmana', 16, r6oc_name),
    ]
    cache = {}
    for city, row_num, sheet_name in city_rows:
        if not sheet_name:
            continue
        if sheet_name not in cache:
            cache[sheet_name] = pd.read_excel(xls, sheet_name=sheet_name, dtype=object)
        raw = cache[sheet_name]
        city_col = col(raw, 'City')
        task_col = col(raw, 'Task No')
        status_col = col(raw, 'Task Status')
        eng_col = col(raw, 'LAN Engineer Name')
        repay_col = col(raw, 'Repay Status')
        if city_col is None:
            continue

        subset = raw[raw[city_col].map(lambda v: key(v) == key(city))].copy()
        tkt_resolved = 0
        poi_resolved = 0
        engineers = set()
        for _, record in subset.iterrows():
            task = clean(record[task_col]) if task_col else ''
            status = key(record[status_col]) if status_col else ''
            eng = clean(record[eng_col]) if eng_col else ''
            repay = key(record[repay_col]) if repay_col else ''
            if task and status in RESOLVED:
                kind = task_kind(task)
                if kind == 'TKT':
                    tkt_resolved += 1
                elif kind == 'POI':
                    poi_resolved += 1
            if eng and repay not in {'engr leave', 'route cancel', 'return cancelled', 'permanent cancelled'}:
                engineers.add(eng)

        # Existing report columns: D = TKT Resolved, F = POI Resolved, H = Teams.
        ws.cell(row_num, 4).value = tkt_resolved
        ws.cell(row_num, 6).value = poi_resolved
        ws.cell(row_num, 8).value = len(engineers)


def calculate_and_fill(pivot_bytes, report_bytes):
    xls = pd.ExcelFile(io.BytesIO(pivot_bytes), engine='openpyxl')
    # Source data uses a single R1 sheet with RE values distinguishing R1 and R1S.
    required = ['R1', 'R2', 'R6']
    missing = [s for s in required if s not in xls.sheet_names]
    if missing:
        raise ValueError('Auto_Pivot ထဲမှာ Source Sheet မတွေ့ပါ: ' + ', '.join(missing))
    raw = {s: pd.read_excel(xls, sheet_name=s, dtype=object) for s in required}
    if col(raw['R1'], 'RE') is None:
        raise ValueError("Auto_Pivot ရဲ့ R1 Sheet ထဲမှာ 'RE' Column မတွေ့ပါ။ R1 / R1S ခွဲတွက်ရန် RE Column လိုအပ်ပါတယ်။")
    frames = {s: prep_frame(df, s) for s, df in raw.items()}
    r1_combined = frames['R1']
    frames['R1'] = r1_combined[r1_combined['_re'].eq('r1')].copy()
    frames['R1S'] = r1_combined[r1_combined['_re'].eq('r1s')].copy()
    r2 = split_r2(frames['R2'])

    # Keep the complete R6 OC source for the R6Oth 3 Car Type KPI.
    # Naypyitaw's report section uses only the Zabuthiri subset.
    r6oc_name = next((s for s in ['R6 OC', 'R6OC'] if s in xls.sheet_names), None)
    if r6oc_name:
        r6oc_raw = pd.read_excel(xls, sheet_name=r6oc_name, dtype=object)
        r6oc_all = prep_frame(r6oc_raw, 'R6 OC')
        r6oc = r6oc_all[r6oc_all['_town'].map(lambda t: t == 'zabuthiri' or t.startswith('zabuthiri '))].copy()
    else:
        empty_columns = ['_task','_status','_eng','_car','_labor','_town','_service','_root','_repay','_kind','_class','_task_present']
        r6oc_all = pd.DataFrame(columns=empty_columns)
        r6oc = pd.DataFrame(columns=empty_columns)

    wb = load_workbook(io.BytesIO(report_bytes))
    if 'New CEO Lan Report' not in wb.sheetnames:
        raise ValueError("Report Excel ထဲမှာ 'New CEO Lan Report' Sheet မတွေ့ပါ")
    ws = wb['New CEO Lan Report']
    # Report's existing layout; only write data cells in the known report tables.
    # R1 table B:F, rows 39:43; R2 table N:R, rows 39:43.
    # R1S table B:F, rows 53:57; R2S table N:R, rows 53:57.
    # MDY table B:E, rows 68:72; Naypyitaw table N:Q, rows 68:72.
    fill_area(ws, frames['R1'], 2, [39,40,41,42,43], ['FR-SLA / Biz TKT','Other TKT','FT-SBS','Install Express','Install POI'], 44)
    fill_area(ws, r2, 14, [39,40,41,42,43], ['FR-SLA / Biz TKT','Other TKT','FT-SBS','Install Express','Install POI'], 44, owner_area='R2')
    fill_area(ws, frames['R1S'], 2, [53,54,55,56,57], ['FR-SLA / Biz TKT','Other TKT','FT-SBS','Install Express','Install POI'], 58)
    fill_area(ws, r2, 14, [53,54,55,56,57], ['FR-SLA / Biz TKT','Other TKT','FT-SBS','Install Express','Install POI'], 58, owner_area='R2S')
    fill_area(ws, frames['R6'], 2, [68,69,70,71,72], ['FR-SLA / Biz TKT','Other TKT','Install Express','Install POI'], 73)
    fill_area(ws, r6oc, 14, [68,69,70,71,72], ['FR-SLA / Biz TKT','Other TKT','Install Express','Install POI'], 73, npt=True)
    # Add-on: fill the existing 3 Car Type KPI table only; other report cells remain unchanged.
    r1oc_name = next((s for s in ['R1 OC', 'R1OC'] if s in xls.sheet_names), None)
    r6oc_name = next((s for s in ['R6 OC', 'R6OC'] if s in xls.sheet_names), None)
    if r1oc_name:
        r1oc_raw = pd.read_excel(xls, sheet_name=r1oc_name, dtype=object)
        r1oc = prep_frame(r1oc_raw, 'R1 OC')
    else:
        r1oc = None

    car_type_areas = {
        'R1': frames['R1'],
        'R1S': frames['R1S'],
        'R2': r2,
        'R2S': r2,
        'MDY': frames['R6'],
        'R1Oth': r1oc,
        'R6Oth': r6oc_all,
    }
    fill_car_type_kpi(ws, car_type_areas)
    # Add-on: fill only outer-city TKT Resolved, POI Resolved, and Teams cells.
    fill_outer_city_kpi(ws, xls, r1oc_name, r6oc_name)

    # Set date cells using today's date; formula cells in the report remain intact.
    report_date = date.today().strftime('%d-%b')
    for cell in ['A37','M37','A51','M51','A66','M66']:
        ws[cell] = report_date
    # Ask Excel to recalculate the Unresolved formulas when the file is opened.
    wb.calculation.fullCalcOnLoad = True
    wb.calculation.forceFullCalc = True
    wb.calculation.calcMode = 'auto'
    out = io.BytesIO()
    wb.save(out)
    wb.close()
    return out.getvalue(), {
        'R1': area_metrics(frames['R1']), 'R1S': area_metrics(frames['R1S']),
        'R2': area_metrics(r2, owner_area='R2'), 'R2S': area_metrics(r2, owner_area='R2S'),
        'MDY': area_metrics(frames['R6']), 'Naypyitaw': area_metrics(r6oc)
    }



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
.block-container{max-width:1500px;padding-top:1rem;padding-bottom:2rem}
.stApp{background:#F3F6FC;color:#14213D}
[data-testid="stSidebar"]{background:linear-gradient(180deg,#102B50,#0D2342);border-right:1px solid #193D68}
[data-testid="stSidebar"] *{color:#F8FAFC}

.sidebar-brand{padding:18px 8px 22px;text-align:center;border-bottom:1px solid rgba(255,255,255,.14);margin-bottom:18px}
.sidebar-brand .brand-icon{font-size:42px;line-height:1.2}
.sidebar-brand .brand-name{font-size:17px;font-weight:900;line-height:1.35;color:#fff;margin-top:6px}
.sidebar-menu{display:flex;flex-direction:column;gap:8px;margin:8px 0 22px}
.sidebar-menu-item{display:flex;align-items:center;gap:13px;padding:13px 14px;border-radius:12px;color:#F8FAFC;font-size:16px;font-weight:750}
.sidebar-menu-item.active{background:linear-gradient(110deg,#1976F3,#287FEA);box-shadow:0 5px 14px rgba(0,0,0,.16)}
.sidebar-menu-item .menu-icon{width:28px;text-align:center;font-size:21px}
.sidebar-menu-note{font-size:11px;color:#C7D6EA!important;text-align:center;margin:8px 0 16px}
.hero{background:linear-gradient(115deg,#1457D9 0%,#2478E8 55%,#54A5F5 100%);color:white;padding:30px 34px;border-radius:20px;margin-bottom:20px;box-shadow:0 8px 24px rgba(37,99,235,.16)}
.hero h1,.hero p{color:white!important;margin:0}.hero h1{font-size:32px;font-weight:900;letter-spacing:.2px}.hero p{margin-top:8px;color:#EAF2FF!important;font-size:16px}
.section{font-size:19px;font-weight:900;color:#172B4D;margin:18px 0 10px}
.workflow-panel{background:#FFFFFF;border:1px solid #DFE7F3;border-radius:18px;padding:18px 18px 10px;margin:14px 0 20px;box-shadow:0 4px 16px rgba(15,35,70,.05)}
.workflow-heading{font-size:23px;font-weight:900;color:#13294B;margin:0 0 14px}
.status-card{background:#FFFFFF;border:1px solid #D9E3F1;border-radius:14px;padding:16px 15px;min-height:176px;box-shadow:0 3px 12px rgba(15,35,70,.04)}
.status-card h4{font-size:12px;color:#64748B;margin:0 0 9px;font-weight:900;letter-spacing:.6px}
.status-card h3{font-size:17px;color:#14213D;margin:0 0 7px;font-weight:900}
.status-card p{font-size:13px;color:#52627A;margin:0 0 16px}
.status-pill{display:inline-block;padding:7px 12px;border-radius:30px;font-size:12px;font-weight:900;letter-spacing:.3px}
.status-green{background:#DCFCEB;color:#087443}.status-blue{background:#DBEAFE;color:#1457D9}
.status-orange{background:#FFF0D8;color:#B85B00}.status-red{background:#FEE2E2;color:#B42318}
.status-gray{background:#E9EDF4;color:#52627A}
.quick-panel{background:#FFFFFF;border:1px solid #DFE7F3;border-radius:18px;padding:18px;box-shadow:0 4px 16px rgba(15,35,70,.05);min-height:132px}
.quick-panel h3{color:#172B4D;font-weight:900;margin:0 0 10px}
[data-testid="stFileUploader"]{background:white;border:1px solid #D4DEEA;border-radius:12px;padding:12px}
div.stButton>button,div.stDownloadButton>button{min-height:46px;border-radius:11px;font-weight:800}
[data-testid="stTabs"] button{font-weight:800!important;color:#FFFFFF!important;background:#142B4A!important;border-radius:8px 8px 0 0;margin-right:4px}
[data-testid="stTabs"] button[aria-selected="true"]{background:#2563EB!important;color:#FFFFFF!important}
.excel-preview-scroll{width:100%;max-height:680px;overflow:auto;background:#FFFFFF;border:1px solid #CBD5E1;border-radius:10px;box-shadow:0 3px 12px rgba(15,23,42,.06)}
table.excel-preview{border-collapse:collapse;table-layout:fixed;width:max-content;min-width:100%;font-family:Calibri,Arial,sans-serif;font-size:12px;color:#263445}
table.excel-preview td{border:1px solid #D5DDE7;min-width:42px;max-width:360px;overflow-wrap:anywhere}
table.excel-preview .rownum{position:sticky;left:0;z-index:2;background:#EEF2F7;color:#64748B;text-align:center;font-weight:600;border:1px solid #CBD5E1;min-width:42px}
.preview-title{color:#142B4A!important;font-weight:850!important;margin:8px 0 12px}
</style><div class="hero"><h1>COMPANY AUTOMATION HUB</h1><p>Smart Workflow · Higher Productivity</p></div>''',unsafe_allow_html=True)

# Sidebar navigation: page switching only; processing remains in the existing workflow.
with st.sidebar:
    st.markdown('''
    <div class="sidebar-brand">
      <div class="brand-icon">🏢</div>
      <div class="brand-name">COMPANY<br>AUTOMATION HUB</div>
    </div>
    ''', unsafe_allow_html=True)
    _page = st.radio(
        'MAIN MENU',
        ['Dashboard', 'P P AI Agent', 'Auto_Pivot', 'Daily Report', 'Settings'],
        key='hub_main_menu',
        label_visibility='collapsed'
    )

# Dashboard summary uses existing session results only; workflow processing is unchanged.
_audit_done = st.session_state.get('audit_summary') is not None
_pivot_done = bool(st.session_state.get('pivot_output'))
_report_done = bool(st.session_state.get('daily_report_result'))

def _dashboard_status_card(step, title, description, status, css_class):
    st.markdown(
        f'<div class="status-card"><h4>DEPARTMENT</h4><h3>{step} · {title}</h3>'
        f'<p>{description}</p><div style="border-top:1px solid #E6ECF5;margin:8px 0 12px"></div>'
        f'<h4>WORKFLOW STATUS</h4><span class="status-pill {css_class}">{status}</span></div>',
        unsafe_allow_html=True
    )

if _page == 'Dashboard':
    st.markdown('<div class="workflow-panel"><div class="workflow-heading">Workflow Status</div>',unsafe_allow_html=True)
    _status_cols = st.columns(3)
    with _status_cols[0]:
        _dashboard_status_card('STEP 1','Upload Raw Excel','P P AI Agent · Excel Audit',
            'COMPLETED' if _audit_done else 'WAITING',
            'status-green' if _audit_done else 'status-orange')
    with _status_cols[1]:
        _dashboard_status_card('STEP 2','Auto_Pivot','Prepare Pivot Workbook',
            'COMPLETED' if _pivot_done else 'WAITING',
            'status-green' if _pivot_done else 'status-orange')
    with _status_cols[2]:
        _dashboard_status_card('STEP 3','Daily Report','Generate Final Report',
            'COMPLETED' if _report_done else 'WAITING',
            'status-green' if _report_done else 'status-orange')
    st.markdown('</div>',unsafe_allow_html=True)

    _quick1, _quick2 = st.columns([1.4,1])
    with _quick1:
        st.markdown('<div class="quick-panel"><h3>Quick Actions</h3><p style="color:#52627A;margin:0">P P Chat နှင့် Automated Workflow ကို အောက်ပါ Workspace မှ ဆက်လက်အသုံးပြုနိုင်ပါသည်။</p></div>',unsafe_allow_html=True)
    with _quick2:
        _overall = 'COMPLETED' if _report_done else 'PROCESSING' if _pivot_done else 'WAITING'
        _overall_css = 'status-green' if _report_done else 'status-blue' if _pivot_done else 'status-orange'
        st.markdown(f'<div class="quick-panel"><h3>System Overview</h3><p style="color:#52627A;margin:0 0 12px">Current workflow state</p><span class="status-pill {_overall_css}">{_overall}</span></div>',unsafe_allow_html=True)

elif _page == 'Auto_Pivot':
    st.markdown('<div class="section">03 / AUTO_PIVOT RESULTS</div>', unsafe_allow_html=True)
    _pivot_data = st.session_state.get('pivot_output')
    if _pivot_data:
        _counts = st.session_state.get('pivot_counts')
        if _counts:
            st.write('Processed row counts:', _counts)
        st.download_button(
            '📥 DOWNLOAD AUTO_PIVOT EXCEL', _pivot_data, 'Auto_Pivot_Processed.xlsx',
            mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
            use_container_width=True
        )
    else:
        st.info('No Result Available')
elif _page == 'Settings':
    st.markdown('<div class="section">SETTINGS</div>', unsafe_allow_html=True)
    st.info('P P AI Agent Settings ကို P P AI Agent Menu မှာ မူလအတိုင်း အသုံးပြုနိုင်ပါသည်။')

if _page == 'P P AI Agent':
    chat_tab, run_tab = st.tabs(['💬 P P Chat','⚙️ Automated Workflow'])
    with chat_tab:
        with st.sidebar:
            st.header('P P Settings')
            department=st.selectbox('Department',['General Assistant','Excel Specialist','Daily Report Officer','Data Analyst','Reporting Officer','Office Assistant'])
            model=st.selectbox('Model',['openai/gpt-oss-120b','llama-3.3-70b-versatile'],index=0)
            st.caption('Safe Mode: မူရင်းဖိုင်ကို အလိုအလျောက် မပြင်ပါ။')
        if 'messages' not in st.session_state: st.session_state.messages=[]
        if 'excel_chat_lookup' not in st.session_state: st.session_state.excel_chat_lookup=None
        if 'car_id_findings' not in st.session_state: st.session_state.car_id_findings=None
        top1,top2=st.columns([1,5])
        with top1:
            if st.button('➕ New Chat',key='pp_new_chat'): st.session_state.messages=[]; st.rerun()
        st.caption('New Chat ကိုနှိပ်ပါက ယခင်မေးခွန်းနှင့် အဖြေများကို ရှင်းလင်းပြီး စကားဝိုင်းအသစ် စတင်ပါမည်။')
        for msg in st.session_state.messages:
            with st.chat_message(msg['role']): st.markdown(msg['content'])
        prompt=st.chat_input('P P ကို အလုပ်တစ်ခုခိုင်းပါ...')
        if prompt:
            st.session_state.messages.append({'role':'user','content':prompt})
            with st.chat_message('user'): st.markdown(prompt)
            answer='API ချိတ်ဆက်မှုမရှိပါ။ GROQ_API_KEY ကို Streamlit Secrets တွင် ထည့်ပါ။'
            if GROQ_API_KEY:
                try:
                    client=Groq(api_key=GROQ_API_KEY)
                    audit_context='လက်ရှိ Session တွင် Excel Audit ရလဒ် မရှိသေးပါ။'
                    if st.session_state.get('audit_summary') is not None:
                        summary_text=pd.DataFrame(st.session_state.audit_summary).to_string(index=False)
                        findings_df=pd.DataFrame(st.session_state.audit_findings or [],columns=FINDING_COLUMNS)
                        findings_text=findings_df.head(100).to_string(index=False) if not findings_df.empty else 'Audit Findings မတွေ့ပါ။'
                        audit_context='လက်ရှိ Session ၏ အမှန်တကယ် Excel Audit Summary:\n'+summary_text+'\n\nAudit Findings (ပထမ 100 ခုအထိ):\n'+findings_text
                    excel_lookup_context=find_excel_chat_context(prompt,st.session_state.excel_chat_lookup or [])
                    car_id_context=(pd.DataFrame(st.session_state.car_id_findings or []).to_string(index=False) if st.session_state.car_id_findings else 'Car ID Potential Error မတွေ့ပါ (သို့) workbook မတင်ရသေးပါ။')
                    system_prompt=f'''You are P P, a careful AI employee. Department: {department}. Answer in Burmese when appropriate.

    ANSWER QUALITY RULES — follow strictly:
    1. Give the direct answer first. Do not begin with greetings, filler, or a long introduction.
    2. Be concise, specific, and organized. Avoid repeating the same point.
    3. Separate confirmed facts from assumptions. Never present a guess as a fact.
    4. If asked how something was checked, explain the actual checking steps in order.
    5. For Excel findings, state the total first, then Sheet | Excel Row | Task No | Missing Field | Repay Status | Action.
    6. If information is insufficient, say exactly what is missing and ask only one clear follow-up question.
    7. Match the user's question and scope. Do not add unrelated advice or features.
    8. Never claim a file was audited, edited, uploaded, deployed or verified unless actually done.

    EXCEL AUDIT RULES — follow exactly:
    1. Only LAN Engineer Name, Car ID, Task Status and City count as Missing Data.
    2. Repay Status is NOT Missing Data. It is context only.
    3. Engr Leave, Route Cancel, Re-Assigned and No Need To Go exempt missing LAN Engineer Name, Car ID and Task Status.
    4. City must ALWAYS be checked, including Engr Leave and Route Cancel rows.
    5. Rows with blank Task No are excluded from Missing Data checks.
    6. Duplicate Task No is intentionally not treated as an error.
    7. Never guess or automatically fill a missing Car ID.
    8. Explain the actual rule, finding and recommended action.
    9. When actual audit results are present, use them. Mention Sheet, Excel Row, Task No, missing field and Repay Status when available.
    10. Do not invent findings or claim a workbook was audited if no audit results are available.
    11. Do not overwrite original files or take external actions without permission.
    12. For Engineer Name and Car ID questions, use ONLY matching workbook rows below. Report Car ID exactly as shown, mention Region/Sheet, and say when no matching record exists.
    13. If the same Engineer has 2 or more distinct Car IDs in the same Region, identify Potential Error and list the Car IDs. Do not combine different Regions.
    14. Blank Header Findings checks Row 1 of every sheet; report Sheet, Column and Cell. Do not search for black headers.
    15. Missing Task No Audit applies only when Task Status exists and Task No is blank.

    WORKBOOK LOOKUP DATA FOR THIS QUESTION:
    {excel_lookup_context}

    CAR ID POTENTIAL ERROR DATA:
    {car_id_context}

    CURRENT AUDIT DATA:
    {audit_context}
    '''
                    history=[{'role':'system','content':system_prompt}]+[{'role':m['role'],'content':m['content']} for m in st.session_state.messages[-12:]]
                    response=client.chat.completions.create(model=model,messages=history,temperature=0.1,max_tokens=700)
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
                    audit_upload=BytesIO(raw_file.getvalue())
                    summary,findings=audit_excel(audit_upload)
                    st.session_state.audit_summary=summary; st.session_state.audit_findings=findings
                    st.session_state.excel_chat_lookup=build_excel_chat_lookup(BytesIO(raw_file.getvalue()))
                    st.session_state.car_id_findings=audit_multiple_car_ids(BytesIO(raw_file.getvalue()))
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
                        st.caption('STEP 2 မှ ထွက်လာသော Auto_Pivot Excel ကို အလိုအလျောက် အသုံးပြုပါမည်။ Report Excel ကိုသာ တင်ပေးပါ။')
                        report_file = st.file_uploader('ဖြည့်စေချင်တဲ့ Report Excel ကိုရွေးပါ', type=['xlsx'], key='hub_daily_report_upload')
                        if report_file:
                            st.info(f'Report Excel: {report_file.name} · {report_file.size:,} bytes')
                        if st.button('⚡ GENERATE DAILY REPORT', type='primary', use_container_width=True, disabled=not bool(report_file)):
                            try:
                                with st.status('Daily Report ကို ပြင်ဆင်နေပါသည်…', expanded=True) as process_status:
                                    st.write('① STEP 2 မှ Auto_Pivot workbook ကို ရယူနေပါသည်။')
                                    st.write('② Report Excel နှင့် KPI များကို တွက်ချက်နေပါသည်။')
                                    report_result, report_metrics = calculate_and_fill(
                                        st.session_state.pivot_output, report_file.getvalue()
                                    )
                                    st.write('③ Report Excel ထဲသို့ ရလဒ်များ ဖြည့်သွင်းနေပါသည်။')
                                    process_status.update(label='Daily Report ပြီးဆုံးပါပြီ။', state='complete', expanded=False)
                                st.session_state['daily_report_result'] = report_result
                                st.session_state['daily_report_metrics'] = report_metrics
                                st.session_state['daily_report_filename'] = 'Daily_Report_Filled.xlsx'
                                st.success('✅ Daily Report ကို အောင်မြင်စွာ ပြင်ဆင်ပြီးပါပြီ။')
                            except Exception as e:
                                st.session_state.pop('daily_report_result', None)
                                st.error(f'Daily Report ဖြည့်ရာတွင် Error ဖြစ်နေပါတယ်: {e}')
                        if st.session_state.get('daily_report_result'):
                            st.markdown('**Daily Report ထုတ်ပြီးပါပြီ။ အောက်တွင် Preview နှင့် Download လုပ်နိုင်ပါသည်။**')
            else:
                st.caption('Raw Excel အသစ်တင်ပါက အရင် Audit ရလဒ်ကို အသုံးမပြုပါ။')
        else:
            st.caption('Raw Excel ကိုတင်ပြီး Audit လုပ်ပါ။ Audit PASS မဖြစ်မချင်း Auto_Pivot ကို မလုပ်ဆောင်ပါ။')

if _page == 'Daily Report':
    # ---------- Integrated Daily Report preview and final download ----------
    # Excel-style preview renderer (UI only; does not modify the generated workbook).
    def _excel_color(color, fallback):
        if color is None:
            return fallback
        try:
            if color.type == 'rgb' and color.rgb:
                value = str(color.rgb)[-6:]
                return '#' + value
            if color.type == 'indexed' and color.indexed is not None:
                indexed = {0: '#000000', 1: '#FFFFFF', 2: '#FF0000', 3: '#00FF00',
                           4: '#0000FF', 5: '#FFFF00', 6: '#FF00FF', 7: '#00FFFF',
                           8: '#000000', 9: '#FFFFFF'}
                return indexed.get(color.indexed, fallback)
        except Exception:
            pass
        return fallback


    def _preview_formula_values(workbook, cached_workbook=None, target_ranges=None):
        """Evaluate only formula cells that are actually rendered in the preview."""
        import ast
        import operator
        from openpyxl.utils.cell import range_boundaries

        values, active = {}, set()
        binary = {ast.Add: operator.add, ast.Sub: operator.sub,
                  ast.Mult: operator.mul, ast.Div: operator.truediv}

        def number(value):
            if value is None or value == '':
                return 0
            if isinstance(value, (int, float, bool)):
                return value
            try:
                return float(str(value).replace(',', ''))
            except (TypeError, ValueError):
                return 0

        def cell_value(sheet, address):
            key = (sheet, address)
            if key in values:
                return values[key]
            if key in active:
                return None
            active.add(key)
            try:
                if sheet not in workbook.sheetnames:
                    return None
                cell = workbook[sheet][address]
                value = cell.value
                if isinstance(value, str) and value.startswith('='):
                    value = formula_value(value[1:], sheet)
                if value is None and cached_workbook is not None:
                    if sheet in cached_workbook.sheetnames:
                        value = cached_workbook[sheet][address].value
                values[key] = value
                return value
            finally:
                active.discard(key)

        def formula_value(formula, current_sheet):
            # Support IFERROR(expression, fallback), including nested parentheses.
            # This is preview-only evaluation; the downloadable workbook is unchanged.
            stripped = formula.strip()
            if stripped.upper().startswith('IFERROR(') and stripped.endswith(')'):
                inner = stripped[stripped.find('(') + 1:-1]
                depth = 0
                split_at = None
                for index, char in enumerate(inner):
                    if char == '(':
                        depth += 1
                    elif char == ')':
                        depth -= 1
                    elif char == ',' and depth == 0:
                        split_at = index
                        break
                if split_at is not None:
                    try:
                        primary = formula_value(inner[:split_at].strip(), current_sheet)
                        if primary is not None and not (
                            isinstance(primary, str) and primary.startswith('#')
                        ):
                            return primary
                    except Exception:
                        pass
                    fallback = inner[split_at + 1:].strip()
                    # IFERROR text fallbacks (for example, "0.00%") are literal
                    # display values, not arithmetic expressions. Return them
                    # directly so the preview never leaves the cell blank.
                    if len(fallback) >= 2 and fallback[0] == '"' and fallback[-1] == '"':
                        return fallback[1:-1].replace('""', '"')
                    try:
                        return formula_value(fallback, current_sheet)
                    except Exception:
                        try:
                            return float(fallback)
                        except ValueError:
                            return fallback
            # SUM supports single cells, comma-separated cells, and ranges.
            # Examples: SUM(E70), SUM(N68,O68), SUM(A1:B4).
            sum_re = re.compile(r"(?i)SUM\(([^()]*)\)")
            ref_re = re.compile(
                r"^(?:(?:'([^']+)'|([A-Za-z0-9_ ]+))!)?\$?([A-Z]{1,3})\$?(\d+)"
                r"(?::\$?([A-Z]{1,3})\$?(\d+))?$"
            )
            def sum_cells(match):
                args, total = match.group(1), 0
                # SUM arguments are split only at top-level commas.
                for item in args.split(','):
                    ref = ref_re.fullmatch(item.strip())
                    if not ref:
                        raise ValueError('Unsupported SUM argument')
                    sheet = ref.group(1) or (ref.group(2).strip() if ref.group(2) else current_sheet)
                    if sheet not in workbook.sheetnames:
                        raise ValueError('Unknown worksheet in SUM')
                    c1, r1 = ref.group(3), int(ref.group(4))
                    c2 = ref.group(5) or c1
                    r2 = int(ref.group(6)) if ref.group(6) else r1
                    min_col, min_row, max_col, max_row = range_boundaries(f'{c1}{r1}:{c2}{r2}')
                    for row in workbook[sheet].iter_rows(min_row=min_row, max_row=max_row,
                                                          min_col=min_col, max_col=max_col):
                        for cell in row:
                            total += number(cell_value(sheet, cell.coordinate))
                return str(total)
            expression = sum_re.sub(sum_cells, formula)

            # Sheet-qualified references first, then references on the current sheet.
            qualified = re.compile(r"(?:'([^']+)'|([A-Za-z0-9_ ]+))!\$?([A-Z]{1,3})\$?(\d+)")
            def qualified_ref(match):
                sheet = match.group(1) or match.group(2).strip()
                return str(number(cell_value(sheet, match.group(3) + match.group(4))))
            expression = qualified.sub(qualified_ref, expression)
            local = re.compile(r'(?<![A-Za-z0-9_])\$?([A-Z]{1,3})\$?(\d+)(?![A-Za-z0-9_])')
            def local_ref(match):
                return str(number(cell_value(current_sheet, match.group(1) + match.group(2))))
            expression = local.sub(local_ref, expression)
            try:
                tree = ast.parse(expression, mode='eval')
                def calc(node):
                    if isinstance(node, ast.Expression):
                        return calc(node.body)
                    if isinstance(node, ast.Constant) and isinstance(node.value, (int, float)):
                        return node.value
                    if isinstance(node, ast.BinOp) and type(node.op) in binary:
                        return binary[type(node.op)](calc(node.left), calc(node.right))
                    if isinstance(node, ast.UnaryOp) and isinstance(node.op, (ast.UAdd, ast.USub)):
                        return calc(node.operand) if isinstance(node.op, ast.UAdd) else -calc(node.operand)
                    raise ValueError('Unsupported preview formula')
                return calc(tree)
            except ZeroDivisionError:
                return '#DIV/0!'
            except Exception:
                return None

        # Only inspect formula cells inside the visible preview ranges. This avoids
        # walking every used cell in the workbook on every Streamlit rerun.
        for sheet_name, ranges in (target_ranges or {}).items():
            if sheet_name not in workbook.sheetnames:
                continue
            sheet = workbook[sheet_name]
            for cell in sheet._cells.values():
                if not (isinstance(cell.value, str) and cell.value.startswith('=')):
                    continue
                if any(min_row <= cell.row <= max_row and min_col <= cell.column <= max_col
                       for min_row, max_row, min_col, max_col in ranges):
                    cell_value(sheet_name, cell.coordinate)
        return values


    def _excel_preview_html(ws, cached_ws=None, min_row=1, max_row=None, min_col=1, max_col=None, formula_values=None):
        import html
        from openpyxl.utils import get_column_letter

        first_row, first_col = max(1, min_row), max(1, min_col)
        # Excel formatting can inflate max_row/max_column far beyond real content.
        # Use instantiated non-empty cells to determine the visible worksheet bounds.
        content_last_row = first_row
        content_last_col = first_col
        for cell in ws._cells.values():
            if cell.value is not None:
                if cell.row > content_last_row:
                    content_last_row = cell.row
                if cell.column > content_last_col:
                    content_last_col = cell.column
        # A merged cell can extend beyond its populated top-left cell, so include
        # merged-range endpoints while keeping explicitly requested preview bounds.
        merged_content_last_row = max(
            (rng.max_row for rng in ws.merged_cells.ranges), default=content_last_row
        )
        merged_content_last_col = max(
            (rng.max_col for rng in ws.merged_cells.ranges), default=content_last_col
        )
        content_last_row = max(content_last_row, merged_content_last_row)
        content_last_col = max(content_last_col, merged_content_last_col)
        last_row = min(max_row or content_last_row, content_last_row)
        last_col = min(max_col or content_last_col, content_last_col)

        # Only expand merged cells that intersect this preview's visible rectangle.
        merged_starts = {}
        merged_children = set()
        for merged in ws.merged_cells.ranges:
            m_min_col, m_min_row, m_max_col, m_max_row = merged.bounds
            if (m_max_row < first_row or m_min_row > last_row or
                    m_max_col < first_col or m_min_col > last_col):
                continue
            merged_starts[(m_min_row, m_min_col)] = (m_max_row - m_min_row + 1, m_max_col - m_min_col + 1)
            for rr in range(max(m_min_row, first_row), min(m_max_row, last_row) + 1):
                for cc in range(max(m_min_col, first_col), min(m_max_col, last_col) + 1):
                    if (rr, cc) != (m_min_row, m_min_col):
                        merged_children.add((rr, cc))

        colgroup = ['<col style="width:42px">']
        for c in range(first_col, last_col + 1):
            width = ws.column_dimensions[get_column_letter(c)].width
            px = max(42, min(360, int((width or 12) * 7)))
            colgroup.append(f'<col style="width:{px}px">')

        rows_html = []
        for r in range(first_row, last_row + 1):
            height = ws.row_dimensions[r].height
            row_style = f'height:{max(18, min(120, int(height * 1.35)))}px;' if height else ''
            cells = [f'<th class="rownum" style="{row_style}">{r}</th>']
            for c in range(first_col, last_col + 1):
                if (r, c) in merged_children:
                    continue
                # Reuse instantiated cells instead of creating thousands of empty
                # openpyxl Cell objects while rendering a large worksheet rectangle.
                cell = ws._cells.get((r, c))
                if cell is None:
                    cells.append('<td></td>')
                    continue
                value = cell.value
                if isinstance(value, str) and value.startswith('='):
                    calculated = (formula_values or {}).get((ws.title, cell.coordinate))
                    if calculated is not None:
                        value = calculated
                    elif cached_ws is not None:
                        cached_value = cached_ws._cells.get((r, c)).value if (r, c) in cached_ws._cells else None
                        if cached_value is not None:
                            value = cached_value
                        else:
                            # Never expose formula source text in the UI preview.
                            value = ''
                    else:
                        value = ''
                    # The formula's explicit IFERROR fallback can declare a
                    # percentage display even when the template cell is General.
                    if (isinstance(value, (int, float)) and
                            'IFERROR' in cell.value.upper() and
                            re.search(r'"\s*0\.0+%\s*"', cell.value)):
                        value = f'{float(value) * 100:.2f}%'
                if isinstance(value, (int, float)) and cell.number_format and cell.number_format != 'General':
                    # Respect Excel percentage formats in the preview (e.g. 1.0
                    # with 0.00% must display as 100.00%, not 1.00).
                    number_format = cell.number_format.split(';', 1)[0]
                    if '%' in number_format:
                        decimals = re.search(r'\.(0+)', number_format)
                        places = len(decimals.group(1)) if decimals else 0
                        value = f'{float(value) * 100:.{places}f}%'
                    else:
                        decimals = re.search(r'\.(0+)', number_format)
                        if decimals:
                            value = f'{float(value):.{len(decimals.group(1))}f}'
                        elif isinstance(value, float) and value.is_integer():
                            value = int(value)
                text_value = '' if value is None else html.escape(str(value)).replace('\\n', '<br>')
                style = []
                fill = cell.fill
                if fill and fill.fill_type:
                    bg = _excel_color(fill.fgColor, '#FFFFFF')
                    style.append(f'background:{bg}')
                font = cell.font
                style.append(f'color:{_excel_color(font.color, "#263445")}')
                style.append(f'font-size:{max(9, min(24, int(font.sz or 10)))}px')
                style.append('font-weight:700' if font.bold else 'font-weight:400')
                if font.italic:
                    style.append('font-style:italic')
                if font.underline:
                    style.append('text-decoration:underline')
                align = cell.alignment
                style.append('text-align:' + (align.horizontal or 'left'))
                style.append('vertical-align:' + ('middle' if align.vertical in (None, 'center') else align.vertical))
                style.append('white-space:pre-wrap')
                style.append('padding:4px 7px')
                for side_name in ('left', 'right', 'top', 'bottom'):
                    side = getattr(cell.border, side_name)
                    if side and side.style:
                        color = _excel_color(side.color, '#64748B')
                        border_width = '2px' if side.style in ('medium', 'thick', 'double') else '1px'
                        style.append(f'border-{side_name}:{border_width} solid {color}')
                if cell.number_format and isinstance(value, (int, float)):
                    pass
                rowspan, colspan = merged_starts.get((r, c), (1, 1))
                spans = (f' rowspan="{rowspan}"' if rowspan > 1 else '') + (f' colspan="{colspan}"' if colspan > 1 else '')
                cells.append(f'<td{spans} style="{";".join(style)}">{text_value}</td>')
            rows_html.append('<tr>' + ''.join(cells) + '</tr>')

        return (
            '<div class="excel-preview-scroll"><table class="excel-preview"><colgroup>'
            + ''.join(colgroup) + '</colgroup><tbody>' + ''.join(rows_html)
            + '</tbody></table></div>'
        )


    # Keep the generated workbook in session state so users can switch preview tabs
    # without running the calculation again.
    if st.session_state.get('daily_report_result'):
        result = st.session_state['daily_report_result']
        metrics = st.session_state.get('daily_report_metrics', {})
        st.markdown('<div class="section">03 / REPORT PREVIEW</div>', unsafe_allow_html=True)
        st.caption('မူရင်း Excel Sheet ရဲ့ Formatting နဲ့ Layout ကို ထိန်းသိမ်းပြီး Preview ပြထားပါသည်။')

        try:
            # openpyxl does not preserve calculated formula caches when saving the
            # generated workbook. Loading a second data_only copy therefore adds a
            # large amount of preview startup time without providing usable values.
            preview_wb = load_workbook(io.BytesIO(result), data_only=False, read_only=False)
            cached_wb = None
            sheet_names = preview_wb.sheetnames
            main_sheet = 'New CEO Lan Report' if 'New CEO Lan Report' in sheet_names else sheet_names[0]

            def find_sheet(tokens):
                for sheet_name in sheet_names:
                    normalized = sheet_name.casefold().replace('_', ' ').replace('-', ' ')
                    if any(token in normalized for token in tokens):
                        return sheet_name
                return None

            regional_sheets = [name for name in sheet_names if name != main_sheet and any(
                token in name.casefold() for token in [
                    'regional', 'region', 'detail kpi', 'outer city', 'r1 oc', 'r6 oc',
                    'mdy', 'naypyitaw', 'npwn'
                ]
            )]
            # Evaluate only formulas inside the visible report sections. The main
            # sheet contains Daily Report, 3 Car Type KPI, and the regional % rows.
            # Separate regional sheets are evaluated only because they are rendered.
            # The Daily Report tab renders the full main worksheet, not only the
            # three previously listed blocks. Include all populated main-sheet
            # coordinates so formulas in MDY/Naypyitaw KPI rows below row 73 are
            # evaluated too. Iteration below still visits only instantiated cells.
            main_populated = [
                cell for cell in preview_wb[main_sheet]._cells.values()
                if cell.value is not None
            ]
            main_last_row = max((cell.row for cell in main_populated), default=1)
            main_last_col = max((cell.column for cell in main_populated), default=1)
            preview_ranges = {
                main_sheet: [(1, max(1, main_last_row), 1, max(1, main_last_col))]
            }
            for region_name in regional_sheets:
                region_populated = [
                    cell for cell in preview_wb[region_name]._cells.values()
                    if cell.value is not None
                ]
                region_last_row = max((cell.row for cell in region_populated), default=1)
                region_last_col = max((cell.column for cell in region_populated), default=1)
                preview_ranges[region_name] = [(1, max(1, region_last_row),
                                                1, max(1, region_last_col))]

            # Cache calculated preview values for this exact output workbook so
            # Streamlit reruns do not repeat the same formula evaluation.
            preview_key = hashlib.sha1(result).hexdigest()
            if st.session_state.get('daily_report_preview_formula_key') == preview_key:
                preview_formula_values = st.session_state.get('daily_report_preview_formula_values', {})
            else:
                preview_formula_values = _preview_formula_values(
                    preview_wb, cached_wb, target_ranges=preview_ranges
                )
                st.session_state['daily_report_preview_formula_key'] = preview_key
                st.session_state['daily_report_preview_formula_values'] = preview_formula_values

            # Render each preview table once per generated workbook; Streamlit reruns
            # can then reuse the HTML instead of rebuilding large worksheet tables.
            preview_html_key = preview_key
            preview_html_cache = st.session_state.get('daily_report_preview_html_cache', {})
            if preview_html_key not in preview_html_cache:
                kpi_ws = preview_wb[main_sheet]
                region_html = []
                if regional_sheets:
                    for region_sheet in regional_sheets:
                        region_html.append((region_sheet, _excel_preview_html(
                            preview_wb[region_sheet], None,
                            formula_values=preview_formula_values
                        )))
                else:
                    region_html.append((None, _excel_preview_html(
                        preview_wb[main_sheet], None, min_row=36, max_row=73,
                        formula_values=preview_formula_values
                    )))
                preview_html_cache[preview_html_key] = {
                    'daily': _excel_preview_html(
                        preview_wb[main_sheet], None,
                        formula_values=preview_formula_values
                    ),
                    'car': _excel_preview_html(
                        kpi_ws, None, min_row=20, max_row=32,
                        min_col=1, max_col=8, formula_values=preview_formula_values
                    ),
                    'regions': region_html,
                }
                # Keep only the latest generated workbook's HTML to limit session memory.
                st.session_state['daily_report_preview_html_cache'] = {
                    preview_html_key: preview_html_cache[preview_html_key]
                }
            rendered_preview = preview_html_cache[preview_html_key]

            tab_daily, tab_car, tab_region = st.tabs([
                '📋 Daily Report', '🚘 3 Car Type KPI', '🌏 Regional Reports'
            ])
            with tab_daily:
                st.markdown('<h3 class="preview-title">📋 Daily Report</h3>', unsafe_allow_html=True)
                st.caption(f'Source sheet: {main_sheet} · Excel-style worksheet preview')
                st.markdown(rendered_preview['daily'], unsafe_allow_html=True)

            with tab_car:
                st.markdown('<h3 class="preview-title">🚘 3 Car Type KPI</h3>', unsafe_allow_html=True)
                st.caption('R1 · R1S · R2 · R2S · MDY · R1Oth · R6Oth')
                st.markdown(rendered_preview['car'], unsafe_allow_html=True)

            with tab_region:
                st.markdown('<h3 class="preview-title">🌏 Regional Reports</h3>', unsafe_allow_html=True)
                if regional_sheets:
                    for region_sheet, region_html_content in rendered_preview['regions']:
                        with st.expander(region_sheet, expanded=True):
                            st.markdown(region_html_content, unsafe_allow_html=True)
                else:
                    st.caption(f'Source sheet: {main_sheet} · Regional report sections')
                    st.markdown(rendered_preview['regions'][0][1], unsafe_allow_html=True)
            preview_wb.close()
            if cached_wb is not None:
                cached_wb.close()
        except Exception as e:
            st.warning(f'Preview ပြသရာတွင် အခက်အခဲရှိနေပါသည်: {e}')

        st.markdown('<div class="section">04 / DOWNLOAD FINAL REPORT</div>', unsafe_allow_html=True)
        st.download_button(
            '⬇️ DOWNLOAD FILLED REPORT EXCEL', data=result,
            file_name='Daily_Report_Filled.xlsx',
            mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
            type='primary', use_container_width=True
        )

    st.caption('Safe Mode · မူရင်း Raw Excel ကို မပြင်ပါ။ Audit finding တစ်ခုခုရှိလျှင် Workflow ကို ရပ်ထားသည်။')
