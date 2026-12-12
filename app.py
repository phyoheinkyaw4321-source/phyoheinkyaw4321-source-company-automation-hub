import io, re, shutil, zipfile, tempfile, os
from pathlib import Path
import pandas as pd
import streamlit as st
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter

st.set_page_config(page_title="Auto Pivot Report", page_icon="📊", layout="wide")

# Password protection is intentionally kept. Set the same password in
# Streamlit Secrets as APP_PASSWORD (or environment variable APP_PASSWORD).
APP_PASSWORD = st.secrets.get("APP_PASSWORD", os.getenv("APP_PASSWORD", ""))

if "authenticated" not in st.session_state:
    st.session_state.authenticated = False

if APP_PASSWORD:
    if not st.session_state.authenticated:
        st.title("🔐 Auto Pivot Report")
        st.caption("Password ထည့်ပြီး Report ကိုအသုံးပြုပါ")
        pw = st.text_input("Password", type="password")
        if st.button("Login", type="primary", use_container_width=True):
            if pw == APP_PASSWORD:
                st.session_state.authenticated = True
                st.rerun()
            else:
                st.error("Password မှားနေပါတယ်")
        st.stop()
else:
    st.warning("APP_PASSWORD ကို Streamlit Secrets မှာ ထည့်ထားပါ။ Password protection ကို မဖယ်ထားပါ။")
    st.stop()

RAW_SHEETS = ["R1","R1S","R2","R6","R1 OC","R6 OC"]
R2S_TOWNSHIPS = {"kamaryut","dagon myothit north","sanchaung","kyeemyindaing","lanmadaw","pabedan","pazundaung","kyauktada","latha","botahtaung"}

def norm(v): return "" if pd.isna(v) else str(v).strip()
def key(v): return re.sub(r"\s+"," ",norm(v)).lower()

def task_type(v):
    t=norm(v).upper()
    return "TKT" if "TKT" in t else ("POI" if "POI" in t else "")

def classification(t, service, root):
    t,s,r=norm(t).upper(),norm(service).upper(),norm(root).upper()
    if t=="TKT":
        if "FR-SLA" in s or "BIZ" in s: return "FR-SLA / Biz TKT"
        if "INSTALLATION TYPE CHANGE" in r: return "FR-SLA / Biz TKT"
        if "FT-SBS" in r: return "FT-SBS"
        return "Other TKT"
    if t=="POI": return "Install Express" if "EXPRESS" in r else "Install POI"
    return ""

def process(df, is_r2=False):
    df=df.dropna(how="all").reset_index(drop=True).copy()
    for c in ["TKT / POI","Classification","RC","RE"]:
        if c in df.columns: df.drop(columns=c,inplace=True)

    service=next((c for c in df.columns if key(c)=="service area"),None)
    task=next((c for c in df.columns if key(c)=="task no"),None)
    root=next((c for c in df.columns if key(c)=="root cause"),None)
    if not task:
        raise ValueError("Task No column မတွေ့ပါ")
    tt=df[task].map(task_type)
    cc=[classification(t,s,r) for t,s,r in zip(tt,
        df[service].map(norm) if service else [""]*len(df),
        df[root].map(norm) if root else [""]*len(df))]
    pos=df.columns.get_loc(service)+1 if service else 0
    df.insert(pos,"TKT / POI",tt); df.insert(pos+1,"Classification",cc)

    car=next((c for c in df.columns if key(c)=="car id"),None)
    eng=next((c for c in df.columns if key(c)=="lan engineer name"),None)
    repay=next((c for c in df.columns if key(c)=="repay status"),None)
    if car and eng:
        tmp=pd.DataFrame({"car":df[car].map(norm),"eng":df[eng].map(norm)})
        if repay:
            excluded=df[repay].map(norm).str.lower().str.contains(r"engr\s*leave|route\s*cancel",regex=True,na=False)
            tmp=tmp[~excluded]
        tmp=tmp[(tmp.car!="")&(tmp.eng!="")]
        counts=tmp.groupby("car").eng.apply(lambda s:len(set(s))).to_dict()
        rc=[]
        for x in df[car].map(norm):
            n=counts.get(x,0)
            rc.append("" if not x else ("Car Share Plus" if n>=3 else "Car Share" if n==2 else "One Car" if n==1 else ""))
        df.insert(df.columns.get_loc(car),"RC",rc)

    if is_r2:
        township=next((c for c in df.columns if key(c)=="township"),None)
        if township:
            vals=[]
            for x in df[township]:
                t=key(x)
                if not t:
                    vals.append(""); continue
                base=re.split(r"\s*\(|\s+ward\b",t,maxsplit=1)[0].strip()
                vals.append("R2S" if (t in R2S_TOWNSHIPS or base in R2S_TOWNSHIPS) else "R2")
            df.insert(df.columns.get_loc(township)+1,"RE",vals)
    return df

def build_workbook(raw_bytes, template_path):
    raw_stream=io.BytesIO(raw_bytes)
    xls=pd.ExcelFile(raw_stream)
    out=Path(tempfile.mktemp(suffix=".xlsx"))
    shutil.copy2(template_path,out)
    wb=load_workbook(out)
    used={}

    aliases={"R1 OC":["R1 OC","R1OC"],"R6 OC":["R6 OC","R6OC"]}
    for logical in RAW_SHEETS:
        actual=logical
        if actual not in xls.sheet_names and logical in aliases:
            actual=next((a for a in aliases[logical] if a in xls.sheet_names),None)
        if actual not in xls.sheet_names or logical not in wb.sheetnames:
            continue
        raw_stream.seek(0)
        df=process(pd.read_excel(raw_stream,sheet_name=actual),is_r2=(logical=="R2"))
        ws=wb[logical]
        headers=[ws.cell(1,c).value for c in range(1,ws.max_column+1)]
        hmap={key(v):i+1 for i,v in enumerate(headers) if v is not None}
        # Clear every old data row first: no previous-day rows remain.
        if ws.max_row >= 2:
            for row in ws.iter_rows(min_row=2,max_row=ws.max_row,max_col=ws.max_column):
                for cell in row:
                    cell.value=None
        for ri,row in enumerate(df.to_dict("records"),start=2):
            for col,val in row.items():
                ci=hmap.get(key(col))
                if ci:
                    cell=ws.cell(ri,ci)
                    cell.value=val
                    if key(col)=="task status": cell.number_format="General"
        for hname,ci in hmap.items():
            if hname=="task status":
                for rr in range(2,max(2,len(df)+1)):
                    ws.cell(rr,ci).number_format="General"
        ws.auto_filter.ref=f"A1:{get_column_letter(ws.max_column)}{max(2,len(df)+1)}"
        used[logical]=len(df)

    wb.save(out); wb.close()

    # Preserve the original Excel PivotTables exactly.  openpyxl is used only
    # to prepare the raw worksheet cells; its rewritten workbook package is
    # NOT used as the final workbook because that can invalidate PivotTables.
    prepared = out.with_suffix(".prepared.xlsx")
    out.replace(prepared)

    import xml.etree.ElementTree as ET
    main_ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    rel_ns = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    pkg_rel_ns = "http://schemas.openxmlformats.org/package/2006/relationships"

    # Resolve the actual worksheet XML paths from the original template.
    with zipfile.ZipFile(template_path, "r") as ztemplate:
        workbook_root = ET.fromstring(ztemplate.read("xl/workbook.xml"))
        rel_root = ET.fromstring(ztemplate.read("xl/_rels/workbook.xml.rels"))
        targets = {
            rel.attrib["Id"]: rel.attrib["Target"]
            for rel in rel_root.findall(f"{{{pkg_rel_ns}}}Relationship")
        }
        sheet_parts = {}
        for sh in workbook_root.find(f"{{{main_ns}}}sheets"):
            rid = sh.attrib[f"{{{rel_ns}}}id"]
            target = targets[rid].lstrip("/")
            sheet_parts[sh.attrib["name"]] = target if target.startswith("xl/") else "xl/" + target

    # These are the cache IDs actually present in Auto_Pivot_Live.
    # There is deliberately no cache ID 2 in this workbook.
    cache_map = {1: "R1", 3: "R2", 4: "R6", 5: "R1 OC", 6: "R6 OC"}
    tmp = out.with_suffix(".final.xlsx")
    with zipfile.ZipFile(template_path, "r") as ztemplate, \
         zipfile.ZipFile(prepared, "r") as zprepared, \
         zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
        prepared_names = set(zprepared.namelist())
        for item in ztemplate.infolist():
            name = item.filename
            data = ztemplate.read(name)

            # Replace only source-data worksheet XMLs that exist in this template.
            source_sheet = next((sheet for sheet in RAW_SHEETS
                                 if sheet_parts.get(sheet) == name), None)
            if source_sheet and name in prepared_names:
                data = zprepared.read(name)

            cache_match = re.fullmatch(r"xl/pivotCache/pivotCacheDefinition(\d+)\.xml", name)
            if cache_match:
                cache_id = int(cache_match.group(1))
                sheet = cache_map.get(cache_id)
                if sheet and sheet in used and sheet in sheet_parts:
                    # Use the processed row count, not the stale worksheet dimension.
                    source_wb = load_workbook(prepared, read_only=True, data_only=False)
                    source_ws = source_wb[sheet]
                    last_col = get_column_letter(source_ws.max_column)
                    source_wb.close()
                    ref = f"A1:{last_col}{max(1, used[sheet] + 1)}"
                    xml = data.decode("utf-8")
                    xml = re.sub(
                        r'<worksheetSource\b[^>]*/>',
                        f'<worksheetSource ref="{ref}" sheet="{sheet}"/>',
                        xml, count=1
                    )
                    xml = re.sub(r'\brefreshOnLoad="[^"]*"', '', xml)
                    xml = re.sub(r'\benableRefresh="[^"]*"', '', xml)
                    xml = xml.replace(
                        "<pivotCacheDefinition ",
                        '<pivotCacheDefinition refreshOnLoad="1" enableRefresh="1" ',
                        1
                    )
                    data = xml.encode("utf-8")

            zout.writestr(item, data)

    prepared.unlink(missing_ok=True)
    out.unlink(missing_ok=True)
    tmp.replace(out)
    return out.read_bytes(), used

st.title("📊 Auto Pivot Report")
st.caption("Raw Excel → RUN → Daily/Historical report — previous-day rows are cleared first")
template=Path(__file__).with_name("Auto_Pivot_Live_25-Nov_R1_Combined_FIXED.xlsx")
if not template.exists():
    st.error("Template Excel မတွေ့ပါ။ app.py နဲ့ template Excel ကို GitHub repo တစ်ခုထဲမှာထားပါ။")
    st.stop()

uploaded=st.file_uploader("📁 Raw Excel (.xlsx)",type=["xlsx"])
if uploaded and st.button("▶ RUN REPORT",type="primary",use_container_width=True):
    with st.spinner("Report + Pivot ကိုပြင်နေပါတယ်..."):
        try:
            data,counts=build_workbook(uploaded.getvalue(),template)
            st.session_state["out"]=data
            st.session_state["counts"]=counts
            st.success("✅ ပြီးပါပြီ — လက်ရှိ Raw တစ်နေ့စာပဲ ထည့်ထားပါတယ်။")
        except Exception as e:
            st.error(f"Error: {e}")

if "out" in st.session_state:
    st.write("### Processed sheets")
    st.write(st.session_state["counts"])
    st.download_button("⬇️ Download Live Pivot Excel",data=st.session_state["out"],file_name="Auto_Pivot_Live.xlsx",mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",use_container_width=True)
    st.info("Excel ကိုဖွင့်ပါ။ မူရင်း Auto_Pivot_Live PivotTable ဖွဲ့စည်းပုံကို ထိန်းထားပြီး Refresh on Open ဖွင့်ထားပါတယ်။")
