
import streamlit as st
import re, zipfile, tempfile, shutil, subprocess, io
from pathlib import Path
from pypdf import PdfReader
from docx import Document
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

st.set_page_config(page_title="CV Screener", page_icon="📄", layout="wide")
st.title("📄 CV Screener")
st.caption("Upload CVs, ZIP/RAR packages or individual documents. Extract candidate details and screen against a job description.")

DEFAULT_JD = """Position: Order Booker
Location: Multan
Minimum Experience: 2 years
Preferred: FMCG, distribution, order booking, field sales
Education: Matric / Intermediate or above
Preferred: motorcycle / field mobility"""

FIELDS = [
    "Candidate Name","Mobile","Email","City / Location","Qualification",
    "Total Experience (Years)","Current / Latest Job","Current / Latest Company",
    "Previous Companies","Relevant FMCG / Sales Experience",
    "Order Booking / Field Sales Experience","Bike / Driving","Skills",
    "Fit Score","Recommendation","Screening Reason","Source File"
]

def read_file(p):
    ext = p.suffix.lower()
    try:
        if ext == ".pdf":
            reader = PdfReader(str(p))
            return "\n".join(page.extract_text() or "" for page in reader.pages)
        if ext == ".docx":
            doc = Document(str(p))
            return "\n".join(x.text for x in doc.paragraphs) + "\n" + "\n".join(
                " | ".join(c.text for c in row.cells) for t in doc.tables for row in t.rows)
        if ext == ".txt":
            return p.read_text(errors="ignore")
        if ext == ".doc":
            for cmd in (["antiword", str(p)], ["catdoc", str(p)]):
                try: return subprocess.check_output(cmd, stderr=subprocess.DEVNULL, text=True, errors="ignore")
                except Exception: pass
    except Exception:
        return ""
    return ""

def match(patterns, txt):
    for pat in patterns:
        m = re.search(pat, txt, re.I | re.M)
        if m: return re.sub(r"\s+"," ",m.group(1)).strip()
    return ""

def parse_cv(p, jd):
    txt = read_file(p)
    if not txt.strip():
        return dict(zip(FIELDS, [p.stem,"","","","",0,"","","","No / unclear","No / unclear","Not mentioned","",0,"Manual Review","No readable text extracted; manual review/OCR needed.",p.name]))
    mobile = ", ".join(dict.fromkeys(re.sub(r"[\s\-]","",x) for x in re.findall(r"(?:\+92|0092|0)\s*3\d{2}[\s\-]?\d{3}[\s\-]?\d{4}",txt)))
    email = match([r"\b([A-Z0-9._%+-]+@[A-Z0-9.-]+\.[A-Z]{2,})\b"],txt)
    name = match([r"(?im)^\s*(?:name|candidate name|full name)\s*[:\-]\s*(.+)$"],txt)
    if not name:
        for line in txt.splitlines()[:12]:
            line=line.strip()
            if 2 <= len(line.split()) <= 5 and re.fullmatch(r"[A-Za-z .'-]+",line) and not re.search(r"resume|curriculum|experience|education",line,re.I):
                name=line; break
    if not name: name=p.stem
    cities=["Multan","Lahore","Karachi","Islamabad","Rawalpindi","Faisalabad","Peshawar","Hyderabad","Sahiwal","Bahawalpur","Muzaffargarh","Layyah","Khanewal","Vehari","Mianwali","Jhang","Gujranwala","Sargodha","Okara"]
    city=", ".join(c for c in cities if re.search(r"\b"+re.escape(c)+r"\b",txt,re.I))
    qual=match([r"(?im)^\s*(?:qualification|education|degree)\s*[:\-]\s*(.+)$",r"\b(B\.?A\.?|B\.?Com\.?|BBA|MBA|M\.?A\.?|M\.?Com\.?|Intermediate|FA|FSc|ICS|Matric|B\.?Sc\.?|M\.?Sc\.?)\b"],txt)
    yrs=[float(x) for x in re.findall(r"(\d+(?:\.\d+)?)\s*(?:\+)?\s*(?:years?|yrs?)\b",txt,re.I)]
    exp=max(yrs) if yrs else 0
    low=txt.lower()
    score=0; reasons=[]
    checks=[
      (["order booking","order booker","order taking"],30,"Direct order-booking/order-taking evidence."),
      (["sales","field sales","salesman","sales officer","territory sales","van sales","dsr"],20,"Sales/field-sales evidence."),
      (["fmcg","distribution","distributor","consumer goods","beverages","tea","dairy","snacks"],20,"FMCG/distribution evidence."),
      (["multan"],10,"Multan location evidence."),
      (["bike","motorcycle","driving","license","licence"],10,"Bike/driving evidence."),
      (["matric","intermediate","bba","b.com","mba"],5,"Education evidence.")
    ]
    for keys, pts, reason in checks:
        if any(k in low for k in keys): score+=pts; reasons.append(reason)
    if exp>=5: score+=5
    elif exp>=2: score+=3
    score=min(score,100)
    rec="Shortlist" if score>=70 else ("Hold" if score>=45 else "Reject")
    job=match([r"(?im)^\s*(?:current designation|current position|designation|job title)\s*[:\-]\s*(.+)$"],txt)
    company=match([r"(?im)^\s*(?:current company|company|employer)\s*[:\-]\s*(.+)$"],txt)
    skills=match([r"(?im)^\s*(?:skills|key skills|technical skills)\s*[:\-]\s*(.+)$"],txt)
    return {
      "Candidate Name":name,"Mobile":mobile,"Email":email,"City / Location":city,
      "Qualification":qual,"Total Experience (Years)":exp,"Current / Latest Job":job,
      "Current / Latest Company":company,"Previous Companies":"",
      "Relevant FMCG / Sales Experience":"Yes" if any(k in low for k in ["fmcg","distribution","distributor"]) else "No / Not clear",
      "Order Booking / Field Sales Experience":"Yes" if any(k in low for k in ["order booking","order booker","order taking"]) else "No / Not clear",
      "Bike / Driving":"Yes / Mentioned" if any(k in low for k in ["bike","motorcycle","driving","license","licence"]) else "Not mentioned",
      "Skills":skills,"Fit Score":score,"Recommendation":rec,
      "Screening Reason":" ".join(reasons) if reasons else "Limited matching evidence; manual review recommended.",
      "Source File":p.name
    }

def extract_upload(upload):
    temp=Path(tempfile.mkdtemp())
    name=upload.name.lower()
    data=upload.getvalue()
    if name.endswith(".zip"):
        with zipfile.ZipFile(io.BytesIO(data)) as z: z.extractall(temp)
    elif name.endswith(".rar"):
        try:
            import rarfile
            archive_path=temp/"upload.rar"; archive_path.write_bytes(data)
            with rarfile.RarFile(archive_path) as r: r.extractall(temp/"rar_extracted")
        except Exception as e:
            raise RuntimeError("RAR extraction needs an UnRAR/bsdtar backend. Please upload ZIP or individual CVs, or use a host with RAR backend installed.")
    else:
        (temp/Path(upload.name).name).write_bytes(data)
    found=[p for p in temp.rglob("*") if p.is_file() and p.suffix.lower() in [".pdf",".docx",".doc",".txt"]]
    return temp, found

jd=st.text_area("Job Description / Screening Requirements", value=DEFAULT_JD, height=140)
uploads=st.file_uploader("Upload CV files or archives", type=["zip","rar","pdf","doc","docx","docx","txt"], accept_multiple_files=True)
if st.button("Extract & Screen CVs", type="primary", disabled=not uploads):
    all_rows=[]; tempdirs=[]
    bar=st.progress(0)
    status=st.empty()
    for i,u in enumerate(uploads):
        try:
            td, paths=extract_upload(u); tempdirs.append(td)
            for p in paths:
                all_rows.append(parse_cv(p,jd))
            status.write(f"Processed {u.name}: {len(paths)} CV/document(s)")
        except Exception as e:
            st.warning(f"{u.name}: {e}")
        bar.progress((i+1)/len(uploads))
    for td in tempdirs: shutil.rmtree(td,ignore_errors=True)
    st.session_state["rows"]=all_rows

rows=st.session_state.get("rows",[])
if rows:
    st.divider()
    a,b,c,d=st.columns(4)
    a.metric("Total CVs",len(rows))
    b.metric("Shortlisted",sum(x["Recommendation"]=="Shortlist" for x in rows))
    c.metric("Hold",sum(x["Recommendation"]=="Hold" for x in rows))
    d.metric("Rejected",sum(x["Recommendation"]=="Reject" for x in rows))
    st.subheader("Candidate screening results")
    st.dataframe(rows, use_container_width=True, hide_index=True)
    wb=Workbook(); ws=wb.active; ws.title="Candidate Screening"
    ws.append(FIELDS)
    for cell in ws[1]:
        cell.font=Font(bold=True); cell.fill=PatternFill("solid",fgColor="D9EAF7")
    for row in rows: ws.append([row.get(k,"") for k in FIELDS])
    ws.freeze_panes="A2"; ws.auto_filter.ref=ws.dimensions
    for idx in range(1,len(FIELDS)+1): ws.column_dimensions[get_column_letter(idx)].width=22
    summary=wb.create_sheet("Summary")
    summary.append(["Metric","Value"])
    for label,val in [("Total CVs",len(rows)),("Shortlisted",sum(x["Recommendation"]=="Shortlist" for x in rows)),("Hold",sum(x["Recommendation"]=="Hold" for x in rows)),("Rejected",sum(x["Recommendation"]=="Reject" for x in rows)),("Manual Review",sum(x["Recommendation"]=="Manual Review" for x in rows))]:
        summary.append([label,val])
    out=io.BytesIO(); wb.save(out)
    st.download_button("⬇️ Download Excel Screening Report",out.getvalue(),file_name="CV_Screening_Report.xlsx",mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    st.caption("Screening score is a preliminary keyword-based aid, not an automated hiring decision. HR should verify CV details and contact candidates.")
