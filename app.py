import hmac
import io
import os
from datetime import date, timedelta

import pandas as pd
import streamlit as st
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Inches, Pt
from google import genai
from google.genai import types

# --- PAGE CONFIG ---
st.set_page_config(page_title="Albin's Legal AI", page_icon="⚖️", layout="wide")

TRACKER_FILE = "court_dates.csv"
TEMPLATES_DIR = "templates"
TRACKER_COLUMNS = [
    "Next Date",
    "Case No.",
    "Court",
    "Parties",
    "Stage",
    "Assigned To",
    "Notes",
]

# --- MULTI-USER AUTHENTICATION ---
def get_users() -> dict:
    if "users" in st.secrets:
        return dict(st.secrets["users"])
    return {"admin": "admin123"}

def check_login() -> bool:
    if st.session_state.get("authenticated"):
        return True

    st.title("⚖️ Albin's Legal AI — Staff Login")
    st.caption("Sign in with your office username and password.")

    with st.form("login_form"):
        username = st.text_input("Username").strip().lower()
        password = st.text_input("Password", type="password")
        submitted = st.form_submit_button("Login", type="primary")

    if submitted:
        users = {k.lower(): str(v) for k, v in get_users().items()}
        if username in users and hmac.compare_digest(password, users[username]):
            st.session_state["authenticated"] = True
            st.session_state["current_user"] = username
            st.rerun()
        else:
            st.error("Invalid username or password.")

    if "users" not in st.secrets:
        st.info("Setup tip: Add a `[users]` section in Streamlit Secrets. Default login is `admin` / `admin123`.")
    return False

if not check_login():
    st.stop()

current_user = st.session_state.get("current_user", "staff")

# --- TEMPLATE & TRACKER HELPERS ---
def extract_docx_text(file_source) -> str:
    doc = Document(file_source)
    parts = [p.text for p in doc.paragraphs if p.text.strip()]
    for table in doc.tables:
        for row in table.rows:
            row_text = " | ".join(cell.text.strip() for cell in row.cells if cell.text.strip())
            if row_text:
                parts.append(row_text)
    return "\n".join(parts)

def list_saved_templates() -> list[str]:
    if not os.path.isdir(TEMPLATES_DIR):
        return []
    return sorted(
        f for f in os.listdir(TEMPLATES_DIR)
        if f.lower().endswith((".docx", ".txt", ".pdf"))
    )

def load_cases() -> pd.DataFrame:
    if os.path.exists(TRACKER_FILE):
        df = pd.read_csv(TRACKER_FILE)
        for col in TRACKER_COLUMNS:
            if col not in df.columns:
                df[col] = ""
        df["Next Date"] = pd.to_datetime(df["Next Date"], errors="coerce").dt.date
        return df[TRACKER_COLUMNS]
    return pd.DataFrame(columns=TRACKER_COLUMNS)

def save_cases(df: pd.DataFrame) -> None:
    df.to_csv(TRACKER_FILE, index=False)

SYSTEM_INSTRUCTION = """
You are an expert Indian Legal Drafting & Research Assistant for practicing advocates.
Rules:
1. Always apply current Indian statutes (BNS 2023, BNSS 2023, BSA 2023, NI Act, CPC, etc.) and mention corresponding old sections where helpful.
2. NEVER fabricate case law citations. Where a precedent is useful, write [VERIFY CITATION FOR: <legal point>].
3. Use formal Indian court pleading language with numbered paragraphs, clear cause title placeholders, grounds, and a prayer clause.
4. Keep client placeholders intact if provided.
5. When a user provides an office template/format, strictly follow its exact structure, headings, numbering style, and phrasing while updating only the case-specific facts, dates, sections, and party details.
"""

# --- HELPER: CREATE COURT-READY DOCX WITH DOCKET SHEET ---
def create_court_docx(content: str, court_name: str, case_title: str, doc_type: str, counsel_block: str) -> io.BytesIO:
    doc = Document()

    for section in doc.sections:
        section.page_width = Inches(8.27)
        section.page_height = Inches(11.69)
        section.left_margin = Inches(1.5)
        section.right_margin = Inches(1.0)
        section.top_margin = Inches(1.0)
        section.bottom_margin = Inches(1.0)

    style = doc.styles["Normal"]
    style.font.name = "Times New Roman"
    style.font.size = Pt(12)
    style.paragraph_format.line_spacing = 1.5

    for line in content.split("\n"):
        cleaned = line.replace("**", "").replace("### ", "").replace("## ", "").strip()
        if not cleaned:
            continue
        p = doc.add_paragraph(cleaned)
        if cleaned.isupper() and len(cleaned) < 90:
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            if p.runs:
                p.runs[0].bold = True

    doc.add_page_break()
    docket_lines = [
        court_name.upper(),
        "",
        "Crl.M.P. / O.S. / Case No. __________ of 2026",
        "",
        case_title,
        "",
        "----------------------------------------",
        doc_type.upper(),
        "----------------------------------------",
        "",
        *counsel_block.split("\n"),
    ]
    for d_line in docket_lines:
        p = doc.add_paragraph(d_line)
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.left_indent = Inches(2.5)
        if d_line in [court_name.upper(), doc_type.upper()]:
            if p.runs:
                p.runs[0].bold = True

    buffer = io.BytesIO()
    doc.save(buffer)
    buffer.seek(0)
    return buffer

# --- SIDEBAR SETTINGS ---
st.sidebar.title("⚖️ Advocate AI Setup")
st.sidebar.markdown(f"👤 Logged in as: **`{current_user}`**")

saved_api_key = st.secrets.get("GEMINI_API_KEY", "")
api_key = saved_api_key if saved_api_key else st.sidebar.text_input(
    "Google AI Studio API Key", type="password", help="Get a free key at aistudio.google.com"
)
if saved_api_key:
    st.sidebar.success("API Key loaded securely")

model_name = st.sidebar.selectbox(
    "Select Model",
    ["gemini-4-hydrogen", "gemini-4-neon", "gemini-4-carbon", "gemini-3.8-flash"],
    index=0,
)

default_counsel = (
    "C.S. ALBIN EDISON, M.A., M.L.\n"
    "S. SIVASANKAR, B.A., B.L.\n"
    "Albin's Legal House\n"
    "No. 26A/1, Hospital Road, Opp. CSI Hospital,\n"
    "Kancheepuram - 631502 | Ph: 9500860777"
)
counsel_block = st.sidebar.text_area("Counsel Details (Docket Sheet)", value=default_counsel, height=130)

if st.sidebar.button("🔒 Logout"):
    st.session_state["authenticated"] = False
    st.session_state["current_user"] = ""
    st.rerun()

def get_client():
    if not api_key:
        st.error("Please add GEMINI_API_KEY in Streamlit Secrets or enter it in the sidebar.")
        st.stop()
    return genai.Client(api_key=api_key)

# --- MAIN UI ---
st.title("⚖️ Albin's Legal AI Workspace")
tab1, tab2, tab3, tab4, tab5 = st.tabs([
    "📝 Drafting Studio",
    "📄 PDF Case Analyzer",
    "🔄 IPC/CrPC → BNS/BNSS",
    "🗣️ Tamil → English Legal",
    "📅 Court-Date Tracker",
])

# === TAB 1: DRAFTING STUDIO ===
with tab1:
    st.subheader("Draft Petitions, Notices & Affidavits")

    # Custom Office Format Upload / Selection
    with st.expander("📂 Use Your Own Office Format / Template (Optional)", expanded=True):
        saved_templates = list_saved_templates()
        t_col1, t_col2 = st.columns(2)
        with t_col1:
            selected_saved_template = st.selectbox(
                "Choose a Saved Office Format",
                ["None (Use Default Format)"] + saved_templates,
                help="Upload .docx/.pdf/.txt files into a 'templates' folder in GitHub to keep them saved here permanently.",
            )
        with t_col2:
            uploaded_template = st.file_uploader(
                "Or Upload Your Format File (.docx, .pdf, .txt)",
                type=["docx", "pdf", "txt"],
                key="draft_template_uploader",
            )

    col1, col2 = st.columns(2)
    with col1:
        doc_type = st.selectbox("Document Type", [
            "Bail Petition (BNSS)",
            "Anticipatory Bail Petition (BNSS)",
            "Section 138 NI Act Legal Notice",
            "Split-Up / Interlocutory Petition",
            "Affidavit",
            "Reply Notice / Counter",
            "Custom Legal Draft",
        ])
        court_name = st.text_input("Court Name", value="IN THE COURT OF THE PRINCIPAL DISTRICT AND SESSIONS JUDGE, KANCHEEPURAM")
    with col2:
        case_title = st.text_input("Parties (Cause Title)", value="[PETITIONER] ... Petitioner\n-Vs-\nState rep. by Inspector of Police ... Respondent")
        sections = st.text_input("Applicable Sections", placeholder="e.g., Sec. 483 BNSS / Sec. 303(2) BNS / Sec. 138 NI Act")

    facts = st.text_area("Brief Facts & Relief Sought (English or Tamil)", height=180, placeholder="Enter FIR/case dates, brief facts, custody date, and specific grounds...")

    if st.button("Generate Draft", type="primary"):
        if not facts.strip():
            st.warning("Please enter the case facts first.")
        else:
            client = get_client()
            template_text = ""
            template_pdf_bytes = None

            if uploaded_template is not None:
                fname = uploaded_template.name.lower()
                if fname.endswith(".docx"):
                    template_text = extract_docx_text(uploaded_template)
                elif fname.endswith(".txt"):
                    template_text = uploaded_template.read().decode("utf-8", errors="ignore")
                elif fname.endswith(".pdf"):
                    template_pdf_bytes = uploaded_template.read()
            elif selected_saved_template != "None (Use Default Format)":
                fpath = os.path.join(TEMPLATES_DIR, selected_saved_template)
                if fpath.lower().endswith(".docx"):
                    template_text = extract_docx_text(fpath)
                elif fpath.lower().endswith(".txt"):
                    with open(fpath, "r", encoding="utf-8", errors="ignore") as f:
                        template_text = f.read()
                elif fpath.lower().endswith(".pdf"):
                    with open(fpath, "rb") as f:
                        template_pdf_bytes = f.read()

            prompt = f"""
            Draft a complete, court-ready {doc_type}.
            Court: {court_name}
            Parties: {case_title}
            Sections: {sections}
            Facts & Instructions: {facts}
            """
            if template_text:
                prompt += f"\n\nSTRICTLY FOLLOW THIS OFFICE FORMAT/TEMPLATE:\n---\n{template_text}\n---"
            elif template_pdf_bytes:
                prompt += "\n\nSTRICTLY FOLLOW THE EXACT FORMAT, HEADINGS, AND STYLE OF THE ATTACHED TEMPLATE PDF."

            contents = (
                [types.Part.from_bytes(data=template_pdf_bytes, mime_type="application/pdf"), prompt]
                if template_pdf_bytes
                else prompt
            )

            with st.spinner("Drafting using your format..."):
                response = client.models.generate_content(
                    model=model_name,
                    contents=contents,
                    config=types.GenerateContentConfig(system_instruction=SYSTEM_INSTRUCTION, temperature=0.3),
                )
                st.session_state["last_draft"] = response.text

    if "last_draft" in st.session_state:
        st.markdown("### Generated Draft")
        edited_draft = st.text_area("Review & Edit Before Downloading", st.session_state["last_draft"], height=350)
        docx_file = create_court_docx(edited_draft, court_name, case_title, doc_type, counsel_block)
        st.download_button(
            label="📥 Download Court-Ready Word (.docx + Docket Sheet)",
            data=docx_file,
            file_name=f"{doc_type.lower().replace(' ', '_')}.docx",
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        )

# === TAB 2: PDF CASE FILE ANALYZER ===
with tab2:
    st.subheader("Analyze FIRs, Charge Sheets, Orders & Contracts (PDF)")
    uploaded_pdf = st.file_uploader("Upload PDF (Digital or Scanned)", type=["pdf"])
    pdf_task = st.selectbox("What do you need?", [
        "Full Case Summary & Chronological Timeline of Dates",
        "Find Contradictions, Missing Ingredients & Defense Grounds",
        "Draft Bail / Quash / Reply Points Based on This Document",
        "Contract Risk Review & Redlining Suggestions",
        "Custom Question",
    ])
    custom_q = st.text_input("Specific question (optional)", placeholder="e.g., Is there a delay in FIR registration or procedural lapse?")

    if st.button("Analyze PDF", type="primary"):
        if not uploaded_pdf:
            st.warning("Please upload a PDF file first.")
        else:
            client = get_client()
            pdf_bytes = uploaded_pdf.read()
            prompt = f"Task: {pdf_task}. Additional instruction: {custom_q}. Be precise and quote page/paragraph references where visible."
            with st.spinner("Reading document..."):
                response = client.models.generate_content(
                    model=model_name,
                    contents=[
                        types.Part.from_bytes(data=pdf_bytes, mime_type="application/pdf"),
                        prompt,
                    ],
                    config=types.GenerateContentConfig(system_instruction=SYSTEM_INSTRUCTION, temperature=0.2),
                )
                st.markdown(response.text)

# === TAB 3: OLD TO NEW LAW MAPPER ===
with tab3:
    st.subheader("IPC / CrPC / IEA ↔ BNS / BNSS / BSA Mapper")
    statute_query = st.text_input("Enter old or new section / offence", placeholder="e.g., IPC 420, CrPC 438, Section 317(2) CrPC, or BNS 303(2)")
    if st.button("Compare Sections", type="primary") and statute_query:
        client = get_client()
        prompt = f"Compare the old and new Indian statutory provisions for: {statute_query}. Provide a table with Old Section, New Section (BNS/BNSS/BSA), Key Changes, Punishment/Bailability, and Practical Court Impact."
        with st.spinner("Looking up provisions..."):
            response = client.models.generate_content(
                model=model_name,
                contents=prompt,
                config=types.GenerateContentConfig(system_instruction=SYSTEM_INSTRUCTION, temperature=0.1),
            )
            st.markdown(response.text)

# === TAB 4: TAMIL TO ENGLISH LEGAL DRAFTER ===
with tab4:
    st.subheader("Tamil / Tanglish Facts → Formal English Pleading")
    tamil_input = st.text_area("Paste client statement or rough notes in Tamil / Tanglish", height=180, placeholder="Type or use your phone's voice keyboard in Tamil...")
    output_format = st.radio("Output Style", ["Formal Court Affidavit / Petition Paragraphs", "Legal Notice Body", "Exact Legal Translation"], horizontal=True)
    if st.button("Convert to Legal English", type="primary") and tamil_input:
        client = get_client()
        prompt = f"Convert the following Tamil/Tanglish client facts into {output_format} suitable for Indian courts. Preserve all dates, amounts, and names accurately:\n\n{tamil_input}"
        with st.spinner("Translating and structuring..."):
            response = client.models.generate_content(
                model=model_name,
                contents=prompt,
                config=types.GenerateContentConfig(system_instruction=SYSTEM_INSTRUCTION, temperature=0.2),
            )
            st.markdown(response.text)

# === TAB 5: COURT-DATE TRACKER ===
with tab5:
    st.subheader("📅 Office Cause List & Court-Date Tracker")
    cases_df = load_cases()
    today = date.today()
    next_week = today + timedelta(days=7)

    if not cases_df.empty:
        upcoming = cases_df[
            cases_df["Next Date"].notna()
            & (cases_df["Next Date"] >= today)
            & (cases_df["Next Date"] <= next_week)
        ].sort_values("Next Date")
        today_count = len(upcoming[upcoming["Next Date"] == today])
        m1, m2, m3 = st.columns(3)
        m1.metric("Hearings Today", today_count)
        m2.metric("Next 7 Days", len(upcoming))
        m3.metric("Total Tracked Cases", len(cases_df))

        if not upcoming.empty:
            st.info(f"Upcoming hearings in the next 7 days ({len(upcoming)}):")
            st.dataframe(upcoming, use_container_width=True, hide_index=True)

    with st.expander("➕ Add New Case / Hearing Date", expanded=cases_df.empty):
        with st.form("add_case_form", clear_on_submit=True):
            c1, c2, c3 = st.columns(3)
            with c1:
                case_no = st.text_input("Case No.", placeholder="e.g., Crl.M.P. 142/2026")
                next_date = st.date_input("Next Hearing Date", value=today)
            with c2:
                court = st.text_input("Court", placeholder="e.g., PDJ Court, Kancheepuram")
                stage = st.selectbox("Stage", [
                    "Filing / Check",
                    "Notice / Summons",
                    "Counter / Reply",
                    "Bail / Anticipatory Bail",
                    "Evidence / Cross",
                    "Arguments",
                    "Orders / Judgment",
                    "Disposed",
                ])
            with c3:
                parties = st.text_input("Parties", placeholder="e.g., Kumar vs. State")
                assigned_to = st.text_input("Assigned To", value=current_user)
            notes = st.text_input("Notes / Action Required", placeholder="e.g., File vakalat & surety memo")

            if st.form_submit_button("Add to Tracker", type="primary"):
                if not case_no.strip():
                    st.warning("Please enter a Case No.")
                else:
                    new_row = pd.DataFrame([{
                        "Next Date": next_date,
                        "Case No.": case_no.strip(),
                        "Court": court.strip(),
                        "Parties": parties.strip(),
                        "Stage": stage,
                        "Assigned To": assigned_to.strip(),
                        "Notes": notes.strip(),
                    }])
                    updated_df = pd.concat([cases_df, new_row], ignore_index=True)
                    save_cases(updated_df)
                    st.success(f"Added {case_no} to the tracker.")
                    st.rerun()

    st.markdown("### All Tracked Cases (Edit Directly Below)")
    f1, f2 = st.columns(2)
    search_text = f1.text_input("Search by Case No., Parties, or Court", "")
    staff_filter = f2.selectbox(
        "Filter by Staff",
        ["All"] + sorted([x for x in cases_df["Assigned To"].dropna().unique().tolist() if x]),
    )

    filtered_df = cases_df.copy()
    if search_text.strip():
        mask = filtered_df.astype(str).apply(lambda col: col.str.contains(search_text, case=False, na=False)).any(axis=1)
        filtered_df = filtered_df[mask]
    if staff_filter != "All":
        filtered_df = filtered_df[filtered_df["Assigned To"] == staff_filter]

    edited_df = st.data_editor(
        filtered_df,
        num_rows="dynamic",
        use_container_width=True,
        column_config={
            "Next Date": st.column_config.DateColumn("Next Date", format="YYYY-MM-DD"),
        },
        key="case_editor",
    )

    b1, b2 = st.columns([1, 2])
    if b1.button("💾 Save Table Changes", type="primary"):
        if not search_text.strip() and staff_filter == "All":
            save_cases(edited_df)
            st.success("Court dates saved.")
            st.rerun()
        else:
            st.warning("Clear search/staff filters before saving table edits so hidden rows aren't overwritten.")

    st.divider()
    st.caption("Tip: Streamlit Community Cloud resets local files when an app sleeps. Download a CSV backup at the end of the day or restore one anytime.")
    bk1, bk2 = st.columns(2)
    bk1.download_button(
        "⬇️ Download Cause List Backup (.csv)",
        data=cases_df.to_csv(index=False).encode("utf-8"),
        file_name=f"court_dates_backup_{today}.csv",
        mime="text/csv",
    )
    restore_file = bk2.file_uploader("⬆️ Restore Cause List Backup (.csv)", type=["csv"])
    if restore_file is not None:
        restored_df = pd.read_csv(restore_file)
        save_cases(restored_df)
        st.success("Backup restored!")
        st.rerun()
