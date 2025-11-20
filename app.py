import sys
import asyncio
import streamlit as st
from main import (
    run as run_scrape,
    save_extraction,
    summarize_with_gemini,
    save_processed_summary,
    generate_comprehensive_report,
    save_generated_report,
    save_uploaded_file_bytes,
    process_uploaded_file,
    get_default_summary_prompt,
    get_default_reporting_prompt,
    get_summarization_prompt,
    set_summarization_prompt,
    get_reporting_prompt,
    set_reporting_prompt,
    extract_report_name,
    set_extracted_title,
)
from pathlib import Path
import hashlib
from io import BytesIO
from docx import Document
import re
from docx.shared import Pt

if sys.platform.startswith("win"):
    asyncio.set_event_loop_policy(asyncio.WindowsProactorEventLoopPolicy())

st.set_page_config(page_title="Synthesize", page_icon="", layout="wide")

# ----------------------
# Auth helpers
# ----------------------
USERS_FILE = Path("users.txt")

# ----------------------
# Utilities
# ----------------------
def _add_inline_markdown(paragraph, text: str):
    # Supports **bold**, *italic*, `code`
    pattern = re.compile(r"(\*\*[^*]+\*\*|\*[^*]+\*|`[^`]+`)")
    pos = 0
    for m in pattern.finditer(text):
        if m.start() > pos:
            paragraph.add_run(text[pos:m.start()])
        token = m.group(0)
        if token.startswith("**"):
            r = paragraph.add_run(token[2:-2])
            r.bold = True
        elif token.startswith("*"):
            r = paragraph.add_run(token[1:-1])
            r.italic = True
        elif token.startswith("`"):
            r = paragraph.add_run(token[1:-1])
            r.font.name = "Courier New"
        pos = m.end()
    if pos < len(text):
        paragraph.add_run(text[pos:])

def markdown_to_docx_bytes(md: str) -> bytes:
    doc = Document()
    in_code_block = False
    for raw_line in md.splitlines():
        line = raw_line.rstrip("\n\r")
        if line.strip().startswith("```"):
            in_code_block = not in_code_block
            if in_code_block:
                p = doc.add_paragraph()
                p.add_run("")
            continue
        if in_code_block:
            p = doc.add_paragraph()
            r = p.add_run(line)
            r.font.name = "Courier New"
            continue
        m = re.match(r"^(#{1,6})\s+(.*)$", line)
        if m:
            level = len(m.group(1))
            content = m.group(2).strip()
            style = f"Heading {min(level,6)}"
            p = doc.add_paragraph(style=style)
            _add_inline_markdown(p, content)
            continue
        if re.match(r"^\s*[-*+]\s+", line):
            content = re.sub(r"^\s*[-*+]\s+", "", line)
            p = doc.add_paragraph(style="List Bullet")
            _add_inline_markdown(p, content)
            continue
        if re.match(r"^\s*\d+[\.)]\s+", line):
            content = re.sub(r"^\s*\d+[\.)]\s+", "", line)
            p = doc.add_paragraph(style="List Number")
            _add_inline_markdown(p, content)
            continue
        if line.strip() == "":
            doc.add_paragraph("")
        else:
            p = doc.add_paragraph()
            _add_inline_markdown(p, line)
    buf = BytesIO()
    doc.save(buf)
    buf.seek(0)
    return buf.getvalue()

def _hash_pw(pw: str) -> str:
    return hashlib.sha256(pw.encode("utf-8")).hexdigest()

def load_users() -> list[dict]:
    users: list[dict] = []
    if USERS_FILE.exists():
        for line in USERS_FILE.read_text(encoding="utf-8").splitlines():
            parts = line.split("\t")
            if len(parts) >= 5:
                users.append({
                    "id": parts[0].strip(),
                    "full_name": parts[1].strip(),
                    "email": parts[2].strip().lower(),
                    "password_hash": parts[3].strip(),
                    "organization": parts[4].strip(),
                })
    return users

def next_user_id() -> str:
    users = load_users()
    if not users:
        return "1"
    try:
        max_id = max(int(u["id"]) for u in users if str(u["id"]).isdigit())
    except ValueError:
        max_id = 0
    return str(max_id + 1)

def find_user_by_email(email: str) -> dict | None:
    email_l = email.strip().lower()
    for u in load_users():
        if u["email"] == email_l:
            return u
    return None

def register_user(full_name: str, email: str, password: str, organization: str) -> dict:
    if find_user_by_email(email):
        raise ValueError("Email already registered")
    uid = next_user_id()
    pw_hash = _hash_pw(password)
    line = f"{uid}\t{full_name}\t{email.strip().lower()}\t{pw_hash}\t{organization}\n"
    with USERS_FILE.open("a", encoding="utf-8") as f:
        f.write(line)
    return {"id": uid, "full_name": full_name, "email": email.strip().lower(), "organization": organization}

def login_user(email: str, password: str) -> dict:
    u = find_user_by_email(email)
    if not u:
        raise ValueError("Invalid email or password")
    if u["password_hash"] != _hash_pw(password):
        raise ValueError("Invalid email or password")
    return {"id": u["id"], "full_name": u["full_name"], "email": u["email"], "organization": u["organization"]}

if "current_user" not in st.session_state:
    st.session_state.current_user = None

with st.sidebar:
    # st.header("Data Extractor")
    # st.divider()
    # Account status + logout in sidebar only
    # st.subheader("Account")
    if st.session_state.current_user is not None:
        u = st.session_state.current_user
        st.write(f"{u['full_name']}")
        st.write(u["email"])
        if st.button("Logout", key="btn_logout"):
            st.session_state.current_user = None
            st.rerun()
    else:
        st.caption("Not logged in")

    st.divider()
    nav = st.radio("Navigate", ["Home", "Extracted Data", "Build Report"], index=0)

    index_path = Path("extracted_data/index.txt")
    processed_index_path = Path("processed_data/index.txt")
    entries = []
    processed_map = {}
    processed_by_file = {}
    ts_by_url: dict[str, str] = {}
    title_by_url: dict[str, str] = {}
    # Build processed map for current user (used by Extracted Data and Build Report)
    if processed_index_path.exists() and st.session_state.current_user is not None:
        try:
            plines = processed_index_path.read_text(encoding="utf-8").splitlines()
            for line in plines:
                parts = line.split("\t")
                if len(parts) >= 2:
                    purl = parts[0].strip()
                    pfilename = parts[1].strip()
                    pts = parts[2].strip() if len(parts) >= 3 else ""
                    user_id = parts[3].strip() if len(parts) >= 4 else ""
                    if user_id and user_id != st.session_state.current_user.get("id"):
                        continue
                    ppath = Path("processed_data") / pfilename
                    processed_map[purl] = ppath
                    processed_by_file[pfilename] = ppath
                    ts_by_url[purl] = pts
        except Exception:
            pass
    # Build a title map from extracted index (6th column) for current user
    try:
        if index_path.exists() and st.session_state.current_user is not None:
            for line in index_path.read_text(encoding="utf-8").splitlines():
                parts = line.split("\t")
                if len(parts) >= 2:
                    u = parts[0].strip()
                    uid = parts[3].strip() if len(parts) >= 4 else ""
                    title = parts[5].strip() if len(parts) >= 6 else ""
                    if uid and uid == st.session_state.current_user.get("id") and title:
                        title_by_url[u] = title
    except Exception:
        pass
    # Build a quick lookup for duplicate detection on Home URL extract
    existing_urls: set[str] = set()

# st.title("Web Extract")

# Main-screen Auth UI when not logged in
if st.session_state.current_user is None:
    st.subheader("Login or Register")
    auth_tab = st.radio("Select", ["Login", "Register"], horizontal=True)
    if auth_tab == "Login":
        lemail = st.text_input("Email", key="login_email_main")
        lpw = st.text_input("Password", type="password", key="login_pw_main")
        if st.button("Login", key="btn_login_main"):
            try:
                user = login_user(lemail, lpw)
                st.session_state.current_user = user
                st.success(f"Logged in as {user['full_name']}")
                st.rerun()
            except Exception as e:
                st.error(str(e))
    else:
        rname = st.text_input("Full Name", key="reg_name_main")
        remail = st.text_input("Email", key="reg_email_main")
        rorg = st.text_input("Organization", key="reg_org_main")
        rpw = st.text_input("Password", type="password", key="reg_pw_main")
        rpw2 = st.text_input("Confirm Password", type="password", key="reg_pw2_main")
        if st.button("Register", key="btn_register_main"):
            if not rname or not remail or not rorg or not rpw:
                st.error("All fields are required")
            elif rpw != rpw2:
                st.error("Passwords do not match")
            else:
                try:
                    user = register_user(rname, remail, rpw, rorg)
                    st.success("Registration successful. You may now login.")
                except Exception as e:
                    st.error(str(e))
    st.stop()

if nav == "Home":
    mode = st.radio("Choose input type", ["Add URL", "Upload File"], horizontal=True)
    if mode == "Upload File":
        # st.subheader("Upload Documents (PDF/DOCX/TXT)")
        uploads = st.file_uploader(
            "Upload one or more files",
            type=["pdf", "docx", "txt", "md"],
            accept_multiple_files=True,
        )
    else:
        uploads = None
    if mode == "Upload File":
        if st.session_state.current_user is None:
            st.error("Please login to upload.")
        else:
            uid = st.session_state.current_user.get("id")
            # Inline prompt fields (always visible in Upload mode)
            # Load from file; allow updates into file
            prompt_val = st.text_area("Summarization Prompt", value=get_summarization_prompt(), height=150, key="upl_prompt")
            extra_val = st.text_area("Additional Instructions (optional)", value="", height=100, key="upl_extra")
            if st.button("Save Summarization Prompt", key="btn_save_upl_prompt"):
                set_summarization_prompt(prompt_val)
                st.success("Summarization prompt saved")
            if st.button("Extract", key="btn_extract_upload"):
                if not uploads:
                    st.warning("Please upload at least one file before extracting.")
                else:
                    for up in uploads:
                        try:
                            # Save raw uploaded file
                            saved_file_path = save_uploaded_file_bytes(up.name, up.getvalue(), uid)
                            # Build final prompt
                            final_p = (prompt_val or "") + ("\n\n" + extra_val if extra_val else "")
                            with st.spinner(f"Processing {up.name}..."):
                                raw_path, sum_path = process_uploaded_file(saved_file_path, uid, prompt=final_p)
                            st.success(f"Uploaded and processed: {up.name}")
                            # Offer downloads
                            try:
                                if sum_path and Path(sum_path).exists():
                                    with open(sum_path, "rb") as f:
                                        st.download_button(
                                            label=f"Download summary ({up.name})",
                                            data=f,
                                            file_name=Path(sum_path).name,
                                            mime="text/plain",
                                        )
                            except Exception:
                                pass
                        except Exception as e:
                            st.error(f"Failed to process {up.name}: {e}")

    if mode == "Add URL":
        # st.caption("Enter a URL, click Extract, and view the scraped markdown below.")
        url = st.text_input(
            "Enter a URL",
            value="https://www.google.com",
            placeholder="https://example.com",
        )

        # Inline prompt fields
        prompt_val = st.text_area("Summarization Prompt", value=get_summarization_prompt(), height=150, key="url_prompt")
        extra_val = st.text_area("Additional Instructions (optional)", value="", height=100, key="url_extra")
        if st.button("Save Summarization Prompt", key="btn_save_url_prompt"):
            set_summarization_prompt(prompt_val)
            st.success("Summarization prompt saved")
        if st.button("Extract", key="btn_extract_url"):
            if not url.strip():
                st.warning("Please enter a URL.")
            else:
                # Duplicate detection & confirmation flow
                user_url = url.strip()
                replace_key = "replace_confirmed_url"
                # Build existing URLs for current user
                existing_urls = set()
                try:
                    if index_path.exists() and st.session_state.current_user is not None:
                        for line in index_path.read_text(encoding="utf-8").splitlines():
                            parts = line.split("\t")
                            if len(parts) >= 2:
                                u = parts[0].strip()
                                uid = parts[3].strip() if len(parts) >= 4 else ""
                                if uid and uid == st.session_state.current_user.get("id"):
                                    existing_urls.add(u)
                except Exception:
                    pass
                if user_url in existing_urls and st.session_state.get(replace_key) != user_url:
                    st.warning("This URL was already extracted. Do you want to re-extract and replace existing records (both extracted and processed)?")
                    c1, c2 = st.columns(2)
                    with c1:
                        if st.button("Re-extract and Replace", key="btn_replace"):
                            st.session_state[replace_key] = user_url
                            st.rerun()
                    with c2:
                        if st.button("Cancel", key="btn_cancel"):
                            st.info("Cancelled re-extraction.")
                    st.stop()
                with st.spinner("Extracting... this may take a few seconds..."):
                    try:
                        md = run_scrape(user_url)
                        if md and md.strip():
                            # Save extracted content first
                            saved_path = save_extraction(user_url, md, replace=st.session_state.get(replace_key) == user_url, user_id=st.session_state.current_user.get("id"))
                            # Summarize with Gemini and save processed output, show first
                            try:
                                with st.spinner("Summarizing..."):
                                    final_p = (prompt_val or "") + ("\n\n" + extra_val if extra_val else "")
                                    summary = summarize_with_gemini(md, prompt=final_p)
                                if summary and summary.strip():
                                    st.subheader("Summarized Information")
                                    st.markdown(summary)
                                    sum_path = save_processed_summary(user_url, summary, replace=st.session_state.get(replace_key) == user_url, user_id=st.session_state.current_user.get("id"))
                                    st.success(f"Summary saved to: {sum_path}")
                                    # Persist Report Name as title for this URL if available
                                    try:
                                        rep_name = extract_report_name(summary)
                                        if rep_name:
                                            set_extracted_title(user_url, rep_name, user_id=st.session_state.current_user.get("id"))
                                    except Exception:
                                        pass
                                    try:
                                        with open(sum_path, "rb") as f:
                                            st.download_button(
                                                label="Download summary",
                                                data=f,
                                                file_name=sum_path.name,
                                                mime="text/plain",
                                            )
                                    except Exception:
                                        pass
                                else:
                                    st.info("No summary generated.")
                            except Exception as e:
                                st.warning(f"Summarization skipped: {e}")
                            # Then show the raw extracted content (collapsed by default)
                            with st.expander("Extracted Source Data", expanded=False):
                                st.code(md, language="markdown")
                            st.success(f"Saved to: {saved_path}")
                            try:
                                with open(saved_path, "rb") as f:
                                    st.download_button(
                                        label="Download extracted text",
                                        data=f,
                                        file_name=saved_path.name,
                                        mime="text/plain",
                                    )
                            except Exception:
                                pass
                            # Reset confirmation state after successful replace
                            if st.session_state.get(replace_key) == user_url:
                                st.session_state.pop(replace_key, None)
                        else:
                            st.info("No markdown content was extracted from the page.")
                    except Exception as e:
                        st.error(f"Extraction failed: {e}")
                        st.exception(e)

if nav == "Extracted Data" and st.session_state.current_user is not None:
    st.subheader("Extracted Data")
    # Load extracted entries for current user
    extracted_entries: list[tuple[str, str, Path, str]] = []
    try:
        if index_path.exists():
            for line in index_path.read_text(encoding="utf-8").splitlines():
                parts = line.split("\t")
                if len(parts) >= 2:
                    u = parts[0].strip()
                    fname = parts[1].strip()
                    uid = parts[3].strip() if len(parts) >= 4 else ""
                    title = parts[5].strip() if len(parts) >= 6 else ""
                    if uid and uid == st.session_state.current_user.get("id"):
                        extracted_entries.append((u, fname, Path("extracted_data") / fname, title))
    except Exception:
        pass
    if not extracted_entries:
        st.info("No extracted items for your account.")
    else:
        # Order latest first by leveraging file mtime
        extracted_entries = sorted(
            extracted_entries,
            key=lambda t: t[2].stat().st_mtime if t[2].exists() else 0,
            reverse=True,
        )
        labels = [(f"{t} — {u}" if t else u) for (u, _f, _p, t) in extracted_entries]
        pick = st.selectbox("Select a URL/file to view", labels)
        sel_idx = labels.index(pick) if labels else -1
        sel = (extracted_entries[sel_idx] if sel_idx >= 0 else None)
        if sel:
            url_val, file_name, file_path, _title = sel
            st.divider()
            st.subheader("Selected Item")
            st.write(url_val)
            # Show processed first
            p_path = processed_map.get(url_val) or processed_by_file.get(file_name)
            if p_path and p_path.exists():
                st.subheader("Summarized Information")
                try:
                    p_content = p_path.read_text(encoding="utf-8")
                    st.markdown(p_content)
                    with open(p_path, "rb") as f:
                        st.download_button(
                            label="Download summary",
                            data=f,
                            file_name=p_path.name,
                            mime="text/plain",
                        )
                except Exception as e:
                    st.error(f"Failed to read summary file: {e}")
            # Raw content
            if file_path.exists():
                try:
                    content = file_path.read_text(encoding="utf-8")
                    with st.expander("Extracted Source Data", expanded=False):
                        st.code(content, language="markdown")
                    with open(file_path, "rb") as f:
                        st.download_button(
                            label="Download saved text",
                            data=f,
                            file_name=file_name,
                            mime="text/plain",
                        )
                except Exception as e:
                    st.error(f"Failed to read saved file: {e}")
            else:
                st.warning(f"Saved file not found: {file_path}")

if nav == "Build Report" and st.session_state.current_user is not None:
    st.subheader("Build Comprehensive Report")
    # processed_map is built in the sidebar for the current user
    processed_urls = (
        sorted(list(processed_map.keys()), key=lambda u: ts_by_url.get(u, ""), reverse=True)
        if 'processed_map' in locals()
        else []
    )
    if not processed_urls:
        st.info("No processed summaries available to build a report.")
    else:
        # Show titles where available for clarity
        proc_labels = [(f"{title_by_url.get(u, '')} — {u}" if title_by_url.get(u, '') else u) for u in processed_urls]
        label_to_url = {label: u for label, u in zip(proc_labels, processed_urls)}
        sel_labels = st.multiselect("Select processed items", proc_labels)
        sel = [label_to_url[lbl] for lbl in sel_labels]
        # Load user's saved reports for optional inclusion
        reports_idx = Path("generated_reports/index.txt")
        saved_reports: list[tuple[str, str]] = []
        if reports_idx.exists():
            try:
                for line in reports_idx.read_text(encoding="utf-8").splitlines():
                    parts = line.split("\t")
                    if len(parts) >= 4:
                        fname, uid, sources_csv, ts = parts[0].strip(), parts[1].strip(), parts[2].strip(), parts[3].strip()
                        if uid == st.session_state.current_user.get("id"):
                            saved_reports.append((fname, ts))
            except Exception:
                pass
        include_reports = []
        if saved_reports:
            report_labels = [f"{ts} — {fname}" for (fname, ts) in saved_reports]
            include_reports = st.multiselect("Also include saved reports (optional)", report_labels)
        current_reporting = get_reporting_prompt()
        main_prompt = st.text_area("Prompt", value=current_reporting, height=160)
        custom_prompt = st.text_area("Optional: Add instructions or focus areas for the report", height=100)
        if st.button("Save Reporting Prompt", key="btn_save_reporting_prompt"):
            set_reporting_prompt(main_prompt)
            st.success("Reporting prompt saved")
        if st.button("Generate Report"):
            try:
                pairs = []
                for u in sel:
                    p_path = processed_map.get(u)
                    if p_path and p_path.exists():
                        txt = p_path.read_text(encoding="utf-8")
                        pairs.append((u, txt))
                # Add selected saved reports as sources
                selected_report_files = []
                if include_reports:
                    for label in include_reports:
                        idx = [f"{ts} — {fname}" for (fname, ts) in saved_reports].index(label)
                        fname, ts = saved_reports[idx]
                        rpath = Path("generated_reports") / fname
                        if rpath.exists():
                            try:
                                txt = rpath.read_text(encoding="utf-8")
                                src_key = f"report://{fname}"
                                pairs.append((src_key, txt))
                                selected_report_files.append(src_key)
                            except Exception:
                                pass
                if not pairs:
                    st.warning("Please select at least one processed item.")
                else:
                    final_prompt = main_prompt.strip()
                    if custom_prompt.strip():
                        final_prompt = final_prompt + "\n\n" + custom_prompt.strip()
                    with st.spinner("Preparing comprehensive report..."):
                        report = generate_comprehensive_report(pairs, prompt=final_prompt)
                    if report and report.strip():
                        st.subheader("Comprehensive Report")
                        st.markdown(report)
                        # Save report
                        try:
                            # sources include processed URLs and selected report pseudo-URLs
                            sources_for_save = list(sel) + selected_report_files
                            rpath = save_generated_report(report, st.session_state.current_user.get("id"), sources_for_save)
                            st.success(f"Report saved to: {rpath}")
                        except Exception as e:
                            st.warning(f"Report could not be saved: {e}")
                        st.download_button(
                            label="Download report (Markdown)",
                            data=report,
                            file_name="report.md",
                            mime="text/markdown",
                        )
                        # Build and offer DOCX download
                        try:
                            docx_bytes = markdown_to_docx_bytes(report)
                            docx_name = "report.docx"
                            try:
                                docx_name = rpath.with_suffix(".docx").name  # type: ignore[name-defined]
                            except Exception:
                                pass
                            st.download_button(
                                label="Download report (DOCX)",
                                data=docx_bytes,
                                file_name=docx_name,
                                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                            )
                        except Exception:
                            pass
                    else:
                        st.info("No report content generated.")
            except Exception as e:
                st.error(f"Failed to generate report: {e}")

    # Viewer for older saved reports (current user)
    st.divider()
    st.subheader("Saved Reports")
    reports_idx = Path("generated_reports/index.txt")
    items = []
    if reports_idx.exists():
        try:
            for line in reports_idx.read_text(encoding="utf-8").splitlines():
                parts = line.split("\t")
                if len(parts) >= 4:
                    fname, uid, sources_csv, ts = parts[0].strip(), parts[1].strip(), parts[2].strip(), parts[3].strip()
                    if uid == st.session_state.current_user.get("id"):
                        items.append((fname, sources_csv, ts))
        except Exception:
            pass
    if not items:
        st.caption("No saved reports yet.")
    else:
        labels = [f"{ts} — {fname}" for (fname, _s, ts) in items]
        pick = st.selectbox("Select a saved report", ["— Select —"] + labels, index=0)
        if pick != "— Select —":
            sel_idx = labels.index(pick)
            fname, sources_csv, ts = items[sel_idx]
            path = Path("generated_reports") / fname
            if path.exists():
                try:
                    content = path.read_text(encoding="utf-8")
                    st.markdown(content)
                    with open(path, "rb") as f:
                        st.download_button(
                            label="Download selected report",
                            data=f,
                            file_name=fname,
                            mime="text/plain",
                        )
                    # Also offer DOCX download for saved report
                    try:
                        docx_bytes = markdown_to_docx_bytes(content)
                        st.download_button(
                            label="Download selected report (DOCX)",
                            data=docx_bytes,
                            file_name=Path(fname).with_suffix(".docx").name,
                            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                        )
                    except Exception:
                        pass
                    st.caption(f"Sources: {sources_csv}")
                except Exception as e:
                    st.error(f"Failed to read report: {e}")
            else:
                st.warning(f"Report file not found: {path}")
