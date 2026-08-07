"""
app.py — 3-page Streamlit UI v2.6
Pages: Update Glossary | Extract And Verify Labels | Word Compare
"""

import os, sys, time, shutil, logging, zipfile, io
from datetime import datetime
import streamlit as st

logging.basicConfig(level=logging.DEBUG,
                    format="%(asctime)s [%(levelname)s] %(name)s: %(message)s")

sys.path.insert(0, os.path.dirname(__file__))

from sop_loader import list_sop_profiles, load_sop, get_sop_status
from processor import process_document, Progress
from glossary_engine import GlossaryDB, get_glossary, clear_glossary_cache, GLOSSARY_OUTPUT
from comparison_engine import compare_folders

UPLOADS_DIR  = os.path.join(os.path.dirname(__file__), "uploads")
OUTPUTS_DIR  = os.path.join(os.path.dirname(__file__), "outputs", "processed_docs")
REPORTS_DIR  = os.path.join(os.path.dirname(__file__), "outputs", "reports")
GLOSSARY_DIR = os.path.join(os.path.dirname(__file__), "glossary")
COMPARE_DIR  = os.path.join(os.path.dirname(__file__), "compare_output")
for d in [UPLOADS_DIR, OUTPUTS_DIR, REPORTS_DIR, GLOSSARY_DIR, COMPARE_DIR]:
    os.makedirs(d, exist_ok=True)

SOP_STATUS = {
    "V2 Chapter Manuscript":  "active",
    "Unit Intro/Wrapup":      "active",
    "Interactive Timeline":   "active",
    "End-of-Course Projects": "active",
    "Hotspot":                "active",
    "Fun Fact":               "active",
    "V1 Chapter Manuscript":  "coming_soon",
    "Echo":                   "coming_soon",
}

# SOPs that need a glossary
SPANISH_TAB_SOPS = {
    "Interactive Timeline", "End-of-Course Projects", "Hotspot", "Fun Fact"
}

st.set_page_config(
    page_title="Translation Audit Platform",
    page_icon="🌐",
    layout="wide",
    initial_sidebar_state="expanded",
)

st.markdown("""
<style>
  [data-testid="stSidebar"] { background:#1a1a2e; }
  [data-testid="stSidebar"] * { color:white !important; }
  .main-header { background:linear-gradient(135deg,#1a1a2e,#0f3460);
    padding:1.5rem 2rem; border-radius:10px; margin-bottom:1.5rem; color:white; }
  .main-header h1 { margin:0; font-size:1.6rem; }
  .main-header p  { margin:.3rem 0 0; opacity:.75; font-size:.85rem; }
  .stat-card { background:#f8fafc; border:1px solid #e2e8f0;
    border-radius:10px; padding:.8rem 1rem; text-align:center; }
  .stat-num { font-size:1.8rem; font-weight:700; color:#0f3460; }
  .stat-lbl { font-size:.75rem; color:#64748b; margin-top:.2rem; }
  .log-box  { background:#0d1117; color:#58a6ff; font-family:monospace;
    font-size:.75rem; padding:.8rem; border-radius:8px;
    height:240px; overflow-y:auto; white-space:pre-wrap; }
  .success-box { background:#d1fae5; border-left:4px solid #10b981;
    padding:.8rem; border-radius:6px; margin:.5rem 0; }
  .error-box { background:#fee2e2; border-left:4px solid #ef4444;
    padding:.8rem; border-radius:6px; }
  .info-box  { background:#dbeafe; border-left:4px solid #3b82f6;
    padding:.8rem; border-radius:6px; margin:.5rem 0; }
  .warn-box  { background:#fef9c3; border-left:4px solid #f59e0b;
    padding:.8rem; border-radius:6px; margin:.5rem 0; }
</style>
""", unsafe_allow_html=True)

# ── Sidebar ───────────────────────────────────────────────────────────────────
with st.sidebar:
    st.markdown("## 🌐 Translation Audit Platform")
    st.markdown("**v2.6**")
    st.markdown("---")
    page = st.radio(
        "Navigation",
        ["📖 Update Glossary", "🔍 Extract And Verify Labels", "📊 Word Compare"],
        label_visibility="collapsed",
    )
    st.markdown("---")
    if os.path.exists(GLOSSARY_OUTPUT):
        st.markdown("**✅ Glossary loaded**")
        st.caption(f"📁 {os.path.basename(GLOSSARY_OUTPUT)}")
    else:
        st.markdown("**⚠️ No glossary loaded**")
        st.caption("Go to Update Glossary first")


# ══════════════════════════════════════════════════════════════
# PAGE 1 — UPDATE GLOSSARY
# ══════════════════════════════════════════════════════════════
if page == "📖 Update Glossary":
    st.markdown("""<div class="main-header">
      <h1>📖 Update Glossary</h1>
      <p>Upload the Traverse Spanish Terms sheet to build the translation lookup database</p>
    </div>""", unsafe_allow_html=True)

    col1, col2 = st.columns([1, 1], gap="large")

    with col1:
        st.subheader("Upload Glossary File")
        uploaded = st.file_uploader("Upload Excel (.xlsx)", type=["xlsx"],
                                     label_visibility="collapsed")
        if uploaded:
            st.success(f"✓ **{uploaded.name}** ({uploaded.size:,} bytes)")

        build_btn = st.button("🔄 Build Glossary Database", disabled=not uploaded,
                               use_container_width=True, type="primary")

        if build_btn and uploaded:
            save_path = os.path.join(UPLOADS_DIR, uploaded.name)
            with open(save_path, "wb") as f: f.write(uploaded.getbuffer())
            with st.spinner("Parsing glossary sheets..."):
                try:
                    clear_glossary_cache()
                    db = GlossaryDB().load_from_excel(save_path)
                    db.export_to_excel(GLOSSARY_OUTPUT)
                    st.markdown(f"""<div class="success-box">
                      <strong>✅ Glossary built!</strong><br>
                      {db.stats['total_entries']:,} entries from {db.stats['sheets_parsed']} sheets.
                    </div>""", unsafe_allow_html=True)
                except Exception as e:
                    st.markdown(f'<div class="error-box">❌ {e}</div>', unsafe_allow_html=True)

    with col2:
        st.subheader("Glossary Statistics")
        if os.path.exists(GLOSSARY_OUTPUT):
            try:
                db = get_glossary(GLOSSARY_OUTPUT)
                c1, c2, c3 = st.columns(3)
                def _card(lbl, val):
                    return f'<div class="stat-card"><div class="stat-num">{val}</div><div class="stat-lbl">{lbl}</div></div>'
                c1.markdown(_card("Total Entries", f"{len(db):,}"), unsafe_allow_html=True)
                c2.markdown(_card("Sheets", db.stats.get("sheets_parsed","—")), unsafe_allow_html=True)
                c3.markdown(_card("Source", db.stats.get("source_file","—")[:12]), unsafe_allow_html=True)

                with open(GLOSSARY_OUTPUT, "rb") as f:
                    st.download_button("⬇️ Download Glossary Excel", data=f.read(),
                                       file_name="English_to_Spanish.xlsx",
                                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                                       use_container_width=True)

                st.subheader("Sample Entries")
                sample = list(db._db.items())[:15]
                st.table({"English": [k for k,v in sample], "Spanish": [v for k,v in sample]})
            except Exception as e:
                st.warning(f"Could not load glossary: {e}")
        else:
            st.markdown('<div class="info-box">Upload a glossary file to see statistics.</div>',
                        unsafe_allow_html=True)


# ══════════════════════════════════════════════════════════════
# PAGE 2 — EXTRACT AND VERIFY LABELS
# ══════════════════════════════════════════════════════════════
elif page == "🔍 Extract And Verify Labels":
    st.markdown("""<div class="main-header">
      <h1>🔍 Extract And Verify Labels</h1>
      <p>Upload manuscript · apply glossary replacements · download highlighted DOCX + report</p>
    </div>""", unsafe_allow_html=True)

    left, right = st.columns([1, 1], gap="large")

    with left:
        st.subheader("📂 Upload Manuscript")
        uploaded_docx = st.file_uploader("DOCX file", type=["docx"],
                                          label_visibility="collapsed")
        if uploaded_docx:
            st.success(f"✓ **{uploaded_docx.name}** ({uploaded_docx.size:,} bytes)")

        st.markdown("---")
        st.subheader("⚙️ Settings")

        sop_names = list_sop_profiles()
        sop_labels = []
        for n in sop_names:
            status = SOP_STATUS.get(n, "active")
            icon   = "🟢" if status == "active" else "🔜"
            sop_labels.append(f"{icon}  {n}")

        sop_idx = st.selectbox("SOP Profile", range(len(sop_labels)),
                               format_func=lambda i: sop_labels[i],
                               label_visibility="visible")
        selected_sop    = sop_names[sop_idx]
        selected_status = SOP_STATUS.get(selected_sop, "active")

        # Show hint about which detection method is used
        if selected_status == "active":
            if selected_sop in SPANISH_TAB_SOPS:
                st.caption("📋 Spanish-tab document — processes content after 'Spanish Translation' section")
            elif selected_sop == "Unit Intro/Wrapup":
                st.caption("🟩 Green-cell document — same processing as V2 Manuscript")
            else:
                st.caption("🟩 Green-cell document — highlights translation targets in green cells")

        # Glossary toggle
        glossary_available = os.path.exists(GLOSSARY_OUTPUT)
        use_glossary = st.checkbox(
            "Apply glossary replacements (yellow/cyan audit mode)",
            value=glossary_available,
            disabled=not glossary_available,
        )
        if not glossary_available:
            st.markdown('<div class="warn-box">⚠️ No glossary loaded. Go to <b>Update Glossary</b> first.</div>',
                        unsafe_allow_html=True)

        # Glossary REQUIRED for Spanish-tab SOPs
        if selected_sop in SPANISH_TAB_SOPS and not glossary_available:
            st.markdown('<div class="error-box">❌ This SOP requires a glossary file.</div>',
                        unsafe_allow_html=True)

        activity_type = st.text_input("Activity Type (for report)", value="EHM")

        st.markdown("---")
        needs_glossary = selected_sop in SPANISH_TAB_SOPS
        can_process = (
            uploaded_docx is not None and
            selected_status == "active" and
            (not needs_glossary or glossary_available)
        )
        process_btn = st.button("▶ Process Document", disabled=not can_process,
                                 use_container_width=True, type="primary")

    with right:
        st.subheader("📊 Progress")
        metrics = st.columns(4)
        m_tables = metrics[0].empty()
        m_cells  = metrics[1].empty()
        m_hl     = metrics[2].empty()
        m_time   = metrics[3].empty()

        def _card(lbl, val):
            return f'<div class="stat-card"><div class="stat-num">{val}</div><div class="stat-lbl">{lbl}</div></div>'

        for m, lbl in zip(metrics, ["Tables","Cells","Highlights","Elapsed"]):
            m.markdown(_card(lbl, "—"), unsafe_allow_html=True)

        prog_bar = st.progress(0)
        st.subheader("📋 Log")
        log_area  = st.empty()
        log_lines = []

        def render_log():
            log_area.markdown(
                f'<div class="log-box">{"<br>".join(log_lines[-80:])}</div>',
                unsafe_allow_html=True)
        render_log()
        result_area = st.empty()

    if process_btn and uploaded_docx:
        save_path = os.path.join(UPLOADS_DIR, uploaded_docx.name)
        with open(save_path, "wb") as f: f.write(uploaded_docx.getbuffer())

        log_lines.clear()
        ts = datetime.now().strftime("%H:%M:%S")
        log_lines.append(f"[{ts}] Starting: {uploaded_docx.name}")
        log_lines.append(f"[{ts}] SOP: {selected_sop}")
        render_log()

        glossary = None
        if use_glossary and glossary_available:
            try:
                glossary = get_glossary(GLOSSARY_OUTPUT)
                log_lines.append(f"[{ts}] Glossary: {len(glossary):,} entries")
                render_log()
            except Exception as e:
                log_lines.append(f"[{ts}] Glossary error: {e}")
                render_log()

        def on_log(msg):
            log_lines.append(f"[{datetime.now().strftime('%H:%M:%S')}] {msg}")
            render_log()

        def on_progress(table=0, row=0, cells=0, highlights=0, elapsed=0.0):
            m_tables.markdown(_card("Tables",     table),          unsafe_allow_html=True)
            m_cells .markdown(_card("Cells",      cells),          unsafe_allow_html=True)
            m_hl    .markdown(_card("Highlights", highlights),     unsafe_allow_html=True)
            m_time  .markdown(_card("Elapsed",    f"{elapsed}s"),  unsafe_allow_html=True)

        prog = Progress(on_progress=on_progress, on_log=on_log)

        with st.spinner("Processing..."):
            result = process_document(
                save_path, selected_sop, progress=prog,
                glossary=glossary, activity_type=activity_type,
            )

        prog_bar.progress(100)
        s = result["stats"]
        m_tables.markdown(_card("Tables",     s["tables_processed"]),  unsafe_allow_html=True)
        m_cells .markdown(_card("Cells",      s["cells_highlighted"]), unsafe_allow_html=True)
        m_hl    .markdown(_card("Highlights", s["highlights_applied"]), unsafe_allow_html=True)

        if result["success"]:
            log_lines.append(f"[{datetime.now().strftime('%H:%M:%S')}] ✅ DONE")
            render_log()
            result_area.markdown(
                '<div class="success-box"><strong>✅ Processing complete!</strong></div>',
                unsafe_allow_html=True)

            with right:
                # ── Build ZIP with all output files (Issue 7) ─────────────
                zip_buf  = io.BytesIO()
                base_nm  = os.path.splitext(os.path.basename(save_path))[0]

                with zipfile.ZipFile(zip_buf, "w", zipfile.ZIP_DEFLATED) as zf:
                    if result.get("output_path") and os.path.exists(result["output_path"]):
                        zf.write(result["output_path"],
                                 os.path.basename(result["output_path"]))
                    if result.get("report_path") and os.path.exists(result["report_path"]):
                        zf.write(result["report_path"],
                                 os.path.basename(result["report_path"]))
                    if result.get("log_path") and os.path.exists(result["log_path"]):
                        zf.write(result["log_path"],
                                 os.path.basename(result["log_path"]))

                zip_buf.seek(0)
                st.download_button(
                    "⬇️ Download All Results (ZIP)",
                    data=zip_buf.read(),
                    file_name=f"{base_nm}_results.zip",
                    mime="application/zip",
                    use_container_width=True,
                    type="primary",
                )
                st.caption("📦 ZIP contains: Highlighted DOCX · Verification Report · Processing Log")

                # Stats summary
                c1, c2 = st.columns(2)
                c1.metric("Tables processed",   s["tables_processed"])
                c1.metric("Cells highlighted",  s["cells_highlighted"])
                c2.metric("Paragraphs",          s["paragraphs_processed"])
                c2.metric("Replacements made",   s["replacements_made"])

        else:
            result_area.markdown(
                f'<div class="error-box">❌ {result["error"]}</div>',
                unsafe_allow_html=True)
            log_lines.append(f"[{datetime.now().strftime('%H:%M:%S')}] ❌ {result['error']}")
            render_log()


# ══════════════════════════════════════════════════════════════
# PAGE 3 — WORD COMPARE
# ══════════════════════════════════════════════════════════════
elif page == "📊 Word Compare":
    st.markdown("""<div class="main-header">
      <h1>📊 Word Compare</h1>
      <p>Compare Tool Output vs Customer Shared folder · detect differences · export report</p>
    </div>""", unsafe_allow_html=True)

    col1, col2 = st.columns([1, 1], gap="large")

    with col1:
        st.subheader("📁 Folder A — Tool Output")
        folder_a = st.text_input("Paste full folder path:", key="folder_a",
                                  placeholder=r"C:\Users\...\tool_output")
        st.subheader("📁 Folder B — Customer Shared")
        folder_b = st.text_input("Paste full folder path:", key="folder_b",
                                  placeholder=r"C:\Users\...\customer_files")

        can_compare = (bool(folder_a) and bool(folder_b) and
                       os.path.isdir(folder_a) and os.path.isdir(folder_b))

        compare_btn = st.button("🔍 Run Comparison", disabled=not can_compare,
                                 use_container_width=True, type="primary")

        if folder_a and not os.path.isdir(folder_a): st.error("Folder A path not found.")
        if folder_b and not os.path.isdir(folder_b): st.error("Folder B path not found.")

    with col2:
        st.subheader("Results")
        result_ph  = st.empty()
        progress_ph = st.empty()

    if compare_btn:
        progress_ph.info("Comparing folders...")

        def on_cmp_progress(current, total, filename):
            progress_ph.info(f"Comparing {current}/{total}: {filename}")

        with st.spinner("Running comparison..."):
            try:
                cmp_result = compare_folders(folder_a, folder_b,
                                              progress_callback=on_cmp_progress)
                progress_ph.empty()

                total_files = len(cmp_result.file_diffs)
                total_diffs = sum(f.mismatch_count for f in cmp_result.file_diffs)
                perfect     = sum(1 for f in cmp_result.file_diffs if f.mismatch_count == 0)

                with col2:
                    m1, m2, m3 = st.columns(3)
                    m1.metric("Files Compared",  total_files)
                    m2.metric("Perfect Matches", perfect)
                    m3.metric("Differences",     total_diffs)

                    if cmp_result.missing_in_b:
                        st.warning(f"⚠️ {len(cmp_result.missing_in_b)} files in A but not B")
                    if cmp_result.missing_in_a:
                        st.warning(f"⚠️ {len(cmp_result.missing_in_a)} files in B but not A")

                    if cmp_result.file_diffs:
                        st.subheader("Per-File Summary")
                        rows = [{"File": fd.filename,
                                 "Match %": f"{fd.match_rate}%",
                                 "Diffs": fd.mismatch_count,
                                 "Status": "✅ OK" if fd.mismatch_count == 0 else "⚠️ Diffs"}
                                for fd in cmp_result.file_diffs]
                        st.dataframe(rows, use_container_width=True)

                    if os.path.exists(cmp_result.csv_path):
                        with open(cmp_result.csv_path, "rb") as f:
                            st.download_button("⬇️ Download CSV Summary", data=f.read(),
                                               file_name="comparison_summary.csv",
                                               mime="text/csv", use_container_width=True)

                    if cmp_result.output_dir and os.path.isdir(cmp_result.output_dir):
                        import shutil
                        zip_path = cmp_result.output_dir + ".zip"
                        shutil.make_archive(cmp_result.output_dir, "zip", cmp_result.output_dir)
                        if os.path.exists(zip_path):
                            with open(zip_path, "rb") as f:
                                st.download_button("⬇️ Download All Comparison Files (ZIP)",
                                                   data=f.read(),
                                                   file_name="comparison_output.zip",
                                                   mime="application/zip",
                                                   use_container_width=True)
            except Exception as e:
                result_ph.markdown(f'<div class="error-box">❌ {e}</div>',
                                   unsafe_allow_html=True)
