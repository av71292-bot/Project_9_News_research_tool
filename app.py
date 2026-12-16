from datetime import date, datetime, timedelta
from io import BytesIO
from urllib.parse import quote_plus
import pandas as pd
import streamlit as st
from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor
from langchain_config import transcribe_audio, generate_research_bundle

st.set_page_config(
    page_title="Equity Research News Tool",
    page_icon="📈",
    layout="wide",
    initial_sidebar_state="expanded",
)

ARTICLE_CARD_THEMES = [
    {"border": "#3b82f6", "bg": "rgba(59, 130, 246, 0.10)", "badge_bg": "#2563eb"},
    {"border": "#10b981", "bg": "rgba(16, 185, 129, 0.10)", "badge_bg": "#059669"},
    {"border": "#a855f7", "bg": "rgba(168, 85, 247, 0.10)", "badge_bg": "#7e22ce"},
    {"border": "#f59e0b", "bg": "rgba(245, 158, 11, 0.10)", "badge_bg": "#d97706"},
    {"border": "#ec4899", "bg": "rgba(236, 72, 153, 0.10)", "badge_bg": "#db2777"},
    {"border": "#06b6d4", "bg": "rgba(6, 182, 212, 0.10)", "badge_bg": "#0891b2"},
]

st.markdown(
    """
    <style>
    .hero-banner {
        background: linear-gradient(135deg, #1e3a8a 0%, #3b82f6 50%, #06b6d4 100%);
        padding: 1.8rem 2rem;
        border-radius: 14px;
        color: #ffffff;
        margin-bottom: 1.5rem;
        box-shadow: 0 4px 15px rgba(37, 99, 235, 0.25);
    }
    .hero-banner h1 {
        margin: 0;
        font-size: 2rem;
        font-weight: 700;
        color: #ffffff;
    }
    .hero-banner p {
        margin: 0.4rem 0 0 0;
        font-size: 1rem;
        color: #e0f2fe;
    }

    .insights-header {
        background: linear-gradient(90deg, #0f766e 0%, #14b8a6 100%);
        color: #ffffff;
        padding: 0.75rem 1.2rem;
        border-radius: 10px;
        font-size: 1.25rem;
        font-weight: 600;
        margin-top: 1.2rem;
        margin-bottom: 0.8rem;
    }

    .sidebar-card {
        background: linear-gradient(135deg, rgba(59, 130, 246, 0.12), rgba(16, 185, 129, 0.12));
        border-left: 4px solid #3b82f6;
        padding: 1rem;
        border-radius: 8px;
        margin-bottom: 1rem;
    }
    .developer-card {
        background: linear-gradient(135deg, rgba(139, 92, 246, 0.14), rgba(236, 72, 153, 0.14));
        border-left: 4px solid #8b5cf6;
        padding: 1rem;
        border-radius: 8px;
        margin-top: 1rem;
    }

    .article-badge {
        display: inline-block;
        color: #ffffff;
        font-size: 0.78rem;
        font-weight: 700;
        padding: 0.2rem 0.65rem;
        border-radius: 999px;
        margin-bottom: 0.45rem;
    }
    .article-meta {
        font-size: 0.84rem;
        opacity: 0.85;
        margin-bottom: 0.5rem;
    }

    div.stButton > button:first-child {
        background: linear-gradient(90deg, #2563eb 0%, #7c3aed 100%);
        color: white;
        border: none;
        padding: 0.55rem 1.2rem;
        font-size: 0.95rem;
        font-weight: 600;
        border-radius: 8px;
        box-shadow: 0 3px 10px rgba(124, 58, 237, 0.3);
        transition: all 0.2s ease-in-out;
    }
    div.stButton > button:first-child:hover {
        transform: translateY(-1px);
        box-shadow: 0 5px 14px rgba(124, 58, 237, 0.45);
    }
    </style>
    """,
    unsafe_allow_html=True,
)


def _set_cell_background(cell, hex_color: str) -> None:
    """Apply background shading to a Word table cell."""
    shading = OxmlElement("w:shd")
    shading.set(qn("w:fill"), hex_color.lstrip("#"))
    cell._tc.get_or_add_tcPr().append(shading)


def _add_styled_heading(doc: Document, text: str, level: int = 1, hex_color: str = "#0F766E") -> None:
    """Add a colored, clean heading to the Word document."""
    heading = doc.add_heading(text, level=level)
    rgb = RGBColor.from_string(hex_color.lstrip("#"))
    for run in heading.runs:
        run.font.color.rgb = rgb
        if level == 0:
            run.font.size = Pt(22)
        elif level == 1:
            run.font.size = Pt(15)
        else:
            run.font.size = Pt(12)
    return heading


def build_word_document(report: dict) -> BytesIO:
    """Generate a nicely formatted Word (.docx) report with styled headings, table, and articles."""
    doc = Document()

    for section in doc.sections:
        section.top_margin = Inches(0.8)
        section.bottom_margin = Inches(0.8)
        section.left_margin = Inches(0.85)
        section.right_margin = Inches(0.85)

    _add_styled_heading(doc, "Equity Research News Report", level=0, hex_color="#1E3A8A")

    table = doc.add_table(rows=4, cols=2)
    table.style = "Table Grid"
    meta_rows = [
        ("Research Query", report["query"]),
        ("Language", report["language"]),
        ("Date Filter", report["date_label"]),
        ("Generated At", report["timestamp"]),
    ]
    for r_idx, (label, val) in enumerate(meta_rows):
        row_cells = table.rows[r_idx].cells
        _set_cell_background(row_cells[0], "#EFF6FF")
        p0 = row_cells[0].paragraphs[0]
        r0 = p0.add_run(label)
        r0.bold = True
        r0.font.color.rgb = RGBColor(0x1E, 0x3A, 0x8A)

        p1 = row_cells[1].paragraphs[0]
        p1.add_run(str(val))

    _add_styled_heading(doc, "Research Insights", level=1, hex_color="#0F766E")

    for raw_line in report["insights"].splitlines():
        line = raw_line.replace("<br>", " ").replace("<br/>", " ").strip()
        if not line:
            continue

        clean = line.replace("**", "").strip()
        if clean.startswith("### "):
            _add_styled_heading(doc, clean.replace("### ", "", 1), level=2, hex_color="#2563EB")
        elif clean.startswith("## "):
            _add_styled_heading(doc, clean.replace("## ", "", 1), level=2, hex_color="#0F766E")
        elif clean.startswith("# "):
            _add_styled_heading(doc, clean.replace("# ", "", 1), level=1, hex_color="#0F766E")
        elif clean[:2] in {"1.", "2.", "3.", "4.", "5."} and len(clean) < 90:
            _add_styled_heading(doc, clean, level=2, hex_color="#0F766E")
        elif clean.startswith(("- ", "* ", "• ")):
            bullet_text = clean[2:].strip()
            p = doc.add_paragraph(style="List Bullet")
            p.add_run(bullet_text)
        else:
            p = doc.add_paragraph()
            p.add_run(clean)

    _add_styled_heading(doc, "Retrieved News Articles & Links", level=1, hex_color="#7E22CE")

    articles_data = report.get("articles_list") or []
    if articles_data:
        for art in articles_data:
            _add_styled_heading(
                doc,
                f"Article {art['index']}: {art['title']}",
                level=2,
                hex_color="#2563EB",
            )
            p_info = doc.add_paragraph()
            r_src = p_info.add_run("Source: ")
            r_src.bold = True
            p_info.add_run(f"{art['source']}   |   ")
            r_pub = p_info.add_run("Published: ")
            r_pub.bold = True
            p_info.add_run(f"{art['published'] or 'N/A'}")

            p_desc = doc.add_paragraph()
            r_desc = p_desc.add_run("Summary / Description: ")
            r_desc.bold = True
            p_desc.add_run(art["description"])

            if art.get("url"):
                p_url = doc.add_paragraph()
                r_url = p_url.add_run("Article Link: ")
                r_url.bold = True
                r_link = p_url.add_run(art["url"])
                r_link.font.color.rgb = RGBColor(0x1D, 0x4E, 0xD8)
                r_link.underline = True
    else:
        for line in report["articles"].splitlines():
            if line.strip():
                doc.add_paragraph(line.strip())

    disclaimer = doc.add_paragraph()
    r_disc = disclaimer.add_run(
        "\nDisclaimer: This report is generated from retrieved news articles for informational equity research only, not financial advice."
    )
    r_disc.italic = True
    r_disc.font.color.rgb = RGBColor(0x64, 0x74, 0x8B)

    buf = BytesIO()
    doc.save(buf)
    buf.seek(0)
    return buf


def render_charts_section(articles_list: list[dict]) -> None:
    """Render source distribution and publication date charts from retrieved articles."""
    if not articles_list:
        st.info("No structured article metrics available for charting.")
        return

    df = pd.DataFrame(articles_list)
    chart_col1, chart_col2 = st.columns(2)

    with chart_col1:
        st.markdown("#### 🗞️ Articles by News Source")
        source_counts = df["source"].value_counts()
        st.bar_chart(source_counts, use_container_width=True)

    with chart_col2:
        st.markdown("#### 📅 Articles by Publish Date")
        dates_clean = (
            df["published"]
            .astype(str)
            .str.slice(0, 10)
            .replace("", "Unknown")
        )
        date_counts = dates_clean.value_counts().sort_index()
        st.bar_chart(date_counts, use_container_width=True)


def render_colored_articles_section(articles_list: list[dict], fallback_text: str) -> None:
    """Render each retrieved news article in its own color-coded card with clickable link."""
    if not articles_list:
        st.text(fallback_text)
        return

    for idx, art in enumerate(articles_list):
        theme = ARTICLE_CARD_THEMES[idx % len(ARTICLE_CARD_THEMES)]
        pub_str = art["published"][:16].replace("T", " ") if art.get("published") else "Date N/A"

        st.markdown(
            f"""
            <div style="
                border-left: 5px solid {theme['border']};
                background: {theme['bg']};
                padding: 1rem 1.2rem;
                border-radius: 10px;
                margin-bottom: 0.65rem;
            ">
                <span class="article-badge" style="background: {theme['badge_bg']};">
                    Article {art['index']}
                </span>
                <div style="font-size: 1.05rem; font-weight: 700; margin-bottom: 0.35rem;">
                    {art['title']}
                </div>
                <div class="article-meta">
                    <strong>Source:</strong> {art['source']} &nbsp;•&nbsp; <strong>Published:</strong> {pub_str}
                </div>
                <div style="font-size: 0.95rem; line-height: 1.5;">
                    {art['description']}
                </div>
            </div>
            """,
            unsafe_allow_html=True,
        )
        if art.get("url"):
            st.markdown(f"🔗 *[Open Full Article ({art['source']})]({art['url']})*")


def render_links_section(query_str: str, articles_list: list[dict]) -> None:
    """Render direct clickable links from retrieved articles plus related news portal links."""
    st.markdown("#### 🔗 Retrieved Article Links (Direct Click)")
    has_any_link = False
    for art in articles_list or []:
        url = (art.get("url") or "").strip()
        if url:
            has_any_link = True
            st.markdown(
                f"- *Article {art['index']} ({art['source']}):* [{art['title']}]({url})"
            )
    if not has_any_link:
        st.info("No direct article URLs were returned for this search.")

    st.markdown("---")
    st.markdown(f"#### 🌐 Related News Portals for {query_str}")
    encoded_q = quote_plus(f"{query_str} news")
    encoded_eq = quote_plus(f"{query_str} share price stock news")

    portal_links = [
        ("Google News", f"https://news.google.com/search?q={encoded_q}"),
        ("Economic Times", f"https://economictimes.indiatimes.com/topic/{quote_plus(query_str)}"),
        ("Moneycontrol", f"https://www.moneycontrol.com/news/tags/{quote_plus(query_str.lower().replace(' ', '-'))}.html"),
        ("Yahoo Finance News", f"https://finance.yahoo.com/quote/{quote_plus(query_str)}/news/"),
        ("Google Search (Stock & News)", f"https://www.google.com/search?q={encoded_eq}"),
    ]

    p_col1, p_col2 = st.columns(2)
    for idx, (label, p_url) in enumerate(portal_links):
        target_col = p_col1 if idx % 2 == 0 else p_col2
        with target_col:
            st.markdown(f"↗️ *[{label}]({p_url})*")


# Session state setup
if "saved_reports" not in st.session_state:
    st.session_state.saved_reports = []

if "active_report" not in st.session_state:
    st.session_state.active_report = None

if "active_tab_view" not in st.session_state:
    st.session_state.active_tab_view = "insights"

# ---------------- SIDEBAR ----------------
with st.sidebar:
    st.markdown("## 📊 About This Tool")
    st.markdown(
        """
        <div class="sidebar-card">
            <strong>What You Can Do Here:</strong><br>
            Explore recent news and structured equity research notes for any company, sector, or market topic.<br><br>
            <strong>How to Use:</strong><br>
            1. Choose your preferred language below.<br>
            2. Type a topic or record your query using the mic.<br>
            3. Pick a date filter (optional) and click <b>Get Research Insights</b> — your search saves automatically below.<br><br>
            
        </div>
        """,
        unsafe_allow_html=True,
    )

    st.markdown("### 🌐 Select Language")
    language = st.radio(
        "Choose output & voice language:",
        options=["English", "Hindi", "Spanish"],
        index=0,
    )

    st.markdown("---")
    st.markdown("### 💾 Saved Research History")
    if st.session_state.saved_reports:
        for idx, saved in enumerate(st.session_state.saved_reports):
            safe_slug = "".join(ch if ch.isalnum() else "_" for ch in saved["query"])[:25]
            doc_filename = f"{safe_slug}_{saved['language']}.docx"

            with st.container(border=True):
                st.markdown(f"*{saved['query']}*")
                st.caption(f"{saved['language']} • {saved['date_label']} • {saved['timestamp']}")

                b_col1, b_col2 = st.columns(2)
                with b_col1:
                    if st.button("👁️ View", key=f"side_view_{idx}", use_container_width=True):
                        st.session_state.active_report = saved
                        st.session_state.active_tab_view = "insights"
                with b_col2:
                    st.download_button(
                        label="📥 .docx",
                        data=build_word_document(saved),
                        file_name=doc_filename,
                        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                        key=f"side_dl_{idx}",
                        use_container_width=True,
                    )

        if st.button("🗑️ Clear Saved", key="clear_history_btn", use_container_width=True):
            st.session_state.saved_reports = []
            st.session_state.active_report = None
            st.rerun()
    else:
        st.caption("No saved reports yet. Every search you run will appear here automatically.")

    st.markdown("---")
    st.markdown("### 👩‍💻 Developer Info")
    st.markdown(
        """
        <div class="developer-card">
            <strong>Ankita Vaghela</strong><br>
            Data Science & AI Enthusiast<br>
            <small>Built with Python, Streamlit, LangChain & Groq</small>
        </div>
        """,
        unsafe_allow_html=True,
    )

# ---------------- MAIN SCREEN ----------------
st.markdown(
    """
    <div class="hero-banner">
        <h1>📈 Equity Research News Tool</h1>
        <p>Type or speak your market query in English, Hindi, or Spanish to generate structured financial insights.</p>
    </div>
    """,
    unsafe_allow_html=True,
)

if "query_text" not in st.session_state:
    st.session_state.query_text = ""

if "last_audio_id" not in st.session_state:
    st.session_state.last_audio_id = None

query_col, mic_col = st.columns([4, 1], vertical_alignment="bottom")

with mic_col:
    audio_value = st.audio_input(
        "Voice query",
        label_visibility="collapsed",
    )

if audio_value is not None:
    audio_id = f"{audio_value.name}_{len(audio_value.getvalue())}"
    if audio_id != st.session_state.last_audio_id:
        try:
            with st.spinner("🎙️ Converting voice to text..."):
                spoken_text = transcribe_audio(audio_value, language)
            if spoken_text:
                st.session_state.query_text = spoken_text
                st.session_state.last_audio_id = audio_id
                st.rerun()
        except Exception as exc:
            st.error(f"Voice transcription failed: {exc}")

with query_col:
    query = st.text_input(
        f"🔍 Research Query ({language})",
        value=st.session_state.query_text,
        placeholder="Enter or speak a company, sector, or market topic (e.g., Reliance Industries, Tesla)...",
    )
st.session_state.query_text = query

# ---------------- DATE & SORT CONTROLS ----------------
today = date.today()
min_allowed_date = today - timedelta(days=29)

filter_col1, filter_col2, filter_col3 = st.columns([2.2, 1.5, 1.3], vertical_alignment="bottom")

with filter_col1:
    date_option = st.radio(
        "📅 Date Filter",
        options=["All Recent", "Today", "Last 7 Days", "Specific Date"],
        horizontal=True,
    )

selected_specific_date = None
with filter_col2:
    if date_option == "Specific Date":
        selected_specific_date = st.date_input(
            "Pick a Date (Last 30 Days)",
            value=today,
            min_value=min_allowed_date,
            max_value=today,
        )
    else:
        st.caption(f"Filter mode: *{date_option}*")

with filter_col3:
    sort_label = st.selectbox(
        "↕️ Sort By",
        options=["Newest First", "Most Relevant"],
        index=0,
    )
    sort_by_value = "publishedAt" if sort_label == "Newest First" else "relevancy"

st.write("")

if st.button("✨ Get Research Insights"):
    if query.strip():
        try:
            with st.spinner("🚀 Retrieving news and generating research insights..."):
                insights, formatted_summaries, structured_articles = generate_research_bundle(
                    query=query.strip(),
                    language_label=language,
                    date_option=date_option,
                    specific_date=selected_specific_date,
                    sort_by=sort_by_value,
                )

            if insights:
                active_date_text = (
                    selected_specific_date.isoformat()
                    if date_option == "Specific Date" and selected_specific_date is not None
                    else date_option
                )
                new_report = {
                    "query": query.strip(),
                    "language": language,
                    "date_label": active_date_text,
                    "timestamp": datetime.now().strftime("%d %b %Y, %I:%M %p"),
                    "insights": insights,
                    "articles": formatted_summaries,
                    "articles_list": structured_articles,
                }
                st.session_state.saved_reports.insert(0, new_report)
                st.session_state.active_report = new_report
                st.session_state.active_tab_view = "insights"
            else:
                st.warning("No relevant news articles found for this query and date filter.")
        except Exception:
            st.error(
                "Unable to complete the request. Check API keys, model availability, "
                "API limits, and your internet connection."
            )
    else:
        st.warning("Please enter or speak a query.")

# ---------------- AUTOMATIC INSIGHTS + 4 SECTION BUTTONS ----------------
if st.session_state.active_report is not None:
    current = st.session_state.active_report
    safe_main_slug = "".join(ch if ch.isalnum() else "_" for ch in current["query"])[:25]
    main_doc_name = f"{safe_main_slug}_{current['language']}.docx"

    st.markdown(
        f'<div class="insights-header">📑 Research Insights ({current["query"]} • {current["language"]} • {current["date_label"]})</div>',
        unsafe_allow_html=True,
    )

    nav_c1, nav_c2, nav_c3, nav_c4, nav_c5 = st.columns([1.1, 1.3, 1.1, 1.2, 1.3])
    with nav_c1:
        if st.button("📑 Insights", key="btn_sec_insights", use_container_width=True):
            st.session_state.active_tab_view = "insights"
    with nav_c2:
        if st.button("📊 Charts", key="btn_sec_charts", use_container_width=True):
            st.session_state.active_tab_view = "charts"
    with nav_c3:
        if st.button("📰 Articles", key="btn_sec_articles", use_container_width=True):
            st.session_state.active_tab_view = "articles"
    with nav_c4:
        if st.button("🔗 News Links", key="btn_sec_links", use_container_width=True):
            st.session_state.active_tab_view = "links"
    with nav_c5:
        st.download_button(
            label="📥 Word (.docx)",
            data=build_word_document(current),
            file_name=main_doc_name,
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            key="main_report_download",
            use_container_width=True,
        )

    st.write("")

    if st.session_state.active_tab_view == "insights":
        with st.container(border=True):
            st.markdown(current["insights"])
    elif st.session_state.active_tab_view == "charts":
        with st.container(border=True):
            render_charts_section(current.get("articles_list") or [])
    elif st.session_state.active_tab_view == "articles":
        with st.container(border=True):
            render_colored_articles_section(
                current.get("articles_list") or [],
                current.get("articles") or "",
            )
    elif st.session_state.active_tab_view == "links":
        with st.container(border=True):
            render_links_section(
                current.get("query") or "",
                current.get("articles_list") or [],
            )