"""
DU Result Analysis Tool - Streamlit Web App
To Run it:
    streamlit run app.py

Requirements:
    pip install streamlit pdfplumber openpyxl
"""

import streamlit as st
import streamlit.components.v1 as components
import pdfplumber
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
import re
import io
from collections import defaultdict

#  Page Config

st.set_page_config(
    page_title="DU Result Analysis",
    page_icon="🎓",
    layout="wide",
    initial_sidebar_state="collapsed"
)

st.markdown("""
<style>
    @import url('https://fonts.googleapis.com/css2?family=DM+Serif+Display&family=DM+Sans:wght@400;500;600&display=swap');
    html, body, [class*="css"] { font-family: 'DM Sans', sans-serif; }
    #MainMenu, footer, header   { visibility: hidden; }
    .stDeployButton             { display: none; }
    div[data-testid="stToolbar"]{ display: none; }

    /* ── FIX 2: Mobile-responsive header ── */
    .du-header {
        background: linear-gradient(135deg, #1a1f4e 0%, #2e3891 100%);
        padding: 2.5rem 3rem;
        border-radius: 16px;
        margin-bottom: 2rem;
        text-align: center;
    }
    .du-header h1 {
        font-family: Georgia, serif;
        color: white;
        font-size: 2.4rem;
        margin: 0;
        line-height: 1.3;
    }
    .du-header p {
        color: #a8b4ff;
        margin: 0.5rem 0 0;
        font-size: 1rem;
    }

    @media (max-width: 768px) {
        .du-header {
            padding: 1.6rem 1.2rem;
            border-radius: 12px;
            margin-bottom: 1.2rem;
        }
        .du-header h1 {
            font-size: 1.45rem;
        }
        .du-header p {
            font-size: 0.85rem;
        }
    }
</style>
""", unsafe_allow_html=True)


# ── Constants 

VALID_GRADES = {'O', 'A+', 'A', 'B+', 'B', 'C', 'D', 'F', 'AB'}
TABLE_GRADES = ['O', 'A+', 'A', 'B+', 'B', 'C', 'D', 'F', 'AB']

BADGE_STYLE = {
    'O':  ('background:#d4f7d4', 'color:#1a6b1a'),
    'A+': ('background:#d4f7d4', 'color:#1a6b1a'),
    'A':  ('background:#d4f7d4', 'color:#1a6b1a'),
    'B+': ('background:#fff3cd', 'color:#7a5c00'),
    'B':  ('background:#fff3cd', 'color:#7a5c00'),
    'C':  ('background:#fff3cd', 'color:#7a5c00'),
    'D':  ('background:#ffe0e0', 'color:#8b0000'),
    'F':  ('background:#ffe0e0', 'color:#8b0000'),
    'AB': ('background:#eeeeee', 'color:#444444'),
}


# ── PDF Parsing (core logic unchanged)

def get_grade_col_positions(words, page_height):
    grade_cols = {}
    sub_cols   = {}
    header_limit = page_height * 0.35
    for w in words:
        if w['top'] > header_limit:
            continue
        text = w['text']
        m = re.match(r'^Grade(\d)$', text)
        if m:
            grade_cols[int(m.group(1))] = w['x0']
        m = re.match(r'^Sub(\d)$', text)
        if m:
            sub_cols[int(m.group(1))] = w['x0']
    return sub_cols, grade_cols


def find_net_grade(words, x_code, y_code, grade_cols, sub_cols):
    if sub_cols:
        sub_num = min(sub_cols, key=lambda k: abs(sub_cols[k] - x_code))
        grade_x = grade_cols.get(sub_num)
    else:
        grade_x = None

    if grade_x is not None:
        best_grade = None
        best_score = float('inf')
        for w in words:
            if w['text'] not in VALID_GRADES:
                continue
            dx = abs(w['x0'] - grade_x)
            dy = w['top'] - y_code
            if dx > 25 or dy < -8 or dy > 50:
                continue
            score = abs(dy) * 2 + dx
            if score < best_score:
                best_score = score
                best_grade = w['text']
        if best_grade:
            return best_grade

    best_grade = None
    best_score = float('inf')
    for w in words:
        if w['text'] not in VALID_GRADES:
            continue
        dx = w['x0'] - x_code
        dy = w['top'] - y_code
        if dx < 40 or dy < -8 or dy > 50:
            continue
        score = abs(dy) * 3 + dx
        if score < best_score:
            best_score = score
            best_grade = w['text']
    return best_grade


def analyze_paper(pdf_bytes, paper_code):
    grade_count = defaultdict(int)
    with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
        for page in pdf.pages:
            words = page.extract_words(x_tolerance=3, y_tolerance=3)
            if not words:
                continue
            sub_cols, grade_cols = get_grade_col_positions(words, page.height)
            for w in words:
                if w['text'] != paper_code:
                    continue
                grade = find_net_grade(words, w['x0'], w['top'], grade_cols, sub_cols)
                if grade:
                    grade_count[grade] += 1
    return dict(grade_count), sum(grade_count.values())


# ── FIX 4: Check if PDF has extractable/searchable text ──────────────────────

def is_pdf_searchable(pdf_bytes):
    """Returns True if PDF contains extractable text (not a scanned image PDF)."""
    with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
        for page in pdf.pages:
            words = page.extract_words()
            if words:
                return True
    return False


# ── FIX 3: Bar column removed from grade table ───────────────────────────────

def render_grade_table(paper_code, grade_count, total):
    """
    Uses st.components.v1.html() — renders raw HTML in iframe.
    Bar column has been removed as it is not needed.
    """
    rows_html = ""
    for i, grade in enumerate(TABLE_GRADES):
        count  = grade_count.get(grade, 0)
        pct    = (count / total * 100) if total > 0 else 0
        bg     = "#f8f9ff" if i % 2 == 0 else "#ffffff"
        bg_b, fg_b = BADGE_STYLE[grade]

        rows_html += f"""
        <tr>
          <td style="padding:11px 20px;border-bottom:1px solid #eef0f8;background:{bg};">
            <span style="{bg_b};{fg_b};border-radius:6px;padding:3px 14px;
                         font-weight:700;font-size:0.92rem;">{grade}</span>
          </td>
          <td style="padding:11px 20px;text-align:center;border-bottom:1px solid #eef0f8;
                     background:{bg};font-weight:600;font-size:1rem;">{count}</td>
          <td style="padding:11px 20px;text-align:center;border-bottom:1px solid #eef0f8;
                     background:{bg};color:#555;">{pct:.1f}%</td>
        </tr>"""

    html = f"""
    <!DOCTYPE html>
    <html>
    <head>
      <link href="https://fonts.googleapis.com/css2?family=DM+Sans:wght@400;500;600&display=swap" rel="stylesheet">
      <style>
        body {{ margin:0; padding:0; font-family:'DM Sans',sans-serif; background:transparent; }}
        table {{ width:100%; border-collapse:collapse; border-radius:12px;
                 overflow:hidden; box-shadow:0 2px 14px rgba(0,0,0,0.09); }}
      </style>
    </head>
    <body>
      <table>
        <thead>
          <tr>
            <th style="background:#1a1f4e;color:white;padding:12px 20px;text-align:left;
                       font-size:0.8rem;letter-spacing:0.6px;text-transform:uppercase;font-weight:600;">Grade</th>
            <th style="background:#1a1f4e;color:white;padding:12px 20px;text-align:center;
                       font-size:0.8rem;letter-spacing:0.6px;text-transform:uppercase;font-weight:600;">Count</th>
            <th style="background:#1a1f4e;color:white;padding:12px 20px;text-align:center;
                       font-size:0.8rem;letter-spacing:0.6px;text-transform:uppercase;font-weight:600;">Percentage</th>
          </tr>
        </thead>
        <tbody>
          {rows_html}
          <tr>
            <td style="padding:12px 20px;background:#e8eaff;font-weight:700;font-size:1rem;">Total</td>
            <td style="padding:12px 20px;background:#e8eaff;text-align:center;font-weight:700;font-size:1rem;">{total}</td>
            <td style="padding:12px 20px;background:#e8eaff;text-align:center;font-weight:700;font-size:1rem;">100%</td>
          </tr>
        </tbody>
      </table>
    </body>
    </html>"""

    # height = header(44) + 9 rows(44 each) + total(44) + extra(10)
    components.html(html, height=44 + 9 * 44 + 44 + 10, scrolling=False)


# ── Metric Boxes 

def show_metrics(total, pass_count, fail_count, pass_pct):
    m1, m2, m3, m4 = st.columns(4)
    boxes = [
        (m1, "Total Students", str(total),      "#1a1f4e"),
        (m2, "Passed",         str(pass_count), "#1a6b1a"),
        (m3, "F / AB",         str(fail_count), "#8b0000"),
        (m4, "Pass %",         pass_pct,        "#1a1f4e"),
    ]
    for col, label, value, color in boxes:
        with col:
            st.markdown(
                f'<div style="background:#f0f3ff;border:1px solid #d0d8ff;border-radius:10px;'
                f'padding:1rem 1.5rem;text-align:center;">'
                f'<div style="color:#6670a0;font-size:0.75rem;font-weight:600;'
                f'text-transform:uppercase;letter-spacing:0.5px;">{label}</div>'
                f'<div style="color:{color};font-size:2rem;font-weight:700;">{value}</div>'
                f'</div>',
                unsafe_allow_html=True
            )


# ── Section Heading ───────────────────────────────────────────────────────────

def section_heading(text):
    st.markdown(
        f'<p style="font-family:Georgia,serif;color:#1a1f4e;font-size:1.3rem;'
        f'margin:1.5rem 0 0.8rem;padding-bottom:0.4rem;border-bottom:2px solid #e8eaf0;">'
        f'{text}</p>',
        unsafe_allow_html=True
    )


# ── Alert messages ────────────────────────────────────────────────────────────

def alert(msg, kind="success"):
    colors = {
        "success": ("#d4edda", "#155724"),
        "error":   ("#f8d7da", "#721c24"),
        "info":    ("#d1ecf1", "#0c5460"),
        "warning": ("#fff3cd", "#856404"),
    }
    bg, fg = colors[kind]
    st.markdown(
        f'<div style="background:{bg};color:{fg};border-radius:8px;'
        f'padding:0.75rem 1rem;font-weight:500;margin:0.5rem 0;">{msg}</div>',
        unsafe_allow_html=True
    )


# ── Excel Generator (FIX 1: uses course_name in title) ────────────────────────

def generate_excel(all_results, course_name=""):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Grade Analysis"

    thin = Side(style='thin', color='000000')
    bd   = Border(left=thin, right=thin, top=thin, bottom=thin)

    def cell(row, col, value=None, bold=False, bg=None, fc="000000",
             align='center', size=11, border=None):
        c = ws.cell(row=row, column=col, value=value)
        c.font      = Font(bold=bold, color=fc, size=size, name='Arial')
        c.alignment = Alignment(horizontal=align, vertical='center')
        if bg:
            c.fill = PatternFill(start_color=bg, end_color=bg, fill_type='solid')
        if border:
            c.border = border
        return c

    # FIX 1: Use course_name in Excel title
    title_text = f"{course_name}  —  Result Analysis" if course_name.strip() else "Result Analysis"

    ws.merge_cells('A1:K1')
    cell(1, 1, title_text,
         bold=True, size=13, align='center', bg='1F3864', fc='FFFFFF')
    ws.row_dimensions[1].height = 28
    ws.row_dimensions[2].height = 6

    headers = ['PAPER NAME', 'O', 'A+', 'A', 'B+', 'B', 'C', 'D', 'F', 'AB', 'Total']
    for ci, h in enumerate(headers, 1):
        cell(3, ci, h, bold=True, bg='2E75B6', fc='FFFFFF', border=bd)
    ws.row_dimensions[3].height = 22

    for i, (paper_code, grade_count, total) in enumerate(all_results):
        r      = 4 + i
        row_bg = 'F2F2F2' if i % 2 == 0 else 'FFFFFF'
        cell(r, 1, paper_code, bold=True, align='left', border=bd, bg=row_bg)
        for ci, grade in enumerate(TABLE_GRADES, 2):
            count = grade_count.get(grade, 0)
            c = cell(r, ci, count, border=bd)
            if grade in ('O', 'A+', 'A'):
                c.fill = PatternFill(start_color='C6EFCE', end_color='C6EFCE', fill_type='solid')
            elif grade in ('B+', 'B', 'C'):
                c.fill = PatternFill(start_color='FFEB9C', end_color='FFEB9C', fill_type='solid')
            else:
                c.fill = PatternFill(start_color='FFC7CE', end_color='FFC7CE', fill_type='solid')
        cell(r, 11, total, bold=True, border=bd, bg='BDD7EE')
        ws.row_dimensions[r].height = 26

    ws.column_dimensions['A'].width = 22
    for col in ['B','C','D','E','F','G','H','I','J','K']:
        ws.column_dimensions[col].width = 8

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf


# ── Main App ───────────────────────────────────────────────────────────────────

def main():

    # ── FIX 2: Responsive header using CSS class ──
    st.markdown("""
    <div class="du-header">
        <h1>🎓 DU Result Analysis Tool</h1>
        <p>University of Delhi — Paper-wise Result Analyzer</p>
    </div>
    """, unsafe_allow_html=True)

    # ── Session state ──
    if 'all_results' not in st.session_state:
        st.session_state.all_results = []
    if 'pdf_bytes' not in st.session_state:
        st.session_state.pdf_bytes = None
    if 'pdf_name' not in st.session_state:
        st.session_state.pdf_name = None
    # FIX 1: course_name in session state
    if 'course_name' not in st.session_state:
        st.session_state.course_name = ""

    # ── Step 1: PDF Upload ──────────────────────────────────────────────────────
    section_heading("Step 1 — Upload Result PDF")

    # FIX 4: Searchability note before upload
    st.markdown(
        '<div style="background:#fff8e1;border-left:4px solid #f9a825;border-radius:6px;'
        'padding:0.7rem 1rem;margin-bottom:0.8rem;font-size:0.9rem;color:#5a4000;">'
        '⚠️ <b>Important:</b> Please upload a <b>searchable (text-based / digital) PDF</b> only. '
        'Scanned PDFs or image-based PDFs where you cannot select/copy text will not work correctly.'
        '</div>',
        unsafe_allow_html=True
    )

    uploaded = st.file_uploader(
        "Please drag or browse the DU Result PDF here.",
        type=['pdf'],
        help="Please upload the official result PDF of University of Delhi (must be searchable/text-based)"
    )
    if uploaded:
        st.session_state.pdf_bytes = uploaded.read()
        st.session_state.pdf_name  = uploaded.name

    if st.session_state.pdf_bytes:
        alert(f"✅ PDF loaded: <b>{st.session_state.pdf_name}</b>", "success")

    # ── FIX 1: Step 1.5 — Course Name Input (after PDF, before Paper Code) ─────
    if st.session_state.pdf_bytes:
        section_heading("Step 2 — Enter Course Name")

        course_name_input = st.text_input(
            "Which course result do you want to analyze?",
            placeholder="e.g. B.Sc. (H) Mathematics, B.A. (H) Economics, B.Com (H)...",
            value=st.session_state.course_name,
            key="course_name_input"
        )
        if course_name_input != st.session_state.course_name:
            st.session_state.course_name = course_name_input

    # ── Step 2 → now Step 3: Paper Code ────────────────────────────────────────
    if st.session_state.pdf_bytes:
        section_heading("Step 3 — Enter Paper Code")

        col_inp, col_btn = st.columns([3, 1])
        with col_inp:
            paper_code = st.text_input(
                "Paper Code",
                placeholder="e.g. 2352011101",
                label_visibility="collapsed",
                key="paper_code_input"
            )
        with col_btn:
            analyze_btn = st.button("🔍 Analyze", use_container_width=True, type="primary")

        if analyze_btn:
            code = paper_code.strip()
            if not code:
                alert("❌ Paper code is empty!", "error")
            elif code in [r[0] for r in st.session_state.all_results]:
                alert(f"ℹ️ <b>{code}</b> already Analyzed!", "info")
            else:
                with st.spinner(f"'{code}' analyzing..."):
                    grade_count, total = analyze_paper(st.session_state.pdf_bytes, code)
                if total == 0:
                    # FIX 4: Distinguish between scanned PDF and genuinely missing paper code
                    if not is_pdf_searchable(st.session_state.pdf_bytes):
                        alert(
                            "⚠️ <b>Scanned / Non-searchable PDF Detected.</b> "
                            "This PDF appears to be image-based and text cannot be extracted from it. "
                            "Please upload a <b>searchable (printed/digital/text-based) PDF</b> and try again.",
                            "error"
                        )
                    else:
                        alert(
                            f"❌ Paper code <b>{code}</b> not found in the PDF. "
                            "Please double-check the paper code and try again.",
                            "error"
                        )
                else:
                    st.session_state.all_results.append((code, grade_count, total))
                    st.rerun()

    # ── Results ─────────────────────────────────────────────────────────────────
    if st.session_state.all_results:
        section_heading("Results")

        # FIX 5: Show most recently analyzed code first in the tags row
        tags = " ".join([
            f'<span style="display:inline-block;background:#e8eaff;color:#2e3891;'
            f'border-radius:20px;padding:4px 14px;font-size:0.85rem;font-weight:600;margin:3px;">'
            f'{r[0]}</span>'
            for r in reversed(st.session_state.all_results)
        ])
        st.markdown(f'<div style="margin-bottom:1.5rem;">Analyzed: {tags}</div>',
                    unsafe_allow_html=True)

        # FIX 5: Iterate in reversed order — most recent result displayed at top
        for idx, (code, grade_count, total) in enumerate(reversed(st.session_state.all_results)):

            # Divider between results
            if idx > 0:
                st.markdown(
                    "<hr style='border:none;border-top:2px solid #e8eaf0;margin:2rem 0;'>",
                    unsafe_allow_html=True
                )

            # FIX 1: Show course name in result header bar
            course_label = st.session_state.course_name.strip()
            course_display = (
                f'<span style="color:#c8d0ff;font-size:0.85rem;margin-left:0.8rem;">'
                f'| {course_label}</span>'
            ) if course_label else ""

            st.markdown(
                f'<div style="background:linear-gradient(135deg,#1a1f4e,#2e3891);'
                f'border-radius:12px;padding:0.9rem 1.5rem;margin-bottom:1rem;">'
                f'<span style="color:white;font-size:1.15rem;font-weight:600;'
                f'font-family:Georgia,serif;">📊 {code}</span>'
                f'{course_display}'
                f'<span style="color:#a8b4ff;font-size:0.9rem;margin-left:1rem;">'
                f'{total} students</span></div>',
                unsafe_allow_html=True
            )

            # Metrics
            pass_count = sum(grade_count.get(g, 0) for g in ['O','A+','A','B+','B','C','D'])
            fail_count = grade_count.get('F', 0) + grade_count.get('AB', 0)
            pass_pct   = f"{pass_count/total*100:.0f}%" if total > 0 else "0%"
            show_metrics(total, pass_count, fail_count, pass_pct)

            st.markdown("<br>", unsafe_allow_html=True)

            # Grade table — centered
            _, col_mid, _ = st.columns([1, 2, 1])
            with col_mid:
                render_grade_table(code, grade_count, total)

        # ── Download + Clear ──
        section_heading("Download Excel")

        codes_str = "_".join(r[0] for r in st.session_state.all_results[:3])
        if len(st.session_state.all_results) > 3:
            codes_str += "_etc"

        col_dl, col_clr, _ = st.columns([2, 2, 4])
        with col_dl:
            st.download_button(
                label="⬇️  Download Combined Excel",
                data=generate_excel(st.session_state.all_results, st.session_state.course_name),
                file_name=f"grade_analysis_{codes_str}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
                type="primary"
            )
        with col_clr:
            if st.button("🗑️  Clear All & Start Over", use_container_width=True):
                st.session_state.all_results = []
                st.session_state.pdf_bytes   = None
                st.session_state.pdf_name    = None
                st.session_state.course_name = ""
                st.rerun()

    # ── Footer ─────────────────────────────────────────────────────────────────
    st.markdown("<br><br>", unsafe_allow_html=True)
    st.markdown("""
    <div style="border-top:1px solid #e8eaf0;padding:1.2rem 0;text-align:center;">
        <p style="color:#9aa0c0;font-size:0.82rem;margin:0;line-height:1.8;">
            Designed &amp; Developed by <b style="color:#2e3891;">Lucky Chauhan</b><br>
            Department of Mathematics &nbsp;|&nbsp; Shivaji College<br>
            <span style="font-size:0.75rem;">University of Delhi</span>
        </p>
    </div>
    """, unsafe_allow_html=True)


if __name__ == "__main__":
    main()
