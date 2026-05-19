"""SkillsLab Streamlit UI — video grading against the IBM SkillsBuild rubric."""
import base64
import io
import json
import os

import requests
import streamlit as st
from openpyxl import load_workbook

API_BASE = os.environ.get("SKILLSLAB_API_URL", "http://localhost:8000")
XLSX_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"

# =========================================================================
# Page config + theme
# =========================================================================
st.set_page_config(
    page_title="SkillLab — Video Grader",
    page_icon="🎓",
    layout="wide",
    initial_sidebar_state="expanded",
)

_CSS = """
<style>
/* Tighter top padding */
.block-container { padding-top: 2rem; padding-bottom: 4rem; max-width: 1400px; }

/* Header */
.hero {
    padding: 1.25rem 1.5rem;
    background: linear-gradient(135deg, #0f62fe 0%, #0043ce 100%);
    border-radius: 14px;
    color: white;
    margin-bottom: 1.75rem;
    box-shadow: 0 10px 30px -10px rgba(15, 98, 254, 0.45);
}
.hero h1 { color: white; font-size: 2rem; font-weight: 700; margin: 0 0 .25rem 0; letter-spacing: -.02em; }
.hero p  { color: rgba(255,255,255,0.9); margin: 0; font-size: 1rem; }

/* Section headings */
.section-title { font-size: 1.25rem; font-weight: 600; margin: 1rem 0 .5rem 0; color: #161616; }
.muted { color: #6f6f6f; font-size: 0.9rem; }

/* Tabs */
.stTabs [data-baseweb="tab-list"] { gap: 0.5rem; }
.stTabs [data-baseweb="tab"] {
    padding: 0.5rem 1rem;
    font-size: 1.0rem;
    font-weight: 500;
    border-radius: 8px;
}
.stTabs [aria-selected="true"] { background: #edf5ff; color: #0043ce; }

/* Cards */
.card {
    background: white;
    border: 1px solid #e0e0e0;
    border-radius: 12px;
    padding: 1.25rem;
    margin-bottom: 1rem;
    transition: box-shadow .15s ease;
}
.card:hover { box-shadow: 0 4px 12px rgba(0,0,0,0.06); }

/* Chips */
.chip {
    display: inline-block;
    padding: .18rem .6rem;
    border-radius: 9999px;
    font-weight: 600;
    font-size: .78rem;
    letter-spacing: .02em;
    vertical-align: middle;
}
.chip-high { background: #defbe6; color: #0e6027; }
.chip-mid  { background: #fef6dc; color: #8e6708; }
.chip-low  { background: #ffd7d9; color: #a2191f; }
.chip-top  { background: #d0e2ff; color: #002d9c; }
.chip-neu  { background: #e0e0e0; color: #393939; }

/* Score row */
.score-row { display: flex; gap: .75rem; margin-top: .5rem; flex-wrap: wrap; }
.score-pill {
    flex: 1 1 100px;
    background: #f4f4f4;
    border-radius: 10px;
    padding: .6rem .75rem;
    border-left: 4px solid #0f62fe;
}
.score-pill .lbl { color: #6f6f6f; font-size: .75rem; text-transform: uppercase; letter-spacing: .05em; }
.score-pill .val { font-size: 1.35rem; font-weight: 700; color: #161616; }

/* Metric cards */
[data-testid="stMetric"] {
    background: #f4f4f4;
    padding: .8rem 1rem;
    border-radius: 10px;
    border-left: 3px solid #0f62fe;
}
[data-testid="stMetricValue"] { font-size: 1.6rem !important; font-weight: 700; }
[data-testid="stMetricLabel"] { font-weight: 500; }

/* Status list item */
.row-status {
    padding: .7rem .9rem;
    background: white;
    border: 1px solid #e0e0e0;
    border-left: 4px solid #8d8d8d;
    border-radius: 8px;
    margin-bottom: .4rem;
    font-size: .92rem;
}
.row-status.running { border-left-color: #0f62fe; background: #edf5ff; }
.row-status.done    { border-left-color: #24a148; background: #defbe6; }
.row-status.error   { border-left-color: #da1e28; background: #ffd7d9; }
.row-status.rejected{ border-left-color: #f1c21b; background: #fef6dc; }
.row-status .rs-title { font-weight: 600; margin-bottom: .1rem; }
.row-status .rs-meta  { color: #525252; font-size: .82rem; }

/* Buttons: primary */
.stButton button[kind="primary"] {
    background: linear-gradient(135deg, #0f62fe 0%, #0043ce 100%);
    border: none;
    font-weight: 600;
}
</style>
"""
st.markdown(_CSS, unsafe_allow_html=True)

st.markdown(
    '<div class="hero"><h1>🎓 SkillLab</h1>'
    '<p>Grade IBM SkillsBuild project videos against the official rubric — single submissions or Excel batches.</p>'
    '<p style="margin-top:.4rem;font-size:.82rem;opacity:.85;">'
    'Final score weighting: <b>Effectiveness 35%</b> · <b>Completeness 30%</b> · '
    '<b>Creativity 20%</b> · <b>Design 15%</b>'
    '</p></div>',
    unsafe_allow_html=True,
)


# =========================================================================
# HTTP helpers
# =========================================================================
def _api_get(path):
    r = requests.get(f"{API_BASE}{path}", timeout=300)
    r.raise_for_status()
    return r.json()


def _api_post(path, data=None, files=None, json_body=None):
    return requests.post(f"{API_BASE}{path}", data=data, files=files, json=json_body, timeout=600)


def _api_delete(path):
    return requests.delete(f"{API_BASE}{path}", timeout=30)


def _fetch_xlsx(path):
    r = requests.get(f"{API_BASE}{path}", timeout=120)
    r.raise_for_status()
    return r.content


def _stream_sse(path, data=None, files=None, json_body=None):
    resp = requests.post(
        f"{API_BASE}{path}", data=data, files=files, json=json_body, stream=True, timeout=1800,
    )
    if resp.status_code != 200:
        try:
            detail = resp.json().get("detail", resp.text)
        except Exception:
            detail = resp.text
        raise RuntimeError(detail)
    event_type = "message"
    for line in resp.iter_lines(decode_unicode=True):
        if line is None:
            continue
        if not line:
            event_type = "message"
            continue
        if line.startswith("event:"):
            event_type = line[len("event:"):].strip()
            continue
        if line.startswith("data:"):
            yield event_type, json.loads(line[len("data:"):].strip())
            event_type = "message"


def _single_stream(data, files, status_container):
    """Call /grade/stream, render progress, return final result dict or raise."""
    result = None
    for ev_type, payload in _stream_sse("/grade/stream", data=data, files=files):
        if ev_type == "progress":
            status_container.write(f"**{payload['step'].title()}** — {payload['message']}")
        elif ev_type == "prescreen":
            topics = payload.get("topics_found", [])
            c = payload.get("cost", {}).get("total_cost", 0)
            status_container.write(
                f"Pre-screen: **{'qualifies' if payload['qualifies'] else 'does NOT qualify'}** "
                f"· topics {len(topics)}/6 · ${c:.4f}"
            )
        elif ev_type == "error":
            raise RuntimeError(payload.get("detail", "Unknown error"))
        elif ev_type == "result":
            result = payload
    if result is None:
        raise RuntimeError("Stream ended without a result.")
    return result


# =========================================================================
# Small renderers
# =========================================================================
def _score_chip_class(score_of_5):
    try:
        s = float(score_of_5)
    except Exception:
        return "chip chip-neu"
    if s >= 4.0:
        return "chip chip-high"
    if s >= 2.5:
        return "chip chip-mid"
    return "chip chip-low"


def _bucket_chip(bucket):
    if not bucket:
        return ""
    b = bucket.strip().lower()
    cls = "chip-top" if b == "top" else "chip-mid" if b == "mid" else "chip-low" if b == "low" else "chip-neu"
    return f'<span class="chip {cls}">{bucket}</span>'


def _hero_scores(scores):
    st.markdown('<div class="score-row">', unsafe_allow_html=True)
    for key, label in [("completeness", "Completeness"), ("creativity", "Creativity"),
                       ("design", "Design"), ("effectiveness", "Effectiveness")]:
        v = scores.get(key, 0)
        st.markdown(
            f'<div class="score-pill"><div class="lbl">{label}</div>'
            f'<div class="val">{v}/5</div></div>',
            unsafe_allow_html=True,
        )
    st.markdown('</div>', unsafe_allow_html=True)


@st.cache_data(ttl=5)
def _fetch_groups():
    try:
        return _api_get("/groups").get("groups", [])
    except Exception:
        return []


def _group_selector(key_prefix: str, allow_none=True):
    groups = _fetch_groups()
    options = []
    if allow_none:
        options.append("No group")
    options += [f"#{g['id']} — {g['name']} ({g['submission_count']} videos)" for g in groups]
    options.append("+ Create new group...")
    choice = st.selectbox("Group", options, key=f"{key_prefix}_group_choice")
    if allow_none and choice == "No group":
        return None, None, None
    if choice.startswith("+ Create"):
        name = st.text_input("New group name", key=f"{key_prefix}_new_name")
        desc = st.text_input("Description (optional)", key=f"{key_prefix}_new_desc")
        return None, (name.strip() or None), (desc.strip() or None)
    offset = 1 if allow_none else 0
    idx = options.index(choice) - offset
    return groups[idx]["id"], None, None


def _display_full_result(result):
    scores = result["scores"]
    feedback = result["feedback"]
    entities = result.get("entities", [])
    cost = result.get("cost", {})
    total_5 = round(scores["total"] / 4.0, 2)

    hdr = st.columns([3, 1])
    with hdr[0]:
        title = f"✅ Submission #{result.get('submission_id', '?')}"
        if result.get("team_name"):
            title += f" · {result['team_name']}"
        st.markdown(f"### {title}")
        meta = []
        if result.get("bucket"):
            meta.append(_bucket_chip(result["bucket"]))
        if result.get("group_id"):
            meta.append(f'<span class="chip chip-neu">Group #{result["group_id"]}</span>')
        if meta:
            st.markdown(" ".join(meta), unsafe_allow_html=True)
    with hdr[1]:
        st.markdown(
            f'<div style="text-align:right;">'
            f'<div class="muted" style="font-size:.78rem;text-transform:uppercase;letter-spacing:.05em;">Final Score</div>'
            f'<div style="font-size:2.2rem;font-weight:700;color:#0f62fe;">{total_5}/5</div>'
            f'<span class="{_score_chip_class(total_5)}">{scores["total"]}/20</span>'
            f'</div>',
            unsafe_allow_html=True,
        )

    _hero_scores(scores)

    if cost:
        st.markdown('<div class="section-title">API Cost</div>', unsafe_allow_html=True)
        c = st.columns(4)
        c[0].metric("Input Tokens", f"{cost.get('input_tokens', 0):,}")
        c[1].metric("Output Tokens", f"{cost.get('output_tokens', 0):,}")
        c[2].metric("Thinking Tokens", f"{cost.get('thinking_tokens', 0):,}")
        c[3].metric("Total Cost", f"${cost.get('total_cost', 0):.4f}")

    st.markdown('<div class="section-title">Rubric breakdown</div>', unsafe_allow_html=True)
    for key, label in [("completeness", "Completeness & Feasibility"),
                       ("creativity", "Creativity & Innovation"),
                       ("design", "Design & Usability"),
                       ("effectiveness", "Effectiveness & Efficiency")]:
        with st.container():
            st.markdown(f"**{label}** — {scores[key]}/5")
            st.progress(scores[key] / 5.0)
            st.caption(feedback[key])

    st.markdown('<div class="section-title">Overall feedback</div>', unsafe_allow_html=True)
    st.info(feedback["overall"])

    transcript = result.get("transcript", "")
    if transcript:
        with st.expander("📝 Transcript"):
            st.text_area("Transcript", value=transcript, height=250, disabled=True, label_visibility="collapsed")

    if entities:
        with st.expander(f"🏷️ Extracted entities ({len(entities)})", expanded=False):
            types_ = sorted(set(e.get("type", e.get("entity_type", "")) for e in entities))
            for etype in types_:
                typed = [e for e in entities if e.get("type", e.get("entity_type", "")) == etype]
                st.markdown(f"**{etype.title()}** · {len(typed)}")
                for e in typed:
                    val = e.get("value", e.get("entity_value", ""))
                    ctx = e.get("context", "")
                    st.write(f"• **{val}** — {ctx}")


def _render_submission_detail(sub, key_prefix=""):
    with st.container(border=True):
        hdr = st.columns([3, 1])
        with hdr[0]:
            title = f"Submission #{sub['id']}"
            if sub.get("team_name"):
                title += f" · {sub['team_name']}"
            st.markdown(f"### {title}")
            tags = []
            if sub.get("bucket"):
                tags.append(_bucket_chip(sub["bucket"]))
            if sub.get("group_id"):
                tags.append(f'<span class="chip chip-neu">Group #{sub["group_id"]}</span>')
            if tags:
                st.markdown(" ".join(tags), unsafe_allow_html=True)
            st.caption(f"Submitted: {sub.get('submitted_at')} · Source: {sub.get('source_value')}")
        with hdr[1]:
            total_5 = round((sub.get("total_score") or 0) / 4.0, 2)
            st.markdown(
                f'<div style="text-align:right;">'
                f'<div class="muted" style="font-size:.78rem;text-transform:uppercase;letter-spacing:.05em;">Final</div>'
                f'<div style="font-size:2.0rem;font-weight:700;color:#0f62fe;">{total_5}/5</div>'
                f'</div>',
                unsafe_allow_html=True,
            )

        scores = {
            "completeness":  sub.get("completeness_score") or 0,
            "creativity":    sub.get("creativity_score") or 0,
            "design":        sub.get("design_score") or 0,
            "effectiveness": sub.get("effectiveness_score") or 0,
        }
        _hero_scores(scores)

        with st.expander("📋 Feedback"):
            st.markdown(f"**Completeness:** {sub.get('completeness_feedback','')}")
            st.markdown(f"**Creativity:** {sub.get('creativity_feedback','')}")
            st.markdown(f"**Design:** {sub.get('design_feedback','')}")
            st.markdown(f"**Effectiveness:** {sub.get('effectiveness_feedback','')}")
            st.markdown(f"**Overall:** {sub.get('overall_feedback','')}")

        if sub.get("problem_statement") or sub.get("written_statement"):
            with st.expander("📝 Team-authored context"):
                if sub.get("problem_statement"):
                    st.markdown("**Problem & solution**")
                    st.write(sub["problem_statement"])
                if sub.get("written_statement"):
                    st.markdown("**Written statement**")
                    st.write(sub["written_statement"])
                if sub.get("optional_poc_link"):
                    st.markdown(f"**PoC:** {sub['optional_poc_link']}")

        with st.expander("💰 Cost"):
            c = st.columns(4)
            c[0].metric("Input", f"{sub.get('input_tokens') or 0:,}")
            c[1].metric("Output", f"{sub.get('output_tokens') or 0:,}")
            c[2].metric("Thinking", f"{sub.get('thinking_tokens') or 0:,}")
            c[3].metric("Total", f"${sub.get('total_cost') or 0:.4f}")

        if sub.get("transcript"):
            with st.expander("🎙️ Transcript"):
                st.text_area("Transcript", value=sub["transcript"], height=250, disabled=True,
                             label_visibility="collapsed", key=f"tr_{key_prefix}{sub['id']}")

        if sub.get("entities"):
            with st.expander(f"🏷️ Entities ({len(sub['entities'])})"):
                ents = sub["entities"]
                types_ = sorted(set(e.get("entity_type", "") for e in ents))
                for t in types_:
                    typed = [e for e in ents if e.get("entity_type") == t]
                    st.markdown(f"**{t.title()}** · {len(typed)}")
                    for e in typed:
                        st.write(f"• **{e.get('entity_value','')}** — {e.get('context','')}")


# =========================================================================
# Excel parsing
# =========================================================================
EXPECTED_COLS = {
    "team_name":                    ["team_name", "team", "team name"],
    "video_demo_url":               ["video_demo_url", "video url", "video_url", "demo url", "video demo url"],
    "problem_and_solution_statement": ["problem_and_solution_statement", "problem statement", "problem and solution statement"],
    "written_statement":            ["written_statement", "written statement"],
    "optional_poc_link":            ["optional_poc_link", "poc link", "poc_link", "github link"],
    "bucket":                       ["bucket", "tier", "category"],  # column A in the reference sheet — often unnamed
}


def _parse_excel(file_bytes: bytes) -> list[dict]:
    """Returns a list of row dicts with normalized keys."""
    wb = load_workbook(io.BytesIO(file_bytes), data_only=True)
    ws = wb.active
    rows = list(ws.values)
    if not rows:
        return []

    # Build a header map — be forgiving about missing / unnamed columns.
    raw_headers = [("" if h is None else str(h).strip().lower()) for h in rows[0]]

    def match(col_idx, canonical):
        aliases = EXPECTED_COLS[canonical]
        h = raw_headers[col_idx] if col_idx < len(raw_headers) else ""
        return any(a == h for a in aliases)

    col_map = {}
    for canonical in EXPECTED_COLS:
        for i, _ in enumerate(raw_headers):
            if match(i, canonical):
                col_map[canonical] = i
                break

    # Heuristic: if "bucket" has no header but column 0 values are Top/Mid/Low, use col 0.
    if "bucket" not in col_map and rows:
        first_col_values = [(r[0] if r and len(r) > 0 else None) for r in rows[1:6]]
        if any(str(v).strip().lower() in {"top", "mid", "low"} for v in first_col_values if v):
            col_map["bucket"] = 0

    out = []
    for sheet_row_idx, r in enumerate(rows[1:], start=2):  # row 1 is headers; data starts at row 2
        if r is None or not any(v is not None and str(v).strip() for v in r):
            continue
        row = {k: (r[i] if i < len(r) else None) for k, i in col_map.items()}
        # Normalize to string or None
        row = {k: (str(v).strip() if v is not None and str(v).strip() else None) for k, v in row.items()}
        if not row.get("video_demo_url"):
            continue  # skip rows without a URL
        row["_row"] = sheet_row_idx
        out.append(row)
    return out


# =========================================================================
# Sidebar — quick stats + download
# =========================================================================
with st.sidebar:
    st.markdown("### 📊 At a glance")
    try:
        all_subs = _api_get("/submissions").get("submissions", [])
        groups = _fetch_groups()
    except Exception:
        all_subs, groups = [], []
        st.error("API unreachable. Start it with:\n`python -m uvicorn src.api:app --port 8000`")
    st.metric("Submissions", len(all_subs))
    st.metric("Groups", len(groups))
    total_spend = sum(s.get("total_cost") or 0 for s in all_subs)
    st.metric("Total spend", f"${total_spend:.4f}")

    st.divider()
    st.markdown("### ⬇️ Exports")
    if all_subs:
        try:
            st.download_button(
                "All submissions (.xlsx)",
                data=_fetch_xlsx("/submissions/export"),
                file_name="skillslab_submissions.xlsx",
                mime=XLSX_MIME,
                use_container_width=True,
            )
        except Exception as e:
            st.caption(f"Export error: {e}")
    else:
        st.caption("No submissions yet.")


# =========================================================================
# Tabs
# =========================================================================
tab_grade, tab_groups, tab_history = st.tabs(["📥 Grade", "📦 Groups", "📜 History"])


# =========================================================================
# GRADE TAB — single + batch (Excel)
# =========================================================================
with tab_grade:
    # Show latest result from session state
    if "last_result" in st.session_state:
        result = st.session_state.pop("last_result")
        with st.container():
            _display_full_result(result)
        st.divider()

    if "prescreen_rejected" in st.session_state:
        ps = st.session_state["prescreen_rejected"]
        st.warning("⚠️ Pre-screen: this video did not qualify for full review.")
        with st.container(border=True):
            st.markdown(f"**Reason:** {ps.get('reason', '')}")
            st.markdown(f"**Summary:** {ps.get('transcript_summary', '')}")
            st.markdown(f"**Topics found:** {', '.join(ps.get('topics_found', [])) or 'None'}")
            st.markdown(f"**Topics missing:** {', '.join(ps.get('topics_missing', [])) or 'None'}")
            st.caption(f"Pre-screen cost: ${ps.get('cost', {}).get('total_cost', 0):.4f}")

        c = st.columns(2)
        with c[0]:
            if st.button("⚡ Grade anyway (skip pre-screen)", type="primary"):
                rejection = st.session_state.pop("prescreen_rejected")
                with st.status("Running full review...", expanded=True) as status:
                    try:
                        extra = {"skip_prescreen": "true"}
                        for fld in ("group_id", "group_name", "group_description",
                                    "team_name", "problem_statement", "written_statement",
                                    "optional_poc_link", "bucket"):
                            v = rejection.get(fld)
                            if v not in (None, ""):
                                extra[fld] = str(v)
                        data = {}
                        files = None
                        if rejection["source_type"] == "url":
                            data["url"] = rejection["source_value"]
                        elif rejection.get("uploaded_file") is not None:
                            uf = rejection["uploaded_file"]
                            files = {"file": (uf.name, uf.getvalue(), "video/mp4")}
                        data.update(extra)
                        result = _single_stream(data, files, status)
                        if result.get("status") == "rejected":
                            raise RuntimeError(result.get("prescreen", {}).get("reason", "Rejected"))
                        status.update(label="Complete!", state="complete")
                        st.session_state["last_result"] = result
                        st.rerun()
                    except Exception as e:
                        status.update(label="Error", state="error")
                        st.error(f"Failed: {e}")
                        st.stop()
        with c[1]:
            if st.button("Dismiss"):
                st.session_state.pop("prescreen_rejected")
                st.rerun()
        st.divider()

    mode = st.segmented_control(
        "Grading mode",
        options=["Single submission", "Batch (Excel)"],
        default="Single submission",
        key="grade_mode",
    )

    # -------------------------------------------------------------------------
    # Single submission
    # -------------------------------------------------------------------------
    if mode == "Single submission":
        cols = st.columns([3, 2])

        with cols[0]:
            st.markdown('<div class="section-title">Video source</div>', unsafe_allow_html=True)
            input_method = st.radio(
                "Source",
                ["Video URL (YouTube, cap.so, Drive, etc.)", "Upload file"],
                horizontal=True,
                label_visibility="collapsed",
            )
            source_type = source_value = None
            uploaded_file = None
            if input_method == "Upload file":
                uploaded_file = st.file_uploader(
                    "Drop a video file",
                    type=["mp4", "mov", "avi", "mkv", "webm"],
                    help="Max 200MB. MP4, MOV, AVI, MKV, WebM supported.",
                )
                if uploaded_file:
                    source_type, source_value = "file", uploaded_file.name
                    st.video(uploaded_file)
            else:
                url = st.text_input("Video URL", placeholder="https://www.youtube.com/watch?v=...")
                if url:
                    source_type, source_value = "url", url
                    st.video(url)

        with cols[1]:
            st.markdown('<div class="section-title">Submission context</div>', unsafe_allow_html=True)
            single_team = st.text_input("Team name (optional)", key="single_team")
            single_bucket = st.selectbox("Bucket (optional)", ["", "Top", "Mid", "Low"], key="single_bucket")
            single_poc = st.text_input("PoC / repo link (optional)", key="single_poc")
            single_problem = st.text_area("Problem & solution statement (optional)", height=100, key="single_problem",
                                          help="Team-authored description of the problem and their solution.")
            single_written = st.text_area("Written statement (optional)", height=100, key="single_written",
                                          help="Technology statement describing how IBM tech was used.")

            st.markdown('<div class="section-title">Grouping (optional)</div>', unsafe_allow_html=True)
            sel_group_id, sel_group_name, sel_group_desc = _group_selector("single")

        go = st.button("🚀 Grade video", type="primary", disabled=(source_type is None), use_container_width=True)
        if go:
            with st.status("Processing...", expanded=True) as status:
                try:
                    health = _api_get("/health")
                    if health.get("status") != "ok":
                        retry = health.get("retry_after_seconds")
                        status.update(label="Quota exceeded", state="error")
                        st.error(f"Gemini quota exhausted.{f' Retry in ~{retry:.0f}s.' if retry else ''}")
                        st.stop()

                    extra = {}
                    if sel_group_id is not None:
                        extra["group_id"] = str(sel_group_id)
                    elif sel_group_name:
                        extra["group_name"] = sel_group_name
                        if sel_group_desc:
                            extra["group_description"] = sel_group_desc
                    for k, v in [
                        ("team_name", single_team), ("bucket", single_bucket),
                        ("problem_statement", single_problem),
                        ("written_statement", single_written),
                        ("optional_poc_link", single_poc),
                    ]:
                        if v and v.strip():
                            extra[k] = v.strip()

                    data = {}
                    files = None
                    if source_type == "url":
                        data["url"] = source_value
                    elif uploaded_file is not None:
                        files = {"file": (uploaded_file.name, uploaded_file.getvalue(), "video/mp4")}
                    data.update(extra)

                    result = _single_stream(data, files, status)
                    if result.get("status") == "rejected":
                        status.update(label="Pre-screen: Does not qualify", state="error")
                        ps = result.get("prescreen", result)
                        st.session_state["prescreen_rejected"] = {
                            **ps,
                            "source_type": source_type, "source_value": source_value,
                            "uploaded_file": uploaded_file,
                            "group_id": sel_group_id, "group_name": sel_group_name, "group_description": sel_group_desc,
                            "team_name": single_team, "bucket": single_bucket,
                            "problem_statement": single_problem, "written_statement": single_written,
                            "optional_poc_link": single_poc,
                        }
                        st.rerun()

                    status.update(label="Done", state="complete")
                    st.session_state["last_result"] = result
                    st.rerun()
                except Exception as e:
                    status.update(label="Error", state="error")
                    st.error(f"Failed: {e}")
                    st.stop()

    # -------------------------------------------------------------------------
    # Batch (Excel)
    # -------------------------------------------------------------------------
    else:
        st.markdown('<div class="section-title">1. Upload an Excel file</div>', unsafe_allow_html=True)
        st.caption(
            "Required column: **video_demo_url**. "
            "Recognized optional columns: team_name, problem_and_solution_statement, "
            "written_statement, optional_poc_link, bucket."
        )

        if "batch_result" in st.session_state:
            br = st.session_state["batch_result"]
            total = br.get("total_cost", {}).get("total_cost", 0)
            hc = st.columns([4, 1])
            with hc[0]:
                st.success(
                    f"✅ Batch complete — group #{br.get('group_id')} · "
                    f"{len(br.get('submissions', []))} graded · "
                    f"{len(br.get('errors', []))} errors · ${total:.4f}"
                )
            with hc[1]:
                if st.button("✖ Dismiss", key="dismiss_batch_result", use_container_width=True):
                    st.session_state.pop("batch_result", None)
                    st.rerun()

            # Offer the enriched xlsx (original sheet + AI grading columns) if available
            gid = br.get("group_id")
            if gid:
                try:
                    enriched = _fetch_xlsx(f"/groups/{gid}/export/enriched")
                    st.download_button(
                        "⬇️ Download your Excel with grades appended",
                        data=enriched,
                        file_name=f"skillslab_group_{gid}_enriched.xlsx",
                        mime=XLSX_MIME,
                        type="primary",
                    )
                except Exception:
                    pass  # source xlsx not stored (old batch) — fall through

            # Full results table: original columns + AI scores
            merged = br.get("merged_table")
            if merged:
                st.markdown('<div class="section-title">Final results</div>', unsafe_allow_html=True)
                st.dataframe(
                    merged,
                    hide_index=True,
                    use_container_width=True,
                    column_config={
                        "URL": st.column_config.LinkColumn("Video URL"),
                        "PoC": st.column_config.LinkColumn("PoC"),
                        "Problem & Solution": st.column_config.TextColumn(width="large"),
                        "Written": st.column_config.TextColumn(width="large"),
                        "Final /5":       st.column_config.ProgressColumn("Final /5", min_value=0, max_value=5, format="%.2f"),
                        "Total /20":      st.column_config.ProgressColumn("Total /20", min_value=0, max_value=20, format="%.1f"),
                        "Completeness":   st.column_config.ProgressColumn(min_value=0, max_value=5, format="%.1f"),
                        "Creativity":     st.column_config.ProgressColumn(min_value=0, max_value=5, format="%.1f"),
                        "Design":         st.column_config.ProgressColumn(min_value=0, max_value=5, format="%.1f"),
                        "Effectiveness":  st.column_config.ProgressColumn(min_value=0, max_value=5, format="%.1f"),
                    },
                )

            if br.get("errors"):
                with st.expander(f"Errors ({len(br['errors'])})"):
                    for e in br["errors"]:
                        st.error(f"{e.get('team_name') or e.get('url')}: {e.get('detail')}")
            st.caption("Open the **Groups** tab to review this group's results or run another batch below.")
            st.divider()

        uploaded = st.file_uploader("Excel file (.xlsx)", type=["xlsx"], key="batch_xlsx")

        if uploaded is not None:
            xlsx_bytes = uploaded.getvalue()
            try:
                rows = _parse_excel(xlsx_bytes)
            except Exception as e:
                st.error(f"Could not parse Excel: {e}")
                rows = []

            if not rows:
                st.warning("No rows with a `video_demo_url` were found.")
            else:
                st.success(f"Parsed **{len(rows)}** row(s) with a video URL.")

                st.markdown('<div class="section-title">2. Review and select rows</div>', unsafe_allow_html=True)
                # Preview table
                preview = [
                    {
                        "Select": True,
                        "Team": r.get("team_name") or "—",
                        "Bucket": r.get("bucket") or "",
                        "URL": r.get("video_demo_url"),
                        "Problem & Solution": (r.get("problem_and_solution_statement") or "")[:120],
                        "Written": (r.get("written_statement") or "")[:120],
                        "PoC": r.get("optional_poc_link") or "",
                    }
                    for r in rows
                ]
                edited = st.data_editor(
                    preview,
                    hide_index=True,
                    use_container_width=True,
                    column_config={
                        "Select": st.column_config.CheckboxColumn("Grade", default=True),
                        "Team": st.column_config.TextColumn(width="medium"),
                        "Bucket": st.column_config.TextColumn(width="small"),
                        "URL": st.column_config.LinkColumn("Video URL"),
                        "Problem & Solution": st.column_config.TextColumn(width="large"),
                        "Written": st.column_config.TextColumn(width="large"),
                        "PoC": st.column_config.LinkColumn("PoC"),
                    },
                    key="batch_editor",
                    disabled=["Team", "Bucket", "URL", "Problem & Solution", "Written", "PoC"],
                )

                selected_idxs = [i for i, row in enumerate(edited) if row["Select"]]
                st.markdown(f"**{len(selected_idxs)}** of {len(rows)} selected.")

                st.markdown('<div class="section-title">3. Configure the group</div>', unsafe_allow_html=True)
                gcols = st.columns([2, 2, 1])
                existing_groups = _fetch_groups()
                with gcols[0]:
                    group_mode = st.radio(
                        "Target group",
                        ["Create new", "Use existing"],
                        horizontal=True,
                        disabled=not existing_groups,
                        key="batch_group_mode",
                    )
                batch_group_id = None
                batch_group_name = None
                batch_group_desc = None
                if group_mode == "Create new" or not existing_groups:
                    with gcols[1]:
                        batch_group_name = st.text_input("Group name", placeholder="e.g. Cohort A — Week 3", key="batch_new_name")
                    with gcols[2]:
                        skip_ps = st.toggle("Skip pre-screen", value=False, key="batch_skip_ps")
                    batch_group_desc = st.text_input("Description (optional)", key="batch_new_desc")
                else:
                    with gcols[1]:
                        options = [f"#{g['id']} — {g['name']} ({g['submission_count']} videos)" for g in existing_groups]
                        choice = st.selectbox("Pick group", options, key="batch_existing")
                        batch_group_id = existing_groups[options.index(choice)]["id"]
                    with gcols[2]:
                        skip_ps = st.toggle("Skip pre-screen", value=False, key="batch_skip_ps2")

                can_go = bool(selected_idxs) and (batch_group_id is not None or bool(batch_group_name and batch_group_name.strip()))
                if st.button("🚀 Grade batch in parallel", type="primary", use_container_width=True, disabled=not can_go):
                    items = []
                    for i in selected_idxs:
                        r = rows[i]
                        items.append({
                            "url": r.get("video_demo_url"),
                            "team_name": r.get("team_name"),
                            "problem_statement": r.get("problem_and_solution_statement"),
                            "written_statement": r.get("written_statement"),
                            "optional_poc_link": r.get("optional_poc_link"),
                            "bucket": r.get("bucket"),
                            "excel_row_index": r.get("_row"),
                        })

                    st.markdown(f"**Processing {len(items)} videos in parallel…**")
                    slots = {}
                    for i, it in enumerate(items):
                        ph = st.empty()
                        slots[i] = ph
                        label = it.get("team_name") or it.get("url")
                        ph.markdown(
                            f'<div class="row-status"><div class="rs-title">⏳ {label}</div>'
                            f'<div class="rs-meta">queued…</div></div>',
                            unsafe_allow_html=True,
                        )

                    def _render_row(idx, cls, title, meta):
                        slots[idx].markdown(
                            f'<div class="row-status {cls}"><div class="rs-title">{title}</div>'
                            f'<div class="rs-meta">{meta}</div></div>',
                            unsafe_allow_html=True,
                        )

                    body = {
                        "items": items,
                        "skip_prescreen": bool(skip_ps),
                        "source_xlsx_base64": base64.b64encode(xlsx_bytes).decode("ascii"),
                    }
                    if batch_group_id is not None:
                        body["group_id"] = batch_group_id
                    else:
                        body["group_name"] = batch_group_name.strip()
                        if batch_group_desc:
                            body["group_description"] = batch_group_desc.strip()

                    try:
                        batch_payload = None
                        for ev_type, payload in _stream_sse("/grade/batch/stream", json_body=body):
                            if ev_type == "batch_start":
                                st.caption(f"Group #{payload.get('group_id')} — {payload.get('count')} jobs started.")
                            elif ev_type == "item_progress":
                                idx = payload.get("idx")
                                label = payload.get("team_name") or payload.get("url")
                                _render_row(idx, "running", f"🔄 {label}", f"{payload.get('step','').title()}: {payload.get('message','')}")
                            elif ev_type == "item_prescreen":
                                idx = payload.get("idx")
                                label = payload.get("team_name") or payload.get("url")
                                qualifies = payload.get("qualifies", False)
                                topics = payload.get("topics_found", [])
                                _render_row(
                                    idx, "running" if qualifies else "rejected",
                                    f"{'🔄' if qualifies else '⚠️'} {label}",
                                    f"Pre-screen: {'qualifies' if qualifies else 'does not qualify'} · topics {len(topics)}/6",
                                )
                            elif ev_type == "item_result":
                                idx = payload.get("idx")
                                label = payload.get("team_name") or payload.get("url")
                                if payload.get("status") == "rejected":
                                    _render_row(
                                        idx, "rejected", f"⚠️ {label}",
                                        f"Rejected — {payload.get('prescreen', {}).get('reason', '')}",
                                    )
                                else:
                                    sc = payload.get("scores", {})
                                    total5 = round((sc.get("total", 0)) / 4.0, 2)
                                    cost = payload.get("cost", {}).get("total_cost", 0)
                                    _render_row(
                                        idx, "done", f"✅ {label}",
                                        f"Submission #{payload.get('submission_id')} · {total5}/5 · {sc.get('total',0)}/20 · ${cost:.4f}",
                                    )
                            elif ev_type == "item_error":
                                idx = payload.get("idx")
                                label = payload.get("team_name") or payload.get("url")
                                _render_row(idx, "error", f"❌ {label}", payload.get("detail", ""))
                            elif ev_type == "batch_complete":
                                batch_payload = payload

                        if batch_payload:
                            # Build a merged display table: original columns + AI scores.
                            # We only include rows that were actually submitted (i.e. were in `items`).
                            submitted_row_idxs = {it["excel_row_index"] for it in items if it.get("excel_row_index") is not None}
                            subs_by_row = {s.get("excel_row_index"): s for s in batch_payload.get("submissions", []) if s.get("excel_row_index") is not None}
                            err_by_url = {e.get("url"): e for e in batch_payload.get("errors", [])}

                            merged = []
                            for r in rows:
                                if r.get("_row") not in submitted_row_idxs:
                                    continue
                                sub = subs_by_row.get(r.get("_row"))
                                err = err_by_url.get(r.get("video_demo_url"))
                                entry = {
                                    "Team":   r.get("team_name") or "—",
                                    "Bucket": r.get("bucket") or "",
                                    "URL":    r.get("video_demo_url"),
                                    "Problem & Solution": (r.get("problem_and_solution_statement") or "")[:180],
                                    "Written": (r.get("written_statement") or "")[:180],
                                    "PoC":    r.get("optional_poc_link") or "",
                                    "Final /5":     None,
                                    "Total /20":    None,
                                    "Completeness": None,
                                    "Creativity":   None,
                                    "Design":       None,
                                    "Effectiveness": None,
                                    "Status":       "— not graded —",
                                }
                                if sub and sub.get("status") == "graded":
                                    sc = sub.get("scores", {}) or {}
                                    total20 = sc.get("total", 0) or 0
                                    entry.update({
                                        "Final /5":       round(total20 / 4.0, 2),
                                        "Total /20":      total20,
                                        "Completeness":   sc.get("completeness"),
                                        "Creativity":     sc.get("creativity"),
                                        "Design":         sc.get("design"),
                                        "Effectiveness":  sc.get("effectiveness"),
                                        "Status":         "✅ Graded",
                                    })
                                elif sub and sub.get("status") == "rejected":
                                    entry["Status"] = "⚠️ Pre-screen rejected"
                                elif err:
                                    entry["Status"] = f"❌ {(err.get('detail') or '')[:80]}"
                                merged.append(entry)

                            batch_payload["merged_table"] = merged
                            st.session_state["batch_result"] = batch_payload
                            _fetch_groups.clear()
                            st.rerun()
                    except Exception as e:
                        st.error(f"Batch failed: {e}")


# =========================================================================
# GROUPS TAB
# =========================================================================
with tab_groups:
    try:
        groups = _api_get("/groups").get("groups", [])
    except Exception as e:
        groups = []
        st.error(f"API unreachable: {e}")

    if not groups:
        st.info("No groups yet — create one by uploading an Excel batch or assigning a single submission to a group.")
    else:
        st.markdown('<div class="section-title">All groups</div>', unsafe_allow_html=True)
        # Tabular overview
        overview = [
            {
                "ID": g["id"],
                "Name": g["name"],
                "Videos": g["submission_count"],
                "Avg /20": round(g["avg_total_score"], 2),
                "Avg /5": round(g["avg_total_score"] / 4.0, 2),
                "Cost": g["total_cost"],
                "Created": g["created_at"],
            }
            for g in groups
        ]
        st.dataframe(
            overview,
            hide_index=True,
            use_container_width=True,
            column_config={
                "Avg /20": st.column_config.ProgressColumn("Avg /20", min_value=0, max_value=20, format="%.2f"),
                "Avg /5":  st.column_config.ProgressColumn("Avg /5", min_value=0, max_value=5, format="%.2f"),
                "Cost":    st.column_config.NumberColumn("API Cost", format="$%.4f"),
            },
        )

        st.divider()
        # Group picker for details
        st.markdown('<div class="section-title">Group detail</div>', unsafe_allow_html=True)
        pick_opts = [f"#{g['id']} — {g['name']}" for g in groups]
        picked = st.selectbox("Select a group to view", pick_opts, key="group_picker")
        picked_group = groups[pick_opts.index(picked)]

        # Buttons: enriched download (if source xlsx present), plain download, delete
        dc = st.columns([2, 1, 1, 3])
        with dc[0]:
            if picked_group.get("has_source_xlsx") and picked_group["submission_count"] > 0:
                try:
                    st.download_button(
                        "⬇️ Original + grades (.xlsx)",
                        data=_fetch_xlsx(f"/groups/{picked_group['id']}/export/enriched"),
                        file_name=f"skillslab_group_{picked_group['id']}_enriched.xlsx",
                        mime=XLSX_MIME,
                        type="primary",
                        use_container_width=True,
                    )
                except Exception as e:
                    st.caption(f"Enriched export error: {e}")
            else:
                st.caption("No source Excel stored — re-run the batch to enable enriched export.")
        with dc[1]:
            if picked_group["submission_count"] > 0:
                try:
                    st.download_button(
                        "⬇️ Summary",
                        data=_fetch_xlsx(f"/submissions/export?group_id={picked_group['id']}"),
                        file_name=f"skillslab_group_{picked_group['id']}.xlsx",
                        mime=XLSX_MIME,
                        use_container_width=True,
                    )
                except Exception as e:
                    st.caption(f"Export error: {e}")
        with dc[2]:
            if st.button("🗑️ Delete", key=f"del_{picked_group['id']}", use_container_width=True):
                try:
                    _api_delete(f"/groups/{picked_group['id']}")
                    _fetch_groups.clear()
                    st.rerun()
                except Exception as e:
                    st.error(f"Delete failed: {e}")

        # Load submissions for picked group
        try:
            detail = _api_get(f"/groups/{picked_group['id']}")
            subs = detail.get("submissions", [])
        except Exception as e:
            st.error(f"Failed to load group: {e}")
            subs = []

        if not subs:
            st.caption("No submissions in this group yet.")
        else:
            # Summary stats
            mc = st.columns(4)
            mc[0].metric("Videos", len(subs))
            avg20 = sum(s.get("total_score") or 0 for s in subs) / max(1, len(subs))
            mc[1].metric("Avg score", f"{avg20:.2f}/20", delta=f"{avg20/4.0:.2f}/5")
            mc[2].metric("Total cost", f"${sum(s.get('total_cost') or 0 for s in subs):.4f}")
            mc[3].metric("Rejected", sum(1 for s in subs if (s.get('total_score') or 0) == 0))

            # Table view with key columns
            rows = [
                {
                    "ID": s["id"],
                    "Team": s.get("team_name") or "—",
                    "Bucket": s.get("bucket") or "",
                    "Source": s["source_value"],
                    "Final /5": round((s.get("total_score") or 0) / 4.0, 2),
                    "Total /20": s.get("total_score") or 0,
                    "Completeness": s.get("completeness_score") or 0,
                    "Creativity": s.get("creativity_score") or 0,
                    "Design": s.get("design_score") or 0,
                    "Effectiveness": s.get("effectiveness_score") or 0,
                    "Cost": s.get("total_cost") or 0,
                    "Submitted": s.get("submitted_at"),
                }
                for s in subs
            ]
            st.dataframe(
                rows,
                hide_index=True,
                use_container_width=True,
                column_config={
                    "Source":        st.column_config.LinkColumn("Source", width="medium"),
                    "Final /5":      st.column_config.ProgressColumn("Final /5", min_value=0, max_value=5, format="%.2f"),
                    "Total /20":     st.column_config.ProgressColumn("Total /20", min_value=0, max_value=20, format="%.1f"),
                    "Completeness":  st.column_config.ProgressColumn(min_value=0, max_value=5, format="%.1f"),
                    "Creativity":    st.column_config.ProgressColumn(min_value=0, max_value=5, format="%.1f"),
                    "Design":        st.column_config.ProgressColumn(min_value=0, max_value=5, format="%.1f"),
                    "Effectiveness": st.column_config.ProgressColumn(min_value=0, max_value=5, format="%.1f"),
                    "Cost":          st.column_config.NumberColumn("Cost", format="$%.4f"),
                },
            )

            # Drilldown
            sub_options = [f"#{s['id']} · {s.get('team_name') or s['source_value'][:40]}" for s in subs]
            chosen = st.selectbox("Open a submission", sub_options, key="group_sub_picker")
            chosen_sub = subs[sub_options.index(chosen)]
            st.markdown('<div class="section-title">Selected submission</div>', unsafe_allow_html=True)
            _render_submission_detail(chosen_sub, key_prefix="grp_")


# =========================================================================
# HISTORY TAB
# =========================================================================
with tab_history:
    try:
        submissions = _api_get("/submissions").get("submissions", [])
    except Exception as e:
        submissions = []
        st.error(f"API unreachable: {e}")

    if not submissions:
        st.info("No submissions yet.")
    else:
        top = st.columns([3, 1, 1])
        with top[0]:
            st.markdown('<div class="section-title">All submissions</div>', unsafe_allow_html=True)
            st.caption(f"{len(submissions)} submissions · total spend ${sum(s.get('total_cost') or 0 for s in submissions):.4f}")
        with top[1]:
            ungrouped_only = st.toggle("Ungrouped only", value=False, key="history_ungrouped_only")
        with top[2]:
            try:
                st.download_button(
                    "⬇️ Download (.xlsx)",
                    data=_fetch_xlsx("/submissions/export"),
                    file_name="skillslab_submissions.xlsx",
                    mime=XLSX_MIME,
                    use_container_width=True,
                )
            except Exception as e:
                st.caption(f"Export error: {e}")

        filtered = [s for s in submissions if not s.get("group_id")] if ungrouped_only else submissions

        rows = [
            {
                "ID": s["id"],
                "Group": s.get("group_id") or "",
                "Team": s.get("team_name") or "—",
                "Bucket": s.get("bucket") or "",
                "Source": s["source_value"],
                "Final /5": round((s.get("total_score") or 0) / 4.0, 2),
                "Total /20": s.get("total_score") or 0,
                "Cost": s.get("total_cost") or 0,
                "Submitted": s.get("submitted_at"),
            }
            for s in filtered
        ]
        st.dataframe(
            rows,
            hide_index=True,
            use_container_width=True,
            column_config={
                "Source":    st.column_config.LinkColumn("Source"),
                "Final /5":  st.column_config.ProgressColumn(min_value=0, max_value=5, format="%.2f"),
                "Total /20": st.column_config.ProgressColumn(min_value=0, max_value=20, format="%.1f"),
                "Cost":      st.column_config.NumberColumn(format="$%.4f"),
            },
        )

        st.divider()
        st.markdown('<div class="section-title">Open a submission</div>', unsafe_allow_html=True)
        options = [f"#{s['id']} · {s.get('team_name') or s['source_value'][:60]}" for s in filtered]
        if options:
            chosen = st.selectbox("Submission", options, key="history_pick")
            chosen_sub = filtered[options.index(chosen)]
            _render_submission_detail(chosen_sub, key_prefix="hist_")
