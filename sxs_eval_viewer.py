"""
Meetup Eval Viewer — Streamlit UI for browsing and rating side-by-side evaluations.

Run with: uv run streamlit run meetup_eval_viewer.py
"""

import io
import pathlib
import os
import re
from datetime import datetime

import openpyxl
import pandas as pd
import streamlit as st

# ---------------------------------------------------------------------------
# Constants
# ---------------------------------------------------------------------------
SHEET_NAME = "Hero Use Cases"

LABEL_COLORS = {
    "A": "#0078D4",  # blue
    "B": "#10A37F",  # green
    "C": "#8E44AD",  # purple
}

DIMENSIONS = [
    "Appropriateness",
    "Groundedness",
    "Recall",
    "Usefulness",
    "Naturalness",
    "Overall quality",
]

# Column names in the Excel file
COL_QUESTION = "Question"
COL_BEST = "Best answer (Choose from A, B or C)"
COL_2ND = "2nd best answer (Choose from A, B or C)"
COL_EXPLAIN = "Explain your ranking"
COL_GROUP = "group"

ANSWER_COLS = {
    "A": {
        "actual": "Actual answer A",
        "expected": "Expected answer A",
        "seeding": "Seeding conversation A",
    },
    "B": {
        "actual": "Actual answer B",
        "expected": "Expected answer B",
        "seeding": "Seeding conversation B",
    },
    "C": {
        "actual": "Actual answer C",
        "expected": "Expected answer C",
        "seeding": "Seeding conversation C",
    },
}

# Rating column names per answer letter
RATING_COLS = {}
for _letter in ["A", "B", "C"]:
    RATING_COLS[_letter] = {}
    for _dim in DIMENSIONS:
        RATING_COLS[_letter][_dim] = f"{_letter}_{_dim} (Rate 0 to 3)"
    RATING_COLS[_letter]["Rationale"] = f"{_letter}_Scoring Rationale"

# Excel 1-based column indices for write-back (only rating columns)
WRITE_COL_IDX = {
    COL_BEST: 37,   # AK
    COL_2ND: 38,    # AL
    COL_EXPLAIN: 39, # AM
}
# Answer A ratings: AR(44) through AX(50)
for _i, _dim in enumerate(DIMENSIONS):
    WRITE_COL_IDX[f"A_{_dim} (Rate 0 to 3)"] = 44 + _i
WRITE_COL_IDX["A_Scoring Rationale"] = 50
# Answer B ratings: AZ(52) through BF(58)
for _i, _dim in enumerate(DIMENSIONS):
    WRITE_COL_IDX[f"B_{_dim} (Rate 0 to 3)"] = 52 + _i
WRITE_COL_IDX["B_Scoring Rationale"] = 58
# Answer C ratings: BH(60) through BN(66)
for _i, _dim in enumerate(DIMENSIONS):
    WRITE_COL_IDX[f"C_{_dim} (Rate 0 to 3)"] = 60 + _i
WRITE_COL_IDX["C_Scoring Rationale"] = 66


# ---------------------------------------------------------------------------
# File upload helpers
# ---------------------------------------------------------------------------
def _get_uploaded_file() -> tuple[bytes, str] | None:
    """Return (file_bytes, filename) from session state, or None."""
    if "uploaded_file_bytes" in st.session_state:
        return st.session_state["uploaded_file_bytes"], st.session_state["uploaded_filename"]
    return None


def _excel_col_to_index(col_str: str) -> int:
    """Convert an Excel column letter (e.g. 'AH') to a 0-based column index."""
    result = 0
    for c in col_str.strip().upper():
        result = result * 26 + (ord(c) - ord('A') + 1)
    return result - 1


# ---------------------------------------------------------------------------
# Order-based system mapping
# ---------------------------------------------------------------------------
# The Order column (Z) determines which system maps to A/B/C.
# Systems: ChatGPT (response=V, expected=N, seeding=O)
#          Gemini  (response=W, expected=P, seeding=Q)
#          Copilot (response=U, expected=K, seeding=M)
#
# Order -> (A_system, B_system, C_system)
ORDER_MAP = {
    1: ("copilot", "chatgpt", "gemini"),
    2: ("gemini", "copilot", "chatgpt"),
    3: ("chatgpt", "gemini", "copilot"),
    4: ("copilot", "gemini", "chatgpt"),
    5: ("gemini", "chatgpt", "copilot"),
    6: ("chatgpt", "copilot", "gemini"),
}

SYSTEM_COLS = {
    "chatgpt": {
        "actual": "chatgpt_response",
        "expected": "expected_answer (ChatGPT)",
        "seeding": "seeding_conversation (ChatGPT)",
    },
    "gemini": {
        "actual": "gemini_response",
        "expected": "expected_answer (Gemini)",
        "seeding": "seeding_conversation (Gemini)",
    },
    "copilot": {
        "actual": "copilot_response",
        "expected": "expected_answer (Copilot)",
        "seeding": "seeding_conversation (Copilot)",
    },
}


# ---------------------------------------------------------------------------
# Data loading
# ---------------------------------------------------------------------------
@st.cache_data
def load_memory_profiles(file_bytes: bytes, filename: str) -> pd.DataFrame:
    """Read the Memory Profile sheet from the uploaded file."""
    if filename.lower().endswith(".csv"):
        return pd.DataFrame()  # CSV has no sheets
    return pd.read_excel(io.BytesIO(file_bytes), sheet_name="Memory Profile", engine="openpyxl")


@st.cache_data
def load_data(file_bytes: bytes, filename: str) -> pd.DataFrame:
    """Read the uploaded file and add helper columns."""
    if filename.lower().endswith(".csv"):
        df = pd.read_csv(io.BytesIO(file_bytes))
    else:
        df = pd.read_excel(io.BytesIO(file_bytes), sheet_name=SHEET_NAME, engine="openpyxl")

    # Add excel row numbers for write-back (header is row 1, data starts row 2)
    df["excel_row"] = df.index + 2

    # --- Resolve Order-based A/B/C mapping from source columns ---
    # The formula columns (AA-AJ) have no cached values, so we compute them.
    df[COL_QUESTION] = df["question"]  # AA = D

    # Pre-initialize target columns as object dtype to avoid FutureWarning
    for letter in ["A", "B", "C"]:
        for suffix in ["Actual answer", "Expected answer", "Seeding conversation"]:
            col = f"{suffix} {letter}"
            df[col] = pd.Series(dtype="object", index=df.index)

    for _, row_data in df.iterrows():
        idx = row_data.name
        order = row_data.get("Order")
        if pd.isna(order) or int(order) not in ORDER_MAP:
            continue
        a_sys, b_sys, c_sys = ORDER_MAP[int(order)]
        for letter, sys_name in [("A", a_sys), ("B", b_sys), ("C", c_sys)]:
            sys_cols = SYSTEM_COLS[sys_name]
            df.at[idx, f"Actual answer {letter}"] = row_data.get(sys_cols["actual"])
            df.at[idx, f"Expected answer {letter}"] = row_data.get(sys_cols["expected"])
            df.at[idx, f"Seeding conversation {letter}"] = row_data.get(sys_cols["seeding"])

    # --- Read meetup_group directly from column BP in Hero Use Cases ---
    # (No longer joining from the separate Grouping sheet)
    if COL_GROUP in df.columns:
        df[COL_GROUP] = pd.to_numeric(df[COL_GROUP], errors="coerce")

    # Clean best / 2nd best columns
    for col in [COL_BEST, COL_2ND]:
        if col in df.columns:
            df[col] = df[col].astype(str).str.strip()
            df.loc[~df[col].isin(["A", "B", "C"]), col] = pd.NA

    # Has Rating flag: true if any of the rating dimensions are filled
    def _has_rating(row):
        if pd.notna(row.get(COL_BEST)):
            return True
        for letter in ["A", "B", "C"]:
            for dim in DIMENSIONS:
                col_name = RATING_COLS[letter][dim]
                if col_name in row.index and pd.notna(row[col_name]):
                    val = row[col_name]
                    if isinstance(val, (int, float)) and val > 0:
                        return True
        return False

    df["Has Rating"] = df.apply(_has_rating, axis=1)

    # --- Determine scoring letter per row from scoring_column_answer ---
    def _scoring_letter(row):
        col_ref = row.get("scoring_column_answer")
        if pd.isna(col_ref) or not str(col_ref).strip():
            return None
        idx = _excel_col_to_index(str(col_ref).strip())
        if idx < 0 or idx >= len(df.columns):
            return None
        # Compare the value at that column with computed Actual answer A/B/C
        scoring_val = row.iloc[idx]
        if pd.notna(scoring_val):
            scoring_str = str(scoring_val).strip()
            for letter in ["A", "B", "C"]:
                actual = row.get(f"Actual answer {letter}")
                if pd.notna(actual) and scoring_str == str(actual).strip():
                    return letter
        # Fallback: use column name at that index
        col_name = df.columns[idx]
        for letter in ["A", "B", "C"]:
            if f"answer {letter}" in str(col_name).lower():
                return letter
        return None

    if "scoring_column_answer" in df.columns:
        df["scoring_letter"] = df.apply(_scoring_letter, axis=1)
    else:
        df["scoring_letter"] = None

    return df


# ---------------------------------------------------------------------------
# Persistent session state
# ---------------------------------------------------------------------------
# Streamlit deletes widget state when widgets are not rendered (e.g. after
# page navigation).  We keep a separate ``st.session_state["rd"]`` dict
# (short for "ratings data") that is never tied to any widget, so values
# survive across page changes.  Helper functions below read/write this dict
# and sync it with widgets via ``on_change`` callbacks.
# ---------------------------------------------------------------------------

def _rd() -> dict:
    """Return the persistent ratings-data dict, creating it if needed."""
    if "rd" not in st.session_state:
        st.session_state["rd"] = {}
    return st.session_state["rd"]


def _rd_get(key: str, default=None):
    """Read a value from the persistent store."""
    return _rd().get(key, default)


def _rd_set(key: str, value) -> None:
    """Write a value to the persistent store."""
    _rd()[key] = value


def _sync_widget_to_rd(widget_key: str) -> None:
    """on_change callback: copy current widget value into persistent store."""
    _rd()[widget_key] = st.session_state[widget_key]


def _restore_widget(key: str) -> None:
    """Before rendering a widget, restore its key from the persistent store."""
    rd = _rd()
    if key in rd:
        st.session_state[key] = rd[key]


def init_session_state(df: pd.DataFrame) -> None:
    """Populate persistent store from existing Excel data on first load."""
    if _rd_get("__initialized__"):
        return

    rd = _rd()
    for _, row in df.iterrows():
        qid = row["question_id"]

        # Best answer (as list for multiselect)
        best_val = row.get(COL_BEST)
        rd.setdefault(f"best_{qid}", [best_val] if pd.notna(best_val) and best_val in ["A", "B", "C"] else [])

        # 2nd best answer
        second_val = row.get(COL_2ND)
        rd.setdefault(f"second_{qid}", [second_val] if pd.notna(second_val) and second_val in ["A", "B", "C"] else [])

        # Explain ranking
        explain = row.get(COL_EXPLAIN)
        rd.setdefault(f"explain_{qid}", str(explain) if pd.notna(explain) else "")

        # Dimension ratings and rationale for each answer
        for letter in ["A", "B", "C"]:
            for dim in DIMENSIONS:
                col_name = RATING_COLS[letter][dim]
                val = row.get(col_name)
                if pd.notna(val) and isinstance(val, (int, float)) and val in [0, 1, 2, 3]:
                    rd.setdefault(f"{letter}_{dim}_{qid}", int(val))
                else:
                    rd.setdefault(f"{letter}_{dim}_{qid}", None)

            rat_col = RATING_COLS[letter]["Rationale"]
            rat_val = row.get(rat_col)
            rd.setdefault(f"{letter}_Rationale_{qid}", str(rat_val) if pd.notna(rat_val) else "")

    rd["__initialized__"] = True


def apply_live_ratings(df: pd.DataFrame) -> pd.DataFrame:
    """Overlay current session-state ratings onto the DataFrame for display."""
    rd = _rd()
    df = df.copy()
    for i, row in df.iterrows():
        qid = row["question_id"]

        best = rd.get(f"best_{qid}", [])
        df.at[i, COL_BEST] = ", ".join(best) if best else pd.NA

        second = rd.get(f"second_{qid}", [])
        df.at[i, COL_2ND] = ", ".join(second) if second else pd.NA

        explain = rd.get(f"explain_{qid}", "")
        df.at[i, COL_EXPLAIN] = explain if explain else pd.NA

        for letter in ["A", "B", "C"]:
            for dim in DIMENSIONS:
                key = f"{letter}_{dim}_{qid}"
                val = rd.get(key)
                col_name = RATING_COLS[letter][dim]
                if col_name in df.columns:
                    df.at[i, col_name] = val

            rat_key = f"{letter}_Rationale_{qid}"
            rat_val = rd.get(rat_key, "")
            rat_col = RATING_COLS[letter]["Rationale"]
            if rat_col in df.columns:
                df.at[i, rat_col] = rat_val if rat_val else pd.NA

    # Recompute Has Rating
    def _has_rating(row):
        if pd.notna(row.get(COL_BEST)) and str(row.get(COL_BEST)).strip():
            return True
        for letter in ["A", "B", "C"]:
            for dim in DIMENSIONS:
                col_name = RATING_COLS[letter][dim]
                if col_name in row.index and pd.notna(row[col_name]):
                    val = row[col_name]
                    if isinstance(val, (int, float)) and val >= 0:
                        return True
        return False

    df["Has Rating"] = df.apply(_has_rating, axis=1)
    return df


# ---------------------------------------------------------------------------
# Sidebar filters
# ---------------------------------------------------------------------------
def sidebar_filters(df: pd.DataFrame) -> pd.DataFrame:
    """Render sidebar controls and return filtered DataFrame."""
    st.sidebar.header("Filters")

    # Group filter  (renamed from "Meetup Group")
    groups = sorted(df[COL_GROUP].dropna().unique().tolist())
    groups_int = [int(g) for g in groups if pd.notna(g)]
    selected_groups = st.sidebar.multiselect(
        "Group", groups_int, default=groups_int
    )

    # Rating status
    rating_status = st.sidebar.radio(
        "Rating status", ["All", "Rated only", "Unrated only"], index=0
    )

    # Keyword search
    keyword = st.sidebar.text_input("Question keyword search", "")

    # Question ID search
    qid_search = st.sidebar.text_input("Question ID search", "")

    st.sidebar.divider()

    # Apply filters first so progress reflects the filtered set
    mask = df[COL_GROUP].isin(selected_groups)

    if rating_status == "Rated only":
        mask &= df["Has Rating"]
    elif rating_status == "Unrated only":
        mask &= ~df["Has Rating"]

    if keyword:
        mask &= df[COL_QUESTION].astype(str).str.contains(
            keyword, case=False, na=False
        )

    if qid_search:
        mask &= df["question_id"].astype(str).str.contains(
            qid_search, case=False, na=False
        )

    filtered = df[mask].reset_index(drop=True)

    # Progress indicator — based on the selected groups (ignoring rating filter)
    group_mask = df[COL_GROUP].isin(selected_groups)
    group_total = int(group_mask.sum())
    group_rated = int((df[group_mask]["Has Rating"]).sum())
    st.sidebar.metric("Progress", f"{group_rated} / {group_total} rated")

    st.sidebar.divider()

    # Save / Download button
    timestamp = datetime.now().strftime("%Y%m%d-%H%M%S")
    username = os.getenv("USER") or os.getenv("USERNAME") or "unknown"
    download_filename = f"meetup_eval_ratings_{username}_{timestamp}.xlsx"
    excel_bytes = save_to_excel(df)
    st.sidebar.download_button(
        "Save All Changes",
        data=excel_bytes,
        file_name=download_filename,
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary",
        use_container_width=True,
    )

    return filtered


# ---------------------------------------------------------------------------
# Save to Excel — writes a dedicated "Ratings" tab so source data is untouched
# ---------------------------------------------------------------------------
RATINGS_SHEET = "Ratings"

# Column order for the Ratings sheet (matches the Result Table view)
_RATINGS_HEADERS = (
    ["question_id", "Question", "Group", "Best Answer", "2nd Best Answer",
     "Explain Ranking", "Has Rating"]
    + [f"Rating: {d}" for d in DIMENSIONS]
    + ["Rating: Rationale"]
)


def save_to_excel(df: pd.DataFrame) -> bytes:
    """Build an Excel workbook with all ratings and return it as bytes."""
    rd = _rd()
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = RATINGS_SHEET

    # Write header row
    for col_idx, header in enumerate(_RATINGS_HEADERS, start=1):
        ws.cell(row=1, column=col_idx, value=header)

    # Write one row per question
    for row_num, (_, row) in enumerate(df.iterrows(), start=2):
        qid = row["question_id"]
        col = 1

        # question_id
        ws.cell(row=row_num, column=col, value=qid); col += 1
        # Question
        ws.cell(row=row_num, column=col, value=row.get(COL_QUESTION)); col += 1
        # Group
        grp = row.get(COL_GROUP)
        ws.cell(row=row_num, column=col, value=int(grp) if pd.notna(grp) else None); col += 1

        # Best answer
        best = rd.get(f"best_{qid}", [])
        ws.cell(row=row_num, column=col, value=", ".join(best) if best else None); col += 1

        # 2nd best
        second = rd.get(f"second_{qid}", [])
        ws.cell(row=row_num, column=col, value=", ".join(second) if second else None); col += 1

        # Explanation
        explain = rd.get(f"explain_{qid}", "")
        ws.cell(row=row_num, column=col, value=explain or None); col += 1

        # Has Rating
        has_rating = bool(best) or any(
            rd.get(f"{letter}_{dim}_{qid}") is not None and rd.get(f"{letter}_{dim}_{qid}") >= 0
            for letter in ["A", "B", "C"] for dim in DIMENSIONS
        )
        ws.cell(row=row_num, column=col, value=has_rating); col += 1

        # Scoring letter ratings (matches the Result Table — one set of rating columns)
        scoring_letter = row.get("scoring_letter")
        for dim in DIMENSIONS:
            val = None
            if scoring_letter in ("A", "B", "C"):
                val = rd.get(f"{scoring_letter}_{dim}_{qid}")
            ws.cell(row=row_num, column=col, value=val); col += 1

        # Rationale for scoring letter
        rat_val = None
        if scoring_letter in ("A", "B", "C"):
            rat_val = rd.get(f"{scoring_letter}_Rationale_{qid}", "")
        ws.cell(row=row_num, column=col, value=rat_val or None); col += 1

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


# ---------------------------------------------------------------------------
# Helpers — content formatting
# ---------------------------------------------------------------------------
_TURN_RE = re.compile(
    r"((?:Human|AI|User|Assistant)\s*[-\u2013\u2014]?\s*Turn\s*\d+)",
    re.IGNORECASE,
)
_CONV_HEADER_RE = re.compile(
    r"^(Conversation\s+\S+)", re.IGNORECASE | re.MULTILINE
)


def _format_conversation(text: str) -> str:
    """Format a seeding conversation with visual turn separators."""
    if not text or text.strip() == "":
        return "\u2014"
    text = _CONV_HEADER_RE.sub(r"**\1**", text)
    text = _TURN_RE.sub(r"\n\n---\n**\1**", text)
    return text.strip()


def _has_content(val) -> bool:
    """Check if a value has meaningful content."""
    if pd.isna(val):
        return False
    s = str(val).strip()
    return s not in ("", "0", "nan", "None", "0.0")


# ---------------------------------------------------------------------------
# Shared pagination helper
# ---------------------------------------------------------------------------
def _render_paginator(df: pd.DataFrame, page_key: str, prefix: str):
    """Render prev/next paginator and return (start, end) indices."""
    if page_key not in st.session_state:
        st.session_state[page_key] = 1

    # Hide +/- steppers on number input
    st.markdown(
        """<style>
        button[data-testid="stNumberInputStepUp"],
        button[data-testid="stNumberInputStepDown"] {display: none !important;}
        </style>""",
        unsafe_allow_html=True,
    )

    page_size = 1
    total_pages = max(1, -(-len(df) // page_size))

    if st.session_state[page_key] > total_pages:
        st.session_state[page_key] = total_pages

    def _go_prev():
        new_val = max(1, st.session_state[page_key] - 1)
        st.session_state[page_key] = new_val
        st.session_state[f"{prefix}_page_input"] = new_val

    def _go_next():
        new_val = min(total_pages, st.session_state[page_key] + 1)
        st.session_state[page_key] = new_val
        st.session_state[f"{prefix}_page_input"] = new_val

    col_prev, col_input, col_label, col_next, _ = st.columns([0.4, 0.6, 0.4, 0.4, 4.2])
    with col_prev:
        st.button("◀", disabled=st.session_state[page_key] <= 1, key=f"{prefix}_prev", on_click=_go_prev)
    with col_input:
        new_page = st.number_input(
            "Page", min_value=1, max_value=total_pages,
            value=st.session_state[page_key], step=1,
            label_visibility="collapsed", key=f"{prefix}_page_input",
        )
        if new_page != st.session_state[page_key]:
            st.session_state[page_key] = new_page
            st.rerun()
    with col_label:
        st.markdown(
            f"<div style='font-weight:600;white-space:nowrap;line-height:42px'>"
            f"/ {total_pages}</div>",
            unsafe_allow_html=True,
        )
    with col_next:
        st.button("▶", disabled=st.session_state[page_key] >= total_pages, key=f"{prefix}_next", on_click=_go_next)

    page = st.session_state[page_key]
    start = (page - 1) * page_size
    end = min(start + page_size, len(df))
    st.caption(f"Showing questions {start + 1}\u2013{end} of {len(df)}")
    return start, end


# ---------------------------------------------------------------------------
# Task 1: Rank Answers
# ---------------------------------------------------------------------------
def render_task1_rank(df: pd.DataFrame) -> None:
    """Paginated view for reviewing A/B/C answers and ranking them."""
    if df.empty:
        st.info("No questions match the current filters.")
        return

    start, end = _render_paginator(df, "task1_page", "t1")

    for idx in range(start, end):
        row = df.iloc[idx]
        _render_rank_card(row, idx + 1)


def _render_rank_card(row: pd.Series, number: int) -> None:
    """Render a ranking card: show A/B/C answers and let user rank them."""
    qid = row["question_id"]
    group = row.get(COL_GROUP, "")

    with st.container(border=True):
        st.markdown(f"### Q{number} &nbsp; `{qid}` &nbsp; Group: {int(group) if pd.notna(group) else '?'}")
        st.markdown(
            f"<p style='font-size:1.2em;color:#111;font-weight:500;margin:4px 0 12px 0'>"
            f"{row[COL_QUESTION]}</p>",
            unsafe_allow_html=True,
        )

        # Ranking inputs (at the top)
        _render_ranking_inputs(qid)

        st.divider()

        letters = ["A", "B", "C"]
        colors = [LABEL_COLORS[l] for l in letters]
        infos = [ANSWER_COLS[l] for l in letters]

        # Actual answers
        cols = st.columns(3)
        for i, (letter, color, info) in enumerate(zip(letters, colors, infos)):
            with cols[i]:
                st.markdown(
                    f"<span style='color:{color};font-weight:bold;font-size:1.15em'>"
                    f"Answer {letter}</span>",
                    unsafe_allow_html=True,
                )
                actual = str(row.get(info["actual"], "\u2014"))
                if actual in ("nan", "None", ""):
                    actual = "\u2014"
                st.markdown(
                    f"<div style='height:400px;overflow-y:auto;padding:10px;"
                    f"border:1px solid {color}44;border-radius:8px;"
                    f"background-color:{color}08;line-height:1.6'>{actual}</div>",
                    unsafe_allow_html=True,
                )

        # Expected answers
        cols = st.columns(3)
        for i, (letter, color, info) in enumerate(zip(letters, colors, infos)):
            with cols[i]:
                with st.expander(f"**Expected Answer - {letter}**", expanded=True):
                    expected = str(row.get(info["expected"], "\u2014"))
                    if expected in ("nan", "None", ""):
                        expected = "\u2014"
                    st.markdown(
                        f"<div style='max-height:200px;overflow-y:auto;padding:8px;"
                        f"border-left:3px solid {color};background-color:{color}08;"
                        f"border-radius:0 8px 8px 0;line-height:1.5'>{expected}</div>",
                        unsafe_allow_html=True,
                    )

        # Seeding conversations
        cols = st.columns(3)
        for i, (letter, color, info) in enumerate(zip(letters, colors, infos)):
            with cols[i]:
                with st.expander(f"**Seeding Conversation - {letter}**", expanded=True):
                    seeding = row.get(info["seeding"])
                    if _has_content(seeding):
                        formatted = _format_conversation(str(seeding))
                        st.markdown(
                            f"<div style='max-height:400px;overflow-y:auto;padding:8px;"
                            f"font-size:0.9em;border:1px solid #ddd;border-radius:8px;"
                            f"line-height:1.5'>{formatted}</div>",
                            unsafe_allow_html=True,
                        )
                    else:
                        st.caption("No seeding conversation")


# ---------------------------------------------------------------------------
# Task 2: Rate Answer
# ---------------------------------------------------------------------------
def render_task2_rate(df: pd.DataFrame) -> None:
    """Paginated view for rating a single answer per question."""
    if df.empty:
        st.info("No questions match the current filters.")
        return

    start, end = _render_paginator(df, "task2_page", "t2")

    for idx in range(start, end):
        row = df.iloc[idx]
        _render_rate_card(row, idx + 1)


def _render_rate_card(row: pd.Series, number: int) -> None:
    """Render a rating card: show the scoring answer and dimension ratings."""
    qid = row["question_id"]
    group = row.get(COL_GROUP, "")

    with st.container(border=True):
        st.markdown(f"### Q{number} &nbsp; `{qid}` &nbsp; Group: {int(group) if pd.notna(group) else '?'}")
        st.markdown(
            f"<p style='font-size:1.2em;color:#111;font-weight:500;margin:4px 0 12px 0'>"
            f"{row[COL_QUESTION]}</p>",
            unsafe_allow_html=True,
        )

        scoring_letter = row.get("scoring_letter")
        if not scoring_letter or scoring_letter not in ["A", "B", "C"]:
            st.warning("No scoring answer configured for this question.")
            return

        info = ANSWER_COLS[scoring_letter]

        col_content, col_ratings = st.columns([3, 1])

        with col_content:
            st.markdown(
                "<span style='font-weight:bold;font-size:1.15em'>Answer</span>",
                unsafe_allow_html=True,
            )
            actual = str(row.get(info["actual"], "\u2014"))
            if actual in ("nan", "None", ""):
                actual = "\u2014"
            st.markdown(
                f"<div style='max-height:500px;overflow-y:auto;padding:10px;"
                f"border:1px solid #ccc;border-radius:8px;"
                f"background-color:#f9f9f9;line-height:1.6'>{actual}</div>",
                unsafe_allow_html=True,
            )

            with st.expander("**Expected Answer**", expanded=True):
                expected = str(row.get(info["expected"], "\u2014"))
                if expected in ("nan", "None", ""):
                    expected = "\u2014"
                st.markdown(
                    f"<div style='max-height:200px;overflow-y:auto;padding:8px;"
                    f"border-left:3px solid #666;background-color:#f5f5f5;"
                    f"border-radius:0 8px 8px 0;line-height:1.5'>{expected}</div>",
                    unsafe_allow_html=True,
                )

            with st.expander("**Seeding Conversation**", expanded=True):
                seeding = row.get(info["seeding"])
                if _has_content(seeding):
                    formatted = _format_conversation(str(seeding))
                    st.markdown(
                        f"<div style='max-height:400px;overflow-y:auto;padding:8px;"
                        f"font-size:0.9em;border:1px solid #ddd;border-radius:8px;"
                        f"line-height:1.5'>{formatted}</div>",
                        unsafe_allow_html=True,
                    )
                else:
                    st.caption("No seeding conversation")

        with col_ratings:
            _render_ratings(qid, scoring_letter)


def _render_ranking_inputs(qid: str) -> None:
    """Render best/2nd-best multiselects and explanation text area."""
    col1, col2 = st.columns(2)

    # Restore widget keys from persistent store before rendering
    _restore_widget(f"best_{qid}")
    _restore_widget(f"second_{qid}")
    _restore_widget(f"explain_{qid}")

    with col1:
        best = st.multiselect(
            "Best personalization",
            options=["A", "B", "C"],
            key=f"best_{qid}",
            on_change=_sync_widget_to_rd,
            args=(f"best_{qid}",),
            placeholder="Choose 1, or more, or none",
        )

    with col2:
        # Filter out choices already picked as best
        second_options = [x for x in ["A", "B", "C"] if x not in best]
        # Clean up current 2nd-best selection to remove any that conflict
        current_second = st.session_state.get(f"second_{qid}", [])
        valid_second = [x for x in current_second if x in second_options]
        if valid_second != current_second:
            st.session_state[f"second_{qid}"] = valid_second
            _rd_set(f"second_{qid}", valid_second)

        st.multiselect(
            "2nd best personalization",
            options=second_options,
            key=f"second_{qid}",
            on_change=_sync_widget_to_rd,
            args=(f"second_{qid}",),
            placeholder="Choose 1, or more, or none",
        )

    st.text_area(
        "Explain your ranking",
        key=f"explain_{qid}",
        on_change=_sync_widget_to_rd,
        args=(f"explain_{qid}",),
        height=68,
        placeholder="Why did you rank the answers this way?",
    )


def _render_ratings(qid: str, letter: str, color: str = "#333") -> None:
    """Render dimension ratings and rationale for one answer."""
    st.markdown(
        "<span style='font-weight:bold'>Rate this Answer</span>",
        unsafe_allow_html=True,
    )

    for dim in DIMENSIONS:
        key = f"{letter}_{dim}_{qid}"
        current = _rd_get(key)
        options = [0, 1, 2, 3]
        idx = options.index(current) if current in options else None

        st.radio(
            dim,
            options=options,
            index=idx,
            horizontal=True,
            key=key,
            on_change=_sync_widget_to_rd,
            args=(key,),
        )

    # Rationale
    rat_key = f"{letter}_Rationale_{qid}"
    _restore_widget(rat_key)
    st.text_area(
        "Scoring Rationale",
        key=rat_key,
        on_change=_sync_widget_to_rd,
        args=(rat_key,),
        height=68,
        placeholder="Justify your ratings for this answer...",
    )



# ---------------------------------------------------------------------------
# Data Table
# ---------------------------------------------------------------------------
def render_data_table(df: pd.DataFrame) -> None:
    """Full sortable table view."""
    display_cols = [
        "question_id",
        COL_QUESTION,
        COL_GROUP,
        COL_BEST,
        COL_2ND,
        COL_EXPLAIN,
        "Has Rating",
    ]

    # Build a copy so we can inject user-entered rating values from session state
    table_df = df[display_cols if all(c in df.columns for c in display_cols)
                  else [c for c in display_cols if c in df.columns]].copy()

    # Add user-entered rating columns (from rd) for the scoring letter
    rd = _rd()
    for dim in DIMENSIONS:
        col_name = f"Rating: {dim}"
        table_df[col_name] = [
            rd.get(f"{row.get('scoring_letter')}_{dim}_{row['question_id']}")
            if row.get("scoring_letter") in ("A", "B", "C") else None
            for _, row in df.iterrows()
        ]

    rationale_col = "Rating: Rationale"
    table_df[rationale_col] = [
        rd.get(f"{row.get('scoring_letter')}_Rationale_{row['question_id']}")
        if row.get("scoring_letter") in ("A", "B", "C") else None
        for _, row in df.iterrows()
    ]

    st.dataframe(
        table_df,
        width="stretch",
        height=600,
        column_config={
            COL_QUESTION: st.column_config.TextColumn("Question", width="large"),
            COL_EXPLAIN: st.column_config.TextColumn("Explanation", width="large"),
            rationale_col: st.column_config.TextColumn("Rating: Rationale", width="large"),
        },
    )


# ---------------------------------------------------------------------------
# Memory Profile Tab
# ---------------------------------------------------------------------------
def render_memory_profile() -> None:
    """Render the Memory Profile review tab."""
    upload_info = _get_uploaded_file()
    if upload_info is None:
        st.info("No file uploaded.")
        return
    file_bytes, filename = upload_info
    mp_df = load_memory_profiles(file_bytes, filename)
    if mp_df.empty:
        st.info("Memory Profile data is not available for CSV files.")
        return

    st.subheader("Memory Profiles")
    st.caption(
        "Review the memory profile assigned to each group before evaluating questions."
    )

    # Build group options from the 'group' column
    group_options = mp_df["group"].tolist()
    selected = st.selectbox("Select Group", options=group_options)

    profile_text = mp_df.loc[mp_df["group"] == selected, "memory_profile"].iloc[0]

    st.divider()
    # Escape $ signs so they aren't treated as KaTeX math delimiters
    st.markdown(profile_text.replace("$", "\\$"))


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------
def main() -> None:
    st.set_page_config(
        page_title="Personalization Quality Competitor SxS Evaluation Viewer",
        page_icon="\u2696\ufe0f",
        layout="wide",
    )

    # Always show sidebar scrollbar (override macOS auto-hide) + reduce sidebar top padding
    st.markdown(
        """<style>
        /* Bookmark-style tabs */
        div[data-testid="stTabs"] div[role="tablist"] {
            gap: 4px !important;
            border-bottom: 2px solid #ddd !important;
        }
        div[data-testid="stTabs"] div[role="tablist"] button[role="tab"] {
            background-color: #e8e8e8 !important;
            border: 1px solid #ccc !important;
            border-bottom: none !important;
            border-radius: 8px 8px 0 0 !important;
            padding: 10px 22px !important;
            font-weight: 600 !important;
            color: #555 !important;
            margin-bottom: -2px !important;
            font-size: 0.95rem !important;
        }
        div[data-testid="stTabs"] div[role="tablist"] button[role="tab"][aria-selected="true"] {
            background-color: #ff4b4b !important;
            border: 2px solid #ff4b4b !important;
            border-bottom: 2px solid #ff4b4b !important;
            color: #ffffff !important;
            font-weight: 600 !important;
        }
        div[data-testid="stTabs"] div[role="tablist"] button[role="tab"]:hover {
            background-color: #f0f0f0 !important;
            color: #333 !important;
        }
        div[data-testid="stTabs"] div[role="tablist"] button[role="tab"][aria-selected="true"]:hover {
            background-color: #ff4b4b !important;
            color: #ffffff !important;
        }
        div[data-testid="stTabs"] div[role="tablist"] button[role="tab"][aria-selected="true"]:hover div[data-testid="stMarkdownContainer"],
        div[data-testid="stTabs"] div[role="tablist"] button[role="tab"][aria-selected="true"]:hover div[data-testid="stMarkdownContainer"] p {
            color: #ffffff !important;
        }
        /* Hide the default red underline indicator */
        div[data-testid="stTabs"] div[role="tablist"] button[role="tab"] div[data-testid="stMarkdownContainer"] {
            color: inherit !important;
        }
        div[data-testid="stTabs"] div[role="tablist"] button[role="tab"][aria-selected="true"] div[data-testid="stMarkdownContainer"],
        div[data-testid="stTabs"] div[role="tablist"] button[role="tab"][aria-selected="true"] div[data-testid="stMarkdownContainer"] p {
            font-weight: 600 !important;
            color: #ffffff !important;
        }
        div[data-testid="stTabs"] [data-baseweb="tab-highlight"] {
            display: none !important;
        }
        div[data-testid="stTabs"] [data-baseweb="tab-border"] {
            display: none !important;
        }
        /* Sidebar styling */
        section[data-testid="stSidebar"],
        section[data-testid="stSidebar"] > div,
        [data-testid="stSidebarContent"],
        [data-testid="stSidebarUserContent"],
        [data-testid="stSidebarHeader"] {
            padding-top: 0 !important;
            margin-top: 0 !important;
        }
        /* Compact spacing inside sidebar elements */
        [data-testid="stSidebar"] .block-container,
        [data-testid="stSidebar"] [data-testid="stVerticalBlock"] > div {
            gap: 0.5rem !important;
        }
        /* Reduce divider margins in sidebar */
        [data-testid="stSidebar"] hr {
            margin-top: 0.25rem !important;
            margin-bottom: 0.25rem !important;
        }
        /* Reduce sidebar header margins */
        [data-testid="stSidebar"] [data-testid="stHeadingWithActionElements"] {
            margin-top: 0 !important;
            margin-bottom: 0 !important;
            padding-top: 0 !important;
            padding-bottom: 0 !important;
        }
        section[data-testid="stSidebar"] > div {
            overflow-y: scroll !important;
            scrollbar-color: rgba(0,0,0,0.3) transparent;
            scrollbar-width: thin;
        }
        section[data-testid="stSidebar"] > div::-webkit-scrollbar {
            -webkit-appearance: none;
            width: 8px;
            display: block !important;
        }
        section[data-testid="stSidebar"] > div::-webkit-scrollbar-track {
            background: transparent;
        }
        section[data-testid="stSidebar"] > div::-webkit-scrollbar-thumb {
            background-color: rgba(0, 0, 0, 0.3);
            border-radius: 4px;
            min-height: 40px;
        }
        [data-testid="stSidebarContent"] {
            overflow-y: scroll !important;
            scrollbar-color: rgba(0,0,0,0.3) transparent;
            scrollbar-width: thin;
        }
        [data-testid="stSidebarContent"]::-webkit-scrollbar {
            -webkit-appearance: none;
            width: 8px;
            display: block !important;
        }
        [data-testid="stSidebarContent"]::-webkit-scrollbar-track {
            background: transparent;
        }
        [data-testid="stSidebarContent"]::-webkit-scrollbar-thumb {
            background-color: rgba(0, 0, 0, 0.3);
            border-radius: 4px;
            min-height: 40px;
        }
        </style>""",
        unsafe_allow_html=True,
    )

    st.title("Personalization Quality Competitor SxS Evaluation Viewer")
    st.caption(
        "Browse and rank the side-by-side evaluations of answers A, B, and C in task 1. "
        "Rate the response in task 2. "
        "Click **Save All Changes** in the sidebar to write ratings back to the Excel file."
    )

    # --- File upload (top of sidebar) ---
    # Restyle file_uploader to look like a simple button
    st.markdown(
        """<style>
        [data-testid="stSidebar"] [data-testid="stFileUploaderFile"] {
            display: none !important;
        }
        [data-testid="stSidebar"] [data-testid="stFileUploader"] label {
            display: none !important;
        }
        [data-testid="stSidebar"] [data-testid="stFileUploaderDropzone"] {
            background: none !important;
            border: none !important;
            padding: 0 !important;
        }
        [data-testid="stSidebar"] [data-testid="stFileUploaderDropzone"] > div {
            display: none !important;
        }
        [data-testid="stSidebar"] [data-testid="stFileUploaderDropzone"] > button {
            display: flex !important;
            width: 100% !important;
            justify-content: center !important;
            background-color: #0078D4 !important;
            color: white !important;
            border: none !important;
            padding: 0.5rem 1rem !important;
            border-radius: 0.5rem !important;
            font-weight: 600 !important;
            font-size: 0.95rem !important;
            font-size: 0 !important;
        }
        [data-testid="stSidebar"] [data-testid="stFileUploaderDropzone"] > button::after {
            content: "Upload Data";
            font-size: 0.95rem !important;
        }
        [data-testid="stSidebar"] [data-testid="stFileUploaderDropzone"] > button:hover {
            background-color: #106EBE !important;
        }
        [data-testid="stSidebar"] [data-testid="stFileUploaderDropzoneInstructions"] {
            display: none !important;
        }
        </style>""",
        unsafe_allow_html=True,
    )
    uploaded_file = st.sidebar.file_uploader(
        "Upload Data",
        type=["xlsx", "xls", "csv"],
        key="file_uploader",
        label_visibility="collapsed",
    )
    if uploaded_file is not None:
        st.session_state["uploaded_file_bytes"] = uploaded_file.getvalue()
        st.session_state["uploaded_filename"] = uploaded_file.name

    upload_info = _get_uploaded_file()
    if upload_info is None:
        st.sidebar.caption("Upload Excel or CSV file")
        st.info("Please upload an Excel or CSV file using the sidebar to get started.")
        st.stop()

    file_bytes, filename = upload_info
    st.sidebar.caption(f"Loaded: **{filename}**")
    st.sidebar.divider()

    df = load_data(file_bytes, filename)
    init_session_state(df)

    # Apply live session-state ratings so filters, summary, and data table
    # reflect current edits (not just what's saved in the Excel file).
    df = apply_live_ratings(df)

    filtered = sidebar_filters(df)

    tab0, tab1, tab2, tab3 = st.tabs(
        ["Task 0: Read Through Memory Profile", "Task 1: Rank Answers",
         "Task 2: Rate Answer", "Result Table"]
    )

    with tab0:
        render_memory_profile()

    with tab1:
        render_task1_rank(filtered)

    with tab2:
        render_task2_rate(filtered)

    with tab3:
        render_data_table(filtered)


if __name__ == "__main__":
    main()
