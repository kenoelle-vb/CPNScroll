# streamlit run "C:/Users/keno/OneDrive/Documents/Projects/Apple Developer Academy Training/CPNS Doomscroll/doomscroll.py"

import io
import os
import re
import math
import time
import random
from datetime import datetime

import pandas as pd
import streamlit as st
import streamlit.components.v1 as components
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.graphics.shapes import Circle, Drawing, Line, Polygon, Rect, String
from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle


# ==============================================================================
# 0. QUICK CONFIGURATION & TUNING VARIABLES (EDIT HERE ANYTIME)
# ==============================================================================
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
EXCEL_FILENAME = "CPNS_Master_Question_Bank.xlsx"
EXCEL_FILE_PATH = os.path.join(BASE_DIR, EXCEL_FILENAME)

# How long (in seconds) the bottom progress bar pauses before auto-loading
# the next batch of questions. Set to 0 for instant loading, or 3.0 for a
# psychological pacing buffer between batches.
SCROLL_DELAY_SECONDS = 1.0

# How many question cards are rendered initially and appended each time you
# reach the bottom of the feed. Lower numbers (e.g., 1-3) keep per-question
# timer tracking sharp and make mobile scrolling snappy.
QUESTIONS_PER_BATCH = 1

# Probability (0.0 to 1.0) that a previously missed question is re-injected
# into the upcoming feed for active-recall spaced repetition.
MISSED_RECALL_PROBABILITY = 0.35

AVAILABLE_TOPICS = ["TWK", "TIU", "TKP"]


# ==============================================================================
# 1. PAGE CONFIG & CROSS-DEVICE RESPONSIVE CSS
# ==============================================================================
st.set_page_config(
    page_title="CPNScroll by Keno",
    page_icon="🎯",
    layout="centered",
    initial_sidebar_state="collapsed",
)

st.markdown(
    """
    <style>
    /* Hide default Streamlit chrome for native mobile app feel */
    header[data-testid="stHeader"] {display: none;}
    footer {display: none;}
    [data-testid="collapsedControl"] {display: none;}

    /* Dark OLED background & fluid mobile-first container */
    .stApp {
        background-color: #0e1012;
        color: #f0f2f5;
    }
    .block-container {
        max-width: 680px !important;
        padding-top: 0.85rem !important;
        padding-bottom: 8.5rem !important; /* Extra clearance for fixed bottom dock */
        padding-left: 0.85rem !important;
        padding-right: 0.85rem !important;
    }

    /* Sticky Top Telemetry Bar */
    .hud-bar {
        position: sticky;
        top: 0;
        z-index: 998;
        background: rgba(24, 37, 17, 0.94);
        backdrop-filter: blur(10px);
        border: 1px solid #2d3e24;
        border-radius: 15px;
        padding: 10px 16px;
        margin-bottom: 18px;
        display: flex;
        justify-content: space-between;
        align-items: center;
        font-size: 0.9rem;
        font-weight: 600;
        box-shadow: 0 4px 16px rgba(0,0,0,0.5);
    }
    .hud-pill {
        background: #2b3137;
        color: #3eb8bf;
        padding: 4px 10px;
        border-radius: 10px;
        font-size: 0.8rem;
    }

    /* Outer Question Unit Container (Visual Separation Between Cards) */
    div[data-testid="stVerticalBlockBorderWrapper"] {
        background-color: #171b1f !important;
        border: 1px solid #2c333b !important;
        border-radius: 18px !important;
        padding: 14px 14px 16px 14px !important;
        margin-bottom: 34px !important;
        box-shadow: 0 8px 24px rgba(0, 0, 0, 0.45) !important;
    }

    /* Question Header & Pool Pill Badge (Number-Free) */
    .q-header {
        background: linear-gradient(145deg, #2b3137 0%, #20252a 100%);
        border: 1px solid #3a434d;
        border-radius: 14px;
        padding: 14px 16px;
        margin-bottom: 10px;
    }
    .q-meta {
        display: flex;
        justify-content: space-between;
        align-items: center;
        margin-bottom: 10px;
        gap: 8px;
        flex-wrap: wrap;
    }
    .q-pool-badge {
        background-color: #3eb8bf;
        color: #111518;
        font-weight: 800;
        font-size: 0.78rem;
        padding: 3px 10px;
        border-radius: 8px;
        letter-spacing: 0.04em;
        text-transform: uppercase;
        white-space: nowrap;
    }
    .q-topic-label {
        font-size: 0.78rem;
        color: #9fb0bf;
        text-transform: uppercase;
        letter-spacing: 0.04em;
        font-weight: 700;
        flex-grow: 1;
    }
    .q-recall-tag {
        font-size: 0.75rem;
        color: #f39c12;
        font-weight: 700;
        letter-spacing: 0.03em;
        white-space: nowrap;
    }
    .q-timer-badge {
        background-color: rgba(62, 184, 191, 0.14);
        border: 1px solid rgba(62, 184, 191, 0.45);
        color: #3eb8bf;
        font-family: monospace;
        font-size: 0.8rem;
        font-weight: 700;
        padding: 2px 8px;
        border-radius: 8px;
        white-space: nowrap;
    }
    .q-text {
        font-size: 1.02rem;
        line-height: 1.55;
        color: #f4f6f8;
        font-weight: 500;
    }

    /* Thumb-Zone Full-Width Option Buttons */
    div.stButton > button {
        width: 100%;
        min-height: 48px;
        border-radius: 12px !important;
        border: 1px solid #353e47 !important;
        background-color: #21262b !important;
        color: #eef1f4 !important;
        text-align: left !important;
        justify-content: flex-start !important;
        padding: 10px 14px !important;
        font-size: 0.95rem !important;
        line-height: 1.4 !important;
        white-space: normal !important;
        word-wrap: break-word !important;
        transition: all 0.15s ease;
        margin-bottom: 2px;
    }
    div.stButton > button:hover:not(:disabled) {
        border-color: #3eb8bf !important;
        background-color: #29323a !important;
    }
    div.stButton > button:disabled {
        opacity: 0.85;
        cursor: default;
    }

    /* Rationale / Explanation Box */
    .rationale-box {
        border-radius: 12px;
        padding: 12px 14px;
        margin-top: 8px;
        font-size: 0.9rem;
        line-height: 1.5;
    }
    .rat-correct {
        background-color: rgba(34, 139, 87, 0.18);
        border-left: 4px solid #2ecc71;
        color: #d8f8e5;
    }
    .rat-wrong {
        background-color: rgba(214, 69, 65, 0.18);
        border-left: 4px solid #ff5c5c;
        color: #ffdada;
    }

    /* Psychological Buffer Card at Bottom of Feed */
    .scroll-loader-box {
        background-color: #171b1f;
        border: 1px solid #2c333b;
        border-radius: 15px;
        padding: 16px 18px;
        text-align: center;
        color: #9fb0bf;
        font-size: 0.88rem;
        margin-top: 8px;
    }
    .scroll-progress-track {
        width: 100%;
        height: 5px;
        background-color: #252b31;
        border-radius: 999px;
        overflow: hidden;
        margin-top: 10px;
    }
    .scroll-progress-fill {
        width: 0%;
        height: 100%;
        background: linear-gradient(90deg, #272f78, #3eb8bf);
        border-radius: 999px;
        transition: width 0.1s linear;
    }

    /* Floating Bottom Control Dock (Follows Scroll on Mobile & Desktop) */
    div[data-testid="stVerticalBlock"]:has(> div.element-container #cpns-bottom-dock-marker),
    div.st-key-bottom_control_dock {
        position: fixed !important;
        bottom: 10px !important;
        left: 50% !important;
        transform: translateX(-50%) !important;
        width: calc(100% - 16px) !important;
        max-width: 664px !important;
        z-index: 1000 !important;
        background: rgba(19, 23, 27, 0.95) !important;
        backdrop-filter: blur(12px) !important;
        border: 1px solid #334155 !important;
        border-radius: 16px !important;
        padding: 8px 10px !important;
        box-shadow: 0 -4px 24px rgba(0, 0, 0, 0.65) !important;
    }

    /* Compact styling inside bottom dock */
    div.st-key-bottom_control_dock div[data-baseweb="select"] > div {
        background-color: #1e242b !important;
        border-color: #3a4552 !important;
        border-radius: 10px !important;
        min-height: 40px !important;
        font-size: 0.82rem !important;
    }
    div.st-key-bottom_control_dock div.stButton > button {
        min-height: 40px !important;
        padding: 6px 10px !important;
        font-size: 0.82rem !important;
        font-weight: 700 !important;
        text-align: center !important;
        justify-content: center !important;
        border-radius: 10px !important;
        margin-bottom: 0 !important;
    }
    </style>
    """,
    unsafe_allow_html=True,
)


# ==============================================================================
# 2. DATA LAYER (LOADS CPNS_Master_Question_Bank.xlsx FROM SCRIPT DIRECTORY)
# ==============================================================================
def resolve_excel_path() -> str | None:
    candidates = [
        EXCEL_FILE_PATH,
        os.path.join(os.getcwd(), EXCEL_FILENAME),
        EXCEL_FILENAME,
    ]
    for p in candidates:
        if os.path.exists(p):
            return p
    return None


def extract_canonical_pillar(search_blob: str) -> str:
    for t in AVAILABLE_TOPICS:
        if t in search_blob:
            return t
    return "TWK"


@st.cache_data(show_spinner="Memuat database soal CPNScroll...")
def load_question_bank(file_path: str) -> list[dict]:
    """
    Loads questions from CPNS_Master_Question_Bank.xlsx.
    Expected columns: Question, Topic, Subtopic, A, B, C, D, E, Correct, Answer, Used
    """
    xls = pd.ExcelFile(file_path)
    df = pd.read_excel(file_path, sheet_name=xls.sheet_names[0])

    df["Correct"] = df["Correct"].astype(str).str.strip().str.upper()
    df = df[df["Correct"].isin(["A", "B", "C", "D", "E"])].copy()

    for col in ["Question", "Topic", "Subtopic", "A", "B", "C", "D", "E", "Answer"]:
        df[col] = df[col].fillna("-").astype(str).str.strip()

    records = []
    for idx, row in df.iterrows():
        topic_clean = row["Topic"].upper()
        subtopic_clean = row["Subtopic"]
        searchable_tag = f"{topic_clean} {subtopic_clean}".upper()

        records.append(
            {
                "id": f"Q_{idx}",
                "pool": topic_clean,
                "pillar": extract_canonical_pillar(searchable_tag),
                "subtopic": subtopic_clean,
                "search_blob": searchable_tag,
                "question": row["Question"],
                "options": {
                    "A": row["A"],
                    "B": row["B"],
                    "C": row["C"],
                    "D": row["D"],
                    "E": row["E"],
                },
                "answer": row["Correct"],
                "explanation": row["Answer"],
            }
        )
    return records


# ==============================================================================
# 3. SINGLE-PAGE EXECUTIVE PDF GENERATOR (RADAR + BAR PLOTS)
# ==============================================================================
def _build_skill_radar_drawing(pillar_stats: dict) -> Drawing:
    """3-axis radar plot for TWK, TIU, TKP plotting 'Right' (Benar) counts only."""
    w, h = 248, 134
    d = Drawing(w, h)
    cx, cy = 124, 62
    max_r = 41

    pillars = ["TWK", "TIU", "TKP"]
    vals = [pillar_stats[p]["right"] for p in pillars]
    max_val = max(max(vals), 5)

    # Top (90°), Bottom-Right (-30°), Bottom-Left (210°)
    angles_deg = [90, -30, 210]

    # Concentric grid rings
    for frac in [0.33, 0.66, 1.0]:
        pts = []
        for ang in angles_deg:
            rad = math.radians(ang)
            pts.extend([cx + max_r * frac * math.cos(rad), cy + max_r * frac * math.sin(rad)])
        d.add(
            Polygon(
                pts,
                fillColor=None,
                strokeColor=colors.HexColor("#CBD5E1"),
                strokeWidth=0.6 if frac < 1.0 else 1.0,
            )
        )

    # Spokes & vertex labels
    for idx, (ang, p_lbl) in enumerate(zip(angles_deg, pillars)):
        rad = math.radians(ang)
        ex = cx + max_r * math.cos(rad)
        ey = cy + max_r * math.sin(rad)
        d.add(Line(cx, cy, ex, ey, strokeColor=colors.HexColor("#94A3B8"), strokeWidth=0.7))

        r_cnt = pillar_stats[p_lbl]["right"]
        w_cnt = pillar_stats[p_lbl]["wrong"]
        tag = f"{p_lbl}: {r_cnt}B / {w_cnt}S"
        if ang == 90:
            lx, ly = cx - 32, ey + 6
        elif ang == -30:
            lx, ly = ex + 5, ey - 3
        else:
            lx, ly = ex - 64, ey - 3
        d.add(
            String(
                lx,
                ly,
                tag,
                fontName="Helvetica-Bold",
                fontSize=7.8,
                fillColor=colors.HexColor("#1E293B"),
            )
        )

    # Data polygon (Rights only)
    data_pts = []
    for ang, val in zip(angles_deg, vals):
        rad = math.radians(ang)
        r = (val / max_val) * max_r if max_val > 0 else 0
        data_pts.extend([cx + r * math.cos(rad), cy + r * math.sin(rad)])

    d.add(
        Polygon(
            data_pts,
            fillColor=colors.Color(0.243, 0.722, 0.749, alpha=0.38),
            strokeColor=colors.HexColor("#272f78"),
            strokeWidth=1.5,
        )
    )
    for i in range(0, len(data_pts), 2):
        d.add(
            Circle(
                data_pts[i],
                data_pts[i + 1],
                2.5,
                fillColor=colors.HexColor("#3eb8bf"),
                strokeColor=colors.HexColor("#272f78"),
                strokeWidth=0.9,
            )
        )
    return d


def _build_pillar_bar_drawing(
    pillar_stats: dict,
    metric_key: str,
    unit_suffix: str,
    bar_hex: str,
    is_float: bool = True,
) -> Drawing:
    """Horizontal bar plot for TWK, TIU, TKP."""
    w, h = 248, 112
    d = Drawing(w, h)
    pillars = ["TWK", "TIU", "TKP"]
    vals = [pillar_stats[p][metric_key] for p in pillars]
    max_v = max(vals) if max(vals) > 0 else 1.0

    bar_x = 36
    max_bar_w = 148
    for idx, (p, val) in enumerate(zip(pillars, vals)):
        y = 78 - idx * 30
        d.add(String(0, y + 4, p, fontName="Helvetica-Bold", fontSize=8.5, fillColor=colors.HexColor("#1E293B")))
        d.add(Rect(bar_x, y, max_bar_w, 15, fillColor=colors.HexColor("#E5E7EB"), strokeWidth=0))
        bw = (val / max_v) * max_bar_w if val > 0 else 0
        if bw > 0:
            d.add(Rect(bar_x, y, bw, 15, fillColor=colors.HexColor(bar_hex), strokeWidth=0))
        val_txt = f"{val:.1f}{unit_suffix}" if is_float else f"{int(val)}{unit_suffix}"
        d.add(
            String(
                bar_x + max_bar_w + 6,
                y + 4,
                val_txt,
                fontName="Helvetica-Bold",
                fontSize=8.2,
                fillColor=colors.HexColor("#111827"),
            )
        )
    return d


def _build_right_wrong_bar_drawing(total_right: int, total_wrong: int) -> Drawing:
    """Horizontal bar plot comparing Total Benar vs Total Salah."""
    w, h = 248, 112
    d = Drawing(w, h)
    items = [
        ("Benar", total_right, "#22c55e"),
        ("Salah", total_wrong, "#ef4444"),
    ]
    total = total_right + total_wrong
    max_v = max(total_right, total_wrong, 1)

    bar_x = 42
    max_bar_w = 136
    for idx, (lbl, val, col_hex) in enumerate(items):
        y = 66 - idx * 36
        d.add(String(0, y + 5, lbl, fontName="Helvetica-Bold", fontSize=8.5, fillColor=colors.HexColor("#1E293B")))
        d.add(Rect(bar_x, y, max_bar_w, 18, fillColor=colors.HexColor("#E5E7EB"), strokeWidth=0))
        bw = (val / max_v) * max_bar_w if val > 0 else 0
        if bw > 0:
            d.add(Rect(bar_x, y, bw, 18, fillColor=colors.HexColor(col_hex), strokeWidth=0))
        pct = (val / total * 100) if total > 0 else 0.0
        d.add(
            String(
                bar_x + max_bar_w + 6,
                y + 5,
                f"{val} ({pct:.0f}%)",
                fontName="Helvetica-Bold",
                fontSize=8.2,
                fillColor=colors.HexColor("#111827"),
            )
        )
    return d


def generate_session_pdf(
    logs: list[dict],
    feed_cards: list[dict],
    answered_map: dict,
    session_start: datetime,
    session_end: datetime,
    active_topics: list[str],
) -> bytes:
    buf = io.BytesIO()
    doc = SimpleDocTemplate(
        buf,
        pagesize=A4,
        leftMargin=32,
        rightMargin=32,
        topMargin=24,
        bottomMargin=20,
    )
    styles = getSampleStyleSheet()
    title_style = ParagraphStyle(
        "TitleStyle",
        parent=styles["Heading1"],
        fontName="Helvetica-Bold",
        fontSize=15.5,
        textColor=colors.HexColor("#131313"),
        spaceAfter=1,
    )
    sub_style = ParagraphStyle(
        "SubStyle",
        parent=styles["Normal"],
        fontName="Helvetica",
        fontSize=8.6,
        textColor=colors.HexColor("#4B5563"),
        spaceAfter=6,
    )
    sec_style = ParagraphStyle(
        "SecStyle",
        parent=styles["Heading2"],
        fontName="Helvetica-Bold",
        fontSize=10,
        textColor=colors.HexColor("#182511"),
        spaceBefore=5,
        spaceAfter=3,
    )
    card_title_style = ParagraphStyle(
        "CardTitle",
        parent=styles["Normal"],
        fontName="Helvetica-Bold",
        fontSize=9,
        textColor=colors.HexColor("#1E293B"),
    )

    story = []
    date_str = session_end.strftime("%d %B %Y")
    start_str = session_start.strftime("%H:%M:%S")
    end_str = session_end.strftime("%H:%M:%S")

    story.append(Paragraph("CPNScroll by Keno — Laporan Ringkasan Sesi", title_style))
    story.append(
        Paragraph(
            f"Tanggal: <b>{date_str}</b> &nbsp;|&nbsp; Timestamp: <b>{start_str} – {end_str}</b> &nbsp;|&nbsp; Filter Aktif: <b>{', '.join(active_topics)}</b>",
            sub_style,
        )
    )

    df_logs = pd.DataFrame(logs)
    total_q = len(df_logs)
    total_right = int(df_logs["is_correct"].sum()) if total_q > 0 else 0
    total_wrong = total_q - total_right
    acc_pct = (total_right / total_q * 100) if total_q > 0 else 0.0
    total_solve_sec = float(df_logs["elapsed"].sum()) if total_q > 0 else 0.0
    avg_sec = (total_solve_sec / total_q) if total_q > 0 else 0.0
    med_sec = float(df_logs["elapsed"].median()) if total_q > 0 else 0.0
    min_sec = float(df_logs["elapsed"].min()) if total_q > 0 else 0.0
    max_sec = float(df_logs["elapsed"].max()) if total_q > 0 else 0.0

    # Compute per-pillar stats (Right, Wrong, Unanswered, Avg Time)
    unanswered_counts = {"TWK": 0, "TIU": 0, "TKP": 0}
    for c in feed_cards:
        if c["uid"] not in answered_map:
            p_tag = c["data"].get("pillar", "TWK")
            if p_tag in unanswered_counts:
                unanswered_counts[p_tag] += 1

    total_unanswered = sum(unanswered_counts.values())

    pillar_stats = {}
    for pillar in ["TWK", "TIU", "TKP"]:
        sub = df_logs[df_logs["pillar"] == pillar] if total_q > 0 else pd.DataFrame()
        cnt = len(sub)
        r_cnt = int(sub["is_correct"].sum()) if cnt > 0 else 0
        w_cnt = cnt - r_cnt
        avg_t = float(sub["elapsed"].mean()) if cnt > 0 else 0.0
        pillar_stats[pillar] = {
            "answered": cnt,
            "right": r_cnt,
            "wrong": w_cnt,
            "unanswered": unanswered_counts[pillar],
            "avg_time": avg_t,
        }

    def fmt_dur(sec: float) -> str:
        m, s = divmod(int(round(sec)), 60)
        h, m = divmod(m, 60)
        if h > 0:
            return f"{h}j {m}m {s}d"
        return f"{m}m {s}d"

    # 1. TOP KPI METRIC STRIP (Total Time, Avg Time/Q, Right/Wrong, Unanswered, Accuracy)
    kpi_data = [
        ["TOTAL WAKTU", "RATA-RATA / SOAL", "BENAR / SALAH", "TIDAK DIJAWAB", "AKURASI"],
        [
            fmt_dur(total_solve_sec),
            f"{avg_sec:.1f} dtk",
            f"{total_right}B / {total_wrong}S",
            f"{total_unanswered} soal",
            f"{acc_pct:.1f}%",
        ],
    ]
    kpi_table = Table(kpi_data, colWidths=[104, 112, 112, 102, 101])
    kpi_table.setStyle(
        TableStyle(
            [
                ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#182511")),
                ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
                ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
                ("FONTSIZE", (0, 0), (-1, 0), 7.8),
                ("ALIGN", (0, 0), (-1, -1), "CENTER"),
                ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                ("BACKGROUND", (0, 1), (-1, 1), colors.HexColor("#F3F4F6")),
                ("TEXTCOLOR", (0, 1), (-1, 1), colors.HexColor("#111827")),
                ("FONTNAME", (0, 1), (-1, 1), "Helvetica-Bold"),
                ("FONTSIZE", (0, 1), (-1, 1), 12),
                ("TOPPADDING", (0, 0), (-1, -1), 5),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 5),
                ("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor("#D1D5DB")),
            ]
        )
    )
    story.append(kpi_table)
    story.append(Spacer(1, 6))

    # 2. ROW 1 VISUALS: SKILL RADAR (BENAR ONLY) + AVG TIME BAR PLOT
    row1_grid = Table(
        [
            [
                Paragraph("1. Skill Radar: Benar per Pilar (TWK, TIU, TKP)", card_title_style),
                Paragraph("2. Rata-Rata Waktu per Pilar (Detik / Soal)", card_title_style),
            ],
            [
                _build_skill_radar_drawing(pillar_stats),
                _build_pillar_bar_drawing(pillar_stats, "avg_time", " dtk", "#3eb8bf", is_float=True),
            ],
        ],
        colWidths=[265, 266],
    )
    row1_grid.setStyle(
        TableStyle(
            [
                ("BOX", (0, 0), (0, -1), 0.5, colors.HexColor("#CBD5E1")),
                ("BOX", (1, 0), (1, -1), 0.5, colors.HexColor("#CBD5E1")),
                ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#F8FAFC")),
                ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                ("TOPPADDING", (0, 0), (-1, -1), 4),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
                ("LEFTPADDING", (0, 0), (-1, -1), 8),
                ("RIGHTPADDING", (0, 0), (-1, -1), 6),
            ]
        )
    )
    story.append(row1_grid)
    story.append(Spacer(1, 5))

    # 3. ROW 2 VISUALS: TOTAL BENAR VS SALAH BAR PLOT + TIDAK DIJAWAB BAR PLOT
    row2_grid = Table(
        [
            [
                Paragraph("3. Perbandingan Total Benar vs. Total Salah", card_title_style),
                Paragraph("4. Soal Tidak Dijawab per Pilar (Skipped)", card_title_style),
            ],
            [
                _build_right_wrong_bar_drawing(total_right, total_wrong),
                _build_pillar_bar_drawing(pillar_stats, "unanswered", " soal", "#f59e0b", is_float=False),
            ],
        ],
        colWidths=[265, 266],
    )
    row2_grid.setStyle(
        TableStyle(
            [
                ("BOX", (0, 0), (0, -1), 0.5, colors.HexColor("#CBD5E1")),
                ("BOX", (1, 0), (1, -1), 0.5, colors.HexColor("#CBD5E1")),
                ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#F8FAFC")),
                ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                ("TOPPADDING", (0, 0), (-1, -1), 4),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
                ("LEFTPADDING", (0, 0), (-1, -1), 8),
                ("RIGHTPADDING", (0, 0), (-1, -1), 6),
            ]
        )
    )
    story.append(row2_grid)
    story.append(Spacer(1, 4))

    # 4. SOLVE-TIME DISTRIBUTION BY CATEGORY
    story.append(Paragraph("5. Distribusi Waktu Pengerjaan per Soal (Target SKD: <= 54.5 dtk/soal)", sec_style))
    bins = [
        ("< 20 dtk (Kilat)", lambda x: x < 20),
        ("20 - 40 dtk (Cepat)", lambda x: 20 <= x < 40),
        ("40 - 55 dtk (Ideal SKD)", lambda x: 40 <= x <= 55),
        ("55 - 90 dtk (Agak Lama)", lambda x: 55 < x <= 90),
        ("> 90 dtk (Overtime)", lambda x: x > 90),
    ]
    counts = [int(df_logs["elapsed"].apply(fn).sum()) if total_q > 0 else 0 for _, fn in bins]
    max_c = max(counts) if max(counts) > 0 else 1

    d_dist = Drawing(528, 98)
    bar_x = 142
    max_bar_w = 305
    for idx, ((label, _), cnt) in enumerate(zip(bins, counts)):
        y = 78 - idx * 18
        d_dist.add(String(0, y + 2, label, fontName="Helvetica", fontSize=8.1, fillColor=colors.HexColor("#1F2937")))
        d_dist.add(Rect(bar_x, y, max_bar_w, 11, fillColor=colors.HexColor("#E5E7EB"), strokeWidth=0))
        bw = (cnt / max_c) * max_bar_w if cnt > 0 else 0
        bar_col = "#3eb8bf" if idx <= 2 else ("#f59e0b" if idx == 3 else "#ef4444")
        if bw > 0:
            d_dist.add(Rect(bar_x, y, bw, 11, fillColor=colors.HexColor(bar_col), strokeWidth=0))
        pct_b = (cnt / total_q * 100) if total_q > 0 else 0
        d_dist.add(
            String(
                bar_x + max_bar_w + 8,
                y + 2,
                f"{cnt} soal ({pct_b:.0f}%)",
                fontName="Helvetica-Bold",
                fontSize=8.1,
                fillColor=colors.HexColor("#111827"),
            )
        )
    story.append(d_dist)

    story.append(
        Paragraph(
            f"Statistik Tempo: Median = <b>{med_sec:.1f} dtk</b> &nbsp;|&nbsp; Tercepat = <b>{min_sec:.1f} dtk</b> &nbsp;|&nbsp; Terlama = <b>{max_sec:.1f} dtk</b>",
            sub_style,
        )
    )

    # 5. WEAKEST SUBTOPICS EVALUATION TABLE
    story.append(Paragraph("6. Prioritas Evaluasi Subtopik (Akurasi Terendah / Tempo Terlama)", sec_style))
    if total_q > 0:
        sub_grp = (
            df_logs.groupby(["pillar", "subtopic"], as_index=False)
            .agg(
                dijawab=("is_correct", "count"),
                benar=("is_correct", "sum"),
                avg_t=("elapsed", "mean"),
            )
        )
        sub_grp["akurasi"] = (sub_grp["benar"] / sub_grp["dijawab"]) * 100
        sub_grp = sub_grp.sort_values(by=["akurasi", "avg_t"], ascending=[True, False]).head(4)
        sub_rows = [["Pilar", "Subtopik", "Dijawab", "Benar", "Akurasi", "Rata-rata Waktu"]]
        for _, r in sub_grp.iterrows():
            sub_rows.append(
                [
                    r["pillar"],
                    str(r["subtopic"])[:36],
                    str(int(r["dijawab"])),
                    str(int(r["benar"])),
                    f"{r['akurasi']:.1f}%",
                    f"{r['avg_t']:.1f} dtk",
                ]
            )
    else:
        sub_rows = [
            ["Pilar", "Subtopik", "Dijawab", "Benar", "Akurasi", "Rata-rata Waktu"],
            ["-", "Belum ada soal yang dijawab pada sesi ini", "0", "0", "-", "-"],
        ]

    sub_table = Table(sub_rows, colWidths=[52, 219, 60, 55, 65, 80])
    sub_table.setStyle(
        TableStyle(
            [
                ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1E293B")),
                ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
                ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
                ("FONTSIZE", (0, 0), (-1, -1), 8.1),
                ("ALIGN", (0, 0), (-1, -1), "CENTER"),
                ("ALIGN", (1, 1), (1, -1), "LEFT"),
                ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#F8FAFC")]),
                ("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor("#CBD5E1")),
                ("TOPPADDING", (0, 0), (-1, -1), 4),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
            ]
        )
    )
    story.append(sub_table)

    doc.build(story)
    return buf.getvalue()


# ==============================================================================
# 4. SESSION STATE ENGINE & INFINITE FEED QUEUE
# ==============================================================================
def init_state():
    resolved_path = resolve_excel_path()
    if not resolved_path:
        st.error(f"File database tidak ditemukan. Pastikan `{EXCEL_FILENAME}` berada di folder: `{BASE_DIR}`")
        st.stop()

    if "bank" not in st.session_state or not st.session_state.bank:
        st.session_state.bank = load_question_bank(resolved_path)

    if "selected_topics" not in st.session_state:
        st.session_state.selected_topics = AVAILABLE_TOPICS.copy()
    if "last_valid_topics" not in st.session_state:
        st.session_state.last_valid_topics = AVAILABLE_TOPICS.copy()
    if "timer_enabled" not in st.session_state:
        st.session_state.timer_enabled = True
    if "feed" not in st.session_state:
        st.session_state.feed = []
    if "answered" not in st.session_state:
        st.session_state.answered = {}
    if "missed_queue" not in st.session_state:
        st.session_state.missed_queue = []
    if "session_logs" not in st.session_state:
        st.session_state.session_logs = []
    if "session_start_dt" not in st.session_state:
        st.session_state.session_start_dt = datetime.now()
    if "session_end_dt" not in st.session_state:
        st.session_state.session_end_dt = None
    if "session_ended" not in st.session_state:
        st.session_state.session_ended = False
    if "streak" not in st.session_state:
        st.session_state.streak = 0
    if "total_answered" not in st.session_state:
        st.session_state.total_answered = 0
    if "total_hits" not in st.session_state:
        st.session_state.total_hits = 0
    if "uid_counter" not in st.session_state:
        st.session_state.uid_counter = 0


def matches_selected_topics(q_item: dict, topics: list[str]) -> bool:
    """Substring match (case-insensitive) against Topic + Subtopic (e.g., 'Pancasila (TWK)')."""
    blob = q_item["search_blob"]
    return any(t.upper() in blob for t in topics)


def get_filtered_pool() -> list[dict]:
    active = st.session_state.selected_topics or AVAILABLE_TOPICS
    filtered = [q for q in st.session_state.bank if matches_selected_topics(q, active)]
    return filtered if filtered else st.session_state.bank


def append_feed_batch(count: int = QUESTIONS_PER_BATCH):
    candidates = get_filtered_pool()
    if not candidates:
        return
    active = st.session_state.selected_topics or AVAILABLE_TOPICS

    for _ in range(count):
        valid_missed = [m for m in st.session_state.missed_queue if matches_selected_topics(m, active)]
        if valid_missed and random.random() < MISSED_RECALL_PROBABILITY:
            q_item = valid_missed[0]
            st.session_state.missed_queue.remove(q_item)
            is_retry = True
        else:
            q_item = random.choice(candidates)
            is_retry = False

        st.session_state.uid_counter += 1
        st.session_state.feed.append(
            {
                "uid": f"card_{st.session_state.uid_counter}",
                "is_retry": is_retry,
                "started_at": time.time(),
                "data": q_item,
            }
        )


def handle_topic_change():
    """Enforces minimum 1 topic selected so the app never errors on an empty filter."""
    current = st.session_state.get("topic_multiselect_widget", [])
    if not current:
        st.session_state.topic_multiselect_widget = st.session_state.last_valid_topics.copy()
        st.session_state.selected_topics = st.session_state.last_valid_topics.copy()
        st.toast("⚠️ Minimal 1 topik (TWK / TIU / TKP) harus aktif!", icon="⚠️")
    else:
        st.session_state.selected_topics = list(current)
        st.session_state.last_valid_topics = list(current)


def reset_full_session():
    st.session_state.answered = {}
    st.session_state.missed_queue = []
    st.session_state.session_logs = []
    st.session_state.session_start_dt = datetime.now()
    st.session_state.session_end_dt = None
    st.session_state.session_ended = False
    st.session_state.streak = 0
    st.session_state.total_answered = 0
    st.session_state.total_hits = 0
    st.session_state.uid_counter = 0
    st.session_state.feed = []
    append_feed_batch(QUESTIONS_PER_BATCH)


init_state()
if not st.session_state.feed and st.session_state.bank:
    append_feed_batch(QUESTIONS_PER_BATCH)


# ==============================================================================
# 5. STICKY TOP TELEMETRY HUD
# ==============================================================================
acc = (
    round((st.session_state.total_hits / st.session_state.total_answered) * 100)
    if st.session_state.total_answered > 0
    else 0
)
active_label = "+".join(st.session_state.selected_topics)

st.markdown(
    f'<div class="hud-bar">'
    f'<span>🎯 <b>CPNScroll</b> <span style="font-weight:400; color:#9fb0bf; font-size:0.8rem;">by Keno</span></span>'
    f'<span class="hud-pill">{active_label}</span>'
    f'<span>🔥 {st.session_state.streak} &nbsp;|&nbsp; ✅ {acc}% ({st.session_state.total_hits}/{st.session_state.total_answered})</span>'
    f'</div>',
    unsafe_allow_html=True,
)


# ==============================================================================
# 6. END-OF-SESSION SUMMARY & SINGLE-PAGE PDF EXPORT SCREEN
# ==============================================================================
if st.session_state.session_ended:
    end_dt = st.session_state.session_end_dt or datetime.now()
    logs = st.session_state.session_logs
    total_q = len(logs)
    total_right = sum(1 for x in logs if x["is_correct"])
    total_wrong = total_q - total_right
    total_unanswered = sum(1 for c in st.session_state.feed if c["uid"] not in st.session_state.answered)
    avg_t = (sum(x["elapsed"] for x in logs) / total_q) if total_q > 0 else 0.0

    with st.container(border=True):
        st.markdown("### 📊 Sesi Selesai — Ringkasan Performa")
        st.caption(
            f"Tanggal: {end_dt.strftime('%d %B %Y')} | Waktu: {st.session_state.session_start_dt.strftime('%H:%M:%S')} – {end_dt.strftime('%H:%M:%S')}"
        )

        m1, m2, m3, m4 = st.columns(4)
        m1.metric("Benar / Salah", f"{total_right} / {total_wrong}")
        m2.metric("Tidak Dijawab", f"{total_unanswered} soal")
        m3.metric("Akurasi", f"{acc}%")
        m4.metric("Rata-rata / Soal", f"{avg_t:.1f} dtk")

        pdf_bytes = generate_session_pdf(
            logs=logs,
            feed_cards=st.session_state.feed,
            answered_map=st.session_state.answered,
            session_start=st.session_state.session_start_dt,
            session_end=end_dt,
            active_topics=st.session_state.selected_topics,
        )
        file_stamp = end_dt.strftime("%Y%m%d_%H%M%S")

        col_dl, col_new = st.columns(2)
        with col_dl:
            st.download_button(
                label="⬇️ Download Laporan PDF (1 Halaman)",
                data=pdf_bytes,
                file_name=f"CPNScroll_Report_{file_stamp}.pdf",
                mime="application/pdf",
                use_container_width=True,
            )
        with col_new:
            if st.button("🔄 Mulai Sesi Scrolling Baru", use_container_width=True):
                reset_full_session()
                st.rerun()

    st.stop()


# ==============================================================================
# 7. FRAGMENT-ISOLATED DOOMSCROLL CARD RENDERER
# ==============================================================================
@st.fragment
def render_question_card(card: dict):
    uid = card["uid"]
    q = card["data"]
    answered_record = st.session_state.answered.get(uid)
    is_locked = answered_record is not None

    # Initialize/preserve per-question start timestamp (starts from 0 on each new card)
    if f"start_{uid}" not in st.session_state:
        st.session_state[f"start_{uid}"] = card.get("started_at", time.time())

    recall_html = '<span class="q-recall-tag">🔁 RECALL</span>' if card["is_retry"] else ""

    # Per-question timer badge (live ticking when active & Timer ON; static elapsed when locked)
    timer_html = ""
    if is_locked:
        timer_html = f'<span class="q-timer-badge">⏱️ {answered_record["elapsed"]:.1f}d</span>'
    elif st.session_state.timer_enabled:
        timer_html = f'<span id="timer_{uid}" class="q-timer-badge">⏱️ 00:00</span>'

    with st.container(border=True):
        header_html = (
            f'<div class="q-header">'
            f'<div class="q-meta">'
            f'<span class="q-pool-badge">{q["pool"]}</span>'
            f'<span class="q-topic-label">{q["subtopic"]}</span>'
            f'{recall_html}'
            f'{timer_html}'
            f'</div>'
            f'<div class="q-text">{q["question"]}</div>'
            f'</div>'
        )
        st.markdown(header_html, unsafe_allow_html=True)

        # Client-side stopwatch for active unanswered card (zero backend reruns)
        if not is_locked and st.session_state.timer_enabled:
            start_epoch_ms = int(st.session_state[f"start_{uid}"] * 1000)
            components.html(
                f"""
                <script>
                (function() {{
                    const parentDoc = window.parent.document;
                    const el = parentDoc.getElementById('timer_{uid}');
                    if (!el) return;
                    const startMs = {start_epoch_ms};
                    function updateClock() {{
                        const target = parentDoc.getElementById('timer_{uid}');
                        if (!target) return;
                        const diffSec = Math.max(0, Math.floor((Date.now() - startMs) / 1000));
                        const mins = String(Math.floor(diffSec / 60)).padStart(2, '0');
                        const secs = String(diffSec % 60).padStart(2, '0');
                        target.textContent = '⏱️ ' + mins + ':' + secs;
                    }}
                    updateClock();
                    const iv = setInterval(() => {{
                        if (!parentDoc.getElementById('timer_{uid}')) {{
                            clearInterval(iv);
                            return;
                        }}
                        updateClock();
                    }}, 500);
                }})();
                </script>
                """,
                height=0,
            )

        for opt_key, opt_text in q["options"].items():
            prefix = f"{opt_key}. "
            if is_locked:
                chosen_key = answered_record["choice"]
                if opt_key == q["answer"]:
                    prefix = f"✅ {opt_key}. "
                elif opt_key == chosen_key:
                    prefix = f"❌ {opt_key}. "

            if st.button(
                f"{prefix}{opt_text}",
                key=f"{uid}_{opt_key}",
                disabled=is_locked,
                use_container_width=True,
            ):
                elapsed_sec = round(max(0.1, time.time() - st.session_state[f"start_{uid}"]), 2)
                correct = opt_key == q["answer"]

                st.session_state.total_answered += 1
                st.session_state.answered[uid] = {
                    "choice": opt_key,
                    "is_correct": correct,
                    "elapsed": elapsed_sec,
                }

                pillar_tag = q.get("pillar", extract_canonical_pillar(q["search_blob"]))

                st.session_state.session_logs.append(
                    {
                        "uid": uid,
                        "pillar": pillar_tag,
                        "subtopic": q["subtopic"],
                        "is_correct": correct,
                        "elapsed": elapsed_sec,
                    }
                )

                if correct:
                    st.session_state.streak += 1
                    st.session_state.total_hits += 1
                else:
                    st.session_state.streak = 0
                    st.session_state.missed_queue.append(q)

                st.rerun(scope="fragment")

        if is_locked:
            if answered_record["is_correct"]:
                css_cls = "rat-correct"
                verdict = f"<b>Tepat! (Jawaban: {q['answer']})</b> • Waktu: {answered_record['elapsed']:.1f} detik"
            else:
                css_cls = "rat-wrong"
                verdict = f"<b>Kurang Tepat — Jawaban Benar: {q['answer']}</b> • Waktu: {answered_record['elapsed']:.1f} detik (Dijadwalkan ulang)"

            st.markdown(
                f'<div class="rationale-box {css_cls}">{verdict}<br/>{q["explanation"]}</div>',
                unsafe_allow_html=True,
            )


# ==============================================================================
# 8. HANDS-FREE INFINITE FEED WITH CONFIGURABLE DELAY BUFFER
# ==============================================================================
for card_item in st.session_state.feed:
    render_question_card(card_item)

st.markdown(
    '<div id="cpns-scroll-sentinel" class="scroll-loader-box">'
    '<div id="cpns-scroll-label">⚡ Scroll ke bawah untuk memuat soal berikutnya...</div>'
    '<div class="scroll-progress-track"><div id="cpns-scroll-fill" class="scroll-progress-fill"></div></div>'
    '</div>',
    unsafe_allow_html=True,
)

if st.button("AUTO_LOAD_SENTINEL", key="auto_load_btn", use_container_width=True):
    append_feed_batch(QUESTIONS_PER_BATCH)
    st.rerun()

scroll_delay_ms = int(SCROLL_DELAY_SECONDS * 1000)

components.html(
    f"""
    <script>
    (function() {{
        const parentDoc = window.parent.document;
        const feedLength = {len(st.session_state.feed)};
        const delayMs = {scroll_delay_ms};

        const buttons = parentDoc.querySelectorAll('button');
        let targetBtn = null;
        buttons.forEach(btn => {{
            if (btn.innerText.includes('AUTO_LOAD_SENTINEL')) {{
                targetBtn = btn;
                btn.style.opacity = '0';
                btn.style.height = '1px';
                btn.style.minHeight = '1px';
                btn.style.padding = '0';
                btn.style.margin = '0';
                btn.style.border = 'none';
                btn.style.pointerEvents = 'none';
            }}
        }});

        const sentinelBox = parentDoc.getElementById('cpns-scroll-sentinel');
        const labelEl = parentDoc.getElementById('cpns-scroll-label');
        const fillEl = parentDoc.getElementById('cpns-scroll-fill');

        if (!targetBtn || !sentinelBox) return;
        if (window.parent._lastTriggeredFeedLen === feedLength) return;

        let timerStarted = false;

        const observer = new IntersectionObserver((entries) => {{
            entries.forEach(entry => {{
                if (entry.isIntersecting && !timerStarted && window.parent._lastTriggeredFeedLen !== feedLength) {{
                    timerStarted = true;
                    window.parent._lastTriggeredFeedLen = feedLength;
                    observer.disconnect();

                    if (delayMs <= 0) {{
                        targetBtn.click();
                        return;
                    }}

                    const startTime = Date.now();
                    const tick = setInterval(() => {{
                        const elapsed = Date.now() - startTime;
                        const remaining = Math.max(0, (delayMs - elapsed) / 1000).toFixed(1);
                        const pct = Math.min(100, (elapsed / delayMs) * 100);

                        if (labelEl) {{
                            labelEl.innerHTML = `⏳ <b>Memproses soal berikutnya...</b> (${{remaining}}d)`;
                            labelEl.style.color = '#3eb8bf';
                        }}
                        if (fillEl) {{
                            fillEl.style.width = pct + '%';
                        }}

                        if (elapsed >= delayMs) {{
                            clearInterval(tick);
                            targetBtn.click();
                        }}
                    }}, 80);
                }}
            }});
        }}, {{
            root: null,
            rootMargin: '40px',
            threshold: 0.2
        }});

        observer.observe(sentinelBox);
    }})();
    </script>
    """,
    height=0,
)


# ==============================================================================
# 9. FLOATING BOTTOM CONTROL DOCK (3 MOBILE THUMB CONTROLS)
# ==============================================================================
with st.container(key="bottom_control_dock"):
    st.markdown('<div id="cpns-bottom-dock-marker"></div>', unsafe_allow_html=True)
    col_filter, col_timer, col_end = st.columns([1.8, 1.0, 1.15], gap="small")

    with col_filter:
        st.multiselect(
            "Filter Topik",
            options=AVAILABLE_TOPICS,
            default=st.session_state.selected_topics,
            key="topic_multiselect_widget",
            on_change=handle_topic_change,
            label_visibility="collapsed",
            placeholder="Pilih Topik (Min. 1)",
        )

    with col_timer:
        timer_label = "⏱️ Timer: ON" if st.session_state.timer_enabled else "⏱️ Timer: OFF"
        if st.button(timer_label, key="toggle_timer_btn", use_container_width=True):
            st.session_state.timer_enabled = not st.session_state.timer_enabled
            st.rerun()

    with col_end:
        if st.button("📄 End & PDF", key="end_session_btn", use_container_width=True):
            st.session_state.session_end_dt = datetime.now()
            st.session_state.session_ended = True
            st.rerun()
