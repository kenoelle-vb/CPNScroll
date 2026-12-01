# streamlit run "C:/Users/keno/OneDrive/Documents/Projects/Apple Developer Academy Training/CPNS Doomscroll/doomscroll2.py"

from datetime import datetime
import io
import math
import os
import random
import re
import time

import pandas as pd
from reportlab.graphics.shapes import Circle, Drawing, Line, Polygon, Rect, String
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle
import streamlit as st
import streamlit.components.v1 as components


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

AVAILABLE_TOPICS = ["TWK", "TIU", "TKP", "TIU Updated"]
MAX_OPERAND = (
    99999  # Hard cap for TIU Updated math: 4 zeros scale (tens of thousands)
)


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

    /* Tabel Pola Bilangan Matrix Styling */
    .pola-table-wrap {
        margin-top: 12px;
        display: flex;
        justify-content: center;
    }
    table.pola-grid {
        border-collapse: collapse;
        background-color: #171b1f;
        border-radius: 10px;
        overflow: hidden;
        box-shadow: 0 2px 10px rgba(0,0,0,0.35);
    }
    table.pola-grid td {
        border: 1px solid #3a434d;
        min-width: 56px;
        height: 44px;
        text-align: center;
        vertical-align: middle;
        font-size: 1.02rem;
        font-weight: 700;
        color: #f0f2f5;
        padding: 4px 12px;
    }
    table.pola-grid td.pola-target {
        background-color: rgba(62, 184, 191, 0.18);
        color: #3eb8bf;
        font-style: italic;
        font-size: 1.1rem;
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
        line-height: 1.55;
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
# 2. DATA LAYER (EXCEL BANK + DYNAMIC "TIU UPDATED" ALGORITHMIC GENERATOR)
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
  for t in ["TWK", "TIU", "TKP"]:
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

  for col in [
      "Question",
      "Topic",
      "Subtopic",
      "A",
      "B",
      "C",
      "D",
      "E",
      "Answer",
  ]:
    df[col] = df[col].fillna("-").astype(str).str.strip()

  records = []
  for idx, row in df.iterrows():
    topic_clean = row["Topic"].upper()
    subtopic_clean = row["Subtopic"]
    searchable_tag = f"{topic_clean} {subtopic_clean}".upper()

    records.append({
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
    })
  return records


# --- Dynamic TIU Updated Generators (Zero API / Zero Static Bank Needed) ---
def _fmt_id(n: int) -> str:
  return f"{int(n):,}".replace(",", ".")


def _get_factor_pairs(n: int):
  return [(d, n // d) for d in range(1, int(math.isqrt(n)) + 1) if n % d == 0]


def _count_trailing_zeros(n: int) -> int:
  z = 0
  while n > 0 and n % 10 == 0:
    z += 1
    n //= 10
  return z


def _valid_pair_gap(a: int, b: int, max_gap: int = 2) -> bool:
  if a > MAX_OPERAND or b > MAX_OPERAND:
    return False
  mag_diff = abs(len(str(a)) - len(str(b)))
  zero_diff = abs(_count_trailing_zeros(a) - _count_trailing_zeros(b))
  return mag_diff <= max_gap and zero_diff <= max_gap


def _build_target_number(op_mode: str = "mul") -> int:
  while True:
    scale_zeros = (
        random.choice([1, 2]) if op_mode == "div" else random.choice([2, 3, 4])
    )
    actual_zeros = (
        1 if scale_zeros == 1 else random.randint(1, scale_zeros - 1)
    )
    core_len = (scale_zeros + 1) - actual_zeros
    core = int("".join(str(random.randint(1, 9)) for _ in range(core_len)))
    pairs = _get_factor_pairs(core)
    if (
        op_mode == "div"
        or any(p[0] > 1 for p in pairs)
        or actual_zeros >= 2
    ):
      return core * (10**actual_zeros)


def _make_expr(target: int, op_mode: str) -> str | None:
  if op_mode == "div":
    candidates = []
    for b_core in [2, 3, 4, 5, 6, 7, 8, 9, 12, 15, 25]:
      for zb in range(1, 4):
        b = b_core * (10**zb)
        a = target * b
        if _valid_pair_gap(a, b, max_gap=2):
          candidates.append((a, b))
    non_zero_divisors = [d for d in range(12, 100) if d % 10 != 0] + [
        d for d in range(105, 995, 5) if d % 10 != 0
    ]
    for b in non_zero_divisors:
      a = target * b
      if _valid_pair_gap(a, b, max_gap=2):
        candidates.append((a, b))

    if not candidates:
      return None
    a, b = random.choice(candidates)
    return f"{_fmt_id(a)} ÷ {_fmt_id(b)}"

  pairs = _get_factor_pairs(target)
  valid_ab = []
  for d1, d2 in pairs:
    if d1 <= 1 or d2 <= 1:
      continue
    for a, b in [(d1, d2), (d2, d1)]:
      if _valid_pair_gap(a, b, max_gap=2):
        valid_ab.append((a, b))

  if not valid_ab:
    return None
  a, b = random.choice(valid_ab)
  return f"{_fmt_id(a)} × {_fmt_id(b)}"


def _perturb_target(target: int, forbidden: set, op_mode: str) -> int:
  digits = list(str(target))
  eligible = [i for i in range(1, len(digits)) if digits[i] != "0"] or [0]
  for _ in range(60):
    idx = random.choice(eligible)
    orig = int(digits[idx])
    new_d = orig + random.choice([-3, -2, -1, 1, 2, 3])
    if (idx == 0 and 1 <= new_d <= 9) or (
        idx > 0 and 0 <= new_d <= 9 and new_d != orig
    ):
      cand_digits = digits.copy()
      cand_digits[idx] = str(new_d)
      val = int("".join(cand_digits))
      if (
          val > 0
          and val not in forbidden
          and _make_expr(val, op_mode) is not None
      ):
        return val
  step = 10 ** (len(digits) - 1 - eligible[-1])
  for delta in [-3, -2, -1, 1, 2, 3, -4, 4]:
    cand = target + delta * step
    if (
        cand > 0
        and cand not in forbidden
        and _make_expr(cand, op_mode) is not None
    ):
      return cand
  return target + step


def generate_perkalian_pembagian_item(uid_num: int) -> dict:
  for _ in range(80):
    op_mode = random.choice(["mul", "div"])
    q_type = random.choice(["single", "pair"])
    op_label = "perkalian" if op_mode == "mul" else "pembagian"
    target = _build_target_number(op_mode)

    if q_type == "single":
      prompt_expr = _make_expr(target, op_mode)
      if not prompt_expr:
        continue
      right_expr = next(
          (
              e
              for _ in range(25)
              if (e := _make_expr(target, op_mode)) and e != prompt_expr
          ),
          None,
      )
      if not right_expr:
        continue
      q_text = f"Hasil {op_label} yang sama dengan {prompt_expr} adalah ..."
      pool = [(right_expr, True, f"Target = {_fmt_id(target)}")]
      used_t, used_e = {target}, {prompt_expr, right_expr}
      tries = 0
      while len(pool) < 5 and tries < 60:
        tries += 1
        ft = _perturb_target(target, used_t, op_mode)
        fe = _make_expr(ft, op_mode)
        if fe and fe not in used_e:
          used_t.add(ft)
          used_e.add(fe)
          pool.append((fe, False, f"Hasil = {_fmt_id(ft)}"))
    else:
      left_ok = _make_expr(target, op_mode)
      if not left_ok:
        continue
      right_ok = next(
          (
              e
              for _ in range(25)
              if (e := _make_expr(target, op_mode)) and e != left_ok
          ),
          None,
      )
      if not right_ok:
        continue
      right_pair = f"{left_ok}  :  {right_ok}"
      q_text = (
          f"Pasangan {op_label} berikut yang memiliki hasil yang sama adalah ..."
      )
      pool = [
          (right_pair, True, f"{_fmt_id(target)} : {_fmt_id(target)} (Sama)")
      ]
      used_p = {right_pair}
      tries = 0
      while len(pool) < 5 and tries < 60:
        tries += 1
        t1 = _perturb_target(target, set(), op_mode)
        t2 = _perturb_target(target, {t1}, op_mode)
        e1, e2 = _make_expr(t1, op_mode), _make_expr(t2, op_mode)
        if e1 and e2:
          pair_str = f"{e1}  :  {e2}"
          if pair_str not in used_p:
            used_p.add(pair_str)
            pool.append(
                (pair_str, False, f"{_fmt_id(t1)} : {_fmt_id(t2)} (Berbeda)")
            )

    if len(pool) == 5:
      random.shuffle(pool)
      letters = ["A", "B", "C", "D", "E"]
      opts = {letters[i]: pool[i][0] for i in range(5)}
      correct = next(letters[i] for i in range(5) if pool[i][1])
      subtopic_lbl = f"Kesamaan {op_label.capitalize()} ({q_type})"
      expl = "<br/>".join(
          [f"<b>Target utama = {_fmt_id(target)}</b>"]
          + [f"• {letters[i]}. {pool[i][0]} → {pool[i][2]}" for i in range(5)]
      )
      return {
          "id": f"GEN_MATH_{uid_num}",
          "pool": "TIU UPDATED",
          "pillar": "TIU",
          "subtopic": subtopic_lbl,
          "search_blob": f"TIU UPDATED {subtopic_lbl}".upper(),
          "question": q_text,
          "options": opts,
          "answer": correct,
          "explanation": expl,
      }
  raise RuntimeError("Could not build balanced perkalian/pembagian question.")


def _sample_normal_1_to_15(sigma: float = 4.5) -> int:
  pop = list(range(1, 16))
  weights = [math.exp(-0.5 * ((v - 1) / sigma) ** 2) for v in pop]
  return random.choices(pop, weights=weights, k=1)[0]


def _apply_bin(a: int, b: int, op: str):
  if op == "+":
    return a + b
  if op == "-":
    return a - b
  if op == "×":
    return a * b
  if op == "÷":
    return a // b if (b != 0 and a % b == 0) else None
  return None


def generate_tabel_pola_item(uid_num: int) -> dict:
  for _ in range(1500):
    orientation = random.choice(["row", "col"])
    n_size = random.choices([3, 4], weights=[0.70, 0.30], k=1)[0]
    target_pos = random.randint(0, n_size - 1)
    min_ops = n_size - 2
    total_ops = random.choices(
        [min_ops, min_ops + 1, min_ops + 2], weights=[0.40, 0.50, 0.10], k=1
    )[0]

    order = list(range(n_size - 1))
    random.shuffle(order)
    uop = random.choices(
        ["none", "^2", "^3", "√"], weights=[0.75, 0.12, 0.03, 0.10], k=1
    )[0]
    core_ops = [
        random.choices(["+", "-", "×", "÷"], weights=[0.30, 0.25, 0.35, 0.10])[
            0
        ]
        for _ in range(min_ops)
    ]
    const_steps = [
        (
            c_op := random.choices(
                ["+", "-", "×", "÷"], weights=[0.35, 0.35, 0.20, 0.10]
            )[0],
            random.randint(1, 12)
            if c_op in ("+", "-")
            else random.choice([2, 3, 4, 5]),
        )
        for _ in range(total_ops - min_ops)
    ]

    def eval_line(vals):
      acc = vals[order[0]]
      if uop == "^2":
        acc = acc**2
      elif uop == "^3":
        acc = acc**3 if acc <= 8 else None
      elif uop == "√":
        r = math.isqrt(acc)
        acc = r if r * r == acc else None
      if acc is None:
        return None
      for idx, op in enumerate(core_ops):
        acc = _apply_bin(acc, vals[order[idx + 1]], op)
        if acc is None:
          return None
      for c_op, c_val in const_steps:
        acc = _apply_bin(acc, c_val, c_op)
        if acc is None:
          return None
      return int(acc) if (1 <= acc <= 400) else None

    lines, seen, ok = [], set(), True
    for _ in range(n_size):
      solved = False
      for _ in range(120):
        raw = [_sample_normal_1_to_15() for _ in range(n_size - 1)]
        if uop == "√":
          raw[order[0]] = random.choices(
              [1, 4, 9],
              weights=[math.exp(-0.5 * ((v - 1) / 4.5) ** 2) for v in [1, 4, 9]],
              k=1,
          )[0]
        if tuple(raw) in seen:
          continue
        res = eval_line(raw)
        if res is not None:
          seen.add(tuple(raw))
          it = iter(raw)
          lines.append(
              [res if p == target_pos else next(it) for p in range(n_size)]
          )
          solved = True
          break
      if not solved:
        ok = False
        break

    if not ok:
      continue

    if orientation == "row":
      grid = [r[:] for r in lines]
      ans = grid[n_size - 1][target_pos]
      grid[n_size - 1][target_pos] = "x"
    else:
      grid = [[lines[c][r] for c in range(n_size)] for r in range(n_size)]
      ans = grid[target_pos][n_size - 1]
      grid[target_pos][n_size - 1] = "x"

    distractors = set()
    while len(distractors) < 4:
      cand = ans + random.choice(
          [-12, -9, -6, -5, -4, -3, -2, -1, 1, 2, 3, 4, 5, 6, 9, 12]
      )
      if cand >= 1 and cand != ans:
        distractors.add(cand)

    all_opts = [ans] + list(distractors)
    random.shuffle(all_opts)
    letters = ["A", "B", "C", "D", "E"]
    labels = [
        f"{'Kolom' if orientation == 'row' else 'Baris'} {i+1}"
        for i in range(n_size)
    ]
    in_lbls = [labels[i] for i in range(n_size) if i != target_pos]
    expr = (
        f"√({in_lbls[order[0]]})"
        if uop == "√"
        else (
            f"({in_lbls[order[0]]}){uop}"
            if uop != "none"
            else in_lbls[order[0]]
        )
    )
    for idx, op in enumerate(core_ops):
      expr = f"({expr} {op} {in_lbls[order[idx + 1]]})"
    for c_op, c_val in const_steps:
      expr = f"({expr} {c_op} {c_val})"

    subtopic_lbl = f"Tabel Pola ({n_size}×{n_size}, {orientation}-wise)"
    return {
        "id": f"GEN_POLA_{uid_num}",
        "pool": "TIU UPDATED",
        "pillar": "TIU",
        "subtopic": subtopic_lbl,
        "search_blob": f"TIU UPDATED {subtopic_lbl}".upper(),
        "grid": grid,
        "question": "Tentukan nilai <b>x</b> yang tepat pada tabel berikut:",
        "options": {letters[i]: str(all_opts[i]) for i in range(5)},
        "answer": letters[all_opts.index(ans)],
        "explanation": f"Pola ({orientation}-wise): <b>{labels[target_pos]} = {expr}</b> → <b>x = {ans}</b>",
    }
  raise RuntimeError("Could not build tabel pola question.")


def generate_tiu_updated_item(uid_num: int) -> dict:
  """50-50 split between Kesamaan Perkalian/Pembagian and Tabel Pola Bilangan."""
  if random.random() < 0.5:
    return generate_perkalian_pembagian_item(uid_num)
  return generate_tabel_pola_item(uid_num)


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

  angles_deg = [90, -30, 210]

  for frac in [0.33, 0.66, 1.0]:
    pts = []
    for ang in angles_deg:
      rad = math.radians(ang)
      pts.extend([
          cx + max_r * frac * math.cos(rad),
          cy + max_r * frac * math.sin(rad),
      ])
    d.add(
        Polygon(
            pts,
            fillColor=None,
            strokeColor=colors.HexColor("#CBD5E1"),
            strokeWidth=0.6 if frac < 1.0 else 1.0,
        )
    )

  for idx, (ang, p_lbl) in enumerate(zip(angles_deg, pillars)):
    rad = math.radians(ang)
    ex = cx + max_r * math.cos(rad)
    ey = cy + max_r * math.sin(rad)
    d.add(
        Line(
            cx, cy, ex, ey, strokeColor=colors.HexColor("#94A3B8"), strokeWidth=0.7
        )
    )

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
    d.add(
        String(
            0,
            y + 4,
            p,
            fontName="Helvetica-Bold",
            fontSize=8.5,
            fillColor=colors.HexColor("#1E293B"),
        )
    )
    d.add(
        Rect(
            bar_x,
            y,
            max_bar_w,
            15,
            fillColor=colors.HexColor("#E5E7EB"),
            strokeWidth=0,
        )
    )
    bw = (val / max_v) * max_bar_w if val > 0 else 0
    if bw > 0:
      d.add(
          Rect(bar_x, y, bw, 15, fillColor=colors.HexColor(bar_hex), strokeWidth=0)
      )
    val_txt = (
        f"{val:.1f}{unit_suffix}" if is_float else f"{int(val)}{unit_suffix}"
    )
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
    d.add(
        String(
            0,
            y + 5,
            lbl,
            fontName="Helvetica-Bold",
            fontSize=8.5,
            fillColor=colors.HexColor("#1E293B"),
        )
    )
    d.add(
        Rect(
            bar_x,
            y,
            max_bar_w,
            18,
            fillColor=colors.HexColor("#E5E7EB"),
            strokeWidth=0,
        )
    )
    bw = (val / max_v) * max_bar_w if val > 0 else 0
    if bw > 0:
      d.add(
          Rect(bar_x, y, bw, 18, fillColor=colors.HexColor(col_hex), strokeWidth=0)
      )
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

  story.append(
      Paragraph("CPNScroll by Keno — Laporan Ringkasan Sesi", title_style)
  )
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

  kpi_data = [
      [
          "TOTAL WAKTU",
          "RATA-RATA / SOAL",
          "BENAR / SALAH",
          "TIDAK DIJAWAB",
          "AKURASI",
      ],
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
      TableStyle([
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
      ])
  )
  story.append(kpi_table)
  story.append(Spacer(1, 6))

  row1_grid = Table(
      [
          [
              Paragraph(
                  "1. Skill Radar: Benar per Pilar (TWK, TIU, TKP)",
                  card_title_style,
              ),
              Paragraph(
                  "2. Rata-Rata Waktu per Pilar (Detik / Soal)",
                  card_title_style,
              ),
          ],
          [
              _build_skill_radar_drawing(pillar_stats),
              _build_pillar_bar_drawing(
                  pillar_stats, "avg_time", " dtk", "#3eb8bf", is_float=True
              ),
          ],
      ],
      colWidths=[265, 266],
  )
  row1_grid.setStyle(
      TableStyle([
          ("BOX", (0, 0), (0, -1), 0.5, colors.HexColor("#CBD5E1")),
          ("BOX", (1, 0), (1, -1), 0.5, colors.HexColor("#CBD5E1")),
          ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#F8FAFC")),
          ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
          ("TOPPADDING", (0, 0), (-1, -1), 4),
          ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
          ("LEFTPADDING", (0, 0), (-1, -1), 8),
          ("RIGHTPADDING", (0, 0), (-1, -1), 6),
      ])
  )
  story.append(row1_grid)
  story.append(Spacer(1, 5))

  row2_grid = Table(
      [
          [
              Paragraph(
                  "3. Perbandingan Total Benar vs. Total Salah", card_title_style
              ),
              Paragraph(
                  "4. Soal Tidak Dijawab per Pilar (Skipped)", card_title_style
              ),
          ],
          [
              _build_right_wrong_bar_drawing(total_right, total_wrong),
              _build_pillar_bar_drawing(
                  pillar_stats, "unanswered", " soal", "#f59e0b", is_float=False
              ),
          ],
      ],
      colWidths=[265, 266],
  )
  row2_grid.setStyle(
      TableStyle([
          ("BOX", (0, 0), (0, -1), 0.5, colors.HexColor("#CBD5E1")),
          ("BOX", (1, 0), (1, -1), 0.5, colors.HexColor("#CBD5E1")),
          ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#F8FAFC")),
          ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
          ("TOPPADDING", (0, 0), (-1, -1), 4),
          ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
          ("LEFTPADDING", (0, 0), (-1, -1), 8),
          ("RIGHTPADDING", (0, 0), (-1, -1), 6),
      ])
  )
  story.append(row2_grid)
  story.append(Spacer(1, 4))

  story.append(
      Paragraph(
          "5. Distribusi Waktu Pengerjaan per Soal (Target SKD: <= 54.5 dtk/soal)",
          sec_style,
      )
  )
  bins = [
      ("< 20 dtk (Kilat)", lambda x: x < 20),
      ("20 - 40 dtk (Cepat)", lambda x: 20 <= x < 40),
      ("40 - 55 dtk (Ideal SKD)", lambda x: 40 <= x <= 55),
      ("55 - 90 dtk (Agak Lama)", lambda x: 55 < x <= 90),
      ("> 90 dtk (Overtime)", lambda x: x > 90),
  ]
  counts = [
      int(df_logs["elapsed"].apply(fn).sum()) if total_q > 0 else 0
      for _, fn in bins
  ]
  max_c = max(counts) if max(counts) > 0 else 1

  d_dist = Drawing(528, 98)
  bar_x = 142
  max_bar_w = 305
  for idx, ((label, _), cnt) in enumerate(zip(bins, counts)):
    y = 78 - idx * 18
    d_dist.add(
        String(
            0,
            y + 2,
            label,
            fontName="Helvetica",
            fontSize=8.1,
            fillColor=colors.HexColor("#1F2937"),
        )
    )
    d_dist.add(
        Rect(
            bar_x,
            y,
            max_bar_w,
            11,
            fillColor=colors.HexColor("#E5E7EB"),
            strokeWidth=0,
        )
    )
    bw = (cnt / max_c) * max_bar_w if cnt > 0 else 0
    bar_col = "#3eb8bf" if idx <= 2 else ("#f59e0b" if idx == 3 else "#ef4444")
    if bw > 0:
      d_dist.add(
          Rect(bar_x, y, bw, 11, fillColor=colors.HexColor(bar_col), strokeWidth=0)
      )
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

  story.append(
      Paragraph(
          "6. Prioritas Evaluasi Subtopik (Akurasi Terendah / Tempo Terlama)",
          sec_style,
      )
  )
  if total_q > 0:
    sub_grp = df_logs.groupby(["pillar", "subtopic"], as_index=False).agg(
        dijawab=("is_correct", "count"),
        benar=("is_correct", "sum"),
        avg_t=("elapsed", "mean"),
    )
    sub_grp["akurasi"] = (sub_grp["benar"] / sub_grp["dijawab"]) * 100
    sub_grp = sub_grp.sort_values(
        by=["akurasi", "avg_t"], ascending=[True, False]
    ).head(4)
    sub_rows = [
        ["Pilar", "Subtopik", "Dijawab", "Benar", "Akurasi", "Rata-rata Waktu"]
    ]
    for _, r in sub_grp.iterrows():
      sub_rows.append([
          r["pillar"],
          str(r["subtopic"])[:36],
          str(int(r["dijawab"])),
          str(int(r["benar"])),
          f"{r['akurasi']:.1f}%",
          f"{r['avg_t']:.1f} dtk",
      ])
  else:
    sub_rows = [
        ["Pilar", "Subtopik", "Dijawab", "Benar", "Akurasi", "Rata-rata Waktu"],
        [
            "-",
            "Belum ada soal yang dijawab pada sesi ini",
            "0",
            "0",
            "-",
            "-",
        ],
    ]

  sub_table = Table(sub_rows, colWidths=[52, 219, 60, 55, 65, 80])
  sub_table.setStyle(
      TableStyle([
          ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1E293B")),
          ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
          ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
          ("FONTSIZE", (0, 0), (-1, -1), 8.1),
          ("ALIGN", (0, 0), (-1, -1), "CENTER"),
          ("ALIGN", (1, 1), (1, -1), "LEFT"),
          (
              "ROWBACKGROUNDS",
              (0, 1),
              (-1, -1),
              [colors.white, colors.HexColor("#F8FAFC")],
          ),
          ("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor("#CBD5E1")),
          ("TOPPADDING", (0, 0), (-1, -1), 4),
          ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
      ])
  )
  story.append(sub_table)

  doc.build(story)
  return buf.getvalue()


# ==============================================================================
# 4. SESSION STATE ENGINE & INFINITE FEED QUEUE (EQUAL TOPIC BASE PROBABILITY)
# ==============================================================================
def init_state():
  resolved_path = resolve_excel_path()
  if "bank" not in st.session_state:
    st.session_state.bank = (
        load_question_bank(resolved_path) if resolved_path else []
    )

  if (
      not st.session_state.bank
      and "TIU Updated" not in st.session_state.get("selected_topics", [])
  ):
    if not resolved_path:
      st.warning(
          f"Database Excel `{EXCEL_FILENAME}` tidak ditemukan — mode generator **TIU Updated** aktif otomatis."
      )
      st.session_state.selected_topics = ["TIU Updated"]
      st.session_state.last_valid_topics = ["TIU Updated"]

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
  """Strict matching separating 'TIU' (static bank) from 'TIU Updated' (dynamic generator)."""
  active_upper = {t.upper() for t in topics}
  if q_item.get("pool") == "TIU UPDATED":
    return "TIU UPDATED" in active_upper
  static_topics = [t for t in active_upper if t != "TIU UPDATED"]
  blob = q_item["search_blob"]
  return any(t in blob for t in static_topics)


def get_static_pool_for_topic(topic_name: str) -> list[dict]:
  t_up = topic_name.upper()
  filtered = [
      q
      for q in st.session_state.bank
      if q.get("pool") != "TIU UPDATED" and t_up in q["search_blob"]
  ]
  return filtered if filtered else st.session_state.bank


def append_feed_batch(count: int = QUESTIONS_PER_BATCH):
  active = st.session_state.selected_topics or AVAILABLE_TOPICS

  for _ in range(count):
    st.session_state.uid_counter += 1
    next_uid_num = st.session_state.uid_counter

    valid_missed = [
        m
        for m in st.session_state.missed_queue
        if matches_selected_topics(m, active)
    ]
    if valid_missed and random.random() < MISSED_RECALL_PROBABILITY:
      q_item = valid_missed[0]
      st.session_state.missed_queue.remove(q_item)
      is_retry = True
    else:
      # Equal base probability (1 / len(active)) across all selected topics:
      # 1 topic -> 100%, 2 topics -> 50/50, 3 topics -> 33.3% each, 4 topics -> 25% each
      chosen_topic = random.choice(active)
      if chosen_topic.upper() == "TIU UPDATED":
        q_item = generate_tiu_updated_item(next_uid_num)
      else:
        pool = get_static_pool_for_topic(chosen_topic)
        if pool:
          q_item = random.choice(pool)
        else:
          q_item = generate_tiu_updated_item(next_uid_num)
      is_retry = False

    st.session_state.feed.append({
        "uid": f"card_{next_uid_num}",
        "is_retry": is_retry,
        "started_at": time.time(),
        "data": q_item,
    })


def handle_topic_change():
  """Enforces minimum 1 topic selected so the app never errors on an empty filter."""
  current = st.session_state.get("topic_multiselect_widget", [])
  if not current:
    st.session_state.topic_multiselect_widget = (
        st.session_state.last_valid_topics.copy()
    )
    st.session_state.selected_topics = st.session_state.last_valid_topics.copy()
    st.toast(
        "⚠️ Minimal 1 topik (TWK / TIU / TKP / TIU Updated) harus aktif!",
        icon="⚠️",
    )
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
if not st.session_state.feed:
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
  total_unanswered = sum(
      1
      for c in st.session_state.feed
      if c["uid"] not in st.session_state.answered
  )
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
def _render_pola_grid_html(grid: list[list] | None) -> str:
  if not grid:
    return ""
  rows_html = []
  for row in grid:
    cells = []
    for val in row:
      if str(val) == "x":
        cells.append('<td class="pola-target">x</td>')
      else:
        cells.append(f"<td>{val}</td>")
    rows_html.append(f"<tr>{''.join(cells)}</tr>")
  return f'<div class="pola-table-wrap"><table class="pola-grid">{"".join(rows_html)}</table></div>'


@st.fragment
def render_question_card(card: dict):
  uid = card["uid"]
  q = card["data"]
  answered_record = st.session_state.answered.get(uid)
  is_locked = answered_record is not None

  if f"start_{uid}" not in st.session_state:
    st.session_state[f"start_{uid}"] = card.get("started_at", time.time())

  recall_html = (
      '<span class="q-recall-tag">🔁 RECALL</span>' if card["is_retry"] else ""
  )

  timer_html = ""
  if is_locked:
    timer_html = f'<span class="q-timer-badge">⏱️ {answered_record["elapsed"]:.1f}d</span>'
  elif st.session_state.timer_enabled:
    timer_html = f'<span id="timer_{uid}" class="q-timer-badge">⏱️ 00:00</span>'

  grid_html = _render_pola_grid_html(q.get("grid"))

  with st.container(border=True):
    header_html = (
        f'<div class="q-header">'
        f'<div class="q-meta">'
        f'<span class="q-pool-badge">{q["pool"]}</span>'
        f'<span class="q-topic-label">{q["subtopic"]}</span>'
        f"{recall_html}"
        f"{timer_html}"
        f"</div>"
        f'<div class="q-text">{q["question"]}</div>'
        f"{grid_html}"
        f"</div>"
    )
    st.markdown(header_html, unsafe_allow_html=True)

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
        elapsed_sec = round(
            max(0.1, time.time() - st.session_state[f"start_{uid}"]), 2
        )
        correct = opt_key == q["answer"]

        st.session_state.total_answered += 1
        st.session_state.answered[uid] = {
            "choice": opt_key,
            "is_correct": correct,
            "elapsed": elapsed_sec,
        }

        pillar_tag = q.get("pillar", extract_canonical_pillar(q["search_blob"]))

        st.session_state.session_logs.append({
            "uid": uid,
            "pillar": pillar_tag,
            "subtopic": q["subtopic"],
            "is_correct": correct,
            "elapsed": elapsed_sec,
        })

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
    "</div>",
    unsafe_allow_html=True,
)

if st.button(
    "AUTO_LOAD_SENTINEL", key="auto_load_btn", use_container_width=True
):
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
    timer_label = (
        "⏱️ Timer: ON" if st.session_state.timer_enabled else "⏱️ Timer: OFF"
    )
    if st.button(timer_label, key="toggle_timer_btn", use_container_width=True):
      st.session_state.timer_enabled = not st.session_state.timer_enabled
      st.rerun()

  with col_end:
    if st.button("📄 End & PDF", key="end_session_btn", use_container_width=True):
      st.session_state.session_end_dt = datetime.now()
      st.session_state.session_ended = True
      st.rerun()
