"""
Nihongo Life  にほんごライフ
Japanese Social RPG — Learn by talking
────────────────────────────────────────
Streamlit version

Requirements (requirements.txt):
    streamlit>=1.35
    pandas
    openpyxl

Run locally:
    streamlit run app.py

Place Game_Dictionary.xlsx in the same folder as app.py.

Conversations sheet expected columns:
  line_number | npc_japanese | npc_english | japanese | romaji_english
  | best_response_japanese | best_response_romaji_english
"""

import os, random, re, html
import pandas as pd
import streamlit as st

# ─── page config ───────────────────────────────────────────────────────────────

st.set_page_config(
    page_title="Nihongo Life にほんごライフ",
    page_icon=":material/translate:",
    layout="centered",
)

# ╔══════════════════════════════════════════════════════════════════╗
# ║                  FONT SIZE SETTINGS                              ║
# ║  Change the numbers here to resize text anywhere in the app.    ║
# ║  Values are in rem  (tkinter px ÷ 16 ≈ rem).                    ║
# ╚══════════════════════════════════════════════════════════════════╝

# ── Main menu ──────────────────────────────────────────────────────
FONT_BANNER         = 1.50   # rem  — banner title (tkinter: Courier 24)
FONT_MENU_SUBTITLE  = 1.00   # rem  — subtitle text below banner (tkinter: Helvetica 16)
FONT_MENU_BUTTON    = 1.00   # rem  — main menu buttons (tkinter: Helvetica 16)

# ── Top bar (conversation screen) ─────────────────────────────────
FONT_TOPBAR_LOGO    = 1.00   # rem  — "にほんごライフ" logo text (tkinter: Helvetica 16)
FONT_TOPBAR_BUTTONS = 0.875  # rem  — Hint / Menu / toggle buttons (tkinter: Helvetica 14)

# ── Chat window ────────────────────────────────────────────────────
FONT_NPC_SPEECH     = 1.50   # rem  — NPC Japanese dialogue (tkinter: Helvetica 24 bold)
FONT_NPC_ROMAJI     = 0.9375 # rem  — Romaji/English below NPC speech (tkinter: Helvetica 15)
FONT_PLAYER_SPEECH  = 1.125  # rem  — Your replies in the chat log (tkinter: Helvetica 18)
FONT_CHAT_SYSTEM    = 0.875  # rem  — System messages (tkinter: Helvetica 14)

# ── Input box ──────────────────────────────────────────────────────
FONT_INPUT          = 1.125  # rem  — Text typed in the input field (tkinter: Helvetica 18)
FONT_INPUT_BUTTONS  = 1.00   # rem  — Submit / Next NPC buttons (tkinter: Helvetica 16)

# ── Hint popup ─────────────────────────────────────────────────────
FONT_HINT_LABEL     = 0.8125 # rem  — "Best response:" label (tkinter: Helvetica 13)
FONT_HINT_JAPANESE  = 1.375  # rem  — Japanese answer in hint (tkinter: Helvetica 22 bold)
FONT_HINT_ROMAJI    = 0.875  # rem  — Romaji line in hint (tkinter: Helvetica 14)

# ── Study menu (Sensei window) ─────────────────────────────────────
FONT_STUDY_TITLE    = 1.25   # rem  — "Sensei 先生" heading (tkinter: Helvetica 20 bold)
FONT_STUDY_BUTTONS  = 0.9375 # rem  — Drill selection buttons (tkinter: Helvetica 15)

# ── Drill window ───────────────────────────────────────────────────
FONT_DRILL_PROGRESS = 0.75   # rem  — "Card X / Y" counter (tkinter: Helvetica 12)
FONT_DRILL_PROMPT   = 1.875  # rem  — Big kana/word being tested (tkinter: Helvetica 30 bold)
FONT_DRILL_FEEDBACK = 1.50   # rem  — "Correct!" / "Answer: …" (tkinter: Helvetica 24)
FONT_DRILL_ENTRY    = 1.00   # rem  — Typed-answer input in drills (tkinter: Helvetica 16)
FONT_DRILL_MC       = 1.875  # rem  — Multiple-choice option buttons (tkinter: Helvetica 30)

# ── Fill-in-the-blank window ───────────────────────────────────────
FONT_FILL_TITLE     = 1.125  # rem  — "Fill in the blank" heading (tkinter: Helvetica 18 bold)
FONT_FILL_PROGRESS  = 0.75   # rem  — "X / Y" counter (tkinter: Helvetica 12)
FONT_FILL_QUESTION  = 1.875  # rem  — Sentence with [ ? ] blank (tkinter: Helvetica 30)
FONT_FILL_TRANSLATE = 0.875  # rem  — English translation below (tkinter: Helvetica 14)
FONT_FILL_FEEDBACK  = 1.50   # rem  — "Correct!" / "Answer: …" (tkinter: Helvetica 24)
FONT_FILL_MC        = 1.875  # rem  — Multiple-choice option buttons (tkinter: Helvetica 30)

# ─── CSS theming ("Washi" — Japanese paper, sumi ink, one hinomaru red) ───────
#
# Palette
#   washi paper    #f6f2e9      surface / card  #fffdf8
#   sumi ink       #1c1a17      muted ink       #8a8273
#   hinomaru red   #9e2b25      matcha green    #4f7a3a      gold (skip)  #b08a2e
#   hairline       #e7dfce
#
# Headings and Japanese text are set in Noto Serif JP for an editorial, hand-set
# feel; Latin body text uses Inter. Colours and structure live here; the FONT_*
# constants above still drive every size.

WASHI       = "#f6f2e9"
SURFACE     = "#fffdf8"
INK         = "#1c1a17"
INK_MUTED   = "#8a8273"
RED         = "#9e2b25"
GREEN       = "#4f7a3a"
GOLD        = "#b08a2e"
HAIRLINE    = "#e7dfce"

st.markdown(f"""
<style>
  @import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700&family=Noto+Sans+JP:wght@400;500;700&family=Noto+Serif+JP:wght@500;600;700&display=swap');

  /* ── base surfaces ── */
  html, body, [data-testid="stAppViewContainer"] {{
      background: {WASHI};
      color: {INK};
      font-family: 'Inter', system-ui, -apple-system, sans-serif;
  }}
  [data-testid="stHeader"] {{ background: transparent; }}
  [data-testid="stSidebar"] {{ background: {SURFACE}; }}
  .block-container {{ max-width: 760px; }}

  /* ── headings ── */
  h1, h2, h3 {{
      font-family: 'Noto Serif JP', 'Inter', serif !important;
      color: {INK} !important;
      font-weight: 600;
      letter-spacing: .01em;
  }}
  p, label, span, div {{ color: {INK}; }}

  /* ── banner ── */
  .nihongo-banner {{ text-align: center; padding: 30px 20px 14px; margin-bottom: 4px; }}
  .nihongo-banner .title-jp {{
      font-family: 'Noto Serif JP', serif;
      font-size: {FONT_BANNER + 0.5}rem;
      font-weight: 700;
      color: {RED};
      letter-spacing: 0.06em;
      display: block;
  }}
  .nihongo-banner .title-en {{
      font-family: 'Inter', sans-serif;
      font-size: {FONT_BANNER}rem;
      font-weight: 600;
      color: {INK};
      letter-spacing: 0.04em;
      display: block;
      margin-top: 2px;
  }}
  .nihongo-banner .subtitle {{
      font-family: 'Inter', sans-serif;
      font-size: {FONT_MENU_SUBTITLE}rem;
      color: {INK_MUTED};
      margin-top: 8px;
      display: block;
  }}

  /* ── conversation: native chat bubbles ── */
  [data-testid="stChatMessage"] {{
      background: {SURFACE};
      border: 1px solid {HAIRLINE};
      border-radius: 14px;
      padding: 12px 16px 14px;
      align-items: flex-start;        /* top-align avatar with the text */
      height: auto !important;         /* grow to fit every line */
      overflow: visible !important;    /* never clip the romaji line */
  }}
  /* Streamlit forces the content column to the avatar's height; let it grow so
     the third line (romaji) stays inside the bubble instead of spilling below. */
  [data-testid="stChatMessageContent"] {{
      height: auto !important;
      min-height: 0 !important;
      overflow: visible !important;
  }}
  [data-testid="stChatMessage"] .stMarkdown,
  [data-testid="stChatMessage"] [data-testid="stMarkdownContainer"] {{
      height: auto !important;
  }}
  [data-testid="stChatMessageAvatarUser"],
  [data-testid="stChatMessageAvatarAssistant"] {{
      background: #efe8d8 !important; color: {RED} !important;
  }}
  /* user replies get a red left-rule so they read as "you" at a glance */
  [data-testid="stChatMessage"]:has([data-testid="stChatMessageAvatarUser"]) {{
      border-left: 3px solid {RED};
      background: #fbf6ee;
  }}
  .chat-jp {{ font-family: 'Noto Sans JP', sans-serif; font-size: {FONT_NPC_SPEECH * 0.8}rem;
              font-weight: 500; color: {INK}; line-height: 1.45; }}
  .chat-ro {{ font-size: {FONT_NPC_ROMAJI}rem; color: {INK_MUTED}; margin-top: 3px; }}
  .chat-name {{ font-size: 0.72rem; letter-spacing: .08em; text-transform: uppercase;
                color: {INK_MUTED}; margin-bottom: 3px; }}
  .chat-sys {{ text-align: center; color: {INK_MUTED}; font-size: {FONT_CHAT_SYSTEM}rem;
               font-style: italic; margin: 8px 0; }}

  /* ── drill / fill cards ── */
  .drill-prompt {{ font-family: 'Noto Serif JP', serif; font-size: {FONT_DRILL_PROMPT * 0.85}rem;
                   font-weight: 600; text-align: center; color: {INK}; margin: 22px 0 16px; }}
  .drill-feedback {{ font-size: {FONT_DRILL_FEEDBACK * 0.78}rem; text-align: center; margin: 12px 0;
                     font-weight: 600; padding: 6px 0; }}
  .correct-fb {{ color: {GREEN}; }}
  .wrong-fb   {{ color: {RED}; }}
  .skip-fb    {{ color: {GOLD}; }}

  .fill-question {{ font-family: 'Noto Serif JP', serif; font-size: {FONT_FILL_QUESTION * 0.85}rem;
                    text-align: center; color: {INK}; margin: 22px 0 6px; font-weight: 500; }}
  .fill-translate {{ font-size: {FONT_FILL_TRANSLATE}rem; text-align: center; color: {INK_MUTED};
                     margin-bottom: 12px; }}

  /* ── buttons: ghost (default) and primary (red) ── */
  .stButton > button {{
      background: {SURFACE} !important;
      color: {INK} !important;
      border: 1px solid {HAIRLINE} !important;
      border-radius: 10px !important;
      font-size: {FONT_MENU_BUTTON}rem !important;
      font-family: 'Inter', sans-serif !important;
      font-weight: 600 !important;
      padding: 0.6rem 1rem !important;
      transition: border-color .15s, background .15s, transform .05s;
  }}
  .stButton > button:hover {{
      background: #fbf7ee !important;
      border-color: {RED} !important;
      color: {RED} !important;
  }}
  .stButton > button:active {{ transform: translateY(1px); }}
  .stButton > button[kind="primary"] {{
      background: {RED} !important;
      border: 1px solid {RED} !important;
  }}
  .stButton > button[kind="primary"]:hover {{
      background: #87231e !important;
      border-color: #87231e !important;
  }}
  /* Every red (primary) button — regular OR form-submit (Send / Check) — gets
     white label + white icon, throughout the app. [kind*="primary"] matches both
     "primary" and "primaryFormSubmit". This overrides the global text colour. */
  button[kind*="primary"],
  button[kind*="primary"] * {{
      color: #ffffff !important;
  }}

  /* ── multiple-choice option buttons — larger, serif for kana ── */
  [data-testid="stHorizontalBlock"] .stButton > button {{
      font-family: 'Noto Serif JP', serif !important;
      font-size: {FONT_DRILL_MC * 0.62}rem !important;
      padding: 0.7rem 0.8rem !important;
      line-height: 1.3;
  }}

  /* ── text input ── */
  .stTextInput > div > div > input {{
      background: {SURFACE} !important;
      color: {INK} !important;
      border: 1px solid {HAIRLINE} !important;
      border-radius: 8px !important;
      font-size: {FONT_INPUT}rem !important;
      font-family: 'Noto Sans JP', 'Inter', sans-serif !important;
  }}
  .stTextInput > div > div > input:focus {{ border-color: {RED} !important; }}

  /* ── divider ── */
  hr {{ border-color: {HAIRLINE}; }}

  /* ── hint box ── */
  .hint-box {{
      background: #fbf6ea;
      border: 1px solid {GOLD};
      border-left: 4px solid {GOLD};
      border-radius: 10px;
      padding: 14px 18px;
      margin: 10px 0;
  }}
  .hint-label    {{ font-size: {FONT_HINT_LABEL}rem; color: {INK_MUTED};
                    letter-spacing: .06em; text-transform: uppercase; margin-bottom: 4px; }}
  .hint-japanese {{ font-family: 'Noto Sans JP', sans-serif; font-size: {FONT_HINT_JAPANESE}rem;
                    font-weight: 700; color: {RED}; }}
  .hint-romaji   {{ font-size: {FONT_HINT_ROMAJI}rem; color: {INK_MUTED}; margin-top: 4px; }}

  /* ── study menu heading ── */
  .study-title {{ font-family: 'Noto Serif JP', serif; font-size: {FONT_STUDY_TITLE}rem;
                  font-weight: 600; color: {INK}; margin-bottom: 14px; }}
  .study-title .accent {{ color: {RED}; }}

  /* ── caption / progress chip ── */
  .stCaption, [data-testid="stCaptionContainer"] {{
      font-size: {FONT_DRILL_PROGRESS}rem !important; color: {INK_MUTED} !important;
  }}

  /* ── topbar ── */
  .topbar-logo {{ font-family: 'Noto Serif JP', serif; font-size: {FONT_TOPBAR_LOGO}rem;
                  color: {RED}; font-weight: 700; }}
  .topbar-npc  {{ font-size: {FONT_TOPBAR_BUTTONS}rem; color: {INK_MUTED}; }}

  /* ── stats line ── */
  .stats-line {{ color: {INK_MUTED}; text-align: center; font-size: 0.85rem; margin-top: 6px; }}
  .stats-line .g {{ color: {GREEN}; font-weight: 600; }}
  .stats-line .r {{ color: {RED}; font-weight: 600; }}

  /* ── menu subtitle ── */
  .menu-subtitle {{
      color: {INK_MUTED};
      text-align: center;
      font-size: {FONT_MENU_SUBTITLE}rem;
      margin-bottom: 22px;
      line-height: 1.65;
  }}
</style>
""", unsafe_allow_html=True)

# ─── banner ────────────────────────────────────────────────────────────────────

BANNER_HTML = """
<div class="nihongo-banner">
  <span class="title-jp">日本語ライフ</span>
  <span class="title-en">Nihongo Life</span>
  <span class="subtitle">Japanese Social RPG &mdash; learn by talking</span>
</div>
"""

# ─── text utilities ────────────────────────────────────────────────────────────

def normalize(text: str) -> str:
    return re.sub(r'[\s\-~\u301c\u30fc\uff5e\u00af\u223c]', '', str(text).lower().strip()).lstrip('～')

# ─── load dictionary ───────────────────────────────────────────────────────────

@st.cache_data(show_spinner="Loading Game_Dictionary.xlsx…")
def load_dictionary(path: str):
    if not os.path.exists(path):
        return None, None, None, None, None, None

    xl = pd.ExcelFile(path)

    # ── vocab ──
    df_vocab = xl.parse('Vocab').dropna(subset=['Ro-ma ji'])
    vocab_lookup = {}
    for _, row in df_vocab.iterrows():
        key = normalize(row['Ro-ma ji'])
        if key:
            vocab_lookup[key] = {
                'kana':    str(row['にほんご']).strip(),
                'romaji':  str(row['Ro-ma ji']).strip(),
                'english': str(row['English']).strip(),
            }

    # ── conversations ──
    df_conv = xl.parse('Conversations').dropna(subset=['japanese'])
    npcs = {}
    for _, row in df_conv.iterrows():
        npc_key = str(row.get('npc_japanese', '')).strip()
        if not npc_key:
            continue
        if npc_key not in npcs:
            npcs[npc_key] = {
                'npc_japanese': npc_key,
                'npc_english':  str(row.get('npc_english', npc_key)).strip(),
                'lines': [],
            }
        npcs[npc_key]['lines'].append({
            'line_number':                  int(row.get('line_number', 1)),
            'japanese':                     str(row['japanese']).strip(),
            'romaji_english':               str(row.get('romaji_english', '')).strip(),
            'best_response_japanese':       str(row.get('best_response_japanese', '')).strip(),
            'best_response_romaji_english': str(row.get('best_response_romaji_english', '')).strip(),
        })
    for npc in npcs.values():
        npc['lines'].sort(key=lambda x: x['line_number'])
    npc_list = list(npcs.values())

    # ── fill-blank lines ──
    fill_lines = []
    for _, row in df_conv.iterrows():
        jp1 = str(row.iloc[3]).strip()
        en1 = str(row.iloc[4]).strip()
        if jp1 and jp1 != 'nan':
            fill_lines.append({'sentence': jp1, 'translation': en1})
        jp2 = str(row.iloc[5]).strip()
        en2 = str(row.iloc[6]).strip()
        if jp2 and jp2 != 'nan':
            fill_lines.append({'sentence': jp2, 'translation': en2})

    # ── kana helper ──
    def parse_kana(sheet):
        df = xl.parse(sheet).dropna(subset=['Ro-ma ji'])
        kana_col = next(
            (c for c in df.columns if 'Kana' in c or 'にほんご' in c),
            df.columns[0]
        )
        return [
            {'kana': str(r[kana_col]).strip(), 'romaji': str(r['Ro-ma ji']).strip(),
             '_norm': normalize(str(r['Ro-ma ji']))}
            for _, r in df.iterrows()
        ]

    hira = parse_kana('Hiragana')
    kata = parse_kana('Katagana')

    return vocab_lookup, npc_list, df_vocab, hira, kata, fill_lines

# ─── multiple-choice helpers ──────────────────────────────────────────────────

def build_mc_options(correct_value: str, option_pool: list, n: int = 4):
    pool = [x for x in option_pool if x != correct_value]
    random.shuffle(pool)
    options = [correct_value] + pool[:n - 1]
    while len(options) < n:
        options.append(correct_value)
    random.shuffle(options)
    return options

# ─── session-state initialisation ─────────────────────────────────────────────

def init_state():
    defaults = {
        'screen':           'menu',       # menu | conversation | drill | fill_blank
        'current_npc':      None,
        'line_idx':         0,
        'chat_log':         [],           # list of {'text', 'css_class'}
        'show_romaji':      True,
        'hint_visible':     False,
        # drill state
        'drill_type':       None,         # vocab | hira | kata
        'drill_deck':       [],
        'drill_index':      0,
        'drill_score':      0,
        'drill_feedback':   '',
        'drill_fb_class':   '',
        'drill_mc_options': [],
        'drill_answered':   False,
        'drill_pending_advance': False,
        # fill-blank state
        'fb_lines':         [],
        'fb_index':         0,
        'fb_answer':        '',
        'fb_options':       [],
        'fb_feedback':      '',
        'fb_fb_class':      '',
        'fb_answered':      False,
        # stats (persist across drills for the whole session)
        'stats_correct':    0,
        'stats_wrong':      0,
    }
    for k, v in defaults.items():
        if k not in st.session_state:
            st.session_state[k] = v

init_state()

# ─── load data once ────────────────────────────────────────────────────────────

DICT_PATH = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'Game_Dictionary.xlsx')
if not os.path.exists(DICT_PATH):
    DICT_PATH = 'Game_Dictionary.xlsx'

data = load_dictionary(DICT_PATH)
if data[0] is None:
    st.error("**Game_Dictionary.xlsx not found.**  Put it in the same folder as app.py, then refresh.",
             icon=":material/error:")
    st.stop()

vocab_lookup, npc_list, vocab_df, hira, kata, fill_lines_all = data

# ─── navigation helpers ────────────────────────────────────────────────────────

def go(screen: str):
    st.session_state['screen'] = screen

def go_menu():
    st.session_state['screen']       = 'menu'
    st.session_state['hint_visible'] = False

def start_conversation():
    if not npc_list:
        st.warning("No NPC data found in the Excel file.")
        return
    st.session_state['current_npc']  = random.choice(npc_list)
    st.session_state['line_idx']     = 0
    st.session_state['chat_log']     = []
    st.session_state['hint_visible'] = False
    npc = st.session_state['current_npc']
    append_log(f"── {npc['npc_japanese']}  /  {npc['npc_english']} ──", 'sys-line')
    npc_speak()
    go('conversation')

def npc_speak():
    npc   = st.session_state['current_npc']
    idx   = st.session_state['line_idx']
    lines = npc['lines']
    if idx >= len(lines):
        append_log("— end of conversation —", 'sys-line')
        return
    line = lines[idx]
    append_log(f"{npc['npc_japanese']}:  {line['japanese']}", 'npc-line')
    if st.session_state['show_romaji'] and line['romaji_english']:
        append_log(f"    {line['romaji_english']}", 'romaji-line')

def append_log(text: str, css_class: str):
    st.session_state['chat_log'].append({'text': text, 'css': css_class})

# ─── drill setup helpers ───────────────────────────────────────────────────────

def start_drill(drill_type: str):
    if drill_type == 'vocab':
        deck = vocab_df.to_dict('records')
    elif drill_type == 'hira':
        deck = list(hira)
    else:
        deck = list(kata)
    random.shuffle(deck)
    st.session_state.update({
        'screen':         'drill',
        'drill_type':     drill_type,
        'drill_deck':     deck,
        'drill_index':    0,
        'drill_score':    0,
        'drill_feedback': '',
        'drill_fb_class': '',
        'drill_mc_options': [],
        'drill_answered': False,
        'drill_pending_advance': False,
    })
    _prep_drill_card()

def _drill_label(card, drill_type):
    """Returns (norm_ans, display_ans, prompt, correct_mc_value)."""
    if drill_type == 'vocab':
        kana    = str(card.get('にほんご', '')).strip()
        romaji  = str(card.get('Ro-ma ji', '')).strip()
        english = str(card.get('English', '')).strip()
        prompt  = f"{romaji}   —   {english}"
        return normalize(kana), kana, prompt, kana
    else:
        kana   = card['kana']
        romaji = card['romaji']
        return normalize(kana), kana, romaji, kana

def _prep_drill_card():
    deck  = st.session_state['drill_deck']
    idx   = st.session_state['drill_index']
    dtype = st.session_state['drill_type']
    if idx >= len(deck):
        return
    card = deck[idx]
    _, _, _, correct = _drill_label(card, dtype)
    pool = [_drill_label(c, dtype)[1] for c in deck]
    st.session_state['drill_mc_options'] = build_mc_options(correct, pool)
    st.session_state['drill_answered']   = False
    st.session_state['drill_feedback']   = ''
    st.session_state['drill_fb_class']   = ''
    st.session_state['drill_pending_advance'] = False

def _drill_evaluate(given_display: str):
    deck  = st.session_state['drill_deck']
    idx   = st.session_state['drill_index']
    dtype = st.session_state['drill_type']
    card  = deck[idx]
    _, display_ans, _, _ = _drill_label(card, dtype)
    if given_display == display_ans:
        st.session_state['drill_score']    += 1
        st.session_state['stats_correct']  += 1
        st.session_state['drill_feedback'] = f"Correct  —  {display_ans}"
        st.session_state['drill_fb_class'] = 'correct-fb'
    else:
        st.session_state['stats_wrong']    += 1
        st.session_state['drill_feedback'] = f"Answer:  {display_ans}"
        st.session_state['drill_fb_class'] = 'wrong-fb'
    st.session_state['drill_answered']        = True
    st.session_state['drill_pending_advance'] = True

# ─── fill-blank setup ──────────────────────────────────────────────────────────

def start_fill_blank():
    lines = random.sample(fill_lines_all, len(fill_lines_all))
    st.session_state.update({
        'screen':      'fill_blank',
        'fb_lines':    lines,
        'fb_index':    0,
        'fb_answer':   '',
        'fb_options':  [],
        'fb_feedback': '',
        'fb_fb_class': '',
        'fb_answered': False,
    })
    _prep_fill_card()

def _build_question(sentence: str):
    clean = sentence.strip()
    if len(clean) < 4:
        return None, None
    max_len    = min(4, len(clean) // 2)
    remove_len = random.randint(1, max_len)
    start      = random.randint(0, len(clean) - remove_len)
    removed    = clean[start:start + remove_len]
    if all(c in '！？。、・ ' for c in removed):
        return _build_question(sentence)
    blanked = clean[:start] + '[ ? ]' + clean[start + remove_len:]
    return blanked, removed

def _prep_fill_card():
    lines = st.session_state['fb_lines']
    idx   = st.session_state['fb_index']
    if idx >= len(lines):
        return
    sentence = lines[idx]['sentence']
    q, ans = _build_question(sentence)
    if not q:
        st.session_state['fb_index'] += 1
        _prep_fill_card()
        return
    st.session_state['fb_answer']   = ans
    # Build distractors
    distractors = []
    attempts = 0
    while len(distractors) < 3 and attempts < 50:
        attempts += 1
        rl = random.choice(lines)
        _, wrong = _build_question(rl['sentence'])
        if wrong and wrong != ans and wrong not in distractors:
            distractors.append(wrong)
    options = distractors + [ans]
    random.shuffle(options)
    st.session_state['fb_options']  = options
    st.session_state['fb_answered'] = False
    st.session_state['fb_feedback'] = ''
    st.session_state['fb_fb_class'] = ''
    # store question text and translation for rendering
    st.session_state['fb_question']    = q
    st.session_state['fb_translation'] = lines[idx]['translation']

# ══════════════════════════════════════════════════════════════════════════════
# ── SCREEN: MAIN MENU ────────────────────────────────────────────────────────
# ══════════════════════════════════════════════════════════════════════════════

if st.session_state['screen'] == 'menu':

    st.markdown(BANNER_HTML, unsafe_allow_html=True)
    st.markdown(
        "<div class='menu-subtitle'>Study with Sensei, then go talk to people in town.<br>"
        "Type in Japanese using your IME or paste text.</div>",
        unsafe_allow_html=True
    )

    col1, col2 = st.columns(2)
    with col1:
        if st.button("Study with Sensei", icon=":material/school:",
                     type="primary", use_container_width=True):
            go('study_menu')
            st.rerun()
        if st.button("Fill in the Blank", icon=":material/edit_note:",
                     use_container_width=True):
            if fill_lines_all:
                start_fill_blank()
                st.rerun()
            else:
                st.warning("No fill-blank data found.")
    with col2:
        if st.button("Talk to Someone", icon=":material/forum:",
                     type="primary", use_container_width=True):
            start_conversation()
            st.rerun()

    st.markdown("---")
    st.markdown(
        f"<p class='stats-line'>"
        f"Session &nbsp;&middot;&nbsp; <span class='g'>{st.session_state['stats_correct']} correct</span> "
        f"&nbsp; <span class='r'>{st.session_state['stats_wrong']} missed</span></p>",
        unsafe_allow_html=True
    )

# ══════════════════════════════════════════════════════════════════════════════
# ── SCREEN: STUDY MENU ───────────────────────────────────────────────────────
# ══════════════════════════════════════════════════════════════════════════════

elif st.session_state['screen'] == 'study_menu':

    st.markdown("<div class='study-title'>Sensei &nbsp;<span class='accent'>先生</span></div>",
                unsafe_allow_html=True)

    if st.button("Vocabulary drill", icon=":material/menu_book:", use_container_width=True):
        start_drill('vocab')
        st.rerun()
    if st.button("Hiragana drill", icon=":material/translate:", use_container_width=True):
        start_drill('hira')
        st.rerun()
    if st.button("Katakana drill", icon=":material/translate:", use_container_width=True):
        start_drill('kata')
        st.rerun()

    st.markdown("---")
    if st.button("Back to menu", icon=":material/arrow_back:"):
        go_menu()
        st.rerun()

# ══════════════════════════════════════════════════════════════════════════════
# ── SCREEN: DRILL ─────────────────────────────────────────────────────────────
# ══════════════════════════════════════════════════════════════════════════════

elif st.session_state['screen'] == 'drill':

    deck  = st.session_state['drill_deck']
    idx   = st.session_state['drill_index']
    dtype = st.session_state['drill_type']
    score = st.session_state['drill_score']

    # ── finished? ──
    if idx >= len(deck):
        acc = (score / len(deck) * 100) if deck else 0
        st.success(f"Drill complete.  Score: {score}/{len(deck)}  ({acc:.0f}%)",
                   icon=":material/celebration:")
        if st.button("Back to Sensei", icon=":material/arrow_back:"):
            go('study_menu')
            st.rerun()
        st.stop()

    card  = deck[idx]
    _, _, prompt, _ = _drill_label(card, dtype)

    label_map = {'vocab': 'Vocabulary', 'hira': 'Hiragana', 'kata': 'Katakana'}
    st.markdown(f"<h3>{label_map[dtype]} Drill</h3>", unsafe_allow_html=True)

    # top bar
    top_l, top_r = st.columns([3, 1])
    with top_l:
        st.caption(f"Card {idx + 1} / {len(deck)}  |  Score: {score}")
    with top_r:
        if st.button("Menu", icon=":material/home:", key="drill_menu"):
            go_menu(); st.rerun()

    # prompt — always shows the CURRENT card being tested
    st.markdown(f"<div class='drill-prompt'>{prompt}</div>", unsafe_allow_html=True)

    # feedback shown below the same prompt until Next is clicked
    if st.session_state['drill_feedback']:
        css = st.session_state['drill_fb_class']
        fb  = st.session_state['drill_feedback']
        st.markdown(f"<div class='drill-feedback {css}'>{fb}</div>", unsafe_allow_html=True)

    if not st.session_state['drill_answered']:
        # ── multiple choice ──
        options = st.session_state['drill_mc_options']
        cols = st.columns(2)
        for i, opt in enumerate(options):
            with cols[i % 2]:
                if st.button(opt, key=f"mc_{i}", use_container_width=True):
                    _drill_evaluate(opt)
                    st.rerun()

        # ── typed answer via st.form so Enter key submits natively ──
        st.markdown("**— or type your answer —**")
        with st.form(key=f"drill_form_{idx}", clear_on_submit=True):
            typed = st.text_input("Type answer (Japanese or romaji):", label_visibility="collapsed")
            col_check, col_skip = st.columns([1, 1])
            with col_check:
                check_clicked = st.form_submit_button("Check", icon=":material/check:",
                                                      type="primary", use_container_width=True)
            with col_skip:
                skip_clicked = st.form_submit_button("Skip", icon=":material/skip_next:",
                                                     use_container_width=True)

        if check_clicked and typed.strip():
            _drill_evaluate(typed.strip())
            st.rerun()
        if skip_clicked:
            _, display_ans, _, _ = _drill_label(card, dtype)
            st.session_state['drill_feedback']        = f"Skipped  —  {display_ans}"
            st.session_state['drill_fb_class']        = 'skip-fb'
            st.session_state['drill_answered']        = True
            st.session_state['drill_pending_advance'] = True
            st.rerun()
    else:
        # Next advances the index and loads the new card
        if st.button("Next card", icon=":material/arrow_forward:",
                     type="primary", use_container_width=True):
            if st.session_state['drill_pending_advance']:
                st.session_state['drill_index'] += 1
            _prep_drill_card()
            st.rerun()

# ══════════════════════════════════════════════════════════════════════════════
# ── SCREEN: CONVERSATION ──────────────────────────────────────────────────────
# ══════════════════════════════════════════════════════════════════════════════

elif st.session_state['screen'] == 'conversation':

    npc = st.session_state['current_npc']

    # top bar
    t1, t2, t3, t4 = st.columns([3, 1, 1, 1])
    with t1:
        st.markdown(f"<span class='topbar-logo'>にほんごライフ</span>"
                    f" &nbsp;<span class='topbar-npc'>{npc['npc_japanese']} / {npc['npc_english']}</span>",
                    unsafe_allow_html=True)
    with t2:
        show_r = st.toggle("Romaji", value=st.session_state['show_romaji'], key="romaji_toggle")
        if show_r != st.session_state['show_romaji']:
            st.session_state['show_romaji'] = show_r
            st.rerun()
    with t3:
        if st.button("Hint", icon=":material/lightbulb:"):
            st.session_state['hint_visible'] = not st.session_state['hint_visible']
            st.rerun()
    with t4:
        if st.button("Menu", icon=":material/home:"):
            go_menu(); st.rerun()

    # hint panel
    if st.session_state['hint_visible']:
        lines = npc['lines']
        li    = st.session_state['line_idx']
        if li < len(lines):
            line = lines[li]
            st.markdown(
                f"<div class='hint-box'>"
                f"<div class='hint-label'>Best response:</div>"
                f"<div class='hint-japanese'>{line['best_response_japanese']}</div>"
                f"<div class='hint-romaji'>{line['best_response_romaji_english']}</div>"
                f"</div>",
                unsafe_allow_html=True
            )

    st.markdown("---")

    # ── conversation log rendered as native chat bubbles ──
    # The chat_log still stores the same flat entries; here we walk it and group
    # each NPC line with its following romaji line into one bubble. No game state
    # is changed — this is presentation only.
    entries = st.session_state['chat_log']
    i = 0
    while i < len(entries):
        entry = entries[i]
        css   = entry['css']
        raw   = entry['text']

        if css == 'sys-line':
            label = raw.strip('─— ').strip()
            st.markdown(f"<div class='chat-sys'>{html.escape(label)}</div>", unsafe_allow_html=True)
            i += 1

        elif css == 'npc-line':
            name, _, body = raw.partition(':  ')
            if not body:
                name, body = npc['npc_japanese'], raw
            romaji = None
            if i + 1 < len(entries) and entries[i + 1]['css'] == 'romaji-line':
                romaji = entries[i + 1]['text'].strip()
                i += 1
            with st.chat_message("assistant", avatar=":material/person:"):
                inner = (f"<div class='chat-name'>{html.escape(name.strip())}</div>"
                         f"<div class='chat-jp'>{html.escape(body.strip())}</div>")
                if romaji and st.session_state['show_romaji']:
                    inner += f"<div class='chat-ro'>{html.escape(romaji)}</div>"
                st.markdown(inner, unsafe_allow_html=True)
            i += 1

        elif css == 'player-line':
            _, _, body = raw.partition(':  ')
            body = body or raw
            with st.chat_message("user", avatar=":material/face:"):
                st.markdown(f"<div class='chat-name'>You</div>"
                            f"<div class='chat-jp'>{html.escape(body.strip())}</div>",
                            unsafe_allow_html=True)
            i += 1

        else:  # stray romaji-line (toggle was on at speak time) — already grouped above
            i += 1

    st.markdown("")

    # input row — st.form makes Enter key submit natively
    with st.form(key=f"conv_form_{st.session_state['line_idx']}", clear_on_submit=True):
        user_input = st.text_input(
            "Your reply:",
            placeholder="Type in Japanese…  (IME ok)",
            label_visibility="collapsed"
        )
        col_submit, col_next = st.columns([1, 1])
        with col_submit:
            submit = st.form_submit_button("Send", icon=":material/send:",
                                           type="primary", use_container_width=True)
        with col_next:
            new_npc = st.form_submit_button("New NPC", icon=":material/refresh:",
                                            use_container_width=True)

    if submit and user_input.strip():
        answer = user_input.strip()
        append_log(f"You:  {answer}", 'player-line')
        st.session_state['line_idx'] += 1
        npc_speak()
        st.rerun()

    if new_npc:
        start_conversation()
        st.rerun()

# ══════════════════════════════════════════════════════════════════════════════
# ── SCREEN: FILL-IN-THE-BLANK ─────────────────────────────────────────────────
# ══════════════════════════════════════════════════════════════════════════════

elif st.session_state['screen'] == 'fill_blank':

    lines = st.session_state['fb_lines']
    idx   = st.session_state['fb_index']

    # finished?
    if idx >= len(lines):
        st.success("Fill-in-the-blank practice complete.", icon=":material/celebration:")
        if st.button("Back to menu", icon=":material/home:"):
            go_menu(); st.rerun()
        st.stop()

    st.markdown("<h3>Fill in the blank</h3>", unsafe_allow_html=True)

    top_l, top_r = st.columns([3, 1])
    with top_l:
        st.caption(f"{idx + 1} / {len(lines)}")
    with top_r:
        if st.button("Menu", icon=":material/home:", key="fill_menu"):
            go_menu(); st.rerun()

    q   = st.session_state.get('fb_question', '')
    tr  = st.session_state.get('fb_translation', '')
    ans = st.session_state['fb_answer']

    st.markdown(f"<div class='fill-question'>{html.escape(q)}</div>", unsafe_allow_html=True)
    st.markdown(f"<div class='fill-translate'>{html.escape(tr)}</div>", unsafe_allow_html=True)

    # feedback
    if st.session_state['fb_feedback']:
        css = st.session_state['fb_fb_class']
        fb  = st.session_state['fb_feedback']
        st.markdown(f"<div class='drill-feedback {css}'>{fb}</div>", unsafe_allow_html=True)

    if not st.session_state['fb_answered']:
        options = st.session_state['fb_options']
        cols = st.columns(2)
        for i, opt in enumerate(options):
            with cols[i % 2]:
                if st.button(opt, key=f"fill_mc_{i}", use_container_width=True):
                    if opt == ans:
                        st.session_state['fb_feedback'] = f"Correct  —  {ans}"
                        st.session_state['fb_fb_class'] = 'correct-fb'
                        st.session_state['stats_correct'] += 1
                    else:
                        st.session_state['fb_feedback'] = f"Answer:  {ans}"
                        st.session_state['fb_fb_class'] = 'wrong-fb'
                        st.session_state['stats_wrong'] += 1
                    st.session_state['fb_answered'] = True
                    st.session_state['fb_index']   += 1
                    st.rerun()

        st.markdown("---")
        skip_col, _ = st.columns([1, 3])
        with skip_col:
            if st.button("Skip", icon=":material/skip_next:", use_container_width=True):
                st.session_state['fb_feedback'] = f"Skipped  —  {ans}"
                st.session_state['fb_fb_class'] = 'skip-fb'
                st.session_state['fb_answered'] = True
                st.session_state['fb_index']   += 1
                st.rerun()
    else:
        if st.button("Next question", icon=":material/arrow_forward:",
                     type="primary", use_container_width=True):
            _prep_fill_card()
            st.rerun()
