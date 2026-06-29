# Nihongo Life　にほんごライフ

**A Japanese social RPG that teaches the language by making you talk your way through it.** Study
with Sensei, then go into town and hold conversations with NPCs, typing your replies in Japanese.

**Live demo:** (https://nihongolife.streamlit.app/)   ·   Built with Streamlit · Python · pandas

---

## What it is

A browser-playable language-learning game with three modes, all driven by a single authored content
file (`Game_Dictionary.xlsx`) so the game can grow without touching the code:

- **Talk to someone** — a conversation engine picks an NPC and walks you through a scripted
  dialogue. Toggle romaji on/off, or hit **Hint** to see the best response.
- **Study with Sensei** — multiple-choice + typed-answer drills for **Vocabulary**, **Hiragana**,
  and **Katakana**, with live scoring and lenient answer matching (romaji or kana, punctuation- and
  spacing-insensitive).
- **Fill-in-the-blank** — masks a random span of a real sentence and generates plausible
  distractors from the rest of the corpus.

Session stats (correct/wrong) persist across modes for the whole play session.

## Run it locally

```bash
pip install -r requirements.txt
streamlit run nihongo_app.py     # Game_Dictionary.xlsx must sit beside the script
```

## How it works

| Piece | Approach |
|---|---|
| **Content** | All vocab, conversations, and kana live in `Game_Dictionary.xlsx` (5 sheets), loaded once and cached with `@st.cache_data`. Game design is content-authoring, not code edits. |
| **State** | A single `init_state()` seeds a screen state-machine (`menu → study → drill / conversation / fill_blank`) in `st.session_state`; every screen is one branch. |
| **Answer matching** | A `normalize()` pass strips case, spaces, and the various long-vowel/dash characters (`〜ー～`) so kana and romaji both validate fairly. |
| **Drills** | Distractors are sampled from the live deck, so choices are always real items from the same set. |
| **Look & feel** | A dark "terminal" theme via injected CSS, with every font size exposed as a named constant at the top of the file (carried over when I ported the original tkinter desktop build to Streamlit). |

## Tech

Python · Streamlit · pandas · openpyxl. Single-file app; deployable to Streamlit Community Cloud as-is
(`.devcontainer/` included for Codespaces).

## Notes

All game content is original. No accounts, no API keys, no data collection, the app reads a local
spreadsheet and runs entirely in-session.
