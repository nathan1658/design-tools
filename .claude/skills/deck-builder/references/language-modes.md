# Language Modes

Three modes. The skill asks once for the **deck** language (Q2) and optionally once for the **notes** language (Q4).

## EN — English only

| Where | Behaviour |
|---|---|
| Slide content | Pure English. Use sentence case for body, title case for headings. |
| Kicker (red small-caps) | English uppercase short labels |
| Footer / header chrome | English uppercase |
| Speaker notes | English (if Q4 = same as deck or Q4 = English) |
| PPTX template | `templates/build_pptx_en.py` |
| Font stack | Helvetica Neue (Swiss) / Playfair + Inter (Magazine) |

Use when the audience is English-only or the venue is international. The default if the user doesn't specify.

## ZH — Chinese only

| Where | Behaviour |
|---|---|
| Slide content | 简体中文 (Simplified). Use 中文 punctuation: `，。「」、` not commas / quotes. |
| Kicker | 中文短标签,no uppercase since CJK has no case |
| Footer / header | 中文 |
| Speaker notes | 中文 (if Q4 = same / Chinese only) |
| PPTX template | `templates/build_pptx_zh.py` |
| Font stack | PingFang SC (Swiss) / Noto Serif SC + Noto Sans SC (Magazine) |

Use when the audience is mainland / HK Chinese-only. Sentence rhythm is **denser** than English — typically each slide has fewer bullet points but each bullet is heavier.

### Content rules for ZH

- Headlines should be 4-12 characters. Never break across two lines via word-wrap; pre-break with `<br>` or two text frames at known wrap points.
- Avoid uppercase Latin runs in the middle of CJK text — they break rhythm.
- Numbers stay as Arabic numerals (e.g. "5 项原则" not "五项原则") — easier scan.
- Use 「」 for quotes, not " or '.
- For technical terms with no clean translation, keep English in parentheses: 非指令性咨询 (non-directive counselling).

## BI — Bilingual (EN primary + 中文 secondary)

| Where | Behaviour |
|---|---|
| Slide content | English line on top, 中文 line below, stacked per element |
| Kicker | `English Label   中文标签` in one line (Latin uppercase + CJK mixed-case) |
| Heading | EN big bold + ZH below in slightly smaller size |
| Body / bullets | EN line + ZH line per bullet |
| Speaker notes | Bilingual (if Q4 = same / bilingual) |
| PPTX template | `templates/build_pptx_bi.py` |
| Font stack | Helvetica Neue + PingFang SC (Swiss) / mixed magazine fonts |

Use when the audience is bilingual (Hong Kong, Taiwan international, Singapore, mainland tech/academia). Crucial for clinical and academic contexts where terminology must be precise in both languages.

### Content rules for BI

- **Translation must be content-equivalent**, not literal. "Walk with them" → 与他们同行 (not 跟他们走路).
- Keep ZH translations **shorter** than the English — CJK is denser per character. Aim for ≤ 1.5× the visual line length of the EN line.
- For untranslatable English terms (proper nouns, brands, acronyms), leave them in English even inside the Chinese line.
- Use the same punctuation rules as ZH-only for the CJK line; the EN line keeps Latin punctuation.

## Notes audience (Q4)

| Q4 answer | Behaviour |
|---|---|
| Same as deck | Notes follow Q2 exactly |
| English only | Notes always EN regardless of Q2 — e.g. an EN-speaking presenter delivering a ZH deck reads English notes |
| Chinese only | Notes always 中文 — typical for a ZH-native presenter delivering an EN deck |
| Bilingual | Both languages stacked per paragraph — useful for rehearsal |

The notes-audience question matters more than people think. A common pattern: the deck is bilingual but the presenter only reads in their stronger language. Don't force them to context-switch on stage.

---

## Switching templates

The 3 PPTX templates share the same skeleton and the same `SPEAKER_NOTES` dict. Only the inline helpers differ:

```python
# build_pptx_en.py
def kicker(s, x, y, w, en, inv=False): ...   # EN-only

# build_pptx_zh.py
def kicker(s, x, y, w, zh, inv=False): ...   # ZH-only, PingFang

# build_pptx_bi.py — uses swisslib helpers directly, both languages
from swisslib import kicker as bi_kicker
```

If the user changes their mind mid-build, copy the new template and re-paste the same slide data — the function signatures are designed to be near-identical.
