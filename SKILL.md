---
name: steve-chinese-moxie
description: Use when the user asks for “语文默写”, “语文单词默写”, “语文词语默写”, “默写语文”, “默写语文单词”, or “默写语文词语”, or wants user-supplied Chinese vocabulary turned into a printable dictation Word document.
---

# Steve-Chinese-moxie

## Scope

Create vocabulary dictation sheets only. Convert each supplied Chinese word into tone-marked pinyin aligned character-by-character above Tian grids.

**REQUIRED SUB-SKILL:** Use `documents:documents` for DOCX creation and render verification.

## Source integrity

- Use only material explicitly supplied by the user in text or images.
- Never add, infer, rewrite, correct, split, or merge source words.
- Reorder only for the required length-based layout: ordinary words are grouped by Hanzi count, and four-character idioms are placed last. Preserve the supplied relative order inside every same-length group.
- If the user supplies no material, ask them to paste a word list or attach an image, then stop. Do not create an example list.
- Do not display Hanzi answers in the student document.

## Extract input

For pasted text, group ordinary words by Hanzi count before layout, with two-character words before three-character words. Place four-character idioms or fixed phrases in a separate final section. Preserve the supplied relative order inside every same-length group.

For images:

1. Determine whether the image is in normal human reading orientation; rotate it first if needed.
2. Ignore section headings such as “生字词”, “重点词语”, and “词语积累”.
3. Read row by row: left to right within a row, then top to bottom.
4. Extract only visible Chinese words, idioms, and fixed phrases. Ask the user about illegible content instead of guessing.

## Prepare pinyin

- Produce one pinyin syllable for each Hanzi.
- Use tone marks; leave neutral tones unmarked, such as `de` and `po`.
- Separate syllables in the input payload; the generator aligns them to individual grids.
- Preserve the original Hanzi only for validation. The generator does not print answers.

Create a UTF-8 JSON payload:

```json
{
  "items": [
    {"text": "桂花", "pinyin": ["guì", "huā"]},
    {"text": "懂得", "pinyin": ["dǒng", "de"]}
  ]
}
```

## Generate the Word document

1. Resolve the bundled workspace Python runtime through the workspace dependency loader.
2. Run `scripts/create_dictation_doc.py INPUT_JSON OUTPUT_DOCX` with that runtime.
3. Use `assets/template.html` as the visual authority:
   - A4 portrait;
   - no page title or subtitle;
   - top fields for name, class, date, and score;
   - “看拼音写词语” plus exact item count;
   - group ordinary words by Hanzi count before pagination; never mix two-character and three-character words in one row;
   - six columns per row for two-character words;
   - four columns per row for three-character words;
   - three columns per row for four-character idioms or fixed phrases;
   - for other ordinary-word lengths, use the maximum column count that preserves the full grid size;
   - print all ordinary-word length groups first in ascending character count, followed by a separate idiom section;
   - black 15 px pinyin, with 17 px reserved as a print-test fallback;
   - 46 px Tian grids with 2 px gaps between adjacent character grids;
   - red Tian grids with dashed center lines;
   - one pinyin syllable directly above each grid.
4. Use up to 13 compact content rows per page without forcing all content onto one sheet. When more rows are needed, add pages naturally, repeat the information bar and group label, and keep every row and word intact.

## Verify before delivery

Render the DOCX with the canonical renderer required by `documents:documents`. Inspect every page at 100% and confirm:

- exact item count and layout order: two-character words, then three-character words, then four-character idioms;
- stable relative order inside every same-length group;
- one grid per Hanzi and one pinyin syllable per grid;
- no Hanzi answers or extra words;
- no clipping, overlap, broken words, or stray borders;
- no row mixes words with different Hanzi counts;
- printable A4 grouped-column layout with six-column two-character words, four-column three-character words, and three-column idioms when content permits.

Return only the final DOCX unless the user requests another artifact.
