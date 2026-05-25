---
name: webook-vocab-builder
description: |
  This skill extracts vocabulary from WeRead (微信读书) book highlights and generates a compact, frequency-sorted Word document with IPA phonetics, Chinese translations, and bilingual example sentences (EN + CN).
  Use when the user wants to export a vocabulary list, word list, or "单词本" from any WeRead book they have highlighted.
  Trigger keywords: 微信读书单词本, 导出词汇, vocabulary from WeRead, 生词表, 划词导出, word list.
---

# WeBook Vocab Builder

Generate a professional vocabulary Word document from any WeRead book's highlights.

## Prerequisites

Before running, verify:

1. **WEREAD_API_KEY** is set in the environment. If not set, ask the user for their key (format: `wrk-xxxxxxxx`). Guide them:
   ```
   export WEREAD_API_KEY=wrk-xxxxxxxx
   ```

2. **python-docx** and **eng-to-ipa** are installed. If not, install:
   ```bash
   pip install python-docx eng-to-ipa
   ```

## Workflow

### Step 1: Identify the target book

If the user mentions a book name (not a bookId), first use the WeRead API to find its `bookId`:

```bash
curl -s -X POST "https://i.weread.qq.com/api/agent/gateway" \
  -H "Authorization: Bearer $WEREAD_API_KEY" \
  -H "Content-Type: application/json" \
  -d '{"api_name": "/user/notebooks", "count": 50, "skill_version": "1.0.3"}'
```

Parse the response to find the matching `bookId` and book title. If not in the first page, paginate with `lastSort`.

### Step 2: Run the generator

Execute the bundled script with the book ID and book name:

```bash
python scripts/generate.py "<book_id>" "<book_name>"
```

Example:
```bash
python scripts/generate.py "CB_3uL7ZR7Xt9HN6sj6sw7Ip6iK" "Engineering in Plain Sight"
```

The script will:
1. Fetch all highlights from WeRead
2. Extract and deduplicate single-word highlights
3. Filter out multi-word phrases and hyphenated words
4. Add IPA phonetics (via eng-to-ipa with CMU dictionary fallback)
5. Look up Chinese translations from built-in dictionary (`assets/translations.json`)
6. Assign frequency ranking from 50K English word frequency list
7. Look up bilingual example sentences from `assets/example_sentences.json`
8. Export missing translations and examples to `<BookName>_missing.json`
8. Sort by frequency (high-frequency first, low-frequency last)
9. Generate a compact 6-column Word document with **Microsoft YaHei (微软雅黑)** font throughout

### Step 3: Handle missing translations and examples

The script uses two local caches: `assets/translations.json` and `assets/example_sentences.json`. If a new book introduces words not covered by these caches, the script will:

1. Generate the Word document (missing entries show `—` for translations and placeholder sentences for examples)
2. **Export a `<BookName>_missing.json` file** containing two lists:
   - `missing_translations`: words without Chinese translation
   - `missing_examples`: words without real example sentences
3. You can then ask WorkBuddy to generate supplement scripts for these missing items:
   - WorkBuddy will read the `_missing.json` file
   - Generate translations and bilingual example sentences
   - Write a batch merge script (like `_append_batch.py`)
4. Run the merge script to update the caches, then **re-run the generator** to get the final clean document

### Step 4: Deliver the result

After the script completes:
- The Word document is saved to the current working directory as `<BookName>_Vocabulary.docx`
- Open the result with `open_result_view` and deliver with `deliver_attachments`

## Output Format

The generated document has 6 columns:

| # | Word | 音标 | 中文 | 词频 | 例句 / Example |
|---|------|------|------|------|------|
| Sequential number | The word | IPA transcription | Chinese meaning | Frequency rank (1-50000) | EN sentence + CN translation (two lines) |

- Each example cell contains two lines: English sentence (italic, 6.5pt) + Chinese translation (gray, 6pt)
- Example sentences are sourced from a curated dictionary (`EXAMPLE_SENTENCES` in `generate.py`), with fallback to general-purpose templates
- Words sorted by English frequency (most common first)
- Compact layout: small fonts (6.5-7.5pt), tight margins (1.0-1.2cm), line spacing 1.0
- Alternating row colors (light blue for odd rows)
- Blue header row

## How It Works

1. **Word extraction**: Takes each highlight, strips punctuation and quotes, filters out phrases (words containing spaces or hyphens)
2. **IPA**: Primary engine `eng-to-ipa` (PyPI), fallback to CMU Pronouncing Dictionary (auto-downloaded on first use and cached to `assets/.cmudict_cache.txt`)
3. **Frequency**: 50,000-word frequency list from Google Books Ngram / Wikipedia corpus, bundled as `assets/freq_50k.txt`
4. **Translations**: Chinese translation dictionary in `assets/translations.json`. Missing translations are exported to `<BookName>_missing.json` for batch supplementation.
5. **Example sentences**: Bilingual examples in `assets/example_sentences.json`. Missing examples are exported to `<BookName>_missing.json` for batch supplementation. The fallback is a placeholder sentence indicating the gap.

## Adding New Example Sentences and Translations

When the script reports missing items, use WorkBuddy to generate supplements. The workflow:

1. Read the `<BookName>_missing.json` file to see what's missing
2. Ask WorkBuddy to generate translations and example sentences for those words
3. WorkBuddy writes a batch merge script that updates the local caches
4. Run the merge script, then re-run `generate.py` for the final clean document

This is a pure local approach — no external LLM API needed at runtime.

## Troubleshooting

- **No IPA for some words**: Technical or rare words may lack IPA transcription. The cell shows "—". This is expected for ~5-10% of vocabulary.
- **Missing translations or examples**: The script exports a `<BookName>_missing.json` file listing all gaps. WorkBuddy can then generate supplement scripts to fill them — re-run the generator after merging to get clean output.
- **CMU dict download fails**: The script falls back to eng-to-ipa only. IPA coverage drops by ~10% but the document still generates.
