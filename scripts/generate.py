#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
WeBook Vocabulary Builder - Generate vocabulary Word documents from WeRead highlights.

Usage:
    python generate.py <book_id> <book_name>

Environment:
    WEREAD_API_KEY - WeRead Agent API key (required)

    Pure local cache approach: translations from translations.json,
    example sentences from example_sentences.json. Missing items are
    exported to <BookName>_missing.json for manual/WorkBuddy supplementation.
    No external LLM API dependency at runtime.
"""

import json, os, sys, random, urllib.request, time

# ============================================================
# Check dependencies
# ============================================================
try:
    from docx import Document
    from docx.shared import Pt, Cm, RGBColor
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.enum.table import WD_TABLE_ALIGNMENT
    from docx.oxml.ns import qn
    from docx.oxml import OxmlElement
except ImportError:
    print("ERROR: python-docx not installed. Run: pip install python-docx")
    sys.exit(1)

try:
    import eng_to_ipa as ipa_engine
except ImportError:
    print("ERROR: eng-to-ipa not installed. Run: pip install eng-to-ipa")
    sys.exit(1)

random.seed(42)

# ============================================================
# Resolve paths (skill assets)
# ============================================================
SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
SKILL_DIR = os.path.dirname(SCRIPT_DIR)
ASSETS_DIR = os.path.join(SKILL_DIR, 'assets')
CMU_CACHE = os.path.join(SKILL_DIR, 'assets', '.cmudict_cache.txt')
EXAMPLES_CACHE_PATH = os.path.join(ASSETS_DIR, 'example_sentences.json')

# ============================================================
# Load frequency data
# ============================================================
FREQ_PATH = os.path.join(ASSETS_DIR, 'freq_50k.txt')
FREQ_RANK = {}
with open(FREQ_PATH, 'r', encoding='utf-8') as f:
    for rank, line in enumerate(f, 1):
        parts = line.strip().split()
        if parts:
            word = parts[0].lower()
            if word not in FREQ_RANK:
                FREQ_RANK[word] = rank

# ============================================================
# Load translations
# ============================================================
TRANS_PATH = os.path.join(ASSETS_DIR, 'translations.json')
with open(TRANS_PATH, 'r', encoding='utf-8') as f:
    TRANSLATIONS = json.load(f)

# ============================================================
# Load example sentences cache
# ============================================================
EXAMPLES_CACHE = {}
if os.path.exists(EXAMPLES_CACHE_PATH):
    with open(EXAMPLES_CACHE_PATH, 'r', encoding='utf-8') as f:
        EXAMPLES_CACHE = json.load(f)
    print(f"  Loaded {len(EXAMPLES_CACHE)} cached example sentences")
else:
    print(f"  No example cache found, will generate via LLM")

# ============================================================
# Load CMU dict (download if needed)
# ============================================================
CMU_DICT = {}
ARPABET_TO_IPA = {
    'AA0': 'ɑ', 'AA1': 'ˈɑ', 'AA2': 'ˌɑ',
    'AE0': 'æ', 'AE1': 'ˈæ', 'AE2': 'ˌæ',
    'AH0': 'ə', 'AH1': 'ˈʌ', 'AH2': 'ˌʌ',
    'AO0': 'ɔ', 'AO1': 'ˈɔ', 'AO2': 'ˌɔ',
    'AW0': 'aʊ', 'AW1': 'ˈaʊ', 'AW2': 'ˌaʊ',
    'AY0': 'aɪ', 'AY1': 'ˈaɪ', 'AY2': 'ˌaɪ',
    'B': 'b', 'CH': 'tʃ', 'D': 'd', 'DH': 'ð',
    'EH0': 'ɛ', 'EH1': 'ˈɛ', 'EH2': 'ˌɛ',
    'ER0': 'ɝ', 'ER1': 'ˈɝ', 'ER2': 'ˌɝ',
    'EY0': 'eɪ', 'EY1': 'ˈeɪ', 'EY2': 'ˌeɪ',
    'F': 'f', 'G': 'ɡ', 'HH': 'h',
    'IH0': 'ɪ', 'IH1': 'ˈɪ', 'IH2': 'ˌɪ',
    'IY0': 'i', 'IY1': 'ˈi', 'IY2': 'ˌi',
    'JH': 'dʒ', 'K': 'k', 'L': 'l', 'M': 'm', 'N': 'n', 'NG': 'ŋ',
    'OW0': 'oʊ', 'OW1': 'ˈoʊ', 'OW2': 'ˌoʊ',
    'OY0': 'ɔɪ', 'OY1': 'ˈɔɪ', 'OY2': 'ˌɔɪ',
    'P': 'p', 'R': 'ɹ', 'S': 's', 'SH': 'ʃ', 'T': 't', 'TH': 'θ',
    'UH0': 'ʊ', 'UH1': 'ˈʊ', 'UH2': 'ˌʊ',
    'UW0': 'u', 'UW1': 'ˈu', 'UW2': 'ˌu',
    'V': 'v', 'W': 'w', 'Y': 'j', 'Z': 'z', 'ZH': 'ʒ',
}

def download_cmu_dict():
    urls = [
        "https://raw.githubusercontent.com/cmusphinx/cmudict/master/cmudict-0.7b",
    ]
    for url in urls:
        try:
            print(f"  Downloading CMU dict from {url[:50]}...")
            req = urllib.request.Request(url, headers={'User-Agent': 'Mozilla/5.0'})
            with urllib.request.urlopen(req, timeout=30) as resp:
                data = resp.read().decode('latin-1')
            with open(CMU_CACHE, 'w', encoding='utf-8') as f:
                f.write(data)
            return data
        except Exception as e:
            print(f"  Failed: {e}")
            continue
    return None

def load_cmu_dict():
    if not os.path.exists(CMU_CACHE):
        data = download_cmu_dict()
        if not data:
            print("  WARNING: Could not download CMU dict, IPA fallback unavailable")
            return
    else:
        with open(CMU_CACHE, 'r', encoding='utf-8') as f:
            data = f.read()
    for line in data.split('\n'):
        line = line.strip()
        if not line or line.startswith(';;;'):
            continue
        parts = line.split()
        if len(parts) < 2:
            continue
        word = parts[0].split('(')[0].lower()
        phones = parts[1:]
        if word not in CMU_DICT:
            CMU_DICT[word] = phones
    print(f"  CMU dict: {len(CMU_DICT)} entries loaded")

# ============================================================
# IPA transcription
# ============================================================
def arpabet_to_ipa(phones):
    result = []
    for p in phones:
        result.append(ARPABET_TO_IPA.get(p, p.lower()))
    return ''.join(result)

def get_phonetics(word):
    lower = word.lower()
    try:
        ipa = ipa_engine.convert(word)
        if ipa and ipa != word and not ipa.endswith('*'):
            return '/' + ipa.strip('/') + '/'
    except:
        pass
    if CMU_DICT and lower in CMU_DICT:
        ipa = arpabet_to_ipa(CMU_DICT[lower])
        if ipa:
            return '/' + ipa + '/'
    # Try base forms for IPA
    for suffix, repl in [('ies', 'y'), ('es', ''), ('s', '')]:
        if lower.endswith(suffix):
            base = lower[:-len(suffix)] + repl
            if CMU_DICT and base in CMU_DICT:
                return '/' + arpabet_to_ipa(CMU_DICT[base]) + '/'
    for sfx, cut in [('ing', 3), ('ed', 2), ('ly', 2)]:
        if lower.endswith(sfx) and len(lower) > cut + 2:
            for cand in [lower[:-cut], lower[:-cut] + 'e']:
                if CMU_DICT and cand in CMU_DICT:
                    return '/' + arpabet_to_ipa(CMU_DICT[cand]) + '/'
    return '—'

# ============================================================
# Local lemmatization and example loading (no external API)
# ============================================================
LEMMA_CACHE_PATH = os.path.join(ASSETS_DIR, 'lemma_cache.json')
LEMMA_CACHE = {}
if os.path.exists(LEMMA_CACHE_PATH):
    with open(LEMMA_CACHE_PATH, 'r', encoding='utf-8') as f:
        LEMMA_CACHE = json.load(f)
    print(f"  Loaded {len(LEMMA_CACHE)} lemma mappings")

def local_lemmatize_and_translate(words):
    """
    Use LEMMA_CACHE for base form mapping, TRANSLATIONS for Chinese.
    Falls back to treating word as its own base form.
    Returns: {original_word: {'base': base_form, 'trans': chinese_translation}}
    """
    results = {}
    for w in words:
        lw = w.lower()
        base = LEMMA_CACHE.get(lw, lw)
        trans = TRANSLATIONS.get(base, TRANSLATIONS.get(lw, '—'))
        results[w] = {'base': base, 'trans': trans}
    return results, 0

def local_get_examples(words, examples_cache):
    """
    Read example sentences from cache only (no API calls).
    Returns: {word: (en_sentence, cn_translation)}
    """
    results = {}
    for w in words:
        lw = w.lower()
        if lw in examples_cache:
            results[lw] = tuple(examples_cache[lw])
    return results

# ============================================================
# Frequency
# ============================================================
def get_freq_info(word):
    rank = FREQ_RANK.get(word.lower(), 0)
    if rank == 0:
        return '—', 3
    elif rank <= 5000:
        return str(rank), 1
    elif rank <= 20000:
        return str(rank), 2
    else:
        return str(rank), 3

# ============================================================
# Word Document helpers
# ============================================================
def set_run_font(run, size, bold=False, color=None, italic=False):
    """Set font to Microsoft YaHei with given size."""
    run.font.name = '微软雅黑'
    run.font.size = Pt(size)
    run.bold = bold
    run.italic = italic
    if color:
        run.font.color.rgb = color
    # Also set East Asian font (required for CJK text in python-docx)
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.find(qn('w:rFonts'))
    if rFonts is None:
        rFonts = OxmlElement('w:rFonts')
        rPr.insert(0, rFonts)
    rFonts.set(qn('w:eastAsia'), '微软雅黑')
    rFonts.set(qn('w:ascii'), '微软雅黑')
    rFonts.set(qn('w:hAnsi'), '微软雅黑')

def set_cell_margins(cell, top=30, bottom=30, left=50, right=50):
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    tcMar = OxmlElement('w:tcMar')
    for side, val in [('top', top), ('bottom', bottom), ('left', left), ('right', right)]:
        node = OxmlElement(f'w:{side}')
        node.set(qn('w:w'), str(val))
        node.set(qn('w:type'), 'dxa')
        tcMar.append(node)
    tcPr.append(tcMar)

def set_cell_spacing(cell, before=0, after=0, line_spacing=1.0):
    for p in cell.paragraphs:
        pf = p.paragraph_format
        pf.space_before = Pt(before)
        pf.space_after = Pt(after)
        pf.line_spacing = line_spacing

# ============================================================
# Fetch bookmarks from WeRead API
# ============================================================
def fetch_bookmarks(book_id, api_key):
    url = "https://i.weread.qq.com/api/agent/gateway"
    body = json.dumps({
        "api_name": "/book/bookmarklist",
        "bookId": book_id,
        "skill_version": "1.0.3"
    }).encode('utf-8')
    req = urllib.request.Request(url, data=body, headers={
        'Authorization': f'Bearer {api_key}',
        'Content-Type': 'application/json'
    })
    with urllib.request.urlopen(req, timeout=30) as resp:
        data = json.loads(resp.read().decode('utf-8'))
    return data.get('updated', [])

# ============================================================
# Generate Word Document
# ============================================================
def create_doc(words_data, book_name, path):
    doc = Document()
    for sec in doc.sections:
        sec.top_margin = Cm(1.0)
        sec.bottom_margin = Cm(0.8)
        sec.left_margin = Cm(1.2)
        sec.right_margin = Cm(1.2)

    # Title
    h = doc.add_heading(book_name, level=0)
    h.alignment = WD_ALIGN_PARAGRAPH.CENTER
    for r in h.runs:
        set_run_font(r, 18)
    h.paragraph_format.space_after = Pt(2)

    sub = doc.add_paragraph()
    sub.alignment = WD_ALIGN_PARAGRAPH.CENTER
    sub.paragraph_format.space_after = Pt(2)
    r = sub.add_run('生词词汇表  |  WeRead 微信读书')
    set_run_font(r, 10, color=RGBColor(100, 100, 100))

    # Stats
    in_freq = sum(1 for w in words_data if w['freq_rank'] > 0)
    stats = doc.add_paragraph()
    stats.alignment = WD_ALIGN_PARAGRAPH.CENTER
    stats.paragraph_format.space_after = Pt(4)
    r = stats.add_run(
        f'总计 {len(words_data)} 个生词  |  '
        f'{in_freq} 个在词频库中  |  '
        f'按词频从高到低排列'
    )
    set_run_font(r, 8, color=RGBColor(80, 80, 80))

    # Table - 6 columns
    tbl = doc.add_table(rows=1, cols=6)
    tbl.style = 'Table Grid'
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = True

    widths = [Cm(0.55), Cm(2.0), Cm(2.4), Cm(1.8), Cm(0.65), Cm(9.8)]
    for row in tbl.rows:
        for i, w in enumerate(widths):
            row.cells[i].width = w

    # Header
    hdrs = ['#', 'Word', '音标', '中文', '词频', '例句 / Example']
    for i, hdr in enumerate(hdrs):
        cell = tbl.rows[0].cells[i]
        cell.text = hdr
        set_cell_margins(cell, top=20, bottom=20, left=35, right=35)
        for p in cell.paragraphs:
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            for rn in p.runs:
                set_run_font(rn, 7, bold=True, color=RGBColor(255, 255, 255))
        shd = OxmlElement('w:shd')
        shd.set(qn('w:fill'), '2B579A')
        shd.set(qn('w:val'), 'clear')
        cell._tc.get_or_add_tcPr().append(shd)

    # Data rows
    for idx, wd in enumerate(words_data):
        row = tbl.add_row()
        for i, w in enumerate(widths):
            row.cells[i].width = w
        c = row.cells

        # #
        c[0].text = str(idx + 1)
        set_cell_margins(c[0], top=10, bottom=10, left=25, right=15)
        set_cell_spacing(c[0], 0, 0, 1.0)
        for p in c[0].paragraphs:
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            for rn in p.runs:
                set_run_font(rn, 6.5, color=RGBColor(130, 130, 130))

        # Word
        c[1].text = wd['word']
        set_cell_margins(c[1], top=10, bottom=10, left=35, right=25)
        set_cell_spacing(c[1], 0, 0, 1.0)
        for p in c[1].paragraphs:
            for rn in p.runs:
                set_run_font(rn, 7.5, bold=True)

        # Phonetics
        c[2].text = wd['phonetics']
        set_cell_margins(c[2], top=10, bottom=10, left=25, right=25)
        set_cell_spacing(c[2], 0, 0, 1.0)
        for p in c[2].paragraphs:
            for rn in p.runs:
                set_run_font(rn, 6.5, color=RGBColor(100, 100, 100))

        # Chinese
        c[3].text = wd['trans']
        set_cell_margins(c[3], top=10, bottom=10, left=35, right=25)
        set_cell_spacing(c[3], 0, 0, 1.0)
        for p in c[3].paragraphs:
            for rn in p.runs:
                set_run_font(rn, 7)

        # Freq rank
        c[4].text = wd['freq_rank_str']
        set_cell_margins(c[4], top=10, bottom=10, left=20, right=15)
        set_cell_spacing(c[4], 0, 0, 1.0)
        for p in c[4].paragraphs:
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            for rn in p.runs:
                set_run_font(rn, 6.5, color=RGBColor(130, 130, 130))

        # Example (EN + CN)
        c[5].text = ''
        set_cell_margins(c[5], top=10, bottom=10, left=35, right=35)
        set_cell_spacing(c[5], 0, 0, 1.0)
        for p in c[5].paragraphs:
            p.clear()
        en_para = c[5].paragraphs[0] if c[5].paragraphs else c[5].add_paragraph()
        en_para.paragraph_format.space_after = Pt(1)
        en_para.paragraph_format.space_before = Pt(0)
        en_run = en_para.add_run(wd.get('example_en', ''))
        set_run_font(en_run, 6.5)
        cn_para = c[5].add_paragraph()
        cn_para.paragraph_format.space_after = Pt(0)
        cn_para.paragraph_format.space_before = Pt(0)
        cn_run = cn_para.add_run(wd.get('example_cn', ''))
        set_run_font(cn_run, 6, color=RGBColor(100, 100, 100))

        # Alternating color
        if idx % 2 == 1:
            for cell in c:
                shd = OxmlElement('w:shd')
                shd.set(qn('w:fill'), 'F5F8FC')
                shd.set(qn('w:val'), 'clear')
                cell._tc.get_or_add_tcPr().append(shd)

    ft = doc.add_paragraph()
    ft.alignment = WD_ALIGN_PARAGRAPH.CENTER
    ft.paragraph_format.space_before = Pt(6)
    r = ft.add_run(f'Generated by WorkBuddy WeBook Vocab Builder  |  {len(words_data)} terms from WeRead')
    set_run_font(r, 7, color=RGBColor(160, 160, 160), italic=True)

    doc.save(path)

# ============================================================
# Main
# ============================================================
def main():
    if len(sys.argv) < 3:
        print("Usage: python generate.py <book_id> <book_name>")
        print('Example: python generate.py CB_3uL7ZR7Xt9HN6sj6sw7Ip6iK "Engineering in Plain Sight"')
        sys.exit(1)

    book_id = sys.argv[1]
    book_name = sys.argv[2]
    api_key = os.environ.get('WEREAD_API_KEY', '')

    if not api_key:
        print("ERROR: WEREAD_API_KEY environment variable not set")
        print("Set it with: export WEREAD_API_KEY=wrk-xxxxxxxx")
        sys.exit(1)

    print(f"\n{'='*60}")
    print(f"WeBook Vocab Builder")
    print(f"Book: {book_name}")
    print(f"ID: {book_id}")
    print(f"{'='*60}")

    # Load CMU dict for IPA fallback
    print("\nLoading resources...")
    print(f"  Frequency list: {len(FREQ_RANK)} words")
    print(f"  Translations: {len(TRANSLATIONS)} entries")
    print(f"  Example cache: {len(EXAMPLES_CACHE)} entries")
    load_cmu_dict()

    # Fetch bookmarks
    print(f"\nFetching highlights from WeRead...")
    bookmarks = fetch_bookmarks(book_id, api_key)
    print(f"  Got {len(bookmarks)} highlights")

    # Extract words
    words = []
    for item in bookmarks:
        w = item.get('markText', '').strip()
        w = w.strip('.,;:!?')
        w = w.strip('\u201c\u201d\u2018\u2019\u0022\u0027')
        if ' ' in w or '-' in w:
            continue
        if w and len(w) > 1 and not w.isdigit():
            words.append(w)

    seen = set()
    unique = []
    for w in words:
        lw = w.lower()
        if lw not in seen:
            seen.add(lw)
            unique.append(w)

    print(f"  {len(unique)} unique words (filtered {len(words) - len(unique)} duplicates)")

    # Step 1: Lemmatize + translate using local caches
    print(f"\nLemmatizing and translating {len(unique)} words...")
    lemma_results, _ = local_lemmatize_and_translate(unique)

    # Step 2: Deduplicate by base form, merge entries
    base_form_map = {}
    for orig_word, info in lemma_results.items():
        base = info['base']
        trans = info['trans']
        if base not in base_form_map:
            base_form_map[base] = {'orig_words': [orig_word], 'trans': trans, 'best_rank': FREQ_RANK.get(base, 99999)}
        else:
            base_form_map[base]['orig_words'].append(orig_word)
            rank = FREQ_RANK.get(base, 99999)
            if rank < base_form_map[base]['best_rank']:
                base_form_map[base]['best_rank'] = rank
                base_form_map[base]['trans'] = trans

    base_forms = list(base_form_map.keys())
    print(f"  After lemmatization: {len(base_forms)} base forms (merged from {len(unique)})")

    # Step 3: Get IPA, frequency for each base form
    print(f"\nProcessing {len(base_forms)} base forms (IPA + frequency)...")
    wdata = []
    missing_ipa = 0
    for base in base_forms:
        trans = base_form_map[base]['trans']
        phon = get_phonetics(base)
        if phon == '—':
            missing_ipa += 1
        freq_str, d = get_freq_info(base)
        rank = FREQ_RANK.get(base, 0)
        wdata.append({
            'word': base,
            'trans': trans,
            'phonetics': phon,
            'freq_rank': rank,
            'freq_rank_str': freq_str,
        })

    # Step 4: Load example sentences from local cache
    print(f"\nLoading example sentences from cache...")
    example_results = local_get_examples(base_forms, EXAMPLES_CACHE)
    cache_hits = len(example_results)
    for wd in wdata:
        base = wd['word']
        if base in example_results:
            wd['example_en'], wd['example_cn'] = example_results[base]
        else:
            wd['example_en'] = f'Example with "{base}".'
            wd['example_cn'] = f'包含"{base}"的例句。'
    print(f"  Cache hits: {cache_hits}/{len(base_forms)}")

    # Sort by frequency
    wdata.sort(key=lambda x: (
        0 if x['freq_rank'] > 0 else 1,
        x['freq_rank'] if x['freq_rank'] > 0 else 99999,
        x['word'].lower()
    ))

    # Generate document
    safe_name = "".join(c for c in book_name if c.isalnum() or c in ' _-').rstrip()
    out_path = os.path.join(os.getcwd(), f'{safe_name}_Vocabulary.docx')
    print(f"\nGenerating Word document: {out_path}")
    create_doc(wdata, book_name, out_path)

    # Report missing items for manual supplementation
    missing_trans = [w['word'] for w in wdata if w['trans'] == '—']
    missing_ex = [w['word'] for w in wdata if w.get('example_en', '').startswith('Example with "')]
    in_freq = sum(1 for w in wdata if w['freq_rank'] > 0)

    if missing_trans or missing_ex:
        missing_path = os.path.join(os.getcwd(), f'{safe_name}_missing.json')
        with open(missing_path, 'w', encoding='utf-8') as f:
            json.dump({
                'book': book_name,
                'bookId': book_id,
                'missing_translations': missing_trans,
                'missing_examples': missing_ex,
            }, f, ensure_ascii=False, indent=2)
        print(f"\n  Missing items exported: {missing_path}")
        print(f"    - Translations missing: {len(missing_trans)}")
        print(f"    - Examples missing: {len(missing_ex)}")

    print(f"\n{'='*60}")
    print(f"Done! {out_path}")
    print(f"  Total base words: {len(wdata)}")
    print(f"  In frequency list: {in_freq}")
    print(f"  Missing IPA: {missing_ipa}")
    print(f"  Missing translations: {len(missing_trans)}")
    print(f"  Missing examples: {len(missing_ex)}")
    print(f"{'='*60}")

if __name__ == '__main__':
    main()
