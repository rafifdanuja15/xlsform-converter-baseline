"""
docx_parser.py — Generalized Deka Research Questionnaire Parser v2
===================================================================
Perbaikan dari audit:
- Pecah A1/A2/Y1 (awareness multi-sub: TOM, Spontan, Aided, Favorit, Sumber)
- Pecah V/Z (blok usage Fittings/Lem: V1–V5, V4a–V4e, Z1–Z5, Z4a–Z4e)
- Pecah Q4 (BUMO: Q4a merek, Q4b usia, Q4c merek sebelum, Q4c1 alasan, Q4d waktu, Q4e pendorong)
- Pecah MD1 (4 sub-kolom: MD1a diketahui, MD1b P3M, MD1c P1W, MD1d setiap hari)
- Handle matrix Q9b/Q10/Q14c/Q15a/Q15b → format repeat group per atribut
- Handle Qxxb slogan → select_one list_merek
- Handle M1 → matrix media habit (M1a + M1b)
- Handle rating 1-10 (V7, V8, V9, V10, V11, Z7, Z8, Z9, Z10) → integer
- Bersihkan instruksi DP dari label → pindah ke hint
- Deteksi otomatis tabel kuesioner (tidak hardcoded index)
"""

from __future__ import annotations

import json
import re
import sys
from pathlib import Path

import docx
from docx.table import Table, _Cell

# ── Pattern & konstanta ────────────────────────────────────────────────────────

_Q_ID_RE = re.compile(
    r'^('
    r'SEC\d+'
    r'|S\d+[a-zA-Z]?'
    r'|MD\d*[a-zA-Z0-9\-\.]*'
    r'|[A-Z]{1,2}\d+[a-zA-Z0-9\-\.]*'
    r'|[A-Z]{1,2}\d*\.[a-zA-Z0-9]?'
    r'|[VYZF]\d*[a-zA-Z0-9\-\.]*'
    r'|[A-Z]\d*'
    r')$',
    re.IGNORECASE
)

# Marker instruksi → hint bukan label
_HINT_MARKERS = [
    "KARTU BANTU", "TUNJUKKAN", "SPONTAN", "PROBE", "BACAKAN",
    "ROTASIKAN", "INTERVIEWER", "DP:", "NOTE:", "NOTE TO DP",
    "TANYAKAN KEPADA", "TANYAKAN JIKA", "DITANYAKAN JIKA",
    "CATAT USIA", "CATAT AKTUAL", "TRANSFER JAWABAN",
    "JAWABAN SPONTAN",
]

_STOP_WORDS     = {"AKHIRI WAWANCARA", "HENTIKAN WAWANCARA", "STOP", "STOP WAWANCARA"}
_CONTINUE_WORDS = {"LANJUTKAN", "CONTINUE", "CEK KUOTA"}

_NON_SECTION_RE = re.compile(
    r'^(TABEL ISIAN|PANEL KONTROL|KARTU BANTU P|NOTE:|CATATAN DP|DP:|'
    r'\[.*\]|AKHIR DARI|MASUKAN LIST)',
    re.IGNORECASE
)

# Merek fallback minimal — hanya dipakai kalau dokumen tidak punya brand grid
# (Normalnya akan di-override oleh _extract_brand_lists_from_doc saat parse)
_MEREK_PIPA_PVC_DEFAULT = [
    ("1","Alderon"), ("2","Intilon"), ("3","Lesso"), ("4","Maspion"),
    ("5","Power"), ("6","Pralon"), ("7","Rucika"), ("8","Trilliun"),
    ("9","Vinilon"), ("10","Wavin"), ("98","Tidak ada"), ("99","Tidak tahu"),
]
_MEREK_FITTINGS_DEFAULT = [
    ("1","Grest"), ("2","Jaya"), ("3","Power"), ("4","Pralon"),
    ("5","Rucika"), ("6","SCG"), ("98","Tidak ada"), ("99","Tidak tahu"),
]
_MEREK_LEM_DEFAULT = [
    ("1","Asahi"), ("2","Isarplas"), ("3","RUGlue"), ("4","Tangit"),
    ("5","Vinilon"), ("6","Viplas"), ("98","Tidak ada"), ("99","Tidak tahu"),
]

# Runtime — akan diisi oleh _extract_brand_lists_from_doc()
_MEREK_PIPA_PVC: list[tuple] = list(_MEREK_PIPA_PVC_DEFAULT)
_MEREK_FITTINGS: list[tuple] = list(_MEREK_FITTINGS_DEFAULT)
_MEREK_LEM:      list[tuple] = list(_MEREK_LEM_DEFAULT)

# PHOTOCARD choices — akan diisi dari tabel S8c di dokumen
_CHOICES_PRODUK_BANGUNAN: list[tuple] = [
    ("1","Pipa PVC / Pipa plastik"), ("2","Fittings / sambungan Pipa PVC"),
    ("3","Lem Pipa PVC"),
]
_CHOICES_JENIS_PIPA: list[tuple] = [
    ("1","PVC"), ("2","PP-R"), ("4","HDPE"), ("5","MDPE"),
    ("6","PE-RT"), ("7","PVC-O"), ("98","Lainnya"), ("99","Tidak Tahu"),
]

# Skala 1-10
_SKALA_10 = [(str(i), str(i)) for i in range(1, 11)]
# Skala 0-10 (NPS)
_SKALA_11 = [(str(i), str(i)) for i in range(0, 11)]

# Usia range
_USIA_RANGE = [
    ("1","Di bawah 25 tahun"), ("2","25–29 tahun"), ("3","30–34 tahun"),
    ("4","35–39 tahun"), ("5","40–44 tahun"), ("6","45–50 tahun"),
    ("7","Di atas 50 tahun"),
]

# Time range sejak ganti merek
_TIME_RANGE = [
    ("1","Di bawah 6 bulan yang lalu"), ("2","Di bawah 1 tahun yang lalu"),
    ("3","Di bawah 2 tahun yang lalu"), ("4","Di bawah 3 tahun yang lalu"),
    ("5","Lebih dari 3 tahun yang lalu"),
]


# ── Helpers ────────────────────────────────────────────────────────────────────

def _cell_text(cell: _Cell) -> str:
    return "\n".join(p.text for p in cell.paragraphs).strip()


def _detect_routing(text: str) -> str:
    t = text.strip().upper()
    for w in _STOP_WORDS:
        if w in t:
            return "STOP"
    for w in _CONTINUE_WORDS:
        if w in t:
            return "CONTINUE"
    return t if t else ""


def _normalize_route(raw: str) -> str:
    raw = raw.strip().upper().replace("\n", " ").replace("  ", " ")
    mapping = {
        "SA": "SA", "MA": "MA", "OE": "OE",
        "M": "M (OE)", "M (OE)": "M (OE)",
        "SA MA": "SA+MA", "MA OE": "MA+OE",
        "SA MA MA": "SA+MA+MA", "SA SA": "SA",
    }
    return mapping.get(raw, raw)


def _split_hint(text: str) -> tuple[str, str]:
    """Pisahkan teks pertanyaan dari instruksi interviewer."""
    lines = [ln.strip() for ln in text.splitlines() if ln.strip()]
    q_lines, h_lines = [], []
    for ln in lines:
        upper = ln.upper()
        if any(upper.startswith(m) for m in _HINT_MARKERS):
            h_lines.append(ln)
        elif re.match(r'^\[.*\]$', ln):   # instruksi dalam kurung kotak
            h_lines.append(ln)
        else:
            q_lines.append(ln)
    return " ".join(q_lines).strip(), " ".join(h_lines).strip()


def _make_q(q_id, section, subsection, question, hint="",
            route_type="SA", choices=None, skip_logic="",
            is_grid=False, is_header=False, raw_text="") -> dict:
    return {
        "id":          q_id,
        "section":     section,
        "subsection":  subsection,
        "question":    question,
        "hint":        hint,
        "route_type":  route_type,
        "choices":     choices or [],
        "skip_logic":  skip_logic,
        "is_grid":     is_grid,
        "is_header":   is_header,
        "raw_text":    raw_text,
    }


def _choices_from_list(pairs: list[tuple[str, str]]) -> list[dict]:
    return [{"code": code, "label": label, "routing": ""} for code, label in pairs]


def _parse_simple_nested_table(tbl: Table) -> list[dict]:
    """Parse tabel 2-kolom sederhana → choices."""
    choices = []
    nc = len(tbl.columns)
    for row in tbl.rows:
        cells = [c.text.strip() for c in row.cells]
        if nc == 1:
            if cells[0] and not re.match(r'^\[|^ROTASIKAN|^DP:', cells[0]):
                choices.append({"code": "", "label": cells[0], "routing": ""})
        elif nc >= 2:
            # Coba deteksi label vs code
            c0, c1 = cells[0], cells[1] if len(cells) > 1 else ""
            routing = cells[2] if len(cells) > 2 else ""
            # Skip header rows
            if re.match(r'^ROTASIKAN|^\[DP|^KARTU', c0, re.I):
                continue
            if re.match(r'^\d+$', c1.strip()):
                label, code = c0, c1
            elif re.match(r'^\d+$', c0.strip()):
                code, label = c0, c1
            else:
                label, code = c0, c1
            if label or code:
                choices.append({
                    "code":    code.strip(),
                    "label":   label.strip(),
                    "routing": _detect_routing(routing),
                })
    # Dedup
    seen, deduped = set(), []
    for ch in choices:
        key = (ch["code"], ch["label"])
        if key not in seen and (ch["code"] or ch["label"]):
            seen.add(key)
            deduped.append(ch)
    return deduped


def _parse_brand_grid_table(nt: Table) -> dict[str, list[dict]]:
    """
    Parse TABEL ISIAN brand grid (9 col × N rows).
    Header row 0: ['', 'Q1', 'Q2', 'Q3', 'Q4a', 'Q4b', 'Q5', 'Q6a', 'Q6c'] (contoh)
    Header row 1: ['', 'PERNAH (M)', '1 TAHUN (M)', ...] — deskripsi sub
    Data rows  2+: ['Alderon', '1', '1', '1', ...]

    Returns dict: { 'q1': [{code:'1',label:'Alderon'},...], 'q2': [...], ... }
    Merek-kode di kolom brand otomatis dipetakan per pertanyaan.
    """
    if len(nt.rows) < 3:
        return {}

    rows = list(nt.rows)
    header_ids = [c.text.strip() for c in rows[0].cells]
    # Normalisasi ID kolom: 'Q6a' → 'q6a', 'V6a' → 'v6a', dll
    col_ids = [h.lower().replace("-","_").replace(" ","") for h in header_ids]

    result: dict[str, list[dict]] = {cid: [] for cid in col_ids if cid}

    for data_row in rows[2:]:  # skip 2 baris header
        cells = [c.text.strip() for c in data_row.cells]
        brand_label = cells[0]
        if not brand_label or re.match(r'^TT|^DP:|^\[', brand_label, re.I):
            # TT/TA biasanya baris terakhir, tetap include
            if brand_label.upper().startswith("TT"):
                brand_label = "TT/TA"
            else:
                continue

        for col_idx, cid in enumerate(col_ids):
            if not cid or col_idx >= len(cells):
                continue
            code = cells[col_idx].strip()
            if code and re.match(r'^\d+$', code):
                result.setdefault(cid, []).append({
                    "code":    code,
                    "label":   brand_label,
                    "routing": "",
                })

    # Bersihkan entry kosong
    return {k: v for k, v in result.items() if v}


def _extract_brand_lists_from_doc(doc: docx.Document) -> None:
    """
    Ekstrak semua brand list dan choices PHOTOCARD langsung dari dokumen Word.
    Mengisi ulang variabel global _MEREK_PIPA_PVC, _MEREK_FITTINGS, _MEREK_LEM,
    _CHOICES_PRODUK_BANGUNAN, dan _CHOICES_JENIS_PIPA.

    Sumber di dokumen:
    - Brand grid 9-kolom (baris kosong di main table):
        Row 46: Q1/Q2/Q3/.../Q6a/Q6c → Pipa PVC
        Row 194: V1/V2/.../V6a/V6c   → Fittings
        Row 251: Z1/Z2/.../Z6a/Z6c   → Lem
    - S8c nested table 5-kolom → PHOTOCARD produk (S8a/S8b/S8c)
    - Baris kosong setelah S8e, nested table 3-kolom → jenis pipa (S8d/S8e)
    """
    global _MEREK_PIPA_PVC, _MEREK_FITTINGS, _MEREK_LEM
    global _CHOICES_PRODUK_BANGUNAN, _CHOICES_JENIS_PIPA

    def _extract_col0_pairs(nt: Table, skip_rows: int = 2) -> list[tuple]:
        """Dari tabel multi-kolom, ambil (code_col1, label_col0) tiap data row."""
        pairs = []
        for row in list(nt.rows)[skip_rows:]:
            cells = [c.text.strip() for c in row.cells]
            label = cells[0]
            code  = cells[1] if len(cells) > 1 else ""
            if not label:
                continue
            # Skip baris instruksi
            if re.match(r'^(ROTASIKAN|DP:|TT/|Lainnya)', label, re.I) and not code:
                continue
            pairs.append((code, label))
        return [(c, l) for c, l in pairs if c or l]

    for tbl in doc.tables:
        rows = list(tbl.rows)
        for i, row in enumerate(rows):
            cells   = [c.text.strip() for c in row.cells]
            if len(cells) < 2:
                continue
            q_id    = cells[0]
            q_cell  = row.cells[1]

            # ── Brand grid dari baris kosong ──────────────────────────────
            if not q_id:
                for nt in q_cell.tables:
                    if len(nt.columns) < 6 or len(nt.rows) < 3:
                        continue
                    col_headers = [c.text.strip().upper() for c in nt.rows[0].cells]
                    pairs = _extract_col0_pairs(nt, skip_rows=2)
                    if not pairs:
                        continue

                    # Tentukan jenis brand list dari kolom header
                    all_headers = " ".join(col_headers)
                    if "Q1" in col_headers and "Q2" in col_headers:
                        _MEREK_PIPA_PVC[:] = pairs
                    elif "V1" in col_headers and "V2" in col_headers:
                        _MEREK_FITTINGS[:] = pairs
                    elif "Z1" in col_headers and "Z2" in col_headers:
                        _MEREK_LEM[:] = pairs

                    # Cek grid S8d/S8e (3-kolom: '', S8d, S8e)
                    if len(nt.columns) == 3:
                        h = [c.text.strip().upper() for c in nt.rows[0].cells]
                        if "S8D" in h or "S8E" in h:
                            pairs_sde = []
                            for r in list(nt.rows)[1:]:
                                c0 = r.cells[0].text.strip()
                                c1 = r.cells[1].text.strip()
                                if c0 and c1:
                                    pairs_sde.append((c1, c0))
                            if pairs_sde:
                                _CHOICES_JENIS_PIPA[:] = pairs_sde

            # ── S8c nested table → PHOTOCARD produk (S8a/S8b/S8c) ───────
            if q_id.upper() == "S8C":
                for nt in q_cell.tables:
                    if len(nt.columns) < 4 or len(nt.rows) < 3:
                        continue
                    h = [c.text.strip().upper() for c in nt.rows[0].cells]
                    if "S8A" in h or "S8B" in h:
                        pairs_s8 = []
                        for r in list(nt.rows)[1:]:
                            label = r.cells[0].text.strip()
                            code  = r.cells[1].text.strip()
                            if label and code and re.match(r'^\d+$', code):
                                pairs_s8.append((code, label))
                        if pairs_s8:
                            _CHOICES_PRODUK_BANGUNAN[:] = pairs_s8

def _is_screening_table(tbl: Table) -> bool:
    if len(tbl.columns) != 3 or len(tbl.rows) < 2:
        return False
    h = [c.text.strip().upper() for c in tbl.rows[0].cells]
    if h[0] == "NO" and "PERTANYAAN" in h[1] and "ROUTE" in h[2]:
        return True
    r1 = [c.text.strip() for c in tbl.rows[1].cells]
    return bool(_Q_ID_RE.match(r1[0]))


def _is_main_table(tbl: Table) -> bool:
    if len(tbl.columns) != 3 or len(tbl.rows) < 3:
        return False
    for row in tbl.rows[:5]:
        cells = [c.text.strip() for c in row.cells]
        if "KUESIONER UTAMA" in cells[1].upper():
            return True
    return False


def _find_questionnaire_tables(doc: docx.Document) -> tuple[Table | None, Table | None]:
    screening_tbl = main_tbl = None
    for tbl in doc.tables:
        if screening_tbl is None and _is_screening_table(tbl):
            screening_tbl = tbl
        elif main_tbl is None and _is_main_table(tbl):
            main_tbl = tbl
        if screening_tbl and main_tbl:
            break
    return screening_tbl, main_tbl


# ── Special parsers ────────────────────────────────────────────────────────────

def _parse_awareness_block(q_id_prefix: str, cell: _Cell,
                           section: str, subsection: str,
                           merek_list: list[tuple],
                           product_name: str) -> list[dict]:
    """
    Parse blok awareness multi-sub (A1, A2, Y1) yang punya 5–6 sub-pertanyaan:
    TOM (SA), Spontan lain (MA), Aided (MA), Favorit1 (SA), Favorit2 (SA), Sumber tahu (MA)
    """
    raw = _cell_text(cell)
    q_text, hint = _split_hint(raw)

    # Cari sub-pertanyaan dari teks (a=TOM, b=Spontan, c=Aided, d=Fav1, e=Fav2, f=Sumber)
    sub_defs = [
        ("a", "SA",  f"Merek {product_name} yang pertama kali Anda ingat? (TOM)",
                     "SPONTAN – satu jawaban"),
        ("b", "MA",  f"Merek {product_name} lain yang Anda ketahui? (Spontan lainnya)",
                     "SPONTAN – semua yang disebutkan"),
        ("c", "MA",  f"Merek {product_name} mana yang Anda ketahui? (Dibantu)",
                     "TUNJUKKAN KARTU BANTU – semua yang diketahui"),
        ("d", "SA",  f"Merek {product_name} yang paling Anda favoritkan? (Favorit 1)",
                     "Satu merek"),
        ("e", "SA",  f"Merek {product_name} favorit kedua Anda? (Favorit 2)",
                     "Satu merek"),
    ]

    # Cek apakah ada sub-kolom sumber tahu dari nested table header
    has_f = False
    for nt in cell.tables:
        h = [c.text.strip() for c in nt.rows[0].cells] if nt.rows else []
        if any(f'{q_id_prefix}f' in str(h).upper() for _ in [1]):
            has_f = True

    if has_f:
        sub_defs.append(("f", "MA",
            f"Dari mana Anda pertama kali mengetahui merek {product_name}? (Sumber tahu)",
            "BACAKAN – boleh pilih lebih dari satu"))

    # Ambil choices sumber tahu dari nested table jika ada
    sumber_choices = []
    for nt in cell.tables:
        if len(nt.columns) >= 4:  # tabel multi-kolom = tabel sumber tahu
            for row in nt.rows[1:]:  # skip header
                cells = row.cells
                label = cells[0].text.strip()
                code  = cells[1].text.strip() if len(cells) > 1 else ""
                if label and not re.match(r'^[A-Z]\d+[a-z]?$', label) and code:
                    sumber_choices.append({"code": code, "label": label, "routing": ""})
            break

    merek_choices = _choices_from_list(merek_list)
    items = []

    # Ekstrak skip_logic dari raw teks
    skip_matches = re.findall(
        r'(?:TANYAKAN|DITANYAKAN)\s+(?:JIKA|KEPADA)\s+[^\.]{5,80}', raw, re.I
    )
    skip_logic = "; ".join(skip_matches)

    for suffix, route, label, hint_sub in sub_defs:
        full_id = f"{q_id_prefix}{suffix}"
        ch = merek_choices if suffix in ('a','b','c','d','e') else sumber_choices
        items.append(_make_q(
            q_id=full_id, section=section, subsection=subsection,
            question=label, hint=hint_sub, route_type=route,
            choices=ch, skip_logic=skip_logic if suffix == 'a' else "",
            raw_text=raw,
        ))

    return items


def _parse_usage_block(q_id_prefix: str, cell: _Cell,
                       section: str, subsection: str,
                       merek_list: list[tuple],
                       product_name: str) -> list[dict]:
    """
    Parse blok usage V/Z (V1–V5 atau Z1–Z5) + sub-pertanyaan BUMO (V4a–V4e / Z4a–Z4e).
    """
    raw = _cell_text(cell)
    skip_logic = ""
    items = []

    merek_choices = _choices_from_list(merek_list)
    usia_choices  = _choices_from_list(_USIA_RANGE)
    time_choices  = _choices_from_list(_TIME_RANGE)

    # Ambil choices alasan dari nested tables
    alasan_choices: list[dict] = []
    alasan_negatif_choices: list[dict] = []
    for nt in cell.tables:
        ch = _parse_simple_nested_table(nt)
        if not ch:
            continue
        first_label = ch[0].get("label","").lower()
        if "mudah didapat" in first_label or "terjangkau" in first_label:
            alasan_choices = ch
        elif "sulit didapat" in first_label or "mahal" in first_label:
            alasan_negatif_choices = ch

    p = q_id_prefix  # 'v' atau 'z'
    P = p.upper()

    sub_defs = [
        (f"{p}1",   "MA", f"Merek {product_name} apa saja yang pernah Anda gunakan?",
                    "TUNJUKKAN KARTU BANTU", merek_choices),
        (f"{p}1a",  "OE", f"Mengapa Anda menggunakan merek-merek {product_name} tersebut?",
                    "PROBE", alasan_choices),
        (f"{p}2",   "MA", f"Merek {product_name} apa yang Anda gunakan dalam 1 tahun terakhir?",
                    "TUNJUKKAN KARTU BANTU", merek_choices),
        (f"{p}2a",  "OE", f"Mengapa Anda menggunakan merek-merek {product_name} tersebut (1 tahun terakhir)?",
                    "PROBE", alasan_choices),
        (f"{p}3",   "MA", f"Merek {product_name} apa yang Anda gunakan terakhir kali?",
                    "TUNJUKKAN KARTU BANTU", merek_choices),
        (f"{p}3a",  "OE", f"Mengapa Anda menggunakan merek {product_name} tersebut (terakhir kali)?",
                    "PROBE", alasan_choices),
        (f"{p}4a",  "SA", f"Merek {product_name} yang paling sering Anda gunakan saat ini? (BUMO)",
                    "TUNJUKKAN KARTU BANTU – satu merek", merek_choices),
        (f"{p}4b",  "SA", f"Sejak usia berapa pertama kali Anda membeli {product_name} merek tersebut?",
                    "PILIH RANGE USIA", usia_choices),
        (f"{p}4c",  "SA", f"Merek {product_name} apa yang Anda gunakan sebelum merek saat ini?",
                    "TUNJUKKAN KARTU BANTU", merek_choices),
        (f"{p}4c1", "MA", f"Mengapa Anda beralih dari merek sebelumnya ke merek saat ini ({product_name})?",
                    "PROBE – semua alasan", alasan_choices),
        (f"{p}4d",  "SA", f"Kapan pertama kali Anda beralih ke merek {product_name} saat ini?",
                    "PILIH RANGE WAKTU", time_choices),
        (f"{p}4e",  "OE", f"Apa yang mendorong Anda pertama kali mencoba merek {product_name} saat ini?",
                    "SPONTAN", []),
        (f"{p}5",   "SA", f"Merek {product_name} terbaik menurut Anda?",
                    "TUNJUKKAN KARTU BANTU – satu merek", merek_choices),
    ]

    for sub_id, route, label, hint_sub, choices in sub_defs:
        items.append(_make_q(
            q_id=sub_id, section=section, subsection=subsection,
            question=label, hint=hint_sub, route_type=route,
            choices=choices, raw_text=raw,
        ))

    return items


def _parse_q4_block(cell: _Cell, section: str, subsection: str,
                    merek_list: list[tuple]) -> list[dict]:
    """Pecah Q4 (BUMO Pipa PVC) menjadi Q4a–Q4e."""
    raw = _cell_text(cell)
    merek_choices = _choices_from_list(merek_list)
    usia_choices  = _choices_from_list(_USIA_RANGE)
    time_choices  = _choices_from_list(_TIME_RANGE)

    # Ambil choices alasan ganti dari nested table (yang terpanjang)
    alasan_choices: list[dict] = []
    for nt in cell.tables:
        ch = _parse_simple_nested_table(nt)
        if len(ch) > len(alasan_choices):
            alasan_choices = ch

    items = [
        _make_q("q4a",  section, subsection,
                "Merek Pipa PVC utama yang paling sering Anda gunakan saat ini? (BUMO)",
                "TUNJUKKAN KARTU BANTU – satu merek", "SA", merek_choices, raw_text=raw),
        _make_q("q4b",  section, subsection,
                "Sejak usia berapa pertama kali Anda membeli Pipa PVC merek tersebut?",
                "PILIH RANGE USIA", "SA", usia_choices, raw_text=raw),
        _make_q("q4c",  section, subsection,
                "Merek Pipa PVC apa yang Anda gunakan sebelum merek saat ini?",
                "TUNJUKKAN KARTU BANTU", "SA", merek_choices, raw_text=raw),
        _make_q("q4c1", section, subsection,
                "Mengapa Anda beralih dari merek Pipa PVC sebelumnya ke merek saat ini?",
                "PROBE – semua alasan", "MA", alasan_choices, raw_text=raw),
        _make_q("q4d",  section, subsection,
                "Kapan pertama kali Anda beralih ke merek Pipa PVC saat ini?",
                "PILIH RANGE WAKTU", "SA", time_choices, raw_text=raw),
        _make_q("q4e",  section, subsection,
                "Apa yang mendorong Anda pertama kali mencoba merek Pipa PVC saat ini?",
                "SPONTAN – terbuka", "OE", [], raw_text=raw),
    ]
    return items


def _parse_md1_block(cell: _Cell, section: str, subsection: str) -> list[dict]:
    """Pecah MD1 (4 sub-kolom media sosial) → MD1a, MD1b, MD1c, MD1d."""
    raw = _cell_text(cell)
    # Ambil choices dari nested table 5-kolom (header + 4 sub)
    platform_choices: list[dict] = []
    for nt in cell.tables:
        if len(nt.columns) >= 4:
            for row in nt.rows[2:]:  # skip 2 header rows
                cells = row.cells
                label = cells[0].text.strip()
                code  = cells[1].text.strip() if len(cells) > 1 else ""
                if label and not re.match(r'^MD\d', label) and code:
                    platform_choices.append({"code": code, "label": label, "routing": ""})
            break

    sub_defs = [
        ("md1a", "Sosial media yang Anda ketahui?",               "SPONTAN + TUNJUKKAN KARTU"),
        ("md1b", "Sosial media yang Anda akses dalam 3 bulan terakhir?", "P3M"),
        ("md1c", "Sosial media yang Anda akses dalam 1 minggu terakhir?", "P1W"),
        ("md1d", "Sosial media yang Anda akses setiap hari?",     "SETIAP HARI"),
    ]

    return [
        _make_q(sid, section, subsection, label, hint, "MA",
                platform_choices, raw_text=raw)
        for sid, label, hint in sub_defs
    ]


def _parse_matrix_q(q_id: str, cell: _Cell, section: str, subsection: str,
                    merek_list: list[tuple], scale_type: str = "10") -> list[dict]:
    """
    Parse matrix pertanyaan (Q9b, Q10, Q14c, Q15a) → begin_group + per-atribut/merek questions.
    Untuk Q14c/Q15a: per-atribut select_one list_merek
    Untuk Q9b/Q10: per-atribut integer (skala 1-10)
    """
    raw = _cell_text(cell)
    q_text, hint = _split_hint(raw)
    items = []

    atribut_list: list[str] = []
    merek_choices = _choices_from_list(merek_list) if merek_list else []

    # Ambil daftar atribut dari nested table
    for nt in cell.tables:
        rows = list(nt.rows)
        if not rows:
            continue
        nc = len(nt.columns)
        if nc >= 4:  # matrix banyak kolom = tabel atribut vs merek
            for row in rows[1:]:  # skip header
                atribut = row.cells[0].text.strip()
                if atribut and not re.match(r'^\[|^ROTASIKAN|^DP:', atribut, re.I):
                    atribut_list.append(atribut)
        elif nc == 2:  # tabel atribut dua kolom
            for row in rows[1:]:
                atribut = row.cells[0].text.strip()
                if atribut and not re.match(r'^\[|^ROTASIKAN', atribut, re.I):
                    atribut_list.append(atribut)

    if not atribut_list:
        # Fallback: buat satu field saja
        return [_make_q(q_id, section, subsection, q_text, hint,
                        "", [], raw_text=raw)]

    # begin_group
    grp_id = f"grp_{q_id.lower()}"
    items.append(_make_q(grp_id, section, subsection,
                         q_text, hint, "begin_group", [], raw_text=raw))

    skala_choices = _choices_from_list(_SKALA_10 if scale_type == "10" else _SKALA_11)

    for i, atribut in enumerate(atribut_list, 1):
        safe_attr = re.sub(r'[^a-z0-9]', '_', atribut.lower())[:25].strip('_')
        sub_id = f"{q_id.lower()}_{i:02d}"
        if merek_list and q_id.upper() in ("Q14C", "Q15A"):
            # Matrix atribut vs merek → select_one list_merek per atribut
            items.append(_make_q(
                sub_id, section, subsection,
                question=f"{atribut} — merek mana yang paling sesuai?",
                hint=atribut, route_type="SA",
                choices=merek_choices, raw_text=atribut,
            ))
        else:
            # Rating skala 1-10 per atribut
            items.append(_make_q(
                sub_id, section, subsection,
                question=atribut, hint=hint,
                route_type="SA", choices=skala_choices, raw_text=atribut,
            ))

    items.append(_make_q(f"{grp_id}_end", section, subsection,
                         "", "", "end_group", [], raw_text=""))
    return items


def _parse_q14a_block(q_id: str, cell: _Cell,
                      section: str, subsection: str) -> list[dict]:
    """Q14a: per-warna pilih merek. Q14b: per-bentuk logo pilih merek."""
    raw = _cell_text(cell)
    q_text, hint = _split_hint(raw)
    merek_choices = _choices_from_list(_MEREK_PIPA_PVC)
    items = []

    atribut_list = []
    for nt in cell.tables:
        for row in nt.rows[1:]:  # skip header
            val = row.cells[0].text.strip()
            if val and not re.match(r'^ROTASIKAN', val, re.I):
                atribut_list.append(val)

    if not atribut_list:
        return [_make_q(q_id, section, subsection, q_text, hint, "SA",
                        merek_choices, raw_text=raw)]

    items.append(_make_q(f"grp_{q_id.lower()}", section, subsection,
                         q_text, hint, "begin_group", [], raw_text=raw))
    for i, attr in enumerate(atribut_list, 1):
        items.append(_make_q(
            f"{q_id.lower()}_{i:02d}", section, subsection,
            f"{q_text} — {attr}", attr, "SA", merek_choices, raw_text=attr,
        ))
    items.append(_make_q(f"grp_{q_id.lower()}_end", section, subsection,
                         "", "", "end_group", [], raw_text=""))
    return items


def _parse_q15b_block(cell: _Cell, section: str, subsection: str) -> list[dict]:
    """Q15b: ranking 10 merek PVC dari tertua ke termuda → ranking integer per merek."""
    raw = _cell_text(cell)
    q_text, hint = _split_hint(raw)
    merek_choices = _choices_from_list(_MEREK_PIPA_PVC[:10])  # tanpa TT/TA

    items = [
        _make_q("grp_q15b", section, subsection,
                "Urutkan merek Pipa PVC dari yang paling tua sampai paling baru",
                hint, "begin_group", [], raw_text=raw)
    ]
    for code, label in _MEREK_PIPA_PVC[:10]:
        items.append(_make_q(
            f"q15b_{code}", section, subsection,
            f"Peringkat ke berapa merek {label}? (1=tertua, 10=termuda)",
            "Masukkan angka 1–10", "integer", [], raw_text=label,
        ))
    items.append(_make_q("grp_q15b_end", section, subsection,
                         "", "", "end_group", [], raw_text=""))
    return items


def _parse_slogan_q(q_id: str, cell: _Cell, section: str, subsection: str,
                    merek_list: list[tuple]) -> list[dict]:
    """Qxxb 'Untuk merek apa slogan tersebut?' → select_one list_merek."""
    raw = _cell_text(cell)
    q_text, hint = _split_hint(raw)
    if not q_text or "untuk merek apa" not in q_text.lower():
        q_text = "Untuk merek apa slogan tersebut?"
    merek_choices = _choices_from_list(merek_list)
    return [_make_q(q_id, section, subsection, q_text, hint, "SA",
                    merek_choices, raw_text=raw)]


def _parse_m1_block(cell: _Cell, section: str, subsection: str) -> list[dict]:
    """
    M1: matrix media habit.
    M1a: pernah melakukan (MA) per kategori media
    M1b: frekuensi (SA skala frekuensi) per kategori media
    """
    raw = _cell_text(cell)
    q_text, hint = _split_hint(raw)

    media_list: list[tuple] = []
    freq_choices: list[dict] = []

    for nt in cell.tables:
        if len(nt.columns) >= 8:
            rows = list(nt.rows)
            # Header baris 2 = frekuensi labels
            if len(rows) > 1:
                freq_labels = [c.text.strip() for c in rows[1].cells[3:]]
                freq_choices = [
                    {"code": str(i+1), "label": lbl, "routing": ""}
                    for i, lbl in enumerate(freq_labels) if lbl
                ]
            # Data baris
            for row in rows[2:]:
                cells = row.cells
                media_label = cells[0].text.strip()
                code = cells[2].text.strip()  # M1a code
                if media_label and not re.match(r'^ROTASIKAN', media_label, re.I):
                    media_list.append((code or str(len(media_list)+1), media_label))
            break

    if not media_list:
        return [_make_q("m1", section, subsection, q_text, hint,
                        "MA", [], raw_text=raw)]

    items = [
        _make_q("grp_m1", section, subsection, q_text, hint,
                "begin_group", [], raw_text=raw)
    ]

    # M1a: select_multiple – kegiatan yang pernah dilakukan
    m1a_choices = _choices_from_list(media_list)
    items.append(_make_q("m1a", section, subsection,
                         "Kegiatan media apa saja yang pernah Anda lakukan?",
                         "MA – pilih semua yang berlaku", "MA", m1a_choices, raw_text=raw))

    # M1b: per-media yang dipilih di M1a → frekuensi
    for code, media_label in media_list:
        safe = re.sub(r'[^a-z0-9]', '_', media_label.lower())[:20].strip('_')
        items.append(_make_q(
            f"m1b_{safe}", section, subsection,
            f"Seberapa sering Anda {media_label.lower()}?",
            "PILIH SATU FREKUENSI", "SA",
            freq_choices,
            skip_logic=f"TANYAKAN JIKA m1a TERKODE {code}",
            raw_text=media_label,
        ))

    items.append(_make_q("grp_m1_end", section, subsection,
                         "", "", "end_group", [], raw_text=""))
    return items


def _parse_rating_q(q_id: str, cell: _Cell, section: str, subsection: str,
                    scale_size: int = 10) -> list[dict]:
    """Rating pertanyaan (skala 1-10 atau NPS 0-10) → select_one."""
    raw = _cell_text(cell)
    q_text, hint = _split_hint(raw)
    skip_matches = re.findall(
        r'(?:TANYAKAN|DITANYAKAN)\s+(?:JIKA|KEPADA)\s+[^\.]{5,80}', raw, re.I
    )
    skip_logic = "; ".join(skip_matches)
    choices = _choices_from_list(_SKALA_11 if scale_size == 11 else _SKALA_10)
    return [_make_q(q_id, section, subsection, q_text, hint,
                    "SA", choices, skip_logic=skip_logic, raw_text=raw)]


def _parse_brand_statement_matrix(q_id: str, cell: _Cell,
                                   section: str, subsection: str) -> list[dict]:
    """
    Parse Q8a/Q8b/Q8c/Q8d — matrix merek vs pernyataan.
    Struktur NT: baris 0 = ['ROTASIKAN MEREK', 'Alderon', 'Intilon', ...]
                 baris 1+ = ['Pernyataan...', '1', '1', ...]
    Dikonversi ke: begin_group + per-pernyataan select_multiple list_merek
    """
    raw = _cell_text(cell)
    q_text, hint = _split_hint(raw)
    items = []

    merek_list: list[tuple] = []
    stmt_list: list[str] = []

    for nt in cell.tables:
        rows = list(nt.rows)
        if not rows or len(nt.columns) < 8:
            continue
        # Baris 0: header merek
        h = [c.text.strip() for c in rows[0].cells]
        if any(re.match(r'^(ROTASIKAN|Alderon|Intilon|Grest)', hh, re.I) for hh in h):
            for idx, label in enumerate(h[1:], 1):
                if label and not re.match(r'^ROTASIKAN', label, re.I):
                    merek_list.append((str(idx), label))
            # Baris 1+: pernyataan
            for row in rows[1:]:
                stmt = row.cells[0].text.strip()
                if stmt and not re.match(r'^ROTASIKAN|^DP:', stmt, re.I):
                    stmt_list.append(stmt)
            break

    if not merek_list or not stmt_list:
        # Fallback: satu pertanyaan SA list merek
        return [_make_q(q_id, section, subsection, q_text, hint,
                        "SA", _choices_from_list(_MEREK_PIPA_PVC), raw_text=raw)]

    merek_choices = _choices_from_list(merek_list)
    items.append(_make_q(f"grp_{q_id}", section, subsection,
                         q_text, hint, "begin_group", [], raw_text=raw))
    for i, stmt in enumerate(stmt_list, 1):
        safe = re.sub(r'[^a-z0-9]', '_', stmt.lower())[:20].strip('_')
        items.append(_make_q(
            f"{q_id}_{i:02d}", section, subsection,
            stmt, hint, "SA", merek_choices, raw_text=stmt,
        ))
    items.append(_make_q(f"grp_{q_id}_end", section, subsection,
                         "", "", "end_group", [], raw_text=""))
    return items


def _parse_media_matrix_q(q_id: str, cell: _Cell,
                           section: str, subsection: str) -> list[dict]:
    """
    Parse M12/MD8 — matrix per-media dengan skala 1-10.
    Struktur NT: baris 0 = header (label skala), baris 1+ = ['Media label', kategori, 1..10]
    Dikonversi ke: begin_group + per-media integer/select_one skala
    """
    raw = _cell_text(cell)
    q_text, hint = _split_hint(raw)
    skala_choices = _choices_from_list(_SKALA_10)
    items = []

    media_list: list[tuple] = []  # (safe_id, label)

    for nt in cell.tables:
        rows = list(nt.rows)
        if not rows or len(nt.columns) < 10:
            continue
        for row in rows[1:]:  # skip header
            cells_nt = [c.text.strip() for c in row.cells]
            label = cells_nt[0]
            if label and not re.match(r'^ROTASIKAN|^DP:|^$', label, re.I):
                safe = re.sub(r'[^a-z0-9]', '_', label.lower())[:20].strip('_')
                media_list.append((safe, label))
        break

    if not media_list:
        return [_make_q(q_id, section, subsection, q_text, hint,
                        "SA", skala_choices, raw_text=raw)]

    items.append(_make_q(f"grp_{q_id}", section, subsection,
                         q_text, hint, "begin_group", [], raw_text=raw))
    for safe, label in media_list:
        items.append(_make_q(
            f"{q_id}_{safe}", section, subsection,
            f"{label} — {q_text.lower()}", hint,
            "SA", skala_choices, raw_text=label,
        ))
    items.append(_make_q(f"grp_{q_id}_end", section, subsection,
                         "", "", "end_group", [], raw_text=""))
    return items
    """Rating pertanyaan (V7, V8, V9, V10, Z7, Z8, V11, dll) → integer atau select_one."""
    raw = _cell_text(cell)
    q_text, hint = _split_hint(raw)
    skip_matches = re.findall(
        r'(?:TANYAKAN|DITANYAKAN)\s+(?:JIKA|KEPADA)\s+[^\.]{5,80}', raw, re.I
    )
    skip_logic = "; ".join(skip_matches)

    # NPS 0-10 → select_one dengan 11 pilihan
    if scale_size == 11:
        choices = _choices_from_list(_SKALA_11)
        return [_make_q(q_id, section, subsection, q_text, hint,
                        "SA", choices, skip_logic=skip_logic, raw_text=raw)]
    else:
        choices = _choices_from_list(_SKALA_10)
        return [_make_q(q_id, section, subsection, q_text, hint,
                        "SA", choices, skip_logic=skip_logic, raw_text=raw)]


# ── Main row parser ────────────────────────────────────────────────────────────

def _parse_question_row(q_id: str, cell: _Cell, route_raw: str,
                        section: str, subsection: str) -> list[dict]:
    """
    Parse satu baris → bisa menghasilkan 1 atau banyak pertanyaan (sub-pertanyaan).
    """
    raw_text  = _cell_text(cell)
    q_text, hint_text = _split_hint(raw_text)
    route_type = _normalize_route(route_raw)

    q_id_upper = q_id.upper()

    # ── Awareness blocks ──────────────────────────────────────────────────────
    if q_id_upper == "A1":
        return _parse_awareness_block("a1", cell, section, subsection,
                                      _MEREK_PIPA_PVC, "Pipa PVC")
    if q_id_upper == "A2":
        return _parse_awareness_block("a2", cell, section, subsection,
                                      _MEREK_FITTINGS, "Fittings/Sambungan Pipa PVC")
    if q_id_upper == "Y1":
        return _parse_awareness_block("y1", cell, section, subsection,
                                      _MEREK_LEM, "Lem Pipa PVC")

    # ── Usage blocks (V/Z) ───────────────────────────────────────────────────
    if q_id_upper == "V":
        return _parse_usage_block("v", cell, section, subsection,
                                  _MEREK_FITTINGS, "Fittings/Sambungan Pipa PVC")
    if q_id_upper == "Z":
        return _parse_usage_block("z", cell, section, subsection,
                                  _MEREK_LEM, "Lem Pipa PVC")

    # ── Q4 BUMO block ─────────────────────────────────────────────────────────
    if q_id_upper == "Q4":
        return _parse_q4_block(cell, section, subsection, _MEREK_PIPA_PVC)

    # ── MD1 block ─────────────────────────────────────────────────────────────
    if q_id_upper == "MD1":
        return _parse_md1_block(cell, section, subsection)

    # ── Matrix pertanyaan ──────────────────────────────────────────────────────
    if q_id_upper in ("Q9B", "Q9b"):
        return _parse_matrix_q("Q9b", cell, section, subsection, [], "10")
    if q_id_upper == "Q10":
        return _parse_matrix_q("Q10", cell, section, subsection, [], "10")
    if q_id_upper in ("Q14C", "Q14c"):
        return _parse_matrix_q("Q14c", cell, section, subsection, _MEREK_PIPA_PVC, "10")
    if q_id_upper in ("Q15A", "Q15a"):
        return _parse_matrix_q("Q15a", cell, section, subsection, _MEREK_PIPA_PVC, "10")

    # ── Q14a, Q14b (warna/bentuk logo per merek) ──────────────────────────────
    if q_id_upper in ("Q14A", "Q14a"):
        return _parse_q14a_block("Q14a", cell, section, subsection)
    if q_id_upper in ("Q14B", "Q14b"):
        return _parse_q14a_block("Q14b", cell, section, subsection)

    # ── Q15b ranking merek ────────────────────────────────────────────────────
    if q_id_upper in ("Q15B", "Q15b"):
        return _parse_q15b_block(cell, section, subsection)

    # ── Slogan attribution Qxxb / Vxxb / Zxxb ────────────────────────────────
    slogan_match = re.match(r'^([QVZ]\d+[A-Z]?)B$', q_id_upper)
    if slogan_match:
        q_text_lower = q_text.lower()
        if "slogan" in q_text_lower or "untuk merek apa" in q_text_lower:
            merek = _MEREK_FITTINGS if q_id_upper.startswith("V") else (
                    _MEREK_LEM     if q_id_upper.startswith("Z") else _MEREK_PIPA_PVC)
            return _parse_slogan_q(q_id.lower(), cell, section, subsection, merek)

    # ── Q8a/Q8b/Q8c/Q8d — matrix merek (header=merek, baris=pernyataan) ──────
    # NT: 11 kolom, baris 0 = ['ROTASIKAN MEREK', 'Alderon', 'Intilon', ...]
    if q_id_upper in ("Q8A","Q8B","Q8C","Q8D"):
        return _parse_brand_statement_matrix(q_id.lower(), cell, section, subsection)

    # ── E5 — matrix atribut iklan (11-kolom skala per atribut) ───────────────
    if q_id_upper == "E5":
        return _parse_matrix_q("E5", cell, section, subsection, [], "10")

    # ── M12 — matrix media attention (12-kolom, per-media baris) ─────────────
    if q_id_upper == "M12":
        return _parse_media_matrix_q("m12", cell, section, subsection)

    # ── MD8 — matrix social media influence (11-kolom per-platform) ──────────
    if q_id_upper == "MD8":
        return _parse_media_matrix_q("md8", cell, section, subsection)

    # ── MD25 — OE (open-ended, 1x1 empty nested table) ───────────────────────
    if q_id_upper == "MD25":
        q_text2, hint2 = _split_hint(raw_text)
        return [_make_q(q_id.lower(), section, subsection, q_text2, hint2,
                        "OE", [], raw_text=raw_text)]

    # ── MD26a — matrix konten Youtube (11-kolom skala) ───────────────────────
    if q_id_upper == "MD26A":
        return _parse_matrix_q("MD26a", cell, section, subsection, [], "10")
        return _parse_m1_block(cell, section, subsection)

    # ── Rating 1-10 (V7, V8, V9, V10, V11, Z7, Z8, Z9, Z10, Z11c, V13c) ─────
    nps_ids  = {"V10","Z10","MD12","MD19","Q13","Q12A","Q12B"}
    rate_ids = {
        "V7","V8","V9","V11","Z7","Z8","Z9","Z11","V13C","Z11C",
        "Q11","Q16C","Q17C","Q18C","Q19C","Q20C","Q22C","Q23C",
        "E4","E6","E7","F3","F4","V13C","Z11C",
    }
    if q_id_upper in nps_ids:
        return _parse_rating_q(q_id.lower(), cell, section, subsection, 11)
    if q_id_upper in rate_ids:
        return _parse_rating_q(q_id.lower(), cell, section, subsection, 10)

    # ── Auto-detect skala dari nested table ───────────────────────────────────
    # Kalau ada nested table 10+ kolom dengan baris pertama berisi angka 1-10
    # → pasti skala rating
    for nt in cell.tables:
        nc = len(nt.columns)
        if nc < 10:
            continue
        rows_nt = list(nt.rows)
        # Cek baris terakhir (atau baris ke-2) berisi angka berurutan
        check_row = rows_nt[-1] if rows_nt else None
        if check_row:
            vals = [c.text.strip() for c in check_row.cells]
            nums = [v for v in vals if re.match(r'^\d+$', v)]
            if len(nums) >= 8:
                # Baris 0 mungkin label "Sangat tidak..." / "0"
                first_val = rows_nt[0].cells[0].text.strip()
                scale_size = 11 if "0" in [c.text.strip() for c in rows_nt[-1].cells] and nc >= 11 else 10
                return _parse_rating_q(q_id.lower(), cell, section, subsection, scale_size)

    # ── Standard question ─────────────────────────────────────────────────────
    all_choices: list[dict] = []
    for nt in cell.tables:
        # Skip tabel skala yang sudah tidak dihandle di atas
        if len(nt.columns) >= 10:
            continue
        all_choices.extend(_parse_simple_nested_table(nt))

    # Bersihkan choices yang merupakan instruksi DP
    all_choices = [
        c for c in all_choices
        if not re.match(r'^\[DP|^ROTASIKAN|^DP:', c.get("label",""), re.I)
        and not re.match(r'^\[DP|^ROTASIKAN', c.get("code",""), re.I)
    ]

    is_grid = bool(re.search(r'\bROTASIKAN\b', raw_text, re.I))

    skip_matches = re.findall(
        r'(?:TANYAKAN|DITANYAKAN)\s+(?:JIKA|KEPADA)\s+[^\.]{5,80}',
        raw_text, re.I
    )
    skip_logic = "; ".join(skip_matches).strip()

    return [_make_q(
        q_id=q_id, section=section, subsection=subsection,
        question=q_text, hint=hint_text,
        route_type=route_type, choices=all_choices,
        skip_logic=skip_logic, is_grid=is_grid, raw_text=raw_text,
    )]


# ── Table walker ───────────────────────────────────────────────────────────────

def _walk_table(tbl: Table, section_default: str) -> list[dict]:
    items: list[dict] = []
    section    = section_default
    subsection = ""

    # ── Pass 1: kumpulkan semua brand grid dari baris kosong ────────────────
    # Key: frozenset of q_ids → choices mapping
    # Struktur: dict { norm_q_id: [choices] }
    brand_grid_registry: dict[str, list[dict]] = {}

    # Kumpulkan juga S8 PHOTOCARD grid dari tabel screening
    # (S8a/S8b/S8c share satu nested table di row S8c)
    for row in tbl.rows:
        cells   = [c.text.strip() for c in row.cells]
        q_id    = cells[0]
        q_cell  = row.cells[1]

        # Row bukan pertanyaan (id kosong) tapi punya nested table
        if not q_id:
            for nt in q_cell.tables:
                if len(nt.columns) < 6 or len(nt.rows) < 3:
                    continue
                grid_data = _parse_brand_grid_table(nt)
                brand_grid_registry.update(grid_data)

        # Row pertanyaan yang punya nested table S8a/S8b/S8c (multi-kolom)
        if q_id:
            for nt in q_cell.tables:
                if len(nt.columns) >= 4 and len(nt.rows) >= 2:
                    # Cek apakah header berisi S8a/S8b/S8c atau xxx-pertanyaan lain
                    h0 = [c.text.strip().lower() for c in nt.rows[0].cells]
                    if any(re.match(r'^s8[abc]$', h) for h in h0):
                        grid_data = _parse_brand_grid_table(nt)
                        brand_grid_registry.update(grid_data)

    # ── Pass 2: parse pertanyaan dan inject choices dari registry ───────────
    for row in tbl.rows:
        cells  = [c.text.strip() for c in row.cells]
        q_id   = cells[0]
        route  = cells[2] if len(cells) > 2 else ""
        raw_q  = _cell_text(row.cells[1])

        if not q_id and not raw_q:
            continue

        if not q_id:
            text_up = raw_q.strip()
            if not text_up or _NON_SECTION_RE.match(text_up):
                continue
            if len(text_up) < 100:
                if text_up.upper() in ("SCREENING", "KUESIONER UTAMA"):
                    section    = text_up
                    subsection = ""
                else:
                    subsection = text_up
                items.append(_make_q(
                    "", section, subsection, text_up, "",
                    "info", [], is_header=True, raw_text=text_up,
                ))
            continue

        if not _Q_ID_RE.match(q_id):
            continue

        parsed = _parse_question_row(q_id, row.cells[1], route, section, subsection)

        # Inject choices dari brand grid registry jika belum ada
        for q in parsed:
            if not q.get("choices"):
                qid_norm = q["id"].lower().replace("-","_")
                # Coba juga tanpa normalisasi hyphen (Q6b-1 → q6b-1)
                qid_hyp  = q["id"].lower()
                chosen = (brand_grid_registry.get(qid_norm)
                          or brand_grid_registry.get(qid_hyp)
                          or brand_grid_registry.get(qid_norm.rstrip("_1").rstrip("_"))
                          or [])
                if chosen:
                    q["choices"] = chosen

            # Q6b-1 / V6b-1 / Z6b-1 → consideration set, pakai merek yang sama
            # dengan Q6a / V6a / Z6a (tidak masuk brand grid karena kolom berbeda)
            qid_up = q["id"].upper()
            if not q.get("choices"):
                if re.match(r'^Q6B-?1$', qid_up):
                    q["choices"] = _choices_from_list(_MEREK_PIPA_PVC)
                elif re.match(r'^V6B-?1$', qid_up):
                    q["choices"] = _choices_from_list(_MEREK_FITTINGS)
                elif re.match(r'^Z6B-?1$', qid_up):
                    q["choices"] = _choices_from_list(_MEREK_LEM)
            if q["id"].lower() in ("s8a","s8b","s8c"):
                if not q.get("choices"):
                    q["choices"] = _choices_from_list(_CHOICES_PRODUK_BANGUNAN)

            # S8d, S8e → jenis pipa plastik
            if q["id"].lower() in ("s8d","s8e"):
                if not q.get("choices"):
                    q["choices"] = _choices_from_list(_CHOICES_JENIS_PIPA)

            # E2, MD24 → 'MASUKAN LIST BRAND PIPA PVC' → list merek pipa
            if not q.get("choices") and re.search(
                r'MASUKAN LIST BRAND|LIST BRAND PIPA', q.get("raw_text",""), re.I
            ):
                q["choices"] = _choices_from_list(_MEREK_PIPA_PVC)

            # P7b → merek pipa SA (disebutkan di instruksi DP)
            if q["id"].lower() == "p7b" and not q.get("choices"):
                q["choices"] = _choices_from_list(_MEREK_PIPA_PVC)

            # E3a, E3b, E3c — 1x1 empty nested table = open-ended
            if q["id"].lower() in ("e3a","e3b","e3c"):
                q["choices"]    = []
                q["route_type"] = "OE"

            # E4, E6, E7, F3, F4, M12, MD8 — skala 1-10 tanpa choices
            # (sudah dihandle di _parse_rating_q via standard path, tapi jaga-jaga)
            if q["id"].lower() in ("e4","e6","e7","f3","f4") and not q.get("choices"):
                q["choices"]    = _choices_from_list(_SKALA_10)
                q["route_type"] = "SA"

        items.extend(parsed)

    return items


# ── Public API ─────────────────────────────────────────────────────────────────

def parse_questionnaire(docx_path: str) -> list[dict]:
    doc = docx.Document(docx_path)

    # ── Ekstrak brand list & PHOTOCARD choices langsung dari dokumen ──────────
    _extract_brand_lists_from_doc(doc)

    screening_tbl, main_tbl = _find_questionnaire_tables(doc)

    if screening_tbl is None and main_tbl is None:
        raise ValueError(
            "Tidak ditemukan tabel kuesioner 3-kolom. "
            "Pastikan file adalah kuesioner Deka Research format tabel Word."
        )

    questions = []
    if screening_tbl:
        questions.extend(_walk_table(screening_tbl, "SCREENING"))
    if main_tbl:
        questions.extend(_walk_table(main_tbl, "KUESIONER UTAMA"))
    return questions


def parse_to_json(docx_path: str, output_path: str | None = None) -> str:
    questions = parse_questionnaire(docx_path)
    q_ids = [q["id"] for q in questions if q["id"] and not q["is_header"]
             and q["route_type"] not in ("begin_group","end_group")]
    result = {
        "_meta": {
            "source":          Path(docx_path).name,
            "total_rows":      len(questions),
            "total_questions": len(q_ids),
            "question_ids":    q_ids,
        },
        "questions": questions,
    }
    js = json.dumps(result, ensure_ascii=False, indent=2)
    if output_path:
        Path(output_path).write_text(js, encoding="utf-8")
    return js


if __name__ == "__main__":
    fpath = sys.argv[1] if len(sys.argv) > 1 else None
    opath = sys.argv[2] if len(sys.argv) > 2 else None
    if not fpath:
        print("Usage: python docx_parser.py <input.docx> [output.json]")
        sys.exit(1)
    parse_to_json(fpath, opath)
    if opath:
        d = json.loads(Path(opath).read_text())
        m = d["_meta"]
        print(f"✓  {m['total_questions']} pertanyaan → {opath}")
        print(f"   First 15 IDs: {m['question_ids'][:15]}")
