#!/usr/bin/env python3
"""
sistema_revision_v3.py — Sistema offline de revisión de artículos científicos.

Versión 2 (hackathon AI Robotix, Kaggle). Mantiene la arquitectura de v1
(extracción PyPDF2 → hallazgos → recuperación TF-IDF → veredictos por reglas →
citas verificadas → review.json + report.md) y añade:

  - Ingestión recursiva de la carpeta de evidencia: README, data/*,
    supplements/* (excluye el propio paper.pdf si está dentro).
  - Evidencia tabular: CSV (módulo csv) y XLSX/XLS (openpyxl si está
    disponible) convertidos en pasajes por fila con nombre de archivo,
    encabezados legibles y valores — la evidencia clave son las tablas de
    datos del propio artículo.
  - Prioridad a las correcciones de la revista (supplements/ o *correction*):
    si la mejor evidencia viene de una corrección, se dice en el razonamiento
    y una discrepancia de cifras frente a ella pesa hacia «contradicted».
  - Regla de exageración recalibrada: solo se marca si hay solapamiento
    temático claro (palabras de contenido + ancla: gen, SNP, modelo…) y una
    cifra directamente comparable difiere más allá de la tolerancia; una cifra
    corroborada por cualquier valor comparable de la evidencia bloquea el aviso.
  - Números con separador de miles (2,434) interpretados correctamente y
    p-valores (≤0.05 sin unidad) excluidos de las comparaciones.

Versión 3 (pulido 2026-12-08, según las aclaraciones oficiales de los
organizadores en el Discussion de Kaggle):
  - Etiquetas de veredicto OFICIALES y obligatorias en la salida:
    Verified / Contradicted / Cannot be assessed. La detección interna
    sigue distinguiendo 4 casos, pero «exaggerated» (cifra inflada o
    lenguaje absoluto frente a evidencia cautelosa) se emite como
    Contradicted con la marca «overstatement» y el razonamiento explica
    la sobreafirmación; «unsupported» se emite como Cannot be assessed.
  - Capa opcional de verificación con IA: solo se activa si los
    organizadores proporcionan una clave en una variable de entorno
    (GEMINI_API_KEY o AI_ROBOTIX_API_KEY); la clave NUNCA se incrusta en
    el código. Sin clave, el sistema corre 100 % offline y los resultados
    son idénticos. Con clave, la IA actúa solo como segunda opinión sobre
    los hallazgos Contradicted (máx. 10) y nunca cambia un veredicto por
    sí sola; si la llamada falla, se registra y se conservan los
    veredictos offline.

Restricciones: sin internet, sin GPU, solo CPU. Núcleo: biblioteca estándar +
PyPDF2 + scikit-learn (+ openpyxl opcional para XLSX). Determinista.

Uso:
  python3 sistema_revision_v3.py PAPER.pdf EVIDENCE_DIR OUT_DIR
"""

import csv
import io
import json
import os
import re
import sys
import time
import urllib.request
from pathlib import Path

import numpy as np
try:
    from PyPDF2 import PdfReader
except ImportError:  # Kaggle ships pypdf (PyPDF2's successor) instead
    from pypdf import PdfReader
from sklearn.feature_extraction.text import TfidfVectorizer
from sklearn.metrics.pairwise import cosine_similarity

try:
    import openpyxl
except ImportError:  # pragma: no cover
    openpyxl = None

# ----------------------------------------------------------------------------
# Constantes y patrones
# ----------------------------------------------------------------------------

RESULT_VERBS = [
    "showed", "shown", "found", "demonstrated", "increased", "decreased",
    "reduced", "improved", "achieved", "observed", "reported", "resulted",
    "led to", "associated with", "correlated", "outperformed", "detected",
    "identified", "confirmed", "indicated", "revealed", "yielded",
]

STRONG_WORDS = ["proves", "proved", "definitively", "always", "never fails",
                "all patients", "all cases", "every patient", "completely",
                "eliminates", "guarantees", "conclusively", "undoubtedly"]

HEDGE_WORDS = ["may", "might", "suggests", "suggested", "associated",
               "possibly", "potentially", "appears to", "tended to",
               "preliminary", "in some cases", "modest"]

NEGATIONS = ["not", "no ", "never", "did not", "does not", "do not",
             "failed to", "without", "neither", "nor ", "lack of", "absence of"]

# Número con separador de miles (2,434 / 80,660) o decimal con punto (0.78).
# La coma decimal NO se interpreta: en estos textos «1,2» casi siempre es una
# lista (afiliaciones, citas), no un decimal. Los límites (?<!...) / (?![...])
# impiden capturar cifras pegadas a letras (rs689, pathology33, 5Department).
NUM_RE = re.compile(
    r"(?<![A-Za-z0-9.])(\d{1,3}(?:,\d{3})+(?:\.\d+)?|\d+(?:\.\d+)?)"
    r"\s*(%|percent|mg|kg|mmhg|points?|fold)?(?![A-Za-z0-9])",
    re.IGNORECASE)
SENT_SPLIT_RE = re.compile(r"(?<=[.!?])\s+(?=[A-Z0-9])")
ANCHOR_RE = re.compile(r"\b(?:rs\d+|[A-Za-z]{1,6}\d{1,4}[A-Za-z0-9]*|"
                       r"[A-Z]{3,}[A-Z0-9]*)\b")

# Patrones que se eliminan del texto ANTES de extraer cifras: son etiquetas
# estructurales o identificadores, no mediciones comparables.
_NOISE_PATTERNS = [
    r"10\.\d{4,9}/\S+",                       # DOI
    r"\d+(?:\.\d+)?\s*×\s*10\s*[−–-]?\s*\d+",  # 4.6 ×10−5 completo
    r"\b\d+(?:\.\d+)?\s*[eE][−–-]?\d+\b",      # notación 1.2e-3
    r"\b(?:Supplementary\s+)?"
    r"(?:Tables?|Figures?|Fig\.|Panels?|Sections?|Chapters?|"
    r"Vol\.|Volume|pp\.|Pages?|Types?)\s*\d+(?:\.\d+)?",  # «Table 2», «Type 2»…
    r"\b\d{2,3}\s*:\s*\d{1,4}\b",              # volumen:página 360:648
    r"95\s*%\s*(?:CI|confidence)",             # nivel «95% CI», no medición
    r"\(\s*\d+(?:\s*[-–,]\s*\d+)*\s*\)",       # citas «(12)», «(13, 14)»
    r"\[\s*\d+(?:\s*[-–,]\s*\d+)*\s*\]",       # citas «[12]»
]
NUMBER_NOISE_RES = [re.compile(p, re.IGNORECASE) for p in _NOISE_PATTERNS]

# Palabras vacías para el contexto métrico de una cifra
MEASURE_STOPWORDS = {
    "based", "using", "used", "use", "uses", "shown", "found", "study",
    "studies", "group", "groups", "total", "value", "values", "data",
    "result", "results", "analysis", "analyses", "patient", "patients",
    "subject", "subjects", "case", "cases", "per", "with", "from", "were",
    "was", "are", "than", "more", "less", "high", "higher", "lower",
    "increased", "decreased", "reduced", "compared", "respectively",
    "approximately", "about", "over", "under", "between", "among", "within",
    "during", "after", "before", "also", "only", "both", "each", "other",
    "first", "second", "third", "there", "these", "those", "their", "they",
    "the", "and", "for", "that", "this", "been", "have", "its", "our",
    "which", "when", "where", "while", "into", "such", "like", "even",
    "year", "years", "month", "months", "week", "weeks", "day", "days",
}

# Palabras estadísticas genéricas: por sí solas no identifican una métrica
STAT_WORDS = {"median", "mean", "average", "sd", "se", "ci", "range",
              "rate", "ratio", "score"}

SIM_THRESHOLD = 0.10        # similitud combinada mínima para considerar evidencia
CHUNK_TARGET = 500          # tamaño objetivo de cada pasaje de prosa (caracteres)
TOP_K = 5                   # pasajes recuperados por hallazgo
MAX_FINDINGS = 40           # tope de hallazgos por artículo (seguridad de tiempo)
MAX_ROWS_PER_SHEET = 200    # tope de filas por hoja/CSV convertidas en pasajes
MAX_PAIRS_PER_ROW = 14      # tope de pares encabezado:valor por pasaje de fila
MAX_TABLE_PASSAGES_PER_FILE = 900

REL_TOL = 0.12              # tolerancia relativa para dar una cifra por corroborada
EXAG_RATIO = 1.15           # el artículo debe superar la evidencia en >15 %…

# Etiquetas oficiales obligatorias (organizadores, Discussion de Kaggle):
# el JSON de salida usa SOLO estas tres. La detección interna distingue
# además «exaggerated», que se emite como «contradicted» con la marca
# «overstatement» (ver OFFICIAL_VERDICT).
OFFICIAL_VERDICTS = ("verified", "contradicted", "cannot_be_assessed")
OFFICIAL_VERDICT = {
    "supported": "verified",
    "contradicted": "contradicted",
    "unsupported": "cannot_be_assessed",
    "exaggerated": "contradicted",  # sobreafirmación: la afirmación tal
    # como está escrita queda contradicha por la evidencia; el
    # razonamiento conserva el detalle («cifra inflada», «lenguaje absoluto»).
}
AI_API_KEY_VARS = ("GEMINI_API_KEY", "AI_ROBOTIX_API_KEY")
AI_MODEL_VAR = "GEMINI_MODEL"  # modelo por defecto: gemini-2.0-flash
AI_MAX_SECOND_OPINIONS = 10    # solo hallazgos Contradicted, acotado


# ----------------------------------------------------------------------------
# Extracción de texto del artículo
# ----------------------------------------------------------------------------

def extract_pdf_text(path):
    reader = PdfReader(str(path))
    pages = []
    for page in reader.pages:
        try:
            pages.append(page.extract_text() or "")
        except Exception:
            pages.append("")
    return pages


def read_text_file(path):
    return path.read_text(encoding="utf-8", errors="ignore")


# ----------------------------------------------------------------------------
# Hallazgos
# ----------------------------------------------------------------------------

def split_sentences(text):
    text = re.sub(r"\s+", " ", text).strip()
    if not text:
        return []
    return [s.strip() for s in SENT_SPLIT_RE.split(text) if len(s.strip()) > 25]


def looks_like_finding(sentence):
    if extract_numbers(sentence):
        return True
    low = sentence.lower()
    return any(v in low for v in RESULT_VERBS)


def is_junk_finding(sentence):
    """Filtra fragmentos que no son afirmaciones: cabeceras de revista, listas
    de autores/afiliaciones, ejes de figuras, referencias cruzadas."""
    low = sentence.lower()
    if any(x in low for x in ("www.", "©", "downloaded from", "doi.org",
                              "all rights reserved")):
        return True
    if re.search(r"10\.\d{4,9}/", sentence):
        return True  # DOI
    if "*" in sentence or "†" in sentence or "‡" in sentence:
        return True  # notas al pie / marcadores de autor
    words = re.findall(r"[A-Za-z]{2,}", sentence)
    if len(words) < 6:
        return True  # fragmento
    digits = sum(ch.isdigit() for ch in sentence)
    if digits / max(len(sentence), 1) > 0.22:
        return True  # bloque numérico (ejes, tablas pegadas, afiliaciones)
    if len(re.findall(r"\d,\s?\d{1,2}\b", sentence)) >= 2:
        return True  # lista de afiliaciones «1,2,10»
    if re.search(r"(shown|presented|listed)\s+in\s+(table|figure|fig\.)", low):
        return True  # mera referencia cruzada («are shown in Table 1»)
    if "supplementary table" in low and len(words) < 14:
        return True  # fragmento de referencia a suplemento
    pure_num_tokens = 0
    for tok in sentence.split():
        core = tok.strip("()[]{}<>.,;:|")
        if re.fullmatch(r"\d+(?:\.\d+)?%?", core):
            pure_num_tokens += 1
    if pure_num_tokens >= 5:
        return True  # ejes de figura / columnas de números sueltos
    if re.search(r"\b(?:jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)"
                 r"\w*[^.]{0,10}?\b(?:19|20)\d{2}\b", low):
        return True  # cabecera de revista con fecha («20 JUN e 2019 | Vol 570»)
    return False


def extract_findings(paper_text):
    sentences = split_sentences(paper_text)
    candidates, seen = [], set()
    for s in sentences:
        if is_junk_finding(s):
            continue
        if not looks_like_finding(s):
            continue
        key = s.lower()[:80]
        if key in seen:
            continue
        seen.add(key)
        candidates.append(s)
    candidates.sort(key=lambda s: paper_text.find(s[:40]))
    return candidates[:MAX_FINDINGS]


# ----------------------------------------------------------------------------
# Evidencia: ingestión recursiva (prosa, CSV, XLSX) con bandera de corrección
# ----------------------------------------------------------------------------

def is_correction(path):
    parts = [p.lower() for p in path.parts]
    return "supplements" in parts or "correction" in path.name.lower()


def chunk_prose(source_name, text):
    """Trocea prosa en pasajes que son substrings literales de la fuente."""
    text = text.replace("\r\n", "\n")
    sentences = re.split(r"(?<=[.!?])\s+", text)
    chunks, buf = [], ""
    for s in sentences:
        s = s.strip()
        if not s:
            continue
        if len(buf) + len(s) + 1 <= CHUNK_TARGET or not buf:
            buf = (buf + " " + s).strip() if buf else s
        else:
            chunks.append(buf)
            buf = s
    if buf:
        chunks.append(buf)
    norm_source = re.sub(r"\s+", " ", text)
    return [c for c in chunks if re.sub(r"\s+", " ", c) in norm_source]


def humanize(header):
    return re.sub(r"\s+", " ", str(header).replace("_", " ")).strip()


def fmt_value(v):
    if isinstance(v, float):
        return format(v, ".6g")
    return str(v).strip()


def row_passage(source, headers, row, sheet=None):
    pairs = []
    for h, v in zip(headers, row):
        if v is None or (isinstance(v, str) and not v.strip()):
            continue
        pairs.append(f"{h}: {fmt_value(v)}")
        if len(pairs) >= MAX_PAIRS_PER_ROW:
            break
    if not pairs:
        return None
    label = f"{source} [hoja: {sheet}]" if sheet else source
    return f"{label} | " + " | ".join(pairs)


def ingest_csv(path, rel):
    """CSV → pasaje resumen + un pasaje por fila (encabezados legibles)."""
    raw = read_text_file(path)
    try:
        dialect = csv.Sniffer().sniff(raw[:2048], delimiters=",;\t")
    except csv.Error:
        dialect = csv.excel
    rows = [r for r in csv.reader(io.StringIO(raw), dialect)
            if any(str(c).strip() for c in r)]
    if len(rows) < 2:
        return [], "csv sin filas de datos"
    header_cells = rows[0]
    non_numeric = sum(1 for c in header_cells
                      if str(c).strip() and not re.fullmatch(r"[\d.,/%\- ]+", str(c)))
    if non_numeric < max(1, len(header_cells) // 2):
        headers = [f"columna {chr(65 + i) if i < 26 else i + 1}"
                   for i in range(len(header_cells))]
        data_rows = rows
    else:
        headers = [humanize(c) or f"columna {chr(65 + i) if i < 26 else i + 1}"
                   for i, c in enumerate(header_cells)]
        data_rows = rows[1:]
    passages = []
    show_rows = data_rows if len(data_rows) <= 6 else data_rows[:2]
    first = [row_passage(rel, headers, r) for r in show_rows]
    first = [p.split(" | ", 1)[1] for p in first if p]
    summary = (f"{rel} (resumen de tabla) | columnas: {', '.join(headers)} | "
               f"filas de datos: {len(data_rows)}")
    if first:
        summary += " | primeras filas: " + " ; ".join(first)
    passages.append(summary)
    for r in data_rows[:MAX_ROWS_PER_SHEET]:
        p = row_passage(rel, headers, r)
        if p:
            passages.append(p)
    return passages, None


def ingest_xlsx(path, rel):
    """XLSX/XLS → pasaje resumen por hoja + un pasaje por fila (con topes)."""
    if openpyxl is None:
        return [], "openpyxl no disponible"
    try:
        wb = openpyxl.load_workbook(str(path), read_only=True, data_only=True)
    except Exception as exc:  # .xls antiguo u otro formato no soportado
        return [], f"no se pudo abrir ({type(exc).__name__})"
    passages = []
    try:
        for ws in wb.worksheets:
            rows_iter = ws.iter_rows(values_only=True)
            header, n_rows = None, 0
            sheet_rows = []
            for row in rows_iter:
                if row is None or not any(c is not None and str(c).strip()
                                          for c in row):
                    continue
                if header is None:
                    header = [humanize(c) if c is not None
                              else f"columna {chr(65 + i) if i < 26 else i + 1}"
                              for i, c in enumerate(row)]
                    continue
                n_rows += 1
                if len(sheet_rows) < MAX_ROWS_PER_SHEET:
                    sheet_rows.append(row)
            if header is None or n_rows == 0:
                continue
            passages.append(
                f"{rel} [hoja: {ws.title}] (resumen de tabla) | columnas: "
                f"{', '.join(h for h in header if h)} | filas de datos: {n_rows}")
            for r in sheet_rows:
                p = row_passage(rel, header, r, sheet=ws.title)
                if p:
                    passages.append(p)
                if len(passages) >= MAX_TABLE_PASSAGES_PER_FILE:
                    break
            if len(passages) >= MAX_TABLE_PASSAGES_PER_FILE:
                break
    finally:
        wb.close()
    return passages, None


TEXT_SUFFIXES = {".md", ".txt", ".rd"}


def iter_evidence_files(evidence_dir, paper_path):
    """Recorre recursivamente la carpeta de evidencia (orden determinista)."""
    paper_resolved = paper_path.resolve()
    for f in sorted(evidence_dir.rglob("*")):
        if not f.is_file():
            continue
        if f.resolve() == paper_resolved:
            continue  # el propio artículo no es evidencia de sí mismo
        yield f


def ingest_evidence(evidence_dir, paper_path):
    """
    Devuelve (pasajes, corpus_verificacion, omitidos).
    Cada pasaje: {source, text, correction, kind} con kind en {prose, table}.
    El corpus de verificación mapea fuente -> texto normalizado contra el que
    se comprueba que cada cita es substring literal (para tablas, el corpus es
    la propia representación canónica generada: encabezados + valores).
    """
    passages, corpus, skipped = [], {}, []
    for f in iter_evidence_files(evidence_dir, paper_path):
        rel = str(f.relative_to(evidence_dir))
        suffix = f.suffix.lower()
        corr = is_correction(f)
        try:
            if suffix == ".csv":
                texts, err = ingest_csv(f, rel)
                kind = "table"
            elif suffix in (".xlsx", ".xls"):
                texts, err = ingest_xlsx(f, rel)
                kind = "table"
            elif suffix == ".pdf":
                raw = "\n".join(extract_pdf_text(f))
                texts = chunk_prose(rel, raw)
                kind = "prose"
                corpus[rel] = re.sub(r"\s+", " ", raw)
            elif suffix in TEXT_SUFFIXES or suffix == "":
                raw = read_text_file(f)
                texts = chunk_prose(rel, raw)
                kind = "prose"
                corpus[rel] = re.sub(r"\s+", " ", raw)
            else:
                skipped.append(f"{rel} (formato no soportado: {suffix})")
                continue
        except Exception as exc:
            skipped.append(f"{rel} (error: {type(exc).__name__})")
            continue
        if suffix in (".csv", ".xlsx", ".xls"):
            if err:
                skipped.append(f"{rel} ({err})")
                continue
            corpus[rel] = re.sub(r"\s+", " ", "\n".join(texts))
        if not texts:
            skipped.append(f"{rel} (sin contenido aprovechable)")
            continue
        for t in texts:
            passages.append({"source": rel, "text": t,
                             "correction": corr, "kind": kind})
    return passages, corpus, skipped


# ----------------------------------------------------------------------------
# Recuperación TF-IDF (palabras 1-2 + caracteres 3-5) — igual que v1
# ----------------------------------------------------------------------------

class Retriever:
    def __init__(self, passages):
        self.passages = passages
        corpus = [p["text"] for p in passages]
        self.word_vec = TfidfVectorizer(ngram_range=(1, 2), lowercase=True,
                                        sublinear_tf=True)
        self.char_vec = TfidfVectorizer(analyzer="char_wb", ngram_range=(3, 5),
                                        lowercase=True, sublinear_tf=True)
        self.word_mat = self.word_vec.fit_transform(corpus)
        self.char_mat = self.char_vec.fit_transform(corpus)

    def search(self, query, k=TOP_K):
        qw = self.word_vec.transform([query])
        qc = self.char_vec.transform([query])
        sim_w = cosine_similarity(qw, self.word_mat).ravel()
        sim_c = cosine_similarity(qc, self.char_mat).ravel()
        sim = 0.6 * sim_w + 0.4 * sim_c
        idx = np.argsort(-sim)[:k]
        return [(float(sim[i]), self.passages[int(i)]) for i in idx if sim[i] > 0]


# ----------------------------------------------------------------------------
# Números: análisis con separador de miles, grupos de unidad comparables
# ----------------------------------------------------------------------------

def parse_number(raw):
    return float(raw.replace(",", ""))  # la coma solo agrupa miles


def clean_for_numbers(text):
    """Elimina DOI, notación científica y etiquetas estructurales (Table 2,
    360:648…) para que no contaminen las comparaciones de cifras."""
    for rx in NUMBER_NOISE_RES:
        text = rx.sub(" ", text)
    return text


def measure_words(text, start, end):
    """Contexto métrico de una cifra: (conjunto de palabras cercanas, palabra
    principal) — la palabra de contenido más próxima antes de la cifra
    («age» en «median age 45»; «sensitivity» en «sensitivity: 0.70»).
    En pasajes de tabla (segmentos separados por «|») el contexto es solo el
    par «encabezado: valor» al que pertenece la cifra, para que no se cuele
    el encabezado del par anterior."""
    if "|" in text[max(0, start - 80):end + 80]:
        seg_start = text.rfind("|", 0, start) + 1
        seg_end = text.find("|", end)
        if seg_end == -1:
            seg_end = len(text)
        segment = text[seg_start:seg_end]
        rel_start = start - seg_start
        before = re.findall(r"[a-z][a-z\-]{2,}", segment[:rel_start].lower())
        after = re.findall(r"[a-z][a-z\-]{2,}",
                           segment[rel_start + (end - start):][:24].lower())
        words = {w for w in before + after[:1] if w not in MEASURE_STOPWORDS}
        primary = None
        for w in reversed(before):
            if w not in MEASURE_STOPWORDS:
                primary = w
                break
        return words, primary
    before = re.findall(r"[a-z][a-z\-]{2,}", text[max(0, start - 38):start].lower())
    after = re.findall(r"[a-z][a-z\-]{2,}", text[end:end + 24].lower())
    ctx = before[-4:] + after[:2]
    words = {w for w in ctx if w not in MEASURE_STOPWORDS}
    primary = None
    for w in reversed(before):
        if w not in MEASURE_STOPWORDS:
            primary = w
            break
    return words, primary


def extract_numbers(text):
    """
    Lista de dicts {value, group, measure} con cifras comparables:
      - grupo 'pct': porcentajes y proporciones 0-1, normalizados a escala %.
      - grupo 'count': conteos sin unidad (>1).
      - otros grupos por unidad ('fold', 'mg', ...).
    Excluye años sueltos, p-valores (≤0.05 sin unidad) y el ruido estructural
    eliminado por clean_for_numbers (DOI, «Table 2», volumen:página…).
    """
    text = clean_for_numbers(text)
    out = []
    for m in NUM_RE.finditer(text):
        if re.search(r"[ZzTtFf]\s*=\s*$", text[max(0, m.start() - 5):m.start()]):
            continue  # estadístico de contraste (Z=2.44, t=3.1…), no una medición
        try:
            val = parse_number(m.group(1))
        except ValueError:
            continue
        unit = (m.group(2) or "").lower().strip()
        if not unit and 1900 <= val <= 2099 and val == int(val):
            continue  # año suelto
        if not unit and val <= 0.05:
            continue  # p-valor probable
        if unit in ("%", "percent"):
            group, value = "pct", val
        elif not unit and 0 < val <= 1:
            group, value = "pct", val * 100.0  # proporción -> escala %
        elif not unit:
            group, value = "count", val
        else:
            group, value = unit, val
        words, primary = measure_words(text, m.start(), m.end())
        out.append({"value": value, "group": group,
                    "measure": words, "primary": primary})
    return out


def abs_margin(group, ev):
    """Diferencia absoluta mínima para que una discrepancia sea significativa."""
    if group == "pct":
        return 2.0
    if group == "count":
        return 2.0
    if group == "fold":
        return 0.3
    return 0.15 * ev


def has_negation(text):
    low = " " + text.lower() + " "
    return any(n in low for n in NEGATIONS)


def shared_content_words(a, b):
    wa = set(re.findall(r"[a-z]{4,}", a.lower()))
    wb = set(re.findall(r"[a-z]{4,}", b.lower()))
    return len(wa & wb)


def anchor_tokens(text):
    out = set()
    for tok in ANCHOR_RE.findall(text):
        low = tok.lower()
        if any(ch.isdigit() for ch in tok):
            if len(tok) >= 3:  # «e4» suelto es demasiado ambiguo como ancla
                out.add(low)
        elif tok.isupper() and len(tok) >= 3:
            out.add(low)
    return out


def verb_stems(text):
    low = text.lower()
    found = set()
    for v in RESULT_VERBS:
        stem = v[:-2] if v.endswith("ed") else v
        stem = stem[:6] if len(stem) > 6 else stem
        if stem and stem in low:
            found.add(stem)
    return found


def best_sentence(finding, passage):
    sentences = re.split(r"(?<=[.!?])\s+", passage)
    if len(sentences) <= 1:
        return passage
    return max(sentences, key=lambda s: shared_content_words(finding, s))


# ----------------------------------------------------------------------------
# Reglas de veredicto (v2: exageración recalibrada + prioridad a correcciones)
# ----------------------------------------------------------------------------

def focus_text(finding, passage):
    """Texto de la evidencia sobre el que se juzga: el pasaje entero si es una
    fila de tabla; la oración más afín si es prosa."""
    if passage.get("kind") == "table":
        return passage["text"]
    return best_sentence(finding, passage["text"])


def comparable(f_num, e_num, shared, anchors):
    """
    ¿Es la cifra de la evidencia directamente comparable con la del artículo?
    Exige mismo grupo de unidad, magnitudes del mismo orden y contexto métrico
    compartido: misma palabra principal junto a la cifra («age»/«age»,
    «sensitivity»/«sensitivity»), solapamiento de contexto no genérico, o un
    ancla común (gen, SNP, modelo). Si la evidencia viene de una corrección de
    la revista, el contexto compartido es obligatorio (sin atajos).
    """
    if f_num["group"] != e_num["group"]:
        return False
    hi = max(f_num["value"], e_num["value"])
    lo = min(f_num["value"], e_num["value"])
    max_ratio = 20 if f_num["group"] == "pct" else 50
    if lo <= 0 or hi / lo > max_ratio:
        return False  # órdenes de magnitud distintos: otra métrica
    if ("age" in f_num["measure"]) != ("age" in e_num["measure"]):
        return False  # una cifra es una edad y la otra no: métricas distintas
    eff_overlap = (f_num["measure"] & e_num["measure"]) - STAT_WORDS
    if anchors:
        return (f_num["primary"] is not None
                and f_num["primary"] == e_num["primary"]) \
            or bool(eff_overlap) or shared >= 5
    if f_num["primary"] and f_num["primary"] == e_num["primary"]:
        return True
    if eff_overlap:
        return True
    if e_num.get("corr"):
        return False
    return shared >= 7 and bool(f_num["measure"] & e_num["measure"])


def decide_verdict(finding, hits, source_numbers=None):
    """
    Reglas transparentes, en orden:
      1. Sin evidencia similar -> unsupported.
      2. Negación contradictoria en prosa con el mismo verbo de resultado
         -> contradicted (no se aplica a filas de tabla: sus encabezados
         contienen «without» sin negar nada).
      3. Evidencia recuperada sin contenido común -> unsupported.
      4. Cifras directamente comparables (ver comparable()): corroborada si
         alguna coincide en cualquier pasaje recuperado (tol. 12 %); inflada
         >15 % -> exaggerated (contradicted si la fuente es la corrección de
         la revista); muy por debajo de los datos -> contradicted.
      5. Certeza absoluta del artículo frente a cautela de la evidencia
         -> exaggerated.
      6. En otro caso -> supported.
    Si la mejor evidencia es una corrección de la revista, se anota en el
    razonamiento sea cual sea el veredicto.
    NOTA v3: los veredictos internos («supported»/«exaggerated»/...) se
    traducen a las etiquetas oficiales en main() mediante OFFICIAL_VERDICT.
    """
    if not hits or hits[0][0] < SIM_THRESHOLD:
        best_sim = hits[0][0] if hits else 0.0
        return ("unsupported",
                "No se encontró evidencia suficientemente relacionada en la "
                "colección suministrada.",
                round(max(0.05, 0.35 - best_sim), 2))

    best_sim, best_passage = hits[0]
    from_correction = best_passage.get("correction", False)
    foci = [(focus_text(finding, p), p.get("correction", False))
            for _, p in hits]
    focus = foci[0][0]
    f_low, e_low = finding.lower(), focus.lower()
    shared = shared_content_words(finding, focus)
    anchors = anchor_tokens(finding) & anchor_tokens(focus)
    corr_note = (" La evidencia más cercana proviene de la corrección de la "
                 "revista, que modifica este punto."
                 if from_correction else "")

    # 2) Contradicción por negación (solo prosa, mismo verbo de resultado)
    if (best_passage.get("kind") != "table" and shared >= 3
            and has_negation(focus) != has_negation(finding)
            and verb_stems(focus) & verb_stems(finding)):
        return ("contradicted",
                "La evidencia más cercana niega lo que afirma el artículo "
                "(presencia/ausencia de negación sobre el mismo contenido)."
                + corr_note,
                round(min(0.9, 0.45 + best_sim), 2))

    # 3) Sin contenido común suficiente
    if shared < 2:
        return ("unsupported",
                "Los pasajes recuperados no comparten contenido suficiente "
                "con la afirmación; no consta respaldo en la colección.",
                round(max(0.1, 0.4 - best_sim), 2))

    # 4) Comparación de cifras directamente comparables. El fondo de
    # corroboración incluye TODOS los pasajes de la fuente de la mejor
    # evidencia (una tabla se comprueba entera, no solo las filas top-k).
    f_nums = extract_numbers(finding)
    all_e_nums = []
    for fx, corr in foci:
        for en in extract_numbers(fx):
            en["corr"] = corr
            all_e_nums.append(en)
    if source_numbers:
        seen_keys = {(en["value"], en["group"]) for en in all_e_nums}
        for en in source_numbers.get(best_passage["source"], []):
            if (en["value"], en["group"]) not in seen_keys:
                all_e_nums.append(en)
    best_e_nums = [dict(en, corr=from_correction)
                   for en in extract_numbers(focus)]
    inflated = deflated = None  # (fv, ev)
    for fn in f_nums:
        pool = [en for en in all_e_nums
                if comparable(fn, en, shared, anchors)]
        if not pool:
            continue
        if any(abs(fn["value"] - en["value"])
               <= max(REL_TOL * en["value"],
                      abs_margin(fn["group"], en["value"]) * 0.5)
               for en in pool):
            continue  # cifra corroborada por la evidencia: no se marca
        distinct_vals = {en["value"] for en in pool}
        if len(distinct_vals) >= 2 and abs(fn["value"] - sum(distinct_vals)) \
                <= max(0.05 * fn["value"], 1.0):
            continue  # la cifra es el total de las partes de la tabla
        best_pool = [en for en in best_e_nums
                     if comparable(fn, en, shared, anchors)]
        if not best_pool:
            continue
        ev_near = min(best_pool, key=lambda en: abs(fn["value"] - en["value"]))
        fv, ev = fn["value"], ev_near["value"]
        # Umbral de discrepancia: 15 % en porcentajes (métricas precisas),
        # 35 % en conteos (más propensos a comparar magnitudes distintas)
        ratio = EXAG_RATIO if fn["group"] == "pct" else 1.35
        if fv > ev * ratio and fv - ev >= abs_margin(fn["group"], ev):
            if inflated is None or fv / ev > inflated[0] / inflated[1]:
                inflated = (fv, ev)
        elif fv < ev / ratio and ev - fv >= abs_margin(fn["group"], ev):
            if deflated is None or ev / max(fv, 1e-9) > \
                    deflated[1] / max(deflated[0], 1e-9):
                deflated = (fv, ev)

    if inflated:
        fv, ev = inflated
        if from_correction:
            return ("contradicted",
                    f"El artículo afirma {fv:g} pero la corrección de la "
                    f"revista fija el valor en {ev:g}: la cifra publicada no "
                    f"coincide con la corregida." + corr_note,
                    round(min(0.92, 0.55 + best_sim), 2))
        return ("exaggerated",
                f"El artículo afirma {fv:g} pero la evidencia comparable "
                f"indica {ev:g}: la cifra está inflada respecto a los datos.",
                round(min(0.92, 0.5 + best_sim), 2))

    if deflated:
        fv, ev = deflated
        return ("contradicted",
                f"El artículo afirma {fv:g} pero los datos comparables "
                f"indican {ev:g}: la cifra no coincide con la evidencia."
                + corr_note,
                round(min(0.9, 0.5 + best_sim), 2))

    # 5) Certeza absoluta vs. cautela
    strong = [w for w in STRONG_WORDS if w in f_low]
    hedges = [w for w in HEDGE_WORDS if w in e_low]
    if strong and hedges and shared >= 4:
        return ("exaggerated",
                f"El artículo usa lenguaje absoluto («{strong[0]}») mientras "
                f"la evidencia es cautelosa («{hedges[0]}»)." + corr_note,
                round(min(0.85, 0.4 + best_sim), 2))

    # 6) Respaldado
    return ("supported",
            "La evidencia más cercana respalda la afirmación y no se "
            "detectaron discrepancias de cifras, negaciones ni de certeza."
            + corr_note,
            round(min(0.95, 0.45 + 0.55 * best_sim), 2))


# ----------------------------------------------------------------------------
# Capa opcional de verificación con IA (v3)
# ----------------------------------------------------------------------------

def _gemini_second_opinion(api_key, model, finding, evidence_quote):
    """Una segunda opinión (Gemini REST, solo stdlib). Dict o None si falla."""
    url = (f"https://generativelanguage.googleapis.com/v1beta/models/{model}"
           f":generateContent?key={api_key}")
    prompt = (
        "You are checking one claim from a scientific paper against one "
        "evidence quote. Answer with exactly one word, AGREE or DISAGREE, "
        "then a semicolon and one short sentence in Spanish explaining why.\n\n"
        f"Claim: {finding}\nEvidence: {evidence_quote}\n"
        "Question: does the evidence contradict the claim as written?")
    body = json.dumps({"contents": [{"parts": [{"text": prompt}]}]}).encode()
    req = urllib.request.Request(url, data=body,
                                 headers={"Content-Type": "application/json"},
                                 method="POST")
    with urllib.request.urlopen(req, timeout=30) as resp:
        payload = json.loads(resp.read().decode("utf-8"))
    text = payload["candidates"][0]["content"]["parts"][0]["text"].strip()
    verdict_word = text.split(";")[0].strip().upper()
    if verdict_word not in ("AGREE", "DISAGREE"):
        return None
    return {"agrees_with_offline": verdict_word == "AGREE",
            "note": text.split(";", 1)[1].strip() if ";" in text else ""}


def optional_ai_verification(results):
    """Capa opcional de verificación con IA (v3).

    Solo se activa si hay clave en GEMINI_API_KEY o AI_ROBOTIX_API_KEY
    (la ponen los organizadores; nunca se incrusta). Sin clave —o si la
    llamada falla— devuelve «enabled: False» y los veredictos offline
    quedan intactos. Con clave, pide una segunda opinión únicamente sobre
    los hallazgos Contradicted (máx. AI_MAX_SECOND_OPINIONS) y la anota;
    nunca cambia un veredicto.
    """
    api_key = next((os.environ.get(v) for v in AI_API_KEY_VARS
                    if os.environ.get(v)), None)
    if not api_key:
        return {"enabled": False,
                "reason": "no API key in environment (GEMINI_API_KEY); "
                          "offline results unchanged"}
    model = os.environ.get(AI_MODEL_VAR, "gemini-2.0-flash")
    checked, failed = 0, 0
    for r in results:
        if r["verdict"] != "contradicted" or checked >= AI_MAX_SECOND_OPINIONS:
            continue
        quote = r["evidence"][0]["quote"] if r["evidence"] else ""
        try:
            opinion = _gemini_second_opinion(api_key, model, r["finding"], quote)
        except Exception:
            opinion = None
        if opinion is None:
            failed += 1
            continue
        r["ai_second_opinion"] = opinion
        checked += 1
    return {"enabled": True, "model": model,
            "checked_contradicted": checked, "failed_calls": failed,
            "note": "second opinion only; offline verdicts unchanged"}


# ----------------------------------------------------------------------------
# Programa principal
# ----------------------------------------------------------------------------

def main():
    if len(sys.argv) != 4:
        print("Uso: python3 sistema_revision_v2.py PAPER.pdf EVIDENCE_DIR "
              "OUT_DIR")
        sys.exit(1)
    paper_path, evidence_dir, out_dir = map(Path, sys.argv[1:4])
    out_dir.mkdir(parents=True, exist_ok=True)
    t0 = time.time()

    # 1) Texto del artículo
    pages = extract_pdf_text(paper_path)
    paper_text = "\n".join(pages)
    lines = [ln.strip() for ln in paper_text.splitlines() if len(ln.strip()) > 8]
    title = lines[0] if lines else paper_path.stem
    body_text = paper_text.replace(title, "", 1) if title else paper_text

    # 2) Hallazgos
    findings = extract_findings(body_text)

    # 3) Evidencia (recursiva: prosa + tablas + correcciones)
    passages, corpus, skipped = ingest_evidence(evidence_dir, paper_path)
    for s in skipped:
        print(f"OMITIDO: {s}", file=sys.stderr)
    if not passages:
        print("ERROR: no se encontraron documentos de evidencia legibles.")
        sys.exit(1)

    # 4-5) Recuperación + veredicto por hallazgo
    retriever = Retriever(passages)
    source_numbers = {}
    for p in passages:
        nums = extract_numbers(p["text"])
        for en in nums:
            en["corr"] = p.get("correction", False)
        if nums:
            source_numbers.setdefault(p["source"], []).extend(nums)
    results = []
    for finding in findings:
        hits = retriever.search(finding)
        verdict, reason, conf = decide_verdict(finding, hits, source_numbers)
        # v3: traducir el veredicto interno a la etiqueta oficial obligatoria.
        internal_verdict = verdict
        verdict = OFFICIAL_VERDICT[verdict]
        evidence_list = []
        for sim, p in hits:
            quote = p["text"]
            # 6) Verificación programática de la cita contra su fuente
            if re.sub(r"\s+", " ", quote) not in corpus.get(p["source"], ""):
                continue
            evidence_list.append({
                "source": p["source"],
                "quote": quote,
                "similarity": round(sim, 3),
                "correction": p.get("correction", False),
            })
        if verdict != "cannot_be_assessed" and not evidence_list:
            internal_verdict = "unsupported"
            verdict, reason, conf = ("cannot_be_assessed",
                                     "Las citas candidatas no superaron la "
                                     "verificación textual.", 0.2)
        results.append({
            "finding": finding,
            "verdict": verdict,
            "flag": ("overstatement"
                     if internal_verdict == "exaggerated" else None),
            "confidence": conf,
            "evidence": evidence_list,
            "reasoning": reason,
        })

    # Capa opcional de verificación con IA (v3): solo si hay clave en el
    # entorno; sin clave no hace nada y los resultados offline no cambian.
    ai_info = optional_ai_verification(results)

    # Salidas
    review = {
        "paper_file": paper_path.name,
        "paper_title": title,
        "engine": "sistema_revision_v3 (offline; TF-IDF + reglas)",
        "verdict_labels": ["Verified", "Contradicted", "Cannot be assessed"],
        "n_findings": len(results),
        "n_passages": len(passages),
        "n_correction_passages": sum(1 for p in passages if p["correction"]),
        "skipped_files": skipped,
        "runtime_seconds": round(time.time() - t0, 2),
        "verdict_counts": {v: sum(1 for r in results if r["verdict"] == v)
                           for v in OFFICIAL_VERDICTS},
        "ai_verification": ai_info,
        "findings": results,
    }
    (out_dir / "review.json").write_text(
        json.dumps(review, indent=2, ensure_ascii=False), encoding="utf-8")

    labels = {"verified": "✅ Verified — Verificado",
              "contradicted": "⛔ Contradicted — Contradicho",
              "cannot_be_assessed": "❓ Cannot be assessed — No evaluable"}
    md = [f"# Informe de revisión — {title}", "",
          f"Artículo: `{paper_path.name}` · Hallazgos analizados: {len(results)}",
          "Etiquetas oficiales: Verified / Contradicted / Cannot be assessed · "
          f"Verificación con IA: {'activada (' + ai_info['model'] + ')' if ai_info.get('enabled') else 'no activada (sin clave en el entorno)'}", ""]
    for i, r in enumerate(results, 1):
        md.append(f"## Hallazgo {i}: {labels[r['verdict']]} "
                  f"(confianza {r['confidence']:.0%})")
        md.append(f"\n**Lo que afirma el artículo:** {r['finding']}")
        if r["evidence"]:
            top = r["evidence"][0]
            md.append(f"\n**Evidencia más cercana** ({top['source']}):\n> {top['quote']}")
        else:
            md.append("\n**Evidencia:** no se encontró evidencia relacionada.")
        if r.get("flag") == "overstatement":
            md.append("\n**Matiz:** sobreafirmación — la cifra o el lenguaje "
                      "del artículo exagera lo que dicen los datos "
                      "(veredicto oficial: Contradicted).")
        md.append(f"\n**Por qué:** {r['reasoning']}\n")
    (out_dir / "report.md").write_text("\n".join(md), encoding="utf-8")

    print(f"OK: {len(results)} hallazgos, {len(passages)} pasajes en "
          f"{review['runtime_seconds']}s -> {out_dir}/review.json y report.md")


if __name__ == "__main__":
    main()
