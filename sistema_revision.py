#!/usr/bin/env python3
"""
sistema_revision_v45.py — Sistema offline de revisión de artículos científicos.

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

Versión 4 (pulido 2026-12-08, tres mejoras dirigidas sobre v3):
  - FIX 1 (higiene de hallazgos): se descartan líneas de afiliación /
    dirección (Department of, University, Hospital, School of Medicine,
    Avenue, Street, Road, Suite, ciudad + código postal, correos), líneas
    meta del manuscrito (Received/Accepted/Published, Copyright) y líneas
    tipo cabecera repetida. Una candidata con patrón de afiliación solo
    sobrevive si además trae un verbo de resultado claro Y una medición
    con unidad o %. Se deduplican casi-duplicados por texto normalizado.
  - FIX 2 (segunda oportunidad de recuperación): si el primer veredicto
    es «unsupported», se repite la recuperación con una consulta sin
    cifras y solo con palabras de contenido, se fusionan los pasajes,
    se reordena y el veredicto se reevalúa una sola vez.
  - FIX 3 (porcentaje desde conteos): si el artículo afirma un porcentaje
    P y un pasaje de evidencia contiene dos conteos a<b con a/b×100 a
    ±2 puntos de P, eso cuenta como corroboración numérica.

Versión 4.1 (acotación 2026-12-08, sobre la comparación v3↔v4): conserva
los FIX 1 y 3 de v4 y corrige el único empeoramiento detectado en v4 —
un Contradicted falso en Meigs («255 new cases during 28 years of
follow-up»: los 28 AÑOS se compararon con 41 casos de una tabla) — con
tres cambios y ningún otro:
  - FIX 2 ACOTADO: la evidencia que llega SOLO en el segundo pase puede
    elevar un veredicto a Verified por las reglas normales de respaldo,
    pero NUNCA crear ni voltear un veredicto a Contradicted; los
    Contradicted solo nacen de la evidencia del primer pase. Se rastrea
    qué pase produjo la evidencia decisiva (el pasaje mejor recuperado
    tras la fusión) y decide_verdict bloquea ese desenlace (gate).
  - EXCLUSIÓN DE DURACIONES: una cifra del artículo que expresa una
    duración («28 years of follow-up», «during 28 years», «over 10
    years», «5-year follow-up») nunca se compara contra valores de un
    pasaje para producir una contradicción; sí puede corroborar como en
    v3. Es la raíz exacta del falso Contradicted de Meigs en v4.
  - FILTRO DE REFERENCIAS (extiende el FIX 1): no se extraen hallazgos
    de la sección References/Bibliography (corte por su encabezado) y
    se descartan en cualquier punto las líneas con patrón de lista de
    autores bibliográfica («Apellido XX, Apellido XX, …»), como el
    fragmento «Weijnen CF, Rich SS, Meigs JB, 7.» que rellenó el hueco
    de Meigs en v4.

Versión 4.5 (dos cambios acotados sobre v4.4):
  - CAMBIO 1 (detección de porcentajes contra conteos): si el artículo
    afirma un porcentaje P y un pasaje de evidencia del PRIMER pase trae
    dos conteos comparables a<b (parte/total plausibles en el mismo
    pasaje), se recomputa r = a/b×100; si r cae fuera de la tolerancia
    de porcentajes (razón 1.15 y margen absoluto de 2 puntos) y NINGÚN
    pasaje corrobora P (ni cifra porcentual comparable, ni el FIX 3, ni
    el par parte/total más cercano de otro pasaje), el hallazgo es
    Contradicted y el razonamiento declara la proporción recomputada y
    los conteos usados. Guardas, en orden: (i) si las partes de un
    pasaje suman un total declarado (o un conteo mayor del pasaje), ese
    par no es parte/total y se descarta — espejo del GUARD B de v4.3 —;
    (ii) identificadores, duraciones y p-valores quedan excluidos como
    en v4.2/v4.3; (iii) solo la evidencia del primer pase puede crear
    este Contradicted (regla de v4.1: «first_pass_keys» + gate());
    (iv) el contexto del par debe ser comparable con la afirmación
    (misma palabra principal, solapamiento de contexto o anclas), como
    exige comparable(): un par que solo coexiste en el pasaje no basta.
    Dentro de cada pasaje solo se contrasta el par cuya proporción es
    la más cercana a P: si esa concuerda, el pasaje «explica» el
    porcentaje y no hay contradicción desde él.
  - CAMBIO 2 (capa de IA ampliada, solo con clave en el entorno): además
    de la segunda opinión sobre Contradicted (máx. 10, sin cambios), la
    IA puede revisar hallazgos Cannot be assessed FRONTERIZOS — con
    pasajes recuperados cuyo mejor pasaje alcanza el umbral de
    relevancia del sistema (similitud >= SIM_THRESHOLD = 0,10 en la
    escala combinada TF-IDF) sin que las reglas confirmaran respaldo —
    en orden de similitud descendente. Solo puede ELEVARLOS a Verified,
    y solo si declara que un pasaje respalda la afirmación Y aporta una
    cita que supera la verificación de subcadena literal contra los
    pasajes recuperados del hallazgo. Nunca degrada un veredicto, nunca
    crea un Contradicted, nunca revisa Verified. Presupuesto total:
    15 llamadas por artículo entre ambas fases. Sin clave, el
    comportamiento es idéntico al de v4.4; cualquier error o timeout de
    la API deja intactos los resultados offline. Cada revisión queda
    registrada en la sección «ai_verification» de review.json.

Restricciones: sin internet, sin GPU, solo CPU. Núcleo: biblioteca estándar +
PyPDF2 + scikit-learn (+ openpyxl opcional para XLSX). Determinista.

Uso:
  python3 sistema_revision_v45.py PAPER.pdf EVIDENCE_DIR OUT_DIR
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
AI_MAX_TOTAL_CALLS = 15        # v4.5: presupuesto total de llamadas IA
                               # por artículo (fases 1 + 2 de la capa IA)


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


# FIX 1 (v4): patrones de afiliación/dirección y de líneas meta del
# manuscrito. Una línea de afiliación NO es un hallazgo aunque contenga una
# cifra («300 Longwood Avenue»); solo sobrevive si además afirma un
# resultado medido (verbo de resultado + cifra con unidad o %).
AFFILIATION_RE = re.compile(
    r"\b(?:department\s+of|university|hospital|school\s+of\s+medicine|"
    r"medical\s+school|avenue|ave\.|street|st\.|road|rd\.|suite|ste\.|"
    r"boulevard|blvd\.|drive|dr\.)\b"
    r"|,\s*[A-Z]{2}\s+\d{5}(?:-\d{4})?\b"          # «Boston, MA 02114»
    r"|[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}",  # correo
    re.IGNORECASE)
META_RE = re.compile(
    r"^\s*(?:received|accepted|published|available\s+online)\b"
    r"|\b(?:received|accepted)\s+\d{1,2}\s+\w+\.?\s+(?:19|20)\d{2}\b"
    r"|\bcopyright\b|©|\ball\s+rights\s+reserved\b",
    re.IGNORECASE)
MEASURED_VALUE_RE = re.compile(
    r"\d+(?:\.\d+)?\s*(?:%|percent|mg|kg|mmhg|points?|fold)\b",
    re.IGNORECASE)

# FIX 3 (v4.1): patrones «Apellido INICIALES» de las listas de autores
# bibliográficas, en sus dos estilos tipográficos: con espacios
# («Weijnen CF, Rich SS, Meigs JB, …») y compacto con puntos, propio de
# las listas numeradas sin encabezado («Prusiner, S.B.,Hsiao,K.K.,…»),
# más el encabezado de la sección de referencias (línea propia, con
# numeración opcional: «9. References»). La bibliografía no contiene
# hallazgos del artículo.
BIBLIO_AUTHOR_RE = re.compile(r"\b[A-Z][A-Za-zÀ-ÿ'’\-]{2,} [A-Z]{1,3}\b")
BIBLIO_AUTHOR_DOTTED_RE = re.compile(
    r"\b[A-Z][A-Za-zÀ-ÿ'’\-]{2,},\s*(?:[A-Z]\.){1,3}")
REFS_HEADING_RE = re.compile(
    r"^[ \t]*(?:\d{1,2}[.)]\s*)?"
    r"(?:references|bibliography|literature\s+cited|"
    r"references\s+and\s+notes)[ \t]*:?[ \t]*$",
    re.IGNORECASE | re.MULTILINE)


def has_result_verb(sentence):
    low = sentence.lower()
    return any(v in low for v in RESULT_VERBS)


def is_junk_finding(sentence):
    """Filtra fragmentos que no son afirmaciones: cabeceras de revista, listas
    de autores/afiliaciones, ejes de figuras, referencias cruzadas."""
    low = sentence.lower()
    # FIX 1 (v4): líneas meta del manuscrito (Received/Accepted/Copyright…)
    if META_RE.search(sentence):
        return True
    # FIX 3 (v4.1): fragmentos de bibliografía: tres o más pares
    # «Apellido INICIALES» (en cualquiera de los dos estilos) son una
    # lista de autores citada, no una afirmación del artículo
    # («Weijnen CF, Rich SS, Meigs JB, 7.»).
    n_authors = len(BIBLIO_AUTHOR_RE.findall(sentence)) \
        + len(BIBLIO_AUTHOR_DOTTED_RE.findall(sentence))
    if n_authors >= 3:
        return True
    # FIX 1 (v4): afiliaciones/direcciones/correos. Sobrevive SOLO si la
    # línea además afirma un resultado con verbo claro y medición con
    # unidad o % («patients at the University Hospital showed a 30%
    # reduction…» sí es un hallazgo; «…, Boston, MA 02114» no).
    if AFFILIATION_RE.search(sentence):
        if not (has_result_verb(sentence)
                and MEASURED_VALUE_RE.search(sentence)):
            return True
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


def _norm_text(s):
    return re.sub(r"\s+", " ", re.sub(r"[^a-z0-9 ]", " ", s.lower())).strip()


def extract_findings(paper_text):
    # FIX 3 (v4.1): la sección de referencias/bibliografía no contiene
    # hallazgos del artículo: el texto se corta en su encabezado y no se
    # extrae nada de esa sección.
    m = REFS_HEADING_RE.search(paper_text)
    if m:
        paper_text = paper_text[:m.start()]
    sentences = split_sentences(paper_text)
    # FIX 1 (v4): una oración que se repite en el texto es una cabecera o
    # pie de página corriente («running header»), no un hallazgo.
    norm_counts = {}
    for s in sentences:
        n = _norm_text(s)
        norm_counts[n] = norm_counts.get(n, 0) + 1
    candidates, seen_norm, seen_tokens = [], set(), []
    for s in sentences:
        if is_junk_finding(s):
            continue
        if not looks_like_finding(s):
            continue
        n = _norm_text(s)
        if norm_counts.get(n, 0) >= 2:
            continue  # cabecera/pie repetido
        if n in seen_norm:
            continue  # duplicado exacto (texto normalizado)
        toks = set(n.split())
        if any(toks and seen_toks
               and len(toks & seen_toks) / len(toks | seen_toks) >= 0.9
               for seen_toks in seen_tokens):
            continue  # FIX 1 (v4): casi-duplicado de un hallazgo ya tomado
        seen_norm.add(n)
        seen_tokens.append(toks)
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


# GUARD A (v4.3): en el lado de la EVIDENCIA, una cifra inmediatamente
# precedida por un código alfabético («INDI 082», «ID 123», «Sample 45»,
# «PLS 1») es un IDENTIFICADOR de muestra, no una medición comparable:
# en la corrida de Kaggle de v4.2, el «812» controles de Cohen se comparó
# contra el «82» del ID «INDI 082» y produjo un Contradicted falso. Los
# números pegados a letras («rs864745», «A1B2», «PT1») ya los bloquea el
# lookbehind de NUM_RE. La guarda es conservadora: las celdas numéricas
# normales («columna E: *781.392», «columna F: 812.04») van precedidas de
# «:» o «*», no de un código, y las abreviaturas estadísticas que sí
# preceden mediciones («SD 0.5», «BMI 30») están en _STAT_LABELS.
_ID_LABEL_WORDS = {"id", "sample", "samples", "subject", "subjects",
                   "patient", "patients", "participant", "participants",
                   "specimen", "specimens", "donor", "donors",
                   "case", "cases"}
_STAT_LABEL_WORDS = {"SD", "SE", "CI", "OR", "RR", "HR", "AUC", "BMI",
                     "IQR", "PH", "MD"}


def _preceded_by_id_code(text, start):
    """True si la cifra que empieza en «start» viene inmediatamente
    precedida (solo espacios y un posible guion/guion bajo de por medio)
    por una palabra que actúa como código identificador: palabra en
    mayúsculas de ≥2 letras («INDI», «PLS», «CRC») o etiqueta de ID
    conocida («Sample», «ID», «Subject»…)."""
    m = re.search(r"([A-Za-z]{2,})\s*[-_]?\s*$", text[:start])
    if not m:
        return False
    word = m.group(1)
    if word.upper() in _STAT_LABEL_WORDS:
        return False  # «SD 0.5», «BMI 30»: la abreviatura precede una medición
    if word.isupper():
        return True
    return word.lower() in _ID_LABEL_WORDS


def extract_numbers(text, evidence=False):
    """
    Lista de dicts {value, group, measure} con cifras comparables:
      - grupo 'pct': porcentajes y proporciones 0-1, normalizados a escala %.
      - grupo 'count': conteos sin unidad (>1).
      - otros grupos por unidad ('fold', 'mg', ...).
    Excluye años sueltos, p-valores (todo valor precedido de «P =»/«P <»,
    sea cual sea su magnitud, y los ≤0.05 sin unidad) y el ruido estructural
    eliminado por clean_for_numbers (DOI, «Table 2», volumen:página…).
    Con evidence=True (solo lado de la evidencia) se aplica además el
    GUARD A (v4.3): las cifras que forman parte de un identificador
    («INDI 082») no se extraen como cifras comparables.
    """
    text = clean_for_numbers(text)
    out = []
    for m in NUM_RE.finditer(text):
        if re.search(r"[ZzTtFf]\s*=\s*$", text[max(0, m.start() - 5):m.start()]):
            continue  # estadístico de contraste (Z=2.44, t=3.1…), no una medición
        if re.search(r"(?:^|[^A-Za-z])[Pp]\s*[=<]\s*$", text[:m.start()]):
            continue  # p-valor («P = 0.11», «P < 0.001», «p=0.03»…): no es una
            # medición comparable, sea cual sea su magnitud (FIX v4.2)
        if evidence and _preceded_by_id_code(text, m.start()):
            continue  # GUARD A (v4.3): identificador de muestra, no medición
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


# FIX 2b (v4.1): una cifra del artículo que expresa una DURACIÓN
# («28 years of follow-up», «during 28 years», «over 10 years»,
# «5-year follow-up») no es una medición comparable con los conteos o
# valores de un pasaje: en v4, los «28 años» de seguimiento de Meigs se
# compararon con «41 casos» de una tabla y produjeron un Contradicted
# falso. La exclusión se aplica SOLO a las comparaciones que producen
# contradicción; las de respaldo siguen funcionando como en v3.
DURATION_RE = re.compile(
    r"(\d{1,3}(?:,\d{3})+(?:\.\d+)?|\d+(?:\.\d+)?)"
    r"\s*(?:-\s*)?(?:years?|yrs?|months?|weeks?|days)\b",
    re.IGNORECASE)


def duration_values(text):
    """Valores numéricos del texto que expresan duraciones (años, meses,
    semanas o días de seguimiento/observación)."""
    return {parse_number(m.group(1)) for m in DURATION_RE.finditer(text)}


def pct_from_counts(pct_value, foci):
    """FIX 3 (v4): True si algún pasaje de evidencia contiene dos conteos
    a<b tales que a/b×100 dista ≤2 puntos porcentuales del porcentaje
    afirmado por el artículo (corroboración numérica por proporción)."""
    for fx, _corr, *_ in foci:
        counts = sorted({en["value"] for en in extract_numbers(fx,
                                                               evidence=True)
                         if en["group"] == "count"})
        for i, a in enumerate(counts):
            for b in counts[i + 1:]:
                if b > 0 and abs(a / b * 100.0 - pct_value) <= 2.0:
                    return True
    return False


def _pair_context_ok(fn, a_num, b_num, shared_p, anchors_p, corr):
    """GUARDA (iv) del CAMBIO 1 (v4.5): ¿el contexto de un par de conteos
    (a, b) de un pasaje es genuinamente comparable con la afirmación de
    porcentaje del artículo? Espejo de comparable() adaptado a un par
    parte/total: misma palabra principal junto a alguna de las dos
    cifras, solapamiento de contexto métrico no genérico con la cifra
    del artículo, o anclas comunes con contenido compartido suficiente.
    Sin ninguna de esas señales, el par solo «coexiste» en el pasaje y
    no puede contradecir nada."""
    measures = a_num["measure"] | b_num["measure"]
    if ("age" in fn["measure"]) != ("age" in measures):
        return False  # una cifra es una edad y la otra no
    eff = (fn["measure"] & measures) - STAT_WORDS
    primary_match = fn["primary"] is not None \
        and fn["primary"] in (a_num["primary"], b_num["primary"])
    if anchors_p:
        return primary_match or bool(eff) or shared_p >= 5
    if primary_match or eff:
        return True
    if corr:
        return False  # en correcciones el contexto compartido es obligatorio
    return shared_p >= 7 and bool(fn["measure"] & measures)


def _best_pct_pair(finding, fn, fx, corr, f_count_values):
    """Mejor par parte/total (a, b) de UN pasaje para contrastar el
    porcentaje P afirmado por el artículo (CAMBIO 1, v4.5).

    Devuelve (a, b, r) — con r = a/b×100 — del par válido cuya
    proporción es la MÁS CERCANA a P (el que con mayor plausibilidad es
    la parte y el todo de la misma métrica), o None si el pasaje no
    trae ningún par válido. Guardas aplicadas aquí:
      (ii) identificadores, duraciones y p-valores ya quedan excluidos
           por extract_numbers(evidence=True) y por el filtro de
           duraciones del propio pasaje;
      (i)  si a + b suma un total declarado por el artículo o un conteo
           mayor del mismo pasaje, b no es el todo sino otra parte: el
           par se descarta (espejo del GUARD B de v4.3);
      (iv) el contexto del par debe ser comparable con la afirmación
           (ver _pair_context_ok).
    """
    P = fn["value"]
    dur = duration_values(fx)
    by_value = {}
    for en in extract_numbers(fx, evidence=True):
        if en["group"] != "count" or en["value"] in dur:
            continue
        by_value.setdefault(en["value"], en)
    values = sorted(by_value)
    if len(values) < 2:
        return None
    shared_p = shared_content_words(finding, fx)
    anchors_p = anchor_tokens(finding) & anchor_tokens(fx)
    best = None  # (|r - P|, a, b, r)
    for i, a in enumerate(values):
        for b in values[i + 1:]:
            s = a + b
            # GUARDA (i): a + b es un total declarado por el artículo o
            # un conteo mayor del pasaje -> b es una parte, no el todo.
            if any(abs(s - t) <= max(0.05 * t, 1.0)
                   for t in f_count_values):
                continue
            if any(c not in (a, b) and abs(s - c) <= max(0.05 * c, 1.0)
                   for c in values):
                continue
            if not _pair_context_ok(fn, by_value[a], by_value[b],
                                    shared_p, anchors_p, corr):
                continue
            r = a / b * 100.0
            if not 0 < r < 100:
                continue
            if best is None or abs(r - P) < best[0]:
                best = (abs(r - P), a, b, r)
    if best is None:
        return None
    return best[1], best[2], best[3]


def decide_verdict(finding, hits, source_numbers=None,
                   decisive_second_pass=False, first_pass_keys=None):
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
    NOTA v4.1: si «decisive_second_pass» es True (la evidencia decisiva —
    el pasaje mejor recuperado— llegó solo en el segundo pase del FIX 2),
    ningún desenlace «contradicted»/«exaggerated» puede salir de aquí:
    gate() lo degrada a «unsupported». El segundo pase solo puede elevar
    a «supported» (Verified); los Contradicted exigen primer pase.
    NOTA v4.5: «first_pass_keys» es el conjunto de claves (fuente, texto)
    de los pasajes del primer pase cuando «hits» ya viene fusionado con
    el segundo; el CAMBIO 1 (porcentaje contra conteos, paso 4b) solo
    puede apoyarse en esos pasajes. En la llamada del primer pase vale
    None y todos los pasajes de «hits» son de primer pase.
    """
    if not hits or hits[0][0] < SIM_THRESHOLD:
        best_sim = hits[0][0] if hits else 0.0
        return ("unsupported",
                "No se encontró evidencia suficientemente relacionada en la "
                "colección suministrada.",
                round(max(0.05, 0.35 - best_sim), 2))

    best_sim, best_passage = hits[0]
    from_correction = best_passage.get("correction", False)
    foci = [(focus_text(finding, p), p.get("correction", False),
             (p["source"], p["text"]))
            for _, p in hits]
    focus = foci[0][0]
    f_low, e_low = finding.lower(), focus.lower()
    shared = shared_content_words(finding, focus)
    anchors = anchor_tokens(finding) & anchor_tokens(focus)
    corr_note = (" La evidencia más cercana proviene de la corrección de la "
                 "revista, que modifica este punto."
                 if from_correction else "")

    def gate(verdict_, reason_, conf_):
        # FIX 2 acotado (v4.1): la evidencia decisiva llegó solo en el
        # segundo pase -> puede respaldar (el desenlace «supported» pasa
        # intacto) pero NUNCA contradecir: un Contradicted exige que la
        # evidencia decisiva sea del primer pase.
        if decisive_second_pass and verdict_ in ("contradicted", "exaggerated"):
            return ("unsupported",
                    "La segunda recuperación aportó evidencia relacionada, "
                    "pero por diseño una contradicción exige evidencia "
                    "decisiva del primer pase; el hallazgo queda sin "
                    "respaldo firme en la colección.",
                    round(max(0.1, 0.4 - best_sim), 2))
        return verdict_, reason_, conf_

    # 2) Contradicción por negación (solo prosa, mismo verbo de resultado)
    if (best_passage.get("kind") != "table" and shared >= 3
            and has_negation(focus) != has_negation(finding)
            and verb_stems(focus) & verb_stems(finding)):
        return gate("contradicted",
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
    dur_vals = duration_values(finding)  # FIX 2b (v4.1): duraciones
    all_e_nums = []
    for fx, corr, _key in foci:
        for en in extract_numbers(fx, evidence=True):
            en["corr"] = corr
            all_e_nums.append(en)
    if source_numbers:
        seen_keys = {(en["value"], en["group"]) for en in all_e_nums}
        for en in source_numbers.get(best_passage["source"], []):
            if (en["value"], en["group"]) not in seen_keys:
                all_e_nums.append(en)
    best_e_nums = [dict(en, corr=from_correction)
                   for en in extract_numbers(focus, evidence=True)]
    inflated = deflated = None  # (fv, ev)
    for fn in f_nums:
        # FIX 3 (v4): un porcentaje también queda corroborado si un pasaje
        # trae los conteos de los que se deriva (a/b×100 ≈ P ± 2 puntos).
        if fn["group"] == "pct" and pct_from_counts(fn["value"], foci):
            continue  # porcentaje corroborado por los conteos: no se marca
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
        # FIX 2b (v4.1): una duración («28 years of follow-up») nunca se
        # compara para contradecir — no es una medición del resultado;
        # arriba ya pudo corroborar como en v3 si coincidía con la
        # evidencia. Sin este corte, v4 marcó Contradicted comparando
        # los 28 años de Meigs con 41 casos de una tabla.
        if fn["group"] == "count" and fn["value"] in dur_vals:
            continue
        best_pool = [en for en in best_e_nums
                     if comparable(fn, en, shared, anchors)]
        if not best_pool:
            continue
        ev_near = min(best_pool, key=lambda en: abs(fn["value"] - en["value"]))
        fv, ev = fn["value"], ev_near["value"]
        # GUARD B (v4.3): antes de marcar una discrepancia contra el mejor
        # pasaje, comprobar si ese MISMO pasaje trae otro valor M2 del mismo
        # grupo tal que ev + M2 == fv (tolerancia de la suma de partes ya
        # usada arriba): entonces la evidencia RESPALDA la cifra como total
        # de subgrupos y no hay contradicción. En la corrida de Kaggle de
        # v4.2, el «48 individuals» de Mathys se marcó Contradicted contra
        # un «24» del resumen de reporte («24 with elevated pathology and
        # 24 age-matched controls»): 24 + 24 = 48, los datos concuerdan.
        # Se cuentan las OCURRENCIAS (dos «24» cuentan dos veces), no los
        # valores distintos — por eso la suma de «distinct_vals» de arriba,
        # que deduplica, no cubría este caso.
        if any(en2 is not ev_near and en2["group"] == fn["group"]
               and abs(ev + en2["value"] - fv) <= max(0.05 * fv, 1.0)
               for en2 in best_e_nums):
            continue  # total = suma de subgrupos del mismo pasaje: corroborado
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
            return gate("contradicted",
                        f"El artículo afirma {fv:g} pero la corrección de la "
                        f"revista fija el valor en {ev:g}: la cifra publicada no "
                        f"coincide con la corregida." + corr_note,
                        round(min(0.92, 0.55 + best_sim), 2))
        return gate("exaggerated",
                    f"El artículo afirma {fv:g} pero la evidencia comparable "
                    f"indica {ev:g}: la cifra está inflada respecto a los datos.",
                    round(min(0.92, 0.5 + best_sim), 2))

    if deflated:
        fv, ev = deflated
        return gate("contradicted",
                    f"El artículo afirma {fv:g} pero los datos comparables "
                    f"indican {ev:g}: la cifra no coincide con la evidencia."
                    + corr_note,
                    round(min(0.9, 0.5 + best_sim), 2))

    # 4b) CAMBIO 1 (v4.5): porcentaje declarado contra la proporción
    # recomputada desde los conteos (parte/total) de un pasaje. Solo se
    # llega aquí si el paso 4 no corroboró ni contradijo la cifra por la
    # vía directa, y aun así se exige que NINGÚN pasaje corrobore P: ni
    # el FIX 3 (a/b×100 a ±2 puntos), ni una cifra porcentual comparable
    # cercana, ni el par parte/total más cercano de algún pasaje dentro
    # de la tolerancia (razón 1.15 y margen de 2 puntos: si el par más
    # cercano de un pasaje concuerda, ese pasaje «explica» el porcentaje
    # y bloquea la contradicción). Guarda (iii): solo pasajes del primer
    # pase («first_pass_keys») pueden alimentar este desenlace, que
    # además pasa por gate() como todo Contradicted.
    f_count_values = [n["value"] for n in f_nums if n["group"] == "count"]
    for fn in f_nums:
        if fn["group"] != "pct" or not 0 < fn["value"] <= 100:
            continue
        P = fn["value"]
        if pct_from_counts(P, foci):
            continue  # corroborado por los conteos del FIX 3
        pool_pct = [en for en in all_e_nums
                    if comparable(fn, en, shared, anchors)]
        if any(abs(P - en["value"])
               <= max(REL_TOL * en["value"],
                      abs_margin("pct", en["value"]) * 0.5)
               for en in pool_pct):
            continue  # corroborado por una cifra porcentual comparable
        mismatch, explained = None, False
        for fx, corr_f, key in foci:
            if first_pass_keys is not None and key not in first_pass_keys:
                continue  # guarda (iii): solo evidencia del primer pase
            pair = _best_pct_pair(finding, fn, fx, corr_f, f_count_values)
            if pair is None:
                continue
            a, b, r = pair
            fires = (r > P * EXAG_RATIO or r < P / EXAG_RATIO) \
                and abs(P - r) >= abs_margin("pct", r)
            if not fires:
                explained = True  # el par más cercano concuerda con P
                break
            if mismatch is None:
                mismatch = (r, a, b, corr_f)
        if mismatch is not None and not explained:
            r_m, a_m, b_m, corr_m = mismatch
            return gate("contradicted",
                        f"El artículo afirma un {P:g} % pero los conteos "
                        f"de la evidencia ({a_m:g} de {b_m:g}) equivalen "
                        f"a un {r_m:.1f} %: el porcentaje declarado no "
                        f"coincide con los datos."
                        + (corr_note if corr_m else ""),
                        round(min(0.9, 0.5 + best_sim), 2))

    # 5) Certeza absoluta vs. cautela
    strong = [w for w in STRONG_WORDS if w in f_low]
    hedges = [w for w in HEDGE_WORDS if w in e_low]
    if strong and hedges and shared >= 4:
        return gate("exaggerated",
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
# FIX 2 (v4): segunda oportunidad de recuperación
# ----------------------------------------------------------------------------

def content_query(finding):
    """Consulta sin cifras y solo con palabras de contenido: elimina los
    números (que anclan la búsqueda a la redacción exacta del artículo) y
    conserva anclas (genes, SNP, modelos) y términos sustantivos, para
    encontrar evidencia redactada de otra manera."""
    stop = MEASURE_STOPWORDS | STAT_WORDS | {
        "showed", "shown", "found", "demonstrated", "observed", "reported",
        "resulted", "associated", "correlated", "identified", "confirmed",
        "indicated", "revealed", "there", "their", "they", "them", "then",
        "than", "that", "this", "with", "from", "were", "been", "have",
        "the", "and", "for", "not", "but", "all", "any", "per", "also",
        "into", "between", "among", "during", "after", "before", "when",
        "which", "while", "study", "studies"}
    anchors = anchor_tokens(finding)
    words = []
    for tok in re.findall(r"[A-Za-z][A-Za-z\-]{3,}", finding):
        w = tok.lower()
        if (w in anchors or w not in stop) and w not in words:
            words.append(w)
    for a in sorted(anchors):
        if a not in words:
            words.append(a)
    return " ".join(words)


def merge_hits(hits_a, hits_b, k=TOP_K):
    """Fusiona dos listas de hits (sim, pasaje) por identidad de pasaje
    conservando la mayor similitud; devuelve las k mejores reordenadas."""
    best = {}
    for sim, p in list(hits_a) + list(hits_b):
        key = (p["source"], p["text"])
        if key not in best or sim > best[key][0]:
            best[key] = (sim, p)
    return sorted(best.values(), key=lambda x: -x[0])[:k]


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


def _gemini_support_review(api_key, model, finding, quotes):
    """Revisión de respaldo (Gemini REST, solo stdlib) para un hallazgo
    Cannot be assessed fronterizo (CAMBIO 2, v4.5). Devuelve
    {"supports": bool, "quote": str, "note": str} o None si la llamada
    o el formato de la respuesta fallan. La cita devuelta NO se confía:
    quien llama la somete a la verificación de subcadena literal contra
    los pasajes recuperados antes de usarla para nada."""
    url = (f"https://generativelanguage.googleapis.com/v1beta/models/{model}"
           f":generateContent?key={api_key}")
    evidence = "\n".join(f"- {q}" for q in quotes)
    prompt = (
        "You are checking whether retrieved evidence passages support one "
        "claim from a scientific paper.\n"
        "Answer with exactly one word on the first line: SUPPORTS if at "
        "least one passage clearly supports the claim as written, or "
        "NOT_SUPPORTS otherwise.\n"
        "If SUPPORTS, add a line starting with 'QUOTE:' followed by the "
        "exact passage text that supports the claim, copied "
        "character-for-character from the passages below (do not "
        "paraphrase, translate or complete it).\n"
        "Add a final line starting with 'WHY:' and one short sentence in "
        "Spanish explaining the decision.\n\n"
        f"Claim: {finding}\nPassages:\n{evidence}")
    body = json.dumps({"contents": [{"parts": [{"text": prompt}]}]}).encode()
    req = urllib.request.Request(url, data=body,
                                 headers={"Content-Type": "application/json"},
                                 method="POST")
    with urllib.request.urlopen(req, timeout=30) as resp:
        payload = json.loads(resp.read().decode("utf-8"))
    text = payload["candidates"][0]["content"]["parts"][0]["text"].strip()
    lines = [ln.strip() for ln in text.splitlines() if ln.strip()]
    if not lines or lines[0].upper() not in ("SUPPORTS", "NOT_SUPPORTS"):
        return None
    quote, note = "", ""
    m = re.search(r"QUOTE:\s*(.*?)(?:\n\s*WHY:|\Z)", text,
                  re.DOTALL | re.IGNORECASE)
    if m:
        quote = m.group(1).strip()
    m = re.search(r"WHY:\s*(.*)", text, re.DOTALL | re.IGNORECASE)
    if m:
        note = m.group(1).strip()
    return {"supports": lines[0].upper() == "SUPPORTS",
            "quote": quote, "note": note}


def _verbatim_in_passages(quote, evidence):
    """Verificación de subcadena literal con la misma normalización de
    espaciado que usa main() contra el corpus: la cita propuesta por la
    IA debe aparecer dentro de alguno de los pasajes recuperados del
    hallazgo (o de su concatenación). Las citas triviales (<25
    caracteres normalizados) no cuentan como respaldo."""
    q = re.sub(r"\s+", " ", quote).strip()
    if len(q) < 25:
        return False
    quotes = [re.sub(r"\s+", " ", e["quote"]) for e in evidence]
    return any(q in h for h in quotes) or q in " ".join(quotes)


def optional_ai_verification(results):
    """Capa opcional de verificación con IA (v3, ampliada en v4.5).

    Solo se activa si hay clave en GEMINI_API_KEY o AI_ROBOTIX_API_KEY
    (la ponen los organizadores; nunca se incrusta). Sin clave —o si la
    llamada falla— devuelve «enabled: False» y los veredictos offline
    quedan intactos, con un comportamiento idéntico al de v4.4.

    Con clave, dos fases bajo un presupuesto total de
    AI_MAX_TOTAL_CALLS llamadas por artículo:
      Fase 1 (v3): segunda opinión únicamente sobre los hallazgos
        Contradicted (máx. AI_MAX_SECOND_OPINIONS); se anota en el
        hallazgo y nunca cambia un veredicto.
      Fase 2 (v4.5): revisión de respaldo de los Cannot be assessed
        FRONTERIZOS — los que tienen pasajes recuperados cuyo mejor
        pasaje alcanza el umbral de relevancia del sistema (similitud
        >= SIM_THRESHOLD = 0,10 en la escala combinada TF-IDF; en la
        colección pública esos casos caen entre 0,10 y 0,27) pero que
        las reglas no pudieron confirmar —, en orden de similitud
        descendente. La IA solo puede ELEVAR un hallazgo a Verified, y
        solo si (a) declara que un pasaje recuperado respalda la
        afirmación y (b) aporta una cita que supera la verificación de
        subcadena literal contra esos pasajes. Nunca degrada un
        veredicto, nunca crea un Contradicted y nunca revisa hallazgos
        Verified. Cualquier error o timeout deja intacto el resultado
        offline.
    Cada revisión de la fase 2 queda registrada en la sección
    «ai_verification» de review.json con: veredicto offline, veredicto
    de la IA, resultado de la comprobación de la cita, veredicto final
    y si se aplicó la elevación.
    """
    api_key = next((os.environ.get(v) for v in AI_API_KEY_VARS
                    if os.environ.get(v)), None)
    if not api_key:
        return {"enabled": False,
                "reason": "no API key in environment (GEMINI_API_KEY); "
                          "offline results unchanged"}
    model = os.environ.get(AI_MODEL_VAR, "gemini-2.0-flash")
    calls = 0
    # Fase 1: segunda opinión sobre Contradicted (como en v3/v4.4)
    checked, failed = 0, 0
    for r in results:
        if r["verdict"] != "contradicted" \
                or checked >= AI_MAX_SECOND_OPINIONS \
                or calls >= AI_MAX_TOTAL_CALLS:
            continue
        quote = r["evidence"][0]["quote"] if r["evidence"] else ""
        calls += 1
        try:
            opinion = _gemini_second_opinion(api_key, model, r["finding"],
                                             quote)
        except Exception:
            opinion = None
        if opinion is None:
            failed += 1
            continue
        r["ai_second_opinion"] = opinion
        checked += 1
    # Fase 2: revisión de respaldo de Cannot be assessed fronterizos
    borderline = [(i, r) for i, r in enumerate(results)
                  if r["verdict"] == "cannot_be_assessed" and r["evidence"]
                  and r["evidence"][0]["similarity"] >= SIM_THRESHOLD]
    borderline.sort(key=lambda t: -t[1]["evidence"][0]["similarity"])
    reviews, upgraded, rev_failed = [], 0, 0
    for i, r in borderline:
        if calls >= AI_MAX_TOTAL_CALLS:
            break
        calls += 1
        quotes = [e["quote"] for e in r["evidence"]]
        try:
            opinion = _gemini_support_review(api_key, model, r["finding"],
                                             quotes)
        except Exception:
            opinion = None
        record = {"finding_index": i,
                  "finding": r["finding"][:140],
                  "offline_verdict": "cannot_be_assessed",
                  "ai_verdict": None,
                  "quote_verified": None,
                  "final_verdict": "cannot_be_assessed",
                  "upgraded": False}
        if opinion is None:
            record["ai_verdict"] = "error"
            rev_failed += 1
            reviews.append(record)
            continue
        record["ai_verdict"] = "supports" if opinion["supports"] \
            else "not_supports"
        if opinion["supports"]:
            ok = _verbatim_in_passages(opinion["quote"], r["evidence"])
            record["quote_verified"] = ok
            if ok:
                r["verdict"] = "verified"
                r["ai_support_review"] = {
                    "model": model, "quote": opinion["quote"],
                    "note": opinion["note"], "quote_verified": True}
                r["reasoning"] += (
                    " La verificación con IA confirmó el respaldo con "
                    "una cita comprobada textualmente contra los pasajes "
                    "recuperados y elevó el veredicto a Verified.")
                record["final_verdict"] = "verified"
                record["upgraded"] = True
                upgraded += 1
        reviews.append(record)
    return {"enabled": True, "model": model,
            "checked_contradicted": checked, "failed_calls": failed,
            "total_ai_calls": calls,
            "support_reviews": reviews,
            "support_review_failed": rev_failed,
            "upgraded_to_verified": upgraded,
            "note": "phase 1: second opinion only on Contradicted "
                    "(offline verdicts unchanged); phase 2: borderline "
                    "Cannot be assessed may be upgraded to Verified "
                    "only with a verbatim-verified AI quote"}


# ----------------------------------------------------------------------------
# Programa principal
# ----------------------------------------------------------------------------

def main():
    if len(sys.argv) != 4:
        print("Uso: python3 sistema_revision_v45.py PAPER.pdf EVIDENCE_DIR "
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
        nums = extract_numbers(p["text"], evidence=True)
        for en in nums:
            en["corr"] = p.get("correction", False)
        if nums:
            source_numbers.setdefault(p["source"], []).extend(nums)
    results = []
    for finding in findings:
        hits = retriever.search(finding)
        verdict, reason, conf = decide_verdict(finding, hits, source_numbers)
        # FIX 2 (v4) acotado en v4.1: si el primer pase deja el hallazgo
        # sin respaldo, una segunda recuperación con consulta de solo
        # contenido puede traer la evidencia redactada de otra forma; se
        # fusiona y se reevalúa UNA sola vez (sin bucles). Se rastrea
        # qué pase produjo la evidencia decisiva (el pasaje mejor
        # recuperado tras la fusión): si llegó SOLO en el segundo pase,
        # la reevaluación puede elevar a Verified pero jamás crear un
        # Contradicted (ver gate() en decide_verdict).
        if verdict == "unsupported":
            q2 = content_query(finding)
            if q2:
                merged = merge_hits(hits, retriever.search(q2))
                if merged != hits:
                    first_keys = {(p["source"], p["text"]) for _, p in hits}
                    top = merged[0][1]
                    decisive_second = (top["source"], top["text"]) \
                        not in first_keys
                    hits = merged
                    verdict, reason, conf = decide_verdict(
                        finding, hits, source_numbers,
                        decisive_second_pass=decisive_second,
                        first_pass_keys=first_keys)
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
        "engine": "sistema_revision_v45 (offline; TF-IDF + reglas)",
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

    # v4.4 (solo report.md): resumen ejecutivo tras la cabecera. No altera
    # ningún veredicto, confianza, evidencia ni razonamiento: solo resume
    # y reordena la presentación.
    counts = review["verdict_counts"]
    md.append("## Resumen ejecutivo")
    md.append("")
    md.append(f"- **Hallazgos analizados:** {len(results)}")
    md.append(f"- **✅ Verified:** {counts['verified']} · "
              f"**⛔ Contradicted:** {counts['contradicted']} · "
              f"**❓ Cannot be assessed:** {counts['cannot_be_assessed']}")
    md.append("")
    md.append("**Problemas más serios detectados:**")
    contrad = [(i, r) for i, r in enumerate(results, 1)
               if r["verdict"] == "contradicted"]
    if contrad:
        for i, r in contrad[:5]:
            claim = re.sub(r"\s+", " ", r["finding"]).strip()
            if len(claim) > 140:
                claim = claim[:137].rstrip() + "…"
            reason = re.sub(r"\s+", " ", r["reasoning"]).strip()
            if len(reason) > 180:
                reason = reason[:177].rstrip() + "…"
            md.append(f"- ⛔ **Hallazgo {i}:** «{claim}» — {reason}")
        if len(contrad) > 5:
            md.append(f"- … y {len(contrad) - 5} contradicciones más "
                      "(ver la sección Contradicted).")
    else:
        md.append("- No se detectaron contradicciones: las cifras del "
                  "artículo concuerdan con las tablas de evidencia "
                  "suministradas.")
    md.append("")

    # Bloques por hallazgo: contenido idéntico al de siempre; solo cambia
    # el orden de presentación (agrupado por veredicto, conservando la
    # numeración original de cada hallazgo).
    blocks = {}
    for i, r in enumerate(results, 1):
        b = [f"## Hallazgo {i}: {labels[r['verdict']]} "
             f"(confianza {r['confidence']:.0%})",
             f"\n**Lo que afirma el artículo:** {r['finding']}"]
        if r["evidence"]:
            top = r["evidence"][0]
            b.append(f"\n**Evidencia más cercana** ({top['source']}):\n> {top['quote']}")
        else:
            b.append("\n**Evidencia:** no se encontró evidencia relacionada.")
        if r.get("flag") == "overstatement":
            b.append("\n**Matiz:** sobreafirmación — la cifra o el lenguaje "
                     "del artículo exagera lo que dicen los datos "
                     "(veredicto oficial: Contradicted).")
        b.append(f"\n**Por qué:** {r['reasoning']}\n")
        blocks[i] = b
    group_titles = [("contradicted", "⛔ Contradicted — Contradichos"),
                    ("cannot_be_assessed",
                     "❓ Cannot be assessed — No evaluables"),
                    ("verified", "✅ Verified — Verificados")]
    for key, gtitle in group_titles:
        idxs = [i for i, r in enumerate(results, 1) if r["verdict"] == key]
        if not idxs:
            continue
        md.append(f"## {gtitle} ({len(idxs)})")
        md.append("")
        for i in idxs:
            md.extend(blocks[i])
    (out_dir / "report.md").write_text("\n".join(md), encoding="utf-8")

    print(f"OK: {len(results)} hallazgos, {len(passages)} pasajes en "
          f"{review['runtime_seconds']}s -> {out_dir}/review.json y report.md")


if __name__ == "__main__":
    main()
