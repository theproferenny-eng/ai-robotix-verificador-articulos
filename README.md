# AI Robotix — Scientific Paper Review System

An **offline, CPU-only** system that reviews a scientific paper against
its own evidence — the paper's published data tables (CSV/XLSX) and the
journal's corrections — and traces **every finding to the exact verbatim
quote** that supports or contradicts it.

Built for the **AI Robotix Hackathon** (Kaggle, December 2026).

## What it does

Given a paper PDF and a folder of evidence, the system:

1. Extracts the paper's text and detects its findings (results, numbers,
   verifiable claims), excluding non-results such as author
   affiliations, administrative notices and the reference list.
2. Ingests the evidence folder recursively (`README`, `data/*`,
   `supplements/*`): CSV/XLSX tables become per-row passages, so the
   paper's own tables are searchable evidence. Journal corrections are
   flagged with priority.
3. Retrieves the most relevant evidence passages per finding with a
   hybrid TF-IDF ranker (word 1–2 grams + character 3–5 grams).
4. Verifies each finding with transparent, auditable rules: comparable
   number checks (same metric/unit/magnitude, with tolerances),
   sum-of-parts checks (subgroup counts must add up to the stated total
   and reproduce the stated percentages — also checked inside a single
   passage before any contradiction is emitted), negation and certainty
   (hedging) checks. Durations ("28 years of follow-up") and numbers
   that are part of identifiers ("INDI 082") are never compared as
   figures. A second, content-words-only retrieval pass can upgrade a
   finding to *Verified* but can never create a *Contradicted*. A
   numeric mismatch against a journal correction weighs toward
   *Contradicted*.
5. Emits one of the **official verdict labels** — **Verified /
   Contradicted / Cannot be assessed** — with a 0–1 confidence score and
   a plain-language explanation for every decision.
6. **Verifies every quote programmatically** as a verbatim substring of
   its source document before writing any output.

## Requirements

- Python 3.10+
- `PyPDF2` (or its successor `pypdf`)
- `scikit-learn`
- `openpyxl` (optional; needed to read XLSX evidence)

```bash
pip install PyPDF2 scikit-learn openpyxl
```

No internet, GPU, or API key is required.

## Usage

```bash
python sistema_revision.py PAPER.pdf EVIDENCE_DIR OUT_DIR
```

- `PAPER.pdf` — the paper to review.
- `EVIDENCE_DIR` — the paper's own folder (its `data/` tables,
  `supplements/` corrections, README, etc.). Point it at the whole paper
  folder; the paper PDF itself is excluded automatically.
- `OUT_DIR` — where the outputs are written.

### Outputs

- `review.json` — structured review: findings, verdicts (official
  labels), confidence scores, verified quotes, reasoning, verdict
  counts, and the status of the optional AI layer.
- `report.md` — human-readable report with the evidence quote behind
  every finding.

## Optional AI layer (second opinion only)

If the environment provides an API key, the system asks a Gemini model
for a **second opinion** (max. 15 calls per paper). On *Contradicted*
findings its opinion is recorded but never changes the verdict. On
borderline *Cannot be assessed* findings — those with retrieved evidence
below the support threshold — it may upgrade the verdict to *Verified*
**only** if the quote it gives in support passes the same verbatim
substring verification applied to every quote in the system. The AI
never downgrades a verdict and never creates a *Contradicted*. Every
review is recorded in `review.json`. If the call fails, the error is
logged and the offline results are kept.

- Environment variable: **`GEMINI_API_KEY`** (or `AI_ROBOTIX_API_KEY`)
- Model: **`gemini-2.0-flash`** (default; override with `GEMINI_MODEL`)
- **No key is ever embedded in the code.** Without a key the system runs
  100 % offline and produces identical results.

## Verdict labels

| Label | Meaning |
|---|---|
| `Verified` | The supplied evidence supports the claim. |
| `Contradicted` | The supplied evidence contradicts the claim as stated (including overstated numbers/certainty, flagged `overstatement`). |
| `Cannot be assessed` | The supplied evidence does not settle the claim. |

## Performance (public set, measured 2026-12-08)

40 findings per paper; all far below the 3 min/paper limit. Cost: **$0**
in offline mode.

| Paper | Runtime |
|---|---|
| Meigs 2008 (Type 2 Diabetes) | 1.12 s |
| Cohen 2018 (CancerSEEK) | 3.27 s |
| Strittmatter 1993 (APOE / Alzheimer) | 0.54 s |
| Parsons 2008 (Glioblastoma) | 1.03 s |
| Mathys 2019 (Alzheimer, single-cell) | 45.02 s |

Validation: a synthetic control test covering the four internal cases
(supported / exaggerated / unsupported / contradicted) passes **4/4**.
Across the 5 public papers (local run): **121 Verified · 0 Contradicted
· 71 Cannot be assessed** (192 findings). The public Kaggle notebook
run gives 127 · 0 · 51 over 178 findings (its PDF text extraction
differs slightly).

## Documented failure case

During development the system emitted false **Contradicted** verdicts
that verification caught and fixed before delivery. In Cohen 2018 it
compared the 812-person control cohort against "82", which was not a
study figure but a sample identifier ("INDI 082"); in Mathys 2019 it
compared the 48 individuals against a subgroup of 24, when the evidence
itself states 24 + 24 = 48. The guards added in v4.3 — identifiers are
never compared as figures, and subgroup parts are checked against the
total before any contradiction is emitted — and both findings now verify
as **Verified** with their evidence. A third case (Meigs 2008, v4)
excluded durations from numeric comparisons and limited the second
retrieval pass to confirming only, never contradicting.

## Kaggle notebook

The full system also runs as a public Kaggle notebook that processes
every folder containing a `paper.pdf` under `/kaggle/input`:
<https://www.kaggle.com/code/renatotavarez/ai-robotix-verificador-de-art-culos>

## License & credits

The system code is released under the **MIT License**. The papers and
their data files belong to their respective authors and publishers and
are used only as the hackathon's evaluation collection; they are not
redistributed here.
