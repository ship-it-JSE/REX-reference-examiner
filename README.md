# REX — Reference Examiner

REX checks whether the references cited in published articles match real records in
Crossref and PubMed. It finds articles through PubMed, collects each article's
reference list, looks every reference up in Crossref and PubMed, and gives each
reference a verdict. Results are written to an Excel workbook, and every database
response is saved as evidence.

Citation details (title, authors, year) can only be checked where the article's own
citation text is available. Some reference lists come from the databases themselves
(PubMed's linked references, Europe PMC's matched references), and those carry the
database's record rather than the authors' citation.

REX is rule-based: the same inputs and database responses always give the same
verdicts.

This repository contains the version used in the audit of clinical trial articles in
clinical neurology journals (manuscript under review).

## How it works

1. **Find articles** in PubMed by journal, publication date and publication type.
2. **Collect each reference list** from Europe PMC and PubMed, falling back to PMC
   full text, the publisher's web page, Crossref or a PDF (via GROBID) when those
   lists look incomplete.
3. **Look up each reference** by DOI in Crossref, by PMID in PubMed, and by title in
   both.
4. **Compare** the title, authors, year and journal with the best matching record.
5. **Assign a verdict:** `VERIFIED`, or one of `CANDIDATE_MISMATCH`, `UNCERTAIN`,
   `UNVERIFIED`, `NON_INDEXABLE_SOURCE` or `EXTRACTION_SPARSE` for manual review.

Any verdict other than `VERIFIED` flags a reference for a person to check; it is not
a finding on its own. The full matching rules and thresholds are in
[docs/METHODS.md](docs/METHODS.md).

## Installation

Tested with Python 3.14.

```bash
git clone https://github.com/ship-it-JSE/REX-reference-examiner.git
cd REX-reference-examiner
python3 -m venv .venv
source .venv/bin/activate        # Windows: .venv\Scripts\activate
pip install -r requirements.txt
```

To install the exact package versions from the audit environment, use
`pip install -r requirements-lock.txt` instead.

## Usage

Copy the example settings file and edit it:

```bash
cp reference_verification_config.example.yaml reference_verification_config.yaml
```

- Under `article_query`, set the journals (as PubMed indexes them), the date range and,
  optionally, a publication type such as `Clinical Trial`.
- In `api.user_agent`, replace `YOUR_EMAIL_HERE@example.com` with your contact email
  (requested by Crossref and NCBI).
- Optionally add an NCBI API key in `api.pubmed_api_key` for faster PubMed access.

Then run a small test, followed by the full search:

```bash
python rex_pubmed_pipeline.py --sample-per-journal 3
python rex_pubmed_pipeline.py
```

| Option | Effect |
|---|---|
| `--config PATH` | Settings file (default `reference_verification_config.yaml`) |
| `--sample-per-journal N` | Search each journal separately, up to N articles each |
| `--journals "A,B"` | Override the journal list in the settings file |
| `--resume` | Continue a previous run, skipping articles already processed |

The optional PDF fallback needs article PDFs in `input_pdf_dir` and a running
[GROBID](https://github.com/kermitt2/grobid) server:

```bash
docker run -d -p 8070:8070 lfoppiano/grobid:0.8.0
```

## Output

- **Excel workbook** (`output/reference_validation.xlsx`): an `Article Summary` sheet
  with one row per article, and one sheet per journal with one row per reference,
  including the extracted fields, lookup results and verdict.
- **Intermediate files** (`intermediate/`): the same data as JSON Lines, plus the
  matched record and similarity score for each reference.
- **Cache** (`cache/`): every database response, one JSON file per request. A run
  reuses this cache, so use a new folder for fresh lookups.
- **Log** (`logs/reference_verification.log`).

## Audit version

The audit ran between 13 July and 4 August 2026. `rex_pubmed_pipeline.py` in this
repository (tag `v1.0`) is the file that ran, with a final newline added on upload.

| | SHA-256 |
|---|---|
| `rex_pubmed_pipeline.py` as stored here | `6232fecabb7cbefa5da46a40d2ff7833ee1327e55fae7ed061d1915c64ce575d` |
| Without the final newline (the file that ran) | `ba8f41a8a7b3a68509d08720e27ee013c4c73a52164560c3895478882ef5f02c` |

```bash
python3 -c "import hashlib; d=open('rex_pubmed_pipeline.py','rb').read(); print(hashlib.sha256(d).hexdigest()); print(hashlib.sha256(d.rstrip(b'\n')).hexdigest())"
```

To hash the file exactly as stored in the repository, independent of line-ending
settings on your system:

```bash
git show v1.0:rex_pubmed_pipeline.py | shasum -a 256
```

- **Environment:** Python 3.14.6, with the packages in `requirements-lock.txt`
  (recorded on 31 October 2026, after the runs).
- **Search:** publication type `Clinical Trial`; publication dates 2025/01/01 –
  2026/01/01 for the study journals and 2017/01/01 – 2018/01/01 for the control
  journals (listed in the manuscript); `--sample-per-journal 150` for every journal.
  No journal reached the cap (the largest had 101 articles).
- **Settings:** the thresholds and retrieval settings in
  `reference_verification_config.example.yaml`. Only request timing and saving
  differed: an NCBI API key, `pubmed_rate_limit_seconds` 0.11,
  `crossref_rate_limit_seconds` 0.5, `network_outage_max_wait_seconds` 3000 and
  `flush_excel_every_n_articles` 10. The PDF fallback ran against a local GROBID
  server; the PDFs are copyrighted and not included.

Because PubMed, Crossref, Europe PMC and publisher pages change over time, a new run
will not reproduce the audit's results exactly.

## Known issues in v1.0

An independent review of v1.0 found four issues. The code is kept unchanged as the
version that ran, and fixes will be released in a later version. Each issue was
checked against the audit's saved database responses and logs; none changes any
reported number.

- A PMID for which PubMed returns an error record is counted as `VERIFIED`. In the
  audit this affected 3 references, all from PubMed's own reference lists.
- The PMC full-text parser also counts in-text citation markers as references. PMC
  full text was never used as a reference source in the audit.
- A request that still fails after its retries is treated as "not found". No verdict
  in the audit depended on a failed request.
- An article whose processing fails is left out of the output. No article was left
  out in the audit.

## Citation

If you use REX in your research, please cite the associated paper. The citation and
DOI will be added here once it is published.

## License

Released under the [MIT License](LICENSE). REX depends on
[PyMuPDF](https://github.com/pymupdf/PyMuPDF), which is licensed separately under
AGPL-3.0.
