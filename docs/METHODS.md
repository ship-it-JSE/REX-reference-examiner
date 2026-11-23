# REX 1.0 matching rules

This document describes exactly what `rex_pubmed_pipeline.py` does at each step.
Setting names refer to `reference_verification_config.yaml`. Values in brackets are
those in the example settings file. The thresholds and retrieval settings there are
the ones used in the audit.

## 1. Finding articles

REX searches PubMed (E-utilities `esearch`) with:

```
("<journal>"[Journal] OR ...) AND ("<start>"[Date - Publication] : "<end>"[Date - Publication]) AND "<type>"[Publication Type]
```

A blank journal list or publication type is left out, and a blank start or end date
leaves that end of the range open. Results are sorted by publication date.

- With `--sample-per-journal N`, each journal is searched separately and gives at
  most N articles.
- Without it, all journals are searched together, up to `max_articles` (0 means no
  limit).

REX then fetches each article's PubMed record (`esummary`) for its title, journal,
date and DOI.

## 2. Collecting each article's reference list

REX can read a reference list from six sources:

1. **Europe PMC** reference list for the article's PMID.
2. **PubMed.** REX combines two parts: the cited articles that PubMed links by PMID
   (`elink`, `pubmed_pubmed_refs`, with details from `esummary`), and the citations in
   the article's PubMed XML record (`efetch`, `ReferenceList`) that are not already
   among the linked ones.
3. **PMC full text** (JATS XML from Europe PMC), when the article has a PMCID.
4. **Publisher web page.** REX tries up to 5 addresses: those in the article's
   Crossref record, then `https://doi.org/<DOI>`. It reads list items inside an `<ol>` or `<ul>`
   whose `id` or `class` contains "ref". Items shorter than 20 characters are skipped.
   The first page that gives at least `publisher_html_min_references` (5) items is
   used.
5. **Crossref** reference list deposited by the publisher. An entry that has a DOI but
   no title or citation text is filled in from that DOI's Crossref record.
6. **GROBID**, from a PDF of the article.

Below, "short" means fewer references than `structured_low_count_threshold` (35).

**Which sources are fetched.**

- Europe PMC is always fetched.
- PubMed is fetched for every article when `always_crosscheck_structured_sources` is
  true (true). Otherwise only when Europe PMC's list is empty or short.
- PMC full text (if `enable_pmc_jats`), the publisher page (if
  `enable_publisher_html`) and Crossref are fetched only when Europe PMC and PubMed
  gave no list, or their longer list is short.

**Which list is used.**

- With `prefer_pubmed_reference_list` (true), PubMed's list is used whenever there is
  one. Otherwise REX uses the first non-empty list in the order above.
- A chosen PubMed list never counts as short unless `expand_when_pubmed_available`
  is true (false). So by default a PubMed list is used as it is.
- If the chosen list is short and `merge_structured_sources_on_low_count` is true
  (true), REX combines all the lists it fetched, removes duplicates, and keeps the
  result if it is longer.
- If the chosen list was short and `allow_pdf_fallback` is true (true), REX also tries
  the PDF fallback, even if combining made the list longer. With
  `merge_pdf_fallback_on_low_count` (true), the PDF's references are added without
  duplicates if that makes the list longer. When it is false, the PDF's list replaces
  the chosen list if it is longer.
- If no other source gave a list, REX uses the PDF's list alone (when
  `allow_pdf_fallback` is true).
- `max_references_per_article` (0, no limit) keeps only the first N references.

**The PDF fallback.** REX looks for a PDF of the article in `input_pdf_dir`,
including subfolders. A file whose name contains the article's PMID or DOI is used
first. Otherwise REX reads each PDF's DOI and title from its metadata and first page.
It uses a PDF with the same DOI, or one whose title has a similarity of at least 0.94
to the article's (0.03 is added when the year matches). It sends that PDF to the
GROBID server at `grobid_url` (`/api/processReferences`, with
`consolidateCitations=0` and `includeRawCitations=1`).

**Duplicates.** Two entries from different sources are compared like this:

- If both have a DOI, they are the same reference only if the DOIs are equal.
- Otherwise, if both have a PMID, they are the same only if the PMIDs are equal.
- Otherwise, they are the same if their titles (or citation text, when there is no
  title) have a similarity of at least 0.88, and their years, when both are known,
  differ by no more than 1.

## 3. Reading each reference's details

REX uses the fields each source provides. When the title, authors, year, DOI or PMID
is blank, REX reads it from the citation text:

| Field | Rule |
|---|---|
| Reference number | A leading `[n]`, `(n)`, `n.`, `n)` or `n]` (up to 3 digits) is taken off |
| DOI | The first text matching `10.` + 4–9 digits + `/` + letters, digits and `-._;()/:` |
| PMID | `PMID` followed by 4–10 digits |
| Year | The first four-digit number from 1900 to 2099 |
| Authors | Only the first author: the capitalised word at the start of the citation |
| Title | Text in straight double quotes (`"`), if at least 15 characters. Otherwise the citation is split at each full stop followed by a space, and the title is the first piece after the first that has at least 3 words and does not contain "doi", "pmid", "pmcid", "available at", "accessed" or "epub". If none qualifies, the second piece (or the only one) |

The first author used in searches is the one read from the citation text. If there is
none, it is the first surname in the source's author list, in lower case.

DOIs are cleaned before use: a `doi.org` prefix and spaces are removed, typographic
dashes become hyphens, trailing `) . , ; : ] } > /` are removed, and the DOI is made
lower case.

## 4. Looking each reference up

**A reference with no title, no citation text and no DOI or PMID** cannot be searched.
It is marked `EXTRACTION_SPARSE`. If it has a first author, REX lists up to 5
Crossref records by that author (from the same year, when the year is known) for a
reviewer to look at. These do not affect the verdict.

**Identifiers.** A DOI is looked up in Crossref (`/works/<doi>`). A PMID is looked up
in PubMed (`esummary`). Each result is `VERIFIED` if a record comes back, `NOT_FOUND`
if not, and `NOT_PROVIDED` if the reference has no DOI or PMID.

**Searches.** Every reference with a title is searched, whether or not an identifier
resolved. "Scores well" below means a candidate scores at least
`uncertain_similarity` (0.75).

1. Crossref title search, with the first author when known (`query.title`,
   `query.author`). `max_crossref_results` (5) results. Always run.
2. Crossref title search without the author, 8 results (or `max_crossref_results` if
   higher). Run if no candidate from step 1 scores well.
3. PubMed search for `"<title>"[Title] AND "<first author>"[Author] AND "<year>"[Date - Publication]`,
   leaving out any part that is missing. `max_pubmed_results` (5) results. Always run.
4. PubMed search for `"<title>"[Title]` alone, 10 results (or `max_pubmed_results` if
   higher). Run if no candidate from step 3 scores well.
5. Run if no Crossref or PubMed candidate so far scores well: a PubMed search with the
   title as free text (no field tag), 10 results, and a Crossref search with the
   whole citation text (`query.bibliographic`), 8 results (or the settings above if
   higher).

A later search replaces the best Crossref or best PubMed candidate only if it scores
higher.

**Scoring candidates.** A candidate's score is its title similarity to the reference's
title or to the full citation text, whichever is higher. A Crossref candidate gets
0.03 more when its year equals the cited year (up to 1.0). To choose between
candidates, REX adds 0.05 when the authors match and subtracts 0.08 when they do not.
That adjustment is used only for choosing; it is not part of the stored score.

**The record compared.** If the DOI resolved, the Crossref record for that DOI is
compared. If only the PMID resolved, the PubMed record is compared. The best search
candidate replaces it if it scores higher. With no resolved identifier, the best
search candidate is compared. When the best Crossref and PubMed candidates score the
same, Crossref's is used.

## 5. Comparing fields

**Title similarity** is Python's `difflib.SequenceMatcher` ratio between the two
titles after normalising them: lower case, HTML entities and tags removed, ligatures
expanded, typographic dashes made hyphens, a hyphen followed by a space inside a word
removed (as in a line-break hyphen), other punctuation except hyphens replaced by
spaces, and spaces collapsed. If the shorter title is at least 35 characters long, at
least 70% as long as the other, and contained in it, the score is raised to at least
0.93.

| Field | MATCH | In between | NO_MATCH | NO_DATA |
|---|---|---|---|---|
| Title | Similarity ≥ `strong_similarity` (0.90) | `PARTIAL`: ≥ `uncertain_similarity` (0.75), or one title missing | Below 0.75 | Both missing |
| Authors | Shared surnames are ≥ 50% of the shorter list, or ≥ 2 are shared | `PARTIAL`: 1 shared, below 50% | None shared | Either list missing |
| Year | Same year | `CLOSE`: within `year_tolerance` (1). `PARTIAL`: a year that is not a number | Further apart | Either missing |
| Journal | Equal, or one contains the other (spaces removed) | `PARTIAL`: similarity ≥ 0.80 | Otherwise | Either missing |

If the title is `NO_MATCH`, REX also compares the full citation text with the record's
title and keeps whichever scores higher.

Surnames are taken from author lists split at commas, semicolons and "and", after
removing "et al". In "Surname Initials" form (a final word of up to 4 capital
letters), the first word is the surname; otherwise the last word is. Candidate
records contribute their first 8 authors.

## 6. Verdicts

The rules are applied in this order. The first that fits gives the verdict.

| Order | Condition | Verdict |
|---|---|---|
| 1 | The DOI or PMID attached to the reference resolved to a record | `VERIFIED` |
| 2 | Title `MATCH`, and authors or year `NO_MATCH` | `CANDIDATE_MISMATCH` |
| 3 | Title `MATCH`, authors `MATCH`, `PARTIAL` or `NO_DATA`, and year `MATCH`, `CLOSE`, `PARTIAL` or `NO_DATA` | `VERIFIED` |
| 4 | Title `MATCH` or `PARTIAL`, and any of: authors `MATCH` or `PARTIAL`; year `MATCH`, `CLOSE` or `PARTIAL`; journal `MATCH` or `PARTIAL` | `UNCERTAIN` |
| 5 | Any of title, authors, year or journal is `PARTIAL` or `CLOSE` | `UNCERTAIN` |
| 6 | Anything else | `UNVERIFIED` |

Under rule 1, a reference whose DOI or PMID resolves is `VERIFIED` without checking
whether its title, authors or year agree with that record. Those comparisons are still
made and reported in the output. The identifier may have been given by the authors or
added by a database when it matched the reference (PubMed's linked references,
Europe PMC, or Crossref).

The journal comparison is used in rules 4 and 5 but is not written to the workbook or
the JSON Lines files.

A reference given `CANDIDATE_MISMATCH`, `UNCERTAIN` or `UNVERIFIED` becomes
`NON_INDEXABLE_SOURCE` when its citation text contains any of these:

- a version number such as `v5.0` or `version 2`
- `available at:`, `presented at`, `annual meeting`, `poster`, `conference abstract`
- `guideline(s)`, `criteria`, `protocol`, `handbook`, `manual`, `monograph`
- the whole words `who`, `fda`, `ema`, `nice`, `mrc` or `ctcae` in lower case. This
  one pattern is case-sensitive, so it matches the ordinary word "who" but not "WHO"
- `stationary office`, `department of health`, `technical report`, `.pdf`

All patterns except the lower-case words ignore case.

Every verdict other than `VERIFIED` is a reason for a person to look at the
reference, not a finding. Automated matching cannot tell a fabricated reference from
a citation error, an extraction error, or a source the databases do not index.

## Requests and caching

- **Spacing.** Requests to each service are spaced by `crossref_rate_limit_seconds`
  (1.0), `pubmed_rate_limit_seconds` (0.34) and `europe_pmc_rate_limit_seconds`
  (0.25). Publisher pages share Crossref's spacing, with at least 0.5 seconds. PMC
  full text uses Europe PMC's. The NCBI key is added to PubMed requests when set.
  GROBID requests are not spaced or retried, and wait up to 180 seconds.
- **Retries.** Each request waits up to `timeout_seconds` (30) for an answer.
  - HTTP 429 (too many requests): wait and try again. The wait is
    `retry_backoff_seconds` (2.0) × the attempt number, and for JSON requests at least
    the server's `Retry-After`.
  - Any other 4xx answer, such as 404: no retry.
  - Other errors: up to `max_retries` (4) attempts in all, with the same waits.
  - No answer at all (connection error or timeout): REX checks every
    `network_outage_poll_seconds` (30) whether Crossref can be reached, for up to
    `network_outage_max_wait_seconds` (2400). Once it can, the request is repeated
    without counting as an attempt. If it cannot, the attempt counts.
- **Cache.** Every successful response, except GROBID's, is saved in `cache_dir`, one JSON file per
  request, with the request's address, parameters, time and status code. Before
  making any request, REX checks this cache. A run with the same cache folder
  therefore reuses the stored answers; use a new folder for fresh lookups. Failed
  requests are not saved, and within one run a failed request is not tried again.
  The parameters saved include the NCBI key when one is set, so remove it before
  sharing a cache.
- **Errors.** If anything fails while processing an article, REX logs it, skips that
  article and continues.
