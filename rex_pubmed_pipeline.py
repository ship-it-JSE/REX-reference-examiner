from __future__ import annotations

import argparse
import html
import hashlib
import json
import logging
import re
import time
import xml.etree.ElementTree as ET
from dataclasses import dataclass
from difflib import SequenceMatcher
from pathlib import Path
from typing import Dict, List, Optional, Tuple
from urllib.parse import urlparse

import fitz
import openpyxl
import requests
import yaml


LOGGER = logging.getLogger("reference_verification")

ILLEGAL_XLSX_CHARS = re.compile(r"[\x00-\x08\x0B\x0C\x0E-\x1F]")
DOI_PATTERN = re.compile(r"10\.\d{4,9}/[-._;()/:A-Z0-9]+", re.IGNORECASE)
PMID_PATTERN = re.compile(r"\bPMID\s*[:#]?\s*(\d{4,10})\b", re.IGNORECASE)
YEAR_PATTERN = re.compile(r"\b(19\d{2}|20\d{2})\b")
TEI_NS = "{http://www.tei-c.org/ns/1.0}"


@dataclass
class ArticleRecord:
    article_id: str
    pmid: str
    doi: str
    title: str
    authors: str
    journal: str
    publication_date: str
    article_type: str


@dataclass
class ParsedReference:
    reference_number: str
    raw_reference_text: str
    extracted_doi: str
    extracted_pmid: str
    extracted_title: str
    extracted_year: str
    first_author: str


def clean_doi(doi: str) -> str:
    if not doi:
        return ""
    cleaned = doi.strip()
    cleaned = re.sub(r"^https?://(?:dx\.)?doi\.org/", "", cleaned, flags=re.IGNORECASE)
    cleaned = re.sub(r"\s+", "", cleaned)
    # Some publisher-deposited Crossref/GROBID/PMC records use typographic
    # hyphen variants inside the DOI (copy-paste artifacts from PDF text)
    # instead of a plain ASCII hyphen. Left alone, these look like valid DOIs
    # but 404 on every lookup even when the real DOI is resolvable.
    for dash in ("‐", "‑", "‒", "–", "—"):
        cleaned = cleaned.replace(dash, "-")
    cleaned = cleaned.rstrip(").,;:]}>/")
    return cleaned.lower()


def normalize_text(value: str) -> str:
    lowered = html.unescape(value or "").lower()
    lowered = re.sub(r"<[^>]+>", " ", lowered)
    lowered = (
        lowered.replace("\ufb00", "ff")
        .replace("\ufb01", "fi")
        .replace("\ufb02", "fl")
        .replace("\ufb03", "ffi")
        .replace("\ufb04", "ffl")
        .replace("\u2010", "-")
        .replace("\u2011", "-")
        .replace("\u2012", "-")
        .replace("\u2013", "-")
        .replace("\u2014", "-")
    )
    lowered = re.sub(r"(?<=\w)-\s+(?=\w)", "", lowered)
    # \w (Unicode-aware in Python 3) keeps accented/non-Latin letters, e.g.
    # "Gélinas" or "François" — the old a-z0-9-only pattern stripped those
    # entirely, silently breaking similarity/identity comparisons for any
    # non-ASCII author name, title, or journal name.
    lowered = re.sub(r"[^\w\s-]", " ", lowered)
    lowered = re.sub(r"\s+", " ", lowered)
    return lowered.strip()


def similarity_score(a: str, b: str) -> float:
    if not a or not b:
        return 0.0
    norm_a = normalize_text(a)
    norm_b = normalize_text(b)
    if not norm_a or not norm_b:
        return 0.0
    ratio = SequenceMatcher(None, norm_a, norm_b).ratio()
    shorter, longer = (norm_a, norm_b) if len(norm_a) <= len(norm_b) else (norm_b, norm_a)
    length_ratio = (len(shorter) / len(longer)) if longer else 0.0
    # Only treat "shorter is a substring of longer" as strong evidence when the
    # shorter string is close to the full length of the longer one (e.g. a subtitle
    # was dropped). A short generic fragment coincidentally embedded in a much
    # longer, unrelated title should not get boosted toward an automatic MATCH.
    if len(shorter) >= 35 and length_ratio >= 0.7 and shorter in longer:
        ratio = max(ratio, 0.93)
    return ratio


def safe_int(value) -> Optional[int]:
    try:
        return int(value)
    except Exception:
        return None


def normalize_author_last_names(author_text: str) -> List[str]:
    text = re.sub(r"\bet\s+al\b", "", author_text or "", flags=re.IGNORECASE)
    # Split on comma as well as semicolon/'and'. This pipeline's actual author-list
    # sources (Europe PMC's authorString, PubMed's author list, most publisher-HTML
    # citations) use NLM/Vancouver style, where a comma separates DIFFERENT authors
    # ("Barro C, Healy BC, Liu Y, ..."), not surname-from-given-name within one
    # author. The rarer inverted "Surname, Firstname" single-author format still
    # degrades gracefully here — see the fallback comment below.
    raw_parts = re.split(r",|;|\band\b", text)
    last_names: List[str] = []
    for part in raw_parts:
        chunk = re.sub(r"\([^)]*\)", " ", part)
        # \w keeps accented/non-Latin letters (e.g. "Gélinas") instead of
        # stripping them to a blank — see matching comment in normalize_text.
        chunk = re.sub(r"[^\w,\-\s]", " ", chunk)
        chunk = re.sub(r"\s+", " ", chunk).strip(" ,.")
        if not chunk:
            continue
        bits = chunk.split()
        if not bits:
            continue
        if len(bits) == 1:
            candidate = bits[0]
        elif bits[-1].isupper() and len(bits[-1]) <= 4:
            # Citation-style "Surname Initials" (e.g. "Ramanan M",
            # "Walek KW") — PubMed and Europe PMC both format author
            # strings this way. A short, all-caps trailing token is an
            # initials block, not a surname, so the surname is the FIRST
            # token here — the opposite of genuine "Firstname Lastname"
            # order (e.g. Crossref's "Mahesh Ramanan"), where the last
            # token is the real surname and won't be all-caps.
            candidate = bits[0]
        else:
            candidate = bits[-1]
        candidate = normalize_text(candidate)
        if candidate:
            last_names.append(candidate)
    return last_names


def author_match_result(cited_authors: str, matched_authors: str) -> str:
    cited = set(normalize_author_last_names(cited_authors))
    matched = set(normalize_author_last_names(matched_authors))
    if not cited and not matched:
        return "NO_DATA"
    if not cited or not matched:
        return "NO_DATA"
    overlap = cited & matched
    if not overlap:
        return "NO_MATCH"
    coverage = len(overlap) / max(1, min(len(cited), len(matched)))
    if coverage >= 0.5 or len(overlap) >= 2:
        return "MATCH"
    return "PARTIAL"


def year_match_result(cited_year: str, matched_year: str, tolerance: int) -> str:
    if not cited_year and not matched_year:
        return "NO_DATA"
    if not cited_year or not matched_year:
        return "NO_DATA"
    cited = safe_int(cited_year)
    matched = safe_int(matched_year)
    if cited is None or matched is None:
        return "PARTIAL"
    if cited == matched:
        return "MATCH"
    if abs(cited - matched) <= tolerance:
        return "CLOSE"
    return "NO_MATCH"


def title_match_result(cited_title: str, matched_title: str, strong_threshold: float, uncertain_threshold: float) -> Tuple[str, float]:
    if not cited_title and not matched_title:
        return "NO_DATA", 0.0
    if not cited_title or not matched_title:
        return "PARTIAL", 0.0
    score = similarity_score(cited_title, matched_title)
    if score >= strong_threshold:
        return "MATCH", round(score, 4)
    if score >= uncertain_threshold:
        return "PARTIAL", round(score, 4)
    return "NO_MATCH", round(score, 4)


def journal_match_result(cited_journal: str, matched_journal: str) -> str:
    if not cited_journal and not matched_journal:
        return "NO_DATA"
    if not cited_journal or not matched_journal:
        return "NO_DATA"
    cited = normalize_text(cited_journal).replace(" ", "")
    matched = normalize_text(matched_journal).replace(" ", "")
    if not cited or not matched:
        return "PARTIAL"
    if cited == matched or cited in matched or matched in cited:
        return "MATCH"
    if SequenceMatcher(None, cited, matched).ratio() >= 0.8:
        return "PARTIAL"
    return "NO_MATCH"


def xlsx_safe(value):
    if value is None:
        return ""
    if isinstance(value, (int, float)):
        return value
    return ILLEGAL_XLSX_CHARS.sub("", str(value))


class RateLimiter:
    def __init__(self) -> None:
        self._last_call: Dict[str, float] = {}

    def wait(self, key: str, interval_seconds: float) -> None:
        if interval_seconds <= 0:
            return
        now = time.time()
        last = self._last_call.get(key)
        if last is None:
            self._last_call[key] = now
            return
        remaining = interval_seconds - (now - last)
        if remaining > 0:
            time.sleep(remaining)
        self._last_call[key] = time.time()


class LocalAPICache:
    def __init__(self, cache_root: Path) -> None:
        self.cache_root = cache_root
        self.cache_root.mkdir(parents=True, exist_ok=True)

    def _cache_file(self, service: str, key: str) -> Path:
        safe_service = re.sub(r"[^A-Za-z0-9_.-]", "_", service)
        digest = hashlib.sha1(key.encode("utf-8")).hexdigest()
        folder = self.cache_root / safe_service
        folder.mkdir(parents=True, exist_ok=True)
        return folder / f"{digest}.json"

    def get(self, service: str, key: str) -> Optional[dict]:
        path = self._cache_file(service, key)
        if not path.exists():
            return None
        try:
            return json.loads(path.read_text(encoding="utf-8"))
        except Exception:
            LOGGER.warning("Cache read failed for %s", path)
            return None

    def set(self, service: str, key: str, payload: dict) -> Path:
        path = self._cache_file(service, key)
        path.write_text(json.dumps(payload, ensure_ascii=True, indent=2), encoding="utf-8")
        return path


class QueryClients:
    def __init__(self, config: dict, cache: LocalAPICache, limiter: RateLimiter) -> None:
        self.config = config
        self.cache = cache
        self.limiter = limiter
        self.session = requests.Session()

        api_cfg = config["api"]
        self.timeout = api_cfg.get("timeout_seconds", 30)
        self.crossref_base_url = api_cfg.get("crossref_base_url", "https://api.crossref.org")
        self.pubmed_search_url = api_cfg.get(
            "pubmed_esearch_url",
            "https://eutils.ncbi.nlm.nih.gov/entrez/eutils/esearch.fcgi",
        )
        self.pubmed_summary_url = api_cfg.get(
            "pubmed_esummary_url",
            "https://eutils.ncbi.nlm.nih.gov/entrez/eutils/esummary.fcgi",
        )
        self.pubmed_elink_url = api_cfg.get(
            "pubmed_elink_url",
            "https://eutils.ncbi.nlm.nih.gov/entrez/eutils/elink.fcgi",
        )
        self.pubmed_fetch_url = api_cfg.get(
            "pubmed_efetch_url",
            "https://eutils.ncbi.nlm.nih.gov/entrez/eutils/efetch.fcgi",
        )
        self.europe_pmc_base_url = api_cfg.get(
            "europe_pmc_base_url",
            "https://www.ebi.ac.uk/europepmc/webservices/rest",
        )
        self.crossref_interval = float(api_cfg.get("crossref_rate_limit_seconds", 1.0))
        self.pubmed_interval = float(api_cfg.get("pubmed_rate_limit_seconds", 0.34))
        self.pubmed_api_key = str(api_cfg.get("pubmed_api_key", "") or "")
        self.europe_pmc_interval = float(api_cfg.get("europe_pmc_rate_limit_seconds", 0.25))

        # How patiently to ride out a real network outage (e.g. the machine
        # loses WiFi entirely for a while) versus a single bad request. These
        # only kick in on connection-level failures (no response received at
        # all) — an ordinary HTTP error response means the network is fine.
        self.network_outage_poll_seconds = float(api_cfg.get("network_outage_poll_seconds", 30.0))
        self.network_outage_max_wait_seconds = float(api_cfg.get("network_outage_max_wait_seconds", 2400.0))

        self.headers = {
            "User-Agent": api_cfg.get(
                "user_agent",
                "ReferenceVerifier/2.0 (mailto:research@example.com)",
            )
        }
        self._memo: Dict[str, dict] = {}

    def _wait_for_network_recovery(self) -> bool:
        waited = 0.0
        LOGGER.warning(
            "Network appears unreachable — pausing and rechecking every %.0fs (will keep trying for up to %.0f minutes before giving up on this request)",
            self.network_outage_poll_seconds,
            self.network_outage_max_wait_seconds / 60,
        )
        while waited < self.network_outage_max_wait_seconds:
            time.sleep(self.network_outage_poll_seconds)
            waited += self.network_outage_poll_seconds
            try:
                self.session.get(self.crossref_base_url, timeout=10)
                LOGGER.info("Network connectivity restored after %.0fs — resuming", waited)
                return True
            except Exception:
                continue
        LOGGER.warning(
            "Network still unreachable after %.0f minutes — giving up on this request for now",
            self.network_outage_max_wait_seconds / 60,
        )
        return False

    def _request_text(
        self,
        service: str,
        url: str,
        params: Optional[dict],
        rate_limit_key: str,
        interval_seconds: float,
        cache_key: str,
        accept_header: str,
    ) -> Tuple[Optional[str], str]:
        memo_key = f"{service}|{cache_key}"
        if memo_key in self._memo:
            cached = self._memo[memo_key]
            return cached.get("response_text"), cached.get("cache_path", "")

        cached = self.cache.get(service, cache_key)
        if cached is not None:
            self._memo[memo_key] = cached
            return cached.get("response_text"), cached.get("cache_path", "")

        if rate_limit_key == "pubmed" and self.pubmed_api_key and params is not None:
            params = {**params, "api_key": self.pubmed_api_key}

        self.limiter.wait(rate_limit_key, interval_seconds)
        payload = {
            "service": service,
            "url": url,
            "params": params or {},
            "fetched_at": time.strftime("%Y-%m-%dT%H:%M:%SZ", time.gmtime()),
            "status_code": None,
            "error": None,
            "response_text": None,
            "cache_path": "",
        }

        max_attempts = int(self.config.get("api", {}).get("max_retries", 4))
        backoff = float(self.config.get("api", {}).get("retry_backoff_seconds", 2.0))

        req_headers = dict(self.headers)
        req_headers["Accept"] = accept_header

        attempt = 1
        while attempt <= max_attempts:
            try:
                response = self.session.get(url, params=params, headers=req_headers, timeout=self.timeout)
                payload["status_code"] = response.status_code
                if response.status_code == 429 and attempt < max_attempts:
                    time.sleep(backoff * attempt)
                    attempt += 1
                    continue
                response.raise_for_status()
                payload["response_text"] = response.text
                payload["error"] = None
                break
            except requests.exceptions.HTTPError as exc:
                payload["error"] = str(exc)
                status = payload.get("status_code")
                # A permanent client error (404, 400, 403, ...) means the
                # server responded — the network is fine, and retrying the
                # exact same request will not produce a different result.
                # Fail immediately instead of burning the full retry/backoff
                # budget (which used to add ~12+ wasted seconds per dead URL,
                # and there are thousands of these across a full batch run).
                if status is not None and 400 <= status < 500 and status != 429:
                    LOGGER.info("Permanent client error (%s) for %s — not retrying", status, url)
                    break
                if attempt < max_attempts:
                    time.sleep(backoff * attempt)
                    attempt += 1
                    continue
                LOGGER.warning("API request failed for %s: %s", url, exc)
                break
            except (requests.exceptions.ConnectionError, requests.exceptions.Timeout) as exc:
                # No response at all — this looks like the network itself is
                # down (e.g. WiFi dropped) rather than a problem with this
                # specific request. Pause and wait for connectivity to come
                # back rather than failing fast, so an unattended overnight
                # run can ride out a temporary outage instead of racing
                # through the remaining queue marking everything "failed".
                payload["error"] = str(exc)
                if self._wait_for_network_recovery():
                    continue  # network's back — retry this same request without spending an attempt
                if attempt < max_attempts:
                    time.sleep(backoff * attempt)
                attempt += 1
                continue
            except Exception as exc:
                payload["error"] = str(exc)
                if attempt < max_attempts:
                    time.sleep(backoff * attempt)
                    attempt += 1
                    continue
                LOGGER.warning("API request failed for %s: %s", url, exc)
                break

        # Only persist to the on-disk cache on success. A cached failure would
        # otherwise be replayed forever (including across --resume runs)
        # instead of being retried, silently turning one transient network
        # error into a permanent "no data" for that key.
        cache_path_str = ""
        if payload["error"] is None:
            cache_path = self.cache.set(service, cache_key, payload)
            payload["cache_path"] = str(cache_path)
            self.cache.set(service, cache_key, payload)
            cache_path_str = str(cache_path)
        self._memo[memo_key] = payload
        return payload.get("response_text"), cache_path_str

    def _request_json(
        self,
        service: str,
        url: str,
        params: Optional[dict],
        rate_limit_key: str,
        interval_seconds: float,
        cache_key: str,
    ) -> Tuple[Optional[dict], str]:
        memo_key = f"{service}|{cache_key}"
        if memo_key in self._memo:
            cached = self._memo[memo_key]
            return cached.get("response_json"), cached.get("cache_path", "")

        cached = self.cache.get(service, cache_key)
        if cached is not None:
            self._memo[memo_key] = cached
            return cached.get("response_json"), cached.get("cache_path", "")

        if rate_limit_key == "pubmed" and self.pubmed_api_key and params is not None:
            params = {**params, "api_key": self.pubmed_api_key}

        self.limiter.wait(rate_limit_key, interval_seconds)
        payload = {
            "service": service,
            "url": url,
            "params": params or {},
            "fetched_at": time.strftime("%Y-%m-%dT%H:%M:%SZ", time.gmtime()),
            "status_code": None,
            "error": None,
            "response_json": None,
            "cache_path": "",
        }

        max_attempts = int(self.config.get("api", {}).get("max_retries", 4))
        backoff = float(self.config.get("api", {}).get("retry_backoff_seconds", 2.0))

        attempt = 1
        while attempt <= max_attempts:
            try:
                response = self.session.get(url, params=params, headers=self.headers, timeout=self.timeout)
                payload["status_code"] = response.status_code
                if response.status_code == 429 and attempt < max_attempts:
                    wait_seconds = backoff * attempt
                    retry_after = response.headers.get("Retry-After", "")
                    try:
                        if retry_after:
                            wait_seconds = max(wait_seconds, float(retry_after))
                    except Exception:
                        pass
                    time.sleep(wait_seconds)
                    attempt += 1
                    continue
                response.raise_for_status()
                payload["response_json"] = response.json()
                payload["error"] = None
                break
            except requests.exceptions.HTTPError as exc:
                payload["error"] = str(exc)
                status = payload.get("status_code")
                # See matching comment in _request_text: a permanent client
                # error means the network is fine and retrying is pointless.
                if status is not None and 400 <= status < 500 and status != 429:
                    LOGGER.info("Permanent client error (%s) for %s — not retrying", status, url)
                    break
                if attempt < max_attempts:
                    time.sleep(backoff * attempt)
                    attempt += 1
                    continue
                LOGGER.warning("API request failed for %s: %s", url, exc)
                break
            except (requests.exceptions.ConnectionError, requests.exceptions.Timeout) as exc:
                # See matching comment in _request_text: this looks like a
                # real network outage, not a bad request — wait it out.
                payload["error"] = str(exc)
                if self._wait_for_network_recovery():
                    continue
                if attempt < max_attempts:
                    time.sleep(backoff * attempt)
                attempt += 1
                continue
            except Exception as exc:
                payload["error"] = str(exc)
                if attempt < max_attempts:
                    time.sleep(backoff * attempt)
                    attempt += 1
                    continue
                LOGGER.warning("API request failed for %s: %s", url, exc)
                break

        # Only persist to the on-disk cache on success — see matching comment
        # in _request_text for why failures must not be cached permanently.
        cache_path_str = ""
        if payload["error"] is None:
            cache_path = self.cache.set(service, cache_key, payload)
            payload["cache_path"] = str(cache_path)
            self.cache.set(service, cache_key, payload)
            cache_path_str = str(cache_path)
        self._memo[memo_key] = payload
        return payload.get("response_json"), cache_path_str

    def search_pubmed_articles(self, journals: List[str], start_date: str, end_date: str, article_type: str, max_articles: int) -> List[str]:
        journal_query = " OR ".join([f'"{journal}"[Journal]' for journal in journals if journal])
        clauses = []
        if journal_query:
            clauses.append(f"({journal_query})")
        if start_date and end_date:
            clauses.append(f'("{start_date}"[Date - Publication] : "{end_date}"[Date - Publication])')
        elif start_date:
            clauses.append(f'("{start_date}"[Date - Publication] : "3000"[Date - Publication])')
        elif end_date:
            clauses.append(f'("1800"[Date - Publication] : "{end_date}"[Date - Publication])')
        if article_type:
            clauses.append(f'"{article_type}"[Publication Type]')

        term = " AND ".join(clauses)
        if not term:
            raise ValueError("article_query must specify at least one journal, date bound, or article type")

        batch_size = 200
        collected: List[str] = []
        retstart = 0
        target_limit = max_articles if max_articles and max_articles > 0 else None

        while True:
            params = {
                "db": "pubmed",
                "retmode": "json",
                "term": term,
                "retstart": retstart,
                "retmax": batch_size,
                "sort": "pub date",
            }
            cache_key = f"{term}|{retstart}|{batch_size}"
            payload, _ = self._request_json(
                service="pubmed_article_search",
                url=self.pubmed_search_url,
                params=params,
                rate_limit_key="pubmed",
                interval_seconds=self.pubmed_interval,
                cache_key=cache_key,
            )
            if not payload:
                break
            result = payload.get("esearchresult", {})
            batch_ids = result.get("idlist", []) or []
            if not batch_ids:
                break
            collected.extend([str(pmid) for pmid in batch_ids])
            if target_limit is not None and len(collected) >= target_limit:
                return collected[:target_limit]
            retstart += len(batch_ids)
            total = safe_int(result.get("count", "")) or 0
            if retstart >= total:
                break

        return collected

    def search_pubmed_articles_per_journal(
        self, journals: List[str], start_date: str, end_date: str, article_type: str, max_articles_per_journal: int
    ) -> Dict[str, List[str]]:
        """Run one search per journal, each capped independently. Use this for
        small test batches so a sample pulls evenly across the journals you
        named instead of a single combined-OR query where whichever journal
        has the most matches (or sorts first) crowds out the rest.
        """
        results: Dict[str, List[str]] = {}
        for journal in journals:
            if not journal:
                continue
            pmids = self.search_pubmed_articles(
                journals=[journal],
                start_date=start_date,
                end_date=end_date,
                article_type=article_type,
                max_articles=max_articles_per_journal,
            )
            results[journal] = pmids
            LOGGER.info("Sample search | journal=%s | retrieved=%d", journal, len(pmids))
        return results

    def summarize_pubmed(self, pmids: List[str]) -> Dict[str, dict]:
        results: Dict[str, dict] = {}
        for start in range(0, len(pmids), 200):
            batch = pmids[start : start + 200]
            params = {
                "db": "pubmed",
                "retmode": "json",
                "id": ",".join(batch),
            }
            payload, _ = self._request_json(
                service="pubmed_article_summary",
                url=self.pubmed_summary_url,
                params=params,
                rate_limit_key="pubmed",
                interval_seconds=self.pubmed_interval,
                cache_key=params["id"],
            )
            batch_result = (payload or {}).get("result", {})
            for pmid in batch:
                if pmid in batch_result:
                    results[pmid] = batch_result[pmid]
        return results

    def get_pubmed_by_pmid(self, pmid: str) -> dict:
        results = self.summarize_pubmed([pmid])
        return results.get(pmid, {})

    def get_pubmed_reference_ids(self, pmid: str) -> Tuple[List[str], str]:
        params = {
            "dbfrom": "pubmed",
            "linkname": "pubmed_pubmed_refs",
            "id": pmid,
            "retmode": "json",
        }
        payload, cache_path = self._request_json(
            service="pubmed_elink_refs",
            url=self.pubmed_elink_url,
            params=params,
            rate_limit_key="pubmed",
            interval_seconds=self.pubmed_interval,
            cache_key=pmid,
        )
        ids: List[str] = []
        for linkset in (payload or {}).get("linksets", []) or []:
            for db_block in linkset.get("linksetdbs", []) or []:
                ids.extend([str(item) for item in db_block.get("links", []) or []])
        deduped = []
        seen = set()
        for item in ids:
            if item not in seen:
                seen.add(item)
                deduped.append(item)
        return deduped, cache_path

    def get_pubmed_references_from_xml(self, pmid: str) -> Tuple[List[dict], str]:
        params = {
            "db": "pubmed",
            "id": pmid,
            "retmode": "xml",
        }
        response_text, cache_path = self._request_text(
            service="pubmed_efetch_references",
            url=self.pubmed_fetch_url,
            params=params,
            rate_limit_key="pubmed",
            interval_seconds=self.pubmed_interval,
            cache_key=pmid,
            accept_header="application/xml,text/xml;q=0.9,*/*;q=0.1",
        )
        if not response_text:
            return [], cache_path

        try:
            root = ET.fromstring(response_text)
        except Exception:
            return [], cache_path

        references: List[dict] = []
        for index, ref_node in enumerate(root.findall(".//PubmedArticle//ReferenceList//Reference"), start=1):
            citation_text = re.sub(r"\s+", " ", (ref_node.findtext("Citation") or "").strip())
            doi = ""
            ref_pmid = ""
            for article_id in ref_node.findall(".//ArticleId"):
                id_type = (article_id.attrib.get("IdType", "") or "").lower()
                id_value = (article_id.text or "").strip()
                if not id_value:
                    continue
                if id_type == "doi" and not doi:
                    doi = clean_doi(id_value)
                elif id_type == "pubmed" and not ref_pmid:
                    ref_pmid = id_value

            year_match = YEAR_PATTERN.search(citation_text)
            year = year_match.group(1) if year_match else ""

            # PubMed's efetch XML only gives a raw citation string, not
            # structured title/author fields — parse a usable title out of it
            # up front (same as the Publisher HTML path does) rather than
            # leaving it blank. Deduping against other sources (Europe PMC,
            # Crossref) happens before the later enrich_reference_fields pass
            # that would otherwise backfill this, so a blank title here means
            # these entries can never be matched against another source's
            # clean title and end up double-counted as "new" references.
            parsed = parse_reference(citation_text, index)

            references.append(
                {
                    "reference_number": str(index),
                    "citation_text": citation_text,
                    "title": parsed.extracted_title,
                    "authors": parsed.first_author,
                    "journal": "",
                    "year": year,
                    "doi": doi,
                    "pmid": ref_pmid,
                    "volume": "",
                    "issue": "",
                    "pages": "",
                }
            )
        return references, cache_path

    def get_europe_pmc_references(self, pmid: str, page_size: int = 1000) -> Tuple[List[dict], List[str]]:
        page = 1
        refs: List[dict] = []
        cache_paths: List[str] = []
        while True:
            url = f"{self.europe_pmc_base_url}/MED/{pmid}/references"
            params = {
                "page": page,
                "pageSize": page_size,
                "format": "json",
            }
            cache_key = f"{pmid}|{page}|{page_size}"
            payload, cache_path = self._request_json(
                service="europe_pmc_references",
                url=url,
                params=params,
                rate_limit_key="europe_pmc",
                interval_seconds=self.europe_pmc_interval,
                cache_key=cache_key,
            )
            if cache_path:
                cache_paths.append(cache_path)
            if not payload:
                break
            batch = (payload.get("referenceList") or {}).get("reference", []) or []
            refs.extend(batch)
            hit_count = safe_int(payload.get("hitCount", 0)) or 0
            if len(refs) >= hit_count or not batch:
                break
            page += 1
        return refs, cache_paths

    def get_crossref_work(self, doi: str) -> Tuple[dict, str]:
        doi_norm = clean_doi(doi)
        if not doi_norm:
            return {}, ""
        payload, cache_path = self._request_json(
            service="crossref_work",
            url=f"{self.crossref_base_url}/works/{requests.utils.quote(doi_norm)}",
            params=None,
            rate_limit_key="crossref",
            interval_seconds=self.crossref_interval,
            cache_key=doi_norm,
        )
        return (payload or {}).get("message", {}) or {}, cache_path

    def get_pmc_fulltext_xml(self, pmcid: str) -> Tuple[Optional[str], str]:
        pmcid_norm = str(pmcid or "").strip().upper()
        if not pmcid_norm:
            return None, ""
        if not pmcid_norm.startswith("PMC"):
            pmcid_norm = f"PMC{pmcid_norm}"
        url = f"{self.europe_pmc_base_url}/PMC/{pmcid_norm}/fullTextXML"
        return self._request_text(
            service="pmc_fulltext_xml",
            url=url,
            params=None,
            rate_limit_key="europe_pmc",
            interval_seconds=self.europe_pmc_interval,
            cache_key=pmcid_norm,
            accept_header="application/xml,text/xml;q=0.9,*/*;q=0.8",
        )

    def fetch_publisher_html(self, url: str) -> Tuple[Optional[str], str]:
        url_norm = (url or "").strip()
        if not url_norm:
            return None, ""
        return self._request_text(
            service="publisher_html",
            url=url_norm,
            params=None,
            rate_limit_key="crossref",
            interval_seconds=max(self.crossref_interval, 0.5),
            cache_key=url_norm,
            accept_header="text/html,application/xhtml+xml;q=0.9,*/*;q=0.8",
        )

    def validate_doi(self, doi: str) -> dict:
        message, cache_path = self.get_crossref_work(doi)
        title = ""
        if isinstance(message.get("title"), list) and message.get("title"):
            title = message["title"][0]
        authors = []
        for author in message.get("author", [])[:8]:
            name = f"{author.get('given', '')} {author.get('family', '')}".strip()
            if name:
                authors.append(name)
        year = ""
        date_parts = (message.get("issued") or {}).get("date-parts", [])
        if date_parts and date_parts[0]:
            year = str(date_parts[0][0])
        journal = ""
        if isinstance(message.get("container-title"), list) and message.get("container-title"):
            journal = message["container-title"][0]
        return {
            "doi_found": clean_doi(doi),
            "doi_valid": bool(message),
            "crossref_title": title,
            "crossref_year": year,
            "crossref_authors": "; ".join(authors),
            "crossref_journal": journal,
            "crossref_doi": clean_doi(message.get("DOI", "")),
            "cache_path": cache_path,
        }

    def search_crossref_by_author_year(self, author: str, year: str, max_results: int) -> dict:
        if not author:
            return {"response": None, "cache_path": ""}
        params = {"query.author": author, "rows": max_results}
        if year:
            params["filter"] = f"from-pub-date:{year}-01-01,until-pub-date:{year}-12-31"
        payload, cache_path = self._request_json(
            service="crossref_search_author_year",
            url=f"{self.crossref_base_url}/works",
            params=params,
            rate_limit_key="crossref",
            interval_seconds=self.crossref_interval,
            cache_key=f"{author}|{year}|{max_results}",
        )
        return {"response": payload, "cache_path": cache_path}

    def search_crossref_bibliographic(self, citation_text: str, max_results: int) -> dict:
        # query.bibliographic accepts a whole messy citation string and lets
        # Crossref's own matching handle it, rather than requiring the title
        # to be isolated cleanly. Useful as a last resort when a clean
        # query.title search comes back empty for a real, findable paper.
        if not citation_text:
            return {"response": None, "cache_path": ""}
        params = {"query.bibliographic": citation_text, "rows": max_results}
        payload, cache_path = self._request_json(
            service="crossref_search_bibliographic",
            url=f"{self.crossref_base_url}/works",
            params=params,
            rate_limit_key="crossref",
            interval_seconds=self.crossref_interval,
            cache_key=f"{citation_text}|{max_results}",
        )
        return {"response": payload, "cache_path": cache_path}

    def search_pubmed_freetext(self, title: str, max_results: int) -> dict:
        # No [Title] field restriction and no quoting — lets PubMed's automatic
        # term mapping handle the match instead of requiring an exact phrase.
        # A [Title]-restricted quoted search returns zero results on the
        # smallest punctuation/wording difference, with no further recourse.
        if not title:
            return {"response": {"idlist": [], "result": {}}, "cache_path": ""}
        params = {"db": "pubmed", "retmode": "json", "retmax": max_results, "term": title}
        search_payload, search_cache_path = self._request_json(
            service="pubmed_search_freetext",
            url=self.pubmed_search_url,
            params=params,
            rate_limit_key="pubmed",
            interval_seconds=self.pubmed_interval,
            cache_key=f"freetext|{title}|{max_results}",
        )
        id_list = ((search_payload or {}).get("esearchresult") or {}).get("idlist", []) or []
        if not id_list:
            return {"response": {"idlist": [], "result": {}}, "cache_path": search_cache_path}
        result_map = self.summarize_pubmed([str(item) for item in id_list])
        return {
            "response": {"idlist": [str(item) for item in id_list], "result": result_map},
            "cache_path": search_cache_path,
        }

    def search_crossref(self, title: str, year: str, author: str, max_results: int) -> dict:
        params = {"query.title": title, "rows": max_results}
        if author:
            params["query.author"] = author
        payload, cache_path = self._request_json(
            service="crossref_search",
            url=f"{self.crossref_base_url}/works",
            params=params,
            rate_limit_key="crossref",
            interval_seconds=self.crossref_interval,
            cache_key=f"{title}|{year}|{author}|{max_results}",
        )
        return {"response": payload, "cache_path": cache_path}

    def search_pubmed(self, title: str, year: str, author: str, max_results: int) -> dict:
        terms = []
        if title:
            terms.append(f'"{title}"[Title]')
        if author:
            terms.append(f'"{author}"[Author]')
        if year:
            terms.append(f'"{year}"[Date - Publication]')
        term = " AND ".join(terms) if terms else title
        params = {"db": "pubmed", "retmode": "json", "retmax": max_results, "term": term}
        search_payload, search_cache_path = self._request_json(
            service="pubmed_search",
            url=self.pubmed_search_url,
            params=params,
            rate_limit_key="pubmed",
            interval_seconds=self.pubmed_interval,
            cache_key=f"{term}|{max_results}",
        )
        id_list = ((search_payload or {}).get("esearchresult") or {}).get("idlist", []) or []
        if not id_list:
            return {"response": {"idlist": [], "result": {}}, "cache_path": search_cache_path}
        result_map = self.summarize_pubmed([str(item) for item in id_list])
        return {
            "response": {"idlist": [str(item) for item in id_list], "result": result_map},
            "cache_path": search_cache_path,
        }


def extract_pdf_text(pdf_path: Path) -> Tuple[str, dict, str]:
    with fitz.open(pdf_path) as doc:
        metadata = doc.metadata or {}
        page_texts = []
        first_page_text = ""
        for index, page in enumerate(doc):
            text = page.get_text("text") or ""
            if index == 0:
                first_page_text = text
            page_texts.append(text)
    return "\n".join(page_texts), metadata, first_page_text


def extract_source_metadata(pdf_path: Path, metadata: dict, text: str, input_root: Optional[Path] = None) -> dict:
    candidate_blob = "\n".join([
        metadata.get("title", ""),
        metadata.get("subject", ""),
        metadata.get("keywords", ""),
        "\n".join(text.splitlines()[:120]),
    ])
    doi_match = DOI_PATTERN.search(candidate_blob)
    source_doi = clean_doi(doi_match.group(0)) if doi_match else ""
    title = (metadata.get("title") or "").strip()
    if not title:
        for line in text.splitlines()[:40]:
            clean = line.strip()
            if len(clean.split()) >= 5 and not clean.lower().startswith(("doi", "journal", "received")):
                title = clean
                break

    journal = pdf_path.parent.name.strip()
    if input_root:
        try:
            relative = pdf_path.resolve().relative_to(input_root.resolve())
            if len(relative.parts) >= 2:
                journal = relative.parts[0].strip() or journal
        except Exception:
            pass

    creation = metadata.get("creationDate", "")
    year_match = YEAR_PATTERN.search(creation) or YEAR_PATTERN.search(text)
    year = year_match.group(1) if year_match else ""
    source_id_seed = f"{pdf_path.name}|{pdf_path.stat().st_size}|{pdf_path.stat().st_mtime}"
    source_id = hashlib.sha1(source_id_seed.encode("utf-8")).hexdigest()[:12]
    return {
        "source_id": source_id,
        "source_pdf_filename": pdf_path.name,
        "source_article_title": title,
        "journal": journal,
        "publication_year": year,
        "source_doi": source_doi,
    }


class PdfLocator:
    def __init__(self, input_dir: Optional[Path]) -> None:
        self.input_dir = input_dir if input_dir and input_dir.exists() else None
        self._pdf_files: Optional[List[Path]] = None
        self._metadata_cache: Dict[Path, dict] = {}

    def _all_pdfs(self) -> List[Path]:
        if self.input_dir is None:
            return []
        if self._pdf_files is None:
            self._pdf_files = sorted(self.input_dir.rglob("*.pdf"))
        return self._pdf_files

    def _metadata_for(self, pdf_path: Path) -> dict:
        if pdf_path in self._metadata_cache:
            return self._metadata_cache[pdf_path]
        try:
            _, metadata, first_page_text = extract_pdf_text(pdf_path)
            meta = extract_source_metadata(pdf_path, metadata, first_page_text, input_root=self.input_dir)
        except Exception as exc:
            LOGGER.warning("Failed to inspect PDF %s for fallback matching: %s", pdf_path, exc)
            meta = {"source_doi": "", "source_article_title": "", "publication_year": ""}
        self._metadata_cache[pdf_path] = meta
        return meta

    def find(self, article: ArticleRecord) -> Optional[Path]:
        pdfs = self._all_pdfs()
        if not pdfs:
            return None

        article_doi = clean_doi(article.doi)
        article_title = normalize_text(article.title)
        filename_candidates: List[Tuple[float, Path]] = []
        for pdf_path in pdfs:
            stem = normalize_text(pdf_path.stem)
            score = 0.0
            if article.pmid and article.pmid in pdf_path.stem:
                score += 3.0
            if article_doi:
                doi_slug = normalize_text(article_doi).replace("/", "")
                if doi_slug and doi_slug in stem.replace("/", ""):
                    score += 4.0
            if article_title:
                score += similarity_score(article_title, stem)
            if score > 1.1:
                filename_candidates.append((score, pdf_path))
        if filename_candidates:
            filename_candidates.sort(key=lambda item: item[0], reverse=True)
            return filename_candidates[0][1]

        best_path = None
        best_score = 0.0
        for pdf_path in pdfs:
            meta = self._metadata_for(pdf_path)
            score = 0.0
            if article_doi and clean_doi(meta.get("source_doi", "")) == article_doi:
                return pdf_path
            score += similarity_score(article.title, meta.get("source_article_title", ""))
            if article.publication_date and meta.get("publication_year") and article.publication_date.startswith(meta["publication_year"]):
                score += 0.03
            if score > best_score:
                best_score = score
                best_path = pdf_path
        if best_score >= 0.94:
            return best_path
        return None


def extract_raw_reference_text(bib: ET.Element) -> str:
    for note in bib.findall(f"{TEI_NS}note"):
        if (note.get("type") or "").lower() == "raw_reference":
            return (note.text or "".join(note.itertext())).strip()
    for note in bib.findall(f"{TEI_NS}note"):
        text = (note.text or "".join(note.itertext())).strip()
        if text:
            return text
    return ("".join(bib.itertext()) or "").strip()


def extract_grobid_reference_fields(bib: ET.Element) -> Dict[str, str]:
    title = ""
    title_node = bib.find(f".//{TEI_NS}title[@level='a']")
    if title_node is not None and title_node.text:
        title = re.sub(r"\s+", " ", title_node.text).strip()

    venue = ""
    monogr = bib.find(f"{TEI_NS}monogr")
    monogr_title = ""
    if monogr is not None:
        venue_node = monogr.find(f"{TEI_NS}title")
        if venue_node is not None and venue_node.text:
            monogr_title = re.sub(r"\s+", " ", venue_node.text).strip()

    if title:
        # Journal-article citation: analytic-level title is the article
        # title, monogr-level title is the containing journal name.
        venue = monogr_title
    else:
        # No analytic-level title means there's no separate "article within
        # a container" structure — this is a monograph citation (book,
        # report, etc.), where the monogr title IS the work's own title, not
        # a containing journal name. Leaving title blank here (old behavior)
        # meant book/report references never got a usable title and their
        # real title ended up mis-filed as "journal" instead.
        title = monogr_title

    year = ""
    for date in bib.iter(f"{TEI_NS}date"):
        match = re.search(r"(19\d{2}|20\d{2})", date.get("when", "") or "") or re.search(r"(19\d{2}|20\d{2})", "".join(date.itertext()))
        if match:
            year = match.group(1)
            break

    doi = ""
    pmid = ""
    authors = []
    for idno in bib.iter(f"{TEI_NS}idno"):
        id_type = (idno.get("type") or "").lower()
        text = re.sub(r"\s+", " ", "".join(idno.itertext())).strip()
        if id_type == "doi" and not doi:
            doi = clean_doi(text)
        elif id_type == "pmid" and not pmid:
            pmid = text
    for surname in bib.iter(f"{TEI_NS}surname"):
        text = re.sub(r"\s+", " ", "".join(surname.itertext())).strip()
        if text:
            authors.append(text)
    return {
        "title": title,
        "venue": venue,
        "year": year,
        "doi": doi,
        "pmid": pmid,
        "authors": "; ".join(authors),
    }


def extract_references_with_grobid(pdf_path: Path, grobid_url: str) -> List[dict]:
    with pdf_path.open("rb") as handle:
        response = requests.post(
            grobid_url.rstrip("/") + "/api/processReferences",
            files={"input": (pdf_path.name, handle, "application/pdf")},
            data={"consolidateCitations": "0", "includeRawCitations": "1"},
            timeout=180,
        )
    response.raise_for_status()
    root = ET.fromstring(response.text)
    references: List[dict] = []
    for index, bib in enumerate(root.iter(f"{TEI_NS}biblStruct"), start=1):
        fields = extract_grobid_reference_fields(bib)
        references.append(
            {
                "reference_number": str(index),
                "citation_text": extract_raw_reference_text(bib),
                "title": fields["title"],
                "authors": fields["authors"],
                "journal": fields["venue"],
                "year": fields["year"],
                "doi": fields["doi"],
                "pmid": fields["pmid"],
                "volume": "",
                "issue": "",
                "pages": "",
            }
        )
    return references


def parse_reference(raw_reference: str, index: int) -> ParsedReference:
    cleaned_raw_reference = ILLEGAL_XLSX_CHARS.sub("", raw_reference or "")
    number_match = re.match(r"^\s*(\[(\d{1,3})\]|\((\d{1,3})\)|(\d{1,3})[\].)])\s*(.*)$", cleaned_raw_reference)
    reference_number = str(index)
    text = cleaned_raw_reference
    if number_match:
        reference_number = number_match.group(1)
        text = number_match.group(number_match.lastindex) or ""

    doi_match = DOI_PATTERN.search(text)
    extracted_doi = clean_doi(doi_match.group(0)) if doi_match else ""
    pmid_match = PMID_PATTERN.search(text)
    extracted_pmid = pmid_match.group(1) if pmid_match else ""
    year_match = YEAR_PATTERN.search(text)
    extracted_year = year_match.group(1) if year_match else ""
    first_author = ""
    author_match = re.match(r"^([A-Z][A-Za-z'`-]+)", text)
    if author_match:
        first_author = author_match.group(1)

    quote_match = re.search(r'"([^"]{15,})"', text)
    if quote_match:
        extracted_title = quote_match.group(1).strip()
    else:
        segments = [seg.strip(" .;:") for seg in re.split(r"\.\s+", text) if seg.strip()]
        extracted_title = ""
        for segment in segments[1:]:
            if len(segment.split()) >= 3 and not re.search(r"\b(doi|pmid|pmcid|available at|accessed|epub)\b", segment, flags=re.IGNORECASE):
                extracted_title = segment
                break
        if not extracted_title and segments:
            extracted_title = segments[min(1, len(segments) - 1)]

    return ParsedReference(
        reference_number=reference_number,
        raw_reference_text=cleaned_raw_reference,
        extracted_doi=extracted_doi,
        extracted_pmid=extracted_pmid,
        extracted_title=extracted_title,
        extracted_year=extracted_year,
        first_author=first_author,
    )


def choose_best_crossref_candidate(
    response: dict, cited_title: str, cited_year: str, cited_reference_text: str = "", cited_authors: str = ""
) -> dict:
    items = ((response or {}).get("message", {}) or {}).get("items", []) or []
    best = {
        "title": "",
        "authors": "",
        "journal": "",
        "year": "",
        "doi": "",
        "similarity": 0.0,
        "candidate_count": len(items),
        "source": "Crossref",
    }
    best_ranking_score = -1.0
    for item in items:
        item_title = item.get("title", [""])
        title = item_title[0] if isinstance(item_title, list) and item_title else ""
        authors = []
        for author in item.get("author", [])[:8]:
            name = f"{author.get('given', '')} {author.get('family', '')}".strip()
            if name:
                authors.append(name)
        journal = ""
        containers = item.get("container-title", [])
        if isinstance(containers, list) and containers:
            journal = containers[0]
        issued = (item.get("issued") or {}).get("date-parts", [])
        year = str(issued[0][0]) if issued and issued[0] else ""
        score = similarity_score(cited_title, title)
        if cited_reference_text:
            score = max(score, similarity_score(cited_reference_text, title))
        if cited_year and year and cited_year == year:
            score += 0.03
        score = round(min(score, 1.0), 4)

        # Among candidates with similar title scores (e.g. reprints, book-chapter
        # versions, or generic recurring titles), prefer the one whose authors
        # actually match the cited reference. This is a selection-time signal
        # only — it decides which candidate we compare against, it does not by
        # itself verify anything.
        ranking_score = score
        if cited_authors:
            author_check = author_match_result(cited_authors, "; ".join(authors))
            if author_check == "MATCH":
                ranking_score += 0.05
            elif author_check == "NO_MATCH":
                ranking_score -= 0.08

        if ranking_score > best_ranking_score:
            best_ranking_score = ranking_score
            best = {
                "title": title,
                "authors": "; ".join(authors),
                "journal": journal,
                "year": year,
                "doi": clean_doi(item.get("DOI", "")),
                "similarity": score,
                "candidate_count": len(items),
                "source": "Crossref",
            }
    return best


def choose_best_pubmed_candidate(
    response: dict, cited_title: str, cited_reference_text: str = "", cited_authors: str = ""
) -> dict:
    id_list = (response or {}).get("idlist", []) or []
    result_map = (response or {}).get("result", {}) or {}
    best = {
        "title": "",
        "authors": "",
        "journal": "",
        "year": "",
        "doi": "",
        "pmid": "",
        "similarity": 0.0,
        "candidate_count": len(id_list),
        "source": "PubMed",
    }
    best_ranking_score = -1.0
    for pmid in id_list:
        item = result_map.get(pmid, {}) or {}
        title = item.get("title", "")
        authors = "; ".join(author.get("name", "") for author in item.get("authors", [])[:8] if author.get("name"))
        journal = item.get("fulljournalname", "") or item.get("source", "")
        pubdate = item.get("pubdate", "")
        year_match = YEAR_PATTERN.search(pubdate)
        year = year_match.group(1) if year_match else ""
        doi = ""
        for article_id in item.get("articleids", []) or []:
            if article_id.get("idtype") == "doi":
                doi = clean_doi(article_id.get("value", ""))
                break
        score = similarity_score(cited_title, title)
        if cited_reference_text:
            score = max(score, similarity_score(cited_reference_text, title))
        score = round(score, 4)

        ranking_score = score
        if cited_authors:
            author_check = author_match_result(cited_authors, authors)
            if author_check == "MATCH":
                ranking_score += 0.05
            elif author_check == "NO_MATCH":
                ranking_score -= 0.08

        if ranking_score > best_ranking_score:
            best_ranking_score = ranking_score
            best = {
                "title": title,
                "authors": authors,
                "journal": journal,
                "year": year,
                "doi": doi,
                "pmid": str(pmid),
                "similarity": score,
                "candidate_count": len(id_list),
                "source": "PubMed",
            }
    return best


def build_article_record(pmid: str, item: dict, requested_type: str) -> ArticleRecord:
    doi = ""
    for article_id in item.get("articleids", []) or []:
        if article_id.get("idtype") == "doi":
            doi = clean_doi(article_id.get("value", ""))
            break
    authors = "; ".join(author.get("name", "") for author in item.get("authors", []) if author.get("name"))
    article_types = [str(value) for value in item.get("pubtype", []) if value]
    article_type = requested_type or "; ".join(article_types)
    title = item.get("title", "")
    publication_date = item.get("pubdate", "")
    journal = item.get("fulljournalname", "") or item.get("source", "")
    article_id = pmid or hashlib.sha1(f"{title}|{doi}".encode("utf-8")).hexdigest()[:12]
    return ArticleRecord(
        article_id=article_id,
        pmid=str(pmid),
        doi=doi,
        title=title,
        authors=authors,
        journal=journal,
        publication_date=publication_date,
        article_type=article_type,
    )


def retrieve_references_from_europe_pmc(article: ArticleRecord, clients: QueryClients) -> Tuple[List[dict], str, List[str]]:
    if not article.pmid:
        return [], "", []
    refs, cache_paths = clients.get_europe_pmc_references(article.pmid)
    normalized = []
    for index, item in enumerate(refs, start=1):
        pmid = str(item.get("id", "") or item.get("pmid", "") or "") if str(item.get("source", "")) == "MED" else ""
        normalized.append(
            {
                "reference_number": str(item.get("citedOrder") or index),
                "citation_text": item.get("citation", "") or item.get("title", ""),
                "title": item.get("title", "") or "",
                "authors": item.get("authorString", "") or "",
                "journal": item.get("journalAbbreviation", "") or item.get("journalTitle", "") or "",
                "year": str(item.get("pubYear", "") or ""),
                "doi": clean_doi(item.get("doi", "")),
                "pmid": pmid,
                "volume": str(item.get("volume", "") or ""),
                "issue": str(item.get("issue", "") or ""),
                "pages": str(item.get("pageInfo", "") or ""),
            }
        )
    return normalized, "Europe PMC", cache_paths


def retrieve_references_from_pubmed(article: ArticleRecord, clients: QueryClients) -> Tuple[List[dict], str, List[str]]:
    if not article.pmid:
        return [], "", []
    ref_ids, cache_path = clients.get_pubmed_reference_ids(article.pmid)

    xml_refs, xml_cache_path = clients.get_pubmed_references_from_xml(article.pmid)
    cache_paths = unique_nonempty([cache_path, xml_cache_path])

    if not ref_ids:
        return xml_refs, "PubMed", cache_paths

    summaries = clients.summarize_pubmed(ref_ids)
    normalized = []
    for index, ref_id in enumerate(ref_ids, start=1):
        item = summaries.get(ref_id, {})
        if not item:
            continue
        doi = ""
        for article_id in item.get("articleids", []) or []:
            if article_id.get("idtype") == "doi":
                doi = clean_doi(article_id.get("value", ""))
                break
        authors = "; ".join(author.get("name", "") for author in item.get("authors", []) if author.get("name"))
        pubdate = item.get("pubdate", "") or ""
        year_match = YEAR_PATTERN.search(pubdate)
        year = year_match.group(1) if year_match else ""
        normalized.append(
            {
                "reference_number": str(index),
                "citation_text": item.get("title", "") or "",
                "title": item.get("title", "") or "",
                "authors": authors,
                "journal": item.get("fulljournalname", "") or item.get("source", "") or "",
                "year": year,
                "doi": doi,
                "pmid": ref_id,
                "volume": str(item.get("volume", "") or ""),
                "issue": str(item.get("issue", "") or ""),
                "pages": str(item.get("pages", "") or ""),
            }
        )

    # PubMed eLink only includes references that have linked PubMed IDs.
    # Add only XML references that are missing from the eLink PMID set.
    linked_pmids = {str(ref.get("pmid", "") or "").strip() for ref in normalized if str(ref.get("pmid", "") or "").strip()}
    supplemental_xml_refs: List[dict] = []
    for ref in xml_refs:
        xml_pmid = str(ref.get("pmid", "") or "").strip()
        if xml_pmid and xml_pmid in linked_pmids:
            continue
        supplemental_xml_refs.append(ref)

    merged = merge_reference_lists([normalized, supplemental_xml_refs])
    return merged, "PubMed", cache_paths


def retrieve_references_from_crossref(
    article: ArticleRecord, clients: QueryClients, backfill_cache_paths: Optional[List[str]] = None
) -> Tuple[List[dict], str, List[str]]:
    if not article.doi:
        return [], "", []
    message, cache_path = clients.get_crossref_work(article.doi)
    references = message.get("reference", []) or []
    normalized = []
    for index, item in enumerate(references, start=1):
        title = item.get("article-title", "") or item.get("series-title", "") or item.get("volume-title", "") or ""
        authors = item.get("author", "") or item.get("editor", "") or ""
        ref_doi = clean_doi(item.get("DOI", ""))
        journal = item.get("journal-title", "") or item.get("container-title", "") or ""
        year = str(item.get("year", "") or "")

        # Crossref reference entries are publisher-deposited and frequently
        # thin: many carry a DOI but no article-title/unstructured text at
        # all. When that happens, resolve the reference's own DOI to recover
        # its real title/authors/journal/year rather than leaving the entry
        # blank (which otherwise makes it unsearchable and gets misread as
        # "no data" downstream).
        if ref_doi and not title and not item.get("unstructured"):
            backfill = clients.validate_doi(ref_doi)
            if backfill.get("cache_path") and backfill_cache_paths is not None:
                backfill_cache_paths.append(backfill["cache_path"])
            if backfill.get("doi_valid"):
                title = backfill.get("crossref_title", "") or title
                authors = backfill.get("crossref_authors", "") or authors
                journal = backfill.get("crossref_journal", "") or journal
                year = backfill.get("crossref_year", "") or year

        normalized.append(
            {
                "reference_number": str(item.get("key", "") or index),
                "citation_text": item.get("unstructured", "") or title,
                "title": title,
                "authors": authors,
                "journal": journal,
                "year": year,
                "doi": ref_doi,
                "pmid": str(item.get("PMID", "") or ""),
                "volume": str(item.get("volume", "") or ""),
                "issue": str(item.get("issue", "") or ""),
                "pages": str(item.get("first-page", "") or item.get("page", "") or ""),
            }
        )
    all_cache_paths = unique_nonempty([cache_path] + (backfill_cache_paths or []))
    return normalized, "Crossref", all_cache_paths


def _find_first_text_by_suffix(node: ET.Element, suffix: str) -> str:
    for child in node.iter():
        if child.tag.lower().endswith(suffix.lower()):
            text = re.sub(r"\s+", " ", "".join(child.itertext())).strip()
            if text:
                return text
    return ""


def _find_pub_id_by_type(node: ET.Element, id_type: str) -> str:
    for child in node.iter():
        if not child.tag.lower().endswith("pub-id"):
            continue
        child_type = (child.attrib.get("pub-id-type", "") or "").lower()
        if child_type == id_type.lower():
            text = re.sub(r"\s+", " ", "".join(child.itertext())).strip()
            if text:
                return text
    return ""


def _extract_pmcid_from_summary(summary: dict) -> str:
    for article_id in summary.get("articleids", []) or []:
        id_type = (article_id.get("idtype", "") or "").lower()
        if id_type in {"pmc", "pmcid"}:
            value = str(article_id.get("value", "") or "").strip()
            if value:
                if value.upper().startswith("PMC"):
                    return value.upper()
                return f"PMC{value}"
    return ""


def retrieve_references_from_pmc_jats(article: ArticleRecord, clients: QueryClients) -> Tuple[List[dict], str, List[str]]:
    if not article.pmid:
        return [], "", []

    summary = clients.get_pubmed_by_pmid(article.pmid)
    pmcid = _extract_pmcid_from_summary(summary)
    if not pmcid:
        return [], "", []

    xml_text, cache_path = clients.get_pmc_fulltext_xml(pmcid)
    if not xml_text:
        return [], "", [cache_path] if cache_path else []

    try:
        root = ET.fromstring(xml_text)
    except Exception:
        return [], "", [cache_path] if cache_path else []

    refs: List[dict] = []
    index = 0
    for ref in root.iter():
        if not ref.tag.lower().endswith("ref"):
            continue
        index += 1

        citation_node = None
        for child in ref.iter():
            tag = child.tag.lower()
            if tag.endswith("element-citation") or tag.endswith("mixed-citation") or tag.endswith("nlm-citation"):
                citation_node = child
                break
        if citation_node is None:
            citation_node = ref

        citation_text = re.sub(r"\s+", " ", "".join(citation_node.itertext())).strip()
        title = _find_first_text_by_suffix(citation_node, "article-title")
        journal = _find_first_text_by_suffix(citation_node, "source")
        year = _find_first_text_by_suffix(citation_node, "year")
        doi = clean_doi(_find_pub_id_by_type(citation_node, "doi"))
        pmid = _find_pub_id_by_type(citation_node, "pmid")
        volume = _find_first_text_by_suffix(citation_node, "volume")
        issue = _find_first_text_by_suffix(citation_node, "issue")
        fpage = _find_first_text_by_suffix(citation_node, "fpage")
        lpage = _find_first_text_by_suffix(citation_node, "lpage")
        pages = f"{fpage}-{lpage}".strip("-") if fpage or lpage else ""

        authors = []
        for child in citation_node.iter():
            if child.tag.lower().endswith("surname"):
                text = re.sub(r"\s+", " ", "".join(child.itertext())).strip()
                if text:
                    authors.append(text)

        refs.append(
            {
                "reference_number": str(ref.attrib.get("id", "") or index),
                "citation_text": citation_text,
                "title": title,
                "authors": "; ".join(authors),
                "journal": journal,
                "year": year,
                "doi": doi,
                "pmid": pmid,
                "volume": volume,
                "issue": issue,
                "pages": pages,
            }
        )

    refs = [item for item in refs if normalize_text(item.get("citation_text", ""))]
    return refs, "PMC JATS XML", [cache_path] if cache_path else []


def _extract_reference_items_from_html(html_text: str) -> List[str]:
    blocks = re.findall(
        r"<(?:ol|ul)[^>]*(?:id|class)=[\"'][^\"']*(?:ref|reference)[^\"']*[\"'][^>]*>(.*?)</(?:ol|ul)>",
        html_text,
        flags=re.IGNORECASE | re.DOTALL,
    )
    items: List[str] = []
    for block in blocks:
        li_items = re.findall(r"<li[^>]*>(.*?)</li>", block, flags=re.IGNORECASE | re.DOTALL)
        for li in li_items:
            text = html.unescape(re.sub(r"<[^>]+>", " ", li))
            text = re.sub(r"\s+", " ", text).strip()
            if len(text) >= 20:
                items.append(text)
    return items


def _extract_crossref_candidate_urls(crossref_message: dict, article_doi: str) -> List[str]:
    urls = []
    if crossref_message.get("URL"):
        urls.append(str(crossref_message.get("URL")))
    resource_url = ((crossref_message.get("resource") or {}).get("primary") or {}).get("URL", "")
    if resource_url:
        urls.append(str(resource_url))
    for link in crossref_message.get("link", []) or []:
        candidate = str(link.get("URL", "") or "").strip()
        if candidate:
            urls.append(candidate)
    doi_norm = clean_doi(article_doi)
    if doi_norm:
        urls.append(f"https://doi.org/{doi_norm}")

    deduped = []
    seen = set()
    for url in urls:
        if not url or url in seen:
            continue
        seen.add(url)
        deduped.append(url)
    return deduped


def retrieve_references_from_publisher_html(article: ArticleRecord, clients: QueryClients, config: dict) -> Tuple[List[dict], str, List[str]]:
    if not article.doi:
        return [], "", []

    crossref_message, crossref_cache = clients.get_crossref_work(article.doi)
    urls = _extract_crossref_candidate_urls(crossref_message, article.doi)
    all_cache_paths = [crossref_cache] if crossref_cache else []
    min_refs = int(config.get("processing", {}).get("publisher_html_min_references", 5) or 5)

    for url in urls[:5]:
        html_text, html_cache = clients.fetch_publisher_html(url)
        if html_cache:
            all_cache_paths.append(html_cache)
        if not html_text:
            continue

        raw_items = _extract_reference_items_from_html(html_text)
        if len(raw_items) < min_refs:
            continue

        refs = []
        for index, raw in enumerate(raw_items, start=1):
            parsed = parse_reference(raw, index)
            refs.append(
                {
                    "reference_number": parsed.reference_number,
                    "citation_text": parsed.raw_reference_text,
                    "title": parsed.extracted_title,
                    "authors": parsed.first_author,
                    "journal": "",
                    "year": parsed.extracted_year,
                    "doi": parsed.extracted_doi,
                    "pmid": parsed.extracted_pmid,
                    "volume": "",
                    "issue": "",
                    "pages": "",
                }
            )

        host = urlparse(url).netloc
        return refs, f"Publisher HTML ({host})", unique_nonempty(all_cache_paths)

    return [], "", unique_nonempty(all_cache_paths)


def retrieve_references_from_grobid(article: ArticleRecord, locator: PdfLocator, config: dict) -> Tuple[List[dict], str, List[str]]:
    grobid_url = config.get("api", {}).get("grobid_url", "http://localhost:8070")
    pdf_path = locator.find(article)
    if pdf_path is None:
        return [], "", []
    refs = extract_references_with_grobid(pdf_path, grobid_url)
    return refs, f"GROBID ({pdf_path.name})", []


def _reference_dedup_title(reference: dict) -> str:
    return (reference.get("title") or "").strip() or (reference.get("citation_text") or "").strip()


def _same_reference(a: dict, b: dict, title_similarity_threshold: float) -> bool:
    doi_a = clean_doi(a.get("doi", "") or "")
    doi_b = clean_doi(b.get("doi", "") or "")
    if doi_a and doi_b:
        return doi_a == doi_b

    pmid_a = str(a.get("pmid", "") or "").strip()
    pmid_b = str(b.get("pmid", "") or "").strip()
    if pmid_a and pmid_b:
        return pmid_a == pmid_b

    title_a = _reference_dedup_title(a)
    title_b = _reference_dedup_title(b)
    if not title_a or not title_b:
        return False
    # Allow a 1-year gap, not just exact equality — different sources
    # commonly report a paper's online/epub year vs. its print year, so the
    # same real reference can legitimately show up as e.g. 2013 vs. 2014
    # depending on which source we asked. Requiring exact equality here was
    # blocking otherwise-clear title matches from being recognized as
    # duplicates. Matches the year_tolerance already used elsewhere in this
    # pipeline for the same reason.
    year_a_int = safe_int(a.get("year", ""))
    year_b_int = safe_int(b.get("year", ""))
    if year_a_int is not None and year_b_int is not None and abs(year_a_int - year_b_int) > 1:
        return False
    return similarity_score(title_a, title_b) >= title_similarity_threshold


def merge_reference_lists(reference_lists: List[List[dict]], title_similarity_threshold: float = 0.88) -> List[dict]:
    # Different sources populate different identifying fields for the same
    # real reference: Europe PMC typically gives a PMID but no DOI, Crossref
    # gives a DOI but no PMID, GROBID's PDF extraction usually gives neither.
    # Matching on a single prioritized key per entry (old approach) means the
    # same reference gets a different key from each source and never
    # collides. Instead, two entries are the same reference if they share a
    # DOI, OR share a PMID, OR have a closely matching title (with agreeing
    # year, when both are known) — checked against everything already kept.
    merged: List[dict] = []
    for refs in reference_lists:
        for ref in refs:
            if any(_same_reference(ref, kept, title_similarity_threshold) for kept in merged):
                continue
            merged.append(dict(ref))
    for index, ref in enumerate(merged, start=1):
        if not str(ref.get("reference_number", "")).strip():
            ref["reference_number"] = str(index)
    return merged


def unique_nonempty(values: List[str]) -> List[str]:
    seen = set()
    output = []
    for value in values:
        text = (value or "").strip()
        if not text or text in seen:
            continue
        seen.add(text)
        output.append(text)
    return output


def retrieve_references_for_article(article: ArticleRecord, clients: QueryClients, config: dict, locator: PdfLocator) -> Tuple[List[dict], str, List[str]]:
    processing_cfg = config.get("processing", {})
    # Default raised from 0: a threshold of 0 previously meant "any non-empty
    # Europe PMC list wins immediately," which skipped cross-checking against
    # PubMed/Crossref/PMC-JATS entirely and could silently under-count
    # references for articles where Europe PMC's own list was incomplete.
    low_count_threshold = int(processing_cfg.get("structured_low_count_threshold", 15) or 15)
    always_crosscheck_structured = bool(processing_cfg.get("always_crosscheck_structured_sources", True))
    prefer_pubmed_reference_list = bool(processing_cfg.get("prefer_pubmed_reference_list", True))
    expand_when_pubmed_available = bool(processing_cfg.get("expand_when_pubmed_available", False))
    enable_pmc_jats = bool(processing_cfg.get("enable_pmc_jats", True))
    enable_publisher_html = bool(processing_cfg.get("enable_publisher_html", True))
    merge_on_low = bool(processing_cfg.get("merge_structured_sources_on_low_count", True))
    merge_pdf_on_low = bool(processing_cfg.get("merge_pdf_fallback_on_low_count", True))
    allow_pdf = bool(processing_cfg.get("allow_pdf_fallback", True))

    structured_results: List[Tuple[List[dict], str, List[str]]] = []

    # Tier 1: cheap, reliable structured sources — Europe PMC and PubMed
    # elink/efetch are both fast JSON/XML API calls, and PubMed is normally
    # the preferred/authoritative list anyway (prefer_pubmed_reference_list),
    # so cross-checking against it on every article is cheap insurance
    # against an incomplete Europe PMC list.
    first_refs, first_source, first_cache = retrieve_references_from_europe_pmc(article, clients)
    structured_results.append((first_refs, first_source or "Europe PMC", first_cache))

    low_count_from_first = low_count_threshold > 0 and len(first_refs) < low_count_threshold
    need_tier1_crosscheck = always_crosscheck_structured or low_count_from_first

    if not first_refs or need_tier1_crosscheck:
        pubmed_refs, pubmed_source, pubmed_cache = retrieve_references_from_pubmed(article, clients)
        structured_results.append((pubmed_refs, pubmed_source or "PubMed", pubmed_cache))

    # Tier 2: expensive/unreliable sources — PMC JATS XML, Crossref, and
    # (most expensive of all) live publisher HTML scraping across up to 5
    # pages per article. Only pay for these when the best tier-1 list we
    # already have is still genuinely sparse, rather than on every article
    # regardless of how complete tier 1 already looks. This is what keeps
    # always_crosscheck_structured_sources cheap at scale while still
    # catching the cases (an incomplete Europe PMC AND PubMed list) that
    # motivated cross-checking in the first place.
    tier1_available = [item for item in structured_results if item[0]]
    tier1_best_count = max((len(refs) for refs, _, _ in tier1_available), default=0)
    need_tier2 = (not tier1_available) or (low_count_threshold > 0 and tier1_best_count < low_count_threshold)

    if need_tier2:
        if enable_pmc_jats:
            pmc_refs, pmc_source, pmc_cache = retrieve_references_from_pmc_jats(article, clients)
            structured_results.append((pmc_refs, pmc_source or "PMC JATS XML", pmc_cache))

        if enable_publisher_html:
            html_refs, html_source, html_cache = retrieve_references_from_publisher_html(article, clients, config)
            structured_results.append((html_refs, html_source or "Publisher HTML", html_cache))

        crossref_refs, crossref_source, crossref_cache = retrieve_references_from_crossref(article, clients, [])
        structured_results.append((crossref_refs, crossref_source or "Crossref", crossref_cache))

    available_structured = [item for item in structured_results if item[0]]
    if available_structured:
        preferred: Optional[Tuple[List[dict], str, List[str]]] = None
        if prefer_pubmed_reference_list:
            for refs, source, cache_paths in available_structured:
                if source == "PubMed":
                    preferred = (refs, source, cache_paths)
                    break
        if preferred is None:
            preferred = available_structured[0]

        selected_refs, selected_source, selected_cache_paths = preferred
        pubmed_authoritative = selected_source == "PubMed"
        low_count_selected = low_count_threshold > 0 and len(selected_refs) < low_count_threshold
        if pubmed_authoritative and not expand_when_pubmed_available:
            low_count_selected = False

        # Cross-check all structured sources, but only merge aggressively when the
        # selected authoritative list looks sparse.
        if low_count_selected and merge_on_low and len(available_structured) > 1:
            merged_structured = merge_reference_lists([refs for refs, _, _ in available_structured])
            if len(merged_structured) > len(selected_refs):
                selected_refs = merged_structured
                selected_source = "+".join(unique_nonempty([source for _, source, _ in available_structured]))
                selected_cache_paths = unique_nonempty(
                    [path for _, _, cache_paths in available_structured for path in cache_paths]
                )

        if allow_pdf and (low_count_selected or not selected_refs):
            pdf_refs, pdf_source, pdf_cache = retrieve_references_from_grobid(article, locator, config)
            if pdf_refs:
                if merge_pdf_on_low:
                    merged_with_pdf = merge_reference_lists([selected_refs, pdf_refs])
                    if len(merged_with_pdf) > len(selected_refs):
                        selected_refs = merged_with_pdf
                        selected_source = "+".join(unique_nonempty([selected_source, pdf_source]))
                        selected_cache_paths = unique_nonempty(selected_cache_paths + pdf_cache)
                elif len(pdf_refs) > len(selected_refs):
                    selected_refs, selected_source, selected_cache_paths = pdf_refs, pdf_source, pdf_cache

        return selected_refs, selected_source, selected_cache_paths

    if allow_pdf:
        refs, source, cache_paths = retrieve_references_from_grobid(article, locator, config)
        if refs:
            return refs, source, cache_paths
    return [], "NONE", []


def enrich_reference_fields(reference: dict) -> dict:
    ref = dict(reference)
    parsed = parse_reference(ref.get("citation_text", "") or "", safe_int(ref.get("reference_number", "") or "0") or 1)
    ref["reference_number"] = ref.get("reference_number", "") or parsed.reference_number
    ref["citation_text"] = ref.get("citation_text", "") or parsed.raw_reference_text
    ref["title"] = ref.get("title", "") or parsed.extracted_title
    ref["year"] = str(ref.get("year", "") or parsed.extracted_year)
    ref["doi"] = clean_doi(ref.get("doi", "") or parsed.extracted_doi)
    ref["pmid"] = str(ref.get("pmid", "") or parsed.extracted_pmid)
    ref["authors"] = ref.get("authors", "") or parsed.first_author
    ref["journal"] = ref.get("journal", "") or ""
    author_parts = normalize_author_last_names(ref.get("authors", ""))
    ref["first_author"] = parsed.first_author or (author_parts[0] if author_parts else "")
    return ref


NON_INDEXABLE_SOURCE_PATTERNS = [
    re.compile(r"\bv(?:ersion)?\s?\d+(\.\d+)*\b", re.IGNORECASE),  # e.g. "CTCAE v5.0"
    re.compile(r"available\s+at\s*:", re.IGNORECASE),
    re.compile(r"\bpresented\s+at\b", re.IGNORECASE),
    re.compile(r"\bannual\s+meeting\b", re.IGNORECASE),
    re.compile(r"\bposter\b", re.IGNORECASE),
    re.compile(r"\bconference\s+abstract\b", re.IGNORECASE),
    re.compile(r"\b(guideline|guidelines|criteria|protocol|handbook|manual|monograph)\b", re.IGNORECASE),
    re.compile(r"\b(who|fda|ema|nice|mrc|ctcae)\b"),
    re.compile(r"\bstationary office\b", re.IGNORECASE),
    re.compile(r"\bdepartment of health\b", re.IGNORECASE),
    re.compile(r"\btechnical report\b", re.IGNORECASE),
    re.compile(r"\.pdf\b", re.IGNORECASE),
]


def looks_non_indexable_source(citation_text: str) -> bool:
    """True for citation types that are real but structurally will never have
    a Crossref/PubMed record to match against: clinical grading scales and
    guideline documents (CTCAE, MRC, WHO criteria), technical/government
    reports, conference posters and abstracts. These should not be treated
    as hallucination candidates just because they can't be verified against
    an academic-article index — flag them separately so a reviewer isn't
    re-deciding "this is fine, it's just a guideline" dozens of times per
    manuscript.
    """
    text = citation_text or ""
    if not text:
        return False
    return any(pattern.search(text) for pattern in NON_INDEXABLE_SOURCE_PATTERNS)


def classify_reference(doi_result: str, pmid_result: str, title_result: str, author_result: str, year_result: str, journal_result: str) -> str:
    if doi_result == "VERIFIED" or pmid_result == "VERIFIED":
        return "VERIFIED"

    # Title matched a real record, but the authors or year outright disagree.
    # This is the classic "citation stitching" hallucination shape (a real,
    # often generic title reused with fabricated or swapped authors/year), but
    # it is at least as often caused by our search locking onto a different
    # real record that happens to share a title (reprints, book-chapter
    # versions, recurring review series). Either way it needs a human look,
    # so it gets its own bucket rather than blending into VERIFIED or
    # UNVERIFIED.
    if title_result == "MATCH" and (author_result == "NO_MATCH" or year_result == "NO_MATCH"):
        return "CANDIDATE_MISMATCH"

    # Auto-verify now requires the title AND the author field to agree
    # (or be unavailable) — a title match alone is no longer sufficient,
    # since that was letting wrong-author/wrong-record matches through.
    if (
        title_result == "MATCH"
        and author_result in {"MATCH", "PARTIAL", "NO_DATA"}
        and year_result in {"MATCH", "CLOSE", "PARTIAL", "NO_DATA"}
    ):
        return "VERIFIED"

    if title_result in {"MATCH", "PARTIAL"} and (
        author_result in {"MATCH", "PARTIAL"} or year_result in {"MATCH", "CLOSE", "PARTIAL"} or journal_result in {"MATCH", "PARTIAL"}
    ):
        return "UNCERTAIN"
    if any(result in {"PARTIAL", "CLOSE"} for result in [title_result, author_result, year_result, journal_result]):
        return "UNCERTAIN"
    return "UNVERIFIED"


def format_candidate_list_for_review(response: dict, max_items: int = 5) -> str:
    items = ((response or {}).get("message", {}) or {}).get("items", []) or []
    lines = []
    for item in items[:max_items]:
        item_title = item.get("title", [""])
        title = item_title[0] if isinstance(item_title, list) and item_title else "(no title)"
        issued = (item.get("issued") or {}).get("date-parts", [])
        year = str(issued[0][0]) if issued and issued[0] else "?"
        doi = clean_doi(item.get("DOI", ""))
        lines.append(f"{title} ({year}) [{doi}]" if doi else f"{title} ({year})")
    return " | ".join(lines)


def verify_reference(reference: dict, clients: QueryClients, config: dict) -> dict:
    thresholds = config.get("thresholds", {})
    strong_threshold = float(thresholds.get("strong_similarity", 0.9))
    uncertain_threshold = float(thresholds.get("uncertain_similarity", 0.75))
    year_tolerance = int(thresholds.get("year_tolerance", 1))
    max_crossref_results = int(thresholds.get("max_crossref_results", 5))
    max_pubmed_results = int(thresholds.get("max_pubmed_results", 5))

    ref = enrich_reference_fields(reference)

    has_title = bool((ref.get("title") or "").strip())
    has_citation_text = bool((ref.get("citation_text") or "").strip())
    has_identifier = bool(ref.get("doi")) or bool(ref.get("pmid"))

    if not has_title and not has_citation_text and not has_identifier:
        # The source that gave us this reference (usually a Crossref
        # reference-list entry) had nothing but an author name and/or year —
        # no title, no DOI, no PMID. There is nothing to search on, so this
        # is a gap in what we were able to extract, not evidence that the
        # citation itself is fabricated. Surface same-author/same-year
        # candidates so a reviewer can eyeball it quickly, but do not run it
        # through the normal title/author/year classifier (which would
        # produce NO_DATA across the board and land in the same bucket as
        # genuine no-match cases).
        review_candidates = ""
        if ref.get("first_author"):
            candidate_search = clients.search_crossref_by_author_year(ref["first_author"], ref.get("year", ""), 5)
            review_candidates = format_candidate_list_for_review(candidate_search.get("response") or {})
        return {
            "Reference number": ref.get("reference_number", ""),
            "Cited reference text": ref.get("citation_text", ""),
            "Reference title": ref.get("title", ""),
            "Reference authors": ref.get("authors", ""),
            "Reference journal": ref.get("journal", ""),
            "Reference year": ref.get("year", ""),
            "DOI found": "",
            "PMID found": "",
            "DOI verification result": "NOT_PROVIDED",
            "PMID verification result": "NOT_PROVIDED",
            "Title match result": "NO_DATA",
            "Author match result": "NO_DATA",
            "Year match result": "NO_DATA",
            "Final verification category": "EXTRACTION_SPARSE",
            "Matched source": "",
            "Matched title": "",
            "Matched authors": "",
            "Matched journal": "",
            "Matched year": "",
            "Matched DOI": "",
            "Matched PMID": "",
            "Similarity score": 0.0,
            "Evidence cache": "",
            "Possible matches (author+year, unverified)": review_candidates,
        }

    doi_verification_result = "NOT_PROVIDED"
    pmid_verification_result = "NOT_PROVIDED"
    matched_candidate = {
        "title": "",
        "authors": "",
        "journal": "",
        "year": "",
        "doi": "",
        "pmid": "",
        "similarity": 0.0,
        "source": "",
    }
    evidence_paths: List[str] = []

    if ref.get("doi"):
        doi_data = clients.validate_doi(ref["doi"])
        if doi_data.get("cache_path"):
            evidence_paths.append(doi_data["cache_path"])
        if doi_data.get("doi_valid"):
            doi_verification_result = "VERIFIED"
            matched_candidate = {
                "title": doi_data.get("crossref_title", ""),
                "authors": doi_data.get("crossref_authors", ""),
                "journal": doi_data.get("crossref_journal", ""),
                "year": doi_data.get("crossref_year", ""),
                "doi": doi_data.get("crossref_doi", ""),
                "pmid": "",
                "similarity": similarity_score(ref.get("title", ""), doi_data.get("crossref_title", "")),
                "source": "Crossref DOI",
            }
        else:
            doi_verification_result = "NOT_FOUND"

    if ref.get("pmid"):
        pmid_item = clients.get_pubmed_by_pmid(ref["pmid"])
        if pmid_item:
            pmid_verification_result = "VERIFIED"
            pmid_doi = ""
            for article_id in pmid_item.get("articleids", []) or []:
                if article_id.get("idtype") == "doi":
                    pmid_doi = clean_doi(article_id.get("value", ""))
                    break
            pmid_authors = "; ".join(author.get("name", "") for author in pmid_item.get("authors", [])[:8] if author.get("name"))
            pmid_title = pmid_item.get("title", "")
            pmid_year_match = YEAR_PATTERN.search(pmid_item.get("pubdate", "") or "")
            pmid_year = pmid_year_match.group(1) if pmid_year_match else ""
            if matched_candidate.get("source") != "Crossref DOI":
                matched_candidate = {
                    "title": pmid_title,
                    "authors": pmid_authors,
                    "journal": pmid_item.get("fulljournalname", "") or pmid_item.get("source", ""),
                    "year": pmid_year,
                    "doi": pmid_doi,
                    "pmid": ref["pmid"],
                    "similarity": similarity_score(ref.get("title", ""), pmid_title) if ref.get("title") else 1.0,
                    "source": "PubMed PMID",
                }
        else:
            pmid_verification_result = "NOT_FOUND"

    crossref_best = {"similarity": 0.0, "title": "", "authors": "", "journal": "", "year": "", "doi": "", "source": "Crossref"}
    pubmed_best = {"similarity": 0.0, "title": "", "authors": "", "journal": "", "year": "", "doi": "", "pmid": "", "source": "PubMed"}

    cited_authors_for_ranking = ref.get("authors", "") or ref.get("first_author", "")

    if ref.get("title"):
        crossref_search = clients.search_crossref(ref["title"], ref.get("year", ""), ref.get("first_author", ""), max_crossref_results)
        if crossref_search.get("cache_path"):
            evidence_paths.append(crossref_search["cache_path"])
        crossref_best = choose_best_crossref_candidate(
            crossref_search.get("response") or {},
            ref["title"],
            ref.get("year", ""),
            ref.get("citation_text", ""),
            cited_authors_for_ranking,
        )

        if float(crossref_best.get("similarity", 0.0)) < uncertain_threshold:
            relaxed_crossref = clients.search_crossref(ref["title"], ref.get("year", ""), "", max(max_crossref_results, 8))
            if relaxed_crossref.get("cache_path"):
                evidence_paths.append(relaxed_crossref["cache_path"])
            relaxed_crossref_best = choose_best_crossref_candidate(
                relaxed_crossref.get("response") or {},
                ref["title"],
                ref.get("year", ""),
                ref.get("citation_text", ""),
                cited_authors_for_ranking,
            )
            if float(relaxed_crossref_best.get("similarity", 0.0)) > float(crossref_best.get("similarity", 0.0)):
                crossref_best = relaxed_crossref_best

        pubmed_search = clients.search_pubmed(ref["title"], ref.get("year", ""), ref.get("first_author", ""), max_pubmed_results)
        if pubmed_search.get("cache_path"):
            evidence_paths.append(pubmed_search["cache_path"])
        pubmed_best = choose_best_pubmed_candidate(
            pubmed_search.get("response") or {}, ref["title"], ref.get("citation_text", ""), cited_authors_for_ranking
        )

        if float(pubmed_best.get("similarity", 0.0)) < uncertain_threshold:
            relaxed_pubmed_search = clients.search_pubmed(ref["title"], "", "", max(max_pubmed_results, 10))
            if relaxed_pubmed_search.get("cache_path"):
                evidence_paths.append(relaxed_pubmed_search["cache_path"])
            relaxed_pubmed_best = choose_best_pubmed_candidate(
                relaxed_pubmed_search.get("response") or {},
                ref["title"],
                ref.get("citation_text", ""),
                cited_authors_for_ranking,
            )
            if float(relaxed_pubmed_best.get("similarity", 0.0)) > float(pubmed_best.get("similarity", 0.0)):
                pubmed_best = relaxed_pubmed_best

        # Final broad tier: both prior searches used a quoted/field-restricted
        # title phrase, which returns zero candidates on the smallest wording
        # or punctuation difference — even for a real, well-indexed paper.
        # This tier drops that restriction entirely and lets each service's
        # own relevance ranking find it.
        best_so_far = max(float(crossref_best.get("similarity", 0.0)), float(pubmed_best.get("similarity", 0.0)))
        if best_so_far < uncertain_threshold:
            freetext_pubmed = clients.search_pubmed_freetext(ref["title"], max(max_pubmed_results, 10))
            if freetext_pubmed.get("cache_path"):
                evidence_paths.append(freetext_pubmed["cache_path"])
            freetext_pubmed_best = choose_best_pubmed_candidate(
                freetext_pubmed.get("response") or {}, ref["title"], ref.get("citation_text", ""), cited_authors_for_ranking
            )
            if float(freetext_pubmed_best.get("similarity", 0.0)) > float(pubmed_best.get("similarity", 0.0)):
                pubmed_best = freetext_pubmed_best

            bibliographic_text = ref.get("citation_text", "") or ref["title"]
            crossref_biblio = clients.search_crossref_bibliographic(bibliographic_text, max(max_crossref_results, 8))
            if crossref_biblio.get("cache_path"):
                evidence_paths.append(crossref_biblio["cache_path"])
            crossref_biblio_best = choose_best_crossref_candidate(
                crossref_biblio.get("response") or {},
                ref["title"],
                ref.get("year", ""),
                ref.get("citation_text", ""),
                cited_authors_for_ranking,
            )
            if float(crossref_biblio_best.get("similarity", 0.0)) > float(crossref_best.get("similarity", 0.0)):
                crossref_best = crossref_biblio_best

    search_best = crossref_best if float(crossref_best.get("similarity", 0.0)) >= float(pubmed_best.get("similarity", 0.0)) else pubmed_best
    if not matched_candidate.get("source") or float(search_best.get("similarity", 0.0)) > float(matched_candidate.get("similarity", 0.0)):
        matched_candidate = {
            "title": search_best.get("title", ""),
            "authors": search_best.get("authors", ""),
            "journal": search_best.get("journal", ""),
            "year": search_best.get("year", ""),
            "doi": search_best.get("doi", ""),
            "pmid": search_best.get("pmid", ""),
            "similarity": search_best.get("similarity", 0.0),
            "source": search_best.get("source", ""),
        }

    title_result, title_score = title_match_result(ref.get("title", ""), matched_candidate.get("title", ""), strong_threshold, uncertain_threshold)
    if title_result == "NO_MATCH" and ref.get("citation_text"):
        alt_title_result, alt_title_score = title_match_result(
            ref.get("citation_text", ""),
            matched_candidate.get("title", ""),
            strong_threshold,
            uncertain_threshold,
        )
        if alt_title_score > title_score:
            title_result, title_score = alt_title_result, alt_title_score
    author_result = author_match_result(ref.get("authors", ""), matched_candidate.get("authors", ""))
    year_result = year_match_result(ref.get("year", ""), matched_candidate.get("year", ""), year_tolerance)
    journal_result = journal_match_result(ref.get("journal", ""), matched_candidate.get("journal", ""))
    final_category = classify_reference(
        doi_verification_result,
        pmid_verification_result,
        title_result,
        author_result,
        year_result,
        journal_result,
    )
    if final_category in {"UNVERIFIED", "CANDIDATE_MISMATCH", "UNCERTAIN"} and looks_non_indexable_source(ref.get("citation_text", "")):
        final_category = "NON_INDEXABLE_SOURCE"

    found_doi = ref.get("doi", "") or matched_candidate.get("doi", "")
    found_pmid = ref.get("pmid", "") or matched_candidate.get("pmid", "")

    return {
        "Reference number": ref.get("reference_number", ""),
        "Cited reference text": ref.get("citation_text", ""),
        "Reference title": ref.get("title", ""),
        "Reference authors": ref.get("authors", ""),
        "Reference journal": ref.get("journal", ""),
        "Reference year": ref.get("year", ""),
        "DOI found": found_doi,
        "PMID found": found_pmid,
        "DOI verification result": doi_verification_result,
        "PMID verification result": pmid_verification_result,
        "Title match result": title_result,
        "Author match result": author_result,
        "Year match result": year_result,
        "Final verification category": final_category,
        "Matched source": matched_candidate.get("source", ""),
        "Matched title": matched_candidate.get("title", ""),
        "Matched authors": matched_candidate.get("authors", ""),
        "Matched journal": matched_candidate.get("journal", ""),
        "Matched year": matched_candidate.get("year", ""),
        "Matched DOI": matched_candidate.get("doi", ""),
        "Matched PMID": matched_candidate.get("pmid", ""),
        "Similarity score": round(float(title_score), 4),
        "Evidence cache": ";".join([path for path in evidence_paths if path]),
        "Possible matches (author+year, unverified)": "",
    }


def append_jsonl(path: Path, row: dict) -> None:
    with path.open("a", encoding="utf-8") as handle:
        handle.write(json.dumps(row, ensure_ascii=True) + "\n")


_EXCEL_SHEET_NAME_ILLEGAL = re.compile(r"[:\\/?*\[\]]")


def _excel_safe_sheet_name(name: str, used_names: set) -> str:
    cleaned = _EXCEL_SHEET_NAME_ILLEGAL.sub("-", (name or "").strip()) or "Unknown Journal"
    base = cleaned[:31]
    candidate = base
    suffix = 2
    while candidate.lower() in used_names:
        tag = f" ({suffix})"
        candidate = base[: 31 - len(tag)] + tag
        suffix += 1
    used_names.add(candidate.lower())
    return candidate


def export_excel(article_rows: List[dict], reference_rows: List[dict], output_xlsx: Path) -> None:
    workbook = openpyxl.Workbook()

    article_sheet = workbook.active
    article_sheet.title = "Article Summary"
    article_headers = [
        "Article ID",
        "PMID",
        "DOI",
        "Article title",
        "Journal",
        "Publication date",
        "Article type",
        "Number of references analyzed",
        "Reference retrieval source",
    ]
    article_sheet.append(article_headers)
    for row in article_rows:
        article_sheet.append([xlsx_safe(row.get(header, "")) for header in article_headers])

    reference_headers = [
        "Article ID",
        "Original article title",
        "Reference number",
        "Cited reference text",
        "Reference title",
        "Reference authors",
        "Reference journal",
        "Reference year",
        "DOI found",
        "PMID found",
        "DOI verification result",
        "PMID verification result",
        "Title match result",
        "Author match result",
        "Year match result",
        "Final verification category",
        "Possible matches (author+year, unverified)",
        "Evidence cache",
    ]

    # One sheet per journal, each holding that journal's papers and their
    # references together — rather than one giant flat sheet mixing every
    # journal's references, which is unreadable once you're past a handful
    # of articles. Group explicitly (not relying on row order) so this is
    # correct regardless of processing/resume order.
    rows_by_journal: Dict[str, List[dict]] = {}
    for row in reference_rows:
        journal = str(row.get("Journal", "") or "Unknown Journal")
        rows_by_journal.setdefault(journal, []).append(row)

    used_sheet_names = {"article summary"}
    for journal in sorted(rows_by_journal.keys()):
        sheet_name = _excel_safe_sheet_name(journal, used_sheet_names)
        sheet = workbook.create_sheet(sheet_name)
        sheet.append(reference_headers)
        for row in rows_by_journal[journal]:
            sheet.append([xlsx_safe(row.get(header, "")) for header in reference_headers])

    workbook.save(output_xlsx)


def setup_logging(log_path: Path, level: str) -> None:
    logging.basicConfig(
        level=getattr(logging, level.upper(), logging.INFO),
        format="%(asctime)s %(levelname)s %(name)s: %(message)s",
        handlers=[logging.FileHandler(log_path, encoding="utf-8"), logging.StreamHandler()],
    )


def load_config(config_path: Path) -> dict:
    with config_path.open("r", encoding="utf-8") as handle:
        return yaml.safe_load(handle)


def ensure_directories(config: dict) -> None:
    for key in ["output_dir", "cache_dir", "intermediate_dir", "log_dir"]:
        Path(config["paths"][key]).mkdir(parents=True, exist_ok=True)


def load_existing_jsonl_rows(path: Path) -> List[dict]:
    if not path.exists():
        return []
    rows = []
    with path.open("r", encoding="utf-8") as handle:
        for line in handle:
            line = line.strip()
            if not line:
                continue
            try:
                rows.append(json.loads(line))
            except Exception:
                continue
    return rows


def run_pipeline(config: dict, sample_per_journal: int = 0, journal_override: Optional[List[str]] = None, resume: bool = False) -> None:
    ensure_directories(config)
    paths = config["paths"]
    article_query = config.get("article_query", {})

    log_file = Path(paths["log_dir"]) / "reference_verification.log"
    setup_logging(log_file, config.get("logging", {}).get("level", "INFO"))

    output_dir = Path(paths["output_dir"])
    cache_dir = Path(paths["cache_dir"])
    intermediate_dir = Path(paths["intermediate_dir"])
    input_pdf_dir = Path(paths["input_pdf_dir"]) if paths.get("input_pdf_dir") else None

    cache = LocalAPICache(cache_dir)
    clients = QueryClients(config, cache, RateLimiter())
    locator = PdfLocator(input_pdf_dir)

    journals = journal_override if journal_override else [str(item) for item in article_query.get("journals", [])]
    start_date = str(article_query.get("start_date", "") or "")
    end_date = str(article_query.get("end_date", "") or "")
    article_type = str(article_query.get("article_type", "") or "")

    if sample_per_journal > 0:
        # Test-batch mode: pull a fixed number of articles from each named
        # journal independently, so a small run actually samples across all
        # of them rather than being dominated by whichever journal has the
        # most matches.
        per_journal_pmids = clients.search_pubmed_articles_per_journal(
            journals=journals,
            start_date=start_date,
            end_date=end_date,
            article_type=article_type,
            max_articles_per_journal=sample_per_journal,
        )
        pmids = [pmid for journal_pmids in per_journal_pmids.values() for pmid in journal_pmids]
        LOGGER.info(
            "Sample run | journals=%d | per_journal_cap=%d | total_articles=%d",
            len(journals),
            sample_per_journal,
            len(pmids),
        )
    else:
        pmids = clients.search_pubmed_articles(
            journals=journals,
            start_date=start_date,
            end_date=end_date,
            article_type=article_type,
            max_articles=int(article_query.get("max_articles", 0) or 0),
        )
        LOGGER.info("Retrieved %d target articles from PubMed", len(pmids))

    summaries = clients.summarize_pubmed(pmids)

    article_jsonl = intermediate_dir / "article_rows.jsonl"
    reference_jsonl = intermediate_dir / "reference_rows.jsonl"

    already_processed_ids: set = set()
    article_rows: List[dict] = []
    reference_rows: List[dict] = []

    if resume:
        # Pick up where a previous run left off: keep whatever's already in
        # the intermediate JSONL files and skip re-processing those article
        # IDs. Useful once you're running the full 1060-article batch and
        # want to survive an interruption without starting over or burning
        # API calls you've already cached.
        article_rows = load_existing_jsonl_rows(article_jsonl)
        reference_rows = load_existing_jsonl_rows(reference_jsonl)
        already_processed_ids = {str(row.get("Article ID", "")) for row in article_rows if row.get("Article ID")}
        LOGGER.info("Resuming: %d articles already processed, skipping those", len(already_processed_ids))
    else:
        if article_jsonl.exists():
            article_jsonl.unlink()
        if reference_jsonl.exists():
            reference_jsonl.unlink()

    output_xlsx = output_dir / config.get("outputs", {}).get("excel_filename", "reference_validation.xlsx")
    flush_every = int(config.get("processing", {}).get("flush_excel_every_n_articles", 25) or 25)
    processed_since_flush = 0

    for pmid in pmids:
        if str(pmid) in already_processed_ids:
            continue
        summary = summaries.get(str(pmid), {})
        if not summary:
            continue

        # Compute everything for this article into local variables first and
        # only append/write once it all succeeds. If anything below throws
        # (bad API response, network failure, unexpected data shape), we log
        # and move on to the next article instead of killing the whole batch
        # — and we never leave partially-written rows on disk that would
        # duplicate if this article gets reprocessed on a --resume run.
        try:
            article = build_article_record(str(pmid), summary, article_type)
            retrieved_refs, retrieval_source, _ = retrieve_references_for_article(article, clients, config, locator)
            retrieved_refs = [enrich_reference_fields(item) for item in retrieved_refs]

            max_refs = int(config.get("processing", {}).get("max_references_per_article", 0) or 0)
            if max_refs > 0:
                retrieved_refs = retrieved_refs[:max_refs]

            new_reference_rows: List[dict] = []
            for ref in retrieved_refs:
                verified = verify_reference(ref, clients, config)
                ref_row = {
                    "Article ID": article.article_id,
                    "Original article title": article.title,
                    "Journal": article.journal,
                    **verified,
                }
                new_reference_rows.append(ref_row)

            article_row = {
                "Article ID": article.article_id,
                "PMID": article.pmid,
                "DOI": article.doi,
                "Article title": article.title,
                "Journal": article.journal,
                "Publication date": article.publication_date,
                "Article type": article.article_type,
                "Number of references analyzed": len(new_reference_rows),
                "Reference retrieval source": retrieval_source,
            }
        except Exception:
            LOGGER.exception("Failed to process PMID %s; skipping and continuing", pmid)
            continue

        for ref_row in new_reference_rows:
            reference_rows.append(ref_row)
            append_jsonl(reference_jsonl, ref_row)
        article_rows.append(article_row)
        append_jsonl(article_jsonl, article_row)

        LOGGER.info(
            "Processed PMID %s | refs=%d | source=%s",
            article.pmid,
            len(new_reference_rows),
            retrieval_source,
        )

        processed_since_flush += 1
        if flush_every > 0 and processed_since_flush >= flush_every:
            export_excel(article_rows, reference_rows, output_xlsx)
            processed_since_flush = 0
            LOGGER.info("Interim Excel flush written to %s (%d articles so far)", output_xlsx, len(article_rows))

    export_excel(article_rows, reference_rows, output_xlsx)
    LOGGER.info("Pipeline complete. Excel report written to %s", output_xlsx)


def main() -> None:
    parser = argparse.ArgumentParser(
        description="Retrieve clinical-trial articles from PubMed, collect references from structured sources, verify them, and write an Excel workbook"
    )
    parser.add_argument("--config", default="reference_verification_config.yaml", help="Path to YAML configuration file")
    parser.add_argument(
        "--sample-per-journal",
        type=int,
        default=0,
        help="Test-batch mode: pull this many articles from EACH journal independently (e.g. --sample-per-journal 3 with 5 journals = up to 15 articles, evenly spread). Overrides article_query.max_articles.",
    )
    parser.add_argument(
        "--journals",
        default="",
        help="Comma-separated journal names to use instead of the config file's article_query.journals list (handy for quickly trying a different subset without editing YAML).",
    )
    parser.add_argument(
        "--resume",
        action="store_true",
        help="Skip articles already present in the intermediate JSONL output from a previous run instead of reprocessing them.",
    )
    args = parser.parse_args()

    config_path = Path(args.config)
    if not config_path.exists():
        raise FileNotFoundError(f"Config file not found: {config_path}")

    config = load_config(config_path)
    journal_override = [j.strip() for j in args.journals.split(",") if j.strip()] or None
    run_pipeline(config, sample_per_journal=args.sample_per_journal, journal_override=journal_override, resume=args.resume)


if __name__ == "__main__":
    main()
