"""
Product Bot & RAG engine for the z/OS Product Compatibility Matrix:

Trace flow:
  User input -> Query classification (catalog question vs. product list/lookup)
  -> Entity extraction (vendor, product, VRM, target z/OS, APAR/PTF, status intent)
  -> Vendor-first deterministic filtering & 7-stage product matching pipeline
  -> Local CSV compatibility lookup (Result A / Result E)
  -> Official vendor live discovery & PTF fallback when enabled (Result B / C / D)
  -> Deterministic structured response or retrieved-row-grounded Ollama answer.

Tabs 1, 2, and 4 are never altered by changes in this module; `has_concrete_ptf_number`
and `fetch_live_vendor_ptfs` remain backwards-compatible for Tab 2.
"""

from __future__ import annotations

import difflib
import html
import logging
import os
import re
import time
import urllib.error
import urllib.parse
import urllib.request
from dataclasses import dataclass, field
from functools import lru_cache
from typing import Callable

import pandas as pd
from sklearn.feature_extraction.text import TfidfVectorizer
from sklearn.metrics.pairwise import cosine_similarity

from compatibility_db import (
    PRODUCT_ALIASES,
    SOURCES,
    VENDORS,
    VER,
    ZOS_VERSIONS,
    CompatibilityDB,
    _match_vrm,
    _strip_embedded_version,
    extract_ptf_ids,
    norm,
    norm_vrm,
    normalize_vendor,
    parse_product_list,
    verdict,
)

logger = logging.getLogger(__name__)

_ENGINE_REV = "2026-12-14-v4"

OLLAMA_HOST = os.environ.get("OLLAMA_HOST", "http://localhost:11434")
DEFAULT_MODEL = os.environ.get("OLLAMA_MODEL", "granite3.3:8b")

SYSTEM_PROMPT = """You are a mainframe (z/OS) product-compatibility assistant for z/OS migrations.
You receive ROWS from a compatibility matrix. They are ground truth:
- 'R3.2', 'z/OS 3.1' and 'z/OS 2.5' are each Yes / No / In Progress / Unverified. Unverified means NO vendor statement was found - never present it as compatible.
- 'PTF' says whether the vendor lists PTFs needed for z/OS 3.2.
Rules:
- Answer ONLY from the rows provided. Never introduce products from other vendors.
- Never invent products, versions, PTF numbers, APARs or EOS dates.
- Call out products requiring PTFs and incompatible/upgrade-required releases clearly.
- End with one line reminding the user to confirm against the live vendor page before production changes.
- Be concise and structured."""

QUESTION_WORDS = re.compile(
    r"\b(which|what|does|do|is|are|can|will|how|why|when|where|who|show|list|tell me|explain|compare|all)\b|\?",
    re.I,
)

CONCRETE_PTF_RE = re.compile(
    r"\b(?:(?:LU|SO|RO|RI|QO|QI|TS|UI|UJ|UO|PH|OA|DT|TZ|BQU|BQM|BPJ|BQO|PG|WI|TD|TJ|TE|TN)\d{4,6}|"
    r"SDF\w+|PS\d{4}|Z7\w{4,6}|X4\w{4,6}|KA\d{5,7}|Doc\s*\d{5,7}|Bulletin\s*\d{5,7})\b",
    re.I,
)
FIXCAT_RE = re.compile(
    r"\b(?:CA|IBM|BMC)\.(?:TargetSystem-RequiredService|TargetSystem-Exploitation|Coexistence)\.[^\s),;\"'<]+\b",
    re.I,
)
PTF_TOKEN_RE = re.compile(r"\b(?:LU|SO|RO|RI|QO|QI|UI|UJ|UO|PG|TD|TJ|TE|TN|Z7\w|X4\w|PS\d)\w{3,6}\b", re.I)
APAR_TOKEN_RE = re.compile(r"\b(?:PH|OA|DT|WI)\d{4,6}\b", re.I)

# Authoritative vendor documentation domains only (no blogs, forums, or unverified sites)
OFFICIAL_VENDOR_DOMAINS: dict[str, tuple[str, ...]] = {
    "IBM": ("ibm.com",),
    "Broadcom": ("broadcom.com",),
    "BMC": ("bmc.com",),
    "Rocket": ("rocketsoftware.com",),
    "Precisely": ("precisely.com",),
    "ASG": ("asg.com", "rocketsoftware.com"),
}
ALL_OFFICIAL_DOMAINS: tuple[str, ...] = (
    "ibm.com",
    "broadcom.com",
    "bmc.com",
    "rocketsoftware.com",
    "precisely.com",
    "asg.com",
)

VENDOR_PRIMARY_DOCS: dict[str, str] = {
    "IBM": "https://www.ibm.com/software/reports/compatibility/clarity/index.html",
    "Broadcom": "https://ftpdocs.broadcom.com/phpdocs/0/MSPSaccount/COMPAT/zos_compat.HTML",
    "BMC": "https://www.bmc.com/support/resources/os390-and-zos-compatibilty.html",
    "Rocket": "https://docs.rocketsoftware.com/",
    "Precisely": "https://support.precisely.com/",
    "ASG": "https://www.rocketsoftware.com/sites/default/files/resource_files/tmon-zos.pdf",
}

# Controlled vendor spelling / alias dictionary (all lowercase keys -> canonical VENDORS)
VENDOR_ALIASES: dict[str, str] = {
    "ibm": "IBM",
    "ibmm": "IBM",
    "international business machines": "IBM",
    "broadcom": "Broadcom",
    "brodcom": "Broadcom",
    "broadcomm": "Broadcom",
    "broadcom inc": "Broadcom",
    "computer associates": "Broadcom",
    "bmc": "BMC",
    "bmc software": "BMC",
    "compuware": "BMC",
    "rocket": "Rocket",
    "rocket software": "Rocket",
    "precisely": "Precisely",
    "syncsort": "Precisely",
    "asg": "ASG",
    "asg technologies": "ASG",
    "allen systems": "ASG",
}

# Additional Bot-specific product aliases (extends PRODUCT_ALIASES without altering Tab 2)
BOT_ALIASES: dict[str, str] = {
    **PRODUCT_ALIASES,
    "ca7": "ca 7",
    "ca 7": "ca 7",
    "ca-7": "ca 7",
    "ca7 workload automation": "ca 7",
    "ca 1": "ca 1 tape management",
    "ca1": "ca 1 tape management",
    "ca11": "ca 11",
    "ca 11": "ca 11",
    "db2": "db2 for z os",
    "db2 z os": "db2 for z os",
    "db2 for z os": "db2 for z os",
    "cics": "cics transaction server for z os",
    "cics ts": "cics transaction server for z os",
    "cics transaction server": "cics transaction server for z os",
    "control m": "control m z os agent server",
    "controlm": "control m z os agent server",
    "bmc control m": "control m z os agent server",
    "zowe": "rocket support for zowe",
    "tmon": "tmon for z os",
    "zeke": "asg zeke now rocket zeke",
    "mobius": "asg mobius now rocket mobius",
    "mfx": "syncsort mfx",
    "ironstream": "ironstream for ibm z",
}

# Vendor family inference hints strictly used ONLY to choose which official site to search
# when a product is missing locally from the CSV database (never asserts compatibility!)
_VENDOR_PRODUCT_HINTS: list[tuple[re.Pattern[str], str]] = [
    (re.compile(r"\b(?:omegamon|racf|sdsf|zsecure|qmf|websphere|tivoli|dfsms|dfhsm|jes[23]|vtam|cics|db2|ims|mq|cobol|pl/i|pl1|rexx|uk[oe]|z/os connect|idz)\b", re.I), "IBM"),
    (re.compile(r"\b(?:acf2|top\s*secret|endevor|sysview|ops/mvs|datacom|idms|jclcheck|panvalet|easytrieve|vantage|pdsman|netmaster|ca[-\s]?\d+|allocate|tlms|spol|rosocoe|roscoe)\b", re.I), "Broadcom"),
    (re.compile(r"\b(?:mainview|ami\s+ops|ami\s+utilities|control-[mdov]|compuware|abend-aid|file-aid|xpediter|strobe|thruput)\b", re.I), "BMC"),
    (re.compile(r"\b(?:pro/jcl|mainstar|shadow\s+server|zowe|open\s+appdev)\b", re.I), "Rocket"),
    (re.compile(r"\b(?:syncsort|ironstream|acr/|precisely)\b", re.I), "Precisely"),
    (re.compile(r"\b(?:asg-|tmon|zeke|mobius|zack|oasis)\b", re.I), "ASG"),
]

# TTL cache store for external HTTP lookups (key -> (timestamp, value))
_TTL_CACHE: dict[tuple, tuple[float, object]] = {}
EXTERNAL_CACHE_TTL_SEC = 3600


def clear_external_cache() -> None:
    """Clear both in-module TTL caches and lru_caches (useful in tests)."""
    _TTL_CACHE.clear()
    _fetch_url_text.cache_clear()
    fetch_live_vendor_ptfs.cache_clear()


def _ttl_get(key: tuple) -> tuple[bool, object]:
    entry = _TTL_CACHE.get(key)
    if not entry:
        return False, None
    ts, val = entry
    if (time.time() - ts) > EXTERNAL_CACHE_TTL_SEC:
        _TTL_CACHE.pop(key, None)
        return False, None
    return True, val


def _ttl_set(key: tuple, val: object) -> None:
    _TTL_CACHE[key] = (time.time(), val)


def has_concrete_ptf_number(ptf_text: str) -> bool:
    return bool(CONCRETE_PTF_RE.search(str(ptf_text or "")))


@lru_cache(maxsize=64)
def _fetch_url_text(url: str, timeout: int = 8) -> tuple[str, str]:
    """Fetch a public webpage with retry & timeout (returns (html_text, error_note))."""
    if not url or not url.lower().startswith(("http://", "https://")):
        return "", "No valid public URL"
    headers = {
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/126.0.0.0 Safari/537.36",
        "Accept": "application/json,text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
        "Accept-Language": "en-US,en;q=0.9",
    }
    last_err = ""
    for attempt in range(2):
        try:
            req = urllib.request.Request(url, headers=headers)
            with urllib.request.urlopen(req, timeout=timeout) as resp:
                raw = resp.read().decode("utf-8", "ignore")
                return raw, ""
        except urllib.error.HTTPError as e:
            last_err = f"HTTP {e.code}"
            if e.code in (401, 403, 404):
                break  # Do not retry auth-required or missing pages
        except Exception as e:
            last_err = str(e)
        if attempt == 0:
            time.sleep(0.25)
    return "", last_err or "Request failed"


def _is_official_url(url: str, vendor: str | None = None) -> bool:
    """True only when URL belongs to an official vendor domain."""
    try:
        host = (urllib.parse.urlparse(url).hostname or "").lower()
    except Exception:
        return False
    if not host:
        return False
    domains = OFFICIAL_VENDOR_DOMAINS.get(vendor, ALL_OFFICIAL_DOMAINS) if vendor else ALL_OFFICIAL_DOMAINS
    return any(host == d or host.endswith("." + d) for d in domains)


def _strip_html_visible(raw: str) -> str:
    cleaned = re.sub(r"<(script|style|noscript)[^>]*>.*?</\1>", " ", raw, flags=re.S | re.I)
    text = html.unescape(re.sub(r"<[^>]+>", " ", cleaned))
    return re.sub(r"\s+", " ", text).strip()


# ----------------------------------------------------------------------
# Tab-2-compatible live PTF helper (signature preserved untouched)
# ----------------------------------------------------------------------
@lru_cache(maxsize=128)
def fetch_live_vendor_ptfs(vendor: str, product: str, vrm: str, link: str, version: str = "3.2") -> tuple[list[str], str]:
    """Search the vendor's public compatibility website live for PTF/APAR/FIXCAT IDs."""
    if vendor.lower() == "broadcom":
        raw, err = _fetch_url_text("https://ftpdocs.broadcom.com/phpdocs/0/MSPSaccount/COMPAT/zos_compat.HTML", timeout=10)
        if raw:
            v_tag = f"V{version[0]}R{version[2]}" if len(version) == 3 and "." in version else version
            needle = f"{product.split('(')[0].strip()} {vrm}".lower()
            needle_compact = re.sub(r"\s+", "", needle)
            for chunk in raw.split('<li class="list-group-item">')[1:]:
                ch_low = chunk.lower()
                if (needle in ch_low or needle_compact in re.sub(r"\s+", "", ch_low)) and v_tag.lower() in ch_low:
                    found = list(dict.fromkeys(CONCRETE_PTF_RE.findall(_strip_html_visible(chunk))))
                    if found:
                        return found, "Fetched live from Broadcom zos_compat.HTML"

    candidate_urls = [u for u in [link] + [s[2] for s in SOURCES if s[0].lower() == vendor.lower()] if u and _is_official_url(u, vendor)]
    seen = set()
    checked_notes = []
    for url in candidate_urls[:2]:
        if url in seen:
            continue
        seen.add(url)
        raw, err = _fetch_url_text(url, timeout=6)
        if err:
            checked_notes.append(f"{url} ({err})")
            continue
        text = _strip_html_visible(raw)
        if any(tok in text.lower() for tok in ("sign in to", "log in to", "login required")) and len(text) < 2500:
            checked_notes.append(f"{url} (authentication required)")
            continue
        hits = list(dict.fromkeys(CONCRETE_PTF_RE.findall(text)))
        fixcats = list(dict.fromkeys(FIXCAT_RE.findall(text)))
        combined = hits[:8] + fixcats[:4]
        if combined:
            return combined, f"Fetched live from {url}"
        checked_notes.append(f"{url} (no public PTF numbers listed)")

    portal_hint = {
        "bmc": "BMC publishes per-product PTFs behind BMC Support Central (PAC / SPAC / KA295756) and via SMP/E RECEIVE ORDER using the BMC FIXCAT.",
        "ibm": "IBM distributes rolling per-APAR PTFs via SMP/E FIXCAT / PSP buckets and SPCR.",
        "rocket": "Rocket publishes per-release PTF lists inside the My Rocket Software customer portal (authentication required).",
        "asg": "Rocket/ASG publishes per-release PTF lists inside the My Rocket Software customer portal (authentication required).",
        "precisely": "Precisely distributes cumulative service packs / PTFs via the Precisely Data Experience (PDX) portal.",
    }.get(vendor.lower(), "Confirm exact per-product PTFs on the official vendor support portal.")
    checked_str = "; ".join(checked_notes) if checked_notes else "checked official vendor URL"
    return [], f"Live site check ({checked_str}) — {portal_hint}"


# ==============================================================================
# STRUCTURED ENTITY EXTRACTION & QUERY CLASSIFICATION (PRODUCT BOT ONLY)
# ==============================================================================
@dataclass
class ParsedBotEntity:
    raw: str
    vendor: str | None = None
    product: str = ""
    vrm: str | None = None
    target_zos: str | None = None
    ptf: str | None = None
    apar: str | None = None
    vendor_typo_corrected: str | None = None
    zos_conflict_note: str = ""


@dataclass
class ParsedCatalogQuestion:
    raw: str
    vendor: str | None = None
    target_zos: str | None = None
    status_intent: str = "all"   # compatible | incompatible | ptf_required | in_progress | all
    keywords: str = ""
    vendor_ambiguous: bool = False
    zos_conflict_note: str = ""


@dataclass
class ExternalDiscoveryResult:
    category: str                  # "Result B" | "Result C" | "Result D"
    query: str
    product_name: str
    vendor: str | None
    target_zos: str
    family_or_component: str = ""
    release: str = ""
    official_urls: list[str] = field(default_factory=list)
    zos_evidence: str = ""
    ptf_apar_ids: list[str] = field(default_factory=list)
    eos_info: str = ""
    missing_verification: str = ""
    status_message: str = ""
    limitation_note: str = ""


def _compact(s: str) -> str:
    """Alphanumeric-only lowercase form so 'CA 7', 'ca7', 'CA-7' normalize identically."""
    return re.sub(r"[^a-z0-9]+", "", str(s or "").lower())


def _match_vendor_token(token: str) -> tuple[str | None, str | None]:
    """Match an explicit vendor token or clean typo like 'brodcom'. Returns (vendor, typo_note)."""
    t = re.sub(r"[^a-z\s]", "", str(token or "").lower()).strip()
    if not t:
        return None, None
    if t in VENDOR_ALIASES:
        canon = VENDOR_ALIASES[t]
        typo_note = f"`{token}` -> `{canon}`" if t not in {v.lower() for v in VENDORS} else None
        return canon, typo_note
    if len(t) >= 5:
        best_v, best_r = None, 0.0
        for cand_k, canon in VENDOR_ALIASES.items():
            if len(cand_k) < 4:
                continue
            r = difflib.SequenceMatcher(None, t, cand_k).ratio()
            if r > best_r:
                best_v, best_r = canon, r
        if best_r >= 0.80:
            return best_v, f"`{token}` -> `{best_v}`"
    return None, None


def _extract_zos_version(text: str) -> tuple[str | None, str]:
    """
    Independently extract z/OS target version from text WITHOUT consuming product versions.
    Handles: 'z/OS 3.2', 'zOS 3.2', 'ZOS3.2', 'zos3.2', 'z/OS 3.1', 'ZOS 2.5', 'V3R2', 'CA7 ZOS'.
    Returns (target_zos_or_None, cleaned_text).
    """
    work = str(text or "").strip()
    found_zos: str | None = None

    # 1. Explicit z/OS + version number anywhere: z/OS 3.2, zOS3.2, zos 3.1, ZOS2.5, V3R2
    m = re.search(r"\b(?:for\s+)?z\s*/?\s*os\s*[-]?\s*v?(3\.[12]|2\.5)\b", work, re.I)
    if m:
        found_zos = m.group(1)
        work = (work[:m.start()] + " " + work[m.end():]).strip()
    else:
        m_vr = re.search(r"\b(?:for\s+)?z\s*/?\s*os\s+v?([23])r([125])\b", work, re.I)
        if m_vr:
            cand = f"{m_vr.group(1)}.{m_vr.group(2)}"
            if cand in ZOS_VERSIONS:
                found_zos = cand
                work = (work[:m_vr.start()] + " " + m_vr.end() * "" + work[m_vr.end():]).strip()

    # 2. Bare z/OS mention without version number (e.g. 'CA7 ZOS' or 'Db2 for z/OS' -> strip ZOS modifier cleanly when not protected)
    # Remove trailing standalone 'ZOS' / 'for z/OS' so 'CA7 ZOS' parses cleanly to product 'CA7'
    work = re.sub(r"\s+(?:for\s+)?z\s*/?\s*os\s*$", "", work, flags=re.I).strip()
    work = re.sub(r"\s{2,}", " ", work).strip(" ,;-")
    return found_zos, work


def _infer_vendor_from_product_text(text: str) -> str | None:
    """Conservative vendor inference ONLY for unknown products in live discovery."""
    for pat, vendor in _VENDOR_PRODUCT_HINTS:
        if pat.search(text):
            return vendor
    return None


def parse_bot_entity(raw_item: str, ui_version: str = "3.2") -> ParsedBotEntity:
    """Parse a single Product Bot item into vendor, product, VRM, target z/OS, PTF, and APAR."""
    raw = str(raw_item or "").strip()
    if "|" in raw:
        segs = [s.strip() for s in raw.split("|") if s.strip()]
        v, v_typo = _match_vendor_token(segs[0]) if segs else (None, None)
        if v and len(segs) >= 2:
            zos_v, clean_p = _extract_zos_version(segs[1])
            vrm_v = segs[2] if len(segs) >= 3 else None
            return ParsedBotEntity(raw=raw, vendor=v, product=clean_p, vrm=vrm_v, target_zos=zos_v, vendor_typo_corrected=v_typo)

    zos_v, work = _extract_zos_version(raw)
    zos_note = ""
    if zos_v and zos_v != ui_version:
        zos_note = f"Query mentions z/OS `{zos_v}` (UI target selector is `z/OS {ui_version}`); showing z/OS `{zos_v}` details."

    # Extract explicit PTF or APAR tokens if typed in the query
    apar_m = APAR_TOKEN_RE.search(work)
    apar_val = apar_m.group(0).upper() if apar_m else None
    if apar_m:
        work = (work[:apar_m.start()] + " " + work[apar_m.end():]).strip()

    ptf_m = PTF_TOKEN_RE.search(work)
    ptf_val = ptf_m.group(0).upper() if ptf_m else None
    if ptf_m:
        work = (work[:ptf_m.start()] + " " + work[ptf_m.end():]).strip()

    # Clean leading natural-language wrappers if user asked e.g. "Does Broadcom CA7 support..."
    work = re.sub(r"^(?:does|is|check|find|lookup|search|show)\s+", "", work, flags=re.I).strip()
    work = re.sub(r"\s+(?:support|supports|supported|compatible|compatibility|with|on|for)$", "", work, flags=re.I).strip()

    # Extract vendor ONLY when it precedes remaining product text (keep bare "BMC" / "Broadcom" handled cleanly)
    vendor: str | None = None
    v_typo: str | None = None
    parts = work.split()
    if len(parts) >= 2:
        # Check two-word vendor prefixes first ("BMC Software", "Broadcom Inc", "Rocket Software")
        v2, t2 = _match_vendor_token(" ".join(parts[:2]))
        if v2 and len(parts) >= 3:
            vendor, v_typo = v2, t2
            work = " ".join(parts[2:]).strip()
        else:
            # Do NOT split "CA 7", "CA 1", "CA 11" into vendor="CA" + prod="7"!
            if not (parts[0].lower() == "ca" and re.match(r"^\d+$", parts[1])):
                v1, t1 = _match_vendor_token(parts[0])
                if v1:
                    vendor, v_typo = v1, t1
                    work = " ".join(parts[1:]).strip()

    # Extract trailing product VRM cleanly WITHOUT splitting CA 7 / CA 1 / CA 11 or ASG/IBM single digits wrongly
    vrm: str | None = None
    protected_num_prods = re.compile(r"^(?:ca|tmon|ops|db|ims|mq|v)?\s*(?:1|7|11)$", re.I)
    m_ver = re.match(r"^(.+?)\s+[vr]?(\d+\.\d+(?:\.\d+)?[a-z0-9]*)$", work, re.I)
    if m_ver:
        vrm = m_ver.group(2).strip()
        work = m_ver.group(1).strip()
    else:
        m_maj = re.match(r"^(.+?)\s+[vr](\d{1,2})$", work, re.I)
        if m_maj and not protected_num_prods.match(work.strip()):
            vrm = m_maj.group(2).strip()
            work = m_maj.group(1).strip()
        else:
            # Bare major number after multi-char product name like "Db2 13", "Control-M 9", UNLESS "CA 7" / "CA 1" / "CA 11"
            m_tail = re.match(r"^(.+?)\s+(\d{1,2})$", work)
            if m_tail and m_tail.group(1).strip().lower() not in ("ca", "v", "r"):
                vrm = m_tail.group(2).strip()
                work = m_tail.group(1).strip()

    work = re.sub(r"\s{2,}", " ", work).strip(" ,;-?")
    return ParsedBotEntity(
        raw=raw,
        vendor=vendor,
        product=work,
        vrm=vrm,
        target_zos=zos_v,
        ptf=ptf_val,
        apar=apar_val,
        vendor_typo_corrected=v_typo,
        zos_conflict_note=zos_note,
    )


def _extract_vendor_from_question(text: str) -> tuple[str | None, list[str]]:
    """Scan question tokens/bigrams strictly for official vendor mentions (or close typos)."""
    found: list[str] = []
    tokens = re.findall(r"[A-Za-z0-9]+", text.lower())
    # Exact aliases (1-word and 2-word)
    for n in (2, 1):
        for i in range(len(tokens) - n + 1):
            phrase = " ".join(tokens[i:i + n])
            if phrase in VENDOR_ALIASES and phrase != "ca":  # ignore stray "ca" unless paired with product/CA Tech
                v = VENDOR_ALIASES[phrase]
                if v not in found:
                    found.append(v)
    if not found:
        # Check controlled fuzzy vendor typos (e.g. "brodcom products support z/OS 3.2")
        stop = {"which", "what", "does", "products", "product", "support", "supports", "compatible", "incompatible", "show", "version", "release"}
        for tok in tokens:
            if len(tok) >= 5 and tok not in stop:
                v, _ = _match_vendor_token(tok)
                if v and v not in found:
                    found.append(v)
    return (found[0] if len(found) == 1 else None), found


def parse_catalog_question(query: str, ui_version: str = "3.2") -> ParsedCatalogQuestion | None:
    """
    Classify whether `query` is a catalog/vendor filter question (e.g. 'Which Broadcom products support z/OS 3.2?')
    and extract vendor, z/OS target, and compatibility status intent. Returns None if query is a product list/lookup.
    """
    q = str(query or "").strip()
    if not q:
        return None
    items = parse_product_list(q)
    if len(items) >= 2:
        return None  # Multi-product list

    if not QUESTION_WORDS.search(q):
        return None

    q_low = q.lower()
    vendor, all_v = _extract_vendor_from_question(q)
    zos_v, stripped = _extract_zos_version(q)
    zos_note = ""
    if zos_v and zos_v != ui_version:
        zos_note = f"Query requested z/OS `{zos_v}` (UI target selector is `z/OS {ui_version}`); showing z/OS `{zos_v}` results."

    # Determine compatibility / PTF intent cleanly without confusing negations
    if re.search(r"\b(?:need|needs|require|requires|required|missing)\s+ptfs?\b|\bptf\s+required\b", q_low):
        intent = "ptf_required"
    elif re.search(r"\b(?:not\s+compatible|incompatible|unsupported|do\s+not\s+support|doesn'?t\s+support|won'?t\s+support|not\s+support|breaking|fail)\b", q_low):
        intent = "incompatible"
    elif re.search(r"\b(?:in[\s-]+progress|planned|coming\s+soon)\b", q_low):
        intent = "in_progress"
    elif re.search(r"\b(?:support|supports|supported|compatible|ready|work\s+on|work\s+with)\b", q_low):
        intent = "compatible"
    elif re.search(r"\b(?:show\s+all|list\s+all|all\s+\w*\s*products?)\b", q_low):
        intent = "all"
    else:
        intent = "all"

    # Extract meaningful extra product/topic keywords beyond structural question/vendor words
    noise = {
        "which", "what", "does", "do", "is", "are", "can", "will", "how", "show", "list", "all",
        "tell", "me", "explain", "compare", "product", "products", "software", "tool", "tools",
        "release", "releases", "version", "versions", "support", "supports", "supported",
        "compatible", "incompatible", "not", "need", "needs", "require", "requires", "required",
        "ptf", "ptfs", "apar", "apars", "for", "with", "on", "in", "of", "the", "and", "to",
        "inprogress", "progress",
    }
    if all_v:
        noise.update(k.lower() for k in VENDOR_ALIASES.keys())
    kw_tokens = [t for t in re.findall(r"[a-z0-9]+", stripped.lower()) if t not in noise and len(t) >= 2]
    # Check if user asked a specific product question ("Does Broadcom CA7 support z/OS 3.2?" or "Is OMEGAMON compatible?")
    # vs a vendor/all-catalog question ("Which Broadcom product supports z/OS 3.2?")
    if kw_tokens:
        # E.g., "ca7" in "Does Broadcom CA7 support z/OS 3.2?" -> handle as specific product lookup if 1-3 product tokens remain
        is_generic_topic = any(t in {"database", "security", "automation", "monitoring", "storage", "tape", "mainframe"} for t in kw_tokens)
        if not is_generic_topic and re.match(r"^(?:does|is|check|tell|show)\b", q_low) or len(kw_tokens) <= 2 and vendor:
            # Wait: "Which Broadcom product..." has NO kw_tokens! If kw_tokens exist (e.g., "ca7", "omegamon", "db2"),
            # treat it as product lookup rather than generic catalog filter!
            if not re.match(r"^(?:which|list|show\s+all)\b", q_low) or len(kw_tokens) <= 2:
                return None

    return ParsedCatalogQuestion(
        raw=q,
        vendor=vendor,
        target_zos=zos_v,
        status_intent=intent,
        keywords=" ".join(kw_tokens),
        vendor_ambiguous=(len(all_v) > 1),
        zos_conflict_note=zos_note,
    )


# ==============================================================================
# 7-STAGE PRODUCT BOT MATCHING ENGINE (DEDICATED TO PRODUCT BOT)
# ==============================================================================
@dataclass
class LocalMatchOutcome:
    parsed: ParsedBotEntity
    rows: pd.DataFrame
    stage: str              # "exact" | "alias" | "vendor_token" | "fuzzy" | "none" | "vendor_only"
    confidence: float = 1.0
    ambiguous: bool = False
    vrm_note: str = ""
    match_note: str = ""


def bot_match_single_product(db: CompatibilityDB, parsed: ParsedBotEntity) -> LocalMatchOutcome:
    """
    7-stage Product Bot matcher (Stages 1–6 local; Stage 7 handled externally):
      Stage 1: Normalized text + compacted space-insensitive form
      Stage 2: Exact normalized & compacted matching
      Stage 3: Alias dictionary matching (BOT_ALIASES)
      Stage 4: Vendor-aware substring & multi-token matching (plus PTF/APAR lookup if given)
      Stage 5: Controlled fuzzy matching (threshold >= 0.80, protecting distinct numeric suffixes)
      Stage 6: Ambiguity detection across multiple distinct product names
    """
    df = db.df
    q_prod = parsed.product.strip()
    q_vendor = parsed.vendor

    # Bare vendor query (e.g. "BMC", "Broadcom", "IBM")
    if not q_prod and q_vendor:
        v_rows = df[df["vendor"] == q_vendor]
        return LocalMatchOutcome(parsed=parsed, rows=v_rows, stage="vendor_only", confidence=1.0)
    if q_prod and not q_vendor:
        v_check, _ = _match_vendor_token(q_prod)
        if v_check and norm(q_prod) != "syncsort":
            return LocalMatchOutcome(parsed=parsed, rows=df[df["vendor"] == v_check], stage="vendor_only", confidence=1.0)

    # Search by direct APAR/PTF token if user typed ONLY an APAR or PTF number
    if not q_prod and (parsed.ptf or parsed.apar):
        needle = (parsed.ptf or parsed.apar or "").lower()
        pool = df[df["vendor"] == q_vendor] if q_vendor else df
        hit = pool[pool.apply(lambda r: needle in " ".join(r.astype(str)).lower(), axis=1)]
        if not hit.empty:
            return LocalMatchOutcome(parsed=parsed, rows=hit, stage="exact", confidence=1.0)

    if not q_prod:
        return LocalMatchOutcome(parsed=parsed, rows=df.iloc[0:0], stage="none", confidence=0.0)

    # Guard bare "z/OS" from matching middleware "for z/OS" rows
    clean_qn = norm(_strip_embedded_version(q_prod))
    if clean_qn in ("z os", "zos", "ibm z os"):
        return LocalMatchOutcome(parsed=parsed, rows=df.iloc[0:0], stage="none", confidence=0.0)

    # Stage 4 vendor pool narrowing (do NOT mix Rocket with ASG when user asked specifically for Rocket/ASG unless Stage 4 fallback checks both with clear note)
    pool = df[df["vendor"] == q_vendor] if q_vendor else df
    if pool.empty:
        return LocalMatchOutcome(parsed=parsed, rows=df.iloc[0:0], stage="none", confidence=0.0)

    # Stage 1: Normalization variants
    q_clean = norm(_strip_embedded_version(q_prod))
    q_base = norm(q_prod)
    q_comp = _compact(q_prod)
    q_clean_comp = _compact(_strip_embedded_version(q_prod))

    variants = []
    for s in (q_base, q_clean):
        if s and s not in variants:
            variants.append(s)
        no_zos = re.sub(r"\s+(?:for\s+)?z(?:\s+os|\s+series)?$", "", s).strip()
        if no_zos and no_zos not in ("z", "os") and no_zos not in variants:
            variants.append(no_zos)
        if s.startswith("ca ") and not re.match(r"^ca\s+\d", s):
            stripped_ca = s[3:].strip()
            if stripped_ca and stripped_ca not in variants:
                variants.append(stripped_ca)
        if s.startswith("bmc "):
            stripped_bmc = s[4:].strip()
            if stripped_bmc and stripped_bmc not in variants:
                variants.append(stripped_bmc)

    pn = pool["product"].map(norm)
    pn_comp = pool["product"].map(_compact)

    def _apply_vrm_ptf_filters(cand: pd.DataFrame) -> tuple[pd.DataFrame, str]:
        note = ""
        if parsed.ptf:
            sub = cand[cand.apply(lambda r: parsed.ptf.lower() in f"{r['ptf_required']} {r['ptf_required_31']} {r['ptf_required_25']}".lower(), axis=1)]
            if not sub.empty:
                cand = sub
            else:
                note = f"PTF `{parsed.ptf}` not found on this product row; showing all matching releases."
        if parsed.apar:
            sub = cand[cand.apply(lambda r: parsed.apar.lower() in " ".join(r.astype(str)).lower(), axis=1)]
            if not sub.empty:
                cand = sub
            else:
                note = f"APAR `{parsed.apar}` not found on this product row; showing all matching releases."
        if parsed.vrm:
            ver_hit = _match_vrm(cand, parsed.vrm)
            if not ver_hit.empty:
                cand = ver_hit
            else:
                known = ", ".join(sorted(cand["vrm"].unique()))
                note = f"Requested release `{parsed.vrm}` not listed locally; showing all tracked versions ({known})."
        distinct_prods = cand["product"].nunique()
        return cand, note

    # Stage 2: Exact normalized or compact match (handles CA7 == CA 7 cleanly!)
    for cand_norm in variants:
        cand_c = _compact(cand_norm)
        hit = pool[(pn == cand_norm) | (pn_comp == cand_c)]
        if not hit.empty:
            hit, vnote = _apply_vrm_ptf_filters(hit)
            return LocalMatchOutcome(
                parsed=parsed, rows=hit, stage="exact", confidence=1.0,
                ambiguous=(hit["product"].nunique() > 1), vrm_note=vnote,
            )

    # Stage 3: Alias matching (BOT_ALIASES) — exact match before substring match!
    alias_targets = []
    for s in variants:
        for key in (s, s.replace(".", " ").strip(), _compact(s)):
            target = BOT_ALIASES.get(key)
            if target and target not in alias_targets:
                alias_targets.append(target)
    for target in alias_targets:
        hit = pool[(pn == target) | (pn_comp == _compact(target))]
        if hit.empty:
            hit = pool[pn.str.contains(re.escape(target), na=False)]
        if not hit.empty:
            hit, vnote = _apply_vrm_ptf_filters(hit)
            return LocalMatchOutcome(
                parsed=parsed, rows=hit, stage="alias", confidence=0.95,
                ambiguous=(hit["product"].nunique() > 1), vrm_note=vnote,
                match_note=f"Resolved alias `{q_prod}` -> `{', '.join(hit['product'].unique()[:3])}`.",
            )

    # Stage 4: Vendor-aware substring & multi-token overlap
    for cand_norm in variants:
        if len(cand_norm) < 3 or re.fullmatch(r"ca\s*\d*", cand_norm):
            continue
        hit = pool[pn.str.contains(re.escape(cand_norm), na=False)]
        if not hit.empty:
            hit, vnote = _apply_vrm_ptf_filters(hit)
            return LocalMatchOutcome(
                parsed=parsed, rows=hit, stage="vendor_token", confidence=0.88,
                ambiguous=(hit["product"].nunique() > 1), vrm_note=vnote,
            )

    stop_words = {"for", "of", "and", "on", "the", "in", "to", "with", "z", "os", "zos", "mvs", "ee", "ca", "bmc", "ibm", "rocket"}
    sig_tokens = [t for t in q_clean.replace(".", " ").split() if len(t) >= 2 and t not in stop_words]
    if sig_tokens:
        mask = pool.apply(
            lambda r: all(t in norm(f"{r['vendor']} {r['product']}").replace(".", " ").split() for t in sig_tokens),
            axis=1,
        )
        hit = pool[mask]
        if not hit.empty:
            hit, vnote = _apply_vrm_ptf_filters(hit)
            return LocalMatchOutcome(
                parsed=parsed, rows=hit, stage="vendor_token", confidence=0.85,
                ambiguous=(hit["product"].nunique() > 1), vrm_note=vnote,
            )

    # Stage 5: Controlled fuzzy matching (>= 0.82 threshold; checks product name, core prefix & aliases)
    if len(q_clean_comp) >= 4:
        q_nums = re.findall(r"\d+", q_clean)
        scored: list[tuple[float, str]] = []
        # Check alias keys first (e.g. 'endevro' ~ 'endevor')
        for a_key, a_target in BOT_ALIASES.items():
            if len(_compact(a_key)) < 4:
                continue
            a_nums = re.findall(r"\d+", a_key)
            if q_nums and a_nums and q_nums != a_nums:
                continue
            sim_a = max(
                difflib.SequenceMatcher(None, q_clean, a_key).ratio(),
                difflib.SequenceMatcher(None, q_clean_comp, _compact(a_key)).ratio(),
            )
            if sim_a >= 0.82:
                matched_p = pool[(pn == a_target) | (pn_comp == _compact(a_target))]
                for pname in matched_p["product"].unique():
                    scored.append((sim_a, pname))

        for prod_name in pool["product"].unique():
            p_norm = norm(prod_name)
            p_comp = _compact(prod_name)
            p_nums = re.findall(r"\d+", p_norm)
            if q_nums and p_nums and q_nums != p_nums:
                continue  # Never merge e.g. CA 7 with CA 11 or CICS 5.6 with 6.2!
            p_head = p_norm.split()[0] if p_norm else ""
            sim = max(
                difflib.SequenceMatcher(None, q_clean, p_norm).ratio(),
                difflib.SequenceMatcher(None, q_clean_comp, p_comp).ratio(),
                difflib.SequenceMatcher(None, q_clean_comp, _compact(p_head)).ratio() if len(p_head) >= 5 else 0.0,
            )
            if sim >= 0.82:
                scored.append((sim, prod_name))
        if scored:
            best_per_prod: dict[str, float] = {}
            for sim, pname in scored:
                if sim > best_per_prod.get(pname, 0.0):
                    best_per_prod[pname] = sim
            ranked = sorted(((s_val, pn_k) for pn_k, s_val in best_per_prod.items()), reverse=True)
            top_sim = ranked[0][0]
            close_names = [name for sim, name in ranked if sim >= max(0.82, top_sim - 0.04)][:5]
            hit = pool[pool["product"].isin(close_names)]
            hit, vnote = _apply_vrm_ptf_filters(hit)
            return LocalMatchOutcome(
                parsed=parsed, rows=hit, stage="fuzzy", confidence=round(top_sim, 2),
                ambiguous=(len(close_names) > 1), vrm_note=vnote,
                match_note=f"Approximate match (confidence {round(top_sim * 100)}%) for `{q_prod}`.",
            )

    return LocalMatchOutcome(parsed=parsed, rows=df.iloc[0:0], stage="none", confidence=0.0)


# ==============================================================================
# STAGE 7: LIVE OFFICIAL VENDOR PRODUCT DISCOVERY & COMPATIBILITY EXTRACTION
# ==============================================================================
def _search_official_vendor_docs(
    product_query: str,
    vendor: str | None,
    target_zos: str,
    fetcher: Callable[[str, int], tuple[str, str]] | None = None,
) -> tuple[list[dict], str]:
    """
    Search direct official vendor documentation catalogs, JSON APIs, and sitemaps cleanly
    (no third-party search engines or CAPTCHA-gated endpoints; strictly official domains).
    Returns (list of {'url', 'title', 'snippet', 'vendor'}, error_note).
    """
    import json

    cache_key = ("official_search_v2", product_query.lower(), vendor or "ALL", target_zos)
    ok_cache, cached = _ttl_get(cache_key)
    if ok_cache:
        return cached  # type: ignore[return-value]

    fetch_fn = fetcher or _fetch_url_text
    q_norm = norm(_strip_embedded_version(product_query))
    q_slug = re.sub(r"[^a-z0-9]+", "-", q_norm).strip("-")
    q_toks = [t for t in q_norm.split() if len(t) >= 2 and t not in ("for", "z", "os", "ibm", "bmc", "ca", "rocket", "asg", "precisely")]
    q_comp = _compact(q_norm)

    results: list[dict] = []
    errors: list[str] = []
    seen_urls: set[str] = set()
    vendors_to_check = [vendor] if vendor else list(VENDORS)

    def _add_hit(url: str, title: str, snippet: str, hit_vendor: str):
        if url in seen_urls or not _is_official_url(url, hit_vendor):
            return
        seen_urls.add(url)
        results.append({"url": url, "title": title, "snippet": snippet, "vendor": hit_vendor})

    for v_name in vendors_to_check:
        if v_name == "IBM" and q_slug:
            # Probe canonical IBM product URL patterns & official SPCR fallback note
            slug_candidates = []
            for base_s in (q_slug, q_slug.removeprefix("ibm-")):
                if not base_s:
                    continue
                for cand_s in (f"z-{base_s}", base_s, f"z-{base_s}-ai-zos", f"{base_s}-for-zos"):
                    if cand_s not in slug_candidates:
                        slug_candidates.append(cand_s)
            for sc in slug_candidates[:4]:
                u = f"https://www.ibm.com/products/{sc}"
                raw_p, err_p = fetch_fn(u, 6)
                if err_p:
                    errors.append(f"{u} ({err_p})")
                    continue
                if raw_p:
                    og_m = re.search(r'<meta[^>]+property=["\']og:title["\'][^>]+content=["\']([^"\']+)["\']', raw_p, re.I)
                    desc_m = re.search(r'<meta[^>]+name=["\']description["\'][^>]+content=["\']([^"\']+)["\']', raw_p, re.I)
                    title_m = re.search(r"<title[^>]*>(.*?)</title>", raw_p, re.I | re.S)
                    title_txt = html.unescape(og_m.group(1) if og_m else (title_m.group(1) if title_m else "")).strip()
                    desc_txt = html.unescape(desc_m.group(1)).strip() if desc_m else _strip_html_visible(raw_p)[:260]
                    # Reject generic IBM 404/SPA wrapper ('IBM Products') unless body mentions product explicitly
                    is_generic = title_txt.lower() in ("ibm products", "")
                    if not is_generic and (not q_toks or (q_comp in _compact(title_txt + " " + desc_txt)) or all(re.search(rf"\b{re.escape(t)}\b", (title_txt + " " + desc_txt).lower()) for t in q_toks)):
                        _add_hit(u, title_txt, desc_txt, "IBM")

        elif v_name == "BMC" and q_toks:
            u_sm = "https://www.bmc.com/sitemap.xml"
            raw_sm, err_sm = fetch_fn(u_sm, 8)
            if err_sm:
                errors.append(f"{u_sm} ({err_sm})")
            elif raw_sm:
                locs = re.findall(r"<loc>(.*?)</loc>", raw_sm)
                for loc in locs:
                    if not _is_official_url(loc, "BMC"):
                        continue
                    loc_low = loc.lower()
                    loc_comp = _compact(loc_low)
                    tok_match = (len(q_comp) >= 4 and q_comp in loc_comp) or all(
                        re.search(rf"(?:^|[^a-z0-9]){re.escape(t)}(?:[^a-z0-9]|$)", loc_low) for t in q_toks
                    )
                    if tok_match and any(k in loc_low for k in ("document", "support", "compat", "ami", "control", "mainview", "solution")):
                        slug_t = loc.rstrip("/").rsplit("/", 1)[-1].replace(".html", "").replace("-", " ").title()
                        _add_hit(loc, f"BMC Official Resource: {slug_t}", f"Listed in BMC official sitemap ({loc}).", "BMC")
                        if len([r for r in results if r["vendor"] == "BMC"]) >= 3:
                            break

        elif v_name in ("Rocket", "ASG") and q_toks:
            u_rk = "https://docs.rocketsoftware.com/sitemap/structured/1.xml"
            raw_rk, err_rk = fetch_fn(u_rk, 8)
            if err_rk:
                errors.append(f"{u_rk} ({err_rk})")
            elif raw_rk:
                locs = re.findall(r"<loc>(.*?)</loc>", raw_rk)
                for loc in locs:
                    if not _is_official_url(loc, v_name):
                        continue
                    loc_low = loc.lower()
                    loc_comp = _compact(loc_low)
                    tok_match = (len(q_comp) >= 4 and q_comp in loc_comp) or all(
                        re.search(rf"(?:^|[^a-z0-9]){re.escape(t)}(?:[^a-z0-9]|$)", loc_low) for t in q_toks
                    )
                    if tok_match:
                        bundle = loc.rstrip("/en-us").rstrip("/").rsplit("/", 1)[-1].replace("_", " ").title()
                        _add_hit(loc, f"Rocket/ASG Official Docs: {bundle}", f"Official documentation bundle listed on docs.rocketsoftware.com ({loc}).", v_name)
                        if len([r for r in results if r["vendor"] == v_name]) >= 3:
                            break

        elif v_name == "Precisely" and q_norm:
            u_pr = f"https://support.precisely.com/wp-json/wp/v2/search?search={urllib.parse.quote_plus(product_query)}"
            raw_pr, err_pr = fetch_fn(u_pr, 8)
            if err_pr:
                errors.append(f"{u_pr} ({err_pr})")
            elif raw_pr:
                try:
                    items_pr = json.loads(raw_pr)
                    if isinstance(items_pr, list):
                        for item_pr in items_pr[:4]:
                            url_pr = str(item_pr.get("url", ""))
                            if url_pr and _is_official_url(url_pr, "Precisely"):
                                _add_hit(url_pr, html.unescape(str(item_pr.get("title", product_query))), f"Official Precisely Support ({item_pr.get('subtype', 'doc')}).", "Precisely")
                except Exception:
                    pass

    note_out = "" if results else ("; ".join(errors[:2]) if errors else "No matching pages found on accessible official vendor endpoints.")
    out = (results, note_out)
    _ttl_set(cache_key, out)
    return out


def _parse_ddg_official_results(raw_html: str, allowed_domains: tuple[str, ...]) -> list[dict]:
    """Parse DuckDuckGo HTML results strictly keeping allowlisted official vendor URLs."""
    hits: list[dict] = []
    seen_urls: set[str] = set()
    blocks = re.findall(
        r'<a[^>]*class="result__a"[^>]*href="([^"]+)"[^>]*>(.*?)</a>(.*?)(?=<div[^>]*class="result\b|$)',
        raw_html,
        re.I | re.S,
    )
    for raw_href, raw_title, tail in blocks:
        # Decode DDG redirect links (`//duckduckgo.com/l/?uddg=...`)
        url = html.unescape(raw_href)
        if "uddg=" in url:
            parsed_q = urllib.parse.parse_qs(urllib.parse.urlparse(url).query)
            if parsed_q.get("uddg"):
                url = parsed_q["uddg"][0]
        if url.startswith("//"):
            url = "https:" + url
        host = (urllib.parse.urlparse(url).hostname or "").lower()
        if not host or not any(host == d or host.endswith("." + d) for d in allowed_domains):
            continue
        if url in seen_urls:
            continue
        seen_urls.add(url)

        title = _strip_html_visible(raw_title)
        snip_m = re.search(r'class="result__snippet"[^>]*>(.*?)</', tail, re.I | re.S)
        snippet = _strip_html_visible(snip_m.group(1)) if snip_m else ""
        # Identify matched vendor from host
        hit_vendor = next(
            (v for v, doms in OFFICIAL_VENDOR_DOMAINS.items() if any(host == d or host.endswith("." + d) for d in doms)),
            None,
        )
        hits.append({"url": url, "title": title, "snippet": snippet, "vendor": hit_vendor})
    return hits[:6]


def _check_broadcom_live_grid(
    product_query: str,
    target_zos: str,
    fetcher: Callable[[str, int], tuple[str, str]] | None = None,
) -> ExternalDiscoveryResult | None:
    """Check Broadcom's public z/OS compatibility HTML grid directly for missing Broadcom products."""
    fetch_fn = fetcher or _fetch_url_text
    grid_url = "https://ftpdocs.broadcom.com/phpdocs/0/MSPSaccount/COMPAT/zos_compat.HTML"
    raw, err = fetch_fn(grid_url, 10)
    if not raw:
        return None
    v_tag = f"V{target_zos[0]}R{target_zos[2]}" if "." in target_zos else target_zos
    q_comp = _compact(_strip_embedded_version(product_query))
    q_tokens = [t for t in norm(product_query).split() if len(t) >= 2 and t not in ("ca", "broadcom", "for", "z", "os")]
    matches = []
    for chunk in raw.split('<li class="list-group-item">')[1:]:
        vis = _strip_html_visible(chunk)
        v_low = vis.lower()
        if (q_comp and q_comp in _compact(vis)) or (q_tokens and all(t in v_low for t in q_tokens)):
            matches.append((vis, v_tag.lower() in v_low))
    if not matches:
        return None
    zos_matches = [m for m, has_v in matches if has_v]
    all_text = " | ".join(zos_matches[:3] or [m for m, _ in matches[:3]])
    ptfs = list(dict.fromkeys(CONCRETE_PTF_RE.findall(all_text)))[:10]
    fixcats = list(dict.fromkeys(FIXCAT_RE.findall(all_text)))[:4]
    if zos_matches:
        return ExternalDiscoveryResult(
            category="Result B",
            query=product_query,
            product_name=zos_matches[0].split("Fix Category")[0].strip()[:90],
            vendor="Broadcom",
            target_zos=target_zos,
            official_urls=[grid_url],
            zos_evidence=f"Found live compatibility entry mentioning `{v_tag}` on Broadcom public compatibility grid: {zos_matches[0][:220]}",
            ptf_apar_ids=ptfs + [f for f in fixcats if f not in ptfs],
            missing_verification="Cross-check EOS date and complete PTF list on Broadcom Support before cutover.",
            status_message="Product discovered externally – not yet verified in the local compatibility matrix.",
        )
    return ExternalDiscoveryResult(
        category="Result C",
        query=product_query,
        product_name=matches[0][0].split("Fix Category")[0].strip()[:90],
        vendor="Broadcom",
        target_zos=target_zos,
        official_urls=[grid_url],
        zos_evidence=f"Listed on Broadcom grid ({matches[0][0][:180]}), but no explicit `{v_tag}` compatibility tag matched.",
        missing_verification=f"Verify compatibility with z/OS {target_zos} on Broadcom compatibility grid / Support.",
        status_message="Product found, but compatibility with the selected z/OS release could not be verified from the available official documentation.",
    )


def _check_ibm_spcr(
    product_query: str,
    target_zos: str,
    vrm: str = "",
    fetcher: Callable[[str, int], tuple[str, str]] | None = None,
) -> tuple[ExternalDiscoveryResult | None, str]:
    """
    Query IBM's official Software Product Compatibility Reports (SPCR) JSON endpoints
    to discover IBM z/OS products and verify per-z/OS support status directly from ibm.com.
    Returns (ExternalDiscoveryResult | None, error_note).
    """
    import json

    fetch_fn = fetcher or _fetch_url_text
    base_clean = _strip_embedded_version(product_query).strip()
    no_ibm = re.sub(r"\bibm\b", " ", base_clean, flags=re.I)
    no_ibm = re.sub(r"\s+", " ", no_ibm).strip()
    tokens = [t for t in norm(no_ibm).split() if len(t) >= 2 and t not in ("for", "on", "z", "os")]
    if not tokens:
        return None, ""

    search_terms: list[str] = []
    for cand in (no_ibm, " ".join(tokens), max(tokens, key=len)):
        cand_s = cand.strip()
        if len(cand_s) >= 3 and cand_s not in search_terms:
            search_terms.append(cand_s)

    matched_items: list[dict] = []
    spcr_errs: list[str] = []
    for st in search_terms:
        search_url = (
            "https://www.ibm.com/software/reports/compatibility/clarity-reports/report/json/"
            f"getMatchingDeliverables?filterCode=swsystemrequirementsFP&reportType=dsr&searchTerms={urllib.parse.quote(st)}"
        )
        if not _is_official_url(search_url, "IBM"):
            continue
        raw_s, err_s = fetch_fn(search_url, 10)
        if err_s:
            spcr_errs.append(f"IBM SPCR ({err_s})")
            continue
        if not raw_s:
            continue
        try:
            items = json.loads(raw_s)
        except Exception:
            continue
        if not isinstance(items, list) or not items:
            continue
        for it in items:
            if not isinstance(it, dict) or not it.get("id"):
                continue
            dname = str(it.get("deliverableName") or "")
            dname_low = dname.lower()
            if all(re.search(rf"\b{re.escape(t)}\b", dname_low) for t in tokens):
                matched_items.append(it)
        if matched_items:
            break

    if not matched_items:
        return None, (spcr_errs[0] if spcr_errs else "")

    # Deduplicate by deliverable id, prioritizing optional VRM match and Product-level records
    seen_ids: set[str] = set()
    deduped: list[dict] = []
    for it in matched_items:
        did = str(it.get("id"))
        if did not in seen_ids:
            seen_ids.add(did)
            deduped.append(it)

    if vrm:
        vrm_hits = [it for it in deduped if str(it.get("version") or "").startswith(vrm)]
        if vrm_hits:
            deduped = vrm_hits

    type_rank = {"Product": 0, "Product Release": 1, "Product Mod Level": 2}
    deduped.sort(key=lambda it: (type_rank.get(str(it.get("type") or ""), 5), str(it.get("deliverableName") or "")))

    target_re = re.compile(rf"\bz\s*/?\s*os\s+{re.escape(target_zos)}\b", re.I)
    supporting: list[dict] = []
    partial_other_zos: list[dict] = []
    ptf_hits: list[str] = []
    fixcats: list[str] = []

    for it in deduped[:4]:
        did = str(it.get("id"))
        os_url = (
            "https://www.ibm.com/software/reports/compatibility/clarity-reports/report/json/"
            f"getTSROsSupportSummary?deliverableId={urllib.parse.quote(did)}"
        )
        raw_os, err_os = fetch_fn(os_url, 10)
        if not raw_os or err_os:
            continue
        try:
            payload = json.loads(raw_os)
        except Exception:
            continue
        if not isinstance(payload, dict):
            continue

        zos_rows = [
            r for r in payload.get("osSupportDetails", [])
            if isinstance(r, dict) and ("z/os" in str(r.get("osFamily") or "").lower() or "z/os" in str(r.get("os") or "").lower())
        ]
        if not zos_rows:
            continue

        supported_labels: list[str] = []
        matched_target_row: dict | None = None
        for r in zos_rows:
            os_lbl = re.sub(r"\s+", " ", str(r.get("os") or "")).strip()
            if os_lbl and os_lbl not in supported_labels:
                supported_labels.append(os_lbl)
            if target_re.search(os_lbl):
                matched_target_row = r

        fn_texts: list[str] = []
        for fn in payload.get("footnotes", []) or []:
            if isinstance(fn, dict) and fn.get("note"):
                fn_texts.append(str(fn.get("note")))
        if matched_target_row:
            for fn in matched_target_row.get("footnotes", []) or []:
                if isinstance(fn, dict) and fn.get("note"):
                    fn_texts.append(str(fn.get("note")))
        fn_blob = " ".join(fn_texts)
        for p in CONCRETE_PTF_RE.findall(fn_blob):
            if p not in ptf_hits:
                ptf_hits.append(p)
        for fc in FIXCAT_RE.findall(fn_blob):
            if fc not in fixcats:
                fixcats.append(fc)

        report_url = (
            "https://www.ibm.com/software/reports/compatibility/clarity-reports/report/html/osForProduct"
            f"?deliverableId={did}&osPlatforms=spcrAllValues&duComponentIds=spcrAllValues"
            "&mandatoryCapIds=spcrAllValues&optionalCapIds=spcrAllValues"
        )
        entry = {
            "name": str(it.get("deliverableName") or product_query),
            "version": str(it.get("version") or (matched_target_row.get("productMinimum") if matched_target_row else "") or ""),
            "os_min": str((matched_target_row or {}).get("osMinimum") or "Base"),
            "prod_min": str((matched_target_row or {}).get("productMinimum") or it.get("version") or ""),
            "hardware": str((matched_target_row or {}).get("hardware") or "").strip(),
            "bitness": str((matched_target_row or {}).get("bitVersion") or "").strip(),
            "supported_zos": supported_labels,
            "last_modified": str(payload.get("lastModified") or "").strip(),
            "report_url": report_url,
        }
        if matched_target_row:
            supporting.append(entry)
        else:
            partial_other_zos.append(entry)

    if supporting:
        top = supporting[0]
        family_summary = "; ".join(
            f"{e['name']} {e['version']} (z/OS {target_zos} supported; OS Min: {e['os_min']})"
            for e in supporting[:4]
        )
        all_supported_zos = ", ".join(top["supported_zos"][-6:]) if top["supported_zos"] else f"z/OS {target_zos}"
        hw_note = f"; Hardware: {top['hardware']}" if top["hardware"] else ""
        bit_note = f"; Bitness: {top['bitness']}" if top["bitness"] else ""
        last_mod_note = f"; SPCR updated {top['last_modified']}" if top["last_modified"] else ""
        return ExternalDiscoveryResult(
            category="Result B",
            query=product_query,
            product_name=f"{top['name']} {top['version']}".strip(),
            vendor="IBM",
            target_zos=target_zos,
            family_or_component=family_summary,
            release=top["prod_min"] or top["version"] or "See SPCR report",
            official_urls=[e["report_url"] for e in supporting[:3]],
            zos_evidence=(
                f"IBM SPCR Official Report confirmed support for z/OS {target_zos} "
                f"(Listed z/OS releases: {all_supported_zos}; Product Minimum: {top['prod_min'] or 'See report'}; "
                f"OS Minimum: {top['os_min']}{hw_note}{bit_note}{last_mod_note})."
            ),
            ptf_apar_ids=(ptf_hits[:8] + [f for f in fixcats[:4] if f not in ptf_hits]),
            eos_info="Not published in SPCR OS report (verify in IBM Software Lifecycle portal)",
            missing_verification="Verify exact SMP/E FIXCAT / APAR levels and IBM Lifecycle EOS date in local matrix before cutover.",
            status_message="Product discovered externally – not yet verified in the local compatibility matrix.",
        ), ""

    if partial_other_zos:
        top = partial_other_zos[0]
        listed_zos = ", ".join(top["supported_zos"]) if top["supported_zos"] else "none listed"
        return ExternalDiscoveryResult(
            category="Result C",
            query=product_query,
            product_name=f"{top['name']} {top['version']}".strip(),
            vendor="IBM",
            target_zos=target_zos,
            family_or_component="; ".join(f"{e['name']} {e['version']}" for e in partial_other_zos[:4]),
            release=top["prod_min"] or top["version"],
            official_urls=[e["report_url"] for e in partial_other_zos[:3]],
            zos_evidence=(
                f"IBM SPCR Official Report lists `{top['name']} {top['version']}` for {listed_zos}, "
                f"but z/OS {target_zos} was not listed in `osSupportDetails`."
            ),
            eos_info="Verify IBM Software Lifecycle portal for upgrade/EOS status.",
            missing_verification=f"Confirm whether a newer release in SPCR supports z/OS {target_zos}.",
            status_message="Product found, but compatibility with the selected z/OS release could not be verified from the available official documentation.",
        ), ""

    return None, (spcr_errs[0] if spcr_errs else "")


def discover_external_product(
    parsed: ParsedBotEntity,
    target_zos: str,
    fetcher: Callable[[str, int], tuple[str, str]] | None = None,
) -> ExternalDiscoveryResult:
    """
    Stage 7 external official vendor discovery for products missing from local CSVs.
    Strictly distinguishes Result B (found + compatibility evidence), Result C (exists + unverified compatibility),
    and Result D (not found / inaccessible).
    """
    q_prod = parsed.product.strip() or parsed.raw.strip()
    inferred_v = parsed.vendor or _infer_vendor_from_product_text(f"{parsed.raw} {q_prod}")
    cache_key = ("discover_ext", _compact(q_prod), inferred_v or "ALL", target_zos, parsed.vrm)
    ok_c, cached = _ttl_get(cache_key)
    if ok_c:
        return cached  # type: ignore[return-value]

    fetch_fn = fetcher or _fetch_url_text

    # 1. If Broadcom (or inferred Broadcom), inspect Broadcom's live HTML grid directly
    if inferred_v == "Broadcom":
        bc_res = _check_broadcom_live_grid(q_prod, target_zos, fetcher=fetch_fn)
        if bc_res is not None:
            _ttl_set(cache_key, bc_res)
            return bc_res

    # 1b. If IBM or unspecified vendor, inspect IBM SPCR official compatibility API directly
    spcr_err = ""
    if inferred_v in (None, "IBM"):
        ibm_res, spcr_err = _check_ibm_spcr(q_prod, target_zos, vrm=parsed.vrm, fetcher=fetch_fn)
        if ibm_res is not None:
            _ttl_set(cache_key, ibm_res)
            return ibm_res

    # 2. Search official vendor domains via allowlisted search
    hits, search_err = _search_official_vendor_docs(q_prod, inferred_v, target_zos, fetcher=fetch_fn)
    # Only broaden across all 6 official domains when vendor was merely inferred, never when user explicitly specified one
    if not hits and inferred_v and not parsed.vendor:
        hits, search_err2 = _search_official_vendor_docs(q_prod, None, target_zos, fetcher=fetch_fn)
        search_err = search_err or search_err2

    if not hits:
        lim = search_err or (
            f"Checked official documentation for `{inferred_v or 'all 6 vendors'}` — some portals (e.g., Rocket Support / BMC PAC / IBM SPCR UI) require interactive JS or customer authentication."
        )
        res_d = ExternalDiscoveryResult(
            category="Result D",
            query=parsed.raw,
            product_name=q_prod,
            vendor=inferred_v,
            target_zos=target_zos,
            official_urls=[VENDOR_PRIMARY_DOCS[inferred_v]] if inferred_v in VENDOR_PRIMARY_DOCS else [],
            status_message="No matching product found in the local database or the official vendor sources checked.",
            limitation_note=lim,
        )
        _ttl_set(cache_key, res_d)
        return res_d

    # Filter hits to those whose title or snippet actually relates to the queried product tokens
    q_toks = [t for t in norm(q_prod).split() if len(t) >= 2 and t not in ("for", "z", "os", "ibm", "bmc", "ca", "rocket")]
    relevant = [
        h for h in hits
        if not q_toks or any(t in (h["title"] + " " + h["snippet"] + " " + h["url"]).lower() for t in q_toks)
    ]
    if not relevant:
        res_d = ExternalDiscoveryResult(
            category="Result D",
            query=parsed.raw,
            product_name=q_prod,
            vendor=inferred_v,
            target_zos=target_zos,
            official_urls=[h["url"] for h in hits[:2]],
            status_message="No matching product found in the local database or the official vendor sources checked.",
            limitation_note="Official vendor search returned no results mentioning this product name.",
        )
        _ttl_set(cache_key, res_d)
        return res_d

    top_hit = relevant[0]
    disc_vendor = top_hit["vendor"] or inferred_v
    official_urls = [h["url"] for h in relevant[:3]]

    # Inspect up to 2 relevant official HTML pages for explicit z/OS compatibility, release, PTF/APAR & EOS
    combined_snippets = " ".join(f"{h['title']} {h['snippet']}" for h in relevant[:3])
    page_texts: list[str] = []
    auth_blocked = False
    for url in official_urls[:2]:
        if url.lower().endswith(".pdf"):
            continue
        raw_p, p_err = fetch_fn(url, 6)
        if p_err in ("HTTP 401", "HTTP 403"):
            auth_blocked = True
        elif raw_p:
            vis = _strip_html_visible(raw_p)
            if any(tok in vis.lower() for tok in ("sign in to", "log in to", "login required")) and len(vis) < 2500:
                auth_blocked = True
            else:
                page_texts.append(vis[:25000])

    evidence_corpus = (combined_snippets + " " + " ".join(page_texts)).strip()

    # Check explicit z/OS <target_zos> compatibility evidence (requires BOTH z/OS <ver> and compatibility context nearby)
    v_esc = re.escape(target_zos)
    v_tag = f"V{target_zos[0]}R{target_zos[2]}" if "." in target_zos else target_zos
    compat_ctx = re.search(
        rf"(?:(?:compatible|support(?:ed|s)?|certif(?:ied|ies)|tolerat(?:ion|e)|runs?\s+on|requires?)[^.{{}}]{{0,90}}\b(?:z\s*/?\s*os\s*{v_esc}|{v_tag})\b"
        rf"|\b(?:z\s*/?\s*os\s*{v_esc}|{v_tag})\b[^.{{}}]{{0,90}}(?:compatible|support(?:ed|s)?|certif(?:ied|ies)|tolerat(?:ion|e)))",
        evidence_corpus,
        re.I,
    )
    incompat_ctx = re.search(
        rf"(?:not\s+compatible|unsupported|not\s+supported|end\s+of\s+support)[^.{{}}]{{0,70}}\b(?:z\s*/?\s*os\s*{v_esc}|{v_tag})\b",
        evidence_corpus,
        re.I,
    )

    # Extract concrete APAR/PTF/FIXCAT numbers mentioned near z/OS or product context
    ptf_hits = list(dict.fromkeys(CONCRETE_PTF_RE.findall(evidence_corpus)))[:8]
    fixcats = list(dict.fromkeys(FIXCAT_RE.findall(evidence_corpus)))[:4]
    rel_m = re.search(r"\b(?:V?\d+\.\d+(?:\.\d+)?)\b", top_hit["title"] + " " + top_hit["snippet"])
    eos_m = re.search(r"(?:end\s+of\s+(?:service|support)[^.]{0,80})", evidence_corpus, re.I)

    # Identify product family cleanly from top official title
    clean_title = re.sub(r"\s*[-|].*$", "", top_hit["title"]).strip() or q_prod

    if incompat_ctx or compat_ctx:
        excerpt = (incompat_ctx or compat_ctx).group(0).strip()
        res_b = ExternalDiscoveryResult(
            category="Result B",
            query=parsed.raw,
            product_name=clean_title,
            vendor=disc_vendor,
            target_zos=target_zos,
            family_or_component=top_hit["title"],
            release=rel_m.group(0) if rel_m else "See official docs",
            official_urls=official_urls,
            zos_evidence=f"Official page statement: \"{excerpt[:220]}\"",
            ptf_apar_ids=ptf_hits + [f for f in fixcats if f not in ptf_hits],
            eos_info=eos_m.group(0).strip()[:140] if eos_m else "Not stated on overview page (verify in Vendor Lifecycle portal)",
            missing_verification="Requires formal verification in local CSV matrix & SMP/E FIXCAT check before production cutover.",
            status_message="Product discovered externally – not yet verified in the local compatibility matrix.",
            limitation_note="Some portal/SPCR pages require interactive lookup or authentication." if auth_blocked else "",
        )
        _ttl_set(cache_key, res_b)
        return res_b

    # Official documentation confirms product exists, but explicit z/OS <target_zos> compatibility wasn't verifiable
    lim_note = ""
    if disc_vendor == "IBM" and spcr_err:
        lim_note = f"{spcr_err} — open the official IBM SPCR portal link to view detailed release requirements."
        if VENDOR_PRIMARY_DOCS["IBM"] not in official_urls:
            official_urls = official_urls[:2] + [VENDOR_PRIMARY_DOCS["IBM"]]
    elif auth_blocked:
        lim_note = "Detailed release requirements may sit behind interactive SPCR or authenticated vendor support portals."

    res_c = ExternalDiscoveryResult(
        category="Result C",
        query=parsed.raw,
        product_name=clean_title,
        vendor=disc_vendor,
        target_zos=target_zos,
        family_or_component=top_hit["title"],
        release=rel_m.group(0) if rel_m else "See official docs",
        official_urls=official_urls,
        zos_evidence=f"Product confirmed on official `{disc_vendor or 'vendor'}` domain ({top_hit['snippet'][:180]}).",
        ptf_apar_ids=ptf_hits + [f for f in fixcats if f not in ptf_hits],
        eos_info=eos_m.group(0).strip()[:140] if eos_m else "Not stated on public page",
        missing_verification=f"Verified compatibility statement specifically for z/OS {target_zos}, required APAR/PTFs, and EOS date.",
        status_message="Product found, but compatibility with the selected z/OS release could not be verified from the available official documentation.",
        limitation_note=lim_note,
    )
    _ttl_set(cache_key, res_c)
    return res_c


# ==============================================================================
# FORMATTING STRUCTURED PRODUCT BOT RESPONSES
# ==============================================================================
def _format_local_entry_markdown(
    outcome: LocalMatchOutcome,
    target_zos: str,
    live_lookup: bool = True,
) -> list[str]:
    """Format a single matched product with clear sections (skipping empty optional notes)."""
    parsed = outcome.parsed
    rows = outcome.rows
    scol, pcol, _prev, _ = VER[target_zos]
    lines: list[str] = []

    v_badge = parsed.vendor or ", ".join(sorted(rows["vendor"].unique()))
    match_label = (
        f"Local Verified Matrix (`{outcome.stage}` match)"
        if outcome.stage != "fuzzy"
        else f"Local Matrix (`fuzzy` match — confidence {int(outcome.confidence * 100)}%)"
    )

    lines.append(f"### {parsed.raw}")
    lines.append(f"**1. Product Identification:** Product `{parsed.product or parsed.raw}` · Vendor `{v_badge}` · Target OS `z/OS {target_zos}` · Verification Status: **{match_label}**")
    if parsed.vendor_typo_corrected:
        lines.append(f"> ℹ️ Vendor typo handled automatically: {parsed.vendor_typo_corrected}")
    if parsed.zos_conflict_note:
        lines.append(f"> ⚠️ {parsed.zos_conflict_note}")
    if outcome.match_note:
        lines.append(f"> ℹ️ {outcome.match_note}")
    if outcome.vrm_note:
        lines.append(f"> ℹ️ {outcome.vrm_note}")
    if outcome.ambiguous and len(rows["product"].unique()) > 1:
        prods_list = ", ".join(f"`{p}`" for p in rows["product"].unique()[:5])
        lines.append(f"> 🔎 Multiple related releases matched ({prods_list}) — please specify the exact product name/release to narrow further.")

    lines.append("**2. Local Compatibility Results & Verification:**")
    v_series = verdict(rows, target_zos)
    for (_, r), v_label in zip(rows.iterrows(), v_series):
        status_tag = "⛔ Verified Incompatible (Result E)" if r[scol] == "No" else f"{v_label} (Result A)"
        lines.append(f"- **{r['vendor']} | {r['product']} `{r['vrm']}`** — {status_tag}")
        lines.append(
            f"  - **z/OS Compatibility:** z/OS 3.2: `{r['zos32']}` · z/OS 3.1: `{r['zos31']}` · z/OS 2.5: `{r['zos25']}`"
        )
        ptf_ids = extract_ptf_ids(r[pcol])
        if str(r[pcol]).startswith("Yes"):
            lines.append(f"  - **Required PTFs and APARs (z/OS {target_zos}):** `{ptf_ids}` — *{r[pcol]}*")
            if live_lookup and not has_concrete_ptf_number(r[pcol]):
                live_ids, live_note = fetch_live_vendor_ptfs(r["vendor"], r["product"], r["vrm"], r["link"], target_zos)
                if live_ids:
                    lines.append(f"  - **Live Official PTF Check:** `{', '.join(live_ids)}` ({live_note})")
                else:
                    lines.append(f"  - **Live Official PTF Check:** {live_note}")
        elif r[pcol] and r[pcol] != "No":
            lines.append(f"  - **PTF / Maintenance Status:** {r[pcol]}")
        else:
            lines.append(f"  - **Required PTFs (z/OS {target_zos}):** No additional PTF required")

        if r["eos_date"] or r["latest_version"]:
            lines.append(f"  - **End-of-Support & Release:** EOS `{r['eos_date']}` · Latest Version `{r['latest_version']}`")
        if r["comments"]:
            lines.append(f"  - **Notes:** {r['comments']}")
        if r["link"]:
            lines.append(f"  - **Official Source:** [{r['link']}]({r['link']}) (*{r['data_status']}*, checked `{r['last_checked']}`)")
    lines.append("")
    return lines


def _format_external_discovery_markdown(ext: ExternalDiscoveryResult) -> list[str]:
    """Format Result B / Result C / Result D cleanly without fabricating compatibility."""
    lines: list[str] = [f"### {ext.query}"]
    lines.append(
        f"**1. Product Identification:** Product `{ext.product_name}` · Vendor `{ext.vendor or 'Unknown / Multiple Official Sites'}` · Target OS `z/OS {ext.target_zos}`  "
    )
    lines.append("")
    lines.append(f"**2. External Product Discovery ({ext.category}):** {ext.status_message}")
    if ext.category == "Result B":
        is_ext_incompat = any(tok in (ext.zos_evidence or "").lower() for tok in ("not compatible", "unsupported", "not supported"))
        if is_ext_incompat:
            lines.append(f"- **z/OS Compatibility Verdict:** ⛔ **Incompatible / Unsupported on z/OS {ext.target_zos}** *(reported on official vendor source)*")
        else:
            lines.append(
                f"- **z/OS Compatibility Verdict:** ✅ **Compatible with z/OS {ext.target_zos}** "
                f"*(verified live from official {ext.vendor or 'vendor'} documentation; not yet added to the local CSV matrix)*"
            )
    if ext.family_or_component and ext.family_or_component != ext.product_name:
        lines.append(f"- **Product Family / Component:** {ext.family_or_component}")
    if ext.release:
        lines.append(f"- **Release Referenced:** `{ext.release}`")
    if ext.zos_evidence:
        lines.append(f"- **z/OS Compatibility Evidence:** {ext.zos_evidence}")
    if ext.ptf_apar_ids:
        lines.append(f"- **PTF / APAR / FIXCAT Mentions:** `{', '.join(ext.ptf_apar_ids)}`")
    if ext.eos_info:
        lines.append(f"- **End-of-Support Info:** {ext.eos_info}")
    if ext.missing_verification:
        lines.append(f"- **Needs Further Verification:** {ext.missing_verification}")
    if ext.official_urls:
        links_md = " · ".join(f"[{u}]({u})" for u in ext.official_urls)
        lines.append(f"- **Official Sources:** {links_md}")
    if ext.limitation_note:
        lines.append(f"- **Access / Lookup Note:** {ext.limitation_note}")
    lines.append("")
    return lines


# ==============================================================================
# RAG INDEX & MAIN ENTRYPOINTS
# ==============================================================================
@dataclass
class RagIndex:
    df: pd.DataFrame
    vectorizer: TfidfVectorizer
    matrix: object

    @classmethod
    def build(cls, df: pd.DataFrame) -> "RagIndex":
        d = df.reset_index(drop=True)
        texts = d.apply(
            lambda r: (f"{r['vendor']} {r['product']} version {r['vrm']} z/OS 3.2 {r['zos32']} z/OS 3.1 {r['zos31']} z/OS 2.5 {r['zos25']} "
                       f"PTF {r['ptf_required']} {r['ptf_required_31']} {r['ptf_required_25']} "
                       f"EOS {r['eos_date']} latest {r['latest_version']} {r['comments']}"),
            axis=1,
        ).tolist()
        vec = TfidfVectorizer(stop_words="english", ngram_range=(1, 2), sublinear_tf=True)
        return cls(df=d, vectorizer=vec, matrix=vec.fit_transform(texts))

    def retrieve(self, query: str, top_k: int = 12) -> pd.DataFrame:
        if self.df.empty:
            return self.df
        sims = cosine_similarity(self.vectorizer.transform([query]), self.matrix).ravel()
        idx = [i for i in sims.argsort()[::-1][:top_k] if sims[i] > 0]
        return self.df.iloc[idx]


def is_product_list_query(text: str) -> bool:
    """True when the user entered a product list (or bare product/vendor name) rather than a catalog question."""
    return parse_catalog_question(text) is None


def format_question_fallback(rows: pd.DataFrame, version: str = "3.2", header_note: str = "") -> str:
    """Deterministic grouped summary for catalog questions (always computes counts solely on `rows`)."""
    if rows.empty:
        return "No matching rows were found in the local matrix for that filter."
    scol, pcol, _, _ = VER[version]
    s = CompatibilityDB.summarize(rows, version)
    vendors_present = ", ".join(sorted(rows["vendor"].unique()))
    lines = []
    if header_note:
        lines.append(f"> ⚠️ {header_note}\n")
    lines.append(
        f"**Matched {s['total']} release(s)** across `{vendors_present}` for **z/OS {version}** "
        f"(✅ Compatible: **{s['yes']}**, 🔧 Need PTFs: **{s['ptf']}**, ⛔ Not compatible: **{s['no']}**, ⏳ In progress: **{s['in_progress']}**):\n"
    )
    v_series = verdict(rows, version)
    rows_with_v = rows.copy()
    rows_with_v["_verdict"] = v_series.values
    for vendor, grp in rows_with_v.groupby("vendor", sort=False):
        lines.append(f"**{vendor} ({len(grp)} releases)**")
        for _, r in grp.iterrows():
            ptf_badge = f" (`{extract_ptf_ids(r[pcol])}`)" if str(r[pcol]).startswith("Yes") else ""
            lines.append(
                f"- **{r['product']} `{r['vrm']}`** — {r['_verdict']} | "
                f"R3.2: `{r['zos32']}`, R3.1: `{r['zos31']}`, R2.5: `{r['zos25']}` | "
                f"PTF (R{version}): {r[pcol]}{ptf_badge} | EOS: {r['eos_date']} | Latest: `{r['latest_version']}` "
                f"([Source]({r['link']}))"
            )
        lines.append("")
    lines.append("*Always confirm against the live vendor page before production changes.*")
    return "\n".join(lines)


def _rows_text(rows: pd.DataFrame) -> str:
    return "\n".join(
        f"- {r['vendor']} | {r['product']} {r['vrm']} | z/OS 2.5: {r['zos25']} | z/OS 3.1: {r['zos31']} | R3.2: {r['zos32']} | "
        f"PTF: {r['ptf_required']} | EOS: {r['eos_date']} | latest: {r['latest_version']} | "
        f"{r['comments']} | source: {r['link']} ({r['data_status']})"
        for _, r in rows.iterrows()
    )


def llm_available() -> bool:
    """True if a local Ollama server is reachable."""
    try:
        urllib.request.urlopen(OLLAMA_HOST + "/api/tags", timeout=2)
        return True
    except Exception:
        return False


def generate_answer(question: str, rows: pd.DataFrame, model: str | None = None) -> str:
    """Ask a local Ollama model (Granite / Llama) constrained strictly to the filtered `rows`."""
    import json

    body = _rows_text(rows) if not rows.empty else "(no matching rows)"
    payload = {
        "model": model or DEFAULT_MODEL,
        "stream": False,
        "options": {"temperature": 0, "num_ctx": 8192},
        "messages": [
            {"role": "system", "content": SYSTEM_PROMPT},
            {"role": "user", "content": f"Question: {question}\n\nMATRIX ROWS (AUTHORITATIVE FILTERED SUBSET):\n{body}"},
        ],
    }
    req = urllib.request.Request(OLLAMA_HOST + "/api/chat", data=json.dumps(payload).encode(),
                                 headers={"Content-Type": "application/json"})
    with urllib.request.urlopen(req, timeout=300) as r:
        return json.loads(r.read())["message"]["content"]


def _handle_catalog_question(
    cq: ParsedCatalogQuestion,
    db: CompatibilityDB,
    version: str,
    top_k: int,
    use_llm: bool,
) -> tuple[str, pd.DataFrame]:
    """Execute strict deterministic vendor, z/OS, and intent filtering BEFORE any summary or LLM call."""
    if cq.vendor_ambiguous:
        return (
            "Multiple vendor names were mentioned in your question. Please ask about one vendor at a time "
            "(IBM, Broadcom, BMC, Rocket, Precisely, or ASG) or omit the vendor name to search all six.",
            db.df.iloc[0:0],
        )

    use_ver = cq.target_zos or version
    scol, pcol, _, _ = VER[use_ver]
    df_f = db.df

    # Step 1: Strict vendor isolation BEFORE status & summary calculation
    if cq.vendor:
        df_f = df_f[df_f["vendor"] == cq.vendor]

    # Step 2: Target z/OS compatibility intent filtering
    if cq.status_intent == "compatible":
        df_f = df_f[df_f[scol] == "Yes"]
    elif cq.status_intent == "incompatible":
        df_f = df_f[df_f[scol] == "No"]
    elif cq.status_intent == "ptf_required":
        df_f = df_f[(df_f[scol] == "Yes") & df_f[pcol].str.startswith("Yes")]
    elif cq.status_intent == "in_progress":
        df_f = df_f[df_f[scol] == "In Progress"]

    # Step 3: Optional topic sub-filtering within the ALREADY vendor-filtered subset
    if cq.keywords and not df_f.empty:
        sub = RagIndex.build(df_f).retrieve(cq.keywords, top_k=max(top_k, len(df_f)))
        if not sub.empty:
            df_f = sub

    df_f = df_f.drop_duplicates(subset=["vendor", "product", "vrm"]).reset_index(drop=True)
    if df_f.empty:
        v_txt = f" for vendor `{cq.vendor}`" if cq.vendor else ""
        return (
            f"No `{cq.status_intent}` products were found{v_txt} on **z/OS {use_ver}** in the local compatibility matrix.",
            df_f,
        )

    # Cap LLM context safely while always keeping all filtered rows for deterministic table & summary counts
    if use_llm and len(df_f) <= 45:
        try:
            ans = generate_answer(cq.raw, df_f)
            return ans, df_f
        except Exception as e:
            logger.debug("Ollama fallback triggered: %s", e)

    return format_question_fallback(df_f, version=use_ver, header_note=cq.zos_conflict_note), df_f


def answer_query_structured(
    query: str,
    db: CompatibilityDB,
    version: str = "3.2",
    top_k: int = 25,
    use_llm: bool = False,
    live_lookup: bool = True,
    external_fetcher: Callable[[str, int], tuple[str, str]] | None = None,
) -> dict:
    """
    Structured Product Bot entrypoint returning Markdown reply, filtered DataFrame rows,
    local match outcomes, and external discovery outcomes for rich Tab 3 rendering & testing.
    """
    q_text = str(query or "").strip()
    if not q_text:
        return {
            "reply": "Enter one or more product names, a vendor name, or ask a compatibility question.",
            "rows": db.df.iloc[0:0],
            "local_outcomes": [],
            "external_discoveries": [],
            "mode": "empty",
            "effective_version": version,
        }

    # Check if this is a structured vendor/catalog question first (vendor isolation enforced!)
    cq = parse_catalog_question(q_text, ui_version=version)
    if cq is not None:
        rep, rows = _handle_catalog_question(cq, db, version=version, top_k=top_k, use_llm=use_llm)
        return {
            "reply": rep,
            "rows": rows,
            "local_outcomes": [],
            "external_discoveries": [],
            "mode": "catalog_question",
            "parsed_question": cq,
            "effective_version": cq.target_zos or version,
        }

    # Parse one or multiple product inputs independently
    items = parse_product_list(q_text)
    if not items:
        items = [q_text]

    local_outcomes: list[LocalMatchOutcome] = []
    external_discoveries: list[ExternalDiscoveryResult] = []
    all_hit_frames: list[pd.DataFrame] = []
    md_sections: list[str] = []
    effective_ver = version

    for item in items:
        parsed = parse_bot_entity(item, ui_version=version)
        item_zos = parsed.target_zos or version
        if len(items) == 1 and parsed.target_zos:
            effective_ver = parsed.target_zos

        outcome = bot_match_single_product(db, parsed)
        if not outcome.rows.empty:
            local_outcomes.append(outcome)
            all_hit_frames.append(outcome.rows)
            md_sections.extend(_format_local_entry_markdown(outcome, target_zos=item_zos, live_lookup=live_lookup))
            continue

        # Local DB had no reliable match -> Stage 7 external official discovery ONLY when enabled
        if live_lookup:
            ext = discover_external_product(parsed, target_zos=item_zos, fetcher=external_fetcher)
        else:
            ext = ExternalDiscoveryResult(
                category="Result D",
                query=item,
                product_name=parsed.product or item,
                vendor=parsed.vendor or _infer_vendor_from_product_text(item),
                target_zos=item_zos,
                status_message="No matching product found in the local database (live external vendor discovery is disabled).",
                limitation_note="Enable the 'Search official vendor websites' checkbox above to check official vendor documentation live.",
            )
        external_discoveries.append(ext)
        md_sections.extend(_format_external_discovery_markdown(ext))

    matched_df = (
        pd.concat(all_hit_frames, ignore_index=True).drop_duplicates(subset=["vendor", "product", "vrm"]).reset_index(drop=True)
        if all_hit_frames else db.df.iloc[0:0]
    )

    header_parts: list[str] = []
    if not matched_df.empty:
        s = CompatibilityDB.summarize(matched_df, effective_ver)
        header_parts.append(
            f"**Local Matrix Summary (z/OS {effective_ver}):** Found **{s['total']}** release(s) — "
            f"✅ Compatible: **{s['yes']}** (🔧 Need PTFs: **{s['ptf']}**) · "
            f"⛔ Not compatible: **{s['no']}** · ⏳ In progress: **{s['in_progress']}**"
        )
    if external_discoveries:
        res_b = sum(1 for e in external_discoveries if e.category == "Result B")
        res_c = sum(1 for e in external_discoveries if e.category == "Result C")
        res_d = sum(1 for e in external_discoveries if e.category == "Result D")
        header_parts.append(
            f"**External Discovery Summary:** External w/ z/OS evidence: **{res_b}** · Exists / Compatibility unverified: **{res_c}** · Not found: **{res_d}**"
        )

    reply_md = "\n\n".join(header_parts + ["\n".join(md_sections)] + ["*Always confirm against the live official vendor portal before production cutover.*"])
    return {
        "reply": reply_md,
        "rows": matched_df,
        "local_outcomes": local_outcomes,
        "external_discoveries": external_discoveries,
        "mode": "product_lookup",
        "effective_version": effective_ver,
    }


def answer_query(
    query: str,
    db: CompatibilityDB,
    version: str = "3.2",
    top_k: int = 25,
    use_llm: bool = False,
    live_lookup: bool = True,
) -> tuple[str, pd.DataFrame]:
    """Backwards-compatible entrypoint returning `(reply_markdown, matched_rows)`."""
    res = answer_query_structured(
        query, db, version=version, top_k=top_k, use_llm=use_llm, live_lookup=live_lookup
    )
    return res["reply"], res["rows"]
