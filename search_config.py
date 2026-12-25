"""Search configuration engine and query preview generator for C2C outreach."""

from __future__ import annotations

import json
import re
import urllib.parse
from dataclasses import asdict, dataclass, field
from typing import Any

DEFAULT_POSITIVE_KEYWORDS: list[str] = [
    "Java Developer",
    "C2C",
    "Corp to Corp",
    "Contract",
    "Hiring",
    "Immediate Requirement",
]

DEFAULT_NEGATIVE_KEYWORDS: list[str] = [
    "Hotlist",
    "Bench Sales",
    "On my bench",
    "Available consultants",
    "W2 only",
    "Full-time only",
    "No C2C",
    "C2C not allowed",
    "Candidates available",
    "Marketing my consultant",
]

DEFAULT_COUNTRY = "United States"
DEFAULT_TIME_RANGE = "Last 24 hours"
DEFAULT_MAX_POSTS_PER_ROLE = 100
DEFAULT_SORT_PREFERENCE = "Latest"
DEFAULT_EMPLOYMENT_TYPE = "C2C"

VALID_TIME_RANGES: tuple[str, ...] = (
    "Last 24 hours",
    "Past week",
    "Past month",
)

VALID_SORT_PREFERENCES: tuple[str, ...] = (
    "Latest",
    "Top match",
)

# Exclusive phrases that disqualify a post for C2C (as opposed to "C2C / W2" or "C2C or Full-time")
EXCLUSIVE_NON_C2C_PATTERNS: tuple[re.Pattern[str], ...] = (
    re.compile(r"\bw2\s+only\b", re.IGNORECASE),
    re.compile(r"\bonly\s+w2\b", re.IGNORECASE),
    re.compile(r"\bfull[\s-]?time\s+only\b", re.IGNORECASE),
    re.compile(r"\bno\s+c2c\b", re.IGNORECASE),
    re.compile(r"\bc2c\s+not\s+allowed\b", re.IGNORECASE),
    re.compile(r"\bno\s+corp[\s-]?to[\s-]?corp\b", re.IGNORECASE),
)

C2C_INDICATORS: tuple[re.Pattern[str], ...] = (
    re.compile(r"\bc2c\b", re.IGNORECASE),
    re.compile(r"\bcorp[\s-]?to[\s-]?corp\b", re.IGNORECASE),
    re.compile(r"\bcontract\b", re.IGNORECASE),
)


@dataclass
class SearchConfig:
    """Editable search configuration for a candidate."""

    positive_keywords: list[str] = field(default_factory=lambda: list(DEFAULT_POSITIVE_KEYWORDS))
    negative_keywords: list[str] = field(default_factory=lambda: list(DEFAULT_NEGATIVE_KEYWORDS))
    country: str = DEFAULT_COUNTRY
    time_range: str = DEFAULT_TIME_RANGE
    max_posts_per_role: int = DEFAULT_MAX_POSTS_PER_ROLE
    sort_preference: str = DEFAULT_SORT_PREFERENCE
    employment_type: str = DEFAULT_EMPLOYMENT_TYPE

    def to_dict(self) -> dict[str, Any]:
        """Serialize configuration to a plain dictionary."""
        return asdict(self)

    @classmethod
    def from_dict(cls, data: dict[str, Any] | None) -> "SearchConfig":
        """Deserialize configuration from a dictionary, applying safe defaults."""
        if not isinstance(data, dict):
            return cls()

        pos = _clean_keyword_list(data.get("positive_keywords"), DEFAULT_POSITIVE_KEYWORDS)
        neg = _clean_keyword_list(data.get("negative_keywords"), DEFAULT_NEGATIVE_KEYWORDS)

        country = str(data.get("country") or DEFAULT_COUNTRY).strip() or DEFAULT_COUNTRY
        time_range = str(data.get("time_range") or DEFAULT_TIME_RANGE).strip() or DEFAULT_TIME_RANGE
        sort_pref = str(data.get("sort_preference") or DEFAULT_SORT_PREFERENCE).strip() or DEFAULT_SORT_PREFERENCE
        emp_type = str(data.get("employment_type") or DEFAULT_EMPLOYMENT_TYPE).strip() or DEFAULT_EMPLOYMENT_TYPE

        raw_limit = data.get("max_posts_per_role", DEFAULT_MAX_POSTS_PER_ROLE)
        try:
            max_posts = int(raw_limit)
            if max_posts < 1:
                max_posts = DEFAULT_MAX_POSTS_PER_ROLE
        except (TypeError, ValueError):
            max_posts = DEFAULT_MAX_POSTS_PER_ROLE

        return cls(
            positive_keywords=pos,
            negative_keywords=neg,
            country=country,
            time_range=time_range,
            max_posts_per_role=max_posts,
            sort_preference=sort_pref,
            employment_type=emp_type,
        )


def _clean_keyword_list(raw: Any, fallback: list[str]) -> list[str]:
    """Normalize a list of keywords while preserving order and removing duplicates."""
    if not isinstance(raw, list):
        return list(fallback)
    seen: set[str] = set()
    cleaned: list[str] = []
    for item in raw:
        text = str(item).strip()
        if text and text.lower() not in seen:
            seen.add(text.lower())
            cleaned.append(text)
    return cleaned if cleaned else list(fallback)


def _format_negative_token(keyword: str) -> str:
    """Format a negative keyword for LinkedIn boolean search preview."""
    token = keyword.strip()
    if not token:
        return ""
    lowered = token.lower()
    if lowered == "w2 only":
        return "-W2"
    if lowered == "full-time only":
        return "-fulltime"
    if " " in token:
        return f'-"{token}"'
    return f"-{token.lower()}"


def build_search_query(role: str, config: SearchConfig) -> str:
    """Build a search query preview string for a single target role."""
    clean_role = role.strip()
    if not clean_role:
        raise ValueError("Target role cannot be empty.")

    emp_type = config.employment_type.strip() or DEFAULT_EMPLOYMENT_TYPE
    parts: list[str] = [f'"{clean_role}"', emp_type]

    # Include key negative exclusions cleanly
    seen_neg: set[str] = set()
    for neg in config.negative_keywords:
        formatted = _format_negative_token(neg)
        if formatted and formatted.lower() not in seen_neg:
            seen_neg.add(formatted.lower())
            parts.append(formatted)

    return " ".join(parts)


def preview_search_queries(roles: list[str], config: SearchConfig) -> list[dict[str, str]]:
    """Generate query previews and metadata for all target roles of a candidate."""
    previews: list[dict[str, str]] = []
    for role in roles:
        clean_role = role.strip()
        if not clean_role:
            continue
        previews.append(
            {
                "role": clean_role,
                "query": build_search_query(clean_role, config),
                "country": config.country,
                "time_range": config.time_range,
                "max_posts": str(config.max_posts_per_role),
                "sort": config.sort_preference,
            }
        )
    return previews


SEARCH_MODES: dict[str, str] = {
    "1": "broad",
    "2": "recommended",
    "3": "strict",
}


def _broad_role_term(role: str) -> str:
    """Extract a concise core skill/role term for Broad Search."""
    clean = role.strip()
    lowered = clean.lower()
    if "java" in lowered:
        return "Java"
    for suffix in (" developer", " engineer", " architect", " consultant"):
        if lowered.endswith(suffix):
            return clean[: -len(suffix)].strip() or clean
    return clean


def build_search_query_by_mode(
    role: str,
    config: SearchConfig | None = None,
    mode: str = "recommended",
) -> str:
    """Generate a LinkedIn search query for the given role and search mode.

    Modes:
      - broad:       Java C2C
      - recommended: "Java Developer" AND "C2C"
      - strict:      "Java Developer" AND "C2C" AND "Hiring" NOT "Hotlist" NOT "Bench Sales"
    """
    clean_role = role.strip()
    if not clean_role:
        raise ValueError("Target role cannot be empty.")

    cfg = config or SearchConfig()
    emp = cfg.employment_type.strip() or DEFAULT_EMPLOYMENT_TYPE
    norm_mode = (mode or "recommended").strip().lower()

    if norm_mode == "broad":
        return f"{_broad_role_term(clean_role)} {emp}"

    if norm_mode == "recommended":
        return f'"{clean_role}" AND "{emp}"'

    if norm_mode == "strict":
        parts: list[str] = [f'"{clean_role}"', "AND", f'"{emp}"', "AND", '"Hiring"']
        exclusions = ["Hotlist", "Bench Sales"]
        for kw in cfg.negative_keywords:
            clean_kw = kw.strip()
            if clean_kw and clean_kw.lower() not in {"hotlist", "bench sales"} and len(exclusions) < 4:
                exclusions.append(clean_kw)
        for excl in exclusions:
            parts.extend(["NOT", f'"{excl}"'])
        return " ".join(parts)

    raise ValueError(f"Unsupported search mode: '{mode}'")


def build_optimized_linkedin_query(
    role: str,
    config: SearchConfig | None = None,
    mode: str = "strict",
) -> str:
    """Build a LinkedIn boolean search query for a target role."""
    return build_search_query_by_mode(role, config=config, mode=mode)


def build_linkedin_search_url_from_reference(reference_url: str, query: str) -> str:
    """Validate a manual LinkedIn content search URL and replace only its keywords."""
    clean_ref = (reference_url or "").strip()
    clean_query = (query or "").strip()
    if not clean_query:
        raise ValueError("Search query cannot be empty.")

    parsed = urllib.parse.urlparse(clean_ref)
    if (
        parsed.scheme not in {"http", "https"}
        or (parsed.hostname or "").lower() not in {"www.linkedin.com", "linkedin.com"}
        or not parsed.path.startswith("/search/results/content")
    ):
        raise ValueError(
            "Reference URL must belong to https://www.linkedin.com/search/results/content/."
        )

    # parse_qs decodes values once so re-encoding does not double-encode parameters
    query_pairs = urllib.parse.parse_qsl(parsed.query, keep_blank_values=True)
    updated_pairs: list[tuple[str, str]] = []
    replaced = False
    for k, v in query_pairs:
        if k == "keywords":
            if not replaced:
                updated_pairs.append(("keywords", clean_query))
                replaced = True
        else:
            updated_pairs.append((k, v))
    if not replaced:
        updated_pairs.insert(0, ("keywords", clean_query))

    encoded = urllib.parse.urlencode(
        updated_pairs,
        quote_via=lambda s, safe, encoding, errors: urllib.parse.quote(
            s, safe="", encoding=encoding, errors=errors
        ),
    )
    return validate_search_url(f"https://www.linkedin.com/search/results/content/?{encoded}")


def build_linkedin_search_url(
    query: str,
    *,
    time_range: str = DEFAULT_TIME_RANGE,
    sort_by: str = DEFAULT_SORT_PREFERENCE,
    reference_url: str | None = None,
) -> tuple[str, list[str]]:
    """Build a URL-encoded LinkedIn content search URL and manual verification notes."""
    clean_query = (query or "").strip()
    if not clean_query:
        raise ValueError("Search query cannot be empty.")

    if reference_url and reference_url.strip():
        url = build_linkedin_search_url_from_reference(reference_url, clean_query)
    else:
        params: dict[str, str] = {
            "keywords": clean_query,
            "origin": "GLOBAL_SEARCH_HEADER",
        }

        range_lower = (time_range or "").strip().lower()
        if "24" in range_lower:
            params["datePosted"] = json.dumps(["past-24h"], separators=(",", ":"))
        elif "week" in range_lower:
            params["datePosted"] = json.dumps(["past-week"], separators=(",", ":"))
        elif "month" in range_lower:
            params["datePosted"] = json.dumps(["past-month"], separators=(",", ":"))

        if "latest" in (sort_by or "").strip().lower():
            params["sortBy"] = json.dumps(["date_posted"], separators=(",", ":"))

        encoded = urllib.parse.urlencode(
            params,
            quote_via=lambda s, safe, encoding, errors: urllib.parse.quote(
                s, safe="", encoding=encoding, errors=errors
            ),
        )
        url = validate_search_url(f"https://www.linkedin.com/search/results/content/?{encoded}")

    manual_checks = [
        "Visually confirm search results in the opened LinkedIn tab.",
        "Verify 'Posts' content filter is active.",
        "Verify 'Sort by: Latest' is selected.",
        f"Verify 'Date posted: {time_range}' is applied.",
    ]
    return url, manual_checks


def validate_search_url(url: str) -> str:
    """Verify that a search URL is valid, complete, and contains no raw spaces or quotes."""
    cleaned = (url or "").strip()
    if not cleaned:
        raise ValueError("Search URL cannot be empty.")
    if any(ch.isspace() for ch in cleaned) or '"' in cleaned:
        raise ValueError("Search URL contains unencoded whitespace or quotes.")
    parsed = urllib.parse.urlparse(cleaned)
    if parsed.scheme not in {"http", "https"} or not parsed.netloc:
        raise ValueError(f"Invalid search URL: {cleaned}")
    return cleaned


def is_c2c_post_eligible(post_text: str) -> tuple[bool, str]:
    """Evaluate whether a post is eligible for C2C outreach.

    Distinguishes exclusive restrictions (e.g. 'W2 only', 'Full-time only', 'No C2C')
    from multi-option posts (e.g. 'C2C / W2' or 'C2C or Full-time').
    """
    text = (post_text or "").strip()
    if not text:
        return False, "Empty post text."

    for pattern in EXCLUSIVE_NON_C2C_PATTERNS:
        match = pattern.search(text)
        if match:
            return False, f"Excluded due to exclusive restriction: '{match.group(0)}'."

    has_c2c = any(pattern.search(text) for pattern in C2C_INDICATORS)
    if has_c2c:
        return True, "Post supports C2C/contract engagement."

    return False, "No C2C or contract indicator found."
