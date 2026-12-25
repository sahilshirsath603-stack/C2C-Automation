"""Job search and multi-stage filtering engine using the PostProvider architecture."""

from __future__ import annotations

import re
from collections import Counter
from dataclasses import dataclass, field
from datetime import datetime, timedelta, timezone
from typing import Any

from rich.console import Console

from candidate_manager import CandidateProfile
from client_config import NON_USA_INDICATORS
from data_providers import PostProvider, get_post_provider
from search_config import SearchConfig, is_c2c_post_eligible
from utils.logger import get_logger

logger = get_logger("c2c_automation.linkedin_scraper")

US_STATE_CODES: set[str] = {
    "AL", "AK", "AZ", "AR", "CA", "CO", "CT", "DE", "FL", "GA",
    "HI", "ID", "IL", "IN", "IA", "KS", "KY", "LA", "ME", "MD",
    "MA", "MI", "MN", "MS", "MO", "MT", "NE", "NV", "NH", "NJ",
    "NM", "NY", "NC", "ND", "OH", "OK", "OR", "PA", "RI", "SC",
    "SD", "TN", "TX", "UT", "VT", "VA", "WA", "WV", "WI", "WY", "DC",
}

US_COUNTRY_TERMS: tuple[str, ...] = (
    "united states",
    "usa",
    "u.s.a",
    "u.s.",
    "remote, usa",
    "remote usa",
    "remote - us",
    "remote (us)",
    "us only",
    "across the us",
)

BENCH_OR_HOTLIST_PATTERNS: tuple[re.Pattern[str], ...] = (
    re.compile(r"\bhotlist\b", re.IGNORECASE),
    re.compile(r"\bbench\s+sales\b", re.IGNORECASE),
    re.compile(r"\bon\s+my\s+bench\b", re.IGNORECASE),
    re.compile(r"\bmarketing\s+my\s+consultant\b", re.IGNORECASE),
    re.compile(r"\bavailable\s+consultants?\b", re.IGNORECASE),
    re.compile(r"\bcandidates?\s+available\b", re.IGNORECASE),
    re.compile(r"\bbench\s+consultant\b", re.IGNORECASE),
)

US_STATE_PATTERN = re.compile(r",\s*([A-Z]{2})\b")


@dataclass(frozen=True)
class RejectedPost:
    """Record of a post rejected during filtering with its exact reason."""

    post: dict[str, Any]
    reason: str
    category: str


@dataclass
class SearchStats:
    """Execution statistics from Stage 4 filtering."""

    total_loaded: int = 0
    within_time_range: int = 0
    relevant_roles: int = 0
    us_based: int = 0
    c2c_eligible: int = 0
    accepted_count: int = 0
    rejected_count: int = 0
    duplicate_count: int = 0
    rejection_breakdown: dict[str, int] = field(default_factory=dict)


@dataclass
class SearchRunResult:
    """Complete output of running the Stage 4 job search and filtering engine."""

    provider_name: str
    data_source: str
    available: bool
    message: str
    accepted_posts: list[dict[str, Any]] = field(default_factory=list)
    rejected_posts: list[RejectedPost] = field(default_factory=list)
    stats: SearchStats = field(default_factory=SearchStats)


def parse_posted_timestamp(post: dict[str, Any], now: datetime | None = None) -> datetime | None:
    """Parse a post's timestamp into a timezone-aware UTC datetime."""
    ref_now = now or datetime.now(timezone.utc)
    raw_ts = str(post.get("posted_at") or "").strip()
    if raw_ts:
        cleaned = raw_ts.replace(" UTC", "").strip()
        for fmt in ("%Y-%m-%d %H:%M:%S", "%Y-%m-%dT%H:%M:%SZ", "%Y-%m-%dT%H:%M:%S%z", "%Y-%m-%d"):
            try:
                dt = datetime.strptime(cleaned, fmt)
                if dt.tzinfo is None:
                    return dt.replace(tzinfo=timezone.utc)
                return dt.astimezone(timezone.utc)
            except ValueError:
                continue
        try:
            dt = datetime.fromisoformat(raw_ts.replace("Z", "+00:00"))
            return dt.replace(tzinfo=timezone.utc) if dt.tzinfo is None else dt.astimezone(timezone.utc)
        except ValueError:
            pass

    if "hours_ago" in post:
        try:
            hours = float(post["hours_ago"])
            return ref_now - timedelta(hours=hours)
        except (TypeError, ValueError):
            return None
    return None


def is_within_time_range(
    posted_dt: datetime | None,
    time_range: str,
    now: datetime | None = None,
) -> tuple[bool, str]:
    """Check whether posted_dt falls within the configured time range."""
    if posted_dt is None:
        return False, "Missing or unparseable timestamp"

    ref_now = now or datetime.now(timezone.utc)
    range_lower = (time_range or "Last 24 hours").strip().lower()
    if "24" in range_lower:
        cutoff = ref_now - timedelta(hours=24)
        label = "24 hours"
    elif "week" in range_lower:
        cutoff = ref_now - timedelta(days=7)
        label = "7 days"
    elif "month" in range_lower:
        cutoff = ref_now - timedelta(days=30)
        label = "30 days"
    else:
        cutoff = ref_now - timedelta(hours=24)
        label = "24 hours"

    if posted_dt < cutoff:
        return False, f"Expired (older than {label})"
    return True, f"Within {label}"


def is_us_location(location: str, description: str = "") -> tuple[bool, str]:
    """Validate whether a job post is located in the United States."""
    loc=(location or '').strip()
    if loc.lower() in {'','unknown','not available','remote','not provided','unspecified'}:
        labelled=re.search(r'(?im)^\s*(?:job location|location|work location|based in)\s*[:\-]\s*([^\n]+)',description)
        loc=labelled[1].strip() if labelled else ''
    loc=re.split(r'(?i)\s*(?:[|;]|\b(?:supporting|working with|collaborating with|reporting to)\b)',loc)[0].strip()
    cleaned=re.sub(r'(?i)\b(?:usa?|united states)\s+(?:client|company|customer|team|hours)\b','',loc)
    code=re.search(r',\s*([A-Z]{2})\b',cleaned)
    if re.search(r'(?i)\b(?:outside|excluding|except|not in)\s+(?:the )?(?:us|usa|united states)\b',loc):
        return False,'US excluded'
    if code and code[1] in US_STATE_CODES and not re.search(r'(?i)\b(?:canada|india|mexico|germany|uk)\b',loc):
        return True,'US state '+code[1]
    for term in (*NON_USA_INDICATORS,'germany','australia','mexico','singapore','pakistan','philippines','france','united kingdom','brazil'):
        if re.search(r'\b'+re.escape(term)+r'\b',cleaned,re.I):
            return False,'Non-US location'
    if re.search(r'(?i)(?<!\w)(?:united states(?: of america)?|u\.?s\.?a\.?|u\.s\.)(?!\w)',cleaned) or re.search(r'\bUS\b',cleaned):
        return True,'US location'
    return False,'US job location not confirmed'


def matches_candidate_role(post,target_roles):
    title=str(post.get('job_title') or '').strip()
    if title.lower() in ('','unknown','unspecified','not available'):
        match=re.search(r'(?im)^(?:title|role|position|job title)\s*:\s*([^\n]+)',str(post.get('job_description','')))
        title=match[1] if match else ''
    clean=lambda t: re.sub(r'[-_/]+',' ',t.lower()).strip()
    t=clean(title)
    targets=[clean(r) for r in target_roles if r.strip()]
    if not targets: return True,'No role restriction'
    qa=r'\b(?:qa|sdet|tester|testing|test automation|automation test|quality assurance|quality engineer|test engineer)\b'
    if re.search(qa,t) and not any(re.search(qa,r) for r in targets):
        return False,'QA role outside candidate targets'
    if any(re.search(r'(?<!\w)'+re.escape(r)+r'(?!\w)',t) for r in targets):
        return True,'Target title'
    if any(re.search(r'\bjava\b',r) for r in targets) and re.search(r'\b(?:java|spring boot)\b',t) and re.search(r'\b(?:developers?|engineers?)\b',t):
        if not re.search(r'\b(?:data engineer|devops|support engineer|recruiter|sales)\b',t):
            return True,'Java engineering role'
    return False,'Unrelated or unconfirmed job title'


def bench_signal(text):
    clean=re.sub(r'(?i)\b(?:no|without|do not send|please do not send|not accepting)\s+(?:any\s+)?(?:bench[ -]sales(?: recruiters?)?|hot[ -]?lists?|available consultants?)\b',' ',text)
    for pattern in BENCH_OR_HOTLIST_PATTERNS:
        if pattern.search(clean): return 'Bench sales / Hotlist'
    extra=r"(?i)\b(?:hot[ -]?lists?|bench[ -]sales|on (?:our|the) bench|available (?:talent pool|candidates?|resources?)|(?:candidates?|resources?|consultants?) (?:are |is )?(?:immediately )?available|(?:developer|engineer) available for (?:immediate )?(?:placement|projects?|assignments?)|(?:share|send)(?: me| us)? (?:your )?(?:c2c )?requirements|open to work|seeking new opportunities|recruitment partnerships?|recruitment partner to support)\b"
    return 'Bench sales / candidate advertisement' if re.search(extra,clean) else ''


def matches_positive_keywords(post: dict[str, Any], positive_keywords: list[str]) -> tuple[bool, str]:
    """Verify the post contains at least one relevant positive keyword."""
    if not positive_keywords:
        return True, "No positive keyword filter"

    combined = f"{post.get('job_title', '')} {post.get('job_description', '')} {post.get('employment_type', '')}".lower()
    matched = [kw for kw in positive_keywords if kw.strip() and kw.strip().lower() in combined]
    if matched:
        return True, f"Matched keywords: {', '.join(matched[:3])}"
    return False, "No positive keywords matched"


def check_negative_keywords(post: dict[str, Any], negative_keywords: list[str]) -> tuple[bool, str]:
    """Detect bench sales, hotlist ads, and exclusive non-C2C restrictions."""
    title = str(post.get("job_title") or "")
    desc = str(post.get("job_description") or "")
    emp = str(post.get("employment_type") or "")
    combined = f"{title}\n{emp}\n{desc}"

    signal=bench_signal(combined)
    if signal: return False,signal
    if re.search(r"(?i)\b(?:no\s+(?:c2c|corp.to.corp)|w-?2\s+only|c2c\s+(?:is\s+)?not\s+(?:accepted|permitted|allowed))\b",combined):
        return False,"Exclusive non-C2C restriction"

    # Check custom negative keywords while avoiding false positives on C2C+W2 multi-option posts
    lowered_combined = combined.lower()
    has_c2c_option = bool(re.search(r"\bc2c\b|\bcorp[\s-]?to[\s-]?corp\b", lowered_combined))
    for kw in negative_keywords:
        clean_kw = kw.strip().lower()
        if not clean_kw:
            continue
        if clean_kw in {"w2 only", "full-time only", "no c2c", "c2c not allowed"}:
            # Handled accurately by is_c2c_post_eligible
            continue
        if clean_kw in {"hotlist", "bench sales", "on my bench", "available consultants", "candidates available", "marketing my consultant"}:
            # Handled by regex patterns above
            continue
        # Only reject custom single keywords if they appear in title/employment_type or without C2C context
        if clean_kw in title.lower() or (clean_kw in lowered_combined and not has_c2c_option):
            return False, f"Matched negative keyword ('{kw}')"

    eligible, reason = is_c2c_post_eligible(f"{emp} {desc}")
    if not eligible:
        return False, reason

    return True, "Passed negative & C2C eligibility checks"


def title_key(post):
    return (str(post.get('job_title',''))+'|'+str(post.get('location',''))).strip().lower()

def _post_dedup_key(post: dict[str, Any]) -> str:
    """Build a normalized deduplication key for a job post."""
    url = str(post.get("post_url") or "").strip().lower().rstrip("/")
    if url:
        return f"url:{url}|{title_key(post)}"
    email = str(post.get("email") or "").strip().lower()
    title = str(post.get("job_title") or "").strip().lower()
    desc = str(post.get("job_description") or "").strip().lower()[:120]
    return f"content:{email}|{title}|{desc}"


def search_and_filter_posts(
    candidate: CandidateProfile,
    *,
    data_mode: str = "demo",
    provider: PostProvider | None = None,
    console: Console | None = None,
    now: datetime | None = None,
) -> SearchRunResult:
    """Fetch recruitment posts from the configured provider and apply Stage 4 filters."""
    ref_now = now or datetime.now(timezone.utc)
    sc: SearchConfig = candidate.get_search_config()
    active_provider = provider or get_post_provider(data_mode)

    if console:
        console.print(f"[blue][SEARCH][/blue] Selected candidate: [bold]{candidate.full_name}[/bold]")
        console.print(f"[blue][SEARCH][/blue] Target roles: {', '.join(candidate.target_roles)}")
        console.print(f"[blue][SEARCH][/blue] Employment type: {sc.employment_type}")
        console.print(f"[blue][SEARCH][/blue] Location: {sc.country}")
        console.print(f"[blue][SEARCH][/blue] Time range: {sc.time_range}")
        console.print(f"[blue][SEARCH][/blue] Data source: {active_provider.name} ({data_mode.upper()})")

    ok, avail_msg = active_provider.check_availability()
    if not ok:
        return SearchRunResult(
            provider_name=active_provider.name,
            data_source=data_mode,
            available=False,
            message=avail_msg,
        )

    fetched = active_provider.fetch_posts()
    if not fetched.available:
        return SearchRunResult(
            provider_name=active_provider.name,
            data_source=data_mode,
            available=False,
            message=fetched.message,
        )

    raw_posts = fetched.posts
    stats = SearchStats(total_loaded=len(raw_posts))
    accepted: list[dict[str, Any]] = []
    rejected: list[RejectedPost] = []
    rejection_counts: Counter[str] = Counter()
    seen_keys: set[str] = set()

    total = len(raw_posts)
    for idx, raw_post in enumerate(raw_posts, start=1):
        post = dict(raw_post)
        if console:
            console.print(f"[cyan][FILTER][/cyan] Processing post {idx}/{total}: {post.get('job_title', 'Unknown')}")

        if data_mode == "manual" and post.get("_manual_exclusion"):
            stamp=parse_posted_timestamp(post,now=ref_now)
            age=re.fullmatch(r'(\d{1,4})\s*(h|m|hours?|minutes?)',str(post.get('_age','')).strip(),re.I)
            if stamp is None and age:
                stamp=ref_now-timedelta(minutes=int(age[1])*(60 if age[2].lower().startswith('h') else 1))
            if is_within_time_range(stamp,sc.time_range,now=ref_now)[0]:
                stats.within_time_range+=1
            reason = post["_manual_exclusion"]
            rejection_counts[reason] += 1
            rejected.append(RejectedPost(post=post, reason=reason, category="manual_review"))
            continue
        # 1. Duplicate check
        dedup_key = _post_dedup_key(post)
        if dedup_key in seen_keys:
            reason = "Duplicate post"
            stats.duplicate_count += 1
            rejection_counts[reason] += 1
            rejected.append(RejectedPost(post=post, reason=reason, category="duplicate"))
            if console:
                console.print("[yellow][FILTER] Rejected[/yellow] — [dim]Duplicate post[/dim]")
            continue
        seen_keys.add(dedup_key)

        # 2. Time range filter (Last 24h)
        posted_dt = parse_posted_timestamp(post, now=ref_now)
        time_ok, time_reason = is_within_time_range(posted_dt, sc.time_range, now=ref_now)
        if not time_ok:
            rejection_counts[time_reason] += 1
            rejected.append(RejectedPost(post=post, reason=time_reason, category="expired"))
            if console:
                console.print(f"[yellow][FILTER] Rejected[/yellow] — {time_reason}")
            continue
        stats.within_time_range += 1
        if posted_dt is not None:
            post["posted_at"] = posted_dt.strftime("%Y-%m-%d %H:%M:%S UTC")

        # 3. Role & positive keyword matching
        role_ok, role_reason = matches_candidate_role(post, candidate.target_roles)
        if not role_ok:
            rejection_counts["Unrelated job role"] += 1
            rejected.append(RejectedPost(post=post, reason=role_reason, category="unrelated_role"))
            if console:
                console.print(f"[yellow][FILTER] Rejected[/yellow] — {role_reason}")
            continue

        pos_ok, pos_reason = matches_positive_keywords(post, sc.positive_keywords)
        if not pos_ok:
            rejection_counts[pos_reason] += 1
            rejected.append(RejectedPost(post=post, reason=pos_reason, category="keywords"))
            if console:
                console.print(f"[yellow][FILTER] Rejected[/yellow] — {pos_reason}")
            continue
        stats.relevant_roles += 1

        # 4. US location validation
        if sc.country.strip().lower() in {"united states", "us", "usa"}:
            loc_ok, loc_reason = is_us_location(
                str(post.get("location") or ""),
                str(post.get("job_description") or ""),
            )
            if not loc_ok:
                rejection_counts["Non-US location"] += 1
                rejected.append(RejectedPost(post=post, reason=loc_reason, category="non_us"))
                if console:
                    console.print(f"[yellow][FILTER] Rejected[/yellow] — {loc_reason}")
                continue
        stats.us_based += 1

        # 5. Negative keyword & C2C eligibility filter
        c2c_ok, c2c_reason = check_negative_keywords(post, sc.negative_keywords)
        if not c2c_ok:
            bucket = "Bench sales / Hotlist" if "bench" in c2c_reason.lower() or "hotlist" in c2c_reason.lower() else "W2-only / Full-time-only / No C2C"
            rejection_counts[bucket] += 1
            rejected.append(RejectedPost(post=post, reason=c2c_reason, category="c2c_ineligible"))
            if console:
                console.print(f"[yellow][FILTER] Rejected[/yellow] — {c2c_reason}")
            continue
        stats.c2c_eligible += 1

        accepted.append(post)
        if console:
            console.print(f"[green][FILTER] Accepted[/green] — {post.get('job_title')} ({post.get('location')})")

    # 6. Sort latest-first
    if sc.sort_preference.strip().lower() == "latest":
        accepted.sort(
            key=lambda p: parse_posted_timestamp(p, now=ref_now) or datetime.min.replace(tzinfo=timezone.utc),
            reverse=True,
        )

    # 7. Apply configurable max limit
    max_total = max(1, sc.max_posts_per_role)
    if len(accepted) > max_total:
        accepted = accepted[:max_total]

    stats.accepted_count = len(accepted)
    stats.rejected_count = len(rejected)
    stats.rejection_breakdown = dict(rejection_counts)

    logger.info(
        "Search run completed (%s): loaded=%d, accepted=%d, rejected=%d, duplicates=%d",
        active_provider.name,
        stats.total_loaded,
        stats.accepted_count,
        stats.rejected_count,
        stats.duplicate_count,
    )

    return SearchRunResult(
        provider_name=active_provider.name,
        data_source=data_mode,
        available=True,
        message=f"Processed {stats.total_loaded} posts: {stats.accepted_count} accepted, {stats.rejected_count} rejected.",
        accepted_posts=accepted,
        rejected_posts=rejected,
        stats=stats,
    )
