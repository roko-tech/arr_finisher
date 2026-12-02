#!/usr/bin/env python3
# -*- coding: utf-8 -*-

import os
import sys
import subprocess
import re
import shutil
import time
import json
import gzip
import logging
import unicodedata
import ctypes
import html
from datetime import datetime, timedelta
from logging.handlers import RotatingFileHandler
from urllib.parse import quote
from email.utils import formatdate
from contextlib import contextmanager

import requests

__version__ = "1.0.0"

# Try optional pywin32 for .lnk creation; degrade gracefully if missing
try:
    import win32com.client  # type: ignore
    import pythoncom        # type: ignore
    HAS_WIN32COM = True
except Exception:
    HAS_WIN32COM = False

# Raised when a rating provider has a transient outage (5xx, timeout, network
# error). The caller should keep the folder's existing rating rather than
# falling back to a different provider — otherwise an anime that's normally
# rated by MAL gets re-rated as IMDb while MAL is unreachable, then incorrectly
# renamed. Returning None silently from get_mal_rating / get_mdl_rating used
# to cause exactly that bug (13 anime folders rebadged during a real outage).
class ProviderUnavailable(Exception):
    pass

# Raised when the Sonarr/Radarr library list itself cannot be fetched (service
# down or bad API key) — as opposed to a folder simply not being in the
# library. Lets the sweep distinguish "service unreachable" (abort, non-zero
# exit) from "this folder is unknown" instead of silently miscounting an outage
# as a library full of unknown folders.
class ServiceUnavailable(Exception):
    pass

# ==========================
# .env loader (no external dependency)
# ==========================
def _load_env_file(path):
    """Load KEY=VALUE lines from a file into os.environ (without overriding existing vars)."""
    try:
        with open(path, 'r', encoding='utf-8') as f:
            for line in f:
                line = line.strip()
                if not line or line.startswith('#') or '=' not in line:
                    continue
                key, _, val = line.partition('=')
                key = key.strip()
                val = val.strip()
                # Strip ONLY a matching pair of outer quotes — naive .strip('"')
                # would mangle values like KEY="a'b" (becomes a'b after strip).
                if len(val) >= 2 and val[0] == val[-1] and val[0] in ("'", '"'):
                    val = val[1:-1]
                # Real env vars win over .env file
                if key and key not in os.environ:
                    os.environ[key] = val
    except FileNotFoundError:
        pass
    except Exception as e:
        # Can't log yet — logging isn't configured. Print to stderr.
        sys.stderr.write(f"[arr_finisher] Failed to load {path}: {e}\n")

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
_load_env_file(os.path.join(SCRIPT_DIR, ".env"))

def _require_env(name):
    """Return env var or empty string if unset."""
    return os.environ.get(name, "")

# ==========================
# Feature Toggles
# ==========================
ENABLE_RENAME_FOLDER        = True
ENABLE_UPDATE_SERVICE_PATH  = True
ENABLE_CREATE_FOLDER_ICON   = True
ENABLE_CREATE_SHORTCUTS     = True
ENABLE_SET_TOOLTIP          = True
ENABLE_GROUPED_LINKS_FOLDER = True
ENABLE_HIDE_METADATA        = False  # Also hide .nfo + extra artwork in the folder
                                     # (off by default; restores the old Creator.exe -h view)
ENABLE_MDL_RATING           = True   # For Korean titles: use MDL rating (falls back to IMDb)
ENABLE_MAL_RATING           = True   # For anime: use MAL rating (falls back to IMDb)
FORCE_REGENERATE_SHORTCUTS  = False  # When True, delete + recreate all shortcuts on every run
FORCE_REBUILD               = False  # When True, rewrite icon/shortcuts/tooltip even if already up-to-date
DRY_RUN                     = False  # When True, log intended actions but don't touch disk/APIs
RATING_ONLY                 = False  # Sweep mode: refresh rating only, skip icon/shortcuts/tooltip
ENABLE_RATING_DATE_SORT     = True   # Encode each folder's [SOURCE X.Y] rating into its NTFS
                                     # "Date created" so Explorer's Date-created column sorts the
                                     # library by rating (sort descending = highest first). The
                                     # date is a sort key only, not a real timestamp. Backfill an
                                     # existing library with `--stamp-dates`.

# Sweep cache TTL (days). Overridable via ARR_FINISHER_RATING_CACHE_TTL_DAYS.
try:
    RATING_CACHE_TTL_DAYS = int(os.environ.get("ARR_FINISHER_RATING_CACHE_TTL_DAYS", "7"))
except (TypeError, ValueError):
    RATING_CACHE_TTL_DAYS = 7

# --- Shortcuts ---
ENABLE_SHORTCUT_IMDB          = True
ENABLE_SHORTCUT_PARENTAL      = True
ENABLE_SHORTCUT_LETTERBOXD    = True
ENABLE_SHORTCUT_TRAKT         = True
ENABLE_SHORTCUT_SIMKL         = True
ENABLE_SHORTCUT_TWITTER       = True
ENABLE_SHORTCUT_SUBTITLES     = True   # Combined Subtitle.vbs (SubDL + Subsource + OpenSubtitles)
ENABLE_SHORTCUT_MYDRAMALIST   = True   # Auto-detected: only added for Korean titles
ENABLE_SHORTCUT_MYANIMELIST   = True   # Auto-detected: only added for anime

# ==========================
# Paths & Keys
# ==========================
ICONS_DIR = os.path.join(SCRIPT_DIR, "icons")

RADARR_API_URL = _require_env("RADARR_API_URL") or "http://localhost:7878"
RADARR_API_KEY = _require_env("RADARR_API_KEY")

SONARR_API_URL = _require_env("SONARR_API_URL") or "http://localhost:8989"
SONARR_API_KEY = _require_env("SONARR_API_KEY")

# OMDb is the third-tier rating source (behind GraphQL and the ratings file).
# Still required for the Explorer hover tooltip (plot summary).
OMDB_API_KEY = _require_env("OMDB_API_KEY")

# MyDramaList ratings are scraped from MDL's own search page first (see
# _mdl_search_direct). Kuryana = unofficial MyDramaList API, the fallback;
# two mirrors for failover.
KURYANA_BASE_URLS = [
    _require_env("KURYANA_BASE_URL") or "https://kuryana.tbdh.app",
    "https://kuryana.vercel.app",
]

# MAL's official API — the LIVE anime score and authoritative id->details
# lookup. Public catalog reads need only a client-ID header (no OAuth user
# token); create one at MAL > Preferences > API. Strongly recommended: without
# it, anime resolve ONLY via the Fribb ID map (no MAL title-search fallback) and
# score via keyless AniList — so an anime missing from the map falls to IMDb.
MAL_CLIENT_ID    = _require_env("MAL_CLIENT_ID")
MAL_API_BASE_URL = _require_env("MAL_API_BASE_URL") or "https://api.myanimelist.net/v2"

# Public application client IDs. They let shortcut generation resolve external
# TVDB/TMDB IDs to exact Trakt/Simkl title pages. No client secret or user token
# is needed; when either ID is unset or a lookup fails, shortcuts use search.
TRAKT_CLIENT_ID = _require_env("TRAKT_CLIENT_ID")
SIMKL_CLIENT_ID = _require_env("SIMKL_CLIENT_ID")

# Fribb/anime-lists: a community ID cross-map (TheTVDB / TMDB / IMDb -> MAL).
# Downloaded once and cached locally (ANIME_MAP_TTL_DAYS), so anime resolve to a
# MAL id by ID — deterministically and offline — instead of by fuzzy title
# search. Replaces the old Jikan search entirely (Jikan lagged and kept 504ing).
FRIBB_ANIME_LIST_URL = _require_env("FRIBB_ANIME_LIST_URL") or \
    "https://raw.githubusercontent.com/Fribb/anime-lists/master/anime-list-full.json"
ANIME_MAP_CACHE_PATH = os.path.join(SCRIPT_DIR, ".anime_map_cache.json")
try:
    ANIME_MAP_TTL_DAYS = int(os.environ.get("ARR_FINISHER_ANIME_MAP_TTL_DAYS", "7"))
except (TypeError, ValueError):
    ANIME_MAP_TTL_DAYS = 7

# IMDb's official ratings file (title.ratings.tsv.gz, ~9 MB): every title's
# rating and vote count, regenerated by IMDb once a day and offered for personal,
# non-commercial use. The second-tier IMDb rating source (behind GraphQL, which
# returns live ratings but depends on an undocumented header). Kept in
# IMDB_RATINGS_PATH; once older than IMDB_RATINGS_TTL_HOURS it is re-checked with
# a conditional GET (HTTP 304 when unchanged). 12h, not 24h: the nightly sweep
# runs ~24h apart, so a 24h TTL would skip every other night's check.
IMDB_RATINGS_URL = _require_env("IMDB_RATINGS_URL") or \
    "https://datasets.imdbws.com/title.ratings.tsv.gz"
IMDB_RATINGS_PATH = os.path.join(SCRIPT_DIR, ".imdb_ratings.tsv.gz")
IMDB_RATINGS_TTL_HOURS = 12

# AniList GraphQL — keyless live score, queryable DIRECTLY by MAL id. The score
# fallback when MAL's API has no score for a title or is unreachable.
ANILIST_API_URL = _require_env("ANILIST_API_URL") or "https://graphql.anilist.co"

# Primary search language (ISO 639-1) — used by Twitter hashtag search and
# OpenSubtitles listings. Falls back to "ar" if unset for backward compat.
SEARCH_LANGUAGE = (_require_env("SEARCH_LANGUAGE") or "ar").strip().lower()

# Max length of the URL-encoded Twitter search query. Twitter shortcuts use
# rundll32 instead of explorer.exe so long URLs are preserved; WScript.Shell
# still truncates .lnk arguments at ~1023 chars. create_shortcuts drops trailing
# alt-title terms before the full launcher arguments can reach that boundary.
_TWITTER_QUERY_MAX = 950

# --- SubDL Configuration ---
SUBDL_API_KEY = _require_env("SUBDL_API_KEY")

# --- OpenSubtitles Configuration ---
# API Key: https://www.opensubtitles.com/en/consumers
OPENSUBTITLES_API_KEY = _require_env("OPENSUBTITLES_API_KEY")

# ==========================
# Logging
# ==========================
LOGGER_NAME = "arr_finisher"

def _setup_logging():
    # Named logger (not root) so requests/urllib3 chatter doesn't get captured.
    # RotatingFileHandler is not safe across concurrent processes — concurrent
    # webhook invocations may lose a handful of records during rotation. Fine
    # for this use case (we mostly look at the latest run).
    logger = logging.getLogger(LOGGER_NAME)
    logger.propagate = False
    # Allow `ARR_FINISHER_LOG_LEVEL=DEBUG` for permanent verbose, else INFO default.
    level_name = os.environ.get("ARR_FINISHER_LOG_LEVEL", "INFO").upper()
    logger.setLevel(getattr(logging, level_name, logging.INFO))
    fmt = logging.Formatter('[%(asctime)s] %(levelname)s %(message)s', '%Y-%m-%d %H:%M:%S')

    try:
        log_dir = os.environ.get("ARR_FINISHER_LOG_DIR") or SCRIPT_DIR
        os.makedirs(log_dir, exist_ok=True)
        fh = RotatingFileHandler(os.path.join(log_dir, "arr_finisher.log"),
                                 maxBytes=1_000_000, backupCount=3, encoding='utf-8')
        fh.setFormatter(fmt)
        logger.addHandler(fh)
    except Exception:
        try:
            temp_dir = os.environ.get("TEMP") or os.environ.get("TMP") or "/tmp"
            fh = RotatingFileHandler(os.path.join(temp_dir, "arr_finisher.log"),
                                     maxBytes=1_000_000, backupCount=3, encoding='utf-8')
            fh.setFormatter(fmt)
            logger.addHandler(fh)
        except Exception:
            pass

    try:                                   # CJK/Korean/anime titles -> never choke the console
        sys.stdout.reconfigure(encoding="utf-8", errors="backslashreplace")
    except (AttributeError, ValueError, OSError):
        pass
    sh = logging.StreamHandler(sys.stdout)
    sh.setFormatter(fmt)
    logger.addHandler(sh)

def _excepthook(exc_type, exc, tb):
    try:
        logging.getLogger(LOGGER_NAME).exception("Uncaught exception", exc_info=(exc_type, exc, tb))
    finally:
        import traceback
        traceback.print_exception(exc_type, exc, tb, file=sys.stderr)
sys.excepthook = _excepthook

_setup_logging()
log = logging.getLogger(LOGGER_NAME).info
log_err = logging.getLogger(LOGGER_NAME).error
log_warn = logging.getLogger(LOGGER_NAME).warning
log_debug = logging.getLogger(LOGGER_NAME).debug

# ==========================
# Per-series/movie lock (cross-process, with stale-lock reclaim)
# ==========================
_FS_LOCK_STALE_SECS = 600  # 10 minutes — a real run never approaches this

@contextmanager
def _fs_lock(key: str, retries: int = 6, wait_s: float = 0.5):
    """Best-effort cross-process lock. Retries on contention; reclaims locks
    older than _FS_LOCK_STALE_SECS (presumed crashed). If still unavailable
    after retries, yields acquired=False so the caller can decide whether to
    skip or proceed — the only current caller (_process) skips, to avoid
    racing with the holder of the lock."""
    base = os.environ.get("TEMP") or os.environ.get("TMP") or "/tmp"
    safe = re.sub(r"[^A-Za-z0-9_.-]+", "_", key or "lock")
    path = os.path.join(base, f"arr_finisher_lock_{safe}")
    acquired = False
    for _ in range(retries):
        try:
            os.makedirs(path, exist_ok=False)
            acquired = True
            break
        except FileExistsError:
            try:
                age = time.time() - os.path.getmtime(path)
            except OSError:
                age = 0
            if age > _FS_LOCK_STALE_SECS:
                log_warn(f"Reclaiming stale lock (age {age:.0f}s): {path}")
                shutil.rmtree(path, ignore_errors=True)
                continue
            time.sleep(wait_s)
        except Exception:
            break
    if not acquired:
        log_warn(f"Could not acquire lock {key!r} after {retries} attempts")
    try:
        yield acquired
    finally:
        if acquired:
            try:
                shutil.rmtree(path, ignore_errors=True)
            except Exception:
                pass

# ==========================
# Windows file attributes (ctypes; replaces subprocess attrib)
# ==========================
_FILE_ATTRIBUTE_READONLY = 0x01
_FILE_ATTRIBUTE_HIDDEN   = 0x02
_FILE_ATTRIBUTE_SYSTEM   = 0x04
_INVALID_FILE_ATTRIBUTES = 0xFFFFFFFF

def _set_file_attrs(path, add=0, remove=0):
    """Best-effort: add/remove Windows file-attribute flags. Returns True on success."""
    if os.name != "nt":
        return False
    try:
        kernel32 = ctypes.windll.kernel32
        kernel32.GetFileAttributesW.argtypes = [ctypes.c_wchar_p]
        kernel32.GetFileAttributesW.restype = ctypes.c_uint32
        kernel32.SetFileAttributesW.argtypes = [ctypes.c_wchar_p, ctypes.c_uint32]
        kernel32.SetFileAttributesW.restype = ctypes.c_int
        current = kernel32.GetFileAttributesW(str(path))
        if current == _INVALID_FILE_ATTRIBUTES:
            return False
        new = (current | add) & (~remove & 0xFFFFFFFF)
        if new == current:
            return True
        return bool(kernel32.SetFileAttributesW(str(path), new))
    except Exception:
        return False

# ==========================
# Rating-as-Date-created (Explorer sort-by-rating)
# ==========================
# Explorer can't sort folders by an embedded rating, but it CAN sort by "Date
# created" — a writable NTFS timestamp. So we encode the rating into that
# timestamp: higher rating -> later date. Sorting the Date-created column
# descending then ranks the whole library by rating, in stock Explorer, with no
# rename and no add-on. The date is a sort key, not a real timestamp.
_RATING_DATE_BASE = datetime(1980, 1, 1)   # FAT/NTFS-safe floor; rating 0.0 maps here
# 100ns ticks between the FILETIME epoch (1601-01-01) and the Unix epoch (1970-01-01).
_FILETIME_UNIX_EPOCH = 116444736000000000

def _rating_to_datetime(rating):
    """Map a 0-10 rating to a date, monotonically increasing with the rating.
    ~100 days per 0.1 point, so every distinct one-decimal rating lands on its
    own day; the range stays a plausible ~1980-2007."""
    return _RATING_DATE_BASE + timedelta(days=float(rating) * 1000.0)

def _set_creation_time(path, dt):
    """Best-effort: set a folder's NTFS creation time to dt (treated as UTC —
    only the sort order matters, so the tz skew is irrelevant). Returns True on
    success. No-op (False) off Windows."""
    if os.name != "nt":
        return False
    FILE_WRITE_ATTRIBUTES      = 0x0100
    FILE_SHARE_RWD             = 0x07          # READ | WRITE | DELETE
    OPEN_EXISTING              = 3
    FILE_FLAG_BACKUP_SEMANTICS = 0x02000000    # required to open a *directory* handle
    INVALID_HANDLE             = ctypes.c_void_p(-1).value
    try:
        from ctypes import wintypes
        ticks = int((dt - datetime(1970, 1, 1)).total_seconds() * 10_000_000) + _FILETIME_UNIX_EPOCH
        ft = wintypes.FILETIME(ticks & 0xFFFFFFFF, ticks >> 32)
        k32 = ctypes.windll.kernel32
        # restype/argtypes are mandatory here: a HANDLE is 64-bit and ctypes
        # defaults to a 32-bit int return, which would truncate it on Win64.
        k32.CreateFileW.argtypes = [wintypes.LPCWSTR, wintypes.DWORD, wintypes.DWORD,
                                    ctypes.c_void_p, wintypes.DWORD, wintypes.DWORD, wintypes.HANDLE]
        k32.CreateFileW.restype = wintypes.HANDLE
        k32.SetFileTime.argtypes = [wintypes.HANDLE, ctypes.POINTER(wintypes.FILETIME),
                                    ctypes.c_void_p, ctypes.c_void_p]
        k32.SetFileTime.restype = wintypes.BOOL
        k32.CloseHandle.argtypes = [wintypes.HANDLE]
        k32.CloseHandle.restype = wintypes.BOOL
        handle = k32.CreateFileW(str(path), FILE_WRITE_ATTRIBUTES, FILE_SHARE_RWD,
                                 None, OPEN_EXISTING, FILE_FLAG_BACKUP_SEMANTICS, None)
        if not handle or handle == INVALID_HANDLE:
            return False
        try:
            return bool(k32.SetFileTime(handle, ctypes.byref(ft), None, None))
        finally:
            k32.CloseHandle(handle)
    except Exception:
        return False

# ==========================
# URL safety (for content interpolated into VBS / shortcut targets)
# ==========================
def _is_safe_url(url):
    """Reject anything that would break VBS double-quoted strings or shell args.
    URLs from APIs should be plain ASCII https — anything else is suspicious."""
    if not url or not isinstance(url, str):
        return False
    if not url.startswith(("http://", "https://")):
        return False
    if any(c in url for c in ('"', '\r', '\n', '\0')):
        return False
    if len(url) > 2048:
        return False
    return True

def _is_opensubtitles_url(url):
    """True only for https URLs on the opensubtitles.com domain. The
    OpenSubtitles API's attributes.url is fully upstream-controlled and is the
    one third-party string that reaches the generated Subtitle.vbs, so constrain
    it to the expected host (allowlist) before trusting it — a compromised or
    malicious endpoint otherwise gets to plant any https URL the user later
    opens by clicking the shortcut."""
    try:
        from urllib.parse import urlparse
        p = urlparse(url or "")
        host = (p.hostname or "").lower()
        return p.scheme == "https" and (host == "opensubtitles.com"
                                        or host.endswith(".opensubtitles.com"))
    except Exception:
        return False

# ==========================
# Log redaction
# ==========================
_SECRET_PARAM_RE = re.compile(r'(?i)\b(api[_-]?key)=([^&\s"\']+)')

def _redact(s):
    """Return s with secrets replaced by '<redacted>'.

    First strips api_key/apikey query-param values by name (robust to encoded
    or otherwise-transformed keys we don't hold a verbatim copy of), then
    replaces the exact configured key values as a backstop (covers header
    values like X-Api-Key that don't use the param form)."""
    try:
        text = str(s)
    except Exception:
        return s
    text = _SECRET_PARAM_RE.sub(r'\1=<redacted>', text)
    for secret in (OMDB_API_KEY, SUBDL_API_KEY, OPENSUBTITLES_API_KEY,
                   SONARR_API_KEY, RADARR_API_KEY, TRAKT_CLIENT_ID,
                   SIMKL_CLIENT_ID):
        if secret and len(secret) > 3:
            text = text.replace(secret, "<redacted>")
    return text

# ==========================
# Shared HTTP session
# ==========================
_session = None
def http():
    global _session
    if _session is not None:
        return _session
    from requests.adapters import HTTPAdapter
    try:
        from urllib3.util import Retry
    except Exception:
        from urllib3.util.retry import Retry

    retry = Retry(
        total=3,
        backoff_factor=0.6,
        status_forcelist=[429, 500, 502, 503, 504],
        allowed_methods=frozenset(["GET","POST","PUT","PATCH","DELETE","HEAD","OPTIONS"]),
        raise_on_status=False,
    )
    s = requests.Session()
    s.headers.update({"User-Agent": "arr-finisher/1.0 (Compatible; Python)"})
    s.mount("http://", HTTPAdapter(max_retries=retry))
    s.mount("https://", HTTPAdapter(max_retries=retry))
    _session = s
    return _session

# ==========================
# Slugify Utility
# ==========================
def slugify(value):
    if not value: return "unknown"
    try:
        value = str(value)
        value = unicodedata.normalize('NFKD', value).encode('ascii', 'ignore').decode('ascii')
        value = re.sub(r'[^\w\s-]', '', value).strip().lower()
        value = re.sub(r'[-\s]+', '-', value)
        # NFKD+ASCII can empty an all-non-Latin title (Korean/Japanese/etc.) —
        # honor the same "unknown" fallback used for empty/error input.
        return value or "unknown"
    except Exception:
        return "unknown"

# ==========================
# OpenSubtitles API Logic (URL Resolver)
# ==========================
def get_opensubtitles_web_url(imdb_id, content_type="movie"):
    """
    Uses the API to find the correct OpenSubtitles web page.
    Fallback: Standard search URL.
    """
    default_search = f"https://www.opensubtitles.com/{SEARCH_LANGUAGE}/{SEARCH_LANGUAGE}/search-all/q-{imdb_id}/hearing_impaired-exclude/machine_translated-/trusted_sources-"
    
    if not OPENSUBTITLES_API_KEY:
        return default_search

    # Clean IMDb ID (remove 'tt' and leading zeros)
    clean_id = re.sub(r"\D", "", str(imdb_id))
    try:
        clean_id = int(clean_id)
    except ValueError:
        return default_search

    url = "https://api.opensubtitles.com/api/v1/features"
    headers = {
        "Api-Key": OPENSUBTITLES_API_KEY,
        "Content-Type": "application/json",
        "User-Agent": "arr-finisher/1.0"
    }
    params = {"imdb_id": clean_id}

    try:
        r = http().get(url, params=params, headers=headers, timeout=20)
        r.raise_for_status()
        data = r.json()
        
        # The API returns a list of features matching the ID
        results = data.get("data", [])
        if not results:
            log(f"OpenSubtitles API: No features found for {imdb_id}")
            return default_search

        # Pick the first match
        # Structure: attributes -> url (often provides the direct slug link)
        # OR attributes -> title, year, feature_id
        
        item = results[0]
        attr = item.get("attributes", {})
        
        # OpenSubtitles often returns a direct URL in attributes. Trust it only
        # if it's on the opensubtitles.com domain — it's fully upstream-controlled.
        api_url = attr.get("url")
        if api_url and _is_opensubtitles_url(api_url):
            return api_url

        # Fallback: Construct URL from slug if available
        # Web format: https://www.opensubtitles.com/en/movies/{year}-{slug}
        # Web format: https://www.opensubtitles.com/en/tvshows/{year}-{slug}
        
        title = attr.get("title")
        year = attr.get("year")
        slug = slugify(title)
        
        # Determine type prefix
        # API type: 'Movie' or 'Tvshow' usually
        ft_type = attr.get("feature_type", "").lower()
        
        if "movie" in ft_type or content_type == "movie":
            base_section = "movies"
        else:
            base_section = "tvshows"
            
        if year and slug:
            return f"https://www.opensubtitles.com/en/{base_section}/{year}-{slug}"
            
        # Last resort fallback to search if we can't construct a pretty URL
        return default_search

    except Exception as e:
        log_err(f"OpenSubtitles API URL lookup failed: {_redact(e)}")
        return default_search


# ==========================
# SubDL API Logic
# ==========================
def get_subdl_web_url(imdb_id, content_type="movie"):
    default_search = f"https://subdl.com/search/{imdb_id}"
    if not SUBDL_API_KEY: return default_search

    params = { "api_key": SUBDL_API_KEY, "imdb_id": imdb_id, "type": content_type }
    urls_to_try = ["https://api.subdl.com/api/v1/subtitles", "https://subdl.com/api/v1/subtitles"]
    
    data = None
    for url in urls_to_try:
        try:
            r = http().get(url, params=params, timeout=30)
            json_data = r.json()
            if json_data.get("status"):
                data = json_data
                break
        except Exception:
            continue

    if not data: return default_search

    try:
        sd_id = None
        name = None
        def clean_sd_id(raw_id):
            if raw_id:
                s = str(raw_id).strip()
                if s.isdigit(): return f"sd{s}"
                if s.lower().startswith("sd"): return s
            return None

        for key in ["movie", "show", "tv", "results"]:
            obj = data.get(key)
            if isinstance(obj, list) and obj: obj = obj[0]
            if isinstance(obj, dict):
                found_id = clean_sd_id(obj.get("sd_id"))
                if found_id:
                    sd_id = found_id
                    name = obj.get("name") or obj.get("title") or obj.get("original_name")
                    break

        if not sd_id and data.get("subtitles"):
            first = data["subtitles"][0]
            sd_id = clean_sd_id(first.get("sd_id") or first.get("movie_id"))
            if not name: name = first.get("release_name", "unknown").split(".")[0] 

        if sd_id:
            final_slug = slugify(name) if name else "unknown"
            return f"https://subdl.com/subtitle/{sd_id}/{final_slug}"
    except Exception as e:
        log_err(f"SubDL URL lookup failed: {_redact(e)}")

    return default_search


# ==========================
# IMDb Rating
# ==========================
# Per-process cache of full OMDb responses, keyed by imdb_id. OMDb returns
# rating + plot in one call, but the two callers ask separately — cache so we
# don't double-fetch (cuts a sweep's OMDb traffic in half for normal libraries).
_omdb_response_cache = {}

def _fetch_omdb(imdb_id):
    """Return the full OMDb JSON for imdb_id, cached per process."""
    if not imdb_id or not OMDB_API_KEY:
        return {}
    if imdb_id in _omdb_response_cache:
        return _omdb_response_cache[imdb_id]
    try:
        url = f"https://www.omdbapi.com/?apikey={OMDB_API_KEY}&i={quote(imdb_id)}&plot=short&r=json"
        r = http().get(url, timeout=15)
        if r.status_code != 200:
            return {}   # transient — don't cache, allow a later retry
        data = r.json() or {}
    except Exception as e:
        log_debug(f"OMDb fetch failed: {_redact(e)}")
        return {}       # transient — don't cache
    # OMDb returns HTTP 200 with {"Response":"False","Error":...} for bad/expired
    # keys, exhausted quota, or transient lookup failures. Don't cache those —
    # only a real answer should be memoized (a quota reset must be retryable).
    if str(data.get("Response", "")).lower() == "false" or data.get("Error"):
        return {}
    _omdb_response_cache[imdb_id] = data
    return data

def get_omdb_plot(imdb_id: str) -> str:
    """Return the short plot summary from OMDb, or empty string."""
    plot = (_fetch_omdb(imdb_id) or {}).get("Plot") or ""
    return "" if plot == "N/A" else plot.strip()

def set_folder_tooltip(folder_path: str, tooltip: str) -> None:
    """Add/replace InfoTip in folder's desktop.ini so Explorer shows a hover tooltip."""
    if not ENABLE_SET_TOOLTIP:
        return
    if not tooltip or not os.path.isdir(folder_path):
        return
    ini_path = os.path.join(folder_path, "desktop.ini")
    if DRY_RUN:
        log(f"[DRY RUN] Would set InfoTip on {folder_path!r}")
        return

    # Read any existing desktop.ini (try common encodings).
    # NB: cp1252 accepts almost any byte sequence, so do a sanity check before
    # accepting a candidate decoding — must contain '=' or a section header.
    lines = []
    if os.path.exists(ini_path):
        try:
            with open(ini_path, "rb") as fh:
                raw = fh.read()
        except OSError:
            raw = b""
        for enc in ("utf-16", "utf-8-sig", "cp1252"):
            try:
                decoded = raw.decode(enc)
            except UnicodeDecodeError:
                continue
            if "=" in decoded or "[" in decoded or not raw:
                lines = decoded.splitlines()
                break

    # Idempotency check: if the existing InfoTip already matches, skip the write.
    existing_tip = None
    in_shell = False
    for line in lines:
        stripped = line.strip()
        if stripped.startswith("[") and stripped.endswith("]"):
            in_shell = stripped.lower() == "[.shellclassinfo]"
        elif in_shell and stripped.lower().startswith("infotip="):
            existing_tip = stripped[len("infotip="):]
            break
    if existing_tip == tooltip and not FORCE_REBUILD:
        log_debug(f"Tooltip unchanged on {os.path.basename(folder_path)}")
        return

    # Rebuild lines: ensure [.ShellClassInfo] section and a single InfoTip
    result = []
    in_shell = False
    has_shell = False
    replaced = False
    for line in lines:
        stripped = line.strip()
        if not stripped:
            continue  # drop blank lines (clears any legacy \r\r\n artifacts)
        if stripped.startswith("[") and stripped.endswith("]"):
            # Leaving previous section; insert InfoTip before the next section if we
            # were in ShellClassInfo and haven't replaced yet.
            if in_shell and not replaced:
                result.append(f"InfoTip={tooltip}")
                replaced = True
            in_shell = stripped.lower() == "[.shellclassinfo]"
            if in_shell:
                has_shell = True
        elif in_shell and stripped.lower().startswith("infotip="):
            result.append(f"InfoTip={tooltip}")
            replaced = True
            continue
        result.append(line)
    # End of file — if we're still inside ShellClassInfo, append
    if in_shell and not replaced:
        result.append(f"InfoTip={tooltip}")
        replaced = True
    if not has_shell:
        result.append("[.ShellClassInfo]")
        result.append(f"InfoTip={tooltip}")
        has_shell = True

    # Atomic write: temp file -> rename. desktop.ini may already be system+hidden,
    # which os.replace handles fine on NTFS even if dest has those attributes set.
    try:
        _set_file_attrs(ini_path, remove=(_FILE_ATTRIBUTE_READONLY
                                          | _FILE_ATTRIBUTE_HIDDEN
                                          | _FILE_ATTRIBUTE_SYSTEM))
        tmp_path = ini_path + ".tmp"
        # UTF-16 with BOM for max Explorer compatibility on non-ASCII tooltips.
        # newline="" so "\r\n" is written verbatim (text mode would translate
        # \n -> \r\n, doubling it to \r\r\n).
        with open(tmp_path, "w", encoding="utf-16", newline="") as f:
            f.write("\r\n".join(result) + "\r\n")
        os.replace(tmp_path, ini_path)
        _set_file_attrs(ini_path, add=(_FILE_ATTRIBUTE_SYSTEM | _FILE_ATTRIBUTE_HIDDEN))
        # Folder itself needs System attr for desktop.ini to be consulted.
        _set_file_attrs(folder_path, add=_FILE_ATTRIBUTE_SYSTEM)
        log(f"Tooltip set on {os.path.basename(folder_path)}")
    except Exception as e:
        log_err(f"Failed to set tooltip on {folder_path}: {e}")
        try:
            if os.path.exists(ini_path + ".tmp"):
                os.remove(ini_path + ".tmp")
        except OSError:
            pass
        # We cleared System/Hidden up front; re-apply them so a failed write
        # doesn't leave a previously-hidden desktop.ini visible as a plain file.
        if os.path.exists(ini_path):
            _set_file_attrs(ini_path, add=(_FILE_ATTRIBUTE_SYSTEM | _FILE_ATTRIBUTE_HIDDEN))

def get_imdb_rating_from_omdb(imdb_id: str) -> str:
    val = (_fetch_omdb(imdb_id) or {}).get("imdbRating") or ""
    if val and val != "N/A":
        m = re.match(r"^(\d+(?:\.\d)?)", str(val))
        # A non-numeric value would escape into the folder suffix as e.g.
        # "[IMDb high]", which _RATING_SUFFIX_RE can't strip and which defeats
        # the sweep cache-skip — treat anything non-numeric as N/A.
        return m.group(1) if m else "N/A"
    return "N/A"

# IMDb's public GraphQL endpoint — returns live ratings. No API key required;
# used internally by imdb.com itself. IMDb's AWS WAF blocks requests missing the
# x-imdb-client-name header (started 2026-11-19, tightened from Referer-only to
# client-name after 2026-08-09). The header value is not validated beyond
# non-empty, but we send the real webapp's value for forward-compatibility.
_IMDB_GRAPHQL_URL = _require_env("IMDB_GRAPHQL_URL") or "https://caching.graphql.imdb.com/"
_IMDB_GRAPHQL_HEADERS = {
    "Content-Type": "application/json",
    "x-imdb-client-name": "imdb-web-next-localized",
}
_IMDB_RATING_QUERY = (
    "query R($id: ID!) { title(id: $id) { "
    "ratingsSummary { aggregateRating } } }"
)

def get_imdb_rating_from_graphql(imdb_id: str) -> str:
    """Return live IMDb rating via GraphQL, or 'N/A'."""
    if not imdb_id:
        return "N/A"
    try:
        r = http().post(
            _IMDB_GRAPHQL_URL,
            headers=_IMDB_GRAPHQL_HEADERS,
            json={"query": _IMDB_RATING_QUERY, "variables": {"id": imdb_id}},
            timeout=15,
        )
        if r.status_code != 200:
            log_err(f"IMDb GraphQL rating request refused: HTTP {r.status_code}")
            return "N/A"
        data = (r.json() or {}).get("data") or {}
        val = ((data.get("title") or {}).get("ratingsSummary") or {}).get("aggregateRating")
        if val is None:
            return "N/A"
        return f"{float(val):.1f}"
    except (requests.RequestException, ValueError, TypeError) as e:
        log_err(f"IMDb GraphQL rating request failed: {_redact(e)}")
        return "N/A"

# IMDb's official ratings file (see IMDB_RATINGS_URL). Decompressed once per
# process (~30 MB) and searched as bytes: a lookup is a single bytes.find, so a
# sweep's hundred lookups don't each re-read the 1.7M-row file.
_imdb_ratings_blob = None

def _read_imdb_ratings(path):
    """Return the decompressed ratings file with a leading newline (so every row,
    the first included, starts with b"\\n"), or None if missing or corrupt."""
    try:
        with gzip.open(path, "rb") as fh:
            return b"\n" + fh.read()
    except FileNotFoundError:
        return None
    except (OSError, EOFError) as e:      # truncated / not gzip
        log_err(f"IMDb ratings file unreadable ({path}): {e}")
        return None

def _download_imdb_ratings():
    """Fetch a new copy of IMDb's ratings file when the local one is missing or
    older than IMDB_RATINGS_TTL_HOURS. Returns the new file's contents, or None
    when the local copy should be used instead: it is still fresh, the server
    says it is unchanged (HTTP 304), or the download failed."""
    try:
        mtime = os.path.getmtime(IMDB_RATINGS_PATH)
    except OSError:
        mtime = None
    if mtime is not None and time.time() - mtime < IMDB_RATINGS_TTL_HOURS * 3600:
        return None
    # The local file's mtime is when it was last fetched or confirmed current,
    # so the server only sends the ~9 MB file if IMDb regenerated it since.
    headers = {"If-Modified-Since": formatdate(mtime, usegmt=True)} if mtime else {}
    # Per-process temp name: Sonarr/Radarr imports run as parallel processes.
    tmp = f"{IMDB_RATINGS_PATH}.{os.getpid()}.tmp"
    try:
        r = http().get(IMDB_RATINGS_URL, headers=headers, timeout=120, stream=True)
        if r.status_code == 304:
            os.utime(IMDB_RATINGS_PATH)       # unchanged: restart the TTL clock
            return None
        if r.status_code != 200:
            raise RuntimeError(f"HTTP {r.status_code}")
        with open(tmp, "wb") as fh:
            for chunk in r.iter_content(1 << 16):
                fh.write(chunk)
        blob = _read_imdb_ratings(tmp)
        if not blob:
            raise RuntimeError("download is not a valid gzip file")
        os.replace(tmp, IMDB_RATINGS_PATH)
        titles = blob.count(b"\n") - 2       # minus the leading \n and header row
        log(f"IMDb ratings file refreshed ({titles} titles)")
        return blob
    except Exception as e:
        log_err(f"Could not refresh IMDb ratings file: {_redact(e)}")
        try:
            os.remove(tmp)
        except OSError:
            pass
        return None

def _load_imdb_ratings():
    """The ratings file's contents, refreshed if due; b"" if unavailable."""
    global _imdb_ratings_blob
    if _imdb_ratings_blob is None:
        _imdb_ratings_blob = (_download_imdb_ratings()
                              or _read_imdb_ratings(IMDB_RATINGS_PATH) or b"")
    return _imdb_ratings_blob

def get_imdb_rating_from_dataset(imdb_id: str) -> str:
    """Return imdb_id's rating from IMDb's ratings file, or 'N/A' when the title
    isn't in it (no votes yet, or added since IMDb last regenerated the file)."""
    if not imdb_id:
        return "N/A"
    blob = _load_imdb_ratings()
    # Rows are "tconst<TAB>averageRating<TAB>numVotes"; the surrounding \n and
    # \t make the match exact (tt1 can't match tt10).
    start = blob.find(b"\n" + imdb_id.encode("ascii", "ignore") + b"\t")
    if start < 0:
        return "N/A"
    end = blob.find(b"\n", start + 1)
    fields = blob[start + 1:end if end >= 0 else None].split(b"\t")
    try:
        return f"{float(fields[1]):.1f}"
    except (IndexError, ValueError):
        return "N/A"

# IMDb's "Original title" (e.g. "Yomi no Tsugai" for "Daemons of the Shadow
# Realm") — a clean single romaji original, available for ~every anime via the
# GraphQL endpoint. Used to widen the Twitter search.
_IMDB_ORIGINAL_TITLE_QUERY = (
    "query O($id: ID!) { title(id: $id) { "
    "titleText { text } originalTitleText { text } } }"
)

def get_imdb_original_title(imdb_id):
    """Return IMDb's 'Original title' for a title id, or '' when unavailable or
    identical to the display title (which would add nothing, e.g. Naruto).
    Best-effort — returns '' on any error."""
    if not imdb_id:
        return ""
    try:
        r = http().post(
            _IMDB_GRAPHQL_URL,
            headers=_IMDB_GRAPHQL_HEADERS,
            json={"query": _IMDB_ORIGINAL_TITLE_QUERY, "variables": {"id": imdb_id}},
            timeout=15,
        )
        if r.status_code != 200:
            log_err(f"IMDb original-title request refused: HTTP {r.status_code}")
            return ""
        t = ((r.json() or {}).get("data") or {}).get("title") or {}
        orig = ((t.get("originalTitleText") or {}).get("text") or "").strip()
        disp = ((t.get("titleText") or {}).get("text") or "").strip()
        return orig if orig and orig.lower() != disp.lower() else ""
    except (requests.RequestException, ValueError, TypeError) as e:
        log_err(f"IMDb original-title request failed: {_redact(e)}")
        return ""

def _title_similarity(a, b):
    """Normalized-edit-distance similarity in [0, 1]."""
    from difflib import SequenceMatcher
    return SequenceMatcher(None, (a or "").lower(), (b or "").lower()).ratio()

# When get_mdl_rating / get_mal_rating finds a match, it caches the direct URL
# here so create_shortcuts can link straight to the show's page instead of a
# search URL. Keyed by (title-without-year, year).
_mdl_url_cache = {}
_anime_map = None       # lazy-loaded Fribb ID map: {tvdb:{}, tmdb_movie:{}, imdb:{}}
_mal_url_cache = {}
# get_mal_rating also caches the anime's original (romaji) title here — e.g.
# "Yomi no Tsugai" for "Daemons of the Shadow Realm" — so the Twitter shortcut
# can search for both the English and the original title. Same key.
_mal_title_cache = {}

def _provider_cache_key(title, year):
    clean = re.sub(r'\s*\(\d{4}\)\s*$', '', (title or '')).strip().lower()
    return (clean, str(year or ''))

# ==========================
# Rating freshness cache (sweep mode only)
# ==========================
RATING_CACHE_PATH = os.path.join(SCRIPT_DIR, ".rating_cache.json")
_rating_cache = None    # lazy-loaded
_rating_cache_dirty_keys = set()  # keys this process changed since the last save

def _load_rating_cache():
    global _rating_cache
    if _rating_cache is not None:
        return _rating_cache
    try:
        with open(RATING_CACHE_PATH, "r", encoding="utf-8") as f:
            _rating_cache = json.load(f) or {}
    except FileNotFoundError:
        _rating_cache = {}
    except Exception as e:
        log_err(f"Could not load rating cache: {e}; starting empty")
        _rating_cache = {}
    return _rating_cache

def _save_rating_cache():
    """Persist this process's changes, merging with whatever is on disk so a
    concurrent writer's entries aren't clobbered. No-op if nothing changed.

    Sonarr/Radarr import several files in a burst, each in its own process; a
    plain whole-file rewrite would let the last writer drop the others' entries
    (correctness self-heals next sweep, but it defeats the warm-cache intent).
    So re-read the on-disk cache and overlay only the keys WE touched."""
    global _rating_cache, _rating_cache_dirty_keys
    if _rating_cache is None or not _rating_cache_dirty_keys:
        return
    if DRY_RUN:
        return
    try:
        with open(RATING_CACHE_PATH, "r", encoding="utf-8") as f:
            merged = json.load(f) or {}
    except (FileNotFoundError, ValueError):
        merged = {}
    except OSError as e:
        log_err(f"Could not re-read rating cache for merge: {e}")
        merged = dict(_rating_cache)
    for key in _rating_cache_dirty_keys:
        if key in _rating_cache:
            merged[key] = _rating_cache[key]
        else:
            merged.pop(key, None)   # we deleted this entry
    tmp = RATING_CACHE_PATH + ".tmp"
    try:
        with open(tmp, "w", encoding="utf-8") as f:
            json.dump(merged, f, indent=2, sort_keys=True)
        os.replace(tmp, RATING_CACHE_PATH)
        _rating_cache = merged          # adopt the merged view in-process
        _rating_cache_dirty_keys = set()
    except Exception as e:
        log_err(f"Could not save rating cache: {e}")
        try:
            if os.path.exists(tmp):
                os.remove(tmp)
        except OSError:
            pass

def _parse_checked_at(value):
    """Accept either an ISO-8601 string (new) or a float epoch (legacy).
    Returns float epoch, or None if unparseable."""
    if value is None:
        return None
    try:
        if isinstance(value, str):
            return datetime.fromisoformat(value).timestamp()
        return float(value)
    except (ValueError, TypeError):
        return None

def _rating_cache_is_fresh(imdb_id):
    """True if the cached rating for imdb_id is younger than RATING_CACHE_TTL_DAYS."""
    if not imdb_id:
        return False
    cache = _load_rating_cache()
    entry = cache.get(imdb_id)
    if not entry:
        return False
    ts = _parse_checked_at(entry.get("checked_at"))
    if ts is None:
        return False
    age_days = (time.time() - ts) / 86400.0
    return age_days < RATING_CACHE_TTL_DAYS

def _rating_cache_set(imdb_id, rating, source):
    if not imdb_id:
        return
    cache = _load_rating_cache()
    cache[imdb_id] = {
        # ISO 8601 (local time, second precision) — `cat .rating_cache.json`
        # is now readable. Legacy float-epoch entries are still understood.
        "checked_at": datetime.now().isoformat(timespec="seconds"),
        "rating": rating,
        "source": source,
    }
    _rating_cache_dirty_keys.add(imdb_id)

# One card per result on mydramalist.com/search, e.g.
#   <div id="mdl-688265" class="box"> ... <h6 class="text-primary title">
#   <a href="/688265-dear-x">Dear X</a> ... <span class="text-muted">Korean
#   Drama - 2025, 12 episodes</span> ... <span class="p-l-xs score">8.1</span>
_MDL_CARD_SPLIT_RE = re.compile(r'<div id="mdl-\d+" class="box[" ]')
_MDL_CARD_LINK_RE  = re.compile(r'<h6 class="text-primary title"><a href="/([^"]+)">([^<]+)</a>')
_MDL_CARD_META_RE  = re.compile(r'<span class="text-muted">([^<]+?) - ([^,<]+)')
_MDL_CARD_SCORE_RE = re.compile(r'class="p-l-xs score">([\d.]*)<')

def _parse_mdl_search(page):
    """Parse MDL search-results HTML into kuryana-shaped dicts
    ({slug, title, type, year, rating}). Unscored titles get rating ''."""
    dramas = []
    for card in _MDL_CARD_SPLIT_RE.split(page)[1:]:
        link = _MDL_CARD_LINK_RE.search(card)
        meta = _MDL_CARD_META_RE.search(card)
        if not (link and meta):
            continue
        score = _MDL_CARD_SCORE_RE.search(card)
        dramas.append({
            "slug": link.group(1),
            "title": html.unescape(link.group(2)).strip(),
            "type": meta.group(1).strip(),
            "year": meta.group(2).strip(),
            "rating": score.group(1) if score else "",
        })
    return dramas

def _mdl_get(url):
    """GET a mydramalist.com page with a real browser's TLS fingerprint.
    MDL's Cloudflare answers python-requests (and kuryana's servers) with a
    403 "Just a moment..." challenge; curl_cffi impersonating Chrome is served
    the page normally. Returns None when curl_cffi isn't installed."""
    try:
        from curl_cffi import requests as cffi_requests
    except ImportError:
        return None
    return cffi_requests.get(url, impersonate="chrome", timeout=15)

def _mdl_search_direct(query):
    """Search MyDramaList itself. Returns kuryana-shaped dicts ([] when MDL
    genuinely has no match), or None when MDL can't be read — Cloudflare
    block, 429/5xx, network error, curl_cffi missing, or an unrecognised page."""
    try:
        r = _mdl_get(f"https://mydramalist.com/search?q={quote(query)}")
    except Exception as e:
        log_err(f"MyDramaList search failed: {e}")
        return None
    if r is None or r.status_code != 200:
        return None
    dramas = _parse_mdl_search(r.text)
    if not dramas and "no results matching" not in r.text:
        # Zero cards but no "no results" notice: the markup changed or this is
        # an interstitial. Treat as an outage, not a miss — a miss would fall
        # back to IMDb and rename every Korean folder.
        return None
    return dramas

def _kuryana_search(base, query):
    """Search one kuryana mirror. Same contract as _mdl_search_direct: a list
    of dramas ([] = responsive, no match) or None for a transient outage.
    Malformed JSON raises ValueError, which get_mdl_rating treats as an outage."""
    r = http().get(f"{base}/search/q/{quote(query)}", timeout=15)
    # 403: kuryana relays MDL's Cloudflare block — an outage, not a miss.
    if r.status_code in (403, 429, 500, 502, 503, 504):
        return None
    if r.status_code != 200:
        return []  # non-transient (e.g. 404): kuryana is responsive
    data = r.json() or {}
    return (data.get("results") or {}).get("dramas") or []

def get_mdl_rating(title: str, year=None):
    """
    Search MyDramaList (directly, then via the kuryana mirrors) and return
    (rating_str, 'MDL') or None.
    Requires a confident match: year must match OR title similarity >= 0.85.

    Raises ProviderUnavailable if ALL sources fail with transient errors
    (Cloudflare block, 5xx, 429, timeout, network) — so the caller can keep
    the existing rating instead of falling back to IMDb. Returns None when at
    least one source responded but no confident match was found.
    """
    if not title:
        return None
    clean = re.sub(r'\s*\(\d{4}\)\s*$', '', title).strip()
    if not clean:
        return None

    sources = [("mydramalist.com", lambda: _mdl_search_direct(clean))]
    sources += [(base, lambda b=base: _kuryana_search(b, clean)) for base in KURYANA_BASE_URLS]

    all_unavailable = True  # flips to False only when a source gives a real answer
    for name, search in sources:
        try:
            dramas = search()
            if dramas is None:
                continue  # transient outage: try the next source, keep all_unavailable=True
            all_unavailable = False
            if not dramas:
                continue

            # Prefer Korean type (Drama or Movie)
            korean = [d for d in dramas if "korean" in (d.get("type") or "").lower()]
            candidates = korean or dramas

            # Score each candidate by (year match, title similarity). Allow a
            # +/-1 year tolerance (matches get_mal_rating): K-dramas often air
            # across a year boundary or are listed on MDL one year off from the
            # TVDB/TMDb year Sonarr/Radarr supplies.
            def score(d):
                try:
                    cand_yr = int(str(d.get("year") or "")[:4])
                except (TypeError, ValueError):
                    cand_yr = None
                try:
                    want_yr = int(str(year)[:4]) if year else None
                except (TypeError, ValueError):
                    want_yr = None
                yr_ok = (want_yr is not None and cand_yr is not None
                         and abs(want_yr - cand_yr) <= 1)
                sim = _title_similarity(d.get("title") or "", clean)
                return (yr_ok, sim)

            candidates.sort(key=score, reverse=True)
            best = candidates[0]

            # Reject if no year match AND title similarity is too low
            yr_ok, sim = score(best)
            if not yr_ok and sim < 0.85:
                log(f"MDL match rejected for {title!r}: best='{best.get('title')}' ({best.get('year')}), similarity={sim:.2f}")
                return None

            rating = best.get("rating")
            try:
                val = float(rating)
            except (TypeError, ValueError):
                continue
            if val <= 0:
                continue

            # Cache the direct MDL URL so the shortcut can link to the show page
            slug = best.get("slug")
            if slug:
                _mdl_url_cache[_provider_cache_key(title, year)] = f"https://mydramalist.com/{slug}"

            return (f"{val:.1f}", "MDL")
        except Exception as e:
            # Anything that prevents us from getting a rating is treated as a
            # transient outage (network error, malformed JSON, unexpected shape
            # raising TypeError/AttributeError). Better to keep the existing
            # rating than to silently fall back to IMDb on weird input.
            log_err(f"MDL lookup via {name} failed: {e}")
            continue  # keep all_unavailable=True so we raise at the end

    if all_unavailable:
        raise ProviderUnavailable("MyDramaList and all kuryana mirrors unavailable")
    return None

def _normalize_for_match(s):
    """Lowercase and strip any trailing (YYYY) so title comparisons are fair."""
    return re.sub(r'\s*\(\d{4}\)\s*$', '', (s or '')).strip().lower()

# ==========================
# Anime ID map (Fribb/anime-lists) — deterministic title-folder -> MAL id
# ==========================
def _build_anime_map(entries):
    """Reduce Fribb's anime-list-full.json to the lookups we need. Keys are the
    ids Sonarr/Radarr hand us (tvdb / themoviedb.movie / imdb); each maps to a
    list of {mal, season, type} candidates (a TVDB series can span many MAL
    entries — one per cour)."""
    tvdb, tmdb_movie, imdb = {}, {}, {}
    for e in entries or []:
        mal = e.get("mal_id")
        if not mal:
            continue
        season = e.get("season")
        season = season.get("tvdb") if isinstance(season, dict) else None
        rec = {"mal": mal, "season": season, "type": e.get("type")}
        t = e.get("tvdb_id")
        if isinstance(t, int):
            tvdb.setdefault(str(t), []).append(rec)
        tm = e.get("themoviedb_id")
        if isinstance(tm, dict):
            # Fribb stores themoviedb_id.movie as a LIST (e.g. {"movie": [128]}),
            # occasionally a scalar — normalize so keys are plain "128", not "[128]".
            movie = tm.get("movie")
            for mv in (movie if isinstance(movie, list) else [movie] if movie else []):
                tmdb_movie.setdefault(str(mv), []).append(rec)
        for im in (e.get("imdb_id") or []):
            if im:
                imdb.setdefault(str(im), []).append(rec)
    return {"tvdb": tvdb, "tmdb_movie": tmdb_movie, "imdb": imdb}

def _anime_map_is_fresh():
    try:
        return (time.time() - os.path.getmtime(ANIME_MAP_CACHE_PATH)) < ANIME_MAP_TTL_DAYS * 86400
    except OSError:
        return False

def _load_anime_map():
    """Lazy-load the Fribb ID map, refreshing from GitHub when the local cache is
    missing or older than ANIME_MAP_TTL_DAYS. Fully degradable: on a download
    failure it uses a stale cache if present, else returns {} so the caller falls
    back to MAL title search."""
    global _anime_map
    if _anime_map is not None:
        return _anime_map
    if _anime_map_is_fresh():
        try:
            with open(ANIME_MAP_CACHE_PATH, encoding="utf-8") as f:
                _anime_map = json.load(f)
                return _anime_map
        except Exception as e:
            log_err(f"Anime map cache unreadable ({e}); re-downloading")
    try:
        r = http().get(FRIBB_ANIME_LIST_URL, timeout=60)
        if r.status_code != 200:
            raise RuntimeError(f"HTTP {r.status_code}")
        _anime_map = _build_anime_map(r.json())
        try:
            with open(ANIME_MAP_CACHE_PATH, "w", encoding="utf-8") as f:
                json.dump(_anime_map, f)
        except OSError as e:
            log_err(f"Could not cache anime map: {e}")
        log(f"Anime ID map refreshed: {len(_anime_map['tvdb'])} tvdb / "
            f"{len(_anime_map['tmdb_movie'])} tmdb-movie / {len(_anime_map['imdb'])} imdb keys")
        return _anime_map
    except Exception as e:
        log_err(f"Could not download anime ID map: {_redact(e)}")
        try:
            with open(ANIME_MAP_CACHE_PATH, encoding="utf-8") as f:
                _anime_map = json.load(f)
                log("Using stale anime map cache")
                return _anime_map
        except Exception:
            _anime_map = {}          # empty -> resolver returns None -> title-search fallback
            return _anime_map

def _pick_primary_mal(cands):
    """A TVDB series maps to many MAL entries (cours/OVAs/specials); arr_finisher
    tags ONE rating per series folder, so pick the canonical first TV season: TV
    type ahead of OVA/SPECIAL/MOVIE, then lowest *positive* TVDB season (season 0
    is TheTVDB's specials bucket, so it's pushed last), then lowest (oldest) MAL
    id. Type is the primary key so a season-0 special can't outrank the S1 TV entry."""
    def rank(c):
        type_rank = 0 if (c.get("type") == "TV") else 1
        season = c.get("season")
        season = season if (isinstance(season, int) and season > 0) else 9999
        return (type_rank, season, c.get("mal") or 10 ** 9)
    return sorted(cands, key=rank)[0].get("mal")

def _resolve_mal_id(service, other_id, imdb_id=None):
    """Deterministically resolve an anime to its MAL id via the Fribb ID map.
    other_id = Sonarr tvdbId (TV) or Radarr tmdbId (movie); imdb_id is a
    secondary anchor. Returns an int MAL id, or None (caller falls back to MAL
    title search)."""
    # No usable id -> nothing to look up; skip the map load entirely so the
    # regenerate/prefetch path (all ids None) doesn't download the ~8MB list.
    if not ((service in ("sonarr", "radarr") and other_id) or imdb_id):
        return None
    amap = _load_anime_map()
    if not amap:
        return None
    cands = []
    if service == "sonarr" and other_id:
        cands = amap.get("tvdb", {}).get(str(other_id), [])
    elif service == "radarr" and other_id:
        cands = amap.get("tmdb_movie", {}).get(str(other_id), [])
    if not cands and imdb_id:
        cands = amap.get("imdb", {}).get(str(imdb_id), [])
    if not cands:
        return None
    return cands[0].get("mal") if len(cands) == 1 else _pick_primary_mal(cands)

# ==========================
# MAL official API + AniList fallback (scores keyed by MAL id)
# ==========================
def get_mal_details(mal_id):
    """Best-effort: fetch {'mean', 'title', 'alt_titles'} from MAL's official API
    by id. Returns a dict, or None when MAL_CLIENT_ID is unset / the API is
    unreachable / the id is unknown. Never raises — a miss falls through to
    AniList, it must not lose an already-resolved match."""
    if not mal_id or not MAL_CLIENT_ID:
        return None
    try:
        r = http().get(f"{MAL_API_BASE_URL}/anime/{int(mal_id)}",
                       params={"fields": "mean,title,alternative_titles"},
                       headers={"X-MAL-CLIENT-ID": MAL_CLIENT_ID},
                       timeout=15)
        if r.status_code != 200:
            log_debug(f"MAL API returned {r.status_code} for anime {mal_id}")
            return None
        j = r.json() or {}
        mean = j.get("mean")
        return {"mean": float(mean) if mean else None,
                "title": j.get("title"),
                "alt_titles": j.get("alternative_titles") or {}}
    except Exception as e:
        log_debug(f"MAL API details lookup failed for {mal_id}: {_redact(e)}")
        return None

_ANILIST_QUERY = "query($idMal:Int){Media(idMal:$idMal,type:ANIME){meanScore title{romaji}}}"

def _anilist_media(mal_id):
    """Keyless resilience fallback: AniList's live score + romaji title for a MAL
    id. Returns (score_on_0-10_scale_or_None, romaji_title_or_None). The title
    lets the Twitter shortcut keep the original name even when MAL's details API
    is unavailable. None/(None, None) on any failure. Never raises."""
    if not mal_id:
        return (None, None)
    try:
        r = http().post(ANILIST_API_URL,
                        json={"query": _ANILIST_QUERY, "variables": {"idMal": int(mal_id)}},
                        timeout=15)
        if r.status_code != 200:
            log_debug(f"AniList returned {r.status_code} for MAL id {mal_id}")
            return (None, None)
        media = (((r.json() or {}).get("data") or {}).get("Media") or {})
        ms = media.get("meanScore")
        score = round(ms / 10.0, 2) if ms else None
        title = (media.get("title") or {}).get("romaji") or None
        return (score, title)
    except Exception as e:
        log_debug(f"AniList lookup failed for {mal_id}: {_redact(e)}")
        return (None, None)

def _mal_candidate_titles(node):
    """Every title variant MAL's search returns for a node."""
    out = []
    if node.get("title"):
        out.append(node["title"])
    alt = node.get("alternative_titles") or {}
    for k in ("en", "ja"):
        if alt.get(k):
            out.append(alt[k])
    out.extend(alt.get("synonyms") or [])
    return out

def _mal_search_id(title, year=None):
    """Fallback resolver: MAL's official title search (/v2/anime?q=). Returns
    (mal_id, mal_title) for a confident match, or (None, None) if MAL responded
    but nothing matched. Raises ProviderUnavailable on transient API errors so
    the caller keeps the existing rating instead of demoting to IMDb.
    Requires year match OR title similarity >= 0.85 (same bar as the old path)."""
    if not title or not MAL_CLIENT_ID:
        return (None, None)
    clean = re.sub(r'\s*\(\d{4}\)\s*$', '', title).strip()
    if not clean:
        return (None, None)
    clean_norm = clean.lower()
    try:
        r = http().get(f"{MAL_API_BASE_URL}/anime",
                       params={"q": clean[:64], "limit": 10,
                               "fields": "start_date,alternative_titles"},
                       headers={"X-MAL-CLIENT-ID": MAL_CLIENT_ID},
                       timeout=15)
        if r.status_code in (429, 500, 502, 503, 504):
            raise ProviderUnavailable(f"MAL search returned {r.status_code}")
        if r.status_code != 200:
            return (None, None)
        nodes = [(d.get("node") or {}) for d in ((r.json() or {}).get("data") or [])]
        if not nodes:
            return (None, None)

        def score(node):
            try:
                yr = int(str(node.get("start_date") or "")[:4])
            except (ValueError, TypeError):
                yr = None
            yr_ok = bool(year) and yr is not None and abs(int(year) - yr) <= 1
            sim = max((_title_similarity(_normalize_for_match(t), clean_norm)
                       for t in _mal_candidate_titles(node)), default=0)
            return (yr_ok, sim)

        nodes.sort(key=score, reverse=True)
        best = nodes[0]
        yr_ok, sim = score(best)
        if not yr_ok and sim < 0.85:
            log(f"MAL match rejected for {title!r}: best='{best.get('title')}', similarity={sim:.2f}")
            return (None, None)
        return (best.get("id"), (best.get("title") or "").strip())
    except ProviderUnavailable:
        raise
    except Exception as e:
        raise ProviderUnavailable(f"MAL search failed: {e}") from e

def get_mal_rating(title, year=None, service=None, other_id=None, imdb_id=None):
    """
    Return (rating_str, 'MAL') for an anime, or None if there's no confident
    match. Resolution order: (1) deterministic ID map — Sonarr tvdbId / Radarr
    tmdbId / imdb -> MAL id via Fribb/anime-lists; (2) MAL's own title search as
    a fallback. Score: MAL's official API `mean`, or AniList's meanScore when MAL
    has none. Returns None (-> caller uses IMDb) when there's no match OR when the
    anime resolved but is genuinely unscored (MAL reachable, `mean` null). Raises
    ProviderUnavailable only on a transient outage (MAL search 5xx, or MAL's
    details API unreachable) so the caller keeps the folder's existing rating.
    """
    # 1. Resolve the MAL id — ID map first (deterministic, offline), then search.
    mal_id = _resolve_mal_id(service, other_id, imdb_id)
    searched_title = None
    if not mal_id:
        mal_id, searched_title = _mal_search_id(title, year)   # may raise ProviderUnavailable
    if not mal_id:
        return None                    # genuinely no anime match -> caller uses IMDb

    # 2. Live score + original title from MAL's official API (None => unreachable).
    details = get_mal_details(mal_id)
    score = (details or {}).get("mean")
    orig_title = ((details or {}).get("title") or searched_title or "").strip()

    # 3. ...falling back to AniList's keyless live score (and romaji title) when
    #    MAL has no score for this id.
    if score is None:
        a_score, a_title = _anilist_media(mal_id)
        score = a_score
        if not orig_title and a_title:
            orig_title = a_title.strip()
    if score is None:
        # Resolved an anime but got no score. Two very different causes:
        #  - MAL's details API was UNREACHABLE (details is None) -> transient:
        #    raise so the caller keeps the folder's existing rating.
        #  - MAL answered but the title is genuinely unscored (mean null — a
        #    brand-new / low-vote anime) and AniList had none either -> return
        #    None so the caller falls back to IMDb. A permanent state, not an
        #    outage; raising here would leave the folder unrated forever.
        if details is None:
            raise ProviderUnavailable(f"MAL details unreachable for MAL id {mal_id}")
        return None
    try:
        val = float(score)
    except (TypeError, ValueError):
        return None
    if val <= 0:
        return None

    # Cache MAL url + original (romaji) title so the Twitter shortcut can search
    # the original alongside the English/folder title.
    key = _provider_cache_key(title, year)
    _mal_url_cache[key] = f"https://myanimelist.net/anime/{mal_id}"
    if orig_title:
        _mal_title_cache[key] = orig_title

    return (f"{val:.1f}", "MAL")

def get_rating_for_title(imdb_id, title, year=None, is_korean=False, is_anime=False,
                         service=None, other_id=None):
    """
    Return (rating, source) — e.g. ("7.5", "MDL"), ("8.9", "MAL"),
    ("8.6", "IMDb"), or ("N/A", "IMDb").
    Tries MAL for anime, MDL for Korean, falls back to IMDb. `service`/`other_id`
    (Sonarr tvdbId / Radarr tmdbId) let MAL resolve by ID instead of title search.
    """
    if is_anime and ENABLE_MAL_RATING:
        result = get_mal_rating(title, year, service=service, other_id=other_id, imdb_id=imdb_id)
        if result:
            return result
    if is_korean and ENABLE_MDL_RATING:
        result = get_mdl_rating(title, year)
        if result:
            return result
    r = get_imdb_rating(imdb_id)
    return (r, "IMDb")

def get_imdb_rating(imdb_id: str) -> str:
    """Return current IMDb rating as a string, or 'N/A'.

    Three tiers: GraphQL (live), ratings file (daily), OMDb (may lag weeks).
    GraphQL depends on an undocumented header that IMDb could block again;
    the ratings file is an official dataset that guarantees coverage.
    """
    if not imdb_id:
        return "N/A"
    rating = get_imdb_rating_from_graphql(imdb_id)
    if rating != "N/A":
        return rating
    rating = get_imdb_rating_from_dataset(imdb_id)
    if rating != "N/A":
        return rating
    log("IMDb GraphQL and ratings file both missed; falling back to OMDb")
    return get_imdb_rating_from_omdb(imdb_id)

# ==========================
# Rename Folder
# ==========================
# The leading \s+ is deliberate: it distinguishes a real rating suffix from
# legitimate bracketed text like "Show [Season 1]". A consequence is that a
# hand-applied no-space suffix ("Show[IMDb 8.6]") is NOT recognized/stripped;
# the tool always writes a space, so this only affects manual user renames.
_RATING_SUFFIX_RE = re.compile(r'\s+\[(?:IMDb|MDL|MAL|TMDb|RT)\s*\d+(?:\.\d+)?\]$')

def _strip_rating_suffix(name: str) -> str:
    """Strip any rating suffix like [IMDb 7.2], [MDL 9.1], [MAL 8.4]."""
    return _RATING_SUFFIX_RE.sub('', name or '')

def _has_rating_suffix(name: str) -> bool:
    return bool(_RATING_SUFFIX_RE.search(name or ''))

# Capturing variant of _RATING_SUFFIX_RE — pulls the numeric rating back out of
# a folder name so the date-stamp pass can run fully offline (from names alone).
_RATING_VALUE_RE = re.compile(r'\s+\[(?:IMDb|MDL|MAL|TMDb|RT)\s*(\d+(?:\.\d+)?)\]$')

def _parse_rating_value(name):
    """Return the rating (float) embedded in a folder name's suffix, or None."""
    m = _RATING_VALUE_RE.search(name or '')
    if not m:
        return None
    try:
        return float(m.group(1))
    except ValueError:
        return None

# Files arr_finisher itself generates inside a media folder. If a merge during
# rename_folder finds one of these on both sides, the dest copy is the current
# one — the source copy is stale and safe to discard. Anything NOT in this set
# is treated as user data and preserved (the original 1.0.0 behavior).
_GENERATED_ARTIFACTS = frozenset({"folder.jpg", "folder.ico", "desktop.ini"})

def rename_folder(old_path, rating, source="IMDb"):
    old_path = os.path.normpath((old_path or '').rstrip(r'\/'))
    base_name = _strip_rating_suffix(os.path.basename(old_path))
    new_name = f"{base_name} [{source} {rating}]"
    new_path = os.path.join(os.path.dirname(old_path), new_name)

    if os.path.abspath(old_path) == os.path.abspath(new_path):
        log_debug("Rename not needed (same name).")
        return old_path
    if not os.path.exists(old_path):
        log_err(f"Rename skipped: source path not found ({old_path})")
        return new_path if os.path.exists(new_path) else old_path

    if DRY_RUN:
        # Predict the outcome WITHOUT touching disk. This must come before the
        # merge branch below, which performs real shutil.move/os.remove/rmtree.
        if os.path.exists(new_path):
            log(f"[DRY RUN] Destination exists; would merge {old_path} -> {new_path}")
        else:
            log(f"[DRY RUN] Would rename {old_path} -> {new_path}")
        return new_path

    if os.path.exists(new_path):
        log(f"Destination exists ({new_path}). Attempting merge...")
        try:
            skipped = []
            for item in os.listdir(old_path):
                s = os.path.join(old_path, item)
                d = os.path.join(new_path, item)
                if os.path.exists(d):
                    # Conflicting arr_finisher-generated artifact: dest's copy
                    # is the live one, discard source's stale copy. This
                    # cleans up orphan folders left behind when Sonarr/Radarr
                    # re-creates the source path between webhooks (e.g., for
                    # metadata writes) — without it the user sees a leftover
                    # folder containing only folder.jpg.
                    if item.lower() in _GENERATED_ARTIFACTS:
                        try:
                            if os.path.isfile(s):
                                os.remove(s)
                            else:
                                shutil.rmtree(s)
                            log_debug(f"Discarded stale {item} from source (dest has current copy)")
                        except OSError as e:
                            log_warn(f"Could not discard stale {item}: {e}")
                            skipped.append(item)
                        continue
                    log_warn(f"File exists in destination, leaving in source: {item}")
                    skipped.append(item)
                    continue
                shutil.move(s, d)
            if skipped:
                # Don't rmtree — would silently destroy the files we just refused
                # to overwrite. Leave the source folder for the user to resolve.
                log_err(
                    f"Merge incomplete: {len(skipped)} item(s) remain in {old_path} "
                    f"because the same name exists in {new_path}. Resolve manually."
                )
                return new_path
            try:
                shutil.rmtree(old_path)
                # Logged as "Renamed ..." (not just "Merge complete") so the
                # sweep's _EventCounter counts merge-path renames too.
                log(f"Renamed {old_path} -> {new_path} (merge complete, source removed)")
                return new_path
            except OSError as e:
                log_err(f"Could not remove source folder: {e}")
                return new_path
        except Exception as e:
            log_err(f"Merge failed: {e}")
            return old_path

    # Use os.rename (atomic on same-drive NTFS) instead of shutil.move.
    # shutil.move falls back to copy+delete when the rename fails, which
    # leaves partial duplicates behind when a child file is locked.
    for attempt in range(1, 6):
        try:
            os.rename(old_path, new_path)
            log(f"Renamed {old_path} -> {new_path}")
            return new_path
        except OSError as e:
            log_err(f"Rename attempt {attempt} failed: {e}")
            time.sleep(1.0)

    log_err(f"Rename failed after retries ({old_path} -> {new_path}).")
    return old_path

_ROLLBACK_MARKER_PATH = os.path.join(SCRIPT_DIR, ".rollbacks.log")

def _append_rollback_marker(line):
    """Append a one-line record to .rollbacks.log so users can grep for issues."""
    if DRY_RUN:
        return
    try:
        ts = time.strftime("%Y-%m-%d %H:%M:%S")
        with open(_ROLLBACK_MARKER_PATH, "a", encoding="utf-8") as fh:
            fh.write(f"[{ts}] {line}\n")
    except OSError:
        pass

def rollback_rename(new_path, old_path):
    """Best-effort rename from new_path back to old_path. Logs on failure."""
    if DRY_RUN:
        log(f"[DRY RUN] Would roll back: {new_path} -> {old_path}")
        return True
    try:
        os.rename(new_path, old_path)
        log(f"Rolled back disk rename: {new_path} -> {old_path}")
        _append_rollback_marker(f"OK   {new_path} -> {old_path} (API refused rename)")
        return True
    except OSError as e:
        log_err(
            f"Rollback failed; disk is at {new_path} but service expects {old_path}. "
            f"Manual fix needed: {e}"
        )
        _append_rollback_marker(f"FAIL disk={new_path} service_expects={old_path} err={e}")
        return False

def _desktop_ini_has_icon(folder_path):
    """True if folder's desktop.ini already declares an IconResource= line.
    File existence alone isn't enough — set_folder_tooltip also writes
    desktop.ini, so a tooltip-only run shouldn't lock out future icon runs."""
    ini = os.path.join(folder_path, "desktop.ini")
    if not os.path.isfile(ini):
        return False
    try:
        with open(ini, "rb") as fh:
            raw = fh.read()
    except OSError:
        return False
    for enc in ("utf-16", "utf-8-sig", "cp1252"):
        try:
            text = raw.decode(enc)
        except UnicodeDecodeError:
            continue
        for line in text.splitlines():
            if line.strip().lower().startswith("iconresource="):
                return True
        return False
    return False

def _read_desktop_ini_infotip(folder_path):
    """Return the InfoTip= value under [.ShellClassInfo] in desktop.ini, or
    None if absent / unreadable. Used to preserve a user's existing tooltip
    across a --force wipe when OMDb would otherwise leave it empty."""
    ini = os.path.join(folder_path, "desktop.ini")
    if not os.path.isfile(ini):
        return None
    try:
        with open(ini, "rb") as fh:
            raw = fh.read()
    except OSError:
        return None
    for enc in ("utf-16", "utf-8-sig", "cp1252"):
        try:
            text = raw.decode(enc)
        except UnicodeDecodeError:
            continue
        in_shell = False
        for line in text.splitlines():
            stripped = line.strip()
            if stripped.startswith("[") and stripped.endswith("]"):
                in_shell = stripped.lower() == "[.shellclassinfo]"
            elif in_shell and stripped.lower().startswith("infotip="):
                return stripped[len("infotip="):]
        return None
    return None

def _wipe_icon_state(path):
    """Delete folder.ico + desktop.ini so the next rebuild starts fresh and
    Windows drops its cached icon for this folder. Keeps folder.jpg (the icon
    source poster). Best-effort: file-attribute flags are cleared first to
    allow deletion, and missing files are ignored. Returns the existing InfoTip
    value (if any) so the caller can restore it after desktop.ini is rewritten."""
    preserved_tip = _read_desktop_ini_infotip(path)
    for fname in ("folder.ico", "desktop.ini"):
        target = os.path.join(path, fname)
        _set_file_attrs(target, remove=(_FILE_ATTRIBUTE_READONLY
                                         | _FILE_ATTRIBUTE_HIDDEN
                                         | _FILE_ATTRIBUTE_SYSTEM))
        try:
            os.remove(target)
            log_debug(f"Wiped {fname} before regeneration")
        except FileNotFoundError:
            pass
        except OSError as e:
            log_warn(f"Could not wipe {fname}: {e}")
    # Folder itself: drop READONLY/SYSTEM so subsequent writes work cleanly.
    _set_file_attrs(path, remove=(_FILE_ATTRIBUTE_READONLY | _FILE_ATTRIBUTE_SYSTEM))
    return preserved_tip

# ==========================
# Folder icon — native port of Folder-Icon-Creator (Creator.exe)
# ==========================
# Resolutions packed into folder.ico, matching Folder-Icon-Creator exactly.
_ICO_SIZES = (256, 192, 128, 96, 64, 48, 32, 16)
_POSTER_NAME = "folder.jpg"
_ICON_NAME = "folder.ico"

def _pillow_available():
    """True if Pillow can be imported (required to build folder.ico)."""
    try:
        import PIL  # noqa: F401
        return True
    except Exception:
        return False

def _build_folder_ico(poster_path, ico_path):
    """Build a multi-resolution folder.ico from the poster image.

    Mirrors Folder-Icon-Creator: resize the poster to fit inside 256x256
    (preserving aspect ratio), center it on a transparent 256x256 canvas, then
    write an .ico containing the sizes in _ICO_SIZES. Returns True on success."""
    try:
        from PIL import Image
    except ImportError:
        log_err("Pillow not installed; cannot build folder icon. Run: pip install Pillow")
        return False
    tmp_path = ico_path + ".tmp"
    try:
        with Image.open(poster_path) as im:
            img = im.convert("RGBA")
            # Fit inside 256x256, preserving aspect ratio (ImageMagick Resize).
            img.thumbnail((256, 256), Image.LANCZOS)
            # Center on a fully-transparent 256x256 canvas (Extent, Gravity.Center).
            canvas = Image.new("RGBA", (256, 256), (0, 0, 0, 0))
            canvas.paste(img, ((256 - img.width) // 2, (256 - img.height) // 2))
            canvas.save(tmp_path, format="ICO", sizes=[(s, s) for s in _ICO_SIZES])
        os.replace(tmp_path, ico_path)
        return True
    except Exception as e:
        log_err(f"Failed to build {_ICON_NAME} from {poster_path}: {e}")
        try:
            if os.path.exists(tmp_path):
                os.remove(tmp_path)
        except OSError:
            pass
        return False

def _apply_icon_to_desktop_ini(folder_path):
    """Write folder's desktop.ini so Explorer points at folder.ico, preserving
    any existing InfoTip tooltip. UTF-16 + atomic write, then mark the file
    Hidden+System. Mirrors Creator.exe's CreateDesktopIniFile (minus the
    parent-folder-name InfoTip, which set_folder_tooltip owns here)."""
    ini_path = os.path.join(folder_path, "desktop.ini")
    infotip = _read_desktop_ini_infotip(folder_path)
    lines = [
        "[.ShellClassInfo]",
        f"IconResource={_ICON_NAME},0",
        f"IconFile={_ICON_NAME}",
        "IconIndex=0",
    ]
    if infotip:
        lines.append(f"InfoTip={infotip}")
    lines += ["[ViewState]", "FolderType=Videos"]
    tmp_path = ini_path + ".tmp"
    try:
        _set_file_attrs(ini_path, remove=(_FILE_ATTRIBUTE_READONLY
                                          | _FILE_ATTRIBUTE_HIDDEN
                                          | _FILE_ATTRIBUTE_SYSTEM))
        # newline="" so "\r\n" is written verbatim (text mode would otherwise
        # translate \n -> \r\n, producing \r\r\n and blank lines between keys).
        with open(tmp_path, "w", encoding="utf-16", newline="") as fh:
            fh.write("\r\n".join(lines) + "\r\n")
        os.replace(tmp_path, ini_path)
        _set_file_attrs(ini_path, add=(_FILE_ATTRIBUTE_SYSTEM | _FILE_ATTRIBUTE_HIDDEN))
        return True
    except Exception as e:
        log_err(f"Failed to write desktop.ini in {folder_path}: {e}")
        try:
            if os.path.exists(tmp_path):
                os.remove(tmp_path)
        except OSError:
            pass
        # Re-apply System/Hidden (cleared up front) so a failed write doesn't
        # leave a previously-hidden desktop.ini visible as a plain file.
        if os.path.exists(ini_path):
            _set_file_attrs(ini_path, add=(_FILE_ATTRIBUTE_SYSTEM | _FILE_ATTRIBUTE_HIDDEN))
        return False

def _bind_folder_icon(folder_path, icon_filename=_ICON_NAME):
    """Bind the folder icon immediately via the undocumented Shell32 API
    SHGetSetFolderCustomSettings (FCSM_ICONFILE + FCS_FORCEWRITE) — the same
    call Creator.exe makes. The desktop.ini mechanism already works without
    this; it just forces Explorer to pick the icon up now rather than waiting
    for a cache refresh. Best-effort: any failure is logged and ignored."""
    if os.name != "nt":
        return
    try:
        from ctypes import wintypes

        class _SHFOLDERCUSTOMSETTINGS(ctypes.Structure):
            _fields_ = [
                ("dwSize", wintypes.DWORD),
                ("dwMask", wintypes.DWORD),
                ("pvid", ctypes.c_void_p),
                ("pszWebViewTemplate", wintypes.LPWSTR),
                ("cchWebViewTemplate", wintypes.DWORD),
                ("pszWebViewTemplateVersion", wintypes.LPWSTR),
                ("pszInfoTip", wintypes.LPWSTR),
                ("cchInfoTip", wintypes.DWORD),
                ("pclsid", ctypes.c_void_p),
                ("dwFlags", wintypes.DWORD),
                ("pszIconFile", wintypes.LPWSTR),
                ("cchIconFile", wintypes.DWORD),
                ("iIconIndex", ctypes.c_int),
                ("pszLogo", wintypes.LPWSTR),
                ("cchLogo", wintypes.DWORD),
            ]

        fcs = _SHFOLDERCUSTOMSETTINGS()
        fcs.dwSize = ctypes.sizeof(_SHFOLDERCUSTOMSETTINGS)
        fcs.dwMask = 0x10            # FCSM_ICONFILE
        fcs.pszIconFile = icon_filename
        fcs.iIconIndex = 0
        func = ctypes.windll.shell32.SHGetSetFolderCustomSettings
        func.argtypes = [ctypes.POINTER(_SHFOLDERCUSTOMSETTINGS),
                         wintypes.LPCWSTR, wintypes.DWORD]
        func.restype = ctypes.c_long
        func(ctypes.byref(fcs), folder_path, 2)   # FCS_FORCEWRITE
    except Exception as e:
        log_debug(f"SHGetSetFolderCustomSettings failed (icon still set via desktop.ini): {e}")

def _refresh_icon_cache():
    """Flush Explorer's shell icon cache so a newly-set folder icon repaints,
    via the built-in ie4uinit.exe (the Windows 10/11 '-show' path)."""
    if os.name != "nt":
        return
    try:
        ie4uinit = os.path.join(os.environ.get("SystemRoot", r"C:\Windows"),
                                "System32", "ie4uinit.exe")
        if os.path.isfile(ie4uinit):
            subprocess.run([ie4uinit, "-show"], check=False,
                           creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
    except Exception as e:
        log_debug(f"Icon cache refresh failed: {e}")

# Metadata sidecars hidden when ENABLE_HIDE_METADATA is True. Top level only,
# never recursive, never touches media files.
_METADATA_HIDE_NAMES = (".nfo", "fanart.jpg", "banner.jpg", "clearlogo.png",
                        "logo.png", "landscape.jpg", "clearart.png", "disc.png",
                        "poster.jpg", "thumb.jpg")

def _hide_metadata_files(folder_path):
    """Best-effort: set HIDDEN on common Sonarr/Radarr metadata sidecars (.nfo +
    extra artwork) in the top of the folder. Restores the cleaner Explorer view
    the old Creator.exe `-h` produced; opt-in via ENABLE_HIDE_METADATA."""
    try:
        for name in os.listdir(folder_path):
            if name.lower().endswith(_METADATA_HIDE_NAMES):
                _set_file_attrs(os.path.join(folder_path, name), add=_FILE_ATTRIBUTE_HIDDEN)
    except OSError as e:
        log_debug(f"Metadata hide skipped for {folder_path}: {e}")

def create_folder_icon(path):
    if not ENABLE_CREATE_FOLDER_ICON:
        return
    try:
        if _desktop_ini_has_icon(path) and not FORCE_REBUILD:
            log_debug("Folder icon already set; skipping")
            return
        poster = os.path.join(path, _POSTER_NAME)
        if not os.path.isfile(poster):
            log_debug(f"No {_POSTER_NAME} in {path}; skipping folder icon")
            return
        if DRY_RUN:
            log(f"[DRY RUN] Would build folder icon for {path}")
            return
        # Under --force, wipe folder.ico + desktop.ini first. The wipe is what
        # actually breaks Windows' folder-icon cache — Explorer keys its cache
        # off the path, so deleting and recreating reads fresh. _wipe_icon_state
        # also returns any existing tooltip so we can restore it afterward.
        preserved_tip = None
        if FORCE_REBUILD:
            preserved_tip = _wipe_icon_state(path)
        ico = os.path.join(path, _ICON_NAME)
        if not _build_folder_ico(poster, ico):
            return
        _apply_icon_to_desktop_ini(path)
        # Minimal hide: keep the files we generate (poster + icon) out of the
        # Explorer view. The folder itself must be Read-Only (or System) for
        # Windows to honor desktop.ini at all.
        _set_file_attrs(poster, add=_FILE_ATTRIBUTE_HIDDEN)
        _set_file_attrs(ico, add=_FILE_ATTRIBUTE_HIDDEN)
        if ENABLE_HIDE_METADATA:
            _hide_metadata_files(path)
        _set_file_attrs(path, add=(_FILE_ATTRIBUTE_SYSTEM | _FILE_ATTRIBUTE_READONLY))
        _bind_folder_icon(path)
        _refresh_icon_cache()
        log("Folder icon created")
        # Restore any pre-wipe InfoTip (only the --force path wipes). If OMDb
        # later returns a plot, the set_folder_tooltip call in _process
        # overwrites this with the richer tooltip.
        if preserved_tip:
            set_folder_tooltip(path, preserved_tip)
    except Exception as e:
        log_err(f"Folder icon creation failed: {e}")

# ==========================
# .lnk helper
# ==========================
def _write_lnk(path, target, name):
    if os.path.exists(path):
        if FORCE_REGENERATE_SHORTCUTS or FORCE_REBUILD:
            if DRY_RUN:
                log(f"[DRY RUN] Would regenerate shortcut: {os.path.basename(path)}")
                return
            try:
                os.remove(path)
                log(f"Regenerating: {os.path.basename(path)}")
            except Exception as e:
                log_err(f"Could not remove existing {path} for regeneration: {e}")
                return
        else:
            # Defensive: clear HIDDEN so shortcuts stay visible across re-runs.
            # (Legacy runs that used Creator.exe -h recursively hid every
            # non-video file, including .lnk in Links/; the native icon path
            # only hides folder.jpg/folder.ico, but old state may linger.)
            _set_file_attrs(path, remove=_FILE_ATTRIBUTE_HIDDEN)
            log_debug(f"Already exists: {os.path.basename(path)}")
            return
    if not HAS_WIN32COM:
        log_err("win32com is not available; skipping .lnk creation.")
        return
    if DRY_RUN:
        log(f"[DRY RUN] Would create shortcut: {os.path.basename(path)} -> {target}")
        return
    # COM needs to be initialized per thread. Safe to call repeatedly —
    # returns S_FALSE when already initialized.
    com_initialized = False
    try:
        pythoncom.CoInitialize()
        com_initialized = True
    except Exception:
        pass
    try:
        shell = win32com.client.Dispatch("WScript.Shell")
        shortcut = shell.CreateShortcut(path)
        if str(target).lower().startswith("http"):
            windir = os.environ.get("WINDIR", r"C:\Windows")
            if name == "Twitter":
                shortcut.TargetPath = os.path.join(windir, "System32", "rundll32.exe")
                shortcut.Arguments = f'url.dll,FileProtocolHandler "{target}"'
            else:
                shortcut.TargetPath = os.path.join(windir, "explorer.exe")
                shortcut.Arguments = f'"{target}"'
            shortcut.WorkingDirectory = os.path.dirname(path)
        else:
            shortcut.TargetPath = target
            shortcut.WorkingDirectory = os.path.dirname(target)
        icon_path = os.path.join(ICONS_DIR, f"{name}.ico")
        if os.path.exists(icon_path):
            shortcut.IconLocation = f"{icon_path},0"
        shortcut.Save()
        _set_file_attrs(path, remove=_FILE_ATTRIBUTE_HIDDEN)
        log(f"Shortcut: {os.path.basename(path)}")
    except Exception as e:
        log_err(f"Failed creating {name} shortcut: {e}")
    finally:
        if com_initialized:
            try:
                pythoncom.CoUninitialize()
            except Exception:
                pass

# ==========================
# Shortcuts creator
# ==========================
def _series_wide_alt_titles(series):
    """Extract a Sonarr series' *series-wide* alternate titles for the Twitter
    search — the romaji original ("Sousou no Frieren") plus any localized names.

    Sonarr's `alternateTitles` is primarily a scene-matching aid: most entries
    are per-season scene names (e.g. "Boku no Hero Academia S4") pinned via a
    positive `sceneSeasonNumber`/`seasonNumber`. We keep only the series-wide
    entries (both numbers absent or -1), which is what Sonarr's UI shows as
    "Alternate Titles". The main title is excluded; results are deduped
    case-insensitively with order preserved."""
    if not series:
        return []
    main = (series.get("title") or "").strip().lower()
    out, seen = [], set()
    for a in (series.get("alternateTitles") or []):
        sn = a.get("seasonNumber")
        ssn = a.get("sceneSeasonNumber")
        if sn not in (None, -1) or ssn not in (None, -1):
            continue  # pinned to a specific season → scene name, not a real alt
        t = (a.get("title") or "").strip()
        k = t.lower()
        if not t or k == main or k in seen:
            continue
        seen.add(k)
        out.append(t)
    return out

def _fetch_sonarr_alt_titles(series_id):
    """Fetch a Sonarr series by id and return its series-wide alternate titles.
    Best-effort — returns [] on missing id or any error (the Twitter shortcut
    then falls back to the MAL romaji, or the English title alone)."""
    if not series_id:
        return []
    try:
        r = http().get(f"{SONARR_API_URL}/api/v3/series/{int(series_id)}",
                       headers={"X-Api-Key": SONARR_API_KEY}, timeout=10)
        if r.status_code != 200:
            return []
        return _series_wide_alt_titles(r.json() or {})
    except Exception as e:
        log_debug(f"Sonarr alt-title fetch failed for {series_id}: {_redact(e)}")
        return []

# IMDb (and occasionally Sonarr, e.g. Orb's "Chi Chikyû no Undô ni Tsuite")
# romanize Japanese long vowels with circumflexes (â ê î ô û); anime fans type
# the plain wapuro form. Expand so the Twitter search uses e.g. "Sousou no
# Furiiren" / "Koukaku Kidoutai", never "Sôsô no Furîren" / "Kôkaku Kidôtai".
_CIRCUMFLEX_EXPANSION = {
    ord('â'): 'aa', ord('î'): 'ii', ord('û'): 'uu', ord('ê'): 'ei', ord('ô'): 'ou',
    ord('Â'): 'Aa', ord('Î'): 'Ii', ord('Û'): 'Uu', ord('Ê'): 'Ei', ord('Ô'): 'Ou',
}

def _normalize_romaji(s):
    """Expand circumflex long-vowel romanization to the plain wapuro form."""
    return s.translate(_CIRCUMFLEX_EXPANSION) if s else s

def _anime_alt_titles(sonarr_alts, imdb_id):
    """Original/alternate titles for the anime Twitter search, in priority order:
    Sonarr's series-wide alternate titles (the clean wapuro romanization) when it
    has any; otherwise IMDb's "Original title" (covers Sonarr's ~35% misses).
    IMDb is a fallback, not a union — when Sonarr already carries the title we
    don't also add IMDb's circumflex-romanized variant. Deduped
    case-insensitively; MAL stays a last-resort in create_shortcuts."""
    alts = [t.strip() for t in (sonarr_alts or []) if (t or "").strip()]
    if not alts:
        imdb_orig = (get_imdb_original_title(imdb_id) or "").strip()
        if imdb_orig:
            alts = [imdb_orig]
    out, seen = [], set()
    for t in alts:
        k = t.lower()
        if k not in seen:
            seen.add(k)
            out.append(t)
    return out


def _tracker_query(title, year=None):
    clean_title = re.sub(r'\s*\(\d{4}\)$', '', title or '').strip()
    return " ".join(part for part in (clean_title, str(year or "").strip()) if part)


def get_trakt_web_url(service, external_id, title, year=None):
    """Resolve a TVDB/TMDB id to an exact Trakt page; fall back to search."""
    query = quote(_tracker_query(title, year))
    fallback = f"https://app.trakt.tv/search?query={query}"
    if not (TRAKT_CLIENT_ID and external_id):
        return fallback
    id_source = "tvdb" if service == "sonarr" else "tmdb"
    media_type = "show" if service == "sonarr" else "movie"
    try:
        r = http().get(
            f"https://api.trakt.tv/search/{id_source}/{quote(str(external_id), safe='')}",
            params={"type": media_type},
            headers={"trakt-api-version": "2", "trakt-api-key": TRAKT_CLIENT_ID},
            timeout=15,
        )
        if r.status_code == 200:
            for result in r.json() or []:
                item = result.get(media_type) or {}
                slug = (item.get("ids") or {}).get("slug")
                if slug:
                    section = "shows" if media_type == "show" else "movies"
                    return f"https://app.trakt.tv/{section}/{quote(str(slug), safe='-')}"
        log_debug(f"Trakt direct-link lookup returned {r.status_code} for {title!r}; using search")
    except Exception as e:
        log_debug(f"Trakt direct-link lookup failed for {title!r}: {_redact(e)}; using search")
    return fallback


def get_simkl_web_url(service, external_id, title, year=None, is_anime=False):
    """Resolve a TVDB/TMDB id to an exact Simkl page; fall back to search."""
    simkl_type = "anime" if is_anime else ("movies" if service == "radarr" else "tv")
    query = quote(_tracker_query(title, year))
    fallback = f"https://simkl.com/search/?type={simkl_type}&q={query}"
    if not (SIMKL_CLIENT_ID and external_id):
        return fallback
    id_source = "tvdb" if service == "sonarr" else "tmdb"
    try:
        r = http().get(
            "https://api.simkl.com/search/id",
            params={id_source: str(external_id), "client_id": SIMKL_CLIENT_ID},
            headers={"simkl-api-key": SIMKL_CLIENT_ID},
            timeout=15,
        )
        if r.status_code == 200:
            preferred = "anime" if is_anime else ("movie" if service == "radarr" else "show")
            results = r.json() or []
            results.sort(key=lambda item: 0 if str(item.get("type") or "").lower() == preferred else 1)
            for result in results:
                simkl_id = (result.get("ids") or {}).get("simkl")
                if not simkl_id:
                    continue
                result_type = str(result.get("type") or preferred).lower()
                section = "anime" if result_type == "anime" else ("movies" if result_type == "movie" else "tv")
                return f"https://simkl.com/{section}/{quote(str(simkl_id), safe='')}/"
        log_debug(f"Simkl direct-link lookup returned {r.status_code} for {title!r}; using search")
    except Exception as e:
        log_debug(f"Simkl direct-link lookup failed for {title!r}: {_redact(e)}; using search")
    return fallback

def create_shortcuts(service, folder_path, imdb_id, tmdb_or_tvdb_id, title, is_korean=False, is_anime=False, year=None, alt_titles=None):
    if not ENABLE_CREATE_SHORTCUTS:
        return

    links_dir = folder_path
    if ENABLE_GROUPED_LINKS_FOLDER:
        links_dir = os.path.join(folder_path, "Links")
        if not DRY_RUN:
            try:
                os.makedirs(links_dir, exist_ok=True)
            except Exception as e:
                log_err(f"Could not create Links folder: {e}")
                links_dir = folder_path

    # Force-regenerate: wipe existing .lnk and .vbs files so they're rebuilt
    # with current URL formats, icons, etc.
    if (FORCE_REGENERATE_SHORTCUTS or FORCE_REBUILD) and os.path.isdir(links_dir):
        wipeable = [fname for fname in os.listdir(links_dir)
                    if fname.lower().endswith(('.lnk', '.vbs'))]
        if DRY_RUN:
            log(f"[DRY RUN] Would wipe {len(wipeable)} existing shortcut(s) in Links/")
        else:
            for fname in wipeable:
                try:
                    os.remove(os.path.join(links_dir, fname))
                except Exception as e:
                    log_err(f"Could not remove {fname} for regeneration: {e}")
            log("Regenerating all shortcuts in Links folder")

    # One-time migration for existing folders: TV Time shut down in July 2026.
    # Remove its dead shortcut even during a normal idempotent post-import run.
    retired_tvtime = os.path.join(links_dir, "TVTime.lnk")
    if os.path.exists(retired_tvtime):
        if DRY_RUN:
            log("[DRY RUN] Would remove retired shortcut: TVTime.lnk")
        else:
            try:
                os.remove(retired_tvtime)
                log("Removed retired shortcut: TVTime.lnk")
            except OSError as e:
                log_err(f"Could not remove retired TVTime.lnk: {e}")

    def make_link(name, url_or_path):
        _write_lnk(os.path.join(links_dir, f"{name}.lnk"), url_or_path, name)

    def needs_refresh(name):
        return (FORCE_REGENERATE_SHORTCUTS or FORCE_REBUILD
                or not os.path.exists(os.path.join(links_dir, f"{name}.lnk")))

    if imdb_id and ENABLE_SHORTCUT_IMDB:
        make_link("IMDb", f"https://www.imdb.com/title/{imdb_id}/")

    if imdb_id and ENABLE_SHORTCUT_PARENTAL:
        make_link("Parents guide", f"https://www.imdb.com/title/{imdb_id}/parentalguide/#nudity")

    if ENABLE_SHORTCUT_TWITTER and title:
        try:
            # Titles to search for: the primary (English/folder) title, plus the
            # original/alternate titles for anime — e.g. "Yomi no Tsugai" — so the
            # search also catches tweets that reference the show by its original
            # name. For anime, `alt_titles` holds Sonarr's series-wide alternate
            # titles (already fetched, works offline); when Sonarr has none, fall
            # back to the MAL romaji title cached during the rating lookup.
            extra_titles = list(alt_titles or [])
            if is_anime and not extra_titles:
                orig = _mal_title_cache.get(_provider_cache_key(title, year))
                if orig:
                    extra_titles.append(orig)
            search_titles = [title, *extra_titles]

            # For each title build a hashtag (Twitter allows non-ASCII hashtags —
            # keep Unicode letters, drop the year and separators) and an
            # exact-phrase term. Dedup so an original title identical to the
            # English one — or a repeat — doesn't double up the query.
            parts = []
            seen = set()
            for t in search_titles:
                clean_title = re.sub(r'\s*\(\d{4}\)$', '', t).strip()
                # Expand circumflex long-vowel romanization from any source
                # (IMDb, or the odd Sonarr entry) to the plain wapuro form.
                clean_title = _normalize_romaji(clean_title)
                if not clean_title:
                    continue
                hashtag_tag = ''.join(ch for ch in clean_title if ch.isalpha())
                for term in (f"#{hashtag_tag}" if hashtag_tag else None, f'"{clean_title}"'):
                    if term and term not in seen:
                        seen.add(term)
                        parts.append(term)

            if parts:
                # One-time migration: old versions used a Twitter.vbs wrapper to
                # open two tabs. Delete it + the stale .lnk so the next create
                # points at the new single-URL format.
                old_vbs = os.path.join(links_dir, "Twitter.vbs")
                old_lnk = os.path.join(links_dir, "Twitter.lnk")
                if os.path.exists(old_vbs):
                    for p in (old_vbs, old_lnk):
                        try: os.remove(p)
                        except Exception: pass

                # Single URL uses Twitter's OR operator to combine every
                # hashtag + exact-phrase term, filtered to SEARCH_LANGUAGE. The
                # OR clause is parenthesized so `lang:` applies to the whole
                # alternation, not just the last term.
                def _build_query(terms):
                    oc = f"({' OR '.join(terms)})" if len(terms) > 1 else terms[0]
                    return quote(f"{oc} lang:{SEARCH_LANGUAGE}")

                # Cap the encoded query before WScript.Shell's ~1023-char
                # Arguments limit can sever the closing paren + lang filter.
                # CJK titles URL-encode to 9 chars each, so an alias-rich anime
                # can blow past it — drop trailing alt-title terms until it fits,
                # always keeping the primary title's terms (they come first).
                dropped = 0
                while len(parts) > 1 and len(_build_query(parts)) > _TWITTER_QUERY_MAX:
                    parts.pop()
                    dropped += 1
                if dropped:
                    log_warn(f"Twitter query too long for {title!r}; dropped "
                             f"{dropped} trailing alt-title term(s) to fit the URL limit")
                twitter_query = _build_query(parts)
                make_link("Twitter", f"https://x.com/search?q={twitter_query}")
        except Exception as e:
            log_err(f"Failed creating Twitter shortcut: {e}")

    if service == "radarr":
        tmdb_id = tmdb_or_tvdb_id
        if tmdb_id and ENABLE_SHORTCUT_LETTERBOXD:
            make_link("Letterboxd", f"https://letterboxd.com/tmdb/{tmdb_id}/")

    # TV Time shut down in July 2026. Resolve exact Trakt/Simkl pages through
    # their public APIs when client IDs are configured; search remains the safe
    # fallback for missing titles, missing credentials, or provider outages.
    if title:
        if ENABLE_SHORTCUT_TRAKT and needs_refresh("Trakt"):
            make_link("Trakt", get_trakt_web_url(service, tmdb_or_tvdb_id, title, year))
        if ENABLE_SHORTCUT_SIMKL and needs_refresh("Simkl"):
            make_link("Simkl", get_simkl_web_url(
                service, tmdb_or_tvdb_id, title, year, is_anime=is_anime))

    # MyDramaList shortcut (Korean titles only) — applies to both Sonarr and Radarr.
    # Use the direct show-page URL if get_mdl_rating cached one, else fall back to search.
    if is_korean and ENABLE_SHORTCUT_MYDRAMALIST and title:
        direct = _mdl_url_cache.get(_provider_cache_key(title, year))
        if direct:
            make_link("MyDramaList", direct)
        else:
            clean_title = re.sub(r'\s*\(\d{4}\)$', '', title).strip()
            mdl_query = quote(clean_title)
            # co=3 restricts advanced search to Korea
            make_link("MyDramaList", f"https://mydramalist.com/search?adv=titles&co=3&q={mdl_query}")

    # MyAnimeList shortcut (anime only) — direct show page if cached, else search
    if is_anime and ENABLE_SHORTCUT_MYANIMELIST and title:
        direct = _mal_url_cache.get(_provider_cache_key(title, year))
        if direct:
            make_link("MyAnimeList", direct)
        else:
            clean_title = re.sub(r'\s*\(\d{4}\)$', '', title).strip()
            mal_query = quote(clean_title)
            make_link("MyAnimeList", f"https://myanimelist.net/search/all?q={mal_query}&cat=all")

    # === Subtitle shortcut: Subtitle.vbs opens SubDL + Subsource + OpenSubtitles ===
    if ENABLE_SHORTCUT_SUBTITLES and imdb_id:
        try:
            content_type = "tv" if service == "sonarr" else "movie"
            # URLs go into a VBS literal — reject anything that could break out of
            # the double-quoted string or inject script (e.g., compromised upstream
            # API returning a URL with `"` or newline).
            subdl_url = get_subdl_web_url(imdb_id, content_type)
            if not _is_safe_url(subdl_url):
                subdl_url = f"https://subdl.com/search/{quote(imdb_id)}"
            opensub_url = get_opensubtitles_web_url(imdb_id, content_type)
            if not _is_safe_url(opensub_url):
                opensub_url = (f"https://www.opensubtitles.com/{SEARCH_LANGUAGE}/"
                               f"{SEARCH_LANGUAGE}/search-all/q-{quote(imdb_id)}")
            subsource_url = f"https://subsource.net/search?q={quote(imdb_id)}"

            vbs_path = os.path.join(links_dir, "Subtitle.vbs")
            lnk_path = os.path.join(links_dir, "Subtitle.lnk")

            # Rewrite if missing OR if the resolved URLs differ from on-disk
            # content. Catches drift when a SUBDL/OPENSUBTITLES key is added
            # later, or when upstream URL formats change.
            content = (
                'Set sh = CreateObject("WScript.Shell")\n'
                f'sh.Run "explorer.exe ""{subdl_url}""", 1, False\n'
                'WScript.Sleep 200\n'
                f'sh.Run "explorer.exe ""{subsource_url}""", 1, False\n'
                'WScript.Sleep 200\n'
                f'sh.Run "explorer.exe ""{opensub_url}""", 1, False\n'
            )
            existing = ""
            if os.path.exists(vbs_path):
                try:
                    with open(vbs_path, "r", encoding="utf-8") as fh:
                        existing = fh.read()
                except OSError:
                    pass
            if existing != content:
                if DRY_RUN:
                    log(f"[DRY RUN] Would write Subtitle.vbs opening SubDL/Subsource/OpenSubtitles")
                else:
                    # Clear hidden attribute so we can overwrite, write atomically,
                    # then re-apply the attribute.
                    _set_file_attrs(vbs_path, remove=_FILE_ATTRIBUTE_HIDDEN)
                    tmp_vbs = vbs_path + ".tmp"
                    with open(tmp_vbs, "w", encoding="utf-8") as f:
                        f.write(content)
                    os.replace(tmp_vbs, vbs_path)
                    _set_file_attrs(vbs_path, add=_FILE_ATTRIBUTE_HIDDEN)
            _write_lnk(lnk_path, vbs_path, "Subtitle")
        except Exception as e:
            log_err(f"Failed creating combined subtitle script/shortcut: {e}")

# ==========================
# Service Path Logic
# ==========================
# Per-process memo of full Sonarr/Radarr library responses, keyed by service.
# Populated lazily by get_object_by_path; reused so a sweep over N folders
# doesn't fetch the full library N times. Cleared between sweep runs would be
# wasteful (each main() invocation handles one command) so we don't reset.
_library_cache = {}

def get_object_by_path(service, path):
    """Look up a Sonarr series / Radarr movie by its on-disk path.

    The first call per service fetches the full library list and caches it
    for the lifetime of the process. Subsequent calls scan the cached list
    in memory — turns a sweep from O(folders × library_size) network into
    O(folders + library_size).
    """
    if service not in _library_cache:
        headers = {"X-Api-Key": RADARR_API_KEY if service == "radarr" else SONARR_API_KEY}
        url = (f"{RADARR_API_URL}/api/v3/movie" if service == "radarr"
               else f"{SONARR_API_URL}/api/v3/series")
        try:
            response = http().get(url, headers=headers, timeout=20)
            response.raise_for_status()
            _library_cache[service] = response.json() or []
        except Exception as e:
            log_err(f"{service.capitalize()} list error: {_redact(e)}")
            # Distinguish "service unreachable" from "folder not in library":
            # callers (esp. the sweep) must not treat an outage as a library of
            # unknown folders. Not cached, so a later call can still succeed.
            raise ServiceUnavailable(f"{service} library fetch failed: {e}") from e
    data = _library_cache[service]

    def _normalize(p):
        # Normalize path separators and case, drop trailing slash. Windows paths
        # are case-insensitive, and Sonarr/Radarr store forward-slash variants.
        return os.path.normpath(os.path.normcase((p or "").replace("/", "\\"))).rstrip("\\")

    needle = _normalize(path)
    for item in data:
        item_path = _normalize(item.get("path") or "")
        if item_path and item_path == needle:
            return item
    return None

def radarr_update_path_via_put(movie_id, new_path):
    """Return True if Radarr accepted the path change, False otherwise."""
    if DRY_RUN:
        log(f"[DRY RUN] Would update Radarr movie {movie_id} path -> {new_path}")
        return True
    headers = {"X-Api-Key": RADARR_API_KEY}
    try:
        get_url = f"{RADARR_API_URL}/api/v3/movie/{int(movie_id)}"
        r = http().get(get_url, headers=headers, timeout=20)
        if r.status_code != 200:
            log_err(f"Radarr GET /movie/{movie_id} returned {r.status_code}")
            return False
        movie = r.json() or {}
        movie["path"] = new_path

        put_url = f"{RADARR_API_URL}/api/v3/movie/{int(movie_id)}"
        r2 = http().put(put_url, headers=headers, json=movie, timeout=30)
        if r2.status_code in (200, 202):
            log(f"Updated Radarr movie {movie_id} path -> {new_path}")
            return True
        log_err(f"Radarr PUT /movie/{movie_id} returned {r2.status_code}")
        return False
    except Exception as e:
        log_err(f"Radarr path update error: {e}")
        return False

# Korean detection — tiny in-memory cache so repeated imports of the same
# series/movie don't hit the API each time. Persisted across a single run only.
_korean_cache = {}
_anime_cache = {}

def _language_from_env(prefix):
    """Check Sonarr/Radarr's OriginalLanguage env vars to skip the API call.
    Sonarr uses Sonarr_Series_OriginalLanguages (plural); Radarr uses
    Radarr_Movie_OriginalLanguage. We also accept the unprefixed forms our
    own sweep code uses. Returns lower-case language name or None."""
    if prefix == "Sonarr":
        candidates = ("Sonarr_OriginalLanguage", "Sonarr_OriginalLanguages",
                      "Sonarr_Series_OriginalLanguage", "Sonarr_Series_OriginalLanguages")
    else:
        candidates = ("Radarr_OriginalLanguage", "Radarr_OriginalLanguages",
                      "Radarr_Movie_OriginalLanguage")
    for key in candidates:
        val = os.environ.get(key, "").strip()
        if val:
            return val.lower()
    return None

def is_korean_radarr_movie(movie_id, force_api=False):
    """Return True if the Radarr movie's original language is Korean.
    Tries env var first; falls back to Radarr API (cached per-run).
    Set force_api=True to skip the env-var short-circuit — used as a tiebreaker
    when the folder name already says [MDL] but env vars disagree."""
    if not force_api:
        env_lang = _language_from_env("Radarr")
        if env_lang is not None:
            return "korean" in env_lang
    if not movie_id:
        return False
    cache_key = f"radarr:{movie_id}"
    if cache_key in _korean_cache:
        return _korean_cache[cache_key]
    headers = {"X-Api-Key": RADARR_API_KEY}
    try:
        url = f"{RADARR_API_URL}/api/v3/movie/{int(movie_id)}"
        r = http().get(url, headers=headers, timeout=15)
        if r.status_code != 200:
            result = False
        else:
            movie = r.json() or {}
            lang = (movie.get("originalLanguage") or {}).get("name", "") or ""
            result = lang.strip().lower() == "korean"
    except Exception as e:
        log_err(f"Radarr Korean detection error: {e}")
        result = False
    _korean_cache[cache_key] = result
    return result

def is_korean_sonarr_series(series_id, force_api=False):
    """Return True if the Sonarr series' original language is Korean.
    Tries env var first; falls back to Sonarr API (cached per-run).
    Set force_api=True to skip the env-var short-circuit — used as a tiebreaker
    when the folder name already says [MDL] but env vars disagree."""
    if not force_api:
        env_lang = _language_from_env("Sonarr")
        if env_lang is not None:
            return "korean" in env_lang
    if not series_id:
        return False
    cache_key = f"sonarr:{series_id}"
    if cache_key in _korean_cache:
        return _korean_cache[cache_key]
    headers = {"X-Api-Key": SONARR_API_KEY}
    try:
        url = f"{SONARR_API_URL}/api/v3/series/{int(series_id)}"
        r = http().get(url, headers=headers, timeout=15)
        if r.status_code != 200:
            result = False
        else:
            series = r.json() or {}
            lang = (series.get("originalLanguage") or {}).get("name", "") or ""
            result = lang.strip().lower() == "korean"
    except Exception as e:
        log_err(f"Korean detection error: {e}")
        result = False
    _korean_cache[cache_key] = result
    return result

def is_anime_sonarr_series(series_id, path=None, force_api=False):
    """Return True if this is an anime. Checks, in order:
       1. Sonarr_Series_Type env var (== 'anime')
       2. Path contains an '\\anime\\' segment (case-insensitive, user convention)
       3. Sonarr API seriesType == 'anime'
    Set force_api=True to skip the env-var and path-heuristic short-circuits —
    used as a tiebreaker when the folder name says [MAL] but detection disagrees.
    """
    if not force_api:
        # 1. Env var from Sonarr hook
        stype = os.environ.get("Sonarr_Series_Type", "").strip().lower()
        if stype:
            return stype == "anime"
        # 2. Path-based heuristic (case-insensitive; Windows paths usually are)
        if path and (os.sep + "anime" + os.sep) in (path + os.sep).lower():
            return True
    # 3. API lookup with cache
    if not series_id:
        return False
    cache_key = f"sonarr:{series_id}"
    if cache_key in _anime_cache:
        return _anime_cache[cache_key]
    headers = {"X-Api-Key": SONARR_API_KEY}
    try:
        url = f"{SONARR_API_URL}/api/v3/series/{int(series_id)}"
        r = http().get(url, headers=headers, timeout=15)
        if r.status_code != 200:
            result = False
        else:
            series = r.json() or {}
            result = (series.get("seriesType", "") or "").strip().lower() == "anime"
    except Exception as e:
        log_err(f"Anime detection error: {e}")
        result = False
    _anime_cache[cache_key] = result
    return result

def is_anime_radarr_movie(movie_id, path=None, force_api=False):
    """Return True if this is an anime movie. Checks:
       1. Path contains an '\\anime\\' segment (case-insensitive)
       2. Radarr API: genres include 'Animation' AND originalLanguage == Japanese
    Set force_api=True to skip the path-heuristic short-circuit — used as a
    tiebreaker when the folder name says [MAL] but the path doesn't hint at anime.
    """
    if not force_api:
        if path and (os.sep + "anime" + os.sep) in (path + os.sep).lower():
            return True
    if not movie_id:
        return False
    cache_key = f"radarr:{movie_id}"
    if cache_key in _anime_cache:
        return _anime_cache[cache_key]
    headers = {"X-Api-Key": RADARR_API_KEY}
    try:
        url = f"{RADARR_API_URL}/api/v3/movie/{int(movie_id)}"
        r = http().get(url, headers=headers, timeout=15)
        if r.status_code != 200:
            result = False
        else:
            movie = r.json() or {}
            genres = [g.lower() for g in (movie.get("genres") or [])]
            lang = (movie.get("originalLanguage") or {}).get("name", "").lower()
            result = "animation" in genres and lang == "japanese"
    except Exception as e:
        log_err(f"Anime detection error: {e}")
        result = False
    _anime_cache[cache_key] = result
    return result

def sonarr_update_path_via_put(series_id, new_path):
    """Return True if Sonarr accepted the path change, False otherwise."""
    if DRY_RUN:
        log(f"[DRY RUN] Would update Sonarr series {series_id} path -> {new_path}")
        return True
    headers = {"X-Api-Key": SONARR_API_KEY}
    try:
        get_url = f"{SONARR_API_URL}/api/v3/series/{int(series_id)}"
        r = http().get(get_url, headers=headers, timeout=20)
        if r.status_code != 200:
            log_err(f"Sonarr GET /series/{series_id} returned {r.status_code}")
            return False
        series = r.json() or {}
        series["path"] = new_path

        put_url = f"{SONARR_API_URL}/api/v3/series/{int(series_id)}"
        r2 = http().put(put_url, headers=headers, json=series, timeout=30)
        if r2.status_code in (200, 202):
            log(f"Updated Sonarr series {series_id} path -> {new_path}")
            return True
        log_err(f"Sonarr PUT /series/{series_id} returned {r2.status_code}")
        return False
    except Exception as e:
        log_err(f"Sonarr path update error: {e}")
        return False

# ==========================
# Sonarr / Radarr workers
# ==========================
# Per-service config: env-var names + detection/update callbacks.
_SERVICE_ADAPTERS = {
    "sonarr": {
        "label":        "Sonarr",
        "id_env":       "Sonarr_Series_Id",
        "imdb_env":     "Sonarr_Series_ImdbId",
        "other_id_env": "Sonarr_Series_TvdbId",
        "title_env":    "Sonarr_Series_Title",
        "year_env":     "Sonarr_Series_Year",
        "is_anime":     lambda obj_id, p, force_api=False: is_anime_sonarr_series(obj_id, p, force_api=force_api),
        "is_korean":    lambda obj_id, force_api=False: is_korean_sonarr_series(obj_id, force_api=force_api),
        "update_path":  lambda obj_id, np: sonarr_update_path_via_put(int(obj_id), np),
    },
    "radarr": {
        "label":        "Radarr",
        "id_env":       "Radarr_Movie_Id",
        "imdb_env":     "Radarr_Movie_ImdbId",
        "other_id_env": "Radarr_Movie_TmdbId",
        "title_env":    "Radarr_Movie_Title",
        "year_env":     "Radarr_Movie_Year",
        "is_anime":     lambda obj_id, p, force_api=False: is_anime_radarr_movie(obj_id, p, force_api=force_api),
        "is_korean":    lambda obj_id, force_api=False: is_korean_radarr_movie(obj_id, force_api=force_api),
        "update_path":  lambda obj_id, np: radarr_update_path_via_put(int(obj_id), np),
    },
}

def _apply_content_class_tiebreaker(service, obj_id, path, is_anime, is_korean,
                                     need_anime, need_korean):
    """When the folder name already carries [MAL X.X] / [MDL X.X] but env-var
    detection said otherwise, consult the service API directly. Sonarr/Radarr
    occasionally send stale language env vars mid-metadata-refresh; without
    this guard, a Korean drama or anime gets silently demoted just because
    the webhook passed an outdated value. Only checked when there's prior
    evidence (the existing suffix) that demotion would be wrong, so it costs
    no extra API call on first-time imports.
    Returns possibly-updated (is_anime, is_korean)."""
    cfg = _SERVICE_ADAPTERS[service]
    basename = os.path.basename(path)
    if not is_anime and need_anime and " [MAL " in basename:
        if cfg["is_anime"](obj_id, path, force_api=True):
            log_warn(f"Detection said non-anime for {basename!r} but folder is [MAL ...] "
                     "and service API confirms anime — preserving anime classification")
            is_anime = True
            is_korean = False  # anime takes priority
    if not is_korean and not is_anime and need_korean and " [MDL " in basename:
        if cfg["is_korean"](obj_id, force_api=True):
            log_warn(f"Detection said non-Korean for {basename!r} but folder is [MDL ...] "
                     "and service API confirms Korean — preserving Korean classification")
            is_korean = True
    return is_anime, is_korean

def _process(service, path, force_refresh=False):
    """Shared post-import flow for Sonarr/Radarr."""
    cfg = _SERVICE_ADAPTERS[service]
    imdb     = os.environ.get(cfg["imdb_env"])
    other_id = os.environ.get(cfg["other_id_env"])
    title    = os.environ.get(cfg["title_env"], "")
    env_obj_id = os.environ.get(cfg["id_env"])

    # Sweep freshness cache key: prefer the IMDb id, but fall back to
    # service+id so anime/K-drama titles that lack an IMDb id are still cached
    # and skipped on the next sweep (otherwise they re-hit MAL/kuryana nightly).
    rating_key = imdb or (f"{service}:{env_obj_id}" if env_obj_id else "")

    # Sweep mode: skip if rating was checked recently AND the folder still
    # has a rating suffix. If the suffix is missing (no rating yet, or user
    # stripped it manually), re-check regardless of cache age. --force-refresh
    # bypasses the freshness check entirely.
    if (RATING_ONLY and rating_key and not force_refresh
            and _has_rating_suffix(os.path.basename(path))
            and _rating_cache_is_fresh(rating_key)):
        # Skip the expensive, networked rating re-fetch — but still sync the
        # cheap, offline date-sort stamp from the current suffix. Otherwise a
        # folder rated before it was ever date-stamped stays unstamped until its
        # cache expires (up to the TTL), leaving it mis-sorted in Explorer.
        # Idempotent: re-writes the same date when it's already correct.
        if ENABLE_RATING_DATE_SORT and not DRY_RUN:
            r = _parse_rating_value(os.path.basename(path))
            if r is not None:
                _set_creation_time(path, _rating_to_datetime(r))
        log_debug(f"Cache fresh, skipping {title or path}")
        return

    log(f"{cfg['label']} post-import: {title or path}")

    obj_id = env_obj_id
    if not obj_id:
        try:
            obj_pre = get_object_by_path(service, path)
        except ServiceUnavailable as e:
            log_err(f"{cfg['label']} lookup failed: {_redact(e)}")
            obj_pre = None
        obj_id = (obj_pre or {}).get("id")

    lock_key = f"{service}_{obj_id or re.sub(r'\\W+', '_', title or 'unknown')}"
    with _fs_lock(lock_key) as lock_acquired:
        if not lock_acquired:
            # Another process is already handling this series/movie. Skip
            # rather than racing — every operation here is idempotent, but
            # concurrent rename + API-update can fight each other.
            log(f"Skipping (lock held by another process): {title or path}")
            return
        # Detect content class once — used for rating dispatch + shortcut selection
        need_korean = ENABLE_MDL_RATING or ENABLE_SHORTCUT_MYDRAMALIST
        need_anime  = ENABLE_MAL_RATING or ENABLE_SHORTCUT_MYANIMELIST
        is_anime    = cfg["is_anime"](obj_id, path) if need_anime else False
        # Anime and Korean are mutually exclusive in practice; anime takes priority
        is_korean   = (not is_anime) and need_korean and cfg["is_korean"](obj_id)
        is_anime, is_korean = _apply_content_class_tiebreaker(
            service, obj_id, path, is_anime, is_korean, need_anime, need_korean)

        # Year from service env var (preferred) or parse from title
        year = os.environ.get(cfg["year_env"]) or ""
        if not year:
            m = re.search(r'\((\d{4})\)\s*$', title or '')
            year = m.group(1) if m else ""

        provider_failed = False
        try:
            rating, source = get_rating_for_title(imdb, title, year, is_korean=is_korean,
                                                  is_anime=is_anime, service=service, other_id=other_id)
        except ProviderUnavailable as e:
            # Provider (MAL/MDL) is having a transient outage. Keep the
            # folder's existing rating — DON'T fall back to IMDb, which
            # would silently rebrand an anime as IMDb and rename the folder.
            log(f"Rating provider unavailable for {title or path}: {e}; keeping existing rating")
            if RATING_ONLY:
                return
            rating, source = "N/A", "IMDb"  # skips rename + cache below
            provider_failed = True          # also skips tooltip rewrite below
        target_suffix = f" [{source} {rating}]"

        # Only mark the rating "checked" in the cache once it actually commits
        # to disk (and the service). A rolled-back or failed rename must NOT be
        # cached, or the next sweep would skip retrying the folder for the whole
        # TTL — silently defeating the rollback's purpose.
        committed = (rating != "N/A")
        if rating != "N/A" and ENABLE_RENAME_FOLDER and not os.path.basename(path).endswith(target_suffix):
            new_path = rename_folder(path, rating, source)
            renamed = (os.path.abspath(new_path) != os.path.abspath(path)
                       and os.path.exists(new_path))
            # If rename_folder took the merge branch but couldn't finish (the
            # source folder still exists), a rollback's os.rename onto the
            # still-present old_path would fail — so skip the API-update/rollback
            # dance entirely and leave it for the next run.
            merge_incomplete = renamed and os.path.exists(path)
            if renamed and not merge_incomplete and ENABLE_UPDATE_SERVICE_PATH:
                rid = obj_id
                if not rid:
                    # _library_cache is keyed on PRE-rename paths, so look up the
                    # old path (still in `path`), not new_path.
                    try:
                        obj = get_object_by_path(service, path)
                    except ServiceUnavailable:
                        obj = None
                    rid = (obj or {}).get("id")
                api_ok = cfg["update_path"](rid, new_path) if rid else False
                if not api_ok:
                    committed = False
                    # Roll back so disk and service stay in sync
                    if rollback_rename(new_path, path):
                        new_path = path  # use old path for subsequent steps
            elif merge_incomplete:
                committed = False  # disk has both folders; retry next run
            elif not renamed and not DRY_RUN:
                committed = False  # rename didn't take effect; don't cache
            path = new_path

        # Remember when we last checked (only on a committed change) so the
        # next sweep can skip us.
        if rating != "N/A" and committed:
            _rating_cache_set(rating_key, rating, source)

        # Encode the rating into the folder's creation date so Explorer's
        # "Date created" column sorts the library by rating (see --stamp-dates).
        # Gated on `committed` (same as the cache) so it only re-stamps when the
        # rating actually lands on disk — a rolled-back rename keeps its old name
        # AND its old date, staying consistent. Runs in both sweep and webhook
        # modes; an NTFS rename preserves creation time, and the later
        # icon/shortcut/tooltip writes only touch the folder's *modified* time,
        # so the stamp set here survives until the rating next changes.
        if (ENABLE_RATING_DATE_SORT and committed and not DRY_RUN
                and rating not in ("N/A", "") and os.path.isdir(path)):
            try:
                _set_creation_time(path, _rating_to_datetime(rating))
            except (TypeError, ValueError):
                pass

        # Sweep mode stops here — webhook continues with icon/shortcuts/tooltip
        if RATING_ONLY:
            return

        if not os.path.isdir(path):
            log_err(f"Skipping post-rename steps: folder does not exist on disk ({path})")
            return
        if ENABLE_CREATE_FOLDER_ICON: create_folder_icon(path)
        if ENABLE_CREATE_SHORTCUTS:
            # For anime, feed the show's original/alternate titles into the
            # Twitter search: Sonarr's series-wide alternate titles (Sonarr series
            # only — Radarr's alternateTitles is an unusable TMDB locale dump) plus
            # IMDb's "Original title". MAL romaji stays a fallback inside
            # create_shortcuts for the rare title neither covers.
            alt_titles = None
            if is_anime and ENABLE_SHORTCUT_TWITTER:
                sonarr_alts = _fetch_sonarr_alt_titles(obj_id) if service == "sonarr" else []
                alt_titles = _anime_alt_titles(sonarr_alts, imdb)
            create_shortcuts(service, path, imdb, other_id, title,
                             is_korean=is_korean, is_anime=is_anime, year=year,
                             alt_titles=alt_titles)
        # Tooltip: "Plot... — [SOURCE X.X]" — shown on folder hover in Explorer.
        # Skip on provider outage: the existing tooltip (if any) likely has the
        # correct rating; rewriting it without the rating part would be a
        # downgrade until the next successful run restores it.
        if ENABLE_SET_TOOLTIP and not provider_failed:
            plot = get_omdb_plot(imdb) if imdb else ""
            if plot:
                # Single line — desktop.ini InfoTip doesn't support real newlines
                tip = f"{plot}  [{source} {rating}]" if rating != "N/A" else plot
                set_folder_tooltip(path, tip)

def process_sonarr(path, force_refresh=False):
    return _process("sonarr", path, force_refresh=force_refresh)

def process_radarr(path, force_refresh=False):
    return _process("radarr", path, force_refresh=force_refresh)

# ==========================
# --validate
# ==========================
def validate_config():
    """Run a config + connectivity health check. Returns 0 OK, 1 on issues."""
    issues = []
    checks = []

    def ok(msg): checks.append(("OK", msg))
    def fail(msg): checks.append(("FAIL", msg)); issues.append(msg)

    # Env / config
    for key in ("SONARR_API_KEY", "RADARR_API_KEY", "OMDB_API_KEY",
                "SUBDL_API_KEY", "OPENSUBTITLES_API_KEY"):
        if os.environ.get(key, ""):
            ok(f"env  {key} is set")
        else:
            fail(f"env  {key} is missing")

    # pywin32
    if HAS_WIN32COM:
        ok("module  pywin32 available")
    else:
        fail("module  pywin32 missing — shortcut creation will be skipped")

    # Pillow — builds folder.ico natively (replaces the old Creator.exe).
    if _pillow_available():
        import PIL
        ok(f"module  Pillow available ({PIL.__version__})")
    else:
        fail("module  Pillow missing — folder icons can't be built (pip install Pillow)")

    # Icons directory. Only check for icons we actually use as .lnk display
    # icons (SubDL.ico / Subsource.ico in the repo are legacy assets from when
    # those providers had their own .lnk — today they're only opened from
    # within Subtitle.vbs, which uses Subtitle.ico).
    expected_icons = ["IMDb", "Parents guide", "Twitter", "Trakt", "Simkl", "Letterboxd",
                       "Subtitle", "MyDramaList", "MyAnimeList"]
    missing_icons = [i for i in expected_icons if not os.path.isfile(os.path.join(ICONS_DIR, f"{i}.ico"))]
    if not missing_icons:
        ok(f"icons  all {len(expected_icons)} icon files present")
    else:
        fail(f"icons  missing: {', '.join(missing_icons)}")

    # Connectivity probes
    def probe(name, url, extra=None, expect_status=200):
        try:
            r = http().get(url, headers=extra or {}, timeout=10)
            if r.status_code == expect_status:
                ok(f"http  {name} reachable ({r.status_code})")
                return True
            fail(f"http  {name} returned {r.status_code}")
        except Exception as e:
            fail(f"http  {name} unreachable: {_redact(e)}")
        return False

    def probe_any(name, urls, extra=None, expect_status=200):
        """Pass if any URL responds. Used for providers with multiple mirrors."""
        last_err = None
        for url in urls:
            try:
                r = http().get(url, headers=extra or {}, timeout=10)
                if r.status_code == expect_status:
                    ok(f"http  {name} reachable ({r.status_code})")
                    return True
                last_err = f"returned {r.status_code}"
            except Exception as e:
                last_err = _redact(e)
        fail(f"http  {name} unreachable: {last_err}")
        return False

    probe("Sonarr", f"{SONARR_API_URL}/api/v3/system/status", {"X-Api-Key": SONARR_API_KEY})
    probe("Radarr", f"{RADARR_API_URL}/api/v3/system/status", {"X-Api-Key": RADARR_API_KEY})
    # IMDb GraphQL — live rating source (depends on x-imdb-client-name header).
    if get_imdb_rating_from_graphql("tt0111161") != "N/A":
        ok("http  IMDb GraphQL reachable")
    else:
        fail("http  IMDb GraphQL refused (ratings file + OMDb still available)")
    # IMDb ratings file — daily dataset, second tier.
    if get_imdb_rating_from_dataset("tt0111161") != "N/A":
        ok("http  IMDb ratings file available")
    else:
        fail("http  IMDb ratings file unavailable or missing a known title")
    # OMDb: status 200 isn't enough — bad API keys return 200 with
    # {"Response":"False","Error":"Invalid API key!"}.
    try:
        r = http().get(f"https://www.omdbapi.com/?apikey={OMDB_API_KEY}&i=tt0111161", timeout=10)
        if r.status_code != 200:
            fail(f"http  OMDb returned {r.status_code}")
        else:
            body = r.json() or {}
            if str(body.get("Response", "")).lower() == "true":
                ok("http  OMDb reachable (200)")
            else:
                fail(f"http  OMDb rejected request: {body.get('Error') or 'unknown error'}")
    except Exception as e:
        fail(f"http  OMDb unreachable: {_redact(e)}")
    # MyDramaList itself — primary MDL source; needs curl_cffi to pass Cloudflare.
    try:
        r = _mdl_get("https://mydramalist.com/search?q=reverse")
        if r is None:
            fail("module  curl_cffi missing — MDL ratings rely on kuryana alone (pip install curl_cffi)")
        elif r.status_code == 200:
            ok(f"http  MyDramaList reachable ({r.status_code})")
        else:
            fail(f"http  MyDramaList returned {r.status_code}")
    except Exception as e:
        fail(f"http  MyDramaList unreachable: {_redact(e)}")
    probe_any("Kuryana", [f"{u}/search/q/reverse" for u in KURYANA_BASE_URLS])
    if MAL_CLIENT_ID:
        probe("MAL API", f"{MAL_API_BASE_URL}/anime/52991?fields=mean",
              {"X-MAL-CLIENT-ID": MAL_CLIENT_ID})
    # AniList — keyless anime-score fallback (also the score source when
    # MAL_CLIENT_ID is unset). POST-only, so probe() can't cover it.
    try:
        if _anilist_media(5114)[0] is not None:
            ok("http  AniList reachable")
        else:
            fail("http  AniList unreachable or returned no score")
    except Exception as e:
        fail(f"http  AniList unreachable: {_redact(e)}")
    if SUBDL_API_KEY:
        probe("SubDL", f"https://api.subdl.com/api/v1/subtitles?api_key={SUBDL_API_KEY}&imdb_id=tt0111161&type=movie")
    if OPENSUBTITLES_API_KEY:
        probe("OpenSubtitles",
              "https://api.opensubtitles.com/api/v1/features?imdb_id=111161",
              {"Api-Key": OPENSUBTITLES_API_KEY, "User-Agent": "arr-finisher/1.0"})

    # Report
    print(f"\n=== arr_finisher {__version__} --validate ===\n")
    for status, msg in checks:
        icon = "OK " if status == "OK" else "FAIL"
        print(f"  [{icon}] {msg}")
    print(f"\n{len(checks) - len(issues)} passed, {len(issues)} failed")
    return 0 if not issues else 1

# ==========================
# --sweep
# ==========================
def _sweep_one(service, path, force_refresh=False):
    """Populate env vars from service API and invoke process_<service>(path).

    Propagates ServiceUnavailable from get_object_by_path so the caller can
    tell a down service apart from a folder that simply isn't in the library."""
    obj = get_object_by_path(service, path)
    if not obj:
        return False  # service doesn't know about this folder

    # Env-var stuffing lets us reuse process_sonarr/process_radarr without refactoring.
    saved = {}
    def set_env(k, v):
        saved[k] = os.environ.get(k)
        os.environ[k] = str(v) if v is not None else ""

    try:
        if service == "sonarr":
            lang = (obj.get("originalLanguage") or {}).get("name", "")
            set_env("Sonarr_Series_Id", obj.get("id"))
            set_env("Sonarr_Series_ImdbId", obj.get("imdbId") or "")
            set_env("Sonarr_Series_TvdbId", obj.get("tvdbId") or "")
            set_env("Sonarr_Series_Title", obj.get("title") or "")
            set_env("Sonarr_Series_Year", obj.get("year") or "")
            set_env("Sonarr_OriginalLanguage", lang)
            set_env("Sonarr_Series_Type", obj.get("seriesType") or "")
            process_sonarr(path, force_refresh=force_refresh)
        else:
            lang = (obj.get("originalLanguage") or {}).get("name", "")
            set_env("Radarr_Movie_Id", obj.get("id"))
            set_env("Radarr_Movie_ImdbId", obj.get("imdbId") or "")
            set_env("Radarr_Movie_TmdbId", obj.get("tmdbId") or "")
            set_env("Radarr_Movie_Title", obj.get("title") or "")
            set_env("Radarr_Movie_Year", obj.get("year") or "")
            set_env("Radarr_Movie_OriginalLanguage", lang)
            process_radarr(path, force_refresh=force_refresh)
        return True
    finally:
        for k, v in saved.items():
            if v is None:
                os.environ.pop(k, None)
            else:
                os.environ[k] = v

def _parse_roots_arg(values):
    """Parse a list of 'path:service' strings into [(path, service), ...].
    Uses rsplit so Windows drive letters in paths (e.g. 'D:\\TV Shows:sonarr')
    are handled correctly."""
    out = []
    for raw in values:
        parts = raw.rsplit(":", 1)
        if len(parts) != 2:
            raise ValueError(f"--roots entry must be 'path:service', got {raw!r}")
        p, s = parts[0].strip(), parts[1].strip().lower()
        if s not in ("sonarr", "radarr"):
            raise ValueError(f"--roots service must be sonarr or radarr, got {s!r}")
        out.append((p, s))
    return out

# No hardcoded fallback — too easy to ship the original author's drive layout.
# When neither --roots, ARR_FINISHER_SWEEP_ROOTS, nor service auto-discovery
# yields anything, the sweep refuses to run and tells the user to configure.
# Kept as a public, documented constant for external importers.
DEFAULT_SWEEP_ROOTS = []

def _discover_sweep_roots():
    """Query Sonarr and Radarr for their configured root folders, returning
    [(path, service), ...]. Returns [] if neither service is configured or
    reachable. Short timeout so a single down service doesn't stall sweep."""
    out = []
    for service, base, key in (("sonarr", SONARR_API_URL, SONARR_API_KEY),
                               ("radarr", RADARR_API_URL, RADARR_API_KEY)):
        if not key:
            continue
        try:
            r = http().get(f"{base}/api/v3/rootfolder",
                           headers={"X-Api-Key": key}, timeout=5)
            if r.status_code != 200:
                continue
            for entry in (r.json() or []):
                p = entry.get("path") or ""
                if p:
                    out.append((os.path.normpath(p), service))
        except Exception as e:
            log_debug(f"{service} root discovery failed: {_redact(e)}")
    return out

def _default_sweep_roots():
    """Decide which sweep roots to walk. Precedence:
      1. ARR_FINISHER_SWEEP_ROOTS env var (pipe-separated path:service pairs).
      2. Auto-discovery from Sonarr/Radarr /api/v3/rootfolder.
      3. Empty list — caller will refuse to sweep with a clear error.
    """
    env_val = os.environ.get("ARR_FINISHER_SWEEP_ROOTS", "").strip()
    if env_val:
        try:
            return _parse_roots_arg([s for s in env_val.split("|") if s.strip()])
        except ValueError as e:
            log_err(f"Bad ARR_FINISHER_SWEEP_ROOTS: {e}; trying auto-discovery")
    discovered = _discover_sweep_roots()
    if discovered:
        log(f"Auto-discovered sweep roots from services: {discovered}")
        return discovered
    return []

class _EventCounter(logging.Handler):
    """Counts log records matching known event patterns. Used for sweep summary."""
    PATTERNS = {
        "renamed":         re.compile(r"^Renamed "),
        "api_updated":     re.compile(r"^Updated (?:Sonarr|Radarr) "),
        "shortcut_new":    re.compile(r"^Shortcut: "),
        "tooltip":         re.compile(r"^Tooltip set on "),
        "rollbacks":       re.compile(r"^Rolled back disk rename"),
        "mal_rejected":    re.compile(r"^MAL match rejected"),
        "mdl_rejected":    re.compile(r"^MDL match rejected"),
        "provider_outage": re.compile(r"^Rating provider unavailable"),
    }
    def __init__(self):
        super().__init__(level=logging.INFO)
        self.counts = {k: 0 for k in self.PATTERNS}
    def emit(self, record):
        msg = record.getMessage()
        for k, rx in self.PATTERNS.items():
            if rx.search(msg):
                self.counts[k] += 1
                return

def sweep_library(roots=None, force_refresh=False):
    """Walk library roots and refresh ratings only (rename + API path-sync if changed).
    Skips folders whose rating was checked in the last RATING_CACHE_TTL_DAYS days,
    unless force_refresh is True (treats every folder as stale).
    Icons, shortcuts, and tooltips are NOT touched — those are webhook-time work."""
    if roots is None:
        roots = _default_sweep_roots()
    elif isinstance(roots, list) and roots and isinstance(roots[0], str):
        # Accept a list of "path:service" strings from CLI
        try:
            roots = _parse_roots_arg(roots)
        except ValueError as e:
            log_err(str(e))
            return 1

    if not roots:
        log_err("Sweep: no roots configured. Set ARR_FINISHER_SWEEP_ROOTS, pass "
                "--roots, or configure Sonarr/Radarr root folders so auto-discovery works.")
        return 1

    global RATING_ONLY
    prev_rating_only = RATING_ONLY
    RATING_ONLY = True

    if force_refresh:
        # Threaded through _sweep_one -> process_* -> _process, which bypasses
        # the freshness check when force_refresh is set.
        log("Sweep: --force-refresh — treating every entry as stale")

    # Attach a counter to tally events during the sweep. Attached to our named
    # logger (not root) — propagate=False on that logger means root won't see
    # the records.
    counter = _EventCounter()
    arr_logger = logging.getLogger(LOGGER_NAME)
    arr_logger.addHandler(counter)

    start_ts = time.time()
    processed = skipped = unknown = 0
    had_service_error = False
    try:
        for root, service in roots:
            if not os.path.isdir(root):
                log(f"Sweep: root not found, skipping: {root}")
                continue
            log(f"Sweep: scanning {root} ({service}) — rating-only mode, {RATING_CACHE_TTL_DAYS}d TTL")
            for entry in sorted(os.listdir(root)):
                sub = os.path.join(root, entry)
                if not os.path.isdir(sub) or entry.startswith("."):
                    continue
                try:
                    if _sweep_one(service, sub, force_refresh=force_refresh):
                        processed += 1
                    else:
                        unknown += 1
                        log(f"Sweep: {service} doesn't know {sub}")
                except ServiceUnavailable as e:
                    # The service is down/unauthenticated — every folder in this
                    # root would fail identically. Abort the root rather than
                    # mislabeling the whole library as "unknown", and fail loud
                    # (non-zero exit) so a scheduled sweep doesn't look green.
                    log_err(f"Sweep: {service} unreachable, skipping rest of {root}: {_redact(e)}")
                    had_service_error = True
                    break
                except Exception as e:
                    skipped += 1
                    log_err(f"Sweep: error processing {sub}: {e}")
    finally:
        arr_logger.removeHandler(counter)
        RATING_ONLY = prev_rating_only
        _save_rating_cache()

    elapsed = time.time() - start_ts
    c = counter.counts
    log(
        f"Sweep complete: {processed} processed, {unknown} unknown, {skipped} errored "
        f"in {elapsed:.1f}s — {c['renamed']} rating change(s), {c['api_updated']} API-sync, "
        f"{c['mal_rejected']+c['mdl_rejected']} rejected, {c['rollbacks']} rollback(s), "
        f"{c['provider_outage']} provider outage(s)"
    )
    return 1 if had_service_error else 0

def stamp_rating_dates(roots=None):
    """Walk library roots and stamp each title folder's "Date created" so it
    encodes the folder's [SOURCE X.Y] rating — sort that Explorer column
    descending to rank the library by rating. Fully offline: reads the rating
    from the folder name; no Sonarr/Radarr or rating-provider calls."""
    if roots is None:
        roots = _default_sweep_roots()
    elif isinstance(roots, list) and roots and isinstance(roots[0], str):
        try:
            roots = _parse_roots_arg(roots)
        except ValueError as e:
            log_err(str(e))
            return 1
    if not roots:
        log_err("Stamp-dates: no roots configured. Set ARR_FINISHER_SWEEP_ROOTS, pass "
                "--roots, or configure Sonarr/Radarr root folders so auto-discovery works.")
        return 1

    stamped = skipped = 0
    for root, _service in roots:
        if not os.path.isdir(root):
            log(f"Stamp-dates: root not found, skipping: {root}")
            continue
        log(f"Stamp-dates: scanning {root}")
        for entry in sorted(os.listdir(root)):
            sub = os.path.join(root, entry)
            if not os.path.isdir(sub) or entry.startswith("."):
                continue
            rating = _parse_rating_value(entry)
            if rating is None:
                skipped += 1
                log_debug(f"Stamp-dates: no rating suffix, skipping {entry}")
                continue
            dt = _rating_to_datetime(rating)
            if DRY_RUN:
                log(f"[DRY RUN] Would stamp {entry} -> Date created {dt:%Y-%m-%d} (rating {rating})")
                stamped += 1
                continue
            if _set_creation_time(sub, dt):
                stamped += 1
                log(f"Stamped {entry} -> Date created {dt:%Y-%m-%d} (rating {rating})")
            else:
                skipped += 1
                log_err(f"Stamp-dates: could not set creation time on {entry}")
    log(f"Stamp-dates complete: {stamped} stamped, {skipped} skipped")
    return 0

def _prefetch_anime_original_title(is_anime, title, year):
    """Populate `_mal_title_cache` via one MAL lookup so a regenerated Twitter
    shortcut can include the anime's original (romaji) title. The webhook path
    fills this cache during the rating lookup; regenerate skips ratings, so do
    the single lookup here. Best-effort — a provider outage or a low-confidence
    match just leaves the original title out of the shortcut. The rating result
    is discarded; nothing on disk is renamed or re-stamped."""
    if not (is_anime and ENABLE_SHORTCUT_TWITTER):
        return
    if _mal_title_cache.get(_provider_cache_key(title, year)):
        return  # already resolved this run
    try:
        get_mal_rating(title, year)
    except ProviderUnavailable:
        pass

def regenerate_shortcuts(roots=None):
    """Walk library roots and rebuild every Links/ shortcut from current code.
    Useful after URL formats change (e.g. provider rebrand, new query params).
    Does NOT re-check ratings, icons, or tooltips — except a lightweight MAL
    lookup for anime to resolve the original title for the Twitter shortcut
    (the rating itself is discarded, so folder names/dates are untouched)."""
    if roots is None:
        roots = _default_sweep_roots()
    elif isinstance(roots, list) and roots and isinstance(roots[0], str):
        try:
            roots = _parse_roots_arg(roots)
        except ValueError as e:
            log_err(str(e))
            return 1
    if not roots:
        log_err("--regenerate-shortcuts: no roots configured.")
        return 1

    global FORCE_REGENERATE_SHORTCUTS
    prev_force = FORCE_REGENERATE_SHORTCUTS
    FORCE_REGENERATE_SHORTCUTS = True
    start_ts = time.time()
    processed = unknown = errored = 0
    had_service_error = False
    try:
        for root, service in roots:
            if not os.path.isdir(root):
                log(f"Regen: root not found, skipping: {root}")
                continue
            log(f"Regen: scanning {root} ({service})")
            for entry in sorted(os.listdir(root)):
                sub = os.path.join(root, entry)
                if not os.path.isdir(sub) or entry.startswith("."):
                    continue
                try:
                    obj = get_object_by_path(service, sub)
                    if not obj:
                        unknown += 1
                        log(f"Regen: {service} doesn't know {sub}")
                        continue
                    title = obj.get("title") or ""
                    year = str(obj.get("year") or "")
                    imdb_id = obj.get("imdbId") or ""
                    need_anime  = ENABLE_MAL_RATING or ENABLE_SHORTCUT_MYANIMELIST
                    need_korean = ENABLE_MDL_RATING or ENABLE_SHORTCUT_MYDRAMALIST
                    if service == "sonarr":
                        sid = obj.get("id")
                        tvdb_id = obj.get("tvdbId") or ""
                        is_anime  = is_anime_sonarr_series(sid, sub) if need_anime else False
                        is_korean = (not is_anime) and is_korean_sonarr_series(sid) if need_korean else False
                        is_anime, is_korean = _apply_content_class_tiebreaker(
                            "sonarr", sid, sub, is_anime, is_korean, need_anime, need_korean)
                        # Twitter search titles for anime: Sonarr's series-wide
                        # alternate titles (already in `obj`, no re-fetch) + IMDb's
                        # "Original title"; MAL only when neither yields anything.
                        alt_titles = (_anime_alt_titles(_series_wide_alt_titles(obj), imdb_id)
                                      if is_anime and ENABLE_SHORTCUT_TWITTER else None)
                        if is_anime and not alt_titles:
                            _prefetch_anime_original_title(is_anime, title, year)
                        create_shortcuts("sonarr", sub, imdb_id, tvdb_id, title,
                                         is_korean=is_korean, is_anime=is_anime, year=year,
                                         alt_titles=alt_titles)
                    else:
                        mid = obj.get("id")
                        tmdb_id = obj.get("tmdbId") or ""
                        is_anime  = is_anime_radarr_movie(mid, sub) if need_anime else False
                        is_korean = (not is_anime) and is_korean_radarr_movie(mid) if need_korean else False
                        is_anime, is_korean = _apply_content_class_tiebreaker(
                            "radarr", mid, sub, is_anime, is_korean, need_anime, need_korean)
                        # Radarr anime: no Sonarr alts (movie), but IMDb still has
                        # an "Original title"; MAL only when IMDb yields nothing.
                        alt_titles = (_anime_alt_titles([], imdb_id)
                                      if is_anime and ENABLE_SHORTCUT_TWITTER else None)
                        if is_anime and not alt_titles:
                            _prefetch_anime_original_title(is_anime, title, year)
                        create_shortcuts("radarr", sub, imdb_id, tmdb_id, title,
                                         is_korean=is_korean, is_anime=is_anime, year=year,
                                         alt_titles=alt_titles)
                    processed += 1
                except ServiceUnavailable as e:
                    log_err(f"Regen: {service} unreachable, skipping rest of {root}: {_redact(e)}")
                    had_service_error = True
                    break
                except Exception as e:
                    errored += 1
                    log_err(f"Regen: error processing {sub}: {e}")
    finally:
        FORCE_REGENERATE_SHORTCUTS = prev_force
    log(f"Regen complete: {processed} processed, {unknown} unknown, "
        f"{errored} errored in {time.time()-start_ts:.1f}s")
    return 1 if had_service_error else 0

def clear_rating_cache(imdb_id=None):
    """Delete the on-disk rating cache (or just one entry if imdb_id is given)."""
    if not imdb_id:
        if DRY_RUN:
            log(f"[DRY RUN] Would clear rating cache: {RATING_CACHE_PATH}")
            return 0
        try:
            os.remove(RATING_CACHE_PATH)
            log(f"Cleared rating cache: {RATING_CACHE_PATH}")
        except FileNotFoundError:
            log("Rating cache already absent")
        except OSError as e:
            log_err(f"Could not clear rating cache: {e}")
            return 1
        return 0
    # Single-entry refresh
    cache = _load_rating_cache()
    if imdb_id in cache:
        del cache[imdb_id]
        _rating_cache_dirty_keys.add(imdb_id)
        _save_rating_cache()
        log(f"Removed rating cache entry for {imdb_id}")
    else:
        log(f"No rating cache entry for {imdb_id}")
    return 0

def check_rollbacks():
    """Scan .rollbacks.log for unresolved FAIL entries — the disk/service desync
    that needs manual fixup — and print them. Returns 1 if any are found, else 0.
    Folds the 'grep .rollbacks.log periodically' chore into a real command."""
    if not os.path.exists(_ROLLBACK_MARKER_PATH):
        print(f"No {os.path.basename(_ROLLBACK_MARKER_PATH)} — nothing to check.")
        return 0
    fails = []
    try:
        with open(_ROLLBACK_MARKER_PATH, "r", encoding="utf-8") as fh:
            for line in fh:
                # marker format: "[ts] FAIL disk=... service_expects=... err=..."
                if re.search(r"\]\s*FAIL\b", line):
                    fails.append(line.rstrip("\n"))
    except OSError as e:
        log_err(f"Could not read {_ROLLBACK_MARKER_PATH}: {e}")
        return 1
    if not fails:
        print(f"No FAIL entries in {_ROLLBACK_MARKER_PATH} — disk and service are in sync.")
        return 0
    print(f"\n{len(fails)} unresolved rollback FAILURE(s) in {_ROLLBACK_MARKER_PATH}:")
    print("(disk and Sonarr/Radarr are out of sync — manual fixup needed)\n")
    for line in fails:
        print(f"  {line}")
    return 1

# ==========================
# Setup-help sidecar
# ==========================
_SETUP_HELP_PATH = os.path.join(SCRIPT_DIR, "arr_finisher_setup.txt")

def _check_critical_config(sonarr_event=None, radarr_event=None):
    """Return list of (var_name, help_text) for missing critical config.
    `sonarr_event` / `radarr_event` are the lowercased event names — when set,
    we require the matching service API key."""
    missing = []
    if not OMDB_API_KEY:
        missing.append(("OMDB_API_KEY",
                        "Free key from https://www.omdbapi.com/apikey.aspx — "
                        "required for any rating fetch."))
    if sonarr_event and not SONARR_API_KEY:
        missing.append(("SONARR_API_KEY",
                        "Sonarr → Settings → General → API Key"))
    if radarr_event and not RADARR_API_KEY:
        missing.append(("RADARR_API_KEY",
                        "Radarr → Settings → General → API Key"))
    return missing

def _update_setup_help(missing):
    """Write or remove the setup-help sidecar based on `missing` config items."""
    if not missing:
        try:
            os.remove(_SETUP_HELP_PATH)
        except OSError:
            pass
        return
    try:
        with open(_SETUP_HELP_PATH, "w", encoding="utf-8") as fh:
            fh.write("arr_finisher needs configuration before it can do its job.\n")
            fh.write(f"Last checked: {datetime.now().isoformat(timespec='seconds')}\n\n")
            fh.write("Edit `.env` in the repo directory and set:\n\n")
            for name, hint in missing:
                fh.write(f"  - {name}\n      {hint}\n\n")
            fh.write("Then re-trigger the import in Sonarr/Radarr, or run:\n")
            fh.write("  python arr_finisher.py --validate\n")
            fh.write("for a full health check.\n")
    except OSError:
        pass

# ==========================
# Entrypoint
# ==========================
def main():
    import argparse
    parser = argparse.ArgumentParser(
        prog="arr_finisher",
        description="Post-import finisher for Sonarr/Radarr: rating suffix, shortcuts, folder icon.",
    )
    parser.add_argument("--dry-run", action="store_true",
                        help="Log intended actions but don't touch disk, APIs, or external tools.")
    parser.add_argument("--validate", action="store_true",
                        help="Run config + connectivity checks and exit.")
    parser.add_argument("--sweep", action="store_true",
                        help="Walk library roots and (re)process every folder.")
    parser.add_argument("--force-refresh", action="store_true",
                        help="With --sweep: ignore the rating-cache TTL and "
                             "re-fetch every folder's rating.")
    parser.add_argument("--regenerate-shortcuts", action="store_true",
                        help="Walk library roots and rebuild every Links/ shortcut "
                             "from current code (useful when URL formats change). "
                             "Does NOT re-check ratings.")
    parser.add_argument("--stamp-dates", action="store_true",
                        help="Walk library roots and stamp each folder's 'Date created' "
                             "to encode its rating, so Explorer's Date-created column "
                             "sorts the library by rating. Offline — reads ratings from "
                             "folder names; no API calls.")
    parser.add_argument("--roots", nargs="*",
                        help="Override sweep / regen roots as path:service pairs, "
                             "e.g. --roots 'D:\\TV Shows:sonarr' 'D:\\Movies:radarr'")
    parser.add_argument("--service", choices=["sonarr", "radarr"],
                        help="Manual mode: service to use with --path.")
    parser.add_argument("--path", help="Manual mode: folder to process.")
    parser.add_argument("--force", action="store_true",
                        help="With --service/--path: rewrite folder icon, shortcuts, "
                             "and tooltip even if they're already up to date. "
                             "Single-folder only — not compatible with --sweep or "
                             "--regenerate-shortcuts.")
    parser.add_argument("--clear-cache", action="store_true",
                        help="Delete the rating-freshness cache and exit.")
    parser.add_argument("--refresh", metavar="IMDB_ID",
                        help="Remove a single IMDb ID from the rating cache and exit "
                             "(next sweep will re-fetch it).")
    parser.add_argument("--check-rollbacks", action="store_true",
                        help="Scan .rollbacks.log for unresolved FAIL entries "
                             "(disk/service desync) and exit non-zero if any are found.")
    parser.add_argument("-v", "--verbose", action="store_true",
                        help="Enable DEBUG-level logging (idempotent 'Already exists' etc.).")
    parser.add_argument("--version", action="version", version=f"arr_finisher {__version__}")
    args = parser.parse_args()

    if args.verbose:
        logging.getLogger(LOGGER_NAME).setLevel(logging.DEBUG)

    # --service and --path must be paired
    if bool(args.service) != bool(args.path):
        parser.error("--service and --path must be used together")

    # --force is single-folder only — sweep / regen modes ignore it
    if args.force:
        if not (args.service and args.path):
            parser.error("--force requires --service and --path (single-folder mode only)")
        if args.sweep or args.regenerate_shortcuts:
            parser.error("--force is not compatible with --sweep or --regenerate-shortcuts")

    global DRY_RUN, FORCE_REBUILD
    DRY_RUN = args.dry_run
    FORCE_REBUILD = args.force
    if DRY_RUN:
        log("DRY RUN mode — no disk or API mutations will occur")
    if FORCE_REBUILD:
        log("--force: will rewrite folder icon, shortcuts, and tooltip even if up to date")

    if args.clear_cache:
        return clear_rating_cache()
    if args.refresh:
        return clear_rating_cache(args.refresh)
    if args.check_rollbacks:
        return check_rollbacks()
    if args.validate:
        return validate_config()
    if args.stamp_dates:
        # Offline: reads ratings from folder names, so it runs before the
        # service-config gate. Needs only roots (--roots / env / auto-discovery).
        return stamp_rating_dates(args.roots or None)

    sonarr_event = os.environ.get("Sonarr_EventType", "").lower()
    radarr_event = os.environ.get("Radarr_EventType", "").lower()

    # Sonarr/Radarr "Test" webhook: the user is verifying the script wires up.
    # Acknowledge before any config check, so a fresh user testing connectivity
    # doesn't get a spurious "missing config" sidecar before they've finished setup.
    if sonarr_event == "test" or radarr_event == "test":
        log(f"{(sonarr_event or radarr_event).capitalize()} test event — OK")
        return 0

    # For real work (sweep, manual, webhook): refresh the setup-help sidecar.
    missing = _check_critical_config(sonarr_event=sonarr_event, radarr_event=radarr_event)
    _update_setup_help(missing)
    if missing:
        names = ", ".join(name for name, _ in missing)
        log_err(f"Missing config: {names}. See {_SETUP_HELP_PATH} for setup help.")
        # Webhook callers expect a quiet exit — don't error if the user is
        # running for the first time. They'll see the sidecar.
        return 0 if (sonarr_event or radarr_event) else 1

    if args.sweep:
        return sweep_library(args.roots or None, force_refresh=args.force_refresh)
    if args.regenerate_shortcuts:
        return regenerate_shortcuts(args.roots or None)
    if args.service and args.path:
        # Manual mode: route through _sweep_one so env vars get populated from
        # the service API (title, imdb_id, year, language). Without this the
        # process_*() functions see empty fields and silently do nothing.
        try:
            known = _sweep_one(args.service, args.path)
        except ServiceUnavailable as e:
            log_err(f"{args.service} unreachable: {_redact(e)}")
            return 1
        if not known:
            log_err(f"{args.service} doesn't know about {args.path}")
            return 1
        _save_rating_cache()
        return 0

    # Default: arr webhook (env-driven)
    if sonarr_event == "download":
        sp = os.environ.get("Sonarr_Series_Path")
        if sp: process_sonarr(sp)
    elif radarr_event == "download":
        mp = os.environ.get("Radarr_Movie_Path")
        if mp: process_radarr(mp)
    # Persist any rating-cache updates from this webhook so the next sweep
    # has a warm cache and can skip this folder.
    _save_rating_cache()
    return 0

if __name__ == "__main__":
    sys.exit(main() or 0)
