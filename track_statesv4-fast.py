# Set MOVIE_SLUG and optionally SHOW_DATE in the job environment.
# 🟢🟢🟢🟢🟢🟢🟢🟢🟢🟢🟢🟢🟢🟢🟢🟢🟢🟢🟢🟢🟢🟢🟢🟢🟢🟢🟢🟢🟢🟢🟢

SHOW_DATES = []
GLOBAL_MOVIE_SLUG = ""

# Check bms_map.json under data folder for exact city names. If you want to track multiple cities, add them to the list below.
TARGET_STATES = [
    'Andaman And Nicobar', 'Andhra Pradesh'
]
    
    
#     'Arunachal Pradesh', 'Assam', 'Bihar', 'Central Province', 'Chhattisgarh', 
#     'Dadra and Nagar Haveli and Daman & Diu', 'Delhi', 'Eastern Province', 'Goa', 'Gujarat', 'Haryana', 'Himachal Pradesh',
#     'Jammu And Kashmir', 'Jharkhand', 'Karnataka', 'Kerala', 'Ladakh', 'Madhya Pradesh', 'Maharashtra', 'Manipur', 'Meghalaya', 
#     'Mizoram', 'Nagaland', 'North Central Province', 'North Western Province', 'Northern Province', 'Odisha', 'Punjab', 
#     'Rajasthan', 'Sabaragamuwa Province', 'Sikkim', 'Southern Province', 'Tamil Nadu', 'Telangana', 'Tripura', 'Uttar Pradesh', 
#     'Uttarakhand', 'Uva Province', 'West Bengal', 'Western Province'
# ]

MERGE_GROSS_CALCULATION = "BMS_ONLY" # Gross basis used by Firebase analytics.
UPLOAD_TO_FIREBASE = True

RUN_BMS = True
RUN_DISTRICT = True

FORCE_UPDATE_ADVANCE = False  # If True, will update advance sales snapshot even if the show date is in the future. If False, will skip updating advance sales for future dates.

# 🟢🟢🟢🟢🟢🟢🟢🟢🟢🟢🟢🟢🟢🟢🟢🟢🟢🟢🟢🟢🟢🟢🟢🟢🟢🟢🟢🟢🟢🟢🟢

import os
import json
import re
import random
import logging
import threading
import urllib.parse
from collections import defaultdict
from datetime import datetime, timedelta, timezone
from email.utils import parsedate_to_datetime
from concurrent.futures import ThreadPoolExecutor
from base64 import b64decode
import time
import math
INDIA_TIMEZONE = timezone(timedelta(hours=5, minutes=30))

from curl_cffi import requests
from openpyxl import Workbook
from Crypto.Cipher import AES
from Crypto.Util.Padding import unpad
from dotenv import load_dotenv

try:
    from rapidfuzz import fuzz
except ImportError:
    from thefuzz import fuzz

try:
    from jellyfish import metaphone as _metaphone, soundex as _soundex
except ImportError:
    _metaphone = None
    _soundex = None

from utils.analytics_v2 import (
    build_analytics_payload,
    publish_analytics_payload,
)

load_dotenv()
logging.basicConfig(level=logging.INFO, format="%(asctime)s - [%(levelname)s] - %(message)s")

try:
    import firebase_admin
    from firebase_admin import credentials, db
except ImportError:
    firebase_admin = None
    credentials = None
    db = None

# =============================================================================
# ── 1. CONFIGURATION & FILE PATHS ────────────────────────────────────────────
# =============================================================================

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
DATA_DIR = os.path.join(SCRIPT_DIR, "data")
MOVIE_CONFIG_PATH = os.path.join(DATA_DIR, "movie_config.json")


def load_movie_catalog(config_path):
    try:
        with open(config_path, "r", encoding="utf-8") as config_file:
            movie_configs = json.load(config_file)
    except (OSError, json.JSONDecodeError) as exc:
        raise RuntimeError(f"Could not load movie configuration at {config_path}.") from exc

    if not isinstance(movie_configs, dict):
        raise ValueError(f"Movie configuration must be a JSON object: {config_path}")
    return movie_configs


def load_movie_config(config_path, global_slug):
    movie_configs = load_movie_catalog(config_path)
    movie_config = movie_configs.get(global_slug)
    if not isinstance(movie_config, dict):
        raise KeyError(
            f"No movie configuration found for global slug {global_slug!r} "
            f"in {config_path}."
        )

    variants = movie_config.get("variants")
    if variants is None:
        variants = [movie_config]
    elif not isinstance(variants, list) or not variants:
        raise ValueError(
            f"Movie configuration variants for {global_slug!r} must be a non-empty list."
        )

    required_fields = ("bms_event_code", "district_url", "default_language")
    for index, variant in enumerate(variants, start=1):
        if not isinstance(variant, dict):
            raise ValueError(
                f"Variant {index} for {global_slug!r} must be a JSON object."
            )
        for field in required_fields:
            if not isinstance(variant.get(field), str) or not variant[field].strip():
                raise ValueError(
                    f"Variant {index} for {global_slug!r} must provide "
                    f"a non-empty {field!r}."
                )
        if not re.search(
            r"/movies/(.*?)-movie-tickets.*?-MV(\d+)",
            variant["district_url"],
        ):
            raise ValueError(
                f"Variant {index} for {global_slug!r} has an invalid District URL."
            )

    for field in ("poster_url", "cover_url", "release_date"):
        if field in movie_config and not isinstance(movie_config[field], str):
            raise ValueError(
                f"Movie configuration field {field!r} for {global_slug!r} "
                "must be a string."
            )

    return movie_config


def _normalize_movie_name(value):
    return re.sub(r"[^a-z0-9]+", "", str(value).casefold())


def find_movie_slug(movie_configs, requested_name):
    normalized_name = _normalize_movie_name(requested_name)
    if not normalized_name:
        raise ValueError("Enter a movie name.")

    matches = []
    for slug, movie_config in movie_configs.items():
        if not isinstance(movie_config, dict):
            continue
        aliases = {slug}
        variants = movie_config.get("variants") or [movie_config]
        if not isinstance(variants, list):
            variants = [movie_config]
        for variant in variants:
            if not isinstance(variant, dict):
                continue
            district_url = variant.get("district_url", "")
            if isinstance(district_url, str):
                match = re.search(
                    r"/movies/(.*?)-movie-tickets.*?-MV(\d+)",
                    district_url,
                )
                if match:
                    aliases.add(match.group(1))
        if any(_normalize_movie_name(alias) == normalized_name for alias in aliases):
            matches.append(slug)

    if not matches:
        raise ValueError(f"No configured movie matches {requested_name!r}.")
    if len(matches) > 1:
        raise ValueError(
            f"{requested_name!r} matches multiple configured movies: "
            f"{', '.join(matches)}. Enter one of the exact movie names."
        )
    return matches[0]


def prompt_for_movie_slug(movie_configs):
    print("\nMovies available in data/movie_config.json:")
    for slug in movie_configs:
        print(f" - {slug.replace('-', ' ').replace('_', ' ').title()} ({slug})")

    while True:
        requested_name = input("\nMovie name: ").strip()
        try:
            return find_movie_slug(movie_configs, requested_name)
        except ValueError as exc:
            print(f"{exc} Please choose a movie from the list above.")


def parse_show_dates(value):
    date_values = [item.strip() for item in value.split(",")]
    if not value.strip() or any(not item for item in date_values):
        raise ValueError("Enter one or more dates separated by commas.")

    show_dates = []
    for show_date in date_values:
        if not re.fullmatch(r"\d{4}-\d{2}-\d{2}", show_date):
            raise ValueError(
                f"Invalid show date {show_date!r}; expected YYYY-MM-DD."
            )
        try:
            datetime.strptime(show_date, "%Y-%m-%d")
        except ValueError as exc:
            raise ValueError(
                f"Invalid show date {show_date!r}; expected a real date in YYYY-MM-DD format."
            ) from exc
        if show_date not in show_dates:
            show_dates.append(show_date)
    return show_dates


def prompt_for_show_dates():
    while True:
        value = input(
            "\nShow date(s), YYYY-MM-DD (separate multiple dates with commas): "
        ).strip()
        try:
            return parse_show_dates(value)
        except ValueError as exc:
            print(exc)


def get_job_inputs(movie_configs):
    requested_movie = (
        os.getenv("MOVIE-SLUG") or os.getenv("MOVIE_SLUG", "")
    ).strip()
    if not requested_movie:
        raise ValueError(
            "MOVIE_SLUG is required; set it to a key from data/movie_config.json."
        )

    movie_slug = find_movie_slug(movie_configs, requested_movie)
    requested_dates = (
        os.getenv("SHOW-DATE") or os.getenv("SHOW_DATE", "")
    ).strip()
    if not requested_dates:
        requested_dates = datetime.now(INDIA_TIMEZONE).date().isoformat()

    return movie_slug, parse_show_dates(requested_dates)


def set_active_movie_variant(variant):
    global BMS_EVENT_CODE, DISTRICT_URL, DEFAULT_LANGUAGE
    global DISTRICT_MOVIE_NAME, DISTRICT_MOVIE_ID

    BMS_EVENT_CODE = variant["bms_event_code"]
    DISTRICT_URL = variant["district_url"]
    DEFAULT_LANGUAGE = variant["default_language"]
    match = re.search(r"/movies/(.*?)-movie-tickets.*?-MV(\d+)", DISTRICT_URL)
    if not match:
        raise ValueError(f"Invalid District URL: {DISTRICT_URL}")
    DISTRICT_MOVIE_NAME = match.group(1)
    DISTRICT_MOVIE_ID = match.group(2)


MOVIE_CONFIG = {}
HAS_VARIANT_LIST = False
MOVIE_VARIANTS = []
MOVIE_METADATA = {}
OUTPUT_MOVIE_ID = ""

# BMS uses a shared cooldown after 403/429 responses to avoid retry bursts.
BMS_WORKERS = 2
BMS_SLEEPTIME = 5
BMS_403_COOLDOWN = 60
BMS_MAX_ATTEMPTS = 3
BMS_403_MAX_ATTEMPTS = 2

DISTRICT_WORKERS = 5
DISTRICT_SLEEPTIME = 2 # base seconds to wait after District Rate limit error before resuming
DISTRICT_CHUNK_SIZE = 200 # number of cities to process in each District batch
DISTRICT_BATCH_PAUSE = 25 # seconds to pause between District batches

DEEP_VENUE_MATCHING = True  # If True, the system will attempt to match venues using fuzzy logic and geographical proximity when no direct mapping exists. If False, only direct mappings will be considered.

RETRY_COUNT = 5  # number of retry attempts for rate-limited cities (0 = no retry)

_bms_cooldown_lock = threading.Lock()
_bms_cooldown_until = 0.0


def _wait_for_bms_cooldown():
    while True:
        with _bms_cooldown_lock:
            remaining = _bms_cooldown_until - time.monotonic()
        if remaining <= 0:
            return
        time.sleep(remaining)


def _schedule_bms_cooldown(response, status_code, attempt):
    global _bms_cooldown_until

    retry_after = response.headers.get("Retry-After")
    retry_delay = None
    if retry_after:
        try:
            retry_delay = max(0.0, float(retry_after))
        except ValueError:
            try:
                retry_at = parsedate_to_datetime(retry_after)
                if retry_at.tzinfo is None:
                    retry_at = retry_at.replace(tzinfo=timezone.utc)
                retry_delay = max(
                    0.0,
                    (retry_at - datetime.now(timezone.utc)).total_seconds(),
                )
            except (TypeError, ValueError, OverflowError):
                retry_delay = None

    if status_code == 403:
        delay = max(BMS_403_COOLDOWN, retry_delay or 0.0)
    elif retry_delay is not None:
        delay = retry_delay
    else:
        delay = BMS_SLEEPTIME * (2 ** (attempt - 1))

    with _bms_cooldown_lock:
        _bms_cooldown_until = max(
            _bms_cooldown_until,
            time.monotonic() + delay,
        )
    return delay

# ⚠️ INDEPENDENT PHYSICAL MAP TOGGLES
USE_PHYSICAL_MAP_BMS = False      
USE_PHYSICAL_MAP_DISTRICT = False 

USE_AREA_MAPPING = False  # <-- NEW TOGGLE (Set to False to disable area-to-city mapping)

ALLOW_NEIGHBOUR_AREAS = False  # <-- NEW TOGGLE (Set to False to only consider shows in the same city)


# =============================================================================

BMS_CONFIG_PATH = os.path.join(DATA_DIR, "bms_map.json")
BMS_MAP_PATH    = os.path.join(DATA_DIR, "bms_area_city_mapping.json")
DISTRICT_CONFIG_PATH = os.path.join(DATA_DIR, "district_map.json")
DISTRICT_MAP_PATH    = os.path.join(DATA_DIR, "district_area_city_mapping.json")
VENUE_MAPPING_PATH   = os.path.join(DATA_DIR, "venue_mapping_latest.json")

BOOKED_STATES  = {"2"}

# Global SID tracking sets & locks
_global_bms_sids = set()
_global_district_sids = set()
bms_lock = threading.Lock()
district_lock = threading.Lock()

# Global Venue Map Variable
VENUE_MAP = {}

BMS_RATE_LIMITED_CITIES = set()
DISTRICT_RATE_LIMITED_CITIES = set()

# Firebase Config =============================================================================

FIREBASE_ROOT = "markets/india"
FIREBASE_MOVIES_ROOT = f"{FIREBASE_ROOT}/movies"

def build_firebase_movie_path(movie_name, show_date):
    clean_name = str(movie_name).strip().strip("/")
    return f"{FIREBASE_MOVIES_ROOT}/{clean_name}/dates/{show_date}"

def build_firebase_collection_path(movie_name, show_date, collection_name):
    return f"{build_firebase_movie_path(movie_name, show_date)}/{collection_name}"

def initialize_firebase_database():
    if firebase_admin is None or credentials is None or db is None:
        logging.warning("⚠️ Firebase Admin SDK not installed. Skipping Firebase uploads.")
        return False

    firebase_creds_json = os.getenv("FIREBASE_CREDENTIALS")
    firebase_creds_file = os.getenv("FIREBASE_CREDENTIALS_FILE")
    firebase_db_url = os.getenv("FIREBASE_DATABASE_URL")

    if (not firebase_creds_json and not firebase_creds_file) or not firebase_db_url:
        logging.warning("⚠️ Firebase Credentials or Database URL missing from environment variables.")
        return False

    try:
        if not firebase_admin._apps:
            if firebase_creds_json:
                creds_dict = json.loads(firebase_creds_json)
            elif firebase_creds_file:
                with open(firebase_creds_file, "r", encoding="utf-8") as credentials_file:
                    creds_dict = json.load(credentials_file)
            firebase_admin.initialize_app(credentials.Certificate(creds_dict), {"databaseURL": firebase_db_url})
        return True
    except Exception as exc:
        logging.error(f"❌ Failed to initialize Firebase: {exc}")
        return False


def publish_india_movie_metadata(metadata, movie_id=None):
    metadata_values = {
        key: value
        for key, value in metadata.items()
        if isinstance(value, str) and value.strip()
    }
    if not metadata_values:
        logging.warning("No India movie metadata was available to publish.")
        return
    movie_id = movie_id or DISTRICT_MOVIE_NAME
    db.reference(f"markets/india/movies/{movie_id}/meta").update(metadata_values)
    index_values = {
        "movie_id": movie_id,
        "name": metadata_values.get("title", movie_id.replace("-", " ").title()),
    }
    if metadata_values.get("global_slug"):
        index_values["global_slug"] = metadata_values["global_slug"]
    db.reference(f"markets/india/movie_index/{movie_id}").update(index_values)

# =============================================================================
# ── 2. COMMON UTILITIES & MAPPINGS ───────────────────────────────────────────
# =============================================================================
_thread_local = threading.local()

def load_mapping_dict(file_path):
    mapping = {}
    if os.path.exists(file_path):
        try:
            with open(file_path, 'r', encoding='utf-8') as f:
                data = json.load(f)
                for state, cities in data.items():
                    if isinstance(cities, list):
                        for entry in cities:
                            if "name" in entry and "reporting_city" in entry:
                                mapping[(state, entry["name"])] = entry["reporting_city"]
        except Exception: pass
    return mapping

BMS_CITY_MAP = load_mapping_dict(BMS_MAP_PATH)
DISTRICT_CITY_MAP = load_mapping_dict(DISTRICT_MAP_PATH)

def get_normalized_city_name_bms(state, raw_city):
    if not USE_AREA_MAPPING:
        return raw_city
    return BMS_CITY_MAP.get((state, raw_city), raw_city)

def get_normalized_city_name_dist(state, raw_city):
    if not USE_AREA_MAPPING:
        return raw_city
    return DISTRICT_CITY_MAP.get((state, raw_city), raw_city)

def normalize_bms_time(show_date, show_time):
    try:
        clean_date = show_date if "-" in show_date else f"{show_date[:4]}-{show_date[4:6]}-{show_date[6:]}"
        dt = datetime.strptime(f"{clean_date} {show_time}", "%Y-%m-%d %I:%M %p")
        return dt.strftime("%Y-%m-%d %H:%M")
    except Exception:
        return f"{show_date} {show_time}"

def district_gmt_to_ist(dt_str):
    dt_str = dt_str.replace("Z", "+00:00")
    try:
        gmt = datetime.fromisoformat(dt_str)
        ist = gmt + timedelta(hours=5, minutes=30)
        return ist.strftime("%Y-%m-%d %H:%M")
    except Exception: return dt_str

def build_seat_signature(seat_map):
    return "|".join(str(c) for c in sorted(seat_map.values()))

def extract_movie_name_from_url(slug):
    return slug.replace("-movie-tickets", "").replace("-", " ").title()

def guest_token() -> str:
    import string
    ts = int(time.time() * 1000)
    ri = random.randint(10**17, 10**18 - 1)
    rs = ''.join(random.choices(string.ascii_lowercase + string.digits, k=32))
    return f"{ts}_{ri}_{rs}"

def generate_guest_token() -> str:
    import string
    ts = int(time.time() * 1000)
    ri = random.randint(10**17, 10**18 - 1)
    rs = ''.join(random.choices(string.ascii_lowercase + string.digits, k=32))
    return f"{ts}_{ri}_{rs}"

def get_persistent_guest_token():
    if not hasattr(_thread_local, "guest_token") or not _thread_local.guest_token:
        _thread_local.guest_token = generate_guest_token()
    return _thread_local.guest_token

def reset_persistent_guest_token():
    """Generates a brand-new guest token for the current worker thread."""
    _thread_local.guest_token = generate_guest_token()
    return _thread_local.guest_token

def _build_location_cookie(city_slug: str, city_name: str, lat="0", lng="0") -> str:
    try:
        lat_val = float(lat) if lat else 0
        lng_val = float(lng) if lng else 0
    except (ValueError, TypeError):
        lat_val, lng_val = 0, 0
    loc = {
        "id": "1", "title": city_name, "lat": lat_val, "long": lng_val, "subtitle": "",
        "cityId": "1", "cityName": city_name, "pCityId": "1", "pCityKey": city_slug,
        "pCityName": city_name, "pStateKey": "", "pStateName": "",
        "placeType": "GOOGLE_PLACE", "countryId": "1",
    }
    return urllib.parse.quote(json.dumps(loc, separators=(",", ":")), safe="")

# ── BMS SPECIFIC UTILS ──
def decrypt_data(enc):
    encryption_key = os.getenv("BMS_ENCRYPTION_KEY")
    if not encryption_key:
        raise RuntimeError(
            "BMS_ENCRYPTION_KEY is required when BMS physical-map scraping is enabled."
        )
    decoded = b64decode(enc)
    cipher = AES.new(encryption_key.encode(), AES.MODE_CBC, iv=bytes(16))
    return unpad(cipher.decrypt(decoded), AES.block_size).decode()

def calculate_show_collection(decrypted, price_map):
    header, rows_part = decrypted.split("||")
    rows = rows_part.split("|")
    cat_map = {}
    local_price_map = price_map.copy()
    last_price = 0.0

    for p in header.split("|"):
        parts = p.split(":")
        if len(parts) >= 3:
            cat_map[parts[1]] = parts[2]
            current_price = local_price_map.get(parts[2], 0.0)
            if current_price > 0: last_price = current_price
            elif last_price > 0: local_price_map[parts[2]] = last_price

    seats, booked = {}, {}
    for row in rows:
        if not row: continue
        parts = row.split(":")
        if len(parts) < 3: continue
        block = parts[3][0] if len(parts) > 3 else parts[2][0]
        area = cat_map.get(block)
        if not area: continue
            
        for seat in parts:
            if len(seat) < 2: continue
            status = seat[1]
            if seat[0] == block and status in ("1", "2"):
                seats[area] = seats.get(area, 0) + 1
            if seat[0] == block and status in BOOKED_STATES:
                booked[area] = booked.get(area, 0) + 1

    t_tkts, b_tkts, t_gross, b_gross = 0, 0, 0, 0
    for area, total in seats.items():
        bk = booked.get(area, 0); pr = local_price_map.get(area, 0)
        t_tkts += total; b_tkts += bk
        t_gross += total * pr; b_gross += bk * pr

    occ = round((b_tkts / t_tkts) * 100, 2) if t_tkts else 0
    return t_tkts, b_tkts, t_gross, b_gross, occ, seats, local_price_map

# =============================================================================
# ── 3. CROSS-PLATFORM MERGE LOGIC ────────────────────────────────────────────
# =============================================================================

# ── GEO-DISTANCE & FUZZY VENUE MATCHING UTILS ──

def calculate_distance(lat1, lon1, lat2, lon2):
    """Returns geographical distance in meters between two coordinates."""
    if not all([lat1, lon1, lat2, lon2]):
        return None
    try:
        lat1, lon1, lat2, lon2 = map(float, [lat1, lon1, lat2, lon2])
        R = 6371000  # radius of Earth in meters
        dLat, dLon = math.radians(lat2 - lat1), math.radians(lon2 - lon1)
        a = math.sin(dLat/2)**2 + math.cos(math.radians(lat1)) * math.cos(math.radians(lat2)) * math.sin(dLon/2)**2
        return R * (2 * math.atan2(math.sqrt(a), math.sqrt(1-a)))
    except (ValueError, TypeError):
        return None

VENUE_STOPWORDS = {
    "the","a","an","of","and","at","cinema","cinemas","cinema's","multiplex",
    "theatre","theater","cineplex","screens","screen","by","rd","road","st","street",
    "laser","rgb","dolby","atmos","dts","dtsx","dts-x","surround","digital",
    "projection","projector","barco","sony","christie","imax","plf","hdr",
    "audio","sound","channel","channels","ch","ac","a/c","air","conditioning",
    "seat","seats","sofa","couple","premium","large","format"
}

def normalize_tokens(name: str) -> list[str]:
    s = name.lower()
    s = re.sub(r"\b\d+(?:\.\d+)?\s*(?:k|ch|channels?)?\b", " ", s)
    s = re.sub(r"[^a-z0-9\s]", " ", s)
    return [t for t in s.split() if t and t not in VENUE_STOPWORDS]

def _has_close_match(token: str, other_tokens: set[str], cutoff: int = 82) -> bool:
    for o in other_tokens:
        if fuzz.ratio(token, o) >= cutoff:
            return True
        if _metaphone is not None and len(token) > 3 and len(o) > 3:
            if fuzz.ratio(token, o) >= 60 and (
                fuzz.ratio(_metaphone(token), _metaphone(o)) >= 80
                or _soundex(token) == _soundex(o)
            ):
                return True
    return False

def venue_name_match(name_a: str, name_b: str, threshold: int = 80) -> dict:
    ta, tb = normalize_tokens(name_a), normalize_tokens(name_b)
    if not ta or not tb:
        return {"same": False, "score": 0, "reason": "empty after normalization"}

    a, b = set(ta), set(tb)
    ca = [t for t in a - b if not _has_close_match(t, b)]
    cb = [t for t in b - a if not _has_close_match(t, a)]
    score = max(
        fuzz.token_sort_ratio(" ".join(ta), " ".join(tb)),
        fuzz.token_set_ratio(" ".join(ta), " ".join(tb))
    )

    if ca and cb:
        overlap = len(a & b) / max(len(a), len(b))
        if overlap >= 0.70:
            return {"same": False, "score": int(score), "reason": "soft_conflict"}
        return {"same": False, "score": int(score),
                "reason": f"hard_conflict: {sorted(ca)} vs {sorted(cb)}"}

    return {
        "same": score >= threshold,
        "score": int(score),
        "reason": "token overlap" if score >= threshold else "low overlap"
    }

def load_venue_mapping():
    global VENUE_MAP
    if os.path.exists(VENUE_MAPPING_PATH):
        try:
            with open(VENUE_MAPPING_PATH, encoding='utf-8') as f:
                data = json.load(f)
            
            # Load basic mapping dictionary
            VENUE_MAP = data.get('bms_to_district', {})
            
            # Load detailed match_details metadata for robust ID drift resolution
            match_details = data.get('match_details', [])
            for item in match_details:
                bms_c = item.get('bms_code')
                if bms_c:
                    # 🟢 FIX: Safely migrate a flat string into a dictionary without losing the old dist_id
                    if bms_c in VENUE_MAP and not isinstance(VENUE_MAP[bms_c], dict):
                        old_val = VENUE_MAP[bms_c]
                        VENUE_MAP[bms_c] = {"dist_id": old_val}
                    elif bms_c not in VENUE_MAP:
                        VENUE_MAP[bms_c] = {}
                        
                    # Now safely update with the rich details
                    VENUE_MAP[bms_c].update(item)

            logging.info(f"📍 Loaded venue mapping: {len(VENUE_MAP)} pairs (with match_details metadata)")
        except Exception as e:
            logging.warning(f"⚠️ Could not load venue mapping: {e}")
    else:
        logging.warning("⚠️ Venue mapping file not found. Relying strictly on fuzzy matching.")

def dedup_same_platform(records, source_label):
    seen = {}
    best = []
    dropped = 0
    for r in records:
        sid = r.get("sid", "")
        if source_label == "BMS":
            unique_id = r.get("venue_code", "")
        else:  # District
            unique_id = r.get("cinema_id", "")
        if not sid:
            best.append(r)
            continue
        key = (sid, unique_id)
        if key not in seen:
            seen[key] = len(best)
            best.append(r)
        else:
            dropped += 1
            if r.get("booked_gross", 0) > best[seen[key]].get("booked_gross", 0):
                best[seen[key]] = r
    if dropped:
        logging.info(f"  ♻️  [{source_label}] Post-Dedup removed {dropped} duplicate(s).")
    return best

def _is_same_venue(bms_show, dist_show, match_strength="venue_only"):
    bms_code = str(bms_show.get('venue_code', '')).strip()
    dist_cid = str(dist_show.get('cinema_id', '')).strip()
    
    # Safely extract mapped data (handles both flat strings and rich dicts with dist_id & dist_name)
    mapped_val = VENUE_MAP.get(bms_code)
    if isinstance(mapped_val, dict):
        mapped_cid = str(mapped_val.get("dist_id", "")).strip()
        historical_dist_name = str(mapped_val.get("dist_name", "")).strip()
    else:
        mapped_cid = str(mapped_val or "").strip()
        historical_dist_name = ""

    # 1. Hardcoded ID check (Instant Win)
    if bms_code and dist_cid and mapped_cid == dist_cid: 
        return True, "Venue Map Match"

    # 2. Calculate Distances and Fuzzy Scores EARLY
    b_lat, b_lng = bms_show.get('lat'), bms_show.get('lng')
    d_lat, d_lng = dist_show.get('lat'), dist_show.get('lng')
    dist_meters = calculate_distance(b_lat, b_lng, d_lat, d_lng)

    bms_name = bms_show.get('venue', '')
    dist_name = dist_show.get('venue', '')
    name_match = venue_name_match(bms_name, dist_name)

    # ---------------------------------------------------------
    # 3. SCENARIO A: Give a chance to match District theatre with other fields considering it's CID might've rotated.
    # (We only get here if the dist_cid is completely unclaimed!)
    # ---------------------------------------------------------
    if bms_code in VENUE_MAP and mapped_cid and mapped_cid != dist_cid:
        name_drift_match = False
        if historical_dist_name:
            dist_name_match = venue_name_match(historical_dist_name.lower(), dist_name.lower())
            if dist_name_match['score'] >= 85:
                name_drift_match = True

        geo_valid = dist_meters is not None and dist_meters < 400
        strong_evidence = match_strength in ["strong", "moderate"]

        if name_drift_match and (geo_valid or strong_evidence):
            return True, f"Venue Map ID Drift Match (Historical Name Matched, dist_id rotated: {mapped_cid} -> {dist_cid})"
        else:
            return False, f"Venue Map Conflict (BMS ID mapped to different Dist ID, verification failed)"

    # ---------------------------------------------------------
    # SCENARIO B: The Bodyguard (Hijack Prevention & Fail-Safe)
    # If this District ID is already safely claimed by a DIFFERENT BookMyShow 
    # theatre in our map, we kill the match instantly. 
    # 
    # WHY WE DO THIS: This stops unmapped, random BMS theatres from stealing 
    # District data via fuzzy name matches (e.g., preventing a new "INOX Mall" 
    # from hijacking our mapped "INOX Beach").
    # 
    # WHAT MIGHT FAIL HERE (The Safe Miss): If District completely recycled this ID
    # and gave it to a brand new theatre, this check will intentionally block the merge.
    # It will produce two separate unmerged rows in your report rather than risking 
    # a false positive. You can safely fix the duplicate by updating the map file later.
    # ---------------------------------------------------------
    # Comment this out if we want to trust the fuzzy match. (Recommended to comment out when you observe inflated shows/gross)
    # if dist_cid:
    #     for k, v in VENUE_MAP.items():
    #         existing_cid = str(v.get("dist_id", "")).strip() if isinstance(v, dict) else str(v).strip()
    #         if existing_cid == dist_cid and k != bms_code:
    #             return False, f"Venue Map Conflict (District ID {dist_cid} is already claimed by BMS code {k})"
                
    #     if dist_cid in VENUE_MAP:
    #         mapped_back_to = VENUE_MAP[dist_cid]
    #         if isinstance(mapped_back_to, str) and mapped_back_to != bms_code:
    #             return False, f"Venue Map Conflict (District ID {dist_cid} is already claimed via reverse key)"


    # 4. VETO: Hard conflicting area words (relaxed if we have seat/price evidence)
    if name_match["reason"].startswith("hard_conflict"):
        # If we have strong corroborating seat/price evidence, allow the match anyway
        # But enforce stricter geo-distance based on evidence strength
        # Weak matches (prices only) keep strict veto
        geo_threshold = {
            "strong": 100,      # Price+Seats: very confident, wider tolerance
            "moderate": 50,     # Seat categories: medium confidence, tighter
            "weak": 0,          # Prices only: NO relaxation, strict veto
            "venue_only": 0     # No evidence: veto stands
        }
        if match_strength in ["strong", "moderate"]:
            threshold = geo_threshold.get(match_strength, 0)
            if dist_meters is not None and dist_meters < threshold:
                return True, f"Hard Conflict Relaxed ({match_strength}) + Geo-Distance ({int(dist_meters)}m)"
        return False, f"Vetoed: {name_match['reason']}"

    # 5. Soft conflict: Allow only if both geo and fuzzy strongly agree
    if name_match["reason"] == "soft_conflict":
        if dist_meters is not None and dist_meters < 300 and name_match["score"] >= 75:
            return True, f"Geo + Strong Name ({name_match['score']}%)"
        return False, "Soft conflict"
    
    # 6. VETO: If they are too far apart geographically (e.g. > 2km)
    if dist_meters is not None and dist_meters > 2000:
        return False, f"Vetoed: Geo-Distance ({int(dist_meters)}m)"

    # 7. MATCH: If they are < 500 meters apart and NOT vetoed above
    if dist_meters is not None and dist_meters < 500:
        return True, f"Geo-Distance (<{int(dist_meters)}m)"

    # 8. MATCH: If distance is missing/far, but names are a highly confident match
    if name_match["same"]:
        return True, f"Fuzzy Name ({name_match['score']}%)"

    return False, "No Match"

def merge_data(all_dist_data, all_bms_data):
    all_dist_data = dedup_same_platform(all_dist_data, "District")
    all_bms_data  = dedup_same_platform(all_bms_data,  "BMS")
    merge_started = time.monotonic()
    logging.info(f"🔄 Merging {len(all_dist_data)} District + {len(all_bms_data)} BMS shows...")

    final_data = []
    district_index = defaultdict(list)
    district_sid_index = defaultdict(list)
    for district_index_position, r in enumerate(all_dist_data):
        time_key = r['normalized_show_time']
        district_index[time_key].append((district_index_position, r))
        try:
            district_sid_index[(time_key, r['sid'])].append((district_index_position, r))
        except TypeError:
            pass

    matched_district_positions = set()
    district_seat_values = {}
    district_price_sets = {}
    venue_match_cache = {}
    venue_cache_limit = 50000

    def cached_venue_match(bms_show, district_show, match_strength):
        cache_key = (
            match_strength,
            repr(bms_show.get('venue_code')),
            repr(bms_show.get('lat')),
            repr(bms_show.get('lng')),
            repr(bms_show.get('venue')),
            repr(district_show.get('cinema_id')),
            repr(district_show.get('lat')),
            repr(district_show.get('lng')),
            repr(district_show.get('venue')),
        )
        if cache_key not in venue_match_cache:
            if len(venue_match_cache) >= venue_cache_limit:
                venue_match_cache.clear()
            venue_match_cache[cache_key] = _is_same_venue(
                bms_show, district_show, match_strength=match_strength
            )
        return venue_match_cache[cache_key]

    for bms in all_bms_data:
        key = bms['normalized_show_time']
        candidates = district_index.get(key, [])
        match = None
        match_position = None

        # DYNAMIC SEAT TOLERANCE 
        tolerance = max(5, int(bms.get('total_tickets', 0) * 0.02))

        # ── 1. Exact Match ──
        try:
            exact_candidates = district_sid_index.get((key, bms['sid']), ())
        except TypeError:
            exact_candidates = candidates
        for candidate_position, c in exact_candidates:
            if candidate_position not in matched_district_positions:
                b_lat, b_lng = bms.get('lat'), bms.get('lng')
                d_lat, d_lng = c.get('lat'), c.get('lng')
                dist_meters = calculate_distance(b_lat, b_lng, d_lat, d_lng)
                if dist_meters is not None and dist_meters > 300:
                    continue  # Skip if they are too far apart
                match = c
                match_position = candidate_position
                match['merge_reason'] = 'Exact Match (SID)'
                break

        # ── 2. Strong Deduplication ──
        if not match:
            b_sig = bms.get('price_seat_signature', [])
            for candidate_position, c in candidates:
                if candidate_position in matched_district_positions:
                    continue
                d_sig = c.get('price_seat_signature', [])
                if b_sig and d_sig and len(b_sig) == len(d_sig):
                    if all(bp == dp and abs(bs - ds) <= tolerance for (bp, bs), (dp, ds) in zip(b_sig, d_sig)):
                        is_same, venue_reason = cached_venue_match(bms, c, "strong")
                        if is_same: 
                            match = c
                            match_position = candidate_position
                            match['merge_reason'] = f'Strong (Price & Seats) + {venue_reason}'
                            break
                        
        # ── 3. Moderate Deduplication ──
        if not match:
            b_seats = sorted(bms.get('seat_category_map', {}).values())
            for candidate_position, c in candidates:
                if candidate_position in matched_district_positions:
                    continue
                if candidate_position not in district_seat_values:
                    district_seat_values[candidate_position] = sorted(
                        c.get('seat_category_map', {}).values()
                    )
                d_seats = district_seat_values[candidate_position]
                if b_seats and d_seats and len(b_seats) == len(d_seats):
                    if all(abs(bs - ds) <= tolerance for bs, ds in zip(b_seats, d_seats)):
                        is_same, venue_reason = cached_venue_match(bms, c, "moderate")
                        if is_same:
                            match = c
                            match_position = candidate_position
                            match['merge_reason'] = f'Moderate (Seat Categories) + {venue_reason}'
                            break
                        
        # ── 4. Weak Deduplication ──
        if not match and candidates:
            b_prices = {float(p) for p in bms.get('price_seat_map', {}).keys() if float(p) > 0}
            for candidate_position, c in candidates:
                if candidate_position in matched_district_positions:
                    continue
                if candidate_position not in district_price_sets:
                    district_price_sets[candidate_position] = {
                        float(p) for p in c.get('price_seat_map', {}).keys() if float(p) > 0
                    }
                d_prices = district_price_sets[candidate_position]
                if b_prices == d_prices:
                    is_same, venue_reason = cached_venue_match(bms, c, "weak")
                    if is_same:
                        match = c
                        match_position = candidate_position
                        match['merge_reason'] = f'Weak (Prices) + {venue_reason}'
                        break
                
        # ── 5. Venue-Only Deduplication ──
        if not match and candidates:
            for candidate_position, c in candidates:
                if candidate_position in matched_district_positions:
                    continue
                is_same, venue_reason = cached_venue_match(bms, c, "venue_only")
                if is_same:
                    match = c
                    match_position = candidate_position
                    match['merge_reason'] = f'Venue-Only (Time & Venue) + {venue_reason}'
                    break

        # ── RESOLVE MAP ──
        if match:
            matched_district_positions.add(match_position)

            bms_booked_gross = bms.get('booked_gross', 0)
            dist_booked_gross = match.get('booked_gross', 0)
            
            # 🟢 Strictly define the winning platform objects based on gross (with ticket tie-breakers)
            if bms_booked_gross > dist_booked_gross:
                higher_platform = bms
                lower_platform = match
            elif dist_booked_gross > bms_booked_gross:
                higher_platform = match
                lower_platform = bms
            else:
                # If grosses are identical, break tie with tickets
                if bms.get('booked_tickets', 0) > match.get('booked_tickets', 0):
                    higher_platform = bms
                    lower_platform = match
                else:
                    higher_platform = match
                    lower_platform = bms
            
            comparison_metrics = ('booked_gross', 'total_gross', 'booked_tickets', 'total_tickets')
            for metric in comparison_metrics:
                bms_value = bms.get(metric, 0)
                district_value = match.get(metric, 0)
                
                match[f'bms_{metric}'] = bms_value
                match[f'district_{metric}'] = district_value
                
                # Inherit all metrics directly from the winning platform so tickets and gross never decouple
                match[f'lower_{metric}'] = lower_platform.get(metric, 0)
                match[f'higher_{metric}'] = higher_platform.get(metric, 0)
                
                average = (bms_value + district_value) / 2
                match[f'average_{metric}'] = round(average, 2) if 'gross' in metric else round(average)

            # 🟢 FIXED: Base fields ALWAYS use BMS data for predictability in UI and cumulative JSON.
            # Reports will dynamically apply the MERGE_GROSS_CALCULATION mode later.
            match.update({
                'total_tickets': bms['total_tickets'], 
                'booked_tickets': bms['booked_tickets'], 
                'total_gross': bms['total_gross'], 
                'booked_gross': bms['booked_gross'], 
                'occupancy': bms['occupancy'], 
                'seat_category_map': bms['seat_category_map'], 
                'price_seat_map': bms['price_seat_map'], 
                'seat_signature': bms['seat_signature']
            })
            
            match['bms_sid'] = bms['sid']
            match['district_sid'] = match['sid']
            match['bms_venue_name'] = bms.get('venue', 'Unknown')

            match['language'] = bms['language']
            match['format'] = bms['format']
            match['event_code'] = bms['event_code']
            final_data.append(match)
        else:
            bms['bms_sid'] = bms['sid']
            bms['district_sid'] = None
            final_data.append(bms)

    for sublist in district_index.values():
        for position, show in sublist:
            if position in matched_district_positions:
                continue
            show['bms_sid'] = None
            show['district_sid'] = show['sid']
            final_data.append(show)

    logging.info(
        "✅ Merge complete — %s unified shows in %.1f seconds.",
        len(final_data),
        time.monotonic() - merge_started,
    )
    return final_data


# =============================================================================
# ── 4. BMS EXTRACTION ENGINE ─────────────────────────────────────────────────
# =============================================================================
class FastBmsScraper:
    def __init__(self):
        self.bms_map = self._load_json(BMS_CONFIG_PATH)
        self.bms_processed_count = 0
        self.bms_total = 0
        self.counter_lock = threading.Lock()
        self._sessions = threading.local()

    def _load_json(self, filename):
        if not os.path.exists(filename): return {}
        with open(filename, "r", encoding="utf-8") as f: return json.load(f)

    @staticmethod
    def _session_headers():
        return {
            "accept": "application/json, text/plain, */*",
            "accept-language": "en-US,en;q=0.9",
            "sec-ch-ua": '"Not_A Brand";v="8", "Chromium";v="120", "Google Chrome";v="120"',
            "sec-ch-ua-mobile": "?0",
            "sec-ch-ua-platform": '"Windows"',
            "sec-fetch-dest": "empty",
            "sec-fetch-mode": "cors",
            "sec-fetch-site": "same-origin",
        }

    def _create_session(self):
        session = requests.Session(impersonate="chrome120")
        try:
            session.get(
                "https://in.bookmyshow.com/",
                headers=self._session_headers(),
                timeout=10,
            )
        except Exception:
            pass
        return session

    def _get_session(self):
        session = getattr(self._sessions, "session", None)
        if session is None:
            session = self._create_session()
            self._sessions.session = session
        return session

    def get_bms_single_seat_layout(self, venue_code, session_id):
        url = "https://services-in.bookmyshow.com/doTrans.aspx"
        payload = f"strCommand=GETSEATLAYOUT&strAppCode=WEB&strVenueCode={venue_code}&lngTransactionIdentifier=0&strParam1={session_id}&strParam2=WEB&strParam5=Y&strFormat=json"
        headers = {"Content-Type": "application/x-www-form-urlencoded"}
        try:
            resp = self._get_session().post(url, data=payload, headers=headers, timeout=10)
            data = resp.json().get("BookMyShow", {})
            if data.get("blnSuccess") == "true":
                return data.get("strData"), None
        except Exception as e:
            return None, str(e)
        return None, "Extraction Failed"

    def _get_fallback_event_codes(self, default_event_code, bms_region_code):
        """
        Hits the primary-dynamic endpoint for a city when the default event code 
        returns no shows, extracting all other active language/format event codes.
        """
        url = "https://in.bookmyshow.com/api/movies-data/v4/showtimes-by-event/primary-dynamic"
        params = {"eventCode": default_event_code}
        
        alternative_codes = set()
        
        try:
            _wait_for_bms_cooldown()
            response = self._get_session().get(
                url,
                params=params,
                headers={**self._session_headers(), "x-region-code": bms_region_code},
                timeout=10,
            )
            if response.status_code == 200:
                payload = response.json()
                
                # Safely traverse down to the format selector widgets
                bottom_sheet_data = payload.get("data", {}).get("bottomSheetData", {})
                format_selector = bottom_sheet_data.get("format-selector", {})
                widgets = format_selector.get("widgets", [])
                
                for widget in widgets:
                    # We are only looking for language chip lists (e.g., Hindi, Kannada, Telugu)
                    if widget.get("type") == "chip-list":
                        chips = widget.get("data", [])
                        for chip in chips:
                            additional_data = chip.get("cta", {}).get("additionalData", {})
                            event_code = additional_data.get("eventCode")
                            
                            # Add to set if it exists and isn't our default duplicate
                            if event_code and event_code != default_event_code:
                                alternative_codes.add(event_code)
            elif response.status_code in (403, 429):
                delay = _schedule_bms_cooldown(response, response.status_code, 1)
                logging.info(
                    "BMS fallback endpoint returned %s for %s; pausing BMS requests for %.0f seconds.",
                    response.status_code,
                    bms_region_code,
                    delay,
                )
        except Exception as e:
            logging.debug(f"Error fetching fallback event codes for {bms_region_code}: {e}")
            
        return list(alternative_codes)

    def _fetch_and_parse_shows(self, event_code, bms_code, state, city_name, reporting_city, region, bms_date_format, show_date, meta_map=None, is_retry=False):
        global BMS_RATE_LIMITED_CITIES
        url = "https://in.bookmyshow.com/api/movies-data/showtimes-by-event"
        params = {"appCode": "MOBAND2", "appVersion": "14304", "language": "en", "eventCode": event_code, "regionCode": bms_code, "dateCode": bms_date_format}
        
        parsed_shows = []
        child_events_discovered = {}
        json_data = None
        errorCode = ""

        rate_limited = False
        for attempt in range(1, BMS_MAX_ATTEMPTS + 1):
            try:
                request_headers = {
                    **self._session_headers(),
                    "referer": f"https://in.bookmyshow.com/explore/movies-{bms_code.lower()}",
                    "x-region-code": bms_code,
                }
                _wait_for_bms_cooldown()
                resp = self._get_session().get(
                    url, params=params, headers=request_headers, timeout=15
                )
                if resp.status_code in (403, 429):
                    max_attempts = (
                        BMS_403_MAX_ATTEMPTS
                        if resp.status_code == 403
                        else BMS_MAX_ATTEMPTS
                    )
                    delay = _schedule_bms_cooldown(
                        resp, resp.status_code, attempt
                    )
                    if attempt < max_attempts:
                        logging.info(
                            "BMS returned %s for %s; pausing BMS requests for %.0f seconds before retry %s/%s.",
                            resp.status_code,
                            city_name,
                            delay,
                            attempt + 1,
                            max_attempts,
                        )
                        continue
                    else:
                        logging.info(
                            "BMS remains blocked for %s (%s) after %s attempts; skipping this city.",
                            city_name,
                            resp.status_code,
                            attempt,
                        )
                        BMS_RATE_LIMITED_CITIES.add(city_name + "_RATE_LIMIT_" + f"{resp.status_code}: {resp.text[:100]}")
                        rate_limited = True
                        return parsed_shows, child_events_discovered, rate_limited
                elif resp.status_code == 200:
                    json_data = resp.json()
                    break
                else:
                    errorCode = f"{resp.status_code}: {resp.text[:100]}"
                    BMS_RATE_LIMITED_CITIES.add(city_name + "_NOT_RATE_LIMIT_" + errorCode)
                    return parsed_shows, child_events_discovered, rate_limited
            except Exception as e:
                    logging.debug(f"BMS Unknown Exception fetching {event_code} for {city_name}: {e}")
                    break
                
        if not json_data: 
            BMS_RATE_LIMITED_CITIES.add(city_name + "_NOT_RATE_LIMIT_" + str(errorCode))
            return parsed_shows, child_events_discovered, rate_limited
            
        for sd in json_data.get("ShowDetails", []):
            if sd.get("Date") != bms_date_format: continue
            
            if not meta_map:
                event_info = sd.get("Event", {})
                for child in event_info.get("ChildEvents", []):
                    ecode = child.get("EventCode")
                    if ecode:
                        child_events_discovered[ecode] = {
                            "language": child.get("EventLang") or DEFAULT_LANGUAGE,
                            "format": child.get("EventDimension", "2D")
                        }
            
            active_meta_map = meta_map if meta_map else child_events_discovered
            
            for venue in sd.get("Venues", []):
                venue_name = venue.get("VenueName", "Unknown")
                venue_code = venue.get("VenueCode", "N/A")
                
                v_lat = venue.get("Lat")
                v_lng = venue.get("Lng")
                
                for show in venue.get("ShowTimes", []):
                    sid = show.get("SessionId", "")
                    show_time = show.get("ShowTime", "")
                    if not sid: continue
                    
                    key = (str(sid), str(venue_code or ""))
                    with bms_lock:
                        if key in _global_bms_sids:
                            continue
                        _global_bms_sids.add(key)

                    evt_code = show.get("EventCode", event_code)
                    meta = active_meta_map.get(evt_code) or {}

                    t_tkts, b_tkts, p_gross, b_gross = 0, 0, 0, 0
                    fallback_seat_map = defaultdict(int)
                    fallback_price_seat_map = defaultdict(int)
                    price_map = {}
                    
                    pre_flight_total = 0
                    pre_flight_booked = 0
                    
                    for cat in show.get("Categories", []):
                        tot = int(cat.get("MaxSeats", 0) or 0)
                        av = int(cat.get("SeatsAvail", 0) or 0)
                        if tot == 0: continue
                        bk = max(0, tot - av)
                        pr = float(cat.get("CurPrice", 0) or 0)
                        lbl = cat.get("PriceDesc", "Standard")
                        price_map[cat.get("PriceCatCode", lbl)] = pr
                        
                        pre_flight_total += tot
                        pre_flight_booked += bk
                        
                        fallback_seat_map[lbl] += tot
                        fallback_price_seat_map[float(pr)] += tot
                        t_tkts += tot; b_tkts += bk
                        p_gross += tot * pr; b_gross += bk * pr

                    if t_tkts == 0: continue

                    seat_map = fallback_seat_map
                    price_seat_map = fallback_price_seat_map
                    ps_list = sorted(price_seat_map.items())

                    needs_deep_scrape = USE_PHYSICAL_MAP_BMS
                    if USE_PHYSICAL_MAP_BMS and (pre_flight_booked == 0 or pre_flight_booked == pre_flight_total):
                        needs_deep_scrape = False

                    if needs_deep_scrape:
                        enc, _ = self.get_bms_single_seat_layout(venue_code, sid)
                        if enc:
                            try:
                                dec = decrypt_data(enc)
                                res = calculate_show_collection(dec, price_map)
                                if res[0] > 0:
                                    t_tkts, b_tkts, p_gross, b_gross = res[0], res[1], res[2], res[3]
                                    seat_map = res[5]
                                    final_price_map = res[6]
                                    
                                    ps_map = defaultdict(int)
                                    for ac, count in seat_map.items():
                                        ps_map[float(final_price_map.get(ac, price_map.get(ac, 0)))] += count
                                    price_seat_map = dict(ps_map)
                                    ps_list = sorted(price_seat_map.items())
                            except Exception: pass

                    parsed_shows.append({
                        "source": "BookMyShow", "state": state, "city": reporting_city, "region": region, "venue": venue_name,
                        "venue_code": venue_code, "sid": sid, "bms_sid": sid, "district_sid": None,
                        "showTime": show_time, "normalized_show_time": normalize_bms_time(show_date, show_time),
                        "total_tickets": t_tkts, "booked_tickets": b_tkts,
                        "total_gross": round(p_gross, 2), "booked_gross": round(b_gross, 2),
                        "occupancy": min(100, round((b_tkts / t_tkts) * 100, 2)) if t_tkts else 0,
                        "seat_category_map": dict(seat_map), "price_seat_map": dict(price_seat_map),
                        "price_seat_signature": ps_list, "seat_signature": build_seat_signature(seat_map),
                        "language": meta.get("language") or DEFAULT_LANGUAGE,
                        "format": meta.get("format") or "2D", "event_code": evt_code,
                        "lat": v_lat, "lng": v_lng
                    })
        return parsed_shows, child_events_discovered, rate_limited

    def scrape_bms_city_full(self, base_event_code, bms_code, state, city_name, region, show_date):
        reporting_city = get_normalized_city_name_bms(state, city_name)
        bms_date_format = show_date.replace("-", "") 
        all_city_results = []
        processed_codes = set([base_event_code])
        
        base_results, discovered_children, rate_limited = self._fetch_and_parse_shows(
            base_event_code, bms_code, state, city_name, reporting_city, region, bms_date_format, show_date
        )
        all_city_results.extend(base_results)

        # --- DYNAMIC FALLBACK LOGIC ---
        if not rate_limited and not all_city_results and not discovered_children:
            fallback_codes = self._get_fallback_event_codes(base_event_code, bms_code)
            for alt_code in fallback_codes:
                if alt_code in processed_codes: continue
                processed_codes.add(alt_code)
                
                alt_results, alt_discovered, rate_limited = self._fetch_and_parse_shows(
                    alt_code, bms_code, state, city_name, reporting_city, region, bms_date_format, show_date
                )
                all_city_results.extend(alt_results)
                discovered_children.update(alt_discovered)
                if rate_limited:
                    break
        # ------------------------------
        
        for child_code, meta in discovered_children.items():
            if rate_limited:
                break
            if child_code in processed_codes: continue
            processed_codes.add(child_code)
            
            child_results, _, rate_limited = self._fetch_and_parse_shows(
                child_code, bms_code, state, city_name, reporting_city, region, bms_date_format, show_date, meta_map=discovered_children
            )
            all_city_results.extend(child_results)
            
        with self.counter_lock:
            self.bms_processed_count += 1
            gross = sum(r.get('booked_gross', 0) for r in all_city_results)
            mode_tag = "DEEP" if USE_PHYSICAL_MAP_BMS else "FAST"
            fmt_count = len(processed_codes)
            logging.info(f" ✅ [BMS-{mode_tag}] [{self.bms_processed_count}/{self.bms_total}] {city_name:<15} ({fmt_count} Formats) -> {reporting_city:<15} | Shows: {len(all_city_results):<3} | Gross: ₹{gross:<10,.0f}")
            
        return all_city_results

    def execute_pipeline(self):
        all_bms_data = []
        
        # 1. Flatten all targets into a single list
        all_cities = []
        for state in TARGET_STATES:
            for city in self.bms_map.get(state, []):
                if city.get("bms_code"):
                    all_cities.append((state, city))
                    
        self.bms_total = len(all_cities)
        mode_tag = "DEEP" if USE_PHYSICAL_MAP_BMS else "FAST"
        logging.info(f"🚀 Deploying High-Speed Parallel BMS Pipeline (Mode: {mode_tag}) for {self.bms_total} total cities with {BMS_WORKERS} workers...")

        # 2. Blast through all cities in parallel, no chunks, no forced sleeps
        tasks = []
        with ThreadPoolExecutor(max_workers=BMS_WORKERS) as executor:
            for state, city in all_cities:
                tasks.append(executor.submit(
                    self.scrape_bms_city_full, BMS_EVENT_CODE, city["bms_code"], state, city["name"], city.get("region") or city["name"], SHOW_DATE
                ))
            
            for future in tasks:
                res = future.result()
                if res: 
                    all_bms_data.extend(res)
                
        return all_bms_data


# =============================================================================
# ── 5. DISTRICT EXTRACTION ENGINE (DIRECT V5 API) ────────────────────────────
# =============================================================================
class FastDistrictScraper:
    # Rotate across realistic browser TLS fingerprints & matching sec-ch-ua headers
    BROWSER_PROFILES = [
        ("chrome120", '"Not_A Brand";v="8", "Chromium";v="120", "Google Chrome";v="120"', '"Windows"'),
        ("chrome124", '"Chromium";v="124", "Google Chrome";v="124", "Not-A.Brand";v="99"', '"Windows"'),
        ("chrome131", '"Google Chrome";v="131", "Chromium";v="131", "Not_A Brand";v="24"', '"macOS"'),
        ("chrome119", '"Google Chrome";v="119", "Chromium";v="119", "Not?A_Brand";v="24"', '"Windows"'),
        ("edge101", '" Not A;Brand";v="99", "Chromium";v="101", "Microsoft Edge";v="101"', '"Windows"'),
    ]
    # Proactively rotate session + guest token before District's ~60-request per-token threshold
    MAX_REQUESTS_PER_SESSION = 25

    def __init__(self):
        self.district_map = self._load_json(DISTRICT_CONFIG_PATH)
        self.district_processed_count = 0
        self.district_total = 0
        self.counter_lock = threading.Lock()
        self._sessions = threading.local()

    def _load_json(self, filename):
        if not os.path.exists(filename): return {}
        with open(filename, "r", encoding="utf-8") as f: return json.load(f)

    def _session_headers(self, city_slug: str = "", city_name: str = "", lat: str = "0", lng: str = "0"):
        profile = getattr(self._sessions, "profile", self.BROWSER_PROFILES[0])
        _, sec_ch_ua, platform = profile
        headers = {
            "accept": "application/json, text/plain, */*",
            "accept-language": "en-US,en;q=0.9",
            "referer": f"https://www.district.in/movies/{DISTRICT_MOVIE_NAME}-movie-tickets-in-{city_slug}-MV{DISTRICT_MOVIE_ID}" if city_slug else "https://www.district.in/",
            "sec-ch-ua": sec_ch_ua,
            "sec-ch-ua-mobile": "?0",
            "sec-ch-ua-platform": platform,
            "sec-fetch-dest": "empty",
            "sec-fetch-mode": "cors",
            "sec-fetch-site": "same-origin",
            "x-guest-token": get_persistent_guest_token(),
        }
        if city_slug and city_name:
            headers["cookie"] = f"location={_build_location_cookie(city_slug, city_name, lat, lng)}"
        return headers

    def _create_session(self):
        # Always mint a fresh x-guest-token whenever a session is created or rotated
        reset_persistent_guest_token()
        profile = random.choice(self.BROWSER_PROFILES)
        self._sessions.profile = profile
        self._sessions.req_count = 0
        try:
            session = requests.Session(impersonate=profile[0])
        except Exception:
            session = requests.Session(impersonate="chrome120")
        return session

    def _get_session(self):
        session = getattr(self._sessions, "session", None)
        req_count = getattr(self._sessions, "req_count", 0)
        # Proactively rotate session + guest token before hitting District's per-token WAF cap
        if session is None or req_count >= self.MAX_REQUESTS_PER_SESSION:
            if session is not None:
                try:
                    session.close()
                except Exception:
                    pass
            session = self._create_session()
            self._sessions.session = session
        self._sessions.req_count = getattr(self._sessions, "req_count", 0) + 1
        return session

    def _refresh_session(self):
        """Replace the current worker's browser session AND guest token after a 403/429 block."""
        session = getattr(self._sessions, "session", None)
        if session is not None:
            try:
                session.close()
            except Exception:
                pass
        self._sessions.session = self._create_session()

    def process_district_show(self, venue_name, session_data, state, city_name, reporting_city, region, show_date, current_language):
        normalized_time = district_gmt_to_ist(session_data.get('showTime', ''))
        
        # Cross-midnight drop fix
        dt_part = normalized_time.split(" ")[0] if " " in normalized_time else normalized_time
        if dt_part != show_date: 
            return None
            
        sid, cid = session_data.get('sid'), session_data.get('cid')

        # Pre-Scrape Deduplication
        key = (str(sid), str(cid or ""))
        with district_lock:
            if key in _global_district_sids:
                return None
            _global_district_sids.add(key)
            
        price_map = {area.get('code'): float(area.get('price', 0)) for area in session_data.get('areas', [])}
        
        b_gross, p_gross, b_tkts, t_tkts = 0, 0, 0, 0
        seat_map = defaultdict(int)
        price_seat_map = defaultdict(int)
        
        # Fast Toggle Pre-flight Check
        pre_flight_total = 0
        pre_flight_booked = 0
        for a in session_data.get('areas', []):
            tot = int(a.get('sTotal') or a.get('seatsTotal') or 0)
            av = int(a.get('sAvail') or a.get('seatsAvail') or 0)
            pre_flight_total += tot
            pre_flight_booked += max(0, tot - av)
            
        if pre_flight_total == 0: 
            return None
            
        needs_deep_scrape = USE_PHYSICAL_MAP_DISTRICT
        if USE_PHYSICAL_MAP_DISTRICT and (pre_flight_booked == 0 or pre_flight_booked == pre_flight_total):
            needs_deep_scrape = False

        # Hit Hidden Seat API if needed
        layout_res = None
        if needs_deep_scrape and cid and sid:
            try:
                resp = self._get_session().post(
                    "https://www.district.in/gw/consumer/movies/v1/select-seat",
                    params={"version": "3", "site_id": "1", "channel": "mweb", "child_site_id": "1", "platform": "district"},
                    json={"cinemaId": int(cid), "sessionId": str(sid)},
                    headers={
                        **self._session_headers(),
                        "Content-Type": "application/json",
                        "x-guest-token": get_persistent_guest_token(),
                        "Origin": "https://www.district.in",
                    },
                    timeout=10
                )
                if resp.status_code == 200: layout_res = resp.json()
            except Exception: pass

        if layout_res and 'seatLayout' in layout_res:
            code_to_label = {area['code']: area['label'] for area in session_data.get('areas', [])}
            for area in layout_res['seatLayout'].get('colAreas', {}).get('objArea', []):
                area_code = area.get('AreaCode')
                price = float(area.get('AreaPrice', price_map.get(area_code, 0)))
                label = code_to_label.get(area_code, area_code)
                for row in area.get('objRow', []):
                    for seat in row.get('objSeat', []):
                        t_tkts += 1; p_gross += price
                        seat_map[label] += 1
                        price_seat_map[float(price)] += 1
                        if str(seat.get('SeatStatus')) not in ('0', '0.0'):
                            b_tkts += 1; b_gross += price
        else:
            for a in session_data.get('areas', []):
                tot = int(a.get('sTotal') or a.get('seatsTotal') or 0)
                av = int(a.get('sAvail') or a.get('seatsAvail') or 0)
                pr = float(a.get('price', 0))
                bk = tot - av
                seat_map[a.get('label', 'Standard')] += tot
                price_seat_map[float(pr)] += tot
                b_tkts += bk; t_tkts += tot
                b_gross += bk * pr; p_gross += tot * pr

        if t_tkts == 0: return None
        ps_list = sorted(price_seat_map.items())

        actual_fmt = session_data.get("scrnFmt", "Unknown")
        actual_lang = current_language

        return {
            "source": "District", "state": state, "city": reporting_city, "region": region, "venue": venue_name,
            "cinema_id": str(cid) if cid else "", "sid": str(sid), "district_sid": str(sid), "bms_sid": None,
            "showTime": session_data.get('showTime', ''), "normalized_show_time": normalized_time, 
            "total_tickets": abs(t_tkts), "booked_tickets": min(abs(b_tkts), abs(t_tkts)),
            "total_gross": abs(p_gross), "booked_gross": min(abs(int(b_gross)), abs(int(p_gross))),
            "occupancy": min(100, round((b_tkts / t_tkts) * 100, 2)) if t_tkts else 0,
            "seat_category_map": dict(seat_map), "price_seat_map": dict(price_seat_map),
            "price_seat_signature": ps_list, "seat_signature": build_seat_signature(seat_map),
            "language": actual_lang,
            "format": actual_fmt,
            "event_code": str(cid)
        }

    def _fetch_and_parse_shows(self, dist_slug, mv_id, movie_code, city_slug, state, city_name, reporting_city, region, show_date, lat="0", lng="0", is_retry=False):
        global DISTRICT_RATE_LIMITED_CITIES
        url = "https://www.district.in/gw/consumer/movies/v5/movie"
        params = {
            "platform": "district",
            "movieCode": movie_code,
            "city_key": city_slug,
            "content_id": mv_id,
            "date": show_date,
            "latitude": str(lat),
            "longitude": str(lng),
        }

        results = []
        discovered_formats = {}
        active_movie_codes = set()
        errorCode = ""
        json_data = None

        # Micro-jitter prevents synchronized bursts across workers without slowing overall runtime
        time.sleep(random.uniform(0.05, 0.14))

        # High-speed retry logic: on 403/429, rotate session identity + guest token instantly
        for attempt in range(1, RETRY_COUNT + 1):
            try:
                resp = self._get_session().get(
                    url, params=params, headers=self._session_headers(city_slug, city_name, str(lat), str(lng)), timeout=15
                )
                if resp.status_code in (403, 429):
                    if attempt < RETRY_COUNT:
                        logging.info(f"🟪🟪⚠️ District Rate Limited for {city_name} ({resp.status_code}). Rotating session & token (Attempt {attempt}/{RETRY_COUNT})...")
                        self._refresh_session()
                        time.sleep(DISTRICT_SLEEPTIME * attempt + random.uniform(0.2, 0.8))
                        continue
                    else:
                        logging.info(f"🟪🟪❌ District Rate Limited for {city_name} ({resp.status_code}) after {RETRY_COUNT} attempts. Skipping.") 
                        DISTRICT_RATE_LIMITED_CITIES.add(city_name + "_RATE_LIMIT_" + f"{resp.status_code}: {resp.text[:100]}")
                        return results, discovered_formats, active_movie_codes
                elif resp.status_code == 200:
                    json_data = resp.json()
                    break
                elif resp.status_code == 204:
                    return results, discovered_formats, active_movie_codes
                elif resp.status_code in (400, 404) and ("Content not found" in resp.text or '"code":32' in resp.text.replace(" ", "")):
                    # Normal response when the movie is not playing / not listed in this city on District
                    return results, discovered_formats, active_movie_codes
                else:
                    errorCode = f"{resp.status_code}: {resp.text[:100]}"
                    DISTRICT_RATE_LIMITED_CITIES.add(city_name + "_NOT_RATE_LIMIT_" + errorCode)
                    return results, discovered_formats, active_movie_codes
            except Exception as e:
                    logging.debug(f"District Unknown Exception fetching {city_name} : {e}")
                    break

        if not json_data:
            if errorCode:
                DISTRICT_RATE_LIMITED_CITIES.add(city_name + "_NOT_RATE_LIMIT_" + errorCode)
            return results, discovered_formats, active_movie_codes

        # Direct V5 API returns meta and pageData at top level (with fallback for nested structures)
        session_data_node = json_data if ("pageData" in json_data or "meta" in json_data) else None
        if session_data_node is None:
            sessions = json_data.get('props', {}).get('pageProps', {}).get('data', {}).get('serverState', {}).get('movieSessions', {})
            if sessions:
                key = list(sessions.keys())[0]
                session_data_node = sessions[key]

        if session_data_node:
            meta_node = session_data_node.get('meta') or {}
            page_data_node = session_data_node.get('pageData') or {}

            # 1. Discover all format/language movieCodes inside V5 API JSON
            lower_format_map = {}
            for bucket in (meta_node.get('filterBuckets') or []):
                if bucket.get('bucketKey') == 'language':
                    for b in (bucket.get('buckets') or []):
                        if b.get('key'):
                            raw_key = str(b['key']).strip()
                            lang_title = b.get('title', 'Unknown')
                            discovered_formats[raw_key] = lang_title
                            lower_format_map[raw_key.lower()] = lang_title

            # 2. Combine nearbyCinemas + farCinemas
            cinemas = list(page_data_node.get('nearbyCinemas') or [])
            far_cinemas = page_data_node.get('farCinemas') or []

            if far_cinemas:
                cinemas.extend(far_cinemas)

            # 3. Identify which movieCode (mcd) this response actually served
            for cin in cinemas:
                for s in (cin.get('sessions') or []) + (cin.get('extraSessions') or []):
                    s_mcd = str(s.get('mcd') or '').strip().lower()
                    if s_mcd:
                        active_movie_codes.add(s_mcd)

            # Fallback if no sessions had mcd: check meta.movieLanguage against discovered_formats
            movie_meta = meta_node.get('movie') or {}
            meta_lang = meta_node.get('movieLanguage') or movie_meta.get('language')
            if meta_lang and str(meta_lang).lower() == "unknown":
                meta_lang = None
            if not active_movie_codes and meta_lang:
                for k_low, title in lower_format_map.items():
                    if title.lower() == str(meta_lang).strip().lower():
                        active_movie_codes.add(k_low)

            # Determine fallback language label for this response
            current_language = lower_format_map.get(movie_code.lower()) if movie_code else None
            if current_language and current_language.lower() == "unknown":
                current_language = None
            if not current_language and len(active_movie_codes) == 1:
                only_mcd = next(iter(active_movie_codes))
                current_language = lower_format_map.get(only_mcd)
                if current_language and current_language.lower() == "unknown":
                    current_language = None
            if not current_language:
                languages_list = movie_meta.get('languages') or []
                if meta_lang:
                    current_language = meta_lang
                elif len(languages_list) == 1:
                    current_language = languages_list[0] or DEFAULT_LANGUAGE
                else:
                    current_language = movie_meta.get('primary_language') or DEFAULT_LANGUAGE

            for cin in cinemas:
                cinema_info = cin.get('cinemaInfo') or {}
                actual_cinema_city = str(cinema_info.get('city') or '')
                if not ALLOW_NEIGHBOUR_AREAS:
                    if actual_cinema_city.lower() != city_slug.lower() and actual_cinema_city.lower() != city_name.lower():
                        continue

                venue_name = cinema_info.get('name', 'Unknown')
                cid = cin.get('id', '')

                c_lat = cinema_info.get('latitude')
                c_lng = cinema_info.get('longitude')

                all_cin_sessions = list(cin.get('sessions') or [])
                extra_cin_sessions = cin.get('extraSessions') or []
                if extra_cin_sessions:
                    all_cin_sessions.extend(extra_cin_sessions)

                for s in all_cin_sessions:
                    s['cid'] = cid
                    s_mcd = str(s.get('mcd') or '').strip().lower()
                    session_lang = lower_format_map.get(s_mcd) or current_language
                    show_data = self.process_district_show(venue_name, s, state, city_name, reporting_city, region, show_date, session_lang)
                    if show_data: 
                        show_data['lat'] = c_lat
                        show_data['lng'] = c_lng
                        results.append(show_data)

        return results, discovered_formats, active_movie_codes

    def scrape_district_city(self, dist_slug, mv_id, base_movie_code, city_slug, state, city_name, region, show_date, lat="0", lng="0"):
        reporting_city = get_normalized_city_name_dist(state, city_name)
        all_city_results = []
        visited_movie_codes = set()

        initial_code = base_movie_code if base_movie_code else "abc"

        # 1. Hit first request with dummy movieCode="abc" -> resolves to city's default format/language
        base_results, discovered_formats, active_mcds = self._fetch_and_parse_shows(
            dist_slug, mv_id, initial_code, city_slug, state, city_name, reporting_city, region, show_date, lat=lat, lng=lng
        )
        all_city_results.extend(base_results)
        visited_movie_codes.add(initial_code.lower())
        visited_movie_codes.update(active_mcds)

        # 2. Loop through remaining unvisited movieCodes from discovered_formats
        for child_movie_code, _ in discovered_formats.items():
            if child_movie_code.lower() in visited_movie_codes:
                continue
            visited_movie_codes.add(child_movie_code.lower())

            child_results, _, child_mcds = self._fetch_and_parse_shows(
                dist_slug, mv_id, child_movie_code, city_slug, state, city_name, reporting_city, region, show_date, lat=lat, lng=lng
            )
            all_city_results.extend(child_results)
            visited_movie_codes.update(child_mcds)

        with self.counter_lock:
            self.district_processed_count += 1
            gross = sum(r.get('booked_gross', 0) for r in all_city_results)
            mode_tag = "DEEP" if USE_PHYSICAL_MAP_DISTRICT else "FAST"
            fmt_count = max(1, len(discovered_formats)) if discovered_formats else 1
            logging.info(f" ✅ [Dist-{mode_tag}] [{self.district_processed_count}/{self.district_total}] {city_name:<15} ({fmt_count} Formats) -> {reporting_city:<15} | Shows: {len(all_city_results):<3} | Gross: ₹{gross:<10,.0f}")

        return all_city_results

    def execute_pipeline(self):
        all_dist_data = []
        all_cities = []
        for state in TARGET_STATES:
            for city in self.district_map.get(state, []):
                if city.get("slug"):
                    all_cities.append((state, city))
                    
        self.district_total = len(all_cities)
        
        mode_tag = "DEEP (Physical Maps)" if USE_PHYSICAL_MAP_DISTRICT else "FAST (V5 API Aggregates)"
        
        logging.info(f"🚀 Deploying High-Speed Parallel District V5 API Pipeline - Mode: {mode_tag} | Total Cities: {self.district_total} with {DISTRICT_WORKERS} workers...")

        dist_slug = f"{DISTRICT_MOVIE_NAME}-movie-tickets"

        for batch_start in range(0, len(all_cities), DISTRICT_CHUNK_SIZE):
            batch = all_cities[batch_start:batch_start + DISTRICT_CHUNK_SIZE]
            batch_number = batch_start // DISTRICT_CHUNK_SIZE + 1
            batch_end = min(batch_start + len(batch), self.district_total)
            logging.info(
                f"📦 Processing District Batch {batch_number} "
                f"(Cities {batch_start + 1} to {batch_end})..."
            )

            tasks = []
            with ThreadPoolExecutor(max_workers=DISTRICT_WORKERS) as executor:
                for state, city in batch:
                    tasks.append(executor.submit(
                        self.scrape_district_city,
                        dist_slug, DISTRICT_MOVIE_ID, "abc",
                        city["slug"], state, city["name"],
                        city.get("region") or city["name"], SHOW_DATE,
                        city.get("lat", "0"), city.get("long", "0")
                    ))

                for future in tasks:
                    res = future.result()
                    if res:
                        all_dist_data.extend(res)

            if batch_end < self.district_total:
                logging.info(
                    "⏸️ District Batch complete. Pausing for "
                    f"{DISTRICT_BATCH_PAUSE} seconds..."
                )
                time.sleep(DISTRICT_BATCH_PAUSE)

        return all_dist_data


# =============================================================================
# ── 6. REPORT EXPORTING ──────────────────────────────────────────────────────
# =============================================================================
def generate_consolidated_excel(all_results, filename):
    wb = Workbook()
    reports_dir = "reports"
    os.makedirs(reports_dir, exist_ok=True)

    ws_kpi = wb.active
    ws_kpi.title = "KPI Summary"
    ws_state = wb.create_sheet(title="State Wise")
    ws_region = wb.create_sheet(title="Region Wise")
    ws_city = wb.create_sheet(title="City Wise")
    ws_theatre = wb.create_sheet(title="Theatre Wise")
    ws_show = wb.create_sheet(title="Show Wise")
    ws_lang = wb.create_sheet(title="Language Wise")
    ws_fmt = wb.create_sheet(title="Format Wise")

    global_stats = {"shows": 0, "t_seats": 0, "b_seats": 0, "p_gross": 0.0, "b_gross": 0.0}
    unique_states, unique_cities, unique_theatres = set(), set(), set()
    state_map, city_map, region_map, theatre_map, lang_map, format_map = {}, {}, {}, {}, {}, {}
    state_city_tracker = defaultdict(set)
    state_theatre_tracker = defaultdict(set)
    city_theatre_tracker = defaultdict(set)
    region_theatre_tracker = defaultdict(set)

    def blank_metric():
        return {"shows": 0, "t_seats": 0, "b_seats": 0, "p_gross": 0.0, "b_gross": 0.0}

    for r in all_results:
        st = r.get("state", "Unknown")
        ct = r.get("city", "Unknown")
        region = r.get("region") or ct
        th = r.get("venue", "Unknown")
        lang = r.get("language", DEFAULT_LANGUAGE)
        fmt = r.get("format", "2D")
        
        t_seats = int(r.get("total_tickets", 0) or 0)
        b_seats = int(r.get("booked_tickets", 0) or 0)
        p_gross = float(r.get("total_gross", 0.0) or 0.0)
        b_gross = float(r.get("booked_gross", 0.0) or 0.0)

        global_stats["shows"] += 1; global_stats["t_seats"] += t_seats; global_stats["b_seats"] += b_seats
        global_stats["p_gross"] += p_gross; global_stats["b_gross"] += b_gross
        unique_states.add(st); unique_cities.add((st, ct)); unique_theatres.add(th)

        if st not in state_map: state_map[st] = blank_metric()
        state_map[st]["shows"] += 1; state_map[st]["t_seats"] += t_seats; state_map[st]["b_seats"] += b_seats
        state_map[st]["p_gross"] += p_gross; state_map[st]["b_gross"] += b_gross
        state_city_tracker[st].add(ct); state_theatre_tracker[st].add(th)

        region_key = (st, region)
        if region_key not in region_map: region_map[region_key] = blank_metric()
        region_map[region_key]["shows"] += 1; region_map[region_key]["t_seats"] += t_seats; region_map[region_key]["b_seats"] += b_seats
        region_map[region_key]["p_gross"] += p_gross; region_map[region_key]["b_gross"] += b_gross
        region_theatre_tracker[region_key].add(th)
        
        city_key = (st, region, ct)
        if city_key not in city_map: city_map[city_key] = blank_metric()
        city_map[city_key]["shows"] += 1; city_map[city_key]["t_seats"] += t_seats; city_map[city_key]["b_seats"] += b_seats
        city_map[city_key]["p_gross"] += p_gross; city_map[city_key]["b_gross"] += b_gross
        city_theatre_tracker[city_key].add(th)

        theatre_key = (st, region, ct, th)
        if theatre_key not in theatre_map: theatre_map[theatre_key] = blank_metric()
        theatre_map[theatre_key]["shows"] += 1; theatre_map[theatre_key]["t_seats"] += t_seats; theatre_map[theatre_key]["b_seats"] += b_seats
        theatre_map[theatre_key]["p_gross"] += p_gross; theatre_map[theatre_key]["b_gross"] += b_gross

        if lang not in lang_map: lang_map[lang] = blank_metric()
        lang_map[lang]["shows"] += 1; lang_map[lang]["t_seats"] += t_seats; lang_map[lang]["b_seats"] += b_seats
        lang_map[lang]["p_gross"] += p_gross; lang_map[lang]["b_gross"] += b_gross

        if fmt not in format_map: format_map[fmt] = blank_metric()
        format_map[fmt]["shows"] += 1; format_map[fmt]["t_seats"] += t_seats; format_map[fmt]["b_seats"] += b_seats
        format_map[fmt]["p_gross"] += p_gross; format_map[fmt]["b_gross"] += b_gross

    ws_kpi.append(["KPI Metric", "Value"])
    kpi_occ = round((global_stats["b_seats"] / global_stats["t_seats"]) * 100, 2) if global_stats["t_seats"] else 0.0
    ws_kpi.append(["Total Booked Gross", round(global_stats["b_gross"], 2)])
    ws_kpi.append(["Total Potential Gross", round(global_stats["p_gross"], 2)])
    ws_kpi.append(["Overall Occupancy %", kpi_occ])
    ws_kpi.append(["Total Tickets Sold", global_stats["b_seats"]])
    ws_kpi.append(["Total Capacity (Seats)", global_stats["t_seats"]])
    ws_kpi.append(["Total Active Shows", global_stats["shows"]])
    ws_kpi.append(["Total Tracked Theatres", len(unique_theatres)])
    ws_kpi.append(["Total Tracked Cities", len(unique_cities)])
    ws_kpi.append(["Total Tracked States", len(unique_states)])

    ws_state.append(["State", "Cities Count", "Theatres Count", "Shows", "Total Seats", "Booked Seats", "Total Gross", "Booked Gross", "Occ %"])
    for st, d in sorted(state_map.items()):
        occ = round((d["b_seats"] / d["t_seats"]) * 100, 2) if d["t_seats"] else 0.0
        ws_state.append([st, len(state_city_tracker[st]), len(state_theatre_tracker[st]), d["shows"], d["t_seats"], d["b_seats"], round(d["p_gross"], 2), round(d["b_gross"], 2), occ])

    ws_region.append(["State", "Region", "Theatres Count", "Shows", "Total Seats", "Booked Seats", "Total Gross", "Booked Gross", "Occ %"])
    for (st, region), d in sorted(region_map.items(), key=lambda x: (x[0][0], x[0][1])):
        occ = round((d["b_seats"] / d["t_seats"]) * 100, 2) if d["t_seats"] else 0.0
        ws_region.append([st, region, len(region_theatre_tracker[(st, region)]), d["shows"], d["t_seats"], d["b_seats"], round(d["p_gross"], 2), round(d["b_gross"], 2), occ])

    ws_city.append(["State", "Region", "City", "Theatres Count", "Shows", "Total Seats", "Booked Seats", "Total Gross", "Booked Gross", "Occ %"])
    for (st, region, ct), d in sorted(city_map.items(), key=lambda x: (x[0][0], x[0][1], x[0][2])):
        occ = round((d["b_seats"] / d["t_seats"]) * 100, 2) if d["t_seats"] else 0.0
        ws_city.append([st, region, ct, len(city_theatre_tracker[(st, region, ct)]), d["shows"], d["t_seats"], d["b_seats"], round(d["p_gross"], 2), round(d["b_gross"], 2), occ])

    ws_theatre.append(["State", "Region", "City", "Theatre Name", "Shows", "Total Seats", "Booked Seats", "Total Gross", "Booked Gross", "Occ %"])
    for (st, region, ct, th), d in sorted(theatre_map.items(), key=lambda x: (x[0][0], x[0][1], x[0][2], x[0][3])):
        occ = round((d["b_seats"] / d["t_seats"]) * 100, 2) if d["t_seats"] else 0.0
        ws_theatre.append([st, region, ct, th, d["shows"], d["t_seats"], d["b_seats"], round(d["p_gross"], 2), round(d["b_gross"], 2), occ])

    ws_show.append(["Source", "State", "Region", "City", "Theatre Name", "Show Time", "Language", "Format", "Total Seats", "Booked Seats", "Total Gross", "Booked Gross", "Occ %", "Merge Reason"])
    for r in sorted(all_results, key=lambda x: (x.get("state"), x.get("region") or x.get("city"), x.get("city"), x.get("venue"), x.get("normalized_show_time"))):
        
        # Optional: Format it to a readable 12-hour AM/PM format for the report
        clean_time = r.get("normalized_show_time", "")
        if len(clean_time) == 16:
            dt_obj = datetime.strptime(clean_time, "%Y-%m-%d %H:%M")
            clean_time = dt_obj.strftime("%I:%M %p")

        ws_show.append([
            r.get("source"), r.get("state"), r.get("region") or r.get("city"), r.get("city"), r.get("venue"), clean_time,
            r.get("language"), r.get("format"), r.get("total_tickets", 0), r.get("booked_tickets", 0),
            round(r.get("total_gross", 0.0), 2), round(r.get("booked_gross", 0.0), 2),
            round(r.get("occupancy", 0.0), 2), r.get("merge_reason", "")
        ])

    ws_lang.append(["Language", "Shows", "Total Seats", "Booked Seats", "Total Gross", "Booked Gross", "Occ %"])
    for lang, d in sorted(lang_map.items()):
        occ = round((d["b_seats"] / d["t_seats"]) * 100, 2) if d["t_seats"] else 0.0
        ws_lang.append([lang, d["shows"], d["t_seats"], d["b_seats"], round(d["p_gross"], 2), round(d["b_gross"], 2), occ])

    ws_fmt.append(["Format", "Shows", "Total Seats", "Booked Seats", "Total Gross", "Booked Gross", "Occ %"])
    for fmt, d in sorted(format_map.items()):
        occ = round((d["b_seats"] / d["t_seats"]) * 100, 2) if d["t_seats"] else 0.0
        ws_fmt.append([fmt, d["shows"], d["t_seats"], d["b_seats"], round(d["p_gross"], 2), round(d["b_gross"], 2), occ])

    path = os.path.join(reports_dir, filename)
    wb.save(path)

def get_report_base_name(movie_slug, show_date, report_type):
    slug = extract_movie_name_from_url(movie_slug).replace(" ", "_")
    date_str = datetime.strptime(show_date, "%Y-%m-%d").strftime("%d%b")
    return f"{slug}_{date_str}_{report_type}Report"

def get_previous_run_data(base_name, reports_dir="reports"):
    """
    Read the PREVIOUS run from the existing local *_data.json file.

    No separate snapshot JSON is created.
    """
    path = os.path.join(reports_dir, f"{base_name}_data.json")

    if not os.path.exists(path):
        logging.info(f"📂 No previous local run data found: {path}")
        return []

    try:
        with open(path, "r", encoding="utf-8") as f:
            data = json.load(f)

        if not isinstance(data, list):
            logging.warning(f"⚠️ Previous local run data is not a list: {path}")
            return []

        logging.info(f"📂 Loaded {len(data)} previous-run shows from {path}")
        return data

    except Exception as exc:
        logging.warning(f"⚠️ Could not load previous local run data: {exc}")
        return []


def save_report_data(final_data, base_name, reports_dir="reports"):
    """
    Always save the CURRENT/FINAL run to the normal report JSON.

    This same file becomes the previous-run source on the next execution.
    """
    path = os.path.join(reports_dir, f"{base_name}_data.json")
    os.makedirs(reports_dir, exist_ok=True)

    serializable = []
    for show in final_data:
        serializable.append({
            k: list(v) if isinstance(v, set) else v
            for k, v in show.items()
        })

    with open(path, "w", encoding="utf-8") as f:
        json.dump(serializable, f, ensure_ascii=False, indent=2)

    logging.info(f"💾 Saved current/final run data locally: {path}")


def _normalize_value(value):
    return "" if value is None else str(value).strip().lower()


def get_show_identity(show):
    """
    Stable identity for a show across runs.
    Prefer platform IDs; fall back to venue/time/language/format.
    """
    bms_sid = _normalize_value(show.get("bms_sid"))
    district_sid = _normalize_value(show.get("district_sid"))

    if bms_sid:
        return ("bms", bms_sid)

    if district_sid:
        return ("district", district_sid)

    return (
        "fallback",
        _normalize_value(show.get("state")),
        _normalize_value(show.get("city")),
        _normalize_value(show.get("venue")),
        _normalize_value(
            show.get("normalized_show_time", show.get("show_time"))
        ),
        _normalize_value(show.get("language")),
        _normalize_value(show.get("format")),
    )


def merge_cumulative_data(previous_data, current_data):
    """
    Cumulative behavior:
      - Existing show found now -> use current record/values.
      - Previous show missing now -> retain previous record.
      - New current show -> add it.
    """
    if not previous_data:
        return current_data

    if not current_data:
        return previous_data

    previous_by_id = {}
    previous_order = []

    for show in previous_data:
        key = get_show_identity(show)
        if key not in previous_by_id:
            previous_order.append(key)
        previous_by_id[key] = show

    current_by_id = {}
    current_order = []

    for show in current_data:
        key = get_show_identity(show)
        if key not in current_by_id:
            current_order.append(key)
        current_by_id[key] = show

    result = []

    # Preserve previous order. Current values replace previous values
    # when the show is found again.
    for key in previous_order:
        if key in current_by_id:
            result.append(current_by_id[key])
        else:
            result.append(previous_by_id[key])

    # Append newly discovered shows.
    for key in current_order:
        if key not in previous_by_id:
            result.append(current_by_id[key])

    logging.info(
        f"📚 Cumulative merge: previous={len(previous_data)}, "
        f"current={len(current_data)}, final={len(result)}"
    )

    return result



def upload_final_results_to_firebase(
    final_data,
    movie_name,
    show_date,
    previous_run_data=None,
):
    """Publish current rollups and paged show details to the V2 schema."""
    if not UPLOAD_TO_FIREBASE:
        logging.info("📡 Firebase upload disabled.")
        return False

    if not initialize_firebase_database():
        return False

    try:
        now_utc = datetime.now(timezone.utc)
        IST = timezone(timedelta(hours=5, minutes=30))
        current_date = datetime.now(IST).date()
        show_date_obj = datetime.strptime(show_date, "%Y-%m-%d").date()
        build_started = time.monotonic()
        analytics_payload = build_analytics_payload(
            final_data,
            market_id="india",
            movie_id=movie_name,
            show_date=show_date,
            run_id=now_utc.strftime("%Y%m%dT%H%M%S%fZ"),
            previous_rows=previous_run_data,
            currency="INR",
            gross_mode=MERGE_GROSS_CALCULATION,
        )
        build_elapsed = time.monotonic() - build_started
        publish_started = time.monotonic()
        publish_analytics_payload(
            db,
            "india",
            movie_name,
            show_date,
            analytics_payload,
            update_advance_snapshot=current_date < show_date_obj or FORCE_UPDATE_ADVANCE,
            as_of_date=current_date.isoformat(),
        )
        logging.info(
            "Firebase analytics: payload built in %.1f seconds; publish completed in %.1f seconds.",
            build_elapsed,
            time.monotonic() - publish_started,
        )
        logging.info(
            "🔥 Published V2 analytics to %s",
            build_firebase_movie_path(movie_name, show_date),
        )
        return True

    except Exception as exc:
        logging.exception(
            "❌ Failed to upload results to Firebase: movie_id=%s show_date=%s error=%s",
            movie_name,
            show_date,
            exc,
        )
        return False


def print_kpi_summary(data, movie_name, show_date):
    total_shows = len(data)
    booked_tickets = sum(int(show.get("booked_tickets", 0) or 0) for show in data)
    total_capacity = sum(int(show.get("total_tickets", 0) or 0) for show in data)
    booked_gross = sum(float(show.get("booked_gross", 0) or 0) for show in data)
    potential_gross = sum(float(show.get("total_gross", 0) or 0) for show in data)
    venues = {
        (show.get("state", ""), show.get("city", ""), show.get("venue", ""))
        for show in data
    }
    cities = {
        (show.get("state", ""), show.get("city", ""))
        for show in data
    }
    states = {show.get("state", "") for show in data}
    occupancy = (booked_tickets / total_capacity * 100) if total_capacity else 0

    print("\n" + "=" * 48)
    print(f"KPI SUMMARY | {movie_name} | {show_date}")
    print("=" * 48)
    print(f"Booked Gross:       INR {booked_gross:,.0f}")
    print(f"Potential Gross:    INR {potential_gross:,.0f}")
    print(f"Tickets Booked:     {booked_tickets:,}")
    print(f"Total Capacity:     {total_capacity:,}")
    print(f"Occupancy:          {occupancy:.2f}%")
    print(f"Shows:              {total_shows:,}")
    print(f"Venues:             {len(venues):,}")
    print(f"Cities:             {len(cities):,}")
    print(f"States:             {len(states):,}")
    print("=" * 48)



# =============================================================================
# ── 7. MAIN EXECUTION ────────────────────────────────────────────────────────
# =============================================================================
if __name__ == "__main__":
    if not os.path.exists(BMS_CONFIG_PATH) or not os.path.exists(DISTRICT_CONFIG_PATH):
        logging.error("❌ Config files missing in data/ directory. Exiting.")
        exit(1)
    if USE_PHYSICAL_MAP_BMS and not os.getenv("BMS_ENCRYPTION_KEY"):
        raise RuntimeError(
            "BMS_ENCRYPTION_KEY must be configured when BMS physical-map scraping is enabled."
        )

    movie_catalog = load_movie_catalog(MOVIE_CONFIG_PATH)
    GLOBAL_MOVIE_SLUG, SHOW_DATES = get_job_inputs(movie_catalog)
    MOVIE_CONFIG = load_movie_config(MOVIE_CONFIG_PATH, GLOBAL_MOVIE_SLUG)
    HAS_VARIANT_LIST = "variants" in MOVIE_CONFIG
    MOVIE_VARIANTS = MOVIE_CONFIG.get("variants") or [MOVIE_CONFIG]
    MOVIE_METADATA = {
        field: MOVIE_CONFIG.get(field, "").strip()
        for field in ("poster_url", "cover_url", "release_date")
    }
    set_active_movie_variant(MOVIE_VARIANTS[0])
    OUTPUT_MOVIE_ID = GLOBAL_MOVIE_SLUG if HAS_VARIANT_LIST else DISTRICT_MOVIE_NAME

    india_metadata = {
        "title": OUTPUT_MOVIE_ID.replace("-", " ").replace("_", " ").title(),
        "global_slug": GLOBAL_MOVIE_SLUG.strip(),
        **MOVIE_METADATA,
    }
    if initialize_firebase_database():
        try:
            publish_india_movie_metadata(india_metadata, OUTPUT_MOVIE_ID)
            logging.info(
                "Published India movie metadata for %s (release date: %s).",
                OUTPUT_MOVIE_ID,
                india_metadata.get("release_date") or "unavailable",
            )
        except Exception:
            logging.exception(
                "Could not publish India movie metadata for %s.",
                OUTPUT_MOVIE_ID,
            )
    else:
        logging.warning(
            "Firebase is unavailable; India movie metadata will not be published."
        )

    # VERY IMPORTANT: Load the venue map into global memory before doing any matching!
    load_venue_mapping()

    for show_date in SHOW_DATES:
        SHOW_DATE = show_date
        logging.info("Starting scrape for show date %s.", SHOW_DATE)
        BMS_RATE_LIMITED_CITIES.clear()
        DISTRICT_RATE_LIMITED_CITIES.clear()
        start_time = time.monotonic()
        merged_data = []

        for variant_index, variant in enumerate(MOVIE_VARIANTS, start=1):
            set_active_movie_variant(variant)
            with bms_lock:
                _global_bms_sids.clear()
            with district_lock:
                _global_district_sids.clear()

            logging.info(
                "🎬 Scraping variant %s/%s: %s",
                variant_index,
                len(MOVIE_VARIANTS),
                DISTRICT_MOVIE_NAME,
            )
            bms_scraper = FastBmsScraper()
            dist_scraper = FastDistrictScraper()
            variant_bms_data = []
            variant_dist_data = []

            logging.info("🚀 Launching BMS and District pipelines in parallel...")
            with ThreadPoolExecutor(max_workers=2) as main_executor:
                if RUN_BMS:
                    future_bms = main_executor.submit(bms_scraper.execute_pipeline)
                else:
                    logging.info("⏭️ Skipping BMS scraping as per configuration.")

                if RUN_DISTRICT:
                    future_dist = main_executor.submit(dist_scraper.execute_pipeline)
                else:
                    logging.info("⏭️ Skipping District scraping as per configuration.")

                if RUN_BMS:
                    variant_bms_data = future_bms.result()
                if RUN_DISTRICT:
                    variant_dist_data = future_dist.result()

            merged_data.extend(merge_data(variant_dist_data, variant_bms_data))

        set_active_movie_variant(MOVIE_VARIANTS[0])

        # Normalize the format field to a consistent representation (e.g., "2D", "3D", "IMAX") for all merged shows
        for show in merged_data:
            tmpFmt = show.get("format", "2D")
            show["format"] = re.sub(r"[^A-Z0-9]+", " ", tmpFmt.upper()).strip()

        # Print out the merged venues for manual verification of fuzzy matching quality before exporting
        if merged_data:
            print("\n" + "="*110)
            print("🤝 CROSS-PLATFORM VENUE MERGE LOG (Verify Fuzzy Matches Here)")
            print("="*110)

            merged_pairs = set()
            for show in merged_data:
                # If a show has BOTH sids, it means it was successfully merged
                if show.get('bms_sid') and show.get('district_sid'):
                    city = show.get('city', 'Unknown')
                    bms_name = show.get('bms_venue_name', 'Unknown')
                    dist_name = show.get('venue', 'Unknown') # District name is retained as primary
                    merged_pairs.add((city, bms_name, dist_name))

            if merged_pairs:
                # Sort by city, then by BMS name
                for city, bms_name, dist_name in sorted(merged_pairs):
                    # Truncating names slightly so they fit neatly on one line
                    print(f"📍 {city[:12]:<12} | BMS: {bms_name[:40]:<40} <== MERGED ==> DIST: {dist_name[:40]}")
            else:
                print("No overlapping theatres were merged in this run.")
            print("="*110 + "\n")

        if merged_data:
            movie_name = OUTPUT_MOVIE_ID.replace("-", " ").replace("_", " ").title()
            show_date_fmt = datetime.strptime(SHOW_DATE, "%Y-%m-%d").strftime("%d %b %Y")
            previous_run_data = []

            print("Rate limited cities summary ----------------------------")
            print(f" - BookMyShow: {len(BMS_RATE_LIMITED_CITIES)} cities were rate limited/other errors during scraping.")
            for city in BMS_RATE_LIMITED_CITIES:
                print(f"    - {city}")
            print(f" - District: {len(DISTRICT_RATE_LIMITED_CITIES)} cities were rate limited/other errors during scraping.")
            for city in DISTRICT_RATE_LIMITED_CITIES:
                print(f"    - {city}")

            total_elapsed = time.monotonic() - start_time
            logging.info("Scrape completed in %.1f minutes.", total_elapsed / 60)

            firebase_upload_ok = upload_final_results_to_firebase(
                merged_data,
                OUTPUT_MOVIE_ID,
                SHOW_DATE,
                previous_run_data=previous_run_data,
            )
            if firebase_upload_ok:
                logging.info(f"📡 Saved merged results to Firebase: {build_firebase_movie_path(OUTPUT_MOVIE_ID, SHOW_DATE)}")
            else:
                raise RuntimeError("Firebase upload failed; see the preceding log for details.")

            if firebase_upload_ok:
                from utils.build_portal_views import run_portal_views

                try:
                    exchange_rate = float(os.environ["INR_TO_USD"])
                    portal_started = time.monotonic()
                    run_portal_views(
                        market_ids=("india",),
                        inr_to_usd=exchange_rate,
                        db_instance=db,
                    )
                    logging.info(
                        "Rebuilt India and global portal views in %.1f seconds.",
                        time.monotonic() - portal_started,
                    )
                except Exception:
                    logging.exception("Automatic India/global portal refresh failed.")

            print_kpi_summary(merged_data, movie_name, show_date_fmt)
        else:
            raise RuntimeError("No scrape data found; nothing was uploaded to Firebase.")