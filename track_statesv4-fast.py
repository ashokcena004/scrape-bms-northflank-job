import time
import random
from curl_cffi import requests

EVENT_CODE = "ET00519984"  # <-- put Dada's bms_event_code here
DATE_CODE = "20261227"

TOTAL_REQUESTS = 50
INTERVAL = 0.5         # seconds between requests (try 0.25, 0.5, 1.0)
ROTATE_EVERY = 0       # 0 = never rotate, 18 = rotate every 18 reqs
USE_WARMUP = True      # try True vs False

REGIONS = [
    "VIZG", "VIJA", "GUNT", "TIRU", "NELL", "HYD", "BANG", "MUMBAI", "NCR",
    "CHEN", "KOLK", "PUNE", "KAKI", "RAJA", "ELUR", "ONGO", "KADA", "KURN",
    "ANAN", "SRIK", "BHIM", "TENA", "MACH", "CHIR", "ADON", "HIND", "PROD",
]

HEADERS = {
    "accept": "application/json, text/plain, */*",
    "accept-language": "en-US,en;q=0.9",
    "sec-fetch-dest": "empty",
    "sec-fetch-mode": "cors",
    "sec-fetch-site": "same-origin",
}


def make_session():
    s = requests.Session(impersonate="chrome")
    if USE_WARMUP:
        r = s.get("https://in.bookmyshow.com/", timeout=10)
        print(
            f"[WARMUP] status={r.status_code} | server={r.headers.get('server')} | "
            f"cf-ray={r.headers.get('cf-ray')} | cookies={list(s.cookies.keys())}"
        )
    return s


session = make_session()
start = time.monotonic()
ok = 0

for i in range(1, TOTAL_REQUESTS + 1):
    if ROTATE_EVERY and i > 1 and (i - 1) % ROTATE_EVERY == 0:
        session.close()
        session = make_session()

    region = REGIONS[(i - 1) % len(REGIONS)]
    url = "https://in.bookmyshow.com/api/movies-data/showtimes-by-event"
    params = {
        "appCode": "MOBAND2",
        "appVersion": "14304",
        "language": "en",
        "eventCode": EVENT_CODE,
        "regionCode": region,
        "dateCode": DATE_CODE,
    }
    headers = {
        **HEADERS,
        "referer": f"https://in.bookmyshow.com/explore/movies-{region.lower()}",
        "x-region-code": region,
    }

    t0 = time.monotonic()
    r = session.get(url, params=params, headers=headers, timeout=15)
    elapsed = time.monotonic() - start
    lat = time.monotonic() - t0

    if r.status_code == 200:
        ok += 1
        print(f"[{i:02d}] +{elapsed:5.1f}s ({lat:.2f}s) | {region:<6} | 200 OK")
    else:
        print(
            f"[{i:02d}] +{elapsed:5.1f}s ({lat:.2f}s) | {region:<6} | {r.status_code} | "
            f"server={r.headers.get('server')} | retry-after={r.headers.get('retry-after')} | "
            f"cf-ray={r.headers.get('cf-ray')} | body={r.text[:140]!r}"
        )

    if INTERVAL > 0:
        time.sleep(INTERVAL + random.uniform(0.02, 0.08))

print(f"\nDone: {ok}/{TOTAL_REQUESTS} succeeded in {time.monotonic() - start:.1f}s")