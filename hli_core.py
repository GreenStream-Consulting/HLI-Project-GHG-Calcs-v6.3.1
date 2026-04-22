import heapq
import math
import re
import threading
import time
from datetime import datetime
from pathlib import Path
from typing import Callable, Dict, Optional, Tuple

import requests
from openpyxl import load_workbook

try:
    import searoute as sr
except Exception:
    sr = None

REQUEST_TIMEOUT = 14
USER_AGENT = 'HLI-Project-GHG-Calcs-v6.3/1.0'
METERS_PER_MILE = 1609.344
KM_TO_MILES = 0.621371
NOMINATIM_MIN_SECONDS = 1.1

INPUT_HEADERS = [
    'Project ID', 'Pick Up Date', 'Weight (Pounds)', 'Origin', 'Destination', 'Mode',
    'Delivery Date', 'Distance (Miles)', 'Subcontractor/Partner', 'Client',
    '(Road) Vehicle category (US)', '(Sea) Vessel Type', '(Inland Water) Vessel Type'
]

STATE_MAP = {
    'alabama': 'AL', 'al': 'AL', 'arizona': 'AZ', 'az': 'AZ', 'california': 'CA', 'ca': 'CA',
    'colorado': 'CO', 'co': 'CO', 'florida': 'FL', 'fl': 'FL', 'georgia': 'GA', 'ga': 'GA',
    'illinois': 'IL', 'il': 'IL', 'indiana': 'IN', 'in': 'IN', 'idaho': 'ID', 'id': 'ID', 'kansas': 'KS', 'ks': 'KS',
    'louisiana': 'LA', 'la': 'LA', 'maryland': 'MD', 'md': 'MD', 'massachusetts': 'MA', 'ma': 'MA',
    'michigan': 'MI', 'mi': 'MI', 'mississippi': 'MS', 'ms': 'MS', 'missouri': 'MO', 'mo': 'MO',
    'new jersey': 'NJ', 'nj': 'NJ', 'new mexico': 'NM', 'nm': 'NM', 'new york': 'NY', 'ny': 'NY',
    'north carolina': 'NC', 'nc': 'NC', 'nevada': 'NV', 'nv': 'NV', 'ohio': 'OH', 'oh': 'OH',
    'pennsylvania': 'PA', 'pa': 'PA', 'south carolina': 'SC', 'sc': 'SC', 'tennessee': 'TN', 'tn': 'TN',
    'texas': 'TX', 'tx': 'TX', 'virginia': 'VA', 'va': 'VA', 'wisconsin': 'WI', 'wi': 'WI',
}

COUNTRY_MAP = {
    'us': 'United States', 'usa': 'United States', 'united states': 'United States',
    'mexico': 'Mexico', 'colombia': 'Colombia', 'netherlands': 'Netherlands', 'canada': 'Canada'
}

PROVINCE_MAP = {
    'qc': ('QC', 'Canada'), 'pq': ('QC', 'Canada'), 'quebec': ('QC', 'Canada'),
    'on': ('ON', 'Canada'), 'ontario': ('ON', 'Canada'),
    'bc': ('BC', 'Canada'), 'british columbia': ('BC', 'Canada'),
    'ab': ('AB', 'Canada'), 'alberta': ('AB', 'Canada'),
    'mb': ('MB', 'Canada'), 'manitoba': ('MB', 'Canada'),
    'sk': ('SK', 'Canada'), 'saskatchewan': ('SK', 'Canada'),
    'ns': ('NS', 'Canada'), 'nova scotia': ('NS', 'Canada'),
    'nb': ('NB', 'Canada'), 'new brunswick': ('NB', 'Canada'),
}

NOISE_WORDS = {'port', 'terminal', 'facility', 'plant', 'depot'}
TRAILING_NOISE_PATTERNS = [r'\btownship\b', r'\bcharter township\b', r'\bshipment\b']

CITY_ALIASES = {
    'loredo, tx': 'Laredo, TX, United States',
    'laredo, texas': 'Laredo, TX, United States',
    'new york city, ny': 'New York City, NY, United States',
    'new york city, new york': 'New York City, NY, United States',
    'new york, ny': 'New York City, NY, United States',
    'new york, new york': 'New York City, NY, United States',
    'oakland, ca': 'Oakland, CA, United States',
    'oakland, california': 'Oakland, CA, United States',
    'cancun, mexico': 'Cancun, Quintana Roo, Mexico',
    'boston, ma': 'Boston, MA, United States',
    'ithica, ny': 'Ithaca, NY, United States',
    'ithaca, ny': 'Ithaca, NY, United States',
    'miami, florida': 'Miami, FL, United States',
    'miami, fl': 'Miami, FL, United States',
    'rotterdam, netherlands': 'Rotterdam, Netherlands',
    'the hague, netherlands': 'The Hague, Netherlands',
    'cartagena, colombia': 'Cartagena, Colombia',
    'myrtle beach, sc': 'Myrtle Beach, SC, United States',
    'new orleans, la': 'New Orleans, LA, United States',
    'new orleans, louisiana': 'New Orleans, LA, United States',
    'chicago, illinois': 'Chicago, IL, United States',
    'chicago, il': 'Chicago, IL, United States',
    'kansas city, mo': 'Kansas City, MO, United States',
    'kansas city, missouri': 'Kansas City, MO, United States',
    'philadelphia, pa': 'Philadelphia, PA, United States',
    'austin, tx': 'Austin, TX, United States',
    'albuquerque, nm': 'Albuquerque, NM, United States',
    'detroit, mi': 'Detroit, MI, United States',
    'detroit, michigan': 'Detroit, MI, United States',
    'las vegas, nv': 'Las Vegas, NV, United States',
    'denver, co': 'Denver, CO, United States',
    'westminster, md': 'Westminster, MD, United States',
    'the hague': 'The Hague, Netherlands',
    'pineville, nc': 'Pineville, NC, United States',
    'pineville, north carolina': 'Pineville, NC, United States',
    'charleston, sc': 'Charleston, SC, United States',
    'charleston, south carolina': 'Charleston, SC, United States',
    'port norfolk, va': 'Norfolk, VA, United States',
    'port norfolk, virginia': 'Norfolk, VA, United States',
    'ashland, va': 'Ashland, VA, United States',
    'ashland, virginia': 'Ashland, VA, United States',
    'quebec, pq': 'Quebec City, QC, Canada',
    'quebec, qc': 'Quebec City, QC, Canada',
    'quebec city, qc': 'Quebec City, QC, Canada',
    'quebec city, quebec': 'Quebec City, QC, Canada',
    'valparaiso, in': 'Valparaiso, IN, United States',
    'reynolds, in': 'Reynolds, IN, United States',
    'boise, id': 'Boise, ID, United States',
    'dania beach, fl': 'Dania Beach, FL, United States',
    'jefferson township, oh': 'Jefferson, OH, United States',

    'montgomery, al': 'Montgomery, AL, United States',
    'montgomery, alabama': 'Montgomery, AL, United States',
    'chaffee, mo': 'Chaffee, MO, United States',
    'chaffee, missouri': 'Chaffee, MO, United States',
    'milam county, tx': 'Milam County, TX, United States',
    'millan county, tx': 'Milam County, TX, United States',
    'milam county, texas': 'Milam County, TX, United States',
    'millan county, texas': 'Milam County, TX, United States',
    'new albany, oh': 'New Albany, OH, United States',
    'tracy, ca': 'Tracy, CA, United States',
    'monetta, sc': 'Monetta, SC, United States',
    'pataskala, oh': 'Pataskala, OH, United States',
    'purcell (floresville), tx': 'Floresville, TX, United States',
    'floresville, tx': 'Floresville, TX, United States',
    'eastbrook, me': 'Eastbrook, ME, United States',
}

COORDS = {
    'Oakland, CA, United States': (37.8044, -122.2711),
    'Cancun, Quintana Roo, Mexico': (21.1619, -86.8515),
    'Boston, MA, United States': (42.3601, -71.0589),
    'Ithaca, NY, United States': (42.4430, -76.5019),
    'Myrtle Beach, SC, United States': (33.6891, -78.8867),
    'Miami, FL, United States': (25.7617, -80.1918),
    'Rotterdam, Netherlands': (51.9244, 4.4777),
    'The Hague, Netherlands': (52.0705, 4.3007),
    'New York City, NY, United States': (40.7128, -74.0060),
    'Cartagena, Colombia': (10.3910, -75.4794),
    'Los Angeles, CA, United States': (34.0522, -118.2437),
    'New Orleans, LA, United States': (29.9511, -90.0715),
    'Chicago, IL, United States': (41.8781, -87.6298),
    'Laredo, TX, United States': (27.5306, -99.4803),
    'Jacksonville, FL, United States': (30.3322, -81.6557),
    'Charleston, SC, United States': (32.7765, -79.9311),
    'Savannah, GA, United States': (32.0809, -81.0912),
    'Wilmington, NC, United States': (34.2257, -77.9447),
    'Norfolk, VA, United States': (36.8508, -76.2859),
    'Memphis, TN, United States': (35.1495, -90.0490),
    'Kansas City, MO, United States': (39.0997, -94.5786),
    'Dallas, TX, United States': (32.7767, -96.7970),
    'El Paso, TX, United States': (31.7619, -106.4850),
    'Albany, NY, United States': (42.6526, -73.7562),
    'Syracuse, NY, United States': (43.0481, -76.1474),
    'Binghamton, NY, United States': (42.0987, -75.9180),
    'Philadelphia, PA, United States': (39.9526, -75.1652),
    'Austin, TX, United States': (30.2672, -97.7431),
    'Albuquerque, NM, United States': (35.0844, -106.6504),
    'Detroit, MI, United States': (42.3314, -83.0458),
    'Las Vegas, NV, United States': (36.1699, -115.1398),
    'Denver, CO, United States': (39.7392, -104.9903),
    'Westminster, MD, United States': (39.5754, -76.9958),
    'Pineville, NC, United States': (35.0832, -80.8923),
    'Ashland, VA, United States': (37.7590, -77.4797),
    'Quebec City, QC, Canada': (46.8139, -71.2080),
    'Montreal, QC, Canada': (45.5019, -73.5674),
    'Valparaiso, IN, United States': (41.4731, -87.0611),
    'Reynolds, IN, United States': (40.7495, -86.8745),
    'Boise, ID, United States': (43.6150, -116.2023),
    'Dania Beach, FL, United States': (26.0523, -80.1439),
    'Jefferson, OH, United States': (41.7387, -80.7690),

    'Montgomery, AL, United States': (32.3668, -86.3000),
    'Chaffee, MO, United States': (37.1809, -89.6556),
    'Milam County, TX, United States': (30.7866, -96.9790),
    'New Albany, OH, United States': (40.0817, -82.8088),
    'Tracy, CA, United States': (37.7397, -121.4252),
    'Monetta, SC, United States': (33.8451, -81.5946),
    'Pataskala, OH, United States': (39.9956, -82.6743),
    'Floresville, TX, United States': (29.1336, -98.1564),
    'Eastbrook, ME, United States': (44.5106, -68.2578),
    'Atlanta, GA, United States': (33.7490, -84.3880),
    'Birmingham, AL, United States': (33.5186, -86.8104),
    'Cleveland, OH, United States': (41.4993, -81.6944),
    'Columbus, OH, United States': (39.9612, -82.9988),
    'Cincinnati, OH, United States': (39.1031, -84.5120),
    'St. Louis, MO, United States': (38.6270, -90.1994),
    'Minneapolis, MN, United States': (44.9778, -93.2650),
    'Milwaukee, WI, United States': (43.0389, -87.9065),
    'Pittsburgh, PA, United States': (40.4406, -79.9959),
    'Charlotte, NC, United States': (35.2271, -80.8431),
    'Richmond, VA, United States': (37.5407, -77.4360),
    'San Antonio, TX, United States': (29.4241, -98.4936),
    'Houston, TX, United States': (29.7604, -95.3698),
    'Omaha, NE, United States': (41.2565, -95.9345),
    'Salt Lake City, UT, United States': (40.7608, -111.8910),
    'Phoenix, AZ, United States': (33.4484, -112.0740),
    'Seattle, WA, United States': (47.6062, -122.3321),
    'Portland, OR, United States': (45.5152, -122.6784),
    'Newark, NJ, United States': (40.7357, -74.1724),
}

PORT_PROXIES = {
    'Rotterdam, Netherlands': ('Port of Rotterdam, Netherlands', (51.8850, 4.2867)),
    'The Hague, Netherlands': ('Port of Rotterdam, Netherlands', (51.8850, 4.2867)),
    'New York City, NY, United States': ('Port of New York / New Jersey, United States', (40.6840, -74.0419)),
    'Cartagena, Colombia': ('Port of Cartagena, Colombia', (10.3997, -75.5144)),
    'Los Angeles, CA, United States': ('Port of Los Angeles, United States', (33.7361, -118.2626)),
    'Oakland, CA, United States': ('Port of Oakland, United States', (37.7955, -122.2782)),
    'Miami, FL, United States': ('PortMiami, United States', (25.7781, -80.1794)),
    'Myrtle Beach, SC, United States': ('Port of Charleston, United States', (32.7812, -79.9361)),
    'New Orleans, LA, United States': ('Port of New Orleans, United States', (29.9454, -90.0618)),
    'Chicago, IL, United States': ('Port of Chicago, United States', (41.7339, -87.5516)),
    'Philadelphia, PA, United States': ('Port of Philadelphia, United States', (39.8985, -75.1420)),
}

# rail hubs and corridor graph expanded beyond v6
RAIL_HUBS = {
    name: name for name in [
        'Boston, MA, United States', 'Albany, NY, United States', 'Syracuse, NY, United States', 'Montgomery, AL, United States', 'Chaffee, MO, United States', 'New Albany, OH, United States',
        'Binghamton, NY, United States', 'Ithaca, NY, United States', 'New York City, NY, United States',
        'Newark, NJ, United States', 'Philadelphia, PA, United States', 'Pittsburgh, PA, United States',
        'Richmond, VA, United States', 'Charlotte, NC, United States', 'Atlanta, GA, United States',
        'Birmingham, AL, United States', 'Memphis, TN, United States', 'New Orleans, LA, United States',
        'Chicago, IL, United States', 'Detroit, MI, United States', 'Cleveland, OH, United States',
        'Columbus, OH, United States', 'Cincinnati, OH, United States', 'St. Louis, MO, United States',
        'Kansas City, MO, United States', 'Omaha, NE, United States', 'Minneapolis, MN, United States',
        'Milwaukee, WI, United States', 'Dallas, TX, United States', 'Houston, TX, United States',
        'San Antonio, TX, United States', 'Austin, TX, United States', 'Laredo, TX, United States',
        'El Paso, TX, United States', 'Phoenix, AZ, United States', 'Albuquerque, NM, United States',
        'Denver, CO, United States', 'Salt Lake City, UT, United States', 'Las Vegas, NV, United States',
        'Los Angeles, CA, United States', 'Oakland, CA, United States', 'Portland, OR, United States',
        'Seattle, WA, United States', 'Jacksonville, FL, United States', 'Miami, FL, United States', 'Norfolk, VA, United States', 'Charleston, SC, United States', 'Savannah, GA, United States', 'Quebec City, QC, Canada', 'Montreal, QC, Canada'
    ]
}

RAIL_EDGE_LIST = [
    # Northeast / East Coast
    ('Boston, MA, United States', 'Albany, NY, United States', 205),
    ('Boston, MA, United States', 'New York City, NY, United States', 230),
    ('Albany, NY, United States', 'Syracuse, NY, United States', 145),
    ('Albany, NY, United States', 'Binghamton, NY, United States', 135),
    ('Binghamton, NY, United States', 'Ithaca, NY, United States', 75),
    ('Syracuse, NY, United States', 'Ithaca, NY, United States', 70),
    ('New York City, NY, United States', 'Newark, NJ, United States', 15),
    ('Newark, NJ, United States', 'Philadelphia, PA, United States', 95),
    ('Philadelphia, PA, United States', 'Pittsburgh, PA, United States', 305),
    ('Philadelphia, PA, United States', 'Richmond, VA, United States', 240),
    ('Richmond, VA, United States', 'Charlotte, NC, United States', 290),
    ('Charlotte, NC, United States', 'Atlanta, GA, United States', 245),
    ('Atlanta, GA, United States', 'Jacksonville, FL, United States', 345),
    ('Jacksonville, FL, United States', 'Miami, FL, United States', 365),
    # Great Lakes / Midwest
    ('Pittsburgh, PA, United States', 'Cleveland, OH, United States', 135),
    ('Cleveland, OH, United States', 'Detroit, MI, United States', 170),
    ('Cleveland, OH, United States', 'Columbus, OH, United States', 145),
    ('Columbus, OH, United States', 'Cincinnati, OH, United States', 110),
    ('Cincinnati, OH, United States', 'Chicago, IL, United States', 300),
    ('Detroit, MI, United States', 'Chicago, IL, United States', 285),
    ('Chicago, IL, United States', 'Milwaukee, WI, United States', 85),
    ('Milwaukee, WI, United States', 'Minneapolis, MN, United States', 340),
    ('Chicago, IL, United States', 'St. Louis, MO, United States', 300),
    ('St. Louis, MO, United States', 'Kansas City, MO, United States', 285),
    ('Chicago, IL, United States', 'Kansas City, MO, United States', 510),
    ('Kansas City, MO, United States', 'Omaha, NE, United States', 185),
    ('Omaha, NE, United States', 'Denver, CO, United States', 540),
    # Southeast / Mississippi
    ('Atlanta, GA, United States', 'Birmingham, AL, United States', 155),

    ('Montgomery, AL, United States', 'Birmingham, AL, United States', 95),
    ('Montgomery, AL, United States', 'Atlanta, GA, United States', 175),
    ('Chaffee, MO, United States', 'Memphis, TN, United States', 180),
    ('Chaffee, MO, United States', 'St. Louis, MO, United States', 120),
    ('New Albany, OH, United States', 'Columbus, OH, United States', 20),

    ('Birmingham, AL, United States', 'Memphis, TN, United States', 240),
    ('Memphis, TN, United States', 'New Orleans, LA, United States', 402),
    ('Chicago, IL, United States', 'Memphis, TN, United States', 530),
    ('St. Louis, MO, United States', 'Memphis, TN, United States', 285),
    ('Cincinnati, OH, United States', 'Pittsburgh, PA, United States', 285),
    # Texas and South
    ('Kansas City, MO, United States', 'Dallas, TX, United States', 520),
    ('Dallas, TX, United States', 'Houston, TX, United States', 265),
    ('Dallas, TX, United States', 'San Antonio, TX, United States', 300),
    ('San Antonio, TX, United States', 'Austin, TX, United States', 80),
    ('Austin, TX, United States', 'Laredo, TX, United States', 235),
    ('Houston, TX, United States', 'Laredo, TX, United States', 350),
    ('San Antonio, TX, United States', 'Laredo, TX, United States', 160),
    ('Dallas, TX, United States', 'El Paso, TX, United States', 635),
    ('El Paso, TX, United States', 'Albuquerque, NM, United States', 270),
    ('Albuquerque, NM, United States', 'Denver, CO, United States', 450),
    ('Austin, TX, United States', 'Dallas, TX, United States', 210),
    # Transcontinental south / west
    ('El Paso, TX, United States', 'Phoenix, AZ, United States', 430),
    ('Phoenix, AZ, United States', 'Los Angeles, CA, United States', 380),
    ('Los Angeles, CA, United States', 'Las Vegas, NV, United States', 275),
    ('Las Vegas, NV, United States', 'Salt Lake City, UT, United States', 430),
    ('Salt Lake City, UT, United States', 'Denver, CO, United States', 520),
    ('Los Angeles, CA, United States', 'Oakland, CA, United States', 405),
    ('Oakland, CA, United States', 'Portland, OR, United States', 640),
    ('Portland, OR, United States', 'Seattle, WA, United States', 180),
    # Northern transcon / mountain crossings
    ('Denver, CO, United States', 'Kansas City, MO, United States', 650),
    ('Denver, CO, United States', 'Chicago, IL, United States', 1020),
    ('Salt Lake City, UT, United States', 'Portland, OR, United States', 760),
    ('Salt Lake City, UT, United States', 'Oakland, CA, United States', 725),
    ('Seattle, WA, United States', 'Minneapolis, MN, United States', 1650),
    ('Minneapolis, MN, United States', 'Chicago, IL, United States', 410),
    ('Kansas City, MO, United States', 'Memphis, TN, United States', 470),
    ('Atlanta, GA, United States', 'Memphis, TN, United States', 390),
    ('Richmond, VA, United States', 'Atlanta, GA, United States', 520),
    ('Philadelphia, PA, United States', 'Chicago, IL, United States', 760),
    ('Norfolk, VA, United States', 'Richmond, VA, United States', 105),
    ('Charlotte, NC, United States', 'Charleston, SC, United States', 210),
    ('Charleston, SC, United States', 'Savannah, GA, United States', 110),
    ('Savannah, GA, United States', 'Jacksonville, FL, United States', 140),
    ('Albany, NY, United States', 'Montreal, QC, Canada', 225),
    ('Montreal, QC, Canada', 'Quebec City, QC, Canada', 160),
]
RAIL_EDGES = {(u, v): w for u, v, w in RAIL_EDGE_LIST}

ICW_MILES = {
    'Norfolk, VA, United States': 0,
    'Wilmington, NC, United States': 295,
    'Myrtle Beach, SC, United States': 350,
    'Charleston, SC, United States': 455,
    'Savannah, GA, United States': 565,
    'Jacksonville, FL, United States': 760,
    'Miami, FL, United States': 1090,
}

GEOCODE_CACHE: Dict[str, Optional[dict]] = {}
ROUTE_CACHE: Dict[Tuple[str, str, str], Optional[float]] = {}
ESTIMATE_CACHE: Dict[Tuple[str, str, str], dict] = {}
_LAST_NOMINATIM_TS = 0.0
_NOMINATIM_LOCK = threading.Lock()


class Progress:
    def __init__(self, callback: Optional[Callable[[str, dict], None]] = None):
        self.callback = callback

    def log(self, message: str):
        if self.callback:
            self.callback('log', {'message': message})

    def status(self, **payload):
        if self.callback:
            self.callback('status', payload)


class EstimateResult(dict):
    pass



def normalize_whitespace(text: str) -> str:
    return re.sub(r'\s+', ' ', str(text or '').replace('\n', ' ').strip())


def simplify_location_text(text: str) -> str:
    text = normalize_whitespace(text)
    text = re.sub(r'^[\W_]+|[\W_]+$', '', text)
    text = text.replace(';', ',')
    text = re.sub(r'\s*,\s*', ', ', text)
    parts = [p.strip() for p in text.split(',') if p.strip()]
    if parts:
        first = parts[0]
        first_words = first.split()
        if len(first_words) > 1 and first_words[0].lower() in NOISE_WORDS:
            first = ' '.join(first_words[1:])
        for pat in TRAILING_NOISE_PATTERNS:
            first = re.sub(pat, '', first, flags=re.I).strip(' ,')
        parts[0] = first
    return ', '.join(parts)


def normalize_display(text: str) -> str:
    text = simplify_location_text(text)
    key = text.lower()
    if key in CITY_ALIASES:
        return CITY_ALIASES[key]
    parts = [p.strip() for p in text.split(',') if p.strip()]
    if not parts:
        return ''
    city = parts[0].title()
    state = ''
    country = ''
    if len(parts) >= 2:
        second = parts[1].lower()
        if second in STATE_MAP:
            state = STATE_MAP[second]
            country = 'United States'
        elif second in PROVINCE_MAP:
            state, country = PROVINCE_MAP[second]
        elif second in COUNTRY_MAP:
            country = COUNTRY_MAP[second]
        else:
            state = parts[1].title()
    if len(parts) >= 3:
        third = parts[2].lower()
        if third in COUNTRY_MAP:
            country = COUNTRY_MAP[third]
        elif third in PROVINCE_MAP:
            state, country = PROVINCE_MAP[third]
        else:
            country = parts[2].title()
    if state and country:
        return f'{city}, {state}, {country}'
    if state:
        return f'{city}, {state}'
    if country:
        return f'{city}, {country}'
    return city


def normalize_location(raw_text: str, mode: str) -> dict:
    clean = normalize_whitespace(raw_text)
    normalized = normalize_display(clean)
    tier = 'A'
    if not normalized:
        tier = 'C'
    elif normalized.count(',') == 0:
        tier = 'C'
    elif normalized.count(',') == 1:
        tier = 'B'

    hub_name, hub_dist = nearest_hub_info(normalized) if normalized else (None, None)
    rail_proxy = hub_name
    snapped_to_hub = False

    if (mode or '').strip().lower() == 'rail' and hub_name and hub_dist is not None:
        if hub_dist <= 40:
            rail_proxy = hub_name
            if normalized != hub_name:
                snapped_to_hub = True
            if tier == 'C':
                tier = 'B'

    port_proxy, port_dist = nearest_port_proxy(normalized)
    water_proxy = nearest_icw_name(normalized)
    coords = geocode_location(normalized)

    return {
        'raw_text': raw_text,
        'clean_text': clean,
        'normalized_name': normalized,
        'normalization_tier': tier,
        'port_proxy': port_proxy,
        'port_proxy_distance_miles': port_dist,
        'rail_proxy': rail_proxy,
        'rail_hub_distance_miles': hub_dist,
        'snapped_to_hub': snapped_to_hub,
        'water_proxy': water_proxy,
        'coords': coords,
        'mode': mode,
    }


def parse_headers(ws, header_row=1):
    mapping = {}
    for c in range(1, ws.max_column + 1):
        header = ws.cell(header_row, c).value
        if header is not None:
            mapping[str(header).strip()] = c
    return mapping



def numeric_or_none(value):
    if value is None:
        return None
    if isinstance(value, (int, float)):
        return float(value)
    text = str(value).strip().replace(',', '')
    if text in {'', '0', '0.0', '#NAME?', 'NAME?'}:
        return None
    try:
        return float(text)
    except Exception:
        return None


def _nominatim_wait():
    global _LAST_NOMINATIM_TS
    with _NOMINATIM_LOCK:
        now = time.time()
        delay = NOMINATIM_MIN_SECONDS - (now - _LAST_NOMINATIM_TS)
        if delay > 0:
            time.sleep(delay)
        _LAST_NOMINATIM_TS = time.time()



def geocode_location(display_name: str) -> Optional[dict]:
    display_name = normalize_display(display_name)
    if not display_name:
        return None
    if display_name in GEOCODE_CACHE:
        return GEOCODE_CACHE[display_name]
    if display_name in COORDS:
        lat, lon = COORDS[display_name]
        GEOCODE_CACHE[display_name] = {'lat': lat, 'lon': lon, 'display_name': display_name, 'source': 'builtin'}
        return GEOCODE_CACHE[display_name]
    if display_name in PORT_PROXIES:
        label, (lat, lon) = PORT_PROXIES[display_name]
        GEOCODE_CACHE[display_name] = {'lat': lat, 'lon': lon, 'display_name': label, 'source': 'port-proxy'}
        return GEOCODE_CACHE[display_name]

    queries = [display_name]
    simplified = simplify_location_text(display_name)
    if simplified != display_name:
        queries.append(simplified)
    if ',' in display_name:
        parts = [p.strip() for p in display_name.split(',') if p.strip()]
        if len(parts) >= 2:
            queries.append(', '.join(parts[:2]))
            queries.append(parts[0])

    seen = set()
    for q in queries:
        q = normalize_whitespace(q)
        if not q or q in seen:
            continue
        seen.add(q)
        try:
            _nominatim_wait()
            resp = requests.get(
                'https://nominatim.openstreetmap.org/search',
                params={'format': 'jsonv2', 'limit': 1, 'q': q},
                headers={'User-Agent': USER_AGENT},
                timeout=REQUEST_TIMEOUT,
            )
            resp.raise_for_status()
            data = resp.json()
            if data:
                result = {'lat': float(data[0]['lat']), 'lon': float(data[0]['lon']), 'display_name': data[0]['display_name'], 'source': 'online'}
                GEOCODE_CACHE[display_name] = result
                return result
        except Exception:
            pass
    GEOCODE_CACHE[display_name] = None
    return None


def haversine_miles(a: dict, b: dict) -> float:
    lat1, lon1 = math.radians(a['lat']), math.radians(a['lon'])
    lat2, lon2 = math.radians(b['lat']), math.radians(b['lon'])
    dlat, dlon = lat2 - lat1, lon2 - lon1
    h = math.sin(dlat / 2) ** 2 + math.cos(lat1) * math.cos(lat2) * math.sin(dlon / 2) ** 2
    return 3958.7613 * 2 * math.asin(math.sqrt(h))


def gc_miles(origin_norm: dict, dest_norm: dict) -> float:
    a = origin_norm['coords']
    b = dest_norm['coords']
    if a and b:
        return haversine_miles(a, b)
    return max(50.0, abs(len(origin_norm['normalized_name']) - len(dest_norm['normalized_name'])) * 25 + 250)


def nearest_hub_info(display_name: str) -> Tuple[Optional[str], Optional[float]]:
    point = geocode_location(display_name)
    if not point:
        return None, None
    best_name, best_dist = None, float('inf')
    for hub in RAIL_HUBS:
        hub_geo = geocode_location(hub)
        if not hub_geo:
            continue
        dist = haversine_miles(point, hub_geo)
        if dist < best_dist:
            best_name, best_dist = hub, dist
    if best_name is None:
        return None, None
    return best_name, best_dist

def nearest_hub_name(display_name: str) -> Optional[str]:
    name, _ = nearest_hub_info(display_name)
    return name


def nearest_port_proxy(display_name: str) -> Tuple[Optional[tuple], Optional[float]]:
    direct = PORT_PROXIES.get(display_name)
    if direct:
        return direct, 0.0
    point = geocode_location(display_name)
    if not point:
        return None, None
    best_proxy, best_dist = None, float('inf')
    for _, proxy in PORT_PROXIES.items():
        geo = {'lat': proxy[1][0], 'lon': proxy[1][1]}
        dist = haversine_miles(point, geo)
        if dist < best_dist:
            best_proxy, best_dist = proxy, dist
    return (best_proxy if best_dist <= 80 else None), best_dist


def nearest_icw_name(display_name: str) -> Optional[str]:
    point = geocode_location(display_name)
    if not point:
        return None
    best_name, best_dist = None, float('inf')
    for name in ICW_MILES:
        geo = geocode_location(name)
        dist = haversine_miles(point, geo)
        if dist < best_dist:
            best_name, best_dist = name, dist
    return best_name if best_dist <= 60 else None



def road_route_miles(origin_norm: dict, dest_norm: dict) -> Optional[float]:
    key = ('road', origin_norm['normalized_name'], dest_norm['normalized_name'])
    if key in ROUTE_CACHE:
        return ROUTE_CACHE[key]
    a = origin_norm['coords']
    b = dest_norm['coords']
    if not a or not b:
        ROUTE_CACHE[key] = None
        return None
    for _ in range(2):
        try:
            resp = requests.get(
                f'https://router.project-osrm.org/route/v1/driving/{a["lon"]},{a["lat"]};{b["lon"]},{b["lat"]}',
                params={'overview': 'false'},
                headers={'User-Agent': USER_AGENT},
                timeout=REQUEST_TIMEOUT,
            )
            resp.raise_for_status()
            data = resp.json()
            routes = data.get('routes') or []
            if not routes:
                continue
            miles = float(routes[0]['distance']) / METERS_PER_MILE
            ROUTE_CACHE[key] = miles
            return miles
        except Exception:
            continue
    ROUTE_CACHE[key] = None
    return None


def road_estimate(origin_norm: dict, dest_norm: dict, gc: float) -> EstimateResult:
    route = road_route_miles(origin_norm, dest_norm)
    if route is not None:
        # accept actual routing unless it is impossibly shorter than GC
        if route >= gc:
            return EstimateResult(distance_miles=route, method='Route / corridor / strong source', source_type='primary')
    factor = 1.25 if 'United States' in origin_norm['normalized_name'] and 'United States' in dest_norm['normalized_name'] else 1.35
    return EstimateResult(distance_miles=gc * factor, method='Calibrated modeled estimate', source_type='modeled')


def rail_graph_distance(start: str, end: str) -> Optional[float]:
    graph = {}
    for (u, v), w in RAIL_EDGES.items():
        graph.setdefault(u, []).append((v, w))
        graph.setdefault(v, []).append((u, w))
    pq = [(0, start)]
    seen = set()
    while pq:
        dist, node = heapq.heappop(pq)
        if node == end:
            return dist
        if node in seen:
            continue
        seen.add(node)
        for nxt, w in graph.get(node, []):
            if nxt not in seen:
                heapq.heappush(pq, (dist + w, nxt))
    return None


def rail_access_penalty(location_name: str, hub_name: str) -> float:
    loc = geocode_location(location_name)
    hub = geocode_location(hub_name)
    if not loc or not hub:
        return 0.0
    dist = haversine_miles(loc, hub)
    if dist <= 5:
        return 0.0
    return min(50.0, dist)



def rail_estimate(origin_norm: dict, dest_norm: dict, gc: float) -> EstimateResult:
    o_hub = origin_norm['rail_proxy']
    d_hub = dest_norm['rail_proxy']
    candidates = []

    if o_hub and d_hub:
        corridor = rail_graph_distance(o_hub, d_hub)
        if corridor is not None:
            extra = rail_access_penalty(origin_norm['normalized_name'], o_hub) + rail_access_penalty(dest_norm['normalized_name'], d_hub)
            corridor_total = max(corridor + extra, gc * 1.03)
            candidates.append(('corridor', corridor_total, 'Route / corridor / strong source', 'primary'))

    road = road_route_miles(origin_norm, dest_norm)
    if road is not None:
        road_proxy = max(road * 0.96, gc * 1.08)
        candidates.append(('road_proxy', road_proxy, 'Calibrated modeled estimate', 'modeled'))

    modeled_factor = 1.16 if gc <= 300 else 1.20 if gc <= 1200 else 1.24
    modeled = max(gc * modeled_factor, gc * 1.05)
    candidates.append(('modeled', modeled, 'Calibrated modeled estimate', 'modeled'))

    if len(candidates) == 1:
        _, miles, method, src = candidates[0]
        return EstimateResult(distance_miles=miles, method=method, source_type=src)

    values = sorted([c[1] for c in candidates])
    median = values[len(values) // 2]
    filtered = [(n, v, m, s) for (n, v, m, s) in candidates if 0.75 * median <= v <= 1.35 * median]
    chosen_pool = filtered if filtered else candidates
    best = min(chosen_pool, key=lambda x: abs(x[1] - median))
    return EstimateResult(distance_miles=best[1], method=best[2], source_type=best[3])


def sea_estimate(origin_norm: dict, dest_norm: dict, gc: float) -> EstimateResult:
    o_port = origin_norm['port_proxy']
    d_port = dest_norm['port_proxy']
    a = {'lat': o_port[1][0], 'lon': o_port[1][1]} if o_port else origin_norm['coords']
    b = {'lat': d_port[1][0], 'lon': d_port[1][1]} if d_port else dest_norm['coords']
    if a and b and sr is not None:
        try:
            route = sr.searoute([a['lon'], a['lat']], [b['lon'], b['lat']], units='km', include_ports=True)
            length_km = route.properties.get('length')
            if length_km:
                return EstimateResult(distance_miles=length_km * KM_TO_MILES, method='Route / corridor / strong source', source_type='primary')
        except Exception:
            pass
    factor = 1.25
    return EstimateResult(distance_miles=gc * factor, method='Calibrated modeled estimate', source_type='modeled')


def inland_water_estimate(origin_norm: dict, dest_norm: dict, gc: float) -> EstimateResult:
    o = origin_norm['water_proxy']
    d = dest_norm['water_proxy']
    if o and d:
        miles = abs(ICW_MILES[d] - ICW_MILES[o])
        if miles > 0:
            return EstimateResult(distance_miles=miles, method='Route / corridor / strong source', source_type='primary')
    return EstimateResult(distance_miles=gc * 1.75, method='Calibrated modeled estimate', source_type='modeled')




def apply_qa(mode: str, result: EstimateResult, gc: float, origin_norm: dict, dest_norm: dict) -> EstimateResult:
    mode_key = (mode or '').strip().lower()
    d = float(result['distance_miles']) if result.get('distance_miles') else None
    source_type = result.get('source_type', 'modeled')

    if d is None or d <= 0:
        result['distance_miles'] = fallback_distance(mode_key, gc)
        result['method'] = 'Calibrated modeled estimate'
        result['qa_flag'] = 'Fallback Used'
        result['qa_reason'] = 'Non-positive estimate replaced'
        result['source_type'] = 'modeled'
        return result

    valid = True
    if mode_key == 'road':
        if source_type == 'primary':
            valid = d >= gc and d <= gc * 1.75
        else:
            valid = d >= gc * 1.08 and d <= gc * 1.55
    elif mode_key == 'rail':
        if source_type == 'primary':
            valid = d >= gc * 1.02 and d <= gc * 1.60
        elif source_type == 'modeled':
            valid = d >= gc * 1.05 and d <= gc * 1.45
        else:
            valid = d >= gc * 1.05 and d <= gc * 1.35
    elif mode_key == 'sea':
        valid = d >= gc and d <= gc * 1.55
    elif mode_key == 'inland water':
        valid = d >= gc * 1.20 and d <= gc * 3.00

    if not valid:
        result['distance_miles'] = fallback_distance(mode_key, gc)
        result['method'] = 'Calibrated modeled estimate'
        result['qa_flag'] = 'Fallback Used'
        result['source_type'] = 'modeled'
        result['qa_reason'] = 'Sanity override applied'
        return result

    if mode_key == 'rail':
        sanity_reference = gc * (1.16 if gc <= 300 else 1.20 if gc <= 1200 else 1.24)
        if d < sanity_reference * 0.80 or d > sanity_reference * 1.35:
            result['distance_miles'] = sanity_reference
            result['method'] = 'Calibrated modeled estimate'
            result['qa_flag'] = 'Fallback Used'
            result['source_type'] = 'modeled'
            result['qa_reason'] = 'Consensus/sanity override applied'
            return result
    elif mode_key == 'road' and source_type != 'primary':
        sanity_reference = gc * 1.25
        if d > sanity_reference * 1.20:
            result['distance_miles'] = sanity_reference
            result['method'] = 'Calibrated modeled estimate'
            result['qa_flag'] = 'Fallback Used'
            result['source_type'] = 'modeled'
            result['qa_reason'] = 'Road sanity override applied'
            return result
    elif mode_key == 'sea':
        sanity_reference = gc * 1.25
        if d < gc or d > sanity_reference * 1.20:
            result['distance_miles'] = sanity_reference
            result['method'] = 'Calibrated modeled estimate'
            result['qa_flag'] = 'Fallback Used'
            result['source_type'] = 'modeled'
            result['qa_reason'] = 'Sea sanity override applied'
            return result
    elif mode_key == 'inland water':
        sanity_reference = gc * 1.75
        if d < gc * 1.20 or d > sanity_reference * 1.40:
            result['distance_miles'] = sanity_reference
            result['method'] = 'Calibrated modeled estimate'
            result['qa_flag'] = 'Fallback Used'
            result['source_type'] = 'modeled'
            result['qa_reason'] = 'Inland water sanity override applied'
            return result

    result['qa_flag'] = 'Fallback Used' if source_type == 'fallback' else 'Pass'
    result['qa_reason'] = 'Passed sanity checks'
    return result


def fallback_distance(mode_key: str, gc: float) -> float:
    factors = {'road': 1.25, 'rail': 1.20, 'sea': 1.25, 'inland water': 1.75}
    return gc * factors.get(mode_key, 1.25)


def estimate_distance_v6(origin: str, destination: str, mode: str) -> EstimateResult:
    mode_key = (mode or '').strip()
    origin_norm = normalize_location(origin, mode_key)
    dest_norm = normalize_location(destination, mode_key)
    gc = gc_miles(origin_norm, dest_norm)

    cache_key = (origin_norm['normalized_name'], dest_norm['normalized_name'], mode_key.lower())
    if cache_key in ESTIMATE_CACHE:
        return EstimateResult(ESTIMATE_CACHE[cache_key].copy())

    if mode_key.lower() == 'road':
        result = road_estimate(origin_norm, dest_norm, gc)
    elif mode_key.lower() == 'rail':
        result = rail_estimate(origin_norm, dest_norm, gc)
    elif mode_key.lower() == 'sea':
        result = sea_estimate(origin_norm, dest_norm, gc)
    elif mode_key.lower() == 'inland water':
        result = inland_water_estimate(origin_norm, dest_norm, gc)
    else:
        result = EstimateResult(distance_miles=fallback_distance(mode_key.lower(), gc), method='Fallback / heuristic backup', source_type='fallback')

    result = apply_qa(mode_key, result, gc, origin_norm, dest_norm)
    result['distance_miles'] = max(1, round(float(result['distance_miles']))) if result['distance_miles'] else None
    result['gc_miles'] = round(gc)
    ESTIMATE_CACHE[cache_key] = dict(result)
    return result


def clean_output_value(value):
    if value is None:
        return None
    if isinstance(value, str):
        text = value.strip()
        if text in {'', '0', '0.0', '#NAME?', 'NAME?'}:
            return None
        return text
    if value == 0:
        return None
    return value


def compatible_formula(row_num, mode):
    r = row_num
    if mode == 'road':
        return f'=IF(F{r}="Road",((C{r}/2204.62)*M{r}*INDEX(\'Emission Factors\'!B:B,MATCH(IF(TRIM(J{r})="","Default road vehicle",TRIM(J{r})),\'Emission Factors\'!A:A,0)))/1000000,0)'
    if mode == 'rail':
        return f'=IF(F{r}="Rail",((C{r}/2204.62*M{r})*INDEX(\'Emission Factors\'!B:B,MATCH(IF(TRIM(H{r})="","Rail industry-average",TRIM(H{r})),\'Emission Factors\'!A:A,0)))/1000000,0)'
    if mode == 'inland':
        return f'=IF(F{r}="Inland Water",((C{r}/2204.62*M{r})*INDEX(\'Emission Factors\'!B:B,MATCH(IF(TRIM(L{r})="","Default inland water vehicle",TRIM(L{r})),\'Emission Factors\'!A:A,0)))/1000000,0)'
    if mode == 'sea':
        return f'=IF(F{r}="Sea",((C{r}/2204.62*M{r})*INDEX(\'Emission Factors\'!B:B,MATCH(IF(TRIM(K{r})="","Default sea vessel",TRIM(K{r})),\'Emission Factors\'!A:A,0)))/1000000,0)'
    if mode == 'storage':
        return f'=IF(F{r}="Storage",(C{r}/2204.62)*\'Emission Factors\'!B50/1000,0)'
    raise ValueError(mode)


def sort_key(item):
    value = item.get('Delivery Date')
    if isinstance(value, datetime):
        return value
    return datetime.max


def process_workbooks(input_path: str, template_path: str, output_path: Optional[str] = None, progress_callback=None):
    progress = Progress(progress_callback)
    progress.log('Loading workbooks.')
    progress.status(current_step='Loading workbooks', percent_complete=5)

    input_wb = load_workbook(input_path, data_only=False)
    input_ws = input_wb[input_wb.sheetnames[0]]
    template_wb = load_workbook(template_path, data_only=False)
    output_ws = template_wb['Project Data and GHG Calcs']

    input_map = parse_headers(input_ws)
    missing_headers = [h for h in INPUT_HEADERS if h not in input_map]
    if missing_headers:
        raise ValueError(f'Input sheet is missing required headers: {", ".join(missing_headers)}')

    progress.log('Reading input rows.')
    rows = []
    for row_num in range(2, input_ws.max_row + 1):
        row = {h: input_ws.cell(row_num, input_map[h]).value for h in INPUT_HEADERS}
        if all(v is None or (isinstance(v, str) and not v.strip()) for v in row.values()):
            continue
        if isinstance(row['Weight (Pounds)'], str) and row['Weight (Pounds)'].strip().lower() == 'legal':
            row['Weight (Pounds)'] = 44000
        else:
            row['Weight (Pounds)'] = clean_output_value(row['Weight (Pounds)'])
        for key in INPUT_HEADERS:
            if key != 'Weight (Pounds)':
                row[key] = clean_output_value(row[key])
        rows.append(row)

    total_rows = len(rows)
    progress.status(total_rows=total_rows, rows_processed=0, percent_complete=8, current_step='Estimating distances')
    progress.log(f'{total_rows} input rows loaded.')

    for idx, row in enumerate(rows, start=1):
        mode = (row.get('Mode') or '').strip()
        existing_distance = numeric_or_none(row.get('Distance (Miles)'))
        if mode.lower() == 'storage':
            row['Distance (Miles)'] = None
            row['Distance Estimation Method'] = 'Not applicable'
            row['Distance QA Flag'] = 'Pass'
        elif existing_distance is not None:
            row['Distance (Miles)'] = round(existing_distance)
            row['Distance Estimation Method'] = 'User-provided'
            row['Distance QA Flag'] = 'Pass'
        else:
            estimate = estimate_distance_v6(row.get('Origin'), row.get('Destination'), mode)
            row['Distance (Miles)'] = estimate['distance_miles']
            row['Distance Estimation Method'] = estimate['method']
            row['Distance QA Flag'] = estimate['qa_flag']
            if estimate.get('qa_flag') == 'Fallback Used':
                reason = estimate.get('qa_reason') or 'Fallback used'
                progress.log(f"Fallback used for {row.get('Origin')} → {row.get('Destination')} ({mode}): {reason}.")

        if idx == 1 or idx % 10 == 0 or idx == total_rows:
            pct = 8 + int((idx / max(total_rows, 1)) * 70)
            progress.status(rows_processed=idx, total_rows=total_rows, percent_complete=pct, current_step='Estimating distances')
            progress.log(f'Processed {idx} of {total_rows} rows.')

    progress.log('Sorting rows by Delivery Date.')
    rows.sort(key=sort_key)
    progress.status(percent_complete=82, current_step='Writing output workbook', rows_processed=total_rows, total_rows=total_rows)

    start_row = 2
    for idx, row in enumerate(rows, start=start_row):
        output_ws.cell(idx, 1).value = row['Project ID']
        output_ws.cell(idx, 2).value = row['Pick Up Date']
        output_ws.cell(idx, 3).value = row['Weight (Pounds)']
        output_ws.cell(idx, 4).value = row['Origin']
        output_ws.cell(idx, 5).value = row['Destination']
        output_ws.cell(idx, 6).value = row['Mode']
        output_ws.cell(idx, 7).value = row['Delivery Date']
        output_ws.cell(idx, 8).value = row['Subcontractor/Partner']
        output_ws.cell(idx, 9).value = row['Client']
        output_ws.cell(idx, 10).value = row['(Road) Vehicle category (US)']
        output_ws.cell(idx, 11).value = row['(Sea) Vessel Type']
        output_ws.cell(idx, 12).value = row['(Inland Water) Vessel Type']
        output_ws.cell(idx, 13).value = row['Distance (Miles)']
        output_ws.cell(idx, 14).value = row['Distance Estimation Method']
        output_ws.cell(idx, 15).value = row['Distance QA Flag']
        output_ws.cell(idx, 16).value = compatible_formula(idx, 'road')
        output_ws.cell(idx, 17).value = compatible_formula(idx, 'rail')
        output_ws.cell(idx, 18).value = compatible_formula(idx, 'inland')
        output_ws.cell(idx, 19).value = compatible_formula(idx, 'sea')
        output_ws.cell(idx, 20).value = compatible_formula(idx, 'storage')

    if output_path is None:
        stamp = datetime.now().strftime('%Y-%m-%d')
        output_path = str(Path(template_path).with_name(f'HLI Project GHG Calcs {stamp}.xlsx'))
    template_wb.save(output_path)
    progress.log('Output workbook saved.')
    progress.status(percent_complete=98, current_step='Finalizing output', rows_processed=total_rows, total_rows=total_rows)
    return output_path, total_rows
