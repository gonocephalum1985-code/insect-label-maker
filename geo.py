"""Geocoding, elevation lookup, coordinate parsing, and Hepburn macron romaji utilities."""

from __future__ import annotations

import concurrent.futures
import contextlib
import contextvars
import json
import math
import os
import re
import time
import urllib.error
import urllib.parse
import urllib.request
from typing import Any, Dict, List, Optional, Tuple

try:
    import pykakasi

    _KKS = pykakasi.kakasi()
except Exception:
    _KKS = None

try:
    import readings_store
except Exception:
    readings_store = None  # type: ignore

USER_AGENT = "SpecimenLabelTool/1.0 (entomology local utility)"

# Load bundled official Japanese municipality master (1,926 entries: 5-digit muniCd -> [pref_ja, muni_ja, muni_en])
_MUNI_JSON_PATH = os.path.join(os.path.dirname(os.path.abspath(__file__)), "jp_municipalities.json")
MUNI_BY_CODE: Dict[str, Tuple[str, str, str]] = {}
MUNI_BY_PREF_JA: Dict[Tuple[str, str], str] = {}
MUNI_BY_JA_UNIQUE: Dict[str, str] = {}


def _load_jp_municipalities() -> None:
    if not os.path.isfile(_MUNI_JSON_PATH):
        return
    try:
        with open(_MUNI_JSON_PATH, "r", encoding="utf-8") as f:
            raw = json.load(f)
    except Exception:
        return
    ja_counts: Dict[str, int] = {}
    ja_first: Dict[str, str] = {}
    for code, vals in raw.items():
        if not isinstance(vals, list) or len(vals) < 3:
            continue
        code5 = str(code).strip().zfill(5)
        pf, mja, men = str(vals[0]), str(vals[1]), str(vals[2])
        MUNI_BY_CODE[code5] = (pf, mja, men)
        MUNI_BY_PREF_JA[(pf, mja)] = men
        ja_counts[mja] = ja_counts.get(mja, 0) + 1
        ja_first[mja] = men
    for mja, cnt in ja_counts.items():
        if cnt == 1:
            MUNI_BY_JA_UNIQUE[mja] = ja_first[mja]


_load_jp_municipalities()


def lookup_municipality_by_code(muni_cd: str) -> Optional[Tuple[str, str, str]]:
    """Return (pref_ja_full, muni_ja, muni_en) for a 5-digit GSI/JIS municipality code."""
    s = re.sub(r"\D", "", str(muni_cd or ""))
    if not s:
        return None
    return MUNI_BY_CODE.get(s.zfill(5))


def lookup_municipality_en(muni_ja: str, pref_ja: str = "") -> Optional[str]:
    """Return official English Hepburn reading for a Japanese municipality if in master table."""
    m = re.sub(r"[\s\u3000]+", "", (muni_ja or "").strip())
    if not m:
        return None
    if pref_ja:
        pf = pref_ja.strip()
        if pf not in PREFECTURES:
            for k, v in PREFECTURES.items():
                if v[0] == pf:
                    pf = k
                    break
        hit = MUNI_BY_PREF_JA.get((pf, m))
        if hit:
            return hit
    return MUNI_BY_JA_UNIQUE.get(m)


def tokyo_to_wgs84(lat: float, lon: float) -> Tuple[float, float]:
    """Convert Old Tokyo Datum (旧日本測地系) coordinates to WGS84 (JGD2011), accuracy < 1m in Japan."""
    w_lat = lat - 0.00010695 * lat + 0.000017464 * lon + 0.0046017
    w_lon = lon - 0.000046038 * lat - 0.000083043 * lon + 0.010040
    return round(w_lat, 6), round(w_lon, 6)

# Complete 47 Japanese prefectures:
# key: ja_full -> (ja_short, en_excel_no_suffix, en_label_with_suffix)
PREFECTURES: Dict[str, Tuple[str, str, str]] = {
    "北海道": ("北海道", "Hokkaidō", "Hokkaidō"),
    "青森県": ("青森", "Aomori", "Aomori-ken"),
    "岩手県": ("岩手", "Iwate", "Iwate-ken"),
    "宮城県": ("宮城", "Miyagi", "Miyagi-ken"),
    "秋田県": ("秋田", "Akita", "Akita-ken"),
    "山形県": ("山形", "Yamagata", "Yamagata-ken"),
    "福島県": ("福島", "Fukushima", "Fukushima-ken"),
    "茨城県": ("茨城", "Ibaraki", "Ibaraki-ken"),
    "栃木県": ("栃木", "Tochigi", "Tochigi-ken"),
    "群馬県": ("群馬", "Gunma", "Gunma-ken"),
    "埼玉県": ("埼玉", "Saitama", "Saitama-ken"),
    "千葉県": ("千葉", "Chiba", "Chiba-ken"),
    "東京都": ("東京", "Tōkyō", "Tōkyō-to"),
    "神奈川県": ("神奈川", "Kanagawa", "Kanagawa-ken"),
    "新潟県": ("新潟", "Niigata", "Niigata-ken"),
    "富山県": ("富山", "Toyama", "Toyama-ken"),
    "石川県": ("石川", "Ishikawa", "Ishikawa-ken"),
    "福井県": ("福井", "Fukui", "Fukui-ken"),
    "山梨県": ("山梨", "Yamanashi", "Yamanashi-ken"),
    "長野県": ("長野", "Nagano", "Nagano-ken"),
    "岐阜県": ("岐阜", "Gifu", "Gifu-ken"),
    "静岡県": ("静岡", "Shizuoka", "Shizuoka-ken"),
    "愛知県": ("愛知", "Aichi", "Aichi-ken"),
    "三重県": ("三重", "Mie", "Mie-ken"),
    "滋賀県": ("滋賀", "Shiga", "Shiga-ken"),
    "京都府": ("京都", "Kyōto", "Kyōto-fu"),
    "大阪府": ("大阪", "Ōsaka", "Ōsaka-fu"),
    "兵庫県": ("兵庫", "Hyōgo", "Hyōgo-ken"),
    "奈良県": ("奈良", "Nara", "Nara-ken"),
    "和歌山県": ("和歌山", "Wakayama", "Wakayama-ken"),
    "鳥取県": ("鳥取", "Tottori", "Tottori-ken"),
    "島根県": ("島根", "Shimane", "Shimane-ken"),
    "岡山県": ("岡山", "Okayama", "Okayama-ken"),
    "広島県": ("広島", "Hiroshima", "Hiroshima-ken"),
    "山口県": ("山口", "Yamaguchi", "Yamaguchi-ken"),
    "徳島県": ("徳島", "Tokushima", "Tokushima-ken"),
    "香川県": ("香川", "Kagawa", "Kagawa-ken"),
    "愛媛県": ("愛媛", "Ehime", "Ehime-ken"),
    "高知県": ("高知", "Kōchi", "Kōchi-ken"),
    "福岡県": ("福岡", "Fukuoka", "Fukuoka-ken"),
    "佐賀県": ("佐賀", "Saga", "Saga-ken"),
    "長崎県": ("長崎", "Nagasaki", "Nagasaki-ken"),
    "熊本県": ("熊本", "Kumamoto", "Kumamoto-ken"),
    "大分県": ("大分", "Ōita", "Ōita-ken"),
    "宮崎県": ("宮崎", "Miyazaki", "Miyazaki-ken"),
    "鹿児島県": ("鹿児島", "Kagoshima", "Kagoshima-ken"),
    "沖縄県": ("沖縄", "Okinawa", "Okinawa-ken"),
}

# English/ASCII prefecture lookup fallback
_PREF_EN_MAP: Dict[str, str] = {}
for _ja_full, (_ja_short, _en_excel, _en_label) in PREFECTURES.items():
    ascii_key = (
        _en_excel.lower()
        .replace("ō", "o")
        .replace("ū", "u")
        .replace("ā", "a")
    )
    _PREF_EN_MAP[ascii_key] = _ja_full
    _PREF_EN_MAP[f"{ascii_key} prefecture"] = _ja_full
    _PREF_EN_MAP[f"{ascii_key}-ken"] = _ja_full
    _PREF_EN_MAP[f"{ascii_key}-fu"] = _ja_full
    _PREF_EN_MAP[f"{ascii_key}-to"] = _ja_full
    _PREF_EN_MAP[_en_excel.lower()] = _ja_full

# Common country names EN <-> JA
COUNTRY_JA_MAP: Dict[str, str] = {
    "JP": "日本",
    "TW": "台湾",
    "TH": "タイ",
    "KR": "韓国",
    "CN": "中国",
    "VN": "ベトナム",
    "MY": "マレーシア",
    "ID": "インドネシア",
    "PH": "フィリピン",
    "LA": "ラオス",
    "MM": "ミャンマー",
    "NP": "ネパール",
    "IN": "インド",
    "US": "アメリカ",
    "CA": "カナダ",
    "AU": "オーストラリア",
    "NZ": "ニュージーランド",
    "RU": "ロシア",
    "DE": "ドイツ",
    "FR": "フランス",
    "GB": "イギリス",
    "IT": "イタリア",
    "ES": "スペイン",
}

COUNTRY_EN_MAP: Dict[str, str] = {
    "JP": "Japan",
    "TW": "Taiwan",
    "TH": "Thailand",
    "KR": "South Korea",
    "CN": "China",
    "VN": "Vietnam",
    "MY": "Malaysia",
    "ID": "Indonesia",
    "PH": "Philippines",
    "LA": "Laos",
    "MM": "Myanmar",
    "NP": "Nepal",
    "IN": "India",
    "US": "USA",
    "CA": "Canada",
    "AU": "Australia",
    "NZ": "New Zealand",
}


def parse_coordinates(raw: str) -> Tuple[float, float]:
    """Parse lat/lon from decimal text, DMS notation, or Google Maps URLs."""
    text = (raw or "").strip()
    if not text:
        raise ValueError("座標が入力されていません")

    # Normalize full-width characters
    trans = str.maketrans("０１２３４５６７８９．，−ー　＋", "0123456789.,-- +")
    text = text.translate(trans)

    # 1. Google Maps URL patterns
    url_patterns = [
        r"!3d(-?\d+(?:\.\d+)?)!4d(-?\d+(?:\.\d+)?)",
        r"@(-?\d+(?:\.\d+)?),\s*(-?\d+(?:\.\d+)?)",
        r"[?&](?:q|ll|query)=(-?\d+(?:\.\d+)?),\s*(-?\d+(?:\.\d+)?)",
        r"/place/(-?\d+(?:\.\d+)?),\s*(-?\d+(?:\.\d+)?)",
    ]
    for pat in url_patterns:
        m = re.search(pat, text)
        if m:
            lat, lon = float(m.group(1)), float(m.group(2))
            _validate_lat_lon(lat, lon)
            return lat, lon

    # 2. DMS format e.g. 34°06'53.6"N 134°02'55.7"E
    dms_pat = re.compile(
        r"([NSns])?\s*(\d{1,3})\s*[°度]\s*(\d{1,2})\s*[′'分]\s*(\d{1,2}(?:\.\d+)?)\s*[″\"秒]?\s*([NSns])?"
        r"[\s,/]+"
        r"([EWew])?\s*(\d{1,3})\s*[°度]\s*(\d{1,2})\s*[′'分]\s*(\d{1,2}(?:\.\d+)?)\s*[″\"秒]?\s*([EWew])?"
    )
    m = dms_pat.search(text)
    if m:
        lat_d, lat_m, lat_s = float(m.group(2)), float(m.group(3)), float(m.group(4))
        lon_d, lon_m, lon_s = float(m.group(7)), float(m.group(8)), float(m.group(9))
        if lat_m >= 60 or lon_m >= 60 or lat_s >= 60 or lon_s >= 60:
            raise ValueError("度分秒（DMS）の分または秒が60以上になっています。表記をご確認ください")
        lat = lat_d + lat_m / 60.0 + lat_s / 3600.0
        ns = (m.group(1) or m.group(5) or "N").upper()
        if ns == "S":
            lat = -lat
        lon = lon_d + lon_m / 60.0 + lon_s / 3600.0
        ew = (m.group(6) or m.group(10) or "E").upper()
        if ew == "W":
            lon = -lon
        _validate_lat_lon(lat, lon)
        return round(lat, 7), round(lon, 7)

    # 2b. DMM (Degrees + Decimal Minutes) format e.g. 34°06.893'N 134°02.928'E or 34度06.893分 134度02.928分
    dmm_pat = re.compile(
        r"([NSns])?\s*(\d{1,3})\s*[°度]\s*(\d{1,2}(?:\.\d+)?)\s*[′'分]\s*([NSns])?"
        r"[\s,/]+"
        r"([EWew])?\s*(\d{1,3})\s*[°度]\s*(\d{1,2}(?:\.\d+)?)\s*[′'分]\s*([EWew])?"
    )
    m = dmm_pat.search(text)
    if m:
        lat_d, lat_m = float(m.group(2)), float(m.group(3))
        lon_d, lon_m = float(m.group(6)), float(m.group(7))
        if lat_m >= 60 or lon_m >= 60:
            raise ValueError("度分（DMM）の分が60以上になっています。表記をご確認ください")
        lat = lat_d + lat_m / 60.0
        ns = (m.group(1) or m.group(4) or "N").upper()
        if ns == "S":
            lat = -lat
        lon = lon_d + lon_m / 60.0
        ew = (m.group(5) or m.group(8) or "E").upper()
        if ew == "W":
            lon = -lon
        _validate_lat_lon(lat, lon)
        return round(lat, 7), round(lon, 7)

    # 3. Decimal pairs e.g. "34.1149, 134.0488" or "N34.1149 E134.0488"
    dec_pat = re.compile(
        r"([NSns])?\s*(-?\d{1,3}(?:\.\d+)?)\s*([NSns])?"
        r"[\s,;/]+"
        r"([EWew])?\s*(-?\d{1,3}(?:\.\d+)?)\s*([EWew])?"
    )
    m = dec_pat.search(text)
    if m:
        lat = float(m.group(2))
        ns = (m.group(1) or m.group(3) or "").upper()
        if ns == "S" and lat > 0:
            lat = -lat
        lon = float(m.group(5))
        ew = (m.group(4) or m.group(6) or "").upper()
        if ew == "W" and lon > 0:
            lon = -lon
        if abs(lat) > 90.0 and abs(lon) <= 90.0:
            raise ValueError(
                f"緯度と経度が逆になっている可能性があります（入力: {lat}, {lon} → 緯度, 経度 の順にしてください）"
            )
        _validate_lat_lon(lat, lon)
        return lat, lon

    raise ValueError("座標を読み取れませんでした（例: 34.1149, 134.0488 / 34°06.89'N 134°02.93'E / GoogleマップURL）")


def _validate_lat_lon(lat: float, lon: float) -> None:
    if not (-90.0 <= lat <= 90.0 and -180.0 <= lon <= 180.0):
        raise ValueError(f"緯度または経度が範囲外です: lat={lat}, lon={lon}")


def _http_get_json(url: str, timeout: float = 8.0) -> Any:
    req = urllib.request.Request(url, headers={"User-Agent": USER_AGENT})
    with urllib.request.urlopen(req, timeout=timeout) as resp:
        raw = resp.read().decode("utf-8", errors="replace")
        return json.loads(raw)


def _in_japan_bbox(lat: float, lon: float) -> bool:
    return 20.0 <= lat <= 46.5 and 122.0 <= lon <= 154.5


def fetch_elevation(lat: float, lon: float) -> Tuple[Optional[int], str]:
    """Fetch elevation in integer meters. Uses GSI DEM in Japan, Open-Meteo as fallback."""
    if _in_japan_bbox(lat, lon):
        try:
            url = (
                "https://cyberjapandata2.gsi.go.jp/general/dem/scripts/getelevation.php"
                f"?lon={lon:.7f}&lat={lat:.7f}&outtype=JSON"
            )
            data = _http_get_json(url, timeout=6.0)
            elev = data.get("elevation")
            if elev is not None and elev != "-----":
                val = float(elev)
                src = data.get("hsrc") or "GSI"
                return int(round(val)), f"国土地理院 ({src})"
        except Exception:
            pass

    # Fallback: Open-Meteo Elevation API
    try:
        url = (
            "https://api.open-meteo.com/v1/elevation"
            f"?latitude={lat:.6f}&longitude={lon:.6f}"
        )
        data = _http_get_json(url, timeout=6.0)
        elevs = data.get("elevation")
        if isinstance(elevs, list) and elevs and elevs[0] is not None:
            return int(round(float(elevs[0]))), "Open-Meteo"
    except Exception:
        pass

    return None, ""


# Built-in tricky compound readings where pykakasi or naive macron rules frequently misread
_BUILTIN_PLACE_READINGS: Dict[str, str] = {
    "井上": "Inoue",
    "尾上": "Onoue",
    "松浦": "Matsuura",
    "勝浦": "Katsuura",
    "大岡": "Ōoka",
    "高尾": "Takao",
    "青梅": "Ōme",
    "江の島": "Enoshima",
    "江ノ島": "Enoshima",
    "足尾": "Ashio",
    "足尾町": "Ashio-machi",
    "入倉": "Irikura",
    "美馬町": "Mima-chō",
    "竜王山": "Ryūō-zan",
    "龍王山": "Ryūō-zan",
    "面ノ木峠": "Mennoki-tōge",
    "英彦山": "Hikosan",
    "彦山": "Hikosan",
    "丸の内": "Marunouchi",
    "中之島": "Nakanoshima",
    # Ryukyu / Yaeyama / Amami / Ogasawara frequent entomology localities
    "与那国": "Yonaguni",
    "祖納": "Sonai",
    "租納": "Sonai",
    "久部良": "Kubura",
    "比川": "Higawa",
    "宇良部岳": "Mt. Urabu",
    "東崎": "Agarizaki",
    "西崎": "Irizaki",
    "西表": "Iriomote",
    "上原": "Uehara",
    "大原": "Ōhara",
    "南風見": "Haemi",
    "船浮": "Funauki",
    "白浜": "Shirahama",
    "波照間": "Hateruma",
    "竹富": "Taketomi",
    "真栄里": "Maezato",
    "川平": "Kabira",
    "於茂登岳": "Mt. Omoto",
    "奥間": "Okuma",
    "与那覇岳": "Mt. Yonaha",
    "平良": "Hirara",
    "湯湾": "Yuwan",
    "湯湾岳": "Mt. Yuwan",
    "父島": "Chichijima",
    "母島": "Hahajima",
}

_KANJI_CHOME_MAP = {
    "一": "1", "二": "2", "三": "3", "四": "4", "五": "5",
    "六": "6", "七": "7", "八": "8", "九": "9", "十": "10",
}


def _strip_aza_prefix(s: str) -> str:
    """Strip cadastral '大字' / '小字' / '字' prefixes from Japanese oaza/sub-locality names."""
    t = (s or "").strip().replace("\u3000", " ").strip()
    if not t:
        return ""
    return re.sub(r"^(?:大字|小字|字)\s*(?=\S)", "", t).strip()


_REQ_USER_READINGS: contextvars.ContextVar[Optional[Dict[str, str]]] = contextvars.ContextVar(
    "req_user_readings", default=None
)


@contextlib.contextmanager
def scoped_user_readings(readings: Optional[Dict[str, str]]):
    clean: Dict[str, str] = {}
    if isinstance(readings, dict):
        for k, v in readings.items():
            ks, vs = str(k or "").strip(), str(v or "").strip()
            if ks and vs:
                clean[ks] = vs
    tok = _REQ_USER_READINGS.set(clean)
    try:
        yield
    finally:
        _REQ_USER_READINGS.reset(tok)


def _get_user_readings() -> Dict[str, str]:
    scoped = _REQ_USER_READINGS.get()
    if scoped is not None:
        return scoped
    if readings_store is None:
        return {}
    try:
        return readings_store.get_readings(sync_drive=False)
    except Exception:
        return {}


def is_reading_covered_by_user_dict(ja_text: str) -> bool:
    """Return True if the Kanji place text is matched by the user's custom reading dictionary."""
    ja_clean = (ja_text or "").strip()
    if not ja_clean:
        return False
    user_dict = _get_user_readings()
    if not user_dict:
        return False
    if ja_clean in user_dict:
        return True
    # Also check if removing all matched user-dict keys leaves no Kanji
    rem = ja_clean
    for k in sorted(user_dict.keys(), key=len, reverse=True):
        if k in rem:
            rem = rem.replace(k, "")
    return not bool(re.search(r"[\u4e00-\u9fff]", rem))


def _apply_macrons(hepburn: str) -> str:
    """Convert Hepburn long vowels (ou/oo -> ō, uu -> ū) cleanly."""
    s = hepburn
    s = re.sub(r"ou", "ō", s)
    s = re.sub(r"Ou", "Ō", s)
    s = re.sub(r"oo", "ō", s)
    s = re.sub(r"Oo", "Ō", s)
    s = re.sub(r"uu", "ū", s)
    s = re.sub(r"Uu", "Ū", s)
    return s


def _capitalize_part(s: str) -> str:
    if not s:
        return s
    return s[0].upper() + s[1:]


def ja_to_hepburn(text: str, pref_hint: str = "") -> str:
    """Convert Japanese place name text into Hepburn romaji with macrons, official muni readings, and user dict."""
    text = _strip_aza_prefix(text)
    if not text:
        return ""

    # 1. Exact match in user's custom reading dictionary
    user_dict = _get_user_readings()
    if text in user_dict:
        return user_dict[text]

    # 2. Exact match in official 1,926 municipality master
    muni_hit = lookup_municipality_en(text, pref_hint)
    if muni_hit:
        return muni_hit

    # 3. Exact match in built-in tricky reading table
    if text in _BUILTIN_PLACE_READINGS:
        return _BUILTIN_PLACE_READINGS[text]

    if _KKS is None:
        return text

    # Split administrative suffixes so we hyphenate them nicely
    # e.g. "美馬町入倉" -> ["美馬町", "入倉"] -> "Mima-chō, Irikura"
    # e.g. "相模原市緑区" -> "Sagamihara-shi, Midori-ku"
    admin_re = re.compile(r"([^市区町村郡、,\s]+[市区町村郡])")
    chome_re = re.compile(r"^(.+?)([一二三四五六七八九十]|\d+)丁目$")
    chunks = [_strip_aza_prefix(c) for c in re.split(r"[、,\s]+", text) if c.strip()]
    results: List[str] = []

    for chunk in chunks:
        if not chunk:
            continue
        if chunk in user_dict:
            results.append(user_dict[chunk])
            continue
        m_hit = lookup_municipality_en(chunk, pref_hint)
        if m_hit:
            results.append(m_hit)
            continue
        if chunk in _BUILTIN_PLACE_READINGS:
            results.append(_BUILTIN_PLACE_READINGS[chunk])
            continue
        if re.fullmatch(r"[A-Za-z0-9\s\-.,ōūāīēŌŪĀĪĒ'()]+", chunk):
            results.append(chunk)
            continue

        # Handle chōme BEFORE admin_re so e.g. "真砂町一丁目" becomes "Masago-chō 1-chōme" (not "Masago-chō, Itchōme")
        m_ch = chome_re.match(chunk)
        if m_ch:
            base_ja, num_ja = m_ch.group(1), m_ch.group(2)
            num_str = _KANJI_CHOME_MAP.get(num_ja, num_ja)
            base_en = ja_to_hepburn(base_ja, pref_hint=pref_hint)
            results.append(f"{base_en} {num_str}-chōme")
            continue

        parts: List[str] = []
        pos = 0
        for m in admin_re.finditer(chunk):
            if m.start() > pos:
                parts.append(chunk[pos : m.start()])
            parts.append(m.group(1))
            pos = m.end()
        if pos < len(chunk):
            parts.append(chunk[pos:])

        for part in parts:
            results.append(_convert_single_ja_token(part, user_dict=user_dict, pref_hint=pref_hint))

    return ", ".join(r for r in results if r)


def _convert_single_ja_token(
    token: str,
    user_dict: Optional[Dict[str, str]] = None,
    pref_hint: str = "",
) -> str:
    """Convert a single Japanese place token (e.g., 美馬市, 美馬町, 入倉, 竜王山, 江の島二丁目) to Hepburn w/ macrons."""
    if not token:
        return token
    ud = user_dict if user_dict is not None else _get_user_readings()
    if token in ud:
        return ud[token]
    m_hit = lookup_municipality_en(token, pref_hint)
    if m_hit:
        return m_hit
    if token in _BUILTIN_PLACE_READINGS:
        return _BUILTIN_PLACE_READINGS[token]

    # Check chōme suffix (e.g. 江の島二丁目 -> Enoshima 2-chōme, 南青山3丁目 -> Minamiaoyama 3-chōme)
    m_chome = re.match(r"^(.+?)([一二三四五六七八九十]|\d+)丁目$", token)
    if m_chome:
        base_ja, num_ja = m_chome.group(1), m_chome.group(2)
        num_str = _KANJI_CHOME_MAP.get(num_ja, num_ja)
        base_en = _convert_single_ja_token(base_ja, user_dict=ud, pref_hint=pref_hint)
        return f"{base_en} {num_str}-chōme"

    # Check Hokkaido-style 条 / 線 (e.g. 東3条 -> Higashi 3-jō)
    m_jo = re.match(r"^(.+?)(\d+)条$", token)
    if m_jo:
        base_en = _convert_single_ja_token(m_jo.group(1), user_dict=ud, pref_hint=pref_hint)
        return f"{base_en} {m_jo.group(2)}-jō"

    # Longest-prefix match in user_dict or built-in tricky readings (e.g. "足尾町" inside "足尾町深沢")
    combined_override = dict(_BUILTIN_PLACE_READINGS)
    combined_override.update(ud)
    for k in sorted(combined_override.keys(), key=len, reverse=True):
        if len(k) >= 2 and token.startswith(k) and len(token) > len(k):
            rest = token[len(k) :]
            if rest in ("市", "区", "郡", "峠"):
                sfx_map = {"市": "-shi", "区": "-ku", "郡": "-gun", "峠": "-tōge"}
                return f"{combined_override[k]}{sfx_map[rest]}"
            if rest == "町":
                sfx = "-machi" if _kakasi_word(token).endswith("machi") else "-chō"
                return f"{combined_override[k]}{sfx}"
            if rest == "村":
                sfx = "-son" if _kakasi_word(token).endswith("son") else "-mura"
                return f"{combined_override[k]}{sfx}"
            if rest == "山":
                return f"{combined_override[k]}-san"
            rest_en = _convert_single_ja_token(rest, user_dict=ud, pref_hint=pref_hint)
            return f"{combined_override[k]}, {rest_en}" if "-" in combined_override[k] else f"{combined_override[k]} {rest_en}"

    if _KKS is None:
        return token

    # Check common geographic/administrative suffixes
    suffix_rules = [
        ("市", "-shi"),
        ("区", "-ku"),
        ("郡", "-gun"),
        ("峠", "-tōge"),
    ]
    for kanji, rom in suffix_rules:
        if len(token) >= 2 and token.endswith(kanji):
            stem = token[:-1]
            stem_rom = combined_override.get(stem) or _capitalize_part(_kakasi_word(stem))
            return f"{stem_rom}{rom}"

    # 町 can be -chō or -machi; 村 can be -mura or -son
    if len(token) >= 2 and token.endswith("町"):
        full = _kakasi_word(token)
        if full.endswith("machi"):
            stem = full[:-5]
            return f"{_capitalize_part(stem)}-machi"
        if full.endswith("chō") or full.endswith("cho"):
            stem = full[:-3]
            return f"{_capitalize_part(stem)}-chō"
        stem_rom = _kakasi_word(token[:-1])
        return f"{_capitalize_part(stem_rom)}-chō"

    if len(token) >= 2 and token.endswith("村"):
        full = _kakasi_word(token)
        if full.endswith("mura"):
            stem = full[:-4]
            return f"{_capitalize_part(stem)}-mura"
        if full.endswith("son"):
            stem = full[:-3]
            return f"{_capitalize_part(stem)}-son"
        stem_rom = _kakasi_word(token[:-1])
        return f"{_capitalize_part(stem_rom)}-mura"

    if len(token) >= 2 and token.endswith("山"):
        full = _kakasi_word(token)
        for sfx in ("yama", "san", "zan"):
            if full.endswith(sfx) and len(full) > len(sfx):
                return f"{_capitalize_part(full[:-len(sfx)])}-{sfx}"
        return _capitalize_part(full)

    if len(token) >= 2 and token.endswith("岳"):
        full = _kakasi_word(token)
        for sfx in ("dake", "take"):
            if full.endswith(sfx) and len(full) > len(sfx):
                return f"{_capitalize_part(full[:-len(sfx)])}-{sfx}"
        return _capitalize_part(full)

    return _capitalize_part(_kakasi_word(token))


def _kakasi_word(ja: str) -> str:
    """Convert Japanese text to Hepburn applying macrons strictly within each morpheme (prevents cross-kanji collapse)."""
    ja = _strip_aza_prefix(ja)
    if not ja or _KKS is None:
        return ja
    # Split on medial の/ノ/之 so "丸の内" -> maru+no+uchi (never "marunōchi") and "中之島" -> naka+no+shima (never "nakayukishima")
    segs = re.split(r"(?<=\S)(の|ノ|之)(?=\S)", ja)
    parts: List[str] = []
    for seg in segs:
        if not seg:
            continue
        if seg in ("の", "ノ", "之"):
            parts.append("no")
            continue
        if seg in _BUILTIN_PLACE_READINGS:
            parts.append(_BUILTIN_PLACE_READINGS[seg].lower())
            continue
        for it in _KKS.convert(seg):
            orig = it.get("orig", "")
            hep = it.get("hepburn", "")
            if orig in _BUILTIN_PLACE_READINGS:
                parts.append(_BUILTIN_PLACE_READINGS[orig].lower())
            else:
                parts.append(_apply_macrons(hep))
    return "".join(parts)


def _format_en_municipality(muni_ja: str, muni_en_raw: str) -> str:
    """Combine English Nominatim municipality name with Japanese suffix (-shi/-chō/-machi/-mura/-ku)."""
    if not muni_ja and not muni_en_raw:
        return ""

    # If we have Japanese municipality, check if it has multiple levels e.g. 相模原市緑区 or 美馬市
    if muni_ja:
        # Check if Nominatim English gives a clean reading (better than kanji guess for tricky readings)
        clean_en = (muni_en_raw or "").strip()
        # Strip English words like "City", "Town", "Village", "Ward", "District"
        clean_en_base = re.sub(
            r"\b(City|Town|Village|Ward|District|County)\b", "", clean_en, flags=re.I
        ).strip(" ,-")

        # If muni_ja is a single unit like 美馬市 or 富士河口湖町
        if muni_ja.count("市") + muni_ja.count("区") + muni_ja.count("町") + muni_ja.count("村") == 1:
            if clean_en_base and not re.search(r"[^\x00-\x7FōūāīēŌŪĀĪĒ]", clean_en_base):
                # Apply macrons carefully only to known suffix or preserve OSM spelling
                if muni_ja.endswith("市"):
                    base = re.sub(r"-shi$", "", clean_en_base, flags=re.I)
                    if base.lower().endswith("shi") and not _kakasi_word(muni_ja[:-1]).lower().endswith("shi"):
                        base = base[:-3]
                    return f"{_apply_macrons_if_needed(base, muni_ja[:-1])}-shi"
                if muni_ja.endswith("区"):
                    base = re.sub(r"-?ku$", "", clean_en_base, flags=re.I)
                    return f"{_apply_macrons_if_needed(base, muni_ja[:-1])}-ku"
                if muni_ja.endswith("町"):
                    # Determine machi vs chō from OSM or pykakasi
                    if re.search(r"-?machi$", clean_en_base, flags=re.I):
                        base = re.sub(r"-?machi$", "", clean_en_base, flags=re.I)
                        return f"{_apply_macrons_if_needed(base, muni_ja[:-1])}-machi"
                    if re.search(r"-?ch[oō]$", clean_en_base, flags=re.I):
                        base = re.sub(r"-?ch[oō]$", "", clean_en_base, flags=re.I)
                        return f"{_apply_macrons_if_needed(base, muni_ja[:-1])}-chō"
                    kks_full = _kakasi_word(muni_ja)
                    sfx = "-machi" if kks_full.endswith("machi") else "-chō"
                    return f"{_apply_macrons_if_needed(clean_en_base, muni_ja[:-1])}{sfx}"
                if muni_ja.endswith("村"):
                    if re.search(r"-?son$", clean_en_base, flags=re.I):
                        base = re.sub(r"-?son$", "", clean_en_base, flags=re.I)
                        return f"{_apply_macrons_if_needed(base, muni_ja[:-1])}-son"
                    if re.search(r"-?mura$", clean_en_base, flags=re.I):
                        base = re.sub(r"-?mura$", "", clean_en_base, flags=re.I)
                        return f"{_apply_macrons_if_needed(base, muni_ja[:-1])}-mura"
                    kks_full = _kakasi_word(muni_ja)
                    sfx = "-son" if kks_full.endswith("son") else "-mura"
                    return f"{_apply_macrons_if_needed(clean_en_base, muni_ja[:-1])}{sfx}"
        # Multi-part (e.g., 相模原市緑区) or fallback
        return ja_to_hepburn(muni_ja)

    return muni_en_raw


def _apply_macrons_if_needed(en_stem: str, ja_stem: str) -> str:
    """Transfer macrons from pykakasi Hepburn reading onto OSM English stem when spellings match."""
    en_stem = en_stem.strip()
    if not en_stem or not ja_stem or _KKS is None:
        return en_stem
    kks = _capitalize_part(_kakasi_word(ja_stem))
    # Compare ASCII-normalized forms; if they match, kks has accurate macrons!
    kks_ascii = kks.lower().replace("ō", "o").replace("ū", "u")
    en_ascii = en_stem.lower().replace("ō", "o").replace("ū", "u").replace("ou", "o").replace("oo", "o").replace("uu", "u")
    if kks_ascii == en_ascii:
        return kks
    return en_stem


def _clean_gsi_lv01(lv01: str) -> str:
    """Clean GSI lv01Nm string (strip cadastral 大字/字 prefixes and placeholder dashes)."""
    s = (lv01 or "").strip()
    s = s.replace("\u3000", " ").strip()
    if s in ("-", "−", "―", "—"):
        return ""
    return _strip_aza_prefix(s)


def haversine_meters(lat1: float, lon1: float, lat2: float, lon2: float) -> float:
    """Great-circle distance between two WGS84 points in meters."""
    r = 6371000.0
    p1, p2 = math.radians(lat1), math.radians(lat2)
    dp = math.radians(lat2 - lat1)
    dl = math.radians(lon2 - lon1)
    a = math.sin(dp / 2) ** 2 + math.cos(p1) * math.cos(p2) * math.sin(dl / 2) ** 2
    return 2.0 * r * math.asin(min(1.0, math.sqrt(a)))


def offset_lat_lon(lat: float, lon: float, dist_m: float, bearing_deg: float) -> Tuple[float, float]:
    """Offset a lat/lon coordinate by dist_m meters along bearing_deg (0=N, 90=E, 180=S, 270=W)."""
    rad = math.radians(bearing_deg)
    dlat = (dist_m * math.cos(rad)) / 111320.0
    dlon = (dist_m * math.sin(rad)) / max(1e-6, 111320.0 * math.cos(math.radians(lat)))
    return lat + dlat, lon + dlon


def format_error_meters(meters: float) -> str:
    """Format an uncertainty radius in meters into a clean entomological string (e.g. 100m, 500m, 1.5km, 12km)."""
    m = max(50.0, float(meters))
    if m < 1000.0:
        # Round nicely to nearest 50m or 100m
        if m <= 150:
            return "100m"
        if m <= 350:
            return f"{int(round(m / 50.0) * 50)}m"
        return f"{int(round(m / 100.0) * 100)}m"
    km = m / 1000.0
    if km < 3.0:
        r_km = round(km * 2.0) / 2.0  # 1km, 1.5km, 2km, 2.5km
        return f"{int(r_km)}km" if r_km == int(r_km) else f"{r_km:.1f}km"
    return f"{int(round(km))}km"


def _fetch_gsi_reverse(lat: float, lon: float) -> Tuple[str, str]:
    """Return (muniCd, lv01Nm) from GSI reverse geocoder (empty strings if offshore / outside Japan)."""
    if not _in_japan_bbox(lat, lon):
        return "", ""
    try:
        gsi_url = (
            "https://mreversegeocoder.gsi.go.jp/reverse-geocoder/LonLatToAddress"
            f"?lat={lat:.7f}&lon={lon:.7f}"
        )
        gsi_data = _http_get_json(gsi_url, timeout=5.0)
        results = gsi_data.get("results") or {}
        muni_cd = str(results.get("muniCd") or "").strip()
        lv01 = _clean_gsi_lv01(results.get("lv01Nm") or "")
        return muni_cd, lv01
    except Exception:
        return "", ""


_COMPASS_8 = [
    (0, "北"), (45, "北東"), (90, "東"), (135, "南東"),
    (180, "南"), (225, "南西"), (270, "西"), (315, "北西"),
]


def _find_nearest_japan_land(lat: float, lon: float) -> Optional[Tuple[float, float, int, str, str, str]]:
    """If a coordinate in Japan falls slightly offshore, probe concentric rings to find nearest land."""
    for dist_m in (50, 150, 300, 600):
        probes = [(*offset_lat_lon(lat, lon, dist_m, deg), dist_m, dname) for deg, dname in _COMPASS_8]
        with concurrent.futures.ThreadPoolExecutor(max_workers=8) as pool:
            futs = [pool.submit(_fetch_gsi_reverse, plat, plon) for plat, plon, _, _ in probes]
            for (plat, plon, dm, dname), fut in zip(probes, futs):
                mcd, lv = fut.result()
                if mcd:
                    return plat, plon, dm, dname, mcd, lv
    return None


def _find_nearby_japan_boundaries(lat: float, lon: float, center_muni_cd: str, radius_m: int = 100) -> List[str]:
    """Check 4 cardinal points 100m away via GSI and return concrete neighboring municipality names."""
    if not center_muni_cd or not _in_japan_bbox(lat, lon):
        return []
    center5 = center_muni_cd.zfill(5)
    pts = [offset_lat_lon(lat, lon, radius_m, deg) for deg in (0, 90, 180, 270)]
    neighbors: List[str] = []
    seen = set()
    with concurrent.futures.ThreadPoolExecutor(max_workers=4) as pool:
        futs = [pool.submit(_fetch_gsi_reverse, plat, plon) for plat, plon in pts]
        for fut in futs:
            mcd, _ = fut.result()
            if mcd and mcd.zfill(5) != center5:
                code5 = mcd.zfill(5)
                if code5 in seen:
                    continue
                seen.add(code5)
                hit = lookup_municipality_by_code(code5)
                neighbors.append(f"{hit[0]}{hit[1]}" if hit else f"自治体コード:{code5}")
    return neighbors


def _norm_romaji_ascii(s: str) -> str:
    return re.sub(
        r"[^a-z]",
        "",
        (s or "").lower()
        .replace("ō", "o").replace("ū", "u").replace("ā", "a")
        .replace("ou", "o").replace("oo", "o").replace("uu", "u"),
    )


def _check_difficult_place_reading(
    ja_text: str,
    en_text: str,
    nom_en_text: str,
    kind_label: str,
) -> Optional[str]:
    """Warn the researcher when a Kanji place name's English reading may be difficult/uncertain."""
    ja_clean = (ja_text or "").strip()
    if not ja_clean or not re.search(r"[\u4e00-\u9fff]", ja_clean):
        return None
    if not en_text:
        return None

    # Suppress warning if user has explicitly saved this reading in their custom dictionary
    if is_reading_covered_by_user_dict(ja_clean):
        return None

    en_norm = _norm_romaji_ascii(en_text)
    nom_norm = _norm_romaji_ascii(nom_en_text)

    # Strip common admin suffixes when comparing stems
    for sfx in ("shi", "cho", "machi", "mura", "son", "ku", "gun", "chome"):
        if en_norm.endswith(sfx) and len(en_norm) > len(sfx) + 2:
            en_norm = en_norm[: -len(sfx)]
        if nom_norm.endswith(sfx) and len(nom_norm) > len(sfx) + 2:
            nom_norm = nom_norm[: -len(sfx)]

    if nom_norm:
        if nom_norm in en_norm or en_norm in nom_norm:
            return None
        return (
            f"難読地名の可能性：{kind_label}「{ja_clean}」の読みが一致しません"
            f"（自動変換: {en_text} ／ 地図英語表記: {nom_en_text}）。合っているか確認してください"
        )

    # No verified OSM English reading available -> Kanji was converted purely by pykakasi
    return (
        f"難読地名の可能性：{kind_label}「{ja_clean}」の英語表記「{en_text}」は漢字からの自動推定です"
        "（正しい読みかどうか確定できないため確認してください）"
    )


def _is_clean_latin_place(s: str) -> bool:
    """Return True if text is a clean Latin/English place name (no Kanji/Kana)."""
    t = (s or "").strip()
    if not t:
        return False
    if re.search(r"[\u3040-\u30ff\u4e00-\u9fff]", t):
        return False
    return bool(re.search(r"[A-Za-z]", t))


def _format_osm_detail_en(ja_part: str, osm_en_raw: str) -> str:
    """Format an OSM-verified English sub-locality name cleanly, preserving accurate readings and macrons."""
    en = (osm_en_raw or "").strip()
    if not _is_clean_latin_place(en):
        return ""
    # Strip trailing bare chōme digits from OSM quarter/neighbourhood when ja_part has no chōme
    # e.g. ja="丸の内", osm_en="Marunouchi 1" -> "Marunouchi"
    if not re.search(r"丁目$", ja_part):
        en = re.sub(r"\s+\d+$", "", en).strip()
    # Clean trailing English "Chome" -> "-chōme" if present
    en = re.sub(r"\s*(\d+)\s*-?\s*ch[oō]me\b", r" \1-chōme", en, flags=re.I)
    # Apply macrons from pykakasi ONLY when ASCII stems match cleanly (e.g. Chuo -> Chūō, Ohara -> Ōhara)
    if not re.search(r"[ōūāīēŌŪĀĪĒ]", en) and not re.search(r"(?:の|ノ|之)", ja_part):
        en = _apply_macrons_if_needed(en, ja_part)
    return en


def _resolve_detail_en(
    detail_ja: str,
    pref_ja_full: str,
    osm_ja_to_en: Dict[str, str],
) -> Tuple[str, bool]:
    """Resolve English reading for detail_ja preferring: user dict -> official/built-in -> OSM verified EN -> pykakasi."""
    text = _strip_aza_prefix(detail_ja)
    if not text:
        return "", True

    user_dict = _get_user_readings()
    chome_re = re.compile(r"^(.+?)([一二三四五六七八九十]|\d+)丁目$")
    chunks = [_strip_aza_prefix(c) for c in re.split(r"[、,\s]+", text) if c.strip()]
    out_parts: List[str] = []
    all_verified = True

    for chunk in chunks:
        if not chunk:
            continue
        if chunk in user_dict:
            out_parts.append(user_dict[chunk])
            continue
        m_hit = lookup_municipality_en(chunk, pref_ja_full)
        if m_hit:
            out_parts.append(m_hit)
            continue
        if chunk in _BUILTIN_PLACE_READINGS:
            out_parts.append(_BUILTIN_PLACE_READINGS[chunk])
            continue
        if chunk in osm_ja_to_en:
            fmt = _format_osm_detail_en(chunk, osm_ja_to_en[chunk])
            if fmt:
                out_parts.append(fmt)
                continue
        m_ch = chome_re.match(chunk)
        if m_ch:
            base_ja, num_ja = m_ch.group(1), m_ch.group(2)
            num_str = _KANJI_CHOME_MAP.get(num_ja, num_ja)
            base_en, base_ok = _resolve_detail_en(base_ja, pref_ja_full, osm_ja_to_en)
            out_parts.append(f"{base_en} {num_str}-chōme")
            if not base_ok:
                all_verified = False
            continue
        # Fallback to pykakasi Hepburn
        out_parts.append(ja_to_hepburn(chunk, pref_hint=pref_ja_full))
        if re.search(r"[\u4e00-\u9fff]", chunk) and not is_reading_covered_by_user_dict(chunk):
            all_verified = False

    return ", ".join(p for p in out_parts if p), all_verified


def reverse_geocode_and_elevation(lat: float, lon: float) -> Dict[str, Any]:
    """Perform reverse geocoding (GSI muniCd master + Nominatim JA/EN) and elevation lookup,
    with coastal land-snap fallback, border proximity warning with neighbor names, and difficult Kanji reading warning.
    """
    warnings: List[str] = []
    uncertain_readings: List[Dict[str, str]] = []
    auto_memo_parts: List[str] = []

    def _get_nom(t_lat: float, t_lon: float, lang: str, delay: float = 0.0) -> Tuple[Dict[str, Any], Optional[str]]:
        if delay:
            time.sleep(delay)
        try:
            url = (
                "https://nominatim.openstreetmap.org/reverse"
                f"?format=jsonv2&lat={t_lat:.7f}&lon={t_lon:.7f}&accept-language={lang}&zoom=18&addressdetails=1"
            )
            return _http_get_json(url, timeout=8.0), None
        except Exception as e:
            return {}, str(e)

    in_jp_box = _in_japan_bbox(lat, lon)
    with concurrent.futures.ThreadPoolExecutor(max_workers=4) as pool:
        f_elev = pool.submit(fetch_elevation, lat, lon)
        f_gsi = pool.submit(_fetch_gsi_reverse, lat, lon)
        # Fetch both EN and JA from Nominatim (staggered 0.25s) so sub-localities (e.g. 祖納/久部良/比川/白浜) & landmarks work!
        f_en = pool.submit(_get_nom, lat, lon, "en", 0.0)
        f_ja = pool.submit(_get_nom, lat, lon, "ja", 0.25)

        elevation, elev_source = f_elev.result()
        gsi_muni_cd, gsi_lv01 = f_gsi.result()
        nom_en, err_en = f_en.result()
        nom_ja, err_ja = f_ja.result()

    addr_en = nom_en.get("address") or {}
    addr_ja = nom_ja.get("address") or {}
    cc = (addr_en.get("country_code") or addr_ja.get("country_code") or "").upper()
    is_japan = cc == "JP" or (not cc and in_jp_box)

    # Coastal / offshore land-snap if coordinate is in Japan bbox but landed slightly in the sea / outside polygon
    snapped_offshore = False
    has_jp_muni = bool(
        gsi_muni_cd
        or addr_en.get("city") or addr_en.get("town") or addr_en.get("village")
        or addr_ja.get("city") or addr_ja.get("town") or addr_ja.get("village")
    )
    if is_japan and (not gsi_muni_cd or not has_jp_muni):
        snap = _find_nearest_japan_land(lat, lon)
        if snap:
            snap_lat, snap_lon, snap_dist, snap_dir, snap_mcd, snap_lv01 = snap
            snapped_offshore = True
            gsi_muni_cd = snap_mcd
            gsi_lv01 = snap_lv01
            nom_en2, _ = _get_nom(snap_lat, snap_lon, "en", 0.0)
            nom_ja2, _ = _get_nom(snap_lat, snap_lon, "ja", 0.25)
            if nom_en2.get("address"):
                nom_en = nom_en2
                addr_en = nom_en.get("address") or {}
            if nom_ja2.get("address"):
                nom_ja = nom_ja2
                addr_ja = nom_ja.get("address") or {}
            cc = (addr_en.get("country_code") or "JP").upper()
            warnings.append(
                f"座標が海上または境界外だったため、約{snap_dist}m{snap_dir}の海岸・陸地から住所を補完しました（座標自体は元の値のまま保持）"
            )
            auto_memo_parts.append(f"海上から住所補完(約{snap_dist}m{snap_dir})")

    if elevation is None:
        warnings.append("標高の自動取得に失敗しました（海上や欠測エリアの可能性があります）")
    if err_ja and not snapped_offshore and not gsi_muni_cd:
        warnings.append(f"日本語住所の取得に失敗: {err_ja}")
    if err_en and not snapped_offshore and not gsi_muni_cd:
        warnings.append(f"英語住所の取得に失敗: {err_en}")

    if not is_japan:
        gsi_lv01 = ""
        gsi_muni_cd = ""

    if is_japan:
        country_en = "Japan"
        country_ja = "日本"
        country_label = "JAPAN"

        # 1. Unified GSI official municipality lookup via 5-digit muniCd (prevents OSM/GSI border mismatch!)
        gsi_muni_info = lookup_municipality_by_code(gsi_muni_cd) if gsi_muni_cd else None

        # Also extract OSM municipality to detect subtle border disagreements
        osm_city_ja = addr_ja.get("city") or addr_ja.get("town") or addr_ja.get("village") or ""
        osm_ward_ja = addr_ja.get("city_district") or addr_ja.get("suburb") or ""
        if osm_ward_ja and osm_ward_ja.endswith("区") and osm_city_ja and osm_city_ja != osm_ward_ja and osm_ward_ja not in osm_city_ja:
            osm_muni_ja = f"{osm_city_ja}{osm_ward_ja}"
        else:
            osm_muni_ja = osm_city_ja or (osm_ward_ja if osm_ward_ja.endswith(("市", "区", "町", "村")) else "")

        if gsi_muni_info:
            pref_ja_full, muni_ja, muni_en = gsi_muni_info
            # Check user custom dict override for municipality too
            user_dict = _get_user_readings()
            if muni_ja in user_dict:
                muni_en = user_dict[muni_ja]
        else:
            # Fallback to Nominatim if GSI muniCd unavailable
            pref_ja_raw = addr_ja.get("province") or addr_ja.get("state") or ""
            if not pref_ja_raw and (addr_ja.get("city") == "東京都" or "東京都" in (nom_ja.get("display_name") or "")):
                pref_ja_raw = "東京都"
            pref_en_raw = addr_en.get("province") or addr_en.get("state") or ""
            if not pref_en_raw and "tokyo" in (nom_en.get("display_name") or "").lower():
                pref_en_raw = "Tokyo"
            pref_ja_full = ""
            if pref_ja_raw in PREFECTURES:
                pref_ja_full = pref_ja_raw
            else:
                for k in PREFECTURES:
                    if k in pref_ja_raw or (pref_ja_raw and pref_ja_raw in k):
                        pref_ja_full = k
                        break
                if not pref_ja_full and pref_en_raw:
                    pref_ja_full = _PREF_EN_MAP.get(pref_en_raw.strip().lower(), "")

            muni_ja = osm_muni_ja
            official_muni_en = lookup_municipality_en(muni_ja, pref_ja_full)
            if official_muni_en:
                muni_en = official_muni_en
            else:
                city_en = addr_en.get("city") or addr_en.get("town") or addr_en.get("village") or ""
                ward_en = addr_en.get("city_district") or ""
                if osm_ward_ja and osm_ward_ja.endswith("区") and osm_city_ja and osm_ward_ja != osm_city_ja:
                    muni_en = f"{_format_en_municipality(osm_city_ja, city_en)}, {_format_en_municipality(osm_ward_ja, ward_en)}"
                else:
                    muni_en = _format_en_municipality(muni_ja, city_en)
                muni_warn = _check_difficult_place_reading(muni_ja, muni_en, city_en, "市区町村")
                if muni_warn:
                    warnings.append(muni_warn)
                    uncertain_readings.append({"ja": muni_ja, "en": muni_en, "kind": "市区町村"})

        # Prefecture formatted variants
        if pref_ja_full in PREFECTURES:
            pref_ja_short, pref_en_excel, pref_en_label = PREFECTURES[pref_ja_full]
        else:
            pref_ja_short = pref_ja_full
            pref_en_excel = (addr_en.get("province") or addr_en.get("state") or "").replace(" Prefecture", "").strip()
            pref_en_label = f"{pref_en_excel}-ken" if pref_en_excel else ""

        # Check administrative boundary proximity (100m cardinal GSI probes + OSM vs GSI disagreement)
        if gsi_muni_cd and not snapped_offshore:
            neighbors = _find_nearby_japan_boundaries(lat, lon, gsi_muni_cd, radius_m=100)
            osm_differs = bool(
                osm_muni_ja and muni_ja and osm_muni_ja != muni_ja
                and osm_muni_ja not in muni_ja and muni_ja not in osm_muni_ja
            )
            if osm_differs:
                osm_pref = addr_ja.get("province") or addr_ja.get("state") or ""
                osm_label = f"{osm_pref}{osm_muni_ja}".strip()
                if osm_label and all(osm_muni_ja not in nb for nb in neighbors):
                    neighbors.append(f"OSM側: {osm_label}")
            if neighbors:
                nb_str = "・".join(neighbors[:3])
                warnings.append(
                    f"行政境界（県境・市町村境）から約100m以内の地点です（隣接自治体: {nb_str}）。隣の自治体側になっていないかご確認ください"
                )

        # Sub-locality / detail locality (大字・町丁目・集落・山名など)
        osm_same_muni = (
            (not osm_muni_ja)
            or (osm_muni_ja == muni_ja)
            or (osm_muni_ja in muni_ja)
            or (muni_ja in osm_muni_ja)
        )

        # Clean GSI lv01 (大字/字 already stripped in _clean_gsi_lv01; also strip leading muni_ja)
        lv01_clean = _strip_aza_prefix(gsi_lv01)
        if muni_ja and lv01_clean.startswith(muni_ja):
            lv01_clean = _strip_aza_prefix(lv01_clean[len(muni_ja) :])

        # Detect single-oaza municipalities whose lv01Nm simply repeats the municipality stem (e.g. 与那国町 + 字与那国)
        muni_base = muni_ja.split("市")[-1] if ("市" in muni_ja and muni_ja.endswith("区")) else muni_ja
        muni_stem = re.sub(r"[市区町村]$", "", muni_base)
        lv01_is_redundant = bool(lv01_clean and muni_stem and lv01_clean == muni_stem)

        # Extract OSM sub-localities (neighbourhood/hamlet and quarter/non-ward suburb) + JA->EN map
        osm_ja_to_en: Dict[str, str] = {}
        osm_nb_ja = ""
        osm_q_ja = ""
        if osm_same_muni:
            for k in ("neighbourhood", "hamlet", "quarter", "suburb"):
                v_ja = _strip_aza_prefix(addr_ja.get(k) or "")
                v_en = (addr_en.get(k) or "").strip()
                if k == "suburb" and v_ja.endswith("区"):
                    continue
                if v_ja and _is_clean_latin_place(v_en) and v_ja not in osm_ja_to_en:
                    osm_ja_to_en[v_ja] = v_en
            osm_nb_ja = _strip_aza_prefix(addr_ja.get("neighbourhood") or addr_ja.get("hamlet") or "")
            raw_sub_ja = addr_ja.get("suburb") or ""
            osm_q_ja = _strip_aza_prefix(
                addr_ja.get("quarter")
                or (raw_sub_ja if raw_sub_ja and not raw_sub_ja.endswith("区") else "")
                or ""
            )

        if lv01_is_redundant:
            # Prefer finer OSM settlement name (e.g. 与那国町 -> 祖納 / 久部良 / 比川) instead of redundant 字与那国
            if osm_nb_ja and osm_nb_ja != muni_stem:
                detail_ja = osm_nb_ja
            elif osm_q_ja and osm_q_ja != muni_stem:
                detail_ja = osm_q_ja
            else:
                detail_ja = ""
        elif lv01_clean:
            detail_ja = lv01_clean
            # On islands/broad oaza (e.g. 竹富町 西表 + 白浜, 小笠原村 父島 + 西町), append distinct OSM settlement
            if (
                osm_nb_ja
                and len(osm_nb_ja) >= 2
                and osm_nb_ja != lv01_clean
                and osm_nb_ja != muni_stem
                and osm_nb_ja not in lv01_clean
                and lv01_clean not in osm_nb_ja
                and not re.search(r"(?:丁目|番|条|町)$", lv01_clean)
                and not re.search(r"丁目$", osm_nb_ja)
                and len(lv01_clean) <= 3
            ):
                detail_ja = f"{lv01_clean} {osm_nb_ja}"
        else:
            if osm_nb_ja and osm_nb_ja != muni_stem:
                detail_ja = osm_nb_ja
            elif osm_q_ja and osm_q_ja != muni_stem:
                detail_ja = osm_q_ja
            else:
                detail_ja = ""

        # Append natural geographic landmark from OSM if present (山/岳/峠/岬/崎/浜/渓谷/林道/牧場/公園 etc.)
        landmark_ja = (nom_ja.get("name") or "").strip() if osm_same_muni else ""
        landmark_en = (nom_en.get("name") or "").strip() if osm_same_muni else ""
        if landmark_ja and landmark_ja not in (pref_ja_full, muni_ja, detail_ja) and not re.search(r"^\d", landmark_ja):
            if re.search(r"[山岳峠渓谷森滝池湖原公園林道岬崎浜]$", landmark_ja) or landmark_ja.endswith("牧場"):
                if landmark_ja not in detail_ja:
                    detail_ja = f"{detail_ja} {landmark_ja}" if detail_ja else landmark_ja
                    if _is_clean_latin_place(landmark_en) and landmark_ja not in osm_ja_to_en:
                        osm_ja_to_en[landmark_ja] = landmark_en

        if lv01_is_redundant and not detail_ja:
            warnings.append(
                f"「{muni_ja}」は行政上の大字区分が1つ（{muni_stem}）のみのため、詳細地名（集落名・山名・林道名など）は必要に応じて手入力してください"
            )

        nom_detail_en = (
            addr_en.get("neighbourhood")
            or addr_en.get("hamlet")
            or (addr_en.get("quarter") if _strip_aza_prefix(addr_ja.get("quarter") or "") != muni_stem else "")
            or ""
        )
        compare_nom_detail_en = nom_detail_en if (osm_same_muni and _is_clean_latin_place(nom_detail_en)) else ""

        if detail_ja:
            detail_en, detail_verified = _resolve_detail_en(detail_ja, pref_ja_full, osm_ja_to_en)
            if not detail_verified:
                det_warn = _check_difficult_place_reading(detail_ja, detail_en, compare_nom_detail_en, "詳細地名")
                if det_warn:
                    warnings.append(det_warn)
                    uncertain_readings.append({"ja": detail_ja, "en": detail_en, "kind": "詳細地名"})
        else:
            detail_en = ""

        ja_oneline = f"{pref_ja_full}{muni_ja}{detail_ja}".replace(" ", "")

    else:
        # Overseas locality
        country_en = COUNTRY_EN_MAP.get(cc) or addr_en.get("country") or addr_ja.get("country") or ""
        country_ja = COUNTRY_JA_MAP.get(cc) or addr_ja.get("country") or country_en
        country_label = country_en.upper() if country_en else ""

        pref_en_excel = (
            addr_en.get("state")
            or addr_en.get("province")
            or addr_en.get("region")
            or (addr_en.get("county") if (addr_en.get("town") or addr_en.get("city")) else "")
            or ""
        )
        pref_en_label = pref_en_excel
        pref_ja_full = (
            addr_ja.get("state")
            or addr_ja.get("province")
            or (addr_ja.get("county") if (addr_ja.get("town") or addr_ja.get("city")) else "")
            or pref_en_excel
        )
        pref_ja_short = pref_ja_full

        muni_en = (
            addr_en.get("city")
            or addr_en.get("town")
            or addr_en.get("municipality")
            or (addr_en.get("county") if addr_en.get("county") != pref_en_excel else "")
            or ""
        )
        muni_ja = (
            addr_ja.get("city")
            or addr_ja.get("town")
            or (addr_ja.get("county") if addr_ja.get("county") != pref_ja_full else "")
            or muni_en
        )

        detail_en = (
            addr_en.get("village")
            or addr_en.get("suburb")
            or addr_en.get("hamlet")
            or addr_en.get("neighbourhood")
            or nom_en.get("name")
            or ""
        )
        detail_ja = (
            addr_ja.get("village")
            or addr_ja.get("suburb")
            or addr_ja.get("hamlet")
            or addr_ja.get("neighbourhood")
            or nom_ja.get("name")
            or detail_en
        )
        ja_oneline = "".join(p for p in [country_ja, pref_ja_full, muni_ja, detail_ja] if p)

    return {
        "lat": lat,
        "lon": lon,
        "is_japan": is_japan,
        "country_code": cc,
        "country_en": country_en,
        "country_ja": country_ja,
        "country_label": country_label,
        "pref_ja_full": pref_ja_full,
        "pref_ja_short": pref_ja_short,
        "pref_en_excel": pref_en_excel,
        "pref_en_label": pref_en_label,
        "muni_ja": muni_ja,
        "muni_en": muni_en,
        "detail_ja": detail_ja,
        "detail_en": detail_en,
        "ja_oneline": ja_oneline,
        "elevation": elevation,
        "elevation_source": elev_source,
        "gsi_lv01": gsi_lv01,
        "display_name_ja": nom_ja.get("display_name") or "",
        "display_name_en": nom_en.get("display_name") or "",
        "warnings": warnings,
        "uncertain_readings": uncertain_readings,
        "auto_memo_parts": auto_memo_parts,
    }
