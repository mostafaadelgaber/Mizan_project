# -*- coding: utf-8 -*-
"""EN -> AR translation of party names with three fallback tiers and a persistent cache.

Tier 1: deep-translator (GoogleTranslator), auto-installed in the background if missing.
Tier 2: direct call to the free Google endpoint through urllib (no extra packages).
Tier 3: built-in commercial dictionary + phonetic transliteration (works offline).

Only online results (tiers 1-2) are written to the JSON cache; offline results are kept in
memory for the session so a later online run can replace them with a better translation.
"""

from __future__ import annotations

import importlib
import json
import os
import re
import subprocess
import sys
import threading
import time
import urllib.error
import urllib.parse
import urllib.request
from typing import Callable, Optional

from core.log import get_logger
from core.paths import app_data_dir

log = get_logger("translation")

_RE_LATIN = re.compile(r"[A-Za-z]")
_RE_ARABIC = re.compile(r"[\u0600-\u06FF]")
_RE_WORD = re.compile(r"[A-Za-z]+|[^A-Za-z]+")
OFFLINE_COOLDOWN_SEC = 45
HTTP_TIMEOUT_SEC = 5

# ----------------------------------------------------------------------------- local dictionary
PHRASES = {
    "import & export": "للاستيراد والتصدير", "import and export": "للاستيراد والتصدير",
    "import/export": "للاستيراد والتصدير", "export & import": "للتصدير والاستيراد",
    "oil & gas": "للبترول والغاز", "oil and gas": "للبترول والغاز",
    "s.a.e": "ش.م.م", "l.l.c": "ذ.م.م",
}
WORDS = {
    "company": "شركة", "co": "شركة", "corp": "كورب", "corporation": "كوربوريشن", "inc": "إنك",
    "ltd": "المحدودة", "limited": "المحدودة", "llc": "ذ.م.م", "sae": "ش.م.م", "plc": "بي ال سي",
    "group": "جروب", "holding": "القابضة", "holdings": "القابضة", "international": "الدولية",
    "intl": "الدولية", "global": "العالمية", "trading": "للتجارة", "trade": "للتجارة",
    "import": "للاستيراد", "export": "للتصدير", "engineering": "الهندسية", "industries": "للصناعات",
    "industry": "للصناعة", "industrial": "الصناعية", "chemicals": "للكيماويات", "chemical": "للكيماويات",
    "chem": "كيم", "pharma": "فارما", "pharmaceuticals": "للأدوية", "pharmaceutical": "للأدوية",
    "services": "للخدمات", "service": "للخدمات", "egypt": "مصر", "egyptian": "المصرية", "cairo": "القاهرة",
    "alexandria": "الإسكندرية", "food": "للأغذية", "foods": "للأغذية", "construction": "للإنشاءات",
    "constructions": "للإنشاءات", "contracting": "للمقاولات", "contractors": "للمقاولات",
    "technology": "للتكنولوجيا", "technologies": "للتكنولوجيا", "tech": "تك", "electric": "للكهرباء",
    "electrical": "الكهربائية", "electronics": "للإلكترونيات", "logistics": "للخدمات اللوجستية",
    "steel": "للصلب", "plastic": "للبلاستيك", "plastics": "للبلاستيك", "paper": "للورق",
    "medical": "الطبية", "supplies": "للمستلزمات", "distribution": "للتوزيع", "marketing": "للتسويق",
    "solutions": "للحلول", "systems": "للنظم", "oil": "للبترول", "petroleum": "للبترول", "gas": "للغاز",
    "energy": "للطاقة", "textile": "للنسيج", "textiles": "للنسيج", "travel": "للسياحة", "tourism": "للسياحة",
    "hotel": "فندق", "hotels": "فنادق", "bank": "بنك", "transport": "للنقل", "shipping": "للشحن",
    "agriculture": "للزراعة", "agricultural": "الزراعية", "development": "للتنمية", "investment": "للاستثمار",
    "investments": "للاستثمار", "real": "العقارية", "estate": "للتطوير", "building": "للمباني",
    "materials": "للمواد", "equipment": "للمعدات", "machinery": "للماكينات", "packaging": "للتعبئة والتغليف",
    "printing": "للطباعة", "trading&": "للتجارة", "and": "و", "the": "", "of": "", "for": "",
    "new": "نيو", "modern": "الحديثة", "united": "المتحدة", "national": "الوطنية", "arab": "العربية",
    "middle": "الشرق", "east": "الأوسط", "nile": "النيل", "delta": "الدلتا", "star": "ستار",
}
LETTER_NAMES = {
    "a": "ايه", "b": "بي", "c": "سي", "d": "دي", "e": "اي", "f": "اف", "g": "جي", "h": "اتش", "i": "اي",
    "j": "جيه", "k": "كيه", "l": "ال", "m": "ام", "n": "ان", "o": "او", "p": "بي", "q": "كيو", "r": "ار",
    "s": "اس", "t": "تي", "u": "يو", "v": "في", "w": "دبليو", "x": "اكس", "y": "واي", "z": "زد",
}
DIGRAPHS = [
    ("tch", "تش"), ("sch", "سك"), ("sh", "ش"), ("ch", "تش"), ("kh", "خ"), ("th", "ث"), ("ph", "ف"),
    ("gh", "غ"), ("ck", "ك"), ("qu", "كو"), ("oo", "و"), ("ee", "ي"), ("ou", "و"), ("ai", "اي"),
    ("ay", "اي"), ("ea", "ي"), ("oa", "و"), ("dg", "ج"), ("ts", "تس"),
]
CONSONANTS = {
    "b": "ب", "c": "ك", "d": "د", "f": "ف", "g": "ج", "h": "ه", "j": "ج", "k": "ك", "l": "ل", "m": "م",
    "n": "ن", "p": "ب", "q": "ق", "r": "ر", "s": "س", "t": "ت", "v": "ف", "w": "و", "x": "كس", "y": "ي", "z": "ز",
}
VOWELS = {"a": "ا", "e": "", "i": "ي", "o": "و", "u": "و"}


def _transliterate_word(word: str) -> str:
    w = word.lower()
    # acronyms such as TBM / ABC: spell the letters
    if word.isupper() and 2 <= len(word) <= 4:
        return " ".join(LETTER_NAMES.get(ch.lower(), ch) for ch in word)
    out, i = [], 0
    while i < len(w):
        for dg, ar in DIGRAPHS:
            if w.startswith(dg, i):
                out.append(ar)
                i += len(dg)
                break
        else:
            ch = w[i]
            if ch in VOWELS:
                if i == 0:
                    out.append("ا" if ch in "ae" else VOWELS[ch] or "ا")
                    if ch in "iou":
                        out[-1] = {"i": "اي", "o": "او", "u": "او"}[ch]
                elif i == len(w) - 1 and ch == "e":
                    pass  # silent final e
                else:
                    out.append(VOWELS[ch])
            elif ch == "c" and i + 1 < len(w) and w[i + 1] in "eiy":
                out.append("س")
            elif ch == "g" and i + 1 < len(w) and w[i + 1] in "ei" and i > 0:
                out.append("ج")
            else:
                out.append(CONSONANTS.get(ch, ""))
            i += 1
    text = "".join(out)
    return re.sub(r"(.)\1{2,}", r"\1\1", text)


def local_translate(text: str) -> str:
    """Offline translation: phrases, then dictionary words, then phonetic transliteration."""
    work = text
    for phrase, ar in PHRASES.items():
        work = re.sub(re.escape(phrase), "\x00" + ar + "\x00", work, flags=re.IGNORECASE)
    words: list[str] = []
    for part in re.split(r"(\x00[^\x00]*\x00)", work):
        if part.startswith("\x00") and part.endswith("\x00") and len(part) > 1:
            words.append(part.strip("\x00"))
            continue
        for token in _RE_WORD.findall(part):
            if _RE_LATIN.match(token):
                key = token.lower()
                if key in WORDS:
                    if WORDS[key]:
                        words.append(WORDS[key])
                else:
                    words.append(_transliterate_word(token))
            else:
                cleaned = token.replace(".", "").replace(",", " ").strip()
                if cleaned and cleaned not in "&-/":
                    words.append(cleaned)
    # "TBM Trading Co" -> "شركة تي بي ام للتجارة" (company word moves to the front)
    if len(words) > 1 and words[-1] == "شركة":
        words = ["شركة"] + words[:-1]
    return re.sub(r"\s+", " ", " ".join(words)).strip()


# ----------------------------------------------------------------------------- translator
class Translator:
    CACHE_FILE = "translation_cache.json"

    def __init__(self) -> None:
        self._lock = threading.Lock()
        self._cache: dict[str, str] = {}
        self._session: dict[str, str] = {}  # offline results, never persisted
        self._dirty = False
        self._engine = None
        self._lib_missing = False
        self._offline_until = 0.0
        self._install_started = False
        self.last_error = ""
        self.last_tier = ""
        try:
            path = app_data_dir() / self.CACHE_FILE
            if path.exists():
                data = json.loads(path.read_text(encoding="utf-8"))
                if isinstance(data, dict):
                    self._cache = {str(k): str(v) for k, v in data.items()}
        except (OSError, ValueError) as exc:
            log.warning("Translation cache unreadable: %s", exc)

    @staticmethod
    def needs_translation(text: str) -> bool:
        return bool(_RE_LATIN.search(text)) and not _RE_ARABIC.search(text)

    def cached(self, text: str) -> Optional[str]:
        key = text.strip().lower()
        with self._lock:
            return self._cache.get(key) or self._session.get(key)

    # ---- tier 1 library, installed on demand
    def ensure_library_async(self, on_ready: Optional[Callable[[], None]] = None) -> None:
        """Install deep-translator in the background when it is missing (once per run)."""
        if self._install_started:
            return
        self._install_started = True

        def work() -> None:
            if self._import_engine():
                return
            if getattr(sys, "frozen", False):
                log.warning("deep-translator is missing and cannot be installed from a frozen build")
                return
            log.info("deep-translator is not installed; installing it in the background")
            try:
                flags = getattr(subprocess, "CREATE_NO_WINDOW", 0)
                result = subprocess.run(
                    [sys.executable, "-m", "pip", "install", "--quiet", "--disable-pip-version-check", "deep-translator"],
                    capture_output=True, text=True, timeout=240, creationflags=flags)
                if result.returncode != 0:
                    log.warning("deep-translator installation failed: %s", (result.stderr or "").strip()[-200:])
                    return
                importlib.invalidate_caches()
                if self._import_engine():
                    log.info("deep-translator installed and ready")
                    if on_ready:
                        on_ready()
            except (OSError, subprocess.SubprocessError) as exc:
                log.warning("deep-translator installation could not run: %s", exc)

        threading.Thread(target=work, daemon=True, name="deep-translator-setup").start()

    def _import_engine(self) -> bool:
        try:
            from deep_translator import GoogleTranslator
            self._engine = GoogleTranslator(source="en", target="ar")
            self._lib_missing = False
            return True
        except Exception:
            self._lib_missing = True
            return False

    def _tier1(self, text: str) -> str:
        if self._engine is None and not self._import_engine():
            raise ImportError("deep-translator unavailable")
        return (self._engine.translate(text) or "").strip()

    # ---- tier 2 direct web call
    @staticmethod
    def _tier2(text: str) -> str:
        url = ("https://translate.googleapis.com/translate_a/single?client=gtx&sl=en&tl=ar&dt=t&q="
               + urllib.parse.quote(text))
        request = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0"})
        with urllib.request.urlopen(request, timeout=HTTP_TIMEOUT_SEC) as response:
            data = json.loads(response.read().decode("utf-8"))
        return "".join(chunk[0] for chunk in data[0] if chunk and chunk[0]).strip()

    def translate(self, text: str) -> str:
        if not self.needs_translation(text):
            return text
        hit = self.cached(text)
        if hit:
            return hit
        key = text.strip().lower()
        result, online = "", False
        if time.time() >= self._offline_until:
            for tier, fn in (("library", self._tier1), ("web", self._tier2)):
                try:
                    result = fn(text)
                    if result:
                        online, self.last_tier = True, tier
                        break
                except ImportError:
                    continue
                except (urllib.error.URLError, OSError, ValueError, TimeoutError) as exc:
                    log.warning("Online translation (%s) failed: %s", tier, type(exc).__name__)
                    self._offline_until = time.time() + OFFLINE_COOLDOWN_SEC
                    break
                except Exception as exc:
                    log.warning("Online translation (%s) failed: %s", tier, type(exc).__name__)
        if online and result:
            with self._lock:
                self._cache[key] = result
                self._dirty = True
            self.last_error = ""
            return result
        result = local_translate(text)
        self.last_tier = "local"
        self.last_error = "تمت الترجمة محلياً بالقاموس المدمج (لا يوجد اتصال بالإنترنت)"
        if result:
            with self._lock:
                self._session[key] = result
            return result
        return text

    def save(self) -> None:
        with self._lock:
            if not self._dirty:
                return
            payload = json.dumps(self._cache, ensure_ascii=False, indent=1)
            self._dirty = False
        try:
            path = app_data_dir() / self.CACHE_FILE
            tmp = path.with_suffix(".tmp")
            tmp.write_text(payload, encoding="utf-8")
            os.replace(tmp, path)
        except OSError as exc:
            log.warning("Could not save translation cache: %s", exc)
