#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
extracteur_produits.py — Finds product information and images from a catalog.

Each row can contain:
    Reference · Designation · Brand · Product URL
Any column may be missing. The tool handles:
    • Provided URL       → open the product page directly
    • Designation + brand → search the official or retailer page
    • Designation + ref.  → search by product code
    • Designation only    → broad search then a generic image of the same type

Output (columns added to Excel):
    Title · Found brand · Final URL · Main image · All images
    · Image count · Price · Currency · Availability · Found reference · EAN/GTIN
    · Description · Characteristics · Brand website · Image type
    · Image query · Origin · Status

No API key is required (DuckDuckGo + Bing).
Runs locally and on Google Colab.

Examples:
    python extracteur_produits.py --excel catalogue.xlsx
    python extracteur_produits.py --excel catalogue.xlsx --sortie resultats.xlsx \
        --threads 6 --verif-images 3 --limite 20 --rapport
    python extracteur_produits.py --designation "Hochet musical castagnettes" \
        --reference 1003 --marque ""
"""
from __future__ import annotations

import argparse
import difflib
import html as html_lib
import io
import json
import pathlib
import re
import shutil
import statistics
import sys
import threading
import time
import unicodedata
import zipfile
from concurrent.futures import (ThreadPoolExecutor, as_completed,
                                TimeoutError as FuturesTimeout)
from dataclasses import dataclass
from datetime import datetime
from typing import Callable
from urllib.parse import urljoin, urlparse, unquote, quote_plus, parse_qsl

import requests
from requests.packages.urllib3 import disable_warnings
from requests.packages.urllib3.exceptions import InsecureRequestWarning
from bs4 import BeautifulSoup

try:                                  # bien plus fiable contre les 403 (Colab)
    from curl_cffi import requests as curl_requests
    _HAS_CURL = True
except Exception:
    curl_requests = None
    _HAS_CURL = False

try:
    from PIL import Image
    _HAS_PIL = True
except Exception:
    Image = None
    _HAS_PIL = False

try:
    from ddgs import DDGS
    _HAS_DDG = True
except Exception:
    DDGS = None
    _HAS_DDG = False


# ======================================================================
#  Configuration
# ======================================================================
@dataclass
class Config:
    threads: int = 6               # lignes traitées en parallèle (Colab : 8-12)
    verif_images: int = 3          # 0 = aucune vérification (le plus rapide)
    max_images: int = 15           # images conservées par produit
    max_pages: int = 3             # pages ouvertes quand l'URL manque
    telecharger: bool = False      # télécharger l'image principale (nom = référence)
    toutes_images: bool = False    # télécharger toutes les images
    dossier_images: pathlib.Path = pathlib.Path("images")
    dossier_travail: pathlib.Path = pathlib.Path(".")
    force: bool = False
    limite: int = 0
    timeout: int = 12
    pause: float = 0.0
    verbose: bool = True
    use_cache: bool = True
    rapide: bool = False           # images d'abord, on saute la recherche texte
    sauvegarde_secondes: float = 20.0   # sauvegarde intermédiaire (0 = jamais)
    search_characteristics: bool = True
    search_images: bool = True
    progress_callback: Callable[[dict], None] | None = None
    stop_requested: bool = False


CONFIG = Config()
MAX_CONFIDENCE_RETRIES = 3


def _progress(event: str, **values):
    callback = CONFIG.progress_callback
    if callback is None:
        return
    payload = {"event": event, **values}
    try:
        callback(payload)
    except Exception as exc:
        _log(f"⚠️ rappel de progression ignoré : {type(exc).__name__}: {exc}")


def demander_arret():
    """Demande l'arrêt après les tâches réseau déjà lancées."""
    CONFIG.stop_requested = True

UA = {
    "User-Agent": ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                   "AppleWebKit/537.36 (KHTML, like Gecko) "
                   "Chrome/131.0.0.0 Safari/537.36"),
    "Accept": ("text/html,application/xhtml+xml,application/xml;q=0.9,"
               "image/avif,image/webp,image/apng,*/*;q=0.8"),
    "Accept-Language": "fr-FR,fr;q=0.9,en;q=0.7",
    "Sec-Fetch-Dest": "document",
    "Sec-Fetch-Mode": "navigate",
    "Sec-Fetch-Site": "none",
    "Sec-Fetch-User": "?1",
    "Upgrade-Insecure-Requests": "1",
}

BAD_DOMAINS = (
    "youtube.", "youtu.be", "facebook.", "instagram.", "tiktok.", "pinterest.",
    "twitter.", "x.com", "reddit.", "wikipedia.", "wikimedia.", "leboncoin",
    "ebay.", "aliexpress.", "temu.", "shein.", "wish.com", "forum", "blogspot",
    "wordpress.com", "over-blog", "skyrock", "linkedin.", "amazon-adsystem",
    "freepik.", "shutterstock.", "istockphoto.", "dreamstime.", "alamy.",
    "magnific.com", "vecteezy.", "123rf.", "republicain-lorrain.",
    # Catalogues / flipbooks : documents, pas des fiches produit.
    "fliphtml5.", "issuu.", "calameo.", "yumpu.", "scribd.", "anyflip.",
    # Sites d'actualité / tests : rarement des fiches produit vendables.
    "numerama.", "frandroid.", "clubic.", "01net.", "journaldugeek.",
    "lesnumeriques.", "presse-citron.", "korben.", "tomshardware.",
    "techradar.", "theverge.", "cnet.", "engadget.", "zdnet.", "macrumors.",
    "9to5mac.", "androidpolice.", "gsmarena.", "lemonde.fr", "lefigaro.fr",
    "lesechos.fr", "ouest-france.fr", "20minutes.fr", "bfmtv.",
    "francetvinfo.", "rtl.fr", "msn.com", "news.google.",
    # Encyclopédies / wikis grand public.
    "grokipedia.", "fandom.", "wikiwand.",
)

GOOD_DOMAINS = (
    "fnac.com", "darty.com", "boulanger.com", "cdiscount.com", "amazon.fr",
    "carrefour.fr", "auchan.fr", "leroymerlin.fr", "castorama.fr",
    "materiel.net", "topachat.com", "ldlc.com", "rueducommerce.fr",
    "cultura.com", "bricodepot.fr", "manutan.fr", "conforama.fr",
    "but.fr", "decathlon.fr", "ikea.com", "maisonsdumonde.com",
    "galerieslafayette.com", "printemps.com", "vertbaudet.fr", "oxybul.com",
    "king-jouet.com", "la-grande-recre.fr", "eveiletjeux.com", "berceau.com",
    "sony.fr", "samsung.com", "apple.com", "jbl.com", "bose.fr", "dyson.fr",
    "philips.fr", "lg.com", "gopro.com", "braun.fr", "anker.com",
    "logitech.com", "xiaomi.com", "bosch-home.fr", "rowenta.fr",
    "moulinex.fr", "seb.fr", "tefal.fr", "delonghi.com", "krups.fr",
    "playmobil.fr", "lego.com", "chicco.fr", "vtech-jouets.com", "smoby.com",
    "djeco.com", "janod.fr", "haba.fr", "moulinroty.com", "lilliputiens.com",
)

BRAND_SITES = {
    "apple": "apple.com", "samsung": "samsung.com", "sony": "sony.fr",
    "philips": "philips.fr", "amazon": "amazon.fr", "gopro": "gopro.com",
    "braun": "braun.fr", "dyson": "dyson.fr", "jbl": "jbl.com",
    "krups": "krups.fr", "instant pot": "instantpot.com", "hp": "hp.com",
    "karcher": "karcher.fr", "lg": "lg.com", "bose": "bose.fr",
    "nutribullet": "nutribullet.fr", "logitech": "logitech.com",
    "anker": "anker.com", "xiaomi": "xiaomi.com", "bosch": "bosch-home.fr",
    "rowenta": "rowenta.fr", "moulinex": "moulinex.fr", "seb": "seb.fr",
    "tefal": "tefal.fr", "delonghi": "delonghi.com", "nintendo": "nintendo.fr",
    "canon": "canon.fr", "lenovo": "lenovo.com", "asus": "asus.com",
    "acer": "acer.com", "msi": "msi.com", "sennheiser": "sennheiser.com",
    "beats": "beatsbydre.com", "garmin": "garmin.com", "fitbit": "fitbit.com",
    "netatmo": "netatmo.com", "withings": "withings.com",
    "siemens": "siemens-home.bsh-group.com", "liebherr": "liebherr.com",
    "playmobil": "playmobil.fr", "lego": "lego.com", "chicco": "chicco.fr",
    "vtech": "vtech-jouets.com", "smoby": "smoby.com", "djeco": "djeco.com",
    "janod": "janod.fr", "haba": "haba.fr", "moulin roty": "moulinroty.com",
    "lilliputiens": "lilliputiens.com", "dell": "dell.fr",
    "huawei": "huawei.com", "oppo": "oppo.com", "oneplus": "oneplus.com",
    "gigabyte": "gigabyte.com", "corsair": "corsair.com", "razer": "razer.com",
    "sonos": "sonos.com", "miele": "miele.fr", "haier": "haier.com",
    "electrolux": "electrolux.fr", "whirlpool": "whirlpool.fr",
    "indesit": "indesit.fr", "candy": "candy.fr", "microsoft": "microsoft.com",
    "google": "store.google.com", "toshiba": "toshiba.fr",
}

MARQUES_CONNUES = list(BRAND_SITES.keys())

URL_RECHERCHE = re.compile(
    r"/s\?|[?&](?:k|q|w|query|search|text)=|/r-|/recherche|/search|/b\?|node=\d+"
    r"|/c/|/gamme|/collection|/categorie|/category|/boutique|/tous-les|/f-\d+"
    r"|/listes?/|/rayon|/univers|/marques?/|login|connexion|signin|/panier"
    r"|/cart|/compte|/account|/insolite/|/actualite|/news/|/article/", re.I)

EXT_IMAGE = (".jpg", ".jpeg", ".png", ".webp", ".avif")

MOTIFS_IMAGE_INTERDITE = re.compile(
    r"logo|logotype|icon|icone|sprite|favicon|placeholder|no[-_]?image|"
    r"no[-_]?picture|fr-default|-default\.|default-|"
    r"/img/l/|/img/c/|/img/admin/|"
    r"banner|pub[li]?[_-]|background|gravatar|avatar|widget|encart|"
    r"pixel|spacer|transparent|blank\.|loader|spinner|emoji|drapeau|flag|"
    r"payment|paiement|visa|mastercard|paypal|rating|etoile|badge|"
    r"stars?[-_](?:rating|full|empty|half|on|off)|"
    r"header|footer|menu|nav[-_]|gnb|megamenu|mega-menu|mainmenu|"
    r"main-menu|breadcrumb|home-appliances|/home/|charger_info|"
    r"info-missing|info_missing|social|share|partage|trustpilot|"
    r"facebook|instagram|youtube|twitter|linkedin|pinterest|tiktok|"
    r"whatsapp|snapchat|telegram|_next/static/|"
    r"aplus[-_]media|digital/video|gateway/placement|/images/G/|"
    r"/images/S/sash/|/images/s/sash/|"
    r"_US40_|_SS40_|_SX40_|_SY40_|_SX38_|_SS38_|"
    r"\.svg|\.gif", re.I)

ATTRS_IMAGE = (
    "src", "data-src", "data-original", "data-lazy-src", "data-lazy",
    "data-zoom-image", "data-large", "data-large-image", "data-large_image",
    "data-image", "data-img", "data-zoom", "data-old-hires", "data-hires",
    "data-full", "data-catalog", "data-thumb", "data-image-large",
    "data-src-large", "data-original-src", "data-highres", "data-zoom-src",
    "data-a-dynamic-image",
)

# ======================================================================
#  Cache
# ======================================================================
_CACHE: dict = {}
_CACHE_OK = False
_CACHE_LOCK = threading.Lock()
_CACHE_WRITES = 0
DDG_LOCK = threading.Lock()
_LOCAL = threading.local()

# Deux pools séparés pour ne jamais bloquer le pool des lignes :
#   _SEARCH_POOL : requêtes Bing / DDG / ddgs (I/O réseau)
#   _FETCH_POOL  : ouverture des fiches produit en parallèle
_SEARCH_POOL = ThreadPoolExecutor(max_workers=32,
                                  thread_name_prefix="search")
_FETCH_POOL = ThreadPoolExecutor(max_workers=24,
                                 thread_name_prefix="fetch")
_IMG_POOL = ThreadPoolExecutor(max_workers=24,
                                thread_name_prefix="image")
_TEXT_POOL = ThreadPoolExecutor(max_workers=12,
                                 thread_name_prefix="text")
# ddgs est lent (3-7 s) : pool dédié pour ne jamais bloquer Bing / DDG HTML.
_DDGS_POOL = ThreadPoolExecutor(max_workers=8,
                                thread_name_prefix="ddgs")
_HTML_CACHE: dict[str, tuple[str, str, str]] = {}
_HTML_LOCK = threading.Lock()
_HTML_MAX = 400
# Limite la pression sur chaque moteur (évite les « connection reset »).
_SEM_BING = threading.Semaphore(4)
_SEM_DDG = threading.Semaphore(6)
_SEM_DDGS = threading.Semaphore(10)

# Santé des moteurs : après 2 échecs consécutifs (0 résultat, 429, 503…),
# on met le moteur en pause (45 s, puis 90 s, 180 s…) au lieu de le marteler.
_SANTE: dict[str, dict] = {}
_SANTE_LOCK = threading.Lock()
_COOLDOWN_MIN = 45.0
_COOLDOWN_MAX = 300.0


def _sante_etat(nom: str) -> dict:
    with _SANTE_LOCK:
        e = _SANTE.setdefault(nom, {"ok": 0, "ko": 0, "echecs": 0,
                                    "blocage": 0.0})
        if e["blocage"] and time.time() >= e["blocage"]:
            e["blocage"] = 0.0
            e["echecs"] = 0
        return e


def _moteur_dispo(nom: str) -> bool:
    return time.time() >= _sante_etat(nom)["blocage"]


def _moteur_ok(nom: str):
    with _SANTE_LOCK:
        e = _SANTE.setdefault(nom, {"ok": 0, "ko": 0, "echecs": 0,
                                    "blocage": 0.0})
        e["ok"] += 1
        e["echecs"] = 0
        e["blocage"] = 0.0


def _moteur_ko(nom: str, bloquant: bool = False):
    """bloquant=True (429/503/403) → pause immédiate."""
    with _SANTE_LOCK:
        e = _SANTE.setdefault(nom, {"ok": 0, "ko": 0, "echecs": 0,
                                    "blocage": 0.0})
        e["ko"] += 1
        e["echecs"] += 2 if bloquant else 1
        if e["echecs"] >= 2:
            pause = min(_COOLDOWN_MAX,
                        _COOLDOWN_MIN * (2 ** (e["echecs"] - 2)))
            e["blocage"] = time.time() + pause


def _http_bloquant(erreur: str) -> bool:
    return bool(re.search(r"HTTP (?:403|429|503)", erreur or ""))


_VERROUS: dict[str, threading.RLock] = {}
_VERROUS_LOCK = threading.Lock()


def _verrou_cle(cle: str) -> threading.RLock:
    """Un seul appel réseau à la fois pour une même requête (anti-doublon).
    Verrou réentrant : recherche_images() appelle _bing_images_cache()."""
    with _VERROUS_LOCK:
        return _VERROUS.setdefault(cle, threading.RLock())


def _resume_sante() -> str:
    with _SANTE_LOCK:
        morceaux = []
        for nom, e in _SANTE.items():
            reste = max(0.0, e.get("blocage", 0.0) - time.time())
            etat = f"pause {reste:.0f}s" if reste else "ok"
            morceaux.append(f"{nom} {e.get('ok', 0)}/{e.get('ko', 0)} {etat}")
        return " · ".join(morceaux)


def _cache_path() -> pathlib.Path:
    return CONFIG.dossier_travail / "cache" / "cache.json"


def _cache_load() -> dict:
    global _CACHE, _CACHE_OK
    if not _CACHE_OK:
        _CACHE_OK = True
        p = _cache_path()
        if CONFIG.use_cache and p.exists():
            try:
                _CACHE = json.loads(p.read_text("utf-8"))
            except Exception:
                _CACHE = {}
    return _CACHE


def cache_get(key):
    return _cache_load().get(key) if CONFIG.use_cache else None


def cache_put(key, value):
    global _CACHE_WRITES
    if not CONFIG.use_cache or value is None:
        return
    with _CACHE_LOCK:
        _cache_load()[key] = value
        _CACHE_WRITES += 1
        if _CACHE_WRITES % 30:
            return
    _cache_save()


def _cache_save():
    p = _cache_path()
    try:
        p.parent.mkdir(parents=True, exist_ok=True)
        with _CACHE_LOCK:
            p.write_text(json.dumps(_CACHE, ensure_ascii=False), "utf-8")
    except Exception:
        pass


def _session() -> requests.Session:
    s = getattr(_LOCAL, "session", None)
    if s is None:
        from requests.adapters import HTTPAdapter
        s = requests.Session()
        s.headers.update(UA)
        adaptateur = HTTPAdapter(pool_connections=32, pool_maxsize=32,
                                 max_retries=0)
        s.mount("https://", adaptateur)
        s.mount("http://", adaptateur)
        _LOCAL.session = s
    return s


# Profils TLS/navigateur essayés dans l'ordre contre les blocages anti-bot.
# Fnac refuse « chrome » mais accepte Safari/Firefox ; Darty refuse Safari 17
# mais accepte Safari 15 / Firefox. On cumule donc les profils.
_CURL_PROFILS = ("chrome", "firefox135", "safari15_5", "safari17_2_ios")


def _curl_session(profil: str = "chrome"):
    """Session curl_cffi par profil d'empreinte TLS (cache par profil)."""
    sessions = getattr(_LOCAL, "curl", None)
    if sessions is None:
        sessions = {}
        _LOCAL.curl = sessions
    s = sessions.get(profil)
    if s is None:
        try:
            s = curl_requests.Session(impersonate=profil)  # type: ignore[union-attr]
        except Exception:
            s = curl_requests.Session()  # type: ignore[union-attr]
        # On ne remplace PAS le User-Agent : il doit rester cohérent avec
        # l'empreinte TLS, sinon les anti-bots (DataDome) bloquent.
        s.headers.update({"Accept-Language": UA["Accept-Language"]})
        sessions[profil] = s
    return s


def _log(msg: str):
    if CONFIG.verbose:
        print(msg, flush=True)


# ======================================================================
#  Texte
# ======================================================================
def sans_accents(t: str) -> str:
    t = unicodedata.normalize("NFKD", t or "")
    return "".join(c for c in t if not unicodedata.combining(c))


def norm_entete(t: str) -> str:
    t = sans_accents(str(t or "")).lower().strip()
    return re.sub(r"[^a-z0-9]+", " ", t).strip()


def nettoie_texte(t, maxi: int | None = None) -> str:
    t = html_lib.unescape(str(t or ""))
    t = re.sub(r"<[^>]+>", " ", t)
    t = re.sub(r"\s+", " ", t).strip()
    if maxi and len(t) > maxi:
        t = t[: maxi - 1].rstrip() + "…"
    return t


def mots_cles(*valeurs, mini: int = 3) -> list[str]:
    vus, out = set(), []
    for v in valeurs:
        for m in re.findall(r"[a-z0-9àâäéèêëîïôöùûüç]+",
                            sans_accents(str(v or "")).lower()):
            if len(m) >= mini and m not in vus:
                vus.add(m)
                out.append(m)
    return out


STOPWORDS = {
    "avec", "pour", "sans", "dans", "chez", "tout", "tous", "toute", "toutes",
    "les", "des", "une", "aux", "sur", "par", "est", "sont", "this", "that",
    "the", "and", "for", "with", "from", "vos", "votre", "notre", "nos",
    "lot", "set", "pack", "piece", "pieces", "pièces", "cm", "mm", "kg", "gr",
    "grs", "ht", "ttc", "eur", "euro", "euros", "prix", "unitaire", "environ",
    "coloris", "couleur", "taille", "dimension", "dimensions", "ref", "reference",
}


def simplifier(designation: str, maxi_mots: int = 4) -> str:
    """« LOT DE 4 HOCHETS CARRÉS 5 x 4 x 4 cm » → « hochets carres »."""
    mots = []
    for m in re.findall(r"[a-zA-ZÀ-ÿ]{3,}", sans_accents(designation or "")):
        ml = m.lower()
        if ml in STOPWORDS or ml.isdigit():
            continue
        if ml not in mots:
            mots.append(ml)
    return " ".join(mots[:maxi_mots])


# Taxonomie produit : un vrai « type de produit » en français ET en anglais.
# Elle sert aux requêtes d'image génériques (« hochet d'éveil » / « baby rattle
# toy ») bien plus efficaces que les deux premiers mots de la désignation.
TAXONOMIE = (
    ("hochet d'éveil", "baby rattle toy",
     ("hochet", "castagnette", "anneau de dentition", "tapis d eveil",
      "arche d eveil", "mobile bebe", "doudou", "veilleuse bebe")),
    ("puériculture", "baby gear",
     ("poussette", "chaise haute", "lit bebe", "baignoire bebe", "transat",
      "porte bebe", "parc bebe", "table a langer", "tapis de jeu")),
    ("peluche", "plush toy",
     ("peluche", "peluches", "nounours", "doudou", "poupee de chiffon")),
    ("poupée", "doll",
     ("poupee", "poupon", "barbie", "mannequin enfant", "maison de poupee")),
    ("figurine", "figurine toy",
     ("figurine", "figurines", "personnage", "playmobil", "sylvanian",
      "schleich", "super heros")),
    ("jeu de construction", "building blocks",
     ("lego", "lego city", "lego technic", "lego friends", "duplo", "brique",
      "briques", "construction", "kapla", "clipo", "megablok", "blocs")),
    ("voiture miniature", "toy car",
     ("voiture", "camion", "tracteur", "vehicule", "circuit", "train",
      "garage", "petite voiture", "miniature")),
    ("jeu de société", "board game",
     ("jeu de societe", "societe", "puzzle", "domino", "loto", "memory",
      "cartes", "jeu de cartes", "plateau")),
    ("jeu éducatif", "educational toy",
     ("educatif", "montessori", "alphabet", "chiffre", "calcul",
      "encastrement", "abaque", "apprendre", "eveil")),
    ("jeu d'extérieur", "outdoor toy",
     ("trottinette", "draisienne", "velo", "ballon", "cerf volant",
      "trampoline", "bac a sable", "piscine", "bouee", "jeu exterieur")),
    ("instrument de musique", "musical toy",
     ("musical", "musique", "xylophone", "tambour", "batterie", "piano",
      "guitare", "maracas", "castagnettes", "flute")),
    ("cuisine enfant", "toy kitchen",
     ("dinette", "cuisine enfant", "vaisselle enfant", "marchande",
      "caisse enregistreuse", "aliments")),
    ("casque audio", "headphones",
     ("casque", "ecouteurs", "audio", "bluetooth", "intra auriculaire")),
    ("enceinte", "speaker",
     ("enceinte", "haut parleur", "barre de son", "soundbar", "diffuseur")),
    ("smartphone", "smartphone",
     ("smartphone", "telephone", "telephone mobile", "iphone", "galaxy")),
    ("informatique", "computer",
     ("ordinateur", "pc", "laptop", "portable", "tablette", "ecran",
      "moniteur", "clavier", "souris", "imprimante", "disque dur")),
    ("télévision", "television", ("television", "televiseur", "ecran tv", "tv")),
    ("jeu vidéo", "video game",
     ("console", "jeu video", "manette", "playstation", "nintendo", "xbox")),
    ("électroménager", "home appliance",
     ("aspirateur", "cafetiere", "machine a laver", "lave linge", "four",
      "micro ondes", "refrigerateur", "mixeur", "blender", "bouilloire",
      "friteuse", "grille pain", "robot cuiseur", "lave vaisselle")),
    ("ustensiles de cuisine", "cookware",
     ("casserole", "poele", "couteau", "planche", "ustensile", "vaisselle",
      "assiette", "verre", "marmite", "plat")),
    ("mobilier", "furniture",
     ("chaise", "table", "bureau", "etagere", "lit", "canape", "armoire",
      "meuble", "buffet", "commode", "tabouret")),
    ("literie", "bedding",
     ("matelas", "oreiller", "couette", "drap", "linge de lit", "sommier")),
    ("décoration", "home decor",
     ("lampe", "miroir", "cadre", "coussin", "tapis", "rideau", "vase",
      "bougie", "horloge", "deco")),
    ("jardin", "garden",
     ("jardin", "pelouse", "tondeuse", "arrosoir", "plante", "pot de fleur",
      "barbecue", "salon de jardin", "serre")),
    ("bricolage", "diy tools",
     ("perceuse", "visseuse", "marteau", "tournevis", "scie", "outillage",
      "bricolage", "peinture", "echelle", "ponceuse")),
    ("beauté", "beauty",
     ("sechoir", "lisseur", "rasoir", "brosse", "soin", "parfum",
      "maquillage", "creme", "epilateur")),
    ("sport", "sport equipment",
     ("ballon", "football", "fitness", "haltere", "tapis de sport",
      "raquette", "ski", "randonnee", "musculation", "yoga")),
    ("mode", "fashion",
     ("robe", "pantalon", "chemise", "chaussure", "basket", "bottes",
      "veste", "manteau", "sac a main", "pull", "jean")),
    ("bagagerie", "luggage",
     ("valise", "bagage", "cartable", "sac a dos", "sac de voyage")),
    ("animalerie", "pet supplies",
     ("chien", "chat", "niche", "litiere", "panier animal", "laisse",
      "aquarium", "croquette")),
    ("accessoires auto", "car accessories",
     ("pneu", "siege auto", "dashcam", "accessoire auto", "huile moteur",
      "autoradio", "gps voiture")),
    ("alimentation", "food",
     ("cafe", "the", "chocolat", "biscuit", "gateau", "conserve", "boisson",
      "epice", "huile")),
    ("papeterie", "stationery",
     ("cahier", "stylo", "crayon", "agenda", "classeur", "papier",
      "fourniture scolaire")),
    ("loisirs créatifs", "craft supplies",
     ("perle", "pate a modeler", "tricot", "couture", "kit creatif",
      "peinture enfant", "colle", "feutrine")),
)


def _compile_taxonomie():
    out = []
    for fr, en, mots in TAXONOMIE:
        motifs = tuple((m, re.compile(r"(?<![a-z0-9])" +
                                      re.escape(sans_accents(m)) +
                                      r"(?:s|x)?(?![a-z0-9])"))
                       for m in mots)
        out.append((fr, en, motifs))
    return tuple(out)


_TAXO = _compile_taxonomie()


def _meilleure_categorie(designation: str) -> tuple[str, str, int]:
    d = " " + re.sub(r"\s+", " ",
                     sans_accents(designation or "").lower()) + " "
    meilleur: tuple[str, str, int] = ("", "", 0)
    for fr, en, motifs in _TAXO:
        score = 0
        for mot, rx in motifs:
            if rx.search(d):
                score += len(mot)
        # Les catégories sont triées du plus spécifique au plus général :
        # « hochet musical castagnettes » = hochet, pas instrument de musique.
        if score >= 10:
            return fr, en, score
        if score > meilleur[2]:
            meilleur = (fr, en, score)
    return meilleur


def categorie(designation: str) -> str:
    """« Hochet musical castagnettes » → « hochet d'éveil » (type de produit)."""
    fr, _en, score = _meilleure_categorie(designation)
    if score:
        return fr
    mots = [m for m in simplifier(designation, 12).split() if m not in STOPWORDS]
    return " ".join(mots[:2])


def categorie_en(designation: str) -> str:
    """Équivalent anglais de la catégorie (requêtes d'image bilingues)."""
    _fr, en, score = _meilleure_categorie(designation)
    return en if score else ""


# Petits synonymes FR/EN utiles pour la correspondance souple des produits.
SYNONYMES = {
    "hochet": ("rattle", "castagnette", "castagnettes"),
    "castagnette": ("hochet", "castagnettes", "rattle"),
    "peluche": ("plush", "doudou", "nounours", "soft toy"),
    "poupee": ("doll", "poupon"),
    "poussette": ("stroller", "landau", "buggy"),
    "chaise haute": ("highchair", "chaise bebe"),
    "trottinette": ("scooter", "trotinette"),
    "velo": ("bike", "bicycle", "bicyclette"),
    "voiture": ("car", "auto", "vehicule", "vehicle"),
    "camion": ("truck", "lorry"),
    "train": ("toy train", "locomotive"),
    "brique": ("block", "brick", "lego"),
    "blocs": ("blocks", "briques", "construction"),
    "puzzle": ("jigsaw", "puzzle en bois"),
    "casque": ("headphone", "headphones", "ecouteurs", "earphone"),
    "ecouteurs": ("earphone", "earbuds", "casque", "headphones"),
    "enceinte": ("speaker", "haut parleur"),
    "telephone": ("phone", "smartphone", "mobile"),
    "ordinateur": ("computer", "laptop", "pc"),
    "aspirateur": ("vacuum", "vacuum cleaner"),
    "cafetiere": ("coffee maker", "coffee machine"),
    "cuisine": ("kitchen", "cookware"),
    "chaise": ("chair", "seat"),
    "table": ("table", "desk"),
    "lampe": ("lamp", "light"),
    "tapis": ("rug", "carpet", "mat"),
    "jardin": ("garden", "outdoor"),
    "perceuse": ("drill", "screwdriver"),
    "ballon": ("ball", "football"),
    "chaussure": ("shoe", "shoes", "sneaker"),
    "valise": ("suitcase", "luggage"),
    "chien": ("dog", "puppy"),
    "chat": ("cat", "kitten"),
    "musical": ("music", "musique"),
    "musique": ("music", "musical"),
    "eveil": ("awakening", "educational", "baby"),
    "bebe": ("baby", "infant"),
    "enfant": ("child", "kids", "kid"),
    "jouet": ("toy", "toys"),
}

_SYN_INDEX: dict[str, tuple[str, ...]] = {}


def _syn_index():
    if not _SYN_INDEX:
        for cle, vals in SYNONYMES.items():
            base = sans_accents(cle).lower()
            variantes = {base}
            for v in vals:
                variantes.add(sans_accents(v).lower())
            _SYN_INDEX[base] = tuple(variantes)
        # La relation est symétrique : « rattle » renvoie aussi « hochet ».
        for cle, vals in list(_SYN_INDEX.items()):
            for v in vals:
                _SYN_INDEX.setdefault(v, tuple(
                    dict.fromkeys((v,) + _SYN_INDEX[cle])))
    return _SYN_INDEX


def _variantes(mot: str) -> tuple[str, ...]:
    m = sans_accents(str(mot or "")).lower().strip()
    if not m:
        return ()
    idx = _syn_index()
    return idx.get(m) or idx.get(_racine(m)) or (m,)


def _nettoie_prix(v):
    s = str(v or "").strip().replace(" ", "").replace("\u202f", "")
    s = s.replace("€", "").replace("EUR", "").replace("eur", "").strip(".,")
    if not s:
        return None
    if re.fullmatch(r"\d{1,3}(?:\.\d{3})+,\d{1,2}", s):
        s = s.replace(".", "").replace(",", ".")
    elif re.fullmatch(r"\d{1,3}(?:,\d{3})+\.\d{1,2}", s):
        s = s.replace(",", "")
    elif re.fullmatch(r"\d+\.000", s):
        s = s[:-4]
    else:
        s = s.replace(",", ".")
    try:
        p = float(s)
    except ValueError:
        return None
    return p if 0 < p < 1_000_000 else None


def _devise(v, defaut="EUR") -> str:
    v = str(v or "").upper().strip()
    if v in ("EUR", "€", "EURO", "EUROS"):
        return "EUR"
    if v in ("USD", "$", "DOLLAR", "US$"):
        return "USD"
    if v in ("GBP", "£", "LIVRE"):
        return "GBP"
    if v in ("TND", "DT", "DINAR"):
        return "TND"
    if v in ("CHF",):
        return "CHF"
    return v or defaut


# ======================================================================
#  HTTP
# ======================================================================
def recuperer(url: str, timeout: int | None = None) -> tuple[str, str, str]:
    """Télécharge une page avec cache mémoire (une même URL = un seul appel).

    Anti-bot : on essaie plusieurs empreintes de navigateur (curl_cffi) et on
    passe à la suivante dès un 401/403/429/503. Fnac et Darty, par exemple,
    refusent Chrome mais acceptent Safari 15 ou Firefox.
    """
    timeout = timeout or CONFIG.timeout
    with _HTML_LOCK:
        deja = _HTML_CACHE.get(url)
    if deja is not None:
        return deja
    dernier = ""
    if _HAS_CURL:
        for profil in _CURL_PROFILS:
            try:
                r = _curl_session(profil).get(url, timeout=timeout,
                                              allow_redirects=True)
                code = int(getattr(r, "status_code", 0) or 0)
                ctype = (r.headers.get("Content-Type") or "").lower()
                if 200 <= code < 400:
                    if ctype and "html" not in ctype and "xml" not in ctype:
                        dernier = f"contenu non HTML ({ctype.split(';')[0]})"
                        break
                    texte = r.text
                    finale = str(getattr(r, "url", url) or url)
                    if len(texte) < 400:
                        dernier = "page vide"
                        continue
                    resultat = (texte, finale, "")
                    with _HTML_LOCK:
                        if len(_HTML_CACHE) >= _HTML_MAX:
                            _HTML_CACHE.pop(next(iter(_HTML_CACHE)), None)
                        _HTML_CACHE[url] = resultat
                    return resultat
                dernier = f"HTTP {code}"
                if code in (401, 403, 429, 503):
                    continue          # empreinte refusée : on tente la suivante
                break                 # 404, 500… inutile d'insister
            except Exception as e:
                dernier = f"{type(e).__name__}: {e}"
                break             # incident réseau : inutile de changer d'empreinte
    # Repli requests si curl absent ou si tous les profils ont échoué.
    try:
        r = _session().get(url, timeout=timeout, allow_redirects=True)
        code = int(getattr(r, "status_code", 0) or 0)
        ctype = (r.headers.get("Content-Type") or "").lower()
        if 200 <= code < 400:
            if ctype and "html" not in ctype and "xml" not in ctype:
                dernier = f"contenu non HTML ({ctype.split(';')[0]})"
            else:
                texte = r.text
                finale = str(getattr(r, "url", url) or url)
                if len(texte) >= 400:
                    resultat = (texte, finale, "")
                    with _HTML_LOCK:
                        if len(_HTML_CACHE) >= _HTML_MAX:
                            _HTML_CACHE.pop(next(iter(_HTML_CACHE)), None)
                        _HTML_CACHE[url] = resultat
                    return resultat
                dernier = "page vide"
        else:
            dernier = f"HTTP {code}"
    except Exception as e:
        dernier = f"{type(e).__name__}: {e}"
        if "CERTIFICATE_VERIFY_FAILED" in str(e):
            try:
                disable_warnings(InsecureRequestWarning)
                r = _session().get(
                    url,
                    timeout=timeout,
                    allow_redirects=True,
                    verify=False,
                )
                code = int(getattr(r, "status_code", 0) or 0)
                ctype = (r.headers.get("Content-Type") or "").lower()
                if 200 <= code < 400:
                    if ctype and "html" not in ctype and "xml" not in ctype:
                        dernier = f"contenu non HTML ({ctype.split(';')[0]})"
                    else:
                        texte = r.text
                        finale = str(getattr(r, "url", url) or url)
                        if len(texte) >= 400:
                            resultat = (texte, finale, "")
                            with _HTML_LOCK:
                                if len(_HTML_CACHE) >= _HTML_MAX:
                                    _HTML_CACHE.pop(next(iter(_HTML_CACHE)), None)
                                _HTML_CACHE[url] = resultat
                            return resultat
                        dernier = "page vide"
                else:
                    dernier = f"HTTP {code}"
            except Exception as retry_error:
                dernier = f"{type(retry_error).__name__}: {retry_error}"
    return "", url, dernier or "page inaccessible"



# ======================================================================
#  Recherche web SANS clé : DuckDuckGo (ddgs) + Bing HTML + DDG HTML
# ======================================================================
def _nettoyer_lien_bing(u: str) -> str:
    """Bing encapsule parfois les liens : /ck/a?...&u=a1<base64>."""
    if "bing.com/ck/a" in u:
        m = re.search(r"[?&]u=a1([^&]+)", u)
        if m:
            import base64
            try:
                b = m.group(1)
                b += "=" * (-len(b) % 4)
                return base64.urlsafe_b64decode(b).decode("utf-8", "replace")
            except Exception:
                pass
    return u


def _bing_texte(query: str, n: int = 8) -> list[dict]:
    if not _moteur_dispo("bing"):
        return []
    url = f"https://www.bing.com/search?q={quote_plus(query)}&setlang=fr&cc=FR"
    html, err = "", ""
    for essai in range(2):          # un échec transitoire (0 résultat) = 2e essai
        with _SEM_BING:
            html, _f, err = recuperer(url)
        if html or essai or not _moteur_dispo("bing"):
            break
        time.sleep(0.35)
    if not html:
        _moteur_ko("bing", _http_bloquant(err))
        return []
    soup = BeautifulSoup(html, "lxml")
    out = []
    for li in soup.select("li.b_algo")[:n]:
        a = li.select_one("h2 a[href]")
        if not a:
            continue
        href = _nettoyer_lien_bing(a.get("href") or "")
        if not href.startswith("http"):
            continue
        extrait = li.select_one(".b_caption p") or li.select_one("p")
        out.append({
            "title": nettoie_texte(a.get_text(" ", strip=True), 200),
            "href": href,
            "body": nettoie_texte(extrait.get_text(" ", strip=True) if extrait else "", 500),
        })
    if out:
        _moteur_ok("bing")
    else:
        _moteur_ko("bing")
    return out


def _ddg_html(query: str, n: int = 8) -> list[dict]:
    if not _moteur_dispo("ddg"):
        return []
    url = f"https://html.duckduckgo.com/html/?q={quote_plus(query)}&kl=fr-fr"
    html, err = "", ""
    for essai in range(2):
        with _SEM_DDG:
            html, _f, err = recuperer(url)
        if html or essai or not _moteur_dispo("ddg"):
            break
        time.sleep(0.35)
    if not html:
        _moteur_ko("ddg", _http_bloquant(err))
        return []
    soup = BeautifulSoup(html, "lxml")
    out = []
    for res in soup.select(".result")[:n]:
        a = res.select_one("a.result__a[href]")
        if not a:
            continue
        href = a.get("href") or ""
        if href.startswith("//duckduckgo.com/l/"):
            from urllib.parse import parse_qs
            qs = parse_qs(urlparse("https:" + href).query)
            href = (qs.get("uddg") or [href])[0]
        if not href.startswith("http"):
            continue
        sn = res.select_one(".result__snippet")
        out.append({
            "title": nettoie_texte(a.get_text(" ", strip=True), 200),
            "href": href,
            "body": nettoie_texte(sn.get_text(" ", strip=True) if sn else "", 500),
        })
    if out:
        _moteur_ok("ddg")
    else:
        _moteur_ko("ddg")
    return out


def recherche_texte(query: str, n: int = 8) -> list[dict]:
    cle = f"t|{query}|{n}"
    with _verrou_cle(cle):
        v = cache_get(cle)
        if v is not None:
            return v
        resultats: list[dict] = []
        if _HAS_DDG and _moteur_dispo("ddgs"):
            try:
                with DDG_LOCK:
                    resultats = DDGS().text(query, max_results=n) or []
                (_moteur_ok if resultats else _moteur_ko)("ddgs")
            except Exception:
                resultats = []
                _moteur_ko("ddgs")
        if len(resultats) < 3:
            resultats += _bing_texte(query, n)
        if len(resultats) < 3:
            resultats += _ddg_html(query, n)
        # dédoublonnage
        vus, propres = set(), []
        for r in resultats:
            u = r.get("href") or r.get("url") or ""
            if u and u not in vus:
                vus.add(u)
                propres.append({"title": r.get("title") or "",
                                "href": u, "body": r.get("body") or ""})
        if propres:
            cache_put(cle, propres)
        return propres


def _bing_images(query: str, n: int = 12) -> list[dict]:
    if not _moteur_dispo("bing_img"):
        return []
    url = (f"https://www.bing.com/images/search?q={quote_plus(query)}"
           f"&form=HDRSC2&first=1&setlang=fr")
    html, err = "", ""
    for essai in range(2):
        html, _f, err = recuperer(url)
        if html or essai or not _moteur_dispo("bing_img"):
            break
        time.sleep(0.35)
    if not html:
        _moteur_ko("bing_img", _http_bloquant(err))
        return []
    soup = BeautifulSoup(html, "lxml")
    out = []
    for a in soup.select("a.iusc")[: n * 3]:
        m = a.get("m")
        if not m:
            continue
        try:
            d = json.loads(html_lib.unescape(m))
        except Exception:
            continue
        u = d.get("murl") or ""
        if not u:
            continue
        out.append({
            "image": u,
            "title": d.get("t") or "",
            "url": d.get("purl") or "",
            "width": d.get("w") or 0,
            "height": d.get("h") or 0,
        })
        if len(out) >= n:
            break
    if out:
        _moteur_ok("bing_img")
    else:
        _moteur_ko("bing_img")
    return out


def _images_du_sujet(images: list[dict], query: str) -> list[dict]:
    """Ne garde que les images dont le titre / l'URL parle de la requête.
    Bing Images renvoie parfois des résultats hors sujet (anti-robot) : dans
    ce cas on préfère interroger ddgs plutôt que d'accepter n'importe quoi."""
    mots = [m for m in mots_cles(query, mini=4) if m not in STOPWORDS]
    if not mots:
        return images
    garde = []
    for im in images:
        zone = sans_accents(
            f"{im.get('title') or ''} {im.get('url') or ''} "
            f"{im.get('image') or ''}").lower()
        racines = {_racine(m) for m in mots_cles(zone, mini=3)}
        if any(_contient_mot(racines, m) for m in mots):
            garde.append(im)
    return garde


def recherche_images(query: str, n: int = 12) -> list[dict]:
    # Clé PARTAGÉE avec _bing_images_cache : une même requête d'image ne part
    # jamais deux fois sur le réseau (recherche visuelle ↔ image de secours).
    cle = f"i|{query}|{n}"
    with _verrou_cle(cle):          # 2 lignes identiques = 1 seul appel réseau
        v = cache_get(cle)
        if v is not None:
            return v
        out = _images_du_sujet(_bing_images_cache(query, n), query)   # ≈0,4 s
        if len(out) < 2 and _HAS_DDG and _moteur_dispo("ddgs"):
            try:
                with DDG_LOCK:
                    autres = DDGS().images(query, max_results=n) or []
                (_moteur_ok if autres else _moteur_ko)("ddgs")
                out += _images_du_sujet(autres, query)
            except Exception:
                _moteur_ko("ddgs")
        propres, vus = [], set()
        for r in out:
            u = r.get("image") or ""
            if u and u not in vus:
                vus.add(u)
                propres.append(r)
        if propres:
            cache_put(cle, propres)
        return propres


# ======================================================================
#  Recherche « visuelle » : Bing Images = moteur de recherche ultra-rapide
#  (une requête renvoie à la fois des images ET les pages d'origine).
# ======================================================================
def _bing_images_cache(query: str, n: int = 15) -> list[dict]:
    cle = f"i|{query}|{n}"          # même clé que recherche_images()
    with _verrou_cle(cle):
        deja = cache_get(cle)
        if deja is not None:
            return deja
        out = _bing_images(query, n)
        if out:
            cache_put(cle, out)
        return out


def requetes_image(ref, designation, marque) -> list[str]:
    """Requêtes pour Bing Images : 2 maximum (chaque requête coûte du temps).

    Une référence discriminante (ASP60.MM, BHYCDR) est placée en premier :
    c'est elle qui distingue le produit des milliers d'articles similaires.
    """
    qs = []
    if ref and _reference_utile(ref) and _reference_discriminante(ref):
        qs.append(_requete(designation, ref))
    if designation:
        qs.append(_requete(designation, marque))
        cat = categorie(designation)
        simple = simplifier(designation, 4)
        if simple and simple != designation.lower():
            qs.append(simple)
        if cat:
            qs.append(cat)
        cat_en = categorie_en(designation)
        if cat_en:
            qs.append(cat_en)
    if ref and _reference_utile(ref):
        qs.append(_requete(designation, ref))
    return list(dict.fromkeys(x for x in qs if x))[:2]


def recherche_visuelle(ref, designation, marque) -> tuple[list[dict], list[dict]]:
    """Retourne (pages candidates, images) en ≈0,5-1 s.
    Bing Images donne le nom du produit, l'URL de l'image ET la page source :
    c'est souvent plus rapide et plus pertinent que le texte."""
    requetes = requetes_image(ref, designation, marque)
    if not requetes:
        return [], []
    futs = [_SEARCH_POOL.submit(_bing_images_cache, q, 15) for q in requetes]
    images: list[dict] = []
    pages: dict[str, dict] = {}
    vus_img = set()
    try:
        for f in as_completed(futs, timeout=8.0):
            try:
                resultats = f.result() or []
            except Exception:
                continue
            for im in resultats:
                u = im.get("image") or ""
                if u and u not in vus_img:
                    vus_img.add(u)
                    images.append(im)
                purl = im.get("url") or ""
                if purl and purl not in pages:
                    pages[purl] = {"title": im.get("title") or "", "href": purl,
                                   "body": ""}
    except FuturesTimeout:
        pass
    finally:
        for f in futs:
            f.cancel()
    classes = _classer_resultats(list(pages.values()), ref, designation, marque)
    mots = _mots_forts(designation, marque) or _mots_produit(designation, marque)
    ref_n = re.sub(r"[^a-z0-9]", "", (ref or "").lower())
    ref_ok = bool(ref_n) and _reference_utile(ref) and bool(
        re.search(r"[a-z]", ref_n))

    def page_credible(r: dict) -> bool:
        href = r.get("href", "")
        if URL_RECHERCHE.search(href.lower()):
            return False          # page de recherche / de liste, pas une fiche
        titre = r.get("title", "").lower()
        zone = f"{href} {titre}".lower()
        racines_titre = {_racine(m) for m in mots_cles(titre, mini=3)}
        racines = {_racine(m) for m in mots_cles(zone, mini=3)}
        n_titre = _compte_mots(mots, racines_titre)
        n = _compte_mots(mots, racines)
        if n_titre == 0:
            return False          # titre générique (« Amazon.ca », « ANIMAUX »…)
        if ref_ok and ref_n in re.sub(r"[^a-z0-9]", "", zone):
            return True
        return n >= 2

    bons = [r for sc, r in classes if sc >= 3 and page_credible(r)][:CONFIG.max_pages]
    return bons, images


def images_depuis_resultats(images: list[dict], ref, designation,
                            marque, page: str = "",
                            code_attendu: str = "",
                            maxi: int = 3) -> list[tuple[str, str, str]]:
    """Meilleures images déjà obtenues (probe des 5 premières en //).
    Si l'on connaît la fiche produit, ses images passent devant les autres.
    Retourne jusqu'à `maxi` couples (url, requête, type)."""
    if not images or maxi <= 0:
        return []
    hote = urlparse(page or "").netloc.lower().replace("www.", "")

    def note(im):
        bonus = 0
        if hote:
            src = (im.get("url") or "").lower()
            if hote in src:
                bonus = 6
        return _pertinence_image(im, ref, designation, marque) + bonus

    classes = sorted(images, key=lambda im: -note(im))
    top, vus = [], set()
    for im in classes:
        u = im.get("image") or ""
        if not u or u in vus or not _image_plausible(u, "json"):
            continue
        if _pertinence_image(im, ref, designation, marque) <= 0:
            continue          # image sans aucun rapport avec le produit
        if MOTIF_IMAGE_ASSOCIEE.search(f"{im.get('title') or ''} {u}"):
            continue          # vignette d'un produit associé
        if _image_modele_ecarte(u, code_attendu):
            continue          # photo d'un autre modèle
        if _marque_etrangere(u, f"{im.get('title') or ''} {im.get('url') or ''}",
                             marque):
            continue          # photo d'une autre marque
        vus.add(u)
        texte = sans_accents(
            f"{im.get('title','')} {im.get('url','')} {u}").lower()
        racines = {_racine(m) for m in mots_cles(texte, mini=3)}
        mots_forts = _mots_forts(designation, marque) or _mots_produit(
            designation, marque)
        proche = bool(mots_forts) and _compte_mots(mots_forts, racines) >= 1
        top.append((u, proche))
        if len(top) >= 8:      # 8 candidats testés, 3 retenus : zéro appel en plus
            break
    if not top:
        return []
    with ThreadPoolExecutor(max_workers=len(top)) as ex:
        valides = list(ex.map(lambda t: _probe_image(t[0]), top))
    proches, generiques = [], []
    for (u, proche), ok in zip(top, valides):
        if not _valide_probe(ok):
            continue
        (proches if proche else generiques).append(u)
    trouves: list[tuple[str, str, str]] = []
    cles: set[str] = set()
    for u, typ in [(u, "proche") for u in proches] + \
                  [(u, "générique") for u in generiques]:
        if trouves and typ != "proche":
            continue          # une image générique ne complète pas la série
        k = _cle_image(u)
        if k in cles:
            continue
        cles.add(k)
        trouves.append((u, "", typ))
        if len(trouves) >= maxi:
            break
    return trouves


def image_depuis_resultats(images: list[dict], ref, designation,
                           marque, page: str = "",
                           code_attendu: str = "") -> tuple[str, str, str]:
    """Variante unitaire de `images_depuis_resultats`."""
    trouve = images_depuis_resultats(images, ref, designation, marque, page,
                                     code_attendu, maxi=1)
    return trouve[0] if trouve else ("", "", "")


# ======================================================================
#  Choix de l'URL produit
# ======================================================================
def _reference_utile(ref: str) -> bool:
    r = (ref or "").strip()
    return bool(r) and not re.fullmatch(r"(?i)(ref|réf|sku)[\s_-]*\d+", r)


def _reference_discriminante(ref: str) -> bool:
    """« ASP60.MM » ou « BHYCDR » = vrai code ; « 1125C » = souvent un modèle
    générique (HP 1125C, Buell 1125R…) qui ne doit pas suffire seul."""
    r = (ref or "").strip().lower()
    lettres = re.findall(r"[a-z]", r)
    return len(lettres) >= 2 or (len(lettres) >= 1 and re.search(r"[.\-_/]", r))


# ======================================================================
#  Marque et modèle : « Apple (iPhone 15 Pro Max) » = 2 informations
# ======================================================================
def _site_marque(marque: str) -> str:
    """Domaine officiel d'une marque, robuste aux accents et apostrophes."""
    cle = norm_entete(marque).replace(" ", "")
    if not cle:
        return ""
    for nom, site in BRAND_SITES.items():
        if norm_entete(nom).replace(" ", "") == cle:
            return site
    return ""


def _decouper_marque_modele(marque: str) -> tuple[str, str]:
    """Sépare la marque du modèle.

    « Apple (iPhone 15 Pro Max) »      → (« Apple », « iPhone 15 Pro Max »)
    « Bosch (Series 4 KGN39) »        → (« Bosch », « Series 4 KGN39 »)
    « LG OLED65C3 »                   → (« LG », « OLED65C3 »)
    « De'Longhi Magnifica S »         → (« De'Longhi », « Magnifica S »)
    « Djeco »                         → (« Djeco », « »)
    """
    m = nettoie_texte(marque, 180)
    if not m:
        return "", ""
    # 1) La forme la plus fiable : « Marque (Modèle) ».
    mm = re.match(r"^(.*?)\s*[\(\[\{]([^\)\]\}]+)[\)\]\}]\s*$", m)
    if mm:
        marque_n = mm.group(1).strip(" -–—:/,")
        modele = mm.group(2).strip(" -–—:/,")
        return (marque_n or m, modele)
    # 2) « Marque - Modèle », « Marque / Modèle », « Marque : Modèle ».
    for sep in (" - ", " – ", " — ", " / ", " : ", " | "):
        if sep in m:
            a, b = m.split(sep, 1)
            a, b = a.strip(" -–—:/,"), b.strip(" -–—:/,")
            if a and b:
                return a, b
    # 3) « Apple iPhone 15 Pro Max » : la marque est le premier mot connu.
    premier = m.split(" ", 1)[0].strip(" -–—:/,")
    if premier and _site_marque(premier) and len(m) > len(premier):
        return premier, m[len(premier):].strip(" -–—:/,")
    return m, ""


# Dimensions / mentions techniques qui ressemblent à un code sans en être un.
_CODE_DIMENSION = re.compile(
    r"^\d+(?:[.,]\d+)?(?:go|gb|to|tb|hz|w|kw|cm|mm|kg|g|l|ml|mp|k|tr|min|"
    r"pouces?|inch|in|ans?|mois|bit|bits)$", re.I)
_MODELE_FAIBLE = re.compile(
    r"^(?:series?|serie|generation|gen|modele|model|version|edition|type)"
    r"\d+$", re.I)


def _jeton_code(tok: str) -> bool:
    """« OLED65C3 », « VG27AQ », « KGN39 », « WH1000XM4 » = vrai code modèle.
    « 120Hz », « 5G », « 256Go » = simple caractéristique technique."""
    t = sans_accents(str(tok or "")).lower()
    if len(t) < 5 or not re.search(r"[a-z]", t) or not re.search(r"\d", t):
        return False
    if _CODE_DIMENSION.fullmatch(t):
        return False
    if _MODELE_FAIBLE.fullmatch(t):
        return False
    return True


def _code_modele(modele: str) -> str:
    """Extrait le code modèle compact d'un libellé.

    « Series 4 KGN39 » → KGN39 · « XPS 13 » → XPS13 · « TUF VG27AQ » → VG27AQ
    « Series 6 » → "" (gamme, pas un code unique).
    """
    m = sans_accents(str(modele or "")).strip()
    if not m:
        return ""
    for j in re.findall(r"[A-Za-z0-9][A-Za-z0-9._/+'-]*", m):
        j = j.strip("._/+'-")
        if _jeton_code(j):
            return j
    # « XPS 13 », « iPhone 15 » : combiner un mot et le nombre qui suit.
    for a, b in re.findall(r"([A-Za-z]{2,})[\s\-]+(\d{1,4})\b", m):
        c = f"{a}{b}"
        if _jeton_code(c):
            return c
    return ""


_CODE_TAILLE_IMG = re.compile(
    r"^(?:s[lxywh]|ql|ac|fm|uf|fc|bg|tt|ss|ul|uy|ux)\d{2,4}$", re.I)


def _jeton_code_fort(tok: str) -> bool:
    """Code « sûr » trouvé dans une URL d'image / un titre de page.

    Plus strict que _jeton_code : au moins 6 caractères, 2 lettres ET 2
    chiffres, et pas un identifiant hexadécimal (ASIN, hash Shopify…) ni une
    simple taille d'image Amazon (_AC_SL1500_, _SX679_…)."""
    t = sans_accents(str(tok or "")).lower()
    if len(t) < 6:
        return False
    if _CODE_DIMENSION.fullmatch(t) or _MODELE_FAIBLE.fullmatch(t):
        return False
    if _CODE_TAILLE_IMG.fullmatch(t):
        return False
    lettres = len(re.findall(r"[a-z]", t))
    chiffres = len(re.findall(r"\d", t))
    if lettres < 2 or chiffres < 2:
        return False
    if re.fullmatch(r"[a-f0-9]{16,}", t):
        return False          # hash / ASIN
    return True


def _code_url(url: str) -> str:
    """Code produit lisible dans le chemin d'une URL de fiche.

    /...-wkg244zxme → WGK244ZXME · /...-vg27aq-20580 → VG27AQ
    /dp/B07WQ4FXY9 (ASIN) → "" (hash) · /...-s24-ultra-256-go → ""
    """
    chemin = unquote(urlparse(url or "").path).lower()
    for tok in re.findall(r"[a-z0-9]+", chemin):
        if _jeton_code_fort(tok):
            return tok
    return ""


def _code_url_fiable(url: str) -> str:
    """Code modèle d'une URL fournie par l'utilisateur, SEULEMENT s'il est
    « incarné » dans un slug lisible.

    `.../tuf-gaming-vg27aq/` → VG27AQ (le slug contient tuf, gaming…).
    `.../dp/B0C2YJYN8H` (Amazon) → "" : le segment EST l'ASIN, pas un modèle.
    Évite d'imposer un code inventé qui ferait tout passer « à vérifier ».
    """
    code = _code_url(url)
    if not code:
        return ""
    code_n = re.sub(r"[^a-z0-9]", "", code)
    for seg in unquote(urlparse(url or "").path).lower().split("/"):
        seg_n = re.sub(r"[^a-z0-9]", "", seg)
        if code_n not in seg_n:
            continue
        # On retire le code lui-même : il reste-t-il un vrai mot de slug ?
        reste = re.sub(re.escape(code_n), " ", seg_n)
        if re.findall(r"[a-z]{3,}", reste):
            return code
    return ""


def _zone_code_image(url: str) -> str:
    """Partie « nom de fichier » d'une URL d'image, sans les paramètres de taille.

    Les boutiques ajoutent souvent le code du produit dans la query (données
    de la page, variantes, cache-buster) : si on la lisait, toutes les images
    d'une page relaieraient le bon code, même celles d'un autre modèle. On ne
    garde donc que le chemin et, pour les CDN qui y placent le fichier
    (image.darty.com/darty?source=/.../x.jpg), le paramètre `source`.
    """
    p = urlparse(url or "")
    morceaux = [unquote(p.path)]
    for cle, val in parse_qsl(p.query, keep_blank_values=False):
        if cle.lower() in ("source", "src", "file", "image", "img",
                           "url", "path"):
            morceaux.append(unquote(val))
    return " ".join(morceaux).lower()


def _codes_image(url: str, alt: str = "") -> set[str]:
    """Codes modèles lisibles dans le nom de fichier d'une image.

    `alt` est volontairement ignoré : sur une fiche produit il reprend le
    titre (donc le bon code) sur TOUTES les images, y compris celles d'un
    modèle voisin, ce qui rendrait le filtrage inopérant.
    """
    zone = _zone_code_image(url)
    # Les CDN (Shopify…) ajoutent un UUID au nom du fichier :
    # download-1_fcf557ef-af6c-43cb-9ab0-ed2571aafaa1.webp. Ses fragments
    # hexadécimaux ressemblent à des codes modèles et faisaient passer toutes
    # les photos du produit pour « un autre modèle ».
    zone = re.sub(r"[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-"
                  r"[0-9a-f]{4}-[0-9a-f]{12}", " ", zone)
    zone = re.sub(r"\b[0-9a-f]{16,}\b", " ", zone)
    return {t for t in re.findall(r"[a-z0-9]+", zone) if _jeton_code_fort(t)}


def _image_modele_ecarte(url: str, code_attendu: str) -> bool:
    """Vrai si l'image affiche un AUTRE modèle que celui attendu.

    Sert aux images de secours : une recherche « lave-linge Bosch Series 6 »
    peut renvoyer la photo d'un modèle voisin (WGK264ZXME au lieu de
    WGG24400FR). On préfère alors une image générique du bon type de produit.
    """
    if not code_attendu:
        return False
    code_n = re.sub(r"[^a-z0-9]", "", sans_accents(code_attendu).lower())
    if not code_n:
        return False
    zone = re.sub(r"[^a-z0-9]", "", _zone_code_image(url))
    if not zone or code_n in zone:
        return False          # bon code, ou variante plus longue (OLED65C31LA)
    return bool(_codes_image(url))


MOTIFS_COMPARATEUR = re.compile(
    r"comparateur|comparatif|comparison|/compare|/lp/|/catalogue/|"
    r"/category/|/rayon/|/recherche|/search|/collections?/|"
    r"best-?of|top-?10|classement", re.I)


def _page_comparateur(url: str) -> bool:
    """Page de comparateur / listing : plusieurs produits sur la même page."""
    return bool(MOTIFS_COMPARATEUR.search((url or "").lower()))


def _jeton_modele_fort(modele: str) -> str:
    """Jeton « lettre + chiffres » d'un modèle sans code : Galaxy S24 → s24."""
    for t in _modele_tokens(modele):
        if re.search(r"\d", t) and re.search(r"[a-z]", t):
            return t
    return ""


def _filtrer_par_jeton(images: list[dict], jeton: str) -> list[dict]:
    """Écarte les photos d'une variante voisine (S23 pour un S24).

    Sur une page de comparateur, la galerie contient parfois les modèles
    voisins. On ne garde que les images qui ne nomment pas un autre numéro
    du même préfixe ; les images neutres restent (elles montrent le produit).
    """
    j = re.sub(r"[^a-z0-9]", "", sans_accents(str(jeton or "")).lower())
    m = re.fullmatch(r"([a-z]+)(\d{1,4})", j)
    if not m or not images:
        return images
    prefix, num = m.group(1), m.group(2)
    motif = re.compile(rf"{re.escape(prefix)}(\d{{1,4}})")
    gardees = []
    for im in images:
        zone = _zone_code_image(im.get("url", ""))
        if any(n != num for n in motif.findall(zone)):
            continue              # photo d'un autre modèle (s23, s25…)
        gardees.append(im)
    return gardees


def _filtrer_par_code(images: list[dict], code_page: str,
                      page_url: str = "") -> list[dict]:
    """Quand on connaît le code du produit, écarte les photos d'autres modèles.

    • Le code apparaît dans au moins une image → on ne garde que celles qui le
      contiennent. Sur un comparateur / une page de listing, on écarte aussi
      les images « neutres » (autres produits sans code lisible).
    • Aucune image ne le contient, mais elles partagent massivement un AUTRE
      code → elles montrent un produit différent : on ne garde rien (mieux
      vaut une image de secours qu'une photo trompeuse).
    """
    if not code_page or not images:
        return images
    code_n = re.sub(r"[^a-z0-9]", "", sans_accents(code_page).lower())
    if not code_n:
        return images
    correct, autres, neutres = [], [], []
    for c in images:
        zone_n = re.sub(r"[^a-z0-9]", "", _zone_code_image(c.get("url", "")))
        if code_n in zone_n:
            correct.append(c)
            continue
        codes = _codes_image(c.get("url", ""))
        if codes:
            c["_codes"] = codes
            autres.append(c)
        else:
            neutres.append(c)
    if correct:
        # Un comparateur aligne plusieurs produits : seule la photo du bon
        # modèle compte. Une fiche produit, elle, peut avoir des vues
        # secondaires sans code dans le nom de fichier.
        return correct if _page_comparateur(page_url) else correct + neutres
    if autres:
        freq: dict[str, int] = {}
        for c in autres:
            for code in c.get("_codes", ()):
                freq[code] = freq.get(code, 0) + 1
        if freq:
            code_maj, n_maj = max(freq.items(), key=lambda kv: kv[1])
            if n_maj >= max(2, int(0.5 * len(autres))):
                return neutres          # images d'un autre modèle → on écarte
            # Plusieurs codes DIFFÉRENTS et aucun à nous : la page aligne
            # plusieurs produits (liste, comparateur, boutique) → on écarte.
            if len(freq) >= 2 and len(autres) >= 2:
                return neutres
    return images


def _modele_tokens(modele: str) -> list[str]:
    """Mots distinctifs d'un modèle sans code (QuietComfort Ultra, XPS 13…)."""
    m = sans_accents(str(modele or "")).lower()
    if not m or _code_modele(modele):
        return []
    out: list[str] = []
    for tok in re.findall(r"[a-z0-9]+", m):
        if (len(tok) < 3 or tok in STOPWORDS or tok in MOTS_GENERIQUES
                or re.fullmatch(r"\d+", tok)):
            continue
        if tok not in out:
            out.append(tok)
    return out[:4]


def _requete(*parties) -> str:
    """Assemble une requête sans répéter un mot (« OLED65C3 OLED65C3 »)."""
    vus, mots = set(), []
    for p in parties:
        for mot in str(p or "").split():
            cle = mot.lower()
            if cle and cle not in vus:
                vus.add(cle)
                mots.append(mot)
    return " ".join(mots)



def requetes_produit(ref, designation, marque, modele="") -> list[str]:
    """1 ou 2 requêtes maximum : chaque requête coûte du temps réseau.

    Priorité : code modèle cité + site officiel de la marque. C'est ce qui
    évite les pages d'actualité et les fiches d'un autre modèle.
    """
    q: list[str] = []
    code = _code_modele(modele)
    d_norm = re.sub(r"[^a-z0-9]", "", sans_accents(designation).lower())
    if code and re.sub(r"[^a-z0-9]", "", code.lower()) not in d_norm:
        q.append(f'"{code}" {designation}'.strip())
    if ref and _reference_utile(ref):
        q.append(f'"{ref}" {designation}'.strip())
    site = _site_marque(marque)
    if site:
        q.append(f"{designation} site:{site}")
    if designation and marque:
        q.append(f"{designation} {marque}")
    elif designation:
        q.append(designation)
    return list(dict.fromkeys(x.strip() for x in q if x.strip()))[:2]



def score_url_candidat(url: str, ref: str, designation: str, marque: str) -> int:
    """Qualité intrinsèque de l'URL (rare, fiable, fiche produit…).
    La correspondance avec le produit est notée séparément."""
    u = (url or "").lower()
    if any(b in u for b in BAD_DOMAINS):
        return -50
    s = 0
    if URL_RECHERCHE.search(u):
        s -= 8
    if re.search(r"\.(pdf|docx?|xlsx?|zip|mp4|mp3)(\?|$)", u):
        s -= 30
    if any(g in u for g in GOOD_DOMAINS):
        s += 4
    site = _site_marque(marque)
    if site and site in u:
        s += 12
    if re.search(r"\.(ca|co\.uk|com\.au|us|in|de|es|it)(/|$)", u):
        s -= 4
    if re.search(r"/(p|dp|produit|product|article|ref|fiche|shop|boutique)[/-]", u):
        s += 2
    if "etsy." in u or "ebay." in u or "leboncoin" in u:
        s -= 4
    # Le code modèle dans l'URL est un indice très fort.
    u_n = re.sub(r"[^a-z0-9]", "", u)
    for m in mots_cles(designation, mini=4):
        if _jeton_code(m):
            s += 8 if re.sub(r"[^a-z0-9]", "", m) in u_n else -2
    return s



# Adjectifs / matières / mentions commerciales : utiles pour comprendre la
# phrase, inutiles pour PROUVER qu'une image est le bon produit.
MOTS_GENERIQUES = {
    "musical", "musique", "musicale", "sonore", "sonores", "bebe", "enfants",
    "enfant", "bois", "plastique", "metal", "coloris", "couleur", "rose",
    "bleu", "vert", "rouge", "jaune", "blanc", "blanche", "noir", "noire",
    "grand", "grande", "petit", "petite", "nouveau", "nouvelle", "original",
    "joue", "jouet", "jouets", "lot", "set", "pack", "ans", "mois", "taille",
    "modele", "qualite", "premium", "confort", "design", "pratique",
    "multifonction", "electrique", "rechargeable", "sans", "avec", "pour",
    "enfant", "kids", "kid", "toy", "toys", "baby", "new",
    "pro", "max", "ultra", "plus", "mini", "air", "lite", "gaming", "game",
    "gen", "generation", "edition", "version", "modele", "model",
}


def _mots_produit(designation: str, marque: str = "") -> list[str]:
    """Mots vraiment distinctifs (sans « lot », « bois », dimensions…)."""
    return [m for m in mots_cles(designation, marque, mini=4)
            if m not in STOPWORDS and len(m) > 3][:8]


def _mots_forts(designation: str, marque: str = "") -> list[str]:
    """Mots qui identifient le produit (hochet, castagnette…), pas l'adjectif."""
    return [m for m in _mots_produit(designation, marque)
            if _racine(m) not in MOTS_GENERIQUES and m not in MOTS_GENERIQUES]


def _racine(mot: str) -> str:
    """Radical français simple : hochets→hochet, chevaux→cheval, poupées→poupée."""
    m = sans_accents(str(mot or "")).lower()
    if len(m) > 5 and m.endswith("eaux"):
        return m[:-1]                    # eaux → eau
    if len(m) > 4 and m.endswith("aux"):
        return m[:-3] + "al"             # chevaux → cheval
    if len(m) > 4 and m.endswith("ies"):
        return m[:-3] + "y"              # poupées? non ; series → sery (rare)
    if len(m) > 4 and m[-1] in "sx":
        return m[:-1]                    # hochets → hochet, jouets → jouet
    return m


def _racines_correspondantes(racines: set[str], mot: str) -> set[str]:
    """Racines de la zone qui correspondent (exactement ou flou) à un mot.

    Mots courts : correspondance EXACTE. Sinon « lave » (lave-linge) serait
    retrouvé dans « slave », et « marc » dans « marché ».
    Mots longs : tolérance aux fautes, mais la 1re lettre doit être la même
    (« castagnette/castagnetes » oui, « câble/table » non)."""
    r = _racine(mot)
    trouvees = {z for z in racines if z == r}
    if trouvees or len(r) < 5:
        return trouvees
    for z in racines:
        if not z or z[0] != r[0]:
            continue
        if abs(len(z) - len(r)) > max(3, len(r) // 2):
            continue
        if difflib.SequenceMatcher(None, r, z).ratio() >= 0.86:
            trouvees.add(z)
    return trouvees


def _contient_mot(racines: set[str], mot: str) -> bool:
    """Correspondance exacte OU floue (difflib) : « castagnette/castagnetes »,
    « trotinette/trottinette »… sans accepter « table » pour « câble »."""
    return bool(_racines_correspondantes(racines, mot))


def _compte_mots(mots: list[str], racines: set[str]) -> int:
    """Nombre de mots DISTINCTS du produit retrouvés (synonymes/fautes inclus).
    On compte les racines de la zone, pas les mots de la requête : « hochet »
    et son synonyme « castagnette » ne doivent pas valoir 2 sur un seul mot."""
    trouvees: set[str] = set()
    for m in mots:
        for v in _variantes(m):
            trouvees |= _racines_correspondantes(racines, v)
    return len(trouvees)


SITES_GENERIQUES = re.compile(
    r"^(?:www\s*\.?\s*)?(?:amazon|fnac|darty|boulanger|cdiscount|auchan|"
    r"carrefour|cultura|leroy\s*merlin|castorama|but|conforama|ikea|decathlon|"
    r"oxybul|king\s*jouet|la\s*grande\s*recr[ée]|eveil\s*et\s*jeux|vertbaudet|"
    r"rueducommerce|ldlc|materiel\s*net|google|bing|duckduckgo|ebay|etsy|"
    r"rakuten|walmart|aliexpress|alibaba|temu|shein|accueil|home|boutique|"
    r"produits?|recherche|r[ée]sultats?|site officiel|bienvenue)"
    r"(?:\s*[.\-–—|:]\s*[a-z]{2,3}(?:\.[a-z]{2})?)?$", re.I)


def _titre_generique(t: str) -> bool:
    """« Amazon.fr », « Accueil », « Résultats de recherche » ≠ un produit."""
    s = sans_accents(str(t or "")).strip().lower().strip(" -–—|:.")
    if len(re.sub(r"[^a-z0-9]", "", s)) < 6:
        return True
    if SITES_GENERIQUES.fullmatch(s):
        return True
    if re.fullmatch(r"(?:page d accueil|resultats? de recherche|"
                    r"meilleures ventes|tous nos produits)", s):
        return True
    # Petites annonces / places de marché : le titre décrit le site, pas le
    # produit (« Annonces - Vente Achat Location - Ouedkniss.com - Algérie »).
    if re.search(r"\b(?:annonces?|petites annonces|vente achat location|"
                 r"classifieds?|marketplace|kleinanzeigen)\b", s):
        return True
    return False


# Pages de vérification / anti-robot (Cloudflare, DataDome, Magazine Luiza…) :
# ce ne sont jamais des fiches produit, même si l'URL contient le bon code.
MOTIFS_DEFI = re.compile(
    r"parece que voce acessou|verificacao rapida|acesso negado|"
    r"verify(?:ing)? (?:that )?(?:you are )?(?:a )?human|unusual traffic|"
    r"checking your browser|just a moment|enable javascript|"
    r"please enable cookies|access denied|are you a robot|"
    r"captcha|cloudflare|ddos protection|request unsuccessful|"
    r"pardon our interruption|um momento|"
    r"notre site est momentanement indisponible|"
    r"acces temporairement bloque|verification de securite", re.I)


def _page_defi(t: str) -> bool:
    """Vrai si le titre est une page de vérification / blocage anti-bot."""
    return bool(MOTIFS_DEFI.search(sans_accents(str(t or "")).lower()))


# Manuels, notices, fiches PDF : utiles en texte, jamais une fiche produit.
MOTIFS_NOTICE = re.compile(
    r"manualslib|manua\.ls|notices?-express|mode-d-emploi|manuelnotice|"
    r"user ?manual|instruction manual|owner s manual|information for use|"
    r"mode d emploi|notice d utilisation|manuel d utilisation|"
    r"\bnotice\b|notice de montage|fiche technique pdf|datasheet|\.pdf(?:$|[?#])", re.I)


def _page_notice(titre: str, url: str = "") -> bool:
    """Vrai si la page est un manuel / une notice, pas une fiche produit."""
    return bool(MOTIFS_NOTICE.search(
        sans_accents(f"{titre or ''} {url or ''}").lower()))


# Pages éditoriales (blog, magazine, culture) et pages CMS Shopify : jamais
# une fiche produit, même si le titre contient le nom du produit.
MOTIFS_EDITO_URL = re.compile(
    r"/(?:blog|magazine|culture|traditions?|actualites?|actu|news|dossiers?|"
    r"conseils?|guide-d-achat|articles?|chroniques?|tests?|essais?|avis|"
    r"comparatifs?|pages)(?:[-/]|$)", re.I)

# Hôtes éditoriaux : blog., news., actu. ne sont jamais des fiches produit.
MOTIFS_EDITO_HOTE = re.compile(
    r"^(?:www\.)?(?:blog|news|actu|magazine|culture|journal)\.",
    re.I)

# Titres de boutique / rayon (« Boutique Roborock - Acheter des robots… »).
MOTIFS_BOUTIQUE_TITRE = re.compile(
    r"\b(?:boutique(?: officielle)?|shop|store|acheter des|vente en ligne|"
    r"bienvenue (?:chez|sur))\b", re.I)


def _page_edito(url: str) -> bool:
    u = (url or "").lower()
    if MOTIFS_EDITO_URL.search(u):
        return True
    hote = urlparse(u).netloc
    return bool(MOTIFS_EDITO_HOTE.match(hote))


def _titre_boutique(t: str) -> bool:
    return bool(MOTIFS_BOUTIQUE_TITRE.search(
        sans_accents(str(t or "")).lower()))


MOTIFS_ACTUS = re.compile(
    r"\b(?:au format|le nouveau|la nouvelle|nouveau televiseur|"
    r"nouvelle generation|presente|annonce|devoile|test du|test complet|"
    r"notre avis|avis et test|comparatif|guide d achat|bons plans|"
    r"black friday|meilleur prix|actualite|actus|insolite|"
    r"a l occasion de|s edit|se dote|debarque|"
    # Presse / tests anglophones (ex. newsroom Apple).
    r"newsroom|unveils?|unveiled|announces?|announced|first look|"
    r"hands[- ]on|review|preview)\b", re.I)


def _titre_actu(t: str) -> bool:
    """Article de presse / test : utile pour s'informer, pas pour une fiche."""
    s = sans_accents(str(t or "")).lower()
    return bool(MOTIFS_ACTUS.search(s))


URL_FICHE = re.compile(
    r"/(?:dp|gp/product|p|product|products|produit|produits|article|ref|"
    r"fiche|shop|boutique|item)/[^/]+", re.I)


def _url_fiche_probable(url: str) -> bool:
    """URL qui ressemble à une fiche produit (et non à un rayon / une liste)."""
    u = (url or "").lower()
    if not u or URL_RECHERCHE.search(u):
        return False
    return bool(URL_FICHE.search(u))



def _pertinence_resultat(r: dict, ref: str, designation: str,
                         marque: str) -> int:
    """Note un résultat de recherche : URL + titre + extrait.
    Une référence numérique seule (ex. « 4271 ») ne suffit PAS : sinon on
    tombe sur des vannes Parker ou des datasheets sans rapport."""
    u = r.get("href") or ""
    if not u:
        return -50
    zone = sans_accents(f"{u} {r.get('title') or ''} {r.get('body') or ''}").lower()
    zone_n = re.sub(r"[^a-z0-9]", "", zone)
    zone_racines = {_racine(m) for m in mots_cles(zone, mini=3)}
    mots = _mots_produit(designation, marque)
    mots_forts = _mots_forts(designation, marque)
    n = _compte_mots(mots, zone_racines)
    n_forts = _compte_mots(mots_forts, zone_racines) if mots_forts else 0
    s = score_url_candidat(u, ref, designation, marque)
    fiable = any(g in u for g in GOOD_DOMAINS)
    s += 3 * n + 3 * n_forts + (2 if n >= 2 else 0) + (2 if n >= 3 else 0)
    if mots_forts and not n_forts:
        s -= 3               # seul un mot générique (« musical », « enfant ») matche
    # Code modèle : présent = résultat très probable ; absent = simple voisin.
    for m in mots_cles(designation, marque, mini=4):
        if _jeton_code(m):
            s += 8 if re.sub(r"[^a-z0-9]", "", m) in zone_n else -2

    ref_n = re.sub(r"[^a-z0-9]", "", (ref or "").lower())
    ref_trouvee = bool(ref_n) and _reference_utile(ref) and ref_n in re.sub(
        r"[^a-z0-9]", "", zone)
    ref_forte = _reference_discriminante(ref)
    if ref_trouvee:
        if ref_forte:
            s += 8               # ASP60.MM / BHYCDR : référence très discriminante
        elif n >= 2:
            s += 5               # réf. numérique + 2 mots = solide
        else:
            s -= 4               # simple coïncidence numérique (« 1124 »)
    if mots and n == 0 and not (ref_trouvee and ref_forte):
        s -= 12                  # aucun mot du produit → hors sujet
    elif n == 1 and not fiable:
        s -= 4                   # un seul mot générique (« roue »…) → douteux
    if _titre_generique(r.get("title")):
        s -= 10                  # « Amazon.fr », « Accueil »… pas un produit
    if _page_defi(r.get("title")):
        s -= 40                  # page de vérification anti-robot
    if _titre_actu(r.get("title")):
        s -= 12                  # article d'actualité / test, pas une fiche
    return s


def _classer_resultats(resultats: list[dict], ref, designation, marque):
    vus, classes = set(), []
    for r in resultats:
        u = (r.get("href") or "").strip()
        if not u or u in vus:
            continue
        vus.add(u)
        classes.append((_pertinence_resultat(r, ref, designation, marque), r))
    classes.sort(key=lambda x: -x[0])
    return classes


def _requete_rapide(query: str, n: int = 8) -> list[dict]:
    """Bing + DuckDuckGo HTML EN PARALLÈLE (0,3-1 s au lieu de 3-4 s)."""
    cle = f"rf|{query}|{n}"
    with _verrou_cle(cle):
        deja = cache_get(cle)
        if deja is not None:
            return deja
        moteurs = []
        if _moteur_dispo("bing"):
            moteurs.append(_bing_texte)
        if _moteur_dispo("ddg"):
            moteurs.append(_ddg_html)
        out: list[dict] = []
        if moteurs:
            futs = [_TEXT_POOL.submit(m, query, n) for m in moteurs]
            try:
                for f in as_completed(futs, timeout=7.0):
                    try:
                        out += f.result() or []
                    except Exception:
                        continue
            except FuturesTimeout:
                pass
            finally:
                for f in futs:
                    f.cancel()
        # Les deux moteurs ont répondu « 0 » : un petit réessai peut sauver.
        if not out and moteurs and all(
                _moteur_dispo("bing" if m is _bing_texte else "ddg")
                for m in moteurs):
            time.sleep(0.25)
            for moteur in moteurs:
                try:
                    out += moteur(query, n) or []
                except Exception:
                    pass
        vus, propres = set(), []
        for r in out:
            u = r.get("href") or ""
            if u and u not in vus:
                vus.add(u)
                propres.append(r)
        if propres:
            cache_put(cle, propres)
        return propres


def _requete_ddgs(query: str, n: int = 8) -> list[dict]:
    """ddgs : plus lent (2-4 s) mais souvent le seul à trouver les niches."""
    cle = f"rd|{query}|{n}"
    with _verrou_cle(cle):
        deja = cache_get(cle)
        if deja is not None:
            return deja
        if not _HAS_DDG or not _moteur_dispo("ddgs"):
            return []
        try:
            fut = _DDGS_POOL.submit(_ddgs_brut, query, n)
            out = fut.result(timeout=9.0) or []
        except Exception:
            out = []
        vus, propres = set(), []
        for r in out:
            u = r.get("href") or r.get("url") or ""
            if u and u not in vus:
                vus.add(u)
                propres.append({"title": r.get("title") or "", "href": u,
                                "body": r.get("body") or "", "_ddgs": True})
        if propres:
            cache_put(cle, propres)
        return propres


def _ddgs_brut(query: str, n: int = 8) -> list[dict]:
    try:
        with _SEM_DDGS:
            out = DDGS().text(query, max_results=n) or []
        (_moteur_ok if out else _moteur_ko)("ddgs")
        return out
    except Exception:
        _moteur_ko("ddgs")
        return []


def trouver_urls(ref, designation, marque, maxi=None) -> list[dict]:
    """Recherche « course » : tous les moteurs démarrent en même temps.

    • Bing + DDG HTML (≈0,5 s) et ddgs (≈3 s) tournent EN PARALLÈLE.
    • Dès qu'un résultat vraiment pertinent arrive → on rend la main.
    • Budget total plafonné à 4,5 s, quel que soit le nombre de moteurs.
    """
    maxi = maxi or CONFIG.max_pages
    requetes = requetes_produit(ref, designation, marque)
    if not requetes:
        return []

    futs = []
    for i, q in enumerate(requetes):
        futs.append(_SEARCH_POOL.submit(_requete_rapide, q, 8))
        if i == 0:                     # une seule requête ddgs (la plus précise)
            futs.append(_DDGS_POOL.submit(_requete_ddgs, q, 8))

    tous: list[dict] = []
    classes: list[tuple[int, dict]] = []
    try:
        for f in as_completed(futs, timeout=8.0):
            try:
                tous += f.result() or []
            except Exception:
                continue
            classes = _classer_resultats(tous, ref, designation, marque)
            if classes and classes[0][0] >= 6:
                return [r for sc, r in classes if sc >= 3][:maxi] or [
                    classes[0][1]
                ]
    except FuturesTimeout:
        pass
    finally:
        for f in futs:
            f.cancel()

    classes = _classer_resultats(tous, ref, designation, marque)
    retenus = [r for sc, r in classes if sc >= 3][:maxi]
    if retenus:
        return retenus
    # Rien d'assez pertinent : mieux vaut une image générique qu'un
    # mauvais produit (ex. « baskets » interprété comme « buckets »).
    return [classes[0][1]] if classes and classes[0][0] >= 2 else []


# ======================================================================
#  Extraction d'une page
# ======================================================================
def _walk_jsonld(node, produits: list, profondeur: int = 0):
    if profondeur > 8:
        return
    if isinstance(node, dict):
        t = node.get("@type")
        types = t if isinstance(t, list) else [t]
        if any(x and "Product" in str(x) for x in types):
            produits.append(node)
        for v in node.values():
            _walk_jsonld(v, produits, profondeur + 1)
    elif isinstance(node, list):
        for v in node:
            _walk_jsonld(v, produits, profondeur + 1)


def _urls_images(valeur) -> list[str]:
    out = []
    if isinstance(valeur, str):
        if valeur.startswith(("http://", "https://", "//", "/")):
            out.append(valeur)
    elif isinstance(valeur, list):
        for v in valeur:
            out.extend(_urls_images(v))
    elif isinstance(valeur, dict):
        for k in ("url", "contentUrl", "thumbnailUrl", "image", "src", "@id"):
            if k in valeur:
                out.extend(_urls_images(valeur[k]))
    return out


def _nom_valeur(v) -> str:
    if isinstance(v, str):
        return v.strip()
    if isinstance(v, dict):
        return str(v.get("name") or v.get("brand") or "").strip()
    if isinstance(v, list) and v:
        return _nom_valeur(v[0])
    return ""


def _dispo_lisible(v) -> str:
    s = str(v or "").lower()
    if not s:
        return ""
    if "instock" in s:
        return "En stock"
    if "outofstock" in s or "soldout" in s:
        return "Rupture de stock"
    if "preorder" in s:
        return "Preorder"
    if "backorder" in s:
        return "Restock"
    if "limited" in s:
        return "Limited availability"
    return nettoie_texte(v, 40)


def _parse_jsonld(soup) -> dict:
    produits = []
    for script in soup.find_all("script", attrs={"type": re.compile(r"ld\+json", re.I)}):
        brut = (script.string or script.get_text() or "").strip()
        if not brut:
            continue
        for essai in (brut, brut.replace("&quot;", '"')):
            try:
                _walk_jsonld(json.loads(essai), produits)
                break
            except Exception:
                continue
    info = {"titre": "", "marque": "", "description": "", "images": [],
            "prix": None, "devise": "", "dispo": "", "sku": "", "gtin": "",
            "specs": [], "url": ""}
    for p in produits:
        if not info["titre"]:
            info["titre"] = nettoie_texte(_nom_valeur(p.get("name")))
        if not info["marque"]:
            info["marque"] = nettoie_texte(_nom_valeur(p.get("brand")))
        if not info["description"]:
            info["description"] = nettoie_texte(p.get("description"))
        info["images"].extend(_urls_images(p.get("image")))
        for k in ("sku", "mpn", "productID"):
            if not info["sku"] and p.get(k):
                info["sku"] = nettoie_texte(p.get(k), 80)
        for k in ("gtin13", "gtin12", "gtin8", "gtin", "ean"):
            if not info["gtin"] and p.get(k):
                info["gtin"] = nettoie_texte(p.get(k), 30)
        if not info["url"] and p.get("url"):
            info["url"] = str(p.get("url"))
        offres = p.get("offers") or p.get("offer") or {}
        if isinstance(offres, list):
            offres = next((o for o in offres if isinstance(o, dict)), {})
        if isinstance(offres, dict):
            if not info["prix"]:
                info["prix"] = _nettoie_prix(offres.get("price") or offres.get("lowPrice"))
            if not info["devise"]:
                info["devise"] = _devise(offres.get("priceCurrency"), "")
            if not info["dispo"]:
                info["dispo"] = _dispo_lisible(offres.get("availability"))
            if not info["url"] and offres.get("url"):
                info["url"] = str(offres.get("url"))
        for prop in p.get("additionalProperty") or []:
            if isinstance(prop, dict):
                nom = nettoie_texte(prop.get("name"), 60)
                val = nettoie_texte(prop.get("value"), 120)
                if nom and val:
                    info["specs"].append((nom, val))
        for var in p.get("hasVariant") or []:
            if isinstance(var, dict):
                info["images"].extend(_urls_images(var.get("image")))
                vo = var.get("offers") or {}
                if isinstance(vo, dict):
                    if not info["prix"]:
                        info["prix"] = _nettoie_prix(vo.get("price"))
                    if not info["devise"]:
                        info["devise"] = _devise(vo.get("priceCurrency"), "")
    return info


def _meta(soup, *noms):
    for nom in noms:
        tag = soup.find("meta", attrs={"property": nom}) or \
              soup.find("meta", attrs={"name": nom}) or \
              soup.find("meta", attrs={"itemprop": nom})
        if tag and tag.get("content"):
            return str(tag.get("content")).strip()
    return ""


def _parse_og(soup) -> dict:
    images = []
    for tag in soup.find_all("meta", attrs={"property": re.compile(
            r"^og:image(?::(?:url|secure_url))?$", re.I)}):
        if tag.get("content"):
            images.append(tag["content"])
    for tag in soup.find_all("meta", attrs={"name": re.compile(
            r"^twitter:image(?::src)?$", re.I)}):
        if tag.get("content"):
            images.append(tag["content"])
    for tag in soup.find_all("link", attrs={"rel": re.compile(r"image_src", re.I)}):
        if tag.get("href"):
            images.append(tag["href"])
    return {
        "titre": _meta(soup, "og:title", "twitter:title"),
        "description": _meta(soup, "og:description", "twitter:description", "description"),
        "images": images,
        "prix": _nettoie_prix(_meta(soup, "product:price:amount", "og:price:amount")),
        "devise": _devise(_meta(soup, "product:price:currency", "og:price:currency"), ""),
        "dispo": _dispo_lisible(_meta(soup, "product:availability", "og:availability")),
        "marque": _meta(soup, "product:brand", "og:brand"),
        "url": _meta(soup, "og:url"),
    }


def _attrs_srcset(valeur: str) -> list[tuple[str, int]]:
    out = []
    for morceau in (valeur or "").split(","):
        parties = morceau.strip().split()
        if not parties:
            continue
        u, poids = parties[0], 0
        for p in parties[1:]:
            m = re.fullmatch(r"(\d+)w", p)
            if m:
                poids = int(m.group(1))
            elif re.fullmatch(r"\d+(?:\.\d+)?x", p):
                poids = int(float(p[:-1]) * 300)
        out.append((u, poids))
    return out


def _contexte_gallery(tag) -> bool:
    noeud = tag
    for _ in range(5):
        if noeud is None:
            break
        classes = " ".join(noeud.get("class") or []) + " " + str(noeud.get("id") or "")
        if re.search(r"gallery|galerie|product|produit|zoom|swiper|carousel|"
                     r"slider|media|image[-_]?list|photos?", classes, re.I):
            return True
        noeud = noeud.parent
    return False


def _contexte_image(tag) -> tuple[bool, bool]:
    """(zone principale du produit, zone « produits associés »).
    Les images de produits recommandés ne doivent PAS polluer la galerie."""
    principal = related = False
    noeud = tag
    for profondeur in range(7):
        if noeud is None:
            break
        classes = " ".join(noeud.get("class") or []) + " " + str(noeud.get("id") or "")
        if re.search(r"related|crosssell|cross-sell|upsell|recommend|similar|"
                     r"product[-_]list|products[-_]list|product[-_]miniature|"
                     r"product[-_]card|item[-_]product|card[-_]product|"
                     r"suggestion|accessoire|vous[-_]aimerez|also[-_]bought",
                     classes, re.I):
            related = True
        # La classe de l'<img> lui-même (« product-image ») ne prouve pas
        # qu'on est dans la galerie principale : seul un conteneur compte.
        if profondeur and re.search(r"product[-_]images?\b|main[-_]image|imageblock|"
                     r"image[-_]block|media[-_]gallery|photoswipe|"
                     r"product[-_]media|product[-_]gallery|"
                     r"images?[-_]?(?:wrapper|container)|"
                     r"main[-_]?(?:picture|pic|photo|visual|media|gallery)|"
                     r"product[-_]?(?:pictures?|pics?|photos?|gallery|visual)|"
                     r"product[-_]picture[-_]main|darty_product_picture|"
                     r"hero[-_]?(?:image|picture|media)|"
                     r"primary[-_]?(?:image|picture)|"
                     r"image[-_]?viewer|photo[-_]?viewer|zoom[-_]?(?:container|image)",
                     classes, re.I):
            principal = True
        noeud = noeud.parent
    return principal, related


def _collecte_images(soup, html: str, base: str) -> list[dict]:
    candidats: list[dict] = []

    def ajouter(url, source, **extra):
        if not url:
            return
        u = html_lib.unescape(str(url)).strip().strip("\"'").replace("\\/", "/")
        if not u or u.startswith(("data:", "blob:", "javascript:")):
            return
        if u.startswith("//"):
            u = "https:" + u
        u = urljoin(base, u)
        if not u.startswith(("http://", "https://")):
            return
        c = {"url": u, "source": source}
        c.update(extra)
        candidats.append(c)

    for img in soup.find_all("img"):
        alt = img.get("alt") or ""
        try:
            w = int(img.get("width") or 0)
            h = int(img.get("height") or 0)
        except (TypeError, ValueError):
            w = h = 0
        principal, related = _contexte_image(img)
        if related and not principal:
            continue
        ctx = principal or _contexte_gallery(img)
        for attr in ATTRS_IMAGE:
            val = img.get(attr)
            if not val:
                continue
            if attr == "data-a-dynamic-image":
                try:
                    for u, dims in json.loads(val).items():
                        ajouter(u, "dom", alt=alt, galerie=True, principal=principal,
                                w=int(dims[0]) if dims else 0,
                                h=int(dims[1]) if dims else 0)
                except Exception:
                    pass
            elif "{" in val:
                for m in re.finditer(
                        r'https?:[^"\'\\\s]+?\.(?:jpe?g|png|webp|avif)', val, re.I):
                    ajouter(m.group(0), "dom", alt=alt, galerie=ctx, principal=principal, w=w, h=h)
            else:
                ajouter(val, "dom", alt=alt, galerie=ctx, principal=principal, w=w, h=h)
        for attr in ("srcset", "data-srcset"):
            for u, poids in _attrs_srcset(img.get(attr) or ""):
                ajouter(u, "dom", alt=alt, galerie=ctx, principal=principal, w=poids, h=0)

    for src in soup.find_all("source"):
        for attr in ("srcset", "data-srcset"):
            principal, _related = _contexte_image(src)
            for u, poids in _attrs_srcset(src.get(attr) or ""):
                ajouter(u, "dom", galerie=_contexte_gallery(src),
                        principal=principal, w=poids, h=0)

    for a in soup.find_all("a", href=True)[:800]:
        href = a["href"]
        if re.search(r"\.(jpe?g|png|webp|avif)(\?|$)", href, re.I):
            classes = " ".join(a.get("class") or [])
            if _contexte_gallery(a) or re.search(r"gallery|galerie|zoom|photo|image",
                                                 classes, re.I):
                ajouter(href, "dom", galerie=True, alt=a.get("title") or "")

    ld = _parse_jsonld(soup)
    og = _parse_og(soup)
    for u in og["images"]:
        ajouter(u, "og")
    for u in ld["images"]:
        ajouter(u, "jsonld")

    js = html.replace("\\/", "/")
    if len(js) < 5_000_000:
        motif = re.compile(
            r'"(?:image|imageUrl|image_url|imageURL|largeImage|large_image|'
            r'zoomImage|zoom_image|originalImage|original_image|fullImage|'
            r'full_image|src|url|contentUrl)"\s*:\s*"'
            r'(https?://[^"]+?\.(?:jpe?g|png|webp|avif)(?:\?[^"]*)?)"', re.I)
        for m in motif.finditer(js):
            source = "json" if re.search(
                r"image|zoom|large|original|full",
                m.group(0).split(":", 1)[0], re.I) else "js"
            ajouter(m.group(1), source)
    return candidats, ld, og


def _cle_image(url: str) -> str:
    """Clé de dédoublonnage : les variantes de taille d'une même photo
    (Amazon _AC_SX679_, Shopify _1024x1024, WooCommerce -300x300,
    PrestaShop -large_default…) = 1 seule image."""
    p = urlparse(url)
    host = p.netloc.lower().replace("www.", "")
    chemin = unquote(p.path)
    # CDN à extension dans la requête : image.darty.com/darty?source=/.../1.jpg
    if not re.search(r"\.(?:jpe?g|png|webp|avif|gif)$", chemin, re.I):
        m = re.search(r"(?:^|&)(?:source|src|url|file|image|img)="
                      r"([^&]+\.(?:jpe?g|png|webp|avif|gif))", p.query, re.I)
        if m:
            chemin = unquote(m.group(1))
    # PrestaShop : /123-large_default/photo.jpg et /123-home_default/…
    chemin = re.sub(r"/(\d+)-(?:[a-z0-9]+_)*default/", r"/\1/", chemin, flags=re.I)
    # Amazon : .../images/I/61SHbVZTbKL._AC_SX679_.jpg → l'identifiant suffit
    if "media-amazon.com" in host:
        m = re.search(r"/images/I/([A-Za-z0-9_-]+)", chemin)
        if m:
            return f"{host}|{m.group(1)}"
        return f"{host}|{chemin.lower()}"
    # Miniatures servies par un script (/image.php?id=123) : l'id fait partie
    # de l'identité, sinon toutes les photos du site seraient fusionnées.
    if re.search(r"/(?:image|img|photo|thumbnail|media)\.(?:php|ashx|jsp|aspx)$",
                 chemin, re.I):
        m = re.search(r"(?:^|&)(?:id|image|img|photo|pid)=([^&]+)", p.query, re.I)
        if m:
            return f"{host}|{chemin.lower()}|{m.group(1)}"
    nom = chemin.lower().rsplit("/", 1)[-1]
    nom = re.sub(r"\._[a-z0-9_,]+_?\.(jpe?g|png|webp|avif)$", r".\1", nom)
    nom = re.sub(r"(?:[_.-]\d{2,4}x\d{2,4})(?=\.[a-z]+$)", "", nom)
    nom = re.sub(r"@\d+(?:\.\d+)?x(?=\.[a-z]+$)", "", nom)
    nom = re.sub(r"__CR\d+,\d+,\d+,\d+[^.]*", "", nom)
    nom = re.sub(r"(?:[_-](?:small|medium|large|grand|thumb|thumbnail|zoom|"
                 r"scaled|rotated))(?=\.[a-z]+$)", "", nom)
    nom = re.sub(r"-e\d{10,}(?=\.[a-z]+$)", "", nom)   # WordPress -e1234567890
    nom = re.sub(r"\.(jpe?g|png|webp|avif)$", "", nom)
    return f"{host}|{nom}"


def _taille_url(url: str) -> int:
    """Estime la plus PETITE dimension annoncée dans l'URL (0 = inconnue).
    « -1024x768 », « _AC_SX679_ », « ?w=1200 »… servent à écarter les
    vignettes 50×50 et à garder la meilleure variante d'une même photo."""
    u = url or ""
    tailles = []
    for m in re.finditer(r"(?:[_.\-/])(\d{2,4})x(\d{2,4})(?:[_.\-/]|$)", u):
        tailles.append(min(int(m.group(1)), int(m.group(2))))
    # Amazon : _AC_SX679_ (pas de séparateur entre SX et 679), _AC_SR100,100_.
    for m in re.finditer(r"(?:sx|sy|sw|sh|sr|sf|sl|su|ss|ul|uy|ux)"
                         r"[=_]?(\d{2,4})(?:,(\d{2,4}))?", u, re.I):
        tailles.append(int(m.group(1)))
        if m.group(2):
            tailles.append(int(m.group(2)))
    for m in re.finditer(r"(?:w|width|h|height|size)[=_/]"
                         r"(\d{2,4})(?!\d)", u, re.I):
        tailles.append(int(m.group(1)))
    return min(tailles) if tailles else 0


def _dimension_min(c: dict) -> int:
    """Plus petite dimension connue (déclarée ou déduite de l'URL)."""
    try:
        w = int(c.get("w") or 0)
        h = int(c.get("h") or 0)
    except (TypeError, ValueError):
        w = h = 0
    if w and h:
        return min(w, h)
    if w or h:                 # srcset ne donne souvent que la largeur
        return max(w, h)
    est = _taille_url(c.get("url") or "")
    return est


def _variante_preferee(a: dict, b: dict) -> dict:
    """Même photo en plusieurs tailles : on garde la plus grande définition."""
    da, db = _dimension_min(a), _dimension_min(b)
    if da != db:
        return a if da > db else b
    return a if (a.get("score") or 0) >= (b.get("score") or 0) else b


def _image_plausible(url: str, source: str) -> bool:
    u = url.lower()
    if MOTIFS_IMAGE_INTERDITE.search(u):
        return False
    if re.search(r"(?:^|[?&])(?:w|width|h|height)=([1-9]\d?)(?:&|$)", u):
        return False
    # Miniature annoncée dans la requête (Bose : io=width:75,height:85).
    for m in re.finditer(r"(?:^|[?&,;:=])(?:io=)?(?:w|width|h|height)[=:](\d{1,4})",
                         u):
        if int(m.group(1)) < 200:
            return False
    if source in ("jsonld", "og"):
        return True
    if u.split("?")[0].endswith(EXT_IMAGE):
        return True
    # CDN qui met l'extension dans la requête :
    # image.darty.com/darty?type=image&source=/market/.../photo.jpg
    return bool(re.search(r"\.(?:jpe?g|png|webp|avif|gif)(?:[?&#=]|$)", u))


def _image_logo_site(url: str, page_url: str) -> bool:
    """Vrai pour le logo de la boutique (« ElectroExpert.ma.png »).

    Certaines fiches n'ont qu'un OpenGraph égal au logo du site : sans ce
    contrôle, le logo passait pour la photo du produit.
    """
    p, b = urlparse(url or ""), urlparse(page_url or "")
    if not p.netloc or not b.netloc:
        return False
    nom = unquote(p.path).rsplit("/", 1)[-1].lower()
    nom = re.sub(r"\.(?:jpe?g|png|webp|avif|gif)$", "", nom)
    if re.search(r"(?:^|[-_.])(?:logo|logotype)(?:[-_.]|$)", nom):
        return True
    if not nom or p.netloc.lower().removeprefix("www.") != \
            b.netloc.lower().removeprefix("www."):
        return False
    nom_n = re.sub(r"[^a-z0-9]", "", nom)
    hote_n = re.sub(r"[^a-z0-9]", "",
                    b.netloc.lower().removeprefix("www.").split(":")[0])
    if not nom_n or not hote_n:
        return False
    # « electroexpert.ma » → « electroexpertma » : le fichier ne fait que
    # répéter le nom de la boutique.
    return nom_n == hote_n or nom_n == hote_n.split(".")[0]


def _score_image(c: dict, ref: str, designation: str, marque: str) -> float:
    u = c["url"].lower()
    source = c.get("source", "dom")
    s = {"jsonld": 8, "og": 6, "zoom": 5, "json": 3, "js": 1, "dom": 1}.get(source, 0)
    if c.get("galerie"):
        s += 3
    if c.get("principal"):
        s += 4
    w, h = int(c.get("w") or 0), int(c.get("h") or 0)
    dim = _dimension_min(c)          # déclarée (w/h) ou annoncée dans l'URL
    if dim:
        if dim >= 600:
            s += 4
        elif dim >= 350:
            s += 2
        elif dim < 120:
            s -= 12
        elif dim < 180 and not c.get("principal"):
            s -= 8
    if w and h and h and w / h > 4.5:
        s -= 2
    if any(g in u for g in GOOD_DOMAINS):
        s += 2
    alt = sans_accents(c.get("alt") or "").lower()
    mots = mots_cles(designation, marque, mini=4)[:8]
    commun = 0
    for m in mots:
        if any(v in u or v in alt for v in _variantes(m)):
            s += 1
            commun += 1
    c["_commun"] = commun
    # Une image dont l'URL/le texte contient le code modèle (OLED65C3, VG27AQ)
    # est presque toujours la bonne ; les autres sont des variantes/voisins.
    zone_n = re.sub(r"[^a-z0-9]", "", f"{u} {alt}")
    for m in mots_cles(designation, marque, mini=4):
        if _jeton_code(m):
            s += 6 if re.sub(r"[^a-z0-9]", "", m) in zone_n else -2
    if source in ("dom", "json", "js") and mots and not commun and not c.get("principal"):
        s -= 8          # image sans aucun rapport (recommandations, pubs)
    # Bandeaux marketing / promos de site : jamais la photo d'un produit.
    if re.search(r"darty-et-vous|/sites/[^/]+/files/|/banners?/|/pub/|"
                 r"publicite|teaser|economies|promo[-_]?banner", u):
        s -= 12
    if ref and _reference_utile(ref) and ref.lower().replace(" ", "") in (u + alt).replace(" ", ""):
        s += 5
    if MOTIFS_IMAGE_INTERDITE.search(alt):
        s -= 10
    if "thumbnail" in u or "thumb" in u:
        s -= 1
    # Vignettes de produits associés : jamais l'image principale.
    if not c.get("principal") and source not in ("jsonld", "og") and re.search(
            r"related|similar|recommend|crosssell|cross-sell|upsell|suggest|"
            r"accessoire|vous-aimerez|also-bought|product-list|miniature",
            f"{u} {alt}", re.I):
        s -= 12
    # Basse définition : pénalité MÊME si --verif-images 0 (déjà appliquée
    # ci-dessus via _dimension_min ; on ne double pas).
    return s


def _probe_image(url: str) -> dict | None:
    cle = f"img|{url}"
    v = cache_get(cle)
    if v is not None:
        return v or None
    info = None
    try:
        r = _session().get(url, timeout=min(CONFIG.timeout, 4), stream=True,
                           allow_redirects=True)
        ctype = (r.headers.get("Content-Type") or "").lower()
        try:
            taille = int(r.headers.get("Content-Length") or 0)
        except ValueError:
            taille = 0
        if r.ok and ctype.startswith("image/") and not (taille and taille < 3000):
            contenu = b""
            try:
                contenu = r.raw.read(65536)
            except Exception:
                pass
            info = {"type": ctype.split(";")[0], "octets": taille, "w": 0, "h": 0}
            if _HAS_PIL and contenu:
                try:
                    with Image.open(io.BytesIO(contenu)) as im:
                        info["w"], info["h"] = im.size
                        if min(im.size) < 150:
                            info = None
                except Exception:
                    pass
        r.close()
    except Exception:
        info = None
    cache_put(cle, info or False)
    return info


def _verifier_et_classer(images: list[dict], ref, designation, marque) -> list[dict]:
    if not images:
        return []
    if CONFIG.verif_images <= 0:
        return images
    n = max(CONFIG.verif_images, 1)
    tete, reste = images[:n], images[n:]
    valides = []
    with ThreadPoolExecutor(max_workers=min(4, len(tete))) as ex:
        infos = list(ex.map(lambda c: _probe_image(c["url"]), tete))
    for c, info in zip(tete, infos):
        if info:
            c["w"] = c.get("w") or info.get("w", 0)
            c["h"] = c.get("h") or info.get("h", 0)
            valides.append(c)
    if not valides and tete:          # site protégé : on garde au moins une URL
        return [tete[0]] + reste
    return valides + reste


def extraire_images(soup, html, base, ref, designation, marque,
                    ld=None, og=None, code_page="") -> list[dict]:
    candidats = _collecte_images(soup, html, base)[0]
    meilleurs: dict[str, dict] = {}
    for c in candidats:
        if not _image_plausible(c["url"], c.get("source", "dom")):
            continue
        if _image_logo_site(c["url"], base):
            continue
        # Bloc « produits associés » : l'alt nomme une autre marque
        # (« Logitech Wireless Headset H600 » sur une fiche Sony).
        if marque and c.get("alt") and _marque_etrangere(
                c["url"], c["alt"], marque):
            continue
        cle = _cle_image(c["url"])
        score = _score_image(c, ref, designation, marque)
        c["score"] = score
        if cle in meilleurs:
            # Même photo en 150×150 et en 1200×1200 → on garde la grande.
            meilleurs[cle] = _variante_preferee(meilleurs[cle], c)
        else:
            meilleurs[cle] = c
    images = sorted(meilleurs.values(), key=lambda c: -c["score"])
    # Si la page fournit une image officielle (JSON-LD / OpenGraph / galerie
    # principale), on écarte les images d'un autre produit trouvées dans le
    # JSON embarqué (blocs « produits recommandés »).
    fiables = any(c.get("source") in ("jsonld", "og") or c.get("principal")
                  for c in images)
    if fiables:
        images = [c for c in images
                  if not (c.get("source") in ("json", "js") and not c.get("_commun"))]
    # Vignettes 50×50 de produits associés : on les jette MÊME sans vérification
    # réseau (--verif-images 0). Une image principale/officielle est épargnée.
    propres = []
    for c in images:
        mini = _dimension_min(c)
        officielle = (c.get("principal") or
                      c.get("source") in ("jsonld", "og"))
        if 0 < mini < 180 and not officielle:
            continue
        if not officielle and re.search(
                r"related|similar|recommend|crosssell|cross-sell|upsell|suggest|"
                r"vous-aimerez|also-bought|product-list", c["url"], re.I):
            continue
        propres.append(c)
    if propres:
        images = propres
    images = _filtrer_par_code(images, code_page, base)
    images = _verifier_et_classer(images, ref, designation, marque)
    return images[: CONFIG.max_images]


def _specs_dom(soup) -> list[tuple[str, str]]:
    out, vus = [], set()

    def ajouter(k, v):
        k = nettoie_texte(k, 70).strip(" :.\u00a0")
        v = nettoie_texte(v, 220)
        if not k or not v or len(k) < 2:
            return
        if norm_entete(k) in ("nom", "name", "description", "image", "prix",
                              "price", "marque", "brand", "sku", "ean", "gtin"):
            return
        cle = norm_entete(k)
        if cle in vus:
            return
        vus.add(cle)
        out.append((k, v))

    for tr in soup.find_all("tr"):
        cellules = tr.find_all(["th", "td"])
        if len(cellules) == 2:
            ajouter(cellules[0].get_text(" ", strip=True),
                    cellules[1].get_text(" ", strip=True))
    for dl in soup.find_all("dl"):
        for dt in dl.find_all("dt"):
            dd = dt.find_next_sibling("dd")
            if dd:
                ajouter(dt.get_text(" ", strip=True), dd.get_text(" ", strip=True))
    for el in soup.find_all(attrs={"itemprop": True})[:400]:
        prop = str(el.get("itemprop") or "")
        if prop in ("name", "description", "image", "price", "brand", "sku",
                    "url", "offers", "aggregateRating", "review"):
            continue
        ajouter(prop.replace("_", " "), el.get("content") or el.get_text(" ", strip=True))
    return out[:40]


def _prix_dom(soup):
    for el in soup.find_all(attrs={"itemprop": "price"}):
        v = el.get("content") or el.get_text(" ", strip=True)
        p = _nettoie_prix(re.sub(r"[^\d.,]", "", v))
        if p and 1 < p < 100000:
            return p
    for selecteur in (".price", ".prix", "[class*=price]", "[class*=prix]",
                      "[id*=price]", "[id*=prix]"):
        for el in soup.select(selecteur)[:12]:
            m = re.search(r"(\d[\d\s.,]{0,12})\s*(?:€|EUR|eur|\$|£)",
                          el.get_text(" ", strip=True))
            if m:
                p = _nettoie_prix(m.group(1))
                if p and 1 < p < 100000:
                    return p
    m = re.search(r"(?:prix|price|tarif)\s*(?:TTC|HT|promo|actuel)?\s*:?\s*"
                  r"(\d[\d\s.,]{0,12})\s*(?:€|EUR|eur|\$|£)",
                  soup.get_text(" ", strip=True)[:60000], re.I)
    if m:
        p = _nettoie_prix(m.group(1))
        if p and 1 < p < 100000:
            return p
    return None


def _devise_dom(soup) -> str:
    txt = soup.get_text(" ", strip=True)[:4000]
    if re.search(r"€|\bEUR\b", txt):
        return "EUR"
    if re.search(r"\$|\bUSD\b", txt):
        return "USD"
    if re.search(r"£|\bGBP\b", txt):
        return "GBP"
    return ""


SITES_SUFFIXES = re.compile(
    r"(?:fnac|darty|boulanger|cdiscount|amazon|auchan|carrefour|cultura|"
    r"leroy\s*merlin|castorama|but|conforama|ikea|decathlon|oxybul|"
    r"king\s*jouet|la\s*grande\s*r[ée]cr[ée]|eveil\s*et\s*jeux|"
    r"vertbaudet|maisons\s*du\s*monde|rueducommerce|ldlc|materiel\.net)",
    re.I)


def _nettoie_titre(t: str) -> str:
    t = nettoie_texte(t, 300)
    if not t:
        return ""
    morceaux = [m.strip() for m in re.split(r"\s+[|\-–—]\s+", t) if m.strip()]
    if len(morceaux) >= 2:
        dernier = morceaux[-1]
        if SITES_SUFFIXES.search(dernier) or ("." in dernier and len(dernier) <= 40):
            morceaux = morceaux[:-1]
    return " - ".join(morceaux) if morceaux else t


_CAMEL_EXCLUS = {
    "iphone", "ipad", "imac", "macbook", "youtube", "linkedin", "paypal",
    "wordpress", "onedrive", "playstation", "xbox", "ebay", "tiktok",
    "whatsapp", "mastercard", "fedex", "pdf", "usb", "hdmi", "wifi",
}


def _sep_camel(t: str) -> str:
    """« ...ReviewsApple iPhone… » → « ...Reviews - Apple iPhone… ».

    Bing Images colle parfois plusieurs titres sans séparateur. On rétablit
    un « - » aux jonctions mot+Majuscule (ReviewsApple, specificationsApple)
    sans casser les marques camel (iPhone, LinkedIn…)."""
    def repl(m):
        gauche, droite = m.group(1), m.group(2)
        if gauche.lower() in _CAMEL_EXCLUS or droite.lower() in _CAMEL_EXCLUS:
            return m.group(0)
        return f"{gauche} - {droite}"
    return re.sub(r"([a-zà-ÿ]{5,})([A-ZÀ-Ý][a-zà-ÿ]{3,})", repl, t)


def _titre_propre(t: str) -> str:
    """Titre utilisable même quand le moteur concatène plusieurs résultats.

    Bing Images renvoie parfois « Titre A ...Titre B Titre C » : sans ce
    nettoyage, la colonne Titre contient tout le bloc et devient illisible.
    """
    t = _nettoie_titre(t)
    if not t:
        return ""
    if "..." in t or "…" in t:
        t = re.split(r"\.\.\.|…", t, maxsplit=1)[0].strip()
    t = _sep_camel(t)
    if len(t) > 150:
        t = re.split(r"\s*(?:\||•|::)\s*", t)[0].strip()
    if len(t) > 150:
        t = t[:147].rsplit(" ", 1)[0].rstrip(" -–—|:.,") + "…"
    return t.strip(" -–—|:")



def _code_page_produit(ref, titre: str, url: str) -> str:
    """Code modèle fiable pour filtrer les images d'une fiche.

    Priorité à la référence fournie par l'utilisateur. Sinon, on ne prend un
    code dans l'URL que s'il apparaît aussi dans le titre (sinon c'est un
    ASIN/hash de boutique, pas un modèle)."""
    if ref and _reference_utile(ref) and _reference_discriminante(ref):
        return _code_modele(ref) or ref.strip()
    code = _code_url(url)
    if not code:
        return ""
    titre_n = re.sub(r"[^a-z0-9]", "", sans_accents(titre or "").lower())
    code_n = re.sub(r"[^a-z0-9]", "", code)
    return code if code_n and code_n in titre_n else ""


def extraire_page(url: str, ref="", designation="", marque="") -> dict:
    html, finale, err = recuperer(url)
    if not html:
        return {"erreur": err, "url_finale": finale}
    try:
        soup = BeautifulSoup(html, "lxml")
    except Exception:
        soup = BeautifulSoup(html, "html.parser")

    ld = _parse_jsonld(soup)
    og = _parse_og(soup)
    titre = _nettoie_titre(ld["titre"] or og["titre"])
    if not titre:
        h1 = soup.find("h1")
        titre = _nettoie_titre(h1.get_text(" ", strip=True)) if h1 else ""
    if not titre and soup.title and soup.title.string:
        titre = _nettoie_titre(soup.title.string)

    marque_t = nettoie_texte(ld["marque"] or og["marque"], 60)
    prix = ld["prix"] or og["prix"] or _prix_dom(soup)
    devise = ld["devise"] or og["devise"] or _devise_dom(soup) or "EUR"
    dispo = ld["dispo"] or og["dispo"]
    if not dispo:
        txt = soup.get_text(" ", strip=True)[:8000].lower()
        if "rupture de stock" in txt or "indisponible" in txt:
            dispo = "Rupture de stock"
        elif "en stock" in txt:
            dispo = "En stock"
        elif "précommande" in txt or "precommande" in txt:
            dispo = "Preorder"
    description = nettoie_texte(ld["description"] or og["description"] or
                                _meta(soup, "description"), 900)

    specs, vus = [], set()
    for k, v in list(ld["specs"]) + _specs_dom(soup):
        cle = norm_entete(k)
        if cle and cle not in vus:
            vus.add(cle)
            specs.append((k, v))

    images = extraire_images(soup, html, finale, ref, designation,
                             marque or marque_t, ld, og,
                             code_page=_code_page_produit(ref, titre, finale))
    return {
        "titre": titre, "marque": marque_t, "description": description,
        "prix": prix, "devise": _devise(devise), "dispo": dispo,
        "sku": ld["sku"], "gtin": ld["gtin"], "specs": specs[:30],
        "images": images, "url_finale": finale,
        "url_canonique": urljoin(finale, og["url"]) if og["url"] else finale,
        "page_listing": bool(URL_RECHERCHE.search(finale)), "erreur": "",
    }


# ======================================================================
#  Images de secours (produit introuvable ou page sans image)
# ======================================================================
MOTIF_IMAGE_ASSOCIEE = re.compile(
    r"related|similar|recommend|crosssell|cross-sell|upsell|suggest|"
    r"vous-aimerez|also-bought|product-list|miniature|accessoire", re.I)

# Marques « sûres » (assez spécifiques pour ne pas apparaître par hasard dans
# une URL ou un titre). Sert à écarter la photo d'une autre marque quand on
# collecte plusieurs images de secours.
MARQUES_CONNUES = {
    "samsung", "whirlpool", "siemens", "miele", "beko", "indesit", "hisense",
    "panasonic", "toshiba", "philips", "haier", "ariston", "hotpoint",
    "electrolux", "zanussi", "smeg", "brandt", "dell", "lenovo", "asus",
    "acer", "xiaomi", "huawei", "sony", "jbl", "bose", "tefal", "moulinex",
    "krups", "delonghi", "kenwood", "lg",
    # Audio / informatique / photo : marques rarement présentes par hasard
    # dans le nom d'une photo, et souvent utilisées pour les « produits
    # associés » d'une fiche.
    "logitech", "sennheiser", "beyerdynamic", "razer", "corsair", "hyperx",
    "steelseries", "edifier", "marshall", "sonos", "denon", "yamaha",
    "canon", "nikon", "fujifilm", "gopro", "dji", "anker", "belkin",
    "dyson", "rowenta", "seb", "calor", "braun", "babyliss", "remington",
    "garmin", "fitbit", "withings", "nintendo", "microsoft", "oneplus",
    "oppo", "realme", "motorola", "nokia",
}


def _marque_etrangere(url: str, texte: str, marque: str) -> bool:
    """Vrai si l'image cite une AUTRE marque que celle demandée.

    Une recherche « lave-linge Bosch » renvoie parfois un LG : sans ce
    contrôle, la 2e ou 3e image de secours pouvait changer de marque.
    """
    notre = re.sub(r"[^a-z0-9]", "",
                   sans_accents(marque or "").lower())
    jetons = set(re.findall(r"[a-z0-9]+",
                            sans_accents(f"{url} {texte}").lower()))
    for b in MARQUES_CONNUES:
        if b in notre:
            continue
        if b in jetons:
            return True
    return False


def _pertinence_image(im: dict, ref, designation, marque) -> int:
    titre = sans_accents(f"{im.get('title') or ''} {im.get('url') or ''}").lower()
    score = 0
    ref_n = re.sub(r"[^a-z0-9]", "", (ref or "").lower())
    if (ref_n and _reference_utile(ref) and _reference_discriminante(ref)
            and ref_n in re.sub(r"[^a-z0-9]", "", titre)):
        score += 5
    mots = _mots_produit(designation, marque)[:8]
    mots_forts = _mots_forts(designation, marque)[:8]
    racines = {_racine(m) for m in mots_cles(titre, mini=3)}
    n = _compte_mots(mots, racines)
    n_forts = _compte_mots(mots_forts, racines) if mots_forts else 0
    score += n + 2 * n_forts
    if mots_forts and not n_forts:
        score -= 1           # uniquement « musical », « bébé »… : générique
    # Code modèle dans le titre/URL Bing Images : indice décisif.
    titre_n = re.sub(r"[^a-z0-9]", "", titre)
    for m in mots_cles(designation, marque, mini=4):
        if _jeton_code(m):
            score += 6 if re.sub(r"[^a-z0-9]", "", m) in titre_n else -2
    try:
        w, h = int(im.get("width") or 0), int(im.get("height") or 0)
    except (TypeError, ValueError):
        w = h = 0
    if w and h:
        if min(w, h) >= 500:
            score += 2
        elif min(w, h) < 200:
            score -= 5
    else:
        est = _taille_url(im.get("image") or "")
        if 0 < est < 200:
            score -= 4
    if re.search(r"thumb|thumbnail|50x50|100x100|150x150|\.gif", 
                 (im.get("image") or ""), re.I):
        score -= 3
    if MOTIF_IMAGE_ASSOCIEE.search(titre):
        score -= 5
    if MOTIFS_IMAGE_INTERDITE.search(im.get("image") or ""):
        score -= 8
    return score


def _valide_probe(ok: dict | None) -> bool:
    """Une image de secours doit être assez grande pour être exploitable."""
    if not ok:
        return False
    try:
        w, h = int(ok.get("w") or 0), int(ok.get("h") or 0)
    except (TypeError, ValueError):
        return True
    return not (w and h and min(w, h) < 200)


def _a_image_plausible(images: list[dict], ref, designation, marque) -> bool:
    """Vrai si la recherche visuelle contient déjà une image exploitable
    (bon sujet, taille correcte, pas une vignette de produit associé)."""
    for im in images or []:
        u = im.get("image") or ""
        if not u or not _image_plausible(u, "json"):
            continue
        if _pertinence_image(im, ref, designation, marque) <= 0:
            continue
        if MOTIF_IMAGE_ASSOCIEE.search(f"{im.get('title') or ''} {u}"):
            continue
        return True
    return False


def images_de_secours(ref, designation, marque, code_attendu="",
                      maxi: int = 3) -> list[tuple[str, str, str]]:
    """Retourne jusqu'à `maxi` images (url, requête, type), type = 'proche'|'générique'.
    Bing Images d'abord ; les 5 meilleures URL de chaque requête sont testées
    EN PARALLÈLE. Requêtes bilingues : la catégorie FR puis EN rattrape les niches."""
    niveaux = []
    base = f"{designation} {marque} {ref}".strip()
    if base:
        niveaux.append(base)
    if designation:
        niveaux.append(designation)
    cat = categorie(designation)
    cat_en = categorie_en(designation)
    simple = simplifier(designation)
    if cat:
        niveaux.append(cat)
    if cat_en:
        niveaux.append(cat_en)
    if simple and simple != designation.lower():
        niveaux.append(simple)
    niveaux = [n for n in dict.fromkeys(niveaux) if n][:4]
    mots = [m for m in (_mots_forts(designation, marque) or
                        _mots_produit(designation, marque))][:8]
    deadline = time.time() + 9.0          # plafond dur par produit
    trouves: list[tuple[str, str, str]] = []
    cles: set[str] = set()
    niveaux_utiles = 0                    # requêtes supplémentaires bornées

    for q in niveaux:
        if len(trouves) >= maxi or time.time() > deadline:
            break
        if niveaux_utiles >= 2:
            break                         # 2 requêtes suffisent : anti-blocage
        if not _moteur_dispo("bing_img") and not _moteur_dispo("ddgs"):
            break
        images = recherche_images(q, 15)
        if not images:
            continue
        classes = sorted(images,
                         key=lambda im: -_pertinence_image(im, ref, designation, marque))
        top, vus = [], set()
        for im in classes:
            u = im.get("image") or ""
            if not u or u in vus or not _image_plausible(u, "json"):
                continue
            if _pertinence_image(im, ref, designation, marque) <= 0:
                continue      # image hors sujet : mieux vaut aucune image
            if MOTIF_IMAGE_ASSOCIEE.search(
                    f"{im.get('title') or ''} {u}"):
                continue      # vignette d'un produit associé, pas le produit
            if _image_modele_ecarte(u, code_attendu):
                continue      # photo d'un autre modèle
            if _marque_etrangere(u, f"{im.get('title') or ''} {im.get('url') or ''}",
                                 marque):
                continue      # photo d'une autre marque
            vus.add(u)
            texte = sans_accents(
                f"{im.get('title','')} {im.get('url','')} {u}").lower()
            racines = {_racine(m) for m in mots_cles(texte, mini=3)}
            proche = bool(mots) and _compte_mots(mots, racines) >= 1
            top.append((im, u, proche))
            if len(top) >= 8:  # 8 candidats testés, 3 retenus : zéro appel en plus
                break
        if not top:
            continue
        with ThreadPoolExecutor(max_workers=len(top)) as ex:
            valides = list(ex.map(lambda t: _probe_image(t[1]), top))
        proches, generiques = [], []
        for (im, u, proche), ok in zip(top, valides):
            if not _valide_probe(ok):
                continue
            (proches if proche else generiques).append(u)
        for u, typ in [(u, "proche") for u in proches] + \
                      [(u, "générique") for u in generiques]:
            if trouves and typ != "proche":
                continue      # une image générique ne complète pas la série
            k = _cle_image(u)
            if k in cles:
                continue
            cles.add(k)
            trouves.append((u, q, typ))
            if len(trouves) >= maxi:
                break
        if trouves:
            niveaux_utiles += 1
    return trouves


def image_de_secours(ref, designation, marque, code_attendu="") -> tuple[str, str, str]:
    """Variante unitaire de `images_de_secours` — type = 'proche' ou 'générique'."""
    trouve = images_de_secours(ref, designation, marque, code_attendu, maxi=1)
    return trouve[0] if trouve else ("", "", "")


# ======================================================================
#  Traitement d'un produit
# ======================================================================
COLONNES_SORTIE = [
    ("titre", "Titre"),
    ("marque_trouvee", "Marque trouvée"),
    ("url_finale", "URL finale"),
    ("image_principale", "Image principale"),
    ("images", "Images (toutes)"),
    ("nb_images", "Nb images"),
    ("prix", "Prix"),
    ("devise", "Devise"),
    ("dispo", "Disponibilité"),
    ("sku", "Réf. trouvée"),
    ("gtin", "EAN / GTIN"),
    ("description", "Description"),
    ("specs", "Caractéristiques"),
    ("site_marque", "Site marque"),
    ("type_image", "Type d'image"),
    ("requete_image", "Requête image"),
    ("origine", "Origine"),
    ("fichier_image", "Fichier image"),
    ("confiance", "Confiance"),
    ("statut", "Statut"),
]

COLONNES_EXPORT_A_SUPPRIMER = {
    "Titre",
    "Marque trouvée",
    "Images (toutes)",
    "Nb images",
    "Prix",
    "Devise",
    "Disponibilité",
    "Réf. trouvée",
    "EAN / GTIN",
    "Site marque",
    "Type d'image",
    "Requête image",
    "Origine",
    "Fichier image",
}

_SLUG_LOCK = threading.Lock()
_NOMS_UTILISES: dict[str, int] = {}


def _nom_fichier(ref: str, ligne: int, extension: str) -> str:
    base = nettoie_texte(ref, 80)
    if not base:
        base = f"produit_{ligne}"
    base = re.sub(r"[^\w\-.]+", "_", base, flags=re.UNICODE).strip("._-")
    base = base[:80] or f"produit_{ligne}"
    with _SLUG_LOCK:
        n = _NOMS_UTILISES.get(base, 0) + 1
        _NOMS_UTILISES[base] = n
    if n > 1:
        base = f"{base}_{n}"
    return f"{base}{extension}"


def _extension_image(url: str, ctype: str = "") -> str:
    ctype = (ctype or "").lower()
    if "jpeg" in ctype or "jpg" in ctype:
        return ".jpg"
    if "png" in ctype:
        return ".png"
    if "webp" in ctype:
        return ".webp"
    if "avif" in ctype:
        return ".avif"
    ext = pathlib.Path(urlparse(url).path).suffix.lower()
    return ext if ext in EXT_IMAGE else ".jpg"


def telecharger_image(url: str, dossier: pathlib.Path, ref: str, ligne: int,
                      forcer: bool = False) -> tuple[str, str]:
    dossier.mkdir(parents=True, exist_ok=True)
    nom = _nom_fichier(ref, ligne, _extension_image(url))
    chemin = dossier / nom
    if chemin.exists() and chemin.stat().st_size > 2000 and not forcer:
        return nom, ""
    try:
        r = _session().get(url, timeout=CONFIG.timeout, stream=True,
                           allow_redirects=True)
        ctype = (r.headers.get("Content-Type") or "").lower()
        if not r.ok or not ctype.startswith("image/"):
            return "", f"HTTP {r.status_code} / {ctype.split(';')[0] or 'type inconnu'}"
        nom = _nom_fichier(ref, ligne, _extension_image(url, ctype))
        chemin = dossier / nom
        with open(chemin, "wb") as f:
            for morceau in r.iter_content(65536):
                if morceau:
                    f.write(morceau)
        if chemin.stat().st_size < 2000:
            chemin.unlink(missing_ok=True)
            return "", "fichier trop petit"
        if _HAS_PIL:
            try:
                with Image.open(chemin) as im:
                    if min(im.size) < 100:
                        chemin.unlink(missing_ok=True)
                        return "", f"image trop petite ({im.size[0]}×{im.size[1]})"
            except Exception:
                pass
        return nom, ""
    except Exception as e:
        return "", f"{type(e).__name__}: {e}"


MOTIFS_EDITO_TITRE = re.compile(
    r"\b(?:blog|magazine|actualites?|newsletter|dossier|tutoriel)\b", re.I)


def _mesures_contredites(designation: str, zone: str) -> set[str]:
    """Unités dont la valeur annoncée contredit celle de la page.

    « Lave-linge 8 kg » face à « Lave-linge 5 kg » : ce n'est pas le même
    produit. On ne compare que les unités présentes des deux côtés.
    """
    unites = {
        "kg": "kg", "kgs": "kg", "l": "l", "litre": "l", "litres": "l",
        "go": "go", "gb": "go", "to": "to", "tb": "to", "cm": "cm",
        "mm": "mm", "w": "w", "hz": "hz", "trs/min": "rpm",
        "tr/min": "rpm", "tours/min": "rpm", "pouce": "in", "pouces": "in",
        "inch": "in", '"': "in",
    }
    motif = re.compile(
        r'(\d{1,4}(?:[.,]\d{1,2})?)\s*'
        r'(kgs?|litres?|l|go|gb|to|tb|cm|mm|w|hz|trs?/min|tours?/min|'
        r'pouces?|inch|")(?![a-z0-9])')

    def relever(texte: str) -> dict[str, set[float]]:
        out: dict[str, set[float]] = {}
        for m in motif.finditer(sans_accents(texte or "").lower()):
            u = unites.get(m.group(2))
            if not u:
                continue
            out.setdefault(u, set()).add(
                float(m.group(1).replace(",", ".")))
        return out

    dans_designation = relever(designation)
    if not dans_designation:
        return set()
    dans_page = relever(zone)
    contredis: set[str] = set()
    for u, valeurs in dans_designation.items():
        if u not in dans_page:
            continue                 # unité absente de la page : on ne juge pas
        if not (valeurs & dans_page[u]):
            contredis.add(u)
    return contredis


def _type_correspondance(ref, designation, marque, titre, url_page,
                         url_image, modele="") -> str:
    """exacte = code modèle / ≥2 mots forts retrouvés ; proche = 1 mot."""
    zone = sans_accents(f"{titre} {url_page} {url_image}").lower()
    zone_n = re.sub(r"[^a-z0-9]", "", zone)
    racines = {_racine(m) for m in mots_cles(zone, mini=3)}
    mots = _mots_forts(designation, marque) or _mots_produit(designation, marque)
    n = _compte_mots(mots, racines)

    # Un titre de blog / magazine n'est jamais une fiche produit.
    if MOTIFS_EDITO_TITRE.search(sans_accents(str(titre or "")).lower()):
        return "à vérifier"

    # 1) Code modèle connu (OLED65C3, KGN39, VG27AQ, XPS13…) : sa présence est
    #    OBLIGATOIRE pour dire « exacte ». Un article « OLED LG » sans le code
    #    n'est qu'une correspondance proche.
    code = _code_modele(modele) or (
        ref if _reference_utile(ref) and _reference_discriminante(ref) else "")
    if code:
        code_n = re.sub(r"[^a-z0-9]", "", sans_accents(code).lower())
        if code_n and code_n in zone_n:
            return "exacte"
        # La page (titre + URL) affiche-t-elle un AUTRE code modèle ?
        # « VG27WQ1B » n'est pas « VG27AQ », même si les mots se ressemblent.
        page_txt = sans_accents(f"{titre or ''} {url_page or ''}").lower()
        autres = {t for t in re.findall(r"[a-z0-9]+", page_txt)
                  if _jeton_code_fort(t)
                  and code_n not in t and t not in code_n}
        if autres:
            return "à vérifier"
        site = _site_marque(marque)
        fiche = _url_fiche_probable(url_page) or bool(
            site and site in (url_page or "").lower())
        if fiche and n >= 1:
            return "proche"
        return "à vérifier"

    # 2) Référence fournie sans code modèle : ancien comportement.
    ref_n = re.sub(r"[^a-z0-9]", "", (ref or "").lower())
    if (ref_n and _reference_utile(ref) and _reference_discriminante(ref)
            and ref_n in zone_n):
        return "exacte"

    # 3) Capacité / taille / puissance : « 8 kg » n'est pas « 5 kg ».
    contredit = _mesures_contredites(designation, zone)
    if contredit:
        if contredit & {"kg", "l", "go", "to"}:
            return "à vérifier"          # produit différent (capacité)
        return "proche" if n >= 1 else "à vérifier"

    # 4) Modèle sans code (QuietComfort Ultra, Magnifica S, Galaxy S24 Ultra…) :
    #    un mot distinctif doit être présent ; un jeton « lettre+chiffres »
    #    (s24…) est OBLIGATOIRE, sinon le S26 passerait pour le S24.
    mt = _modele_tokens(modele)
    if mt:
        forts = [t for t in mt if re.search(r"\d", t) and re.search(r"[a-z]", t)]
        if forts:
            if not _compte_mots(forts, racines):
                return "proche" if n >= 2 else "à vérifier"
            return "exacte"
        presents = _compte_mots(mt, racines)
        if presents == 0:
            return "proche" if n >= 1 else "à vérifier"
        n += presents

    if n >= 2:
        return "exacte"
    # Un seul mot : il doit être le mot de TÊTE (« hochet »), sinon un article
    # sur le « réfrigérant » passerait pour un « hochet réfrigérant ».
    if n == 1 and mots and _contient_mot(racines, mots[0]):
        return "proche"
    return "à vérifier"


def _a_image_utile(p: dict) -> bool:
    """Au moins une image avec un score positif.

    Une page « techspec » peut ne contenir que des visuels de site (score 0) :
    elle ne doit pas être préférée à une vraie fiche produit avec photos.
    """
    return any((im.get("score") or 0) > 0 for im in (p.get("images") or []))


def _page_exploitable(p: dict, ref, designation, marque, modele="") -> bool:
    """Page avec titre + au moins une image utile, et qui parle bien du produit."""
    if not p or not p.get("titre") or not _a_image_utile(p):
        return False
    if _titre_generique(p.get("titre")):
        return False
    if _page_defi(p.get("titre")):
        return False
    if _page_notice(p.get("titre"), p.get("url_finale", "")):
        return False          # manuel / notice PDF, pas une fiche produit
    if _page_edito(p.get("url_finale", "")):
        return False          # blog / magazine / page CMS, pas une fiche
    if _titre_boutique(p.get("titre")):
        return False          # page « Boutique … - Acheter des … »
    if _titre_actu(p.get("titre")) and not p.get("prix"):
        return False
    if URL_RECHERCHE.search((p.get("url_finale") or "").lower()):
        return False
    if any(b in (p.get("url_finale") or "").lower() for b in BAD_DOMAINS):
        return False
    corr = _type_correspondance(ref, designation, marque,
                                p.get("titre", ""), p.get("url_finale", ""),
                                p["images"][0]["url"], modele)
    return corr != "à vérifier"


def _meilleure_page(urls: list[str], ref, designation, marque,
                    modele="") -> dict:
    """Ouvre toutes les fiches candidates EN PARALLÈLE et garde la meilleure.
    Dès qu'une page « exacte » ou « proche » arrive, on rend la main."""
    if not urls:
        return {}
    futs = {_FETCH_POOL.submit(extraire_page, u, ref, designation, marque): u
            for u in urls}
    meilleure, meilleur_score = {}, -999
    try:
        for f in as_completed(futs, timeout=max(10, CONFIG.timeout + 4)):
            try:
                essai = f.result()
            except Exception:
                continue
            if not essai.get("titre") and not essai.get("images"):
                continue
            if _titre_generique(essai.get("titre")):
                continue          # « Amazon.fr » : pas une fiche produit
            if _page_defi(essai.get("titre")):
                continue          # page de vérification anti-robot
            if _page_notice(essai.get("titre"), essai.get("url_finale", "")):
                continue          # manuel / notice PDF, pas une fiche produit
            if _page_edito(essai.get("url_finale", "")):
                continue          # blog / magazine / page CMS, pas une fiche
            if _titre_boutique(essai.get("titre")):
                continue          # page « Boutique … - Acheter des … »
            if _titre_actu(essai.get("titre")) and not essai.get("prix"):
                continue          # article de presse / test : pas une fiche
            lien = (essai.get("url_finale") or "").lower()
            if URL_RECHERCHE.search(lien) or any(b in lien for b in BAD_DOMAINS):
                continue
            corr = _type_correspondance(
                ref, designation, marque, essai.get("titre", ""),
                essai.get("url_finale", ""),
                (essai.get("images") or [{}])[0].get("url", ""), modele)
            if corr == "à vérifier":
                continue          # page hors sujet : on ne la retient pas
            score = ((4 if _a_image_utile(essai) else 0) +
                     (3 if essai.get("titre") else 0) +
                     (2 if essai.get("prix") else 0) +
                     {"exacte": 6, "proche": 2, "à vérifier": -4}.get(corr, 0))
            if score > meilleur_score:
                meilleure, meilleur_score = essai, score
            if _a_image_utile(essai) and essai.get("titre") and corr == "exacte":
                for autre in futs:
                    autre.cancel()
                return essai
    except FuturesTimeout:
        pass
    finally:
        for f in futs:
            f.cancel()
    return meilleure


def _indice_confiance(res: dict, info: dict, type_image: str,
                      correspondance: str) -> int:
    """Note 0-100 : « à quel point on peut faire confiance à cette ligne ? »"""
    pts = 0
    if res.get("titre"):
        pts += 15
    if res.get("image_principale"):
        pts += 20
    if res.get("prix"):
        pts += 10
    if res.get("description"):
        pts += 5
    if res.get("specs"):
        pts += 5
    if res.get("gtin"):
        pts += 10
    pts += {"exacte": 25, "proche": 12, "générique": 2,
            "à vérifier": 0}.get(correspondance, 0)
    pts += {"fiche": 15, "proche": 3, "générique": 0,
            "à vérifier": 0}.get(type_image, 0)
    lien = (info.get("url_finale") or "").lower()
    if any(g in lien for g in GOOD_DOMAINS):
        pts += 5
    if info.get("page_listing"):
        pts -= 15
    return max(0, min(100, pts))


def traiter_produit(ref: str, designation: str, marque: str, url: str,
                    ligne: int = 0, modele: str = "") -> dict:
    debut = time.time()
    ref = (ref or "").strip()
    designation = (designation or "").strip()
    marque = (marque or "").strip()
    url = (url or "").strip()
    # « Apple (iPhone 15 Pro Max) » : la marque sert au site officiel, le
    # modèle sert à la recherche et à la vérification du code produit.
    marque, modele_inclus = _decouper_marque_modele(marque)
    modele = (modele or modele_inclus).strip()
    if modele:
        code = _code_modele(modele)
        if code and not _reference_utile(ref):
            ref = code
        d_norm = re.sub(r"[^a-z0-9]", "", sans_accents(designation).lower())
        m_norm = re.sub(r"[^a-z0-9]", "", sans_accents(modele).lower())
        if m_norm and m_norm not in d_norm:
            designation = f"{designation} {modele}".strip()
    if url and not re.match(r"^https?://", url, re.I):
        url = "https://" + url.lstrip("/")
    if url and " " in url:
        url = url.split()[0]

    if not CONFIG.search_characteristics and not CONFIG.search_images:
        res = {cle: "" for cle, _ in COLONNES_SORTIE}
        res["statut"] = "⚠️ ignored — search disabled"
        res["confiance"] = 0
        return res

    # URL fournie sans référence/modèle : le slug de la fiche désigne le
    # produit. On l'utilise comme code attendu, sinon un modèle voisin
    # (VG27WQ1B pour une URL VG27AQ) pourrait être accepté comme « exacte ».
    if url and not _code_modele(modele) and not (
            ref and _reference_utile(ref) and _reference_discriminante(ref)):
        code_url = _code_url_fiable(url)
        if code_url:
            modele = f"{modele} {code_url}".strip()

    origine = "Provided URL" if url else "Search"

    # 1) URL fournie : on l'ouvre immédiatement, SANS lancer de recherche.
    info, secours = {}, {}
    if url:
        essai = extraire_page(url, ref, designation, marque)
        if _page_exploitable(essai, ref, designation, marque, modele):
            info = essai
        elif essai.get("titre") or essai.get("images"):
            secours = essai        # secours si la recherche ne fait pas mieux

    # 2) Pas de fiche exploitable → recherche, puis toutes les pages en parallèle.
    #    L'image de secours part EN MÊME TEMPS : si le web ne donne rien, elle
    #    est déjà prête (zéro attente supplémentaire).
    resultats_recherche: list[dict] = []
    images_visuelles: list[dict] = []
    secours_fut = None
    if not info and (designation or ref):
        if CONFIG.search_images:
            # Étape 1 — Bing Images : une requête = images + pages sources (≈0,5 s).
            pages_vis, images_visuelles = recherche_visuelle(
                ref, designation, marque
            )
            resultats_recherche = list(pages_vis)
            urls: list[str] = [url] if url else []
            for r in pages_vis:
                u = r.get("href") or ""
                if u and u not in urls:
                    urls.append(u)
            urls = urls[: (1 if url else 0) + CONFIG.max_pages]

            # Image de secours démarrée TÔT quand la recherche visuelle n'a rien
            # d'exploitable : elle tourne pendant l'ouverture des fiches au lieu
            # de s'ajouter à la fin (chemin d'échec beaucoup plus rapide).
            if not info and (not pages_vis or not _a_image_plausible(
                    images_visuelles, ref, designation, marque)):
                secours_fut = _IMG_POOL.submit(
                    image_de_secours, ref, designation, marque
                )

            if urls:
                trouvee = _meilleure_page(
                    urls, ref, designation, marque, modele
                )
                if trouvee:
                    info = trouvee

        # Étape 2 — recherche texte indépendante de la recherche d'images.
        #   • --rapide : on saute la recherche texte (images d'abord).
        #   • sinon : la recherche texte complète la recherche visuelle.
        if (CONFIG.search_characteristics and not info and
                not CONFIG.rapide):
            if CONFIG.search_images and secours_fut is None:
                secours_fut = _IMG_POOL.submit(image_de_secours, ref,
                                               designation, marque)
            textes = trouver_urls(ref, designation, marque, maxi=CONFIG.max_pages)
            resultats_recherche += [t for t in textes
                                    if t not in resultats_recherche]
            urls2: list[str] = [url] if url else []
            for r in textes:
                u = r.get("href") or ""
                if u and u not in urls2:
                    urls2.append(u)
            urls2 = urls2[: (1 if url else 0) + CONFIG.max_pages]
            if urls2:
                trouvee = _meilleure_page(urls2, ref, designation, marque, modele)
                if trouvee:
                    info = trouvee
    if not info and secours:
        info = secours

    # Une fiche avec images utiles a été trouvée : inutile de garder la secours.
    if secours_fut is not None and info and _a_image_utile(info):
        secours_fut.cancel()
        secours_fut = None

    if url and (not info or info.get("url_finale", "") != url):
        origine = "Search (provided URL unusable)"

    # Dernier recours : les extraits de recherche servent de fiche
    # (jamais un titre générique du type « Amazon.fr »).
    r = None
    if not info and resultats_recherche:
        r = next((x for x in resultats_recherche
                  if not _titre_generique(x.get("title")) and
                  not _page_defi(x.get("title")) and
                  not _page_notice(x.get("title"), x.get("href", "")) and
                  not _page_edito(x.get("href", "")) and
                  not _titre_boutique(x.get("title")) and
                  _type_correspondance(ref, designation, marque,
                                       x.get("title", ""), x.get("href", ""), "",
                                       modele)
                  != "à vérifier"), None)
    if not info and r:
        # Dernière chance : ouvrir la page du résultat retenu. Elle était peut-
        # être au-delà des quelques candidates déjà ouvertes, mais elle contient
        # souvent toutes les images du produit.
        href = (r.get("href") or "").strip()
        if href:
            essai = extraire_page(href, ref, designation, marque)
            if _page_exploitable(essai, ref, designation, marque, modele):
                info = essai
                origine = "Search results"
    if not info and r:
        info = {"titre": _titre_propre(r.get("title", "")),
                "description": r.get("body", ""),
                "url_finale": r.get("href", ""), "images": [], "specs": [],
                "prix": None, "devise": "", "dispo": "", "sku": "", "gtin": "",
                "marque": "", "page_listing": False, "erreur": ""}
        origine = "Search results"

    res = {cle: "" for cle, _ in COLONNES_SORTIE}
    if not info:
        info = {"titre": "", "images": [], "url_finale": "", "specs": [],
                "prix": None, "devise": "", "dispo": "", "sku": "", "gtin": "",
                "marque": "", "description": "",
                "erreur": "no usable page"}

    images = ([im for im in (info.get("images") or [])
               if (im.get("score") or 0) > 0]
              if CONFIG.search_images else [])
    # Modèle sans code (Galaxy S24 Ultra) : une galerie de comparateur peut
    # aligner les photos S23/S25. On ne garde que le bon numéro.
    jeton = _jeton_modele_fort(modele)
    if images and jeton:
        images = _filtrer_par_jeton(images, jeton)
    type_image = "fiche" if images else ""
    requete_image = ""

    # Aucune image sur la page → images de secours (proches puis génériques).
    # Plusieurs images sont conservées SEULEMENT si le code modèle est connu :
    # sans code, impossible de garantir que la 2e photo n'est pas un modèle
    # voisin, donc on reste honnête avec une seule image.
    if not images and (designation or ref):
        code_attendu = _code_page_produit(ref, info.get("titre", ""),
                                          info.get("url_finale", ""))
        plafond = 3 if code_attendu else 1
        choix = images_depuis_resultats(images_visuelles, ref, designation,
                                        marque, info.get("url_finale", ""),
                                        code_attendu, maxi=plafond)
        # Le calcul lancé en parallèle de la recherche texte est peut-être fini.
        if secours_fut is not None:
            try:
                u, q, typ = secours_fut.result(timeout=12)
            except Exception:
                u, q, typ = "", "", ""
            secours_fut = None
            if u and not _image_modele_ecarte(u, code_attendu):
                choix.append((u, q, typ))      # photo du bon modèle
        if len(choix) < plafond:
            choix += images_de_secours(ref, designation, marque, code_attendu,
                                       maxi=plafond)
        vues: set[str] = set()
        retenues: list[tuple[str, str, str]] = []
        for u, q, typ in choix:
            if not u:
                continue
            k = _cle_image(u)
            if k in vues:
                continue                        # même photo, autre taille
            vues.add(k)
            retenues.append((u, q, typ))
            if len(retenues) >= plafond:
                break
        if retenues:
            images = [{"url": u, "score": 0, "source": "recherche"}
                      for u, _q, _t in retenues]
            type_image, requete_image = retenues[0][2], retenues[0][1]
            # Le code modèle peut apparaître dans l'image ou la fiche : dans ce
            # cas la correspondance est « exacte », pas seulement « proche ».
            corr = _type_correspondance(
                ref, designation, marque, info.get("titre", ""),
                info.get("url_finale", ""), retenues[0][0], modele)
            if corr in ("exacte", "proche"):
                type_image = corr

    titre = info.get("titre", "")
    # La page trouvée parle-t-elle vraiment du produit demandé ?
    correspondance = ""
    if images and type_image == "fiche":
        correspondance = _type_correspondance(
            ref, designation, marque, titre, info.get("url_finale", ""),
            images[0]["url"], modele)
        type_image = correspondance
    elif images:
        correspondance = type_image
    elif titre:
        correspondance = _type_correspondance(
            ref, designation, marque, titre, info.get("url_finale", ""), "",
            modele)
    # L'utilisateur a fourni l'URL : si c'est bien une fiche produit (prix,
    # référence ou caractéristiques) et qu'elle répond, on la considère
    # exacte — c'est lui qui a désigné le produit.
    if (origine == "Provided URL" and correspondance == "à vérifier"
            and images and type_image == "à vérifier"
            and (info.get("prix") or info.get("sku") or info.get("specs"))):
        correspondance = type_image = "exacte"
    marque_t = info.get("marque", "") or marque
    res["titre"] = titre
    res["marque_trouvee"] = marque_t
    res["url_finale"] = info.get("url_finale", "") or url
    res["image_principale"] = images[0]["url"] if images else ""
    res["images"] = " | ".join(im["url"] for im in images)
    res["nb_images"] = str(len(images))
    res["prix"] = (f"{info['prix']:.2f}".replace(".", ",")
                   if isinstance(info.get("prix"), (int, float)) else "")
    res["devise"] = info.get("devise", "") if res["prix"] else ""
    res["dispo"] = info.get("dispo", "")
    res["sku"] = info.get("sku", "") or ref
    res["gtin"] = info.get("gtin", "")
    res["description"] = info.get("description", "")
    res["specs"] = " | ".join(f"{k}: {v}" for k, v in (info.get("specs") or []))
    site = _site_marque(marque_t)
    res["site_marque"] = ("https://www." + site) if site else ""
    res["type_image"] = type_image
    res["requete_image"] = requete_image
    res["origine"] = origine

    if CONFIG.search_images and CONFIG.telecharger and images:
        if CONFIG.toutes_images:
            sous_dossier = CONFIG.dossier_images / (_nom_fichier(ref, ligne, "")
                                                    or f"produit_{ligne}")
            noms = []
            for im in images[: CONFIG.max_images]:
                nom, _err = telecharger_image(im["url"], sous_dossier, ref, ligne,
                                              forcer=CONFIG.force)
                if nom:
                    noms.append(nom)
            res["fichier_image"] = ", ".join(noms)
        else:
            nom, err = telecharger_image(images[0]["url"], CONFIG.dossier_images,
                                         ref, ligne, forcer=CONFIG.force)
            res["fichier_image"] = nom or (f"(error: {err})" if err else "")

    res["confiance"] = _indice_confiance(res, info, type_image, correspondance)

    # Statut lisible et honnête
    a_titre, a_image, a_prix = bool(titre), bool(images), bool(res["prix"])
    if a_titre and a_image:
        statut = "✅ complete" if a_prix else "✅ information + images"
    elif a_image:
        statut = "⚠️ image only (product page not found)"
    elif a_titre:
        statut = "⚠️ information without image"
    else:
        detail = info.get("erreur") or "no usable information"
        statut = f"❌ nothing found — {detail}"
    if type_image == "générique":
        statut = "⚠️ generic image (product not found)"
    elif type_image == "proche":
        statut = "⚠️ " + statut.lstrip("✅⚠️ ") + " · similar image"
    elif type_image == "à vérifier":
        statut = "⚠️ " + statut.lstrip("✅⚠️ ") + " · match needs verification"
    if info.get("page_listing"):
        statut = "⚠️ listing page — " + statut.lstrip("✅⚠️ ").lstrip()
    res["statut"] = statut
    if not CONFIG.search_characteristics:
        for cle in (
            "titre", "marque_trouvee", "url_finale", "prix", "devise",
            "dispo", "sku", "gtin", "description", "specs", "site_marque",
            "origine",
        ):
            res[cle] = ""
    _log(f"      {statut} · {len(images)} image(s) · confiance "
         f"{res['confiance']}/100 · {time.time()-debut:.1f}s")
    return res


# ======================================================================
#  Colonnes
# ======================================================================
ALIAS_COLONNES = {
    "ref": ["reference", "ref", "reference produit", "code", "code produit",
            "sku", "ean", "code article", "article", "no article", "id"],
    "designation": ["designation", "description", "produit", "libelle", "nom",
                    "nom produit", "titre", "intitule", "designation produit",
                    "libelle produit", "product", "name", "title"],
    "marque": ["marque", "brand", "fabricant", "marque fabricant",
               "manufacturer", "marque produit"],
    "modele": ["modele", "model", "modele produit", "reference modele",
               "ref modele", "model number", "numero de modele"],
    "url": ["url produit", "url", "lien", "lien produit", "page", "page produit",
            "url page", "lien fiche", "fiche produit", "product url", "link",
            "url source", "source"],
}

ALIAS_EXCLUS = {
    "ref": ["titre trouve", "titre", "description trouvee", "statut", "image"],
    "designation": ["categorie", "sous categorie", "statut", "image", "titre trouve"],
    "modele": ["marque", "brand", "fabricant"],
    "url": ["source image", "fichier image", "statut"],
}


def detecter_colonnes(entetes: list[str]) -> dict[str, int]:
    norm = [norm_entete(e) for e in entetes]
    cols: dict[str, int] = {}
    for role, alias in ALIAS_COLONNES.items():
        for a in alias:
            if a in norm and a not in ALIAS_EXCLUS.get(role, []):
                cols[role] = norm.index(a)
                break
    utilises = set(cols.values())
    for role, alias in ALIAS_COLONNES.items():
        if role in cols:
            continue
        for i, e in enumerate(norm):
            if i in utilises:
                continue
            if any(x in e for x in ALIAS_EXCLUS.get(role, [])):
                continue
            if any(e == a or (len(a) > 4 and a in e) for a in alias):
                cols[role] = i
                utilises.add(i)
                break
    return cols


def _trouver_ligne_entete(lignes: list[list]) -> int:
    meilleur, score_max = 0, 0
    for i, ligne in enumerate(lignes[:10]):
        cols = detecter_colonnes([str(c or "") for c in ligne])
        if len(cols) > score_max:
            meilleur, score_max = i, len(cols)
    return meilleur if score_max >= 2 else 0


# ======================================================================
#  Excel
# ======================================================================
class TableauExcel:
    def __init__(self, chemin, onglet=None, sortie=None, source_path=None):
        from openpyxl import load_workbook
        self.chemin = pathlib.Path(chemin).expanduser()
        self.sortie = pathlib.Path(sortie).expanduser() if sortie else self.chemin
        if self.sortie != self.chemin:
            self.sortie.parent.mkdir(parents=True, exist_ok=True)
            shutil.copy2(self.chemin, self.sortie)
        self.wb = load_workbook(self.sortie)
        self.ws = self.wb[onglet] if onglet else self.wb.worksheets[0]
        apercu = list(self.ws.iter_rows(min_row=1, max_row=min(10, self.ws.max_row),
                                        values_only=True))
        self.ligne_entete = _trouver_ligne_entete([list(l) for l in apercu]) + 1
        ligne = next(self.ws.iter_rows(min_row=self.ligne_entete,
                                       max_row=self.ligne_entete))
        self.entetes = [str(c.value or "") for c in ligne]
        self.indices = self._indices_source(
            load_workbook, source_path, onglet
        )
        self.colonnes_sortie: dict[str, int] = {}

    def _indices_source(self, load_workbook, source_path, onglet):
        if not source_path:
            return {role: i + 1 for role, i in
                    detecter_colonnes(self.entetes).items()}

        source = pathlib.Path(source_path).expanduser()
        source_wb = load_workbook(source, read_only=True, data_only=True)
        try:
            source_ws = source_wb[onglet] if onglet else source_wb.worksheets[0]
            rows = list(source_ws.iter_rows(
                min_row=1,
                max_row=min(10, source_ws.max_row),
                values_only=True,
            ))
        finally:
            source_wb.close()

        header_row = _trouver_ligne_entete([list(row) for row in rows]) + 1
        headers = [str(value or "") for value in rows[header_row - 1]]
        self.ligne_entete = header_row
        return {role: i + 1 for role, i in
                detecter_colonnes(headers).items()}

    def nb_lignes(self) -> int:
        return self.ws.max_row

    def valeur(self, ligne: int, col: int) -> str:
        v = self.ws.cell(row=ligne, column=col).value
        return "" if v is None else str(v)

    def lire(self, ligne: int) -> dict:
        def val(role):
            idx = self.indices.get(role)
            return self.valeur(ligne, idx) if idx else ""
        url = val("url").strip()
        # La colonne « Page » (numéro) ou un texte libre ne sont pas des URL.
        if url and not re.match(r"^(?:https?://|www\.)", url, re.I):
            url = ""
        return {"ref": val("ref").strip(),
                "designation": val("designation").strip(),
                "marque": val("marque").strip(),
                "modele": val("modele").strip(),
                "url": url}

    def ecrire_entete(self, col: int, titre: str):
        self.ws.cell(row=self.ligne_entete, column=col, value=titre)

    def ecrire(self, ligne: int, res: dict):
        for cle, col in self.colonnes_sortie.items():
            v = res.get(cle, "")
            if cle == "prix" and v:
                try:
                    v = float(str(v).replace(",", "."))
                except ValueError:
                    pass
            self.ws.cell(row=ligne, column=col, value=v if v != "" else None)

    def sauver(self):
        try:
            self.wb.save(self.sortie)
        except PermissionError:
            alt = self.sortie.with_name(
                self.sortie.stem + "_" + datetime.now().strftime("%H%M%S") +
                self.sortie.suffix)
            self.wb.save(alt)
            _log(f"⚠️ fichier ouvert ailleurs : sauvegarde dans {alt.name}")

    def preparer_sorties(self):
        self.colonnes_sortie = {}
        existantes = {norm_entete(h): i + 1 for i, h in enumerate(self.entetes)}
        prochaine = max(len(self.entetes), max(existantes.values(), default=0)) + 1
        for cle, titre in COLONNES_SORTIE:
            n = norm_entete(titre)
            if n in existantes:
                self.colonnes_sortie[cle] = existantes[n]
            else:
                self.colonnes_sortie[cle] = prochaine
                self.ecrire_entete(prochaine, titre)
                self.entetes.extend([""] * (prochaine - len(self.entetes) - 1))
                self.entetes.append(titre)
                existantes[n] = prochaine
                prochaine += 1

    def supprimer_colonnes_export(self) -> None:
        titres = dict(COLONNES_SORTIE)
        colonnes = [
            col
            for cle, col in self.colonnes_sortie.items()
            if titres.get(cle) in COLONNES_EXPORT_A_SUPPRIMER
        ]
        for col in sorted(colonnes, reverse=True):
            self.ws.delete_cols(col, 1)

    def deja_fait(self, ligne: int) -> bool:
        if CONFIG.force:
            return False
        col = self.colonnes_sortie.get("statut")
        return bool(col and str(self.valeur(ligne, col) or "").strip())


def _traiter_table(table: TableauExcel, etiquette: str = "") -> dict:
    table.preparer_sorties()
    total = table.nb_lignes()
    a_faire = []
    for ligne in range(table.ligne_entete + 1, total + 1):
        infos = table.lire(ligne)
        if not (infos["designation"] or infos["url"] or infos["ref"]
                or infos["modele"]):
            continue
        if table.deja_fait(ligne):
            continue
        a_faire.append(ligne)
        if CONFIG.limite and len(a_faire) >= CONFIG.limite:
            break

    _log(f"📋 {etiquette or 'Excel'} : {total - table.ligne_entete} ligne(s) · "
         f"{len(a_faire)} à traiter · {CONFIG.threads} en parallèle")
    _progress("start", total=len(a_faire), processed=0)
    if not a_faire:
        _log("✅ rien à faire (tout est déjà rempli — utiliser --force pour refaire)")
        table.supprimer_colonnes_export()
        table.sauver()
        _progress("done", total=0, processed=0, ok=0, ko=0, images=0,
                  stopped=False)
        return {"ok": 0, "ko": 0, "images": 0, "lignes": 0,
                "stopped": False}

    debut = time.time()
    ok = ko = nb_images = 0
    resume = {"complet": 0, "infos_images": 0, "image_seule": 0,
              "generique": 0, "autre": 0, "echec": 0}

    # Mémoïsation : deux lignes strictement identiques ne repartent pas sur le
    # réseau (fréquent dans les catalogues : doublons de référence/couleur).
    groupes: dict[tuple, dict] = {}
    for ligne in a_faire:
        infos = table.lire(ligne)
        cle = (infos["ref"].strip().lower(), infos["designation"].strip().lower(),
               infos["marque"].strip().lower(), infos["modele"].strip().lower(),
               infos["url"].strip().lower())
        if cle in groupes:
            groupes[cle]["lignes"].append(ligne)
        else:
            groupes[cle] = {"infos": infos, "lignes": [ligne]}
    doublons = len(a_faire) - len(groupes)
    if doublons:
        _log(f"♻️ {doublons} ligne(s) identique(s) : résultat réutilisé "
             f"sans nouvelle recherche")

    derniere_sauvegarde = time.time()
    lignes_traites: list[int] = []
    with ThreadPoolExecutor(max_workers=max(1, CONFIG.threads)) as ex:
        futures = {}
        for groupe in groupes.values():
            if CONFIG.stop_requested:
                break
            infos = groupe["infos"]
            futures[ex.submit(traiter_produit, infos["ref"], infos["designation"],
                              infos["marque"], infos["url"],
                              groupe["lignes"][0], infos["modele"])] = groupe
        faites = 0
        for fut in as_completed(futures):
            if CONFIG.stop_requested:
                for future in futures:
                    future.cancel()
                break
            groupe = futures[fut]
            lignes = groupe["lignes"]
            try:
                res = fut.result()
            except Exception as e:
                res = {cle: "" for cle, _ in COLONNES_SORTIE}
                res["statut"] = f"❌ erreur : {type(e).__name__}: {e}"
            for ligne in lignes:
                table.ecrire(ligne, res)
                lignes_traites.append(ligne)
                faites += 1
                if res.get("statut", "").startswith("❌"):
                    ko += 1
                    resume["echec"] += 1
                else:
                    ok += 1
                    st = res.get("statut", "")
                    if st.startswith("✅ complete"):
                        resume["complet"] += 1
                    elif st.startswith("✅"):
                        resume["infos_images"] += 1
                    elif "generic image" in st:
                        resume["generique"] += 1
                    elif "image only" in st:
                        resume["image_seule"] += 1
                    else:
                        resume["autre"] += 1
                try:
                    nb_images += int(res.get("nb_images") or 0)
                except ValueError:
                    pass
            ecoule = time.time() - debut
            reste = (len(a_faire) - faites) * ecoule / max(faites, 1)
            eta = (f" · reste ~{reste/60:.0f} min" if reste >= 60
                   else f" · reste ~{reste:.0f}s")
            suffixe = f" (+{len(lignes)-1} identique(s))" if len(lignes) > 1 else ""
            _log(f"  [{faites}/{len(a_faire)}] ligne {lignes[0]}{suffixe} · "
                 f"{(res.get('titre') or '—')[:50]} · {res.get('statut')}{eta}")
            _progress(
                "progress",
                total=len(a_faire),
                processed=faites,
                current=(res.get("titre") or res.get("statut") or
                         f"Ligne {lignes[0]}"),
                ok=ok,
                ko=ko,
                images=nb_images,
                ignored=max(0, len(a_faire) - faites),
            )
            maintenant = time.time()
            if (faites % 15 == 0 or
                    (CONFIG.sauvegarde_secondes and
                     maintenant - derniere_sauvegarde >= CONFIG.sauvegarde_secondes)):
                table.sauver()
                derniere_sauvegarde = maintenant
            if CONFIG.pause:
                time.sleep(CONFIG.pause)

    table.sauver()
    _cache_save()

    retry_result = _retraiter_confiance_zero(table, lignes_traites)
    ok = ko = nb_images = 0
    resume = {"complet": 0, "infos_images": 0, "image_seule": 0,
              "generique": 0, "autre": 0, "echec": 0}
    images_col = table.colonnes_sortie["nb_images"]
    statut_col = table.colonnes_sortie["statut"]
    for ligne in lignes_traites:
        statut = table.valeur(ligne, statut_col)
        if statut.startswith("❌"):
            ko += 1
            resume["echec"] += 1
        else:
            ok += 1
            if statut.startswith("✅ complete"):
                resume["complet"] += 1
            elif statut.startswith("✅"):
                resume["infos_images"] += 1
            elif "generic image" in statut:
                resume["generique"] += 1
            elif "image only" in statut:
                resume["image_seule"] += 1
            else:
                resume["autre"] += 1
        try:
            nb_images += int(table.valeur(ligne, images_col) or 0)
        except ValueError:
            pass

    _log(f"\n🏁 {faites} produit(s) : {ok} ✅ / {ko} ❌ · {nb_images} image(s) · "
         f"{(time.time()-debut)/60:.1f} min")
    _log(f"   complete {resume['complet']} · information+images "
         f"{resume['infos_images']} · image only {resume['image_seule']} · "
         f"generic {resume['generique']} · other {resume['autre']} · "
         f"errors {resume['echec']}")
    if _SANTE:
        _log(f"   moteurs : {_resume_sante()}")
    table.supprimer_colonnes_export()
    table.sauver()
    stopped = bool(CONFIG.stop_requested)
    _progress(
        "stopped" if stopped else "done",
        total=len(a_faire),
        processed=faites,
        ok=ok,
        ko=ko,
        images=nb_images,
        ignored=max(0, len(a_faire) - faites),
        stopped=stopped,
    )
    return {"ok": ok, "ko": ko, "images": nb_images, "lignes": faites,
            "resume": resume, "stopped": stopped,
            "retry_attempts": retry_result["attempts"],
            "retry_remaining": retry_result["remaining"]}


def _retraiter_confiance_zero(table: TableauExcel,
                              lignes: list[int]) -> dict:
    """Retente les lignes à confiance 0 après la fin du premier passage."""
    confiance_col = table.colonnes_sortie["confiance"]

    def confiance_zero(ligne: int) -> bool:
        valeur = table.valeur(ligne, confiance_col).strip()
        try:
            return bool(valeur) and float(valeur) == 0
        except ValueError:
            return False

    candidates = [ligne for ligne in lignes if confiance_zero(ligne)]
    attempts = 0
    while candidates and attempts < MAX_CONFIDENCE_RETRIES:
        if CONFIG.stop_requested:
            break
        attempts += 1
        _progress(
            "retry",
            total=len(candidates),
            processed=0,
            current=f"Retry {attempts}/{MAX_CONFIDENCE_RETRIES}",
            ok=0,
            ko=0,
            images=0,
            ignored=0,
        )
        resultats: dict[int, dict] = {}
        with ThreadPoolExecutor(max_workers=max(1, CONFIG.threads)) as ex:
            futures = {}
            for ligne in candidates:
                infos = table.lire(ligne)
                futures[ex.submit(
                    traiter_produit,
                    infos["ref"],
                    infos["designation"],
                    infos["marque"],
                    infos["url"],
                    ligne,
                    infos["modele"],
                )] = ligne
            faites = 0
            for fut in as_completed(futures):
                if CONFIG.stop_requested:
                    for future in futures:
                        future.cancel()
                    break
                ligne = futures[fut]
                try:
                    resultats[ligne] = fut.result()
                except Exception as exc:
                    resultats[ligne] = {
                        cle: "" for cle, _ in COLONNES_SORTIE
                    }
                    resultats[ligne]["confiance"] = 0
                    resultats[ligne]["statut"] = (
                        f"❌ retry error : {type(exc).__name__}: {exc}"
                    )
                faites += 1
                _progress(
                    "retry",
                    total=len(candidates),
                    processed=faites,
                    current=f"Retry {attempts}/{MAX_CONFIDENCE_RETRIES}",
                    ok=0,
                    ko=0,
                    images=0,
                    ignored=max(0, len(candidates) - faites),
                )
        for ligne, res in resultats.items():
            table.ecrire(ligne, res)
        table.sauver()
        candidates = [ligne for ligne in candidates
                      if confiance_zero(ligne)]
        if CONFIG.pause:
            time.sleep(CONFIG.pause)

    return {"attempts": attempts, "remaining": len(candidates)}


def traiter_excel(chemin, sortie=None, onglet=None, source_path=None) -> dict:
    table = TableauExcel(
        chemin,
        onglet=onglet,
        sortie=sortie,
        source_path=source_path,
    )
    _log(f"📄 {table.chemin.name} · feuille « {table.ws.title} » · "
         f"colonnes : {', '.join(table.indices) or 'aucune'}")
    if "designation" not in table.indices and "url" not in table.indices:
        raise SystemExit(
            "❌ No Designation / Product URL column detected.\n"
            "   Expected headers: Reference, Designation, Brand, Product URL.")
    return _traiter_table(table, table.chemin.name)


# ======================================================================
#  Rapport HTML + ZIP
# ======================================================================
def _echappe(t) -> str:
    return html_lib.escape(str(t or ""), quote=True)


def rapport_html(table: TableauExcel, chemin=None) -> str:
    chemin = pathlib.Path(chemin or CONFIG.dossier_travail / "rapport.html")
    table.preparer_sorties()      # retrouve les colonnes déjà écrites
    lignes = []
    for r in range(table.ligne_entete + 1, table.nb_lignes() + 1):
        infos = table.lire(r)
        if not (infos["designation"] or infos["url"]):
            continue
        img = table.valeur(r, table.colonnes_sortie["image_principale"])
        titre = table.valeur(r, table.colonnes_sortie["titre"])
        statut = table.valeur(r, table.colonnes_sortie["statut"])
        lien = table.valeur(r, table.colonnes_sortie["url_finale"])
        lignes.append(
            "<tr>"
            f"<td>{_echappe(infos['ref'])}</td>"
            f"<td>{_echappe(infos['designation'])}</td>"
            f"<td>{_echappe(titre)}</td>"
            f"<td>{('<img src=\"' + _echappe(img) + '\" loading=\"lazy\">') if img else ''}</td>"
            f"<td>{_echappe(statut)}</td>"
            f"<td>{('<a href=\"' + _echappe(lien) + '\">page</a>') if lien else ''}</td>"
            "</tr>")
    html = f"""<!doctype html><html lang="en"><meta charset="utf-8">
<title>Product report</title>
<style>
body{{font-family:system-ui,Arial;margin:24px;background:#fafafa;color:#222}}
table{{border-collapse:collapse;width:100%;background:#fff}}
th,td{{border:1px solid #ddd;padding:6px 8px;font-size:13px;vertical-align:top}}
th{{background:#f0f2f5;position:sticky;top:0}}
img{{height:90px;width:90px;object-fit:contain}}
tr:hover{{background:#f7fbff}}
</style>
<h2>Product report — {datetime.now():%d/%m/%Y %H:%M}</h2>
<p>{len(lignes)} row(s)</p>
<table><thead><tr><th>Reference</th><th>Designation</th><th>Found title</th>
<th>Image</th><th>Status</th><th>Page</th></tr></thead>
<tbody>{''.join(lignes)}</tbody></table></html>"""
    chemin.parent.mkdir(parents=True, exist_ok=True)
    chemin.write_text(html, "utf-8")
    _log(f"🖼️ rapport : {chemin}")
    return str(chemin)


def zipper_images(dossier=None, zip_path=None) -> str:
    dossier = pathlib.Path(dossier or CONFIG.dossier_images)
    if not dossier.exists():
        return ""
    zip_path = pathlib.Path(zip_path or CONFIG.dossier_travail /
                            f"images_{datetime.now():%Y%m%d_%H%M}.zip")
    with zipfile.ZipFile(zip_path, "w", zipfile.ZIP_DEFLATED) as z:
        for f in sorted(dossier.rglob("*")):
            if f.is_file():
                z.write(f, f.relative_to(dossier))
    _log(f"📦 {zip_path} ({zip_path.stat().st_size/1e6:.1f} Mo)")
    return str(zip_path)


# ======================================================================
#  CLI
# ======================================================================
def _arguments():
    p = argparse.ArgumentParser(
        description="Extract product information and images from a list (no API key).")
    p.add_argument("--input", "--excel", dest="excel",
                   help="input .xlsx / .xlsm file")
    p.add_argument("--output", "--sortie", dest="sortie",
                   help="output file (default: same file)")
    p.add_argument("--sheet", "--feuille", dest="feuille",
                   help="Excel worksheet name")
    p.add_argument("--designation", default="", help="single test: designation")
    p.add_argument("--reference", default="", help="single test: reference")
    p.add_argument("--brand", "--marque", dest="marque", default="",
                   help="single test: brand")
    p.add_argument("--model", "--modele", dest="modele", default="",
                   help="single test: model")
    p.add_argument("--url", default="", help="single test: product URL")
    p.add_argument("--threads", type=int, default=CONFIG.threads)
    p.add_argument("--verify-images", "--verif-images", dest="verif_images",
                   type=int, default=CONFIG.verif_images)
    p.add_argument("--max-images", type=int, default=CONFIG.max_images)
    p.add_argument("--max-pages", type=int, default=CONFIG.max_pages)
    p.add_argument("--limit", "--limite", dest="limite", type=int, default=0)
    p.add_argument("--download", "--telecharger", dest="telecharger",
                   action="store_true")
    p.add_argument("--all-images", "--toutes-images", dest="toutes_images",
                   action="store_true")
    p.add_argument("--image-folder", "--dossier-images", dest="dossier_images",
                   default="images")
    p.add_argument("--force", action="store_true")
    p.add_argument("--no-cache", "--sans-cache", dest="sans_cache",
                   action="store_true")
    p.add_argument("--report", "--rapport", dest="rapport",
                   action="store_true")
    p.add_argument("--zip", action="store_true")
    p.add_argument("--pause", type=float, default=0.0)
    p.add_argument("--timeout", type=int, default=CONFIG.timeout)
    p.add_argument("--fast", "--rapide", dest="rapide", action="store_true",
                   help="images first: skip text search (faster)")
    p.add_argument("--save", "--sauvegarde", dest="sauvegarde", type=float,
                   default=CONFIG.sauvegarde_secondes,
                   help="intermediate save every N seconds (0 = never)")
    p.add_argument("--quiet", "--silencieux", dest="silencieux",
                   action="store_true")
    return p


def _configurer(args):
    CONFIG.threads = max(1, args.threads)
    CONFIG.verif_images = max(0, args.verif_images)
    CONFIG.max_images = max(1, args.max_images)
    CONFIG.max_pages = max(1, args.max_pages)
    CONFIG.telecharger = bool(args.telecharger or args.toutes_images)
    CONFIG.toutes_images = bool(args.toutes_images)
    CONFIG.dossier_images = pathlib.Path(args.dossier_images)
    CONFIG.force = bool(args.force)
    CONFIG.limite = max(0, args.limite)
    CONFIG.pause = max(0.0, args.pause)
    CONFIG.timeout = max(5, args.timeout)
    CONFIG.use_cache = not args.sans_cache
    CONFIG.verbose = not args.silencieux
    CONFIG.rapide = bool(args.rapide)
    CONFIG.sauvegarde_secondes = max(0.0, args.sauvegarde)
    CONFIG.dossier_images.mkdir(parents=True, exist_ok=True)


def main(argv=None):
    args = _arguments().parse_args(argv)
    _configurer(args)

    if args.designation or args.reference or args.url:
        res = traiter_produit(args.reference, args.designation,
                              args.marque, args.url, 0, args.modele)
        print(json.dumps(res, ensure_ascii=False, indent=2))
        return 0

    if not args.excel:
        _arguments().print_help()
        return 2

    resultat = traiter_excel(args.excel, args.sortie, args.feuille)
    if args.rapport:
        rapport_html(TableauExcel(args.sortie or args.excel, onglet=args.feuille))
    if args.zip:
        zipper_images()
    return 0


if __name__ == "__main__":
    code = main()
    try:
        sys.stdout.flush()
        sys.stderr.flush()
    finally:
        # Des requêtes réseau abandonnées peuvent rester bloquées : on ne veut
        # pas que Python attende leur fin (2 min de délai inutile en fin de run).
        import os
        os._exit(code or 0)
