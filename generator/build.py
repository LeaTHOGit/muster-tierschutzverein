#!/usr/bin/env python3
"""
Tierschutz-Template generator.

Reads the tabs of an organisation's sheet (CSV files, or a Google Sheet) and
writes a finished static website in German. No cookies, no external requests.

    python build.py --sheet ../sample-org/sheet --photos ../sample-org/fotos --out ../sample-org/site
    python build.py --sheet-id <GOOGLE_SHEET_ID> --photos ./fotos --out ./site

The build STOPS (exit code 1) when required fields are missing, the IBAN is
invalid, or the organisation has not confirmed its legal texts.
Use --draft to build anyway with yellow placeholders (never publish a draft).
"""
import os
import hashlib
import argparse
import csv
import datetime as dt
import html
import io
import re
import shutil
import sys
import urllib.parse
import urllib.request
from pathlib import Path

try:
    import segno
except ImportError:  # the GiroCode is optional
    segno = None
try:
    from PIL import Image, ImageOps
except ImportError:
    Image = None

HERE = Path(__file__).resolve().parent
TODAY = dt.date.today()
MONTHS = ["Januar", "Februar", "März", "April", "Mai", "Juni", "Juli",
          "August", "September", "Oktober", "November", "Dezember"]
TABS = ["Verein", "Hunde", "Vermittelt", "Team", "Termine", "Ablauf", "FAQ", "Patenschaften"]

ERRORS: list[str] = []
WARNINGS: list[str] = []


# ---------------------------------------------------------------- helpers
def norm(s: str) -> str:
    s = (s or "").strip().lower()
    for a, b in (("ä", "ae"), ("ö", "oe"), ("ü", "ue"), ("ß", "ss")):
        s = s.replace(a, b)
    return re.sub(r"[^a-z0-9]+", "_", s).strip("_")


def esc(s) -> str:
    return html.escape(str(s or ""), quote=True)


def photo_viewer(photos: list, name: str) -> str:
    """Grossansicht: Foto antippen, dann wischen oder mit Pfeilen durch alle Fotos."""
    slides = "".join(f'<div class="slide"><img src="../{p}" alt="Foto {k} von {len(photos)}: {esc(name)}" loading="lazy"></div>'
                     for k, p in enumerate(photos, start=1))
    nav = ('<button type="button" class="vbtn prev" aria-label="Voriges Foto">‹</button>'
           '<button type="button" class="vbtn next" aria-label="Nächstes Foto">›</button>'
           '<p class="vcount" aria-live="polite"></p>') if len(photos) > 1 else ""
    return (f'<dialog class="viewer" aria-label="Fotos von {esc(name)}"><div class="strip">{slides}</div>'
            f'<button type="button" class="vbtn close" aria-label="Schließen">×</button>{nav}</dialog>' + VIEWER_JS)


VIEWER_JS = """<script>
(function(){
var d=document.querySelector('.viewer');if(!d||!d.showModal)return;
var s=d.querySelector('.strip'),c=d.querySelector('.vcount'),n=s.children.length,i=0;
function label(){if(c)c.textContent=(i+1)+' / '+n}
function go(k,how){i=(k+n)%n;s.scrollTo({left:i*s.clientWidth,behavior:how||'smooth'});label()}
document.querySelectorAll('[data-shot]').forEach(function(a){a.addEventListener('click',function(e){
e.preventDefault();d.showModal();go(+a.dataset.shot,'instant')})});
s.addEventListener('scroll',function(){var k=Math.round(s.scrollLeft/s.clientWidth);if(k!==i){i=k;label()}});
d.addEventListener('click',function(e){var t=e.target;
if(t.closest('.prev'))go(i-1);else if(t.closest('.next'))go(i+1);
else if(t.closest('.close')||t.className==='slide')d.close()});
d.addEventListener('keydown',function(e){if(e.key==='ArrowLeft')go(i-1);if(e.key==='ArrowRight')go(i+1)});
})();
</script>"""


def slugify(s: str) -> str:
    return norm(s).replace("_", "-") or "hund"


def yes(s) -> bool:
    return norm(s) in ("ja", "yes", "true", "1", "x")


def parse_date(s):
    s = (s or "").strip()
    for fmt in ("%Y-%m-%d", "%d.%m.%Y"):
        try:
            return dt.datetime.strptime(s, fmt).date()
        except ValueError:
            pass
    return None


def de_date(d: dt.date) -> str:
    return f"{d.day}. {MONTHS[d.month - 1]} {d.year}"


def paragraphs(text: str) -> str:
    parts = [p.strip() for p in re.split(r"\n\s*\n", text or "") if p.strip()]
    return "".join(f"<p>{esc(p)}</p>" for p in parts)


def accent(text: str) -> str:
    return re.sub(r"\*(.+?)\*", r"<em>\1</em>", esc(text))


def read_csv_text(text: str) -> list[dict]:
    rows = list(csv.reader(io.StringIO(text.lstrip("\ufeff"))))
    if not rows:
        return []
    header = [norm(h) for h in rows[0]]
    out = []
    for r in rows[1:]:
        if not any(c.strip() for c in r):
            continue
        out.append({header[i]: (r[i].strip() if i < len(r) else "") for i in range(len(header)) if header[i]})
    return out


def load_tab(name: str, sheet_dir: Path | None, sheet_id: str | None) -> list[dict]:
    if sheet_dir:
        p = sheet_dir / f"{name}.csv"
        if not p.exists():
            return []
        return read_csv_text(p.read_text(encoding="utf-8"))
    url = ("https://docs.google.com/spreadsheets/d/%s/gviz/tq?tqx=out:csv&headers=1&sheet=%s"
           % (sheet_id, urllib.parse.quote(name)))
    try:
        req = urllib.request.Request(url, headers={"User-Agent": "tierschutz-template-build"})
        with urllib.request.urlopen(req, timeout=30) as r:
            return read_csv_text(r.read().decode("utf-8"))
    except Exception as e:  # noqa: BLE001
        WARNINGS.append(f"Tab {name} konnte nicht geladen werden: {e}")
        return []


def iban_ok(iban: str) -> bool:
    s = re.sub(r"\s+", "", iban or "").upper()
    if not re.fullmatch(r"[A-Z]{2}\d{2}[A-Z0-9]{10,30}", s):
        return False
    t = s[4:] + s[:4]
    num = "".join(str(int(c, 36)) for c in t)
    return int(num) % 97 == 1


def iban_pretty(iban: str) -> str:
    s = re.sub(r"\s+", "", iban or "").upper()
    return " ".join(s[i:i + 4] for i in range(0, len(s), 4))


# ----------------------------------------------------------------- photos
# Neue Gestaltung = neue Adresse, damit Browser keine alte style.css aus dem Zwischenspeicher nehmen
CSS_VERSION = hashlib.sha256((Path(__file__).resolve().parent / "assets" / "style.css").read_bytes()).hexdigest()[:8]


class Photos:
    def __init__(self, photo_dir: Path | None, out_dir: Path, cache_dir: Path):
        self.photo_dir = photo_dir
        self.img_dir = out_dir / "img"
        self.cache = cache_dir
        self.img_dir.mkdir(parents=True, exist_ok=True)
        self.cache.mkdir(parents=True, exist_ok=True)
        self.done: dict[str, str | None] = {}

    @staticmethod
    def _fix_drive(url: str) -> str:
        m = re.search(r"drive\.google\.com/file/d/([\w-]+)", url) or re.search(r"[?&]id=([\w-]+)", url)
        if "drive.google.com" in url and m:
            return f"https://drive.google.com/uc?export=download&id={m.group(1)}"
        return url

    def logo(self, value: str) -> str | None:
        """Wie get, aber als PNG, damit ein durchsichtiger Hintergrund durchsichtig bleibt."""
        jpg = self.get(value, "logo", "Logo")
        if not jpg:
            return None
        src = self.cache / "logo.src" if re.match(r"https?://", value.strip()) else (self.photo_dir or Path(".")) / value.strip()
        im = ImageOps.exif_transpose(Image.open(src)).convert("RGBA")
        im.thumbnail((240, 240))
        (self.img_dir / "logo.jpg").unlink()
        im.save(self.img_dir / "logo.png", "PNG", optimize=True)
        return "img/logo.png"

    VIDEO_MAX_MB = 40

    def video(self, value: str, stem: str, what: str) -> str | None:
        """Kopiert ein Video aus Drive oder dem Fotoordner in die Seite. Gibt 'video/<datei>' zurück oder None."""
        try:
            limit = self.VIDEO_MAX_MB * 1024 * 1024
            if re.match(r"https?://", value):
                req = urllib.request.Request(self._fix_drive(value), headers={"User-Agent": "tierschutz-template-build"})
                with urllib.request.urlopen(req, timeout=120) as r:
                    data = r.read(limit + 1)
            else:
                with open((self.photo_dir or Path(".")) / value, "rb") as f:
                    data = f.read(limit + 1)
            if len(data) > limit:
                raise ValueError(f"größer als {self.VIDEO_MAX_MB} MB, bitte kürzen")
            if data[4:8] == b"ftyp":
                ext = "mp4"
            elif data[:4] == bytes.fromhex("1a45dfa3"):
                ext = "webm"
            else:
                raise ValueError("keine Videodatei (ist die Datei in Drive für alle mit dem Link freigegeben?)")
            folder = self.img_dir.parent / "video"
            folder.mkdir(exist_ok=True)
            name = f"{slugify(stem)}.{ext}"
            (folder / name).write_bytes(data)
            return f"video/{name}"
        except Exception as e:  # noqa: BLE001
            WARNINGS.append(f"Video für {what} wird nicht abgespielt: {e}")
            return None

    def get(self, value: str, stem: str, what: str) -> str | None:
        """Returns 'img/<file>.jpg' (relative to site root) or None."""
        value = (value or "").strip()
        if not value:
            return None
        key = f"{value}|{stem}"
        if key in self.done:
            return self.done[key]
        result = None
        try:
            if Image is None:
                raise RuntimeError("Pillow fehlt")
            if re.match(r"https?://", value):
                src = self.cache / (slugify(stem) + ".src")
                req = urllib.request.Request(self._fix_drive(value), headers={"User-Agent": "tierschutz-template-build"})
                with urllib.request.urlopen(req, timeout=40) as r:
                    src.write_bytes(r.read())
            else:
                src = (self.photo_dir or Path(".")) / value
                if not src.exists():
                    raise FileNotFoundError(f"Datei {value} nicht im Fotoordner")
            im = Image.open(src)
            im = ImageOps.exif_transpose(im).convert("RGB")
            im.thumbnail((1400, 1400))
            name = slugify(stem) + ".jpg"
            im.save(self.img_dir / name, "JPEG", quality=82, optimize=True, progressive=True)
            result = f"img/{name}"
        except Exception as e:  # noqa: BLE001
            WARNINGS.append(f"Foto für {what} nicht verwendet ({value}): {e}")
        self.done[key] = result
        return result


# ------------------------------------------------------------------- site
class Site:
    def __init__(self, args):
        self.args = args
        self.out = Path(args.out).resolve()
        self.sheet_dir = Path(args.sheet).resolve() if args.sheet else None
        t = {n: load_tab(n, self.sheet_dir, args.sheet_id) for n in TABS}
        failed = [w for w in WARNINGS if "konnte nicht geladen werden" in w]
        if failed and not args.draft:
            sys.exit("Die Seite wurde NICHT gebaut, die Tabelle war nicht vollständig erreichbar:\n - " + "\n - ".join(failed))
        self.tabs = t
        self.v = {r.get("feld", "").strip(): r.get("wert", "").strip() for r in t["Verein"] if r.get("feld")}
        self.draft = args.draft
        self.sample = yes(self.v.get("beispielseite"))
        self.photos: Photos | None = None

    # ---- config access
    def V(self, key, default=""):
        return self.v.get(key, default).strip() or default

    def need(self, key, label=None):
        val = self.V(key)
        if not val:
            msg = f"Verein: Feld '{key}' fehlt" + (f" ({label})" if label else "")
            (WARNINGS if self.draft else ERRORS).append(msg)
            return f'<span class="draft-ph">[{esc(label or key)}]</span>' if self.draft else ""
        return esc(val)

    # ---- validation
    def validate(self):
        for key, label in [
            ("name", "Name des Vereins"), ("email", "E-Mail"),
            ("anschrift_strasse", "Straße und Hausnummer"), ("anschrift_plz_ort", "PLZ und Ort"),
            ("vertreten_durch", "vertretungsberechtigte Person"), ("registergericht", "Registergericht"),
            ("registernummer", "Registernummer"), ("verantwortlich", "verantwortlich für den Inhalt"),
            ("hero_titel", "Überschrift"), ("hero_text", "Einleitungstext"),
            ("hosting_anbieter", "Hosting-Anbieter"),
        ]:
            if not self.V(key):
                (WARNINGS if self.draft else ERRORS).append(f"Verein: Feld '{key}' fehlt ({label})")
        iban = self.V("iban")
        if not iban:
            (WARNINGS if self.draft else ERRORS).append("Verein: Feld 'iban' fehlt")
        elif not iban_ok(iban):
            ERRORS.append(f"Verein: Die IBAN '{iban}' ist ungültig (Prüfziffer stimmt nicht). Bitte nochmal prüfen.")
        if not self.V("kontoinhaber"):
            (WARNINGS if self.draft else ERRORS).append("Verein: Feld 'kontoinhaber' fehlt")
        if not yes(self.V("rechtstexte_geprueft")):
            msg = ("Impressum und Datenschutz sind noch nicht vom Verein bestätigt "
                   "(Feld 'rechtstexte_geprueft' muss 'ja' sein).")
            if self.sample or self.draft:
                WARNINGS.append(msg + " Bei der Beispielseite oder im Entwurf ist das erlaubt.")
            else:
                ERRORS.append(msg)
        left = []
        marks = ("beispieltext", "mustermann", "muster-tierschutz", "@example.", "de89 3704 0044 0532 0130 00", "de89370400440532013000")
        for tab, rows in self.tabs.items():
            for n, r in enumerate(rows, start=2):
                if tab == "Verein" and r.get("feld") == "beispielseite":
                    continue
                if any(m in str(v).lower() for v in r.values() for m in marks):
                    left.append(f"{tab}: {r.get('feld') or 'Zeile ' + str(n)}")
        if left and not self.sample:
            (WARNINGS if self.draft else ERRORS).append("Noch Beispielangaben ersetzen in: " + ", ".join(left))
        if not self.tabs["Ablauf"]:
            WARNINGS.append("Tab Ablauf ist leer: der Abschnitt zur Adoption wird nicht angezeigt.")
        for r in self.tabs["Hunde"]:
            if r.get("name") and not parse_date(r.get("aktualisiert")):
                (WARNINGS if self.draft else ERRORS).append(
                    f"Hunde: '{r.get('name')}' hat kein gültiges Datum in der Spalte Aktualisiert (Format 2026-12-31)")

    # ---- dogs
    def prepare_dogs(self):
        stale_days = int(self.V("veraltet_nach_tagen", "60") or 60)
        mode = norm(self.V("veraltet_modus", "hinweis"))
        dogs, arrived_from_dogs = [], []
        seen = set()
        for i, r in enumerate(self.tabs["Hunde"]):
            name = r.get("name", "").strip()
            if not name:
                continue
            slug = slugify(name)
            n = 2
            while slug in seen:
                slug = f"{slugify(name)}-{n}"
                n += 1
            seen.add(slug)
            status = norm(r.get("status"))
            d = dict(r)
            d["slug"] = slug
            d["tint"] = f"t{i % 4 + 1}"
            upd = parse_date(r.get("aktualisiert"))
            d["upd"] = upd
            if status.startswith("vermittelt"):
                arrived_from_dogs.append(d)
                continue
            d["stale"] = bool(upd and (TODAY - upd).days > stale_days)
            if d["stale"] and mode == "ausblenden":
                WARNINGS.append(f"Hund '{name}' wird ausgeblendet (seit {stale_days} Tagen nicht aktualisiert).")
                continue
            if "reserv" in status:
                d["label"], d["cls"], d["where"], d["ready"] = "Reserviert", "res", self.where(r), False
            elif "deutschland" in status:
                d["label"], d["cls"], d["where"], d["ready"] = "Schon in Deutschland", "go", "de", False
            elif "bereit" in status:
                d["label"], d["cls"], d["where"], d["ready"] = "Ausreisebereit", "go", "ausland", True
            else:
                ausr = r.get("ausreise", "").strip()
                d["label"] = f"Ausreise {ausr}" if ausr else (r.get("status") or "Ausreise geplant")
                d["cls"], d["where"], d["ready"] = "plan", "ausland", False
            sz = norm(r.get("groesse"))
            d["size"] = "klein" if sz.startswith("klein") else "mittel" if sz.startswith("mittel") else "gross" if sz.startswith("gro") else ""
            d["photo"] = self.photos.get(r.get("foto"), "hund-" + slug, f"Hund {name}")
            d["photo_thumb"] = d["photo"]
            d["age"] = self.age_group(r)
            if norm(d.get("groesse")) == "mittel":
                d["groesse"] = "mittelgroß"
            d["foster"] = "pflege" in norm(r.get("standort"))
            more = [u for u in re.split(r"[\s,;]+", r.get("weitere_fotos") or "") if u]
            d["photos_more"] = [p for p in (self.photos.get(u, f"hund-{slug}-{k}", f"Hund {name}, Foto {k}")
                                            for k, u in enumerate(more[:8], start=2)) if p]
            u = (r.get("dringend") or "").strip()
            d["urgent"] = bool(u) and norm(u) not in ("nein", "-", "0") and d["cls"] != "res"
            d["urgent_why"] = "" if norm(u) in ("ja", "x", "1") else u
            dogs.append(d)
        dogs.sort(key=lambda d: (not d["photo"], not d["urgent"]))  # mit Foto zuerst, davon dringende vorn
        self.dogs = dogs
        self.arrived_from_dogs = arrived_from_dogs

    AGES = (("welpe", "Welpen"), ("erwachsen", "Erwachsene"), ("senior", "Senioren"))

    def age_group(self, r):
        # Spalte Altersgruppe gewinnt, sonst aus dem Alter abgelesen ("8 Monate", "2 Jahre")
        g = norm(r.get("altersgruppe"))
        for key, start in (("welpe", "welp"), ("erwachsen", "erwachs"), ("senior", "senior")):
            if g.startswith(start):
                return key
        a = norm(r.get("alter"))
        if "welpe" in a or "woche" in a:
            return "welpe"
        if "senior" in a:
            return "senior"
        m = re.search(r"\d+(?:[.,]\d+)?", a)
        if not m:
            return ""
        years = float(m.group(0).replace(",", "."))
        if "monat" in a:
            years /= 12
        if years < 1:
            return "welpe"
        senior = float(self.V("senior_ab_jahren", "8") or 8)
        return "senior" if years >= senior else "erwachsen"

    def T(self, key, default):
        # Jede Überschrift kann im Tab Verein mit dem Feld text_<key> überschrieben werden
        return esc(self.V("text_" + key) or default)

    @staticmethod
    def where(r):
        s = norm(r.get("standort"))
        return "de" if ("deutschland" in s or "nuernberg" in s) and "tierheim in" not in s else "ausland"

    # ---- shared pieces
    # Feld im Tab Verein -> CSS-Variablen
    COLOURS = {"farbe_haupt": ("--orange",), "farbe_akzent": ("--olive",), "farbe_hintergrund": ("--cream",), "farbe_text": ("--ink", "--cocoa")}

    def colour(self, key):
        v = self.V(key).strip()
        if v and not re.fullmatch(r"#[0-9a-fA-F]{6}", v):
            msg = f"Verein: '{key}' muss ein Farbcode wie #AE5526 sein, nicht '{v}'"
            if msg not in WARNINGS:
                WARNINGS.append(msg)
            return ""
        return v

    def theme(self):
        css = "".join(f"{var}:{self.colour(k)};" for k, names in self.COLOURS.items() if self.colour(k) for var in names)
        return f"<style>:root{{{css}}}</style>" if css else ""

    def logo_svg(self):
        value = self.V("logo")
        if value and not hasattr(self, "_logo"):
            self._logo = self.photos.logo(value)
        if value and self._logo:
            return f'<img src="{{rel}}{self._logo}" alt="">'
        return '<svg><use href="#paw"/></svg>'

    SYMBOLS = ('<svg width="0" height="0" style="position:absolute"><defs>'
               '<symbol id="paw" viewBox="0 0 64 64"><ellipse cx="14" cy="26" rx="7" ry="9"/><ellipse cx="29" cy="14" rx="7" ry="10"/>'
               '<ellipse cx="46" cy="16" rx="7" ry="10"/><ellipse cx="57" cy="31" rx="6" ry="8.5"/>'
               '<path d="M32 30c-9 0-19 11-19 19 0 6 5 9 11 9 4 0 5-2 8-2s4 2 8 2c6 0 11-3 11-9 0-8-10-19-19-19z"/></symbol>'
               '<symbol id="person" viewBox="0 0 64 64"><circle cx="32" cy="22" r="12"/><path d="M8 60c0-15 10-24 24-24s24 9 24 24z"/></symbol>'
               '</defs></svg>')

    def mail(self, subject, body=""):
        q = "subject=" + urllib.parse.quote(subject)
        if body:
            q += "&body=" + urllib.parse.quote(body)
        return f"mailto:{self.V('email')}?{q}"

    def whatsapp(self, text):
        num = re.sub(r"\D", "", self.V("whatsapp"))
        return f"https://wa.me/{num}?text={urllib.parse.quote(text)}" if num else ""

    def form_url(self, dog, field="anfrage_formular"):
        # Im Link darf HUND stehen; dort wird der Name des Hundes eingesetzt (vorausgefülltes Feld)
        url = self.V(field).strip()
        return url.replace("HUND", urllib.parse.quote(dog)) if url.startswith("https://") else ""

    def pic(self, d, rel, size_note=""):
        inner = ""
        if d.get("photo"):
            inner = f'<img src="{rel}{d["photo"]}" alt="Foto von {esc(d["name"])}" loading="lazy">'
        else:
            inner = '<svg><use href="#paw"/></svg>'
        return inner

    def layout(self, title, desc, body, rel="", og_image=None, canonical_path=""):
        name = esc(self.V("name", "Tierschutzverein"))
        domain = self.V("domain").rstrip("/")
        og = ""
        if domain:
            og += f'<link rel="canonical" href="{esc(domain + "/" + canonical_path)}">'
            og += f'<meta property="og:url" content="{esc(domain + "/" + canonical_path)}">'
            if og_image:
                og += f'<meta property="og:image" content="{esc(domain + "/" + og_image)}">'
        og += f'<meta property="og:title" content="{esc(title)}"><meta property="og:description" content="{esc(desc)}"><meta property="og:type" content="website"><meta property="og:locale" content="de_DE">'
        sample = '<div class="notice sample">Beispielseite mit erfundenen Daten. So sieht eine fertige Seite aus.</div>' if self.sample else ""
        nav = self.nav(rel)
        social = "".join(f'<a href="{esc(self.V(k))}" rel="noopener">{l}</a>'
                         for k, l in (("instagram", "Instagram"), ("facebook", "Facebook")) if self.V(k))
        social = f'<div><b>Folgt uns</b>{social}</div>' if social else ""
        footer = (f'<footer><div class="wrap cols"><div class="logo"><i>{self.logo_svg().replace("{rel}", rel)}</i><span>{name}</span></div>'
                  f'<div><b>Schreib uns</b><a href="{esc(self.mail("Frage"))}">{esc(self.V("email"))}</a></div>{social}'
                  f'<p class="claim">{self.T("footer_spruch", "Jeder Hund verdient ein Zuhause.")}</p></div>'
                  f'<div class="wrap legal-line"><a href="{rel}impressum.html">Impressum</a><a href="{rel}datenschutz.html">Datenschutz</a>'
                  f'<span>Diese Seite nutzt keine Cookies und keine Tracker.</span></div></footer>')
        # Beispielseiten sollen nicht in Suchmaschinen auftauchen
        noindex = '<meta name="robots" content="noindex">' if self.sample else ""
        return f'''<!DOCTYPE html>
<html lang="de"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width, initial-scale=1">
<title>{esc(title)}</title><meta name="description" content="{esc(desc)}">
<link rel="icon" href="{rel}favicon.svg" type="image/svg+xml"><link rel="stylesheet" href="{rel}style.css?v={CSS_VERSION}">{og}{noindex}{self.theme()}
</head><body>{self.SYMBOLS}{sample}{nav}{body}{footer}
<script>
(function(){{
 var age='', box=document.querySelector('.filters'); if(!box) return;
 function apply(){{
  var sels=[].map.call(box.querySelectorAll('[data-sel]'),function(x){{return x.value}}).filter(Boolean);
  var shown=0;
  box.querySelectorAll('[data-flag].on').forEach(function(x){{sels.push(x.dataset.flag)}});
  document.querySelectorAll('[data-dog]').forEach(function(d){{
   var ok=(!age||d.dataset.age===age)&&
    sels.every(function(v){{var p=v.split(':');return d.getAttribute('data-'+p[0])===p[1]}});
   d.classList.toggle('hidden',!ok); if(ok) shown++;}});
  document.querySelector('.empty').classList.toggle('hidden',shown>0);
 }}
 box.addEventListener('click',function(e){{var f=e.target.closest('[data-flag]');
  if(f){{f.classList.toggle('on');f.setAttribute('aria-pressed',f.classList.contains('on'));apply();return;}}
  var c=e.target.closest('[data-age-f]'); if(!c) return;
  age=c.dataset.ageF; box.querySelectorAll('[data-age-f]').forEach(function(x){{x.classList.toggle('on',x===c);x.setAttribute('aria-pressed',x===c)}}); apply();}});
 box.addEventListener('change',apply);
}})();
var menu=document.querySelector('.menu');
if(menu) menu.addEventListener('click',function(e){{if(e.target.closest('a')) menu.open=false}});
</script></body></html>'''

    ICONS = {
        "heart": '<path d="M12 20.5S3 15 3 8.8C3 6 5.1 4 7.6 4c1.8 0 3.4 1 4.4 2.6C13 5 14.600 4 16.400 4 18.900 4 21 6 21 8.8c0 6.200-9 11.700-9 11.700z"/>',
        "home": '<path d="M3 11 12 3.500 21 11"/><path d="M5.500 9.500V20.500h13V9.500"/><path d="M10 20.500v-6h4v6"/>',
        "give": '<path d="M3 14.500h3.500l5 1.500c1.500.5 1.200 2.500-.5 2.500H8"/><path d="M6.500 20.500 13 21.500l8-4c.9-1-.2-2.600-1.700-2L14.500 17"/><path d="M14.500 11.500S10 9 10 6.200C10 4.800 11 3.800 12.300 3.800c.9 0 1.700.5 2.200 1.300.5-.8 1.300-1.300 2.200-1.300C18 3.800 19 4.800 19 6.200c0 2.800-4.500 5.300-4.500 5.300z"/>',
        "book": '<path d="M12 6.500C10 4.800 7 4.500 3 5v13.500c4-.5 7-.2 9 1.500 2-1.700 5-2 9-1.500V5c-4-.5-7-.2-9 1.500z"/><path d="M12 6.500V20"/>',
    }

    def icon(self, name):
        return f'<svg class="ico" width="24" height="24" viewBox="0 0 24 24" aria-hidden="true">{self.ICONS[name]}</svg>'

    def nav(self, rel):
        home = f"{rel}index.html"
        links = []
        if self.show_dogs:
            links.append(("Adoptieren", f"{rel}hunde.html"))
        if self.V("pflege_text"):
            links.append(("Pflegestelle", self.mail("Pflegestelle werden")))
        links.append(("Unterstützen", home + "#spenden"))
        if self.mission_points():
            links.append(("Mission", home + "#mission"))
        if self.has_people:
            links.append(("Über uns", home + "#menschen"))
        links.append(("Kontakt", home + "#kontakt"))
        items = "".join(f'<a href="{esc(h)}">{t}</a>' for t, h in links)
        return (f'<nav><div class="wrap"><a class="logo" href="{home}"><i>{self.logo_svg().replace("{rel}", rel)}</i><span>{esc(self.V("name", "Tierschutzverein"))}</span></a>'
                f'<div class="links">{items}</div><details class="menu"><summary>Menü</summary><div>{items}</div></details>'
                f'<a class="btn small donate" href="{home}#spenden">{self.icon("heart")}Spenden</a></div></nav>')

    # ---- sections
    def wide_photos(self):
        # Fotos nach Querformat sortiert, damit Titelbild und Spendenbanner gut passen
        from PIL import Image
        found = []
        for d in self.arrived_from_dogs + self.dogs:
            if d.get("photo"):
                found.append(d["photo"])
        for i, r in enumerate(self.tabs["Vermittelt"]):
            if r.get("name") and r.get("foto"):
                img = self.photos.get(r.get("foto"), "angekommen-" + slugify(r["name"]), f"Angekommen {r['name']}")
                if img:
                    found.append(img)
        def ratio(path):
            with Image.open(self.out / path) as im:
                return im.width / im.height
        return sorted(dict.fromkeys(found), key=ratio, reverse=True)

    def sec_hero(self):
        photos = self.wide_photos()
        own = self.photos.get(self.V("hero_foto"), "hero", "Startseite")
        img = own or (photos[0] if photos else "")
        if norm(self.V("hero_layout")) == "text":
            own = img = ""
        cta = (f'<a class="btn light" href="hunde.html">Unsere Hunde ansehen →</a>' if self.show_dogs
               else '<a class="btn light" href="#spenden">Mit einer Spende helfen →</a>')
        art = f'<img src="{img}" alt="">' if img else ""
        wave = '<svg class="wave {}" width="100%" height="34" viewBox="0 0 1440 40" preserveAspectRatio="none" aria-hidden="true"><path d="{}"/></svg>'
        spark = '<svg class="spark" width="48" height="48" viewBox="0 0 60 60" aria-hidden="true"><path d="M14 8 24 26M4 28l17 9M34 4l-1 17"/></svg>'
        return (f'<header class="lead-hero{" wide" if own else ""}{"" if art else " noimg"}">{art}'
                + wave.format("top", "M0 0H1440V8C1120 40 760 0 430 18 250 28 110 34 0 30Z")
                + f'<div class="wrap"><div class="txt">{spark}<h1>{accent(self.V("hero_titel"))}</h1>'
                  f'<p>{esc(self.V("hero_text"))}</p>{cta}</div></div>'
                + wave.format("bottom", "M0 40H1440V14C1180 -8 860 34 520 22 300 14 130 2 0 16Z")
                + '</header>')

    def sec_ways(self):
        ways = []
        if self.show_dogs:
            ways.append(("home", "Adoptieren", "Finde den Hund, der zu dir passt, und gib ihm ein Zuhause.", "hunde.html"))
        if self.V("pflege_text"):
            ways.append(("heart", "Pflegestelle", "Nimm einen Hund auf Zeit auf und hilf ihm beim Ankommen.", self.mail("Pflegestelle werden")))
        ways.append(("give", "Unterstützen", "Hilf mit einer Spende, einer Patenschaft oder als Mitglied.", "#spenden"))
        if self.tabs["Ablauf"]:
            ways.append(("book", "Ablauf", "So läuft eine Adoption Schritt für Schritt ab.", "#ablauf"))
        cols = "".join(f'<a class="way" href="{esc(h)}">{self.icon(i)}<h3>{t}</h3><p>{x}</p></a>' for i, t, x, h in ways)
        return f'<div class="wrap ways">{cols}</div>'

    def sec_teaser(self):
        if not self.show_dogs:
            return self.sec_dogs_off()
        if not self.dogs:
            return self.sec_dogs()
        order = sorted(self.dogs, key=lambda d: (not d["photo"], d["cls"] == "res"))  # mit Foto, nicht reserviert zuerst
        # Gibt es mehr als vier Hunde, zeigt die vierte Karte an, wie viele noch warten
        pick, rest = (order[:3], order[3:]) if len(order) > 4 else (order, [])
        cards = "".join(self.dog_card(d) for d in pick)
        if rest:
            faces = "".join(f'<img src="{d["photo"]}" alt="" loading="lazy">' for d in rest[:3] if d["photo"])
            faces = f'<span class="faces" aria-hidden="true">{faces}</span>' if faces else ""
            cards += (f'<a class="card more-card" href="hunde.html">{faces}<b>+{len(rest)}</b>'
                      f'<span>weitere Hunde warten</span><em>Alle {len(order)} Hunde ansehen →</em></a>')
        return (f'<section id="hunde" class="teaser"><div class="wrap"><div class="head"><div>'
                f'<h2>{self.T("teaser_titel", "Auf der Suche nach einem Zuhause")}</h2>'
                f'<p>{esc(self.V("hunde_intro"))}</p></div><a class="btn ghost" href="hunde.html">Alle Hunde ansehen →</a></div>'
                f'<div class="grid">{cards}</div></div></section>')

    def sec_banner(self):
        photos = self.wide_photos()
        own = self.photos.get(self.V("spenden_foto"), "banner", "Spendenbanner")
        img = own or (photos[1] if len(photos) > 1 else "")
        art = f'<img src="{img}" alt="" loading="lazy">' if img else ""
        text = esc(self.V("banner_text", "Deine Unterstützung hilft uns, Hunde zu versorgen und ein Zuhause für sie zu finden."))
        return (f'<div class="wrap"><div class="banner{" own" if own else ""}{"" if art else " noimg"}"><div class="txt">'
                f'<h2>{self.T("banner_titel", "Gemeinsam können wir etwas bewegen")}</h2><p>{text}</p>'
                f'<a class="btn light" href="#spenden">Jetzt spenden →</a></div>{art}</div></div>')

    def page_dogs(self):
        body = ((self.sec_dogs() if self.show_dogs else self.sec_dogs_off())
                + self.sec_arrived() + self.sec_adoption())
        name = self.V("name", "Tierschutzverein")
        return self.layout(f"Unsere Hunde | {name}", self.V("hero_text")[:155], body,
                           og_image=self.first_img(), canonical_path="hunde.html")

    SAMPLE_MISSION = (
        ("Retten", "Beispieltext: Woher die Hunde kommen und in welchen Lebensumständen sie sich befinden."),
        ("Versorgen", "Beispieltext: Wie die Hunde vor Ort versorgt werden, beispielsweise durch tierärztliche Betreuung, Futter und Kastrationen."),
        ("Vermitteln", "Beispieltext: Wie wir ein passendes Zuhause für die Hunde finden und die neuen Familien begleiten."))

    def mission_points(self):
        pts = [(self.V(f"mission_{i}_titel"), self.V(f"mission_{i}_text")) for i in (1, 2, 3)]
        pts = [(t, x) for t, x in pts if t and x]
        return pts or (list(self.SAMPLE_MISSION) if self.sample else [])

    def sec_mission(self):
        pts = self.mission_points()
        if not pts:
            return ""
        cols = "".join(f'<div class="point"><h3>{esc(t)}</h3><p>{esc(x)}</p></div>' for t, x in pts)
        return (f'<section id="mission" class="mission"><div class="wrap"><h2>{self.T("mission_titel", "Wofür wir uns einsetzen")}</h2>'
                f'<div class="points">{cols}</div></div></section>')

    def sec_stats(self):
        items = [("zahl_vermittelt", "Hunde vermittelt"), ("zahl_kastrationen", "Kastrationen vor Ort"),
                 ("zahl_helfer", "Ehrenamtliche Helfer"), ("gegruendet", "Gegründet")]
        cells = "".join(f'<div class="stat"><b>{esc(self.V(k))}</b><span>{lbl}</span></div>' for k, lbl in items if self.V(k))
        return f'<div class="wrap"><div class="stats">{cells}</div></div>' if cells else ""

    def dog_card(self, d):
        tags = []
        for key, lbl in (("kinder", "Kinder"), ("hunde", "Hunde"), ("katzen", "Katzen")):
            val = norm(d.get(key))
            if val:
                cls = " no" if val == "nein" else ""
                tags.append(f'<span class="tag{cls}">{lbl}: {esc(d.get(key))}</span>')
        stale = '<div class="stale">Bitte erst nachfragen, ob der Hund noch da ist.</div>' if d["stale"] else ""
        meta = " · ".join(x for x in (d.get("geschlecht"), d.get("alter"), d.get("groesse") and
                                      (d["groesse"] + ("" if norm(d["groesse"]).endswith("gross") or norm(d["groesse"]) in ("klein", "mittel", "gross") else ""))) if x)
        size = d.get("groesse", "")
        meta = " · ".join(x for x in (d.get("geschlecht"), d.get("alter"), size, d.get("rasse")) if x)
        kurz = f'<p class="short">{esc(d.get("kurz"))}</p>' if d.get("kurz") else ""
        return f'''<article class="card" data-dog data-where="{d["where"]}" data-ready="{1 if d["ready"] else 0}" data-size="{d["size"]}" data-age="{d["age"]}" data-urgent="{1 if d["urgent"] else 0}" data-free="{0 if d["cls"] == "res" else 1}" data-foster="{1 if d["foster"] else 0}">
<div class="pic {d["tint"]}"><span class="badge {d["cls"]}">{esc(d["label"])}</span>{'<span class="urgent">Dringend</span>' if d["urgent"] else ""}{self.pic(d, "")}</div>
<div class="body"><h3>{esc(d["name"])}</h3><div class="meta">{esc(meta)}</div><div class="where">{esc(d.get("standort"))}</div>
{kurz}<div class="tags">{"".join(tags)}</div>{'<div class="why">' + esc(d["urgent_why"]) + '</div>' if d["urgent_why"] else ""}{stale}<a class="more" href="hunde/{d["slug"]}.html">{esc(d["name"])} kennenlernen →</a></div></article>'''

    def filters(self):
        if len(self.dogs) < 2:
            return ""
        def chip(label, val, on=False):
            return f'<button type="button" class="chip{" on" if on else ""}" aria-pressed="{str(on).lower()}" data-age-f="{val}">{label}</button>'
        ages = [chip("Alle", "", True)] + [chip(l, k) for k, l in self.AGES]  # immer alle drei, auch ohne passenden Hund
        def select(name, label, opts):
            if len(opts) < 1:
                return ""
            o = "".join(f'<option value="{v}">{t}</option>' for v, t in opts)
            return f'<label class="sel"><span>{label}</span><select data-sel="{name}"><option value="">Alle</option>{o}</select></label>'
        def toggle(flag, label, hit):
            return (f'<button type="button" class="chip" aria-pressed="false" data-flag="{flag}">{label}</button>'
                    if any(hit(d) for d in self.dogs) else "")
        flags = (toggle("free:1", "Zur Adoption frei", lambda d: d["cls"] != "res")
                 + toggle("foster:1", "In Pflegestelle", lambda d: d["foster"])
                 + toggle("where:ausland", "Noch im Ausland", lambda d: d["where"] == "ausland")
                 + toggle("urgent:1", "Dringend", lambda d: d["urgent"]))
        sizes = [(f"size:{k}", l) for k, l in (("klein", "Klein"), ("mittel", "Mittelgroß"), ("gross", "Groß")) if any(d["size"] == k for d in self.dogs)]
        return (f'<div class="filters"><div class="chips" role="group" aria-label="Alter">{"".join(ages)}</div>'
                f'<div class="more-f">{select("size", "Größe", sizes)}</div>'
                f'<div class="chips flags" role="group" aria-label="Status">{flags}</div></div>'
                '<p class="empty hidden" role="status">Zu dieser Auswahl gibt es gerade keinen Hund. Ändere einen Filter.</p>')

    def sec_dogs(self):
        if not self.show_dogs:
            return ""
        if not self.dogs:
            body = '<div class="nodogs">Gerade sind alle unsere Hunde vermittelt oder reserviert. Schau bald wieder vorbei oder folge uns, um neue Hunde als Erste zu sehen.</div>'
            chips = ""
        else:
            chips = self.filters()
            body = '<div class="grid">' + "".join(self.dog_card(d) for d in self.dogs) + "</div>"
        newest = max((d["upd"] for d in self.dogs if d["upd"]), default=None)
        stand = f'<span class="stand">Stand: {de_date(newest)}</span>' if newest else ""
        intro = f'<p>{esc(self.V("hunde_intro"))}</p>' if self.V("hunde_intro") else ""
        return f'<section id="hunde"><div class="wrap"><div class="head"><div><h2>{self.T("hunde_titel", "Diese Hunde warten auf dich")}</h2>{intro}</div>{stand}</div>{chips}{body}</div></section>'

    def sec_dogs_off(self):
        links = []
        for key, lbl in (("instagram", "Instagram"), ("facebook", "Facebook")):
            if self.V(key):
                links.append(f'<a class="btn ghost small" href="{esc(self.V(key))}" rel="noopener">{lbl}</a>')
        if not links:
            return ""
        return ('<section id="hunde"><div class="wrap"><div class="head"><div><h2>Unsere Hunde</h2>'
                '<p>Welche Hunde gerade ein Zuhause suchen, zeigen wir aktuell auf unseren Social-Media-Seiten.</p></div></div>'
                f'<div class="social">{"".join(links)}</div></div></section>')

    def sec_arrived(self):
        items = []
        for r in self.tabs["Vermittelt"]:
            if r.get("name"):
                items.append((r.get("name"), r.get("land"), r.get("foto"), r.get("zitat")))
        for d in self.arrived_from_dogs:
            items.append((d["name"], d.get("land"), d.get("foto"), ""))
        if not items:
            return ""
        tiles = []
        for i, (name, land, foto, zitat) in enumerate(items[:9]):
            ph = self.photos.get(foto, "angekommen-" + slugify(name), f"Angekommen {name}")
            inner = f'<img src="{ph}" alt="Foto von {esc(name)}" loading="lazy">' if ph else '<svg><use href="#paw"/></svg>'
            sub = f" aus {esc(land)}" if land else ""
            q = f"<p>{esc(zitat)}</p>" if zitat else ""
            tiles.append(f'<div class="tile"><div class="pic t{i % 4 + 1}"><span class="badge go">Vermittelt</span>{inner}</div>'
                         f'<div class="cap"><b>{esc(name)}{sub}</b>{q}</div></div>')
        return (f'<section class="arrived"><div class="wrap"><div class="head"><div><h2>{self.T("angekommen_titel", "Angekommen")}</h2>'
                '<p>Hunde, die ihr Zuhause gefunden haben.</p></div></div><div class="agrid">' + "".join(tiles) + "</div></div></section>")

    def sec_adoption(self):
        if not self.tabs["Ablauf"]:
            return ""
        steps = "".join(f'<div class="step"><h3>{esc(r.get("titel"))}</h3><p>{esc(r.get("text"))}</p></div>' for r in self.tabs["Ablauf"])
        faq = "".join(f'<details><summary>{esc(r.get("frage"))}</summary><p>{esc(r.get("antwort"))}</p></details>' for r in self.tabs["FAQ"] if r.get("frage") and r.get("antwort"))
        faq = f'<div class="faq">{faq}</div>' if faq else ""
        return (f'<section id="adoption"><div class="wrap"><div class="head"><div><h2>{self.T("adoption_titel", "So läuft die Adoption")}</h2>'
                f'<p>Von der ersten Anfrage bis zur Ankunft.</p></div></div><div class="steps">{steps}</div>{faq}</div></section>')

    def sec_steps(self):
        if not self.tabs["Ablauf"]:
            return ""
        steps = "".join(f'<li><h3>{esc(r.get("titel"))}</h3><p>{esc(r.get("text"))}</p></li>' for r in self.tabs["Ablauf"] if r.get("titel"))
        return (f'<section id="ablauf" class="flow"><div class="wrap"><h2>{self.T("ablauf_titel", "So funktioniert die Adoption")}</h2>'
                f'<ol>{steps}</ol></div></section>')

    def sec_impact(self):
        items = []
        paypal = self.V("paypal_link").rstrip("/")
        for i in (1, 2, 3):
            amount, text = self.V(f"wirkung_{i}_betrag").replace("€", "").strip(), self.V(f"wirkung_{i}_text")
            if not (amount and text):
                continue
            inner = f'<b>{esc(amount)} €</b><span>{esc(text)}</span>'
            items.append(f'<a href="{esc(paypal)}/{amount}EUR" rel="noopener">{inner}</a>'
                         if "paypal.me" in paypal and amount.isdigit() else f'<div>{inner}</div>')
        if not items:
            return ""
        note = '<p class="note">Beispielbeträge. Jeder Verein legt seine eigenen fest.</p>' if self.sample else ""
        return (f'<div class="impact"><h3>{self.T("wirkung_titel", "Deine Hilfe verändert Leben")}</h3>'
                f'<div class="tiles">{"".join(items)}</div>{note}</div>')

    def sec_people(self):
        if not self.has_people:
            return ""
        story = self.V("geschichte_text")
        img = self.photos.get(self.V("geschichte_foto"), "geschichte", "Über uns")
        inner = f'<img src="{img}" alt="">' if img else '<svg><use href="#paw"/></svg>'
        story_html = ""
        if story:
            paras = [p.strip() for p in re.split(r"\n\s*\n", story) if p.strip()]
            first = f'<p class="big">{esc(paras[0])}</p>'
            rest = "".join(f"<p>{esc(p)}</p>" for p in paras[1:])
            sig = ""
            if self.V("geschichte_name"):
                sig = f'<span class="sig">— {esc(self.V("geschichte_name"))}' + (f', {esc(self.V("geschichte_rolle"))}' if self.V("geschichte_rolle") else "") + "</span>"
            story_html = (f'<div class="people"><div class="rect">{inner}</div><div class="story">{first}{rest}{sig}</div></div>')
        team = ""
        members = []
        for i, r in enumerate(self.tabs["Team"]):
            if not r.get("vorname"):
                continue
            ph = self.photos.get(r.get("foto"), "team-" + slugify(r["vorname"]), f"Team {r['vorname']}")
            av = f'<img src="{ph}" alt="{esc(r["vorname"])}">' if ph else '<svg><use href="#person"/></svg>'
            members.append(f'<div class="member"><div class="avatar t{i % 4 + 1}">{av}</div><b>{esc(r["vorname"])}</b>'
                           f'<div class="role">{esc(r.get("rolle"))}</div><p>{esc(r.get("satz"))}</p></div>')
        if members:
            team = f'<div class="team">{"".join(members)}</div>'
        return (f'<section id="menschen" style="background:var(--sage)"><div class="wrap"><div class="head"><div>'
                f'<h2>{self.T("team_titel", "Die Menschen hinter den Pfoten")}</h2></div></div>{story_html}{team}</div></section>')

    def sec_foster(self):
        if not self.V("pflege_text"):
            return ""
        return (f'<section class="band" style="padding-top:84px"><div class="wrap"><div class="box"><div><h2>{self.T("pflege_titel", "Wir suchen Pflegestellen")}</h2>'
                f'<p>{esc(self.V("pflege_text"))}</p></div><a class="btn" href="{esc(self.mail("Pflegestelle werden"))}">Pflegestelle werden</a></div></div></section>')

    def sec_help(self):
        cards = ['<a class="h" href="#spenden"><h3>Spenden</h3><p>Futter, Tierarzt und Transport werden durch Spenden bezahlt.</p><span>Jetzt spenden →</span></a>']
        if self.tabs["Patenschaften"]:
            cards.append('<a class="h" href="#patenschaft"><h3>Patenschaft</h3><p>Regelmäßig helfen, solange ein Hund noch auf sein Zuhause wartet.</p><span>Patenschaft übernehmen →</span></a>')
        if self.V("pflege_text"):
            cards.append(f'<a class="h" href="{esc(self.mail("Pflegestelle werden"))}"><h3>Pflegestelle</h3><p>Einen Hund auf Zeit aufnehmen, bis die richtige Familie da ist.</p><span>Mehr erfahren →</span></a>')
        if self.V("mitglied_text"):
            cards.append('<a class="h" href="#mitglied"><h3>Mitglied werden</h3><p>Den Verein dauerhaft tragen und bei Entscheidungen mitreden.</p><span>Mitglied werden →</span></a>')
        return (f'<section id="helfen" class="help" style="margin-top:84px"><div class="wrap"><div class="head"><div><h2>{self.T("helfen_titel", "So kannst du helfen")}</h2>'
                '<p>Nicht jeder kann einen Hund aufnehmen. Es gibt viele Wege, und jeder hilft.</p></div></div>'
                f'<div class="hgrid">{"".join(cards)}</div></div></section>')

    def giro_qr(self):
        iban = re.sub(r"\s+", "", self.V("iban")).upper()
        if not (segno and iban_ok(iban)):
            return ""
        payload = "\n".join(["BCD", "002", "1", "SCT", self.V("bic"), self.V("kontoinhaber")[:70], iban, "", "", "",
                             (self.V("verwendungszweck") or "Spende")[:140]])
        qr = segno.make_qr(payload, error="m", encoding="utf-8")
        return qr.svg_inline(scale=4, border=1, dark="#24382F", title="GiroCode zum Scannen mit der Banking-App")

    def sec_donate(self):
        paypal = self.V("paypal_link")
        amounts = ""
        if paypal and "paypal.me" in paypal:
            vals = [a.strip() for a in self.V("spenden_betraege").split(",") if a.strip().isdigit()]
            if vals:
                base = paypal.rstrip("/")
                amounts = '<div class="amounts">' + "".join(
                    f'<a class="amt" href="{esc(base)}/{a}EUR" rel="noopener">{a} €</a>' for a in vals) + "</div>"
        pp_btn = f'<a class="btn" href="{esc(paypal)}" rel="noopener">Mit PayPal spenden</a>' if paypal else ""
        left = (f'<div class="panel"><h3>Einmalig spenden</h3><p>{esc(self.V("spenden_intro", "Jede Spende hilft."))}</p>'
                f'{amounts}<div class="row">{pp_btn}<a class="btn ghost" href="#ueberweisung">Per Überweisung</a></div></div>')
        qr = self.giro_qr()
        qr_html = f'<div class="qr">{qr}</div>' if qr else ""
        bic = f'<div><small>BIC</small> {esc(self.V("bic"))}</div>' if self.V("bic") else ""
        right = (f'<div class="panel" id="ueberweisung"><h3>Per Überweisung</h3><p>Scanne den Code mit deiner Banking-App.</p>'
                 f'<div class="pay">{qr_html}<div class="bankl"><div><small>Kontoinhaber</small> {esc(self.V("kontoinhaber"))}</div>'
                 f'<div><small>IBAN</small> {esc(iban_pretty(self.V("iban")))}</div>{bic}'
                 f'<div><small>Verwendungszweck</small> {esc(self.V("verwendungszweck", "Spende"))}</div></div></div></div>')
        tiers = ""
        if self.tabs["Patenschaften"]:
            cards = []
            # Nie direkt eine E-Mail öffnen: Formular, sonst Hinweis zur Überweisung
            pform = self.form_url("", "patenschaft_formular")
            sponsor = (f'<a class="btn small" href="{esc(pform)}" target="_blank" rel="noopener">Patenschaft übernehmen</a>' if pform
                       else '<p class="note">Per Überweisung, Verwendungszweck: Patenschaft</p>')
            for r in self.tabs["Patenschaften"]:
                if not r.get("titel"):
                    continue
                monthly = norm(r.get("rhythmus")).startswith("monat")
                betrag = r.get("betrag", "")
                price = (f"{esc(betrag)} € / Monat" if monthly else f"{esc(betrag)} €") if betrag else ""
                cards.append(f'<div class="tier"><span class="k">{esc(r.get("rhythmus"))}</span><h3>{esc(r["titel"])}</h3>'
                             f'<div class="price">{price}</div><p>{esc(r.get("text"))}</p>'
                             f'{sponsor}</div>')
            tiers = f'<div class="tiers" id="patenschaft">{"".join(cards)}</div>'
        minis = []
        if self.V("mitglied_text"):
            link = self.V("mitglied_link")
            href = esc(link) if link else esc(self.mail("Mitglied werden"))
            lbl = "Beitrittserklärung →" if link else "Mitglied werden →"
            minis.append(f'<div class="mini" id="mitglied"><h3>Mitglied werden</h3><p>{esc(self.V("mitglied_text"))}</p><a href="{href}">{lbl}</a></div>')
        if self.V("sachspenden_text"):
            wl = f'<a href="{esc(self.V("wunschliste_link"))}" rel="noopener">Wunschliste ansehen →</a>' if self.V("wunschliste_link") else ""
            minis.append(f'<div class="mini"><h3>Sachspenden</h3><p>{esc(self.V("sachspenden_text"))}</p>{wl}</div>')
        if self.V("einkaufen_text"):
            el = f'<a href="{esc(self.V("einkaufen_link"))}" rel="noopener">Zum Portal →</a>' if self.V("einkaufen_link") else ""
            minis.append(f'<div class="mini"><h3>Beim Einkaufen helfen</h3><p>{esc(self.V("einkaufen_text"))}</p>{el}</div>')
        if self.tabs["Patenschaften"] and self.show_dogs:
            minis.append('<div class="mini"><h3>Patenschaft für einen Hund</h3><p>Such dir einen Hund aus und hilf mit, bis ein Zuhause gefunden ist.</p><a href="hunde.html">Hund aussuchen →</a></div>')
        if self.V("ehrenamt_text"):
            link = self.V("ehrenamt_link")
            href = esc(link) if link else esc(self.mail("Ich möchte ehrenamtlich helfen"))
            minis.append(f'<div class="mini" id="ehrenamt"><h3>Ehrenamtlich helfen</h3><p>{esc(self.V("ehrenamt_text"))}</p><a href="{href}">Anmelden →</a></div>')
        more = f'<div class="more3">{"".join(minis)}</div>' if minis else ""
        tax = f'<div class="tax">{esc(self.V("quittung_text"))}</div>' if self.V("quittung_text") else ""
        return (f'<section id="spenden" style="padding-bottom:40px"><div class="wrap"><div class="head"><div><h2>{self.T("spenden_titel", "Spenden und Patenschaften")}</h2></div></div>'
                f'{self.sec_impact()}<div class="don">{left}{right}</div>{tiers}{more}{tax}</div></section>')

    def sec_trust_contact(self):
        trust = []
        if self.V("gemeinnuetzig_text"):
            trust.append(f'<div class="tr"><b>Gemeinnützig</b><p>{esc(self.V("gemeinnuetzig_text"))}</p></div>')
        if self.V("registernummer"):
            trust.append(f'<div class="tr"><b>Eingetragener Verein</b><p>{esc(self.V("registergericht"))}, {esc(self.V("registernummer"))}</p></div>')
        if self.V("paragraph11_text"):
            trust.append(f'<div class="tr"><b>Erlaubnis nach § 11 TierSchG</b><p>{esc(self.V("paragraph11_text"))}</p></div>')
        trust_html = f'<div class="trust">{"".join(trust)}</div>' if trust else ""
        events = []
        for r in sorted(self.tabs["Termine"], key=lambda r: r.get("datum", "")):
            d = parse_date(r.get("datum"))
            if d and d >= TODAY and r.get("titel"):
                events.append(f'<div class="ev"><div class="date">{d.day}. {MONTHS[d.month - 1]}<br><small>{d.year}</small></div>'
                              f'<div><b>{esc(r["titel"])}</b><span class="m">{esc(r.get("ort"))}</span></div></div>')
        ev_panel = f'<div class="panel"><h3>Termine</h3><p></p>{"".join(events[:5])}</div>' if events else ""
        btns = [f'<a class="btn small" href="{esc(self.mail("Anfrage an den Verein"))}">E-Mail schreiben</a>']
        wa = self.whatsapp("Hallo, ich habe eine Frage.")
        if wa:
            btns.append(f'<a class="btn ghost small" href="{esc(wa)}" rel="noopener">WhatsApp</a>')
        for key, lbl in (("instagram", "Instagram"), ("facebook", "Facebook")):
            if self.V(key):
                btns.append(f'<a class="btn ghost small" href="{esc(self.V(key))}" rel="noopener">{lbl}</a>')
        lines = []
        if self.V("kontakt_text"):
            lines.append(f'<p>{esc(self.V("kontakt_text"))}</p>')
        if self.V("telefon"):
            lines.append(f'<p>Telefon: {esc(self.V("telefon"))}</p>')
        if self.V("besuch_text"):
            lines.append(f'<p>{esc(self.V("besuch_text"))}</p>')
        contact = f'<div class="panel contact"><h3>Schreib uns</h3><p></p>{"".join(lines)}<div class="social">{"".join(btns)}</div></div>'
        cols = "two" if ev_panel else ""
        return (f'<section style="padding-top:40px"><div class="wrap">{trust_html}'
                f'<div class="{cols}" id="kontakt">{ev_panel}{contact}</div></div></section>')

    # ---- pages
    def page_index(self):
        self.show_dogs = yes(self.V("hunde_anzeigen", "ja"))
        parts = [self.sec_hero(), self.sec_ways(), self.sec_teaser(), self.sec_steps(), self.sec_banner(),
                 self.sec_mission(), self.sec_people(), self.sec_donate(),
                 self.sec_trust_contact()]
        name = self.V("name", "Tierschutzverein")
        return self.layout(f"{name} | Hunde aus dem Auslandstierschutz adoptieren",
                           self.V("hero_text")[:155], "".join(parts), og_image=self.first_img(), canonical_path="")

    def first_img(self):
        for d in self.dogs:
            if d.get("photo"):
                return d["photo"]
        return None

    def page_dog(self, d):
        name = d["name"]
        facts = []
        def fact(lbl, val):
            if val:
                facts.append(f'<div class="fact"><small>{lbl}</small><b>{esc(val)}</b></div>')
        fact("Gechippt", d.get("gechippt"))
        fact("Geimpft", d.get("geimpft"))
        fact("Kastriert", d.get("kastriert"))
        fact("Mittelmeertest", d.get("mittelmeertest"))
        fact("Schutzgebühr", d.get("schutzgebuehr"))
        fact("Ausreise", d.get("ausreise"))
        tags = []
        for key, lbl in (("kinder", "Kinder"), ("hunde", "Hunde"), ("katzen", "Katzen")):
            if d.get(key):
                tags.append(f'<span class="tag{" no" if norm(d[key]) == "nein" else ""}">{lbl}: {esc(d[key])}</span>')
        meta = " · ".join(x for x in (d.get("geschlecht"), d.get("alter"), d.get("groesse"), d.get("rasse"), d.get("standort"), d.get("land")) if x)
        stale = '<div class="banner-stale">Dieser Eintrag wurde länger nicht aktualisiert. Bitte frag kurz nach, ob der Hund noch bei uns ist.</div>' if d["stale"] else ""
        hint = f'<p><b>Hinweis:</b> {esc(d["hinweis"])}</p>' if d.get("hinweis") else ""
        body_txt = paragraphs(d.get("beschreibung"))
        if d.get("kurz"):
            body_txt = f'<p class="short">{esc(d["kurz"])}</p>' + body_txt
        gallery = "".join(f'<a data-shot="{k}" href="../{p}"><img src="../{p}" alt="Weiteres Foto von {esc(name)}" loading="lazy"></a>' for k, p in enumerate(d["photos_more"], start=1))
        gallery = f'<div class="gallery">{gallery}</div>' if gallery else ""
        viewer = photo_viewer([d["photo"]] + d["photos_more"], name) if d.get("photo") else ""
        reserved = d["cls"] == "res"
        subject = f"Anfrage zu {name}"
        text = f"Hallo, ich interessiere mich für {name} und würde gern mehr erfahren."
        btns = []
        if reserved:
            btns.append(f'<a class="btn" href="{esc(self.mail("Frage zu " + name, text))}">Frage zu {esc(name)}</a>')
        elif self.form_url(name):
            btns.append(f'<a class="btn" href="{esc(self.form_url(name))}" target="_blank" rel="noopener">{esc(name)} adoptieren anfragen</a>')
        else:
            btns.append(f'<a class="btn" href="{esc(self.mail(subject, text))}">{esc(name)} adoptieren anfragen</a>')
        wa = self.whatsapp(text)
        if wa:
            btns.append(f'<a class="btn ghost" href="{esc(wa)}" rel="noopener">Per WhatsApp fragen</a>')
        # Videos aus Drive werden in die Seite kopiert. Andere Links (z. B. Instagram) werden nur verlinkt.
        video = (d.get("video") or "").strip()
        clip, stored = "", None
        if video and ("drive.google.com" in video or not video.startswith("http")):
            stored = self.photos.video(video, "hund-" + d["slug"], f"Hund {name}")
        if stored:
            poster = f' poster="../{d["photo"]}"' if d.get("photo") else ""
            clip = f'<video class="clip" controls playsinline preload="none"{poster} src="../{stored}" aria-label="Video von {esc(name)}"></video>'
        elif video.startswith("https://"):
            clip = f'<p><a class="btn ghost" href="{esc(video)}" target="_blank" rel="noopener">▶ Video von {esc(name)} ansehen</a></p>'
        elif video.startswith("http"):
            WARNINGS.append(f"Hunde: Video-Link von '{name}' muss mit https:// beginnen")
        if self.tabs["Patenschaften"]:
            pform = self.form_url(name, "patenschaft_formular")
            attrs = f'href="{esc(pform)}" target="_blank" rel="noopener"' if pform else 'href="../index.html#patenschaft"'
            btns.append(f'<a class="btn ghost" {attrs}>Patenschaft übernehmen</a>')
        upd = f'<p class="note">Zuletzt aktualisiert: {de_date(d["upd"])}</p>' if d["upd"] else ""
        picinner = (f'<img src="../{d["photo"]}" alt="Foto von {esc(name)}">' if d.get("photo") else '<svg><use href="#paw"/></svg>')
        if viewer:
            n = len(d["photos_more"]) + 1
            count = f'<span class="shots">{n} Fotos</span>' if n > 1 else ""
            picinner = f'<a class="open" data-shot="0" href="../{d["photo"]}">{picinner}{count}</a>'
        urgent = (f'<p class="urgent-line"><b>Dringend.</b> {esc(d["urgent_why"] or name + " braucht schnell ein Zuhause.")}</p>') if d["urgent"] else ""
        body = f'''<section class="detail"><div class="wrap"><div class="crumb"><a href="../hunde.html">← Alle Hunde</a></div>
<div class="dgrid"><div class="pics"><div class="pic {d["tint"]}"><span class="badge {d["cls"]}">{esc(d["label"])}</span>{picinner}</div>{gallery}</div>
<div>{stale}<h2>{esc(name)}</h2>{urgent}<p class="meta">{esc(meta)}</p><div class="tags">{"".join(tags)}</div>
<div class="facts">{"".join(facts)}</div>{clip}{body_txt}{hint}<div class="cta">{"".join(btns)}</div>
<p class="note">Die Anfrage öffnet eine vorausgefüllte Nachricht an den Verein.</p>{upd}</div></div></div></section>{viewer}'''
        return self.layout(f"{name} sucht ein Zuhause | {self.V('name')}",
                           f"{name}: {meta}"[:155], body, rel="../", og_image=d.get("photo"), canonical_path=f"hunde/{d['slug']}.html")

    def page_legal(self, kind):
        n = self.V
        addr = f'{esc(n("name"))}<br>{esc(n("anschrift_strasse"))}<br>{esc(n("anschrift_plz_ort"))}'
        contact = f'E-Mail: {esc(n("email"))}' + (f'<br>Telefon: {esc(n("telefon"))}' if n("telefon") else "")
        if kind == "impressum":
            body = f'''<h1>Impressum</h1>
<h2>Angaben gemäß § 5 DDG</h2><p>{addr}</p>
<p>Vertreten durch: {esc(n("vertreten_durch"))}</p>
<h2>Kontakt</h2><p>{contact}</p>
<h2>Registereintrag</h2><p>Eingetragen im Vereinsregister.<br>Registergericht: {esc(n("registergericht"))}<br>Registernummer: {esc(n("registernummer"))}</p>
<h2>Verantwortlich für den Inhalt nach § 18 Abs. 2 MStV</h2><p>{esc(n("verantwortlich"))}</p>'''
            title = "Impressum"
        else:
            aufsicht = esc(n("aufsichtsbehoerde")) or "die zuständige Datenschutzaufsichtsbehörde"
            hosts = sorted({urllib.parse.urlparse(u).netloc for u in (self.form_url(""), self.form_url("", "patenschaft_formular")) if u})
            form_note = (f'<p>Für Anfragen zu Adoption oder Patenschaft verlinken wir ein Online-Formular eines externen Anbieters '
                         f'({esc(", ".join(hosts))}). Erst wenn du den Link öffnest, verarbeitet dieser Anbieter deine Daten, '
                         f'gegebenenfalls auch außerhalb der EU. Deine Angaben nutzen wir nur, um deine Anfrage zu bearbeiten.</p>') if hosts else ""
            body = f'''<h1>Datenschutzerklärung</h1>
<h2>1. Verantwortlicher</h2><p>{addr}<br>{contact}</p>
<h2>2. Hosting und Server-Logfiles</h2>
<p>Diese Seite wird bei {esc(n("hosting_anbieter"))} gehostet. Beim Aufruf der Seite verarbeitet der Hosting-Anbieter technisch notwendige Daten (IP-Adresse, Datum und Uhrzeit, aufgerufene Seite, Browsertyp) in Server-Logfiles, um die Seite auszuliefern und sicher zu betreiben. Rechtsgrundlage ist Art. 6 Abs. 1 lit. f DSGVO (berechtigtes Interesse an einem sicheren und stabilen Betrieb der Website).</p>
<h2>3. Keine Cookies, kein Tracking</h2>
<p>Wir setzen keine Cookies und keine Analyse- oder Werbe-Tools ein. Schriftarten werden von unserer eigenen Seite geladen, nicht von Servern Dritter. Wir binden keine Karten, Videos oder Social-Media-Plugins ein.</p>
<h2>4. Kontaktaufnahme</h2>
<p>Wenn du uns per E-Mail oder WhatsApp schreibst, verarbeiten wir deine Angaben, um deine Anfrage zu beantworten (Art. 6 Abs. 1 lit. b oder f DSGVO). Die Buttons auf dieser Seite öffnen nur dein E-Mail-Programm oder die WhatsApp-App mit einem vorbereiteten Text, es werden dabei keine Daten über diese Seite übertragen. Wir löschen deine Nachricht, sobald die Anfrage erledigt ist und keine gesetzlichen Aufbewahrungspflichten entgegenstehen. Bei WhatsApp gelten zusätzlich die Datenschutzbestimmungen des Anbieters.</p>
{form_note}
<h2>5. Spenden</h2>
<p>Bei einer Überweisung verarbeiten wir die Daten, die du auf dem Überweisungsträger angibst, um die Spende zuzuordnen und auf Wunsch eine Zuwendungsbestätigung auszustellen (Art. 6 Abs. 1 lit. b und c DSGVO). Wenn du PayPal nutzt, wirst du auf die Seite von PayPal weitergeleitet. Dort gelten die Datenschutzbestimmungen von PayPal.</p>
<h2>6. Links zu anderen Seiten</h2>
<p>Diese Seite verlinkt auf externe Angebote, zum Beispiel Instagram, Facebook und PayPal. Sobald du einen solchen Link anklickst, gelten die Datenschutzbestimmungen des jeweiligen Anbieters.</p>
<h2>7. Deine Rechte</h2>
<p>Du hast das Recht auf Auskunft, Berichtigung, Löschung, Einschränkung der Verarbeitung, Datenübertragbarkeit und Widerspruch. Du kannst dich außerdem bei einer Aufsichtsbehörde beschweren, zum Beispiel bei {aufsicht}. Schreib uns dazu einfach an die oben genannte E-Mail-Adresse.</p>
<p>Stand: {de_date(TODAY)}</p>'''
            title = "Datenschutzerklärung"
        body = f'<section class="legal"><div class="wrap">{body}</div></section>'
        return self.layout(f"{title} | {n('name')}", title, body, rel="", canonical_path=f"{kind}.html")

    def page_404(self):
        # Die Fehlerseite erscheint unter beliebigen Pfaden, deshalb braucht sie absolute Links.
        # Auf GitHub Pages ohne eigene Domain liegt die Seite in einem Unterordner.
        repo = os.environ.get("GITHUB_REPOSITORY", "").split("/")[-1]
        base = "/" if self.V("domain") or not repo or repo.lower().endswith(".github.io") else f"/{repo}/"
        body = ('<section class="legal"><div class="wrap"><h1>Seite nicht gefunden</h1>'
                '<p>Diese Seite gibt es nicht (mehr). Vielleicht wurde der Hund inzwischen vermittelt.</p>'
                '<p><a class="btn" href="'+base+'index.html">Zur Startseite</a></p></div></section>')
        return self.layout("Seite nicht gefunden", "Seite nicht gefunden", body, rel=base)

    # ---- build
    def build(self):
        if self.out.exists():
            shutil.rmtree(self.out)
        (self.out / "hunde").mkdir(parents=True)
        shutil.copy(HERE / "assets" / "style.css", self.out / "style.css")
        shutil.copytree(HERE / "assets" / "fonts", self.out / "fonts")
        (self.out / "favicon.svg").write_text(
            '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 64 64"><rect width="64" height="64" rx="14" fill="__HAUPT__"/>'
            '<g fill="#fff"><ellipse cx="17" cy="28" rx="5" ry="7"/><ellipse cx="29" cy="19" rx="5" ry="8"/><ellipse cx="42" cy="20" rx="5" ry="8"/>'
            '<ellipse cx="50" cy="31" rx="4.5" ry="6.5"/><path d="M32 33c-7 0-14 8-14 14 0 4 4 6 8 6 3 0 4-1 6-1s3 1 6 1c4 0 8-2 8-6 0-6-7-14-14-14z"/></g></svg>'.replace("__HAUPT__", self.colour("farbe_haupt") or "#AE5526"),
            encoding="utf-8")
        photo_dir = Path(self.args.photos).resolve() if self.args.photos else None
        self.photos = Photos(photo_dir, self.out, Path(self.args.cache).resolve())
        self.show_dogs = yes(self.V("hunde_anzeigen", "ja"))
        self.has_people = bool(self.V("geschichte_text") or self.tabs["Team"])
        self.validate()
        self.prepare_dogs()
        if ERRORS:
            return
        (self.out / "index.html").write_text(self.page_index(), encoding="utf-8")
        if self.show_dogs:
            for d in self.dogs:
                (self.out / "hunde" / f"{d['slug']}.html").write_text(self.page_dog(d), encoding="utf-8")
        (self.out / "impressum.html").write_text(self.page_legal("impressum"), encoding="utf-8")
        (self.out / "datenschutz.html").write_text(self.page_legal("datenschutz"), encoding="utf-8")
        (self.out / "hunde.html").write_text(self.page_dogs(), encoding="utf-8")
        (self.out / "404.html").write_text(self.page_404(), encoding="utf-8")
        domain = self.V("domain").rstrip("/")
        (self.out / "robots.txt").write_text(
            "User-agent: *\nAllow: /\n" + (f"Sitemap: {domain}/sitemap.xml\n" if domain else ""), encoding="utf-8")
        if domain:
            urls = ["", "hunde.html", "impressum.html", "datenschutz.html"] + ([f"hunde/{d['slug']}.html" for d in self.dogs] if self.show_dogs else [])
            (self.out / "sitemap.xml").write_text(
                '<?xml version="1.0" encoding="UTF-8"?><urlset xmlns="http://www.sitemaps.org/schemas/sitemap/0.9">'
                + "".join(f"<url><loc>{esc(domain + '/' + u)}</loc></url>" for u in urls) + "</urlset>", encoding="utf-8")


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--sheet", help="Ordner mit den Tabs als CSV (Verein.csv, Hunde.csv, ...)")
    ap.add_argument("--sheet-id", help="Google-Sheet-ID (Freigabe: Jeder mit dem Link kann ansehen)")
    ap.add_argument("--photos", help="Ordner mit Fotos, auf die die Spalte Foto verweist")
    ap.add_argument("--out", required=True, help="Zielordner für die fertige Seite")
    ap.add_argument("--cache", default=str(HERE / ".cache"), help="Zwischenspeicher für heruntergeladene Fotos")
    ap.add_argument("--draft", action="store_true", help="Entwurf: fehlende Felder nur als Warnung (nie veröffentlichen)")
    args = ap.parse_args()
    if not args.sheet and not args.sheet_id:
        ap.error("Bitte --sheet oder --sheet-id angeben")
    site = Site(args)
    site.build()
    for w in WARNINGS:
        print("Hinweis:", w)
    if ERRORS:
        print("\nDie Seite wurde NICHT gebaut. Bitte zuerst beheben:")
        for e in ERRORS:
            print(" -", e)
        sys.exit(1)
    print(f"\nFertig: {len(site.dogs)} Hunde, Seite liegt in {site.out}")


if __name__ == "__main__":
    main()
