#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
angebote_sammeln.py  -  Komponente 1: Auswertung auf dem Windows-PC (manuell starten)

Holt aktuelle Angebote und schreibt sie in die Datei offers.json:
  - EDEKA: die Angebotsseiten Deiner Märkte auf edeka.de (lokale Angebote, Text wird aus der Webseite gelesen)
  - ALDI SÜD: öffentliche Produkt-Schnittstelle, sonst die Angebotsseiten auf aldi-sued.de (bundesweit)

Aufruf (in PowerShell, im Ordner dieser Datei):
    python angebote_sammeln.py
Optionen:
    --markt 046236=Name  EDEKA-Markt (mehrfach möglich); ersetzt die Liste EDEKA_MARKETS oben
    --out PFAD         Zieldatei (Standard: offers.json neben diesem Skript)
    --kein-edeka       EDEKA überspringen
    --kein-aldi        ALDI SÜD überspringen
    --debug            rohe Antworten als debug_*.txt speichern (zur Fehlersuche)

Nur Python-Standardbibliothek, keine Installation nötig. Inoffizielle Quellen, nur für den privaten Gebrauch.
Danach offers.json im GitHub-Repository der App hochladen (Add file > Upload files), vorhandene Datei wird ersetzt.
"""
import argparse, datetime as dt, gzip, json, re, sys, time
from http.client import IncompleteRead
from html.parser import HTMLParser
from pathlib import Path
from urllib.error import HTTPError, URLError
from urllib.request import Request, urlopen

# EDEKA-Märkte: (Marktnummer, Kurzname für die App). Weiteren Markt einfach als neue Zeile ergänzen.
# Die Marktnummer steht in der Adresse der Marktseite: edeka.de/maerkte/<NUMMER>/angebote/
EDEKA_MARKETS = [
    ("046236", "Gebauer"),
    ("045413", ""),   # Kurzname leer = Name von der EDEKA-Marktseite; z. B. ("045413", "Markt 2") für einen eigenen Namen
]
ALDI_BASE = "https://api.aldi-sued.de"
ALDI_SERVICE_POINT = "B384"   # beliebige gültige Filiale, Angebote sind nicht filialabhängig
ALDI_LIMIT = 60               # erlaubt: 12, 16, 24, 30, 32, 48, 60
ALDI_DAYS = 14                # Montag dieser Woche + 13 Tage
UA = ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) "
      "Chrome/124.0 Safari/537.36")


# ----------------------------------------------------------------- HTTP
def _read(url, headers):
    with urlopen(Request(url, headers=headers), timeout=40) as r:
        raw = r.read()
        if "gzip" in (r.headers.get("Content-Encoding") or "").lower():
            raw = gzip.decompress(raw)
        return raw.decode("utf-8", "replace")


def http_get(url, accept="text/html,application/xhtml+xml,application/json;q=0.9,*/*;q=0.8"):
    headers = {"User-Agent": UA, "Accept": accept, "Accept-Language": "de-DE,de;q=0.9", "Accept-Encoding": "gzip"}
    last = None
    for attempt in range(3):
        try:
            try:
                return _read(url, headers)
            except HTTPError as e:
                if e.code != 403:
                    raise
                # Zweiter Versuch ohne Browser-Kennung (manche Schnittstellen mögen das lieber)
                return _read(url, {"Accept": "application/json", "Accept-Encoding": "gzip"})
        except HTTPError:
            raise
        except (IncompleteRead, URLError, OSError, EOFError) as e:
            last = e  # Verbindung mitten in der Antwort abgebrochen: kurz warten, neu versuchen
            time.sleep(2 * (attempt + 1))
    raise RuntimeError(f"Verbindung abgebrochen ({last!r})")


# ----------------------------------------------------------------- EDEKA (Webseite des Marktes)
class _Text(HTMLParser):
    def __init__(self):
        super().__init__(convert_charrefs=True)
        self.parts, self.title, self._skip, self._in_title = [], "", 0, False

    def handle_starttag(self, tag, attrs):
        if tag in ("script", "style", "noscript"):
            self._skip += 1
        if tag == "title":
            self._in_title = True

    def handle_endtag(self, tag):
        if tag in ("script", "style", "noscript") and self._skip:
            self._skip -= 1
        if tag == "title":
            self._in_title = False

    def handle_data(self, data):
        if self._in_title:
            self.title += data
        if not self._skip:
            d = data.strip()
            if d:
                self.parts.append(d)


PRICE_RE = re.compile(r"(?<![\d.,])(\d{1,4}\.\d{2})(?![\d.,])")
CUT_MARKERS = [" Dialog schließen", " Diese Artikel sind", " Artikel sind in den", " Grundpreis",
               " Niedrigster Gesamtpreis", " APP-Angebot nur", " Wir haben uns", " Mehr laden",
               " Angebote Entdecken", " Filtere deine"]
DAY_OFFSET = {"montag": 0, "dienstag": 1, "mittwoch": 2, "donnerstag": 3, "freitag": 4, "samstag": 5}


def _d(s):
    return dt.date.fromisoformat(s)


def parse_edeka(html):
    """Liest Angebote aus dem HTML der EDEKA-Marktseite. Gibt (Name, von, bis, Angebote) zurück."""
    p = _Text()
    p.feed(html)
    text = re.sub(r"\s+", " ", " ".join(p.parts))
    name = re.sub(r"^Angebote\s+", "", p.title.strip()) or ""
    name = re.split(r"\s+[|\u2013-]\s+", name)[0].strip()

    m = re.search(r"Gültig vom (\d{2})\.(\d{2})\.(\d{4}) bis zum (\d{2})\.(\d{2})\.(\d{4})", text)
    if m:
        vfrom = f"{m[3]}-{m[2]}-{m[1]}"
        vto = f"{m[6]}-{m[5]}-{m[4]}"
    else:
        vfrom = vto = ""

    offers, seen = [], set()
    for chunk in text.split("Angebot: ")[1:]:
        cut = len(chunk)
        for mk in CUT_MARKERS:
            i = chunk.find(mk)
            if 0 <= i < cut:
                cut = i
        head = chunk[:cut].strip()
        if not head:
            continue
        o = _parse_edeka_offer(head, vfrom, vto)
        if not o:
            continue
        key = (o["title"].lower(), o["price"], o["subtitle"][:30].lower())
        if key in seen:
            continue
        seen.add(key)
        offers.append(o)
    return name, vfrom, vto, offers


def _parse_edeka_offer(head, vfrom, vto):
    head = head.replace("Aktion Aktion", "Aktion")
    start = vfrom
    mm = re.match(r"^(Ab|Am)\s+(Montag|Dienstag|Mittwoch|Donnerstag|Freitag|Samstag)\s+erhältl+ich:?\s*", head)
    if mm:
        if vfrom:
            start = (_d(vfrom) + dt.timedelta(days=DAY_OFFSET[mm[2].lower()] - _d(vfrom).weekday())).isoformat()
        head = head[mm.end():]
    app = "App App Preis" in head
    pm = PRICE_RE.search(head)
    if pm:
        title, rest, price = head[:pm.start()].strip(), head[pm.end():], pm[1]
    else:
        title, rest, price = head, "", ""
    # PAYBACK-Hinweise gehören nicht zum Titel
    pb = re.search(r"\s*Mit PAYBACK.*$", title)
    if pb:
        rest = title[pb.start():].strip() + " " + rest
        title = title[:pb.start()].strip()
    if not title:
        return None
    price_old = ""
    if app:
        om = (re.search(r"App App Preis von [\d.]+€\s*(\d{1,4}\.\d{2})", head)
              or re.search(r"Festpreis von (\d{1,4}\.\d{2})€", rest))
        if om:
            price_old = om[1]
    # Aktionen ohne Preis ("20% auf alle ... Aktion • Produktliste"): Produktliste in den Untertitel
    am = re.search(r"\s+Aktion\b", title) if not price else None
    if am:
        rest = title[am.end():] + " " + rest
        title = title[:am.start()].strip()
    for pat in (r"App App Preis von [\d.]+€\s*[\d.]+", r"Festpreis von [\d.]+€",
                r"Rabattierter Preis von [\d.]+€ \(Insgesamt -?\d+% Rabatt\)", r"^\s*-\d+%\s*"):
        rest = re.sub(pat, " ", rest)
    rest = re.sub(r"Nicht mit anderen Aktionen oder Bar-Rabatt-Coupons kombinierbar\.?", " ", rest)
    sub = re.sub(r"\s+", " ", rest).strip(" ,.-•")
    return {"chain": "EDEKA", "title": title, "subtitle": sub[:200], "price": price,
            "priceOld": price_old, "app": app, "validFrom": start, "validTo": vto, "category": ""}


def fetch_edeka(market_id, debug=False):
    url = f"https://www.edeka.de/maerkte/{market_id}/angebote/"
    html = http_get(url)
    if debug:
        Path(f"debug_edeka_{market_id}.html").write_text(html, encoding="utf-8")
    name, vfrom, vto, offers = parse_edeka(html)
    if not offers:
        raise RuntimeError("keine Angebote auf der Seite gefunden (Seitenaufbau geändert?)")
    return {"marketId": market_id, "marketName": name, "validFrom": vfrom, "validTo": vto}, offers


# ----------------------------------------------------------------- ALDI SÜD
def _saturday(day):
    wd = day.weekday()
    return day + dt.timedelta(days=(5 - wd) if wd <= 5 else 6)


def _aldi_search(day, offset, debug=False):
    q = (f"serviceType=walk-in&servicePoint={ALDI_SERVICE_POINT}&promotionKey={day.isoformat()}"
         f"&limit={ALDI_LIMIT}&offset={offset}")
    txt = http_get(f"{ALDI_BASE}/v3/product-search?{q}", accept="application/json")
    j = json.loads(txt)
    if debug:
        prods = _aldi_products(j)
        info = {"top_level_keys": list(j.keys()), "totalCount": _aldi_total(j),
                "anzahl_produkte_auf_dieser_seite": len(prods), "erste_zwei_produkte": prods[:2]}
        Path("debug_aldi.txt").write_text(json.dumps(info, ensure_ascii=False, indent=1)[:8000], encoding="utf-8")
    return j


def _aldi_products(j):
    """Produktliste der Antwort finden (Schlüssel 'data', sonst 'products' u. a., sonst erste passende Liste)."""
    for k in ("data", "products", "items", "results"):
        v = j.get(k)
        if isinstance(v, list):
            return v
    for v in j.values():
        if isinstance(v, list) and v and isinstance(v[0], dict) and ("sku" in v[0] or "name" in v[0]):
            return v
    return []


def _aldi_total(j):
    meta = j.get("meta") if isinstance(j.get("meta"), dict) else {}
    for src in (meta.get("pagination"), j.get("pagination"), meta, j):
        if isinstance(src, dict) and isinstance(src.get("totalCount"), (int, float)):
            return int(src["totalCount"])
    return 0


def _aldi_price(p):
    pr = p.get("price") if isinstance(p.get("price"), dict) else {}
    for k in ("amountRelevant", "amount", "value"):
        v = pr.get(k)
        if isinstance(v, (int, float)):
            # ALDI liefert Cent-Beträge als Ganzzahl (149 = 1,49 €)
            return f"{v / 100:.2f}" if isinstance(v, int) else f"{v:.2f}"
    return ""


def fetch_aldi(debug=False):
    today = dt.date.today()
    monday = today - dt.timedelta(days=today.weekday())
    out, requests = [], 0
    for i in range(ALDI_DAYS):
        day = monday + dt.timedelta(days=i)
        for page in range(5):
            if requests:
                time.sleep(0.4)  # ALDI mag keine Schnellfeuer-Anfragen
            requests += 1
            j = _aldi_search(day, page * ALDI_LIMIT, debug and requests == 1)
            products = _aldi_products(j)
            total = _aldi_total(j)
            if total > 800:
                raise RuntimeError(f"Filter nach Angebotstag wirkt nicht ({total} Treffer)")
            if not products:
                break
            for p in products:
                if not p.get("sku"):
                    continue
                pr = p.get("price") if isinstance(p.get("price"), dict) else {}
                cats = p.get("categories") or []
                title = " ".join(x for x in (p.get("brandName"), p.get("name")) if x).strip()
                sub = " · ".join(x for x in (p.get("sellingSize"), pr.get("comparisonDisplay")) if x)
                if title:
                    out.append({"chain": "ALDI SÜD", "title": title, "subtitle": sub,
                                "price": _aldi_price(p),
                                "priceOld": "", "app": False, "validFrom": day.isoformat(),
                                "validTo": _saturday(day).isoformat(),
                                "category": (cats[-1].get("name") if cats and isinstance(cats[-1], dict) else "") or ""})
            if len(products) < ALDI_LIMIT or (total and (page + 1) * ALDI_LIMIT >= total):
                break
    if not out:
        raise RuntimeError("keine Angebote erhalten")
    return out



# ----------------------------------------------------------------- ALDI SÜD (Webseite, Ausweichweg)
ALDI_SITE = "https://www.aldi-sued.de"
ALDI_TAGS = {"tiefkühlung", "kühlung", "aktion", "regional", "verfügbar", "vegan", "vegetarisch", "neu", "·", "•"}


class _Links(HTMLParser):
    """Sammelt Links (href + sichtbarer Text) einer Seite."""
    def __init__(self):
        super().__init__(convert_charrefs=True)
        self.links, self._cur, self._skip = [], None, 0

    def handle_starttag(self, tag, attrs):
        if tag in ("script", "style", "noscript"):
            self._skip += 1
        if tag == "a" and self._cur is None:
            self._cur = [dict(attrs).get("href") or "", []]

    def handle_endtag(self, tag):
        if tag in ("script", "style", "noscript") and self._skip:
            self._skip -= 1
        if tag == "a" and self._cur is not None:
            href, parts = self._cur
            self.links.append((href, re.sub(r"\s+", " ", " ".join(parts)).strip()))
            self._cur = None

    def handle_data(self, data):
        if self._cur is not None and not self._skip and data.strip():
            self._cur[1].append(data.strip())


def parse_aldi_product(text, day):
    """Eine Produktkachel: '<Name> Verfügbar ab TT.MM.JJJJ [Tags] [MARKE] <Name> [Größe (Grundpreis)] <Preis> €'."""
    m = re.match(r"^(?P<name>.+?)\s+Verfügbar ab (?P<d>\d{2})\.(?P<m>\d{2})\.(?P<y>\d{4})\s*(?P<rest>.*)$", text)
    if not m:
        # Ohne "Verfügbar ab": Titel = Text bis zum Preis, Start = Aktionstag der Seite
        pm0 = re.search(r"(\d{1,4},\d{2})\s*€(?![/\d])", text)
        if not pm0 or not text[:pm0.start()].strip():
            return None
        d0 = day.isoformat()
        return {"chain": "ALDI SÜD", "title": text[:pm0.start()].strip()[:160], "subtitle": "", "price": pm0[1].replace(",", "."),
                "priceOld": "", "app": False, "validFrom": d0, "validTo": _saturday(day).isoformat(), "category": ""}
    name, rest = m["name"].strip(), m["rest"]
    vfrom = f"{m['y']}-{m['m']}-{m['d']}"
    pm = re.search(r"(\d{1,4},\d{2})\s*€(?![/\d])", rest)
    price = pm[1].replace(",", ".") if pm else ""
    head = rest[:pm.start()] if pm else rest
    idx = head.find(name)
    if idx >= 0:
        left, after = head[:idx].strip(), head[idx + len(name):].strip()
    else:
        left, after = "", ""
    toks = left.split()
    brand = []
    while toks and (toks[-1] in ("·", "•") or (toks[-1].upper() == toks[-1] and any(c.isalpha() for c in toks[-1]))):
        t = toks.pop()
        if t not in ("·", "•"):
            brand.insert(0, t)
    category = " ".join(t for t in toks if t.lower() not in ("·", "•", "aktion")).strip()
    title = " ".join(brand + [name]).strip()
    return {"chain": "ALDI SÜD", "title": title, "subtitle": after, "price": price, "priceOld": "",
            "app": False, "validFrom": vfrom or day.isoformat(), "validTo": _saturday(dt.date.fromisoformat(vfrom or day.isoformat())).isoformat(),
            "category": category}


def fetch_aldi_web(debug=False):
    html = http_get(f"{ALDI_SITE}/angebote")
    if debug:
        Path("debug_aldi_web.html").write_text(html, encoding="utf-8")
    lp = _Links()
    lp.feed(html)
    days = []
    for href, _ in lp.links:
        m = re.search(r"/angebote/(\d{4}-\d{2}-\d{2})$", href.split("?")[0].split("#")[0])
        if m and "?" not in href and m[1] not in days:
            days.append(m[1])
    today = dt.date.today()
    days = [d for d in days if _saturday(dt.date.fromisoformat(d)) >= today]
    if not days:
        raise RuntimeError("keine Aktionstage auf der ALDI-Angebotsseite gefunden")
    out, seen, requests = [], set(), 0
    diag = f"{len(days)} Tage"
    for d in days:
        day = dt.date.fromisoformat(d)
        page, pages = 1, 1
        while page <= pages and page <= 12:
            url = f"{ALDI_SITE}/angebote/{d}" + (f"?page={page}" if page > 1 else "")
            if requests:
                time.sleep(0.5)
            requests += 1
            h = http_get(url)
            pl = _Links()
            pl.feed(h)
            prods = [(href, t) for href, t in pl.links if "/produkt/" in href]
            if len(diag) < 400 and page == 1:
                i = h.find("/produkt/")
                diag += (f" | {d}: HTML {len(h)} Zeichen, {len(pl.links)} Links, {len(prods)} Produkt-Links, "
                         f"{h.count('Verfügbar ab')}x 'Verfügbar ab'"
                         + (f", erster Link: {prods[0][1][:90]!r}" if prods else f", Anfang: {re.sub(chr(10), ' ', h[i - 40:i + 120])!r}" if i >= 0 else f", Titel: {re.sub(chr(10), ' ', h[:0])}"))
            if page == 1:
                nums = [int(x) for href, _ in pl.links for x in re.findall(r"[?&]page=(\d+)", href)]
                tot = re.search(r"Ab \w+, \d+\. \w+ \((\d+)\)", re.sub(r"\s+", " ", " ".join(_text_of(h))))
                per = max(len(prods), 1)
                pages = max([1] + nums + ([-(-int(tot[1]) // per)] if tot else []))
            if not prods:
                break
            for href, t in prods:
                if href in seen:
                    continue
                seen.add(href)
                o = parse_aldi_product(t, day)
                if o and o["title"]:
                    out.append(o)
            page += 1
    if not out:
        raise RuntimeError("keine Produkte auf den ALDI-Seiten gefunden (" + diag + ")")
    return out


def _text_of(html):
    p = _Text()
    p.feed(html)
    return p.parts


def fetch_aldi_auto(debug=False):
    """Erst die Produkt-Schnittstelle, bei Fehler (z. B. 403 auf GitHub) die Webseite."""
    try:
        return {"via": "api"}, fetch_aldi(debug)
    except Exception as e1:
        try:
            return {"via": "web"}, fetch_aldi_web(debug)
        except Exception as e2:
            raise RuntimeError(f"Schnittstelle: {e1} | Webseite: {e2}")


# ----------------------------------------------------------------- Hauptprogramm
def migrate(old):
    """Alte Dateiformate (nur Schlüssel 'edeka'/'aldi') auf Quellen je Markt umstellen."""
    if not isinstance(old, dict):
        return [], {}
    offs = [dict(o) for o in old.get("offers", []) if isinstance(o, dict)]
    srcs = old.get("sources", {}) if isinstance(old.get("sources"), dict) else {}
    edeka_id = (srcs.get("edeka") or {}).get("marketId", "")
    new_srcs = {}
    for k, v in srcs.items():
        v = dict(v)
        if k == "edeka":
            k = "edeka:" + edeka_id if edeka_id else "edeka"
            v.setdefault("label", v.get("marketName") or "EDEKA")
        elif k == "aldi":
            v.setdefault("label", "ALDI SÜD")
        new_srcs[k] = v
    for o in offs:
        if "source" not in o:
            o["source"] = "aldi" if o.get("chain") == "ALDI SÜD" else ("edeka:" + edeka_id if edeka_id else "edeka")
        if "market" not in o:
            o["market"] = (new_srcs.get(o["source"]) or {}).get("label") or o.get("chain", "")
    return offs, new_srcs


def parse_markets(values):
    out = []
    for v in values:
        mid, _, label = v.partition("=")
        mid = mid.strip()
        if mid:
            out.append((mid, label.strip()))
    return out


def main():
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")
    ap = argparse.ArgumentParser(description="Angebote sammeln und offers.json schreiben")
    ap.add_argument("--markt", action="append", default=[])
    ap.add_argument("--out", default=str(Path(__file__).with_name("offers.json")))
    ap.add_argument("--kein-edeka", action="store_true")
    ap.add_argument("--kein-aldi", action="store_true")
    ap.add_argument("--debug", action="store_true")
    a = ap.parse_args()
    out_path = Path(a.out)
    markets = parse_markets(a.markt) or list(EDEKA_MARKETS)

    old = {}
    if out_path.exists():
        try:
            old = json.loads(out_path.read_text(encoding="utf-8"))
        except Exception:
            old = {}
    old_offers, old_sources = migrate(old)

    offers, sources, ok_any = [], {}, False

    def carry(match, error=None):
        """Bisherige Angebote/Quellen übernehmen (Quelle übersprungen oder fehlgeschlagen)."""
        for k, v in old_sources.items():
            if match(k):
                sinfo = dict(v)
                prev = [o for o in old_offers if o.get("source") == k]
                sinfo["count"] = len(prev)
                if error is not None:
                    sinfo.update(error=error, stale=True)
                sources[k] = sinfo
        offers.extend(o for o in old_offers if match(o.get("source", "")))

    def run(key, label, fn):
        nonlocal ok_any
        try:
            info, got = fn()
            for o in got:
                o["source"], o["market"] = key, label
            info.update(label=label, count=len(got), error="")
            sources[key] = info
            offers.extend(got)
            ok_any = True
            print(f"{label}: {len(got)} Angebote gelesen")
        except Exception as e:
            print(f"{label}: FEHLER - {e}")
            had = any(o.get("source") == key for o in old_offers)
            carry(lambda k, key=key: k == key, error=str(e))
            if key not in sources:
                sources[key] = {"label": label, "count": 0, "error": str(e), "stale": True}
            if had:
                print(f"  (übernehme {sources[key]['count']} ältere Angebote aus der bisherigen Datei)")

    if a.kein_edeka:
        carry(lambda k: k.startswith("edeka"))
    else:
        for mid, label in markets:
            def fn(mid=mid):
                return fetch_edeka(mid, a.debug)
            lbl = label or next((v.get("label") for k, v in old_sources.items() if k == "edeka:" + mid), "") or ("EDEKA " + mid)
            run("edeka:" + mid, lbl, fn)
            # Wurde kein Kurzname vergeben, den Namen der Marktseite verwenden
            if not label and sources.get("edeka:" + mid, {}).get("marketName") and not sources["edeka:" + mid].get("error"):
                nm = sources["edeka:" + mid]["marketName"]
                sources["edeka:" + mid]["label"] = nm
                for o in offers:
                    if o.get("source") == "edeka:" + mid:
                        o["market"] = nm
    if a.kein_aldi:
        carry(lambda k: k == "aldi")
    else:
        run("aldi", "ALDI SÜD", lambda: fetch_aldi_auto(a.debug))

    if not ok_any:
        print("Keine Quelle hat funktioniert - bestehende Datei bleibt unverändert.")
        return 1
    data = {"generated": dt.datetime.now().isoformat(timespec="seconds"), "sources": sources, "offers": offers}
    out_path.write_text(json.dumps(data, ensure_ascii=False, indent=1), encoding="utf-8")
    print(f"\n{len(offers)} Angebote gespeichert in {out_path}")
    print("Nächster Schritt: offers.json im GitHub-Repository hochladen (Add file > Upload files).")
    return 0


if __name__ == "__main__":
    sys.exit(main())
