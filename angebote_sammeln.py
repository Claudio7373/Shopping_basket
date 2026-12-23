#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
angebote_sammeln.py  -  Komponente 1: Auswertung auf dem Windows-PC (manuell starten)

Holt aktuelle Angebote und schreibt sie in die Datei offers.json:
  - EDEKA: die Angebotsseite Deines Marktes auf edeka.de (lokale Angebote, Text wird aus der Webseite gelesen)
  - ALDI SÜD: öffentliche Produkt-Schnittstelle (bundesweite Wochenangebote)

Aufruf (in PowerShell, im Ordner dieser Datei):
    python angebote_sammeln.py
Optionen:
    --markt 046236     EDEKA-Marktnummer (Standard siehe EDEKA_MARKET_ID)
    --out PFAD         Zieldatei (Standard: offers.json neben diesem Skript)
    --kein-edeka       EDEKA überspringen
    --kein-aldi        ALDI SÜD überspringen
    --debug            rohe Antworten als debug_*.txt speichern (zur Fehlersuche)

Nur Python-Standardbibliothek, keine Installation nötig. Inoffizielle Quellen, nur für den privaten Gebrauch.
Danach offers.json im GitHub-Repository der App hochladen (Add file > Upload files), vorhandene Datei wird ersetzt.
"""
import argparse, datetime as dt, json, re, sys, time
from html.parser import HTMLParser
from pathlib import Path
from urllib.error import HTTPError
from urllib.request import Request, urlopen

EDEKA_MARKET_ID = "046236"
ALDI_BASE = "https://api.aldi-sued.de"
ALDI_SERVICE_POINT = "B384"   # beliebige gültige Filiale, Angebote sind nicht filialabhängig
ALDI_LIMIT = 60               # erlaubt: 12, 16, 24, 30, 32, 48, 60
ALDI_DAYS = 14                # Montag dieser Woche + 13 Tage
UA = ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) "
      "Chrome/124.0 Safari/537.36")


# ----------------------------------------------------------------- HTTP
def http_get(url, accept="text/html,application/xhtml+xml,application/json;q=0.9,*/*;q=0.8"):
    headers = {"User-Agent": UA, "Accept": accept, "Accept-Language": "de-DE,de;q=0.9"}
    try:
        with urlopen(Request(url, headers=headers), timeout=40) as r:
            return r.read().decode("utf-8", "replace")
    except HTTPError as e:
        if e.code != 403:
            raise
        # Zweiter Versuch ohne Browser-Kennung (manche Schnittstellen mögen das lieber)
        with urlopen(Request(url, headers={"Accept": "application/json"}), timeout=40) as r:
            return r.read().decode("utf-8", "replace")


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
        Path("debug_edeka.html").write_text(html, encoding="utf-8")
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


# ----------------------------------------------------------------- Hauptprogramm
def main():
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")
    ap = argparse.ArgumentParser(description="Angebote sammeln und offers.json schreiben")
    ap.add_argument("--markt", default=EDEKA_MARKET_ID)
    ap.add_argument("--out", default=str(Path(__file__).with_name("offers.json")))
    ap.add_argument("--kein-edeka", action="store_true")
    ap.add_argument("--kein-aldi", action="store_true")
    ap.add_argument("--debug", action="store_true")
    a = ap.parse_args()
    out_path = Path(a.out)

    old = {}
    if out_path.exists():
        try:
            old = json.loads(out_path.read_text(encoding="utf-8"))
        except Exception:
            old = {}
    old_offers = old.get("offers", []) if isinstance(old, dict) else []
    old_sources = old.get("sources", {}) if isinstance(old, dict) else {}

    offers, sources, ok_any = [], {}, False

    def run(key, chain, enabled, fn):
        nonlocal ok_any
        if not enabled:
            # Übersprungene Kette: bisherige Angebote und Quellenangaben unverändert übernehmen
            prev = [o for o in old_offers if o.get("chain") == chain]
            if prev or key in old_sources:
                sinfo = dict(old_sources.get(key, {}))
                sinfo["count"] = len(prev)
                sources[key] = sinfo
                offers.extend(prev)
            return
        try:
            info, got = fn()
            info.update(count=len(got), error="")
            sources[key] = info
            offers.extend(got)
            ok_any = True
            print(f"{chain}: {len(got)} Angebote gelesen")
        except Exception as e:
            print(f"{chain}: FEHLER - {e}")
            prev = [o for o in old_offers if o.get("chain") == chain]
            s = dict(old_sources.get(key, {}))
            s.update(count=len(prev), error=str(e), stale=True)
            sources[key] = s
            offers.extend(prev)
            if prev:
                print(f"  (übernehme {len(prev)} ältere {chain}-Angebote aus der bisherigen Datei)")

    run("edeka", "EDEKA", not a.kein_edeka, lambda: fetch_edeka(a.markt, a.debug))
    run("aldi", "ALDI SÜD", not a.kein_aldi, lambda: (({}), fetch_aldi(a.debug)))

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
