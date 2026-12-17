#!/usr/bin/env python3
"""Lenkesjekker for filmtilgjengelighet.
Leser lenker fra kolonnene 'Strømming (betalt)' og 'Gratis / åpne tjenester'
(hyperlenke eller URL som celletekst), sjekker hver lenke og sammenligner med forrige kjøring.
Bruk: python3 linkcheck.py testsettfilm.xlsx [--state state.json] [--out rapport]
"""
import argparse, csv, html as html_mod, datetime as dt, hashlib, json, re, sys, time, unicodedata
from urllib.parse import urlparse
import openpyxl, requests

COLS = ["Strømming (betalt)", "Gratis / åpne tjenester"]
UA = "Mozilla/5.0 (compatible; filmarv-linkcheck/0.1)"
DELAY = 3.0          # sekunder mellom kall, samme vert
TIMEOUT = 25
URL_RE = re.compile(r"https?://\S+")

def norm(s):
    s = unicodedata.normalize("NFKD", s.lower())
    s = "".join(c for c in s if not unicodedata.combining(c))
    s = s.replace("ø", "o").replace("æ", "ae").replace("å", "a")
    return re.sub(r"[^a-z0-9]+", " ", s).strip()

def norm_alt(s):
    """Som norm(), men æ->a, ø->o, å->a (noen tjenester skriver 'Kjare' for 'Kjære')."""
    s = s.lower().replace("æ", "a").replace("ø", "o").replace("å", "a")
    s = unicodedata.normalize("NFKD", s)
    s = "".join(c for c in s if not unicodedata.combining(c))
    return re.sub(r"[^a-z0-9]+", " ", s).strip()

def read_links(path):
    ws = openpyxl.load_workbook(path).active
    head = {c.value.strip(): c.column for c in ws[1] if isinstance(c.value, str)}
    cols = [head[c] for c in COLS if c in head]
    seen, out = set(), []
    for row in ws.iter_rows(min_row=2):
        title = row[0].value
        if not title: continue
        for ci in cols:
            c = row[ci - 1]
            urls = []
            if c.hyperlink and c.hyperlink.target: urls.append(c.hyperlink.target)
            if isinstance(c.value, str): urls += URL_RE.findall(c.value)
            for u in urls:
                u = u.strip()
                if (title, u) in seen: continue
                seen.add((title, u))
                out.append({"title": title, "url": u, "kolonne": head and ws.cell(1, ci).value})
    return out

def text_of(html):
    html = re.sub(r"(?is)<(script|style|noscript).*?</\1>", " ", html)
    return re.sub(r"\s+", " ", re.sub(r"(?s)<[^>]+>", " ", html))

def head_titles(raw):
    """<title>, og:title og twitter:title fra rå HTML (finnes ofte selv på JavaScript-sider)."""
    out = re.findall(r"(?is)<title[^>]*>(.*?)</title>", raw)
    for m in re.finditer(r"(?is)<meta[^>]+>", raw):
        tag = m.group(0)
        if re.search(r'(?i)(property|name)=["\'](og:title|twitter:title)["\']', tag):
            c = re.search(r'(?is)content=["\'](.*?)["\']', tag)
            if c: out.append(c.group(1))
    return " ".join(html_mod.unescape(x) for x in out)

PROBES = {}
def probe(sess, url):
    """Én gang per vert: hva svarer verten på en adresse som ikke finnes?"""
    p = urlparse(url); host = p.netloc
    if host not in PROBES:
        pu = f"{p.scheme}://{host}/__finnes-ikke-{hashlib.sha1(host.encode()).hexdigest()[:8]}"
        try:
            resp = sess.get(pu, timeout=TIMEOUT, allow_redirects=True)
            h = hashlib.sha1(norm(text_of(resp.text))[:20000].encode()).hexdigest()[:12]
            PROBES[host] = {"http": resp.status_code, "hash": h}
        except requests.RequestException:
            PROBES[host] = None
        time.sleep(DELAY)
    return PROBES[host]

def check(sess, item):
    r = {"checked": dt.datetime.now().isoformat(timespec="seconds")}
    try:
        resp = sess.get(item["url"], timeout=TIMEOUT, allow_redirects=True)
    except (requests.exceptions.SSLError, requests.exceptions.ConnectionError, requests.exceptions.Timeout) as e:
        return {**r, "status": "IKKE_NADD", "detalj": f"{type(e).__name__} (nettverk/sertifikat, ikke et tegn på at filmen er borte)"}
    except requests.RequestException as e:
        return {**r, "status": "FEIL", "detalj": type(e).__name__}
    code = resp.status_code
    r.update(http=code, final_url=resp.url)
    if code in (404, 410):
        return {**r, "status": "BRUTT", "detalj": f"HTTP {code}"}
    if code in (401, 403, 429) or code >= 500:
        return {**r, "status": "IKKE_NADD", "detalj": f"HTTP {code} (blokkert/feil hos tjenesten)"}
    raw = resp.text
    titles = head_titles(raw)
    txt = html_mod.unescape(text_of(raw))
    r["innhold_hash"] = hashlib.sha1(norm(txt)[:20000].encode()).hexdigest()[:12]
    want, want2 = norm(item["title"]), norm_alt(item["title"])
    in_body = want in norm(txt) or want2 in norm_alt(txt)
    in_head = want in norm(titles) or want2 in norm_alt(titles)
    r["tittel_funnet"] = in_body or in_head
    r["tittel_i"] = "tekst" if in_body else ("sidetittel" if in_head else "ingen")
    if urlparse(resp.url).path.rstrip("/") != urlparse(item["url"]).path.rstrip("/"):
        return {**r, "status": "FLYTTET", "detalj": f"omdirigert til {resp.url}"}
    if r["tittel_funnet"]:
        return {**r, "status": "OK", "detalj": "" if in_body else "tittel funnet i sidetittel (ikke i brødtekst)"}
    pr = probe(sess, item["url"])
    if pr and pr["http"] == 200 and pr["hash"] == r["innhold_hash"]:
        return {**r, "status": "USIKKER", "detalj": "samme innhold som en adresse som ikke finnes: feilside eller JavaScript-skall. Sjekk for hånd"}
    if pr and pr["http"] in (404, 410):
        return {**r, "status": "TITTEL_MANGLER", "detalj": "siden finnes (verten gir 404 for ukjente sider), men tittelen står ikke i teksten eller sidetittelen"}
    return {**r, "status": "TITTEL_MANGLER", "detalj": "siden svarer, men tittelen står ikke i teksten eller sidetittelen"}

def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("xlsx"); ap.add_argument("--state", default="state.json"); ap.add_argument("--out", default="rapport")
    a = ap.parse_args()
    items = read_links(a.xlsx)
    try: old = json.load(open(a.state))
    except FileNotFoundError: old = {}
    sess = requests.Session(); sess.headers["User-Agent"] = UA
    last = {}; new = {}; rows = []
    for it in items:
        host = urlparse(it["url"]).netloc
        wait = DELAY - (time.time() - last.get(host, 0))
        if wait > 0: time.sleep(wait)
        res = check(sess, it); last[host] = time.time()
        key = it["title"] + " | " + it["url"]
        prev = old.get(key, {})
        endret = bool(prev) and (prev.get("status") != res["status"] or
                 (res.get("innhold_hash") and prev.get("innhold_hash") not in (None, res["innhold_hash"]) and res["status"] == "OK" and False))
        new[key] = res
        rows.append({"tittel": it["title"], "kolonne": it["kolonne"], "url": it["url"],
                     "status": res["status"], "forrige_status": prev.get("status", "(ny)"),
                     "endret": "JA" if endret else "", "detalj": res.get("detalj", ""), "sjekket": res["checked"]})
        print(f'{res["status"]:15} {it["title"][:35]:35} {it["url"][:70]}')
    json.dump(new, open(a.state, "w"), ensure_ascii=False, indent=1)
    with open(a.out + ".csv", "w", newline="", encoding="utf-8") as f:
        w = csv.DictWriter(f, fieldnames=list(rows[0])); w.writeheader(); w.writerows(rows)
    prob = [r for r in rows if r["status"] not in ("OK", "IKKE_NADD")]
    ikke = [r for r in rows if r["status"] == "IKKE_NADD"]
    chg = [r for r in rows if r["endret"]]
    with open(a.out + ".md", "w", encoding="utf-8") as f:
        f.write(f"# Lenkerapport {dt.date.today()}\n\n{len(rows)} lenker sjekket, {len(prob)} med avvik, {len(ikke)} ikke nådd, {len(chg)} endret siden forrige kjøring.\n\n")
        for title, rs in (("Endret siden sist", chg), ("Avvik (sjekk for hånd)", prob), ("Ikke nådd (blokkert eller nettverksfeil, ikke bevis på at filmen er borte)", ikke)):
            f.write(f"## {title}\n\n")
            for r in rs: f.write(f"- **{r['tittel']}**: {r['status']} (før: {r['forrige_status']}) {r['detalj']} <{r['url']}>\n")
            f.write("\n")
    print(f"\n{len(rows)} lenker, {len(prob)} avvik, {len(ikke)} ikke nådd, {len(chg)} endret. Rapport: {a.out}.md / .csv")

if __name__ == "__main__":
    main()
