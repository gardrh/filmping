#!/usr/bin/env python3
"""Lenkesjekker for filmtilgjengelighet.
Leser lenker fra kolonnene 'Strømming (betalt)' og 'Gratis / åpne tjenester'
(hyperlenke eller URL som celletekst), sjekker hver lenke og sammenligner med forrige kjøring.
Bruk: python3 linkcheck.py testsettfilm.xlsx [--state state.json] [--out rapport]
"""
import argparse, csv, datetime as dt, hashlib, json, re, sys, time, unicodedata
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

def check(sess, item):
    r = {"checked": dt.datetime.now().isoformat(timespec="seconds")}
    try:
        resp = sess.get(item["url"], timeout=TIMEOUT, allow_redirects=True)
    except requests.RequestException as e:
        return {**r, "status": "FEIL", "detalj": type(e).__name__}
    code = resp.status_code
    r.update(http=code, final_url=resp.url)
    if code in (404, 410):
        return {**r, "status": "BRUTT", "detalj": f"HTTP {code}"}
    if code in (401, 403, 429) or code >= 500:
        return {**r, "status": "IKKE_NADD", "detalj": f"HTTP {code} (blokkert/feil hos tjenesten)"}
    txt = text_of(resp.text)
    r["innhold_hash"] = hashlib.sha1(norm(txt)[:20000].encode()).hexdigest()[:12]
    r["tittel_funnet"] = norm(item["title"]) in norm(txt)
    moved = urlparse(resp.url).path.rstrip("/") != urlparse(item["url"]).path.rstrip("/")
    if moved:
        return {**r, "status": "FLYTTET", "detalj": f"omdirigert til {resp.url}"}
    if not r["tittel_funnet"]:
        return {**r, "status": "TITTEL_MANGLER", "detalj": "siden svarer, men tittelen står ikke i teksten (kan være JavaScript-side eller fjernet)"}
    return {**r, "status": "OK", "detalj": ""}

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
    prob = [r for r in rows if r["status"] != "OK"]
    chg = [r for r in rows if r["endret"]]
    with open(a.out + ".md", "w", encoding="utf-8") as f:
        f.write(f"# Lenkerapport {dt.date.today()}\n\n{len(rows)} lenker sjekket, {len(prob)} med avvik, {len(chg)} endret siden forrige kjøring.\n\n")
        for title, rs in (("Endret siden sist", chg), ("Avvik", prob)):
            f.write(f"## {title}\n\n")
            for r in rs: f.write(f"- **{r['tittel']}**: {r['status']} (før: {r['forrige_status']}) {r['detalj']} <{r['url']}>\n")
            f.write("\n")
    print(f"\n{len(rows)} lenker, {len(prob)} avvik, {len(chg)} endret. Rapport: {a.out}.md / .csv")

if __name__ == "__main__":
    main()
