"""Resolve each corpus article to its PubMed Central identifier (PMCID).

The article PDFs are open access but are not redistributed; instead the repository lists
their PMCIDs (data/corpus/corpus_articles.csv) and download_corpus_pdfs.py fetches them.

For each PDF in test_data/Done/Batch-*/ (authors' copy), the PMCID is found by, in order:
  1. a [PMCnnnn] tag already in the file name;
  2. the DOI printed in the article (first two pages), searched in PMC;
  3. the title (file name, or PDF metadata when the file name is truncated), searched in
     PMC's title field and accepted only if the returned title is a close match.
Queries go to NCBI E-utilities (public; no API key), at most ~3 requests per second.
Only DOIs and article titles are sent.
"""
import csv
import difflib
import glob
import json
import os
import re
import time
import urllib.parse
import urllib.request

import fitz  # PyMuPDF

OUT = "data/corpus/corpus_articles.csv"
EUTILS = "https://eutils.ncbi.nlm.nih.gov/entrez/eutils"
TOOL = "docrag_pmcid_lookup"
DOI_RE = re.compile(r"\b(10\.\d{4,9}/[^\s\"<>]+)", re.I)


def get(url, params, tries=4):
    q = urllib.parse.urlencode({**params, "tool": TOOL, "retmode": "json"})
    for k in range(tries):
        try:
            time.sleep(0.36)
            with urllib.request.urlopen(f"{url}?{q}", timeout=30) as r:
                return json.load(r)
        except Exception:
            time.sleep(2 * (k + 1))
    return None


def esearch(term):
    d = get(f"{EUTILS}/esearch.fcgi", {"db": "pmc", "term": term, "retmax": 5})
    return (d or {}).get("esearchresult", {}).get("idlist", [])


def idconv_doi(doi):
    """NCBI PMC ID Converter: DOI -> PMCID (more reliable than a DOI search for some records)."""
    d = get("https://www.ncbi.nlm.nih.gov/pmc/utils/idconv/v1.0/", {"ids": doi, "format": "json"}) or {}
    recs = d.get("records") or []
    return recs[0].get("pmcid") if recs and recs[0].get("pmcid") else None


def via_pubmed(title):
    """Fallback: title search in PubMed, close title match, then PMID -> PMCID."""
    words = [w for w in norm(title) if len(w) > 2]
    for k in (12, 7):
        d = get(f"{EUTILS}/esearch.fcgi", {"db": "pubmed", "term": " ".join(words[:k]) + "[Title]", "retmax": 5})
        ids = (d or {}).get("esearchresult", {}).get("idlist", [])
        if not ids:
            continue
        s = get(f"{EUTILS}/esummary.fcgi", {"db": "pubmed", "id": ",".join(ids)}) or {}
        res = s.get("result", {})
        best = max(ids, key=lambda i: similarity(title, res.get(i, {}).get("title", "")))
        score = similarity(title, res.get(best, {}).get("title", ""))
        if score >= 0.85:
            for aid in res.get(best, {}).get("articleids", []):
                if aid.get("idtype") == "pmc" and aid.get("value", "").startswith("PMC"):
                    return aid["value"], score
            conv = get("https://www.ncbi.nlm.nih.gov/pmc/utils/idconv/v1.0/", {"ids": best, "format": "json"}) or {}
            recs = conv.get("records") or []
            if recs and recs[0].get("pmcid"):
                return recs[0]["pmcid"], score
            return None, score
    return None, None


def esummary_titles(ids):
    if not ids:
        return {}
    d = get(f"{EUTILS}/esummary.fcgi", {"db": "pmc", "id": ",".join(ids)}) or {}
    res = d.get("result", {})
    return {i: res.get(i, {}).get("title", "") for i in ids}


def norm(t):
    return re.sub(r"[^a-z0-9 ]+", " ", t.lower()).split()


def similarity(a, b):
    return difflib.SequenceMatcher(None, " ".join(norm(a)), " ".join(norm(b))).ratio()


def doi_from_pdf(path):
    try:
        with fitz.open(path) as d:
            text = " ".join(d[i].get_text() for i in range(min(2, d.page_count)))
    except Exception:
        return None
    m = DOI_RE.search(text)
    return m.group(1).rstrip(".,;)]") if m else None


def title_for(path, stem):
    t = re.sub(r"\[PMC\d+\]", "", stem).replace("_compressed", "").strip()
    if "~" in t or len(t) < 25:  # truncated 8.3 file names: fall back to PDF metadata
        try:
            with fitz.open(path) as d:
                meta = (d.metadata or {}).get("title") or ""
            if len(meta) > 20:
                t = meta
        except Exception:
            pass
    return re.sub(r"\s+", " ", t.replace("- ", ": ")).strip()


def main():
    rows, done = [], {}
    if os.path.exists(OUT):  # resume
        for r in csv.DictReader(open(OUT, encoding="utf-8")):
            done[r["pdf_file"]] = r
    pdfs = sorted(glob.glob("test_data/Done/Batch-*/*.pdf"))
    for n, path in enumerate(pdfs, 1):
        rel = path.replace("\\", "/")
        if rel in done and done[rel]["pmcid"]:
            rows.append(done[rel])
            continue
        stem = os.path.splitext(os.path.basename(path))[0]
        rec = {"pdf_file": rel, "batch": rel.split("/")[2], "title_searched": "", "doi": "",
               "pmcid": "", "method": "", "title_match": ""}
        m = re.search(r"\[(PMC\d+)\]", stem)
        if m:
            rec.update(pmcid=m.group(1), method="file name")
        if not rec["pmcid"]:
            doi = doi_from_pdf(path)
            if doi:
                rec["doi"] = doi
                ids = esearch(f"{doi}[doi]")
                if len(ids) == 1:
                    rec.update(pmcid=f"PMC{ids[0]}", method="DOI")
                else:
                    pmcid = idconv_doi(doi)
                    if pmcid:
                        rec.update(pmcid=pmcid, method="DOI (ID converter)")
        if not rec["pmcid"]:
            title = title_for(path, stem)
            rec["title_searched"] = title
            words = [w for w in norm(title) if len(w) > 2]
            best = None
            # progressively fewer title words: long titles often contain a word PMC indexes differently
            for k in (20, 10, 6):
                ids = esearch(" AND ".join(f"{w}[Title]" for w in words[:k])) if words else []
                cand = max(esummary_titles(ids).items(), key=lambda kv: similarity(title, kv[1]), default=None)
                if cand and (best is None or similarity(title, cand[1]) > similarity(title, best[1])):
                    best = cand
                if best and similarity(title, best[1]) >= 0.85:
                    break
            if best:
                score = similarity(title, best[1])
                rec["title_match"] = f"{score:.2f}"
                if score >= 0.85:
                    rec.update(pmcid=f"PMC{best[0]}", method="title search")
            if not rec["pmcid"]:
                pmcid, score = via_pubmed(title)
                if pmcid:
                    rec.update(pmcid=pmcid, method="PubMed title search", title_match=f"{score:.2f}")
        rows.append(rec)
        if n % 25 == 0:
            print(f"{n}/{len(pdfs)} resolved {sum(bool(r['pmcid']) for r in rows)}", flush=True)
            _write(rows)
    rows = finalize(rows)
    _write(rows)
    ok = sum(bool(r["pmcid"]) for r in rows if r["analysed"] == "yes")
    print(f"Analysed articles: {sum(r['analysed'] == 'yes' for r in rows)}; with PMCID: {ok}")
    ok = sum(bool(r["pmcid"]) for r in rows)
    by = {}
    for r in rows:
        by[r["method"] or "unresolved"] = by.get(r["method"] or "unresolved", 0) + 1
    print(f"Resolved {ok}/{len(rows)} PDFs to a PMCID; by method: {by}")


def finalize(rows):
    """Mark which PDFs were analysed (have pipeline outputs) and add analysed articles whose
    PDF is no longer in the folder, resolved by title. Duplicate copies of an article that
    produced no outputs are kept in the list but marked analysed = no."""
    docs = set()
    for f in glob.glob("test_results/Done/Batch-*/*.csv"):
        with open(f, encoding="utf-8") as fh:
            r = next(csv.DictReader(fh), None)
            if r:
                docs.add(r["doc_id"])
    stems = set()
    for r in rows:
        stem = os.path.splitext(os.path.basename(r["pdf_file"]))[0]
        stems.add(stem)
        r["analysed"] = "yes" if stem in docs else "no (duplicate copy; not analysed)"
    for doc in sorted(docs - stems):
        rec = {"pdf_file": f"(PDF not retained) {doc}", "batch": "", "title_searched": doc, "doi": "",
               "pmcid": "", "method": "", "title_match": "", "analysed": "yes"}
        words = [w for w in norm(doc) if len(w) > 2]
        for k in (20, 10, 6):
            ids = esearch(" AND ".join(f"{w}[Title]" for w in words[:k]))
            best = max(esummary_titles(ids).items(), key=lambda kv: similarity(doc, kv[1]), default=None)
            if best and similarity(doc, best[1]) >= 0.85:
                rec.update(pmcid=f"PMC{best[0]}", method="title search", title_match=f"{similarity(doc, best[1]):.2f}")
                break
        rows.append(rec)
    return rows


def _write(rows):
    os.makedirs(os.path.dirname(OUT), exist_ok=True)
    with open(OUT, "w", newline="", encoding="utf-8") as f:
        w = csv.DictWriter(f, fieldnames=["pdf_file", "batch", "title_searched", "doi", "pmcid",
                                          "method", "title_match", "analysed"], extrasaction="ignore")
        w.writeheader()
        w.writerows(rows)


if __name__ == "__main__":
    main()
