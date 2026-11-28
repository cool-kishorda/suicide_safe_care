"""Download the corpus article PDFs from PubMed Central (they are not redistributed here).

Reads data/corpus/corpus_articles.csv (built by resolve_pmcids.py) and saves each article to
the path the pipeline expects (test_data/Done/Batch-N/<original file name>.pdf), so that
document identifiers, which are derived from the file names, match the published outputs.

Uses the PMC Open Access web service (https://www.ncbi.nlm.nih.gov/pmc/tools/oa-service/).
Articles whose PDF is not offered by that service are listed at the end; they can be
downloaded manually from https://pmc.ncbi.nlm.nih.gov/articles/<PMCID>/.

Usage: python postprocessing/download_corpus_pdfs.py [--limit N]
"""
import argparse
import csv
import io
import os
import tarfile
import time
import urllib.request
import xml.etree.ElementTree as ET

LIST = "data/corpus/corpus_articles.csv"
OA = "https://www.ncbi.nlm.nih.gov/pmc/utils/oa/oa.fcgi?id={}"


def fetch(url):
    url = url.replace("ftp://ftp.ncbi.nlm.nih.gov", "https://ftp.ncbi.nlm.nih.gov")
    with urllib.request.urlopen(url, timeout=120) as r:
        return r.read()


def pdf_for(pmcid):
    root = ET.fromstring(fetch(OA.format(pmcid)))
    links = {l.get("format"): l.get("href") for l in root.iter("link")}
    if "pdf" in links:
        return fetch(links["pdf"])
    if "tgz" in links:  # package: take the largest PDF inside
        with tarfile.open(fileobj=io.BytesIO(fetch(links["tgz"])), mode="r:gz") as t:
            pdfs = [m for m in t.getmembers() if m.name.lower().endswith(".pdf")]
            if pdfs:
                return t.extractfile(max(pdfs, key=lambda m: m.size)).read()
    return None


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--limit", type=int, default=None)
    a = ap.parse_args()
    rows = list(csv.DictReader(open(LIST, encoding="utf-8")))[: a.limit]
    missing = []
    for n, r in enumerate(rows, 1):
        dest = r["pdf_file"]
        if os.path.exists(dest) or not r["pmcid"]:
            if not r["pmcid"]:
                missing.append((dest, "no PMCID"))
            continue
        try:
            data = pdf_for(r["pmcid"])
        except Exception as e:  # network or service error
            data, err = None, str(e)
        else:
            err = "no PDF offered by the PMC OA service"
        if data:
            os.makedirs(os.path.dirname(dest), exist_ok=True)
            with open(dest, "wb") as f:
                f.write(data)
        else:
            missing.append((dest, f"{r['pmcid']}: {err}"))
        time.sleep(0.4)
        if n % 50 == 0:
            print(f"{n}/{len(rows)}", flush=True)
    print(f"Done. {len(rows) - len(missing)} available, {len(missing)} to fetch manually:")
    for dest, why in missing:
        print(f"  {dest}  ({why})")


if __name__ == "__main__":
    main()
