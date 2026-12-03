# /// script
# requires-python = ">=3.10"
# dependencies = ["openpyxl"]
# ///
"""Convert BioC phenotype annotations (exported from INCEpTION/WebAnno) to OMIA Excel sheets.

Usage:
    uv run bioc2xlsx.py                       # converts every BioC/<PMID>.txt/*.xml into xls/<PMID>.xlsx
    uv run bioc2xlsx.py BioC/28768473.txt     # convert just one folder
    uv run bioc2xlsx.py BioC/28768473.txt --disorder "Facial dysplasia syndrome in Bos taurus (taurine cattle)" \
        --omia-id OMIA:002090-9913 --sheet-name "FGFR2 - 002090-9913"

The PMID is taken from the folder name (e.g. "28768473.txt" -> 28768473).
Paper titles are fetched from PubMed and term labels from the EBI Ontology Lookup Service (OLS).
"""
import argparse
import json
import re
import sys
import urllib.parse
import urllib.request
import xml.etree.ElementTree as ET
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Font
from openpyxl.worksheet.datavalidation import DataValidation

BODY_SYSTEMS = [
    "UPHENO_9002003 - circulatory system phenotype",
    "UPHENO_0002833 - digestive system phenotype",
    "UPHENO_0002642 - genitourinary system phenotype",
    "UPHENO_0004064 - integumental system phenotype",
    "UPHENO_0004004 - lymphoid system phenotype",
    "UPHENO_0005092 - musculoskeletal system phenotype",
    "UPHENO_0004523 - nervous system phenotype",
    "UPHENO_0002832 - renal system phenotype",
    "UPHENO_0003055 - reproductive system phenotype",
    "UPHENO_0004536 - respiratory system phenotype",
    "UPHENO_0004494 - sensory system phenotype",
    "Miscellaneous",
]
HEADERS = ["PMID", "Paper Title", "upheno_tag", "upheno_term", "Term ID", "Body System(s)", "Comments"]
TAG_ORDER = {"!create": 0, "!rare": 1, "?unsure": 2}
USER_AGENT = "bioc2xlsx/1.0"
HERE = Path(__file__).resolve().parent
LABEL_CACHE_FILE = HERE / ".term_label_cache.json"


def http_get_json(url):
    req = urllib.request.Request(url, headers={"User-Agent": USER_AGENT, "Accept": "application/json"})
    with urllib.request.urlopen(req, timeout=30) as resp:
        return json.load(resp)


def fetch_title(pmid):
    url = "https://eutils.ncbi.nlm.nih.gov/entrez/eutils/esummary.fcgi?" + urllib.parse.urlencode(
        {"db": "pubmed", "id": pmid, "retmode": "json"})
    try:
        return http_get_json(url)["result"][str(pmid)]["title"].rstrip(".")
    except Exception as e:
        print(f"  warning: could not fetch title for PMID {pmid}: {e}", file=sys.stderr)
        return ""


def fetch_label(iri, cache):
    if iri in cache:
        return cache[iri]
    url = "https://www.ebi.ac.uk/ols4/api/terms?" + urllib.parse.urlencode({"iri": iri})
    label = ""
    try:
        terms = http_get_json(url).get("_embedded", {}).get("terms", [])
        # Prefer the record from the ontology that defines the term (e.g. MP for MP_ terms).
        prefix = iri.rsplit("/", 1)[-1].split("_")[0].lower()
        terms.sort(key=lambda t: t.get("ontology_name") != prefix)
        if terms:
            label = terms[0].get("label", "")
    except Exception as e:
        print(f"  warning: could not fetch label for {iri}: {e}", file=sys.stderr)
    if label:
        cache[iri] = label
    return label


def iri_to_curie(iri):
    local = iri.rsplit("/", 1)[-1]
    return local.replace("_", ":", 1)


def read_annotations(xml_files):
    """Return (term_rows, tag_rows) de-duplicated across all annotators' files."""
    terms = {}  # iri -> tag (or None)
    tagged = {}  # (tag, comment) -> None
    for f in xml_files:
        root = ET.parse(f).getroot()
        for ann in root.iter("annotation"):
            inf = {i.get("key"): (i.text or "").strip() for i in ann.findall("infon")}
            term, tag = inf.get("upheno_term"), inf.get("upheno_tag")
            comment = inf.get("upheno_comment") or (ann.findtext("text") or "").strip()
            if term:
                # keep a tag (e.g. ?unsure) if any annotation of this term carried one
                if tag or term not in terms:
                    terms[term] = tag or terms.get(term)
            elif tag:
                tagged.setdefault((tag, comment), None)
    return terms, list(tagged)


def build_workbook(pmid, title, terms, tagged, labels, disorder, omia_id, sheet_name):
    wb = Workbook()
    ws = wb.active
    ws.title = (sheet_name or str(pmid))[:31]
    bold = Font(bold=True)

    ws["A1"], ws["B1"] = "Disorder:", disorder
    ws["A2"], ws["B2"] = "OMIA ID:", omia_id
    ws["A1"].font = ws["A2"].font = bold
    for col, h in enumerate(HEADERS, 1):
        ws.cell(row=4, column=col, value=h).font = bold

    rows = []
    for tag, comment in sorted(tagged, key=lambda t: (TAG_ORDER.get(t[0], 9), t[1].lower())):
        rows.append([int(pmid), title, tag, comment, "N/A", None, None])
    term_rows = [[int(pmid), title, tag or "N/A", labels.get(iri) or "", iri_to_curie(iri), None, None]
                 for iri, tag in terms.items()]
    term_rows.sort(key=lambda r: (r[3].lower(), r[3].swapcase()))
    rows += term_rows
    for r in rows:
        ws.append(r)

    # Body-system lookup sheet + dropdown on column F
    ref = wb.create_sheet("Body System(s)")
    ref["A1"] = "Body System(s)"
    ref["A1"].font = bold
    for i, s in enumerate(BODY_SYSTEMS, 2):
        ref.cell(row=i, column=1, value=s)
    dv = DataValidation(type="list", formula1=f"='Body System(s)'!$A$2:$A${len(BODY_SYSTEMS) + 1}",
                        allow_blank=True)
    ws.add_data_validation(dv)
    dv.add(f"F5:F{max(5, 4 + len(rows) + 50)}")

    for col, width in zip("ABCDEFG", [11, 40, 11, 45, 16, 50, 50]):
        ws.column_dimensions[col].width = width
    ws.freeze_panes = "A5"
    return wb


def convert(folder, out_dir, cache, disorder="", omia_id="", sheet_name=None, force=False):
    folder = Path(folder)
    m = re.match(r"(\d+)", folder.name)
    if not m:
        print(f"skipping {folder}: folder name does not start with a PMID", file=sys.stderr)
        return
    pmid = m.group(1)
    out = out_dir / f"{pmid}.xlsx"
    if out.exists() and not force:
        print(f"skipping {folder.name}: {out} already exists (use --force to overwrite)", file=sys.stderr)
        return
    xml_files = sorted(folder.glob("*.xml"))
    if not xml_files:
        print(f"skipping {folder}: no .xml files", file=sys.stderr)
        return
    print(f"{folder.name}: {len(xml_files)} file(s)")
    terms, tagged = read_annotations(xml_files)
    labels = {iri: fetch_label(iri, cache) for iri in terms}
    title = fetch_title(pmid)
    wb = build_workbook(pmid, title, terms, tagged, labels, disorder, omia_id, sheet_name)
    out_dir.mkdir(parents=True, exist_ok=True)
    wb.save(out)
    missing = [iri_to_curie(i) for i, l in labels.items() if not l]
    print(f"  -> {out}  ({len(terms)} terms, {len(tagged)} tagged phenotypes)")
    if missing:
        print(f"  no label found for: {', '.join(missing)}", file=sys.stderr)


def main():
    p = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    p.add_argument("folders", nargs="*", help="BioC/<PMID>.txt folders (default: all under ./BioC)")
    p.add_argument("-o", "--out-dir", default=str(HERE / "xls"))
    p.add_argument("--disorder", default="", help="value for the 'Disorder:' cell")
    p.add_argument("--omia-id", default="", help="value for the 'OMIA ID:' cell")
    p.add_argument("--sheet-name", help="worksheet name (default: PMID)")
    p.add_argument("-f", "--force", action="store_true", help="overwrite existing .xlsx files")
    args = p.parse_args()

    folders = args.folders or sorted(d for d in (HERE / "BioC").iterdir() if d.is_dir())
    cache = json.loads(LABEL_CACHE_FILE.read_text()) if LABEL_CACHE_FILE.exists() else {}
    try:
        for f in folders:
            convert(f, Path(args.out_dir), cache, args.disorder, args.omia_id, args.sheet_name, args.force)
    finally:
        LABEL_CACHE_FILE.write_text(json.dumps(cache, indent=1, sort_keys=True))


if __name__ == "__main__":
    main()
