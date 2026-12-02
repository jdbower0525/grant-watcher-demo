#!/usr/bin/env python3
"""Build the GitHub Pages site for the demo.

Copies the landing page from site-src/, every digest from reports/, and writes
runs.json - a list of past runs with the headline numbers from each digest - that
the landing page reads.

Run by the workflows after each scraper run and whenever the landing page changes.
Usage:  python build_site.py   (output goes to ./site)
"""
import html
import json
import os
import re
import shutil
from pathlib import Path

HERE = Path(__file__).resolve().parent
REPORTS = HERE / "reports"
SRC = HERE / "site-src"
SITE = HERE / "site"

SUMMARY_RE = re.compile(r"<p class='summary'>(.*?)</p>", re.S)
SPAN_RE = re.compile(r"<span>([^<:]+):\s*(\d+)</span>")
META_RE = re.compile(r"Run took (\d+)s &middot; (\d+) pages checked")


def summarize(path):
    text = path.read_text(encoding="utf-8", errors="replace")
    counts = {}
    m = SUMMARY_RE.search(text)
    if m:
        for label, n in SPAN_RE.findall(m.group(1)):
            counts[html.unescape(label).strip()] = int(n)
    meta = META_RE.search(text)
    return {
        "date": path.stem.removeprefix("digest_"),
        "file": f"digests/{path.name}",
        "bytes": path.stat().st_size,
        "seconds": int(meta.group(1)) if meta else None,
        "pages_checked": int(meta.group(2)) if meta else None,
        "counts": counts,
    }


def main():
    if SITE.exists():
        shutil.rmtree(SITE)
    (SITE / "digests").mkdir(parents=True)

    for f in SRC.iterdir():
        if f.is_file():
            shutil.copy2(f, SITE / f.name)

    runs = []
    for d in sorted(REPORTS.glob("digest_*.html"), reverse=True):
        shutil.copy2(d, SITE / "digests" / d.name)
        runs.append(summarize(d))
    if (REPORTS / "latest.html").exists():
        shutil.copy2(REPORTS / "latest.html", SITE / "latest.html")

    repo = os.environ.get("GITHUB_REPOSITORY", "")
    manifest = {"repository": repo, "workflow_file": "grant-watcher.yml", "runs": runs}
    (SITE / "runs.json").write_text(json.dumps(manifest, indent=1), encoding="utf-8")
    # Old bookmark: archive.html used to list past digests.
    (SITE / "archive.html").write_text(
        "<!DOCTYPE html><meta charset='utf-8'><meta http-equiv='refresh' content='0; url=./#runs'>"
        "<a href='./#runs'>Past digests</a>", encoding="utf-8")
    (SITE / ".nojekyll").write_text("", encoding="utf-8")
    print(f"Site built in {SITE}: {len(runs)} digest(s)")


if __name__ == "__main__":
    main()
