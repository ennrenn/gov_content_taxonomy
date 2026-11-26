#!/usr/bin/env python3
"""Rebuild the full GOV.UK topic taxonomy from the live Content API.

Method
  1. Read the GOV.UK homepage content item and take its links.level_one_taxons
     (the top-level branches). Nothing is hard-coded, so a new or removed
     branch is picked up on the next run.
  2. Fetch each branch from the Content API. One call returns the whole
     subtree under links.child_taxons.
  3. Flatten the tree into one row per taxon (keyed on content_id) and write
     an Excel workbook, a CSV and a JSON file.
  4. Compare with the previous JSON and write a change report (added,
     removed, renamed, moved, path changed).

Nothing is written to the publish directory if a branch fails to load, so a
bad run cannot overwrite the last good taxonomy.
"""
import argparse
import csv
import datetime as dt
import json
import os
import shutil
import sys
import time
from collections import Counter, OrderedDict

import openpyxl
import requests
from openpyxl.styles import Alignment, Font, PatternFill
from requests.adapters import HTTPAdapter
from urllib3.util.retry import Retry

BASE = os.environ.get("GOVUK_BASE", "https://www.gov.uk").rstrip("/")
CONTENT_API = f"{BASE}/api/content"
WEB_BASE = "https://www.gov.uk"
EXPECTED_TOP_LEVEL = 20
HOMEPAGE_TITLE = "GOV.UK homepage"

COLUMNS = [
    "Level", "Taxon title", "Base path", "Parent taxon title",
    "Parent base path", "Description", "Content ID", "Web URL", "API URL",
]
WIDTHS = [6, 45, 36, 36, 32, 45, 24, 42, 42]


def log(msg):
    print(msg, flush=True)


def warn(msg):
    # Shows as a yellow annotation on the run page in GitHub Actions.
    print(f"::warning::{msg}", flush=True)


def make_session():
    s = requests.Session()
    retry = Retry(
        total=5, backoff_factor=1.5,
        status_forcelist=(429, 500, 502, 503, 504),
        allowed_methods=("GET",), respect_retry_after_header=True,
    )
    s.mount("https://", HTTPAdapter(max_retries=retry))
    s.mount("http://", HTTPAdapter(max_retries=retry))
    s.headers.update({
        "User-Agent": "govuk-taxonomy-rebuild (GitHub Action; research use)",
        "Accept": "application/json",
    })
    return s


def fetch_json(session, path):
    url = CONTENT_API + (path if path.startswith("/") else "/" + path)
    if path in ("", "/"):
        url = CONTENT_API + "/"
    resp = session.get(url, timeout=60)
    resp.raise_for_status()
    return resp.json()


def api_path(base_path):
    """The Content API path for a taxon base path ('/money' -> '/money')."""
    return base_path if base_path.startswith("/") else "/" + base_path


def flatten(node, level, parent, rows, seen, dupes):
    """Depth-first walk of one branch. parent is (title, base_path)."""
    cid = node.get("content_id")
    if not cid:
        return
    title = (node.get("title") or "").strip() or "(untitled)"
    base_path = node.get("base_path") or ""
    if cid in seen:
        dupes.append({"content_id": cid, "title": title,
                      "first_path": seen[cid], "also_under": parent[1]})
        return
    seen[cid] = parent[1]
    rows.append({
        "level": level,
        "title": title,
        "base_path": base_path,
        "parent_title": parent[0],
        "parent_base_path": parent[1],
        "description": (node.get("description") or "").strip(),
        "content_id": cid,
        "web_url": WEB_BASE + base_path,
        "api_url": f"{WEB_BASE}/api/content{base_path}",
    })
    children = (node.get("links") or {}).get("child_taxons") or []
    for child in children:
        flatten(child, level + 1, (title, base_path), rows, seen, dupes)


def build(session):
    home = fetch_json(session, "/")
    top = (home.get("links") or {}).get("level_one_taxons") or []
    if not top:
        raise SystemExit("The homepage returned no level_one_taxons. Stopping without changes.")
    log(f"Homepage lists {len(top)} top-level branches.")
    if len(top) != EXPECTED_TOP_LEVEL:
        warn(f"Expected {EXPECTED_TOP_LEVEL} top-level branches but the homepage lists {len(top)}.")

    rows, seen, dupes, failed = [], {}, [], []
    top_summary = []
    for t in sorted(top, key=lambda x: (x.get("title") or "").strip().lower()):
        path = t.get("base_path")
        title = (t.get("title") or "").strip()
        try:
            branch = fetch_json(session, api_path(path))
        except Exception as exc:  # noqa: BLE001
            failed.append(f"{title} ({path}): {exc}")
            continue
        before = len(rows)
        flatten(branch, 1, (HOMEPAGE_TITLE, "/"), rows, seen, dupes)
        top_summary.append((title, len(rows) - before - 1))
        log(f"  {title}: {len(rows) - before} taxons")
        time.sleep(0.2)  # be polite to the API

    if failed:
        raise SystemExit("These branches failed to load, so nothing was written:\n  " + "\n  ".join(failed))

    rows.sort(key=lambda r: (r["level"], r["parent_title"].lower(), r["title"].lower(), r["base_path"]))
    return rows, dupes, top_summary, [t.get("base_path") for t in top]


def row_values(r):
    return [r["level"], r["title"], r["base_path"], r["parent_title"], r["parent_base_path"],
            r["description"] or None, r["content_id"], r["web_url"], r["api_url"]]


def write_xlsx(path, rows, top_summary, built_on):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Taxons"
    ws.append(COLUMNS)
    for r in rows:
        ws.append(row_values(r))
    head_fill = PatternFill("solid", fgColor="2E4C6D")
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = head_fill
        c.alignment = Alignment(vertical="center")
    for i, w in enumerate(WIDTHS):
        ws.column_dimensions[openpyxl.utils.get_column_letter(i + 1)].width = w
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:I{len(rows) + 1}"

    sm = wb.create_sheet("Summary")
    levels = Counter(r["level"] for r in rows)
    sm.append(["GOV.UK taxonomy: full extract"])
    sm.append([f"Built on {built_on} (UTC) from the live GOV.UK Content API"])
    sm.append([f"Total taxons: {len(rows)}"])
    sm.append(["By level:"])
    for lv in sorted(levels):
        sm.append([f"  Level {lv}: {levels[lv]}"])
    sm.append([None])
    sm.append(["By top-level branch (level 1 taxon, with total descendants below it):"])
    for title, n in sorted(top_summary):
        sm.append([f"  {title}: {n} descendants"])
    sm["A1"].font = Font(bold=True, size=14)
    sm.column_dimensions["A"].width = 80
    wb.save(path)


def write_csv(path, rows):
    with open(path, "w", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f)
        w.writerow(COLUMNS)
        for r in rows:
            w.writerow(["" if v is None else v for v in row_values(r)])


def write_json(path, rows):
    # No date in this file: it only changes when the taxonomy changes.
    with open(path, "w", encoding="utf-8") as f:
        json.dump(rows, f, indent=1, ensure_ascii=False, sort_keys=False)
        f.write("\n")


def load_baseline(path):
    if not os.path.exists(path):
        return None
    with open(path, encoding="utf-8") as f:
        return json.load(f)


def compare(old_rows, new_rows):
    old = {r["content_id"]: r for r in old_rows}
    new = {r["content_id"]: r for r in new_rows}
    added = [new[i] for i in new if i not in old]
    removed = [old[i] for i in old if i not in new]
    renamed, moved, repathed, redescribed = [], [], [], []
    for i in new.keys() & old.keys():
        o, n = old[i], new[i]
        if o["title"] != n["title"]:
            renamed.append((o, n))
        if o["parent_base_path"] != n["parent_base_path"]:
            moved.append((o, n))
        if o["base_path"] != n["base_path"]:
            repathed.append((o, n))
        if (o.get("description") or "") != (n.get("description") or ""):
            redescribed.append((o, n))
    key = lambda r: (r["level"], r["title"].lower())  # noqa: E731
    added.sort(key=key)
    removed.sort(key=key)
    return added, removed, renamed, moved, repathed, redescribed


def full_path(r, by_path):
    parts, cur, guard = [r["title"]], r, 0
    while cur["parent_base_path"] in by_path and guard < 10:
        cur = by_path[cur["parent_base_path"]]
        parts.append(cur["title"])
        guard += 1
    return " > ".join(reversed(parts))


def report_markdown(old_rows, new_rows, dupes, built_on):
    by_path = {r["base_path"]: r for r in new_rows}
    old_by_path = {r["base_path"]: r for r in (old_rows or [])}
    lines = [f"# Taxonomy change report", "", f"Built on {built_on} (UTC). Taxons now: {len(new_rows)}.", ""]
    changed = False
    if old_rows is None:
        lines.append("There was no previous taxonomy file to compare against, so this run sets the baseline.")
    else:
        added, removed, renamed, moved, repathed, redescribed = compare(old_rows, new_rows)
        changed = bool(added or removed or renamed or moved or repathed or redescribed)
        lines.append(f"Previous: {len(old_rows)} taxons. Now: {len(new_rows)} "
                     f"({len(new_rows) - len(old_rows):+d}).")
        lines.append("")
        lines.append(f"Added {len(added)}, removed {len(removed)}, renamed {len(renamed)}, "
                     f"moved {len(moved)}, path changed {len(repathed)}, description changed {len(redescribed)}.")
        lines.append("")
        if not changed:
            lines.append("No changes since the last run.")

        def section(name, items, fmt):
            if not items:
                return
            lines.append(f"## {name} ({len(items)})")
            lines.append("")
            for it in items:
                lines.append(fmt(it))
            lines.append("")

        section("Added", added, lambda r: f"- {full_path(r, by_path)} (`{r['content_id']}`)")
        section("Removed", removed, lambda r: f"- {full_path(r, old_by_path)} (`{r['content_id']}`)")
        section("Renamed", renamed, lambda p: f"- \"{p[0]['title']}\" is now \"{p[1]['title']}\" (`{p[1]['content_id']}`). "
                                              "Anything matched on the old title needs updating.")
        section("Moved to a different parent", moved,
                lambda p: f"- {p[1]['title']}: from \"{p[0]['parent_title']}\" to \"{p[1]['parent_title']}\" (`{p[1]['content_id']}`)")
        section("Base path changed", repathed,
                lambda p: f"- {p[1]['title']}: `{p[0]['base_path']}` is now `{p[1]['base_path']}`")
        if redescribed:
            lines.append(f"{len(redescribed)} taxon description(s) changed. They are not listed here; compare the JSON files in git.")
            lines.append("")
    if dupes:
        lines.append(f"## Taxons that appear under more than one parent ({len(dupes)})")
        lines.append("")
        lines.append("Only the first position is kept in the spreadsheet.")
        lines.append("")
        for d in dupes:
            lines.append(f"- {d['title']} (`{d['content_id']}`): kept under `{d['first_path']}`, also under `{d['also_under']}`")
        lines.append("")
    return "\n".join(lines) + "\n", changed or old_rows is None


def set_output(name, value):
    path = os.environ.get("GITHUB_OUTPUT")
    if path:
        with open(path, "a", encoding="utf-8") as f:
            f.write(f"{name}={value}\n")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--out-dir", default="output", help="Always written (uploaded as the run artifact).")
    ap.add_argument("--publish-dir", default="taxonomy", help="Committed copy; only updated when the taxonomy changed.")
    ap.add_argument("--max-drop", type=float, default=0.10,
                    help="Stop if the taxon count falls by more than this share (0.10 = 10 percent).")
    ap.add_argument("--force", action="store_true", help="Publish even if the count drop check fails.")
    args = ap.parse_args()

    built_on = dt.datetime.now(dt.timezone.utc).strftime("%Y-%m-%d %H:%M")
    session = make_session()
    rows, dupes, top_summary, _ = build(session)
    log(f"Built {len(rows)} taxons.")

    baseline_path = os.path.join(args.publish_dir, "govuk_taxonomy.json")
    old_rows = load_baseline(baseline_path)

    if old_rows and not args.force:
        drop = (len(old_rows) - len(rows)) / len(old_rows)
        if drop > args.max_drop:
            raise SystemExit(f"The taxonomy shrank from {len(old_rows)} to {len(rows)} taxons "
                             f"({drop:.0%}). That looks like a failed fetch, so nothing was published. "
                             "Re-run with force enabled if this is real.")

    os.makedirs(args.out_dir, exist_ok=True)
    xlsx = os.path.join(args.out_dir, "govuk_taxonomy.xlsx")
    csvp = os.path.join(args.out_dir, "govuk_taxonomy.csv")
    jsn = os.path.join(args.out_dir, "govuk_taxonomy.json")
    rep = os.path.join(args.out_dir, "CHANGE_REPORT.md")
    write_xlsx(xlsx, rows, top_summary, built_on)
    write_csv(csvp, rows)
    write_json(jsn, rows)
    text, changed = report_markdown(old_rows, rows, dupes, built_on)
    with open(rep, "w", encoding="utf-8") as f:
        f.write(text)

    summary = os.environ.get("GITHUB_STEP_SUMMARY")
    if summary:
        with open(summary, "a", encoding="utf-8") as f:
            f.write(text)
    log(text)

    if changed:
        os.makedirs(args.publish_dir, exist_ok=True)
        for p in (xlsx, csvp, jsn, rep):
            shutil.copy(p, os.path.join(args.publish_dir, os.path.basename(p)))
        log(f"Published to {args.publish_dir}/")
    else:
        log("No change, so the committed files were left as they are.")
    set_output("changed", "true" if changed else "false")
    set_output("taxon_count", str(len(rows)))


if __name__ == "__main__":
    try:
        main()
    except requests.RequestException as exc:
        print(f"::error::Request failed: {exc}", flush=True)
        sys.exit(1)
