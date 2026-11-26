# GOV.UK taxonomy rebuild

This repository rebuilds the full GOV.UK topic taxonomy on request. You start it from the Actions tab, it reads the live GOV.UK Content API, and it gives you a fresh Excel file, a CSV, a JSON file and a report of what has changed since the last run. There is no website and nothing runs on a schedule.

## Running it

Open the repository on GitHub, choose the Actions tab, pick "Rebuild GOV.UK taxonomy" in the left-hand list, and press "Run workflow". It takes a minute or two. When it finishes, the run page shows the change report at the top of the summary, and the files are attached at the bottom under Artifacts (named `govuk-taxonomy-` and the run number, kept for 90 days). If the taxonomy has changed and "Save the result" was ticked, the new files are also committed to the `taxonomy/` folder, so the repository always holds the latest version and git keeps the earlier ones.

There are two options on the run form. "Save the result" controls whether anything is committed; untick it for a trial run that only produces the artifact. "Publish even if the taxon count drops" overrides the safety check described below.

## One-off setup

Create a new repository on GitHub, upload the contents of this folder (including the hidden `.github` folder), and then go to Settings, Actions, General, and under Workflow permissions choose "Read and write permissions". The workflow also asks for write access itself, but some accounts and organisations default to read-only, and the commit step fails without it. If you only ever want the artifact, you can skip that setting and untick "Save the result".

## What it does

The script starts at the GOV.UK homepage and reads the list of top-level branches from `links.level_one_taxons`, so nothing is hard-coded. A new or removed branch is picked up automatically, and a warning appears on the run page if the count is not 20. It then fetches each branch from the Content API, where one call returns the whole subtree under `links.child_taxons`, and flattens the tree into one row per taxon. Rows are keyed on `content_id`, which stays the same when a taxon is renamed, so renames are detected properly.

The Excel file has the same nine columns as your existing taxonomy spreadsheet (Level, Taxon title, Base path, Parent taxon title, Parent base path, Description, Content ID, Web URL, API URL), with the same header style, a frozen header row and a filter. A second sheet gives the totals by level and by branch. I tested the script against a local copy of the Content API built from your 26 November spreadsheet, and it reproduced all 1,369 rows exactly, apart from the row order and one trailing space in a title (see below). I could not test it against the live API from my workspace, so the first real run is the real test; check the total is close to 1,369.

## The change report

Each run compares the new taxonomy with the version in `taxonomy/govuk_taxonomy.json` and lists what was added, removed, renamed, moved to a different parent, or given a new base path. Renames and path changes are the ones that break things, because anything matched on a title (such as a watch list) stops working. Use the content ID to match instead. The report is also saved as `CHANGE_REPORT.md`. If nothing has changed, the report says so and nothing is committed.

## Safety checks

If any branch fails to load, the run stops and nothing is written, so a bad run cannot replace a good file. If the taxon count falls by more than 10 percent against the last saved version, the run also stops, because that usually means a partial fetch; tick "Publish even if the taxon count drops" if the fall is real. A taxon that appears under two parents is kept once (under the first parent found) and listed in the report.

## Differences from your current spreadsheet

The first run compares against a baseline made from your 26 November 2026 spreadsheet, so its change report shows what has changed since then. Three small differences are deliberate. Titles are trimmed, so "Parenting, childcare and children's services" no longer carries a trailing space. Rows are sorted by level, then parent title, then title, which moves that one branch within each level. The Summary sheet counts descendants by walking the tree. Your current Summary sheet shows Government as 0 descendants and Work as 5, which comes from counting by path prefix; the tree count gives Government 83 and Work 33, and the branch figures add up to the 1,349 non-top-level taxons.

## Files

`.github/workflows/rebuild-taxonomy.yml` is the workflow. `scripts/rebuild_taxonomy.py` is the script, and `requirements.txt` lists its two dependencies (openpyxl and requests). `taxonomy/` holds the latest saved files: the Excel file, CSV, JSON and change report. The `output/` folder is created during a run and is not committed.

To run the script on your own machine instead, install the requirements and run `python scripts/rebuild_taxonomy.py`. The `GOVUK_BASE` environment variable points it at a different host, which is how I tested it locally.
