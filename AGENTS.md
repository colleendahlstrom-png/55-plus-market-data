# Approved market reporting methodology

The user has permanently approved Sale-to-List % as total Sold Pr divided by
total Orig List Pr for all qualifying closed sales. Use the exact MRED field
`Orig List Pr`. Never substitute regular `List Price`, drop an affected sale,
or average individual percentages. Change this methodology only when the user
explicitly instructs you to do so.

Validate original prices automatically before every report. Flag unusable
values with warnings identifying MLS numbers and property addresses. Withhold
market reports until the values are corrected, and preserve earlier reports.
Display the percentage to two decimal places. Keep README.md and the Excel
Definitions worksheet consistent with this rule. Preserve all other approved
market calculations and community matching rules. Never modify Input exports.

Monthly workflow: Output contains only current reports. Each successful run
creates Archive/YYYY-MM-DD with report files and verified copies of both source
exports. Never overwrite an existing dated archive. Preserve only monthly-managed Output files under Archive/_previous_output
using verified copy snapshots; never rename/move/delete live Output. Keep failed validation warnings under
Archive/_validation_warnings, outside current Output. Every JSON includes the
report date. Preserve the double-click Run Reports.cmd workflow.

Archive/market_history.xlsx is append-only by report date. Preserve prior rows,
reject any existing report date and duplicate Report Date + Community keys,
and append only after validation and successful report publication. Keep its
Definitions sheet consistent with approved methodology. Import historical rows
from approved archives without regenerating or altering those monthly reports.

Public community JSON uses only PUBLIC_COMMUNITY_FIELDS in market_report.py.
Never publish MLS identifiers, listing addresses, totals, validation details or
other internal fields. Full records stay in Output/audit/communities and future
private dated archives. Existing historical archives remain unchanged. Only
Output/communities/*.json is intended for public website publication.

Public JSON includes the approved latest-month fields: latest_complete_month (YYYY-MM),
latest_month_closed_sales, latest_month_median_sold_price,
latest_month_sale_to_list_percentage and latest_month_median_closed_dom. Use
the complete calendar month preceding the report date, with the same aggregate
Sold Pr / Orig List Pr methodology. Zero monthly sales require three null
monthly statistics. Preserve all existing fields and history columns.

GitHub publishing remains disabled in publishing.json until the user explicitly
authorizes activation. Never enable it merely to test. Destination is fixed to
colleendahlstrom-png/55-plus-market-data, main, data/, with only the ten named
public JSON files as payloads. Run only after successful monthly/archive/history
completion and public JSON validation. All publishing tests must mock GitHub.
Publication failure must never undo successful local outputs. Use GitHub CLI
browser login and verified secure credential storage; never store credentials
in this project. Setup GitHub.cmd authenticates only and does not activate.

Public JSON now has exactly 23 fields. monthly_history contains exactly 12 chronological, consecutive complete calendar months with only month, closed_sales, median_sold_price, sale_to_original_list_percentage, median_closed_dom. Use aggregate Sold Pr / Orig List Pr * 100, zero/null rules, and reconcile monthly counts and the final month with the existing public metrics. Monthly report dates must be first-of-month. Preserve historical/audit files and all existing public values during the approved October enhancement; use archived October source copies read-only for that enhancement.

The two approved source dates are inventory_updated and closed_sales_through, strict YYYY-MM-DD. closed_sales_through equals closed_period_end (coverage cutoff, not maximum observed sale date). Daily inventory updates use inventory_update.py and change only four inventory metrics plus inventory_updated; preserve all sold fields and closed_sales_through. Monthly runs use the inventory refresh date independently, preserving a known date for an unchanged monthly source or accepting --inventory-date; newly processed sources default to the processing date. Never publish during daily refresh; separate explicit publication is required. Existing archives, source exports, history, and audit records are protected.

## Narrowly authorized guarded daily publication exception

The user separately approved `daily_inventory.py`, launched by `Run Daily Inventory.cmd`, to publish after all daily gates pass. This exception applies only to that guarded path. The existing `Run Inventory.cmd` remains local-only and the monthly archive/history publication gate remains unchanged. `publishing.json` must remain disabled.

Require explicit YYYY-MM-DD inventory-date entry, all ten existing community/status mappings, the five-field write boundary, the exact 23-field public schema, unchanged protected values, a complete passing test suite with the approved test inventory, unchanged source/implementation fingerprints, and the verified expected remote head. Never derive the date from workbook or filesystem timestamps. Unknown statuses and all other unexpected conditions stop publication; never repair or broaden rules automatically.

The daily publisher uses only the ten approved `data/*.json` paths and an atomic GitHub expected-head commit operation. Verify the exact commit diff and all live raw bytes before marking success. Production Archive, recovery files, closed exports and audits must not be accessed. All publication tests use mocks and temporary fixtures; never test by making a live commit.

Keep single-run locking, baseline state, pending-publication markers and per-run receipts outside the project in `%LOCALAPPDATA%\55-Plus-Market-Data\daily-inventory`. Never store credentials or MLS source records there. Initialization is read-only against GitHub and must verify the approved October 30 commit `3243333b9cd812017d4f686a825cf215d81ed598`; never overwrite existing state or silently accept a changed baseline. Post-publication verification failure or an unknown publication outcome requires review and blocks subsequent runs. Do not automatically retry publication or roll back a live commit. Plain-English results must distinguish nothing published, publication accepted but verification failed, and an unknown publication outcome.

## Monthly preservation transaction

The exact monthly Output allowlist is ten approved JSON filenames in each of
communities/ and audit/communities/, plus market_summary.xlsx, listing_review.csv
and run_info.json (23 paths). Preserve existing managed files only and record
absent paths. Never open/copy recovery *-old.json or unrelated Output files.
Keep prior archives and append-only history outside the Output snapshot.

Before production writes, create an exclusive timestamped snapshot, hash sources,
copy bytes using normal inherited Windows security, independently verify copies,
and rehash originals. Record path/size/SHA-256 and absence in the manifest.
Verify inheritance read-only; never repair ACLs or ownership. Install/verify
individual files, finalize the new dated archive, commit staged history last.
Rollback restores changed files and removes only transaction-created managed
files recorded absent. Verify restoration and retain snapshots/journals.
Unresolved transactions block later runs. After history commits, receipt failure
requires review rather than rollback. Do not promise whole-report atomicity.
Publisher name validation ignores only the seven known original-community
recovery filenames, without reading their contents or publishing them. The exact
ten-file payload allowlist and disabled publishing.json remain unchanged.

## Direct dated-archive finalization

Never rename/move a directory for Output preservation, dated archive finalization,
or rollback. Keep file-level atomic replacements. Validate staging first; directly
and exclusively create the dated archive using normal inherited Windows security.
Require exactly MONTHLY_OUTPUT_PATHS plus the two approved source_exports Excel
paths (25 payloads), and a private archive_manifest.json control file. Record
transaction ID, report date, path/size/SHA-256; begin incomplete and mark complete
only after exact inventory, hashes and semantic inherited/effective access pass.
Revalidate the completed archive before committing staged history.

On failure restore Output and do not append history. Remove an incomplete archive
only if this run exclusively created it and every object still matches recorded
identity/bytes. Reject redirects, unknown objects and changed objects; retain and
block on ambiguity. Delete proven files and empty directories individually, never
an unrestricted recursive tree. Retain completed archives if history later fails.
Keep the preservation snapshot and journal evidence. Interrupted/retained states
block subsequent runs. A complete archive alone is not monthly success.

Import/publication must validate the archive completion manifest. Only BASE /
Archive/2026-10-01 may use its previously approved legacy structure without a
manifest; missing markers on other archives are never accepted. An existing
invalid/incomplete marker always fails, even at that legacy path. Never modify the
legacy archive or historical rows to migrate formats. Publishing remains disabled.
