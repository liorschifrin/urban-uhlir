# Démos24Plus CSV export context for coding agents

Last consolidated: 2026-10-24. Evidence comes from user-run browser requests, supplied HTML, and CSV comparisons, mainly on 2026-10-07 and 2026-10-21. This is historical observed behaviour, not a claim that the service remains unchanged.

## Objective and current state

Build a reliable exporter of Démos catalogue data and account-specific customer prices for an internal catalogue/quotation system (Urban Uhlíř). Completeness matters more than speed.

Authenticated browser-based generation and CSV downloads are verified. Three broad category IDs, `2`, `3`, and `4`, previously exported successfully. Broad parent exports can include articles that cannot be recovered by exporting visible children or leaves alone. Main heading `3` is verified to contain the union of all its immediate children plus additional articles. Equivalent completeness verification for `2` and `4` is outstanding.

As of the latest tests (October 21), larger exports fail with HTTP 504 at almost exactly 30 seconds, including normal website exports. Increasing the client timeout cannot extend this gateway deadline. Smaller category exports still work. The cause of the apparent change from earlier successful 90-second exports is unknown.

Do not claim the current exporter can reliably recover the entire catalogue through small child exports: this can omit articles attached directly to intermediate/root categories or hidden service categories.

## Sites and authentication

- Authenticated portal: `https://www.demos24plus.com`.
- Configurator: `/price-list-configuration/`.
- Public catalogue: `https://www.demos-trade.eu` (and regional Démos sites). Public base prices, currency, assortment and availability must not be assumed equivalent to a customer's portal data.
- All verified browser export requests ran on the logged-in configurator page with `credentials: "include"`.
- Cookies/session credentials should stay local; do not put credentials, cookie values, file keys or full account HTML in logs or repository files.
- Session expiry duration, token rotation and unattended login behaviour have not been established.

### Observed login HTML

```text
GET /login/
form name: front_login_form
method: POST
action: /login/check/

front_login_form[login]       # username; autocomplete=username
front_login_form[password]    # type=password
front_login_form[_token]      # hidden; data-controller=csrf-protection
front_login_form[submit]      # named submit button
front_login_form[rememberMe]  # optional checkbox
```

The supplied HTML shows a normal password form. Earlier Python form discovery failed for the user; code was revised to fetch `/login/` explicitly and use the named form. No subsequent user confirmation established successful automatic login. Do not infer login success merely from a local output file's existence. Direct HTTP login may require additional token/cookie behaviour; a browser-based fallback remains possible. Verify access to configurator controls after login, not just HTTP 200.

## Verified two-step export protocol

### 1. Generate a CSV

```http
POST https://www.demos24plus.com/price-list-configuration/
Content-Type: application/x-www-form-urlencoded; charset=UTF-8
X-Requested-With: XMLHttpRequest
```

Browser requests use the existing session. Observed form fields (shown decoded):

```text
price_list_config_form[categoriesIndexedById][26]=1
price_list_config_form[exportAllAvailabilities]=1
price_list_config_form[exportWithoutDiscounts]=0
price_list_config_form[orderMode]=0
price_list_config_form[unitMode]=10
price_list_config_form[format]=csv
price_list_config_form[brandNamesSeparatedByComma]=
price_list_config_form[_token]=<current form value>
```

Add one `categoriesIndexedById[ID]=1` per selected category. Use URL encoding/URLSearchParams rather than manually assembling encoded strings.

`_token` appeared literally as `csrf-token` in supplied pages/requests. Prefer reading the current input value. This observation does not prove CSRF protection is absent or that an arbitrary token always works.

Success response:

```json
{"keyOfFile":"<opaque file key>","format":"csv","contentType":"text/csv"}
```

### 2. Download the generated CSV

```http
GET https://www.demos24plus.com/price-list-configuration-filter/download-file?keyOfFile=<returned-key>&format=csv&contentType=text%2Fcsv
```

Use the same authenticated session. Responses observed: `Content-Type: text/csv; charset=UTF-8`, attachment filename normally “Export ceníku.csv”. Key expiry, cross-session validity and whether downloads are single-use are unknown.

Validate HTTP status, response content type and nonempty content before saving. A 200 response can be a login/error HTML page. For named browser downloads, fetch the CSV as a Blob, create an object URL, and click an anchor with `download`. Revoke the object URL later. Clicking an anchor only confirms a save was requested; Chrome can block multiple downloads or prompt for a location.

## Export options established from HTML and CSV comparisons

| Field | Values / meaning |
|---|---|
| `exportAllAvailabilities` | `1`: request all availability statuses |
| `exportWithoutDiscounts` | `0`: include customer discounts; account-specific prices confirmed by user |
| `orderMode` | `0`: group code + order within group; `10`: article code; `20`: product name |
| `unitMode` | `10`: basic units; `20`: alternative units |
| `format` | `csv`, `xlsx`, `pdf` present in HTML; CSV extensively tested |
| `brandNamesSeparatedByComma` | Empty in our requests; no explicit brand filter |
| `groupByCategory` | Exists in form; grouping true/false produced identical tested CSVs |
| `deliveryTypes` | Exists in form for selected availability modes; not needed in tested all-availabilities requests |

Changing sort mode only reordered records in tested CSVs. Grouping true/false gave identical parsed values and row order for the laminated + veneered export. Do not extrapolate this to PDF/XLSX presentation.

Alternative units changed 3,650 rows in a laminated-board sample from `ks` (pieces/boards) to `m2` with price conversion; other rows retained `ks` or `sada` (set). Example article `00680`, board 2800×2070 mm, area 5.796 m²: discounted price 2,262.72 per board versus 390.40 per m². Discount percentages, packaging and divisibility fields remained unchanged. `Cena_bal` also converted; do not assume it is a total package price without verifying its semantics.

## Category hierarchy: three identifier systems

Do not conflate:

1. **Configurator category IDs**: numeric IDs used in request payloads, e.g. `108`.
2. **Export classification codes**: CSV `Kod_skupiny_stromu_sortimentu`, e.g. `201001`.
3. **Article codes**: CSV `Cislo_zbozi2`, e.g. `00680`; preserve as strings, including leading zeros.

The provided configurator HTML contains nested category lists and explicit `data-level` and `data-category-id` attributes. A complete extracted map contains:

- 3 main headings, IDs `2`, `3`, `4`, without checkboxes (but accepted by export requests).
- 33 immediate selectable groups below those headings.
- 580 selectable category controls in total, including parents/intermediates.
- 421 leaf categories.

Names repeat across branches, so map by ID plus full path, not name alone. Example: SOLE `832` under laminated chipboard versus SOLE `848` under worktops. The selectable hierarchy and CSV classifications are not identical; some export classifications have no matching selectable node.

### Main headings and direct children

```javascript
const children = {
  2: [11,15,12,13,14,16,17,18,19,20,8,7,5,6,9,10],
  3: [26,27,31,29,28,23,22,21,24,25,30],
  4: [34,36,32,33,37,35]
};
```

Main headings:

- `2`: Kování a doplňkový materiál — fittings and accessories.
- `3`: Plošné materiály — board materials.
- `4`: Hrany, lišty a lepidla — edges, profiles and adhesives.

ID 2 children, in the order above: hinges/lift fittings; furniture slides (`15`); furniture locks; handles/profiles/hooks; interior-door fittings; door fittings; wire programme; connecting fittings; legs/glides/castors; sinks/taps/bins/cutlery trays; lighting; office/student-room fittings; furniture blinds; table/bed/compact-board fittings; machines/tools; aluminium programme/screens.

ID 3 children: laminated boards (`26`), veneered materials (`27`), construction/core materials (`31`), worktops/splashbacks (`29`), decorative materials (`28`), gloss/matt materials (`23`), laminates/compact boards (`22`), furniture doors (`21`), building materials (`24`), solid materials (`25`), plywood/blockboards (`30`).

ID 4 children: edges (`34`), sealing profiles (`36`), adhesives/sealants/foams/silicones (`32`), abrasives (`33`), packaging (`37`), wooden mouldings/handles/grilles (`35`).

## Completeness experiments: verified findings

### Parent 26 versus descendants

```text
26 Laminované desky
├─108 DTD laminované
│ └─832 SOLE
├─109 MDF laminované
├─110 Eurolight laminované
├─111 HDF lakované
├─112 Dveřní pláště
└─113 Vzorníky - Laminované desky
```

- Export `[26]` was byte-for-byte identical to `[26,108,832,109,110,111,112,113]` in the paired test.
- True leaves are `[832,109,110,111,112,113]`; `108` is not a leaf.
- Fresh parent `26`: 4,322 rows / 4,287 unique articles.
- Intermediate `108`: 3,399 rows / 3,364 unique articles.
- Combined leaves: 958 rows / 958 unique articles.
- Every leaf article and article/category membership appeared in parent `26`, with all shared fields identical.
- Parent `26` added 3,329 unique articles absent from leaves, all classified as DTD laminované.
- Union of intermediate `108` plus all leaves exactly reproduced parent article/category coverage.
- All 35 SOLE articles also appeared under DTD laminované. Thus `108` includes all of its child's products but its child covers only about 1% of its unique products.

**Conclusion: leaf-only export loses directly assigned intermediate-node products.**

### Main heading 3 versus all 11 direct children

- ID `3`: 10,092 rows / 9,849 unique articles / 111 classification codes.
- Union of 11 direct children: 9,673 rows / 9,430 unique articles.
- No child article or membership was missing from `3`.
- Every shared membership matched across all 45 fields.
- `3` added 419 distinct article codes, not just extra memberships:
  - 7 directly classified as Plošné materiály (CSV classification code `2`, which is NOT configurator ID `2`).
  - 33 cabinet/carcass fee articles (`299199`).
  - 379 cutting-fee/service articles across branch classifications (`2999`, `299901`, etc.).

**Conclusion: even immediate-child exports can miss root/hidden service articles. Prefer the broadest verified parent where generation succeeds.**

An earlier laminated export contained sample article `516276` that later disappeared. A fresh `26` export also lacked it, so it was not evidence of a broad-parent omission. Exports taken at different times can differ because of catalogue changes.

### Outstanding: main headings 2 and 4

No complete parent-versus-children comparison has been performed for either. Do not transfer the coverage conclusion from `3` without verification.

ID `2` child collection on October 21: `11` succeeded in 8.29 s generation (~8.73 s including file fetch); `15` failed at 30.02 s with 504. Collection stopped. A helper was updated to allow explicitly skipping IDs; skipping `15` leaves the comparison incomplete. The comparator deliberately requires all 16 child files.

## CSV structure, duplicates and parsing

Observed files use UTF-8 (handle an optional BOM), **comma delimiters**, standard CSV quoting, and decimal commas inside quoted numeric strings. Numbers may contain leading spaces and thousands-separating spaces. Avoid splitting lines/fields manually. Preserve codes as text.

45 columns were consistent across compared exports. Key columns:

```text
Kod_skupiny_stromu_sortimentu   # export category/classification code
Nazev_skupiny_stromu_sortimentu # classification name
Cislo_zbozi2                    # article code
Nazev_sortimentu                # article name
Rozbalitelnost                 # divisibility/order increment; exact business semantics need validation
Baleni                         # packaging quantity
Cena_mj                        # price per unit before discount
Mj                             # unit
Sleva, Sleva_proc               # discount value and indicator (observed %)
Cena_mj_po_sleve               # price per unit after discount
Cena_bal                       # do not assume package total semantics
Dodani                         # delivery/availability code; code meanings not established
```

Additional columns describe logistics/marketing sets and their components. Identifier fields:

```text
Cislo_zbozi_logisticky_komplet
Cislo_zbozi_martketing_komplet
Cislo_zbozi_logisticky_komplet_polozka
Cislo_zbozi_martketing_komplet_polozka
```

`martketing` is a real header misspelling. Names imply bundle/set and component references, but no distinct bundle/component example was verified. In the 5,050-row laminated + veneered sample, both set IDs always equalled the base article; component IDs were empty.

Do not assume currency or VAT treatment from bare numeric CSV fields; verify account/export semantics. Public international EUR prices are not a substitute for Czech account prices.

### Duplicate analysis

Laminated + veneered sample: 5,050 rows / 5,006 unique articles. Exactly 44 article codes appeared twice; no exact duplicate rows. Each pair differed ONLY in classification code/name:

- 35 articles in DTD laminované (`201001`) and SOLE (`20100102`). Configurator IDs `108` and `832`.
- 8 in Querkus (`202005`, ID `118`) and Lamely ASTRATA (`202012`, ID `721`).
- 1 in Querkus and Dýhové sesazenky, Decoflex (`202007`, ID `120`).

Recommended model: one product entity per article code, a separate many-to-many classification membership table, and explicit price/unit/account/export-date provenance. Validate conflicts before collapsing repeated codes. Keep raw source files intact.

## Failure modes, timing and concurrency

### Selection validation

Some multi-category requests return the configurator HTML containing:

```text
Překročili jste limit pro export.
... překročili jste povolenou mez současně označených skupin sortimentu ...
```

This is server-enforced export-selection validation, not a timeout. Waiting longer does not help. `[26,27,31]` succeeded; adding `29` failed. Another four-parent selection `[24,25,30,36]` was rejected. Three-parent cap is a working hypothesis, not a universal established rule; internal calculation is unknown. Single broad heading `3` succeeded despite having many descendants.

### Gateway timeout (latest blocker)

October 21: repeated POST responses with HTTP `504 Gateway Timeout` at ~30.02–30.03 s, `Content-Type: text/plain`, no redirect. Happened for combined `[2,3,4]`, ID `2` alone and child `15`. The normal interface also failed for the problematic category, displaying:

```text
Nepodařilo se stáhnout soubor, akci prosím opakujte
# The file could not be downloaded; please try again.
```

The generic UI message alone does not distinguish generation failure from download failure; inspect Network. A “Non-JSON” parse error is secondary to the 504.

A client timeout of 600 or 1800 seconds cannot extend a gateway's ~30-second deadline. A timeout/504 does not establish that upstream generation stopped. Avoid immediate automatic retries. No polling/background-job recovery endpoint has been established.

There is no evidence that the user's tests caused a site-wide configuration change, that other accounts are affected, or that this is a targeted block.

### Earlier concurrency tests (October 7)

- Two independent exports `[26]` and `[27]`: 9.52 s and 7.59 s, both HTTP 200. Files exactly reproduced earlier combined coverage. Total concurrent elapsed time was not provided, so speedup was not measured against a controlled baseline.
- Three independent broad headings: `3` ready in 34.73 s; `4` ready in 77.30 s; `2` hit client abort at 180 s.
- ID `2` rerun alone succeeded in ~90 s.
- This suggests contention/queuing as a possibility, not a proven concurrency limit.
- No explicit HTTP 429 has been observed. Actual Démos rate/concurrency quotas are unknown. Honour Retry-After if supplied; stop/back off on errors.
- The user requested a 421-leaf simultaneous stress test and received code, but no results were supplied. Do not claim that test ran or succeeded.

One combined request `testDemosExport([2,3,4])` is different from three concurrent requests `testDemosConcurrency([[2],[3],[4]])`.

## Implementation guidance

1. Use logged-in session and fresh form data; check the actual response type/status.
2. Keep independent result records per request (IDs, file key in memory, filename, timestamps, generation/download duration, HTTP status, outcome).
3. Never overwrite an older file key and then download it under new category IDs.
4. Start conservatively and checkpoint each completed file; no automatic retry loops for expensive failed exports.
5. Confirm actual saved files, not merely anchor clicks or file-key responses.
6. Compare unique article sets AND article/classification membership sets. Compare remaining fields and row multiplicities for shared memberships.
7. Match account, units, discounts, availability filters and timestamps when testing completeness. Refresh discrepant branches before interpreting catalogue drift as omissions.
8. If broad roots fail but children succeed, describe the recovered catalogue as partial until directly assigned/root-only records are accounted for. Do not silently replace missing parents with leaf unions.
9. No API for exclusively directly assigned articles, gateway-timeout override, async polling, or complete recoverable job listing is known.

## Existing local artifacts

Paths below are relative to this context file's directory (`outputs/`). No live login is implied by their existence.

- `demos-category-map.json`: full 583-node hierarchy including 3 headings; parentId, level, path, childIds, leaf flag.
- `demos-category-tree.md`: readable tree.
- `demos-duplicate-article-rows.csv`: 88 rows for the 44 repeated articles.
- `demos-26-parent_only.csv`: 3,329 unique articles missing from the leaf-only test.
- `demos-3-parent_only.csv`: 419 articles missing from ID 3's immediate-child union.
- `demos-export-extension/` and ZIP: MV3 Chrome extension, one button exports `[2]`, `[3]`, `[4]` concurrently, 10-minute client timeout. Syntax checked, live extension operation not confirmed. Uses active tab and downloads permissions; no stored passwords. It predates the 30-second gateway findings; longer client timeout is not a workaround.
- `demos-python-export/` and ZIP: requests + BeautifulSoup script attempts login and one-ID CSV export. Syntax/HTML fields checked; authentication not confirmed by user. Password prompted with getpass, cookies in memory, no automatic retries. The bundled environment lacked requests during a test, so no actual login test was performed there.
- `demos-id2-test/export-children.js`: sequential direct-child browser test, optional skip IDs, stops on first error, tracks generation/download timings. Run `await exportDemos2Children();` or `await exportDemos2Children(180, [15]);`. Same-tab rerun skips prior “Save requested” entries; this is not disk-save verification. Reset only deliberately.
- `demos-id2-test/compare_id2.py`: standard-library comparator requiring all 16 children from a single run. Compares article/membership sets and full shared records; writes summary, exclusive-row CSVs and differing-row JSON. Synthetic tests covered parent-only, child-only, field conflicts and missing-file rejection.

```bash
python3 compare_id2.py \
  --parent "/path/to/saved-parent-2.csv" \
  --children "/path/to/single-child-export-run" \
  --output "id2-comparison"
```

## Alternative sources investigated

- Démos officially advertises the price-list configurator and account stock/discount visibility: https://www.demos-trade.eu/online-sale-4/
- Public demos-trade.eu listing pages expose article codes, product names, packaging, public/base prices and broad availability. Could supplement metadata but not replace customer-price exports.
- Prior conversation identified Luigi's Box tracker `39755-296003` on demos-trade.eu. A portal HTML script referenced `LBX-418216.js`; this is not proof of the same tracker/index. No successful relevant search response was retrieved during our investigation.
- Luigi's Box public Search API and authenticated Content Export exist, but these are distinct from the Démos price-list protocol. Tracker ID alone does not authorize private content export. Démos-specific fields/completeness were not verified.
- Supplier-provided CSV/XML feed or supported integration remains a sensible option to request, especially if normal exports keep timing out. No supplier feed credentials or public Démos API documentation were established.

## Open questions / next steps

- Diagnose whether the 30-second gateway behaviour persists and ask supplier support about large exports; do not assume a client-side fix.
- Find the historical successful ID 2 CSV; obtain all 16 child exports for comparison, with age/account/settings caveats.
- Recover ID 15 without losing intermediate-only articles; splitting descendants alone cannot prove completeness.
- Verify ID 4 parent-versus-children coverage.
- Verify automatic login/session/CSRF behaviour against actual HTTP responses.
- Resolve meanings of availability codes, package/divisibility fields, bundle/component references, currency and VAT basis.
- Establish sustainable low-concurrency scheduling and explicit completeness reporting.
