# Air shipments board

Public read-only board for FEI air shipments, served by GitHub Pages at [https://air.feilogistics.app](https://air.feilogistics.app). The `CNAME` file in the repo root must stay `air.feilogistics.app`.

The daily job rebuilds `index.html` from the private Excel ledger. Customer names, person names, emails, selling rates, PO numbers, HAWB, shipper agent, and any terminal IP address stay off this public site.

## Daily build

From this repo, after `git pull`:

```bash
python3 -m pip install -r tools/requirements.txt
python3 tools/build_board.py /path/to/LEDGER.xlsx --private-config /path/outside/repo/private_config.json
git add index.html
git commit -m "Air shipments board $(TZ=Asia/Bangkok date '+%Y-%m-%d %H:%M') BKK"
git push
```

`--out` defaults to the repo root, which GitHub Pages already serves. Pass `--out DIR` only when writing a preview copy.

Python 3.11+ and `openpyxl` are required. The private config must live **outside** this repository.

## Private config schema

See `tools/private_config.example.json` (fake names only):

```json
{
  "names": ["example customer", "example person"],
  "name_rewrite": [
    {
      "pattern": "\\bExamplePerson\\b",
      "replacement": "CoLoaderX",
      "ignore_case": true
    }
  ]
}
```

- `names`: lowercase match list. Any public clause containing one of these names is dropped. The build also refuses to write if a denylisted name is still present.
- `name_rewrite`: applied first, so a person can be shown as a co-loader/role label. Each entry is `{pattern, replacement, ignore_case}` or `[pattern, replacement]`.

Do not commit the real config.

## Ledger sheets

| Sheet | Published? | Role |
| --- | --- | --- |
| `Air shipments` | Yes | Export (`EX`) and Bangkok transit (`TS`) jobs, grouped by week header rows |
| `Departed (last 7 days)` | Yes | Recently departed export/transit jobs |
| `Removed per K` | Never | Internal removals |
| `Inbound` | Yes | Import air jobs arriving into Bangkok |

### Existing export / transit columns (unchanged)

`Type`, `ETA BKK`, `Load date`, `ETD BKK`, `Destination`, `Commodity`, `Pkgs`, `GW (kg)`, `Flight`, `MAWB`, `Origin MAWB`, `Co-loader`, `Selling rate` (never shown), `Terminal / cut-off`, `TS inbound / nights / storage`, `Special cargo`, `Last updated (BKK)`.

The board still shows both load date and flight date. Yellow means unknown / PENDING, including `ETA BKK` = `PENDING` on a TS job with no pre-alert.

### Inbound columns

`Type`, `Origin`, `ETD origin`, `Flight (inbound)`, `ETA BKK`, `ATA BKK (actual)`, `Commodity`, `Pkgs`, `GW (kg)`, `MAWB`, `HAWB` (hidden), `Shipper agent` (hidden), `Terminal`, `Customs / D/O status`, `Missing documents`, `Free storage until`, `Onward / delivery`, `Special cargo`, `Status`, `Last updated (BKK)`.

No ledger column changes were required beyond the new `Inbound` sheet already on the template.

Jobs with `ATA BKK (actual)` in the last 7 days move to **Arrived (last 7 days)**. If the `Inbound` sheet is missing or empty, the board shows **No inbound air jobs**.

Tracking links follow the same MAWB prefix rules as export: Thai Cargo for TG / VZ / SQ / VV / W5 / CA, BFS for other BKK airlines. AGS / DMK inbound jobs get no public tracking link.

## Tests

```bash
python3 -m pip install -r tools/requirements.txt
python3 tools/test_build_board.py
```

The test builds a fake ledger and checks that the inbound section renders, denylisted names never appear, and `@` / price patterns are absent.
