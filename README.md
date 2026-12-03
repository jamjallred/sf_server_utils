# sf_server_utils

Shared spreadsheet utilities (package `excelutils`) used by `sf_car_database`.

## What's in here

| Function | Input | Output |
| --- | --- | --- |
| `GenerateGrounded(ctx, csvRecords, auctions)` | Grounded inventory CSV | Grounded sheet built from `grounded_template.xlsx`, sorted, with auction names added to cities |
| `GenerateInService(src)` | In-service inventory `.xlsx` export | Nationwide sheet built from `nationwide_template.xlsx`; unknown airport codes are appended to `airport_codes_to_update.csv` |
| `BuildNationwide(rows)` | Finished nationwide rows | The same nationwide sheet, without reading an export or touching the airport code files |
| `GenerateFinalReport(csvRecords, dibs, repNames)` | Auction results CSV + dibs `.xlsx` | Dibs workbook (old dibs sheet or the All Dibs export) with a `FINAL` column: the rep's full name, or `MISSED` when the rep isn't on the team. Unclaimed rows are removed from old dibs sheets. Names match regardless of case, spacing and nicknames (Michael = Mike, see `nicknames`) |
| `RebuildAirportMap()` / `LoadAirportMap()` | `Airport_Codes.xlsx` | Cached `airport_code_map.gob` |
| `SaveAirportCodes(codes)` | Codes with a city and state | Written into `Airport_Codes.xlsx` (column B code, C city, D state; an existing code is updated, a new one added below the last), after a copy to `backups/`, then the cache is rebuilt |

The generators return an `*excelize.File` and never write to disk on their own. The caller decides whether to stream the file, save it, or both, and must `Close()` it.

## Assets

Templates and the airport code list are read from `SF_ASSETS_DIR`. If that isn't set, they come from `~/workspace/github.com/jamjallred/sf_server_utils/assets`. The folder needs:

- `grounded_template.xlsx`
- `nationwide_template.xlsx`
- `Airport_Codes.xlsx`

`airport_code_map.gob` is rebuilt automatically when it's missing or older than `Airport_Codes.xlsx`.

## Tests

```sh
go test ./...
```
