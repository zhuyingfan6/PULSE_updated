# Evidence and workbook mapping

Use UTF-8 JSON. `start_date` and `end_date` are ISO dates. `sources` is an array with these fields per distinct item:

| Field | Value |
| --- | --- |
| `published_date` | `YYYY-MM-DD` confirmed at the source |
| `publisher` | Issuer or publication name, normalized across items |
| `title` | Original headline |
| `url` | Direct canonical HTTP(S) item or document URL |
| `geography` | Geographic scope supported by the source |
| `type` | `bidding` or `nonbidding` |
| `categories` | Array of supported labels below |
| `supplier_ids` | Array of matching roster IDs, empty for market-only stories |
| `verification` | Brief evidence locator with the item heading/section and the fact or exact named suppliers found there |

Use the categories that the report supports:

- Transmission and Distribution Transformer
- Transmission and Distribution Switchgear
- Transmission and Distribution Cable
- Transmission and Distribution Overhead Lines
- Electricity Metering
- Electronics for Substation Protection and Control System
- Other Electricity Market, for eligible general news without evidence for an equipment category

`coverage` is an array with one row per roster ID. Fields are `supplier_id`, `bidding_search`, `nonbidding_search` and `status`. The two search fields identify queries or portals actually used, with an access or execution gap noted when applicable. Use `hit` after both channels are covered and an eligible item is retained, `no_hit` after both channels are covered and none qualifies, or `incomplete` when either channel remains uncovered. Retain confirmed hits even for an incomplete entity. A missed search never counts as `no_hit`.

Run `python scripts/build_report.py evidence.json China_Electricity_Market.xlsx` from the skill directory, using a writable output path exposed by the sandbox. Use the original four tables and the renderer’s audit as the companion artifact. Publish both as downloadable files. The script checks internal consistency. The web review provides the external source verification.
