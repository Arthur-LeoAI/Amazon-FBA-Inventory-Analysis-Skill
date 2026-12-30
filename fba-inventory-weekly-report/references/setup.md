# First-time setup

Goal: one `fba-weekly-config.json` per user or team. Takes one short conversation; afterwards the report runs without questions.

## Ask only what you cannot find out
1. Which marketplaces, and which SKUs? If the user has no list, extract the script (see SKILL.md, step 3) and show the best sellers of a report they provide, then let them choose:
   `python3 /tmp/fba_weekly.py top "<FBA Inventory report.csv>" -n 25`
2. Where are the weekly reports, and where should the finished file go? "I attach them each time" is a valid answer.
3. Should an email be drafted? If yes: subject of the existing thread, or recipients for a new one.
4. Is the Amazon Selling Partner connector available? If yes, look up the account with its merchant tool and let the user confirm. If not, the report still works; shipment remarks then use only the report's inbound columns.

Suggest the default thresholds (60 / 14 / 30 days) instead of asking.

## Config format
```json
{
  "report_name": "Core SKUs",
  "language": "en",
  "low_cover_days": 60,
  "red_days": 14,
  "amber_days": 30,
  "reports_folder": "C:\\Reports\\Input",
  "output_folder": "C:\\Reports\\Output",
  "log": "weekly-status-log.md",
  "amazon_account_id": "",
  "email": {
    "thread_subject": "Weekly FBA inventory report",
    "to": [],
    "highlight_skus": ["SKU-1"]
  },
  "markets": {
    "US": {"skus": [{"sku": "SKU-1", "asin": "B000000000", "product": "Product A – blue"}]},
    "CA": {"skus": [{"sku": "SKU-1-CA", "product": "Product A – blue"}]}
  }
}
```
- Required: `markets` with at least one SKU each. Everything else is optional.
- `asin` and `product` are filled from the report when left out.
- Market codes are those in the report's `marketplace` column (US, CA, MX, …). Row order in the workbook = order in the config.
- Leave out `email` to skip the draft, `amazon_account_id` to skip the live shipment check, the folders if files are attached each time.
- `log` is a file in `output_folder` or a project doc. With neither, send the log as a file and ask the user to attach it next time.

## Save it
Check it with one `build` run, then save it where the next run will look: the user's reports folder, or the project docs. Send it as a file as well, so it can be shared with colleagues who report on the same SKUs. Colleagues must replace folders and email settings with their own.
