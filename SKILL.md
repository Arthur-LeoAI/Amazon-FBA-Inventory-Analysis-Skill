---
name: fba-inventory-weekly-report
description: "Weekly Amazon FBA inventory analysis report for any seller, marketplace and SKU list. Compares this week's FBA Inventory reports with last week's, estimates stock-out dates, checks inbound shipments, lists low-cover SKUs, builds the Excel file and drafts the email. Use when someone asks for a weekly FBA stock, inventory or inbound status report or a stock-out analysis, in any language, or wants to set one up."
---

# FBA inventory weekly report

Turns Amazon's FBA Inventory reports into a weekly Excel file plus a short email draft. Nothing in this skill belongs to one person: SKUs, marketplaces, folders, account and email thread come from the user's own config.

Talk to the user in their language. Write the workbook and email in English unless the config says otherwise.

## Files in this skill
- `references/setup.md` – first-time setup and the config format. Read it when the user has no config yet or wants to change it.
- `references/calculation-script.md` – the Python code that does all calculations and builds the workbook. Extract and run it; do not retype it or redo its maths by hand.
- `references/shipments.md` – how to check inbound shipments and write remarks.
- `references/email.md` – email structure and rules.

## 1. Find the config
Look for `fba-weekly-config.json` in the message attachments, the user's connected folder, then the project docs. If there is none, follow `references/setup.md`. Never invent SKUs, and never reuse another person's folders, account ID or recipients.

## 2. Collect the inputs
| Input | Needed? | Where it comes from |
|---|---|---|
| This week's FBA Inventory report, one per marketplace | required | Seller Central > Reports > Fulfillment > FBA Inventory (CSV) |
| Last week's report, one per marketplace | required | same report, about 7 days older |
| Inventory planning forecast (`MP_Inventory_Forecast…xlsx`) | optional | Seller Central; gives better cover figures |
| Shipment data | optional | Amazon Selling Partner connector, or a shipment export / SCM file |
| Last run's log | optional | the location in the config |

- Files on the user's computer: list the newest week folders under `reports_folder`, then copy the relevant CSV and forecast files into one working directory here. No connected folder: ask the user to attach the files.
- File names do not matter; the script recognises reports by their columns and picks the newest snapshot and the one closest to 7 days earlier.
- If this week's report is missing for a marketplace, stop and say which one. If only last week's is missing, ask for it.

## 3. Get the script and check the inputs
The code is the only `python` block in `references/calculation-script.md`. From the skill folder:

```bash
sed -n '/^```python$/,/^```$/p' references/calculation-script.md | sed '1d;$d' > /tmp/fba_weekly.py
python3 /tmp/fba_weekly.py find <working directory>
```

Needs `openpyxl` (`pip install openpyxl`). Confirm that each marketplace shows the right two snapshots before continuing. A gap other than 6–8 days is usable, but tell the user.

## 4. First build
```bash
python3 /tmp/fba_weekly.py build --config fba-weekly-config.json --dir <working directory> --out draft.xlsx
```
The printed JSON holds every number, the low-cover SKUs and `warnings`. Use these numbers for remarks and email. Read every warning: a SKU in neither report is either long out of stock or a typo in the config.

If automatic picking is wrong, override it: `--tw US=file.csv --lw US=file.csv --forecast US=file.xlsx`.

## 5. Shipments and remarks
Follow `references/shipments.md`, then write `remarks.json`:

```json
{"remarks": {"US": {"SKU-1": "text for the last column"}},
 "low_cover_remarks": {"US": {"SKU-1": "text for the low-cover sheet"}},
 "notes": {"US": "optional note above the table"}}
```
Without `low_cover_remarks`, the normal remark is reused.

## 6. Final build and check
```bash
python3 /tmp/fba_weekly.py build --config fba-weekly-config.json --dir <working directory> --remarks remarks.json --out "FBA weekly report YYYY-MM-DD.xlsx"
python3 /tmp/fba_weekly.py check "FBA weekly report YYYY-MM-DD.xlsx"
```
Use today's date in the name. `check` must report 0 formula errors. Also compare two or three SKUs with the raw CSV, and check that every number in the remarks matches the final build.

Send the file to the user. If a connected folder is configured, save it to `output_folder` too and confirm that it arrived. Never overwrite an existing report without asking.

## 7. Email draft
If the config has an `email` section, follow `references/email.md`. Always a draft; never send.

## 8. Log and summary
- Add an entry at the top of the log (location in the config): date, snapshot dates, input files, tracked shipments with status, key points. Next week's run needs it.
- Tell the user, briefly: SKUs out of stock or at risk, what improved, what is unresolved, any data warnings, and that the workbook must be attached to the draft by hand.

## How the numbers are defined
- **Est. stock-out** = snapshot date + (available + FC transfer) ÷ daily units shipped, at the 7-day and at the 30-day rate. "OOS" = no stock, "no sales" = rate is 0.
- **SKU colour** (7-day rate): red = out of stock or under `red_days`; amber = up to `amber_days`; green = the rest.
- **Low-cover sheet**: (available + FC transfer + receiving) ÷ daily demand is under `low_cover_days`. Demand = Amazon forecast (MEAN, first 8 weeks) or, without a forecast, the 30-day sales rate. SKUs with inbound wait for check-in; SKUs without inbound need replenishment.
- **Inbound**: working = created, not shipped; shipped = in transit; receiving = at Amazon, not yet sellable.
- No uplift for promotions. Say so when the 7-day window contains a peak event.
- Low 7-day sales after a stock-out understate demand. Compare with the 60/90-day rate and say so in the remark.
- Each marketplace is judged only by its own data.
