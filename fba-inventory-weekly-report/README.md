# FBA Inventory Weekly Report

A Claude skill that turns Amazon FBA Inventory reports into a weekly Excel report and an email draft.

## What it does

- Compares this week's stock and sales with last week's, per SKU and marketplace
- Estimates stock-out dates at the 7-day and 30-day sales rate
- Shows inbound stock: working, shipped, receiving
- Lists SKUs with low cover (default: under 60 days) for replenishment
- Builds a formatted Excel file with live formulas
- Drafts a short summary email; it never sends anything

You choose the marketplaces, SKUs and thresholds. They are stored in your own config file, not in the skill.

## Install

1. Download the `.skill` file from **Releases**.
2. In Claude, open the plugins page (claude.ai/plugins), choose **Add > Upload plugin** and select the file. Labels can differ between versions.
3. Make sure the skill is enabled and that code execution is turned on.

No release available? Zip the `fba-inventory-weekly-report` folder and upload the zip. The folder itself must be at the top level of the zip.

## What you need

| Input | Required | Source |
|---|---|---|
| FBA Inventory report, this week (CSV) | Yes | Seller Central > Reports > Fulfillment > FBA Inventory |
| FBA Inventory report, about 7 days older (CSV) | Yes | Same report |
| Inventory planning forecast (XLSX) | No | Seller Central |
| Amazon Selling Partner connector | No | For shipped / received quantities per shipment |
| Email connector | No | For the email draft |

You need one report per marketplace. File names do not matter; reports are recognised by their columns. The "Manage FBA Inventory" export does not work because it has no sales data.

## Use

Attach your reports, or connect the folder they are in, and write:

> Create my weekly FBA inventory report.

The first time, Claude asks for your marketplaces, SKUs and folders and creates `fba-weekly-config.json`. Keep that file with your reports so the next run finds it.

## Files

```
fba-inventory-weekly-report/
├── SKILL.md                      main workflow
└── references/
    ├── setup.md                  first-time setup and config format
    ├── shipments.md              inbound shipments and remarks
    ├── email.md                  email structure and rules
    └── calculation-script.md     Python code for calculations and Excel
```

## Good to know

- Tested with US, CA and MX reports with English column names. Other marketplaces may need changes.
- Stock-out dates are estimates. They do not include promotions or seasonal peaks.
- Do not commit your config, reports or logs to a public repository. They contain business data.
- This project is not affiliated with or endorsed by Amazon or Anthropic.
