# Inbound shipments and remarks

## Sources, best first
1. **Amazon Selling Partner connector** (only with `amazon_account_id` in the config, read-only calls)
   - `fbaInbound_getShipmentItemsByShipmentId` for every open shipment in the log: shipped vs received per SKU.
   - `fbaInbound_getShipmentItems` with `QueryType: DATE_RANGE` for the days since the last run finds new shipments. Page with `NEXT_TOKEN` until empty. The result covers all marketplaces.
   - These results carry no shipment status. Take Working / Shipped / Receiving from the inbound columns of the FBA Inventory report by matching quantities.
2. **Shipment export or SCM file** from the user: PO numbers, ship mode, planned dates.
3. **The log** from last week: shipment IDs, PO numbers, order-ready dates.
4. **Nothing else available:** use only the report's inbound columns and write "shipment ID not available".

If sources disagree on a quantity, name both figures instead of choosing one silently.

## Dates
- Planned dates of goods that have not shipped are estimates. Label them so in the workbook and leave them out of the email.
- Without a date from any source, give none. Do not guess.

## Remarks: one to three short sentences per SKU
1. Situation: stock, clear change in sales, likely stock-out date.
2. Inbound: shipment ID, quantity, Working / Shipped, received/shipped (for example 300/500 received).
3. Only if relevant: why the 7-day rate misleads (stock-out, peak event, stock stuck in FC transfer).

Example: "80 left; est. stock-out ~MM-DD (7d rate). FBAXXXXXXXXX 200 Shipped, 0 received."
