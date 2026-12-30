# Email draft

Only a draft, never sent. The user attaches the workbook and sends it.

## Where
- `thread_subject` set: find the newest message in that thread and create a reply-all draft. Keep recipients as they are. Read messages since the last report first; they may answer open points.
- Thread not found, or no subject set: new draft to the addresses in `to`. If that is empty, leave the recipients blank and tell the user.
- No mail connector: give the text in the chat.

## What
1. One opening sentence: data source, snapshot date, "Details are in the attached file."
2. One section per marketplace, most urgent SKU first.
3. For `highlight_skus`: a small table with stock (LW → TW), sales per day (LW → TW), est. stock-out, next supply, likely gap.
4. Other SKUs: one line each, only if something changed or is at risk. Group similar SKUs. No news = one line "no stock-out risk".
5. If any: SKUs below the low-cover limit even including inbound.

## Rules
- Short; the workbook carries the details.
- Facts only. Mark conclusions with likely / probably / may.
- No requests or questions to recipients unless the user wants them.
- Simple HTML: `p`, `ul`, `li`, `table`, `tr`, `th`, `td`, `b`.
- Changing a reply draft's body can delete the quoted thread. Create a new reply draft instead, then remove the old one you made.
