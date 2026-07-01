# Factory Prep — Render service

Second automation service (separate from inventory-prep). Replaces the Power Automate
factory flow: it reads inventory + pending orders and pushes them into the 10 factory
working workbooks so the factories see current numbers.

```
Make.com ──POST /webhook/factory-prep──▶ Render (factory-prep)
   │ 1. Graph: download 4 sources (USA/CANADA pending + USA/CANADA Processing)
   │ 2. read the write spec once (pending A-D, sales_working columns)
   │ 3. for each of 10 factory files: download → surgically write 3 tabs → upload back
   │ 4. Graph sendMail: "Factory files are READY" to Dmitry (cc Dejan)
```

## Why this one is different from inventory-prep

The factory workbooks are big and complex (tubs is 43 MB; they contain charts, drawings,
and Excel tables across 40+ tabs). openpyxl **re-saving** them dropped embedded objects
and bloated tubs from 43 MB to 174 MB. So this service does **surgical XML editing**
(`xlsx_surgery.py`): it rewrites only the 2–3 data tabs inside the .xlsx zip and
stream-copies every other part byte-for-byte. Result: ~28× faster, no bloat, charts /
drawings / tables / formulas all preserved.

## What gets written

Read once from the 4 sources, applied to every factory file:

| Target tab | Columns written (from row 2) | Source |
|------------|------------------------------|--------|
| `pending` | A–D (order#, SKU, warehouse, qty) | USA.xlsx (row 6+) stacked on CANADA.xlsx (row 4+) |
| `sales_working-USA` | A=SKU, I=AQ, M=MEIBORG, Q=MGF, Y=HUMBLE | inventory-USA-Processing.xlsx `sales_working` |
| `sales_working-CA` | A=SKU, I=KTS, M=SMARTPLAY | inventory-CANADA-Processing.xlsx `sales_working` |

Notes:
- **solid_surface** has no `sales_working-CA` tab (no Canada goods) — it's skipped automatically.
- The `pending` tab's E/F/G formulas (XLOOKUP/concat) are **left in place** and recompute.
- Written cells have their inherited style stripped, so quantities can't display as dates
  (a pre-existing quirk in the templates' Qty column).
- The factory files' own formulas recompute **when a person opens them in Excel** — which
  is why the old flow's reopen-and-resave second pass is gone entirely.

## Files
`app.py` (webhook + orchestration), `factory_harvest.py` (read sources + drive the writes),
`xlsx_surgery.py` (**the surgical XML writer** — heavily commented), `graph_client.py`
(OneDrive + mail, shared with inventory-prep), `notifier.py`, `config.py`,
`requirements.txt`, `render.yaml`.

## Environment variables (Render)
Same Azure app, OneDrive, and `invprep@` mailbox as inventory-prep. Set:
`WEBHOOK_TOKEN` (new, unique to this service), `GRAPH_TENANT_ID`, `GRAPH_CLIENT_ID`,
`GRAPH_CLIENT_SECRET`, `GRAPH_USER_UPN=dejan@streamlinebath.com`,
`MAIL_SENDER=invprep@streamlinebath.com`, `TEST_REDIRECT_EMAIL=dejan@…` (for first runs).
`BASE_PATH` defaults to `Pacific - Financial Documents/workflows`.
Recipients default to Dmitry (to) + Dejan (cc); override with `MAIL_TO` / `MAIL_CC`.

## Deploy
Separate GitHub repo (`factory_prep`) + separate Render Blueprint → `New → Blueprint`.
Same Azure app permissions already cover it (`Files.ReadWrite.All` + `Mail.Send`).
Webhook: `POST https://factory-prep.onrender.com/webhook/factory-prep` with `X-Webhook-Token`.

## Notes / caveats
- Fire the webhook only after the Processing + pending files are saved and synced to
  OneDrive's cloud (same sequencing rule as inventory-prep).
- Downloads ~90 MB and uploads ~90 MB per run (tubs alone is 43 MB, uploaded via chunked
  session). If the `starter` plan ever OOMs on tubs, bump to `standard`.
- Validated end-to-end against all 10 real factory files (cells, formulas, charts, tables,
  size). It was **not** yet opened in desktop Excel — open one file after the first run to
  confirm Excel is happy (the XML is valid and openpyxl re-reads it cleanly, so this is a
  formality, but worth doing once).
