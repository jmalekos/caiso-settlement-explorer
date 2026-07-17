# CAISO 2026 Trade Date Settlement Explorer

An interactive dashboard that inverts the **California ISO (CAISO) 2026 Payments Calendar**: instead of asking *"what publishes on this calendar date?"*, you pick a **trade date** and instantly see when each of its settlement statements publishes, which weekly/monthly invoice it bills into, and the dispute (Scheduling Coordinator review) closing deadline for each statement.

**Live demo:** https://caiso-2026-trade-date-explorer.vercel.app

---

## Features

- **Gamified trade-date scrubber** — drag, scroll-wheel, arrow keys, month chips, or a click-anywhere year ruler to glide through all 365 trade dates of 2026; the centered day snaps into focus.
- **Statement publish timeline** — five color-coded milestones (T+9B → T+70B → T+11M → T+21M → T+24M) with exact publish dates, business-day offsets, and a published / countdown status vs. today.
- **Dispute deadlines** — the End-of-SC-Review closing date per statement (T+31B, T+92B, T+256B, T+468B; T+24M is final).
- **Invoice schedule** — the weekly settlement invoice (highlighted) and the monthly reconciliation bucket, each with bill period, publish date, and payment-due date.
- **Weekly Invoice table**, **Year Publish Map**, and a **Definitions** view.
- Dark/light mode, date-jump, "Today" marker, and per-trade-date CSV export.
- Fully responsive; single self-contained `index.html` (no build step, no server).

## How it works

The milestone columns of the CAISO calendar are expressed as business-day offsets from the trade date (`T+9B`, `T+31B`, `T+70B`, ...). This app computes every date client-side as **trade date + N CAISO business days**, where `N ∈ {9, 31, 70, 92, 234, 256, 446, 468, 512}`, skipping weekends and the nine CAISO 2026 holidays. Weekly/monthly invoice groupings ship as a compact 106-row lookup table; payment-due = invoice-publish + 4 business days.

This formula-based rebuild was verified **byte-for-byte identical** to the values parsed directly from the source spreadsheet across all 365 trade dates (see `scripts/`). Milestones that would publish after Dec 31, 2026 (a 2026 trade date's later recalcs) are shown as *"beyond the 2026 calendar"* rather than invented.

## Repository layout

```
index.html                     Self-contained dashboard (this is what Vercel serves)
data/
  california-iso-payments-calendar-2026.xlsx   Source calendar (CAISO, published)
scripts/
  extract.py                   Parses the xlsx and inverts it to a trade-date index
  builder_core.js              Client-side rebuild logic (same as embedded in index.html)
  caiso_data.sample.json       Full extracted dataset (reference / verification)
vercel.json                    Static hosting config
```

## Run locally

It's a single static file — just open `index.html` in a browser, or serve the folder:

```bash
python3 -m http.server 8000
# then visit http://localhost:8000
```

### Regenerate the data from the spreadsheet

```bash
pip install openpyxl
python3 scripts/extract.py   # emits caiso_data.json
```

## Deploy

Any static host works. This repo is configured for [Vercel](https://vercel.com) (import the repo, no settings needed). It also drops straight onto GitHub Pages, Netlify, or Cloudflare Pages.

## Data source & disclaimer

The spreadsheet in `data/` is CAISO's **publicly published 2026 Payments Calendar**, included here for reproducibility. This project is an **independent, unofficial visualization** and is **not affiliated with or endorsed by the California ISO**. Settlement timing can change; always confirm against CAISO's official calendar before relying on any date.

## License

Code is released under the [MIT License](LICENSE). The CAISO calendar data is the property of the California ISO and is included under its public availability for informational/reproducibility purposes.
