# sheet-graph

Dependency-graph tooling for spreadsheet models – Google Sheets or Excel.
Point it at a spreadsheet and get either a Mermaid diagram of how sheets feed
each other, or a full interactive explorer where every cell is a node you can
fly between on an infinite canvas.

Built while auditing a 10-sheet, ~2 800-formula DCF financial model: reading
`='Inputs'!D138*3` chains by hand does not scale, and existing trace tools
show one arrow at a time. Everything here is deterministic – formulas are
parsed with a regex engine, no LLM anywhere, same input always gives the same
graph.

![demo](docs/demo.gif)

## Three tools

### 1. `graph.py` – sheet-level Mermaid graph

```bash
python3 graph.py <url|id|file.xlsx> [-o out.md] [--min N]
```

Nodes are sheets (with formula counts), edges are cross-sheet references with
weights. Mutual pairs draw the weaker direction dashed – display copies and
t−1 lags are visible at a glance instead of looking like circular references.
Output is a Markdown file with a Mermaid block plus the full edge list.

### 1b. `graph_view.py` – interactive sheet-level window

```bash
python3 graph_view.py <name>_graph.md [-o out.html]
```

Turns the `graph.py` Markdown into a self-contained HTML window: the whole
model laid out left-to-right by calculation order (like a Mermaid flowchart),
node size = formula count, every edge weighted. It stays readable by being
focus-driven – a faint skeleton by default, then hover a sheet to light up its
outgoing (blue) and incoming (orange) links with legible weight pills, click to
pin it and list both directions in a side panel. Back-edges (the weaker side of
a mutual pair) are drawn dashed below the row, so both weights stay visible.

### 2. `explore.py` + `viewer.html` – interactive cell explorer

```bash
python3 explore.py <url|id|file.xlsx> [-o out.html]
```

Generates a single self-contained HTML file (vanilla JS, no build step, no
network, opens by double click):

- **Human names, not addresses.** Each cell gets a label from the sheet's
  label column (detected automatically – the column with the most distinct
  text values) and a column header found above it, so you see
  "Payroll total · Year 1" instead of `D138`.
- **Trace view.** Pick a cell – its precedents fan out on the left, dependents
  on the right, two levels deep (±2 shown dimmed). Threads are SVG curves
  redrawn every animation frame, so they stay glued to cards while anything
  moves.
- **Infinite canvas.** Pinch / Ctrl+wheel zoom to cursor, drag to pan,
  draggable cards, smooth camera that flies to the next cell instead of
  rebuilding the scene. World coordinates persist across navigation;
  Esc / breadcrumbs fly you back.
- **Time-series grouping.** Twenty quarterly cells of the same row collapse
  into one expandable card.
- **Search everywhere.** `/` focuses fuzzy search over labels, addresses and
  sheet names.

![start screen](docs/start.png)

![trace view](docs/trace.png)

### Live mode

```bash
python3 explore.py <url|id|file.xlsx> --serve [PORT] [--interval N]
```

Local server re-reads the source every N seconds (default 20). The open page
polls a version hash and shows a quiet "data changed – reload" pill; it never
reloads under your cursor, and your current cell survives the refresh.

The same server also serves the interactive sheet-level window at `/graph`,
built from the very same fetch (no second read of the spreadsheet). The two
pages are linked by "Sheet graph →" / "← Cell explorer" buttons and share one
version hash, so the live mode covers both – no separate server needed.

## Setup for Google Sheets

Excel files need nothing – `openpyxl` reads them locally. For Google Sheets:

1. Create a service account in Google Cloud Console, enable the Sheets API,
   download its JSON key.
2. Put the key in any of these places (first match wins):
   `$SHEET_GRAPH_KEY`, `$GOOGLE_APPLICATION_CREDENTIALS`,
   `~/.config/sheet-graph/key.json`, or `key.json` next to the scripts.
3. Share the spreadsheet with the service account email (`client_email` in
   the key file) – Viewer access is enough.

```bash
pip install google-api-python-client google-auth openpyxl
```

The key file is a secret: keep it out of the repo (see `.gitignore`).

## How reference parsing works

- Both render passes are fetched (`FORMULA` + `FORMATTED_VALUE`), string
  literals are stripped before matching, and bare references are rejected if
  they are actually function names (`LOG10(` does not become a cell).
- Ranges expand into individual edges with a cap of 200 cells per range.
- Chart series are invisible to formula greps – the sheet-level graph counts
  only formula references by design.
- Headers handle local block captions: the header for a cell is the nearest
  text above it in the same column, so sheets with several stacked tables
  still label correctly.

## Spec

The full design contract for the explorer (data format, UX, animation and
camera behavior) lives in [docs/SPEC_EXPLORE.md](docs/SPEC_EXPLORE.md) (in
Russian – the tool was built for a Russian-language financial model, and the
UI language follows it).

## License

MIT
