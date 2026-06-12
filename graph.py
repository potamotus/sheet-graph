"""Sheet dependency graph: Google Sheets or .xlsx -> Mermaid.

Usage:
  python3 graph.py <url|id|file.xlsx> [-o out.md] [--min N] [--max-cols 60] [--max-rows 400]

Google Sheets auth (service account JSON key), first match wins:
  1. env SHEET_GRAPH_KEY=/path/to/key.json
  2. env GOOGLE_APPLICATION_CREDENTIALS
  3. ~/.config/sheet-graph/key.json
  4. key.json next to this script
The spreadsheet must be shared with the service account email (Viewer is enough).
Excel: openpyxl, formulas read as-is (data_only=False), no auth needed.

Edge = a formula on one sheet referencing a cell on another; weight = count.
Mutual pairs: the weaker direction is drawn dashed (usually a display copy or a lag)."""
import sys, os, re, argparse
from collections import Counter


def col_letter(j):
    s = ""
    j += 1
    while j:
        j, r = divmod(j - 1, 26)
        s = chr(65 + r) + s
    return s


def find_key():
    cands = [os.environ.get("SHEET_GRAPH_KEY"),
             os.environ.get("GOOGLE_APPLICATION_CREDENTIALS"),
             os.path.expanduser("~/.config/sheet-graph/key.json"),
             os.path.join(os.path.dirname(os.path.abspath(__file__)), "key.json")]
    for p in cands:
        if p and os.path.exists(p):
            return p
    sys.exit("Не найден ключ сервисного аккаунта. Положите key.json в ~/.config/sheet-graph/ "
             "или задайте SHEET_GRAPH_KEY=/path/to/key.json. Таблица должна быть расшарена "
             "на email сервисного аккаунта (поле client_email в key.json).")


def load_google(spreadsheet_id, max_cols, max_rows):
    from google.oauth2 import service_account
    from googleapiclient.discovery import build
    creds = service_account.Credentials.from_service_account_file(
        find_key(), scopes=["https://www.googleapis.com/auth/spreadsheets.readonly"])
    svc = build("sheets", "v4", credentials=creds).spreadsheets()
    meta = svc.get(spreadsheetId=spreadsheet_id,
                   fields="properties(title),sheets(properties(title))").execute()
    titles = [s["properties"]["title"] for s in meta["sheets"]]
    rng = f"A1:{col_letter(max_cols - 1)}{max_rows}"
    resp = svc.values().batchGet(spreadsheetId=spreadsheet_id,
                                 ranges=[f"'{t}'!{rng}" for t in titles],
                                 valueRenderOption="FORMULA").execute()
    data = {}
    for t, vr in zip(titles, resp["valueRanges"]):
        rows = vr.get("values", [])
        data[t] = [c for row in rows for c in row if isinstance(c, str) and c.startswith("=")]
    return meta["properties"]["title"], data


def load_xlsx(path):
    import openpyxl
    wb = openpyxl.load_workbook(path, data_only=False)
    data = {}
    for ws in wb.worksheets:
        forms = []
        for row in ws.iter_rows():
            for cell in row:
                v = cell.value
                if isinstance(v, str) and v.startswith("="):
                    forms.append(v)
                elif getattr(v, "text", None) and str(getattr(v, "text", "")).startswith("="):
                    forms.append(str(v.text))  # ArrayFormula etc.
        data[ws.title] = forms
    return os.path.basename(path), data


def build_edges(data):
    """Counts edges src_sheet -> formula_sheet over cross-sheet references."""
    titles = set(data.keys())
    # 'Name with spaces'!A1  or  Name!A1
    ref = re.compile(r"(?:'([^']+)'|([^\s'!:;,()+\-*/^&=<>{}\[\]\"]+))!\$?[A-Za-z]{1,3}\$?\d+")
    edges = Counter()
    for consumer, forms in data.items():
        for f in forms:
            for m in ref.finditer(f):
                src = m.group(1) or m.group(2)
                if src in titles and src != consumer:
                    edges[(src, consumer)] += 1
    return edges


def mermaid(title, data, edges, min_w):
    ids = {}
    lines = [f"# Граф зависимостей: {title}", "",
             "Ребро = ссылка формулы одного листа на ячейку другого, вес = число ссылок.",
             "Пунктир = слабое направление взаимной пары (обычно витрина или лаг, не цикл).", "",
             "```mermaid", "flowchart LR"]
    for i, t in enumerate(data):
        ids[t] = f"S{i}"
        label = t.replace('"', "'")
        lines.append(f'    S{i}["{label}<br/>{len(data[t])} формул"]')
    drawn = set()
    for (a, b), w in sorted(edges.items(), key=lambda x: -x[1]):
        if w < min_w or (a, b) in drawn:
            continue
        back = edges.get((b, a), 0)
        if back and back >= min_w:
            big, small = ((a, b), (b, a)) if w >= back else ((b, a), (a, b))
            lines.append(f"    {ids[big[0]]} -->|{edges[big]}| {ids[big[1]]}")
            lines.append(f"    {ids[small[0]]} -.->|{edges[small]}| {ids[small[1]]}")
            drawn.add((a, b)); drawn.add((b, a))
        else:
            lines.append(f"    {ids[a]} -->|{w}| {ids[b]}")
            drawn.add((a, b))
    lines.append("```")
    lines.append("")
    hidden = sum(1 for e, w in edges.items() if w < min_w and e not in drawn)
    if hidden:
        lines.append(f"Скрыто рёбер слабее {min_w}: {hidden} (см. полный список ниже).")
    lines.append("")
    lines.append("Полный список рёбер:")
    lines.append("")
    for (a, b), w in sorted(edges.items(), key=lambda x: -x[1]):
        lines.append(f"- {a} -> {b}: {w}")
    return "\n".join(lines) + "\n"


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("source", help="URL/ID Google Sheets или путь к .xlsx")
    ap.add_argument("-o", "--out", default=None, help="файл результата .md")
    ap.add_argument("--min", type=int, default=1, help="минимальный вес ребра на схеме")
    ap.add_argument("--max-cols", type=int, default=60)
    ap.add_argument("--max-rows", type=int, default=400)
    args = ap.parse_args()

    src = args.source
    if os.path.exists(src) and src.lower().endswith((".xlsx", ".xlsm")):
        title, data = load_xlsx(src)
    else:
        m = re.search(r"/d/([A-Za-z0-9_-]{20,})", src)
        sid = m.group(1) if m else src
        title, data = load_google(sid, args.max_cols, args.max_rows)

    edges = build_edges(data)
    out = args.out or re.sub(r"[^\w.-]", "_", title)[:60] + "_graph.md"
    open(out, "w").write(mermaid(title, data, edges, args.min))
    total = sum(len(v) for v in data.values())
    print(f"листов: {len(data)}, формул: {total}, рёбер: {len(edges)} -> {out}")


if __name__ == "__main__":
    main()
