"""Sheet cell dependency explorer: Google Sheets или .xlsx -> интерактивный HTML-трейсер.

Использование:
  python3 explore.py <url|id|file.xlsx> [-o out.html] [--max-cols 60] [--max-rows 400]
                     [--template viewer.html]

Google Sheets: сервисный аккаунт, как в graph.py.
xlsx: openpyxl, два чтения (формулы + кэшированные значения).

Формат вывода: viewer.html с подставленным DATA -> <имя>_explore.html.
"""
import sys, os, re, json, argparse

# Переиспользуем утилиты из соседних скриптов
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from graph import find_key, col_letter
from graph_view import TEMPLATE as GRAPH_TPL, sheets_to_payload


# ---------------------------------------------------------------------------
# Утилиты
# ---------------------------------------------------------------------------

# Матчит строковые литералы "..." — чтобы их вырезать до разбора ссылок
_STR_LIT = re.compile(r'"[^"]*"')

# Ссылка с опциональным именем листа и опциональным диапазоном.
# Группы: 1=лист-в-кавычках, 2=лист-без-кавычек, 3=адрес-начала, 4=адрес-конца-диапазона
_REF = re.compile(
    r"(?:(?:'([^']+)'|([^\s'!:;,()+\-*/^&=<>{}\[\]\"@#]+))!)?"
    r"(\$?[A-Z]{1,3}\$?\d+)"
    r"(?::(\$?[A-Z]{1,3}\$?\d+))?",
    re.IGNORECASE,
)

# Нормализует кросс-листовые диапазоны вида 'Лист'!A1:'Лист'!B2 -> 'Лист'!A1:B2
# чтобы _REF мог захватить addr_end как группу 4.
_CROSS_RANGE = re.compile(
    r"((?:'[^']+'|[^\s'!:;,()+\-*/^&=<>{}\[\]\"@#]+)!\$?[A-Z]{1,3}\$?\d+)"
    r":(?:'[^']+'|[^\s'!:;,()+\-*/^&=<>{}\[\]\"@#]+)!"
    r"(\$?[A-Z]{1,3}\$?\d+)",
    re.IGNORECASE,
)


def _strip_dollars(addr):
    return addr.replace("$", "").upper()


def _col_idx(letters):
    """A->0, B->1, ..., Z->25, AA->26 ..."""
    n = 0
    for ch in letters.upper():
        n = n * 26 + (ord(ch) - 64)
    return n - 1


def _parse_addr(addr):
    """'D137' -> (col_idx, row_idx) оба 0-based."""
    m = re.fullmatch(r"\$?([A-Z]+)\$?(\d+)", addr.strip().upper())
    if not m:
        return None
    return _col_idx(m.group(1)), int(m.group(2)) - 1


def _expand_range(start, end, sheet, current_sheet, all_sheets):
    """Разворачивает диапазон start:end в список ячеек. Кап 200."""
    s = _parse_addr(start)
    e = _parse_addr(end)
    if s is None or e is None:
        return []
    c1, r1 = min(s[0], e[0]), min(s[1], e[1])
    c2, r2 = max(s[0], e[0]), max(s[1], e[1])
    total = (c2 - c1 + 1) * (r2 - r1 + 1)
    if total > 200:
        print(f"Предупреждение: диапазон {sheet}!{start}:{end} = {total} ячеек, берём только углы",
              file=sys.stderr)
        return [f"{sheet}!{col_letter(c)}{r+1}" for c, r in [(c1, r1), (c1, r2), (c2, r1), (c2, r2)]]
    cells = []
    for r in range(r1, r2 + 1):
        for c in range(c1, c2 + 1):
            cells.append(f"{sheet}!{col_letter(c)}{r+1}")
    return cells


def _refs_from_formula(formula, current_sheet, all_sheets_set):
    """Возвращает список ключей ячеек (Sheet!RC), на которые ссылается формула."""
    if not formula or not formula.startswith("="):
        return []
    # Вырезаем строковые литералы
    clean = _STR_LIT.sub('""', formula)
    # Нормализуем 'Лист'!A1:'Лист'!B2 -> 'Лист'!A1:B2, чтобы _REF захватил addr_end
    clean = _CROSS_RANGE.sub(r"\1:\2", clean)
    refs = []
    for m in _REF.finditer(clean):
        sheet_q, sheet_u, addr_start, addr_end = m.groups()
        sheet = sheet_q or sheet_u
        # Если лист не из нашей книги — игнорируем (внешние ссылки)
        if sheet is not None and sheet not in all_sheets_set:
            continue
        # Голая ссылка без листа — но смотрим, не имя ли функции это:
        # после матча не должно идти "(" или буква/цифра
        end_pos = m.end()
        if len(clean) > end_pos and re.match(r'[A-Za-z0-9(]', clean[end_pos]):
            # Это имя функции вида LOG10( или продолжение идентификатора
            if sheet is None:
                continue
        # Устанавливаем лист
        target_sheet = sheet if sheet else current_sheet
        # Нормализуем адрес
        a_start = _strip_dollars(addr_start)
        if addr_end:
            a_end = _strip_dollars(addr_end)
            refs.extend(_expand_range(a_start, a_end, target_sheet, current_sheet, all_sheets_set))
        else:
            refs.append(f"{target_sheet}!{a_start}")
    # Дедупликация с сохранением порядка
    seen = set()
    result = []
    for r in refs:
        if r not in seen:
            seen.add(r)
            result.append(r)
    return result


# ---------------------------------------------------------------------------
# Числовые форматы (для определения текстовости label)
# ---------------------------------------------------------------------------

def _is_numeric_str(s):
    """True, если строка выглядит как число в русском формате (с пробелами, запятой, %, ₽)."""
    if not s:
        return False
    v = s.strip().replace(' ', '').replace('\xa0', '').replace(' ', '')
    v = v.rstrip('%').rstrip('₽').rstrip('р').rstrip('у').rstrip('б').rstrip('.')
    v = v.replace(',', '.')
    try:
        float(v)
        return True
    except ValueError:
        return False


# ---------------------------------------------------------------------------
# Определение строки-шапки и label
# ---------------------------------------------------------------------------

def _find_label_col(sheet_fmt):
    """Колонка имён листа: среди A..H та, где больше всего РАЗЛИЧНЫХ текстов.

    Колонки с единицами измерения («руб.», «мес.») и сценарными пометками
    повторяют одни и те же значения, колонка имён — почти все уникальные.
    """
    distinct = [set() for _ in range(8)]
    for row in sheet_fmt:
        for ci in range(min(8, len(row))):
            v = row[ci]
            if v and isinstance(v, str) and not _is_numeric_str(v):
                distinct[ci].add(v.strip())
    counts = [len(s) for s in distinct]
    best = max(range(8), key=lambda i: counts[i])
    return best if counts[best] > 0 else None


def _get_label(sheet_fmt, label_col, row_idx, col_idx):
    """Имя строки: текст в колонке имён, иначе самый правый текст левее ячейки."""
    if row_idx >= len(sheet_fmt):
        return ""
    row = sheet_fmt[row_idx]

    def txt(ci):
        if ci >= len(row):
            return ""
        v = row[ci]
        if v and isinstance(v, str) and not _is_numeric_str(v):
            return v.strip()
        return ""

    if label_col is not None and label_col < col_idx:
        t = txt(label_col)
        if t:
            return t
    label = ""
    for ci in range(0, min(col_idx - 1, 7) + 1):
        t = txt(ci)
        if t:
            label = t
    return label


def _get_hdr(sheet_fmt, row_idx, col_idx):
    """Заголовок колонки: ближайший сверху текст в той же колонке.

    Работает и с локальными шапками блоков (у листа их может быть несколько).
    Только для колонок данных (D и правее); годы-числа 1900..2100 тоже шапка.
    """
    if col_idx < 3:
        return ""
    for ri in range(row_idx - 1, -1, -1):
        if ri >= len(sheet_fmt):
            continue
        row = sheet_fmt[ri]
        if col_idx >= len(row):
            continue
        v = row[col_idx]
        if not v or not isinstance(v, str):
            continue
        s = v.strip()
        if not s:
            continue
        if not _is_numeric_str(s):
            if len(s) <= 30:
                return s
            continue  # длинный текст — примечание, не шапка
        try:
            n = float(s.replace("\xa0", "").replace(" ", "").replace(",", "."))
            if n.is_integer() and 1900 <= n <= 2100:
                return s
        except ValueError:
            pass
    return ""


# ---------------------------------------------------------------------------
# Загрузка Google Sheets
# ---------------------------------------------------------------------------

def load_google(spreadsheet_id, max_cols, max_rows):
    from google.oauth2 import service_account
    from googleapiclient.discovery import build

    creds = service_account.Credentials.from_service_account_file(
        find_key(), scopes=["https://www.googleapis.com/auth/spreadsheets.readonly"])
    svc = build("sheets", "v4", credentials=creds).spreadsheets()

    meta = svc.get(spreadsheetId=spreadsheet_id,
                   fields="properties(title),sheets(properties(title))").execute()
    title = meta["properties"]["title"]
    sheet_titles = [s["properties"]["title"] for s in meta["sheets"]]

    rng = f"A1:{col_letter(max_cols - 1)}{max_rows}"
    ranges = [f"'{t}'!{rng}" for t in sheet_titles]

    resp_formula = svc.values().batchGet(
        spreadsheetId=spreadsheet_id, ranges=ranges,
        valueRenderOption="FORMULA").execute()
    resp_value = svc.values().batchGet(
        spreadsheetId=spreadsheet_id, ranges=ranges,
        valueRenderOption="FORMATTED_VALUE").execute()

    sheets_formula = {}
    sheets_fmt = {}
    for t, vr_f, vr_v in zip(sheet_titles,
                               resp_formula["valueRanges"],
                               resp_value["valueRanges"]):
        rows_f = vr_f.get("values", [])
        rows_v = vr_v.get("values", [])
        sheets_formula[t] = rows_f
        sheets_fmt[t] = rows_v

    return title, sheet_titles, sheets_formula, sheets_fmt


# ---------------------------------------------------------------------------
# Загрузка xlsx
# ---------------------------------------------------------------------------

def load_xlsx(path):
    import openpyxl

    wb_f = openpyxl.load_workbook(path, data_only=False)
    wb_v = openpyxl.load_workbook(path, data_only=True)

    sheet_titles = [ws.title for ws in wb_f.worksheets]
    sheets_formula = {}
    sheets_fmt = {}

    for ws_f, ws_v in zip(wb_f.worksheets, wb_v.worksheets):
        t = ws_f.title
        rows_f = []
        rows_v = []
        for row_f, row_v in zip(ws_f.iter_rows(), ws_v.iter_rows()):
            rf = []
            rv = []
            for cell_f, cell_v in zip(row_f, row_v):
                val_f = cell_f.value
                if hasattr(val_f, "text"):
                    val_f = str(val_f.text)
                rf.append(val_f if val_f is not None else "")
                val_v = cell_v.value
                rv.append("" if val_v is None else str(val_v))
            rows_f.append(rf)
            rows_v.append(rv)
        sheets_formula[t] = rows_f
        sheets_fmt[t] = rows_v

    title = os.path.splitext(os.path.basename(path))[0]
    return title, sheet_titles, sheets_formula, sheets_fmt


# ---------------------------------------------------------------------------
# Построение DATA
# ---------------------------------------------------------------------------

def build_data(title, sheet_titles, sheets_formula, sheets_fmt):
    all_sheets_set = set(sheet_titles)
    sheet_idx = {t: i for i, t in enumerate(sheet_titles)}

    cells = {}   # key -> dict
    edges_set = set()

    # Заранее вычислим колонку имён для каждого листа
    label_cols = {t: _find_label_col(sheets_fmt[t]) for t in sheet_titles}

    def ensure_cell(key, sheet, row_idx, col_idx):
        if key in cells:
            return
        fmt_rows = sheets_fmt.get(sheet, [])
        v = ""
        if row_idx < len(fmt_rows):
            row = fmt_rows[row_idx]
            if col_idx < len(row):
                v_raw = row[col_idx]
                v = str(v_raw).strip() if v_raw is not None and v_raw != "" else ""
        label = _get_label(fmt_rows, label_cols.get(sheet), row_idx, col_idx)
        hdr = _get_hdr(fmt_rows, row_idx, col_idx)
        cells[key] = {
            "s": sheet_idx[sheet],
            "label": label,
            "hdr": hdr,
            "v": v,
            "f": "",
        }

    for sheet in sheet_titles:
        formula_rows = sheets_formula.get(sheet, [])
        for ri, row in enumerate(formula_rows):
            for ci, val in enumerate(row):
                v_str = val if isinstance(val, str) else str(val) if val else ""
                if not v_str.startswith("="):
                    continue
                dst_key = f"{sheet}!{col_letter(ci)}{ri+1}"
                ensure_cell(dst_key, sheet, ri, ci)
                cells[dst_key]["f"] = v_str

                # Разбираем ссылки
                srcs = _refs_from_formula(v_str, sheet, all_sheets_set)
                for src_key in srcs:
                    # Разбираем src_key обратно в (sheet, col, row)
                    parts = src_key.split("!", 1)
                    if len(parts) != 2:
                        continue
                    src_sheet, src_addr = parts
                    if src_sheet not in all_sheets_set:
                        continue
                    p = _parse_addr(src_addr)
                    if p is None:
                        continue
                    src_ci, src_ri = p
                    ensure_cell(src_key, src_sheet, src_ri, src_ci)
                    edge = (src_key, dst_key)
                    if edge not in edges_set and src_key != dst_key:
                        edges_set.add(edge)

    edges_list = [list(e) for e in sorted(edges_set)]

    return {
        "title": title,
        "sheets": sheet_titles,
        "cells": cells,
        "edges": edges_list,
    }


# ---------------------------------------------------------------------------
# Запись HTML
# ---------------------------------------------------------------------------

MARKER = "/*__DATA__*/null"


def write_html(data, template_path, out_path):
    if not os.path.exists(template_path):
        sys.exit(f"Шаблон не найден: {template_path}")
    with open(template_path, encoding="utf-8") as f:
        html = f.read()
    if MARKER not in html:
        sys.exit(f"Маркер '{MARKER}' не найден в шаблоне {template_path}")
    data_json = json.dumps(data, ensure_ascii=False, separators=(",", ":"))
    html = html.replace(MARKER, data_json, 1)
    with open(out_path, "w", encoding="utf-8") as f:
        f.write(html)


# ---------------------------------------------------------------------------
# Живой режим: локальный сервер, фоновое перечитывание источника
# ---------------------------------------------------------------------------

LIVE_MARKER = "/*__LIVE__*/false"


def serve(port, interval, fetch_fn, template_path):
    import threading, hashlib, time
    from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer

    state = {"v": "", "cell": b"", "graph": b""}
    lock = threading.Lock()

    def refresh():
        cell_data, (gtitle, gnodes, gedges) = fetch_fn()
        cj = json.dumps(cell_data, ensure_ascii=False, separators=(",", ":"))
        gj = json.dumps({"nodes": gnodes, "edges": gedges}, ensure_ascii=False)
        v = hashlib.sha1((cj + "|" + gj).encode()).hexdigest()[:12]
        with lock:
            if v == state["v"]:
                return False
            with open(template_path, encoding="utf-8") as f:
                tpl = f.read()
            if MARKER not in tpl or LIVE_MARKER not in tpl:
                sys.exit(f"В шаблоне {template_path} нет маркеров {MARKER} / {LIVE_MARKER}")
            cell_html = tpl.replace(MARKER, cj, 1).replace(LIVE_MARKER, f'"{v}"', 1)
            nav = '<a class="navlink" href="/">← Проводник ячеек</a>'
            graph_html = (GRAPH_TPL.replace("__TITLE__", gtitle)
                          .replace("<!--NAV-->", nav)
                          .replace("/*__DATA__*/null", gj, 1)
                          .replace("/*__LIVE__*/false", f'"{v}"', 1)
                          .replace("/*__INTERVAL__*/0", str(interval), 1))
            state["v"] = v
            state["cell"] = cell_html.encode("utf-8")
            state["graph"] = graph_html.encode("utf-8")
            return True

    refresh()

    def loop():
        while True:
            time.sleep(interval)
            try:
                if refresh():
                    print(f"данные изменились, версия {state['v']}", flush=True)
            except Exception as e:
                print(f"ошибка обновления (останемся на старых данных): {e}",
                      file=sys.stderr, flush=True)

    threading.Thread(target=loop, daemon=True).start()

    class H(BaseHTTPRequestHandler):
        def do_GET(self):
            with lock:
                if self.path in ("/", "/index.html"):
                    body, ct = state["cell"], "text/html; charset=utf-8"
                elif self.path == "/graph":
                    body, ct = state["graph"], "text/html; charset=utf-8"
                elif self.path == "/version":
                    body, ct = json.dumps({"v": state["v"]}).encode(), "application/json"
                else:
                    self.send_response(404); self.end_headers(); return
            self.send_response(200)
            self.send_header("Content-Type", ct)
            self.send_header("Cache-Control", "no-store")
            self.send_header("Content-Length", str(len(body)))
            self.end_headers()
            self.wfile.write(body)

        def log_message(self, *a):
            pass

    print(f"живой режим: http://127.0.0.1:{port} (ячейки) "
          f"и http://127.0.0.1:{port}/graph (граф листов) "
          f"— проверка каждые {interval} сек, Ctrl+C – стоп")
    ThreadingHTTPServer(("127.0.0.1", port), H).serve_forever()


# ---------------------------------------------------------------------------
# main
# ---------------------------------------------------------------------------

def main():
    script_dir = os.path.dirname(os.path.abspath(__file__))
    default_template = os.path.join(script_dir, "viewer.html")

    ap = argparse.ArgumentParser(description="Экстрактор графа ячеек -> HTML")
    ap.add_argument("source", help="URL/ID Google Sheets или путь к .xlsx")
    ap.add_argument("-o", "--out", default=None, help="файл результата .html")
    ap.add_argument("--max-cols", type=int, default=60)
    ap.add_argument("--max-rows", type=int, default=400)
    ap.add_argument("--template", default=default_template, help="путь к viewer.html")
    ap.add_argument("--serve", nargs="?", const=8077, type=int, default=None,
                    metavar="PORT", help="живой режим: сервер с авто-обновлением (порт, по умолчанию 8077)")
    ap.add_argument("--interval", type=int, default=20,
                    help="период проверки изменений в живом режиме, сек")
    args = ap.parse_args()

    src = args.source
    if os.path.exists(src) and src.lower().endswith((".xlsx", ".xlsm")):
        def raw_fn():
            return load_xlsx(src)
    else:
        m = re.search(r"/d/([A-Za-z0-9_-]{20,})", src)
        sid = m.group(1) if m else src
        def raw_fn():
            return load_google(sid, args.max_cols, args.max_rows)

    def fetch_fn():
        """Один fetch -> и страница ячеек, и граф листов (без второго обращения к источнику)."""
        title, titles, sf, sfmt = raw_fn()
        cell = build_data(title, titles, sf, sfmt)
        sheets = {t: [c for row in sf.get(t, []) for c in row
                      if isinstance(c, str) and c.startswith("=")] for t in titles}
        nodes, edges = sheets_to_payload(sheets)
        return cell, (title, nodes, edges)

    if args.serve is not None:
        serve(args.serve, args.interval, fetch_fn, args.template)
        return

    data = build_data(*raw_fn())

    out = args.out or re.sub(r"[^\w.-]", "_", title)[:60] + "_explore.html"
    write_html(data, args.template, out)

    n_sheets = len(data["sheets"])
    n_cells = len(data["cells"])
    n_edges = len(data["edges"])
    print(f"листов: {n_sheets}, ячеек: {n_cells}, рёбер: {n_edges} -> {out}")


if __name__ == "__main__":
    main()
