"""
CSV -> XLSX: preenche uma planilha modelo (.xlsx) com dados de um CSV.

Uso:
    pip install -r requirements.txt
    python app.py            # abre numa janela própria (app desktop)
    python app.py --browser  # abre no navegador
"""

import csv
import io
import logging
import os
import re
import socket
import sys
import threading
import unicodedata
import uuid
import webbrowser
from copy import copy
from html import escape

from flask import Flask, jsonify, render_template, request, send_file
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter

HOST = "127.0.0.1"
PORT = 5000
PREVIEW_MAX_ROWS = 100

# Quando empacotado com PyInstaller, os arquivos ficam numa pasta temporária (_MEIPASS)
BASE_DIR = getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(__file__)))
app = Flask(__name__, template_folder=os.path.join(BASE_DIR, "templates"))

# Uso pessoal/local: os arquivos ficam só em memória enquanto o script roda.
SESSIONS: dict[str, dict] = {}


# --------------------------------------------------------------------------- #
# CSV
# --------------------------------------------------------------------------- #
def read_csv(raw: bytes) -> tuple[list[str], list[list[str]]]:
    text = None
    for enc in ("utf-8-sig", "cp1252", "latin-1"):
        try:
            text = raw.decode(enc)
            break
        except UnicodeDecodeError:
            continue

    sample = text[:20000]
    try:
        dialect = csv.Sniffer().sniff(sample, delimiters=",;\t|")
    except csv.Error:
        class dialect(csv.excel):
            delimiter = ";" if sample.count(";") > sample.count(",") else ","

    rows = [r for r in csv.reader(io.StringIO(text), dialect) if any(c.strip() for c in r)]
    if not rows:
        raise ValueError("O CSV está vazio.")

    header = [h.strip() or f"Coluna {i + 1}" for i, h in enumerate(rows[0])]
    # Garante nomes únicos
    seen: dict[str, int] = {}
    for i, h in enumerate(header):
        if h in seen:
            seen[h] += 1
            header[i] = f"{h} ({seen[h]})"
        else:
            seen[h] = 1

    data = rows[1:]
    width = len(header)
    data = [(r + [""] * width)[:width] for r in data]
    return header, data


def convert_value(value: str, convert_numbers: bool):
    v = value.strip()
    if v == "":
        return None
    if not convert_numbers:
        return v
    # Mantém zeros à esquerda (CPF, CEP, códigos...) como texto
    if re.fullmatch(r"-?0\d+", v):
        return v
    # Até 10 dígitos vira número; acima disso (CPF, telefone, cartão...) fica texto
    if re.fullmatch(r"-?\d{1,10}", v):
        return int(v)
    if re.fullmatch(r"-?\d+[.,]\d+", v):
        return float(v.replace(",", "."))
    # Formato brasileiro com milhar: 1.234.567,89
    if re.fullmatch(r"-?\d{1,3}(\.\d{3})+,\d+", v):
        return float(v.replace(".", "").replace(",", "."))
    return v


# --------------------------------------------------------------------------- #
# XLSX
# --------------------------------------------------------------------------- #
def detect_header_row(ws) -> int:
    """Primeira linha (entre as 30 primeiras) que tem mais células preenchidas."""
    best_row, best_count = 1, 0
    for row in ws.iter_rows(min_row=1, max_row=min(ws.max_row, 30)):
        count = sum(1 for c in row if c.value not in (None, ""))
        if count > best_count:
            best_row, best_count = row[0].row, count
    return best_row


def sheet_columns(ws, header_row: int) -> list[dict]:
    cols = []
    for col in range(1, max(ws.max_column, 1) + 1):
        value = ws.cell(row=header_row, column=col).value
        cols.append({
            "letter": get_column_letter(col),
            "index": col,
            "header": "" if value is None else str(value).strip(),
        })
    # Remove colunas vazias do final
    while cols and not cols[-1]["header"]:
        cols.pop()
    return cols


def sheets_info(raw: bytes) -> list[dict]:
    wb = load_workbook(io.BytesIO(raw))
    info = []
    for ws in wb.worksheets:
        hr = detect_header_row(ws)
        info.append({"name": ws.title, "header_row": hr, "columns": sheet_columns(ws, hr)})
    return info


def fill_workbook(sess: dict, sheet: str, start_row: int, mapping: dict[str, str],
                  convert_numbers: bool):
    wb = load_workbook(io.BytesIO(sess["xlsx"]))
    ws = wb[sheet]
    csv_index = {name: i for i, name in enumerate(sess["csv_header"])}

    targets = []
    for letter, csv_col in mapping.items():
        if csv_col in csv_index:
            col = ws[f"{letter}1"].column
            # Estilo da primeira linha de dados do modelo é replicado nas demais
            template_cell = ws.cell(row=start_row, column=col)
            style = copy(template_cell._style) if template_cell.has_style else None
            targets.append((col, csv_index[csv_col], style))

    for offset, row in enumerate(sess["csv_rows"]):
        r = start_row + offset
        for col, idx, style in targets:
            cell = ws.cell(row=r, column=col)
            cell.value = convert_value(row[idx], convert_numbers)
            if style is not None and offset > 0:
                cell._style = copy(style)

    out = io.BytesIO()
    wb.save(out)
    return ws, out.getvalue(), [t[0] for t in targets]


def color_of(c) -> str | None:
    try:
        if c is not None and c.type == "rgb" and isinstance(c.rgb, str) and len(c.rgb) == 8:
            if c.rgb in ("00000000",):
                return None
            return "#" + c.rgb[2:]
    except Exception:
        pass
    return None


def render_preview(ws, start_row: int, n_rows: int, filled_cols: list[int]) -> str:
    max_col = max([ws.max_column] + filled_cols) if filled_cols else ws.max_column
    last_row = min(ws.max_row, start_row + n_rows - 1, start_row + PREVIEW_MAX_ROWS - 1)
    last_row = max(last_row, start_row - 1, 1)

    merged_skip, merged_span = set(), {}
    for rng in ws.merged_cells.ranges:
        if rng.min_row > last_row:
            continue
        merged_span[(rng.min_row, rng.min_col)] = (
            min(rng.max_row, last_row) - rng.min_row + 1,
            rng.max_col - rng.min_col + 1,
        )
        for r in range(rng.min_row, rng.max_row + 1):
            for c in range(rng.min_col, rng.max_col + 1):
                if (r, c) != (rng.min_row, rng.min_col):
                    merged_skip.add((r, c))

    filled = set(filled_cols)
    parts = ['<table class="sheet"><thead><tr><th class="corner"></th>']
    for c in range(1, max_col + 1):
        parts.append(f"<th>{get_column_letter(c)}</th>")
    parts.append("</tr></thead><tbody>")

    for r in range(1, last_row + 1):
        parts.append(f'<tr><th class="rownum">{r}</th>')
        for c in range(1, max_col + 1):
            if (r, c) in merged_skip:
                continue
            cell = ws.cell(row=r, column=c)
            attrs, styles, classes = [], [], []
            if (r, c) in merged_span:
                rs, cs = merged_span[(r, c)]
                if rs > 1:
                    attrs.append(f'rowspan="{rs}"')
                if cs > 1:
                    attrs.append(f'colspan="{cs}"')
            if cell.font is not None:
                if cell.font.bold:
                    styles.append("font-weight:bold")
                if cell.font.italic:
                    styles.append("font-style:italic")
                fc = color_of(cell.font.color)
                if fc:
                    styles.append(f"color:{fc}")
            if cell.fill is not None and cell.fill.fill_type == "solid":
                bg = color_of(cell.fill.fgColor)
                if bg:
                    styles.append(f"background:{bg}")
            if cell.alignment is not None and cell.alignment.horizontal in ("center", "right", "left"):
                styles.append(f"text-align:{cell.alignment.horizontal}")
            if r >= start_row and c in filled:
                classes.append("filled")
            if isinstance(cell.value, (int, float)) and not isinstance(cell.value, bool):
                classes.append("num")
            value = "" if cell.value is None else escape(str(cell.value))
            if styles:
                attrs.append(f'style="{";".join(styles)}"')
            if classes:
                attrs.append(f'class="{" ".join(classes)}"')
            parts.append(f"<td {' '.join(attrs)}>{value}</td>")
        parts.append("</tr>")
    parts.append("</tbody></table>")
    return "".join(parts)


def normalize(s: str) -> str:
    s = unicodedata.normalize("NFKD", s).encode("ascii", "ignore").decode()
    return re.sub(r"[^a-z0-9]", "", s.lower())


# --------------------------------------------------------------------------- #
# Rotas
# --------------------------------------------------------------------------- #
@app.get("/")
def index():
    return render_template("index.html")


@app.post("/api/upload")
def upload():
    csv_file = request.files.get("csv")
    xlsx_file = request.files.get("xlsx")
    if not csv_file or not xlsx_file:
        return jsonify(error="Envie o CSV e o XLSX."), 400

    try:
        header, rows = read_csv(csv_file.read())
    except Exception as e:
        return jsonify(error=f"Não consegui ler o CSV: {e}"), 400

    xlsx_raw = xlsx_file.read()
    try:
        sheets = sheets_info(xlsx_raw)
    except Exception as e:
        return jsonify(error=f"Não consegui ler o XLSX: {e}"), 400

    token = uuid.uuid4().hex
    SESSIONS[token] = {
        "csv_header": header,
        "csv_rows": rows,
        "xlsx": xlsx_raw,
        "xlsx_name": xlsx_file.filename or "planilha.xlsx",
        "result": None,
    }

    # Sugestão automática de mapeamento por nome parecido
    norm_csv = {normalize(h): h for h in header}
    for sh in sheets:
        sh["suggested"] = {
            col["letter"]: norm_csv[normalize(col["header"])]
            for col in sh["columns"]
            if col["header"] and normalize(col["header"]) in norm_csv
        }

    return jsonify(
        token=token,
        csv={"header": header, "sample": rows[:5], "total": len(rows)},
        sheets=sheets,
    )


@app.post("/api/columns")
def columns():
    """Recalcula as colunas do modelo quando o usuário muda a linha de cabeçalho."""
    body = request.get_json()
    sess = SESSIONS.get(body.get("token"))
    if not sess:
        return jsonify(error="Sessão expirada, envie os arquivos de novo."), 400
    wb = load_workbook(io.BytesIO(sess["xlsx"]))
    ws = wb[body["sheet"]]
    hr = int(body["header_row"])
    cols = sheet_columns(ws, hr)
    norm_csv = {normalize(h): h for h in sess["csv_header"]}
    suggested = {
        c["letter"]: norm_csv[normalize(c["header"])]
        for c in cols if c["header"] and normalize(c["header"]) in norm_csv
    }
    return jsonify(columns=cols, suggested=suggested)


@app.post("/api/preview")
def preview():
    body = request.get_json()
    sess = SESSIONS.get(body.get("token"))
    if not sess:
        return jsonify(error="Sessão expirada, envie os arquivos de novo."), 400

    mapping = {k: v for k, v in body.get("mapping", {}).items() if v}
    if not mapping:
        return jsonify(error="Mapeie pelo menos uma coluna."), 400

    start_row = int(body.get("start_row", 2))
    try:
        ws, data, filled_cols = fill_workbook(
            sess, body["sheet"], start_row, mapping, bool(body.get("convert_numbers", True))
        )
    except Exception as e:
        return jsonify(error=f"Erro ao preencher: {e}"), 500

    sess["result"] = data
    n = len(sess["csv_rows"])
    return jsonify(
        html=render_preview(ws, start_row, n, filled_cols),
        total_rows=n,
        shown_rows=min(n, PREVIEW_MAX_ROWS),
    )


@app.get("/api/download/<token>")
def download(token):
    sess = SESSIONS.get(token)
    if not sess or not sess["result"]:
        return "Nada para baixar ainda.", 404
    name = re.sub(r"\.xlsx$", "", sess["xlsx_name"], flags=re.I) + "_preenchido.xlsx"
    return send_file(
        io.BytesIO(sess["result"]),
        as_attachment=True,
        download_name=name,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


def find_port(preferred: int) -> int:
    """Usa a porta preferida se der; senão pede uma livre ao sistema.
    (No Windows, Hyper-V/WSL costumam reservar portas como a 5000.)"""
    for port in (preferred, 0):
        with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
            try:
                s.bind((HOST, port))
                return s.getsockname()[1]
            except OSError:
                continue
    raise RuntimeError("Nenhuma porta livre encontrada.")


class DesktopApi:
    """Funções chamadas pelo JavaScript via window.pywebview.api (modo janela)."""

    def __init__(self):
        self._window = None

    def save(self, token):
        import webview

        sess = SESSIONS.get(token)
        if not sess or not sess["result"]:
            return {"ok": False, "error": "Gere a prévia antes de salvar."}
        name = re.sub(r"\.xlsx$", "", sess["xlsx_name"], flags=re.I) + "_preenchido.xlsx"
        path = self._window.create_file_dialog(
            webview.FileDialog.SAVE,
            save_filename=name,
            file_types=("Planilha Excel (*.xlsx)",),
        )
        if not path:
            return {"ok": False}  # usuário cancelou
        if isinstance(path, (list, tuple)):
            path = path[0]
        if not path.lower().endswith(".xlsx"):
            path += ".xlsx"
        try:
            with open(path, "wb") as f:
                f.write(sess["result"])
        except OSError as e:
            return {"ok": False, "error": f"Não consegui salvar: {e}"}
        return {"ok": True, "path": path}


def run_desktop(port: int):
    import webview

    server = threading.Thread(
        target=lambda: app.run(host=HOST, port=port, debug=False), daemon=True
    )
    server.start()
    api = DesktopApi()
    api._window = webview.create_window(
        "CSV → XLSX", f"http://{HOST}:{port}", js_api=api,
        width=1200, height=850, min_size=(800, 600),
    )
    webview.start()  # bloqueia até a janela ser fechada; o servidor morre junto


def run_browser(port: int):
    url = f"http://{HOST}:{port}"
    threading.Timer(1.0, lambda: webbrowser.open(url)).start()
    print("=" * 60)
    print("  CSV -> XLSX está aberto no seu navegador.")
    print(f"  Se não abriu, acesse: {url}")
    print()
    print("  Para encerrar o programa, feche esta janela.")
    print("=" * 60)
    app.run(host=HOST, port=port, debug=False)


if __name__ == "__main__":
    # No .exe sem console, stdout/stderr são None e qualquer print quebraria
    if sys.stdout is None:
        sys.stdout = open(os.devnull, "w")
    if sys.stderr is None:
        sys.stderr = open(os.devnull, "w")
    logging.getLogger("werkzeug").setLevel(logging.ERROR)
    port = find_port(PORT)
    # Padrão: janela própria. Use "python app.py --browser" para abrir no navegador.
    if "--browser" in sys.argv:
        run_browser(port)
    else:
        run_desktop(port)
