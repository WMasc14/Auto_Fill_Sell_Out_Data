#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Sell Out Automation - preenchimento automatico da aba 'Base Sell Out'.

Uso (janela):   python sellout_fill.py
Uso (consola):  python sellout_fill.py principal.xlsx dados1.xlsx [dados2.xlsx ...]

Requisitos:     pip install openpyxl lxml customtkinter pillow

O que faz
  1. Le a aba 'Base Sell Out' do ficheiro principal (marca na coluna 'Marca ON TRADE',
     cliente na coluna 'Customer', colunas 'Sell-Out Pxx FYyy').
  2. Le o separador 'Sell Out EU' do(s) ficheiro(s) de dados (marcas em linhas sob 'MARCA',
     clientes em colunas) e descobre o periodo (Pxx FYyy) de cada bloco de dados.
  3. Cruza marca + cliente e escreve as quantidades (ja em EU) nas colunas de cada periodo,
     sobrescrevendo o que la estiver.
  4. Grava uma COPIA do ficheiro principal (o original nunca e alterado) e um relatorio com
     tudo o que nao encontrou correspondencia.

A escrita e feita diretamente no XML da aba 'Base Sell Out', por isso as restantes abas,
graficos, tabelas dinamicas e formatacoes do ficheiro ficam intactos.
"""
import os
import re
import sys
import zipfile
import unicodedata
from collections import defaultdict

import openpyxl
from openpyxl.utils import get_column_letter, column_index_from_string
from lxml import etree

NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"

HERE = os.path.dirname(os.path.abspath(__file__))
ALIASES_FILE = os.path.join(HERE, "aliases.xlsx")


# --------------------------------------------------------------------------- texto
def clean(s):
    """Maiusculas, sem acentos, espacos normalizados."""
    s = unicodedata.normalize("NFKD", str(s))
    s = "".join(c for c in s if not unicodedata.combining(c))
    return re.sub(r"\s+", " ", s.upper().replace("\xa0", " ")).strip()


def ckey(s):
    """Chave de cliente: so letras e numeros ('AMARAL & FILHOS' == 'AMARAL&FILHOS')."""
    return re.sub(r"[^A-Z0-9]", "", clean(s))


_P1 = re.compile(r"P\s*(\d{1,2})\s*[-_ ]*\s*FY\s*(\d{2,4})")
_P2 = re.compile(r"FY\s*(\d{2,4})\s*[-_ ]*\s*P\s*(\d{1,2})")


def find_period(text):
    """Devolve ((fy, p), (inicio, fim)) para textos tipo 'Sell-Out P03 FY25', ou None."""
    if text is None:
        return None
    t = clean(text)
    m = _P1.search(t)
    if m:
        p, fy = m.group(1), m.group(2)
    else:
        m = _P2.search(t)
        if not m:
            return None
        fy, p = m.group(1), m.group(2)
    p, fy = int(p), int(fy) % 100
    if not 1 <= p <= 12:
        return None
    return (fy, p), m.span()


def find_period_filename(path):
    """Periodo no nome do ficheiro: 'P05 FY27', 'FY27_P05' ou 'Sell Out P1 23' (= P01 FY23)."""
    base = os.path.splitext(os.path.basename(path))[0]
    fp = find_period(base)
    if fp:
        return fp
    m = re.search(r"(?<![A-Z0-9])P\s*(\d{1,2})[\s_-]+(\d{2}|\d{4})(?!\d)", clean(base))
    if m and 1 <= int(m.group(1)) <= 12:
        return (int(m.group(2)) % 100, int(m.group(1))), m.span()
    return None


def plabel(period):
    return "P%02d FY%02d" % (period[1], period[0])


# --------------------------------------------------------------------------- marcas
_SIZE_PACK = re.compile(r"(?<![\w.])(\d+)\s*X\s*(\d+(?:\.\d+)?)\s*(CL|L)\b")
_SIZE_ONLY = re.compile(r"(?<![\w.])(\d+(?:\.\d+)?)\s*(CL|L)\b")
_STRAY_PACK = re.compile(r"(?<![\w.])\d+\s*X\s*\d+(?![\w.])")


def _cl(v, unit):
    x = float(v)
    return int(round(x * 100)) if unit == "L" else int(round(x))


def parse_brand(name):
    """Separa uma marca em: chave exata, nome base e formato da garrafa em CL.
    'BAILEYS 12X70CL' e 'BAILEYS 0.7L' -> base 'BAILEYS', 70 cl."""
    s = re.sub(r"(\d),(\d)", r"\1.\2", clean(name))
    exact = re.sub(r"[^A-Z0-9.]", "", re.sub(r"(?<![\w.])0+(\d+\s*X)", r"\1", s))
    size, rest = None, s
    m = _SIZE_PACK.search(s)
    if m:
        size, rest = _cl(m.group(2), m.group(3)), s[:m.start()] + " " + s[m.end():]
    else:
        m = _SIZE_ONLY.search(s)
        if m:
            size, rest = _cl(m.group(1), m.group(2)), s[:m.start()] + " " + s[m.end():]
    rest = _STRAY_PACK.sub(" ", rest)
    return {"exact": exact, "base": re.sub(r"[^A-Z0-9]+", "", rest), "size": size}


class BrandIndex:
    """Indice das marcas do ficheiro de dados."""

    def __init__(self, names):
        self.by_clean, self.by_exact, self.by_fmt = {}, defaultdict(list), defaultdict(list)
        for n in names:
            p = parse_brand(n)
            self.by_clean[clean(n)] = n
            self.by_exact[p["exact"]].append(n)
            if p["size"] is not None:
                self.by_fmt[(p["base"], p["size"])].append(n)

    def match(self, name, aliases):
        """-> (marca_dados | None, como). como: alias | exata | formato | motivo da falha."""
        key = clean(name)
        if key in aliases:
            tgt = self.by_clean.get(clean(aliases[key]))
            return (tgt, "alias") if tgt else (None, "alias sem destino nos dados")
        p = parse_brand(name)
        hits = self.by_exact.get(p["exact"], [])
        if len(hits) == 1:
            return hits[0], "exata"
        if len(hits) > 1:
            return None, "ambigua: " + " | ".join(hits)
        if p["size"] is not None:
            hits = self.by_fmt.get((p["base"], p["size"]), [])
            if len(hits) == 1:
                return hits[0], "formato"
            if len(hits) > 1:
                return None, "ambigua: " + " | ".join(hits)
        return None, "sem candidato nos dados"


# --------------------------------------------------------------------------- aliases
def load_aliases(path=ALIASES_FILE):
    """aliases.xlsx: folha 'Marcas' e folha 'Clientes', col A = nome no ficheiro principal,
    col B = nome no ficheiro de dados. Criado vazio se nao existir."""
    brands, custs = {}, {}
    if not os.path.exists(path):
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Marcas"
        ws.append(["Marca no ficheiro principal (Marca ON TRADE)", "Marca no ficheiro de dados (Sell Out EU)"])
        ws = wb.create_sheet("Clientes")
        ws.append(["Cliente no ficheiro principal (Customer)", "Cliente no ficheiro de dados (cabecalho)"])
        for w in wb.worksheets:
            w.column_dimensions["A"].width = w.column_dimensions["B"].width = 48
        wb.save(path)
        return brands, custs
    wb = openpyxl.load_workbook(path, data_only=True)
    for name, target, fn in (("Marcas", brands, clean), ("Clientes", custs, ckey)):
        if name in wb.sheetnames:
            for a, b in wb[name].iter_rows(min_row=2, max_col=2, values_only=True):
                if a and b:
                    target[fn(a)] = fn(b) if name == "Clientes" else str(b)
    return brands, custs


# --------------------------------------------------------------------------- leitura
def _find_sheet(wb, wanted):
    for n in wb.sheetnames:
        if clean(n) == clean(wanted):
            return wb[n]
    for n in wb.sheetnames:
        if clean(wanted) in clean(n):
            return wb[n]
    return None


def read_main(path):
    wb = openpyxl.load_workbook(path, data_only=True)
    ws = _find_sheet(wb, "Base Sell Out")
    if ws is None:
        raise ValueError("Nao encontrei a aba 'Base Sell Out' no ficheiro principal. Abas: %s" % wb.sheetnames)
    rows = [list(r) for r in ws.iter_rows(values_only=True)]
    wb.close()

    hdr = next((i for i, r in enumerate(rows[:30]) if "CUSTOMER" in [clean(v) for v in r if v is not None]), 0)
    header = rows[hdr]
    cl = [clean(v) if v is not None else "" for v in header]
    cust_col = cl.index("CUSTOMER") if "CUSTOMER" in cl else 3                      # coluna D
    brand_col = next((j for j, v in enumerate(cl) if "MARCA" in v and "TRADE" in v), 2)  # coluna C

    period_cols, warnings = {}, []
    for j, v in enumerate(cl):
        fp = find_period(v) if v else None
        if fp and "SELL" in v and "OUT" in v:
            if fp[0] in period_cols:
                warnings.append("Coluna duplicada para %s (%s); mantida a primeira." %
                                (plabel(fp[0]), get_column_letter(j + 1)))
            else:
                period_cols[fp[0]] = j + 1                                           # 1-based

    items = []
    for i in range(hdr + 1, len(rows)):
        r = rows[i]
        b = r[brand_col] if brand_col < len(r) else None
        c = r[cust_col] if cust_col < len(r) else None
        if b is not None and c is not None and str(b).strip() and str(c).strip():
            items.append((i + 1, str(b).strip(), str(c).strip()))
    return {"items": items, "period_cols": period_cols, "warnings": warnings,
            "brand_col": brand_col + 1, "cust_col": cust_col + 1, "header_row": hdr + 1}


def _num(v):
    if v is None or (isinstance(v, str) and not v.strip()):
        return 0.0, False
    if isinstance(v, (int, float)):
        return float(v), False
    try:
        return float(str(v).strip().replace(" ", "").replace(",", ".")), False
    except ValueError:
        return 0.0, True


def read_source(path, ask_period=None, log=print):
    """Le 'Sell Out EU'. Devolve data[period][marca][chave_cliente] = quantidade."""
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    ws = _find_sheet(wb, "Sell Out EU")
    if ws is None:
        raise ValueError("Nao encontrei o separador 'Sell Out EU' em %s. Separadores: %s" %
                         (os.path.basename(path), wb.sheetnames))
    rows = [list(r) for r in ws.iter_rows(values_only=True)]
    wb.close()

    heads = [(i, next(j for j, v in enumerate(r) if v is not None and clean(v) == "MARCA"))
             for i, r in enumerate(rows) if any(v is not None and clean(v) == "MARCA" for v in r)]
    if not heads:
        raise ValueError("Nao encontrei a celula de cabecalho 'MARCA' em %s." % os.path.basename(path))

    file_period = [None, False]                   # [periodo, ja_tentado]

    def fallback():
        if not file_period[1]:
            file_period[1] = True
            fp = find_period_filename(path)
            if fp:
                file_period[0] = fp[0]
            elif ask_period:
                txt = ask_period(os.path.basename(path))
                fp = find_period(txt) if txt else None
                file_period[0] = fp[0] if fp else None
        return file_period[0]

    data = defaultdict(lambda: defaultdict(lambda: defaultdict(float)))
    cust_in_period = defaultdict(set)
    customers, nonnum = {}, 0

    for n, (hi, bc) in enumerate(heads):
        end = heads[n + 1][0] if n + 1 < len(heads) else len(rows)
        header = rows[hi]

        def label_above(j):
            for k in (1, 2, 3):
                if hi - k < 0:
                    break
                r = rows[hi - k]
                for jj in range(min(j, len(r) - 1), bc, -1):
                    if r[jj] is not None and str(r[jj]).strip():
                        fp = find_period(r[jj])
                        if fp:
                            return fp[0]
                        break
            return None

        cols = []                                  # (j, cliente_exibicao, periodo|None)
        for j in range(bc + 1, len(header)):
            h = header[j]
            if h is None or not str(h).strip():
                continue
            fp = find_period(h) if isinstance(h, str) else None
            if fp:
                name = (str(h)[:0] + clean(h)[:fp[1][0]] + " " + clean(h)[fp[1][1]:]).strip(" -_/|")
                cols.append((j, name, fp[0]))
            else:
                cols.append((j, str(h).strip(), label_above(j)))
        if any(p is None for _, _, p in cols):
            fb = fallback()
            if fb is None:
                raise ValueError("Nao consegui descobrir o periodo (Pxx FYyy) de alguns dados em %s." %
                                 os.path.basename(path))
            cols = [(j, nm, p or fb) for j, nm, p in cols]

        for j, nm, p in cols:
            customers.setdefault(ckey(nm), nm)
            cust_in_period[p].add(ckey(nm))
        for r in rows[hi + 1:end]:
            b = r[bc] if bc < len(r) else None
            if b is None or not str(b).strip() or clean(b).startswith("TOTAL"):
                continue
            b = str(b).strip()
            for j, nm, p in cols:
                v, bad = _num(r[j] if j < len(r) else None)
                nonnum += bad
                data[p][b][ckey(nm)] += v

    log("  %s: %d periodo(s) [%s], %d clientes" % (
        os.path.basename(path), len(data), ", ".join(plabel(p) for p in sorted(data)), len(customers)))
    if nonnum:
        log("  Aviso: %d celulas nao numericas foram tratadas como 0." % nonnum)
    return data, cust_in_period, customers


# --------------------------------------------------------------------------- escrita (XML)
def _sheet_xml_path(zf, sheet_name):
    wbx = etree.fromstring(zf.read("xl/workbook.xml"))
    rid = next((s.get("{%s}id" % REL_NS) for s in wbx.find("{%s}sheets" % NS)
                if clean(s.get("name")) == clean(sheet_name)), None)
    rels = etree.fromstring(zf.read("xl/_rels/workbook.xml.rels"))
    target = next(r.get("Target") for r in rels if r.get("Id") == rid)
    return target[1:] if target.startswith("/") else "xl/" + target


def patch_workbook(src, dst, sheet_name, cells):
    """Escreve numeros em `cells` {(linha, coluna): valor} na folha indicada, sem tocar no resto."""
    written = skipped = 0
    with zipfile.ZipFile(src) as zin:
        spath = _sheet_xml_path(zin, sheet_name)
        root = etree.fromstring(zin.read(spath), parser=etree.XMLParser(huge_tree=True))
        sd = root.find("{%s}sheetData" % NS)
        rows = {int(r.get("r")): r for r in sd}
        by_row = defaultdict(dict)
        for (r, c), v in cells.items():
            by_row[r][c] = v

        for r in sorted(by_row):
            row = rows.get(r)
            if row is None:
                row = etree.Element("{%s}row" % NS)
                row.set("r", str(r))
                pos = next((i for i, el in enumerate(sd) if int(el.get("r")) > r), None)
                sd.insert(pos, row) if pos is not None else sd.append(row)
                rows[r] = row
            row.attrib.pop("spans", None)
            existing = {column_index_from_string(re.match(r"[A-Z]+", c.get("r")).group()): c for c in row}
            for col in sorted(by_row[r]):
                c = existing.get(col)
                if c is None:
                    c = etree.Element("{%s}c" % NS)
                    c.set("r", "%s%d" % (get_column_letter(col), r))
                    pos = next((i for i, el in enumerate(row)
                                if column_index_from_string(re.match(r"[A-Z]+", el.get("r")).group()) > col), None)
                    row.insert(pos, c) if pos is not None else row.append(c)
                if c.find("{%s}f" % NS) is not None:      # nunca sobrescrever formulas
                    skipped += 1
                    continue
                for ch in list(c):
                    c.remove(ch)
                c.attrib.pop("t", None)
                etree.SubElement(c, "{%s}v" % NS).text = format(by_row[r][col], ".15g")
                written += 1

        wbxml = zin.read("xl/workbook.xml").decode("utf-8")
        if re.search(r"<calcPr\b", wbxml):
            if "fullCalcOnLoad" in wbxml:
                wbxml = re.sub(r'fullCalcOnLoad="[^"]*"', 'fullCalcOnLoad="1"', wbxml)
            else:
                wbxml = re.sub(r"<calcPr\b", '<calcPr fullCalcOnLoad="1"', wbxml, count=1)
        else:
            m = re.search(r"<(oleSize|customWorkbookViews|pivotCaches|smartTagPr|smartTagTypes|webPublishing|"
                          r"fileRecoveryPr|webPublishObjects|extLst)\b", wbxml)
            ins = '<calcPr fullCalcOnLoad="1"/>'
            wbxml = (wbxml[:m.start()] + ins + wbxml[m.start():]) if m else wbxml.replace("</workbook>", ins + "</workbook>")

        with zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                payload = zin.read(item.filename)
                if item.filename == spath:
                    payload = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
                elif item.filename == "xl/workbook.xml":
                    payload = wbxml.encode("utf-8")
                zout.writestr(item, payload, compress_type=zipfile.ZIP_DEFLATED)
    return written, skipped


# --------------------------------------------------------------------------- motor
def preencher(main_path, data_paths, out_path=None, ask_period=None, log=print):
    out_path = out_path or os.path.splitext(main_path)[0] + "_preenchido.xlsx"
    if os.path.abspath(out_path) == os.path.abspath(main_path):
        raise ValueError("O ficheiro de saida nao pode ser o ficheiro principal.")

    log("A ler o ficheiro principal...")
    main = read_main(main_path)
    for w in main["warnings"]:
        log("  Aviso: " + w)
    log("  %d linhas (marca x cliente), %d colunas de periodo (%s a %s)" % (
        len(main["items"]), len(main["period_cols"]),
        plabel(min(main["period_cols"])) if main["period_cols"] else "-",
        plabel(max(main["period_cols"])) if main["period_cols"] else "-"))

    log("A ler o(s) ficheiro(s) de dados...")
    data, cust_in_period, src_customers, src_brands = {}, defaultdict(set), {}, set()
    for p in data_paths:
        d, cip, cust = read_source(p, ask_period, log)
        for per, brands in d.items():
            if per in data:
                log("  Aviso: %s aparece em mais de um ficheiro; os valores do ultimo prevalecem." % plabel(per))
            data.setdefault(per, {})
            for b, cs in brands.items():
                data[per].setdefault(b, {}).update(cs)
                src_brands.add(b)
        for per, s in cip.items():
            cust_in_period[per] |= s
        src_customers.update(cust)

    alias_brands, alias_custs = load_aliases()
    index = BrandIndex(sorted(src_brands))

    brand_res = {b: index.match(b, alias_brands) for b in {i[1] for i in main["items"]}}
    cust_res = {}
    for c in {i[2] for i in main["items"]}:
        k = alias_custs.get(ckey(c), ckey(c))
        cust_res[c] = k if k in src_customers else None

    periods = sorted(p for p in main["period_cols"] if p in data)
    no_data = sorted(p for p in main["period_cols"] if p not in data)
    no_col = sorted(p for p in data if p not in main["period_cols"])

    cells, rows_ok = {}, set()
    miss_brand, miss_cust = defaultdict(int), defaultdict(int)
    for row, b, c in main["items"]:
        sb, _ = brand_res[b]
        sc = cust_res[c]
        if sb is None:
            miss_brand[b] += 1
        if sc is None:
            miss_cust[c] += 1
        if sb is None or sc is None:
            continue
        for per in periods:
            if sc in cust_in_period[per]:
                cells[(row, main["period_cols"][per])] = data[per].get(sb, {}).get(sc, 0.0)
                rows_ok.add(row)

    log("A escrever %d celulas..." % len(cells))
    written, skipped = patch_workbook(main_path, out_path, "Base Sell Out", cells)

    rep = os.path.splitext(out_path)[0] + "_relatorio.xlsx"
    _write_report(rep, main, brand_res, cust_res, miss_brand, miss_cust, periods, no_data, no_col,
                  written, skipped, len(rows_ok))

    log("")
    log("Concluido: %d celulas preenchidas em %d linhas de %d." % (written, len(rows_ok), len(main["items"])))
    log("  Periodos preenchidos: %s" % (", ".join(plabel(p) for p in periods) or "nenhum"))
    if no_data:
        log("  %d colunas sem dados na origem, nao alteradas (%s a %s). Lista no relatorio." % (
            len(no_data), plabel(no_data[0]), plabel(no_data[-1])))
    if no_col:
        log("  Periodos nos dados sem coluna no principal: %s" % ", ".join(plabel(p) for p in no_col))
    log("  Marcas sem correspondencia: %d | Clientes sem correspondencia: %d" % (len(miss_brand), len(miss_cust)))
    if skipped:
        log("  %d celulas com formula foram ignoradas." % skipped)
    log("Ficheiro: " + out_path)
    log("Relatorio: " + rep)
    log("Nota: se o ficheiro tiver tabelas dinamicas, use Dados > Atualizar tudo.")
    return out_path, rep


def _write_report(path, main, brand_res, cust_res, miss_brand, miss_cust, periods, no_data, no_col,
                  written, skipped, rows_ok):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Resumo"
    for line in (
        ["Linhas na Base Sell Out", len(main["items"])],
        ["Linhas preenchidas", rows_ok],
        ["Celulas escritas", written],
        ["Celulas com formula ignoradas", skipped],
        ["Periodos preenchidos", ", ".join(plabel(p) for p in periods)],
        ["Colunas sem dados na origem (nao alteradas)", ", ".join(plabel(p) for p in no_data)],
        ["Periodos nos dados sem coluna no principal", ", ".join(plabel(p) for p in no_col)],
        ["Marcas sem correspondencia", len(miss_brand)],
        ["Clientes sem correspondencia", len(miss_cust)],
    ):
        ws.append(line)
    ws.column_dimensions["A"].width, ws.column_dimensions["B"].width = 46, 60

    ws = wb.create_sheet("Marcas sem correspondencia")
    ws.append(["Marca no principal", "Linhas afetadas", "Motivo", "Marca nos dados (preencher e copiar p/ aliases.xlsx)"])
    for b, n in sorted(miss_brand.items()):
        ws.append([b, n, brand_res[b][1], ""])

    ws = wb.create_sheet("Clientes sem correspondencia")
    ws.append(["Cliente no principal", "Linhas afetadas", "Cliente nos dados (preencher e copiar p/ aliases.xlsx)"])
    for c, n in sorted(miss_cust.items()):
        ws.append([c, n, ""])

    ws = wb.create_sheet("Correspondencias por formato")
    ws.append(["Marca no principal", "Marca nos dados", "Criterio"])
    for b, (sb, how) in sorted(brand_res.items()):
        if sb and how in ("formato", "alias"):
            ws.append([b, sb, how])
    for w in wb.worksheets[1:]:
        for col in "ABCD":
            w.column_dimensions[col].width = 44
    wb.save(path)


# --------------------------------------------------------------------------- interface
def run_gui_basic():
    import tkinter as tk
    from tkinter import filedialog, messagebox, simpledialog, scrolledtext

    root = tk.Tk()
    root.title("Sell Out - Preenchimento automatico")
    root.geometry("760x520")
    main_var = tk.StringVar()

    tk.Label(root, text="1) Ficheiro principal (.xlsx com a aba 'Base Sell Out')", anchor="w").pack(fill="x", padx=10, pady=(10, 0))
    f = tk.Frame(root); f.pack(fill="x", padx=10)
    tk.Entry(f, textvariable=main_var).pack(side="left", fill="x", expand=True)
    tk.Button(f, text="Escolher...", command=lambda: main_var.set(
        filedialog.askopenfilename(filetypes=[("Excel", "*.xlsx")]) or main_var.get())).pack(side="left", padx=5)

    tk.Label(root, text="2) Ficheiro(s) com os dados (separador 'Sell Out EU')", anchor="w").pack(fill="x", padx=10, pady=(10, 0))
    f2 = tk.Frame(root); f2.pack(fill="x", padx=10)
    lb = tk.Listbox(f2, height=4)
    lb.pack(side="left", fill="x", expand=True)
    fb = tk.Frame(f2); fb.pack(side="left", padx=5)

    def add():
        for p in filedialog.askopenfilenames(filetypes=[("Excel", "*.xlsx")]):
            if p not in lb.get(0, "end"):
                lb.insert("end", p)

    tk.Button(fb, text="Adicionar...", command=add).pack(fill="x")
    tk.Button(fb, text="Remover", command=lambda: [lb.delete(i) for i in reversed(lb.curselection())]).pack(fill="x", pady=2)

    out = scrolledtext.ScrolledText(root, height=16, state="disabled")

    def log(msg):
        out.configure(state="normal"); out.insert("end", msg + "\n"); out.see("end")
        out.configure(state="disabled"); root.update()

    def go():
        if not main_var.get() or not lb.size():
            messagebox.showwarning("Falta ficheiro", "Escolha o ficheiro principal e pelo menos um ficheiro de dados.")
            return
        btn.configure(state="disabled")
        try:
            preencher(main_var.get(), list(lb.get(0, "end")), ask_period=lambda name: simpledialog.askstring(
                "Periodo", "Nao encontrei o periodo em '%s'.\nIndique-o (ex.: P05 FY27):" % name, parent=root), log=log)
            messagebox.showinfo("Concluido", "Ficheiro preenchido. Veja o relatorio para os itens sem correspondencia.")
        except Exception as e:  # noqa
            log("ERRO: %s" % e)
            messagebox.showerror("Erro", str(e))
        finally:
            btn.configure(state="normal")

    btn = tk.Button(root, text="3) Preencher", command=go, height=2, bg="#8b0000", fg="white")
    btn.pack(fill="x", padx=10, pady=10)
    out.pack(fill="both", expand=True, padx=10, pady=(0, 10))
    root.mainloop()



THEME = dict(bg="#0B1530", card="#121F42", line="#27407A", tx="#EAF2FF", mu="#9FB3D9",
             ac="#22D3EE", ac2="#38BDF8", dark="#06122B", log="#081028")


def make_logo(size=256):
    """Cubo isometrico 3D com barras de grafico (desenhado em codigo, sem ficheiros externos)."""
    from PIL import Image, ImageDraw
    k = 4
    S = size * k
    sc = S / 108.0
    img = Image.new("RGBA", (S, S), (0, 0, 0, 0))
    d = ImageDraw.Draw(img)

    def P(pts):
        return [((x + 4) * sc, y * sc) for x, y in pts]

    faces = [([(50, 6), (92, 30), (50, 54), (8, 30)], "#67E8F9"),
             ([(8, 30), (50, 54), (50, 102), (8, 78)], "#0891B2"),
             ([(92, 30), (50, 54), (50, 102), (92, 78)], "#0E4F7C")]
    for pts, col in faces:
        p = P(pts)
        d.polygon(p, fill=col)
        d.line(p + [p[0]], fill="#A5F3FC", width=max(2, int(2.5 * sc)), joint="curve")
    for x, y0, y1 in ((22, 70, 58), (32, 74, 48), (42, 80, 62)):
        d.line(P([(x, y0), (x, y1)]), fill="#A5F3FC", width=int(5 * sc))
    return img.resize((size, size), Image.LANCZOS)


def run_gui():
    """Interface moderna (tema Ocean Neon). Sem customtkinter/pillow usa a versao simples."""
    try:
        import customtkinter as ctk
        from PIL import ImageTk
    except ImportError:
        print("Para o tema moderno: pip install customtkinter pillow  (a abrir a versao simples)")
        return run_gui_basic()
    import threading
    import queue
    import subprocess
    import tkinter as tk
    import tkinter.font as tkfont
    from tkinter import filedialog, messagebox

    C = THEME
    ctk.set_appearance_mode("dark")
    root = ctk.CTk()
    root.title("Sell Out - Preenchimento automático")
    root.geometry("840x700")
    root.minsize(760, 620)
    root.configure(fg_color=C["bg"])
    fam = "Montserrat" if "Montserrat" in tkfont.families() else "Segoe UI"

    def F(size=13, bold=False):
        return ctk.CTkFont(family=fam, size=size, weight="bold" if bold else "normal")

    logo = make_logo(256)
    icon = ImageTk.PhotoImage(logo.resize((64, 64)))
    root.after(300, lambda: root.iconphoto(True, icon))

    head = ctk.CTkFrame(root, fg_color="transparent")
    head.pack(fill="x", padx=28, pady=(22, 10))
    ctk.CTkLabel(head, text="", image=ctk.CTkImage(light_image=logo, dark_image=logo, size=(56, 56))).pack(side="left")
    t = ctk.CTkFrame(head, fg_color="transparent")
    t.pack(side="left", padx=14)
    ctk.CTkLabel(t, text="Sell Out", font=F(26, True), text_color=C["tx"]).pack(anchor="w")
    ctk.CTkLabel(t, text="Preenchimento automático", font=F(13), text_color=C["mu"]).pack(anchor="w")

    def card(title):
        fr = ctk.CTkFrame(root, fg_color=C["card"], border_width=1, border_color=C["line"], corner_radius=14)
        fr.pack(fill="x", padx=28, pady=6)
        ctk.CTkLabel(fr, text=title, font=F(12, True), text_color=C["ac"]).pack(anchor="w", padx=16, pady=(12, 6))
        return fr

    def outline_btn(parent, text, cmd):
        return ctk.CTkButton(parent, text=text, command=cmd, width=116, height=36, corner_radius=8,
                             fg_color="transparent", border_width=1, border_color=C["ac"], text_color=C["ac"],
                             hover_color=C["line"], font=F(13, True))

    main_var = tk.StringVar()
    c1 = card("1 · FICHEIRO PRINCIPAL (aba 'Base Sell Out')")
    r1 = ctk.CTkFrame(c1, fg_color="transparent")
    r1.pack(fill="x", padx=16, pady=(0, 14))
    ctk.CTkEntry(r1, textvariable=main_var, height=36, corner_radius=8, fg_color=C["log"], border_color=C["line"],
                 text_color=C["tx"], font=F(12)).pack(side="left", fill="x", expand=True)
    outline_btn(r1, "Escolher…", lambda: main_var.set(
        filedialog.askopenfilename(filetypes=[("Excel", "*.xlsx")]) or main_var.get())).pack(side="left", padx=(10, 0))

    c2 = card("2 · FICHEIROS DE DADOS (separador 'Sell Out EU')")
    r2 = ctk.CTkFrame(c2, fg_color="transparent")
    r2.pack(fill="x", padx=16, pady=(0, 14))
    lb = tk.Listbox(r2, height=4, bg=C["log"], fg=C["tx"], selectbackground=C["line"], selectforeground=C["tx"],
                    highlightthickness=1, highlightbackground=C["line"], highlightcolor=C["ac"], relief="flat",
                    borderwidth=0, font=(fam, 10), activestyle="none", selectmode="extended")
    lb.pack(side="left", fill="x", expand=True)
    bf = ctk.CTkFrame(r2, fg_color="transparent")
    bf.pack(side="left", padx=(10, 0))

    def add():
        for p in filedialog.askopenfilenames(filetypes=[("Excel", "*.xlsx")]):
            if p not in lb.get(0, "end"):
                lb.insert("end", p)

    outline_btn(bf, "Adicionar…", add).pack()
    outline_btn(bf, "Remover", lambda: [lb.delete(i) for i in reversed(lb.curselection())]).pack(pady=(6, 0))

    q = queue.Queue()
    state = {"rep": None}

    box = ctk.CTkTextbox(root, fg_color=C["log"], border_width=1, border_color=C["line"], corner_radius=12,
                         text_color=C["mu"], font=("Consolas", 12), state="disabled")
    tb = box._textbox
    tb.tag_config("ok", foreground="#34D399")
    tb.tag_config("warn", foreground="#FBBF24")
    tb.tag_config("err", foreground="#F87171")

    def write(msg):
        tag = ("err" if msg.startswith("ERRO") else "warn" if "Aviso" in msg else
               "ok" if msg.startswith(("Concluido", "Ficheiro:", "Relatorio:")) else None)
        box.configure(state="normal")
        tb.insert("end", msg + "\n", (tag,) if tag else ())
        tb.see("end")
        box.configure(state="disabled")

    def ask_period(name):
        ev, res = threading.Event(), {}

        def show():
            dlg = ctk.CTkInputDialog(text="Não encontrei o período em '%s'.\nIndique-o (ex.: P05 FY27):" % name,
                                     title="Período")
            res["v"] = dlg.get_input()
            ev.set()

        q.put(("call", show))
        ev.wait()
        return res.get("v")

    def worker(main, files):
        try:
            _, rep = preencher(main, files, ask_period=ask_period, log=lambda m: q.put(("log", m)))
            q.put(("done", rep))
        except Exception as e:  # noqa
            q.put(("error", str(e)))

    def finish(ok, val):
        pb.stop()
        pb.configure(mode="determinate")
        pb.set(1 if ok else 0)
        run_btn.configure(state="normal")
        if ok:
            state["rep"] = val
            open_btn.configure(state="normal")
            messagebox.showinfo("Concluído", "Ficheiro preenchido. Veja o relatório para os itens sem correspondência.")
        else:
            messagebox.showerror("Erro", val)

    def poll():
        try:
            while True:
                kind, val = q.get_nowait()
                if kind == "log":
                    write(val)
                elif kind == "call":
                    val()
                elif kind == "done":
                    finish(True, val)
                elif kind == "error":
                    write("ERRO: " + val)
                    finish(False, val)
        except queue.Empty:
            pass
        root.after(100, poll)

    def go():
        if not main_var.get() or not lb.size():
            messagebox.showwarning("Falta ficheiro", "Escolha o ficheiro principal e pelo menos um ficheiro de dados.")
            return
        run_btn.configure(state="disabled")
        open_btn.configure(state="disabled")
        pb.configure(mode="indeterminate")
        pb.start()
        threading.Thread(target=worker, args=(main_var.get(), list(lb.get(0, "end"))), daemon=True).start()

    def open_report():
        p = state["rep"]
        if p and os.path.exists(p):
            os.startfile(p) if hasattr(os, "startfile") else subprocess.Popen(["xdg-open", p])

    run_btn = ctk.CTkButton(root, text="3 · PREENCHER", height=52, corner_radius=12, fg_color=C["ac"],
                            hover_color=C["ac2"], text_color=C["dark"], font=F(16, True), command=go)
    run_btn.pack(fill="x", padx=28, pady=(12, 8))
    pb = ctk.CTkProgressBar(root, mode="determinate", progress_color=C["ac"], fg_color=C["line"], height=6)
    pb.set(0)
    pb.pack(fill="x", padx=28, pady=(0, 8))
    box.pack(fill="both", expand=True, padx=28, pady=(0, 8))
    open_btn = outline_btn(root, "Abrir relatório", open_report)
    open_btn.configure(state="disabled")
    open_btn.pack(anchor="e", padx=28, pady=(0, 16))

    root.after(100, poll)
    root.mainloop()


if __name__ == "__main__":
    if len(sys.argv) >= 3:
        preencher(sys.argv[1], sys.argv[2:], ask_period=lambda n: input("Periodo de '%s' (ex.: P05 FY27): " % n))
    else:
        run_gui()
