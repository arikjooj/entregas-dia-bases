# -*- coding: utf-8 -*-
"""
RAIO-X DAS ENTREGAS — entregador → destinatário → remessas, separado por DIA
=============================================================================
Lê a exportação "carta de porte de entrega" do JMS (.xlsx ou .csv) e monta a tabela dinâmica:
  Responsável pela entrega  →  Destinatário  →  remessas (clique para abrir)
O dia vem do "Horário de entrega". Tudo roda no seu computador: o arquivo não vai para lugar nenhum.

Rodar sem .exe:  py raiox_entregas.py         (só precisa do openpyxl: py -m pip install openpyxl)
"""
from __future__ import annotations

import os
import re
import sys
import threading
import time
import unicodedata
from collections import defaultdict
from datetime import datetime
from pathlib import Path

VERSAO = "1.3"
TITULO = "Raio-X das Entregas"
DOWNLOADS = Path.home() / "Downloads"

# nomes de coluna aceitos (comparação "espremida": sem acento, espaço ou símbolo, minúsculo)
COLUNAS = {
    "entregador": ["responsavelpelaentrega", "entregador", "responsavelentrega", "operadordeentrega"],
    "destinatario": ["destinatario", "nomedodestinatario", "recebedor"],
    "remessa": ["numerodepedidojms", "numerodaremessa", "remessa", "numerodacartadeporte", "waybill"],
    "horario": ["horariodeentrega", "horariodaentrega", "datadeentrega", "horariodeassinatura", "datadaassinatura"],
}
EXTRAS = ["basedeentrega", "cepdestino", "distritodestinatario", "cidadedestino", "statusdaremessa", "tipodeassinatura"]
SEM_DIA = "(sem horário)"


def espremer(t) -> str:
    t = unicodedata.normalize("NFKD", str(t or ""))
    return re.sub(r"[^a-z0-9]", "", "".join(c for c in t if not unicodedata.combining(c)).lower())


# ============================================================ LEITURA (só biblioteca padrão: sem pandas/numpy = sem DLL estranha)
NS_REL = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"
FORMATOS_DATA = ("%Y-%m-%d %H:%M:%S", "%Y-%m-%d %H:%M", "%Y-%m-%d", "%d/%m/%Y %H:%M:%S", "%d/%m/%Y %H:%M", "%d/%m/%Y",
                 "%Y/%m/%d %H:%M:%S", "%Y/%m/%d", "%d-%m-%Y %H:%M:%S", "%d-%m-%Y")


def _col_idx(ref: str) -> int:
    n = 0
    for ch in ref:
        if "A" <= ch <= "Z":
            n = n * 26 + ord(ch) - 64
        else:
            break
    return n - 1


def _xml_expat(arquivo_zip, nome, inicio, fim, texto):
    import xml.parsers.expat
    px = xml.parsers.expat.ParserCreate()
    px.buffer_text = True
    px.StartElementHandler, px.EndElementHandler, px.CharacterDataHandler = inicio, fim, texto
    with arquivo_zip.open(nome) as f:
        px.ParseFile(f)


def _strings(z) -> list:
    """sharedStrings.xml -> lista (cada <si> pode ter vários <t>)."""
    if "xl/sharedStrings.xml" not in z.namelist():
        return []
    out, buf, dentro_t = [], [], [False]

    def ini(tag, at):
        if tag.endswith("si"):
            buf.clear()
        elif tag.endswith("t") and not tag.endswith("rPh"):
            dentro_t[0] = True

    def fim(tag):
        if tag.endswith("si"):
            out.append("".join(buf))
        elif tag.endswith("t"):
            dentro_t[0] = False

    def txt(s):
        if dentro_t[0]:
            buf.append(s)
    _xml_expat(z, "xl/sharedStrings.xml", ini, fim, txt)
    return out


def _abas_xlsx(z) -> list:
    """Caminhos das abas na ordem do arquivo."""
    import xml.etree.ElementTree as ET
    try:
        rels = {r.get("Id"): r.get("Target") for r in ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))}
        abas = []
        for s in ET.fromstring(z.read("xl/workbook.xml")).iter():
            if s.tag.endswith("}sheet"):
                alvo = rels.get(s.get(NS_REL), "")
                alvo = alvo.lstrip("/") if alvo.startswith("/") else "xl/" + alvo
                abas.append(alvo.replace("xl/xl/", "xl/"))
        if abas:
            return abas
    except Exception:
        pass
    return sorted(n for n in z.namelist() if n.startswith("xl/worksheets/sheet") and n.endswith(".xml"))


_RE_CEL = re.compile(r'<c r="([A-Z]+)(\d+)"([^>]*?)(?:/>|>(.*?)</c>)', re.S)
_RE_VAL = re.compile(r"<v>(.*?)</v>|<t[^>]*>(.*?)</t>", re.S)
_RE_TIPO = re.compile(r't="(\w+)"')


def _letra(i: int) -> str:
    s = ""
    i += 1
    while i:
        i, r = divmod(i - 1, 26)
        s = chr(65 + r) + s
    return s


_RE_T = re.compile(r"<t[^>]*>(.*?)</t>", re.S)


def _valor(attrs, inner, ss):
    if not inner:
        return ""
    if inner.startswith("<v>") and inner.endswith("</v>"):     # caminho comum: número ou índice de texto
        v = inner[3:-4]
    else:
        m = _RE_VAL.search(inner)
        if not m:
            return ""
        v = m.group(1) if m.group(1) is not None else "".join(_RE_T.findall(inner))
    if 't="s"' in attrs:
        return ss[int(v)] if v else ""
    if "&" in v:
        import html
        v = html.unescape(v)
    return v


def _aba_rapida(z, aba, ss, colunas_uteis):
    """Leitura rápida por expressão regular: acha o cabeçalho e depois só pega as células das colunas úteis.
    Devolve None se o arquivo não tiver o formato esperado (aí cai no leitor completo)."""
    with z.open(aba) as f:
        bruto = f.read().decode("utf-8")
    linhas, quer, pat = {}, None, _RE_CEL
    for m in _RE_CEL.finditer(bruto):          # 1) cabeçalho: lê tudo até achar
        col, lin = _col_idx(m.group(1)), int(m.group(2))
        if lin > 11:
            break
        linhas.setdefault(lin, {})[col] = _valor(m.group(3), m.group(4), ss)
    if not linhas:
        return None
    ordem = sorted(linhas)
    for k in range(len(ordem)):
        quer = colunas_uteis([[linhas[ordem[j]].get(i, "") for i in range(max(linhas[ordem[j]]) + 1)] for j in range(k + 1)])
        if quer:
            break
    if not quer:
        return None
    pat = re.compile(r'<c r="(' + "|".join(_letra(i) for i in sorted(quer)) + r')(\d+)"([^>]*?)(?:/>|>(.*?)</c>)', re.S)
    linhas = {}
    for m in pat.finditer(bruto):               # 2) o resto: só as colunas úteis (o regex pula o resto em C)
        linhas.setdefault(int(m.group(2)), {})[_col_idx(m.group(1))] = _valor(m.group(3), m.group(4), ss)
    del bruto
    n = max(quer) + 1
    out = []
    for lin in sorted(linhas):
        d = linhas[lin]
        out.append([d.get(i, "") for i in range(n)])
    return out


def _linhas_xlsx(caminho: Path, avisa, colunas_uteis=lambda linhas: None):
    """Gera cada aba como lista de linhas (listas de texto). Tenta a leitura rápida; se o formato for
    diferente do esperado, lê célula por célula (expat)."""
    import zipfile
    with zipfile.ZipFile(caminho) as z:
        ss = _strings(z)
        abas = _abas_xlsx(z)
        for k, aba in enumerate(abas):
            avisa(10 + int(40 * k / max(1, len(abas))), f"lendo a aba {k + 1} de {len(abas)}...")
            r = None
            try:
                r = _aba_rapida(z, aba, ss, colunas_uteis)
            except Exception:
                r = None
            yield r if r is not None else _aba_completa(z, aba, ss, colunas_uteis)


def _aba_completa(z, aba, ss, colunas_uteis):
    """Leitor célula por célula (expat). Mais lento, mas aceita qualquer .xlsx."""
    if True:
        if True:
            linhas, linha, cel = [], {}, {"tipo": None, "col": 0, "buf": [], "le": False, "quer": True, "ult": -1}
            quer = [None]

            def ini(tag, at):
                t = tag.rsplit("}", 1)[-1]
                if t == "c":
                    r = at.get("r")
                    c = _col_idx(r) if r else cel["ult"] + 1
                    cel["col"] = cel["ult"] = c
                    cel["quer"] = quer[0] is None or c in quer[0]
                    cel["tipo"] = at.get("t")
                    cel["buf"] = []
                elif t in ("v", "t"):
                    cel["le"] = cel["quer"]
                elif t == "row":
                    linha.clear()
                    cel["ult"] = -1

            def fim(tag):
                t = tag.rsplit("}", 1)[-1]
                if t in ("v", "t"):
                    cel["le"] = False
                elif t == "c":
                    if not cel["quer"]:
                        return
                    v = "".join(cel["buf"])
                    if cel["tipo"] == "s" and v:
                        v = ss[int(v)]
                    linha[cel["col"]] = v
                elif t == "row":
                    if linha:
                        lin = [""] * (max(linha) + 1)
                        for i, v in linha.items():
                            lin[i] = v
                        linhas.append(lin)
                        if quer[0] is None and len(linhas) <= 10:
                            quer[0] = colunas_uteis(linhas)

            def txt(s):
                if cel["le"]:
                    cel["buf"].append(s)
            _xml_expat(z, aba, ini, fim, txt)
            return linhas


def _linhas_csv(caminho: Path):
    import csv
    for enc in ("utf-8-sig", "cp1252", "latin-1"):
        try:
            txt = caminho.read_text(encoding=enc)
            break
        except UnicodeDecodeError:
            continue
    try:
        dialeto = csv.Sniffer().sniff(txt[:20000], delimiters=";,\t|")
    except csv.Error:
        dialeto = csv.excel
    yield list(csv.reader(txt.splitlines(), dialeto))


def _data(v: str):
    """Texto ou número de série do Excel -> datetime (ou None)."""
    v = (v or "").strip()
    if not v:
        return None
    try:
        f = float(v)
        if 20000 < f < 80000:                    # número de série do Excel (dias desde 30/12/1899)
            from datetime import timedelta
            return datetime(1899, 12, 30) + timedelta(days=f)
    except ValueError:
        pass
    v = v.replace("T", " ")[:19]
    for fmt in FORMATOS_DATA:
        try:
            return datetime.strptime(v, fmt)
        except ValueError:
            continue
    return None


def _achar_colunas(cab):
    esp = {}
    for i, c in enumerate(cab):
        esp.setdefault(espremer(c), i)
    achou = {}
    for k, nomes in COLUNAS.items():
        achou[k] = next((esp[n] for n in nomes if n in esp), None)
        if achou[k] is None:   # começa com
            achou[k] = next((i for e, i in esp.items() if any(e.startswith(n) for n in nomes)), None)
    extras = [(cab[esp[e]], esp[e]) for e in EXTRAS if e in esp]
    return achou, extras


def ler_arquivo(caminho: Path, avisa=lambda p, t: None):
    """Lê o arquivo e devolve (linhas, colunas_extras, info). linha = dict com entregador, destinatario, remessa, dia, hora, extras."""
    avisa(5, "abrindo o arquivo...")
    def uteis(linhas):          # assim que aparece o cabeçalho, o leitor passa a ignorar as outras ~40 colunas
        ach, ext = _achar_colunas(linhas[-1])
        if all(ach[k] is not None for k in ("entregador", "destinatario", "remessa")):
            return {i for i in ach.values() if i is not None} | {i for _, i in ext}
        return None
    fonte = _linhas_csv(caminho) if caminho.suffix.lower() in (".csv", ".txt") else _linhas_xlsx(caminho, avisa, uteis)
    linhas, nomes_extras, achou_nomes, cab_visto = [], [], None, None
    for tabela in fonte:
        # cabeçalho = 1ª linha (das 10 primeiras) que tem entregador, destinatário e remessa
        ini = None
        for j, lin in enumerate(tabela[:10]):
            ach, ext = _achar_colunas(lin)
            if all(ach[k] is not None for k in ("entregador", "destinatario", "remessa")):
                ini = j
                break
        if ini is None:
            cab_visto = cab_visto or (tabela[0] if tabela else [])
            continue
        cab = tabela[ini]
        achou_nomes = {k: (cab[i] if i is not None else None) for k, i in ach.items()}
        for n, _ in ext:
            if n not in nomes_extras:
                nomes_extras.append(n)
        ie, id_, ir, ih = ach["entregador"], ach["destinatario"], ach["remessa"], ach["horario"]
        pega = lambda lin, i: lin[i].strip() if i is not None and i < len(lin) else ""
        for lin in tabela[ini + 1:]:
            rem = pega(lin, ir)
            if not rem:
                continue
            dt = _data(pega(lin, ih))
            linhas.append({"entregador": pega(lin, ie) or "(sem entregador)", "destinatario": pega(lin, id_) or "(sem nome)",
                           "remessa": rem, "dia": dt.strftime("%Y-%m-%d") if dt else SEM_DIA,
                           "hora": dt.strftime("%d/%m/%Y %H:%M") if dt else "",
                           "extras": {n: pega(lin, i) for n, i in ext}})
    if achou_nomes is None:
        raise ValueError("Não achei as colunas de entregador, destinatário e remessa.\n\nColunas do arquivo:\n"
                         + ", ".join(map(str, cab_visto or []))[:1500])
    if not linhas:
        raise ValueError("A planilha está vazia.")
    avisa(100, "pronto")
    return linhas, nomes_extras, {"arquivo": caminho.name, "linhas": len(linhas), "colunas": achou_nomes, "extras": nomes_extras}


# ============================================================ GRAVAÇÃO (openpyxl: Python puro, sem DLL)
def gravar_abas(destino: Path, abas, titulo_primeira=None):
    """abas = [(nome, cabecalho, linhas)]. Grava um .xlsx simples com cabeçalho em negrito, filtro e colunas ajustadas."""
    from openpyxl import Workbook
    from openpyxl.styles import Font
    wb = Workbook(); wb.remove(wb.active)
    for k, (nome, cab, linhas) in enumerate(abas):
        ws = wb.create_sheet(nome[:31])
        if titulo_primeira and k == 0:
            ws.append([titulo_primeira]); ws["A1"].font = Font(bold=True, size=12)
        ws.append(cab)
        lin_cab = ws.max_row
        for c in ws[lin_cab]:
            c.font = Font(bold=True)
        for l in linhas:
            ws.append(l)
        ws.freeze_panes = ws.cell(lin_cab + 1, 1)
        larg = [len(str(c)) for c in cab]
        for l in linhas[:300]:
            for i, v in enumerate(l):
                if i < len(larg):
                    larg[i] = max(larg[i], len(str(v if v is not None else "")))
        from openpyxl.utils import get_column_letter
        for i, w in enumerate(larg, 1):
            ws.column_dimensions[get_column_letter(i)].width = min(48, max(10, w + 2))
    wb.save(destino)
    return destino


def montar(linhas, dia=None, minimo=1, busca=""):
    """Agrupa: {entregador: {destinatario: [linhas]}} aplicando filtro de dia, mínimo de remessas por destinatário e busca."""
    b = espremer(busca)
    arv = defaultdict(lambda: defaultdict(list))
    for l in linhas:
        if dia and l["dia"] != dia:
            continue
        arv[l["entregador"]][l["destinatario"]].append(l)
    out = {}
    for e, ds in arv.items():
        ds2 = {d: ls for d, ls in ds.items() if len(ls) >= minimo}
        if b:
            if b in espremer(e):
                pass
            else:
                ds2 = {d: ls for d, ls in ds2.items() if b in espremer(d) or any(b in espremer(x["remessa"]) for x in ls)}
        if ds2:
            out[e] = ds2
    return out


def dias_de(linhas):
    return sorted({l["dia"] for l in linhas}, key=lambda d: (d == SEM_DIA, d))


def exportar_excel(arv, destino: Path, dia_txt: str, extras=()):
    piv, det = [], []
    for e, ds in sorted(arv.items(), key=lambda kv: -sum(len(v) for v in kv[1].values())):
        for d, ls in sorted(ds.items(), key=lambda kv: -len(kv[1])):
            dias = sorted({x["dia"] for x in ls})
            piv.append([e, d, len(ls), len(dias), ", ".join(fmt_dia(x) for x in dias)])
            for x in ls:
                det.append([e, d, x["remessa"], fmt_dia(x["dia"]), x["hora"]] + [x["extras"].get(c, "") for c in extras])
    return gravar_abas(destino, [
        ("Tabela dinâmica", ["Responsável pela entrega", "Destinatário", "Remessas", "Dias diferentes", "Dias"], piv),
        ("Remessas", ["Responsável pela entrega", "Destinatário", "Remessa", "Dia", "Horário de entrega", *extras], det)],
        titulo_primeira=f"{TITULO} — {dia_txt}")


def num_br(s) -> float:
    """'R$ 1,50' / '1.50' / '1.234,56' -> float. Vazio -> 0."""
    s = str(s or "").replace("R$", "").replace(" ", "").strip()
    if not s:
        return 0.0
    if "," in s:
        s = s.replace(".", "").replace(",", ".")
    return float(s)


def reais(v) -> str:
    return ("R$ " + f"{v:,.2f}").replace(",", "X").replace(".", ",").replace("X", ".")


def calcular_custo(arv, valor, novo):
    """Por destinatário, dia a dia: a 1ª remessa do dia paga o valor cheio, as outras do MESMO dia pagam o valor novo.
    Somando os dias: novo = dias × valor + (remessas − dias) × valor novo.   atual = remessas × valor.
    Devolve (linhas_destinatario, linhas_entregador, total)."""
    des, ent = [], []
    for e, ds in arv.items():
        te = {"Responsável pela entrega": e, "Destinatários": 0, "Remessas": 0, "Custo atual": 0.0, "Custo novo": 0.0}
        for d, ls in ds.items():
            rem, dias = len(ls), len({x["dia"] for x in ls})
            atual, nv = valor * rem, dias * valor + (rem - dias) * novo
            des.append({"Responsável pela entrega": e, "Destinatário": d, "Remessas": rem, "Dias": dias,
                        "Custo atual": atual, "Custo novo": nv, "Economia": atual - nv})
            te["Destinatários"] += 1; te["Remessas"] += rem; te["Custo atual"] += atual; te["Custo novo"] += nv
        te["Economia"] = te["Custo atual"] - te["Custo novo"]
        te["Redução"] = te["Economia"] / te["Custo atual"] if te["Custo atual"] else 0.0
        ent.append(te)
    ent.sort(key=lambda r: -r["Economia"])
    des.sort(key=lambda r: (r["Responsável pela entrega"], -r["Economia"]))
    tot = {k: sum(r[k] for r in ent) for k in ("Destinatários", "Remessas", "Custo atual", "Custo novo")}
    tot["Entregadores"] = len(ent)
    tot["Economia"] = tot["Custo atual"] - tot["Custo novo"]
    tot["Redução"] = tot["Economia"] / tot["Custo atual"] if tot["Custo atual"] else 0.0
    return des, ent, tot


def _larguras(ws, minimo=10, maximo=45):
    for col in ws.columns:
        ws.column_dimensions[col[0].column_letter].width = min(maximo, max(minimo, max(len(str(c.value or "")) for c in col[:300]) + 2))


def exportar_calculadora(arv, valor, novo, destino: Path, dia_txt: str):
    """Excel com FÓRMULAS: muda o valor na aba Resumo e tudo recalcula."""
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill
    des, ent, tot = calcular_custo(arv, valor, novo)
    wb = Workbook()
    neg, verde = Font(bold=True), PatternFill("solid", fgColor="E2F4E2")
    moeda, pct = 'R$ #,##0.00', '0.0%'
    r = wb.active; r.title = "Resumo"
    r["A1"] = f"{TITULO} — calculadora de custo ({dia_txt})"; r["A1"].font = Font(bold=True, size=13)
    r["A3"] = "Valor pago por entrega (R$)"; r["B3"] = valor
    r["A4"] = "Valor novo por remessa no mesmo endereço (R$)"; r["B4"] = novo
    for c in ("B3", "B4"):
        r[c].number_format = moeda; r[c].fill = PatternFill("solid", fgColor="FFF4CC"); r[c].font = neg
    r["A5"] = ("Regra: custo atual = remessas × valor  |  custo novo = dias × valor + (remessas − dias) × valor novo "
               "(por destinatário: a 1ª remessa de cada dia paga cheio, as outras do mesmo dia pagam o valor novo)")
    r["A5"].font = Font(italic=True, color="666666")
    nd = len(des) + 1
    linhas = [("Entregadores", len(ent), None), ("Destinatários", f"=COUNTA('Por destinatário'!B2:B{nd})", None),
              ("Remessas", f"=SUM('Por destinatário'!C2:C{nd})", None),
              ("Custo atual", f"=SUM('Por destinatário'!E2:E{nd})", moeda), ("Custo novo", f"=SUM('Por destinatário'!F2:F{nd})", moeda),
              ("Economia", "=B10-B11", moeda), ("Redução do custo", "=IF(B10=0,0,B12/B10)", pct)]
    for i, (k, v, f) in enumerate(linhas, start=7):
        r.cell(i, 1, k).font = neg; c = r.cell(i, 2, v); c.font = neg
        if f:
            c.number_format = f
    r["B12"].fill = verde; r["B13"].fill = verde
    r.column_dimensions["A"].width = 52; r.column_dimensions["B"].width = 20
    # por destinatário (fórmulas ligadas ao Resumo)
    d = wb.create_sheet("Por destinatário")
    d.append(["Responsável pela entrega", "Destinatário", "Remessas", "Dias", "Custo atual", "Custo novo", "Economia"])
    for i, x in enumerate(des, start=2):
        d.append([x["Responsável pela entrega"], x["Destinatário"], x["Remessas"], x["Dias"],
                  f"=C{i}*Resumo!$B$3", f"=D{i}*Resumo!$B$3+(C{i}-D{i})*Resumo!$B$4", f"=E{i}-F{i}"])
        for c in "EFG":
            d[f"{c}{i}"].number_format = moeda
    # por entregador
    e = wb.create_sheet("Por entregador")
    e.append(["Responsável pela entrega", "Destinatários", "Remessas", "Custo atual", "Custo novo", "Economia", "Redução"])
    rng = f"'Por destinatário'!$A$2:$A${nd}"
    for i, x in enumerate(ent, start=2):
        e.append([x["Responsável pela entrega"], f"=COUNTIF({rng},A{i})", f"=SUMIF({rng},A{i},'Por destinatário'!$C$2:$C${nd})",
                  f"=SUMIF({rng},A{i},'Por destinatário'!$E$2:$E${nd})", f"=SUMIF({rng},A{i},'Por destinatário'!$F$2:$F${nd})",
                  f"=D{i}-E{i}", f"=IF(D{i}=0,0,F{i}/D{i})"])
        for c in "DEF":
            e[f"{c}{i}"].number_format = moeda
        e[f"G{i}"].number_format = pct
    ne = len(ent) + 1
    e.append(["TOTAL", f"=SUM(B2:B{ne})", f"=SUM(C2:C{ne})", f"=SUM(D2:D{ne})", f"=SUM(E2:E{ne})", f"=SUM(F2:F{ne})", f"=IF(D{ne+1}=0,0,F{ne+1}/D{ne+1})"])
    for c in "ABCDEFG":
        e[f"{c}{ne+1}"].font = neg; e[f"{c}{ne+1}"].fill = verde
    for c in "DEF":
        e[f"{c}{ne+1}"].number_format = moeda
    e[f"G{ne+1}"].number_format = pct
    for ws in (d, e):
        ws.freeze_panes = "A2"
        for c in ws[1]:
            c.font = neg
        _larguras(ws)
        for c in "DEFG":
            ws.column_dimensions[c].width = max(ws.column_dimensions[c].width, 15)
    wb.move_sheet("Por entregador", offset=-1)
    wb.save(destino)
    return destino


def exportar_detalhe(sel, arv, texto: str, destino: Path, extras=()):
    """Só o painel Detalhes da linha clicada: o texto + as remessas por trás dele."""
    if sel[0] == "ent":
        ls = [(sel[1], d, x) for d, v in arv[sel[1]].items() for x in v]
    elif sel[0] == "des":
        ls = [(sel[1], sel[2], x) for x in arv[sel[1]][sel[2]]]
    else:
        x = sel[1]; ls = [(x["entregador"], x["destinatario"], x)]
    rem = [[e, d, x["remessa"], fmt_dia(x["dia"]), x["hora"]] + [x["extras"].get(c, "") for c in extras]
           for e, d, x in sorted(ls, key=lambda t: (t[1], t[2]["hora"]))]
    return gravar_abas(destino, [("Detalhes", ["Detalhes"], [[l] for l in texto.rstrip().split("\n")]),
                                 ("Remessas", ["Responsável pela entrega", "Destinatário", "Remessa", "Dia", "Horário de entrega", *extras], rem)])


def fmt_dia(d):
    return d if d == SEM_DIA else f"{d[8:10]}/{d[5:7]}/{d[:4]}"


# ============================================================ INTERFACE
def app():
    import tkinter as tk
    from tkinter import ttk, filedialog, messagebox

    VERDE, FUNDO, CINZA = "#2EB82E", "#F4F4F4", "#6B6B6B"
    raiz = tk.Tk()
    raiz.title(f"{TITULO}  v{VERSAO}")
    raiz.geometry("1180x720")
    raiz.minsize(900, 560)
    raiz.configure(bg=FUNDO)
    est = ttk.Style(raiz)
    try:
        est.theme_use("clam")
    except Exception:
        pass
    est.configure("Verde.Horizontal.TProgressbar", troughcolor="#E2E2E2", background=VERDE, lightcolor=VERDE, darkcolor=VERDE, bordercolor="#C8C8C8")
    est.configure("Treeview", rowheight=24, font=("Segoe UI", 10))
    est.configure("Treeview.Heading", font=("Segoe UI", 10, "bold"))
    est.configure("TButton", font=("Segoe UI", 10), padding=6)
    est.configure("Grande.TButton", font=("Segoe UI", 11, "bold"), padding=10)

    S = {"linhas": [], "extras": [], "info": None, "arv": {}, "ids": {}}

    # ---------------- topo: "dinheiro" do joguinho = números do arquivo
    topo = tk.Frame(raiz, bg=FUNDO)
    topo.pack(fill="x", padx=14, pady=(12, 4))
    lbl_tit = tk.Label(topo, text="Remessas:  –", font=("Segoe UI", 18, "bold"), fg="#1E6B1E", bg=FUNDO)
    lbl_tit.pack(side="left")
    lbl_info = tk.Label(topo, text="Abra a exportação da carta de porte de entrega (.xlsx ou .csv)", font=("Segoe UI", 10), fg=CINZA, bg=FUNDO)
    lbl_info.pack(side="left", padx=16)

    # ---------------- botões grandes + barras verdes
    caixa = tk.Frame(raiz, bg="white", bd=1, relief="solid", highlightthickness=0)
    caixa.pack(fill="x", padx=14, pady=6)
    barras = {}

    def linha_botao(r, texto, cmd, rot):
        b = ttk.Button(caixa, text=texto, command=cmd, style="Grande.TButton", width=22)
        b.grid(row=r, column=0, padx=10, pady=6, sticky="w")
        p = ttk.Progressbar(caixa, style="Verde.Horizontal.TProgressbar", length=260, mode="determinate", maximum=100)
        p.grid(row=r, column=1, padx=6)
        l = tk.Label(caixa, text=rot, font=("Segoe UI", 10), bg="white", fg="#333")
        l.grid(row=r, column=2, padx=10, sticky="w")
        barras[texto] = (p, l)
        return b

    def abrir():
        arq = filedialog.askopenfilename(title="Exportação da carta de porte de entrega", initialdir=str(DOWNLOADS),
                                         filetypes=[("Planilhas", "*.xlsx *.xls *.csv"), ("Todos", "*.*")])
        if not arq:
            return
        p, l = barras["Abrir arquivo"]
        bt_abrir.state(["disabled"])

        def avisa(pct, txt):
            raiz.after(0, lambda: (p.configure(value=pct), l.configure(text=txt)))

        def trabalho():
            try:
                t0 = time.time()
                linhas, extras, info = ler_arquivo(Path(arq), avisa)
                info["tempo"] = time.time() - t0
                raiz.after(0, lambda: carregado(linhas, extras, info))
            except Exception as e:
                msg = str(e)
                raiz.after(0, lambda: (messagebox.showerror(TITULO, msg), p.configure(value=0), l.configure(text="não deu: veja a mensagem"),
                                       bt_abrir.state(["!disabled"])))
        threading.Thread(target=trabalho, daemon=True).start()

    bt_abrir = linha_botao(0, "Abrir arquivo", abrir, "lê o arquivo no seu computador")

    def exportar():
        if not S["arv"]:
            messagebox.showinfo(TITULO, "Abra um arquivo primeiro.")
            return
        p, l = barras["Exportar Excel"]
        dia_txt = cb_dia.get()
        nome = f"RaioX_Entregas_{datetime.now():%Y%m%d_%H%M}.xlsx"
        destino = filedialog.asksaveasfilename(title="Salvar Excel", initialdir=str(DOWNLOADS), initialfile=nome, defaultextension=".xlsx",
                                               filetypes=[("Excel", "*.xlsx")])
        if not destino:
            return
        p.configure(value=30); l.configure(text="gravando...")

        def trabalho():
            try:
                exportar_excel(S["arv"], Path(destino), dia_txt, S["extras"])
                raiz.after(0, lambda: (p.configure(value=100), l.configure(text="salvo: " + Path(destino).name)))
                if sys.platform.startswith("win"):
                    os.startfile(destino)
            except Exception as e:
                msg = str(e)
                raiz.after(0, lambda: (messagebox.showerror(TITULO, msg), p.configure(value=0), l.configure(text="não salvou")))
        threading.Thread(target=trabalho, daemon=True).start()

    linha_botao(1, "Exportar Excel", exportar, "a tabela do jeito que está filtrada")

    def calculadora():
        if not S["linhas"]:
            messagebox.showinfo(TITULO, "Abra um arquivo primeiro.")
            return
        abrir_calculadora()

    linha_botao(2, "Calculadora de custo", calculadora, "quanto você paga hoje × no modelo novo, por entregador")

    # ---------------- filtros
    filt = tk.Frame(raiz, bg=FUNDO)
    filt.pack(fill="x", padx=14, pady=(6, 2))
    tk.Label(filt, text="Dia:", bg=FUNDO, font=("Segoe UI", 10, "bold")).pack(side="left")
    cb_dia = ttk.Combobox(filt, state="readonly", width=18, values=["Todos os dias"])
    cb_dia.set("Todos os dias")
    cb_dia.pack(side="left", padx=(4, 14))
    bt_ant = ttk.Button(filt, text="◀", width=3)
    bt_prox = ttk.Button(filt, text="▶", width=3)
    bt_ant.pack(side="left"); bt_prox.pack(side="left", padx=(2, 14))
    tk.Label(filt, text="Destinatário com pelo menos", bg=FUNDO, font=("Segoe UI", 10)).pack(side="left")
    sp_min = ttk.Spinbox(filt, from_=1, to=999, width=4)
    sp_min.set(1)
    sp_min.pack(side="left", padx=4)
    tk.Label(filt, text="remessas", bg=FUNDO, font=("Segoe UI", 10)).pack(side="left", padx=(0, 14))
    tk.Label(filt, text="Buscar:", bg=FUNDO, font=("Segoe UI", 10)).pack(side="left")
    ent_busca = ttk.Entry(filt, width=26)
    ent_busca.pack(side="left", padx=4)
    ttk.Button(filt, text="Limpar", command=lambda: (cb_dia.set("Todos os dias"), sp_min.set(1), ent_busca.delete(0, "end"), atualizar())).pack(side="left", padx=8)

    # ---------------- tabela dinâmica (árvore) + detalhes
    corpo = tk.PanedWindow(raiz, orient="horizontal", sashwidth=6, bg=FUNDO)
    corpo.pack(fill="both", expand=True, padx=14, pady=(6, 12))
    esq = tk.Frame(corpo, bg=FUNDO)
    cols = ("qtd", "dest", "dias", "hora")
    tv = ttk.Treeview(esq, columns=cols, selectmode="browse")
    tv.heading("#0", text="Responsável pela entrega  ›  Destinatário  ›  Remessa")
    tv.heading("qtd", text="Remessas"); tv.heading("dest", text="Destinatários"); tv.heading("dias", text="Dias"); tv.heading("hora", text="Horário de entrega")
    tv.column("#0", width=460); tv.column("qtd", width=90, anchor="e"); tv.column("dest", width=100, anchor="e")
    tv.column("dias", width=70, anchor="e"); tv.column("hora", width=150, anchor="center")
    tv.tag_configure("ent", font=("Segoe UI", 10, "bold"), background="#EEF6EE")
    tv.tag_configure("alerta", foreground="#B42318")
    tv.tag_configure("rem", foreground="#333333")
    sb = ttk.Scrollbar(esq, orient="vertical", command=tv.yview)
    tv.configure(yscrollcommand=sb.set)
    tv.pack(side="left", fill="both", expand=True); sb.pack(side="right", fill="y")
    dir_ = tk.Frame(corpo, bg="white", bd=1, relief="solid")
    tk.Label(dir_, text="Detalhes", font=("Segoe UI", 11, "bold"), bg="white").pack(anchor="w", padx=10, pady=(8, 2))
    txt = tk.Text(dir_, wrap="word", font=("Segoe UI", 10), bd=0, padx=10, pady=6, height=10)
    txt.pack(fill="both", expand=True)
    def exportar_det():
        sel = S["ids"].get(tv.focus())
        if not sel:
            messagebox.showinfo(TITULO, "Clique numa linha (entregador, destinatário ou remessa) primeiro.")
            return
        nome = sel[1]["remessa"] if sel[0] == "rem" else (sel[2] if sel[0] == "des" else sel[1])
        nome = re.sub(r'[\\/:*?"<>|]+', "_", nome)[:50].strip() or "detalhes"
        destino = filedialog.asksaveasfilename(title="Salvar detalhes", initialdir=str(DOWNLOADS), initialfile=f"Detalhes_{nome}.xlsx",
                                               defaultextension=".xlsx", filetypes=[("Excel", "*.xlsx")])
        if not destino:
            return
        try:
            exportar_detalhe(sel, S["arv"], txt.get("1.0", "end"), Path(destino), S["extras"])
            lbl_info.configure(text="Detalhes salvos: " + Path(destino).name)
            if sys.platform.startswith("win"):
                os.startfile(destino)
        except Exception as e:
            messagebox.showerror(TITULO, str(e))
    ttk.Button(dir_, text="Exportar estes detalhes (Excel)", command=exportar_det).pack(side="bottom", fill="x", padx=10, pady=(0, 8))
    tk.Label(dir_, text="Clique numa linha para ver aqui.\nDuplo clique numa remessa copia o número.", font=("Segoe UI", 9), fg=CINZA, bg="white",
             justify="left").pack(anchor="w", padx=10, pady=8)
    corpo.add(esq, stretch="always"); corpo.add(dir_, width=330)

    def mostra(t):
        txt.configure(state="normal"); txt.delete("1.0", "end"); txt.insert("1.0", t); txt.configure(state="disabled")

    # ----- preenchimento preguiçoso: só abre os filhos quando expande (aguenta arquivo grande)
    def preencher():
        tv.delete(*tv.get_children())
        S["ids"].clear()
        arv = S["arv"]
        ordem = sorted(arv.items(), key=lambda kv: -sum(len(v) for v in kv[1].values()))
        total = 0
        for e, ds in ordem:
            n = sum(len(v) for v in ds.values()); total += n
            dias = len({x["dia"] for v in ds.values() for x in v})
            iid = tv.insert("", "end", text=f"  {e}", values=(f"{n:,}".replace(",", "."), len(ds), dias, ""), tags=("ent",))
            S["ids"][iid] = ("ent", e)
            tv.insert(iid, "end", text="carregando...")
        lbl_tit.configure(text=f"Remessas:  {total:,}".replace(",", "."))
        mostra(f"{len(arv)} entregadores · {total:,} remessas no filtro.".replace(",", ".") +
               "\n\nClique no ▸ ao lado do entregador para abrir os destinatários, e no destinatário para abrir as remessas.")

    def ao_abrir(_ev=None):
        iid = tv.focus()
        tipo = S["ids"].get(iid)
        if not tipo:
            return
        filhos = tv.get_children(iid)
        if len(filhos) == 1 and tv.item(filhos[0], "text") == "carregando...":
            tv.delete(filhos[0])
            minimo_alerta = max(3, int(sp_min.get() or 1))
            if tipo[0] == "ent":
                ds = S["arv"][tipo[1]]
                for d, ls in sorted(ds.items(), key=lambda kv: -len(kv[1])):
                    dias = len({x["dia"] for x in ls})
                    c = tv.insert(iid, "end", text=f"      {d}", values=(len(ls), "", dias, ""), tags=("alerta",) if len(ls) >= minimo_alerta else ())
                    S["ids"][c] = ("des", tipo[1], d)
                    tv.insert(c, "end", text="carregando...")
            elif tipo[0] == "des":
                for x in sorted(S["arv"][tipo[1]][tipo[2]], key=lambda x: x["hora"]):
                    c = tv.insert(iid, "end", text=f"            {x['remessa']}", values=("", "", fmt_dia(x["dia"]), x["hora"]), tags=("rem",))
                    S["ids"][c] = ("rem", x)
    tv.bind("<<TreeviewOpen>>", ao_abrir)

    def ao_clicar(_ev=None):
        tipo = S["ids"].get(tv.focus())
        if not tipo:
            return
        if tipo[0] == "ent":
            ds = S["arv"][tipo[1]]
            n = sum(len(v) for v in ds.values())
            por_dia = defaultdict(int)
            for v in ds.values():
                for x in v:
                    por_dia[x["dia"]] += 1
            top = sorted(ds.items(), key=lambda kv: -len(kv[1]))[:8]
            mostra(f"{tipo[1]}\n\n{n} remessas · {len(ds)} destinatários\n\nPor dia:\n" +
                   "\n".join(f"  {fmt_dia(d)}: {q}" for d, q in sorted(por_dia.items())) +
                   "\n\nDestinatários com mais remessas:\n" + "\n".join(f"  {len(v)} × {d}" for d, v in top))
        elif tipo[0] == "des":
            ls = S["arv"][tipo[1]][tipo[2]]
            por_dia = defaultdict(int)
            for x in ls:
                por_dia[x["dia"]] += 1
            mostra(f"{tipo[2]}\nentregue por {tipo[1]}\n\n{len(ls)} remessas em {len(por_dia)} dia(s):\n" +
                   "\n".join(f"  {fmt_dia(d)}: {q}" for d, q in sorted(por_dia.items())))
        else:
            x = tipo[1]
            mostra(f"Remessa {x['remessa']}\n\nEntregador: {x.get('entregador','')}\nDestinatário: {x.get('destinatario','')}\n"
                   f"Horário de entrega: {x['hora'] or '–'}\n\n" + "\n".join(f"{k}: {v}" for k, v in x["extras"].items() if v))
    tv.bind("<<TreeviewSelect>>", ao_clicar)

    def copiar(_ev=None):
        tipo = S["ids"].get(tv.focus())
        if tipo and tipo[0] == "rem":
            raiz.clipboard_clear(); raiz.clipboard_append(tipo[1]["remessa"])
            lbl_info.configure(text="Remessa " + tipo[1]["remessa"] + " copiada")
    tv.bind("<Double-1>", copiar)

    def atualizar(_ev=None):
        if not S["linhas"]:
            return
        d = cb_dia.get()
        dia = None if d == "Todos os dias" else S["mapa_dia"][d]
        try:
            minimo = max(1, int(sp_min.get()))
        except ValueError:
            minimo = 1
        S["arv"] = montar(S["linhas"], dia, minimo, ent_busca.get())
        preencher()
        if S.get("calc") and S["calc"].winfo_exists():
            S["calc_recalc"]()

    cb_dia.bind("<<ComboboxSelected>>", atualizar)
    sp_min.configure(command=atualizar)
    sp_min.bind("<Return>", atualizar)
    ent_busca.bind("<Return>", atualizar)
    espera = {"id": None}
    ent_busca.bind("<KeyRelease>", lambda e: (espera["id"] and raiz.after_cancel(espera["id"]), espera.__setitem__("id", raiz.after(400, atualizar))))

    def anda(passo):
        vals = list(cb_dia.cget("values"))
        if len(vals) < 2:
            return
        i = vals.index(cb_dia.get()) if cb_dia.get() in vals else 0
        cb_dia.set(vals[(i + passo) % len(vals)]); atualizar()
    bt_ant.configure(command=lambda: anda(-1)); bt_prox.configure(command=lambda: anda(1))

    def abrir_calculadora():
        if S.get("calc") and S["calc"].winfo_exists():
            S["calc"].lift(); S["calc_recalc"](); return
        w = tk.Toplevel(raiz); S["calc"] = w
        w.title(f"{TITULO} — calculadora de custo"); w.geometry("980x620"); w.configure(bg=FUNDO)
        cx = tk.Frame(w, bg="white", bd=1, relief="solid"); cx.pack(fill="x", padx=14, pady=(12, 6))
        tk.Label(cx, text="Valor que você paga por entrega (R$):", font=("Segoe UI", 11, "bold"), bg="white").grid(row=0, column=0, sticky="w", padx=10, pady=6)
        e_val = ttk.Entry(cx, width=12, font=("Segoe UI", 12)); e_val.grid(row=0, column=1, padx=6)
        tk.Label(cx, text="Valor novo por remessa a mais no mesmo dia e endereço (R$):", font=("Segoe UI", 11, "bold"), bg="white").grid(row=1, column=0, sticky="w", padx=10, pady=6)
        e_nov = ttk.Entry(cx, width=12, font=("Segoe UI", 12)); e_nov.grid(row=1, column=1, padx=6)
        tk.Label(cx, text="Custo atual = remessas × valor\nCusto novo = dias × valor + (remessas − dias) × valor novo\n(por destinatário: a 1ª remessa de cada dia paga cheio, as outras do mesmo dia pagam o valor novo)",
                 font=("Segoe UI", 9), fg=CINZA, bg="white", justify="left").grid(row=0, column=2, rowspan=2, sticky="w", padx=16)
        lbl_fil = tk.Label(w, font=("Segoe UI", 9), fg=CINZA, bg=FUNDO); lbl_fil.pack(anchor="w", padx=14)
        cards = tk.Frame(w, bg=FUNDO); cards.pack(fill="x", padx=14, pady=6)
        cv = {}
        for i, (k, cor) in enumerate([("Custo atual", "#333"), ("Custo novo", "#333"), ("Economia", "#1E6B1E"), ("Redução", "#1E6B1E")]):
            f = tk.Frame(cards, bg="white", bd=1, relief="solid"); f.grid(row=0, column=i, padx=(0, 8), sticky="we"); cards.columnconfigure(i, weight=1)
            tk.Label(f, text=k, font=("Segoe UI", 9), fg=CINZA, bg="white").pack(anchor="w", padx=10, pady=(6, 0))
            cv[k] = tk.Label(f, text="–", font=("Segoe UI", 16, "bold"), fg=cor, bg="white"); cv[k].pack(anchor="w", padx=10, pady=(0, 6))
        fr = tk.Frame(w, bg=FUNDO); fr.pack(fill="both", expand=True, padx=14, pady=4)
        cols = ("des", "rem", "atual", "novo", "eco", "red")
        t2 = ttk.Treeview(fr, columns=cols, selectmode="browse")
        for c, (tx, wd) in zip(("#0",) + cols, [("Responsável pela entrega  ›  Destinatário", 330), ("Destinatários", 90), ("Remessas", 80),
                                                 ("Custo atual", 110), ("Custo novo", 110), ("Economia", 110), ("Redução", 80)]):
            t2.heading(c, text=tx); t2.column(c, width=wd, anchor="w" if c == "#0" else "e")
        t2.tag_configure("ent", font=("Segoe UI", 10, "bold"), background="#EEF6EE")
        t2.tag_configure("tot", font=("Segoe UI", 10, "bold"), background="#D6EED6")
        s2 = ttk.Scrollbar(fr, orient="vertical", command=t2.yview); t2.configure(yscrollcommand=s2.set)
        t2.pack(side="left", fill="both", expand=True); s2.pack(side="right", fill="y")
        C = {"arv": {}, "des": [], "ids": {}}

        def valores():
            try:
                return num_br(e_val.get()), num_br(e_nov.get())
            except ValueError:
                return None

        def recalc(_ev=None):
            d = cb_dia.get()
            C["arv"] = montar(S["linhas"], None if d == "Todos os dias" else S["mapa_dia"][d], 1, "")   # todos os destinatários (sem mínimo/busca)
            C["dia_txt"] = d
            lbl_fil.configure(text=f"Período: {d}  (usa o filtro de dia da tela principal; ignora o mínimo de remessas e a busca)")
            v = valores()
            t2.delete(*t2.get_children()); C["ids"].clear()
            if v is None:
                for k in cv: cv[k].configure(text="valor inválido")
                return
            des, ent, tot = calcular_custo(C["arv"], *v)
            C["des"] = des
            cv["Custo atual"].configure(text=reais(tot["Custo atual"])); cv["Custo novo"].configure(text=reais(tot["Custo novo"]))
            cv["Economia"].configure(text=reais(tot["Economia"]), fg="#1E6B1E" if tot["Economia"] >= 0 else "#B42318")
            cv["Redução"].configure(text=f"{tot['Redução']:.1%}".replace(".", ","), fg="#1E6B1E" if tot["Redução"] >= 0 else "#B42318")
            t2.insert("", "end", text=f"  TOTAL ({tot['Entregadores']} entregadores)", tags=("tot",),
                      values=(tot["Destinatários"], tot["Remessas"], reais(tot["Custo atual"]), reais(tot["Custo novo"]), reais(tot["Economia"]),
                              f"{tot['Redução']:.1%}".replace(".", ",")))
            for r in ent:
                iid = t2.insert("", "end", text="  " + r["Responsável pela entrega"], tags=("ent",),
                                values=(r["Destinatários"], r["Remessas"], reais(r["Custo atual"]), reais(r["Custo novo"]), reais(r["Economia"]),
                                        f"{r['Redução']:.1%}".replace(".", ",")))
                C["ids"][iid] = r["Responsável pela entrega"]; t2.insert(iid, "end", text="carregando...")

        def abre(_ev=None):
            iid = t2.focus(); e = C["ids"].get(iid)
            fil = t2.get_children(iid)
            if e and len(fil) == 1 and t2.item(fil[0], "text") == "carregando...":
                t2.delete(fil[0])
                for x in (x for x in C["des"] if x["Responsável pela entrega"] == e):
                    t2.insert(iid, "end", text=f"      {x['Destinatário']}  ({x['Dias']} dia(s))", values=("", x["Remessas"], reais(x["Custo atual"]),
                                                                                    reais(x["Custo novo"]), reais(x["Economia"]), ""))
        t2.bind("<<TreeviewOpen>>", abre)

        def exportar_c():
            v = valores()
            if v is None:
                messagebox.showerror(TITULO, "Valor inválido. Use, por exemplo, 3,50", parent=w); return
            destino = filedialog.asksaveasfilename(parent=w, title="Salvar calculadora", initialdir=str(DOWNLOADS),
                                                   initialfile=f"Calculadora_custo_{datetime.now():%Y%m%d_%H%M}.xlsx", defaultextension=".xlsx",
                                                   filetypes=[("Excel", "*.xlsx")])
            if not destino:
                return
            try:
                exportar_calculadora(C["arv"], *v, Path(destino), C.get("dia_txt", ""))
                if sys.platform.startswith("win"):
                    os.startfile(destino)
            except Exception as e:
                messagebox.showerror(TITULO, str(e), parent=w)
        ttk.Button(cx, text="Calcular", command=recalc, style="Grande.TButton").grid(row=0, column=3, rowspan=2, padx=8)
        ttk.Button(cx, text="Exportar Excel", command=exportar_c, style="Grande.TButton").grid(row=0, column=4, rowspan=2, padx=(0, 10))
        for en in (e_val, e_nov):
            en.bind("<Return>", recalc)
            en.bind("<KeyRelease>", lambda _e: (C.get("esp") and w.after_cancel(C["esp"]), C.__setitem__("esp", w.after(500, recalc))))
        e_val.insert(0, "0,00"); e_nov.insert(0, "0,00"); e_val.focus_set(); e_val.select_range(0, "end")
        S["calc_recalc"] = recalc
        recalc()

    def carregado(linhas, extras, info):
        S["linhas"], S["extras"], S["info"] = linhas, extras, info
        dias = dias_de(linhas)
        S["mapa_dia"] = {fmt_dia(d): d for d in dias}
        cb_dia.configure(values=["Todos os dias"] + [fmt_dia(d) for d in dias])
        cb_dia.set("Todos os dias")
        p, l = barras["Abrir arquivo"]
        l.configure(text=f"{info['arquivo'][:40]} · {info['linhas']:,} remessas · {info['tempo']:.0f}s".replace(",", "."))
        lbl_info.configure(text=f"{len(dias)} dia(s) · coluna do dia: {info['colunas'].get('horario') or 'NÃO ACHEI (tudo em “sem horário”)'}")
        bt_abrir.state(["!disabled"])
        atualizar()

    raiz.mainloop()


if __name__ == "__main__":
    app()
