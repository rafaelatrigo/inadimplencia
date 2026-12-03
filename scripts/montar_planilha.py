"""
Monta a planilha de inadimplência da semana (Inadimplência_Carozzo_DDMMAAAA.xlsx) a partir da planilha anterior,
do CSV do Contas a Receber e (opcional) do PDF de Títulos em Cobrança do Sienge.

  python scripts/montar_planilha.py --anterior "...\\Inadimplência_Carozzo_05112026.xlsx" --csv "relatorio - 2026-11-12....csv"
         [--cobranca relatorio_40.pdf] --data 12/11/2026 --saida "...\\Inadimplência_Carozzo_12112026.xlsx"

O que faz (o mesmo passo a passo da planilha, sem copiar e colar):
- Base Anterior  <- a Base Atual da planilha anterior (valores), com as fórmulas AB/AC refeitas
- Base Atual     <- CSV: vencidos até a data, sem os Tratados, sem TC excluídos (config: excluir_tc, ex.: AT) e sem
                    ignorar_titulos; regra dos 10 dias (cliente entra se tiver algum título com mais de 10 dias)
- Base Posição Clientes <- último lançamento de cada cliente no PDF de cobrança (sem PDF: mantém o status anterior)
- Variação Semanal <- nova coluna da semana (R$ mil) e gráficos estendidos até ela
- Fórmulas das outras abas: intervalos das bases ajustados ao novo número de linhas; o Excel recalcula ao abrir
Os gráficos, imagens e formatação da planilha são preservados (edição direta do arquivo, sem regravar pelo openpyxl).
Aba Tratados: só passam para a semana nova as linhas com status em config "tratados_que_ficam" (padrão: Distrato); as
demais classificações valem uma semana (o título volta para a Base Atual sem status). Com --tratados dados/tratados.json,
os Distratos classificados pelo painel que ainda não estão na aba entram nela. As classificações da semana que passou
são gravadas na planilha da semana anterior por fechar_semana.py (rodar ANTES deste script).
"""
import sys, re, html, csv, zipfile, datetime, shutil, pathlib, warnings
from collections import defaultdict
from xml.sax.saxutils import escape
import openpyxl
from comum import chave, parc_texto, cfg as ler_cfg

arg = lambda n, d=None: sys.argv[sys.argv.index(n) + 1] if n in sys.argv else d
cfg = ler_cfg()
REGRA = int(cfg.get("regra_dias", 10))
EXCL_TC = set(cfg.get("excluir_tc", []))
IGN = {chave(x["documento"], p) for x in cfg.get("ignorar_titulos", []) for p in x.get("parcelas", [])}
TEXTO = {"B", "D", "F", "G", "Y"}          # colunas de texto nas bases (Parc sempre texto!)
DATAS = {"A", "K"}
COLS = [openpyxl.utils.get_column_letter(i) for i in range(1, 26)]   # A..Y
NOMES_EMP = {"TERRAZZA FEIRA SPE LTDA": "Ícone", "TERRAZZA BALENA SPE LTDA": "Balena",
             "CAROZZO WELLNESS JARDIM ARMAÇÃO LTDA": "Carozzo Wellness"}


def serial(d):
    if isinstance(d, str):
        d = datetime.date.fromisoformat(d[:10])
    if isinstance(d, datetime.datetime):
        d = d.date()
    return (d - datetime.date(1899, 12, 30)).days


def num(v):
    try: return float(str(v).replace(",", ".")) if v not in (None, "") else None
    except ValueError: return None


def cel(ref, v, s, forcar_texto=False):
    st = f' s="{s}"' if s else ""
    if v is None or v == "":
        return f'<c r="{ref}"{st}/>'
    if not forcar_texto and isinstance(v, (int, float)) and not isinstance(v, bool):
        return f'<c r="{ref}"{st}><v>{repr(float(v)) if isinstance(v, float) else v}</v></c>'
    return f'<c r="{ref}"{st} t="inlineStr"><is><t xml:space="preserve">{escape(str(v))}</t></is></c>'


def formula(ref, f, s, texto=False):
    st = f' s="{s}"' if s else ""
    tp = ' t="str"' if texto else ""
    return f'<c r="{ref}"{st}{tp}><f>{escape(f)}</f></c>'


def estilos_linha(xml, linha):
    m = re.search(r'<row [^>]*r="%d"[^>]*>(.*?)</row>' % linha, xml, re.S)
    return dict(re.findall(r'<c r="([A-Z]+)\d+"[^>]*?s="(\d+)"', m.group(1))) if m else {}


def atributos_linha(xml, linha):
    m = re.search(r'<row ([^>]*r="%d"[^>]*)>' % linha, xml)
    a = m.group(1) if m else 'r="%d"' % linha
    return re.sub(r'\s*r="\d+"', "", re.sub(r'\s*spans="[^"]*"', "", a))


def trocar_linhas(xml, novas_linhas, ultima_col):
    """Mantém a linha 1 (cabeçalho) e substitui todas as outras linhas da aba."""
    ini = xml.index("<sheetData>") + len("<sheetData>"); fim = xml.index("</sheetData>")
    dados = xml[ini:fim]
    m1 = re.search(r'<row [^>]*r="1"[^>]*>.*?</row>|<row [^>]*r="1"[^>]*/>', dados, re.S)
    cab = m1.group(0) if m1 else ""
    xml = xml[:ini] + cab + "".join(novas_linhas) + xml[fim:]
    n = len(novas_linhas) + 1
    xml = re.sub(r'<dimension ref="[^"]*"/>', f'<dimension ref="A1:{ultima_col}{n}"/>', xml)
    xml = re.sub(r'(<autoFilter ref=")A1:([A-Z]+)\d+', lambda m: f'{m.group(1)}A1:{m.group(2)}{n}', xml)
    return xml


def compactar_tratados(x, manter):
    """Aba Tratados: mantém nas colunas A..AC só as linhas `manter` (números de linha), subindo-as para o topo (linha 2+).
    As outras colunas (ex.: AE/AF, listas de status) ficam onde estão."""
    ini = x.index("<sheetData>") + len("<sheetData>"); fim = x.index("</sheetData>")
    linhas_xml = re.findall(r'<row [^>]*?r="(\d+)"[^>]*?(?:/>|>.*?</row>)', x[ini:fim], re.S)
    rows = {}
    for m in re.finditer(r'(<row ([^>]*?)r="(\d+)"([^>]*?))(?:/>|>(.*?)</row>)', x[ini:fim], re.S):
        n = int(m.group(3)); attrs = (m.group(2) + m.group(4)).strip()
        cells = re.findall(r'<c r="([A-Z]+)\d+"((?:[^>/]|/(?!>))*?)(?:/>|>(.*?)</c>)', m.group(5) or "", re.S)
        rows[n] = (attrs, [(c, a, v) for c, a, v in cells])
    ci = openpyxl.utils.column_index_from_string; lim = ci("AC")
    novos = {1: rows.get(1)} if 1 in rows else {}
    movidas = {2 + j: [(c, a, v) for c, a, v in rows[src][1] if ci(c) <= lim] for j, src in enumerate(manter) if src in rows}
    attr_padrao = rows[manter[0]][0] if manter and manter[0] in rows else (rows.get(2, ("", []))[0])
    ult = max([n for n in rows if n > 1] + [1])
    out = [] if 1 not in rows else [None]
    corpo = []
    for n in sorted(set(k for k in rows if k > 1) | set(movidas)):
        outras = [(c, a, v) for c, a, v in rows.get(n, ("", []))[1] if ci(c) > lim]
        cs = sorted(movidas.get(n, []) + outras, key=lambda t: ci(t[0]))
        if not cs: continue
        attrs = rows[n][0] if n in rows else attr_padrao
        attrs = re.sub(r'\s*spans="[^"]*"', "", attrs)
        corpo.append(f'<row r="{n}" {attrs}>' + "".join(f'<c r="{c}{n}"{a}' + (f'>{v}</c>' if v != "" else "/>") for c, a, v in cs) + "</row>")
    m1 = re.search(r'<row [^>]*?r="1"[^>]*?(?:/>|>.*?</row>)', x[ini:fim], re.S)
    x = x[:ini] + (m1.group(0) if m1 else "") + "".join(corpo) + x[fim:]
    n_fim = 1 + len(movidas)
    x = re.sub(r'(<autoFilter ref="A1:[A-Z]+)(\d+)', lambda m: m.group(1) + str(max(n_fim, 2)), x)
    return x


def main():
    f_ant, f_csv, f_cob = pathlib.Path(arg("--anterior")), pathlib.Path(arg("--csv")), arg("--cobranca")
    data = datetime.datetime.strptime(arg("--data"), "%d/%m/%Y").date()
    saida = pathlib.Path(arg("--saida"))

    with warnings.catch_warnings():
        warnings.simplefilter("ignore")
        wbv = openpyxl.load_workbook(f_ant, data_only=True)
    abas = {ws.title.strip(): ws.title for ws in wbv.worksheets}
    nome = lambda trecho: next(t for k, t in abas.items() if trecho in k)
    A_ATUAL, A_ANT, A_TRAT, A_POS, A_VAR = (nome("Base Atual"), nome("Base Anterior"), nome("Tratados"),
                                             nome("Posição Clientes"), nome("Variação Semanal"))
    linhas = lambda ws: [r for r in ws.iter_rows(min_row=2, values_only=True) if r and r[0] and len(r) > 24 and r[3]]

    base_old = linhas(wbv[A_ATUAL])
    FICAM = {x.lower() for x in cfg.get("tratados_que_ficam", ["Distrato"])}
    trat_ficam, trat_sairam = [], []
    for r in wbv[A_TRAT].iter_rows(min_row=2, values_only=True):
        if not (r and r[0] and len(r) > 24 and r[3]): continue
        (trat_ficam if len(r) > 27 and str(r[27] or "").strip().lower() in FICAM else trat_sairam).append(r)
    pos_old = {}
    for r in wbv[A_POS].iter_rows(min_row=2, values_only=True):
        if r and len(r) > 5 and r[2] and r[5]: pos_old[str(r[2]).strip().upper()] = str(r[5])

    # ---- nova base ----
    rows = list(csv.DictReader(open(f_csv, encoding="utf-8-sig")))
    # Tratados que passam de semana (Distrato): entram com os valores do Sienge de hoje; os que saíram do Sienge não entram
    def dt_iso(v):
        return v.date().isoformat() if isinstance(v, datetime.datetime) else (v.isoformat() if isinstance(v, datetime.date) else str(v or "")[:10])
    por_kv = {(chave(r["Documento"], r["Parc"]), r["Data vecto"][:10]): r for r in rows}
    por_k1 = defaultdict(list)
    for r in rows: por_k1[chave(r["Documento"], r["Parc"])].append(r)
    mantidos, sairam, k_trat = [], [], set()
    for t in trat_ficam:
        k = chave(t[3], parc_texto(t[5]))
        r = por_kv.get((k, dt_iso(t[0]))) or (por_k1[k][0] if len(por_k1.get(k, [])) == 1 else None)
        if r is None or k in IGN:
            sairam.append(t); continue
        mantidos.append((r, t[26] if len(t) > 26 else None, t[27], t[28] if len(t) > 28 else None)); k_trat.add(k)
    # classificados pelo painel que ainda não estão na aba Tratados -> entram nela (e saem da Base Atual)
    novos_trat = []
    if arg("--tratados") and pathlib.Path(arg("--tratados")).exists():
        import json
        por_k = {chave(r["Documento"], r["Parc"]): r for r in rows}
        for t in json.load(open(arg("--tratados"), encoding="utf-8")):
            k = str(t.get("chave", "")).split("#")[0]
            if t.get("origem") != "painel" or str(t.get("status", "")).lower() not in FICAM or k in k_trat or k in IGN: continue
            r = por_k.get(k)
            if r is None or r["Data vecto"][:10] > data.isoformat(): continue      # já saiu do Sienge ou ainda não venceu
            novos_trat.append((r, t)); k_trat.add(k)
    vis = [r for r in rows if r["Data vecto"][:10] <= data.isoformat() and r["TC"] not in EXCL_TC
           and chave(r["Documento"], r["Parc"]) not in IGN and chave(r["Documento"], r["Parc"]) not in k_trat]
    maior = defaultdict(int)
    for r in vis: maior[r["Cd Cliente"]] = max(maior[r["Cd Cliente"]], int(float(r["Dias"] or 0)))
    base = sorted([r for r in vis if maior[r["Cd Cliente"]] > REGRA],
                  key=lambda r: (r["Nome Empresa"], r["Cliente"], r["Data vecto"]))
    cab_csv = list(rows[0].keys())
    # Base Anterior = Base Atual da semana passada + tratados não-Distrato da semana passada (as classificações valem uma
    # semana): assim o que foi pago entra como recuperado. Fica de fora quem continua em aberto no Sienge mas não voltou
    # para a Base Atual (regra dos 10 dias), para não contar como recuperado um título ainda em aberto.
    abertos_kv = {(chave(r["Documento"], r["Parc"]), r["Data vecto"][:10]) for r in rows}
    na_base = {(chave(r["Documento"], r["Parc"]), r["Data vecto"][:10]) for r in base}
    ja_old = {(chave(r[3], parc_texto(r[5])), dt_iso(r[0])) for r in base_old}
    n_trat_ant = 0
    for t in trat_sairam:
        kv = (chave(t[3], parc_texto(t[5])), dt_iso(t[0]))
        if kv in ja_old or chave(t[3], parc_texto(t[5])) in IGN or (kv in abertos_kv and kv not in na_base): continue
        base_old.append(t); ja_old.add(kv); n_trat_ant += 1

    # ---- status da cobrança (PDF) ----
    status = {}
    if f_cob:
        import gerar_dados
        cob = gerar_dados.ler_cobranca(pathlib.Path(f_cob))
        nomes = {}
        for r in rows: nomes[r["Cd Cliente"].strip()] = r["Cliente"].strip().upper()
        for cd, st in cob["status"].items():
            nm = nomes.get(cd) or ""
            if nm: status[nm] = f'{datetime.date.fromisoformat(st["data"]):%d/%m/%Y} - {st["texto"]}'

    tmp = saida.with_suffix(".tmp.d")
    if tmp.exists(): shutil.rmtree(tmp)
    with zipfile.ZipFile(f_ant) as z: z.extractall(tmp)
    wbx = (tmp / "xl/workbook.xml").read_text(encoding="utf-8")
    rels = (tmp / "xl/_rels/workbook.xml.rels").read_text(encoding="utf-8")
    alvo = {}
    for n_, rid in re.findall(r'<sheet [^>]*name="([^"]+)"[^>]*r:id="([^"]+)"', wbx):
        m = re.search(r'<Relationship [^>]*Id="%s"[^>]*>' % rid, rels)
        alvo[n_.replace("&amp;", "&")] = tmp / "xl" / re.search(r'Target="([^"]+)"', m.group(0)).group(1)
    ler = lambda a: alvo[a].read_text(encoding="utf-8")
    gravar = lambda a, x: alvo[a].write_text(x, encoding="utf-8")

    n_new, n_old = len(base), len(base_old)
    q = lambda a: "'" + a.replace("'", "''") + "'!"

    # ---- Base Atual ----
    x = ler(A_ATUAL); es = estilos_linha(x, 2); attr = atributos_linha(x, 2); out = []
    for i, r in enumerate(base, start=2):
        cs = []
        for j, col in enumerate(COLS):
            v = r[cab_csv[j]]
            if col in DATAS and v: v = serial(v)
            elif col == "F": v = parc_texto(v)
            elif col not in TEXTO and num(v) is not None: v = num(v); v = int(v) if v == int(v) and col not in ("I", "L", "M", "N", "P", "Q", "R", "S", "T", "U", "V", "W") else v
            cs.append(cel(f"{col}{i}", v, es.get(col), forcar_texto=(col in TEXTO)))
        cs.append(formula(f"Z{i}", f"_xlfn.MAXIFS(O$2:O${n_new + 1},B$2:B${n_new + 1},B{i})", es.get("Z")))
        cs.append(cel(f"AA{i}", "Não", es.get("AA"), True))
        out.append(f'<row r="{i}" {attr}>' + "".join(cs) + "</row>")
    gravar(A_ATUAL, trocar_linhas(x, out, "AA"))

    # ---- Base Anterior (= Base Atual da semana passada) ----
    x = ler(A_ANT); es = estilos_linha(x, 2); attr = atributos_linha(x, 2); out = []
    for i, r in enumerate(base_old, start=2):
        cs = []
        for j, col in enumerate(COLS):
            v = r[j]
            if col in DATAS and isinstance(v, (datetime.date, datetime.datetime)): v = serial(v)
            elif col == "F": v = parc_texto(v)
            elif col not in TEXTO and num(v) is not None: v = num(v)
            cs.append(cel(f"{col}{i}", v, es.get(col), forcar_texto=(col in TEXTO)))
        cs.append(cel(f"Z{i}", r[25] if len(r) > 25 else None, es.get("Z")))
        cs.append(cel(f"AA{i}", (r[26] if len(r) > 26 else None) or "Não", es.get("AA"), True))
        cs.append(formula(f"AB{i}", f'IF(COUNTIFS({q(A_TRAT)}D:D,D{i},{q(A_TRAT)}F:F,F{i})=0,"NÃO","SIM")', es.get("AB"), True))
        cs.append(formula(f"AC{i}", f'IF(COUNTIFS({q(A_ATUAL)}D$2:D${n_new + 1},D{i},{q(A_ATUAL)}F$2:F${n_new + 1},F{i})=0,"SIM","NÃO")', es.get("AC"), True))
        out.append(f'<row r="{i}" {attr}>' + "".join(cs) + "</row>")
    gravar(A_ANT, trocar_linhas(x, out, "AC"))

    # ---- Base Posição Clientes (um por cliente da base nova) ----
    x = ler(A_POS); es = estilos_linha(x, 2); attr = atributos_linha(x, 2); out = []; vistos = set()
    for r in base:
        nm = r["Cliente"].strip()
        if nm.upper() in vistos: continue
        vistos.add(nm.upper()); i = len(out) + 2
        st = status.get(nm.upper()) or pos_old.get(nm.upper(), "")
        out.append(f'<row r="{i}" {attr}>' + cel(f"A{i}", None, es.get("A")) + cel(f"B{i}", r["Nome Empresa"], es.get("B"), True)
                   + cel(f"C{i}", nm, es.get("C"), True) + cel(f"D{i}", None, es.get("D")) + cel(f"E{i}", None, es.get("E"))
                   + cel(f"F{i}", st, es.get("F"), True) + cel(f"G{i}", None, es.get("G")) + "</row>")
    gravar(A_POS, trocar_linhas(x, out, "G"))

    # ---- Tratados: limpa A..AC (AE/AF ficam) e grava Distratos mantidos + Distratos do painel com valores de hoje ----
    x = ler(A_TRAT)
    es = estilos_linha(x, 2); attr = atributos_linha(x, 2)
    x = compactar_tratados(x, [])
    linhas_t = list(mantidos)
    for r, t in novos_trat:
        obs = (t.get("obs") or "").strip(); quem = (t.get("por") or "").strip()
        if quem: obs = (obs + " " if obs else "") + f"(painel: {quem} {str(t.get('tratado_em') or '')[:10]})"
        linhas_t.append((r, "Não", t["status"], obs or None))
    novas = {}
    for i, (r, aa, ab, ac) in enumerate(linhas_t, start=2):
        cs = []
        for j, col in enumerate(COLS):
            v = r[cab_csv[j]]
            if col in DATAS and v: v = serial(v)
            elif col == "F": v = parc_texto(v)
            elif col not in TEXTO and num(v) is not None: v = num(v)
            cs.append(cel(f"{col}{i}", v, es.get(col), forcar_texto=(col in TEXTO)))
        cs.append(cel(f"Z{i}", num(r["Dias"]), es.get("Z")))
        cs.append(cel(f"AA{i}", aa or "Não", es.get("AA"), True))
        cs.append(cel(f"AB{i}", ab, es.get("AB"), True))
        cs.append(cel(f"AC{i}", ac, es.get("AC"), True))
        novas[i] = "".join(cs)
    ini = x.index("<sheetData>") + len("<sheetData>"); fim = x.index("</sheetData>")
    dados = x[ini:fim]
    def junta(m):
        n = int(m.group(2))
        if n not in novas: return m.group(0)
        c = novas.pop(n)
        return (m.group(1) + ">" + c + "</row>") if m.group(0).endswith("/>") else m.group(1) + ">" + c + m.group(3) + "</row>"
    dados = re.sub(r'(<row [^>]*?r="(\d+)"[^>/]*)(?:/>|>(.*?)</row>)', junta, dados, flags=re.S)
    if novas:
        partes = re.findall(r'<row [^>]*?r="\d+"[^>]*?(?:/>|>.*?</row>)', dados, re.S)
        partes += [f'<row r="{n}" {attr}>{c}</row>' for n, c in novas.items()]
        partes.sort(key=lambda p_: int(re.search(r'r="(\d+)"', p_).group(1)))
        dados = "".join(partes)
    x = x[:ini] + dados + x[fim:]
    n_t = 1 + len(linhas_t)
    x = re.sub(r'(<autoFilter ref="A1:[A-Z]+)(\d+)', lambda m: m.group(1) + str(max(n_t, 2)), x)
    x = re.sub(r'(<dimension ref="A1:[A-Z]+)(\d+)', lambda m: m.group(1) + str(max(int(m.group(2)), n_t)), x)
    gravar(A_TRAT, x)

    # ---- _Calc: lista de clientes a partir da linha 47 (Passo a Passo 5: "conferir na linha 47 se entrou ou saiu
    #      algum cliente") = clientes da Base Atual + Base Anterior; alimenta o Top Inadimplentes ----
    a_calc = next((t for k, t in abas.items() if k == "_Calc"), None)
    if a_calc:
        x = ler(a_calc)
        clientes = list(dict.fromkeys([r["Cliente"].strip() for r in base] + [str(r[1]).strip() for r in base_old]))
        lin_f = sorted(int(n) for n in re.findall(r'<c r="B(\d+)"[^>]*>\s*<f', x) if 47 <= int(n) < 160)
        cap = [n for n in lin_f if n >= 47]
        fim_cap = cap[0] - 1 if not cap else max(n for i, n in enumerate(cap) if n == cap[0] + i)
        if len(clientes) > fim_cap - 46:
            print(f"AVISO: _Calc tem fórmulas só até a linha {fim_cap} ({fim_cap - 46} clientes) e há {len(clientes)} clientes; "
                  "o Top Inadimplentes vai ficar incompleto")
        for i in range(47, fim_cap + 1):
            nome_c = clientes[i - 47] if i - 47 < len(clientes) else None
            m = re.search(r'(<row [^>]*?r="%d"[^>/]*)(/>|>(.*?)</row>)' % i, x, re.S)
            if not m: continue
            corpo = m.group(3) or ""
            st = (re.findall(r'<c r="A%d"[^>]*?s="(\d+)"' % i, corpo) or [None])[0]
            corpo = re.sub(r'<c r="A%d"(?:[^>/]|/(?!>))*?(?:/>|>.*?</c>)' % i, "", corpo, flags=re.S)
            x = x[:m.start()] + m.group(1) + ">" + cel(f"A{i}", nome_c, st, True) + corpo + "</row>" + x[m.end():]
        gravar(a_calc, x)

    # ---- % Inadimplência: virada de mês (data de referência N11, esperado do mês atual/anterior e acumulado) ----
    a_pct = next((t for k, t in abas.items() if "% Inadimpl" in k), None)
    if a_pct:
        wsp = wbv[a_pct]
        ref = wsp["N11"].value
        ref = ref.date() if isinstance(ref, datetime.datetime) else ref
        m_ant = re.search(r"(\d{2})(\d{2})(\d{4})", f_ant.stem)
        d_ant_pl = datetime.date(int(m_ant.group(3)), int(m_ant.group(2)), int(m_ant.group(1))) if m_ant else None
        # vira na 2ª atualização do mês (a planilha anterior já é do mês novo): a 1ª semana do mês ainda fecha o mês anterior
        if isinstance(ref, datetime.date) and (data.year, data.month) > (ref.year, ref.month) and d_ant_pl \
           and (d_ant_pl.year, d_ant_pl.month) == (data.year, data.month):
            import gerar_dados, calendar
            pasta_b = pathlib.Path(arg("--boletagem") or (pathlib.Path(__file__).resolve().parent.parent / "entrada" / "boletagem"))
            esp = {}
            pdfs = sorted(pasta_b.rglob("*.pdf"), key=lambda f: f.stat().st_mtime) if pasta_b.exists() else []
            for f in pdfs:
                try:
                    r = gerar_dados.ler_boletagem(f, cfg.get("esperado_excluir_clientes", []))
                except Exception:
                    r = None
                if r: esp[(r["empresa"].upper(), r["mes"])] = (r["valor"], f.name)
            mes = f"{data.year}-{data.month:02d}"
            linhas_pct = {}
            for ln in range(11, 14):
                nome_l = str(wsp[f"B{ln}"].value or "").strip().upper()
                cand = [(v, a_) for (e, m_), (v, a_) in esp.items() if m_ == mes and (e.startswith(nome_l) or nome_l.startswith(e))]
                linhas_pct[ln] = cand[0] if cand else None
            if (ref.year, ref.month) != (data.year, data.month) and all(linhas_pct.values()) and \
               ((data.year * 12 + data.month) - (ref.year * 12 + ref.month)) == 1:
                x = ler(a_pct)
                def troca(xml, ref_c, novo):
                    m = re.search(r'<c r="%s"((?:[^>/]|/(?!>))*?)(?:/>|>.*?</c>)' % ref_c, xml, re.S)
                    st = (re.findall(r's="(\d+)"', m.group(1)) or [None])[0] if m else None
                    c = novo(st)
                    if m: return xml[:m.start()] + c + xml[m.end():]
                    ln_ = re.sub(r"[A-Z]+", "", ref_c)
                    mr = re.search(r'(<row [^>]*?r="%s"[^>]*>)' % ln_, xml)
                    return xml[:mr.end()] + c + xml[mr.end():]
                for ln, (v, arq) in linhas_pct.items():
                    e_ant = wsp[f"E{ln}"].value
                    mf = re.search(r'<c r="D%d"[^>]*>\s*<f>(.*?)</f>' % ln, x, re.S)
                    base_d = html.unescape(mf.group(1)) if mf else repr(float(wsp[f"D{ln}"].value or 0))
                    f_d = base_d + "+" + repr(round(v, 2))
                    x = troca(x, f"D{ln}", lambda st, f_=f_d: formula(f"D{ln}", f_, st))
                    x = troca(x, f"F{ln}", lambda st, e_=e_ant: cel(f"F{ln}", e_, st))
                    x = troca(x, f"E{ln}", lambda st, v_=v: cel(f"E{ln}", round(v_, 2), st))
                    print(f"% Inadimplência {wsp[f'B{ln}'].value}: esperado {mes} R$ {v:,.2f} ({arq}); mês anterior R$ {float(e_ant or 0):,.2f}")
                ult_dia = datetime.date(data.year, data.month, calendar.monthrange(data.year, data.month)[1])
                x = troca(x, "N11", lambda st: cel("N11", serial(ult_dia), st))
                gravar(a_pct, x)
                print(f"% Inadimplência: data de referência {ult_dia:%d/%m/%Y}")
            else:
                print(f"AVISO: % Inadimplência continua com referência {ref:%m/%Y}: faltam PDFs de recebíveis de {mes} "
                      f"para {[wsp[f'B{l}'].value for l, v in linhas_pct.items() if not v]}")

    # ---- Variação Semanal: nova coluna ----
    x = ler(A_VAR)
    tot = defaultdict(float)
    for r in base: tot[r["Nome Empresa"]] += float(r["Total"] or 0)
    ultima = max(re.findall(r'<c r="([A-Z]+)2"', x), key=lambda c: openpyxl.utils.column_index_from_string(c))
    nova = openpyxl.utils.get_column_letter(openpyxl.utils.column_index_from_string(ultima) + 1)
    for linha_data, emp in ((2, "TERRAZZA FEIRA SPE LTDA"), (7, "TERRAZZA BALENA SPE LTDA"), (12, "CAROZZO WELLNESS JARDIM ARMAÇÃO LTDA")):
        for ln, val, s in ((linha_data, serial(data), "123"), (linha_data + 1, round(tot.get(emp, 0) / 1000), "124")):
            m = re.search(r'(<row [^>]*r="%d"[^>]*>)(.*?)(</row>)' % ln, x, re.S)
            stl = (re.findall(r'<c r="%s%d"[^>]*?s="(\d+)"' % (ultima, ln), m.group(2)) or [s])[0]
            corpo = re.sub(r'<c r="%s%d"[^>]*?(/>|>.*?</c>)' % (nova, ln), "", m.group(2))
            x = x[:m.start()] + m.group(1) + corpo + cel(f"{nova}{ln}", val, stl) + m.group(3) + x[m.end():]
    x = re.sub(r'(<dimension ref="A1:)[A-Z]+(\d+)', lambda m: m.group(1) + nova + m.group(2), x)
    x = re.sub(r'(<row [^>]*spans="1:)(\d+)"', lambda m: m.group(1) + str(max(int(m.group(2)), openpyxl.utils.column_index_from_string(nova))) + '"', x)
    gravar(A_VAR, x)
    for ch in (tmp / "xl/charts").glob("chart*.xml"):
        c = ch.read_text(encoding="utf-8")
        c2 = re.sub(r"(Variação Semanal'!\$A\$\d+:\$)%s(\$\d+)" % ultima, lambda m: m.group(1) + nova + m.group(2), c)
        if c2 != c:
            c2 = re.sub(r"<c:(numCache|strCache)>.*?</c:\1>", "", c2, flags=re.S)   # cache velho: o Excel refaz
            ch.write_text(c2, encoding="utf-8")

    # ---- intervalos das bases nas fórmulas das outras abas ----
    def ajusta(xml, aba, n):
        nome_xml = re.escape("'" + escape(aba).replace("'", "''") + "'!")
        return re.sub("(" + nome_xml + r"\$?[A-Z]+\$?2:\$?[A-Z]+\$?)(\d+)",
                      lambda m: m.group(0) if int(m.group(2)) > 5000 else m.group(1) + str(n + 1), xml)
    for a, p in alvo.items():
        if a in (A_ATUAL, A_ANT): continue
        x = p.read_text(encoding="utf-8"); x2 = ajusta(ajusta(x, A_ATUAL, n_new), A_ANT, n_old)
        if x2 != x: p.write_text(x2, encoding="utf-8")
    wbx = re.sub(r"(_xlnm\._FilterDatabase[^>]*>'?" + re.escape(escape(A_ATUAL)) + r"'?!\$A\$1:\$[A-Z]+\$)\d+", lambda m: m.group(1) + str(n_new + 1), wbx)
    wbx = re.sub(r"(_xlnm\._FilterDatabase[^>]*>'?" + re.escape(escape(A_ANT)) + r"'?!\$A\$1:\$[A-Z]+\$)\d+", lambda m: m.group(1) + str(n_old + 1), wbx)

    # ---- recálculo completo ao abrir; sem calcChain ----
    wbx = re.sub(r"<calcPr([^>]*?)/>", lambda m: "<calcPr" + re.sub(r'\s*fullCalcOnLoad="[^"]*"', "", m.group(1)) + ' fullCalcOnLoad="1"/>', wbx)
    (tmp / "xl/workbook.xml").write_text(wbx, encoding="utf-8")
    cc = tmp / "xl/calcChain.xml"
    if cc.exists():
        cc.unlink()
        ct = (tmp / "[Content_Types].xml").read_text(encoding="utf-8")
        (tmp / "[Content_Types].xml").write_text(re.sub(r'<Override [^>]*calcChain[^>]*/>', "", ct), encoding="utf-8")
        r = (tmp / "xl/_rels/workbook.xml.rels").read_text(encoding="utf-8")
        (tmp / "xl/_rels/workbook.xml.rels").write_text(re.sub(r'<Relationship [^>]*calcChain[^>]*/>', "", r), encoding="utf-8")

    with zipfile.ZipFile(f_ant) as zorig:
        ordem = [i.filename for i in zorig.infolist()]
    destino = saida.with_suffix(".novo.xlsx")
    with zipfile.ZipFile(destino, "w", zipfile.ZIP_DEFLATED) as z:
        for nome_arq in ordem:
            p = tmp / nome_arq
            if p.exists(): z.write(p, nome_arq)
    shutil.rmtree(tmp)
    destino.replace(saida)
    print(f"OK: {saida.name} | Base Atual {n_new} títulos R$ {sum(float(r['Total'] or 0) for r in base):,.2f} | "
          f"Base Anterior {n_old} (inclui {n_trat_ant} tratados não-Distrato da semana passada) | Tratados: {len(mantidos)} Distratos mantidos (valores de hoje) + {len(novos_trat)} pelo painel; {len(sairam)} saíram do Sienge | Posição {len(vistos)} clientes ({'com' if status else 'sem'} PDF de cobrança) | "
          f"Variação Semanal coluna {nova}: " + ", ".join(f"{NOMES_EMP.get(k, k)} {v/1000:,.0f}" for k, v in tot.items()))


if __name__ == "__main__":
    main()
