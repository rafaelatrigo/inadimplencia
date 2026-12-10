"""
Leva para a planilha da semana (Excel) as classificações de tratados feitas pelo painel:
  - título classificado no painel e ainda na Base Atual  -> sai da Base Atual e entra no fim da aba Tratados;
  - título que já está na aba Tratados e teve o status/observação mudado no painel DEPOIS da última gravação da
    planilha -> status (AB) e observação (AC) atualizados;
  - classificação desfeita no painel depois da última gravação da planilha -> a linha sai da aba Tratados e o título
    volta para a Base Atual.
Mudanças feitas direto no Excel depois disso valem (a planilha fica mais nova que a classificação do painel).
Só vale para as classificações da semana da planilha (e Distratos, que passam de semana).

  python scripts/sincronizar_planilha.py --planilha "...\\Inadimplência_Carozzo_03122026.xlsx"
         --tratados dados/tratados.json [--removidos dados/tratados_removidos.json] [--saida <outro arquivo>]

Sem --saida grava na própria planilha (por cima, via arquivo temporário). Se a planilha estiver aberta no Excel,
o Windows não deixa gravar: o script sai com código 3 e nada muda (o serviço tenta de novo depois).
Usado pelo serviço local ao longo da semana e pela atualização de quinta antes de montar a planilha nova.
"""
import sys, re, json, zipfile, shutil, pathlib, datetime, warnings, os
import openpyxl
from xml.sax.saxutils import escape
from comum import lista_clientes_calc, chave, parc_texto, cfg as ler_cfg
from montar_planilha import (arg, cel, formula, estilos_linha, atributos_linha, trocar_linhas, serial, num,
                             COLS, TEXTO, DATAS, IGN)

ci = openpyxl.utils.column_index_from_string


def data_da_planilha(f):
    m = re.search(r"(\d{2})(\d{2})(\d{4})", f.stem)
    return datetime.date(int(m.group(3)), int(m.group(2)), int(m.group(1))) if m else None


def quando(s):
    try: return datetime.datetime.fromisoformat(str(s or "1900-01-01")[:19])
    except ValueError: return datetime.datetime(1900, 1, 1)


def obs_painel(t):
    obs = (t.get("obs") or "").strip(); quem = (t.get("por") or "").strip()
    return (obs + " " if obs else "") + f"(painel: {quem + ' ' if quem else ''}{str(t.get('tratado_em') or '')[:10]})"


def celulas(i, vals, es):
    """vals: valores A..Y (como lidos pelo openpyxl)."""
    cs = []
    for j, col in enumerate(COLS):
        v = vals[j] if j < len(vals) else None
        if col in DATAS and isinstance(v, (datetime.date, datetime.datetime)): v = serial(v)
        elif col == "F": v = parc_texto(v)
        elif col not in TEXTO and num(v) is not None: v = num(v)
        cs.append(cel(f"{col}{i}", v, es.get(col), forcar_texto=(col in TEXTO)))
    return cs


def reescrever_tratados(x, linhas):
    """Troca as colunas A..AC das linhas 2+ da aba Tratados por `linhas` (listas de células já montadas, uma por linha,
    começando na 2). As outras colunas (listas em AE/AF etc.) ficam onde estão."""
    ini = x.index("<sheetData>") + len("<sheetData>"); fim = x.index("</sheetData>")
    rows = {}
    for m in re.finditer(r'<row ([^>]*?)r="(\d+)"([^>]*?)(?:/>|>(.*?)</row>)', x[ini:fim], re.S):
        n = int(m.group(2)); attrs = re.sub(r'\s*spans="[^"]*"', "", (m.group(1) + m.group(3)).strip().rstrip("/"))
        cells = re.findall(r'(<c r="([A-Z]+)\d+"(?:[^>/]|/(?!>))*?(?:/>|>.*?</c>))', m.group(4) or "", re.S)
        rows[n] = (attrs, cells)
    m1 = re.search(r'<row [^>]*?r="1"[^>]*?(?:/>|>.*?</row>)', x[ini:fim], re.S)
    attr_padrao = rows.get(2, ("", []))[0]
    corpo = []
    for n in sorted(set(k for k in rows if k > 1) | set(range(2, len(linhas) + 2))):
        outras = [c for c, col in rows.get(n, ("", []))[1] if ci(col) > ci("AC")]
        novas = linhas[n - 2] if n - 2 < len(linhas) else []
        if not novas and not outras: continue
        corpo.append(f'<row r="{n}" {rows[n][0] if n in rows else attr_padrao}>' + "".join(novas) + "".join(outras) + "</row>")
    x = x[:ini] + (m1.group(0) if m1 else "") + "".join(corpo) + x[fim:]
    n_t = max(len(linhas) + 1, 2)
    x = re.sub(r'(<autoFilter ref="A1:[A-Z]+)(\d+)', lambda m: m.group(1) + str(n_t), x)
    x = re.sub(r'(<dimension ref="A1:[A-Z]+)(\d+)', lambda m: m.group(1) + str(max(int(m.group(2)), n_t)), x)
    return x


def sincronizar(f, trat, removidos, saida):
    cfg = ler_cfg()
    ficam = {x.lower() for x in cfg.get("tratados_que_ficam", ["Distrato"])}
    d0 = data_da_planilha(f)
    t_plan = datetime.datetime.fromtimestamp(f.stat().st_mtime)
    with warnings.catch_warnings():
        warnings.simplefilter("ignore")
        wbv = openpyxl.load_workbook(f, data_only=True)
    abas = {ws.title.strip(): ws.title for ws in wbv.worksheets}
    nome = lambda trecho: next(t for k, t in abas.items() if trecho in k)
    A_ATUAL, A_TRAT = nome("Base Atual"), nome("Tratados")
    linhas = lambda ws: [list(r) for r in ws.iter_rows(min_row=2, values_only=True) if r and r[0] and len(r) > 24 and r[3]]
    base = linhas(wbv[A_ATUAL]); tratl = linhas(wbv[A_TRAT])
    kk = lambda r: chave(r[3], parc_texto(r[5]))
    k_base = {kk(r): r for r in base}; k_trat = {kk(r): r for r in tratl}

    # classificações do painel válidas para a semana desta planilha
    painel = {}
    for t in trat:
        k = str(t.get("chave", "")).split("#")[0]
        if t.get("origem") != "painel" or not t.get("status") or k in IGN: continue
        if str(t["status"]).lower() not in ficam and d0 and str(t.get("tratado_em") or "")[:10] < d0.isoformat(): continue
        painel[k] = t
    novos = [(k_base[k], t) for k, t in painel.items() if k in k_base and k not in k_trat]
    mudados = {k: t for k, t in painel.items() if k in k_trat and quando(t.get("tratado_em")) > t_plan
               and (str(k_trat[k][27] or "") != t["status"] or str(k_trat[k][28] or "") != obs_painel(t))}
    desfeitos = {}
    for rm in removidos:
        k = str(rm.get("chave", "")).split("#")[0]
        if k in k_trat and k not in painel and quando(rm.get("em")) > t_plan: desfeitos[k] = rm
    forcar = "--refazer-regra" in sys.argv
    if not (novos or mudados or desfeitos or forcar):
        print(f"Nada a gravar em {f.name}."); return 0

    # ---- novas listas ----
    trat_final = []
    for r in tratl:
        k = kk(r)
        if k in desfeitos: continue
        r = r + [None] * max(0, 29 - len(r))
        if k in mudados: r[27] = mudados[k]["status"]; r[28] = obs_painel(mudados[k])
        trat_final.append(r)
    for r, t in novos:
        r = list(r) + [None] * max(0, 29 - len(r))
        r[25] = r[25] if isinstance(r[25], (int, float)) else num(r[14]); r[26] = "Não"; r[27] = t["status"]; r[28] = obs_painel(t)
        trat_final.append(r)
    sai = {kk(r) for r, _ in novos}
    base_final = [r for r in base if kk(r) not in sai] + [list(k_trat[k][:25]) + [None, "Não"] for k in desfeitos]
    # ---- regra dos 10 dias refeita com os tratados de agora (igual ao painel): cliente só fica na Base Atual se
    #      tiver algum título com mais de N dias que NÃO esteja classificado; os de até N dias acompanham ----
    regra = int(cfg.get("regra_dias", 10))
    k_tf = {kk(r) for r in trat_final}; ja = {kk(r) for r in base_final}
    f_csv = None
    if d0:
        ent = pathlib.Path(__file__).resolve().parent.parent / cfg.get("pasta_entrada", "entrada")
        cands = sorted(ent.glob(f"relatorio*{d0.isoformat()}*.csv")) if ent.is_dir() else []
        f_csv = cands[-1] if cands else None
    if f_csv:   # títulos do Sienge da semana que tinham ficado de fora pela regra e agora podem voltar
        import csv as _csv
        excl_tc = set(cfg.get("excluir_tc", []))
        for r in _csv.DictReader(open(f_csv, encoding="utf-8-sig")):
            k = chave(r["Documento"], r["Parc"])
            if r["Data vecto"][:10] > d0.isoformat() or r["TC"] in excl_tc or k in IGN or k in k_tf or k in ja: continue
            vals = list(r.values())[:25]
            for j in (0, 10):
                try: vals[j] = datetime.datetime.fromisoformat(vals[j][:10])
                except Exception: pass
            base_final.append(vals + [None, "Não"]); ja.add(k)
    maior = {}
    for r in base_final:
        c = str(r[2]).split(".")[0].strip(); maior[c] = max(maior.get(c, 0), int(float(r[14] or 0)))
    fora = [r for r in base_final if maior[str(r[2]).split(".")[0].strip()] <= regra]
    base_final = [r for r in base_final if maior[str(r[2]).split(".")[0].strip()] > regra]
    k_ini = {kk(r) for r in base}
    fora = [r for r in fora if kk(r) in k_ini]
    voltam = [r for r in base_final if kk(r) not in k_ini and kk(r) not in set(desfeitos)]
    if fora: print(f"Regra dos {regra} dias: {len(fora)} título(s) saíram da Base Atual ({', '.join(sorted({str(r[1]) for r in fora}))})")
    if voltam: print(f"Regra dos {regra} dias: {len(voltam)} título(s) voltaram para a Base Atual ({', '.join(sorted({str(r[1]) for r in voltam}))})")
    base_final.sort(key=lambda r: (str(r[24] or ""), str(r[1] or ""), str(r[0] or "")))

    tmp = saida.with_name(saida.stem + ".tmp.d")
    if tmp.exists(): shutil.rmtree(tmp)
    with zipfile.ZipFile(f) as z: z.extractall(tmp)
    wbx = (tmp / "xl/workbook.xml").read_text(encoding="utf-8")
    rels = (tmp / "xl/_rels/workbook.xml.rels").read_text(encoding="utf-8")
    alvo = {}
    for n_, rid in re.findall(r'<sheet [^>]*name="([^"]+)"[^>]*r:id="([^"]+)"', wbx):
        m = re.search(r'<Relationship [^>]*Id="%s"[^>]*>' % rid, rels)
        alvo[n_.replace("&amp;", "&")] = tmp / "xl" / re.search(r'Target="([^"]+)"', m.group(0)).group(1)
    ler = lambda a: alvo[a].read_text(encoding="utf-8")
    gravar = lambda a, x: alvo[a].write_text(x, encoding="utf-8")

    # ---- Base Atual ----
    n_new = len(base_final)
    x = ler(A_ATUAL); es = estilos_linha(x, 2); attr = atributos_linha(x, 2); out = []
    for i, r in enumerate(base_final, start=2):
        cs = celulas(i, r, es)
        cs.append(formula(f"Z{i}", f"_xlfn.MAXIFS(O$2:O${n_new + 1},B$2:B${n_new + 1},B{i})", es.get("Z")))
        cs.append(cel(f"AA{i}", (r[26] if len(r) > 26 else None) or "Não", es.get("AA"), True))
        out.append(f'<row r="{i}" {attr}>' + "".join(cs) + "</row>")
    gravar(A_ATUAL, trocar_linhas(x, out, "AA"))

    # ---- Tratados ----
    x = ler(A_TRAT)
    es = estilos_linha(x, 2) or estilos_linha(x, max(int(n) for n in re.findall(r'<row r="(\d+)"', x)))
    lin = []
    for i, r in enumerate(trat_final, start=2):
        cs = celulas(i, r, es)
        cs.append(cel(f"Z{i}", r[25] if isinstance(r[25], (int, float)) else num(r[25]), es.get("Z")))
        cs.append(cel(f"AA{i}", r[26] or "Não", es.get("AA"), True))
        cs.append(cel(f"AB{i}", r[27], es.get("AB"), True))
        cs.append(cel(f"AC{i}", r[28], es.get("AC"), True))
        lin.append(cs)
    gravar(A_TRAT, reescrever_tratados(x, lin))

    # ---- _Calc: lista de clientes (linha 47+) = Base Atual + Base Anterior, para o Top Inadimplentes ----
    a_calc = next((t for k, t in abas.items() if k == "_Calc"), None)
    a_ant = next((t for k, t in abas.items() if "Base Anterior" in k), None)
    if a_calc and a_calc in alvo:
        ant_nomes = [str(r[1]).strip() for r in linhas(wbv[a_ant])] if a_ant else []
        clientes = list(dict.fromkeys([str(r[1]).strip() for r in base_final] + ant_nomes))
        xc, cap = lista_clientes_calc(ler(a_calc), clientes)
        gravar(a_calc, xc)
        if len(clientes) > cap: print(f"AVISO: _Calc comporta {cap} clientes e há {len(clientes)}; o Top Inadimplentes fica incompleto")

    # ---- intervalos da Base Atual nas outras abas; recálculo ao abrir ----
    nome_xml = re.escape("'" + escape(A_ATUAL).replace("'", "''") + "'!")
    for a, p in alvo.items():
        if a == A_ATUAL: continue
        t0 = p.read_text(encoding="utf-8")
        t1 = re.sub("(" + nome_xml + r"\$?[A-Z]+\$?2:\$?[A-Z]+\$?)(\d+)",
                    lambda m: m.group(0) if int(m.group(2)) > 5000 else m.group(1) + str(n_new + 1), t0)
        if t1 != t0: p.write_text(t1, encoding="utf-8")
    wbx = re.sub(r"(_xlnm\._FilterDatabase[^>]*>'?" + re.escape(escape(A_ATUAL)) + r"'?!\$A\$1:\$[A-Z]+\$)\d+", lambda m: m.group(1) + str(n_new + 1), wbx)
    wbx = re.sub(r"<calcPr([^>]*?)/>", lambda m: "<calcPr" + re.sub(r'\s*fullCalcOnLoad="[^"]*"', "", m.group(1)) + ' fullCalcOnLoad="1"/>', wbx)
    (tmp / "xl/workbook.xml").write_text(wbx, encoding="utf-8")
    cc = tmp / "xl/calcChain.xml"
    if cc.exists():
        cc.unlink()
        ct = (tmp / "[Content_Types].xml").read_text(encoding="utf-8")
        (tmp / "[Content_Types].xml").write_text(re.sub(r'<Override [^>]*calcChain[^>]*/>', "", ct), encoding="utf-8")
        r_ = (tmp / "xl/_rels/workbook.xml.rels").read_text(encoding="utf-8")
        (tmp / "xl/_rels/workbook.xml.rels").write_text(re.sub(r'<Relationship [^>]*calcChain[^>]*/>', "", r_), encoding="utf-8")
    with zipfile.ZipFile(f) as zorig:
        ordem = [i.filename for i in zorig.infolist()]
    destino = saida.with_name(saida.stem + ".novo.xlsx")
    with zipfile.ZipFile(destino, "w", zipfile.ZIP_DEFLATED) as z:
        for nome_arq in ordem:
            p = tmp / nome_arq
            if p.exists(): z.write(p, nome_arq)
    shutil.rmtree(tmp)
    try:
        os.replace(destino, saida)
    except PermissionError:
        destino.unlink(missing_ok=True)
        print(f"BLOQUEADA: {saida.name} está aberta no Excel; nada foi gravado."); return 3
    print(f"OK: {saida.name} | Tratados: +{len(novos)} novo(s), {len(mudados)} alterado(s), {len(desfeitos)} desfeito(s) | "
          f"Base Atual {len(base)} -> {n_new} títulos, R$ {sum(float(r[22] or 0) for r in base_final):,.2f}")
    return 1


def main():
    f = pathlib.Path(arg("--planilha")); saida = pathlib.Path(arg("--saida", str(f)))
    trat = json.load(open(arg("--tratados"), encoding="utf-8")) if arg("--tratados") and pathlib.Path(arg("--tratados")).exists() else []
    rem = json.load(open(arg("--removidos"), encoding="utf-8")) if arg("--removidos") and pathlib.Path(arg("--removidos")).exists() else []
    r = sincronizar(f, trat, rem, saida)
    sys.exit(3 if r == 3 else 0)


if __name__ == "__main__":
    main()
