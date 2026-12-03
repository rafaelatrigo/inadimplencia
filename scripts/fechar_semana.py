"""
Fecha a semana na planilha: grava na planilha da semana (a que está terminando) as classificações de tratados feitas
pelo painel desde que ela foi montada, como se tivessem sido lançadas à mão:
  - acrescenta os títulos no fim da aba Tratados (status, observação e "(painel: nome, data)");
  - tira esses títulos da Base Atual (as fórmulas das outras abas são ajustadas e o Excel recalcula ao abrir).

  python scripts/fechar_semana.py --planilha "...\\Inadimplência_Carozzo_03122026.xlsx" --tratados dados/tratados.json
         --saida "...\\Inadimplência_Carozzo_03122026.xlsx"

Rodar ANTES de montar_planilha.py (que monta a semana nova levando só os Distratos).
Se não houver classificação nova, não grava nada.
"""
import sys, re, json, zipfile, shutil, pathlib, datetime, warnings
import openpyxl
from xml.sax.saxutils import escape
from comum import chave, parc_texto
from montar_planilha import (arg, cel, formula, estilos_linha, atributos_linha, trocar_linhas, serial, num,
                             COLS, TEXTO, DATAS, IGN)


def data_da_planilha(f):
    m = re.search(r"(\d{2})(\d{2})(\d{4})", f.stem)
    return datetime.date(int(m.group(3)), int(m.group(2)), int(m.group(1))) if m else None


def main():
    f = pathlib.Path(arg("--planilha")); saida = pathlib.Path(arg("--saida", str(f)))
    trat = json.load(open(arg("--tratados"), encoding="utf-8"))
    d0 = data_da_planilha(f)
    with warnings.catch_warnings():
        warnings.simplefilter("ignore")
        wbv = openpyxl.load_workbook(f, data_only=True)
    abas = {ws.title.strip(): ws.title for ws in wbv.worksheets}
    nome = lambda trecho: next(t for k, t in abas.items() if trecho in k)
    A_ATUAL, A_ANT, A_TRAT = nome("Base Atual"), nome("Base Anterior"), nome("Tratados")
    linhas = lambda ws: [r for r in ws.iter_rows(min_row=2, values_only=True) if r and r[0] and len(r) > 24 and r[3]]
    base = linhas(wbv[A_ATUAL])
    k_base = {chave(r[3], parc_texto(r[5])): r for r in base}
    k_trat = {chave(r[3], parc_texto(r[5])) for r in linhas(wbv[A_TRAT])}

    novos = []
    for t in trat:
        k = str(t.get("chave", "")).split("#")[0]
        if t.get("origem") != "painel" or not t.get("status") or k in k_trat or k in IGN or k not in k_base: continue
        if d0 and str(t.get("tratado_em") or "")[:10] < d0.isoformat(): continue
        novos.append((k_base[k], t)); k_trat.add(k)
    if not novos:
        print(f"Nada a gravar em {f.name}: nenhuma classificação nova do painel."); return
    sai = {chave(r[3], parc_texto(r[5])) for r, _ in novos}
    fica = [r for r in base if chave(r[3], parc_texto(r[5])) not in sai]

    tmp = saida.with_suffix(".tmp.d")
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

    def celulas(i, r, es):
        cs = []
        for j, col in enumerate(COLS):
            v = r[j]
            if col in DATAS and isinstance(v, (datetime.date, datetime.datetime)): v = serial(v)
            elif col == "F": v = parc_texto(v)
            elif col not in TEXTO and num(v) is not None: v = num(v)
            cs.append(cel(f"{col}{i}", v, es.get(col), forcar_texto=(col in TEXTO)))
        return cs

    # ---- Base Atual sem os classificados ----
    n_new = len(fica)
    x = ler(A_ATUAL); es = estilos_linha(x, 2); attr = atributos_linha(x, 2); out = []
    for i, r in enumerate(fica, start=2):
        cs = celulas(i, r, es)
        cs.append(formula(f"Z{i}", f"_xlfn.MAXIFS(O$2:O${n_new + 1},B$2:B${n_new + 1},B{i})", es.get("Z")))
        cs.append(cel(f"AA{i}", (r[26] if len(r) > 26 else None) or "Não", es.get("AA"), True))
        out.append(f'<row r="{i}" {attr}>' + "".join(cs) + "</row>")
    gravar(A_ATUAL, trocar_linhas(x, out, "AA"))

    # ---- Tratados: acrescenta no fim ----
    x = ler(A_TRAT)
    ult = max(int(n) for n in re.findall(r'<row r="(\d+)"', x))
    ult_a = max([int(n) for n in re.findall(r'<c r="A(\d+)"', x)] + [1])
    es = estilos_linha(x, ult_a if ult_a > 1 else ult); attr = atributos_linha(x, ult_a if ult_a > 1 else ult)
    # linhas a partir da primeira sem coluna A (as listas em AE/AF ocupam só as primeiras linhas)
    ini = ult_a + 1; novas = []
    for i, (r, t) in enumerate(novos, start=ini):
        cs = celulas(i, r, es)
        obs = (t.get("obs") or "").strip(); quem = (t.get("por") or "").strip()
        obs = (obs + " " if obs else "") + f"(painel: {quem + ' ' if quem else ''}{str(t.get('tratado_em') or '')[:10]})"
        cs.append(cel(f"Z{i}", r[25] if len(r) > 25 and isinstance(r[25], (int, float)) else num(r[14]), es.get("Z")))
        cs.append(cel(f"AA{i}", "Não", es.get("AA"), True))
        cs.append(cel(f"AB{i}", t["status"], es.get("AB"), True))
        cs.append(cel(f"AC{i}", obs, es.get("AC"), True))
        novas.append((i, cs))
    for i, cs in novas:
        m = re.search(r'(<row [^>]*?r="%d"[^>]*?)(/>|>(.*?)</row>)' % i, x, re.S)
        if m:   # a linha já existe (ex.: listas em AE/AF): junta as células antes das existentes
            x = x[:m.start()] + m.group(1).rstrip("/") + ">" + "".join(cs) + (m.group(3) or "") + "</row>" + x[m.end():]
        else:
            fim = x.index("</sheetData>"); x = x[:fim] + f'<row r="{i}" {attr}>' + "".join(cs) + "</row>" + x[fim:]
    n_t = ini + len(novas) - 1
    x = re.sub(r'(<dimension ref="A1:[A-Z]+)(\d+)', lambda m: m.group(1) + str(max(int(m.group(2)), n_t)), x)
    x = re.sub(r'(<autoFilter ref="A1:[A-Z]+)(\d+)', lambda m: m.group(1) + str(n_t), x)
    gravar(A_TRAT, x)

    # ---- intervalos da Base Atual nas outras abas ----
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
    destino = saida.with_suffix(".novo.xlsx")
    with zipfile.ZipFile(destino, "w", zipfile.ZIP_DEFLATED) as z:
        for nome_arq in ordem:
            p = tmp / nome_arq
            if p.exists(): z.write(p, nome_arq)
    shutil.rmtree(tmp)
    destino.replace(saida)
    print(f"OK: {saida.name} | {len(novos)} título(s) classificados pelo painel gravados na aba Tratados e tirados da Base Atual "
          f"(Base Atual {len(base)} -> {n_new} títulos, R$ {sum(float(r[22] or 0) for r in fica):,.2f})")


if __name__ == "__main__":
    main()
