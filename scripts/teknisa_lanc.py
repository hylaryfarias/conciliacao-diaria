"""Teknisa Retail: monta o relatório de cupons (layout Cloudfy) de uma loja a partir de
  (a) exports 'Vendas Realizadas no Período' (XLS todas as colunas - com grupo): uma venda por linha 'Total (Venda: …)',
      com a forma de pagamento SÓ quando o dia já foi consolidado na Teknisa; e
  (b) exports 'Manutenção dos Lançamentos do Caixa' (um arquivo por caixa/turno): Entrada/Saída por Nr. Venda, com
      hora do pagamento e forma, sempre presentes. Cada arquivo é atribuído à loja/caixa pelo cruzamento do Nr. Venda
      com as vendas do export (a) na mesma data.
Nos dias cobertos por (b) valem os lançamentos (hora = hora do pagamento); nos demais, o export (a).
Uso: python3 scripts/teknisa_lanc.py <saida_dir> <loja>=<sigla>=<export.xlsx> [...] -- <pasta_lancamentos> [...]
"""
import glob, re, sys
from collections import Counter, defaultdict
import pandas as pd
sys.path.insert(0, __file__.rsplit("/", 1)[0])
from teknisa_cupons import forma, VIRADA_H

def ler_export(arq: str):
    """-> {(caixa, nven): {"dt": Timestamp, "cup": str, "cli": str, "mod": str, "pags": [(forma, valor)], "itens": n}}"""
    d = pd.read_excel(arq, header=None); out = {}; itens = 0
    for _, r in d.iterrows():
        c0 = str(r[0])
        if c0.startswith("Total (Venda:"):
            m = re.search(r"Caixa : (\d+) \| Nr\. Ven\.: (\d+) \| Dt\. Ven\.: (\d\d/\d\d/\d{4} \d\d:\d\d:\d\d) \| Cup\./N\. Fiscal: ([^|]*)\| Cli\./Cons\.: ([^|]*)\|.*Modalidade: ([^|)]*)(?:\|(.*))?\)$", c0)
            if m:
                caixa, nven, dt, cup, cli, mod, pags = m.groups()
                pg = [(p.rsplit(": R$", 1)[0].strip(), float(p.rsplit(": R$", 1)[1].replace(".", "").replace(",", "."))) for p in [x.strip() for x in (pags or "").split("|") if x.strip()]]
                tot = pd.to_numeric(r[8], errors="coerce") if len(r) > 8 else float("nan")   # Vr. Total da venda (linha Total)
                out[(int(caixa), int(nven))] = {"dt": pd.to_datetime(dt, dayfirst=True), "cup": cup.strip(), "cli": cli.strip(), "mod": mod.strip(), "pags": pg, "itens": itens, "tot": None if pd.isna(tot) else round(float(tot), 2)}
            itens = 0
        elif c0 not in ("nan", "Código") and not c0.startswith(("Unidade:", "Total (")):
            itens += 1
    return out

def mov(dt): return (dt - pd.Timedelta(hours=VIRADA_H)).date()

def main():
    args = sys.argv[1:]
    ate = None
    if "--ate" in args:   # só dias de movimento até esta data (o resto vem de outro relatório)
        j = args.index("--ate"); ate = pd.Timestamp(args[j + 1]).date(); del args[j:j + 2]
    saida = args[0]; i = args.index("--")
    lojas = {}   # loja -> (sigla, vendas)
    for spec in args[1:i]:
        loja, sigla, arq = spec.split("=", 2)
        v = {}
        for a in arq.split(","):            # vários exports da mesma loja (períodos diferentes) se juntam
            v.update(ler_export(a.strip()))
        lojas[loja] = (sigla, v)
    # índice (nven, data calendário) -> {(loja, caixa)}
    idx = defaultdict(set); idx_pag = defaultdict(set)   # (nven, data, forma, centavos) -> {(loja, caixa)}: a chave mais precisa
    for loja, (_, v) in lojas.items():
        for (cx, n), x in v.items():
            idx[(n, x["dt"].date())].add((loja, cx, x["tot"]))
            for f_, val in x["pags"]: idx_pag[(n, x["dt"].date(), f_.upper().strip(), round(val * 100))].add((loja, cx))
    # lançamentos: atribui cada arquivo
    lanc = defaultdict(list)   # (loja, caixa) -> rows
    amb = []
    for pasta in args[i + 1:]:
        for f in sorted(glob.glob(f"{pasta}/**/*.xlsx", recursive=True)):
            try: d = pd.read_excel(f)
            except Exception: continue
            if "Tipo de Movimento" not in d.columns: continue
            d = d[d["Tipo de Movimento"].isin(["Entrada", "Saída"]) & d["Nr. Venda"].notna()].copy()
            if not len(d): continue
            d["n"] = pd.to_numeric(d["Nr. Venda"], errors="coerce"); d["h"] = pd.to_datetime(d["Horário de inclusão"], dayfirst=True, errors="coerce")
            d = d[d["n"].notna() & d["h"].notna()]
            # loja do arquivo: pelo Nr. Venda + data (com o valor da venda quando o export o traz); caixa: pela forma+valor
            # quando o export já tem a forma; senão pelo caixa mais frequente entre as vendas com Nr. Venda + data
            sc_loja = Counter(); sc_cx = Counter(); sc_cx2 = Counter()
            d["sg"] = d["Tipo de Movimento"].map({"Entrada": 1, "Saída": -1}); d["vv"] = pd.to_numeric(d["Valor"], errors="coerce").fillna(0) * d["sg"]
            for n, g in d.groupby("n"):
                h = g["h"].min(); liq = round(g["vv"].sum(), 2)
                for dd in (0, -1, 1):
                    k = (int(n), (h + pd.Timedelta(days=dd)).date())
                    if k in idx:
                        for (lj, cx, tot) in idx[k]:
                            if tot is None or abs(tot - liq) <= 0.05: sc_loja[lj] += 1; sc_cx2[(lj, cx)] += 1
                        break
                for (f_, gg) in g.groupby("Tipo Recebimento"):
                    val = round(gg["vv"].sum() * 100)
                    for dd in (0, -1, 1):
                        k = (int(n), (h + pd.Timedelta(days=dd)).date(), str(f_).upper().strip(), val)
                        if k in idx_pag:
                            for lc in idx_pag[k]: sc_cx[lc] += 1
                            break
            best = sc_loja.most_common(2); nv = d["n"].nunique()
            if not best or best[0][1] < 0.6 * nv or (best[0][1] < 0.8 * nv and len(best) > 1 and best[1][1] > 0.5 * best[0][1]):
                amb.append((f.rsplit("/", 1)[-1], len(d), best[:2])); continue
            loja_f = best[0][0]
            cxs = [(c, k) for (lj, c), k in sc_cx.most_common() if lj == loja_f] or [(c, k) for (lj, c), k in sc_cx2.most_common() if lj == loja_f]
            lanc[(loja_f, cxs[0][0] if cxs else 1)].append(d)
    print(f"arquivos de lançamentos atribuídos: {sum(len(v) for v in lanc.values())} · ambíguos/sem par: {len(amb)}")
    for a in amb[:40]: print("   ??", a)
    # monta por loja
    for loja, (sigla, vendas) in lojas.items():
        rows = []; dias_lanc = set(); cupons_lanc = set()
        for (lj, cx), parts in lanc.items():
            if lj != loja: continue
            d = pd.concat(parts, ignore_index=True)
            antes = len(d); d = d.drop_duplicates(subset=["Nr. Movto.", "Tipo de Movimento", "Nr. Venda", "Valor"])   # o mesmo caixa/turno exportado duas vezes
            if len(d) < antes: print(f"   {loja} caixa {cx}: {antes - len(d)} lançamentos repetidos entre arquivos descartados")
            d["mov"] = d["h"].map(mov); dias_lanc |= set(d["mov"])
            d["sinal"] = d["Tipo de Movimento"].map({"Entrada": 1, "Saída": -1}); d["v"] = pd.to_numeric(d["Valor"], errors="coerce").fillna(0) * d["sinal"]
            # caixa de cada venda: o do export cuja venda (Nr. Venda, data, valor) bate; senão o caixa majoritário do arquivo
            liq_venda = d.groupby(["n", "mov"])["v"].sum().round(2)
            for (n, mv, f_), g in d.groupby(["n", "mov", "Tipo Recebimento"]):
                val = round(g["v"].sum(), 2)
                if abs(val) < 0.005: continue
                h0 = g["h"].min(); liq = liq_venda[(n, mv)]
                cxv = cx
                for dd in (0, 1, -1):
                    dt_ = (h0 + pd.Timedelta(days=dd)).date()
                    cands = [c for (lj, c) in idx_pag.get((int(n), dt_, str(f_).upper().strip(), round(val * 100)), set()) if lj == loja]
                    if not cands:   # export sem a forma: Nr. Venda + data, se só um caixa da loja tem essa venda
                        ent = [c for (lj, c, tot) in idx.get((int(n), dt_), set()) if lj == loja and (tot is None or abs(tot - liq) <= 0.05)]
                        if len(set(ent)) == 1: cands = ent
                    if cands: cxv = cx if cx in cands else cands[0]; break
                x = vendas.get((cxv, int(n)), {}); cupons_lanc.add(cxv * 1_000_000 + int(n))
                rows.append({"Filial": loja, "Caixa": f"{cxv:03d} - {sigla} - TEKNISA {cxv:03d}", "Data": mv.strftime("%d/%m/%Y"), "Cupom": cxv * 1_000_000 + int(n), "Hora": h0.strftime("%H:%M:%S"),
                             "Itens": x.get("itens", 0), "Chave": x.get("cup", ""), "CPF/CNPJ": "", "Nome do cliente": x.get("cli", ""), "Desc. pagam.": forma(str(f_)), "Nr. parc": 1,
                             "Vl. pagamento": val, "Modalidade": x.get("mod", ""), "Forma Teknisa": str(f_).strip(), "Fonte": "lancamentos"})
        sem_pg = Counter(); usados_exp = 0
        for (cx, n), x in vendas.items():
            mv = mov(x["dt"])
            if cx * 1_000_000 + n in cupons_lanc: continue          # já veio pelos lançamentos do caixa
            if not x["pags"]: sem_pg[mv] += 1; continue              # sem forma no export e sem lançamento: fica de fora (contado)
            for f_, val in x["pags"]:
                usados_exp += 1
                rows.append({"Filial": loja, "Caixa": f"{cx:03d} - {sigla} - TEKNISA {cx:03d}", "Data": mv.strftime("%d/%m/%Y"), "Cupom": cx * 1_000_000 + n, "Hora": x["dt"].strftime("%H:%M:%S"),
                             "Itens": x["itens"], "Chave": x["cup"], "CPF/CNPJ": "", "Nome do cliente": x["cli"], "Desc. pagam.": forma(f_), "Nr. parc": 1, "Vl. pagamento": val, "Modalidade": x["mod"], "Forma Teknisa": f_, "Fonte": "vendas"})
        df = pd.DataFrame(rows)
        if len(df) and ate is not None: df = df[pd.to_datetime(df["Data"], dayfirst=True) <= pd.Timestamp(ate)]
        if not len(df): print(loja, "sem linhas"); continue
        df["_d"] = pd.to_datetime(df["Data"], dayfirst=True); df = df.sort_values(["_d", "Hora"]).drop(columns="_d")
        de, ate = pd.to_datetime(df["Data"], dayfirst=True).min(), pd.to_datetime(df["Data"], dayfirst=True).max()
        out = f"{saida}/pdv_cupons_teknisa_{sigla.lower()}_{de:%Y-%m-%d}_a_{ate:%Y-%m-%d}.xlsx"; df.to_excel(out, index=False)
        porDia = df.groupby("Data")["Cupom"].nunique().to_dict()
        print(f"{loja}: {len(df)} pagamentos · dias com lançamentos: {sorted(x.strftime('%d/%m') for x in dias_lanc)} · {usados_exp} pagamentos vindos do export · vendas SEM forma e sem lançamentos: {dict(sorted((k.strftime('%d/%m'), v) for k, v in sem_pg.items()))} · {out}")
        print("   vendas por dia:", {k: v for k, v in sorted(porDia.items(), key=lambda kv: (kv[0][6:], kv[0][3:5], kv[0][:2]))})

if __name__ == "__main__":
    main()
