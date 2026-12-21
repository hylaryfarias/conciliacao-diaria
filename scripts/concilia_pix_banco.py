#!/usr/bin/env python3
"""Etapa 2 · PIX: cruza os PIX da maquininha (e do PDV, onde o portal não cobre) com o extrato.

Uso:
    python3 scripts/concilia_pix_banco.py <extrato.xlsx> <pdv_cupons.xlsx> [portal1.xlsx ...] [--de AAAA-MM-DD] [--ate AAAA-MM-DD]

Sem --de/--ate, o período é o coberto pelos relatórios do portal (quando houver).

Extrato: export do painel de extratos (colunas Data, Descrição, Valor, Loja, Ag./Conta ...).
Entram só as linhas "RECEBIMENTO PIX". Regra medida no ROBS (01–13/10/2026, 54 de 54):
PIX cai D0 em dia útil; sábado, domingo e feriado caem no próximo dia útil. Sem taxa.

Casamento: mesma loja, mesmo valor, crédito na data da venda ou na primeira data
posterior em que há crédito. Venda posterior à última data do extrato = "AGUARDA EXTRATO",
que não é divergência.
"""
import glob
import sys
from pathlib import Path

import pandas as pd
from python_calamine import CalamineWorkbook

sys.path.insert(0, str(Path(__file__).parent))
from concilia_pix import carrega_lojas  # noqa: E402
from pdv_pix import HORA_VIRADA  # noqa: E402

FERIADOS = {pd.Timestamp("2026-10-12").date(), pd.Timestamp("2026-11-02").date(), pd.Timestamp("2026-11-15").date(), pd.Timestamp("2026-11-20").date()}


def proximo_util(d):
    """Dia previsto do crédito PIX: D0 em dia útil; sábado, domingo e feriado vão para o próximo dia útil."""
    d = pd.Timestamp(d)
    while d.weekday() >= 5 or d.date() in FERIADOS:
        d += pd.Timedelta(days=1)
    return d.date()
from pdv_pix import ler_pdv, pix_do_pdv  # noqa: E402
from portal_sicredi import ler_portais, ler_tef, pix_do_portal  # noqa: E402

RAIZ = Path(__file__).resolve().parent.parent


def chave_loja(nome: str) -> str:
    """'BIGGS 07 - JAMIL E ACAI' e 'BIGGS 07 E AÇAI' -> 'BIGGS 07'; 'ROBS' -> 'ROBS'."""
    t = str(nome).upper().replace("-", " ").split()
    return " ".join(t[:2]) if len(t) > 1 and t[1].isdigit() else t[0] if t else ""


def _extrato_bruto(caminho: str) -> pd.DataFrame:
    """Lê um ou mais exports do painel de extratos (separados por vírgula ou com curinga) e junta sem repetir
    lançamentos: exports de períodos sobrepostos são normais (ex.: 01–15/10 e 13–16/10)."""
    arqs = [a for parte in str(caminho).split(",") for a in (sorted(glob.glob(parte.strip())) or [parte.strip()])]
    partes = []
    for a in arqs:
        wb = CalamineWorkbook.from_path(a)
        rows = wb.get_sheet_by_name(wb.sheet_names[0]).to_python()
        h = next(i for i, r in enumerate(rows) if "Descrição" in r)
        partes.append(pd.DataFrame(rows[h + 1 :], columns=rows[h]))
    ex = pd.concat(partes, ignore_index=True)
    # a data vem como data pura em alguns exports e como data+hora (12:00:00) em outros: normaliza para data,
    # senão exports sobrepostos não se desduplicam e as linhas novas não casam (madrugada de 12/11 ficou sem par)
    if "Data" in ex.columns:
        ex["Data"] = pd.to_datetime(ex["Data"], errors="coerce").dt.date
    chave = [c for c in ("Data", "Descrição", "Valor", "Loja", "Saldo após") if c in ex.columns]
    ex = ex.drop_duplicates(subset=chave).reset_index(drop=True)
    # correções de categoria feitas pelo Financeiro no painel de extratos depois do export (entrada/extrato_categoria.csv:
    # loja;data;descricao;valor;categoria). Ex.: PIX da maquininha classificado como "Vendas no B2B" por engano.
    corr = RAIZ / "entrada" / "extrato_categoria.csv"
    if corr.exists() and "Categoria" in ex.columns:
        c = pd.read_csv(corr, sep=";", dtype=str).fillna("")
        for _, r in c.iterrows():
            m = (ex["Loja"].astype(str).str.strip() == r["loja"].strip()) & (pd.to_datetime(ex["Data"]).dt.date == pd.Timestamp(r["data"]).date()) \
                & (ex["Descrição"].astype(str).str.strip() == r["descricao"].strip()) & (pd.to_numeric(ex["Valor"], errors="coerce").round(2) == round(float(r["valor"]), 2))
            ex.loc[m, "Categoria"] = r["categoria"].strip()
    return ex


def ler_extrato(caminho: str, filiais_pdv=()) -> pd.DataFrame:
    """Só 'Vendas no Pix' (RECEBIMENTO PIX). Estornos, VR, transferências e demais categorias ficam fora.
    A coluna Loja é traduzida para o nome da filial no PDV pela chave 'MARCA NN'."""
    ex = _extrato_bruto(caminho)
    ex = ex[ex["Descrição"].astype(str).str.upper().str.startswith("RECEBIMENTO PIX")].copy()
    if "Categoria" in ex.columns and ex["Categoria"].astype(str).str.contains("Vendas no Pix").any():
        ex = ex[ex["Categoria"].astype(str) == "Vendas no Pix"]   # "Vendas no B2B" fica fora: venda B2B não passa na maquininha
    ex["Valor"] = pd.to_numeric(ex["Valor"], errors="coerce").fillna(0)
    ex["cent"] = (ex["Valor"] * 100).round().astype(int)
    ex["Data"] = pd.to_datetime(ex["Data"]).dt.date
    ex["Pagador"] = ex["Descrição"].str.replace("RECEBIMENTO PIX", "", regex=False).str.strip()
    mapa = {chave_loja(f): f for f in filiais_pdv}
    ex["Loja"] = ex["Loja"].map(lambda x: mapa.get(chave_loja(x), str(x)))
    return ex.reset_index(drop=True)


def ler_devolucoes(caminho: str, filiais_pdv=()) -> pd.DataFrame:
    """DEVOLUCAO PIX: a loja devolveu um PIX ao cliente (pagamento em duplicidade, em geral)."""
    ex = _extrato_bruto(caminho)
    ex = ex[ex["Descrição"].astype(str).str.upper().str.startswith("DEVOLUCAO PIX")].copy()
    ex["Valor"] = pd.to_numeric(ex["Valor"], errors="coerce").fillna(0)
    ex["cent"] = (ex["Valor"].abs() * 100).round().astype(int)
    ex["Data"] = pd.to_datetime(ex["Data"]).dt.date
    ex["doc"] = ex["Descrição"].str.extract(r"DEVOLUCAO PIX (\d+)")[0]
    mapa = {chave_loja(f): f for f in filiais_pdv}
    ex["Loja"] = ex["Loja"].map(lambda x: mapa.get(chave_loja(x), str(x)))
    return ex.reset_index(drop=True)


def pdv_sem_par_pix() -> pd.DataFrame:
    """Baixas PIX do PDV que ficaram sem par na máquina (etapa 1), para casar direto com o banco."""
    fs = sorted(glob.glob(str(RAIZ / "saida" / "concilia_pix_2*.xlsx")))
    if not fs:
        return pd.DataFrame()
    df = pd.concat([pd.read_excel(f, sheet_name="PDV sem par") for f in fs], ignore_index=True)
    # "PROVÁVEL FORMA ERRADA" é só uma pista (cartão no mesmo minuto na TEF); se o PIX do cupom caiu na conta, a
    # conta decide: o cupom também entra aqui (BIGGS 01, 01/11: oito TEF-PIX com crédito em 03/11 ficavam sem par)
    df = df[df["Status"].astype(str).str.startswith(("SEM PAR", "PROVÁVEL FORMA ERRADA"))].copy()
    df["Data"] = pd.to_datetime(df["Data"]).dt.date
    df["cent"] = (pd.to_numeric(df["Vl. pagamento"]) * 100).round().astype(int)
    return df



def _b2b() -> dict:
    """Pagadores de PIX que são clientes B2B (venda para empresa, não passa pelo PDV): entrada/b2b_pagadores.csv (doc;nome;cliente)."""
    f = RAIZ / "entrada" / "b2b_pagadores.csv"
    if not f.exists():
        return {}
    t = pd.read_csv(f, sep=";", dtype=str).fillna("")
    return {str(r["doc"]).strip(): (r.get("cliente") or r.get("nome") or "").strip() for _, r in t.iterrows()}
B2B = _b2b()

def classifica_sobra(sobra: pd.DataFrame, vendas: pd.DataFrame, devol: pd.DataFrame, res: pd.DataFrame | None = None, antes: pd.DataFrame | None = None) -> pd.DataFrame:
    """Crédito sem venda própria: devolvido (há DEVOLUCAO PIX do mesmo pagador e valor); máquina não registrou
    (há baixa PIX no PDV sem par); duplicidade (o MESMO pagador já pagou uma venda de mesmo valor na loja);
    PIX sem venda registrada (há venda de mesmo valor, mas paga por outro pagador: este cliente pagou e nem a
    máquina nem o PDV registraram a venda dele); ou outra natureza."""
    sobra = sobra.copy()
    sobra["doc"] = sobra["Descrição"].str.extract(r"RECEBIMENTO PIX (\d+)")[0]
    pagos = res[res["Status"].eq("CONCILIADO")].copy() if res is not None and len(res) else pd.DataFrame()
    if len(pagos):
        pagos["doc_pag"] = pagos["Pagador"].astype(str).str.extract(r"^(\d+)")[0]
    sp = pdv_sem_par_pix()
    usados_sp: set = set()
    usados_ant: set = set()     # cada venda de antes do período explica UMA linha do extrato (antes, a mesma venda de 31/10 "explicava" quatro linhas de 39,90 em 03/11)
    cls, evid, cupons = [], [], []
    for _, x in sobra.iterrows():
        # pagadores B2B conhecidos (entrada/b2b_pagadores.csv): venda para empresa, não passa pelo PDV
        if str(x['doc']) in B2B:
            cls.append('VENDA B2B'); evid.append(f"venda B2B para {B2B[str(x['doc'])]}, fora do PDV"); cupons.append(""); continue
        d = x["Data"]
        dias = {d - pd.Timedelta(days=k) for k in range(0, 4)}
        v = vendas[(vendas["Filial"] == x["Loja"]) & (vendas["cent"] == x["cent"]) & (vendas["Data"].isin(dias))]
        dv = devol[(devol["Loja"] == x["Loja"]) & (devol["cent"] == x["cent"]) & (devol["doc"] == x["doc"]) & (devol["Data"] >= d)]
        # cupom PIX sem máquina só explica o PIX da conta do MESMO dia de movimento (ou da madrugada seguinte, que o banco
        # credita no dia calendário seguinte). Nunca dias atrás: em 15/12 um PIX de 11/12 foi tomado como prova de um cupom
        # de 08/12 e o dia fechou errado (Financeiro: "inadmissível").
        hsp = pd.to_numeric(sp["Hora"].astype(str).str[:2], errors="coerce").fillna(12) if len(sp) else sp
        c = sp[(sp["Filial"] == x["Loja"]) & (sp["cent"] == x["cent"]) & ((sp["Data"] == d) | ((sp["Data"] == d - pd.Timedelta(days=1)) & (hsp < HORA_VIRADA))) & (~sp.index.isin(usados_sp))] if len(sp) else sp
        # venda de antes do período que cai dentro dele: até 4 dias para trás, igual às vendas do período (sábado 31/10 cai
        # na segunda 03/11; BIGGS 08 e 09 tinha 14 PIX assim marcados como "outra natureza" em novembro)
        ant = antes[(antes["Filial"] == x["Loja"]) & (antes["cent"] == x["cent"]) & (pd.to_datetime(antes["dt"]) >= pd.Timestamp(d) - pd.Timedelta(days=4)) & (pd.to_datetime(antes["dt"]) <= pd.Timestamp(d) + pd.Timedelta(days=1)) & (~antes.index.isin(usados_ant))] if antes is not None and len(antes) else pd.DataFrame()
        if len(dv):
            cls.append("PIX EM DUPLICIDADE · DEVOLVIDO"); evid.append(f"devolvido em {dv['Data'].iloc[0]:%d/%m} ao mesmo pagador")
        elif len(ant):
            r = ant.iloc[0]; usados_ant.add(ant.index[0])
            cls.append("VENDA ANTES DO PERÍODO"); evid.append(f"PIX de R$ {x['Valor']:.2f} na máquina em {pd.Timestamp(r['dt']):%d/%m %H:%M} (dia de movimento {pd.Timestamp(r['Data']):%d/%m}, antes do início do painel); caiu na conta já dentro do período")
        elif len(c):
            j = c.index[0]; usados_sp.add(j); r = sp.loc[j]
            cls.append("PIX PAGO · MÁQUINA NÃO REGISTROU"); evid.append(f"baixa PIX no PDV: cupom {r['Cupom']} de {r['Data']:%d/%m} {str(r['Hora'])[:5]} ({r['Caixa']}), sem aprovação na máquina"); cupons.append(str(r["Cupom"]))
        elif len(v):
            r = v.iloc[0]
            mesmo = pagos[(pagos["Filial"] == x["Loja"]) & (pagos["cent"] == x["cent"]) & (pagos["Data"].isin(dias)) & (pagos["doc_pag"] == str(x["doc"]))] if len(pagos) else pagos
            if len(mesmo):
                m = mesmo.iloc[0]
                cls.append("PIX EM DUPLICIDADE · A DEVOLVER"); evid.append(f"o mesmo pagador já pagou a venda de {m['Data']:%d/%m} {m['dt']:%H:%M} ({m['Fonte']}, {m['Ref']}); este é o segundo PIX dele")
            else:
                n_iguais = int(((sobra["Loja"] == x["Loja"]) & (sobra["cent"] == x["cent"]) & (sobra["Data"] == d)).sum()) + int(len(pagos[(pagos["Filial"] == x["Loja"]) & (pagos["cent"] == x["cent"]) & (pagos["Crédito"] == d)])) if len(pagos) else 1
                cls.append("PIX SEM VENDA REGISTRADA"); evid.append(f"entrou um PIX de R$ {x['Valor']:.2f} a mais que as vendas registradas; {n_iguais} PIX de mesmo valor no dia, o banco não traz hora, então o pagador da sobra se identifica pelo comprovante Sicredi (hora + pagador)")
        else:
            cls.append("OUTRA NATUREZA"); evid.append("sem venda de mesmo valor na loja em 4 dias; pagador " + ("CNPJ" if len(str(x["doc"])) == 14 else "CPF"))
        if cls[-1] != "PIX PAGO · MÁQUINA NÃO REGISTROU":
            cupons.append("")
    sobra["Classificação"] = cls; sobra["Evidência"] = evid; sobra["Cupom PDV"] = cupons
    return sobra


def vendas_pix(pdv_arq: str, portais: list[str], lojas: dict, tef: pd.DataFrame = pd.DataFrame()) -> pd.DataFrame:
    """Uma linha por PIX vendido. Fonte = maquininha onde houver relatório; senão PDV."""
    b = ler_pdv(pdv_arq)
    b["dt_pdv"] = pd.to_datetime(b["Data"].astype(str) + " " + b["Hora"].astype(str).str[:5])
    b.loc[b["dt_pdv"].dt.hour < HORA_VIRADA, "dt_pdv"] += pd.Timedelta(days=1)
    b["Dia movimento"] = b["Data"]
    b["Data calendário"] = b["dt_pdv"].dt.date
    p = pix_do_pdv(b).rename(columns={"dt_pdv": "dt"})[["Filial", "Data", "Dia movimento", "dt", "Cupom", "cent"]].assign(Fonte="PDV", Ref=lambda x: "cupom " + x["Cupom"].astype(str))
    partes = []
    for (filial, ec), df in ler_portais(portais, lojas).items():
        m = pix_do_portal(df)
        m = m[m["Status"].str.upper().isin({"AUTORIZADA", "APROVADA"})]
        partes.append(m[["Data", "dt", "cent"]].assign(Filial=filial, Fonte="Maquininha", Ref="aut. " + m["Cód. de autorização"].astype(str)))
        if len(tef):
            t = tef[(tef["Filial"] == filial) & (tef["Data"] >= df["Data"].min()) & (tef["Data"] <= df["Data"].max()) & (tef["Status"].str.upper() == "APROVADA")]
            partes.append(t[["Data", "dt", "cent"]].assign(Filial=filial, Fonte="Maquininha", Ref="TEF " + t["dt"].dt.strftime("%H:%M:%S")))
        # dias cobertos pelo portal saem do PDV para não contar duas vezes
        p = p[~((p["Filial"] == filial) & (p["Data"] >= df["Data"].min()) & (p["Data"] <= df["Data"].max()))]
    return pd.concat(partes + [p], ignore_index=True).sort_values(["Filial", "dt"]).reset_index(drop=True)


def casa_banco(v: pd.DataFrame, ex: pd.DataFrame, extrato_completo_ate=None) -> tuple[pd.DataFrame, pd.DataFrame]:
    # o último dia do export costuma estar incompleto (capturado no meio do dia): só os dias anteriores contam como lidos
    fim = extrato_completo_ate or (ex["Data"].max() - pd.Timedelta(days=1))
    usados: set = set()
    out = []
    for _, a in v.iterrows():
        c = ex[(ex["Loja"] == a["Filial"]) & (ex["cent"] == a["cent"]) & (ex["Data"] >= a["Data"]) & (~ex.index.isin(usados))]
        if len(c):
            j = c["Data"].idxmin()
            usados.add(j)
            out.append({**a.to_dict(), "Crédito": ex.loc[j, "Data"], "Pagador": ex.loc[j, "Pagador"],
                        "Dias": (ex.loc[j, "Data"] - a["Data"]).days, "Status": "CONCILIADO"})
        elif proximo_util(pd.Timestamp(a["dt"]).date()) > fim:     # previsão pela data calendário do pagamento
            out.append({**a.to_dict(), "Status": "AGUARDA EXTRATO"})
        elif a["Fonte"] == "PDV":
            out.append({**a.to_dict(), "Status": "SEM PAR NO BANCO · AGUARDA MAQUININHA"})
        else:
            out.append({**a.to_dict(), "Status": "NÃO CAIU NO BANCO"})
    return pd.DataFrame(out), ex[~ex.index.isin(usados)].copy()


def main() -> None:
    if len(sys.argv) < 3:
        sys.exit(__doc__)
    args = sys.argv[1:]
    de = ate = None
    if "--de" in args:
        i = args.index("--de"); de = pd.Timestamp(args[i + 1]).date(); del args[i:i + 2]
    if "--ate" in args:
        i = args.index("--ate"); ate = pd.Timestamp(args[i + 1]).date(); del args[i:i + 2]
    ext_ate = None
    if "--extrato-completo-ate" in args:
        i = args.index("--extrato-completo-ate"); ext_ate = pd.Timestamp(args[i + 1]).date(); del args[i:i + 2]
    tef = pd.DataFrame()
    if "--tef" in args:
        i = args.index("--tef"); tef = ler_tef(args[i + 1]); del args[i:i + 2]
    ex_arq, pdv_arq, portais = args[0], args[1], args[2:]
    lojas = carrega_lojas()
    v = vendas_pix(pdv_arq, portais, lojas, tef)
    ex = ler_extrato(ex_arq, v["Filial"].unique())
    v = v[v["Filial"].isin(ex["Loja"].unique())]  # só lojas presentes no extrato
    if portais and de is None and ate is None:
        v = v[v["Fonte"] == "Maquininha"]        # período = o que o portal cobre
    antes = pd.DataFrame()
    if de:
        antes = v[(v["Fonte"] == "Maquininha") & (v["Data"] < de)].copy()   # vendas da máquina antes do período (madrugada do dia anterior cai no banco já dentro dele)
        # Só conta como "venda de antes do período" a venda que NÃO caiu na conta antes do período. Quando o extrato
        # cobre dias anteriores, as vendas de antes casam primeiro com as linhas desses dias; o que sobra (sábado que
        # cai na segunda) é o que pode explicar um crédito dentro do período. Sem isso, um PIX de 30/10 já creditado
        # em 30/10 "roubava" a linha de 03/11 de um cupom TEF do próprio dia (BIGGS 07, 03/11: cinco cupons sem par).
        if len(antes):
            ex_antes = ex[ex["Data"] < de]
            if len(ex_antes):
                r_antes, _ = casa_banco(antes, ex_antes, de)
                caiu = r_antes["Status"].eq("CONCILIADO") if len(r_antes) else pd.Series(dtype=bool)
                chaves = set(zip(r_antes.loc[caiu, "Filial"], r_antes.loc[caiu, "dt"], r_antes.loc[caiu, "cent"])) if len(r_antes) else set()
                antes = antes[[(f, t, c) not in chaves for f, t, c in zip(antes["Filial"], antes["dt"], antes["cent"])]]
        v = v[(v["Data"] >= de) | (v["Fonte"].eq("PDV") & (v["Dia movimento"] >= de))]
    if ate:
        v = v[(v["Data"] <= ate) | (v["Fonte"].eq("PDV") & (v["Dia movimento"] <= ate))]
    d0, d1 = v["Data"].min(), v["Data"].max()
    ex = ex[(ex["Data"] >= d0) & (ex["Loja"].isin(v["Filial"].unique()))]   # só o período e as lojas com venda
    res, sobra = casa_banco(v, ex, ext_ate)
    sobra = classifica_sobra(sobra, v, ler_devolucoes(ex_arq, v["Filial"].unique()), res, antes)

    resumo = []
    for (f, d), g in res.groupby(["Filial", "Data"]):
        resumo.append({
            "Filial": f, "Venda": d, "Fonte": "/".join(sorted(g["Fonte"].unique())),
            "PIX vendido (qtd)": len(g), "PIX vendido (R$)": g["cent"].sum() / 100,
            "Caiu no banco (R$)": g[g["Status"] == "CONCILIADO"]["cent"].sum() / 100,
            "Crédito em": ", ".join(sorted({str(x) for x in g["Crédito"].dropna()})) if "Crédito" in g else "",
            "Aguarda extrato (R$)": g[g["Status"] == "AGUARDA EXTRATO"]["cent"].sum() / 100,
            "Não caiu (R$)": g[g["Status"] == "NÃO CAIU NO BANCO"]["cent"].sum() / 100,
            "PDV sem par no banco (R$)": g[g["Status"].str.startswith("SEM PAR NO BANCO")]["cent"].sum() / 100,
        })
    resumo = pd.DataFrame(resumo)
    out = RAIZ / "saida" / f"concilia_pix_banco_{d0:%Y-%m-%d}_a_{d1:%Y-%m-%d}.xlsx"
    res["Valor"] = res["cent"] / 100
    cols = ["Filial", "Data", "dt", "Fonte", "Ref", "Valor", "Status", "Crédito", "Dias", "Pagador"]
    with pd.ExcelWriter(out) as xw:
        resumo.to_excel(xw, sheet_name="Resumo loja x dia", index=False)
        res[[c for c in cols if c in res.columns]].to_excel(xw, sheet_name="Venda x banco", index=False)
        res[res["Status"] != "CONCILIADO"][[c for c in cols if c in res.columns]].to_excel(xw, sheet_name="Pendências", index=False)
        sobra[["Loja", "Data", "Descrição", "Valor", "Classificação", "Evidência", "Cupom PDV"]].sort_values(["Loja", "Data"]).to_excel(xw, sheet_name="Banco sem venda", index=False)
    n = res["Status"].value_counts()
    print(f"Vendas {d0:%d/%m}–{d1:%d/%m} · extrato até {ex['Data'].max():%d/%m}: {len(ex)} PIX R$ {ex['cent'].sum()/100:,.2f} | vendas PIX {len(res)} | "
          f"conciliado {n.get('CONCILIADO',0)} | aguarda extrato {n.get('AGUARDA EXTRATO',0)} | "
          f"não caiu {n.get('NÃO CAIU NO BANCO',0)} | PDV sem par no banco {int(res['Status'].str.startswith('SEM PAR NO BANCO').sum())} | banco sem venda {len(sobra)} {sobra['Classificação'].value_counts().to_dict() if len(sobra) else ''}")
    print(f"gravado em {out}\n")
    print(resumo.to_string(index=False))


if __name__ == "__main__":
    main()
