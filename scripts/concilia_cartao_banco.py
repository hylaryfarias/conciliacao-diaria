#!/usr/bin/env python3
"""Etapa 2 · cartão: o que a Sicredi devia pagar × o que caiu na conta.

Uso:
    python3 scripts/concilia_cartao_banco.py <extrato.xlsx[,...]> <portal1.xlsx> [portal2.xlsx ...] --de AAAA-MM-DD --ate AAAA-MM-DD [--aluguel "entrada/aluguel/*.xlsx"]

A chave é (loja, data de pagamento, produto, bandeira). O portal Sicredi informa, venda a venda, o
líquido (bruto − MDR) e a data efetiva do pagamento; o extrato traz o crédito já separado nesse eixo:
`SICREDI DEBITO VISA |0001-05`, `SICREDI ANTEC MASTER |...`, `SICREDI CREDITO ELO |...`.

Regras medidas no dado (skill ragga-conciliacao e BIGGS 04, 01–18/10):
  débito : D+1 útil, recebido = líquido, centavo a centavo.
  crédito: D+1 útil pela antecipação automática. recebido = líquido × (1 − taxa do dia). A taxa muda
           todo dia e sai do próprio extrato: (líquido − creditado) ÷ líquido, por bandeira. Se as
           bandeiras concordam entre si, a taxa está certa. Parte da ELO cai fora da antecipação, como
           `CREDITO ELO`, pelo líquido exato.

Status por lote (loja × data de pagamento × produto):
  CONCILIADO        as duas pontas existem e fecham (débito: |Δ| ≤ R$ 0,05; crédito: bandeiras concordam
                    na taxa e |Δ| ≤ R$ 0,05 depois de aplicar a taxa do dia).
  DIVERGENTE        as duas pontas existem e não fecham; o detalhe diz por bandeira.
  AGUARDA EXTRATO   data de pagamento depois da última data lida do extrato.
  SEM CRÉDITO       o portal diz que pagou e o extrato não tem nada nesse dia.
  VENDA ANTES DO PERÍODO  crédito no extrato de vendas anteriores ao Histórico lido (ex.: 01/10 paga 30/09).
"""
import glob
from datetime import date, timedelta
import json
import re
import sys
from pathlib import Path

import pandas as pd

sys.path.insert(0, str(Path(__file__).parent))
from concilia_pix import carrega_lojas  # noqa: E402
from concilia_pix_banco import _extrato_bruto, chave_loja  # noqa: E402
from portal_sicredi import ler_portais  # noqa: E402

RAIZ = Path(__file__).resolve().parent.parent
OK_STATUS = {"APROVADA", "AUTORIZADA"}
BAND = {"MDS": "MASTER", "Mastercard": "MASTER", "Maestro": "MASTER", "Visa": "VISA", "Visa Electron": "VISA",
        "ELO Full": "ELO", "Elo": "ELO", "ELO": "ELO", "Amex Full": "AMEX", "Amex": "AMEX", "Hipercard": "HIPER", "Hiper": "HIPER"}
PROD = {"Débito": "debito", "Crédito a Vista": "credito", "Crédito Parcelado": "credito", "Crédito": "credito", "Parcelado Lojista": "credito", "Parcelado Emissor": "credito"}   # parcelado: o relatório de recebimentos chama assim (BIGGS 02, 13/10, duas vendas em 2x)
TOL_CENT = 5          # até R$ 0,05 é arredondamento de lote (sobe com o tamanho: ver tol())
TOL_TAXA = 0.0015     # bandeiras concordam na taxa de antecipação até 0,15 ponto percentual


def tol(cent: int) -> int:
    """Arredondamento venda a venda: R$ 0,05 ou 0,02% do lote, o que for maior (lote de R$ 20 mil → R$ 4,00)."""
    return max(TOL_CENT, int(abs(cent) * 0.0002))


FERIADOS = {pd.Timestamp("2026-10-12").date(), pd.Timestamp("2026-11-02").date(), pd.Timestamp("2026-11-15").date(), pd.Timestamp("2026-11-20").date(), pd.Timestamp("2026-12-25").date(), pd.Timestamp("2027-01-01").date()}


def proximo_util(d):
    d = d + pd.Timedelta(days=1)
    while d.weekday() >= 5 or d in FERIADOS:
        d = d + pd.Timedelta(days=1)
    return d


def vendas_cartao(df: pd.DataFrame) -> pd.DataFrame:
    v = df[df["Status"].astype(str).str.upper().isin(OK_STATUS) & df["Produto"].isin(PROD)].copy()
    v["prod"] = v["Produto"].map(PROD)
    v["band"] = v["Bandeira"].map(lambda b: BAND.get(str(b), str(b).upper().split()[0]))
    v["pago_em"] = pd.to_datetime(v["Data efetiva do pagamento da venda"], dayfirst=True, errors="coerce").dt.date
    v["previsto_em"] = pd.to_datetime(v["Data prevista pagamento da venda"], dayfirst=True, errors="coerce").dt.date
    # sem "Data efetiva" (export feito antes do pagamento): D+1 útil da data calendário da venda, que é a regra
    # medida no dado para débito e para crédito com antecipação automática. A "prevista" do portal é o D+30 sem antecipação.
    regra = pd.to_datetime(v["dt"]).dt.normalize().map(lambda t: proximo_util(t.date()))
    v["pagto"] = v["pago_em"].where(v["pago_em"].notna(), regra)
    for c in ("Valor Bruto", "Valor da taxa (MDR)", "Valor líquido"):
        v[c] = pd.to_numeric(v[c], errors="coerce").fillna(0)
    v["liq_cent"] = (v["Valor líquido"] * 100).round().astype(int)
    v["mdr_cent"] = (v["Valor da taxa (MDR)"] * 100).round().astype(int)
    v["bruto_cent"] = (v["Valor Bruto"] * 100).round().astype(int)
    return v


def estornos_aluguel(caminho: str, filiais) -> pd.DataFrame:
    """Entradas 'REEMBOLSO POS SICREDI' no extrato: aluguel de máquina cobrado indevidamente e devolvido pela Sicredi
    (Financeiro, 15/12/2026: 'são somente as entradas; os valores foram cobrados indevidamente e creditados em conta').
    Não é venda nem lote: fica numa aba própria e o painel mostra como estorno nas taxas do mês."""
    ex = _extrato_bruto(caminho)
    ex["Valor"] = pd.to_numeric(ex["Valor"], errors="coerce").fillna(0)
    ex = ex[ex["Descrição"].astype(str).str.upper().str.contains("REEMBOLSO POS") & (ex["Valor"] > 0)].copy()
    if not len(ex):
        return pd.DataFrame(columns=["Loja", "Data", "Descrição", "Valor"])
    ex["Data"] = pd.to_datetime(ex["Data"]).dt.date
    mapa = {chave_loja(f): f for f in filiais}
    ex["Loja"] = ex["Loja"].map(lambda x: mapa.get(chave_loja(x), str(x)))
    ex = ex[ex["Loja"].isin(filiais)]
    return ex[["Loja", "Data", "Descrição", "Valor"]].sort_values(["Data", "Loja"]).reset_index(drop=True)


def extrato_cartao(caminho: str, filiais) -> pd.DataFrame:
    ex = _extrato_bruto(caminho)
    ex = ex[ex["Descrição"].astype(str).str.upper().str.startswith("SICREDI ")].copy()
    m = ex["Descrição"].str.extract(r"SICREDI (DEBITO|ANTECIPACAO|ANTEC|CREDITO) (\w+)")
    ex["tipo"] = m[0].replace({"ANTECIPACAO": "ANTEC"})
    ex["band"] = m[1]
    # "SICREDI ANTEC OUTRAS |CABAL|0001-48": a bandeira vem entre barras quando o banco não a tem no nome
    outras = ex["Descrição"].str.extract(r"OUTRAS\s*\|([A-Z]+)\|")[0]
    ex.loc[(ex["band"] == "OUTRAS") & outras.notna(), "band"] = outras
    ex = ex[ex["tipo"].notna() & (ex["band"] != "VOUCHER")]
    ex["prod"] = ex["tipo"].map(lambda t: "debito" if t == "DEBITO" else "credito")
    ex["Valor"] = pd.to_numeric(ex["Valor"], errors="coerce").fillna(0)
    ex["cent"] = (ex["Valor"] * 100).round().astype(int)
    ex["Data"] = pd.to_datetime(ex["Data"]).dt.date
    mapa = {chave_loja(f): f for f in filiais}
    ex["Loja"] = ex["Loja"].map(lambda x: mapa.get(chave_loja(x), str(x)))
    return ex[ex["Loja"].isin(filiais)].reset_index(drop=True)


def ler_aluguel(caminhos, lojas: dict) -> dict:
    """Histórico de aluguel do portal Sicredi (um arquivo por EC): a Sicredi desconta o aluguel das máquinas da
    liquidação do dia 'Data efetiva da cobrança' (medido: BIGGS 01, 02/10, R$ 483,00 a menos no débito Master).
    Devolve {(filial, data): centavos}."""
    from python_calamine import CalamineWorkbook
    out = {}
    for arq in caminhos:
        wb = CalamineWorkbook.from_path(arq)
        rows = wb.get_sheet_by_name(wb.sheet_names[0]).to_python()
        try:
            h = next(i for i, r in enumerate(rows) if "Valor do aluguel" in r)
        except StopIteration:
            continue
        t = pd.DataFrame(rows[h + 1:], columns=rows[h])
        t = t[t["Status"].astype(str).str.upper().str.startswith("DEBIT")]
        for _, r in t.iterrows():
            filial = lojas.get(str(r["Estabelecimento"]).strip())
            if not filial:
                continue
            d = pd.to_datetime(r["Data efetiva da cobrança"], dayfirst=True).date()
            out[(filial, d)] = out.get((filial, d), 0) + int(round(abs(float(r["Valor do aluguel"])) * 100))
    return out


def ler_recebimentos(caminhos, lojas: dict) -> dict:
    """Relatório Detalhado de Recebimentos Pagos (portal Sicredi, um por EC e período). Cada 'Código de pagamento' é uma
    linha do extrato; dentro dele vêm as vendas (com MDR, antecipação e cancelamentos já calculados pela Sicredi) e,
    quando há aluguel, linhas 'compensado por UR - Cobrança de Aluguel' negativas abatidas daquela liquidação (medido:
    ROBS, R$ 918,00 saíram em 02/10, 05/10 e de um voucher em 15/10). Exports que se sobrepõem são juntados sem repetir.
    Devolve {"comp": {filial: {(data, prod): {(tipo, band): cent}}},   aluguel abatido por lote e bandeira
             "antec": {filial: {(data, band): cent}},                   desconto de antecipação (crédito)
             "liq": {filial: {(data, prod, band): cent}},               valor líquido exato que compõe a linha do extrato
             "cobranca": {filial: {data: cent}},                        cobrança do aluguel do mês
             "vendas": {filial: df},                                    vendas pagas, para completar o Histórico
             "cobre": {filial: [(de, ate)]}}                            períodos cobertos"""
    from python_calamine import CalamineWorkbook
    comp_out, antec_out, cobr_out, vendas_out, cobre_out, liq_out = {}, {}, {}, {}, {}, {}
    partes = []; fut = []
    for arq in caminhos:
        wb = CalamineWorkbook.from_path(arq)
        rows = wb.get_sheet_by_name(wb.sheet_names[0]).to_python()
        try:
            h = next(i for i, r in enumerate(rows) if r and r[0] == "Data de pagamento")
        except StopIteration:
            continue
        t = pd.DataFrame(rows[h + 1:], columns=rows[h])
        t = t[t["Data de pagamento"].astype(str).str.match(r"\d\d/\d\d/\d{4}")].copy()
        t["filial"] = t["Número do estabelecimento"].astype(str).str.strip().map(lojas)
        # período que o relatório cobre ("Período selecionado: 01/10/2026 até 07/10/2026"): fora dele o aluguel
        # continua sendo repartido pela regra, porque o abate não está no relatório
        cab = " ".join(str(c) for r in rows[:h] for c in r if c)
        per = re.findall(r"(\d\d/\d\d/\d{4})", cab.split("Emitido")[0])
        m_em = re.search(r"Emitido em:\s*(\d\d/\d\d/\d{4})", cab)
        emit = pd.to_datetime(m_em.group(1), dayfirst=True).date() if m_em else None
        t["_d"] = pd.to_datetime(t["Data de pagamento"], dayfirst=True).dt.date
        if len(per) >= 2:
            de_r, ate_r = pd.to_datetime(per[0], dayfirst=True).date(), pd.to_datetime(per[1], dayfirst=True).date()
            for filial in set(t["filial"].dropna()):
                # o relatório só traz o que a Sicredi já registrou como pago na hora do export: exportado na manhã do
                # dia, o pagamento desse dia vem pela metade (medido: 06–10/12, 09/12 com uma venda de R$ 23,33 e
                # débito nenhum). O período coberto termina no último dia de pagamento com débito, que cai todo dia útil
                ult = t[(t["filial"] == filial) & (t["Produto"].map(PROD) == "debito")]["_d"].max()
                ate_f = min(ate_r, ult) if isinstance(ult, date) else ate_r
                # e nunca além da véspera da emissão ("Emitido em: 28/12/2026 às 09:36"): o relatório de 28/12 da MAPOLI
                # veio só com 9 vouchers, sem débito, e valeu como completo de 27 a 30/12, descartando os seguintes
                if emit:
                    ate_f = min(ate_f, emit - timedelta(days=1))
                # exports sobrepostos (ex.: 01–18 e 16–25): cada dia de pagamento entra uma vez, pelo primeiro export
                ja = [r for r in cobre_out.get(filial, []) if r[0] <= ate_f and r[1] >= de_r]
                if ja:
                    t = t[~((t["filial"] == filial) & t["_d"].map(lambda d: any(a <= d <= b for a, b in ja)))]
                if ate_f < de_r:   # nada completo neste export: tudo é parcial
                    fut.append(t[t["filial"] == filial]); t = t[t["filial"] != filial]
                    continue
                if ate_f < ate_r:
                    # o resto é parcial: não vale como líquido exato do lote, mas a data de pagamento de cada venda
                    # é a programada pela Sicredi e vale para dizer quando a venda cai (medido: BIGGS 02, AMEX de
                    # 11/12, "Liquidação de Venda" em 15/12; sem isso o motor chutava 14/12 e cobrava o banco)
                    fut.append(t[(t["filial"] == filial) & (t["_d"] > ate_f)])
                    t = t[~((t["filial"] == filial) & (t["_d"] > ate_f))]
                cobre_out.setdefault(filial, []).append((de_r, ate_f))
        partes.append(t)
    if not partes:
        return {"comp": comp_out, "antec": antec_out, "cobranca": cobr_out, "vendas": vendas_out, "cobre": cobre_out, "liq": liq_out}
    t = pd.concat(partes, ignore_index=True)
    for c in ("Valor líquido", "Desconto antecipação"):
        t[c] = (pd.to_numeric(t[c], errors="coerce").fillna(0) * 100).round().astype(int)
    t["d"] = pd.to_datetime(t["Data de pagamento"], dayfirst=True).dt.date
    t["comp"] = t["Produto"].astype(str).str.contains("Aluguel")
    t["band"] = t["Bandeira"].map(lambda b: BAND.get(str(b), str(b).upper().split()[0] if str(b).strip() else ""))
    # a própria cobrança do mês ("Cobrança de Aluguel - Outubro", negativa) diz quanto foi cobrado e quando:
    # dispensa o Histórico de aluguel quando este relatório existe
    for (filial, d), g in t[t["Produto"].astype(str).str.startswith("Cobrança de Aluguel") & t["filial"].notna()].groupby(["filial", "d"]):
        cobr_out.setdefault(filial, {})[d] = cobr_out.get(filial, {}).get(d, 0) + int(-g["Valor líquido"].sum())
    # valor líquido exato por (dia de pagamento, produto, bandeira): é o que compõe a linha do extrato, já com
    # antecipação, MDR e cancelamentos do jeito que a Sicredi calcula (inclusive vendas canceladas, negativas)
    # venda cancelada: o relatório traz a venda e, logo abaixo, a linha "Cancelamento" (negativa, com a taxa de
    # antecipação não devolvida). As duas entram no líquido exato, para o lote não esperar dinheiro que a Sicredi
    # não paga (medido: BIGGS 13, 03/11, cinco ELO canceladas = R$ 211,91 que o painel cobrava do banco)
    canc = t["Produto"].astype(str).str.startswith("Cancelamento")
    t["prodc"] = t["Produto"].map(PROD)
    t.loc[canc, "prodc"] = t.loc[canc, "Tipo transação"].astype(str).str.upper().map(lambda s: "credito" if s.startswith("CR") else "debito")
    # cancelamento de crédito antecipado: a linha vem com "Desconto antecipação" negativo (a Sicredi devolve a taxa
    # de antecipação da venda cancelada), mas o "Valor líquido" dela não inclui essa devolução. No banco o lote cai
    # com a devolução: a diferença lote a lote era exatamente a antecipação das canceladas (medido 01–14/12: ISAIAS 02
    # 07/12 +R$ 5,40, ISAIAS 01 07/12 +R$ 4,04, BIGGS 01 04/12 +R$ 2,50, 11 lotes no total, todos positivos)
    cancelada = canc | t["Status da venda"].astype(str).str.strip().eq("Cancelada")   # dois layouts: linha "Cancelamento" ou a própria venda com status Cancelada e valores negativos
    t["liq_banco"] = t["Valor líquido"] - t["Desconto antecipação"].where(cancelada, 0)
    todas = t[~t["comp"] & t["filial"].notna() & t["prodc"].notna()]
    for (filial, d, prod, band), g in todas.groupby(["filial", "d", "prodc", "band"]):
        liq_out.setdefault(filial, {})[(d, prod, band)] = liq_out.get(filial, {}).get((d, prod, band), 0) + int(g["liq_banco"].sum())
    # conferência de taxas: toda venda paga (inclusive voucher), com bruto, MDR e antecipação como a Sicredi cobrou
    tx = t[~t["comp"] & t["filial"].notna() & ~canc & ~t["Produto"].astype(str).str.startswith("Cobrança")].copy()
    if len(tx):
        tx["dt"] = pd.to_datetime(tx["Data da venda"].astype(str) + " " + tx["Hora da venda"].astype(str).str.strip(), dayfirst=True, errors="coerce")
        tx["bruto_cent"] = (pd.to_numeric(tx["Valor bruto"], errors="coerce").fillna(0) * 100).round().astype(int)
        tx["mdr_cent"] = (pd.to_numeric(tx["Desconto MDR"], errors="coerce").fillna(0) * 100).round().astype(int)
        tx["antec_cent"] = tx["Desconto antecipação"].astype(int)   # já em centavos (acima)
        taxas_out = tx[tx["bruto_cent"] > 0][["filial", "d", "dt", "Produto", "band", "Código de autorização", "Número do terminal", "bruto_cent", "mdr_cent", "antec_cent"]].reset_index(drop=True)
    else:
        taxas_out = pd.DataFrame()
    todas_v = todas
    if fut:
        f = pd.concat(fut, ignore_index=True)
        f["d"] = pd.to_datetime(f["Data de pagamento"], dayfirst=True).dt.date
        f["band"] = f["Bandeira"].map(lambda b: BAND.get(str(b), str(b).upper().split()[0] if str(b).strip() else ""))
        f = f[~f["Produto"].astype(str).str.contains("Aluguel|Cobrança|Cancelamento") & f["filial"].notna() & f["Produto"].map(PROD).notna()
              & ~f["Status da venda"].astype(str).str.strip().eq("Cancelada")]
        todas_v = pd.concat([todas, f], ignore_index=True)
    canceladas = set(todas[canc.reindex(todas.index, fill_value=False)]["Código de autorização"].astype(str).str.strip())
    vend = todas_v[~canc.reindex(todas_v.index, fill_value=False) & ~todas_v["Código de autorização"].astype(str).str.strip().isin(canceladas)].copy()
    if len(vend):
        from portal_sicredi import dia_movimento
        vend["prod"] = vend["Produto"].map(PROD)
        vend["dt"] = pd.to_datetime(vend["Data da venda"].astype(str) + " " + vend["Hora da venda"].astype(str).str.strip(), dayfirst=True, errors="coerce")
        vend["Data"] = dia_movimento(vend["dt"])
        vend["pago_em"] = vend["d"]; vend["pagto"] = vend["d"]
        vend["bruto_cent"] = (pd.to_numeric(vend["Valor bruto"], errors="coerce").fillna(0) * 100).round().astype(int)
        vend["mdr_cent"] = (pd.to_numeric(vend["Desconto MDR"], errors="coerce").fillna(0) * 100).round().astype(int)
        vend["liq_cent"] = vend["bruto_cent"] - vend["mdr_cent"]   # líquido antes da antecipação, como no Histórico
        vend["Cód. de autorização"] = vend["Código de autorização"].astype(str).str.strip()
        cols = ["d", "prod", "band", "dt", "Data", "pago_em", "pagto", "bruto_cent", "mdr_cent", "liq_cent", "Cód. de autorização"]
        vend = vend.drop_duplicates(["filial", "Cód. de autorização", "dt", "bruto_cent"])
        for filial, g in vend.groupby("filial"):
            vendas_out[filial] = g[cols].reset_index(drop=True)
    vendas_cred = todas[todas["prodc"] == "credito"]
    for (filial, d, band), g in vendas_cred.groupby(["filial", "d", "band"]):
        antec_out.setdefault(filial, {})[(d, band)] = int(g["Desconto antecipação"].sum())
    for cod, g in t.groupby("Código de pagamento"):
        vendas = g[~g["comp"]]; comp = g[g["comp"]]
        if not len(vendas) or not len(comp):
            continue   # só vendas (nada a abater) ou só o lançamento da cobrança e sua compensação (soma zero)
        filial = vendas.iloc[0]["filial"]
        if not isinstance(filial, str):
            continue
        prod = PROD.get(str(vendas.iloc[0]["Produto"]), str(vendas.iloc[0]["Produto"]).lower())
        band = vendas.iloc[0]["band"]
        tipo = "ANTEC" if str(vendas.iloc[0]["Tipo de pagamento"]).startswith("Antecipa") else ("DEBITO" if prod == "debito" else "CREDITO")
        chave = comp_out.setdefault(filial, {}).setdefault((vendas.iloc[0]["d"], prod), {})
        chave[(tipo, band)] = chave.get((tipo, band), 0) + int(-comp["Valor líquido"].sum())
    return {"comp": comp_out, "antec": antec_out, "cobranca": cobr_out, "vendas": vendas_out, "cobre": cobre_out, "liq": liq_out, "taxas": taxas_out}


def ler_taxas() -> dict:
    """entrada/taxas_sicredi.csv: taxa contratada por produto e bandeira (produto;bandeira;taxa_pct;vigencia_de), '*' vale
    para todas; vigencia_de vazia = desde sempre. Devolve {(produto, bandeira): [(vigencia_de | None, pct), ...]}."""
    out = {}
    arq = RAIZ / "entrada" / "taxas_sicredi.csv"
    if not arq.exists():
        return out
    for linha in arq.read_text(encoding="utf-8").splitlines()[1:]:
        if not linha.strip() or linha.startswith("#"):
            continue
        partes = [x.strip() for x in linha.split(";")] + ["", ""]
        prod, band, pct, vig = partes[:4]
        out.setdefault((prod, band.upper()), []).append((pd.Timestamp(vig).date() if vig else None, float(pct.replace(",", "."))))
    return out


def taxa_em(taxas: dict, prod: str, band: str, dia) -> float | None:
    """Taxa em vigor para a venda do dia: a de vigência mais recente ≤ dia (bandeira específica antes de '*')."""
    for chave in ((prod, str(band).upper()), (prod, "*")):
        cands = [(v, p) for v, p in taxas.get(chave, []) if v is None or v <= dia]
        if cands:
            return max(cands, key=lambda vp: vp[0] or date.min)[1]
    return None


def confere_taxas(recebimentos: dict, de, ate) -> pd.DataFrame:
    """Cada venda paga pela Sicredi × taxa do contrato: MDR = bruto × taxa (até R$ 0,01 de arredondamento) e
    antecipação = bruto × 1,46% a.m. × dias/30, com dias = do pagamento ao vencimento (venda + 30, movido para o dia
    útil seguinte; medido em 11/2026: 22.214 de 22.558 vendas com até R$ 0,05). Só vendas do período (dia de movimento)."""
    taxas = ler_taxas(); tx = recebimentos.get("taxas")
    if not taxas or tx is None or not len(tx):
        return pd.DataFrame(), pd.DataFrame()
    from portal_sicredi import dia_movimento
    tx = tx.copy(); tx["Data"] = dia_movimento(tx["dt"])
    tx = tx[(tx["Data"] >= de) & (tx["Data"] <= ate)]
    linhas = []; aplicada = {}
    for r in tx.itertuples(index=False):
        prod = "voucher" if "oucher" in str(r.Produto) else PROD.get(str(r.Produto))
        if prod is None or "arcelado" in str(r.Produto):   # parcelado: taxa própria não cadastrada e o relatório traz uma linha por parcela (BIGGS 04, 05/12, 2x R$ 42,90 virava "2 vendas fora do contrato")
            continue
        dia_v = r.dt.date() if pd.notna(r.dt) else r.Data
        taxa = taxa_em(taxas, prod, r.band, dia_v); am = taxa_em(taxas, "antecipacao", "*", dia_v) or 0.0
        total = taxa_em(taxas, "credito_total", r.band, dia_v) if prod == "credito" else None
        if taxa is None and total is None:
            continue
        # taxa efetivamente aplicada por loja × produto × bandeira × contrato em vigor (para confirmar a aplicação em cada unidade)
        k = (r.filial, r.Produto, str(r.band).upper(), total if total is not None else taxa)
        a = aplicada.setdefault(k, {"vendas": 0, "bruto": 0, "mdr": 0, "antec": 0, "desde": dia_v, "ate": dia_v})
        a["vendas"] += 1; a["bruto"] += r.bruto_cent; a["mdr"] += r.mdr_cent; a["antec"] += r.antec_cent; a["desde"] = min(a["desde"], dia_v); a["ate"] = max(a["ate"], dia_v)
        if total is not None and r.antec_cent > 0:
            # contrato novo (14/12/2026): custo total do crédito à vista com antecipação automática = MDR + antecipação ≤ 2,33% do bruto
            tot_esp = int(round(r.bruto_cent * total / 100)); d_tot = r.mdr_cent + r.antec_cent - tot_esp
            if d_tot > max(2, tot_esp * 0.01):
                linhas.append({"Filial": r.filial, "Pagamento": r.d, "Venda": r.dt, "Dia de movimento": r.Data, "Produto": r.Produto, "Bandeira": r.band, "Autorização": r._5, "Terminal": r._6,
                               "Bruto (R$)": r.bruto_cent / 100, "MDR cobrado (R$)": r.mdr_cent / 100, "Taxa contrato (%)": total, "MDR contrato (R$)": None, "Δ MDR (R$)": None,
                               "Antecipação cobrada (R$)": r.antec_cent / 100, "Antecipação contrato (R$)": None, "Δ antecipação (R$)": None, "A mais (R$)": d_tot / 100,
                               "Motivo": f"custo total (MDR + antecipação) {(r.mdr_cent + r.antec_cent) / r.bruto_cent * 100:.2f}% em vez de {total:.2f}%"})
            continue
        if taxa is None:
            continue
        mdr_esp = int(round(r.bruto_cent * taxa / 100)); d_mdr = r.mdr_cent - mdr_esp
        antec_esp = 0; d_ant = 0; dias = None
        if prod == "credito" and r.antec_cent > 0 and am and pd.notna(r.dt):
            venc = (r.dt + pd.Timedelta(days=30)).date()
            while venc.weekday() >= 5 or venc in FERIADOS:
                venc += timedelta(days=1)
            dias = (venc - r.d).days
            antec_esp = int(round(r.bruto_cent * am / 100 * dias / 30)); d_ant = r.antec_cent - antec_esp
        # só o que foi cobrado A MAIS que o contrato (cobrar a menos não é problema nosso); antecipação com folga de
        # R$ 0,05 ou 2%, o que for maior (a Sicredi arredonda por dia e sobra 6–11 centavos em vendas grandes)
        motivo = []
        if d_mdr > 1:
            motivo.append(f"MDR {r.mdr_cent / r.bruto_cent * 100:.2f}% em vez de {taxa:.2f}%")
        if d_ant > max(5, antec_esp * 0.02):
            motivo.append(f"antecipação R$ {r.antec_cent/100:.2f} em vez de R$ {antec_esp/100:.2f} ({dias} dias a {am:.2f}% a.m.)")
        if not motivo:
            continue
        linhas.append({"Filial": r.filial, "Pagamento": r.d, "Venda": r.dt, "Dia de movimento": r.Data, "Produto": r.Produto, "Bandeira": r.band, "Autorização": r._5, "Terminal": r._6,
                       "Bruto (R$)": r.bruto_cent / 100, "MDR cobrado (R$)": r.mdr_cent / 100, "Taxa contrato (%)": taxa, "MDR contrato (R$)": mdr_esp / 100, "Δ MDR (R$)": d_mdr / 100,
                       "Antecipação cobrada (R$)": r.antec_cent / 100, "Antecipação contrato (R$)": antec_esp / 100, "Δ antecipação (R$)": d_ant / 100, "A mais (R$)": (d_mdr + d_ant) / 100, "Motivo": "; ".join(motivo)})
    T = pd.DataFrame(linhas).sort_values(["Filial", "Pagamento", "Venda"]) if linhas else pd.DataFrame()
    A = pd.DataFrame([{"Filial": f, "Produto": p, "Bandeira": b, "Taxa contrato (%)": c, "Vendas": a["vendas"], "Vendas de": a["desde"], "até": a["ate"], "Bruto (R$)": a["bruto"] / 100,
                       "MDR cobrado (R$)": a["mdr"] / 100, "MDR efetivo (%)": round(a["mdr"] / a["bruto"] * 100, 3) if a["bruto"] else None,
                       "Antecipação cobrada (R$)": a["antec"] / 100, "Custo total (%)": round((a["mdr"] + a["antec"]) / a["bruto"] * 100, 3) if a["bruto"] else None}
                      for (f, p, b, c), a in aplicada.items()]).sort_values(["Filial", "Produto", "Bandeira", "Vendas de"]) if aplicada else pd.DataFrame()
    return T, A


def com_compensacao(filial: str, d, prod: str, v: pd.DataFrame, x: pd.DataFrame, extrato_ate, comp: dict, antec_exata=None, liq_exato=None) -> dict:
    """Lote em que a Sicredi abateu aluguel da liquidação: devolve ao extrato o que foi abatido (por bandeira), concilia
    como se tudo tivesse caído, e depois registra o aluguel e o que de fato chegou."""
    extra = pd.DataFrame([{"Loja": filial, "Data": d, "tipo": tipo, "band": band, "prod": prod, "cent": c, "Descrição": "aluguel compensado", "Valor": c / 100} for (tipo, band), c in comp.items()])
    xx = pd.concat([x, extra], ignore_index=True) if len(x) else extra
    out = lote(filial, d, prod, v, xx, extrato_ate, antec_exata=antec_exata, liq_exato=liq_exato)
    total = sum(comp.values())
    if out["Esperado na conta (R$)"] is not None and out["Recebido (R$)"] is not None:
        out["Aluguel (R$)"] = total / 100
        out["Esperado na conta (R$)"] = round(out["Esperado na conta (R$)"] - total / 100, 2)
        out["Recebido (R$)"] = round(out["Recebido (R$)"] - total / 100, 2)
        nota = f"aluguel das máquinas de R$ {total/100:.2f} abatido desta liquidação (relatório de recebimentos: " + ", ".join(f"{b} R$ {c/100:.2f}" for (_, b), c in sorted(comp.items())) + ")"
        out["Detalhe"] = (nota + ("; " + str(out["Detalhe"]) if out["Detalhe"] else ""))
    return out


def lote(filial: str, d, prod: str, v: pd.DataFrame, x: pd.DataFrame, extrato_ate, aluguel_cent: int = 0, antec_exata=None, liq_exato=None) -> dict:
    """Um lote = loja × data de pagamento × produto. v: vendas pagas nesse dia; x: linhas do extrato desse dia.
    antec_exata: {band: centavos} de desconto de antecipação do relatório de recebimentos, quando existe; sem ele a
    taxa é deduzida do extrato."""
    liq = int(v["liq_cent"].sum()); bruto = int(v["bruto_cent"].sum()); mdr = int(v["mdr_cent"].sum())
    antec = int(x[x["tipo"] == "ANTEC"]["cent"].sum()); normal = int(x[x["tipo"] != "ANTEC"]["cent"].sum())
    recebido = antec + normal
    sem_efet = int(v[v["pago_em"].isna()]["liq_cent"].sum()) if len(v) else 0
    por_dia = json.dumps({str(k): int(x) for k, x in v.groupby("Data")["liq_cent"].sum().items()}) if len(v) else "{}"   # líquido por dia de venda (dia de movimento), para o recorte do painel
    out = {"Filial": filial, "Pagamento": d, "Produto": "Crédito" if prod == "credito" else "Débito", "Vendas (qtd)": len(v),
           "Vendas de": ", ".join(sorted({str(s) for s in v["Data"]})) if len(v) else "", "Por dia": por_dia, "Sem data efetiva (R$)": sem_efet / 100, "Vendas sem data efetiva (qtd)": int(v["pago_em"].isna().sum()) if len(v) else 0,
           "Bruto (R$)": bruto / 100, "MDR (R$)": mdr / 100, "Líquido previsto (R$)": liq / 100,
           "Antecipação (R$)": 0.0, "Taxa antecipação (%)": None, "Esperado na conta (R$)": liq / 100,
           "Aluguel (R$)": aluguel_cent / 100, "Recebido (R$)": recebido / 100, "Δ recebido − esperado (R$)": 0.0, "Status": "", "Detalhe": ""}
    if not len(v):
        out.update({"Status": "VENDA ANTES DO PERÍODO" if d <= extrato_ate else "AGUARDA EXTRATO", "Esperado na conta (R$)": None,
                    "Detalhe": "crédito no extrato sem venda no Histórico lido (vendas anteriores ao período)"})
        return out
    if extrato_ate is None or d > extrato_ate:
        out.update({"Status": "AGUARDA EXTRATO", "Recebido (R$)": None, "Detalhe": f"pagamento previsto para {d:%d/%m}, extrato lido até {extrato_ate:%d/%m}" if extrato_ate else "sem extrato"})
        return out
    if not len(x):
        out.update({"Status": "SEM CRÉDITO", "Δ recebido − esperado (R$)": -liq / 100, "Detalhe": "o portal diz que pagou e não há crédito Sicredi nesse dia no extrato"})
        return out
    por_band = []; falta_band = 0; delta_band = {}
    exato = liq_exato or {}
    if prod == "debito":
        esperado = 0
        for b, g in v.groupby("band"):
            e_b = int(x[x["band"] == b]["cent"].sum()); l_b = exato.get(b, int(g["liq_cent"].sum()))   # relatório de recebimentos: valor exato
            esperado += l_b
            falta_band += max(0, l_b - e_b)
            delta_band[b] = e_b - l_b
            if abs(e_b - l_b) > tol(l_b):
                por_band.append(f"{b}: previsto R$ {l_b/100:.2f}, recebido R$ {e_b/100:.2f} (Δ {(e_b-l_b)/100:+.2f})")
        for b in set(x["band"]) - set(v["band"]):
            por_band.append(f"{b}: recebido R$ {int(x[x['band']==b]['cent'].sum())/100:.2f} sem venda prevista")
    else:
        # crédito: parte não antecipada (CREDITO <band>) entra pelo líquido exato; o resto é antecipado com a taxa do dia
        taxas = {}
        for b, g in v.groupby("band"):
            l_b = int(g["liq_cent"].sum()); cr_b = int(x[(x["band"] == b) & (x["tipo"] != "ANTEC")]["cent"].sum()); an_b = int(x[(x["band"] == b) & (x["tipo"] == "ANTEC")]["cent"].sum())
            base = l_b - cr_b
            if base > 0 and an_b > 0:
                taxas[b] = (base - an_b) / base
        exata = antec_exata or {}
        taxas_livres = {b: t for b, t in taxas.items() if b not in exata}
        taxa = sorted(taxas_livres.values())[len(taxas_livres) // 2] if taxas_livres else (sorted(taxas.values())[len(taxas) // 2] if taxas else 0.0)
        if taxas_livres and max(taxas_livres.values()) - min(taxas_livres.values()) > TOL_TAXA:
            por_band.append("taxa de antecipação não concorda entre bandeiras: " + ", ".join(f"{b} {t*100:.4f}%" for b, t in sorted(taxas_livres.items())))
        esperado = 0
        for b, g in v.groupby("band"):
            l_b = int(g["liq_cent"].sum()); cr_b = int(x[(x["band"] == b) & (x["tipo"] != "ANTEC")]["cent"].sum()); an_b = int(x[(x["band"] == b) & (x["tipo"] == "ANTEC")]["cent"].sum())
            base = max(0, l_b - cr_b)
            esp_b = exato[b] if b in exato else (l_b - exata[b]) if b in exata else cr_b + int(round(base * (1 - taxa)))   # relatório de recebimentos: valor exato por bandeira
            esperado += esp_b
            falta_band += max(0, esp_b - (cr_b + an_b))
            delta_band[b] = (cr_b + an_b) - esp_b
            if abs((cr_b + an_b) - esp_b) > tol(l_b):
                por_band.append(f"{b}: líquido R$ {l_b/100:.2f}, esperado R$ {esp_b/100:.2f}, recebido R$ {(cr_b+an_b)/100:.2f} (Δ {((cr_b+an_b)-esp_b)/100:+.2f})")
        for b in set(x["band"]) - set(v["band"]):
            por_band.append(f"{b}: recebido R$ {int(x[x['band']==b]['cent'].sum())/100:.2f} sem venda prevista")
        out["Antecipação (R$)"] = (liq - esperado) / 100
        out["Taxa antecipação (%)"] = round(taxa * 100, 4)
    out["Esperado na conta (R$)"] = esperado / 100
    out["Δ recebido − esperado (R$)"] = (recebido - esperado) / 100
    out["Exato"] = bool(exato)   # esperado veio do relatório de Recebimentos (valor exato); senão é estimado pela taxa
    out["_falta_band"] = falta_band
    out["_delta_band"] = delta_band   # Δ por bandeira, para repartir entre a parte do período e a de fora
    fecha = abs(recebido - esperado) <= tol(esperado)
    # crédito antecipado: a Sicredi calcula o desconto de antecipação sobre o lote e o relatório mostra o desconto
    # arredondado venda a venda; sobram centavos a favor da loja (medido: até R$ 0,07 por venda). Não é divergência.
    arred = prod == "credito" and 0 < recebido - esperado <= max(tol(esperado), 10 * len(v))
    if fecha or arred:
        out["Status"] = "CONCILIADO"
        if arred and not fecha:
            por_band.insert(0, f"arredondamento da antecipação: R$ {(recebido - esperado)/100:.2f} a mais em {len(v)} vendas, a favor da loja")
    elif sem_efet > liq / 2 or (sem_efet > 0 and abs((recebido - esperado) + sem_efet) <= tol(esperado) + int(sem_efet * 0.03)):
        # o Histórico foi exportado antes de a Sicredi registrar o pagamento: a data é a da regra (D+1 útil), e a parte
        # da ELO que cai fora da antecipação (D+2) muda de lote. Não é divergência: é reexportar o Histórico.
        out["Status"] = "AGUARDA PORTAL"
        por_band.insert(0, "vendas ainda sem data efetiva de pagamento no Histórico exportado; reexportar o Histórico para confirmar")
    else:
        out["Status"] = "DIVERGENTE"
    out["Detalhe"] = "; ".join(por_band)
    return out


def cruza_elo(lotes_dia: list) -> None:
    """ELO: a Sicredi deposita parte do crédito ELO dentro do crédito 'DEBITO ELO' do mesmo dia, ou o contrário
    (medido em todas as lojas, out/nov 2026: o total ELO do dia bate ao centavo, só a repartição muda). Se os
    lotes de crédito e débito do dia divergem em sentidos opostos e a soma dos dois fecha, os dois fecham."""
    pagos = [l for l in lotes_dia if l["Status"] in ("CONCILIADO", "DIVERGENTE") and l["Recebido (R$)"] is not None and l["Esperado na conta (R$)"] is not None]
    if len(pagos) != 2 or not any(l["Status"] == "DIVERGENTE" for l in pagos):
        return
    if not all("ELO" in str(l.get("Detalhe", "")).upper() for l in pagos if l["Status"] == "DIVERGENTE"):
        return
    deltas = [int(round(l["Δ recebido − esperado (R$)"] * 100)) for l in pagos]
    esperado = sum(int(round(l["Esperado na conta (R$)"] * 100)) for l in pagos)
    if abs(sum(deltas)) <= tol(esperado) and any(x > 0 for x in deltas) and any(x < 0 for x in deltas):
        nota = f"crédito e débito ELO repartidos de outro jeito no extrato do mesmo dia (Δ {deltas[0]/100:+.2f} e {deltas[1]/100:+.2f}); a soma dos dois lotes fecha"
        for l in pagos:
            l["Status"] = "CONCILIADO"; l["_falta_band"] = 0
            l["Detalhe"] = (nota + ("; " + str(l["Detalhe"]) if l["Detalhe"] else "")).strip("; ")


def aplica_aluguel(lotes_dia: list, aluguel_cent: int) -> None:
    """A Sicredi desconta o aluguel do dia da liquidação, repartido entre débito e crédito como couber (medido:
    BIGGS 01 inteiro no débito; BIGGS 10 e 13 inteiros no crédito; BIGGS 11 R$ 912,64 no débito e R$ 164,36 no
    crédito). Se as faltas dos lotes do dia somam o aluguel, cada lote recebe a sua parte e fecha."""
    if not aluguel_cent or not lotes_dia:
        return
    pagos = [l for l in lotes_dia if l["Recebido (R$)"] is not None and l["Esperado na conta (R$)"] is not None and l["Status"] not in ("AGUARDA EXTRATO", "VENDA ANTES DO PERÍODO")]
    if not pagos:
        return
    falta = {id(l): max(int(round(-l["Δ recebido − esperado (R$)"] * 100)), int(l.get("_falta_band", 0))) for l in pagos}
    total = sum(max(0, f) for f in falta.values())
    folga = max(TOL_CENT * len(pagos), int(aluguel_cent * 0.001))
    if total + folga >= aluguel_cent and total > 0:
        # o dia tem falta suficiente para o aluguel inteiro: desconta tudo, reparte pela falta de cada lote, e o que
        # sobrar de diferença (ex.: uma bandeira que recebeu a mais) continua aparecendo
        resto = aluguel_cent
        for l in sorted(pagos, key=lambda l: -falta[id(l)]):
            parte = min(max(0, falta[id(l)]), resto); resto -= parte
            if parte <= 0:
                continue
            esperado = int(round(l["Esperado na conta (R$)"] * 100)) - parte
            recebido = int(round(l["Recebido (R$)"] * 100))
            l["Aluguel (R$)"] = parte / 100; l["Esperado na conta (R$)"] = esperado / 100; l["Δ recebido − esperado (R$)"] = (recebido - esperado) / 100
            fechou = abs(recebido - esperado) <= tol(esperado)
            l["Status"] = "CONCILIADO" if fechou else ("DIVERGENTE" if l["Status"] in ("CONCILIADO", "DIVERGENTE") else l["Status"])
            nota = f"aluguel das máquinas de R$ {parte/100:.2f} descontado desta liquidação" + (f" (de R$ {aluguel_cent/100:.2f} no dia)" if parte != aluguel_cent else "")
            l["Detalhe"] = nota if fechou else (nota + "; " + str(l["Detalhe"])).strip("; ")
    else:
        # as faltas do dia não somam o aluguel: cobre só o que falta (até o valor do aluguel) e registra o resto,
        # que a Sicredi deve ter descontado de outra liquidação (ex.: a de 01/10, que paga 30/09, fora do período)
        resto = aluguel_cent
        for l in sorted(pagos, key=lambda l: -falta[id(l)]):
            parte = min(max(0, falta[id(l)]), resto)
            if parte <= 0:
                continue
            esperado = int(round(l["Esperado na conta (R$)"] * 100)) - parte; recebido = int(round(l["Recebido (R$)"] * 100))
            if abs(recebido - esperado) > tol(esperado):
                continue   # a falta não é o aluguel: deixa o lote como está
            resto -= parte
            l["Aluguel (R$)"] = parte / 100; l["Esperado na conta (R$)"] = esperado / 100; l["Δ recebido − esperado (R$)"] = (recebido - esperado) / 100
            l["Status"] = "CONCILIADO"; l["Detalhe"] = f"aluguel das máquinas de R$ {parte/100:.2f} descontado desta liquidação (de R$ {aluguel_cent/100:.2f} cobrados no dia)"
        if resto > 0:
            nota = f"R$ {resto/100:.2f} do aluguel de R$ {aluguel_cent/100:.2f} cobrado neste dia não aparecem descontados dos lotes do dia; provável desconto em outra liquidação (ex.: 01/10, que paga vendas de 30/09)"
            for l in pagos:
                l["Detalhe"] = (str(l["Detalhe"]) + "; " + nota).strip("; ") if l["Status"] != "CONCILIADO" or not l["Detalhe"] else l["Detalhe"]


def main() -> None:
    args = sys.argv[1:]
    if len(args) < 2 or "--de" not in args or "--ate" not in args:
        sys.exit(__doc__)
    de = pd.Timestamp(args[args.index("--de") + 1]).date(); ate = pd.Timestamp(args[args.index("--ate") + 1]).date()
    for k in ("--de", "--ate"):
        i = args.index(k); del args[i:i + 2]
    aluguel_arqs = []
    if "--aluguel" in args:
        i = args.index("--aluguel"); aluguel_arqs = sorted(glob.glob(args[i + 1])); del args[i:i + 2]
    receb_arqs = []
    if "--recebimentos" in args:
        i = args.index("--recebimentos"); receb_arqs = sorted(glob.glob(args[i + 1])); del args[i:i + 2]
    extrato_arq, portais = args[0], args[1:]
    lojas = carrega_lojas()
    aluguel = ler_aluguel(aluguel_arqs, lojas)
    recebimentos = ler_recebimentos(receb_arqs, lojas)   # {"comp": {filial: {(data, prod): {(tipo, band): cent}}}, "antec": {...}}
    filiais = list(lojas.values())
    ex = extrato_cartao(extrato_arq, filiais)
    extrato_ate = ex["Data"].max() if len(ex) else None
    EST = estornos_aluguel(extrato_arq, filiais)

    lotes, por_dia_venda = [], []
    for (filial, ec), df in ler_portais(portais, lojas).items():
        v = vendas_cartao(df)
        # o ciclo de pagamento segue a data CALENDÁRIO da venda (a madrugada de 01/10 paga em 02/10 junto com o dia 01);
        # o recorte do período é por dia de MOVIMENTO (Data), igual ao PDV: a madrugada do último dia é do período.
        # Cada lote (loja × dia de pagamento × produto) é montado com TODAS as vendas que a Sicredi pagou nesse dia,
        # inclusive as de antes/depois do período, e conferido inteiro contra o extrato; o registro do lote fica só
        # com a parte do período (líquido, antecipação proporcional, aluguel inteiro) e herda o veredito do lote inteiro
        v["cal"] = pd.to_datetime(v["dt"]).dt.date
        v["Data"] = pd.to_datetime(v["Data"]).dt.date
        # relatório de recebimentos: a data real de pagamento de cada venda (por autorização) vale mais que a regra
        # D+1 útil usada quando o Histórico foi exportado antes de a Sicredi registrar o pagamento
        rv = recebimentos["vendas"].get(filial)
        if rv is not None and len(v):
            # chave = autorização + produto + data calendário da venda: o código de autorização se repete entre vendas
            # de dias diferentes (BIGGS 03: 200746 em 16/10 e em 12/11), e só o código levava a venda ao lote errado
            real = dict(zip(rv["Cód. de autorização"].astype(str).str.strip() + "|" + rv["prod"] + "|" + pd.to_datetime(rv["dt"]).dt.date.astype(str), rv["d"]))
            chave = v["Cód. de autorização"].astype(str).str.strip() + "|" + v["prod"] + "|" + v["cal"].astype(str)
            achou = chave.map(real)
            troca = v["pago_em"].isna() & achou.notna()
            v.loc[troca, "pagto"] = achou[troca]; v.loc[troca, "pago_em"] = achou[troca]
        v_all = v   # todas as vendas do Histórico lido (antes, dentro e depois do período)
        v = v[(v["Data"] >= de) & (v["Data"] <= ate)]
        hist_ate = v_all["cal"].max() if len(v_all) else None   # até que dia de venda o Histórico lido vai
        xl = ex[ex["Loja"] == filial]
        datas = sorted(set(v["pagto"].dropna()) | set(xl["Data"]))
        for d in datas:
            if d < de:
                continue
            do_dia = []
            for prod in ("debito", "credito"):
                va = v_all[(v_all["pagto"] == d) & (v_all["prod"] == prod)]
                vp = v[(v["pagto"] == d) & (v["prod"] == prod)]
                rv = recebimentos["vendas"].get(filial)
                if rv is not None:
                    ja = set(va["Cód. de autorização"].astype(str).str.strip() + "|" + va["cal"].astype(str))
                    extra = rv[(rv["d"] == d) & (rv["prod"] == prod) & ~(rv["Cód. de autorização"].astype(str).str.strip() + "|" + pd.to_datetime(rv["dt"]).dt.date.astype(str)).isin(ja)]
                    if len(extra):
                        va = pd.concat([va, extra.drop(columns=["d"])], ignore_index=True)   # venda paga nesse dia que o Histórico lido não traz
                xx = xl[(xl["Data"] == d) & (xl["prod"] == prod)]
                if not len(va) and not len(xx):
                    continue
                comp = recebimentos["comp"].get(filial, {}).get((d, prod))
                ant = {b: c for (dd, b), c in recebimentos["antec"].get(filial, {}).items() if dd == d} if prod == "credito" and filial in recebimentos["antec"] else None
                lq = {b: c for (dd, p, b), c in recebimentos["liq"].get(filial, {}).items() if dd == d and p == prod} or None
                l_ = com_compensacao(filial, d, prod, va, xx, extrato_ate, comp, ant, lq) if comp else lote(filial, d, prod, va, xx, extrato_ate, antec_exata=ant, liq_exato=lq)
                l_["_vp"] = vp; l_["_va"] = len(va)
                do_dia.append(l_)
            coberto = any(a <= d <= b for a, b in recebimentos["cobre"].get(filial, []))
            if not coberto:   # dia coberto pelo relatório de recebimentos: o aluguel já veio abatido lote a lote
                aplica_aluguel(do_dia, aluguel.get((filial, d), 0))
            # o lote inteiro foi conferido; agora cada registro fica só com a parte do período
            for l_ in do_dia:
                vp = l_.pop("_vp"); n_all = l_.pop("_va"); fora = n_all - len(vp)
                if not len(vp):
                    if l_["Status"] == "AGUARDA EXTRATO":
                        l_["_fora"] = True   # lote só de vendas de fora do período e ainda sem extrato: não é deste período
                        continue
                    if True:
                        l_.update({"Status": "VENDA ANTES DO PERÍODO", "Esperado na conta (R$)": None, "Δ recebido − esperado (R$)": 0.0,
                                   "Detalhe": "crédito no extrato sem venda do período (vendas de antes ou de depois do período)" if n_all else "crédito no extrato sem venda no Histórico lido (vendas anteriores ao período)"})
                    l_.update({"Vendas (qtd)": 0, "Vendas de": "", "Por dia": "{}", "Sem data efetiva (R$)": 0.0, "Vendas sem data efetiva (qtd)": 0,
                               "Bruto (R$)": 0.0, "MDR (R$)": 0.0, "Líquido previsto (R$)": 0.0, "Antecipação (R$)": 0.0, "Taxa antecipação (%)": None})
                    continue
                if not fora:
                    continue
                # lote com vendas de fora do período: sem relatório de recebimentos e com o Histórico lido parando antes
                # da véspera do pagamento, o lote inteiro está incompleto e não dá para dizer que a Sicredi pagou a mais ou a menos
                incompleto = d > ate and not coberto and (hist_ate is None or hist_ate < d - timedelta(days=1))
                liq_p = int(vp["liq_cent"].sum()); liq_f = int(round(l_["Líquido previsto (R$)"] * 100))
                antec_p = l_["Antecipação (R$)"] * liq_p / liq_f if liq_f else 0.0
                alug = l_.get("Aluguel (R$)", 0.0) or 0.0
                esp_p = round(liq_p / 100 - antec_p - alug, 2) if l_["Esperado na conta (R$)"] is not None else None
                nota = f"lote de {d:%d/%m} conferido inteiro: {n_all} vendas, {fora} de fora do período (R$ {(liq_f-liq_p)/100:.2f} de líquido); aqui só a parte do período"
                l_.update({"Vendas (qtd)": len(vp), "Vendas de": ", ".join(sorted({str(x) for x in vp["Data"]})),
                           "Por dia": json.dumps({str(k): int(x) for k, x in vp.groupby("Data")["liq_cent"].sum().items()}),
                           "Sem data efetiva (R$)": int(vp[vp["pago_em"].isna()]["liq_cent"].sum()) / 100, "Vendas sem data efetiva (qtd)": int(vp["pago_em"].isna().sum()),
                           "Bruto (R$)": int(vp["bruto_cent"].sum()) / 100, "MDR (R$)": int(vp["mdr_cent"].sum()) / 100, "Líquido previsto (R$)": liq_p / 100,
                           "Antecipação (R$)": round(antec_p, 2), "Esperado na conta (R$)": esp_p,
                           "Detalhe": (l_["Detalhe"] + "; " if l_["Detalhe"] else "") + nota})
                if incompleto:
                    l_.update({"Status": "LOTE FORA DO PERÍODO", "Recebido (R$)": None, "Δ recebido − esperado (R$)": 0.0,
                               "Detalhe": f"pago em {d:%d/%m}, depois do fim do período: o crédito junta vendas de depois que o Histórico lido ainda não traz; confere no mês seguinte ou com o relatório de recebimentos"})
                elif l_["Recebido (R$)"] is not None and esp_p is not None:
                    # o Δ do lote é repartido por bandeira na proporção do líquido do período: a falta de uma venda de
                    # fora do período (ex.: AMEX de 11/12 num lote pago em 14/12) não vira cobrança do dia 10
                    db = l_.get("_delta_band") or {}
                    if db:
                        liq_b_all = va.groupby("band")["liq_cent"].sum().to_dict(); liq_b_p = vp.groupby("band")["liq_cent"].sum().to_dict()
                        delta_p = sum(dv * (liq_b_p.get(b, 0) / liq_b_all[b]) for b, dv in db.items() if liq_b_all.get(b)) / 100
                        delta_p += sum(dv for b, dv in db.items() if not liq_b_all.get(b)) / 100   # bandeira recebida sem venda prevista: fica onde está
                        l_["Δ recebido − esperado (R$)"] = round(delta_p, 2)
                        if l_["Status"] in ("CONCILIADO", "DIVERGENTE"):
                            l_["Status"] = "CONCILIADO" if abs(delta_p) <= tol(int(round(esp_p * 100))) / 100 else "DIVERGENTE"
                    l_["Recebido (R$)"] = round(esp_p + l_["Δ recebido − esperado (R$)"], 2)
            lotes.extend(l_ for l_ in do_dia if not l_.pop("_fora", False))
        # por dia de venda: para onde foi o líquido de cada dia e se chegou
        st = {(l["Pagamento"], l["Produto"]): l["Status"] for l in lotes if l["Filial"] == filial}
        for (d, prod), g in v.groupby(["Data", "prod"]):
            pagos = sorted(set(g["pagto"].dropna()))
            status = [st.get((p, "Crédito" if prod == "credito" else "Débito"), "AGUARDA EXTRATO") for p in pagos]
            por_dia_venda.append({"Filial": filial, "Venda": d, "Produto": "Crédito" if prod == "credito" else "Débito", "Líquido (R$)": int(g["liq_cent"].sum()) / 100,
                                  "Pago em": ", ".join(p.strftime("%d/%m") for p in pagos),
                                  "Status": "CONCILIADO" if status and all(s == "CONCILIADO" for s in status) else "DIVERGENTE" if any(s in ("DIVERGENTE", "SEM CRÉDITO") for s in status) else "AGUARDA PORTAL" if any(s == "AGUARDA PORTAL" for s in status) else "AGUARDA EXTRATO"})

    L = pd.DataFrame(lotes).drop(columns=["_falta_band", "_delta_band"], errors="ignore").sort_values(["Filial", "Pagamento", "Produto"])
    V = pd.DataFrame(por_dia_venda).sort_values(["Filial", "Venda", "Produto"])
    res = (L[L["Status"] != "VENDA ANTES DO PERÍODO"].groupby(["Filial", "Produto"])
           .agg(**{"Líquido previsto (R$)": ("Líquido previsto (R$)", "sum"), "Antecipação (R$)": ("Antecipação (R$)", "sum"), "Esperado na conta (R$)": ("Esperado na conta (R$)", "sum"),
                   "Recebido (R$)": ("Recebido (R$)", "sum"), "Δ (R$)": ("Δ recebido − esperado (R$)", "sum"),
                   "Lotes": ("Status", "size"), "Conciliados": ("Status", lambda s: int((s == "CONCILIADO").sum())),
                   "Divergentes": ("Status", lambda s: int(s.isin(["DIVERGENTE", "SEM CRÉDITO"]).sum())), "Aguardam extrato": ("Status", lambda s: int((s == "AGUARDA EXTRATO").sum())), "Aguardam portal": ("Status", lambda s: int((s == "AGUARDA PORTAL").sum()))})
           .round(2).reset_index())
    T, TA = confere_taxas(recebimentos, de, ate)
    out = RAIZ / "saida" / f"concilia_cartao_banco_{de}_a_{ate}.xlsx"
    with pd.ExcelWriter(out) as w:
        res.to_excel(w, sheet_name="Resumo loja", index=False)
        L.to_excel(w, sheet_name="Recebimentos", index=False)
        V.to_excel(w, sheet_name="Por dia de venda", index=False)
        ex.sort_values(["Loja", "Data"]).to_excel(w, sheet_name="Extrato cartão", index=False)
        (T if len(T) else pd.DataFrame(columns=["Filial", "Pagamento", "Venda", "Produto", "Bandeira", "A mais (R$)", "Motivo"])).to_excel(w, sheet_name="Taxas fora do contrato", index=False)
        EST.to_excel(w, sheet_name="Estornos de aluguel", index=False)
        if len(TA):
            TA.to_excel(w, sheet_name="Taxa aplicada por loja", index=False)
    if len(T) or len(TA):
        # lista à parte para mandar à Sicredi (o roda_tudo apaga só os concilia_cartao_banco_*)
        out_t = RAIZ / "saida" / f"taxas_fora_do_contrato_{de}_a_{ate}.xlsx"
        with pd.ExcelWriter(out_t) as w:
            (T if len(T) else pd.DataFrame(columns=["Filial", "Terminal", "Produto", "Bruto (R$)", "A mais (R$)"])).groupby(["Filial", "Terminal", "Produto"]).agg(**{"Vendas": ("Bruto (R$)", "size"), "Bruto (R$)": ("Bruto (R$)", "sum"), "A mais (R$)": ("A mais (R$)", "sum")}).round(2).reset_index().to_excel(w, sheet_name="Por máquina", index=False)
            T.to_excel(w, sheet_name="Vendas", index=False)
            if len(TA):
                TA.to_excel(w, sheet_name="Taxa aplicada por loja", index=False)
    n = L["Status"].value_counts().to_dict()
    print(f"{len(L)} lotes · {n} · extrato lido até {extrato_ate} · taxas fora do contrato: {len(T)} vendas, R$ {T['A mais (R$)'].sum() if len(T) else 0:.2f} a mais · gravado em {out}")


if __name__ == "__main__":
    main()
