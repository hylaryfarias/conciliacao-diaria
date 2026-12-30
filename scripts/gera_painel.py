#!/usr/bin/env python3
"""Gera painel/index.html a partir das planilhas de saida/ e do relatório do PDV.

Uso:
    python3 scripts/gera_painel.py <pdv_cupons.xlsx> --de AAAA-MM-DD --ate AAAA-MM-DD

Lê saida/concilia_pix_*.xlsx e concilia_pix_banco_*.xlsx (PIX, etapas 1 e 2),
concilia_credito_*.xlsx e concilia_debito_*.xlsx (cartão, etapa 1) e injeta um JSON em
painel/template.html no marcador /*DADOS*/.
"""
import glob
import json
import re
import sys
from zoneinfo import ZoneInfo
from datetime import date, datetime, timedelta
from pathlib import Path

import pandas as pd

sys.path.insert(0, str(Path(__file__).parent))
from concilia_pix import HORA_VIRADA, carrega_lojas  # noqa: E402
from portal_sicredi import ler_portais, ler_tef, ler_vr_tef  # noqa: E402

# Lojas cujo PIX passa pela TEF (não aparece no Histórico do Sicredi). Sem o relatório da TEF, o PIX delas é
# conciliado PDV × banco: o cupom confirmado pelo extrato conta como pago.
TEF_LOJAS = {"BIGGS 01 - MARINGA", "BIGGS 07 - JAMIL E ACAI", "BIGGS 11 - SANTO AMARO"}

from pdv_pix import ler_pdv  # noqa: E402

RAIZ = Path(__file__).resolve().parent.parent
# PIX que paga vários cupons já revisados e aprovados pelo Financeiro (chave loja|dia de movimento|aut. do PIX)
try:
    PIX_GRUPOS_OK = set(json.loads((RAIZ / "ajustes" / "pix_grupos_aprovados.json").read_text(encoding="utf-8")))
except FileNotFoundError:
    PIX_GRUPOS_OK = set()
def _tef_ate():
    t = ler_tef(str(RAIZ / "entrada" / "pix_tef_*.xlsx"))
    return max(t["Data calendário"]) if len(t) else pd.Timestamp("2000-01-01").date()
tef_ate = _tef_ate()   # último dia coberto pelo relatório da TEF
DOW = ["seg", "ter", "qua", "qui", "sex", "sáb", "dom"]
FERIADOS = {date(2026, 10, 12), date(2026, 11, 2), date(2026, 11, 15), date(2026, 11, 20)}
MARCA = {"ROBS": "robs", "MAPOLI": "mapoli"}
FORMAS = {
    "pix": {"PIX MAQUININHA", "PIX - TEF", "TEF - PIX"},
    "credito": {"TEF - CREDITO", "CARTAO CREDITO"},
    "debito": {"TEF - DEBITO", "CARTAO DEBITO"},
}


def marca(filial: str) -> str:
    for k, v in MARCA.items():
        if filial.startswith(k):
            return v
    return filial.split()[0].lower()


def r2(x) -> float:
    return round(float(x), 2) if pd.notna(x) else 0.0


def le(padrao: str, aba: str, col_data="Data") -> pd.DataFrame:
    fs = glob.glob(str(RAIZ / "saida" / padrao))
    if not fs:
        return pd.DataFrame()
    df = pd.concat([pd.read_excel(f, sheet_name=aba) for f in fs], ignore_index=True)
    if col_data in df.columns:
        df[col_data] = pd.to_datetime(df[col_data]).dt.date
    return df


def meses_fechados() -> dict:
    """Meses travados em ajustes/meses_fechados.json: {"2026-10": {"fechado_em": ..., "por": ..., "nota": ...}}.
    Um mês fechado não é regerado (os arquivos em painel/dados ficam como estão) a menos que se passe --destravar."""
    f = RAIZ / "ajustes" / "meses_fechados.json"
    return json.loads(f.read_text()) if f.exists() else {}


def dias_fechados() -> dict:
    """Dias conferidos e travados em ajustes/dias_fechados.json: {"2026-12-01": {"fechado_em", "por", "nota", "importar_hash",
    "snapshot": {"<loja>|<mod>": {"pdv", "maq", "delta"}}}}. O painel desse dia é regerado normalmente (o dia precisa seguir
    aparecendo com a maquininha e o banco), mas o retrato (snapshot) guardado na trava é comparado com o que saiu: se algum
    número mudou, o dia recebe "mudou" e o painel avisa. Nenhum ajuste ou fechamento do dia entra, muda ou sai (API e importação)."""
    f = RAIZ / "ajustes" / "dias_fechados.json"
    return json.loads(f.read_text()) if f.exists() else {}


def confere_dias_fechados(lojas: list, mes: str) -> dict:
    """Entradas de dias_fechados.json deste mês, sem o snapshot e com "mudou" quando o retrato não bate com o painel gerado."""
    out = {}
    for dia, info in sorted(dias_fechados().items()):
        if dia[:7] != mes:
            continue
        e = {k: v for k, v in info.items() if k != "snapshot"}
        snap = info.get("snapshot") or {}
        mud = []
        for l in lojas:
            for m in ("pix", "credito", "debito"):
                d = next((x for x in l["mod"][m]["dias"] if x["data"] == dia), None)
                atual = {k: (round(d[k], 2) if isinstance(d.get(k), (int, float)) else d.get(k)) for k in ("pdv", "maq", "delta")} if d and d.get("maq") is not None else None
                antes = snap.get(f"{l['nome']}|{m}")
                if antes != atual and (antes is not None or atual is not None):
                    mud.append(f"{l['nome']} {m}: {antes} → {atual}")
        if mud:
            e["mudou"] = mud
            print(f"ATENÇÃO: dia {dia} está fechado (trava) e {len(mud)} número(s) mudaram desde a trava:", *mud, sep="\n  ", file=sys.stderr)
        out[dia] = e
    return out


def nao_pagos(lojas: list, de: date, ate: date) -> list:
    """Vendas de cartão que a loja deu como pagas e a Sicredi não aprovou (saida/pendentes_sicredi.xlsx,
    gerado por pendentes_sicredi.py). Marca o dia da forma com nao_pago (soma) e devolve a lista do período."""
    arq = RAIZ / "saida" / "pendentes_sicredi.xlsx"
    if not arq.exists():
        return []
    np_ = pd.read_excel(arq, sheet_name="Não pagos", dtype=str).fillna("")
    out = []
    por_nome = {l["nome"]: l for l in lojas}
    for _, r in np_.iterrows():
        d = str(r["Dia movimento"])[:10]
        if not (de.isoformat() <= d <= ate.isoformat()):
            continue
        item = {"loja": r["Loja"], "data": d, "hora": r["Hora"], "forma": r["Forma"], "valor": r2(float(r["Valor"])), "situacao": r["Situação"],
                "detalhe": r["Detalhe"], "cupom": r["Cupom"], "terminal": r["Terminal"], "aut": r["Autorização"]}
        out.append(item)
        l = por_nome.get(r["Loja"])
        mod = l and l["mod"].get(r["Forma"])
        dia = mod and next((x for x in mod["dias"] if x["data"] == d), None)
        if dia is not None:
            dia["nao_pago"] = r2(dia.get("nao_pago", 0) + item["valor"])
            dia.setdefault("nao_pago_itens", []).append(item)
    if out:
        print(f"ATENÇÃO: {len(out)} venda(s) não paga(s) pela Sicredi no período: " + "; ".join(f"{x['loja']} {x['data']} R$ {x['valor']:.2f}" for x in out), file=sys.stderr)
    return out


def auditoria_receb(de: date, ate: date) -> list:
    """Inconsistências dos relatórios de pagamentos (saida/auditoria_recebimentos.xlsx, de audita_recebimentos.py).
    Cada uma pertence ao dia da venda: só entra a de venda dentro do período do painel (até o último dia completo)."""
    arq = RAIZ / "saida" / "auditoria_recebimentos.xlsx"
    if not arq.exists():
        return []
    a = pd.read_excel(arq, sheet_name="Inconsistências", dtype=str).fillna("")
    iso = lambda x: pd.to_datetime(x, dayfirst=True, errors="coerce")
    out = [{"loja": r["Loja"], "tipo": r["Tipo"], "data": iso(r["Data da venda"]).strftime("%Y-%m-%d"), "hora": r["Hora"], "produto": r["Produto"],
            "valor": r2(float(r["Valor"] or 0)), "pago": r["Pago em"], "detalhe": r["Detalhe"]} for _, r in a.iterrows()
           if pd.notna(iso(r["Data da venda"])) and de <= iso(r["Data da venda"]).date() <= ate]
    if out:
        print(f"ATENÇÃO: {len(out)} inconsistência(s) nos recebimentos: " + "; ".join(f"{x['tipo']} {x['loja']} {x['data']} R$ {x['valor']:.2f}" for x in out), file=sys.stderr)
    return out


def main() -> None:
    args = sys.argv[1:]
    de = pd.Timestamp(args[args.index("--de") + 1]).date()
    ate = pd.Timestamp(args[args.index("--ate") + 1]).date()
    trava = meses_fechados().get(de.isoformat()[:7])
    if trava and "--destravar" not in args:
        sys.exit(f"{de.isoformat()[:7]} está FECHADO desde {trava.get('fechado_em')} ({trava.get('por')}): o painel desse mês não é regerado. "
                 "Para mexer, é preciso autorização: rode de novo com --destravar (ou remova o mês de ajustes/meses_fechados.json).")

    b = ler_pdv(args[0])
    b["dt_pdv"] = pd.to_datetime(b["Data"].astype(str) + " " + b["Hora"].astype(str).str[:5])
    b.loc[b["dt_pdv"].dt.hour < HORA_VIRADA, "dt_pdv"] += pd.Timedelta(days=1)   # só para ordenar; "Data" segue sendo o dia de movimento do PDV
    pdv_ate = b["Data"].max()                      # último dia de movimento coberto pelo relatório de cupons
    # PADRÃO do Financeiro (29/12/2026): o painel só mostra dias COMPLETOS. O dia de movimento D vai até 10h de D+1,
    # então D só está completo quando o relatório de vendas da maquininha de TODAS as lojas e a TEF já cobrem D+1.
    # Se o --ate pedir além disso, o período é cortado no último dia completo (só passa com --incompleto).
    fim_vendas = {}
    for f in glob.glob(str(RAIZ / "entrada" / "portal" / "vendas_*_*-*_detalhado_*.xlsx")):
        m_ = re.search(r"vendas_(\w+?)_\d{8}-(\d{8})_detalhado", Path(f).name)
        if m_:
            fim = datetime.strptime(m_.group(2), "%d%m%Y").date()
            fim_vendas[m_.group(1)] = max(fim_vendas.get(m_.group(1), fim), fim)
    # Teknisa (BIGGS 02, 04, 05, 06, 07, 08, 13): cada loja tem o próprio relatório; o arquivo "..._a_<fim>.xlsx" só garante
    # o dia de movimento até <fim> − 1 (o dia <fim> vai até 10h do dia seguinte). Erro de 30/12: o relatório da BIGGS 02 e 04
    # parava no meio do dia 28 e o painel mostrou o 28 como completo, porque o corte olhava o PDV de todas as lojas juntas.
    fim_tk = {}
    for f in glob.glob(str(RAIZ / "entrada" / "pdv_cupons_teknisa_*_caixa_*_a_*.xlsx")):
        m_ = re.search(r"pdv_cupons_teknisa_(\w+?)_caixa_\d{4}-\d{2}-\d{2}_a_(\d{4}-\d{2}-\d{2})\.xlsx", Path(f).name)
        if m_:
            fim = datetime.strptime(m_.group(2), "%Y-%m-%d").date()
            fim_tk[m_.group(1)] = max(fim_tk.get(m_.group(1), fim), fim)
    fim_tk = {k: v for k, v in fim_tk.items() if v >= de}
    # PADRÃO (30/12/2026): o dia só entra se TODAS as fontes (PDV, vendas da maquininha, TEF, recebimentos, banco) cobrem o
    # dia inteiro em TODAS as lojas, medido no conteúdo dos arquivos (scripts/completude.py), não por o arquivo ter chegado
    from completude import completude
    comp = completude(de.isoformat()[:7])
    print(comp.to_string(index=False), file=sys.stderr)
    fim_comp = [d for d in comp["completo_ate"]]
    ate_completo = min([pdv_ate] + ([min(fim_vendas.values()) - timedelta(days=1)] if fim_vendas else []) + [tef_ate - timedelta(days=1)]
                       + ([min(fim_tk.values()) - timedelta(days=1)] if fim_tk else [])
                       + ([de - timedelta(days=1)] if any(d is None or pd.isna(d) for d in fim_comp) else [min(fim_comp)]))
    if ate > ate_completo and "--incompleto" not in args:
        print(f"ATENÇÃO: --ate {ate.isoformat()} pede dia incompleto; painel cortado em {ate_completo.isoformat()} "
              f"(PDV até {pdv_ate}, vendas da maquininha de todas as lojas até {min(fim_vendas.values()) if fim_vendas else '—'}, TEF até {tef_ate}, Teknisa até {min(fim_tk.values()) if fim_tk else '—'}).", file=sys.stderr)
        ate = ate_completo
    b = b[(b["Data"] >= de) & (b["Data"] <= ate)]
    b["forma"] = b["Desc. pagam."].str.upper()
    pdv_dia = {m: b[b["forma"].isin(f)].groupby(["Filial", "Data"])["cent"].agg(qtd="count", cent="sum") for m, f in FORMAS.items()}
    # ---- visão de caixa: todas as formas do PDV por loja e dia (as que não passam pela maquininha também) e o voucher da máquina
    def cat_forma(f: str) -> str:
        for m, fs in FORMAS.items():
            if f in fs:
                return m
        if "IFOOD" in f: return "online"   # "Voucher IFood (Desconto)": desconto do iFood, não passa na maquininha (não é vale)
        if "VOUCHER" in f or "VALE" in f: return "voucher"
        if ("REFEI" in f or "ALIMENTA" in f) and "FUNC" not in f: return "voucher"   # Teknisa "REFEICAO TEF": vale refeição passado na máquina
        if "DINHEIRO" in f: return "dinheiro"
        if "ONLINE" in f or "IFOOD" in f: return "online"
        if "PRAZO" in f: return "prazo"
        return "outros"
    b["cat"] = b["forma"].map(cat_forma)
    cx_pdv = b[~b["cat"].isin(FORMAS)].groupby(["Filial", "Data", "cat"])["cent"].agg(qtd="count", cent="sum")
    cx_maq = {}   # (filial, data) -> (qtd, cent) de voucher aprovado na maquininha (portal Sicredi)
    try:
        for (fil, _ec), pdf in ler_portais(sorted(glob.glob(str(RAIZ / "entrada" / "portal" / "*detalhado*.xlsx"))), carrega_lojas()).items():
            v = pdf[(pdf["Produto"].astype(str).str.upper().str.strip() == "VOUCHER") & (pdf["Status"].astype(str).str.upper().isin({"APROVADA", "AUTORIZADA"}))]
            for d_, g in v.groupby("Data"):
                cx_maq[(fil, d_)] = (len(g), int(g["cent"].sum()))
    except Exception as e:   # sem portal não há voucher da máquina; a visão de caixa segue só com o PDV
        print("voucher da máquina indisponível:", e, file=sys.stderr)
    # VR (Benefícios/Refeição) passa na maquininha pela TEF, mas é paga pela VR direto na conta e não aparece no portal
    # Sicredi: entra no voucher da máquina pelo relatório da TEF (sem isso o vale VR aparecia como falta no caixa)
    try:
        vr = ler_vr_tef(str(RAIZ / "entrada" / "pix_tef_*.xlsx"))
        for (fil, d_), g in vr.groupby(["Filial", "Data"]):
            q_, c_ = cx_maq.get((fil, d_), (0, 0))
            cx_maq[(fil, d_)] = (q_ + len(g), c_ + int(g["cent"].sum()))
    except Exception as e:
        print("VR da TEF indisponível:", e, file=sys.stderr)

    e1 = le("concilia_pix_2*.xlsx", "Resumo loja x dia"); e1p = le("concilia_pix_2*.xlsx", "PDV sem par"); e1m = le("concilia_pix_2*.xlsx", "Maquininha sem par")
    e2 = le("concilia_pix_banco_*.xlsx", "Resumo loja x dia", "Venda"); e2p = le("concilia_pix_banco_*.xlsx", "Pendências"); e2s = le("concilia_pix_banco_*.xlsx", "Banco sem venda")
    cart = {m: (le(f"concilia_{m}_2*.xlsx", "Resumo loja x dia"), le(f"concilia_{m}_2*.xlsx", "Maquininha sem par"), le(f"concilia_{m}_2*.xlsx", "PDV sem par")) for m in ("credito", "debito")}
    csv_ = {m: le(f"concilia_{m}_2*.xlsx", "Serviço não baixado") for m in ("credito", "debito")}
    l1 = le("concilia_pix_2*.xlsx", "PDV x maquininha")              # linhas PIX, lado PDV
    lb = le("concilia_pix_banco_*.xlsx", "Venda x banco")             # linhas PIX, lado banco
    lc = {m: le(f"concilia_{m}_2*.xlsx", "Maquininha x PDV") for m in ("credito", "debito")}
    # etapa 2 do cartão: o que a Sicredi devia pagar × o que caiu na conta (concilia_cartao_banco.py)
    rec_l = le("concilia_cartao_banco_*.xlsx", "Recebimentos", col_data="Pagamento")
    rec_v = le("concilia_cartao_banco_*.xlsx", "Por dia de venda", col_data="Venda")
    # taxas cobradas acima do contrato (entrada/taxas_sicredi.csv), só vendas do período
    tx = le("concilia_cartao_banco_*.xlsx", "Taxas fora do contrato", col_data="Dia de movimento")
    if len(tx):
        tx = tx[(tx["Dia de movimento"] >= de) & (tx["Dia de movimento"] <= ate)]
    taxas = {"vendas": int(len(tx)), "a_mais": r2(tx["A mais (R$)"].sum()) if len(tx) else 0.0, "lojas": {},
             "itens": [{"dia": str(r["Dia de movimento"]), "loja": r["Filial"], "terminal": str(r["Terminal"]), "a_mais": r2(r["A mais (R$)"])} for _, r in tx.iterrows()] if len(tx) else []}   # o painel soma só o recorte
    if len(tx):
        for f, g in tx.groupby("Filial"):
            taxas["lojas"][f] = {"vendas": int(len(g)), "a_mais": r2(g["A mais (R$)"].sum()),
                                 "maquinas": [{"terminal": str(t), "vendas": int(len(h)), "a_mais": r2(h["A mais (R$)"].sum())} for t, h in g.groupby("Terminal")]}
    # pendências só do período do painel
    no_per = lambda df: df[(df["Data"] >= de) & (df["Data"] <= ate)] if len(df) else df
    # crédito no banco depois do fim do período que paga um cupom DO período (madrugada do último dia cai no banco no
    # dia seguinte; sábado cai na segunda): entra só para marcar o cupom como pago, não vira pendência do painel
    e2s_fora = e2s[(e2s["Data"] > ate) & e2s["Cupom PDV"].notna()].copy() if len(e2s) and "Cupom PDV" in e2s.columns else pd.DataFrame()
    e1p, e1m, e2p, e2s = no_per(e1p), no_per(e1m), no_per(e2p), no_per(e2s)
    if len(e2s_fora):
        e2s_fora["_fora"] = True
        e2s = pd.concat([e2s, e2s_fora], ignore_index=True)
    cart = {m: (r_, no_per(sm_), no_per(sp_)) for m, (r_, sm_, sp_) in cart.items()}
    csv_ = {m: no_per(x) for m, x in csv_.items()}
    banco_por_aut = {}
    if len(lb):
        for _, q in lb[lb["Status"] == "CONCILIADO"].iterrows():
            banco_por_aut[str(q["Ref"]).replace("aut. ", "")] = (str(q["Crédito"]), str(q["Pagador"]))
    ec_de = {v: k for k, v in carrega_lojas().items()}
    # aluguel das máquinas cobrado no mês (Histórico de aluguel do portal, um arquivo por EC): o card da loja mostra
    # quanto foi cobrado e em que dia, ao lado do que foi descontado das liquidações
    try:
        from concilia_cartao_banco import ler_aluguel
        alug = ler_aluguel(sorted(glob.glob(str(RAIZ / "entrada" / "aluguel" / "*.xlsx"))), carrega_lojas())
    except Exception:
        alug = {}
    aluguel_de = {}
    for (fil, d), cent in alug.items():
        if de <= d <= ate:
            aluguel_de.setdefault(fil, []).append({"data": d.isoformat(), "valor": cent / 100})
    # parte do aluguel abatida fora de crédito/débito (ex.: de um voucher), pelo relatório de recebimentos
    aluguel_outros = {}
    try:
        from concilia_cartao_banco import ler_recebimentos
        rec = ler_recebimentos(sorted(glob.glob(str(RAIZ / "entrada" / "recebimentos" / "*.xlsx"))), carrega_lojas())
        for fil, por in rec["cobranca"].items():   # loja sem Histórico de aluguel: a cobrança vem do relatório de recebimentos
            if fil not in aluguel_de:
                aluguel_de[fil] = [{"data": d.isoformat(), "valor": cent / 100} for d, cent in por.items() if de <= d <= ate]
        for fil, por in rec["comp"].items():
            for (d, prod), bands in por.items():
                if prod not in ("debito", "credito") and de <= d <= ate:
                    aluguel_outros.setdefault(fil, []).append({"data": d.isoformat(), "valor": sum(bands.values()) / 100, "de": prod})
    except Exception:
        pass
    # aluguel cobrado indevidamente e devolvido pela Sicredi ("REEMBOLSO POS SICREDI" no extrato): entrada que não é venda
    estorno_de = {}
    try:
        for _, q in le("concilia_cartao_banco_*.xlsx", "Estornos de aluguel").iterrows():
            if de <= q["Data"] <= ate:
                estorno_de.setdefault(str(q["Loja"]), []).append({"data": q["Data"].isoformat(), "valor": r2(q["Valor"]), "desc": str(q["Descrição"])})
    except Exception:
        pass
    MODK = {"PIX": "pix", "Crédito": "credito", "Débito": "debito"}
    cupL = le("concilia_cupom.xlsx", "Linhas")
    cupR = le("concilia_cupom.xlsx", "Cupons resolvidos")
    resolv_pdv, resolv_maq, expl = {}, {}, {}
    if len(cupL):
        cupL = cupL[(cupL["Data"] >= de) & (cupL["Data"] <= ate + pd.Timedelta(days=1))]   # +1: passada da madrugada seguinte é do último dia
        for _, q in cupR.iterrows():
            expl[(q["Filial"], str(q["Cupom"]))] = f"comanda {q['Cupom']} fechou {q['Total']:.2f}: PDV {q['FormasPDV']} · máquina {q['FormasMaq']}"
        ferr = {}   # (filial, mod, data, cupom) -> dados da venda na máquina (forma errada 1:1)
        for _, q in cupL.iterrows():
            k = (q["Filial"], MODK[q["Forma"]], q["Data"])
            if q["Lado"] != "PDV":   # passada da máquina: a chave é o dia de movimento (00:21 do dia 16 é do dia 15)
                k = (q["Filial"], MODK[q["Forma"]], (pd.Timestamp(f"{q['Data']} {str(q['Hora'])[:8]}") - pd.Timedelta(hours=HORA_VIRADA)).date())
            if q["Tipo"] == "FORMA ERRADA":
                if q["Lado"] == "PDV":
                    ferr[(q["Filial"], MODK[q["Forma"]], q["Data"], str(q["Ref"]).replace(".0", ""))] = q
                continue
            if q["Lado"] == "PDV":
                resolv_pdv.setdefault(k, {})[str(q["Ref"]).replace(".0", "")] = (r2(q["Valor"]), str(q["Cupom"]))
            else:
                resolv_maq.setdefault(k, {})[str(q["Ref"])] = (r2(q["Valor"]), str(q["Cupom"]))

    def aplica_comanda(filial, m, d, row, pend):
        """Marca linhas e pendências resolvidas pelo total da comanda; ajusta as somas do dia."""
        # 1:1 de formas diferentes = baixa errada: vira "provável forma errada" com botão de transferir
        for p in pend:
            q = ferr.get((filial, m, d, str(p.get("cupom", ""))))
            if q is not None and p["status"].startswith("SEM PAR") and p["data"] == d.isoformat():
                dcal = pd.to_datetime(q["DataMaq"]).date()
                dm = (pd.Timestamp(f"{dcal} {str(q['HoraMaq'])[:5]}") - pd.Timedelta(hours=HORA_VIRADA)).date()   # dia de movimento da venda na máquina
                p["status"] = f"PROVÁVEL FORMA ERRADA: {q['FormaMaq']}{'' if q['BandeiraMaq'] == q['FormaMaq'] else ' ' + str(q['BandeiraMaq'])} na máquina em {dcal:%d/%m} {q['HoraMaq']}"
                p["detalhe"] = f"terminal {q['TerminalMaq']} · aut. {q['AutMaq']}"
                p["aut"] = str(q["AutMaq"]); p["para"] = MODK[q["FormaMaq"]]; p["data_maq"] = dm.isoformat()
                for r in row.get("lanc", []):
                    if r.get("c") == p["cupom"] and str(r.get("s", "")).startswith("SEM PAR"):
                        r["s"] = p["status"]; r["hm"] = q["HoraMaq"]; r["t"] = str(q["TerminalMaq"]); r["a"] = str(q["AutMaq"])
        rp = resolv_pdv.get((filial, m, d), {}); rm = resolv_maq.get((filial, m, d), {})
        if not rp and not rm:
            return pend
        for r in row.get("lanc", []):
            if r.get("c") in rp and not str(r.get("s", "")).startswith("CONCILIADO"):
                r.pop("hm", None); r.pop("a", None); r.pop("t", None)
                r["s"] = "CONCILIADO POR TOTAL DA COMANDA"; r["cm"] = expl.get((filial, rp[r["c"]][1]), "")
            if r.get("a") in rm and str(r.get("s", "")).startswith("MAQUININHA SEM PAR"):
                r["s"] = "CONCILIADO POR TOTAL DA COMANDA"; r["c"] = rm[r["a"]][1]; r["cm"] = expl.get((filial, rm[r["a"]][1]), "")
        if "pdv_sem_par" in row:
            row["pdv_sem_par"] = r2(max(0, row["pdv_sem_par"] - sum(v for v, _ in rp.values())))
        if "maq_sem_par" in row:
            row["maq_sem_par"] = r2(max(0, row["maq_sem_par"] - sum(v for v, _ in rm.values())))
        row["comanda"] = r2(sum(v for v, _ in rp.values()))
        novo = []
        for p in pend:
            if p["data"] != d.isoformat():
                novo.append(p); continue
            if p.get("cupom") in rp and p["status"].startswith(("SEM PAR", "PROVÁVEL FORMA ERRADA")):   # a comanda já pagou o cupom: a pista de forma errada sai
                p = {k: v for k, v in p.items() if k not in ("aut", "para", "data_maq")}
                p = {**p, "status": "CONCILIADO POR TOTAL DA COMANDA", "detalhe": expl.get((filial, rp[p["cupom"]][1]), ""), "comanda": True}
            elif p["status"].startswith("MAQUININHA SEM PAR") and any(f"aut. {a}" in str(p["ref"]) for a in rm):
                continue
            novo.append(p)
        return novo

    extrato_ate = None
    if len(e2):
        creds = pd.to_datetime(e2["Crédito em"].dropna().astype(str).str.split(", ").explode()).dt.date
        extrato_ate = max(creds) if len(creds) else None

    def sel(df, filial, d, col="Data"):
        if not len(df):
            return None
        x = df[(df["Filial"] == filial) & (df[col] == d)]
        return x.iloc[0] if len(x) else None

    def hh(x):
        x = str(x)
        return x[11:16] if len(x) > 10 and x[10] == " " else x[:5]

    def dif_maq(x):
        """máquina − PDV da linha casada: diferença tolerada ou taxa de serviço não baixada (ambas são máquina − PDV)."""
        for c in ("Dif. valor (R$)", "Serviço (R$)"):
            if c in x.index and pd.notna(x[c]):
                return float(x[c])
        return 0.0

    def lanc_pdv(filial, m, d):
        q = b[(b["Filial"] == filial) & (b["Data"] == d) & (b["forma"].isin(FORMAS[m]))].sort_values("dt_pdv")
        return [{"h": hh(x["dt_pdv"]), "c": str(x["Cupom"]), "cx": str(x["Caixa"]), "f": str(x["Desc. pagam."]), "v": r2(x["cent"] / 100), "vp": r2(x["cent"] / 100), "s": "PDV"} for _, x in q.iterrows()]

    def lanc_pix(filial, d):
        if not len(l1) or not len(l1[(l1["Filial"] == filial) & (l1["Data"] == d)]):
            return lanc_pdv(filial, "pix", d)
        rows = []
        for _, x in l1[(l1["Filial"] == filial) & (l1["Data"] == d)].sort_values("Hora").iterrows():
            r = {"h": hh(x["Hora"]), "c": str(x["Cupom"]), "cx": str(x["Caixa"]), "f": str(x["Desc. pagam."]), "v": r2(x["Vl. pagamento"]), "vp": r2(x["Vl. pagamento"]), "s": str(x["Status"])}
            if pd.notna(x.get("Hora maq")):
                r.update(hm=hh(x["Hora maq"]), t=str(x["Terminal"]), a=str(x["Autorização"]), vm=r2(float(x["Vl. pagamento"]) + dif_maq(x)))
                if pd.notna(x.get("Dia maq")) and pd.to_datetime(x["Dia maq"]).date() != d:
                    r["dm"] = pd.to_datetime(x["Dia maq"]).date().isoformat()
                if str(x["Status"]) == "CONCILIADO" and str(x["Autorização"]) in banco_por_aut:
                    r["cr"], r["pg"] = banco_por_aut[str(x["Autorização"])]
            rows.append(r)
        if "Dia maq" in l1.columns:
            vm = l1[(l1["Filial"] == filial) & l1["Dia maq"].notna()]
            vm = vm[(pd.to_datetime(vm["Dia maq"]).dt.date == d) & (vm["Data"] != d)]
            for _, x in vm.iterrows():
                rows.append({"h": hh(x["Hora"]), "dp": x["Data"].isoformat(), "c": str(x["Cupom"]), "cx": str(x["Caixa"]), "f": str(x["Desc. pagam."]), "v": r2(x["Vl. pagamento"]), "vp": r2(x["Vl. pagamento"]),
                             "s": str(x["Status"]), "hm": hh(x["Hora maq"]), "t": str(x["Terminal"]), "a": str(x["Autorização"]), "vm": r2(float(x["Vl. pagamento"]) + dif_maq(x))})
        if len(e1m):
            for _, x in e1m[(e1m["Filial"] == filial) & (e1m["Data"] == d)].iterrows():
                rows.append({"s": "MAQUININHA SEM PAR NO PDV", "v": r2(x["Valor Bruto"]), "vm": r2(x["Valor Bruto"]), "hm": hh(x["dt"]), "t": str(x["Número do terminal"]), "a": str(x["Cód. de autorização"])})
        rows.sort(key=lambda r: r.get("hm") or r.get("h") or "")
        return rows

    def lanc_cartao(filial, m, d):
        L = lc[m]
        if not len(L) or not len(L[(L["Filial"] == filial) & (pd.to_datetime(L["Data"]).dt.date == d)]):
            return lanc_pdv(filial, m, d)
        rows = []
        for _, x in L[(L["Filial"] == filial) & (pd.to_datetime(L["Data"]).dt.date == d)].sort_values("Hora maq").iterrows():
            r = {"s": str(x["Status"]), "v": r2(x["Valor Bruto"]), "vm": r2(x["Valor Bruto"]), "hm": hh(x["Hora maq"]), "b": str(x["Bandeira"]), "t": str(x["Terminal"]), "a": str(x["Autorização"]), "mdr": r2(x["MDR"])}
            if str(x["Status"]).startswith(("CONCILIADO", "SERVIÇO")):
                r.update(h=hh(x["Hora PDV"]), c=str(x["Cupom"]), cx=str(x["Caixa"]), f=str(x["Forma PDV"]), vp=r2(float(x["Valor Bruto"]) - dif_maq(x)))
                if pd.notna(x["Dia PDV"]) and pd.to_datetime(x["Dia PDV"]).date() != d:
                    r["dp"] = pd.to_datetime(x["Dia PDV"]).date().isoformat()
            rows.append(r)
        vp = L[(L["Filial"] == filial) & L["Dia PDV"].notna()]
        vp = vp[(pd.to_datetime(vp["Dia PDV"]).dt.date == d) & (pd.to_datetime(vp["Data"]).dt.date != d)]
        for _, x in vp.sort_values("Hora PDV").iterrows():
            rows.append({"s": str(x["Status"]), "v": r2(x["Valor Bruto"]), "vm": r2(x["Valor Bruto"]), "vp": r2(float(x["Valor Bruto"]) - dif_maq(x)), "hm": hh(x["Hora maq"]), "dm": pd.to_datetime(x["Data"]).date().isoformat(), "b": str(x["Bandeira"]), "t": str(x["Terminal"]), "a": str(x["Autorização"]), "mdr": r2(x["MDR"]),
                         "h": hh(x["Hora PDV"]), "c": str(x["Cupom"]), "cx": str(x["Caixa"]), "f": str(x["Forma PDV"])})
        sp = cart[m][2]
        if len(sp):
            for _, x in sp[(sp["Filial"] == filial) & (sp["Data"] == d)].iterrows():
                rows.append({"s": "SEM PAR NA MAQUININHA", "h": hh(x["Hora"]), "c": str(x["Cupom"]), "cx": str(x["Caixa"]), "f": str(x["Desc. pagam."]), "v": r2(x["Vl. pagamento"]), "vp": r2(x["Vl. pagamento"])})
        return rows

    def viradas(filial, m):
        """Pares casados em que o dia da máquina difere do dia do PDV (cupom fechado depois da virada)."""
        out = []
        if m == "pix":
            if not len(l1) or "Dia maq" not in l1.columns:
                return out
            q = l1[(l1["Filial"] == filial) & l1["Dia maq"].notna() & l1["Status"].astype(str).str.startswith(("CONCILIADO", "SERVIÇO"))]
            for _, x in q.iterrows():
                dm = pd.to_datetime(x["Dia maq"]).date()
                if dm != x["Data"]:
                    out.append({"dm": dm, "dp": x["Data"], "v": r2(x["Vl. pagamento"]), "cupom": str(x["Cupom"]), "caixa": str(x["Caixa"]), "hp": hh(x["Hora"]), "hm": hh(x["Hora maq"]), "t": str(x["Terminal"]), "forma": str(x["Desc. pagam."])})
        else:
            L = lc[m]
            if not len(L):
                return out
            q = L[(L["Filial"] == filial) & L["Dia PDV"].notna() & L["Status"].astype(str).str.startswith(("CONCILIADO", "SERVIÇO"))]
            for _, x in q.iterrows():
                dm, dp = pd.to_datetime(x["Data"]).date(), pd.to_datetime(x["Dia PDV"]).date()
                if dm != dp:
                    out.append({"dm": dm, "dp": dp, "v": r2(x["Valor Bruto"]), "cupom": str(x["Cupom"]).replace(".0", ""), "caixa": str(x["Caixa"]), "hp": hh(x["Hora PDV"]), "hm": hh(x["Hora maq"]), "t": str(x["Terminal"]), "forma": str(x["Forma PDV"])})
        return out

    def aplica_viradas(filial, m, dias, pend):
        por_dia = {row["data"]: row for row in dias}
        for v in viradas(filial, m):
            rm, rp = por_dia.get(v["dm"].isoformat()), por_dia.get(v["dp"].isoformat())
            if rm is None and rp is None:
                continue
            if rm is not None and "maq" in rm:
                rm["virada_saiu"] = r2(rm.get("virada_saiu", 0) + v["v"])
            if rp is not None:
                rp["virada_entrou"] = r2(rp.get("virada_entrou", 0) + v["v"])
            pend.append({"etapa": 1, "data": v["dm"].isoformat(), "valor": v["v"], "ref": f"cupom {v['cupom']} · {v['caixa']}", "status": "CONCILIADO · VIRADA DE DIA",
                         "detalhe": f"pago na máquina {v['dm']:%d/%m} {v['hm']} (terminal {v['t']}) · fechado no PDV {v['dp']:%d/%m} {v['hp']} como {v['forma']}",
                         "cupom": v["cupom"], "comanda": True, "virada": True})
        return pend

    lojas = []
    # loja que saiu do PDV (trocou de sistema): entrada/pdv_fim.csv (loja;ate;motivo). Depois de 'ate' os dias dela
    # ficam como "aguarda PDV", em vez de aparecerem com toda a máquina sem cupom.
    pdv_fim = {}
    f_fim = RAIZ / "entrada" / "pdv_fim.csv"
    if f_fim.exists():
        t_fim = pd.read_csv(f_fim, sep=";", dtype=str).fillna("")
        pdv_fim = {r["loja"].strip(): pd.Timestamp(r["ate"]).date() for _, r in t_fim.iterrows() if r.get("loja") and r.get("ate")}
    for filial in sorted(b["Filial"].unique()):
        mods = {}
        pdv_ate_f = min(pdv_ate, pdv_fim.get(filial, pdv_ate))
        # ---- PIX
        dias, pend = [], []
        for d in pd.date_range(de, ate).date:
            row = {"data": d.isoformat(), "dow": DOW[d.weekday()], "feriado": d in FERIADOS}
            x = pdv_dia["pix"].loc[(filial, d)] if (filial, d) in pdv_dia["pix"].index else None
            row["pdv_qtd"] = int(x["qtd"]) if x is not None else 0; row["pdv"] = r2(x["cent"] / 100) if x is not None else 0.0
            y = sel(e1, filial, d)
            if y is not None and d > pdv_ate_f:
                row.update(maq_qtd=int(y["PIX maquininha (qtd)"]), maq=r2(y["PIX maquininha (R$)"]), sem_pdv=True)
            elif y is not None:
                row.update(maq_qtd=int(y["PIX maquininha (qtd)"]), maq=r2(y["PIX maquininha (R$)"]), conc=r2(y["Conciliado (R$)"]), servico=r2(y.get("Serviço não baixado (R$)", 0)),
                           pdv_sem_par=r2(y["PDV sem par (R$)"]), maq_sem_par=r2(y["Maquininha sem par (R$)"]), delta=r2(y["Δ PDV − maquininha (R$)"]))
            z = sel(e2, filial, d, "Venda")
            if z is not None:
                row.update(banco=r2(z["Caiu no banco (R$)"]), credito=str(z["Crédito em"]) if pd.notna(z["Crédito em"]) else "",
                           aguarda=r2(z["Aguarda extrato (R$)"]), nao_caiu=r2(z["Não caiu (R$)"]),
                           sem_banco=r2(z.get("PDV sem par no banco (R$)", 0)))
            row["lanc"] = lanc_pix(filial, d)
            if row.get("sem_pdv"):
                for r in row["lanc"]:
                    r["s"] = "AGUARDA PDV"
            dias.append(row)
        if len(e1p):
            for _, q in e1p[e1p["Filial"] == filial].iterrows():
                item = {"etapa": 1, "data": q["Data"].isoformat(), "valor": r2(q["Vl. pagamento"]), "ref": f"cupom {q['Cupom']} · {q['Hora']} · {q['Caixa']}",
                        "status": str(q["Status"]), "detalhe": f"terminal {q['Terminal']} · aut. {q['Autorização']} · comprovante {q['Comprovante']}" if pd.notna(q.get("Terminal")) else "",
                        "cupom": str(q["Cupom"]), "caixa": str(q["Caixa"]), "hora": str(q["Hora"])[:5], "forma": str(q["Desc. pagam."])}
                if str(q["Status"]).startswith("SERVIÇO"):
                    item["servico"] = r2(q.get("Serviço (R$)", 0))
                if pd.notna(q.get("Cupom igual")):
                    item["detalhe"] = f"o cupom vizinho {str(q['Cupom igual']).replace('.0', '')} é idêntico (mesmo caixa, valor e minuto) e casou com a venda da máquina: ou a comanda foi fechada duas vezes, ou este pagamento não entrou"
                if str(q["Status"]).startswith("PROVÁVEL FORMA ERRADA: VOUCHER"):
                    item.update(para="voucher", aut=str(q["Autorização"]), detalhe=f"{q.get('Modalidade maq')} {q.get('Bandeira maq')} · terminal {q['Terminal']} · aut. {q['Autorização']}")
                mm = re.search(r"FORMA ERRADA: (Crédito|Débito) .* em (\d\d)/(\d\d) (\d\d):", str(q["Status"]))
                if mm:
                    # data_maq é o DIA DE MOVIMENTO da venda na máquina: a hora da status é calendário; antes das 10h é o dia anterior
                    cal = pd.Timestamp(f"{q['Data'].year}-{mm.group(3)}-{mm.group(2)} {mm.group(4)}:00")
                    item.update(aut=str(q["Autorização"]), para="credito" if mm.group(1) == "Crédito" else "debito",
                                data_maq=(cal - pd.Timedelta(hours=HORA_VIRADA)).date().isoformat())
                pend.append(item)
        if len(e1m):
            for _, q in e1m[e1m["Filial"] == filial].iterrows():
                pend.append({"etapa": 1, "data": q["Data"].isoformat(), "valor": r2(q["Valor Bruto"]), "ref": f"aut. {q['Cód. de autorização']} · terminal {q['Número do terminal']}", "status": "MAQUININHA SEM PAR NO PDV", "detalhe": ""})
        if len(e2p):
            for _, q in e2p[e2p["Filial"] == filial].iterrows():
                pend.append({"etapa": 2, "data": q["Data"].isoformat(), "valor": r2(q["Valor"]), "ref": f"{q['Ref']} · {str(q['dt'])[11:16]}", "status": str(q["Status"]), "detalhe": ""})
        if len(e2s):
            for _, q in e2s[e2s["Loja"] == filial].iterrows():
                item = {"etapa": 2, "data": q["Data"].isoformat(), "valor": r2(q["Valor"]), "ref": str(q["Descrição"]), "status": str(q.get("Classificação", "BANCO SEM VENDA")), "detalhe": str(q.get("Evidência", "")), "banco": True}
                cp = str(q.get("Cupom PDV", "")).replace(".0", "")
                if cp and cp != "nan":
                    item["cupom_pago"] = cp
                    for pp in pend:
                        if pp.get("cupom") == cp and pp["status"].startswith(("SEM PAR", "PROVÁVEL FORMA ERRADA")):   # o crédito na conta decide, mesmo com pista de forma errada
                            pp["status"] = "CONCILIADO COM O BANCO · máquina não registrou"; pp.pop("aut", None); pp.pop("para", None); pp.pop("data_maq", None); pp["detalhe"] = f"PIX de R$ {r2(q['Valor']):.2f} entrou na conta em {q['Data']:%d/%m} ({str(q['Descrição'])[16:]})"; pp["comanda"] = True
                    for row in dias:
                        for r in row.get("lanc", []):
                            if r.get("c") == cp and str(r.get("s", "")).startswith(("SEM PAR", "PROVÁVEL FORMA ERRADA")):
                                r["s"] = "CONCILIADO COM O BANCO"; r["cr"] = q["Data"].isoformat(); r["pg"] = str(q["Descrição"])[16:]; r.pop("hm", None); r.pop("a", None)
                                row["pdv_sem_par"] = r2(max(0, row.get("pdv_sem_par", 0) - r["v"]))
                                # lojas com PIX pela TEF: o cupom confirmado pelo extrato conta como pago, igual a uma venda da
                                # maquininha, com ou sem relatório da TEF no dia (sem TEF a ponta é PDV × banco; com TEF, o PIX
                                # que chegou na conta sem passar nem pela TEF nem pela maquininha — ex.: cliente empresa pagando
                                # um pedido de delivery direto na conta — é pagamento do mesmo jeito).
                                # vale para toda loja: PIX que entrou na conta é pagamento, tenha ou não passado pela maquininha/TEF
                                if "maq" in row:
                                    r["vm"] = r["v"]; r["t"] = "TEF (banco)"
                                    row["maq"] = r2(row["maq"] + r["v"]); row["maq_qtd"] = row.get("maq_qtd", 0) + 1
                                    row["conc"] = r2(row.get("conc", 0) + r["v"]); row["delta"] = r2(row.get("delta", 0) - r["v"])
                                    if "banco" in row: row["banco"] = r2(row["banco"] + r["v"])
                if not q.get("_fora", False):
                    pend.append(item)
        # PIX que paga vários cupons (grupo N:1): o casamento fica, mas só vale depois da revisão do Financeiro
        # ("sempre com revisão os pix: aponta e eu decido", 22/12/2026). O aprovado vai em ajustes/pix_grupos_aprovados.json
        # (loja|dia|aut. do PIX); o resto vira pendência "A REVISAR". Vale a partir de dezembro/2026 (novembro não se mexe).
        grupos = {}
        for row in dias:
            if row["data"] < "2026-12-01":
                continue
            for r in row.get("lanc", []):
                mg = re.search(r"grupo (\d+):1 · PIX de R\$ ([\d.]+)", str(r.get("s", "")))
                if mg:
                    grupos.setdefault((row["data"], str(r.get("a", "")), float(mg.group(2)), r.get("hm", "")), []).append(r)
        for (dg, ag, vg, hg), rs in sorted(grupos.items()):
            if f"{filial}|{dg}|{ag}" in PIX_GRUPOS_OK:
                continue
            for r in rs:
                r["s"] = str(r["s"]) + " · A REVISAR"
            brl = lambda x: f"R$ {x:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
            cups = "; ".join(f"cupom {str(r.get('c', '')).replace('.0', '')} ({r.get('h', '')}, {brl(r.get('v', 0))})" for r in sorted(rs, key=lambda x: str(x.get("h", ""))))
            pend.append({"etapa": 1, "data": dg, "valor": r2(vg), "ref": f"PIX {hg} · aut. {ag}", "status": "PIX COM VÁRIOS CUPONS · A REVISAR",
                         "detalhe": f"um PIX de {brl(vg)} casado com {len(rs)} cupons: {cups}"})
        pend = [q for q in pend if pd.Timestamp(q["data"]).date() <= pdv_ate_f]   # sem PDV não há o que apontar
        for row in dias:
            pend = aplica_comanda(filial, "pix", pd.Timestamp(row["data"]).date(), row, pend)
        pend = aplica_viradas(filial, "pix", dias, pend)
        mods["pix"] = {"tem_maq": any("maq" in r for r in dias), "tem_banco": any("banco" in r for r in dias), "dias": dias, "pendencias": sorted(pend, key=lambda q: (q["etapa"], q["data"]))}

        # ---- cartão
        for m, (res, sem_m, sem_p) in cart.items():
            dias, pend = [], []
            for d in pd.date_range(de, ate).date:
                row = {"data": d.isoformat(), "dow": DOW[d.weekday()], "feriado": d in FERIADOS}
                x = pdv_dia[m].loc[(filial, d)] if (filial, d) in pdv_dia[m].index else None
                row["pdv_qtd"] = int(x["qtd"]) if x is not None else 0; row["pdv"] = r2(x["cent"] / 100) if x is not None else 0.0
                y = sel(res, filial, d)
                if y is not None and d > pdv_ate_f:
                    row.update(maq_qtd=int(y["Maquininha (qtd)"]), maq=r2(y["Maquininha bruto (R$)"]), mdr=r2(y["MDR (R$)"]), liquido=r2(y["Líquido (R$)"]), sem_pdv=True)
                elif y is not None:
                    row.update(maq_qtd=int(y["Maquininha (qtd)"]), maq=r2(y["Maquininha bruto (R$)"]), mdr=r2(y["MDR (R$)"]), liquido=r2(y["Líquido (R$)"]),
                               conc=r2(y["Casado (R$)"]), servico=r2(y.get("Serviço não baixado (R$)", 0)), pdv_sem_par=r2(y["PDV sem par (R$)"]), maq_sem_par=r2(y["Maquininha sem par (R$)"]), delta=r2(y["Δ PDV − maquininha (R$)"]))
                row["lanc"] = lanc_cartao(filial, m, d)
                if row.get("sem_pdv"):
                    for r in row["lanc"]:
                        r["s"] = "AGUARDA PDV"
                dias.append(row)
            if len(sem_m):
                for _, q in sem_m[sem_m["Filial"] == filial].iterrows():
                    pend.append({"etapa": 1, "data": q["Data"].isoformat(), "valor": r2(q["Valor Bruto"]), "ref": f"{q['Hora maq']} · {q['Bandeira']} · terminal {q['Terminal']} · aut. {q['Autorização']}", "status": "MAQUININHA SEM PAR NO PDV", "detalhe": ""})
            if len(sem_p):
                for _, q in sem_p[sem_p["Filial"] == filial].iterrows():
                    st = str(q.get("Status", "SEM PAR NA MAQUININHA")) if pd.notna(q.get("Status")) else "SEM PAR NA MAQUININHA"
                    item = {"etapa": 1, "data": q["Data"].isoformat(), "valor": r2(q["Vl. pagamento"]), "ref": f"cupom {q['Cupom']} · {q['Hora']} · {q['Caixa']}", "status": st,
                            "detalhe": f"{q['Modalidade maq']} {q['Bandeira maq']} · terminal {q['Terminal']} · aut. {q['Autorização']}" if pd.notna(q.get("Modalidade maq")) else "",
                            "cupom": str(q["Cupom"]), "caixa": str(q["Caixa"]), "hora": str(q["Hora"])[:5], "forma": str(q["Desc. pagam."])}
                    if st.startswith("PROVÁVEL FORMA ERRADA: VOUCHER"):
                        item.update(para="voucher", aut=str(q["Autorização"]))
                    if pd.notna(q.get("Cupom igual")):
                        item["detalhe"] = f"o cupom vizinho {str(q['Cupom igual']).replace('.0', '')} é idêntico (mesmo caixa, valor e minuto) e casou com a venda da máquina: ou a comanda foi fechada duas vezes, ou este pagamento não entrou"
                    pend.append(item)
            sv = csv_[m]
            if len(sv):
                for _, q in sv[sv["Filial"] == filial].iterrows():
                    pend.append({"etapa": 1, "data": q["Data"].isoformat(), "valor": r2(q["Valor Bruto"]), "ref": f"cupom {q['Cupom']} · {q['Hora PDV']} · {q['Caixa']}", "status": str(q["Status"]),
                                 "detalhe": f"{q['Bandeira']} · terminal {q['Terminal']} · aut. {q['Autorização']} · máquina {q['Hora maq']}", "servico": r2(q["Serviço (R$)"])})
            pend = [q for q in pend if pd.Timestamp(q["data"]).date() <= pdv_ate_f]
            for row in dias:
                pend = aplica_comanda(filial, m, pd.Timestamp(row["data"]).date(), row, pend)
            pend = aplica_viradas(filial, m, dias, pend)
            # recebimentos no banco desta loja e produto
            nome_prod = "Crédito" if m == "credito" else "Débito"
            receb = []
            if len(rec_l):
                for _, q in rec_l[(rec_l["Filial"] == filial) & (rec_l["Produto"] == nome_prod)].sort_values("Pagamento").iterrows():
                    receb.append({"data": q["Pagamento"].isoformat(), "vendas_de": [x.strip() for x in str(q["Vendas de"]).split(",") if x.strip() and x.strip() != "nan"],
                                  "por_dia": {k: r2(v / 100) for k, v in json.loads(q["Por dia"] if isinstance(q.get("Por dia"), str) else "{}").items()},
                                  "qtd": int(q["Vendas (qtd)"]) if pd.notna(q["Vendas (qtd)"]) else 0, "bruto": r2(q["Bruto (R$)"]), "mdr": r2(q["MDR (R$)"]), "liq": r2(q["Líquido previsto (R$)"]),
                                  "antec": r2(q["Antecipação (R$)"]), "aluguel": r2(q.get("Aluguel (R$)", 0) if pd.notna(q.get("Aluguel (R$)", 0)) else 0), "taxa": (float(q["Taxa antecipação (%)"]) if pd.notna(q["Taxa antecipação (%)"]) else None),
                                  "esperado": (r2(q["Esperado na conta (R$)"]) if pd.notna(q["Esperado na conta (R$)"]) else None),
                                  "recebido": (r2(q["Recebido (R$)"]) if pd.notna(q["Recebido (R$)"]) else None),
                                  "delta": r2(q["Δ recebido − esperado (R$)"]) if pd.notna(q["Δ recebido − esperado (R$)"]) else 0.0,
                                  "status": str(q["Status"]), "detalhe": "" if pd.isna(q["Detalhe"]) else str(q["Detalhe"]),
                                  "exato": bool(q["Exato"]) if "Exato" in q and pd.notna(q["Exato"]) else True})
            if len(rec_v):
                for _, q in rec_v[(rec_v["Filial"] == filial) & (rec_v["Produto"] == nome_prod)].iterrows():
                    for row in dias:
                        if row["data"] == q["Venda"].isoformat():
                            row["pago_em"] = str(q["Pago em"]); row["receb_st"] = str(q["Status"]); row["liq_pago"] = r2(q["Líquido (R$)"])
            mods[m] = {"tem_maq": any("maq" in r for r in dias), "tem_banco": any(x["recebido"] is not None for x in receb), "dias": dias, "pendencias": sorted(pend, key=lambda q: q["data"]), "receb": receb}

        # "provável forma errada" só vale se a venda apontada na máquina estiver livre no destino: se ela já casou com
        # outro cupom, a sugestão volta a "sem par" (medido: BIGGS 04 02/10, cupom 85379 apontava um débito que era do 85406)
        for m, mod in mods.items():
            for p in mod["pendencias"]:
                if not str(p.get("status", "")).startswith("PROVÁVEL FORMA ERRADA") or not p.get("aut") or p.get("para") not in mods:
                    continue
                destino = mods[p["para"]]
                dias_dest = [d for d in destino["dias"] if d["data"] in (p.get("data_maq"), p["data"])]
                ocupada = any(str(r.get("a")) == str(p["aut"]) and str(r.get("s", "")).startswith("CONCILIADO") and str(r.get("c", "")).replace(".0", "") != str(p.get("cupom")) for d in dias_dest for r in d.get("lanc", []))
                if ocupada:
                    p["status"] = "SEM PAR NA MAQUININHA"; p["detalhe"] = ""; p.pop("aut", None); p.pop("para", None); p.pop("data_maq", None)
                    for d in mod["dias"]:
                        if d["data"] == p["data"]:
                            for r in d.get("lanc", []):
                                if r.get("c") == p.get("cupom") and str(r.get("s", "")).startswith("PROVÁVEL"):
                                    r["s"] = "SEM PAR NA MAQUININHA"; r.pop("hm", None); r.pop("t", None); r.pop("a", None); r.pop("vm", None); r.pop("dm", None)
        caixa = {}
        for d in pd.date_range(de, ate).date:
            cx = {}
            for cat in ("voucher", "dinheiro", "online", "prazo", "outros"):
                if (filial, d, cat) in cx_pdv.index:
                    x = cx_pdv.loc[(filial, d, cat)]; cx[cat] = {"pdv": r2(x["cent"] / 100), "qtd": int(x["qtd"])}
            if (filial, d) in cx_maq:
                q, c = cx_maq[(filial, d)]; cx.setdefault("voucher", {"pdv": 0.0, "qtd": 0}); cx["voucher"].update(maq=r2(c / 100), maq_qtd=q)
            if cx:
                caixa[d.isoformat()] = cx
        lojas.append({"nome": filial, "marca": marca(filial), "ec": ec_de.get(filial), "aluguel": sorted(aluguel_de.get(filial, []), key=lambda a: a["data"]), "aluguel_outros": aluguel_outros.get(filial, []), "estorno_aluguel": estorno_de.get(filial, []), "mod": mods, "caixa": caixa})

    dados = {"gerado_em": datetime.now(ZoneInfo("America/Sao_Paulo")).strftime("%d/%m/%Y %H:%M"), "de": de.isoformat(), "ate": ate.isoformat(),
             "extrato_ate": extrato_ate.isoformat() if extrato_ate else None, "pdv_ate": pdv_ate.isoformat(), "taxas": taxas, "lojas": lojas,
             "dias_fechados": confere_dias_fechados(lojas, de.isoformat()[:7]), "nao_pagos": nao_pagos(lojas, de, ate), "auditoria_receb": auditoria_receb(de, ate)}
    # Vercel: uma página leve (index.html) + um arquivo de dados por mês (dados/<AAAA-MM>.json) + os cupons e
    # lançamentos de cada loja à parte (dados/<AAAA-MM>/<loja>.json), carregados quando alguém abre um dia.
    # Cópia do Claude (claude.html): tudo embutido numa página só, como antes.
    import re as _re
    slug = lambda x: _re.sub(r"[^A-Za-z0-9_.~:@+-]+", "-", str(x))
    mes = de.isoformat()[:7]
    pasta = RAIZ / "painel" / "dados"; (pasta / mes).mkdir(parents=True, exist_ok=True)
    leve = json.loads(json.dumps(dados, ensure_ascii=False))
    for l in leve["lojas"]:
        lanc = {}
        for m, mod in l["mod"].items():
            lanc[m] = {d["data"]: d.pop("lanc") for d in mod["dias"] if "lanc" in d}
        (pasta / mes / f"{slug(l['nome'])}.json").write_text(json.dumps(lanc, ensure_ascii=False))
    (pasta / f"{mes}.json").write_text(json.dumps(leve, ensure_ascii=False))
    out = grava_shell()
    (RAIZ / "painel/claude.html").write_text(tpl_painel().replace("/*DADOS*/", json.dumps(dados, ensure_ascii=False)))
    print(f"{len(lojas)} lojas · PIX com maquininha: {sum(l['mod']['pix']['tem_maq'] for l in lojas)} · com banco: {sum(l['mod']['pix']['tem_banco'] for l in lojas)} · gravado em {out}")


def tpl_painel() -> str:
    return (RAIZ / "painel/template.html").read_text()


def grava_shell() -> Path:
    """Regrava só a casca do painel (index.html a partir do template) e a lista de meses (dados/meses.json,
    com a marca de mês fechado). Não toca nos dados de nenhum mês. `--so-shell` na linha de comando faz só isso."""
    pasta = RAIZ / "painel" / "dados"
    meses = []
    for f in sorted(pasta.glob("????-??.json")):
        j = json.loads(f.read_text()); mm = f.stem
        meses.append({"mes": mm, "de": j["de"], "ate": j["ate"], "gerado_em": j["gerado_em"], "rotulo": f"{['jan','fev','mar','abr','mai','jun','jul','ago','set','out','nov','dez'][int(mm[5:7])-1]}/{mm[:4]}",
                      **({"fechado": meses_fechados()[mm]} if mm in meses_fechados() else {})})
    (pasta / "meses.json").write_text(json.dumps(meses, ensure_ascii=False))
    out = RAIZ / "painel/index.html"
    out.write_text(tpl_painel().replace("/*DADOS*/", "null"))
    return out


if __name__ == "__main__":
    if "--so-shell" in sys.argv:
        print("gravado em", grava_shell())
    else:
        main()
