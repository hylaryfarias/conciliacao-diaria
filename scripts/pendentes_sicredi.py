#!/usr/bin/env python3
"""Vendas de cartão que a loja deu como pagas e a Sicredi não aprovou (não pagas).

Duas fontes de alerta, por dia de movimento:
  1. relatório detalhado do portal Sicredi: a venda está com Status "Pendente" no export mais novo
     (vem com Produto "Todos os serviços", bandeira n/a, MDR zero e sem data efetiva de pagamento);
  2. relatório da TEF: venda de débito/crédito "Aprovada" na TEF sem venda Aprovada/Autorizada na
     Sicredi de mesmo valor em até 5 minutos, na mesma loja.
Enquanto ficar assim, o dinheiro não cai. O cupom do PDV aparece junto quando existe.

Também lista as vendas que já estiveram Pendente num export e depois viraram Aprovada (informativo:
o motor passa a casar o cupom e um fechamento antigo de falta pode ter ficado desatualizado).

Uso: pendentes_sicredi.py "<pdv glob>" "<portal detalhado glob>" "<tef glob>" --de AAAA-MM-DD --ate AAAA-MM-DD
Saída: saida/pendentes_sicredi.xlsx (abas "Não pagos" e "Aprovada depois").
"""
import argparse
import glob
import re
import sys
from pathlib import Path

import pandas as pd
from python_calamine import CalamineWorkbook

sys.path.insert(0, str(Path(__file__).parent))
from pdv_pix import HORA_VIRADA, ler_pdv  # noqa: E402
from portal_sicredi import ler_portal  # noqa: E402

RAIZ = Path(__file__).resolve().parent.parent
JANELA_TEF_MIN = 5
JANELA_PDV_MIN = 15
FORMAS_CARTAO = {"TEF - DEBITO": "debito", "CARTAO DEBITO": "debito", "TEF - CREDITO": "credito", "CARTAO CREDITO": "credito"}
MOD_TEF = {"débito": "debito", "debito": "debito", "crédito": "credito", "credito": "credito"}
CHAVE = ["EC", "Data calendário", "Hora da venda", "Valor Bruto", "Número do terminal", "Comprovante de venda"]


def lojas_por_ec() -> dict:
    out = {}
    for linha in open(RAIZ / "lojas.csv", encoding="utf-8"):
        p = linha.strip().split(",", 1)
        if len(p) == 2 and p[0].isdigit():
            out[p[0]] = p[1].strip()
    return out


def dia_mov(dt: pd.Series) -> pd.Series:
    return (dt - pd.Timedelta(hours=HORA_VIRADA)).dt.strftime("%Y-%m-%d")


def le_portal(padrao: str) -> pd.DataFrame:
    partes = []
    for f in sorted(glob.glob(padrao)):
        try:
            p = ler_portal(f)[0]
        except Exception as e:  # export antigo sem as colunas do detalhado
            print(f"aviso: {f}: {e}", file=sys.stderr)
            continue
        m = re.search(r"(\d{4}-\d{2}-\d{2})\.xlsx$", f)
        p["_emit"] = m.group(1) if m else ""
        p["_arq"] = Path(f).name
        partes.append(p)
    P = pd.concat(partes, ignore_index=True)
    P["Loja"] = P["EC"].astype(str).map(lojas_por_ec())
    P["dt"] = pd.to_datetime(P["dt"])
    P["mov"] = dia_mov(P["dt"])
    P["cent"] = (pd.to_numeric(P["Valor Bruto"], errors="coerce").fillna(0) * 100).round().astype(int)
    P["st"] = P["Status"].astype(str).str.strip().str.upper()
    return P


def le_tef(padrao: str) -> pd.DataFrame:
    partes = []
    for f in sorted(glob.glob(padrao)):
        wb = CalamineWorkbook.from_path(f)
        for sn in wb.sheet_names:
            rows = wb.get_sheet_by_name(sn).to_python()
            h = next((i for i, r in enumerate(rows) if "Status" in [str(c) for c in r]), None)
            if h is not None:
                partes.append(pd.DataFrame(rows[h + 1:], columns=[str(c) for c in rows[h]]))
    if not partes:
        return pd.DataFrame()
    T = pd.concat(partes, ignore_index=True).drop_duplicates()
    T = T[T["Data"].astype(str).str.match(r"\d{2}/\d{2}/\d{4}")].copy()
    T["dt"] = pd.to_datetime(T["Data"] + " " + T["Hora"].astype(str).str.strip(), dayfirst=True, errors="coerce")
    T["mov"] = dia_mov(T["dt"])
    T["cent"] = (pd.to_numeric(T["Valor"], errors="coerce").fillna(0) * 100).round().astype(int)
    nomes = sorted(set(lojas_por_ec().values()))
    def canon(n: str) -> str:   # TEF usa "BIGGS 08 e 09 - PARANAGUA"; lojas.csv, "BIGGS 08 e 09 - PARANAGUA / STREET"
        n = n.strip().replace("CASARIA", "MAPOLI")   # no cadastro da TEF a MAPOLI aparece como CASARIA
        return n if n in nomes else next((x for x in nomes if x.startswith(n) or n.startswith(x)), n)
    T["Loja"] = T["Loja - Descrição"].astype(str).map(canon)
    T["mod"] = T["Método Pagamento"].astype(str).str.strip().str.lower().map(MOD_TEF)
    return T


def cupom_do_pdv(pdv: pd.DataFrame, loja: str, mov: str, cent: int, dt: pd.Timestamp, mod: str | None) -> str:
    """Cupom de cartão do PDV, mesma loja e dia de movimento, mesmo valor, até 15 min da passada."""
    c = pdv[(pdv["Filial"] == loja) & (pdv["mov"] == mov) & (pdv["cent"] == cent)]
    if mod:
        c = c[c["mod"] == mod]
    c = c[(c["dt"] - dt).abs() <= pd.Timedelta(minutes=JANELA_PDV_MIN)]
    if not len(c):
        return ""
    r = c.iloc[(c["dt"] - dt).abs().argsort().iloc[0]]
    return f"{str(r['Cupom']).replace('.0', '')} ({r['Hora']}, {r['Desc. pagam.']})"


def main() -> None:
    ap = argparse.ArgumentParser()
    ap.add_argument("pdv"); ap.add_argument("portal"); ap.add_argument("tef")
    ap.add_argument("--de", required=True); ap.add_argument("--ate", required=True)
    a = ap.parse_args()

    P = le_portal(a.portal)
    P = P[(P["mov"] >= a.de) & (P["mov"] <= a.ate)]
    ult = P.sort_values("_emit").groupby(CHAVE, dropna=False).tail(1)       # status no export mais novo
    aprov = ult[ult["st"].isin({"APROVADA", "AUTORIZADA"})]

    pdv = ler_pdv(a.pdv).copy()
    pdv["mov"] = pd.to_datetime(pdv["Data"]).dt.strftime("%Y-%m-%d")
    pdv = pdv[(pdv["mov"] >= a.de) & (pdv["mov"] <= a.ate)]
    pdv["mod"] = pdv["Desc. pagam."].astype(str).str.strip().str.upper().map(FORMAS_CARTAO)
    pdv = pdv[pdv["mod"].notna()].copy()
    hora = pd.to_datetime(pdv["Hora"].astype(str).str.slice(0, 5), format="%H:%M", errors="coerce")
    base = pd.to_datetime(pdv["mov"])
    pdv["dt"] = base + pd.to_timedelta(hora.dt.hour, unit="h") + pd.to_timedelta(hora.dt.minute, unit="m")
    pdv.loc[hora.dt.hour < HORA_VIRADA, "dt"] += pd.Timedelta(days=1)

    linhas = []
    # 1. pendente no portal (export mais novo)
    for _, r in ult[ult["st"].str.startswith("PENDENTE")].iterrows():
        mod = "debito" if "DÉB" in str(r["Modalidade"]).upper() else "credito" if "CRÉD" in str(r["Modalidade"]).upper() else None
        cup = cupom_do_pdv(pdv, r["Loja"], r["mov"], r["cent"], r["dt"], mod)
        if not mod and cup:
            mod = "debito" if "DEBITO" in cup else "credito"
        linhas.append({"Loja": r["Loja"], "Dia movimento": r["mov"], "Hora": r["dt"].strftime("%H:%M:%S"), "Forma": mod or "",
                       "Valor": r["cent"] / 100, "Situação": "PENDENTE NA SICREDI · NÃO PAGO",
                       "Detalhe": f"Sicredi: status {r['Status']}, produto {r['Produto']}, bandeira {r['Bandeira']}, pagamento {r['Status do pagamento da venda']}, previsto {r['Data prevista pagamento da venda']}, efetivo {r['Data efetiva do pagamento da venda']}",
                       "Terminal": r["Número do terminal"], "Autorização": r["Cód. de autorização"], "Cartão": r["Número do cartão"],
                       "Cupom": cup, "Fonte": f"portal {r['_arq']}"})
    # 2. aprovada na TEF sem venda aprovada na Sicredi
    T = le_tef(a.tef)
    if len(T):
        T = T[(T["mov"] >= a.de) & (T["mov"] <= a.ate) & (T["Status"].astype(str).str.strip() == "Aprovada") & T["mod"].notna()]
        ja = {(x["Loja"], x["Dia movimento"], round(x["Valor"] * 100)) for x in linhas}
        for _, t in T.iterrows():
            s = aprov[(aprov["Loja"] == t["Loja"]) & (aprov["cent"] == t["cent"]) & ((aprov["dt"] - t["dt"]).abs() <= pd.Timedelta(minutes=JANELA_TEF_MIN))]
            if len(s) or (t["Loja"], t["mov"], t["cent"]) in ja:
                continue
            outro = ult[(ult["Loja"] == t["Loja"]) & (ult["cent"] == t["cent"]) & ((ult["dt"] - t["dt"]).abs() <= pd.Timedelta(minutes=JANELA_TEF_MIN))]
            st = ", ".join(sorted(set(outro["Status"].astype(str)))) or "não está no relatório da Sicredi"
            linhas.append({"Loja": t["Loja"], "Dia movimento": t["mov"], "Hora": t["dt"].strftime("%H:%M:%S"), "Forma": t["mod"],
                           "Valor": t["cent"] / 100, "Situação": "APROVADA NA TEF, NÃO NA SICREDI · NÃO PAGO",
                           "Detalhe": f"TEF: {t['Método Pagamento']} {t['Produto']} aprovada ({t.get('Canal', '')}); Sicredi: {st}",
                           "Terminal": "TEF", "Autorização": "", "Cartão": "",
                           "Cupom": cupom_do_pdv(pdv, t["Loja"], t["mov"], t["cent"], t["dt"], t["mod"]), "Fonte": "relatório TEF"})

    # 3. já esteve pendente e depois foi aprovada (informativo)
    pend_antes = P[P["st"].str.startswith("PENDENTE")].drop_duplicates(CHAVE)
    depois = []
    for _, r in pend_antes.iterrows():
        u = ult[(ult["EC"] == r["EC"]) & (ult["Data calendário"] == r["Data calendário"]) & (ult["Hora da venda"] == r["Hora da venda"]) & (ult["cent"] == r["cent"])]
        if len(u) and u.iloc[0]["st"] in {"APROVADA", "AUTORIZADA"}:
            q = u.iloc[0]
            depois.append({"Loja": r["Loja"], "Dia movimento": r["mov"], "Hora": r["dt"].strftime("%H:%M:%S"), "Valor": r["cent"] / 100,
                           "Pendente em": r["_arq"], "Aprovada em": q["_arq"], "Produto agora": q["Produto"], "Bandeira agora": q["Bandeira"],
                           "Pagamento previsto": q["Data prevista pagamento da venda"], "Pagamento efetivo": q["Data efetiva do pagamento da venda"],
                           "Autorização": q["Cód. de autorização"]})

    cols = ["Loja", "Dia movimento", "Hora", "Forma", "Valor", "Situação", "Detalhe", "Terminal", "Autorização", "Cartão", "Cupom", "Fonte"]
    np_ = pd.DataFrame(linhas, columns=cols).sort_values(["Dia movimento", "Loja", "Hora"])
    ad = pd.DataFrame(depois)
    destino = RAIZ / "saida" / "pendentes_sicredi.xlsx"
    with pd.ExcelWriter(destino) as w:
        np_.to_excel(w, sheet_name="Não pagos", index=False)
        ad.to_excel(w, sheet_name="Aprovada depois", index=False)
    print(f"{len(np_)} venda(s) não paga(s) (R$ {np_['Valor'].sum():.2f}) · {len(ad)} aprovada(s) depois · {destino}")
    for _, r in np_.iterrows():
        print(f"  {r['Loja']} {r['Dia movimento']} {r['Hora']} R$ {r['Valor']:.2f} {r['Situação']} · cupom {r['Cupom'] or '—'}")


if __name__ == "__main__":
    main()
