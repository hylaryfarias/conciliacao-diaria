#!/usr/bin/env python3
"""Auditoria venda a venda dos relatórios de pagamentos (recebimentos) da Sicredi × relatórios de vendas.

Mostra toda inconsistência sem esperar alguém perguntar (Financeiro, 17/12/2026: "vc teria que ter me mostrado qualquer
inconsistência"). Olha pagamentos com data ≥ --de e vendas de dia de movimento ≥ --de:

  PAGO SEM VENDA APROVADA      pagamento de venda que não está Aprovada/Autorizada em nenhum export de vendas
                               (ex.: venda que estava Pendente e a Sicredi pagou depois)
  VENDA APROVADA NÃO PAGA      venda aprovada cuja data de pagamento já passou, dentro do período de um relatório de
                               pagamentos da loja, e que não aparece em nenhum pagamento
  CANCELADA SEM DESCONTO       venda paga e depois cancelada no relatório de vendas, sem o desconto do cancelamento
  DESCONTO SEM VENDA PAGA      cancelamento descontado de venda que não aparece paga
  CANCELAMENTO DIFERENTE       desconto do cancelamento com valor diferente da venda paga
  PAGO DUAS VEZES              a mesma venda em dois códigos de pagamento
  VALOR PAGO DIFERENTE         bruto do pagamento diferente do bruto da venda
  PAGO COM ATRASO              liquidação mais de 2 dias úteis depois da data prevista (feriados nacionais fora)
  LANÇAMENTO FORA DO PADRÃO    produto que não é venda, cancelamento ou aluguel (ex.: "CR-Pagamento de Auxílio Social")

Informativo (aba "Canceladas depois de pagas"): vendas pagas e canceladas depois, com o líquido que ficou.

Uso: audita_recebimentos.py "<recebimentos glob>" "<portal detalhado glob>" --de AAAA-MM-DD
Saída: saida/auditoria_recebimentos.xlsx
"""
import argparse
import glob
import re
import sys
from pathlib import Path

import numpy as np
import pandas as pd
from python_calamine import CalamineWorkbook

sys.path.insert(0, str(Path(__file__).parent))
from portal_sicredi import ler_portal  # noqa: E402

RAIZ = Path(__file__).resolve().parent.parent
VENDA = {"Débito", "Crédito a Vista", "Voucher", "Parcelado Lojista"}
ATRASO_DIAS_UTEIS = 2
# feriados nacionais em que a Sicredi não liquida (20/11/2026 caiu numa sexta: venda de 18/11 prevista 19/11 e paga 23/11 é normal)
FERIADOS = ["2026-09-07", "2026-10-12", "2026-11-02", "2026-11-15", "2026-11-20", "2026-12-25", "2027-01-01"]


def lojas_por_ec() -> dict:
    out = {}
    for linha in open(RAIZ / "lojas.csv", encoding="utf-8"):
        p = linha.strip().split(",", 1)
        if len(p) == 2 and p[0].isdigit():
            out[p[0]] = p[1].strip()
    return out


def le_recebimentos(padrao: str) -> pd.DataFrame:
    partes = []
    for f in sorted(glob.glob(padrao)):
        wb = CalamineWorkbook.from_path(f)
        rows = wb.get_sheet_by_name(wb.sheet_names[0]).to_python()
        h = next((i for i, r in enumerate(rows) if "Data de pagamento" in r), None)
        if h is None:
            continue
        topo = " ".join(str(r[0]) for r in rows[:h])
        per = re.search(r"(\d{2}/\d{2}/\d{4}) até (\d{2}/\d{2}/\d{4})", topo)
        em = re.search(r"Emitido em:\s*(\d{2}/\d{2}/\d{4})", topo)
        df = pd.DataFrame(rows[h + 1:], columns=[str(c) for c in rows[h]])
        df = df[df["Data de pagamento"].astype(str).str.match(r"\d{2}/")].copy()
        df["_arq"] = Path(f).name
        df["_de"] = pd.to_datetime(per.group(1), dayfirst=True) if per else pd.NaT
        df["_ate"] = pd.to_datetime(per.group(2), dayfirst=True) if per else pd.NaT
        df["_emit"] = pd.to_datetime(em.group(1), dayfirst=True) if em else pd.NaT
        partes.append(df)
    R = pd.concat(partes, ignore_index=True)
    R["EC"] = R["Número do estabelecimento"].astype(str)
    R["h"] = R["Hora da venda"].astype(str).str.strip()
    R["aut"] = R["Código de autorização"].astype(str).str.strip()
    R["vb"] = pd.to_numeric(R["Valor bruto"], errors="coerce").round(2)
    R["liq"] = pd.to_numeric(R["Valor líquido"], errors="coerce").round(2)
    # na venda cancelada a Sicredi devolve a taxa de antecipação ("Desconto antecipação" negativo), mas o "Valor líquido"
    # da linha não a inclui; no banco o lote cai com ela (README, 14/12)
    ant = pd.to_numeric(R.get("Desconto antecipação", 0), errors="coerce").fillna(0)
    R["liq"] = (R["liq"] - ant.where(ant < 0, 0)).round(2)
    R["dp"] = pd.to_datetime(R["Data de pagamento"], dayfirst=True)
    R["dv"] = pd.to_datetime(R["Data da venda"], dayfirst=True, errors="coerce")
    return R


def le_vendas(padrao: str, desde: pd.Timestamp) -> pd.DataFrame:
    partes = []
    for f in sorted(glob.glob(padrao)):
        m = re.search(r"_(\d{8})-(\d{8})_", f)
        if m and pd.to_datetime(m.group(2), format="%d%m%Y") < desde - pd.Timedelta(days=45):
            continue   # export antigo demais para pagar algo no período
        try:
            P = ler_portal(f)[0]
        except Exception as e:
            print(f"aviso: {f}: {e}", file=sys.stderr)
            continue
        e = re.search(r"(\d{4}-\d{2}-\d{2})\.xlsx$", f)
        P["_emit"] = e.group(1) if e else ""
        P["_arq"] = Path(f).name
        partes.append(P)
    P = pd.concat(partes, ignore_index=True)
    P["EC"] = P["EC"].astype(str)
    P["dcal"] = pd.to_datetime(P["Data calendário"]).dt.strftime("%d/%m/%Y")
    P["h"] = P["Hora da venda"].astype(str).str.strip()
    P["aut"] = P["Cód. de autorização"].astype(str).str.strip()
    P["vbp"] = pd.to_numeric(P["Valor Bruto"], errors="coerce").round(2)
    P["dm"] = pd.to_datetime(P["Data"])
    return P


def main() -> None:
    ap = argparse.ArgumentParser()
    ap.add_argument("recebimentos"); ap.add_argument("portal"); ap.add_argument("--de", required=True)
    a = ap.parse_args()
    de = pd.Timestamp(a.de)
    lojas = lojas_por_ec()

    R0 = le_recebimentos(a.recebimentos)
    R = R0.drop_duplicates(["EC", "Código de pagamento", "Tipo de pagamento", "Data da venda", "h", "aut", "Produto", "vb", "liq"]).copy()
    R["Loja"] = R["EC"].map(lojas)
    P = le_vendas(a.portal, de)
    ult = P.sort_values("_emit").groupby(["EC", "dcal", "h", "aut", "vbp"], dropna=False).tail(1)
    st_ult = {(e, d, h, au): (st, arq) for e, d, h, au, st, arq in zip(ult["EC"], ult["dcal"], ult["h"], ult["aut"], ult["Status"], ult["_arq"])}
    aprovada_alguma = set(zip(*[P.loc[P["Status"].str.upper().isin(["APROVADA", "AUTORIZADA"]), c] for c in ("EC", "dcal", "h", "aut")]))

    achados, info = [], []

    def add(tipo, r, detalhe, valor=None, pago=""):
        achados.append({"Loja": r.get("Loja") or lojas.get(str(r.get("EC")), r.get("EC")), "Tipo": tipo,
                        "Data da venda": r.get("Data da venda") or r.get("dcal"), "Hora": r.get("h"), "Produto": r.get("Produto"),
                        "Bandeira": r.get("Bandeira"), "Valor": valor if valor is not None else r.get("vb"), "Pago em": pago,
                        "Autorização": r.get("aut"), "Terminal": r.get("Número do terminal"), "Detalhe": detalhe})

    no_per = R[R["dp"] >= de]
    # lançamentos fora do padrão
    fora = no_per[~no_per["Produto"].isin(VENDA | {"Cancelamento"}) & ~no_per["Produto"].astype(str).str.contains("Aluguel")]
    for _, r in fora.iterrows():
        add("LANÇAMENTO FORA DO PADRÃO", r, f"{r['Produto']} · {r['Tipo de pagamento']} · líquido R$ {r['liq']:.2f}", pago=r["Data de pagamento"])

    vendas = R[R["Produto"].isin(VENDA | {"Cancelamento"})].copy()
    vendas["k"] = list(zip(vendas["EC"], vendas["Data da venda"], vendas["h"], vendas["aut"]))
    g = vendas.groupby("k")
    pos = vendas[vendas["vb"] > 0]; neg = vendas[vendas["vb"] < 0]
    pos_k = pos.groupby("k").agg(vb=("vb", "sum"), n=("Código de pagamento", "nunique"), liq=("liq", "sum"), dp=("dp", "max"),
                                 pagos=("Data de pagamento", lambda s: ", ".join(sorted(set(s)))), prod=("Produto", "first"))
    neg_k = neg.groupby("k").agg(vb=("vb", "sum"), liq=("liq", "sum"), dp=("dp", "max"), pagos=("Data de pagamento", lambda s: ", ".join(sorted(set(s)))))
    primeira = {k: r for k, r in zip(vendas.drop_duplicates("k")["k"], vendas.drop_duplicates("k").to_dict("records"))}
    neg_d = {k: r for k, r in zip(neg_k.index, neg_k.to_dict("records"))}

    for k, p in zip(pos_k.index, pos_k.to_dict("records")):
        r = dict(primeira[k]); r["vb"] = p["vb"]
        if p["dp"] < de and (k not in neg_d or neg_d[k]["dp"] < de):
            continue
        st, arq = st_ult.get(k, ("ausente", ""))
        if p["prod"] != "Parcelado Lojista" and p["n"] > 1:
            add("PAGO DUAS VEZES", r, f"{int(p['n'])} códigos de pagamento: {p['pagos']}", pago=p["pagos"])
        if k not in aprovada_alguma and k not in neg_d:
            add("PAGO SEM VENDA APROVADA", r, f"no relatório de vendas: {st}{' (' + arq + ')' if arq else ''}; pago líquido R$ {p['liq']:.2f}", pago=p["pagos"])
        if k in neg_d:
            n_ = neg_d[k]
            if abs(p["vb"] + n_["vb"]) > 0.005:
                add("CANCELAMENTO DIFERENTE", r, f"pago R$ {p['vb']:.2f}, cancelamento descontado R$ {-n_['vb']:.2f} em {n_['pagos']}", pago=p["pagos"])
            if abs(p["liq"] + n_["liq"]) > 0.05:
                add("CANCELAMENTO DIFERENTE", r, f"líquido pago R$ {p['liq']:.2f}, descontado R$ {-n_['liq']:.2f} em {n_['pagos']} (ficou R$ {p['liq'] + n_['liq']:.2f})", pago=p["pagos"])
            info.append({"Loja": r.get("Loja"), "Data da venda": k[1], "Hora": k[2], "Produto": r.get("Produto"), "Bandeira": r.get("Bandeira"),
                         "Valor": p["vb"], "Pago em": p["pagos"], "Líquido pago": p["liq"], "Descontado em": n_["pagos"],
                         "Líquido descontado": n_["liq"], "Ficou (R$)": round(p["liq"] + n_["liq"], 2)})
        elif str(st).upper().startswith("CANCEL"):
            add("CANCELADA SEM DESCONTO", r, f"venda cancelada no relatório de vendas ({arq}) e paga sem desconto", pago=p["pagos"])
    pos_set = set(pos_k.index)
    for k, n_ in neg_d.items():
        if n_["dp"] >= de and k not in pos_set:
            r = dict(primeira[k]); r["vb"] = n_["vb"]
            add("DESCONTO SEM VENDA PAGA", r, f"cancelamento descontado em {n_['pagos']} sem a venda paga nos relatórios de pagamentos lidos", pago=n_["pagos"])

    # venda × pagamento: valor e atraso
    U = ult[ult["Status"].str.upper().isin(["APROVADA", "AUTORIZADA"]) & ult["Produto"].isin(["Débito", "Crédito a Vista", "Voucher"])].copy()
    U["prev"] = pd.to_datetime(U["Data prevista pagamento da venda"], dayfirst=True, errors="coerce")
    U["efet"] = pd.to_datetime(U["Data efetiva do pagamento da venda"], dayfirst=True, errors="coerce")
    U["k"] = list(zip(U["EC"], U["dcal"], U["h"], U["aut"]))
    lv = pos[pos["Tipo de pagamento"] == "Liquidação de Venda"].groupby("k").agg(dp=("dp", "min"), vb=("vb", "sum"))
    liq_v = {k: r for k, r in zip(lv.index, lv.to_dict("records"))}
    for _, u in U[(U["dm"] >= de) & U["k"].isin(set(liq_v))].iterrows():
        q = liq_v[u["k"]]
        if abs(q["vb"] - u["vbp"]) > 0.005:
            add("VALOR PAGO DIFERENTE", {**u.to_dict(), "vb": q["vb"]}, f"venda R$ {u['vbp']:.2f}, pago R$ {q['vb']:.2f}")
        if pd.notna(u["prev"]):
            uteis = int(np.busday_count(u["prev"].date(), q["dp"].date(), holidays=FERIADOS))
            if uteis > ATRASO_DIAS_UTEIS:
                add("PAGO COM ATRASO", {**u.to_dict(), "vb": u["vbp"]}, f"previsto {u['prev']:%d/%m}, pago {q['dp']:%d/%m} ({uteis} dias úteis depois)", pago=f"{q['dp']:%d/%m/%Y}")
    # aprovada e não paga: pagamento previsto dentro do período de um relatório de pagamentos da loja, antes da emissão
    per = R0.groupby(["EC", "_de", "_ate", "_emit"]).size().reset_index()
    cob = {ec: list(zip(g_["_de"], g_["_ate"], g_["_emit"])) for ec, g_ in per.groupby("EC")}
    pagos = set(pos_k.index)
    alvo = U[(U["dm"] >= de) & U["efet"].isna() & ~U["k"].isin(pagos)]
    for _, u in alvo.iterrows():
        if pd.isna(u["prev"]):
            continue
        if any(a_ <= u["prev"] <= b_ and u["prev"] < em_ for a_, b_, em_ in cob.get(u["EC"], [])):
            add("VENDA APROVADA NÃO PAGA", {**u.to_dict(), "vb": u["vbp"], "Loja": lojas.get(u["EC"])},
                f"previsto {u['prev']:%d/%m}; não está em nenhum relatório de pagamentos ({u['_arq']})")

    cols = ["Loja", "Tipo", "Data da venda", "Hora", "Produto", "Bandeira", "Valor", "Pago em", "Autorização", "Terminal", "Detalhe"]
    A = pd.DataFrame(achados, columns=cols)
    if len(A):
        A["_d"] = pd.to_datetime(A["Data da venda"], dayfirst=True, errors="coerce")
        A = A.sort_values(["_d", "Loja", "Hora"]).drop(columns="_d")
    I = pd.DataFrame(info)
    destino = RAIZ / "saida" / "auditoria_recebimentos.xlsx"
    with pd.ExcelWriter(destino) as w:
        A.to_excel(w, sheet_name="Inconsistências", index=False)
        I.to_excel(w, sheet_name="Canceladas depois de pagas", index=False)
    ficou = I["Ficou (R$)"].sum() if len(I) else 0
    print(f"{len(A)} inconsistência(s) nos recebimentos desde {de:%d/%m} · {len(I)} venda(s) cancelada(s) depois de paga(s) (ficou R$ {ficou:.2f}) · {destino}")
    for _, r in A.iterrows():
        print(f"  {r['Tipo']} · {r['Loja']} · {r['Data da venda']} {r['Hora']} · R$ {r['Valor']:.2f} · {r['Detalhe']}")


if __name__ == "__main__":
    main()
