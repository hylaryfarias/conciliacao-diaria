"""Até que dia de movimento cada fonte está COMPLETA, loja a loja, pelo CONTEÚDO dos arquivos (não pelo nome nem por ter chegado).

    python3 scripts/completude.py [--mes 2026-12]

PADRÃO do Financeiro (30/12/2026): "tem que estar completo pra vc conseguir analisar. Não é pq eu mandei o relatório que
quer dizer que está completo. Vc que tem que analisar." Dia de movimento D = das 10h de D às 10h de D+1.

Regra por fonte (a fonte só prova que cobriu D se já tem registro DEPOIS de D):
  PDV (Cloudfy e Teknisa)      último dia de movimento com cupom da loja, menos 1
  Vendas da maquininha         último dia de movimento com venda da loja no relatório detalhado, menos 1
  TEF (PIX)                    idem, só para as lojas com PIX pela TEF no mês (BIGGS 03 e 07 deixaram a TEF em novembro)
  Recebimentos Sicredi         último dia de pagamento da loja no relatório, menos 2 (o dia pode estar pela metade, e o
                               débito/crédito antecipado de D é pago em D+1; o prazo de cada loja varia, ex.: MAPOLI)
  Banco (extrato)              último dia de calendário com o extrato INTEIRO, menos 1 (o PIX da madrugada de D e o
                               cartão de D caem em D+1). O último dia do arquivo só conta como inteiro se o PIX da
                               maquininha (portal + TEF) aprovado naquele dia de calendário já está no extrato
                               (Vendas no Pix ≥ 90% dele): um export feito no meio do dia fica abaixo disso (medido:
                               export de 29/12 feito às 11h40 tinha 271 lançamentos do dia; o completo, 942)
O dia completo da loja é o menor entre as fontes; o do painel é o menor entre as lojas.
"""
import glob
import sys
from datetime import timedelta
from pathlib import Path

import pandas as pd

sys.path.insert(0, str(Path(__file__).resolve().parent))
from concilia_pix import carrega_lojas  # noqa: E402
from concilia_pix_banco import _extrato_bruto, chave_loja  # noqa: E402
from pdv_pix import HORA_VIRADA, ler_pdv  # noqa: E402
from portal_sicredi import ler_portais, ler_tef, pix_do_portal  # noqa: E402

RAIZ = Path(__file__).resolve().parent.parent
FONTES = ["pdv", "vendas", "tef", "receb", "banco"]


def _mov(dt: pd.Series) -> pd.Series:
    return (pd.to_datetime(dt) - pd.Timedelta(hours=HORA_VIRADA)).dt.date


def completude(mes: str | None = None) -> pd.DataFrame:
    lojas = carrega_lojas()
    out: dict[str, dict] = {}

    def marca(fil, fonte, dia):
        k = chave_loja(str(fil))
        out.setdefault(k, {"loja": str(fil)})
        out[k][fonte] = max(out[k].get(fonte, dia), dia)

    pdv = ler_pdv(str(RAIZ / "entrada" / "pdv_cupons_*.xlsx"))
    pdv["Data"] = pd.to_datetime(pdv["Data"]).dt.date
    for fil, g in pdv.groupby("Filial"):
        marca(fil, "pdv", g["Data"].max() - timedelta(days=1))

    pix_cal = {}   # (chave da loja, dia de calendário) -> centavos de PIX aprovado na maquininha
    for (fil, _ec), df in ler_portais(sorted(glob.glob(str(RAIZ / "entrada" / "portal" / "*detalhado*.xlsx"))), lojas).items():
        if len(df):
            marca(fil, "vendas", max(_mov(df["dt"])) - timedelta(days=1))
            m = pix_do_portal(df)
            m = m[m["Status"].astype(str).str.upper().isin({"AUTORIZADA", "APROVADA"})]
            for d_, c_ in m.groupby(pd.to_datetime(m["dt"]).dt.date)["cent"].sum().items():
                pix_cal[(chave_loja(str(fil)), d_)] = pix_cal.get((chave_loja(str(fil)), d_), 0) + int(c_)

    tef = ler_tef(str(RAIZ / "entrada" / "pix_tef_*.xlsx"))
    for (fil, d_), g in tef[tef["Status"].astype(str).str.upper() == "APROVADA"].groupby(["Filial", "Data calendário"]):
        pix_cal[(chave_loja(str(fil)), d_)] = pix_cal.get((chave_loja(str(fil)), d_), 0) + int(g["cent"].sum())
    for fil, g in tef.groupby("Filial"):
        ult = max(g["Data"])
        if mes is None or ult.isoformat()[:7] >= mes:   # loja que não usa mais a TEF não trava o mês
            marca(fil, "tef", ult - timedelta(days=1))

    try:
        from concilia_cartao_banco import ler_recebimentos
        rec = ler_recebimentos(sorted(glob.glob(str(RAIZ / "entrada" / "recebimentos" / "recebimentos_*.xlsx"))), lojas)
        for fil, df in rec.get("vendas", {}).items():
            if len(df) and "pago_em" in df.columns:
                marca(fil, "receb", pd.to_datetime(df["pago_em"], dayfirst=True, errors="coerce").max().date() - timedelta(days=2))
    except Exception as e:  # sem recebimentos a fonte fica em branco e o dia não fecha
        print("recebimentos indisponíveis:", e, file=sys.stderr)

    ex = _extrato_bruto(str(RAIZ / "entrada" / "extrato_todas_*.xlsx"))
    ex = ex[ex["Data"].notna()]
    ex["_v"] = (pd.to_numeric(ex["Valor"], errors="coerce").fillna(0) * 100).round()
    for fil, g in ex.groupby("Loja"):
        ult = g["Data"].max()
        pix_ex = g[(g["Data"] == ult) & (g["Categoria"].astype(str) == "Vendas no Pix")]["_v"].sum()
        maq = pix_cal.get((chave_loja(str(fil)), ult))
        inteiro = maq is not None and maq > 0 and pix_ex >= 0.9 * maq   # sem PIX da máquina no dia não dá para provar
        marca(fil, "banco", ult - timedelta(days=1 if inteiro else 2))

    # só as lojas que têm PDV (as do fechamento); TEF é exigida só de quem tem TEF
    t = pd.DataFrame([v for v in out.values() if "pdv" in v])
    for f in FONTES:
        if f not in t.columns:
            t[f] = pd.NaT
    obrig = [f for f in FONTES if f != "tef"]
    def fim(r):
        vals = [r[f] for f in obrig] + ([r["tef"]] if pd.notna(r["tef"]) else [])
        return None if any(pd.isna(v) for v in vals) else min(vals)
    t["completo_ate"] = t.apply(fim, axis=1)
    return t[["loja"] + FONTES + ["completo_ate"]].sort_values("loja").reset_index(drop=True)


if __name__ == "__main__":
    a = sys.argv[1:]
    t = completude(a[a.index("--mes") + 1] if "--mes" in a else None)
    pd.set_option("display.width", 200)
    print(t.to_string(index=False))
    ok = t["completo_ate"].dropna()
    print("\nPainel completo até:", min(ok) if len(ok) == len(t) else "— (loja sem fonte)")
