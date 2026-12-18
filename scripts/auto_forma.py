"""Transferências automáticas de PROVÁVEL FORMA ERRADA com correspondência forte.
Uso: python3 auto_forma.py [--grava]
Critérios: valor exato; passada livre (não casada com outro cupom); uma passada só para o cupom e um cupom só
para a passada; horário: até 40 min, ou delivery (cupom de madrugada) com passada antes, no mesmo dia de movimento."""
import json, re, sys, glob
from datetime import datetime, timedelta, timezone
import pandas as pd
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from portal_sicredi import ler_portal
from pdv_pix import ler_pdv, VOUCHER_MOD

import os
R = os.path.dirname(os.path.dirname(os.path.abspath(__file__))) + "/"
D = json.load(open(R + "painel/dados/2026-12.json"))
J = json.load(open(R + "ajustes/importar.json"))
FE, AJ = J["fechamentos"], J["ajustes"]
slug = lambda s: re.sub(r"[^A-Za-z0-9_.~:@+-]+", "-", s)
TAB = {"pix": "PIX", "credito": "crédito", "debito": "débito", "voucher": "voucher"}

def real_dt(data, hora):
    t = datetime.strptime(f"{data} {hora}", "%Y-%m-%d %H:%M")
    return t + timedelta(days=1) if t.hour < 10 else t

def mov(t): return (t - timedelta(hours=10)).date().isoformat()

# --- voucher: casa PDV × máquina por loja/dia de movimento, valor exato, mais perto no horário
lojas = pd.read_csv(R + "lojas.csv", dtype=str)
ec2l = dict(zip(lojas.EC, lojas.Filial))
P = pd.concat([ler_portal(f)[0] for f in glob.glob(R + "entrada/portal/*detalhado*.xlsx") if "122026" in f or "-30112026" in f])
P = P.drop_duplicates(subset=["Número do estabelecimento", "dt", "Cód. de autorização", "Valor Bruto", "Status"])
P["dt"] = pd.to_datetime(P["dt"])
P["loja"] = P["EC"].astype(str).map(ec2l)
V = P[P["Modalidade"].isin(VOUCHER_MOD) & P["Status"].isin(["Aprovada", "Autorizada"])].copy()
V["mov"] = (V.dt - pd.Timedelta(hours=10)).dt.date.astype(str)
V["cent"] = (V["Valor Bruto"] * 100).round().astype(int)
pdv = ler_pdv(R + "entrada/pdv_cupons_*.xlsx")
pdv = pdv[pd.to_datetime(pdv.Data) >= "2026-11-30"]
pv = pdv[pdv["Desc. pagam."].astype(str).str.contains("VOUCHER|VALE|ALIMENT|REFEI|TICKET|ALELO|PLUXEE|SODEXO", case=False)].copy()
pv["rdt"] = [real_dt(str(d), h) for d, h in zip(pv.Data, pv.Hora)]
pv["mov"] = [mov(t) for t in pv.rdt]
livre = {}   # (loja, aut) -> True se a passada de voucher não casou com cupom de voucher
for (lj, dm), g in V.groupby(["loja", "mov"]):
    cup = pv[(pv.Filial == lj) & (pv.mov == dm)]
    usados = set()
    for _, v in g.sort_values("dt").iterrows():
        c = cup[(cup.cent == v.cent) & ~cup.index.isin(usados)]
        if len(c):
            k = (pd.to_datetime(c.rdt) - v["dt"]).abs().idxmin(); usados.add(k); livre[(lj, str(v["Cód. de autorização"]))] = False
        else:
            livre[(lj, str(v["Cód. de autorização"]))] = True

# --- candidatos
cands = []
for l in D["lojas"]:
    for m, v in l["mod"].items():
        for p in v["pendencias"]:
            if "FORMA ERRADA" not in p.get("status", ""): continue
            cands.append((l, m, p))
ja = {(a["loja"], a.get("cupom"), a.get("aut")) for a in AJ.values()}
ja_aut = {(a["loja"], a.get("aut")) for a in AJ.values()}
ja_cup = {(a["loja"], a.get("cupom"), a["de"]) for a in AJ.values()}
from collections import Counter
cnt_aut = Counter((l["nome"], p.get("aut")) for l, m, p in cands)
cnt_cup = Counter((l["nome"], p.get("cupom"), m) for l, m, p in cands)
auts_cup = {}
for l, m, p in cands: auts_cup.setdefault((l["nome"], p.get("cupom"), m), set()).add(p.get("aut"))
ok, rej, fechado = [], [], []
for l, m, p in cands:
    nome, aut, cup = l["nome"], p.get("aut"), p.get("cupom")
    if (nome, cup, m) in ja_cup or (nome, aut) in ja_aut: continue
    if slug(nome) + f"_{m}_{p['data']}" in FE and "--reabre" not in sys.argv: fechado.append((l, m, p)); continue
    motivo = None
    st = p["status"]
    mm = re.search(r"em (\d\d)/(\d\d) (\d\d:\d\d)", st)
    ct = real_dt(p["data"], p["hora"])
    if mm: pt = datetime.strptime(f"2026-{mm.group(2)}-{mm.group(1)} {mm.group(3)}", "%Y-%m-%d %H:%M")
    else:
        h = re.search(r"às (\d\d:\d\d)", st).group(1); pt = datetime.combine(ct.date(), datetime.strptime(h, "%H:%M").time())
        if pt - ct > timedelta(hours=12): pt -= timedelta(days=1)
        if ct - pt > timedelta(hours=12): pt += timedelta(days=1)
    gap = abs((ct - pt).total_seconds()) / 60
    deliv = ct.hour < 10
    if not (gap <= 40 or (deliv and pt <= ct and mov(pt) == mov(ct))): motivo = f"horário longe ({gap:.0f} min)"
    elif cnt_aut[(nome, aut)] > 1: motivo = "mesma passada apontada por mais de um cupom"
    elif cnt_cup[(nome, cup, m)] > 1 and len(auts_cup[(nome, cup, m)]) != cnt_cup[(nome, cup, m)]: motivo = "mais de uma passada possível para o cupom"
    elif p["para"] == "voucher":
        if not livre.get((nome, str(aut)), False): motivo = "passada de voucher já casada com cupom de voucher"
    else:
        alvo = [q for q in l["mod"][p["para"]]["pendencias"] if q["status"].startswith("MAQUININHA SEM PAR") and f"aut. {aut}" in q.get("ref", "")]
        if len(alvo) != 1: motivo = "passada não está sem par no destino"
        else:
            p["data_maq"] = alvo[0]["data"]
            rival = [q for q in l["mod"][p["para"]]["pendencias"] if q["status"] == "SEM PAR NA MAQUININHA" and abs(q["valor"] - p["valor"]) < 0.005 and q["data"] == alvo[0]["data"]]
            if rival: motivo = f"cupom de {TAB[p['para']]} com o mesmo valor também sem par ({rival[0].get('cupom')})"
    p["_pt"] = pt; p["_gap"] = gap
    (rej if motivo else ok).append((l, m, p, motivo))

for t, xs in (("OK", ok), ("REJEITADO", rej)):
    print(f"== {t} ({len(xs)})")
    for l, m, p, mo in xs: print(f"  {l['nome'][:12]:12} {p['data'][8:]}/12 {m:7}->{p['para']:7} {p['valor']:>8.2f} cupom {p['cupom']} {p['hora']} | passada {p['_pt']:%d/%m %H:%M} | {mo or ''}")
print(f"== DIAS JÁ FECHADOS ({len(fechado)})")
for l, m, p in fechado:
    print(f"  {l['nome'][:12]:12} {p['data'][8:]}/12 {m:7}->{p['para']:7} {p['valor']:>8.2f} cupom {p['cupom']} {p['hora']} | {p['status'][23:]} | voucher livre={livre.get((l['nome'], str(p.get('aut'))))}")

if "--grava" in sys.argv:
    now = datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")
    for l, m, p, _ in ok:
        quando = f"às {p['_pt']:%H:%M}" if p["_pt"].date() == real_dt(p["data"], p["hora"]).date() else f"em {p['_pt']:%d/%m} {p['_pt']:%H:%M}"
        desc = re.sub(r"^PROVÁVEL FORMA ERRADA: ", "", p["status"]); desc = re.split(r" na máquina", desc)[0]
        term = re.search(r"terminal (\S+)", p.get("detalhe", "")); term = term.group(1) if term else ""
        k = f"{slug(l['nome'])}_{p['data']}_{p['cupom']}_{m}_{p['aut']}"
        AJ[k] = {"loja": l["nome"], "de": m, "para": p["para"], "data": p["data"], "cupom": p["cupom"], "caixa": p.get("caixa"), "hora": p["hora"],
                 "forma": p.get("forma"), "valor": p["valor"],
                 "justificativa": f"Baixa incorreta no PDV: cupom {p['cupom']} lançado como {p.get('forma')} às {p['hora']}, a venda passou na máquina como {desc} {quando}, R$ {p['valor']:.2f}".replace(".", ",") + f", terminal {term} (aut. {p['aut']}). Mesmo valor, sem outro cupom ou pagamento com esse valor em aberto.",
                 "criado_em": now, "por": None, "aut": p["aut"], "data_maq": p.get("data_maq", mov(p["_pt"])), "id": k}
    json.dump(J, open(R + "ajustes/importar.json", "w"), ensure_ascii=False, indent=1)
    print("gravado", len(ok))

if "--checa" in sys.argv:
    for lj, val, dia in [("BIGGS 02 - SANTOS DUMONT", 26.40, "2026-12-11"), ("BIGGS 11 - SANTO AMARO", 55.40, "2026-12-01"), ("BIGGS 11 - SANTO AMARO", 59.89, "2026-12-02"), ("BIGGS 11 - SANTO AMARO", 17.90, "2026-12-13"), ("BIGGS 11 - SANTO AMARO", 24.13, "2026-12-15")]:
        c = int(round(val * 100))
        print("###", lj, val, dia)
        print(V[(V.loja == lj) & (V.cent == c)][["dt", "Modalidade", "Bandeira", "Valor Bruto", "Número do terminal", "Cód. de autorização"]].to_string())
        q = pdv[(pdv.Filial == lj) & (pdv.cent == c)]
        print(q[["Caixa", "Data", "Cupom", "Hora", "Desc. pagam.", "Vl. pagamento"]].to_string())
