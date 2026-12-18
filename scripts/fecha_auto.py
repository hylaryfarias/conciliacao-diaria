"""Fecha como batido (loja, forma, dia) sem fechamento que zerou depois das transferências. Uso: fecha_auto.py <dia> [<dia>...] [--grava]"""
import json, re, sys
from datetime import datetime, timezone
import os
R = os.path.dirname(os.path.dirname(os.path.abspath(__file__))) + "/"
D = json.load(open(R + "painel/dados/2026-12.json"))
J = json.load(open(R + "ajustes/importar.json"))
FE, AJ = J["fechamentos"], J["ajustes"]
slug = lambda s: re.sub(r"[^A-Za-z0-9_.~:@+-]+", "-", s)
NOME = {"pix": "PIX", "credito": "crédito", "debito": "débito"}
dias = [a for a in sys.argv[1:] if a.startswith("2026")]
now = datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")
novos = []
for l in D["lojas"]:
    for m, v in l["mod"].items():
        for d in v["dias"]:
            if d["data"] not in dias: continue
            fk = f"{slug(l['nome'])}_{m}_{d['data']}"
            if fk in FE: continue
            sai = [a for a in AJ.values() if a["loja"] == l["nome"] and a["de"] == m and a["data"] == d["data"]]
            ent = [a for a in AJ.values() if a["loja"] == l["nome"] and a["para"] == m and (a.get("data_maq") or a["data"]) == d["data"]]
            transf = round(sum(a["valor"] for a in ent) - sum(a["valor"] for a in sai), 2)
            pdv = round(d.get("pdv", 0) + transf, 2); maq = round(d.get("maq", 0) or 0, 2)
            cup_out = {(a.get("cupom"), a.get("aut")) for a in sai}; aut_in = {a.get("aut") for a in ent}
            abertos = []
            for p in v["pendencias"]:
                if p["data"] != d["data"] or p["status"].startswith("CONCILIADO"): continue
                if p.get("cupom"):
                    if (p["cupom"], p.get("aut")) in cup_out or any(c == p["cupom"] for c, _ in cup_out): continue
                else:
                    a = re.search(r"aut\. (\S+)", p.get("ref", ""))
                    if a and a.group(1) in aut_in: continue
                abertos.append(p)
            if abertos or abs(maq - pdv) > 0.005 or (abs(d.get("pdv", 0)) < 0.005 and maq < 0.005): continue
            txt = f"Conferido no fechamento de {d['data'][8:]}/{d['data'][5:7]}: PDV e maquininha batem no {NOME[m]}, cupom a cupom. Dia fechado."
            if m == "pix" and (d.get("nao_caiu", 0) or 0) < 0.005 and (d.get("aguarda", 0) or 0) < 0.005 and (d.get("sem_banco", 0) or 0) < 0.005 and d.get("banco") is not None:
                txt = txt[:-1] + " e o banco creditou o valor integral."
            novos.append((fk, {"loja": l["nome"], "mod": m, "data": d["data"], "aberto": 0, "caixa": 0, "pdv": pdv, "pdv_rel": d.get("pdv", 0), "transf": transf,
                               "maq": maq, "delta": 0, "motivo": "bateu", "justificativa": txt, "criado_em": now, "por": None}))
for k, f in novos: print(k, f["pdv_rel"], f["transf"], f["maq"])
print(len(novos))
if "--grava" in sys.argv:
    for k, f in novos: FE[k] = f
    json.dump(J, open(R + "ajustes/importar.json", "w"), ensure_ascii=False, indent=1)
    print("gravado")
