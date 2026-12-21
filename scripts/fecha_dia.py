"""Fecha (loja, forma, dia) ainda abertos com a justificativa da diferença real.

Uso: python3 scripts/fecha_dia.py <de> <ate> [--grava]

Depois das transferências gravadas em ajustes/importar.json, lista o que sobrou:
- falta: cupom do PDV sem pagamento na máquina;
- sobra: venda da máquina sem cupom no PDV; serviço cobrado na máquina e não baixado no PDV;
- comanda agrupada na mesma forma (o mais perto do real primeiro): 2 ou 3 cupons da mesma forma, lançados em até
  10 min, que somam exatamente uma passada sem par feita de 90 min antes até 30 min depois do primeiro cupom;
- diferença de casamentos dentro da tolerância de R$ 1,00.
Só entra no texto o que compõe a diferença do dia. Não toca em dia já fechado. Se a conta não fechar (resto acima
da tolerância), não fecha e avisa.
"""
import json, os, re, sys
from datetime import datetime, timedelta, timezone
from itertools import combinations

R = os.path.dirname(os.path.dirname(os.path.abspath(__file__))) + "/"
D = json.load(open(R + "painel/dados/2026-12.json"))
J = json.load(open(R + "ajustes/importar.json"))
FE, AJ = J["fechamentos"], J["ajustes"]
slug = lambda s: re.sub(r"[^A-Za-z0-9_.~:@+-]+", "-", s)
NOME = {"pix": "PIX", "credito": "crédito", "debito": "débito"}
FORMA_MAQ = {"pix": "PIX", "credito": "crédito", "debito": "débito"}
de, ate = sys.argv[1], sys.argv[2]
now = datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")
brl = lambda v: f"R$ {v:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
sin = lambda v: ("+" if v >= 0 else "−") + brl(abs(v))
r2 = lambda v: round(v + 0.0, 2)


def quando(data, hora):
    t = datetime.strptime(f"{data} {hora[:5]}", "%Y-%m-%d %H:%M")
    return t + timedelta(days=1) if t.hour < 10 else t


novos, avisos = [], []
for l in D["lojas"]:
    L = json.load(open(R + f"painel/dados/2026-12/{slug(l['nome'])}.json"))
    for m, v in l["mod"].items():
        for d in v["dias"]:
            dia = d["data"]
            if not (de <= dia <= ate): continue
            fk = f"{slug(l['nome'])}_{m}_{dia}"
            if fk in FE or not (d.get("pdv") or d.get("maq")): continue
            sai = [a for a in AJ.values() if a["loja"] == l["nome"] and a["de"] == m and a["data"] == dia]
            ent = [a for a in AJ.values() if a["loja"] == l["nome"] and a["para"] == m and (a.get("data_maq") or a["data"]) == dia]
            transf = r2(sum(a["valor"] for a in ent) - sum(a["valor"] for a in sai))
            pdv = r2((d.get("pdv") or 0) + transf); maq = r2(d.get("maq") or 0); dif = r2(maq - pdv)
            saiu = [(str(a.get("cupom")), round(a["valor"], 2)) for a in sai]
            aut_in = {str(a.get("aut")) for a in ent}
            falta, sobra, serv = [], [], []
            for x in L.get(m, {}).get(dia, []):
                s = str(x.get("s", ""))
                if x.get("c") and (s.startswith("SEM PAR") or s.startswith("PROVÁVEL FORMA ERRADA")):
                    k = (str(x["c"]), round(x["v"], 2))
                    if k in saiu: saiu.remove(k); continue
                    falta.append(x)
                elif s.startswith("MAQUININHA SEM PAR"):
                    if str(x.get("a")) in aut_in: continue
                    sobra.append(x)
            # serviço só conta no dia em que a máquina cobrou (se a cobrança foi no dia anterior, entra como virada)
            cupom_dm = {str(x.get("c")): x.get("dm") for x in L.get(m, {}).get(dia, []) if x.get("c")}
            for p in v["pendencias"]:
                if p["data"] == dia and p["status"].startswith("SERVIÇO NÃO BAIXADO") and (p.get("servico") or 0) > 0 and cupom_dm.get(str(p.get("cupom")), None) in (None, dia):
                    serv.append(p)
            # virada de dia medida nas linhas: cupom deste dia pago na máquina em outro dia (ve) e cupom de outro dia pago na máquina neste dia (vs)
            ve = r2(sum((x.get("vm") or x.get("v") or 0) for x in L.get(m, {}).get(dia, []) if x.get("c") and x.get("dm") and x["dm"] != dia and str(x.get("s", "")).startswith("CONCILIADO")))
            vs = r2(sum((x.get("vm") or x.get("v") or 0) for dd2, xs in L.get(m, {}).items() if dd2 != dia for x in xs if x.get("c") and x.get("dm") == dia and str(x.get("s", "")).startswith("CONCILIADO")))
            # comanda agrupada na mesma forma
            agrup = []
            for mq in sorted(sobra, key=lambda x: -x["v"]):
                if mq not in sobra or not mq.get("hm"): continue
                melhor = None
                for k in (2, 3):
                    for comb in combinations([f for f in falta if f.get("h")], k):
                        if abs(sum(c["v"] for c in comb) - mq["v"]) > 0.005: continue
                        ts = [quando(dia, c["h"]) for c in comb]
                        if max(ts) - min(ts) > timedelta(minutes=10): continue
                        tm = quando(dia, mq["hm"])
                        gap = (min(ts) - tm).total_seconds() / 60
                        if not (-30 <= gap <= 90): continue
                        if melhor is None or abs(gap) < melhor[0]: melhor = (abs(gap), comb)
                    if melhor: break
                if melhor:
                    agrup.append((mq, melhor[1])); sobra.remove(mq)
                    for c in melhor[1]: falta.remove(c)
            sf, ss, sv = r2(sum(x["v"] for x in falta)), r2(sum(x["v"] for x in sobra)), r2(sum(p["servico"] for p in serv))
            # comanda paga em formas diferentes: a parte desta forma não fecha sozinha (ex.: crédito 114,79 no PDV = crédito 64,99 + débito 49,80)
            cmd = {}
            for x in L.get(m, {}).get(dia, []):
                if "COMANDA" in str(x.get("s", "")):
                    k = x.get("cm") or x.get("c")
                    cmd[k] = r2(cmd.get(k, 0) + ((x.get("vm") or x.get("v") or 0) if x.get("a") and not x.get("f") else -(x.get("v") or 0)))
            cup_aj = {str(a.get("cupom")) for a in sai + ent}
            cmd = {k: v2 for k, v2 in cmd.items() if abs(v2) > 0.004 and not any(f"comanda {c} " in str(k) for c in cup_aj)}
            if cmd:   # comanda em formas diferentes sem transferência: correspondência fraca, fica para a revisão
                avisos.append(f"{l['nome']} {NOME[m]} {dia}: comanda paga em formas diferentes sem correspondência forte ({'; '.join(map(str, cmd))}), não fechei"); continue
            cn = r2(sum(cmd.values()))
            tol = r2(dif - (ss + sv - sf) - vs + ve - cn)
            if abs(tol) > 1.0:
                avisos.append(f"{l['nome']} {NOME[m]} {dia}: resto {sin(tol)} acima da tolerância, não fechei"); continue
            partes = []
            if falta:
                itens = ", ".join(f"cupom {x['c']} ({x['h']}, {brl(x['v'])}, {x.get('f', '')})" + (f" [há {re.sub(r'^PROVÁVEL FORMA ERRADA: ', '', x['s'])}, sem correspondência forte]" if str(x['s']).startswith('PROVÁVEL') else "") for x in falta)
                partes.append(f"falta de {brl(sf)}: {itens} sem pagamento correspondente na máquina")
            if sobra or serv:
                itens = [f"{FORMA_MAQ[m]}{' ' + x['b'] if x.get('b') else ''} às {x.get('hm', '?')} ({brl(x['v'])})" for x in sobra]
                desc = (", ".join(itens) + " na máquina sem cupom no PDV") if itens else ""
                if serv:
                    desc += ("; " if desc else "") + ", ".join(f"serviço de {brl(p['servico'])} cobrado na máquina e não baixado no PDV ({p['ref'].split(' · ')[0]})" for p in serv)
                partes.append(f"sobra de {brl(r2(ss + sv))}: {desc}")
            prox = (datetime.strptime(dia, "%Y-%m-%d") + timedelta(days=1)).strftime("%d/%m"); ant = (datetime.strptime(dia, "%Y-%m-%d") - timedelta(days=1)).strftime("%d/%m")
            if vs > 0.004: partes.append(f"virada de dia de {sin(vs)}: pago na máquina neste dia e lançado no PDV em {prox}")
            if ve > 0.004: partes.append(f"virada de dia de {sin(-ve)}: lançado no PDV neste dia e pago na máquina em {ant}")
            for k, v2 in cmd.items():
                partes.append(f"{sin(v2)} de comanda paga em formas diferentes ({re.sub(r'(\d)\.(\d\d)', r'\1,\2', str(k))})")
            extra = []
            if agrup:
                extra.append("Comanda agrupada na mesma forma: " + "; ".join(
                    f"{FORMA_MAQ[m]}{' ' + mq['b'] if mq.get('b') else ''} às {mq['hm']} ({brl(mq['v'])}) paga os cupons " + " e ".join(f"{c['c']} ({c['h']}, {brl(c['v'])})" for c in cs) for mq, cs in agrup) + ".")
            if abs(tol) > 0.004:
                extra.append(f"Diferença de {sin(tol)} em casamentos dentro da tolerância de R$ 1,00.")
            if m == "pix" and (d.get("nao_caiu") or 0) > 0.004:
                extra.append(f"{brl(d['nao_caiu'])} não caiu no banco.")
            dd = f"{dia[8:]}/{dia[5:7]}"
            if not partes:
                motivo = "bateu"
                txt = f"Conferido no fechamento de {dd}: PDV e maquininha batem no {NOME[m]}, cupom a cupom. Dia fechado"
                if m == "pix" and d.get("banco") is not None and max(d.get("nao_caiu") or 0, d.get("aguarda") or 0, d.get("sem_banco") or 0) < 0.005:
                    txt += " e o banco creditou o valor integral"
                txt += "."
            else:
                motivo = "sobra" if dif > 0.004 else "falta" if dif < -0.004 else "outro"
                txt = (f"Dia fechado com {motivo} de {brl(abs(dif))} no {NOME[m]}: " if motivo != "outro" else f"Dia fechado sem diferença no {NOME[m]}: ") + "; ".join(partes) + "."
            if extra: txt += " " + " ".join(extra)
            novos.append((fk, {"loja": l["nome"], "mod": m, "data": dia, "aberto": r2(sf + ss + sv), "caixa": dif, "pdv": pdv, "pdv_rel": r2(d.get("pdv") or 0),
                               "transf": transf, "maq": maq, "delta": dif, "motivo": motivo, "justificativa": txt, "criado_em": now, "por": None}))

for k, f in novos: print(f"{f['loja'][:12]:12} {f['mod']:7} {f['data'][5:]} {f['motivo']:6} {f['delta']:>9.2f} | {f['justificativa'][:260]}")
for a in avisos: print("AVISO", a)
print(len(novos), "fechamentos")
if "--grava" in sys.argv:
    for k, f in novos: FE[k] = f
    json.dump(J, open(R + "ajustes/importar.json", "w"), ensure_ascii=False, indent=1)
    print("gravado")
