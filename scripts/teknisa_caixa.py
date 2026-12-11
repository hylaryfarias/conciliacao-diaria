"""Teknisa Retail · 'Vendas Realizadas Por Caixa' (XLS, uma linha por produto, várias unidades no mesmo arquivo) ->
layout do Relatório de cupons de vendas do Cloudfy. A forma de pagamento vem na coluna 'Recebimento' de toda venda.
Uso: python3 scripts/teknisa_caixa.py <export.xlsx> <saida_dir>
Nomes de unidade -> filial canônica via lojas.csv (chave 'MARCA NN'); o caixa entra no número do cupom (caixa*1e6 + Nr)."""
import re, sys
import pandas as pd
sys.path.insert(0, __file__.rsplit("/", 1)[0])
from teknisa_cupons import forma, VIRADA_H
from pdv_pix import _canonico

def main():
    arq, saida = sys.argv[1:3]
    d = pd.read_excel(arq, header=None).iloc[1:]
    d = d[d[2].notna()]
    rows, seen = [], set()
    for u, cx, v, cli, rc in zip(d[0].astype(str), d[1].astype(str), d[2].astype(str), d[3].astype(str), d[5].astype(str)):
        m = re.search(r"Nr: (\d+) -\s*Data Venda: (\d\d/\d\d/\d{4} \d\d:\d\d:\d\d) - Cupom: ([^-]*)- Mesa/Comanda: ?(\S*)", v)
        if not m: continue
        key = (u, cx, m.group(1))
        if key in seen: continue
        seen.add(key)
        dt = pd.to_datetime(m.group(2), dayfirst=True); mov = (dt - pd.Timedelta(hours=VIRADA_H)).date()
        filial = _canonico(re.sub(r"^\d{4}\s+", "", u).strip()); ncx = int(re.match(r"(\d+)", cx.strip()).group(1)); sigla = "BG" + re.search(r"(\d\d)", filial).group(1) if re.search(r"BIGGS (\d\d)", filial) else filial[:4]
        cliente = re.sub(r"\s+", " ", cli.replace("Cliente/Consumidor:", "").split("Vendedor:")[0]).strip(" /")
        for f_, val in re.findall(r"Recebimento: (.+?) - R\$: ([\d.]+)", rc):
            rows.append({"Filial": filial, "Caixa": f"{ncx:03d} - {sigla} - TEKNISA {ncx:03d}", "Data": mov.strftime("%d/%m/%Y"), "Cupom": ncx * 1_000_000 + int(m.group(1)), "Hora": dt.strftime("%H:%M:%S"),
                         "Itens": 0, "Chave": m.group(3).strip(), "CPF/CNPJ": "", "Nome do cliente": cliente, "Desc. pagam.": forma(f_.strip()), "Nr. parc": 1, "Vl. pagamento": float(val),
                         "Modalidade": "", "Forma Teknisa": f_.strip(), "Fonte": "por_caixa"})
    df = pd.DataFrame(rows)
    for filial, g in df.groupby("Filial"):
        de, ate = pd.to_datetime(g["Data"], dayfirst=True).min(), pd.to_datetime(g["Data"], dayfirst=True).max()
        sig = g["Caixa"].iloc[0].split(" - ")[1].lower()
        out = f"{saida}/pdv_cupons_teknisa_{sig}_caixa_{de:%Y-%m-%d}_a_{ate:%Y-%m-%d}.xlsx"; g.to_excel(out, index=False)
        print(f"{filial}: {g['Cupom'].nunique()} vendas · {len(g)} pagamentos · {de:%d/%m} a {ate:%d/%m} · {out}")

if __name__ == "__main__":
    main()
