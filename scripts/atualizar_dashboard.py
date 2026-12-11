#!/usr/bin/env python3
"""Atualiza os dados do dashboard.html a partir da PLANILHA METAS 2026.

Uso:
    python scripts/atualizar_dashboard.py PLANILHA.xlsx [--data AAAA-MM-DD] [--html dashboard.html]

--data é a data de referência (padrão: hoje em America/Sao_Paulo). Ela define
o mês ativo e qual semana está "em fechamento".

O script só grava o HTML se TODAS as substituições forem encontradas e se as
conferências de consistência passarem. Caso contrário termina com erro e o
dashboard fica como estava.
"""
import argparse
import datetime as dt
import json
import re
import sys
from zoneinfo import ZoneInfo

import openpyxl

ANO = 2026
MESES = ["Janeiro", "Fevereiro", "Março", "Abril", "Maio", "Junho", "Julho",
         "Agosto", "Setembro", "Outubro", "Novembro", "Dezembro"]
ABREV = ["Jan", "Fev", "Mar", "Abr", "Mai", "Jun", "Jul", "Ago", "Set", "Out", "Nov", "Dez"]
# Linhas da aba "METAS 2026" (1 linha por mês) e dos subtotais trimestrais
LINHAS_METAS = [3, 4, 5, 7, 8, 9, 11, 12, 13, 15, 16, 17]
TRIMESTRES = [("T1", "Jan · Fev · Mar", 0), ("T2", "Abr · Mai · Jun", 3),
              ("T3", "Jul · Ago · Set", 6), ("T4", "Out · Nov · Dez", 9)]
TOL = 0.01  # tolerância (US$) nas conferências contra os totais da planilha


class ErroPlanilha(Exception):
    pass


def num(v, onde):
    if v is None or v == "":
        return None
    if isinstance(v, (int, float)):
        return float(v)
    raise ErroPlanilha(f"Valor não numérico em {onde}: {v!r}")


def obrig(v, onde):
    x = num(v, onde)
    if x is None:
        raise ErroPlanilha(f"Célula vazia em {onde}")
    return x


def aba(wb, nome):
    for ws in wb.worksheets:
        if ws.title.strip().lower() == nome.lower():
            return ws
    raise ErroPlanilha(f"Aba '{nome}' não encontrada (abas: {wb.sheetnames})")


def dias_da_semana(label):
    m = re.fullmatch(r"\s*(\d+)\s*a\s*(\d+)\s*", str(label))
    if not m:
        raise ErroPlanilha(f"Rótulo de semana inesperado: {label!r}")
    return int(m.group(1)), int(m.group(2))


def ler_blocos_semanais(ws, ncols):
    """Lê blocos 'Mês' seguido das linhas de semana ('1 a 5', ...)."""
    blocos, atual = {}, None
    for row in ws.iter_rows(min_row=1, max_row=ws.max_row, max_col=ncols):
        a = row[0].value
        if a is None:
            continue
        nome = str(a).strip()
        if nome in MESES:
            atual = nome
            blocos[atual] = {"linha": row, "semanas": []}
        elif atual and re.fullmatch(r"\d+\s*a\s*\d+", nome):
            blocos[atual]["semanas"].append(row)
        else:
            atual = None
    return blocos


def carregar(caminho):
    wb = openpyxl.load_workbook(caminho, data_only=True)
    metas = aba(wb, "METAS 2026")
    acomp = aba(wb, "Acompanhamento")
    sched = aba(wb, "Schedule Semanal")

    meses = []
    for i, r in enumerate(LINHAS_METAS):
        nome = metas.cell(r, 2).value
        if str(nome).strip() != MESES[i]:
            raise ErroPlanilha(f"METAS 2026!B{r} deveria ser {MESES[i]}, está {nome!r}")
        meses.append({
            "name": MESES[i],
            "min": obrig(metas.cell(r, 5).value, f"METAS 2026!E{r}"),
            "bas": obrig(metas.cell(r, 6).value, f"METAS 2026!F{r}"),
            "mas": obrig(metas.cell(r, 7).value, f"METAS 2026!G{r}"),
            "meg": obrig(metas.cell(r, 8).value, f"METAS 2026!H{r}"),
            "r2025": obrig(metas.cell(r, 9).value, f"METAS 2026!I{r}"),
            "r2026": num(metas.cell(r, 10).value, f"METAS 2026!J{r}"),
        })
    total_j20 = num(metas["J20"].value, "METAS 2026!J20")

    sem_acomp = ler_blocos_semanais(acomp, 7)
    sem_sched = ler_blocos_semanais(sched, 16)
    for m in meses:
        b = sem_acomp.get(m["name"])
        if not b or not b["semanas"]:
            continue
        extras = {}
        if m["name"] in sem_sched:
            for row in sem_sched[m["name"]]["semanas"]:
                extras[str(row[0].value).strip()] = row
        semanas = []
        for row in b["semanas"]:
            label = re.sub(r"\s+", " ", str(row[0].value).strip())
            ref = f"Acompanhamento!A{row[0].row}"
            w = {"label": label,
                 "min": obrig(row[1].value, ref.replace("A", "B", 1)),
                 "bas": obrig(row[2].value, ref.replace("A", "C", 1)),
                 "mas": obrig(row[3].value, ref.replace("A", "D", 1)),
                 "meg": obrig(row[4].value, ref.replace("A", "E", 1)),
                 "real": num(row[6].value, ref.replace("A", "G", 1))}
            x = extras.get(label)
            if x is not None:
                w["_projetado"] = num(x[5].value, f"Schedule Semanal!F{x[0].row}")
                w["_ticket"] = num(x[9].value, f"Schedule Semanal!J{x[0].row}")
                w["_deepMas"] = num(x[10].value, f"Schedule Semanal!K{x[0].row}")
                w["_deepMeg"] = num(x[15].value, f"Schedule Semanal!P{x[0].row}")
            semanas.append(w)
        m["weeks"] = semanas
    return meses, total_j20


def lista_semanas(labels):
    if len(labels) == 1:
        return f"semana {labels[0]}"
    return "semanas " + ", ".join(labels[:-1]) + " e " + labels[-1]


def montar(meses, total_j20, hoje):
    if hoje.year < ANO:
        raise ErroPlanilha(f"Data de referência {hoje} anterior a {ANO}")
    ano_encerrado = hoje.year > ANO
    idx_ativo = 11 if ano_encerrado else hoje.month - 1
    ativo = meses[idx_ativo]
    if idx_ativo == 0:
        raise ErroPlanilha("Janeiro ativo: o dashboard pressupõe ao menos um mês fechado")

    # ---- meses ----
    for i, m in enumerate(meses):
        fechado = ano_encerrado or i < idx_ativo
        if i > idx_ativo:
            m["status"] = "futuro"
            m["r2026"] = None
            m["growth"] = None
        elif fechado:
            if m["r2026"] is None:
                raise ErroPlanilha(f"{m['name']} deveria estar fechado mas METAS 2026 coluna J está vazia")
            m["status"] = "fechado"
            m["growth"] = (m["r2026"] / m["r2025"] - 1) * 100
        else:
            m["status"] = "parcial"
            m["growth"] = None
        # conferência: semanas somam o mês
        if "weeks" in m and m["r2026"] is not None:
            soma = sum(w["real"] for w in m["weeks"] if w["real"] is not None)
            if abs(soma - m["r2026"]) > TOL:
                raise ErroPlanilha(f"{m['name']}: soma das semanas ({soma:.2f}) ≠ realizado do mês ({m['r2026']:.2f})")

    if "weeks" not in ativo:
        raise ErroPlanilha(f"{ativo['name']} não tem semanas na aba Acompanhamento")
    if ativo["status"] == "parcial" and ativo["r2026"] is None:
        ativo["r2026"] = 0.0

    # semana em fechamento = a que contém a data de hoje e ainda não tem realizado
    em_fech = None
    if not ano_encerrado:
        for w in ativo["weeks"]:
            d1, d2 = dias_da_semana(w["label"])
            if d1 <= hoje.day <= d2 and w["real"] is None:
                em_fech = w
    fechadas = [w for w in ativo["weeks"] if w["real"] is not None]

    # campos extras das semanas abertas (dados da aba Schedule Semanal)
    for m in meses:
        for w in m.get("weeks", []):
            extras = {k[1:]: w.pop(k) for k in list(w) if k.startswith("_")}
            if m is ativo and w["real"] is None and extras:
                w["deepMas"] = int(extras["deepMas"]) if extras["deepMas"] is not None else None
                w["deepMeg"] = int(extras["deepMeg"]) if extras["deepMeg"] is not None else None
                w["ticket"] = extras["ticket"]
                w["projetado"] = extras["projetado"]

    # ---- trimestres ----
    quarters = []
    for label, nomes, i0 in TRIMESTRES:
        ms = meses[i0:i0 + 3]
        reais = [m["r2026"] for m in ms if m["r2026"] is not None]
        quarters.append({
            "label": label, "months": nomes,
            **{k: sum(m[k] for m in ms) for k in ("min", "bas", "mas", "meg", "r2025")},
            "r2026": sum(reais) if reais else None,
            "allClosed": all(m["status"] == "fechado" for m in ms),
            "anyData": bool(reais),
        })

    # ---- acumulados ----
    fech = [m for m in meses if m["status"] == "fechado"]
    sum_real_closed = sum(m["r2026"] for m in fech)
    sum_2025_closed = sum(m["r2025"] for m in fech)
    acum_total = sum(m["r2026"] for m in meses if m["r2026"] is not None)
    if total_j20 is not None and abs(acum_total - total_j20) > TOL:
        raise ErroPlanilha(f"Total realizado calculado ({acum_total:.2f}) ≠ METAS 2026!J20 ({total_j20:.2f})")
    alvo = {k: sum(m[k] for m in meses) for k in ("min", "bas", "mas", "meg")}
    acum_periodo = sum_real_closed
    meta_prop = {k: sum(m[k] for m in fech) for k in alvo}
    if ativo["status"] == "parcial":
        acum_periodo += sum(w["real"] for w in fechadas)
        for k in meta_prop:
            meta_prop[k] += sum(w[k] for w in fechadas)

    c = {
        "annualTargets": alvo,
        "annual2025": sum(m["r2025"] for m in meses),
        "sumRealClosed": sum_real_closed,
        "sum2025Closed": sum_2025_closed,
        "growthAcum": (sum_real_closed / sum_2025_closed - 1) * 100,
        "acumTotal": acum_total,
        "rem": {k: alvo[k] - acum_total for k in alvo},
        "acumPeriodo": acum_periodo,
        "metaProp": meta_prop,
        "pct": {k: acum_periodo / meta_prop[k] * 100 for k in alvo},
        "gap": {k: acum_periodo - meta_prop[k] for k in alvo},
    }
    return {"meses": meses, "quarters": quarters, "c": c, "ativo": ativo, "idx": idx_ativo,
            "em_fech": em_fech, "fechadas": fechadas, "encerrado": ano_encerrado, "hoje": hoje}


def r(x):
    """Número no formato JS (repr do float do Python)."""
    return json.dumps(x)


def substituicoes(d):
    c, ativo, idx, em, fechadas = d["c"], d["ativo"], d["idx"], d["em_fech"], d["fechadas"]
    hoje = d["hoje"]
    nome, ab = ativo["name"], ABREV[idx]
    ult_fech = idx if d["encerrado"] else idx - 1  # índice do último mês fechado
    jan_a = f"Jan–{ABREV[ult_fech]}"
    lab_fech = [w["label"] for w in fechadas]
    sufixo_mes = f"/{idx + 1:02d}"

    # textos
    if d["encerrado"]:
        legend = "Jan–Dez fechados (dados MaidPad). Ano encerrado."
        nota_total = "Jan – Dez (fechados)"
        nota_and = "Ano de 2026 encerrado — todos os meses fechados no MaidPad"
        lbl_pct = "(até o último mês fechado — Dezembro)"
        nota_pct = "(Jan–Dez, tudo já fechado no MaidPad). A meta é a do ano inteiro."
        badge = "12 de 12"
    else:
        if fechadas and em:
            andamento = f"{lista_semanas(lab_fech)} {'fechada' if len(fechadas) == 1 else 'fechadas'}; {em['label']} em fechamento"
        elif fechadas:
            andamento = f"{lista_semanas(lab_fech)} {'fechada' if len(fechadas) == 1 else 'fechadas'}"
        elif em:
            andamento = f"semana {em['label']} em fechamento; ainda sem semanas lançadas"
        else:
            andamento = "ainda sem semanas lançadas"
        prox = f" {MESES[idx + 1]} ainda sem dados." if idx < 11 else ""
        legend = f"{jan_a} fechados (dados MaidPad). {nome} em andamento ({andamento}).{prox}"
        nota_total = f"Jan – {ABREV[ult_fech]} (fechados)"
        if fechadas:
            nota_total += f" + {ab} {lista_semanas(lab_fech)} ({'fechada' if len(fechadas) == 1 else 'fechadas'})"
        if em:
            nota_and = f"{nome} em andamento — semana ${{semanaEmFechamento.label}} em fechamento, ainda não lançada no MaidPad"
        else:
            nota_and = f"{nome} em andamento — nenhuma semana em fechamento no momento"
        if fechadas:
            lbl_pct = f"(até a última semana fechada — {nome} {lab_fech[-1]})"
            nota_pct = (f"({jan_a} + {nome} {lista_semanas(lab_fech)}, tudo já fechado no MaidPad). "
                        f"As semanas seguintes de {nome} ainda não fecharam e não entram neste comparativo; "
                        f"a meta é proporcional ao mesmo período.")
        else:
            lbl_pct = f"(até o último mês fechado — {MESES[ult_fech]})"
            nota_pct = (f"({jan_a}, tudo já fechado no MaidPad). {nome} ainda não tem semanas fechadas "
                        f"e não entra neste comparativo; a meta é proporcional ao mesmo período.")
        badge = f"{idx} de 12 (+ {ab} em andamento)"

    semana_fech = (f'{{label:"{em["label"]}{sufixo_mes}", valor: {r(em.get("projetado"))}}}'
                   if em else "null")
    em_label = em["label"] if em else ""
    k4 = ("min", "bas", "mas", "meg")
    t, R = c["annualTargets"], c["rem"]
    mp, pc, gp = c["metaProp"], c["pct"], c["gap"]
    Cap = {"min": "Min", "bas": "Bas", "mas": "Mas", "meg": "Meg"}

    return [
        (r"^const months = .*;$", "const months = " + json.dumps(d["meses"], ensure_ascii=False) + ";"),
        (r"^const quarters = .*;$", "const quarters = " + json.dumps(d["quarters"], ensure_ascii=False) + ";"),
        (r"^const annualTargets = .*;$",
         "const annualTargets = {" + ",".join(f"{k}:{r(t[k])}" for k in k4) + "};"),
        (r"^const annual2025 = .*;$", f"const annual2025 = {r(c['annual2025'])};"),
        (r"^const sumRealClosed = .*;$", f"const sumRealClosed = {r(c['sumRealClosed'])};"),
        (r"^const sum2025Closed = .*;$", f"const sum2025Closed = {r(c['sum2025Closed'])};"),
        (r"^const growthAcum = .*;$", f"const growthAcum = {r(c['growthAcum'])};"),
        (r"^const acumTotal = .*;$", f"const acumTotal = {r(c['acumTotal'])};"),
        (r"^const remMin = .*;$", "const " + ", ".join(f"rem{Cap[k]} = {r(R[k])}" for k in k4) + ";"),
        (r"^const acumPeriodo = .*;$", f"const acumPeriodo = {r(c['acumPeriodo'])};"),
        (r"^const metaPropMin = .*;$", "const " + ", ".join(f"metaProp{Cap[k]} = {r(mp[k])}" for k in k4) + ";"),
        (r"^const pctPeriodoMin = .*;$", "const " + ", ".join(f"pctPeriodo{Cap[k]} = {r(pc[k])}" for k in k4) + ";"),
        (r"^const gapPeriodoMin = .*;$", "const " + ", ".join(f"gapPeriodo{Cap[k]} = {r(gp[k])}" for k in k4) + ";"),
        (r"^const semanaEmFechamento = .*;$", f"const semanaEmFechamento = {semana_fech};"),
        (r'^(\s*<div class="legend-note">).*?(Em Jan–Mai a meta é única.*)$', rf"\g<1>{legend} \g<2>"),
        (r'^(\s*<div class="section-title animate a3">Schedule Semanal — <span>).*?(</span></div>)$',
         rf"\g<1>{nome} {ANO}\g<2>"),
        (r'^(\s*<div class="acum-note">)Jan – .*(</div>)$', rf"\g<1>{nota_total}\g<2>"),
        (r'^(\s*<div class="acum-note" style="margin-top:4px;">).*(</div>)$', rf"\g<1>{nota_and}\g<2>"),
        (r'^(\s*<div class="acum-note">\$\{fmt\(sumRealClosed\)\} vs \$\{fmt\(sum2025Closed\)\} — ).*(</div>)$',
         rf"\g<1>Jan a {ABREV[ult_fech]} fechados\g<2>"),
        (r'^(\s*<div class="acum-label" style="margin-bottom:8px;">% vs Meta do Período ).*(</div>)$',
         rf"\g<1>{lbl_pct}\g<2>"),
        (r'^(\s*<div class="acum-note" style="margin-top:8px;">Realizado no período: \$\{fmt\(acumPeriodo\)\} ).*(</div>)$',
         rf"\g<1>{nota_pct}\g<2>"),
        (r'^(\s*<div class="nivel-badge" style="font-size:13px;padding:5px 12px;margin-top:4px;background:var\(--fechado-bg\);color:var\(--fechado\);">).*(</div>)$',
         rf"\g<1>{badge}\g<2>"),
        (r"^// SCHEDULE — mês ativo \(.*\)$", f"// SCHEDULE — mês ativo ({nome})"),
        (r'^const outubro = months\.find\(m=>m\.name===".*"\);$', f'const outubro = months.find(m=>m.name==="{nome}");'),
        (r"^// Semana .* em fechamento.*$",
         (f'// Semana "{em_label}" contém a data de hoje ({hoje:%d/%m}) e ainda está em fechamento (não é definitiva).'
          if em else f"// Nenhuma semana em fechamento em {hoje:%d/%m}.")),
        (r'^(outubro\.weeks\.forEach\(\(w,i\)=>\{ w\.closed = \(w\.real!==null\); w\.emFechamento = \(w\.label===)".*?"( && w\.real===null\); \}\);)$',
         rf'\g<1>"{em_label}"\g<2>'),
    ]


def aplicar(html, subs):
    for padrao, novo in subs:
        rx = re.compile(padrao, re.M)
        achados = rx.findall(html)
        if len(achados) != 1:
            raise ErroPlanilha(f"Padrão encontrado {len(achados)}x no HTML (esperado 1): {padrao[:70]}")
        html = rx.sub(lambda m: m.expand(novo) if "\\g<" in novo else novo, html, count=1)
    return html


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("planilha")
    ap.add_argument("--html", default="dashboard.html")
    ap.add_argument("--data", help="AAAA-MM-DD (padrão: hoje em São Paulo)")
    a = ap.parse_args()
    hoje = (dt.date.fromisoformat(a.data) if a.data
            else dt.datetime.now(ZoneInfo("America/Sao_Paulo")).date())
    try:
        meses, j20 = carregar(a.planilha)
        d = montar(meses, j20, hoje)
        with open(a.html, encoding="utf-8") as f:
            antes = f.read()
        depois = aplicar(antes, substituicoes(d))
    except ErroPlanilha as e:
        print(f"ERRO: {e}\nNada foi alterado.", file=sys.stderr)
        sys.exit(1)
    c = d["c"]
    print(f"Data de referência: {hoje:%d/%m/%Y} | mês ativo: {d['ativo']['name']} | "
          f"semana em fechamento: {d['em_fech']['label'] if d['em_fech'] else '—'}")
    print(f"Total realizado 2026: {c['acumTotal']:,.2f} | crescimento (meses fechados): {c['growthAcum']:.2f}%")
    if depois == antes:
        print("Dashboard já estava atualizado — nada a gravar.")
        return
    with open(a.html, "w", encoding="utf-8") as f:
        f.write(depois)
    print(f"{a.html} atualizado.")


if __name__ == "__main__":
    main()
