#!/usr/bin/env python3
"""
gerar_dashboard.py
==================
Script de geração automática do Dashboard Unificado de Pós-Graduações CS.

Uso:
    python scripts/gerar_dashboard.py --semana 15-06

Parâmetros:
    --semana   DD-MM da semana a incluir (ex: 15-06). Se omitido, lê TODAS as semanas.
    --fonte    Caminho para a pasta com os cursos (padrão: detectado automaticamente)
    --saida    Caminho do HTML de saída (padrão: dashboard_unificado.html)

Pré-requisitos:
    pip install openpyxl
"""

import os, sys, json, argparse
from datetime import datetime, date

try:
    import openpyxl
except ImportError:
    print("❌ openpyxl não instalado. Execute: pip install openpyxl")
    sys.exit(1)

# ──────────────────────────────────────────────
# CONFIGURAÇÃO
# ──────────────────────────────────────────────

CURSOS_CONFIG = {
    "Engenharia de Dados": {
        "id": "ed",
        "label": "Engenharia de Dados",
        "cor": "#f97316",
        "pasta": "Engenharia de Dados",
    },
    "Arquitetura Azure": {
        "id": "az",
        "label": "Arquitetura Azure",
        "cor": "#3b82f6",
        "pasta": "Arquitetura Azure",
    },
    "IA Aplicada a Negócios": {
        "id": "ia",
        "label": "IA Aplicada a Negócios",
        "cor": "#a855f7",
        "pasta": "IA Aplicada a Negócios",
    },
    "MBA IA Aplicada ao Direito": {
        "id": "mba",
        "label": "MBA IA Aplicada ao Direito",
        "cor": "#eab308",
        "pasta": "MBA IA Aplicada ao Direito",
    },
}

PASTA_PADRÃO_WINDOWS = r"C:\Users\insti\Desktop\Relatórios Semanais"
PASTA_PADRÃO_LINUX = "/sessions/peaceful-awesome-meitner/mnt/Relatórios Semanais"

def detectar_pasta_fonte():
    for p in [PASTA_PADRÃO_LINUX, PASTA_PADRÃO_WINDOWS]:
        if os.path.isdir(p):
            return p
    return None

# ──────────────────────────────────────────────
# EXTRAÇÃO DE DADOS
# ──────────────────────────────────────────────

def extrair_base_alunos(ws):
    """Extrai status e turma de cada aluno."""
    from datetime import date, datetime
    hoje = date.today()
    status_count = {}
    turmas = {}

    for r in range(2, ws.max_row + 1):
        status = ws.cell(r, 6).value
        turma = ws.cell(r, 12).value
        ultimo_acesso = ws.cell(r, 8).value

        if not status:
            continue

        # Normalizar status
        s = str(status).strip()
        status_count[s] = status_count.get(s, 0) + 1

        # Por turma
        t = str(turma).strip() if turma else "Sem turma"
        if t not in turmas:
            turmas[t] = {}
        turmas[t][s] = turmas[t].get(s, 0) + 1

    # Acesso (dias desde último acesso)
    acesso = {"0-7": 0, "8-14": 0, "15-30": 0, "+30": 0, "nunca": 0}
    for r in range(2, ws.max_row + 1):
        status = ws.cell(r, 6).value
        if not status or str(status).strip() not in ("Ativa", "Pré-confirmada"):
            continue
        ua = ws.cell(r, 8).value
        if ua is None:
            acesso["nunca"] += 1
        else:
            if isinstance(ua, datetime):
                ua = ua.date()
            elif isinstance(ua, (int, float)):
                from datetime import timedelta
                ua = date(1899, 12, 30) + timedelta(days=int(ua))
            diff = (hoje - ua).days
            if diff <= 7:
                acesso["0-7"] += 1
            elif diff <= 14:
                acesso["8-14"] += 1
            elif diff <= 30:
                acesso["15-30"] += 1
            else:
                acesso["+30"] += 1

    return status_count, turmas, acesso


def extrair_desempenho(ws):
    """Extrai sumário de desempenho acadêmico por disciplina/turma (colunas 9-17)."""
    disciplinas = {}
    for r in range(2, ws.max_row + 1):
        disc = ws.cell(r, 9).value
        if not disc:
            continue
        nota = ws.cell(r, 12).value
        consumo = ws.cell(r, 13).value
        nao_real = ws.cell(r, 16).value
        turma = ws.cell(r, 17).value or "Geral"

        key = (str(disc).strip(), str(turma).strip())
        disciplinas[key] = {
            "nota": round(float(nota), 1) if nota else 0,
            "consumo": round(float(consumo) * 100, 1) if consumo else 0,
            "nao_realizadas": round(float(nao_real) * 100, 1) if nao_real else 0,
        }
    return disciplinas


def extrair_csat(ws):
    """Extrai sumário de CSAT por disciplina (colunas 11-15)."""
    csat = {}
    for r in range(2, ws.max_row + 1):
        disc = ws.cell(r, 11).value
        if not disc:
            continue
        vid = ws.cell(r, 12).value
        mat = ws.cell(r, 13).value
        media = ws.cell(r, 14).value
        qtd = ws.cell(r, 15).value
        csat[str(disc).strip()] = {
            "video": round(float(vid), 2) if vid else 0,
            "material": round(float(mat), 2) if mat else 0,
            "media": round(float(media), 2) if media else 0,
            "qtd": int(qtd) if qtd else 0,
        }
    return csat


def extrair_base_alunos_csv(rows):
    """Extrai status, turma e acesso de um CSV (Base de Alunos)."""
    from datetime import date, datetime
    hoje = date.today()
    status_count = {}
    turmas = {}
    acesso = {"0-7": 0, "8-14": 0, "15-30": 0, "+30": 0, "nunca": 0}

    for row in rows[1:]:  # pular cabeçalho
        if len(row) < 8 or not row[5]:
            continue
        s = row[5].strip()
        turma = row[11].strip() if len(row) > 11 and row[11] else "Sem turma"
        ua_str = row[7].strip() if len(row) > 7 else ""

        if not s:
            continue

        status_count[s] = status_count.get(s, 0) + 1

        t = turma if turma else "Sem turma"
        if t not in turmas:
            turmas[t] = {}
        turmas[t][s] = turmas[t].get(s, 0) + 1

        # Acesso — apenas ativos e pré-confirmados
        if s in ("Ativa", "Pré-confirmada"):
            if ua_str:
                try:
                    ua = datetime.strptime(ua_str, "%Y-%m-%d").date()
                    diff = (hoje - ua).days
                    if diff <= 7:
                        acesso["0-7"] += 1
                    elif diff <= 14:
                        acesso["8-14"] += 1
                    elif diff <= 30:
                        acesso["15-30"] += 1
                    else:
                        acesso["+30"] += 1
                except Exception:
                    acesso["nunca"] += 1
            else:
                acesso["nunca"] += 1

    return status_count, turmas, acesso


def processar_csv(caminho):
    """Processa um arquivo .csv (Base de Alunos apenas) e retorna dados estruturados."""
    import csv as csv_mod
    rows = None
    for enc in ["utf-8-sig", "utf-8", "latin-1", "cp1252"]:
        try:
            with open(caminho, encoding=enc) as f:
                rows = list(csv_mod.reader(f, delimiter=";"))
            break
        except Exception:
            continue
    if rows is None:
        raise ValueError(f"Não foi possível ler o CSV: {caminho}")

    sc, turmas, acesso = extrair_base_alunos_csv(rows)
    resultado = {}
    resultado["status"] = {
        "ativa": sc.get("Ativa", 0),
        "pre": sc.get("Pré-confirmada", 0),
        "concluida": sc.get("Concluída", 0),
        "cancelada": sc.get("Cancelada", 0),
        "indeferida": sc.get("Indeferida", 0),
        "formando": sc.get("Formando", 0),
    }
    resultado["status"]["total"] = sum(resultado["status"].values())
    resultado["turmas"] = {}
    for t, sc_t in turmas.items():
        resultado["turmas"][t] = {
            "ativa": sc_t.get("Ativa", 0),
            "pre": sc_t.get("Pré-confirmada", 0),
            "cancelada": sc_t.get("Cancelada", 0),
            "total": sum(sc_t.values()),
        }
    resultado["acesso"] = acesso
    # CSV não tem Desempenho nem CSAT
    resultado["desempenho"] = {}
    resultado["csat"] = {}
    return resultado


def processar_planilha(caminho):
    """Processa uma planilha .xlsx e retorna os dados estruturados."""
    wb = openpyxl.load_workbook(caminho, data_only=True)

    resultado = {}

    if "Base de Alunos" in wb.sheetnames:
        sc, turmas, acesso = extrair_base_alunos(wb["Base de Alunos"])
        resultado["status"] = {
            "ativa": sc.get("Ativa", 0),
            "pre": sc.get("Pré-confirmada", 0),
            "concluida": sc.get("Concluída", 0),
            "cancelada": sc.get("Cancelada", 0),
            "indeferida": sc.get("Indeferida", 0),
            "formando": sc.get("Formando", 0),
        }
        resultado["status"]["total"] = sum(resultado["status"].values())
        resultado["turmas"] = {}
        for t, sc_t in turmas.items():
            resultado["turmas"][t] = {
                "ativa": sc_t.get("Ativa", 0),
                "pre": sc_t.get("Pré-confirmada", 0),
                "cancelada": sc_t.get("Cancelada", 0),
                "total": sum(sc_t.values()),
            }
        resultado["acesso"] = acesso

    if "Desempenho Acadêmico" in wb.sheetnames:
        resultado["desempenho"] = {}
        raw = extrair_desempenho(wb["Desempenho Acadêmico"])
        for (disc, turma), vals in raw.items():
            if disc not in resultado["desempenho"]:
                resultado["desempenho"][disc] = {}
            resultado["desempenho"][disc][turma] = vals

    if "Client CSAT" in wb.sheetnames:
        resultado["csat"] = extrair_csat(wb["Client CSAT"])

    return resultado


def coletar_dados(pasta_fonte, semanas_filtro=None, max_semanas=None):
    """
    Coleta dados de todos os cursos e semanas.
    Suporta .xlsx e .csv.
    max_semanas: se definido, mantém apenas as N semanas mais recentes.
    Retorna dict: { curso_id: { semana_dd-mm: {...} } }
    """
    dados = {}
    semanas_disponiveis = set()

    for nome_curso, cfg in CURSOS_CONFIG.items():
        pasta_curso = os.path.join(pasta_fonte, cfg["pasta"])
        if not os.path.isdir(pasta_curso):
            print(f"  ⚠️  Pasta não encontrada: {pasta_curso}")
            continue

        dados[cfg["id"]] = {}

        for arquivo in sorted(os.listdir(pasta_curso)):
            ext = None
            if arquivo.startswith("Semana_") and arquivo.endswith(".xlsx"):
                ext = ".xlsx"
                semana = arquivo.replace("Semana_", "").replace(".xlsx", "")
            elif arquivo.startswith("Semana_") and arquivo.endswith(".csv"):
                ext = ".csv"
                semana = arquivo.replace("Semana_", "").replace(".csv", "")
            else:
                continue

            if semanas_filtro and semana not in semanas_filtro:
                continue

            caminho = os.path.join(pasta_curso, arquivo)
            print(f"  📂 {cfg['id']} / {semana} → lendo ({ext})...")
            try:
                if ext == ".csv":
                    dados[cfg["id"]][semana] = processar_csv(caminho)
                else:
                    dados[cfg["id"]][semana] = processar_planilha(caminho)
                semanas_disponiveis.add(semana)
            except Exception as e:
                print(f"    ❌ Erro: {e}")

    # Ordenar semanas cronologicamente (DD-MM → MM-DD para sort)
    def sort_key(s):
        try:
            d, m = s.split("-")
            return (int(m), int(d))
        except Exception:
            return (0, 0)

    semanas_ord = sorted(semanas_disponiveis, key=sort_key)

    # Manter apenas as N mais recentes
    if max_semanas and len(semanas_ord) > max_semanas:
        semanas_ord = semanas_ord[-max_semanas:]
        # Remover semanas antigas dos dados
        for cid in dados:
            for s in list(dados[cid].keys()):
                if s not in semanas_ord:
                    del dados[cid][s]

    return dados, semanas_ord


# ──────────────────────────────────────────────
# GERAÇÃO DO HTML
# ──────────────────────────────────────────────

def gerar_html(dados, semanas, data_geracao):
    """Gera o HTML completo do dashboard."""

    # Serializar dados como JS
    dados_js = json.dumps(dados, ensure_ascii=False, indent=2)
    semanas_js = json.dumps(semanas)
    semana_padrao = semanas[-1] if semanas else ""

    # Calcular totais gerais (última semana)
    def total_geral(campo, semana):
        total = 0
        for c in ["ed", "az", "ia", "mba"]:
            if c in dados and semana in dados[c]:
                s = dados[c][semana].get("status", {})
                total += s.get(campo, 0)
        return total

    ul_s = semana_padrao
    t_ativa = total_geral("ativa", ul_s)
    t_pre = total_geral("pre", ul_s)
    t_cancelada = total_geral("cancelada", ul_s)
    t_total = total_geral("total", ul_s)

    html = f"""<!DOCTYPE html>
<html lang="pt-BR">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>Dashboard CS — Pós-Graduações</title>
<script src="https://cdnjs.cloudflare.com/ajax/libs/Chart.js/4.4.1/chart.umd.min.js"></script>
<style>
*{{box-sizing:border-box;margin:0;padding:0}}
body{{background:#0d0f14;color:#e2e8f0;font-family:'Segoe UI',sans-serif;min-height:100vh}}
.hdr{{background:linear-gradient(135deg,#1a1d27 0%,#0d0f14 100%);border-bottom:1px solid #2d3748;padding:18px 28px;display:flex;align-items:center;justify-content:space-between;flex-wrap:wrap;gap:12px}}
.hdr h1{{font-size:1.25rem;font-weight:700;color:#f8fafc}}
.hdr .meta{{font-size:.75rem;color:#718096}}
.nav{{background:#13151f;border-bottom:1px solid #2d3748;padding:0 28px;display:flex;gap:4px;overflow-x:auto}}
.nav-btn{{background:none;border:none;color:#718096;padding:14px 18px;cursor:pointer;font-size:.85rem;font-weight:500;border-bottom:2px solid transparent;white-space:nowrap;transition:all .2s}}
.nav-btn.active,.nav-btn:hover{{color:#f8fafc;border-bottom-color:var(--cor,#6366f1)}}
.sem-bar{{background:#0d0f14;padding:12px 28px;display:flex;gap:8px;flex-wrap:wrap;border-bottom:1px solid #1e2433}}
.sem-pill{{background:#1a1d27;border:1px solid #2d3748;color:#94a3b8;padding:6px 14px;border-radius:20px;cursor:pointer;font-size:.78rem;font-weight:500;transition:all .2s}}
.sem-pill.active{{background:var(--cor,#6366f1);border-color:var(--cor,#6366f1);color:#fff}}
.content{{padding:24px 28px;max-width:1600px;margin:0 auto}}
.kpi-grid{{display:grid;grid-template-columns:repeat(auto-fit,minmax(200px,1fr));gap:16px;margin-bottom:24px}}
.kpi{{background:#13151f;border:1px solid #2d3748;border-radius:12px;padding:20px;position:relative;overflow:hidden}}
.kpi::before{{content:'';position:absolute;top:0;left:0;right:0;height:3px;background:var(--k-cor,#6366f1)}}
.kpi .label{{font-size:.72rem;color:#718096;text-transform:uppercase;letter-spacing:.05em;margin-bottom:8px}}
.kpi .val{{font-size:2rem;font-weight:700;color:#f8fafc;line-height:1}}
.kpi .delta{{font-size:.75rem;margin-top:6px}}
.kpi .delta.pos{{color:#10b981}}.kpi .delta.neg{{color:#ef4444}}.kpi .delta.neu{{color:#718096}}
.ok-c{{--k-cor:#10b981}}.warn-c{{--k-cor:#f59e0b}}.alert-c{{--k-cor:#ef4444}}.info-c{{--k-cor:#3b82f6}}
.charts-grid{{display:grid;grid-template-columns:repeat(auto-fit,minmax(380px,1fr));gap:20px;margin-bottom:24px}}
.card{{background:#13151f;border:1px solid #2d3748;border-radius:12px;padding:20px}}
.card h3{{font-size:.85rem;font-weight:600;color:#94a3b8;margin-bottom:16px;text-transform:uppercase;letter-spacing:.05em}}
.status-bar{{display:flex;height:8px;border-radius:4px;overflow:hidden;gap:2px;margin:12px 0}}
.sb-seg{{height:100%;border-radius:2px;transition:width .4s}}
.sb-legend{{display:flex;flex-wrap:wrap;gap:8px;margin-top:8px}}
.sb-item{{display:flex;align-items:center;gap:5px;font-size:.72rem;color:#94a3b8}}
.sb-dot{{width:8px;height:8px;border-radius:50%;flex-shrink:0}}
.turma-grid{{display:grid;grid-template-columns:repeat(auto-fit,minmax(220px,1fr));gap:12px;margin-bottom:20px}}
.turma-card{{background:#0d0f14;border:1px solid #2d3748;border-radius:8px;padding:14px}}
.turma-card h4{{font-size:.78rem;font-weight:600;color:#94a3b8;margin-bottom:10px}}
.turma-kpi{{display:flex;justify-content:space-between;align-items:center;margin-bottom:6px}}
.turma-kpi span:first-child{{font-size:.72rem;color:#718096}}
.turma-kpi span:last-child{{font-size:.85rem;font-weight:600;color:#f8fafc}}
.insights{{background:#13151f;border:1px solid #2d3748;border-radius:12px;padding:20px;margin-bottom:20px}}
.insights h3{{font-size:.85rem;font-weight:600;color:#94a3b8;margin-bottom:14px;text-transform:uppercase;letter-spacing:.05em}}
.insight-item{{display:flex;gap:10px;align-items:flex-start;margin-bottom:10px;padding:10px;background:#0d0f14;border-radius:8px;border-left:3px solid var(--i-cor,#6366f1)}}
.insight-item .ico{{font-size:1rem;flex-shrink:0;margin-top:1px}}
.insight-item p{{font-size:.8rem;color:#cbd5e1;line-height:1.5}}
.insight-item p strong{{color:#f8fafc}}
.disc-table{{width:100%;border-collapse:collapse;font-size:.78rem}}
.disc-table th{{background:#0d0f14;color:#718096;font-weight:600;padding:8px 10px;text-align:left;border-bottom:1px solid #2d3748}}
.disc-table td{{padding:8px 10px;border-bottom:1px solid #1e2433;color:#cbd5e1}}
.disc-table tr:hover td{{background:#1a1d27}}
.badge{{display:inline-flex;align-items:center;padding:2px 8px;border-radius:10px;font-size:.7rem;font-weight:600}}
.badge-ok{{background:rgba(16,185,129,.15);color:#10b981}}
.badge-warn{{background:rgba(245,158,11,.15);color:#f59e0b}}
.badge-alert{{background:rgba(239,68,68,.15);color:#ef4444}}
.hidden{{display:none}}
canvas{{max-height:260px}}
@media(max-width:768px){{
  .hdr{{padding:14px 16px}}.content{{padding:16px}}.sem-bar{{padding:10px 16px}}
  .kpi-grid{{grid-template-columns:repeat(2,1fr)}}.charts-grid{{grid-template-columns:1fr}}
}}
</style>
</head>
<body>

<div class="hdr">
  <div>
    <h1>📊 Dashboard Unificado — Pós-Graduações CS</h1>
    <div class="meta">Gerado em {data_geracao} &nbsp;|&nbsp; Semanas disponíveis: {', '.join(semanas)}</div>
  </div>
  <div class="meta" style="text-align:right">Atendimento ao Aluno &nbsp;|&nbsp; Customer Success</div>
</div>

<div class="nav" id="nav">
  <button class="nav-btn active" onclick="setCurso('geral')" data-c="geral" style="--cor:#6366f1">Visão Geral</button>
  <button class="nav-btn" onclick="setCurso('ed')" data-c="ed" style="--cor:#f97316">Engenharia de Dados</button>
  <button class="nav-btn" onclick="setCurso('az')" data-c="az" style="--cor:#3b82f6">Arquitetura Azure</button>
  <button class="nav-btn" onclick="setCurso('ia')" data-c="ia" style="--cor:#a855f7">IA Aplicada a Negócios</button>
  <button class="nav-btn" onclick="setCurso('mba')" data-c="mba" style="--cor:#eab308">MBA IA Aplicada ao Direito</button>
</div>

<div class="sem-bar" id="semBar"></div>
<div class="content" id="content"></div>

<script>
const D = {dados_js};
const SEMANAS = {semanas_js};
const CURSOS = {{
  ed:  {{label:"Engenharia de Dados",       cor:"#f97316"}},
  az:  {{label:"Arquitetura Azure",          cor:"#3b82f6"}},
  ia:  {{label:"IA Aplicada a Negócios",     cor:"#a855f7"}},
  mba: {{label:"MBA IA Aplicada ao Direito", cor:"#eab308"}},
}};

let ST = {{c:"geral", s:SEMANAS[SEMANAS.length-1]||"", t:"Todas"}};
let charts = [];

function setCurso(c){{
  ST.c = c; ST.t = "Todas";
  document.querySelectorAll('.nav-btn').forEach(b => b.classList.toggle('active', b.dataset.c===c));
  render();
}}

function setSemana(s){{
  ST.s = s;
  document.querySelectorAll('.sem-pill').forEach(p => p.classList.toggle('active', p.dataset.s===s));
  render();
}}

function destroyCharts(){{
  charts.forEach(ch => ch.destroy());
  charts = [];
}}

function pct(v,t){{ return t>0 ? (v/t*100).toFixed(1)+'%' : '—'; }}

function delta(atual, ant){{
  if(ant===undefined||ant===null) return '';
  const d = atual - ant;
  const cls = d>0?'pos':d<0?'neg':'neu';
  const sym = d>0?'▲':d<0?'▼':'→';
  return `<span class="delta ${{cls}}">${{sym}} ${{Math.abs(d)}} vs semana anterior</span>`;
}}

function getSemAnterior(){{
  const idx = SEMANAS.indexOf(ST.s);
  return idx > 0 ? SEMANAS[idx-1] : null;
}}

function statusBar(s, cor){{
  const total = s.total||1;
  const segs = [
    {{v:s.ativa,   c:'#10b981', l:'Ativa'}},
    {{v:s.pre,     c:'#f59e0b', l:'Pré-conf.'}},
    {{v:s.concluida,c:'#3b82f6',l:'Concluída'}},
    {{v:s.cancelada,c:'#ef4444',l:'Cancelada'}},
    {{v:s.indeferida,c:'#6b7280',l:'Indeferida'}},
    {{v:s.formando, c:cor||'#8b5cf6',l:'Formando'}},
  ].filter(x=>x.v>0);
  const bars = segs.map(x=>`<div class="sb-seg" style="width:${{(x.v/total*100).toFixed(1)}}%;background:${{x.c}}"></div>`).join('');
  const legend = segs.map(x=>`<div class="sb-item"><div class="sb-dot" style="background:${{x.c}}"></div>${{x.l}}: <strong style="color:#e2e8f0;margin-left:2px">${{x.v}}</strong></div>`).join('');
  return `<div class="status-bar">${{bars}}</div><div class="sb-legend">${{legend}}</div>`;
}}

function kpiCard(label, val, cls, deltaHtml, extra){{
  return `<div class="kpi ${{cls}}">
    <div class="label">${{label}}</div>
    <div class="val">${{val}}</div>
    ${{deltaHtml||''}}
    ${{extra||''}}
  </div>`;
}}

function renderGeral(){{
  const s = ST.s;
  const prev = getSemAnterior();
  const el = document.getElementById('content');

  let ativa=0,pre=0,canc=0,total=0;
  let p_ativa=0,p_pre=0,p_canc=0;
  const ids = ['ed','az','ia','mba'];

  ids.forEach(c=>{{
    if(!D[c]||!D[c][s]) return;
    const st = D[c][s].status||{{}};
    ativa+=st.ativa||0; pre+=st.pre||0; canc+=st.cancelada||0; total+=st.total||0;
    if(prev&&D[c][prev]){{
      const ps=D[c][prev].status||{{}};
      p_ativa+=ps.ativa||0; p_pre+=ps.pre||0; p_canc+=ps.cancelada||0;
    }}
  }});

  const statusGeral = {{ativa,pre,cancelada:canc,concluida:0,indeferida:0,formando:0,total}};

  let cursosCards = ids.map(c=>{{
    const cfg = CURSOS[c];
    if(!D[c]||!D[c][s]) return '';
    const st = D[c][s].status||{{}};
    const tx_canc = st.total>0?(st.cancelada/st.total*100).toFixed(1):0;
    return `<div class="card" style="border-top:3px solid ${{cfg.cor}};cursor:pointer" onclick="setCurso('${{c}}')">
      <h3 style="color:${{cfg.cor}}">${{cfg.label}}</h3>
      <div class="turma-kpi"><span>Ativas</span><span style="color:#10b981">${{st.ativa||0}}</span></div>
      <div class="turma-kpi"><span>Pré-confirmadas</span><span style="color:#f59e0b">${{st.pre||0}}</span></div>
      <div class="turma-kpi"><span>Canceladas</span><span style="color:#ef4444">${{st.cancelada||0}}</span></div>
      <div class="turma-kpi"><span>Total</span><span>${{st.total||0}}</span></div>
      <div class="turma-kpi"><span>Taxa cancelamento</span><span class="${{parseFloat(tx_canc)>5?'badge badge-alert':'badge badge-ok'}}">${{tx_canc}}%</span></div>
    </div>`;
  }}).join('');

  // CSAT médio geral
  let csat_vals = [], csat_count = 0;
  ids.forEach(c=>{{
    if(!D[c]||!D[c][s]||!D[c][s].csat) return;
    Object.values(D[c][s].csat).forEach(v=>{{
      if(v.media>0){{ csat_vals.push(v.media * v.qtd); csat_count+=v.qtd; }}
    }});
  }});
  let csat_med = csat_count>0 ? (csat_vals.reduce((a,b)=>a+b,0)/csat_count).toFixed(2) : null;
  if(!csat_med && prev){{
    let pv=[], pc=0;
    ids.forEach(c=>{{
      if(!D[c]||!D[c][prev]||!D[c][prev].csat) return;
      Object.values(D[c][prev].csat).forEach(v=>{{ if(v.media>0){{pv.push(v.media*v.qtd);pc+=v.qtd;}} }});
    }});
    csat_med = pc>0?(pv.reduce((a,b)=>a+b,0)/pc).toFixed(2)+' (ref. '+prev+')':'—';
  }} else if(!csat_med) {{
    csat_med = '—';
  }}

  el.innerHTML = `
    <div class="kpi-grid">
      ${{kpiCard('Total de Alunos',total,'info-c',prev?delta(total,ids.reduce((a,c)=>{{if(D[c]&&D[c][prev])a+=D[c][prev].status?.total||0;return a}},0)):null)}}
      ${{kpiCard('Matrículas Ativas',ativa,'ok-c',prev?delta(ativa,p_ativa):null)}}
      ${{kpiCard('Pré-Confirmadas',pre,'warn-c',prev?delta(pre,p_pre):null)}}
      ${{kpiCard('Cancelamentos',canc,'alert-c',prev?delta(canc,p_canc):null)}}
      ${{kpiCard('CSAT Médio Geral',csat_med,'info-c','')}}
      ${{kpiCard('Taxa de Cancelamento',total>0?(canc/total*100).toFixed(1)+'%':'—','alert-c','')}}
    </div>
    <div class="card" style="margin-bottom:20px">
      <h3>Distribuição de Status — Consolidado</h3>
      ${{statusBar(statusGeral,'#6366f1')}}
    </div>
    <div class="charts-grid">
      ${{cursosCards}}
    </div>
    <div class="insights" id="insights-geral">
      <h3>💡 Insights Estratégicos — Visão Consolidada</h3>
      ${{insightsGeral(ids,s,prev)}}
    </div>
  `;
}}

function scoresSaude(ids,s){{
  const scores = {{}};
  ids.forEach(c=>{{
    if(!D[c]||!D[c][s]) return;
    const st = D[c][s].status||{{}};
    const ac = D[c][s].acesso||{{}};
    const csat_vals = Object.values(D[c][s].csat||{{}}).filter(v=>v.media>0);
    let score = 10;
    const tx = st.total>0?st.cancelada/st.total*100:0;
    score -= Math.min(4, tx/5*2);
    const pct_pre = st.total>0?st.pre/st.total*100:0;
    if(pct_pre>30) score -= 1.5;
    else if(pct_pre>20) score -= 1;
    const ac_total = Object.values(ac).reduce((a,b)=>a+b,0);
    const pct_nunca = ac_total>0?(ac['nunca']||0)/ac_total*100:0;
    const pct_30 = ac_total>0?(ac['+30']||0)/ac_total*100:0;
    if(pct_nunca>30) score -= 2;
    else if(pct_nunca>15) score -= 1;
    if(pct_30>50) score -= 2;
    else if(pct_30>35) score -= 1;
    if(csat_vals.length>0){{
      const med = csat_vals.reduce((a,v)=>a+v.media,0)/csat_vals.length;
      if(med<3.5) score -= 2;
      else if(med<4.0) score -= 1;
    }}
    scores[c] = Math.max(0, Math.round(score*10)/10);
  }});
  return scores;
}}

function insightsGeral(ids,s,prev){{
  const items = [];
  let scores = scoresSaude(ids,s);
  let max_canc_pct=0, curso_risco='', curso_risco_lbl='';
  let total_canc=0, total_all=0, total_pre=0, total_ativa=0;
  let total_nunca=0, total_30=0, total_ac_base=0;
  let p_total_ativa=0, p_total_canc=0, p_total_pre=0;

  ids.forEach(c=>{{
    if(!D[c]||!D[c][s]) return;
    const st = D[c][s].status||{{}};
    const ac = D[c][s].acesso||{{}};
    const pct_c = st.total>0?st.cancelada/st.total*100:0;
    total_canc+=st.cancelada||0; total_all+=st.total||0;
    total_pre+=st.pre||0; total_ativa+=st.ativa||0;
    const ac_tot = Object.values(ac).reduce((a,b)=>a+b,0);
    total_nunca+=ac['nunca']||0; total_30+=ac['+30']||0; total_ac_base+=ac_tot;
    if(pct_c>max_canc_pct){{max_canc_pct=pct_c;curso_risco=c;curso_risco_lbl=CURSOS[c].label;}}
    if(prev&&D[c][prev]){{
      const ps=D[c][prev].status||{{}};
      p_total_ativa+=ps.ativa||0; p_total_canc+=ps.cancelada||0; p_total_pre+=ps.pre||0;
    }}
  }});

  const tx_geral = total_all>0?(total_canc/total_all*100).toFixed(1):0;
  const pct_pre = total_all>0?(total_pre/total_all*100).toFixed(1):0;
  const pct_nunca_geral = total_ac_base>0?(total_nunca/total_ac_base*100).toFixed(1):0;
  const pct_30_geral = total_ac_base>0?(total_30/total_ac_base*100).toFixed(1):0;

  // Score consolidado + ranking
  const score_vals = ids.filter(c=>scores[c]!==undefined).map(c=>scores[c]);
  const score_med = score_vals.length>0?(score_vals.reduce((a,b)=>a+b,0)/score_vals.length).toFixed(1):'-';
  const ranking = ids.filter(c=>scores[c]!==undefined).sort((a,b)=>scores[b]-scores[a]);
  const cor_score = parseFloat(score_med)>=7?'#10b981':parseFloat(score_med)>=5?'#f59e0b':'#ef4444';
  const label_score = parseFloat(score_med)>=8?'Saudável':parseFloat(score_med)>=6?'Atenção':parseFloat(score_med)>=4?'Risco':'Crítico';
  const ranking_txt = ranking.map(c=>`${{CURSOS[c].label.split(' ')[0]}}: ${{scores[c]}}`).join(' › ');
  items.push(`<div class="insight-item" style="--i-cor:${{cor_score}}"><span class="ico">🏥</span><p><strong>Saúde Consolidada: ${{score_med}}/10 — ${{label_score}}</strong><br>Ranking: ${{ranking_txt}}. O score pondera cancelamento (peso maior), pré-confirmados em risco, inatividade na plataforma e CSAT. Qualquer curso abaixo de 6 exige plano de ação imediato esta semana.</p></div>`);

  // Cancelamento — análise comparativa entre cursos
  const canc_por_curso = ids.filter(c=>D[c]&&D[c][s]).map(c=>{{
    const st=D[c][s].status||{{}};
    return {{c, lbl:CURSOS[c].label, canc:st.cancelada||0, total:st.total||0, tx:st.total>0?st.cancelada/st.total*100:0}};
  }}).sort((a,b)=>b.tx-a.tx);
  const criticos = canc_por_curso.filter(x=>x.tx>5);
  let delta_canc_txt='';
  if(prev){{
    const dc=total_canc-p_total_canc;
    delta_canc_txt=dc>0?` ▲ +${{dc}} vs semana anterior`:dc<0?` ▼ ${{dc}} vs semana anterior`:` estável vs semana anterior`;
  }}
  if(criticos.length>0){{
    const lista=criticos.map(x=>`${{x.lbl.split(' ')[0]}} (${{x.tx.toFixed(1)}}%)`).join(', ');
    items.push(`<div class="insight-item" style="--i-cor:#ef4444"><span class="ico">🚨</span><p><strong>ALERTA: ${{criticos.length}} curso(s) com cancelamento acima de 5%: ${{lista}}.${{delta_canc_txt}}</strong><br>Total consolidado: ${{total_canc}} cancelamentos (${{tx_geral}}% da base). Ação imediata: (1) mapear alunos cancelados dos últimos 7 dias, (2) classificar por motivo financeiro vs acadêmico, (3) acionar protocolo win-back para recuperáveis — meta: recuperar pelo menos 15% dos casos reversíveis.</p></div>`);
  }} else {{
    items.push(`<div class="insight-item" style="--i-cor:#10b981"><span class="ico">✅</span><p><strong>Cancelamento sob controle: ${{total_canc}} cancelamentos (${{tx_geral}}%)${{delta_canc_txt}}.</strong><br>Todos os cursos abaixo do benchmark de 5%. Manter cadência de check-ins semanais. Foco desta semana: converter Pré-confirmados antes que virem cancelamentos — cada semana de delay aumenta o risco.</p></div>`);
  }}

  // Pré-confirmados — taxa de conversão semana a semana
  if(prev){{
    const conv = total_ativa - p_total_ativa;
    const conv_pre = p_total_pre - total_pre;
    const cor_conv = conv>5?'#10b981':conv>0?'#f59e0b':'#ef4444';
    items.push(`<div class="insight-item" style="--i-cor:${{cor_conv}}"><span class="ico">🔄</span><p><strong>Conversão de Pré-confirmados: ${{conv>0?'+':''}}${{conv}} novos ativos esta semana.</strong><br>Base de pré-confirmados: ${{total_pre}} alunos (${{pct_pre}}% da base total).${{conv_pre>0?' '+conv_pre+' convertidos para Ativa.':conv_pre<0?' Base cresceu '+Math.abs(conv_pre)+' (novos ingressantes).':' Base estável.'}} Meta CS: reduzir a base de pré-confirmados em pelo menos 10% por semana via contato ativo e resolução de pendências.</p></div>`);
  }} else if(total_pre>0) {{
    items.push(`<div class="insight-item" style="--i-cor:#f59e0b"><span class="ico">⚠️</span><p><strong>${{total_pre}} Alunos Pré-confirmados (${{pct_pre}}% da base) aguardam conversão.</strong><br>Cada aluno nesse status representa receita e conclusão em risco. Prioridade CS: contactar todos esta semana — entender o bloqueio (financeiro, dúvidas, técnico) e definir próximo passo concreto com prazo.</p></div>`);
  }}

  // Engajamento — inativos +30 dias
  if(parseFloat(pct_30_geral)>35){{
    items.push(`<div class="insight-item" style="--i-cor:#ef4444"><span class="ico">😴</span><p><strong>CRÍTICO: ${{total_30}} alunos inativos há mais de 30 dias (${{pct_30_geral}}% da base ativa/pré).</strong><br>Volume acima de 35% indica problema sistêmico de engajamento. Ações urgentes: (1) segmentar por curso e turma, (2) campanha de reengajamento com prazo (ex: "você tem X dias para concluir a disciplina Y"), (3) oferecer sessão de tutoria gratuita, (4) verificar se há barreira técnica de acesso à plataforma.</p></div>`);
  }} else if(parseFloat(pct_30_geral)>20){{
    items.push(`<div class="insight-item" style="--i-cor:#f59e0b"><span class="ico">⏰</span><p><strong>Atenção: ${{total_30}} alunos sem acesso há mais de 30 dias (${{pct_30_geral}}%).</strong><br>Nível de atenção — acionar touchpoint de reengajamento antes que evolua para cancelamento. Estratégia: e-mail personalizado com progresso atual + convite para próxima live/tutoria.</p></div>`);
  }}

  // Nunca acessaram
  if(total_nunca>0){{
    const cor_n = parseFloat(pct_nunca_geral)>10?'#ef4444':'#f59e0b';
    items.push(`<div class="insight-item" style="--i-cor:${{cor_n}}"><span class="ico">🔒</span><p><strong>${{total_nunca}} alunos NUNCA acessaram a plataforma (${{pct_nunca_geral}}%).</strong><br>Risco crítico: alunos sem primeiro acesso têm 3x mais chance de cancelar. Ação imediata: ligar para esses alunos hoje — oferecer suporte técnico de acesso e marcar o primeiro login junto com o CS.</p></div>`);
  }}

  // Prioridade da semana — qual curso atacar primeiro
  if(ranking.length>0){{
    const pior = ranking[ranking.length-1];
    const pior_st = D[pior]&&D[pior][s]?D[pior][s].status||{{}}:{{}};
    const pior_ac = D[pior]&&D[pior][s]?D[pior][s].acesso||{{}}:{{}};
    const pior_ac_tot = Object.values(pior_ac).reduce((a,b)=>a+b,0);
    const pior_30 = pior_ac_tot>0?((pior_ac['+30']||0)/pior_ac_tot*100).toFixed(0):0;
    items.push(`<div class="insight-item" style="--i-cor:#6366f1"><span class="ico">🎯</span><p><strong>Prioridade CS desta semana: ${{CURSOS[pior].label}} (score ${{scores[pior]}}/10).</strong><br>Indicadores críticos: ${{pior_st.cancelada||0}} cancelamentos, ${{pior_st.pre||0}} pré-confirmados, ${{pior_30}}% inativos +30 dias. Recomendação: dedicar pelo menos 40% do tempo de CS neste curso esta semana. Clique no menu superior para ver os insights detalhados.</p></div>`);
  }}

  return items.join('') || '<p style="color:#718096;font-size:.8rem">Dados insuficientes.</p>';
}}

function getInsights(c, s, prev){{
  const d = D[c]&&D[c][s] ? D[c][s] : {{}};
  const dp = prev&&D[c]&&D[c][prev] ? D[c][prev] : {{}};
  const st = d.status||{{}};
  const stp = dp.status||{{}};
  const ac = d.acesso||{{}};
  const ac_total = Object.values(ac).reduce((a,b)=>a+b,0);
  const items = [];
  const cfg = CURSOS[c];

  // ── Score de Saúde ──────────────────────────────────────────
  const sc_obj = scoresSaude([c],s);
  const score = sc_obj[c]!==undefined?sc_obj[c]:'-';
  const cor_sc = score>=7?'#10b981':score>=5?'#f59e0b':score>=3?'#ef4444':'#7f1d1d';
  const lbl_sc = score>=8?'Saudável ✅':score>=6?'Atenção ⚠️':score>=4?'Risco 🔴':'Crítico 🚨';
  items.push(`<div class="insight-item" style="--i-cor:${{cor_sc}}"><span class="ico">🏥</span><p><strong>Score de Saúde: ${{score}}/10 — ${{lbl_sc}}</strong><br>${{score<5?'Ação imediata necessária. Verificar os pontos abaixo em ordem de prioridade.':score<7?'Monitoramento próximo. Pelo menos um indicador precisa de atenção esta semana.':'Curso em boa condição. Manter consistência e focar em melhorias incrementais.'}}</p></div>`);

  // ── Cancelamento com análise de variação ────────────────────
  const tx = st.total>0?st.cancelada/st.total*100:0;
  let dcanc_txt='', dcanc_cor='#94a3b8';
  if(prev&&stp.total){{
    const dc=(st.cancelada||0)-(stp.cancelada||0);
    if(dc>0){{dcanc_txt=` (+${{dc}} vs semana anterior ▲)`;dcanc_cor='#ef4444';}}
    else if(dc<0){{dcanc_txt=` (${{dc}} vs semana anterior ▼)`;dcanc_cor='#10b981';}}
    else dcanc_txt=' (estável vs semana anterior)';
  }}
  const cor_canc = tx>10?'#7f1d1d':tx>5?'#ef4444':'#10b981';
  if(tx>10)
    items.push(`<div class="insight-item" style="--i-cor:${{cor_canc}}"><span class="ico">🚨</span><p><strong>CANCELAMENTO CRÍTICO: ${{st.cancelada||0}} alunos (${{tx.toFixed(1)}}%)<span style="color:${{dcanc_cor}}">${{dcanc_txt}}</span></strong><br>Taxa acima de 10% exige protocolo de emergência: (1) parar novas matrículas pré-confirmadas até entender causa raiz, (2) entrevistar últimos 10 cancelados para mapear motivo, (3) acionar liderança para plano de contenção, (4) oferecer pausas ou renegociações aos alunos em risco.</p></div>`);
  else if(tx>5)
    items.push(`<div class="insight-item" style="--i-cor:${{cor_canc}}"><span class="ico">🔴</span><p><strong>Cancelamento Elevado: ${{st.cancelada||0}} alunos (${{tx.toFixed(1)}}%)<span style="color:${{dcanc_cor}}">${{dcanc_txt}}</span></strong><br>Acima do limite de 5%. Ações imediatas: (1) listar alunos cancelados nos últimos 14 dias, (2) classificar por motivo (financeiro / acadêmico / técnico / pessoal), (3) acionar win-back para casos reversíveis com proposta personalizada — meta: recuperar 20% dos cancelamentos desta semana.</p></div>`);
  else
    items.push(`<div class="insight-item" style="--i-cor:${{cor_canc}}"><span class="ico">✅</span><p><strong>Cancelamento Controlado: ${{st.cancelada||0}} alunos (${{tx.toFixed(1)}}%)<span style="color:${{dcanc_cor}}">${{dcanc_txt}}</span></strong><br>Dentro do benchmark (&lt;5%). Manter monitoramento semanal. Foco preventivo: identificar alunos com sinais de risco (inatividade, baixo CSAT, pré-confirmados há mais de 30 dias) antes que virem cancelamentos.</p></div>`);

  // ── Pré-confirmados com taxa de conversão ───────────────────
  if(st.pre||0 > 0){{
    const pct_pre_c = st.total>0?((st.pre||0)/st.total*100).toFixed(1):0;
    let conv_detalhe='';
    if(prev&&stp.pre){{
      const conv_n=(stp.pre||0)-(st.pre||0);
      if(conv_n>0) conv_detalhe=`<br>✅ ${{conv_n}} alunos foram convertidos para Ativa desde a semana passada. Manter a abordagem que funcionou.`;
      else if(conv_n<0) conv_detalhe=`<br>⚠️ A base cresceu ${{Math.abs(conv_n)}} novos pré-confirmados. Aumentar capacidade de contato esta semana.`;
      else conv_detalhe=`<br>⏸ Nenhuma conversão detectada. Revisar abordagem: personalizar mensagem por turma e identificar o principal bloqueio de cada aluno.`;
    }}
    const cor_pre = parseFloat(pct_pre_c)>30?'#ef4444':parseFloat(pct_pre_c)>15?'#f59e0b':'#94a3b8';
    items.push(`<div class="insight-item" style="--i-cor:${{cor_pre}}"><span class="ico">⚠️</span><p><strong>${{st.pre||0}} Pré-confirmados (${{pct_pre_c}}% da base) ainda não ativados.${{conv_detalhe}}</strong><br>Cada aluno nesse status é receita e conclusão em risco. Abordagem CS: (1) ligar nos primeiros 48h após a matrícula, (2) identificar o bloqueio específico (boleto, documentação, acesso), (3) definir prazo concreto para resolução e registrar no CRM.</p></div>`);
  }}

  // ── Alunos nunca acessaram ──────────────────────────────────
  const nunca = ac['nunca']||0;
  if(nunca>0&&ac_total>0){{
    const pct_n=(nunca/ac_total*100).toFixed(1);
    const cor_n=parseFloat(pct_n)>15?'#ef4444':parseFloat(pct_n)>5?'#f59e0b':'#94a3b8';
    items.push(`<div class="insight-item" style="--i-cor:${{cor_n}}"><span class="ico">🔒</span><p><strong>${{nunca}} alunos NUNCA acessaram a plataforma (${{pct_n}}% dos ativos/pré).</strong><br>Risco de abandono silencioso — alunos que não acessam na primeira semana têm 3× mais chance de cancelar. Ação urgente: contato telefônico hoje com esses alunos. Roteiro: confirmar acesso, enviar link direto ao módulo 1, agendar check-in em 3 dias para confirmar engajamento.</p></div>`);
  }}

  // ── Inativos +30 dias ──────────────────────────────────────
  const inat30 = ac['+30']||0;
  if(inat30>0&&ac_total>0){{
    const pct_i=(inat30/ac_total*100).toFixed(1);
    const cor_i=parseFloat(pct_i)>40?'#ef4444':parseFloat(pct_i)>25?'#f59e0b':'#94a3b8';
    const urgencia=parseFloat(pct_i)>40?'CRÍTICO':parseFloat(pct_i)>25?'Atenção':'Monitorar';
    items.push(`<div class="insight-item" style="--i-cor:${{cor_i}}"><span class="ico">😴</span><p><strong>[${{urgencia}}] ${{inat30}} alunos sem acesso há mais de 30 dias (${{pct_i}}%).</strong><br>Candidatos prioritários a cancelamento. Segmentar por turma e executar: (1) e-mail de reengajamento com progresso atual e prazo de conclusão, (2) oferta de sessão de tutoria gratuita, (3) para casos sem resposta em 72h — ligação direta do CS com proposta personalizada de retomada.</p></div>`);
  }}

  // ── Engajamento recente 0-7 dias ────────────────────────────
  const rec7 = ac['0-7']||0;
  if(rec7>0&&ac_total>0){{
    const pct_r=(rec7/ac_total*100).toFixed(1);
    if(parseFloat(pct_r)>=50)
      items.push(`<div class="insight-item" style="--i-cor:#10b981"><span class="ico">🟢</span><p><strong>Alto engajamento semanal: ${{rec7}} alunos ativos nos últimos 7 dias (${{pct_r}}%).</strong><br>Momento ideal para coletar feedback qualitativo. Ações proativas: (1) disparar pesquisa de CSAT nas disciplinas em andamento, (2) coletar NPS dos alunos engajados, (3) identificar alunos "promotores" para depoimentos e indicações.</p></div>`);
    else if(parseFloat(pct_r)<30)
      items.push(`<div class="insight-item" style="--i-cor:#f59e0b"><span class="ico">📱</span><p><strong>Engajamento semanal baixo: apenas ${{rec7}} alunos acessaram nos últimos 7 dias (${{pct_r}}%).</strong><br>Menos de 30% da base ativa nesta semana. Verificar se houve feriados ou eventos externos. Se padrão se repetir, revisar estratégia de comunicação semanal: frequência de e-mails, lembretes de live, notificações de nova disciplina disponível.</p></div>`);
  }}

  // ── CSAT detalhado ─────────────────────────────────────────
  const csat_entries = Object.entries(d.csat||{{}});
  if(csat_entries.length>0){{
    const med_c=(csat_entries.reduce((a,[,v])=>a+v.media,0)/csat_entries.length).toFixed(2);
    const crit=csat_entries.filter(([,v])=>v.media<3.5).sort((a,b)=>a[1].media-b[1].media);
    const baixos=csat_entries.filter(([,v])=>v.media>=3.5&&v.media<4.0);
    const otimos=csat_entries.filter(([,v])=>v.media>=4.5);
    const pouca_amostra=csat_entries.filter(([,v])=>v.qtd<10);
    if(crit.length>0){{
      const nomes=crit.slice(0,3).map(([n,v])=>`${{n}} (${{v.media}} — ${{v.qtd}} avaliações)`).join('; ');
      items.push(`<div class="insight-item" style="--i-cor:#ef4444"><span class="ico">⭐</span><p><strong>CSAT CRÍTICO (${{med_c}}): ${{crit.length}} disciplina(s) abaixo de 3.5 — ${{nomes}}.</strong><br>Ação urgente: (1) escalar para coordenação acadêmica hoje, (2) agendar sessão de escuta com alunos desta disciplina, (3) analisar comentários qualitativos para identificar causa raiz, (4) implementar melhoria em até 2 semanas e comunicar alunos sobre a ação tomada.</p></div>`);
    }} else if(baixos.length>0){{
      const nomes=baixos.slice(0,2).map(([n,v])=>`${{n}} (${{v.media}})`).join(', ');
      items.push(`<div class="insight-item" style="--i-cor:#f59e0b"><span class="ico">⭐</span><p><strong>CSAT Médio ${{med_c}} — ${{baixos.length}} disciplina(s) entre 3.5 e 4.0: ${{nomes}}.</strong><br>Compartilhar com coordenação acadêmica. Propor melhorias: revisão de material, sessão ao vivo de dúvidas, aumento de exemplos práticos. Meta: elevar para ≥4.0 nas próximas 2 semanas.</p></div>`);
    }} else {{
      items.push(`<div class="insight-item" style="--i-cor:#10b981"><span class="ico">⭐</span><p><strong>CSAT Excelente: ${{med_c}} — ${{otimos.length}} disciplina(s) acima de 4.5.</strong><br>Satisfação acadêmica em nível alto. Aproveitar: (1) coletar depoimentos das disciplinas top para material de marketing, (2) identificar o que faz essas disciplinas se destacarem e replicar nas demais, (3) ampliar base amostral incentivando mais avaliações.${{pouca_amostra.length>0?' Atenção: '+pouca_amostra.length+' disciplina(s) com menos de 10 avaliações — amostra insuficiente para conclusões definitivas.':''}}</p></div>`);
    }}
  }} else {{
    items.push(`<div class="insight-item" style="--i-cor:#6b7280"><span class="ico">⭐</span><p><strong>CSAT não disponível nesta semana.</strong><br>Os dados de CSAT estão disponíveis apenas em planilhas .xlsx. Assim que a próxima planilha completa for importada, os insights de satisfação serão exibidos automaticamente.</p></div>`);
  }}

  // ── Desempenho acadêmico ────────────────────────────────────
  const desemps=[];
  Object.entries(d.desempenho||{{}}).forEach(([disc,tmap])=>Object.entries(tmap).forEach(([t,v])=>desemps.push({{disc,t,...v}})));
  if(desemps.length>0){{
    const nao_crit=desemps.filter(v=>v.nao_realizadas>60).sort((a,b)=>b.nao_realizadas-a.nao_realizadas);
    const cons_baixo=desemps.filter(v=>v.consumo<40).sort((a,b)=>a.consumo-b.consumo);
    const nota_baixa=desemps.filter(v=>v.nota>0&&v.nota<70).sort((a,b)=>a.nota-b.nota);
    if(nao_crit.length>0){{
      const top=nao_crit.slice(0,2).map(v=>`${{v.disc}} [${{v.t}}] — ${{v.nao_realizadas}}% não realizadas`).join('; ');
      items.push(`<div class="insight-item" style="--i-cor:#ef4444"><span class="ico">📚</span><p><strong>Atividades não realizadas — Crítico: ${{nao_crit.length}} disciplina(s) acima de 60%.</strong><br>Destaque: ${{top}}. Possíveis causas: pré-requisito bloqueado, bug na plataforma, dificuldade de conteúdo ou desengajamento. Ação: CS contatar tutores dessas disciplinas esta semana para diagnóstico e suporte proativo aos alunos atrasados.</p></div>`);
    }}
    if(cons_baixo.length>0){{
      const top=cons_baixo.slice(0,2).map(v=>`${{v.disc}} (${{v.consumo}}%)`).join(', ');
      items.push(`<div class="insight-item" style="--i-cor:#f59e0b"><span class="ico">📖</span><p><strong>Consumo de conteúdo baixo: ${{cons_baixo.length}} disciplina(s) abaixo de 40% — ${{top}}.</strong><br>Alunos matriculados mas não consumindo o material. Ação: enviar "guia de estudos" semanal por e-mail destacando o conteúdo prioritário. Verificar também se há problema de exibição ou carregamento no ambiente virtual.</p></div>`);
    }}
    if(nota_baixa.length>0){{
      const top=nota_baixa.slice(0,2).map(v=>`${{v.disc}} (média ${{v.nota}})`).join(', ');
      items.push(`<div class="insight-item" style="--i-cor:#ef4444"><span class="ico">🎯</span><p><strong>Performance acadêmica baixa: ${{nota_baixa.length}} disciplina(s) com nota média abaixo de 70 — ${{top}}.</strong><br>Risco de reprovação e desmotivação. Recomendações: (1) oferecer monitoria ou plantão de dúvidas específico, (2) verificar se o nível de dificuldade está calibrado, (3) identificar alunos abaixo da média para contato proativo de suporte.</p></div>`);
    }}
    if(nao_crit.length===0&&cons_baixo.length===0&&nota_baixa.length===0)
      items.push(`<div class="insight-item" style="--i-cor:#10b981"><span class="ico">📚</span><p><strong>Desempenho acadêmico saudável.</strong><br>Nenhuma disciplina com indicadores críticos de atividades não realizadas, consumo baixo ou notas abaixo de 70. Manter acompanhamento e usar os dados para identificar as disciplinas com melhor performance como referência.</p></div>`);
  }} else {{
    items.push(`<div class="insight-item" style="--i-cor:#6b7280"><span class="ico">📚</span><p><strong>Desempenho acadêmico não disponível nesta semana.</strong><br>Dados de desempenho são extraídos somente de planilhas .xlsx. A próxima atualização com o arquivo completo trará análise detalhada por disciplina e turma.</p></div>`);
  }}

  // ── Evolução comparativa vs semana anterior ─────────────────
  if(prev&&stp.total){{
    const da=(st.ativa||0)-(stp.ativa||0);
    const dp_pre=(st.pre||0)-(stp.pre||0);
    const itens_ev=[];
    if(da>0) itens_ev.push(`+${{da}} matrículas ativas ✅`);
    else if(da<0) itens_ev.push(`${{da}} matrículas ativas ⚠️`);
    if(dp_pre<0) itens_ev.push(`${{Math.abs(dp_pre)}} convertidos de pré para ativo ✅`);
    else if(dp_pre>0) itens_ev.push(`+${{dp_pre}} novos pré-confirmados (ingressantes)`);
    const cor_ev = da>=0?'#10b981':'#ef4444';
    if(itens_ev.length>0)
      items.push(`<div class="insight-item" style="--i-cor:${{cor_ev}}"><span class="ico">📊</span><p><strong>Variação vs semana anterior: ${{itens_ev.join(' | ')}}</strong><br>Base total: ${{st.total||0}} alunos (${{(st.total||0)-(stp.total||0)>=0?'+':(st.total||0)-(stp.total||0)>0?'+':''}}${{(st.total||0)-(stp.total||0)}} vs anterior). ${{da<-10?'Queda significativa — investigar causa antes da próxima semana.':da>10?'Crescimento expressivo — verificar origem (novas matrículas ou conversões) e replicar estratégia.':'Variação dentro do esperado.'}}</p></div>`);
  }}

  return items.join('')||'<p style="color:#718096;font-size:.8rem">Dados insuficientes para gerar insights.</p>';
}}

function renderCurso(c){{
  const s = ST.s;
  const prev = getSemAnterior();
  const d = D[c]&&D[c][s] ? D[c][s] : {{}};
  const dp = prev&&D[c]&&D[c][prev] ? D[c][prev] : {{}};
  const cfg = CURSOS[c];
  const st = d.status||{{}};
  const stp = dp.status||{{}};
  const ac = d.acesso||{{}};
  const turmas = d.turmas||{{}};
  // Fallback para semana anterior quando CSV não tem desempenho/CSAT
  const _csat_cur = d.csat||{{}};
  const _csat_prev = dp.csat||{{}};
  const csat = Object.keys(_csat_cur).length>0 ? _csat_cur : _csat_prev;
  const csat_from_prev = Object.keys(_csat_cur).length===0 && Object.keys(_csat_prev).length>0;

  const _desemp_cur = d.desempenho||{{}};
  const _desemp_prev = dp.desempenho||{{}};
  const desemp = Object.keys(_desemp_cur).length>0 ? _desemp_cur : _desemp_prev;
  const desemp_from_prev = Object.keys(_desemp_cur).length===0 && Object.keys(_desemp_prev).length>0;
  const el = document.getElementById('content');
  const tx_canc = st.total>0?(st.cancelada/st.total*100).toFixed(1):0;
  const statusGeral = {{ativa:st.ativa||0,pre:st.pre||0,cancelada:st.cancelada||0,concluida:st.concluida||0,indeferida:st.indeferida||0,formando:st.formando||0,total:st.total||0}};

  // ── KPI cards ──────────────────────────────────────────────────────
  const kpis = `<div class="kpi-grid">
    ${{kpiCard('Total de Alunos', st.total||0, 'info-c', prev?delta(st.total||0, stp.total||0):null)}}
    ${{kpiCard('Matrículas Ativas', st.ativa||0, 'ok-c', prev?delta(st.ativa||0, stp.ativa||0):null)}}
    ${{kpiCard('Pré-Confirmadas', st.pre||0, 'warn-c', prev?delta(st.pre||0, stp.pre||0):null)}}
    ${{kpiCard('Cancelamentos', st.cancelada||0, 'alert-c', prev?delta(st.cancelada||0, stp.cancelada||0):null)}}
    ${{kpiCard('Taxa Cancelamento', tx_canc+'%', parseFloat(tx_canc)>5?'alert-c':'ok-c', '')}}
    ${{kpiCard('Concluídas', st.concluida||0, 'info-c', '')}}
  </div>`;

  // ── Turmas breakdown ────────────────────────────────────────────────
  const turma_keys = Object.keys(turmas);
  const turmas_html = turma_keys.length>0 ? `<div class="card" style="margin-bottom:20px">
    <h3 style="color:${{cfg.cor}}">🏫 Breakdown por Turma</h3>
    <div class="charts-grid">${{turma_keys.map(t=>{{
      const tr = turmas[t];
      const tx_t = tr.total>0?(tr.cancelada/tr.total*100).toFixed(1):0;
      return '<div class="card" style="border-top:2px solid '+cfg.cor+'">'
        +'<h4 style="color:#e2e8f0;margin-bottom:8px">'+t+'</h4>'
        +'<div class="turma-kpi"><span>Total</span><span>'+(tr.total||0)+'</span></div>'
        +'<div class="turma-kpi"><span>Ativas</span><span style="color:#10b981">'+(tr.ativa||0)+'</span></div>'
        +'<div class="turma-kpi"><span>Pré-confirmadas</span><span style="color:#f59e0b">'+(tr.pre||0)+'</span></div>'
        +'<div class="turma-kpi"><span>Canceladas</span><span style="color:#ef4444">'+(tr.cancelada||0)+'</span></div>'
        +'<div class="turma-kpi"><span>Taxa cancel.</span><span class="'+(parseFloat(tx_t)>5?'badge badge-alert':'badge badge-ok')+'">'+tx_t+'%</span></div>'
        +'</div>';
    }}).join('')}}</div>
  </div>` : '';

  // ── Acesso (Base de Alunos) ─────────────────────────────────────────
  const ac_vals = [ac['0-7']||0, ac['8-14']||0, ac['15-30']||0, ac['+30']||0, ac['nunca']||0];
  const ac_total = ac_vals.reduce((a,b)=>a+b,0);

  // ── Desempenho Acadêmico ────────────────────────────────────────────
  const desemp_discs = Object.keys(desemp);
  const desemp_h = Math.max(180, desemp_discs.length * 38);
  const desemp_labels = desemp_discs.map(d=>d.length>30?d.substring(0,27)+'…':d);
  const desemp_notas = desemp_discs.map(disc=>{{
    const tv=Object.values(desemp[disc]);
    return tv.length?Math.round(tv.reduce((a,v)=>a+(v.nota||0),0)/tv.length):0;
  }});
  const desemp_nao_real = desemp_discs.map(disc=>{{
    const tv=Object.values(desemp[disc]);
    return tv.length?Math.round(tv.reduce((a,v)=>a+(v.nao_realizadas||0),0)/tv.length):0;
  }});
  const desemp_ref_label = desemp_from_prev?'<span style="color:#f59e0b;font-size:.78rem;font-weight:600;margin-left:8px">⚠ Exibindo dados de referência da semana anterior ('+prev+')</span>':'';
  const desemp_html = desemp_discs.length>0
    ? desemp_ref_label+'<div style="position:relative;height:'+desemp_h+'px"><canvas id="despChart"></canvas></div>'
    : '<p style="color:#718096;font-size:.85rem;padding:8px 0">Dados de Desempenho Acadêmico não encontrados nas semanas disponíveis.</p>';

  // ── Client CSAT ─────────────────────────────────────────────────────
  const csat_keys = Object.keys(csat);
  const csat_h = Math.max(160, csat_keys.length * 38);
  const csat_labels = csat_keys.map(k=>k.length>30?k.substring(0,27)+'…':k);
  const csat_medias = csat_keys.map(k=>csat[k].media||0);
  let csat_med_geral = '—', cor_csat = '#718096';
  if(csat_keys.length>0){{
    const tq=csat_keys.reduce((a,k)=>a+(csat[k].qtd||0),0);
    const ts=csat_keys.reduce((a,k)=>a+(csat[k].media||0)*(csat[k].qtd||0),0);
    csat_med_geral=tq>0?(ts/tq).toFixed(2):'—';
    cor_csat=parseFloat(csat_med_geral)>=4.5?'#10b981':parseFloat(csat_med_geral)>=3.5?'#f59e0b':'#ef4444';
  }}
  const csat_ref_label = csat_from_prev?'<span style="color:#f59e0b;font-size:.78rem;font-weight:600;margin-left:8px">⚠ Exibindo dados de referência da semana anterior ('+prev+')</span>':'';
  const csat_html = csat_keys.length>0
    ? csat_ref_label+'<div class="turma-kpi" style="margin-bottom:14px"><span>Média Geral</span>'
      +'<span style="color:'+cor_csat+';font-weight:700;font-size:1.15rem">'+csat_med_geral+'/5.0</span></div>'
      +'<div style="position:relative;height:'+csat_h+'px"><canvas id="csatChart"></canvas></div>'
    : '<p style="color:#718096;font-size:.85rem;padding:8px 0">Dados de CSAT não encontrados nas semanas disponíveis.</p>';

  // ── Renderizar HTML ─────────────────────────────────────────────────
  el.innerHTML = kpis + `
    <div class="card" style="margin-bottom:20px">
      <h3 style="color:${{cfg.cor}}">📋 Base de Alunos — Distribuição de Status</h3>
      ${{statusBar(statusGeral, cfg.cor)}}
    </div>
    ${{turmas_html}}
    <div class="card" style="margin-bottom:20px">
      <h3 style="color:${{cfg.cor}}">📊 Base de Alunos — Engajamento por Último Acesso</h3>
      <canvas id="acChart" height="130"></canvas>
    </div>
    <div class="card" style="margin-bottom:20px">
      <h3 style="color:${{cfg.cor}}">📚 Desempenho Acadêmico por Disciplina</h3>
      <p style="color:#94a3b8;font-size:.78rem;margin-bottom:12px">Nota Média (azul) vs % Não Realizadas (vermelho)</p>
      ${{desemp_html}}
    </div>
    <div class="card" style="margin-bottom:20px">
      <h3 style="color:${{cfg.cor}}">⭐ Client CSAT por Disciplina</h3>
      ${{csat_html}}
    </div>
    <div class="insights" id="insights-curso">
      <h3>💡 Insights Estratégicos — ${{cfg.label}}</h3>
      ${{getInsights(c, s, prev)}}
    </div>
  `;

  // ── Chart 1: Acesso (Base de Alunos) ───────────────────────────────
  const ctx_ac = document.getElementById('acChart');
  if(ctx_ac && ac_total>0){{
    charts.push(new Chart(ctx_ac, {{
      type:'bar',
      data:{{
        labels:['0-7 dias','8-14 dias','15-30 dias','+30 dias','Nunca'],
        datasets:[{{
          label:'Alunos',
          data:ac_vals,
          backgroundColor:['#10b981','#3b82f6','#f59e0b','#ef4444','#6b7280'],
          borderRadius:4
        }}]
      }},
      options:{{
        responsive:true,
        plugins:{{
          legend:{{display:false}},
          tooltip:{{callbacks:{{label:function(ctx){{return ' '+ctx.parsed.y+' alunos ('+(ac_total>0?(ctx.parsed.y/ac_total*100).toFixed(1):0)+'%)';}}}}}}
        }},
        scales:{{
          y:{{grid:{{color:'rgba(255,255,255,.07)'}},ticks:{{color:'#94a3b8',font:{{size:11}}}}}},
          x:{{grid:{{display:false}},ticks:{{color:'#94a3b8',font:{{size:11}}}}}}
        }}
      }}
    }}));
  }}

  // ── Chart 2: Desempenho Acadêmico ───────────────────────────────────
  const ctx_desp = document.getElementById('despChart');
  if(ctx_desp && desemp_discs.length>0){{
    charts.push(new Chart(ctx_desp, {{
      type:'bar',
      data:{{
        labels:desemp_labels,
        datasets:[
          {{label:'Nota Média',data:desemp_notas,backgroundColor:'rgba(99,102,241,.85)',borderRadius:3}},
          {{label:'Não Realizadas %',data:desemp_nao_real,backgroundColor:'rgba(239,68,68,.7)',borderRadius:3}}
        ]
      }},
      options:{{
        indexAxis:'y',
        responsive:true,
        maintainAspectRatio:false,
        plugins:{{
          legend:{{labels:{{color:'#94a3b8',font:{{size:11}}}}}},
          tooltip:{{callbacks:{{label:function(ctx){{return ' '+ctx.dataset.label+': '+ctx.parsed.x;}}}}}}
        }},
        scales:{{
          x:{{max:100,grid:{{color:'rgba(255,255,255,.07)'}},ticks:{{color:'#94a3b8',font:{{size:11}}}}}},
          y:{{grid:{{display:false}},ticks:{{color:'#94a3b8',font:{{size:10}}}}}}
        }}
      }}
    }}));
  }}

  // ── Chart 3: Client CSAT ─────────────────────────────────────────────
  const ctx_csat = document.getElementById('csatChart');
  if(ctx_csat && csat_keys.length>0){{
    const bg_csat = csat_medias.map(v=>v>=4.5?'rgba(16,185,129,.85)':v>=3.5?'rgba(245,158,11,.85)':'rgba(239,68,68,.85)');
    charts.push(new Chart(ctx_csat, {{
      type:'bar',
      data:{{
        labels:csat_labels,
        datasets:[{{label:'CSAT',data:csat_medias,backgroundColor:bg_csat,borderRadius:3}}]
      }},
      options:{{
        indexAxis:'y',
        responsive:true,
        maintainAspectRatio:false,
        plugins:{{
          legend:{{display:false}},
          tooltip:{{callbacks:{{label:function(ctx){{
            const k=csat_keys[ctx.dataIndex];
            return ' '+ctx.parsed.x.toFixed(2)+'/5.0 (n='+csat[k].qtd+')';
          }}}}}}
        }},
        scales:{{
          x:{{min:0,max:5,grid:{{color:'rgba(255,255,255,.07)'}},ticks:{{color:'#94a3b8',font:{{size:11}}}}}},
          y:{{grid:{{display:false}},ticks:{{color:'#94a3b8',font:{{size:10}}}}}}
        }}
      }}
    }}));
  }}
}}

function render(){{
  destroyCharts();
  if(ST.c==='geral') renderGeral();
  else renderCurso(ST.c);
}}

// Semana pills
function buildSemPills(){{
  const cor = ST.c==='geral'?'#6366f1':(CURSOS[ST.c]?.cor||'#6366f1');
  document.getElementById('semBar').innerHTML = SEMANAS.map(s=>
    `<div class="sem-pill${{s===ST.s?' active':''}} " data-s="${{s}}" style="${{s===ST.s?'--cor:'+cor:''}}" onclick="setSemana('${{s}}')">${{s}}</div>`
  ).join('') + `<div class="sem-pill" style="opacity:.5;cursor:default">+  Nova semana →</div>`;
  document.querySelectorAll('.sem-pill[data-s]').forEach(p=>{{
    p.style.setProperty('--cor', cor);
  }});
}}

function init(){{
  buildSemPills();
  render();
}}

init();
</script>
</body>
</html>"""
    return html


# ──────────────────────────────────────────────
# MAIN
# ──────────────────────────────────────────────

def main():
    parser = argparse.ArgumentParser(description="Gera o dashboard unificado de pós-graduações CS")
    parser.add_argument("--semana", type=str, default=None,
                        help="Semana no formato DD-MM (ex: 15-06). Se omitido, inclui todas.")
    parser.add_argument("--fonte", type=str, default=None,
                        help="Pasta raiz com as planilhas dos cursos")
    parser.add_argument("--saida", type=str, default="dashboard_unificado.html",
                        help="Caminho do arquivo HTML de saída")
    args = parser.parse_args()

    # Pasta fonte
    pasta = args.fonte or detectar_pasta_fonte()
    if not pasta:
        print("❌ Pasta de relatórios não encontrada. Use --fonte para especificar.")
        sys.exit(1)

    print(f"\n📂 Fonte: {pasta}")
    print(f"📄 Saída: {args.saida}")
    if args.semana:
        print(f"📅 Semana: {args.semana}")
    print()

    # Coletar dados
    semanas_filtro = [args.semana] if args.semana else None
    print("🔍 Lendo planilhas...")
    dados, semanas = coletar_dados(pasta, semanas_filtro, max_semanas=2)

    if not semanas:
        print("⚠️  Nenhuma semana encontrada. Verifique a pasta e o formato dos arquivos (Semana_DD-MM.xlsx).")
        sys.exit(1)

    print(f"\n✅ Semanas coletadas: {', '.join(semanas)}")

    # Gerar HTML
    print("\n🔨 Gerando dashboard...")
    data_geracao = datetime.now().strftime("%d/%m/%Y %H:%M")
    html = gerar_html(dados, semanas, data_geracao)

    # Salvar
    with open(args.saida, "w", encoding="utf-8") as f:
        f.write(html)

    size_kb = os.path.getsize(args.saida) // 1024
    print(f"\n✅ Dashboard gerado com sucesso!")
    print(f"   📄 Arquivo: {args.saida} ({size_kb} KB)")
    print(f"   📅 Gerado em: {data_geracao}")
    print(f"   📊 Cursos: {len(dados)}")
    print(f"   🗓️  Semanas: {', '.join(semanas)}")
    print()
    print("📌 Próximo passo:")
    print('   bash scripts/publicar.sh "Relatório semana XX/XX"')
    print()

if __name__ == "__main__":
    main()
