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


def coletar_dados(pasta_fonte, semanas_filtro=None):
    """
    Coleta dados de todos os cursos e semanas.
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
            if not arquivo.startswith("Semana_") or not arquivo.endswith(".xlsx"):
                continue
            semana = arquivo.replace("Semana_", "").replace(".xlsx", "")  # "DD-MM"
            if semanas_filtro and semana not in semanas_filtro:
                continue

            caminho = os.path.join(pasta_curso, arquivo)
            print(f"  📂 {cfg['id']} / {semana} → lendo...")
            try:
                dados[cfg["id"]][semana] = processar_planilha(caminho)
                semanas_disponiveis.add(semana)
            except Exception as e:
                print(f"    ❌ Erro: {e}")

    return dados, sorted(semanas_disponiveis)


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
  const csat_med = csat_count>0 ? (csat_vals.reduce((a,b)=>a+b,0)/csat_count).toFixed(2) : '—';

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

function insightsGeral(ids,s,prev){{
  const items = [];
  let max_canc_pct = 0, curso_risco = '';
  let total_canc = 0, total_all = 0;

  ids.forEach(c=>{{
    if(!D[c]||!D[c][s]) return;
    const st = D[c][s].status||{{}};
    const pct_c = st.total>0 ? st.cancelada/st.total*100 : 0;
    total_canc += st.cancelada||0;
    total_all += st.total||0;
    if(pct_c > max_canc_pct){{ max_canc_pct = pct_c; curso_risco = CURSOS[c].label; }}
  }});

  const tx_geral = total_all>0?(total_canc/total_all*100).toFixed(1):0;

  if(max_canc_pct > 5)
    items.push(`<div class="insight-item" style="--i-cor:#ef4444"><span class="ico">🚨</span><p><strong>Risco de Evasão:</strong> ${{curso_risco}} apresenta a maior taxa de cancelamento (${{max_canc_pct.toFixed(1)}}%). Ação imediata recomendada: contato proativo com alunos Pré-confirmados e diagnóstico de motivos.</p></div>`);

  if(parseFloat(tx_geral) < 3)
    items.push(`<div class="insight-item" style="--i-cor:#10b981"><span class="ico">✅</span><p><strong>Retenção Saudável:</strong> Taxa consolidada de cancelamento de ${{tx_geral}}% está dentro do benchmark ideal (&lt;5%). Manter estratégias atuais de engajamento.</p></div>`);

  items.push(`<div class="insight-item" style="--i-cor:#f59e0b"><span class="ico">⏳</span><p><strong>Alunos em Pré-Confirmação:</strong> São alunos em risco latente de cancelamento. Recomenda-se ação de CS para converter Pré-confirmados em Ativos o mais rápido possível.</p></div>`);
  items.push(`<div class="insight-item" style="--i-cor:#3b82f6"><span class="ico">📊</span><p><strong>Análise Comparativa:</strong> Clique em cada pós-graduação no menu superior para ver os KPIs detalhados, desempenho acadêmico, CSAT por disciplina e insights específicos de cada curso.</p></div>`);

  return items.join('') || '<p style="color:#718096;font-size:.8rem">Dados insuficientes para gerar insights.</p>';
}}

function renderCurso(c){{
  const cfg = CURSOS[c];
  const s = ST.s;
  const prev = getSemAnterior();
  const d = D[c]&&D[c][s] ? D[c][s] : {{}};
  const dp = prev&&D[c]&&D[c][prev] ? D[c][prev] : {{}};
  const st = d.status||{{}};
  const stp = dp.status||{{}};
  const el = document.getElementById('content');

  // KPIs
  const tx_canc = st.total>0?(st.cancelada/st.total*100).toFixed(1):0;

  // Turmas
  const turmas = d.turmas||{{}};
  const turma_keys = Object.keys(turmas).filter(t=>t!=='Sem turma').sort();
  let turmaCards = turma_keys.map(t=>{{
    const tt = turmas[t];
    return `<div class="turma-card">
      <h4 style="color:${{cfg.cor}}">${{t}}</h4>
      <div class="turma-kpi"><span>Total</span><span>${{tt.total||0}}</span></div>
      <div class="turma-kpi"><span>Ativas</span><span style="color:#10b981">${{tt.ativa||0}}</span></div>
      <div class="turma-kpi"><span>Pré-conf.</span><span style="color:#f59e0b">${{tt.pre||0}}</span></div>
      <div class="turma-kpi"><span>Canceladas</span><span style="color:#ef4444">${{tt.cancelada||0}}</span></div>
    </div>`;
  }}).join('');

  // Desempenho — tabela
  const desemp = d.desempenho||{{}};
  const disc_keys = Object.keys(desemp).sort();
  let disc_rows = '';
  disc_keys.forEach(disc=>{{
    const turmas_disc = desemp[disc];
    Object.entries(turmas_disc).forEach(([t,v])=>{{
      const nota_badge = v.nota>=90?'badge-ok':v.nota>=70?'badge-warn':'badge-alert';
      const consumo_badge = v.consumo>=70?'badge-ok':v.consumo>=40?'badge-warn':'badge-alert';
      const nreal_badge = v.nao_realizadas<=30?'badge-ok':v.nao_realizadas<=50?'badge-warn':'badge-alert';
      disc_rows += `<tr>
        <td>${{disc}}</td><td style="color:#94a3b8;font-size:.72rem">${{t}}</td>
        <td><span class="badge ${{nota_badge}}">${{v.nota}}</span></td>
        <td><span class="badge ${{consumo_badge}}">${{v.consumo}}%</span></td>
        <td><span class="badge ${{nreal_badge}}">${{v.nao_realizadas}}%</span></td>
      </tr>`;
    }});
  }});

  // CSAT tabela
  const csat = d.csat||{{}};
  const csat_keys = Object.keys(csat).sort();
  let csat_rows = '';
  csat_keys.forEach(disc=>{{
    const v = csat[disc];
    const c_badge = v.media>=4.5?'badge-ok':v.media>=3.5?'badge-warn':'badge-alert';
    csat_rows += `<tr>
      <td>${{disc}}</td>
      <td>${{v.video}}</td><td>${{v.material}}</td>
      <td><span class="badge ${{c_badge}}">${{v.media}}</span></td>
      <td style="color:#718096">${{v.qtd}}</td>
    </tr>`;
  }});

  el.innerHTML = `
    <div style="border-left:4px solid ${{cfg.cor}};padding-left:12px;margin-bottom:20px">
      <h2 style="color:${{cfg.cor}};font-size:1.1rem;font-weight:700">${{cfg.label}}</h2>
      <div style="font-size:.75rem;color:#718096">Semana ${{s}} — dados extraídos das planilhas</div>
    </div>

    <div class="kpi-grid">
      ${{kpiCard('Total de Alunos',st.total||0,'info-c',prev?delta(st.total||0,stp.total||0):null)}}
      ${{kpiCard('Matrículas Ativas',st.ativa||0,'ok-c',prev?delta(st.ativa||0,stp.ativa||0):null)}}
      ${{kpiCard('Pré-Confirmadas',st.pre||0,'warn-c',prev?delta(st.pre||0,stp.pre||0):null)}}
      ${{kpiCard('Cancelamentos',st.cancelada||0,'alert-c',prev?delta(st.cancelada||0,stp.cancelada||0):null)}}
      ${{kpiCard('Concluídos',st.concluida||0,'info-c','')}}
      ${{kpiCard('Taxa de Cancelamento',tx_canc+'%',parseFloat(tx_canc)>5?'alert-c':'ok-c','')}}
    </div>

    <div class="card" style="margin-bottom:20px;border-top:3px solid ${{cfg.cor}}">
      <h3>Distribuição de Status</h3>
      ${{statusBar(st, cfg.cor)}}
    </div>

    ${{turma_keys.length>0 ? `<div class="card" style="margin-bottom:20px">
      <h3>Performance por Turma</h3>
      <div class="turma-grid">${{turmaCards}}</div>
    </div>` : ''}}

    <div class="charts-grid">
      <div class="card">
        <h3>Acesso dos Alunos</h3>
        <canvas id="ch_acesso"></canvas>
      </div>
      <div class="card">
        <h3>Cancelamentos vs Pré-Confirmadas</h3>
        <canvas id="ch_canc"></canvas>
      </div>
    </div>

    ${{disc_rows ? `<div class="card" style="margin-bottom:20px">
      <h3>Desempenho Acadêmico por Disciplina</h3>
      <div style="overflow-x:auto">
        <table class="disc-table">
          <thead><tr><th>Disciplina</th><th>Turma</th><th>Nota Média</th><th>Consumo</th><th>Não Realizadas</th></tr></thead>
          <tbody>${{disc_rows}}</tbody>
        </table>
      </div>
    </div>` : ''}}

    ${{csat_rows ? `<div class="card" style="margin-bottom:20px">
      <h3>CSAT por Disciplina</h3>
      <div style="overflow-x:auto">
        <table class="disc-table">
          <thead><tr><th>Disciplina</th><th>Videoaulas</th><th>Material</th><th>CSAT</th><th>Avaliações</th></tr></thead>
          <tbody>${{csat_rows}}</tbody>
        </table>
      </div>
    </div>` : ''}}

    <div class="insights">
      <h3>💡 Insights Estratégicos — ${{cfg.label}}</h3>
      ${{getInsights(c, s, prev)}}
    </div>
  `;

  // Gráfico Acesso
  const ac = d.acesso||{{}};
  const ctx_ac = document.getElementById('ch_acesso');
  if(ctx_ac && Object.values(ac).some(v=>v>0)){{
    charts.push(new Chart(ctx_ac, {{
      type:'doughnut',
      data:{{
        labels:['0-7 dias','8-14 dias','15-30 dias','+30 dias','Nunca acessou'],
        datasets:[{{
          data:[ac['0-7']||0,ac['8-14']||0,ac['15-30']||0,ac['+30']||0,ac['nunca']||0],
          backgroundColor:['#10b981','#3b82f6','#f59e0b','#ef4444','#6b7280'],
          borderWidth:0
        }}]
      }},
      options:{{responsive:true,plugins:{{legend:{{position:'bottom',labels:{{color:'#94a3b8',font:{{size:11}}}}}}}}}}
    }}));
  }}

  // Gráfico Cancelamento vs Pré — por semana
  const sem_labels = SEMANAS;
  const canc_data = sem_labels.map(ss=>D[c]&&D[c][ss]?D[c][ss].status?.cancelada||0:null);
  const pre_data = sem_labels.map(ss=>D[c]&&D[c][ss]?D[c][ss].status?.pre||0:null);
  const ctx_canc = document.getElementById('ch_canc');
  if(ctx_canc){{
    charts.push(new Chart(ctx_canc, {{
      type:'line',
      data:{{
        labels:sem_labels,
        datasets:[
          {{label:'Canceladas',data:canc_data,borderColor:'#ef4444',backgroundColor:'rgba(239,68,68,.1)',fill:true,tension:.3}},
          {{label:'Pré-Confirmadas',data:pre_data,borderColor:'#f59e0b',backgroundColor:'rgba(245,158,11,.1)',fill:true,tension:.3}},
        ]
      }},
      options:{{responsive:true,plugins:{{legend:{{labels:{{color:'#94a3b8',font:{{size:11}}}}}}}}}},scales:{{
        x:{{ticks:{{color:'#718096'}},grid:{{color:'#1e2433'}}}},
        y:{{ticks:{{color:'#718096'}},grid:{{color:'#1e2433'}}}}
      }}}}
    }}));
  }}
}}

function getInsights(c, s, prev){{
  const d = D[c]&&D[c][s] ? D[c][s] : {{}};
  const dp = prev&&D[c]&&D[c][prev] ? D[c][prev] : {{}};
  const st = d.status||{{}};
  const stp = dp.status||{{}};
  const items = [];
  const cfg = CURSOS[c];

  // 1. Cancelamento
  const tx = st.total>0?st.cancelada/st.total*100:0;
  if(tx>5)
    items.push(`<div class="insight-item" style="--i-cor:#ef4444"><span class="ico">🚨</span><p><strong>Taxa de Cancelamento Crítica (${{tx.toFixed(1)}}%):</strong> Acima do limite aceitável de 5%. Recomenda-se abrir fluxo de salvamento imediato: identificar os alunos cancelados recentemente, entender motivos e acionar protocolo de win-back onde aplicável.</p></div>`);
  else
    items.push(`<div class="insight-item" style="--i-cor:#10b981"><span class="ico">✅</span><p><strong>Cancelamento Controlado (${{tx.toFixed(1)}}%):</strong> Taxa dentro do benchmark ideal. Manter o monitoramento contínuo e priorizar engajamento dos alunos Pré-confirmados para estabilizar a base.</p></div>`);

  // 2. Pré-confirmados
  const pct_pre = st.total>0?((st.pre||0)/st.total*100).toFixed(1):0;
  if(st.pre>0)
    items.push(`<div class="insight-item" style="--i-cor:#f59e0b"><span class="ico">⚠️</span><p><strong>Alunos Pré-confirmados (${{st.pre}} — ${{pct_pre}}% da base):</strong> Representam risco potencial de cancelamento. Ação prioritária: realizar contato ativo via CS para entender status financeiro/acadêmico e converter para Ativa. Cada conversão reduz risco e melhora indicadores de retenção.</p></div>`);

  // 3. Evolução semana a semana
  if(prev && stp.total){{
    const delta_atv = (st.ativa||0)-(stp.ativa||0);
    if(delta_atv < 0)
      items.push(`<div class="insight-item" style="--i-cor:#ef4444"><span class="ico">📉</span><p><strong>Queda nas Matrículas Ativas (${{delta_atv}}):</strong> Redução de ${{Math.abs(delta_atv)}} alunos ativos em relação à semana anterior. Verificar se houve conversão para Cancelado ou saída por conclusão.</p></div>`);
    else if(delta_atv > 0)
      items.push(`<div class="insight-item" style="--i-cor:#10b981"><span class="ico">📈</span><p><strong>Crescimento de Matrículas Ativas (+${{delta_atv}}):</strong> Sinal positivo de conversão ou novas matrículas. Manter ritmo de onboarding e engajamento inicial.</p></div>`);
  }}

  // 4. Acesso dos alunos
  const ac = d.acesso||{{}};
  const sem_acesso = ac['nunca']||0;
  const acesso_total = Object.values(ac).reduce((a,b)=>a+b,0);
  if(sem_acesso>0 && acesso_total>0){{
    const pct_nunca = (sem_acesso/acesso_total*100).toFixed(1);
    items.push(`<div class="insight-item" style="--i-cor:#6366f1"><span class="ico">🔒</span><p><strong>Alunos Sem Acesso à Plataforma (${{sem_acesso}} — ${{pct_nunca}}% dos ativos/pré):</strong> Nunca acessaram o ambiente. São alunos em risco de abandono silencioso. Recomenda-se acionamento imediato com tutorial de acesso e convite ao primeiro módulo.</p></div>`);
  }}

  // 5. CSAT
  const csat_vals = Object.values(d.csat||{{}});
  if(csat_vals.length>0){{
    const med_csat = (csat_vals.reduce((a,v)=>a+v.media,0)/csat_vals.length).toFixed(2);
    const low = csat_vals.filter(v=>v.media<4.0);
    if(low.length>0)
      items.push(`<div class="insight-item" style="--i-cor:#f59e0b"><span class="ico">⭐</span><p><strong>CSAT Médio ${{med_csat}} — ${{low.length}} disciplina(s) abaixo de 4.0:</strong> Atenção especial às disciplinas com menor satisfação. Compartilhar feedback com a coordenação acadêmica e propor melhorias de conteúdo ou tutoria.</p></div>`);
    else
      items.push(`<div class="insight-item" style="--i-cor:#10b981"><span class="ico">⭐</span><p><strong>CSAT Satisfatório (${{med_csat}}):</strong> Todas as disciplinas acima de 4.0. Nível de satisfação positivo. Continue coletando avaliações para ampliar a base amostral e detectar variações futuras.</p></div>`);
  }}

  // 6. Desempenho acadêmico
  const desemps = [];
  Object.values(d.desempenho||{{}}).forEach(tmap=>Object.values(tmap).forEach(v=>desemps.push(v)));
  if(desemps.length>0){{
    const nao_real_high = desemps.filter(v=>v.nao_realizadas>60);
    if(nao_real_high.length>0)
      items.push(`<div class="insight-item" style="--i-cor:#ef4444"><span class="ico">📚</span><p><strong>Engajamento Acadêmico Crítico:</strong> ${{nao_real_high.length}} disciplina(s) com mais de 60% das atividades não realizadas. Isso indica risco de evasão por desmotivação. Ação recomendada: verificar se há barreira de acesso, dificuldade técnica ou desengajamento, e acionar tutores.</p></div>`);
    const consumo_low = desemps.filter(v=>v.consumo<40);
    if(consumo_low.length>0)
      items.push(`<div class="insight-item" style="--i-cor:#f59e0b"><span class="ico">📖</span><p><strong>Consumo de Conteúdo Baixo:</strong> ${{consumo_low.length}} disciplina(s) com menos de 40% de consumo médio de disciplina. Verificar se o material está acessível e se há algum bloqueio no percurso do aluno.</p></div>`);
  }}

  return items.join('') || '<p style="color:#718096;font-size:.8rem">Insira os dados da semana para visualizar os insights.</p>';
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
    dados, semanas = coletar_dados(pasta, semanas_filtro)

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
