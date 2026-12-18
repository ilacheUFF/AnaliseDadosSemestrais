"""
Gera o dashboard HISTORICO (varios semestres) a partir do arquivo
"ResumoSemestres.xlsx" produzido pelo resumo_semestres.py.

Diferente do gera_dashboard.py -- que analisa um semestre em profundidade --
este painel olha a EVOLUCAO do curso ao longo dos semestres: quais
disciplinas sao cronicamente reprovadoras, quais vem piorando, e quais
alunos estao em trajetoria de risco.

O visual (tokens de cor, cards, tabelas) e reaproveitado do gera_dashboard.py:
o bloco <style> e extraido de la em tempo de importacao, para que os dois
paineis nao saiam do lugar um do outro.

Uso:
    python gera_dashboard_semestres.py [ResumoSemestres.xlsx] [saida.html]
    python gera_dashboard_semestres.py ResumoSemestres_Anonimo.xlsx THG_Total.html

Sem argumentos, le "ResumoSemestres.xlsx" e grava
"dashboard_semestres.html".
"""

import re
import sys
import json
import math

import pandas as pd

from gera_dashboard import HTML_BEFORE_BODY_CLOSE as _BASE_HTML


# ----------------------------------------------------------------------
# CSS reaproveitado do dashboard de semestre unico
# ----------------------------------------------------------------------
_css = re.search(r"<style>.*?</style>", _BASE_HTML, re.S)
if not _css:
    raise RuntimeError("Nao foi possivel extrair o <style> de gera_dashboard.py")
CSS = _css.group(0)

# Estilos exclusivos deste painel (heatmap, setas de tendencia, KPI com delta)
CSS_EXTRA = """<style>
.trend{font-family:'IBM Plex Mono',monospace; font-weight:600; font-size:12px;}
.trend.up{color:var(--coral);}     /* reprovacao subindo = ruim  */
.trend.down{color:var(--teal);}    /* reprovacao caindo  = bom   */
.trend.flat{color:var(--muted);}
.kpi .kpi-delta{font-size:12px; font-weight:600; margin-top:3px; font-family:'IBM Plex Mono',monospace;}
.kpi .kpi-delta.good{color:var(--teal);}
.kpi .kpi-delta.bad{color:var(--coral);}
.kpi .kpi-delta.flat{color:var(--muted);}
.score-bar{display:inline-block; height:7px; border-radius:4px; background:var(--line-soft); width:58px; vertical-align:middle; overflow:hidden;}
.score-bar span{display:block; height:100%; border-radius:4px;}
.grid-2c{grid-template-columns:1fr 1.4fr;}
.kpi-list{display:flex; flex-direction:column; gap:7px;}
.kpi-list .kl-item{display:flex; justify-content:space-between; gap:10px; font-size:12.5px; padding:6px 9px; border:1px solid var(--line-soft); border-radius:8px; background:#fbfcfe;}
.kpi-list .kl-item b{font-family:'IBM Plex Mono',monospace;}

/* ---------- Bloco "como o score e calculado" ---------- */
details.metodo{border:1px solid var(--line); border-radius:var(--radius); background:var(--card); box-shadow:var(--shadow); overflow:hidden;}
details.metodo>summary{
  cursor:pointer; padding:13px 18px; font-size:13px; font-weight:700; color:var(--ink-soft);
  list-style:none; display:flex; align-items:center; gap:8px; user-select:none;
}
details.metodo>summary::-webkit-details-marker{display:none;}
details.metodo>summary::before{content:"B8"; color:var(--teal); font-size:11px; transition:transform .15s;}
details.metodo[open]>summary::before{transform:rotate(90deg);}
details.metodo>summary:hover{background:var(--teal-soft);}
details.metodo .metodo-body{padding:2px 18px 18px; border-top:1px solid var(--line-soft);}
details.metodo p{font-size:12.5px; color:var(--ink-soft); line-height:1.6; margin:12px 0 0;}
details.metodo p.nota{color:var(--muted); font-size:12px;}
table.criterios{width:100%; border-collapse:collapse; font-size:12.5px; margin-top:12px;}
table.criterios th{text-align:left; padding:7px 10px; border-bottom:2px solid var(--line); color:var(--ink-soft); font-weight:700;}
table.criterios td{padding:7px 10px; border-bottom:1px solid var(--line-soft); vertical-align:top;}
table.criterios td.pts{white-space:nowrap; width:58px; font-family:'IBM Plex Mono',monospace; font-weight:700; color:var(--coral);}
table.criterios tr.total td{border-bottom:none; font-weight:700; padding-top:10px;}
.faixas{display:flex; gap:10px; flex-wrap:wrap; margin-top:14px;}
.faixa{flex:1; min-width:150px; border:1px solid var(--line-soft); border-radius:9px; padding:9px 12px; background:#fbfcfe;}
.faixa .fx-n{font-family:'IBM Plex Mono',monospace; font-weight:700; font-size:14px;}
.faixa.ok .fx-n{color:var(--teal);} .faixa.med .fx-n{color:var(--amber);} .faixa.bad .fx-n{color:var(--coral);}
.faixa .fx-d{font-size:11.5px; color:var(--muted); margin-top:2px;}
</style>"""


HTML_HEAD = """<!DOCTYPE html>
<html lang="pt-BR">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>Dashboard Histórico · Desempenho Acadêmico</title>
<link rel="preconnect" href="https://fonts.googleapis.com">
<link href="https://fonts.googleapis.com/css2?family=Space+Grotesk:wght@500;600;700&family=Inter:wght@400;500;600;700&family=IBM+Plex+Mono:wght@500;600&display=swap" rel="stylesheet">
<script src="https://cdnjs.cloudflare.com/ajax/libs/plotly.js/2.27.0/plotly.min.js"></script>
"""

HTML_BODY = """</head>
<body>
<div class="app">

  <!-- ===================== HEADER ===================== -->
  <div class="header">
    <div class="header-top">
      <div class="header-title-block">
        <span class="eyebrow"><span class="dot"></span>Coordenação de curso · Série histórica</span>
        <h1 id="dashTitle">Dashboard Histórico de Desempenho Acadêmico</h1>
        <p class="subtitle">Evolução de aprovação, reprovação e abandono ao longo dos semestres</p>
      </div>
      <div class="header-controls">
        <div class="control-group">
          <label for="semDe">De</label>
          <select id="semDe"></select>
        </div>
        <div class="control-group">
          <label for="semAte">Até</label>
          <select id="semAte"></select>
        </div>
        <button class="btn btn-ghost" id="btnLimpar">Restaurar período</button>
      </div>
    </div>
    <div class="chip-bar" id="chipBar"></div>
  </div>

  <!-- ===================== TABS ===================== -->
  <div class="tabs-wrap">
    <button class="tab-btn active" data-tab="geral">Panorama</button>
    <button class="tab-btn" data-tab="disciplinas">Disciplinas</button>
    <button class="tab-btn" data-tab="alunos">Alunos</button>
  </div>

  <!-- ===================== PAINEL: PANORAMA ===================== -->
  <div class="tab-panel" id="panel-geral">

    <div class="section">
      <div class="section-head">
        <h2>Indicadores do último semestre do período</h2>
        <span class="hint" id="kpiRef"></span>
      </div>
      <div class="grid grid-kpi" id="kpiGrid"></div>
    </div>

    <div class="section">
      <div class="grid grid-2b">
        <div class="card">
          <h3>Evolução das taxas</h3>
          <p class="card-sub">Percentuais sobre o total de inscrições do semestre.</p>
          <div id="chartTaxas" class="plot"></div>
        </div>
        <div class="card">
          <h3>Média das notas e CR médio</h3>
          <p class="card-sub">Média ponderada pelas inscrições; CR médio de todos os alunos ativos.</p>
          <div id="chartMediaCr" class="plot"></div>
        </div>
      </div>
    </div>

    <div class="section">
      <div class="grid grid-2b">
        <div class="card">
          <h3>Volume por semestre</h3>
          <div id="chartVolume" class="plot"></div>
        </div>
        <div class="card">
          <h3>Alunos ativos e carga média</h3>
          <div id="chartAlunosCarga" class="plot"></div>
        </div>
      </div>
    </div>

    <div class="section">
      <div class="grid grid-2b">
        <div class="card">
          <h3>Não-retorno entre semestres</h3>
          <p class="card-sub">Alunos presentes num semestre e ausentes no seguinte. <b>Inclui formandos</b> — leia como limite superior da evasão.</p>
          <div id="chartEvasao" class="plot"></div>
        </div>
        <div class="card">
          <h3>Distribuição do CR por semestre</h3>
          <div id="chartCrBox" class="plot"></div>
        </div>
      </div>
    </div>

    <div class="section">
      <div class="section-head">
        <h2>Leitura rápida do período</h2>
        <span class="hint">Comparação entre o primeiro e o último semestre selecionados</span>
      </div>
      <div class="card">
        <div class="grid grid-3" id="leituraRapida"></div>
      </div>
    </div>

  </div>

  <!-- ===================== PAINEL: DISCIPLINAS ===================== -->
  <div class="tab-panel hidden" id="panel-disciplinas">

    <div class="section">
      <div class="section-head">
        <h2>Disciplinas que exigem atenção</h2>
        <span class="hint">Score combina reprovação, abandono, volume e tendência — apoio à análise, não diagnóstico</span>
      </div>
      <div class="card">
        <div class="row-flex" style="margin-bottom:12px;">
          <label style="font-size:12px; color:var(--muted);">Mínimo de inscritos no período:</label>
          <select id="minInscritos" class="small-select">
            <option value="0">Sem mínimo</option>
            <option value="20" selected>20</option>
            <option value="50">50</option>
            <option value="100">100</option>
          </select>
          <span class="hint" id="discFiltroInfo"></span>
        </div>
        <div class="attn-list" id="discAtencao"></div>
      </div>
    </div>

    <div class="section">
      <details class="metodo" open>
        <summary>Como o score de criticidade da disciplina é calculado</summary>
        <div class="metodo-body">
          <p>Cada disciplina recebe pontos por critério. Os critérios são somados porque
             nenhum deles, sozinho, identifica um problema: uma reprovação de 60% numa turma
             de 8 alunos é ruído, e uma disciplina estável em 45% há sete semestres é um
             problema diferente de outra que saiu de 20% para 45%.</p>
          <table class="criterios">
            <thead><tr><th>Pontos</th><th>Critério</th><th>Por quê</th></tr></thead>
            <tbody>
              <tr><td class="pts">+2</td><td>Taxa de reprovação no período &ge; 50%</td><td rowspan="2">Reprovação acumulada de todos os semestres do período, sobre o total de inscrições.</td></tr>
              <tr><td class="pts">+1</td><td>Taxa de reprovação entre 35% e 50%</td></tr>
              <tr><td class="pts">+1</td><td>Taxa de abandono &ge; 20%</td><td>Nota final zero ou reprovação por frequência — sinaliza desistência, não dificuldade.</td></tr>
              <tr><td class="pts">+1</td><td>Volume de reprovações no quartil superior do curso</td><td>Separa impacto de taxa: 45% em 200 alunos afeta mais gente que 70% em 12.</td></tr>
              <tr><td class="pts">+2</td><td>Tendência de piora &ge; +5 pp por semestre</td><td rowspan="2">Inclinação da reta de mínimos quadrados da taxa de reprovação ao longo dos semestres. Exige no mínimo 3 semestres.</td></tr>
              <tr><td class="pts">+1</td><td>Tendência de piora entre +2 e +5 pp por semestre</td></tr>
              <tr><td class="pts">+1</td><td>Reprovação acima de 50% na maioria dos semestres ofertados</td><td>Distingue o problema crônico do semestre ruim isolado. Exige 3+ semestres.</td></tr>
              <tr class="total"><td class="pts">7</td><td colspan="2">Máximo possível</td></tr>
            </tbody>
          </table>
          <div class="faixas">
            <div class="faixa ok"><div class="fx-n">0 a 2</div><div class="fx-d">Sem destaque — não aparece na lista de atenção</div></div>
            <div class="faixa med"><div class="fx-n">3 a 4</div><div class="fx-d">Atenção (faixa âmbar na lista)</div></div>
            <div class="faixa bad"><div class="fx-n">5 a 7</div><div class="fx-d">Crítica (faixa vermelha na lista)</div></div>
          </div>
          <p class="nota">Disciplinas abaixo do mínimo de inscritos selecionado acima ficam de fora de
             todas as listas e rankings desta aba. A tendência não é calculada em períodos com menos de
             3 semestres — nesse caso o score sai mais baixo do que seria, e o painel avisa.
             O score é apoio à leitura dos dados, não um diagnóstico automático: ele não enxerga
             pré-requisito mal posicionado, troca de docente, mudança de ementa nem tamanho de turma.</p>
        </div>
      </details>
    </div>

    <div class="section">
      <div class="grid grid-2b">
        <div class="card">
          <h3>Crítica x piorando</h3>
          <p class="card-sub">Eixo X: taxa de reprovação do período. Eixo Y: tendência (pontos percentuais por semestre). O quadrante superior direito é o mais preocupante.</p>
          <div id="chartQuadrantes" class="plot tall"></div>
        </div>
        <div class="card">
          <h3>Maiores taxas de reprovação</h3>
          <div class="row-flex" style="margin-bottom:6px;">
            <select id="rankTop" class="small-select">
              <option value="10">Top 10</option>
              <option value="15" selected>Top 15</option>
              <option value="25">Top 25</option>
            </select>
            <select id="rankMetrica" class="small-select">
              <option value="taxaReprovacao">Taxa de reprovação</option>
              <option value="reprovados">Nº de reprovações</option>
              <option value="taxaAbandono">Taxa de abandono</option>
              <option value="slope">Piora mais acelerada</option>
            </select>
          </div>
          <div id="chartRank" class="plot tall"></div>
        </div>
      </div>
    </div>

    <div class="section">
      <div class="card">
        <h3>Mapa de calor — taxa de reprovação por semestre</h3>
        <p class="card-sub">Disciplinas com maior volume de inscrições no período. Células vazias = disciplina não ofertada naquele semestre.</p>
        <div id="chartHeatmap" class="plot" style="height:520px;"></div>
      </div>
    </div>

    <div class="section">
      <div class="section-head">
        <h2>Tabela de disciplinas</h2>
        <span class="hint">Clique numa linha para ver a série histórica da disciplina</span>
      </div>
      <div class="card">
        <div class="table-toolbar">
          <input type="text" id="discSearch" class="search-box" placeholder="Pesquisar disciplina...">
          <button class="btn-link" id="discExport">Exportar (CSV)</button>
        </div>
        <div id="discTableWrap"></div>
        <div class="table-foot">
          <span id="discTableInfo"></span>
          <div class="pager" id="discPager"></div>
        </div>
      </div>
    </div>

    <div class="section">
      <div class="card">
        <h3 id="discDetalheTitulo">Série histórica da disciplina</h3>
        <div id="chartDiscSerie" class="plot"></div>
      </div>
    </div>

  </div>

  <!-- ===================== PAINEL: ALUNOS ===================== -->
  <div class="tab-panel hidden" id="panel-alunos">

    <div class="section">
      <div class="section-head">
        <h2>Alunos em trajetória de risco</h2>
        <span class="hint">Score combina CR, aprovação, abandonos, tendência e inatividade</span>
      </div>
      <div class="card">
        <div class="attn-list" id="alunoAtencao"></div>
      </div>
    </div>

    <div class="section">
      <details class="metodo" open>
        <summary>Como o score de risco do aluno é calculado</summary>
        <div class="metodo-body">
          <p>Mesma lógica da aba de disciplinas: pontos somados por critério, dentro do período
             selecionado no cabeçalho. Um CR baixo no primeiro semestre não diz o mesmo que um CR
             baixo depois de quatro — por isso a trajetória pesa tanto quanto o valor atual.</p>
          <table class="criterios">
            <thead><tr><th>Pontos</th><th>Critério</th><th>Por quê</th></tr></thead>
            <tbody>
              <tr><td class="pts">+2</td><td>Taxa de aprovação acumulada &lt; 50%</td><td rowspan="2">Disciplinas aprovadas sobre inscritas, somando todos os semestres do período.</td></tr>
              <tr><td class="pts">+1</td><td>Taxa de aprovação entre 50% e 70%</td></tr>
              <tr><td class="pts">+2</td><td>CR atual &lt; 4</td><td rowspan="2">Coeficiente de Rendimento do semestre mais recente em que o aluno teve inscrições.</td></tr>
              <tr><td class="pts">+1</td><td>CR atual entre 4 e 6</td></tr>
              <tr><td class="pts">+1</td><td>CR em queda de 0,3 ponto ou mais por semestre</td><td>Inclinação da reta de mínimos quadrados do CR. Pega quem ainda tem CR aceitável mas está caindo.</td></tr>
              <tr><td class="pts">+1</td><td>3 ou mais abandonos no período</td><td>Nota zero ou reprovação por frequência — padrão de desistência, não de dificuldade.</td></tr>
              <tr><td class="pts">+1</td><td>Média abaixo de 6 em metade ou mais dos semestres</td><td>Dificuldade persistente, e não um semestre ruim isolado. Exige 2+ semestres.</td></tr>
              <tr><td class="pts">+1</td><td>Sem inscrições no último semestre do período</td><td>Possível evasão — <b>mas veja a ressalva abaixo</b>.</td></tr>
              <tr class="total"><td class="pts">8</td><td colspan="2">Máximo possível</td></tr>
            </tbody>
          </table>
          <div class="faixas">
            <div class="faixa ok"><div class="fx-n">0 a 2</div><div class="fx-d">Sem destaque</div></div>
            <div class="faixa med"><div class="fx-n">3 a 4</div><div class="fx-d">Atenção — corte do filtro "apenas em risco" na tabela; a partir de 4 entra na lista acima</div></div>
            <div class="faixa bad"><div class="fx-n">5 a 8</div><div class="fx-d">Crítico — faixa vermelha na lista acima</div></div>
          </div>
          <p class="nota"><b>Ressalva importante sobre a inatividade:</b> o resumo não registra formatura,
             então quem concluiu o curso aparece como "inativo" igual a quem evadiu. Esse critério vale
             1 ponto de 8 justamente por isso — ele não define risco sozinho, e a data em que o aluno
             parou aparece no detalhe de cada linha.</p>
          <p class="nota">O CR vem do rodapé do boletim e é um valor único por aluno em cada semestre.
             Alunos ingressantes costumam ter CR 0 no primeiro semestre, o que infla o score deles;
             confira sempre a trajetória individual antes de agir sobre um nome da lista.</p>
        </div>
      </details>
    </div>

    <div class="section">
      <div class="grid grid-2b">
        <div class="card">
          <h3>CR atual x taxa de aprovação</h3>
          <p class="card-sub">Cor indica a tendência do CR ao longo dos semestres: vermelho cai, verde sobe.</p>
          <div id="chartScatterAlunos" class="plot tall"></div>
        </div>
        <div class="card">
          <h3>Composição do risco</h3>
          <p class="card-sub">Quantos alunos acionam cada critério no período selecionado.</p>
          <div id="chartCriterios" class="plot tall"></div>
        </div>
      </div>
    </div>

    <div class="section">
      <div class="section-head">
        <h2>Tabela de alunos</h2>
        <span class="hint">Clique numa linha para ver a trajetória do aluno</span>
      </div>
      <div class="card">
        <div class="table-toolbar">
          <input type="text" id="alunoSearch" class="search-box" placeholder="Pesquisar aluno ou matrícula...">
          <div class="row-flex">
            <label style="font-size:12px; color:var(--muted);">Mostrar:</label>
            <select id="alunoFiltro" class="small-select">
              <option value="todos">Todos</option>
              <option value="risco" selected>Apenas em risco (score ≥ 3)</option>
              <option value="inativos">Apenas inativos no último semestre</option>
            </select>
            <button class="btn-link" id="alunoExport">Exportar (CSV)</button>
          </div>
        </div>
        <div id="alunoTableWrap"></div>
        <div class="table-foot">
          <span id="alunoTableInfo"></span>
          <div class="pager" id="alunoPager"></div>
        </div>
      </div>
    </div>

    <div class="section">
      <div class="card">
        <h3 id="alunoDetalheTitulo">Trajetória do aluno</h3>
        <div id="chartAlunoSerie" class="plot"></div>
      </div>
    </div>

  </div>

  <div class="status-strip">
    <span id="statusSemestres">—</span>
    <span id="statusRegistros">—</span>
  </div>

</div>
"""


# ----------------------------------------------------------------------
# Logica do dashboard (JavaScript)
# ----------------------------------------------------------------------
DASHBOARD_JS = r"""/* ==================================================================
   DASHBOARD HISTORICO — varios semestres
     RAW_DISC / RAW_ALUNOS -> abas do ResumoSemestres.xlsx
     STATE                  -> periodo selecionado + estado de UI
     aggregate*()           -> consolidacoes por disciplina / aluno / semestre
     score*()               -> indices de criticidade e risco
   ================================================================== */

(function () {
"use strict";

/* ---------- 0. FORMATADORES ---------- */
const fmtNum = (v, dec = 1) => (v === null || v === undefined || Number.isNaN(v))
  ? "—" : Number(v).toLocaleString("pt-BR", { minimumFractionDigits: dec, maximumFractionDigits: dec });
const fmtInt = (v) => (v === null || v === undefined || Number.isNaN(v))
  ? "—" : Number(v).toLocaleString("pt-BR");
const fmtPct = (v, dec = 1) => (v === null || v === undefined || Number.isNaN(v))
  ? "—" : Number(v * 100).toLocaleString("pt-BR", { minimumFractionDigits: dec, maximumFractionDigits: dec }) + "%";
// Pontos percentuais por semestre, sempre com sinal explicito
const fmtPp = (v, dec = 1) => (v === null || v === undefined || Number.isNaN(v))
  ? "—" : (v >= 0 ? "+" : "") + Number(v).toLocaleString("pt-BR", { minimumFractionDigits: dec, maximumFractionDigits: dec }) + " pp/sem";
const norm = (s) => s === null || s === undefined ? "" :
  String(s).normalize("NFD").replace(/[̀-ͯ]/g, "").trim().toUpperCase().replace(/\s+/g, " ");

/* ---------- 1. PALETA / PLOTLY ---------- */
const COLOR_TEAL = "#0f8a7e", COLOR_CORAL = "#c8483c", COLOR_AMBER = "#c8842a";
const COLOR_VIOLET = "#5b5bd6", COLOR_NAVY = "#152a4d";
const PLOTLY_CONFIG = { responsive: true, displaylogo: false,
  modeBarButtonsToRemove: ["lasso2d", "select2d", "autoScale2d"] };

function baseLayout(extra) {
  return Object.assign({
    margin: { t: 12, r: 14, b: 44, l: 52 },
    font: { family: "Inter, sans-serif", size: 11.5, color: "#3a4657" },
    paper_bgcolor: "rgba(0,0,0,0)", plot_bgcolor: "rgba(0,0,0,0)",
    xaxis: { gridcolor: "#edf0f5", zeroline: false },
    yaxis: { gridcolor: "#edf0f5", zeroline: false },
    hoverlabel: { bgcolor: "#152a4d", font: { color: "#fff", size: 11.5 } },
    legend: { orientation: "h", y: -0.18, x: 0 },
  }, extra || {});
}
function emptyState(elId, msg) {
  document.getElementById(elId).innerHTML =
    `<div class="empty-state">${msg || "Sem dados para o período selecionado."}</div>`;
}

/* ---------- 2. DADOS ---------- */
const RAW_DISC = window.__DISC__ || [];
const RAW_ALUNOS = window.__ALUNOS__ || [];
const SEMESTRES = Array.from(new Set(RAW_DISC.map((d) => d.semestre))).sort();

const STATE = {
  de: SEMESTRES[0] || "",
  ate: SEMESTRES[SEMESTRES.length - 1] || "",
  minInscritos: 20,
  activeTab: "geral",
  discSel: null,
  alunoSel: null,
  disc: { search: "", sortKey: "score", sortDir: "desc", page: 1, pageSize: 15 },
  aluno: { search: "", filtro: "risco", sortKey: "score", sortDir: "desc", page: 1, pageSize: 15 },
};

const semestresSelecionados = () => SEMESTRES.filter((s) => s >= STATE.de && s <= STATE.ate);
const discFiltrado = () => RAW_DISC.filter((d) => d.semestre >= STATE.de && d.semestre <= STATE.ate);
const alunosFiltrado = () => RAW_ALUNOS.filter((a) => a.semestre >= STATE.de && a.semestre <= STATE.ate);

/* ---------- 3. ESTATISTICA AUXILIAR ---------- */
// Inclinacao da reta de minimos quadrados de y sobre x (x = indice do semestre).
// Retorna null com menos de 3 pontos: com 2 pontos a "tendencia" seria so a
// diferenca entre eles, ruido demais para orientar decisao.
function slope(xs, ys) {
  const n = xs.length;
  if (n < 3) return null;
  const mx = xs.reduce((a, b) => a + b, 0) / n;
  const my = ys.reduce((a, b) => a + b, 0) / n;
  let num = 0, den = 0;
  for (let i = 0; i < n; i++) { num += (xs[i] - mx) * (ys[i] - my); den += (xs[i] - mx) ** 2; }
  return den === 0 ? null : num / den;
}
function mediana(arr) {
  if (!arr.length) return null;
  const s = [...arr].sort((a, b) => a - b), m = Math.floor(s.length / 2);
  return s.length % 2 ? s[m] : (s[m - 1] + s[m]) / 2;
}

/* ---------- 4. AGREGACAO POR SEMESTRE ---------- */
function resumoPorSemestre() {
  const sems = semestresSelecionados();
  const discBySem = {}, alunosBySem = {};
  discFiltrado().forEach((d) => { (discBySem[d.semestre] = discBySem[d.semestre] || []).push(d); });
  alunosFiltrado().forEach((a) => { (alunosBySem[a.semestre] = alunosBySem[a.semestre] || []).push(a); });

  return sems.map((sem) => {
    const ds = discBySem[sem] || [], as = alunosBySem[sem] || [];
    const inscritos = ds.reduce((t, d) => t + d.inscritos, 0);
    const aprovados = ds.reduce((t, d) => t + d.aprovados, 0);
    const reprovados = ds.reduce((t, d) => t + d.reprovados, 0);
    const abandonos = ds.reduce((t, d) => t + d.abandonos, 0);
    // Media do semestre ponderada pelo tamanho de cada disciplina
    let somaPeso = 0, somaNota = 0;
    ds.forEach((d) => { if (d.media !== null) { somaNota += d.media * d.inscritos; somaPeso += d.inscritos; } });
    const crs = as.map((a) => a.cr).filter((v) => v !== null);
    // Disciplina critica: aprovacao abaixo de 50% com turma nao-trivial
    const criticas = ds.filter((d) => d.inscritos >= 10 && d.aprovados / d.inscritos < 0.5).length;
    return {
      semestre: sem, inscritos, aprovados, reprovados, abandonos,
      taxaAprovacao: inscritos ? aprovados / inscritos : null,
      taxaReprovacao: inscritos ? reprovados / inscritos : null,
      taxaAbandono: inscritos ? abandonos / inscritos : null,
      media: somaPeso ? somaNota / somaPeso : null,
      crMedio: crs.length ? crs.reduce((a, b) => a + b, 0) / crs.length : null,
      crs,
      alunosAtivos: as.length,
      cargaMedia: as.length ? inscritos / as.length : null,
      disciplinasOfertadas: ds.length,
      disciplinasCriticas: criticas,
    };
  });
}

// Alunos presentes num semestre e ausentes no seguinte. Formandos entram na
// conta -- nao ha no resumo como distinguir conclusao de evasao.
function naoRetorno() {
  const sems = semestresSelecionados();
  const porSem = {};
  alunosFiltrado().forEach((a) => { (porSem[a.semestre] = porSem[a.semestre] || new Set()).add(a.matricula); });
  const out = [];
  for (let i = 0; i < sems.length - 1; i++) {
    const atual = porSem[sems[i]] || new Set(), prox = porSem[sems[i + 1]] || new Set();
    let sumiram = 0;
    atual.forEach((m) => { if (!prox.has(m)) sumiram++; });
    out.push({ de: sems[i], para: sems[i + 1], total: atual.size, sumiram,
               taxa: atual.size ? sumiram / atual.size : null });
  }
  return out;
}

/* ---------- 5. AGREGACAO POR DISCIPLINA ---------- */
function agregaDisciplinas() {
  const sems = semestresSelecionados();
  const idx = {}; sems.forEach((s, i) => (idx[s] = i));
  const map = new Map();

  discFiltrado().forEach((d) => {
    if (!map.has(d.codigo)) {
      map.set(d.codigo, { codigo: d.codigo, disciplina: d.disciplina, serie: [],
                          inscritos: 0, aprovados: 0, reprovados: 0, abandonos: 0 });
    }
    const o = map.get(d.codigo);
    o.disciplina = d.disciplina; // fica com a grafia do semestre mais recente
    o.inscritos += d.inscritos; o.aprovados += d.aprovados;
    o.reprovados += d.reprovados; o.abandonos += d.abandonos;
    o.serie.push(d);
  });

  const list = [];
  map.forEach((o) => {
    o.serie.sort((a, b) => a.semestre.localeCompare(b.semestre));
    const xs = o.serie.map((d) => idx[d.semestre]);
    const taxasRep = o.serie.map((d) => d.reprovados / d.inscritos);
    const ultimo = o.serie[o.serie.length - 1];
    const taxaReprovacao = o.inscritos ? o.reprovados / o.inscritos : null;
    const medias = o.serie.map((d) => d.media).filter((m) => m !== null);
    list.push({
      codigo: o.codigo, disciplina: o.disciplina, serie: o.serie,
      semestresOfertada: o.serie.length,
      inscritos: o.inscritos, aprovados: o.aprovados, reprovados: o.reprovados, abandonos: o.abandonos,
      taxaReprovacao,
      taxaAprovacao: o.inscritos ? o.aprovados / o.inscritos : null,
      taxaAbandono: o.inscritos ? o.abandonos / o.inscritos : null,
      media: medias.length ? medias.reduce((a, b) => a + b, 0) / medias.length : null,
      // Tendencia em pontos percentuais por semestre
      slope: (() => { const s = slope(xs, taxasRep); return s === null ? null : s * 100; })(),
      taxaUltima: ultimo.reprovados / ultimo.inscritos,
      semestreUltimo: ultimo.semestre,
      // Em quantos semestres a reprovacao passou de 50%
      semestresCriticos: o.serie.filter((d) => d.reprovados / d.inscritos > 0.5).length,
      deltaUltimo: taxaReprovacao === null ? null : (ultimo.reprovados / ultimo.inscritos) - taxaReprovacao,
    });
  });
  const corteVolume = quartilSuperior(list.map((d) => d.reprovados));
  list.forEach((d) => Object.assign(d, scoreDisciplina(d, corteVolume)));
  return list;
}

/* Score de criticidade da disciplina (0 a 7 pontos):
     +2 taxa de reprovacao >= 50%   | +1 se >= 35%
     +1 taxa de abandono >= 20%
     +1 volume de reprovados no quartil superior do curso
     +2 tendencia de piora >= 5 pp/semestre | +1 se >= 2 pp/semestre
     +1 reprovacao > 50% na maioria dos semestres ofertados
   O score e apoio a leitura: nenhuma disciplina e "ruim" por um criterio so.
   ATENCAO: estes cortes estao descritos para o usuario no bloco <details
   class="metodo"> da aba Disciplinas -- mexeu aqui, atualize la tambem. */
function scoreDisciplina(d, corteVolume) {
  const motivos = [];
  let pontos = 0;
  if (d.taxaReprovacao >= 0.5) { pontos += 2; motivos.push(`reprovação de ${fmtPct(d.taxaReprovacao)}`); }
  else if (d.taxaReprovacao >= 0.35) { pontos += 1; motivos.push(`reprovação de ${fmtPct(d.taxaReprovacao)}`); }
  if (d.taxaAbandono >= 0.2) { pontos += 1; motivos.push(`abandono de ${fmtPct(d.taxaAbandono)}`); }
  if (d.reprovados >= corteVolume) { pontos += 1; motivos.push(`${fmtInt(d.reprovados)} reprovações no período`); }
  if (d.slope !== null && d.slope >= 5) { pontos += 2; motivos.push(`piorando ${fmtPp(d.slope)}`); }
  else if (d.slope !== null && d.slope >= 2) { pontos += 1; motivos.push(`piorando ${fmtPp(d.slope)}`); }
  if (d.semestresOfertada >= 3 && d.semestresCriticos > d.semestresOfertada / 2) {
    pontos += 1; motivos.push(`acima de 50% em ${d.semestresCriticos} de ${d.semestresOfertada} semestres`);
  }
  return { score: pontos, motivos, nivel: pontos >= 5 ? "crit" : pontos >= 3 ? "alta" : "" };
}
function quartilSuperior(valores) {
  const s = [...valores].sort((a, b) => a - b);
  return s[Math.floor(s.length * 0.75)] || 0;
}

/* ---------- 6. AGREGACAO POR ALUNO ---------- */
function agregaAlunos() {
  const sems = semestresSelecionados();
  const ultimoSem = sems[sems.length - 1];
  const idx = {}; sems.forEach((s, i) => (idx[s] = i));
  const map = new Map();

  alunosFiltrado().forEach((a) => {
    if (!map.has(a.matricula)) {
      map.set(a.matricula, { matricula: a.matricula, nome: a.nome, serie: [] });
    }
    const o = map.get(a.matricula);
    o.nome = a.nome;
    o.serie.push(a);
  });

  const list = [];
  map.forEach((o) => {
    o.serie.sort((a, b) => a.semestre.localeCompare(b.semestre));
    const inscritas = o.serie.reduce((t, a) => t + a.inscritas, 0);
    const aprovadas = o.serie.reduce((t, a) => t + a.aprovadas, 0);
    const reprovadas = o.serie.reduce((t, a) => t + a.reprovadas, 0);
    const abandonos = o.serie.reduce((t, a) => t + a.abandonos, 0);
    const ultimo = o.serie[o.serie.length - 1];
    const crs = o.serie.map((a) => a.cr).filter((v) => v !== null);
    const xsCr = o.serie.map((a, i) => i).filter((i) => o.serie[i].cr !== null);
    const medias = o.serie.map((a) => a.media).filter((v) => v !== null);
    const cargas = o.serie.map((a) => a.inscritas);
    list.push({
      matricula: o.matricula, nome: o.nome, serie: o.serie,
      nSemestres: o.serie.length,
      primeiroSemestre: o.serie[0].semestre, ultimoSemestre: ultimo.semestre,
      inscritas, aprovadas, reprovadas, abandonos,
      taxaAprovacao: inscritas ? aprovadas / inscritas : null,
      taxaAbandono: inscritas ? abandonos / inscritas : null,
      crAtual: ultimo.cr,
      slopeCr: slope(xsCr, crs),
      media: medias.length ? medias.reduce((a, b) => a + b, 0) / medias.length : null,
      mediaUltima: ultimo.media,
      semestresRuins: o.serie.filter((a) => a.media !== null && a.media < 6).length,
      cargaUltima: ultimo.inscritas,
      cargaSlope: slope(o.serie.map((a, i) => i), cargas),
      inativo: ultimo.semestre !== ultimoSem,
    });
  });
  list.forEach((a) => Object.assign(a, scoreAluno(a)));
  return list;
}

/* Score de risco do aluno (0 a 8 pontos):
     +2 taxa de aprovacao acumulada < 50%  | +1 se < 70%
     +2 CR atual < 4                        | +1 se < 6
     +1 CR em queda (>= 0,3 ponto por semestre)
     +1 3 ou mais abandonos no periodo
     +1 metade ou mais dos semestres com media < 6
     +1 ausente no ultimo semestre do periodo
   Nenhum criterio isolado define risco -- o corte sugerido e score >= 3.
   ATENCAO: estes cortes estao descritos para o usuario no bloco <details
   class="metodo"> da aba Alunos -- mexeu aqui, atualize la tambem. */
function scoreAluno(a) {
  const motivos = [];
  let pontos = 0;
  if (a.taxaAprovacao !== null && a.taxaAprovacao < 0.5) { pontos += 2; motivos.push(`aprovação de ${fmtPct(a.taxaAprovacao)}`); }
  else if (a.taxaAprovacao !== null && a.taxaAprovacao < 0.7) { pontos += 1; motivos.push(`aprovação de ${fmtPct(a.taxaAprovacao)}`); }
  if (a.crAtual !== null && a.crAtual < 4) { pontos += 2; motivos.push(`CR ${fmtNum(a.crAtual)}`); }
  else if (a.crAtual !== null && a.crAtual < 6) { pontos += 1; motivos.push(`CR ${fmtNum(a.crAtual)}`); }
  if (a.slopeCr !== null && a.slopeCr <= -0.3) { pontos += 1; motivos.push(`CR em queda (${fmtNum(a.slopeCr, 2)}/sem)`); }
  if (a.abandonos >= 3) { pontos += 1; motivos.push(`${a.abandonos} abandonos`); }
  if (a.nSemestres >= 2 && a.semestresRuins >= a.nSemestres / 2) {
    pontos += 1; motivos.push(`média abaixo de 6 em ${a.semestresRuins} de ${a.nSemestres} semestres`);
  }
  if (a.inativo) { pontos += 1; motivos.push(`sem inscrições desde ${a.ultimoSemestre}`); }
  return { score: pontos, motivos, nivel: pontos >= 5 ? "crit" : pontos >= 3 ? "alta" : "" };
}

/* ---------- 7. PANORAMA ---------- */
function renderKpis(resumo) {
  const el = document.getElementById("kpiGrid");
  if (!resumo.length) { el.innerHTML = ""; emptyState("kpiGrid"); return; }
  const cur = resumo[resumo.length - 1], prev = resumo.length > 1 ? resumo[resumo.length - 2] : null;
  document.getElementById("kpiRef").textContent =
    prev ? `${cur.semestre} · variação em relação a ${prev.semestre}` : cur.semestre;

  // maiorEhMelhor diz de que lado da variacao esta a boa noticia
  const kpis = [
    ["Taxa de aprovação", fmtPct(cur.taxaAprovacao), cur.taxaAprovacao, prev && prev.taxaAprovacao, true, "pct", "pos"],
    ["Taxa de reprovação", fmtPct(cur.taxaReprovacao), cur.taxaReprovacao, prev && prev.taxaReprovacao, false, "pct", "neg"],
    ["Taxa de abandono", fmtPct(cur.taxaAbandono), cur.taxaAbandono, prev && prev.taxaAbandono, false, "pct", "neg"],
    ["Média das notas", fmtNum(cur.media), cur.media, prev && prev.media, true, "num", "neutral"],
    ["CR médio", fmtNum(cur.crMedio, 2), cur.crMedio, prev && prev.crMedio, true, "num", "neutral"],
    ["Alunos ativos", fmtInt(cur.alunosAtivos), cur.alunosAtivos, prev && prev.alunosAtivos, true, "int", "neutral"],
    ["Carga média", fmtNum(cur.cargaMedia), cur.cargaMedia, prev && prev.cargaMedia, true, "num", "neutral"],
    ["Disciplinas críticas", fmtInt(cur.disciplinasCriticas), cur.disciplinasCriticas, prev && prev.disciplinasCriticas, false, "int", "neg"],
  ];

  el.innerHTML = kpis.map(([label, valor, atual, anterior, maiorEhMelhor, tipo, cls]) => {
    let delta = "";
    if (anterior !== null && anterior !== undefined && atual !== null && !Number.isNaN(anterior)) {
      const d = atual - anterior;
      const melhor = maiorEhMelhor ? d > 0 : d < 0;
      const texto = tipo === "pct" ? fmtPp(d * 100).replace(" pp/sem", " pp")
                  : tipo === "int" ? (d >= 0 ? "+" : "") + fmtInt(d)
                  : (d >= 0 ? "+" : "") + fmtNum(d, 2);
      const klass = Math.abs(d) < 1e-9 ? "flat" : melhor ? "good" : "bad";
      delta = `<div class="kpi-delta ${klass}">${texto}</div>`;
    }
    return `<div class="card kpi ${cls}">
      <div class="kpi-label">${label}</div>
      <div class="kpi-value num">${valor}</div>
      ${delta}
    </div>`;
  }).join("");
}

function chartTaxas(resumo) {
  if (resumo.length < 2) return emptyState("chartTaxas", "Selecione ao menos dois semestres.");
  document.getElementById("chartTaxas").innerHTML = "";
  const x = resumo.map((r) => r.semestre);
  const linha = (key, nome, cor) => ({
    x, y: resumo.map((r) => r[key]), name: nome, type: "scatter", mode: "lines+markers",
    line: { color: cor, width: 2.5 }, marker: { size: 7, color: cor },
    hovertemplate: `%{x}<br>${nome}: %{y:.1%}<extra></extra>`,
  });
  Plotly.newPlot("chartTaxas", [
    linha("taxaAprovacao", "Aprovação", COLOR_TEAL),
    linha("taxaReprovacao", "Reprovação", COLOR_CORAL),
    linha("taxaAbandono", "Abandono", COLOR_AMBER),
  ], baseLayout({ yaxis: { tickformat: ".0%", gridcolor: "#edf0f5", rangemode: "tozero" } }), PLOTLY_CONFIG);
}

function chartMediaCr(resumo) {
  if (!resumo.length) return emptyState("chartMediaCr");
  document.getElementById("chartMediaCr").innerHTML = "";
  const x = resumo.map((r) => r.semestre);
  Plotly.newPlot("chartMediaCr", [
    { x, y: resumo.map((r) => r.media), name: "Média das notas", type: "scatter", mode: "lines+markers",
      line: { color: COLOR_VIOLET, width: 2.5 }, marker: { size: 7 },
      hovertemplate: "%{x}<br>Média: %{y:.2f}<extra></extra>" },
    { x, y: resumo.map((r) => r.crMedio), name: "CR médio", type: "scatter", mode: "lines+markers",
      line: { color: COLOR_NAVY, width: 2.5, dash: "dot" }, marker: { size: 7 },
      hovertemplate: "%{x}<br>CR médio: %{y:.2f}<extra></extra>" },
  ], baseLayout({ yaxis: { range: [0, 10] } }), PLOTLY_CONFIG);
}

function chartVolume(resumo) {
  if (!resumo.length) return emptyState("chartVolume");
  document.getElementById("chartVolume").innerHTML = "";
  const x = resumo.map((r) => r.semestre);
  Plotly.newPlot("chartVolume", [
    { x, y: resumo.map((r) => r.aprovados), name: "Aprovados", type: "bar", marker: { color: COLOR_TEAL } },
    { x, y: resumo.map((r) => r.reprovados - r.abandonos), name: "Reprovados (sem abandono)", type: "bar", marker: { color: COLOR_AMBER } },
    { x, y: resumo.map((r) => r.abandonos), name: "Abandono", type: "bar", marker: { color: COLOR_CORAL } },
  ], baseLayout({ barmode: "stack", yaxis: { title: "Inscrições" } }), PLOTLY_CONFIG);
}

function chartAlunosCarga(resumo) {
  if (!resumo.length) return emptyState("chartAlunosCarga");
  document.getElementById("chartAlunosCarga").innerHTML = "";
  const x = resumo.map((r) => r.semestre);
  Plotly.newPlot("chartAlunosCarga", [
    { x, y: resumo.map((r) => r.alunosAtivos), name: "Alunos ativos", type: "bar",
      marker: { color: "#cfd8e8" }, hovertemplate: "%{x}<br>Alunos: %{y}<extra></extra>" },
    { x, y: resumo.map((r) => r.cargaMedia), name: "Disciplinas / aluno", yaxis: "y2",
      type: "scatter", mode: "lines+markers", line: { color: COLOR_VIOLET, width: 2.5 },
      hovertemplate: "%{x}<br>Carga média: %{y:.2f}<extra></extra>" },
  ], baseLayout({
    yaxis: { title: "Alunos ativos" },
    yaxis2: { title: "Disciplinas / aluno", overlaying: "y", side: "right", gridcolor: "rgba(0,0,0,0)", rangemode: "tozero" },
  }), PLOTLY_CONFIG);
}

function chartEvasao(dados) {
  if (!dados.length) return emptyState("chartEvasao", "Selecione ao menos dois semestres.");
  document.getElementById("chartEvasao").innerHTML = "";
  Plotly.newPlot("chartEvasao", [{
    x: dados.map((d) => `${d.de} → ${d.para}`), y: dados.map((d) => d.taxa),
    type: "bar", marker: { color: COLOR_CORAL },
    text: dados.map((d) => fmtPct(d.taxa)), textposition: "outside",
    customdata: dados.map((d) => [d.sumiram, d.total]),
    hovertemplate: "%{x}<br>Não retornaram: %{customdata[0]} de %{customdata[1]}<br>Taxa: %{y:.1%}<extra></extra>",
  }], baseLayout({ yaxis: { tickformat: ".0%", rangemode: "tozero" } }), PLOTLY_CONFIG);
}

function chartCrBox(resumo) {
  const comDados = resumo.filter((r) => r.crs.length);
  if (!comDados.length) return emptyState("chartCrBox");
  document.getElementById("chartCrBox").innerHTML = "";
  const traces = comDados.map((r) => ({
    y: r.crs, name: r.semestre, type: "box", boxpoints: false,
    marker: { color: COLOR_NAVY }, line: { width: 1.4 }, fillcolor: "#dbe3f0",
  }));
  Plotly.newPlot("chartCrBox", traces,
    baseLayout({ showlegend: false, yaxis: { title: "CR", range: [0, 10] } }), PLOTLY_CONFIG);
}

function renderLeituraRapida(resumo, disc, alunos) {
  const el = document.getElementById("leituraRapida");
  if (resumo.length < 2) { el.innerHTML = `<div class="empty-state">Selecione ao menos dois semestres.</div>`; return; }
  const ini = resumo[0], fim = resumo[resumo.length - 1];
  const relevantes = elegiveis(disc);
  const piorando = relevantes.filter((d) => d.slope !== null && d.slope >= 2).length;
  const emRisco = alunos.filter((a) => a.score >= 3).length;
  const inativos = alunos.filter((a) => a.inativo).length;
  const dRep = (fim.taxaReprovacao - ini.taxaReprovacao) * 100;
  const dAband = (fim.taxaAbandono - ini.taxaAbandono) * 100;
  const dCr = fim.crMedio - ini.crMedio;

  const blocos = [
    ["Reprovação no período", `${fmtPct(ini.taxaReprovacao)} → ${fmtPct(fim.taxaReprovacao)}`,
     `${fmtPp(dRep).replace(" pp/sem", " pp")} entre ${ini.semestre} e ${fim.semestre}`, dRep <= 0],
    ["Abandono no período", `${fmtPct(ini.taxaAbandono)} → ${fmtPct(fim.taxaAbandono)}`,
     `${fmtPp(dAband).replace(" pp/sem", " pp")} entre ${ini.semestre} e ${fim.semestre}`, dAband <= 0],
    ["CR médio", `${fmtNum(ini.crMedio, 2)} → ${fmtNum(fim.crMedio, 2)}`,
     `${(dCr >= 0 ? "+" : "") + fmtNum(dCr, 2)} no período`, dCr >= 0],
    ["Disciplinas em deterioração", fmtInt(piorando),
     `de ${fmtInt(relevantes.length)} disciplinas com ${STATE.minInscritos}+ inscritos, tendência ≥ +2 pp/semestre`, piorando === 0],
    ["Alunos em risco", fmtInt(emRisco),
     `de ${fmtInt(alunos.length)} alunos no período (score ≥ 3)`, false],
    ["Alunos inativos", fmtInt(inativos),
     `sem inscrições em ${fim.semestre}`, false],
  ];
  el.innerHTML = blocos.map(([label, valor, detalhe, bom]) => `
    <div style="border:1px solid var(--line-soft); border-radius:10px; padding:12px 14px; background:#fbfcfe;">
      <div style="font-size:11px; color:var(--muted); text-transform:uppercase; letter-spacing:.04em; font-weight:600;">${label}</div>
      <div class="num" style="font-size:20px; font-weight:600; margin-top:4px; color:${bom ? "var(--teal)" : "var(--ink)"};">${valor}</div>
      <div style="font-size:11.5px; color:var(--muted); margin-top:3px;">${detalhe}</div>
    </div>`).join("");
}

/* ---------- 8. DISCIPLINAS ---------- */
function elegiveis(disc) {
  return disc.filter((d) => d.inscritos >= STATE.minInscritos);
}

function renderDiscAtencao(disc) {
  const el = document.getElementById("discAtencao");
  const lista = elegiveis(disc).filter((d) => d.score >= 3)
    .sort((a, b) => b.score - a.score || b.reprovados - a.reprovados).slice(0, 12);
  // Com menos de 3 semestres a tendencia nao e calculada, e o score fica
  // mais baixo do que pareceria -- melhor dizer isso do que deixar o numero
  // sugerir que nada esta piorando.
  const aviso = semestresSelecionados().length < 3
    ? " · período curto demais para calcular tendência (mínimo 3 semestres)" : "";
  document.getElementById("discFiltroInfo").textContent =
    `${fmtInt(elegiveis(disc).length)} de ${fmtInt(disc.length)} disciplinas atendem ao mínimo${aviso}`;
  if (!lista.length) { el.innerHTML = `<div class="empty-state">Nenhuma disciplina atingiu o score de atenção no período.</div>`; return; }
  el.innerHTML = lista.map((d) => `
    <div class="attn-item ${d.nivel}">
      <div>
        <div class="attn-name">${d.disciplina} <span class="badge badge-muted">${d.codigo}</span>
          ${d.slope !== null && d.slope >= 2 ? `<span class="badge badge-neg">piorando</span>` : ""}
        </div>
        <div class="attn-detail">${d.motivos.join(" · ")}</div>
      </div>
      <div style="text-align:right; white-space:nowrap;">
        <div class="num" style="font-weight:700; font-size:15px;">${fmtPct(d.taxaReprovacao)}</div>
        <div class="attn-detail">${fmtInt(d.inscritos)} inscritos</div>
      </div>
    </div>`).join("");
}

function chartQuadrantes(disc) {
  const valid = elegiveis(disc).filter((d) => d.slope !== null);
  if (!valid.length) return emptyState("chartQuadrantes", "Sem disciplinas com 3 ou mais semestres no período.");
  document.getElementById("chartQuadrantes").innerHTML = "";
  const maxIns = Math.max(...valid.map((d) => d.inscritos));
  Plotly.newPlot("chartQuadrantes", [{
    x: valid.map((d) => d.taxaReprovacao), y: valid.map((d) => d.slope),
    text: valid.map((d) => d.disciplina), mode: "markers", type: "scatter",
    marker: {
      size: valid.map((d) => 8 + 26 * Math.sqrt(d.inscritos / maxIns)),
      color: valid.map((d) => d.score),
      colorscale: [[0, COLOR_TEAL], [0.5, COLOR_AMBER], [1, COLOR_CORAL]],
      showscale: true, colorbar: { title: "Score", thickness: 12 },
      line: { color: "#fff", width: 1 }, opacity: 0.85,
    },
    customdata: valid.map((d) => [d.inscritos, d.reprovados, d.score, d.codigo]),
    hovertemplate: "<b>%{text}</b> (%{customdata[3]})<br>Reprovação: %{x:.1%}<br>Tendência: %{y:.1f} pp/sem<br>Inscritos: %{customdata[0]}<br>Reprovações: %{customdata[1]}<br>Score: %{customdata[2]}<extra></extra>",
  }], baseLayout({
    xaxis: { title: "Taxa de reprovação no período", tickformat: ".0%", gridcolor: "#edf0f5" },
    yaxis: { title: "Tendência (pp por semestre)", gridcolor: "#edf0f5" },
    shapes: [
      { type: "line", x0: 0.5, x1: 0.5, y0: -30, y1: 30, line: { color: "#c7cede", width: 1.5, dash: "dash" } },
      { type: "line", x0: 0, x1: 1, y0: 0, y1: 0, line: { color: "#c7cede", width: 1.5, dash: "dash" } },
    ],
    margin: { t: 10, r: 10, b: 46, l: 56 },
  }), PLOTLY_CONFIG);
}

function chartRank(disc) {
  const metrica = document.getElementById("rankMetrica").value;
  const top = parseInt(document.getElementById("rankTop").value, 10);
  let valid = elegiveis(disc).filter((d) => d[metrica] !== null);
  if (!valid.length) return emptyState("chartRank", "Sem disciplinas para o filtro atual.");
  valid = valid.sort((a, b) => b[metrica] - a[metrica]).slice(0, top);
  const rev = valid.slice().reverse();
  const ehPct = metrica === "taxaReprovacao" || metrica === "taxaAbandono";
  const rotulo = { taxaReprovacao: "Taxa de reprovação", reprovados: "Reprovações",
                   taxaAbandono: "Taxa de abandono", slope: "Tendência (pp/sem)" }[metrica];
  document.getElementById("chartRank").innerHTML = "";
  Plotly.newPlot("chartRank", [{
    x: rev.map((d) => d[metrica]), y: rev.map((d) => d.disciplina), orientation: "h", type: "bar",
    marker: { color: rev.map((d) => d.score >= 5 ? COLOR_CORAL : d.score >= 3 ? COLOR_AMBER : COLOR_TEAL) },
    text: rev.map((d) => ehPct ? fmtPct(d[metrica]) : metrica === "slope" ? fmtNum(d[metrica]) : fmtInt(d[metrica])),
    textposition: "outside",
    customdata: rev.map((d) => [d.inscritos, d.codigo, fmtPct(d.taxaReprovacao)]),
    hovertemplate: `<b>%{y}</b> (%{customdata[1]})<br>${rotulo}: %{text}<br>Inscritos: %{customdata[0]}<br>Reprovação: %{customdata[2]}<extra></extra>`,
  }], baseLayout({
    xaxis: { title: rotulo, tickformat: ehPct ? ".0%" : undefined },
    margin: { t: 10, r: 40, b: 40, l: 230 }, showlegend: false,
  }), PLOTLY_CONFIG);
}

function chartHeatmap(disc) {
  const sems = semestresSelecionados();
  const top = elegiveis(disc).sort((a, b) => b.inscritos - a.inscritos).slice(0, 22);
  if (!top.length || sems.length < 2) return emptyState("chartHeatmap", "Selecione ao menos dois semestres.");
  document.getElementById("chartHeatmap").innerHTML = "";
  const ordenadas = top.slice().sort((a, b) => a.taxaReprovacao - b.taxaReprovacao);
  const z = ordenadas.map((d) => {
    const porSem = {}; d.serie.forEach((s) => (porSem[s.semestre] = s.reprovados / s.inscritos));
    return sems.map((s) => (s in porSem ? porSem[s] : null));
  });
  const txt = ordenadas.map((d) => {
    const porSem = {}; d.serie.forEach((s) => (porSem[s.semestre] = s));
    return sems.map((s) => (s in porSem ? `${fmtPct(porSem[s].reprovados / porSem[s].inscritos)} · ${porSem[s].inscritos} inscritos` : "não ofertada"));
  });
  Plotly.newPlot("chartHeatmap", [{
    z, x: sems, y: ordenadas.map((d) => d.disciplina), type: "heatmap",
    colorscale: [[0, "#e3f5f2"], [0.35, "#faf0dd"], [0.7, "#f3b4a8"], [1, COLOR_CORAL]],
    zmin: 0, zmax: 1, hoverongaps: false,
    colorbar: { title: "Reprov.", tickformat: ".0%", thickness: 12 },
    text: txt, hovertemplate: "<b>%{y}</b><br>%{x}<br>%{text}<extra></extra>",
    xgap: 2, ygap: 2,
  }], baseLayout({ margin: { t: 10, r: 10, b: 40, l: 230 } }), PLOTLY_CONFIG);
}

function chartDiscSerie(codigo, disc) {
  const d = disc.find((x) => x.codigo === codigo) || elegiveis(disc).sort((a, b) => b.score - a.score)[0];
  if (!d) return emptyState("chartDiscSerie", "Selecione uma disciplina na tabela.");
  STATE.discSel = d.codigo;
  document.getElementById("discDetalheTitulo").textContent = `Série histórica · ${d.disciplina} (${d.codigo})`;
  document.getElementById("chartDiscSerie").innerHTML = "";
  const x = d.serie.map((s) => s.semestre);
  Plotly.newPlot("chartDiscSerie", [
    { x, y: d.serie.map((s) => s.inscritos), name: "Inscritos", type: "bar",
      marker: { color: "#cfd8e8" }, yaxis: "y2", hovertemplate: "%{x}<br>Inscritos: %{y}<extra></extra>" },
    { x, y: d.serie.map((s) => s.reprovados / s.inscritos), name: "Reprovação", type: "scatter",
      mode: "lines+markers", line: { color: COLOR_CORAL, width: 2.5 }, marker: { size: 8 },
      hovertemplate: "%{x}<br>Reprovação: %{y:.1%}<extra></extra>" },
    { x, y: d.serie.map((s) => s.abandonos / s.inscritos), name: "Abandono", type: "scatter",
      mode: "lines+markers", line: { color: COLOR_AMBER, width: 2.5, dash: "dot" }, marker: { size: 7 },
      hovertemplate: "%{x}<br>Abandono: %{y:.1%}<extra></extra>" },
  ], baseLayout({
    yaxis: { title: "Taxa", tickformat: ".0%", rangemode: "tozero" },
    yaxis2: { title: "Inscritos", overlaying: "y", side: "right", gridcolor: "rgba(0,0,0,0)", rangemode: "tozero" },
  }), PLOTLY_CONFIG);
}

/* ---------- 9. ALUNOS ---------- */
function renderAlunoAtencao(alunos) {
  const el = document.getElementById("alunoAtencao");
  const lista = alunos.filter((a) => a.score >= 4)
    .sort((a, b) => b.score - a.score || (a.crAtual || 0) - (b.crAtual || 0)).slice(0, 12);
  if (!lista.length) { el.innerHTML = `<div class="empty-state">Nenhum aluno atingiu o score de atenção no período.</div>`; return; }
  el.innerHTML = lista.map((a) => `
    <div class="attn-item ${a.nivel}">
      <div>
        <div class="attn-name">${a.nome} <span class="badge badge-muted">${a.matricula}</span>
          ${a.inativo ? `<span class="badge badge-neg">inativo</span>` : ""}
        </div>
        <div class="attn-detail">${a.motivos.join(" · ")}</div>
      </div>
      <div style="text-align:right; white-space:nowrap;">
        <div class="num" style="font-weight:700; font-size:15px;">CR ${fmtNum(a.crAtual, 2)}</div>
        <div class="attn-detail">${fmtInt(a.nSemestres)} semestres · ${fmtPct(a.taxaAprovacao)} aprov.</div>
      </div>
    </div>`).join("");
}

function chartScatterAlunos(alunos) {
  const valid = alunos.filter((a) => a.crAtual !== null && a.taxaAprovacao !== null);
  if (!valid.length) return emptyState("chartScatterAlunos");
  document.getElementById("chartScatterAlunos").innerHTML = "";
  Plotly.newPlot("chartScatterAlunos", [{
    x: valid.map((a) => a.crAtual), y: valid.map((a) => a.taxaAprovacao),
    text: valid.map((a) => a.nome), mode: "markers", type: "scatter",
    marker: {
      size: valid.map((a) => 6 + Math.min(a.nSemestres, 8) * 1.4),
      color: valid.map((a) => a.slopeCr === null ? 0 : Math.max(-1, Math.min(1, a.slopeCr))),
      colorscale: [[0, COLOR_CORAL], [0.5, "#cfd8e8"], [1, COLOR_TEAL]],
      cmin: -1, cmax: 1, showscale: true,
      colorbar: { title: "Tend. CR", thickness: 12 }, opacity: 0.75,
      line: { color: "#fff", width: 0.6 },
    },
    customdata: valid.map((a) => [a.matricula, a.nSemestres, a.abandonos, a.score]),
    hovertemplate: "<b>%{text}</b><br>Matrícula: %{customdata[0]}<br>CR: %{x:.2f}<br>Aprovação: %{y:.1%}<br>Semestres: %{customdata[1]}<br>Abandonos: %{customdata[2]}<br>Score de risco: %{customdata[3]}<extra></extra>",
  }], baseLayout({
    xaxis: { title: "CR atual", range: [0, 10] },
    yaxis: { title: "Taxa de aprovação acumulada", tickformat: ".0%", range: [0, 1.02] },
    shapes: [
      { type: "line", x0: 6, x1: 6, y0: 0, y1: 1.02, line: { color: "#c7cede", width: 1.5, dash: "dash" } },
      { type: "line", x0: 0, x1: 10, y0: 0.7, y1: 0.7, line: { color: "#c7cede", width: 1.5, dash: "dash" } },
    ],
    margin: { t: 10, r: 10, b: 44, l: 56 },
  }), PLOTLY_CONFIG);
}

function chartCriterios(alunos) {
  if (!alunos.length) return emptyState("chartCriterios");
  document.getElementById("chartCriterios").innerHTML = "";
  const criterios = [
    ["Aprovação < 70%", (a) => a.taxaAprovacao !== null && a.taxaAprovacao < 0.7],
    ["Aprovação < 50%", (a) => a.taxaAprovacao !== null && a.taxaAprovacao < 0.5],
    ["CR < 6", (a) => a.crAtual !== null && a.crAtual < 6],
    ["CR < 4", (a) => a.crAtual !== null && a.crAtual < 4],
    ["CR em queda", (a) => a.slopeCr !== null && a.slopeCr <= -0.3],
    ["3+ abandonos", (a) => a.abandonos >= 3],
    ["Metade dos semestres com média < 6", (a) => a.nSemestres >= 2 && a.semestresRuins >= a.nSemestres / 2],
    ["Inativo no último semestre", (a) => a.inativo],
  ];
  const dados = criterios.map(([label, fn]) => ({ label, n: alunos.filter(fn).length }))
    .sort((a, b) => a.n - b.n);
  Plotly.newPlot("chartCriterios", [{
    x: dados.map((d) => d.n), y: dados.map((d) => d.label), orientation: "h", type: "bar",
    marker: { color: COLOR_NAVY }, text: dados.map((d) => fmtInt(d.n)), textposition: "outside",
    hovertemplate: "%{y}<br>%{x} alunos<extra></extra>",
  }], baseLayout({ xaxis: { title: "Alunos" }, margin: { t: 10, r: 40, b: 40, l: 240 }, showlegend: false }), PLOTLY_CONFIG);
}

function chartAlunoSerie(matricula, alunos) {
  const a = alunos.find((x) => x.matricula === matricula) || alunos.slice().sort((x, y) => y.score - x.score)[0];
  if (!a) return emptyState("chartAlunoSerie", "Selecione um aluno na tabela.");
  STATE.alunoSel = a.matricula;
  document.getElementById("alunoDetalheTitulo").textContent = `Trajetória · ${a.nome} (${a.matricula})`;
  document.getElementById("chartAlunoSerie").innerHTML = "";
  const x = a.serie.map((s) => s.semestre);
  Plotly.newPlot("chartAlunoSerie", [
    { x, y: a.serie.map((s) => s.inscritas), name: "Inscritas", type: "bar",
      marker: { color: "#cfd8e8" }, yaxis: "y2", hovertemplate: "%{x}<br>Inscritas: %{y}<extra></extra>" },
    { x, y: a.serie.map((s) => s.reprovadas), name: "Reprovadas", type: "bar",
      marker: { color: "#f3b4a8" }, yaxis: "y2", hovertemplate: "%{x}<br>Reprovadas: %{y}<extra></extra>" },
    { x, y: a.serie.map((s) => s.cr), name: "CR", type: "scatter", mode: "lines+markers",
      line: { color: COLOR_NAVY, width: 2.5 }, marker: { size: 8 },
      hovertemplate: "%{x}<br>CR: %{y:.2f}<extra></extra>" },
    { x, y: a.serie.map((s) => s.media), name: "Média do semestre", type: "scatter", mode: "lines+markers",
      line: { color: COLOR_VIOLET, width: 2.5, dash: "dot" }, marker: { size: 7 },
      hovertemplate: "%{x}<br>Média: %{y:.2f}<extra></extra>" },
  ], baseLayout({
    barmode: "group",
    yaxis: { title: "CR / Média", range: [0, 10] },
    yaxis2: { title: "Disciplinas", overlaying: "y", side: "right", gridcolor: "rgba(0,0,0,0)", rangemode: "tozero" },
  }), PLOTLY_CONFIG);
}

/* ---------- 10. TABELAS ---------- */
function sortRows(rows, key, dir) {
  return [...rows].sort((a, b) => {
    let va = a[key], vb = b[key];
    if (va === null || va === undefined) va = -Infinity;
    if (vb === null || vb === undefined) vb = -Infinity;
    if (typeof va === "string") return dir === "asc" ? va.localeCompare(vb, "pt-BR") : vb.localeCompare(va, "pt-BR");
    return dir === "asc" ? va - vb : vb - va;
  });
}
function renderPager(elId, pages, current, onGo) {
  const el = document.getElementById(elId);
  let html = `<button ${current === 1 ? "disabled" : ""} data-p="${current - 1}">‹</button>`;
  for (let p = 1; p <= pages; p++) {
    if (pages > 7 && Math.abs(p - current) > 2 && p !== 1 && p !== pages) {
      if (p === 2 || p === pages - 1) html += `<span style="padding:0 4px;">…</span>`;
      continue;
    }
    html += `<button class="${p === current ? "active" : ""}" data-p="${p}">${p}</button>`;
  }
  html += `<button ${current === pages ? "disabled" : ""} data-p="${current + 1}">›</button>`;
  el.innerHTML = html;
  el.querySelectorAll("button").forEach((b) => b.addEventListener("click", () => onGo(parseInt(b.dataset.p, 10))));
}
// Barra do score, de verde (tranquilo) a vermelho (critico)
function scoreCell(score, max) {
  const pct = Math.min(100, (score / max) * 100);
  const cor = score >= max * 0.7 ? "var(--coral)" : score >= max * 0.4 ? "var(--amber)" : "var(--teal)";
  return `<span class="num" style="font-weight:700; margin-right:6px;">${score}</span>
          <span class="score-bar"><span style="width:${pct}%; background:${cor};"></span></span>`;
}
function trendCell(v) {
  if (v === null) return `<span class="trend flat">—</span>`;
  const klass = v >= 2 ? "up" : v <= -2 ? "down" : "flat";
  const seta = v >= 2 ? "▲" : v <= -2 ? "▼" : "▬";
  return `<span class="trend ${klass}">${seta} ${fmtNum(v)}</span>`;
}

function renderDiscTable(disc) {
  let rows = elegiveis(disc);
  if (STATE.disc.search) {
    const q = norm(STATE.disc.search);
    rows = rows.filter((d) => norm(d.disciplina).includes(q) || norm(d.codigo).includes(q));
  }
  rows = sortRows(rows, STATE.disc.sortKey, STATE.disc.sortDir);
  const total = rows.length;
  const pages = Math.max(1, Math.ceil(total / STATE.disc.pageSize));
  STATE.disc.page = Math.min(STATE.disc.page, pages);
  const start = (STATE.disc.page - 1) * STATE.disc.pageSize;
  const pageRows = rows.slice(start, start + STATE.disc.pageSize);

  const cols = [
    ["codigo", "Código"], ["disciplina", "Disciplina"], ["semestresOfertada", "Sem."],
    ["inscritos", "Inscritos"], ["aprovados", "Aprovados"], ["reprovados", "Reprovados"],
    ["taxaReprovacao", "% Reprov."], ["abandonos", "Abandono?"], ["taxaAbandono", "% Aband."],
    ["slope", "Tendência"], ["media", "Média"], ["score", "Score"],
  ];
  const wrap = document.getElementById("discTableWrap");
  if (!total) {
    wrap.innerHTML = `<div class="empty-state">Nenhuma disciplina encontrada.</div>`;
    document.getElementById("discTableInfo").textContent = "";
    document.getElementById("discPager").innerHTML = ""; return;
  }
  let html = `<table class="data-table"><thead><tr>`;
  cols.forEach(([key, label]) => {
    const sorted = STATE.disc.sortKey === key;
    const arrow = sorted ? (STATE.disc.sortDir === "asc" ? "▲" : "▼") : "▲";
    html += `<th data-key="${key}" class="${sorted ? "sorted" : ""}">${label} <span class="arrow">${arrow}</span></th>`;
  });
  html += `</tr></thead><tbody>`;
  pageRows.forEach((d) => {
    html += `<tr data-cod="${d.codigo}">
      <td class="num">${d.codigo}</td><td>${d.disciplina}</td>
      <td class="num">${fmtInt(d.semestresOfertada)}</td>
      <td class="num">${fmtInt(d.inscritos)}</td><td class="num">${fmtInt(d.aprovados)}</td>
      <td class="num">${fmtInt(d.reprovados)}</td><td class="num">${fmtPct(d.taxaReprovacao)}</td>
      <td class="num">${fmtInt(d.abandonos)}</td><td class="num">${fmtPct(d.taxaAbandono)}</td>
      <td>${trendCell(d.slope)}</td><td class="num">${fmtNum(d.media)}</td>
      <td>${scoreCell(d.score, 7)}</td>
    </tr>`;
  });
  html += `</tbody></table>`;
  wrap.innerHTML = html;

  wrap.querySelectorAll("th").forEach((th) => th.addEventListener("click", () => {
    const key = th.dataset.key;
    if (STATE.disc.sortKey === key) STATE.disc.sortDir = STATE.disc.sortDir === "asc" ? "desc" : "asc";
    else { STATE.disc.sortKey = key; STATE.disc.sortDir = "desc"; }
    renderDiscTable(disc);
  }));
  wrap.querySelectorAll("tbody tr").forEach((tr) => tr.addEventListener("click", () => {
    chartDiscSerie(tr.dataset.cod, disc);
    document.getElementById("chartDiscSerie").scrollIntoView({ behavior: "smooth", block: "center" });
  }));

  document.getElementById("discTableInfo").textContent =
    `Mostrando ${start + 1}–${Math.min(start + STATE.disc.pageSize, total)} de ${total} disciplinas`;
  renderPager("discPager", pages, STATE.disc.page, (p) => { STATE.disc.page = p; renderDiscTable(disc); });
}

function filtraAlunos(alunos) {
  let rows = alunos;
  if (STATE.aluno.filtro === "risco") rows = rows.filter((a) => a.score >= 3);
  else if (STATE.aluno.filtro === "inativos") rows = rows.filter((a) => a.inativo);
  if (STATE.aluno.search) {
    const q = norm(STATE.aluno.search);
    rows = rows.filter((a) => norm(a.nome).includes(q) || String(a.matricula).includes(q));
  }
  return rows;
}

function renderAlunoTable(alunos) {
  let rows = sortRows(filtraAlunos(alunos), STATE.aluno.sortKey, STATE.aluno.sortDir);
  const total = rows.length;
  const pages = Math.max(1, Math.ceil(total / STATE.aluno.pageSize));
  STATE.aluno.page = Math.min(STATE.aluno.page, pages);
  const start = (STATE.aluno.page - 1) * STATE.aluno.pageSize;
  const pageRows = rows.slice(start, start + STATE.aluno.pageSize);

  const cols = [
    ["nome", "Nome"], ["matricula", "Matrícula"], ["nSemestres", "Sem."],
    ["crAtual", "CR atual"], ["slopeCr", "Tend. CR"], ["inscritas", "Inscritas"],
    ["aprovadas", "Aprovadas"], ["reprovadas", "Reprovadas"], ["abandonos", "Abandono?"],
    ["taxaAprovacao", "% Aprov."], ["mediaUltima", "Última média"], ["score", "Risco"],
  ];
  const wrap = document.getElementById("alunoTableWrap");
  if (!total) {
    wrap.innerHTML = `<div class="empty-state">Nenhum aluno encontrado para o filtro atual.</div>`;
    document.getElementById("alunoTableInfo").textContent = "";
    document.getElementById("alunoPager").innerHTML = ""; return;
  }
  let html = `<table class="data-table"><thead><tr>`;
  cols.forEach(([key, label]) => {
    const sorted = STATE.aluno.sortKey === key;
    const arrow = sorted ? (STATE.aluno.sortDir === "asc" ? "▲" : "▼") : "▲";
    html += `<th data-key="${key}" class="${sorted ? "sorted" : ""}">${label} <span class="arrow">${arrow}</span></th>`;
  });
  html += `</tr></thead><tbody>`;
  pageRows.forEach((a) => {
    const tendCr = a.slopeCr === null ? `<span class="trend flat">—</span>`
      : `<span class="trend ${a.slopeCr <= -0.3 ? "up" : a.slopeCr >= 0.3 ? "down" : "flat"}">${a.slopeCr <= -0.3 ? "▼" : a.slopeCr >= 0.3 ? "▲" : "▬"} ${fmtNum(a.slopeCr, 2)}</span>`;
    html += `<tr data-mat="${a.matricula}">
      <td>${a.nome}${a.inativo ? ` <span class="badge badge-neg">inativo</span>` : ""}</td>
      <td class="num">${a.matricula}</td><td class="num">${fmtInt(a.nSemestres)}</td>
      <td class="num">${fmtNum(a.crAtual, 2)}</td><td>${tendCr}</td>
      <td class="num">${fmtInt(a.inscritas)}</td><td class="num">${fmtInt(a.aprovadas)}</td>
      <td class="num">${fmtInt(a.reprovadas)}</td><td class="num">${fmtInt(a.abandonos)}</td>
      <td class="num">${fmtPct(a.taxaAprovacao)}</td><td class="num">${fmtNum(a.mediaUltima)}</td>
      <td>${scoreCell(a.score, 8)}</td>
    </tr>`;
  });
  html += `</tbody></table>`;
  wrap.innerHTML = html;

  wrap.querySelectorAll("th").forEach((th) => th.addEventListener("click", () => {
    const key = th.dataset.key;
    if (STATE.aluno.sortKey === key) STATE.aluno.sortDir = STATE.aluno.sortDir === "asc" ? "desc" : "asc";
    else { STATE.aluno.sortKey = key; STATE.aluno.sortDir = "desc"; }
    renderAlunoTable(alunos);
  }));
  wrap.querySelectorAll("tbody tr").forEach((tr) => tr.addEventListener("click", () => {
    chartAlunoSerie(tr.dataset.mat, alunos);
    document.getElementById("chartAlunoSerie").scrollIntoView({ behavior: "smooth", block: "center" });
  }));

  document.getElementById("alunoTableInfo").textContent =
    `Mostrando ${start + 1}–${Math.min(start + STATE.aluno.pageSize, total)} de ${total} alunos`;
  renderPager("alunoPager", pages, STATE.aluno.page, (p) => { STATE.aluno.page = p; renderAlunoTable(alunos); });
}

/* ---------- 11. CSV ---------- */
function toCsv(rows, columns) {
  const esc = (v) => {
    if (v === null || v === undefined) return "";
    const s = String(v).replace(/"/g, '""');
    return /[;\n"]/.test(s) ? `"${s}"` : s;
  };
  const header = columns.map((c) => c[1]).join(";");
  const lines = rows.map((r) => columns.map((c) => esc(r[c[0]])).join(";"));
  return [header, ...lines].join("\n");
}
function downloadCsv(content, filename) {
  const blob = new Blob(["﻿" + content], { type: "text/csv;charset=utf-8;" });
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url; a.download = filename;
  document.body.appendChild(a); a.click(); document.body.removeChild(a);
  URL.revokeObjectURL(url);
}

/* ---------- 12. ATUALIZACAO ---------- */
function renderChips(resumo, disc, alunos) {
  const el = document.getElementById("chipBar");
  const sems = semestresSelecionados();
  const criticas = elegiveis(disc).filter((d) => d.score >= 5).length;
  const risco = alunos.filter((a) => a.score >= 3).length;
  el.innerHTML = [
    ["Período", `${sems[0] || "—"} → ${sems[sems.length - 1] || "—"}`],
    ["Semestres", fmtInt(sems.length)],
    ["Disciplinas", fmtInt(disc.length)],
    ["Alunos", fmtInt(alunos.length)],
    ["Disciplinas críticas", fmtInt(criticas)],
    ["Alunos em risco", fmtInt(risco)],
  ].map(([k, v]) => `<span class="chip">${k}: <b>${v}</b></span>`).join("");
}

function refreshAll() {
  const resumo = resumoPorSemestre();
  const disc = agregaDisciplinas();
  const alunos = agregaAlunos();

  renderChips(resumo, disc, alunos);

  renderKpis(resumo);
  chartTaxas(resumo); chartMediaCr(resumo); chartVolume(resumo);
  chartAlunosCarga(resumo); chartEvasao(naoRetorno()); chartCrBox(resumo);
  renderLeituraRapida(resumo, disc, alunos);

  renderDiscAtencao(disc); chartQuadrantes(disc); chartRank(disc); chartHeatmap(disc);
  renderDiscTable(disc); chartDiscSerie(STATE.discSel, disc);

  renderAlunoAtencao(alunos); chartScatterAlunos(alunos); chartCriterios(alunos);
  renderAlunoTable(alunos); chartAlunoSerie(STATE.alunoSel, alunos);

  document.getElementById("statusSemestres").textContent =
    `Período: ${STATE.de} a ${STATE.ate} (${semestresSelecionados().length} de ${SEMESTRES.length} semestres)`;
  document.getElementById("statusRegistros").textContent =
    `${fmtInt(discFiltrado().length)} linhas de disciplina · ${fmtInt(alunosFiltrado().length)} linhas de aluno`;

  window.__CACHE__ = { disc, alunos };
}

/* ---------- 13. EVENTOS ---------- */
function preencheSelects() {
  const de = document.getElementById("semDe"), ate = document.getElementById("semAte");
  de.innerHTML = SEMESTRES.map((s) => `<option value="${s}">${s}</option>`).join("");
  ate.innerHTML = SEMESTRES.map((s) => `<option value="${s}">${s}</option>`).join("");
  de.value = STATE.de; ate.value = STATE.ate;
}

function bindEvents() {
  const de = document.getElementById("semDe"), ate = document.getElementById("semAte");
  // Cada handler ja reordena o intervalo antes de chamar (inverter zeraria tudo)
  const aplicaPeriodo = () => {
    STATE.de = de.value; STATE.ate = ate.value;
    STATE.disc.page = 1; STATE.aluno.page = 1;
    refreshAll();
  };
  de.addEventListener("change", () => { if (de.value > ate.value) ate.value = de.value; aplicaPeriodo(); });
  ate.addEventListener("change", () => { if (ate.value < de.value) de.value = ate.value; aplicaPeriodo(); });
  document.getElementById("btnLimpar").addEventListener("click", () => {
    STATE.de = SEMESTRES[0]; STATE.ate = SEMESTRES[SEMESTRES.length - 1];
    de.value = STATE.de; ate.value = STATE.ate;
    STATE.disc.page = 1; STATE.aluno.page = 1;
    refreshAll();
  });

  document.getElementById("minInscritos").addEventListener("change", (e) => {
    STATE.minInscritos = parseInt(e.target.value, 10); STATE.disc.page = 1; refreshAll();
  });
  document.getElementById("rankTop").addEventListener("change", () => chartRank(window.__CACHE__.disc));
  document.getElementById("rankMetrica").addEventListener("change", () => chartRank(window.__CACHE__.disc));

  document.getElementById("discSearch").addEventListener("input", (e) => {
    STATE.disc.search = e.target.value; STATE.disc.page = 1; renderDiscTable(window.__CACHE__.disc);
  });
  document.getElementById("discExport").addEventListener("click", () => {
    downloadCsv(toCsv(elegiveis(window.__CACHE__.disc), [
      ["codigo", "Codigo"], ["disciplina", "Disciplina"], ["semestresOfertada", "SemestresOfertada"],
      ["inscritos", "Inscritos"], ["aprovados", "Aprovados"], ["reprovados", "Reprovados"],
      ["taxaReprovacao", "TaxaReprovacao"], ["abandonos", "Abandono"], ["taxaAbandono", "TaxaAbandono"],
      ["slope", "TendenciaPpPorSemestre"], ["media", "MediaNotaFinal"], ["score", "Score"],
    ]), "disciplinas_historico.csv");
  });

  document.getElementById("alunoSearch").addEventListener("input", (e) => {
    STATE.aluno.search = e.target.value; STATE.aluno.page = 1; renderAlunoTable(window.__CACHE__.alunos);
  });
  document.getElementById("alunoFiltro").addEventListener("change", (e) => {
    STATE.aluno.filtro = e.target.value; STATE.aluno.page = 1; renderAlunoTable(window.__CACHE__.alunos);
  });
  document.getElementById("alunoExport").addEventListener("click", () => {
    downloadCsv(toCsv(filtraAlunos(window.__CACHE__.alunos), [
      ["nome", "Nome"], ["matricula", "Matricula"], ["nSemestres", "Semestres"],
      ["crAtual", "CRAtual"], ["slopeCr", "TendenciaCR"], ["inscritas", "DisciplinasInscritas"],
      ["aprovadas", "DisciplinasAprovadas"], ["reprovadas", "DisciplinasReprovadas"],
      ["abandonos", "Abandono"], ["taxaAprovacao", "TaxaAprovacao"],
      ["mediaUltima", "UltimaMedia"], ["inativo", "Inativo"], ["score", "ScoreRisco"],
    ]), "alunos_historico.csv");
  });

  document.querySelectorAll(".tab-btn").forEach((btn) => btn.addEventListener("click", () => {
    document.querySelectorAll(".tab-btn").forEach((b) => b.classList.remove("active"));
    btn.classList.add("active");
    document.querySelectorAll(".tab-panel").forEach((p) => p.classList.add("hidden"));
    document.getElementById("panel-" + btn.dataset.tab).classList.remove("hidden");
    STATE.activeTab = btn.dataset.tab;
    window.dispatchEvent(new Event("resize")); // forca o Plotly a redimensionar
  }));
}

/* ---------- 14. INICIALIZACAO ---------- */
function init() {
  if (!SEMESTRES.length) {
    document.querySelector(".app").innerHTML =
      `<div class="empty-state" style="margin-top:40px;">Nenhum dado encontrado no arquivo de resumo.</div>`;
    return;
  }
  const titulo = `Dashboard Histórico · ${SEMESTRES[0]} a ${SEMESTRES[SEMESTRES.length - 1]}`;
  document.getElementById("dashTitle").textContent = titulo;
  document.title = titulo;
  preencheSelects();
  bindEvents();
  refreshAll();
}

if (document.readyState === "loading") document.addEventListener("DOMContentLoaded", init);
else init();

})();
"""


def limpa_valor(v):
    """NaN/NaT viram None, para virar "null" em JSON valido."""
    if v is None or (isinstance(v, float) and math.isnan(v)):
        return None
    if pd.isna(v):
        return None
    return v


def le_resumo(caminho_entrada: str):
    """Le as abas Disciplinas e Alunos e devolve as listas ja com os nomes
    de campo usados no JavaScript."""
    disc = pd.read_excel(caminho_entrada, sheet_name="Disciplinas")
    alunos = pd.read_excel(caminho_entrada, sheet_name="Alunos")

    registros_disc = [
        {
            "semestre": str(r["Semestre"]),
            "codigo": str(r["Codigo"]),
            "disciplina": str(r["Disciplina"]),
            "turmas": int(r["Turmas"]) if pd.notna(r.get("Turmas")) else None,
            "inscritos": int(r["Inscritos"]),
            "aprovados": int(r["Aprovados"]),
            "reprovados": int(r["Reprovados"]),
            "abandonos": int(r["Abandono?"]),
            "media": limpa_valor(r.get("MediaNotaFinal")),
        }
        for _, r in disc.iterrows()
    ]

    tem_cr = "CoefRendimento" in alunos.columns
    registros_alunos = [
        {
            "nome": str(r["Nome"]),
            "matricula": str(r["Matricula"]),
            "semestre": str(r["Semestre"]),
            "cr": limpa_valor(r["CoefRendimento"]) if tem_cr else None,
            "inscritas": int(r["DisciplinasInscritas"]),
            "aprovadas": int(r["DisciplinasAprovadas"]),
            "reprovadas": int(r["DisciplinasReprovadas"]),
            "abandonos": int(r["Abandono?"]),
            "media": limpa_valor(r.get("MediaNotaFinal")),
        }
        for _, r in alunos.iterrows()
    ]
    return registros_disc, registros_alunos


def gera_dashboard(caminho_entrada: str, caminho_saida: str):
    registros_disc, registros_alunos = le_resumo(caminho_entrada)

    bloco_final = (
        "<script>\n"
        "window.__DISC__ = " + json.dumps(registros_disc, ensure_ascii=False, default=str) + ";\n"
        "window.__ALUNOS__ = " + json.dumps(registros_alunos, ensure_ascii=False, default=str) + ";\n"
        "</script>\n"
        "<script>\n" + DASHBOARD_JS + "\n</script>\n"
        "</body>\n"
    )

    html = HTML_HEAD + CSS + CSS_EXTRA + HTML_BODY + bloco_final + "</html>\n"

    with open(caminho_saida, "w", encoding="utf-8") as f:
        f.write(html)

    semestres = sorted({r["semestre"] for r in registros_disc})
    print(f"Dashboard gerado: {caminho_saida}")
    print(f"Semestres: {len(semestres)} ({semestres[0]} a {semestres[-1]})")
    print(f"Linhas embutidas: {len(registros_disc)} de disciplina, {len(registros_alunos)} de aluno")


if __name__ == "__main__":
    entrada = sys.argv[1] if len(sys.argv) > 1 else "ResumoSemestres.xlsx"
    saida = sys.argv[2] if len(sys.argv) > 2 else "dashboard_semestres.html"

    if not saida.lower().endswith(".html"):
        saida += ".html"
        print(f"Aviso: a saida deve ser .html. Ajustado para: {saida}")

    gera_dashboard(entrada, saida)
