"""
Gera o dashboard academico interativo (HTML unico, com Plotly.js via CDN)
a partir de um arquivo Excel de notas (aba "Dados").

Uso:
    python gera_dashboard.py [arquivo_entrada.xlsx] [arquivo_saida.html]
    python gera_dashboard.py ProcessaB2026_1 TGH_2026_1.html

Se os caminhos nao forem informados, usa "Teste.xlsx" como entrada e
"dashboard_academico.html" como saida.

O arquivo gerado nao depende de nenhum servidor: os dados sao embutidos
como JSON dentro do proprio HTML e todo o processamento (calculo de
SemestreIngresso/AnoIngresso/NotaFinal/Aprovado, agrupamentos por
disciplina e por aluno, graficos, filtros etc.) acontece no navegador,
em JavaScript puro + Plotly.js.
"""

import sys
import json
import math
import pandas as pd


# ----------------------------------------------------------------------
# Template do HTML (cabecalho, layout, CSS) - o placeholder {{DATA_AND_JS}}
# e substituido pelo bloco <script> com os dados e a logica do dashboard.
# ----------------------------------------------------------------------
HTML_BEFORE_BODY_CLOSE = """<!DOCTYPE html>
<html lang="pt-BR">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>Dashboard de Desempenho Acadêmico</title>
<link rel="preconnect" href="https://fonts.googleapis.com">
<link href="https://fonts.googleapis.com/css2?family=Space+Grotesk:wght@500;600;700&family=Inter:wght@400;500;600;700&family=IBM+Plex+Mono:wght@500;600&display=swap" rel="stylesheet">
<script src="https://cdnjs.cloudflare.com/ajax/libs/plotly.js/2.27.0/plotly.min.js"></script>
<style>
/* ============================================================
   TOKENS
   ============================================================ */
:root{
  --ink:#101826;
  --ink-soft:#3a4657;
  --muted:#6b7a90;
  --line:#e2e6ee;
  --line-soft:#edf0f5;
  --bg:#f3f5f9;
  --card:#ffffff;
  --navy:#152a4d;
  --navy-2:#1f3a68;
  --teal:#0f8a7e;
  --teal-soft:#e3f5f2;
  --coral:#c8483c;
  --coral-soft:#fbeae8;
  --amber:#c8842a;
  --amber-soft:#faf0dd;
  --violet:#5b5bd6;
  --violet-soft:#ececfc;
  --radius:14px;
  --shadow:0 1px 2px rgba(16,24,38,.04), 0 8px 24px -12px rgba(16,24,38,.12);
}

*{box-sizing:border-box;}
html,body{margin:0;padding:0;}
body{
  background:var(--bg);
  color:var(--ink);
  font-family:'Inter',system-ui,sans-serif;
  -webkit-font-smoothing:antialiased;
}
.num{font-family:'IBM Plex Mono',monospace; font-variant-numeric:tabular-nums;}
h1,h2,h3,.display{font-family:'Space Grotesk',sans-serif;}

::selection{background:var(--teal-soft); color:var(--navy);}

button{font-family:inherit;}
select, input{font-family:inherit;}

/* ============================================================
   LAYOUT SHELL
   ============================================================ */
.app{max-width:1440px;margin:0 auto;padding:0 28px 60px;}

/* ---------- Header / "ledger" ribbon ---------- */
.header{
  position:relative;
  margin:0 -28px 0;
  padding:26px 28px 0;
  background:
    linear-gradient(180deg, var(--navy) 0%, var(--navy-2) 100%);
  color:#fff;
  overflow:hidden;
}
.header::after{
  content:"";
  position:absolute; left:0; right:0; bottom:0; height:10px;
  background-image: repeating-linear-gradient(90deg, rgba(255,255,255,.14) 0 1px, transparent 1px 34px);
}
.header-top{
  display:flex; justify-content:space-between; align-items:flex-start; gap:24px;
  flex-wrap:wrap;
  padding-bottom:20px;
}
.header-title-block{display:flex; flex-direction:column; gap:6px; max-width:640px;}
.eyebrow{
  font-family:'IBM Plex Mono',monospace;
  font-size:11.5px; letter-spacing:.14em; text-transform:uppercase;
  color:#9fd8d0; display:flex; align-items:center; gap:8px;
}
.eyebrow .dot{width:6px;height:6px;border-radius:50%;background:#3fd6c2;box-shadow:0 0 0 3px rgba(63,214,194,.25);}
.header h1{font-size:28px; margin:0; font-weight:700; letter-spacing:-.01em; line-height:1.15;}
.header .subtitle{margin:0; color:#c7d2e6; font-size:14.5px; max-width:520px;}

.header-controls{
  display:flex; gap:10px; flex-wrap:wrap; align-items:flex-end;
}
.control-group{display:flex; flex-direction:column; gap:5px;}
.control-group label{font-size:11px; color:#a9b8d1; letter-spacing:.03em; text-transform:uppercase; font-weight:600;}
.control-group select{
  background:rgba(255,255,255,.08);
  border:1px solid rgba(255,255,255,.22);
  color:#fff;
  border-radius:9px;
  padding:8px 12px;
  font-size:13.5px;
  min-width:160px;
  outline:none;
  appearance:none;
  background-image:url("data:image/svg+xml;utf8,<svg xmlns='http://www.w3.org/2000/svg' width='10' height='6'><path d='M0 0 L5 6 L10 0' fill='none' stroke='%23c7d2e6' stroke-width='1.4'/></svg>");
  background-repeat:no-repeat; background-position:right 12px center; padding-right:30px;
}
.control-group select:focus{border-color:#3fd6c2; box-shadow:0 0 0 3px rgba(63,214,194,.25);}
.btn{
  border-radius:9px; padding:8px 14px; font-size:13.5px; font-weight:600;
  cursor:pointer; border:1px solid transparent; transition:.15s ease; white-space:nowrap;
}
.btn:focus-visible{outline:2px solid #3fd6c2; outline-offset:2px;}
.btn-ghost{background:rgba(255,255,255,.06); border-color:rgba(255,255,255,.22); color:#fff;}
.btn-ghost:hover{background:rgba(255,255,255,.16);}
.btn-accent{background:#3fd6c2; color:#08302b;}
.btn-accent:hover{background:#5fe2d0;}
.btn-accent:disabled{opacity:.5; cursor:not-allowed;}

.chip-bar{display:flex; gap:8px; align-items:center; flex-wrap:wrap; padding:14px 0 18px;}
.chip{
  font-size:12px; font-weight:600; color:#dce6f7;
  background:rgba(255,255,255,.09); border:1px solid rgba(255,255,255,.16);
  padding:5px 11px; border-radius:999px; display:flex; align-items:center; gap:6px;
}
.chip b{color:#fff; font-family:'IBM Plex Mono',monospace;}

/* ---------- Tabs ---------- */
.tabs-wrap{
  margin:0 -28px; background:var(--navy-2); padding:0 28px;
  display:flex; gap:2px; overflow-x:auto;
}
.tab-btn{
  background:none; border:none; color:#b7c5de; padding:13px 18px 12px;
  font-size:14px; font-weight:600; cursor:pointer; position:relative; white-space:nowrap;
  border-bottom:3px solid transparent;
}
.tab-btn:hover{color:#fff;}
.tab-btn.active{color:#fff; border-bottom-color:#3fd6c2;}

/* ---------- Filter drawer ---------- */
.filters{
  background:var(--card); border:1px solid var(--line); border-radius:var(--radius);
  margin-top:22px; padding:16px 18px; box-shadow:var(--shadow);
  display:flex; flex-wrap:wrap; gap:14px; align-items:flex-end;
}
.filters .f-title{
  font-size:11px; font-weight:700; letter-spacing:.08em; text-transform:uppercase; color:var(--muted);
  width:100%; display:flex; align-items:center; justify-content:space-between;
}
.f-group{display:flex; flex-direction:column; gap:5px; min-width:150px;}
.f-group label{font-size:11.5px; font-weight:600; color:var(--ink-soft);}
.f-group select, .f-group input{
  border:1px solid var(--line); border-radius:8px; padding:7px 10px; font-size:13px; color:var(--ink);
  background:#fbfcfe;
}
.f-group select:focus, .f-group input:focus{outline:none; border-color:var(--teal); box-shadow:0 0 0 3px var(--teal-soft);}
.f-range{display:flex; gap:6px; align-items:center;}
.f-range input{width:62px;}
.btn-link{background:none; border:none; color:var(--teal); font-weight:600; font-size:12.5px; cursor:pointer; padding:4px;}
.btn-link:hover{text-decoration:underline;}

/* ---------- Sections / Cards ---------- */
.section{margin-top:28px;}
.section-head{display:flex; justify-content:space-between; align-items:baseline; gap:12px; margin-bottom:14px; flex-wrap:wrap;}
.section-head h2{font-size:18px; margin:0; font-weight:700;}
.section-head .hint{font-size:12.5px; color:var(--muted);}

.grid{display:grid; gap:16px;}
.grid-kpi{grid-template-columns:repeat(auto-fit, minmax(168px,1fr));}
.grid-2{grid-template-columns:1.3fr 1fr;}
.grid-2b{grid-template-columns:1fr 1fr;}
.grid-3{grid-template-columns:repeat(3,1fr);}
@media (max-width:980px){ .grid-2, .grid-2b, .grid-3 {grid-template-columns:1fr;} }

.card{
  background:var(--card); border:1px solid var(--line); border-radius:var(--radius);
  padding:18px 18px 14px; box-shadow:var(--shadow);
}
.card h3{font-size:14px; margin:0 0 2px; font-weight:700;}
.card .card-sub{font-size:12px; color:var(--muted); margin:0 0 10px;}

.kpi{padding:16px 16px 14px;}
.kpi .kpi-label{font-size:11.5px; font-weight:600; color:var(--muted); text-transform:uppercase; letter-spacing:.04em;}
.kpi .kpi-value{font-size:26px; font-weight:600; margin-top:6px; letter-spacing:-.01em;}
.kpi .kpi-foot{font-size:11.5px; color:var(--muted); margin-top:4px;}
.kpi.pos .kpi-value{color:var(--teal);}
.kpi.neg .kpi-value{color:var(--coral);}
.kpi.neutral .kpi-value{color:var(--navy);}

.plot{width:100%; height:320px;}
.plot.tall{height:380px;}
.plot.short{height:230px;}

.legend-note{font-size:11.5px; color:var(--muted); margin-top:8px; line-height:1.5;}
.badge{display:inline-block; padding:2px 8px; border-radius:999px; font-size:11px; font-weight:700;}
.badge-pos{background:var(--teal-soft); color:var(--teal);}
.badge-neg{background:var(--coral-soft); color:var(--coral);}
.badge-amber{background:var(--amber-soft); color:var(--amber);}
.badge-violet{background:var(--violet-soft); color:var(--violet);}
.badge-muted{background:var(--line-soft); color:var(--muted);}

/* ---------- Tables ---------- */
.table-toolbar{display:flex; gap:10px; justify-content:space-between; align-items:center; flex-wrap:wrap; margin-bottom:10px;}
.search-box{
  border:1px solid var(--line); border-radius:8px; padding:7px 10px 7px 30px; font-size:13px;
  background:#fbfcfe url("data:image/svg+xml;utf8,<svg xmlns='http://www.w3.org/2000/svg' width='14' height='14' viewBox='0 0 24 24' fill='none' stroke='%236b7a90' stroke-width='2'><circle cx='11' cy='11' r='7'/><line x1='21' y1='21' x2='16.65' y2='16.65'/></svg>") no-repeat 9px center;
  width:220px;
}
table.data-table{width:100%; border-collapse:collapse; font-size:13px;}
table.data-table th{
  text-align:left; padding:9px 10px; border-bottom:2px solid var(--line); cursor:pointer;
  color:var(--ink-soft); font-weight:700; white-space:nowrap; user-select:none;
}
table.data-table th .arrow{opacity:.35; font-size:10px; margin-left:3px;}
table.data-table th.sorted .arrow{opacity:1; color:var(--teal);}
table.data-table td{padding:8px 10px; border-bottom:1px solid var(--line-soft); vertical-align:middle;}
table.data-table tbody tr{cursor:pointer;}
table.data-table tbody tr:hover{background:var(--teal-soft);}
.table-foot{display:flex; justify-content:space-between; align-items:center; margin-top:10px; font-size:12.5px; color:var(--muted);}
.pager{display:flex; gap:6px;}
.pager button{border:1px solid var(--line); background:#fff; border-radius:7px; padding:4px 9px; cursor:pointer; font-size:12.5px;}
.pager button:disabled{opacity:.4; cursor:default;}
.pager button.active{background:var(--navy); color:#fff; border-color:var(--navy);}

/* ---------- Attention list ---------- */
.attn-list{display:flex; flex-direction:column; gap:10px;}
.attn-item{
  display:flex; justify-content:space-between; gap:14px; align-items:center;
  padding:11px 14px; border-radius:10px; border:1px solid var(--line-soft); background:#fbfcfe;
}
.attn-item .attn-name{font-weight:600; font-size:13.5px;}
.attn-item .attn-detail{font-size:12px; color:var(--muted); margin-top:2px;}
.attn-item.crit{border-color:#f2c9c3; background:var(--coral-soft);}
.attn-item.alta{border-color:#f0d5b0; background:var(--amber-soft);}

/* ---------- Empty / no-data ---------- */
.empty-state{
  text-align:center; padding:34px 20px; color:var(--muted); font-size:13.5px;
  border:1.5px dashed var(--line); border-radius:12px; background:#fbfcfe;
}

/* ---------- Footer / stats strip ---------- */
.status-strip{
  margin-top:30px; padding-top:16px; border-top:1px solid var(--line);
  display:flex; justify-content:space-between; flex-wrap:wrap; gap:8px;
  font-size:12px; color:var(--muted);
}

/* ---------- Utility ---------- */
.hidden{display:none !important;}
.row-flex{display:flex; gap:10px; align-items:center; flex-wrap:wrap;}
.small-select{border:1px solid var(--line); border-radius:8px; padding:5px 8px; font-size:12.5px; background:#fbfcfe;}

@media print{
  .header, .tabs-wrap, .filters, .table-toolbar, .pager, .btn{display:none !important;}
  .app{max-width:100%; padding:0;}
  .card{break-inside:avoid; box-shadow:none; border:1px solid #ccc;}
}

@media (max-width:720px){
  .app{padding:0 14px 40px;}
  .header{margin:0 -14px 0; padding:20px 14px 0;}
  .tabs-wrap{margin:0 -14px; padding:0 14px;}
  .grid-kpi{grid-template-columns:repeat(2,1fr);}
}
</style>
</head>
<body>
<div class="app">

  <!-- ===================== HEADER ===================== -->
  <div class="header">
    <div class="header-top">
      <div class="header-title-block">
        <span class="eyebrow"><span class="dot"></span>Coordenação de curso · Painel interno</span>
        <h1>Dashboard de Desempenho Acadêmico</h1>
        <p class="subtitle">Análise de desempenho, aprovação e trajetória acadêmica</p>
      </div>
      <div class="header-controls">
        <div class="control-group">
          <label for="semestreSelect">Semestre</label>
          <select id="semestreSelect"></select>
        </div>
        <button class="btn btn-ghost" id="btnLimparFiltros">Limpar filtros</button>
        <button class="btn btn-accent" id="btnExportar">Exportar dados filtrados (CSV)</button>
      </div>
    </div>
    <div class="chip-bar" id="chipBar"></div>
  </div>

  <!-- ===================== TABS ===================== -->
  <div class="tabs-wrap">
    <button class="tab-btn active" data-tab="geral">Visão Geral</button>
    <button class="tab-btn" data-tab="disciplinas">Disciplinas</button>
    <button class="tab-btn" data-tab="alunos">Alunos</button>
    <button class="tab-btn" data-tab="comparacao">Comparar semestres</button>
  </div>

  <!-- ===================== FILTROS GLOBAIS ===================== -->
  <div class="filters" id="filtersPanel">
    <div class="f-title">
      <span>Filtros globais</span>
      <span id="filterCount" class="hint" style="color:var(--muted); font-weight:500;"></span>
    </div>
    <div class="f-group">
      <label>Ano de ingresso</label>
      <select id="fAnoIngresso"><option value="">Todos</option></select>
    </div>
    <div class="f-group">
      <label>Semestre de ingresso</label>
      <select id="fSemIngresso"><option value="">Todos</option></select>
    </div>
    <div class="f-group">
      <label>Disciplina</label>
      <select id="fDisciplina"><option value="">Todas</option></select>
    </div>
    <div class="f-group">
      <label>Código</label>
      <select id="fCodigo"><option value="">Todos</option></select>
    </div>
    <div class="f-group">
      <label>Turma</label>
      <select id="fTurma"><option value="">Todas</option></select>
    </div>
    <div class="f-group">
      <label>Situação</label>
      <select id="fSituacao">
        <option value="">Todas</option>
        <option value="1">Aprovado</option>
        <option value="0">Reprovado</option>
      </select>
    </div>
    <div class="f-group">
      <label>Faixa de nota final</label>
      <div class="f-range">
        <input type="number" id="fNotaMin" placeholder="0" min="0" max="10" step="0.1">
        <span style="color:var(--muted)">–</span>
        <input type="number" id="fNotaMax" placeholder="10" min="0" max="10" step="0.1">
      </div>
    </div>
    <button class="btn-link" id="btnAplicarFiltros" style="margin-left:auto;">Aplicar</button>
  </div>

  <!-- ===================== PAINEL: VISÃO GERAL ===================== -->
  <div class="tab-panel" id="panel-geral">

    <div class="section">
      <div class="grid grid-kpi" id="kpiRow"></div>
    </div>

    <div class="section">
      <div class="section-head">
        <h2>Distribuição das notas</h2>
        <span class="hint">Unidade de análise: inscrições em disciplina</span>
      </div>
      <div class="grid grid-2">
        <div class="card">
          <h3>Histograma das notas finais</h3>
          <p class="card-sub">Cada barra representa a quantidade de <em>inscrições</em> (não de alunos) naquela faixa de nota.</p>
          <div class="row-flex" style="margin-bottom:6px;">
            <label style="font-size:12px; color:var(--muted);">Intervalos:</label>
            <select id="binsSelect" class="small-select">
              <option value="8">8</option>
              <option value="10" selected>10</option>
              <option value="14">14</option>
              <option value="20">20</option>
            </select>
          </div>
          <div id="chartHistogram" class="plot"></div>
          <p class="legend-note">Linhas tracejadas indicam <b>média</b> (teal) e <b>mediana</b> (violeta) das notas finais no recorte atual.</p>
        </div>
        <div class="card">
          <h3>Distribuição das médias dos alunos</h3>
          <p class="card-sub">Diferente do histograma ao lado: aqui cada aluno entra <b>uma única vez</b>, com a média de todas as suas notas finais.</p>
          <div id="chartBoxplot" class="plot"></div>
          <div class="grid" style="grid-template-columns:repeat(3,1fr); gap:8px; margin-top:8px;" id="boxplotStats"></div>
        </div>
      </div>
    </div>

    <div class="section">
      <div class="grid grid-3">
        <div class="card">
          <h3>Aprovação geral</h3>
          <p class="card-sub">Por inscrição em disciplina</p>
          <div id="chartDonut" class="plot short"></div>
        </div>
        <div class="card">
          <h3>Disciplinas por aluno</h3>
          <p class="card-sub">Quantas disciplinas cada aluno cursou</p>
          <div id="chartDisciplinasPorAluno" class="plot short"></div>
        </div>
        <div class="card">
          <h3>Faixas de média dos alunos</h3>
          <p class="card-sub">Percentual de alunos em cada faixa</p>
          <div id="chartFaixasMedia" class="plot short"></div>
        </div>
      </div>
    </div>

    <div class="section">
      <div class="card">
        <h3>Reprovações por aluno</h3>
        <p class="card-sub">Quantos alunos têm 0, 1, 2, 3... reprovações no recorte atual</p>
        <div id="chartReprovacoesPorAluno" class="plot short"></div>
      </div>
    </div>

  </div>

  <!-- ===================== PAINEL: DISCIPLINAS ===================== -->
  <div class="tab-panel hidden" id="panel-disciplinas">

    <div class="section">
      <div class="section-head">
        <h2>Desempenho por disciplina</h2>
        <span class="hint">Turmas da mesma disciplina são agrupadas — o código exibido é o mais frequente</span>
      </div>
      <div class="card">
        <div class="table-toolbar">
          <input type="text" id="discSearch" class="search-box" placeholder="Pesquisar disciplina...">
          <div class="row-flex">
            <button class="btn-link" id="discExport">Exportar tabela (CSV)</button>
          </div>
        </div>
        <div id="discTableWrap"></div>
        <div class="table-foot">
          <span id="discTableInfo"></span>
          <div class="pager" id="discPager"></div>
        </div>
      </div>
    </div>

    <div class="section">
      <div class="grid grid-2b">
        <div class="card">
          <h3>Ranking de aprovação</h3>
          <div class="row-flex" style="margin-bottom:6px;">
            <select id="rankApTop" class="small-select">
              <option value="10">Top 10</option>
              <option value="15">Top 15</option>
              <option value="9999">Todas</option>
            </select>
          </div>
          <div id="chartRankAprovacao" class="plot tall"></div>
        </div>
        <div class="card">
          <h3>Ranking de reprovação</h3>
          <div class="row-flex" style="margin-bottom:6px;">
            <select id="rankRepTop" class="small-select">
              <option value="10">Top 10</option>
              <option value="15">Top 15</option>
              <option value="9999">Todas</option>
            </select>
            <select id="rankRepMode" class="small-select">
              <option value="pct">% de reprovação</option>
              <option value="abs">Nº absoluto</option>
            </select>
          </div>
          <div id="chartRankReprovacao" class="plot tall"></div>
        </div>
      </div>
    </div>

    <div class="section">
      <div class="card">
        <h3>Aprovados x reprovados por disciplina</h3>
        <div class="row-flex" style="margin-bottom:6px;">
          <label style="font-size:12px; color:var(--muted);">Ordenar por:</label>
          <select id="barOrder" class="small-select">
            <option value="inscritos">Inscritos</option>
            <option value="aprovados">Aprovados</option>
            <option value="reprovados">Reprovados</option>
            <option value="taxaAp">Taxa de aprovação</option>
            <option value="taxaRep">Taxa de reprovação</option>
          </select>
        </div>
        <div id="chartBarrasAgrupadas" class="plot tall"></div>
      </div>
    </div>

    <div class="section">
      <div class="card">
        <h3>Desempenho x tamanho da turma</h3>
        <p class="card-sub">Cada ponto é uma disciplina. Tamanho do ponto = nº de inscritos.</p>
        <div id="chartScatterDisciplinas" class="plot tall"></div>
      </div>
    </div>

    <div class="section">
      <div class="section-head">
        <h2>Disciplinas que merecem atenção</h2>
        <span class="hint">Classificação combina taxa de aprovação, média e volume de reprovações</span>
      </div>
      <div class="card">
        <div class="attn-list" id="disciplinasAtencao"></div>
      </div>
    </div>

  </div>

  <!-- ===================== PAINEL: ALUNOS ===================== -->
  <div class="tab-panel hidden" id="panel-alunos">

    <div class="section">
      <div class="card">
        <h3>Disciplinas cursadas x média do aluno</h3>
        <p class="card-sub">Linhas tracejadas marcam a média geral e o número médio de disciplinas — formando quatro quadrantes.</p>
        <div id="chartScatterAlunos" class="plot tall"></div>
      </div>
    </div>

    <div class="section">
      <div class="grid grid-2">
        <div class="card">
          <h3>Análise por coorte de ingresso</h3>
          <div class="f-group" style="margin-bottom:8px;">
            <label>Coorte (ano / semestre de ingresso)</label>
            <select id="coorteSelect" class="small-select"></select>
          </div>
          <div class="grid" style="grid-template-columns:repeat(2,1fr);" id="coorteStats"></div>
        </div>
        <div class="card">
          <h3>Trajetória do aluno</h3>
          <div class="f-group" style="margin-bottom:8px;">
            <label>Selecionar aluno</label>
            <select id="alunoSelect" class="small-select"></select>
          </div>
          <div id="chartTrajetoria" class="plot"></div>
        </div>
      </div>
    </div>

    <div class="section">
      <div class="section-head">
        <h2>Ranking de alunos</h2>
      </div>
      <div class="card">
        <div class="table-toolbar">
          <input type="text" id="alunoSearch" class="search-box" placeholder="Pesquisar aluno...">
          <div class="row-flex">
            <label style="font-size:12px; color:var(--muted);">Ordenar por:</label>
            <select id="alunoSortSelect" class="small-select">
              <option value="mediaDesc">Maior média</option>
              <option value="mediaAsc">Menor média</option>
              <option value="repDesc">Mais reprovações</option>
              <option value="discDesc">Mais disciplinas</option>
              <option value="taxaDesc">Maior taxa de aprovação</option>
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
      <div class="section-head">
        <h2>Alunos que merecem atenção</h2>
        <span class="hint">Indicador de apoio à análise — não é um diagnóstico automático</span>
      </div>
      <div class="card">
        <div class="attn-list" id="alunosAtencao"></div>
      </div>
    </div>

  </div>

  <!-- ===================== PAINEL: COMPARAÇÃO ===================== -->
  <div class="tab-panel hidden" id="panel-comparacao">
    <div class="section">
      <div class="card">
        <h3>Comparar semestres</h3>
        <p class="card-sub">Selecione dois ou mais semestres para comparar a evolução dos indicadores. (Filtros globais de disciplina/turma/coorte continuam valendo.)</p>
        <div id="compareSelectWrap" class="row-flex" style="margin-bottom:14px;"></div>
        <div id="compareEmpty" class="empty-state hidden">Este arquivo contém apenas um semestre — carregue dados de outros semestres para habilitar a comparação.</div>
        <div id="compareContent"></div>
      </div>
    </div>
    <div class="section grid grid-2">
      <div class="card">
        <h3>Taxa de aprovação por semestre</h3>
        <div id="chartEvolAprovacao" class="plot"></div>
      </div>
      <div class="card">
        <h3>Média geral por semestre</h3>
        <div id="chartEvolMedia" class="plot"></div>
      </div>
    </div>
  </div>

  <div class="status-strip">
    <span id="statusRegistros">Registros analisados: —</span>
    <span id="statusSemestres">Semestres encontrados: —</span>
  </div>

</div>
"""

HTML_AFTER_BODY_CLOSE = """
</html>
"""

# ----------------------------------------------------------------------
# Logica do dashboard (JavaScript). Processa os dados brutos da aba
# "Dados", calcula as colunas derivadas e desenha todos os graficos.
# ----------------------------------------------------------------------
DASHBOARD_JS = """/* ==================================================================
   DASHBOARD DE DESEMPENHO ACADÊMICO
   Arquitetura:
     RAW_DATA            -> linhas cruas da aba "Dados" (embutidas no HTML)
     processData()        -> normaliza e calcula colunas derivadas
     STATE                -> filtros ativos + estado de UI (ordenação, página...)
     applyFilters()        -> aplica STATE.filters sobre PROCESSED
     calculate*Metrics()   -> agregações (aluno / disciplina / geral)
     update*()             -> repintam cada aba a partir dos dados filtrados
     create*()              -> desenham gráficos Plotly individuais
   ================================================================== */

(function () {
"use strict";

/* ------------------------------------------------------------------
   0. FORMATADORES (padrão brasileiro)
   ------------------------------------------------------------------ */
const fmtNum = (v, dec = 1) => {
  if (v === null || v === undefined || Number.isNaN(v)) return "—";
  return Number(v).toLocaleString("pt-BR", { minimumFractionDigits: dec, maximumFractionDigits: dec });
};
const fmtInt = (v) => {
  if (v === null || v === undefined || Number.isNaN(v)) return "—";
  return Number(v).toLocaleString("pt-BR");
};
const fmtPct = (v, dec = 1) => {
  if (v === null || v === undefined || Number.isNaN(v)) return "—";
  return Number(v * 100).toLocaleString("pt-BR", { minimumFractionDigits: dec, maximumFractionDigits: dec }) + "%";
};
// Normaliza para comparação/agrupamento: maiúsculas, espaços colapsados e SEM acentos
// (evita que "Cálculo 1" e "CALCULO 1" ou buscas sem acento deixem de casar)
const norm = (s) => {
  if (s === null || s === undefined) return "";
  return String(s)
    .normalize("NFD").replace(/[\\u0300-\\u036f]/g, "")
    .trim().toUpperCase().replace(/\\s+/g, " ");
};

/* ------------------------------------------------------------------
   1. PROCESSAMENTO DOS DADOS BRUTOS (aba "Dados")
   ------------------------------------------------------------------ */

// Extrai SemestreIngresso (1o digito) e AnoIngresso (2 digitos seguintes) da Matricula
function calcIngresso(matricula) {
  if (matricula === null || matricula === undefined) return { semestreIngresso: null, anoIngresso: null };
  const texto = String(matricula).trim();
  if (!/^\\d{3,}/.test(texto)) return { semestreIngresso: null, anoIngresso: null };
  const semestreIngresso = parseInt(texto[0], 10);
  const anoIngresso = parseInt(texto.substring(1, 3), 10);
  return { semestreIngresso, anoIngresso };
}

// Converte "6,9" ou "6.9" ou 6.9 em numero; retorna null se vazio/invalido
function toNumber(v) {
  if (v === null || v === undefined || v === "") return null;
  if (typeof v === "number") return Number.isNaN(v) ? null : v;
  const s = String(v).trim().replace(",", ".");
  const n = parseFloat(s);
  return Number.isNaN(n) ? null : n;
}

// NotaFinal = Nota se Nota>=6 ou Nota<4; caso contrario (4 <= Nota < 6) = NotaVS
function calcNotaFinal(nota, notaVS) {
  if (nota === null) return null;
  if (nota >= 6 || nota < 4) return nota;
  return notaVS; // pode ser null se nao houver VS
}

function processData(rawRows) {
  const out = [];
  for (const r of rawRows) {
    const matricula = r.Matricula;
    const { semestreIngresso, anoIngresso } = calcIngresso(matricula);
    const nota = toNumber(r.Nota);
    const notaVS = toNumber(r.NotaVS);
    const codigo = r.Codigo ? String(r.Codigo).trim() : null;
    const turma = r.Turma ? String(r.Turma).trim() : null;
    const disciplina = r.Disciplina ? String(r.Disciplina).trim() : null;
    const temInscricao = !!(codigo && disciplina); // linha "vazia" = so matricula, sem disciplina
    // Inscricoes canceladas/trancadas ficam na aba de dados, mas nao entram
    // em nenhuma estatistica (nao sao aprovacao nem reprovacao).
    const obsNorm = r.Observacao ? norm(r.Observacao) : "";
    const contaEstatistica = temInscricao && obsNorm !== "CANCELADO" && obsNorm !== "TRANCADO";

    let notaFinal = null, aprovado = null;
    if (contaEstatistica) {
      notaFinal = calcNotaFinal(nota, notaVS);
      // Inscricao sem NotaFinal (nota na faixa da VS e sem nota de VS lancada)
      // conta como reprovacao, igual a aba "Disciplinas" do Excel, onde
      // Reprovados = Inscritos - Aprovados. So fica de fora da media/mediana.
      aprovado = (notaFinal !== null && notaFinal >= 6) ? 1 : 0;
    }

    out.push({
      nome: r.Nome ? String(r.Nome).trim() : "(sem nome)",
      matricula: matricula !== null ? String(matricula).trim() : null,
      semestre: r.Semestre ? String(r.Semestre).trim() : "(sem semestre)",
      codigo,
      turma,
      disciplina,
      disciplinaNorm: disciplina ? norm(disciplina) : null,
      frequencia: r.Frequencia || null,
      nota,
      notaVS,
      observacao: r.Observacao || null,
      semestreIngresso,
      anoIngresso,
      notaFinal,
      aprovado,
      temInscricao,
      contaEstatistica,
    });
  }
  return out;
}

/* ------------------------------------------------------------------
   2. ESTADO GLOBAL
   ------------------------------------------------------------------ */
const RAW_DATA = window.__RAW_DATA__ || [];
const PROCESSED = processData(RAW_DATA);

const STATE = {
  filters: {
    semestre: "",
    anoIngresso: "",
    semIngresso: "",
    disciplina: "",
    codigo: "",
    turma: "",
    situacao: "",
    notaMin: null,
    notaMax: null,
  },
  activeTab: "geral",
  disc: { sortKey: "inscritos", sortDir: "desc", page: 1, pageSize: 8, search: "" },
  aluno: { sortKey: "media", sortDir: "desc", page: 1, pageSize: 8, search: "" },
  compareSemesters: new Set(),
};

/* ------------------------------------------------------------------
   3. FILTROS
   ------------------------------------------------------------------ */
function applyFilters() {
  const f = STATE.filters;
  return PROCESSED.filter((r) => {
    if (f.semestre && r.semestre !== f.semestre) return false;
    if (f.anoIngresso && String(r.anoIngresso) !== f.anoIngresso) return false;
    if (f.semIngresso && String(r.semestreIngresso) !== f.semIngresso) return false;
    if (f.disciplina && r.disciplinaNorm !== f.disciplina) return false;
    if (f.codigo && r.codigo !== f.codigo) return false;
    if (f.turma && r.turma !== f.turma) return false;
    if (f.situacao !== "" && String(r.aprovado) !== f.situacao) return false;
    if (f.notaMin !== null && (r.notaFinal === null || r.notaFinal < f.notaMin)) return false;
    if (f.notaMax !== null && (r.notaFinal === null || r.notaFinal > f.notaMax)) return false;
    return true;
  });
}

/* ------------------------------------------------------------------
   4. AGREGAÇÕES
   ------------------------------------------------------------------ */

// Unidade de análise = INSCRIÇÃO EM DISCIPLINA
function calculateGeneralMetrics(rows) {
  const inscricoes = rows.filter((r) => r.contaEstatistica);
  const comNota = inscricoes.filter((r) => r.notaFinal !== null);
  const alunosSet = new Set(rows.map((r) => r.matricula));
  const disciplinasSet = new Set(inscricoes.map((r) => r.disciplinaNorm));
  const aprovacoes = inscricoes.filter((r) => r.aprovado === 1).length;
  const reprovacoes = inscricoes.filter((r) => r.aprovado === 0).length;
  const notas = comNota.map((r) => r.notaFinal);
  const media = notas.length ? notas.reduce((a, b) => a + b, 0) / notas.length : null;

  const porAluno = {};
  inscricoes.forEach((r) => { porAluno[r.matricula] = (porAluno[r.matricula] || 0) + 1; });
  const qtdDisciplinasPorAluno = Object.values(porAluno);
  const mediaDiscPorAluno = qtdDisciplinasPorAluno.length
    ? qtdDisciplinasPorAluno.reduce((a, b) => a + b, 0) / qtdDisciplinasPorAluno.length
    : null;

  return {
    numAlunos: alunosSet.size,
    numInscricoes: inscricoes.length,
    numDisciplinas: disciplinasSet.size,
    numAprovacoes: aprovacoes,
    numReprovacoes: reprovacoes,
    taxaAprovacao: inscricoes.length ? aprovacoes / inscricoes.length : null,
    mediaGeral: media,
    mediaDiscPorAluno,
  };
}

function median(arr) {
  if (!arr.length) return null;
  const s = [...arr].sort((a, b) => a - b);
  const mid = Math.floor(s.length / 2);
  return s.length % 2 ? s[mid] : (s[mid - 1] + s[mid]) / 2;
}
function stddev(arr) {
  if (arr.length < 2) return null;
  const m = arr.reduce((a, b) => a + b, 0) / arr.length;
  const v = arr.reduce((a, b) => a + (b - m) ** 2, 0) / (arr.length - 1);
  return Math.sqrt(v);
}

// Agrupado por MATRÍCULA (nunca por nome)
function calculateStudentMetrics(rows) {
  const map = new Map();
  rows.filter((r) => r.contaEstatistica).forEach((r) => {
    if (!map.has(r.matricula)) {
      map.set(r.matricula, {
        matricula: r.matricula,
        nome: r.nome,
        anoIngresso: r.anoIngresso,
        semestreIngresso: r.semestreIngresso,
        notas: [],
        inscritas: 0,
        aprovadas: 0,
        reprovadas: 0,
        semestres: new Set(),
      });
    }
    const s = map.get(r.matricula);
    s.inscritas += 1;
    s.semestres.add(r.semestre);
    if (r.notaFinal !== null) s.notas.push(r.notaFinal);
    if (r.aprovado === 1) s.aprovadas += 1;
    else s.reprovadas += 1;
  });
  const list = [];
  map.forEach((s) => {
    const media = s.notas.length ? s.notas.reduce((a, b) => a + b, 0) / s.notas.length : null;
    list.push({
      ...s,
      media,
      taxaAprovacao: s.inscritas ? s.aprovadas / s.inscritas : null,
      semestres: Array.from(s.semestres),
    });
  });
  return list;
}

// Agrupado por DISCIPLINA NORMALIZADA (todas as turmas juntas)
function calculateDisciplineMetrics(rows) {
  const map = new Map();
  rows.filter((r) => r.contaEstatistica).forEach((r) => {
    const key = r.disciplinaNorm;
    if (!map.has(key)) {
      map.set(key, {
        disciplina: r.disciplina,
        codigos: {},
        turmas: new Set(),
        notas: [],
        inscritos: 0,
        aprovados: 0,
        reprovados: 0,
      });
    }
    const d = map.get(key);
    d.inscritos += 1;
    if (r.codigo) d.codigos[r.codigo] = (d.codigos[r.codigo] || 0) + 1;
    if (r.turma) d.turmas.add(r.turma);
    if (r.notaFinal !== null) d.notas.push(r.notaFinal);
    if (r.aprovado === 1) d.aprovados += 1;
    else d.reprovados += 1;
  });
  const list = [];
  map.forEach((d) => {
    const codigoPrincipal = Object.entries(d.codigos).sort((a, b) => b[1] - a[1])[0];
    list.push({
      disciplina: d.disciplina,
      codigo: codigoPrincipal ? codigoPrincipal[0] : "—",
      numTurmas: d.turmas.size,
      inscritos: d.inscritos,
      aprovados: d.aprovados,
      reprovados: d.reprovados,
      // Percentuais sobre o total de inscritos (mesma base da planilha)
      taxaAprovacao: d.inscritos ? d.aprovados / d.inscritos : null,
      taxaReprovacao: d.inscritos ? d.reprovados / d.inscritos : null,
      media: d.notas.length ? d.notas.reduce((a, b) => a + b, 0) / d.notas.length : null,
      mediana: median(d.notas),
    });
  });
  return list;
}

/* Classificação de risco — DISCIPLINAS
   Critérios combinados (não apenas um):
     +1 taxa de aprovação < 50%
     +1 média < 6
     +1 nº absoluto de reprovados >= 5 (ou >= 40% do total de inscritos, se turma pequena)
     +1 taxa de reprovação > 50%
   pontuação -> Baixa (0) / Moderada (1) / Alta (2) / Crítica (3+)
*/
function classifyDisciplineRisk(d) {
  if (d.inscritos === 0) return { nivel: "Sem dados", pontos: 0 };
  let pontos = 0;
  if (d.taxaAprovacao !== null && d.taxaAprovacao < 0.5) pontos++;
  if (d.media !== null && d.media < 6) pontos++;
  if (d.reprovados >= 5 || (d.inscritos > 0 && d.reprovados / d.inscritos >= 0.4)) pontos++;
  if (d.taxaReprovacao !== null && d.taxaReprovacao > 0.5) pontos++;
  let nivel = "Baixa";
  if (pontos >= 3) nivel = "Crítica";
  else if (pontos === 2) nivel = "Alta";
  else if (pontos === 1) nivel = "Moderada";
  return { nivel, pontos };
}

/* Classificação de risco — ALUNOS
     +1 média < 6
     +1 reprovações >= 2
     +1 taxa de aprovação < 50%
     +1 muitas disciplinas (>=4) com desempenho baixo (media<6)
   pontuação -> Acompanhamento (1) / Atenção (2) / Alto risco (3+)
*/
function classifyStudentRisk(s) {
  if (s.inscritas === 0) return { nivel: "Sem dados", pontos: 0 };
  let pontos = 0;
  if (s.media !== null && s.media < 6) pontos++;
  if (s.reprovadas >= 2) pontos++;
  if (s.taxaAprovacao !== null && s.taxaAprovacao < 0.5) pontos++;
  if (s.inscritas >= 4 && s.media !== null && s.media < 6) pontos++;
  let nivel = null;
  if (pontos >= 3) nivel = "Alto risco";
  else if (pontos === 2) nivel = "Atenção";
  else if (pontos === 1) nivel = "Acompanhamento";
  return { nivel, pontos };
}

/* ------------------------------------------------------------------
   5. INICIALIZAÇÃO DOS FILTROS (a partir dos dados)
   ------------------------------------------------------------------ */
function uniqueSorted(arr) {
  return Array.from(new Set(arr.filter((v) => v !== null && v !== undefined && v !== ""))).sort((a, b) =>
    String(a).localeCompare(String(b), "pt-BR")
  );
}

function populateSelect(el, values, currentPlaceholderText) {
  const current = el.value;
  el.innerHTML = `<option value="">${currentPlaceholderText}</option>`;
  values.forEach((v) => {
    const opt = document.createElement("option");
    opt.value = v;
    opt.textContent = v;
    el.appendChild(opt);
  });
  if (values.includes(current)) el.value = current;
}

function initFilterOptions() {
  const semestres = uniqueSorted(PROCESSED.map((r) => r.semestre)).reverse();
  const semSelect = document.getElementById("semestreSelect");
  semSelect.innerHTML = `<option value="">Todos</option>`;
  semestres.forEach((s) => {
    const opt = document.createElement("option");
    opt.value = s; opt.textContent = s;
    semSelect.appendChild(opt);
  });

  populateSelect(document.getElementById("fAnoIngresso"), uniqueSorted(PROCESSED.map((r) => r.anoIngresso)), "Todos");
  populateSelect(document.getElementById("fSemIngresso"), uniqueSorted(PROCESSED.map((r) => r.semestreIngresso)), "Todos");
  populateSelect(document.getElementById("fDisciplina"), uniqueSorted(PROCESSED.map((r) => r.disciplinaNorm)), "Todas");
  populateSelect(document.getElementById("fCodigo"), uniqueSorted(PROCESSED.map((r) => r.codigo)), "Todos");
  populateSelect(document.getElementById("fTurma"), uniqueSorted(PROCESSED.map((r) => r.turma)), "Todas");
}

/* ------------------------------------------------------------------
   6. GRÁFICOS (Plotly) — layout compartilhado
   ------------------------------------------------------------------ */
const PLOTLY_FONT = { family: "Inter, sans-serif", color: "#3a4657", size: 12 };
const COLOR_TEAL = "#0f8a7e", COLOR_CORAL = "#c8483c", COLOR_AMBER = "#c8842a", COLOR_VIOLET = "#5b5bd6", COLOR_NAVY = "#152a4d";

function baseLayout(extra) {
  return Object.assign(
    {
      font: PLOTLY_FONT,
      margin: { t: 10, r: 16, b: 40, l: 46 },
      paper_bgcolor: "rgba(0,0,0,0)",
      plot_bgcolor: "rgba(0,0,0,0)",
      hoverlabel: { bgcolor: "#152a4d", font: { color: "#fff", size: 12 } },
      showlegend: false,
    },
    extra || {}
  );
}
const PLOTLY_CONFIG = { displaylogo: false, responsive: true, modeBarButtonsToRemove: ["lasso2d", "select2d"] };

function emptyState(elId, msg) {
  const el = document.getElementById(elId);
  el.innerHTML = `<div class="empty-state">${msg || "Não há dados suficientes para este gráfico no recorte atual."}</div>`;
}

function createHistogram(rows) {
  const notas = rows.filter((r) => r.contaEstatistica && r.notaFinal !== null).map((r) => r.notaFinal);
  const elId = "chartHistogram";
  if (notas.length < 2) return emptyState(elId);
  document.getElementById(elId).innerHTML = "";
  const bins = parseInt(document.getElementById("binsSelect").value, 10) || 10;
  const media = notas.reduce((a, b) => a + b, 0) / notas.length;
  const med = median(notas);

  const trace = {
    x: notas,
    type: "histogram",
    marker: { color: COLOR_TEAL, opacity: 0.85, line: { color: "#fff", width: 1 } },
    xbins: { start: 0, end: 10, size: 10 / bins },
    hovertemplate: "Nota final: %{x}<br>Inscrições: %{y}<extra></extra>",
  };
  const layout = baseLayout({
    xaxis: { title: "Nota final", range: [0, 10] },
    yaxis: { title: "Inscrições" },
    shapes: [
      { type: "line", x0: media, x1: media, y0: 0, y1: 1, yref: "paper", line: { color: COLOR_TEAL, width: 2, dash: "dash" } },
      { type: "line", x0: med, x1: med, y0: 0, y1: 1, yref: "paper", line: { color: COLOR_VIOLET, width: 2, dash: "dot" } },
    ],
    annotations: [
      { x: media, y: 1.06, yref: "paper", text: `média ${fmtNum(media)}`, showarrow: false, font: { color: COLOR_TEAL, size: 11 } },
      { x: med, y: 1.18, yref: "paper", text: `mediana ${fmtNum(med)}`, showarrow: false, font: { color: COLOR_VIOLET, size: 11 } },
    ],
    margin: { t: 34, r: 16, b: 40, l: 46 },
  });
  Plotly.newPlot(elId, [trace], layout, PLOTLY_CONFIG);
}

function createBoxplot(studentMetrics) {
  const medias = studentMetrics.map((s) => s.media).filter((m) => m !== null);
  const elId = "chartBoxplot";
  if (medias.length < 2) return emptyState(elId);
  document.getElementById(elId).innerHTML = "";
  const trace = {
    y: medias, type: "box", boxpoints: "outliers", name: "",
    marker: { color: COLOR_VIOLET }, line: { color: COLOR_VIOLET },
    fillcolor: "rgba(91,91,214,.12)",
    hovertemplate: "Média: %{y}<extra></extra>",
  };
  Plotly.newPlot(elId, [trace], baseLayout({ yaxis: { title: "Média do aluno", range: [0, 10] }, xaxis: { visible: false } }), PLOTLY_CONFIG);

  const m = medias.reduce((a, b) => a + b, 0) / medias.length;
  const box = document.getElementById("boxplotStats");
  const items = [
    ["Média das médias", fmtNum(m)],
    ["Mediana", fmtNum(median(medias))],
    ["Desvio padrão", fmtNum(stddev(medias) || 0)],
    ["Menor média", fmtNum(Math.min(...medias))],
    ["Maior média", fmtNum(Math.max(...medias))],
    ["Alunos", fmtInt(medias.length)],
  ];
  box.innerHTML = items.map(([l, v]) => `
    <div style="background:#fbfcfe; border:1px solid var(--line-soft); border-radius:9px; padding:8px 10px;">
      <div style="font-size:10.5px; color:var(--muted); text-transform:uppercase; letter-spacing:.03em;">${l}</div>
      <div class="num" style="font-size:15px; font-weight:600;">${v}</div>
    </div>`).join("");
}

function createDonut(rows) {
  const inscricoes = rows.filter((r) => r.contaEstatistica);
  const elId = "chartDonut";
  if (!inscricoes.length) return emptyState(elId);
  document.getElementById(elId).innerHTML = "";
  const ap = inscricoes.filter((r) => r.aprovado === 1).length;
  const rep = inscricoes.length - ap;
  const taxa = ap / inscricoes.length;
  const trace = {
    values: [ap, rep], labels: ["Aprovados", "Reprovados"], type: "pie", hole: 0.66,
    marker: { colors: [COLOR_TEAL, COLOR_CORAL] },
    textinfo: "none",
    hovertemplate: "%{label}: %{value} (%{percent})<extra></extra>",
  };
  Plotly.newPlot(elId, [trace], baseLayout({
    annotations: [
      { text: "Taxa de<br>aprovação", showarrow: false, y: 0.58, font: { size: 11, color: "#6b7a90" } },
      { text: `<b>${fmtPct(taxa)}</b>`, showarrow: false, y: 0.4, font: { size: 18, color: COLOR_NAVY } },
    ],
    margin: { t: 10, r: 10, b: 10, l: 10 },
  }), PLOTLY_CONFIG);
}

function createDisciplinasPorAluno(studentMetrics) {
  const elId = "chartDisciplinasPorAluno";
  if (!studentMetrics.length) return emptyState(elId);
  document.getElementById(elId).innerHTML = "";
  const counts = {};
  studentMetrics.forEach((s) => { counts[s.inscritas] = (counts[s.inscritas] || 0) + 1; });
  const x = Object.keys(counts).map(Number).sort((a, b) => a - b);
  const y = x.map((k) => counts[k]);
  const trace = { x, y, type: "bar", marker: { color: COLOR_NAVY }, hovertemplate: "%{x} disciplina(s): %{y} aluno(s)<extra></extra>" };
  Plotly.newPlot(elId, [trace], baseLayout({ xaxis: { title: "Nº de disciplinas", dtick: 1 }, yaxis: { title: "Alunos" }, margin: { t: 10, r: 10, b: 34, l: 40 } }), PLOTLY_CONFIG);
}

function createFaixasMedia(studentMetrics) {
  const elId = "chartFaixasMedia";
  const medias = studentMetrics.map((s) => s.media).filter((m) => m !== null);
  if (!medias.length) return emptyState(elId);
  document.getElementById(elId).innerHTML = "";
  const faixas = [
    ["< 5", medias.filter((m) => m < 5).length, COLOR_CORAL],
    ["5 – 6", medias.filter((m) => m >= 5 && m < 6).length, COLOR_AMBER],
    ["6 – 7", medias.filter((m) => m >= 6 && m < 7).length, "#d8b23a"],
    ["7 – 8", medias.filter((m) => m >= 7 && m < 8).length, "#7fbf6a"],
    ["≥ 8", medias.filter((m) => m >= 8).length, COLOR_TEAL],
  ];
  const total = medias.length;
  const trace = {
    x: faixas.map((f) => f[0]), y: faixas.map((f) => f[1] / total),
    type: "bar", marker: { color: faixas.map((f) => f[2]) },
    hovertemplate: "%{x}: %{y:.1%}<extra></extra>",
  };
  Plotly.newPlot(elId, [trace], baseLayout({ yaxis: { title: "% de alunos", tickformat: ".0%" }, xaxis: { title: "Média" }, margin: { t: 10, r: 10, b: 34, l: 44 } }), PLOTLY_CONFIG);
}

function createReprovacoesPorAluno(studentMetrics) {
  const elId = "chartReprovacoesPorAluno";
  if (!studentMetrics.length) return emptyState(elId);
  document.getElementById(elId).innerHTML = "";
  const counts = {};
  studentMetrics.forEach((s) => { counts[s.reprovadas] = (counts[s.reprovadas] || 0) + 1; });
  const x = Object.keys(counts).map(Number).sort((a, b) => a - b);
  const y = x.map((k) => counts[k]);
  const trace = { x, y, type: "bar", marker: { color: x.map((k) => (k === 0 ? COLOR_TEAL : k <= 2 ? COLOR_AMBER : COLOR_CORAL)) }, hovertemplate: "%{x} reprovação(ões): %{y} aluno(s)<extra></extra>" };
  Plotly.newPlot(elId, [trace], baseLayout({ xaxis: { title: "Nº de reprovações", dtick: 1 }, yaxis: { title: "Alunos" }, margin: { t: 10, r: 10, b: 34, l: 40 } }), PLOTLY_CONFIG);
}

function createRankAprovacao(disc) {
  const elId = "chartRankAprovacao";
  const top = parseInt(document.getElementById("rankApTop").value, 10);
  const valid = disc.filter((d) => d.taxaAprovacao !== null).sort((a, b) => b.taxaAprovacao - a.taxaAprovacao).slice(0, top);
  if (!valid.length) return emptyState(elId);
  document.getElementById(elId).innerHTML = "";
  const rev = [...valid].reverse();
  const trace = {
    x: rev.map((d) => d.taxaAprovacao), y: rev.map((d) => d.disciplina), orientation: "h", type: "bar",
    marker: { color: COLOR_TEAL },
    text: rev.map((d) => fmtPct(d.taxaAprovacao)), textposition: "outside",
    customdata: rev.map((d) => [d.inscritos, d.aprovados, d.reprovados, d.media]),
    hovertemplate: "<b>%{y}</b><br>Taxa de aprovação: %{x:.1%}<br>Inscritos: %{customdata[0]}<br>Aprovados: %{customdata[1]}<br>Reprovados: %{customdata[2]}<br>Média: %{customdata[3]:.1f}<extra></extra>",
  };
  const h = Math.max(240, rev.length * 26);
  document.getElementById(elId).style.height = h + "px";
  Plotly.newPlot(elId, [trace], baseLayout({ xaxis: { title: "Taxa de aprovação", tickformat: ".0%", range: [0, 1.15] }, margin: { t: 10, r: 10, b: 34, l: 220 } }), PLOTLY_CONFIG);
}

function createRankReprovacao(disc) {
  const elId = "chartRankReprovacao";
  const top = parseInt(document.getElementById("rankRepTop").value, 10);
  const mode = document.getElementById("rankRepMode").value;
  const key = mode === "abs" ? "reprovados" : "taxaReprovacao";
  const valid = disc.filter((d) => d[key] !== null).sort((a, b) => b[key] - a[key]).slice(0, top);
  if (!valid.length) return emptyState(elId);
  document.getElementById(elId).innerHTML = "";
  const rev = [...valid].reverse();
  const trace = {
    x: rev.map((d) => d[key]), y: rev.map((d) => d.disciplina), orientation: "h", type: "bar",
    marker: { color: COLOR_CORAL },
    text: rev.map((d) => (mode === "abs" ? fmtInt(d[key]) : fmtPct(d[key]))), textposition: "outside",
    customdata: rev.map((d) => [d.inscritos, d.aprovados, d.reprovados, d.media]),
    hovertemplate: "<b>%{y}</b><br>Inscritos: %{customdata[0]}<br>Aprovados: %{customdata[1]}<br>Reprovados: %{customdata[2]}<br>Média: %{customdata[3]:.1f}<extra></extra>",
  };
  const h = Math.max(240, rev.length * 26);
  document.getElementById(elId).style.height = h + "px";
  Plotly.newPlot(elId, [trace], baseLayout({ xaxis: { title: mode === "abs" ? "Reprovados (nº)" : "Taxa de reprovação", tickformat: mode === "abs" ? "" : ".0%" }, margin: { t: 10, r: 10, b: 34, l: 220 } }), PLOTLY_CONFIG);
}

function createBarrasAgrupadas(disc) {
  const elId = "chartBarrasAgrupadas";
  if (!disc.length) return emptyState(elId);
  document.getElementById(elId).innerHTML = "";
  const orderKey = document.getElementById("barOrder").value;
  const keyFn = {
    inscritos: (d) => d.inscritos, aprovados: (d) => d.aprovados, reprovados: (d) => d.reprovados,
    taxaAp: (d) => d.taxaAprovacao || 0, taxaRep: (d) => d.taxaReprovacao || 0,
  }[orderKey];
  const sorted = [...disc].sort((a, b) => keyFn(b) - keyFn(a)).slice(0, 20);
  const traceAp = { x: sorted.map((d) => d.disciplina), y: sorted.map((d) => d.aprovados), name: "Aprovados", type: "bar", marker: { color: COLOR_TEAL }, hovertemplate: "%{x}<br>Aprovados: %{y}<extra></extra>" };
  const traceRep = { x: sorted.map((d) => d.disciplina), y: sorted.map((d) => d.reprovados), name: "Reprovados", type: "bar", marker: { color: COLOR_CORAL }, hovertemplate: "%{x}<br>Reprovados: %{y}<extra></extra>" };
  Plotly.newPlot(elId, [traceAp, traceRep], baseLayout({ barmode: "stack", showlegend: true, legend: { orientation: "h", y: 1.12 }, xaxis: { tickangle: -35, automargin: true }, yaxis: { title: "Inscrições" }, margin: { t: 40, r: 10, b: 120, l: 44 } }), PLOTLY_CONFIG);
}

function createScatterDisciplinas(disc) {
  const elId = "chartScatterDisciplinas";
  const valid = disc.filter((d) => d.media !== null);
  if (!valid.length) return emptyState(elId);
  document.getElementById(elId).innerHTML = "";
  const trace = {
    x: valid.map((d) => d.inscritos), y: valid.map((d) => d.media), mode: "markers", type: "scatter",
    marker: {
      size: valid.map((d) => d.inscritos), sizemode: "area",
      sizeref: (2 * Math.max(...valid.map((d) => d.inscritos))) / (40 ** 2), sizemin: 6,
      color: valid.map((d) => d.taxaAprovacao), colorscale: [[0, COLOR_CORAL], [0.5, COLOR_AMBER], [1, COLOR_TEAL]],
      showscale: true, colorbar: { title: "Aprov.", tickformat: ".0%", thickness: 12 },
      line: { color: "#fff", width: 1 },
    },
    text: valid.map((d) => d.disciplina),
    customdata: valid.map((d) => [d.aprovados, d.reprovados, d.taxaAprovacao]),
    hovertemplate: "<b>%{text}</b><br>Inscritos: %{x}<br>Média: %{y:.1f}<br>Aprovados: %{customdata[0]}<br>Reprovados: %{customdata[1]}<br>Taxa de aprovação: %{customdata[2]:.1%}<extra></extra>",
  };
  Plotly.newPlot(elId, [trace], baseLayout({ xaxis: { title: "Nº de inscritos" }, yaxis: { title: "Média da disciplina", range: [0, 10] }, margin: { t: 10, r: 10, b: 40, l: 46 } }), PLOTLY_CONFIG);
}

function createScatterAlunos(studentMetrics) {
  const elId = "chartScatterAlunos";
  const valid = studentMetrics.filter((s) => s.media !== null);
  if (!valid.length) return emptyState(elId);
  document.getElementById(elId).innerHTML = "";
  const mediaGeral = valid.reduce((a, s) => a + s.media, 0) / valid.length;
  const discMedia = valid.reduce((a, s) => a + s.inscritas, 0) / valid.length;
  const trace = {
    x: valid.map((s) => s.inscritas), y: valid.map((s) => s.media), mode: "markers", type: "scatter",
    marker: { size: 10, color: valid.map((s) => (s.media >= 6 ? COLOR_TEAL : COLOR_CORAL)), opacity: 0.8, line: { color: "#fff", width: 1 } },
    text: valid.map((s) => s.nome),
    customdata: valid.map((s) => [s.matricula, s.aprovadas, s.reprovadas]),
    hovertemplate: "<b>%{text}</b><br>Matrícula: %{customdata[0]}<br>Média: %{y:.1f}<br>Disciplinas: %{x}<br>Aprovadas: %{customdata[1]}<br>Reprovadas: %{customdata[2]}<extra></extra>",
  };
  Plotly.newPlot(elId, [trace], baseLayout({
    xaxis: { title: "Disciplinas inscritas" }, yaxis: { title: "Média do aluno", range: [0, 10] },
    shapes: [
      { type: "line", x0: discMedia, x1: discMedia, y0: 0, y1: 10, line: { color: "#c7cede", width: 1.5, dash: "dash" } },
      { type: "line", x0: 0, x1: Math.max(...valid.map((s) => s.inscritas)) + 1, y0: mediaGeral, y1: mediaGeral, line: { color: "#c7cede", width: 1.5, dash: "dash" } },
    ],
    margin: { t: 10, r: 10, b: 40, l: 46 },
  }), PLOTLY_CONFIG);
}

function createTrajetoria(studentMetrics, matricula) {
  const elId = "chartTrajetoria";
  const rowsAll = PROCESSED.filter((r) => r.contaEstatistica && r.matricula === matricula && r.notaFinal !== null);
  if (!rowsAll.length) return emptyState(elId, "Selecione um aluno para ver sua trajetória.");
  document.getElementById(elId).innerHTML = "";
  const bySemestre = {};
  rowsAll.forEach((r) => {
    if (!bySemestre[r.semestre]) bySemestre[r.semestre] = [];
    bySemestre[r.semestre].push(r.notaFinal);
  });
  const semestres = Object.keys(bySemestre).sort();
  const medias = semestres.map((s) => bySemestre[s].reduce((a, b) => a + b, 0) / bySemestre[s].length);
  if (semestres.length < 2) {
    document.getElementById(elId).innerHTML = `<div class="empty-state">Este aluno possui dados de apenas um semestre (${semestres[0] || "—"}); não é possível traçar evolução.</div>`;
    return;
  }
  const trace = { x: semestres, y: medias, type: "scatter", mode: "lines+markers", line: { color: COLOR_VIOLET, width: 2.5 }, marker: { size: 8, color: COLOR_VIOLET }, hovertemplate: "%{x}<br>Média: %{y:.1f}<extra></extra>" };
  Plotly.newPlot(elId, [trace], baseLayout({ yaxis: { title: "Média", range: [0, 10] }, xaxis: { title: "Semestre" } }), PLOTLY_CONFIG);
}

function createEvolChart(elId, semestresData, key, colorLine, titleY, isPct) {
  const semestres = Object.keys(semestresData).sort();
  if (semestres.length < 1) return emptyState(elId);
  document.getElementById(elId).innerHTML = "";
  const y = semestres.map((s) => semestresData[s][key]);
  const trace = { x: semestres, y, type: "scatter", mode: "lines+markers", line: { color: colorLine, width: 2.5 }, marker: { size: 9, color: colorLine }, hovertemplate: `%{x}<br>${titleY}: %{y${isPct ? ":.1%" : ":.1f"}}<extra></extra>` };
  Plotly.newPlot(elId, [trace], baseLayout({ yaxis: { title: titleY, tickformat: isPct ? ".0%" : undefined }, xaxis: { title: "Semestre" } }), PLOTLY_CONFIG);
}

/* ------------------------------------------------------------------
   7. TABELAS (Disciplinas / Alunos) — genéricas com ordenação/paginação/busca
   ------------------------------------------------------------------ */
function sortRows(rows, key, dir) {
  return [...rows].sort((a, b) => {
    let va = a[key], vb = b[key];
    if (va === null || va === undefined) va = -Infinity;
    if (vb === null || vb === undefined) vb = -Infinity;
    if (typeof va === "string") return dir === "asc" ? va.localeCompare(vb, "pt-BR") : vb.localeCompare(va, "pt-BR");
    return dir === "asc" ? va - vb : vb - va;
  });
}

function renderDisciplinasTable(disc) {
  let rows = disc;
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
    ["codigo", "Código"], ["disciplina", "Disciplina"], ["inscritos", "Inscritos"], ["aprovados", "Aprovados"],
    ["reprovados", "Reprovados"], ["taxaAprovacao", "% Aprov."], ["taxaReprovacao", "% Reprov."], ["media", "Média"], ["mediana", "Mediana"],
  ];
  const wrap = document.getElementById("discTableWrap");
  if (!total) { wrap.innerHTML = `<div class="empty-state">Nenhuma disciplina encontrada para os filtros/busca atuais.</div>`; document.getElementById("discTableInfo").textContent = ""; document.getElementById("discPager").innerHTML = ""; return; }

  let html = `<table class="data-table"><thead><tr>`;
  cols.forEach(([key, label]) => {
    const sorted = STATE.disc.sortKey === key;
    const arrow = sorted ? (STATE.disc.sortDir === "asc" ? "▲" : "▼") : "▲";
    html += `<th data-key="${key}" class="${sorted ? "sorted" : ""}">${label} <span class="arrow">${arrow}</span></th>`;
  });
  html += `</tr></thead><tbody>`;
  pageRows.forEach((d) => {
    html += `<tr data-disc="${encodeURIComponent(norm(d.disciplina))}">
      <td>${d.codigo}</td><td>${d.disciplina}${d.numTurmas > 1 ? ` <span class="badge badge-muted">${d.numTurmas} turmas</span>` : ""}</td>
      <td class="num">${fmtInt(d.inscritos)}</td><td class="num">${fmtInt(d.aprovados)}</td><td class="num">${fmtInt(d.reprovados)}</td>
      <td class="num">${fmtPct(d.taxaAprovacao)}</td><td class="num">${fmtPct(d.taxaReprovacao)}</td>
      <td class="num">${fmtNum(d.media)}</td><td class="num">${fmtNum(d.mediana)}</td>
    </tr>`;
  });
  html += `</tbody></table>`;
  wrap.innerHTML = html;

  wrap.querySelectorAll("th").forEach((th) => th.addEventListener("click", () => {
    const key = th.dataset.key;
    if (STATE.disc.sortKey === key) STATE.disc.sortDir = STATE.disc.sortDir === "asc" ? "desc" : "asc";
    else { STATE.disc.sortKey = key; STATE.disc.sortDir = "desc"; }
    renderDisciplinasTable(disc);
  }));
  wrap.querySelectorAll("tbody tr").forEach((tr) => tr.addEventListener("click", () => {
    const val = decodeURIComponent(tr.dataset.disc);
    document.getElementById("fDisciplina").value = val;
    STATE.filters.disciplina = val;
    refreshAll();
  }));

  document.getElementById("discTableInfo").textContent = `Mostrando ${start + 1}–${Math.min(start + STATE.disc.pageSize, total)} de ${total} disciplinas`;
  renderPager("discPager", pages, STATE.disc.page, (p) => { STATE.disc.page = p; renderDisciplinasTable(disc); });
}

function renderAlunosTable(students) {
  let rows = students;
  if (STATE.aluno.search) {
    const q = norm(STATE.aluno.search);
    rows = rows.filter((s) => norm(s.nome).includes(q) || String(s.matricula).includes(q));
  }
  const sortMap = {
    mediaDesc: ["media", "desc"], mediaAsc: ["media", "asc"], repDesc: ["reprovadas", "desc"],
    discDesc: ["inscritas", "desc"], taxaDesc: ["taxaAprovacao", "desc"],
  };
  const sel = document.getElementById("alunoSortSelect");
  const [key, dir] = sortMap[sel.value];
  rows = sortRows(rows, key, dir);

  const total = rows.length;
  const pages = Math.max(1, Math.ceil(total / STATE.aluno.pageSize));
  STATE.aluno.page = Math.min(STATE.aluno.page, pages);
  const start = (STATE.aluno.page - 1) * STATE.aluno.pageSize;
  const pageRows = rows.slice(start, start + STATE.aluno.pageSize);

  const wrap = document.getElementById("alunoTableWrap");
  if (!total) { wrap.innerHTML = `<div class="empty-state">Nenhum aluno encontrado.</div>`; document.getElementById("alunoTableInfo").textContent = ""; document.getElementById("alunoPager").innerHTML = ""; return; }

  let html = `<table class="data-table"><thead><tr>
    <th>Nome</th><th>Matrícula</th><th>Média</th><th>Inscritas</th><th>Aprovadas</th><th>Reprovadas</th><th>% Aprovação</th>
  </tr></thead><tbody>`;
  pageRows.forEach((s) => {
    html += `<tr data-mat="${s.matricula}">
      <td>${s.nome}</td><td class="num">${s.matricula}</td><td class="num">${fmtNum(s.media)}</td>
      <td class="num">${fmtInt(s.inscritas)}</td><td class="num">${fmtInt(s.aprovadas)}</td><td class="num">${fmtInt(s.reprovadas)}</td>
      <td class="num">${fmtPct(s.taxaAprovacao)}</td>
    </tr>`;
  });
  html += `</tbody></table>`;
  wrap.innerHTML = html;

  wrap.querySelectorAll("tbody tr").forEach((tr) => tr.addEventListener("click", () => {
    document.getElementById("alunoSelect").value = tr.dataset.mat;
    createTrajetoria(students, tr.dataset.mat);
  }));

  document.getElementById("alunoTableInfo").textContent = `Mostrando ${start + 1}–${Math.min(start + STATE.aluno.pageSize, total)} de ${total} alunos`;
  renderPager("alunoPager", pages, STATE.aluno.page, (p) => { STATE.aluno.page = p; renderAlunosTable(students); });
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

/* ------------------------------------------------------------------
   8. SEÇÕES DE ATENÇÃO
   ------------------------------------------------------------------ */
function renderDisciplinasAtencao(disc) {
  const el = document.getElementById("disciplinasAtencao");
  const classified = disc.map((d) => ({ ...d, risco: classifyDisciplineRisk(d) }))
    .filter((d) => d.risco.nivel === "Crítica" || d.risco.nivel === "Alta")
    .sort((a, b) => b.risco.pontos - a.risco.pontos || (a.taxaAprovacao || 1) - (b.taxaAprovacao || 1));
  if (!classified.length) { el.innerHTML = `<div class="empty-state">Nenhuma disciplina em situação crítica ou de alta atenção no recorte atual.</div>`; return; }
  el.innerHTML = classified.map((d) => `
    <div class="attn-item ${d.risco.nivel === "Crítica" ? "crit" : "alta"}">
      <div>
        <div class="attn-name">${d.disciplina} <span class="badge ${d.risco.nivel === "Crítica" ? "badge-neg" : "badge-amber"}">${d.risco.nivel}</span></div>
        <div class="attn-detail">Código ${d.codigo} · ${fmtInt(d.inscritos)} inscritos · ${fmtInt(d.reprovados)} reprovados · média ${fmtNum(d.media)}</div>
      </div>
      <div class="num" style="font-weight:700; font-size:15px; color:${d.risco.nivel === "Crítica" ? "var(--coral)" : "var(--amber)"}">${fmtPct(d.taxaAprovacao)}</div>
    </div>`).join("");
}

function renderAlunosAtencao(students) {
  const el = document.getElementById("alunosAtencao");
  const classified = students.map((s) => ({ ...s, risco: classifyStudentRisk(s) }))
    .filter((s) => s.risco.nivel === "Alto risco" || s.risco.nivel === "Atenção")
    .sort((a, b) => b.risco.pontos - a.risco.pontos || (a.media || 10) - (b.media || 10));
  if (!classified.length) { el.innerHTML = `<div class="empty-state">Nenhum aluno em situação de atenção no recorte atual.</div>`; return; }
  el.innerHTML = classified.slice(0, 30).map((s) => `
    <div class="attn-item ${s.risco.nivel === "Alto risco" ? "crit" : "alta"}">
      <div>
        <div class="attn-name">${s.nome} <span class="badge ${s.risco.nivel === "Alto risco" ? "badge-neg" : "badge-amber"}">${s.risco.nivel}</span></div>
        <div class="attn-detail">Matrícula ${s.matricula} · ${fmtInt(s.reprovadas)} reprovação(ões) de ${fmtInt(s.inscritas)} disciplina(s)</div>
      </div>
      <div class="num" style="font-weight:700; font-size:15px; color:${s.risco.nivel === "Alto risco" ? "var(--coral)" : "var(--amber)"}">${fmtNum(s.media)}</div>
    </div>`).join("");
}

/* ------------------------------------------------------------------
   9. KPIs / CHIPS / STATUS
   ------------------------------------------------------------------ */
function renderKpis(g) {
  const el = document.getElementById("kpiRow");
  const items = [
    ["Alunos", fmtInt(g.numAlunos), "neutral"],
    ["Inscrições em disciplinas", fmtInt(g.numInscricoes), "neutral"],
    ["Disciplinas ofertadas", fmtInt(g.numDisciplinas), "neutral"],
    ["Aprovações", fmtInt(g.numAprovacoes), "pos"],
    ["Reprovações", fmtInt(g.numReprovacoes), "neg"],
    ["Taxa geral de aprovação", fmtPct(g.taxaAprovacao), g.taxaAprovacao !== null && g.taxaAprovacao >= 0.6 ? "pos" : "neg"],
    ["Média geral das notas", fmtNum(g.mediaGeral), "neutral"],
    ["Disciplinas / aluno (média)", fmtNum(g.mediaDiscPorAluno), "neutral"],
  ];
  el.innerHTML = items.map(([label, val, cls]) => `
    <div class="card kpi ${cls}">
      <div class="kpi-label">${label}</div>
      <div class="kpi-value num">${val}</div>
    </div>`).join("");
}

function renderChips() {
  const f = STATE.filters;
  const chips = [];
  if (f.semestre) chips.push(["Semestre", f.semestre]);
  if (f.anoIngresso) chips.push(["Ano ingresso", f.anoIngresso]);
  if (f.semIngresso) chips.push(["Semestre ingresso", f.semIngresso]);
  if (f.disciplina) chips.push(["Disciplina", f.disciplina]);
  if (f.codigo) chips.push(["Código", f.codigo]);
  if (f.turma) chips.push(["Turma", f.turma]);
  if (f.situacao !== "") chips.push(["Situação", f.situacao === "1" ? "Aprovado" : "Reprovado"]);
  if (f.notaMin !== null || f.notaMax !== null) chips.push(["Nota", `${f.notaMin ?? 0} – ${f.notaMax ?? 10}`]);
  const bar = document.getElementById("chipBar");
  if (!chips.length) { bar.innerHTML = `<span class="chip">Sem filtros aplicados · exibindo todos os registros</span>`; return; }
  bar.innerHTML = chips.map(([l, v]) => `<span class="chip">${l}: <b>${v}</b></span>`).join("");
}

/* ------------------------------------------------------------------
   10. COMPARAÇÃO DE SEMESTRES
   ------------------------------------------------------------------ */
function computeSemesterSummaries() {
  const semestres = uniqueSorted(PROCESSED.map((r) => r.semestre));
  const out = {};
  semestres.forEach((sem) => {
    const rows = PROCESSED.filter((r) => r.semestre === sem);
    out[sem] = calculateGeneralMetrics(rows);
  });
  return out;
}

function renderComparacao() {
  const summaries = computeSemesterSummaries();
  const semestres = Object.keys(summaries).sort();
  const wrap = document.getElementById("compareSelectWrap");
  const emptyEl = document.getElementById("compareEmpty");
  const content = document.getElementById("compareContent");

  wrap.innerHTML = semestres.map((s) => `
    <label style="display:flex; align-items:center; gap:6px; font-size:13px; border:1px solid var(--line); padding:6px 10px; border-radius:8px; cursor:pointer;">
      <input type="checkbox" value="${s}" ${STATE.compareSemesters.has(s) ? "checked" : ""}> ${s}
    </label>`).join("");
  wrap.querySelectorAll("input").forEach((cb) => cb.addEventListener("change", () => {
    if (cb.checked) STATE.compareSemesters.add(cb.value); else STATE.compareSemesters.delete(cb.value);
    renderComparacao();
  }));

  if (semestres.length < 2) {
    emptyEl.classList.remove("hidden");
  } else {
    emptyEl.classList.add("hidden");
  }

  const selected = semestres.filter((s) => STATE.compareSemesters.has(s));
  if (!selected.length) { content.innerHTML = `<p class="hint">Selecione ao menos um semestre acima para ver a comparação.</p>`; }
  else {
    let html = `<table class="data-table"><thead><tr><th>Semestre</th><th>Alunos</th><th>Inscrições</th><th>Aprovações</th><th>Reprovações</th><th>Taxa aprov.</th><th>Média geral</th></tr></thead><tbody>`;
    selected.forEach((s) => {
      const g = summaries[s];
      html += `<tr><td>${s}</td><td class="num">${fmtInt(g.numAlunos)}</td><td class="num">${fmtInt(g.numInscricoes)}</td><td class="num">${fmtInt(g.numAprovacoes)}</td><td class="num">${fmtInt(g.numReprovacoes)}</td><td class="num">${fmtPct(g.taxaAprovacao)}</td><td class="num">${fmtNum(g.mediaGeral)}</td></tr>`;
    });
    html += `</tbody></table>`;
    content.innerHTML = html;
  }

  createEvolChart("chartEvolAprovacao", summaries, "taxaAprovacao", COLOR_TEAL, "Taxa de aprovação", true);
  createEvolChart("chartEvolMedia", summaries, "mediaGeral", COLOR_VIOLET, "Média geral", false);
}

/* ------------------------------------------------------------------
   11. EXPORTAÇÃO CSV
   ------------------------------------------------------------------ */
function toCsv(rows, columns) {
  const escape = (v) => {
    if (v === null || v === undefined) return "";
    const s = String(v).replace(/"/g, '""');
    return /[;\\n"]/.test(s) ? `"${s}"` : s;
  };
  const header = columns.map((c) => c[1]).join(";");
  const lines = rows.map((r) => columns.map((c) => escape(typeof c[2] === "function" ? c[2](r) : r[c[0]])).join(";"));
  return [header, ...lines].join("\\n");
}
function downloadCsv(content, filename) {
  const blob = new Blob(["\\uFEFF" + content], { type: "text/csv;charset=utf-8;" });
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url; a.download = filename;
  document.body.appendChild(a); a.click(); document.body.removeChild(a);
  URL.revokeObjectURL(url);
}

/* ------------------------------------------------------------------
   12. ATUALIZAÇÃO GERAL DO DASHBOARD
   ------------------------------------------------------------------ */
function updateOverview(rows, students) {
  renderKpis(calculateGeneralMetrics(rows));
  createHistogram(rows);
  createBoxplot(students);
  createDonut(rows);
  createDisciplinasPorAluno(students);
  createFaixasMedia(students);
  createReprovacoesPorAluno(students);
}

function updateDisciplines(rows, disc) {
  renderDisciplinasTable(disc);
  createRankAprovacao(disc);
  createRankReprovacao(disc);
  createBarrasAgrupadas(disc);
  createScatterDisciplinas(disc);
  renderDisciplinasAtencao(disc);
}

function updateStudents(rows, students) {
  createScatterAlunos(students);
  renderAlunosTable(students);
  renderAlunosAtencao(students);

  // coorte select
  const coorteSel = document.getElementById("coorteSelect");
  const coortes = uniqueSorted(students.map((s) => (s.anoIngresso !== null ? `${s.semestreIngresso}º/20${String(s.anoIngresso).padStart(2, "0")}` : null)));
  const currentCoorte = coorteSel.value;
  coorteSel.innerHTML = coortes.map((c) => `<option value="${c}">${c}</option>`).join("") || `<option value="">—</option>`;
  if (coortes.includes(currentCoorte)) coorteSel.value = currentCoorte;
  renderCoorteStats(students);

  // aluno select
  const alunoSel = document.getElementById("alunoSelect");
  const currentAluno = alunoSel.value;
  alunoSel.innerHTML = students.slice().sort((a, b) => a.nome.localeCompare(b.nome, "pt-BR")).map((s) => `<option value="${s.matricula}">${s.nome}</option>`).join("");
  if (students.some((s) => s.matricula === currentAluno)) alunoSel.value = currentAluno;
  else if (students.length) alunoSel.value = students[0].matricula;
  createTrajetoria(students, alunoSel.value);
}

function renderCoorteStats(students) {
  const sel = document.getElementById("coorteSelect");
  const val = sel.value;
  const el = document.getElementById("coorteStats");
  if (!val) { el.innerHTML = `<div class="empty-state">Sem coortes disponíveis no recorte atual.</div>`; return; }
  const [semP, anoP] = val.split("º/20");
  const grupo = students.filter((s) => s.semestreIngresso === parseInt(semP, 10) && s.anoIngresso === parseInt(anoP, 10));
  if (!grupo.length) { el.innerHTML = `<div class="empty-state">Sem alunos nesta coorte.</div>`; return; }
  const medias = grupo.map((s) => s.media).filter((m) => m !== null);
  const media = medias.length ? medias.reduce((a, b) => a + b, 0) / medias.length : null;
  const discMedia = grupo.reduce((a, s) => a + s.inscritas, 0) / grupo.length;
  const totalAp = grupo.reduce((a, s) => a + s.aprovadas, 0);
  const totalRep = grupo.reduce((a, s) => a + s.reprovadas, 0);
  const taxa = (totalAp + totalRep) ? totalAp / (totalAp + totalRep) : null;
  const items = [
    ["Nº de alunos", fmtInt(grupo.length)], ["Média das notas", fmtNum(media)],
    ["Disciplinas / aluno", fmtNum(discMedia)], ["Taxa média de aprovação", fmtPct(taxa)],
    ["Reprovações / aluno", fmtNum(grupo.reduce((a, s) => a + s.reprovadas, 0) / grupo.length)],
  ];
  el.innerHTML = items.map(([l, v]) => `
    <div style="background:#fbfcfe; border:1px solid var(--line-soft); border-radius:9px; padding:8px 10px;">
      <div style="font-size:10.5px; color:var(--muted); text-transform:uppercase;">${l}</div>
      <div class="num" style="font-size:15px; font-weight:600;">${v}</div>
    </div>`).join("");
}

function refreshAll() {
  const rows = applyFilters();
  const students = calculateStudentMetrics(rows);
  const disc = calculateDisciplineMetrics(rows);

  renderChips();
  updateOverview(rows, students);
  updateDisciplines(rows, disc);
  updateStudents(rows, students);
  if (STATE.activeTab === "comparacao") renderComparacao();

  document.getElementById("statusRegistros").textContent = `Registros analisados: ${fmtInt(rows.length)} (de ${fmtInt(PROCESSED.length)} no total)`;
  document.getElementById("statusSemestres").textContent = `Semestres encontrados: ${fmtInt(uniqueSorted(PROCESSED.map((r) => r.semestre)).length)}`;
}

/* ------------------------------------------------------------------
   13. LIGAÇÃO DE EVENTOS (UI)
   ------------------------------------------------------------------ */
function bindFilterInputs() {
  document.getElementById("semestreSelect").addEventListener("change", (e) => { STATE.filters.semestre = e.target.value; refreshAll(); });

  const applyBtn = document.getElementById("btnAplicarFiltros");
  applyBtn.addEventListener("click", () => {
    STATE.filters.anoIngresso = document.getElementById("fAnoIngresso").value;
    STATE.filters.semIngresso = document.getElementById("fSemIngresso").value;
    STATE.filters.disciplina = document.getElementById("fDisciplina").value;
    STATE.filters.codigo = document.getElementById("fCodigo").value;
    STATE.filters.turma = document.getElementById("fTurma").value;
    STATE.filters.situacao = document.getElementById("fSituacao").value;
    const min = document.getElementById("fNotaMin").value;
    const max = document.getElementById("fNotaMax").value;
    STATE.filters.notaMin = min === "" ? null : parseFloat(min.replace(",", "."));
    STATE.filters.notaMax = max === "" ? null : parseFloat(max.replace(",", "."));
    refreshAll();
  });

  document.getElementById("btnLimparFiltros").addEventListener("click", () => {
    STATE.filters = { semestre: "", anoIngresso: "", semIngresso: "", disciplina: "", codigo: "", turma: "", situacao: "", notaMin: null, notaMax: null };
    document.getElementById("semestreSelect").value = "";
    ["fAnoIngresso", "fSemIngresso", "fDisciplina", "fCodigo", "fTurma", "fSituacao"].forEach((id) => (document.getElementById(id).value = ""));
    document.getElementById("fNotaMin").value = "";
    document.getElementById("fNotaMax").value = "";
    refreshAll();
  });

  document.getElementById("btnExportar").addEventListener("click", () => {
    const rows = applyFilters();
    const csv = toCsv(rows, [
      ["nome", "Nome"], ["matricula", "Matricula"], ["semestre", "Semestre"], ["codigo", "Codigo"], ["turma", "Turma"],
      ["disciplina", "Disciplina"], ["frequencia", "Frequencia"], ["nota", "Nota"], ["notaVS", "NotaVS"],
      ["semestreIngresso", "SemestreIngresso"], ["anoIngresso", "AnoIngresso"], ["notaFinal", "NotaFinal"], ["aprovado", "Aprovado"],
    ]);
    downloadCsv(csv, "dados_filtrados.csv");
  });

  document.getElementById("binsSelect").addEventListener("change", () => createHistogram(applyFilters()));
  document.getElementById("rankApTop").addEventListener("change", () => createRankAprovacao(calculateDisciplineMetrics(applyFilters())));
  document.getElementById("rankRepTop").addEventListener("change", () => createRankReprovacao(calculateDisciplineMetrics(applyFilters())));
  document.getElementById("rankRepMode").addEventListener("change", () => createRankReprovacao(calculateDisciplineMetrics(applyFilters())));
  document.getElementById("barOrder").addEventListener("change", () => createBarrasAgrupadas(calculateDisciplineMetrics(applyFilters())));

  document.getElementById("discSearch").addEventListener("input", (e) => { STATE.disc.search = e.target.value; STATE.disc.page = 1; renderDisciplinasTable(calculateDisciplineMetrics(applyFilters())); });
  document.getElementById("discExport").addEventListener("click", () => {
    const disc = calculateDisciplineMetrics(applyFilters());
    const csv = toCsv(disc, [["codigo", "Codigo"], ["disciplina", "Disciplina"], ["inscritos", "Inscritos"], ["aprovados", "Aprovados"], ["reprovados", "Reprovados"], ["taxaAprovacao", "TaxaAprovacao"], ["taxaReprovacao", "TaxaReprovacao"], ["media", "Media"], ["mediana", "Mediana"]]);
    downloadCsv(csv, "disciplinas.csv");
  });

  document.getElementById("alunoSearch").addEventListener("input", (e) => { STATE.aluno.search = e.target.value; STATE.aluno.page = 1; renderAlunosTable(calculateStudentMetrics(applyFilters())); });
  document.getElementById("alunoSortSelect").addEventListener("change", () => renderAlunosTable(calculateStudentMetrics(applyFilters())));
  document.getElementById("alunoExport").addEventListener("click", () => {
    const students = calculateStudentMetrics(applyFilters());
    const csv = toCsv(students, [["nome", "Nome"], ["matricula", "Matricula"], ["media", "Media"], ["inscritas", "DisciplinasInscritas"], ["aprovadas", "DisciplinasAprovadas"], ["reprovadas", "DisciplinasReprovadas"], ["taxaAprovacao", "TaxaAprovacao"]]);
    downloadCsv(csv, "alunos.csv");
  });

  document.getElementById("coorteSelect").addEventListener("change", () => renderCoorteStats(calculateStudentMetrics(applyFilters())));
  document.getElementById("alunoSelect").addEventListener("change", (e) => createTrajetoria(calculateStudentMetrics(applyFilters()), e.target.value));
}

function bindTabs() {
  document.querySelectorAll(".tab-btn").forEach((btn) => {
    btn.addEventListener("click", () => {
      document.querySelectorAll(".tab-btn").forEach((b) => b.classList.remove("active"));
      btn.classList.add("active");
      document.querySelectorAll(".tab-panel").forEach((p) => p.classList.add("hidden"));
      document.getElementById("panel-" + btn.dataset.tab).classList.remove("hidden");
      STATE.activeTab = btn.dataset.tab;
      if (btn.dataset.tab === "comparacao") renderComparacao();
      window.dispatchEvent(new Event("resize")); // força Plotly a redimensionar
    });
  });
}

/* ------------------------------------------------------------------
   14. INICIALIZAÇÃO
   ------------------------------------------------------------------ */
function init() {
  initFilterOptions();
  bindFilterInputs();
  bindTabs();
  refreshAll();
}

if (document.readyState === "loading") document.addEventListener("DOMContentLoaded", init);
else init();

})();
"""


def limpa_valor(v):
    """Converte NaN/None em None para virar "null" em JSON valido."""
    if v is None:
        return None
    if isinstance(v, float) and math.isnan(v):
        return None
    return v


def le_dados_excel(caminho_entrada: str):
    """Le a aba "Dados" do Excel e devolve uma lista de dicionarios
    prontos para virar JSON (sem NaN, que nao e JSON valido)."""
    df = pd.read_excel(caminho_entrada, sheet_name="Dados")

    colunas_esperadas = [
        "Nome", "Matricula", "Semestre", "Codigo", "Turma",
        "Disciplina", "Frequencia", "Nota", "NotaVS", "Observacao",
    ]
    faltando = [c for c in colunas_esperadas if c not in df.columns]
    if faltando:
        print(f"Aviso: colunas nao encontradas na aba Dados: {faltando}")

    registros = []
    for _, linha in df.iterrows():
        registro = {col: limpa_valor(linha[col]) for col in df.columns}
        registros.append(registro)
    return registros


def gera_dashboard(caminho_entrada: str, caminho_saida: str):
    registros = le_dados_excel(caminho_entrada)
    dados_json = json.dumps(registros, ensure_ascii=False, default=str)

    bloco_final = (
        "<script>\nwindow.__RAW_DATA__ = " + dados_json + ";\n</script>\n"
        "<script>\n" + DASHBOARD_JS + "\n</script>\n"
        "</body>"
    )

    html_final = HTML_BEFORE_BODY_CLOSE + bloco_final + HTML_AFTER_BODY_CLOSE

    with open(caminho_saida, "w", encoding="utf-8") as f:
        f.write(html_final)

    print(f"Dashboard gerado: {caminho_saida}")
    print(f"Registros embutidos: {len(registros)}")


if __name__ == "__main__":
    entrada = sys.argv[1] if len(sys.argv) > 1 else "Teste.xlsx"
    saida = sys.argv[2] if len(sys.argv) > 2 else "dashboard_academico.html"

    if not saida.lower().endswith(".html"):
        saida += ".html"
        print(f"Aviso: a saida deve ser .html. Ajustado para: {saida}")

    gera_dashboard(entrada, saida)
