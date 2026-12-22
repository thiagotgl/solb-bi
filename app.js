/* BI SOLB: replica dos 6 painéis Excel (abas DASHBOARD) no navegador.
   Cada gráfico segue a tabela dinâmica do Excel de origem: mesmos campos, mesmos
   filtros (segmentações) ligados, mesma ordenação, Top N e mesmas fórmulas de %. */
'use strict';

Chart.register(ChartDataLabels);
Chart.defaults.font.family = 'Calibri, "Segoe UI", Arial, sans-serif';
Chart.defaults.font.size = 12;
Chart.defaults.color = '#404040';
Chart.defaults.maintainAspectRatio = false;
Chart.defaults.animation = false;
Chart.defaults.plugins.legend.display = false;
Chart.defaults.plugins.datalabels.display = false;
Chart.defaults.scales.linear.ticks.callback = (v) => (Number.isInteger(v) ? String(v) : String(v).replace('.', ','));

const COR = { azul: '#203864', azul2: '#1f4e79', azul3: '#2e75b6', verde: '#375623', cinza: '#a5a5a5', linha: '#7f7f7f', grade: '#d9d9d9' };
const MESES = ['JANEIRO', 'FEVEREIRO', 'MARÇO', 'ABRIL', 'MAIO', 'JUNHO', 'JULHO', 'AGOSTO', 'SETEMBRO', 'OUTUBRO', 'NOVEMBRO', 'DEZEMBRO'];
const ordemMes = (m) => { const i = MESES.indexOf(String(m).toUpperCase().replace('MARCO', 'MARÇO')); return i < 0 ? 99 : i; };

// ---------------------------------------------------------------- formatação pt-BR
const fInt = (v) => String(Math.round(v || 0));
const fDec = (v, d = 2) => (v || 0).toFixed(d).replace('.', ',');
const fPct = (v, d = 2) => (isFinite(v) ? (v * 100).toFixed(d).replace('.', ',') : '0,' + '0'.repeat(d)) + '%';
const el = (tag, cls, html) => { const e = document.createElement(tag); if (cls) e.className = cls; if (html != null) e.innerHTML = html; return e; };
const esc = (s) => String(s).replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));

// ---------------------------------------------------------------- base de dados
class Base {
  constructor(p) {
    this.dims = p.dims; this.medidas = p.medidas; this.dic = p.dic; this.linhas = p.linhas;
    this.pos = Object.fromEntries(p.dims.map((d, i) => [d, i]));
    this.mpos = Object.fromEntries(p.medidas.map((m, i) => [m, p.dims.length + i]));
  }
  valores(dim) { return this.dic[dim].slice(); }
  // filtros: { dim: Set de textos | null(=todos) | função(texto)->bool }
  filtrar(filtros) {
    const testes = [];
    for (const [dim, f] of Object.entries(filtros)) {
      if (f == null) continue;
      const i = this.pos[dim], dic = this.dic[dim];
      const ok = dic.map((v) => (typeof f === 'function' ? f(v) : f.has(v)));
      testes.push([i, ok]);
    }
    return this.linhas.filter((r) => testes.every(([i, ok]) => ok[r[i]]));
  }
  total(filtros, medida) {
    const j = this.mpos[medida]; let s = 0;
    for (const r of this.filtrar(filtros)) s += r[j];
    return s;
  }
  agrupar(filtros, dim, medidas) {
    const i = this.pos[dim], js = medidas.map((m) => this.mpos[m]), out = new Map();
    for (const r of this.filtrar(filtros)) {
      const k = this.dic[dim][r[i]];
      let a = out.get(k); if (!a) { a = medidas.map(() => 0); out.set(k, a); }
      js.forEach((j, n) => (a[n] += r[j]));
    }
    return out; // Map texto -> [somas]
  }
}

// Top N como no filtro "10 Primeiros" do Excel (empates no limite entram) e ordenado do maior para o menor.
function topN(mapa, n) {
  const arr = [...mapa.entries()].sort((a, b) => b[1][0] - a[1][0]);
  if (!n || arr.length <= n) return arr;
  const corte = arr[n - 1][1][0];
  return arr.filter((x, i) => i < n || x[1][0] === corte);
}
const porMes = (mapa, todos12) => {
  const chaves = todos12 ? MESES.slice() : [...mapa.keys()].sort((a, b) => ordemMes(a) - ordemMes(b));
  return chaves.map((m) => [m, mapa.get(m) || [0, 0, 0]]);
};

// ---------------------------------------------------------------- filtros (segmentação)
class Filtro {
  constructor({ titulo, valores, padrao = 'todos', ordem = 'alfa', colunas = 1, onMuda }) {
    this.titulo = titulo; this.colunas = colunas; this.onMuda = onMuda; this.multi = false;
    const v = valores.slice();
    if (ordem === 'mes') v.sort((a, b) => ordemMes(a) - ordemMes(b) || a.localeCompare(b));
    else if (ordem === 'num') v.sort((a, b) => Number(a) - Number(b));
    else v.sort((a, b) => a.localeCompare(b, 'pt-BR'));
    const iv = v.indexOf('(vazio)'); if (iv >= 0) v.push(v.splice(iv, 1)[0]); // Excel põe "(vazio)" no fim
    this.valores = v;
    const ult = v.filter((x) => x !== '(vazio)');
    this.sel = padrao === 'ultimo' ? new Set([ult[ult.length - 1]]) : padrao === 'primeiro' ? new Set([v[0]]) : null;
  }
  get set() { return this.sel; }
  get rotulo() { return this.sel && this.sel.size === 1 ? [...this.sel][0] : this.sel ? 'Vários' : 'Todos'; }
  render() {
    const box = el('div', 'filtro');
    const topo = el('div', 'filtro-topo');
    topo.append(el('span', null, esc(this.titulo)));
    const bMulti = el('button', null, '☰'); bMulti.title = 'Seleção múltipla'; bMulti.type = 'button';
    bMulti.setAttribute('aria-pressed', 'false');
    bMulti.onclick = () => { this.multi = !this.multi; bMulti.setAttribute('aria-pressed', String(this.multi)); };
    const bLimpa = el('button', null, '✕'); bLimpa.title = 'Limpar filtro'; bLimpa.type = 'button';
    bLimpa.onclick = () => { this.sel = null; this.pintar(); this.onMuda && this.onMuda(); };
    topo.append(bMulti, bLimpa);
    this.lista = el('div', 'filtro-lista' + (this.colunas === 2 ? ' colunas2' : ''));
    this.botoes = this.valores.map((v) => {
      const b = el('button', 'item', esc(v)); b.type = 'button'; b.title = v;
      b.onclick = (ev) => {
        if (this.multi || ev.ctrlKey || ev.metaKey) {
          const s = new Set(this.sel || this.valores);
          s.has(v) ? s.delete(v) : s.add(v);
          this.sel = s.size === 0 || s.size === this.valores.length ? null : s;
        } else this.sel = new Set([v]);
        this.pintar(); this.onMuda && this.onMuda();
      };
      this.lista.append(b); return b;
    });
    box.append(topo, this.lista);
    this.pintar();
    return box;
  }
  pintar() {
    this.botoes.forEach((b, i) => {
      const on = !this.sel || this.sel.has(this.valores[i]);
      b.classList.toggle('sel', on); b.setAttribute('aria-pressed', String(on));
    });
    if (this.sel && this.sel.size === 1) {
      const b = this.botoes[this.valores.indexOf([...this.sel][0])];
      if (b) requestAnimationFrame(() => { const l = this.lista; if (b.offsetTop < l.scrollTop || b.offsetTop > l.scrollTop + l.clientHeight - b.offsetHeight) l.scrollTop = b.offsetTop - l.offsetTop - 4; });
    }
  }
}

// ---------------------------------------------------------------- gráficos
const pluginCentro = {
  id: 'centro',
  afterDraw(chart, _a, o) {
    if (!o || o.texto == null) return;
    const { ctx, chartArea: { left, right, top, bottom } } = chart;
    const x = (left + right) / 2, y = (top + bottom) / 2, r = Math.min(right - left, bottom - top) / 2;
    ctx.save(); ctx.textAlign = 'center'; ctx.textBaseline = 'middle'; ctx.fillStyle = COR.azul2;
    ctx.font = `700 ${Math.max(14, Math.round(r * 0.28))}px Calibri, "Segoe UI", Arial`;
    ctx.fillText(o.texto, x, o.sub ? y - r * 0.08 : y);
    if (o.sub) { ctx.font = `${Math.max(11, Math.round(r * 0.14))}px Calibri, Arial`; ctx.fillStyle = '#555'; ctx.fillText(o.sub, x, y + r * 0.2); }
    ctx.restore();
  },
};
Chart.register(pluginCentro);

function cartao(titulo, { centro = false, cls = '' } = {}) {
  const c = el('div', 'card ' + cls);
  const h = el('h2', centro ? 'centro' : null, esc(titulo)); c.append(h);
  const g = el('div', 'grafico'); const cv = el('canvas'); g.append(cv); c.append(g);
  c.titulo = h; c.canvas = cv; return c;
}

function rosca(canvas) {
  const ch = new Chart(canvas, {
    type: 'doughnut',
    data: { labels: [''], datasets: [{ data: [1], backgroundColor: [COR.azul2], borderWidth: 0 }] },
    options: { cutout: '68%', plugins: { tooltip: { enabled: false }, centro: { texto: '0' } }, layout: { padding: 6 } },
  });
  return { set(valor, sub) { ch.options.plugins.centro.texto = valor; ch.options.plugins.centro.sub = sub || null; ch.update(); } };
}

const rotBarra = { display: (c) => c.dataset.data[c.dataIndex] > 0, color: '#fff', anchor: 'start', align: 'end', offset: 2, font: { size: 11 }, formatter: (v) => fInt(v), clip: true };

// Linha de % em laranja, numa faixa própria acima das barras (mesmo visual de Agendados x Realizados).
// As barras ficam com ~3/4 da altura; o 0% da linha cai em 80% da altura e o maior % em 94%.
// Com muitos itens (convênios, tipos) os % ficam na vertical para não encavalar.
const apertado = (ch) => ch.width / (ch.data.labels.length || 1) < 42;
const linhaLaranja = (casasPct) => ({ borderColor: '#ed7d31', backgroundColor: '#ed7d31', borderWidth: 2, pointRadius: 3,
  datalabels: { display: true, align: 'top', rotation: (c) => (apertado(c.chart) ? -90 : 0), color: '#c55a11', font: { size: 11, weight: 700 }, formatter: (v) => fPct(v, casasPct) } });
function faixaLinha(ch, pct) {
  const alt = (Math.max(0, ...pct.filter(isFinite)) || 1) / (apertado(ch) ? 0.08 : 0.14);
  ch.options.scales.p.min = -0.8 * alt; ch.options.scales.p.max = 0.2 * alt;
}

// Barras por mês com linha de % (como os gráficos "Total ... Por Mês")
function barrasMes(canvas, { casasPct = 1, laranja = false } = {}) {
  const ch = new Chart(canvas, {
    data: {
      labels: [], datasets: [
        { type: 'line', data: [], borderColor: COR.linha, borderWidth: 1.2, pointRadius: 0, yAxisID: 'p', order: 0,
          datalabels: { display: true, align: 'top', anchor: 'end', color: '#222', font: { size: 11, weight: 600 }, formatter: (v) => fPct(v, casasPct) }, ...(laranja ? linhaLaranja(casasPct) : {}) },
        { type: 'bar', data: [], backgroundColor: COR.azul, yAxisID: 'y', order: 1, barPercentage: 0.7, datalabels: rotBarra },
      ],
    },
    options: {
      layout: { padding: { top: 18 } },
      scales: { y: { beginAtZero: true, grace: laranja ? '33%' : 0, grid: { color: COR.grade } }, p: { display: false, beginAtZero: true, grace: '12%' }, x: { grid: { display: false }, ticks: { font: { size: 11 }, autoSkip: false, maxRotation: 45 } } },
      plugins: { tooltip: { callbacks: { label: (c) => (c.dataset.type === 'line' ? fPct(c.raw, 2) : fInt(c.raw)) } } },
    },
  });
  return { set(labels, qtd, pct) { ch.data.labels = labels; ch.data.datasets[1].data = qtd; ch.data.datasets[0].data = pct; if (laranja) faixaLinha(ch, pct); ch.update(); } };
}

// Barras verticais com rótulo de quantidade e % (Top / por convênio / por unidade filtrado)
function barrasV(canvas, { casasPct = 2, linha = true, rotacao = 45, laranja = false } = {}) {
  const ds = [{ type: 'bar', data: [], backgroundColor: COR.azul, yAxisID: 'y', order: 1, barPercentage: 0.75, datalabels: rotBarra }];
  if (linha) ds.unshift({ type: 'line', data: [], borderColor: COR.linha, borderWidth: 1, pointRadius: 0, yAxisID: 'p', order: 0,
    datalabels: { display: true, align: 'top', anchor: 'end', color: '#222', font: { size: 10 }, formatter: (v) => fPct(v, casasPct) }, ...(laranja ? linhaLaranja(casasPct) : {}) });
  const ch = new Chart(canvas, {
    data: { labels: [], datasets: ds },
    options: {
      layout: { padding: { top: 18 } },
      scales: { y: { beginAtZero: true, grace: laranja ? '33%' : 0, grid: { color: COR.grade } }, p: { display: false, beginAtZero: true, grace: '12%' },
        x: { grid: { display: false }, ticks: { font: { size: 10 }, autoSkip: false, maxRotation: rotacao, minRotation: 0 } } },
      plugins: { tooltip: { callbacks: { label: (c) => (c.dataset.type === 'line' ? fPct(c.raw, 2) : fInt(c.raw)) } } },
    },
  });
  return { set(labels, qtd, pct) { ch.data.labels = labels; ch.data.datasets[linha ? 1 : 0].data = qtd; if (linha) ch.data.datasets[0].data = pct; if (linha && laranja) faixaLinha(ch, pct); ch.update(); } };
}

// Barras horizontais (Top 10 etc.): quantidade dentro da barra e % na ponta
function barrasH(canvas, { casasPct = 2, cor = COR.azul, comPct = true } = {}) {
  const ch = new Chart(canvas, {
    type: 'bar',
    data: { labels: [], datasets: [{ data: [], pct: [], backgroundColor: cor, barPercentage: 0.7, categoryPercentage: 0.9,
      datalabels: { display: true, labels: {
        q: { anchor: 'start', align: 'end', color: '#fff', font: { size: 11 }, formatter: (v) => fInt(v), display: (c) => c.dataset.data[c.dataIndex] > 0 },
        p: { anchor: 'end', align: 'end', color: '#222', font: { size: 11 }, display: comPct, formatter: (v, c) => fPct(c.dataset.pct[c.dataIndex], casasPct) },
      } } }] },
    options: {
      indexAxis: 'y', layout: { padding: { right: comPct ? 56 : 8 } },
      scales: { x: { beginAtZero: true, grid: { color: COR.grade } }, y: { grid: { display: false }, ticks: { autoSkip: false, font: { size: 11 } } } },
      plugins: { tooltip: { callbacks: { label: (c) => fInt(c.raw) + (comPct ? '  (' + fPct(c.dataset.pct[c.dataIndex], 2) + ')' : '') } } },
    },
  });
  return {
    set(labels, qtd, pct) {
      ch.data.labels = labels; ch.data.datasets[0].data = qtd; ch.data.datasets[0].pct = pct || [];
      ch.canvas.parentNode.style.minHeight = Math.max(200, labels.length * 26 + 40) + 'px';
      ch.update();
    },
  };
}

function pizza(canvas) {
  const cores = ['#203864', '#2f5597', '#8faadc', '#b4c7e7', '#dae3f3', '#44546a', '#adb9ca'];
  const ch = new Chart(canvas, {
    type: 'pie',
    data: { labels: [], datasets: [{ data: [], pct: [], backgroundColor: cores, borderColor: '#fff', borderWidth: 1,
      datalabels: { display: (c) => c.dataset.data[c.dataIndex] > 0, anchor: 'end', align: 'start', offset: 6, color: (c) => (c.dataIndex < 2 ? '#fff' : '#222'), font: { size: 11 },
        formatter: (v, c) => fInt(v) + '; ' + fPct(c.dataset.pct[c.dataIndex], 2) } }] },
    options: { plugins: { legend: { display: true, position: 'bottom', labels: { boxWidth: 10, font: { size: 11 } } } }, layout: { padding: 8 } },
  });
  return { set(labels, qtd, pct) { ch.data.labels = labels; ch.data.datasets[0].data = qtd; ch.data.datasets[0].pct = pct; ch.update(); } };
}

// Barras agrupadas (3CX e tempos)
function agrupado(canvas, series, { casas = 0 } = {}) {
  const ch = new Chart(canvas, {
    type: 'bar',
    data: { labels: [], datasets: series.map((s) => ({ label: s.nome, data: [], backgroundColor: s.cor, barPercentage: 0.85, categoryPercentage: 0.8,
      datalabels: { display: (c) => c.dataset.data[c.dataIndex] !== 0, anchor: 'end', align: 'top', color: '#222', font: { size: 11, weight: 600 }, formatter: s.fmt || ((v) => fDec(v, casas)) } })) },
    options: {
      layout: { padding: { top: 16 } },
      scales: { y: { beginAtZero: true, grid: { color: COR.grade } }, x: { grid: { display: false }, ticks: { autoSkip: false, font: { size: 11 } } } },
      plugins: { legend: { display: true, position: 'bottom', labels: { boxWidth: 10, font: { size: 11 } } },
        tooltip: { callbacks: { label: (c) => c.dataset.label + ': ' + (series[c.datasetIndex].fmt || ((v) => fDec(v, casas)))(c.raw) } } },
    },
  });
  return { set(labels, arrays) { ch.data.labels = labels; arrays.forEach((a, i) => (ch.data.datasets[i].data = a)); ch.update(); } };
}

function kpi(titulo) {
  const c = el('div', 'card kpi'); c.append(el('h2', 'centro', esc(titulo)));
  const v = el('div', 'valor', '0'); c.append(v);
  c.set = (txt) => (v.textContent = txt); return c;
}

// ---------------------------------------------------------------- montagem da folha
function folha(titulo) {
  const f = el('div', 'folha');
  const cab = el('div', 'cabecalho'); cab.append(el('h1', null, esc(titulo)));
  const logo = el('img'); logo.src = 'img/solb.png'; logo.alt = 'SOLB'; cab.append(logo);
  f.append(cab);
  f.linha = (cls, ...itens) => { f.append(el('div', 'faixa')); const b = el('div', 'bloco ' + cls); itens.forEach((i) => b.append(i)); f.append(b); return b; };
  f.sub = (cls, ...itens) => { const b = el('div', 'bloco ' + cls); b.style.paddingTop = '0'; itens.forEach((i) => b.append(i)); f.append(b); return b; };
  return f;
}
const coluna = (...itens) => { const c = el('div', 'col-filtros'); itens.forEach((i) => c.append(i)); return c; };

// ================================================================= PAINÉIS
const PAINEIS = {};

// ---------- AGENDAMENTOS (Biodata)
PAINEIS.agend = { nome: 'Agendamentos', montar(D) {
  const B = new Base(D.paineis.agend);
  const F = folha('Painel de Agendamentos (Biodata)');
  const atual = () => upd();
  const fAno = new Filtro({ titulo: 'Ano', valores: B.valores('ano'), padrao: 'ultimo', ordem: 'num', onMuda: atual });
  const fMes = new Filtro({ titulo: 'Mês', valores: B.valores('mes'), ordem: 'mes', onMuda: atual });
  const cTot = cartao('Total Geral de Agendamentos', { centro: true }), cMes = cartao('Total de Agendamentos Por Mês'), cTop = cartao('TOP 10', { cls: 'alto' });
  F.linha('g-1-1-3', fAno.render(), cTot, cMes);
  F.linha('g-1-4', fMes.render(), cTop);
  document.getElementById('conteudo').append(F);
  const gTot = rosca(cTot.canvas), gMes = barrasMes(cMes.canvas, { laranja: true }), gTop = barrasH(cTop.canvas);
  function upd() {
    const fa = { ano: fAno.set };
    const total = B.total(fa, 'qtd'); gTot.set(fInt(total));
    const pm = porMes(B.agrupar(fa, 'mes', ['qtd']), true);
    gMes.set(pm.map((x) => x[0]), pm.map((x) => x[1][0]), pm.map((x) => (total ? x[1][0] / total : 0)));
    const top = topN(B.agrupar({ ano: fAno.set, mes: fMes.set }, 'usuario', ['qtd']), 10);
    const st = top.reduce((s, x) => s + x[1][0], 0); // "% do total" da tabela dinâmica (sobre os 10 exibidos)
    gTop.set(top.map((x) => x[0]), top.map((x) => x[1][0]), top.map((x) => x[1][0] / st));
  }
  F.atualizar = upd; return F;
} };

// ---------- ATENDIMENTOS (Biodata)
PAINEIS.atend = { nome: 'Atendimentos', montar(D) {
  const B = new Base(D.paineis.atend), K = D.constantes.atend_pct;
  const F = folha('Painel de Atendimentos (Biodata)');
  const a = () => upd();
  const fAno = new Filtro({ titulo: 'Ano', valores: B.valores('ano'), padrao: 'ultimo', ordem: 'num', onMuda: a });
  const fMes = new Filtro({ titulo: 'Mês', valores: B.valores('mes'), ordem: 'mes', onMuda: a });
  const fMes1 = new Filtro({ titulo: 'Mês', valores: B.valores('mes'), ordem: 'mes', colunas: 2, onMuda: a });
  const fUni = new Filtro({ titulo: 'Unidade', valores: B.valores('unidade'), onMuda: a });
  const fMed = new Filtro({ titulo: 'Médico', valores: B.valores('medico'), padrao: 'primeiro', onMuda: a });
  const fTipo = new Filtro({ titulo: 'Tipo', valores: B.valores('tipo'), onMuda: a });
  const fMes2 = new Filtro({ titulo: 'Mês', valores: B.valores('mes'), ordem: 'mes', onMuda: a });
  const fConv = new Filtro({ titulo: 'Convênio', valores: B.valores('convenio'), padrao: 'primeiro', onMuda: a });

  const cTot = cartao('Total Geral de Atendimentos', { centro: true }), cMes = cartao('Total de Atendimentos Por Mês');
  const cMed = cartao('TOP 10 - Atendimentos por Médico', { cls: 'alto' });
  const cTipo = cartao('Total de Atendimentos por Tipo', { centro: true, cls: 'alto' }), cConvTop = cartao('TOP 10 - Atendimentos por Convênio', { cls: 'alto' });
  const cUni = cartao('Total de Atendimentos por Unidade');
  const cConv = cartao('Total de Atendimentos por Convenio (Filtrado por Mês e Unidade)', { cls: 'muitoalto' });
  const cMedMes = cartao('TOTAL DE ATENDIMENTO POR MÊS - FILTRADO POR PROFISSIONAL', { centro: true, cls: 'alto' });
  const cMedUni = cartao('TOTAL DE ATENDIMENTO POR UNIDADE - FILTRADO POR PROFISSIONAL E POR MÊS', { centro: true });
  const cMedia = cartao('Média mensal', { centro: true }), cConvMes = cartao('MEDIA MENSAL E TOTAL DE ATENDIMENTOS POR MÊS - FILTRADO POR CONVENIO', { centro: true });

  F.linha('g-1-1-3', fAno.render(), cTot, cMes);
  F.linha('g-1-4', fMes.render(), cMed);
  F.sub('g-1-2', cTipo, cConvTop);
  F.sub('g-full', cUni);
  F.linha('g-filtros2', fMes1.render(), fUni.render());
  F.sub('g-full', cConv);
  F.linha('g-1-4', coluna(fMed.render(), fTipo.render()), cMedMes);
  F.sub('g-1-4', fMes2.render(), cMedUni);
  F.linha('g-1-1-3', fConv.render(), cMedia, cConvMes);

  document.getElementById('conteudo').append(F);
  const gTot = rosca(cTot.canvas), gMes = barrasMes(cMes.canvas, { laranja: true }), gMed = barrasH(cMed.canvas), gTipo = pizza(cTipo.canvas);
  const gConvTop = barrasH(cConvTop.canvas), gUni = barrasH(cUni.canvas), gConv = barrasV(cConv.canvas, { laranja: true, rotacao: 60 });
  const gMedMes = barrasV(cMedMes.canvas, { laranja: true }), gMedUni = barrasV(cMedUni.canvas, { laranja: true, rotacao: 0 }), gMedia = rosca(cMedia.canvas), gConvMes = barrasV(cConvMes.canvas, { laranja: true });
  const serie = (arr) => [arr.map((x) => x[0]), arr.map((x) => x[1][0]), arr.map((x) => x[1][0] / K)];

  function upd() {
    const fa = { ano: fAno.set };
    const total = B.total(fa, 'qtd'); gTot.set(fInt(total));
    const pm = porMes(B.agrupar(fa, 'mes', ['qtd']), true);
    gMes.set(pm.map((x) => x[0]), pm.map((x) => x[1][0]), pm.map((x) => (total ? x[1][0] / total : 0)));
    const f1 = { ano: fAno.set, mes: fMes.set };
    gMed.set(...serie(topN(B.agrupar(f1, 'medico', ['qtd']), 10)));
    const tp = [...B.agrupar(f1, 'tipo', ['qtd']).entries()].sort((x, y) => x[0].localeCompare(y[0]));
    const stp = tp.reduce((s, x) => s + x[1][0], 0);
    gTipo.set(tp.map((x) => x[0]), tp.map((x) => x[1][0]), tp.map((x) => (stp ? x[1][0] / stp : 0)));
    gConvTop.set(...serie(topN(B.agrupar(f1, 'convenio', ['qtd']), 10)));
    gUni.set(...serie(topN(B.agrupar(f1, 'unidade', ['qtd']))));
    gConv.set(...serie(topN(B.agrupar({ ano: fAno.set, mes: fMes1.set, unidade: fUni.set }, 'convenio', ['qtd']))));
    cMedMes.titulo.textContent = 'TOTAL DE ATENDIMENTO POR MÊS - FILTRADO POR PROFISSIONAL (' + fMed.rotulo + ')';
    gMedMes.set(...serie(porMes(B.agrupar({ ano: fAno.set, medico: fMed.set, tipo: fTipo.set }, 'mes', ['qtd']))));
    gMedUni.set(...serie(topN(B.agrupar({ ano: fAno.set, medico: fMed.set, tipo: fTipo.set, mes: fMes2.set }, 'unidade', ['qtd'])).reverse()));
    const cm = porMes(B.agrupar({ ano: fAno.set, convenio: fConv.set, tipo: fTipo.set }, 'mes', ['qtd']));
    // Excel: =MÉDIA(E30:E38) -> média das 9 primeiras linhas de mês da tabela dinâmica
    const nove = cm.slice(0, 9).map((x) => x[1][0]);
    gMedia.set(nove.length ? fDec(nove.reduce((s, v) => s + v, 0) / nove.length, 2) : '0', fConv.rotulo);
    gConvMes.set(...serie(cm));
  }
  F.atualizar = upd; return F;
} };

// ---------- AGENDADOS x REALIZADOS (Biodata: agendamentos x atendimentos)
PAINEIS.agrea = { nome: 'Agendados x Realizados', montar(D) {
  const BA = new Base(D.paineis.agend), BR = new Base(D.paineis.atend);
  const F = folha('Painel Agendados x Realizados (Biodata)');
  const a = () => upd();
  const uniao = (d) => [...new Set([...BA.valores(d), ...BR.valores(d)])];
  const fAno = new Filtro({ titulo: 'Ano', valores: uniao('ano'), padrao: 'ultimo', ordem: 'num', onMuda: a });
  const fMes = new Filtro({ titulo: 'Mês', valores: uniao('mes'), ordem: 'mes', onMuda: a });
  const k = (titulo, cls, sub) => { const c = kpi(titulo); c.classList.add(cls); const s = el('div', 'sub', esc(sub)); c.append(s); c.sub = s; return c; };
  const kA = k('Total Agendados', 'ar-agend', 'consultas e exames marcados'), kR = k('Total Realizados', 'ar-real', 'pacientes atendidos');
  const kD = k('Diferença (não realizados)', 'ar-dif', ''), kP = k('% de Realização', 'ar-pct', 'realizados ÷ agendados');
  const cGraf = cartao('Agendados x Realizados por Mês', { centro: true, cls: 'muitoalto' });
  const cTab = el('div', 'card'); cTab.append(el('h2', 'centro', 'Tabela Mês a Mês'));
  const tab = el('table', 'ar-tab'); tab.innerHTML = '<thead><tr><th>Mês</th><th>Agendados</th><th>Realizados</th><th>Diferença</th><th>% Realização</th></tr></thead>';
  const corpo = el('tbody'); tab.append(corpo); cTab.append(tab);
  F.linha('g-ar-topo', fAno.render(), kA, kR, kD, kP);
  F.linha('g-1-4', fMes.render(), cGraf);
  F.linha('g-full', cTab);
  document.getElementById('conteudo').append(F);

  const nBR = (v) => Math.round(v || 0).toLocaleString('pt-BR');
  const pct = (r, ag) => (ag ? fPct(r / ag, 1) : '-');
  const rot = { display: (c) => c.dataset.data[c.dataIndex] > 0, anchor: 'end', align: 'end', offset: 1, color: '#222', font: { size: 11, weight: 600 }, formatter: (v) => fInt(v) };
  const ch = new Chart(cGraf.canvas, {
    data: { labels: [], datasets: [
      { type: 'line', label: '% de Realização', data: [], borderColor: '#ed7d31', backgroundColor: '#ed7d31', borderWidth: 2, pointRadius: 3, yAxisID: 'p', order: 0,
        datalabels: { display: (c) => c.dataset.data[c.dataIndex] != null, align: 'top', color: '#c55a11', font: { size: 11, weight: 700 }, formatter: (v) => fPct(v, 1) } },
      { type: 'bar', label: 'Agendados', data: [], backgroundColor: COR.azul, yAxisID: 'y', order: 1, barPercentage: 0.9, categoryPercentage: 0.75, datalabels: rot },
      { type: 'bar', label: 'Realizados', data: [], backgroundColor: COR.verde, yAxisID: 'y', order: 1, barPercentage: 0.9, categoryPercentage: 0.75, datalabels: rot },
    ] },
    options: {
      layout: { padding: { top: 10 } },
      scales: { y: { beginAtZero: true, grace: '30%', grid: { color: COR.grade }, ticks: { callback: (v) => nBR(v) } },
        p: { display: false, min: -2.2, max: 1.05 }, x: { grid: { display: false }, ticks: { autoSkip: false, font: { size: 11 } } } },
      plugins: { legend: { display: true, position: 'bottom', labels: { boxWidth: 10, font: { size: 12 } } },
        tooltip: { callbacks: { label: (c) => c.dataset.label + ': ' + (c.dataset.type === 'line' ? fPct(c.raw, 1) : nBR(c.raw)) } } },
    },
  });

  function upd() {
    const f = { ano: fAno.set, mes: fMes.set };
    const ma = BA.agrupar(f, 'mes', ['qtd']), mr = BR.agrupar(f, 'mes', ['qtd']);
    const meses = [...new Set([...ma.keys(), ...mr.keys()])].sort((x, y) => ordemMes(x) - ordemMes(y));
    const ag = meses.map((m) => (ma.get(m) || [0])[0]), re = meses.map((m) => (mr.get(m) || [0])[0]);
    const tA = ag.reduce((s, v) => s + v, 0), tR = re.reduce((s, v) => s + v, 0);
    kA.set(nBR(tA)); kR.set(nBR(tR)); kD.set(nBR(tA - tR)); kP.set(pct(tR, tA));
    kD.sub.textContent = tA ? fPct((tA - tR) / tA, 1) + ' dos agendados' : '';
    ch.data.labels = meses; ch.data.datasets[0].data = meses.map((m, i) => (ag[i] ? re[i] / ag[i] : null));
    ch.data.datasets[1].data = ag; ch.data.datasets[2].data = re; ch.update();
    const ano = fAno.rotulo === 'Todos' ? '' : ' ' + fAno.rotulo;
    corpo.innerHTML = meses.map((m, i) => `<tr><td>${esc(m)}</td><td>${nBR(ag[i])}</td><td>${nBR(re[i])}</td><td class="neg">${nBR(ag[i] - re[i])}</td><td>${pct(re[i], ag[i])}</td></tr>`).join('')
      + `<tr class="tot"><td>TOTAL${esc(ano)}</td><td>${nBR(tA)}</td><td>${nBR(tR)}</td><td class="neg">${nBR(tA - tR)}</td><td>${pct(tR, tA)}</td></tr>`;
  }
  F.atualizar = upd; return F;
} };

// ---------- EXAMES (Biodata)
PAINEIS.exames = { nome: 'Exames', montar(D) {
  const B = new Base(D.paineis.exames), K = D.constantes.exames_pct, L = D.listas_exames || {};
  const F = folha('Painel de Exames');
  const a = () => upd();
  const fAno = new Filtro({ titulo: 'Ano', valores: B.valores('ano'), padrao: 'ultimo', ordem: 'num', onMuda: a });
  const fMes = new Filtro({ titulo: 'Mês', valores: B.valores('mes'), ordem: 'mes', onMuda: a });
  const fProf = new Filtro({ titulo: 'Profissional Solicitante', valores: B.valores('profissional'), padrao: 'primeiro', onMuda: a });
  const fMes1 = new Filtro({ titulo: 'Mês', valores: B.valores('mes'), ordem: 'mes', colunas: 2, onMuda: a });
  const fUni = new Filtro({ titulo: 'Unidade', valores: B.valores('unidade'), onMuda: a });
  const fMes2 = new Filtro({ titulo: 'Mês', valores: B.valores('mes'), ordem: 'mes', colunas: 2, onMuda: a });
  const fTipo = new Filtro({ titulo: 'Tipo', valores: B.valores('tipo'), onMuda: a });

  const cTot = cartao('Total Geral de Exames', { centro: true }), cMes = cartao('Total de Exames Por Mês');
  const cUni = cartao('Total de Exames Por Unidade');
  const cConvTop = cartao('Top 10 - Convênios', { cls: 'alto' });
  const cProf = cartao('', { centro: true }), cSol = cartao('Top 10 - Solicitante', { cls: 'alto' });
  const kTomo = kpi('TOTAL DE TOMOGRAFIAS - FILTRADO POR MÊS'), kRm = kpi('TOTAL DE RESSONANCIAS - FILTRADO POR MÊS'), kUsg = kpi('TOTAL DE USG - FILTRADO POR MÊS');
  const cTipo = cartao('Total de Exame Por Tipo', { cls: 'alto' });
  const cConv = cartao('Total de Exames Por Convenio (Filtrado por Mês e Unidade)', { cls: 'muitoalto' });
  const cTopEx = cartao('Top 10 Exames - Filtrado por Mês e Tipo', { cls: 'alto' });
  const profBox = el('div', 'col-filtros'); profBox.append(fProf.render(), cProf);

  F.linha('g-1-1-3', fAno.render(), cTot, cMes);
  F.linha('g-1-4', fMes.render(), cUni);
  F.sub('g-full', cConvTop);
  F.sub('g-1-2', profBox, cSol);
  F.linha('g-1-1-1', kTomo, kRm, kUsg);
  F.linha('g-full', cTipo);
  F.linha('g-filtros2', fMes1.render(), fUni.render());
  F.sub('g-full', cConv);
  F.linha('g-1-4', coluna(fMes2.render(), fTipo.render()), cTopEx);

  document.getElementById('conteudo').append(F);
  const gTot = rosca(cTot.canvas), gMes = barrasMes(cMes.canvas, { laranja: true, casasPct: 2 }), gUni = barrasH(cUni.canvas), gConvTop = barrasH(cConvTop.canvas);
  const gProf = rosca(cProf.canvas), gSol = barrasH(cSol.canvas), gTipo = barrasV(cTipo.canvas, { laranja: true, rotacao: 90 });
  const gConv = barrasV(cConv.canvas, { laranja: true, rotacao: 60 }), gTopEx = barrasH(cTopEx.canvas);
  const serie = (arr) => [arr.map((x) => x[0]), arr.map((x) => x[1][0]), arr.map((x) => x[1][0] / K)];
  const lista = (k) => (L[k] ? new Set(L[k]) : null);
  const sRm = lista('RM'), sUsg = lista('USG'), sTomo = lista('TOMOGRAFIA');

  function upd() {
    const fa = { ano: fAno.set };
    const total = B.total(fa, 'qtd'); gTot.set(fInt(total));
    const pm = porMes(B.agrupar(fa, 'mes', ['qtd']), true);
    gMes.set(pm.map((x) => x[0]), pm.map((x) => x[1][0]), pm.map((x) => (total ? x[1][0] / total : 0)));
    const f1 = { ano: fAno.set, mes: fMes.set };
    gUni.set(...serie(topN(B.agrupar(f1, 'unidade', ['qtd']), 10)));
    gConvTop.set(...serie(topN(B.agrupar(f1, 'convenio', ['qtd']), 10)));
    const qp = B.total({ ...f1, profissional: fProf.set }, 'qtd');
    cProf.titulo.textContent = fProf.rotulo; gProf.set(fInt(qp), fPct(qp / K, 2));
    gSol.set(...serie(topN(B.agrupar(f1, 'profissional', ['qtd']), 10)));
    kTomo.set(fInt(sTomo ? B.total({ ...f1, exame: sTomo }, 'qtd') : 0));
    kRm.set(fInt(sRm ? B.total({ ...f1, exame: sRm }, 'qtd') : 0));
    kUsg.set(fInt(sUsg ? B.total({ ...f1, exame: sUsg }, 'qtd') : 0));
    // Tabela dinâmica com linhas Mês > Tipo
    const rows = [];
    const pos = B.pos, dic = B.dic, j = B.mpos.qtd, acc = new Map();
    for (const r of B.filtrar(fa)) { const k = dic.mes[r[pos.mes]] + '|' + dic.tipo[r[pos.tipo]]; acc.set(k, (acc.get(k) || 0) + r[j]); }
    [...acc.entries()].map(([k, v]) => [k.split('|'), v]).sort((x, y) => ordemMes(x[0][0]) - ordemMes(y[0][0]) || x[0][1].localeCompare(y[0][1]))
      .forEach(([[m, t], v], i, arr) => rows.push([[t, i === 0 || arr[i - 1][0][0] !== m ? m : ''], v]));
    gTipo.set(rows.map((x) => x[0]), rows.map((x) => x[1]), rows.map((x) => x[1] / K));
    gConv.set(...serie(topN(B.agrupar({ ano: fAno.set, mes: fMes1.set, unidade: fUni.set }, 'convenio', ['qtd']))));
    gTopEx.set(...serie(topN(B.agrupar({ ano: fAno.set, mes: fMes2.set, tipo: fTipo.set }, 'exame', ['qtd']), 10)));
  }
  F.atualizar = upd; return F;
} };

// ---------- CIRURGIAS (Biodata)
PAINEIS.cirurg = { nome: 'Cirurgias', montar(D) {
  const B = new Base(D.paineis.cirurg), K = D.constantes.cirurg_pct;
  const F = folha('Painel de Cirurgias');
  const a = () => upd();
  const fAno = new Filtro({ titulo: 'Ano', valores: B.valores('ano'), padrao: 'ultimo', ordem: 'num', onMuda: a });
  const fMes = new Filtro({ titulo: 'FILTRAR MÊS', valores: B.valores('mes'), ordem: 'mes', onMuda: a });
  const fProf = new Filtro({ titulo: 'Profissional Solicitante', valores: B.valores('profissional'), padrao: 'primeiro', onMuda: a });
  const fConv = new Filtro({ titulo: 'Convenio', valores: B.valores('convenio'), padrao: 'primeiro', onMuda: a });
  const fMes1 = new Filtro({ titulo: 'Mês', valores: B.valores('mes'), ordem: 'mes', colunas: 2, onMuda: a });
  const fUni = new Filtro({ titulo: 'Unidade', valores: B.valores('unidade'), onMuda: a });

  const cTot = cartao('Total Geral de Guias', { centro: true }), cMes = cartao('Total de Guias Por Mês');
  const cUni = cartao('Total de Guias Por Unidade');
  const cConvTop = cartao('Top 10 - Convênios', { cls: 'alto' }), cSol = cartao('Top 10 - Solicitante', { cls: 'alto' });
  const cProf = cartao('', { centro: true }), cConvSel = cartao('', { centro: true });
  const cConv = cartao('Total de Cirurgias Por Convenio (Filtrado por Mês e Unidade)', { cls: 'muitoalto' });

  F.linha('g-1-1-3', fAno.render(), cTot, cMes);
  F.linha('g-1-4', fMes.render(), cUni);
  F.sub('g-2-2', cConvTop, cSol);
  F.sub('g-f-d-f-d', fProf.render(), cProf, fConv.render(), cConvSel);
  F.linha('g-filtros2', fMes1.render(), fUni.render());
  F.sub('g-full', cConv);

  document.getElementById('conteudo').append(F);
  const gTot = rosca(cTot.canvas), gMes = barrasMes(cMes.canvas, { laranja: true, casasPct: 2 }), gUni = barrasH(cUni.canvas);
  const gConvTop = barrasH(cConvTop.canvas), gSol = barrasH(cSol.canvas), gProf = rosca(cProf.canvas), gConvSel = rosca(cConvSel.canvas);
  const gConv = barrasV(cConv.canvas, { laranja: true, rotacao: 60 });
  const serie = (arr) => [arr.map((x) => x[0]), arr.map((x) => x[1][0]), arr.map((x) => x[1][0] / K)];

  function upd() {
    const fa = { ano: fAno.set };
    const total = B.total(fa, 'qtd'); gTot.set(fInt(total));
    const pm = porMes(B.agrupar(fa, 'mes', ['qtd']), true);
    gMes.set(pm.map((x) => x[0]), pm.map((x) => x[1][0]), pm.map((x) => (total ? x[1][0] / total : 0)));
    const f1 = { ano: fAno.set, mes: fMes.set };
    gUni.set(...serie(topN(B.agrupar(f1, 'unidade', ['qtd']))));
    gConvTop.set(...serie(topN(B.agrupar(f1, 'convenio', ['qtd']), 10)));
    gSol.set(...serie(topN(B.agrupar(f1, 'profissional', ['qtd']), 10)));
    const qp = B.total({ ...f1, profissional: fProf.set }, 'qtd');
    cProf.titulo.textContent = fProf.rotulo; gProf.set(fInt(qp), fPct(qp / K, 2));
    // No Excel este cartão não está ligado ao filtro de Ano (soma todos os anos do mês escolhido)
    const qc = B.total({ mes: fMes.set, convenio: fConv.set }, 'qtd');
    cConvSel.titulo.textContent = fConv.rotulo; gConvSel.set(fInt(qc), fPct(qc / K, 2));
    gConv.set(...serie(topN(B.agrupar({ ano: fAno.set, mes: fMes1.set, unidade: fUni.set }, 'convenio', ['qtd']))));
  }
  F.atualizar = upd; return F;
} };

// ---------- COMPARATIVO (Biodata)
PAINEIS.comp = { nome: 'Comparativo', montar(D) {
  const B = new Base(D.paineis.comp), KC = D.constantes.comp_pct_consultas, KE = D.constantes.comp_pct_exames;
  const F = folha('Painel Comparativo');
  const a = () => upd();
  const fAno = new Filtro({ titulo: 'Ano', valores: B.valores('ano'), padrao: 'ultimo', ordem: 'num', onMuda: a });
  const fMes = new Filtro({ titulo: 'Mês', valores: B.valores('mes'), ordem: 'mes', onMuda: a });
  const fProf = new Filtro({ titulo: 'Profissional', valores: B.valores('profissional'), padrao: 'primeiro', onMuda: a });

  const cCons = cartao('Total Geral de Consultas (Apenas Consulta)', { centro: true }), cExa = cartao('Total Geral de Exames (Apenas Imagem)', { centro: true }), cCir = cartao('Total Geral de Cirurgias', { centro: true });
  const cTop = cartao('TOP 20 MEDICOS - POR CONSULTA', { centro: true, cls: 'muitoalto' });
  const titulo = el('div', 'card'); titulo.append(el('h2', 'centro', 'DADOS DO MEDICO SELECIONADO'));
  const kC = kpi('Total Consultas (Apenas Consulta)'), kE = kpi('Total Exames (Apenas Imagem)'), kCi = kpi('Cirurgias');
  const cMC = cartao('Total de Consultas por Mês', { centro: true }), cME = cartao('Total de Exames Por Mês', { centro: true });
  const cCirMes = cartao('Quantidade de Cirurgias por Mês e Taxa de Conversão de Atendimento (Consultas + Exames) Para Cirurgias', { centro: true });

  F.linha('g-1-1-1-1', fAno.render(), cCons, cExa, cCir);
  F.linha('g-1-4', fMes.render(), cTop);
  const dir = el('div', 'col-filtros');
  const k3 = el('div', 'bloco g-1-1-1'); k3.style.padding = '0'; k3.append(kC, kE, kCi);
  const g2 = el('div', 'bloco g-2-2'); g2.style.padding = '0'; g2.append(cMC, cME);
  dir.append(titulo, k3, g2, cCirMes);
  F.linha('g-1-4', fProf.render(), dir);

  document.getElementById('conteudo').append(F);
  const gC = rosca(cCons.canvas), gE = rosca(cExa.canvas), gCi = rosca(cCir.canvas), gTop = barrasH(cTop.canvas);
  const gMC = barrasV(cMC.canvas), gME = barrasV(cME.canvas);
  const gCir = agrupado(cCirMes.canvas, [{ nome: 'Soma de Cirurgias', cor: COR.azul }, { nome: 'Soma de Tx Cirurgias', cor: '#ed7d31', fmt: (v) => fPct(v, 2) }], { casas: 0 });

  function upd() {
    const tot = (f) => ['consultas', 'exames', 'cirurgias'].map((m) => B.total(f, m));
    const [c, e, ci] = tot({ ano: fAno.set });
    gC.set(fInt(c)); gE.set(fInt(e)); gCi.set(fInt(ci));
    const top = topN(B.agrupar({ ano: fAno.set, mes: fMes.set }, 'profissional', ['consultas']), 20);
    gTop.set(top.map((x) => x[0]), top.map((x) => x[1][0]), top.map((x) => x[1][0] / KC));
    const fp = { ano: fAno.set, profissional: fProf.set };
    const [pc, pe, pci] = tot(fp);
    kC.set(fInt(pc)); kE.set(fInt(pe)); kCi.set(fInt(pci));
    const pm = porMes(B.agrupar(fp, 'mes', ['consultas', 'exames', 'cirurgias']));
    gMC.set(pm.map((x) => x[0]), pm.map((x) => x[1][0]), pm.map((x) => x[1][0] / KC));
    gME.set(pm.map((x) => x[0]), pm.map((x) => x[1][1]), pm.map((x) => x[1][1] / KE));
    gCir.set(pm.map((x) => x[0]), [pm.map((x) => x[1][2]), pm.map((x) => { const d = x[1][0] + x[1][1]; return d ? x[1][2] / d : 0; })]);
  }
  F.atualizar = upd; return F;
} };

// ---------- LIGAÇÕES (3CX)
PAINEIS.cx = { nome: 'Ligações (3CX)', montar(D) {
  const BM = new Base(D.paineis.cx_mes), BA = new Base(D.paineis.cx_agente);
  const F = folha('Painel de Atendimentos via Ligação (3CX)');
  const a = () => upd();
  const fAno1 = new Filtro({ titulo: 'ANO', valores: BM.valores('ano'), padrao: 'ultimo', ordem: 'num', onMuda: a });
  const fAno = new Filtro({ titulo: 'ANO', valores: BA.valores('ano'), padrao: 'ultimo', ordem: 'num', onMuda: a });
  const fMes = new Filtro({ titulo: 'MÊS', valores: BA.valores('mes'), ordem: 'mes', onMuda: a });

  const cTot = cartao('Total Geral de Ligações', { centro: true }), cMes = cartao('Total de Atendimentos Por Mês', { cls: 'alto' });
  const cTop = cartao('TOP TIER', { cls: 'alto' }), cTempo = cartao('MEDIA DE TEMPO', { cls: 'alto' });
  F.linha('g-1-1-3', fAno1.render(), cTot, cMes);
  F.linha('g-1-1-4', fAno.render(), fMes.render(), cTop);
  F.sub('g-full', cTempo);

  document.getElementById('conteudo').append(F);
  const gTot = rosca(cTot.canvas);
  const gMes = agrupado(cMes.canvas, [{ nome: 'Soma de Recebidas', cor: COR.azul2 }, { nome: 'Soma de Atendidas', cor: COR.verde }, { nome: 'Soma de Não atendidas', cor: COR.cinza }]);
  const gTop = barrasH(cTop.canvas, { cor: COR.azul2 });
  const gTempo = agrupado(cTempo.canvas, [{ nome: 'Soma de TTA', cor: COR.azul2 }, { nome: 'Soma de TMA', cor: COR.azul3 }], { casas: 2 });

  function upd() {
    const fa = { ano: fAno1.set };
    gTot.set(fInt(BM.total(fa, 'recebidas')));
    const pm = porMes(BM.agrupar(fa, 'mes', ['recebidas', 'atendidas']));
    gMes.set(pm.map((x) => x[0]), [pm.map((x) => x[1][0]), pm.map((x) => x[1][1]), pm.map((x) => x[1][0] - x[1][1])]);
    const f2 = { ano: fAno.set, mes: fMes.set };
    const top = topN(BA.agrupar(f2, 'nome', ['atendimentos']));
    const st = top.reduce((s, x) => s + x[1][0], 0);
    gTop.set(top.map((x) => x[0]), top.map((x) => x[1][0]), top.map((x) => (st ? x[1][0] / st : 0)));
    const tm = [...BA.agrupar(f2, 'nome', ['tta', 'tma']).entries()].sort((x, y) => y[1][0] - x[1][0]);
    gTempo.set(tm.map((x) => x[0]), [tm.map((x) => x[1][0]), tm.map((x) => x[1][1])]);
  }
  F.atualizar = upd; return F;
} };

// ================================================================= inicialização
(async function iniciar() {
  const main = document.getElementById('conteudo');
  document.getElementById('sair').onclick = () => { try { sessionStorage.removeItem('solb-bi-chave'); } catch (e) {} location.replace('index.html'); };
  let D;
  try {
    D = await SolbCripto.carregarDados(sessionStorage.getItem('solb-bi-chave'));
  } catch (e) { main.innerHTML = '<div class="aviso">Não consegui carregar os dados: ' + esc(e.message) + '</div>'; return; }
  if (!D) { sessionStorage.removeItem('solb-bi-chave'); location.replace('index.html'); return; }
  document.getElementById('atualizado').textContent = 'Dados de ' + D.gerado_em;

  const ordem = ['agend', 'atend', 'agrea', 'exames', 'cirurg', 'comp', 'cx'];
  const abas = document.getElementById('abas'), montados = {};
  function abrir(id) {
    [...abas.children].forEach((b) => b.setAttribute('aria-selected', String(b.dataset.id === id)));
    main.innerHTML = '';
    if (!montados[id]) montados[id] = PAINEIS[id].montar(D); // a montagem já coloca a folha na tela
    else main.append(montados[id]);
    montados[id].atualizar();
    try { localStorage.setItem('solb-bi-aba', id); } catch (e) {}
    history.replaceState(null, '', '#' + id);
  }
  ordem.forEach((id) => {
    const b = el('button', 'aba', esc(PAINEIS[id].nome)); b.type = 'button'; b.dataset.id = id; b.setAttribute('role', 'tab');
    b.onclick = () => abrir(id); abas.append(b);
  });
  let inicial = location.hash.slice(1);
  if (!PAINEIS[inicial]) { try { inicial = localStorage.getItem('solb-bi-aba'); } catch (e) { inicial = null; } }
  abrir(PAINEIS[inicial] ? inicial : 'agend');
})();
