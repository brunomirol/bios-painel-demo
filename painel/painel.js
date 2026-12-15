// Painel de campo Bios: lê o histórico (dados/historico.json), junta os Excel importados do tablet
// e desenha indicadores, gráficos, boletim do dia e tabela, todos pelo mesmo filtro.
'use strict';
{
const $ = id => document.getElementById(id);
const esc = s => String(s ?? '').replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const nf = new Intl.NumberFormat('pt-BR');
const nf1 = new Intl.NumberFormat('pt-BR', { maximumFractionDigits: 1 });
const fmt = v => nf.format(Math.round(v));
const kg = g => g >= 100000 ? fmt(g / 1000) : nf1.format(g / 1000);
const pad = n => String(n).padStart(2, '0');
const ymd = d => { const t = new Date(d * 864e5); return [t.getUTCFullYear(), t.getUTCMonth() + 1, t.getUTCDate()]; };
const br = d => { const [y, m, dd] = ymd(d); return `${pad(dd)}/${pad(m)}/${y}`; };
const iso = d => { const [y, m, dd] = ymd(d); return `${y}-${pad(m)}-${pad(dd)}`; };
const deIso = s => s ? Date.UTC(+s.slice(0, 4), +s.slice(5, 7) - 1, +s.slice(8, 10)) / 864e5 : null;
const MES = ['jan', 'fev', 'mar', 'abr', 'mai', 'jun', 'jul', 'ago', 'set', 'out', 'nov', 'dez'];
const campanha = d => { const [y, m] = ymd(d); const a = m >= 7 ? y : y - 1; return `${a}/${a + 1}`; };
const { PROGS } = window.BiosDados;
const CURTO = ['Transposição', 'Captura e marcação', 'Monitoramento', 'STP'];
const LS = 'bios-painel-importados-v1';

let HIST = null, VIVO = null, IMP = null, DEMO = null, demoOn = false, D = null, vivoEm = '';
// No Google (Apps Script) a página define window.BIOS_FONTE: { historico(): texto JSON, aoVivo(): { linhas, em } }.
const FONTE = window.BIOS_FONTE || null;
const F = { u: 0, p: 'todos', per: 'camp', camp: '', de: null, ate: null, med: 'n' };
let ordem = { col: 'n', desc: true };

// ---------- Carga ----------
async function carregarHistorico() {
  const r = await fetch('dados/historico.json');
  if (!r.ok) throw new Error('HTTP ' + r.status);
  const leitor = r.body.getReader(); const partes = []; let total = 0;
  for (;;) { const { done, value } = await leitor.read(); if (done) break; partes.push(value); total += value.length; $('bytes').textContent = `${nf1.format(total / 1048576)} MB recebidos`; }
  const buf = new Uint8Array(total); let o = 0; for (const p of partes) { buf.set(p, o); o += p.length; }
  return JSON.parse(new TextDecoder().decode(buf));
}
function montar() {
  D = HIST;
  if (VIVO && VIVO.d.length) D = BiosDados.juntar(D, VIVO);
  if (demoOn && DEMO) D = BiosDados.juntar(D, DEMO);
  if (IMP) D = BiosDados.juntar(D, IMP);
  const fim = D.d.length ? Math.max(...D.d) : 0;
  $('status').textContent = `${fmt(D.d.length)} registros · dados até ${br(fim)}` + (VIVO ? ` · atualizado às ${vivoEm}` : '') + (IMP ? ` · ${fmt(IMP.d.length)} importados de Excel` : '') + (ACESSO && ACESSO.cliente ? ' · Bios Ambiental' : '');
  if (demoOn && DEMO) $('status').insertAdjacentHTML('beforeend', `<span class="demoAviso">${SO_DEMO ? 'Demonstração com dados fictícios' : 'Inclui dados fictícios de jun a dez/2026'}</span>`);
  $('fUsina').innerHTML = D.usinas.map((u, i) => `<option value="${i}">${esc(u)}</option>`).join('');
  if (F.u >= D.usinas.length) F.u = 0;
  $('fUsina').value = F.u;
  const camps = [...new Set(D.d.map(campanha))].sort().reverse();
  $('fCamp').innerHTML = camps.map(c => `<option>${c}</option>`).join('');
  if (!camps.includes(F.camp)) F.camp = camps[0] || '';
  $('fCamp').value = F.camp;
  desenhar();
}

// ---------- Filtros ----------
const segs = { fProg: [['todos', 'Todos'], ...CURTO.map((c, i) => [String(i), c])], fPer: [['ultimo', 'Último dia'], ['7', '7 dias'], ['30', '30 dias'], ['camp', 'Campanha'], ['tudo', 'Tudo']], fMed: [['n', 'Indivíduos'], ['b', 'Biomassa']] };
const chave = { fProg: 'p', fPer: 'per', fMed: 'med' };
for (const [id, op] of Object.entries(segs)) {
  $(id).innerHTML = op.map(([v, t]) => `<button type="button" data-v="${v}">${t}</button>`).join('');
  $(id).onclick = e => { const b = e.target.closest('button'); if (!b) return; F[chave[id]] = b.dataset.v; desenhar(); };
}
$('fUsina').onchange = e => { F.u = +e.target.value; desenhar(); };
$('fCamp').onchange = e => { F.camp = e.target.value; F.per = 'camp'; desenhar(); };
$('fDe').onchange = e => { F.de = deIso(e.target.value); F.per = 'custom'; desenhar(); };
$('fAte').onchange = e => { F.ate = deIso(e.target.value); F.per = 'custom'; desenhar(); };

function intervalo(ult) {
  if (F.per === 'ultimo') return [ult, ult];
  if (F.per === '7') return [ult - 6, ult];
  if (F.per === '30') return [ult - 29, ult];
  if (F.per === 'camp') { const a = +F.camp.slice(0, 4); return [Date.UTC(a, 6, 1) / 864e5, Date.UTC(a + 1, 5, 30) / 864e5]; }
  if (F.per === 'custom') return [F.de ?? -1e9, F.ate ?? 1e9];
  return [-1e9, 1e9];
}
function filtrar() {
  const p = F.p === 'todos' ? -1 : +F.p;
  // Último dia com dados na usina e programa escolhidos: é a referência de "último dia", "7 dias" e "30 dias".
  let ult = -1;
  for (let i = 0; i < D.d.length; i++) if (D.u[i] === F.u && (p < 0 || D.p[i] === p) && D.d[i] > ult) ult = D.d[i];
  const [a, b] = intervalo(ult);
  const I = [], IP = [];
  for (let i = 0; i < D.d.length; i++) {
    if (D.u[i] !== F.u || D.d[i] < a || D.d[i] > b) continue;
    IP.push(i);
    if (p < 0 || D.p[i] === p) I.push(i);
  }
  return { I, IP, a, b, ult };
}

function anterior(a, b, fim) {
  if (F.per === 'tudo' || F.per === 'ultimo' || a < -1e8 || b > 1e8) return null;
  let a2, b2, nome;
  // Campanha: compara com o mesmo trecho da campanha anterior (do início de julho até o mesmo dia do último dado).
  if (F.per === 'camp') { const y = +F.camp.slice(0, 4) - 1; a2 = Date.UTC(y, 6, 1) / 864e5; b2 = a2 + Math.min(b, fim) - a; nome = `mesmo trecho de ${String(y).slice(2)}/${String(y + 1).slice(2)}`; }
  else { const L = b - a + 1; a2 = a - L; b2 = a - 1; nome = `${L} dias antes`; }
  const p = F.p === 'todos' ? -1 : +F.p, I = [];
  for (let i = 0; i < D.d.length; i++) if (D.u[i] === F.u && D.d[i] >= a2 && D.d[i] <= b2 && (p < 0 || D.p[i] === p)) I.push(i);
  return I.length ? { I, nome } : null;
}

// ---------- Agregações ----------
const val = i => F.med === 'n' ? D.n[i] : D.b[i];
const unid = () => F.med === 'n' ? 'indivíduos' : 'kg';
const mostra = v => F.med === 'n' ? fmt(v) : kg(v);
function soma(I) {
  const t = { n: 0, b: 0, nm: 0, dias: new Set(), esp: new Set(), ciclos: new Set() };
  for (const i of I) {
    t.n += D.n[i]; t.b += D.b[i]; if (D.m[i] === 1) t.nm += D.n[i];
    if (D.n[i] > 0) t.dias.add(D.d[i]);
    if (D.s[i] >= 0 && D.n[i] > 0 && D.especies[D.s[i]].nome !== BiosDados.NI) t.esp.add(D.s[i]);
    if (D.p[i] === 3 && D.c[i] >= 0) t.ciclos.add(D.d[i] + '|' + D.c[i]);
  }
  return t;
}

// ---------- Desenho ----------
function desenhar() {
  for (const [id, k] of Object.entries(chave)) for (const b of $(id).children) b.setAttribute('aria-pressed', b.dataset.v === F[k]);
  const { I, IP, a, b, ult } = filtrar();
  const T = soma(I);
  const dMin = I.length ? Math.min(...I.map(i => D.d[i])) : a, dMax = I.length ? Math.max(...I.map(i => D.d[i])) : b;
  if (F.per !== 'custom') { $('fDe').value = I.length ? iso(Math.max(a, dMin)) : ''; $('fAte').value = I.length ? iso(Math.min(b, dMax)) : ''; }
  const prog = F.p === 'todos' ? 'Todos os programas' : PROGS[+F.p];
  const per = F.per === 'ultimo' ? `no último dia de campo, ${br(ult)}` : F.per === 'camp' ? `na campanha ${F.camp}` : I.length ? `de ${br(dMin)} a ${br(dMax)}` : 'no período';
  $('titulo').textContent = I.length ? `${fmt(T.n)} ${T.n === 1 ? "peixe" : "peixes"} e ${kg(T.b)} kg de biomassa ${per}` : `Sem registros ${per}`;
  $('sub').textContent = `${prog} · ${D.usinas[F.u]}` + (T.n ? ` · ${Math.round(100 * T.nm / T.n)}% marcados` : '');
  // Comparação com o período anterior de mesmo tamanho (ou a campanha anterior).
  const ant = anterior(a, b, dMax);
  const A = ant ? soma(ant.I) : null;
  const delta = (v, w) => !A || !w ? '' : `<em class="dl">${v >= w ? '▲' : '▼'} ${Math.abs(Math.round(100 * (v - w) / w))}% <span>vs ${ant.nome}</span></em>`;
  const kp = [
    ['Indivíduos', fmt(T.n), `${fmt(T.dias.size)} dias de campo`, delta(T.n, A && A.n)],
    ['Biomassa', kg(T.b) + ' kg', T.n ? `${fmt(T.b / T.n)} g por peixe` : '', delta(T.b, A && A.b)],
    ['Marcados', fmt(T.nm), T.n ? `${Math.round(100 * T.nm / T.n)}% do total` : '', delta(T.nm, A && A.nm)],
    ['Não marcados', fmt(T.n - T.nm), '', delta(T.n - T.nm, A && A.n - A.nm)],
    ['Espécies', fmt(T.esp.size), '', delta(T.esp.size, A && A.esp.size)],
  ];
  if (F.p === 'todos' || F.p === '3') kp.push(['Ciclos STP', fmt(T.ciclos.size), T.ciclos.size ? 'com nº de ciclo anotado' : 'nenhum ciclo anotado', '']);
  $('kpis').innerHTML = kp.map(([l, v, s, d]) => `<div class="kpi"><span>${l}</span><div class="fig">${v}</div><small>${s}</small>${d}</div>`).join('');
  serie(I, dMin, dMax);
  mapa(I);
  especies(I);
  programas(IP);
  composicao(I);
  horas(I);
  stp(IP);
  boletimOpcoes(IP);
  tabela(I);
  $('nota').textContent = SO_DEMO ? 'Demonstração com dados fictícios: 6 meses simulados a partir do padrão real de campo (espécies, medidas e horários). Posições de GPS ilustrativas. ' : `${ACESSO && ACESSO.cliente ? '' : 'Histórico: planilha Dados brutos UHE Funil 2021 a 2026. '}Biomassa usa a coluna Biomassa (g) e, quando vazia, peso × N. "Último dia", "7 dias" e "30 dias" contam a partir do último dia com dados (${ult >= 0 ? br(ult) : 'sem dados'}).`;
}

// ---------- Mapa ----------
// Pontos com a posição GPS gravada em cada registro (app 0.3.0 em diante), agrupados numa grade de ~50 m.
// Fundo: satélite (Esri) ou mapa (OpenStreetMap). O histórico 2021-2026 não tem coordenadas.
const BASES = { sat: ['https://server.arcgisonline.com/ArcGIS/rest/services/World_Imagery/MapServer/tile/{z}/{y}/{x}', 'Imagens © Esri'], mapa: ['https://tile.openstreetmap.org/{z}/{x}/{y}.png', '© OpenStreetMap'] };
let MAP = null, camada = null, base = null, baseAtual = 'sat', exemplo = false, semFundo = false, usinaMk = null;
// Posição aproximada de cada usina (marca a barragem no mapa). Ajuste quando a Bios confirmar.
const POS_USINA = { 'UHE Funil': [-21.1429, -45.0361] }; // UHE Funil, Rio Grande (MG)
$('fBase').innerHTML = [['sat', 'Satélite'], ['mapa', 'Mapa']].map(([v, t]) => `<button type="button" data-v="${v}">${t}</button>`).join('') + '<button type="button" data-v="ex">Ver exemplo</button>';
$('fBase').onclick = e => { const b = e.target.closest('button'); if (!b) return; if (b.dataset.v === 'ex') exemplo = !exemplo; else baseAtual = b.dataset.v; desenhar(); };
function pontosExemplo() {
  // Exemplo simulado perto da UHE Funil, só para ver o mapa enquanto não há registros com GPS.
  const P = [[-21.1433, -45.0385, 'Jusante', 64], [-21.1441, -45.0404, 'Jusante', 21], [-21.1419, -45.0343, 'Montante', 12], [-21.1430, -45.0364, 'STP', 37]];
  return P.map(([la, lo, nome, n]) => ({ la, lo, n, b: n * 850, dias: new Set([0]), esp: { 'Prochilodus lineatus': Math.ceil(n / 2), 'Leporinus friderici': Math.floor(n / 2) }, nome }));
}
function mapa(I) {
  const G = new Map();
  let sem = 0;
  for (const i of I) {
    if (!D.n[i] && D.c[i] < 0) continue;
    if (!D.la[i]) { sem++; continue; }
    const k = Math.round(D.la[i] * 2000) + ',' + Math.round(D.lo[i] * 2000); // grade de ~50 m
    const o = G.get(k) || { la: 0, lo: 0, k: 0, n: 0, b: 0, dias: new Set(), esp: {} };
    o.la += D.la[i]; o.lo += D.lo[i]; o.k++; o.n += D.n[i]; o.b += D.b[i]; o.dias.add(D.d[i]);
    if (D.s[i] >= 0 && D.n[i]) { const nm = D.especies[D.s[i]].nome; o.esp[nm] = (o.esp[nm] || 0) + D.n[i]; }
    G.set(k, o);
  }
  let pts = [...G.values()].map(o => ({ ...o, la: o.la / o.k, lo: o.lo / o.k }));
  const ex = exemplo && !pts.length;
  if (ex) pts = pontosExemplo();
  for (const b of $('fBase').children) b.setAttribute('aria-pressed', b.dataset.v === 'ex' ? String(exemplo) : String(b.dataset.v === baseAtual));
  $('fBase').lastChild.hidden = G.size > 0;
  $('dMapa').textContent = G.size ? `${fmt(G.size)} pontos com GPS no filtro. O tamanho do círculo é ${F.med === 'n' ? 'o número de indivíduos' : 'a biomassa'}; toque num ponto para ver o resumo.`
    : 'Os registros feitos no app a partir da versão 0.3.0 gravam a posição GPS. O histórico 2021 a 2026 não tem coordenadas.';
  $('mapaMsg').textContent = ex ? 'Exemplo simulado, não são dados reais.' : G.size ? (sem ? `${fmt(sem)} registros sem GPS ficam de fora.` : '') : 'Nenhum registro com GPS neste filtro.';
  if (!window.L) { $('mapa').textContent = 'O mapa não carregou (sem internet).'; return; }
  if (!MAP) { MAP = L.map('mapa', { scrollWheelZoom: false, attributionControl: true }).setView(POS_USINA['UHE Funil'], 14); }
  if (base !== baseAtual) {
    MAP.eachLayer(l => l instanceof L.TileLayer && MAP.removeLayer(l));
    // Se o fundo não carregar (a prévia do Claude bloqueia imagens de outros sites), avisa e mostra uma grade.
    L.tileLayer(BASES[baseAtual][0], { maxZoom: 19, attribution: BASES[baseAtual][1] })
      .on('tileerror', () => { if (!semFundo) { semFundo = true; $('mapa').classList.add('semfundo'); $('mapaAviso').hidden = false; } })
      .on('tileload', () => { semFundo = false; $('mapa').classList.remove('semfundo'); $('mapaAviso').hidden = true; })
      .addTo(MAP);
    base = baseAtual;
  }
  if (!usinaMk) usinaMk = L.layerGroup().addTo(MAP);
  usinaMk.clearLayers();
  const pu = POS_USINA[D.usinas[F.u]];
  if (pu) L.marker(pu, { icon: L.divIcon({ className: 'usinaIc', html: '<span></span>Barragem', iconSize: null }) , keyboard: false }).addTo(usinaMk);
  if (camada) camada.remove();
  camada = L.layerGroup().addTo(MAP);
  const max = Math.max(1, ...pts.map(o => F.med === 'n' ? o.n : o.b));
  const cs = getComputedStyle(document.documentElement), cor = cs.getPropertyValue('--mk').trim() || '#1F5FB8', anel = cs.getPropertyValue('--mkr').trim() || '#fff';
  for (const o of pts) {
    const v = F.med === 'n' ? o.n : o.b;
    const top = Object.entries(o.esp).sort((a, b) => b[1] - a[1]).slice(0, 4).map(([nm, n]) => `${pad(n)} ${esc(nm)}`).join('<br>');
    const dias = [...o.dias].sort((a, b) => a - b);
    const quando = ex ? 'exemplo' : dias.length > 1 ? `${br(dias[0])} a ${br(dias[dias.length - 1])} (${dias.length} dias)` : br(dias[0]);
    L.circleMarker([o.la, o.lo], { radius: 6 + 18 * Math.sqrt(v / max), color: anel, weight: 2, fillColor: cor, fillOpacity: .9 })
      .bindPopup(`<b>${fmt(o.n)}</b> indivíduos · <b>${kg(o.b)}</b> kg<br>${quando}${o.nome ? '<br>' + esc(o.nome) : ''}<br><br>${top}`)
      .bindTooltip(`${fmt(o.n)} indivíduos`).addTo(camada);
  }
  if (pts.length) MAP.fitBounds(L.latLngBounds(pts.map(o => [o.la, o.lo])).pad(0.3), { maxZoom: 17 });
  setTimeout(() => MAP.invalidateSize(), 0);
  $('tabMapa').innerHTML = pts.length ? `<table><tr><th>Latitude</th><th>Longitude</th><th>Indivíduos</th><th>Biomassa (kg)</th><th>Dias</th></tr>` +
    pts.map(o => `<tr><td>${o.la.toFixed(5)}</td><td>${o.lo.toFixed(5)}</td><td>${fmt(o.n)}</td><td>${kg(o.b)}</td><td>${ex ? '' : o.dias.size}</td></tr>`).join('') + '</table>' : '<div class="vazio">Sem pontos.</div>';
}

// Série: colunas empilhadas (marcados embaixo), por dia até ~2 meses e por mês acima disso.
function serie(I, dMin, dMax) {
  const diario = dMax - dMin <= 62;
  const B = new Map();
  for (const i of I) {
    const [y, m] = ymd(D.d[i]); const k = diario ? D.d[i] : y * 12 + m - 1;
    const o = B.get(k) || { a: 0, b: 0 }; if (D.m[i] === 1) o.a += val(i); else o.b += val(i); B.set(k, o);
  }
  const ks = [];
  if (I.length) { if (diario) for (let d = dMin; d <= dMax; d++) ks.push(d); else { const [y0, m0] = ymd(dMin), [y1, m1] = ymd(dMax); for (let k = y0 * 12 + m0 - 1; k <= y1 * 12 + m1 - 1; k++) ks.push(k); } }
  const rot = k => diario ? br(k).slice(0, 5) : `${MES[k % 12]}/${String(Math.floor(k / 12)).slice(2)}`;
  const rotLongo = k => diario ? br(k) : `${MES[k % 12]} de ${Math.floor(k / 12)}`;
  const dados = ks.map(k => ({ k, ...(B.get(k) || { a: 0, b: 0 }) }));
  $('tSerie').textContent = diario ? 'Por dia' : 'Por mês';
  $('dSerie').textContent = `${F.med === 'n' ? 'Indivíduos' : 'Biomassa (kg)'} por ${diario ? 'dia' : 'mês'}; meses sem coleta aparecem vazios.`;
  colunas($('serie'), dados.map(o => ({ rot: rot(o.k), tip: rotLongo(o.k), v: [o.a, o.b] })));
  $('tabSerie').innerHTML = `<table><tr><th>${diario ? 'Dia' : 'Mês'}</th><th>Marcados</th><th>Não marcados</th><th>Total</th></tr>` +
    dados.filter(o => o.a + o.b).map(o => `<tr><td>${rotLongo(o.k)}</td><td>${mostra(o.a)}</td><td>${mostra(o.b)}</td><td>${mostra(o.a + o.b)}</td></tr>`).join('') + '</table>';
}

// Gráfico de colunas em SVG, desenhado na largura do elemento. Cada item: { rot, tip, v:[série1, série2?] }.
const desenhos = new Map();
const ro = new ResizeObserver(es => es.forEach(e => desenhos.get(e.target)?.()));
function colunas(svg, itens) {
  const draw = () => {
    const W = svg.clientWidth, H = +svg.getAttribute('height'), L = 44, R = 6, T = 8, Bx = 24, ph = H - T - Bx;
    if (!itens.length) { svg.innerHTML = `<text x="0" y="20">Sem dados no período.</text>`; return; }
    const max = Math.max(1, ...itens.map(o => o.v.reduce((x, y) => x + y, 0)));
    const passo = 10 ** Math.floor(Math.log10(max / 4)), tick = [1, 2, 2.5, 5, 10].map(x => x * passo).find(x => max / x <= 5);
    const top = Math.ceil(max / tick) * tick, y = v => T + ph - v / top * ph;
    const bw = (W - L - R) / itens.length, w = Math.max(1, Math.min(24, bw - 2));
    let s = '';
    for (let t = 0; t <= top + 1e-9; t += tick) s += `<line class="gl" x1="${L}" x2="${W - R}" y1="${y(t)}" y2="${y(t)}"/><text x="${L - 6}" y="${y(t) + 4}" text-anchor="end">${fmtEixo(F.med === 'n' ? t : t / 1000)}</text>`;
    const cada = Math.ceil(itens.length / Math.max(1, Math.floor((W - L) / 56)));
    itens.forEach((o, i) => {
      const x = L + i * bw + (bw - w) / 2; let base = 0;
      o.v.forEach((v, j) => {
        if (v <= 0) return;
        const y0 = y(base), y1 = y(base + v), gap = base > 0 ? 2 : 0, h = Math.max(0, y0 - y1 - gap), r = Math.min(4, w / 2, h);
        const topo = j === o.v.length - 1 || o.v.slice(j + 1).every(z => z <= 0);
        s += topo ? `<path class="r${j + 1}" d="M${x},${y0 - gap}V${y0 - gap - h + r}Q${x},${y0 - gap - h} ${x + r},${y0 - gap - h}H${x + w - r}Q${x + w},${y0 - gap - h} ${x + w},${y0 - gap - h + r}V${y0 - gap}Z"/>` : `<rect class="r${j + 1}" x="${x}" y="${y0 - gap - h}" width="${w}" height="${h}"/>`;
        base += v;
      });
      if (i % cada === 0) s += `<text x="${L + i * bw + bw / 2}" y="${H - 6}" text-anchor="middle">${esc(o.rot)}</text>`;
      s += `<rect class="hit" data-i="${i}" x="${L + i * bw}" y="${T}" width="${bw}" height="${ph}" tabindex="-1"/>`;
    });
    svg.innerHTML = s;
  };
  svg.onpointermove = e => {
    const i = e.target.dataset?.i; if (i == null) return dica();
    const o = itens[+i], nomes = o.v.length > 1 ? ['Marcados', 'Não marcados'] : [F.med === 'n' ? 'Indivíduos' : 'Biomassa'];
    dica(e, `<div>${esc(o.tip)}</div>` + o.v.map((v, j) => `<div><span class="l" style="background:var(--s${j + 1})"></span><b>${mostra(v)}</b> ${nomes[j]}</div>`).join('') + (o.v.length > 1 ? `<div>Total <b>${mostra(o.v[0] + o.v[1])}</b> ${unid()}</div>` : ''));
  };
  svg.onpointerleave = () => dica();
  desenhos.set(svg, draw); ro.observe(svg); draw();
}
const fmtEixo = v => v >= 10000 ? nf.format(v / 1000) + ' mil' : nf.format(v);
function dica(e, html) {
  const t = $('tip');
  if (!e) { t.style.display = 'none'; return; }
  t.innerHTML = html; t.style.display = 'block';
  const x = Math.min(e.clientX + 14, innerWidth - t.offsetWidth - 8), y = Math.max(8, e.clientY - t.offsetHeight - 12);
  t.style.left = x + 'px'; t.style.top = y + 'px';
}

// Linhas de barras horizontais empilhadas (marcados | não marcados).
function linhasBarras(el, itens) {
  if (!itens.length) { el.innerHTML = '<div class="vazio">Sem registros no período.</div>'; return; }
  const max = Math.max(...itens.map(o => o.a + o.b)) || 1;
  el.innerHTML = itens.map(o => `<div class="row" title="${esc(o.nome)}: ${mostra(o.a)} marcados, ${mostra(o.b)} não marcados"><div class="nm">${esc(o.nome)}${o.sub ? `<em>${esc(o.sub)}</em>` : ''}</div>` +
    `<div class="bar">${o.a ? `<div class="a" style="width:${100 * o.a / max}%"></div>` : ''}${o.b ? `<div class="b" style="width:${100 * o.b / max}%"></div>` : ''}</div><div class="v">${mostra(o.a + o.b)}</div></div>`).join('');
}
function porEspecie(I) {
  const M = new Map();
  for (const i of I) {
    const s = D.s[i]; if (s < 0 || !D.n[i]) continue;
    const o = M.get(s) || { s, a: 0, b: 0, n: 0, nm: 0, g: 0, cp: 0, ncp: 0, gp: 0, ngp: 0 };
    if (D.m[i] === 1) { o.a += val(i); o.nm += D.n[i]; } else o.b += val(i);
    o.n += D.n[i]; o.g += D.b[i];
    if (D.cp[i] >= 0) { o.cp += D.cp[i] / 10 * D.n[i]; o.ncp += D.n[i]; }
    if (D.b[i] > 0) { o.gp += D.b[i]; o.ngp += D.n[i]; }
    M.set(s, o);
  }
  return [...M.values()];
}
function especies(I) {
  const L = porEspecie(I).sort((x, y) => (y.a + y.b) - (x.a + x.b));
  const top = L.slice(0, 10), resto = L.slice(10);
  const itens = top.map(o => ({ nome: D.especies[o.s].pop || D.especies[o.s].nome, sub: D.especies[o.s].nome, a: o.a, b: o.b }));
  if (resto.length) itens.push({ nome: `Outras ${resto.length} espécies`, sub: '', a: resto.reduce((x, o) => x + o.a, 0), b: resto.reduce((x, o) => x + o.b, 0) });
  $('dEsp').textContent = `${F.med === 'n' ? 'Indivíduos' : 'Biomassa (kg)'} por espécie, as 10 maiores.`;
  linhasBarras($('esp'), itens);
}
function programas(IP) {
  const itens = PROGS.map((p, j) => ({ nome: CURTO[j], sub: '', a: 0, b: 0 }));
  for (const i of IP) { if (D.m[i] === 1) itens[D.p[i]].a += val(i); else if (D.n[i]) itens[D.p[i]].b += val(i); }
  linhasBarras($('prog'), itens.filter(o => o.a + o.b));
}
function segmentada(el, partes) {
  const tot = partes.reduce((x, p) => x + p.v, 0);
  if (!tot) { el.innerHTML = '<div class="vazio">Sem registros.</div>'; return; }
  el.innerHTML = `<div class="segbar" role="img" aria-label="${esc(partes.map(p => `${p.nome}: ${mostra(p.v)} (${Math.round(100 * p.v / tot)}%)`).join('; '))}">` +
    partes.filter(p => p.v).map(p => { const pc = 100 * p.v / tot; return `<div class="${p.c}" style="width:${pc}%" title="${esc(p.nome)}: ${mostra(p.v)} ${unid()}">${pc >= 12 ? Math.round(pc) + '%' : ''}</div>`; }).join('') +
    `</div><div class="leg">${partes.map(p => `<span><i class="${p.c.replace('x', 'k')}"></i>${esc(p.nome)} · ${mostra(p.v)}</span>`).join('')}</div>`;
}
function composicao(I) {
  let a = 0, b = 0; const mg = { Longa: 0, Curta: 0, 'Não migrador': 0 };
  for (const i of I) {
    if (!D.n[i] || D.s[i] < 0) continue;
    if (D.m[i] === 1) a += val(i); else b += val(i);
    const m = D.especies[D.s[i]].mig; if (m in mg) mg[m] += val(i);
  }
  segmentada($('cMarc'), [{ nome: 'Marcados', v: a, c: 'x1' }, { nome: 'Não marcados', v: b, c: 'x2' }]);
  segmentada($('cMig'), [{ nome: 'Migração longa', v: mg.Longa, c: 'x1' }, { nome: 'Migração curta', v: mg.Curta, c: 'x2' }, { nome: 'Não migradores', v: mg['Não migrador'], c: 'x3' }]);
}
function horas(I) {
  const H = Array(24).fill(0); let sem = 0;
  for (const i of I) { if (!D.n[i]) continue; if (D.h[i] < 0) { sem += val(i); continue; } H[Math.floor(D.h[i] / 60)] += val(i); }
  let a = H.findIndex(v => v > 0), b = 23 - [...H].reverse().findIndex(v => v > 0);
  if (a < 0) { a = 6; b = 18; }
  a = Math.max(0, a - 1); b = Math.min(23, b + 1);
  $('dHora').textContent = `${F.med === 'n' ? 'Indivíduos' : 'Biomassa (kg)'} por hora cheia.` + (sem ? ` ${mostra(sem)} sem hora anotada ficam de fora.` : '');
  const itens = []; for (let h = a; h <= b; h++) itens.push({ rot: h + 'h', tip: `${pad(h)}:00 às ${pad(h)}:59`, v: [H[h]] });
  colunas($('hora'), itens);
}
function stp(IP) {
  const M = new Map();
  for (const i of IP) {
    if (D.p[i] !== 3) continue;
    const o = M.get(D.d[i]) || { d: D.d[i], ciclos: new Set(), n: 0, b: 0, mon: 0, est: 0 };
    if (D.c[i] >= 0) { o.ciclos.add(D.c[i]); if (D.pr[i] === 1) o.mon++; if (D.pr[i] === 2) o.est++; }
    o.n += D.n[i]; o.b += D.b[i]; M.set(D.d[i], o);
  }
  const L = [...M.values()].sort((x, y) => y.d - x.d).slice(0, 15);
  if (!L.length) { $('stp').innerHTML = '<div class="vazio">Sem registros de STP no período.</div>'; return; }
  $('stp').innerHTML = `<table><tr><th>Dia</th><th>Ciclos</th><th>Peixes</th><th>Peixes por ciclo</th><th>Biomassa (kg)</th><th>Caçamba</th></tr>` +
    L.map(o => { const c = o.ciclos.size; const cac = o.mon + o.est ? (o.est ? `${Math.round(100 * o.mon / (o.mon + o.est))}% monitorada` : 'monitorada') : ''; return `<tr><td>${br(o.d)}</td><td>${c || '<em>sem nº</em>'}</td><td>${fmt(o.n)}</td><td>${c ? nf1.format(o.n / c) : ''}</td><td>${kg(o.b)}</td><td>${cac}</td></tr>`; }).join('') + '</table>';
}

// ---------- Boletim ----------
const VERBO = ['transpostos', 'capturados', 'capturados', 'transpostos'];
const TITULO = ['Transposição manual', 'Captura e marcação a jusante', 'Monitoramento jusante', 'STP'];
const abrev = n => n === BiosDados.NI ? n : (n => { const p = (n || '').split(' '); return p.length > 1 && !/^(sp|spp)\.?$/.test(p[1]) ? p[0][0] + '. ' + p.slice(1).join(' ') : n; })(n);
const ind = n => `${n} ${n === 1 ? 'indivíduo' : 'indivíduos'}`;
const pl = (n, w) => n === 1 ? w.replace(/s$/, '') : w;
function boletim(dia) {
  let t = `Boletim informativo ${D.usinas[F.u].toUpperCase()}  ${br(dia)}\n`;
  for (let p = 0; p < 4; p++) {
    const R = []; for (let i = 0; i < D.d.length; i++) if (D.d[i] === dia && D.u[i] === F.u && D.p[i] === p && D.s[i] >= 0 && D.n[i]) R.push(i);
    if (!R.length) continue;
    const sm = L => ({ n: L.reduce((a, i) => a + D.n[i], 0), g: L.reduce((a, i) => a + D.b[i], 0) });
    const bloco = L => { const por = {}; for (const i of L) { const k = abrev(D.especies[D.s[i]].nome); (por[k] = por[k] || []).push(i); } return Object.keys(por).sort().map(k => { const s = sm(por[k]); return `${pad(s.n)} ${k}  ${fmt(s.g).replace(/\./g, '')} g`; }).join('\n'); };
    const M = R.filter(i => D.m[i] === 1), NM = R.filter(i => D.m[i] !== 1), tot = sm(R), v = VERBO[p];
    t += `\n${TITULO[p]}\n${tot.n === 1 ? 'Foi' : 'Foram'} ${pl(tot.n, v)} ${ind(tot.n)} com biomassa total de ${Math.round(tot.g)} g.\n`;
    if (M.length) { const s = sm(M); t += `\nMarcados\n${s.n === 1 ? 'Foi marcado' : 'Foram marcados'} ${ind(s.n)} com biomassa total de ${Math.round(s.g)} g.\n\n${bloco(M)}\n`; }
    if (NM.length) { const s = sm(NM); t += `\nNão marcados\n${s.n === 1 ? 'Foi' : 'Foram'} ${pl(s.n, v)} sem marca ${ind(s.n)} com biomassa total de ${Math.round(s.g)} g.\n\n${bloco(NM)}\n`; }
  }
  return t.trim();
}
function boletimOpcoes(IP) {
  const dias = [...new Set(IP.filter(i => D.n[i]).map(i => D.d[i]))].sort((a, b) => b - a).slice(0, 120);
  const atual = +$('bolDia').value;
  $('bolDia').innerHTML = dias.map(d => `<option value="${d}">${br(d)}</option>`).join('');
  if (dias.includes(atual)) $('bolDia').value = atual;
  $('bol').textContent = dias.length ? boletim(+$('bolDia').value) : 'Sem dias de campo no período.';
}
$('bolDia').onchange = () => { $('bol').textContent = boletim(+$('bolDia').value); };
$('bolCopiar').onclick = async () => {
  try { await navigator.clipboard.writeText($('bol').textContent); $('bolMsg').textContent = 'Copiado.'; }
  catch (e) { const r = document.createRange(); r.selectNodeContents($('bol')); getSelection().removeAllRanges(); getSelection().addRange(r); $('bolMsg').textContent = 'Texto selecionado: use Ctrl+C.'; }
};

// ---------- Tabela ----------
let ultimoI = [];
function tabela(I) {
  ultimoI = I;
  const L = porEspecie(I).map(o => { const e = D.especies[o.s]; return { nome: e.nome, pop: e.pop, mig: e.mig, n: o.n, nm: o.nm, nn: o.n - o.nm, kg: o.g / 1000, pm: o.ngp ? o.gp / o.ngp : null, cp: o.ncp ? o.cp / o.ncp : null }; });
  const cols = [['nome', 'Espécie', 1], ['pop', 'Nome popular', 1], ['mig', 'Migração', 1], ['n', 'Indivíduos'], ['nm', 'Marcados'], ['nn', 'Não marcados'], ['kg', 'Biomassa (kg)'], ['pm', 'Peso médio (g)'], ['cp', 'CP médio (cm)']];
  const k = ordem.col;
  L.sort((x, y) => { const a = x[k] ?? -1, b = y[k] ?? -1; const r = typeof a === 'string' ? a.localeCompare(b, 'pt') : a - b; return ordem.desc ? -r : r; });
  const tot = L.reduce((t, o) => (t.n += o.n, t.nm += o.nm, t.kg += o.kg, t), { n: 0, nm: 0, kg: 0 });
  const f = (c, v) => v == null ? '' : c === 'kg' ? nf1.format(v) : c === 'cp' ? nf1.format(v) : typeof v === 'number' ? fmt(v) : esc(v);
  $('tab').innerHTML = !L.length ? '<div class="vazio">Sem registros no período.</div>' :
    `<table><tr>${cols.map(([c, t, txt]) => `<th class="${txt ? 't' : ''}" data-c="${c}" aria-sort="${c === k ? (ordem.desc ? 'descending' : 'ascending') : 'none'}">${t}${c === k ? (ordem.desc ? ' ↓' : ' ↑') : ''}</th>`).join('')}</tr>` +
    L.map(o => `<tr>${cols.map(([c, , txt]) => `<td class="${txt ? 't' : ''}">${c === 'nome' ? `<i>${esc(o.nome)}</i>` : f(c, o[c])}</td>`).join('')}</tr>`).join('') +
    `<tr><td class="t"><b>Total</b></td><td></td><td></td><td><b>${fmt(tot.n)}</b></td><td><b>${fmt(tot.nm)}</b></td><td><b>${fmt(tot.n - tot.nm)}</b></td><td><b>${nf1.format(tot.kg)}</b></td><td></td><td></td></tr></table>`;
}
$('tab').onclick = e => { const th = e.target.closest('th'); if (!th) return; const c = th.dataset.c; ordem = { col: c, desc: ordem.col === c ? !ordem.desc : !['nome', 'pop', 'mig'].includes(c) }; tabela(ultimoI); };

// ---------- Importar Excel do tablet ----------
$('arq').onchange = async e => {
  const files = [...e.target.files]; e.target.value = '';
  if (!files.length) return;
  if (!window.XLSX && files.some(f => !/\.json$/i.test(f.name))) { $('status').textContent = 'A biblioteca de Excel não carregou. Verifique a internet.'; return; }
  let novo = IMP || BiosDados.vazio(), n = 0;
  for (const f of files) {
    let C;
    if (/\.json$/i.test(f.name)) C = BiosDados.converter(BiosDados.deBackup(JSON.parse(await f.text()), HIST.especies), D.usinas[F.u]);
    else {
      const wb = XLSX.read(await f.arrayBuffer(), { type: 'array' });
      const ws = wb.Sheets['Dados brutos'] || wb.Sheets[wb.SheetNames[0]];
      C = BiosDados.converter(XLSX.utils.sheet_to_json(ws, { raw: true, defval: null }), D.usinas[F.u]);
    }
    n += C.d.length; novo = BiosDados.juntar(novo, C);
  }
  IMP = novo;
  try { localStorage.setItem(LS, JSON.stringify(IMP)); } catch (er) { /* sem espaço: fica só nesta sessão */ }
  F.per = 'ultimo';
  montar();
  $('status').textContent += ` · ${fmt(n)} linhas lidas de ${files.length} arquivo(s)`;
};

// ---------- Estilo visual (prévia para escolher; no Google fica o padrão) ----------
const ESTILOS = [['bios', 'Bios'], ['rio', 'Rio'], ['noite', 'Noite'], ['claro', 'Claro'], ['atual', 'Atual']];
function estilo(e) {
  if (!ESTILOS.some(([k]) => k === e)) e = 'bios';
  if (e === 'atual') delete document.documentElement.dataset.estilo; else document.documentElement.dataset.estilo = e;
  for (const b of $('estBtns').children || []) b.setAttribute('aria-pressed', b.dataset.e === e);
  if (D) desenhar();
}
if (!FONTE && !window.BIOS_DEMO) {
  $('estBtns').innerHTML = ESTILOS.map(([k, t]) => `<button type="button" data-e="${k}">${t}</button>`).join('');
  $('estBtns').onclick = ev => { const b = ev.target.closest('button'); if (b) { history.replaceState(null, '', '#' + b.dataset.e); estilo(b.dataset.e); } };
  $('estilos').hidden = false;
  addEventListener('hashchange', () => estilo(location.hash.slice(1)));
}
estilo(FONTE ? 'bios' : location.hash.slice(1));

// ---------- Início ----------
// Registros enviados pelos tablets: relê a cada 2 minutos sem mexer nos filtros.
async function atualizarVivo() {
  try {
    const r = JSON.parse(await FONTE.aoVivo());
    VIVO = BiosDados.converter(r.linhas || [], null); vivoEm = r.em || '';
    montar();
  } catch (e) { $('status').textContent += ' · falha ao atualizar: ' + (e.message || e); }
}
// Cliente (link com código ou login): sem importação de Excel e com o nome do cliente no topo.
let ACESSO = window.BIOS_ACESSO || null;
const SO_DEMO = !!window.BIOS_DEMO;
function modoCliente() {
  if (!(ACESSO && ACESSO.cliente)) return;
  $('arq').closest('div').hidden = true;
  $('marcaTitulo').textContent = `Painel de campo · ${ACESSO.cliente}`;
  if (ACESSO.sair) { $('sair').hidden = false; }
}
async function iniciar() {
  modoCliente();
  $('carga').hidden = false;
  // Versão de demonstração pública (demo.html): sem o histórico real, só os dados fictícios.
  if (SO_DEMO) {
    HIST = BiosDados.vazio();
    try { HIST.especies = await (await fetch('dados/especies.json')).json(); } catch (e) { /* sem nomes populares */ }
    $('carga').hidden = true; $('conteudo').hidden = false; $('arq').closest('div').hidden = true;
    $('marcaTitulo').textContent = 'Painel de campo · demonstração';
    await alternarDemo(true);
    return;
  }
  try { HIST = FONTE ? JSON.parse((await FONTE.historico()) || 'null') || BiosDados.vazio() : await carregarHistorico(); }
  catch (e) { HIST = BiosDados.vazio(); $('carga').textContent = 'Não foi possível carregar o histórico (' + (e.message || e) + ').'; }
  if (!(ACESSO && ACESSO.cliente)) try { const s = localStorage.getItem(LS); if (s) IMP = JSON.parse(s); } catch (e) { IMP = null; }
  $('carga').hidden = true; $('conteudo').hidden = false;
  montar();
  if (FONTE) { await atualizarVivo(); setInterval(atualizarVivo, 120000); }
  else { $('demoBtn').hidden = false; await alternarDemo(true); }
}

// ---------- Dados de demonstração (só na prévia, fora do Google) ----------
// dados/demo-6meses.json: cópia do app com 6 meses FICTÍCIOS (gerada por scripts/demo.py), a mesma usada no app.
async function alternarDemo(ligar) {
  if (ligar && !DEMO) {
    try { const r = await fetch('dados/demo-6meses.json'); DEMO = BiosDados.converter(BiosDados.deBackup(await r.json(), HIST.especies), 'UHE Funil'); }
    catch (e) { $('status').textContent += ' · não foi possível carregar a demonstração'; return; }
  }
  demoOn = ligar; $('demoBtn').setAttribute('aria-pressed', String(ligar));
  const cs = [...new Set(BiosDados.juntar(HIST, DEMO || BiosDados.vazio()).d.map(campanha))].sort();
  if (ligar) { F.per = 'camp'; F.camp = cs[cs.length - 1]; }
  montar();
}
$('demoBtn').onclick = () => alternarDemo(!demoOn);

// ---------- Login de cliente (usuário e senha da aba Clientes da planilha) ----------
const SS = 'bios-painel-sessao';
function entrarOk(r) {
  ACESSO = window.BIOS_ACESSO = { cliente: r.nome, usinas: r.usinas, c: r.token, sair: true };
  try { sessionStorage.setItem(SS, JSON.stringify(ACESSO)); } catch (e) { /* sem armazenamento: vale só nesta aba */ }
  $('login').hidden = true; document.body.classList.remove('nologin');
  iniciar();
}
if (ACESSO && ACESSO.login) {
  let salvo = null;
  try { salvo = JSON.parse(sessionStorage.getItem(SS) || 'null'); } catch (e) { salvo = null; }
  if (salvo && salvo.c) { ACESSO = window.BIOS_ACESSO = salvo; iniciar().catch(() => { try { sessionStorage.removeItem(SS); } catch (e) {} location.reload(); }); }
  else {
    document.body.classList.add('nologin'); $('login').hidden = false; $('carga').hidden = true;
    setTimeout(() => $('lgUser').focus(), 50);
    $('lgForm').onsubmit = ev => {
      ev.preventDefault();
      const u = $('lgUser').value.trim(), p = $('lgPass').value;
      if (!u || !p) { $('lgMsg').textContent = 'Informe usuário e senha.'; return; }
      $('lgBtn').disabled = true; $('lgMsg').textContent = 'Entrando…';
      google.script.run.withSuccessHandler(r => { $('lgBtn').disabled = false; if (r && r.ok) entrarOk(r); else { $('lgMsg').textContent = (r && r.erro) || 'Usuário ou senha inválidos.'; $('lgPass').value = ''; $('lgPass').focus(); } })
        .withFailureHandler(e => { $('lgBtn').disabled = false; $('lgMsg').textContent = 'Não foi possível entrar agora. Tente de novo.'; })
        .entrar(u, p);
    };
  }
} else iniciar();
$('sair').onclick = () => {
  try { sessionStorage.removeItem(SS); } catch (e) {}
  try { if (window.google && ACESSO && ACESSO.c) google.script.run.sair(ACESSO.c); } catch (e) { /* a sessão expira sozinha */ }
  setTimeout(() => location.reload(), 300);
};
}
