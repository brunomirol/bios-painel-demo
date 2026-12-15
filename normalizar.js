// Converte linhas da aba "Dados brutos" (planilha histórica ou Excel exportado pelo app Bios Campo)
// num conjunto compacto, em colunas, que o painel usa. Funciona no navegador (window.BiosDados)
// e no Node (require), para gerar o histórico com scripts/historico.mjs.
(function (root) {
  'use strict';
  const PROGS = ['Transposição manual', 'Captura e marcação à jusante', 'Monitoramento jusante', 'STP'];
  const norm = s => String(s ?? '').normalize('NFD').replace(/[̀-ͯ]/g, '').toLowerCase().trim();
  const PROG_IDX = { 'transposicao manual': 0, 'captura e marcacao a jusante': 1, 'monitoramento jusante': 2, 'stp': 3 };
  const NI = 'Não identificado';
  const num = v => (v === '' || v == null || isNaN(+v)) ? null : +v;

  // Dia como número de dias desde 01/01/1970 (sem fuso). Aceita número de série do Excel, Date ou texto dd/mm/aaaa ou aaaa-mm-dd.
  function dia(v) {
    if (v == null || v === '') return null;
    if (typeof v === 'number') return Math.floor(v) - 25569;
    if (v instanceof Date) return Math.floor(Date.UTC(v.getFullYear(), v.getMonth(), v.getDate()) / 864e5);
    const s = String(v).trim();
    let m = s.match(/^(\d{4})-(\d{2})-(\d{2})/);
    if (m) return Date.UTC(+m[1], m[2] - 1, +m[3]) / 864e5;
    m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})/);
    if (m) return Date.UTC(+m[3], m[2] - 1, +m[1]) / 864e5;
    return null;
  }
  // Minutos desde meia-noite. Aceita fração do dia (Excel), Date ou "hh:mm".
  function minutos(v) {
    if (v == null || v === '') return null;
    if (typeof v === 'number') return Math.round((v % 1) * 1440) % 1440;
    if (v instanceof Date) return v.getHours() * 60 + v.getMinutes();
    const m = String(v).match(/(\d{1,2}):(\d{2})/);
    return m ? +m[1] * 60 + +m[2] : null;
  }

  function vazio() {
    return { v: 1, progs: PROGS, usinas: [], especies: [], d: [], u: [], p: [], s: [], n: [], b: [], m: [], c: [], h: [], cp: [], pr: [], la: [], lo: [] };
  }

  // linhas: objetos com as chaves do cabeçalho da aba "Dados brutos". usinaPadrao vale para linhas sem a coluna Usina.
  function converter(linhas, usinaPadrao) {
    const D = vazio();
    const iu = {}, ie = {};
    const usina = nome => { const k = nome || usinaPadrao || 'Sem usina'; if (!(k in iu)) { iu[k] = D.usinas.length; D.usinas.push(k); } return iu[k]; };
    // Linhas sem espécie mas com N ou peso (caçamba estimada do STP) entram como "Não identificado".
    const especie = (r, temPeixe) => {
      const nome = String(r['Espécie'] ?? '').replace(/\s+/g, ' ').trim() || (temPeixe ? NI : '');
      if (!nome) return -1;
      if (!(nome in ie)) {
        ie[nome] = D.especies.length;
        const mig = norm(r['Migrador']) === 'sim' ? (norm(r['Migração']) === 'curta' ? 'Curta' : 'Longa') : (norm(r['Migrador']) === 'nao' ? 'Não migrador' : '');
        D.especies.push({ nome, pop: String(r['Nome popular'] ?? '').trim(), fam: String(r['Família'] ?? '').trim(), mig });
      }
      return ie[nome];
    };
    let ignoradas = 0;
    for (const r of linhas) {
      const d = dia(r['Data']);
      const p = PROG_IDX[norm(r['Programa'])];
      if (d == null || p == null) { ignoradas++; continue; }
      const peso = num(r['Peso (g)']);
      let n = num(r['N2']);
      const s = especie(r, (n ?? 0) > 0 || (num(r['Biomassa (g)']) ?? peso ?? 0) > 0);
      if (n == null) n = s >= 0 && D.especies[s].nome !== NI ? 1 : 0;
      if (s < 0) n = 0;
      let b = num(r['Biomassa (g)']);
      if (b == null) b = peso != null ? peso * n : 0;
      const mk = norm(r['Marcados']);
      const m = s < 0 ? -1 : mk === 'sim' ? 1 : mk === 'nao' ? 0 : (num(r['Nº marca']) ? 1 : 0);
      const proc = norm(r['Procedimento adotado na caçamba']);
      D.d.push(d); D.u.push(usina(String(r['Usina'] ?? '').trim()));
      D.p.push(p); D.s.push(s); D.n.push(n); D.b.push(Math.round(b));
      D.m.push(m);
      D.c.push(num(r['N ciclos']) ?? -1);
      D.h.push(minutos(r['Hora: captura ou ciclo']) ?? -1);
      const cp = num(r['CP (cm)']);
      D.cp.push(cp == null ? -1 : Math.round(cp * 10));
      D.pr.push(proc.startsWith('monitor') ? 1 : proc.startsWith('estim') ? 2 : 0);
      // Posição GPS do registro (app 0.3.0 em diante). 0 = sem posição.
      const la = num(r['Latitude']), lo = num(r['Longitude']);
      const ok = la != null && lo != null && la !== 0 && Math.abs(la) <= 90 && Math.abs(lo) <= 180;
      D.la.push(ok ? Math.round(la * 1e5) / 1e5 : 0); D.lo.push(ok ? Math.round(lo * 1e5) / 1e5 : 0);
    }
    D.ignoradas = ignoradas;
    return D;
  }

  // Junta conjuntos. Os dias (usina + programa + data) presentes em "novo" substituem os mesmos dias de "base",
  // para que importar de novo o mesmo Excel não duplique registros.
  function juntar(base, novo) {
    const D = vazio();
    D.progs = PROGS;
    const iu = {}, ie = {};
    const mapa = (X, lista, idx, chave, add) => lista.map(o => { const k = chave(o); if (!(k in idx)) { idx[k] = add.length; add.push(o); } return idx[k]; });
    const bu = mapa(base, base.usinas, iu, x => x, D.usinas), be = mapa(base, base.especies, ie, x => x.nome, D.especies);
    const nu = mapa(novo, novo.usinas, iu, x => x, D.usinas), ne = mapa(novo, novo.especies, ie, x => x.nome, D.especies);
    const dias = new Set();
    for (let i = 0; i < novo.d.length; i++) dias.add(nu[novo.u[i]] + '|' + novo.p[i] + '|' + novo.d[i]);
    const copiar = (X, U, E, pular) => {
      for (let i = 0; i < X.d.length; i++) {
        if (pular && dias.has(U[X.u[i]] + '|' + X.p[i] + '|' + X.d[i])) continue;
        D.d.push(X.d[i]); D.u.push(U[X.u[i]]); D.p.push(X.p[i]); D.s.push(X.s[i] < 0 ? -1 : E[X.s[i]]);
        for (const k of ['n', 'b', 'm', 'c', 'h', 'cp', 'pr', 'la', 'lo']) D[k].push(X[k] ? X[k][i] : 0);
      }
    };
    copiar(base, bu, be, true);
    copiar(novo, nu, ne, false);
    return D;
  }

  // Cópia de segurança do app ({ saidas: [{ h, r: [...] }] }) para linhas no formato "Dados brutos".
  // especies: lista { nome, pop, fam, mig } (por exemplo, a do histórico) para completar nome popular e migração.
  function deBackup(db, especies) {
    const meta = {}; (especies || []).forEach(e => meta[e.nome] = e);
    const L = [];
    for (const s of (db && db.saidas) || []) {
      const h = s.h || {}, stp = h.prog === 'STP';
      for (const r of s.r || []) {
        const e = meta[r.esp] || {}, c = r.ciclo || {}, n = r.semPeixe ? 0 : (+r.n || 0), pc = +r.pc || 0;
        L.push({ 'Programa': h.prog, 'Data': h.data, 'Usina': h.usina, 'Equipe': h.equipe,
          'Hora: captura ou ciclo': stp && c.hciclo ? c.hciclo : r.hora, 'Espécie': r.esp, 'Nome popular': e.pop, 'Família': e.fam,
          'Migrador': e.mig ? (e.mig === 'Não migrador' ? 'Não' : 'Sim') : '', 'Migração': e.mig === 'Curta' ? 'Curta' : e.mig === 'Longa' ? 'Longa' : '',
          'N2': n, 'CP (cm)': r.cp, 'Peso (g)': r.pc, 'Biomassa (g)': pc ? pc * n : '', 'Nº marca': r.marca, 'Marcados': r.semPeixe ? '' : (r.marca ? 'Sim' : 'Não'),
          'N ciclos': stp ? c.ciclo : '', 'Procedimento adotado na caçamba': stp ? c.proc : '',
          'Latitude': r.geo ? r.geo.lat : '', 'Longitude': r.geo ? r.geo.lon : '' });
      }
    }
    return L;
  }

  const api = { PROGS, NI, deBackup, converter, juntar, vazio, dia, minutos };
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
  else root.BiosDados = api;
})(typeof window !== 'undefined' ? window : globalThis);
