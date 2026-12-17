/* =====================================================================
   PAINEL OPERACIONAL · RJ15 · Inventário
   Arquivo de ESTRUTURA (lógica): leitura dos Excel, confronto de IDs,
   cálculo de status, prioridade por onda, dashboard e PDF.
   Interface: index.html
   ===================================================================== */
(function (root) {
  'use strict';

  /* ---------- utilidades ---------- */
  const norm = s => String(s == null ? '' : s).normalize('NFD').replace(/[\u0300-\u036f]/g, '')
    .toLowerCase().replace(/[^a-z0-9/ ]+/g, ' ').replace(/\s+/g, ' ').trim();
  const txt = v => String(v == null ? '' : v).trim();
  const KEY = v => txt(v).toUpperCase().replace(/\s+/g, ' ');
  // remove sujeira de leitura no início do código (ex.: ">H1_PM1" vira "H1_PM1")
  const cleanCode = v => txt(v).replace(/^[^A-Za-z0-9]+/, '').trim();
  const parseBR = s => { const m = txt(s).match(/(\d{1,2})\/(\d{1,2})\/(\d{4})(?:\s+(\d{1,2}):(\d{2})(?::(\d{2}))?)?/); return m ? new Date(+m[3], m[2] - 1, +m[1], +(m[4] || 0), +(m[5] || 0), +(m[6] || 0)).getTime() : 0; };
  const esc = s => String(s == null ? '' : s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));

  /* ---------- reconhecimento automático de colunas ---------- */
  const SYN = {
    id: ['id pacote', 'id do pacote', 'id', 'pacote', 'package id', 'package', 'parcel id', 'parcel', 'shipment id', 'tracking', 'tracking number', 'tracking id', 'waybill', 'barcode', 'codigo', 'etiqueta'],
    gaiola: ['gaiola', 'id gaiola', 'id da gaiola', 'cage', 'cage id', 'cage number', 'cage name', 'cage code', 'container'],
    rota: ['rota', 'route', 'route id', 'route name', 'route code', 'id rota', 'rota atual', 'rota separacao'],
    desc: ['descricao', 'description', 'item description', 'bairro', 'neighborhood', 'district', 'cidade', 'city', 'endereco', 'address', 'destino', 'destination', 'produto', 'product'],
    ciclo: ['ciclo', 'cycle', 'turno', 'periodo', 'period', 'am/pm', 'shift'],
    status: ['status gaiola', 'cage status', 'status', 'situacao', 'estado', 'state'],
    opBipou: ['operador bipou', 'operador que bipou', 'bipado por', 'scanned by', 'scanner', 'operador', 'operator', 'operator name', 'audited by', 'usuario', 'auditor', 'nome operador', 'user'],
    opFinal: ['operador finalizou', 'operador que finalizou', 'finalizado por', 'finalizou', 'usuario finalizou', 'operador final', 'finished by', 'finalized by', 'closed by', 'completed by', 'operator finished', 'finalizer'],
    tipo: ['tipo', 'type', 'divergencia', 'discrepancy', 'ocorrencia', 'issue', 'resultado', 'result'],
    onda: ['onda', 'wave', 'wave number']
  };
  Object.assign(SYN, {
    parada: ['parada', 'stop', 'stop number'],
    ponto: ['ponto', 'point'],
    local: ['localizacao do pacote', 'localizacao', 'location', 'package location'],
    detalhe: ['detalhe do pacote', 'detalhe', 'detail', 'package detail'],
    placa: ['placa', 'plate', 'license plate', 'vehicle'],
    data: ['data auditoria', 'data da auditoria', 'data', 'date', 'audit date', 'data hora', 'timestamp'],
    idRota: ['id da rota', 'id rota', 'route id'],
    rotaOrig: ['rota original', 'original route'],
    doca: ['doca', 'dock'],
    transp: ['transportadora', 'carrier'],
    tipoVeic: ['tipo de veiculo', 'vehicle type'],
    tipoRota: ['tipo de rota', 'route type'],
    tipoArea: ['tipo de area', 'area type'],
    cluster: ['cluster']
  });
  SYN.rota.push('n rota', 'no rota', 'numero rota', 'numero da rota', 'id da rota', 'route number', 'rota otimizada', 'optimized route');
  SYN.opBipou.unshift('rep auditoria', 'rep', 'representante');
  SYN.status = SYN.status.filter(s => s !== 'estado' && s !== 'state');
  SYN.tipo.unshift('estado', 'state');
  const ORDER = {
    base: ['gaiola', 'desc', 'rota', 'id'],
    sep: ['status', 'ciclo', 'local', 'detalhe', 'parada', 'ponto', 'gaiola', 'desc', 'rota', 'id'],
    aud: ['opFinal', 'opBipou', 'tipo', 'status', 'ciclo', 'data', 'gaiola', 'desc', 'rota', 'id'],
    adu: ['opBipou', 'tipo', 'placa', 'data', 'rota', 'id'],
    rotas: ['onda', 'idRota', 'rotaOrig', 'rota', 'doca', 'transp', 'placa', 'tipoVeic', 'tipoRota', 'tipoArea', 'cluster']
  };
  const REQ = { sep: ['id', 'rota'], aud: ['id', 'gaiola'], adu: ['id', 'rota'], rotas: ['rota', 'onda'] };
  const LABELS = {
    id: 'ID do pacote', gaiola: 'Gaiola', rota: 'Rota', desc: 'Descrição', ciclo: 'Ciclo (AM/PM)',
    status: 'Status da gaiola', opBipou: 'Operador que bipou', opFinal: 'Operador que finalizou',
    tipo: 'Estado (correto / a mais / faltante)', onda: 'Onda', parada: 'Parada', ponto: 'Ponto',
    local: 'Localização do pacote', detalhe: 'Detalhe do pacote', placa: 'Placa', data: 'Data da auditoria',
    idRota: 'ID da rota', rotaOrig: 'Rota original', doca: 'Doca', transp: 'Transportadora',
    tipoVeic: 'Tipo de veículo', tipoRota: 'Tipo de rota', tipoArea: 'Tipo de área', cluster: 'Cluster'
  };
  const KINDS = {
    sep: { nome: 'Planilha de separação', ajuda: 'IDs e suas gaiolas/rotas (referência para o confronto)' },
    aud: { nome: 'Planilha de auditoria', ajuda: 'Gaiola, estado do ID e rep auditoria. Cada carga é SOMADA ao histórico (detecta as ajustadas)' },
    adu: { nome: 'Planilha de aduana', ajuda: 'Rota, placa, estado do ID e rep auditoria (limpa os números após "|" da rota)' },
    rotas: { nome: 'Lista de rotas / ondas', ajuda: 'Onda, rota otimizada, doca, transportadora, placa e cluster (prioridade)' }
  };

  function autoMap(kind, headers) {
    const hn = headers.map(norm), map = {}, used = new Set(), order = ORDER[kind];
    for (const f of order) {
      const sy = (f === 'status' && kind === 'sep') ? SYN.status.concat(['estado', 'state', 'estado da rota', 'estado da gaiola', 'route status']) : SYN[f];
      const i = hn.findIndex((h, ix) => !used.has(ix) && sy.includes(h));
      if (i >= 0) { map[f] = headers[i]; used.add(i); }
    }
    for (const f of order) {
      if (map[f]) continue;
      const syns = SYN[f].filter(s => s.length >= 4).sort((a, b) => b.length - a.length);
      let hit = -1;
      for (const s of syns) { hit = hn.findIndex((h, ix) => !used.has(ix) && h.includes(s)); if (hit >= 0) break; }
      if (hit >= 0) { map[f] = headers[hit]; used.add(hit); }
    }
    return map;
  }

  const ALL_SYN = [].concat(...Object.values(SYN));
  function parseSheetRows(aoa) {
    const best = 0; // sempre usa a primeira linha da planilha como cabeçalho
    const seen = {};
    const headers = (aoa[best] || []).map((h, i) => {
      let n = txt(h) || ('Coluna ' + (i + 1));
      if (seen[n]) { seen[n]++; n = n + ' (' + seen[n] + ')'; } else seen[n] = 1;
      return n;
    });
    const rows = [];
    for (let r = best + 1; r < aoa.length; r++) {
      const row = aoa[r];
      if (!row || row.every(c => txt(c) === '')) continue;
      const o = {};
      headers.forEach((h, i) => { o[h] = row[i] == null ? '' : row[i]; });
      rows.push(o);
    }
    return { headers, rows };
  }

  /* ---------- classificadores ---------- */
  function cyc(...vals) {
    for (const v of vals) {
      const n = norm(v);
      if (!n) continue;
      if (/\bcpm\d*\b/.test(n)) return 'CPM';
      if (/\bsd\d*\b/.test(n)) return 'SD';
      if (/\bpm\d*\b|tarde|noite|afternoon|evening|night/.test(n)) return 'PM';
      if (/\bam\d*\b|manha|madrugada|morning/.test(n)) return 'AM';
    }
    return '';
  }
  const CICLOS = ['AM', 'PM', 'SD', 'CPM', 'N/D'];
  const isCancel = s => /cancel/.test(norm(s));
  const isAberta = s => /em uso|in use|nao fech|n fech|abert|pendente|open|nao finaliz|andamento|pending|not clos|unclos|not final|not complet|incomplete|in progress/.test(norm(s));
  const isFechada = s => !isAberta(s) && /fechad|closed|finaliz|final|conclu|complet|done|encerr/.test(norm(s));
  const parseOnda = v => { const m = txt(v).match(/\d+/); return m ? parseInt(m[0], 10) : null; };

  const STATUS = {
    fechada: { label: 'Fechada 100%', cor: '#16a34a' },
    ajustada: { label: 'Ajustada', cor: '#0d9488' },
    a_mais: { label: 'Com a mais', cor: '#d97706' },
    faltante: { label: 'Com faltante', cor: '#dc2626' },
    cancelado: { label: 'Cancelada', cor: '#6b7280' },
    pendente: { label: 'Não auditada', cor: '#2563eb' },
    aberta: { label: 'Não fechada', cor: '#7c3aed' },
    em_auditoria: { label: 'Em auditoria', cor: '#4f46e5' }
  };
  const PENDENTES = ['pendente', 'aberta', 'em_auditoria'];

  /* =====================================================================
     NÚCLEO: confronto dos IDs
     ===================================================================== */
  function compute(raw, map) {
    raw = raw || {}; map = map || {};
    // Se a coluna "Localização do pacote" não foi reconhecida pelo nome, procura pelo conteúdo (Na estação / Caminho para a estação)
    if (raw.sep && raw.sep.rows && raw.sep.rows.length && !(map.sep && map.sep.local)) {
      const amostra = raw.sep.rows.slice(0, 50), usadas = new Set(Object.values(map.sep || {}));
      const h = Object.keys(raw.sep.rows[0]).find(k => !usadas.has(k) && amostra.filter(r => /caminho|estac/.test(norm(r[k]))).length >= Math.max(1, amostra.length * 0.5));
      if (h) { map = Object.assign({}, map); map.sep = Object.assign({}, map.sep, { local: h }); }
    }
    const col = (kind, row, f) => {
      const h = map[kind] && map[kind][f]; let v = h ? txt(row[h]) : '';
      if (f === 'rota' || f === 'gaiola') { if (kind === 'adu') v = v.split('|')[0]; v = cleanCode(v); } // aduana: remove "| 477222964"
      return v;
    };
    const pick = i => ({ parada: i.parada || '', ponto: i.ponto || '', local: i.local || '', detalhe: i.detalhe || '' });
    const has = (kind, f) => !!(map[kind] && map[kind][f]);

    // Base de dados = verdade do sistema
    const base = new Map();
    ((raw.base && raw.base.rows) || []).forEach(r => {
      const id = KEY(col('base', r, 'id')); if (!id) return;
      base.set(id, { gaiola: col('base', r, 'gaiola'), rota: col('base', r, 'rota'), desc: col('base', r, 'desc') });
    });

    const G = new Map();
    const get = name => {
      if (!G.has(name)) G.set(name, {
        gaiola: name, rotas: {}, descs: {}, ciclo: '', expected: new Set(), bipped: new Set(),
        hist: new Map(), fixed: new Set(), exMissing: new Set(), exExtra: new Set(), opB: new Set(), opF: new Set(), opById: new Map(),
        recs: [], cCor: 0, cMais: 0, cFalt: 0,
        sepRows: 0, sepNa: 0, sepCam: 0, sepOut: 0, audRows: 0, data: '', sepStatus: [], audFinal: false, cancel: false, aberta: false, fechadaSep: false
      });
      return G.get(name);
    };
    const inc = (o, k) => { if (k) o[k] = (o[k] || 0) + 1; };

    // Separação
    const sepInfo = new Map(); let sepHasIds = false;
    ((raw.sep && raw.sep.rows) || []).forEach(r => {
      const name = txt(col('sep', r, 'gaiola')) || txt(col('sep', r, 'rota')); if (!name) return;
      const g = get(name), id = KEY(col('sep', r, 'id')), rota = col('sep', r, 'rota'), desc = col('sep', r, 'desc'), st = col('sep', r, 'status');
      g.sepRows++; inc(g.rotas, rota); inc(g.descs, desc);
      // Localização do pacote: "Na estação" = pacote já separado; "Caminho para a estação" = ainda não chegou
      const loc = norm(col('sep', r, 'local'));
      if (/caminho|a caminho|en route|on the way|transit|rumo/.test(loc)) g.sepCam++;
      else if (/na estacao|in station|at station|estacao/.test(loc)) g.sepNa++;
      else g.sepOut++;
      g.ciclo = g.ciclo || cyc(col('sep', r, 'ciclo'), name);
      if (st) { if (isCancel(st)) g.cancel = true; else if (isAberta(st)) g.aberta = true; else if (isFechada(st)) g.fechadaSep = true; }
      if (id) { sepHasIds = true; g.expected.add(id); sepInfo.set(id, { gaiola: name, rota, desc, parada: col('sep', r, 'parada'), ponto: col('sep', r, 'ponto'), local: col('sep', r, 'local'), detalhe: col('sep', r, 'detalhe') }); }
    });

    // Auditoria
    const IDH = new Map(); let gseq = 0; // histórico global por ID (todas as gaiolas)
    let audLoaded = !!(raw.aud && raw.aud.rows && raw.aud.rows.length);
    // se a auditoria já traz o Estado de cada ID (Correto / A mais / Faltante), ele é a fonte da verdade
    const audHasTipo = has('aud', 'tipo') && ((raw.aud && raw.aud.rows) || []).some(r => col('aud', r, 'tipo'));
    const audHasFinalInfo = has('aud', 'opFinal') || has('aud', 'status');
    ((raw.aud && raw.aud.rows) || []).forEach(r => {
      const id = KEY(col('aud', r, 'id'));
      let name = txt(col('aud', r, 'gaiola'));
      if (!name && id && sepInfo.has(id)) name = sepInfo.get(id).gaiola;
      if (!name) return;
      const g = get(name), tipo = norm(col('aud', r, 'tipo')), ob = col('aud', r, 'opBipou'), of = col('aud', r, 'opFinal'), st = col('aud', r, 'status');
      // Auditoria cancelada (Estado = Cancelada): não vale como auditoria; fica registrada à parte
      if (isCancel(st) || /cancel/.test(tipo)) {
        const c = g.canc || (g.canc = { recs: [], cCor: 0, cMais: 0, cFalt: 0 }), cts = parseBR(col('aud', r, 'data')) || 0;
        c.recs.push({ ts: cts, op: ob || of }); g.cancTs = Math.max(g.cancTs || 0, cts);
        if (/falt|miss|short|lost/.test(tipo)) c.cFalt++; else if (/mais|sobr|excess|extra|surplus|overage|over/.test(tipo)) c.cMais++; else if (/corret|correct|found|ok/.test(tipo)) c.cCor++;
        return;
      }
      g.audRows++; inc(g.rotas, col('aud', r, 'rota')); inc(g.descs, col('aud', r, 'desc'));
      g.ciclo = g.ciclo || cyc(col('aud', r, 'ciclo'), name);
      const dt = col('aud', r, 'data'); if (dt && (!g.data || parseBR(dt) >= parseBR(g.data))) g.data = dt;
      g.recs.push({ ts: parseBR(dt) || 0, op: col('aud', r, 'opBipou') });
      const isMiss = /falt|miss|short|lost/.test(tipo), isPend = /pend/.test(tipo); // Pendente = ID voltou a precisar de auditoria
      if (ob) { (isMiss ? g.opF : g.opB).add(ob); if (id) g.opById.set(id, ob); }
      if (of) { g.opF.add(of); g.audFinal = true; }
      if (st && isFechada(st)) g.audFinal = true;
      if (id) {
        const gl = IDH.get(id) || []; IDH.set(id, gl);
        gl.push({ ts: parseBR(col('aud', r, 'data')) || 0, seq: ++gseq, gaiola: name, miss: isMiss, pend: isPend, extra: /mais|sobr|excess|extra|surplus|overage|over/.test(tipo), op: ob, data: col('aud', r, 'data') });
        const hl = g.hist.get(id) || []; g.hist.set(id, hl);
        hl.push({ ts: parseBR(col('aud', r, 'data')) || 0, seq: g.audRows, miss: isMiss, pend: isPend, extra: /mais|sobr|excess|extra|surplus|overage|over/.test(tipo) });
        if (/falt|miss|short|lost/.test(tipo)) g.exMissing.add(id);
        else if (isPend) { /* pendente: ainda não auditado, não conta como bipado */ }
        else {
          g.bipped.add(id);
          if (/mais|sobr|excess|extra|surplus|overage|over/.test(tipo)) g.exExtra.add(id);
          if (ob) g.opById.set(id, ob);
        }
      }
    });

    // Sessão final da auditoria da gaiola: último auditor, duração (min) e hora da última bipagem
    const MESES = ['jan', 'fev', 'mar', 'abr', 'mai', 'jun', 'jul', 'ago', 'set', 'out', 'nov', 'dez'];
    const sessao = recs => {
      const rs = recs.filter(x => x.ts > 0).sort((a, b) => a.ts - b.ts);
      if (!rs.length) return { auditor: (recs.slice(-1)[0] || {}).op || '', duracao: null, ultimaTs: 0, ultima: '' };
      const ult = rs[rs.length - 1]; let ini = ult;
      for (let i = rs.length - 2; i >= 0; i--) { if (rs[i].op !== ult.op || ini.ts - rs[i].ts > 60 * 60000) break; ini = rs[i]; }
      const d = new Date(ult.ts), p = n => String(n).padStart(2, '0');
      return { auditor: ult.op, duracao: Math.max(1, Math.round((ult.ts - ini.ts) / 60000)), ultimaTs: ult.ts, ultima: p(d.getHours()) + ':' + p(d.getMinutes()) + ' | ' + p(d.getDate()) + '/' + MESES[d.getMonth()] };
    };
    // gaiola só fica "cancelada" se não houver nenhuma auditoria válida; a sessão cancelada aparece à parte
    G.forEach(g => { if (g.canc && g.audRows === 0) g.cancel = true; });
    const top = o => Object.entries(o).sort((a, b) => b[1] - a[1])[0];
    const sepLoaded = !!(raw.sep && raw.sep.rows && raw.sep.rows.length);
    // Rotas da Lista de rotas que não aparecem em nenhuma planilha de auditoria/separação entram como "falta auditar"
    // (ex.: rota encerrada na separação e ainda sem auditoria)
    ((raw.rotas && raw.rotas.rows) || []).forEach(r => {
      const nome = txt(col('rotas', r, 'rota')); if (!nome) return;
      const k = KEY(nome); let achou = G.has(nome);
      if (!achou) G.forEach(g => { if (KEY(g.gaiola) === k || Object.keys(g.rotas).some(x => KEY(x) === k)) achou = true; });
      if (!achou) { const g = get(nome); inc(g.rotas, nome); }
    });
    const gaiolas = [];
    G.forEach(g => {
      const audited = g.audRows > 0;
      const finalizada = audited && (audHasFinalInfo ? g.audFinal : true);
      const inSep = g.sepRows > 0;
      const items = []; let extraN = 0, missingN = 0, regN = 0;

      // Reauditoria: vale o ÚLTIMO estado de cada ID (pela data). Se já teve a mais/faltante e
      // o último registro é "Correto", o ID foi corrigido e a gaiola conta como ajustada.
      if (audHasTipo) {
        g.exMissing = new Set(); g.exExtra = new Set(); g.fixed = new Set(); g.pend = new Set(); g.bipped = new Set(); g.cCor = 0; g.cMais = 0; g.cFalt = 0;
        g.hist.forEach((arr, id) => {
          arr.sort((a, b) => a.ts - b.ts || a.seq - b.seq);
          const last = arr[arr.length - 1];
          const gl = (IDH.get(id) || []).slice().sort((a, b) => a.ts - b.ts || a.seq - b.seq), glast = gl[gl.length - 1];
          const glastOk = glast && !glast.miss && !glast.extra && !glast.pend;
          // erro nesta gaiola já foi resolvido se o último registro do ID (em qualquer gaiola) é "Correto" e é posterior
          const resolvido = glastOk && (glast.ts > last.ts || (glast.ts === last.ts && glast.seq > last.seq));
          if (last.pend) { if (!resolvido) g.pend.add(id); return; } // Pendente: precisa ser bipado de novo
          if (!last.miss) g.bipped.add(id);
          if (last.miss || last.extra) {
            if (resolvido) { g.fixed.add(id); g.cCor++; } else if (last.miss) { g.exMissing.add(id); g.cFalt++; } else { g.exExtra.add(id); g.cMais++; }
          } else { g.cCor++; if (arr.some(x => x.miss || x.extra)) g.fixed.add(id); }
        });
      } else { g.cCor = Math.max(0, g.bipped.size - g.exExtra.size); g.cMais = g.exExtra.size; g.cFalt = g.exMissing.size; }

      if (audited) {
        g.fixed.forEach(id => {
          const info = sepInfo.get(id) || {};
          regN++;
          items.push({ id, tipo: 'corrigido', gaiolaAtual: g.gaiola, gaiolaCorreta: g.gaiola, rotaCorreta: info.rota || '', desc: info.desc || '', ...pick(info), operador: g.opById.get(id) || '' });
        });
        const extraSet = new Set(g.exExtra);
        if (!audHasTipo && sepHasIds && inSep) g.bipped.forEach(id => { if (!g.expected.has(id)) extraSet.add(id); });
        const missSet = new Set(g.exMissing);
        if (!audHasTipo && finalizada && sepHasIds) g.expected.forEach(id => { if (!g.bipped.has(id)) missSet.add(id); });

        extraSet.forEach(id => {
          const info = base.get(id) || sepInfo.get(id) || {};
          const correta = info.gaiola || '';
          let tipo;
          if (!correta) tipo = 'nao_localizado'; else if (KEY(correta) === KEY(g.gaiola)) tipo = 'regularizado'; else tipo = 'a_mais';
          if (tipo === 'regularizado') regN++; else extraN++;
          items.push({ id, tipo, gaiolaAtual: g.gaiola, gaiolaCorreta: correta, rotaCorreta: info.rota || '', desc: info.desc || '', ...pick(info), operador: g.opById.get(id) || [...g.opB].join(', ') });
        });
        missSet.forEach(id => {
          const info = base.get(id) || sepInfo.get(id) || {};
          const onde = info.gaiola || '';
          let tipo;
          if (onde && KEY(onde) !== KEY(g.gaiola)) tipo = 'regularizado_falt'; else tipo = 'faltante';
          if (tipo === 'faltante') missingN++; else regN++;
          items.push({ id, tipo, gaiolaAtual: g.gaiola, gaiolaCorreta: onde, rotaCorreta: info.rota || '', desc: info.desc || '', ...pick(info), operador: g.opById.get(id) || [...g.opF].join(', ') });
        });
      }

      let status;
      if (g.cancel) status = 'cancelado';
      else if (!audited) status = g.aberta ? 'aberta' : 'pendente';
      else if (!finalizada) status = 'em_auditoria';
      else if (g.pend && g.pend.size > 0) status = 'em_auditoria'; // ainda há IDs pendentes de reauditoria
      else if (missingN > 0) status = 'faltante';
      else if (extraN > 0) status = 'a_mais';
      else if (regN > 0) status = 'ajustada';
      else status = 'fechada';

      const rotaT = top(g.rotas), descT = top(g.descs);
      const rotasCorretas = [...new Set(items.filter(i => i.tipo === 'a_mais' && i.rotaCorreta).map(i => i.rotaCorreta))];
      gaiolas.push({
        gaiola: g.gaiola, ciclo: g.ciclo || cyc(g.gaiola) || 'N/D', rota: rotaT ? rotaT[0] : g.gaiola, desc: descT ? descT[0] : '',
        status, audited, finalizada, inSep, data: g.data, esperados: g.expected.size, bipados: g.bipped.size, pendN: g.pend ? g.pend.size : 0,
        cCor: g.cCor, cMais: g.cMais, cFalt: g.cFalt, ...sessao(g.recs),
        canc: g.canc ? { cCor: g.canc.cCor, cMais: g.canc.cMais, cFalt: g.canc.cFalt, ...sessao(g.canc.recs) } : null,
        audCon: audited && status !== 'em_auditoria' && status !== 'cancelado',
        sepPacotes: g.sepRows, sepNa: g.sepNa, sepCam: g.sepCam,
        // Separação lista só PENDENTES (na estação / a caminho). Sem pendente = encerrada (100% separada).
        sepSit: !sepLoaded ? 'nd' : (g.fechadaSep && !g.aberta ? 'fechada' : g.aberta ? 'aberta' : g.audRows > 0 ? 'fechada' : g.sepRows > 0 ? 'aberta' : 'fechada'),
        extraN, missingN, regN, opBipou: [...g.opB], opFinal: [...g.opF], rotasCorretas, items
      });
    });
    gaiolas.sort((a, b) => a.gaiola.localeCompare(b.gaiola, 'pt-BR', { numeric: true }));

    // Registro de ajustes por ID: onde errou, rota correta e se já foi corrigido
    const ajustes = [];
    if (audHasTipo) IDH.forEach((arr, id) => {
      arr.sort((a, b) => a.ts - b.ts || a.seq - b.seq);
      const erros = arr.filter(x => x.miss || x.extra); if (!erros.length) return;
      const last = arr[arr.length - 1], err = erros[erros.length - 1], info = sepInfo.get(id) || {};
      const corrigido = !last.miss && !last.extra && !last.pend;
      const certa = info.gaiola || (corrigido ? last.gaiola : '');
      ajustes.push({
        id, erro: err.miss ? 'faltante' : 'a_mais', gaiolaErro: err.gaiola, rotaCorreta: certa, rotaSep: info.rota || '',
        dataErro: err.data, opErro: err.op, corrigido, gaiolaFinal: corrigido ? last.gaiola : '', dataCorrecao: corrigido ? last.data : '', opCorrecao: corrigido ? last.op : '',
        parada: info.parada || '', ponto: info.ponto || '', local: info.local || '', detalhe: info.detalhe || '', _ts: err.ts
      });
    });
    ajustes.sort((a, b) => (a.corrigido - b.corrigido) || String(a.gaiolaErro).localeCompare(String(b.gaiolaErro), 'pt-BR', { numeric: true }));

    // Rotas / ondas / prioridade
    const ondaMap = new Map(), infoMap = new Map();
    ((raw.rotas && raw.rotas.rows) || []).forEach(r => {
      const rt = KEY(col('rotas', r, 'rota')); if (!rt) return;
      ondaMap.set(rt, parseOnda(col('rotas', r, 'onda')));
      infoMap.set(rt, { nome: col('rotas', r, 'rota'), idRota: col('rotas', r, 'idRota'), rotaOrig: col('rotas', r, 'rotaOrig'), doca: col('rotas', r, 'doca'), transp: col('rotas', r, 'transp'), placa: col('rotas', r, 'placa'), tipoVeic: col('rotas', r, 'tipoVeic'), tipoRota: col('rotas', r, 'tipoRota'), tipoArea: col('rotas', r, 'tipoArea'), cluster: col('rotas', r, 'cluster') });
    });
    const R = new Map();
    const rget = (k, nome) => { if (!R.has(k)) R.set(k, { rota: nome, onda: ondaMap.has(k) ? ondaMap.get(k) : null, gaiolas: [], info: infoMap.get(k) || {} }); return R.get(k); };
    ondaMap.forEach((o, k) => rget(k, (infoMap.get(k) && infoMap.get(k).nome) || k));
    gaiolas.forEach(g => { if (g.rota) rget(KEY(g.rota), g.rota).gaiolas.push(g); });
    const rotas = [];
    R.forEach(r => {
      const vivas = r.gaiolas.filter(g => g.status !== 'cancelado');
      const ok = vivas.filter(g => g.status === 'fechada' || g.status === 'ajustada').length;
      r.total = vivas.length; r.ok = ok; r.pend = vivas.length - ok;
      r.faltante = vivas.filter(g => g.status === 'faltante').length;
      r.a_mais = vivas.filter(g => g.status === 'a_mais').length;
      r.nao_auditadas = vivas.filter(g => PENDENTES.includes(g.status)).length;
      r.ring = r.gaiolas.length === 0 ? 'gray' : (r.pend > 0 ? 'red' : 'green');
      rotas.push(r);
    });
    const rank = { red: 0, green: 1, gray: 2 };
    rotas.sort((a, b) => rank[a.ring] - rank[b.ring]
      || (a.onda == null ? 99 : a.onda) - (b.onda == null ? 99 : b.onda)
      || b.pend - a.pend || String(a.rota).localeCompare(String(b.rota), 'pt-BR', { numeric: true }));
    let p = 0; rotas.forEach(r => { r.prioridade = r.ring === 'red' ? ++p : null; });

    // KPIs
    const cnt = {}; Object.keys(STATUS).forEach(k => cnt[k] = 0);
    gaiolas.forEach(g => cnt[g.status]++);
    const vivas = gaiolas.length - cnt.cancelado;
    const okN = cnt.fechada + cnt.ajustada;
    const kpi = { total: gaiolas.length, vivas, ok: okN, pct: vivas ? okN / vivas * 100 : 0, cnt, meta: 100 };
    const ciclos = {};
    CICLOS.forEach(c => { ciclos[c] = {}; Object.keys(STATUS).forEach(k => ciclos[c][k] = 0); ciclos[c].total = 0; });
    gaiolas.forEach(g => { const c = ciclos[g.ciclo] ? g.ciclo : 'N/D'; ciclos[c][g.status]++; ciclos[c].total++; });
    Object.values(ciclos).forEach(c => {
      const v = c.total - c.cancelado; c.pct = v ? (c.fechada + c.ajustada) / v * 100 : 0;
    });
    const ondas = {};
    rotas.forEach(r => { const k = r.onda == null ? 'Sem onda' : 'Onda ' + r.onda; (ondas[k] = ondas[k] || { red: 0, green: 0, gray: 0 })[r.ring]++; });

    // Aduana: auditoria por rota/placa (o "| número" da rota já é removido em col())
    const A = new Map();
    ((raw.adu && raw.adu.rows) || []).forEach(r => {
      const rota = col('adu', r, 'rota'); if (!rota) return;
      const k = KEY(rota);
      if (!A.has(k)) A.set(k, { rota, placas: new Set(), ops: new Set(), total: 0, correto: 0, a_mais: 0, faltante: 0, outros: 0, data: '', items: [] });
      const a = A.get(k), t = norm(col('adu', r, 'tipo')), id = col('adu', r, 'id'), pl = col('adu', r, 'placa'), op = col('adu', r, 'opBipou'), dt = col('adu', r, 'data');
      a.total++; if (pl) a.placas.add(pl); if (op) a.ops.add(op);
      if (dt && (!a.data || parseBR(dt) >= parseBR(a.data))) a.data = dt;
      let tipo = 'outros';
      if (/falt|miss|short|lost/.test(t)) tipo = 'faltante';
      else if (/mais|sobr|excess|extra|surplus|over/.test(t)) tipo = 'a_mais';
      else if (/^(corret|ok$|correct)/.test(t)) tipo = 'correto';
      a[tipo]++; a.items.push({ id, tipo, estado: col('adu', r, 'tipo'), placa: pl, operador: op, rota });
    });
    const aduana = [...A.values()].map(a => Object.assign(a, { placas: [...a.placas], ops: [...a.ops], diverg: a.a_mais + a.faltante }))
      .sort((x, y) => y.diverg - x.diverg || String(x.rota).localeCompare(String(y.rota), 'pt-BR', { numeric: true }));
    rotas.forEach(r => { const a = A.get(KEY(r.rota)); r.aduDiv = a ? a.diverg : 0; });
    gaiolas.forEach(g => { const r = R.get(KEY(g.rota)); g.onda = r ? r.onda : null; g.doca = (r && r.info && r.info.doca) || ''; });

    // Resumo das auditorias: concluídas x em andamento e resultado dos pacotes
    const audG = gaiolas.filter(g => g.audited && g.status !== 'cancelado');
    const audResumo = {
      total: audG.length, concluidas: audG.filter(g => g.audCon).length, andamento: audG.filter(g => !g.audCon).length,
      cor: audG.reduce((s, g) => s + g.cCor, 0), mais: audG.reduce((s, g) => s + g.cMais, 0), falt: audG.reduce((s, g) => s + g.cFalt, 0), pend: audG.reduce((s, g) => s + g.pendN, 0)
    };
    audResumo.canceladas = gaiolas.filter(g => g.canc).length;
    audResumo.pacotes = audResumo.cor + audResumo.mais + audResumo.falt;

    // Resumo da Separação: gaiolas fechadas (todos os pacotes na estação) x em separação
    const sepV = sepLoaded ? gaiolas.filter(g => g.status !== 'cancelado') : [];
    const sepResumo = {
      total: sepV.length, fechadas: sepV.filter(g => g.sepSit === 'fechada').length, abertas: sepV.filter(g => g.sepSit === 'aberta').length,
      nd: sepV.filter(g => g.sepSit === 'nd').length, pacotes: sepV.reduce((s, g) => s + g.sepPacotes, 0),
      na: sepV.reduce((s, g) => s + g.sepNa, 0), cam: sepV.reduce((s, g) => s + g.sepCam, 0)
    };
    sepResumo.pct = sepResumo.total ? sepResumo.fechadas / sepResumo.total * 100 : 0;

    // Resumo por onda (1 a 5): quais já foram 100% auditadas e o que ainda falta
    const keysOnda = [1, 2, 3, 4, 5];
    gaiolas.forEach(g => { if (g.onda != null && !keysOnda.includes(g.onda)) keysOnda.push(g.onda); });
    if (gaiolas.some(g => g.onda == null)) keysOnda.push('sem');
    const ondasResumo = keysOnda.map(k => {
      const gs = gaiolas.filter(g => (g.onda == null ? 'sem' : g.onda) === k), vivas = gs.filter(g => g.status !== 'cancelado');
      const n = s => vivas.filter(g => g.status === s).length;
      const ok = n('fechada') + n('ajustada'), naoAud = vivas.filter(g => PENDENTES.includes(g.status)).length;
      const faltante = vivas.filter(g => g.missingN > 0).length, aMais = vivas.filter(g => g.extraN > 0 && g.missingN === 0).length;
      const auditada = vivas.length > 0 && naoAud === 0, concluida = auditada && ok === vivas.length;
      const rotasOnda = new Set(gs.map(g => KEY(g.rota))), rotasOk = [...rotasOnda].filter(rt => gs.filter(g => KEY(g.rota) === rt && g.status !== 'cancelado').every(g => g.status === 'fechada' || g.status === 'ajustada')).length;
      return { key: k, nome: k === 'sem' ? 'Sem onda' : 'Onda ' + k, gaiolas: gs.length, vivas: vivas.length, ok, naoAud, faltante, aMais, ajustadas: n('ajustada'),
        rotas: rotasOnda.size, rotasOk, pct: vivas.length ? ok / vivas.length * 100 : 0, auditada, concluida,
        estado: !vivas.length ? 'vazio' : concluida ? 'concluida' : auditada ? 'auditada' : 'andamento' };
    });

    const sepHasStatus = has('sep', 'status');
    return { sepHasStatus, gaiolas, rotas, kpi, ciclos, ondas, ondasResumo, sepResumo, audResumo, aduana, ajustes, sepHasIds, audLoaded, baseSize: base.size };
  }

  /* =====================================================================
     DADOS DE EXEMPLO (para testar o painel sem planilhas)
     ===================================================================== */
  function buildDemo() {
    let seed = 11; const rnd = () => (seed = (seed * 16807) % 2147483647) / 2147483647;
    const bairros = ['Tijuca', 'Méier', 'Copacabana', 'Madureira', 'Bangu', 'Campo Grande', 'Barra', 'Penha', 'Ilha', 'Centro', 'Realengo', 'Jacarepaguá'];
    const ops = ['Carlos Silva', 'Ana Souza', 'João Lima', 'Marcos Pinto', 'Fernanda Reis'];
    const rotas = []; for (let i = 1; i <= 12; i++) rotas.push({ Rota: 'R-' + (100 + i), Onda: 'Onda ' + (((i - 1) % 5) + 1) });
    const base = [], sep = [], aud = [], plano = []; let pid = 7000000000;
    for (let i = 1; i <= 48; i++) {
      const ciclo = i % 2 ? 'AM' : 'PM', rota = rotas[i % 12].Rota, nome = 'G-' + ciclo + '-' + String(i).padStart(3, '0');
      const n = 6 + Math.floor(rnd() * 7), ids = [];
      for (let k = 0; k < n; k++) { const id = String(pid++); ids.push(id); base.push({ 'ID Pacote': id, 'Gaiola': nome, 'Rota': rota, 'Descrição': bairros[(i + k) % 12] }); }
      const r = rnd(); let cen = r < 0.12 ? 'pend' : r < 0.2 ? 'canc' : r < 0.5 ? 'ok' : r < 0.65 ? 'falt' : r < 0.78 ? 'mais' : r < 0.9 ? 'aj' : 'emaud';
      const onda = ((i % 12) % 5) + 1; // exemplo: onda 3 toda concluída, onda 4 auditada com faltante/a mais
      if (onda === 3) cen = rnd() < 0.5 ? 'ok' : 'aj';
      if (onda === 4) cen = ['ok', 'falt', 'mais', 'aj'][Math.floor(rnd() * 4)];
      plano.push({ nome, ciclo, rota, ids, cen });
    }
    plano.forEach((p, i) => {
      const sepStatus = p.cen === 'canc' ? 'Cancelada' : (p.cen === 'pend' && i % 2 ? 'Não fechada' : 'Fechada');
      p.ids.forEach((id, k) => sep.push({ 'ID Pacote': id, 'Gaiola': p.nome, 'Rota': p.rota, 'Ciclo': p.ciclo, 'Status': sepStatus, 'Localização do pacote': (p.cen === 'pend' && k >= p.ids.length - 2) ? 'Caminho para a estação' : 'Na estação' }));
    });
    plano.forEach((p, i) => {
      if (p.cen === 'pend' || p.cen === 'canc') return;
      const op = ops[i % 5], opF = p.cen === 'emaud' ? '' : ops[(i + 2) % 5];
      const hora = m => '03/12/2026 ' + String(6 + Math.floor(m / 60)).padStart(2, '0') + ':' + String(m % 60).padStart(2, '0');
      const add = (id, estado, m) => aud.push({ 'ID Pacote': id, 'Gaiola': p.nome, 'Rota': p.rota, 'Data auditoria': hora(m), 'Estado': estado, 'Operador Bipou': op, 'Operador Finalizou': opF });
      p.ids.forEach((id, k) => {
        const ultimo = k === p.ids.length - 1;
        if (p.cen === 'falt' && k >= p.ids.length - 1 - (i % 2)) add(id, 'Faltante', 10 + k);
        else if (p.cen === 'aj' && ultimo) { add(id, 'Faltante', 10 + k); add(id, 'Correto', 100 + k); } // faltante e depois reauditado
        else add(id, 'Correto', 10 + k);
      });
      if (p.cen === 'mais') add(plano[(i + 5) % 48].ids[0], 'A mais', 40);
    });
    const mk = (kind, rows, nome) => { const headers = Object.keys(rows[0]); return { headers, rows, fileName: nome }; };
    const raw = { sep: mk('sep', sep, 'Separação (exemplo)'), aud: mk('aud', aud, 'Auditoria (exemplo)'), rotas: mk('rotas', rotas, 'Lista de rotas (exemplo)') };
    const map = {}; Object.keys(raw).forEach(k => map[k] = autoMap(k, raw[k].headers));
    return { raw, map };
  }

  const Core = { compute, autoMap, buildDemo, STATUS, PENDENTES, KINDS, LABELS, ORDER, parseSheetRows, norm, esc };
  root.PainelCore = Core;
  if (typeof module !== 'undefined' && module.exports) module.exports = Core;
  if (typeof document === 'undefined') return;

  /* =====================================================================
     INTERFACE (somente no navegador)
     ===================================================================== */
  const S = { raw: {}, map: {}, res: null, tab: 'dashboard', ciclo: 'todos', filtro: 'todas', busca: '', divTipo: 'todos', acFiltro: 'concluida', acBusca: '', rtBusca: '', rtSel: '', onBusca: '', prBusca: '', ajFiltro: 'todos', aduFiltro: 'todas', onda: null, ondaFiltro: 'todas', updated: null };
  const $ = s => document.querySelector(s);
  const $$ = s => [...document.querySelectorAll(s)];
  let charts = {};
  const fmt = n => Number(n).toLocaleString('pt-BR');
  const pct = n => n.toFixed(1).replace('.', ',') + '%';
  const stB = g => badge(g.status) + (g.pendN ? ` <span class="mut" style="font-size:12px">${g.pendN} pend.</span>` : '');
  const badge = st =>`<span class="badge" style="--c:${STATUS[st].cor}">${STATUS[st].label}</span>`;
  const MAXROWS = 400;

  /* ---- persistência (IndexedDB) ---- */
  const DB = {
    open() { return new Promise((res, rej) => { const r = indexedDB.open('painel-operacional-rj15', 1); r.onupgradeneeded = () => r.result.createObjectStore('kv'); r.onsuccess = () => res(r.result); r.onerror = () => rej(r.error); }); },
    async get(k) { const d = await this.open(); return new Promise((res, rej) => { const q = d.transaction('kv').objectStore('kv').get(k); q.onsuccess = () => res(q.result); q.onerror = () => rej(q.error); }); },
    async set(k, v) { const d = await this.open(); return new Promise((res, rej) => { const t = d.transaction('kv', 'readwrite'); t.objectStore('kv').put(v, k); t.oncomplete = () => res(); t.onerror = () => rej(t.error); }); }
  };
  const salvar = async () => { try { await DB.set('estado', { raw: S.raw, map: S.map, updated: S.updated }); } catch (e) { /* sem persistência */ } };

  /* ---- leitura de arquivo ---- */
  function fixCell(h, v) {
    if (typeof v === 'number') {
      if (/data|date|hora/.test(norm(h)) && v > 30000 && v < 80000) {
        const d = new Date(Math.round((v - 25569) * 86400) * 1000), p = n => String(n).padStart(2, '0');
        return p(d.getUTCDate()) + '/' + p(d.getUTCMonth() + 1) + '/' + d.getUTCFullYear() + ' ' + p(d.getUTCHours()) + ':' + p(d.getUTCMinutes());
      }
      return String(v); // IDs grandes sem notação científica
    }
    return v;
  }
  function lerArquivo(kind, file) {
    return new Promise((resolve, reject) => {
      if (!root.XLSX) { reject(new Error('Biblioteca de Excel não carregou (verifique a internet).')); return; }
      const fr = new FileReader();
      fr.onload = e => {
        try {
          const wb = XLSX.read(e.target.result, { type: 'array' });
          let best = null;
          wb.SheetNames.forEach(n => {
            const aoa = XLSX.utils.sheet_to_json(wb.Sheets[n], { header: 1, defval: '', raw: true });
            if (!best || aoa.length > best.aoa.length) best = { aoa, n };
          });
          if (!best || !best.aoa.length) throw new Error('Planilha vazia');
          const { headers, rows } = parseSheetRows(best.aoa);
          rows.forEach(r => headers.forEach(h => { r[h] = fixCell(h, r[h]); }));
          resolve({ headers, rows, fileName: file.name, aba: best.n });
        } catch (err) { reject(err); }
      };
      fr.onerror = () => reject(fr.error);
      fr.readAsArrayBuffer(file);
    });
  }
  async function carregar(kind, file) {
    if (!file) return;
    toast('Lendo ' + file.name + '…');
    try {
      const d = await lerArquivo(kind, file);
      let msg = null;
      const ant = S.raw[kind];
      // Auditoria acumula: soma as linhas novas ao histórico (sem duplicar linhas iguais)
      if (kind === 'aud' && ant && ant.rows && ant.rows.length && ant.headers.join('|') === d.headers.join('|')) {
        const sig = r => d.headers.map(h => txt(r[h])).join('\u0001');
        const vistos = new Set(ant.rows.map(sig));
        const novas = d.rows.filter(r => { const s = sig(r); if (vistos.has(s)) return false; vistos.add(s); return true; });
        S.raw.aud = { headers: ant.headers, rows: ant.rows.concat(novas), fileName: ant.fileName.split(' + ')[0] + ' + ' + d.fileName, aba: d.aba };
        S.map.aud = autoMap('aud', S.raw.aud.headers);
        msg = 'Auditoria acumulada: +' + fmt(novas.length) + ' novas linhas (' + fmt(d.rows.length - novas.length) + ' já existiam) · total ' + fmt(S.raw.aud.rows.length);
      } else {
        S.raw[kind] = d; S.map[kind] = autoMap(kind, d.headers);
      }
      const faltam = (REQ[kind] || []).filter(f => !S.map[kind][f]);
      recalc();
      toast(msg || (KINDS[kind].nome + ': ' + fmt(d.rows.length) + ' linhas carregadas' + (faltam.length ? ' · faltou reconhecer: ' + faltam.map(f => LABELS[f]).join(', ') : '')), faltam.length ? 'warn' : 'ok');
      if (faltam.length) abrirMapa(kind);
    } catch (e) { toast('Erro ao ler: ' + e.message, 'err'); }
  }

  function recalc() {
    S.res = compute(S.raw, S.map); S.updated = new Date(); render(); renderDrawer(); salvar();
  }

  /* ---- toast ---- */
  let tt;
  function toast(msg, tipo) {
    const t = $('#toast'); t.textContent = msg; t.className = 'toast show ' + (tipo || '');
    clearTimeout(tt); tt = setTimeout(() => t.classList.remove('show'), 3800);
  }

  /* ---- drawer (menu hambúrguer) ---- */
  function renderDrawer() {
    $('#uploads').innerHTML = Object.keys(KINDS).map(k => {
      const d = S.raw[k], ok = !!d;
      return `<div class="up ${ok ? 'ok' : ''}">
        <div class="up-h"><b>${KINDS[k].nome}</b><span class="dot"></span></div>
        <div class="up-s">${KINDS[k].ajuda}</div>
        <div class="up-f">${ok ? `${esc(d.fileName)} · ${fmt(d.rows.length)} linhas` : 'Nenhum arquivo carregado'}</div>
        <div class="up-b">
          <label class="btn sm">Carregar Excel<input type="file" accept=".xlsx,.xls,.xlsm,.csv" data-up="${k}" hidden></label>
          ${ok && (REQ[k] || []).some(f => !S.map[k][f]) ? `<button class="btn sm ghost" data-map="${k}">Ajustar colunas</button>` : ''}
          ${ok ? `<button class="btn sm ghost" data-clear="${k}">${k === 'aud' ? 'Limpar auditoria' : 'Limpar'}</button>` : ''}
        </div></div>`;
    }).join('');
    $$('[data-up]').forEach(i => i.onchange = e => { carregar(i.dataset.up, e.target.files[0]); e.target.value = ''; });
    $$('[data-map]').forEach(b => b.onclick = () => abrirMapa(b.dataset.map));
    $$('[data-clear]').forEach(b => b.onclick = () => {
      const k = b.dataset.clear;
      if (!confirm('Limpar ' + KINDS[k].nome + '? ' + (k === 'aud' ? 'O histórico acumulado de auditorias será apagado.' : 'Os dados carregados serão apagados.'))) return;
      delete S.raw[k]; delete S.map[k]; S.tab = S.tab;
      S.res = compute(S.raw, S.map); S.updated = new Date(); render(); renderDrawer(); salvar();
      toast(KINDS[k].nome + ' limpa', 'ok');
    });
  }
  const abrirDrawer = v => { $('#drawer').classList.toggle('open', v); $('#scrim').classList.toggle('show', v); };

  /* ---- mapeamento manual de colunas ---- */
  function abrirMapa(kind) {
    const d = S.raw[kind];
    const campos = ORDER[kind];
    $('#modal-body').innerHTML = `<h3>Mapear colunas · ${KINDS[kind].nome}</h3>
      <p class="mut">O painel reconhece os cabeçalhos automaticamente. Ajuste aqui se alguma coluna estiver errada.</p>
      <div class="form">${campos.map(f => `<label>${LABELS[f]}<select data-f="${f}"><option value="">— não usar —</option>${d.headers.map(h => `<option ${S.map[kind][f] === h ? 'selected' : ''}>${esc(h)}</option>`).join('')}</select></label>`).join('')}</div>
      <div class="row end"><button class="btn ghost" id="m-x">Cancelar</button><button class="btn" id="m-ok">Aplicar</button></div>`;
    $('#modal').classList.add('show');
    $('#m-x').onclick = fecharModal;
    $('#m-ok').onclick = () => { const m = {}; $$('#modal-body select').forEach(s => { if (s.value) m[s.dataset.f] = s.value; }); S.map[kind] = m; fecharModal(); recalc(); };
  }
  const fecharModal = () => $('#modal').classList.remove('show');

  /* ---- filtros ---- */
  function filtrar() {
    const q = norm(S.busca);
    const base = S.res.gaiolas.filter(g => {
      if (S.ciclo !== 'todos' && g.ciclo !== S.ciclo) return false;
      if (q && !(norm(g.gaiola).includes(q) || norm(g.rota).includes(q) || g.items.some(i => norm(i.id).includes(q)))) return false;
      return true;
    });
    const pass = (g, f) => f === 'todas' ? true : f === 'fechada' ? g.status === 'fechada' : f === 'a_mais' ? g.extraN > 0 : f === 'faltante' ? g.missingN > 0 :
      f === 'cancelado' ? g.status === 'cancelado' : f === 'ajustada' ? g.status === 'ajustada' : f === 'pendente' ? PENDENTES.includes(g.status) :
      f === 'sep_fechada' ? g.sepSit === 'fechada' && g.status !== 'cancelado' : f === 'sep_aberta' ? g.sepSit === 'aberta' && g.status !== 'cancelado' : f === 'sep_sem_aud' ? g.sepSit === 'fechada' && PENDENTES.includes(g.status) : true;
    return { base, pass, lista: base.filter(g => pass(g, S.filtro)) };
  }

  /* ---- views ---- */
  const vazio = () => `<div class="empty card"><div class="empty-ico">▦</div><h2>Nenhum dado carregado</h2>
    <p>Abra o menu <b>☰</b> e carregue as planilhas (Separação, Auditoria e Lista de rotas) para ver o resultado do confronto.</p>
    <div class="row center"><button class="btn" data-act="menu">Abrir menu</button><button class="btn ghost" data-act="demo">Ver com dados de exemplo</button></div></div>`;

  function kpiCard(t, v, cor, sub) { return `<div class="kpi card" style="--c:${cor}"><div class="kpi-t">${t}</div><div class="kpi-v">${v}</div>${sub ? `<div class="kpi-s">${sub}</div>` : ''}</div>`; }

  function vDashboard() {
    const { kpi, ciclos } = S.res, c = kpi.cnt, atingiu = kpi.pct >= kpi.meta - 1e-9;
    const cor = atingiu ? '#16a34a' : kpi.pct >= 80 ? '#d97706' : '#dc2626';
    const linhas = CICLOS.filter(k => ciclos[k].total).map(k => `<tr><td><b>${k}</b></td><td>${ciclos[k].total}</td><td>${ciclos[k].fechada}</td><td>${ciclos[k].ajustada}</td><td>${ciclos[k].a_mais}</td><td>${ciclos[k].faltante}</td><td>${ciclos[k].pendente + ciclos[k].aberta + ciclos[k].em_auditoria}</td><td>${ciclos[k].cancelado}</td><td><b>${pct(ciclos[k].pct)}</b></td></tr>`).join('');
    const prio = S.res.rotas.filter(r => r.ring === 'red').slice(0, 5);
    return `<div class="grid g-hero">
      <div class="card meta" style="--c:${cor}"><div class="meta-h"><span>Gaiolas fechadas · meta ${kpi.meta}%</span><span class="pill" style="--c:${cor}">${atingiu ? 'Meta atingida' : 'Abaixo da meta'}</span></div>
        <div class="meta-v">${pct(kpi.pct)}</div><div class="bar"><i style="width:${Math.min(100, kpi.pct)}%"></i><b style="left:100%"></b></div>
        <div class="meta-s">${fmt(kpi.ok)} de ${fmt(kpi.vivas)} gaiolas fechadas sem erro (100% + ajustadas)${c.cancelado ? ' · ' + c.cancelado + ' canceladas fora da conta' : ''}</div></div>
      <div class="grid g-kpi">
        ${kpiCard('Total de gaiolas', fmt(kpi.total), '#14213d')}
        ${kpiCard('Fechadas 100%', fmt(c.fechada), STATUS.fechada.cor)}
        ${kpiCard('Ajustadas', fmt(c.ajustada), STATUS.ajustada.cor)}
        ${kpiCard('Com a mais', fmt(c.a_mais), STATUS.a_mais.cor)}
        ${kpiCard('Com faltante', fmt(c.faltante), STATUS.faltante.cor)}
        ${kpiCard('Falta auditar', fmt(c.pendente + c.aberta + c.em_auditoria), STATUS.pendente.cor)}
      </div></div>
      <div class="grid g-2">
        <div class="card"><h3>Situação das gaiolas</h3><div class="chart"><canvas id="ch-status"></canvas></div></div>
        <div class="card"><h3>Resultado por ciclo</h3><div class="chart"><canvas id="ch-ciclo"></canvas></div></div>
      </div>
      <div class="grid g-2">
        <div class="card"><h3>Resultado por ciclo (AM, PM, SD e CPM)</h3><div class="tw"><table><thead><tr><th>Ciclo</th><th>Gaiolas</th><th>Fechadas</th><th>Ajust.</th><th>A mais</th><th>Faltante</th><th>Pend.</th><th>Canc.</th><th>% fechadas</th></tr></thead><tbody>${linhas || '<tr><td colspan="9" class="mut">Sem dados</td></tr>'}</tbody></table></div></div>
        <div class="card"><div class="row between"><h3>Prioridades agora</h3><button class="btn sm ghost" data-tab="prioridade">Ver todas</button></div>
          ${prio.length ? prio.map(r => `<div class="mini red"><b>#${r.prioridade} · ${esc(r.rota)}</b><span>${r.onda ? 'Onda ' + r.onda : 'Sem onda'}</span><span>${r.pend} pendente(s)</span></div>`).join('') : '<p class="mut">Nenhuma rota pendente. Carregue a lista de rotas para ver as prioridades por onda.</p>'}
        </div></div>`;
  }

  function vGaiolas() {
    const { base, pass, lista } = filtrar();
    const chips = [['todas', 'Todas'], ['fechada', 'Fechadas 100%'], ['a_mais', 'Com a mais'], ['faltante', 'Com faltante'], ['ajustada', 'Ajustadas'], ['pendente', 'Falta auditar'], ['cancelado', 'Canceladas'], ['sep_fechada', 'Encerradas'], ['sep_aberta', 'Em separação'], ['sep_sem_aud', 'Encerradas · falta auditar']];
    const sepB = g => g.sepSit === 'fechada' ? (g.sepPacotes ? '<span class="badge" style="--c:#16a34a">Encerrada · com itens em falta</span>' : '<span class="badge" style="--c:#16a34a">' + 'Encerrada' + '</span>') : g.sepSit === 'aberta' ? '<span class="badge" style="--c:#d97706">' + 'Em separação' + '</span>' : '<span class="badge" style="--c:#6b7280">sem dados</span>';
    const SR = S.res.sepResumo;
    const sepAviso = S.raw.sep && !S.res.sepHasStatus ? '<div class="notice">Esta planilha de Separação lista só os <b>pacotes pendentes</b> e não traz o <b>Estado</b> da rota (Encerrado / Em uso). Por isso, rota com pendente aparece em <b>Em separação</b>, mesmo se já estiver encerrada no sistema. Rota sem nenhum pendente aparece como <b>Encerrada</b>.</div>' : '';
    const sepKpis = S.raw.sep ? sepAviso + `<div class="grid g-kpi" style="margin-bottom:12px">${kpiCard('Gaiolas encerradas', fmt(SR.fechadas) + ' de ' + fmt(SR.total), STATUS.fechada.cor, pct(SR.pct))}${kpiCard('Em separação', fmt(SR.abertas), STATUS.a_mais.cor, 'ainda com pacote pendente')}${kpiCard('Pacotes pendentes', fmt(SR.pacotes), STATUS.a_mais.cor, fmt(SR.na) + ' na estação · ' + fmt(SR.cam) + ' a caminho')}</div>` : '';
    const rows = lista.slice(0, MAXROWS).map(g => `<tr class="click" data-g="${esc(g.gaiola)}"><td><b>${esc(g.gaiola)}</b></td><td>${g.ciclo}</td><td>${esc(g.rota)}</td><td>${g.onda ? 'Onda ' + g.onda : '–'}</td><td>${esc(g.doca) || '–'}</td><td>${sepB(g)}</td><td>${g.sepPacotes ? g.sepPacotes + ' (' + g.sepNa + ' na estação, ' + g.sepCam + ' a caminho)' : '0'}</td><td>${g.bipados}/${g.esperados}</td><td>${g.extraN || '–'}</td><td>${g.missingN || '–'}</td><td>${stB(g)}</td><td>${esc(g.opBipou.join(', ')) || '–'}</td><td>${esc(g.opFinal.join(', ')) || '–'}</td></tr>`).join('');
    return `${sepKpis}<div class="card"><div class="filters">
      <div class="seg">${['todos'].concat(CICLOS.filter(c => c !== 'N/D' || S.res.ciclos['N/D'].total)).map(c => `<button class="${S.ciclo === c ? 'on' : ''}" data-ciclo="${c}">${c === 'todos' ? 'Todos os ciclos' : c} <b style="font-weight:600;opacity:.7">${c === 'todos' ? S.res.gaiolas.length : S.res.ciclos[c].total}</b></button>`).join('')}</div>
      <input id="busca" class="search" placeholder="Buscar gaiola, rota ou ID do pacote…" value="${esc(S.busca)}"></div>
      <div class="chips">${chips.map(([k, l]) => `<button class="chip ${S.filtro === k ? 'on' : ''}" data-filtro="${k}">${l} <b>${base.filter(g => pass(g, k)).length}</b></button>`).join('')}</div>
      <div class="tw"><table><thead><tr><th>Gaiola</th><th>Ciclo</th><th>Rota</th><th>Onda</th><th>Doca</th><th>Separação</th><th>Pendentes</th><th>Bipados/Esperados</th><th>A mais</th><th>Faltante</th><th>Situação (auditoria)</th><th>Operador (bipou)</th><th>Operador (finalizou)</th></tr></thead><tbody>${rows || '<tr><td colspan="13" class="mut">Nenhuma gaiola neste filtro.</td></tr>'}</tbody></table></div>
      ${lista.length > MAXROWS ? `<p class="mut">Mostrando ${MAXROWS} de ${fmt(lista.length)}. Use a busca para refinar.</p>` : ''}</div>`;
  }

  function vAuditoria() {
    const gs = S.res.gaiolas;
    const falta = gs.filter(g => PENDENTES.includes(g.status));
    const divs = [];
    gs.forEach(g => g.items.forEach(i => { if (i.tipo !== 'regularizado' && i.tipo !== 'regularizado_falt' && i.tipo !== 'corrigido') divs.push(Object.assign({ ciclo: g.ciclo, rota: g.rota }, i)); }));
    const f = S.divTipo, lista = divs.filter(d => f === 'todos' || (f === 'a_mais' && (d.tipo === 'a_mais' || d.tipo === 'nao_localizado')) || (f === 'faltante' && d.tipo === 'faltante'));
    const tipoTxt = t => t === 'a_mais' ? '<span class="badge" style="--c:#d97706">A mais</span>' : t === 'nao_localizado' ? '<span class="badge" style="--c:#d97706">A mais · ID não localizado</span>' : '<span class="badge" style="--c:#dc2626">Faltante</span>';
    return `<div class="card"><div class="row between"><h3>Gaiolas que faltam auditar <span class="count">${falta.length}</span></h3></div>
      <div class="tw"><table><thead><tr><th>Gaiola</th><th>Ciclo</th><th>Rota</th><th>Descrição</th><th>Pacotes</th><th>Situação</th><th>Operador (bipou)</th></tr></thead><tbody>
      ${falta.slice(0, MAXROWS).map(g => `<tr class="click" data-g="${esc(g.gaiola)}"><td><b>${esc(g.gaiola)}</b></td><td>${g.ciclo}</td><td>${esc(g.rota)}</td><td>${esc(g.desc) || '–'}</td><td>${g.esperados}</td><td>${stB(g)}</td><td>${esc(g.opBipou.join(', ')) || '–'}</td></tr>`).join('') || '<tr><td colspan="7" class="mut">Todas as gaiolas já foram auditadas.</td></tr>'}</tbody></table></div></div>
      <div class="card"><div class="row between"><h3>Divergências por ID <span class="count">${lista.length}</span></h3>
        <div class="seg">${[['todos', 'Todos'], ['a_mais', 'A mais'], ['faltante', 'Faltante']].map(([k, l]) => `<button class="${f === k ? 'on' : ''}" data-div="${k}">${l}</button>`).join('')}</div></div>
      <p class="mut">Cada ID foi confrontado com a Separação: a gaiola/rota corretas vêm de onde o ID foi separado.</p>
      <div class="tw"><table><thead><tr><th>ID</th><th>Tipo</th><th>Bipado em</th><th>Rota</th><th>Parada</th><th>Ponto</th><th>Localização do pacote</th><th>Detalhe</th><th>Gaiola correta</th><th>Rota correta p/ atrelar</th><th>Operador</th></tr></thead><tbody>
      ${lista.slice(0, MAXROWS).map(d => `<tr><td><b>${esc(d.id)}</b></td><td>${tipoTxt(d.tipo)}</td><td>${esc(d.gaiolaAtual)}</td><td>${esc(d.rota)}</td><td>${esc(d.parada) || '–'}</td><td>${esc(d.ponto) || '–'}</td><td>${esc(d.local) || '–'}</td><td>${esc(d.detalhe) || '–'}</td><td>${esc(d.gaiolaCorreta) || 'não consta na separação'}</td><td>${esc(d.rotaCorreta) || '–'}</td><td>${esc(d.operador) || '–'}</td></tr>`).join('') || '<tr><td colspan="11" class="mut">Nenhuma divergência.</td></tr>'}</tbody></table></div>
      ${lista.length > MAXROWS ? `<p class="mut">Mostrando ${MAXROWS} de ${fmt(lista.length)}. Gere o PDF ou use a aba Gaiolas para detalhar.</p>` : ''}</div>`;
  }

  function vConclusao() {
    const gs = S.res.gaiolas, ok = gs.filter(g => g.status === 'fechada'), aj = gs.filter(g => g.status === 'ajustada'), { kpi } = S.res;
    const tb = (arr, aj2) => arr.slice(0, MAXROWS).map(g => `<tr class="click" data-g="${esc(g.gaiola)}"><td><b>${esc(g.gaiola)}</b></td><td>${g.ciclo}</td><td>${esc(g.rota)}</td><td>${g.bipados}/${g.esperados}</td>${aj2 ? `<td>${g.regN} ID(s) corrigido(s) na reauditoria</td>` : ''}<td>${esc(g.opFinal.join(', ')) || '–'}</td></tr>`).join('');
    const AR = S.res.audResumo, qac = norm(S.acBusca), pp = n => AR.pacotes ? pct(n / AR.pacotes * 100) : '–', pg = n => AR.total ? pct(n / AR.total * 100) : '–';
    const FA = { todas: g => true, concluida: g => g.audCon, andamento: g => !g.audCon, diverg: g => g.audCon && (g.cMais > 0 || g.cFalt > 0), semdiv: g => g.audCon && g.cMais === 0 && g.cFalt === 0 };
    const okAC = g => !qac || norm(g.gaiola).includes(qac) || norm(g.auditor).includes(qac) || norm(g.rota).includes(qac);
    const cancRows = S.res.gaiolas.filter(g => g.canc && okAC(g)).map(g => ({ ...g, ...g.canc, cancelada: true, pendN: 0, audCon: false }));
    const baseAC = S.res.gaiolas.filter(g => g.audited && g.status !== 'cancelado' && okAC(g));
    FA.cancelada = g => g.cancelada;
    const todasAC = baseAC.concat(cancRows);
    const listaAC = (S.acFiltro === 'cancelada' ? cancRows : S.acFiltro === 'todas' ? todasAC : baseAC.filter(FA[S.acFiltro] || FA.concluida)).sort((a, b) => b.ultimaTs - a.ultimaTs);
    const chipsAC = [['concluida', 'Concluídas'], ['semdiv', 'Concluídas sem divergência'], ['diverg', 'Concluídas com divergência'], ['andamento', 'Em andamento'], ['cancelada', 'Canceladas'], ['todas', 'Todas']];
    const sub = t => `<div class="mut" style="font-size:11.5px">${t}</div>`;
    const audCard = `<div class="card"><h3>Auditorias concluídas <span class="count">${listaAC.length}</span></h3>
      <div class="grid g-kpi" style="margin-bottom:12px">${kpiCard('Gaiolas auditadas', fmt(AR.total), '#14213d')}${kpiCard('Concluídas', fmt(AR.concluidas), STATUS.fechada.cor, pg(AR.concluidas))}${kpiCard('Canceladas', fmt(AR.canceladas), STATUS.faltante.cor, 'auditorias canceladas')}${kpiCard('Em andamento', fmt(AR.andamento), STATUS.em_auditoria.cor, pg(AR.andamento) + ' · ' + fmt(AR.pend) + ' IDs pendentes')}${kpiCard('Pacotes corretos', fmt(AR.cor), STATUS.fechada.cor, pp(AR.cor) + ' de ' + fmt(AR.pacotes))}${kpiCard('Pacotes a mais', fmt(AR.mais), STATUS.a_mais.cor, pp(AR.mais))}${kpiCard('Pacotes faltantes', fmt(AR.falt), STATUS.faltante.cor, pp(AR.falt))}</div>
      <div class="filters"><input id="busca-ac" class="search" placeholder="Buscar gaiola, rota ou auditor…" value="${esc(S.acBusca)}"></div>
      <div class="chips">${chipsAC.map(([k, l]) => `<button class="chip ${S.acFiltro === k ? 'on' : ''}" data-acf="${k}">${l} <b>${(k === 'todas' ? todasAC : k === 'cancelada' ? cancRows : baseAC.filter(FA[k])).length}</b></button>`).join('')}</div>
      <div class="tw"><table><thead><tr><th>Gaiola</th><th>Auditor</th><th>Duração</th><th>Resultados</th><th>Estado</th></tr></thead><tbody>
      ${listaAC.slice(0, MAXROWS).map(g => `<tr class="click" data-g="${esc(g.gaiola)}"><td><b>${esc(g.gaiola)}</b>${sub(g.ciclo + (g.onda ? ' · Onda ' + g.onda : ''))}</td><td>${esc(g.auditor) || '–'}${sub(esc(g.ultima))}</td><td>${g.duracao != null ? g.duracao + ' min' : '–'}</td><td><b>${g.cCor}</b> corretos | <b>${g.cMais}</b> a mais<br><b>${g.cFalt}</b> faltantes${g.pendN ? ' | <b>' + g.pendN + '</b> pendentes' : ''}</td><td>${g.cancelada ? '<span class="badge" style="--c:#dc2626">✕ Cancelada</span>' : g.audCon ? '<span class="badge" style="--c:#16a34a">✓ Concluída</span>' : '<span class="badge" style="--c:#4f46e5">Em andamento</span>'}</td></tr>`).join('') || '<tr><td colspan="5" class="mut">Nenhuma gaiola neste filtro.</td></tr>'}</tbody></table></div>
      ${listaAC.length > MAXROWS ? `<p class="mut">Mostrando ${MAXROWS} de ${fmt(listaAC.length)}. Use a busca para refinar.</p>` : ''}</div>`;
    const A = S.res.ajustes, f = S.ajFiltro, nCor = A.filter(a => a.corrigido).length, nPend = A.length - nCor;
    const lA = A.filter(a => f === 'todos' || (f === 'corrigido' ? a.corrigido : !a.corrigido));
    const eTxt = t => t === 'a_mais' ? '<span class="badge" style="--c:#d97706">A mais</span>' : '<span class="badge" style="--c:#dc2626">Faltante</span>';
    const sTxt = c => c ? '<span class="badge" style="--c:#16a34a">Corrigido</span>' : '<span class="badge" style="--c:#dc2626">Não corrigido</span>';
    const ledger = `<div class="card"><div class="row between wrap"><h3>IDs ajustados: onde foi o erro e se foi corrigido <span class="count">${lA.length}</span></h3>
        <div class="seg">${[['todos', 'Todos ' + A.length], ['corrigido', 'Corrigidos ' + nCor], ['pendente', 'Não corrigidos ' + nPend]].map(([k, l]) => `<button class="${f === k ? 'on' : ''}" data-aj="${k}">${l}</button>`).join('')}</div></div>
      <p class="mut">O painel compara o histórico de auditorias de cada ID. Ao carregar uma nova auditoria ou separação, o resultado é atualizado.</p>
      <div class="tw"><table><thead><tr><th>ID</th><th>Erro</th><th>Bipado em (erro)</th><th>Rota correta</th><th>Situação</th><th>Corrigido em</th><th>Rep (erro)</th><th>Rep (correção)</th><th>Data do erro</th></tr></thead><tbody>
      ${lA.slice(0, MAXROWS).map(a => `<tr><td><b>${esc(a.id)}</b></td><td>${eTxt(a.erro)}</td><td>${esc(a.gaiolaErro)}</td><td>${esc(a.rotaCorreta) || 'não consta na separação'}</td><td>${sTxt(a.corrigido)}</td><td>${esc(a.gaiolaFinal) || '–'}</td><td>${esc(a.opErro) || '–'}</td><td>${esc(a.opCorrecao) || '–'}</td><td>${esc(a.dataErro) || '–'}</td></tr>`).join('') || '<tr><td colspan="9" class="mut">Nenhum ID com ajuste.</td></tr>'}</tbody></table></div></div>`;
    return `${audCard}<div class="grid g-kpi3">${kpiCard('Conclusão da auditoria', pct(kpi.pct), kpi.pct >= 100 ? '#16a34a' : '#d97706', 'meta 100%')}${kpiCard('Fechadas 100%', fmt(ok.length), STATUS.fechada.cor)}${kpiCard('Ajustadas e fechadas sem erro', fmt(aj.length), STATUS.ajustada.cor)}</div>
      <div class="grid g-kpi3">${kpiCard('IDs com erro', fmt(A.length), '#14213d')}${kpiCard('IDs corrigidos', fmt(nCor), STATUS.fechada.cor)}${kpiCard('IDs não corrigidos', fmt(nPend), STATUS.faltante.cor)}</div>
      ${ledger}
      <div class="card"><h3>Gaiolas fechadas 100% <span class="count">${ok.length}</span></h3><div class="tw"><table><thead><tr><th>Gaiola</th><th>Ciclo</th><th>Rota</th><th>Bipados/Esperados</th><th>Operador (finalizou)</th></tr></thead><tbody>${tb(ok, false) || '<tr><td colspan="5" class="mut">Nenhuma ainda.</td></tr>'}</tbody></table></div></div>
      <div class="card"><h3>Gaiolas ajustadas (fechadas sem erro) <span class="count">${aj.length}</span></h3><p class="mut">Tiveram a mais ou faltante, mas foram reauditadas e o último registro de cada ID ficou Correto.</p><div class="tw"><table><thead><tr><th>Gaiola</th><th>Ciclo</th><th>Rota</th><th>Bipados/Esperados</th><th>Ajuste</th><th>Operador (finalizou)</th></tr></thead><tbody>${tb(aj, true) || '<tr><td colspan="6" class="mut">Nenhuma ainda.</td></tr>'}</tbody></table></div></div>`;
  }

  function vPrioridade() {
    const qpr = norm(S.prBusca), rs = S.res.rotas.filter(r => !qpr || norm([r.rota, r.info && r.info.doca, r.info && r.info.transp, r.info && r.info.placa, r.info && r.info.cluster].concat(r.gaiolas.map(g => g.gaiola)).join(' ')).includes(qpr)), ondas = S.res.ondas;
    const info = S.raw.rotas ? '' : '<div class="notice">Carregue a <b>Lista de rotas</b> (rota + onda) para classificar as rotas por onda.</div>';
    const keys = Object.keys(ondas).sort((a, b) => a.localeCompare(b, 'pt-BR', { numeric: true }));
    return `<div class="card"><div class="row between wrap"><h3>Prioridade por onda</h3><div class="row">
        <label class="btn sm">Carregar lista de rotas<input type="file" accept=".xlsx,.xls,.xlsm,.csv" data-up="rotas" hidden></label>
        <label class="btn sm ghost">Carregar separação<input type="file" accept=".xlsx,.xls,.xlsm,.csv" data-up="sep" hidden></label></div></div>${info}
      <div class="filters"><input id="busca-pr" class="search" placeholder="Pesquisar rota, gaiola, doca, transportadora ou placa…" value="${esc(S.prBusca)}"></div>
      <div class="chips">${keys.map(k => `<span class="chip static">${k} <b class="r">${ondas[k].red}</b><b class="g">${ondas[k].green}</b></span>`).join('')}</div>
      <p class="mut"><span class="dotc r"></span> com pendência (prioridade, aparece primeiro) &nbsp; <span class="dotc g"></span> tudo certo &nbsp; <span class="dotc n"></span> sem gaiola na separação</p></div>
      <div class="grid g-routes">${rs.map(r => `<div class="route ${r.ring}"><div class="route-h"><b>${esc(r.rota)}</b><span class="onda">${r.onda ? 'Onda ' + r.onda : 'Sem onda'}</span></div>
        ${r.ring === 'red' ? `<div class="prio">Prioridade #${r.prioridade}</div>` : r.ring === 'green' ? '<div class="okm">Tudo certo</div>' : '<div class="nm">Sem gaiolas na separação</div>'}
        <div class="route-s">${r.ok}/${r.total} gaiolas fechadas</div>
        <div class="route-s">${r.info && r.info.doca ? 'Doca ' + esc(r.info.doca) : ''}${r.info && r.info.transp ? ' · ' + esc(r.info.transp) : ''}</div>
        <div class="route-s">${r.info ? esc(r.info.placa || '') : ''}${r.info && r.info.cluster ? ' · ' + esc(r.info.cluster) : ''}</div>
        <div class="tags">${r.faltante ? `<span class="tag" style="--c:#dc2626">${r.faltante} faltante</span>` : ''}${r.a_mais ? `<span class="tag" style="--c:#d97706">${r.a_mais} a mais</span>` : ''}${r.nao_auditadas ? `<span class="tag" style="--c:#2563eb">${r.nao_auditadas} s/ auditar</span>` : ''}${r.aduDiv ? `<span class="tag" style="--c:#0d9488">${r.aduDiv} na aduana</span>` : ''}</div></div>`).join('')}</div>`;
  }

  function vPesquisa() {
    const rs = S.res.rotas, q = norm(S.rtBusca);
    const hay = r => norm([r.rota, r.info && r.info.doca, r.info && r.info.transp, r.info && r.info.placa, r.info && r.info.cluster].concat(r.gaiolas.map(g => g.gaiola)).join(' '));
    const lista = q ? rs.filter(r => hay(r).includes(q)) : rs;
    const cur = rs.find(r => r.rota === S.rtSel) || (q && (rs.find(r => norm(r.rota) === q) || (lista.length === 1 ? lista[0] : null)));
    const ringTxt = { red: ['Com pendência', '#dc2626'], green: ['Tudo certo', '#16a34a'], gray: ['Sem gaiolas na separação', '#6b7280'] };
    const chips = lista.slice(0, 40).map(r => `<button class="chip ${cur && cur.rota === r.rota ? 'on' : ''}" data-rt="${esc(r.rota)}">${esc(r.rota)} <b>${r.ring === 'red' ? '●' : r.ring === 'green' ? '✓' : '–'}</b></button>`).join('');
    let det = '<p class="mut">Digite o nome da rota (ex.: D8_AM1), uma gaiola, doca, transportadora ou placa. Toque em uma rota para ver tudo sobre ela.</p>';
    if (q && !lista.length) det = '<p class="mut">Nenhuma rota encontrada para essa pesquisa.</p>';
    if (cur) {
      const r = cur, inf = r.info || {}, rt = ringTxt[r.ring], ad = (S.res.aduana || []).find(a => norm(a.rota) === norm(r.rota));
      const sepT = g => g.sepSit === 'fechada' ? 'Fechada 100%' : g.sepSit === 'aberta' ? 'Em separação' : '–';
      const divs = []; r.gaiolas.forEach(g => (g.items || []).forEach(i => { if (i.tipo === 'a_mais' || i.tipo === 'faltante') divs.push({ g, i }); }));
      det = `<div class="card" style="margin-top:12px"><div class="row between wrap"><h3>${esc(r.rota)}</h3><span class="onda">${r.onda ? 'Onda ' + r.onda : 'Sem onda'}</span></div>
        <p><b style="color:${rt[1]}">${rt[0]}</b>${r.ring === 'red' && r.prioridade ? ' · Prioridade #' + r.prioridade : ''}</p>
        <p class="mut">${[inf.doca ? 'Doca ' + esc(inf.doca) : '', esc(inf.transp || ''), esc(inf.placa || ''), esc(inf.cluster || ''), esc(inf.tipoVeic || '')].filter(Boolean).join(' · ') || 'Sem dados da Lista de rotas'}</p></div>
        <div class="grid g-kpi" style="margin:12px 0">${kpiCard('Gaiolas fechadas', r.ok + '/' + r.total, STATUS.fechada.cor)}${kpiCard('Com faltante', fmt(r.faltante), STATUS.faltante.cor)}${kpiCard('Com a mais', fmt(r.a_mais), STATUS.a_mais.cor)}${kpiCard('Falta auditar', fmt(r.nao_auditadas), STATUS.pendente.cor)}${ad ? kpiCard('Na aduana', fmt(ad.total), '#14213d', ad.a_mais + ' a mais · ' + ad.faltante + ' faltante') : ''}</div>
        <div class="card"><h3>Gaiolas da rota <span class="count">${r.gaiolas.length}</span></h3><div class="tw"><table><thead><tr><th>Gaiola</th><th>Ciclo</th><th>Separação</th><th>Situação (auditoria)</th><th>Bipados/Esperados</th><th>A mais</th><th>Faltante</th><th>Auditor</th><th>Última</th></tr></thead><tbody>
        ${r.gaiolas.map(g => `<tr class="click" data-g="${esc(g.gaiola)}"><td><b>${esc(g.gaiola)}</b></td><td>${g.ciclo}</td><td>${sepT(g)}</td><td>${stB(g)}</td><td>${g.bipados}/${g.esperados}</td><td>${g.extraN || '–'}</td><td>${g.missingN || '–'}</td><td>${esc(g.auditor) || '–'}</td><td>${esc(g.ultima) || '–'}</td></tr>`).join('') || '<tr><td colspan="9" class="mut">Nenhuma gaiola desta rota nas planilhas carregadas.</td></tr>'}</tbody></table></div></div>
        <div class="card" style="margin-top:12px"><h3>IDs com divergência <span class="count">${divs.length}</span></h3><div class="tw"><table><thead><tr><th>ID</th><th>Erro</th><th>Gaiola</th><th>Gaiola correta</th><th>Rota correta</th></tr></thead><tbody>
        ${divs.slice(0, MAXROWS).map(({ g, i }) => `<tr><td><b>${esc(i.id)}</b></td><td>${i.tipo === 'a_mais' ? '<span class="badge" style="--c:#d97706">A mais</span>' : '<span class="badge" style="--c:#dc2626">Faltante</span>'}</td><td>${esc(g.gaiola)}</td><td>${esc(i.gaiolaCorreta) || '–'}</td><td>${esc(i.rotaCorreta) || '–'}</td></tr>`).join('') || '<tr><td colspan="5" class="mut">Nenhuma divergência.</td></tr>'}</tbody></table></div></div>`;
    }
    return `<div class="card"><h3>Pesquisar rota <span class="count">${lista.length}</span></h3>
      <div class="filters"><input id="busca-rt" class="search" placeholder="Pesquisar rota, gaiola, doca, transportadora ou placa…" value="${esc(S.rtBusca)}"></div>
      <div class="chips">${chips}</div></div>${det}`;
  }

  const ONDA_EST = {
    concluida: { txt: 'Concluída 100%', cor: '#16a34a' }, auditada: { txt: 'Auditada, com pendências', cor: '#d97706' },
    andamento: { txt: 'Em andamento', cor: '#dc2626' }, vazio: { txt: 'Sem gaiolas', cor: '#6b7280' }
  };
  function vOndas() {
    const R = S.res.ondasResumo;
    if (S.onda !== 'todas' && !R.find(o => String(o.key) === S.onda)) S.onda = String((R.find(o => o.gaiolas) || R[0]).key);
    const cur = S.onda === 'todas' ? null : R.find(o => String(o.key) === S.onda);
    const gs = S.res.gaiolas.filter(g => S.onda === 'todas' || String(g.onda == null ? 'sem' : g.onda) === S.onda);
    const vivas = gs.filter(g => g.status !== 'cancelado');
    const FIL = {
      todas: g => true, ok: g => g.status === 'fechada' || g.status === 'ajustada', falta: g => PENDENTES.includes(g.status),
      faltante: g => g.missingN > 0, a_mais: g => g.extraN > 0, cancelado: g => g.status === 'cancelado', concluida: g => g.audCon
    };
    const chips = [['todas', 'Todas'], ['concluida', 'Auditoria concluída'], ['ok', '100% auditadas'], ['falta', 'Falta auditar'], ['faltante', 'Com faltante'], ['a_mais', 'Com a mais'], ['cancelado', 'Canceladas']];
    const qon = norm(S.onBusca), okON = g => !qon || norm([g.gaiola, g.rota, g.doca, g.auditor].join(' ')).includes(qon);
    const lista = gs.filter(FIL[S.ondaFiltro] || FIL.todas).filter(okON);
    const cards = R.map(o => { const e = ONDA_EST[o.estado], conc = S.res.gaiolas.filter(g => String(g.onda == null ? 'sem' : g.onda) === String(o.key) && g.audCon).length; return `<button class="onda-card ${String(o.key) === S.onda ? 'on' : ''}" style="--c:${e.cor}" data-onda="${o.key}">
        <div class="route-h"><b>${o.nome}</b><span class="pill" style="--c:${e.cor}">${pct(o.pct)}</span></div>
        <div class="bar" style="margin:8px 0"><i style="width:${Math.min(100, o.pct)}%"></i></div>
        <div class="onda-st">${e.txt}</div>
        <div class="route-s">${o.rotasOk}/${o.rotas} rotas · ${o.ok}/${o.vivas} gaiolas</div>
        <div class="tags">${conc ? `<span class="tag" style="--c:#16a34a">${conc} auditoria concluída</span>` : ''}${o.naoAud ? `<span class="tag" style="--c:#2563eb">${o.naoAud} falta auditar</span>` : ''}${o.faltante ? `<span class="tag" style="--c:#dc2626">${o.faltante} faltante</span>` : ''}${o.aMais ? `<span class="tag" style="--c:#d97706">${o.aMais} a mais</span>` : ''}</div></button>`; }).join('');
    const titulo = cur ? cur.nome : 'Todas as ondas';
    const rows = lista.slice(0, MAXROWS).map(g => `<tr class="click" data-g="${esc(g.gaiola)}"><td><b>${esc(g.gaiola)}</b></td><td>${g.ciclo}</td><td>${g.onda ? 'Onda ' + g.onda : '–'}</td><td>${esc(g.doca) || '–'}</td><td>${g.bipados}/${g.esperados}</td><td>${g.extraN || '–'}</td><td>${g.missingN || '–'}</td><td>${stB(g)}</td><td>${esc(g.auditor) || '–'}</td><td>${g.audCon ? esc(g.ultima) : '–'}</td></tr>`).join('');
    const ok = vivas.filter(FIL.ok).length;
    return `<div class="card"><div class="row between wrap"><h3>Filtro de ondas</h3><button class="btn sm ${S.onda === 'todas' ? '' : 'ghost'}" data-onda="todas">Todas as ondas</button></div>
      <p class="mut">Clique em uma onda para ver quais gaiolas já foram 100% auditadas, quais ainda faltam e onde teve faltante ou a mais.</p></div>
      <div class="ondas">${cards}</div>
      <div class="grid g-kpi">${kpiCard(titulo + ' · % fechadas', pct(vivas.length ? ok / vivas.length * 100 : 0), cur ? ONDA_EST[cur.estado].cor : '#14213d', fmt(ok) + ' de ' + fmt(vivas.length) + ' gaiolas')}${kpiCard('Auditoria concluída', fmt(vivas.filter(FIL.concluida).length), STATUS.fechada.cor, 'com ou sem divergência')}${kpiCard('Falta auditar', fmt(vivas.filter(FIL.falta).length), STATUS.pendente.cor)}${kpiCard('Com faltante', fmt(vivas.filter(FIL.faltante).length), STATUS.faltante.cor)}${kpiCard('Com a mais', fmt(vivas.filter(FIL.a_mais).length), STATUS.a_mais.cor)}${kpiCard('100% auditadas', fmt(ok), STATUS.fechada.cor)}${kpiCard('Canceladas', fmt(gs.length - vivas.length), '#6b7280')}</div>
      <div class="card"><h3>${titulo} · gaiolas <span class="count">${lista.length}</span></h3>
      <div class="filters"><input id="busca-on" class="search" placeholder="Pesquisar rota, gaiola, doca ou auditor…" value="${esc(S.onBusca)}"></div>
      <div class="chips">${chips.map(([k, l]) => `<button class="chip ${S.ondaFiltro === k ? 'on' : ''}" data-ofil="${k}">${l} <b>${gs.filter(FIL[k]).length}</b></button>`).join('')}</div>
      <div class="tw"><table><thead><tr><th>Gaiola</th><th>Ciclo</th><th>Onda</th><th>Doca</th><th>Bipados/Esperados</th><th>A mais</th><th>Faltante</th><th>Situação</th><th>Auditor</th><th>Concluída em</th></tr></thead><tbody>${rows || '<tr><td colspan="10" class="mut">Nenhuma gaiola neste filtro.</td></tr>'}</tbody></table></div>
      ${lista.length > MAXROWS ? `<p class="mut">Mostrando ${MAXROWS} de ${fmt(lista.length)}.</p>` : ''}</div>`;
  }

  function vAduana() {
    const A = S.res.aduana, soma = k => A.reduce((s, a) => s + a[k], 0);
    const lista = A.filter(a => S.aduFiltro === 'todas' || a.diverg > 0);
    const divs = []; A.forEach(a => a.items.forEach(i => { if (i.tipo === 'a_mais' || i.tipo === 'faltante') divs.push(i); }));
    const tTxt = t => t === 'a_mais' ? '<span class="badge" style="--c:#d97706">A mais</span>' : '<span class="badge" style="--c:#dc2626">Faltante</span>';
    return `<div class="grid g-kpi3">${kpiCard('Pacotes na aduana', fmt(soma('total')), '#14213d')}${kpiCard('Corretos', fmt(soma('correto')), STATUS.fechada.cor)}${kpiCard('A mais / Faltante', fmt(soma('a_mais')) + ' / ' + fmt(soma('faltante')), STATUS.a_mais.cor)}</div>
      <div class="card"><div class="row between"><h3>Aduana por rota <span class="count">${lista.length}</span></h3>
        <div class="seg">${[['todas', 'Todas'], ['div', 'Com divergência']].map(([k, l]) => `<button class="${S.aduFiltro === k ? 'on' : ''}" data-adu="${k}">${l}</button>`).join('')}</div></div>
      <div class="tw"><table><thead><tr><th>Rota</th><th>Placa</th><th>Pacotes</th><th>Corretos</th><th>A mais</th><th>Faltante</th><th>Rep auditoria</th><th>Última auditoria</th></tr></thead><tbody>
      ${lista.slice(0, MAXROWS).map(a => `<tr><td><b>${esc(a.rota)}</b></td><td>${esc(a.placas.join(', ')) || '–'}</td><td>${a.total}</td><td>${a.correto}</td><td>${a.a_mais || '–'}</td><td>${a.faltante || '–'}</td><td>${esc(a.ops.join(', ')) || '–'}</td><td>${esc(a.data) || '–'}</td></tr>`).join('') || '<tr><td colspan="8" class="mut">Nenhuma rota neste filtro.</td></tr>'}</tbody></table></div></div>
      <div class="card"><h3>Divergências por ID na aduana <span class="count">${divs.length}</span></h3>
      <div class="tw"><table><thead><tr><th>ID</th><th>Estado</th><th>Rota</th><th>Placa</th><th>Rep auditoria</th></tr></thead><tbody>
      ${divs.slice(0, MAXROWS).map(i => `<tr><td><b>${esc(i.id)}</b></td><td>${tTxt(i.tipo)}</td><td>${esc(i.rota)}</td><td>${esc(i.placa) || '–'}</td><td>${esc(i.operador) || '–'}</td></tr>`).join('') || '<tr><td colspan="5" class="mut">Nenhuma divergência na aduana.</td></tr>'}</tbody></table></div></div>`;
  }

  function vRelatorio() {
    return `<div class="card center-card"><h3>Relatório em PDF</h3><p class="mut">O PDF reúne: meta e % de gaiolas fechadas, resultado por ciclo (AM/PM), rotas prioritárias por onda, gaiolas com faltante e a mais (com gaiola/rota corretas), gaiolas que faltam auditar e a conclusão da auditoria.</p>
      <button class="btn lg" data-act="pdf">Gerar PDF agora</button></div>`;
  }

  /* ---- detalhe da gaiola ---- */
  function abrirGaiola(nome) {
    const g = S.res.gaiolas.find(x => x.gaiola === nome); if (!g) return;
    const tipoTxt = t => ({ a_mais: 'A mais', nao_localizado: 'A mais (ID não localizado)', faltante: 'Faltante', corrigido: 'Corrigido (reauditado como correto)', regularizado: 'Regularizado (sistema confirma aqui)', regularizado_falt: 'Regularizado (sistema indica outra gaiola)' }[t]);
    $('#modal-body').innerHTML = `<div class="row between"><h3>${esc(g.gaiola)} ${badge(g.status)}</h3><button class="btn sm ghost" id="m-x">Fechar</button></div>
      <div class="facts"><div><span>Ciclo</span><b>${g.ciclo}</b></div><div><span>Rota</span><b>${esc(g.rota) || '–'}</b></div><div><span>Bipados/Esperados</span><b>${g.bipados}/${g.esperados}</b></div><div><span>Operador que bipou</span><b>${esc(g.opBipou.join(', ')) || '–'}</b></div><div><span>Operador que finalizou</span><b>${esc(g.opFinal.join(', ')) || '–'}</b></div><div><span>Rota correta p/ atrelar</span><b>${esc(g.rotasCorretas.join(', ')) || '–'}</b></div><div><span>Última auditoria</span><b>${esc(g.data) || '–'}</b></div><div><span>IDs pendentes (reauditar)</span><b>${g.pendN || 0}</b></div></div>
      <div class="tw"><table><thead><tr><th>ID</th><th>Resultado</th><th>Gaiola correta</th><th>Rota correta</th><th>Parada</th><th>Ponto</th><th>Localização</th><th>Detalhe</th></tr></thead><tbody>${g.items.map(i => `<tr><td><b>${esc(i.id)}</b></td><td>${tipoTxt(i.tipo)}</td><td>${esc(i.gaiolaCorreta) || '<span style="color:#d97706">não consta na separação</span>'}</td><td>${esc(i.rotaCorreta) || '<span style="color:#d97706">não consta na separação</span>'}</td><td>${esc(i.parada) || '–'}</td><td>${esc(i.ponto) || '–'}</td><td>${esc(i.local) || '–'}</td><td>${esc(i.detalhe) || '–'}</td></tr>`).join('') || '<tr><td colspan="8" class="mut">Sem divergências de ID nesta gaiola.</td></tr>'}</tbody></table></div>`;
    $('#modal').classList.add('show'); $('#m-x').onclick = fecharModal;
  }

  /* ---- gráficos ---- */
  function desenharGraficos() {
    if (!root.Chart || !$('#ch-status')) return;
    Object.values(charts).forEach(c => c.destroy()); charts = {};
    const ks = Object.keys(STATUS), cnt = S.res.kpi.cnt;
    charts.status = new Chart($('#ch-status'), { type: 'doughnut', data: { labels: ks.map(k => STATUS[k].label), datasets: [{ data: ks.map(k => cnt[k]), backgroundColor: ks.map(k => STATUS[k].cor), borderWidth: 2, borderColor: '#fff' }] }, options: { maintainAspectRatio: false, cutout: '62%', plugins: { legend: { position: 'right', labels: { boxWidth: 12 } } } } });
    const cs = CICLOS.filter(c => S.res.ciclos[c].total);
    charts.ciclo = new Chart($('#ch-ciclo'), { type: 'bar', data: { labels: cs, datasets: ks.map(k => ({ label: STATUS[k].label, data: cs.map(c => S.res.ciclos[c][k]), backgroundColor: STATUS[k].cor, borderRadius: 4 })) }, options: { maintainAspectRatio: false, scales: { x: { stacked: true }, y: { stacked: true, beginAtZero: true, ticks: { precision: 0 } } }, plugins: { legend: { position: 'bottom', labels: { boxWidth: 10 } } } } });
  }

  /* ---- render geral ---- */
  const VIEWS = { dashboard: vDashboard, gaiolas: vGaiolas, auditoria: vAuditoria, conclusao: vConclusao, prioridade: vPrioridade, pesquisa: vPesquisa, ondas: vOndas, aduana: vAduana, relatorio: vRelatorio };
  function render() {
    $$('.tab').forEach(t => t.classList.toggle('on', t.dataset.tab === S.tab));
    const temDados = S.res && S.res.gaiolas.length;
    if (typeof VIEWS[S.tab] !== 'function') S.tab = 'dashboard'; // aba desconhecida: volta ao Dashboard
    const mostra = temDados || ((S.tab === 'prioridade' || S.tab === 'pesquisa') && S.res && S.res.rotas.length) || (S.tab === 'aduana' && S.res && S.res.aduana.length);
    let html;
    try { html = mostra ? VIEWS[S.tab]() : vazio(); }
    catch (e) { html = `<div class="card"><h3>Erro ao montar a aba "${esc(S.tab)}"</h3><p class="mut">${esc(e.message)}</p><p class="mut">Se o erro persistir, limpe os dados salvos e carregue as planilhas de novo.</p><button class="btn" id="err-clear">Limpar dados salvos e recarregar</button></div>`; }
    $('#view').innerHTML = html;
    const ec = $('#err-clear'); if (ec) ec.onclick = () => { DB.set('estado', { raw: {}, map: {} }).then(() => location.reload(), () => location.reload()); };
    $('#updated').textContent = S.updated ? 'Atualizado ' + S.updated.toLocaleTimeString('pt-BR', { hour: '2-digit', minute: '2-digit' }) : 'Sem dados';
    if (temDados) { const k = S.res.kpi; const el = $('#top-pct'); el.textContent = pct(k.pct); el.className = 'top-pct ' + (k.pct >= 100 ? 'g' : k.pct >= 80 ? 'y' : 'r'); }
    ligar(); if (S.tab === 'dashboard' && temDados) desenharGraficos();
  }
  function ligar() {
    $$('[data-tab]').forEach(b => b.onclick = () => { S.tab = b.dataset.tab; render(); window.scrollTo(0, 0); });
    $$('[data-ciclo]').forEach(b => b.onclick = () => { S.ciclo = b.dataset.ciclo; render(); });
    $$('[data-filtro]').forEach(b => b.onclick = () => { S.filtro = b.dataset.filtro; render(); });
    $$('[data-div]').forEach(b => b.onclick = () => { S.divTipo = b.dataset.div; render(); });
    $$('[data-acf]').forEach(b => b.onclick = () => { S.acFiltro = b.dataset.acf; render(); });
    const bac = $('#busca-ac'); if (bac) bac.oninput = e => { S.acBusca = e.target.value; const pos = e.target.selectionStart; render(); const n = $('#busca-ac'); n.focus(); n.setSelectionRange(pos, pos); };
    $$('[data-rt]').forEach(b => b.onclick = () => { S.rtSel = b.dataset.rt; S.rtBusca = b.dataset.rt; render(); });
    const brt = $('#busca-rt'); if (brt) brt.oninput = e => { S.rtBusca = e.target.value; S.rtSel = ''; const pos = e.target.selectionStart; render(); const n = $('#busca-rt'); n.focus(); n.setSelectionRange(pos, pos); };
    const bon = $('#busca-on'); if (bon) bon.oninput = e => { S.onBusca = e.target.value; const pos = e.target.selectionStart; render(); const n = $('#busca-on'); n.focus(); n.setSelectionRange(pos, pos); };
    const bpr = $('#busca-pr'); if (bpr) bpr.oninput = e => { S.prBusca = e.target.value; const pos = e.target.selectionStart; render(); const n = $('#busca-pr'); n.focus(); n.setSelectionRange(pos, pos); };
    $$('[data-onda]').forEach(b => b.onclick = () => { S.onda = b.dataset.onda; render(); });
    $$('[data-ofil]').forEach(b => b.onclick = () => { S.ondaFiltro = b.dataset.ofil; render(); });
    $$('[data-aj]').forEach(b => b.onclick = () => { S.ajFiltro = b.dataset.aj; render(); });
    $$('[data-adu]').forEach(b => b.onclick = () => { S.aduFiltro = b.dataset.adu; render(); });
    $$('[data-g]').forEach(r => r.onclick = () => abrirGaiola(r.dataset.g));
    $$('#view [data-up]').forEach(i => i.onchange = e => { carregar(i.dataset.up, e.target.files[0]); e.target.value = ''; });
    $$('[data-act]').forEach(b => b.onclick = () => { const a = b.dataset.act; if (a === 'menu') abrirDrawer(true); if (a === 'demo') { const d = buildDemo(); S.raw = d.raw; S.map = d.map; recalc(); } if (a === 'pdf') gerarPDF(); });
    const bu = $('#busca'); if (bu) bu.oninput = e => { S.busca = e.target.value; const pos = e.target.selectionStart; render(); const n = $('#busca'); n.focus(); n.setSelectionRange(pos, pos); };
  }

  /* =====================================================================
     RELATÓRIO PDF
     ===================================================================== */
  function gerarPDF() {
    if (!S.res || !S.res.gaiolas.length) { toast('Carregue os dados antes de gerar o PDF', 'warn'); return; }
    if (!root.jspdf) { toast('Biblioteca de PDF não carregou (verifique a internet).', 'err'); return; }
    const doc = new root.jspdf.jsPDF({ unit: 'mm', format: 'a4' }), W = 210;
    const { kpi, ciclos, gaiolas, rotas } = S.res, c = kpi.cnt;
    const titulo = (t, y) => { doc.setFontSize(13); doc.setTextColor(20, 33, 61); doc.setFont(undefined, 'bold'); doc.text(t, 14, y); doc.setFont(undefined, 'normal'); return y + 3; };
    const head = { fillColor: [20, 33, 61], textColor: 255 };
    doc.setFillColor(20, 33, 61); doc.rect(0, 0, W, 28, 'F');
    doc.setTextColor(255); doc.setFontSize(18); doc.setFont(undefined, 'bold'); doc.text('Painel operacional · RJ15', 14, 13);
    doc.setFontSize(10); doc.setFont(undefined, 'normal'); doc.text('Relatório de inventário e auditoria de gaiolas · ' + new Date().toLocaleString('pt-BR'), 14, 21);
    const cor = kpi.pct >= 100 ? [22, 163, 74] : kpi.pct >= 80 ? [217, 119, 6] : [220, 38, 38];
    doc.setTextColor(...cor); doc.setFontSize(34); doc.setFont(undefined, 'bold'); doc.text(pct(kpi.pct), 14, 46);
    doc.setFontSize(10); doc.setTextColor(90); doc.setFont(undefined, 'normal');
    doc.text(`Gaiolas fechadas sem erro (meta ${kpi.meta}%): ${kpi.ok} de ${kpi.vivas}  ·  canceladas fora da conta: ${c.cancelado}`, 14, 53);
    let y = 60;
    doc.autoTable({ startY: y, head: [['Total', 'Fechadas 100%', 'Ajustadas', 'Com a mais', 'Com faltante', 'Falta auditar', 'Canceladas']], body: [[kpi.total, c.fechada, c.ajustada, c.a_mais, c.faltante, c.pendente + c.aberta + c.em_auditoria, c.cancelado]], headStyles: head, styles: { halign: 'center' }, margin: { left: 14, right: 14 } });
    y = doc.lastAutoTable.finalY + 10; y = titulo('Resultado por ciclo', y);
    doc.autoTable({ startY: y, head: [['Ciclo', 'Gaiolas', 'Fechadas', 'Ajustadas', 'A mais', 'Faltante', 'Falta auditar', 'Canceladas', '% fechadas']], body: CICLOS.filter(k => ciclos[k].total).map(k => [k, ciclos[k].total, ciclos[k].fechada, ciclos[k].ajustada, ciclos[k].a_mais, ciclos[k].faltante, ciclos[k].pendente + ciclos[k].aberta + ciclos[k].em_auditoria, ciclos[k].cancelado, pct(ciclos[k].pct)]), headStyles: head, margin: { left: 14, right: 14 } });
    y = doc.lastAutoTable.finalY + 10;
    if (charts.status) { try { doc.addImage(charts.status.toBase64Image(), 'PNG', 14, y, 90, 55); } catch (e) { } }
    if (charts.ciclo) { try { doc.addImage(charts.ciclo.toBase64Image(), 'PNG', 108, y, 88, 55); } catch (e) { } }

    doc.addPage(); y = titulo('Resultado por onda', 18);
    doc.autoTable({ startY: y, head: [['Onda', 'Situação', '% fechadas', 'Rotas OK/Total', 'Gaiolas OK/Total', 'Falta auditar', 'Faltante', 'A mais']], body: S.res.ondasResumo.map(o => [o.nome, ONDA_EST[o.estado].txt, pct(o.pct), o.rotasOk + '/' + o.rotas, o.ok + '/' + o.vivas, o.naoAud, o.faltante, o.aMais]), headStyles: head, margin: { left: 14, right: 14 }, styles: { fontSize: 8.5 },
      didParseCell: d => { if (d.section === 'body' && d.column.index === 1) { const o = S.res.ondasResumo[d.row.index]; const c = o && ONDA_EST[o.estado].cor; d.cell.styles.textColor = c === '#16a34a' ? [22, 163, 74] : c === '#d97706' ? [217, 119, 6] : c === '#dc2626' ? [220, 38, 38] : [107, 114, 128]; d.cell.styles.fontStyle = 'bold'; } } });
    y = doc.lastAutoTable.finalY + 10; y = titulo('Prioridade por rota e onda (rotas com pendência primeiro)', y);
    doc.autoTable({ startY: y, head: [['Prior.', 'Rota', 'Onda', 'Doca', 'Transportadora', 'Gaiolas OK/Total', 'Faltante', 'A mais', 'Falta auditar', 'Situação']], body: rotas.map(r => [r.prioridade || '–', r.rota, r.onda ? 'Onda ' + r.onda : 'Sem onda', (r.info && r.info.doca) || '–', (r.info && r.info.transp) || '–', r.ok + '/' + r.total, r.faltante, r.a_mais, r.nao_auditadas, r.ring === 'red' ? 'PENDENTE' : r.ring === 'green' ? 'Tudo certo' : 'Sem gaiolas']), headStyles: head, margin: { left: 14, right: 14 }, styles: { fontSize: 8.5 },
      didParseCell: d => { if (d.section === 'body' && d.column.index === 9) { const t = d.cell.raw; d.cell.styles.textColor = t === 'PENDENTE' ? [220, 38, 38] : t === 'Tudo certo' ? [22, 163, 74] : [107, 114, 128]; d.cell.styles.fontStyle = 'bold'; } } });

    const divs = []; gaiolas.forEach(g => g.items.forEach(i => { if (i.tipo === 'a_mais' || i.tipo === 'nao_localizado' || i.tipo === 'faltante') divs.push([i.id, i.tipo === 'faltante' ? 'Faltante' : 'A mais', i.gaiolaAtual, g.rota, i.gaiolaCorreta || 'não consta', i.rotaCorreta || '–', i.operador || '–']); }));
    doc.addPage(); y = titulo('Divergências por ID (a mais e faltante)', 18);
    doc.autoTable({ startY: y, head: [['ID', 'Tipo', 'Gaiola atual', 'Rota', 'Gaiola correta', 'Rota correta', 'Operador']], body: divs.length ? divs : [['Nenhuma divergência', '', '', '', '', '', '']], headStyles: head, margin: { left: 14, right: 14 }, styles: { fontSize: 8 } });

    const falta = gaiolas.filter(g => PENDENTES.includes(g.status));
    y = doc.lastAutoTable.finalY + 10; if (y > 250) { doc.addPage(); y = 18; }
    y = titulo('Gaiolas que faltam auditar', y);
    doc.autoTable({ startY: y, head: [['Gaiola', 'Ciclo', 'Rota', 'Pacotes', 'Situação']], body: falta.length ? falta.map(g => [g.gaiola, g.ciclo, g.rota, g.esperados, STATUS[g.status].label]) : [['Todas auditadas', '', '', '', '']], headStyles: head, margin: { left: 14, right: 14 }, styles: { fontSize: 8.5 } });

    if (S.res.aduana.length) {
      doc.addPage(); y = titulo('Aduana por rota', 18);
      doc.autoTable({ startY: y, head: [['Rota', 'Placa', 'Pacotes', 'Corretos', 'A mais', 'Faltante', 'Rep auditoria']], body: S.res.aduana.map(a => [a.rota, a.placas.join(', ') || '–', a.total, a.correto, a.a_mais, a.faltante, a.ops.join(', ') || '–']), headStyles: head, margin: { left: 14, right: 14 }, styles: { fontSize: 8.5 } });
    }
    const fin = gaiolas.filter(g => g.status === 'fechada' || g.status === 'ajustada');
    doc.addPage(); y = titulo('Conclusão da auditoria: gaiolas fechadas e ajustadas', 18);
    doc.autoTable({ startY: y, head: [['Gaiola', 'Ciclo', 'Rota', 'Situação', 'Operador que finalizou']], body: fin.length ? fin.map(g => [g.gaiola, g.ciclo, g.rota, STATUS[g.status].label, g.opFinal.join(', ') || '–']) : [['Nenhuma ainda', '', '', '', '']], headStyles: head, margin: { left: 14, right: 14 }, styles: { fontSize: 8.5 } });

    const n = doc.getNumberOfPages();
    for (let i = 1; i <= n; i++) { doc.setPage(i); doc.setFontSize(8); doc.setTextColor(140); doc.text('Painel operacional RJ15 · página ' + i + ' de ' + n, 14, 290); }
    doc.save('Painel-operacional-RJ15-' + new Date().toISOString().slice(0, 10) + '.pdf');
    toast('PDF gerado', 'ok');
  }

  /* ---- inicialização ---- */
  async function init() {
    $('#burger').onclick = () => abrirDrawer(true);
    $('#drawer-x').onclick = () => abrirDrawer(false);
    $('#scrim').onclick = () => abrirDrawer(false);
    $('#modal').onclick = e => { if (e.target.id === 'modal') fecharModal(); };
    document.addEventListener('keydown', e => { if (e.key === 'Escape') { abrirDrawer(false); fecharModal(); } });
    $('#btn-pdf').onclick = gerarPDF;
    $('#btn-limpar').onclick = () => { if (confirm('Limpar todos os dados carregados?')) { S.raw = {}; S.map = {}; S.res = null; S.updated = null; render(); renderDrawer(); salvar(); abrirDrawer(false); } };
    try { const e = await DB.get('estado'); if (e && e.raw) { S.raw = e.raw; S.map = e.map; delete S.raw.base; delete S.map.base; S.updated = e.updated ? new Date(e.updated) : null; S.res = compute(S.raw, S.map); } } catch (err) { }
    render(); renderDrawer();
  }
  if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', init); else init();
})(typeof window !== 'undefined' ? window : globalThis);
