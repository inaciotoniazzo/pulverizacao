/**
 * Drone · Safra: código da planilha "DRONE - Safra 26/27" (Extensões → Apps Script → Código.gs).
 * Implante como App da Web: Executar como "Eu", Quem pode acessar "Qualquer pessoa".
 *
 * O app chama o endereço /exec com ?k=CHAVE. As chaves ficam na aba ACESSO:
 *   A Nome · B Chave · C "completo" ou "consulta".
 *   completo: vê e lança tudo.  consulta: só vê hectares, fungicidas e o que falta pagar ao Leandro (sem nenhum outro valor).
 *
 * Estrutura usada (não muda nada na planilha):
 *   CONFIG A2:D (Safra · Aba · Layout · Atual) e F2:G3 (salário do Leandro, começo)
 *   Abas de safra a partir da linha 27. Layout "safra": A–E aplicação, F fórmula, G tipo, H código,
 *     I–M custos fixos + N código, O–U custos variáveis + V código. Layout "safrinha": só leitura.
 *   COMISSOES A–D · RECEBIDOS A–D · TALHOES A–E · LISTAS C · REGISTRO A–I
 * Toda gravação escreve uma linha na aba REGISTRO.
 * Backup: rode uma vez a função instalarBackup para copiar a planilha toda noite para a pasta "Backups DRONE".
 */
const PRIMEIRA = 27, ULTIMA = 1001;
const LAY = {
  safra: { tipo: 7, ac: 8, f: 9, fc: 14, v: 15, vc: 22, w: true },
  safrinha: { tipo: 0, ac: 0, f: 8, fc: 0, v: 14, vc: 0, w: false }
};
const RESP = { 'Eu (IT)': 'IT', 'AT': 'AT', 'Pai (RT)': 'RT', 'IT': 'IT', 'RT': 'RT' };

/* ---------------- entrada ---------------- */
function doGet(e) {
  return executar(() => {
    const a = acesso(e);
    return Object.assign({ ok: true }, dados(a));
  });
}

function doPost(e) {
  return executar(() => {
    const a = acesso(e);
    if (a.papel !== 'completo') throw new Error('Este acesso é só para consulta.');
    const corpo = JSON.parse((e.postData && e.postData.contents) || '{}');
    const res = (corpo.ops || []).map(op => fazer(op, a.nome || 'não informado'));
    return { ok: true, res: res };
  });
}

function executar(fn) {
  const trava = LockService.getScriptLock();
  trava.waitLock(30000);
  try {
    return saida(fn());
  } catch (err) {
    return saida({ ok: false, erro: String((err && err.message) || err) });
  } finally {
    trava.releaseLock();
  }
}
function saida(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

/* ---------------- acesso ---------------- */
function acesso(e) {
  const sh = ss().getSheetByName('ACESSO');
  const linhas = sh ? sh.getRange(2, 1, 30, 3).getValues().filter(l => String(l[1]).trim()) : [];
  const k = String((e && e.parameter && e.parameter.k) || '').trim();
  const l = k && linhas.find(x => String(x[1]).trim() === k);
  if (!l) throw new Error('Acesso negado: use o link com a sua chave.');
  return { papel: /consulta/i.test(String(l[2])) ? 'consulta' : 'completo', nome: String(l[0]).trim() };
}

/* ---------------- ajudantes ---------------- */
function ss() { return SpreadsheetApp.getActive(); }
function aba(nome) {
  const sh = ss().getSheetByName(nome);
  if (!sh) throw new Error('Aba não encontrada: ' + nome);
  return sh;
}
function fuso() { return ss().getSpreadsheetTimeZone(); }
const vazio = l => l.every(x => x === '' || x === null);
function cortar(rows) { let n = rows.length; while (n && vazio(rows[n - 1])) n--; return rows.slice(0, n); }
function ler(nome, a1) { const sh = ss().getSheetByName(nome); return sh ? cortar(sh.getRange(a1).getDisplayValues()) : []; }
function serial(iso) {
  const p = String(iso).split('-').map(Number);
  return Math.round((Date.UTC(p[0], p[1] - 1, p[2]) - Date.UTC(1899, 11, 30)) / 864e5);
}
const br = iso => String(iso).split('-').reverse().join('/');
const n2 = v => Number(String(v).replace(',', '.'));
const tnum = t => /^\d+$/.test(String(t)) ? Number(t) : String(t);
const brl = n => (n < 0 ? '−' : '') + 'R$ ' + Math.abs(n).toFixed(2).replace('.', ',').replace(/\B(?=(\d{3})+(?!\d))/g, '.');
const agora = () => Utilities.formatDate(new Date(), fuso(), 'dd/MM/yyyy HH:mm:ss');

function safras() {
  const cf = ler('CONFIG', 'A2:D20');
  let m = cf.filter(r => r[0] && r[1]).map(r => ({ nome: r[0], aba: r[1], layout: String(r[2] || 'safra').toLowerCase(), atual: /^sim/i.test(r[3] || '') }));
  if (!m.length) m = [{ nome: 'Safrinha 2026', aba: 'SAFRINHA 2026', layout: 'safrinha', atual: false }, { nome: 'Safra 26/27', aba: 'SAFRA 26-27', layout: 'safra', atual: true }];
  return m;
}
function atual() {
  const m = safras(), s = m.find(x => x.atual) || m[m.length - 1];
  if (!(LAY[s.layout] || LAY.safra).w) throw new Error('A safra atual (' + s.nome + ') não aceita lançamentos pelo app.');
  return s;
}
/* primeira linha vazia na coluna, a partir de "de" */
function livre(sh, col, de, ate) {
  const v = sh.getRange(de, col, ate - de + 1, 1).getValues();
  for (let i = 0; i < v.length; i++) if (v[i][0] === '' || v[i][0] === null) return de + i;
  throw new Error('Sem linhas livres na aba ' + sh.getName());
}
function grava(sh, row, col, valores) { sh.getRange(row, col, 1, valores.length).setValues([valores]); }
function limpa(sh, row, col, n) { sh.getRange(row, col, 1, n).clearContent(); }
function registra(quem, safra, tab, acao, linha, antes, depois, codigo, quando) {
  const sh = aba('REGISTRO');
  grava(sh, sh.getLastRow() + 1, 1, [quando || agora(), quem, safra, tab, acao, String(linha), antes || '', depois || '', codigo || '']);
}
/* Hora em que a pessoa tocou em Salvar no celular (vale também para o que ficou guardado sem internet). */
function horaDoCelular(op) {
  const n = Number(op && op.quando), agoraMs = Date.now();
  if (!isFinite(n) || n > agoraMs + 5 * 60000 || n < agoraMs - 60 * 864e5) return '';
  return Utilities.formatDate(new Date(n), fuso(), 'dd/MM/yyyy HH:mm:ss');
}
/* Código do lançamento → [data e hora em que foi lançado, quem lançou], tirado da aba REGISTRO. */
function lancados(soAplicacoes) {
  const sh = ss().getSheetByName('REGISTRO'), n = sh ? sh.getLastRow() - 1 : 0, r = {};
  if (n < 1) return r;
  sh.getRange(2, 1, n, 9).getDisplayValues().forEach(l => {
    const c = String(l[8] || '').trim();
    if (!c || l[4] !== 'incluiu' || r[c] || (soAplicacoes && !/^ap/.test(c))) return;
    r[c] = [l[0], l[1]];
  });
  return r;
}

/* ---------------- leitura ---------------- */
function dados(a) {
  const metas = safras();
  const seasons = metas.map(m => {
    const sh = ss().getSheetByName(m.aba);
    return { rows: sh ? cortar(sh.getRange('A27:V' + ULTIMA).getDisplayValues()) : [], p: sh ? sh.getRange('D2:S2').getDisplayValues()[0] : [] };
  });
  const r = {
    papel: a.papel, nome: a.nome,
    cf: ler('CONFIG', 'A2:G20'), tl: ler('TALHOES', 'A2:E300'), rc: ler('RECEBIDOS', 'A2:D500'),
    cm: ler('COMISSOES', 'A2:D1000'), ls: ler('LISTAS', 'C2:C60'), seasons: seasons
  };
  if (a.papel === 'consulta') consulta(r, metas);
  r.lg = lancados(a.papel === 'consulta');
  return r;
}
/* Acesso de consulta: tira tudo que é valor em R$, menos o que é do próprio Leandro (comissão e salário). */
function consulta(r, metas) {
  r.rc = [];
  r.seasons.forEach((s, i) => {
    const L = LAY[metas[i].layout] || LAY.safra, f = L.f - 1, v = L.v - 1;
    s.p = s.p.map((x, j) => j === 15 ? x : '');  // só a comissão por ha (S2)
    s.rows = cortar(s.rows.map(row => {
      const o = row.slice();
      o[5] = '';                                   // valor da aplicação
      // custos fixos: só ficam as linhas de salário do Leandro (data e descrição), para contar os salários já pagos
      const sal = /sal[aá]rio/i.test(o[f + 2]) && /leandro/i.test(o[f + 2]);
      for (let j = f; j < f + 6; j++) if (!sal || j !== f && j !== f + 2) o[j] = '';
      if (sal) { o[f + 3] = 'IT'; o[f + 4] = 'Sim'; }
      for (let j = v; j < v + 8; j++) o[j] = '';
      return o;
    }));
  });
}

/* ---------------- ordem por data ----------------
   Cada bloco (aplicações, custos fixos, custos variáveis, RECEBIDOS, COMISSOES) fica em ordem de data.
   Só os valores mudam de linha; a fórmula da coluna F fica onde está. Mesma data: mantém a ordem em que foi lançado. */
function chaveData(v) {
  if (v instanceof Date) return v.getTime() / 864e5 + 25569;
  if (typeof v === 'number') return v;
  const m = String(v || '').match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
  return m ? serial(m[3] + '-' + m[2] + '-' + m[1]) : 1e9;
}
function ordenaBloco(sh, de, ate, partes) {
  const n = Math.max(0, Math.min(ate, sh.getLastRow()) - de + 1);
  if (n < 2) return;
  const dados = partes.map(([c, w]) => sh.getRange(de, c, n, w).getValues());
  let linhas = dados[0].map((_, i) => ({ i, v: partes.map((_, k) => dados[k][i]) }));
  const cheia = l => l.v[0].some(x => x !== '' && x !== null);
  const usadas = linhas.filter(cheia), ord = usadas.slice().sort((a, b) => chaveData(a.v[0][0]) - chaveData(b.v[0][0]) || a.i - b.i);
  const final = ord.concat(linhas.filter(l => !cheia(l)));
  if (final.every((l, i) => l.i === i)) return;
  partes.forEach(([c, w], k) => sh.getRange(de, c, n, w).setValues(final.map(l => l.v[k])));
}
function ordena(sh) {
  ordenaBloco(sh, PRIMEIRA, ULTIMA, [[1, 5], [7, 2]]);
  ordenaBloco(sh, PRIMEIRA, ULTIMA, [[9, 6]]);
  ordenaBloco(sh, PRIMEIRA, ULTIMA, [[15, 8]]);
}
function ordenaGeral() {
  [['RECEBIDOS', 500], ['COMISSOES', 1000]].forEach(([n, ate]) => { const sh = ss().getSheetByName(n); if (sh) ordenaBloco(sh, 2, ate, [[1, 4]]); });
}
/* Para arrumar tudo de uma vez pela planilha: escolha "ordenarTudo" no topo e clique em Executar. */
function ordenarTudo() {
  safras().forEach(m => { const sh = ss().getSheetByName(m.aba); if (sh && (LAY[m.layout] || LAY.safra).w) ordena(sh); });
  ordenaGeral();
}

/* ---------------- gravação ---------------- */
function fazer(op, quem) {
  switch (op.op) {
    case 'novo': return novo(op, quem);
    case 'desfazer': return desfazer(op, quem);
    case 'editar': return editar(op, quem);
    case 'apagar': return apagar(op, quem);
    case 'talhao': return talhao(op, quem);
    case 'talhaoDel': return talhaoDel(op, quem);
    case 'tipo': return tipo(op, quem);
    case 'novaSafra': return novaSafra(op, quem);
  }
  throw new Error('Operação desconhecida: ' + op.op);
}

/* Onde um código já está gravado (para não lançar duas vezes e para desfazer). */
function achaCodigo(id) {
  const out = [];
  if (!id) return out;
  safras().forEach(m => {
    const L = LAY[m.layout] || LAY.safra, sh = ss().getSheetByName(m.aba);
    if (!L.w || !sh) return;
    [['ap', L.ac], ['fx', L.fc], ['vr', L.vc]].forEach(([t, c]) => {
      sh.getRange(PRIMEIRA, c, ULTIMA - PRIMEIRA + 1, 1).getValues().forEach((x, i) => { if (String(x[0]) === id) out.push({ m, sh, t, row: PRIMEIRA + i }); });
    });
  });
  [['RECEBIDOS', 'rec'], ['COMISSOES', 'com']].forEach(([n, t]) => {
    const sh = ss().getSheetByName(n);
    if (!sh || sh.getLastRow() < 2) return;
    sh.getRange(2, 4, sh.getLastRow() - 1, 1).getValues().forEach((x, i) => { if (String(x[0]) === id) out.push({ sh, t, row: 2 + i }); });
  });
  return out;
}

/* Nome do talhão como está na lista da aba LISTAS (coluna A), para a planilha não marcar "fora da lista".
   Procura pelo nome e pelos "outros nomes" do cadastro em TALHOES. Se não achar, grava como veio. */
function nomeDaLista(nome, faz) {
  nome = String(nome || '').trim();
  const lista = ler('LISTAS', 'A2:A100').map(x => String(x[0] || '').trim()).filter(Boolean);
  const igual = c => lista.find(x => nrm(x) === nrm(c));
  if (igual(nome)) return igual(nome);
  const t = ler('TALHOES', 'A2:E300').find(x => nrm(x[0]) === nrm(nome) && (!faz || !x[1] || nrm(x[1]) === nrm(faz)));
  if (t) for (const c of [t[0]].concat(String(t[4] || '').split(';'))) { const k = igual(String(c).replace(/\*/g, '').trim()); if (k) return k; }
  return nome;
}
function descAp(v, dd) { return `Data ${dd} · Fazenda ${v.faz} · Talhão ${v.tal} · Hectares ${v.ha} · Aplicador ${v.quem} · Aplicação ${v.tipo}`; }

function novo(op, quem) {
  const v = op.v || {}, id = String(op.id || ''), k = op.k;
  if (!id) throw new Error('Lançamento sem código.');
  if (achaCodigo(id).length) return { id: id, repetido: true };
  const S = atual(), sh = aba(S.aba), d = serial(v.data), dd = br(v.data), val = n2(v.val);
  let g = { safra: S.nome };
  if (k === 'ap') {
    const r = livre(sh, 1, PRIMEIRA, ULTIMA);
    grava(sh, r, 1, [d, v.faz, tnum(nomeDaLista(v.tal, v.faz)), n2(v.ha), v.quem]);
    grava(sh, r, 7, [v.tipo, id]);
    const fc = sh.getRange(r, 6);
    if (!fc.getFormula()) fc.setFormula('=IF(D' + r + '="","",D' + r + '*$D$2)');
    g = { safra: S.nome, tab: 'Aplicações', linha: r, desc: descAp(v, dd) };
  } else if (k === 'gasto') {
    const resp = RESP[v.resp] || 'IT', pago = resp === 'IT' ? 'Sim' : (v.pago || 'Não');
    if (v.cat === 'Outro') {
      const r = livre(sh, 9, PRIMEIRA, ULTIMA);
      grava(sh, r, 9, [d, val, v.mot, resp, pago, id]);
      g = { safra: S.nome, tab: 'Custos fixos', linha: r };
    } else {
      const r = livre(sh, 15, PRIMEIRA, ULTIMA);
      grava(sh, r, 15, [d, val, v.mot, v.cat, v.q || '', resp, pago, id]);
      g = { safra: S.nome, tab: 'Custos variáveis', linha: r };
    }
    g.desc = `Data ${dd} · Valor ${brl(val)} · ${v.mot} · ${v.cat}${v.q ? ' · ' + v.q : ''} · Responsável ${resp} · Pago ${pago}`;
  } else if (k === 'rec') {
    const rs = aba('RECEBIDOS'), r = livre(rs, 1, 2, 500);
    grava(rs, r, 1, [d, val, v.mot || '', id]);
    g = { safra: 'Geral', tab: 'Recebido do AT', linha: r, desc: `Data ${dd} · Valor ${brl(val)}${v.mot ? ' · ' + v.mot : ''}` };
  } else if (k === 'lea') {
    const com = v.ltipo === 'Comissão';
    if (com) { const cs = aba('COMISSOES'), rc = livre(cs, 1, 2, 1000); grava(cs, rc, 1, [d, val, S.nome, id]); }
    const r = livre(sh, 9, PRIMEIRA, ULTIMA);
    grava(sh, r, 9, [d, val, com ? 'Comissão leandro' : 'salário leandro', 'IT', 'Sim', id]);
    g = { safra: S.nome, tab: 'Pagamento Leandro', linha: r, desc: `Data ${dd} · ${v.ltipo} · Valor ${brl(val)}` };
  } else throw new Error('Tipo de lançamento desconhecido.');
  ordena(sh); ordenaGeral();
  const fim = achaCodigo(id).filter(x => x.t !== 'com')[0];
  if (fim) g.linha = fim.row;
  registra(quem, g.safra, g.tab, 'incluiu', g.linha, '', g.desc, id, horaDoCelular(op));
  return { id: id, linha: g.linha };
}

const FAIXA = { ap: [[1, 5], [7, 2]], fx: [[9, 6]], vr: [[15, 8]], rec: [[1, 4]], com: [[1, 4]] };
function desfazer(op, quem) {
  const onde = achaCodigo(String(op.id || ''));
  if (!onde.length) return { nada: true };
  const antes = textoDe(onde[0]);
  onde.forEach(o => FAIXA[o.t].forEach(([c, n]) => limpa(o.sh, o.row, c, n)));
  onde.forEach(o => { if (o.m) ordena(o.sh); }); ordenaGeral();
  registra(quem, onde[0].m ? onde[0].m.nome : 'Geral', 'Desfazer', 'desfez', onde[0].row, antes, '', op.id);
  return { ok: true };
}
function textoDe(o) {
  const cols = FAIXA[o.t].reduce((a, [c, n]) => a.concat(o.sh.getRange(o.row, c, 1, n).getDisplayValues()[0]), []);
  return cols.filter(x => x !== '').join(' · ');
}

/* Confere que a linha ainda é a mesma que o app mostrou (código ou data). */
function linhaDe(ref) {
  if (ref.code) {
    const a = achaCodigo(String(ref.code)).find(x => x.t === ref.t && (ref.t === 'rec' || x.m.aba === ref.aba));
    if (a) ref = Object.assign({}, ref, { row: a.row });
  }
  if (ref.t === 'rec') {
    const sh = aba('RECEBIDOS');
    return { sh, t: 'rec', row: ref.row, safra: 'Geral', code: String(sh.getRange(ref.row, 4).getValue() || ''), data: sh.getRange(ref.row, 1).getDisplayValue() };
  }
  const m = safras().find(x => x.aba === ref.aba);
  if (!m) throw new Error('Safra não encontrada: ' + ref.aba);
  const L = LAY[m.layout] || LAY.safra;
  if (!L.w) throw new Error('Esta safra é só consulta: corrija direto na planilha.');
  const sh = aba(m.aba), c0 = ref.t === 'ap' ? 1 : ref.t === 'fx' ? 9 : 15, cc = ref.t === 'ap' ? 8 : ref.t === 'fx' ? 14 : 22;
  return { sh, m, t: ref.t, row: ref.row, safra: m.nome, code: String(sh.getRange(ref.row, cc).getValue() || ''), data: sh.getRange(ref.row, c0).getDisplayValue() };
}
function confere(o, ref) {
  if (ref.code ? o.code !== String(ref.code) : o.data !== String(ref.data || ''))
    throw new Error('Esse lançamento mudou na planilha. Toque em Atualizar e tente de novo.');
}
const TAB = { ap: 'Aplicações', fx: 'Custos fixos', vr: 'Custos variáveis', rec: 'Recebido do AT' };

function editar(op, quem) {
  const ref = op.ref, o = linhaDe(ref);
  confere(o, ref);
  const v = op.v, k = op.k, d = serial(v.data), dd = br(v.data), val = n2(v.val), code = o.code || ref.t + Date.now().toString(36);
  const antes = textoDe(o), sh = o.sh, r = o.row;
  let depois;
  if (k === 'ap') {
    grava(sh, r, 1, [d, v.faz, tnum(nomeDaLista(v.tal, v.faz)), n2(v.ha), v.quem]);
    grava(sh, r, 7, [v.tipo, code]);
    depois = descAp(v, dd);
  } else if (k === 'rec') {
    grava(sh, r, 1, [d, val, v.mot || '', code]);
    depois = `Data ${dd} · Valor ${brl(val)}${v.mot ? ' · ' + v.mot : ''}`;
  } else if (k === 'lea') {
    grava(sh, r, 9, [d, val]);
    achaCodigo(o.code).filter(x => x.t === 'com').forEach(c => grava(c.sh, c.row, 1, [d, val]));
    depois = `Data ${dd} · Valor ${brl(val)}`;
  } else {
    const resp = RESP[v.resp] || 'IT', pago = resp === 'IT' ? 'Sim' : (v.pago || 'Não'), fixo = v.cat === 'Outro';
    const linha = fixo ? [d, val, v.mot, resp, pago, code] : [d, val, v.mot, v.cat, v.q || '', resp, pago, code];
    if (fixo === (o.t === 'fx')) grava(sh, r, fixo ? 9 : 15, linha);
    else { FAIXA[o.t].forEach(([c, n]) => limpa(sh, r, c, n)); grava(sh, livre(sh, fixo ? 9 : 15, PRIMEIRA, ULTIMA), fixo ? 9 : 15, linha); }
    depois = `Data ${dd} · Valor ${brl(val)} · ${v.mot} · ${v.cat}${v.q ? ' · ' + v.q : ''} · Responsável ${resp} · Pago ${pago}`;
  }
  if (o.m) ordena(sh); ordenaGeral();
  registra(quem, o.safra, TAB[o.t], 'alterou', r, antes, depois, code);
  return { ok: true };
}

function apagar(op, quem) {
  const ref = op.ref, o = linhaDe(ref);
  confere(o, ref);
  const antes = textoDe(o);
  FAIXA[o.t].forEach(([c, n]) => limpa(o.sh, o.row, c, n));
  if (o.code) achaCodigo(o.code).filter(x => x.t === 'com').forEach(c => limpa(c.sh, c.row, 1, 4));
  if (o.m) ordena(o.sh); ordenaGeral();
  registra(quem, o.safra, TAB[o.t], 'apagou', o.row, antes, '', o.code);
  return { ok: true };
}

/* ---------------- cadastros ---------------- */
const nrm = s => String(s || '').replace(/^(\d+)[,.]0+$/, '$1').normalize('NFD').replace(/[̀-ͯ]/g, '').toLowerCase().replace(/[\s._\-]/g, '');
function talhao(op, quem) {
  const v = op.v || {}, ts = aba('TALHOES'), nome = String(v.nome || '').trim(), faz = String(v.faz || '').trim();
  if (!nome || !faz) throw new Error('Informe o nome e a fazenda do talhão.');
  const n = Math.max(ts.getLastRow() - 1, 1), atuais = ts.getRange(2, 1, n, 2).getDisplayValues();
  const dup = atuais.findIndex((x, i) => 2 + i !== op.row && nrm(x[0]) === nrm(nome) && nrm(x[1]) === nrm(faz));
  if (dup >= 0) throw new Error('Já existe um talhão ' + nome + ' em ' + faz + '.');
  const r = op.row || livre(ts, 1, 2, 300), antes = op.row ? ts.getRange(r, 1, 1, 5).getDisplayValues()[0].filter(Boolean).join(' · ') : '';
  grava(ts, r, 1, [tnum(nome), faz, v.area ? n2(v.area) : '', v.plantio ? serial(v.plantio) : '', v.al || '']);
  registra(quem, 'Geral', 'Cadastro de talhão', op.row ? 'alterou' : 'incluiu', r, antes, `${nome} · ${faz} · ${v.area || '—'} ha · plantio ${v.plantio ? br(v.plantio) : '—'}`, '');
  return { ok: true };
}
function talhaoDel(op, quem) {
  const ts = aba('TALHOES'), antes = ts.getRange(op.row, 1, 1, 5).getDisplayValues()[0];
  if (nrm(antes[0]) !== nrm(op.nome)) throw new Error('O cadastro mudou na planilha. Toque em Atualizar.');
  limpa(ts, op.row, 1, 5);
  registra(quem, 'Geral', 'Cadastro de talhão', 'apagou', op.row, antes.filter(Boolean).join(' · '), '', '');
  return { ok: true };
}
function tipo(op, quem) {
  const nome = String(op.nome || '').trim(), ls = aba('LISTAS');
  if (!nome) throw new Error('Escreva o tipo.');
  if (ls.getRange('C2:C60').getDisplayValues().some(x => nrm(x[0]) === nrm(nome))) throw new Error('Esse tipo já existe.');
  const r = livre(ls, 3, 2, 60);
  ls.getRange(r, 3).setValue(nome);
  registra(quem, 'Geral', 'Tipos de aplicação', 'incluiu', r, '', nome, '');
  return { ok: true };
}
const abaDe = n => String(n).toUpperCase().replace(/\//g, '-').replace(/[^A-Z0-9À-Ú \-]/g, '').trim();
function novaSafra(op, quem) {
  const nome = String(op.nome || '').trim();
  if (!nome) throw new Error('Escreva o nome da nova safra.');
  const nova = abaDe(nome), metas = safras();
  if (metas.some(m => m.aba === nova) || ss().getSheetByName(nova)) throw new Error('Já existe uma safra com esse nome.');
  const src = metas.slice().reverse().find(m => (LAY[m.layout] || LAY.safra).w);
  if (!src) throw new Error('Nenhuma safra modelo.');
  const sh = aba(src.aba).copyTo(ss()).setName(nova);
  sh.getRange('A27:E' + ULTIMA).clearContent();
  sh.getRange('G27:V' + ULTIMA).clearContent();
  sh.getRange('A1').setValue(nome);
  const cf = aba('CONFIG'), lin = cf.getRange('A2:D20').getValues();
  lin.forEach((x, i) => { if (x[0]) cf.getRange(2 + i, 4).setValue('Não'); });
  grava(cf, livre(cf, 1, 2, 20), 1, [nome, nova, 'safra', 'Sim']);
  registra(quem, nome, 'Nova safra', 'incluiu', '', '', 'Aba ' + nova + ' criada a partir de ' + src.aba, '');
  return { ok: true };
}

/* ---------------- cópia de segurança diária ---------------- */
const PASTA_BACKUP = 'Backups DRONE', DIAS_BACKUP = 60;
/* Rode esta função UMA vez (escolha "instalarBackup" no topo e clique em Executar). */
function instalarBackup() {
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'fazerBackup').forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('fazerBackup').timeBased().everyDays(1).atHour(23).create();
  fazerBackup();
}
function fazerBackup() {
  const s = ss(), it = DriveApp.getFoldersByName(PASTA_BACKUP);
  const pasta = it.hasNext() ? it.next() : DriveApp.createFolder(PASTA_BACKUP);
  DriveApp.getFileById(s.getId()).makeCopy(s.getName() + ' - backup ' + Utilities.formatDate(new Date(), fuso(), 'yyyy-MM-dd HH-mm'), pasta);
  const limite = Date.now() - DIAS_BACKUP * 864e5, arqs = pasta.getFiles();
  while (arqs.hasNext()) {
    const f = arqs.next();
    if (f.getName().indexOf(s.getName() + ' - backup ') === 0 && f.getDateCreated().getTime() < limite) f.setTrashed(true);
  }
}
