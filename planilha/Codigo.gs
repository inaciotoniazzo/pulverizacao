/**
 * Sincronização do app "Pulverização com drone" com a planilha DRONE - Safra 26/27 (abas SAFRA 26-27 e SAFRINHA 2026).
 * Cole este código em Extensões → Apps Script (aberto a partir da planilha) e implante como "App da Web".
 *
 * Onde o app grava (aba SAFRA 26-27, a partir da linha 27, igual ao Excel):
 *   Aplicações ........ A Data · B Fazenda · C Talhão · D Hectares · E Aplicador · F Valor (fórmula) · G Aplicação
 *   Custos fixos ...... I Data · J Valor · K Motivo · L Responsável · M Pago?
 *   Custos variáveis .. O Data · P Valor · Q Motivo · R Categoria · S Quant. · T Responsável · U Pago?
 *   Pagamentos Leandro  O14:P23 (Data · Valor)
 * Colunas de controle (o app usa para saber qual linha é qual): H, N, V e Q14:Q23.
 * Na aba SAFRINHA 2026 tudo fica uma coluna antes e não há coluna Aplicação; controle em G, M, U e P14:P23.
 * Talhões: aba LISTAS, coluna A. Janelas de fungicida: lidas da aba FUNGICIDAS.
 *
 * Acesso: a aba oculta ACESSO tem uma linha por pessoa (A Nome · B Chave · C Acesso "completo" ou "consulta").
 *   O endereço do app termina em ?k=CHAVE. "consulta": só leitura, sem custos e sem preço por hectare.
 *   Endereço sem chave válida é recusado. Para cortar o acesso de alguém, troque ou apague a chave dessa pessoa.
 *
 * Proteções:
 *   - Aba REGISTRO: cada inclusão, alteração ou exclusão feita pelo app vira uma linha (data/hora, quem, antes e depois).
 *   - Cópia diária: rode uma vez a função instalarBackup (botão Executar) para o Google copiar a planilha
 *     toda noite para a pasta "Backups DRONE" no seu Drive. Copias com mais de 60 dias vão para a lixeira.
 */
const SAFRAS = {
  s2627: {
    nome: 'Safra 26/27', aba: 'SAFRA 26-27', ultima: 1001, preco: 'D2', com: 'S2', comNaLiquida: true,
    blocos: {
      ap: { cols: { data: 1, faz: 2, tal: 3, ha: 4, apl: 5, tipo: 7 }, id: 8, formula: 6 },
      cf: { cols: { data: 9, valor: 10, motivo: 11, resp: 12, pago: 13 }, id: 14 },
      cv: { cols: { data: 15, valor: 16, motivo: 17, cat: 18, qtd: 19, resp: 20, pago: 21 }, id: 22 },
      pg: { cols: { data: 15, valor: 16 }, id: 17, de: 14, ate: 23 }
    }
  },
  sfr26: {
    nome: 'Safrinha 2026', aba: 'SAFRINHA 2026', ultima: 1000, preco: 'D2', com: 'R2', comNaLiquida: false,
    blocos: {
      ap: { cols: { data: 1, faz: 2, tal: 3, ha: 4, apl: 5 }, id: 7, formula: 6 },
      cf: { cols: { data: 8, valor: 9, motivo: 10, resp: 11, pago: 12 }, id: 13 },
      cv: { cols: { data: 14, valor: 15, motivo: 16, cat: 17, qtd: 18, resp: 19, pago: 20 }, id: 21 },
      pg: { cols: { data: 14, valor: 15 }, id: 16, de: 14, ate: 23 }
    }
  }
};
const PRIMEIRA = 27;
const DATAS = ['data'];
const NUMEROS = ['ha', 'valor'];

/* Quem está acessando: {papel:'dono'|'leandro', nome}. 'leandro' = só consulta. Sem chaves na aba ACESSO, fica aberto. */
function acesso(e) {
  const sh = planilha().getSheetByName('ACESSO');
  const linhas = sh ? sh.getRange(2, 1, 30, 3).getValues().filter(l => String(l[1]).trim()) : [];
  if (!linhas.length) return { papel: 'dono', nome: '' };
  const k = String((e && e.parameter && e.parameter.k) || '').trim();
  const l = k && linhas.find(x => String(x[1]).trim() === k);
  if (!l) throw new Error('Acesso negado: use o link de sincronização com a chave.');
  return { papel: /consulta/i.test(String(l[2])) ? 'leandro' : 'dono', nome: String(l[0]).trim() };
}

function doGet(e) {
  return executar(() => {
    const p = acesso(e).papel, dados = lerTudo(), meta = lerMeta();
    meta.papel = p;
    if (p === 'dono') meta.avo = lerAvo();
    if (p === 'leandro') {
      dados.cf = [];
      dados.cv = [];
      for (const sf in meta.safras) delete meta.safras[sf].preco;
    }
    return { ok: true, dados: dados, meta: meta };
  });
}

function doPost(e) {
  return executar(() => {
    const a = acesso(e);
    if (a.papel !== 'dono') throw new Error('Este acesso é só para consulta.');
    const corpo = JSON.parse(e.postData.contents || '{}');
    aplicar(corpo.ops || [], a.nome || String(corpo.quem || '').trim() || 'não informado');
    return { ok: true };
  });
}

function executar(fn) {
  const trava = LockService.getScriptLock();
  trava.waitLock(30000);
  try {
    return saida(fn());
  } catch (err) {
    return saida({ ok: false, erro: String(err && err.message || err) });
  } finally {
    trava.releaseLock();
  }
}

function saida(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function planilha() { return SpreadsheetApp.getActive(); }
function aba(nome) {
  const sh = planilha().getSheetByName(nome);
  if (!sh) throw new Error('Aba não encontrada: ' + nome);
  return sh;
}
function fuso() { return planilha().getSpreadsheetTimeZone(); }

function texto(v) {
  if (v instanceof Date) return Utilities.formatDate(v, fuso(), 'yyyy-MM-dd');
  return v === null || v === undefined ? '' : v;
}

/* Data "2026-12-08" vira número de série da planilha (sem problema de fuso). */
function serial(iso) {
  const p = String(iso).split('-').map(Number);
  return (Date.UTC(p[0], p[1] - 1, p[2]) - Date.UTC(1899, 11, 30)) / 86400000;
}

function deSerial(n) {
  const d = new Date(Date.UTC(1899, 11, 30) + Math.round(n) * 86400000);
  return d.getUTCFullYear() + '-' + ('0' + (d.getUTCMonth() + 1)).slice(-2) + '-' + ('0' + d.getUTCDate()).slice(-2);
}

function faixa(sf, k) {
  const b = SAFRAS[sf].blocos[k];
  return { de: b.de || PRIMEIRA, ate: b.ate || SAFRAS[sf].ultima };
}

/* Lê um bloco: devolve [{linha, valores{campo:valor}, id}] só das linhas preenchidas. */
function lerBloco(sh, sf, k) {
  const b = SAFRAS[sf].blocos[k], f = faixa(sf, k);
  const campos = Object.keys(b.cols);
  const c0 = Math.min.apply(null, campos.map(c => b.cols[c]).concat([b.id]));
  const c1 = Math.max.apply(null, campos.map(c => b.cols[c]).concat([b.id]));
  const vals = sh.getRange(f.de, c0, f.ate - f.de + 1, c1 - c0 + 1).getValues();
  const out = [];
  vals.forEach((linha, i) => {
    const o = {};
    let cheio = false;
    campos.forEach(c => {
      const v = linha[b.cols[c] - c0];
      if (v !== '' && v !== null) cheio = true;
      o[c] = v;
    });
    out.push({ linha: f.de + i, valores: o, id: String(linha[b.id - c0] || ''), cheio: cheio });
  });
  return out;
}

function lerTudo() {
  const r = { ap: [], cf: [], cv: [], pg: [] };
  for (const sf in SAFRAS) {
    const sh = aba(SAFRAS[sf].aba);
    for (const k in SAFRAS[sf].blocos) {
      const b = SAFRAS[sf].blocos[k], linhas = lerBloco(sh, sf, k), f = faixa(sf, k);
      const ids = linhas.map(l => [l.id]);
      let mudou = false;
      linhas.forEach((l, i) => {
        if (!l.cheio) return;
        let id = l.id;
        if (!id) { // linha antiga ou digitada na planilha: ganha um código para o app reconhecer
          id = k + Utilities.getUuid().replace(/-/g, '').slice(0, 12);
          ids[i][0] = id;
          mudou = true;
        }
        const o = { id: id, sf: sf };
        Object.keys(l.valores).forEach(c => {
          let v = l.valores[c];
          if (DATAS.indexOf(c) >= 0 && typeof v === 'number') v = deSerial(v);
          o[c] = texto(v);
        });
        if (o.tal !== undefined) o.tal = String(o.tal);
        r[k].push(o);
      });
      if (mudou) sh.getRange(f.de, b.id, ids.length, 1).setValues(ids);
    }
  }
  // Talhões: aba LISTAS, coluna A
  const ls = aba('LISTAS'), n = ls.getLastRow();
  r.ta = n < 2 ? [] : ls.getRange(2, 1, n - 1, 1).getValues()
    .map(x => String(x[0]).trim()).filter(Boolean)
    .map(nome => ({ id: 'ta:' + nome, nome: nome }));
  return r;
}

function lerMeta() {
  const meta = { safras: {}, fung: [] };
  for (const sf in SAFRAS) {
    const c = SAFRAS[sf], sh = aba(c.aba);
    meta.safras[sf] = { nome: c.nome, preco: Number(sh.getRange(c.preco).getValue()) || 80, com: Number(sh.getRange(c.com).getValue()) || 3, comNaLiquida: c.comNaLiquida, temTipo: !!c.blocos.ap.cols.tipo };
  }
  const fg = planilha().getSheetByName('FUNGICIDAS');
  if (fg) {
    fg.getRange('A7:I26').getValues().forEach(l => {
      if (l[0] === '' || l[0] === null) return;
      meta.fung.push({ tal: String(l[0]), plantio: texto(l[1]), ult: texto(l[2]), prox: String(l[5] || ''), ini: texto(l[6]), fim: texto(l[7]) });
    });
  }
  return meta;
}

const NOMES_BLOCO = { ap: 'Aplicações', cf: 'Custos fixos', cv: 'Custos variáveis', pg: 'Pagamentos ao Leandro', ta: 'Talhões' };
const NOMES_CAMPO = { data: 'Data', faz: 'Fazenda', tal: 'Talhão', ha: 'Hectares', apl: 'Aplicador', tipo: 'Aplicação',
  valor: 'Valor', motivo: 'Motivo', resp: 'Responsável', pago: 'Pago', cat: 'Categoria', qtd: 'Quant.', nome: 'Nome' };

function abaRegistro() {
  let sh = planilha().getSheetByName('REGISTRO');
  if (!sh) {
    sh = planilha().insertSheet('REGISTRO');
    sh.getRange(1, 1, 1, 9).setValues([['Data/hora', 'Quem', 'Safra', 'Tabela', 'Ação', 'Linha', 'Antes', 'Depois', 'Código']])
      .setFontWeight('bold').setBackground('#d9ead3');
    sh.setFrozenRows(1);
    sh.setColumnWidth(1, 130); sh.setColumnWidths(7, 2, 380);
  }
  return sh;
}

/* Texto legível de um lançamento: "Data 05/12/2026 · Talhão PIVO 3 · Hectares 42,92 ..." */
function descrever(cols, v) {
  if (!v) return '';
  return cols.map(c => {
    let x = v[c];
    if (x === undefined || x === null || x === '') return '';
    if (DATAS.indexOf(c) >= 0) {
      if (typeof x === 'number') x = deSerial(x);
      else if (x instanceof Date) x = Utilities.formatDate(x, fuso(), 'yyyy-MM-dd');
      const p = String(x).split('-');
      if (p.length === 3) x = p[2] + '/' + p[1] + '/' + p[0];
    } else if (NUMEROS.indexOf(c) >= 0 && !isNaN(Number(x))) {
      x = String(Number(x)).replace('.', ',');
    } else if (typeof x === 'number') {
      x = String(x).replace('.', ',');
    }
    return (NOMES_CAMPO[c] || c) + ' ' + x;
  }).filter(Boolean).join(' · ');
}

function registrar(linhas) {
  if (!linhas.length) return;
  const sh = abaRegistro();
  const agora = Utilities.formatDate(new Date(), fuso(), 'dd/MM/yyyy HH:mm:ss');
  sh.getRange(sh.getLastRow() + 1, 1, linhas.length, 9).setValues(linhas.map(l => [agora].concat(l)));
}

/* RESUMO GERAL: lista "PAGAMENTOS RECEBIDOS DO AVÔ" (entre o título e "TOTAL RECEBIDO DO AVÔ"). */
function lerAvo() {
  const sh = planilha().getSheetByName('RESUMO GERAL');
  if (!sh) return [];
  const v = sh.getRange(1, 1, Math.max(sh.getLastRow(), 1), 3).getValues();
  let i = v.findIndex(l => /PAGAMENTOS RECEBIDOS DO AV/i.test(String(l[0])));
  if (i < 0) return [];
  const out = [];
  for (i = i + 2; i < v.length && !/TOTAL RECEBIDO/i.test(String(v[i][0])); i++) {
    const val = Number(v[i][2]);
    if (!val) continue;
    const d = v[i][1];
    out.push({ desc: String(v[i][0] || ''), data: typeof d === 'number' ? deSerial(d) : texto(d), valor: val });
  }
  return out;
}

function aplicar(ops, quem) {
  const log = [];
  try {
    aplicarOps(ops, quem || 'não informado', log);
  } finally {
    registrar(log); // registra até o que foi gravado antes de um eventual erro
  }
}

function aplicarOps(ops, quem, log) {
  for (const op of ops) {
    if (op.k === 'ta') {
      if (novoTalhao(op)) log.push([quem, '', NOMES_BLOCO.ta, 'incluiu', '', '', 'Nome ' + String(op.data.nome).trim(), '']);
      continue;
    }
    const sf = SAFRAS[op.sf] ? op.sf : 's2627';
    const b = SAFRAS[sf].blocos[op.k];
    if (!b || !op.id) continue;
    const sh = aba(SAFRAS[sf].aba);
    const linhas = lerBloco(sh, sf, op.k);
    let l = linhas.find(x => x.id === String(op.id));

    const cols = Object.keys(b.cols), nomeSf = SAFRAS[sf].nome, bloco = NOMES_BLOCO[op.k] || op.k;

    if (op.op === 'del') {
      if (l) {
        cols.forEach(c => sh.getRange(l.linha, b.cols[c]).clearContent());
        sh.getRange(l.linha, b.id).clearContent();
        log.push([quem, nomeSf, bloco, 'apagou', l.linha, descrever(cols, l.valores), '', String(op.id)]);
      }
      continue;
    }
    const d = op.data;
    if (!d) continue;
    const antes = l ? descrever(cols, l.valores) : '';
    const novo = !l;
    if (!l) { // nova linha logo depois da última preenchida do bloco
      let ultima = -1;
      linhas.forEach((x, i) => { if (x.cheio || x.id) ultima = i; });
      l = linhas[ultima + 1];
      if (!l) throw new Error('Sem linhas livres em ' + SAFRAS[sf].aba + (op.k === 'pg' ? ' (PAGAMENTOS AO LEANDRO)' : ''));
    }
    Object.keys(b.cols).forEach(c => {
      let x = d[c];
      if (x === undefined || x === null) x = '';
      if (DATAS.indexOf(c) >= 0 && x) x = serial(x);
      else if (NUMEROS.indexOf(c) >= 0 && x !== '') x = Number(x);
      sh.getRange(l.linha, b.cols[c]).setValue(x);
    });
    sh.getRange(l.linha, b.id).setValue(String(op.id));
    if (b.formula) {
      const fc = sh.getRange(l.linha, b.formula);
      if (!fc.getFormula()) fc.setFormula('=IF(D' + l.linha + '="","",D' + l.linha + '*$D$2)');
    }
    const depois = descrever(cols, d);
    if (novo) log.push([quem, nomeSf, bloco, 'incluiu', l.linha, '', depois, String(op.id)]);
    else if (antes !== depois) log.push([quem, nomeSf, bloco, 'alterou', l.linha, antes, depois, String(op.id)]);
  }
}

function novoTalhao(op) {
  if (op.op !== 'set' || !op.data || !op.data.nome) return false;
  const nome = String(op.data.nome).trim();
  const ls = aba('LISTAS'), n = Math.max(ls.getLastRow(), 1);
  const existentes = n < 2 ? [] : ls.getRange(2, 1, n - 1, 1).getValues().map(x => String(x[0]).trim().toLowerCase());
  if (existentes.indexOf(nome.toLowerCase()) >= 0) return false;
  // primeira linha vazia da coluna A
  let lin = 2;
  while (lin <= n && String(ls.getRange(lin, 1).getValue()).trim() !== '') lin++;
  ls.getRange(lin, 1).setValue(nome);
  return true;
}

/* ---------- Cópia de segurança diária ---------- */
const PASTA_BACKUP = 'Backups DRONE';
const DIAS_BACKUP = 60;

/* Rode esta função UMA vez (selecione "instalarBackup" no topo e clique em Executar). */
function instalarBackup() {
  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === 'fazerBackup')
    .forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('fazerBackup').timeBased().everyDays(1).atHour(23).create();
  fazerBackup(); // já faz a primeira cópia agora
  abaRegistro();
}

function fazerBackup() {
  const ss = planilha();
  const it = DriveApp.getFoldersByName(PASTA_BACKUP);
  const pasta = it.hasNext() ? it.next() : DriveApp.createFolder(PASTA_BACKUP);
  const nome = ss.getName() + ' - backup ' + Utilities.formatDate(new Date(), fuso(), 'yyyy-MM-dd HH-mm');
  DriveApp.getFileById(ss.getId()).makeCopy(nome, pasta);
  // limpa cópias antigas (só as desta pasta e desta planilha)
  const limite = Date.now() - DIAS_BACKUP * 86400000;
  const arqs = pasta.getFiles();
  while (arqs.hasNext()) {
    const f = arqs.next();
    if (f.getName().indexOf(ss.getName() + ' - backup ') === 0 && f.getDateCreated().getTime() < limite) f.setTrashed(true);
  }
}
