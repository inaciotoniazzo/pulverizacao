/**
 * Sincronização do app "Pulverização com drone · Safra 26/27" com esta planilha.
 * Cole este código em Extensões → Apps Script e implante como "App da Web".
 * O app envia os lançamentos (POST) e lê a planilha inteira de volta (GET).
 */
const TABELAS = {
  ap: { aba: 'Aplicações',         cols: ['data', 'faz', 'tal', 'ha', 'apl', 'tipo', null, 'id'] }, // coluna G (Valor) é fórmula
  cf: { aba: 'Custos Fixos',       cols: ['data', 'valor', 'motivo', 'resp', 'pago', 'id'] },
  cv: { aba: 'Custos Variáveis',   cols: ['data', 'valor', 'motivo', 'cat', 'qtd', 'resp', 'pago', 'id'] },
  ta: { aba: 'Talhões',            cols: ['nome', 'faz', 'area', 'plantio', 'id'] },
  pg: { aba: 'Pagamentos Leandro', cols: ['data', 'valor', 'id'] }
};
const DATAS = ['data', 'plantio'];
const NUMEROS = ['ha', 'valor', 'area'];

function doGet() {
  return executar(() => ({ ok: true, dados: lerTudo() }));
}

function doPost(e) {
  return executar(() => {
    const corpo = JSON.parse(e.postData.contents || '{}');
    aplicar(corpo.ops || []);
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

function aba(k) {
  const sh = SpreadsheetApp.getActive().getSheetByName(TABELAS[k].aba);
  if (!sh) throw new Error('Aba não encontrada: ' + TABELAS[k].aba);
  return sh;
}

function linhas(k) {
  const sh = aba(k), n = sh.getLastRow();
  return n < 2 ? [] : sh.getRange(2, 1, n - 1, TABELAS[k].cols.length).getValues();
}

function vazia(cols, linha) {
  return cols.every((c, j) => !c || c === 'id' || linha[j] === '' || linha[j] === null);
}

function lerTudo() {
  const fuso = SpreadsheetApp.getActive().getSpreadsheetTimeZone();
  const r = {};
  for (const k in TABELAS) {
    const cols = TABELAS[k].cols, iId = cols.indexOf('id'), sh = aba(k);
    r[k] = [];
    linhas(k).forEach((linha, i) => {
      if (vazia(cols, linha)) return;
      let id = String(linha[iId] || '');
      if (!id) { // linha digitada direto na planilha: ganha um ID para aparecer no app
        id = Utilities.getUuid().replace(/-/g, '').slice(0, 14);
        sh.getRange(i + 2, iId + 1).setValue(id);
      }
      const o = { id: id };
      cols.forEach((c, j) => {
        if (!c || c === 'id') return;
        let v = linha[j];
        if (v instanceof Date) v = Utilities.formatDate(v, fuso, 'yyyy-MM-dd');
        o[c] = v === null ? '' : v;
      });
      r[k].push(o);
    });
  }
  return r;
}

function aplicar(ops) {
  for (const op of ops) {
    const t = TABELAS[op.k];
    if (!t || !op.id) continue;
    const cols = t.cols, iId = cols.indexOf('id'), sh = aba(op.k), v = linhas(op.k);
    let i = v.findIndex(l => String(l[iId]) === String(op.id));

    if (op.op === 'del') {
      if (i >= 0) sh.deleteRow(i + 2);
      continue;
    }
    const d = op.data;
    if (!d) continue;
    if (i < 0) { // nova linha logo após a última preenchida
      let ultima = -1;
      v.forEach((l, j) => { if (!vazia(cols, l) || l[iId]) ultima = j; });
      i = ultima + 1;
    }
    const lin = i + 2;
    cols.forEach((c, j) => {
      if (!c) return; // não escreve sobre a fórmula do Valor
      let x = c === 'id' ? op.id : d[c];
      if (x === undefined || x === null) x = '';
      if (DATAS.indexOf(c) >= 0 && x) {
        const p = String(x).split('-').map(Number);
        x = new Date(p[0], p[1] - 1, p[2], 12); // meio-dia evita troca de dia por fuso
      } else if (NUMEROS.indexOf(c) >= 0 && x !== '') {
        x = Number(x);
      }
      sh.getRange(lin, j + 1).setValue(x);
    });
  }
}
