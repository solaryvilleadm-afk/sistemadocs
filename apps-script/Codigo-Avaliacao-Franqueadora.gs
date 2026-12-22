/**
 * Avaliação da franqueadora - Solary Ville
 * Recebe as respostas da página de avaliação e grava uma linha por resposta
 * na aba "Respostas" da planilha. O cabeçalho é criado sozinho na primeira resposta.
 */

const CHAVE = 'solary-avaliacao-2026';
const ABA = 'Respostas';
const NAVY = '#1D3E57';

function doGet() {
  return json_({ ok: true, planilha: 'Avaliação da franqueadora' });
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const d = JSON.parse(e.postData.contents);
    if (d.chave !== CHAVE) return json_({ ok: false, erro: 'chave inválida' });
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sh = ss.getSheetByName(ABA) || ss.insertSheet(ABA);
    const rotulos = ['Enviado em'].concat(d.campos.map(c => c[0]));
    const valores = [new Date()].concat(d.campos.map(c => c[1]));

    if (sh.getLastRow() === 0) {
      sh.getRange(1, 1, 1, rotulos.length).setValues([rotulos])
        .setBackground(NAVY).setFontColor('#ffffff').setFontWeight('bold').setWrap(true).setVerticalAlignment('middle');
      sh.setFrozenRows(1);
      sh.setFrozenColumns(3);
      sh.setColumnWidths(1, rotulos.length, 180);
      sh.setRowHeight(1, 60);
    }

    // grava cada valor na coluna do rótulo certo (cria a coluna se for nova)
    const cab = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
    const linha = new Array(cab.length).fill('');
    rotulos.forEach((r, i) => {
      let col = cab.indexOf(r);
      if (col === -1) {
        cab.push(r); linha.push('');
        col = cab.length - 1;
        sh.getRange(1, col + 1).setValue(r).setBackground(NAVY).setFontColor('#ffffff').setFontWeight('bold').setWrap(true);
      }
      linha[col] = valores[i];
    });
    sh.appendRow(linha);
    sh.getRange(sh.getLastRow(), 1).setNumberFormat('dd/MM/yyyy HH:mm');
    return json_({ ok: true });
  } catch (err) {
    return json_({ ok: false, erro: String(err) });
  } finally {
    lock.releaseLock();
  }
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
