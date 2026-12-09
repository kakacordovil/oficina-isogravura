// Recebe as inscrições da página e grava-as na folha "Inscrições".
// Colunas: Data/hora | ID | Nome | Telemóvel | Desenho próprio | Tamanho |
//          Restrições alimentares | Valor (€) | Método | Referência | Estado | Pagamento confirmado

const SHEET_NAME = 'Inscrições';

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const d = JSON.parse(e.postData.contents || '{}');
    const id = clean(d.id, 40);
    if (!id) return out({ ok: false, error: 'sem id' });

    const sh = SpreadsheetApp.getActive().getSheetByName(SHEET_NAME);
    const row = [
      new Date(),
      id,
      clean(d.nome, 120),
      clean(d.tel, 30),
      clean(d.desenho, 20),
      clean(d.tamanho, 60),
      clean(d.alimentar, 300),
      Number(d.valor) || '',
      clean(d.metodo, 30),
      clean(d.referencia, 80),
      clean(d.estado, 60)
    ];

    // Se a mesma pessoa voltar (mesmo ID), atualiza a linha em vez de duplicar.
    const last = sh.getLastRow();
    let r = -1;
    if (last > 1) {
      const ids = sh.getRange(2, 2, last - 1, 1).getValues();
      for (let i = 0; i < ids.length; i++) if (ids[i][0] === id) { r = i + 2; break; }
    }
    if (r === -1) {
      r = Math.max(last, 1) + 1;
      // procura a primeira linha sem ID (a coluna L tem caixas de seleção)
      const colB = sh.getRange(2, 2, Math.max(sh.getMaxRows() - 1, 1), 1).getValues();
      for (let i = 0; i < colB.length; i++) if (colB[i][0] === '') { r = i + 2; break; }
    }
    sh.getRange(r, 1, 1, row.length).setValues([row]);
    return out({ ok: true });
  } catch (err) {
    return out({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

// Evita que um texto escrito na página seja lido como fórmula na folha.
function clean(v, max) {
  let s = String(v == null ? '' : v).trim().slice(0, max);
  if (/^[=+\-@]/.test(s)) s = "'" + s;
  return s;
}

function out(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
