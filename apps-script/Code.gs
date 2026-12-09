// Recebe as inscrições da página e grava-as na folha "Inscrições".
const SHEET_ID = '1XPkOEkPg_nfwLdrnyaQb4gmPwQertQ3fO4VXI22BhFQ';
const SHEET_NAME = 'Inscrições';

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const d = JSON.parse(e.postData.contents || '{}');
    const id = clean(d.id, 40);
    if (!id) return out({ ok: false, error: 'sem id' });

    const sh = SpreadsheetApp.openById(SHEET_ID).getSheetByName(SHEET_NAME);
    const row = [
      new Date(), id, clean(d.nome, 120), clean(d.tel, 30),
      clean(d.desenho, 20), clean(d.tamanho, 60), clean(d.alimentar, 300),
      Number(d.valor) || '', clean(d.metodo, 30), clean(d.referencia, 80),
      clean(d.estado, 60)
    ];

    // Mesma pessoa (mesmo ID) atualiza a sua linha; senão usa a primeira linha livre.
    const ids = sh.getRange(2, 2, sh.getMaxRows() - 1, 1).getValues();
    let r = -1, free = -1;
    for (let i = 0; i < ids.length; i++) {
      if (ids[i][0] === id) { r = i + 2; break; }
      if (free === -1 && ids[i][0] === '') free = i + 2;
    }
    if (r === -1) r = free !== -1 ? free : sh.getMaxRows() + 1;
    sh.getRange(r, 1, 1, row.length).setValues([row]);
    return out({ ok: true });
  } catch (err) {
    return out({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

// Evita que um texto escrito na página seja lido como fórmula.
function clean(v, max) {
  let s = String(v == null ? '' : v).trim().slice(0, max);
  if (/^[=+\-@]/.test(s)) s = "'" + s;
  return s;
}

function out(o) {
  return ContentService.createTextOutput(JSON.stringify(o))
    .setMimeType(ContentService.MimeType.JSON);
}
