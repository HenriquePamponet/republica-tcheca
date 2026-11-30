const PEOPLE = ["Henrique", "Jo", "Petter", "Yamila", "Kathy"];
const SHEET = "Dados";
const BASE = Date.UTC(2026, 10, 30); // 30/11/2026 (segunda)

function doGet(e) {
  const p = (e && e.parameter) || {};
  let out;
  try {
    if (p.action === 'save') {
      const obj = p.clear === '1' ? null : { who: p.who || '', planned: p.planned || '', done: p.done || '' };
      out = saveSlot(p.key, obj, p.actor);
    } else {
      out = getSlots();
    }
  } catch (err) {
    out = { error: 'Erro no servidor, tente de novo' };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

function sheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let s = ss.getSheetByName(SHEET);
  if (!s) {
    s = ss.insertSheet(SHEET);
    s.getRange('A:E').setNumberFormat('@');
    s.appendRow(["Chave", "Morador", "Data combinada", "Data realizada", "Atualizado em"]);
    s.setFrozenRows(1);
  }
  return s;
}

function txt_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, 'GMT', 'yyyy-MM-dd');
  return String(v || '');
}

function getSlots() {
  const rows = sheet_().getDataRange().getValues();
  const out = {};
  for (let i = 1; i < rows.length; i++) {
    const k = String(rows[i][0]);
    if (!k) continue;
    out[k] = { who: String(rows[i][1]), planned: txt_(rows[i][2]), done: txt_(rows[i][3]) };
  }
  return out;
}

function saveSlot(key, obj, actor) {
  if (!/^w[0-8]_t[0-4]$/.test(key)) return { error: "Tarefa inválida" };
  if (PEOPLE.indexOf(actor) < 0) return { error: "Escolha seu nome primeiro" };
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const s = sheet_();
    const rows = s.getDataRange().getValues();
    const week = key.split('_')[0];
    let idx = -1, mine = false;
    for (let i = 1; i < rows.length; i++) {
      const k = String(rows[i][0]);
      if (k === key) idx = i + 1;
      else if (k.indexOf(week + '_') === 0 && rows[i][1] === actor) mine = true;
    }
    const cur = idx > 0 ? String(rows[idx - 1][1]) : "";
    if (!obj) {
      if (idx > 0) {
        if (cur !== actor) return { error: "Só quem pegou a tarefa pode liberar" };
        s.deleteRow(idx);
      }
      return { ok: true };
    }
    if (obj.who !== actor) return { error: "Você só pode editar a sua tarefa" };
    if (cur && cur !== actor) return { error: cur + " já pegou essa tarefa" };
    if (!cur && mine) return { error: "Você já pegou outra tarefa nesta semana" };
    const re = /^\d{4}-\d{2}-\d{2}$/;
    const planned = re.test(obj.planned || '') ? obj.planned : '';
    const done = re.test(obj.done || '') ? obj.done : '';
    const wi = Number(week.slice(1));
    const ws = new Date(BASE + wi * 7 * 864e5).toISOString().slice(0, 10);
    const we = new Date(BASE + (wi * 7 + 6) * 864e5).toISOString().slice(0, 10);
    if (planned && (planned < ws || planned > we)) return { error: "A data precisa ser dentro da semana" };
    const row = [key, actor, planned, done, Utilities.formatDate(new Date(), 'America/Sao_Paulo', 'dd/MM/yyyy HH:mm')];
    if (idx > 0) s.getRange(idx, 1, 1, 5).setValues([row]);
    else s.appendRow(row);
    return { ok: true };
  } finally {
    lock.releaseLock();
  }
}
