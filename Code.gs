// Backend « Références reçues HZ DAA » — à coller dans Extensions > Apps Script du Google Sheet
const SHEET_ID = '10FAg8-fzklB5Q3Da4kaXdgRVuykbHF2T-UF8NacxqVE';
const COLS = ['avec_fiche','sans_fiche','ambulance','moto','autre','alerte','diag_correct','justifiee','adequate','opportune','gueris','evacue','scam','evade','decedes'];
const HEAD = ['cle','mois','zone','fosa'].concat(COLS, ['cause_deces','delai_deces','saisi_par','maj']);

function sh_(name, head) {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  let s = ss.getSheetByName(name);
  if (!s) { s = ss.insertSheet(name); s.appendRow(head); s.setFrozenRows(1); s.getRange('A:D').setNumberFormat('@'); }
  return s;
}
function setup() {
  sh_('Saisies', HEAD);
  const f = sh_('FOSA', ['zone','commune','fosa','type']);
  const h = f.getRange(1, 1, 1, Math.max(f.getLastColumn(), 1)).getValues()[0];
  if (h[1] === 'fosa') { f.insertColumnAfter(1); f.getRange(1, 2).setValue('commune'); f.getRange(1, 4).setValue('type'); } // ancien format zone|fosa
  const u = sh_('Utilisateurs', ['nom','code','role','zone']);
  if (u.getLastRow() < 2) u.appendRow(['Administrateur','ADMIN-2026','admin','TOUTES']);
}
function rows_(s) {
  const v = s.getDataRange().getValues(), h = v.shift();
  return v.map(r => { const o = {}; h.forEach((k,i) => o[k] = (r[i] instanceof Date) ? Utilities.formatDate(r[i],'GMT','yyyy-MM') : r[i]); return o; });
}
function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

function doPost(e) {
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    setup();
    const q = JSON.parse(e.postData.contents);
    const user = rows_(sh_('Utilisateurs')).find(u => String(u.code).trim() === String(q.code).trim());
    if (!user) return out_({ok:false, error:'Code inconnu'});
    const admin = user.role === 'admin';
    const me = {nom:user.nom, role:user.role, zone:user.zone};

    if (q.action === 'login') return out_({ok:true, user:me});

    if (q.action === 'data')
      return out_({ok:true, user:me, fosa:rows_(sh_('FOSA')), saisies:rows_(sh_('Saisies'))});

    if (q.action === 'save') {
      const s = sh_('Saisies'), all = s.getDataRange().getValues(), idx = {};
      all.forEach((r,i) => idx[r[0]] = i + 1);
      const now = new Date();
      for (const r of q.rows) {
        if (!admin && user.zone !== 'TOUTES' && r.zone !== user.zone) return out_({ok:false, error:'Zone non autorisée : ' + r.zone});
        const cle = r.mois + '|' + r.zone + '|' + r.fosa;
        const line = [cle, r.mois, r.zone, r.fosa].concat(COLS.map(c => r[c] === '' || r[c] == null ? '' : Number(r[c])), [r.cause_deces || '', r.delai_deces || '', user.nom, now]);
        if (idx[cle]) s.getRange(idx[cle], 1, 1, line.length).setValues([line]);
        else { s.appendRow(line); idx[cle] = s.getLastRow(); }
      }
      return out_({ok:true, saisies:rows_(s)});
    }

    if (!admin) return out_({ok:false, error:'Réservé à l’administrateur'});

    if (q.action === 'setFosa') {
      const s = sh_('FOSA'); s.clearContents(); s.appendRow(['zone','commune','fosa','type']);
      q.list.forEach(f => s.appendRow([f.zone, f.commune, f.fosa, f.type]));
      return out_({ok:true, fosa:rows_(s)});
    }
    if (q.action === 'users') return out_({ok:true, users:rows_(sh_('Utilisateurs'))});
    if (q.action === 'saveUser') {
      const s = sh_('Utilisateurs'), all = s.getDataRange().getValues();
      const i = all.findIndex((r,k) => k > 0 && r[0] === q.u.nom);
      const line = [q.u.nom, q.u.code, q.u.role, q.u.zone];
      if (i > 0) s.getRange(i + 1, 1, 1, 4).setValues([line]); else s.appendRow(line);
      return out_({ok:true, users:rows_(s)});
    }
    if (q.action === 'delUser') {
      const s = sh_('Utilisateurs'), all = s.getDataRange().getValues();
      const i = all.findIndex((r,k) => k > 0 && r[0] === q.nom);
      if (i > 0) s.deleteRow(i + 1);
      return out_({ok:true, users:rows_(s)});
    }
    return out_({ok:false, error:'Action inconnue'});
  } catch (err) {
    return out_({ok:false, error:String(err)});
  } finally { lock.releaseLock(); }
}
