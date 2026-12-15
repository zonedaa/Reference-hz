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
const UH = ['nom','email','motdepasse','role','zone','actif','cree'];
const ZONES = ['DAA','ZOBOZA'];
function setup() {
  sh_('Saisies', HEAD);
  const f = sh_('FOSA', ['zone','commune','fosa','type']);
  const h = f.getRange(1, 1, 1, Math.max(f.getLastColumn(), 1)).getValues()[0];
  if (h[1] === 'fosa') { f.insertColumnAfter(1); f.getRange(1, 2).setValue('commune'); f.getRange(1, 4).setValue('type'); } // ancien format zone|fosa
  const u = sh_('Utilisateurs', UH);
  const hu = u.getRange(1, 1, 1, Math.max(u.getLastColumn(), 1)).getValues()[0];
  if (hu[1] === 'code') { // ancien format nom|code|role|zone : le code devient le mot de passe, l'identifiant est le nom
    const old = rows_(u); u.clear(); u.getRange('A:D').setNumberFormat('@'); u.appendRow(UH);
    old.forEach(o => u.appendRow([o.nom, '', o.code, o.role, o.zone, 'oui', new Date()]));
  }
  if (!rows_(u).some(x => x.role === 'admin')) u.appendRow(['Administrateur','admin','ADMIN-2026','admin','TOUTES','oui',new Date()]);
}
function rows_(s) {
  const v = s.getDataRange().getValues(), h = v.shift();
  return v.map(r => { const o = {}; h.forEach((k,i) => o[k] = (r[i] instanceof Date) ? (k === 'mois' ? Utilities.formatDate(r[i],'GMT','yyyy-MM') : r[i].toISOString()) : r[i]); return o; });
}
function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

const low_ = x => String(x == null ? '' : x).trim().toLowerCase();
const key_ = u => low_(u.email || u.nom);
function auth_(q) {
  const id = low_(q.id);
  return id ? rows_(sh_('Utilisateurs')).find(u => (low_(u.email) === id || low_(u.nom) === id) && String(u.motdepasse) === String(q.pw || '')) : null;
}
function register_(q) {
  const nom = String(q.nom || '').trim(), email = String(q.email || '').trim(), pw = String(q.pw || '');
  if (nom.length < 2) return {ok:false, error:'Nom obligatoire'};
  if (!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(email)) return {ok:false, error:'Email invalide'};
  if (pw.length < 4) return {ok:false, error:'Mot de passe trop court (4 caractères minimum)'};
  if (ZONES.indexOf(q.zone) < 0) return {ok:false, error:'Zone invalide'};
  const s = sh_('Utilisateurs');
  if (rows_(s).some(u => low_(u.email) === low_(email))) return {ok:false, error:'Cet email a déjà un compte. Utilisez « Mot de passe oublié ».'};
  s.appendRow([nom, email, pw, 'saisie', q.zone, 'oui', new Date()]);
  return {ok:true};
}
function forgot_(q) {
  const email = low_(q.email), u = email && rows_(sh_('Utilisateurs')).find(x => low_(x.email) === email);
  if (u) {
    const code = String(100000 + Math.floor(Math.random() * 900000));
    PropertiesService.getScriptProperties().setProperty('reset_' + email, code + '|' + (Date.now() + 30 * 60000) + '|0');
    MailApp.sendEmail(u.email, 'Références HZ DAA : code de réinitialisation',
      'Bonjour ' + u.nom + ',\n\nVotre code de réinitialisation est : ' + code + '\nIl est valable 30 minutes.\nSi vous n\'avez pas fait cette demande, ignorez ce message.');
  }
  return {ok:true}; // même réponse que le compte existe ou non
}
function reset_(q) {
  const email = low_(q.email), p = PropertiesService.getScriptProperties(), k = 'reset_' + email, v = (p.getProperty(k) || '').split('|');
  if (!v[0]) return {ok:false, error:'Code invalide ou expiré'};
  const tries = Number(v[2] || 0) + 1;
  if (Date.now() > Number(v[1]) || tries > 5) { p.deleteProperty(k); return {ok:false, error:'Code invalide ou expiré'}; }
  if (String(q.code || '').trim() !== v[0]) { p.setProperty(k, v[0] + '|' + v[1] + '|' + tries); return {ok:false, error:'Code incorrect'}; }
  if (String(q.pw || '').length < 4) return {ok:false, error:'Mot de passe trop court (4 caractères minimum)'};
  const s = sh_('Utilisateurs'), all = s.getDataRange().getValues(), i = all.findIndex((r, n) => n > 0 && low_(r[1]) === email);
  if (i < 1) return {ok:false, error:'Compte introuvable'};
  s.getRange(i + 1, 3).setValue(String(q.pw)); p.deleteProperty(k);
  return {ok:true};
}

function doPost(e) {
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    setup();
    const q = JSON.parse(e.postData.contents);
    if (q.action === 'register') return out_(register_(q));
    if (q.action === 'forgot') return out_(forgot_(q));
    if (q.action === 'reset') return out_(reset_(q));
    const user = auth_(q);
    if (!user) return out_({ok:false, error:'Identifiant ou mot de passe incorrect'});
    if (low_(user.actif) === 'non') return out_({ok:false, error:'Compte désactivé. Contactez l’administrateur.'});
    const admin = user.role === 'admin';
    const me = {nom:user.nom, email:user.email, role:user.role, zone:user.zone};
    const self = key_(user);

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
      const s = sh_('Utilisateurs'), all = s.getDataRange().getValues(), u = q.u;
      const key = low_(u.email || u.nom), orig = low_(q.orig || key);
      const i = all.findIndex((r, n) => n > 0 && low_(r[1] || r[0]) === orig);
      const dup = all.findIndex((r, n) => n > 0 && low_(r[1] || r[0]) === key);
      if (dup > 0 && dup !== i) return out_({ok:false, error:'Ce compte existe déjà'});
      if (orig === self && (u.role !== 'admin' || low_(u.actif) === 'non')) return out_({ok:false, error:'Vous ne pouvez pas retirer vos propres droits ni vous désactiver'});
      const line = [u.nom, u.email || '', u.pw, u.role, u.zone, u.actif || 'oui', i > 0 ? all[i][6] : new Date()];
      if (i > 0) s.getRange(i + 1, 1, 1, 7).setValues([line]); else s.appendRow(line);
      return out_({ok:true, users:rows_(s)});
    }
    if (q.action === 'setActif' || q.action === 'delUser') {
      if (low_(q.key) === self) return out_({ok:false, error:'Action impossible sur votre propre compte'});
      const s = sh_('Utilisateurs'), all = s.getDataRange().getValues();
      const i = all.findIndex((r, n) => n > 0 && low_(r[1] || r[0]) === low_(q.key));
      if (i < 1) return out_({ok:false, error:'Compte introuvable'});
      if (q.action === 'delUser') s.deleteRow(i + 1); else s.getRange(i + 1, 6).setValue(q.actif === 'non' ? 'non' : 'oui');
      return out_({ok:true, users:rows_(s)});
    }
    return out_({ok:false, error:'Action inconnue'});
  } catch (err) {
    return out_({ok:false, error:String(err)});
  } finally { lock.releaseLock(); }
}
