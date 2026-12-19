/**
 * API « Gestion des intrants » v2 : utilisateurs, rôles, lots, péremption, stock de sécurité, alertes.
 * Coller dans Extensions > Apps Script, puis Déployer > Gérer les déploiements > Modifier > Nouvelle version.
 * Alertes par e-mail : exécuter une fois installerAlerteQuotidienne().
 */
var VERSION = 19; // à incrémenter à chaque évolution : l'application signale un script Google pas à jour
var P = ['id', 'nom', 'unite', 'stock_depart', 'stock_securite', 'peremption_depart', 'catalogue_id', 'besoin'];
var C = ['id', 'nom', 'forme', 'dosage', 'conditionnement'];
var M = ['bordereau_id', 'type', 'date', 'ref', 'type_destination', 'partenaire', 'produit_id', 'qte', 'lot', 'peremption', 'utilisateur', 'receptionnaire', 'autres_signataires', 'confirme_par'];
var U = ['id', 'nom', 'login', 'mot_de_passe', 'role', 'actif', 'email'];

function json(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function doGet() { return json({ ok: true, info: 'API Gestion des intrants' }); }

function sh(name, head) {
  var ss = SpreadsheetApp.getActive(), s = ss.getSheetByName(name);
  if (!s) { s = ss.insertSheet(name); s.setFrozenRows(1); }
  s.getRange(1, 1, 1, head.length).setValues([head]);
  return s;
}
function rows(name, head) { return sh(name, head).getDataRange().getValues().slice(1).filter(function (r) { return r[0] !== ''; }); }
function fd(v) { return v instanceof Date ? Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd') : String(v || ''); }
function withLock(fn) { var l = LockService.getScriptLock(); l.waitLock(20000); try { return fn(); } finally { l.releaseLock(); } }
function frd(d) { return d ? String(d).split('-').reverse().join('/') : ''; }
function today() { return Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd'); }

var LAST = '';
var SET_DEF = { tpl: '{N}/{AAAA}/MS/DDS-ZOU//ZS-DAA/CAR/SA', ville: 'Djidja', gest: 'BEHANZIN Clémentine', resp: 'SOSSOUHOUNTO Silas' };
function settings() {
  var o = {}; try { o = JSON.parse(PropertiesService.getScriptProperties().getProperty('settings') || '{}'); } catch (e) {}
  return { tpl: o.tpl || SET_DEF.tpl, ville: o.ville || SET_DEF.ville, gest: o.gest || SET_DEF.gest, resp: o.resp || SET_DEF.resp };
}
function saveSettings(b, u) {
  if (u.id !== mainManagerId()) throw new Error('Réservé au gestionnaire principal.');
  var tpl = String(b.tpl || '').trim();
  if (tpl.indexOf('{N}') < 0 && tpl.indexOf('{NNN}') < 0) throw new Error('Le modèle du n° de courrier doit contenir {N} (numéro d\'ordre).');
  PropertiesService.getScriptProperties().setProperty('settings', JSON.stringify({ tpl: tpl, ville: String(b.ville || '').trim(), gest: String(b.gest || '').trim(), resp: String(b.resp || '').trim() }));
  logAction(u, 'Réglages du bordereau', tpl);
}
function courrierFmt(n, y) { return settings().tpl.replace(/\{NNN\}/g, ('000' + n).slice(-3)).replace(/\{N\}/g, n).replace(/\{AAAA\}/g, y); }
function courrierNext(d) { var y = String(d || today()).slice(0, 4), n = (+PropertiesService.getScriptProperties().getProperty('courSeq_' + y) || 0) + 1; return courrierFmt(n, y); }
function courrierTake(d) {
  var y = String(d || today()).slice(0, 4), pr = PropertiesService.getScriptProperties(), n = (+pr.getProperty('courSeq_' + y) || 0) + 1;
  pr.setProperty('courSeq_' + y, String(n)); return courrierFmt(n, y);
}

/* ---------- Utilisateurs ---------- */
function hash(pw, salt) { return salt + ':' + Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, salt + pw)); }
/* Mots de passe : stockés EN CLAIR dans la colonne « mot_de_passe » de la feuille Utilisateurs, lisibles et modifiables directement dans le Google Sheet.
   Les anciens mots de passe hachés restent acceptés et sont convertis à la première connexion. */
function pwTrim(v) { return String(v == null ? '' : v).trim(); }
function pwOk(u, pw) {
  var st = pwTrim(u.hash), p = pwTrim(pw), m;
  if (!st || !p) return false;
  if (st === p) return true;
  m = st.match(/^([0-9a-f]{8}):/);
  return !!m && hash(p, m[1]) === st;
}
function setPw(id, pw) {
  var s = sh('Utilisateurs', U), r = s.getDataRange().getValues();
  for (var i = 1; i < r.length; i++) if (String(r[i][0]) === id) { var c = s.getRange(i + 1, 4); c.setNumberFormat('@'); c.setValue(pwTrim(pw)); }
}
function pwFormat() { // colonne en texte : un mot de passe comme 012345 garde son zéro
  var pr = PropertiesService.getScriptProperties();
  if (pr.getProperty('pwfmt')) return;
  var s = sh('Utilisateurs', U); s.getRange(2, 4, Math.max(1, s.getMaxRows() - 1), 1).setNumberFormat('@'); pr.setProperty('pwfmt', '1');
}
function forgot(b) { // mot de passe oublié : envoi à l'adresse e-mail enregistrée du compte
  var q = String(b.email || '').trim().toLowerCase(), msg = 'Si ce compte existe et possède une adresse e-mail, un message vient de lui être envoyé.';
  if (!q) throw new Error('Saisissez l’adresse e-mail de votre compte.');
  var u = users().filter(function (x) { return x.actif && x.email && (String(x.email).trim().toLowerCase() === q || x.login === q); })[0];
  if (!u) return json({ ok: true, info: msg });
  var cache = CacheService.getScriptCache(), k = 'forgot_' + u.id;
  if (cache.get(k)) return json({ ok: true, info: msg });
  cache.put(k, '1', 300);
  var pw = pwTrim(u.hash);
  if (/^[0-9a-f]{8}:/.test(pw)) { pw = Utilities.getUuid().replace(/-/g, '').slice(0, 8); setPw(u.id, pw); } // ancien mot de passe haché : non récupérable, un nouveau est attribué
  MailApp.sendEmail(String(u.email).trim(), 'Gestion des intrants : votre mot de passe', 'Bonjour ' + u.name + ',\n\nIdentifiant : ' + u.login + '\nMot de passe : ' + pw + '\n\nConnectez-vous avec ces informations. Le gestionnaire peut modifier votre mot de passe à tout moment.');
  return json({ ok: true, info: msg });
}
function users() {
  return rows('Utilisateurs', U).map(function (r) { return { id: String(r[0]), name: r[1], login: r[2], hash: r[3], role: r[4], actif: r[5] === true || r[5] === 'TRUE', email: r[6] }; });
}
function createUser(b, role) {
  var login = String(b.login || '').trim().toLowerCase();
  if (!String(b.name || '').trim() || !login) throw new Error('Nom et identifiant requis.');
  if (pwTrim(b.password).length < 6) throw new Error('Mot de passe : 6 caractères minimum.');
  if (users().some(function (u) { return u.login === login; })) throw new Error('Cet identifiant existe déjà.');
  var us = sh('Utilisateurs', U), row = us.getLastRow() + 1;
  us.getRange(row, 4).setNumberFormat('@');
  us.getRange(row, 1, 1, 7).setValues([[Utilities.getUuid(), String(b.name).trim(), login, pwTrim(b.password), role, true, b.email || '']]);
}
function login(b) {
  var l = String(b.login || '').trim().toLowerCase();
  var u = users().filter(function (x) { return x.login === l; })[0];
  if (!u || !u.actif || !pwOk(u, b.password)) throw new Error('Identifiant ou mot de passe incorrect.');
  pwFormat();
  if (pwTrim(u.hash) !== pwTrim(b.password)) setPw(u.id, b.password); // ancien format haché converti en clair
  var t = Utilities.getUuid();
  CacheService.getScriptCache().put(t, u.id, 21600);
  return json({ ok: true, token: t });
}
function auth(t) {
  var id = t && CacheService.getScriptCache().get(t);
  var u = id && users().filter(function (x) { return x.id === id; })[0];
  if (!u || !u.actif) throw new Error('SESSION');
  return u;
}
function updateUser(b) {
  var s = sh('Utilisateurs', U), r = s.getDataRange().getValues();
  for (var i = 1; i < r.length; i++) {
    if (String(r[i][0]) !== b.id) continue;
    var role = b.role || r[i][4], actif = b.actif === undefined ? r[i][5] : b.actif;
    if (r[i][4] === 'gestionnaire' && (role !== 'gestionnaire' || actif === false)) {
      if (users().filter(function (u) { return u.role === 'gestionnaire' && u.actif && u.id !== b.id; }).length === 0)
        throw new Error('Il doit rester au moins un gestionnaire actif.');
    }
    s.getRange(i + 1, 5, 1, 2).setValues([[role, actif]]);
    if (b.name) s.getRange(i + 1, 2).setValue(b.name);
    if (b.email !== undefined) s.getRange(i + 1, 7).setValue(b.email);
    if (b.password) {
      if (pwTrim(b.password).length < 6) throw new Error('Mot de passe : 6 caractères minimum.');
      s.getRange(i + 1, 4).setNumberFormat('@');
      s.getRange(i + 1, 4).setValue(pwTrim(b.password));
    }
  }
}

/* ---------- Données ---------- */
function groupMoves(name) { // name : 'Emis' pour les bordereaux émis non confirmés (stock non sorti)
  var map = {}, arr = [];
  rows(name || 'Mouvements', M).forEach(function (r) {
    var m = map[r[0]];
    if (!m) { m = map[r[0]] = { id: String(r[0]), type: r[1], date: fd(r[2]), ref: r[3], dest: r[4], party: r[5], user: r[10] || '', recep: r[11] || '', signers: r[12] || '', confBy: r[13] || '', lines: [] }; arr.push(m); }
    m.lines.push({ pid: String(r[6]), qty: +r[7], lot: r[8] || '', exp: fd(r[9]) });
  });
  return arr;
}
function byExp(a, b) { var x = a.exp || '9999', y = b.exp || '9999'; return x < y ? -1 : x > y ? 1 : 0; }
function lotsOf(p, moves) {
  var m = {};
  function add(l, e, q, mv) {
    var k = l + '|' + e; m[k] = m[k] || { lot: l || 'Sans lot', exp: e, qty: 0, src: '', ref: '', date: '' }; m[k].qty += q;
    if (mv && mv.type === 'in' && !m[k].src) { m[k].src = mv.party || ''; m[k].ref = mv.ref || ''; m[k].date = mv.date || ''; } // source du lot reçu
  }
  if (p.initial) add('Stock initial', p.expInit, p.initial);
  moves.forEach(function (mv) { mv.lines.forEach(function (l) { if (l.pid === p.id) add(l.lot, l.exp, mv.type === 'in' ? l.qty : -l.qty, mv); }); });
  return Object.keys(m).map(function (k) { return m[k]; }).filter(function (x) { return x.qty !== 0; }).sort(byExp);
}
function moveStats(moves) { // consommation des 90 derniers jours (hors ajustements) et mouvements par produit
  var cut = Utilities.formatDate(new Date(Date.now() - 90 * 864e5), Session.getScriptTimeZone(), 'yyyy-MM-dd'), t = today(), o = {}, ev = {};
  moves.forEach(function (mv) {
    var adj = mv.dest === 'Ajustement inventaire';
    mv.lines.forEach(function (l) {
      (ev[l.pid] = ev[l.pid] || []).push({ d: mv.date, q: mv.type === 'in' ? l.qty : -l.qty });
      if (mv.type === 'out' && !adj && mv.date >= cut && mv.date <= t) o[l.pid] = (o[l.pid] || 0) + l.qty;
    });
  });
  return { o: o, ev: ev };
}
/* Seuil minimal : au moins 1 pour tout intrant ; 5 à 10 pour les intrants en grande quantité (stock maximal déjà atteint ou consommation élevée). */
function floorSecu(peak, cmm) {
  var a = peak >= 100 ? 10 : peak >= 20 ? 5 : 1, b = cmm >= 20 ? 10 : cmm >= 5 ? 5 : 1;
  return Math.max(a, b);
}
function getProducts(moves) {
  var t = today(), st = moveStats(moves);
  return rows('Produits', P).map(function (r) {
    var p = { id: String(r[0]), name: r[1], unit: r[2], initial: +r[3] || 0, secu: +r[4] || 0, expInit: fd(r[5]), cid: String(r[6] || ''), besoin: (r[7] === '' || r[7] === undefined || r[7] === null || isNaN(+r[7])) ? null : +r[7] };
    p.lots = lotsOf(p, moves);
    p.stock = 0; p.usable = 0;
    p.lots.forEach(function (l) { p.stock += l.qty; if (!l.exp || l.exp >= t) p.usable += l.qty; });
    p.cmm = Math.round((st.o[p.id] || 0) / 3 * 10) / 10;
    var bal = p.initial, peak = Math.max(bal, p.stock);
    (st.ev[p.id] || []).slice().sort(function (a, b) { return a.d < b.d ? -1 : a.d > b.d ? 1 : 0; }).forEach(function (e) { bal += e.q; if (bal > peak) peak = bal; });
    p.peak = peak;
    p.floor = floorSecu(peak, p.cmm);
    p.secuEff = Math.max(p.secu, p.floor);
    p.status = p.usable <= 0 ? 'rupture' : p.usable <= p.secuEff ? 'tension' : 'ok';
    return p;
  });
}
function getData(u) {
  var moves = groupMoves();
  var d = { version: VERSION, me: { id: u.id, name: u.name, role: u.role, main: u.role === 'gestionnaire' && u.id === mainManagerId() }, products: getProducts(moves), catalogue: catalogue(), moves: moves.reverse(), emis: groupMoves('Emis').reverse(), settings: settings(), courrierNext: courrierNext() };
  if (u.role === 'gestionnaire') d.users = users().map(function (x) { return { id: x.id, name: x.name, login: x.login, role: x.role, actif: x.actif, email: x.email, main: x.id === mainManagerId() }; });
  if (u.role === 'gestionnaire') {
    d.sheets = listSheets();
    try { d.alertsOn = ScriptApp.getProjectTriggers().some(function (t) { return t.getHandlerFunction() === 'envoyerAlertes'; }); } catch (e) { d.alertsOn = false; }
  }
  return d;
}

/* ---------- Écritures ---------- */
function addProduct(p) {
  if (!String(p.name || '').trim()) throw new Error('Nom du produit requis.');
  sh('Produits', P).appendRow([Utilities.getUuid(), String(p.name).trim(), p.unit || '', +p.initial || 0, +p.secu || 0, p.expInit || '']);
}
function updateProduct(p) {
  var s = sh('Produits', P), r = s.getDataRange().getValues();
  for (var i = 1; i < r.length; i++) if (String(r[i][0]) === p.id) {
    s.getRange(i + 1, 2, 1, 5).setValues([[p.name || r[i][1], p.unit === undefined ? r[i][2] : p.unit, +p.initial || 0, +p.secu || 0, p.expInit || '']]);
  }
}
function deleteProduct(id) {
  var used = groupMoves().concat(groupMoves('Emis')).some(function (m) { return m.lines.some(function (l) { return l.pid === id; }); });
  if (used) throw new Error('Ce produit a des mouvements : suppression impossible.');
  var s = sh('Produits', P), r = s.getDataRange().getValues();
  for (var i = r.length - 1; i >= 1; i--) if (String(r[i][0]) === id) s.deleteRow(i + 1);
}
function saveMove(m, u) {
  if (!m || !m.lines || !m.lines.length) throw new Error('Aucune ligne de produit.');
  if (m.type !== 'in' && m.type !== 'out') throw new Error('Type de bordereau invalide.');
  if (m.dest === 'Ajustement inventaire') throw new Error('Destination réservée aux corrections du gestionnaire.');
  if (m.type === 'out' && !String(m.recep || '').trim()) throw new Error('Le réceptionnaire du bordereau est obligatoire.');
  var moves = groupMoves(), prods = getProducts(moves), t = today(), out = [], ref = String(m.ref || '').trim();
  m.lines.forEach(function (l) {
    var p = prods.filter(function (x) { return x.id === l.pid; })[0];
    if (!p || !(+l.qty > 0)) throw new Error('Ligne invalide.');
    if (m.type === 'in') { out.push({ pid: l.pid, qty: +l.qty, lot: l.lot || '', exp: l.exp || '' }); return; }
    var need = +l.qty; // sortie : lots qui expirent le plus tôt d'abord (FEFO), jamais les lots périmés
    p.lots.forEach(function (x) {
      if (need <= 0 || x.qty <= 0 || (x.exp && x.exp < t)) return;
      var q = Math.min(need, x.qty); need -= q;
      out.push({ pid: l.pid, qty: q, lot: x.lot === 'Sans lot' ? '' : x.lot, exp: x.exp });
    });
    if (need > 0) throw new Error('Stock utilisable insuffisant pour ' + p.name + ' (disponible : ' + p.usable + ').');
  });
  if (m.type === 'out' && (!ref || ref === courrierNext(m.date))) ref = courrierTake(m.date); // n° de courrier attribué automatiquement
  var pending = m.type === 'out' && (u.id !== mainManagerId() || !!m.emisOnly); // sortie à deux niveaux : émise, puis confirmée par l'administrateur principal
  var id = Utilities.getUuid(), s = sh(pending ? 'Emis' : 'Mouvements', M);
  LAST = id;
  var data = out.map(function (l) { return [id, m.type, m.date, ref, m.dest || '', m.party || '', l.pid, l.qty, l.lot, l.exp, u.name, m.type === 'out' ? String(m.recep).trim() : '', m.signers || '', pending ? '' : u.name]; });
  var start = s.getLastRow() + 1;
  s.getRange(start, 3, data.length, 1).setNumberFormat('@');
  s.getRange(start, 10, data.length, 1).setNumberFormat('@');
  s.getRange(start, 1, data.length, M.length).setValues(data);
  if (pending) INFO = u.id !== mainManagerId() ? 'Bordereau émis (n° ' + ref + '). Le stock ne sortira qu’après confirmation de l’administrateur principal.' : 'Bordereau émis (n° ' + ref + ') sans sortie de stock. Confirmez-le dans l’Historique pour sortir les produits.';
}
function emisRows(id) { var s = sh('Emis', M), r = s.getDataRange().getValues(), idx = [], i; for (i = 1; i < r.length; i++) if (String(r[i][0]) === id) idx.push(i); return { s: s, r: r, idx: idx }; }
function confirmEmis(id, u) { // seul l'administrateur principal fait sortir les produits du stock
  if (u.id !== mainManagerId()) throw new Error('Seul l’administrateur principal peut confirmer une sortie.');
  var e = emisRows(id), need = {}, prods = getProducts(groupMoves());
  if (!e.idx.length) throw new Error('Bordereau émis introuvable (déjà confirmé ou annulé).');
  e.idx.forEach(function (i) { var r = e.r[i], k = String(r[6]) + '|' + (r[8] || '') + '|' + fd(r[9]); need[k] = (need[k] || 0) + (+r[7]); });
  Object.keys(need).forEach(function (k) {
    var a = k.split('|'), p = prods.filter(function (x) { return x.id === a[0]; })[0], have = 0;
    if (!p) throw new Error('Un produit de ce bordereau n’existe plus : annulez-le.');
    p.lots.forEach(function (l) { if ((l.lot === 'Sans lot' ? '' : l.lot) === a[1] && l.exp === a[2]) have += l.qty; });
    if (have < need[k]) throw new Error('Stock insuffisant pour ' + p.name + (a[1] ? ', lot ' + a[1] : '') + ' (disponible : ' + have + ', demandé : ' + need[k] + '). Annulez ce bordereau et émettez-en un nouveau.');
  });
  var data = e.idx.map(function (i) { var r = e.r[i].slice(0, 13); r[2] = fd(r[2]); r[9] = fd(r[9]); r.push(u.name); return r; }), ref = e.r[e.idx[0]][3];
  var ms = sh('Mouvements', M), start = ms.getLastRow() + 1;
  ms.getRange(start, 3, data.length, 1).setNumberFormat('@');
  ms.getRange(start, 10, data.length, 1).setNumberFormat('@');
  ms.getRange(start, 1, data.length, M.length).setValues(data);
  for (var j = e.idx.length - 1; j >= 0; j--) e.s.deleteRow(e.idx[j] + 1);
  logAction(u, 'Confirmation de sortie', 'n° ' + ref + ', ' + data.length + ' ligne(s)');
  INFO = 'Sortie confirmée (n° ' + ref + ') : le stock est mis à jour.';
}
function cancelEmis(id, u) { // l'émetteur ou l'administrateur principal ; aucun stock n'a été sorti
  var e = emisRows(id);
  if (!e.idx.length) throw new Error('Bordereau émis introuvable (déjà confirmé ou annulé).');
  var who = String(e.r[e.idx[0]][10]), ref = e.r[e.idx[0]][3];
  if (u.id !== mainManagerId() && who !== u.name) throw new Error('Seul l’émetteur ou l’administrateur principal peut annuler ce bordereau.');
  for (var j = e.idx.length - 1; j >= 0; j--) e.s.deleteRow(e.idx[j] + 1);
  logAction(u, 'Annulation de bordereau émis', 'n° ' + ref);
  INFO = 'Bordereau émis annulé (n° ' + ref + ') : aucun produit n’était sorti du stock.';
}
function deleteMove(id) {
  var s = sh('Mouvements', M), r = s.getDataRange().getValues();
  for (var i = r.length - 1; i >= 1; i--) if (String(r[i][0]) === id) s.deleteRow(i + 1);
}

/* ---------- Catalogue des intrants ---------- */
var SEED = [
  "Alcool 70° (1 Litre)",
  "Amoxicilline 500mg comprimé",
  "Aquatabs",
  "Artesunate injectable 80 mg",
  "Bande velpeau",
  "Bétadine jaune 200 mL",
  "Bistourie",
  "Boîte petite chirugie",
  "Cathéter G18",
  "Cathéter G20",
  "Cathéter G22",
  "Cathéter G24",
  "Ceftriaxone injectable 1g",
  "Chlorpromazine injectable",
  "Cimétidine comprimé",
  "Compresse stérile (boîte)",
  "Coton hydrophile 500 g",
  "Dakin",
  "Diazépam injectable",
  "Doxycycline cp",
  "Eau de javel (1L)",
  "Eau minéral (1,5L)",
  "Eau oxygénée",
  "Equipement de protection individuelle (EPI) kit complet",
  "Exacyl injectable",
  "Fil de suture",
  "Fumarate ferreux comprimé",
  "Gant d'examen stérile (boite de 100)",
  "Gant latex non stérile (boite de 100)",
  "Gants d'examen (boite de 100)",
  "Gasviscon",
  "Gel hydro-alcoolique de table 500 ml",
  "Gentamycine collyre",
  "Hypochlorite de calcium (grand pot)",
  "Ions (Kcl)",
  "Ions (Nacl",
  "Ions Calcium",
  "Ions Potassium",
  "Lunettes de protection réutilisables",
  "Masque FFP2 ou protège visage",
  "Métoclopramide",
  "Métoclopramide injectable",
  "Métronidazol comprimé 250mg",
  "Métronidazol injectable 500mg",
  "Morphine injectable",
  "Multivitamine comprimé",
  "Oméprazole comprimé",
  "Oracel zinc",
  "Orasel zinc (boite)",
  "Papier kraft (rouleau)",
  "Paracétamol comprimé 500mg",
  "Paracétamol injectable 1g",
  "Perfalgan injectable",
  "Perfuseur",
  "Piles pour appareil de distribution de gel et mégaphone (grande)",
  "Piles pour thermomètre infra rouge / laser (petite pile)",
  "Prométhazine injectable",
  "Ribavirine ampoule injectable",
  "Ribavirine comprimes (nombre comprimé)",
  "Ringer lactate 500 ml",
  "Sac mortuaire",
  "Savon liquide (1L)",
  "Savon plamida",
  "Seringue 10 ml",
  "Seringue 20 ml",
  "Seringue 5 ml",
  "Seringue 50 ml",
  "Sérum glocosé 10% 500 ml",
  "Sérum salé 500ml",
  "Sparadrap (boîte)",
  "Test de dépistage Rapide choléra (TDR choléra)",
  "Thermomètre infra rouge",
  "Tramadol injectable",
  "Tramadol injectable",
  "Trisilicate de magnésium injectable",
  "Tulle gras",
  "Vitamine A",
  "Vitamine B1 injectable",
  "Vitamine K injectable",
  "Amoxicilline + Acide clavulanique 1g inj",
  "Auréomycine pde ophtalmique",
  "Bicarbonate de soude poudre (Boîte de 250 g)",
  "Brulex pommade",
  "Dacryoserum Boîte",
  "Eludril bain de bouche (Boîte)",
  "Éosine aqueuse 2% (Boîte de 60 CC)",
  "Gentamycine 80mg inj",
  "Morphine inj 10mg/ml",
  "Noradrénaline amp inj",
  "Oméprazole 20mg gel",
  "Smecta sachet boîte",
  "Técovirimat 200 MG gélule B/42",
  "Técovirimat 200 mg injectable",
  "Tramadol 100mg inj amp",
  "Vitamine c 1000 mg cp eff (boîte)",
  "Vitamine C 500 mg amp inj",
  "Xylocaine visqueuse 2% gel",
  "Kéfotax 1g",
  "Vancomycine 500mg",
  "Dermobacter solution"
];
var SEED2 = [
  "Cryoboîtes B/50",
  "Étuis cryoboîtes B/50",
  "Masque facial à oxygène forte concentration enfant",
  "Potence",
  "Surblouse C/100",
  "Surbotte sachets de 6 paires",
  "Poubelle jaune de 100L",
  "Triple emballage",
  "Cathéter G16",
  "Sérum glucosé 5% 500 ml",
  "Oméprazole injectable 40mg",
  "Prométhazine comprimé 25 mg"
]; // intrants des bordereaux ZS-DAA (mars et mai 2026) absents de la première liste
function norm(t) { return String(t).toLowerCase().replace(/[^a-z0-9\u00e0-\u00ff]/g, ''); }
function seedList(s, pr, key, list) { // ajoute les intrants manquants, une seule fois par liste
  if (pr.getProperty(key)) return;
  var have = {};
  rows('Catalogue', C).forEach(function (r) { have[norm(catLabel({ name: r[1], dosage: String(r[3]), cond: r[4] }))] = 1; });
  list.forEach(function (n) { if (!have[norm(n)]) appendText(s, [Utilities.getUuid(), n, '', '', '']); }); // les 100 premières lignes gardent leur numérotation
  pr.setProperty(key, '1');
}
function catalogue() {
  var s = sh('Catalogue', C), pr = PropertiesService.getScriptProperties();
  seedList(s, pr, 'catSeed3', SEED);
  seedList(s, pr, 'catSeed4', SEED2);
  return rows('Catalogue', C).map(function (r) { return { id: String(r[0]), name: r[1], forme: r[2], dosage: String(r[3]), cond: r[4] }; });
}
function appendText(s, row) {
  var n = s.getLastRow() + 1, g = s.getRange(n, 1, 1, row.length);
  g.setNumberFormat('@'); g.setValues([row]);
}
function catLabel(c) { return c.name + (c.dosage ? ' ' + c.dosage : '') + (c.cond ? ' (' + c.cond + ')' : ''); }
function addCatalogue(c) {
  if (!String(c.name || '').trim()) throw new Error("Nom de l'intrant requis.");
  catalogue();
  appendText(sh('Catalogue', C), [Utilities.getUuid(), String(c.name).trim(), c.forme || '', c.dosage || '', c.cond || '']);
}
function updateCatalogue(c) {
  var s = sh('Catalogue', C), r = s.getDataRange().getValues();
  for (var i = 1; i < r.length; i++) if (String(r[i][0]) === c.id) {
    var g = s.getRange(i + 1, 2, 1, 4); g.setNumberFormat('@'); g.setValues([[c.name || r[i][1], c.forme || '', c.dosage || '', c.cond || '']]);
    var ps = sh('Produits', P), pr = ps.getDataRange().getValues(), lab = catLabel({ name: c.name || r[i][1], dosage: c.dosage || '', cond: c.cond || '' });
    for (var k = 1; k < pr.length; k++) if (String(pr[k][6]) === c.id) ps.getRange(k + 1, 2, 1, 2).setValues([[lab, c.cond || '']]);
  }
}
function deleteCatalogue(id) {
  if (rows('Produits', P).some(function (r) { return String(r[6]) === id; })) throw new Error('Cet intrant est déjà en stock : suppression impossible.');
  var s = sh('Catalogue', C), r = s.getDataRange().getValues();
  for (var i = r.length - 1; i >= 1; i--) if (String(r[i][0]) === id) s.deleteRow(i + 1);
}
function importCatalogue(text) { // lignes : Nom ; Forme ; Dosage ; Conditionnement
  var have = {}, s = sh('Catalogue', C), n = 0;
  catalogue().forEach(function (c) { have[(c.name + '|' + c.dosage + '|' + c.cond).toLowerCase()] = 1; });
  String(text || '').split(/\r?\n/).forEach(function (line) {
    var p = line.split(/[;\t]/).map(function (x) { return x.trim(); });
    if (!p[0] || /^(intrant|nom)$/i.test(p[0])) return;
    var k = (p[0] + '|' + (p[2] || '') + '|' + (p[3] || '')).toLowerCase();
    if (have[k]) return; have[k] = 1;
    appendText(s, [Utilities.getUuid(), p[0], p[1] || '', p[2] || '', p[3] || '']); n++;
  });
  if (!n) throw new Error('Aucune ligne importée (format : Nom ; Forme ; Dosage ; Conditionnement).');
}
function addFromCatalogue(items) {
  var cat = catalogue(), have = {}, s = sh('Produits', P), n = 0;
  rows('Produits', P).forEach(function (r) { have[String(r[6])] = 1; });
  (items || []).forEach(function (it) {
    var c = cat.filter(function (x) { return x.id === it.cid; })[0];
    if (!c || have[c.id]) return;
    s.appendRow([Utilities.getUuid(), catLabel(c), c.cond, +it.initial || 0, +it.secu || 0, it.expInit || '', c.id]); n++;
  });
  if (!n) throw new Error('Aucun intrant sélectionné.');
}

function listSheets() {
  var skip = { Produits: 1, Mouvements: 1, Utilisateurs: 1, Catalogue: 1 };
  return SpreadsheetApp.getActive().getSheets().map(function (x) { return x.getName(); }).filter(function (n) { return !skip[n]; });
}
function importSheet(name) { // lit une feuille du classeur (colonne Intrant, + Forme / Dosage / Conditionnement si elles existent)
  var s = SpreadsheetApp.getActive().getSheetByName(name);
  if (!s) throw new Error('Feuille introuvable.');
  var v = s.getDataRange().getValues(), hr = -1, i, j, c = { n: -1, f: -1, d: -1, c: -1 };
  var rN = /^(intrants?|produits?|d[ée]signation|m[ée]dicaments?|nom)/i, isH = function (x) { x = String(x).trim(); return x.length <= 25 && rN.test(x); };
  for (i = 0; i < Math.min(v.length, 15) && hr < 0; i++) for (j = 0; j < v[i].length; j++) if (isH(v[i][j])) { hr = i; break; }
  if (hr >= 0) v[hr].forEach(function (h, k) {
    h = String(h);
    if (c.n < 0 && isH(h)) c.n = k; else if (/forme|type/i.test(h)) c.f = k;
    else if (/dosage|grammage|concentration/i.test(h)) c.d = k; else if (/conditionnement|unit[ée]/i.test(h)) c.c = k;
  });
  if (c.n < 0) c.n = (v[0] && v[0][0] !== '' && !isNaN(parseFloat(v[0][0]))) ? 1 : 0;
  var lines = [];
  v.slice(hr + 1).forEach(function (r) {
    var n = String(r[c.n] === undefined ? '' : r[c.n]).trim();
    if (!n || /^[\d.,\s]+$/.test(n)) return;
    lines.push([n, c.f > -1 ? r[c.f] : '', c.d > -1 ? r[c.d] : '', c.c > -1 ? r[c.c] : ''].join(';'));
  });
  importCatalogue(lines.join('\n'));
}

/* ---------- Point de disponibilité (inventaire) ---------- */
var INFO = '';
function appendMove(type, ref, lines, u, party) {
  if (!lines.length) return;
  var id = Utilities.getUuid(), s = sh('Mouvements', M), t = today();
  var data = lines.map(function (l) { return [id, type, t, ref, 'Ajustement inventaire', party || 'Point de disponibilité', l.pid, l.qty, l.lot, l.exp, u.name, '', '', u.name]; });
  var start = s.getLastRow() + 1;
  s.getRange(start, 3, data.length, 1).setNumberFormat('@');
  s.getRange(start, 10, data.length, 1).setNumberFormat('@');
  s.getRange(start, 1, data.length, M.length).setValues(data);
}
function importInventory(b, u) { // le fichier devient le stock actuel : lots, quantités, besoins ; tout intrant absent du fichier est retiré
  var rowsIn = b.rows || [];
  if (!rowsIn.length) throw new Error('Le fichier ne contient aucune ligne.');
  var cat = catalogue(), ref = 'INVENTAIRE ' + today(), entries = [], byKey = {}, i;
  rowsIn.forEach(function (r) {
    var nm = String(r.name || '').trim();
    if (!nm) return;
    var c = null, bn = r.num && cat[r.num - 1];
    if (bn && norm(catLabel(bn)) === norm(nm)) c = bn;
    else cat.forEach(function (x) { if (!c && norm(catLabel(x)) === norm(nm)) c = x; });
    var e = c ? byKey[c.id] : byKey['n:' + norm(nm)];
    if (!e) {
      if (!c) c = { id: Utilities.getUuid(), name: nm, forme: '', dosage: '', cond: '', isNew: true };
      e = { c: c, lots: {}, besoin: null };
      byKey[c.id] = e; byKey['n:' + norm(nm)] = e; entries.push(e);
    }
    var q = (r.qty === null || r.qty === undefined || r.qty === '' || isNaN(+r.qty)) ? 0 : Math.max(0, Math.round(+r.qty));
    var lot = String(r.lot || '').trim(), exp = r.exp || '', k = norm(lot) + '|' + exp;
    e.lots[k] = e.lots[k] || { lot: lot, exp: exp, qty: 0 };
    e.lots[k].qty += q;
    if (r.besoin !== null && r.besoin !== undefined && r.besoin !== '' && !isNaN(+r.besoin)) e.besoin = Math.max(0, Math.round(+r.besoin));
  });
  if (!entries.length) throw new Error('Aucun intrant reconnu dans le fichier.');
  var keep = {}, nCat = 0;
  entries.forEach(function (e) { keep[e.c.id] = 1; if (e.c.isNew) nCat++; });
  // 1. intrants absents du fichier : retirés de la plateforme (stock, mouvements, catalogue)
  var ps = sh('Produits', P), pr = ps.getDataRange().getValues(), gone = {}, nGone = 0;
  for (i = pr.length - 1; i >= 1; i--) if (pr[i][0] !== '' && !keep[String(pr[i][6])]) { gone[String(pr[i][0])] = 1; ps.deleteRow(i + 1); nGone++; }
  if (nGone) {
    ['Mouvements', 'Emis'].forEach(function (nm) {
      var ms = sh(nm, M), mr = ms.getDataRange().getValues(), q;
      for (q = mr.length - 1; q >= 1; q--) if (gone[String(mr[q][6])]) ms.deleteRow(q + 1);
    });
  }
  // 2. le catalogue devient la liste du fichier, dans l'ordre du fichier
  var cs = sh('Catalogue', C), lastC = cs.getLastRow();
  if (lastC > 1) cs.deleteRows(2, lastC - 1);
  var cd = entries.map(function (e) { return [e.c.id, e.c.name, e.c.forme || '', String(e.c.dosage || ''), e.c.cond || '']; });
  var g = cs.getRange(2, 1, cd.length, 5); g.setNumberFormat('@'); g.setValues(cd);
  // 3. fiches de stock manquantes
  var have = {}, nNew = 0;
  ps.getDataRange().getValues().slice(1).forEach(function (r) { if (r[0] !== '') have[String(r[6])] = String(r[0]); });
  entries.forEach(function (e) {
    if (have[e.c.id]) return;
    var id = Utilities.getUuid(); ps.appendRow([id, catLabel(e.c), e.c.cond || '', 0, 0, '', e.c.id, '']); have[e.c.id] = id; nNew++;
  });
  SpreadsheetApp.flush();
  // 4. besoins exprimés dans l'inventaire
  var all = ps.getDataRange().getValues(), bes = {}, col = [], nBes = 0;
  entries.forEach(function (e) { bes[have[e.c.id]] = e.besoin; if (e.besoin !== null) nBes++; });
  for (i = 1; i < all.length; i++) { var v = bes[String(all[i][0])]; col.push([v === undefined || v === null ? '' : v]); }
  if (col.length) ps.getRange(2, 8, col.length, 1).setValues(col);
  // 5. stock : lot par lot, les quantités du fichier remplacent le stock
  var pById = {}, outs = [], ins = [], nUp = 0, nLots = 0;
  getProducts(groupMoves()).forEach(function (p) { pById[p.id] = p; });
  entries.forEach(function (e) {
    var p = pById[have[e.c.id]]; if (!p) return;
    var cur = {}, tgt = {}, changed = false;
    p.lots.forEach(function (l) { var nm = l.lot === 'Sans lot' ? '' : l.lot; cur[norm(nm) + '|' + l.exp] = { lot: nm, exp: l.exp, qty: l.qty }; });
    Object.keys(e.lots).forEach(function (k) {
      var l = e.lots[k], exp = l.exp;
      if (!exp && l.lot) Object.keys(cur).forEach(function (ck) { if (!exp && cur[ck].exp && norm(cur[ck].lot) === norm(l.lot)) exp = cur[ck].exp; }); // péremption déjà connue du lot
      var kk = norm(l.lot) + '|' + exp;
      tgt[kk] = tgt[kk] || { lot: l.lot, exp: exp, qty: 0 }; tgt[kk].qty += l.qty;
    });
    Object.keys(cur).forEach(function (k) {
      var d = (tgt[k] ? tgt[k].qty : 0) - cur[k].qty;
      if (d > 0) ins.push({ pid: p.id, qty: d, lot: cur[k].lot, exp: cur[k].exp });
      else if (d < 0) outs.push({ pid: p.id, qty: -d, lot: cur[k].lot, exp: cur[k].exp });
      if (d) changed = true;
    });
    Object.keys(tgt).forEach(function (k) {
      if (tgt[k].qty > 0) nLots++;
      if (cur[k] || !(tgt[k].qty > 0)) return;
      ins.push({ pid: p.id, qty: tgt[k].qty, lot: tgt[k].lot, exp: tgt[k].exp }); changed = true;
    });
    if (changed) nUp++;
  });
  appendMove('out', ref, outs, u);
  appendMove('in', ref, ins, u);
  logAction(u, 'Import inventaire', entries.length + ' intrant(s), ' + nLots + ' lot(s), ' + nGone + ' retiré(s)');
  INFO = 'Inventaire appliqué : ' + entries.length + ' intrant(s) et ' + nLots + ' lot(s) en stock' + (nUp ? ', ' + nUp + ' intrant(s) dont le stock a changé' : '') + (nCat ? ', ' + nCat + ' nouvel(aux) intrant(s)' : '') + (nGone ? ', ' + nGone + ' intrant(s) absent(s) du fichier retiré(s) de la plateforme' : '') + (nBes ? ', ' + nBes + ' besoin(s) exprimé(s) pris en compte' : '') + '.';
}
function resetAll(u) { // gestionnaire principal : remet à zéro tous les enregistrements (mouvements, quantités, besoins, numérotation)
  if (u.id !== mainManagerId()) throw new Error('Réservé au gestionnaire principal.');
  var ms = sh('Mouvements', M), lm = ms.getLastRow(), n = Math.max(0, lm - 1);
  if (lm > 1) ms.deleteRows(2, lm - 1);
  var es = sh('Emis', M), le = es.getLastRow(); if (le > 1) { es.deleteRows(2, le - 1); n += le - 1; }
  var ps = sh('Produits', P), lp = ps.getLastRow();
  if (lp > 1) { ps.getRange(2, 4, lp - 1, 1).setValue(0); ps.getRange(2, 6, lp - 1, 1).clearContent(); ps.getRange(2, 8, lp - 1, 1).clearContent(); }
  var pr = PropertiesService.getScriptProperties();
  Object.keys(pr.getProperties()).forEach(function (k) { if (k.indexOf('courSeq_') === 0) pr.deleteProperty(k); });
  logAction(u, 'Remise à zéro', n + ' ligne(s) de mouvement supprimée(s), stocks et besoins remis à zéro, numérotation des courriers repartie de 1');
  INFO = 'Tous les enregistrements ont été remis à zéro (' + n + ' ligne(s) de mouvement supprimée(s)).';
}

/* ---------- Import d'un bordereau (reçu ou livré) ---------- */
function ensureProducts(cids) { // crée la fiche de stock des intrants du catalogue qui n'en ont pas ; renvoie cid -> id produit
  var cat = catalogue(), ps = sh('Produits', P), have = {}, any = false;
  rows('Produits', P).forEach(function (r) { have[String(r[6])] = String(r[0]); });
  cids.forEach(function (cid) {
    if (have[cid]) return;
    var c = cat.filter(function (x) { return x.id === cid; })[0];
    if (!c) throw new Error('Intrant inconnu du catalogue.');
    var id = Utilities.getUuid(); ps.appendRow([id, catLabel(c), c.cond, 0, 0, '', c.id]); have[cid] = id; any = true;
  });
  if (any) SpreadsheetApp.flush();
  return have;
}
function importBordereau(m, u) { // lignes : { cid (intrant du catalogue), qty, lot, exp }
  if (!m || !m.lines || !m.lines.length) throw new Error('Aucune ligne dans le bordereau.');
  var cat = catalogue(), ps = sh('Produits', P), have = {};
  rows('Produits', P).forEach(function (r) { have[String(r[6])] = String(r[0]); });
  m.lines.forEach(function (l) {
    var c = cat.filter(function (x) { return x.id === l.cid; })[0];
    if (!c) throw new Error("Intrant inconnu du catalogue : associez chaque ligne à un intrant.");
    if (!have[c.id]) { var id = Utilities.getUuid(); ps.appendRow([id, catLabel(c), c.cond, 0, 0, '', c.id]); have[c.id] = id; } // mis en stock automatiquement
  });
  SpreadsheetApp.flush();
  saveMove({ type: m.type, emisOnly: !!m.emisOnly, date: m.date || today(), ref: m.ref, dest: m.dest, party: m.party, recep: m.recep, signers: m.signers,
    lines: m.lines.map(function (l) { return { pid: have[l.cid], qty: +l.qty, lot: l.lot || '', exp: l.exp || '' }; }) }, u);
}

/* ---------- Correction de quantité (gestionnaire) : n'est pas une sortie ---------- */
function adjustStock(a, u) { // fixe la quantité d'un lot ; archivé comme « Ajustement » avec son motif
  var p = getProducts(groupMoves()).filter(function (x) { return x.id === a.pid; })[0];
  if (!p) throw new Error('Produit introuvable.');
  var lot = a.lot || '', exp = a.exp || '', q = +a.qty, cur = 0;
  if (!(q >= 0)) throw new Error('Quantité invalide.');
  if (!String(a.motif || '').trim()) throw new Error('Le motif de la correction est obligatoire.');
  p.lots.forEach(function (l) { if ((l.lot === 'Sans lot' ? '' : l.lot) === lot && l.exp === exp) cur += l.qty; });
  var d = q - cur;
  if (d === 0) throw new Error('Cette quantité est déjà celle du stock.');
  appendMove(d > 0 ? 'in' : 'out', 'CORRECTION ' + today(), [{ pid: p.id, qty: Math.abs(d), lot: lot, exp: exp }], u, String(a.motif).trim());
}

/* ---------- Gestionnaire principal : suppression totale d'un intrant ---------- */
function mainManagerId() { // le gestionnaire principal est le premier gestionnaire actif de la feuille Utilisateurs
  var m = users().filter(function (u) { return u.role === 'gestionnaire' && u.actif; })[0];
  return m ? m.id : '';
}
function logAction(u, action, detail) { sh('Journal', ['date', 'utilisateur', 'action', 'detail']).appendRow([new Date(), u.name, action, detail]); }
function deleteCatalogueTotal(id, u) { // retire l'intrant du catalogue, du stock et de tous les mouvements
  if (u.id !== mainManagerId()) throw new Error('Réservé au gestionnaire principal.');
  var c = catalogue().filter(function (x) { return x.id === id; })[0];
  if (!c) throw new Error('Intrant introuvable.');
  var ps = sh('Produits', P), pr = ps.getDataRange().getValues(), pids = {}, i, j, k, n = 0;
  for (i = pr.length - 1; i >= 1; i--) if (String(pr[i][6]) === id) { pids[String(pr[i][0])] = 1; ps.deleteRow(i + 1); }
  var ms = sh('Mouvements', M), mr = ms.getDataRange().getValues(), es = sh('Emis', M), er = es.getDataRange().getValues();
  for (j = mr.length - 1; j >= 1; j--) if (pids[String(mr[j][6])]) { ms.deleteRow(j + 1); n++; }
  for (j = er.length - 1; j >= 1; j--) if (pids[String(er[j][6])]) es.deleteRow(j + 1);
  var cs = sh('Catalogue', C), cr = cs.getDataRange().getValues();
  for (k = cr.length - 1; k >= 1; k--) if (String(cr[k][0]) === id) cs.deleteRow(k + 1);
  logAction(u, 'Suppression totale d\'un intrant', catLabel(c) + ' : ' + n + ' ligne(s) de mouvement supprimée(s)');
}

function doPost(e) {
  try {
    INFO = ''; LAST = '';
    var b = JSON.parse(e.postData.contents), a = b.action;
    if (a === 'status') return json({ ok: true, setup: users().length === 0 });
    if (a === 'setup') return withLock(function () {
      if (users().length) throw new Error('Déjà configuré.');
      createUser(b, 'gestionnaire'); return login(b);
    });
    if (a === 'login') return login(b);
    if (a === 'forgot') return withLock(function () { return forgot(b); });
    var u = auth(b.token);
    if (a !== 'data') withLock(function () {
      var mgr = ['addProduct', 'updateProduct', 'deleteProduct', 'deleteMove', 'addUser', 'updateUser', 'addCatalogue', 'updateCatalogue', 'deleteCatalogue', 'importCatalogue', 'addFromCatalogue', 'importSheet', 'importInventory', 'importBordereau', 'adjustStock', 'enableAlerts', 'sendAlertsNow', 'deleteCatalogueTotal', 'resetAll', 'saveSettings'];
      if (mgr.indexOf(a) > -1 && u.role !== 'gestionnaire') throw new Error('Réservé au gestionnaire.');
      if (a === 'saveMove') {
        var mv = b.move || {};
        if (mv.type === 'in') { // un intrant du catalogue pas encore en stock est mis en stock à sa première entrée
          var cids = (mv.lines || []).filter(function (l) { return l.cid && !l.pid; }).map(function (l) { return l.cid; });
          if (cids.length) { var map = ensureProducts(cids); mv.lines.forEach(function (l) { if (l.cid && !l.pid) l.pid = map[l.cid]; }); }
        }
        saveMove(mv, u);
      }
      else if (a === 'confirmEmis') confirmEmis(b.id, u);
      else if (a === 'cancelEmis') cancelEmis(b.id, u);
      else if (a === 'addProduct') addProduct(b.product);
      else if (a === 'updateProduct') updateProduct(b.product);
      else if (a === 'deleteProduct') deleteProduct(b.id);
      else if (a === 'deleteMove') deleteMove(b.id);
      else if (a === 'addUser') createUser(b.user, b.user.role === 'gestionnaire' ? 'gestionnaire' : 'utilisateur');
      else if (a === 'updateUser') updateUser(b.user);
      else if (a === 'addCatalogue') addCatalogue(b.item);
      else if (a === 'updateCatalogue') updateCatalogue(b.item);
      else if (a === 'deleteCatalogue') deleteCatalogue(b.id);
      else if (a === 'importCatalogue') importCatalogue(b.text);
      else if (a === 'addFromCatalogue') addFromCatalogue(b.items);
      else if (a === 'importSheet') importSheet(b.name);
      else if (a === 'importInventory') importInventory(b, u);
      else if (a === 'importBordereau') importBordereau(b.move, u);
      else if (a === 'adjustStock') adjustStock(b.adj, u);
      else if (a === 'deleteCatalogueTotal') deleteCatalogueTotal(b.id, u);
      else if (a === 'resetAll') resetAll(u);
      else if (a === 'saveSettings') saveSettings(b, u);
      else if (a === 'enableAlerts') { installerAlerteQuotidienne(); INFO = 'Alertes quotidiennes activées : un e-mail est envoyé chaque jour vers 7 h.'; }
      else if (a === 'sendAlertsNow') alertesEmail(true);
      else throw new Error('Action inconnue.');
    });
    return json({ ok: true, data: getData(u), info: INFO, last: LAST });
  } catch (err) { return json({ ok: false, error: String(err.message || err) }); }
}

/* ---------- Alertes par e-mail (déclencheur quotidien) ---------- */
function alertesEmail(force) {
  var lim = Utilities.formatDate(new Date(Date.now() + 90 * 864e5), Session.getScriptTimeZone(), 'yyyy-MM-dd'), t = today(), L = [], nR = 0, nT = 0, nP = 0;
  getProducts(groupMoves()).forEach(function (p) {
    if (p.status === 'rupture') { nR++; L.push('RUPTURE : ' + p.name + ' (utilisable : ' + p.usable + ')'); }
    else if (p.status === 'tension') { nT++; L.push('TENSION : ' + p.name + ' : ' + p.usable + ' utilisable, seuil de sécurité ' + p.secuEff); }
    p.lots.forEach(function (l) {
      if (!l.exp || l.qty <= 0) return;
      if (l.exp < t) { nP++; L.push('PÉRIMÉ : ' + p.name + ', lot ' + l.lot + ' (' + l.qty + ')'); }
      else if (l.exp <= lim) { nP++; L.push('Péremption proche : ' + p.name + ', lot ' + l.lot + ', ' + frd(l.exp) + ' (' + l.qty + ')'); }
    });
  });
  var to = users().filter(function (u) { return u.actif && u.role === 'gestionnaire' && u.email; }).map(function (u) { return u.email; }).join(',');
  if (!to) { if (force) throw new Error("Aucune adresse e-mail de gestionnaire : renseignez-la dans l'onglet Utilisateurs."); return; }
  if (!L.length) { if (force) INFO = 'Aucune alerte en ce moment : rien à envoyer.'; return; }
  MailApp.sendEmail(to, 'Alertes de stock : ' + nR + ' rupture(s), ' + nT + ' tension(s), ' + nP + ' péremption(s)', L.join('\n'));
  if (force) INFO = 'E-mail envoyé à : ' + to;
}
function envoyerAlertes() { alertesEmail(false); } // appelé chaque jour par le déclencheur
function installerAlerteQuotidienne() {
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'envoyerAlertes') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('envoyerAlertes').timeBased().everyDays(1).atHour(7).create();
}
