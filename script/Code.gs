/**
 * FRIENDS CAISSE — Script Google Sheets
 * Reçoit les ventes, dépenses, achats, inventaires et clôtures envoyés par la caisse,
 * les range dans les onglets du fichier, calcule le dashboard et envoie le mail de clôture.
 *
 * Installation : voir le guide. En bref :
 *   1. Extensions → Apps Script → coller ce code → Enregistrer
 *   2. Exécuter la fonction « setup » une fois (autoriser l'accès)
 *   3. Déployer → Nouveau déploiement → Application Web → Exécuter en tant que : Moi → Accès : Tout le monde
 *   4. Copier l'URL du déploiement et le jeton (onglet Parametres) dans la caisse : Réglages → Synchronisation
 */

var TZ = 'Africa/Casablanca';

var SHEETS = {
  Ventes:      ['ID', 'N° ticket', 'Date & heure', 'Jour', 'Heure', 'Type', 'Table', 'Serveur', 'Caissier', 'Sous-total', 'Remise', 'Motif remise', 'Remise validée par', 'Total', 'Espèces', 'Carte', 'Offert', 'Motif offert', 'Statut', 'Motif annulation', 'Annulé par', 'Session', 'Couverts'],
  Lignes:      ['ID ticket', 'N° ticket', 'Date & heure', 'Jour', 'Heure', 'Code', 'Produit', 'Option', 'Catégorie', 'Qté', 'Prix unit.', 'Montant', 'Offert', 'Motif offert', 'Statut'],
  Depenses:    ['ID', 'Date & heure', 'Jour', 'Catégorie', 'Libellé', 'Fournisseur', 'Montant', 'Payé par', 'Saisi par', 'Note', 'Reçu', 'Statut', 'Session'],
  Achats:      ['ID achat', 'Date & heure', 'Jour', 'Fournisseur', 'Code', 'Matière', 'Catégorie', 'Unité', 'Qté', 'Prix unit.', 'Montant', 'Payé par', 'Saisi par', 'Statut'],
  Inventaires: ['ID', 'Date & heure', 'Jour', 'Code', 'Matière', 'Unité', 'Stock précédent', 'Achats depuis', 'Stock compté', 'Consommé', 'Prix unit.', 'Valeur stock', 'Valeur consommée', 'Saisi par'],
  Clotures:    ['ID', 'N° Z', 'Ouverture', 'Clôture', 'Jour', 'Ouvert par', 'Clôturé par', 'CA', 'Tickets', 'Panier moyen', 'Espèces', 'Carte', 'Remises', 'Offerts', 'Annulations', 'Montant annulé', 'Dépenses', 'Dépenses caisse', 'Fond', 'Espèces attendues', 'Espèces comptées', 'Écart', 'Fond laissé', 'Retrait', 'Commentaire', 'Couverts'],
  Sessions:    ['ID', 'Ouverture', 'Jour', 'Ouvert par', 'Fond déclaré', 'Fond prévu', 'Écart fond'],
  Matieres:    ['Code', 'Catégorie', 'Matière', 'Unité', 'Fournisseur', 'Dernier prix', 'Prix estimé ?', 'Mis à jour'],
  Produits:    ['Code', 'Catégorie', 'Produit', 'Prix', 'Actif'],
  Tiroir:      ['Date & heure', 'Jour', 'Ouvert par', 'Motif'],
  Journal:     ['ID événement', 'Type', 'Reçu le']
};

/* ------------------------------------------------------------------ */
/*  INSTALLATION                                                       */
/* ------------------------------------------------------------------ */
function setup() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  ss.setSpreadsheetTimeZone(TZ);
  ss.setSpreadsheetLocale('en_GB');

  Object.keys(SHEETS).forEach(function (name) {
    var sh = ss.getSheetByName(name) || ss.insertSheet(name);
    var h = SHEETS[name];
    sh.getRange(1, 1, 1, h.length).setValues([h]).setFontWeight('bold').setBackground('#1F3541').setFontColor('#F5F0E1');
    sh.setFrozenRows(1);
  });
  ['Ventes', 'Lignes', 'Depenses', 'Achats', 'Inventaires', 'Sessions', 'Tiroir'].forEach(function (n) {
    var sh = ss.getSheetByName(n), h = SHEETS[n];
    var c = h.indexOf('Date & heure') + 1, j = h.indexOf('Jour') + 1;
    if (c) sh.getRange(2, c, sh.getMaxRows() - 1, 1).setNumberFormat('dd/mm/yyyy hh:mm');
    if (j) sh.getRange(2, j, sh.getMaxRows() - 1, 1).setNumberFormat('dd/mm/yyyy');
  });
  var cl = ss.getSheetByName('Clotures');
  cl.getRange('C2:D').setNumberFormat('dd/mm/yyyy hh:mm'); cl.getRange('E2:E').setNumberFormat('dd/mm/yyyy');
  var se = ss.getSheetByName('Sessions'); se.getRange('B2:B').setNumberFormat('dd/mm/yyyy hh:mm');

  // Paramètres
  var p = ss.getSheetByName('Parametres') || ss.insertSheet('Parametres');
  if (!p.getRange('B1').getValue()) {
    var token = Utilities.getUuid().replace(/-/g, '').slice(0, 20);
    var mail = Session.getActiveUser().getEmail() || '';
    p.getRange('A1:B6').setValues([
      ['Jeton secret (à copier dans la caisse)', token],
      ['E-mails destinataires (séparés par des virgules)', mail],
      ['Nom de l\'établissement', 'Friends Coffee Shop'],
      ['Seuil d\'alerte écart de caisse (DH)', 20],
      ['Envoyer le mail de clôture (OUI/NON)', 'OUI'],
      ['Dossier Drive des reçus (ID, rempli automatiquement)', '']
    ]);
    p.getRange('A1:A6').setFontWeight('bold');
    p.setColumnWidth(1, 380); p.setColumnWidth(2, 420);
  }

  buildDashboard_();

  // Nettoyage de la feuille par défaut
  var def = ss.getSheetByName('Feuille 1') || ss.getSheetByName('Sheet1') || ss.getSheetByName('Feuille1');
  if (def && ss.getSheets().length > 1) ss.deleteSheet(def);

  ss.setActiveSheet(ss.getSheetByName('Dashboard'));
  ss.moveActiveSheet(1);
  SpreadsheetApp.getUi && safeAlert_('Installation terminée ✅\n\nJeton secret : ' + p.getRange('B1').getValue() +
    '\n\nÉtape suivante : Déployer → Nouveau déploiement → Application Web (Exécuter en tant que : Moi, Accès : Tout le monde).');
}

function safeAlert_(msg) { try { SpreadsheetApp.getUi().alert(msg); } catch (e) { Logger.log(msg); } }

/* ------------------------------------------------------------------ */
/*  RÉCEPTION DES DONNÉES DE LA CAISSE                                 */
/* ------------------------------------------------------------------ */
function doPost(e) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(25000);
    var body = JSON.parse(e.postData.contents);
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var token = String(ss.getSheetByName('Parametres').getRange('B1').getValue());
    if (!token || body.token !== token) return json_({ ok: false, error: 'Jeton invalide' });

    if (body.snapshot) return json_(saveSnapshot_(ss, body.snapshot));
    if (body.action === 'restore') return json_(readSnapshot_(ss));

    var done = [];
    var journal = ss.getSheetByName('Journal');
    (body.events || []).forEach(function (ev) {
      if (ev.type === 'ping') { done.push(ev.id); return; }
      if (alreadyDone_(journal, ev.id)) { done.push(ev.id); return; }
      var h = HANDLERS[ev.type];
      if (!h) throw new Error('Type inconnu : ' + ev.type);
      h(ss, ev.data || {});
      journal.appendRow([ev.id, ev.type, new Date()]);
      done.push(ev.id);
    });
    return json_({ ok: true, done: done, sheet: ss.getName() });
  } catch (err) {
    return json_({ ok: false, error: String(err && err.message || err) });
  } finally {
    try { lock.releaseLock(); } catch (e2) {}
  }
}

function doGet(e) {
  var q = (e && e.parameter) || {};
  if (q.p === 'scan') return scanPage_(q.k || '');
  return json_({ ok: true, app: 'Friends Caisse', sheet: SpreadsheetApp.getActiveSpreadsheet().getName() });
}

function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

function alreadyDone_(sh, id) {
  if (sh.getLastRow() < 2) return false;
  return !!sh.getRange(2, 1, sh.getLastRow() - 1, 1).createTextFinder(String(id)).matchEntireCell(true).findNext();
}

/* Dates : heure locale de la caisse (Maroc), indépendante du fuseau et de la langue du compte Google */
function pad2_(n) { return ('0' + (+n || 0)).slice(-2); }
function dayF_(d) { return Utilities.parseDate(String(d.day) + ' 00:00:00', TZ, 'yyyy-MM-dd HH:mm:ss'); }
function dtF_(d) { return Utilities.parseDate(String(d.day) + ' ' + pad2_(d.h) + ':' + pad2_(d.m) + ':' + pad2_(d.s), TZ, 'yyyy-MM-dd HH:mm:ss'); }

function append_(sh, rows) {
  if (!rows.length) return;
  var start = sh.getLastRow() + 1;
  sh.getRange(start, 1, rows.length, rows[0].length).setValues(rows);
}

var HANDLERS = {
  mailexp: function (ss, d) { sendExpenseMail_(ss, d); },
  session: function (ss, d) {
    append_(ss.getSheetByName('Sessions'), [[d.id, dtF_(d), dayF_(d), d.by, +d.fond || 0, +d.fondPrevu || 0, (+d.fond || 0) - (+d.fondPrevu || 0)]]);
  },

  sale: function (ss, d) {
    append_(ss.getSheetByName('Ventes'), [[d.id, d.no, dtF_(d), dayF_(d), d.h, typeLabel_(d.type), d.table || '', d.serveur || '', d.caissier || '',
      d.subtotal, d.remise || 0, d.motifRemise || '', d.remiseBy || '', d.total, d.especes || 0, d.carte || 0, d.offert || 0, d.motifOffert || '', 'Payé', '', '', d.session || '', d.couverts || '']]);
    append_(ss.getSheetByName('Lignes'), (d.lines || []).map(function (l) {
      return [d.id, d.no, dtF_(d), dayF_(d), d.h, l.code, l.name, l.opt || '', l.cat || '', l.qty, l.price, l.amount, l.offert || 0, l.motif || '', 'Payé'];
    }));
  },

  cancel: function (ss, d) {
    var v = ss.getSheetByName('Ventes');
    var cell = v.getRange('A:A').createTextFinder(String(d.id)).matchEntireCell(true).findNext();
    if (cell) v.getRange(cell.getRow(), 19, 1, 3).setValues([['Annulé', d.motif || '', d.by || '']]);
    var l = ss.getSheetByName('Lignes');
    l.getRange('A:A').createTextFinder(String(d.id)).matchEntireCell(true).findAll().forEach(function (c) { l.getRange(c.getRow(), 15).setValue('Annulé'); });
  },

  expense: function (ss, d) {
    var url = d.photo ? savePhoto_(ss, d.photo, 'Depense_' + d.day + '_' + (d.label || '')) : '';
    append_(ss.getSheetByName('Depenses'), [[d.id, dtF_(d), dayF_(d), d.cat, d.label, d.sup || '', d.amount, d.payer, d.by, d.note || '', url, 'OK', d.session || '']]);
  },

  purchase: function (ss, d) {
    var url = d.photo ? savePhoto_(ss, d.photo, 'Facture_' + d.day + '_' + (d.sup || '')) : '';
    append_(ss.getSheetByName('Depenses'), [[d.id, dtF_(d), dayF_(d), 'Matières premières', d.label, d.sup || '', d.amount, d.payer, d.by,
      (d.lines || []).length + ' article(s)', url, 'OK', d.session || '']]);
    append_(ss.getSheetByName('Achats'), (d.lines || []).map(function (l) {
      return [d.id, dtF_(d), dayF_(d), d.sup || l.sup || '', l.code, l.name, l.cat || '', l.unit, l.qty, l.price, l.amount, d.payer, d.by, 'OK'];
    }));
    // mise à jour du dernier prix
    var m = ss.getSheetByName('Matieres');
    (d.lines || []).forEach(function (l) {
      var c = m.getLastRow() > 1 ? m.getRange(2, 1, m.getLastRow() - 1, 1).createTextFinder(String(l.code)).matchEntireCell(true).findNext() : null;
      if (c) m.getRange(c.getRow(), 6, 1, 3).setValues([[l.price, 'Non', new Date()]]);
      else m.appendRow([l.code, l.cat || '', l.name, l.unit, l.sup || '', l.price, 'Non', new Date()]);
    });
  },

  cancelExpense: function (ss, d) {
    ['Depenses', 'Achats'].forEach(function (n) {
      var sh = ss.getSheetByName(n);
      var col = n === 'Depenses' ? 12 : 14;
      sh.getRange('A:A').createTextFinder(String(d.id)).matchEntireCell(true).findAll().forEach(function (c) {
        sh.getRange(c.getRow(), col).setValue('Annulé – ' + (d.motif || '') + ' (' + (d.by || '') + ')');
      });
    });
  },

  inventory: function (ss, d) {
    var inv = ss.getSheetByName('Inventaires');
    var ach = ss.getSheetByName('Achats');
    var invData = inv.getLastRow() > 1 ? inv.getRange(2, 1, inv.getLastRow() - 1, 9).getValues() : [];
    var achData = ach.getLastRow() > 1 ? ach.getRange(2, 1, ach.getLastRow() - 1, 14).getValues() : [];
    var p = String(d.day).split('-');
    var now = new Date(+p[0], +p[1] - 1, +p[2], +d.h || 0, +d.m || 0, (+d.s || 0) + 1);
    var rows = (d.lines || []).map(function (l) {
      var prev = null, prevDate = null;
      invData.forEach(function (r) { if (r[3] === l.code && (!prevDate || r[1] > prevDate)) { prevDate = r[1]; prev = +r[8] || 0; } });
      var buys = 0;
      achData.forEach(function (r) {
        if (r[4] === l.code && String(r[13]).indexOf('Annulé') !== 0 && (!prevDate || r[1] > prevDate) && r[1] <= now) buys += +r[8] || 0;
      });
      var start = prev === null ? '' : prev;
      var cons = prev === null ? '' : Math.round((prev + buys - l.counted) * 100) / 100;
      return [d.id, dtF_(d), dayF_(d), l.code, l.name, l.unit, start, buys, l.counted, cons, l.price,
        Math.round(l.counted * l.price * 100) / 100, cons === '' ? '' : Math.round(cons * l.price * 100) / 100, d.by];
    });
    append_(inv, rows);
  },

  closure: function (ss, d) {
    var cl = ss.getSheetByName('Clotures');
    if (d.session) {
      var props = PropertiesService.getScriptProperties(), key = 'z_' + d.session;
      if (props.getProperty(key)) return; // ce service est déjà clôturé (autre poste ou renvoi) : pas de doublon
    }
    append_(cl, [[d.id, d.no, dtF_(d.opened), dtF_(d), dayF_(d.opened), d.openedBy, d.closedBy, d.ca, d.tickets, d.panier,
      d.especes, d.carte, d.remises, d.offert, d.annulations, d.annulMontant, d.dep, d.depCaisse, d.fond, d.attendu, d.compte, d.ecart, d.fondLaisse, d.retrait, d.note || '', d.couverts || '']]);
    if (d.session) PropertiesService.getScriptProperties().setProperty('z_' + d.session, String(d.id));
    sendClosureMail_(ss, d);
  },

  drawer: function (ss, d) {
    append_(ss.getSheetByName('Tiroir'), [[dtF_(d), dayF_(d), d.by || '', d.motif || '']]);
  },

  catalog: function (ss, d) {
    var m = ss.getSheetByName('Matieres');
    if (m.getLastRow() > 1) m.getRange(2, 1, m.getLastRow() - 1, 8).clearContent();
    append_(m, (d.mats || []).map(function (x) { return [x.code, x.cat, x.name, x.unit, x.sup, x.price, x.est ? 'Oui' : 'Non', new Date()]; }));
    var pr = ss.getSheetByName('Produits');
    if (pr.getLastRow() > 1) pr.getRange(2, 1, pr.getLastRow() - 1, 5).clearContent();
    append_(pr, (d.prods || []).map(function (x) { return [x.code, x.cat, x.name, x.price, x.active ? 'Oui' : 'Non']; }));
  }
};

function typeLabel_(t) { return t === 'table' ? 'Sur place' : t === 'emporter' ? 'À emporter' : 'Vente directe'; }

function savePhoto_(ss, dataUrl, name) {
  try {
    var p = ss.getSheetByName('Parametres');
    var fid = p.getRange('B6').getValue();
    var folder;
    try { folder = fid ? DriveApp.getFolderById(fid) : null; } catch (e) { folder = null; }
    if (!folder) { folder = DriveApp.createFolder('Friends – reçus et factures'); p.getRange('B6').setValue(folder.getId()); }
    var bytes = Utilities.base64Decode(String(dataUrl).split(',')[1]);
    var f = folder.createFile(Utilities.newBlob(bytes, 'image/jpeg', name.replace(/[^\w\- ]/g, '') + '.jpg'));
    return f.getUrl();
  } catch (e) { return 'Erreur photo : ' + e.message; }
}



/* ------------------------------------------------------------------ */
/*  SAUVEGARDE COMPLÈTE DE LA CAISSE (dernier état + copie par jour)   */
/* ------------------------------------------------------------------ */
var SNAP_CHUNK = 45000;
function snapSheetRead_(sh) {
  if (!sh || sh.getLastRow() < 2) return null;
  var meta = sh.getRange(1, 1, 1, 8).getValues()[0], n = +meta[3] || (sh.getLastRow() - 1);
  var data = sh.getRange(2, 1, n, 1).getValues().map(function (r) { var s = String(r[0]); return s.charAt(0) === '~' ? s.slice(1) : s; }).join('');
  return { at: String(meta[0]), version: String(meta[1]), len: +meta[2], n: n, seq: +meta[4] || 0, device: String(meta[5] || ''), data: data };
}
function saveSnapshot_(ss, snap) {
  var data = String(snap.state || '');
  if (data.length < 1000) return { ok: false, error: 'Sauvegarde vide refusée' };
  var cur = snapSheetRead_(ss.getSheetByName('Sauvegarde'));
  var seq = +snap.seq || 0;
  if (cur && !snap.force) {
    if (seq < cur.seq) return { ok: false, conflict: true, error: 'Sauvegarde plus ancienne que celle du Sheet (refusée)' };
    if (cur.device && snap.device && cur.device !== snap.device && cur.at > String(snap.baseAt || '')) return { ok: false, conflict: true, error: 'Une autre caisse a sauvegardé entre-temps (refusée)' };
  }
  // écriture dans une feuille temporaire, vérification, puis remplacement (jamais de sauvegarde à moitié écrite)
  var tmp = ss.getSheetByName('Sauvegarde_tmp'); if (tmp) ss.deleteSheet(tmp);
  tmp = ss.insertSheet('Sauvegarde_tmp'); tmp.hideSheet();
  var chunks = [];
  for (var i = 0; i < data.length; i += SNAP_CHUNK) chunks.push(['~' + data.slice(i, i + SNAP_CHUNK)]);
  if (tmp.getMaxRows() < chunks.length + 1) tmp.insertRowsAfter(tmp.getMaxRows(), chunks.length + 1 - tmp.getMaxRows());
  tmp.getRange(1, 1, 1, 6).setValues([[String(snap.at || new Date().toISOString()), String(snap.version || ''), data.length, chunks.length, seq, String(snap.device || '')]]);
  tmp.getRange(2, 1, chunks.length, 1).setNumberFormat('@').setValues(chunks);
  SpreadsheetApp.flush();
  var chk = snapSheetRead_(tmp);
  if (!chk || chk.data !== data) { ss.deleteSheet(tmp); return { ok: false, error: 'Vérification de la sauvegarde échouée' }; }
  var old = ss.getSheetByName('Sauvegarde'); if (old) ss.deleteSheet(old);
  tmp.setName('Sauvegarde');
  // copie du jour dans Google Drive : mise à jour au plus toutes les 30 min (60 jours gardés)
  try {
    var props = PropertiesService.getScriptProperties(), day = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd');
    var last = +props.getProperty('snapDriveAt') || 0, fid = props.getProperty('snapDriveFile'), fday = props.getProperty('snapDay');
    if (fday !== day || Date.now() - last > 30 * 60e3) {
      var file = null;
      if (fday === day && fid) { try { file = DriveApp.getFileById(fid); file.setContent(data); } catch (e) { file = null; } }
      if (!file) {
        var folder = backupFolder_(ss);
        file = folder.createFile(Utilities.newBlob(data, 'application/json', 'caisse-friends-' + day + '.json'));
        var files = [], it = folder.getFiles();
        while (it.hasNext()) files.push(it.next());
        files.sort(function (a, b) { return b.getDateCreated() - a.getDateCreated(); });
        files.slice(60).forEach(function (f) { f.setTrashed(true); });
      }
      props.setProperty('snapDriveFile', file.getId()); props.setProperty('snapDay', day); props.setProperty('snapDriveAt', String(Date.now()));
    }
  } catch (e) {}
  return { ok: true, at: snap.at };
}
function readSnapshot_(ss) {
  var cur = snapSheetRead_(ss.getSheetByName('Sauvegarde'));
  if (!cur) return { ok: true, state: null };
  if (cur.len && cur.data.length !== cur.len) return { ok: false, error: 'Sauvegarde incomplète dans le Sheet' };
  return { ok: true, at: cur.at, version: cur.version, seq: cur.seq, state: cur.data };
}
function backupFolder_(ss) {
  var p = ss.getSheetByName('Parametres'), fid = p.getRange('B6').getValue(), root;
  try { root = fid ? DriveApp.getFolderById(fid) : null; } catch (e) { root = null; }
  if (!root) { root = DriveApp.createFolder('Friends – reçus et factures'); p.getRange('B6').setValue(root.getId()); }
  var it = root.getFoldersByName('Sauvegardes caisse');
  return it.hasNext() ? it.next() : root.createFolder('Sauvegardes caisse');
}

/* ------------------------------------------------------------------ */
/*  SCANNER DE FACTURES (page téléphone + IA Claude)                   */
/*  Parametres : B7 = clé API Claude (sk-ant-…), B8 = modèle (option)  */
/*               B9 = lien du scanner (rempli par lienScanner())       */
/* ------------------------------------------------------------------ */
var FACT_HEAD = ['ID', 'Saisie le', 'Date facture', 'Fournisseur', 'N° facture', 'Catégorie', 'Total TTC', 'dont TVA', 'Payé par', 'Saisi par', 'Fichier', 'Nb lignes', 'Statut', 'Note'];
var FLIG_HEAD = ['ID facture', 'Date facture', 'Fournisseur', 'Désignation', 'Quantité', 'Unité', 'Prix unitaire', 'Montant', 'Catégorie'];
var FACT_CATS = ['Matières premières', 'Boissons & sodas', 'Emballages & consommables', 'Produits d\'entretien', 'Gaz & énergie', 'Équipement & réparation', 'Loyer & charges', 'Salaires', 'Marketing', 'Autre'];
var FACT_PAYERS = ['Yassine (perso)', 'Virement / chèque', 'Carte bancaire', 'À payer (crédit fournisseur)', 'Caisse (espèces)'];

function lienScanner() {
  var ss = SpreadsheetApp.getActiveSpreadsheet(), p = ss.getSheetByName('Parametres');
  var url = ScriptApp.getService().getUrl();
  if (!url) throw new Error('Déployez d\'abord le script (Déployer → Gérer les déploiements).');
  var link = url + '?p=scan&k=' + encodeURIComponent(String(p.getRange('B1').getValue()));
  p.getRange('A7:A9').setValues([['Clé API Claude (sk-ant-…) pour lire les factures'], ['Modèle IA (laisser vide = par défaut)'], ['Lien du scanner de factures (à ouvrir sur le téléphone)']]).setFontWeight('bold');
  p.getRange('B9').setValue(link);
  factSheets_(ss);
  Logger.log(link);
  return link;
}

function factSheets_(ss) {
  [['Factures', FACT_HEAD], ['Factures_Lignes', FLIG_HEAD]].forEach(function (x) {
    var sh = ss.getSheetByName(x[0]);
    if (!sh) {
      sh = ss.insertSheet(x[0]);
      sh.getRange(1, 1, 1, x[1].length).setValues([x[1]]).setFontWeight('bold').setBackground('#1F3541').setFontColor('#F5F0E1');
      sh.setFrozenRows(1);
      if (x[0] === 'Factures') { sh.getRange('B2:B').setNumberFormat('dd/mm/yyyy hh:mm'); sh.getRange('C2:C').setNumberFormat('dd/mm/yyyy'); }
      else sh.getRange('B2:B').setNumberFormat('dd/mm/yyyy');
    }
  });
}

function checkK_(k) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var t = String(ss.getSheetByName('Parametres').getRange('B1').getValue());
  if (!t || k !== t) throw new Error('Lien invalide. Demandez le bon lien du scanner.');
  return ss;
}

function scanPage_(k) {
  var ok = true; try { checkK_(k); } catch (e) { ok = false; }
  if (!ok) return HtmlService.createHtmlOutput('<h2 style="font-family:Arial">Lien invalide</h2>');
  var hasAI = !!String(SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Parametres').getRange('B7').getValue()).trim();
  var html = SCAN_HTML.replace('__AI__', function () { return hasAI ? 'true' : 'false'; }).replace('__K__', function () { return JSON.stringify(k); }).replace('__CATS__', function () { return JSON.stringify(FACT_CATS); }).replace('__PAYERS__', function () { return JSON.stringify(FACT_PAYERS); });
  return HtmlService.createHtmlOutput(html).setTitle('Friends — Factures')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1');
}

/* Appelé par la page : lit la facture avec Claude et renvoie les champs */
function analyzeInvoice(k, dataUrl) {
  var ss = checkK_(k), p = ss.getSheetByName('Parametres');
  var key = String(p.getRange('B7').getValue()).trim();
  if (!key) throw new Error('Clé API Claude manquante : collez-la dans Parametres!B7.');
  var model = String(p.getRange('B8').getValue()).trim() || 'claude-sonnet-5-5';
  var m = String(dataUrl).match(/^data:([^;]+);base64,(.*)$/);
  if (!m) throw new Error('Fichier illisible');
  var isPdf = m[1] === 'application/pdf';
  var block = isPdf ? { type: 'document', source: { type: 'base64', media_type: 'application/pdf', data: m[2] } }
                    : { type: 'image', source: { type: 'base64', media_type: m[1], data: m[2] } };
  var prompt = 'Tu es un assistant comptable pour un café-restaurant au Maroc (Friends Coffee Shop, Meknès). ' +
    'Lis cette facture ou ce ticket de caisse et réponds UNIQUEMENT avec un objet JSON valide, sans texte autour, au format :\n' +
    '{"fournisseur":"","date":"AAAA-MM-JJ","numero":"","categorie":"","lignes":[{"designation":"","quantite":0,"unite":"","prix_unitaire":0,"montant":0}],"tva":0,"total":0,"lisible":true,"remarque":""}\n' +
    'Règles : montants en dirhams (nombres, point décimal) ; "total" = montant TTC à payer ; "montant" de chaque ligne = quantité × prix unitaire TTC si possible ; ' +
    'unité courte (kg, L, pièce, boîte, carton, paquet…) ; date au format AAAA-MM-JJ (vide si absente) ; ' +
    '"categorie" parmi : ' + FACT_CATS.join(', ') + ' ; ' +
    'si un champ est illisible laisse-le vide ou à 0 ; "lisible": false si la photo est trop floue ; "remarque" = une phrase courte si quelque chose est douteux (total qui ne correspond pas à la somme des lignes, etc.).';
  var res = UrlFetchApp.fetch('https://api.anthropic.com/v1/messages', {
    method: 'post', contentType: 'application/json', muteHttpExceptions: true,
    headers: { 'x-api-key': key, 'anthropic-version': '2023-06-01' },
    payload: JSON.stringify({ model: model, max_tokens: 4000, messages: [{ role: 'user', content: [block, { type: 'text', text: prompt }] }] })
  });
  var code = res.getResponseCode(), body = res.getContentText();
  if (code !== 200) {
    var msg = body; try { msg = JSON.parse(body).error.message; } catch (e) {}
    if (code === 401) msg = 'Clé API invalide (Parametres!B7).';
    if (/credit/i.test(msg)) msg = 'Crédit API épuisé : rechargez sur console.anthropic.com (Billing).';
    throw new Error('IA : ' + msg);
  }
  var txt = (JSON.parse(body).content || []).map(function (c) { return c.text || ''; }).join('');
  var a = txt.indexOf('{'), b = txt.lastIndexOf('}');
  if (a < 0 || b < a) throw new Error('Réponse IA inattendue, réessayez.');
  var d = JSON.parse(txt.slice(a, b + 1));
  d.lignes = (d.lignes || []).map(function (l) { return { designation: String(l.designation || ''), quantite: +l.quantite || 0, unite: String(l.unite || ''), prix_unitaire: +l.prix_unitaire || 0, montant: +l.montant || 0 }; });
  d.doublon = findDup_(ss, d.fournisseur, d.numero, d.date, d.total);
  return d;
}

function findDup_(ss, sup, num, date, total) {
  var sh = ss.getSheetByName('Factures'); if (!sh || sh.getLastRow() < 2) return '';
  var norm = function (s) { return String(s || '').toLowerCase().replace(/[^a-z0-9]/g, ''); };
  var rows = sh.getRange(2, 1, sh.getLastRow() - 1, 13).getValues();
  for (var i = 0; i < rows.length; i++) {
    var r = rows[i]; if (r[12] === 'Annulée') continue;
    var sameSup = norm(r[3]) && norm(r[3]) === norm(sup);
    if (sameSup && num && norm(r[4]) === norm(num)) return 'Facture n° ' + num + ' de ' + sup + ' déjà enregistrée.';
    var d = r[2] instanceof Date ? Utilities.formatDate(r[2], TZ, 'yyyy-MM-dd') : String(r[2]);
    if (sameSup && date && d === date && Math.abs((+r[6] || 0) - (+total || 0)) < 0.01) return 'Une facture ' + sup + ' du même jour et du même montant existe déjà.';
  }
  return '';
}

/* Appelé par la page : enregistre la facture validée */
function saveInvoice(k, d, dataUrl) {
  var lock = LockService.getScriptLock(); lock.waitLock(25000);
  try {
    var ss = checkK_(k); factSheets_(ss);
    var id = 'F' + Utilities.formatDate(new Date(), TZ, 'yyMMddHHmmss') + Math.floor(Math.random() * 90 + 10);
    var dup = findDup_(ss, d.fournisseur, d.numero, d.date, d.total);
    if (dup && !d.force) return { ok: false, dup: dup };
    var day = /^\d{4}-\d{2}-\d{2}$/.test(d.date || '') ? Utilities.parseDate(d.date + ' 12:00:00', TZ, 'yyyy-MM-dd HH:mm:ss') : new Date();
    var now = new Date();
    var url = saveFile_(ss, dataUrl, (d.date || Utilities.formatDate(now, TZ, 'yyyy-MM-dd')) + ' ' + (d.fournisseur || 'facture') + ' ' + (d.numero || '') + ' ' + id);
    var lignes = (d.lignes || []).filter(function (l) { return String(l.designation).trim() || +l.montant; });
    var total = Math.round((+d.total || 0) * 100) / 100;
    append_(ss.getSheetByName('Factures'), [[id, now, day, d.fournisseur || '', d.numero || '', d.categorie || 'Autre', total, +d.tva || 0, d.payer || '', d.by || '', url, lignes.length, 'OK', d.note || '']]);
    if (lignes.length) append_(ss.getSheetByName('Factures_Lignes'), lignes.map(function (l) {
      return [id, day, d.fournisseur || '', l.designation, +l.quantite || 0, l.unite || '', +l.prix_unitaire || 0, +l.montant || 0, d.categorie || 'Autre'];
    }));
    // Dépense (pour le dashboard et les cumuls de l'e-mail de clôture)
    var dep = ss.getSheetByName('Depenses');
    if (dep) append_(dep, [[id, day, Utilities.parseDate(Utilities.formatDate(day, TZ, 'yyyy-MM-dd') + ' 00:00:00', TZ, 'yyyy-MM-dd HH:mm:ss'), d.categorie || 'Autre',
      'Facture ' + (d.fournisseur || '') + (d.numero ? ' n° ' + d.numero : ''), d.fournisseur || '', total, d.payer || '', d.by || '', 'Scanner factures', url, 'OK', '']]);
    return { ok: true, id: id, url: url };
  } finally { try { lock.releaseLock(); } catch (e) {} }
}

function saveFile_(ss, dataUrl, name) {
  if (!dataUrl) return '';
  try {
    var p = ss.getSheetByName('Parametres'), fid = p.getRange('B6').getValue(), root;
    try { root = fid ? DriveApp.getFolderById(fid) : null; } catch (e) { root = null; }
    if (!root) { root = DriveApp.createFolder('Friends – reçus et factures'); p.getRange('B6').setValue(root.getId()); }
    var month = Utilities.formatDate(new Date(), TZ, 'yyyy-MM');
    var it = root.getFoldersByName('Factures ' + month), folder = it.hasNext() ? it.next() : root.createFolder('Factures ' + month);
    var m = String(dataUrl).match(/^data:([^;]+);base64,(.*)$/);
    var ext = m[1] === 'application/pdf' ? '.pdf' : '.jpg';
    return folder.createFile(Utilities.newBlob(Utilities.base64Decode(m[2]), m[1], name.replace(/[\\/:*?"<>|]/g, ' ').trim() + ext)).getUrl();
  } catch (e) { return 'Erreur fichier : ' + e.message; }
}

/* Appelé par la page : dernières factures */
function listInvoices(k) {
  var ss = checkK_(k), sh = ss.getSheetByName('Factures');
  if (!sh || sh.getLastRow() < 2) return [];
  var n = Math.min(30, sh.getLastRow() - 1);
  return sh.getRange(sh.getLastRow() - n + 1, 1, n, 13).getValues().reverse().map(function (r) {
    return { id: r[0], date: r[2] instanceof Date ? Utilities.formatDate(r[2], TZ, 'dd/MM/yyyy') : String(r[2]), sup: r[3], num: r[4], cat: r[5], total: +r[6] || 0, payer: r[8], by: r[9], url: r[10], statut: r[12] };
  });
}

/* ------------------------------------------------------------------ */
/*  MAIL DE CLÔTURE                                                    */
/* ------------------------------------------------------------------ */
function sendClosureMail_(ss, d) {
  var p = ss.getSheetByName('Parametres');
  if (String(p.getRange('B5').getValue()).toUpperCase() === 'NON') return;
  var to = String(p.getRange('B2').getValue()).trim();
  if (!to) return;
  var shop = p.getRange('B3').getValue() || d.shop || 'Friends';
  var seuil = +p.getRange('B4').getValue() || +d.seuil || 20;
  var f = function (n) { return (Math.round((+n || 0) * 100) / 100).toFixed(2).replace('.', ',').replace(/\B(?=(\d{3})+(?!\d),)/g, ' '); };
  var bad = Math.abs(+d.ecart || 0) > seuil;
  var row = function (a, b, strong) { return '<tr><td style="padding:6px 10px;border-bottom:1px solid #eee">' + a + '</td><td style="padding:6px 10px;border-bottom:1px solid #eee;text-align:right' + (strong ? ';font-weight:bold' : '') + '">' + b + '</td></tr>'; };
  var table = function (title, rows) { return '<h3 style="margin:22px 0 6px;color:#1F3541;font-size:15px">' + title + '</h3><table style="border-collapse:collapse;width:100%;font-size:14px">' + (rows || '<tr><td style="color:#888;padding:6px 10px">Aucun</td></tr>') + '</table>'; };
  var esc = function (s) { return String(s == null ? '' : s).replace(/[&<>]/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;' }[c]; }); };

  var sec = function (n, title, total) {
    return '<div style="margin:28px 0 4px;background:#1F3541;color:#F5F0E1;padding:10px 14px;border-radius:8px;font-size:14px;font-weight:bold;letter-spacing:1px">' +
      n + ' · ' + title + (total != null ? '<span style="float:right">' + total + '</span>' : '') + '</div>';
  };
  var auto = !!d.auto;
  var ecartBox = auto
    ? '<div style="background:#FFF4D6;padding:14px 20px;font-size:15px"><b>Clôture automatique</b> à ' + pad_(d.h) + ':' + pad_(d.m) + ' — espèces <b>non comptées</b> : l\'écart de caisse n\'a pas été vérifié.</div>'
    : '<div style="background:' + (bad ? '#FCE6E1' : '#E3F2EA') + ';padding:14px 20px;font-size:15px"><b>Écart de caisse : ' + (d.ecart > 0 ? '+' : '') + f(d.ecart) + ' DH</b> ' +
      (bad ? '⚠ au-delà du seuil de ' + f(seuil) + ' DH' : '✓ dans la tolérance') + (d.note ? '<br>Commentaire : ' + esc(d.note) : '') + '</div>';
  var J = d.journal || [], DJ = d.depJournal || [];
  var sub = function (t) { return '<div style="margin:16px 0 4px;font-size:13px;font-weight:bold;color:#6B7C84;text-transform:uppercase;letter-spacing:1px">' + t + '</div>'; };
  var tbl = function (rows) { return '<table style="border-collapse:collapse;width:100%;font-size:14px">' + (rows || '<tr><td style="color:#888;padding:6px 10px">Aucun</td></tr>') + '</table>'; };
  var html = '<div style="font-family:Arial,sans-serif;max-width:680px;color:#1F3541">' +
    '<div style="background:#1F3541;color:#F5F0E1;padding:18px 20px;border-radius:12px 12px 0 0"><div style="font-size:13px;letter-spacing:2px">' + esc(shop).toUpperCase() + ' — CLÔTURE Z N°' + d.no + '</div>' +
    '<div style="font-size:30px;font-weight:bold;margin-top:6px">' + f(d.ca) + ' DH</div><div style="font-size:13px;opacity:.8">' + d.tickets + ' tickets · ' +
    esc(String(d.opened.day).split('-').reverse().join('/')) + ' ' + pad_(d.opened.h) + ':' + pad_(d.opened.m) + ' → ' + pad_(d.h) + ':' + pad_(d.m) + '</div></div>' +
    ecartBox +
    '<div style="padding:4px 20px 20px;background:#FFFDF7;border-radius:0 0 12px 12px">' +
    sec('1', 'TABLEAU DE BORD') + kpiBlock_(ss, d, f) +
    sec('2', 'JOURNAL DE CAISSE', f(d.attendu) + ' DH attendus') +
    tbl(row('Fond d\'ouverture', f(d.fond)) + row('+ Ventes espèces', f(d.especes)) + row('− Dépenses payées par la caisse', f(d.depCaisse)) +
      row('= Espèces attendues', f(d.attendu), true) + (auto ? row('Espèces comptées', 'non comptées', true) : row('Espèces comptées', f(d.compte), true) + row('Écart', (d.ecart > 0 ? '+' : '') + f(d.ecart), true)) +
      row('Carte (TPE)', f(d.carte)) + row('Fond laissé pour demain', f(d.fondLaisse)) + row(auto ? 'Espèces à retirer (théorique)' : 'Espèces retirées', f(d.retrait))) +
    sec('3', 'JOURNAL DES VENTES', f(d.ca) + ' DH') +
    sub('Tickets (' + J.length + ')') + tbl(J.map(function (x) { return row((x.annule ? '<s>' : '') + x.hm + ' · ' + esc(x.modes) + ' <span style="color:#888">— ' + esc(x.items) + '</span>' + (x.annule ? '</s> <b style="color:#E35A45">annulé</b>' : ''), x.annule ? '(' + f(x.total) + ')' : f(x.total)); }).join('') +
      (J.length ? row('TOTAL VENTES', f(d.ca) + ' DH', true) : '')) +
    sub('Par mode de paiement') + tbl(row('Espèces', f(d.especes)) + row('Carte', f(d.carte))) +
    (function () {
      var D = d.dash;
      var bar = function (pct, col) { return '<div style="background:#EFE7D6;height:9px;border-radius:5px;width:100%"><div style="width:' + Math.max(1, Math.round(pct)) + '%;height:9px;border-radius:5px;background:' + (col || '#2E8B8B') + '"></div></div>'; };
      var brow = function (label, pct, col, right, sub2) { return '<tr><td style="padding:6px 8px;border-bottom:1px solid #eee;width:38%">' + label + '</td><td style="padding:6px 8px;border-bottom:1px solid #eee;width:32%">' + bar(pct, col) + '</td><td style="padding:6px 8px;border-bottom:1px solid #eee;text-align:right;color:#6B7C84;white-space:nowrap">' + (sub2 || '') + '</td><td style="padding:6px 8px;border-bottom:1px solid #eee;text-align:right;font-weight:bold;white-space:nowrap">' + right + '</td></tr>'; };
      var T = function (rows) { return '<table style="border-collapse:collapse;width:100%;font-size:14px">' + rows + '</table>'; };
      if (!D) return sub('Par catégorie') + tbl((d.cats || []).sort(function (a, b) { return b.amount - a.amount; }).map(function (x) { return row(esc(x.name) + ' (' + x.qty + ')', f(x.amount)); }).join(''));
      var ca = +d.ca || 1, out = '';
      var cats = (D.cats || []).sort(function (a, b) { return b.amount - a.amount; }), mx = cats.length ? cats[0].amount || 1 : 1;
      out += sub('Par catégorie') + T(cats.map(function (x) { return brow(esc(x.name), x.amount / mx * 100, x.color, f(x.amount), x.qty + ' art. · ' + Math.round(x.amount / ca * 100) + ' %'); }).join('') || '<tr><td style="color:#888;padding:6px">Aucune</td></tr>');
      var GC = { 'Boissons': '#2F6F8F', 'Salé': '#E35A45', 'Sucré': '#C9A227', 'Extras': '#6B7C84' };
      var gr = (D.groups || []).sort(function (a, b) { return b.amount - a.amount; }), gt = gr.reduce(function (a, x) { return a + x.amount; }, 0) || 1;
      out += sub('Par famille') + T(gr.map(function (x) { return brow(esc(x.name), x.amount / gt * 100, GC[x.name] || '#999', Math.round(x.amount / gt * 100) + ' %', x.qty + ' art. · ' + f(x.amount) + ' DH'); }).join(''));
      var hs = D.hours || [], mh = Math.max.apply(null, hs.map(function (x) { return x.ca; }).concat([1])), pk = hs.slice().sort(function (a, b) { return b.ca - a.ca; })[0];
      out += sub('Ventes par heure' + (pk ? ' — heure de pointe : ' + pk.h + 'h' : '')) + T(hs.map(function (x) { return brow(x.h + 'h – ' + (x.h + 1) + 'h', x.ca / mh * 100, '#E35A45', f(x.ca), x.n + ' ticket(s)'); }).join(''));
      var pr = D.prods || [], mq = pr.length ? pr[0].qty || 1 : 1;
      out += sub('Top 10 produits') + T(pr.map(function (x, i) { return brow((i + 1) + '. ' + esc(x.name), x.qty / mq * 100, '#2E8B8B', f(x.amount), '× ' + x.qty); }).join(''));
      if ((D.opts || []).length) out += sub('Choix les plus demandés') + tbl(D.opts.map(function (x) { return row(esc(x.name), '× ' + x.qty); }).join(''));
      if ((D.unsold || []).length) out += sub('Pas vendus aujourd\'hui (' + D.unsold.length + ')') + '<div style="font-size:13px;color:#6B7C84;line-height:1.6">' + D.unsold.map(esc).join(' · ') + '</div>';
      return out;
    })() +
    sub('Remises (' + f(d.remises) + ' DH) et offerts (' + f(d.offert) + ' DH)') + tbl(
      (d.remList || []).map(function (x) { return row('Remise ticket ' + x.no + ' — ' + esc(x.motif) + ' <span style="color:#888">(' + esc(x.by) + ')</span>', f(x.amount)); }).join('') +
      (d.offList || []).map(function (x) { return row('Offert ticket ' + x.no + ' — ' + esc(x.motif), f(x.amount)); }).join('')) +
    sub('Annulations (' + (d.annulations || 0) + ')') + tbl((d.cancelled || []).map(function (x) { return row('Ticket ' + x.no + ' — ' + esc(x.motif) + ' <span style="color:#888">(' + esc(x.by) + ')</span>', f(x.total)); }).join('')) +
    (d.pending && d.pending.length ? sub('Commandes en attente non encaissées (' + d.pending.length + ')') + tbl(d.pending.map(function (x) { return row(esc(x.label), f(x.total)); }).join('')) : '') +
    sec('4', 'JOURNAL DES DÉPENSES', f(d.dep) + ' DH') +
    sub('Dépenses (' + DJ.filter(function (x) { return !x.annule; }).length + ')') + tbl(DJ.map(function (x) { return row((x.annule ? '<s>' : '') + x.hm + ' · ' + esc(x.cat) + ' — ' + esc(x.label) + (x.sup ? ' (' + esc(x.sup) + ')' : '') + ' <span style="color:#888">' + esc(x.payer) + ', ' + esc(x.by) + '</span>' + (x.annule ? '</s> <b style="color:#E35A45">annulée</b>' : ''), x.annule ? '(' + f(x.amount) + ')' : f(x.amount)); }).join('') +
      (DJ.length ? row('TOTAL DÉPENSES', f(d.dep) + ' DH', true) : '')) +
    (function () { var c = {}, py = {}; DJ.forEach(function (x) { if (x.annule) return; c[x.cat] = (c[x.cat] || 0) + x.amount; py[x.payer] = (py[x.payer] || 0) + x.amount; });
      var kv = function (o) { return Object.keys(o).sort(function (a, b) { return o[b] - o[a]; }).map(function (k) { return row(esc(k), f(o[k])); }).join(''); };
      return DJ.length ? sub('Par catégorie') + tbl(kv(c)) + sub('Par mode de paiement') + tbl(kv(py)) : ''; })() +
    '<p style="margin-top:22px;font-size:13px"><a href="' + ss.getUrl() + '" style="color:#E35A45;font-weight:bold">Ouvrir le dashboard complet →</a></p>' +
    '<p style="font-size:12px;color:#888">Ouvert par ' + esc(d.openedBy) + ' · clôturé par ' + esc(d.closedBy) + '</p></div></div>';

  MailApp.sendEmail({
    to: to,
    subject: (auto ? '⏱ ' : bad ? '⚠ ' : '') + shop + ' — Z n°' + d.no + ' du ' + d.day.split('-').reverse().join('/') + ' : ' + f(d.ca) + ' DH' + (auto ? ' (clôture auto)' : ' (écart ' + (d.ecart > 0 ? '+' : '') + f(d.ecart) + ')'),
    htmlBody: html,
    name: shop + ' Caisse'
  });
}
/* Tableau de bord KPI dans l'e-mail de clôture */
function periodStats_(ss, from, to) {
  var o = { ca: 0, nb: 0, dep: 0, days: {} };
  var v = ss.getSheetByName('Ventes'), dp = ss.getSheetByName('Depenses');
  var inR = function (x) { x = x instanceof Date ? x : new Date(x); return !isNaN(x) && x >= from && x <= to; };
  if (v && v.getLastRow() > 1) v.getRange(2, 1, v.getLastRow() - 1, 19).getValues().forEach(function (r) {
    if (r[18] === 'Payé' && inR(r[3])) { o.ca += +r[13] || 0; o.nb++; o.days[String(r[3])] = 1; }
  });
  if (dp && dp.getLastRow() > 1) dp.getRange(2, 1, dp.getLastRow() - 1, 12).getValues().forEach(function (r) {
    if (r[11] === 'OK' && inR(r[2])) o.dep += +r[6] || 0;
  });
  o.nbDays = Object.keys(o.days).length;
  return o;
}
function kpiBlock_(ss, d, f) {
  var card = function (label, val, sub, color) {
    return '<td style="width:25%;padding:5px;vertical-align:top"><div style="background:#fff;border:1px solid #EADFC8;border-radius:10px;padding:10px 12px">' +
      '<div style="font-size:11px;letter-spacing:1px;color:#6B7C84;text-transform:uppercase">' + label + '</div>' +
      '<div style="font-size:20px;font-weight:bold;color:' + (color || '#1F3541') + ';margin-top:4px">' + val + '</div>' +
      (sub ? '<div style="font-size:11px;color:#6B7C84;margin-top:2px">' + sub + '</div>' : '') + '</div></td>';
  };
  var rowK = function (cells) { return '<table style="width:100%;border-collapse:collapse;margin:0 -5px"><tr>' + cells.join('') + '</tr></table>'; };
  var h3 = function (t) { return '<h3 style="margin:22px 0 8px;color:#1F3541;font-size:15px">' + t + '</h3>'; };
  var res = (+d.ca || 0) - (+d.dep || 0);
  var html = h3('Ce service') +
    rowK([card('Chiffre d\'affaires', f(d.ca) + ' DH', d.tickets + ' tickets'), card('Panier moyen', f(d.panier) + ' DH'),
      card('Dépenses', f(d.dep) + ' DH', 'dont caisse ' + f(d.depCaisse)), card('Résultat', f(res) + ' DH', 'CA − dépenses', res < 0 ? '#C0392B' : '#1E7B4F')]) +
    (function () {
      var cm = d.dash && d.dash.cmp; if (!cm || (!cm.same && !cm.avg7)) return '';
      var dl = function (cur, ref) { if (!ref) return '—'; var x = Math.round((cur - ref) / ref * 100); return '<b style="color:' + (x >= 0 ? '#1E7B4F' : '#C0392B') + '">' + (x >= 0 ? '▲ +' : '▼ ') + x + ' %</b>'; };
      var line = function (lab, cur, a, b) { return '<tr><td style="padding:5px 8px;border-bottom:1px solid #eee">' + lab + '</td><td style="padding:5px 8px;border-bottom:1px solid #eee;text-align:right">' + dl(cur, a) + '</td><td style="padding:5px 8px;border-bottom:1px solid #eee;text-align:right">' + dl(cur, b) + '</td></tr>'; };
      return '<table style="width:100%;border-collapse:collapse;font-size:13px;margin:6px 0 4px"><tr style="color:#6B7C84"><td style="padding:5px 8px">Comparaison</td><td style="padding:5px 8px;text-align:right">vs ' + cm.day + ' dernier</td><td style="padding:5px 8px;text-align:right">vs moyenne 7 services</td></tr>' +
        line('Chiffre d\'affaires', +d.ca, cm.same && cm.same.ca, cm.avg7 && cm.avg7.ca) + line('Tickets', +d.tickets, cm.same && cm.same.count, cm.avg7 && cm.avg7.count) + line('Panier moyen', +d.panier, cm.same && cm.same.avg, cm.avg7 && cm.avg7.avg) + '</table>';
    })() +
    rowK([card('Espèces', f(d.especes) + ' DH'), card('Carte', f(d.carte) + ' DH'),
      card('Remises + offerts', f((+d.remises || 0) + (+d.offert || 0)) + ' DH'), card('Annulations', String(d.annulations || 0), f(d.annulMontant) + ' DH')]);
  try {
    var day = String(d.day).split('-'); var y = +day[0], m = +day[1] - 1, dd = +day[2];
    var end = new Date(y, m, dd, 23, 59, 59);
    var M = periodStats_(ss, new Date(y, m, 1), end);
    var wd = (new Date(y, m, dd).getDay() + 6) % 7; var W = periodStats_(ss, new Date(y, m, dd - wd), end);
    var P = periodStats_(ss, new Date(y, m - 1, 1), new Date(y, m - 1, Math.min(dd, new Date(y, m, 0).getDate()), 23, 59, 59));
    var evo = P.ca ? Math.round((M.ca - P.ca) / P.ca * 100) : null;
    var mois = ['janvier', 'février', 'mars', 'avril', 'mai', 'juin', 'juillet', 'août', 'septembre', 'octobre', 'novembre', 'décembre'][m];
    html += h3('Cumul de la semaine et du mois de ' + mois) +
      rowK([card('CA semaine', f(W.ca) + ' DH', W.nb + ' tickets'), card('Dépenses semaine', f(W.dep) + ' DH'),
        card('CA du mois', f(M.ca) + ' DH', evo === null ? M.nb + ' tickets' : (evo >= 0 ? '+' : '') + evo + ' % vs mois dernier à date', evo !== null && evo < 0 ? '#C0392B' : null),
        card('Dépenses du mois', f(M.dep) + ' DH')]) +
      rowK([card('Résultat du mois', f(M.ca - M.dep) + ' DH', 'CA − dépenses', M.ca - M.dep < 0 ? '#C0392B' : '#1E7B4F'),
        card('CA moyen / jour', f(M.nbDays ? M.ca / M.nbDays : 0) + ' DH', M.nbDays + ' jour(s) d\'ouverture'),
        card('Panier moyen mois', f(M.nb ? M.ca / M.nb : 0) + ' DH'), card('Tickets du mois', String(M.nb))]);
  } catch (e) { html += '<p style="color:#888;font-size:12px">Cumuls indisponibles : ' + e + '</p>'; }
  return html;
}

function sendExpenseMail_(ss, d) {
  var p = ss.getSheetByName('Parametres');
  var to = String(p.getRange('B2').getValue()).trim();
  if (!to) throw new Error('Aucune adresse e-mail dans Parametres!B2');
  var shop = p.getRange('B3').getValue() || d.shop || 'Friends';
  var f = function (n) { return (Math.round((+n || 0) * 100) / 100).toFixed(2).replace('.', ',').replace(/\B(?=(\d{3})+(?!\d),)/g, ' '); };
  var esc = function (s) { return String(s == null ? '' : s).replace(/[&<>]/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;' }[c]; }); };
  var fr = function (x) { return String(x).split('-').reverse().join('/'); };
  var td = 'padding:6px 10px;border-bottom:1px solid #eee';
  var kv = function (o) { return Object.keys(o || {}).sort(function (a, b) { return o[b] - o[a]; }).filter(function (k) { return k !== '—'; }).map(function (k) { return '<tr><td style="' + td + '">' + esc(k) + '</td><td style="' + td + ';text-align:right">' + f(o[k]) + '</td></tr>'; }).join('') || '<tr><td style="' + td + ';color:#888">—</td></tr>'; };
  var h3 = function (t) { return '<h3 style="margin:22px 0 6px;color:#1F3541;font-size:15px">' + t + '</h3>'; };
  var rows = (d.rows || []).map(function (x) {
    return '<tr' + (x.annule ? ' style="color:#aaa;text-decoration:line-through"' : '') + '><td style="' + td + '">' + x.d + ' ' + x.h + '</td><td style="' + td + '">' + esc(x.cat) + '</td><td style="' + td + '">' + esc(x.label) + '</td><td style="' + td + '">' + esc(x.sup) + '</td><td style="' + td + '">' + esc(x.payer) + '</td><td style="' + td + ';text-align:right;font-weight:bold">' + f(x.amount) + '</td></tr>';
  }).join('');
  var html = '<div style="font-family:Arial,sans-serif;max-width:760px;color:#1F3541">' +
    '<div style="background:#1F3541;color:#F5F0E1;padding:18px 20px;border-radius:12px 12px 0 0"><div style="font-size:13px;letter-spacing:2px">' + esc(shop).toUpperCase() + ' — JOURNAL DES DÉPENSES</div>' +
    '<div style="font-size:30px;font-weight:bold;margin-top:6px">' + f(d.total) + ' DH</div><div style="font-size:13px;opacity:.8">' + d.n + ' dépense(s) · du ' + fr(d.from) + ' au ' + fr(d.to) + (d.q ? ' · recherche « ' + esc(d.q) + ' »' : '') + '</div></div>' +
    '<div style="padding:4px 20px 20px;background:#FFFDF7;border-radius:0 0 12px 12px">' +
    h3('Par mode de paiement') + '<table style="border-collapse:collapse;width:100%;font-size:14px">' + kv(d.payers) + '</table>' +
    h3('Par catégorie') + '<table style="border-collapse:collapse;width:100%;font-size:14px">' + kv(d.cats) + '</table>' +
    h3('Par fournisseur') + '<table style="border-collapse:collapse;width:100%;font-size:14px">' + kv(d.sups) + '</table>' +
    h3('Détail') + '<table style="border-collapse:collapse;width:100%;font-size:13px"><tr style="background:#F5F0E1"><th style="' + td + ';text-align:left">Date</th><th style="' + td + ';text-align:left">Catégorie</th><th style="' + td + ';text-align:left">Libellé</th><th style="' + td + ';text-align:left">Fournisseur</th><th style="' + td + ';text-align:left">Payé par</th><th style="' + td + ';text-align:right">Montant</th></tr>' + (rows || '<tr><td style="' + td + ';color:#888" colspan="6">Aucune dépense</td></tr>') + '</table>' +
    '</div></div>';
  var csv = [['Date', 'Heure', 'Catégorie', 'Libellé', 'Fournisseur', 'Payé par', 'Saisi par', 'Montant', 'Statut']].concat((d.rows || []).map(function (x) {
    return [x.d, x.h, x.cat, x.label, x.sup, x.payer, x.by, String(x.amount).replace('.', ','), x.annule ? 'Annulée' : 'OK'];
  })).map(function (r) { return r.map(function (v) { return '"' + String(v == null ? '' : v).replace(/"/g, '""') + '"'; }).join(';'); }).join('\r\n');
  MailApp.sendEmail({
    to: to,
    subject: shop + ' — Dépenses du ' + fr(d.from) + ' au ' + fr(d.to) + ' : ' + f(d.total) + ' DH',
    htmlBody: html,
    name: shop + ' Caisse',
    attachments: [Utilities.newBlob('\ufeff' + csv, 'text/csv', 'depenses_' + d.from + '_' + d.to + '.csv')]
  });
}
function pad_(n) { return ('0' + (+n || 0)).slice(-2); }

/* ------------------------------------------------------------------ */
/*  DASHBOARD                                                          */
/* ------------------------------------------------------------------ */
function buildDashboard_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName('Dashboard') || ss.insertSheet('Dashboard');
  sh.clear(); sh.getCharts().forEach(function (c) { sh.removeChart(c); });
  sh.setHiddenGridlines(true);
  var M0 = 'EOMONTH(TODAY(),-1)+1', W0 = 'TODAY()-WEEKDAY(TODAY(),2)+1', PM0 = 'EOMONTH(TODAY(),-2)+1', PM1 = 'EOMONTH(TODAY(),-1)';
  var ca = function (from, to) { return 'SUMIFS(Ventes!N:N,Ventes!S:S,"Payé",Ventes!D:D,">="&' + from + (to ? ',Ventes!D:D,"<="&' + to : '') + ')'; };
  var nb = function (from, to) { return 'COUNTIFS(Ventes!S:S,"Payé",Ventes!D:D,">="&' + from + (to ? ',Ventes!D:D,"<="&' + to : '') + ')'; };
  var dep = function (from, to) { return 'SUMIFS(Depenses!G:G,Depenses!L:L,"OK",Depenses!C:C,">="&' + from + (to ? ',Depenses!C:C,"<="&' + to : '') + ')'; };

  sh.getRange('A1').setValue('FRIENDS — TABLEAU DE BORD').setFontSize(18).setFontWeight('bold').setFontColor('#1F3541');
  sh.getRange('A2').setValue('Mis à jour en direct à chaque vente. Montants en DH.').setFontColor('#6B7C84');

  var kpi = [
    ['', 'Aujourd\'hui', 'Cette semaine', 'Ce mois', 'Mois dernier'],
    ['Chiffre d\'affaires (DH)', '=' + ca('TODAY()', 'TODAY()'), '=' + ca(W0), '=' + ca(M0), '=' + ca(PM0, PM1)],
    ['Tickets', '=' + nb('TODAY()', 'TODAY()'), '=' + nb(W0), '=' + nb(M0), '=' + nb(PM0, PM1)],
    ['Panier moyen (DH)', '=IFERROR(B5/B6,0)', '=IFERROR(C5/C6,0)', '=IFERROR(D5/D6,0)', '=IFERROR(E5/E6,0)'],
    ['Dépenses & achats (DH)', '=' + dep('TODAY()', 'TODAY()'), '=' + dep(W0), '=' + dep(M0), '=' + dep(PM0, PM1)],
    ['Résultat (CA − dépenses)', '=B5-B8', '=C5-C8', '=D5-D8', '=E5-E8'],
    ['Espèces encaissées', '=SUMIFS(Ventes!O:O,Ventes!S:S,"Payé",Ventes!D:D,TODAY())', '=SUMIFS(Ventes!O:O,Ventes!S:S,"Payé",Ventes!D:D,">="&' + W0 + ')', '=SUMIFS(Ventes!O:O,Ventes!S:S,"Payé",Ventes!D:D,">="&' + M0 + ')', '=SUMIFS(Ventes!O:O,Ventes!S:S,"Payé",Ventes!D:D,">="&' + PM0 + ',Ventes!D:D,"<="&' + PM1 + ')'],
    ['Carte encaissée', '=SUMIFS(Ventes!P:P,Ventes!S:S,"Payé",Ventes!D:D,TODAY())', '=SUMIFS(Ventes!P:P,Ventes!S:S,"Payé",Ventes!D:D,">="&' + W0 + ')', '=SUMIFS(Ventes!P:P,Ventes!S:S,"Payé",Ventes!D:D,">="&' + M0 + ')', '=SUMIFS(Ventes!P:P,Ventes!S:S,"Payé",Ventes!D:D,">="&' + PM0 + ',Ventes!D:D,"<="&' + PM1 + ')'],
    ['Remises accordées', '=SUMIFS(Ventes!K:K,Ventes!S:S,"Payé",Ventes!D:D,TODAY())', '=SUMIFS(Ventes!K:K,Ventes!S:S,"Payé",Ventes!D:D,">="&' + W0 + ')', '=SUMIFS(Ventes!K:K,Ventes!S:S,"Payé",Ventes!D:D,">="&' + M0 + ')', '=SUMIFS(Ventes!K:K,Ventes!S:S,"Payé",Ventes!D:D,">="&' + PM0 + ',Ventes!D:D,"<="&' + PM1 + ')'],
    ['Offerts', '=SUMIFS(Ventes!Q:Q,Ventes!S:S,"Payé",Ventes!D:D,TODAY())', '=SUMIFS(Ventes!Q:Q,Ventes!S:S,"Payé",Ventes!D:D,">="&' + W0 + ')', '=SUMIFS(Ventes!Q:Q,Ventes!S:S,"Payé",Ventes!D:D,">="&' + M0 + ')', '=SUMIFS(Ventes!Q:Q,Ventes!S:S,"Payé",Ventes!D:D,">="&' + PM0 + ',Ventes!D:D,"<="&' + PM1 + ')'],
    ['Tickets annulés', '=COUNTIFS(Ventes!S:S,"Annulé",Ventes!D:D,TODAY())', '=COUNTIFS(Ventes!S:S,"Annulé",Ventes!D:D,">="&' + W0 + ')', '=COUNTIFS(Ventes!S:S,"Annulé",Ventes!D:D,">="&' + M0 + ')', '=COUNTIFS(Ventes!S:S,"Annulé",Ventes!D:D,">="&' + PM0 + ',Ventes!D:D,"<="&' + PM1 + ')'],
    ['Écart de caisse cumulé', '=SUMIFS(Clotures!V:V,Clotures!E:E,TODAY())', '=SUMIFS(Clotures!V:V,Clotures!E:E,">="&' + W0 + ')', '=SUMIFS(Clotures!V:V,Clotures!E:E,">="&' + M0 + ')', '=SUMIFS(Clotures!V:V,Clotures!E:E,">="&' + PM0 + ',Clotures!E:E,"<="&' + PM1 + ')'],
    ['Avances Yassine (à rembourser)', '=SUMIFS(Depenses!G:G,Depenses!L:L,"OK",Depenses!H:H,"Avance Yassine",Depenses!C:C,TODAY())', '=SUMIFS(Depenses!G:G,Depenses!L:L,"OK",Depenses!H:H,"Avance Yassine",Depenses!C:C,">="&' + W0 + ')', '=SUMIFS(Depenses!G:G,Depenses!L:L,"OK",Depenses!H:H,"Avance Yassine",Depenses!C:C,">="&' + M0 + ')', '=SUMIFS(Depenses!G:G,Depenses!L:L,"OK",Depenses!H:H,"Avance Yassine",Depenses!C:C,">="&' + PM0 + ',Depenses!C:C,"<="&' + PM1 + ')'],
    ['Évolution CA vs mois dernier', '', '', '=IFERROR(D5/(E5*DAY(TODAY())/DAY(EOMONTH(TODAY(),-1)))-1,"")', '']
  ];
  // Libellés en valeurs, formules via setFormulas (syntaxe anglaise acceptée quelle que soit la langue du fichier)
  sh.getRange(4, 1, kpi.length, 5).setValues(kpi.map(function (r, i) { return i === 0 ? r : [r[0], '', '', '', '']; }));
  sh.getRange(5, 2, kpi.length - 1, 4).setFormulas(kpi.slice(1).map(function (r) { return r.slice(1); }));
  sh.getRange('A4:E4').setFontWeight('bold').setBackground('#1F3541').setFontColor('#F5F0E1');
  sh.getRange('A5:A17').setFontWeight('bold');
  sh.getRange('B5:E17').setNumberFormat('#,##0.00');
  sh.getRange('B6:E6').setNumberFormat('0'); sh.getRange('B14:E14').setNumberFormat('0');
  sh.getRange('D17').setNumberFormat('+0%;-0%');
  sh.getRange('A5:E5').setBackground('#F5F0E1').setFontSize(13);
  sh.getRange('A9:E9').setBackground('#E3F2EA').setFontWeight('bold');
  var rule1 = SpreadsheetApp.newConditionalFormatRule().whenNumberLessThan(0).setFontColor('#C9452F').setRanges([sh.getRange('B9:E9'), sh.getRange('B15:E15')]).build();
  sh.setConditionalFormatRules([rule1]);
  sh.getRange('A18').setValue('« Évolution » compare le CA du mois en cours au mois dernier, ramené au même nombre de jours.').setFontColor('#6B7C84').setFontSize(9);

  var sec = function (cell, title) { sh.getRange(cell).setValue(title).setFontWeight('bold').setFontColor('#E35A45').setFontSize(12); };
  var ql = function (x) { return 'YEAR(' + x + ')&"-"&TEXT(MONTH(' + x + '),"00")&"-"&TEXT(DAY(' + x + '),"00")'; };
  var d0 = ql(M0);

  sec('A20', 'TOP 10 PRODUITS DU MOIS');
  sh.getRange('A21').setFormula('=IFERROR(QUERY(Lignes!A:O,"select G, sum(J), sum(L) where O = \'Payé\' and D >= date \'"&' + d0 + '&"\' group by G order by sum(L) desc limit 10 label G \'Produit\', sum(J) \'Qté\', sum(L) \'CA\'",1),"Pas encore de ventes")');

  sec('E20', 'CA PAR CATÉGORIE (MOIS)');
  sh.getRange('E21').setFormula('=IFERROR(QUERY(Lignes!A:O,"select I, sum(J), sum(L) where O = \'Payé\' and D >= date \'"&' + d0 + '&"\' group by I order by sum(L) desc label I \'Catégorie\', sum(J) \'Qté\', sum(L) \'CA\'",1),"—")');

  sec('I20', 'HEURES DE POINTE (MOIS)');
  sh.getRange('I21').setFormula('=IFERROR(QUERY(Ventes!A:V,"select E, count(A), sum(N) where S = \'Payé\' and D >= date \'"&' + d0 + '&"\' group by E order by E label E \'Heure\', count(A) \'Tickets\', sum(N) \'CA\'",1),"—")');

  sec('A35', 'CA DES 30 DERNIERS JOURS');
  sh.getRange('A36').setFormula('=IFERROR(QUERY(Ventes!A:V,"select D, sum(N), count(A) where S = \'Payé\' and D >= date \'"&' + ql('TODAY()-29') + '&"\' group by D order by D label D \'Jour\', sum(N) \'CA\', count(A) \'Tickets\'",1),"—")');

  sec('E35', 'DÉPENSES PAR CATÉGORIE (MOIS)');
  sh.getRange('E36').setFormula('=IFERROR(QUERY(Depenses!A:M,"select D, sum(G) where L = \'OK\' and C >= date \'"&' + d0 + '&"\' group by D order by sum(G) desc label D \'Catégorie\', sum(G) \'Montant\'",1),"—")');

  sec('I35', 'DERNIÈRES CLÔTURES');
  sh.getRange('I36').setFormula('=IFERROR(QUERY(Clotures!A:Y,"select B, E, H, I, V, G where B is not null order by D desc limit 10 label B \'Z\', E \'Jour\', H \'CA\', I \'Tickets\', V \'Écart\', G \'Par\'",1),"—")');

  sec('A70', 'REMISES, OFFERTS ET ANNULATIONS DU MOIS');
  sh.getRange('A71').setFormula('=IFERROR(QUERY(Ventes!A:V,"select D, B, H, K, L, M, Q, R, S, T where D >= date \'"&' + d0 + '&"\' and (K > 0 or Q > 0 or S = \'Annulé\') order by D desc label D \'Jour\', B \'Ticket\', H \'Serveur\', K \'Remise\', L \'Motif remise\', M \'Validé par\', Q \'Offert\', R \'Motif offert\', S \'Statut\', T \'Motif annulation\'",1),"Aucune")');

  ['B21:C40', 'F21:G40', 'J21:K45', 'B36:B70', 'F36:F60', 'K36:M50'].forEach(function (a) { sh.getRange(a).setNumberFormat('#,##0.00'); });
  sh.getRange('A36:A70').setNumberFormat('dd/mm'); sh.getRange('J36:J50').setNumberFormat('dd/mm/yyyy');
  sh.setColumnWidth(1, 240); [2, 3, 4, 5].forEach(function (c) { sh.setColumnWidth(c, 130); });
  sh.setColumnWidth(5, 200); sh.setColumnWidth(9, 90);

  // Graphique CA 30 jours
  var chart = sh.newChart().setChartType(Charts.ChartType.COLUMN).addRange(sh.getRange('A36:B66'))
    .setPosition(4, 7, 0, 0).setOption('title', 'CA des 30 derniers jours').setOption('legend', { position: 'none' })
    .setOption('colors', ['#E35A45']).setOption('width', 620).setOption('height', 300).build();
  sh.insertChart(chart);
}

/* Pour reconstruire le dashboard après une modification : exécuter cette fonction */
function rebuildDashboard() { buildDashboard_(); }

/* Page du scanner (téléphone) */
var SCAN_HTML = "<!DOCTYPE html>\n<html><head><base target=\"_top\"><meta charset=\"utf-8\">\n<style>\n:root{--petrol:#1F3541;--teal:#2E8B8B;--beige:#F5F0E1;--paper:#FFFDF7;--line:#E7DCC4;--coral:#E35A45;--green:#1E7B4F;--muted:#6B7C84}\n*{box-sizing:border-box}body{margin:0;font-family:-apple-system,Segoe UI,Roboto,Arial,sans-serif;background:var(--beige);color:var(--petrol);-webkit-text-size-adjust:100%}\nheader{background:var(--petrol);color:var(--beige);padding:16px 18px;display:flex;align-items:center;gap:10px;position:sticky;top:0;z-index:5}\nheader b{font-size:17px;letter-spacing:2px}header small{opacity:.7;display:block;font-size:12px;letter-spacing:1px}\nmain{padding:16px;max-width:640px;margin:0 auto}\n.big{display:flex;align-items:center;justify-content:center;gap:12px;width:100%;padding:22px;border:0;border-radius:18px;background:var(--coral);color:#fff;font-size:20px;font-weight:800;margin-bottom:12px;box-shadow:0 6px 18px rgba(227,90,69,.25)}\n.sec{display:flex;align-items:center;justify-content:center;gap:10px;width:100%;padding:16px;border:1px solid var(--line);border-radius:16px;background:#fff;color:var(--petrol);font-size:16px;font-weight:700}\nh3{margin:22px 0 10px;font-size:14px;letter-spacing:1px;text-transform:uppercase;color:var(--muted)}\n.card{background:var(--paper);border:1px solid var(--line);border-radius:16px;padding:14px;margin-bottom:12px}\n.inv{display:flex;justify-content:space-between;gap:10px;padding:12px 4px;border-bottom:1px solid var(--line);font-size:15px}.inv:last-child{border:0}\n.inv small{color:var(--muted);display:block;font-size:12px;margin-top:2px}.inv b{white-space:nowrap}\nlabel{display:block;font-size:13px;font-weight:700;color:var(--muted);margin:12px 0 5px}\ninput,select,textarea{width:100%;height:46px;border:1px solid var(--line);border-radius:12px;padding:0 12px;font-size:16px;background:#fff;color:var(--petrol)}\ntextarea{height:70px;padding:10px}\n.row{display:grid;grid-template-columns:1fr 1fr;gap:10px}\n.ln{border:1px solid var(--line);border-radius:12px;padding:10px;margin-bottom:8px;background:#fff;position:relative}\n.ln input{height:40px;font-size:15px}.ln .g{display:grid;grid-template-columns:1fr 1fr 1.2fr 1.2fr;gap:6px;margin-top:6px}\n.ln .x{position:absolute;top:6px;right:6px;border:0;background:none;font-size:20px;color:var(--muted);width:32px;height:32px}\n.ln .d{padding-right:34px}\n.mini{font-size:11px;color:var(--muted);margin-top:4px}\n.tot{display:flex;justify-content:space-between;align-items:center;font-size:22px;font-weight:900;margin-top:6px}\n.warn{background:#FCE6E1;color:#8A2A1B;border-radius:12px;padding:12px;font-size:14px;margin:10px 0}\n.info{background:#E3F2EA;color:#145A39;border-radius:12px;padding:12px;font-size:14px;margin:10px 0}\n.bar{position:sticky;bottom:0;background:var(--beige);padding:12px 0;display:flex;gap:10px}\n.bar button{flex:1;height:54px;border-radius:14px;border:0;font-size:17px;font-weight:800}\n.ok{background:var(--green);color:#fff}.ghost{background:#fff;color:var(--petrol);border:1px solid var(--line)!important}\n.add{width:100%;height:42px;border:1px dashed var(--teal);background:none;color:var(--teal);border-radius:12px;font-weight:700;font-size:15px}\n.spin{width:54px;height:54px;border:6px solid var(--line);border-top-color:var(--coral);border-radius:50%;animation:s 1s linear infinite;margin:30px auto 16px}\n@keyframes s{to{transform:rotate(360deg)}}\n.prev{max-width:100%;max-height:240px;display:block;margin:0 auto;border-radius:12px}\n.c{text-align:center}.hide{display:none}\na{color:var(--coral);font-weight:700;text-decoration:none}\n</style></head>\n<body>\n<header><div><b>FRIENDS</b><small>FACTURES</small></div></header>\n<main>\n  <section id=\"home\">\n    <button class=\"big\" id=\"bCam\">📷 Scanner une facture</button>\n    <button class=\"sec\" id=\"bFile\">📄 Importer une photo ou un PDF</button>\n    <button class=\"sec\" id=\"bNo\" style=\"margin-top:10px\">✍️ Saisir sans photo</button>\n    <input type=\"file\" id=\"fCam\" accept=\"image/*\" capture=\"environment\" class=\"hide\">\n    <input type=\"file\" id=\"fAny\" accept=\"image/*,application/pdf\" class=\"hide\">\n    <h3>Dernières factures</h3>\n    <div class=\"card\" id=\"list\"><div class=\"c mini\">Chargement…</div></div>\n  </section>\n\n  <section id=\"wait\" class=\"hide\">\n    <div class=\"spin\"></div>\n    <p class=\"c\" style=\"font-weight:700;font-size:17px\">L'IA lit la facture…</p>\n    <p class=\"c mini\">10 à 20 secondes</p>\n    <img id=\"pv1\" class=\"prev\">\n  </section>\n\n  <section id=\"form\" class=\"hide\">\n    <div id=\"msgs\"></div>\n    <img id=\"pv2\" class=\"prev\">\n    <label>Fournisseur</label><input id=\"sup\" placeholder=\"Ex. Ajlal\">\n    <div class=\"row\"><div><label>Date de la facture</label><input id=\"date\" type=\"date\"></div><div><label>N° de facture</label><input id=\"num\" placeholder=\"Facultatif\"></div></div>\n    <div class=\"row\"><div><label>Catégorie</label><select id=\"cat\"></select></div><div><label>Payé par</label><select id=\"payer\"></select></div></div>\n    <button class=\"add\" id=\"showL\" style=\"margin-top:16px\">+ Détailler les articles (facultatif)</button>\n    <div id=\"lineBox\">\n    <h3>Articles</h3>\n    <div style=\"display:grid;grid-template-columns:1fr 1fr 1.2fr 1.2fr;gap:6px;padding:0 11px\" class=\"mini\"><span>Quantité</span><span>Unité</span><span>Prix unit.</span><span>Montant</span></div>\n    <div id=\"lines\"></div>\n    <button class=\"add\" id=\"addL\">+ Ajouter une ligne</button>\n    </div>\n    <div class=\"card\" style=\"margin-top:14px\">\n      <div class=\"row\"><div><label>Total TTC (DH)</label><input id=\"total\" inputmode=\"decimal\"></div><div><label>dont TVA</label><input id=\"tva\" inputmode=\"decimal\"></div></div>\n      <div class=\"mini\" id=\"sumInfo\"></div>\n    </div>\n    <label>Saisi par</label><input id=\"by\" placeholder=\"Votre prénom\">\n    <label>Note</label><textarea id=\"note\" placeholder=\"Facultatif\"></textarea>\n    <div class=\"bar\"><button class=\"ghost\" id=\"bCancel\">Annuler</button><button class=\"ok\" id=\"bSave\">✓ Valider</button></div>\n  </section>\n\n  <section id=\"done\" class=\"hide\">\n    <div class=\"c\" style=\"font-size:60px;margin-top:30px\">✅</div>\n    <p class=\"c\" style=\"font-size:20px;font-weight:800\">Facture enregistrée</p>\n    <p class=\"c\" id=\"doneTxt\"></p>\n    <button class=\"big\" id=\"bAgain\">📷 Scanner une autre facture</button>\n    <button class=\"sec\" id=\"bHome\">Retour</button>\n  </section>\n</main>\n<script>\nvar K=__K__,CATS=__CATS__,PAYERS=__PAYERS__,AI=__AI__;\nvar file=null,data=null;\nfunction $(i){return document.getElementById(i)}\nfunction show(id){['home','wait','form','done'].forEach(function(s){$(s).classList.toggle('hide',s!==id)});window.scrollTo(0,0)}\nfunction n(v){v=String(v==null?'':v).replace(/\\s/g,'').replace(',','.');var x=parseFloat(v);return isNaN(x)?0:x}\nfunction f(v){return (Math.round(n(v)*100)/100).toFixed(2).replace('.',',')}\nfunction esc(s){return String(s==null?'':s).replace(/[&<>\"]/g,function(c){return{'&':'&amp;','<':'&lt;','>':'&gt;','\"':'&quot;'}[c]})}\nfunction run(fn){var a=[].slice.call(arguments,1);return new Promise(function(ok,ko){var r=google.script.run.withSuccessHandler(ok).withFailureHandler(function(e){ko(e&&e.message||String(e))});r[fn].apply(r,a)})}\nCATS.forEach(function(c){$('cat').insertAdjacentHTML('beforeend','<option>'+esc(c)+'</option>')});\nPAYERS.forEach(function(c){$('payer').insertAdjacentHTML('beforeend','<option>'+esc(c)+'</option>')});\ntry{$('by').value=localStorage.getItem('fBy')||''}catch(e){}\n\nfunction loadList(){run('listInvoices',K).then(function(L){\n  $('list').innerHTML=L.length?L.map(function(x){return '<div class=\"inv\"><div><b style=\"white-space:normal\">'+esc(x.sup||'—')+'</b><small>'+esc(x.date)+(x.num?' · n° '+esc(x.num):'')+' · '+esc(x.cat)+'</small><small>'+esc(x.payer)+(x.by?' · '+esc(x.by):'')+(x.url&&/^http/.test(x.url)?' · <a href=\"'+esc(x.url)+'\" target=\"_blank\">voir</a>':'')+'</small></div><b>'+f(x.total)+' DH</b></div>'}).join(''):'<div class=\"c mini\">Aucune facture pour l\\'instant</div>';\n}).catch(function(e){$('list').innerHTML='<div class=\"warn\">'+esc(e)+'</div>'})}\n\nfunction compress(fl){return new Promise(function(ok,ko){\n  var r=new FileReader();r.onerror=function(){ko('Lecture du fichier impossible')};\n  if(fl.type==='application/pdf'){if(fl.size>8e6)return ko('PDF trop lourd (max 8 Mo)');r.onload=function(){ok(r.result)};r.readAsDataURL(fl);return}\n  r.onload=function(){var im=new Image();im.onload=function(){var M=1800,w=im.width,h=im.height,s=Math.min(1,M/Math.max(w,h));\n    var c=document.createElement('canvas');c.width=Math.round(w*s);c.height=Math.round(h*s);var x=c.getContext('2d');x.fillStyle='#fff';x.fillRect(0,0,c.width,c.height);x.drawImage(im,0,0,c.width,c.height);ok(c.toDataURL('image/jpeg',0.85))};\n    im.onerror=function(){ko('Image illisible')};im.src=r.result};r.readAsDataURL(fl)})}\n\nfunction pick(inp){var fl=inp.files&&inp.files[0];inp.value='';if(!fl)return;\n  show('wait');$('pv1').src='';\n  compress(fl).then(function(d){data=d;if(/^data:image/.test(d)){$('pv1').src=d;$('pv2').src=d;$('pv2').classList.remove('hide')}else{$('pv2').classList.add('hide')}\n    if(!AI)return {manuel:true};return run('analyzeInvoice',K,d)}).then(fill).catch(function(e){fill({lignes:[],erreur:e})})}\n$('bCam').onclick=function(){$('fCam').click()};$('bNo').onclick=function(){data=null;$('pv2').classList.add('hide');fill({manuel:true})};\nif(!AI){$('bCam').innerHTML='📷 Photo de la facture'}\n$('showL').onclick=function(){$('lineBox').classList.remove('hide');$('showL').classList.add('hide');if(!document.querySelectorAll('.ln').length)$('addL').click()};$('bFile').onclick=function(){$('fAny').click()};\n$('fCam').onchange=function(){pick(this)};$('fAny').onchange=function(){pick(this)};\n\nfunction lineHTML(l){return '<div class=\"ln\"><button class=\"x\" title=\"Supprimer\">×</button><input class=\"d\" placeholder=\"Désignation\" value=\"'+esc(l.designation)+'\">'+\n  '<div class=\"g\"><input class=\"q\" inputmode=\"decimal\" placeholder=\"Qté\" value=\"'+(l.quantite||'')+'\"><input class=\"u\" placeholder=\"Unité\" value=\"'+esc(l.unite)+'\"><input class=\"p\" inputmode=\"decimal\" placeholder=\"Prix unit.\" value=\"'+(l.prix_unitaire?f(l.prix_unitaire):'')+'\"><input class=\"m\" inputmode=\"decimal\" placeholder=\"Montant\" value=\"'+(l.montant?f(l.montant):'')+'\"></div></div>'}\nfunction bindLines(){[].forEach.call(document.querySelectorAll('.ln'),function(el){\n  el.querySelector('.x').onclick=function(){el.remove();sums()};\n  var q=el.querySelector('.q'),p=el.querySelector('.p'),m=el.querySelector('.m');\n  var calc=function(){if(n(q.value)&&n(p.value))m.value=f(n(q.value)*n(p.value));sums()};q.oninput=calc;p.oninput=calc;m.oninput=sums})}\nfunction sums(){var s=0;[].forEach.call(document.querySelectorAll('.ln .m'),function(i){s+=n(i.value)});\n  var t=n($('total').value);var d=Math.abs(s-t);\n  $('sumInfo').innerHTML=document.querySelectorAll('.ln').length?('Somme des lignes : <b>'+f(s)+' DH</b>'+(t&&d>0.5?' — <span style=\"color:#C0392B\">différent du total ('+f(t-s)+')</span>':' ✓')):'';\n  if(!t&&s)$('total').placeholder=f(s)}\n$('total').oninput=sums;\n$('addL').onclick=function(){$('lines').insertAdjacentHTML('beforeend',lineHTML({}));bindLines();sums()};\n\nfunction fill(d){\n  var m='';\n  if(d.manuel)m+='<div class=\"info\">Remplissez le fournisseur, la date et le <b>total</b> de la facture, puis validez.</div>';\n  else if(d.erreur)m+='<div class=\"warn\"><b>Lecture automatique impossible.</b><br>'+esc(d.erreur)+'<br>Vous pouvez remplir la facture à la main.</div>';\n  else if(d.lisible===false)m+='<div class=\"warn\">La photo semble floue : vérifiez bien les montants ou reprenez la photo.</div>';\n  else m+='<div class=\"info\">Vérifiez les informations puis validez.</div>';\n  if(d.remarque)m+='<div class=\"warn\">IA : '+esc(d.remarque)+'</div>';\n  if(d.doublon)m+='<div class=\"warn\"><b>⚠ Doublon possible</b> — '+esc(d.doublon)+'</div>';\n  $('msgs').innerHTML=m;\n  $('sup').value=d.fournisseur||'';$('date').value=/^\\d{4}-\\d{2}-\\d{2}$/.test(d.date||'')?d.date:new Date().toISOString().slice(0,10);\n  $('num').value=d.numero||'';if(d.categorie&&CATS.indexOf(d.categorie)>=0)$('cat').value=d.categorie;\n  $('lines').innerHTML=(d.lignes||[]).map(lineHTML).join('');bindLines();\n  var hasL=(d.lignes||[]).length>0;$('lineBox').classList.toggle('hide',!hasL);$('showL').classList.toggle('hide',hasL);\n  $('total').value=d.total?f(d.total):'';$('tva').value=d.tva?f(d.tva):'';$('note').value='';\n  sums();show('form')}\n\n$('bCancel').onclick=function(){if(confirm('Abandonner cette facture ?')){data=null;show('home')}};\n$('bSave').onclick=function(){\n  var L=[].map.call(document.querySelectorAll('.ln'),function(el){return{designation:el.querySelector('.d').value.trim(),quantite:n(el.querySelector('.q').value),unite:el.querySelector('.u').value.trim(),prix_unitaire:n(el.querySelector('.p').value),montant:n(el.querySelector('.m').value)}});\n  var s=L.reduce(function(a,l){return a+l.montant},0),t=n($('total').value)||s;\n  if(!$('sup').value.trim()){alert('Indiquez le fournisseur');$('sup').focus();return}\n  if(!t){alert('Indiquez le total');$('total').focus();return}\n  if(!$('by').value.trim()){alert('Indiquez votre prénom');$('by').focus();return}\n  if($('payer').value==='Caisse (espèces)'&&!confirm('Payé avec les espèces de la caisse ?\\nPensez aussi à la saisir dans la caisse (Dépenses) pour que la clôture soit juste.'))return;\n  try{localStorage.setItem('fBy',$('by').value.trim())}catch(e){}\n  var b=$('bSave');b.disabled=true;b.textContent='Enregistrement…';\n  var payload={force:false,fournisseur:$('sup').value.trim(),date:$('date').value,numero:$('num').value.trim(),categorie:$('cat').value,payer:$('payer').value,by:$('by').value.trim(),total:t,tva:n($('tva').value),note:$('note').value.trim(),lignes:L};\n  var go=function(){return run('saveInvoice',K,payload,data).then(function(r){if(r&&r.ok===false&&r.dup){if(confirm('⚠ Doublon possible : '+r.dup+'\\n\\nEnregistrer quand même ?')){payload.force=true;return go()}throw 'Enregistrement annulé'}return r})};\n  go().then(function(r){$('doneTxt').innerHTML=esc($('sup').value)+' — <b>'+f(t)+' DH</b><br><span class=\"mini\">Ajoutée au Google Sheet (Factures)'+(data?' et photo rangée dans Drive':'')+'.</span>';data=null;show('done');loadList()})\n   .catch(function(e){if(e!=='Enregistrement annulé')alert('Erreur : '+e)}).then(function(){b.disabled=false;b.textContent='✓ Valider'})};\n$('bAgain').onclick=function(){$('fCam').click()};$('bHome').onclick=function(){show('home')};\nloadList();\n</script>\n</body></html>\n";
