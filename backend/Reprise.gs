/**
 * REPRISE DES FORMULAIRES PASSÉS ET NETTOYAGE DES TESTS — Camps NT – Usine
 * Nouveau fichier du projet Apps Script « Inspection API » (à côté de Code.gs et Archive.gs).
 *
 * Ordre d'utilisation (à lancer à la main dans l'éditeur, bouton « Exécuter ») :
 *   1. __archInventaire   → courriel à l'administrateur : lignes de test repérées et formulaires à régénérer. Ne modifie rien.
 *   2. __archNettoyer     → supprime les lignes de test, remet les compteurs à zéro, vide le journal,
 *                           envoie le dossier SharePoint « Formulaires/{année} » à la corbeille.
 *   3. __archReprise      → met en file tous les vrais formulaires, du plus ancien au plus récent, SANS courriel.
 *                           Le traitement se fait par lots ; un bilan est envoyé à la fin.
 *
 * Une ligne est considérée comme un test si la personne est Antoni Riera,
 * ou si l'unité, le projet ou le nom commence par « Test ».
 */

var RP = {
  TEST_PERSONS: ['antoni riera'],      // comparaison sans accents ni majuscules, « contient »
  TEST_PREFIX: 'test',                  // unité, projet ou nom qui commence par « test »
  YEARS_TO_CLEAN: ['2026']              // dossiers « Formulaires/{année} » envoyés à la corbeille par __archNettoyer
};

// ════════════════════════════════════════════════════════════
// Outils
// ════════════════════════════════════════════════════════════
function __rpNorm(s) {
  return String(s == null ? '' : s).toLowerCase().normalize('NFD').replace(/[̀-ͯ]/g, '').replace(/\s+/g, ' ').trim();
}
function __rpIsTestPerson(s) {
  var n = __rpNorm(s);
  return !!n && RP.TEST_PERSONS.some(function (p) { return n.indexOf(p) !== -1; });
}
function __rpIsTestLabel(s) {
  return __rpNorm(s).indexOf(RP.TEST_PREFIX) === 0;
}
function __rpStr(v) {
  if (v instanceof Date) return v.toISOString();
  return v == null ? '' : String(v);
}
function __rpJson(v, dflt) {
  if (v && typeof v === 'object') return v;
  try { return JSON.parse(String(v || '')); } catch (e) { return dflt; }
}
// Lit un onglet : { sheet, headers, rows: [{ row: n° de ligne, v: {en-tête: valeur} }] }
function __rpRead(name) {
  var ss = SpreadsheetApp.openById(SHEET_ID);
  var sh = ss.getSheetByName(name);
  if (!sh || sh.getLastRow() < 2) return { sheet: sh, headers: [], rows: [] };
  var data = sh.getRange(1, 1, sh.getLastRow(), sh.getLastColumn()).getValues();
  var headers = data[0].map(function (h) { return String(h).trim(); });
  var rows = [];
  for (var i = 1; i < data.length; i++) {
    if (data[i].join('') === '') continue;
    var v = {};
    headers.forEach(function (h, k) { if (h) v[h] = data[i][k]; });
    v.__cells = data[i];
    rows.push({ row: i + 1, v: v });
  }
  return { sheet: sh, headers: headers, rows: rows };
}

// ════════════════════════════════════════════════════════════
// Collecte : chaque formulaire devient { source, data, sortKey, isTest, label, sheet, row }
// ════════════════════════════════════════════════════════════
function __rpCollect() {
  var out = [];
  var tz = Session.getScriptTimeZone();
  function iso(v) { return __archIsoDate(v) || ''; }

  // 1. Inspections (onglet « Inspections »)
  __rpRead(INSP_SHEET).rows.forEach(function (r) {
    var v = r.v;
    if (!v.id) return;
    var type = String(v.type || 'usine');
    var unite = String(v.unite || '').trim();
    if (!unite && EQUIP_TYPES_RP.indexOf(type) !== -1) unite = '001';
    var data = { id: String(v.id), type: type, typeLabel: v.typeLabel, date: iso(v.date), inspector: String(v.inspector || ''),
      notes: String(v.notes || ''), scores: __rpJson(v.scores, {}), ncItems: __rpJson(v.ncItems, []), unite: unite };
    out.push({ source: 'insp', data: data, sortKey: data.date + ' ' + __rpStr(v.timestamp),
      isTest: __rpIsTestPerson(v.inspector) || __rpIsTestLabel(unite),
      label: 'Inspection ' + type + ' — ' + data.date + ' — ' + data.inspector + (unite ? ' — unité ' + unite : ''),
      sheet: INSP_SHEET, row: r.row });
  });

  // 2. Modifications aux plans F03 (onglet « Modifications »)
  __rpRead(MOD_SHEET).rows.forEach(function (r) {
    var v = r.v;
    if (!v.id) return;
    var photo = String(v.photo || '');
    if (photo.indexOf('data:image') !== 0) photo = '';   // anciennes lignes décalées : la colonne photo contient l'heure
    var data = { id: String(v.id), date: iso(v.date), nom: String(v.nom || ''), unite: String(v.unite || ''), page: String(v.page || ''),
      elements: __rpJson(v.elements, [String(v.elements || '')]), description: String(v.description || ''),
      schema: String(v.schema || '').indexOf('data:image') === 0 ? String(v.schema) : '', photo: photo };
    out.push({ source: 'f03', data: data, sortKey: data.date + ' ' + __rpStr(v.timestamp),
      isTest: __rpIsTestPerson(v.nom) || __rpIsTestLabel(v.unite),
      label: 'F03 — ' + data.date + ' — ' + data.nom + ' — unité ' + data.unite, sheet: MOD_SHEET, row: r.row });
  });

  // 3. Contrôle qualité (onglets « CQ_Visites » + « CQ_Modules » pour le type de module)
  var modTypes = {};
  __rpRead(CQ_MODULES_SHEET).rows.forEach(function (r) { modTypes[String(r.v.unit).trim()] = String(r.v.type || ''); });
  __rpRead(CQ_VISITES_SHEET).rows.forEach(function (r) {
    var v = r.v;
    var unit = String(v.unit || '').trim();
    if (!unit) return;
    var visit = { phase: String(v.phase || ''), date: iso(v.date) || iso(v.terminatedAt), inspector: String(v.inspector || ''),
      terminatedAt: __rpStr(v.terminatedAt), scores: __rpJson(v.scores, {}), total: v.total,
      ncItems: __rpJson(v.ncItems, []), otherNotes: __rpJson(v.otherNotes, []), globalNote: String(v.globalNote || ''),
      globalPhotos: __rpJson(v.globalPhotos, []) };
    out.push({ source: 'cq', data: { unit: unit, type: modTypes[unit] || '', visit: visit }, sortKey: visit.date + ' ' + visit.terminatedAt,
      isTest: __rpIsTestPerson(v.inspector) || __rpIsTestLabel(unit),
      label: 'Contrôle qualité — ' + visit.date + ' — ' + unit + ' — ' + visit.phase + ' — ' + visit.inspector, sheet: CQ_VISITES_SHEET, row: r.row });
  });

  // 4. Ajustements de matériel (onglet « MaterielAjustements »)
  __rpRead(MAT_SHEET).rows.forEach(function (r) {
    var c = r.v.__cells;   // ID, Horodatage, Projet, Nature, Item, Nouvel item, Quantite, Contremaitre, Statut, Date appliquee
    if (!c[0] && !c[2]) return;
    var data = { id: String(c[0] || ''), date: __rpStr(c[1]), projet: String(c[2] || ''), nature: String(c[3] || ''), item: String(c[4] || ''),
      itemNouveau: String(c[5] || ''), quantite: String(c[6] || ''), contremaitre: String(c[7] || '') };
    out.push({ source: 'materiel', data: data, sortKey: iso(c[1]) + ' ' + __rpStr(c[1]),
      isTest: __rpIsTestPerson(data.contremaitre) || __rpIsTestLabel(data.projet),
      label: 'Matériel — ' + iso(c[1]) + ' — ' + data.projet + ' — ' + data.contremaitre, sheet: MAT_SHEET, row: r.row });
  });

  // 5. Rapports d'accident (onglet « Accidents ») — PDF reconstitué
  __rpRead('Accidents').rows.forEach(function (r) {
    var c = r.v.__cells;
    if (String(c[19] || '').indexOf('ERREUR') === 0) return;
    var a = { date: iso(c[1]) || iso(c[0]), heure: __rpHeure(c[2], tz), declare: __rpStr(c[3]), entreprise: String(c[4] || ''),
      etablissement: String(c[5] || ''), departement: String(c[6] || ''), nom: String(c[7] || ''), prenom: String(c[8] || ''),
      poste: String(c[9] || ''), lieu: String(c[10] || ''), superviseur: String(c[11] || ''), temoins: String(c[12] || ''),
      temoinsNoms: String(c[13] || ''), etranger: String(c[14] || ''), etrangerPrec: String(c[15] || ''), declaration: String(c[16] || ''),
      soins: String(c[17] || ''), secouriste: String(c[18] || ''), photos: String(c[19] || '') };
    if (!a.nom && !a.prenom) return;
    var who = (a.prenom + ' ' + a.nom).trim();
    out.push({ source: 'accident', data: { resume: a }, sortKey: a.date + ' ' + __rpStr(c[0]),
      isTest: __rpIsTestPerson(who) || __rpIsTestLabel(a.prenom) || __rpIsTestLabel(a.nom),
      label: 'Rapport d\'accident — ' + a.date + ' — ' + who, sheet: 'Accidents', row: r.row });
  });

  // 6. Registre (onglet « Registre ») — PDF reconstitué
  __rpRead(REG_SHEET).rows.forEach(function (r) {
    var x = r.v.__cells;
    if (!x[0]) return;
    var e = { id: String(x[0]), date: iso(x[2]), heure: __rpHeure(x[3], tz), etablissement: String(x[4] || ''), lieu: String(x[5] || ''),
      metier: String(x[6] || ''), description: String(x[7] || ''), blessure: String(x[8] || ''), secours: String(x[9] || ''),
      secouruNom: String(x[10] || ''), absent: x[11] === 'Oui' ? 'oui' : 'non', sigSecouru: String(x[12] || ''),
      secouristeNom: String(x[13] || ''), sigSecouriste: String(x[14] || ''), mesures: String(x[15] || ''),
      responsable: String(x[16] || ''), dateMesure: iso(x[17]), inscritPar: String(x[18] || ''), typeEvenement: String(x[21] || '') };
    out.push({ source: 'registre', data: { entree: e }, sortKey: e.date + ' ' + __rpStr(x[1]),
      isTest: __rpIsTestPerson(e.secouruNom) || __rpIsTestPerson(e.inscritPar) || __rpIsTestLabel(e.secouruNom),
      label: 'Registre — ' + e.date + ' — ' + e.secouruNom + (e.typeEvenement ? ' — ' + e.typeEvenement : ''), sheet: REG_SHEET, row: r.row });
  });

  return out;
}
var EQUIP_TYPES_RP = ['chariot', 'faresin', 'ciseau', 'transit'];

function __rpHeure(v, tz) {
  if (v instanceof Date) return Utilities.formatDate(v, tz, 'HH:mm');
  return v == null ? '' : String(v);
}

// ════════════════════════════════════════════════════════════
// 1. INVENTAIRE (ne modifie rien)
// ════════════════════════════════════════════════════════════
function __archInventaire() {
  var all = __rpCollect();
  var tests = all.filter(function (f) { return f.isTest; });
  var reels = all.filter(function (f) { return !f.isTest; });
  var cqTestUnits = __rpCqTestUnits(all);
  var f03TestIds = tests.filter(function (f) { return f.source === 'f03'; }).map(function (f) { return f.data.id; });

  function table(list) {
    if (!list.length) return '<p><i>Aucun</i></p>';
    return '<ol style="font-size:12px">' + list.map(function (f) {
      return '<li>' + __archEsc(f.label) + ' <span style="color:#999">(' + f.sheet + ', ligne ' + f.row + ')</span></li>';
    }).join('') + '</ol>';
  }
  function counts(list) {
    var c = {};
    list.forEach(function (f) { c[f.source] = (c[f.source] || 0) + 1; });
    var names = { insp: 'Inspections', f03: 'F03', cq: 'Contrôles qualité (visites)', materiel: 'Ajustements de matériel', accident: 'Rapports d\'accident', registre: 'Registre' };
    return '<ul>' + Object.keys(names).map(function (k) { return '<li>' + names[k] + ' : <b>' + (c[k] || 0) + '</b></li>'; }).join('') + '</ul>';
  }
  var html = '<div style="font-family:Arial,sans-serif;font-size:13px">'
    + '<h2 style="color:#04342C">Inventaire avant nettoyage et reprise</h2>'
    + '<p>Rien n\'a été modifié. Vérifiez la liste des tests ci-dessous avant de lancer <b>__archNettoyer</b>.</p>'
    + '<h3>Formulaires réels qui seront régénérés en PDF (' + reels.length + ')</h3>' + counts(reels)
    + '<h3 style="color:#B3261E">Lignes de test qui seront supprimées (' + tests.length + ')</h3>' + table(tests)
    + '<p>Modules de contrôle qualité de test supprimés de « CQ_Modules » : <b>' + (cqTestUnits.join(', ') || 'aucun') + '</b></p>'
    + '<p>Lignes du journal F03 (« Journal ») liées aux F03 de test : supprimées (' + f03TestIds.length + ' F03).</p>'
    + '<p>Seront aussi remis à zéro : le journal « ' + ARCH.LOG_SHEET + ' », les compteurs de numéros, la file d\'archivage, '
    + 'et le dossier SharePoint « ' + ARCH.SP_ROOT + '/' + RP.YEARS_TO_CLEAN.join(', ') + ' » ira à la corbeille de SharePoint (récupérable 93 jours).</p>'
    + '<h3>Formulaires réels (détail)</h3>' + table(reels)
    + '</div>';
  __mail({ to: ARCH.ADMIN, subject: '[Usine] Inventaire avant reprise — ' + reels.length + ' formulaires, ' + tests.length + ' tests', htmlBody: html });
  console.log('Inventaire envoyé : ' + reels.length + ' formulaires réels, ' + tests.length + ' tests.');
  tests.forEach(function (f) { console.log('TEST  ' + f.label + '  (' + f.sheet + ' l.' + f.row + ')'); });
}

function __rpCqTestUnits(all) {
  var units = {};
  all.forEach(function (f) { if (f.source === 'cq' && f.isTest && __rpIsTestLabel(f.data.unit)) units[f.data.unit] = 1; });
  __rpRead(CQ_MODULES_SHEET).rows.forEach(function (r) { if (__rpIsTestLabel(r.v.unit)) units[String(r.v.unit).trim()] = 1; });
  return Object.keys(units);
}

// ════════════════════════════════════════════════════════════
// 2. NETTOYAGE
// ════════════════════════════════════════════════════════════
function __archNettoyer() {
  var lock = LockService.getScriptLock();
  lock.waitLock(60000);
  try {
    var all = __rpCollect();
    var tests = all.filter(function (f) { return f.isTest; });
    var cqTestUnits = __rpCqTestUnits(all);
    var f03TestIds = tests.filter(function (f) { return f.source === 'f03'; }).map(function (f) { return f.data.id; });

    // a) Lignes de test, du bas vers le haut, onglet par onglet
    var bySheet = {};
    tests.forEach(function (f) { (bySheet[f.sheet] = bySheet[f.sheet] || []).push(f.row); });
    var ss = SpreadsheetApp.openById(SHEET_ID);
    var deleted = 0;
    Object.keys(bySheet).forEach(function (name) {
      var sh = ss.getSheetByName(name);
      bySheet[name].sort(function (a, b) { return b - a; }).forEach(function (row) { sh.deleteRow(row); deleted++; });
    });
    // Modules CQ de test
    var cqm = __rpRead(CQ_MODULES_SHEET);
    cqm.rows.filter(function (r) { return cqTestUnits.indexOf(String(r.v.unit).trim()) !== -1; })
      .map(function (r) { return r.row; }).sort(function (a, b) { return b - a; })
      .forEach(function (row) { cqm.sheet.deleteRow(row); deleted++; });
    // Journal F03 lié aux F03 de test
    var jr = __rpRead(JOURNAL_SHEET);
    jr.rows.filter(function (r) { return f03TestIds.indexOf(String(r.v.__cells[0]).trim()) !== -1; })
      .map(function (r) { return r.row; }).sort(function (a, b) { return b - a; })
      .forEach(function (row) { jr.sheet.deleteRow(row); deleted++; });

    // b) Journal d'archivage vidé (en-têtes conservés)
    var log = ss.getSheetByName(ARCH.LOG_SHEET);
    if (log && log.getLastRow() > 1) log.deleteRows(2, log.getLastRow() - 1);

    // c) Compteurs, clés de dédoublonnage et cache des dossiers SharePoint
    var props = PropertiesService.getScriptProperties();
    Object.keys(props.getProperties()).forEach(function (k) {
      if (k.indexOf('arch_num_') === 0 || k === 'cq_arch_keys' || k === 'arch_reprise_active' || k === 'arch_reprise_total') props.deleteProperty(k);
    });
    props.setProperty('arch_cache_gen', String(Date.now()));

    // d) File d'archivage et dossier des échecs vidés (corbeille Google Drive)
    [ARCH.QUEUE_FOLDER, ARCH.ERROR_FOLDER].forEach(function (name) {
      var it = __archFolder(name).getFiles();
      while (it.hasNext()) it.next().setTrashed(true);
    });

    // e) Dossiers SharePoint « Formulaires/{année} » → corbeille SharePoint
    var spMsg = [];
    if (__archSpEnabled()) {
      var driveId = __archDriveId();
      RP.YEARS_TO_CLEAN.forEach(function (y) {
        var r = __archGraph('delete', '/drives/' + driveId + '/root:/' + __archEncPath(ARCH.SP_ROOT + '/' + y));
        spMsg.push(ARCH.SP_ROOT + '/' + y + ' : ' + (r.code === 204 ? 'envoyé à la corbeille' : (r.code === 404 ? 'déjà absent' : 'ERREUR ' + r.code + ' ' + r.text.slice(0, 200))));
      });
    }
    var msg = 'Nettoyage terminé : ' + deleted + ' lignes supprimées. ' + spMsg.join(' ; ');
    console.log(msg);
    __mail({ to: ARCH.ADMIN, subject: '[Usine] Nettoyage terminé', htmlBody: '<p style="font-family:Arial,sans-serif">' + __archEsc(msg)
      + '</p><p style="font-family:Arial,sans-serif">Prochaine étape : lancer <b>__archReprise</b>.</p>' });
  } finally {
    lock.releaseLock();
  }
}

// ════════════════════════════════════════════════════════════
// 3. REPRISE (aucun courriel)
// ════════════════════════════════════════════════════════════
function __archReprise() {
  var props = PropertiesService.getScriptProperties();
  if (props.getProperty('arch_reprise_active')) throw new Error('Une reprise est déjà en cours. Attendez le bilan par courriel.');
  var all = __rpCollect().filter(function (f) { return !f.isTest; });
  // Du plus ancien au plus récent : les numéros suivent l'ordre chronologique dans chaque type
  all.sort(function (a, b) { return a.sortKey < b.sortKey ? -1 : (a.sortKey > b.sortKey ? 1 : 0); });
  var folder = __archFolder(ARCH.QUEUE_FOLDER);
  var base = Date.now() - all.length - 1000;   // noms croissants, et antérieurs aux formulaires qui arriveront pendant la reprise
  var start = Date.now();
  var done = parseInt(props.getProperty('arch_reprise_enfiles') || '0', 10);
  for (var i = done; i < all.length; i++) {
    if (Date.now() - start > 4.5 * 60 * 1000) {
      props.setProperty('arch_reprise_enfiles', String(i));
      throw new Error('Mise en file partielle (' + i + ' / ' + all.length + '). Relancez __archReprise pour continuer.');
    }
    var job = { source: all[i].source, data: all[i].data, queuedAt: new Date().toISOString(), attempts: 0, noMail: true, reprise: true };
    folder.createFile('job_' + (base + i) + '_reprise.json', JSON.stringify(job), 'application/json');
  }
  props.deleteProperty('arch_reprise_enfiles');
  props.setProperty('arch_reprise_active', String(Date.now()));
  props.setProperty('arch_reprise_total', String(all.length));
  __archSchedule(1);
  console.log('Reprise lancée : ' + all.length + ' formulaires mis en file. Bilan par courriel à la fin.');
}

// Appelé par __archProcess quand la file est vide
function __rpBilanSiTermine() {
  var props = PropertiesService.getScriptProperties();
  if (!props.getProperty('arch_reprise_active')) return;
  if (__archFolder(ARCH.QUEUE_FOLDER).getFiles().hasNext()) return;
  var total = props.getProperty('arch_reprise_total') || '?';
  props.deleteProperty('arch_reprise_active');
  props.deleteProperty('arch_reprise_total');
  var errIt = __archFolder(ARCH.ERROR_FOLDER).getFiles(), errors = 0;
  while (errIt.hasNext()) { errIt.next(); errors++; }
  var log = SpreadsheetApp.openById(SHEET_ID).getSheetByName(ARCH.LOG_SHEET);
  var c = {};
  if (log && log.getLastRow() > 1) {
    log.getRange(2, 2, log.getLastRow() - 1, 1).getValues().forEach(function (r) { c[r[0]] = (c[r[0]] || 0) + 1; });
  }
  var html = '<div style="font-family:Arial,sans-serif;font-size:13px"><h2 style="color:#04342C">Reprise terminée</h2>'
    + '<p>' + total + ' formulaires mis en file. PDF classés dans SharePoint, par type :</p><ul>'
    + Object.keys(c).sort().map(function (k) { return '<li>' + __archEsc(k) + ' : <b>' + c[k] + '</b></li>'; }).join('') + '</ul>'
    + (errors ? '<p style="color:#B3261E"><b>' + errors + '</b> formulaire(s) en échec : voir le dossier Google Drive « ' + __archEsc(ARCH.ERROR_FOLDER) + ' ».</p>' : '<p>Aucun échec.</p>')
    + '<p>Le détail est dans l\'onglet « ' + ARCH.LOG_SHEET + ' » du Google Sheet.</p></div>';
  __mail({ to: ARCH.ADMIN, subject: '[Usine] Reprise des formulaires terminée', htmlBody: html });
}

// ════════════════════════════════════════════════════════════
// 4. RENOMMAGE des PDF d'appareils déjà classés : « 001_2026-06-18_0001_Inspection-chariot_M.D.pdf »
//    devient « 2026-06-18_0001_Inspection-chariot_001_M.D.pdf » (dossiers 03 à 06). Le journal est mis à jour.
// ════════════════════════════════════════════════════════════
function __archRenommerAppareils() {
  var driveId = __archDriveId();
  var kinds = ['insp_chariot', 'insp_faresin', 'insp_ciseau', 'insp_transit'];
  var years = RP.YEARS_TO_CLEAN;
  var re = /^([^_]+)_(\d{4}-\d{2}-\d{2})_(\d{4})_(Inspection-[^_]+)_(.+\.pdf)$/;
  var log = SpreadsheetApp.openById(SHEET_ID).getSheetByName(ARCH.LOG_SHEET);
  var logData = (log && log.getLastRow() > 1) ? log.getRange(2, 7, log.getLastRow() - 1, 3).getValues() : [];
  var renamed = 0, errors = [];
  years.forEach(function (y) {
    kinds.forEach(function (k) {
      var folder = ARCH.SP_ROOT + '/' + y + '/' + ARCH_KINDS[k].folder;
      var url = '/drives/' + driveId + '/root:/' + __archEncPath(folder) + ':/children?$select=id,name,webUrl&$top=200';
      while (url) {
        var res = __archGraph('get', url);
        if (res.code === 404) break;
        if (res.code !== 200) { errors.push(folder + ' : ' + res.code); break; }
        (res.json.value || []).forEach(function (it) {
          var m = re.exec(it.name);
          if (!m) return;
          var nouveau = (m[2] + '_' + m[3] + '_' + m[4] + '_' + m[1] + '_' + m[5]).replace(/\.+\.pdf$/, '.pdf');
          var p = __archGraph('patch', '/drives/' + driveId + '/items/' + it.id, JSON.stringify({ name: nouveau }));
          if (p.code !== 200) { errors.push(it.name + ' : ' + p.code); return; }
          renamed++;
          for (var i = 0; i < logData.length; i++) {
            if (logData[i][0] === it.name) {
              logData[i][0] = nouveau;
              logData[i][1] = String(logData[i][1]).replace(it.name, nouveau);
              logData[i][2] = p.json.webUrl || logData[i][2];
            }
          }
        });
        var next = res.json['@odata.nextLink'];
        url = next ? next.replace('https://graph.microsoft.com/v1.0', '') : null;
      }
    });
  });
  if (logData.length) log.getRange(2, 7, logData.length, 3).setValues(logData);
  console.log('Renommage terminé : ' + renamed + ' PDF renommés.' + (errors.length ? ' Erreurs : ' + errors.join(' ; ') : ''));
}
