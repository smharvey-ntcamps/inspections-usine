/**
 * ARCHIVAGE DES FORMULAIRES EN PDF — Camps NT Usine
 * ---------------------------------------------------------------------------
 * Fichier à ajouter dans le projet Apps Script « Inspection API » (Fichier + → Script, nom : Archive).
 * Copie de référence : backend/Archive.gs dans le dépôt GitHub.
 *
 * Pour chaque formulaire enregistré (inspections, F03, contrôle qualité, matériel,
 * rapport d'accident, registre d'accidents), le serveur :
 *   1. met le formulaire en file d'attente (dossier Google Drive, aucune perte possible) ;
 *   2. lui donne un numéro par type de formulaire et par année (0001, 0002, …) ;
 *   3. fabrique le PDF (ou reprend celui envoyé par l'appli pour l'accident et le registre) ;
 *   4. le classe dans SharePoint : 5000_Usine / Formulaires / <année> / <type> / <date>_<n°>_<type>_<personne>.pdf
 *      (seulement quand l'accès Microsoft est configuré — voir __archConfigurer) ;
 *   5. avise Francis Lalancette par courriel quand le formulaire contient des non-conformités
 *      (lien et chemin SharePoint ; PDF en pièce jointe tant que SharePoint n'est pas actif) ;
 *   6. inscrit le tout dans l'onglet « Archive_Journal » du Google Sheet.
 *
 * Le traitement se fait en différé (environ 1 minute après l'envoi) pour ne pas ralentir les tablettes.
 * Une erreur ici ne bloque JAMAIS l'enregistrement du formulaire dans le Sheet.
 *
 * Réglages (Projet → Paramètres du projet → Propriétés du script) :
 *   MS_CLIENT_SECRET : valeur du secret client de l'application Entra « Camps NT Usine – Dépôt PDF »
 *                      (expire après 24 mois : à renouveler vers novembre 2028)
 *   ARCH_SP_ACTIF    : « oui » pour activer le classement SharePoint (sinon : PDF par courriel seulement)
 *   ARCH_TEST_DEST   : MODE TEST — si cette propriété existe, TOUS les courriels du script partent à cette adresse,
 *                      avec un bandeau indiquant le vrai destinataire. Supprimer la propriété pour revenir à la normale.
 */

var ARCH = {
  FRANCIS: 'flalancette@ntcamps.com',
  ADMIN: 'arierabraso@ntcamps.com',          // avisé si un formulaire ne peut pas être archivé
  // Nom d'expéditeur de TOUS les courriels : sans « Camps NT », pour ne pas imiter un nom interne
  // (le filtre de Microsoft 365 traite sinon ces courriels externes comme de l'hameçonnage)
  SENDER_NAME: 'Formulaires Usine',
  MS_TENANT_ID: '91177a40-3bde-4fc8-b52b-63627cb8c35f',
  MS_CLIENT_ID: '50609955-9f4d-4302-8bcd-2dc8b7bd8ce2',
  SP_HOST: 'ntcamps.sharepoint.com',
  SP_SITE_PATH: '/sites/5000_Usine',
  SP_SITE_LABEL: '5000_Usine',
  SP_ROOT: 'Formulaires',
  QUEUE_FOLDER: 'Camps NT Usine – File d\'archivage',
  ERROR_FOLDER: 'Camps NT Usine – Archivage en échec',
  TEST_FOLDER: 'Camps NT Usine – PDF de test',
  LOG_SHEET: 'Archive_Journal',
  APP_URL: 'https://smharvey-ntcamps.github.io/inspections-usine/',
  LOGO_URL: 'https://smharvey-ntcamps.github.io/inspections-usine/registre_logo.png',
  MAX_ATTEMPTS: 6,
  RETRY_MINUTES: 10
};

// Un dossier SharePoint par type de formulaire
var ARCH_KINDS = {
  insp_usine:     { code: 'Inspection-usine', folder: '02. Inspection usine', label: 'Inspection usine' },
  insp_chariot:   { code: 'Inspection-chariot', folder: '03. Inspection chariot élévateur (lift)', label: 'Inspection chariot élévateur (lift)' },
  insp_faresin:   { code: 'Inspection-Faresin', folder: '04. Inspection chariot télescopique (Faresin)', label: 'Inspection chariot télescopique (Faresin)' },
  insp_ciseau:    { code: 'Inspection-ciseau', folder: '05. Inspection plateforme élévatrice (ciseau lift)', label: 'Inspection plateforme élévatrice (ciseau lift)' },
  insp_transit:   { code: 'Inspection-Transit', folder: '06. Inspection automobile (Transit)', label: 'Inspection automobile (Transit)' },
  insp_audit5s:   { code: 'Audit-5S', folder: '07. Audit 5S', label: 'Audit 5S' },
  insp_fermeture: { code: 'Preparation-transport', folder: '10. Préparation au transport', label: 'Préparation au transport' },
  f03:            { code: 'F03-Modification-plans', folder: '08. Modifications aux plans (F03)', label: 'Modification aux plans (F03)' },
  cq:             { code: 'Controle-qualite', folder: '01. Contrôle qualité', label: 'Contrôle qualité' },
  materiel:       { code: 'Ajustement-materiel', folder: '09. Ajustements de matériel', label: 'Ajustement de matériel' },
  accident:       { code: 'Rapport-accident', folder: '11. Rapports d\'accident', label: 'Rapport d\'accident' },
  registre:       { code: 'Registre-accidents', folder: '12. Registre d\'accidents et d\'incidents', label: 'Registre d\'accidents, d\'incidents et de premiers secours' }
};

var ARCH_CODES = {
  C:   { label: 'Conforme', color: '#1D7A3E', bg: '#E6F4EA' },
  PC:  { label: 'Partiellement conforme', color: '#8A5A00', bg: '#FFF4D6' },
  NC:  { label: 'Non conforme', color: '#B3261E', bg: '#FDECEA' },
  NA:  { label: 'N/A', color: '#555555', bg: '#F1F1F1' },
  SO:  { label: 'Sans objet', color: '#555555', bg: '#F1F1F1' },
  REV: { label: 'Pas vérifié', color: '#555555', bg: '#F1F1F1' }
};

var ARCH_MOIS = ['janv.', 'févr.', 'mars', 'avr.', 'mai', 'juin', 'juil.', 'août', 'sept.', 'oct.', 'nov.', 'déc.'];
var ARCH_MOIS_LONG = ['janvier', 'février', 'mars', 'avril', 'mai', 'juin', 'juillet', 'août', 'septembre', 'octobre', 'novembre', 'décembre'];

// ════════════════════════════════════════════════════════════
// 1. MISE EN FILE (appelée par Code.gs — ne lève jamais d'erreur)
// ════════════════════════════════════════════════════════════
function __archEnqueue(source, data) {
  try {
    var job = { source: source, data: data, queuedAt: new Date().toISOString(), attempts: 0 };
    var name = 'job_' + Date.now() + '_' + Math.floor(Math.random() * 1e6) + '.json';
    __archFolder(ARCH.QUEUE_FOLDER).createFile(name, JSON.stringify(job), 'application/json');
    __archSchedule(1);
    return true;
  } catch (err) {
    console.error('Archivage : mise en file impossible (' + source + ') : ' + err);
    return false;
  }
}

function __archSchedule(minutes) {
  var exists = ScriptApp.getProjectTriggers().some(function (t) {
    return t.getHandlerFunction() === '__archProcess' && t.getTriggerSource() === ScriptApp.TriggerSource.CLOCK;
  });
  if (!exists) ScriptApp.newTrigger('__archProcess').timeBased().after(minutes * 60 * 1000).create();
}

function __archFolder(name) {
  var props = PropertiesService.getScriptProperties();
  var key = 'arch_folder_' + name;
  var id = props.getProperty(key);
  if (id) { try { return DriveApp.getFolderById(id); } catch (e) {} }
  var it = DriveApp.getFoldersByName(name);
  var folder = it.hasNext() ? it.next() : DriveApp.createFolder(name);
  props.setProperty(key, folder.getId());
  return folder;
}

// ════════════════════════════════════════════════════════════
// 2. TRAITEMENT DIFFÉRÉ (déclencheur)
// ════════════════════════════════════════════════════════════
function __archProcess() {
  try {
    ScriptApp.getProjectTriggers().forEach(function (t) {
      if (t.getHandlerFunction() === '__archProcess' && t.getTriggerSource() === ScriptApp.TriggerSource.CLOCK) ScriptApp.deleteTrigger(t);
    });
  } catch (e) {}
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) { __archSchedule(2); return; }
  var retry = false, timeCut = false, remaining = 0;
  try {
    var folder = __archFolder(ARCH.QUEUE_FOLDER);
    var files = [], it = folder.getFiles();
    while (it.hasNext()) files.push(it.next());
    files.sort(function (a, b) { return a.getName() < b.getName() ? -1 : 1; });
    var start = Date.now();
    for (var i = 0; i < files.length; i++) {
      if (Date.now() - start > 4 * 60 * 1000) { timeCut = true; remaining = files.length - i; break; } // limite d'exécution : 6 min
      var file = files[i];
      var job;
      try { job = JSON.parse(file.getBlob().getDataAsString()); }
      catch (e) { console.error('Archivage : fichier illisible ' + file.getName()); file.moveTo(__archFolder(ARCH.ERROR_FOLDER)); continue; }
      try {
        __archRun(job, file);
        file.setTrashed(true);
      } catch (err) {
        job.attempts = (job.attempts || 0) + 1;
        job.lastError = String(err && err.message || err);
        console.error('Archivage : tentative ' + job.attempts + ' échouée (' + file.getName() + ') : ' + job.lastError);
        if (job.attempts >= ARCH.MAX_ATTEMPTS) {
          file.setContent(JSON.stringify(job));
          file.moveTo(__archFolder(ARCH.ERROR_FOLDER));
          __archAlertAdmin(job);
        } else {
          file.setContent(JSON.stringify(job));
          retry = true;
        }
      }
    }
  } finally {
    lock.releaseLock();
  }
  if (timeCut) __archSchedule(1);                 // file encore pleine (ex. reprise) : on continue dans 1 minute
  else if (retry) __archSchedule(ARCH.RETRY_MINUTES);
  else { try { if (typeof __rpBilanSiTermine === 'function') __rpBilanSiTermine(); } catch (eB) { console.error('Bilan de reprise : ' + eB); } }
}

// Traite un formulaire. Chaque étape est mémorisée dans le fichier de file
// pour qu'une nouvelle tentative reprenne là où elle s'était arrêtée (pas de doublon).
function __archRun(job, file) {
  var info = __archDescribe(job);
  function save() { if (file) file.setContent(JSON.stringify(job)); }

  // a) Numéro et nom de fichier (une seule fois)
  if (!job.number) {
    job.year = info.year;
    job.number = __archNextNumber(info.kind, info.year);
    job.filename = (info.prefix ? __archSlug(info.prefix) + '_' : '') + info.dateIso + '_' + __archPad(job.number) + '_' + (info.code || ARCH_KINDS[info.kind].code) + (info.codeUnit ? '_' + __archSlug(info.codeUnit) : '') + '_' + __archSlug(info.person || 'Inconnu') + '.pdf';
    save();
  }
  var kindDef = ARCH_KINDS[info.kind];
  var unitFolder = info.group ? __archFolderName(info.group) : '';
  var folderPath = ARCH.SP_ROOT + '/' + job.year + '/' + kindDef.folder + (unitFolder ? '/' + unitFolder : '');
  var displayPath = ARCH.SP_SITE_LABEL + ' › ' + ARCH.SP_ROOT + ' › ' + job.year + ' › ' + kindDef.folder
    + (unitFolder ? ' › ' + unitFolder : '') + ' › ' + job.filename;

  // b) PDF
  var pdf = __archPdf(job, info);

  // c) SharePoint
  var spOn = __archSpEnabled();
  if (spOn && !job.spUrl && !job.spFailed) {
    try {
      var up = __archSpUpload(folderPath, job.filename, pdf);
      job.spUrl = up.webUrl;
      job.spName = up.name;
      save();
    } catch (spErr) {
      // Avis urgent (accident, registre) : on n'attend pas SharePoint, le PDF part en pièce jointe
      if ((job.data || {}).notify && !job.notified && !job.noMail) {
        __archNotify(job, pdf, null);
        job.notified = true;
        save();
      }
      if ((job.attempts || 0) + 1 >= ARCH.MAX_ATTEMPTS - 1) {
        // Dernière chance : on n'attend plus SharePoint, le PDF part par courriel
        job.spFailed = true;
        job.spError = String(spErr && spErr.message || spErr);
        save();
      } else {
        throw spErr;
      }
    }
  }
  if (job.spName && job.spName !== job.filename) {
    displayPath = displayPath.replace(job.filename, job.spName);
  }

  // d) Avis prévu par Code.gs (accident, registre) : lien direct vers le PDF
  if ((job.data || {}).notify && !job.notified && !job.noMail) {
    __archNotify(job, pdf, displayPath);
    job.notified = true;
    save();
  }

  // e) Courriel à Francis s'il y a des non-conformités
  if (info.ncList.length && !job.mailed && !job.noMail) {
    __archMailNc(job, info, pdf, displayPath, spOn);
    job.mailed = true;
    save();
  }

  // f) Journal
  if (!job.logged) {
    var statut = job.spUrl ? 'Classé dans SharePoint'
      : (job.spFailed ? 'Échec SharePoint — PDF envoyé par courriel si NC' : 'SharePoint non activé');
    __archLog([new Date(), kindDef.label, __archPad(job.number), info.dateIso, info.person, info.ncList.length,
      job.spName || job.filename, job.spUrl ? displayPath : '', job.spUrl || '', statut, job.spError || '']);
    job.logged = true;
    save();
  }
}

function __archNextNumber(kind, year) {
  var props = PropertiesService.getScriptProperties();
  var key = 'arch_num_' + kind + '_' + year;
  var n = parseInt(props.getProperty(key) || '0', 10) + 1;
  props.setProperty(key, String(n));
  return n;
}

function __archLog(row) {
  var sh = getSheet(ARCH.LOG_SHEET);
  if (sh.getLastRow() === 0) {
    sh.appendRow(['Horodatage', 'Formulaire', 'N°', 'Date du formulaire', 'Rempli par', 'NC', 'Fichier', 'Chemin SharePoint', 'Lien', 'Statut', 'Remarque']);
    sh.getRange(1, 1, 1, 11).setFontWeight('bold');
    sh.setFrozenRows(1);
    sh.getRange('C:D').setNumberFormat('@');
  }
  sh.appendRow(row);
}

function __archAlertAdmin(job) {
  // L'avis aux destinataires (accident, registre) ne doit jamais se perdre : envoi avec le PDF joint
  try {
    var n = (job.data || {}).notify;
    if (n && !job.notified && !job.noMail) {
      var b = null;
      try { b = __archPdf(job, __archDescribe(job)); } catch (eP) { console.error('Archivage : PDF de secours impossible : ' + eP); }
      __archNotify(job, b, null);
      job.notified = true;
    }
  } catch (e0) { console.error('Archivage : avis de secours impossible : ' + e0); }
  try {
    __mail({
      to: ARCH.ADMIN,
      name: 'Camps NT – Usine',
      subject: '[Usine] Archivage PDF en échec – ' + (job.filename || job.source),
      htmlBody: '<p>Un formulaire n\'a pas pu être archivé après ' + job.attempts + ' tentatives.</p>'
        + '<p><b>Formulaire :</b> ' + __archEsc(job.source) + ' ' + __archEsc(job.filename || '') + '<br>'
        + '<b>Erreur :</b> ' + __archEsc(job.lastError || '') + '</p>'
        + '<p>Les données sont toujours dans le Google Sheet. Le fichier de file a été déplacé dans le dossier Google Drive « '
        + __archEsc(ARCH.ERROR_FOLDER) + ' » (compte ntcamps0126).</p>'
    });
  } catch (e) { console.error('Archivage : avis administrateur impossible : ' + e); }
}

// ════════════════════════════════════════════════════════════
// 3. LECTURE DES FORMULAIRES
// ════════════════════════════════════════════════════════════
function __archDescribe(job) {
  var d = job.data || {};
  var r = { kind: '', person: '', date: '', ncList: [] };
  switch (job.source) {
    case 'insp':
      r.kind = 'insp_' + (d.type || 'usine');
      if (!ARCH_KINDS[r.kind]) r.kind = 'insp_usine';
      r.person = d.inspector; r.date = d.date;
      if (d.unite) {
        var __u = String(d.unite).trim();
        if (d.type === 'fermeture') { r.prefix = r.group = __u; }  // module : unité en tête, un dossier par module
        else { r.codeUnit = __u; r.titleSuffix = ' — unité ' + __u; } // appareil : unité après le type (…_Inspection-chariot_001_…)
      }
      r.ncList = (d.ncItems || []).filter(function (n) { return n.code === 'NC' || n.code === 'PC'; })
        .map(function (n) { return { code: n.code, text: n.item, section: n.section, note: n.corr }; });
      break;
    case 'f03':
      r.kind = 'f03'; r.person = d.nom; r.date = d.date;
      if (d.unite) { r.prefix = r.group = String(d.unite).trim(); }  // un dossier par unité de module
      break;
    case 'cq':
      var v = d.visit || {};
      r.kind = 'cq'; r.person = v.inspector; r.date = v.date || v.terminatedAt;
      if (d.unit) { r.prefix = r.group = String(d.unit).trim(); }      // un dossier par unité de module
      r.ncList = (v.ncItems || []).map(function (n) { return { code: 'NC', text: n.text, note: n.note }; });
      break;
    case 'materiel':
      r.kind = 'materiel'; r.person = d.contremaitre; r.date = d.date;
      if (d.projet) r.prefix = String(d.projet).trim();               // projet en tête du nom
      break;
    case 'accident':
      var a = d.resume || {};
      r.kind = 'accident'; r.person = ((a.prenom || '') + ' ' + (a.nom || '')).trim(); r.date = a.date; break;
    case 'registre':
      var e = d.entree || {};
      r.kind = 'registre'; r.person = e.secouruNom || e.inscritPar; r.date = e.date;
      // Un sous-dossier par type d'événement (Incident, Premiers secours, Accident)
      r.group = e.typeEvenement || 'Non classé';
      if (e.typeEvenement) { r.code = 'Registre-' + __archSlug(e.typeEvenement); r.titleSuffix = ' — ' + e.typeEvenement; }
      break;
    default:
      throw new Error('Type de formulaire inconnu : ' + job.source);
  }
  r.dateIso = __archIsoDate(r.date) || __archIsoDate(job.queuedAt);
  r.year = r.dateIso.slice(0, 4);
  r.label = ARCH_KINDS[r.kind].label;
  // Titre affiché (PDF, objet du courriel NC) : « Unité — Formulaire » ou « Formulaire — unité 001 »
  r.title = r.titleSuffix ? r.label + r.titleSuffix : (r.prefix ? r.prefix + ' — ' + r.label : r.label);
  return r;
}

// ════════════════════════════════════════════════════════════
// 4. PDF
// ════════════════════════════════════════════════════════════
function __archPdf(job, info) {
  var d = job.data || {};
  if ((job.source === 'accident' || job.source === 'registre') && d.pdfBase64) {
    var b64 = String(d.pdfBase64).replace(/^data:[^,]*,/, '');
    return Utilities.newBlob(Utilities.base64Decode(b64), 'application/pdf', job.filename);
  }
  var html = __archHtml(job, info);
  return Utilities.newBlob(html, 'text/html', 'formulaire.html').getAs('application/pdf').setName(job.filename);
}

function __archHtml(job, info) {
  var d = job.data || {};
  var body = '';
  if (job.source === 'insp') body = __archHtmlInsp(d);
  else if (job.source === 'f03') body = __archHtmlF03(d);
  else if (job.source === 'cq') body = __archHtmlCq(d);
  else if (job.source === 'materiel') body = __archHtmlMat(d);
  else if (job.source === 'accident') body = __archHtmlAcc(d.resume || {});
  else if (job.source === 'registre') body = __archHtmlReg(d.entree || {});
  else body = '<p>' + __archEsc(JSON.stringify(d)) + '</p>';
  return __archShell(info, job, body);
}

function __archShell(info, job, body) {
  var logo = __archLogo();
  return '<html><head><meta charset="utf-8"><style>'
    + 'body{font-family:Arial,Helvetica,sans-serif;font-size:10.5pt;color:#1a1a1a;margin:0}'
    + 'h1{font-size:17pt;margin:0 0 2px;color:#04342C}'
    + 'h2{font-size:12pt;margin:18px 0 6px;color:#04342C;border-bottom:1.5px solid #04342C;padding-bottom:3px}'
    + 'table{border-collapse:collapse;width:100%}'
    + 'td,th{padding:5px 7px;vertical-align:top;text-align:left}'
    + '.meta td{border-bottom:1px solid #e3e3e3}.meta td.k{color:#666;width:32%}'
    + '.list th{color:#04342C;font-size:9.5pt;border-bottom:1.5px solid #04342C}.list td{border-bottom:1px solid #e3e3e3;font-size:9.5pt}'
    + '.sec td{background:#EEF3F1;font-weight:bold;color:#04342C;font-size:9.5pt}'
    + '.badge{display:inline-block;padding:2px 7px;border-radius:4px;font-weight:bold;font-size:8.5pt;white-space:nowrap}'
    + '.box{background:#f5f5f2;border-radius:6px;padding:9px 11px;white-space:pre-wrap}'
    + '.nc{border-left:4px solid #B3261E;background:#FDECEA;padding:8px 10px;margin:6px 0;border-radius:4px}'
    + '.muted{color:#777;font-size:8.5pt}'
    + 'img.ph{max-width:240px;max-height:200px;border:1px solid #ddd;border-radius:4px;margin:5px 6px 0 0}'
    + '</style></head><body>'
    + '<table><tr>'
    + (logo ? '<td style="width:62px;padding:0"><img src="' + logo + '" style="width:54px"></td>' : '')
    + '<td style="padding:0 0 0 4px"><div class="muted">CAMPS NT · USINE DE FABRICATION MODULAIRE</div>'
    + '<h1>' + __archEsc(info.title || info.label) + '</h1></td>'
    + '<td style="padding:0;text-align:right;white-space:nowrap"><div style="font-size:15pt;font-weight:bold;color:#D9730D">N° ' + __archPad(job.number) + '</div>'
    + '<div class="muted">' + __archEsc(job.year) + '</div></td>'
    + '</tr></table>'
    + '<div style="border-top:2px solid #04342C;margin:8px 0 4px"></div>'
    + body
    + '<p class="muted" style="margin-top:22px;border-top:1px solid #ddd;padding-top:6px">Document généré automatiquement par l\'application Camps NT – Usine le '
    + __archEsc(__archDateLong(new Date())) + '. Fichier : ' + __archEsc(job.filename) + '</p>'
    + '</body></html>';
}

function __archMeta(rows) {
  return '<table class="meta">' + rows.filter(function (r) { return r[1] !== undefined && r[1] !== null && r[1] !== ''; })
    .map(function (r) { return '<tr><td class="k">' + __archEsc(r[0]) + '</td><td>' + (r[2] ? r[1] : __archEsc(r[1])) + '</td></tr>'; }).join('') + '</table>';
}

function __archBadge(code) {
  var c = ARCH_CODES[code] || { label: code || '—', color: '#555', bg: '#eee' };
  return '<span class="badge" style="color:' + c.color + ';background:' + c.bg + '">' + __archEsc(c.label) + '</span>';
}

function __archScores(scores) {
  var s = scores || {};
  var parts = [];
  ['C', 'PC', 'NC', 'NA', 'SO', 'REV'].forEach(function (k) { if (s[k]) parts.push(__archBadge(k) + ' ' + s[k]); });
  return parts.join(' &nbsp; ');
}

function __archHtmlInsp(d) {
  var h = __archMeta([
    ['Date de l\'inspection', __archDateLong(d.date)],
    [d.type === 'fermeture' ? 'Numéro d\'unité (module)' : 'Unité', d.unite],
    ['Inspecteur', d.inspector],
    ['Résultat', __archScores(d.scores), true]
  ]);
  if (d.notes) h += '<h2>Notes générales</h2><div class="box">' + __archEsc(d.notes) + '</div>';
  var nc = (d.ncItems || []).filter(function (n) { return n.code === 'NC' || n.code === 'PC'; });
  if (nc.length) {
    h += '<h2>Non-conformités (' + nc.length + ')</h2>';
    nc.forEach(function (n) {
      h += '<div class="nc">' + __archBadge(n.code) + ' <b>' + __archEsc(n.item) + '</b>'
        + (n.section ? '<div class="muted">' + __archEsc(n.section) + '</div>' : '')
        + (n.corr ? '<div style="margin-top:4px">→ ' + __archEsc(n.corr) + '</div>' : '')
        + (n.regle ? '<div class="muted">Réglé sur place</div>' : '')
        + (n.photo ? '<div><img class="ph" src="' + n.photo + '"></div>' : '')
        + '</div>';
    });
  }
  if (d.items && d.items.length) {
    h += '<h2>Liste de vérification complète</h2><table class="list"><tr><th>Élément vérifié</th><th style="width:22%">Résultat</th><th style="width:30%">Correctif / note</th></tr>';
    var cur = null;
    d.items.forEach(function (it) {
      if (it.section !== cur) { cur = it.section; h += '<tr class="sec"><td colspan="3">' + __archEsc(cur) + '</td></tr>'; }
      h += '<tr><td>' + __archEsc(it.item) + '</td><td>' + __archBadge(it.code) + '</td><td>' + __archEsc(it.corr || '') + '</td></tr>';
    });
    h += '</table>';
  } else {
    h += '<p class="muted">Liste détaillée non disponible pour ce formulaire (envoyé par une ancienne version de l\'application) : seuls le résultat et les non-conformités sont présentés.</p>';
  }
  return h;
}

function __archHtmlF03(d) {
  var els = d.elements;
  if (typeof els === 'string') { try { els = JSON.parse(els); } catch (e) { els = [els]; } }
  var h = __archMeta([
    ['Date', __archDateLong(d.date)],
    ['Soumis par', d.nom],
    ['Numéro d\'unité', d.unite],
    ['Numéro de page', d.page],
    ['Éléments concernés', (els || []).join(' · ')]
  ]);
  h += '<h2>Description de la modification</h2><div class="box">' + __archEsc(d.description || '') + '</div>';
  if (d.schema) h += '<h2>Schéma</h2><img src="' + d.schema + '" style="max-width:100%;border:1px solid #ddd;border-radius:4px">';
  if (d.photo) h += '<h2>Photo</h2><img class="ph" style="max-width:420px;max-height:340px" src="' + d.photo + '">';
  else h += '<h2>Photo</h2><p class="muted">Aucune photo jointe au formulaire.</p>';
  return h;
}

function __archHtmlCq(d) {
  var v = d.visit || {};
  var ph = { avant: 'Avant les travaux', pendant: 'Pendant les travaux', apres: 'Après les travaux' }[v.phase] || v.phase;
  var h = __archMeta([
    ['Unité (module)', d.unit],
    ['Type de module', d.type],
    ['Phase', ph],
    ['Inspecteur', v.inspector],
    ['Date', __archDateLong(v.date || v.terminatedAt)],
    ['Résultat', __archScores(v.scores) + (v.total ? ' &nbsp; / ' + v.total + ' éléments' : ''), true]
  ]);
  if (v.globalNote) h += '<h2>Note générale</h2><div class="box">' + __archEsc(v.globalNote) + '</div>';
  var nc = v.ncItems || [];
  if (nc.length) {
    h += '<h2>Non-conformités (' + nc.length + ')</h2>';
    nc.forEach(function (n) {
      h += '<div class="nc">' + __archBadge('NC') + ' <b>' + __archEsc(n.text) + '</b>'
        + (n.note ? '<div style="margin-top:4px">→ ' + __archEsc(n.note) + '</div>' : '')
        + (n.photo ? '<div><img class="ph" src="' + n.photo + '"></div>' : '') + '</div>';
    });
  } else {
    h += '<h2>Non-conformités</h2><p>Aucune non-conformité relevée.</p>';
  }
  var notes = v.otherNotes || [];
  if (notes.length) {
    h += '<h2>Autres notes</h2><table class="list"><tr><th>Élément</th><th style="width:20%">Résultat</th><th style="width:35%">Note</th></tr>';
    notes.forEach(function (n) {
      h += '<tr><td>' + __archEsc(n.text) + (n.photo ? '<div><img class="ph" src="' + n.photo + '"></div>' : '') + '</td><td>' + __archBadge(n.code) + '</td><td>' + __archEsc(n.note || '') + '</td></tr>';
    });
    h += '</table>';
  }
  var photos = v.globalPhotos || [];
  if (photos.length) {
    h += '<h2>Photos générales</h2>' + photos.map(function (p) { return '<img class="ph" src="' + (p && p.src ? p.src : p) + '">'; }).join('');
  }
  return h;
}

function __archHtmlMat(d) {
  var nat = { manque: 'Manque', surplus: 'Surplus', remplacer: 'Remplacer', ajouter: 'Ajouter', retirer: 'Retirer' }[d.nature] || d.nature;
  return __archMeta([
    ['Date', __archDateLong(d.date)],
    ['Projet', d.projet],
    ['Nature de la modification', nat],
    ['Item concerné', d.item],
    ['Nouvel item', d.itemNouveau],
    ['Quantité', d.quantite],
    ['Contremaître', d.contremaitre],
    ['Référence', d.id]
  ]);
}

// PDF reconstitués (reprise) : le PDF original du rapport d'accident ou du registre n'a pas été conservé
function __archReconstNote() {
  return '<p class="muted" style="margin-top:14px;border:1px solid #ddd;border-radius:4px;padding:6px 8px">'
    + 'Document reconstitué à partir des données enregistrées dans l\'application. Le PDF original n\'a pas été conservé.</p>';
}

function __archHtmlAcc(a) {
  var h = __archMeta([
    ['Date de l\'événement', __archDateLong(a.date)],
    ['Heure', a.heure],
    ['Déclaré le', a.declare],
    ['Entreprise', a.entreprise],
    ['Établissement', a.etablissement],
    ['Département', a.departement],
    ['Travailleur', ((a.prenom || '') + ' ' + (a.nom || '')).trim()],
    ['Poste', a.poste],
    ['Lieu', a.lieu],
    ['Supérieur immédiat', a.superviseur],
    ['Témoins', a.temoins === 'oui' ? 'Oui' : (a.temoins === 'non' ? 'Non' : a.temoins)],
    ['Noms des témoins', a.temoinsNoms],
    ['Personne étrangère à l\'entreprise', a.etranger],
    ['Précisions', a.etrangerPrec],
    ['Premiers soins', a.soins],
    ['Secouriste', a.secouriste],
    ['Photos ou croquis', a.photos === 'oui' ? 'Oui' : (a.photos === 'non' ? 'Non' : a.photos)]
  ]);
  if (a.declaration) h += '<h2>Déclaration</h2><div class="box">' + __archEsc(a.declaration) + '</div>';
  return h + __archReconstNote();
}

function __archHtmlReg(e) {
  function sig(label, uri) {
    return /^data:image\//.test(String(uri || '')) ? '<div style="display:inline-block;margin:6px 18px 0 0"><div class="muted">' + label + '</div><img src="' + uri + '" style="max-width:220px;max-height:90px;border-bottom:1px solid #999"></div>' : '';
  }
  var h = __archMeta([
    ['Type d\'événement', e.typeEvenement || 'Non précisé'],
    ['Entrée', e.id],
    ['Date et heure', __archDateLong(e.date) + (e.heure ? ' à ' + e.heure : '')],
    ['Établissement', e.etablissement],
    ['Lieu', e.lieu],
    ['Personne secourue', e.secouruNom],
    ['Métier ou fonction', e.metier],
    ['Absente au-delà de la journée', e.absent === 'oui' ? 'Oui' : 'Non'],
    ['Secouriste', e.secouristeNom],
    ['Inscrit par', e.inscritPar]
  ]);
  h += '<h2>Description et causes</h2><div class="box">' + __archEsc(e.description || '') + '</div>';
  h += '<h2>Blessure ou malaise</h2><div class="box">' + __archEsc(e.blessure || '') + '</div>';
  if (e.secours) h += '<h2>Premiers secours et transport</h2><div class="box">' + __archEsc(e.secours) + '</div>';
  h += '<h2>Mesures correctives</h2>' + __archMeta([
    ['Mesures', e.mesures || 'À compléter'], ['Personne responsable', e.responsable], ['Date de mise en place', e.dateMesure ? __archDateLong(e.dateMesure) : '']
  ]);
  var sigs = sig('Signature de la personne secourue', e.sigSecouru) + sig('Signature du secouriste', e.sigSecouriste);
  if (sigs) h += '<h2>Signatures</h2>' + sigs;
  return h + __archReconstNote();
}

function __archLogo() {
  var cache = CacheService.getScriptCache();
  var hit = cache.get('arch_logo');
  if (hit) return hit === 'none' ? '' : hit;
  try {
    var r = UrlFetchApp.fetch(ARCH.LOGO_URL, { muteHttpExceptions: true });
    if (r.getResponseCode() === 200) {
      var uri = 'data:image/png;base64,' + Utilities.base64Encode(r.getContent());
      if (uri.length < 95000) { cache.put('arch_logo', uri, 21600); return uri; }
    }
  } catch (e) {}
  cache.put('arch_logo', 'none', 3600);
  return '';
}

// ════════════════════════════════════════════════════════════
// 5. SHAREPOINT (Microsoft Graph, accès limité au site 5000_Usine)
// ════════════════════════════════════════════════════════════
function __archSpEnabled() {
  var p = PropertiesService.getScriptProperties();
  return String(p.getProperty('ARCH_SP_ACTIF') || '').toLowerCase() === 'oui' && !!p.getProperty('MS_CLIENT_SECRET');
}

function __archToken() {
  var cache = CacheService.getScriptCache();
  var tok = cache.get('arch_ms_token');
  if (tok) return tok;
  var secret = PropertiesService.getScriptProperties().getProperty('MS_CLIENT_SECRET');
  var r = UrlFetchApp.fetch('https://login.microsoftonline.com/' + ARCH.MS_TENANT_ID + '/oauth2/v2.0/token', {
    method: 'post',
    payload: { client_id: ARCH.MS_CLIENT_ID, client_secret: secret, scope: 'https://graph.microsoft.com/.default', grant_type: 'client_credentials' },
    muteHttpExceptions: true
  });
  if (r.getResponseCode() !== 200) throw new Error('Jeton Microsoft refusé (' + r.getResponseCode() + ') : ' + r.getContentText().slice(0, 300));
  var j = JSON.parse(r.getContentText());
  cache.put('arch_ms_token', j.access_token, Math.max(60, Math.min(3000, (j.expires_in || 3600) - 300)));
  return j.access_token;
}

function __archGraph(method, path, body, contentType) {
  var opt = { method: method, headers: { Authorization: 'Bearer ' + __archToken() }, muteHttpExceptions: true };
  if (body !== undefined) { opt.payload = body; opt.contentType = contentType || 'application/json'; }
  var r = UrlFetchApp.fetch('https://graph.microsoft.com/v1.0' + path, opt);
  var code = r.getResponseCode();
  var txt = r.getContentText();
  return { code: code, json: (function () { try { return JSON.parse(txt); } catch (e) { return null; } })(), text: txt };
}

function __archDriveId() {
  var props = PropertiesService.getScriptProperties();
  var id = props.getProperty('arch_sp_drive_id');
  if (id) return id;
  var s = __archGraph('get', '/sites/' + ARCH.SP_HOST + ':' + ARCH.SP_SITE_PATH);
  if (s.code !== 200) throw new Error('Site SharePoint introuvable ou accès refusé (' + s.code + ') : ' + s.text.slice(0, 300));
  var dr = __archGraph('get', '/sites/' + s.json.id + '/drive');
  if (dr.code !== 200) throw new Error('Bibliothèque SharePoint inaccessible (' + dr.code + ') : ' + dr.text.slice(0, 300));
  props.setProperty('arch_sp_drive_id', dr.json.id);
  return dr.json.id;
}

function __archEncPath(path) {
  return path.split('/').map(function (s) { return encodeURIComponent(s); }).join('/');
}

function __archEnsureFolder(driveId, path) {
  var cache = CacheService.getScriptCache();
  var ckey = 'arch_f_' + (PropertiesService.getScriptProperties().getProperty('arch_cache_gen') || '0') + '_' + Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, path, Utilities.Charset.UTF_8)
    .map(function (b) { return ('0' + (b & 255).toString(16)).slice(-2); }).join('');
  if (cache.get(ckey)) return;
  var segs = path.split('/'), parent = '';
  segs.forEach(function (seg) {
    var full = parent ? parent + '/' + seg : seg;
    var g = __archGraph('get', '/drives/' + driveId + '/root:/' + __archEncPath(full));
    if (g.code === 404) {
      var url = parent ? '/drives/' + driveId + '/root:/' + __archEncPath(parent) + ':/children' : '/drives/' + driveId + '/root/children';
      var c = __archGraph('post', url, JSON.stringify({ name: seg, folder: {}, '@microsoft.graph.conflictBehavior': 'fail' }));
      if (c.code !== 201 && c.code !== 409) throw new Error('Création du dossier « ' + full + ' » impossible (' + c.code + ') : ' + c.text.slice(0, 300));
    } else if (g.code !== 200) {
      throw new Error('Dossier « ' + full + ' » inaccessible (' + g.code + ') : ' + g.text.slice(0, 300));
    }
    parent = full;
  });
  cache.put(ckey, '1', 21600);
}

function __archSpUpload(folderPath, filename, blob) {
  var driveId = __archDriveId();
  __archEnsureFolder(driveId, folderPath);
  var target = '/drives/' + driveId + '/root:/' + __archEncPath(folderPath + '/' + filename);
  var bytes = blob.getBytes();
  var res;
  if (bytes.length < 3500000) {
    res = __archGraph('put', target + ':/content?%40microsoft.graph.conflictBehavior=rename', bytes, 'application/pdf');
    if (res.code !== 200 && res.code !== 201) throw new Error('Dépôt SharePoint refusé (' + res.code + ') : ' + res.text.slice(0, 300));
    return res.json;
  }
  // Gros fichier : session de téléversement par morceaux
  var s = __archGraph('post', target + ':/createUploadSession', JSON.stringify({ item: { '@microsoft.graph.conflictBehavior': 'rename' } }));
  if (s.code !== 200) throw new Error('Session de dépôt SharePoint refusée (' + s.code + ') : ' + s.text.slice(0, 300));
  var url = s.json.uploadUrl, chunk = 327680 * 10, total = bytes.length;
  for (var off = 0; off < total; off += chunk) {
    var end = Math.min(off + chunk, total);
    var r = UrlFetchApp.fetch(url, {
      method: 'put', payload: bytes.slice(off, end), contentType: 'application/octet-stream', muteHttpExceptions: true,
      headers: { 'Content-Range': 'bytes ' + off + '-' + (end - 1) + '/' + total }
    });
    var c = r.getResponseCode();
    if (end === total) {
      if (c !== 200 && c !== 201) throw new Error('Dépôt SharePoint (fin) refusé (' + c + ') : ' + r.getContentText().slice(0, 300));
      return JSON.parse(r.getContentText());
    }
    if (c !== 202) throw new Error('Dépôt SharePoint (morceau) refusé (' + c + ') : ' + r.getContentText().slice(0, 300));
  }
}

// ════════════════════════════════════════════════════════════
// 6. COURRIEL À FRANCIS (non-conformités)
// ════════════════════════════════════════════════════════════
function __archMailNc(job, info, pdf, displayPath, spOn) {
  var n = info.ncList.length;
  var subject = '[Usine] ⚠ ' + n + ' NC – ' + (info.title || info.label).replace(/ — /g, ' – ') + ' – n° ' + __archPad(job.number) + ' – ' + __archDateShort(info.dateIso);
  var list = info.ncList.map(function (x) {
    var lab = x.code === 'PC' ? ' <span style="color:#8A5A00">(partiellement conforme)</span>' : '';
    return '<li style="margin:3px 0"><b>' + __archEsc(x.text) + '</b>' + lab + (x.note ? ' : ' + __archEsc(x.note) : '') + '</li>';
  }).join('');
  var what = job.source === 'cq'
    ? 'le contrôle qualité du module ' + __archEsc((job.data || {}).unit || '') + ' (n° ' + __archPad(job.number) + ')'
    : 'le formulaire « ' + __archEsc(info.title || info.label) + ' » (n° ' + __archPad(job.number) + ')';
  var link, attachments = [];
  if (job.spUrl) {
    link = '<p><a href="' + job.spUrl + '" style="display:inline-block;background:#04342C;color:#fff;padding:9px 16px;border-radius:6px;text-decoration:none;font-weight:bold">Ouvrir le PDF</a></p>'
      + '<p style="color:#555;font-size:12px">Chemin : ' + __archEsc(displayPath) + '</p>';
  } else {
    attachments.push(pdf);
    link = '<p>Le PDF est en pièce jointe.</p>'
      + (job.spFailed ? '<p style="color:#B3261E;font-size:12px">Le classement dans SharePoint a échoué ; le PDF n\'a pas été déposé dans ' + __archEsc(ARCH.SP_SITE_LABEL) + '.</p>'
        : (spOn ? '' : '<p style="color:#777;font-size:12px">Le classement automatique dans SharePoint n\'est pas encore activé.</p>'));
  }
  var html = '<div style="font-family:Arial,sans-serif;font-size:14px;color:#1a1a1a;max-width:620px">'
    + '<p>Bonjour Francis,</p>'
    + '<p>' + __archEsc(info.person || 'Un employé') + ' a relevé <b>' + n + ' non-conformité' + (n > 1 ? 's' : '') + '</b> dans ' + what
    + ', le ' + __archEsc(__archDateLong(info.dateIso)) + ' :</p>'
    + '<ul style="padding-left:20px">' + list + '</ul>'
    + link
    + '<p style="color:#999;font-size:12px;margin-top:20px">Courriel envoyé automatiquement par l\'application Camps NT – Usine.</p></div>';
  __mail({ to: ARCH.FRANCIS, replyTo: ARCH.ADMIN, name: 'Camps NT – Usine', subject: subject, htmlBody: html, attachments: attachments });
}

// Avis aux destinataires habituels (accident : Jeannot et Jimmy ; registre : idem)
function __archNotify(job, pdf, displayPath) {
  var n = job.data.notify;
  var block, attachments = [];
  if (job.spUrl) {
    block = '<p style="margin-top:14px"><a href="' + job.spUrl + '" style="display:inline-block;background:#04342C;color:#fff;padding:9px 16px;border-radius:6px;text-decoration:none;font-weight:bold">Ouvrir le PDF</a></p>'
      + '<p style="color:#555;font-size:12px">Chemin : ' + __archEsc(displayPath || '') + '</p>';
  } else {
    if (pdf) attachments.push(pdf);
    block = !pdf ? '<p style="margin-top:14px;color:#777">Le PDF n\'a pas pu être produit ; les données sont dans l\'application.</p>' : '<p style="margin-top:14px">Le PDF est en pièce jointe.</p>'
      + '<p style="color:#777;font-size:12px">Le classement dans SharePoint est retardé ; le PDF y sera déposé dès que possible.</p>';
  }
  var opt = { to: n.to, name: n.name, subject: n.subject, htmlBody: n.html + block, attachments: attachments };
  var inline = __archInlineImages(n.images);
  if (inline) opt.inlineImages = inline;
  if (n.replyTo) opt.replyTo = n.replyTo;
  __mail(opt);
}

// { nom: 'data:image/png;base64,…' } → { nom: Blob } pour MailApp (inlineImages, balises <img src="cid:nom">)
function __archInlineImages(map) {
  if (!map) return undefined;
  var out = {}, n = 0;
  Object.keys(map).forEach(function (k) {
    var m = /^data:([^;,]+);base64,(.*)$/.exec(String(map[k] || ''));
    if (!m) return;
    try { out[k] = Utilities.newBlob(Utilities.base64Decode(m[2]), m[1], k + (m[1] === 'image/png' ? '.png' : '.jpg')); n++; }
    catch (e) { console.error('Image ' + k + ' illisible : ' + e); }
  });
  return n ? out : undefined;
}

// Envoi de tous les courriels du script (Code.gs et Archive.gs). Gère le mode test (ARCH_TEST_DEST).
function __mail(opt) {
  opt.name = ARCH.SENDER_NAME;
  var test = '';
  try { test = PropertiesService.getScriptProperties().getProperty('ARCH_TEST_DEST') || ''; } catch (e) {}
  if (test) {
    var real = [opt.to, opt.cc ? 'cc : ' + opt.cc : '', opt.bcc ? 'cci : ' + opt.bcc : ''].filter(String).join(' ; ');
    opt.to = test;
    delete opt.cc; delete opt.bcc;
    opt.htmlBody = '<div style="background:#FFF4D6;border:1px solid #E0B44C;border-radius:6px;padding:8px 12px;margin-bottom:14px;font-family:Arial,sans-serif;font-size:12px;color:#5A3E00">'
      + '<b>MODE TEST</b> — en temps normal, ce courriel serait envoyé à : <b>' + __archEsc(real) + '</b></div>' + (opt.htmlBody || '');
  }
  if (!opt.inlineImages) delete opt.inlineImages;
  return MailApp.sendEmail(opt);
}

// ════════════════════════════════════════════════════════════
// 7. OUTILS
// ════════════════════════════════════════════════════════════
function __archEsc(s) { return String(s == null ? '' : s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;'); }
function __archPad(n) { return ('0000' + n).slice(-4); }

function __archSlug(s) {
  return String(s).trim().replace(/[\\\/:*?"<>|#%&{}~]/g, '').replace(/\s+/g, '-').replace(/-+/g, '-').slice(0, 60).replace(/[.\-]+$/, '') || 'Inconnu';
}

// Nom de dossier SharePoint valide (caractères interdits retirés, pas de point ni d'espace final)
function __archFolderName(s) {
  return String(s).replace(/[\\\/:*?"<>|#%]/g, '-').replace(/\s+/g, ' ').trim().replace(/[. ]+$/, '').slice(0, 80) || 'Sans unité';
}

function __archIsoDate(v) {
  if (!v) return '';
  if (v instanceof Date) return Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  var s = String(v);
  if (/^\d{4}-\d{2}-\d{2}$/.test(s)) return s;
  var d = new Date(s);
  if (isNaN(d.getTime())) return '';
  return Utilities.formatDate(d, Session.getScriptTimeZone(), 'yyyy-MM-dd');
}

function __archDateShort(iso) {
  var x = __archIsoDate(iso); if (!x) return '';
  var p = x.split('-'); return parseInt(p[2], 10) + ' ' + ARCH_MOIS[parseInt(p[1], 10) - 1] + ' ' + p[0];
}
function __archDateLong(v) {
  var x = __archIsoDate(v); if (!x) return '';
  var p = x.split('-'); var j = parseInt(p[2], 10);
  return (j === 1 ? '1er' : j) + ' ' + ARCH_MOIS_LONG[parseInt(p[1], 10) - 1] + ' ' + p[0];
}

// ════════════════════════════════════════════════════════════
// 8. À EXÉCUTER À LA MAIN DANS L'ÉDITEUR
// ════════════════════════════════════════════════════════════

// Fabrique un PDF d'exemple de chaque type dans le dossier Google Drive
// « Camps NT Usine – PDF de test ». Aucun courriel, aucun dépôt SharePoint, aucun numéro consommé.
function __archTestPdfs() {
  var out = __archFolder(ARCH.TEST_FOLDER);
  __archSamples().forEach(function (job, i) {
    job.number = 9000 + i;
    var info = __archDescribe(job);
    job.year = info.year;
    job.filename = 'TEST_' + info.dateIso + '_' + __archPad(job.number) + '_' + (info.code || ARCH_KINDS[info.kind].code) + '_' + __archSlug(info.person) + '.pdf';
    out.createFile(__archPdf(job, info));
  });
  Logger.log('PDF de test créés dans le dossier Google Drive : ' + ARCH.TEST_FOLDER + ' — ' + out.getUrl());
}

// Vérifie l'accès SharePoint (jeton, site, dossier) sans déposer de formulaire.
function __archTestSharePoint() {
  var driveId = __archDriveId();
  __archEnsureFolder(driveId, ARCH.SP_ROOT);
  Logger.log('Accès SharePoint OK : site ' + ARCH.SP_SITE_PATH + ', dossier « ' + ARCH.SP_ROOT + ' » prêt.');
}

// Force le traitement immédiat de la file (utile après une panne).
function __archTraiterMaintenant() { __archProcess(); }

function __archSamples() {
  var px = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==';
  return [
    { source: 'insp', queuedAt: new Date().toISOString(), data: {
      id: 'INS-TEST', type: 'chariot', date: '2026-12-02', inspector: 'Jean Tremblay', notes: 'Inspection de test — à ignorer.',
      scores: { C: 3, NC: 1, SO: 1 },
      ncItems: [{ section: 'B) Essais et fonctionnement', item: 'Avertisseurs visuels et sonores', code: 'NC', corr: 'Klaxon ne s\'active pas', photo: '' }],
      items: [
        { section: 'A) Inspection avant démarrage', item: 'Niveau des fluides', code: 'C', corr: '' },
        { section: 'A) Inspection avant démarrage', item: 'Plaque signalétique lisible', code: 'C', corr: '' },
        { section: 'B) Essais et fonctionnement', item: 'Avertisseurs visuels et sonores', code: 'NC', corr: 'Klaxon ne s\'active pas' },
        { section: 'B) Essais et fonctionnement', item: 'Commandes de déplacement et de freinage', code: 'C', corr: '' },
        { section: 'B) Essais et fonctionnement', item: 'Ceinture de sécurité', code: 'SO', corr: '' }
      ] } },
    { source: 'f03', queuedAt: new Date().toISOString(), data: {
      id: 'F03-TEST', date: '2026-12-02', nom: 'Marie Côté', unite: 'U-1234', page: '7',
      elements: ['Porte', 'Électricité'], description: 'Déplacer la porte de 30 cm vers la gauche (test).', schema: px, photo: '' } },
    { source: 'cq', queuedAt: new Date().toISOString(), data: {
      unit: 'U-1234', type: 'Dortoir', visit: { phase: 'pendant', date: '2026-12-02', inspector: 'Luc Gagnon', globalNote: 'Visite de test.',
        scores: { C: 18, NC: 2, NA: 1, REV: 0 }, total: 21,
        ncItems: [{ text: 'Les soudures sont uniformes et lisses', note: 'Porosité au coin nord-est', photo: '' }, { text: 'Aucune rouille importante', note: 'Rouille sous la porte', photo: '' }],
        otherNotes: [{ text: 'La peinture est saine', code: 'C', note: 'Retouche faite', photo: '' }], globalPhotos: [] } } },
    { source: 'materiel', queuedAt: new Date().toISOString(), data: {
      id: 'MAT-TEST', projet: 'Projet test', nature: 'manque', item: 'Vis 2 1/2 po', itemNouveau: '', quantite: '200', contremaitre: 'Pierre Lavoie', date: new Date().toISOString() } }
  ];
}
