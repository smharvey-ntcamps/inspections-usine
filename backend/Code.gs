const SHEET_ID = '1GbpNqM3ibAvrL1E47gVjhUB2e2EmEaX0LVMxDrN-4y8';
const INSP_SHEET = 'Inspections';
const MOD_SHEET = 'Modifications';
const SUIVI_SHEET = 'Suivi';
const JOURNAL_SHEET = 'Journal';
const NC_STATUT_SHEET = 'NC_Statuts';
const NC_JOURNAL_SHEET = 'NC_Journal';
const MAT_SHEET = 'MaterielAjustements';
const CQ_MODULES_SHEET = 'CQ_Modules';
const CQ_VISITES_SHEET = 'CQ_Visites';
const CQ_CONFIG_SHEET = 'CQ_Config';
 
function getSheet(name) {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  return ss.getSheetByName(name) || ss.insertSheet(name);
}
 
function doGet(e) {
  const action = e.parameter && e.parameter.action;
  if (action === 'getRegistre') { return __getRegistre(); }

  if (action === 'getMaterielAjustements') {
    var __mSh = getSheet(MAT_SHEET);
    var __mRows = __mSh.getLastRow() > 1 ? __mSh.getDataRange().getValues() : [];
    var __mOut = [];
    for (var __mi = 1; __mi < __mRows.length; __mi++) {
      var __mr = __mRows[__mi];
      __mOut.push({ id:__mr[0], ts:__mr[1], projet:__mr[2], nature:__mr[3], item:__mr[4], itemNouveau:__mr[5], quantite:__mr[6], contremaitre:__mr[7], statut:__mr[8], dateApplique:__mr[9] });
    }
    return ContentService.createTextOutput(JSON.stringify({ ajustements: __mOut })).setMimeType(ContentService.MimeType.JSON);
  }

  if (action === 'materielStatut') {
    try {
      var __mSh2 = getSheet(MAT_SHEET);
      var __mData = __mSh2.getDataRange().getValues();
      for (var __mj = 1; __mj < __mData.length; __mj++) {
        if (String(__mData[__mj][0]) === String(e.parameter.id)) {
          __mSh2.getRange(__mj+1, 9).setValue(e.parameter.statut||'fait');
          __mSh2.getRange(__mj+1, 10).setValue(new Date());
          break;
        }
      }
    } catch(__mErr) { console.error('Echec maj statut materiel: ' + __mErr); }
    return ContentService.createTextOutput('ok');
  }


  if (action === 'getAccidents') {
    var __sh = getSheet("Accidents");
    var __rows = __sh.getLastRow() > 1 ? __sh.getDataRange().getValues() : [];
    var __out = [];
    for (var __i = 1; __i < __rows.length; __i++) {
      var __r = __rows[__i];
      __out.push({ ts:__r[0], date:__r[1], heure:__r[2], declare:__r[3], entreprise:__r[4], etablissement:__r[5], departement:__r[6], nom:__r[7], prenom:__r[8], poste:__r[9], lieu:__r[10], superviseur:__r[11], temoins:__r[12], temoinsNoms:__r[13], etranger:__r[14], etrangerPrec:__r[15], declaration:__r[16], soins:__r[17], secouriste:__r[18], photos:__r[19] });
    }
    return ContentService.createTextOutput(JSON.stringify({ accidents: __out })).setMimeType(ContentService.MimeType.JSON);
  }
 
  // ── LECTURE CQ ────────────────────────────────────────────
  if (action === 'getCQ') {
    const modSheet = getSheet(CQ_MODULES_SHEET);
    const visSheet = getSheet(CQ_VISITES_SHEET);
 
    // Lire les modules
    const modRows = modSheet.getLastRow() > 1 ? modSheet.getDataRange().getValues() : [['unit','type','createdAt','items','sigs','updatedAt']];
    const modHeaders = modRows[0];
    const modules = modRows.slice(1)
      .filter(r => r[0] && String(r[0]).trim() !== '')
      .map(r => {
        let obj = {};
        modHeaders.forEach((h, i) => { obj[h] = r[i]; });
        try { obj.items = JSON.parse(obj.items || '{}'); } catch(ex) { obj.items = {}; }
        try { obj.sigs = JSON.parse(obj.sigs || '{}'); } catch(ex) { obj.sigs = {}; }
        obj.visits = [];
        return obj;
      });
 
    // Lire les visites et les rattacher aux modules
    if (visSheet.getLastRow() > 1) {
      const visRows = visSheet.getDataRange().getValues();
      const visHeaders = visRows[0];
      visRows.slice(1)
        .filter(r => r[0] && String(r[0]).trim() !== '')
        .forEach(r => {
          let v = {};
          visHeaders.forEach((h, i) => { v[h] = r[i]; });
          try { v.scores = JSON.parse(v.scores || '{}'); } catch(ex) { v.scores = {}; }
          try { v.ncItems = JSON.parse(v.ncItems || '[]'); } catch(ex) { v.ncItems = []; }
          try { v.otherNotes = JSON.parse(v.otherNotes || '[]'); } catch(ex) { v.otherNotes = []; }
          try { v.globalPhotos = JSON.parse(v.globalPhotos || '[]'); } catch(ex) { v.globalPhotos = []; }
          const mod = modules.find(m => m.unit === v.unit);
          if (mod) mod.visits.push(v);
        });
    }
 
    // Lire les types mémorisés
    const configSheet = getSheet(CQ_CONFIG_SHEET);
    let types = [];
    if (configSheet.getLastRow() > 0) {
      const configData = configSheet.getDataRange().getValues();
      // Format : une colonne "types", une valeur par ligne à partir de la ligne 2
      configData.slice(1).forEach(r => { if(r[0]) types.push(String(r[0])); });
    }
    return ContentService.createTextOutput(JSON.stringify({ status: 'ok', modules: modules, types: types }))
      .setMimeType(ContentService.MimeType.JSON);
  }
 
  // SUPPRESSION INSPECTION
  if (action === 'delete') {
    const id = String(e.parameter.id).trim();
    const sheet = getSheet(INSP_SHEET);
    const lastRow = sheet.getLastRow();
    for (let i = lastRow; i >= 2; i--) {
      if (String(sheet.getRange(i, 1).getDisplayValue()).trim() === id) {
        sheet.deleteRow(i);
        break;
      }
    }
    return ContentService.createTextOutput(JSON.stringify({status:'ok'}))
      .setMimeType(ContentService.MimeType.JSON);
  }
 
  // SUPPRESSION MODIFICATION
  if (action === 'delete_mod') {
    const id = String(e.parameter.id).trim();
    const sheet = getSheet(MOD_SHEET);
    const lastRow = sheet.getLastRow();
    for (let i = lastRow; i >= 2; i--) {
      if (String(sheet.getRange(i, 1).getDisplayValue()).trim() === id) {
        sheet.deleteRow(i);
        break;
      }
    }
    const journalSheet = getSheet(JOURNAL_SHEET);
    const jLastRow = journalSheet.getLastRow();
    for (let i = jLastRow; i >= 2; i--) {
      if (String(journalSheet.getRange(i, 1).getDisplayValue()).trim() === id) {
        journalSheet.deleteRow(i);
      }
    }
    return ContentService.createTextOutput(JSON.stringify({status:'ok'}))
      .setMimeType(ContentService.MimeType.JSON);
  }
 
  // STATUT NC
  if (action === 'nc_statut') {
    const uid = String(e.parameter.uid).trim();
    const statut = String(e.parameter.statut).trim();
    const nom = decodeURIComponent(e.parameter.nom || '');
    const date = decodeURIComponent(e.parameter.date || '');
    const sheet = getSheet(NC_STATUT_SHEET);
    if (sheet.getLastRow() === 0) sheet.appendRow(['uid','statut','timestamp']);
    const rows = sheet.getDataRange().getValues();
    let found = false;
    for (let i = 1; i < rows.length; i++) {
      if (String(rows[i][0]).trim() === uid) {
        sheet.getRange(i+1, 2).setValue(statut);
        sheet.getRange(i+1, 3).setValue(new Date().toISOString());
        found = true; break;
      }
    }
    if (!found) sheet.appendRow([uid, statut, new Date().toISOString()]);
    const journalSheet = getSheet(NC_JOURNAL_SHEET);
    if (journalSheet.getLastRow() === 0) journalSheet.appendRow(['uid','statut','nom','date']);
    journalSheet.appendRow([uid, statut, nom, date]);
    return ContentService.createTextOutput(JSON.stringify({status:'ok'}))
      .setMimeType(ContentService.MimeType.JSON);
  }
 
  // JOURNAL ENTRÉE
  if (action === 'journal') {
    const id = String(e.parameter.id).trim();
    const nom = decodeURIComponent(e.parameter.nom || '');
    const statut = decodeURIComponent(e.parameter.statut || '');
    const comment = decodeURIComponent(e.parameter.comment || '');
    const date = decodeURIComponent(e.parameter.date || '');
    const sheet = getSheet(JOURNAL_SHEET);
    if (sheet.getLastRow() === 0) {
      sheet.appendRow(['id_modification','date','nom','statut','commentaire']);
    }
    sheet.appendRow([id, date, nom, statut, comment]);
    return ContentService.createTextOutput(JSON.stringify({status:'ok'}))
      .setMimeType(ContentService.MimeType.JSON);
  }
 
  // STATUT MODIFICATION
  if (action === 'statut') {
    const id = String(e.parameter.id).trim();
    const statut = String(e.parameter.statut).trim();
    const sheet = getSheet(MOD_SHEET);
    const lastRow = sheet.getLastRow();
    const statutCol = __modHeaders(sheet).indexOf('statut') + 1 || 10;
    for (let i = 2; i <= lastRow; i++) {
      if (String(sheet.getRange(i, 1).getDisplayValue()).trim() === id) {
        sheet.getRange(i, statutCol).setValue(statut);
        break;
      }
    }
    return ContentService.createTextOutput(JSON.stringify({status:'ok'}))
      .setMimeType(ContentService.MimeType.JSON);
  }
 
  // SUIVI ACTION CORRECTIVE
  if (action === 'suivi') {
    const uid = String(e.parameter.uid).trim();
    const corr = decodeURIComponent(e.parameter.corr || '');
    const sheet = getSheet(SUIVI_SHEET);
    if (sheet.getLastRow() === 0) sheet.appendRow(['uid','action','timestamp']);
    const rows = sheet.getDataRange().getValues();
    let found = false;
    for (let i = 1; i < rows.length; i++) {
      if (String(rows[i][0]).trim() === uid) {
        sheet.getRange(i+1, 2).setValue(corr);
        sheet.getRange(i+1, 3).setValue(new Date().toISOString());
        found = true;
        break;
      }
    }
    if (!found) sheet.appendRow([uid, corr, new Date().toISOString()]);
    return ContentService.createTextOutput(JSON.stringify({status:'ok'}))
      .setMimeType(ContentService.MimeType.JSON);
  }
 
  // LECTURE PRINCIPALE — inspections + modifications + suivi
  const inspSheet = getSheet(INSP_SHEET);
  const modSheet2 = getSheet(MOD_SHEET);
  const suiviSheet = getSheet(SUIVI_SHEET);
  const inspRows = inspSheet.getDataRange().getDisplayValues();
  const inspHeaders = inspRows[0] || [];
  const inspData = inspRows.slice(1)
    .filter(row => row[0] && String(row[0]).trim() !== '')
    .map(row => {
      let obj = {};
      inspHeaders.forEach((h, i) => { obj[h] = row[i]; });
      return obj;
    });
  const modRows2 = modSheet2.getLastRow() > 0 ? modSheet2.getDataRange().getDisplayValues() : [[]];
  const modHeaders2 = modRows2[0] || [];
  const modData = modRows2.slice(1)
    .filter(row => row[0] && String(row[0]).trim() !== '')
    .map(row => {
      let obj = {};
      modHeaders2.forEach((h, i) => { obj[h] = row[i]; });
      if (!obj.statut) obj.statut = 'attente';
      return obj;
    });
  const suiviRows = suiviSheet.getLastRow() > 0 ? suiviSheet.getDataRange().getValues() : [[]];
  const suivi = {};
  suiviRows.slice(1).forEach(row => {
    if (row[0]) suivi[String(row[0]).trim()] = row[1];
  });
  const journalSheet = getSheet(JOURNAL_SHEET);
  const journalRows = journalSheet.getLastRow() > 0 ? journalSheet.getDataRange().getValues() : [[]];
  const journal = {};
  journalRows.slice(1).forEach(function(row) {
    if(!row[0]) return;
    var id = String(row[0]).trim();
    if(!journal[id]) journal[id] = [];
    journal[id].push({ date: row[1], nom: row[2], statut: row[3], comment: row[4] });
  });
  const ncStatutSheet = getSheet(NC_STATUT_SHEET);
  const ncStatutRows = ncStatutSheet.getLastRow() > 0 ? ncStatutSheet.getDataRange().getValues() : [[]];
  const ncStatuts = {};
  ncStatutRows.slice(1).forEach(function(row) {
    if(row[0]) ncStatuts[String(row[0]).trim()] = row[1];
  });
  const ncJournalSheet = getSheet(NC_JOURNAL_SHEET);
  const ncJournalRows = ncJournalSheet.getLastRow() > 0 ? ncJournalSheet.getDataRange().getValues() : [[]];
  const ncJournal = {};
  ncJournalRows.slice(1).forEach(function(row) {
    if(!row[0]) return;
    var uid = String(row[0]).trim();
    if(!ncJournal[uid]) ncJournal[uid] = [];
    ncJournal[uid].push({ statut: row[1], nom: row[2], date: row[3] });
  });
  return ContentService.createTextOutput(JSON.stringify({
    status: 'ok',
    data: inspData,
    modifications: modData,
    suivi: suivi,
    journal: journal,
    ncStatuts: ncStatuts,
    ncJournal: ncJournal
  })).setMimeType(ContentService.MimeType.JSON);
}
 
function doPost(e) {
  try { var __ab = JSON.parse(e.postData.contents); if (__ab && __ab.action === "accident") { return __handleAccident(__ab); } if (__ab && __ab.action === "materielAjustement") { return __handleMaterielAjustement(__ab); } if (__ab && __ab.action === "registre") { return __handleRegistre(__ab); } if (__ab && __ab.action === "registreMesure") { return __handleRegistreMesure(__ab); } } catch(__ae){}

  const payload = JSON.parse(e.postData.contents);
 
  // ── SAUVEGARDE TYPES DE MODULE CQ ────────────────────────
  if (payload.type === 'cq_types') {
    const configSheet = getSheet(CQ_CONFIG_SHEET);
    // Vider et réécrire toute la liste
    configSheet.clearContents();
    configSheet.appendRow(['types']);
    const types = payload.types || [];
    types.forEach(function(t) { configSheet.appendRow([t]); });
    return ContentService.createTextOutput(JSON.stringify({status:'ok'}))
      .setMimeType(ContentService.MimeType.JSON);
  }
 
  // ── SAUVEGARDE MODULE CQ ──────────────────────────────────
  if (payload.type === 'cq') {
    const m = payload.module;
    // Verrou : deux sauvegardes simultanées du même module dédoublaient les visites et les PDF
    var __cqLock = LockService.getScriptLock();
    try { __cqLock.waitLock(30000); } catch (__eL) {}
    const modSheet = getSheet(CQ_MODULES_SHEET);
    const visSheet = getSheet(CQ_VISITES_SHEET);
    // En-têtes si vides
    if (modSheet.getLastRow() === 0) {
      modSheet.appendRow(['unit','type','createdAt','items','sigs','updatedAt']);
    }
    if (visSheet.getLastRow() === 0) {
      visSheet.appendRow(['unit','phase','date','inspector','terminatedAt','scores','total','ncItems','otherNotes','globalNote','globalPhotos']);
    } else {
      var __visHdrRange = visSheet.getRange(1, 1, 1, visSheet.getLastColumn());
      var __visHdrs = __visHdrRange.getValues()[0];
      if (__visHdrs.indexOf('globalNote') === -1) {
        visSheet.getRange(1, __visHdrs.length + 1).setValue('globalNote');
        visSheet.getRange(1, __visHdrs.length + 2).setValue('globalPhotos');
      }
    }
    const now = new Date().toISOString();
    // Upsert du module dans CQ_Modules (chercher par numéro d'unité)
    const modRows = modSheet.getDataRange().getValues();
    let modRowIdx = -1;
    for (let i = 1; i < modRows.length; i++) {
      if (String(modRows[i][0]).trim() === String(m.unit).trim()) {
        modRowIdx = i + 1; // 1-based
        break;
      }
    }
    const modRow = [
      String(m.unit),
      m.type || '',
      m.createdAt || now,
      JSON.stringify(m.items || {}),
      JSON.stringify(m.sigs || {}),
      now
    ];
    if (modRowIdx > 0) {
      modSheet.getRange(modRowIdx, 1, 1, modRow.length).setValues([modRow]);
    } else {
      modSheet.appendRow(modRow);
    }
    // Visites — supprimer les anciennes pour ce module, réinsérer toutes
    // (on garde la liste complète côté client, donc on écrase proprement)
    const visLastRow = visSheet.getLastRow();
    let oldVisitCount = 0;
    if (visLastRow > 1) {
      const visData = visSheet.getRange(2, 1, visLastRow - 1, 1).getValues();
      oldVisitCount = visData.filter(function(r){ return String(r[0]).trim() === String(m.unit).trim(); }).length;
      // Supprimer en partant du bas pour ne pas décaler les index
      for (let i = visLastRow; i >= 2; i--) {
        if (String(visData[i-2][0]).trim() === String(m.unit).trim()) {
          visSheet.deleteRow(i);
        }
      }
    }
    // Réinsérer toutes les visites du module
    const visits = m.visits || [];
    visits.forEach(function(v) {
      visSheet.appendRow([
        String(m.unit),
        v.phase || '',
        v.date || '',
        v.inspector || '',
        v.terminatedAt || '',
        JSON.stringify(v.scores || {}),
        v.total || 0,
        JSON.stringify(v.ncItems || []),
        JSON.stringify(v.otherNotes || []),
        v.globalNote || '',
        JSON.stringify(v.globalPhotos || [])
      ]);
    });
 
    // Archivage PDF (Archive.gs). Quand SharePoint est actif, l'avis à Michael part après le classement,
    // avec le lien direct vers le PDF ; sinon, avis habituel (différé d'une minute, sans lien).
    var __cqSpOn = false; try { __cqSpOn = __archSpEnabled(); } catch(__eSp) {}
    var __cqNotQueued = [];
    // Clés des visites déjà archivées : une visite n'est archivée (et annoncée) qu'une seule fois
    var __cqProps = PropertiesService.getScriptProperties();
    var __cqKeys = [];
    try { __cqKeys = JSON.parse(__cqProps.getProperty('cq_arch_keys') || '[]'); } catch (__eK) { __cqKeys = []; }
    if (visits.length > oldVisitCount) {
      visits.slice(oldVisitCount).forEach(function(v) {
        var __key = String(m.unit).trim() + '|' + (v.phase || '') + '|' + (v.terminatedAt || '');
        if (__cqKeys.indexOf(__key) !== -1) return;
        __cqKeys.push(__key);
        var __cqMail = null;
        if (__cqSpOn) { try { __cqMail = __cqMailParts({ unit: m.unit, type: m.type }, v); } catch(__eB) {} }
        var __ok = __archEnqueue('cq', { unit: m.unit, type: m.type, visit: v,
          notify: __cqMail ? { to: __cqMail.to, name: 'Camps NT – Usine', subject: __cqMail.subject, html: __cqMail.html } : null });
        if (!__cqMail || !__ok) __cqNotQueued.push(v);
      });
      try { __cqProps.setProperty('cq_arch_keys', JSON.stringify(__cqKeys.slice(-300))); } catch (__eS) {}
    }
    // ── NOTIFICATION COURRIEL — Contrôle qualité terminé (différé, comme F03) ──
    try {
      if (__cqNotQueued.length) {
        var propsCQ = PropertiesService.getScriptProperties();
        var pendingCQ = JSON.parse(propsCQ.getProperty('pending_cq') || '[]');
        __cqNotQueued.forEach(function(v) {
          pendingCQ.push({ unit: m.unit, type: m.type, visit: v });
        });
        propsCQ.setProperty('pending_cq', JSON.stringify(pendingCQ));
        ScriptApp.newTrigger('onCQTerminated')
          .timeBased()
          .after(1 * 60 * 1000)
          .create();
      }
    } catch(errMailCQ) {
      Logger.log('Erreur mise en file notification CQ: ' + errMailCQ.toString());
    }
    try { __cqLock.releaseLock(); } catch (__eR) {}

    return ContentService.createTextOutput(JSON.stringify({status:'ok'}))
      .setMimeType(ContentService.MimeType.JSON);
  }
 
  // ── SUPPRESSION MODULE CQ ─────────────────────────────────
  if (payload.type === 'cq_delete') {
    const unit = String(payload.unit).trim();
    const modSheet = getSheet(CQ_MODULES_SHEET);
    const visSheet = getSheet(CQ_VISITES_SHEET);
    // Supprimer le module
    const modLastRow = modSheet.getLastRow();
    for (let i = modLastRow; i >= 2; i--) {
      if (String(modSheet.getRange(i, 1).getDisplayValue()).trim() === unit) {
        modSheet.deleteRow(i);
        break;
      }
    }
    // Supprimer toutes les visites associées
    const visLastRow = visSheet.getLastRow();
    for (let i = visLastRow; i >= 2; i--) {
      if (String(visSheet.getRange(i, 1).getDisplayValue()).trim() === unit) {
        visSheet.deleteRow(i);
      }
    }
    return ContentService.createTextOutput(JSON.stringify({status:'ok'}))
      .setMimeType(ContentService.MimeType.JSON);
  }
 
  // AJOUT MODIFICATION F03
  if (payload.type === 'f03') {
    const sheet = getSheet(MOD_SHEET);
    if (sheet.getLastRow() === 0) {
      sheet.appendRow(['id','date','nom','unite','page','elements','description','schema','photo','timestamp','statut']);
    }
    // Chaque valeur va dans la colonne qui porte son nom (l'onglet a une colonne « photo » en I)
    const __f03Vals = {
      id: String(payload.id), date: String(payload.date), nom: payload.nom,
      unite: payload.unite || '', page: payload.page || '',
      elements: JSON.stringify(payload.elements), description: payload.description,
      schema: (payload.schema && String(payload.schema).length < 49000) ? payload.schema : '',
      photo: (payload.photo && String(payload.photo).length < 49000) ? payload.photo : '',
      timestamp: new Date().toISOString(), statut: 'attente'
    };
    const __f03Hdr = __modHeaders(sheet);
    const rowIndex = sheet.getLastRow() + 1;
    sheet.appendRow(__f03Hdr.map(function(h) { return Object.prototype.hasOwnProperty.call(__f03Vals, h) ? __f03Vals[h] : ''; }));
    sheet.getRange(rowIndex, 1).setNumberFormat('@STRING@');
    sheet.getRange(rowIndex, 2).setNumberFormat('@STRING@');
    // Archivage PDF (Archive.gs). Quand SharePoint est actif, l'avis à Michael part après le classement,
    // avec le lien direct vers le PDF ; sinon, avis habituel (différé d'une minute, sans lien).
    var __f03SpOn = false; try { __f03SpOn = __archSpEnabled(); } catch(__eSp) {}
    var __f03Mail = __f03SpOn ? __f03MailParts(payload) : null;
    var __f03Queued = __archEnqueue('f03', __f03Mail ? Object.assign({}, payload, { notify: { to: __f03Mail.to, name: 'Camps NT – Usine', subject: __f03Mail.subject, html: __f03Mail.html, images: __f03Mail.images } }) : payload);
    if (!__f03Mail || !__f03Queued) {
      var props = PropertiesService.getScriptProperties();
      var pending = JSON.parse(props.getProperty('pending_f03') || '[]');
      pending.push(String(payload.id));
      props.setProperty('pending_f03', JSON.stringify(pending));
      ScriptApp.newTrigger('onF03Submitted')
        .timeBased()
        .after(1 * 60 * 1000)
        .create();
    }
    return ContentService.createTextOutput(JSON.stringify({status:'ok'}))
      .setMimeType(ContentService.MimeType.JSON);
  }
 
  // AJOUT INSPECTION
  const sheet = getSheet(INSP_SHEET);
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(['id','type','typeLabel','date','inspector','notes','scores','ncItems','timestamp']);
  }
  const rowIndex = sheet.getLastRow() + 1;
  // Colonne « unite » (numéro d'unité : appareil ou module) ajoutée au besoin à la fin des en-têtes
  var __iHdr = __modHeaders(sheet);
  if (__iHdr.indexOf('unite') === -1 && __iHdr.indexOf('id') !== -1) { sheet.getRange(1, __iHdr.length + 1).setValue('unite'); __iHdr.push('unite'); }
  var __iVals = {
    id: String(payload.id), type: payload.type || 'usine', typeLabel: payload.typeLabel || 'Usine de fabrication',
    date: String(payload.date), inspector: payload.inspector, notes: payload.notes || '',
    scores: JSON.stringify(payload.scores), ncItems: JSON.stringify(payload.ncItems),
    timestamp: new Date().toISOString(), unite: payload.unite || ''
  };
  // Chaque valeur va dans la colonne qui porte son nom
  var __iOk = ['id','type','date','inspector','scores','ncItems'].every(function(k) { return __iHdr.indexOf(k) !== -1; });
  if (__iOk) {
    sheet.appendRow(__iHdr.map(function(h) { return Object.prototype.hasOwnProperty.call(__iVals, h) ? __iVals[h] : ''; }));
  } else {
    // En-têtes inattendus : ordre historique (l'unité n'est pas enregistrée dans le Sheet, mais va dans le PDF)
    sheet.appendRow([__iVals.id, __iVals.type, __iVals.typeLabel, __iVals.date, __iVals.inspector, __iVals.notes, __iVals.scores, __iVals.ncItems, __iVals.timestamp]);
  }
  sheet.getRange(rowIndex, 1).setNumberFormat('@STRING@');
  var __iDateCol = __iHdr.indexOf('date') + 1;
  if (__iDateCol > 0) sheet.getRange(rowIndex, __iDateCol).setNumberFormat('@STRING@');
  __archEnqueue('insp', payload); // Archivage PDF (Archive.gs)
  return ContentService.createTextOutput(JSON.stringify({status:'ok'}))
    .setMimeType(ContentService.MimeType.JSON);
}
 
// ═══════════════════════════════════════════════════════════
// DÉCLENCHEUR — Notification courriel F03
// ═══════════════════════════════════════════════════════════
function onF03Submitted(e) {
  try {
    var triggers = ScriptApp.getProjectTriggers();
    triggers.forEach(function(t) {
      if (t.getHandlerFunction() === 'onF03Submitted' && t.getTriggerSource() === ScriptApp.TriggerSource.CLOCK) {
        ScriptApp.deleteTrigger(t);
      }
    });
  } catch(ex) {}
  try {
    var props = PropertiesService.getScriptProperties();
    var pending = JSON.parse(props.getProperty('pending_f03') || '[]');
    if (pending.length === 0) return;
    var sheet = getSheet(MOD_SHEET);
    var allRows = sheet.getDataRange().getValues();
    var headers = allRows[0];
    pending.forEach(function(f03Id) {
      var row = null;
      for (var i = 1; i < allRows.length; i++) {
        if (String(allRows[i][0]).trim() === String(f03Id).trim()) {
          row = allRows[i];
          break;
        }
      }
      if (!row) return;
      var data = {};
      headers.forEach(function(h, i) { data[h] = row[i]; });
      var __mp = __f03MailParts(data);
      var destinataires = __mp.to;
      __mail({
        to: destinataires,
        subject: __mp.subject,
        htmlBody: __mp.html,
        inlineImages: __archInlineImages(__mp.images)
      });
      Logger.log('Notification F03 envoyée pour ' + f03Id + ' à ' + destinataires);
    });
    props.setProperty('pending_f03', '[]');
  } catch(err) {
    Logger.log('Erreur notification: ' + err.toString());
  }
}
 

// Courriel F03 (Michael Drolet) — utilisé par onF03Submitted et par l'archivage (lien SharePoint)
// En-têtes de l'onglet Modifications (lignes vides de la ligne 1 ignorées à la fin)
function __modHeaders(sheet) {
  var n = Math.max(sheet.getLastColumn(), 1);
  var h = sheet.getRange(1, 1, 1, n).getValues()[0].map(function(x) { return String(x).trim(); });
  while (h.length && !h[h.length - 1]) h.pop();
  return h;
}

function __f03MailParts(data) {
  var elements = '';
  if (Array.isArray(data['elements'])) { elements = data['elements'].join(' · '); }
  else { try { elements = JSON.parse(data['elements'] || '[]').join(' · '); } catch(ex) { elements = data['elements'] || ''; } }
  var destinataires = 'mdrolet@ntcamps.com';
  var sujet = '📝 Nouvelle modification aux plans — Unité ' + (data['unite'] || 'N/A');
  var corpsHTML = '<div style="font-family:Arial,sans-serif;max-width:600px;margin:0 auto">'
    + '<div style="background:#0D3560;padding:20px;border-radius:8px 8px 0 0">'
    + '<h2 style="color:#fff;margin:0;font-size:18px">📝 F03 — Nouvelle modification aux plans</h2>'
    + '<p style="color:rgba(255,255,255,0.7);margin:5px 0 0;font-size:13px">Camps NT - Usine</p>'
    + '</div>'
    + '<div style="background:#fff;padding:24px;border:1px solid #e0e0e0;border-top:none;border-radius:0 0 8px 8px">'
    + '<table style="width:100%;border-collapse:collapse">'
    + '<tr><td style="padding:8px 0;border-bottom:1px solid #f0f0f0;width:40%"><strong style="color:#555;font-size:13px">Soumis par</strong></td>'
    + '<td style="padding:8px 0;border-bottom:1px solid #f0f0f0;font-size:14px">' + (data['nom'] || 'N/A') + '</td></tr>'
    + '<tr><td style="padding:8px 0;border-bottom:1px solid #f0f0f0"><strong style="color:#555;font-size:13px">Date</strong></td>'
    + '<td style="padding:8px 0;border-bottom:1px solid #f0f0f0;font-size:14px">' + (data['date'] || 'N/A') + '</td></tr>'
    + '<tr><td style="padding:8px 0;border-bottom:1px solid #f0f0f0"><strong style="color:#555;font-size:13px">Numero unite</strong></td>'
    + '<td style="padding:8px 0;border-bottom:1px solid #f0f0f0;font-size:14px">' + (data['unite'] || 'N/A') + '</td></tr>'
    + '<tr><td style="padding:8px 0;border-bottom:1px solid #f0f0f0"><strong style="color:#555;font-size:13px">Numéro de page</strong></td>'
    + '<td style="padding:8px 0;border-bottom:1px solid #f0f0f0;font-size:14px">' + (data['page'] || 'N/A') + '</td></tr>'
    + '<tr><td style="padding:8px 0;border-bottom:1px solid #f0f0f0;vertical-align:top"><strong style="color:#555;font-size:13px">Éléments concernés</strong></td>'
    + '<td style="padding:8px 0;border-bottom:1px solid #f0f0f0;font-size:14px">' + (elements || 'N/A') + '</td></tr>'
    + '</table>'
    + '<div style="margin-top:16px">'
    + '<strong style="color:#555;font-size:13px">Description</strong>'
    + '<div style="margin-top:8px;padding:12px;background:#f8f8f8;border-radius:6px;font-size:14px;line-height:1.6;color:#333">'
    + (data['description'] || 'N/A')
    + '</div></div>'
    + (data['schema'] ? '<div style="margin-top:16px"><strong style="color:#555;font-size:13px">Schema</strong><div style="margin-top:8px"><img src="cid:schema" style="max-width:100%;border:1px solid #e0e0e0;border-radius:6px"></div></div>' : '')
    + (data['photo'] ? '<div style="margin-top:16px"><strong style="color:#555;font-size:13px">Photo</strong><div style="margin-top:8px"><img src="cid:photo" style="max-width:100%;border:1px solid #e0e0e0;border-radius:6px"></div></div>' : '')
    + '<div style="margin-top:16px;padding:12px;background:#f0f7ff;border-radius:6px;text-align:center">'
    + '<a href="https://smharvey-ntcamps.github.io/inspections-usine/" style="color:#0D3560;font-size:13px;font-weight:bold;text-decoration:none">Consulter dans l application</a>'
    + '</div>'
    + '</div></div>';
  // Images jointes « en ligne » (cid:) : les images data: sont bloquées par Outlook et Gmail
  var images = {};
  if (data['schema']) images.schema = String(data['schema']);
  if (data['photo']) images.photo = String(data['photo']);
  return { to: destinataires, subject: sujet, html: corpsHTML, images: images };
}

// ═══════════════════════════════════════════════════════════
// NOTIFICATION COURRIEL — Contrôle qualité terminé
// ═══════════════════════════════════════════════════════════
// DÉCLENCHEUR — Notification courriel Contrôle qualité (différé)
// ═══════════════════════════════════════════════════════════
function onCQTerminated(e) {
  try {
    var triggers = ScriptApp.getProjectTriggers();
    triggers.forEach(function(t) {
      if (t.getHandlerFunction() === 'onCQTerminated' && t.getTriggerSource() === ScriptApp.TriggerSource.CLOCK) {
        ScriptApp.deleteTrigger(t);
      }
    });
  } catch(ex) {}
  try {
    var props = PropertiesService.getScriptProperties();
    var pending = JSON.parse(props.getProperty('pending_cq') || '[]');
    if (pending.length === 0) return;
    pending.forEach(function(p) {
      envoyerNotificationCQ({ unit: p.unit, type: p.type }, p.visit);
    });
    props.setProperty('pending_cq', '[]');
  } catch(err) {
    Logger.log('Erreur notification CQ: ' + err.toString());
  }
}

// ═══════════════════════════════════════════════════════════
function __cqMailParts(m, v) {
  var phLabel = {avant:'Avant les travaux', pendant:'Pendant les travaux', apres:'Après les travaux'}[v.phase] || v.phase;
  var sc = v.scores || {};
  var destinataires = 'mdrolet@ntcamps.com';
  var sujet = '🔍 ' + m.unit + ' — Contrôle qualité terminé — ' + phLabel;
 
  var ncHtml = '';
  if (v.ncItems && v.ncItems.length) {
    ncHtml = '<div style="margin-top:16px"><strong style="color:#b00020;font-size:13px">NC actives (' + v.ncItems.length + ')</strong>'
      + v.ncItems.map(function(n){
          return '<div style="margin-top:8px;padding:10px;background:#fdecea;border-radius:6px;font-size:13px;color:#333">' + n.text
            + (n.note ? '<div style="margin-top:4px;color:#666;font-size:12px">→ ' + n.note + '</div>' : '')
            + (n.photo ? '<img src="' + n.photo + '" style="max-width:200px;border-radius:6px;margin-top:8px;display:block">' : '')
            + '</div>';
        }).join('')
      + '</div>';
  }
 
  var notesHtml = '';
  if (v.otherNotes && v.otherNotes.length) {
    var codeLabels = {C:'Conforme', NA:'N/A', REV:'Pas vérifié'};
    notesHtml = '<div style="margin-top:16px"><strong style="color:#0D3560;font-size:13px">Notes (Conforme / N/A / Pas vérifié) (' + v.otherNotes.length + ')</strong>'
      + v.otherNotes.map(function(n){
          return '<div style="margin-top:8px;padding:10px;background:#f0f7ff;border-radius:6px;font-size:13px;color:#333">' + n.text
            + '<div style="margin-top:4px;color:#666;font-size:12px">→ ' + n.note + ' (' + (codeLabels[n.code] || n.code) + ')</div>'
            + (n.photo ? '<img src="' + n.photo + '" style="max-width:200px;border-radius:6px;margin-top:8px;display:block">' : '')
            + '</div>';
        }).join('')
      + '</div>';
  }
 
  var corpsHTML = '<div style="font-family:Arial,sans-serif;max-width:600px;margin:0 auto">'
    + '<div style="background:#0D3560;padding:20px;border-radius:8px 8px 0 0">'
    + '<h2 style="color:#fff;margin:0;font-size:18px">🔍 Contrôle qualité terminé</h2>'
    + '<p style="color:rgba(255,255,255,0.7);margin:5px 0 0;font-size:13px">Camps NT - Usine</p>'
    + '</div>'
    + '<div style="background:#fff;padding:24px;border:1px solid #e0e0e0;border-top:none;border-radius:0 0 8px 8px">'
    + '<table style="width:100%;border-collapse:collapse">'
    + '<tr><td style="padding:8px 0;border-bottom:1px solid #f0f0f0;width:40%"><strong style="color:#555;font-size:13px">Unité</strong></td>'
    + '<td style="padding:8px 0;border-bottom:1px solid #f0f0f0;font-size:14px">' + m.unit + '</td></tr>'
    + '<tr><td style="padding:8px 0;border-bottom:1px solid #f0f0f0"><strong style="color:#555;font-size:13px">Type</strong></td>'
    + '<td style="padding:8px 0;border-bottom:1px solid #f0f0f0;font-size:14px">' + (m.type || 'N/A') + '</td></tr>'
    + '<tr><td style="padding:8px 0;border-bottom:1px solid #f0f0f0"><strong style="color:#555;font-size:13px">Phase</strong></td>'
    + '<td style="padding:8px 0;border-bottom:1px solid #f0f0f0;font-size:14px">' + phLabel + '</td></tr>'
    + '<tr><td style="padding:8px 0;border-bottom:1px solid #f0f0f0"><strong style="color:#555;font-size:13px">Inspecteur</strong></td>'
    + '<td style="padding:8px 0;border-bottom:1px solid #f0f0f0;font-size:14px">' + (v.inspector || 'N/A') + '</td></tr>'
    + '<tr><td style="padding:8px 0;border-bottom:1px solid #f0f0f0"><strong style="color:#555;font-size:13px">Date</strong></td>'
    + '<td style="padding:8px 0;border-bottom:1px solid #f0f0f0;font-size:14px">' + (v.date || 'N/A') + '</td></tr>'
    + '<tr><td style="padding:8px 0;border-bottom:1px solid #f0f0f0"><strong style="color:#555;font-size:13px">Résultat</strong></td>'
    + '<td style="padding:8px 0;border-bottom:1px solid #f0f0f0;font-size:14px">C: ' + (sc.C||0)
      + (sc.NC ? ' · NC: ' + sc.NC : '') + (sc.NA ? ' · N/A: ' + sc.NA : '') + (sc.REV ? ' · Pas vérifié: ' + sc.REV : '')
      + ' / ' + (v.total||0) + ' items</td></tr>'
    + '</table>'
    + ncHtml
    + notesHtml
    + '<div style="margin-top:16px;padding:12px;background:#f0f7ff;border-radius:6px;text-align:center">'
    + '<a href="https://smharvey-ntcamps.github.io/inspections-usine/" style="color:#0D3560;font-size:13px;font-weight:bold;text-decoration:none">Consulter dans l application</a>'
    + '</div>'
    + '</div></div>';
 
  return { to: destinataires, subject: sujet, html: corpsHTML };
}

function envoyerNotificationCQ(m, v) {
  var __mp = __cqMailParts(m, v);
  var destinataires = __mp.to;
  var phLabel = {avant:'Avant les travaux', pendant:'Pendant les travaux', apres:'Après les travaux'}[v.phase] || v.phase;
  __mail({
    to: destinataires,
    subject: __mp.subject,
    htmlBody: __mp.html
  });
  Logger.log('Notification CQ envoyée pour ' + m.unit + ' (' + phLabel + ') à ' + destinataires);
}
 
function installTrigger() {
  var triggers = ScriptApp.getProjectTriggers();
  triggers.forEach(function(t) {
    if (t.getHandlerFunction() === 'onF03Submitted') {
      ScriptApp.deleteTrigger(t);
    }
  });
  var ss = SpreadsheetApp.openById(SHEET_ID);
  ScriptApp.newTrigger('onF03Submitted')
    .forSpreadsheet(ss)
    .onChange()
    .create();
  Logger.log('Déclencheur installé avec succès');
}

// ═══════════════════════════════════════════════════════════════
// RAPPORT D'ACCIDENT – envoi courriel (ajouté pour l'app Usine)
// ════════════════════════════════════════════════════
function __accEsc(s){return String(s==null?"":s).replace(/&/g,"&amp;").replace(/</g,"&lt;").replace(/>/g,"&gt;");}
function __accHtml(d){
  function row(l,v){return v?('<tr><td style="padding:4px 12px 4px 0;color:#5c5c5a;vertical-align:top;white-space:nowrap">'+l+'</td><td style="padding:4px 0"><b>'+__accEsc(v)+"</b></td></tr>"):"";}
  var t=d.temoins==="oui"?("Oui"+(d.temoinsNoms?" – "+__accEsc(d.temoinsNoms):"")):"Non";
  var et=d.etranger==="oui"?("Oui"+(d.etrangerPrec?" – "+__accEsc(d.etrangerPrec):"")):"Non";
  var dh=(d.date||"")+(d.heure?" à "+d.heure:"");
  return '<div style="font-family:Arial,sans-serif;font-size:14px;color:#1a1a18;max-width:640px">'
   +'<h2 style="color:#04342C;margin:0 0 4px">Nouveau rapport d’accident – Usine</h2>'
   +'<p style="color:#5c5c5a;margin:0 0 14px">Le PDF officiel PRÉVIBOIS rempli est joint à ce courriel. Les sections enquête et analyse (pages 2 à 4) restent à compléter.</p>'
   +'<table style="border-collapse:collapse;font-size:14px">'
   +row("Personne accidentée",((d.prenom||"")+" "+(d.nom||"")).trim())
   +row("Poste",d.poste)+row("Entreprise",d.entreprise)+row("Établissement",d.etablissement)+row("Département",d.departement)
   +row("Date / heure",dh)+row("Lieu précis",d.lieu)+row("Superviseur(s)",d.superviseur)
   +row("Témoins oculaires",t)+row("Personne étrangère",et)+row("Premiers soins",d.soins)+row("Secouriste",d.secouriste)
   +row("Photos / croquis",d.photos==="oui"?"Oui":"Non")
   +"</table>"
   +'<p style="margin:16px 0 4px;color:#5c5c5a">Déclaration du travailleur :</p>'
   +'<div style="background:#f1efe8;border-radius:8px;padding:12px;white-space:pre-wrap">'+__accEsc(d.declaration)+"</div>"
   +'<p style="color:#9a9a97;font-size:12px;margin-top:18px">Envoyé automatiquement depuis l’application Inspections Usine.</p></div>';
}
function __handleMaterielAjustement(body) {
  try {
    var __mSh = getSheet(MAT_SHEET);
    if (__mSh.getLastRow() === 0) __mSh.appendRow(['ID','Horodatage','Projet','Nature','Item','Nouvel item','Quantite','Contremaitre','Statut','Date appliquee']);
    __mSh.appendRow([body.id||('MAT-'+new Date().getTime()), new Date(), body.projet||'', body.nature||'', body.item||'', body.itemNouveau||'', body.quantite||'', body.contremaitre||'', 'a_faire', '']);
  } catch(__mErr2) { console.error('Echec ecriture Sheet MaterielAjustements: ' + __mErr2); }
  __archEnqueue('materiel', body); // Archivage PDF (Archive.gs)
  return ContentService.createTextOutput(JSON.stringify({ok:true})).setMimeType(ContentService.MimeType.JSON);
}

function __handleAccident(body){
  var DEST="jtremblay@ntcamps.com,jpronovost@ntcamps.com";
  var d=body.resume||{};
  var __b64 = String(body.pdfBase64||"").replace(/^data:[^,]*,/, "");
  var pdf=Utilities.base64Decode(__b64);
  var blob=Utilities.newBlob(pdf,"application/pdf",body.filename||"rapport_accident.pdf");
    try {
    var __sh = getSheet("Accidents");
    if (__sh.getLastRow() === 0) __sh.appendRow(["Horodatage","Date","Heure","Déclaré le","Entreprise","Établissement","Département","Nom","Prénom","Poste","Lieu","Superviseur","Témoins","Noms témoins","Personne étrangère","Précisions","Déclaration","Premiers soins","Secouriste","Photos"]);
    __sh.appendRow([new Date(), d.date||"", d.heure||"", d.declare||"", d.entreprise||"", d.etablissement||"", d.departement||"", d.nom||"", d.prenom||"", d.poste||"", d.lieu||"", d.superviseur||"", d.temoins||"", d.temoinsNoms||"", d.etranger||"", d.etrangerPrec||"", d.declaration||"", d.soins||"", d.secouriste||"", d.photos||""]);
  } catch(__e3) { console.error("Echec ecriture Sheet Accidents: " + __e3); try { getSheet("Accidents").appendRow([new Date(), "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "ERREUR: " + __e3]); } catch(__e4) {} }
  // Archivage PDF (Archive.gs). Quand SharePoint est actif, le courriel part après le classement,
  // avec le lien direct vers le PDF ; sinon (ou si la mise en file échoue), il part tout de suite avec le PDF joint.
  var __subj = body.subject||"Rapport d’accident – Usine";
  var __spOn = false; try { __spOn = __archSpEnabled(); } catch(__eSp) {}
  var __notify = __spOn ? { to: DEST, replyTo: "arierabraso@ntcamps.com", name: "Rapport d’accident – Usine", subject: __subj,
    html: __accHtml(d).replace("Le PDF officiel PRÉVIBOIS rempli est joint à ce courriel.", "Le PDF officiel PRÉVIBOIS rempli est indiqué au bas de ce courriel.") } : null;
  var __queued = __archEnqueue('accident', { resume: d, pdfBase64: __b64, filename: body.filename, notify: __notify });
  if (!__notify || !__queued) {
    try {
      __mail({to:DEST,replyTo:"arierabraso@ntcamps.com",name:"Rapport d’accident – Usine",subject:__subj,htmlBody:__accHtml(d),attachments:[blob]});
    } catch(__eMail) {
      console.error("Echec envoi courriel accident: " + __eMail);
    }
  }
  return ContentService.createTextOutput(JSON.stringify({ok:true})).setMimeType(ContentService.MimeType.JSON);
}


// ════════════════════════════════════════════════════════════
// REGISTRE D'ACCIDENTS, D'INCIDENTS ET DE PREMIERS SECOURS (ajout 2026-10-23)
// Copie de référence : backend/Registre.gs dans le dépôt GitHub
// ════════════════════════════════════════════════════════════
var REG_SHEET = 'Registre';
var REG_DEST = 'jtremblay@ntcamps.com, jpronovost@ntcamps.com';
var REG_HEADERS = ['ID', 'Horodatage', 'Date', 'Heure', 'Établissement', 'Lieu', 'Métier ou fonction',
  'Description et causes', 'Blessure ou malaise', 'Premiers secours et transport',
  'Personne secourue', 'Absente au-delà de la journée', 'Signature personne secourue',
  'Secouriste', 'Signature secouriste', 'Mesures correctives', 'Personne responsable',
  'Date de mise en place', 'Inscrit par', 'Mesure complétée par', 'Mesure complétée le', 'Type d\'événement'];
var REG_MAX_CELL = 49000; // limite Google Sheets : 50 000 caractères par cellule

function __regSheet() {
  var sh = getSheet(REG_SHEET); // fonction de Code.gs (crée l'onglet au besoin)
  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, REG_HEADERS.length).setValues([REG_HEADERS]).setFontWeight('bold');
    sh.setFrozenRows(1);
    // Dates et heures gardées en texte pour éviter les décalages de fuseau horaire
    sh.getRange('C:D').setNumberFormat('@');
    sh.getRange('R:R').setNumberFormat('@');
  }
  // Colonne V « Type d'événement » (incident, premiers secours, accident), ajoutée au besoin
  if (String(sh.getRange(1, 22).getValue()).trim() === '') sh.getRange(1, 22).setValue('Type d\'événement').setFontWeight('bold');
  return sh;
}

function __regJson(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function __regCell(v) {
  v = (v == null) ? '' : String(v);
  return v.length > REG_MAX_CELL ? '(trop volumineuse pour une cellule)' : v;
}

function __handleRegistre(data) {
  var e = data.entree || {};
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    var sh = __regSheet();
    sh.appendRow([
      e.id, new Date(), e.date, e.heure, e.etablissement, e.lieu, e.metier,
      e.description, e.blessure, e.secours, e.secouruNom, e.absent === 'oui' ? 'Oui' : 'Non',
      __regCell(e.sigSecouru), e.secouristeNom, __regCell(e.sigSecouriste),
      e.mesures, e.responsable, e.dateMesure, e.inscritPar, '', '', e.typeEvenement || ''
    ]);
  } catch (err) {
    console.error('Registre : écriture impossible', err);
  } finally {
    try { lock.releaseLock(); } catch (x) {}
  }
  // Courriel (Archive.gs : lien SharePoint quand actif, sinon PDF joint tout de suite)
  var html = '<p>Nouvelle entrée au <b>registre d’accidents, d’incidents et de premiers secours</b> de l’usine.</p>'
    + '<table cellpadding="4" style="border-collapse:collapse;font-family:Arial,sans-serif;font-size:13px">'
    + __regRow('Type d’événement', e.typeEvenement || 'Non précisé') + __regRow('Entrée', e.id) + __regRow('Date et heure', (e.date || '') + (e.heure ? ' à ' + e.heure : ''))
    + __regRow('Lieu', e.lieu) + __regRow('Personne secourue', e.secouruNom + (e.metier ? ' (' + e.metier + ')' : ''))
    + __regRow('Blessure ou malaise', e.blessure) + __regRow('Premiers secours et transport', e.secours)
    + __regRow('Secouriste', e.secouristeNom) + __regRow('Mesures correctives', e.mesures || 'À compléter')
    + __regRow('Inscrit par', e.inscritPar) + '</table>';
  var subj = data.subject || ('Registre d’accidents – ' + e.id);
  var spOn = false; try { spOn = __archSpEnabled(); } catch (eSp) {}
  var notify = spOn ? { to: REG_DEST, name: 'Registre d’accidents – Usine', subject: subj, html: html } : null;
  var queued = __archEnqueue('registre', { entree: { id: e.id, date: e.date, inscritPar: e.inscritPar, secouruNom: e.secouruNom }, pdfBase64: data.pdfBase64, filename: data.filename, notify: notify });
  if (!notify || !queued) {
    try {
      var attach = [];
      if (data.pdfBase64) {
        attach.push(Utilities.newBlob(Utilities.base64Decode(data.pdfBase64), 'application/pdf', data.filename || ('Registre_' + e.id + '.pdf')));
      }
      __mail({ to: REG_DEST, name: 'Registre d’accidents – Usine', subject: subj,
        htmlBody: html + '<p style="color:#777;font-size:12px">Le PDF de l’entrée est en pièce jointe.</p>', attachments: attach });
    } catch (err) {
      console.error('Registre : courriel non envoyé', err);
    }
  }
  return __regJson({ ok: true, id: e.id });
}

function __regRow(label, val) {
  var esc = String(val == null ? '' : val).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/\n/g, '<br>');
  return '<tr><td style="color:#777;vertical-align:top;white-space:nowrap">' + label + '</td><td>' + (esc || '—') + '</td></tr>';
}

function __handleRegistreMesure(data) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    var sh = __regSheet();
    var ids = sh.getRange(1, 1, sh.getLastRow(), 1).getValues();
    for (var i = 1; i < ids.length; i++) {
      if (String(ids[i][0]) === String(data.id)) {
        var r = i + 1;
        sh.getRange(r, 16, 1, 3).setValues([[data.mesures || '', data.responsable || '', data.dateMesure || '']]);
        sh.getRange(r, 20, 1, 2).setValues([[data.par || '', new Date()]]);
        return __regJson({ ok: true });
      }
    }
    console.error('Registre : entrée introuvable pour la mesure', data.id);
    return __regJson({ ok: false, error: 'introuvable' });
  } catch (err) {
    console.error('Registre : mise à jour impossible', err);
    return __regJson({ ok: false });
  } finally {
    try { lock.releaseLock(); } catch (x) {}
  }
}

function __getRegistre() {
  var sh = __regSheet();
  var last = sh.getLastRow();
  if (last < 2) return __regJson({ registre: [] });
  var tz = Session.getScriptTimeZone();
  function d(v) { return (v instanceof Date) ? Utilities.formatDate(v, tz, 'yyyy-MM-dd') : String(v || ''); }
  function h(v) { return (v instanceof Date) ? Utilities.formatDate(v, tz, 'HH:mm') : String(v || ''); }
  var rows = sh.getRange(2, 1, last - 1, REG_HEADERS.length).getValues();
  var list = rows.filter(function (x) { return x[0]; }).map(function (x) {
    // Les signatures ne sont pas renvoyées (trop lourdes pour la liste)
    return {
      id: String(x[0]), date: d(x[2]), heure: h(x[3]), etablissement: x[4], lieu: x[5], metier: x[6],
      description: x[7], blessure: x[8], secours: x[9], secouruNom: x[10], absent: x[11] === 'Oui' ? 'oui' : 'non',
      secouristeNom: x[13], mesures: x[15], responsable: x[16], dateMesure: d(x[17]), inscritPar: x[18], mesurePar: x[19], typeEvenement: x[21] || ''
    };
  });
  return __regJson({ registre: list });
}
