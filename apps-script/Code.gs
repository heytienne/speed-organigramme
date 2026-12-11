/**
 * Speed Festival : lien entre le Google Sheet « Rôles et redevabilités - STAFF Speed »
 * et l'organigramme (https://heytienne.github.io/speed-organigramme/).
 *
 * Installation : voir apps-script/README.md
 *  - doGet  : renvoie les pôles et les rôles au format JSON (lecture par l'organigramme)
 *  - doPost : ajoute ou supprime un rôle (écriture depuis l'organigramme)
 *  - miseEnPlace : à lancer UNE fois à la main pour passer le tableau à la nouvelle organisation
 */

const FEUILLE_ROLES = 'Feuille 1';
const FEUILLE_POLES = 'Pôles';
// Colonnes de la feuille des rôles (1 = A)
const COL = { role: 1, pole: 2, why: 3, avant: 4, pendant: 5, m1: 6, m2: 7, m3: 8, ext: 9 };

function doGet() {
  return json_(lireTout_());
}

function doPost(e) {
  let b = {};
  try { b = JSON.parse((e && e.postData && e.postData.contents) || '{}'); } catch (err) { return json_({ ok: false, error: 'Requête illisible' }); }
  const code = PropertiesService.getScriptProperties().getProperty('CODE');
  if (code && b.code !== code) return json_({ ok: false, error: "Code d'équipe incorrect" });
  const lock = LockService.getDocumentLock();
  lock.waitLock(20000);
  try {
    const sh = feuille_(FEUILLE_ROLES);
    if (b.action === 'add') {
      const role = String(b.role || '').trim(), pole = String(b.pole || '').trim();
      if (!role || !pole) return json_({ ok: false, error: 'Nom du rôle et pôle obligatoires' });
      const m = (b.membres || []).slice(0, 3);
      const ligne = [role, pole, b.why || '', (b.avant || []).join('\n'), (b.pendant || []).join('\n'), m[0] || '', m[1] || '', m[2] || '', b.ext || ''];
      const vals = sh.getDataRange().getValues();
      let dernier = 0;
      for (let i = 1; i < vals.length; i++) if (String(vals[i][COL.pole - 1]).trim() === pole) dernier = i + 1;
      if (dernier) { sh.insertRowAfter(dernier); sh.getRange(dernier + 1, 1, 1, ligne.length).setValues([ligne]); }
      else sh.appendRow(ligne);
    } else if (b.action === 'delete') {
      const r = Number(b.row);
      if (!(r > 1)) return json_({ ok: false, error: 'Ligne invalide' });
      const v = sh.getRange(r, 1, 1, 2).getValues()[0];
      if (String(v[0]).trim() !== String(b.role).trim() || String(v[1]).trim() !== String(b.pole).trim())
        return json_({ ok: false, error: 'Le tableau a changé entre-temps, recharge la page' });
      sh.deleteRow(r);
    } else {
      return json_({ ok: false, error: 'Action inconnue' });
    }
    SpreadsheetApp.flush();
    const data = lireTout_();
    data.ok = true;
    return json_(data);
  } finally {
    lock.releaseLock();
  }
}

function lireTout_() {
  const lignes = (s) => String(s || '').split('\n').map((x) => x.trim()).filter(String);
  const vals = feuille_(FEUILLE_ROLES).getDataRange().getValues();
  const rows = [];
  for (let i = 1; i < vals.length; i++) {
    const v = vals[i];
    const role = String(v[COL.role - 1]).trim(), pole = String(v[COL.pole - 1]).trim();
    if (!role || !pole) continue;
    rows.push({
      row: i + 1, role, pole,
      why: String(v[COL.why - 1] || '').trim(),
      avant: lignes(v[COL.avant - 1]), pendant: lignes(v[COL.pendant - 1]),
      membres: [v[COL.m1 - 1], v[COL.m2 - 1], v[COL.m3 - 1]].map((x) => String(x || '').trim()).filter(String),
      ext: String(v[COL.ext - 1] || '').trim(),
    });
  }
  const sp = SpreadsheetApp.getActive().getSheetByName(FEUILLE_POLES);
  const poles = [];
  if (sp) {
    const pv = sp.getDataRange().getValues();
    for (let i = 1; i < pv.length; i++) {
      const famille = String(pv[i][0]).trim(), pole = String(pv[i][1]).trim();
      if (famille && pole) poles.push({ famille, pole, nouveau: /^(oui|x|1|true|vrai)$/i.test(String(pv[i][2]).trim()) });
    }
  }
  return { rows, poles, maj: new Date().toISOString() };
}

function feuille_(nom) {
  const sh = SpreadsheetApp.getActive().getSheetByName(nom);
  if (!sh) throw new Error('Onglet introuvable : ' + nom);
  return sh;
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

/**
 * À lancer UNE fois (menu Exécuter) : passe le tableau aux 5 familles de pôles.
 * - crée l'onglet « Pôles » (famille, pôle, nouveau)
 * - renomme les pôles de la colonne B et déplace quelques rôles vers les nouveaux pôles
 * - remplace « Scribe du cercle » par « Scribe du pôle »
 * - ajoute Respo et Scribe aux pôles qui n'en ont pas
 * Pense à faire une copie du tableau avant (Fichier > Créer une copie).
 */
function miseEnPlace() {
  const ss = SpreadsheetApp.getActive();
  const POLES = [
    ['Programmation et univers', 'Artistes', ''], ['Programmation et univers', 'Communication', ''], ['Programmation et univers', 'Merch', ''],
    ['Expérience festivalier', 'Bar', ''], ['Expérience festivalier', 'Restauration', 'oui'], ['Expérience festivalier', 'Camping et after', 'oui'], ['Expérience festivalier', 'Village et animations', ''],
    ['Technique', 'Technique et lieu', ''], ['Technique', 'Logistique sur place', 'oui'], ['Technique', 'Déchets', ''], ['Technique', 'Conformité réglementaire', 'oui'], ['Technique', 'Déco', ''],
    ['Accueil et sécurité', 'Sécurité', ''], ['Accueil et sécurité', 'Prévention et secours', ''], ['Accueil et sécurité', 'Billetterie et cashless', ''], ['Accueil et sécurité', 'Bénévoles', ''],
    ['Ressources', 'Partenariats', 'oui'], ['Ressources', 'Finances', ''],
  ];
  let sp = ss.getSheetByName(FEUILLE_POLES);
  if (!sp) sp = ss.insertSheet(FEUILLE_POLES);
  sp.clear();
  sp.getRange(1, 1, 1, 3).setValues([['Famille', 'Pôle', 'Nouveau']]).setFontWeight('bold');
  sp.getRange(2, 1, POLES.length, 3).setValues(POLES);
  sp.autoResizeColumns(1, 3);

  const PMAP = {
    'Pilotage': 'Bureau et comité de pilotage', 'Prog': 'Artistes', 'Com': 'Communication', 'Merch': 'Merch', 'Bar': 'Bar',
    'Resto': 'Restauration', 'Camping': 'Camping et after', 'Village': 'Village et animations', 'Technique - Lieu': 'Technique et lieu',
    'Chantier': 'Logistique sur place', 'Sécurité': 'Sécurité', 'Prévention & Secours': 'Prévention et secours',
    'Billetterie': 'Billetterie et cashless', 'Bénévoles': 'Bénévoles', 'Partenariats': 'Partenariats', 'Subventions': 'Finances',
  };
  const RMAP = {
    'Technique - Lieu|Officier règlementaire': 'Conformité réglementaire', 'Technique - Lieu|Mr Caca': 'Déchets',
    'Technique - Lieu|Responsable production': 'Logistique sur place', 'Technique - Lieu|Voiturier': 'Logistique sur place',
    'Chantier|Chef déco': 'Déco', 'Chantier|Scénographe': 'Déco',
  };
  const sh = feuille_(FEUILLE_ROLES);
  sh.getRange(2, COL.pole, Math.max(1, sh.getLastRow() - 1), 1).clearDataValidations();
  const vals = sh.getDataRange().getValues();
  for (let i = 1; i < vals.length; i++) {
    const role = String(vals[i][0]).trim(), pole = String(vals[i][1]).trim();
    const np = RMAP[pole + '|' + role] || PMAP[pole];
    if (np) sh.getRange(i + 1, COL.pole).setValue(np);
    if (/^scribe du cercle$/i.test(role)) sh.getRange(i + 1, COL.role).setValue('Scribe du pôle');
  }
  const apres = sh.getDataRange().getValues();
  ['Déchets', 'Conformité réglementaire', 'Déco'].forEach((p) => {
    const roles = apres.filter((v) => String(v[1]).trim() === p).map((v) => String(v[0]).trim());
    if (roles.indexOf('Respo du pôle') < 0) sh.appendRow(['Respo du pôle', p, '', 'Suivre et arbitrer budget du pôle', '', '', '', '', '']);
    if (roles.indexOf('Scribe du pôle') < 0) sh.appendRow(['Scribe du pôle', p, "Un pôle qui avance ensemble et a le même niveau d'informations", '', '', '', '', '', '']);
  });
  const liste = SpreadsheetApp.newDataValidation()
    .requireValueInList(['Bureau et comité de pilotage'].concat(POLES.map((p) => p[1])), true).setAllowInvalid(true).build();
  sh.getRange(2, COL.pole, sh.getLastRow() - 1, 1).setDataValidation(liste);
}
