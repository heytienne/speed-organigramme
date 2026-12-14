/**
 * Speed Festival : lien entre le Google Sheet « Rôles et redevabilités - STAFF Speed »
 * et l'organigramme (https://heytienne.github.io/speed-organigramme/).
 *
 * Installation : voir apps-script/README.md
 *  - doGet  : renvoie les pôles et les rôles au format JSON (lecture par l'organigramme)
 *  - doPost : ajoute ou supprime un rôle, une redevabilité ou une grande deadline
 *  - miseEnPlace : à lancer UNE fois à la main pour passer le tableau à la nouvelle organisation
 */

const FEUILLE_ROLES = 'Feuille 1';
const FEUILLE_POLES = 'Pôles';
const FEUILLE_DEADLINES = 'Deadlines'; // Pôle | Date | Intitulé | Rôles (séparés par des virgules) | Id | Fait
// Colonnes de la feuille des rôles (1 = A)
const COL = { role: 1, pole: 2, why: 3, avant: 4, pendant: 5, m1: 6, m2: 7, m3: 8, ext: 9 };

function doGet() {
  return json_(lireTout_());
}

function doPost(e) {
  // Toute erreur est renvoyée en JSON : sans ça, Google renvoie une page d'erreur
  // que le navigateur bloque, et l'appli n'affiche que « Failed to fetch ».
  try {
    return doPost_(e);
  } catch (err) {
    return json_({ ok: false, error: 'Erreur du script Google : ' + (err && err.message ? err.message : err) });
  }
}

function doPost_(e) {
  let b = {};
  try { b = JSON.parse((e && e.postData && e.postData.contents) || '{}'); } catch (err) { return json_({ ok: false, error: 'Requête illisible' }); }
  if (b.action === 'admin') {
    const ca = PropertiesService.getScriptProperties().getProperty('CODE_ADMIN');
    if (!ca) return json_({ ok: false, error: "Le code back-office n'est pas encore défini (propriété CODE_ADMIN du script)" });
    return json_({ ok: b.codeAdmin === ca, error: b.codeAdmin === ca ? '' : 'Code back-office incorrect' });
  }
  // Plus de code d'équipe : toute modification est une proposition signée par le prénom connecté.
  if (!String(b.par || b.nom || '').trim()) return json_({ ok: false, error: 'Connecte-toi avec ton prénom pour proposer une modification' });
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return json_({ ok: false, error: 'Le tableau est occupé, réessaie dans quelques secondes' });
  try {
    const sh = feuille_(FEUILLE_ROLES);
    if (b.action === 'add') {
      const role = String(b.role || '').trim(), pole = String(b.pole || '').trim();
      if (!role || !pole) return json_({ ok: false, error: 'Nom du rôle et pôle obligatoires' });
      const m = membres_(b.membres || []);
      const ligne = [role, pole, b.why || '', (b.avant || []).join('\n'), (b.pendant || []).join('\n'), m[0] || '', m[1] || '', m[2] || '', b.ext || ''];
      m.slice(3).forEach((x) => feuilleInscriptions_().appendRow([pole, role, x, new Date()]));
      const vals = sh.getDataRange().getValues();
      let dernier = 0;
      for (let i = 1; i < vals.length; i++) if (String(vals[i][COL.pole - 1]).trim() === pole) dernier = i + 1;
      if (dernier) { sh.insertRowAfter(dernier); sh.getRange(dernier + 1, 1, 1, ligne.length).setValues([ligne]); }
      else sh.appendRow(ligne);
      journal_(b.par, 'a ajouté un rôle', role + ' (' + pole + ')');
    } else if (b.action === 'delete') {
      const r = verifLigne_(sh, b);
      if (typeof r === 'string') return json_({ ok: false, error: r });
      sh.deleteRow(r);
      journal_(b.par, 'a supprimé un rôle', b.role + ' (' + b.pole + ')');
    } else if (b.action === 'addRedev' || b.action === 'delRedev') {
      const r = verifLigne_(sh, b);
      if (typeof r === 'string') return json_({ ok: false, error: r });
      const col = b.phase === 'pendant' ? COL.pendant : b.phase === 'avant' ? COL.avant : 0;
      const texte = String(b.text || '').trim();
      if (!col || !texte) return json_({ ok: false, error: 'Moment ou texte manquant' });
      const cell = sh.getRange(r, col);
      const lignes = String(cell.getValue() || '').split('\n').map((x) => x.trim()).filter(String);
      const par = String(b.par || '').trim().slice(0, 40);
      if (b.action === 'addRedev') { lignes.push(par ? texte + ' (proposé par ' + par + ')' : texte); journal_(par, 'a proposé une redevabilité', b.role + ' (' + b.pole + ') : ' + texte); }
      else {
        const i = lignes.indexOf(texte);
        if (i < 0) return json_({ ok: false, error: 'Redevabilité introuvable, recharge la page' });
        lignes.splice(i, 1);
        journal_(b.par, 'a retiré une redevabilité', b.role + ' (' + b.pole + ') : ' + texte);
      }
      cell.setValue(lignes.join('\n'));
    } else if (b.action === 'join' || b.action === 'leave') {
      // Inscriptions sans limite : tous les prénoms sont rangés dans la colonne F, séparés par des virgules
      const r = verifLigne_(sh, b);
      if (typeof r === 'string') return json_({ ok: false, error: r });
      const nom = String(b.nom || '').trim().slice(0, 40);
      if (!nom) return json_({ ok: false, error: 'Prénom obligatoire' });
      // Un prénom par case (F, G, H) pour respecter les listes déroulantes du tableau ;
      // au-delà de 3 inscrits (ou si la case refuse le prénom), il va dans l'onglet Inscriptions.
      const role = String(b.role).trim(), pole = String(b.pole).trim();
      const eq = (x) => String(x || '').trim().toLowerCase() === nom.toLowerCase();
      const cases = sh.getRange(r, COL.m1, 1, 3).getValues()[0].map((x) => String(x || '').trim());
      const si = feuilleInscriptions_();
      const extra = si.getDataRange().getValues();
      const ie = extra.findIndex((x, k) => k > 0 && String(x[0]).trim() === pole && String(x[1]).trim() === role && eq(x[2]));
      const ic = cases.findIndex((c) => membres_([c]).some(eq));
      if (b.action === 'join') {
        if (ic >= 0 || ie > 0) return json_({ ok: false, error: nom + ' est déjà inscrit·e sur ce rôle' });
        let fait = false;
        const libre = cases.indexOf('');
        if (libre >= 0) {
          try { sh.getRange(r, COL.m1 + libre).setValue(nom); SpreadsheetApp.flush(); fait = true; }
          catch (err) { sh.getRange(r, COL.m1 + libre).clearContent(); }
        }
        if (!fait) si.appendRow([pole, role, nom, new Date()]);
      } else {
        if (ic >= 0) {
          const reste = membres_([cases[ic]]).filter((x) => !eq(x));
          sh.getRange(r, COL.m1 + ic).setValue(reste.join(', '));
        } else if (ie > 0) si.deleteRow(ie + 1);
        else return json_({ ok: false, error: nom + " n'est pas inscrit·e sur ce rôle" });
      }
      journal_(nom, b.action === 'join' ? "s'est inscrit·e" : "s'est retiré·e", b.role + ' (' + b.pole + ')');
    } else if (b.action === 'addDeadline') {
      const pole = String(b.pole || '').trim(), titre = String(b.titre || '').trim(), date = String(b.date || '').trim();
      if (!pole || !titre || !/^\d{4}-\d{2}-\d{2}$/.test(date)) return json_({ ok: false, error: 'Pôle, date et intitulé obligatoires' });
      const d = date.split('-').map(Number);
      feuilleDeadlines_().appendRow([pole, new Date(d[0], d[1] - 1, d[2]), titre, (b.roles || []).join(', '), Utilities.getUuid().slice(0, 8)]);
      journal_(b.par, 'a ajouté une deadline', titre + ' (' + pole + ', ' + date + ')');
    } else if (b.action === 'editDeadline' || b.action === 'doneDeadline') {
      const sd = feuilleDeadlines_();
      const v = sd.getDataRange().getValues();
      let r = 0;
      for (let i = 1; i < v.length; i++) if (String(v[i][4] || 'l' + (i + 1)) === String(b.id)) { r = i + 1; break; }
      if (!r) return json_({ ok: false, error: 'Deadline introuvable, recharge la page' });
      if (b.action === 'doneDeadline') {
        const cell = sd.getRange(r, 6);
        const regle = cell.getDataValidation();
        const caseACocher = regle && regle.getCriteriaType() === SpreadsheetApp.DataValidationCriteria.CHECKBOX;
        cell.setValue(caseACocher ? !!b.fait : (b.fait ? 'oui' : ''));
        journal_(b.par, b.fait ? 'a terminé une deadline' : 'a remis une deadline à faire', String(v[r - 1][2]) + ' (' + String(v[r - 1][0]) + ')');
      } else {
        const titre = String(b.titre || '').trim(), date = String(b.date || '').trim();
        if (!titre || !/^\d{4}-\d{2}-\d{2}$/.test(date)) return json_({ ok: false, error: 'Date et intitulé obligatoires' });
        const d = date.split('-').map(Number);
        sd.getRange(r, 2, 1, 3).setValues([[new Date(d[0], d[1] - 1, d[2]), titre, (b.roles || []).join(', ')]]);
        journal_(b.par, 'a modifié une deadline', titre + ' (' + String(v[r - 1][0]) + ', ' + date + ')');
      }
    } else if (b.action === 'president') {
      // « Devenir président du monde » : candidature rangée dans l'onglet Présidents du monde, visible seulement au back-office
      const nom = String(b.nom || b.par || '').trim().slice(0, 40);
      const sp = feuillePresidents_();
      const deja = sp.getDataRange().getValues().slice(1).some((x) => String(x[1]).trim().toLowerCase() === nom.toLowerCase());
      if (!deja) { sp.appendRow([new Date(), nom]); journal_(nom, 'veut devenir président du monde', 'Bureau et comité de pilotage'); }
    } else if (b.action === 'delDeadline') {
      const sd = feuilleDeadlines_();
      const v = sd.getDataRange().getValues();
      let trouve = 0;
      for (let i = v.length - 1; i >= 1; i--) if (String(v[i][4] || 'l' + (i + 1)) === String(b.id)) { sd.deleteRow(i + 1); trouve = 1; journal_(b.par, 'a supprimé une deadline', String(v[i][2]) + ' (' + String(v[i][0]) + ')'); break; }
      if (!trouve) return json_({ ok: false, error: 'Deadline introuvable, recharge la page' });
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
  const ext = inscriptionsSupp_();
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
      membres: membres_([v[COL.m1 - 1], v[COL.m2 - 1], v[COL.m3 - 1]].concat(ext[pole + '|' + role] || [])),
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
  const deadlines = [];
  const sd = SpreadsheetApp.getActive().getSheetByName(FEUILLE_DEADLINES);
  if (sd) {
    const tz = SpreadsheetApp.getActive().getSpreadsheetTimeZone();
    const dv = sd.getDataRange().getValues();
    for (let i = 1; i < dv.length; i++) {
      const [pole, date, titre, roles, id, fait] = dv[i];
      if (!String(pole).trim() || !String(titre).trim()) continue;
      deadlines.push({
        id: String(id || 'l' + (i + 1)), pole: String(pole).trim(), titre: String(titre).trim(),
        date: date instanceof Date ? Utilities.formatDate(date, tz, 'yyyy-MM-dd') : String(date || '').trim(),
        roles: String(roles || '').split(',').map((x) => x.trim()).filter(String),
        fait: /^(oui|x|vrai|true|1|fait)$/i.test(String(fait === true ? 'oui' : fait || '').trim()),
      });
    }
  }
  return { rows, poles, deadlines, personnes: personnes_(), activite: activite_(), presidents: presidents_(), maj: new Date().toISOString() };
}

function verifLigne_(sh, b) {
  const r = Number(b.row);
  if (!(r > 1)) return 'Ligne invalide';
  const role = String(b.role || '').trim(), pole = String(b.pole || '').trim();
  const v = sh.getRange(r, 1, 1, 2).getValues()[0];
  if (String(v[0]).trim() === role && String(v[1]).trim() === pole) return r;
  // Le tableau a bougé (rôle ajouté ou supprimé entre-temps) : on retrouve la ligne par son nom
  const all = sh.getDataRange().getValues();
  const found = [];
  for (let i = 1; i < all.length; i++) if (String(all[i][0]).trim() === role && String(all[i][1]).trim() === pole) found.push(i + 1);
  if (found.length === 1) return found[0];
  return 'Le tableau a changé entre-temps, recharge la page';
}

function feuilleDeadlines_() {
  const ss = SpreadsheetApp.getActive();
  let sd = ss.getSheetByName(FEUILLE_DEADLINES);
  if (!sd) {
    sd = ss.insertSheet(FEUILLE_DEADLINES);
    sd.getRange(1, 1, 1, 6).setValues([['Pôle', 'Date', 'Intitulé', 'Rôles', 'Id', 'Fait']]).setFontWeight('bold');
    sd.getRange('B:B').setNumberFormat('dd/mm/yyyy');
  }
  if (String(sd.getRange(1, 6).getValue()).trim() !== 'Fait') sd.getRange(1, 6).setValue('Fait').setFontWeight('bold');
  return sd;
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
 * - crée l'onglet « Deadlines »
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
  feuilleDeadlines_();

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

/**
 * À lancer UNE fois à la main (menu Exécuter) : supprime toutes les deadlines
 * de l'onglet « Deadlines » et ajoute la deadline « Speed Festival » du 27/08/2027
 * pour le Bureau et comité de pilotage.
 */
function remiseAZeroDeadlines() {
  const sd = feuilleDeadlines_();
  const n = sd.getLastRow();
  if (n > 1) sd.deleteRows(2, n - 1);
  sd.appendRow(['Bureau et comité de pilotage', new Date(2027, 7, 27), 'Speed Festival', '', Utilities.getUuid().slice(0, 8), '']);
}

// ----- Prénoms, inscriptions, journal d'activité -----
const FEUILLE_PERSONNES = ['Prénoms', 'Feuille 2']; // le premier onglet trouvé donne la liste du sélecteur (colonne A)
const FEUILLE_ACTIVITE = 'Activité'; // Date | Qui | Action | Détail

function membres_(cases) {
  const out = [];
  cases.forEach((c) => String(c || '').split(',').map((x) => x.trim()).filter(String).forEach((x) => {
    if (!out.some((y) => y.toLowerCase() === x.toLowerCase())) out.push(x);
  }));
  return out;
}

function personnes_() {
  const ss = SpreadsheetApp.getActive();
  for (const nom of FEUILLE_PERSONNES) {
    const sh = ss.getSheetByName(nom);
    if (!sh || sh.getLastRow() < 1) continue;
    const vals = sh.getRange(1, 1, sh.getLastRow(), 1).getValues().map((r) => String(r[0] || '').trim()).filter(String);
    const liste = vals.filter((x, i) => !(i === 0 && /^(prénoms?|noms?|membres?|personnes?|qui)$/i.test(x)));
    return [...new Set(liste)];
  }
  return [];
}

function journal_(qui, action, detail) {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(FEUILLE_ACTIVITE);
  if (!sh) {
    sh = ss.insertSheet(FEUILLE_ACTIVITE);
    sh.getRange(1, 1, 1, 4).setValues([['Date', 'Qui', 'Action', 'Détail']]).setFontWeight('bold');
    sh.getRange('A:A').setNumberFormat('dd/mm/yyyy hh:mm');
  }
  sh.appendRow([new Date(), String(qui || '?').slice(0, 40), action, String(detail || '').slice(0, 300)]);
}

function activite_() {
  const sh = SpreadsheetApp.getActive().getSheetByName(FEUILLE_ACTIVITE);
  if (!sh || sh.getLastRow() < 2) return [];
  const n = Math.min(200, sh.getLastRow() - 1);
  return sh.getRange(sh.getLastRow() - n + 1, 1, n, 4).getValues().reverse()
    .map(([d, qui, action, detail]) => ({ date: d instanceof Date ? d.toISOString() : String(d), qui: String(qui), action: String(action), detail: String(detail) }));
}

// ----- Présidents du monde -----
const FEUILLE_PRESIDENTS = 'Présidents du monde'; // Date | Prénom

function feuillePresidents_() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(FEUILLE_PRESIDENTS);
  if (!sh) {
    sh = ss.insertSheet(FEUILLE_PRESIDENTS);
    sh.getRange(1, 1, 1, 2).setValues([['Date', 'Prénom']]).setFontWeight('bold');
    sh.getRange('A:A').setNumberFormat('dd/mm/yyyy hh:mm');
  }
  return sh;
}

function presidents_() {
  const sh = SpreadsheetApp.getActive().getSheetByName(FEUILLE_PRESIDENTS);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues()
    .filter((r) => String(r[1]).trim())
    .map(([d, nom]) => ({ date: d instanceof Date ? d.toISOString() : String(d), nom: String(nom).trim() }));
}

// ----- Inscriptions au-delà de 3 par rôle -----
const FEUILLE_INSCRIPTIONS = 'Inscriptions'; // Pôle | Rôle | Prénom | Date

function feuilleInscriptions_() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(FEUILLE_INSCRIPTIONS);
  if (!sh) {
    sh = ss.insertSheet(FEUILLE_INSCRIPTIONS);
    sh.getRange(1, 1, 1, 4).setValues([['Pôle', 'Rôle', 'Prénom', 'Date']]).setFontWeight('bold');
    sh.getRange('D:D').setNumberFormat('dd/mm/yyyy hh:mm');
  }
  return sh;
}

function inscriptionsSupp_() {
  const sh = SpreadsheetApp.getActive().getSheetByName(FEUILLE_INSCRIPTIONS);
  const out = {};
  if (!sh || sh.getLastRow() < 2) return out;
  sh.getRange(2, 1, sh.getLastRow() - 1, 3).getValues().forEach(([pole, role, nom]) => {
    const k = String(pole).trim() + '|' + String(role).trim();
    if (String(nom).trim()) (out[k] = out[k] || []).push(String(nom).trim());
  });
  return out;
}

// ----- Réorganisation de la commission Technique (demandée le 14 décembre) -----
// À lancer UNE fois depuis l'éditeur : menu déroulant des fonctions › reorgTechnique › Exécuter.
// Relancer ne crée pas de doublons.
function reorgTechnique() {
  const ss = SpreadsheetApp.getActive();
  const sh = feuille_(FEUILLE_ROLES);
  const n = (x) => String(x || '').trim();
  const lire = () => sh.getDataRange().getValues();
  const lignes = (role, pole) => { const v = lire(); const out = []; for (let i = 1; i < v.length; i++) if (n(v[i][0]) === role && (!pole || n(v[i][1]) === pole)) out.push(i + 1); return out; };
  const derniereTechnique = () => { const v = lire(); let d = 0; for (let i = 1; i < v.length; i++) if (['Technique', 'Lieu', 'Logistique', 'Chantier'].includes(n(v[i][1]))) d = i + 1; return d || v.length; };
  const ajouter = (role, pole, why, avant, pendant) => {
    if (lignes(role, pole).length) return;
    const at = derniereTechnique();
    sh.insertRowAfter(at);
    sh.getRange(at + 1, 1, 1, 9).setValues([[role, pole, why || '', (avant || []).join('\n'), (pendant || []).join('\n'), '', '', '', '']]);
  };
  const copier = (role, de, vers) => {
    if (lignes(role, vers).length) return;
    const src = lignes(role, de)[0]; if (!src) return;
    const v = sh.getRange(src, 1, 1, 9).getValues()[0];
    ajouter(role, vers, v[2], String(v[3] || '').split('\n').filter(String), String(v[4] || '').split('\n').filter(String));
  };
  const deplacer = (role, vers) => lignes(role).forEach((r) => { if (['Technique et lieu', 'Logistique sur place', 'Technique', 'Logistique', 'Déchets', 'Lieu', 'Chantier'].includes(n(sh.getRange(r, 2).getValue()))) sh.getRange(r, 2).setValue(vers); });

  // 1. Pôles renommés
  const v0 = lire();
  for (let i = 1; i < v0.length; i++) {
    const p = n(v0[i][1]);
    if (p === 'Technique et lieu') sh.getRange(i + 1, 2).setValue('Technique');
    if (p === 'Logistique sur place') sh.getRange(i + 1, 2).setValue('Logistique');
  }
  // 2. Suppressions : rôle Régisseur, pôle Déchets (sauf le rôle Déchets qui part dans Lieu)
  lignes('Régisseur').reverse().forEach((r) => sh.deleteRow(r));
  deplacer('Déchets', 'Lieu');
  { const v = lire(); for (let i = v.length - 1; i >= 1; i--) if (n(v[i][1]) === 'Déchets') sh.deleteRow(i + 1); }
  // 3. Pôle Technique : Entrée + Technique scènes (remplace Main Stage et Boiler Vroom)
  ajouter('Technique scènes', 'Technique', 'Des scènes qui sonnent et qui tiennent', ['Faire le lien avec Peps Sono pour les scènes', 'Construire le dossier technique des scènes'], []);
  // 4. Pôle Lieu
  deplacer('Signalétique', 'Lieu'); deplacer('Barrières', 'Lieu');
  copier('Responsable production', 'Logistique', 'Lieu');
  copier('Entrée', 'Technique', 'Lieu');
  ajouter('WC', 'Lieu', '', [], ["S'assurer de l'entretien des WC"]);
  // 5. Pôle Logistique
  deplacer('Electricien', 'Logistique'); deplacer('Aquaman', 'Logistique');
  // 6. Pôle Chantier
  ['Chef montage', 'Chef démontage', 'Respo vie de camp', 'Restaurateur semaine'].forEach((r) => deplacer(r, 'Chantier'));
  ['Respo du pôle', 'Scribe du pôle'].forEach((r) => { ajouter(r, 'Lieu'); ajouter(r, 'Chantier'); });

  // 7. Onglet Pôles : la famille Technique devient Technique, Lieu, Logistique, Chantier, Conformité réglementaire, Déco
  const sp = ss.getSheetByName(FEUILLE_POLES);
  const pv = sp.getDataRange().getValues();
  const avantTech = [], apresTech = [];
  let vu = false;
  pv.slice(1).forEach((x) => { if (n(x[0]) === 'Technique') vu = true; else (vu ? apresTech : avantTech).push(x); });
  const tech = [['Technique', 'Technique', ''], ['Technique', 'Lieu', 'oui'], ['Technique', 'Logistique', 'oui'], ['Technique', 'Chantier', 'oui'], ['Technique', 'Conformité réglementaire', 'oui'], ['Technique', 'Déco', '']];
  const toutes = avantTech.concat(tech, apresTech).map((x) => [x[0], x[1], x[2] || '']);
  sp.getRange(2, 1, Math.max(pv.length - 1, 1), 3).clearContent();
  sp.getRange(2, 1, toutes.length, 3).setValues(toutes);

  // 8. Écriture inclusive des rôles (tout l'organigramme)
  const INCL = {
    'Programmateur': 'Programmateur·rice', 'Hôte': 'Hôte·sse', 'Instagrameur': 'Instagrameur·euse', 'Barman': 'Barman·maid',
    'Fournisseur': 'Fournisseur·euse', 'Restaurateur': 'Restaurateur·rice', 'Aquaman': 'Aquaman·woman', 'Electricien': 'Électricien·ne',
    'Officier règlementaire': 'Officier·ère réglementaire', 'Voiturier': 'Voiturier·ère', 'Chef montage': 'Chef·fe montage',
    'Chef démontage': 'Chef·fe démontage', 'Chef déco': 'Chef·fe déco', 'Restaurateur semaine': 'Restaurateur·rice semaine',
    'Communiquant': 'Communiquant·e', 'Trésorier': 'Trésorier·ère',
  };
  const PREN = { 'Technique et lieu': 'Technique', 'Logistique sur place': 'Logistique' };
  { const v = lire(); for (let i = 1; i < v.length; i++) if (INCL[n(v[i][0])]) sh.getRange(i + 1, 1).setValue(INCL[n(v[i][0])]); }
  // Deadlines et onglet Inscriptions suivent les nouveaux noms
  const sd = ss.getSheetByName(FEUILLE_DEADLINES);
  if (sd && sd.getLastRow() > 1) {
    const dv = sd.getRange(2, 1, sd.getLastRow() - 1, 4).getValues();
    dv.forEach((x, i) => {
      const p = PREN[n(x[0])] || n(x[0]);
      const roles = String(x[3] || '').split(',').map(n).filter(String).map((r) => INCL[r] || r).join(', ');
      sd.getRange(i + 2, 1).setValue(p); sd.getRange(i + 2, 4).setValue(roles);
    });
  }
  const si = ss.getSheetByName(FEUILLE_INSCRIPTIONS);
  if (si && si.getLastRow() > 1) {
    const iv = si.getRange(2, 1, si.getLastRow() - 1, 2).getValues();
    iv.forEach((x, i) => si.getRange(i + 2, 1, 1, 2).setValues([[PREN[n(x[0])] || n(x[0]), INCL[n(x[1])] || n(x[1])]]));
  }
  journal_('Etienne', 'a réorganisé la commission Technique', 'Pôles Technique, Lieu, Logistique, Chantier ; rôles en écriture inclusive');
}
