/* INAUGURATIONS FORMAPELEC 2027 — inscriptions (Changis-sur-Marne, Pont-du-Château)
   doPost {action:'inscription', evt:'changis'|'pdc', ...champs du formulaire} -> enregistre une ligne dans l'onglet de l'inauguration,
   range le logo éventuel dans le dossier Drive, et envoie un mail d'information à l'organisateur.
   Premier lancement : exécuter installer() (autorisations), puis Déployer > Nouveau déploiement > Application Web
   (Exécuter en tant que : moi ; Accès : Tout le monde). */
const ORGANISATEUR = 'perez.henri.contact@gmail.com';
const EVTS = {
  changis: { nom: 'Changis-sur-Marne', date: 'vendredi 5 février 2027 à 10 h 30', onglet: 'Changis-sur-Marne' },
  pdc: { nom: 'Pont-du-Château', date: 'mercredi 17 mars 2027 à 10 h 30', onglet: 'Pont-du-Château' }
};
const ENTETES = ['Horodatage', 'Prénom', 'Nom', 'Entreprise', 'Fonction', 'E-mail', 'Téléphone', 'Présence', 'Accompagnants',
  'Représentant', 'Fonction du représentant', 'E-mail du représentant', 'Observation', 'Autres collaborateurs', 'Noms des collaborateurs',
  'Régime / allergies', 'Besoins', 'Logo affiché', 'Fichier logo', 'Accord photo', 'Suivi'];
const PRESENCE = { seul: 'Vient seul(e)', acc: 'Vient accompagné(e)', remp: 'Se fait représenter', non: 'Ne vient pas' };

function installer() {
  const p = PropertiesService.getScriptProperties();
  let ss = p.getProperty('FEUILLE') ? SpreadsheetApp.openById(p.getProperty('FEUILLE')) : null;
  if (!ss) { ss = SpreadsheetApp.create('INAUGURATIONS 2027 — Inscriptions'); p.setProperty('FEUILLE', ss.getId()); }
  Object.keys(EVTS).forEach(function (k) {
    let sh = ss.getSheetByName(EVTS[k].onglet);
    if (!sh) { sh = ss.insertSheet(EVTS[k].onglet); sh.appendRow(ENTETES); sh.setFrozenRows(1); sh.getRange(1, 1, 1, ENTETES.length).setFontWeight('bold'); }
  });
  const f = ss.getSheetByName('Feuille 1') || ss.getSheetByName('Sheet1'); if (f && ss.getSheets().length > 1) ss.deleteSheet(f);
  if (!p.getProperty('DOSSIER')) p.setProperty('DOSSIER', DriveApp.createFolder('INAUGURATIONS 2027 — Logos').getId());
  Logger.log('Tableau : ' + ss.getUrl());
}

function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function txt_(v, n) { return String(v == null ? '' : v).replace(/[\u0000-\u001f]/g, ' ').trim().slice(0, n || 200); }
function long_(v, n) { return String(v == null ? '' : v).replace(/\r/g, '').trim().slice(0, n || 2000); }
function esc_(s) { return String(s).replace(/[&<>"]/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]; }); }

function doGet() { return json_({ ok: true, service: 'inscriptions inaugurations 2027' }); }

function doPost(e) {
  let d; try { d = JSON.parse(e.postData.contents); } catch (err) { return json_({ ok: false, erreur: 'requete' }); }
  if (!d || d.action !== 'inscription') return json_({ ok: false, erreur: 'action' });
  if (d.site) return json_({ ok: true });                                   // champ piège rempli : robot, on ignore sans le dire
  const ev = EVTS[d.evt]; if (!ev) return json_({ ok: false, erreur: 'evenement' });
  const r = {
    prenom: txt_(d.prenom, 60), nom: txt_(d.nom, 80), entreprise: txt_(d.entreprise, 120), fonction: txt_(d.fonction, 120),
    email: txt_(d.email, 160), tel: txt_(d.tel, 40), presence: PRESENCE[d.presence] || '',
    accompagnants: long_(d.accompagnants, 1000), repNom: txt_(d.repNom, 120), repFonction: txt_(d.repFonction, 120), repEmail: txt_(d.repEmail, 160),
    observation: long_(d.observation, 1500), collab: d.collab === 'oui' ? 'Oui' : 'Non', collaborateurs: long_(d.collaborateurs, 1500),
    regime: txt_(d.regime, 200), besoins: (Array.isArray(d.besoins) ? d.besoins : []).map(function (b) { return txt_(b, 60); }).slice(0, 6).join(', '),
    logo: d.logo === 'oui' ? 'Oui' : (d.logo === 'non' ? 'Non' : ''), accordPhoto: d.accordPhoto ? 'Oui' : 'Non'
  };
  if (!r.prenom || !r.nom || !r.entreprise || !r.presence || !/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(r.email)) return json_({ ok: false, erreur: 'champs' });
  if (d.presence === 'remp' && (!r.repNom || !/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(r.repEmail))) return json_({ ok: false, erreur: 'representant' });
  if (d.presence === 'acc' && !r.accompagnants) return json_({ ok: false, erreur: 'accompagnants' });
  let fichierLogo = '';
  const m = String(d.logoFichier || '').match(/^data:(image\/(png|jpeg|jpg|svg\+xml|webp));base64,(.+)$/);
  if (m && m[3].length < 4000000) {
    try {
      const ext = m[2] === 'svg+xml' ? 'svg' : (m[2] === 'jpeg' ? 'jpg' : m[2]);
      const f = DriveApp.getFolderById(PropertiesService.getScriptProperties().getProperty('DOSSIER'))
        .createFile(Utilities.newBlob(Utilities.base64Decode(m[3]), m[1], (r.entreprise + ' - ' + ev.nom).replace(/[\\/:*?"<>|]/g, ' ') + '.' + ext));
      fichierLogo = f.getUrl();
    } catch (err) { fichierLogo = 'échec du dépôt'; }
  }
  const lock = LockService.getScriptLock();
  try { lock.waitLock(20000); } catch (err) { return json_({ ok: false, erreur: 'occupe' }); }
  try {
    const ss = SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty('FEUILLE'));
    ss.getSheetByName(ev.onglet).appendRow([new Date(), r.prenom, r.nom, r.entreprise, r.fonction, r.email, r.tel, r.presence, r.accompagnants,
      r.repNom, r.repFonction, r.repEmail, r.observation, r.collab, r.collaborateurs, r.regime, r.besoins, r.logo, fichierLogo, r.accordPhoto, 'À traiter']);
  } finally { lock.releaseLock(); }
  try { alerte_(ev, r, fichierLogo); } catch (err) { }
  return json_({ ok: true });
}

function alerte_(ev, r, fichierLogo) {
  const lignes = [['Entreprise', r.entreprise], ['Fonction', r.fonction], ['E-mail', r.email], ['Téléphone', r.tel], ['Présence', r.presence],
    ['Accompagnants', r.accompagnants], ['Représentant', [r.repNom, r.repFonction, r.repEmail].filter(String).join(' · ')], ['Observation', r.observation],
    ['Autres collaborateurs', r.collab + (r.collaborateurs ? ' : ' + r.collaborateurs : '')], ['Régime / allergies', r.regime], ['Besoins', r.besoins],
    ['Logo parmi les participants', r.logo + (fichierLogo ? ' (fichier reçu)' : '')], ['Accord photo', r.accordPhoto]].filter(function (l) { return l[1]; });
  const ss = SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty('FEUILLE'));
  const html = '<p>Nouvelle inscription à l\'inauguration de <b>' + esc_(ev.nom) + '</b> (' + esc_(ev.date) + ') :</p>'
    + '<p style="font-size:18px"><b>' + esc_(r.prenom + ' ' + r.nom) + '</b></p><table cellpadding="4" style="border-collapse:collapse">'
    + lignes.map(function (l) { return '<tr><td style="color:#5B6475;vertical-align:top">' + esc_(l[0]) + '</td><td>' + esc_(l[1]).replace(/\n/g, '<br>') + '</td></tr>'; }).join('')
    + '</table><p>À vérifier et à traiter (noms manquants, relance, logo).</p><p><a href="' + ss.getUrl() + '">Ouvrir le tableau des inscriptions</a></p>';
  MailApp.sendEmail({ to: ORGANISATEUR, subject: 'INAUG-' + (ev.nom === 'Pont-du-Château' ? 'PDC' : 'CHANGIS') + ' – Nouvelle inscription : ' + r.prenom + ' ' + r.nom + ' (' + r.entreprise + ')',
    htmlBody: html, name: 'Inaugurations FORMAPELEC' });
}
