/**
 * Umuti Hafi – base commune (Google Sheets + Apps Script)
 * 1. Dans le Google Sheets : Extensions > Apps Script, coller ce code, enregistrer.
 * 2. Exécuter « installer » : le code administrateur s'affiche dans le journal d'exécution.
 * 3. Déployer > Nouveau déploiement > Application Web. Exécuter en tant que : moi. Accès : tout le monde.
 * Aucun code secret n'est écrit dans ce fichier : il peut rester public.
 */
const TABS = {
  Pharmacies: ['id', 'nom', 'quartier', 'autorisation', 'telephone', 'whatsapp', 'adresse', 'contact', 'ouvre', 'ferme', 'garde', 'lat', 'lng', 'statut', 'abonnement_fin', 'code_hash', 'cree_le', 'pharmacien', 'email', 'jours', 'ferme_jusqu', 'garde_fin', 'conformite_fin', 'valide_le', 'message', 'horaires', 'services', 'autres_services', 'num_statut', 'num_motif', 'retour_le', 'type', 'logo'],
  Documents: ['id', 'pharmacie', 'piece', 'fichier', 'nom', 'type', 'date', 'statut', 'motif'],
  Tendances: ['mois', 'donnees'],
  /* Image du logo, réduite par l'application. Pharmacies.logo garde seulement la date du dernier changement. */
  Logos: ['pharmacie', 'image', 'date'],
  Journal: ['date', 'action', 'pharmacie', 'detail'],
  Stock: ['pharmacie', 'donnees', 'maj', 'suite2', 'suite3', 'suite4'],
  Produits: ['id', 'nom', 'marques', 'ordonnance', 'nom_commercial', 'dci', 'forme', 'dosage', 'conditionnement', 'statut', 'source', 'ajoute_le'],
  Demandes: ['id', 'numero', 'pharmacie', 'produits', 'envoyee', 'reponses', 'mot', 'repondue', 'demandeur', 'quantites'],
  Avis: ['id', 'pharmacie', 'produit', 'toutes', 'quantite', 'date'],
  /* Une ligne par pharmacie et par mois : {idProduit: [demandé, confirmé, refusé, quantité demandée, quantité confirmée, [changements]]} */
  Mouvements: ['cle', 'pharmacie', 'mois', 'donnees', 'suite2', 'suite3', 'suite4'],
  Signalements: ['id', 'pharmacie', 'produit', 'date'],
  Besoins: ['id', 'nom', 'date'],
  Paiements: ['id', 'pharmacie', 'mois', 'reference', 'date', 'statut'],
  Retours: ['id', 'date', 'profil', 'note', 'commentaire', 'langue', 'version', 'statut'],
  Reglages: ['cle', 'valeur']
};
/* Copie du dernier catalogue supprimé, pour pouvoir le restaurer. */
TABS.SauveProduits = TABS.Produits; TABS.SauveStock = TABS.Stock;
// Pièces demandées, séparées par | ; une étoile finale = obligatoire. Modifiable dans Réglages.
const DEFAUTS = { tarif: 0, tarif_gros: 0, paiement: '', essai: 90, fraicheur: 72, delai: 15, annonce: '', email: '', pieces: "La copie de l'accord d'ouverture du Ministre de la Santé Publique valide*|La copie de l'acte d'engagement du Promoteur*|La copie de l'acte d'engagement du pharmacien responsable ou du responsable technique*|La copie de l'autorisation d'exercer du pharmacien responsable*|La copie de l'inscription à l'Ordre National des Pharmaciens du Burundi*|La copie du Numéro d'immatriculation Fiscale (NIF) de la pharmacie*" };
const TYPES = { 'image/jpeg': 'jpg', 'image/png': 'png', 'application/pdf': 'pdf' };
const API = 11, JOUR = 864e5, HEURE = 36e5;
/* Mémoire d'une exécution : chaque feuille et chaque propriété n'est lue qu'une fois par appel. */
let MEMO = {}, PROPS = null, CHANGE = false, MAILS = [], MOUV = {};
const neuf_ = () => { MEMO = {}; PROPS = null; };
const props = () => PROPS = PROPS || (() => { const s = PropertiesService.getScriptProperties(), o = s.getProperties(); return { getProperty: k => k in o ? o[k] : null, setProperty: (k, v) => { o[k] = v; s.setProperty(k, v); } }; })();
/* Cache partagé entre les appels, vidé à chaque changement des pharmacies, stocks, produits ou réglages. */
const PARTAGE = ['Pharmacies', 'Stock', 'Produits', 'Reglages'];
const cache_ = () => CacheService.getScriptCache();
const versionNeuve_ = () => { const v = String(Date.now()) + Math.random(); cache_().put('VER', v, 21600); return v; };
function gardeCache_(k, o) { try { const j = JSON.stringify(o), M = 90000 / 3, n = Math.ceil(j.length / M); if (n > 20) return; const L = {}; for (let i = 0; i < n; i++) L[k + '.' + i] = j.slice(i * M, (i + 1) * M); L[k] = String(n); cache_().putAll(L, 300); } catch (e) { console.error(e); } }
function lisCache_(k) { const n = Number(cache_().get(k) || 0); if (!n) return null; const K = [...Array(n).keys()].map(i => k + '.' + i), L = cache_().getAll(K); return K.every(x => L[x]) ? JSON.parse(K.map(x => L[x]).join('')) : null; }
function avecCache_(nom, f) { const k = (cache_().get('VER') || versionNeuve_()) + API + nom; let o = lisCache_(k); if (!o) { o = f(); gardeCache_(k, o); } return o; }
/* Une modification faite à la main dans le Google Sheets vide aussi le cache. */
function onEdit() { versionNeuve_(); }

/* ---------- Installation ---------- */
function installer() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  Object.keys(TABS).forEach(n => {
    const f = ss.getSheetByName(n) || ss.insertSheet(n); large_(f, TABS[n].length);
    f.getRange(1, 1, 1, TABS[n].length).setValues([TABS[n]]).setFontWeight('bold');
    f.setFrozenRows(1);
  });
  if (!props().getProperty('SECRET')) props().setProperty('SECRET', Utilities.getUuid() + Utilities.getUuid());
  dossier_();
  MailApp.getRemainingDailyQuota();
  if (props().getProperty('ADMIN')) Logger.log('Déjà installé. Code administrateur inchangé. Code perdu : exécuter « nouveauCodeAdmin ».');
  else nouveauCodeAdmin();
}
function nouveauCodeAdmin() {
  const c = code_(16);
  props().setProperty('ADMIN', hash_(c));
  Logger.log('CODE ADMINISTRATEUR (à noter et garder secret) : ' + c);
}

/* Dossier Drive privé : seul le propriétaire du compte Google y a accès. */
function dossier_() {
  const i = props().getProperty('DOSSIER');
  if (i) return DriveApp.getFolderById(i);
  const d = DriveApp.createFolder('Umuti Hafi - Dossiers de conformité'); props().setProperty('DOSSIER', d.getId()); return d;
}

/* ---------- Entrées ---------- */
function doGet() { return json_({ ok: true, service: 'Umuti Hafi' }); }
function doPost(e) {
  let lock = null; neuf_(); CHANGE = false; MAILS = []; MOUV = {};
  try {
    const d = JSON.parse(e.postData.contents), a = String(d.a || '');
    const R = /_$/.test(a) ? null : [PUBLIC, PHARMA, ADMIN].find(g => Object.prototype.hasOwnProperty.call(g, a));
    if (!R) stop_('Action inconnue.');
    let moi = null;
    if (R !== PUBLIC) moi = session_(d.jeton, R === ADMIN ? 'admin' : 'ph');
    if (LECTURE.indexOf(a) < 0) { lock = LockService.getScriptLock(); if (!lock.tryLock(20000)) { lock = null; stop_('Service occupé, réessayez.'); } neuf_(); if (moi && moi.role === 'ph') moi = session_(d.jeton, 'ph'); }
    if (moi && moi.role === 'ph' && moi.p.statut === 'attente' && ['moi', 'piece', 'numero'].indexOf(a) < 0) stop_('Accès fermé tant que votre dossier n’est pas validé.');
    const r = R[a](d, moi) || {};
    if (lock) { const l = lock; lock = null; try { fin_(); } finally { l.releaseLock(); } }
    if (props().getProperty('MAILS')) r.mail = 1;
    /* L'état à jour repart avec la réponse : l'application n'a pas à le redemander. */
    if (d.etat) {
      const role = r.role || (R === ADMIN ? 'admin' : 'ph'), m = session_(r.jeton || d.jeton, role);
      r.etat = role === 'admin' ? ADMIN.admin() : PHARMA.moi({}, m);
      if (d.v !== undefined && d.v !== vcat_()) r.acc = PUBLIC.accueil({ v: d.v });
    }
    return json_(Object.assign({ ok: true }, r));
  } catch (x) {
    if (!x.public) console.error(x && x.stack || x);
    return json_({ ok: false, err: x.public ? x.message : 'Erreur du service. Réessayez.', session: !!x.session });
  } finally { if (lock) try { fin_(); } catch (x) { console.error(x); } finally { lock.releaseLock(); } }
}
/* Avant de rendre la main : écrire, vider le cache partagé, garder les e-mails à envoyer. */
function fin_() {
  mouvements_();
  if (MAILS.length) {
    const t = JSON.stringify(JSON.parse(props().getProperty('MAILS') || '[]').concat(MAILS));
    if (t.length < 8000) props().setProperty('MAILS', t); else MAILS.forEach(envoie_);
    MAILS = [];
  }
  SpreadsheetApp.flush(); if (CHANGE) { versionNeuve_(); CHANGE = false; }
}
function verrou_(f) { const l = LockService.getScriptLock(); if (!l.tryLock(20000)) stop_('Service occupé, réessayez.'); try { neuf_(); return f(); } finally { try { fin_(); } finally { l.releaseLock(); } } }
const LECTURE = ['accueil', 'chercher', 'suivi', 'login', 'moi', 'admin', 'annuaire', 'document', 'lot', 'piece', 'courrier', 'gros', 'stats', 'arrivages', 'logos'];

/* ---------- Outils ---------- */
function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function stop_(m, s) { const e = new Error(m); e.public = true; e.session = s; throw e; }
function hash_(c) { return Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, props().getProperty('SECRET') + '|' + c, Utilities.Charset.UTF_8)); }
function code_(n) {
  const A = 'ABCDEFGHJKLMNPQRSTUVWXYZ23456789';
  const b = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, Utilities.getUuid() + Utilities.getUuid() + Utilities.getUuid());
  return b.slice(0, n).map(x => A[(x + 256) % 32]).join('').replace(/(.{4})(?=.)/g, '$1-');
}
function norme_(c) { return String(c || '').toUpperCase().replace(/[^A-Z0-9]/g, '').replace(/(.{4})(?=.)/g, '$1-'); }
function signe_(p) { return Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(p, props().getProperty('SECRET'))); }
function jeton_(role, id, h) { const p = [role, id, Date.now() + 30 * JOUR, h.slice(0, 10)].join('.'); return p + '.' + signe_(p); }
function session_(j, role) {
  const x = String(j || '').split('.'), fin = () => stop_('Session terminée. Reconnectez-vous.', true);
  if (x.length !== 5 || x[0] !== role || signe_(x.slice(0, 4).join('.')) !== x[4] || +x[2] < Date.now()) fin();
  if (role === 'admin') { if ((props().getProperty('ADMIN') || '').slice(0, 10) !== x[3]) fin(); return { role: role }; }
  const p = lis_('Pharmacies').find(q => q.id === x[1]);
  if (!p || String(p.code_hash).slice(0, 10) !== x[3]) fin();
  return { role: role, p: p };
}
const t_ = (v, max) => String(v == null ? '' : v).replace(/[\u0000-\u001f]+/g, ' ').trim().slice(0, max || 120);
const n_ = (v, a, b, d) => { const x = Number(v); return v === '' || v == null || !isFinite(x) ? d : Math.min(b, Math.max(a, x)); };
const ms_ = v => v instanceof Date ? v.getTime() : Number(v) || 0;
const plat_ = s => String(s).normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase().replace(/\s+/g, ' ').trim();
function tel_(v, obligatoire) {
  const s = t_(v, 25).replace(/[^\d+ ]/g, ''), k = s.replace(/\D/g, '').length;
  if (!k && !obligatoire) return '';
  if (k < 8 || k > 15) stop_('Numéro de téléphone invalide.');
  return s;
}
function mel_(v) { const s = t_(v, 100); if (s && !/^[^\s@,;]+@[^\s@,;]+\.[^\s@,;]+$/.test(s)) stop_('Adresse e-mail invalide.'); return s; }
function frein_(k, max) { const c = CacheService.getScriptCache(), n = Number(c.get(k) || 0) + 1; c.put(k, String(n), 60); if (n > max) stop_('Trop de demandes en ce moment. Réessayez dans une minute.'); }

/* Le texte est écrit avec une apostrophe pour ne jamais devenir une formule. */
const cell_ = v => typeof v === 'string' ? (v ? "'" + v : '') : v;
const feuille_ = n => SpreadsheetApp.getActiveSpreadsheet().getSheetByName(n) || stop_('Base non installée : exécutez « installer ».');
function lis_(n) {
  if (MEMO[n]) return MEMO[n];
  /* Feuille ajoutée par une version récente : vide tant que personne ne l'a utilisée. */
  if ((n === 'Avis' || n === 'Mouvements' || n === 'Retours' || n === 'Logos') && !SpreadsheetApp.getActiveSpreadsheet().getSheetByName(n)) return MEMO[n] = [];
  const K = TABS[n], v = feuille_(n).getDataRange().getValues();
  return MEMO[n] = v.slice(1).map((r, i) => { const o = { _r: i + 2 }; K.forEach((k, j) => { const x = r[j]; o[k] = typeof x === 'string' ? x.replace(/^'/, '') : x === undefined ? '' : x; }); return o; })
    .filter(o => o[K[0]] !== '').map(o => { if (!(o[K[0]] instanceof Date)) o[K[0]] = String(o[K[0]]); return o; });
}
const touche_ = n => { if (PARTAGE.indexOf(n) >= 0) CHANGE = true; };
const ligne_ = (K, o) => K.map(k => cell_(o[k] === undefined ? '' : o[k]));
/* Une feuille neuve a 26 colonnes : on en ajoute si une version du script en demande plus. */
function large_(f, n) { const m = f.getMaxColumns(); if (m < n) f.insertColumnsAfter(m, n - m); }
function ecris_(n, o) { const K = TABS[n], f = feuille_(n); if (K.length > 26) large_(f, K.length); f.getRange(o._r || f.getLastRow() + 1, 1, 1, K.length).setValues([ligne_(K, o)]); touche_(n); if (!MEMO[n] || MEMO[n].indexOf(o) < 0) delete MEMO[n]; }
function ajoute_(n, L) { if (!L.length) return; const K = TABS[n], f = feuille_(n); f.getRange(f.getLastRow() + 1, 1, L.length, K.length).setValues(L.map(o => ligne_(K, o))); touche_(n); delete MEMO[n]; }
/* Réécrit toute la feuille en une fois : bien plus rapide que ligne par ligne. */
function refais_(n, L) { const K = TABS[n], f = feuille_(n), der = f.getLastRow(); if (L.length) f.getRange(2, 1, L.length, K.length).setValues(L.map(o => ligne_(K, o))); if (der > L.length + 1) f.getRange(L.length + 2, 1, der - L.length - 1, K.length).clearContent(); touche_(n); delete MEMO[n]; }
function efface_(n, L) { if (!L.length) return; if (L.length > 3) { const x = L.map(o => o._r); return refais_(n, lis_(n).filter(o => x.indexOf(o._r) < 0)); } const f = feuille_(n); L.map(o => o._r).sort((a, b) => b - a).forEach(r => f.deleteRow(r)); touche_(n); delete MEMO[n]; }
function assure_(n) { const ss = SpreadsheetApp.getActiveSpreadsheet(); if (ss.getSheetByName(n)) return; const f = ss.insertSheet(n); large_(f, TABS[n].length); f.getRange(1, 1, 1, TABS[n].length).setValues([TABS[n]]); }
const id_ = () => Utilities.getUuid().replace(/-/g, '').slice(0, 12);

function reglages_() { const o = Object.assign({}, DEFAUTS); lis_('Reglages').forEach(r => { if (r.cle in o) o[r.cle] = typeof DEFAUTS[r.cle] === 'number' ? Number(r.valeur) : String(r.valeur); }); return o; }
const jour_ = v => v instanceof Date ? Utilities.formatDate(v, 'Africa/Bujumbura', 'yyyy-MM-dd') : /^\d{4}-\d{2}-\d{2}$/.test(String(v || '')) ? String(v) : '';
const auj_ = () => jour_(new Date());
const conforme_ = p => !jour_(p.conformite_fin) || jour_(p.conformite_fin) >= auj_();
const active_ = p => p.statut === 'active' && ms_(p.abonnement_fin) > Date.now() && conforme_(p);
const pieces_ = () => reglages_().pieces.split('|').map(x => x.trim()).filter(Boolean).map(x => ({ n: x.replace(/\*$/, '').trim(), ob: /\*$/.test(x) }));
const docs_ = ph => lis_('Documents').filter(x => x.pharmacie === ph && x.statut !== 'ancien').map(x => ({ id: x.id, k: String(x.piece), nom: String(x.nom), type: String(x.type), t: ms_(x.date), st: x.statut, mo: String(x.motif), url: 'https://drive.google.com/file/d/' + x.fichier + '/view' }));
/* Bilan d'un dossier d'inscription : ce qui reste à examiner, et les manquements constatés. */
const NUMERO = 'Numéro d’enregistrement sur le registre des pharmacies autorisées';
function bilan_(p) {
  const D = docs_(p.id), aVoir = [], manq = [];
  if (p.num_statut === 'refaire') manq.push([NUMERO, String(p.num_motif)]); else if (p.num_statut !== 'conforme') aVoir.push(NUMERO);
  D.forEach(d => { if (d.st === 'refaire') manq.push([d.k, d.mo]); else if (d.st !== 'conforme') aVoir.push(d.k); });
  pieces_().filter(x => x.ob && !D.some(d => d.k === x.n)).forEach(x => manq.push([x.n, 'non reçue']));
  return { aVoir: aVoir, manq: manq };
}
/* Quand la pharmacie a tout corrigé, la demande retournée revient à l'évaluateur. */
function renvoyee_(p) {
  if (!p.retour_le || bilan_(p).manq.length) return;
  p.retour_le = ''; p.message = ''; ecris_('Pharmacies', p); note_('Demande corrigée et renvoyée', p); mail_(reglages_().email, 'Demande corrigée à examiner', p.nom + ', ' + p.quartier);
}
/* Tant que l'examen n'est pas terminé, la pharmacie ne voit pas les refus. */
const docsPh_ = p => docs_(p.id).map(x => { delete x.url; if (p.statut === 'attente' && !p.retour_le && x.st === 'refaire') { x.st = 'attente'; x.mo = ''; } return x; });
const note_ = (action, p, detail) => ecris_('Journal', { date: new Date(), action: action, pharmacie: p ? String(p.nom) : '', detail: detail || '' });
/* Les e-mails partent dans un second appel, sans faire attendre l'utilisateur. */
function mail_(a, sujet, texte) { if (a) MAILS.push([a, sujet, texte]); }
function envoie_([a, sujet, texte]) { try { if (a && MailApp.getRemainingDailyQuota() > 5) MailApp.sendEmail(a, sujet, texte + '\n\nMessage automatique.'); } catch (e) { console.error(e); } }
const nb_ = v => v === '' ? null : Number(v);
/* Horaires : {jour 1 à 7 (lundi à dimanche): ['HH:MM', 'HH:MM']}. Une fermeture avant l'ouverture passe minuit. */
const SERVICES = ["Mesure de la tension artérielle", "Test de glycémie", "Test rapide du paludisme", "Mesure du poids et de la taille", "Conseil pharmaceutique", "Préparations magistrales", "Commande de produits absents", "Livraison à domicile", "Assurances et mutuelles acceptées", "Paiement par téléphone mobile", "Vente ou location de matériel médical"];
const hm_ = x => /^([01]\d|2[0-3]):[0-5]\d$/.test(String(x || '')) ? String(x) : '';
function horaires_(v) { const o = {}; for (let k = 1; k <= 7; k++) { const x = v && v[k]; if (Array.isArray(x) && hm_(x[0]) && hm_(x[1]) && x[0] !== x[1]) o[k] = [x[0], x[1]]; } return Object.keys(o).length ? o : null; }
function lisHor_(p) { try { return p.horaires ? horaires_(JSON.parse(p.horaires)) : null; } catch (e) { return null; } }
/* Renseigne les horaires et services reçus ; ouvre, ferme et jours restent remplis pour la lecture dans la feuille. */
function pratique_(p, d) {
  if (d.h !== undefined) {
    const h = horaires_(d.h); if (!h && !d.g) stop_('Indiquez au moins un jour avec ses heures d’ouverture.');
    p.garde = d.g ? 1 : 0;
    if (h) { const k = Object.keys(h), n = x => Number(x.slice(0, 2)) + Number(x.slice(3)) / 60; Object.assign(p, { horaires: JSON.stringify(h), jours: k.join(''), ouvre: n(h[k[0]][0]), ferme: n(h[k[0]][1]) }); }
  }
  if (d.sv !== undefined) { p.services = SERVICES.filter(x => Array.isArray(d.sv) && d.sv.indexOf(x) >= 0).join(' | '); p.autres_services = t_(d.sa, 160); }
  return p;
}
/* Pharmacie de gros : visible des seules pharmacies de détail, jamais des patients. */
const gros_ = p => p.type === 'gros', publique_ = p => active_(p) && !gros_(p);
const fiche_ = p => ({ id: p.id, ty: gros_(p) ? 1 : 0, lo: ms_(p.logo), n: String(p.nom), q: String(p.quartier), tel: String(p.telephone), wa: String(p.whatsapp), ad: String(p.adresse), ct: String(p.contact), o: nb_(p.ouvre), c: nb_(p.ferme), g: Number(p.garde) || 0, lat: nb_(p.lat), lng: nb_(p.lng), j: String(p.jours || '1234567'), fx: jour_(p.ferme_jusqu), gf: jour_(p.garde_fin), ve: jour_(p.valide_le), h: lisHor_(p), sv: String(p.services || '').split(' | ').filter(Boolean), sa: String(p.autres_services || '') });
const pub_ = p => { const o = { id: p.id, n: String(p.nom), a: String(p.marques), rx: Number(p.ordonnance) || 0 }; if (p.nom_commercial) Object.assign(o, { c: String(p.nom_commercial), d: String(p.dci), f: String(p.forme), s: String(p.dosage), k: String(p.conditionnement) }); return o; };
/* Catalogue public : les produits en attente de validation n'y figurent pas. */
const produits_ = () => lis_('Produits').filter(p => p.statut !== 'attente').map(pub_);
const vcat_ = () => props().getProperty('VCAT') || '0';
const catalogueChange_ = () => props().setProperty('VCAT', String(Date.now()));
/* Stock d'une pharmacie : {idProduit: [0 ou 1, date en ms, [[lot, 'AAAA-MM-JJ'], …]]}, réparti sur quatre cellules si besoin. */
const lisStock_ = l => l ? JSON.parse([l.donnees, l.suite2, l.suite3, l.suite4].join('') || '{}') : {};
function stock_(ph) { const l = lis_('Stock').find(s => s.pharmacie === ph); return { l: l, d: lisStock_(l) }; }
function ligneStock_(ph, d, r) {
  const j = JSON.stringify(d), M = 48000, c = k => j.slice(k * M, (k + 1) * M); if (j.length > 4 * M) stop_('Stock trop volumineux : retirez des produits.');
  return { _r: r, pharmacie: ph, donnees: c(0), maj: new Date(), suite2: c(1), suite3: c(2), suite4: c(3) };
}
function majStock_(ph, f) {
  const s = stock_(ph), av = {}; Object.keys(s.d).forEach(i => av[i] = dispo_(s.d[i])); f(s.d);
  /* Seul un vrai changement compte ; le premier chargement d'un produit n'est pas un mouvement. */
  Object.keys(s.d).forEach(i => { const v = dispo_(s.d[i]); if (i in av && av[i] !== v) bouge_(ph, i, y => change_(y[5], v)); });
  ecris_('Stock', ligneStock_(ph, s.d, s.l && s.l._r)); return s.d; }

/* ---------- Mouvement des produits ---------- */
/* Un changement tient en un nombre : minute x 2 + (1 retour en stock, 0 rupture). Une correction faite dans les 10 minutes s'annule. */
const MIN = 6e4, change_ = (E, v) => { const t = Math.floor(Date.now() / MIN), d = E[E.length - 1]; if (d !== undefined && d % 2 !== v && t - Math.floor(d / 2) < 10) E.pop(); else E.push(t * 2 + v); };
const bouge_ = (ph, i, f) => (MOUV[ph] = MOUV[ph] || []).push([i, f]);
const moisPlus_ = (m, k) => new Date(Date.UTC(Number(m.slice(0, 4)), Number(m.slice(5)) - 1 + k, 15)).toISOString().slice(0, 7);
const debutMois_ = m => Date.UTC(Number(m.slice(0, 4)), Number(m.slice(5)) - 1, 1) - 2 * HEURE;
/* Lignes d'une pharmacie, du mois le plus ancien au plus récent : seule la colonne des clés est lue en entier. */
function lignesMouv_(ph) {
  const f = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Mouvements'), n = f ? f.getLastRow() : 0; if (n < 2) return [];
  return f.getRange(2, 1, n - 1, 1).getValues().map((r, i) => [String(r[0]).replace(/^'/, ''), i + 2]).filter(x => x[0].indexOf(ph + '|') === 0).map(x => ({ m: x[0].slice(ph.length + 1), r: x[1] })).sort((a, b) => a.m < b.m ? -1 : 1);
}
const lisMouv_ = r => { try { return JSON.parse(feuille_('Mouvements').getRange(r, 4, 1, 4).getValues()[0].map(x => String(x).replace(/^'/, '')).join('') || '{}'); } catch (e) { console.error(e); return {}; } };
/* Écrit en une fois les mouvements de l'appel. Un échec ici ne bloque jamais l'opération elle-même. */
function mouvements_() {
  const X = MOUV; MOUV = {};
  Object.keys(X).forEach(ph => {
    try {
      assure_('Mouvements'); const m = auj_().slice(0, 7), L = lignesMouv_(ph), ce = L.find(x => x.m === m), l = L.filter(x => x.m < m).pop(); let d, r;
      if (ce) { d = lisMouv_(ce.r); r = ce.r; }
      else {
        /* Nouveau mois : les ruptures encore ouvertes sont reportées. Au-delà de 13 mois, la plus ancienne ligne est réutilisée. */
        d = {}; if (l) { const a = lisMouv_(l.r); Object.keys(a).forEach(i => { const E = a[i][5], z = E[E.length - 1]; if (z !== undefined && z % 2 === 0) d[i] = [0, 0, 0, 0, 0, [z]]; }); }
        r = L.length >= 13 ? L[0].r : 0;
      }
      X[ph].forEach(x => x[1](d[x[0]] = d[x[0]] || [0, 0, 0, 0, 0, []]));
      const j = JSON.stringify(d), M = 48000, c = k => j.slice(k * M, (k + 1) * M); if (j.length > 4 * M) { console.error('Mouvements trop volumineux'); return; }
      ecris_('Mouvements', { _r: r || undefined, cle: ph + '|' + m, pharmacie: ph, mois: m, donnees: c(0), suite2: c(1), suite3: c(2), suite4: c(3) });
    } catch (e) { console.error(e); }
  });
}
/* Bilan d'une période : [produit, demandé, confirmé, refusé, quantité demandée, quantité confirmée, ruptures, retours, minutes de rupture, recherches, sans résultat] */
function bilanMouv_(ph, per) {
  const m0 = auj_().slice(0, 7), fin = per === 1 ? moisPlus_(m0, -1) : m0, deb = per === 3 ? moisPlus_(m0, -2) : per === 12 ? moisPlus_(m0, -11) : fin;
  const a = debutMois_(deb), b = Math.min(Date.now(), debutMois_(moisPlus_(fin, 1))), L = lignesMouv_(ph), st = stock_(ph).d, R = {}, E = {}, cat = {};
  const o = i => R[i] = R[i] || [i, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]; tous_().forEach(x => { if (!x.att || x.src === ph) cat[x.id] = 1; });
  const lu = {}, lit = l => lu[l.r] = lu[l.r] || lisMouv_(l.r), K = {}, gros = gros_(ph_(ph));
  /* Douze mois : [mois, demandé, confirmé, refusé, ruptures, retours], et demandes ou recherches par quartier sur la période. */
  const M = [...Array(12).keys()].map(k => [moisPlus_(m0, k - 11), 0, 0, 0, 0, 0]);
  L.forEach(l => { const g = M.find(x => x[0] === l.m); if (!g) return; const d = lit(l), t0 = debutMois_(l.m) / MIN; Object.keys(d).forEach(i => { const y = d[i]; if (!i.indexOf('q:')) { if (gros && l.m >= deb && l.m <= fin) K[i.slice(2)] = (K[i.slice(2)] || 0) + y[0]; return; } if (!cat[i]) return; for (let k = 0; k < 3; k++) g[k + 1] += y[k]; y[5].forEach(z => { if (Math.floor(z / 2) >= t0) g[z % 2 ? 5 : 4]++; }); }); });
  const av = L.filter(x => x.m < deb).pop(), D = L.filter(x => x.m >= deb && x.m <= fin); if (av && !D.some(x => x.m === deb)) D.unshift(av);
  D.forEach(l => { const d = lit(l); Object.keys(d).forEach(i => { if (!cat[i]) return; const y = d[i]; if (l.m >= deb) for (let k = 0; k < 5; k++) if (y[k]) o(i)[k + 1] += y[k]; const e = E[i] = E[i] || []; y[5].forEach(z => { if (e.indexOf(z) < 0) e.push(z); }); }); });
  Object.keys(E).forEach(i => {
    let t0 = 0; const dur = t => { const x = Math.min(t, b) - Math.max(t0, a); if (t0 && x > 0) o(i)[8] += Math.round(x / MIN); t0 = 0; };
    E[i].forEach(z => { const t = Math.floor(z / 2) * MIN, v = z % 2; if (t >= a && t < b) o(i)[v ? 7 : 6]++; if (v) dur(t); else t0 = t; });
    /* Rupture encore ouverte : jusqu'à la fin de la période, si le produit est toujours suivi et absent. */
    if (t0 && st[i] && !dispo_(st[i])) dur(b);
  });
  lis_('Tendances').forEach(x => { if (x.mois < deb || x.mois > fin) return; const T = JSON.parse(x.donnees); Object.keys(T).forEach(i => { if (!gros && !i.indexOf('q:')) K[i.slice(2)] = (K[i.slice(2)] || 0) + T[i][0]; if (!cat[i] || !(st[i] || R[i])) return; o(i)[9] += T[i][0]; o(i)[10] += T[i][1]; }); });
  return { per: per, depuis: L.length ? debutMois_(L[0].m) : 0, L: Object.keys(R).map(i => R[i]), M: M, K: Object.keys(K).map(q => [q, K[q]]).sort((x, y) => y[1] - x[1]).slice(0, 8) };
}
/* Un produit n'est disponible que s'il lui reste un lot non périmé (ou aucun lot enregistré). */
const perime_ = L => !!(L && L.length) && L.every(x => x[1] && x[1] < auj_());
const dispo_ = x => x[0] && !perime_(x[2]) ? 1 : 0;
const pose_ = (st, i, v, t) => { st[i] = st[i] && st[i][2] ? [v, t, st[i][2]] : [v, t]; };
const lots_ = L => (Array.isArray(L) ? L : []).slice(0, 20).map(x => [t_(x[0], 40).replace(/[^\p{L}\p{N} .\/_-]/gu, ''), jour_(x[1])]).filter(x => x[0] || x[1]);

/* Produits décrits par le formulaire : c nom commercial, d DCI, f forme, s dosage, k conditionnement primaire. */
const LIBRES = ['reactif ou test', 'consommable medical', 'dispositif medical'];
function fiche5_(r) {
  const o = { nom_commercial: t_(r.c, 80), dci: t_(r.d, 120), forme: t_(r.f, 60), dosage: t_(r.s, 60), conditionnement: t_(r.k, 80) };
  if (!o.nom_commercial || !o.forme || !o.conditionnement || (LIBRES.indexOf(plat_(o.forme)) < 0 && (!o.dci || !o.dosage))) return null;
  o.nom = [o.nom_commercial, o.dosage].filter(Boolean).join(' ') + ', ' + o.forme.toLowerCase() + ', ' + o.conditionnement.toLowerCase(); o.marques = o.dci; return o;
}
const cle5_ = o => [o.nom_commercial, o.dci, o.forme, o.dosage, o.conditionnement].map(x => plat_(x).replace(/\s/g, '')).join('|');
const tous_ = () => lis_('Produits').map(p => Object.assign(pub_(p), { att: p.statut === 'attente' ? 1 : 0, src: String(p.source) }));

const dem_ = d => ({ id: d.id, no: Number(d.numero), ph: d.pharmacie, prs: JSON.parse(d.produits), t: ms_(d.envoyee), rep: d.reponses ? JSON.parse(d.reponses) : null, mot: String(d.mot), tr: ms_(d.repondue) });

/* ---------- Public ---------- */
const PUBLIC = {
  accueil(d) {
    const o = avecCache_('acc', () => PUBLIC.accueil_()); return d.v === o.v ? Object.assign(o, { prods: null }) : o;
  },
  accueil_() {
    const P = lis_('Pharmacies').filter(publique_), g = reglages_(), v = vcat_();
    return { api: API, v: v, prods: produits_(), nb: P.length, quartiers: P.map(p => String(p.quartier)).filter((q, i, a) => q && a.indexOf(q) === i).sort(), cfg: { fraicheur: g.fraicheur, delai: g.delai, essai: g.essai, annonce: g.annonce, pieces: pieces_() } };
  },
  /* Logos demandés par l'application, qui les garde ensuite sur l'appareil. Ceux des grossistes ne sont donnés qu'aux comptes connectés. */
  logos(d) {
    const pro = ['ph', 'admin'].some(r => { try { return !!session_(d.jeton, r); } catch (e) { return false; } }), I = {}; (Array.isArray(d.ids) ? d.ids : []).slice(0, 40).forEach(i => I[String(i)] = 1);
    const P = {}; lis_('Pharmacies').forEach(p => { if (I[p.id] && p.logo && (pro || publique_(p))) P[p.id] = ms_(p.logo); });
    return { L: lis_('Logos').filter(l => P[l.pharmacie]).map(l => [l.pharmacie, P[l.pharmacie], String(l.image)]) };
  },
  annuaire() { return { L: PUBLIC.base_().ph }; },
  /* Données publiques prêtes à chercher : pharmacies visibles, disponibilités sans les lots, produits du catalogue. */
  base_(gros) {
    return avecCache_(gros ? 'baseG' : 'base', () => {
      const cat = {}, S = {}, st = {}; produits_().forEach(p => cat[p.id] = 1); lis_('Stock').forEach(s => S[s.pharmacie] = s);
      const P = lis_('Pharmacies').filter(gros ? p => active_(p) && gros_(p) : publique_); P.forEach(p => { const x = lisStock_(S[p.id]), o = st[p.id] = {}; Object.keys(x).forEach(i => { if (cat[i]) o[i] = [dispo_(x[i]), x[i][1]]; }); });
      return { ph: P.map(fiche_), st: st, fr: reglages_().fraicheur };
    });
  },
  courrier() {
    const L = verrou_(() => { const x = JSON.parse(props().getProperty('MAILS') || '[]'); if (x.length) props().setProperty('MAILS', ''); return x; }); L.forEach(envoie_);
  },
  /* Compteur anonyme des produits recherchés : [idProduit, trouvé ?] */
  compter(d) {
    frein_('cpt', 60); const cat = {}; produits_().forEach(p => cat[p.id] = 1);
    const m = auj_().slice(0, 7), l = lis_('Tendances').find(x => x.mois === m), T = l ? JSON.parse(l.donnees) : {};
    (Array.isArray(d.L) ? d.L : []).slice(0, 15).forEach(x => { const i = String(x[0]); if (!cat[i]) return; const y = T[i] = T[i] || [0, 0]; y[0]++; if (!x[1]) y[1]++; });
    /* Quartier choisi par le patient : un simple compteur, sans lien avec les produits. */
    const q = t_(d.q, 60); if (q && Array.isArray(d.L) && d.L.length && PUBLIC.base_().ph.some(h => h.q === q)) { const y = T['q:' + q] = T['q:' + q] || [0, 0]; y[0]++; }
    const j = JSON.stringify(T); if (j.length < 49000) ecris_('Tendances', { _r: l && l._r, mois: m, donnees: j });
  },
  chercher(d) { return PUBLIC.trouve_(d, false); },
  trouve_(d, gros) {
    const prs = (Array.isArray(d.prs) ? d.prs : []).slice(0, 80).map(String), B = PUBLIC.base_(gros), lim = Date.now() - B.fr * HEURE;
    let vieux = 0; const res = [];
    B.ph.forEach(p => {
      const st = B.st[p.id] || {}, L = {}; let ok = 0, old = 0;
      prs.forEach(i => { const x = st[i]; if (!x) return; if (x[1] < lim) { if (x[0]) old++; return; } L[i] = x; if (x[0]) ok++; });
      if (ok) res.push(Object.assign({}, p, { L: L })); else if (old) vieux++;
    });
    return { res: res, vieux: vieux };
  },
  demande(d) {
    frein_('dem', 60);
    const p = lis_('Pharmacies').find(q => q.id === String(d.ph)), cat = {}; if (!p || !publique_(p)) stop_('Cette pharmacie n’est plus disponible.');
    produits_().forEach(x => cat[x.id] = 1);
    const prs = (Array.isArray(d.prs) ? d.prs : []).map(String).filter((x, i, a) => cat[x] && a.indexOf(x) === i).slice(0, 15); if (!prs.length) stop_('Choisissez au moins un produit.');
    const D = lis_('Demandes'); efface_('Demandes', D.filter(x => ms_(x.envoyee) < Date.now() - 7 * JOUR));
    if (D.filter(x => x.pharmacie === p.id && !x.reponses && ms_(x.envoyee) > Date.now() - JOUR).length >= 40) stop_('Cette pharmacie a trop de demandes en attente. Appelez-la.');
    const no = Number(props().getProperty('NUM') || 100) + 1; props().setProperty('NUM', String(no));
    const x = { id: Utilities.getUuid(), numero: no, pharmacie: p.id, produits: JSON.stringify(prs), envoyee: new Date() }; ecris_('Demandes', x); prs.forEach(i => bouge_(p.id, i, y => y[0]++));
    mail_(String(p.email), 'Demande de confirmation n° ' + no, 'Un patient attend votre réponse. Ouvrez l’application, Espace pro, Demandes.');
    return { d: Object.assign(dem_(Object.assign({ reponses: '', mot: '', repondue: '' }, x)), { n: String(p.nom), tel: String(p.telephone) }) };
  },
  suivi(d) {
    const ids = (Array.isArray(d.ids) ? d.ids : []).slice(0, 30).map(String), P = {}; lis_('Pharmacies').forEach(p => P[p.id] = p);
    return { L: lis_('Demandes').filter(x => ids.indexOf(x.id) >= 0).map(x => Object.assign(dem_(x), { n: P[x.pharmacie] ? String(P[x.pharmacie].nom) : 'Pharmacie', tel: P[x.pharmacie] ? String(P[x.pharmacie].telephone) : '' })) };
  },
  annuler(d) { efface_('Demandes', lis_('Demandes').filter(x => x.id === String(d.id))); },
  signaler(d) {
    frein_('sig', 20); const S = lis_('Signalements'), ph = String(d.ph), pr = String(d.pr);
    if (S.length >= 500 || S.some(s => s.pharmacie === ph && s.produit === pr) || !lis_('Pharmacies').some(p => p.id === ph) || !produits_().some(p => p.id === pr)) return;
    ecris_('Signalements', { id: id_(), pharmacie: ph, produit: pr, date: new Date() });
  },
  besoin(d) { frein_('bes', 20); const n = t_(d.n, 80), B = lis_('Besoins'); if (n.length < 3) stop_('Nom trop court.'); if (B.length < 500 && !B.some(b => plat_(b.nom) === plat_(n))) ecris_('Besoins', { id: id_(), nom: n, date: new Date() }); },
  /* Avis sur l'application : anonyme, jamais relié à une pharmacie ni à une demande. */
  retour(d) {
    frein_('avis', 20); const n = String(d.note); if (['facile', 'moyen', 'difficile'].indexOf(n) < 0) stop_('Indiquez si l’application est facile à utiliser.');
    if (lis_('Retours').length >= 5000) return; assure_('Retours');
    ecris_('Retours', { id: id_(), date: new Date(), profil: ['pharmacie', 'grossiste', 'administrateur'].indexOf(d.profil) < 0 ? 'public' : d.profil, note: n, commentaire: t_(d.txt, 500), langue: t_(d.lg, 2), version: n_(d.ver, 0, 9999, 0), statut: '' });
  },
  inscrire(d) {
    frein_('ins', 10); const o = { nom: t_(d.n, 80), quartier: t_(d.q, 60), autorisation: t_(d.auth, 60), pharmacien: t_(d.phn, 80), email: mel_(d.email) };
    if (!o.nom || !o.quartier || !o.autorisation || !o.pharmacien) stop_('Nom, quartier, numéro d’enregistrement et responsable sont requis.');
    const P = lis_('Pharmacies'); if (P.filter(p => p.statut === 'attente').length >= 40) stop_('Inscriptions momentanément fermées.');
    if (P.some(p => plat_(p.autorisation) === plat_(o.autorisation))) stop_('Une pharmacie est déjà inscrite avec ce numéro. Contactez l’administrateur.');
    const c = code_(12), h = hash_(c);
    ecris_('Pharmacies', pratique_(Object.assign(o, { id: id_(), type: d.ty === 'gros' ? 'gros' : '', code_hash: h, jours: '123456', telephone: tel_(d.tel, 1), whatsapp: tel_(d.wa), adresse: t_(d.ad, 160), contact: t_(d.ct, 80), ouvre: 7, ferme: 20, garde: 0, statut: 'attente', cree_le: new Date() }), d));
    note_('Inscription reçue', o, o.autorisation); mail_(reglages_().email, o.type ? 'Nouvelle pharmacie de gros à vérifier' : 'Nouvelle pharmacie à vérifier', o.nom + ', ' + o.quartier);
    return { code: c, jeton: jeton_('ph', o.id, h) };
  },
  login(d) {
    const h = hash_(norme_(d.code));
    if (h === props().getProperty('ADMIN')) return { role: 'admin', jeton: jeton_('admin', '0', h) };
    const p = lis_('Pharmacies').find(q => q.code_hash && q.code_hash === h);
    if (!p) { Utilities.sleep(1200); stop_('Code incorrect.'); }
    return { role: 'ph', jeton: jeton_('ph', p.id, h) };
  }
};

/* ---------- Pharmacie ---------- */
const detail_ = m => { if (gros_(m.p) || !active_(m.p)) stop_('Réservé aux pharmacies de détail dont l’accès est actif.'); };
const qte_ = x => Math.round(n_(x, 0, 99999, 0)) || 0;
const lisQ_ = x => x.quantites ? JSON.parse(x.quantites) : [];
const tarif_ = (p, g) => gros_(p) && g.tarif_gros ? g.tarif_gros : g.tarif;
/* Demande reçue : celle d'un patient reste anonyme, celle d'une pharmacie de détail donne ses coordonnées. */
const demPro_ = x => { const o = dem_(x), h = x.demandeur && lis_('Pharmacies').find(p => p.id === x.demandeur); if (h) Object.assign(o, { q: lisQ_(x), de: { n: String(h.nom), q: String(h.quartier), tel: String(h.telephone), wa: String(h.whatsapp) } }); return o; };
/* Enregistre ou retire un logo : petite image seulement, jamais de SVG ni d'adresse extérieure. */
function logo_(p, image) {
  const im = String(image || ''); if (im && (im.length > 24000 || !/^data:image\/(png|jpeg);base64,[A-Za-z0-9+\/]+=*$/.test(im))) stop_('Image refusée. Choisissez une photo JPG ou PNG.');
  assure_('Logos'); const l = lis_('Logos').find(x => x.pharmacie === p.id), f = feuille_('Pharmacies'), K = TABS.Pharmacies; large_(f, K.length); f.getRange(1, K.length, 1, 1).setValues([['logo']]);
  if (im) ecris_('Logos', { _r: l && l._r, pharmacie: p.id, image: im, date: new Date() }); else if (l) efface_('Logos', [l]);
  p.logo = im ? Date.now() : ''; ecris_('Pharmacies', p); note_(im ? 'Logo enregistré' : 'Logo retiré', p);
}
const PHARMA = {
  logo(d, m) { logo_(m.p, d.image); },
  moi(d, m) {
    const p = m.p, g = reglages_(), C = { pieces: pieces_(), docs: docsPh_(p), message: String(p.message), retour: ms_(p.retour_le), num: { auth: String(p.autorisation), st: p.retour_le || p.num_statut === 'conforme' ? String(p.num_statut) : '', mo: p.retour_le ? String(p.num_motif) : '' } };
    const base = { ph: Object.assign(fiche_(p), { visible: active_(p), statut: p.statut, fin: ms_(p.abonnement_fin), email: String(p.email), cf: jour_(p.conformite_fin), ok: conforme_(p) }) };
    if (p.statut === 'attente') return Object.assign(base, C, { stock: {}, dem: [] });
    const m0 = auj_().slice(0, 7), T = lis_('Tendances').find(x => x.mois === m0), Q = T ? JSON.parse(T.donnees) : {};
    C.tend = Object.keys(Q).filter(i => i.indexOf('q:')).map(i => [i, Q[i][0], Q[i][1]]).sort((a, b) => b[1] - a[1]).slice(0, 20);
    C.prod = tous_().filter(x => x.att && x.src === p.id);
    return Object.assign(base, C, PHARMA.appro_(p), { ph: base.ph, stock: stock_(p.id).d, dem: lis_('Demandes').filter(x => x.pharmacie === p.id && !x.reponses && ms_(x.envoyee) > Date.now() - (x.demandeur ? 3 : 1) * JOUR).map(demPro_), tarif: tarif_(p, g), paiement: g.paiement, attente: lis_('Paiements').some(x => x.pharmacie === p.id && x.statut === 'attente') });
  },
  /* ---------- Approvisionnement : les pharmacies de détail cherchent chez les pharmacies de gros ---------- */
  gros(d, m) { detail_(m); return PUBLIC.trouve_(d, true); },
  demandeGros(d, m) {
    detail_(m); const p = lis_('Pharmacies').find(q => q.id === String(d.ph)), cat = {}, prs = [], qt = []; if (!p || !active_(p) || !gros_(p)) stop_('Cette pharmacie n’est plus disponible.');
    produits_().forEach(x => cat[x.id] = 1);
    (Array.isArray(d.L) ? d.L : []).forEach(x => { const i = String(x[0]); if (cat[i] && prs.indexOf(i) < 0 && prs.length < 30) { prs.push(i); qt.push(qte_(x[1])); } }); if (!prs.length) stop_('Choisissez au moins un produit.');
    efface_('Demandes', lis_('Demandes').filter(x => ms_(x.envoyee) < Date.now() - 7 * JOUR));
    if (lis_('Demandes').filter(x => x.demandeur === m.p.id && !x.reponses).length >= 30) stop_('Trop de demandes en attente. Annulez-en ou appelez le grossiste.');
    const no = Number(props().getProperty('NUM') || 100) + 1; props().setProperty('NUM', String(no));
    ecris_('Demandes', { id: Utilities.getUuid(), numero: no, pharmacie: p.id, produits: JSON.stringify(prs), envoyee: new Date(), demandeur: m.p.id, quantites: JSON.stringify(qt) }); prs.forEach((i, k) => bouge_(p.id, i, y => { y[0]++; y[3] += qt[k]; })); bouge_(p.id, 'q:' + t_(m.p.quartier, 60), y => y[0]++);
    mail_(String(p.email), 'Demande d’une pharmacie de détail n° ' + no, m.p.nom + ', ' + m.p.quartier + ', attend votre réponse. Ouvrez l’application, Espace pro, Demandes.');
  },
  annulerGros(d, m) { efface_('Demandes', lis_('Demandes').filter(x => x.id === String(d.id) && x.demandeur === m.p.id)); },
  /* Besoins publiés aux grossistes : [produit, quantité, toutes marques ?]. Gardés 30 jours. */
  avis(d, m) {
    detail_(m); assure_('Avis'); const cat = {}, now = new Date(); produits_().forEach(x => cat[x.id] = 1);
    efface_('Avis', lis_('Avis').filter(x => ms_(x.date) < Date.now() - 30 * JOUR));
    const A = lis_('Avis').filter(x => x.pharmacie === m.p.id), N = [];
    (Array.isArray(d.L) ? d.L : []).slice(0, 50).forEach(x => { const i = String(x[0]), a = A.find(y => y.produit === i); if (!cat[i]) return; if (a) { Object.assign(a, { quantite: qte_(x[1]), toutes: x[2] ? 1 : 0, date: now }); ecris_('Avis', a); } else if (!N.some(y => y.produit === i)) N.push({ id: id_(), pharmacie: m.p.id, produit: i, toutes: x[2] ? 1 : 0, quantite: qte_(x[1]), date: now }); });
    if (A.length + N.length > 100) stop_('100 besoins publiés au maximum. Retirez ceux qui sont réglés.');
    ajoute_('Avis', N);
  },
  retirerAvis(d, m) { efface_('Avis', lis_('Avis').filter(x => x.id === String(d.id) && x.pharmacie === m.p.id)); },
  appro_(p) {
    const D = lis_('Demandes'), A = lis_('Avis').filter(x => ms_(x.date) > Date.now() - 30 * JOUR), C = {}, H = {}; produits_().forEach(x => C[x.id] = x); lis_('Pharmacies').forEach(x => H[x.id] = x);
    const cle = i => { const x = C[i]; return x && x.d && x.s && x.f ? [x.d, x.s, x.f].map(y => plat_(y).replace(/\s/g, '')).join('|') : i; };
    if (gros_(p)) {
      const B = {}; A.forEach(x => { const o = H[x.pharmacie]; if (!C[x.produit] || !o || !active_(o)) return; const k = (Number(x.toutes) ? 't' : 'p') + (Number(x.toutes) ? cle(x.produit) : x.produit), b = B[k] = B[k] || { pr: x.produit, tm: Number(x.toutes) || 0, n: 0, q: 0, t: 0 }; b.n++; b.q += Number(x.quantite) || 0; b.t = Math.max(b.t, ms_(x.date)); });
      return { bg: Object.keys(B).map(k => B[k]).sort((a, b) => b.n - a.n || b.t - a.t).slice(0, 200) };
    }
    const G = PUBLIC.base_(true), lim = Date.now() - G.fr * HEURE;
    return {
      env: D.filter(x => x.demandeur === p.id && ms_(x.envoyee) > Date.now() - 7 * JOUR).map(x => Object.assign(dem_(x), { q: lisQ_(x), n: H[x.pharmacie] ? String(H[x.pharmacie].nom) : 'Pharmacie', tel: H[x.pharmacie] ? String(H[x.pharmacie].telephone) : '' })),
      avis: A.filter(x => x.pharmacie === p.id && C[x.produit]).map(x => { const tm = Number(x.toutes) || 0, I = tm ? Object.keys(C).filter(i => cle(i) === cle(x.produit)) : [x.produit]; return { id: x.id, pr: x.produit, tm: tm, q: Number(x.quantite) || 0, t: ms_(x.date), ou: G.ph.filter(h => I.some(i => { const s = (G.st[h.id] || {})[i]; return s && s[0] && s[1] >= lim; })).map(h => [h.n, h.tel]).slice(0, 5) }; })
    };
  },
  /* Arrivages : produits redevenus disponibles chez les grossistes depuis 7 jours, et toujours disponibles. */
  arrivages(d, m) {
    detail_(m);
    return avecCache_('arr', () => {
      const G = PUBLIC.base_(true), a = Date.now() - 7 * JOUR, frais = Date.now() - G.fr * HEURE, m0 = auj_().slice(0, 7), av = jour_(new Date(a)).slice(0, 7), R = {};
      G.ph.forEach(h => lignesMouv_(h.id).filter(l => l.m === m0 || l.m === av).forEach(l => { const d = lisMouv_(l.r); Object.keys(d).forEach(i => {
        const s = (G.st[h.id] || {})[i]; if (!s || !s[0] || s[1] < frais) return;
        d[i][5].forEach(z => { const t = Math.floor(z / 2) * MIN; if (z % 2 === 0 || t < a) return; const o = R[i] = R[i] || { pr: i, t: 0, H: {} }; o.t = Math.max(o.t, t); o.H[h.id] = h.n; });
      }); }));
      return { L: Object.keys(R).map(i => ({ pr: i, t: R[i].t, ou: Object.keys(R[i].H).map(k => R[i].H[k]) })).sort((x, y) => y.t - x.t).slice(0, 100) };
    });
  },
  /* Statistiques réservées aux abonnés, sur leur seule pharmacie. */
  stats(d, m) { if (!active_(m.p)) stop_('Les statistiques sont réservées aux abonnés. Renouvelez votre abonnement pour les consulter.'); const k = Number(d.per); return bilanMouv_(m.p.id, [1, 3, 12].indexOf(k) >= 0 ? k : 0); },
  piece(d, m) {
    const k = String(d.k), p = m.p, mime = String(d.mime); if (!pieces_().some(x => x.n === k)) stop_('Pièce inconnue.'); if (!TYPES[mime]) stop_('Formats acceptés : photo JPG ou PNG, ou PDF.');
    if (String(d.data || '').length > 7e6) stop_('Fichier trop lourd : 5 Mo au maximum.');
    const D = lis_('Documents').filter(x => x.pharmacie === p.id); if (p.statut === 'attente' && D.some(x => x.piece === k && x.statut === 'conforme')) stop_('Cette pièce est déjà déclarée conforme.'); if (D.length >= 30) stop_('Trop de fichiers envoyés. Contactez l’administrateur.');
    let b; try { b = Utilities.base64Decode(String(d.data)); } catch (e) { stop_('Fichier illisible.'); }
    const h = b.slice(0, 4).map(x => (x + 256) % 256).join(), bon = { 'image/jpeg': '255,216,255', 'image/png': '137,80,78,71', 'application/pdf': '37,80,68,70' }[mime]; if (h.indexOf(bon) !== 0) stop_('Le contenu du fichier ne correspond pas à son format.');
    const nom = (p.nom + ' - ' + k).replace(/[^\p{L}\p{N} ._-]/gu, '').slice(0, 120) + '.' + TYPES[mime], f = dossier_().createFile(Utilities.newBlob(b, mime, nom));
    try { return verrou_(() => PHARMA.classe_(ph_(p.id), k, f, t_(d.nom, 100), mime)); } catch (e) { f.setTrashed(true); throw e; }
  },
  classe_(p, k, f, nom, mime) {
    const D = lis_('Documents').filter(x => x.pharmacie === p.id); if (p.statut === 'attente' && D.some(x => x.piece === k && x.statut === 'conforme')) stop_('Cette pièce est déjà déclarée conforme.');
    D.filter(x => x.piece === k && (x.statut === 'attente' || x.statut === 'refaire')).forEach(x => { x.statut = 'ancien'; ecris_('Documents', x); });
    ecris_('Documents', { id: id_(), pharmacie: p.id, piece: k, fichier: f.getId(), nom: nom, type: mime, date: new Date(), statut: 'attente' });
    note_('Pièce reçue', p, k); renvoyee_(p); return { docs: docsPh_(p) };
  },
  numero(d, m) {
    const p = m.p, n = t_(d.auth, 60); if (p.statut !== 'attente' || !p.retour_le || p.num_statut !== 'refaire') stop_('Ce numéro ne peut pas être modifié.');
    if (!n) stop_('Indiquez le numéro d’enregistrement sur le registre des pharmacies autorisées.');
    if (lis_('Pharmacies').some(x => x.id !== p.id && plat_(x.autorisation) === plat_(n))) stop_('Une pharmacie est déjà inscrite avec ce numéro. Contactez l’administrateur.');
    Object.assign(p, { autorisation: n, num_statut: '', num_motif: '' }); ecris_('Pharmacies', p); note_('Numéro corrigé', p, n); renvoyee_(p);
  },
  stock(d, m) {
    const cat = {}; tous_().forEach(x => { if (!x.att || x.src === m.p.id) cat[x.id] = 1; }); const now = Date.now();
    return { stock: majStock_(m.p.id, s => (Array.isArray(d.L) ? d.L : []).slice(0, 2000).forEach(x => { const i = String(x[0]); if (x[1] === null) delete s[i]; else if (cat[i]) { if (x[1] && d.L.length === 1 && s[i] && perime_(s[i][2])) stop_('Tous les lots enregistrés sont périmés. Ajoutez un nouveau lot.'); pose_(s, i, x[1] ? 1 : 0, now); } })) };
  },
  /* Lignes du formulaire, regroupées par produit : {c, d, f, s, k, dispo, lots: [[lot, date]]} */
  importer(d, m) {
    const P = {}, now = Date.now(), neufs = [], pose = []; let refus = 0;
    lis_('Produits').forEach(p => { if (p.nom_commercial && (p.statut !== 'attente' || p.source === m.p.id)) P[cle5_(p)] = p.id; });
    const att = lis_('Produits').filter(p => p.statut === 'attente' && p.source === m.p.id).length;
    (Array.isArray(d.L) ? d.L : []).slice(0, 400).forEach(r => {
      const o = fiche5_(r); if (!o) { refus++; return; } const k = cle5_(o); let i = P[k];
      if (!i) { if (att + neufs.length >= 1500) stop_('Trop de produits en attente de validation. Contactez l’administrateur.'); i = P[k] = id_(); neufs.push(Object.assign(o, { id: i, ordonnance: 0, statut: 'attente', source: m.p.id, ajoute_le: new Date() })); }
      pose.push([i, r.dispo ? 1 : 0, lots_(r.lots)]);
    });
    const st = majStock_(m.p.id, s => pose.forEach(x => { s[x[0]] = x[2].length ? [x[1], now, x[2]] : [x[1], now]; }));
    ajoute_('Produits', neufs); if (neufs.length) note_('Produits proposés', m.p, String(neufs.length));
    if (neufs.length && !d.suite) mail_(reglages_().email, 'Nouveaux produits à valider', m.p.nom + ' : ' + neufs.length);
    return { stock: st, nb: pose.length, neufs: neufs.length, refus: refus, prod: tous_().filter(x => x.att && x.src === m.p.id) };
  },
  lots(d, m) { const i = String(d.pr), L = lots_(d.lots); return { stock: majStock_(m.p.id, s => { if (!s[i]) stop_('Produit introuvable.'); s[i] = L.length ? [s[i][0], Date.now(), L] : [s[i][0], Date.now()]; }) }; },
  /* Erreur de chargement : tout le stock de la pharmacie, et ses produits pas encore validés. */
  viderStock(d, m) {
    if (!d.ok) stop_('Confirmez la suppression.'); const n = Object.keys(stock_(m.p.id).d).length;
    const st = majStock_(m.p.id, s => Object.keys(s).forEach(i => delete s[i])); efface_('Produits', lis_('Produits').filter(p => p.statut === 'attente' && p.source === m.p.id));
    note_('Stock vidé', m.p, String(n)); return { stock: st, prod: [], nb: n };
  },
  confirmer(d, m) { const now = Date.now(); return { stock: majStock_(m.p.id, s => Object.keys(s).forEach(k => s[k][1] = now)) }; },
  coord(d, m) {
    const p = m.p; Object.assign(p, { telephone: tel_(d.tel, 1), whatsapp: tel_(d.wa), adresse: t_(d.ad, 160), contact: t_(d.ct, 80), quartier: t_(d.q, 60) || p.quartier, ouvre: n_(d.o, 0, 24, p.ouvre), ferme: n_(d.c, 0, 24, p.ferme), garde: d.g ? 1 : 0, lat: n_(d.lat, -90, 90, ''), lng: n_(d.lng, -180, 180, ''), email: mel_(d.email), jours: String(d.j || '').replace(/[^1-7]/g, '').slice(0, 7) || p.jours, ferme_jusqu: jour_(d.fx), garde_fin: jour_(d.gf) }); pratique_(p, d);
    ecris_('Pharmacies', p);
  },
  repondre(d, m) {
    const x = lis_('Demandes').find(q => q.id === String(d.id) && q.pharmacie === m.p.id); if (!x) stop_('Cette demande a été annulée.'); if (x.reponses) stop_('Demande déjà traitée.');
    const prs = JSON.parse(x.produits), rep = (Array.isArray(d.rep) ? d.rep : []).map(v => v ? 1 : 0); if (rep.length !== prs.length) stop_('Répondez pour chaque produit.');
    Object.assign(x, { reponses: JSON.stringify(rep), mot: t_(d.mot, 120), repondue: new Date() }); ecris_('Demandes', x);
    const Q = lisQ_(x); prs.forEach((i, k) => bouge_(m.p.id, i, y => { y[rep[k] ? 1 : 2]++; if (rep[k]) y[4] += Number(Q[k]) || 0; }));
    if (x.demandeur) { const h = lis_('Pharmacies').find(p => p.id === x.demandeur); if (h) mail_(String(h.email), 'Réponse du grossiste, demande n° ' + x.numero, m.p.nom + ' a répondu. Ouvrez l’application, Espace pro, Grossistes.'); }
    const now = Date.now(); return { stock: majStock_(m.p.id, s => prs.forEach((i, k) => { if (rep[k] || s[i]) pose_(s, i, rep[k], now); })) };
  },
  payer(d, m) {
    const ref = t_(d.ref, 60); if (!ref) stop_('Indiquez la référence du paiement.'); if (lis_('Paiements').some(x => x.pharmacie === m.p.id && x.statut === 'attente')) stop_('Un paiement est déjà en attente.');
    ecris_('Paiements', { id: id_(), pharmacie: m.p.id, mois: Math.round(n_(d.mois, 1, 12, 1)), reference: ref, date: new Date(), statut: 'attente' });
    mail_(reglages_().email, 'Paiement à vérifier', m.p.nom + ', référence ' + ref);
  }
};

/* ---------- Administrateur ---------- */
const ph_ = id => lis_('Pharmacies').find(p => p.id === String(id)) || stop_('Pharmacie introuvable.');
function codePh_(p) { const c = code_(12); p.code_hash = hash_(c); ecris_('Pharmacies', p); return { code: c, tel: String(p.whatsapp || p.telephone), n: String(p.nom) }; }
const ADMIN = {
  admin() {
    const R = lis_('Retours'), D = lis_('Demandes'), DO = {}, m0 = auj_().slice(0, 7), T = lis_('Tendances').find(x => x.mois === m0), Q = T ? JSON.parse(T.donnees) : {};
    lis_('Documents').forEach(x => { if (x.statut !== 'ancien') (DO[x.pharmacie] = DO[x.pharmacie] || []).push({ id: x.id, k: String(x.piece), nom: String(x.nom), type: String(x.type), t: ms_(x.date), st: x.statut, mo: String(x.motif), url: 'https://drive.google.com/file/d/' + x.fichier + '/view' }); });
    return { ph: lis_('Pharmacies').map(p => Object.assign(fiche_(p), { statut: p.statut, fin: ms_(p.abonnement_fin), auth: String(p.autorisation), visible: active_(p), phn: String(p.pharmacien), email: String(p.email), cf: jour_(p.conformite_fin), ok: conforme_(p), message: String(p.message), num: { st: String(p.num_statut), mo: String(p.num_motif) }, retour: ms_(p.retour_le), cree: ms_(p.cree_le), docs: DO[p.id] || [] })), tend: Object.keys(Q).filter(i => i.indexOf('q:')).map(i => [i, Q[i][0], Q[i][1]]).sort((a, b) => b[1] - a[1]).slice(0, 20), pays: lis_('Paiements').filter(x => x.statut === 'attente').map(x => ({ id: x.id, ph: x.pharmacie, mois: Number(x.mois), ref: String(x.reference), t: ms_(x.date) })), sig: lis_('Signalements').map(s => ({ id: s.id, ph: s.pharmacie, pr: s.produit, t: ms_(s.date) })), bes: lis_('Besoins').map(b => ({ id: b.id, n: String(b.nom) })), cfg: reglages_(), prod: tous_().filter(x => x.att), sauv: JSON.parse(props().getProperty('SAUV') || 'null'), dem: D.length, rep: D.filter(x => x.reponses).length, ret: { n: ['facile', 'moyen', 'difficile'].map(k => R.filter(x => x.note === k).length), L: R.filter(x => x.statut !== 'lu').slice(-100).reverse().map(x => ({ id: x.id, t: ms_(x.date), pf: String(x.profil), note: String(x.note), txt: String(x.commentaire), lg: String(x.langue) })) } };
  },
  document(d) {
    const x = lis_('Documents').find(q => q.id === String(d.id)) || stop_('Document introuvable.');
    return { mime: String(x.type), nom: String(x.nom), data: Utilities.base64Encode(DriveApp.getFileById(x.fichier).getBlob().getBytes()) };
  },
  juger(d) {
    const x = lis_('Documents').find(q => q.id === String(d.id)) || stop_('Document introuvable.'), mo = t_(d.motif, 200); if (!d.oui && !mo) stop_('Indiquez ce qu’il faut corriger.');
    const p = ph_(x.pharmacie); if (p.retour_le) stop_('Demande retournée : attendez la correction de la pharmacie.'); if (x.statut !== 'attente') stop_('Décision déjà enregistrée pour cet élément.');
    if (d.oui) lis_('Documents').filter(q => q.pharmacie === x.pharmacie && q.piece === x.piece && q.statut === 'conforme' && q.id !== x.id).forEach(q => { q.statut = 'ancien'; ecris_('Documents', q); });
    x.statut = d.oui ? 'conforme' : 'refaire'; x.motif = d.oui ? '' : mo; ecris_('Documents', x);
    note_(d.oui ? 'Pièce conforme' : 'Pièce à refaire', p, x.piece + (mo ? ' : ' + mo : '')); if (!d.oui && p.statut !== 'attente') mail_(String(p.email), 'Dossier à compléter', x.piece + ' : ' + mo);
  },
  /* Plusieurs décisions en un seul appel : {id, num, oui, motif} ou {id, num, annule}. */
  decisions(d) { (Array.isArray(d.L) ? d.L : []).slice(0, 50).forEach(x => ADMIN[x.annule ? 'annulerDecision' : x.num ? 'jugerNumero' : 'juger'](x)); },
  jugerNumero(d) {
    const p = ph_(d.id), mo = t_(d.motif, 200); if (!d.oui && !mo) stop_('Indiquez ce qu’il faut corriger.');
    if (p.retour_le) stop_('Demande retournée : attendez la correction de la pharmacie.'); if (p.num_statut) stop_('Décision déjà enregistrée pour cet élément.');
    p.num_statut = d.oui ? 'conforme' : 'refaire'; p.num_motif = d.oui ? '' : mo; ecris_('Pharmacies', p); note_(d.oui ? 'Numéro conforme' : 'Numéro à refaire', p, p.autorisation + (mo ? ' : ' + mo : ''));
  },
  /* Correction d'une erreur de l'évaluateur : l'élément redevient à examiner, et la demande lui revient. */
  annulerDecision(d) {
    let p, quoi;
    if (d.num) { p = ph_(d.id); p.num_statut = ''; p.num_motif = ''; quoi = NUMERO; }
    else { const x = lis_('Documents').find(q => q.id === String(d.id)) || stop_('Document introuvable.'); p = ph_(x.pharmacie); x.statut = 'attente'; x.motif = ''; ecris_('Documents', x); quoi = x.piece; }
    if (p.retour_le) { p.retour_le = ''; p.message = ''; } ecris_('Pharmacies', p); note_('Décision annulée', p, quoi);
  },
  retourner(d) {
    const p = ph_(d.id); if (p.statut !== 'attente') stop_('Pharmacie déjà validée.'); if (p.retour_le) stop_('Cette demande est déjà retournée.');
    const b = bilan_(p); if (b.aVoir.length) stop_('Terminez l’examen avant de décider. Reste à examiner : ' + b.aVoir.join(', ') + '.'); if (!b.manq.length) stop_('Aucun manquement constaté : ouvrez l’accès.');
    const L = b.manq.map(x => '- ' + x[0] + ' : ' + x[1]).join('\n');
    p.retour_le = new Date(); p.message = t_(d.message, 300); ecris_('Pharmacies', p); note_('Demande retournée', p, b.manq.map(x => x[0] + ' : ' + x[1]).join(' | '));
    mail_(String(p.email), 'Votre demande est retournée', 'Éléments à corriger :\n' + L + (p.message ? '\n\n' + p.message : '') + '\n\nOuvrez l’application, Espace pro, avec votre code d’inscription.');
    return { tel: String(p.whatsapp || p.telephone), n: String(p.nom), manq: b.manq };
  },
  message(d) { const p = ph_(d.id); p.message = t_(d.message, 300); ecris_('Pharmacies', p); note_('Message au demandeur', p, p.message); if (p.message) mail_(String(p.email), 'Votre dossier', p.message); },
  conformite(d) { const p = ph_(d.id); p.conformite_fin = jour_(d.fin); ecris_('Pharmacies', p); note_('Échéance de conformité', p, p.conformite_fin || 'sans date'); },
  valider(d) {
    const p = ph_(d.id); if (p.statut !== 'attente') stop_('Pharmacie déjà validée.');
    const b = bilan_(p); if (b.manq.length) stop_('Accès impossible, manquements constatés : retournez la demande.'); if (b.aVoir.length) stop_('Terminez l’examen avant de décider. Reste à examiner : ' + b.aVoir.join(', ') + '.');
    const fin = jour_(d.fin); if (fin && fin < auj_()) stop_('La date d’échéance est déjà passée.');
    Object.assign(p, { statut: 'active', message: '', conformite_fin: fin, valide_le: auj_(), abonnement_fin: new Date(Date.now() + reglages_().essai * JOUR) }); ecris_('Pharmacies', p);
    note_('Accès accordé', p, 'N° ' + p.autorisation); mail_(String(p.email), 'Votre accès est ouvert', 'Connectez-vous dans Espace pro avec le code reçu à l’inscription.');
    return { tel: String(p.whatsapp || p.telephone), n: String(p.nom) };
  },
  changerType(d) { const p = ph_(d.id); p.type = gros_(p) ? '' : 'gros'; ecris_('Pharmacies', p); note_('Type modifié', p, gros_(p) ? 'pharmacie de gros' : 'pharmacie de détail'); },
  nouveauCode(d) { const p = ph_(d.id); note_('Nouveau code', p); return codePh_(p); },
  suspendre(d) { const p = ph_(d.id); if (p.statut === 'attente') stop_('Validez d’abord la pharmacie.'); p.statut = p.statut === 'active' ? 'suspendue' : 'active'; ecris_('Pharmacies', p); note_(p.statut === 'active' ? 'Réactivation' : 'Suspension', p); },
  prolonger(d) { const p = ph_(d.id); p.abonnement_fin = new Date(Math.max(Date.now(), ms_(p.abonnement_fin)) + Math.round(n_(d.mois, 1, 12, 1)) * 30 * JOUR); ecris_('Pharmacies', p); },
  supprimer(d) { const p = ph_(d.id); lis_('Documents').filter(x => x.pharmacie === p.id).forEach(x => { try { DriveApp.getFileById(x.fichier).setTrashed(true); } catch (e) { console.error(e); } }); note_('Suppression', p, t_(d.motif, 200)); ['Stock', 'Documents', 'Demandes', 'Signalements', 'Paiements', 'Avis', 'Mouvements', 'Logos'].forEach(n => efface_(n, lis_(n).filter(x => x.pharmacie === p.id || (x.demandeur && x.demandeur === p.id)))); efface_('Pharmacies', [p]); },
  paiement(d) { const x = lis_('Paiements').find(q => q.id === String(d.id) && q.statut === 'attente') || stop_('Paiement introuvable.'); if (d.oui) ADMIN.prolonger({ id: x.pharmacie, mois: x.mois }); x.statut = d.oui ? 'confirme' : 'refuse'; ecris_('Paiements', x); },
  produits(d) {
    const vus = {}, L = [], now = new Date(); lis_('Produits').forEach(p => { vus[p.nom_commercial ? cle5_(p) : plat_(p.nom)] = 1; });
    (Array.isArray(d.L) ? d.L : []).slice(0, 3000).forEach(r => {
      const o = r.c ? fiche5_(r) : { nom: t_(r.n, 140), marques: t_(r.a, 160) }; if (!o || o.nom.length < 2) return; const k = r.c ? cle5_(o) : plat_(o.nom); if (vus[k]) return; vus[k] = 1;
      L.push(Object.assign(o, { id: id_(), ordonnance: r.rx ? 1 : 0, statut: 'actif', ajoute_le: now }));
    });
    ajoute_('Produits', L); catalogueChange_(); return { nb: L.length };
  },
  validerProduits(d) {
    const ids = (Array.isArray(d.ids) ? d.ids : []).map(String), T = lis_('Produits'), K = {}; let n = 0;
    T.forEach(p => { if (p.statut !== 'attente' && p.nom_commercial) K[cle5_(p)] = p.id; });
    const fusion = {}, retire = [];
    T.filter(p => p.statut === 'attente' && ids.indexOf(p.id) >= 0).forEach(p => {
      n++; const k = cle5_(p); if (K[k]) { (fusion[p.source] = fusion[p.source] || []).push([p.id, K[k]]); retire.push(p); return; }
      K[k] = p.id; p.statut = 'actif'; if (d.rx) p.ordonnance = 1;
    });
    /* Même produit proposé par deux pharmacies : le stock de la seconde rejoint le produit déjà validé. */
    Object.keys(fusion).forEach(ph => majStock_(ph, s => fusion[ph].forEach(x => { if (s[x[0]]) { s[x[1]] = s[x[0]]; delete s[x[0]]; } })));
    if (n) refais_('Produits', T.filter(p => retire.indexOf(p) < 0)); catalogueChange_(); return { nb: n };
  },
  modifProduit(d) {
    const p = lis_('Produits').find(x => x.id === String(d.id)) || stop_('Produit introuvable.');
    if (d.c !== undefined) { const o = fiche5_(d); if (!o) stop_('Remplissez le nom commercial, la DCI, la forme, le dosage et le conditionnement.'); Object.assign(p, o); }
    else { const n = t_(d.n, 140); if (n.length < 2) stop_('Nom trop court.'); Object.assign(p, { nom: n, marques: t_(d.a2, 160) }); }
    p.ordonnance = d.rx ? 1 : 0; ecris_('Produits', p); catalogueChange_();
  },
  supprProduit(d) { const I = (Array.isArray(d.ids) ? d.ids : [d.id]).map(String), L = lis_('Produits').filter(x => I.indexOf(x.id) >= 0); efface_('Produits', L); catalogueChange_(); return { nb: L.length }; },
  /* Tout le catalogue publié disparaît ; une copie permet de revenir en arrière. Les produits en attente restent. */
  viderCatalogue(d) {
    if (!d.ok) stop_('Confirmez la suppression.'); const T = lis_('Produits'), A = T.filter(p => p.statut !== 'attente'), X = {}, garde = [], sauve = []; if (!A.length) stop_('Le catalogue est déjà vide.');
    A.forEach(p => X[p.id] = 1);
    lis_('Stock').forEach(l => { const s = lisStock_(l), a = {}, b = {}; Object.keys(s).forEach(i => (X[i] ? b : a)[i] = s[i]); garde.push(ligneStock_(l.pharmacie, a)); if (Object.keys(b).length) sauve.push(ligneStock_(l.pharmacie, b)); });
    ['SauveProduits', 'SauveStock'].forEach(assure_); refais_('SauveProduits', A); refais_('SauveStock', sauve); SpreadsheetApp.flush();
    refais_('Produits', T.filter(p => !X[p.id])); refais_('Stock', garde); props().setProperty('SAUV', JSON.stringify([A.length, Date.now()]));
    note_('Catalogue supprimé', null, A.length + ' produits'); catalogueChange_(); return { nb: A.length };
  },
  restaurerCatalogue() {
    if (!props().getProperty('SAUV')) stop_('Aucun catalogue à restaurer.');
    const T = lis_('Produits'), K = {}, I = {}, B = {}, S = lis_('Stock'), H = {}; T.forEach(p => { I[p.id] = 1; if (p.statut !== 'attente') K[p.nom_commercial ? cle5_(p) : plat_(p.nom)] = 1; }); lis_('Pharmacies').forEach(p => H[p.id] = 1);
    const R = lis_('SauveProduits').filter(p => !I[p.id] && !K[p.nom_commercial ? cle5_(p) : plat_(p.nom)]); R.forEach(p => B[p.id] = 1);
    lis_('SauveStock').forEach(l => { if (!H[l.pharmacie]) return; const x = lisStock_(l), c = S.find(s => s.pharmacie === l.pharmacie), y = lisStock_(c); Object.keys(x).forEach(i => { if (B[i] && !y[i]) y[i] = x[i]; }); const n = ligneStock_(l.pharmacie, y); if (c) Object.assign(c, n, { _r: c._r }); else S.push(n); });
    ajoute_('Produits', R); refais_('Stock', S); refais_('SauveProduits', []); refais_('SauveStock', []); props().setProperty('SAUV', '');
    note_('Catalogue restauré', null, R.length + ' produits'); catalogueChange_(); return { nb: R.length };
  },
  /* Rappel de lot : quelles pharmacies ont déclaré ce numéro ? */
  lot(d) {
    const q = plat_(d.n).replace(/\s/g, ''), N = {}, H = {}, R = []; if (q.length < 2) stop_('Indiquez un numéro de lot.');
    tous_().forEach(p => N[p.id] = p.n); lis_('Pharmacies').forEach(p => H[p.id] = p);
    lis_('Stock').forEach(l => { const s = lisStock_(l), p = H[l.pharmacie]; if (p) Object.keys(s).forEach(i => (s[i][2] || []).forEach(x => { if (plat_(x[0]).replace(/\s/g, '') === q) R.push({ ph: String(p.nom), tel: String(p.whatsapp || p.telephone), pr: N[i] || '', lot: x[0], exp: x[1] }); })); });
    return { R: R.slice(0, 200) };
  },
  signalement(d) { const s = lis_('Signalements').find(x => x.id === String(d.id)); if (!s) return; if (d.rupture) majStock_(s.pharmacie, st => { if (st[s.produit]) pose_(st, s.produit, 0, Date.now()); }); efface_('Signalements', [s]); },
  retirerLogo(d) { logo_(ph_(d.id), ''); },
  classerRetour(d) { const x = lis_('Retours').find(r => r.id === String(d.id)); if (x) { x.statut = 'lu'; ecris_('Retours', x); } },
  classerBesoin(d) { efface_('Besoins', lis_('Besoins').filter(b => b.id === String(d.id))); },
  reglages(d) {
    const o = { tarif: n_(d.tarif, 0, 1e9, 0), tarif_gros: n_(d.tarif_gros, 0, 1e9, 0), paiement: t_(d.paiement, 300), essai: Math.round(n_(d.essai, 1, 365, 90)), fraicheur: Math.round(n_(d.fraicheur, 1, 720, 72)), delai: Math.round(n_(d.delai, 1, 1440, 15)), annonce: t_(d.annonce, 240), email: mel_(d.email), pieces: t_(d.pieces, 900) || DEFAUTS.pieces }, R = lis_('Reglages');
    if (!o.pieces.split('|').some(x => /\*\s*$/.test(x))) stop_('Gardez au moins une pièce obligatoire (terminée par une étoile).');
    Object.keys(o).forEach(k => { const r = R.find(x => x.cle === k); if (r) { r.valeur = o[k]; ecris_('Reglages', r); } else ecris_('Reglages', { cle: k, valeur: o[k] }); });
  }
};
