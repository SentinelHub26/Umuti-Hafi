/**
 * Umuti Hafi – base commune (Google Sheets + Apps Script)
 * 1. Dans le Google Sheets : Extensions > Apps Script, coller ce code, enregistrer.
 * 2. Exécuter « installer » : le code administrateur s'affiche dans le journal d'exécution.
 * 3. Déployer > Nouveau déploiement > Application Web. Exécuter en tant que : moi. Accès : tout le monde.
 * Aucun code secret n'est écrit dans ce fichier : il peut rester public.
 */
const TABS = {
  Pharmacies: ['id', 'nom', 'quartier', 'autorisation', 'telephone', 'whatsapp', 'adresse', 'contact', 'ouvre', 'ferme', 'garde', 'lat', 'lng', 'statut', 'abonnement_fin', 'code_hash', 'cree_le', 'pharmacien', 'email', 'jours', 'ferme_jusqu', 'garde_fin', 'conformite_fin', 'valide_le', 'message'],
  Documents: ['id', 'pharmacie', 'piece', 'fichier', 'nom', 'type', 'date', 'statut', 'motif'],
  Tendances: ['mois', 'donnees'],
  Journal: ['date', 'action', 'pharmacie', 'detail'],
  Stock: ['pharmacie', 'donnees', 'maj'],
  Produits: ['id', 'nom', 'marques', 'ordonnance'],
  Demandes: ['id', 'numero', 'pharmacie', 'produits', 'envoyee', 'reponses', 'mot', 'repondue'],
  Signalements: ['id', 'pharmacie', 'produit', 'date'],
  Besoins: ['id', 'nom', 'date'],
  Paiements: ['id', 'pharmacie', 'mois', 'reference', 'date', 'statut'],
  Reglages: ['cle', 'valeur']
};
// Pièces demandées, séparées par | ; une étoile finale = obligatoire. Modifiable dans Réglages.
const DEFAUTS = { tarif: 0, paiement: '', essai: 90, fraicheur: 72, delai: 15, annonce: '', email: '', pieces: "La copie de l'accord d'ouverture du Ministre de la Santé Publique valide*|La copie de l'acte d'engagement du Promoteur*|La copie de l'acte d'engagement du pharmacien responsable ou du responsable technique*|La copie de l'autorisation d'exercer du pharmacien responsable*|La copie de l'inscription à l'Ordre National des Pharmaciens du Burundi*|La copie du Numéro d'immatriculation Fiscale (NIF) de la pharmacie*" };
const TYPES = { 'image/jpeg': 'jpg', 'image/png': 'png', 'application/pdf': 'pdf' };
const JOUR = 864e5, HEURE = 36e5;
const props = () => PropertiesService.getScriptProperties();

/* ---------- Installation ---------- */
function installer() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  Object.keys(TABS).forEach(n => {
    const f = ss.getSheetByName(n) || ss.insertSheet(n);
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
  let lock = null;
  try {
    const d = JSON.parse(e.postData.contents), a = String(d.a || '');
    const R = [PUBLIC, PHARMA, ADMIN].find(g => Object.prototype.hasOwnProperty.call(g, a));
    if (!R) stop_('Action inconnue.');
    let moi = null;
    if (R !== PUBLIC) moi = session_(d.jeton, R === ADMIN ? 'admin' : 'ph');
    if (LECTURE.indexOf(a) < 0) { lock = LockService.getScriptLock(); if (!lock.tryLock(20000)) stop_('Service occupé, réessayez.'); if (moi && moi.role === 'ph') moi = session_(d.jeton, 'ph'); }
    if (moi && moi.role === 'ph' && moi.p.statut === 'attente' && ['moi', 'piece'].indexOf(a) < 0) stop_('Accès fermé tant que votre dossier n’est pas validé.');
    const r = R[a](d, moi) || {};
    if (lock) SpreadsheetApp.flush();
    return json_(Object.assign({ ok: true }, r));
  } catch (x) {
    if (!x.public) console.error(x && x.stack || x);
    return json_({ ok: false, err: x.public ? x.message : 'Erreur du service. Réessayez.', session: !!x.session });
  } finally { if (lock) lock.releaseLock(); }
}
const LECTURE = ['accueil', 'chercher', 'suivi', 'login', 'moi', 'admin', 'annuaire', 'document'];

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
  const K = TABS[n], v = feuille_(n).getDataRange().getValues();
  return v.slice(1).map((r, i) => { const o = { _r: i + 2 }; K.forEach((k, j) => { const x = r[j]; o[k] = typeof x === 'string' ? x.replace(/^'/, '') : x === undefined ? '' : x; }); return o; })
    .filter(o => o[K[0]] !== '').map(o => { if (!(o[K[0]] instanceof Date)) o[K[0]] = String(o[K[0]]); return o; });
}
function ecris_(n, o) { const K = TABS[n], f = feuille_(n); f.getRange(o._r || f.getLastRow() + 1, 1, 1, K.length).setValues([K.map(k => cell_(o[k] === undefined ? '' : o[k]))]); }
function ajoute_(n, L) { if (!L.length) return; const K = TABS[n], f = feuille_(n); f.getRange(f.getLastRow() + 1, 1, L.length, K.length).setValues(L.map(o => K.map(k => cell_(o[k] === undefined ? '' : o[k])))); }
function efface_(n, L) { const f = feuille_(n); L.map(o => o._r).sort((a, b) => b - a).forEach(r => f.deleteRow(r)); }
const id_ = () => Utilities.getUuid().replace(/-/g, '').slice(0, 12);

function reglages_() { const o = Object.assign({}, DEFAUTS); lis_('Reglages').forEach(r => { if (r.cle in o) o[r.cle] = typeof DEFAUTS[r.cle] === 'number' ? Number(r.valeur) : String(r.valeur); }); return o; }
const jour_ = v => v instanceof Date ? Utilities.formatDate(v, 'Africa/Bujumbura', 'yyyy-MM-dd') : /^\d{4}-\d{2}-\d{2}$/.test(String(v || '')) ? String(v) : '';
const auj_ = () => jour_(new Date());
const conforme_ = p => !jour_(p.conformite_fin) || jour_(p.conformite_fin) >= auj_();
const active_ = p => p.statut === 'active' && ms_(p.abonnement_fin) > Date.now() && conforme_(p);
const pieces_ = () => reglages_().pieces.split('|').map(x => x.trim()).filter(Boolean).map(x => ({ n: x.replace(/\*$/, '').trim(), ob: /\*$/.test(x) }));
const docs_ = ph => lis_('Documents').filter(x => x.pharmacie === ph && x.statut !== 'ancien').map(x => ({ id: x.id, k: String(x.piece), nom: String(x.nom), type: String(x.type), t: ms_(x.date), st: x.statut, mo: String(x.motif), url: 'https://drive.google.com/file/d/' + x.fichier + '/view' }));
const manque_ = (ph) => { const D = docs_(ph); return pieces_().filter(p => p.ob && !D.some(d => d.k === p.n && d.st === 'conforme')).map(p => p.n); };
const note_ = (action, p, detail) => ecris_('Journal', { date: new Date(), action: action, pharmacie: p ? String(p.nom) : '', detail: detail || '' });
function mail_(a, sujet, texte) { try { if (a && MailApp.getRemainingDailyQuota() > 5) MailApp.sendEmail(a, sujet, texte + '\n\nMessage automatique.'); } catch (e) { console.error(e); } }
const nb_ = v => v === '' ? null : Number(v);
const fiche_ = p => ({ id: p.id, n: String(p.nom), q: String(p.quartier), tel: String(p.telephone), wa: String(p.whatsapp), ad: String(p.adresse), ct: String(p.contact), o: nb_(p.ouvre), c: nb_(p.ferme), g: Number(p.garde) || 0, lat: nb_(p.lat), lng: nb_(p.lng), j: String(p.jours || '1234567'), fx: jour_(p.ferme_jusqu), gf: jour_(p.garde_fin), ve: jour_(p.valide_le) });
const produits_ = () => lis_('Produits').map(p => ({ id: p.id, n: String(p.nom), a: String(p.marques), rx: Number(p.ordonnance) || 0 }));
const vcat_ = () => props().getProperty('VCAT') || '0';
const catalogueChange_ = () => props().setProperty('VCAT', String(Date.now()));
/* Stock d'une pharmacie : {idProduit: [0 ou 1, date en ms]} */
function stock_(ph) { const l = lis_('Stock').find(s => s.pharmacie === ph); return { l: l, d: l ? JSON.parse(l.donnees || '{}') : {} }; }
function majStock_(ph, f) {
  const s = stock_(ph); f(s.d); const j = JSON.stringify(s.d);
  if (j.length > 49000) stop_('Stock trop volumineux : retirez des produits.');
  ecris_('Stock', { _r: s.l && s.l._r, pharmacie: ph, donnees: j, maj: new Date() }); return s.d;
}
const dem_ = d => ({ id: d.id, no: Number(d.numero), ph: d.pharmacie, prs: JSON.parse(d.produits), t: ms_(d.envoyee), rep: d.reponses ? JSON.parse(d.reponses) : null, mot: String(d.mot), tr: ms_(d.repondue) });

/* ---------- Public ---------- */
const PUBLIC = {
  accueil(d) {
    const P = lis_('Pharmacies').filter(active_), g = reglages_(), v = vcat_();
    return { v: v, prods: d.v === v ? null : produits_(), nb: P.length, quartiers: P.map(p => String(p.quartier)).filter((q, i, a) => q && a.indexOf(q) === i).sort(), cfg: { fraicheur: g.fraicheur, delai: g.delai, essai: g.essai, annonce: g.annonce, pieces: pieces_() } };
  },
  annuaire() { return { L: lis_('Pharmacies').filter(active_).map(fiche_) }; },
  /* Compteur anonyme des produits recherchés : [idProduit, trouvé ?] */
  compter(d) {
    frein_('cpt', 60); const cat = {}; produits_().forEach(p => cat[p.id] = 1);
    const m = auj_().slice(0, 7), l = lis_('Tendances').find(x => x.mois === m), T = l ? JSON.parse(l.donnees) : {};
    (Array.isArray(d.L) ? d.L : []).slice(0, 15).forEach(x => { const i = String(x[0]); if (!cat[i]) return; const y = T[i] = T[i] || [0, 0]; y[0]++; if (!x[1]) y[1]++; });
    const j = JSON.stringify(T); if (j.length < 49000) ecris_('Tendances', { _r: l && l._r, mois: m, donnees: j });
  },
  chercher(d) {
    const prs = (Array.isArray(d.prs) ? d.prs : []).slice(0, 15).map(String), lim = Date.now() - reglages_().fraicheur * HEURE, S = {};
    lis_('Stock').forEach(s => S[s.pharmacie] = s.donnees);
    let vieux = 0; const res = [];
    lis_('Pharmacies').filter(active_).forEach(p => {
      const st = JSON.parse(S[p.id] || '{}'), L = {}; let ok = 0, old = 0;
      prs.forEach(i => { const x = st[i]; if (!x) return; if (x[1] < lim) { if (x[0]) old++; return; } L[i] = x; if (x[0]) ok++; });
      if (ok) res.push(Object.assign(fiche_(p), { L: L })); else if (old) vieux++;
    });
    return { res: res, vieux: vieux };
  },
  demande(d) {
    frein_('dem', 60);
    const p = lis_('Pharmacies').find(q => q.id === String(d.ph)), cat = {}; if (!p || !active_(p)) stop_('Cette pharmacie n’est plus disponible.');
    produits_().forEach(x => cat[x.id] = 1);
    const prs = (Array.isArray(d.prs) ? d.prs : []).map(String).filter((x, i, a) => cat[x] && a.indexOf(x) === i).slice(0, 15); if (!prs.length) stop_('Choisissez au moins un produit.');
    const D = lis_('Demandes'); efface_('Demandes', D.filter(x => ms_(x.envoyee) < Date.now() - 7 * JOUR));
    if (D.filter(x => x.pharmacie === p.id && !x.reponses && ms_(x.envoyee) > Date.now() - JOUR).length >= 40) stop_('Cette pharmacie a trop de demandes en attente. Appelez-la.');
    const no = Number(props().getProperty('NUM') || 100) + 1; props().setProperty('NUM', String(no));
    const x = { id: Utilities.getUuid(), numero: no, pharmacie: p.id, produits: JSON.stringify(prs), envoyee: new Date() }; ecris_('Demandes', x);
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
  inscrire(d) {
    frein_('ins', 10); const o = { nom: t_(d.n, 80), quartier: t_(d.q, 60), autorisation: t_(d.auth, 60), pharmacien: t_(d.phn, 80), email: mel_(d.email) };
    if (!o.nom || !o.quartier || !o.autorisation || !o.pharmacien) stop_('Nom, quartier, numéro d’enregistrement et responsable sont requis.');
    const P = lis_('Pharmacies'); if (P.filter(p => p.statut === 'attente').length >= 40) stop_('Inscriptions momentanément fermées.');
    if (P.some(p => plat_(p.autorisation) === plat_(o.autorisation))) stop_('Une pharmacie est déjà inscrite avec ce numéro. Contactez l’administrateur.');
    const c = code_(12), h = hash_(c);
    ecris_('Pharmacies', Object.assign(o, { id: id_(), code_hash: h, jours: '123456', telephone: tel_(d.tel, 1), whatsapp: tel_(d.wa), adresse: t_(d.ad, 160), contact: t_(d.ct, 80), ouvre: 7, ferme: 20, garde: 0, statut: 'attente', cree_le: new Date() }));
    note_('Inscription reçue', o, o.autorisation); mail_(reglages_().email, 'Nouvelle pharmacie à vérifier', o.nom + ', ' + o.quartier);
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
const PHARMA = {
  moi(d, m) {
    const p = m.p, g = reglages_(), C = { pieces: pieces_(), docs: docs_(p.id).map(x => { delete x.url; return x; }), message: String(p.message) };
    const base = { ph: Object.assign(fiche_(p), { visible: active_(p), statut: p.statut, fin: ms_(p.abonnement_fin), email: String(p.email), cf: jour_(p.conformite_fin), ok: conforme_(p) }) };
    if (p.statut === 'attente') return Object.assign(base, C, { stock: {}, dem: [] });
    const m0 = auj_().slice(0, 7), T = lis_('Tendances').find(x => x.mois === m0), Q = T ? JSON.parse(T.donnees) : {};
    C.tend = Object.keys(Q).map(i => [i, Q[i][0], Q[i][1]]).sort((a, b) => b[1] - a[1]).slice(0, 20);
    return Object.assign(base, C, { ph: base.ph, stock: stock_(p.id).d, dem: lis_('Demandes').filter(x => x.pharmacie === p.id && !x.reponses && ms_(x.envoyee) > Date.now() - JOUR).map(dem_), tarif: g.tarif, paiement: g.paiement, attente: lis_('Paiements').some(x => x.pharmacie === p.id && x.statut === 'attente') });
  },
  piece(d, m) {
    const k = String(d.k), p = m.p, mime = String(d.mime); if (!pieces_().some(x => x.n === k)) stop_('Pièce inconnue.'); if (!TYPES[mime]) stop_('Formats acceptés : photo JPG ou PNG, ou PDF.');
    if (String(d.data || '').length > 7e6) stop_('Fichier trop lourd : 5 Mo au maximum.');
    const D = lis_('Documents').filter(x => x.pharmacie === p.id); if (D.length >= 30) stop_('Trop de fichiers envoyés. Contactez l’administrateur.');
    let b; try { b = Utilities.base64Decode(String(d.data)); } catch (e) { stop_('Fichier illisible.'); }
    const h = b.slice(0, 4).map(x => (x + 256) % 256).join(), bon = { 'image/jpeg': '255,216,255', 'image/png': '137,80,78,71', 'application/pdf': '37,80,68,70' }[mime]; if (h.indexOf(bon) !== 0) stop_('Le contenu du fichier ne correspond pas à son format.');
    const nom = (p.nom + ' - ' + k).replace(/[^\p{L}\p{N} ._-]/gu, '').slice(0, 120) + '.' + TYPES[mime], f = dossier_().createFile(Utilities.newBlob(b, mime, nom));
    D.filter(x => x.piece === k && (x.statut === 'attente' || x.statut === 'refaire')).forEach(x => { x.statut = 'ancien'; ecris_('Documents', x); });
    ecris_('Documents', { id: id_(), pharmacie: p.id, piece: k, fichier: f.getId(), nom: t_(d.nom, 100), type: mime, date: new Date(), statut: 'attente' });
    note_('Pièce reçue', p, k); return { docs: docs_(p.id).map(x => { delete x.url; return x; }) };
  },
  stock(d, m) {
    const cat = {}; produits_().forEach(x => cat[x.id] = 1); const now = Date.now();
    return { stock: majStock_(m.p.id, s => (Array.isArray(d.L) ? d.L : []).slice(0, 2000).forEach(x => { const i = String(x[0]); if (x[1] === null) delete s[i]; else if (cat[i]) s[i] = [x[1] ? 1 : 0, now]; })) };
  },
  confirmer(d, m) { const now = Date.now(); return { stock: majStock_(m.p.id, s => Object.keys(s).forEach(k => s[k][1] = now)) }; },
  coord(d, m) {
    const p = m.p; Object.assign(p, { telephone: tel_(d.tel, 1), whatsapp: tel_(d.wa), adresse: t_(d.ad, 160), contact: t_(d.ct, 80), quartier: t_(d.q, 60) || p.quartier, ouvre: n_(d.o, 0, 24, 7), ferme: n_(d.c, 0, 24, 20), garde: d.g ? 1 : 0, lat: n_(d.lat, -90, 90, ''), lng: n_(d.lng, -180, 180, ''), email: mel_(d.email), jours: String(d.j || '').replace(/[^1-7]/g, '').slice(0, 7) || '1234567', ferme_jusqu: jour_(d.fx), garde_fin: jour_(d.gf) });
    ecris_('Pharmacies', p);
  },
  repondre(d, m) {
    const x = lis_('Demandes').find(q => q.id === String(d.id) && q.pharmacie === m.p.id); if (!x) stop_('Le patient a annulé cette demande.'); if (x.reponses) stop_('Demande déjà traitée.');
    const prs = JSON.parse(x.produits), rep = (Array.isArray(d.rep) ? d.rep : []).map(v => v ? 1 : 0); if (rep.length !== prs.length) stop_('Répondez pour chaque produit.');
    Object.assign(x, { reponses: JSON.stringify(rep), mot: t_(d.mot, 120), repondue: new Date() }); ecris_('Demandes', x);
    const now = Date.now(); return { stock: majStock_(m.p.id, s => prs.forEach((i, k) => { if (rep[k] || s[i]) s[i] = [rep[k], now]; })) };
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
    const D = lis_('Demandes'), DO = {}, m0 = auj_().slice(0, 7), T = lis_('Tendances').find(x => x.mois === m0), Q = T ? JSON.parse(T.donnees) : {};
    lis_('Documents').forEach(x => { if (x.statut !== 'ancien') (DO[x.pharmacie] = DO[x.pharmacie] || []).push({ id: x.id, k: String(x.piece), nom: String(x.nom), type: String(x.type), t: ms_(x.date), st: x.statut, mo: String(x.motif), url: 'https://drive.google.com/file/d/' + x.fichier + '/view' }); });
    return { ph: lis_('Pharmacies').map(p => Object.assign(fiche_(p), { statut: p.statut, fin: ms_(p.abonnement_fin), auth: String(p.autorisation), visible: active_(p), phn: String(p.pharmacien), email: String(p.email), cf: jour_(p.conformite_fin), ok: conforme_(p), message: String(p.message), cree: ms_(p.cree_le), docs: DO[p.id] || [] })), tend: Object.keys(Q).map(i => [i, Q[i][0], Q[i][1]]).sort((a, b) => b[1] - a[1]).slice(0, 20), pays: lis_('Paiements').filter(x => x.statut === 'attente').map(x => ({ id: x.id, ph: x.pharmacie, mois: Number(x.mois), ref: String(x.reference), t: ms_(x.date) })), sig: lis_('Signalements').map(s => ({ id: s.id, ph: s.pharmacie, pr: s.produit, t: ms_(s.date) })), bes: lis_('Besoins').map(b => ({ id: b.id, n: String(b.nom) })), cfg: reglages_(), dem: D.length, rep: D.filter(x => x.reponses).length };
  },
  document(d) {
    const x = lis_('Documents').find(q => q.id === String(d.id)) || stop_('Document introuvable.');
    return { mime: String(x.type), nom: String(x.nom), data: Utilities.base64Encode(DriveApp.getFileById(x.fichier).getBlob().getBytes()) };
  },
  juger(d) {
    const x = lis_('Documents').find(q => q.id === String(d.id)) || stop_('Document introuvable.'), mo = t_(d.motif, 200); if (!d.oui && !mo) stop_('Indiquez ce qu’il faut corriger.');
    if (d.oui) lis_('Documents').filter(q => q.pharmacie === x.pharmacie && q.piece === x.piece && q.statut === 'conforme' && q.id !== x.id).forEach(q => { q.statut = 'ancien'; ecris_('Documents', q); });
    x.statut = d.oui ? 'conforme' : 'refaire'; x.motif = d.oui ? '' : mo; ecris_('Documents', x);
    const p = ph_(x.pharmacie); note_(d.oui ? 'Pièce conforme' : 'Pièce à refaire', p, x.piece + (mo ? ' : ' + mo : '')); if (!d.oui) mail_(String(p.email), 'Dossier à compléter', x.piece + ' : ' + mo);
  },
  message(d) { const p = ph_(d.id); p.message = t_(d.message, 300); ecris_('Pharmacies', p); note_('Message au demandeur', p, p.message); if (p.message) mail_(String(p.email), 'Votre dossier', p.message); },
  conformite(d) { const p = ph_(d.id); p.conformite_fin = jour_(d.fin); ecris_('Pharmacies', p); note_('Échéance de conformité', p, p.conformite_fin || 'sans date'); },
  valider(d) {
    const p = ph_(d.id); if (p.statut !== 'attente') stop_('Pharmacie déjà validée.');
    const M = manque_(p.id); if (M.length) stop_('Accès impossible. Pièces à recevoir ou à déclarer conformes : ' + M.join(', ') + '.');
    const fin = jour_(d.fin); if (fin && fin < auj_()) stop_('La date d’échéance est déjà passée.');
    Object.assign(p, { statut: 'active', message: '', conformite_fin: fin, valide_le: auj_(), abonnement_fin: new Date(Date.now() + reglages_().essai * JOUR) }); ecris_('Pharmacies', p);
    note_('Accès accordé', p, 'N° ' + p.autorisation); mail_(String(p.email), 'Votre accès est ouvert', 'Connectez-vous dans Espace pro avec le code reçu à l’inscription.');
    return { tel: String(p.whatsapp || p.telephone), n: String(p.nom) };
  },
  nouveauCode(d) { const p = ph_(d.id); note_('Nouveau code', p); return codePh_(p); },
  suspendre(d) { const p = ph_(d.id); if (p.statut === 'attente') stop_('Validez d’abord la pharmacie.'); p.statut = p.statut === 'active' ? 'suspendue' : 'active'; ecris_('Pharmacies', p); note_(p.statut === 'active' ? 'Réactivation' : 'Suspension', p); },
  prolonger(d) { const p = ph_(d.id); p.abonnement_fin = new Date(Math.max(Date.now(), ms_(p.abonnement_fin)) + Math.round(n_(d.mois, 1, 12, 1)) * 30 * JOUR); ecris_('Pharmacies', p); },
  supprimer(d) { const p = ph_(d.id); lis_('Documents').filter(x => x.pharmacie === p.id).forEach(x => { try { DriveApp.getFileById(x.fichier).setTrashed(true); } catch (e) { console.error(e); } }); note_('Suppression', p, t_(d.motif, 200)); ['Stock', 'Documents', 'Demandes', 'Signalements', 'Paiements'].forEach(n => efface_(n, lis_(n).filter(x => x.pharmacie === p.id))); efface_('Pharmacies', [p]); },
  paiement(d) { const x = lis_('Paiements').find(q => q.id === String(d.id) && q.statut === 'attente') || stop_('Paiement introuvable.'); if (d.oui) ADMIN.prolonger({ id: x.pharmacie, mois: x.mois }); x.statut = d.oui ? 'confirme' : 'refuse'; ecris_('Paiements', x); },
  produits(d) {
    const vus = {}; lis_('Produits').forEach(p => vus[plat_(p.nom)] = 1); const L = [];
    (Array.isArray(d.L) ? d.L : []).slice(0, 3000).forEach(r => { const n = t_(r.n, 140), k = plat_(n); if (n.length < 2 || vus[k]) return; vus[k] = 1; L.push({ id: id_(), nom: n, marques: t_(r.a, 160), ordonnance: r.rx ? 1 : 0 }); });
    ajoute_('Produits', L); catalogueChange_(); return { nb: L.length };
  },
  modifProduit(d) { const p = lis_('Produits').find(x => x.id === String(d.id)) || stop_('Produit introuvable.'); const n = t_(d.n, 140); if (n.length < 2) stop_('Nom trop court.'); Object.assign(p, { nom: n, marques: t_(d.a2, 160), ordonnance: d.rx ? 1 : 0 }); ecris_('Produits', p); catalogueChange_(); },
  supprProduit(d) { efface_('Produits', lis_('Produits').filter(x => x.id === String(d.id))); catalogueChange_(); },
  signalement(d) { const s = lis_('Signalements').find(x => x.id === String(d.id)); if (!s) return; if (d.rupture) majStock_(s.pharmacie, st => { if (st[s.produit]) st[s.produit] = [0, Date.now()]; }); efface_('Signalements', [s]); },
  classerBesoin(d) { efface_('Besoins', lis_('Besoins').filter(b => b.id === String(d.id))); },
  reglages(d) {
    const o = { tarif: n_(d.tarif, 0, 1e9, 0), paiement: t_(d.paiement, 300), essai: Math.round(n_(d.essai, 1, 365, 90)), fraicheur: Math.round(n_(d.fraicheur, 1, 720, 72)), delai: Math.round(n_(d.delai, 1, 1440, 15)), annonce: t_(d.annonce, 240), email: mel_(d.email), pieces: t_(d.pieces, 900) || DEFAUTS.pieces }, R = lis_('Reglages');
    if (!o.pieces.split('|').some(x => /\*\s*$/.test(x))) stop_('Gardez au moins une pièce obligatoire (terminée par une étoile).');
    Object.keys(o).forEach(k => { const r = R.find(x => x.cle === k); if (r) { r.valeur = o[k]; ecris_('Reglages', r); } else ecris_('Reglages', { cle: k, valeur: o[k] }); });
  }
};
