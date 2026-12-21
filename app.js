'use strict';
// Pointage Empyreum – administration mobile (PWA).
// Connexion Microsoft 365 (MSAL), lecture et ecriture directes dans SharePoint via Microsoft Graph.
// Tout texte venant des fichiers passe par textContent.

const CFG = window.POINTAGE_CONFIG || {};
const SCOPES = ['User.Read', 'Sites.ReadWrite.All'];
const GRAPH = 'https://graph.microsoft.com/v1.0';
const COLLAB = 'Collaborateurs';
const RE_ID = /^[a-z0-9][a-z0-9._-]{1,40}$/;
const BORNE = 'Borne';  // Borne/<jour>/<id>.csv (pointages au badge), Borne/badges.csv, Borne/Pins/<id>.json
const CORR = 'Corrections';  // Corrections/<jour>/<id>.csv : saisies de la direction, jamais dans le dossier du collaborateur
const LIBELLES = { ENTREE: 'Entrée', PAUSE_DEBUT: 'Début de pause', PAUSE_FIN: 'Fin de pause', SORTIE: 'Sortie', AUTO_SORTIE: 'Auto-Sortie', INACTIF_DEBUT: "Début d'inactivité", INACTIF_FIN: "Fin d'inactivité", FIN_SESSION: 'Fin de session' };
const ORDRE = { ENTREE: 1, PAUSE_FIN: 2, INACTIF_FIN: 3, INACTIF_DEBUT: 4, PAUSE_DEBUT: 5, FIN_SESSION: 6, SORTIE: 7, AUTO_SORTIE: 8 };

const $ = (id) => document.getElementById(id);
let pca = null, compte = null, racine = null;
let employes = [], etagEmployes = null, collaborateurs = [];
let vue = 'journee';

function el(tag, attrs = {}, ...enfants) {
  const e = document.createElement(tag);
  for (const [k, v] of Object.entries(attrs)) {
    if (k === 'class') e.className = v;
    else if (k === 'text') e.textContent = v;
    else if (k.startsWith('on')) e.addEventListener(k.slice(2), v);
    else e.setAttribute(k, v);
  }
  for (const c of enfants) if (c != null) e.append(c);
  return e;
}

function toast(texte, erreur = false) {
  const t = $('toast');
  t.textContent = texte;
  t.classList.toggle('erreur-toast', erreur);
  t.hidden = false;
  clearTimeout(toast.minuteur);
  toast.minuteur = setTimeout(() => { t.hidden = true; }, erreur ? 6000 : 3500);
}

function horloge() {
  const d = new Date();
  $('horloge').textContent = d.toLocaleTimeString('fr-FR', { hour: '2-digit', minute: '2-digit' });
  $('date').textContent = d.toLocaleDateString('fr-FR', { weekday: 'long', day: 'numeric', month: 'long', year: 'numeric' });
}

// ===================================================================== connexion Microsoft 365
function adresseRetour() { return location.origin + location.pathname.replace(/index\.html$/, ''); }

async function initialiserMsal() {
  pca = new msal.PublicClientApplication({
    auth: { clientId: CFG.clientId, authority: 'https://login.microsoftonline.com/' + CFG.tenant, redirectUri: adresseRetour() },
    cache: { cacheLocation: 'localStorage' }
  });
  await pca.initialize();
  const r = await pca.handleRedirectPromise();
  if (r && r.account) pca.setActiveAccount(r.account);
  compte = pca.getActiveAccount() || pca.getAllAccounts()[0] || null;
  if (compte) pca.setActiveAccount(compte);
}

async function jeton() {
  try {
    return (await pca.acquireTokenSilent({ scopes: SCOPES, account: compte })).accessToken;
  } catch (e) {
    if (e instanceof msal.InteractionRequiredAuthError || /interaction_required|login_required|consent_required/.test(e.errorCode || '')) {
      await pca.acquireTokenRedirect({ scopes: SCOPES, account: compte });
      return new Promise(() => {}); // la page part vers Microsoft
    }
    throw e;
  }
}

function afficherConnexion(message = '') {
  for (const v of ['vue-collaborateurs', 'vue-journee']) $(v).hidden = true;
  $('onglets').hidden = true; $('pied').hidden = true;
  $('vue-connexion').hidden = false;
  $('connexion-erreur').textContent = message;
}

$('btn-connexion').addEventListener('click', () => {
  pca.loginRedirect({ scopes: SCOPES, prompt: 'select_account' }).catch((e) => { $('connexion-erreur').textContent = e.message; });
});
$('btn-deconnexion').addEventListener('click', async () => {
  if (!await confirmer('Se déconnecter', 'Vous devrez vous reconnecter avec votre compte Microsoft 365.', 'Se déconnecter')) return;
  localStorage.removeItem('pointage-racine');
  pca.logoutRedirect({ account: compte, postLogoutRedirectUri: adresseRetour() });
});

// ===================================================================== Microsoft Graph
class ErreurGraph extends Error { constructor(code, message) { super(message); this.code = code; } }

async function graph(chemin, { methode = 'GET', corps, type, entetes = {} } = {}) {
  const url = chemin.startsWith('https://') ? chemin : GRAPH + chemin;
  for (let essai = 0; ; essai++) {
    const h = { Authorization: 'Bearer ' + await jeton(), ...entetes };
    let body;
    if (corps !== undefined) {
      if (typeof corps === 'string' || corps instanceof ArrayBuffer || corps instanceof Blob || corps instanceof Uint8Array) {
        body = corps; h['Content-Type'] = type || 'application/octet-stream';
      } else { body = JSON.stringify(corps); h['Content-Type'] = 'application/json'; }
    }
    let r;
    try { r = await fetch(url, { method: methode, headers: h, body }); }
    catch (e) { if (essai < 2) { await attendre(1500 * (essai + 1)); continue; } throw new ErreurGraph(0, 'Pas de connexion Internet.'); }
    if ((r.status === 429 || r.status === 503 || r.status === 504) && essai < 3) {
      await attendre(1000 * (parseInt(r.headers.get('Retry-After'), 10) || 2 * (essai + 1))); continue;
    }
    const texte = r.status === 204 ? '' : await r.text();
    let data = null;
    try { data = texte ? JSON.parse(texte) : null; } catch { data = texte; }
    if (!r.ok) throw new ErreurGraph(r.status, (data && data.error && data.error.message) || ('Erreur ' + r.status));
    return { data, entetes: r.headers };
  }
}
const attendre = (ms) => new Promise((ok) => setTimeout(ok, ms));
const enc = (rel) => rel.split('/').map(encodeURIComponent).join('/');
const item = (rel) => `/drives/${racine.driveId}/items/${racine.itemId}` + (rel ? `:/${enc(rel)}:` : '');

async function trouverRacine() {
  const memo = JSON.parse(localStorage.getItem('pointage-racine') || 'null');
  if (memo && memo.cle === CFG.hote + CFG.site + CFG.dossier) { racine = memo; return; }
  const site = (await graph(`/sites/${CFG.hote}:${CFG.site}`)).data;
  const drive = (await graph(`/sites/${site.id}/drive`)).data;
  const it = (await graph(`/drives/${drive.id}/root:/${enc(CFG.dossier)}`)).data;
  racine = { cle: CFG.hote + CFG.site + CFG.dossier, driveId: drive.id, itemId: it.id, webUrl: it.webUrl };
  localStorage.setItem('pointage-racine', JSON.stringify(racine));
}

// Plusieurs listes de dossiers en une requete ($batch, 20 max). Renvoie {rel: [elements] | null}
async function listerDossiers(rels) {
  const res = {};
  for (let i = 0; i < rels.length; i += 20) {
    const lot = rels.slice(i, i + 20);
    const requests = lot.map((rel, n) => ({ id: String(n), method: 'GET', url: item(rel) + '/children?$top=999' }));
    const { data } = await graph('/$batch', { methode: 'POST', corps: { requests } });
    for (const rep of data.responses) {
      const rel = lot[Number(rep.id)];
      if (rep.status === 200) res[rel] = rep.body.value || [];
      else if (rep.status === 404) res[rel] = null;
      else if (rep.status === 429) { res[rel] = await listerUn(rel); }
      else throw new ErreurGraph(rep.status, (rep.body && rep.body.error && rep.body.error.message) || ('Erreur ' + rep.status));
    }
  }
  return res;
}
async function listerUn(rel) {
  try { return (await graph(item(rel) + '/children?$top=999')).data.value || []; }
  catch (e) { if (e.code === 404) return null; throw e; }
}

async function telecharger(it, binaire = false) {
  const url = it['@microsoft.graph.downloadUrl'];
  const r = url ? await fetch(url) : await fetch(GRAPH + `/drives/${racine.driveId}/items/${it.id}/content`, { headers: { Authorization: 'Bearer ' + await jeton() } });
  if (!r.ok) throw new ErreurGraph(r.status, 'Téléchargement impossible : ' + it.name);
  if (binaire) return r.arrayBuffer();
  return (await r.text()).replace(/^\uFEFF/, '');
}

async function lireFichier(rel) {
  try {
    const it = (await graph(item(rel))).data;
    return { texte: await telecharger(it), etag: it.eTag };
  } catch (e) { if (e.code === 404) return null; throw e; }
}

async function creerDossiers(rel) {
  let parent = '';
  for (const nom of rel.split('/').filter(Boolean)) {
    try {
      await graph((parent ? item(parent) : item('')) + '/children', { methode: 'POST', corps: { name: nom, folder: {}, '@microsoft.graph.conflictBehavior': 'fail' } });
    } catch (e) { if (e.code !== 409) throw e; }
    parent = parent ? parent + '/' + nom : nom;
  }
}

async function envoyer(rel, contenu, entetes = {}) {
  const url = item(rel) + '/content';
  try { return (await graph(url, { methode: 'PUT', corps: contenu, type: 'application/octet-stream', entetes })).data; }
  catch (e) {
    if ((e.code !== 404 && e.code !== 409) || !rel.includes('/')) throw e;
    await creerDossiers(rel.slice(0, rel.lastIndexOf('/')));
    return (await graph(url, { methode: 'PUT', corps: contenu, type: 'application/octet-stream', entetes })).data;
  }
}

// ===================================================================== liste des collaborateurs (Employes.csv)
function lireEmployes(texte) {
  const lignes = (texte || '').replace(/^\uFEFF/, '').split(/\r?\n/).filter((l) => l.trim());
  if (!lignes.length) return [];
  const tetes = lignes[0].split(';').map((t) => t.trim());
  return lignes.slice(1).map((l) => {
    const p = l.split(';'); const e = {};
    tetes.forEach((t, i) => { e[t] = (p[i] || '').trim(); });
    return e;
  }).filter((e) => (e.Identifiant || '').trim());
}
function texteEmployes(liste) {
  const propre = (v) => String(v || '').replace(/[;\r\n]/g, ' ');
  const cols = ['Identifiant', 'Nom', 'Email', 'Actif', 'Badge'];
  return '\uFEFF' + [cols.join(';'), ...liste.map((e) => cols.map((k) => propre(e[k])).join(';'))].join('\r\n') + '\r\n';
}
const estActif = (e) => !/^(non|no|nein|0|false)$/i.test((e.Actif || '').trim());
const ident = (e) => (e.Identifiant || '').trim().toLowerCase();

async function chargerEmployes() {
  const f = await lireFichier('Employes.csv');
  employes = f ? lireEmployes(f.texte) : [];
  etagEmployes = f ? f.etag : null;
  employes.sort((a, b) => (a.Nom || '').localeCompare(b.Nom || '', 'fr'));
  return !!f;
}

// Modifie la liste et l'enregistre ; si quelqu'un d'autre l'a changee entre-temps, on recharge et on recommence une fois.
// La borne ne voit que Borne/ : on y publie la correspondance badge -> collaborateur (actifs seulement)
async function ecrireBadges() {
  const lignes = employes.filter((e) => estActif(e) && (e.Badge || '').trim())
    .map((e) => [ident(e), (e.Nom || '').replace(/[;\r\n]/g, ' '), e.Badge.trim()].join(';'));
  await envoyer(`${BORNE}/badges.csv`, '\uFEFF' + ['Identifiant;Nom;Badge', ...lignes].join('\r\n') + '\r\n');
}
const normBadge = (b) => (String(b || '').replace(/[^0-9A-Za-z]/g, '').toUpperCase().replace(/^0+/, '') || '');

async function modifierEmployes(changement) {
  for (let essai = 0; essai < 2; essai++) {
    await chargerEmployes();
    changement(employes);
    try {
      const it = await envoyer('Employes.csv', texteEmployes(employes), etagEmployes ? { 'If-Match': etagEmployes } : {});
      etagEmployes = it && it.eTag;
      await ecrireBadges();
      return;
    } catch (e) { if (e.code !== 412 || essai) throw e; }
  }
}

// ===================================================================== calcul d'une journee (meme logique que le serveur)
function lireEvenements(texte, source) {
  const res = [];
  for (let l of (texte || '').split(/\r?\n/)) {
    l = l.trim(); if (!l) continue;
    const p = l.split(';'); if (p.length < 2) continue;
    const t = new Date(p[0].trim()); if (isNaN(t)) continue;
    res.push({ heure: t, type: p[1].trim().toUpperCase(), poste: p[2] || '', note: p.slice(3).join(';'), source, ligne: l });
  }
  return res;
}
function fusionner(...listes) {
  const vus = new Set(), tous = [];
  for (const liste of listes) for (const e of liste || []) { if (vus.has(e.ligne)) continue; vus.add(e.ligne); tous.push(e); }
  tous.sort((a, b) => (a.heure - b.heure) || ((ORDRE[a.type] || 9) - (ORDRE[b.type] || 9)));
  return tous;
}

// ANNULE (note "horodatage|TYPE|motif") retire l'evenement vise ; meme logique que le serveur
function appliquerCorrections(ev) {
  const cles = new Set();
  for (const e of ev) if (e.type === 'ANNULE') { const p = e.note.split('|'); const t = new Date((p[0] || '').trim()); if (!isNaN(t)) cles.add(t.getTime() + '|' + (p[1] || '').trim().toUpperCase()); }
  return ev.filter((e) => e.type !== 'ANNULE' && !cles.has(e.heure.getTime() + '|' + e.type));
}
function textesCorrections(evBruts) {
  return evBruts.filter((e) => e.source === 'correction').map((e) => {
    if (e.type !== 'ANNULE') return `Correction : ${LIBELLES[e.type] || e.type} à ${fmtHeure(e.heure)} (${e.note})`;
    const p = e.note.split('|');
    return `Correction : ${LIBELLES[(p[1] || '').trim()] || p[1]} de ${fmtHeure(new Date(p[0]))} annulée (${p.slice(2).join('|').trim()})`;
  });
}

function resumeJour(evenements, fin) {
  let etat = 'ABSENT', etatDepuis = null, dPres = null, dPause = null, dInact = null;
  let entree = null, sortie = null, sortieAuto = false, presence = 0, pause = 0, inact = 0;
  const pPause = [], pInact = []; let finsAttente = [], finsSans = [];
  const fermerInact = (t) => { if (dInact !== null) { if (t > dInact) { inact += t - dInact; pInact.push([dInact, t]); } dInact = null; } };
  for (const e of evenements) {
    const t = e.heure.getTime(), ty = e.type;
    if (ty === 'ENTREE') {
      if (etat === 'ABSENT') { etat = 'PRESENT'; etatDepuis = t; dPres = t; entree = entree ?? t; sortie = null; sortieAuto = false; }
    } else if (ty === 'PAUSE_DEBUT') {
      if (etat === 'PRESENT') { fermerInact(t); etat = 'PAUSE'; etatDepuis = t; dPause = t; }
    } else if (ty === 'PAUSE_FIN') {
      if (etat === 'PAUSE') { pause += t - dPause; pPause.push([dPause, t]); dPause = null; etat = 'PRESENT'; etatDepuis = t; }
    } else if (ty === 'INACTIF_DEBUT') {
      if (etat === 'PRESENT' && dInact === null) dInact = etatDepuis !== null ? Math.max(t, etatDepuis) : t;
    } else if (ty === 'INACTIF_FIN') {
      fermerInact(t);
    } else if (ty === 'FIN_SESSION') {
      if (etat !== 'ABSENT') finsAttente.push(t);
    } else if (ty === 'SORTIE' || ty === 'AUTO_SORTIE') {
      if (etat !== 'ABSENT') {
        if (dPause !== null) { pause += t - dPause; pPause.push([dPause, t]); dPause = null; }
        fermerInact(t);
        presence += t - dPres; dPres = null;
        etat = 'ABSENT'; etatDepuis = t; sortie = t; sortieAuto = ty === 'AUTO_SORTIE';
        if (sortieAuto) finsSans = finsSans.concat(finsAttente);
        finsAttente = [];
      }
    }
  }
  let inactEnCours = false, pausesOuvertes = 0;
  if (etat !== 'ABSENT' && fin > dPres) {
    presence += fin - dPres;
    if (dPause !== null) { pausesOuvertes = 1; if (fin > dPause) pause += fin - dPause; }
    if (dInact !== null) { inactEnCours = true; if (fin > dInact) inact += fin - dInact; }
    finsSans = finsSans.concat(finsAttente);
  }
  const net = Math.max(presence - pause, 0), actif = Math.max(net - inact, 0);
  return { etat, etatDepuis, entree, sortie, sortieAuto, presence, pause, nbPauses: pPause.length + pausesOuvertes,
    inactivite: inact, nbInactivites: pInact.length + (inactEnCours ? 1 : 0), net, actif,
    periodesPause: pPause, periodesInactivite: pInact, finsSansSortie: finsSans, nbEvenements: evenements.length };
}

const fmtDuree = (ms) => { const m = Math.max(Math.floor(ms / 60000), 0); return Math.floor(m / 60) + ':' + String(m % 60).padStart(2, '0'); };
const fmtHeure = (t) => t === null || t === undefined ? '-' : new Date(t).toLocaleTimeString('fr-FR', { hour: '2-digit', minute: '2-digit' });
function jourIso(d = new Date()) { return new Date(d.getTime() - d.getTimezoneOffset() * 60000).toISOString().slice(0, 10); }
function finDeJournee(jour) { return jour === jourIso() ? Date.now() : new Date(jour + 'T23:59:59').getTime(); }

function resume(ev, jour) {
  const r = resumeJour(ev, finDeJournee(jour));
  let statut = '-';
  if (r.nbEvenements) {
    if (r.etat === 'PRESENT') statut = 'Présent depuis ' + fmtHeure(r.etatDepuis);
    else if (r.etat === 'PAUSE') statut = 'En pause depuis ' + fmtHeure(r.etatDepuis);
    else statut = 'Sorti à ' + fmtHeure(r.sortie) + (r.sortieAuto ? ' (Auto-Sortie)' : '');
  }
  const rem = r.sortieAuto ? ['Auto-Sortie'] : [];
  for (const f of r.finsSansSortie) rem.push('Session fermée sans sortie à ' + fmtHeure(f));
  for (const e of ev) if (e.type === 'ENTREE' && e.note.includes('autre poste')) rem.push('Entrée depuis un autre poste à ' + fmtHeure(e.heure));
  const per = (l) => l.map(([a, b]) => fmtHeure(a) + '–' + fmtHeure(b));
  return { etat: r.etat, statut, pointe: r.nbEvenements > 0, entree: fmtHeure(r.entree), sortie: fmtHeure(r.sortie), sortieAuto: r.sortieAuto,
    pauses: fmtDuree(r.pause), nbPauses: r.nbPauses, inactivite: fmtDuree(r.inactivite), nbInactivites: r.nbInactivites,
    net: fmtDuree(r.net), actif: fmtDuree(r.actif), periodesPause: per(r.periodesPause), periodesInactivite: per(r.periodesInactivite), remarques: rem };
}

function statutPin(info) {
  if (info === undefined) return { code: 'a_definir', texte: 'À définir (1re Entrée)' };
  if (info === null) return { code: 'erreur', texte: 'Illisible' };
  if (!info.Hachage) return { code: 'reinitialise', texte: 'Réinitialisé' };
  const t = new Date(String(info.ChangerApres || ''));
  if (isNaN(t)) return { code: 'ok', texte: 'Défini' };
  if (Date.now() >= t) return { code: 'a_changer', texte: 'À changer (prochaine Entrée)' };
  return { code: 'ok', texte: 'Défini · changement le ' + t.toLocaleDateString('fr-FR', { day: '2-digit', month: '2-digit', year: 'numeric' }) };
}

// Lit pour chaque identifiant les fichiers du jour (et le PIN si demande)
async function lireJournees(ids, jour, avecPin) {
  const rels = [];
  const aujourdhui = jour === jourIso();
  for (const i of ids) { rels.push(`${COLLAB}/${i}/${jour}`); if (avecPin) rels.push(`${COLLAB}/${i}/Pins`); if (aujourdhui) rels.push(`${COLLAB}/${i}`); }
  rels.push(`${CORR}/${jour}`, `${BORNE}/${jour}`);
  if (avecPin) rels.push(`${BORNE}/Pins`);
  if (aujourdhui) rels.push(BORNE);
  const listes = await listerDossiers(rels);
  const res = {};
  await Promise.all(ids.map(async (i) => {
    const jourListe = listes[`${COLLAB}/${i}/${jour}`] || [];
    const lire = async (nom) => { const it = jourListe.find((x) => x.name === nom && x.file); return it ? telecharger(it) : ''; };
    const itCorr = (listes[`${CORR}/${jour}`] || []).find((x) => x.name === i + '.csv' && x.file);
    const borneListe = listes[`${BORNE}/${jour}`] || [];
    const itBorne = borneListe.find((x) => x.name === i + '.csv' && x.file);
    const [c, s, k, b] = await Promise.all([lire(i + '.csv'), lire(i + '.serveur.csv'), itCorr ? telecharger(itCorr) : '', itBorne ? telecharger(itBorne) : '']);
    const evBruts = fusionner(lireEvenements(c, 'client'), lireEvenements(s, 'serveur'), lireEvenements(k, 'correction'), lireEvenements(b, 'borne'));
    const ev = appliquerCorrections(evBruts);
    let pin;
    if (avecPin) {
      const it = (listes[`${BORNE}/Pins`] || []).find((x) => x.name === i + '.json' && x.file)
        || (listes[`${COLLAB}/${i}/Pins`] || []).find((x) => x.name === i + '.json' && x.file);
      if (it) { try { pin = JSON.parse(await telecharger(it)); } catch { pin = null; } }
    }
    const recu = [...jourListe, ...(itBorne ? [itBorne] : [])].filter((x) => x.file && x.lastModifiedDateTime).map((x) => new Date(x.lastModifiedDateTime)).sort((a, b) => b - a)[0];
    // Signe de vie du PC (vie.json, reecrit toutes les 30 min par le client via OneDrive)
    let vie = null;
    const itVie = aujourdhui ? (listes[`${COLLAB}/${i}`] || []).find((x) => x.name === 'vie.json' && x.file) : null;
    if (itVie) {
      vie = { arrive: new Date(itVie.lastModifiedDateTime) };
      try { Object.assign(vie, JSON.parse(await telecharger(itVie))); } catch { /* contenu facultatif */ }
    }
    const j = resume(ev, jour);
    j.remarques.push(...textesCorrections(evBruts));
    res[i] = { jour: j, evBruts, pin: avecPin ? statutPin(pin) : null, recu: recu || null, vie,
      nbClient: lireEvenements(c, 'client').length };
  }));
  // Signe de vie de la borne (Borne/vie.json, toutes les 30 min)
  const itVieB = aujourdhui ? (listes[BORNE] || []).find((x) => x.name === 'vie.json' && x.file) : null;
  res.__borne = itVieB ? new Date(itVieB.lastModifiedDateTime) : null;
  return res;
}

// ===================================================================== demarrage / onglets
async function demarrer() {
  $('vue-connexion').hidden = true;
  $('onglets').hidden = false; $('pied').hidden = false;
  $('compte').textContent = compte.username || compte.name || '';
  try { await trouverRacine(); }
  catch (e) {
    localStorage.removeItem('pointage-racine');
    afficherConnexion(e.code === 403 || e.code === 404
      ? "Ce compte n'a pas accès au dossier Pointage dans SharePoint."
      : 'SharePoint injoignable : ' + e.message);
    return;
  }
  montrerVue(vue);
}

function montrerVue(v) {
  vue = v;
  document.querySelectorAll('.onglet').forEach((b) => b.classList.toggle('actif', b.dataset.vue === v));
  $('vue-collaborateurs').hidden = v !== 'collaborateurs';
  $('vue-journee').hidden = v !== 'journee';
  return v === 'collaborateurs' ? chargerCollaborateurs() : chargerJournee();
}
document.querySelectorAll('.onglet').forEach((b) => b.addEventListener('click', () => montrerVue(b.dataset.vue)));
$('btn-actualiser').addEventListener('click', () => montrerVue(vue));

async function occupe(zone, travail) {
  $(zone).classList.add('chargement');
  try { return await travail(); } finally { $(zone).classList.remove('chargement'); }
}

// ===================================================================== collaborateurs
function pastilleJour(j) {
  if (!j || !j.pointe) return el('span', { class: 'discret', text: '–' });
  return el('span', { class: 'pastille ' + (j.etat === 'ABSENT' ? 'SORTI' : j.etat), text: j.statut });
}

async function lireEtatServeur() {
  const av = [];
  try {
    const f = await lireFichier('Etat-Serveur.json');
    if (f) {
      const e = JSON.parse(f.texte);
      for (const t of e.Avertissements || []) av.push(String(t));
      const vu = new Date(e.Vu);
      if (!isNaN(vu) && Date.now() - vu > 36 * 3600 * 1000) {
        av.push('Le serveur ne s\'est plus manifesté depuis le ' + vu.toLocaleString('fr-FR', { dateStyle: 'short', timeStyle: 'short' }) + ' : rapports et Auto-Sortie ne sont peut-être plus faits.');
      }
      if (e.DernierRapport) $('pied-texte').textContent = 'Dernier rapport : ' + new Date(e.DernierRapport + 'T12:00:00').toLocaleDateString('fr-FR');
    }
  } catch { /* information facultative */ }
  return av;
}

async function chargerCollaborateurs() {
  await occupe('vue-collaborateurs', async () => {
    try {
      const [existe, av] = await Promise.all([chargerEmployes(), lireEtatServeur()]);
      if (!existe) av.unshift('La liste des collaborateurs n\'est pas encore dans SharePoint. Mettez le serveur à jour (Update-Serveur.cmd) : il l\'y dépose à sa prochaine synchronisation.');
      const jour = jourIso();
      const ids = employes.map(ident);
      const donnees = ids.length ? await lireJournees(ids, jour, true) : {};
      collaborateurs = employes.map((e) => ({ identifiant: ident(e), nom: e.Nom || '', email: e.Email || '', badge: e.Badge || '', actif: estActif(e),
        pin: donnees[ident(e)].pin, jour: donnees[ident(e)].jour }));
      afficherCollaborateurs();
      const zone = $('avertissements');
      zone.replaceChildren(...av.map((t) => el('p', { text: t })));
      zone.hidden = !av.length;
    } catch (e) { toast(e.message, true); }
  });
}

function afficherCollaborateurs() {
  const filtre = $('recherche').value.trim().toLowerCase();
  const tb = $('liste-collab');
  tb.replaceChildren();
  for (const c of collaborateurs.filter((c) => !filtre || (c.nom + ' ' + c.identifiant).toLowerCase().includes(filtre))) {
    const actions = el('div', { class: 'actions' },
      el('button', { class: 'btn gris', text: 'Modifier', onclick: () => ouvrirFiche(c) }),
      el('button', { class: 'btn orange', text: 'Réinitialiser PIN', onclick: () => reinitialiserPin(c) }),
      el('button', { class: 'btn ' + (c.actif ? 'sombre' : 'vert'), text: c.actif ? 'Désactiver' : 'Réactiver', onclick: () => basculerActif(c) }),
      c.actif ? null : el('button', { class: 'btn rouge', text: 'Supprimer', onclick: () => supprimer(c) }));
    tb.append(el('tr', { class: c.actif ? '' : 'inactif' },
      el('td', {}, el('div', { class: 'nom', text: c.nom }), el('div', { class: 'id', text: c.identifiant + (c.badge ? ' · badge ' + c.badge : ' · sans badge') + (c.actif ? '' : ' · désactivé') })),
      el('td', { 'data-label': "Aujourd'hui" }, pastilleJour(c.jour)),
      el('td', { 'data-label': 'Code PIN' }, el('span', { class: 'pastille ' + c.pin.code, text: c.pin.texte })),
      el('td', { class: 'cellule-actions' }, actions)));
  }
  $('vide-collab').hidden = collaborateurs.length > 0;
  const actifs = collaborateurs.filter((c) => c.actif);
  const presents = actifs.filter((c) => c.jour.etat !== 'ABSENT').length;
  $('resume-collab').textContent = `${actifs.length} actif(s) · ${presents} présent(s) en ce moment`;
}
$('recherche').addEventListener('input', afficherCollaborateurs);

// Fiche
let ficheNouveau = true, idManuel = false;
function versIdentifiant(nom) {
  return nom.normalize('NFD').replace(/[\u0300-\u036f]/g, '').trim().toLowerCase().replace(/\s+/g, '.').replace(/[^a-z0-9._-]/g, '');
}
function ouvrirFiche(c) {
  ficheNouveau = !c; idManuel = !!c;
  $('fiche-titre').textContent = c ? 'Modifier le collaborateur' : 'Nouveau collaborateur';
  $('f-nom').value = c ? c.nom : '';
  $('f-id').value = c ? c.identifiant : '';
  $('f-id').readOnly = !!c;
  $('f-email').value = c ? c.email : '';
  $('f-badge').value = c ? c.badge : '';
  $('f-actif').checked = c ? c.actif : true;
  $('fiche-erreur').textContent = '';
  $('dlg-fiche').showModal();
}
$('f-nom').addEventListener('input', () => { if (ficheNouveau && !idManuel) $('f-id').value = versIdentifiant($('f-nom').value); });
$('f-id').addEventListener('input', () => { idManuel = true; });
$('btn-ajouter').addEventListener('click', () => ouvrirFiche(null));
$('form-fiche').addEventListener('submit', async (ev) => {
  if (ev.submitter && ev.submitter.value !== 'ok') return;
  ev.preventDefault();
  const nom = $('f-nom').value.trim(), i = $('f-id').value.trim().toLowerCase(), email = $('f-email').value.trim(), actif = $('f-actif').checked;
  const badge = $('f-badge').value.replace(/\s/g, '');
  const bouton = ev.submitter; if (bouton) bouton.disabled = true;
  try {
    if (!nom) throw new Error('Indiquez le nom.');
    if (!RE_ID.test(i)) throw new Error('Identifiant : lettres minuscules, chiffres, point, tiret.');
    await modifierEmployes((liste) => {
      const ex = liste.find((e) => ident(e) === i);
      const double = badge && liste.find((e) => ident(e) !== i && normBadge(e.Badge) === normBadge(badge));
      if (double) throw new Error(`Ce badge est déjà attribué à ${double.Nom || ident(double)}.`);
      if (ficheNouveau) {
        if (ex) throw new Error('Cet identifiant existe déjà.');
        liste.push({ Identifiant: i, Nom: nom, Email: email, Actif: actif ? 'oui' : 'non', Badge: badge });
      } else {
        if (!ex) throw new Error('Collaborateur introuvable (supprimé entre-temps ?).');
        Object.assign(ex, { Nom: nom, Email: email, Actif: actif ? 'oui' : 'non', Badge: badge });
      }
    });
    $('dlg-fiche').close();
    toast(ficheNouveau ? `${nom} est ajouté(e).` : 'Modifications enregistrées.');
    await chargerCollaborateurs();
  } catch (e) { $('fiche-erreur').textContent = e.message; }
  finally { if (bouton) bouton.disabled = false; }
});

function confirmer(titre, texte, bouton = 'Confirmer') {
  return new Promise((ok) => {
    const d = $('dlg-confirmer');
    $('conf-titre').textContent = titre; $('conf-texte').textContent = texte; $('conf-oui').textContent = bouton;
    d.returnValue = '';
    d.addEventListener('close', () => ok(d.returnValue === 'oui'), { once: true });
    d.showModal();
  });
}

async function reinitialiserPin(c) {
  if (!await confirmer('Réinitialiser le code PIN', `${c.nom} choisira un nouveau code PIN au prochain passage à la borne.`, 'Réinitialiser')) return;
  try {
    const info = { Identifiant: c.identifiant, Reinitialise: true, DefiniLe: horodatage(new Date()) };
    await envoyer(`${BORNE}/Pins/${c.identifiant}.json`, JSON.stringify(info, null, 2));
    toast('Code PIN réinitialisé.');
    chargerCollaborateurs();
  } catch (e) { toast(e.message, true); }
}

function horodatage(d) {
  const o = -d.getTimezoneOffset(), s = o >= 0 ? '+' : '-', a = Math.abs(o);
  const p = (n) => String(n).padStart(2, '0');
  return `${d.getFullYear()}-${p(d.getMonth() + 1)}-${p(d.getDate())}T${p(d.getHours())}:${p(d.getMinutes())}:${p(d.getSeconds())}${s}${p(Math.floor(a / 60))}:${p(a % 60)}`;
}

async function basculerActif(c) {
  if (c.actif && !await confirmer('Désactiver', `${c.nom} n'apparaîtra plus dans le rapport. L'historique est conservé.`, 'Désactiver')) return;
  try {
    await modifierEmployes((liste) => { const e = liste.find((x) => ident(x) === c.identifiant); if (e) e.Actif = c.actif ? 'non' : 'oui'; });
    chargerCollaborateurs();
  } catch (e) { toast(e.message, true); }
}

// Retire de la liste un collaborateur desactive. Son dossier et ses pointages restent dans SharePoint.
async function supprimer(c) {
  if (!await confirmer('Supprimer', `${c.nom} disparaît de la liste. Ses pointages passés et son dossier restent dans SharePoint.`, 'Supprimer')) return;
  try {
    await modifierEmployes((liste) => { const i = liste.findIndex((x) => ident(x) === c.identifiant); if (i >= 0) liste.splice(i, 1); });
    toast(`${c.nom} est supprimé(e) de la liste.`);
    chargerCollaborateurs();
  } catch (e) { toast(e.message, true); }
}

// ===================================================================== installation PC
async function copierModele(i, nom) {
  const sous = await listerDossiers(['Modele/Client', 'Modele/Commun']);
  if (!sous['Modele/Client'] || !sous['Modele/Commun']) {
    throw new Error("Les fichiers d'installation ne sont pas encore dans SharePoint. Mettez le serveur à jour (Update-Serveur.cmd), puis réessayez.");
  }
  const cible = `${COLLAB}/${i}/Installation`;
  for (const [dossier, liste] of [['Client', sous['Modele/Client']], ['Commun', sous['Modele/Commun']]]) {
    for (const it of liste.filter((x) => x.file)) {
      if (it.name === 'Pointage-Client.config.json') {
        const c = JSON.parse(await telecharger(it));
        c.DataPath = 'SHAREPOINT'; c.Identifiant = i; c.NomAffiche = nom || i;
        await envoyer(`${cible}/Client/${it.name}`, JSON.stringify(c, null, 2));
      } else {
        await envoyer(`${cible}/${dossier}/${it.name}`, await telecharger(it, true));
      }
    }
  }
  await envoyer(`${cible}/Installer.cmd`, '@echo off\r\nrem Installation du pointage (double-clic)\r\n'
    + 'powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0Client\\Installer-Client.ps1"\r\npause\r\n');
}

async function creerPaquet(c) {
  if (!c.email || !c.email.includes('@')) { toast("Indiquez d'abord l'e-mail Microsoft 365 du collaborateur (Modifier).", true); return; }
  toast('Préparation du dossier de ' + c.nom + '…');
  await occupe('vue-collaborateurs', async () => {
    try {
      const rel = `${COLLAB}/${c.identifiant}`;
      await creerDossiers(rel);
      await envoyer(`${rel}/pointage-racine-${c.identifiant}.txt`, `Dossier de pointage de ${c.identifiant}. Ne pas supprimer ni deplacer.\r\n`);
      await copierModele(c.identifiant, c.nom);
      const dossier = (await graph(item(rel))).data;
      const corps = { recipients: [{ email: c.email }], roles: ['write'], requireSignIn: true, sendInvitation: true,
        message: 'Votre dossier de pointage. Cliquez sur « Ajouter un raccourci à Mes fichiers », puis lancez Installation\\Installer.cmd.' };
      const url = `/drives/${racine.driveId}/items/${dossier.id}/invite`;
      try { await graph(url, { methode: 'POST', corps }); }
      catch { corps.sendInvitation = false; delete corps.message; await graph(url, { methode: 'POST', corps }); }
      $('paquet-texte').textContent = `Le dossier personnel de ${c.nom} est prêt et partagé avec ${c.email} (lui seul le voit) :`;
      $('paquet-chemin').textContent = dossier.webUrl;
      $('paquet-etapes').replaceChildren(
        el('li', { text: 'Sur son PC, ouvrir ce lien avec son compte Microsoft 365.' }),
        el('li', { text: 'Cliquer « Ajouter un raccourci à Mes fichiers » (Verknüpfung zu „Meine Dateien“ hinzufügen).' }),
        el('li', { text: `Dans l'Explorateur : OneDrive > ${c.identifiant} > Installation > Installer.cmd (double-clic).` }),
        el('li', { text: 'Choisir le code PIN à la première Entrée.' }));
      $('btn-partager').hidden = !navigator.share;
      $('toast').hidden = true;
      $('dlg-paquet').showModal();
    } catch (e) { toast('SharePoint : ' + e.message, true); }
  });
}
// Borne de pointage : dossier Borne/ (partage avec le compte Microsoft 365 du PC de la borne) + installation
async function installerBorne() {
  const email = (prompt("E-mail Microsoft 365 du compte ouvert sur le PC de la borne (le dossier « Borne » est partagé avec lui) :", localStorage.getItem('pointage-borne-email') || '') || '').trim();
  if (!email) return;
  if (!email.includes('@')) { toast('E-mail invalide.', true); return; }
  localStorage.setItem('pointage-borne-email', email);
  await occupe('vue-collaborateurs', async () => {
    try {
      const sous = await listerDossiers(['Modele/Borne', 'Modele/Commun']);
      if (!sous['Modele/Borne'] || !sous['Modele/Commun']) throw new Error("Les fichiers de la borne ne sont pas encore dans SharePoint. Mettez le serveur à jour (Update-Serveur.cmd), puis réessayez.");
      await creerDossiers(`${BORNE}/Pins`);
      await envoyer(`${BORNE}/pointage-racine-borne.txt`, 'Dossier de la borne de pointage. Ne pas supprimer ni deplacer.\r\n');
      await chargerEmployes(); await ecrireBadges();
      for (const [dossier, liste] of [['Borne', sous['Modele/Borne']], ['Commun', sous['Modele/Commun']]]) {
        for (const it of liste.filter((x) => x.file)) await envoyer(`${BORNE}/Installation/${dossier}/${it.name}`, await telecharger(it, true));
      }
      await envoyer(`${BORNE}/Installation/Installer.cmd`, '@echo off\r\nrem Installation de la borne de pointage (double-clic)\r\n'
        + 'powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0Borne\\Installer-Borne.ps1"\r\npause\r\n');
      const dossier = (await graph(item(BORNE))).data;
      const corps = { recipients: [{ email }], roles: ['write'], requireSignIn: true, sendInvitation: false };
      if (email.toLowerCase() !== (compte && compte.username || '').toLowerCase()) await graph(`/drives/${racine.driveId}/items/${dossier.id}/invite`, { methode: 'POST', corps });
      $('paquet-texte').textContent = `Le dossier de la borne est prêt et partagé avec ${email} :`;
      $('paquet-chemin').textContent = dossier.webUrl;
      $('paquet-etapes').replaceChildren(
        el('li', { text: 'Sur le PC de la borne, ouvrir ce lien avec ce compte Microsoft 365.' }),
        el('li', { text: 'Cliquer « Ajouter un raccourci à Mes fichiers » (Verknüpfung zu „Meine Dateien“ hinzufügen).' }),
        el('li', { text: "Dans l'Explorateur : OneDrive > Borne > Installation > Installer.cmd (double-clic)." }),
        el('li', { text: 'Brancher le lecteur de badges USB et présenter un badge : son numéro s’affiche, à saisir dans la fiche du collaborateur.' }));
      $('btn-partager').hidden = !navigator.share;
      $('toast').hidden = true;
      $('dlg-paquet').showModal();
    } catch (e) { toast('SharePoint : ' + e.message, true); }
  });
}
$('btn-borne').addEventListener('click', installerBorne);
$('btn-copier').addEventListener('click', async () => {
  try { await navigator.clipboard.writeText($('paquet-chemin').textContent); toast('Lien copié.'); }
  catch { toast('Copie impossible, sélectionnez le texte.', true); }
});
$('btn-partager').addEventListener('click', () => {
  navigator.share({ title: 'Pointage – installation', text: 'Ton dossier de pointage : ouvre ce lien sur ton PC, puis « Ajouter un raccourci à Mes fichiers ».', url: $('paquet-chemin').textContent }).catch(() => {});
});

// ===================================================================== journee
$('choix-date').value = jourIso();
$('choix-date').addEventListener('change', chargerJournee);

const ORDRE_ETAT = { PRESENT: 0, PAUSE: 1, ABSENT: 2 };
function compteur(valeur, titre, cls) {
  return el('div', { class: 'compteur ' + cls }, el('span', { class: 'n', text: String(valeur) }), el('span', { class: 't', text: titre }));
}
function detail(titre, valeur, sous) {
  return el('div', { class: 'd' }, el('span', { class: 't', text: titre }), el('span', { class: 'v', text: valeur }), sous ? el('span', { class: 's', text: sous }) : null);
}

// ===================================================================== corrections (direction)
let corrCourant = null;
$('corr-ajouter').addEventListener('click', () => corrCourant && enregistrerCorrection(corrCourant.l, corrCourant.jour, $('corr-type').value));
function ouvrirCorrection(l, jour) {
  corrCourant = { l, jour };
  const d = $('dlg-corriger');
  $('corr-titre').textContent = `Corriger : ${l.nom}`;
  $('corr-date').textContent = new Date(jour + 'T12:00:00').toLocaleDateString('fr-FR', { weekday: 'long', day: 'numeric', month: 'long' });
  $('corr-erreur').textContent = '';
  $('corr-motif').value = '';
  $('corr-heure').value = '';
  const ev = appliquerCorrections(l.evBruts || []).filter((e) => LIBELLES[e.type]);
  const liste = $('corr-liste');
  liste.replaceChildren(...(ev.length ? ev.map((e) => el('li', {},
    el('span', { class: 'h', text: fmtHeure(e.heure) }),
    el('span', { class: 't', text: (LIBELLES[e.type] || e.type) + (e.source === 'correction' ? ' (correction)' : e.source === 'serveur' ? ' (serveur)' : '') }),
    el('button', { class: 'btn gris petit', type: 'button', text: 'Annuler', onclick: () => enregistrerCorrection(l, jour, 'ANNULE', e) }))) :
    [el('li', { class: 'discret', text: 'Aucun pointage ce jour.' })]));
  d.showModal();
}

async function enregistrerCorrection(l, jour, type, cible) {
  const motif = $('corr-motif').value.replace(/[;|\r\n]/g, ' ').trim();
  if (!motif) { $('corr-erreur').textContent = 'Indiquez un motif (il apparaît dans le rapport).'; $('corr-motif').focus(); return; }
  const qui = (compte && compte.username ? compte.username.split('@')[0] : 'direction');
  let ligne;
  if (type === 'ANNULE') {
    ligne = `${horodatage(new Date())};ANNULE;Correction;${horodatage(cible.heure)}|${cible.type}|${motif} · ${qui}`;
  } else {
    const h = $('corr-heure').value;
    if (!/^\d{2}:\d{2}$/.test(h)) { $('corr-erreur').textContent = "Indiquez l'heure."; return; }
    ligne = `${horodatage(new Date(jour + 'T' + h + ':00'))};${type};Correction;${motif} · ${qui}`;
  }
  const rel = `${CORR}/${jour}/${l.id}.csv`;
  try {
    const f = await lireFichier(rel);
    const texte = (f ? f.texte.replace(/\s*$/, '\r\n') : '') + ligne + '\r\n';
    await envoyer(rel, texte, f && f.etag ? { 'If-Match': f.etag } : {});
    $('dlg-corriger').close();
    toast('Correction enregistrée.');
    chargerJournee();
  } catch (e) {
    $('corr-erreur').textContent = e.code === 412 ? 'Modifié entre-temps, réessayez.' : e.message;
  }
}

const SILENCE_MAX = 2 * 3600 * 1000;
// Probleme de synchronisation OneDrive ? Seulement pour quelqu'un de pointe (present / en pause) : jamais le
// week-end, le soir ou pour un PC eteint apres la Sortie. Renvoie {court, long} ou null.
function alerteSynchro(l) {
  const j = l.jour, v = l.vie;
  if (!v) return null;  // PC encore sans signe de vie (ancienne version) : pas d'alerte
  const maintenant = Date.now();
  const ecrit = new Date(v.Ecrit);
  if (j.pointe && (j.etat === 'PRESENT' || j.etat === 'PAUSE') && maintenant - v.arrive > SILENCE_MAX) {
    return { court: 'PC silencieux depuis ' + fmtHeure(v.arrive),
      long: `${l.nom} : pointé(e) mais plus aucun signe du PC depuis ${fmtHeure(v.arrive)}. OneDrive bloqué sur ce PC, ou PC éteint sans Sortie.` };
  }
  if (Number(v.EnAttente) > 0) {
    return { court: 'Pointages en attente sur le PC', long: `${l.nom} : des pointages restent sur le PC (dossier OneDrive pas accessible).` };
  }
  if (!isNaN(ecrit) && jourIso(ecrit) === jourIso() && Number(v.EvenementsDuJour) > l.nbClient && maintenant - ecrit > 15 * 60000) {
    return { court: 'Pointages pas encore arrivés', long: `${l.nom} : le PC a ${v.EvenementsDuJour} pointage(s) aujourd'hui, SharePoint n'en a reçu que ${l.nbClient}. OneDrive en retard sur ce PC.` };
  }
  return null;
}

async function chargerJournee() {
  await occupe('vue-journee', async () => {
    try {
      const jour = $('choix-date').value || jourIso();
      if (!employes.length) await chargerEmployes();
      const actifs = employes.filter(estActif);
      const donnees = actifs.length ? await lireJournees(actifs.map(ident), jour, false) : {};
      const lignes = actifs.map((e) => ({ id: ident(e), nom: e.Nom || ident(e), ...donnees[ident(e)] }));
      for (const l of lignes) l.synchro = alerteSynchro(l);
      const zoneAl = $('alertes-jour');
      const al = lignes.filter((l) => l.synchro);
      const textesAl = al.map((l) => l.synchro.long);
      const vuBorne = donnees.__borne;
      if (jour === jourIso() && vuBorne && lignes.some((l) => l.jour.etat === 'PRESENT' || l.jour.etat === 'PAUSE') && Date.now() - vuBorne > SILENCE_MAX) {
        textesAl.unshift(`La borne ne s'est plus manifestée depuis ${fmtHeure(vuBorne)} : PC de la borne éteint ou OneDrive bloqué. Les pointages restent sur la borne et arriveront plus tard.`);
      }
      zoneAl.replaceChildren(...(textesAl.length ? [el('p', { text: 'Synchro OneDrive en retard' })] : []), ...textesAl.map((t) => el('p', { class: 'fin', text: t })));
      zoneAl.hidden = !textesAl.length;
      const rang = (l) => l.jour.pointe ? ORDRE_ETAT[l.jour.etat] : 3;
      lignes.sort((a, b) => (rang(a) - rang(b)) || a.nom.localeCompare(b.nom, 'fr'));
      const pointes = lignes.filter((l) => l.jour.pointe);
      $('tuiles-jour').replaceChildren(
        compteur(lignes.filter((l) => l.jour.etat === 'PRESENT').length, 'présents', 'vert'),
        compteur(lignes.filter((l) => l.jour.etat === 'PAUSE').length, 'en pause', 'orange'),
        compteur(pointes.filter((l) => l.jour.etat === 'ABSENT').length, 'sortis', 'gris'),
        compteur(lignes.length - pointes.length, 'absents', 'bleu'));
      $('titre-jour').textContent = jour === jourIso() ? "Aujourd'hui" : 'Journée';
      $('resume-jour').textContent = new Date(jour + 'T12:00:00').toLocaleDateString('fr-FR', { weekday: 'long', day: 'numeric', month: 'long', year: 'numeric' });
      const liste = $('liste-jour');
      const ouverts = new Set([...liste.querySelectorAll('.personne.ouvert')].map((x) => x.dataset.id));
      liste.replaceChildren();
      for (const l of lignes) {
        const j = l.jour;
        const etat = !j.pointe ? 'AUCUN' : (j.etat === 'ABSENT' ? 'SORTI' : j.etat);
        const vuAujourdhui = l.vie && jourIso(l.vie.arrive) === jourIso();
        const jourOuvre = jour === jourIso() && new Date().getDay() % 6 !== 0 && new Date().getHours() >= 9;
        let statut = !j.pointe ? 'Pas encore pointé' : j.statut;
        if (!j.pointe && l.vie && !vuAujourdhui && jourOuvre) statut += " · PC pas encore vu aujourd'hui";
        if (l.synchro) statut = l.synchro.court;
        const alerte = j.remarques.length > 0 || !!l.synchro;
        const ligne = el('button', { class: 'resume', type: 'button' },
          el('span', { class: 'point ' + etat }),
          el('span', { class: 'qui' }, el('span', { class: 'nom', text: l.nom }), el('span', { class: 'statut', text: statut + (alerte ? '  ⚠' : '') })),
          el('span', { class: 'net', text: j.pointe ? j.net : '' }));
        const det = el('div', { class: 'details' },
          detail('Entrée', j.entree), detail('Sortie', j.sortieAuto ? j.sortie + ' (auto)' : j.sortie),
          detail('Pauses', `${j.pauses} (${j.nbPauses})`, j.periodesPause.join(', ')),
          detail('Inactivité', `${j.inactivite} (${j.nbInactivites})`, j.periodesInactivite.join(', ')),
          detail('Temps net', j.net), detail('Actif', j.actif),
          detail('Reçu dans SharePoint', l.recu ? fmtHeure(l.recu) : '–', l.recu ? 'dernière donnée arrivée du PC' : 'rien reçu ce jour'),
          jour === jourIso() ? detail('Signe du PC', l.vie ? (vuAujourdhui ? fmtHeure(l.vie.arrive) : l.vie.arrive.toLocaleDateString('fr-FR', { day: 'numeric', month: 'short' }) + ' ' + fmtHeure(l.vie.arrive)) : '–',
            l.vie ? (l.vie.Poste || '') + ' · toutes les 30 min' : 'PC pas encore à jour') : null);
        const textes = [...(l.synchro ? [l.synchro.long] : []), ...j.remarques];
        if (alerte) det.append(el('div', { class: 'remarques' }, ...textes.map((r) => el('div', { class: 'remarque', text: r }))));
        det.append(el('div', { class: 'corriger' }, el('button', { class: 'btn gris petit', type: 'button', text: 'Corriger', onclick: () => ouvrirCorrection(l, jour) })));
        const carte = el('div', { class: 'personne ' + etat + (l.synchro ? ' synchro' : '') + (ouverts.has(l.id) ? ' ouvert' : ''), 'data-id': l.id }, ligne, det);
        ligne.addEventListener('click', () => carte.classList.toggle('ouvert'));
        liste.append(carte);
      }
      $('vide-jour').hidden = lignes.length > 0;
    } catch (e) { toast(e.message, true); }
  });
}

// ===================================================================== lancement
horloge(); setInterval(horloge, 1000);
setInterval(() => { if (!$('vue-connexion').hidden || document.hidden || document.querySelector('dialog[open]') || !racine) return; montrerVue(vue); }, 120000);
document.addEventListener('visibilitychange', () => { if (!document.hidden && racine && $('vue-connexion').hidden && !document.querySelector('dialog[open]')) montrerVue(vue); });
if ('serviceWorker' in navigator) navigator.serviceWorker.register('sw.js', { updateViaCache: 'none' }).catch(() => {});
(async () => {
  if (!CFG.clientId || CFG.clientId === 'A-REMPLIR') { afficherConnexion("Application pas encore configurée (config.js : clientId)."); $('btn-connexion').disabled = true; return; }
  try { await initialiserMsal(); }
  catch (e) { afficherConnexion('Connexion impossible : ' + e.message); return; }
  if (compte) demarrer(); else afficherConnexion();
})();
