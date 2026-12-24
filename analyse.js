'use strict';
// Pointage Empyreum – onglet « Analyse » (direction uniquement).
// Un mois a la fois : moyennes, jour choisi et une ligne par jour, avec les inactivites qui se repetent.
// Charge avant app.js : ici seulement des fonctions, les ecouteurs sont poses par initAnalyse().

const MIN = 60000;
const REGLES = {
  fusion: 2,        // deux inactivites separees de 2 min au plus n'en font qu'une (souris bougee un instant)
  duree: 10,        // seules les inactivites de 10 min ou plus comptent pour une tendance
  apresEntree: 5,   // « des l'Entree » : l'inactivite commence au plus 5 min apres l'Entree
  pas: 5,           // la journee est decoupee en tranches de 5 min
  part: 0.4,        // tendance = au moins 40 % des jours mesures ...
  jours: 4          // ... et au moins 4 jours
};
const COULEURS = { actif: '#2792D1', inactif: '#6D28D9', pause: '#D97706' };

// ===================================================================== calcul
const minuteDuJour = (t) => { const d = new Date(t); return d.getHours() * 60 + d.getMinutes() + d.getSeconds() / 60; };
const hm = (m) => { const r = Math.round(m); return String(Math.floor(r / 60)).padStart(2, '0') + ':' + String(r % 60).padStart(2, '0'); };
const mediane = (l) => { const s = [...l].sort((a, b) => a - b), n = s.length; return n % 2 ? s[(n - 1) / 2] : (s[n / 2 - 1] + s[n / 2]) / 2; };
const dureeCourte = (min) => { const m = Math.round(min); return m < 60 ? m + ' min' : Math.floor(m / 60) + ' h ' + String(m % 60).padStart(2, '0'); };

// Un jour pret pour l'analyse. mesure = le PC a envoye des donnees (un jour saisi seulement par « Corriger » n'a pas d'inactivite)
function jourAnalyse(evBruts, jour) {
  const r = resumeJour(appliquerCorrections(evBruts), finDeJournee(jour));
  const enMin = (l) => l.map(([a, b]) => [minuteDuJour(a), minuteDuJour(b)]).filter(([a, b]) => b > a);
  const inactif = enMin(r.toutesInactivites);
  const longues = [];
  for (const [a, b] of inactif) {
    const d = longues[longues.length - 1];
    // jamais par-dessus une pause : la pause separe les deux periodes
    if (d && a - d[1] <= REGLES.fusion && !enMin(r.toutesPauses).some(([p]) => p >= d[1] && p <= a)) d[1] = b; else longues.push([a, b]);
  }
  return { jour, enCours: jour === jourIso() && r.etat !== 'ABSENT', mesure: evBruts.some((e) => e.source === 'client'),
    entree: r.entree === null ? null : minuteDuJour(r.entree), sortie: r.sortie, sortieAuto: r.sortieAuto,
    presence: enMin(r.periodesPresence), pauses: enMin(r.toutesPauses), inactif,
    longues: longues.filter(([a, b]) => b - a >= REGLES.duree),
    pauseMs: r.pause, netMs: r.net, inactifMs: r.inactivite, actifMs: r.actif };
}

// Tendances sur les jours termines et mesures. Renvoie [{type, de, a, jours}] : horaires medians et nombre de jours
function chercherTendances(tousLesJours) {
  const jours = tousLesJours.filter((j) => j.mesure && !j.enCours && j.entree !== null);
  const res = [], assez = (n, total) => n >= REGLES.jours && n >= REGLES.part * total;
  const estDepart = (j, p) => p[0] - j.entree >= 0 && p[0] - j.entree <= REGLES.apresEntree;

  // 1) Entree pointee, mais premiere activite bien plus tard
  const departs = [];
  for (const j of jours) { const p = j.longues.find((x) => estDepart(j, x)); if (p) departs.push({ de: j.entree, a: p[1] }); }
  if (assez(departs.length, jours.length)) res.push(tendance('DEPART', departs));

  // 2) Meme tranche horaire inactive jour apres jour
  const n = 24 * 60 / REGLES.pas, inact = new Array(n).fill(0);
  const couvre = (l, m) => l.some(([a, b]) => m >= a && m < b);
  for (const j of jours) {
    const per = j.longues.filter((p) => !estDepart(j, p));
    for (let i = 0; i < n; i++) {
      const m = (i + 0.5) * REGLES.pas;
      if (couvre(per, m)) inact[i]++;
    }
  }
  const zones = [];
  for (let i = 0; i < n; i++) {
    if (!assez(inact[i], jours.length)) continue;
    const z = zones[zones.length - 1];
    if (z && i - z[1] <= 2) z[1] = i; else zones.push([i, i]);
  }
  for (const z of zones) {
    const de = z[0] * REGLES.pas, a = (z[1] + 1) * REGLES.pas, touches = [];
    for (const j of jours) {
      let mieux = null, commun = 0;
      for (const p of j.longues) {
        if (estDepart(j, p)) continue;
        const c = Math.min(p[1], a) - Math.max(p[0], de);
        if (c > commun) { commun = c; mieux = p; }
      }
      if (mieux && commun >= Math.min(REGLES.pas, a - de)) touches.push({ de: mieux[0], a: mieux[1] });
    }
    res.push(tendance('CRENEAU', touches));
  }
  return res;
}
function tendance(type, touches) {
  return { type, jours: touches.length, de: mediane(touches.map((t) => t.de)), a: mediane(touches.map((t) => t.a)) };
}

// Moyennes sur les jours termines. L'Auto-Sortie n'est pas une vraie heure de depart : pas dans la moyenne des Sorties.
function moyennes(tousLesJours) {
  const jours = tousLesJours.filter((j) => !j.enCours), mesures = jours.filter((j) => j.mesure);
  const moy = (l) => l.length ? l.reduce((s, x) => s + x, 0) / l.length : null;
  return { nb: jours.length, entree: moy(jours.map((j) => j.entree)), sortie: moy(jours.filter((j) => j.sortie !== null && !j.sortieAuto).map((j) => minuteDuJour(j.sortie))),
    pause: moy(jours.map((j) => j.pauseMs)), net: moy(jours.map((j) => j.netMs)), inactif: moy(mesures.map((j) => j.inactifMs)), actif: moy(mesures.map((j) => j.actifMs)) };
}
const ouTiret = (v, f) => v === null ? '–' : f(v);

// ===================================================================== chargement
const jourCourt = (iso, opt = { weekday: 'short', day: '2-digit', month: '2-digit' }) => new Date(iso + 'T12:00:00').toLocaleDateString('fr-FR', opt);
let analyse = null, anaDemande = 0;
let anaCache = {};  // {id: {dossiers, jours: Map(jour -> jourAnalyse|null)}}, vide a chaque ouverture de l'onglet

function initAnalyse() {
  $('ana-personne').addEventListener('change', chargerAnalyse);
  $('ana-periode').addEventListener('change', chargerAnalyse);
  $('mois-avant').addEventListener('click', () => changerMois(-1));
  $('mois-apres').addEventListener('click', () => changerMois(1));
  let largeur = 0;
  new ResizeObserver(() => { const l = $('ana-rythme').clientWidth; if (analyse && l && l !== largeur) { largeur = l; dessinerMois(); } }).observe($('ana-rythme'));
}

// Dossiers de jours d'une personne : une seule liste, sans lire les fichiers
async function listerJours(id) {
  if (anaCache[id]) return anaCache[id];
  const bases = [`${COLLAB}/${id}`, CORR], racines = await listerDossiers(bases);
  const estJour = (x) => x.folder && /^\d{4}-\d{2}-\d{2}$/.test(x.name) && x.name <= jourIso();
  const dossiers = bases.flatMap((b) => (racines[b] || []).filter(estJour).map((x) => ({ jour: x.name, rel: `${b}/${x.name}`, corr: b === CORR })));
  return (anaCache[id] = { dossiers, jours: new Map() });
}

// Jours pointes de « de » a « a » inclus (AAAA-MM-JJ) ; ce qui a deja ete lu n'est pas relu
async function lirePeriode(id, de, a) {
  const c = await listerJours(id);
  const dossiers = c.dossiers.filter((d) => d.jour >= de && d.jour <= a && !c.jours.has(d.jour));
  if (dossiers.length) {
    const listes = await listerDossiers(dossiers.map((d) => d.rel)), aLire = [], parJour = {};
    for (const d of dossiers) for (const it of listes[d.rel] || []) {
      if (!it.file) continue;
      if (it.name === id + '.csv') aLire.push({ jour: d.jour, it, source: d.corr ? 'correction' : 'client' });
      else if (it.name === id + '.serveur.csv' && !d.corr) aLire.push({ jour: d.jour, it, source: 'serveur' });
    }
    for (let i = 0; i < aLire.length; i += 8) {  // 8 a la fois : SharePoint limite les rafales
      if (aLire.length > 80) $('ana-info').textContent = `Lecture des pointages : ${Math.round(100 * i / aLire.length)} %`;
      await Promise.all(aLire.slice(i, i + 8).map(async (f) => { (parJour[f.jour] = parJour[f.jour] || []).push(lireEvenements(await telecharger(f.it), f.source)); }));
    }
    for (const d of dossiers) if (!c.jours.has(d.jour)) {
      const j = parJour[d.jour] ? jourAnalyse(fusionner(...parJour[d.jour]), d.jour) : null;
      c.jours.set(d.jour, j && j.entree !== null ? j : null);
    }
  }
  return [...c.jours.values()].filter((j) => j && j.jour >= de && j.jour <= a).sort((x, y) => x.jour < y.jour ? -1 : 1);
}

function ilYaMois(n) {  // meme jour n mois plus tot (31 -> dernier jour du mois), le lendemain inclus
  const d = new Date(), q = d.getDate(); d.setDate(1); d.setMonth(d.getMonth() - n);
  d.setDate(Math.min(q, new Date(d.getFullYear(), d.getMonth() + 1, 0).getDate()) + 1);
  return jourIso(d);
}

function ouvrirAnalyse() { anaCache = {}; return chargerAnalyse(); }

async function chargerAnalyse() {
  const demande = ++anaDemande;
  await occupe('vue-analyse', async () => {
    try {
      if (!employes.length) await chargerEmployes();
      const actifs = employes.filter(estActif), sel = $('ana-personne'), avant = sel.value;
      sel.replaceChildren(...actifs.map((e) => el('option', { value: ident(e), text: e.Nom || ident(e) })));
      if (actifs.some((e) => ident(e) === avant)) sel.value = avant;
      const id = sel.value, vide = (t) => { $('ana-contenu').hidden = true; $('ana-vide').hidden = false; $('ana-vide').textContent = t; $('ana-info').textContent = ''; };
      if (!id) { vide('Aucun collaborateur actif.'); return; }
      const nbMois = Number($('ana-periode').value), de = ilYaMois(nbMois), auj = jourIso();
      const jours = await lirePeriode(id, de, auj);
      if (demande !== anaDemande) return;  // une autre personne a ete choisie entre-temps
      const mois = [...new Set(anaCache[id].dossiers.filter((d) => !d.corr).map((d) => d.jour.slice(0, 7)))].sort();
      if (!mois.length) { analyse = null; vide('Aucun pointage enregistré.'); return; }
      const moisVu = analyse && analyse.id === id && mois.includes(analyse.moisVu) ? analyse.moisVu : mois[mois.length - 1];
      const joursMois = await lirePeriode(id, moisVu + '-01', moisVu + '-31');
      if (demande !== anaDemande) return;
      analyse = { id, nom: sel.selectedOptions[0].textContent, jours, mois, moisVu, joursMois, choisi: null };
      const premier = anaCache[id].dossiers.reduce((m, d) => d.jour < m ? d.jour : m, auj), date = (j) => jourCourt(j, { day: 'numeric', month: 'long', year: 'numeric' });
      $('ana-info').textContent = premier > de ? `Toutes les données disponibles, depuis le ${date(premier)}.` : `Depuis le ${date(de)}.`;
      $('ana-contenu').hidden = false; $('ana-vide').hidden = true;
      dessinerAnalyse();
    } catch (e) { if (demande === anaDemande) { $('ana-info').textContent = ''; toast(e.message, true); } }
  });
}

async function changerMois(sens) {
  const a = analyse, m = a && a.mois[a.mois.indexOf(a.moisVu) + sens];
  if (!m) return;
  const demande = ++anaDemande;
  await occupe('ana-mois', async () => {
    try {
      const joursMois = await lirePeriode(a.id, m + '-01', m + '-31');
      if (demande !== anaDemande) return;
      a.moisVu = m; a.joursMois = joursMois; a.choisi = null;
      dessinerMois();
    } catch (e) { toast(e.message, true); }
  });
}

// ===================================================================== affichage
function svg(tag, attrs = {}, ...enfants) {
  const e = document.createElementNS('http://www.w3.org/2000/svg', tag);
  for (const [k, v] of Object.entries(attrs)) { if (k === 'text') e.textContent = v; else if (k.startsWith('on')) e.addEventListener(k.slice(2), v); else e.setAttribute(k, v); }
  for (const c of enfants) if (c) e.append(c);
  return e;
}
function dessinerAnalyse() {
  const m = moyennes(analyse.jours);
  $('ana-tuiles').replaceChildren(
    compteur(m.nb, m.nb > 1 ? 'jours' : 'jour', 'gris'), compteur(ouTiret(m.net, fmtDuree), 'net / jour', 'bleu'),
    compteur(ouTiret(m.inactif, fmtDuree), 'inactif / jour', 'violet'), compteur(ouTiret(m.actif, fmtDuree), 'actif / jour', 'bleu'));
  dessinerMois();
}

const nomMois = (k) => { const t = jourCourt(k + '-01', { month: 'long', year: 'numeric' }); return t[0].toUpperCase() + t.slice(1); };
const enMinutesTexte = (ms) => dureeCourte(Math.floor(ms / MIN));

// Vue d'un mois : titre avec fleches, moyennes du mois, jour choisi dans les memes colonnes, puis une ligne par jour
function dessinerMois() {
  const { nom, mois, moisVu, joursMois } = analyse, i = mois.indexOf(moisVu), m = moyennes(joursMois);
  $('mois-titre').textContent = nomMois(moisVu);
  $('mois-sous').textContent = `${nom} · ${joursMois.length} jour${joursMois.length > 1 ? 's' : ''}`;
  $('mois-avant').disabled = i <= 0; $('mois-apres').disabled = i >= mois.length - 1;
  remplirValeurs('mois-moyennes', [ouTiret(m.entree, hm), ouTiret(m.sortie, hm), ouTiret(m.pause, fmtDuree), ouTiret(m.net, fmtDuree), ouTiret(m.inactif, enMinutesTexte), ouTiret(m.actif, fmtDuree)]);
  if (joursMois.length) dessinerRythme(joursMois, chercherTendances(joursMois));
  else $('ana-rythme').replaceChildren(el('p', { class: 'discret', text: 'Aucun pointage ce mois-ci.' }));
}
function remplirValeurs(ligne, valeurs) { $(ligne).querySelectorAll('td').forEach((td, i) => { td.textContent = valeurs[i]; }); }

// Heures d'un jour, affichees sous sa barre
function detailJour(j) {
  const longues = j.longues.map(([a, b]) => hm(a) + '–' + hm(b));
  const valeur = (t, v) => el('span', { class: 'val' }, el('span', { text: t }), ' ', el('b', { text: v }));
  return el('div', { class: 'jour-detail' },
    el('div', {}, valeur('Entrée', hm(j.entree)), valeur('Sortie', j.enCours ? 'en cours' : fmtHeure(j.sortie) + (j.sortieAuto ? ' (auto)' : '')), valeur('Pauses', fmtDuree(j.pauseMs)),
      valeur('Temps net', fmtDuree(j.netMs)), valeur('Inactif', j.mesure ? enMinutesTexte(j.inactifMs) : 'non mesuré'), valeur('Temps actif', j.mesure ? fmtDuree(j.actifMs) : '–')),
    j.mesure ? el('div', { text: longues.length ? 'Inactif 10 min ou plus : ' + longues.join(', ') : 'Aucune inactivité de 10 min ou plus.' }) : null);
}

// Une ligne par jour, l'heure de gauche a droite : ce qui se repete s'aligne en colonne.
// Toucher un jour ouvre ses heures juste sous sa barre, toucher encore les referme.
function dessinerRythme(jours, tendances) {
  const zone = $('ana-rythme');
  const bornes = jours.flatMap((j) => j.presence.flat());
  const m0 = Math.floor(Math.min(...bornes) / 60) * 60, m1 = Math.max(m0 + 60, Math.ceil(Math.max(...bornes) / 60) * 60);
  const L = Math.max(zone.clientWidth, 200), g = 62, h = 16, haut = 22;
  const ouvert = jours.findIndex((j) => j.jour === analyse.choisi), detail = ouvert < 0 ? null : detailJour(jours[ouvert]);
  zone.replaceChildren(...(detail ? [detail] : []));  // d'abord le detail : sa hauteur ecarte les barres suivantes
  const ecart = detail ? detail.offsetHeight + 8 : 0, H = haut + jours.length * h + ecart + 4;
  const x = (m) => g + (L - g - 4) * (m - m0) / (m1 - m0);
  const s = svg('svg', { width: L, height: H, viewBox: `0 0 ${L} ${H}`, role: 'group', 'aria-label': 'Déroulement de chaque journée' });
  for (const t of tendances) s.append(svg('rect', { x: x(t.de), y: haut - 3, width: x(t.a) - x(t.de), height: H - haut + 3, class: 'bande' }));
  const pasH = [1, 2, 3, 4].find((k) => (L - g) / ((m1 - m0) / 60) * k >= 36) || 6;
  for (let m = m0; m <= m1; m += 60 * pasH) s.append(svg('line', { x1: x(m), x2: x(m), y1: haut - 3, y2: H, class: 'grille' }), svg('text', { x: Math.min(x(m), L - 14), y: 12, 'text-anchor': 'middle', text: m / 60 + 'h' }));
  jours.forEach((j, i) => {
    const y = haut + i * h + (ouvert >= 0 && i > ouvert ? ecart : 0), G = svg('g', { class: 'marque' + (i === ouvert ? ' choisi' : '') });
    G.append(svg('rect', { x: 0, y, width: L, height: h, class: 'cible' }), svg('text', { x: 0, y: y + 12, text: jourCourt(j.jour) }));
    const blocs = (l, couleur, opacite) => { for (const [a, b] of l) G.append(svg('rect', { x: x(a), y: y + 3, width: Math.max(1.5, x(b) - x(a)), height: h - 6, rx: 1.5, fill: couleur, 'fill-opacity': opacite })); };
    blocs(j.presence, COULEURS.actif, 0.35); blocs(j.pauses, '#fff', 1); blocs(j.pauses, COULEURS.pause, 1); blocs(j.inactif, COULEURS.inactif, 1);
    G.dataset.jour = j.jour;
    G.setAttribute('tabindex', '0'); G.setAttribute('role', 'button'); G.setAttribute('aria-label', jourCourt(j.jour)); G.setAttribute('aria-expanded', i === ouvert);
    const basculer = () => { analyse.choisi = i === ouvert ? null : j.jour; dessinerMois(); const g = zone.querySelector(`[data-jour="${j.jour}"]`); if (g) g.focus({ preventScroll: true }); };
    G.addEventListener('click', basculer);
    G.addEventListener('keydown', (e) => { if (e.key === 'Enter' || e.key === ' ') { e.preventDefault(); basculer(); } });
    s.append(G);
  });
  zone.prepend(s);
  if (detail) detail.style.top = haut + (ouvert + 1) * h + 4 + 'px';
}
