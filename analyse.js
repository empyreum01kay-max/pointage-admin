'use strict';
// Pointage Empyreum – onglet « Analyse » (direction uniquement).
// Inactivite par jour, rythme de la journee, tendances qui se repetent et leur suivi documente.
// Charge avant app.js : ici seulement des fonctions, les ecouteurs sont poses par initAnalyse().

const SUIVI = 'Suivi';  // Suivi/<id>.csv : a la racine du dossier Pointage, visible par la direction seulement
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
const STATUTS = ['À clarifier', 'Expliqué (travail hors PC)', 'Pause non pointée', 'Réglé'];
const SUIVI_TETE = 'DocumenteLe;Par;Type;De;A;Constat;Jours;Statut;Note';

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

// Tendances sur les jours termines et mesures. Renvoie [{type, de, a, jours:[{jour,de,a}], total, duree, sansPause}]
function chercherTendances(tousLesJours) {
  const jours = tousLesJours.filter((j) => j.mesure && !j.enCours && j.entree !== null);
  const res = [], assez = (n, total) => n >= REGLES.jours && n >= REGLES.part * total;
  const estDepart = (j, p) => p[0] - j.entree >= 0 && p[0] - j.entree <= REGLES.apresEntree;

  // 1) Entree pointee, mais premiere activite bien plus tard
  const departs = [];
  for (const j of jours) { const p = j.longues.find((x) => estDepart(j, x)); if (p) departs.push({ jour: j.jour, de: j.entree, a: p[1], pause: j.pauses.length > 0 }); }
  if (assez(departs.length, jours.length)) res.push(tendance('DEPART', departs, jours.length));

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
      if (mieux && commun >= Math.min(REGLES.pas, a - de)) touches.push({ jour: j.jour, de: mieux[0], a: mieux[1], pause: j.pauses.length > 0 });
    }
    res.push(tendance('CRENEAU', touches, jours.length));
  }
  return res;
}
function tendance(type, touches, total) {
  return { type, jours: touches, total, de: mediane(touches.map((t) => t.de)), a: mediane(touches.map((t) => t.a)),
    duree: touches.reduce((s, t) => s + t.a - t.de, 0) / touches.length, sansPause: touches.filter((t) => !t.pause).length };
}

// Moyennes sur les jours termines. L'Auto-Sortie n'est pas une vraie heure de depart : pas dans la moyenne des Sorties.
function moyennes(tousLesJours) {
  const jours = tousLesJours.filter((j) => !j.enCours), mesures = jours.filter((j) => j.mesure);
  const moy = (l) => l.length ? l.reduce((s, x) => s + x, 0) / l.length : null;
  return { nb: jours.length, entree: moy(jours.map((j) => j.entree)), sortie: moy(jours.filter((j) => j.sortie !== null && !j.sortieAuto).map((j) => minuteDuJour(j.sortie))),
    pause: moy(jours.map((j) => j.pauseMs)), net: moy(jours.map((j) => j.netMs)), inactif: moy(mesures.map((j) => j.inactifMs)), actif: moy(mesures.map((j) => j.actifMs)) };
}
const ouTiret = (v, f) => v === null ? '–' : f(v);
const parMois = (jours) => { const m = new Map(); for (const j of jours) { const k = j.jour.slice(0, 7); if (!m.has(k)) m.set(k, []); m.get(k).push(j); } return m; };

// ===================================================================== suivi documente (Suivi/<id>.csv)
function lireSuivi(texte) {
  const lignes = (texte || '').split(/\r?\n/).filter((l) => l.trim());
  return lignes.slice(1).map((l) => { const p = l.split(';'); return { le: new Date(p[0]), par: p[1] || '', type: p[2] || '', de: p[3] || '', a: p[4] || '', constat: p[5] || '', jours: p[6] || '', statut: p[7] || '', note: p[8] || '' }; });
}
const enMinutes = (h) => { const [a, b] = h.split(':').map(Number); return a * 60 + b; };
// Derniere note sur la meme tendance (meme type, horaires qui se recoupent)
function derniereNote(notes, t) {
  return [...notes].reverse().find((x) => x.type === t.type && enMinutes(x.de) < t.a && enMinutes(x.a) > t.de) || null;
}
const constatTendance = (t) => t.type === 'DEPART'
  ? `Entrée vers ${hm(t.de)}, première activité vers ${hm(t.a)}, ${t.jours.length} jours sur ${t.total}, ${dureeCourte(t.duree)} en moyenne`
  : `Inactivité vers ${hm(t.de)}–${hm(t.a)}, ${t.jours.length} jours sur ${t.total}, ${dureeCourte(t.duree)} en moyenne`;

// ===================================================================== chargement
const jourCourt = (iso, opt = { weekday: 'short', day: '2-digit', month: '2-digit' }) => new Date(iso + 'T12:00:00').toLocaleDateString('fr-FR', opt);
let analyse = null, anaDemande = 0, tendCourante = null;
let anaCache = {};  // {id: {dossiers, jours: Map(jour -> jourAnalyse|null)}}, vide a chaque ouverture de l'onglet

function initAnalyse() {
  $('ana-personne').addEventListener('change', chargerAnalyse);
  $('ana-periode').addEventListener('change', chargerAnalyse);
  $('mois-avant').addEventListener('click', () => changerMois(-1));
  $('mois-apres').addEventListener('click', () => changerMois(1));
  $('suivi-statut').replaceChildren(...STATUTS.map((s) => el('option', { value: s, text: s })));
  $('suivi-enregistrer').addEventListener('click', enregistrerSuivi);
  let largeur = 0;
  new ResizeObserver(() => { const l = $('ana-jours').clientWidth; if (analyse && l && l !== largeur) { largeur = l; dessinerAnalyse(); } }).observe($('ana-jours'));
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
      const [jours, suivi] = await Promise.all([lirePeriode(id, de, auj), lireFichier(`${SUIVI}/${id}.csv`)]);
      if (demande !== anaDemande) return;  // une autre personne a ete choisie entre-temps
      const mois = [...new Set(anaCache[id].dossiers.filter((d) => !d.corr).map((d) => d.jour.slice(0, 7)))].sort();
      if (!mois.length) { analyse = null; vide('Aucun pointage enregistré.'); return; }
      const moisVu = analyse && analyse.id === id && mois.includes(analyse.moisVu) ? analyse.moisVu : mois[mois.length - 1];
      const joursMois = await lirePeriode(id, moisVu + '-01', moisVu + '-31');
      if (demande !== anaDemande) return;
      analyse = { id, nom: sel.selectedOptions[0].textContent, nbMois, jours, tendances: chercherTendances(jours), notes: lireSuivi(suivi && suivi.texte), mois, moisVu, joursMois };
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
      a.moisVu = m; a.joursMois = joursMois;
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
// Zone sensible : survol, toucher et clavier affichent le detail dans la ligne de lecture
function sensible(g, lecture, texte) {
  const montrer = () => { lecture.textContent = texte; for (const x of g.parentNode.querySelectorAll('.choisi')) x.classList.remove('choisi'); g.classList.add('choisi'); };
  g.setAttribute('tabindex', '0'); g.setAttribute('role', 'img'); g.setAttribute('aria-label', texte);
  for (const ev of ['pointerenter', 'click', 'focus']) g.addEventListener(ev, montrer);
  return g;
}

function dessinerAnalyse() {
  const { jours, tendances, nbMois } = analyse, m = moyennes(jours);
  $('ana-tuiles').replaceChildren(
    compteur(m.nb, m.nb > 1 ? 'jours' : 'jour', 'gris'), compteur(ouTiret(m.net, fmtDuree), 'net / jour', 'bleu'),
    compteur(ouTiret(m.inactif, fmtDuree), 'inactif / jour', 'violet'), compteur(ouTiret(m.actif, fmtDuree), 'actif / jour', 'bleu'));
  dessinerMois();
  dessinerTendances(tendances);
  // 6 et 12 mois : une colonne et une ligne par mois ; le detail des jours est dans la vue du mois
  const longue = nbMois > 2, somme = (l, k) => l.reduce((s, j) => s + j[k], 0);
  $('ana-jours-titre').textContent = longue ? 'Moyenne par jour, mois par mois' : 'Temps par jour';
  const barres = !longue ? jours.map((j) => ({ court: jourCourt(j.jour, { day: '2-digit', month: '2-digit' }), nom: jourCourt(j.jour) + (j.enCours ? ' (en cours)' : ''), net: j.netMs, actif: j.actifMs, inactif: j.mesure ? j.inactifMs : null }))
    : [...parMois(jours)].map(([k, l]) => ({ k, m: moyennes(l) })).filter((x) => x.m.nb).map(({ k, m: x }) => ({ court: jourCourt(k + '-01', { month: 'short' }), nom: `${nomMois(k)}, ${x.nb} jours, en moyenne`, net: x.net, actif: x.actif === null ? x.net : x.actif, inactif: x.inactif }));
  $('ana-jours-lecture').textContent = longue ? 'Touchez un mois pour le détail.' : 'Touchez un jour pour le détail.';
  dessinerJours(barres);
  const ligne = (tag, vals) => el('tr', {}, ...vals.map((v, i) => el(i ? tag : 'th', i ? {} : { scope: 'row' }, String(v))));
  const totaux = (nom, l) => ligne('td', [nom, ...['pauseMs', 'netMs', 'inactifMs', 'actifMs'].map((k) => fmtDuree(somme(l, k)))]);
  $('ana-table').replaceChildren(
    el('thead', {}, ligne('th', [longue ? 'Mois' : 'Jour', 'Pauses', 'Temps net', 'Inactivité', 'Temps actif'])),
    el('tbody', {}, ...(longue ? [...parMois(jours)].reverse().map(([k, l]) => totaux(nomMois(k), l))
      : [...jours].reverse().map((j) => ligne('td', [jourCourt(j.jour) + (j.enCours ? ' (en cours)' : ''), fmtDuree(j.pauseMs), fmtDuree(j.netMs), j.mesure ? fmtDuree(j.inactifMs) : 'non mesurée', j.mesure ? fmtDuree(j.actifMs) : '–'])))),
    el('tfoot', {}, totaux('Total', jours)));
  dessinerNotes();
}

const nomMois = (k) => { const t = jourCourt(k + '-01', { month: 'long', year: 'numeric' }); return t[0].toUpperCase() + t.slice(1); };

// Vue d'un mois : titre avec fleches, moyennes du mois, une ligne par jour
function dessinerMois() {
  const { mois, moisVu, joursMois } = analyse, i = mois.indexOf(moisVu), m = moyennes(joursMois);
  $('mois-titre').textContent = nomMois(moisVu);
  $('mois-avant').disabled = i <= 0; $('mois-apres').disabled = i >= mois.length - 1;
  const valeur = (t, v) => el('div', {}, el('dt', { text: t }), el('dd', { text: v }));
  $('mois-moyennes').replaceChildren(valeur('Entrée', ouTiret(m.entree, hm)), valeur('Sortie', ouTiret(m.sortie, hm)), valeur('Pauses', ouTiret(m.pause, fmtDuree)),
    valeur('Temps net', ouTiret(m.net, fmtDuree)), valeur('Inactif', ouTiret(m.inactif, (v) => dureeCourte(Math.floor(v / MIN)))), valeur('Temps actif', ouTiret(m.actif, fmtDuree)));
  $('mois-base').textContent = `Moyennes par jour sur ${m.nb} jour${m.nb > 1 ? 's' : ''}. Temps net = présence moins pauses. Temps actif = temps net moins inactivité.`;
  $('ana-rythme-lecture').textContent = 'Touchez une ligne pour les heures.';
  if (joursMois.length) dessinerRythme(joursMois, chercherTendances(joursMois));
  else $('ana-rythme').replaceChildren(el('p', { class: 'discret', text: 'Aucun pointage ce mois-ci.' }));
}

function dessinerTendances(tendances) {
  const zone = $('ana-tendances');
  const mesures = analyse.jours.filter((j) => j.mesure && !j.enCours).length;
  if (!tendances.length) {
    zone.replaceChildren(el('p', { class: 'discret', text: mesures < REGLES.jours
      ? `Pas encore assez de jours mesurés (${mesures}, il en faut au moins ${REGLES.jours}).` : 'Aucune inactivité ne se répète sur cette période.' }));
    return;
  }
  zone.replaceChildren(...tendances.map((t) => {
    const note = derniereNote(analyse.notes, t), depart = t.type === 'DEPART';
    return el('article', { class: 'tendance' },
      el('div', { class: 'tend-tete' }, el('strong', { text: depart ? `Inactif dès l'Entrée : ${hm(t.de)} → ${hm(t.a)}` : `Inactif vers ${hm(t.de)}–${hm(t.a)}` }),
        note ? el('span', { class: 'etiquette', text: note.statut }) : null),
      el('p', { text: `${t.jours.length} jours sur ${t.total}, ${dureeCourte(t.duree)} en moyenne.` + (depart ? ''
        : t.sansPause === 0 ? ' Une pause est pointée à un autre moment ces jours-là.'
          : t.sansPause === t.jours.length ? ' Aucune pause pointée ces jours-là.' : ` Aucune pause pointée ${t.sansPause} de ces jours.`) }),
      el('details', {}, el('summary', { text: 'Voir les jours' }), el('ul', { class: 'tend-jours' }, ...t.jours.map((j) => el('li', { text: `${jourCourt(j.jour)}  ${hm(j.de)}–${hm(j.a)}` })))),
      note && note.note ? el('p', { class: 'discret', text: `${note.le.toLocaleDateString('fr-FR')} : ${note.note}` }) : null,
      el('button', { class: 'btn gris petit', type: 'button', text: 'Documenter', onclick: () => ouvrirSuivi(t) }));
  }));
}

// Colonnes empilees : temps actif + inactivite = temps net
function dessinerJours(barres) {
  const zone = $('ana-jours'), lecture = $('ana-jours-lecture');
  if (!barres.length) { zone.replaceChildren(el('p', { class: 'discret', text: 'Aucun pointage sur cette période.' })); return; }
  const L = Math.max(zone.clientWidth, 280), H = 190, g = 30, bas = 22, haut = 8;
  const max = Math.max(1, Math.ceil(Math.max(...barres.map((j) => j.net)) / (120 * MIN)) * 2);
  const y = (ms) => haut + (H - haut - bas) * (1 - ms / (max * 60 * MIN)), pas = (L - g) / barres.length, l = Math.min(24, Math.max(4, pas * 0.62));
  const s = svg('svg', { width: L, height: H, viewBox: `0 0 ${L} ${H}`, role: 'group', 'aria-label': 'Temps actif et inactivité par jour' });
  for (let h = 0; h <= max; h += 2) s.append(svg('line', { x1: g, x2: L, y1: y(h * 60 * MIN), y2: y(h * 60 * MIN), class: 'grille' }), svg('text', { x: g - 6, y: y(h * 60 * MIN) + 4, 'text-anchor': 'end', text: h + ' h' }));
  const tous = Math.ceil(42 / pas);
  barres.forEach((j, i) => {
    const x = g + pas * i + (pas - l) / 2, y0 = y(0), yA = y(j.actif), yN = y(j.net), G = svg('g', { class: 'marque' });
    G.append(svg('rect', { x: g + pas * i, y: 0, width: pas, height: H, class: 'cible' }));
    const colonne = (a, b, couleur, sommet) => { if (b - a < 0.5) return; const r = sommet ? Math.min(4, l / 2, b - a) : 0;
      G.append(svg('path', { d: `M${x} ${b}V${a + r}q0 ${-r} ${r} ${-r}h${l - 2 * r}q${r} 0 ${r} ${r}V${b}z`, fill: couleur })); };
    const reste = yA - yN >= 3;
    colonne(yA, y0, COULEURS.actif, !reste);
    if (reste) colonne(yN, yA - 2, COULEURS.inactif, true);
    s.append(sensible(G, lecture, `${j.nom} : net ${fmtDuree(j.net)}, dont inactivité ${j.inactif === null ? 'non mesurée' : fmtDuree(j.inactif)}, actif ${fmtDuree(j.actif)}`));
    if (i % tous === 0) s.append(svg('text', { x: g + pas * (i + 0.5), y: H - 6, 'text-anchor': 'middle', text: j.court }));
  });
  zone.replaceChildren(s);
}

// Une ligne par jour, l'heure de gauche a droite : ce qui se repete s'aligne en colonne
function dessinerRythme(jours, tendances) {
  const zone = $('ana-rythme'), lecture = $('ana-rythme-lecture');
  const bornes = jours.flatMap((j) => j.presence.flat());
  const m0 = Math.floor(Math.min(...bornes) / 60) * 60, m1 = Math.max(m0 + 60, Math.ceil(Math.max(...bornes) / 60) * 60);
  const L = Math.max(zone.clientWidth, 280), g = 62, h = 16, haut = 22, H = haut + jours.length * h + 4;
  const x = (m) => g + (L - g - 4) * (m - m0) / (m1 - m0);
  const s = svg('svg', { width: L, height: H, viewBox: `0 0 ${L} ${H}`, role: 'group', 'aria-label': 'Déroulement de chaque journée' });
  for (const t of tendances) s.append(svg('rect', { x: x(t.de), y: haut - 3, width: x(t.a) - x(t.de), height: H - haut + 3, class: 'bande' }));
  const pasH = [1, 2, 3, 4].find((k) => (L - g) / ((m1 - m0) / 60) * k >= 36) || 6;
  for (let m = m0; m <= m1; m += 60 * pasH) s.append(svg('line', { x1: x(m), x2: x(m), y1: haut - 3, y2: H, class: 'grille' }), svg('text', { x: Math.min(x(m), L - 14), y: 12, 'text-anchor': 'middle', text: m / 60 + 'h' }));
  jours.forEach((j, i) => {
    const y = haut + i * h, G = svg('g', { class: 'marque' });
    G.append(svg('rect', { x: 0, y, width: L, height: h, class: 'cible' }), svg('text', { x: 0, y: y + 12, text: jourCourt(j.jour) }));
    const blocs = (l, couleur, opacite) => { for (const [a, b] of l) G.append(svg('rect', { x: x(a), y: y + 3, width: Math.max(1.5, x(b) - x(a)), height: h - 6, rx: 1.5, fill: couleur, 'fill-opacity': opacite })); };
    blocs(j.presence, COULEURS.actif, 0.35); blocs(j.pauses, '#fff', 1); blocs(j.pauses, COULEURS.pause, 1); blocs(j.inactif, COULEURS.inactif, 1);
    const longues = j.longues.map(([a, b]) => hm(a) + '–' + hm(b)).join(', ');
    s.append(sensible(G, lecture, `${jourCourt(j.jour)} : Entrée ${hm(j.entree)}, ${j.enCours ? 'en cours' : 'Sortie ' + fmtHeure(j.sortie) + (j.sortieAuto ? ' (auto)' : '')}. ` + (!j.mesure ? 'Inactivité non mesurée.' : longues ? `Inactif 10 min ou plus : ${longues}` : 'Aucune inactivité de 10 min ou plus.')));
  });
  zone.replaceChildren(s);
}

function dessinerNotes() {
  $('ana-notes').replaceChildren(...(analyse.notes.length ? [...analyse.notes].reverse().map((n) => el('li', {},
    el('div', {}, el('strong', { text: n.le.toLocaleDateString('fr-FR') }), ' · ', el('span', { class: 'etiquette', text: n.statut }), ' · ' + n.par),
    el('div', { text: n.constat }), n.note ? el('div', { class: 'discret', text: n.note }) : null)) : [el('li', { class: 'discret', text: 'Rien de documenté pour le moment.' })]));
}

function ouvrirSuivi(t) {
  tendCourante = { t, id: analyse.id };
  const note = derniereNote(analyse.notes, t);
  $('suivi-titre').textContent = `Documenter : ${analyse.nom}`;
  $('suivi-constat').textContent = constatTendance(t);
  $('suivi-statut').value = note && STATUTS.includes(note.statut) ? note.statut : STATUTS[0];
  $('suivi-note').value = ''; $('suivi-erreur').textContent = '';
  $('dlg-suivi').showModal();
}

async function enregistrerSuivi() {
  const { t, id } = tendCourante, propre = (v) => String(v).replace(/[;\r\n]+/g, ' ').trim();
  const note = propre($('suivi-note').value), statut = $('suivi-statut').value, bouton = $('suivi-enregistrer');
  if (!note && statut !== STATUTS[0]) { $('suivi-erreur').textContent = 'Indiquez en une phrase ce qui a été convenu.'; $('suivi-note').focus(); return; }
  const qui = compte && compte.username ? compte.username.split('@')[0] : 'direction';
  const ligne = [horodatage(new Date()), qui, t.type, hm(t.de), hm(t.a), constatTendance(t), t.jours.map((j) => `${j.jour} ${hm(j.de)}-${hm(j.a)}`).join(', '), statut, note].map(propre).join(';');
  const rel = `${SUIVI}/${id}.csv`;
  bouton.disabled = true;
  try {
    const f = await lireFichier(rel);
    const texte = (f ? f.texte.replace(/\s*$/, '\r\n') : SUIVI_TETE + '\r\n') + ligne + '\r\n';
    await envoyer(rel, '\uFEFF' + texte, f && f.etag ? { 'If-Match': f.etag } : {});
    if (analyse.id === id) { analyse.notes = lireSuivi(texte); dessinerTendances(analyse.tendances); dessinerNotes(); }
    $('dlg-suivi').close();
    toast('Documenté.');
  } catch (e) { $('suivi-erreur').textContent = e.code === 412 ? 'Modifié entre-temps, réessayez.' : e.message; }
  finally { bouton.disabled = false; }
}
