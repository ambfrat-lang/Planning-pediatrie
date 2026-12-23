/**
 * PLANNING PÉDIATRIE — Backend Google Apps Script (bêta 3)
 * À coller dans un projet créé sur script.google.com (ou dans Extensions > Apps Script du Google Sheet).
 * 1) Remplir CLIENT_ID ci-dessous  2) Exécuter setup() une fois  3) Déployer en application web.
 */
// ID client Google : renseigné dans l'onglet « Config » du Sheet (clé clientId). Cette constante sert seulement de secours.
const CLIENT_ID = '999636070129-q3bavdsod688k4v6tms41b9et6h9trcf.apps.googleusercontent.com';
// Identifiant du Google Sheet de CETTE appli (dans son adresse, entre /d/ et /edit). Ne jamais remettre celui d'une autre appli.
const SHEET_ID = '';
function ss_() {
  const a = SpreadsheetApp.getActive(); if (a) return a;
  if (!SHEET_ID) throw new Error('SHEET_ID est vide : indique le Google Sheet de cette appli en haut du script.');
  return SpreadsheetApp.openById(SHEET_ID);
}
 
const TZ = 'Europe/Paris';
const T = { CONFIG: 'Config', INTERNES: 'Internes', SAISIES: 'Saisies', REGLES: 'Regles', ECHANGES: 'Echanges', AFFECT: 'Affectations', PLANNING: 'Planning', COMPTEURS: 'Compteurs', AJUSTER: 'Ajuster', MOTEUR: 'Moteur' };
const STATUTS = ['souhait', 'dispo', 'eviter', 'pas_garde', 'indispo'];
const DEFAULT_CONFIG = {
  titre: 'Planning pédiatrie',
  clientId: '',
  inscriptionLien: 'oui',
  codeInvitation: '',
  debut: '2027-02-01',
  fin: '2027-05-02',
  dateLimite: '2027-01-15',
  feries: '2027-03-29, 2027-05-01',
  poidsNuit: '1',
  poidsSamedi: '2',
  poidsDimanche: '2',
  vendrediJour: 'non',
  dimancheJour: 'non',
  semainesOffMin: 'auto',
  visibilite: 'absences',
  verrou: 'non',
  publie: 'non'
};
const CONFIG_KEYS = Object.keys(DEFAULT_CONFIG);
 
// ===== MOTEUR DE PLANNING PÉDIATRIE — identique dans index.html et Code.gs =====
// Règles de base :
//  • Lundi → vendredi (hors férié) : 1 interne de semaine (journée 8 h 45 – 18 h), le même toute la semaine.
//  • Chaque nuit : 1 interne de garde. Nuit de semaine 18 h – 8 h 45 ; samedi, dimanche et fériés en 24 h.
//  • Repos de sécurité le lendemain de toute garde.
//  • Roulement : semaine de jour → semaine off → petite semaine de garde → grosse semaine de garde.
//  • Renfort : indique seulement ses disponibilités (enregistrées comme « souhait ») ; ni garde ni échange en dehors. Hors roulement, hors équilibre.
//  • Le nombre d'internes n'est pas fixé : le roulement s'adapte au nombre d'inscrits.
var Engine = (function () {
  var JOUR = 864e5;
  function pad(n) { return (n < 10 ? '0' : '') + n; }
  function parse(s) { var p = String(s).split('-'); return Date.UTC(+p[0], +p[1] - 1, +p[2]); }
  function iso(ms) { var d = new Date(ms); return d.getUTCFullYear() + '-' + pad(d.getUTCMonth() + 1) + '-' + pad(d.getUTCDate()); }
  var memD = {}, memL = {};
  function addDays(s, n) { return iso(parse(s) + n * JOUR); }
  function listDays(a, b) { var out = []; for (var t = parse(a); t <= parse(b); t += JOUR) out.push(iso(t)); return out; }
  function dow(s) { var v = memD[s]; return v !== undefined ? v : (memD[s] = new Date(parse(s)).getUTCDay()); } // 0 = dimanche
  function lundi(s) { return memL[s] || (memL[s] = addDays(s, -((dow(s) + 6) % 7))); }
  function feries(cfg) { return String(cfg.feries || '').split(/[,;\s]+/).filter(Boolean); }
  function isWE(s, fer) { var d = dow(s); return d === 0 || d === 6 || fer.indexOf(s) >= 0; }
  function dayType(s, fer) { var w = dow(s); if (w === 0 || fer.indexOf(s) >= 0) return 'dimanche'; if (w === 6) return 'samedi'; return 'nuit'; }
  /** Jour où il faut un interne de semaine (lundi → vendredi, hors férié). */
  function isSalleDay(s, fer) { var w = dow(s); return w >= 1 && w <= 5 && fer.indexOf(s) < 0; }
  function poids(cfg, t) {
    var v = parseFloat(t === 'nuit' ? cfg.poidsNuit : t === 'samedi' ? cfg.poidsSamedi : cfg.poidsDimanche);
    return isNaN(v) ? (t === 'nuit' ? 1 : 2) : v;
  }
  function rng(seed) {
    return function () {
      seed = (seed + 0x6D2B79F5) | 0;
      var t = Math.imul(seed ^ (seed >>> 15), 1 | seed);
      t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t;
      return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
    };
  }
  function statut(saisies, e, d) { var x = saisies && saisies[e] && saisies[e][d]; return (x && x.s) || 'dispo'; }

  var TYPES = {
    nuit: { court: 'Nuit', label: 'Garde de nuit' },
    samedi: { court: '24 h', label: 'Samedi 24 h : astreinte + demi-garde + garde' },
    dimanche: { court: '24 h', label: '24 h : garde de jour + garde de nuit' }
  };

  // ---------- Règles spécifiques ----------
  var RULE_TYPES = {
    max_gardes:        { label: 'Maximum de gardes', cible: 'garde', champs: ['n', 'unite'] },
    min_gardes:        { label: 'Minimum de gardes sur la période', cible: 'garde', champs: ['n'] },
    max_weekends:      { label: 'Maximum de gardes de week-end / férié', cible: 'garde', champs: ['n'] },
    ecart_min:         { label: 'Écart minimum entre deux gardes', cible: 'garde', champs: ['n'] },
    jours_interdits:   { label: 'Pas de garde certains jours', cible: 'garde', champs: ['jours'] },
    allege:            { label: 'Charge allégée (moins de gardes)', cible: 'garde', champs: ['n'] },
    pas_garde_seminaire: { label: 'Pas de garde la veille ni le lendemain d\'un séminaire ou cours (absence isolée de 1 ou 2 jours)', cible: 'garde', champs: [] },
    garde_imposee:     { label: 'Garde imposée à une date', cible: 'garde', champs: ['date'], individuel: true },
    pas_garde_date:    { label: 'Pas de garde à une date', cible: 'garde', champs: ['date'] },
    pas_salle:         { label: 'Ne fait pas de semaine de jour', cible: 'salle', champs: [] },
    max_salle:         { label: 'Maximum de semaines de jour', cible: 'salle', champs: ['n'] },
    moins_salle:       { label: 'Moins de semaines de jour si la répartition ne peut pas être égale', cible: 'salle', champs: [] },
    salle_semaine:     { label: 'Fait la semaine de jour du…', cible: 'salle', champs: ['date'], individuel: true },
    pas_salle_debut:   { label: 'Pas de semaine de jour pendant les premières semaines', cible: 'salle', champs: ['n'] },
    pas_salle_semaine: { label: 'Ne fait pas la semaine de jour du…', cible: 'salle', champs: ['date'] },
    off_semaine:       { label: 'Semaine off la semaine du…', cible: 'off', champs: ['date'], individuel: true },
    pas_off_debut:     { label: 'Ne commence pas par une semaine off', cible: 'off', champs: [] },
    note:              { label: 'Note libre (non appliquée automatiquement)', cible: 'note', champs: ['texte'] }
  };
  var JOURS_C = ['dimanche', 'lundi', 'mardi', 'mercredi', 'jeudi', 'vendredi', 'samedi'];
  var UNITES = { periode: 'sur la période', semaine: 'par semaine', mois: 'par mois' };
  function frDate(s) { if (!s) return '?'; var p = s.split('-'); return +p[2] + '/' + p[1]; }
  function decrireSeul(r) {
    var n = r.n, l = r.date ? frDate(lundi(r.date)) : '?';
    switch (r.type) {
      case 'max_gardes': return 'au plus ' + n + ' garde(s) ' + (UNITES[r.unite] || UNITES.periode);
      case 'min_gardes': return 'au moins ' + n + ' garde(s) sur la période';
      case 'max_weekends': return 'au plus ' + n + ' garde(s) de week-end / férié';
      case 'ecart_min': return 'au moins ' + n + ' jours entre deux gardes';
      case 'jours_interdits': return 'pas de garde le ' + (r.jours || []).map(function (j) { return JOURS_C[j]; }).join(', ');
      case 'allege': return 'charge allégée (' + (n || 3) + ' gardes de moins que les autres)';
      case 'pas_garde_seminaire': return 'pas de garde la veille ni le lendemain d\'un séminaire ou cours (absence de 1 ou 2 jours)';
      case 'garde_imposee': return 'de garde le ' + frDate(r.date);
      case 'pas_garde_date': return 'pas de garde le ' + frDate(r.date);
      case 'pas_salle': return 'ne fait pas de semaine de jour';
      case 'max_salle': return 'au plus ' + n + ' semaine(s) de jour';
      case 'moins_salle': return 'fait moins de semaines de jour si la répartition ne peut pas être égale';
      case 'salle_semaine': return 'semaine de jour du ' + l;
      case 'pas_salle_debut': return 'pas de semaine de jour les ' + (n || 2) + ' premières semaines';
      case 'pas_salle_semaine': return 'pas de semaine de jour la semaine du ' + l;
      case 'off_semaine': return 'semaine off la semaine du ' + l;
      case 'pas_off_debut': return 'ne commence pas par une semaine off';
      case 'note': return r.texte || '';
    }
    return 'règle inconnue';
  }
  function decrire(r, nom) { return (r.qui === '*' ? 'Tous' : nom(r.qui)) + ' : ' + decrireSeul(r); }

  // ---------- Importance des règles (onglet « Moteur » du Google Sheet : 100 = normal, 0 = ignorée) ----------
  var MOTEUR = [
    ['equilibre', 'Équilibre', 'Écart maximum de 1 entre les internes « À l\'équilibre » : nuits, samedis, dimanches et fériés, total des gardes, semaines de jour. Horaires les plus proches possible.'],
    ['off', 'Semaines off', 'Environ une semaine entièrement libre sur quatre pour chacun.'],
    ['ecartSem', 'Écart entre deux semaines de jour', 'Au moins 2 semaines entre deux semaines de jour du même interne.'],
    ['vendredi', 'Vendredi 24 h', 'Si le réglage est activé : l\'interne de semaine enchaîne la journée et la nuit du vendredi.'],
    ['dimanche', 'Dimanche 24 h', 'Si le réglage est activé : l\'interne de semaine fait le dimanche 24 h.'],
    ['roulement', 'Petite et grosse semaine', 'Mardi + jeudi pour l\'un, lundi + mercredi + samedi 24 h pour l\'autre.'],
    ['offApres', 'Semaine off après la semaine de jour', 'Repos dans la semaine qui suit.'],
    ['coupe', 'Semaine de jour non coupée', 'Le même interne du lundi au vendredi.'],
    ['souhait', 'Souhaits de garde', 'Donner les gardes demandées.'],
    ['eviter', 'Jours « Éviter »', 'Respecter les jours marqués « Éviter ».'],
    ['souhaitSem', 'Souhaits de semaine', 'Commentaires « souhait semaine de jour » ou « souhait semaine off ».'],
    ['veille', 'Pas de garde la veille d\'une absence', 'La garde finit le matin d\'un jour d\'absence.']
  ];
  function poidsMoteur(m) { var P = {}; MOTEUR.forEach(function (x) { var v = parseFloat(String((m || {})[x[0]] == null ? '' : m[x[0]]).replace(',', '.')); P[x[0]] = isNaN(v) || v < 0 ? 1 : Math.min(v, 1000) / 100; }); return P; }

  // ---------- Lecture des commentaires ----------
  function simple(txt) { return String(txt || '').toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g, '').replace(/[’'`]/g, ' ').replace(/œ/g, 'oe').replace(/\s+/g, ' ').trim(); }
  var NON = /\b(in ?dispo\w*|absent\w*|pas|non|sans|impossible|eviter|evite|jamais|aucune?)\b/, OUI = /\b(ok|oui|possible|dispo|disponible|peux|souhait\w*|voudrais|aimerais|veux|volontiers|prefere\w*)\b/;
  var COURS = /\b(cours|seminaire|formation|congres|examen|exam|partiel|fac|rdv|rendez vous|conges?|vacances|colloque|simulation|avion|vol|bateau|train)\b/;
  var ABS = /\b(absent\w*|in ?dispo\w*|vacances|conges?|en cp|pas la|pas dispo\w*)\b/, SOUPLE = /\b(eviter|evite|si possible|prefere\w*|de preference|idealement)\b/;
  var NUIT = /\b(soir\w*|nuits?|gardes?|24 ?h)\b/, JOURNEE = /\b(journees?|jour|matin\w*|apres midi|aprem|service|salle|hospit\w*)\b/;
  var MOISN = { janvier: 1, janv: 1, fevrier: 2, fevr: 2, fev: 2, mars: 3, avril: 4, avr: 4, mai: 5, juin: 6, juillet: 7, juil: 7, aout: 8, septembre: 9, sept: 9, octobre: 10, oct: 10, novembre: 11, nov: 11, decembre: 12, dec: 12 };
  var RM = 'janvier|janv|fevrier|fevr|fev|mars|avril|avr|mai|juin|juillet|juil|aout|septembre|sept|octobre|oct|novembre|nov|decembre|dec';
  var memC = {};
  /** Lit un commentaire posé sur un jour. jour : pas disponible en journée (nuit possible) ; soir : pas de garde ce jour-là ; veille : pas de garde la veille ;
   *  semaine / pasSemaine : souhait (ou refus) de semaine de jour ; off : souhait de semaine off ; absSem / pasGardeSem : toute la semaine ; we : pas de garde ce week-end ;
   *  souple : « éviter », « si possible » ; envie : souhait de garde ; inconnu : à vérifier à la main. */
  function lireCommentaire(txt) {
    var brut = String(txt || ''); if (memC[brut]) return memC[brut];
    var r = { jour: false, soir: false, veille: false, semaine: false, pasSemaine: false, off: false, absSem: false, pasGardeSem: false, we: false, envie: false, souple: false, inconnu: false };
    var t = simple(brut); if (!t) return (memC[brut] = r);
    var datee = new RegExp('\\b\\d{1,2}( ?/ ?\\d{1,2}|(er)? (' + RM + '))\\b').test(t); // « le 12 mars » dans le commentaire d'un autre jour : on ne devine pas
    r.souple = SOUPLE.test(t);
    if (datee) { r.inconnu = true; return (memC[brut] = r); }
    if (/\bsemaine\b/.test(t)) {
      var n0 = NON.test(t);
      if (/\boff\b|\blibre\b|\brepos\b/.test(t)) { if (n0) r.inconnu = true; else r.off = true; return (memC[brut] = r); }
      if (/\b(jour|hospit\w*|salle|service)\b/.test(t) && !/\b(garde|nuit)/.test(t)) { if (n0) r.pasSemaine = true; else r.semaine = true; return (memC[brut] = r); }
      if (n0 && NUIT.test(t) && /\b(cette|la|toute la|de la) semaine\b/.test(t)) { r.pasGardeSem = true; return (memC[brut] = r); }
      if (ABS.test(t) && !NUIT.test(t) && !JOURNEE.test(t)) { r.absSem = true; return (memC[brut] = r); }
      if (!n0 && OUI.test(t) && !NUIT.test(t)) { r.semaine = true; return (memC[brut] = r); }
    }
    if (/\bweek ?-?ends?\b|\bwe\b/.test(t) && NON.test(t)) { r.we = true; return (memC[brut] = r); }
    t.split(/[,;.\n+]|\bmais\b|\bet\b|\bpar contre\b/).forEach(function (m) {
      var n = NON.test(m), y = OUI.test(m.replace(/\b(pas|non|in) ?(dispo\w*|possible|ok)\b/g, '')), nuit = NUIT.test(m), jour = JOURNEE.test(m);
      if (/veille/.test(m)) { if (n || !y) r.veille = true; return; }
      if (n && nuit) r.soir = true;
      if (!n && y && nuit) r.envie = true;
      if (COURS.test(m) && !nuit) r.jour = true;
      if (n && (jour || !nuit)) r.jour = true;
      if (nuit && !n && /\b(seulement|uniquement|juste|que)\b/.test(m)) r.jour = true; // « dispo seulement la nuit »
    });
    // « indispo » tout court : ni journée ni garde
    if (r.jour && !r.soir && ABS.test(t) && !JOURNEE.test(t) && !NUIT.test(t)) r.soir = true;
    r.inconnu = !(r.jour || r.soir || r.veille || r.envie);
    return (memC[brut] = r);
  }
  /** Ce que le calcul a compris d'un commentaire, en clair. */
  function expliquer(txt) {
    if (!String(txt || '').trim()) return '';
    var l = lireCommentaire(txt), q = [], s = l.souple ? ' si possible' : '';
    if (l.inconnu) return '';
    if (l.absSem) q.push('absent(e) toute cette semaine');
    if (l.pasGardeSem) q.push('pas de garde de toute la semaine' + s);
    if (l.we) q.push('pas de garde ce week-end' + s);
    if (l.semaine) q.push('souhait de faire la semaine de jour');
    if (l.pasSemaine) q.push('pas de semaine de jour cette semaine-là');
    if (l.off) q.push('souhait de semaine off');
    if (l.jour && l.soir && !l.souple) q.push('absent(e) ce jour-là');
    else if (l.jour) q.push('pas disponible en journée' + (l.soir ? '' : ', garde de nuit possible'));
    if (l.soir && (!l.jour || l.souple)) q.push('pas de garde ce jour-là' + s);
    if (l.veille) q.push('pas de garde la veille' + s);
    if (l.envie) q.push('souhait de garde ce jour-là');
    return q.join(' ; ');
  }
  function dansPeriode(cfg, j, m) { var a0 = +cfg.debut.slice(0, 4), a1 = +cfg.fin.slice(0, 4); for (var a = a0; a <= a1; a++) { var d = a + '-' + pad(m) + '-' + pad(j); if (d >= cfg.debut && d <= cfg.fin && iso(parse(d)) === d) return d; } return ''; }
  /** Dates citées dans une phrase : « le 12 mars », « 12/03 », « du 12 au 15 mars », « les 11 et 12 mars ». */
  function datesDe(t, cfg) {
    var out = [], reste = t.replace(new RegExp('(\\d)er\\b', 'g'), '$1').replace(new RegExp('(\\d{1,2}) ?/ ?(\\d{1,2})(?: ?/ ?\\d{2,4})?', 'g'), function (x, j, m) { return j + ' #' + (+m); })
      .replace(new RegExp('\\b(' + RM + ')\\b(?: 20\\d\\d)?', 'g'), function (x, m) { return '#' + MOISN[m]; });
    reste = reste.replace(/\bdu (?:\w+ )?(\d{1,2})(?: #(\d+))? (?:au|a) (?:\w+ )?(\d{1,2}) #(\d+)/g, function (x, a, ma, b, mb) {
      var d1 = dansPeriode(cfg, +a, +(ma || mb)), d2 = dansPeriode(cfg, +b, +mb);
      if (!d1 && d2) d1 = cfg.debut; if (d1 && !d2) d2 = cfg.fin;
      if (d1 && d2 && d1 <= d2) out = out.concat(listDays(d1, d2)); return ' '; });
    reste.replace(/((?:\d{1,2}(?: ?, ?| et | ou | )?(?:le |les )?)+)#(\d+)/g, function (x, l, m) { (l.match(/\d{1,2}/g) || []).forEach(function (j) { var d = dansPeriode(cfg, +j, +m); if (d) out.push(d); }); return ''; });
    return out.filter(function (d, i) { return out.indexOf(d) === i; }).sort();
  }
  var MOTS_N = { un: 1, une: 1, deux: 2, trois: 3, quatre: 4, cinq: 5, six: 6, sept: 7, huit: 8, neuf: 9, dix: 10 };
  /** Lit les remarques générales d'un interne, phrase par phrase : règles, absences, jours sans garde, et phrases à vérifier à la main. */
  function lireRemarque(txt, cfg) {
    var r = { regles: [], absences: [], inconnus: [], compris: [] };
    String(txt || '').split(/\n|;|\.(?=\s|$)/).forEach(function (brut) {
      // une virgule sépare deux conditions seulement si la suite recommence une phrase (« pas de…, absent… »)
      brut.split(/,(?=\s*(?:pas|jamais|absent|indispo|vacances|cong|max|au plus|au moins|je|j'|j’|s[ée]minaire|cours|[ée]viter)\b)/i).forEach(function (ph) {
        var t = simple(ph); if (!t || t.length < 3) return;
        t = t.replace(/\b(un|une|deux|trois|quatre|cinq|six|sept|huit|neuf|dix)\b(?= (gardes?|jours?|semaines?|week|nuits?))/g, function (x) { return MOTS_N[x]; });
        var non = NON.test(t), garde = NUIT.test(t), force = SOUPLE.test(t) ? 'souple' : 'dure', m, ds = datesDe(t, cfg), avant = r.regles.length + r.absences.length, dit = [];
        var ajoute = function (x) { x.force = force; r.regles.push(x); dit.push(decrireSeul(x) + (force === 'souple' ? ' si possible' : '')); };
        var plage = function (l) { return l.length > 2 ? 'du ' + frDate(l[0]) + ' au ' + frDate(l[l.length - 1]) : l.map(frDate).join(' et '); };
        if ((m = t.match(/\b(?:max\w*|au plus|pas plus de|jamais plus de)\D{0,12}(\d+) (gardes?|nuits?|week|semaines? de jour)/)) || (m = t.match(/\b(\d+) (gardes?|nuits?|week|semaines? de jour)[^,]*\b(?:max\w*|au plus)/))) {
          if (/^week/.test(m[2]) || /gardes? (de|le) week/.test(t)) ajoute({ type: 'max_weekends', n: +m[1] });
          else if (/^semaine/.test(m[2])) ajoute({ type: 'max_salle', n: +m[1] });
          else ajoute({ type: 'max_gardes', n: +m[1], unite: /par semaine|\/ ?sem|cette semaine/.test(t) ? 'semaine' : /par mois|\/ ?mois/.test(t) ? 'mois' : 'periode' });
        } else if ((m = t.match(/(\d+) jours? (?:minimum |min |au moins )?(?:entre|d ecart)/))) ajoute({ type: 'ecart_min', n: +m[1] });
        else if (ds.length && /\bsemaine\b/.test(t) && /\boff\b|\blibre\b|\brepos\b/.test(t) && !non) ajoute({ type: 'off_semaine', date: ds[0] });
        else if (ds.length && /\bsemaine\b/.test(t) && /\b(jour|hospit\w*|salle|service)\b/.test(t) && !garde) ajoute({ type: non ? 'pas_salle_semaine' : 'salle_semaine', date: ds[0] });
        else if (ds.length && garde && non) ds.forEach(function (d) { ajoute({ type: 'pas_garde_date', date: d }); });
        else if (ds.length && garde && OUI.test(t)) { ds.forEach(function (d) { r.regles.push({ type: 'garde_imposee', date: d, force: 'souple' }); }); dit.push('souhait de garde le ' + plage(ds)); }
        else if (ds.length && (ABS.test(t) || COURS.test(t) || non)) { if (/\bsemaine du\b/.test(t) && ds.length === 1) { var l0 = lundi(ds[0]); ds = listDays(l0, addDays(l0, 6)).filter(function (d) { return d >= cfg.debut && d <= cfg.fin; }); } r.absences = r.absences.concat(ds); dit.push('absent(e) ' + (ds.length > 2 ? '' : 'le ') + plage(ds)); }
        else if (!ds.length && !/\d/.test(t) && non && garde) {
          var js = []; JOURS_C.forEach(function (j, k) { if (new RegExp('\\b' + j + 's?\\b').test(t)) js.push(k); });
          if (/\bweek ?-?ends?\b|\bwe\b/.test(t)) { [6, 0].forEach(function (k) { if (js.indexOf(k) < 0) js.push(k); }); }
          if (js.length && js.length < 6 && !/\b(un|1) \w+ sur\b|\bveille\b/.test(t)) ajoute({ type: 'jours_interdits', jours: js });
          else if (/\b(veille|lendemain|avant|autour)\b/.test(t) && COURS.test(t)) ajoute({ type: 'pas_garde_seminaire' });
        }
        if (r.regles.length + r.absences.length > avant) r.compris.push(dit.join(', ')); else r.inconnus.push(ph.trim());
      });
    });
    return r;
  }

  /** Reporte les commentaires dans les saisies : j = pas disponible en journée, statuts « pas_garde », « indispo »… */
  function appliquerCommentaires(saisies) {
    var out = {};
    Object.keys(saisies || {}).forEach(function (e) {
      var a = saisies[e] || {}, b = {}; Object.keys(a).forEach(function (d) { b[d] = a[d]; });
      Object.keys(a).forEach(function (d) {
        var x = a[d]; if (!x || !x.c) return; var l = lireCommentaire(x.c), lu = lundi(d);
        var met = function (j, s) { var z = b[j] || {}; if (z.s === 'indispo' || (z.s === 'pas_garde' && s !== 'indispo')) return; b[j] = Object.assign({}, z, { s: s }); };
        var pg = l.souple ? 'eviter' : 'pas_garde', k;
        if (l.absSem) for (k = 0; k < 7; k++) met(addDays(lu, k), 'indispo');
        if (l.pasGardeSem) for (k = 0; k < 7; k++) met(addDays(lu, k), pg);
        if (l.we) { met(addDays(lu, 5), pg); met(addDays(lu, 6), pg); }
        if (l.jour) b[d] = Object.assign({}, b[d], { j: true });
        if (l.soir) met(d, pg); if (l.veille) met(addDays(d, -1), pg);
        if (l.envie && (!x.s || x.s === 'dispo')) met(d, 'souhait');
      });
      out[e] = b;
    });
    return out;
  }
  function contexte(cfg, emails, saisies, regles) {
    var fer = feries(cfg), days = listDays(cfg.debut, cfg.fin), idx = {}, type = {}, weeks = [], wk = {};
    days.forEach(function (d, i) {
      idx[d] = i; type[d] = dayType(d, fer); var m = lundi(d);
      if (!wk[m]) { wk[m] = { lundi: m, jours: [], tous: [] }; weeks.push(wk[m]); }
      wk[m].tous.push(d); if (isSalleDay(d, fer)) wk[m].jours.push(d);
    });
    var s2 = appliquerCommentaires(saisies), sup = [];
    emails.forEach(function (e) { var n = (cfg.notes || {})[e]; if (!n) return; var l = lireRemarque(n, cfg);
      l.regles.forEach(function (r) { sup.push(Object.assign({ qui: e, auto: true }, r)); });
      if (l.absences.length) { s2[e] = s2[e] || {}; l.absences.forEach(function (d) { s2[e][d] = Object.assign({}, s2[e][d], { s: 'indispo' }); }); } });
    var R = (regles || []).filter(function (r) { return r && r.actif !== false && r.type !== 'note' && RULE_TYPES[r.type] && (r.qui === '*' || emails.indexOf(r.qui) >= 0); })
      .map(function (r) { return Object.assign({}, r, { n: parseInt(r.n, 10) }); }).concat(sup);
    var rp = {};
    emails.forEach(function (e) { rp[e] = R.filter(function (r) { return r.qui === '*' || r.qui === e; }); });
    return { cfg: cfg, fer: fer, days: days, idx: idx, type: type, weeks: weeks, emails: emails, brut: saisies || {}, saisies: s2, R: R, rp: rp, P: poidsMoteur(cfg.moteur) };
  }
  /** Absences isolées d'1 ou 2 jours (séminaire, cours) : { index du jour: 1 }. */
  function absIsolees(c, e) {
    if (!c.absCourtes) c.absCourtes = {};
    if (c.absCourtes[e]) return c.absCourtes[e];
    var ac = c.absCourtes[e] = {}, run = [];
    var fin = function () { if (run.length && run.length <= 2) run.forEach(function (i) { ac[i] = 1; }); run = []; };
    c.days.forEach(function (d, i) { if (jourPris(c, e, d)) run.push(i); else fin(); }); fin();
    return ac;
  }
  function autourSeminaire(c, e, i) { var a = absIsolees(c, e); return !a[i] && !!(a[i - 1] || a[i + 1]); }
  /** Pas disponible en journée : absent, ou commentaire du type « cours la journée ». */
  function jourPris(c, e, d) { var x = c.saisies[e] && c.saisies[e][d]; return !!x && (x.s === 'indispo' || !!x.j); }
  /** Souhait lu dans un commentaire posé un jour de la semaine : 'semaine', 'pasSemaine' ou 'off'. */
  function voeuSemaine(c, e, w, quoi) { return w.tous.some(function (d) { var x = (c.brut[e] || {})[d]; return !!(x && x.c && lireCommentaire(x.c)[quoi]); }); }
  /** Semaines off visées : une sur quatre à partir de 4 internes, sauf réglage de l'administrateur. */
  function cibleOff(cfg, nInternes, nSemaines) {
    var v = parseInt(cfg.semainesOffMin, 10); if (!isNaN(v)) return v;
    return nInternes < 4 ? 0 : Math.floor(nSemaines / 4);
  }

  /** Jour où un renfort s'est dit disponible (ou garde imposée par l'administrateur, ou date donnée dans ses remarques). */
  function dispoRenfort(c, e, d) { return statut(c.saisies, e, d) === 'souhait' || c.rp[e].some(function (r) { return r.type === 'garde_imposee' && r.date === d; }) && ['indispo', 'pas_garde'].indexOf(statut(c.saisies, e, d)) < 0; }

  // ---------- Calcul ----------
  // Point de départ : le roulement de pédiatrie (jour → off → petite → grosse) décalé d'une semaine pour chacun.
  // Puis on l'ajuste par petits changements (recuit simulé) pour respecter les absences, les conditions et l'équilibre.
  var H_JOUR = 9.25, H_NUIT = 14.75, H_24 = 24; // heures : journée 8 h 45 – 18 h, nuit de semaine 18 h – 8 h 45
  var TROU = 30000, INTERDIT = 1e6, OBLIG = 50000;
  function preparer(c) {
    var renf = c.cfg.renforts || [], NT = c.emails.length, N = c.emails.filter(function (e) { return renf.indexOf(e) < 0; }).length, D = c.days.length, P = c.P, m = { N: N, NT: NT, D: D, // les N premiers font le roulement, les suivants sont en renfort
      W: c.weeks.length };
    m.type = c.days.map(function (d) { var t = c.type[d]; return t === 'nuit' ? 0 : t === 'samedi' ? 1 : 2; });
    m.dow = c.days.map(dow); m.trav = c.days.map(function (d) { return isSalleDay(d, c.fer) ? 1 : 0; });
    m.mois = c.days.map(function (d) { return +d.slice(5, 7); });
    m.poids = [poids(c.cfg, 'nuit'), poids(c.cfg, 'samedi'), poids(c.cfg, 'dimanche')];
    m.sem = c.days.map(function (d) { return c.weeks.findIndex(function (w) { return w.lundi === lundi(d); }); });
    m.w = c.weeks.map(function (w) { var j = [-1, -1, -1, -1, -1, -1, -1]; w.tous.forEach(function (d) { j[(dow(d) + 6) % 7] = c.idx[d]; }); return j; });
    m.GB = []; m.SB = []; m.GC = []; m.WS = []; m.WO = []; m.abs = []; m.regles = []; m.dN = []; m.dS = [];
    c.emails.forEach(function (e, k) {
      var gb = new Uint8Array(D), sb = new Uint8Array(D), gc = new Float64Array(D), ws = new Float64Array(m.W), wo = new Float64Array(m.W), ab = new Uint8Array(D), rc = [], dN = 0, dS = 0;
      c.days.forEach(function (d, i) {
        var s = statut(c.saisies, e, d), jp = jourPris(c, e, d);
        if (s === 'indispo') ab[i] = 1;
        if (jp) sb[i] = 1;
        if (s === 'indispo' || s === 'pas_garde' || (jp && c.type[d] !== 'nuit')) gb[i] = 1;
        if (s === 'souhait') gc[i] -= 70 * P.souhait;
        if (s === 'eviter') gc[i] += 90 * P.eviter;
        if (i + 1 < D && statut(c.saisies, e, c.days[i + 1]) === 'indispo') gc[i] += 60 * P.veille;
      });
      c.weeks.forEach(function (w, wi) {
        if (voeuSemaine(c, e, w, 'semaine')) ws[wi] -= 160 * P.souhaitSem;
        if (voeuSemaine(c, e, w, 'pasSemaine')) ws[wi] += 400 * P.souhaitSem;
        if (voeuSemaine(c, e, w, 'off')) wo[wi] += 160 * P.souhaitSem;
      });
      c.rp[e].forEach(function (r) {
        var dur = r.force !== 'souple', wi = r.date ? c.weeks.findIndex(function (w) { return w.lundi === lundi(r.date); }) : -1, i;
        var garde = function (i) { if (dur) gb[i] = 1; else gc[i] += 90; }, semaine = function (x) { if (dur) m.w[x].forEach(function (i) { if (i >= 0) sb[i] = 1; }); else ws[x] += 200; };
        switch (r.type) {
          case 'jours_interdits': var js = (r.jours || []).map(Number); for (i = 0; i < D; i++) if (js.indexOf(m.dow[i]) >= 0) garde(i); break;
          case 'pas_garde_date': if (c.idx[r.date] != null) garde(c.idx[r.date]); break;
          case 'pas_garde_seminaire': for (i = 0; i < D; i++) if (autourSeminaire(c, e, i)) garde(i); break;
          case 'garde_imposee': if (c.idx[r.date] != null) gc[c.idx[r.date]] -= dur ? OBLIG : 90; break;
          case 'pas_salle': for (i = 0; i < m.W; i++) semaine(i); break;
          case 'pas_salle_debut': for (i = 0; i < Math.min(m.W, r.n || 2); i++) semaine(i); break;
          case 'pas_salle_semaine': if (wi >= 0) semaine(wi); break;
          case 'salle_semaine': if (wi >= 0) ws[wi] -= dur ? OBLIG : 200; break;
          case 'off_semaine': if (wi >= 0) wo[wi] += dur ? OBLIG : 200; break;
          case 'pas_off_debut': wo[0] -= dur ? 2000 : 200; break;
          case 'allege': dN += r.n > 0 ? r.n : 3; break;
          case 'moins_salle': dS += 0.5; break;
          case 'max_gardes': case 'min_gardes': case 'max_weekends': case 'ecart_min': case 'max_salle': rc.push({ t: r.type, n: r.n, u: r.unite, p: dur ? OBLIG : 120 }); break;
        }
      });
      if (k >= N) { sb.fill(1); c.days.forEach(function (d, i) { if (dispoRenfort(c, e, d)) gc[i] = -150; else gb[i] = 1; }); } // renfort : jamais hors de ses disponibilités
      m.GB.push(gb); m.SB.push(sb); m.GC.push(gc); m.WS.push(ws); m.WO.push(wo); m.abs.push(ab); m.regles.push(rc); m.dN.push(dN); m.dS.push(dS);
    });
    m.cible = cibleOff(c.cfg, N, m.W); m.P = P;
    m.ven = c.cfg.vendrediJour === 'oui' ? 70 * P.vendredi : 0; m.dim = c.cfg.dimancheJour === 'oui' ? 70 * P.dimanche : 0;
    ['n', 's', 'd', 'q', 'ch', 'off', 'h24', 'tot', 'hh'].forEach(function (x) { m[x] = new Float64Array(NT); }); m.der = new Int32Array(NT); m.vu = new Uint8Array(NT * m.W);
    return m;
  }
  function ecart(a, b, N, max, dur, doux) { // pénalise l'écart au-delà de max, et légèrement toute inégalité
    var mn = Infinity, mx = -Infinity, s = 0, k, v;
    for (k = 0; k < N; k++) { v = a[k] + (b ? b[k] : 0); s += v; if (v < mn) mn = v; if (v > mx) mx = v; }
    var moy = s / N, x = 0; for (k = 0; k < N; k++) { v = a[k] + (b ? b[k] : 0) - moy; x += v * v; }
    return (mx - mn > max ? (mx - mn - max) * dur : 0) + x * doux;
  }
  function coutDe(m, G, S) {
    var N = m.N, D = m.D, W = m.W, P = m.P, cost = 0, i, k, w, e, t, n = m.n, s = m.s, d = m.d, q = m.q, ch = m.ch, off = m.off, der = m.der, vu = m.vu, h24 = m.h24, tot = m.tot, hh = m.hh;
    n.fill(0); s.fill(0); d.fill(0); q.fill(0); ch.fill(0); hh.fill(0); off.fill(0); der.fill(-9); vu.fill(0);
    for (i = 0; i < D; i++) {
      e = G[i];
      if (e < 0) cost += TROU;
      else {
        if (m.GB[e][i]) cost += INTERDIT;
        cost += m.GC[e][i]; t = m.type[i]; if (t === 0) n[e]++; else if (t === 1) s[e]++; else d[e]++;
        ch[e] += m.poids[t]; vu[e * W + m.sem[i]]++;
        if (i > 0 && G[i - 1] === e) cost += INTERDIT;
        if (i > 3 && G[i - 2] === e && G[i - 4] === e) cost += 90;
      }
      if (m.trav[i]) { e = S[i]; if (e < 0) cost += TROU; else { hh[e] += H_JOUR; if (m.SB[e][i]) cost += INTERDIT; if (i > 0 && G[i - 1] === e) cost += INTERDIT; vu[e * W + m.sem[i]] += 10; } }
    }
    for (w = 0; w < W; w++) {
      var j = m.w[w], tit = -1, best = 0;
      for (k = 0; k < 5; k++) { i = j[k]; if (i < 0 || !m.trav[i] || S[i] < 0) continue; var nb = 0; for (t = 0; t < 5; t++) if (j[t] >= 0 && m.trav[j[t]] && S[j[t]] === S[i]) nb++; if (nb > best) { best = nb; tit = S[i]; } }
      if (tit >= 0) {
        for (k = 0; k < 5; k++) if (j[k] >= 0 && m.trav[j[k]] && S[j[k]] >= 0 && S[j[k]] !== tit) cost += 260 * P.coupe;
        q[tit]++; cost += m.WS[tit][w]; t = w - der[tit]; var mini = N < 3 ? N : 3; if (t < mini) cost += (mini - t) * 220 * P.ecartSem; der[tit] = w;
        if (m.ven && j[4] >= 0 && m.trav[j[4]] && G[j[4]] !== tit && G[j[4]] < N) cost += m.ven;
        if (m.dim && j[6] >= 0 && G[j[6]] !== tit && G[j[6]] < N) cost += m.dim;
        if (N > 3 && w + 1 < W && vu[tit * W + w + 1]) cost += 60 * P.offApres;
      }
      if (P.roulement) {
        var a = j[0] >= 0 ? G[j[0]] : -2, b = j[1] >= 0 ? G[j[1]] : -2, x = j[2] >= 0 ? G[j[2]] : -2, y = j[3] >= 0 ? G[j[3]] : -2, z = j[5] >= 0 ? G[j[5]] : -2;
        if (a !== -2 && x !== -2 && a !== x && a < N && x < N) cost += 22 * P.roulement;
        if (b !== -2 && y !== -2 && b !== y && b < N && y < N) cost += 22 * P.roulement;
        if (z !== -2 && x !== -2 && z !== x && z < N && x < N) cost += 22 * P.roulement;
      }
      for (e = 0; e < N; e++) if (!vu[e * W + w]) { if (j[0] >= 0 && j[6] >= 0) { off[e]++; if (N === 4 && w > 0 && !vu[e * W + w - 1]) cost += 40; } cost -= m.WO[e][w]; } else if (vu[e * W + w] % 10 > 3) cost += 150;
    }
    var totReg = 0;
    for (e = 0; e < m.NT; e++) {
      h24[e] = s[e] + d[e]; tot[e] = n[e] + h24[e]; hh[e] += n[e] * H_NUIT + h24[e] * H_24 + m.dN[e] * H_NUIT;
      if (e >= N && tot[e] * N > totReg) cost += (tot[e] - totReg / N) * 400; // un renfort ne fait pas plus de gardes que la moyenne des autres
      if (e < N) totReg += tot[e];
      if (e < N && off[e] < m.cible) cost += (m.cible - off[e]) * 170 * P.off;
      var rc = m.regles[e];
      for (k = 0; k < rc.length; k++) { var r = rc[k], de = 0;
        if (r.t === 'max_gardes' && r.u !== 'semaine' && r.u !== 'mois') de = tot[e] - r.n;
        else if (r.t === 'max_gardes') { var c0 = 0, p0 = -1; for (i = 0; i < D; i++) { var pp = r.u === 'mois' ? m.mois[i] : m.sem[i]; if (pp !== p0) { p0 = pp; c0 = 0; } if (G[i] === e && ++c0 > r.n) de++; } }
        else if (r.t === 'min_gardes') { if (tot[e] < r.n) cost += (r.n - tot[e]) * Math.min(r.p, 900); }
        else if (r.t === 'max_weekends') de = h24[e] - r.n;
        else if (r.t === 'max_salle') de = q[e] - r.n;
        else if (r.t === 'ecart_min') { var la = -99; for (i = 0; i < D; i++) if (G[i] === e) { if (i - la < r.n) de++; la = i; } }
        if (de > 0) cost += de * r.p;
      }
    }
    var E = P.equilibre;
    if (E && N > 1) cost += E * (ecart(n, m.dN, N, 1, 400, 6) + ecart(h24, null, N, 1, 400, 12) + ecart(tot, m.dN, N, 1, 400, 6) + ecart(q, m.dS, N, 1, 400, 25) + ecart(s, null, N, 1, 300, 12) + ecart(d, null, N, 1, 300, 12) + ecart(hh, null, N, 24, 8, 0.05) + ecart(ch, null, N, 99, 0, 1)) + (N > 3 ? ecart(off, null, N, 1, 60, 0) * P.off : 0);
    return cost;
  }
  /** Roulement de base pour N internes : place de chacun dans le cycle, décalée d'une semaine. */
  function roulement(m, ordre, dec) {
    var N = m.N, G = new Int16Array(m.D).fill(-1), S = new Int16Array(m.D).fill(-1), pP = N < 3 ? 1 % N : N === 3 ? 1 : Math.ceil(N / 2), pG = N - 1;
    m.w.forEach(function (j, w) {
      var qui = function (role) { return ordre[(((w - role + dec) % N) + N) % N]; }, J = qui(0), pe = qui(pP), gr = qui(pG);
      j.forEach(function (i, k) { if (i < 0) return; if (m.trav[i]) S[i] = J; G[i] = k === 4 || k === 6 ? J : k === 1 || k === 3 ? pe : gr; });
    });
    for (var i = 0, der = -9; i < m.D; i++) for (var e = N; e < m.NT; e++) if (!m.GB[e][i] && i - der > m.NT) { G[i] = e; der = i; break; } // quelques gardes aux renforts, sur leurs disponibilités
    return { G: G, S: S };
  }
  function melange(a, rnd) { a = a.slice(); for (var i = a.length - 1; i > 0; i--) { var j = Math.floor(rnd() * (i + 1)), t = a[i]; a[i] = a[j]; a[j] = t; } return a; }
  function recuit(m, st, rnd, iters, T0) {
    var G = st.G, S = st.S, N = m.N, D = m.D, W = m.W, cur = coutDe(m, G, S), best = cur, bG = G.slice(), bS = S.slice(), sG = G.slice(), sS = S.slice();
    var R = function (n) { return Math.floor(rnd() * n); }, qui = function () { return rnd() < 0.03 ? -1 : R(N); };
    for (var it = 0; it < iters; it++) {
      var T = T0 * Math.pow(0.004, it / iters), r = rnd(), i, k, w, j, a, b, x;
      sG.set(G); sS.set(S);
      if (r < 0.28) { i = R(D); G[i] = m.NT > N && rnd() < 0.3 ? N + R(m.NT - N) : qui(); }
      else if (r < 0.46) { a = R(D); b = rnd() < 0.6 ? Math.min(D - 1, a + 1 + R(7)) : R(D); x = G[a]; G[a] = G[b]; G[b] = x; }
      else if (r < 0.62) { // deux internes échangent tout sur une ou plusieurs semaines
        a = R(N); b = R(N); w = R(W); var fin = Math.min(W, w + 1 + R(rnd() < 0.7 ? 1 : 5));
        for (; w < fin; w++) { j = m.w[w]; for (k = 0; k < 7; k++) { i = j[k]; if (i < 0) continue; if (G[i] === a) G[i] = b; else if (G[i] === b) G[i] = a; if (S[i] === a) S[i] = b; else if (S[i] === b) S[i] = a; } }
      } else if (r < 0.78) { // nouvel interne de semaine (avec son vendredi et son dimanche une fois sur deux)
        a = R(N); j = m.w[R(W)]; x = rnd() < 0.5; for (k = 0; k < 7; k++) { i = j[k]; if (i < 0) continue; if (m.trav[i] && !m.SB[a][i]) S[i] = a; if (x && (k === 4 || k === 6)) G[i] = a; }
      } else if (r < 0.88) { j = m.w[R(W)]; a = R(N); if (rnd() < 0.5) { if (j[1] >= 0) G[j[1]] = a; if (j[3] >= 0) G[j[3]] = a; } else { if (j[0] >= 0) G[j[0]] = a; if (j[2] >= 0) G[j[2]] = a; if (j[5] >= 0 && rnd() < 0.6) G[j[5]] = a; } }
      else if (r < 0.96) { i = R(D); if (m.trav[i]) S[i] = qui(); }
      else { var w1 = R(W), w2 = R(W); for (k = 0; k < 7; k++) { a = m.w[w1][k]; b = m.w[w2][k]; if (a < 0 || b < 0 || m.trav[a] !== m.trav[b]) continue; x = G[a]; G[a] = G[b]; G[b] = x; x = S[a]; S[a] = S[b]; S[b] = x; } }
      var n = coutDe(m, G, S);
      if (n <= cur || rnd() < Math.exp((cur - n) / T)) { cur = n; if (n < best - 1e-9) { best = n; bG.set(G); bS.set(S); } }
      else { G.set(sG); S.set(sS); }
    }
    return { G: bG, S: bS, k: best };
  }
  /** opts : duree (ms, 12 000 par défaut), seed, relances, iters. Renvoie { gardes: {date: [email]}, salle: {date: email} }. */
  function generer(cfg, emails, saisies, regles, opts) {
    opts = opts || {};
    var renf = cfg.renforts || [], reg = emails.filter(function (e) { return renf.indexOf(e) < 0; });
    if (!reg.length) throw new Error('Aucun interne inscrit pour l\'instant : envoie d\'abord le lien d\'invitation');
    emails = reg.concat(emails.filter(function (e) { return renf.indexOf(e) >= 0; }));
    var c = contexte(cfg, emails, saisies, regles), m = preparer(c), rnd = rng(opts.seed || 20270201), t0 = Date.now(), N = m.N, base = reg.map(function (e, i) { return i; }), dep = [];
    // meilleurs points de départ parmi les ordres possibles du roulement
    var nEss = N < 2 ? 1 : N < 4 ? 24 : 400;
    for (var a = 0; a < nEss; a++) { var st = roulement(m, melange(base, rnd), 0); st.k = coutDe(m, st.G, st.S); dep.push(st); }
    dep.sort(function (x, y) { return x.k - y.k; });
    var best = null, nR = opts.relances || 9, duree = opts.duree || 12000, iters = opts.iters || 160000;
    for (var r = 0; r < nR && (r === 0 || (Date.now() - t0) * (r + 1) / r < duree); r++) {
      var s = dep[Math.min(dep.length - 1, r)], res = recuit(m, { G: s.G.slice(), S: s.S.slice() }, rnd, iters, r % 2 ? 300 : 120);
      if (!best || res.k < best.k) best = res;
    }
    best = recuit(m, best, rnd, Math.round(iters / 2), 25);
    // sécurité : jamais d'affectation interdite, on préfère laisser le poste vide et le signaler
    var aff = { gardes: {}, salle: {} }, G = best.G, S = best.S;
    for (var i = 0; i < m.D; i++) { var e = G[i]; if (e >= 0 && (m.GB[e][i] || (i > 0 && G[i - 1] === e))) G[i] = -1; }
    for (i = 0; i < m.D; i++) { if (S[i] >= 0 && (m.SB[S[i]][i] || (i > 0 && G[i - 1] === S[i]))) S[i] = -1;
      aff.gardes[c.days[i]] = G[i] >= 0 ? [emails[G[i]]] : []; if (m.trav[i]) aff.salle[c.days[i]] = S[i] >= 0 ? emails[S[i]] : ''; }
    return aff;
  }

  // ---------- Contrôle des règles a posteriori ----------
  function controler(c, g, titulaire) {
    var out = [];
    c.R.forEach(function (r) {
      (r.qui === '*' ? c.emails : [r.qui]).forEach(function (e) {
        var bad = [], ds = c.days.filter(function (d) { return g[d] === e; }), sem = c.weeks.filter(function (w) { return titulaire[w.lundi] === e; }).map(function (w) { return w.lundi; }), cpt = {}, per = [];
        switch (r.type) {
          case 'max_gardes':
            if (r.unite === 'semaine' || r.unite === 'mois') { ds.forEach(function (d) { var p = r.unite === 'mois' ? d.slice(0, 7) + '-01' : lundi(d); cpt[p] = (cpt[p] || 0) + 1; }); for (var p in cpt) if (cpt[p] > r.n) bad.push(p); }
            else if (ds.length > r.n) bad.push(''); break;
          case 'min_gardes': if (ds.length < r.n) bad.push(''); break;
          case 'max_weekends': if (ds.filter(function (d) { return c.type[d] !== 'nuit'; }).length > r.n) bad.push(''); break;
          case 'ecart_min': for (var k = 1; k < ds.length; k++) if (c.idx[ds[k]] - c.idx[ds[k - 1]] < r.n) bad.push(ds[k]); break;
          case 'jours_interdits': bad = ds.filter(function (d) { return (r.jours || []).map(Number).indexOf(dow(d)) >= 0; }); break;
          case 'garde_imposee': if (c.idx[r.date] != null && g[r.date] !== e) bad.push(r.date); break;
          case 'pas_garde_date': if (g[r.date] === e) bad.push(r.date); break;
          case 'pas_garde_seminaire': bad = ds.filter(function (d) { return autourSeminaire(c, e, c.idx[d]); }); break;
          case 'pas_salle': bad = sem; break;
          case 'max_salle': if (sem.length > r.n) bad.push(''); break;
          case 'salle_semaine': if (c.idx[r.date] != null && sem.indexOf(lundi(r.date)) < 0) bad.push(lundi(r.date)); break;
          case 'pas_salle_debut': c.weeks.slice(0, r.n || 2).forEach(function (w) { if (sem.indexOf(w.lundi) >= 0) bad.push(w.lundi); }); break;
          case 'pas_salle_semaine': if (sem.indexOf(lundi(r.date)) >= 0) bad.push(lundi(r.date)); break;
          case 'off_semaine': case 'pas_off_debut': per = r.type === 'off_semaine' ? c.weeks.filter(function (w) { return w.lundi === lundi(r.date); }) : [c.weeks[0]];
            per.forEach(function (w) { if (w && (r.type === 'off_semaine') !== !!(c.libre && c.libre[e + '|' + w.lundi])) bad.push(w.lundi); }); break;
        }
        bad.forEach(function (d) { out.push({ regle: r, email: e, date: d, force: r.force === 'souple' ? 'souple' : 'dure' }); });
      });
    });
    return out;
  }

  /** Déduit la journée de chacun et les compteurs. aff = { gardes: {date: [email]}, salle: {date: email} } */
  function deriver(cfg, internes, saisies, aff, regles) {
    var emails = internes.map(function (i) { return i.email; }), c = contexte(cfg, emails, saisies, regles), nomDe = {}, g = {}, salle = {}, stats = {}, alertes = [], jours = [], titulaire = {};
    var renf = {}; internes.forEach(function (i) { nomDe[i.email] = i.nom; if (i.renfort) renf[i.email] = 1; });
    var reg = emails.filter(function (e) { return !renf[e]; }); // ceux du roulement : seuls comptés pour l'équilibre et les semaines off
    var nom = function (e) { return nomDe[e] || 'un interne retiré de la liste'; }, connu = function (e) { return e && nomDe[e] ? e : ''; };
    var alerte = function (d, t, msg) { alertes.push({ date: d, type: t, msg: msg }); };
    c.days.forEach(function (d) { g[d] = connu(((aff.gardes || {})[d] || [])[0]); if (isSalleDay(d, c.fer)) salle[d] = connu((aff.salle || {})[d]); });
    c.weeks.forEach(function (w) {
      var cnt = {}, t = '', m = 0; w.jours.forEach(function (d) { if (salle[d]) cnt[salle[d]] = (cnt[salle[d]] || 0) + 1; });
      for (var e in cnt) if (cnt[e] > m) { m = cnt[e]; t = e; }
      titulaire[w.lundi] = t;
    });
    // semaines entièrement libres (le lundi peut être un repos de garde)
    c.libre = {};
    reg.forEach(function (e) { c.weeks.forEach(function (w) { if (w.tous.length === 7 && w.tous.every(function (d) { return g[d] !== e && salle[d] !== e; })) c.libre[e + '|' + w.lundi] = 1; }); });
    emails.forEach(function (e) { stats[e] = { nuits: 0, samedis: 0, dimanches: 0, feries: 0, gardes: 0, charge: 0, semainesSalle: 0, joursSalle: 0, souhaits: 0, souhaitsOk: 0, eviter: 0, semOff: 0 }; });
    c.weeks.forEach(function (w) { var t = titulaire[w.lundi]; if (t) stats[t].semainesSalle++; emails.forEach(function (e) { if (c.libre[e + '|' + w.lundi]) stats[e].semOff++; }); });
    if (reg.length < 3) alerte('', 'trou', reg.length + ' interne(s) dans le roulement : il en faut au moins 3 pour couvrir la semaine et toutes les gardes avec le repos de sécurité');
    c.days.forEach(function (d, i) {
      var t = c.type[d], ge = g[d], veille = i > 0 ? g[c.days[i - 1]] : '', sd = salle[d], codes = {};
      if (!ge) alerte(d, 'trou', 'Garde non pourvue');
      if (sd === '') alerte(d, 'trou', 'Journée non pourvue');
      emails.forEach(function (e) {
        var s = statut(c.saisies, e, d), st = stats[e], enSalle = sd === e, enGarde = ge === e, jp = jourPris(c, e, d);
        if ((enGarde || enSalle) && renf[e] && !dispoRenfort(c, e, d)) alerte(d, 'conflit', nom(e) + ' (renfort) n\'est pas disponible ce jour-là');
        if (s === 'souhait' && !renf[e]) { st.souhaits++; if (enGarde) st.souhaitsOk++; }
        if (enGarde) {
          st.charge += poids(c.cfg, t); st.gardes++;
          if (t === 'nuit') st.nuits++; else if (c.fer.indexOf(d) >= 0) st.feries++; else if (t === 'samedi') st.samedis++; else st.dimanches++;
          if (s === 'eviter') st.eviter++;
          if (s === 'indispo' || (t !== 'nuit' && jp)) alerte(d, 'conflit', nom(e) + ' est de garde un jour où il ou elle est absent(e)');
          else if (s === 'pas_garde') alerte(d, 'conflit', nom(e) + ' est de garde un jour posé « Pas de garde »');
          if (veille === e) alerte(d, 'conflit', nom(e) + ' enchaîne deux gardes (pas de repos de sécurité)');
        }
        if (enSalle) {
          st.joursSalle++;
          if (veille === e) alerte(d, 'conflit', nom(e) + ' est de journée sur son repos de garde');
          if (jp) alerte(d, 'conflit', nom(e) + ' est de journée un jour où il ou elle n\'est pas disponible');
        }
        codes[e] = enSalle && enGarde ? 'SG' : enGarde ? 'G' : enSalle ? 'S' : veille === e ? 'R' : s === 'indispo' ? 'A' : c.libre[e + '|' + lundi(d)] ? 'O' : 'L';
      });
      var tit = sd != null ? titulaire[lundi(d)] : '';
      jours.push({ date: d, type: t, we: t !== 'nuit', garde: ge, salle: sd == null ? null : sd, remplacement: !!(sd && tit && sd !== tit), codes: codes });
    });
    // ce que le calcul a compris des commentaires et des remarques
    emails.forEach(function (e) {
      Object.keys(c.brut[e] || {}).sort().forEach(function (d) { var x = c.brut[e][d]; if (!x || !x.c || c.idx[d] == null) return; var q = expliquer(x.c);
        var l = lireCommentaire(x.c), w = lundi(d), suite = l.semaine ? (titulaire[w] === e ? ' : accordé' : ' : non accordé, les règles passent avant') : l.off ? (c.libre[e + '|' + w] ? ' : accordé' : ' : non accordé, les règles passent avant') : '';
        var pose = x.s && x.s !== 'dispo'; // un statut est déjà posé : le commentaire n'est qu'une précision
        alerte(d, q || pose ? 'info' : 'preference', 'Commentaire de ' + nom(e) + (q ? ' : ' + q + suite : pose ? ' : « ' + x.c + ' »' : ' non compris par le calcul, à vérifier : « ' + x.c + ' »')); });
      var n = (cfg.notes || {})[e]; if (!n) return; var r = lireRemarque(n, cfg);
      if (r.compris.length) alerte('', 'info', 'Remarques de ' + nom(e) + ' : ' + r.compris.join(' ; '));
      r.inconnus.forEach(function (p) { alerte('', 'preference', 'Remarque de ' + nom(e) + ' non comprise par le calcul, à vérifier : « ' + p + ' »'); });
    });
    c.weeks.forEach(function (w) {
      var t = titulaire[w.lundi], rem = t ? w.jours.filter(function (d) { return salle[d] && salle[d] !== t; }) : [];
      if (rem.length) alerte(w.lundi, 'info', 'Semaine de jour coupée : ' + nom(t) + ' est remplacé(e) ' + rem.map(function (d) { return 'le ' + frDate(d) + ' par ' + nom(salle[d]); }).join(' et '));
    });
    if (reg.length > 2) reg.forEach(function (e) { var der = -9; c.weeks.forEach(function (w, i) { if (titulaire[w.lundi] !== e) return;
      if (i - der < 3) alerte(w.lundi, 'regle', 'Semaines de jour rapprochées pour ' + nom(e) + ' (moins de 2 semaines entre les deux)'); der = i; }); });
    // Équilibre des internes « À l'équilibre », jugé sur le planning initial : les échanges faits ensuite ne comptent pas.
    var ini = aff.initial || aff, bilan = { fige: !!aff.initial, lignes: {}, ecarts: [] };
    reg.forEach(function (e) {
      var b = { nuits: 0, samedis: 0, dimFeries: 0, h24: 0, total: 0, semaines: 0, heures: 0 }, adj = 0;
      c.rp[e].forEach(function (r) { if (r.type === 'allege') adj += r.n > 0 ? r.n : 3; });
      c.days.forEach(function (d) { if ((((ini.gardes || {})[d]) || [])[0] === e) { var t = c.type[d]; b.total++; if (t === 'nuit') b.nuits++; else { b.h24++; if (t === 'samedi') b.samedis++; else b.dimFeries++; } b.heures += t === 'nuit' ? H_NUIT : H_24; } });
      c.weeks.forEach(function (w) { var n = 0; w.jours.forEach(function (d) { if ((ini.salle || {})[d] === e) n++; }); b.heures += n * H_JOUR; if (n * 2 > w.jours.length) b.semaines++; });
      b.parSemaine = b.heures / (c.days.length / 7); b.adj = adj; bilan.lignes[e] = b;
    });
    if (reg.length > 1) [['nuits', 'nuits', 1], ['samedis', 'samedis', 0], ['dimFeries', 'dimanches et fériés', 0], ['h24', 'gardes de 24 h', 0], ['total', 'gardes au total', 1], ['semaines', 'semaines de jour', 0], ['parSemaine', 'heures par semaine en moyenne', H_NUIT * 7 / c.days.length]].forEach(function (x) {
      var v = reg.map(function (e) { return bilan.lignes[e][x[0]] + bilan.lignes[e].adj * x[2]; }), mx = Math.max.apply(null, v), mn = Math.min.apply(null, v), max = x[0] === 'parSemaine' ? 4 : 1;
      var ok = mx - mn <= max + 1e-9, f = function (e) { return Math.round(bilan.lignes[e][x[0]] * 10) / 10; };
      bilan.ecarts.push({ cle: x[0], ecart: mx - mn, ok: ok });
      if (!ok) { var a = reg[v.indexOf(mx)], b = reg[v.indexOf(mn)]; alerte('', 'regle', 'Équilibre non respecté : ' + nom(a) + ' ' + f(a) + ' ' + x[1] + ', ' + nom(b) + ' ' + f(b)); }
    });
    var cible = cibleOff(cfg, reg.length, c.weeks.length);
    reg.forEach(function (e) { if (stats[e].semOff < cible) alerte('', 'info', nom(e) + ' : ' + stats[e].semOff + ' semaine(s) off sur ' + cible + ' visées'); });
    emails.forEach(function (e) { if (!renf[e]) return; var n = c.days.filter(function (d) { return dispoRenfort(c, e, d); }).length;
      alerte('', 'info', nom(e) + ' (renfort) : ' + stats[e].gardes + ' garde(s) pour ' + n + ' jour(s) de disponibilité' + (n ? '' : '. Aucune garde possible tant que ses disponibilités ne sont pas remplies')); });
    controler(c, g, titulaire).forEach(function (v) {
      alerte(v.date || '', v.force === 'souple' ? 'preference' : 'regle', (v.force === 'souple' ? 'Préférence non respectée : ' : 'Règle non respectée : ') + decrire(v.regle, nom) + (v.regle.qui === '*' ? ' (' + nom(v.email) + ')' : ''));
    });
    var rang = { trou: 0, conflit: 1, regle: 2, preference: 3, info: 4 };
    alertes = alertes.map(function (a, i) { return [a, i]; }).sort(function (a, b) { return rang[a[0].type] - rang[b[0].type] || a[1] - b[1]; }).map(function (x) { return x[0]; });
    return { jours: jours, stats: stats, alertes: alertes, titulaires: titulaire, equilibre: bilan };
  }

  // ---------- Échanges entre internes ----------
  // ex = { de, a, date1, poste1, date2?, poste2? } ; poste = GARDE | SALLE
  function copieAff(aff) { return JSON.parse(JSON.stringify({ gardes: aff.gardes || {}, salle: aff.salle || {}, initial: aff.initial })); }
  function tient(aff, e, date, poste) { return poste === 'GARDE' ? (aff.gardes[date] || [])[0] === e : poste === 'SALLE' ? aff.salle[date] === e : false; }
  function transferer(aff, date, poste, a) { if (poste === 'GARDE') aff.gardes[date] = [a]; else if (poste === 'SALLE') aff.salle[date] = a; }
  function appliquerEchange(aff, ex) {
    var n = copieAff(aff);
    if (!tient(n, ex.de, ex.date1, ex.poste1)) throw new Error('Le poste proposé a déjà changé');
    if (ex.date2 && !tient(n, ex.a, ex.date2, ex.poste2)) throw new Error('Le poste demandé en échange a déjà changé');
    transferer(n, ex.date1, ex.poste1, ex.a);
    if (ex.date2) transferer(n, ex.date2, ex.poste2, ex.de);
    return n;
  }
  /** Planning initial : suit les corrections de l'administrateur tant que le planning n'est pas montré aux internes, puis ne bouge plus. */
  function figer(aff, publie) { if (!publie || !aff.initial) aff.initial = JSON.parse(JSON.stringify({ gardes: aff.gardes, salle: aff.salle })); return aff; }
  /** Conflits créés par un échange (absent, deux gardes d'affilée, journée le lendemain d'une garde…) */
  function conflitsEchange(cfg, internes, saisies, avant, apres, regles) {
    var cle = function (a) { return a.date + '|' + a.msg; }, deja = {};
    deriver(cfg, internes, saisies, avant, regles).alertes.forEach(function (a) { deja[cle(a)] = 1; });
    return deriver(cfg, internes, saisies, apres, regles).alertes.filter(function (a) { return a.type === 'conflit' && !deja[cle(a)]; });
  }

  return {
    figer: figer, appliquerEchange: appliquerEchange, conflitsEchange: conflitsEchange, tient: tient,
    MOTEUR: MOTEUR, lireCommentaire: lireCommentaire, expliquer: expliquer, lireRemarque: lireRemarque, listDays: listDays, addDays: addDays, dow: dow, lundi: lundi, isWE: isWE, feries: feries, dayType: dayType, isSalleDay: isSalleDay,
    TYPES: TYPES, RULE_TYPES: RULE_TYPES, decrire: decrire, generer: generer, deriver: deriver, statut: statut
  };
})();
 
 
 
// ---------- Installation ----------
function setup() {
  const ss = ss_();
  const mk = (name, headers) => {
    let sh = ss.getSheetByName(name);
    if (!sh) sh = ss.insertSheet(name);
    if (sh.getLastRow() === 0) {
      sh.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold');
      sh.setFrozenRows(1);
    }
    return sh;
  };
  const cfg = mk(T.CONFIG, ['Clé', 'Valeur']);
  cfg.getRange('B:B').setNumberFormat('@');
  if (cfg.getLastRow() < 2) cfg.getRange(2, 1, CONFIG_KEYS.length, 2).setValues(CONFIG_KEYS.map(k => [k, DEFAULT_CONFIG[k]]));
  const int = mk(T.INTERNES, ['Email', 'Nom', 'Rôle (interne / renfort / admin / admin renfort / admin hors planning)', 'Couleur']);
  if (int.getLastRow() < 2) int.appendRow([Session.getEffectiveUser().getEmail(), 'Administrateur', 'admin renfort', '#4b5bd6']);
  const sai = mk(T.SAISIES, ['Email', 'Date', 'Statut', 'Commentaire', 'Mis à jour']);
  sai.getRange('B:B').setNumberFormat('@'); sai.getRange('D:D').setNumberFormat('@');
  mk(T.REGLES, ['Id', 'Type', 'Interne', 'Paramètres (JSON)', 'Force', 'Actif', 'Description']);
  mk(T.ECHANGES, ECH_COLS);
  mk(T.AFFECT, ['Date', 'Poste', 'Email', 'Source']).getRange('A:A').setNumberFormat('@');
  mk(T.PLANNING, ['Date']);
  mk(T.COMPTEURS, ['Interne']);
  const def = ss.getSheetByName('Feuille 1') || ss.getSheetByName('Sheet1');
  if (def && ss.getSheets().length > 1 && def.getLastRow() === 0) ss.deleteSheet(def);
}
 
// ---------- Point d'entrée HTTP ----------
function doGet() { return json_({ ok: true, app: 'planning-pediatrie' }); }
 
function doPost(e) {
  try {
    const req = JSON.parse(e.postData.contents);
    if (req.action === 'logout') { finSession_(req.session); return json_({ ok: true, data: true }); }
    // Session longue : après la première connexion Google, l'appli envoie sa session au lieu du jeton Google (qui expire au bout d'1 h).
    let user, nouvelleSession = null;
    if (req.session) user = sessionAuth_(req.session);
    else { user = auth_(req.token, req.invite); nouvelleSession = nouvelleSession_(user.email); }
    const d = req.data || {};
    let out;
    switch (req.action) {
      case 'init': out = init_(user); break;
      case 'saveSaisies': out = saveSaisies_(d, user); break;
      case 'getPlanning': out = getPlanning_(user); break;
      case 'adminOverview': admin_(user); out = overview_(); break;
      case 'adminSaveConfig': admin_(user); out = saveConfig_(d); break;
      case 'adminSaveInternes': admin_(user); out = saveInternes_(d, user); break;
      case 'echanges': out = echanges_(user); break;
      case 'echangeProposer': out = echangeProposer_(d, user); break;
      case 'echangeRepondre': out = echangeRepondre_(d, user); break;
      case 'echangeAnnuler': out = echangeAnnuler_(d, user); break;
      case 'adminNouveauLien': admin_(user); out = nouveauCode_(); break;
      case 'adminSaveRegles': admin_(user); out = saveRegles_(d); break;
      case 'adminGenerate': admin_(user); out = generate_(d); break;
      case 'adminSavePlanning': admin_(user); out = savePlanning_(d); break;
      case 'adminSetJour': admin_(user); out = setJour_(d); break;
      default: throw new Error('Action inconnue');
    }
    return json_({ ok: true, data: out, session: nouvelleSession });
  } catch (err) {
    return json_({ ok: false, error: String(err && err.message || err) });
  }
}
 
function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
 
// ---------- Sécurité ----------
// Sessions longues (180 jours, prolongées à l'usage) gardées dans les propriétés du script, jamais dans le Sheet.
const SESSION_JOURS = 180;
function cleSession_(t) { return 'sess_' + Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(t))).slice(0, 43); }
function nouvelleSession_(email) {
  const t = Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '');
  const props = PropertiesService.getScriptProperties();
  props.setProperty(cleSession_(t), JSON.stringify({ email: email, exp: Date.now() + SESSION_JOURS * 864e5 }));
  try { const all = props.getProperties(), now = Date.now(); Object.keys(all).forEach(k => { if (k.indexOf('sess_') === 0) { let s = null; try { s = JSON.parse(all[k]); } catch (e) {} if (!s || s.exp < now) props.deleteProperty(k); } }); } catch (e) {}
  return t;
}
function sessionAuth_(t) {
  const props = PropertiesService.getScriptProperties(), k = cleSession_(t);
  let s = null; try { s = JSON.parse(props.getProperty(k) || 'null'); } catch (e) {}
  if (!s || s.exp < Date.now()) { if (s) props.deleteProperty(k); throw new Error('AUTH: session expirée, reconnecte-toi'); }
  if (s.exp - Date.now() < (SESSION_JOURS - 30) * 864e5) { s.exp = Date.now() + SESSION_JOURS * 864e5; props.setProperty(k, JSON.stringify(s)); }
  const u = internes_().find(i => i.email === s.email);
  if (!u) { props.deleteProperty(k); throw new Error('AUTH: ' + s.email + " n'a plus accès à l'appli."); }
  return u;
}
function finSession_(t) { if (t) PropertiesService.getScriptProperties().deleteProperty(cleSession_(t)); }
const COULEURS = ['#d1495b', '#2f9e75', '#e08e1b', '#8a5cc7', '#1f8fb4', '#b5527a', '#5a8f29', '#c0622f', '#3d6cb9', '#9c6b30'];
function auth_(token, invite) {
  if (!token) throw new Error('AUTH: non connecté');
  const cache = CacheService.getScriptCache();
  const key = 'tk2_' + Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, token)).slice(0, 43);
  let id = null; try { id = JSON.parse(cache.get(key) || 'null'); } catch (e) {}
  if (!id) {
    const r = UrlFetchApp.fetch('https://oauth2.googleapis.com/tokeninfo?id_token=' + encodeURIComponent(token), { muteHttpExceptions: true });
    if (r.getResponseCode() !== 200) throw new Error('AUTH: session expirée, reconnecte-toi');
    const p = JSON.parse(r.getContentText());
    const cid = config_().clientId || CLIENT_ID;
    if (p.aud !== cid) throw new Error('AUTH: application non reconnue');
    if (String(p.email_verified) !== 'true') throw new Error('AUTH: adresse e-mail non vérifiée');
    id = { email: String(p.email).toLowerCase(), nom: String(p.given_name || p.name || '').trim() };
    const ttl = Math.max(60, Math.min(21600, Number(p.exp) - Math.floor(Date.now() / 1000) - 30));
    cache.put(key, JSON.stringify(id), ttl);
  }
  let u = internes_().find(i => i.email === id.email);
  if (u) return u;
  // Inscription automatique par lien d'invitation
  const cfg = config_();
  if (cfg.inscriptionLien !== 'non' && cfg.codeInvitation && invite && String(invite) === cfg.codeInvitation) {
    const lock = LockService.getScriptLock(); lock.waitLock(20000);
    try {
      const list = internes_();
      u = list.find(i => i.email === id.email);
      if (u) return u;
      u = { email: id.email, nom: id.nom || id.email.split('@')[0], role: 'interne', couleur: COULEURS[list.length % COULEURS.length] };
      sh_(T.INTERNES).appendRow([u.email, u.nom, u.role, u.couleur]);
      return u;
    } finally { lock.releaseLock(); }
  }
  throw new Error('AUTH: ' + id.email + " n'a pas encore accès. Ouvre l'appli avec le lien d'invitation envoyé par l'administrateur.");
}
function nouveauCode_() {
  const c = config_(); c.codeInvitation = Utilities.getUuid().replace(/-/g, '').slice(0, 12);
  writeConfig_(c);
  return c;
}
function admin_(u) { if (u.role !== 'admin') throw new Error('Réservé à l\'administrateur'); }
 
// ---------- Lecture / écriture Sheet ----------
function sh_(n) { return ss_().getSheetByName(n); }
function str_(v) { return v instanceof Date ? Utilities.formatDate(v, TZ, 'yyyy-MM-dd') : String(v == null ? '' : v).trim(); }
function rows_(n) { const s = sh_(n); return s.getLastRow() < 2 ? [] : s.getRange(2, 1, s.getLastRow() - 1, s.getLastColumn()).getValues(); }
// écrit d'abord les nouvelles lignes, puis efface seulement les lignes en trop
// (plus jamais de feuille vide si l'écriture échoue) ; chaque ligne est coupée à la bonne largeur.
function rewrite_(n, rows, width) {
  const s = sh_(n);
  rows = rows.map(r => { const o = r.slice(0, width); while (o.length < width) o.push(''); return o; });
  const old = Math.max(0, s.getLastRow() - 1);
  if (rows.length) s.getRange(2, 1, rows.length, width).setValues(rows);
  if (old > rows.length) s.getRange(rows.length + 2, 1, old - rows.length, Math.max(width, s.getLastColumn())).clearContent();
}
 
function config_() {
  const c = Object.assign({}, DEFAULT_CONFIG);
  rows_(T.CONFIG).forEach(r => { const k = str_(r[0]); if (k) c[k] = str_(r[1]); });
  return c;
}
// les clés ajoutées à la main dans l'onglet Config (ex. reposSurAbsence) sont conservées.
function writeConfig_(c) {
  const keys = CONFIG_KEYS.concat(Object.keys(c).filter(k => CONFIG_KEYS.indexOf(k) < 0));
  rewrite_(T.CONFIG, keys.map(k => [k, c[k]]), 2);
}
function internes_() {
  return rows_(T.INTERNES).map(r => ({
    email: str_(r[0]).toLowerCase(), nom: str_(r[1]) || str_(r[0]),
    role: str_(r[2]).toLowerCase().indexOf('admin') === 0 ? 'admin' : 'interne', hors: /hors/i.test(str_(r[2])), renfort: /renfort/i.test(str_(r[2])), couleur: str_(r[3]) || '#888888'
  })).filter(i => i.email);
}
// Ceux qui prennent des gardes : tous les inscrits, sauf un administrateur « hors planning ». Leur nombre n'est pas fixé.
function participants_() { return internes_().filter(i => !i.hors); }
// Réglages + remarques générales des internes (lues par le calcul).
function cfgCalc_(all) { return Object.assign({}, config_(), { notes: all.notes, renforts: internes_().filter(i => i.renfort).map(i => i.email) }); }
function saisiesAll_() {
  const out = {}, notes = {}, maj = {};
  rows_(T.SAISIES).forEach(r => {
    const e = str_(r[0]).toLowerCase(), d = str_(r[1]);
    if (!e || !d) return;
    if (d === 'NOTE') notes[e] = str_(r[3]);
    else (out[e] = out[e] || {})[d] = { s: str_(r[2]) || 'dispo', c: str_(r[3]) };
    const m = r[4] instanceof Date ? r[4].getTime() : 0;
    if (m > (maj[e] || 0)) maj[e] = m;
  });
  return { saisies: out, notes: notes, maj: maj };
}
// Onglet « Moteur » : importance de chaque règle du calcul (créé s'il n'existe pas).
function moteur_() {
  let sh = sh_(T.MOTEUR); const out = {};
  if (!sh) {
    sh = ss_().insertSheet(T.MOTEUR);
    const v = [['Règle', 'Importance (100 = normal)', 'Explication', 'Clé (ne pas modifier)']].concat(Engine.MOTEUR.map(x => [x[1], 100, x[2], x[0]]));
    sh.getRange(1, 1, v.length, 4).setValues(v); sh.setFrozenRows(1);
  }
  rows_(T.MOTEUR).forEach(r => { const k = str_(r[3]); if (k && str_(r[1]) !== '') out[k] = str_(r[1]); });
  return out;
}
 
// Onglet « Ajuster » : une ligne par jour, avec des noms. Toute modification faite ici est reprise par l'appli à l'ouverture suivante.
const AJ_COLS = ['Date', 'Jour', 'Semaine', 'Garde'];
function ajuster_(a) { // complète a (lu dans Affectations) avec l'onglet « Ajuster » ; renvoie true si quelque chose y a été changé à la main
  const sh = sh_(T.AJUSTER); if (!sh || sh.getLastRow() < 2) return false;
  const it = participants_(), cfg = config_(), fer = Engine.feries(cfg);
  const mail = v => { const t = str_(v).toLowerCase(); if (!t) return ''; const i = it.find(x => x.nom.toLowerCase() === t || x.email === t); return i ? i.email : null; };
  let change = false;
  rows_(T.AJUSTER).forEach(r => {
    const d = str_(r[0]); if (!/^\d{4}-\d{2}-\d{2}$/.test(d) || d < cfg.debut || d > cfg.fin) return;
    const g = mail(r[3]), s = mail(r[2]), g0 = (a.gardes[d] || [])[0] || '', s0 = a.salle[d] || '';
    if (g !== null && g !== g0) { change = true; a.gardes[d] = g ? [g] : []; }
    if (s !== null && s !== s0 && Engine.isSalleDay(d, fer)) { change = true; a.salle[d] = s; }
  });
  return change;
}
function writeAjuster_(a) {
  const cfg = config_(), it = participants_(), fer = Engine.feries(cfg), nom = e => (it.find(i => i.email === e) || { nom: e || '' }).nom;
  const J = ['dim.', 'lun.', 'mar.', 'mer.', 'jeu.', 'ven.', 'sam.'], M = ['janv.', 'févr.', 'mars', 'avr.', 'mai', 'juin', 'juil.', 'août', 'sept.', 'oct.', 'nov.', 'déc.'];
  const sh = sh_(T.AJUSTER) || ss_().insertSheet(T.AJUSTER), jours = Engine.listDays(cfg.debut, cfg.fin);
  const v = [AJ_COLS].concat(jours.map(d => [d, J[Engine.dow(d)] + ' ' + (+d.slice(8)) + ' ' + M[+d.slice(5, 7) - 1] + (fer.indexOf(d) >= 0 ? ' (férié)' : ''), nom(a.salle[d]), nom((a.gardes[d] || [])[0])]));
  sh.getRange('A:A').setNumberFormat('@');
  const old = sh.getLastRow();
  sh.getRange(1, 1, v.length, AJ_COLS.length).setValues(v);
  if (old > v.length) sh.getRange(v.length + 1, 1, old - v.length, AJ_COLS.length).clearContent();
  try { // mise en forme : listes de noms et couleur de chaque interne (sans effet sur les données)
    const noms = it.map(i => i.nom), n = jours.length, zone = sh.getRange(2, 3, n, 2);
    zone.setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(noms, true).setAllowInvalid(false).build());
    sh.setConditionalFormatRules(it.map(i => SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo(i.nom).setBackground(i.couleur).setFontColor('#ffffff').setRanges([zone]).build()));
    sh.getRange(1, 1, 1, AJ_COLS.length).setFontWeight('bold').setBackground('#1d1b16').setFontColor('#ffffff');
    sh.getRange(2, 1, n, 2).setBackgrounds(jours.map(d => { const w = Engine.isWE(d, fer) ? '#e9e6dd' : '#ffffff'; return [w, w]; }));
    sh.setFrozenRows(1); sh.setFrozenColumns(2); sh.autoResizeColumns(1, AJ_COLS.length);
  } catch (e) {}
}
// Si l'onglet « Ajuster » a été modifié à la main : on met à jour Affectations, Planning et Compteurs.
function synchro_() {
  try {
    if (!ajuster_(affBrut_())) return;
    const lock = LockService.getScriptLock(); lock.waitLock(20000);
    try { const a = affBrut_(); if (ajuster_(a)) writeAff_(a, 'sheet', true, true); } finally { lock.releaseLock(); }
  } catch (e) {}
}
function aff_() { const a = affBrut_(); ajuster_(a); return a; }
function affBrut_() {
  const a = { gardes: {}, salle: {} };
  rows_(T.AFFECT).forEach(r => {
    const d = str_(r[0]), poste = str_(r[1]), e = str_(r[2]).toLowerCase();
    if (!d) return;
    if (poste === 'GARDE') (a.gardes[d] = a.gardes[d] || []).push(e);
    else if (poste === 'SALLE') a.salle[d] = e;
    else if (poste === 'INITIAL GARDE') { a.initial = a.initial || { gardes: {}, salle: {} }; a.initial.gardes[d] = [e]; }
    else if (poste === 'INITIAL SEMAINE') { a.initial = a.initial || { gardes: {}, salle: {} }; a.initial.salle[d] = e; }
  });
  return a;
}
function regles_() {
  return rows_(T.REGLES).map(r => {
    let p = {}; try { p = JSON.parse(str_(r[3]) || '{}'); } catch (e) {}
    return Object.assign(p, { id: str_(r[0]), type: str_(r[1]), qui: str_(r[2]).toLowerCase() || '*', force: str_(r[4]) === 'souple' ? 'souple' : 'dure', actif: str_(r[5]) !== 'non' });
  }).filter(r => r.type);
}
 
// ---------- Actions ----------
function publicInternes_() { return internes_().map(i => ({ email: i.email, nom: i.nom, role: i.role, hors: i.hors, renfort: i.renfort, couleur: i.couleur })); }
 
function init_(u) {
  synchro_();
  const cfg = config_(), all = saisiesAll_();
  return {
    me: u, config: u.role === 'admin' ? cfg : Object.assign({}, cfg, { codeInvitation: '', clientId: '' }), internes: publicInternes_(),
    saisies: all.saisies[u.email] || {}, note: all.notes[u.email] || '',
    planning: (cfg.publie === 'oui' || u.role === 'admin') ? pourUtilisateur_(planningCalc_(), u) : null,
    regles: u.role === 'admin' ? regles_() : [],
    equipe: equipe_(all.saisies, cfg, u),
    echanges: echanges_(u)
  };
}
 
// Souhaits des autres internes visibles par tous, selon le réglage « visibilite » (non / absences / tout). Commentaires jamais partagés.
function equipe_(saisies, cfg, u) {
  if (cfg.visibilite === 'non') return null;
  const ok = cfg.visibilite === 'tout' ? ['souhait', 'eviter', 'pas_garde', 'indispo'] : ['indispo'];
  const out = {}, renf = internes_().filter(i => i.renfort).map(i => i.email); // disponibilités des renforts : utiles à tous pour les échanges
  Object.keys(saisies).forEach(e => {
    if (e === u.email) return;
    out[e] = {};
    Object.keys(saisies[e]).forEach(d => { const s = saisies[e][d].s; if (ok.indexOf(s) >= 0 || (s === 'souhait' && renf.indexOf(e) >= 0)) out[e][d] = { s: s }; });
  });
  return out;
}
 
// enregistrement des souhaits.
//  • Nouveau format : d.changes = { 'aaaa-mm-jj': {s, c} } → seuls les jours modifiés sont touchés
//    (un vieil onglet ouvert sur un autre appareil n'écrase plus rien d'autre).
//  • Ancien format (appli restée en cache) : d.saisies = tout → accepté, mais les jours hors période sont conservés.
//  • Les jours hors période ne sont plus jamais supprimés.
function saveSaisies_(d, u) {
  const cfg = config_();
  if (cfg.verrou === 'oui' && u.role !== 'admin') throw new Error('Les saisies sont verrouillées par l\'administrateur');
  const target = (u.role === 'admin' && d.email) ? String(d.email).toLowerCase() : u.email;
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const now = new Date();
    const all = rows_(T.SAISIES);
    const keep = all.filter(r => str_(r[0]).toLowerCase() !== target);
    const cur = {};
    let note = '', noteMaj = '';
    all.forEach(r => {
      if (str_(r[0]).toLowerCase() !== target) return;
      const date = str_(r[1]); if (!date) return;
      if (date === 'NOTE') { note = str_(r[3]); noteMaj = r[4]; }
      else cur[date] = [target, date, str_(r[2]) || 'dispo', str_(r[3]), r[4]];
    });
    const propre = v => { v = v || {}; return { s: STATUTS.indexOf(v.s) >= 0 ? v.s : 'dispo', c: String(v.c || '').slice(0, 300) }; };
    const okDate = date => /^\d{4}-\d{2}-\d{2}$/.test(date) && date >= cfg.debut && date <= cfg.fin;
    const poser = (date, v) => { if (v.s === 'dispo' && !v.c) delete cur[date]; else cur[date] = [target, date, v.s, v.c, now]; };
    if (d.changes && typeof d.changes === 'object') {
      Object.keys(d.changes).forEach(date => { if (okDate(date)) poser(date, propre(d.changes[date])); });
    } else if (d.saisies && typeof d.saisies === 'object') {
      Object.keys(cur).forEach(date => { if (okDate(date)) delete cur[date]; });
      Object.keys(d.saisies).forEach(date => { if (okDate(date)) poser(date, propre(d.saisies[date])); });
    }
    if (!d.changes || d.noteChanged) { note = String(d.note || '').slice(0, 2000); noteMaj = now; }
    const mine = Object.keys(cur).sort().map(k => cur[k]);
    mine.push([target, 'NOTE', '', note, noteMaj || now]);
    const sh = sh_(T.SAISIES);
    sh.getRange('B:B').setNumberFormat('@');
    sh.getRange('D:D').setNumberFormat('@'); // commentaires gardés tels quels (« 12/03 », « +1 »…)
    rewrite_(T.SAISIES, keep.concat(mine), 5);
  } finally { lock.releaseLock(); }
  return { saved: true, at: Date.now() };
}
 
// Les alertes (souhaits, commentaires des autres) sont réservées à l'administrateur.
function pourUtilisateur_(p, u) { return p && u.role !== 'admin' ? Object.assign({}, p, { alertes: [] }) : p; }
 
function getPlanning_(u) {
  synchro_();
  const cfg = config_();
  if (cfg.publie !== 'oui' && u.role !== 'admin') return null;
  return pourUtilisateur_(planningCalc_(), u);
}
 
function planningCalc_() {
  const all = saisiesAll_(), a = aff_();
  if (!Object.keys(a.gardes).length && !Object.keys(a.salle).length) return null;
  return Engine.deriver(cfgCalc_(all), participants_(), all.saisies, a, regles_());
}
 
function overview_() {
  const all = saisiesAll_();
  const cfg = config_().codeInvitation ? config_() : nouveauCode_();
  return { config: cfg, internes: publicInternes_(), saisies: all.saisies, notes: all.notes, maj: all.maj, regles: regles_(), moteur: moteur_() };
}
 
function saveConfig_(d) {
  const c = config_();
  CONFIG_KEYS.forEach(k => { if (d[k] != null) c[k] = String(d[k]).trim(); });
  if (!(c.debut <= c.fin)) throw new Error('La date de début doit précéder la date de fin');
  writeConfig_(c);
  return c;
}
 
// « Enregistrer la liste » ne retire plus un interne inscrit par le lien pendant que la page admin était ouverte.
function saveInternes_(d, u) {
  const list = (d.internes || []).map(i => ({
    email: String(i.email || '').trim().toLowerCase(), nom: String(i.nom || '').trim(),
    role: i.role === 'admin' ? 'admin' : 'interne', hors: i.role === 'admin' && !!i.hors, renfort: !!i.renfort && !i.hors, couleur: String(i.couleur || '#888888')
  })).filter(i => i.email);
  list.forEach(i => { if (!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(i.email)) throw new Error('Adresse invalide : ' + i.email); });
  if (!list.some(i => i.email === u.email && i.role === 'admin')) throw new Error('Tu ne peux pas retirer tes propres droits d\'administrateur');
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    if (Array.isArray(d.connus)) {
      const connus = d.connus.map(e => String(e).toLowerCase());
      internes_().forEach(i => { if (connus.indexOf(i.email) < 0 && !list.some(x => x.email === i.email)) list.push(i); });
    }
    rewrite_(T.INTERNES, list.map(i => [i.email, i.nom, i.hors ? 'admin hors planning' : i.renfort ? (i.role === 'admin' ? 'admin renfort' : 'renfort') : i.role, i.couleur]), 4);
  } finally { lock.releaseLock(); }
  return publicInternes_();
}
 
function saveRegles_(d) {
  const it = internes_(), nom = e => (it.find(i => i.email === e) || { nom: e }).nom;
  const rows = (d.regles || []).filter(r => r && Engine.RULE_TYPES[r.type]).map((r, k) => {
    const p = {}; ['n', 'unite', 'jours', 'date', 'texte'].forEach(f => { if (r[f] != null && r[f] !== '') p[f] = r[f]; });
    return [r.id || ('R' + Date.now() + k), r.type, r.qui || '*', JSON.stringify(p), r.force === 'souple' ? 'souple' : 'dure', r.actif === false ? 'non' : 'oui', Engine.decrire(r, nom)];
  });
  rewrite_(T.REGLES, rows, 7);
  return regles_();
}
 
// Calcul fait par le script (secours) : l'appli calcule normalement sur l'appareil de l'administrateur, puis envoie le résultat (savePlanning_).
function generate_(d) {
  const all = saisiesAll_(), cfg = Object.assign(cfgCalc_(all), { moteur: moteur_() });
  return enregistre_(Engine.generer(cfg, participants_().map(i => i.email), all.saisies, regles_(), { seed: d.seed, duree: 90000 }));
}
function savePlanning_(d) {
  const cfg = config_(), mails = participants_().map(i => i.email), x = d.aff || {}, a = { gardes: {}, salle: {} };
  const okD = j => /^\d{4}-\d{2}-\d{2}$/.test(j) && j >= cfg.debut && j <= cfg.fin, okE = e => mails.indexOf(e) >= 0;
  Object.keys(x.gardes || {}).filter(okD).forEach(j => { a.gardes[j] = (x.gardes[j] || []).filter(okE).slice(0, 1); });
  Object.keys(x.salle || {}).filter(okD).forEach(j => { a.salle[j] = okE(x.salle[j]) ? x.salle[j] : ''; });
  if (!Object.keys(a.gardes).length || !Object.keys(a.salle).length) throw new Error('Planning vide : rien n\'a été enregistré');
  return enregistre_(a);
}
function enregistre_(a) {
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    writeAff_(a, 'auto');
    echAll_().filter(x => x.statut === 'proposé').forEach(x => echSet_(x, 'expiré')); // nouveau planning : les anciennes propositions ne valent plus
  } finally { lock.releaseLock(); }
  return planningCalc_();
}
 
// Modification manuelle d'un jour : garde et/ou salle (éventuellement toute la semaine)
function setJour_(d) {
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try { modifierJour_(d); } finally { lock.releaseLock(); }
  return planningCalc_();
}
function modifierJour_(d) {
  const a = aff_(), src = aff_();
  if ('garde' in d) {
    const nv = String(d.garde || '').toLowerCase();
    a.gardes[d.date] = nv ? [nv] : [];
  }
  if ('salle' in d) {
    const cfg = config_(), fer = Engine.feries(cfg);
    const dates = d.salleSemaine ? [0, 1, 2, 3, 4].map(k => Engine.addDays(Engine.lundi(d.date), k)) : [d.date];
    dates.forEach(x => { if (Engine.isSalleDay(x, fer) && x >= cfg.debut && x <= cfg.fin) a.salle[x] = String(d.salle || '').toLowerCase(); });
  }
  writeAff_(a, 'manuel', src);
}
 
function writeAff_(a, source, avant, garderAjuster) {
  Engine.figer(a, source !== 'auto' && config_().publie === 'oui'); // planning initial, sur lequel l'équilibre est jugé
  const old = {};
  rows_(T.AFFECT).forEach(r => { old[str_(r[0]) + '|' + str_(r[1]) + '|' + str_(r[2]).toLowerCase()] = str_(r[3]); });
  const rows = [], src = (d, p, e) => avant ? (old[d + '|' + p + '|' + e] || source) : source;
  Object.keys(a.gardes).sort().forEach(d => (a.gardes[d] || []).forEach(e => { if (e) rows.push([d, 'GARDE', e, src(d, 'GARDE', e)]); }));
  Object.keys(a.salle).sort().forEach(d => { const e = a.salle[d]; if (e) rows.push([d, 'SALLE', e, src(d, 'SALLE', e)]); });
  Object.keys(a.initial.gardes).sort().forEach(d => { const e = (a.initial.gardes[d] || [])[0]; if (e) rows.push([d, 'INITIAL GARDE', e, 'initial']); });
  Object.keys(a.initial.salle).sort().forEach(d => { if (a.initial.salle[d]) rows.push([d, 'INITIAL SEMAINE', a.initial.salle[d], 'initial']); });
  rewrite_(T.AFFECT, rows, 4);
  if (!garderAjuster) writeAjuster_(a);
  writeReadable_();
}
 
// ---------- Onglets lisibles (Planning + Compteurs) ----------
function writeReadable_() {
  const p = planningCalc_(), it = participants_();
  const sp = sh_(T.PLANNING), sc = sh_(T.COMPTEURS);
  sp.clear(); sc.clear();
  if (!p) return;
  const J = ['dim.', 'lun.', 'mar.', 'mer.', 'jeu.', 'ven.', 'sam.'];
  const TYP = { nuit: 'Nuit', samedi: 'Samedi 24 h (astreinte + demi-garde + garde)', dimanche: 'Dimanche 24 h (jour + nuit)' };
  const fer = Engine.feries(config_());
  const LAB = { G: 'Garde', SG: 'Journée + nuit', O: 'Semaine off', R: 'Repos', S: 'Journée', A: 'Absent', L: '' };
  const BG = { G: '#3b78d8', SG: '#3b78d8', O: '#e6ecf4', R: '#eeeeee', S: '#e3a12f', A: '#fbe4e2', L: '#ffffff' };
  const FG = { G: '#ffffff', SG: '#ffffff', O: '#5b6b85', R: '#777777', S: '#ffffff', A: '#b3423c', L: '#999999' };
  const nom = e => (it.find(i => i.email === e) || { nom: e }).nom;
  const head = ['Date', 'Jour', 'Type de garde', 'Interne de semaine', 'Garde'].concat(it.map(i => i.nom));
  const vals = [head], bg = [head.map(() => '#1d1b16')], fg = [head.map(() => '#ffffff')];
  p.jours.forEach(j => {
    const dd = j.date.split('-'), w = j.we ? '#f4f3ef' : '#ffffff';
    const row = [dd[2] + '/' + dd[1] + '/' + dd[0], J[Engine.dow(j.date)], fer.indexOf(j.date) >= 0 ? 'Férié 24 h (jour + nuit)' : TYP[j.type],
      j.salle == null ? '' : (j.salle ? nom(j.salle) + (j.remplacement ? ' (remplacement)' : '') : '⚠ non pourvue'),
      j.garde ? nom(j.garde) : '⚠ non pourvue'];
    const b = [w, w, w, j.salle === '' ? '#f6d4d4' : (j.salle ? '#dff0e6' : w), j.garde ? '#eceefb' : '#f6d4d4'];
    const f = ['#1d1b16', '#1d1b16', '#1d1b16', '#1d1b16', '#1d1b16'];
    it.forEach(i => { const c = j.codes[i.email]; row.push(LAB[c]); b.push(c === 'L' ? w : BG[c]); f.push(FG[c]); });
    vals.push(row); bg.push(b); fg.push(f);
  });
  sp.getRange(1, 1, vals.length, head.length).setNumberFormat('@').setValues(vals).setBackgrounds(bg).setFontColors(fg).setHorizontalAlignment('center');
  sp.getRange(1, 1, 1, head.length).setFontWeight('bold');
  sp.setFrozenRows(1); sp.setFrozenColumns(5); sp.autoResizeColumns(1, head.length);
 
  const ch = ['Interne', 'Total gardes', 'Nuits (semaine)', 'Samedis 24 h', 'Dimanches 24 h', 'Fériés 24 h', 'Semaines off', 'Charge pondérée', 'Semaines de jour', 'Journées', 'Souhaits exaucés', 'Gardes « à éviter »'];
  const cv = [ch].concat(it.map(i => { const s = p.stats[i.email];
    return [i.nom, s.nuits + s.samedis + s.dimanches + (s.feries || 0), s.nuits, s.samedis, s.dimanches, s.feries || 0, s.semOff || 0, s.charge, s.semainesSalle, s.joursSalle, s.souhaitsOk + ' / ' + s.souhaits, s.eviter]; }));
  sc.getRange(1, 1, cv.length, ch.length).setValues(cv);
  sc.getRange(1, 1, 1, ch.length).setFontWeight('bold').setBackground('#1d1b16').setFontColor('#ffffff').setWrap(true);
  sc.setFrozenRows(1); sc.autoResizeColumns(1, ch.length);
}
 
// ---------- Échanges entre internes (autonomes, sans validation de l'administrateur) ----------
const ECH_COLS = ['Id', 'Créé le', 'De', 'À (* = tous)', 'Date proposée', 'Poste proposé', 'Date en échange', 'Poste en échange', 'Statut', 'Message', 'Réponse le', 'Pris par'];
function echSheet_() {
  let sh = sh_(T.ECHANGES);
  if (!sh) { sh = ss_().insertSheet(T.ECHANGES); sh.getRange(1, 1, 1, ECH_COLS.length).setValues([ECH_COLS]).setFontWeight('bold'); sh.setFrozenRows(1); sh.getRange('E:E').setNumberFormat('@'); sh.getRange('G:G').setNumberFormat('@'); }
  return sh;
}
function echAll_() {
  const sh = echSheet_();
  if (sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, ECH_COLS.length).getValues().map((r, k) => ({
    row: k + 2, id: str_(r[0]), cree: r[1] instanceof Date ? r[1].getTime() : 0, de: str_(r[2]).toLowerCase(), a: str_(r[3]).toLowerCase(),
    date1: str_(r[4]), poste1: str_(r[5]), date2: str_(r[6]), poste2: str_(r[7]), statut: str_(r[8]), message: str_(r[9]),
    repondu: r[10] instanceof Date ? r[10].getTime() : 0, pris: str_(r[11]).toLowerCase()
  })).filter(x => x.id);
}
function echSet_(ex, statut, pris) {
  const sh = echSheet_();
  sh.getRange(ex.row, 9).setValue(statut);
  sh.getRange(ex.row, 11).setValue(new Date());
  if (pris) sh.getRange(ex.row, 12).setValue(pris);
}
function echanges_(u) {
  const cfg = config_();
  if (cfg.publie !== 'oui' && u.role !== 'admin') return [];
  // Toute l'équipe voit les propositions ; le message reste réservé aux internes concernés.
  return echAll_()
    .map(x => { const o = Object.assign({}, x); delete o.row;
      if (!(u.role === 'admin' || x.de === u.email || x.a === u.email || x.a === '*' || x.pris === u.email)) o.message = '';
      return o; }).sort((a, b) => b.cree - a.cree);
}
function echangeProposer_(d, u) {
  const cfg = config_();
  if (cfg.publie !== 'oui' && u.role !== 'admin') throw new Error('Le planning n\'est pas encore publié');
  const it = internes_(), a = String(d.a || '').toLowerCase();
  if (a !== '*' && !it.some(i => i.email === a && !i.hors)) throw new Error('Destinataire inconnu');
  if (a === u.email) throw new Error('Choisis un autre interne');
  const aff = aff_();
  if (!Engine.tient(aff, u.email, d.date1, d.poste1)) throw new Error('Ce poste n\'est pas à toi');
  if (d.date2 && (a === '*' || !Engine.tient(aff, a, d.date2, d.poste2))) throw new Error('Le poste demandé en échange n\'est pas à ce collègue');
  if (echAll_().some(x => x.statut === 'proposé' && x.de === u.email && x.date1 === d.date1 && x.poste1 === d.poste1)) throw new Error('Tu as déjà une proposition en cours pour ce jour');
  // Contrôle immédiat : repos de garde et jours déjà posés (« Absent », « Pas de garde ») des deux internes
  if (a !== '*') {
    const all = saisiesAll_();
    const conf = Engine.conflitsEchange(cfgCalc_(all), participants_(), all.saisies, aff, Engine.appliquerEchange(aff, { de: u.email, a: a, date1: d.date1, poste1: d.poste1, date2: d.date2, poste2: d.poste2 }), regles_());
    if (conf.length) throw new Error('Échange impossible : ' + conf.map(c => c.msg + ' (' + c.date.split('-').reverse().slice(0, 2).join('/') + ')').join(' ; '));
  }
  const id = 'E' + Date.now().toString(36);
  echSheet_().appendRow([id, new Date(), u.email, a, d.date1, d.poste1, d.date2 || '', d.date2 ? d.poste2 : '', 'proposé', String(d.message || '').slice(0, 300), '', '']);
  return echanges_(u);
}
function echangeAnnuler_(d, u) {
  const ex = echAll_().find(x => x.id === d.id);
  if (!ex || ex.statut !== 'proposé') throw new Error('Proposition introuvable ou déjà traitée');
  if (ex.de !== u.email && u.role !== 'admin') throw new Error('Seul l\'auteur peut l\'annuler');
  echSet_(ex, 'annulé');
  return echanges_(u);
}
function echangeRepondre_(d, u) {
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const ex = echAll_().find(x => x.id === d.id);
    if (!ex || ex.statut !== 'proposé') throw new Error('Cette proposition n\'est plus disponible');
    if (ex.a !== u.email && !(ex.a === '*' && ex.de !== u.email)) throw new Error('Cette proposition ne t\'est pas destinée');
    if (d.accepter && u.hors) throw new Error('Tu es hors planning : tu ne peux pas prendre de garde');
    if (!d.accepter) { if (ex.a === '*') throw new Error('Ignore-la simplement'); echSet_(ex, 'refusé'); return { echanges: echanges_(u), planning: getPlanning_(u) }; }
    const it = participants_(), all = saisiesAll_(), cfg = cfgCalc_(all), regles = regles_(), avant = aff_();
    const e2 = Object.assign({}, ex, { a: u.email });
    let apres;
    try { apres = Engine.appliquerEchange(avant, e2); } catch (err) { echSet_(ex, 'expiré'); throw err; }
    const conf = Engine.conflitsEchange(cfg, it, all.saisies, avant, apres, regles);
    if (conf.length && !(d.forcer && u.role === 'admin')) {
      throw new Error('Échange impossible : ' + conf.map(c => c.msg + ' (' + c.date.split('-').reverse().slice(0, 2).join('/') + ')').join(' ; '));
    }
    writeAff_(apres, 'echange ' + ex.id, avant);
    echSet_(ex, 'accepté', u.email);
    return { echanges: echanges_(u), planning: getPlanning_(u) };
  } finally { lock.releaseLock(); }
}
 
// ---------- Entretien (à exécuter à la main si besoin) ----------
function reparerFormats() {
  const sh = sh_(T.SAISIES);
  sh.getRange('B:B').setNumberFormat('@');
  sh.getRange('D:D').setNumberFormat('@');
  sauvegarderSaisies();
}
 
// ---------- Sauvegarde automatique des saisies ----------
// Copie l'onglet « Saisies » dans un onglet masqué « Sauv. Saisies aaaa-mm-jj » ; garde les 14 dernières.
// Pour restaurer : clic droit sur la barre des onglets > Afficher, puis recopier le contenu dans « Saisies ».
function sauvegarderSaisies() {
  const ss = ss_(), src = ss.getSheetByName(T.SAISIES);
  if (!src || src.getLastRow() < 2) return;
  const nom = 'Sauv. Saisies ' + Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd');
  const deja = ss.getSheetByName(nom); if (deja) ss.deleteSheet(deja);
  const copie = src.copyTo(ss).setName(nom);
  copie.hideSheet();
  const sauv = ss.getSheets().filter(s => s.getName().indexOf('Sauv. Saisies ') === 0).map(s => s.getName()).sort();
  sauv.slice(0, Math.max(0, sauv.length - 14)).forEach(n => ss.deleteSheet(ss.getSheetByName(n)));
}
function installerSauvegardeQuotidienne() {
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'sauvegarderSaisies').forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('sauvegarderSaisies').timeBased().everyDays(1).atHour(3).inTimezone(TZ).create();
  sauvegarderSaisies();
}
 