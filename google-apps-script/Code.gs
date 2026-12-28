/**
 * Tableau de bord Gleyzes / LPB — Google Apps Script
 * ===================================================
 * Script lié au Google Sheet « TABLEAU DE BORD ENTREPRISE ».
 *
 *  - installer()                : crée/complète les onglets et les paramètres (sans rien effacer).
 *  - doGet()                    : sert le site interactif (Dashboard.html).
 *  - getDonnees()               : renvoie toutes les données au site.
 *  - ajouterSaisie(type, objet) : ajoute une livraison / un plein / une absence / des heures / une facture.
 *  - majFacture(numero, action) : marque une facture « payée » ou « relancée » depuis le site.
 *  - verifierAlertes()          : calcule les alertes et envoie le mail (déclencheur quotidien).
 *  - importerFinances()         : importe FINANCES_EXPORT.csv (produit par exporter_finances_csv.py).
 *
 * Si PARAMETRES > ID_CLASSEUR_ECHEANCES contient le lien du Google Sheet « Échéances flotte », ses onglets
 * « Toutes les échéances », « CONGES… » et « Pense-bête mensuel » sont lus directement (rien n'est recopié).
 * De même pour ID_PLANNING_INTER, ID_PLANNING_CARBURANT (un onglet par mois, une ligne par tournée/livraison)
 * et ID_LITRAGES (un onglet par véhicule, km début / km fin / litres par semaine).
 *
 * Principe repris de maj_mensuelle_flotte.py : ne jamais inventer un 0.
 * Une cellule vide reste vide et s'affiche « N/D » sur le site.
 */

// ---------------------------------------------------------------------------
// Structure du classeur
// ---------------------------------------------------------------------------
var FEUILLES = {
  PARAMETRES: ['Paramètre', 'Valeur', 'Description'],
  FINANCES: ['Mois', 'Camion_ID', 'Société', 'CA', 'KM', 'Carburant', 'Peages', 'Salaires',
             'Entretien', 'Charges_Fixes', 'Charges_Mutualisees'],
  FLOTTE: ['Camion_ID', 'Société', 'Marque_Modele', 'Chauffeur_Attitre', 'Prochain_CT',
           'Prochain_Entretien', 'Echeance_Assurance', 'Controle_Tachygraphe', 'Actif', 'Remarques',
           'Activite', 'Statut', 'Indisponible_Jusqu_Au', 'Type'],
  SALARIES: ['Nom', 'Prénom', 'Société', 'Poste', 'Fin_Validite_Permis', 'Fin_FIMO_FCO',
             'Prochaine_Visite_Medicale', 'Fin_Carte_Conducteur', 'Formation_A_Prevoir',
             'Date_Formation', 'Actif', 'Remarques'],
  ABSENCES: ['Salarié', 'Type', 'Début', 'Fin', 'Remarque'],
  CARBURANT: ['Date', 'Camion_ID', 'Société', 'Litres', 'Montant_TTC', 'KM_Compteur', 'Lieu'],
  LIVRAISONS: ['Date', 'Camion_ID', 'Chauffeur', 'Client', 'Nb_Livraisons', 'CA_HT', 'Remarque', 'Nb_Retards'],
  FACTURES: ['N_Facture', 'Client', 'Date_Facture', 'Echeance', 'Montant_TTC', 'Statut', 'Date_Paiement',
             'Derniere_Relance', 'Remarque'],
  HEURES: ['Date', 'Salarié', 'Heures', 'Remarque'],
  CHARGES_MUTUALISEES: ['Poste', 'Société', 'Montant_Mensuel', 'Debut', 'Fin', 'Echeance'],
  PREFACTURES: ['N_Prefac', 'Date', 'Mois', 'Contrat', 'Societe', 'Type', 'Designation', 'Quantite', 'Unite', 'Prix_Unitaire', 'Montant_HT',
                'Date_Tournee', 'Tournee', 'KM', 'Livraisons', 'Total_HT', 'Depose_Le', 'Cours'],
  PEAGES: ['Mois', 'Quinzaine', 'Facture_Badge', 'Immatriculation', 'Date_Entree', 'Heure_Entree', 'Gare_Entree', 'Autoroute_Entree',
           'Date_Sortie', 'Heure_Sortie', 'Gare_Sortie', 'Autoroute_Sortie', 'Societe_Autoroute', 'KM', 'Montant_HT', 'Montant_TTC', 'Contrat', 'Rembourse', 'Depose_Le', 'Manuel', 'Societe_Releve', 'Garder'],
  PEAGES_REGLES: ['Type', 'Badge', 'Camion', 'Chauffeur', 'Contrat', 'Du', 'Au', 'Note', 'Modifie_Le'],
  INDEXATION: ['Mois', 'Type', 'Valeur', 'Modifie_Le'],
  PEAGES_BADGES: ['Mois', 'Badge', 'Camion_Reel', 'Du', 'Au', 'Commentaire', 'Documents', 'Modifie_Le'],
  BALANCE: ['Societe', 'Du', 'Au', 'Compte', 'Libelle', 'Debit', 'Credit', 'Poste', 'Camion', 'Importe_Le'],
  CORRESPONDANCES: ['Type', 'Sur_la_facture', 'Sur_le_planning', 'Remarque'],
  FACTURES_CLIENTS: ['N_Facture', 'Date_Facture', 'Mois', 'Societe', 'Client', 'Ref_Client', 'Activite', 'Nature', 'Lieu',
                     'Quantite', 'Prix_Unitaire', 'Montant_HT', 'Indexation_Pct', 'LVN', 'Date_LVN', 'Prefacture',
                     'Net_HT_Facture', 'Fichier', 'Depose_Le'],
  JOURNAL_ALERTES: ['Date_Envoi', 'Clé', 'Niveau', 'Message']
};

// Colonnes de date surveillées : [colonne, libellé affiché dans les alertes]
var ECHEANCES = {
  FLOTTE: [['Prochain_CT', 'Contrôle technique'], ['Prochain_Entretien', 'Entretien'],
           ['Echeance_Assurance', 'Assurance'], ['Controle_Tachygraphe', 'Contrôle chronotachygraphe']],
  SALARIES: [['Fin_Validite_Permis', 'Permis'], ['Fin_FIMO_FCO', 'FIMO / FCO'],
             ['Prochaine_Visite_Medicale', 'Visite médicale'], ['Fin_Carte_Conducteur', 'Carte conducteur'],
             ['Date_Formation', 'Formation']]
};

// Colonnes mises au format jj/mm/aaaa par installer()
var COLONNES_DATE = {
  FLOTTE: ['Prochain_CT', 'Prochain_Entretien', 'Echeance_Assurance', 'Controle_Tachygraphe', 'Indisponible_Jusqu_Au'],
  SALARIES: ['Fin_Validite_Permis', 'Fin_FIMO_FCO', 'Prochaine_Visite_Medicale', 'Fin_Carte_Conducteur', 'Date_Formation'],
  FACTURES: ['Date_Facture', 'Echeance', 'Date_Paiement', 'Derniere_Relance'],
  HEURES: ['Date'], LIVRAISONS: ['Date'], CARBURANT: ['Date'], ABSENCES: ['Début', 'Fin'], CHARGES_MUTUALISEES: ['Debut', 'Fin', 'Echeance']
};

var PARAMETRES_DEFAUT = [
  ['EMAIL_ALERTES', '', 'Adresse(s) qui reçoivent les alertes, séparées par des virgules'],
  ['ID_CLASSEUR_ECHEANCES', '', 'Lien du Google Sheet « Échéances flotte » : échéances, congés et pense-bête y sont lus directement'],
  ['ID_PLANNING_INTER', '', 'Lien du Google Sheet « Planning Inter (ITM) » : CA et tournées lus directement'],
  ['ID_PLANNING_CARBURANT', '', 'Lien du Google Sheet « Planning Carburant » : CA et livraisons lus directement'],
  ['ID_PLANNING_INTER_2027', '', 'Lien du Google Sheet « Planning Inter (ITM) 2027 » (lu en plus de ID_PLANNING_INTER)'],
  ['ID_PLANNING_CARBURANT_2027', '', 'Lien du Google Sheet « Planning Carburant 2027 » (lu en plus de ID_PLANNING_CARBURANT)'],
  ['ID_LITRAGES', '', 'Lien du Google Sheet « Litrages véhicules » : consommation par semaine lue directement'],
  ['PEAGES_HEURE_NUIT', '06:00', 'Péages : un trajet avant cette heure, avant de repasser au dépôt, finit la tournée de nuit de la veille'],
  ['PEAGES_GARES_DEPART', 'ORANGE', 'Péages : gare(s) de départ des tournées (séparées par des virgules) ; plusieurs tournées le même jour sont séparées à chaque départ'],
  ['ID_PAIE_GLEYZES', '', 'Lien du Google Sheet « PAIE GLEYZES » (un onglet par mois : NOVEMBRE 2026…)'],
  ['ID_PAIE_LPB', '', 'Lien du Google Sheet « PAIE LPB » (un onglet par mois)'],
  ['ID_LITRAGES_2027', '', 'Lien du Google Sheet « Litrages véhicules 2027 » (lu en plus de ID_LITRAGES)'],
  ['SEUIL_HAUSSE_CONSO_PCT', 15, 'Alerte si la consommation récente dépasse de ce % la moyenne habituelle du camion'],
  ['JOUR_CONTROLE_FACTURES', 7, 'À partir de ce jour du mois, une livraison du mois précédent sans facture déposée est signalée'],
  ['JOURS_MOIS_PRECEDENT', 10, 'Pendant ces premiers jours du mois, les alertes des plannings portent aussi sur le mois précédent (ensuite : mois en cours seulement)'],
  ['NB_SEMAINES_CONSO', 2, 'Nombre de dernières semaines regroupées pour juger la consommation (1 = très réactif mais beaucoup de fausses alertes)'],
  ['JOURS_PREAVIS', 30, 'Une échéance passe « à prévoir » ce nombre de jours avant la date'],
  ['JOURS_URGENT', 7, 'Une échéance passe « urgente » ce nombre de jours avant la date'],
  ['SEUIL_MARGE_PCT', 5, 'Alerte si la marge d\'un camion sur le dernier mois est sous ce % (négatif = urgent)'],
  ['SEUIL_CONSO_L100', 38, 'Alerte si la consommation d\'un camion dépasse ce nombre de L/100 km (90 derniers jours)'],
  ['CLIENT_TD', '', 'Facture TD : nom et adresse du client (une ligne par ligne de l\'adresse, séparées par « / »)'],
  ['REF_CLIENT_TD', '', 'Facture TD : référence client'],
  ['ID_FACTURE_SCAPED', '', 'Lien du Google Sheet des factures SCAPED (faites hors INFORCE) : un onglet par mois, préparé depuis le planning Carburant'],
  ['PREFIXE_PEAGES_REMBOURSES', '7531', 'Péages remboursés par Intermarché : contrats commençant par ce numéro (les autres, ex. 7539…, ne le sont pas)'],
  ['NOM_FICHIER_FINANCES', 'FINANCES_EXPORT.csv', 'Nom du fichier déposé dans Google Drive par exporter_finances_csv.py'],
  ['RECAP_HEBDO', 'OUI', 'OUI = un mail récapitulatif complet chaque lundi, même sans nouvelle alerte'],
  ['JOURS_RELANCE', 15, 'Une facture échue est « à relancer » si aucune relance depuis ce nombre de jours'],
  ['SEUIL_BAISSE_MARGE_PTS', 5, 'Alerte si la marge d\'une activité perd ce nombre de points par rapport aux 3 mois précédents'],
  ['SEUIL_RETARDS_PCT', 5, 'Alerte si le taux de livraisons en retard du mois dépasse ce % (à partir de 20 livraisons)']
];

// Saisies autorisées depuis le site (rien d'autre ne peut être écrit par le site)
var SAISIES = {
  LIVRAISONS: { obligatoires: ['Date', 'Camion_ID', 'Nb_Livraisons'], nombres: ['Nb_Livraisons', 'CA_HT', 'Nb_Retards'], dates: ['Date'] },
  HEURES: { obligatoires: ['Date', 'Salarié', 'Heures'], nombres: ['Heures'], dates: ['Date'] },
  FACTURES: { obligatoires: ['N_Facture', 'Client', 'Montant_TTC', 'Echeance'], nombres: ['Montant_TTC'], dates: ['Date_Facture', 'Echeance'] },
  CARBURANT: { obligatoires: ['Date', 'Camion_ID', 'Litres'], nombres: ['Litres', 'Montant_TTC', 'KM_Compteur'], dates: ['Date'] },
  ABSENCES: { obligatoires: ['Salarié', 'Type', 'Début'], nombres: [], dates: ['Début', 'Fin'] }
};

var FUSEAU = 'Europe/Paris';

// ---------------------------------------------------------------------------
// Menu et installation
// ---------------------------------------------------------------------------
function onOpen() {
  SpreadsheetApp.getUi().createMenu('Tableau de bord')
    .addItem('1. Installer / compléter les onglets', 'installer')
    .addItem('2. Activer les envois automatiques (chaque matin)', 'installerDeclencheurs')
    .addSeparator()
    .addItem('Importer les finances depuis Drive', 'importerFinancesManuel')
    .addItem('Vérifier les alertes et envoyer le mail maintenant', 'verifierAlertesManuel')
    .addItem('Remplir la colonne CAMION des plannings', 'preparerCamionsManuel')
    .addItem('Préparer la facture SCAPED du mois', 'factureScapedManuel')
    .addSeparator()
    .addItem('Planning Carburant : recalculer les onglets CA', 'reparerCAPlanningManuel')
    .addItem('Créer les plannings de l\'année prochaine', 'creerPlanningsAnneeSuivanteManuel')
    .addItem('Plannings de l\'année prochaine : tous les mois comme DECEMBRE', 'alignerPlanningsAnneeProchaine')
    .addItem('Créer le fichier Litrages de l\'année prochaine', 'creerLitragesAnneeSuivanteManuel')
    .addItem('Planning Inter : mois suivants identiques au modèle (copie d\'essai)', 'alignerPlanningInterEssai')
    .addItem('Planning Inter : mois suivants identiques au modèle (vrai fichier)', 'alignerPlanningInterReel')
    .addToUi();
}

function classeur_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (ss) return ss;
  var id = PropertiesService.getScriptProperties().getProperty('ID_CLASSEUR');
  if (!id) throw new Error('Classeur introuvable : lancez d\'abord « Installer / compléter les onglets ».');
  return SpreadsheetApp.openById(id);
}

/** Crée les onglets manquants et ajoute les colonnes manquantes, sans jamais effacer de données. */
function installer() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  PropertiesService.getScriptProperties().setProperty('ID_CLASSEUR', ss.getId());
  Object.keys(FEUILLES).forEach(function (nom) {
    var sh = ss.getSheetByName(nom) || ss.insertSheet(nom);
    var attendues = FEUILLES[nom];
    var actuelles = sh.getLastColumn() ? sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0] : [];
    var manquantes = attendues.filter(function (h) { return actuelles.indexOf(h) < 0; });
    if (manquantes.length) {
      var debut = actuelles.filter(String).length + 1;
      sh.getRange(1, debut, 1, manquantes.length).setValues([manquantes]);
    }
    sh.getRange(1, 1, 1, sh.getLastColumn()).setFontWeight('bold').setBackground('#e8eef7');
    sh.setFrozenRows(1);
  });
  console.log('Onglets vérifiés');
  var shCo = ss.getSheetByName('CORRESPONDANCES');
  if (shCo && shCo.getLastRow() < 2) {
    shCo.getRange(2, 1, 4, 4).setValues([
      ['CLIENT', 'TEO CARBURANT', 'SEB', 'Nom sur la facture INFORCE -> nom du client au planning'],
      ['CLIENT', 'THEVENIN & DUCROT', 'TD / BRIGNOLES', 'Client / lieu au planning (le lieu est facultatif)'],
      ['LIEU', 'VINEZAC', 'AUBENAS', 'Même lieu de livraison'],
      ['', '', '', '']]);
  }
  var shP = ss.getSheetByName('PARAMETRES');
  var existants = lireTable_(shP).map(function (l) { return l['Paramètre']; });
  var nouveauxP = PARAMETRES_DEFAUT.filter(function (p) { return existants.indexOf(p[0]) < 0; });
  if (nouveauxP.length) shP.getRange(shP.getLastRow() + 1, 1, nouveauxP.length, 3).setValues(nouveauxP);
  CACHE_PARAMS_ = null;
  if (!lireParametres_()['EMAIL_ALERTES']) {
    var moi = Session.getEffectiveUser().getEmail();
    if (moi) majParametre_('EMAIL_ALERTES', moi);
  }
  // Formats de date lisibles
  Object.keys(COLONNES_DATE).forEach(function (nom) {
    var sh = ss.getSheetByName(nom);
    var entetes = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
    COLONNES_DATE[nom].forEach(function (col) {
      var c = entetes.indexOf(col) + 1;
      if (c) sh.getRange(2, c, sh.getMaxRows() - 1, 1).setNumberFormat('dd/mm/yyyy');
    });
  });
  // Listes déroulantes pour limiter les fautes de frappe
  var listes = { FLOTTE: { Statut: ['Disponible', 'Atelier', 'Immobilisé', 'En attente de pièce'] },
                 FACTURES: { Statut: ['En attente', 'Payée', 'Litige'] } };
  Object.keys(listes).forEach(function (nom) {
    var sh = ss.getSheetByName(nom);
    var entetes = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
    Object.keys(listes[nom]).forEach(function (col) {
      var c = entetes.indexOf(col) + 1;
      if (c) sh.getRange(2, c, sh.getMaxRows() - 1, 1).setDataValidation(
        SpreadsheetApp.newDataValidation().requireValueInList(listes[nom][col], true).setAllowInvalid(true).build());
    });
  });
  console.log('Formats et listes déroulantes posés');
  var synchro = '';
  try {
    synchro = synchroniserReferentiels_(ss);
    console.log('Véhicules et chauffeurs synchronisés');
  } catch (e) {
    synchro = '\n\nTableau « Échéances flotte » illisible : ' + e.message;
  }
  // Vérifie chaque lien de fichier et l'indique clairement s'il ne fonctionne pas
  var liensOk = [];
  ['ID_PLANNING_INTER', 'ID_PLANNING_CARBURANT', 'ID_LITRAGES'].forEach(function (k) {
    try { var f = classeurParam_(ss, k); if (f) liensOk.push(f.getName()); }
    catch (e) { synchro += '\n\n⚠ ' + e.message; }
  });
  if (liensOk.length) synchro += '\n\nFichiers reliés : ' + liensOk.join(', ') + '.';
  if (lireParametres_(ss).ID_PLANNING_INTER || lireParametres_(ss).ID_PLANNING_CARBURANT) {
    synchro += '\n\nÉtape suivante : menu Tableau de bord > Remplir la colonne CAMION des plannings.';
  }
  try {
    SpreadsheetApp.getUi().alert('Onglets prêts.' + synchro + '\n\nComplétez FLOTTE (Société, Activite, Statut) et SALARIES (Société), puis activez les envois automatiques (menu Tableau de bord > 2).');
  } catch (e) { /* lancé hors interface */ }
}

/** Un déclencheur chaque matin vers 7h : import des finances puis alertes. */
function installerDeclencheurs() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'tacheQuotidienne') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('tacheQuotidienne').timeBased().everyDays(1).atHour(7).inTimezone(FUSEAU).create();
  try {
    SpreadsheetApp.getUi().alert('Envois automatiques activés : vérification chaque matin vers 7h.');
  } catch (e) { /* lancé hors interface */ }
}

function tacheQuotidienne() {
  try { importerFinances(false); } catch (e) { console.error('Import finances : ' + e); }
  try { preparerCamionsPlannings_(classeur_()); } catch (e) { console.error('Colonne CAMION : ' + e); }
  verifierAlertes(false);
}

// ---------------------------------------------------------------------------
// Site web
// ---------------------------------------------------------------------------
function doGet() {
  return HtmlService.createTemplateFromFile('Dashboard').evaluate()
    .setTitle('Tableau de bord Gleyzes / LPB')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.DEFAULT);
}

/**
 * Toutes les données du site en un seul appel. Pour que le site s'ouvre vite, le résultat est gardé en mémoire
 * (CacheService) et recalculé toutes les heures de 6 h à 20 h par un déclencheur (quota Google des déclencheurs) ; force = true (bouton Actualiser, après
 * un enregistrement) recalcule tout de suite.
 */
function getDonnees(force) {
  if (!force) {
    var dc = lireCacheDonnees_();
    if (dc) { dc.depuisCache = true; verifierDeclencheurCache_(); return dc; }
  }
  var d = calculerDonnees_();
  ecrireCacheDonnees_(d);
  verifierDeclencheurCache_();
  return d;
}

/** Après un dépôt ou une modification depuis le site : la prochaine ouverture relit tout. */
function invaliderCache_() { try { CacheService.getScriptCache().remove('DONNEES_NB'); } catch (e) { /* rien */ } }

/** Déclencheur toutes les heures : données recalculées d'avance (de 6 h à 20 h seulement). */
function rafraichirCacheDonnees() {
  var h = +Utilities.formatDate(new Date(), FUSEAU, 'H');
  if (h < 6 || h > 20) return;
  ecrireCacheDonnees_(calculerDonnees_());
}

function ecrireCacheDonnees_(d) {
  try {
    var b64 = Utilities.base64Encode(Utilities.gzip(Utilities.newBlob(JSON.stringify(d), 'application/json')).getBytes());
    var morceaux = {}, n = 0, T = 90000;
    for (var i = 0; i < b64.length; i += T) morceaux['DONNEES_' + (n++)] = b64.slice(i, i + T);
    morceaux.DONNEES_NB = String(n);
    CacheService.getScriptCache().putAll(morceaux, 21600);
  } catch (e) { console.warn('Cache des données : ' + e.message); }
}
function lireCacheDonnees_() {
  try {
    var c = CacheService.getScriptCache(), n = +(c.get('DONNEES_NB') || 0);
    if (!n) return null;
    var cles = []; for (var i = 0; i < n; i++) cles.push('DONNEES_' + i);
    var v = c.getAll(cles), b64 = '';
    for (i = 0; i < n; i++) { if (!v['DONNEES_' + i]) return null; b64 += v['DONNEES_' + i]; }
    var blob = Utilities.ungzip(Utilities.newBlob(Utilities.base64Decode(b64), 'application/x-gzip'));
    return JSON.parse(blob.getDataAsString());
  } catch (e) { console.warn('Lecture du cache : ' + e.message); return null; }
}
function verifierDeclencheurCache_() {
  var p = PropertiesService.getScriptProperties();
  if (p.getProperty('DECLENCHEUR_CACHE') === 'OK') return;
  try {
    var existe = ScriptApp.getProjectTriggers().some(function (t) { return t.getHandlerFunction() === 'rafraichirCacheDonnees'; });
    if (!existe) ScriptApp.newTrigger('rafraichirCacheDonnees').timeBased().everyHours(1).create();
    p.setProperty('DECLENCHEUR_CACHE', 'OK');
  } catch (e) { console.warn('Déclencheur du cache : ' + e.message); }
}

/** Calcul complet des données du site (dates converties en texte AAAA-MM-JJ). */
function calculerDonnees_() {
  var ss = classeur_();
  var d = {}, t0 = Date.now(), dernierT = t0, chronos = [];
  var etape = function (nom) { var t = Date.now(); chronos.push(nom + ' ' + ((t - dernierT) / 1000).toFixed(1) + ' s'); console.log('Chargement : ' + nom + ' ' + ((t - dernierT) / 1000).toFixed(1) + ' s (total ' + ((t - t0) / 1000).toFixed(0) + ' s)'); dernierT = t; };
  ['FINANCES', 'FLOTTE', 'SALARIES', 'ABSENCES', 'CARBURANT', 'LIVRAISONS', 'FACTURES', 'HEURES', 'CHARGES_MUTUALISEES', 'FACTURES_CLIENTS'].forEach(function (nom) {
    var sh = ss.getSheetByName(nom);
    d[nom] = (nom === 'FACTURES_CLIENTS' ? facturesClients_(ss) : sh ? lireTable_(sh) : []).map(serialiser_);
  });
  etape('onglets du classeur');
  var srcFin = finances_(ss);
  d.FINANCES = srcFin.lignes.map(serialiser_);
  d.financesCalculees = srcFin.calcule; d.financesMoisReels = srcFin.mois || {};
  d.FINANCES.forEach(function (l) { l.Mois = moisTexte_(l.Mois); });
  d.FLOTTE = d.FLOTTE.filter(estActif_);
  d.SALARIES = d.SALARIES.filter(estActif_);
  try {
    d.ECHEANCES = echeances_(ss).map(function (e) {
      return { categorie: e.categorie, domaine: e.domaine, nom: e.nom, document: e.document, periodicite: e.periodicite,
        echeance: e.date ? Utilities.formatDate(e.date, FUSEAU, 'yyyy-MM-dd') : '' };
    });
    d.ABSENCES = d.ABSENCES.concat(absencesExternes_(ss).map(serialiser_));
  } catch (e) {
    d.ECHEANCES = d.ECHEANCES || [];
    d.erreurEcheances = 'Tableau « Échéances flotte » illisible : ' + e.message;
  }
  etape('finances + échéances');
  d.erreurs = [];
  try {
    d.PLANNING = plannings_(ss).map(function (l) {
      var o = serialiser_(l);
      o.date = Utilities.formatDate(l.date, FUSEAU, 'yyyy-MM-dd');
      return o;
    });
  } catch (e) { d.PLANNING = []; d.erreurs.push('Plannings illisibles : ' + e.message); }
  etape('plannings Inter + Carburant');
  try {
    d.LITRAGES = litrages_(ss).map(function (l) {
      var o = serialiser_(l);
      o.fin = l.fin ? Utilities.formatDate(l.fin, FUSEAU, 'yyyy-MM-dd') : '';
      return o;
    });
  } catch (e) { d.LITRAGES = []; d.erreurs.push('Litrages illisibles : ' + e.message); }
  etape('litrages');
  var params = lireParametres_();
  d.parametres = {
    JOURS_PREAVIS: nombre_(params.JOURS_PREAVIS, 30),
    JOURS_URGENT: nombre_(params.JOURS_URGENT, 7),
    SEUIL_MARGE_PCT: nombre_(params.SEUIL_MARGE_PCT, 5),
    SEUIL_CONSO_L100: nombre_(params.SEUIL_CONSO_L100, 38),
    JOURS_RELANCE: nombre_(params.JOURS_RELANCE, 15),
    SEUIL_RETARDS_PCT: nombre_(params.SEUIL_RETARDS_PCT, 5),
    sourceEcheances: !!String(params.ID_CLASSEUR_ECHEANCES || '').trim(),
    sourceInter: !!String(params.ID_PLANNING_INTER || '').trim(),
    sourceCarburant: !!String(params.ID_PLANNING_CARBURANT || '').trim(),
    sourceLitrages: !!String(params.ID_LITRAGES || '').trim(),
    SEUIL_HAUSSE_CONSO_PCT: nombre_(params.SEUIL_HAUSSE_CONSO_PCT, 15),
    NB_SEMAINES_CONSO: Math.max(1, nombre_(params.NB_SEMAINES_CONSO, 2))
  };
  etape('paramètres');
  try { d.PREFACS = controlePrefacs_(ss, minuit_(new Date())).mois; } catch (e) { d.PREFACS = {}; d.erreurs.push('Préfacs Intermarché : ' + e.message); }
  etape('préfacs ITM');
  try { verifierRecalculPeages_(ss); } catch (e) { d.erreurs.push('Recalcul des péages : ' + e.message); }
  try { d.PEAGES_DETAIL = detailPeages_(ss); } catch (e) { d.PEAGES_DETAIL = {}; }
  try { d.PEAGES_BADGES = badgesMois_(ss); } catch (e) { d.PEAGES_BADGES = {}; }
  try { d.PEAGES_REGLES = reglesPeages_(ss); } catch (e) { d.PEAGES_REGLES = []; }
  try { d.INDEXATION = indexationGasoil_(ss); } catch (e) { d.INDEXATION = {}; }
  try { d.FACTURE_TD = infosFactureTD_(ss); } catch (e) { d.FACTURE_TD = {}; }
  try { d.FACTURE_SCAPED = infosFactureScaped_(); } catch (e) { d.FACTURE_SCAPED = {}; }
  try { d.PEAGES_RELEVES = relevesPeages_(ss); } catch (e) { d.PEAGES_RELEVES = []; }
  try { d.PEAGES_FICHIERS = fichiersPeages_(ss); } catch (e) { d.PEAGES_FICHIERS = []; }
  try { d.PEAGES_GARDES = gardesPeages_(); } catch (e) { d.PEAGES_GARDES = {}; }
  etape('péages (détail, badges, relevés)');
  try { d.PEAGES_CONTROLE = controlePeagesTournees_(ss); } catch (e) { d.PEAGES_CONTROLE = {}; d.erreurs.push('Contrôle péages : ' + e.message); }
  try { d.PEAGES = synthesePeages_(ss); } catch (e) { d.PEAGES = []; d.erreurs.push('Péages : ' + e.message); }
  etape('péages (contrôle, synthèse)');
  try { d.COMPTA = balances_(ss).map(syntheseBalance_); } catch (e) { d.COMPTA = []; d.erreurs.push('Balance comptable : ' + e.message); }
  d.CONTROLE = {};
  etape('comptabilité');
  d.alertes = calculerAlertes_(ss, new Date());
  etape('alertes');
  d.genereLe = Utilities.formatDate(new Date(), FUSEAU, "dd/MM/yyyy 'à' HH:mm");
  d.chronos = chronos;
  d.derniereImport = PropertiesService.getScriptProperties().getProperty('DERNIER_IMPORT_TEXTE') || '';
  return d;
}

/** Ajoute une ligne saisie depuis le site. Seuls LIVRAISONS, CARBURANT et ABSENCES sont autorisés. */
function ajouterSaisie(type, objet) {
  var regle = SAISIES[type];
  if (!regle) throw new Error('Saisie non autorisée : ' + type);
  regle.obligatoires.forEach(function (c) {
    if (objet[c] === undefined || objet[c] === null || String(objet[c]).trim() === '') {
      throw new Error('Champ obligatoire manquant : ' + c);
    }
  });
  var ligneObj = {};
  FEUILLES[type].forEach(function (c) {
    var v = objet[c];
    if (v === undefined || v === null || String(v).trim() === '') { ligneObj[c] = ''; return; }
    if (regle.nombres.indexOf(c) >= 0) {
      var n = nombre_(v, null);
      if (n === null || n < 0) throw new Error('Nombre invalide pour ' + c + ' : ' + v);
      ligneObj[c] = n;
    } else if (regle.dates.indexOf(c) >= 0) {
      var dt = dateDepuisTexte_(v);
      if (!dt) throw new Error('Date invalide pour ' + c + ' : ' + v);
      ligneObj[c] = dt;
    } else {
      // Empêche l'injection de formules dans le classeur
      ligneObj[c] = String(v).trim().replace(/^[=+\-@]/, "'$&").slice(0, 200);
    }
  });
  var ss = classeur_();
  if (type === 'LIVRAISONS' && ligneObj.Nb_Retards !== '' && ligneObj.Nb_Retards > ligneObj.Nb_Livraisons) {
    throw new Error('Plus de retards que de livraisons');
  }
  if (type === 'FACTURES') {
    if (!ligneObj.Statut) ligneObj.Statut = 'En attente';
    var existe = lireTable_(ss.getSheetByName('FACTURES')).some(function (l) { return String(l.N_Facture) === String(ligneObj.N_Facture); });
    if (existe) throw new Error('La facture ' + ligneObj.N_Facture + ' existe déjà');
  }
  if (type === 'CARBURANT' && !ligneObj['Société']) {
    var camion = lireTable_(ss.getSheetByName('FLOTTE')).filter(function (l) { return l.Camion_ID === ligneObj.Camion_ID; })[0];
    if (camion) ligneObj['Société'] = camion['Société'];
  }
  var verrou = LockService.getScriptLock();
  verrou.waitLock(10000);
  try {
    var sh = ss.getSheetByName(type);
    var conges = type === 'ABSENCES' ? ongletExterne_(ss, /CONGE/) : null;
    if (conges) {
      // Les absences vont dans l'onglet CONGES du tableau « Échéances flotte », là où elles sont déjà suivies
      var correspondance = { CHAUFFEUR: 'Salarié', SALARIE: 'Salarié', TYPE: 'Type', DEBUT: 'Début', FIN: 'Fin', COMMENTAIRE: 'Remarque', REMARQUE: 'Remarque' };
      var entetesC = conges.getRange(1, 1, 1, conges.getLastColumn()).getValues()[0];
      conges.appendRow(entetesC.map(function (h) { var k = correspondance[cle_(h)]; return k ? ligneObj[k] : ''; }));
      return true;
    }
    var entetes = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
    sh.appendRow(entetes.map(function (h) { return ligneObj.hasOwnProperty(h) ? ligneObj[h] : ''; }));
  } finally {
    verrou.releaseLock();
  }
  return true;
}

/**
 * Depuis le site (onglet Charges) : remplace tout le contenu de l'onglet CHARGES_MUTUALISEES par les lignes reçues.
 * Chaque ligne : { Poste, Société (Gleyzes / LPB), Montant_Mensuel, Debut, Fin } ; dates au format AAAA-MM-JJ ou vides.
 */
function enregistrerCharges(lignes) {
  if (!Array.isArray(lignes)) throw new Error('Données invalides');
  var propres = lignes.filter(function (l) {
    return String(l.Poste || '').trim() || nombre_(l.Montant_Mensuel, null) !== null;
  }).map(function (l, i) {
    var poste = String(l.Poste || '').trim().replace(/^[=+\-@]/, "'$&").slice(0, 120);
    if (!poste) throw new Error('Ligne ' + (i + 1) + ' : le poste est vide');
    var soc = cle_(l['Société']);
    soc = soc.indexOf('LPB') >= 0 ? 'LPB' : (soc.indexOf('GLEYZES') >= 0 ? 'GLEYZES' : '');
    if (!soc) throw new Error('Ligne « ' + poste + ' » : choisissez la société (Gleyzes ou LPB)');
    var montant = nombre_(l.Montant_Mensuel, null);
    if (montant === null || montant < 0) throw new Error('Ligne « ' + poste + ' » : montant invalide');
    var date = function (v, nom) {
      if (!String(v || '').trim()) return '';
      var d = dateDepuisTexte_(v);
      if (!d) throw new Error('Ligne « ' + poste + ' » : date de ' + nom + ' invalide');
      return d;
    };
    var debut = date(l.Debut, 'début'), fin = date(l.Fin, 'fin'), echeance = date(l.Echeance, 'échéance');
    if (debut && fin && fin < debut) throw new Error('Ligne « ' + poste + ' » : la fin est avant le début');
    return [poste, soc, montant, debut, fin, echeance];
  });
  var verrou = LockService.getScriptLock();
  verrou.waitLock(10000);
  try {
    var sh = classeur_().getSheetByName('CHARGES_MUTUALISEES');
    if (!sh) throw new Error('Onglet CHARGES_MUTUALISEES introuvable : lancez « Installer / compléter les onglets »');
    var entetes = FEUILLES.CHARGES_MUTUALISEES;
    sh.getRange(1, 1, 1, entetes.length).setValues([entetes]);
    if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, Math.max(entetes.length, sh.getLastColumn())).clearContent();
    if (propres.length) sh.getRange(2, 1, propres.length, entetes.length).setValues(propres);
  } finally {
    verrou.releaseLock();
  }
  return propres.length;
}

// ---------------------------------------------------------------------------
// Factures clients (PDF INFORCE) : dépôt, lecture, contrôle avec les plannings, indexation
// ---------------------------------------------------------------------------
var DOSSIER_FACTURES = 'Tableau de bord - Factures clients';

function dossierFactures_(mois) {
  var it = DriveApp.getFoldersByName(DOSSIER_FACTURES);
  var racine = it.hasNext() ? it.next() : DriveApp.createFolder(DOSSIER_FACTURES);
  if (!mois) return racine;
  var sous = racine.getFoldersByName(mois);
  return sous.hasNext() ? sous.next() : racine.createFolder(mois);
}

/**
 * Depuis le site : enregistre une facture lue dans le navigateur.
 * f = { numero, date (AAAA-MM-JJ), mois (AAAA-MM), societe, client, refClient, activite, prefacture, netHT,
 *       lignes: [{ nature, lieu, quantite, prix, montant, indexPct, lvn, dateLvn }] } ; pdfBase64 = le fichier.
 * Une facture déjà déposée (même numéro) est remplacée.
 */
function deposerFacture(f, pdfBase64, nomFichier) {
  invaliderCache_();   // les données gardées en mémoire ne sont plus à jour
  if (!f || !/^[A-Z]{1,3}\d{4,}$/.test(String(f.numero || ''))) throw new Error('Numéro de facture illisible');
  if (!/^\d{4}-\d{2}$/.test(String(f.mois || ''))) throw new Error('Mois de la facture illisible');
  if (!Array.isArray(f.lignes) || !f.lignes.length) throw new Error('Aucune ligne lue sur la facture ' + f.numero);
  var url = '';
  if (pdfBase64) {
    var blob = Utilities.newBlob(Utilities.base64Decode(pdfBase64), 'application/pdf', (nomFichier || f.numero + '.pdf'));
    var dossier = dossierFactures_(f.mois);
    var anciens = dossier.getFilesByName(blob.getName());
    while (anciens.hasNext()) anciens.next().setTrashed(true);
    url = dossier.createFile(blob).getUrl();
  }
  var propre = function (t) { return String(t || '').replace(/^[=+\-@]/, "'$&").slice(0, 200); };
  var maintenant = new Date();
  var lignes = f.lignes.map(function (l) {
    return [f.numero, dateDepuisTexte_(f.date) || '', f.mois, f.societe === 'LPB' ? 'LPB' : 'Gleyzes', propre(f.client), propre(f.refClient),
      f.activite === 'Inter' ? 'Inter' : 'Carburant', propre(l.nature), propre(l.lieu), nombre_(l.quantite, ''), nombre_(l.prix, ''),
      nombre_(l.montant, 0), nombre_(l.indexPct, ''), propre(l.lvn), propre(l.dateLvn), propre(f.prefacture), nombre_(f.netHT, ''), url, maintenant];
  });
  var verrou = LockService.getScriptLock();
  verrou.waitLock(15000);
  try {
    var sh = classeur_().getSheetByName('FACTURES_CLIENTS');
    if (!sh) throw new Error('Onglet FACTURES_CLIENTS introuvable : lancez « Installer / compléter les onglets »');
    supprimerLignesFacture_(sh, f.numero);
    sh.getRange(sh.getLastRow() + 1, 1, lignes.length, lignes[0].length).setValues(lignes);
  } finally {
    verrou.releaseLock();
  }
  return { numero: f.numero, lignes: lignes.length, url: url };
}

function supprimerLignesFacture_(sh, numero) {
  if (sh.getLastRow() < 2) return null;
  var v = sh.getRange(2, 1, sh.getLastRow() - 1, sh.getLastColumn()).getValues(), e = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
  var cf = e.indexOf('Fichier'), url = null;
  var garde = v.filter(function (l) { if (String(l[0]) === String(numero)) { url = url || l[cf]; return false; } return true; });
  if (garde.length === v.length) return null;
  sh.getRange(2, 1, v.length, v[0].length).clearContent();
  if (garde.length) sh.getRange(2, 1, garde.length, garde[0].length).setValues(garde);
  return url;
}

/** Depuis le site : supprime une facture déposée (lignes + PDF mis à la corbeille). */
function supprimerFactureClient(numero) {
  var verrou = LockService.getScriptLock();
  verrou.waitLock(15000);
  try {
    var url = supprimerLignesFacture_(classeur_().getSheetByName('FACTURES_CLIENTS'), numero);
    var id = url && (String(url).match(/[-\w]{25,}/) || [])[0];
    if (id) try { DriveApp.getFileById(id).setTrashed(true); } catch (e) { /* déjà supprimé */ }
    return !!url || true;
  } finally {
    verrou.releaseLock();
  }
}

/**
 * Depuis le site : texte d'un PDF scanné (sans texte), par la reconnaissance de caractères de Google Drive.
 * Nécessite le service avancé Drive (déclaré dans appsscript.json). Renvoie le texte, une ligne par ligne lue.
 */
function lireScanFacture(pdfBase64, nomFichier, typeMime) {
  if (typeof Drive === 'undefined') throw new Error('Lecture des scans indisponible : le service Drive n\'est pas activé (appsscript.json)');
  var mime = /^image\/(png|jpeg|gif|bmp|webp)$/.test(String(typeMime || '')) ? typeMime : 'application/pdf';   // PDF scanné ou capture d'écran
  var blob = Utilities.newBlob(Utilities.base64Decode(pdfBase64), mime, nomFichier || 'scan.pdf');
  var doc = Drive.Files.create({ name: 'OCR temporaire - ' + (nomFichier || 'scan'), mimeType: 'application/vnd.google-apps.document' },
    blob, { ocrLanguage: 'fr' });
  try {
    return DocumentApp.openById(doc.id).getBody().getText();
  } finally {
    try { Drive.Files.remove(doc.id); } catch (e) { try { DriveApp.getFileById(doc.id).setTrashed(true); } catch (e2) { /* rien */ } }
  }
}

function nomMois_(m) {
  var noms = ['janvier', 'février', 'mars', 'avril', 'mai', 'juin', 'juillet', 'août', 'septembre', 'octobre', 'novembre', 'décembre'];
  return noms[+m.slice(5, 7) - 1] + ' ' + m.slice(0, 4);
}

/** Même lieu (« ALES » et « LIDL ALES », « AIGUES MORTES ») : égalité ou inclusion de mots. */
function memeLieu_(a, b) {
  var x = cle_(a).replace(/[^A-Z0-9 ]/g, ' ').replace(/\s+/g, ' ').trim(), y = cle_(b).replace(/[^A-Z0-9 ]/g, ' ').replace(/\s+/g, ' ').trim();
  if (!x || !y) return false;
  return x === y || (' ' + y + ' ').indexOf(' ' + x + ' ') >= 0 || (' ' + x + ' ').indexOf(' ' + y + ' ') >= 0;
}

/** Jour et mois d'une date de LVN (« jj/mm » écrit tel quel, ou converti en date par Sheets). */
function jmLvn_(v) {
  if (v instanceof Date) return [v.getDate(), v.getMonth() + 1];
  var m = String(v || '').match(/^(\d{1,2})\/(\d{1,2})/); return m ? [+m[1], +m[2]] : null;
}

/** Lignes de FACTURES_CLIENTS ; le mois d'une facture est celui de la majorité de ses LVN quand elles y sont
 *  (facture à la quinzaine datée du début du mois suivant). */
function facturesClients_(ss) {
  var sh = ss.getSheetByName('FACTURES_CLIENTS');
  var fact = sh ? lireTable_(sh) : [], moisLvn = {};
  fact.forEach(function (l) {
    var jm = jmLvn_(l.Date_LVN), m = moisTexte_(l.Mois); if (!jm || !m) return;
    var an = +m.slice(0, 4) + (jm[1] - +m.slice(5, 7) > 6 ? -1 : jm[1] - +m.slice(5, 7) < -6 ? 1 : 0);
    var c = moisLvn[l.N_Facture] = moisLvn[l.N_Facture] || {}, k = an + '-' + ('0' + jm[1]).slice(-2); c[k] = (c[k] || 0) + 1;
  });
  fact.forEach(function (l) {
    var c = moisLvn[l.N_Facture]; if (c) l.Mois = Object.keys(c).sort(function (a, b) { return c[b] - c[a]; })[0];
  });
  return fact;
}

/**
 * Rapproche, mois par mois, les factures déposées (FACTURES_CLIENTS) et les plannings.
 * Mois contrôlés : ceux qui ont des factures déposées, plus le mois précédent à partir du JOUR_CONTROLE_FACTURES.
 * Renvoie { mois: { 'AAAA-MM': { carburant: [...], inter: [...], indexation: [...] } }, alertes: [...] }.
 */
var MEMO_CONTROLEFACTURES_ = {};
function controleFactures_(ss, jour0) {
  var cleMemo = String(jour0 && jour0.getTime ? jour0.getTime() : jour0);
  if (MEMO_CONTROLEFACTURES_[cleMemo]) return MEMO_CONTROLEFACTURES_[cleMemo];
  return (MEMO_CONTROLEFACTURES_[cleMemo] = controleFactures_Calcul_(ss, jour0));
}
function controleFactures_Calcul_(ss, jour0) {
  var p = lireParametres_(ss), jourCtrl = nombre_(p.JOUR_CONTROLE_FACTURES, 7);
  var fact = facturesClients_(ss);
  var pl = [];
  try { pl = plannings_(ss); } catch (e) { /* plannings non reliés */ }
  var moisCourant = Utilities.formatDate(jour0, FUSEAU, 'yyyy-MM');
  var prec = Utilities.formatDate(new Date(jour0.getFullYear(), jour0.getMonth() - 1, 1), FUSEAU, 'yyyy-MM');
  var jmLvn = jmLvn_;
  var aControler = {};
  fact.forEach(function (l) { var m = moisTexte_(l.Mois); if (m) aControler[m] = 1; });
  if (jour0.getDate() >= jourCtrl) aControler[prec] = 1;
  var res = {}, alertes = [], r2 = function (x) { return Math.round(x * 100) / 100; };
  // Correspondances déclarées (onglet CORRESPONDANCES) : nom client facture -> planning, lieux équivalents
  var corr = { clients: [], lieux: [] }, shC = ss.getSheetByName('CORRESPONDANCES');
  if (shC) lireTable_(shC).forEach(function (l) {
    var t = cle_(l.Type), f = String(l.Sur_la_facture || '').trim(), pl2 = String(l.Sur_le_planning || '').trim();
    if (!f || !pl2) return;
    if (t.indexOf('CLIENT') === 0) corr.clients.push([f].concat(pl2.split('/').map(function (x) { return x.trim(); }))); else if (t.indexOf('LIEU') === 0) corr.lieux.push([f, pl2]);
  });
  var fmt = function (x) { return String(r2(x)).replace('.', ','); };

  Object.keys(aControler).sort().forEach(function (M) {
    if (M >= moisCourant) return;   // le mois en cours n'est pas encore facturé
    var oubliOk = M !== prec || jour0.getDate() >= jourCtrl;
    var lib = nomMois_(M), deLib = (/^[aeiou]/.test(lib) ? 'd\'' : 'de ') + lib, out = { carburant: [], inter: [], indexation: [] };
    var fM = fact.filter(function (l) { return moisTexte_(l.Mois) === M; });
    var plM = pl.filter(function (l) { return Utilities.formatDate(l.date, FUSEAU, 'yyyy-MM') === M; });

    // --- Carburant : groupes du planning (client + lieu ; la société est celle du client)
    var groupes = {};
    plM.filter(function (l) { return l.activite === 'Carburant' && (l.ca || l.litres || l.m3); }).forEach(function (l) {
      var k = cle_(l.client) + '|' + cle_(l.lieu);
      var g = groupes[k] = groupes[k] || { societe: l.societe, client: l.client, lieu: l.lieu, n: 0, m3: 0, ca: 0, prix: {}, lvns: [], lignes: [] };
      g.lignes.push(l);
      g.n++; g.m3 += l.m3 || Math.round((l.litres || 0) / 1000); g.ca += l.ca || 0;
      if (l.prix) g.prix[r2(l.prix)] = (g.prix[r2(l.prix)] || 0) + 1;
      if (l.lvn) g.lvns.push({ lvn: String(l.lvn), date: Utilities.formatDate(l.date, FUSEAU, 'dd/MM'), m3: l.m3 });
    });
    // --- Carburant : agrégats facturés (société, réf. client, lieu). Un « transport » à plus de 60 €/m³ est un forfait, pas des m³.
    var facturees = {}, parClient = {};
    fM.filter(function (l) { return l.Activite === 'Carburant'; }).forEach(function (l) {
      var kc = l.Societe + '|' + l.Ref_Client;
      var c = parClient[kc] = parClient[kc] || { societe: l.Societe, client: l.Client, ref: l.Ref_Client, base: 0, index: 0, pct: null, factures: {}, transport: false, ajustements: [] };
      c.factures[l.N_Facture] = 1;
      var montant = nombre_(l.Montant_HT, 0), pu = nombre_(l.Prix_Unitaire, null);
      if (l.Nature === 'INDEXATION') { c.index += montant; if (nombre_(l.Indexation_Pct, null) !== null) c.pct = nombre_(l.Indexation_Pct, null); return; }
      c.base += montant;
      var regul = l.Nature === 'REGUL' || (l.Nature === 'TRANSPORT' && pu !== null && pu > 60);
      if (regul) c.regul = (c.regul || 0) + montant;
      if (regul || l.Nature === 'AVOIR') c.ajustements.push({ libelle: regul ? 'Régularisation' : 'Avoir', montant: r2(montant), facture: l.N_Facture });
      if (l.Nature !== 'TRANSPORT' || regul) return;
      c.transport = true;
      // Client déclaré « client / lieu » dans CORRESPONDANCES : toutes ses livraisons sont à ce lieu
      // (une facture sans ligne de trajet porte sinon l'adresse du client, ex. Miramas pour Brignoles)
      var regle = corr.clients.filter(function (c) { return c[2] && (memePersonne_(c[0], l.Client) || cle_(c[0]) === cle_(l.Client)); })[0];
      if (regle) l.Lieu = regle[2];
      var k = l.Societe + '|' + cle_(l.Client) + '|' + cle_(l.Lieu);   // les 2 factures d'une quinzaine s'additionnent
      var a = facturees[k] = facturees[k] || { societe: l.Societe, client: l.Client, ref: l.Ref_Client, lieu: l.Lieu, qte: 0, montant: 0, prix: {}, lvns: [], factures: {}, quinzaines: {} };
      a.qte += nombre_(l.Quantite, 0); a.montant += montant; a.factures[l.N_Facture] = 1;
      if (pu !== null) a.prix[r2(pu)] = 1;
      if (l.LVN) a.lvns.push(String(l.LVN).replace(/\.0+$/, ''));
      var jm = jmLvn(l.Date_LVN); a.quinzaines[jm ? (jm[0] <= 15 ? 1 : 2) : '?'] = 1;   // ligne sans date : pas de découpage
    });
    var pris = {}, alias = {};   // alias : réf. client de la facture -> nom du client au planning (appris sur les correspondances sûres)
    var lieuOk = function (lf, lp) {
      return memeLieu_(lf, lp) || corr.lieux.some(function (c) { return (memeLieu_(c[0], lf) && memeLieu_(c[1], lp)) || (memeLieu_(c[1], lf) && memeLieu_(c[0], lp)); });
    };
    var regleDe = function (a) {
      return corr.clients.filter(function (c) { return memePersonne_(c[0], a.client) || cle_(c[0]) === cle_(a.client); })[0];
    };
    var clientPlanningDe = function (a) { var t = regleDe(a); return t ? cle_(t[1]) : (alias[a.ref] || null); };
    var lieuOkPour = function (a, g) { var t = regleDe(a); return lieuOk(a.lieu, g.lieu) || !!(t && t[2] && memeLieu_(t[2], g.lieu)); };
    var sousGroupe = function (g, lignes) {
      var s2 = { societe: g.societe, client: g.client, lieu: g.lieu, n: 0, m3: 0, ca: 0, prix: {}, lvns: [], lignes: lignes };
      lignes.forEach(function (l) {
        s2.n++; s2.m3 += l.m3 || Math.round((l.litres || 0) / 1000); s2.ca += l.ca || 0;
        if (l.prix) s2.prix[r2(l.prix)] = (s2.prix[r2(l.prix)] || 0) + 1;
        if (l.lvn) s2.lvns.push({ lvn: String(l.lvn), date: Utilities.formatDate(l.date, FUSEAU, 'dd/MM'), m3: l.m3 });
      });
      return s2;
    };
    var resteQuinzaine = [], faits = {};
    var rapprocher = function (a, k, lieuDifferent) {
      var g = groupes[k]; pris[k] = 1; alias[a.ref] = cle_(g.client);
      var n0 = alertes.length, nR = resteQuinzaine.length;
      // Facture à la quinzaine : on ne compare qu'à la quinzaine facturée, l'autre attend sa propre facture
      var qz = Object.keys(a.quinzaines), periodeF = null;
      if (qz.length === 1) {
        var dans = g.lignes.filter(function (l) { return (l.date.getDate() <= 15 ? '1' : '2') === qz[0]; });
        var hors = g.lignes.filter(function (l) { return dans.indexOf(l) < 0; });
        if (dans.length && hors.length) { periodeF = qz[0] === '1' ? '1re quinzaine (1-15)' : '2e quinzaine (16-fin)'; g = sousGroupe(g, dans); var reste = sousGroupe(g, hors); reste.societe = a.societe; resteQuinzaine.push({ g: reste, q: qz[0] === '1' ? 2 : 1 }); }
      }
      var prixF = Object.keys(a.prix).map(Number), facts = Object.keys(a.factures).join(', ');
      var prixP = Object.keys(g.prix).map(Number).sort(function (x, y) { return g.prix[y] - g.prix[x]; });
      var etats = [], ligne = { societe: a.societe, clientFacture: a.client, clientPlanning: g.client, lieu: g.lieu, lieuFacture: a.lieu, n: g.n, m3Plan: g.m3, m3Fact: a.qte,
        prixPlan: prixP.join(' / '), prixFact: prixF.join(' / '), caPlan: r2(g.ca), montantFact: r2(a.montant), factures: facts, etats: etats, periode: periodeF };
      if (lieuDifferent) {
        etats.push('lieu');
        alertes.push({ niveau: 'a_prevoir', categorie: 'facturation', domaine: 'Factures', objet: g.client, sujet: 'Lieu différent',
          message: a.client + ' (' + lib + ') : facturé à ' + a.lieu + ' (' + facts + '), planning ' + g.client + ' ' + g.lieu + ' (' + g.m3 + ' m³) : vérifiez le lieu de livraison',
          cle: 'FACT_LIEU|' + M + '|' + a.ref + '|' + a.lieu + '|' + g.lieu });
      }
      if (Math.abs(g.m3 - a.qte) > 0.5) {
        etats.push('m³');
        alertes.push({ niveau: 'urgent', categorie: 'facturation', domaine: 'Factures', objet: g.client, sujet: 'Écart m³',
          message: g.client + ' ' + g.lieu + ' (' + lib + ') : ' + a.qte + ' m³ facturés (' + facts + ') pour ' + g.m3 + ' m³ au planning (' + g.n + ' livraisons)',
          cle: 'FACT_M3|' + M + '|' + a.ref + '|' + g.lieu + '|' + a.qte + '|' + g.m3 });
      }
      if (a.lvns.length) {
        var manquants = g.lvns.filter(function (x) { return a.lvns.indexOf(x.lvn) < 0; });
        if (manquants.length) {
          ligne.lvnManquants = manquants.map(function (x) { return 'LVN ' + x.lvn + ' du ' + x.date; }).join(', ');
          if (etats.indexOf('m³') < 0) etats.push('livraisons');
          alertes.push({ niveau: 'urgent', categorie: 'facturation', domaine: 'Factures', objet: g.client, sujet: 'Livraisons non facturées',
            message: g.client + ' ' + g.lieu + ' (' + lib + ') : livraisons du planning absentes de la facture ' + facts + ' : ' + ligne.lvnManquants,
            cle: 'FACT_LVN|' + M + '|' + a.ref + '|' + g.lieu + '|' + ligne.lvnManquants });
        }
      }
      var prixDiff = prixF.filter(function (pf) { return !prixP.some(function (pp) { return Math.abs(pp - pf) < 0.005; }); });
      if (prixP.length && prixDiff.length) {
        etats.push('prix');
        alertes.push({ niveau: 'a_prevoir', categorie: 'facturation', domaine: 'Factures', objet: g.client, sujet: 'Écart prix',
          message: g.client + ' ' + g.lieu + ' (' + lib + ') : facturé ' + prixF.map(fmt).join(' / ') + ' €/m³, planning ' + prixP.map(fmt).join(' / ') +
            ' €/m³ (CA planning ' + euros_(g.ca) + ', facturé ' + euros_(a.montant) + ') : vérifiez l\'onglet TARIFS',
          cle: 'FACT_PRIX|' + M + '|' + a.ref + '|' + g.lieu + '|' + prixF.join('/') });
      }
      out.carburant.push(ligne);
      faits[k] = { a: a, ligne: ligne, alertes: alertes.slice(n0), restes: resteQuinzaine.slice(nR), lieuDifferent: lieuDifferent };
    };
    // Une 2e facture du même client (autre quinzaine, autre réf.) arrive sur un groupe déjà rapproché : on additionne et on refait le contrôle
    var fusionner = function (a, k) {
      var f = faits[k], a0 = f.a, x = {};
      Object.keys(a0).forEach(function (c) { x[c] = a0[c]; });
      x.qte = a0.qte + a.qte; x.montant = a0.montant + a.montant; x.lvns = a0.lvns.concat(a.lvns);
      [['prix'], ['factures'], ['quinzaines']].forEach(function (c) { x[c] = {}; [a0, a].forEach(function (y) { Object.keys(y[c]).forEach(function (z) { x[c][z] = 1; }); }); });
      out.carburant = out.carburant.filter(function (l) { return l !== f.ligne; });
      alertes = alertes.filter(function (al) { return f.alertes.indexOf(al) < 0; });
      resteQuinzaine = resteQuinzaine.filter(function (r) { return f.restes.indexOf(r) < 0; });
      pris[k] = 0; rapprocher(x, k, f.lieuDifferent);
    };
    var sansForme = function (n) { return cle_(n).replace(/&/g, ' ').split(/[\s.-]+/).filter(function (w) { return w && ['ET', 'SA', 'SAS', 'SARL', 'STE', 'SOCIETE', 'ETS'].indexOf(w) < 0; }).join(' '); };
    var dejaFait = function (a) {
      var nom = clientPlanningDe(a) || clientPlanningDe({ client: sansForme(a.client), ref: a.ref });
      return Object.keys(faits).filter(function (k) {
        var f = faits[k], g = groupes[k];
        return f.a.societe === a.societe && (memePersonne_(sansForme(f.a.client), sansForme(a.client)) || (nom && cle_(g.client) === nom)) && (lieuOkPour(a, g) || lieuOk(a.lieu, f.a.lieu) ||
          (f.a.ref === a.ref && !Object.keys(groupes).some(function (k2) { return lieuOk(a.lieu, groupes[k2].lieu); })));   // lieu inconnu du planning (adresse du client)
      })[0];
    };
    var aggs = Object.keys(facturees).map(function (k) { return facturees[k]; }).sort(function (a, b) { return b.qte - a.qte; });
    var restants = [];
    // 1er passage : par numéros de LVN (sûr), puis par lieu + m³ les plus proches
    aggs.forEach(function (a) {
      var parLvn = a.lvns.length ? Object.keys(groupes).filter(function (k) {
        return !pris[k] && groupes[k].lvns.some(function (x) { return a.lvns.indexOf(x.lvn) >= 0; });
      }) : [];
      if (parLvn.length) { rapprocher(a, parLvn[0], !memeLieu_(a.lieu, groupes[parLvn[0]].lieu) && false); return; }
      var connu = clientPlanningDe(a);
      var cand = Object.keys(groupes).filter(function (k) { return !pris[k] && lieuOkPour(a, groupes[k]) && (!connu || cle_(groupes[k].client) === connu); })
        .sort(function (x, y) { return Math.abs(groupes[x].m3 - a.qte) - Math.abs(groupes[y].m3 - a.qte) || (groupes[x].societe === a.societe ? -1 : 1); });
      if (cand.length) rapprocher(a, cand[0], false); else restants.push(a);
    });
    // 2e passage : même client (appris sur les autres lignes) mais lieu différent, m³ identiques à 1 près
    restants.forEach(function (a) {
      var nom = clientPlanningDe(a);
      var cand = Object.keys(groupes).filter(function (k) { return !pris[k] && ((nom && cle_(groupes[k].client) === nom) || memePersonne_(groupes[k].client, a.client)); })
        .sort(function (x, y) { return Math.abs(groupes[x].m3 - a.qte) - Math.abs(groupes[y].m3 - a.qte); });
      if (cand.length && (Math.abs(groupes[cand[0]].m3 - a.qte) <= 1 || lieuOkPour(a, groupes[cand[0]]))) {
        rapprocher(a, cand[0], !lieuOkPour(a, groupes[cand[0]])); return;
      }
      var kf = dejaFait(a);
      if (kf) { fusionner(a, kf); return; }
      var prixF = Object.keys(a.prix).map(Number), facts = Object.keys(a.factures).join(', ');
      out.carburant.push({ societe: a.societe, clientFacture: a.client, lieu: a.lieu, m3Fact: a.qte, prixFact: prixF.join(' / '), montantFact: r2(a.montant), factures: facts, etats: ['absent du planning'] });
      alertes.push({ niveau: 'a_prevoir', categorie: 'facturation', domaine: 'Factures', objet: a.client, sujet: 'Facturé hors planning',
        message: a.client + ' — ' + a.lieu + ' (' + lib + ') : ' + a.qte + ' m³ facturés (' + facts + ') mais aucune livraison correspondante au planning', cle: 'FACT_HORS|' + M + '|' + a.ref + '|' + a.lieu });
    });
    resteQuinzaine.forEach(function (r) {
      var g = r.g, q = r.q === 1 ? '1re quinzaine (1-15)' : '2e quinzaine (16-fin)';
      out.carburant.push({ societe: g.societe, clientPlanning: g.client, lieu: g.lieu, periode: q, n: g.n, m3Plan: g.m3, caPlan: r2(g.ca),
        prixPlan: Object.keys(g.prix).join(' / '), etats: [oubliOk ? 'non facturé' : 'à facturer'] });
      if (oubliOk) alertes.push({ niveau: 'urgent', categorie: 'facturation', domaine: 'Factures', objet: g.client, sujet: 'Facture oubliée',
        message: 'Facture ' + deLib + ' non déposée : ' + g.client + ' ' + g.lieu + ', ' + q + ' (' + g.societe + ', ' + g.n + ' livraisons, ' + g.m3 + ' m³, ' + euros_(g.ca) + ' au planning)',
        cle: 'FACT_OUBLI|' + M + '|' + g.societe + '|' + g.client + '|' + g.lieu + '|Q' + r.q });
    });
    Object.keys(groupes).filter(function (k) { return !pris[k]; }).forEach(function (k) {
      var g = groupes[k];
      out.carburant.push({ societe: g.societe, clientPlanning: g.client, lieu: g.lieu, n: g.n, m3Plan: g.m3, caPlan: r2(g.ca),
        prixPlan: Object.keys(g.prix).join(' / '), etats: [oubliOk ? 'non facturé' : 'à facturer'] });
      if (oubliOk) alertes.push({ niveau: 'urgent', categorie: 'facturation', domaine: 'Factures', objet: g.client, sujet: 'Facture oubliée',
        message: 'Facture ' + deLib + ' non déposée : ' + g.client + ' ' + g.lieu + ' (' + g.societe + ', ' + g.n + ' livraisons, ' + g.m3 + ' m³, ' + euros_(g.ca) + ' au planning)',
        cle: 'FACT_OUBLI|' + M + '|' + g.societe + '|' + g.client + '|' + g.lieu });
    });
    // Régularisations / avoirs : affichés sous la 1re ligne du client, hors m³ et hors contrôle des prix
    Object.keys(parClient).forEach(function (kc) {
      var c = parClient[kc]; if (!c.ajustements.length) return;
      var lg = out.carburant.filter(function (x) { return x.clientFacture === c.client && x.societe === c.societe; })[0];
      if (lg) lg.ajustements = c.ajustements;
      else out.carburant.push({ societe: c.societe, clientFacture: c.client, montantFact: r2(c.ajustements.reduce(function (t, j) { return t + j.montant; }, 0)),
        factures: Object.keys(c.factures).join(', '), ajustements: c.ajustements, etats: [] });
    });
    // --- Indexation par client (Carburant)
    Object.keys(parClient).forEach(function (kc) {
      var c = parClient[kc];
      out.indexation.push({ activite: 'Carburant', societe: c.societe, client: c.client, base: r2(c.base), pct: c.pct, montant: r2(c.index), factures: Object.keys(c.factures).join(', ') });
      if (c.transport && c.index && c.pct !== null && Math.abs(c.base * c.pct / 100 - c.index) > 1 && Math.abs((c.base - (c.regul || 0)) * c.pct / 100 - c.index) > 1) {
        alertes.push({ niveau: 'a_prevoir', categorie: 'facturation', domaine: 'Factures', objet: c.client, sujet: 'Indexation',
          message: c.client + ' (' + lib + ') : indexation facturée ' + fmt(c.index) + ' € alors que ' + fmt(c.pct) + ' % de ' + fmt(c.base) + ' € = ' + fmt(c.base * c.pct / 100) + ' €',
          cle: 'FACT_INDEX|' + M + '|' + c.ref + '|' + r2(c.index) });
      }
      var dejaIndexe = fact.some(function (l) { return l.Ref_Client === c.ref && l.Nature === 'INDEXATION' && moisTexte_(l.Mois) !== M; });
      if (c.transport && !c.index && dejaIndexe && oubliOk) {
        alertes.push({ niveau: 'urgent', categorie: 'facturation', domaine: 'Factures', objet: c.client, sujet: 'Indexation manquante',
          message: c.client + ' (' + lib + ') : transport facturé mais pas d\'indexation (ce client en a d\'habitude)', cle: 'FACT_SANSINDEX|' + M + '|' + c.ref });
      }
    });

    // --- Inter (ITM) : nombre de tournées par terme fixe, par société
    ['Gleyzes', 'LPB'].forEach(function (so) {
      var pI = plM.filter(function (l) { return l.activite === 'Inter' && l.societe === so && (l.termeFixe || l.ca); });
      var fI = fM.filter(function (l) { return l.Activite === 'Inter' && l.Societe === so; });
      if (!pI.length && !fI.length) return;
      var parPrix = {};
      pI.forEach(function (l) { var k = r2(l.termeFixe || 0); (parPrix[k] = parPrix[k] || { plan: 0, fact: 0, caPlan: 0 }).plan++; parPrix[k].caPlan += l.ca || 0; });
      var tv = 0, peage = 0, index = 0, tf = 0, facts = {};
      fI.forEach(function (l) {
        facts[l.N_Facture] = 1;
        var m = nombre_(l.Montant_HT, 0);
        if (l.Nature === 'TERME_FIXE') { var k = r2(nombre_(l.Prix_Unitaire, 0)); (parPrix[k] = parPrix[k] || { plan: 0, fact: 0, caPlan: 0 }).fact += nombre_(l.Quantite, 0); tf += m; }
        else if (l.Nature === 'TERME_VARIABLE') tv += m;
        else if (l.Nature === 'PEAGE') peage += m;
        else if (l.Nature === 'INDEXATION') index += m;
        else tf += m;
      });
      var caPlan = pI.reduce(function (t, l) { return t + (l.ca || 0); }, 0);
      var ecarts = [];
      Object.keys(parPrix).forEach(function (k) {
        var x = parPrix[k];
        if (+k && x.plan !== x.fact && (fI.length || oubliOk)) ecarts.push(x.plan + ' tournée(s) à ' + fmt(+k) + ' € au planning, ' + x.fact + ' facturée(s)');
      });
      out.inter.push({ societe: so, tournees: pI.length, caPlan: r2(caPlan), termeFixe: r2(tf), termeVariable: r2(tv), peage: r2(peage), indexation: r2(index),
        facture: r2(tf + tv + index), factures: Object.keys(facts).join(', '),
        detail: Object.keys(parPrix).filter(Number).sort(function (a, b) { return a - b; }).map(function (k) { return { prix: +k, plan: parPrix[k].plan, fact: parPrix[k].fact }; }),
        etats: !fI.length ? [oubliOk ? 'non facturé' : 'à facturer'] : (ecarts.length ? ['tournées'] : []) });
      if (index) out.indexation.push({ activite: 'Inter', societe: so, client: 'ITM', base: r2(tf + tv), pct: null, montant: r2(index), factures: Object.keys(facts).join(', ') });
      if (!fI.length && oubliOk) {
        alertes.push({ niveau: 'urgent', categorie: 'facturation', domaine: 'Factures', objet: 'ITM ' + so, sujet: 'Facture oubliée',
          message: 'Factures ITM (' + so + ') ' + deLib + ' non déposées : ' + pI.length + ' tournées, ' + euros_(caPlan) + ' au planning', cle: 'FACT_OUBLI_ITM|' + M + '|' + so });
      } else if (fI.length && ecarts.length) {
        alertes.push({ niveau: 'urgent', categorie: 'facturation', domaine: 'Factures', objet: 'ITM ' + so, sujet: 'Écart tournées',
          message: 'ITM ' + so + ' (' + lib + ') : ' + ecarts.join(' ; '), cle: 'FACT_ITM|' + M + '|' + so + '|' + ecarts.join(';') });
      }
    });
    res[M] = out;
  });
  return { mois: res, alertes: alertes };
}

/** Depuis le site : action 'payee' (Statut + Date_Paiement) ou 'relancee' (Derniere_Relance = aujourd'hui). */
function majFacture(numero, action) {
  invaliderCache_();   // les données gardées en mémoire ne sont plus à jour
  if (action !== 'payee' && action !== 'relancee') throw new Error('Action inconnue : ' + action);
  var sh = classeur_().getSheetByName('FACTURES');
  var verrou = LockService.getScriptLock();
  verrou.waitLock(10000);
  try {
    var v = sh.getRange(1, 1, sh.getLastRow(), sh.getLastColumn()).getValues();
    var e = v[0].map(String);
    for (var i = 1; i < v.length; i++) {
      if (String(v[i][e.indexOf('N_Facture')]) !== String(numero)) continue;
      var auj = minuit_(new Date());
      if (action === 'payee') {
        sh.getRange(i + 1, e.indexOf('Statut') + 1).setValue('Payée');
        sh.getRange(i + 1, e.indexOf('Date_Paiement') + 1).setValue(auj);
      } else {
        sh.getRange(i + 1, e.indexOf('Derniere_Relance') + 1).setValue(auj);
      }
      return true;
    }
  } finally {
    verrou.releaseLock();
  }
  throw new Error('Facture introuvable : ' + numero);
}

// ---------------------------------------------------------------------------
// Alertes
// ---------------------------------------------------------------------------
/**
 * Renvoie la liste des alertes, de la plus grave à la moins grave.
 * Niveaux : 'depasse' (date passée / résultat négatif), 'urgent', 'a_prevoir'.
 * Catégories (regroupement du bloc ATTENTION du site) : documents, relances, marge, vehicules,
 * retards, conso, donnees.
 */
// ---------------------------------------------------------------------------
// Comptabilité : balances générales déposées sur le site (une par société et par date de fin)
// ---------------------------------------------------------------------------

/** Immatriculation contenue dans un libellé de compte (« CARBURANT GR544ZJ », « GE 606 BF », « BV-741-WX »), sinon ''. */
function plaqueLibelle_(libelle) {
  var m = cle_(libelle).match(/(?:^|[^A-Z0-9])([A-Z]{2})[ -]?(\d{3})[ -]?([A-Z]{2})(?![A-Z0-9])/);
  return m ? m[1] + m[2] + m[3] : '';
}

/** Poste d'analyse d'un compte du plan comptable (classes 6 et 7 ; « Bilan » pour les classes 1 à 5). */
function posteCompte_(compte, libelle) {
  var c = String(compte || ''), l = cle_(libelle);
  if (/^[1-5]/.test(c)) return 'Bilan';
  if (/^606[12]/.test(c)) return /FOURNIT/.test(l) ? 'Entretien' : 'Carburant';
  if (/^606/.test(c)) return 'Entretien';
  if (/^611/.test(c)) return 'Sous-traitance';
  if (/^612/.test(c)) return 'Leasing';
  if (/^613/.test(c)) return 'Locations';
  if (/^615/.test(c)) return 'Entretien';
  if (/^616/.test(c)) return 'Assurances';
  if (/^6253/.test(c) || /PEAGE/.test(l)) return 'Péages';
  if (/^625/.test(c)) return 'Déplacements';
  if (/^622/.test(c)) return 'Honoraires';
  if (/^627/.test(c)) return 'Frais bancaires';
  if (/^6[2]/.test(c)) return 'Frais généraux';
  if (/^63/.test(c)) return 'Impôts et taxes';
  if (/^64/.test(c)) return 'Personnel';
  if (/^66/.test(c)) return 'Charges financières';
  if (/^67/.test(c)) return 'Charges exceptionnelles';
  if (/^68/.test(c)) return 'Amortissements';
  if (/^6/.test(c)) return 'Autres charges';
  if (/^70/.test(c)) return 'Chiffre d\'affaires';
  if (/^74/.test(c)) return 'Subventions';
  if (/^7/.test(c)) return 'Autres produits';
  return 'Autre';
}

function eur2_(n) { return (Math.round(n * 100) / 100).toFixed(2).replace('.', ',').replace(/\B(?=(\d{3})+(?!\d))/g, ' ') + ' €'; }

function dateFrTexte_(iso) { var p = String(iso || '').split('-'); return p.length === 3 ? p[2] + '/' + p[1] + '/' + p[0] : String(iso || ''); }

/**
 * Enregistre une balance lue sur le site : { societe, du, au, lignes: [{ compte, libelle, debit, credit, poste, camion }] }.
 * Une balance de la même société à la même date de fin est remplacée.
 */
function enregistrerBalance(b) {
  if (!b || !Array.isArray(b.lignes) || !b.lignes.length) throw new Error('Balance vide');
  var soc = cle_(b.societe);
  soc = soc.indexOf('LPB') >= 0 || soc.indexOf('LP TRANS') >= 0 ? 'LPB' : (soc.indexOf('GLEYZES') >= 0 ? 'Gleyzes' : '');
  if (!soc) throw new Error('Choisissez la société (Gleyzes ou LPB)');
  var du = dateDepuisTexte_(b.du), au = dateDepuisTexte_(b.au);
  if (!au) throw new Error('Date de fin de la balance invalide');
  var auTxt = Utilities.formatDate(au, FUSEAU, 'yyyy-MM-dd'), maintenant = new Date();
  var propre = function (x) { return String(x === undefined || x === null ? '' : x).trim().replace(/^[=+\-@]/, "'$&").slice(0, 120); };
  var lignes = b.lignes.map(function (l, i) {
    var compte = String(l.compte || '').replace(/\D/g, '');
    if (compte.length < 3) throw new Error('Ligne ' + (i + 1) + ' : numéro de compte invalide');
    var debit = nombre_(l.debit, 0), credit = nombre_(l.credit, 0);
    return [soc, du || '', au, compte, propre(l.libelle), debit, credit, propre(l.poste) || posteCompte_(compte, l.libelle),
      plaque_(l.camion === undefined ? plaqueLibelle_(l.libelle) : l.camion), maintenant];
  });
  var verrou = LockService.getScriptLock();
  verrou.waitLock(10000);
  try {
    var ss = classeur_(), sh = ss.getSheetByName('BALANCE');
    if (!sh) { sh = ss.insertSheet('BALANCE'); sh.getRange(1, 1, 1, FEUILLES.BALANCE.length).setValues([FEUILLES.BALANCE]).setFontWeight('bold'); sh.setFrozenRows(1); }
    var garder = lireTable_(sh).filter(function (r) {
      var a = r.Au instanceof Date ? Utilities.formatDate(r.Au, FUSEAU, 'yyyy-MM-dd') : String(r.Au);
      return !(r.Societe === soc && a === auTxt);
    }).map(function (r) { return FEUILLES.BALANCE.map(function (h) { return r[h] === undefined ? '' : r[h]; }); });
    var tout = garder.concat(lignes);
    if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, Math.max(FEUILLES.BALANCE.length, sh.getLastColumn())).clearContent();
    sh.getRange(1, 1, 1, FEUILLES.BALANCE.length).setValues([FEUILLES.BALANCE]);
    sh.getRange(2, 1, tout.length, FEUILLES.BALANCE.length).setValues(tout);
  } finally {
    verrou.releaseLock();
  }
  return { societe: soc, au: auTxt, lignes: lignes.length };
}

/** Supprime la balance d'une société à une date de fin. */
function supprimerBalance(societe, au) {
  var sh = classeur_().getSheetByName('BALANCE'); if (!sh) return 0;
  var v = sh.getDataRange().getValues(), n = 0;
  for (var i = v.length - 1; i >= 1; i--) {
    var a = v[i][2] instanceof Date ? Utilities.formatDate(v[i][2], FUSEAU, 'yyyy-MM-dd') : String(v[i][2]);
    if (v[i][0] === societe && a === au) { sh.deleteRow(i + 1); n++; }
  }
  return n;
}

/** Dernière balance de chaque société (et liste des balances déposées). */
function balances_(ss) {
  var sh = ss.getSheetByName('BALANCE'), par = {};
  (sh ? lireTable_(sh) : []).forEach(function (r) {
    var au = r.Au instanceof Date ? Utilities.formatDate(r.Au, FUSEAU, 'yyyy-MM-dd') : String(r.Au || '');
    var du = r.Du instanceof Date ? Utilities.formatDate(r.Du, FUSEAU, 'yyyy-MM-dd') : String(r.Du || '');
    if (!r.Societe || !au) return;
    var s = par[r.Societe] = par[r.Societe] || {}, b = s[au] = s[au] || { societe: r.Societe, du: du, au: au, lignes: [] };
    b.lignes.push({ compte: String(r.Compte), libelle: String(r.Libelle || ''), debit: nombre_(r.Debit, 0), credit: nombre_(r.Credit, 0),
      poste: String(r.Poste || '') || posteCompte_(r.Compte, r.Libelle), camion: plaque_(r.Camion) });
  });
  return Object.keys(par).sort().map(function (soc) {
    var dates = Object.keys(par[soc]).sort(), b = par[soc][dates[dates.length - 1]];
    b.historique = dates;
    return b;
  });
}

/** Résultat, trésorerie, postes, charges par camion et points anormaux d'une balance. */
function syntheseBalance_(b) {
  var r2 = function (x) { return Math.round(x * 100) / 100; };
  var solde = function (motif) { return b.lignes.filter(function (l) { return motif.test(l.compte); }).reduce(function (t, l) { return t + l.debit - l.credit; }, 0); };
  var postes = {}, camions = {}, nonAffecte = {}, produits = 0, charges = 0;
  b.lignes.forEach(function (l) {
    var s = l.debit - l.credit;
    if (/^6/.test(l.compte)) {
      charges += s; postes[l.poste] = (postes[l.poste] || 0) + s;
      if (l.camion) { var c = camions[l.camion] = camions[l.camion] || {}; c[l.poste] = (c[l.poste] || 0) + s; }
      else if (['Carburant', 'Péages', 'Entretien', 'Leasing'].indexOf(l.poste) >= 0) nonAffecte[l.poste] = (nonAffecte[l.poste] || 0) + s;
    } else if (/^7/.test(l.compte)) { produits -= s; postes[l.poste] = (postes[l.poste] || 0) - s; }
  });
  var d1 = b.du ? new Date(b.du + 'T00:00:00') : null, d2 = new Date(b.au + 'T00:00:00');
  var nbMois = d1 ? Math.max(1, Math.round(((d2.getFullYear() - d1.getFullYear()) * 12 + d2.getMonth() - d1.getMonth() + 1) * 10) / 10) : null;
  var tresorerie = solde(/^(512|514|517|53)/) + solde(/^519/);
  var clients = solde(/^41[1-8]/), fournisseurs = -solde(/^40[1-8]/), tva = -solde(/^4455/);
  var pts = [], euros = function (x) { return euros_(Math.abs(x)); };
  var point = function (code, niveau, sujet, message) { pts.push({ code: code, niveau: niveau, sujet: sujet, message: message }); };
  if (clients < -500) point('CLIENTS', 'urgent', 'Clients créditeur', 'compte clients créditeur de ' + euros(clients) + ' : des encaissements sont enregistrés sans leurs factures (ventes non saisies ?). Le CA et le résultat sont sans doute sous-estimés');
  var s421 = solde(/^421/); if (s421 > 500) point('PAIES', 'urgent', 'Salaires', 'salaires versés supérieurs de ' + euros(s421) + ' aux salaires comptabilisés (paies non saisies ?) : les charges de personnel sont sous-estimées');
  var s43 = solde(/^43/); if (s43 > 500) point('SOCIAL', 'a_prevoir', 'Charges sociales', 'charges sociales payées supérieures de ' + euros(s43) + ' à celles comptabilisées');
  var s471 = solde(/^47[1-5]/); if (Math.abs(s471) > 500) point('ATTENTE', 'a_prevoir', 'Comptes d\'attente', euros(s471) + ' en comptes d\'attente, non encore affectés');
  var s468 = solde(/^468/); if (s468 < -500) point('PAR', 'a_prevoir', 'Produits à recevoir', 'produits à recevoir au crédit (' + euros(s468) + ') : écriture à vérifier');
  var s16 = solde(/^16/); if (s16 > 500) point('EMPRUNT', 'a_prevoir', 'Emprunt', 'emprunt au débit (' + euros(s16) + ') : le capital emprunté ne semble pas enregistré');
  var s58 = solde(/^58/); if (Math.abs(s58) > 500) point('VIREMENTS', 'a_prevoir', 'Virements internes', 'virements internes non soldés : ' + euros(s58));
  var pen = solde(/^6713/); if (pen > 0) point('PENALITES', 'a_prevoir', 'Pénalités de retard', 'pénalités de retard payées : ' + euros(pen));
  var dD = 0, dC = 0; b.lignes.forEach(function (l) { dD += l.debit; dC += l.credit; });
  if (Math.abs(dD - dC) > 1) point('EQUILIBRE', 'urgent', 'Balance déséquilibrée', 'total débit ' + euros_(dD) + ' ≠ total crédit ' + euros_(dC) + ' : une ligne a sans doute été mal lue');
  var arr = function (o) { var x = {}; Object.keys(o).forEach(function (k) { x[k] = r2(o[k]); }); return x; };
  Object.keys(camions).forEach(function (k) { camions[k] = arr(camions[k]); });
  return { societe: b.societe, du: b.du, au: b.au, historique: b.historique, nbMois: nbMois, produits: r2(produits), charges: r2(charges), resultat: r2(produits - charges),
    ca: r2(-solde(/^70/)), tresorerie: r2(tresorerie), clients: r2(clients), fournisseurs: r2(fournisseurs), tva: r2(tva),
    postes: arr(postes), camions: camions, nonAffecte: arr(nonAffecte), points: pts, lignes: b.lignes };
}

// ---------------------------------------------------------------------------
// Facture SCAPED (faite hors INFORCE) : onglet du mois préparé depuis le planning Carburant
// ---------------------------------------------------------------------------
var MOIS_MAJ = ['JANVIER', 'FEVRIER', 'MARS', 'AVRIL', 'MAI', 'JUIN', 'JUILLET', 'AOUT', 'SEPTEMBRE', 'OCTOBRE', 'NOVEMBRE', 'DECEMBRE'];

function factureScapedManuel() {
  var ui = SpreadsheetApp.getUi(), j = new Date();
  var defaut = j.getDate() >= 25 ? Utilities.formatDate(j, FUSEAU, 'yyyy-MM') : Utilities.formatDate(new Date(j.getFullYear(), j.getMonth() - 1, 1), FUSEAU, 'yyyy-MM');
  var r = ui.prompt('Facture SCAPED', 'Mois à facturer (AAAA-MM) :', ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK) return;
  var res = genererFactureScaped(r.getResponseText().trim() || defaut);
  ui.alert('Facture SCAPED ' + res.numero + ' préparée dans l\'onglet « ' + res.onglet + ' » : ' + res.livraisons + ' livraisons, ' + euros_(res.totalHT) + ' HT.' +
    (res.avertissements.length ? '\n\nÀ vérifier :\n- ' + res.avertissements.join('\n- ') : ''));
}

// ---------------------------------------------------------------------------
// Facture TD (THEVENIN DUCROT) : deux fois par mois (1-15 et 16-fin), même mise en page que la facture SCAPED,
// dans le même classeur ; un onglet par facture « TD 1-15 NOVEMBRE 2026 ».
// ---------------------------------------------------------------------------
function estClientTD_(client) { var k = cle_(client); return /THEVENIN|DUCROT/.test(k) || /^TD\b/.test(k); }

/** periode = 'AAAA-MM|1' (1er au 15) ou 'AAAA-MM|2' (16 à la fin du mois). */
function periodeTD_(periode) {
  var m = String(periode || '').match(/^(\d{4})-(\d{2})\|([12])$/);
  if (!m) throw new Error('Quinzaine invalide : ' + periode);
  var an = +m[1], mo = +m[2], q = +m[3], dernier = new Date(an, mo, 0).getDate();
  return { mois: m[1] + '-' + m[2], q: q, du: q === 1 ? 1 : 16, au: q === 1 ? 15 : dernier, dateFac: new Date(an, mo - 1, q === 1 ? 15 : dernier),
    onglet: 'TD ' + (q === 1 ? '1-15' : '16-' + dernier) + ' ' + MOIS_MAJ[mo - 1] + ' ' + an };
}

/** Numéros déjà donnés aux factures TD : { periode: numero }, et le dernier numéro utilisé. */
function numerosTD_() {
  var p = PropertiesService.getScriptProperties(), par = {};
  try { par = JSON.parse(p.getProperty('TD_NUMEROS') || '{}'); } catch (e) {}
  return { parPeriode: par, dernier: p.getProperty('TD_DERNIER_NUMERO') || '' };
}

function infosFactureTD_(ss) {
  var prm = lireParametres_(ss), n = numerosTD_();
  return { client: String(prm.CLIENT_TD || ''), ref: String(prm.REF_CLIENT_TD || ''), parPeriode: n.parPeriode, dernier: n.dernier,
    classeur: !!String(prm.ID_FACTURE_SCAPED || '').trim() };
}

/** Depuis le site : coordonnées du client TD (rangées dans PARAMETRES). */
function enregistrerClientTD(client, ref) {
  invaliderCache_();   // les données gardées en mémoire ne sont plus à jour
  var c = String(client || '').split(/\s*\/\s*|\n/).map(function (x) { return x.trim(); }).filter(String).join(' / ');
  majParametre_('CLIENT_TD', c.replace(/^[=+\-@]/, ''), 'Facture TD : nom et adresse du client (lignes séparées par « / »)');
  majParametre_('REF_CLIENT_TD', String(ref || '').trim().replace(/^[=+\-@]/, ''), 'Facture TD : référence client');
  return infosFactureTD_(classeur_());
}

/** Depuis le site : prépare la facture TD de la quinzaine. */
function genererFactureTD(periode, numero) {
  invaliderCache_();   // les données gardées en mémoire ne sont plus à jour
  var P = periodeTD_(periode), ss = classeur_(), prm = lireParametres_(ss);
  numero = String(numero || '').trim().toUpperCase().replace(/\s+/g, '');
  if (/^\d{4,}$/.test(numero)) numero = 'FA' + numero;
  if (!/^[A-Z]{1,3}\d{4,}$/.test(numero)) throw new Error('Numéro de facture invalide (ex. FA2019921)');
  var client = String(prm.CLIENT_TD || '').split(/\s*\/\s*/).filter(String);
  if (!client.length) throw new Error('Renseignez d\'abord le nom et l\'adresse du client TD (en bas de l\'onglet Facture TD)');
  var n = numerosTD_();
  Object.keys(n.parPeriode).forEach(function (k) {
    if (n.parPeriode[k] === numero && k !== periode) throw new Error('Le numéro ' + numero + ' est déjà celui de la facture TD ' + periodeTD_(k).onglet);
  });
  var livs = plannings_(ss).filter(function (l) {
    var j = +Utilities.formatDate(l.date, FUSEAU, 'd');
    return l.activite === 'Carburant' && estClientTD_(l.client) && Utilities.formatDate(l.date, FUSEAU, 'yyyy-MM') === P.mois && j >= P.du && j <= P.au;
  }).sort(function (a, b) { return a.date - b.date || String(a.lvn).localeCompare(String(b.lvn)); });
  var res = genererFactureCarbu_({ mois: P.mois, td: true, nomOnglet: P.onglet, numero: numero, dateFac: P.dateFac, livraisons: livs,
    client: client, refClient: String(prm.REF_CLIENT_TD || ''), periode: 'du ' + P.du + ' au ' + P.au + ' ' + nomMois_(P.mois) });
  var anc = n.parPeriode[periode];
  n.parPeriode[periode] = numero;
  var props = PropertiesService.getScriptProperties();
  props.setProperty('TD_NUMEROS', JSON.stringify(n.parPeriode));
  var num = function (x) { return +(String(x).match(/\d+/) || [0])[0]; };
  if (!n.dernier || num(numero) > num(n.dernier)) props.setProperty('TD_DERNIER_NUMERO', numero);
  if (anc && anc !== numero) { try { var sh = classeur_().getSheetByName('FACTURES_CLIENTS'); if (sh) supprimerLignesFacture_(sh, anc); } catch (e) {} }
  var id = res.url.match(/\/d\/([a-zA-Z0-9_-]+)/), gid = (res.url.match(/gid=(\d+)/) || [])[1];
  res.pdf = id ? 'https://docs.google.com/spreadsheets/d/' + id[1] + '/export?format=pdf&gid=' + gid +
    '&size=A4&portrait=true&scale=4&gridlines=false&printtitle=false&sheetnames=false&pagenum=UNDEFINED&top_margin=0.3&bottom_margin=0.3&left_margin=0.3&right_margin=0.3' : '';
  return res;
}

/**
 * Facture TD sur une seule feuille : retire les lignes vides du tableau (une seule gardée avant TOTAL HT) et les
 * « Sous total page », écrit H.T / TVA 20 % / TOTAL TTC en valeurs et met le n° de page à 1/1.
 */
function compacterFactureTD_(sh, totalHT, unePage) {
  var v = sh.getDataRange().getValues(), cl = function (r, c) { return cle_(v[r][c]); };
  // 1. lignes « Sous total page »
  for (var r = v.length - 1; r >= 0; r--) if (cl(r, 0).indexOf('SOUS TOTAL PAGE') === 0) sh.deleteRow(r + 1);
  v = sh.getDataRange().getValues();
  // 2. lignes vides entre la dernière ligne remplie du tableau et TOTAL HT (première page)
  var rTot = -1, rDes = -1;
  for (r = 0; r < v.length && rTot < 0; r++) {
    if (cl(r, 0) === 'DESIGNATION' || v[r].some(function (x) { return cle_(x) === 'DESIGNATION'; })) rDes = r;
    if (rDes >= 0 && r > rDes && v[r].some(function (x) { return cle_(x) === 'TOTAL HT'; })) rTot = r;
  }
  if (rDes >= 0 && rTot > rDes) {
    var dernier = rDes;
    for (r = rDes + 1; r < rTot; r++) if (v[r].some(function (x) { return String(x).trim() !== ''; })) dernier = r;
    var aSupprimer = rTot - dernier - 2;   // une ligne vide gardée
    if (aSupprimer > 0) sh.deleteRows(dernier + 3, aSupprimer);
  }
  // 2 bis. une seule page de livraisons : on enchaîne directement sur « Mode de règlement » et les totaux
  // (on retire la ligne TOTAL HT, le pied de la page 1, l'en-tête et le tableau vide de la page récapitulative)
  if (unePage) {
    v = sh.getDataRange().getValues();
    var rT = -1, rM = -1;
    for (r = 0; r < v.length; r++) {
      if (rT < 0 && v[r].some(function (x) { return cle_(x) === 'TOTAL HT'; })) rT = r;
      else if (rT >= 0 && cl(r, 0).indexOf('MODE DE REGLEMENT') === 0) { rM = r; break; }
    }
    if (rT >= 0 && rM > rT) {
      sh.deleteRows(rT + 1, rM - rT);
      // le tableau se ferme sous la dernière ligne (trait sur toute la largeur, de « Désignation » à « Total H.T »)
      var rH = -1;
      for (r = 0; r < rT && rH < 0; r++) if (v[r].some(function (x) { return cle_(x) === 'DESIGNATION'; })) rH = r;
      if (rH >= 0) {
        var c1 = 0, c2 = v[rH].length - 1;
        while (c2 > 0 && String(v[rH][c2]).trim() === '') c2--;
        sh.getRange(rT, c1 + 1, 1, c2 - c1 + 1).setBorder(null, null, true, null, null, null, '#000000', SpreadsheetApp.BorderStyle.SOLID);
      }
    }
  }
  // 3. totaux en valeurs (le récapitulatif du modèle SCAPED renvoie aux sous-totaux de plusieurs pages)
  v = sh.getDataRange().getValues();
  var ht = Math.round(totalHT * 100) / 100, tva = Math.round(ht * 20) / 100;
  for (r = 0; r < v.length; r++) for (var c = 0; c < v[r].length - 1; c++) {
    var t = cl(r, c), val = null;
    if (t === 'H.T' || t === 'HT' || t === 'NET HT') val = ht;
    else if (t.indexOf('TVA') === 0 && /20/.test(t)) val = tva;
    else if (t === 'TOTAL TTC' || t === 'TTC') val = Math.round((ht + tva) * 100) / 100;
    if (val === null) continue;
    for (var c2 = c + 1; c2 < v[r].length; c2++) {   // la case du montant : la première à droite qui n'est pas un libellé
      if (typeof v[r][c2] === 'number' || String(v[r][c2]).charAt(0) === '#' || String(v[r][c2]).trim() === '' && c2 === v[r].length - 1 || /^=/.test(String(v[r][c2]))) { sh.getRange(r + 1, c2 + 1).setValue(val); break; }
      if (String(v[r][c2]).trim() === '') continue;
      break;
    }
  }
  // 4. n° de page
  var f = sh.getDataRange().getDisplayValues();
  for (r = 0; r < f.length; r++) for (c = 0; c < f[r].length; c++) if (/^\d+\/\d+$/.test(String(f[r][c]).trim())) sh.getRange(r + 1, c + 1).setNumberFormat('@').setValue('1/1');
}

/** Remplace le bloc client SCAPED (nom + adresse) par celui du client TD, partout dans l'onglet. */
function remplacerClientFacture_(sh, lignesClient) {
  var v = sh.getDataRange().getValues();
  for (var r = 0; r < v.length; r++) for (var c = 0; c < v[r].length; c++) {
    if (!/SCAPED|SCA PETROLE/.test(cle_(v[r][c]))) continue;
    // le bloc d'origine : cette case et les cases remplies juste en dessous (adresse), une ligne vide tolérée
    var n = 1, vides = 0;
    for (var k = r + 1; k < Math.min(v.length, r + 6); k++) {
      var t = cle_(v[k][c]);
      if (!t) { if (++vides > 1) break; continue; }
      if (/^(DATE|FACTURE|REF|DEVISE|DESIGNATION|SAS LPB)/.test(t)) break;
      n = k - r + 1; vides = 0;
    }
    for (var i = 0; i < Math.max(n, lignesClient.length); i++) {
      if (r + i >= v.length) break;
      sh.getRange(r + i + 1, c + 1).setValue(i < lignesClient.length ? lignesClient[i] : '');
      v[r + i][c] = '';
    }
  }
}

/** Livraisons SCAPED du mois au planning Carburant, avec le lieu, les m³, le prix, la LVN et le double dépotage. */
function livraisonsScaped_(ss, mois) {
  return plannings_(ss).filter(function (l) {
    return l.activite === 'Carburant' && cle_(l.client).indexOf('SCAPED') >= 0 && Utilities.formatDate(l.date, FUSEAU, 'yyyy-MM') === mois;
  }).sort(function (a, b) { return a.date - b.date || String(a.lvn).localeCompare(String(b.lvn)); });
}

/**
 * Répartit la facture en pages (fonction pure, testée à part).
 * sites : [{ lieu, entete: [lignes de texte], km, prix, livraisons: [{ m3, lvn, jour }], dd: { nb, prix } | null }]
 * zone : nombre de lignes utilisables par page. Renvoie des pages de lignes { type, ... } ('' = ligne vide).
 */
var FORMAT_3DEC_ = '#,##0.000 "€"';   // facture SCAPED : prix unitaires, totaux de ligne, total de page et sous-totaux
function planFactureScaped_(sites, zone, extra, unSiteParPage) {
  // unSiteParPage (facture SCAPED) : chaque lieu commence sur une nouvelle page, en-tête du lieu repris si la page déborde
  var pages = [[]], page = function () { return pages[pages.length - 1]; }, siteCourant = null;
  var nouvelle = function () { var p = []; p.site = siteCourant ? siteCourant.lieu : ''; pages.push(p); };
  var place = function (n) {
    if (page().length + n <= zone) return;
    nouvelle();
    if (unSiteParPage && siteCourant) { siteCourant.entete.forEach(function (t) { ajout({ type: 'texte', texte: t }); }); ajout({ type: '' }); }
  };
  var ajout = function (x) { page().push(x); };
  sites.forEach(function (s) {
    siteCourant = s;
    if (unSiteParPage) { if (page().length) nouvelle(); page().site = s.lieu; }
    else place(s.entete.length + 1 + 2);   // en-tête du site + une livraison au moins sur la même page
    s.entete.forEach(function (t) { ajout({ type: 'texte', texte: t }); });
    ajout({ type: '' });
    s.livraisons.forEach(function (l) {
      place(2);
      ajout({ type: 'transport', m3: l.m3, prix: s.prix });
      ajout({ type: 'lvn', texte: 'LVN ' + l.lvn + ' DU ' + l.jour });
    });
    var fin = (s.km ? 2 : 0) + (s.dd ? 2 : 0);
    if (fin) {
      place(fin);
      if (page().length && page()[page().length - 1].type !== '') ajout({ type: '' });
      if (s.km) { ajout({ type: 'texte', texte: s.km }); ajout({ type: '' }); }
      if (s.dd) { ajout({ type: 'dd', nb: s.dd.nb, prix: s.dd.prix }); ajout({ type: '' }); }
    }
    if (page().length && page().length < zone) ajout({ type: '' });
  });
  (extra || []).forEach(function (x) { place(2); ajout(x); ajout({ type: '' }); });
  pages.forEach(function (p) { while (p.length > zone) p.pop(); });
  return pages;
}

/**
 * Prépare l'onglet « <MOIS> <ANNÉE> » du classeur des factures SCAPED (paramètre ID_FACTURE_SCAPED) :
 * même mise en page que le dernier onglet, une ligne par livraison du planning (m³, prix du dernier mois, LVN),
 * le double dépotage (« DD » au planning), les totaux par page et la page récapitulative.
 * La facture est aussi enregistrée dans FACTURES_CLIENTS pour le contrôle des factures.
 */
function genererFactureScaped(mois, numero) {
  invaliderCache_();
  numero = String(numero || '').trim().toUpperCase().replace(/\s+/g, '');
  if (/^\d{4,}$/.test(numero)) numero = 'FA' + numero;
  if (numero && !/^[A-Z]{1,3}\d{4,}$/.test(numero)) throw new Error('Numéro de facture invalide (ex. FA2019924)');
  var res = genererFactureCarbu_({ mois: mois, numero: numero || null });
  if (numero) {   // numéro suivi, comme la facture TD
    var p = PropertiesService.getScriptProperties(), par = {};
    try { par = JSON.parse(p.getProperty('SCAPED_NUMEROS') || '{}'); } catch (e) {}
    par[mois] = numero; p.setProperty('SCAPED_NUMEROS', JSON.stringify(par));
    var n = function (x) { return +(String(x || '').match(/\d+/) || [0])[0]; };
    if (n(numero) > n(p.getProperty('SCAPED_DERNIER_NUMERO'))) p.setProperty('SCAPED_DERNIER_NUMERO', numero);
  }
  return res;
}

/** N° des factures SCAPED : par mois, et le dernier numéro utilisé (SCAPED ou TD, même suite de numéros). */
function infosFactureScaped_() {
  var p = PropertiesService.getScriptProperties(), par = {};
  try { par = JSON.parse(p.getProperty('SCAPED_NUMEROS') || '{}'); } catch (e) {}
  var n = function (x) { return +(String(x || '').match(/\d+/) || [0])[0]; };
  var a = p.getProperty('SCAPED_DERNIER_NUMERO') || '', b = p.getProperty('TD_DERNIER_NUMERO') || '';
  return { parMois: par, dernier: n(b) > n(a) ? b : a };
}

/**
 * Cœur commun des factures préparées dans le classeur des factures SCAPED (même mise en page) :
 * cfg = { mois, nomOnglet?, numero?, dateFac?, livraisons? (sinon SCAPED du mois), td? : facture THEVENIN DUCROT
 *         (client et réf. client remplacés, prix du planning, ligne d'indexation) }.
 */
function genererFactureCarbu_(cfg) {
  var mois = cfg.mois, td = !!cfg.td;
  var ss = classeur_();
  if (!/^\d{4}-\d{2}$/.test(String(mois || ''))) throw new Error('Mois invalide : écrivez AAAA-MM (ex. 2026-09)');
  var fac = classeurParam_(ss, 'ID_FACTURE_SCAPED');
  if (!fac) throw new Error('Collez le lien du Google Sheet des factures SCAPED dans PARAMETRES (ID_FACTURE_SCAPED)');
  var an = +mois.slice(0, 4), mo = +mois.slice(5, 7), nomOnglet = cfg.nomOnglet || MOIS_MAJ[mo - 1] + ' ' + an;
  var cleMois = function (nom) {
    var n = cle_(nom), m = MOIS_MAJ.filter(function (x) { return n.indexOf(x) === 0; })[0], a = (n.match(/(20\d\d)/) || [])[1];
    return m && a ? +a * 100 + MOIS_MAJ.indexOf(m) + 1 : null;
  };
  // Modèle : le dernier onglet mensuel avant le mois facturé (à défaut le plus récent)
  var onglets = fac.getSheets().filter(function (sh) { return cleMois(sh.getName()); })
    .sort(function (a, b) { return cleMois(a.getName()) - cleMois(b.getName()); });
  var avant = onglets.filter(function (sh) { return cleMois(sh.getName()) < an * 100 + mo; });
  var modele = avant[avant.length - 1] || onglets[onglets.length - 1];
  if (!modele) throw new Error('Aucun onglet mensuel (ex. « AOUT 2026 ») dans le classeur des factures SCAPED pour servir de modèle');
  if (cle_(modele.getName()) === cle_(nomOnglet)) throw new Error('L\'onglet ' + nomOnglet + ' est le seul modèle disponible');
  var mv = modele.getDataRange().getValues(), nbCol = Math.max(7, modele.getLastColumn());
  var colA = mv.map(function (l) { return cle_(l[0]); });
  // Structure d'une page du modèle
  var debuts = []; colA.forEach(function (t, i) { if (t.indexOf('SAS LPB') === 0) debuts.push(i); });
  if (debuts.length < 2) throw new Error('Mise en page du modèle « ' + modele.getName() + ' » non reconnue (en-tête « SAS LPB TRANSPORTS » répété à chaque page)');
  var hauteur = debuts[1] - debuts[0];
  var ligneDe = function (test, depuis, jusqu) { for (var i = depuis; i < jusqu; i++) if (test(mv[i], i)) return i; return -1; };
  var rDesig = ligneDe(function (l) { return cle_(l[0]) === 'DESIGNATION'; }, 0, hauteur);
  var rTotal = ligneDe(function (l) { return l.some(function (x) { return cle_(x) === 'TOTAL HT'; }); }, 0, hauteur);
  var cTotal = mv[rTotal].map(cle_).indexOf('TOTAL HT');
  var rRef = ligneDe(function (l) { return cle_(l[0]).indexOf('REF') === 0; }, 0, hauteur);
  if (rDesig < 0 || rTotal < 0) throw new Error('Modèle non reconnu : lignes « Désignation » et « TOTAL HT » introuvables');
  var zone = rTotal - 1 - (rDesig + 1);   // lignes utilisables entre l'en-tête du tableau et TOTAL HT
  var rTrans = ligneDe(function (l) { return cle_(l[0]).indexOf('TRANSPORT') === 0; }, rDesig, rTotal);
  var rRecap = ligneDe(function (l) { return cle_(l[0]).indexOf('SOUS TOTAL PAGE') === 0; }, 0, mv.length);
  if (rTrans < 0 || rRecap < 0) throw new Error('Modèle non reconnu : ligne « TRANSPORTS CARBURANT » ou « Sous total page » introuvable');
  var recapDebut = debuts.filter(function (d) { return d <= rRecap; }).pop(), recapFin = mv.length - 1, hRecap = recapFin - recapDebut + 1;
  // Ce que le modèle apprend : en-têtes des sites, ligne KM, prix unitaire exact, prix du double dépotage
  var infos = {}, prixDD = null, siteCourant = null;
  mv.forEach(function (l, i) {
    var t = cle_(l[0]);
    var apresChargement = i > 0 && cle_(mv[i - 1][0]).indexOf('CHARGEMENT') === 0;
    if (t && (/^ITM\b/.test(t) || apresChargement) && !/TRANSPORT|DEPOTAGE|\bKM\b/.test(t)) {
      // en-tête de site : « ITM SALERNES 83 » ou « SALERNES » sous la ligne « Chargement » ; écrit désormais « SALERNES »
      var lieuTxt = t.replace(/^ITM\s+/, '').replace(/\s+\d{2,3}$/, '').trim();
      siteCourant = infos[lieuTxt] = infos[lieuTxt] || { entete: [], km: '', prix: null };
      siteCourant.entete = (apresChargement ? [String(mv[i - 1][0])] : []).concat([lieuTxt]);
    } else if (siteCourant && /\bKM\b.*\bTK\b/.test(t)) siteCourant.km = siteCourant.km || String(l[0]);
    else if (siteCourant && t.indexOf('TRANSPORT') === 0 && siteCourant.prix === null) siteCourant.prix = nombre_(l[4], null);
    if (t.indexOf('DOUBLE DEPOTAGE') === 0) prixDD = nombre_(l[4], null);
  });
  // Livraisons du planning, par site (ordre des sites du modèle, puis les nouveaux)
  var livs = cfg.livraisons || livraisonsScaped_(ss, mois);
  if (!livs.length) throw new Error('Aucune livraison ' + (td ? 'THEVENIN DUCROT' : 'SCAPED') + ' au planning Carburant ' + (cfg.periode || 'en ' + nomMois_(mois)));
  var sansLieu = livs.filter(function (l) { return !String(l.lieu || '').trim(); });
  if (sansLieu.length && !td) throw new Error(sansLieu.length + ' livraison(s) SCAPED sans lieu de livraison lu au planning Carburant (' +
    sansLieu.slice(0, 5).map(function (l) { return Utilities.formatDate(l.date, FUSEAU, 'dd/MM'); }).join(', ') + (sansLieu.length > 5 ? '…' : '') +
    ') : vérifiez la colonne « LIEU DE LIVRAISON » de l\'onglet du mois (titre et cases remplies : ORGON, SALERNES, MALLEMORT…)');
  var avert = [], parSite = {}, ordre = Object.keys(infos);
  livs.forEach(function (l) {
    // facture TD : inchangée, toutes les livraisons sous « FOS SUR MER / BRIGNOLES » quel que soit le lieu lu au planning
    var k = td ? '' : cle_(l.lieu), connu = td ? '' : ordre.filter(function (o) { return memeLieu_(o, k); })[0] || k;
    if (ordre.indexOf(connu) < 0) ordre.push(connu);
    (parSite[connu] = parSite[connu] || []).push(l);
  });
  var sites = ordre.filter(function (k) { return parSite[k]; }).map(function (k) {
    var chg = (parSite[k].map(function (l) { return l.chargement; }).filter(String)[0] || 'FOS SUR MER').toUpperCase();
    var inf = td ? { entete: [chg + ' / ' + (k || 'BRIGNOLES')], km: '', prix: null } : infos[k] || { entete: ['Chargement : DPF FOS CODE 13011', k], km: '', prix: null };
    if (!td && !infos[k]) avert.push('Nouveau lieu ' + k + ' : vérifiez son en-tête et ajoutez la ligne « KM - TK - TF »');
    var prixPl = parSite[k].map(function (l) { return l.prix; }).filter(function (x) { return x; });
    var pp = prixPl.length ? prixPl.sort(function (a, b) { return prixPl.filter(function (x) { return x === b; }).length - prixPl.filter(function (x) { return x === a; }).length; })[0] : null;
    // prix exact du dernier mois (3 décimales) s'il correspond au prix arrondi du planning ; sinon le prix du planning
    var prix = inf.prix !== null && (pp === null || Math.abs(inf.prix - pp) < 0.006) ? inf.prix : pp;
    if (prix === null) throw new Error('Prix introuvable pour ' + k + ' (ni au planning ni dans le modèle)');
    if (inf.prix !== null && pp !== null && Math.abs(inf.prix - pp) >= 0.006) avert.push(k + ' : prix du planning ' + pp + ' € au lieu de ' + inf.prix + ' € le mois dernier (nouveau tarif ?)');
    parSite[k].forEach(function (l) {
      if (!l.lvn) avert.push(k + ' ' + Utilities.formatDate(l.date, FUSEAU, 'dd/MM') + ' : LVN manquante au planning');
      if (!l.m3) avert.push(k + ' ' + Utilities.formatDate(l.date, FUSEAU, 'dd/MM') + ' : m³ manquants au planning');
    });
    var nbDD = parSite[k].filter(function (l) { return l.dd; }).length;
    if (nbDD && prixDD === null) avert.push('Prix du double dépotage introuvable dans le modèle : 45 € appliqués');
    return { lieu: k, entete: inf.entete, km: inf.km, prix: prix,
      livraisons: parSite[k].map(function (l) { return { m3: l.m3 || Math.round((l.litres || 0) / 1000), lvn: l.lvn || '?', jour: Utilities.formatDate(l.date, FUSEAU, 'dd/MM') }; }),
      dd: nbDD ? { nb: nbDD, prix: prixDD === null ? 45 : prixDD } : null };
  });
  // TD : ligne d'indexation (% TD du mois saisi dans Activité) sous les livraisons
  var extra = [];
  if (td) {
    var pctTD = (indexationGasoil_(ss)[mois] || {}).TD_BRIGNOLES;
    if (pctTD === undefined || pctTD === null) throw new Error('Saisissez d\'abord le % TD de ' + nomMois_(mois) + ' (site > Activité > Indexation gasoil > onglet TD)');
    var baseTD = 0;
    sites.forEach(function (s2) { s2.livraisons.forEach(function (l) { baseTD += Math.round(l.m3 * s2.prix * 100) / 100; }); if (s2.dd) baseTD += s2.dd.nb * s2.dd.prix; });
    extra.push({ type: 'index', texte: 'INDEXATION CARBURANT : + ' + pctTD + ' %', montant: Math.round(baseTD * pctTD) / 100, pct: pctTD });
  }
  var pages = planFactureScaped_(sites, zone, extra, !td);
  // Onglet du mois : remplacé s'il existe déjà
  var ancien = fac.getSheetByName(nomOnglet);
  if (ancien) fac.deleteSheet(ancien);
  var sh = modele.copyTo(fac).setName(nomOnglet);
  fac.setActiveSheet(sh); fac.moveActiveSheet(fac.getSheets().length);
  var nbLignes = pages.length * hauteur + hRecap;
  if (sh.getMaxRows() < nbLignes) sh.insertRowsAfter(sh.getMaxRows(), nbLignes - sh.getMaxRows());
  sh.getRange(1, 1, sh.getMaxRows(), nbCol).breakApart().clear();
  var dateFac = cfg.dateFac || new Date(an, mo, 0), numero = cfg.numero || 'FA' + ('0' + mo).slice(-2) + an, nbPages = pages.length + 1;
  var poser = function (base, srcDebut, n) {   // copie un bloc d'une page du modèle (mise en page + textes fixes)
    modele.getRange(srcDebut + 1, 1, n, nbCol).copyTo(sh.getRange(base, 1));
    for (var k0 = 0; k0 < n; k0++) { var hh = modele.getRowHeight(srcDebut + k0 + 1); if (hh) sh.setRowHeight(base + k0, hh); }
    for (var k = 0; k < n && srcDebut + k < mv.length; k++) {   // date et numéro, à leur place dans ce bloc
      var t = cle_(mv[srcDebut + k][0]);
      if (t.indexOf('DATE') === 0) sh.getRange(base + k, 2).setValue(dateFac);
      if (t.indexOf('FACTURE N') === 0) sh.getRange(base + k, 2).setValue(numero);
      if (td && t.indexOf('REF') === 0) sh.getRange(base + k, 2).setNumberFormat('@').setValue(cfg.refClient || '');
    }
  };
  var pageNoDe = function (srcDebut, n) {   // case du n° de page (« 1/5 ») : une date au format j/m (ou ce texte) sous le TOTAL
    for (var k = n - 1; k > 0; k--) {
      var l = mv[srcDebut + k] || [];
      if (cle_(l[0]).indexOf('DATE') === 0) break;   // remonté jusqu'à l'en-tête : pas de n° de page
      for (var c2 = 1; c2 < l.length; c2++) if (l[c2] instanceof Date || /^\d{1,2}\/\d{1,2}$/.test(String(l[c2]).trim())) return [k, c2];
    }
    return null;
  };
  var fmt = function (r) { return modele.getRange(r + 1, 1, 1, nbCol); };
  var ligneTotaux = [], totalHT = 0;
  pages.forEach(function (lignes, ip) {
    var base = ip * hauteur + 1, r0 = base + rDesig + 1;
    poser(base, debuts[0], hauteur);
    sh.getRange(r0, 1, zone + 1, nbCol).breakApart().clearContent();
    lignes.forEach(function (x, k) {
      var r = r0 + k, cel = sh.getRange(r, 1, 1, 7);
      if (x.type === 'texte') sh.getRange(r, 1).setValue(x.texte);
      else if (x.type === 'lvn') { fmt(rTrans + 1).copyTo(sh.getRange(r, 1), { formatOnly: true }); sh.getRange(r, 1).setValue(x.texte); }
      else if (x.type === 'index') {
        fmt(rTrans).copyTo(sh.getRange(r, 1), { formatOnly: true });
        cel.setValues([[x.texte, '', '', 1, x.montant, 0.2, '=D' + r + '*E' + r]]);
        totalHT += x.montant;
      }
      else if (x.type === 'transport' || x.type === 'dd') {
        fmt(rTrans).copyTo(sh.getRange(r, 1), { formatOnly: true });
        cel.setValues([[x.type === 'dd' ? 'DOUBLE DEPOTAGE' : 'TRANSPORTS CARBURANT', '', '', x.type === 'dd' ? x.nb : x.m3, x.prix, 0.2, '=D' + r + '*E' + r]]);
        if (!td) { sh.getRange(r, 5).setNumberFormat(FORMAT_3DEC_); sh.getRange(r, 7).setNumberFormat(FORMAT_3DEC_); }   // SCAPED : prix et totaux à 3 décimales
        totalHT += Math.round((x.type === 'dd' ? x.nb : x.m3) * x.prix * 100) / 100;
      }
    });
    var rt = base + rTotal;
    sh.getRange(rt, cTotal + 2).setFormula('=SUM(G' + r0 + ':G' + (r0 + zone) + ')');
    if (!td) sh.getRange(rt, cTotal + 2).setNumberFormat(FORMAT_3DEC_);
    ligneTotaux.push(rt);
    var pn = pageNoDe(debuts[0], hauteur); if (pn) sh.getRange(base + pn[0], pn[1] + 1).setNumberFormat('@').setValue((ip + 1) + '/' + nbPages);
  });
  // Page récapitulative
  var baseR = pages.length * hauteur + 1, decal = rRecap - recapDebut;
  poser(baseR, recapDebut, hRecap);
  var rv = mv.slice(recapDebut, recapFin + 1);
  var rMode = rv.map(function (l) { return cle_(l[0]); }).findIndex(function (t) { return t.indexOf('MODE DE REGLEMENT') === 0; });
  var colSous = rv[decal].map(function (x) { return String(x).charAt(0) === '=' ? 1 : 0; }).indexOf(1);
  var cS = colSous >= 0 ? colSous : 5;
  for (var k = decal; k < (rMode > 0 ? rMode : decal + 18); k++) sh.getRange(baseR + k, 1, 1, nbCol).clearContent();
  var lignesSous = [];
  ligneTotaux.forEach(function (rt, i) {
    var r = baseR + decal + i * 2;
    sh.getRange(r, 1).setValue('Sous total page ' + (i + 1) + (!td && pages[i] && pages[i].site ? ' - ' + pages[i].site : ''));
    sh.getRange(r, cS + 1).setFormula('=G' + rt);
    if (!td) sh.getRange(r, cS + 1).setNumberFormat(FORMAT_3DEC_);
    lignesSous.push(colonneLettre_(cS + 1) + r);
  });
  var rHT = rv.map(function (l) { return l.map(cle_); }).findIndex(function (l) { return l.indexOf('H.T') >= 0 || l.indexOf('HT') >= 0; });
  if (rHT >= 0) {
    var cLib = rv[rHT].map(cle_).indexOf('H.T') >= 0 ? rv[rHT].map(cle_).indexOf('H.T') : rv[rHT].map(cle_).indexOf('HT');
    var cVal = colonneLettre_(cLib + 2), rH = baseR + rHT;
    sh.getRange(rH, cLib + 2).setFormula('=' + lignesSous.join('+'));
    sh.getRange(rH + 1, cLib + 2).setFormula('=' + cVal + rH + '*20/100');
    sh.getRange(rH + 2, cLib + 2).setFormula('=' + cVal + rH + '+' + cVal + (rH + 1));
  }
  var pnR = pageNoDe(recapDebut, hRecap); if (pnR) sh.getRange(baseR + pnR[0], pnR[1] + 1).setNumberFormat('@').setValue(nbPages + '/' + nbPages);
  var finUtile = baseR + hRecap - 1;
  if (sh.getMaxRows() > finUtile) sh.deleteRows(finUtile + 1, sh.getMaxRows() - finUtile);
  if (td) { remplacerClientFacture_(sh, cfg.client || []); compacterFactureTD_(sh, totalHT, pages.length === 1); }
  SpreadsheetApp.flush();
  // Enregistrement pour le contrôle des factures (FACTURES_CLIENTS)
  var refClient = td ? (cfg.refClient || '') : rRef >= 0 ? String(mv[rRef][1] || '') : '';
  var lignesF = [];
  sites.forEach(function (s) {
    s.livraisons.forEach(function (l) { lignesF.push({ nature: 'TRANSPORT', lieu: s.lieu, quantite: l.m3, prix: s.prix, montant: Math.round(l.m3 * s.prix * 100) / 100, lvn: l.lvn, dateLvn: l.jour }); });
    if (s.dd) lignesF.push({ nature: 'DEPOTAGE', lieu: s.lieu, quantite: s.dd.nb, prix: s.dd.prix, montant: s.dd.nb * s.dd.prix });
  });
  extra.forEach(function (x) { lignesF.push({ nature: 'INDEXATION', lieu: '', quantite: 1, prix: x.montant, montant: x.montant, indexPct: x.pct }); });
  try {
    deposerFacture({ numero: numero, date: Utilities.formatDate(dateFac, FUSEAU, 'yyyy-MM-dd'), mois: mois, societe: 'LPB', client: td ? 'THEVENIN & DUCROT' : 'SCA PETROLE & DERIVES (SCAPED)',
      refClient: refClient, activite: 'Carburant', lignes: lignesF, netHT: Math.round(totalHT * 100) / 100 }, '', '');
  } catch (e) { avert.push('Facture préparée mais non enregistrée pour le contrôle : ' + e.message); }
  return { onglet: nomOnglet, numero: numero, url: fac.getUrl() + '#gid=' + sh.getSheetId(), livraisons: livs.length, pages: nbPages,
    totalHT: Math.round(totalHT * 100) / 100, sites: sites.map(function (s) { return { lieu: s.lieu, nb: s.livraisons.length, m3: s.livraisons.reduce(function (t, l) { return t + l.m3; }, 0), prix: s.prix, dd: s.dd ? s.dd.nb : 0 }; }),
    avertissements: avert };
}

// ---------------------------------------------------------------------------
// Péages Intermarché : relevés de badge (CSV, à la quinzaine) -> contrat de chaque trajet -> planning des péages
// ---------------------------------------------------------------------------

/** Index des tournées Inter : 'IMMAT|AAAA-MM-JJ' -> [n° de contrat…] */
function tourneesParCamion_(ss) {
  var idx = {};
  plannings_(ss).forEach(function (l) {
    if (l.activite !== 'Inter') return;
    var jour = Utilities.formatDate(l.date, FUSEAU, 'yyyy-MM-dd'), c = l.numContrat || '?';
    var ajoute = function (k) { var x = idx[k] = idx[k] || []; if (x.indexOf(c) < 0) x.push(c); };
    if (l.camion) ajoute(plaque_(l.camion) + '|' + jour);
    if (l.chauffeur) ajoute('CH|' + cle_(l.chauffeur) + '|' + jour);
  });
  return idx;
}

/**
 * Depuis le site : enregistre un relevé de badge lu dans le navigateur.
 * r = { facture: 'FR26009960632', lignes: [{ immat, dateEntree, heureEntree, gareEntree, autorouteEntree, dateSortie, heureSortie,
 *       gareSortie, autorouteSortie, societe, km, ht, ttc }] } (dates AAAA-MM-JJ, seuls les trajets facturés sur ce relevé).
 * Chaque trajet reçoit le contrat de la tournée Inter du même camion le même jour (planning Inter, colonne CAMION) ;
 * les camions sans aucune tournée Inter sur le relevé (carburant…) sont écartés. Le planning des péages est affiché sur le site (téléchargeable en Excel).
 */
function deposerPeages(r) {
  invaliderCache_();   // les données gardées en mémoire ne sont plus à jour
  if (!r || !Array.isArray(r.lignes) || !r.lignes.length) throw new Error('Aucun trajet lu dans le relevé');
  var soc = societeReleve_(r.societe);
  if (!soc) throw new Error('Indiquez si ce relevé est celui de GLEYZES ou de LPB');
  // badges cochés au dépôt (mémorisés par société pour les relevés suivants)
  var gardes = Array.isArray(r.garder) ? r.garder.map(plaque_) : null;
  if (gardes) PropertiesService.getScriptProperties().setProperty('PEAGES_GARDES_' + soc.toUpperCase(), JSON.stringify(gardes));
  var ss = classeur_(), p = lireParametres_(ss), prefixe = String(p.PREFIXE_PEAGES_REMBOURSES || '7531').trim();
  // Mois et quinzaine du relevé : ceux de la majorité des trajets
  var compte = {};
  r.lignes.forEach(function (l) { var d = l.dateSortie || l.dateEntree; if (d) { var k = d.slice(0, 7) + '|' + (+d.slice(8, 10) <= 15 ? 1 : 2); compte[k] = (compte[k] || 0) + 1; } });
  var maj = Object.keys(compte).sort(function (a, b) { return compte[b] - compte[a]; })[0];
  if (!maj) throw new Error('Dates illisibles dans le relevé');
  var mois = maj.split('|')[0], quinz = +maj.split('|')[1];
  var maintenant = new Date(), propre = function (x) { return String(x === undefined || x === null ? '' : x).replace(/^[=+\-@]/, "'$&").slice(0, 80); };
  // Tous les trajets sont gardés (contrat et statut calculés ensuite : un badge « écarté » peut être réaffecté à un autre camion)
  var lignes = r.lignes.map(function (l) {
    return [mois, quinz, propre(r.facture), plaque_(l.immat), dateDepuisTexte_(l.dateEntree) || '', propre(l.heureEntree), propre(l.gareEntree), propre(l.autorouteEntree),
      dateDepuisTexte_(l.dateSortie) || '', propre(l.heureSortie), propre(l.gareSortie), propre(l.autorouteSortie), propre(l.societe), nombre_(l.km, ''),
      nombre_(l.ht, 0), nombre_(l.ttc, 0), '', '', maintenant, '', soc, gardes ? (gardes.indexOf(plaque_(l.immat)) >= 0 ? 'OUI' : 'NON') : ''];
  });
  var verrou = LockService.getScriptLock();
  verrou.waitLock(15000);
  try {
    var sh = ss.getSheetByName('PEAGES');
    if (!sh) { sh = ss.insertSheet('PEAGES'); sh.setFrozenRows(1); }
    sh.getRange(1, 1, 1, FEUILLES.PEAGES.length).setValues([FEUILLES.PEAGES]).setFontWeight('bold');
    var garder = lireTable_(sh).filter(function (x) { return String(x.Facture_Badge) !== String(r.facture); })
      .map(function (x) { return FEUILLES.PEAGES.map(function (h) { return x[h] === undefined ? '' : x[h]; }); });
    var tout = garder.concat(lignes);
    if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, Math.max(FEUILLES.PEAGES.length, sh.getLastColumn())).clearContent();
    if (tout.length) sh.getRange(2, 1, tout.length, FEUILLES.PEAGES.length).setValues(tout);
  } finally {
    verrou.releaseLock();
  }
  recalculerPeages_(ss, mois);
  var miennes = peages_(ss).filter(function (l) { return String(l.Facture_Badge) === String(r.facture); });
  var somme = function (f) { return Math.round(miennes.filter(f).reduce(function (t, l) { return t + nombre_(l.Montant_HT, 0); }, 0) * 100) / 100; };
  var uniques = function (a) { return a.filter(function (v, i) { return a.indexOf(v) === i; }); };
  return { mois: mois, quinzaine: quinz, societe: soc, trajets: miennes.filter(function (l) { return l.Rembourse !== 'ÉCARTÉ'; }).length,
    camions: uniques(miennes.filter(function (l) { return l.Rembourse !== 'ÉCARTÉ'; }).map(function (l) { return l.Immatriculation; })),
    ecartes: uniques(miennes.filter(function (l) { return l.Rembourse === 'ÉCARTÉ'; }).map(function (l) { return l.Immatriculation; })),
    rembourseHT: somme(function (l) { return l.Rembourse === 'OUI'; }), nonRembourseHT: somme(function (l) { return l.Rembourse === 'NON'; }),
    aAffecter: uniques(miennes.filter(function (l) { return l.Rembourse === 'À AFFECTER'; }).map(function (l) { return l.Immatriculation + ' ' + String(l.Date_Sortie || l.Date_Entree).slice(8, 10) + '/' + String(l.Date_Sortie || l.Date_Entree).slice(5, 7); })) };
}

/** Règles permanentes de rapprochement des péages (onglet PEAGES_REGLES). Types :
 *  BADGE     : le badge X correspond au camion Y (période facultative)
 *  SEULEMENT : ne prendre en compte que ces immatriculations (badge ou camion) — dès qu'il y en a une, les autres sont écartées
 *  IGNORER   : toujours écarter ce badge / ce camion
 *  CHAUFFEUR : tel chauffeur avait ce camion sur la période → contrats de ses tournées (planning Inter, colonne CHAUFFEUR)
 *  CONTRAT   : contrat à utiliser pour ce camion quand le planning n'a pas de tournée ce jour-là
 *  NOTE      : simple information (rappel affiché au dépôt) */
var TYPES_REGLES_PEAGES = ['BADGE', 'CHAUFFEUR', 'SEULEMENT', 'IGNORER', 'CONTRAT', 'NOTE'];
function reglesPeages_(ss) {
  var sh = ss.getSheetByName('PEAGES_REGLES');
  var iso = function (v) { return v instanceof Date ? Utilities.formatDate(v, FUSEAU, 'yyyy-MM-dd') : String(v || '').trim(); };
  return (sh ? lireTable_(sh) : []).map(function (l) {
    var badges = String(l.Badge || '').split(/[,;\/\n]+|\s+ET\s+|\s{2,}/i).map(plaque_).filter(String);
    return { type: cle_(l.Type), badge: badges.join(', '), badges: badges, camion: plaque_(l.Camion), chauffeur: cle_(l.Chauffeur), contrat: String(l.Contrat || '').replace(/\.0+$/, '').replace(/[^\d\/]/g, ''),
      du: iso(l.Du), au: iso(l.Au), note: String(l.Note || '') };
  }).filter(function (r) { return TYPES_REGLES_PEAGES.indexOf(r.type) >= 0; });
}

/** Depuis le site : remplace toutes les règles, puis recalcule les mois de péages déjà déposés. */
function enregistrerReglesPeages(liste) {
  invaliderCache_();   // les données gardées en mémoire ne sont plus à jour
  if (!Array.isArray(liste)) throw new Error('Données invalides');
  var propre = function (x) { return String(x === undefined || x === null ? '' : x).replace(/^[=+\-@]/, "'$&").slice(0, 500); };
  var ss = classeur_(), tous = peages_(ss), connus = {}, corriges = [];
  tous.forEach(function (l) { var b = plaque_(l.Immatriculation); if (b) connus[b] = 1; });
  // immatriculation mal tapée (GD0412ZC) : on prend le badge connu le plus proche (une lettre en trop, en moins ou différente)
  var corriger = function (b) {
    if (!b || connus[b] || !Object.keys(connus).length) return b;
    var c = procheConnue_(b, connus) || Object.keys(connus).filter(function (k) {
      var long = k.length > b.length ? k : b, court = long === k ? b : k;
      if (long.length !== court.length + 1) return false;
      for (var i = 0; i < long.length; i++) if (long.slice(0, i) + long.slice(i + 1) === court) return true;
      return false;
    })[0];
    if (c) { corriges.push(b + ' → ' + c); return c; }
    return b;
  };
  var lignes = liste.map(function (r, i) {
    var t = cle_(r.type);
    if (TYPES_REGLES_PEAGES.indexOf(t) < 0) throw new Error('Règle ' + (i + 1) + ' : type inconnu');
    var badges = String(r.badge || '').split(/[,;\/\n]+|\s+ET\s+|\s{2,}/i).map(plaque_).filter(String).map(corriger).join(', ');
    if (t !== 'NOTE' && !badges) throw new Error('Règle ' + (i + 1) + ' : immatriculation / badge manquant');
    if (t === 'CHAUFFEUR' && !String(r.chauffeur || '').trim()) throw new Error('Règle ' + (i + 1) + ' : chauffeur manquant');
    if (t === 'BADGE' && !plaque_(r.camion)) throw new Error('Règle ' + (i + 1) + ' : camion réel manquant');
    if (t === 'CONTRAT' && !/^\d{6}/.test(String(r.contrat || ''))) throw new Error('Règle ' + (i + 1) + ' : n° de contrat manquant');
    if (t === 'NOTE' && !String(r.note || '').trim()) throw new Error('Règle ' + (i + 1) + ' : note vide');
    return [t, badges, plaque_(r.camion), propre(String(r.chauffeur || '').trim().toUpperCase()), propre(r.contrat), dateDepuisTexte_(r.du) || '', dateDepuisTexte_(r.au) || '', propre(r.note), new Date()];
  });
  var sh = ss.getSheetByName('PEAGES_REGLES');
  if (!sh) { sh = ss.insertSheet('PEAGES_REGLES'); sh.setFrozenRows(1); }
  sh.getRange(1, 1, 1, FEUILLES.PEAGES_REGLES.length).setValues([FEUILLES.PEAGES_REGLES]).setFontWeight('bold');
  if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, Math.max(FEUILLES.PEAGES_REGLES.length, sh.getLastColumn())).clearContent();
  if (lignes.length) sh.getRange(2, 1, lignes.length, FEUILLES.PEAGES_REGLES.length).setValues(lignes);
  var mois = {}; tous.forEach(function (l) { if (l.Mois) mois[l.Mois] = 1; });
  var cache = {}; Object.keys(mois).sort().slice(-6).forEach(function (m) { recalculerPeages_(ss, m, cache); });
  // effet de chaque règle : trajets gardés / retirés par badge cité
  var effet = {}, inconnus = [];
  lignes.forEach(function (l) { if (l[0] !== 'NOTE') String(l[1]).split(', ').forEach(function (b) { if (b) { effet[b] = { badge: b, gardes: 0, retires: 0 }; if (!connus[b] && Object.keys(connus).length && inconnus.indexOf(b) < 0) inconnus.push(b); } }); });
  peages_(ss).forEach(function (l) { var e = effet[plaque_(l.Immatriculation)]; if (e) { if (l.Rembourse === 'ÉCARTÉ') e.retires++; else e.gardes++; } });
  return { regles: lignes.length, corriges: corriges, inconnus: inconnus, effet: Object.keys(effet).map(function (k) { return effet[k]; }).filter(function (e) { return e.gardes + e.retires; }) };
}

/** Fiches badge (camion réel, période, commentaire, documents) : { 'AAAA-MM|BADGE': {...} } */
function badgesPeages_(ss) {
  var sh = ss.getSheetByName('PEAGES_BADGES'), res = {};
  var iso = function (v) { return v instanceof Date ? Utilities.formatDate(v, FUSEAU, 'yyyy-MM-dd') : String(v || ''); };
  (sh ? lireTable_(sh) : []).forEach(function (l) {
    var m = moisTexte_(l.Mois) || String(l.Mois), b = plaque_(l.Badge); if (!m || !b) return;
    res[m + '|' + b] = { mois: m, badge: b, camionReel: plaque_(l.Camion_Reel), du: iso(l.Du), au: iso(l.Au), commentaire: String(l.Commentaire || ''),
      documents: String(l.Documents || '').split('\n').filter(String).map(function (d) { var p = d.split('|'); return { nom: p[0], url: p.slice(1).join('|') }; }) };
  });
  return res;
}

/**
 * Recalcule contrat et statut des trajets d'un mois : camion = celui du badge, ou le « camion réel » de la fiche badge
 * sur sa période ; contrat = tournée Inter de ce camion le même jour. Statut : OUI / NON (remboursé ou pas),
 * À AFFECTER (badge Intermarché, jour sans tournée), ÉCARTÉ (badge sans aucune tournée Intermarché ce mois-là).
 * Les contrats saisis à la main (✎) sont conservés.
 */
// Quand la façon de rattacher les péages aux tournées change, les relevés déjà déposés sont recalculés une fois, tout seuls
var VERSION_CALCUL_PEAGES = '2026-12-28 tournees-nuit';
function verifierRecalculPeages_(ss) {
  var p = PropertiesService.getScriptProperties();
  if (p.getProperty('VERSION_CALCUL_PEAGES') === VERSION_CALCUL_PEAGES) return;
  recalculerTousPeages_(ss);
  p.setProperty('VERSION_CALCUL_PEAGES', VERSION_CALCUL_PEAGES);
}
function recalculerTousPeages_(ss) {
  var mois = {}; peages_(ss).forEach(function (l) { if (l.Mois) mois[l.Mois] = 1; });
  var cache = {}; Object.keys(mois).sort().forEach(function (m) { recalculerPeages_(ss, m, cache); });
  return Object.keys(mois).length;
}
/** Depuis le site : recalcule les contrats de tous les relevés de péages déjà déposés. */
function recalculerTousPeages() { invaliderCache_(); return recalculerTousPeages_(classeur_()); }

function recalculerPeages_(ss, mois, cache) {
  var sh = ss.getSheetByName('PEAGES'); if (!sh || sh.getLastRow() < 2) return;
  var prefixe = String(lireParametres_(ss).PREFIXE_PEAGES_REMBOURSES || '7531').trim();
  // cache : plannings lus une seule fois quand plusieurs mois sont recalculés
  var idx = cache ? (cache.idx = cache.idx || tourneesParCamion_(ss)) : tourneesParCamion_(ss), fiches = badgesPeages_(ss), regles = reglesPeages_(ss);
  var dans = function (r, jour) { return (!r.du || jour >= r.du) && (!r.au || jour <= r.au); };
  var seulement = regles.filter(function (r) { return r.type === 'SEULEMENT'; });
  var vise = function (r, badge, camion) { return r.badges.indexOf(badge) >= 0 || r.badges.indexOf(camion) >= 0; };
  // chauffeurs du planning Inter (pour retrouver « LOIC » dans « LOIC DUPONT »)
  var chauffeurs = {}; Object.keys(idx).forEach(function (k) { if (k.indexOf('CH|') === 0) chauffeurs[k.split('|')[1]] = 1; });
  var tourneesChauffeur = function (nom, jour) {
    var mots = function (x) { return x.split(/[^A-Z]+/).filter(String); }, n = mots(cle_(nom)), res = [];
    var noms = Object.keys(chauffeurs).filter(function (c) { var m = mots(c), court = m.length < n.length ? m : n, long = court === m ? n : m;
      return court.length && court.every(function (w) { return long.indexOf(w) >= 0; }); });
    noms.forEach(function (c) { (idx['CH|' + c + '|' + jour] || []).forEach(function (x) { if (res.indexOf(x) < 0) res.push(x); }); });
    return res;
  };
  var v = sh.getRange(1, 1, sh.getLastRow(), Math.max(FEUILLES.PEAGES.length, sh.getLastColumn())).getValues(), e = v[0].map(String);
  var col = function (h) { return e.indexOf(h); }, cM = col('Mois'), cI = col('Immatriculation'), cDE = col('Date_Entree'), cDS = col('Date_Sortie'), cC = col('Contrat'), cR = col('Rembourse'), cMa = col('Manuel'), cG = col('Garder');
  var iso = function (x) { return x instanceof Date ? Utilities.formatDate(x, FUSEAU, 'yyyy-MM-dd') : String(x || ''); };
  var lignes = [], parBadge = {};
  for (var i = 1; i < v.length; i++) {
    if ((moisTexte_(v[i][cM]) || String(v[i][cM])) !== mois) continue;
    var badge = plaque_(v[i][cI]), dE = iso(v[i][cDE]), dS = iso(v[i][cDS]), jour = dS || dE, f = fiches[mois + '|' + badge];
    // camion réel : fiche du mois, sinon règle « le badge X correspond au camion Y »
    var rb = regles.filter(function (r) { return r.type === 'BADGE' && r.badges.indexOf(badge) >= 0 && r.camion && dans(r, jour); })[0];
    var camion = f && f.camionReel && (!f.du || jour >= f.du) && (!f.au || jour <= f.au) ? f.camionReel : (rb ? rb.camion : badge);
    var manuel = cMa >= 0 && String(v[i][cMa]) === 'OUI';
    // choix fait au dépôt (cases à cocher) : OUI = dans le fichier quoi qu'il arrive, NON = retiré ; vide = ancien relevé (règles et écart automatique)
    var garde = cG >= 0 ? String(v[i][cG]) : '';
    var ignore = garde === 'NON' ? true : garde === 'OUI' ? false : regles.some(function (r) { return r.type === 'IGNORER' && vise(r, badge, camion) && dans(r, jour); }) ||
      (seulement.length && !seulement.some(function (r) { return vise(r, badge, camion) && dans(r, jour); }));
    // « LOIC a pris le FS238WL à partir du 21/09 » : les tournées de ce chauffeur ce jour-là
    var cands = [], rch = regles.filter(function (r) { return r.type === 'CHAUFFEUR' && r.chauffeur && vise(r, badge, camion) && dans(r, jour); });
    rch.forEach(function (r) { [dE, dS].forEach(function (x) { if (!cands.length && x) cands = tourneesChauffeur(r.chauffeur, x); }); });
    [dE, dS].forEach(function (x) { if (!cands.length && x && idx[camion + '|' + x]) cands = idx[camion + '|' + x]; });
    var rc = !cands.length ? regles.filter(function (r) { return r.type === 'CONTRAT' && r.contrat && vise(r, badge, camion) && dans(r, jour); })[0] : null;
    var contrat = manuel ? String(v[i][cC] || '') : (rc ? rc.contrat : cands.join('/'));
    // « ne pas prendre en compte » l'emporte même sur un contrat corrigé à la main
    lignes.push({ i: i, badge: badge, contrat: ignore && !manuel ? '' : contrat, ignore: !!ignore, garde: garde === 'OUI', camion: camion, jour: jour,
      cands: !manuel && !rc && cands.length > 1 ? cands : null }); // contrat manuel conservé si la règle est retirée
    if (contrat && !ignore) parBadge[badge] = 1;
  }
  // Plusieurs tournées le même jour pour le même camion : la journée est découpée à chaque départ du dépôt (gare d'entrée ORANGE…) ;
  // les trajets d'avant le premier départ (approche) vont à la 1re tournée, puis 2e départ = 2e tournée, etc. (ordre du planning)
  var depots = String(lireParametres_(ss).PEAGES_GARES_DEPART || 'ORANGE').split(/[,;\/]+/).map(cle_).filter(String);
  var cGE = col('Gare_Entree'), cHE = col('Heure_Entree');
  var heure = function (x) { return x instanceof Date ? Utilities.formatDate(x, FUSEAU, 'HH:mm:ss') : String(x || ''); };
  var cGS = col('Gare_Sortie'), auDepot = function (x) { var gx = cle_(x); return depots.some(function (d) { return gx.indexOf(d) === 0; }); };
  var ordre = function (a, b) {
    var x = iso(v[a.i][cDE]) + ' ' + heure(cHE >= 0 ? v[a.i][cHE] : ''), y = iso(v[b.i][cDE]) + ' ' + heure(cHE >= 0 ? v[b.i][cHE] : '');
    return x < y ? -1 : x > y ? 1 : a.i - b.i;
  };
  // Tournée de nuit qui passe minuit : les trajets du petit matin (avant PEAGES_HEURE_NUIT, 06:00), tant que le camion n'est pas
  // repassé par le dépôt, appartiennent à la dernière tournée de la veille (même camion)
  var limiteNuit = String(lireParametres_(ss).PEAGES_HEURE_NUIT || '06:00').trim();
  var veille = function (j) { var d = new Date(+j.slice(0, 4), +j.slice(5, 7) - 1, +j.slice(8, 10) - 1); return Utilities.formatDate(d, FUSEAU, 'yyyy-MM-dd'); };
  var parJour = {};
  lignes.forEach(function (l) { if (!l.ignore && l.jour && !(cMa >= 0 && String(v[l.i][cMa]) === 'OUI')) (parJour[l.camion + '|' + l.jour] = parJour[l.camion + '|' + l.jour] || []).push(l); });
  var nuit = [];
  Object.keys(parJour).forEach(function (k) {
    var g = parJour[k].slice().sort(ordre);
    for (var n = 0; n < g.length; n++) {
      var l = g[n], h = heure(cHE >= 0 ? v[l.i][cHE] : '');
      if (auDepot(cGE >= 0 ? v[l.i][cGE] : '') || auDepot(cGS >= 0 ? v[l.i][cGS] : '') || !h || h >= limiteNuit) break;
      l.nuit = true; l.cands = null; nuit.push(l);   // contrat fixé après le découpage des journées (celui du dernier péage de la veille)
    }
  });
  var groupes = {};
  lignes.forEach(function (l) { if (l.cands && !l.ignore) (groupes[l.camion + '|' + l.jour] = groupes[l.camion + '|' + l.jour] || []).push(l); });
  Object.keys(groupes).forEach(function (k) {
    var g = groupes[k].slice().sort(ordre);
    var seg = -1, segs = g.map(function (l) {
      var gare = cGE >= 0 ? cle_(v[l.i][cGE]) : '';
      if (depots.some(function (d) { return gare.indexOf(d) === 0; })) seg++;
      return Math.max(seg, 0);
    });
    if (seg < 0) {   // aucun départ du dépôt ce jour-là : coupure aux plus longues pauses entre deux trajets (une tournée = ses péages, jamais fusionnées)
      var minutes = function (l) { var h = heure(cHE >= 0 ? v[l.i][cHE] : '').match(/(\d{1,2}):(\d{2})/); return h ? +h[1] * 60 + +h[2] : null; };
      var nb = Math.min(g[0].cands.length, g.length), pauses = [];
      for (var n = 1; n < g.length; n++) { var a = minutes(g[n - 1]), b = minutes(g[n]); pauses.push({ n: n, d: a === null || b === null ? 0 : b - a }); }
      var coupures = pauses.sort(function (x, y) { return y.d - x.d; }).slice(0, nb - 1).map(function (x) { return x.n; });
      seg = 0; segs = g.map(function (l, n) { if (coupures.indexOf(n) >= 0) seg++; return seg; });
    }
    g.forEach(function (l, n) { l.contrat = l.cands[Math.min(segs[n], l.cands.length - 1)]; });
  });
  // fin de tournée de nuit : contrat du dernier péage de la veille du même camion (ou, à défaut, de la dernière tournée de la veille au planning)
  nuit.forEach(function (l) {
    var j0 = veille(l.jour), prec = (parJour[l.camion + '|' + j0] || []).filter(function (x) { return !x.nuit && x.contrat; }).sort(ordre);
    var c = prec.length ? prec[prec.length - 1].contrat : ((idx[l.camion + '|' + j0] || []).slice(-1)[0] || '');
    if (c) { l.contrat = c; parBadge[l.badge] = 1; }
  });
  lignes.forEach(function (l) {
    v[l.i][cC] = l.contrat;
    v[l.i][cR] = l.ignore ? 'ÉCARTÉ' : l.contrat ? (l.contrat.split('/').some(function (x) { return x.indexOf(prefixe) === 0; }) ? 'OUI' : 'NON') : (l.garde || parBadge[l.badge] ? 'À AFFECTER' : 'ÉCARTÉ');
  });
  if (lignes.length) sh.getRange(2, cC + 1, v.length - 1, 2).setValues(v.slice(1).map(function (r) { return [r[cC], r[cR]]; }));
}

/** Depuis le site : fiche d'un badge pour un mois (camion réel et période, commentaire), puis recalcul des contrats. */
function enregistrerFicheBadge(f) {
  var mois = String(f && f.mois || ''), badge = plaque_(f && f.badge);
  if (!/^\d{4}-\d{2}$/.test(mois) || !badge) throw new Error('Mois ou badge invalide');
  var ss = classeur_(), sh = ss.getSheetByName('PEAGES_BADGES');
  if (!sh) { sh = ss.insertSheet('PEAGES_BADGES'); sh.setFrozenRows(1); }
  sh.getRange(1, 1, 1, FEUILLES.PEAGES_BADGES.length).setValues([FEUILLES.PEAGES_BADGES]).setFontWeight('bold');
  var propre = function (x) { return String(x === undefined || x === null ? '' : x).replace(/^[=+\-@]/, "'$&").slice(0, 2000); };
  var v = sh.getDataRange().getValues(), ligne = -1;
  for (var i = 1; i < v.length; i++) if ((moisTexte_(v[i][0]) || String(v[i][0])) === mois && plaque_(v[i][1]) === badge) ligne = i + 1;
  var docs = ligne > 0 ? String(v[ligne - 1][6] || '') : '';
  var vals = [[mois, badge, plaque_(f.camionReel), dateDepuisTexte_(f.du) || '', dateDepuisTexte_(f.au) || '', propre(f.commentaire), docs, new Date()]];
  if (ligne > 0) sh.getRange(ligne, 1, 1, vals[0].length).setValues(vals); else sh.getRange(sh.getLastRow() + 1, 1, 1, vals[0].length).setValues(vals);
  recalculerPeages_(ss, mois);
  return true;
}

/** Depuis le site : document joint à la fiche d'un badge (rangé dans Drive : Tableau de bord - Péages Intermarché / AAAA-MM). */
function joindreDocumentPeages(mois, badge, nom, base64, typeMime) {
  if (!/^\d{4}-\d{2}$/.test(String(mois)) || !plaque_(badge)) throw new Error('Mois ou badge invalide');
  var it = DriveApp.getFoldersByName('Tableau de bord - Péages Intermarché'), racine = it.hasNext() ? it.next() : DriveApp.createFolder('Tableau de bord - Péages Intermarché');
  var sous = racine.getFoldersByName(mois), dossier = sous.hasNext() ? sous.next() : racine.createFolder(mois);
  var nomF = plaque_(badge) + ' - ' + String(nom || 'document').replace(/[\\/:*?"<>|]/g, '_').slice(0, 120);
  var url = dossier.createFile(Utilities.newBlob(Utilities.base64Decode(base64), typeMime || 'application/octet-stream', nomF)).getUrl();
  var ss = classeur_(), sh = ss.getSheetByName('PEAGES_BADGES');
  if (!sh) { sh = ss.insertSheet('PEAGES_BADGES'); sh.setFrozenRows(1); }
  sh.getRange(1, 1, 1, FEUILLES.PEAGES_BADGES.length).setValues([FEUILLES.PEAGES_BADGES]).setFontWeight('bold');
  var v = sh.getDataRange().getValues(), ligne = -1;
  for (var i = 1; i < v.length; i++) if ((moisTexte_(v[i][0]) || String(v[i][0])) === mois && plaque_(v[i][1]) === plaque_(badge)) ligne = i + 1;
  var entree = String(nom || 'document').replace(/[|\n]/g, ' ') + '|' + url;
  if (ligne > 0) sh.getRange(ligne, 7, 1, 2).setValues([[(String(v[ligne - 1][6] || '') ? String(v[ligne - 1][6]) + '\n' : '') + entree, new Date()]]);
  else sh.getRange(sh.getLastRow() + 1, 1, 1, 8).setValues([[mois, plaque_(badge), '', '', '', '', entree, new Date()]]);
  return { nom: nom, url: url };
}

/** Lignes PEAGES (dates en texte AAAA-MM-JJ). */
function peages_(ss) {
  var sh = ss.getSheetByName('PEAGES');
  return (sh ? lireTable_(sh) : []).map(function (l) {
    var o = {}; Object.keys(l).forEach(function (k) { o[k] = l[k] instanceof Date ? Utilities.formatDate(l[k], FUSEAU, k.indexOf('Date') === 0 ? 'yyyy-MM-dd' : k.indexOf('Heure') === 0 ? 'HH:mm:ss' : 'yyyy-MM-dd HH:mm') : l[k]; });
    o.Mois = moisTexte_(l.Mois) || String(l.Mois); return o;
  });
}

/** Depuis le site : contrat d'un camion pour un jour (trajets sans tournée au planning, ou correction). Recalcule « remboursé ». */
function affecterPeages(mois, immat, jour, contrat) {
  var ss = classeur_(), sh = ss.getSheetByName('PEAGES'); if (!sh) throw new Error('Aucun péage enregistré');
  var prefixe = String(lireParametres_(ss).PREFIXE_PEAGES_REMBOURSES || '7531').trim();
  var c = String(contrat || '').replace(/[^\d\/]/g, '');
  sh.getRange(1, 1, 1, FEUILLES.PEAGES.length).setValues([FEUILLES.PEAGES]);
  var v = sh.getDataRange().getValues(), e = v[0].map(String), col = function (h) { return e.indexOf(h); }, n = 0;
  var iso = function (x) { return x instanceof Date ? Utilities.formatDate(x, FUSEAU, 'yyyy-MM-dd') : String(x || ''); };
  for (var i = 1; i < v.length; i++) {
    var l = v[i];
    if ((moisTexte_(l[col('Mois')]) || String(l[col('Mois')])) !== mois || plaque_(l[col('Immatriculation')]) !== plaque_(immat)) continue;
    if ((iso(l[col('Date_Sortie')]) || iso(l[col('Date_Entree')])) !== jour) continue;
    sh.getRange(i + 1, col('Contrat') + 1, 1, 2).setValues([[c, !c ? 'À AFFECTER' : (c.split('/').some(function (x) { return x.indexOf(prefixe) === 0; }) ? 'OUI' : 'NON')]]);
    if (col('Manuel') >= 0) sh.getRange(i + 1, col('Manuel') + 1).setValue(c ? 'OUI' : '');
    n++;
  }
  return n;
}

/** Trajets des 4 derniers mois de péages, pour l'affichage et le téléchargement sur le site. */
function detailPeages_(ss) {
  var lignes = peages_(ss), mois = {};
  lignes.forEach(function (l) { mois[l.Mois] = 1; });
  var garder = Object.keys(mois).sort().reverse().slice(0, 4), res = {}, soc = societesPeages_(ss, lignes);
  lignes.forEach(function (l) {
    if (garder.indexOf(l.Mois) < 0 || l.Rembourse === 'ÉCARTÉ') return;
    (res[l.Mois] = res[l.Mois] || []).push([+l.Quinzaine, l.Immatriculation, l.Date_Entree, l.Heure_Entree, l.Gare_Entree, l.Autoroute_Entree, l.Date_Sortie, l.Heure_Sortie,
      l.Gare_Sortie, l.Autoroute_Sortie, l.Societe_Autoroute, nombre_(l.KM, ''), nombre_(l.Montant_HT, 0), nombre_(l.Montant_TTC, 0), String(l.Contrat || ''), l.Rembourse, soc(l), String(l.Garder || '')]);
  });
  return res;
}

function societeReleve_(x) { var k = cle_(x); return k.indexOf('LPB') >= 0 ? 'LPB' : k.indexOf('GLEYZES') >= 0 ? 'Gleyzes' : ''; }

/** Depuis le site : société d'un relevé déjà déposé (relevés déposés avant le choix Gleyzes / LPB). */
function societePeagesReleve(facture, societe) {
  var soc = societeReleve_(societe); if (!soc) throw new Error('Société inconnue');
  var ss = classeur_(), sh = ss.getSheetByName('PEAGES'); if (!sh || sh.getLastRow() < 2) throw new Error('Aucun péage enregistré');
  sh.getRange(1, 1, 1, FEUILLES.PEAGES.length).setValues([FEUILLES.PEAGES]);
  var v = sh.getRange(1, 1, sh.getLastRow(), FEUILLES.PEAGES.length).getValues(), cF = v[0].indexOf('Facture_Badge'), cS = v[0].indexOf('Societe_Releve'), n = 0;
  for (var i = 1; i < v.length; i++) if (String(v[i][cF]) === String(facture)) { v[i][cS] = soc; n++; }
  if (!n) throw new Error('Relevé ' + facture + ' introuvable');
  sh.getRange(2, cS + 1, v.length - 1, 1).setValues(v.slice(1).map(function (l) { return [l[cS]]; }));
  return n;
}

/** Depuis le site : met un badge dans le fichier du mois (garder = true) ou l'en retire ; mémorisé pour les relevés suivants de la société. */
function garderBadgePeages(mois, badge, garder) {
  invaliderCache_();   // les données gardées en mémoire ne sont plus à jour
  var b = plaque_(badge), ss = classeur_(), sh = ss.getSheetByName('PEAGES'); if (!sh || sh.getLastRow() < 2) throw new Error('Aucun péage enregistré');
  sh.getRange(1, 1, 1, FEUILLES.PEAGES.length).setValues([FEUILLES.PEAGES]);
  var v = sh.getRange(1, 1, sh.getLastRow(), FEUILLES.PEAGES.length).getValues(), e = v[0];
  var cM = e.indexOf('Mois'), cI = e.indexOf('Immatriculation'), cG = e.indexOf('Garder'), cS = e.indexOf('Societe_Releve'), socs = {}, n = 0;
  for (var i = 1; i < v.length; i++) {
    if ((moisTexte_(v[i][cM]) || String(v[i][cM])) !== mois || plaque_(v[i][cI]) !== b) continue;
    v[i][cG] = garder ? 'OUI' : 'NON'; n++; if (v[i][cS]) socs[societeReleve_(v[i][cS])] = 1;
  }
  if (!n) throw new Error('Badge ' + b + ' introuvable en ' + mois);
  sh.getRange(2, cG + 1, v.length - 1, 1).setValues(v.slice(1).map(function (l) { return [l[cG]]; }));
  var pr = PropertiesService.getScriptProperties();
  Object.keys(socs).forEach(function (so) {
    var k = 'PEAGES_GARDES_' + so.toUpperCase(), l = []; try { l = JSON.parse(pr.getProperty(k) || '[]'); } catch (er) { l = []; }
    l = l.filter(function (x) { return x !== b; }); if (garder) l.push(b); pr.setProperty(k, JSON.stringify(l));
  });
  recalculerPeages_(ss, mois);
  return n;
}

/** Depuis le site : supprime un relevé déposé (toutes ses lignes), puis recalcule le mois. */
function supprimerRelevePeages(facture) {
  invaliderCache_();   // les données gardées en mémoire ne sont plus à jour
  var ss = classeur_(), sh = ss.getSheetByName('PEAGES'); if (!sh || sh.getLastRow() < 2) throw new Error('Aucun péage enregistré');
  var verrou = LockService.getScriptLock(); verrou.waitLock(15000);
  var mois = '';
  try {
    var tout = lireTable_(sh), garder = tout.filter(function (x) { if (String(x.Facture_Badge) === String(facture)) { mois = moisTexte_(x.Mois) || String(x.Mois); return false; } return true; });
    if (garder.length === tout.length) throw new Error('Relevé ' + facture + ' introuvable');
    var lignes = garder.map(function (x) { return FEUILLES.PEAGES.map(function (h) { return x[h] === undefined ? '' : x[h]; }); });
    sh.getRange(1, 1, 1, FEUILLES.PEAGES.length).setValues([FEUILLES.PEAGES]);
    sh.getRange(2, 1, sh.getLastRow() - 1, Math.max(FEUILLES.PEAGES.length, sh.getLastColumn())).clearContent();
    if (lignes.length) sh.getRange(2, 1, lignes.length, FEUILLES.PEAGES.length).setValues(lignes);
  } finally { verrou.releaseLock(); }
  if (mois) recalculerPeages_(ss, mois);
  return tout.length - garder.length;
}

/** Depuis le site : trajets d'un relevé déposé (pour le consulter). */
function detailRelevePeages(facture) {
  return peages_(classeur_()).filter(function (l) { return String(l.Facture_Badge) === String(facture); }).map(function (l) {
    return { badge: l.Immatriculation, dateE: l.Date_Entree, heureE: l.Heure_Entree, entree: l.Gare_Entree, dateS: l.Date_Sortie, heureS: l.Heure_Sortie, sortie: l.Gare_Sortie,
      km: l.KM, ht: nombre_(l.Montant_HT, 0), ttc: nombre_(l.Montant_TTC, 0), contrat: String(l.Contrat || ''), statut: l.Rembourse, garder: l.Garder };
  });
}

/** Badges cochés la dernière fois, par société : { GLEYZES: [...], LPB: [...] } (null si jamais choisi). */
function gardesPeages_() {
  var pr = PropertiesService.getScriptProperties(), res = {};
  ['GLEYZES', 'LPB'].forEach(function (s) { try { res[s] = JSON.parse(pr.getProperty('PEAGES_GARDES_' + s) || 'null'); } catch (e) { res[s] = null; } });
  return res;
}

/** Relevés de badge déposés (4 derniers mois) : facture, mois, quinzaine, société, nombre de trajets. */
function relevesPeages_(ss) {
  var par = {}, mois = {};
  peages_(ss).forEach(function (l) {
    var k = String(l.Facture_Badge), x = par[k] = par[k] || { facture: k, mois: l.Mois, quinzaine: +l.Quinzaine, societe: societeReleve_(l.Societe_Releve), trajets: 0, ht: 0, depose: '' };
    x.trajets++; x.ht += nombre_(l.Montant_HT, 0); mois[l.Mois] = 1;
    var dp = String(l.Depose_Le || '').slice(0, 10); if (dp > x.depose) x.depose = dp;
  });
  var garder = Object.keys(mois).sort().reverse().slice(0, 4);
  return Object.keys(par).map(function (k) { par[k].ht = Math.round(par[k].ht * 100) / 100; return par[k]; })
    .filter(function (x) { return garder.indexOf(x.mois) >= 0; }).sort(function (a, b) { return (b.mois + b.quinzaine).localeCompare(a.mois + a.quinzaine) || a.societe.localeCompare(b.societe); });
}

/**
 * Historique des fichiers péages Intermarché : un fichier par mois et par société (onglets 1re / 2e quinzaine),
 * avec les relevés déposés, le montant remboursable et la date d'envoi.
 */
function fichiersPeages_(ss) {
  var lignes = peages_(ss), soc = societesPeages_(ss, lignes), pr = PropertiesService.getScriptProperties().getProperties(), par = {};
  var F = function (m, s) { var k = m + '|' + s; return par[k] = par[k] || { mois: m, societe: s, quinzaines: {}, rembourse: 0, trajets: 0 }; };
  relevesPeages_(ss).forEach(function (r) {
    var f = F(r.mois, r.societe || '?'), q = f.quinzaines[r.quinzaine] = f.quinzaines[r.quinzaine] || { releves: [], trajets: 0, depose: '' };
    q.releves.push(r.facture); q.trajets += r.trajets; if (r.depose > q.depose) q.depose = r.depose;
  });
  lignes.forEach(function (l) {
    var k = l.Mois + '|' + (soc(l) || '?'); if (!par[k] || l.Rembourse === 'ÉCARTÉ') return;
    par[k].trajets++; if (l.Rembourse === 'OUI') par[k].rembourse += nombre_(l.Montant_HT, 0);
  });
  return Object.keys(par).map(function (k) {
    var f = par[k]; f.rembourse = Math.round(f.rembourse * 100) / 100;
    f.envoye = pr['PEAGES_ENVOYE_' + f.mois + '_' + String(f.societe).toUpperCase()] || pr['PEAGES_ENVOYE_' + f.mois] || '';
    return f;
  }).sort(function (a, b) { return b.mois.localeCompare(a.mois) || a.societe.localeCompare(b.societe); });
}

/** Société (Gleyzes / LPB) d'un trajet de péage : celle du relevé (choisie au dépôt) ; pour un ancien relevé sans société,
 *  celle de son contrat au planning Inter, sinon celle du badge (majorité de ses trajets ce mois-là). */
function societesPeages_(ss, lignes) {
  var parContrat = {}, parBadge = {}, maj = function (o) { return Object.keys(o).sort(function (a, b) { return o[b] - o[a]; })[0] || ''; };
  plannings_(ss).forEach(function (l) {
    if (l.activite !== 'Inter' || !l.numContrat || !l.societe) return;
    var k = Utilities.formatDate(l.date, FUSEAU, 'yyyy-MM') + '|' + l.numContrat, o = parContrat[k] = parContrat[k] || {};
    o[l.societe] = (o[l.societe] || 0) + 1;
  });
  var deContrat = function (l) {
    var o = {}; String(l.Contrat || '').split('/').forEach(function (c) { var x = parContrat[l.Mois + '|' + c]; if (x) Object.keys(x).forEach(function (s) { o[s] = (o[s] || 0) + x[s]; }); });
    return maj(o);
  };
  lignes.forEach(function (l) { var s = deContrat(l); if (s) { var o = parBadge[l.Mois + '|' + l.Immatriculation] = parBadge[l.Mois + '|' + l.Immatriculation] || {}; o[s] = (o[s] || 0) + 1; } });
  return function (l) { return societeReleve_(l.Societe_Releve) || deContrat(l) || maj(parBadge[l.Mois + '|' + l.Immatriculation] || {}); };
}

/**
 * Contrôle « chaque tournée Inter a ses péages » (mois dont les relevés sont déposés, 4 derniers) :
 * pour chaque tournée du planning Inter, trajets de badge rattachés à son contrat ce jour-là ; par contrat, tournées avec / sans péage ;
 * totaux séparés Gleyzes / LPB. { 'AAAA-MM': { quinzaines, societes: {Gleyzes: {...}}, contrats: [...], sansPeage: [...] } }
 */
function controlePeagesTournees_(ss) {
  var lignes = peages_(ss), soc = societesPeages_(ss, lignes), prefixe = String(lireParametres_(ss).PREFIXE_PEAGES_REMBOURSES || '7531').trim();
  var mois = {}; lignes.forEach(function (l) { mois[l.Mois] = mois[l.Mois] || { q: {} }; mois[l.Mois].q[+l.Quinzaine] = 1; });
  var garder = Object.keys(mois).sort().reverse().slice(0, 4), res = {}, r2 = function (x) { return Math.round(x * 100) / 100; };
  // péages par contrat et par jour
  var parJour = {};
  lignes.forEach(function (l) {
    if (garder.indexOf(l.Mois) < 0 || l.Rembourse === 'ÉCARTÉ' || !l.Contrat) return;
    var jours = [String(l.Date_Sortie || ''), String(l.Date_Entree || '')].filter(function (j, i, a) { return j && a.indexOf(j) === i; });
    String(l.Contrat).split('/').forEach(function (c) {
      jours.forEach(function (j) { var k = c + '|' + j, x = parJour[k] = parJour[k] || { trajets: 0, ht: 0, badges: {} }; x.trajets++; x.ht += nombre_(l.Montant_HT, 0); x.badges[l.Immatriculation] = 1; });
    });
  });
  garder.forEach(function (m) {
    var o = res[m] = { quinzaines: Object.keys(mois[m].q).map(Number).sort(), societes: {}, contrats: [], sansPeage: [] }, parC = {};
    var S = function (s) { return o.societes[s || '?'] = o.societes[s || '?'] || { rembourse: 0, nonRembourse: 0, trajets: 0, contrats: {} }; };
    lignes.forEach(function (l) {
      if (l.Mois !== m || l.Rembourse === 'ÉCARTÉ') return;
      var x = S(soc(l)), ht = nombre_(l.Montant_HT, 0); x.trajets++;
      if (l.Rembourse === 'OUI') { x.rembourse += ht; x.contrats[l.Contrat] = (x.contrats[l.Contrat] || 0) + ht; } else if (l.Rembourse === 'NON') x.nonRembourse += ht;
    });
    plannings_(ss).forEach(function (l) {
      if (l.activite !== 'Inter' || Utilities.formatDate(l.date, FUSEAU, 'yyyy-MM') !== m) return;
      var j = Utilities.formatDate(l.date, FUSEAU, 'yyyy-MM-dd'), q = +j.slice(8) <= 15 ? 1 : 2, c = l.numContrat || '';
      var x = c ? parJour[c + '|' + j] : null;
      var t = { date: j, chauffeur: l.chauffeur, camion: plaque_(l.camion), contrat: c, tournee: l.tournee, societe: l.societe || '', trajets: x ? x.trajets : 0, ht: x ? r2(x.ht) : 0,
        badges: x ? Object.keys(x.badges) : [], releve: o.quinzaines.indexOf(q) >= 0 };
      var k = c || '(sans n° de contrat)', pc = parC[k] = parC[k] || { contrat: k, societe: {}, rembourse: c.indexOf(prefixe) === 0, tournees: 0, avecPeage: 0, ht: 0, sansPeage: [] };
      pc.tournees++; pc.societe[t.societe] = (pc.societe[t.societe] || 0) + 1;
      if (t.trajets) { pc.avecPeage++; } else if (t.releve) { pc.sansPeage.push(t); o.sansPeage.push(t); }
    });
    // montant par contrat = trajets (comptés une fois) du mois rattachés à ce contrat
    lignes.forEach(function (l) {
      if (l.Mois !== m || l.Rembourse === 'ÉCARTÉ' || !l.Contrat) return;
      var cs = String(l.Contrat).split('/'); cs.forEach(function (c) { if (parC[c]) parC[c].ht += nombre_(l.Montant_HT, 0) / cs.length; });
    });
    o.contrats = Object.keys(parC).sort().map(function (k) {
      var pc = parC[k], so = Object.keys(pc.societe).sort(function (a, b) { return pc.societe[b] - pc.societe[a]; });
      pc.societe = so[0] || ''; pc.ht = r2(pc.ht); return pc;
    });
    Object.keys(o.societes).forEach(function (s) { var x = o.societes[s]; x.rembourse = r2(x.rembourse); x.nonRembourse = r2(x.nonRembourse); Object.keys(x.contrats).forEach(function (c) { x.contrats[c] = r2(x.contrats[c]); }); });
  });
  return res;
}

/** Badges des 4 derniers mois : trajets, montant, statut (Intermarché ou écarté), fiche (camion réel, commentaire, documents). */
function badgesMois_(ss) {
  var fiches = badgesPeages_(ss), res = {}, mois = {};
  peages_(ss).forEach(function (l) {
    var k = l.Mois + '|' + l.Immatriculation, b = mois[k] = mois[k] || { mois: l.Mois, badge: l.Immatriculation, trajets: 0, ht: 0, ecarte: true, societes: [] };
    b.trajets++; b.ht += nombre_(l.Montant_HT, 0); if (l.Rembourse !== 'ÉCARTÉ') b.ecarte = false;
    var so = societeReleve_(l.Societe_Releve); if (so && b.societes.indexOf(so) < 0) b.societes.push(so);
    if (String(l.Garder) === 'OUI') b.garde = true; else if (String(l.Garder) === 'NON' && b.garde === undefined) b.garde = false;
  });
  // pourquoi un badge est écarté : consigne, ou aucune tournée Inter de ce camion au planning ce mois-là
  var idx = {}, regles = [];
  try { idx = tourneesParCamion_(ss); regles = reglesPeages_(ss); } catch (e) { /* plannings illisibles : pas de motif */ }
  var camionsMois = {}; Object.keys(idx).forEach(function (k) { if (k.indexOf('CH|') !== 0) camionsMois[k.split('|')[0] + '|' + k.split('|')[1].slice(0, 7)] = 1; });
  var seul = regles.filter(function (r) { return r.type === 'SEULEMENT'; });
  Object.keys(fiches).forEach(function (k) { if (!mois[k]) mois[k] = { mois: fiches[k].mois, badge: fiches[k].badge, trajets: 0, ht: 0, ecarte: true }; });
  var garder = Object.keys(mois).map(function (k) { return mois[k].mois; }).filter(function (m, i, a) { return a.indexOf(m) === i; }).sort().reverse().slice(0, 4);
  Object.keys(mois).forEach(function (k) {
    var b = mois[k]; if (garder.indexOf(b.mois) < 0) return;
    b.ht = Math.round(b.ht * 100) / 100; b.fiche = fiches[k] || null;
    if (b.ecarte && b.trajets) {
      var cam = b.fiche && b.fiche.camionReel ? b.fiche.camionReel : b.badge;
      b.motif = b.garde === false ? 'décoché (pas dans le fichier)' : regles.some(function (r) { return r.type === 'IGNORER' && (r.badges.indexOf(b.badge) >= 0 || r.badges.indexOf(cam) >= 0); }) ? 'retiré par une consigne « ignorer »'
        : seul.length && !seul.some(function (r) { return r.badges.indexOf(b.badge) >= 0 || r.badges.indexOf(cam) >= 0; }) ? 'retiré : absent de la consigne « ne garder que » (' + seul.map(function (r) { return r.badge; }).join(', ') + ')'
        : !camionsMois[cam + '|' + b.mois] ? 'aucune tournée Inter avec le camion ' + cam + ' au planning ce mois-là (colonne CAMION vide ou autre camion)'
        : 'pas de tournée Inter de ce camion les jours de ses péages';
    }
    (res[b.mois] = res[b.mois] || []).push(b);
  });
  Object.keys(res).forEach(function (m) { res[m].sort(function (a, b) { return a.ecarte - b.ecarte || a.badge.localeCompare(b.badge); }); });
  return res;
}

/** Depuis le site : marque le planning des péages d'un mois comme envoyé à Intermarché (ou annule). */
function marquerPeagesEnvoyes(mois, envoye, societe) {
  invaliderCache_();   // les données gardées en mémoire ne sont plus à jour
  var soc = societeReleve_(societe), pr = PropertiesService.getScriptProperties(), k = 'PEAGES_ENVOYE_' + mois + (soc ? '_' + soc.toUpperCase() : '');
  if (envoye) pr.setProperty(k, Utilities.formatDate(new Date(), FUSEAU, 'yyyy-MM-dd')); else pr.deleteProperty(k);
  return true;
}

/** Synthèse pour le site : par mois et quinzaine, remboursé / non remboursé / à affecter, par contrat ; lien du fichier ; envoi. */
function synthesePeages_(ss) {
  var par = {}, pr = PropertiesService.getScriptProperties().getProperties();
  peages_(ss).forEach(function (l) {
    if (l.Rembourse === 'ÉCARTÉ') return;   // badge sans tournée Intermarché ce mois-là
    var m = par[l.Mois] = par[l.Mois] || { mois: l.Mois, quinzaines: {}, contrats: {}, tousContrats: {}, camions: {}, rembourse: 0, nonRembourse: 0, aAffecter: [], envoye: pr['PEAGES_ENVOYE_' + l.Mois] || '' };
    var ht = nombre_(l.Montant_HT, 0);
    m.quinzaines[l.Quinzaine] = (m.quinzaines[l.Quinzaine] || 0) + 1;
    m.camions[l.Immatriculation] = 1;
    if (l.Contrat) m.tousContrats[l.Contrat] = 1;
    if (l.Rembourse === 'OUI') { m.rembourse += ht; m.contrats[l.Contrat] = (m.contrats[l.Contrat] || 0) + ht; }
    else if (l.Rembourse === 'NON') m.nonRembourse += ht;
    else m.aAffecter.push(l.Immatriculation + ' ' + String(l.Date_Sortie || l.Date_Entree).slice(8, 10) + '/' + String(l.Date_Sortie || l.Date_Entree).slice(5, 7));
  });
  return Object.keys(par).sort().reverse().map(function (k) {
    var m = par[k], r2 = function (x) { return Math.round(x * 100) / 100; };
    m.rembourse = r2(m.rembourse); m.nonRembourse = r2(m.nonRembourse);
    Object.keys(m.contrats).forEach(function (c) { m.contrats[c] = r2(m.contrats[c]); });
    m.aAffecter = m.aAffecter.filter(function (v, i, a) { return a.indexOf(v) === i; });
    m.camions = Object.keys(m.camions);
    return m;
  });
}

/** Alertes : relevés de péages du mois précédent non déposés (à partir du 5), planning des péages non envoyé (à partir du 10). */
function alertesPeages_(ss, jour0) {
  var al = [], prec = Utilities.formatDate(new Date(jour0.getFullYear(), jour0.getMonth() - 1, 1), FUSEAU, 'yyyy-MM'), j = jour0.getDate();
  if (!String(lireParametres_(ss).ID_PLANNING_INTER || '').trim()) return al;
  var m = synthesePeages_(ss).filter(function (x) { return x.mois === prec; })[0], lib = nomMois_(prec);
  if (j >= 5 && j <= 20 && (!m || Object.keys(m.quinzaines).length < 2))
    al.push({ niveau: j >= 10 ? 'urgent' : 'a_prevoir', categorie: 'peages', domaine: 'Péages', objet: 'Intermarché', sujet: 'Relevés de péages',
      message: 'Relevés de badge de ' + lib + ' à déposer (' + (m ? '1 quinzaine sur 2' : 'aucun') + ') pour préparer le planning des péages Intermarché', cle: 'PEAGES_RELEVES|' + prec + '|' + (m ? 1 : 0) });
  // un fichier par société : ceux du mois précédent pas encore envoyés
  var aEnvoyer = m ? fichiersPeages_(ss).filter(function (f) { return f.mois === prec && !f.envoye; }) : [];
  if (aEnvoyer.length && j >= 10 && j <= 20)
    al.push({ niveau: j >= 13 ? 'depasse' : 'urgent', categorie: 'peages', domaine: 'Péages', objet: 'Intermarché', sujet: 'Planning des péages',
      message: 'Fichier(s) péages de ' + lib + ' à envoyer à Intermarché avant le 15 : ' + aEnvoyer.map(function (f) { return String(f.societe).toUpperCase() + ' (' + euros_(f.rembourse) + ' HT)'; }).join(', '),
      cle: 'PEAGES_ENVOI|' + prec + '|' + aEnvoyer.map(function (f) { return f.societe; }).join(',') });
  var bizarres = m ? Object.keys(m.tousContrats).filter(function (c) { return c.split('/').some(function (x) { return !/^753\d{3}$/.test(x); }); }) : [];
  if (bizarres.length)
    al.push({ niveau: 'urgent', categorie: 'peages', domaine: 'Péages', objet: 'Intermarché', sujet: 'Contrat inhabituel',
      message: 'Péages de ' + lib + ' : n° de contrat inhabituel au planning Inter (' + bizarres.join(', ') + ') — faute de frappe ? Les péages ne sont remboursés que pour les contrats ' + (lireParametres_(ss).PREFIXE_PEAGES_REMBOURSES || '7531') + '…',
      cle: 'PEAGES_CONTRAT|' + prec + '|' + bizarres.join(',') });
  // tournées à péages remboursés (7531…) sans aucun péage rattaché : oubli probable (badge, camion ou contrat au planning)
  var ctl = m ? (controlePeagesTournees_(ss)[prec] || null) : null, pref = String(lireParametres_(ss).PREFIXE_PEAGES_REMBOURSES || '7531');
  var oublis = ctl ? ctl.sansPeage.filter(function (t) { return t.contrat.indexOf(pref) === 0; }) : [];
  if (oublis.length)
    al.push({ niveau: 'urgent', categorie: 'peages', domaine: 'Péages', objet: 'Intermarché', sujet: 'Tournée sans péage',
      message: lib + ' : ' + oublis.length + ' tournée(s) à péages remboursés sans aucun péage rattaché (' + oublis.slice(0, 6).map(function (t) { return t.date.slice(8) + '/' + t.date.slice(5, 7) + ' ' + t.chauffeur + ' ' + t.contrat; }).join(', ') +
        (oublis.length > 6 ? '…' : '') + ') — vérifiez le camion au planning ou le badge', cle: 'PEAGES_OUBLI|' + prec + '|' + oublis.length });
  if (m && m.aAffecter.length)
    al.push({ niveau: 'a_prevoir', categorie: 'peages', domaine: 'Péages', objet: 'Intermarché', sujet: 'Péages sans tournée',
      message: 'Péages de ' + lib + ' sans tournée Intermarché au planning (camion / jour) : ' + m.aAffecter.slice(0, 8).join(', ') + (m.aAffecter.length > 8 ? '…' : ''), cle: 'PEAGES_AFFECT|' + prec + '|' + m.aAffecter.length });
  return al;
}

// ---------------------------------------------------------------------------
// Préfactures Intermarché (proformas ENTA) : dépôt, comparaison au planning Inter et aux péages du mois précédent
// ---------------------------------------------------------------------------
/**
 * Depuis le site : enregistre une préfac lue dans le navigateur.
 * pf = { numero, date (AAAA-MM-JJ), contrat, societe, totalHT, lignes: [{ designation, quantite, unite, prix, montant }],
 *        tournees: [{ date (AAAA-MM-JJ), tournee, km, livraisons }] }. Une préfac redéposée remplace l'ancienne.
 */
function deposerPrefac(pf) {
  invaliderCache_();   // les données gardées en mémoire ne sont plus à jour
  if (!pf || !/^\d{6,}$/.test(String(pf.numero || ''))) throw new Error('Numéro de préfacture illisible');
  if (!/^\d{6}$/.test(String(pf.contrat || ''))) throw new Error('N° de contrat illisible');
  var compte = {};
  (pf.tournees || []).forEach(function (t) { var m = String(t.date).slice(0, 7); compte[m] = (compte[m] || 0) + 1; });
  var mois = Object.keys(compte).sort(function (a, b) { return compte[b] - compte[a]; })[0] || String(pf.date || '').slice(0, 7);
  if (!/^\d{4}-\d{2}$/.test(mois)) throw new Error('Mois de la préfacture illisible');
  var soc = /LPB|L\.P\.B|LP TRANS/i.test(pf.societe || '') ? 'LPB' : 'Gleyzes', maintenant = new Date();
  var propre = function (x) { return String(x === undefined || x === null ? '' : x).replace(/^[=+\-@]/, "'$&").slice(0, 300); };
  var base = function (type) { return [pf.numero, dateDepuisTexte_(pf.date) || '', mois, pf.contrat, soc, type]; };
  var lignes = (pf.lignes || []).map(function (l) {
    return base('LIGNE').concat([propre(l.designation), nombre_(l.quantite, ''), propre(l.unite), nombre_(l.prix, ''), nombre_(l.montant, 0), '', '', '', '', nombre_(pf.totalHT, ''), maintenant, nombre_(l.cours, '')]);
  }).concat((pf.tournees || []).map(function (t) {
    return base('TOURNEE').concat(['', '', '', '', '', dateDepuisTexte_(t.date) || '', String(t.tournee), nombre_(t.km, ''), propre(t.livraisons), nombre_(pf.totalHT, ''), maintenant, '']);
  }));
  if (!lignes.length) throw new Error('Préfacture ' + pf.numero + ' : rien de lu');
  var verrou = LockService.getScriptLock();
  verrou.waitLock(15000);
  try {
    var ss = classeur_(), sh = ss.getSheetByName('PREFACTURES');
    if (!sh) { sh = ss.insertSheet('PREFACTURES'); sh.setFrozenRows(1); }
    sh.getRange(1, 1, 1, FEUILLES.PREFACTURES.length).setValues([FEUILLES.PREFACTURES]).setFontWeight('bold');   // colonnes d'une nouvelle version (ex. Cours)
    var garder = lireTable_(sh).filter(function (x) { return String(x.N_Prefac) !== String(pf.numero); })
      .map(function (x) { return FEUILLES.PREFACTURES.map(function (h) { return x[h] === undefined ? '' : x[h]; }); });
    var tout = garder.concat(lignes);
    if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, Math.max(FEUILLES.PREFACTURES.length, sh.getLastColumn())).clearContent();
    sh.getRange(2, 1, tout.length, FEUILLES.PREFACTURES.length).setValues(tout);
  } finally {
    verrou.releaseLock();
  }
  // contrôle tout de suite avec le planning Inter : le site affiche le verdict sans tout recharger
  var controle = null;
  try { controle = controlePrefacs_Calcul_(classeur_(), minuit_(new Date())).mois[mois] || []; } catch (e) { controle = null; }
  return { numero: pf.numero, mois: mois, contrat: pf.contrat, societe: soc, tournees: (pf.tournees || []).length, totalHT: nombre_(pf.totalHT, null), moisControle: controle };
}

function supprimerPrefac(numero) {
  invaliderCache_();   // les données gardées en mémoire ne sont plus à jour
  var sh = classeur_().getSheetByName('PREFACTURES'); if (!sh) return 0;
  var v = sh.getDataRange().getValues(), n = 0;
  for (var i = v.length - 1; i >= 1; i--) if (String(v[i][0]) === String(numero)) { sh.deleteRow(i + 1); n++; }
  return n;
}

/**
 * Contrôle des préfacs, par mois et par contrat :
 *  - tournées : préfac <-> planning Inter (même n° de tournée ; sinon même jour et mêmes km, n° mal saisi au planning) ;
 *    tournée au planning absente de la préfac (à réclamer), tournée de la préfac absente du planning, km différents ;
 *  - péages : la ligne PEAGE de la préfac = péages remboursables du mois précédent pour ce contrat (relevés de badge) ;
 *  - contrats du planning sans préfac ; préfac facturée sur INFORCE (n° de préfacture repris sur la facture).
 * Renvoie { mois: { 'AAAA-MM': [lignes par contrat] }, alertes }.
 */
var MEMO_CONTROLEPREFACS_ = {};
function controlePrefacs_(ss, jour0) {
  var cleMemo = String(jour0 && jour0.getTime ? jour0.getTime() : jour0);
  if (MEMO_CONTROLEPREFACS_[cleMemo]) return MEMO_CONTROLEPREFACS_[cleMemo];
  return (MEMO_CONTROLEPREFACS_[cleMemo] = controlePrefacs_Calcul_(ss, jour0));
}
function controlePrefacs_Calcul_(ss, jour0) {
  var sh = ss.getSheetByName('PREFACTURES'), lignes = sh ? lireTable_(sh) : [];
  var res = {}, alertes = [], r2 = function (x) { return Math.round(x * 100) / 100; };
  if (!lignes.length) return { mois: res, alertes: alertes };
  var pl = []; try { pl = plannings_(ss).filter(function (l) { return l.activite === 'Inter'; }); } catch (e) { /* plannings non reliés */ }
  var peages = {}; try { synthesePeages_(ss).forEach(function (m) { peages[m.mois] = m.contrats; }); } catch (e) { /* pas de péages */ }
  var factures = {}; try { lireTable_(ss.getSheetByName('FACTURES_CLIENTS')).forEach(function (f) { if (f.Prefacture) factures[String(f.Prefacture).replace(/\.0+$/, '')] = f.N_Facture; }); } catch (e) { /* aucune */ }
  var iso = function (d) { return d instanceof Date ? Utilities.formatDate(d, FUSEAU, 'yyyy-MM-dd') : String(d || ''); };
  var parMois = {};
  lignes.forEach(function (l) {
    var M = moisTexte_(l.Mois), c = String(l.Contrat).replace(/\.0+$/, ''), k = String(l.N_Prefac);
    var x = ((parMois[M] = parMois[M] || {})[c] = parMois[M][c] || { contrat: c, societe: l.Societe, prefacs: {}, lignes: [], tournees: [], total: 0 });
    if (!x.prefacs[k]) { x.prefacs[k] = 1; x.total += nombre_(l.Total_HT, 0); }
    if (l.Type === 'LIGNE') x.lignes.push({ designation: String(l.Designation), quantite: nombre_(l.Quantite, null), prix: nombre_(l.Prix_Unitaire, null), montant: nombre_(l.Montant_HT, 0), cours: nombre_(l.Cours, null) });
    else x.tournees.push({ date: iso(l.Date_Tournee), tournee: String(l.Tournee).replace(/\.0+$/, ''), km: nombre_(l.KM, null), livraisons: String(l.Livraisons || '') });
  });
  var jj = function (d) { return Utilities.formatDate(d, FUSEAU, 'dd/MM'); };
  Object.keys(parMois).sort().forEach(function (M) {
    var lib = nomMois_(M), precM = Utilities.formatDate(new Date(+M.slice(0, 4), +M.slice(5, 7) - 2, 1), FUSEAU, 'yyyy-MM');
    var plM = pl.filter(function (l) { return Utilities.formatDate(l.date, FUSEAU, 'yyyy-MM') === M; });
    var out = [], prisM = {}, exactes = {}, avecPrefac = {};
    // 1. Tournées retrouvées par leur n° dans tout le planning du mois (un contrat peut être inversé entre deux chauffeurs)
    Object.keys(parMois[M]).forEach(function (c) {
      avecPrefac[c] = 1;
      parMois[M][c].tournees.forEach(function (t) {
        var k = -1;
        plM.forEach(function (l, i) { if (k < 0 && !prisM[i] && l.tournee === t.tournee) k = i; });
        if (k >= 0) { prisM[k] = 1; exactes[c + '|' + t.tournee + '|' + t.date] = k; }
      });
    });
    prisM = {};
    Object.keys(parMois[M]).sort().forEach(function (c) {
      var x = parMois[M][c], plc = plM.filter(function (l) { return l.numContrat === c; }), tours = [], notes = [];
      var ligneTour = function (t, l, probleme, ou, niveau) {
        tours.push({ date: t ? t.date : Utilities.formatDate(l.date, FUSEAU, 'yyyy-MM-dd'), tourneePrefac: t ? t.tournee : '', tourneePlanning: l ? l.tournee : '',
          chauffeur: l ? l.chauffeur : '', livraisons: t && t.livraisons ? t.livraisons : (l ? l.lieu : ''), kmPrefac: t ? t.km : null, kmPlanning: l ? l.km : null,
          probleme: probleme || '', ou: ou || '', niveau: niveau || 'ok' });
      };
      x.tournees.forEach(function (t) {
        var i = exactes[c + '|' + t.tournee + '|' + t.date], numFaux = false;
        if (i === undefined) {   // n° mal saisi au planning : même contrat, même jour, mêmes km (à 5 km près)
          i = -1;
          plM.forEach(function (l, k) { if (i < 0 && !prisM[k] && l.numContrat === c && Utilities.formatDate(l.date, FUSEAU, 'yyyy-MM-dd') === t.date && l.km !== null && t.km !== null && Math.abs(l.km - t.km) <= 5) i = k; });
          numFaux = i >= 0;
        }
        if (i < 0) {
          ligneTour(t, null, 'Tournée payée par Intermarché mais absente du planning', 'Planning : ajouter la tournée (ou vérifier le n° de tournée / de contrat)', 'urgent');
          return;
        }
        prisM[i] = 1;
        var l = plM[i], pbs = [], ou = [], niv = 'ok';
        if (l.numContrat !== c) {
          pbs.push('Au planning, cette tournée de ' + l.chauffeur + ' a le contrat ' + (l.numContrat || '(vide)') + ' ; la préfac la paie sur le contrat ' + c);
          ou.push('Planning : contrat à corriger (' + (l.numContrat || 'vide') + ' → ' + c + ') sur la ligne de ' + l.chauffeur + ' du ' + jj(l.date));
          niv = 'a_prevoir';
        }
        if (numFaux) { pbs.push('N° de tournée saisi « ' + l.tournee + ' » au planning au lieu de ' + t.tournee); ou.push('Planning : corriger le n° de tournée'); niv = 'a_prevoir'; }
        if (l.km !== null && t.km !== null && Math.abs(l.km - t.km) > 1) {
          if (t.km < l.km) { pbs.push('Intermarché paie ' + (l.km - t.km) + ' km de moins que le planning'); ou.push('Préfac : réclamer ' + (l.km - t.km) + ' km (ou corriger le planning s\'il est faux)'); niv = 'urgent'; }
          else { pbs.push('Préfac : ' + (t.km - l.km) + ' km de plus que le planning'); ou.push('Planning : vérifier les km (' + t.km + ' sur la préfac)'); if (niv === 'ok') niv = 'a_prevoir'; }
        }
        ligneTour(t, l, pbs.join(' · '), ou.join(' · '), niv);
      });
      tours.sort(function (a, b) { return a.date.localeCompare(b.date) || String(a.tourneePrefac || a.tourneePlanning).localeCompare(String(b.tourneePrefac || b.tourneePlanning)); });
      var ligne = function (re) { return x.lignes.filter(function (y) { return re.test(cle_(y.designation)); }); };
      var somme = function (a) { return r2(a.reduce(function (t, y) { return t + y.montant; }, 0)); };
      var tf = ligne(/^TERME FIXE(?! NUIT)/), peage = somme(ligne(/^PEAGE/)), regul = somme(ligne(/^REGUL|^DIFFERENCE/));
      var releves = !!peages[precM], attendu = (peages[precM] || {})[c] || 0;
      if (peage && !releves) notes.push({ niveau: 'a_prevoir', texte: 'Péages : ' + eur2_(peage) + ' sur la préfac. Déposez les relevés de badge de ' + nomMois_(precM) + ' (carte Péages) pour les vérifier.' });
      else if (releves && Math.abs(peage - attendu) > 0.05) notes.push({ niveau: 'urgent', texte: 'Péages : ' + eur2_(peage) + ' sur la préfac, ' + eur2_(attendu) + ' remboursables d\'après les relevés de ' + nomMois_(precM) + ' → ' + (peage < attendu ? 'réclamer ' + eur2_(attendu - peage) + ' à Intermarché' : 'vérifier le planning des péages') });
      else if (releves && peage) notes.push({ niveau: 'ok', texte: 'Péages : ' + eur2_(peage) + ', identiques aux relevés de ' + nomMois_(precM) + '.' });
      if (regul) notes.push({ niveau: 'info', texte: 'Régularisation sur la préfac : ' + eur2_(regul) + '.' });
      // Vérification des calculs de la préfac : km, multiplications, total
      var kmTours = x.tournees.reduce(function (t, y) { return t + (y.km || 0); }, 0);
      var tv = ligne(/^TERME VARIABLE/)[0], ix = ligne(/^INDEXATION/)[0];
      if (tv && tv.quantite !== null && x.tournees.length && Math.abs(tv.quantite - kmTours) > 0.5)
        notes.push({ niveau: 'urgent', texte: 'Km : le terme variable est facturé sur ' + tv.quantite + ' km, mais le détail des tournées fait ' + kmTours + ' km (' + (tv.quantite < kmTours ? (kmTours - tv.quantite) + ' km non payés → réclamer à Intermarché' : (tv.quantite - kmTours) + ' km de trop') + ').' });
      if (ix && tv && ix.quantite !== null && tv.quantite !== null && Math.abs(ix.quantite - tv.quantite) > 0.5)
        notes.push({ niveau: 'urgent', texte: 'Km : l\'indexation est calculée sur ' + ix.quantite + ' km et le terme variable sur ' + tv.quantite + ' km.' });
      var erreursCalc = [];
      x.lignes.forEach(function (y) {
        if (y.quantite === null || y.prix === null) return;
        var attendu = /^INDEXATION/.test(cle_(y.designation)) ? (y.cours !== null ? y.quantite * y.cours * y.prix : null) : y.quantite * y.prix;
        if (attendu !== null && Math.abs(attendu - y.montant) > 0.05)
          erreursCalc.push(y.designation + ' : ' + (/^INDEXATION/.test(cle_(y.designation)) ? y.quantite + ' km × ' + String(y.cours).replace('.', ',') + ' € × ' + String(y.prix).replace('.', ',') : y.quantite + ' × ' + String(y.prix).replace('.', ',')) +
            ' = ' + eur2_(attendu) + ', facturé ' + eur2_(y.montant) + ' (' + (attendu > y.montant ? 'il manque ' + eur2_(attendu - y.montant) : eur2_(y.montant - attendu) + ' de trop') + ')');
      });
      var sommeLignes = r2(x.lignes.reduce(function (t, y) { return t + y.montant; }, 0));
      if (Object.keys(x.prefacs).length === 1 && x.total && Math.abs(sommeLignes - x.total) > 0.05)
        erreursCalc.push('Total HT : la somme des lignes fait ' + eur2_(sommeLignes) + ', la préfac indique ' + eur2_(x.total) + ' (' + (sommeLignes > x.total ? 'il manque ' + eur2_(sommeLignes - x.total) : eur2_(x.total - sommeLignes) + ' de trop') + ')');
      erreursCalc.forEach(function (e) { notes.push({ niveau: 'urgent', texte: 'Erreur de calcul sur la préfac — ' + e + ' → à signaler à Intermarché.' }); });
      var tfQ = tf.reduce(function (t, y) { return t + (y.quantite || 0); }, 0);
      if (tf.length && x.tournees.length && tfQ !== x.tournees.length)
        notes.push({ niveau: 'a_prevoir', texte: 'Terme fixe : ' + tfQ + ' facturé(s) pour ' + x.tournees.length + ' tournées dans le détail.' });
      if (ix && ix.cours === null) notes.push({ niveau: 'info', texte: 'Cours du gasoil non enregistré pour cette préfac : redéposez-la pour vérifier le calcul de l\'indexation (km × cours × taux).' });
      if (!erreursCalc.length && !notes.some(function (n) { return /^Km/.test(n.texte); })) notes.push({ niveau: 'ok', texte: 'Calculs de la préfac vérifiés : km (' + kmTours + '), montants de chaque ligne et total HT.' });
      var nums = Object.keys(x.prefacs), facturee = nums.map(function (n) { return factures[n]; }).filter(String);
      var aCorriger = tours.filter(function (t) { return t.niveau !== 'ok'; });
      out.push({ contrat: c, societe: x.societe, prefacs: nums.join(', '), facture: facturee.join(', '), total: r2(x.total), caPlanning: r2(plc.reduce(function (t, l) { return t + (l.ca || 0); }, 0)),
        termeFixe: tf.map(function (y) { return y.quantite + ' × ' + y.prix + ' €'; }).join(' + '), peage: peage, regul: regul,
        indexation: ix ? { km: ix.quantite, cours: ix.cours, taux: ix.prix, montant: r2(ix.montant) } : null,
        nbTours: tours.length, nbPlanning: plc.length, nbPrefac: x.tournees.length,
        corrigerPlanning: aCorriger.filter(function (t) { return /Planning/.test(t.ou); }).length,
        reclamer: aCorriger.filter(function (t) { return /^Préfac : réclamer/.test(t.ou) || /Préfac : réclamer/.test(t.ou); }).length,
        tours: tours, notes: notes });
      aCorriger.filter(function (t) { return t.niveau === 'urgent'; }).forEach(function (t) {
        alertes.push({ niveau: 'urgent', categorie: 'prefacs', domaine: 'Intermarché', objet: c, sujet: 'Préfac ' + c,
          message: 'Préfac ' + c + ' (' + x.societe + ', ' + lib + ') : tournée ' + (t.tourneePrefac || t.tourneePlanning || '?') + ' du ' + dateFrTexte_(t.date) + ' — ' + t.probleme + ' → ' + t.ou,
          cle: 'PREFAC|' + M + '|' + c + '|' + (t.tourneePrefac || t.tourneePlanning) + '|' + t.probleme });
      });
      notes.filter(function (n) { return n.niveau === 'urgent'; }).forEach(function (n) {
        alertes.push({ niveau: 'urgent', categorie: 'prefacs', domaine: 'Intermarché', objet: c, sujet: 'Préfac ' + c, message: 'Préfac ' + c + ' (' + lib + ') : ' + n.texte, cle: 'PREFAC|' + M + '|' + c + '|' + n.texte });
      });
    });
    // 3. Tournées du planning (contrat ayant une préfac) que la préfac ne paie pas : à réclamer
    out.forEach(function (o) {
      plM.forEach(function (l, i) {
        if (prisM[i] || l.numContrat !== o.contrat) return;
        o.tours.push({ date: Utilities.formatDate(l.date, FUSEAU, 'yyyy-MM-dd'), tourneePrefac: '', tourneePlanning: l.tournee, chauffeur: l.chauffeur, livraisons: l.lieu, kmPrefac: null, kmPlanning: l.km,
          probleme: 'Tournée faite (planning) mais absente de la préfac', ou: 'Préfac : réclamer la tournée à Intermarché', niveau: 'urgent' });
        o.reclamer = (o.reclamer || 0) + 1;
        alertes.push({ niveau: 'urgent', categorie: 'prefacs', domaine: 'Intermarché', objet: o.contrat, sujet: 'Préfac ' + o.contrat,
          message: 'Préfac ' + o.contrat + ' (' + o.societe + ', ' + lib + ') : tournée ' + (l.tournee || '?') + ' du ' + jj(l.date) + ' (' + l.chauffeur + ') faite mais absente de la préfac → à réclamer',
          cle: 'PREFAC|' + M + '|' + o.contrat + '|' + l.tournee + '|manque' });
      });
      o.tours.sort(function (a, b) { return a.date.localeCompare(b.date) || String(a.tourneePrefac || a.tourneePlanning).localeCompare(String(b.tourneePrefac || b.tourneePlanning)); });
      o.nbTours = o.tours.length;
    });
    // contrats du planning sans préfac
    var sans = {};
    plM.forEach(function (l) { if (l.numContrat && /^\d{6}$/.test(l.numContrat) && !parMois[M][l.numContrat]) { sans[l.numContrat] = sans[l.numContrat] || { n: 0, soc: l.societe, ca: 0 }; sans[l.numContrat].n++; sans[l.numContrat].ca += l.ca || 0; } });
    Object.keys(sans).sort().forEach(function (c) {
      out.push({ contrat: c, societe: sans[c].soc, prefacs: '', sansPrefac: true, nbPlanning: sans[c].n, caPlanning: r2(sans[c].ca), tours: [], notes: [] });
    });
    res[M] = out;
  });
  return { mois: res, alertes: alertes };
}

/**
 * Avoir sur une facture SCAPED (classeur ID_FACTURE_SCAPED) : onglet « AVOIR FA082026 » avec l'en-tête de la facture,
 * « Avoir N° : AV082026 », une ligne par motif en négatif, total HT / TVA 20 % / TTC.
 * a = { facture: 'FA082026', lignes: [{ motif, montantHT (positif) }] }. Enregistré dans FACTURES_CLIENTS (nature AVOIR).
 */
function genererAvoirScaped(a) {
  var ss = classeur_();
  var fac = classeurParam_(ss, 'ID_FACTURE_SCAPED');
  if (!fac) throw new Error('Collez le lien du Google Sheet des factures SCAPED dans PARAMETRES (ID_FACTURE_SCAPED)');
  var numFac = String(a && a.facture || '').toUpperCase().trim();
  var lignes = (a && a.lignes || []).map(function (l) { return { motif: String(l.motif || 'Avoir').slice(0, 300), ht: Math.abs(nombre_(l.montantHT, 0)) }; }).filter(function (l) { return l.ht > 0; });
  if (!/^FA\d{6,}$/.test(numFac)) throw new Error('N° de facture invalide : ' + numFac);
  if (!lignes.length) throw new Error('Montant de l\'avoir manquant');
  // L'onglet de la facture d'origine (case à droite de « Facture N° : »)
  var modele = null, dateFac = null, mv = null;
  fac.getSheets().forEach(function (sh) {
    if (modele || /^AVOIR/i.test(sh.getName())) return;
    var v = sh.getDataRange().getValues();
    for (var i = 0; i < Math.min(v.length, 60); i++) if (cle_(v[i][0]).indexOf('FACTURE N') === 0 && cle_(v[i][1]) === numFac) { modele = sh; mv = v; break; }
  });
  if (!modele) {   // facture faite ailleurs (INFORCE) : mise en page de la dernière facture du classeur
    var cleM = function (nom) { var n = cle_(nom), m = MOIS_MAJ.filter(function (x) { return n.indexOf(x) === 0; })[0], an = (n.match(/(20\d\d)/) || [])[1]; return m && an ? +an * 100 + MOIS_MAJ.indexOf(m) + 1 : 0; };
    modele = fac.getSheets().filter(function (sh) { return cleM(sh.getName()); }).sort(function (x, y) { return cleM(y.getName()) - cleM(x.getName()); })[0];
    if (!modele) throw new Error('Aucune facture mensuelle dans le classeur SCAPED pour servir de modèle');
    mv = modele.getDataRange().getValues();
    try {
      var fc = lireTable_(ss.getSheetByName('FACTURES_CLIENTS')).filter(function (f) { return String(f.N_Facture).toUpperCase() === numFac; })[0];
      if (fc && fc.Date_Facture instanceof Date) dateFac = fc.Date_Facture;
    } catch (e) { /* facture non déposée : pas de date */ }
  }
  var colA = mv.map(function (l) { return cle_(l[0]); }), debuts = [];
  colA.forEach(function (t, i) { if (t.indexOf('SAS LPB') === 0) debuts.push(i); });
  var hauteur = debuts.length > 1 ? debuts[1] - debuts[0] : mv.length;
  var ligneDe = function (test) { for (var i = 0; i < hauteur; i++) if (test(mv[i])) return i; return -1; };
  var rDesig = ligneDe(function (l) { return cle_(l[0]) === 'DESIGNATION'; });
  var rTotal = ligneDe(function (l) { return l.some(function (x) { return cle_(x) === 'TOTAL HT'; }); });
  var rTrans = ligneDe(function (l) { return cle_(l[0]).indexOf('TRANSPORT') === 0; });
  if (rDesig < 0 || rTotal < 0) throw new Error('Mise en page de la facture ' + numFac + ' non reconnue');
  var dateDuModele = null; mv.forEach(function (l) { if (!dateDuModele && cle_(l[0]).indexOf('DATE') === 0 && l[1] instanceof Date) dateDuModele = l[1]; });
  if (!dateFac && modele.getName() && mv.some(function (l) { return cle_(l[0]).indexOf('FACTURE N') === 0 && cle_(l[1]) === numFac; })) dateFac = dateDuModele;
  var nomOnglet = 'AVOIR ' + numFac, numAvoir = 'AV' + numFac.slice(2), nbCol = Math.max(7, modele.getLastColumn());
  var ancien = fac.getSheetByName(nomOnglet); if (ancien) fac.deleteSheet(ancien);
  var sh = fac.insertSheet(nomOnglet, fac.getSheets().length);
  modele.getRange(1, 1, hauteur, nbCol).copyTo(sh.getRange(1, 1));
  for (var k = 1; k <= hauteur; k++) { var hh = modele.getRowHeight(k); if (hh) sh.setRowHeight(k, hh); }
  for (var c = 1; c <= nbCol; c++) sh.setColumnWidth(c, modele.getColumnWidth(c));
  if (sh.getMaxRows() > hauteur) sh.deleteRows(hauteur + 1, sh.getMaxRows() - hauteur);
  var aujourdhui = minuit_(new Date());
  for (var i = 0; i < hauteur; i++) {
    var t = cle_(mv[i][0]);
    if (t.indexOf('DATE') === 0) sh.getRange(i + 1, 2).setValue(aujourdhui);
    if (t.indexOf('FACTURE N') === 0) { sh.getRange(i + 1, 1).setValue('Avoir N° :'); sh.getRange(i + 1, 2).setValue(numAvoir); }
    for (var c2 = 1; c2 < mv[i].length; c2++) if (i > rTotal && mv[i][c2] instanceof Date) sh.getRange(i + 1, c2 + 1).setNumberFormat('@').setValue('1/1');
  }
  if (rDesig >= 3) sh.getRange(rDesig - 1, 1).setValue('AVOIR').setFontWeight('bold').setFontSize(16);
  var r0 = rDesig + 2;
  sh.getRange(r0, 1, rTotal - rDesig - 1, nbCol).breakApart().clearContent();
  sh.getRange(r0, 1).setValue('AVOIR SUR FACTURE N° ' + numFac + (dateFac ? ' DU ' + Utilities.formatDate(dateFac, FUSEAU, 'dd/MM/yyyy') : ''));
  var r = r0 + 2;
  lignes.forEach(function (l) {
    if (rTrans >= 0) modele.getRange(rTrans + 1, 1, 1, nbCol).copyTo(sh.getRange(r, 1), { formatOnly: true });
    sh.getRange(r, 1, 1, 7).setValues([[l.motif, '', '', 1, -l.ht, 0.2, '=D' + r + '*E' + r]]);
    sh.getRange(r, 1).setWrap(true);
    r += 2;
  });
  var rt = rTotal + 1, cTot = mv[rTotal].map(cle_).indexOf('TOTAL HT') + 1;
  var colG = colonneLettre_(cTot + 1);
  sh.getRange(rt - 2, cTot, 3, 2).setValues([['TOTAL HT', '=SUM(' + colG + (r0 + 2) + ':' + colG + (rt - 3) + ')'], ['TVA 20%', '=' + colG + (rt - 2) + '*20/100'], ['TOTAL TTC', '=' + colG + (rt - 2) + '+' + colG + (rt - 1)]]);
  SpreadsheetApp.flush();
  var total = Math.round(lignes.reduce(function (s2, l) { return s2 + l.ht; }, 0) * 100) / 100;
  var mois = dateFac ? Utilities.formatDate(new Date(dateFac.getFullYear(), dateFac.getMonth(), 1), FUSEAU, 'yyyy-MM') : Utilities.formatDate(aujourdhui, FUSEAU, 'yyyy-MM');
  try {
    deposerFacture({ numero: numAvoir, date: Utilities.formatDate(aujourdhui, FUSEAU, 'yyyy-MM-dd'), mois: mois, societe: 'LPB', client: 'SCA PETROLE & DERIVES (SCAPED)',
      refClient: String((mv.filter(function (l) { return cle_(l[0]).indexOf('REF') === 0; })[0] || [])[1] || ''), activite: 'Carburant',
      lignes: lignes.map(function (l) { return { nature: 'AVOIR', lieu: '', quantite: 1, prix: -l.ht, montant: -l.ht }; }), netHT: -total }, '', '');
  } catch (e) { /* l'avoir est préparé même si l'enregistrement pour le contrôle échoue */ }
  return { onglet: nomOnglet, numero: numAvoir, facture: numFac, totalHT: total, url: fac.getUrl() + '#gid=' + sh.getSheetId() };
}

function calculerAlertes_(ss, aujourdhui) {
  var p = lireParametres_(ss);
  var preavis = nombre_(p.JOURS_PREAVIS, 30), urgent = nombre_(p.JOURS_URGENT, 7);
  var jour0 = minuit_(aujourdhui);
  var alertes = [];

  // 1. Échéances : documents des véhicules, des chauffeurs et de l'entreprise
  var aRenseigner = 0;
  echeances_(ss).forEach(function (e) {
    if (!e.date) { aRenseigner++; return; }
    var jours = Math.round((minuit_(e.date) - jour0) / 86400000);
    if (jours > preavis) return;
    var niveau = jours < 0 ? 'depasse' : (jours <= urgent ? 'urgent' : 'a_prevoir');
    var quand = jours < 0 ? 'dépassé depuis ' + (-jours) + ' j' : (jours === 0 ? 'aujourd\'hui' : 'dans ' + jours + ' j');
    var dateTxt = Utilities.formatDate(e.date, FUSEAU, 'dd/MM/yyyy');
    alertes.push({
      niveau: niveau, categorie: 'documents', domaine: e.domaine, objet: e.nom, sujet: e.document, jours: jours, date: dateTxt,
      message: e.document + ' — ' + e.nom + ' : ' + dateTxt + ' (' + quand + ')',
      cle: 'ECH|' + e.nom + '|' + e.document + '|' + Utilities.formatDate(e.date, FUSEAU, 'yyyy-MM-dd')
    });
  });
  if (aRenseigner) {
    alertes.push({ niveau: 'a_prevoir', categorie: 'arenseigner', domaine: 'Échéances', objet: '', sujet: 'Dates manquantes',
      message: aRenseigner + ' date(s) de contrôle à renseigner dans le tableau des échéances', cle: 'ARENSEIGNER' });
  }

  // 1 ter. Charges à mutualiser : échéance (renouvellement d'un contrat, d'une assurance) et fin d'une charge
  var shCh = ss.getSheetByName('CHARGES_MUTUALISEES');
  if (shCh) {
    lireTable_(shCh).forEach(function (c) {
      var poste = String(c.Poste || '').trim();
      if (!poste) return;
      var soc = cle_(c['Société']).indexOf('LPB') >= 0 ? 'LPB' : 'Gleyzes';
      var fin = c.Fin instanceof Date ? c.Fin : dateDepuisTexte_(c.Fin);
      var ech = c.Echeance instanceof Date ? c.Echeance : dateDepuisTexte_(c.Echeance);
      if (fin && minuit_(fin) < jour0) return;   // charge terminée : plus rien à signaler
      var txtDate = function (d) { return Utilities.formatDate(d, FUSEAU, 'dd/MM/yyyy'); };
      if (ech) {
        var j = Math.round((minuit_(ech) - jour0) / 86400000);
        if (j <= preavis) {
          alertes.push({ niveau: j < 0 ? 'depasse' : (j <= urgent ? 'urgent' : 'a_prevoir'), categorie: 'charges', domaine: 'Charges',
            objet: poste + ' (' + soc + ')', sujet: 'Échéance', jours: j,
            message: 'Échéance ' + poste + ' (' + soc + ') : ' + txtDate(ech) + (j < 0 ? ' (dépassée depuis ' + (-j) + ' j : renouvelée ? mettez à jour la date et le montant dans l\'onglet Charges)'
              : ' (' + (j === 0 ? 'aujourd\'hui' : 'dans ' + j + ' j') + ') : renouvellement, montant à vérifier'),
            cle: 'CHARGE_ECH|' + poste + '|' + soc + '|' + Utilities.formatDate(ech, FUSEAU, 'yyyy-MM-dd') });
        }
      }
      if (fin) {
        var jf = Math.round((minuit_(fin) - jour0) / 86400000);
        if (jf <= preavis) {
          alertes.push({ niveau: 'a_prevoir', categorie: 'charges', domaine: 'Charges', objet: poste + ' (' + soc + ')', sujet: 'Fin', jours: jf,
            message: poste + ' (' + soc + ') s\'arrête le ' + txtDate(fin) + ' (' + (jf === 0 ? 'aujourd\'hui' : 'dans ' + jf + ' j') + ')',
            cle: 'CHARGE_FIN|' + poste + '|' + soc + '|' + Utilities.formatDate(fin, FUSEAU, 'yyyy-MM-dd') });
        }
      }
    });
  }

  // 1 bis. Pense-bête mensuel (TVA, péages…) : rappel 7 jours avant la date du mois
  alertes = alertes.concat(taches_(ss, jour0));

  // 2. Finances : dernier mois importé
  var srcFin = finances_(ss);
  if (srcFin.lignes.length) {
    var fin = srcFin.lignes;
    var mois = fin.map(function (l) { return moisTexte_(l.Mois); }).filter(String).sort();
    var dernier = mois[mois.length - 1];
    if (dernier) {
      var seuil = nombre_(p.SEUIL_MARGE_PCT, 5);
      var parCamion = {};
      fin.filter(function (l) { return moisTexte_(l.Mois) === dernier; }).forEach(function (l) {
        var c = parCamion[l.Camion_ID] = parCamion[l.Camion_ID] || { ca: null, charges: null, incomplet: false };
        var ca = nombre_(l.CA, null);
        if (ca !== null) c.ca = (c.ca || 0) + ca;
        ['Carburant', 'Peages', 'Salaires', 'Entretien', 'Charges_Fixes', 'Charges_Mutualisees'].forEach(function (k) {
          var v = nombre_(l[k], null);
          if (v !== null) c.charges = (c.charges || 0) + v;
        });
        if (nombre_(l.Carburant, null) === null || nombre_(l.Salaires, null) === null) c.incomplet = true;
      });
      Object.keys(parCamion).forEach(function (id) {
        var c = parCamion[id];
        if (c.ca === null) {
          if (srcFin.calcule) return;   // finances calculées : camion sans tournée au planning ce mois-là
          alertes.push({ niveau: 'a_prevoir', categorie: 'donnees', domaine: 'Finances', objet: id, sujet: 'CA manquant',
            message: 'CA non renseigné pour ' + id + ' en ' + dernier, cle: 'CA_MANQUANT|' + id + '|' + dernier });
          return;
        }
        if (c.charges === null || c.ca === 0) return;
        var res = c.ca - c.charges, marge = res / c.ca * 100;
        var note = c.incomplet ? ' (charges incomplètes : carburant ou salaire manquant)' : '';
        if (res < 0) {
          alertes.push({ niveau: 'depasse', categorie: 'marge', domaine: 'Finances', objet: id, sujet: 'Résultat négatif',
            message: id + ' perd ' + euros_(-res) + ' en ' + dernier + note, cle: 'RESULTAT|' + id + '|' + dernier });
        } else if (marge < seuil) {
          alertes.push({ niveau: 'urgent', categorie: 'marge', domaine: 'Finances', objet: id, sujet: 'Marge faible',
            message: id + ' : marge de ' + fr1_(marge) + ' % en ' + dernier + note, cle: 'MARGE|' + id + '|' + dernier });
        }
      });
    }
  }

  // 3. Consommation de carburant sur 90 jours (méthode plein à plein)
  var shC = ss.getSheetByName('CARBURANT');
  if (shC) {
    var seuilConso = nombre_(p.SEUIL_CONSO_L100, 38);
    var conso = consommations_(lireTable_(shC), jour0, 90);
    Object.keys(conso).forEach(function (id) {
      if (conso[id] > seuilConso) {
        alertes.push({ niveau: 'urgent', categorie: 'conso', domaine: 'Carburant', objet: id, sujet: 'Consommation élevée',
          message: id + ' consomme ' + fr1_(conso[id]) + ' L/100 km sur 90 jours (seuil ' + seuilConso + ')',
          cle: 'CONSO|' + id + '|' + Utilities.formatDate(jour0, FUSEAU, 'yyyy-ww') });
      }
    });
  }

  var flotte = ss.getSheetByName('FLOTTE') ? lireTable_(ss.getSheetByName('FLOTTE')).filter(estActif_) : [];

  // 4. Véhicules indisponibles (colonne Statut de FLOTTE)
  flotte.forEach(function (l) {
    if (!estIndisponible_(l.Statut)) return;
    var jusqu = l.Indisponible_Jusqu_Au instanceof Date ? l.Indisponible_Jusqu_Au : dateDepuisTexte_(l.Indisponible_Jusqu_Au);
    var objet = l.Camion_ID + (l['Société'] ? ' (' + l['Société'] + ')' : '');
    alertes.push({ niveau: 'urgent', categorie: 'vehicules', domaine: 'Flotte', objet: objet, sujet: 'Indisponible',
      message: objet + ' indisponible : ' + l.Statut + (jusqu ? ' jusqu\'au ' + Utilities.formatDate(jusqu, FUSEAU, 'dd/MM/yyyy') : ''),
      cle: 'INDISPO|' + l.Camion_ID + '|' + l.Statut + '|' + (jusqu ? Utilities.formatDate(jusqu, FUSEAU, 'yyyy-MM-dd') : '') });
  });

  // 5. Clients à relancer : factures échues non payées sans relance récente, regroupées par client
  var shFa = ss.getSheetByName('FACTURES');
  if (shFa) {
    var joursRelance = nombre_(p.JOURS_RELANCE, 15);
    var parClient = {};
    lireTable_(shFa).forEach(function (l) {
      if (!factureEnAttente_(l.Statut)) return;
      var ech = l.Echeance instanceof Date ? l.Echeance : dateDepuisTexte_(l.Echeance);
      if (!ech || minuit_(ech) >= jour0) return;
      var relance = l.Derniere_Relance instanceof Date ? l.Derniere_Relance : dateDepuisTexte_(l.Derniere_Relance);
      if (relance && (jour0 - minuit_(relance)) / 86400000 < joursRelance) return;
      var c = parClient[l.Client] = parClient[l.Client] || { nb: 0, montant: 0, retardMax: 0, relance: null };
      c.nb++;
      c.montant += nombre_(l.Montant_TTC, 0);
      c.retardMax = Math.max(c.retardMax, Math.round((jour0 - minuit_(ech)) / 86400000));
      if (relance && (!c.relance || relance > c.relance)) c.relance = relance;
    });
    Object.keys(parClient).forEach(function (client) {
      var c = parClient[client];
      var depuis = c.relance ? 'dernière relance le ' + Utilities.formatDate(c.relance, FUSEAU, 'dd/MM/yyyy') : 'jamais relancé';
      alertes.push({ niveau: c.retardMax > 45 ? 'depasse' : 'urgent', categorie: 'relances', domaine: 'Factures', objet: client,
        sujet: 'Relance', jours: -c.retardMax,
        message: client + ' : ' + c.nb + ' facture(s) impayée(s), ' + euros_(c.montant) + ', échue(s) depuis ' + c.retardMax + ' j (' + depuis + ')',
        cle: 'RELANCE|' + client + '|' + (c.relance ? Utilities.formatDate(c.relance, FUSEAU, 'yyyy-MM-dd') : 'jamais') });
    });
  }

  // 6. Marge par activité en baisse : dernier mois comparé aux 3 mois précédents
  if (srcFin.lignes.length && (!srcFin.calcule || srcFin.moisReels >= 4)) {
    var activiteCamion = {};
    flotte.forEach(function (l) { if (l.Activite) activiteCamion[l.Camion_ID] = String(l.Activite).trim(); });
    alertes = alertes.concat(baissesMarge_(srcFin.lignes, activiteCamion, nombre_(p.SEUIL_BAISSE_MARGE_PTS, 5)));
  }

  // 7. Taux de retards du mois en cours
  var shL = ss.getSheetByName('LIVRAISONS');
  if (shL) {
    var moisCourant = Utilities.formatDate(jour0, FUSEAU, 'yyyy-MM'), nbL = 0, nbR = 0;
    lireTable_(shL).forEach(function (l) {
      var dt = l.Date instanceof Date ? l.Date : dateDepuisTexte_(l.Date);
      if (!dt || Utilities.formatDate(dt, FUSEAU, 'yyyy-MM') !== moisCourant) return;
      nbL += nombre_(l.Nb_Livraisons, 0);
      nbR += nombre_(l.Nb_Retards, 0);
    });
    var seuilRetards = nombre_(p.SEUIL_RETARDS_PCT, 5);
    if (nbL >= 20 && nbR / nbL * 100 > seuilRetards) {
      alertes.push({ niveau: 'urgent', categorie: 'retards', domaine: 'Livraisons', objet: moisCourant, sujet: 'Retards',
        message: fr1_(nbR / nbL * 100) + ' % de livraisons en retard ce mois-ci (' + nbR + ' sur ' + nbL + ', seuil ' + seuilRetards + ' %)',
        cle: 'RETARDS|' + moisCourant });
    }
  }

  // 9. Factures clients déposées : facture oubliée, écarts de m³ / prix / tournées, indexation
  try { alertes = alertes.concat(controleFactures_(ss, jour0).alertes); } catch (e) { console.warn('Contrôle factures : ' + e); }

  // 8. Plannings et litrages (Google Sheets reliés) : une erreur de lecture ne bloque pas les autres alertes
  var debutPlannings = debutPeriodePlannings_(jour0, nombre_(p.JOURS_MOIS_PRECEDENT, 10));
  try { alertes = alertes.concat(alertesPlannings_(plannings_(ss), jour0, debutPlannings)); } catch (e) { console.warn('Plannings : ' + e); }
  try { alertes = alertes.concat(alertesCamionsPlannings_(ss, plannings_(ss), jour0, debutPlannings)); } catch (e) { console.warn('Camions des plannings : ' + e); }
  try {
    alertes = alertes.concat(alertesConsoHebdo_(litrages_(ss), jour0, nombre_(p.SEUIL_CONSO_L100, 38), nombre_(p.SEUIL_HAUSSE_CONSO_PCT, 15),
      Math.max(1, nombre_(p.NB_SEMAINES_CONSO, 2))));
  } catch (e) { console.warn('Litrages : ' + e); }

  try { alertes = alertes.concat(controlePrefacs_(ss, jour0).alertes); } catch (e) { console.warn('Préfacs : ' + e); }
  try { alertes = alertes.concat(alertesPeages_(ss, jour0)); } catch (e) { console.warn('Péages : ' + e); }
  // 9. Comptabilité : points anormaux de la dernière balance de chaque société
  try {
    balances_(ss).forEach(function (b) {
      syntheseBalance_(b).points.forEach(function (pt) {
        alertes.push({ niveau: pt.niveau, categorie: 'compta', domaine: 'Comptabilité', objet: b.societe, sujet: pt.sujet,
          message: 'Balance ' + b.societe + ' au ' + dateFrTexte_(b.au) + ' : ' + pt.message, cle: 'COMPTA|' + b.societe + '|' + b.au + '|' + pt.code });
      });
    });
  } catch (e) { console.warn('Balance : ' + e); }

  var ordre = { depasse: 0, urgent: 1, a_prevoir: 2 };
  alertes.sort(function (a, b) {
    return (ordre[a.niveau] - ordre[b.niveau]) || ((a.jours === undefined ? 999 : a.jours) - (b.jours === undefined ? 999 : b.jours));
  });
  return alertes;
}

/**
 * Lignes de finances par mois et par camion. Si l'onglet FINANCES (import du classeur Excel) est rempli, il fait foi ;
 * sinon elles sont calculées :
 *  - CA et km : tournées des plannings (Inter + Carburant) par camion ;
 *  - charges : balances déposées. Entre deux balances du même exercice, la différence est répartie sur les mois écoulés
 *    (balance au 30/09 puis au 31/10 = charges d'octobre) ; une balance seule est ramenée à la moyenne mensuelle.
 *    Comptes portant une immatriculation -> camion ; les autres -> ligne « STRUCTURE » (charges non affectées).
 * Renvoie { lignes, calcule, moisReels, mois: { 'AAAA-MM': 'reel' | 'moyenne' } }.
 */
function finances_(ss) {
  var sh = ss.getSheetByName('FINANCES'), importees = sh ? lireTable_(sh) : [];
  if (importees.length) return { lignes: importees, calcule: false, moisReels: 99 };
  var shB = ss.getSheetByName('BALANCE'), par = {};
  var iso = function (v) { return v instanceof Date ? Utilities.formatDate(v, FUSEAU, 'yyyy-MM-dd') : String(v || ''); };
  (shB ? lireTable_(shB) : []).forEach(function (r) {
    var au = iso(r.Au); if (!r.Societe || !au) return;
    var b = (par[r.Societe] = par[r.Societe] || {})[au] = par[r.Societe][au] || { du: iso(r.Du), au: au, comptes: {} };
    b.comptes[String(r.Compte)] = { solde: nombre_(r.Debit, 0) - nombre_(r.Credit, 0), poste: String(r.Poste || '') || posteCompte_(r.Compte, r.Libelle), camion: plaque_(r.Camion) };
  });
  var colonne = function (poste) {
    return { 'Carburant': 'Carburant', 'Péages': 'Peages', 'Entretien': 'Entretien', 'Personnel': 'Salaires', 'Leasing': 'Charges_Fixes', 'Locations': 'Charges_Fixes',
      'Assurances': 'Charges_Fixes', 'Impôts et taxes': 'Charges_Fixes' }[poste] || 'Charges_Mutualisees';
  };
  var moisEntre = function (debut, fin) {   // 'AAAA-MM' de debut à fin inclus
    var res = [], a = +debut.slice(0, 4), m = +debut.slice(5, 7);
    while (a * 100 + m <= +fin.slice(0, 4) * 100 + +fin.slice(5, 7)) { res.push(a + '-' + ('0' + m).slice(-2)); m++; if (m > 12) { m = 1; a++; } }
    return res;
  };
  var charges = {}, socCamion = {}, typeMois = {};   // charges[M][soc|camion][colonne]
  Object.keys(par).forEach(function (soc) {
    var prev = null;
    Object.keys(par[soc]).sort().forEach(function (au) {
      var b = par[soc][au], memeExercice = prev && prev.du === b.du;
      var debut = memeExercice ? moisEntre(prev.au.slice(0, 7), au.slice(0, 7))[1] : (b.du || au).slice(0, 7);
      var mois = debut ? moisEntre(debut, au.slice(0, 7)) : [];
      if (!mois.length) { prev = b; return; }
      Object.keys(b.comptes).forEach(function (cpt) {
        if (!/^6/.test(cpt)) return;
        var c = b.comptes[cpt], delta = c.solde - (memeExercice && prev.comptes[cpt] ? prev.comptes[cpt].solde : 0);
        if (!delta) return;
        var cible = c.camion || 'STRUCTURE', col = colonne(c.poste);
        if (c.camion) socCamion[c.camion] = soc;
        mois.forEach(function (M) {
          var x = ((charges[M] = charges[M] || {})[soc + '|' + cible] = charges[M][soc + '|' + cible] || {});
          x[col] = (x[col] || 0) + delta / mois.length;
          typeMois[M] = mois.length === 1 ? 'reel' : (typeMois[M] === 'reel' ? 'reel' : 'moyenne');
        });
      });
      prev = b;
    });
  });
  var moisCompta = Object.keys(charges).sort();
  if (!moisCompta.length) return { lignes: [], calcule: true, moisReels: 0, mois: {} };
  // CA et km des plannings, par camion (société du camion : celle de la balance qui porte ses comptes, sinon FLOTTE, sinon chauffeurs)
  var pl = []; try { pl = plannings_(ss); } catch (e) { /* plannings non reliés */ }
  var flotteSoc = {}, shFl = ss.getSheetByName('FLOTTE');
  (shFl ? lireTable_(shFl) : []).forEach(function (f) { if (f['Société']) flotteSoc[plaque_(f.Camion_ID)] = /LPB/i.test(f['Société']) ? 'LPB' : 'Gleyzes'; });
  var votes = {}, prod = {}, connues = {}, corrige = {};
  Object.keys(socCamion).concat(Object.keys(flotteSoc)).forEach(function (k) { connues[k] = 1; });
  try { Object.keys(immatsConnues_(ss)).forEach(function (k) { connues[k] = 1; }); } catch (e) { /* échéances non reliées */ }
  var plaqueSure = function (p) {   // faute de frappe d'un caractère (GB042ZC pour GD042ZC) corrigée
    if (!p || connues[p]) return p;
    if (!(p in corrige)) corrige[p] = procheConnue_(p, connues) || p;
    return corrige[p];
  };
  pl.forEach(function (l) {
    var M = Utilities.formatDate(l.date, FUSEAU, 'yyyy-MM'); if (!charges[M]) return;
    var cam = plaqueSure(plaque_(l.camion)) || 'STRUCTURE', sc = l.societeChauffeur || l.societe || '';
    if (cam !== 'STRUCTURE' && sc) { var v = votes[cam] = votes[cam] || {}; v[sc] = (v[sc] || 0) + 1; }
    var k = M + '|' + cam + '|' + (cam === 'STRUCTURE' ? sc : '');
    var x = prod[k] = prod[k] || { ca: 0, km: null };
    x.ca += l.ca || 0; if (l.km) x.km = (x.km || 0) + l.km;
  });
  var societeDe = function (cam) {
    if (socCamion[cam]) return socCamion[cam];
    if (flotteSoc[cam]) return flotteSoc[cam];
    var v = votes[cam] || {}; return Object.keys(v).sort(function (a, b) { return v[b] - v[a]; })[0] || '';
  };
  var r2 = function (x) { return x === null || x === undefined ? '' : Math.round(x * 100) / 100; };
  var lignes = [];
  moisCompta.forEach(function (M) {
    var vus = {};   // 'société|camion' : une ligne par société pour un camion qui a des comptes dans les deux balances
    Object.keys(charges[M]).forEach(function (k) { vus[k] = 1; });
    Object.keys(prod).forEach(function (k) {
      var p = k.split('|'); if (p[0] !== M) return;
      vus[(p[1] === 'STRUCTURE' ? p[2] : societeDe(p[1])) + '|' + p[1]] = 1;
    });
    Object.keys(vus).sort().forEach(function (id) {
      var soc = id.split('|')[0], cam = id.split('|')[1], structure = cam === 'STRUCTURE';
      var ch = charges[M][id] || null;
      // le CA du camion va sur la ligne de sa société principale
      var pr = structure ? prod[M + '|STRUCTURE|' + soc] : (societeDe(cam) === soc ? prod[M + '|' + cam + '|'] : null);
      var avecCompta = Object.keys(charges[M]).some(function (k) { return k.indexOf(soc + '|') === 0; });   // la société a une balance ce mois-là
      var ligne = { Mois: M, Camion_ID: structure ? 'Non affecté (' + (soc || '?') + ')' : cam, 'Société': soc, CA: pr ? r2(pr.ca) : (avecCompta ? 0 : ''), KM: pr && pr.km ? pr.km : '' };
      ['Carburant', 'Peages', 'Salaires', 'Entretien', 'Charges_Fixes', 'Charges_Mutualisees'].forEach(function (c) {
        ligne[c] = ch ? r2(ch[c] || 0) : (avecCompta ? 0 : '');   // société avec balance : pas de compte = 0 €
      });
      lignes.push(ligne);
    });
  });
  var reels = Object.keys(typeMois).filter(function (m) { return typeMois[m] === 'reel'; }).length;
  return { lignes: lignes, calcule: true, moisReels: reels, mois: typeMois };
}

/**
 * Compare, par activité (colonne Activite de FLOTTE, à défaut la société), la marge du dernier mois importé
 * à celle des 3 mois précédents cumulés. Seuls les camions dont le CA est connu sont pris en compte.
 */
function baissesMarge_(finances, activiteCamion, seuilPts) {
  var mois = {};
  finances.forEach(function (l) { var m = moisTexte_(l.Mois); if (m) mois[m] = 1; });
  var liste = Object.keys(mois).sort();
  if (liste.length < 2) return [];
  var dernier = liste[liste.length - 1], precedents = liste.slice(-4, -1);
  var agg = {};
  finances.forEach(function (l) {
    var m = moisTexte_(l.Mois), periode = m === dernier ? 'd' : (precedents.indexOf(m) >= 0 ? 'p' : null);
    var ca = nombre_(l.CA, null);
    if (!periode) return;
    var act = activiteCamion[l.Camion_ID] ? 'l\'activité ' + activiteCamion[l.Camion_ID] : 'la société ' + (l['Société'] || '?');
    var a = agg[act] = agg[act] || { d: { ca: 0, ch: 0 }, p: { ca: 0, ch: 0 } };
    if (ca !== null) a[periode].ca += ca;
    ['Carburant', 'Peages', 'Salaires', 'Entretien', 'Charges_Fixes', 'Charges_Mutualisees'].forEach(function (k) {
      a[periode].ch += nombre_(l[k], 0);
    });
  });
  var res = [];
  Object.keys(agg).forEach(function (act) {
    var a = agg[act];
    if (a.d.ca <= 0 || a.p.ca <= 0) return;
    var md = (a.d.ca - a.d.ch) / a.d.ca * 100, mp = (a.p.ca - a.p.ch) / a.p.ca * 100;
    if (mp - md < seuilPts) return;
    res.push({ niveau: 'urgent', categorie: 'marge', domaine: 'Finances', objet: act, sujet: 'Marge en baisse',
      message: 'Marge de ' + act + ' en baisse : ' + fr1_(md) + ' % en ' + dernier + ' contre ' + fr1_(mp)
        + ' % les ' + precedents.length + ' mois précédents',
      cle: 'BAISSE_MARGE|' + act + '|' + dernier });
  });
  return res;
}

function estIndisponible_(statut) {
  var s = String(statut || '').trim().toLowerCase();
  return s !== '' && s.indexOf('dispo') !== 0;
}

function factureEnAttente_(statut) {
  var s = String(statut || '').trim().toLowerCase();
  return s.indexOf('pay') !== 0 && s !== 'réglée' && s !== 'reglee' && s !== 'annulée' && s !== 'annulee';
}

// ---------------------------------------------------------------------------
// Tableau « Échéances flotte » (Google Sheet séparé, lu directement)
// ---------------------------------------------------------------------------
var CACHE_EXTERNE_ = {};

function classeurEcheances_(ss) { return classeurParam_(ss, 'ID_CLASSEUR_ECHEANCES'); }

/** Ouvre le Google Sheet dont le lien (ou l'identifiant) est dans PARAMETRES > nomParam ; null si vide. */
function classeurParam_(ss, nomParam) {
  var v = String(lireParametres_(ss)[nomParam] || '').trim();
  if (!v) return null;
  if (CACHE_EXTERNE_[v]) return CACHE_EXTERNE_[v];
  var m = v.match(/\/d\/([a-zA-Z0-9_-]{20,})/), id = m ? m[1] : (/^[a-zA-Z0-9_-]{25,}$/.test(v) ? v : null);
  if (!id) {
    // Un nom de fichier a été écrit au lieu du lien : on le cherche dans Google Drive (Google Sheets uniquement)
    var it = DriveApp.getFilesByName(v), trouve = null;
    while (it.hasNext()) {
      var f = it.next();
      if (!f.isTrashed() && f.getMimeType() === MimeType.GOOGLE_SHEETS && (!trouve || f.getLastUpdated() > trouve.getLastUpdated())) trouve = f;
    }
    if (!trouve) {
      // Fichier renommé (ex. « FACTURE SCAPED » devenu « FACTURE SCAPED / TD ») : un Google Sheet dont le nom CONTIENT ce texte
      var it2 = DriveApp.searchFiles('title contains "' + v.replace(/["\\]/g, ' ') + '" and mimeType = "' + MimeType.GOOGLE_SHEETS + '" and trashed = false');
      while (it2.hasNext()) { var f2 = it2.next(); if (!trouve || f2.getLastUpdated() > trouve.getLastUpdated()) trouve = f2; }
      // on note le lien complet dans PARAMETRES : le fichier sera retrouvé même s'il est encore renommé
      if (trouve) { try { majParametre_(nomParam, trouve.getUrl()); } catch (e) { /* lecture seule : tant pis */ } }
    }
    if (!trouve) throw new Error('fichier « ' + v + ' » introuvable dans Google Drive (PARAMETRES > ' + nomParam +
      ') : collez plutôt le lien complet du fichier (https://docs.google.com/spreadsheets/d/…), ou vérifiez qu\'il est bien au format Google Sheets.');
    id = trouve.getId();
  }
  try {
    CACHE_EXTERNE_[v] = SpreadsheetApp.openById(id);
  } catch (e) {
    throw new Error('impossible d\'ouvrir le fichier indiqué dans PARAMETRES > ' + nomParam + ' (' + e.message + ')');
  }
  return CACHE_EXTERNE_[v];
}

/** Premier onglet du tableau « Échéances flotte » dont le nom (sans accents, en majuscules) correspond au motif. */
function ongletExterne_(ss, motif) {
  var ext = classeurEcheances_(ss);
  if (!ext) return null;
  return ext.getSheets().filter(function (sh) { return motif.test(cle_(sh.getName())); })[0] || null;
}

/** « Contrôle / Document » -> « CONTROLE/DOCUMENT » : sert à reconnaître les en-têtes quelle que soit leur écriture. */
function cle_(s) {
  return String(s || '').normalize('NFD').replace(/[̀-ͯ]/g, '').toUpperCase().replace(/[\s_]+/g, ' ').trim()
    .replace(/ ?\/ ?/g, '/');
}

function plaque_(s) { return String(s || '').toUpperCase().replace(/[\s-]/g, ''); }

var CATEGORIES_VEHICULE = /TRACTEUR|REMORQUE|CITERNE|PORTEUR|VEHICULE|TELECHARGEMENT/;

/**
 * Toutes les échéances suivies : colonnes de date de FLOTTE / SALARIES (si remplies)
 * + toutes les lignes du tableau « Échéances flotte » (y compris celles sans date, date = null).
 */
var CACHE_ECHEANCES_ = null;
function echeances_(ss) {
  if (CACHE_ECHEANCES_) return CACHE_ECHEANCES_;
  var res = echeancesLues_(ss);
  return (CACHE_ECHEANCES_ = res);
}

function echeancesLues_(ss) {
  var res = [];
  [['FLOTTE', 'Véhicule', 'Flotte'], ['SALARIES', 'Chauffeur', 'Salariés']].forEach(function (f) {
    var sh = ss.getSheetByName(f[0]);
    if (!sh) return;
    lireTable_(sh).filter(estActif_).forEach(function (l) {
      var nom = f[0] === 'FLOTTE' ? plaque_(l.Camion_ID) : ((l['Prénom'] || '') + ' ' + (l.Nom || '')).trim();
      if (!nom) return;
      ECHEANCES[f[0]].forEach(function (e) {
        var dt = l[e[0]] instanceof Date ? l[e[0]] : dateDepuisTexte_(l[e[0]]);
        if (!dt) return;
        var doc = e[1] + (e[0] === 'Date_Formation' && l.Formation_A_Prevoir ? ' (' + l.Formation_A_Prevoir + ')' : '');
        res.push({ categorie: f[0] === 'FLOTTE' ? (l.Type || f[1]) : f[1], domaine: f[2], nom: nom, document: doc, date: dt, periodicite: null });
      });
    });
  });

  var sh = ongletExterne_(ss, /ECHEANCE/);
  if (!sh || sh.getLastRow() < 2) return res;
  var v = sh.getRange(1, 1, sh.getLastRow(), sh.getLastColumn()).getValues();
  var e = v[0].map(cle_);
  var col = function (motif) { for (var i = 0; i < e.length; i++) if (motif.test(e[i])) return i; return -1; };
  var cCat = col(/^CATEGORIE/), cNom = col(/^NOM/), cDoc = col(/CONTROLE|DOCUMENT/), cPer = col(/^PERIODICITE/),
      cDer = col(/^DERNIER/), cEch = col(/^ECHEANCE/);
  if (cNom < 0 || cDoc < 0 || cEch < 0) throw new Error('colonnes « Nom », « Contrôle / Document » ou « Échéance » introuvables');
  var cat = '', nom = '';
  v.slice(1).forEach(function (l) {
    if (cCat >= 0 && String(l[cCat]).trim()) cat = String(l[cCat]).trim();
    if (String(l[cNom]).trim()) nom = String(l[cNom]).trim();
    var doc = String(l[cDoc] || '').trim();
    if (!doc || !nom) return;
    var date = l[cEch] instanceof Date ? l[cEch] : dateDepuisTexte_(l[cEch]);
    var per = cPer >= 0 ? nombre_(l[cPer], null) : null;
    var dernier = cDer >= 0 ? (l[cDer] instanceof Date ? l[cDer] : dateDepuisTexte_(l[cDer])) : null;
    if (!date && dernier && per) date = new Date(dernier.getFullYear(), dernier.getMonth() + per, dernier.getDate());
    var k = cle_(cat);
    var vehicule = CATEGORIES_VEHICULE.test(k);
    res.push({ categorie: cat || 'Autre', domaine: k === 'CHAUFFEUR' ? 'Salariés' : (vehicule ? 'Flotte' : 'Entreprise'),
      nom: vehicule ? plaque_(nom) : nom, document: doc, date: date, periodicite: per });
  });
  return res;
}

/** Onglet « CONGES - ABSENCES - FORMATION » du tableau « Échéances flotte », au format de l'onglet ABSENCES. */
function absencesExternes_(ss) {
  var sh = ongletExterne_(ss, /CONGE/);
  if (!sh || sh.getLastRow() < 2) return [];
  var v = sh.getRange(1, 1, sh.getLastRow(), sh.getLastColumn()).getValues();
  var e = v[0].map(cle_);
  var i = function (noms) { for (var k = 0; k < noms.length; k++) { var j = e.indexOf(noms[k]); if (j >= 0) return j; } return -1; };
  var cN = i(['CHAUFFEUR', 'SALARIE', 'NOM']), cT = i(['TYPE']), cD = i(['DEBUT']), cF = i(['FIN']), cC = i(['COMMENTAIRE', 'REMARQUE']);
  return v.slice(1).filter(function (l) { return cN >= 0 && String(l[cN]).trim(); }).map(function (l) {
    return { 'Salarié': String(l[cN]).trim(), Type: cT >= 0 ? l[cT] : '', 'Début': cD >= 0 ? l[cD] : '', Fin: cF >= 0 ? l[cF] : '',
      Remarque: cC >= 0 ? l[cC] : '' };
  });
}

/** Pense-bête mensuel : une alerte dans les 7 jours qui précèdent le jour du mois indiqué. */
function taches_(ss, jour0) {
  var sh = ongletExterne_(ss, /PENSE/);
  if (!sh || sh.getLastRow() < 2) return [];
  var v = sh.getRange(1, 1, sh.getLastRow(), sh.getLastColumn()).getValues();
  var res = [];
  v.slice(1).forEach(function (l) {
    var tache = String(l[0] || '').trim(), jour = nombre_(l[1], null), note = String(l[2] || '').trim();
    if (!tache || !jour) return;
    var dueCeMois = new Date(jour0.getFullYear(), jour0.getMonth(), Math.min(jour, new Date(jour0.getFullYear(), jour0.getMonth() + 1, 0).getDate()));
    var due = dueCeMois >= jour0 ? dueCeMois
      : new Date(jour0.getFullYear(), jour0.getMonth() + 1, Math.min(jour, new Date(jour0.getFullYear(), jour0.getMonth() + 2, 0).getDate()));
    var j = Math.round((due - jour0) / 86400000);
    if (j > 7) return;
    var dateTxt = Utilities.formatDate(due, FUSEAU, 'dd/MM/yyyy');
    res.push({ niveau: j <= 2 ? 'urgent' : 'a_prevoir', categorie: 'taches', domaine: 'Pense-bête', objet: tache, sujet: tache, jours: j,
      message: tache + ' : pour le ' + dateTxt + ' (' + (j === 0 ? 'aujourd\'hui' : 'dans ' + j + ' j') + ')' + (note ? ' — ' + note : ''),
      cle: 'TACHE|' + tache + '|' + Utilities.formatDate(due, FUSEAU, 'yyyy-MM-dd') });
  });
  return res;
}

// ---------------------------------------------------------------------------
// Plannings Inter (ITM) et Carburant : deux activités distinctes, jamais mélangées
// ---------------------------------------------------------------------------
var MOIS_ONGLETS = { JANVIER: 1, FEVRIER: 2, MARS: 3, AVRIL: 4, MAI: 5, JUIN: 6, JUILLET: 7, AOUT: 8, SEPTEMBRE: 9,
                     OCTOBRE: 10, NOVEMBRE: 11, DECEMBRE: 12 };
var CACHE_PLANNINGS_ = null, CACHE_LITRAGES_ = null;

/**
 * Une ligne par tournée (Inter) ou par livraison (Carburant), lue dans les onglets mensuels des deux plannings.
 * Les onglets « CA … », TARIFS, COMPARATIF… sont ignorés : le CA est recalculé ligne par ligne.
 */
function plannings_(ss) {
  if (CACHE_PLANNINGS_) return CACHE_PLANNINGS_;
  var res = [];
  [['ID_PLANNING_INTER', 'Inter'], ['ID_PLANNING_CARBURANT', 'Carburant']].forEach(function (src) {
    classeursPlanning_(ss, src[0]).forEach(function (ext) {
    ext.getSheets().forEach(function (sh) {
      var nom = cle_(sh.getName());
      if (/^CA\b|TARIF|COMPARATIF|RECAP|CAMIONS/.test(nom)) return;
      if (!Object.keys(MOIS_ONGLETS).some(function (m) { return nom.indexOf(m) >= 0; })) return;
      if (sh.getLastRow() < 2) return;
      var v = sh.getRange(1, 1, sh.getLastRow(), sh.getLastColumn()).getValues();
      // En-tête : la ligne qui contient « SOCIETE… » et « CHAUFFEUR… » (la case DATE est parfois écrasée par un n° de contrat)
      var ligneEntete = -1;
      for (var i = 0; i < Math.min(6, v.length); i++) {
        var h = v[i].map(cle_);
        if (h.some(function (x) { return x.indexOf('SOCIETE') === 0; }) && h.some(function (x) { return x.indexOf('CHAUFFEUR') === 0; })) { ligneEntete = i; break; }
      }
      if (ligneEntete < 0) return;
      var e = v[ligneEntete].map(cle_);
      // Mois et année de l'onglet : corrigent les fautes de frappe sur l'année (« 2025 » ou « 2029 » dans l'onglet JUIN 2026)
      var moisOnglet = MOIS_ONGLETS[Object.keys(MOIS_ONGLETS).filter(function (m) { return nom.indexOf(m) >= 0; })[0]];
      var an = (nom.match(/(20\d\d)/) || [])[1];
      var col = function (test) { for (var k = 0; k < e.length; k++) if (test(e[k])) return k; return -1; };
      var dernier = function (test) { for (var k = e.length - 1; k >= 0; k--) if (test(e[k])) return k; return -1; };
      var c = {
        date: Math.max(0, col(function (h) { return h === 'DATE' || h === 'DATES'; })), ca: e.indexOf('CA'), km: e.indexOf('KM'), litres: e.indexOf('LITRAGE'),
        // Planning Carburant : 1re colonne SOCIETE = société du chauffeur, 2e = société du client (qui facture).
        // Planning Inter : une seule colonne, les deux sont identiques.
        societe: dernier(function (h) { return h.indexOf('SOCIETE') === 0; }),
        societeChauffeur: col(function (h) { return h.indexOf('SOCIETE') === 0; }),
        chauffeur: col(function (h) { return h.indexOf('CHAUFFEUR') === 0; }),
        client: col(function (h) { return h === 'CLIENT'; }),
        lieu: (function () {   // « LIEU DE LIVRAISON », « LIVRAISON », « LIEU », « DESTINATION »… (jamais la date ou le n° de livraison)
          var k = col(function (h) { return h === 'LIEU DE LIVRAISON' || h === 'LIVRAISON'; });
          if (k < 0) k = col(function (h) { return /LIVRAISON|DESTINATION|^LIEU\b|^SITE\b|^STATION/.test(h) && !/DATE|HEURE|^N\W|^NB|NOMBRE|CHARGEMENT|LITR|M3|PRIX/.test(h); });
          return k;
        })(),
        chargement: col(function (h) { return h === 'CHARGEMENT' || h.indexOf('LIEU DE CHARGEMENT') === 0; }),
        contrat: col(function (h) { return h.indexOf('CONTRAT MANQUANT') === 0; }),
        numContrat: col(function (h) { return /^N\W{0,3}\s*CONTRAT$/.test(h); }), tournee: col(function (h) { return /^N\W{0,3}\s*TOURNEE$/.test(h); }),
        camion: col(function (h) { return /^(CAMION|VEHICULE|IMMAT|TRACTEUR)/.test(h); }),
        attente: col(function (h) { return h.indexOf('HEURES ATTENTE') === 0; }),
        m3: col(function (h) { return h === 'TOTAL'; }), prix: col(function (h) { return h === 'PRIX'; }),
        lvn: col(function (h) { return h === 'LVN'; }), termeFixe: col(function (h) { return h === 'TERME FIXE'; })
      };
      var val = function (l, k) { return k >= 0 ? l[k] : ''; };
      if (!an) {   // onglet sans année (« AOUT ») : année la plus fréquente parmi ses dates
        var compte = {};
        v.forEach(function (l) { if (l[c.date] instanceof Date) compte[l[c.date].getFullYear()] = (compte[l[c.date].getFullYear()] || 0) + 1; });
        an = Object.keys(compte).sort(function (a, b) { return compte[b] - compte[a]; })[0];
      }
      v.slice(ligneEntete + 1).forEach(function (l) {
        var dt = l[c.date] instanceof Date ? l[c.date] : dateDepuisTexte_(l[c.date]);
        if (dt && an && dt.getMonth() + 1 === moisOnglet && dt.getFullYear() !== +an) dt = new Date(+an, dt.getMonth(), dt.getDate());
        var chauffeur = String(val(l, c.chauffeur) || '').trim();
        var ca = nombre_(val(l, c.ca), null);
        if (!dt || (!chauffeur && !ca)) return;
        if (!ca && !nombre_(val(l, c.km), null) && !nombre_(val(l, c.litres), null)) return;   // ligne préparée mais pas encore remplie
        var normSoc = function (x) { var k = cle_(x); return k.indexOf('LPB') >= 0 ? 'LPB' : (k.indexOf('GLEYZES') >= 0 ? 'Gleyzes' : k); };
        res.push({
          date: dt, activite: src[1], societe: normSoc(val(l, c.societe)), societeChauffeur: normSoc(val(l, c.societeChauffeur)),
          chauffeur: chauffeur, client: String(val(l, c.client) || '').trim(), lieu: String(val(l, c.lieu) || '').trim(), chargement: String(val(l, c.chargement) || '').trim(),
          ca: ca, km: nombre_(val(l, c.km), null), litres: nombre_(val(l, c.litres), null),
          attente: nombre_(val(l, c.attente), null), contratManquant: String(val(l, c.contrat) || '').trim(),
          numContrat: String(val(l, c.numContrat) || '').replace(/\.0+$/, '').trim(), tournee: String(val(l, c.tournee) || '').replace(/\.0+$/, '').trim(),
          m3: nombre_(val(l, c.m3), null), prix: nombre_(val(l, c.prix), null), lvn: String(val(l, c.lvn) || '').replace(/\.0+$/, '').trim(),
          termeFixe: nombre_(val(l, c.termeFixe), null),
          dd: l.some(function (x) { return cle_(x) === 'DD'; }),   // double dépotage noté « DD » (colonne HEURES ATTENTES le plus souvent)
          camionSaisi: /^#/.test(String(val(l, c.camion))) ? '' : plaque_(val(l, c.camion))
        });
      });
    });
    });
  });
  // Une facture = un client = une société : la société d'un client Carburant (client + lieu) est celle de la majorité
  // de ses lignes, quel que soit le chauffeur ; une ligne saisie avec l'autre société est ramenée à celle du client.
  var majorite = {};
  res.forEach(function (l) {
    if (l.activite !== 'Carburant' || !l.societe) return;
    var k = cle_(l.client) + '|' + cle_(l.lieu), m = majorite[k] = majorite[k] || {};
    m[l.societe] = (m[l.societe] || 0) + 1;
  });
  res.forEach(function (l) {
    if (l.activite !== 'Carburant') return;
    var m = majorite[cle_(l.client) + '|' + cle_(l.lieu)];
    if (!m) return;
    var soc = Object.keys(m).sort(function (a, b) { return m[b] - m[a]; })[0];
    if (soc && soc !== l.societe) { l.societeSaisie = l.societe; l.societe = soc; }
  });
  attribuerCamions_(ss, res);
  CACHE_PLANNINGS_ = res;
  return res;
}

// ---------------------------------------------------------------------------
// Colonne CAMION des plannings : remplie automatiquement, modifiable à la main
// ---------------------------------------------------------------------------
var SOURCES_PLANNING = [['ID_PLANNING_INTER', 'Inter'], ['ID_PLANNING_CARBURANT', 'Carburant']];

/** Fichiers d'un planning, du plus ancien au plus récent : PARAMETRES > ID_PLANNING_… puis ID_PLANNING_…_2027, _2028… */
function classeursPlanning_(ss, base) {
  var p = lireParametres_(ss), cles = Object.keys(p).filter(function (k) { return new RegExp('^' + base + '_20\\d\\d$').test(k) && String(p[k] || '').trim(); }).sort();
  return [base].concat(cles).map(function (k) { return classeurParam_(ss, k); }).filter(Boolean);
}

// ---------------------------------------------------------------------------
// Plannings : réparation des onglets « CA <MOIS> » (Carburant) et création des fichiers de l'année suivante
// ---------------------------------------------------------------------------
var SURNOMS_CHAUFFEURS_ = { DANIEL: 'DANY', FABRICE: 'FAFA' };
var colLettre_ = function (n) { return colonneLettre_(n); };

/**
 * Onglets « CA <MOIS> <AN> » du planning Carburant : CA Gleyzes / LPB par chauffeur recalculés par formule depuis l'onglet du mois
 * (colonne CA, chauffeur, société du client), total, contrôle « CA total du planning ». Colonne B : nom au planning si différent
 * (Dany pour Daniel…). Les formules sont réécrites : Google les relit, ce qui corrige aussi les #N/A / #REF!.
 */
function reparerOngletsCA_(ext) {
  var feuilles = ext.getSheets(), parNom = {}, faits = [], pv = separateurFormules_(ext);
  // fichier réglé en français : Google peut exiger « ; » entre les arguments (les virgules n'apparaissent jamais dans nos textes)
  var formule = function (rg, f) { rg.setFormula(pv === ';' ? f.replace(/,/g, ';') : f); return rg; };
  feuilles.forEach(function (sh) { parNom[cle_(sh.getName())] = sh; });
  feuilles.forEach(function (ca) {
    var nomCa = cle_(ca.getName()); if (!/^CA /.test(nomCa)) return;
    var mois = parNom[nomCa.replace(/^CA /, '')]; if (!mois || mois.getLastRow() < 1) return;
    // colonnes de l'onglet du mois
    var v = mois.getRange(1, 1, Math.min(6, mois.getLastRow()), mois.getLastColumn()).getValues(), ent = -1;
    for (var i = 0; i < v.length; i++) if (v[i].some(function (x) { return cle_(x).indexOf('CHAUFFEUR') === 0; })) { ent = i; break; }
    if (ent < 0) return;
    var h = v[ent].map(cle_), cCh = -1, cSo = -1, cCa = -1;
    h.forEach(function (x, k) { if (cCh < 0 && x.indexOf('CHAUFFEUR') === 0) cCh = k; if (x.indexOf('SOCIETE') === 0) cSo = k; if (x === 'CA') cCa = k; });
    if (cCh < 0 || cCa < 0) return;
    var d = ent + 2, f = Math.max(mois.getMaxRows(), 400), q = "'" + mois.getName().replace(/'/g, "''") + "'!";
    // société du client : dernière colonne (avant le CA) remplie de GLEYZES / LPB, même si son titre a été effacé (MAI : « 3806/05 »)
    var ech = mois.getRange(d, 1, Math.min(80, Math.max(1, mois.getLastRow() - d + 1)), cCa).getValues();
    for (var k = cCa - 1; k >= 0; k--) {
      var pl = ech.filter(function (l) { return String(l[k]).trim(); }), soc = pl.filter(function (l) { return /GLEYZES|LPB/i.test(l[k]); });
      if (pl.length && soc.length >= pl.length * 0.8) { cSo = k; break; }
    }
    if (cSo < 0) return;
    var plage = function (c) { var L = colLettre_(c + 1); return q + '$' + L + '$' + d + ':$' + L + '$' + f; };
    var noms = mois.getRange(d, cCh + 1, Math.max(1, mois.getLastRow() - d + 1), 1).getValues().map(function (r) { return cle_(r[0]); }).join('|');
    // onglet CA : ligne d'en-tête (« Chauffeur ») et colonnes Gleyzes / LPB / total
    var w = ca.getRange(1, 1, Math.min(40, ca.getMaxRows()), Math.min(12, ca.getMaxColumns())).getValues(), lh = -1;
    for (var r = 0; r < w.length; r++) if (cle_(w[r][2]) === 'CHAUFFEUR') { lh = r; break; }
    if (lh < 0) return;
    var cG = -1, cL = -1, cT = -1;
    w[lh].forEach(function (x, k) { var t = cle_(x); if (t.indexOf('GLEYZES') >= 0 && cG < 0) cG = k; else if (t.indexOf('LPB') >= 0 && cL < 0) cL = k; else if (t.indexOf('TOTAL') === 0 && cT < 0) cT = k; });
    if (cG < 0 || cL < 0) return;
    var lignes = [], lt = -1;
    for (r = lh + 1; r < w.length; r++) {
      var n = cle_(w[r][2]); if (!n) continue;
      if (n.indexOf('TOTAL') === 0) { lt = r; break; }
      lignes.push(r);
    }
    if (lt < 0) return;
    var G = colLettre_(cG + 1), Lp = colLettre_(cL + 1), T = cT >= 0 ? colLettre_(cT + 1) : null;
    if (!String(w[lh][1] || '').trim()) ca.getRange(lh + 1, 2).setValue('Nom au planning (si différent)').setFontSize(8).setFontColor('#777777').setWrap(true);
    lignes.forEach(function (r) {
      var L = r + 1, nom = cle_(w[r][2]), sur = SURNOMS_CHAUFFEURS_[nom];
      // surnom utilisé au planning (DANY pour DANIEL) : noté en colonne B si le vrai nom n'y figure pas
      if (!String(w[r][1] || '').trim() && sur && noms.indexOf(nom) < 0 && noms.indexOf(sur) >= 0) ca.getRange(L, 2).setValue(sur).setFontColor('#777777');
      var qui = '"*"&IF($B' + L + '="",$C' + L + ',$B' + L + ')&"*"';
      var somme = function (soc) { return '=IF($C' + L + '="","",SUMIFS(' + plage(cCa) + ',' + plage(cCh) + ',' + qui + ',' + plage(cSo) + ',"*' + soc + '*"))'; };
      formule(ca.getRange(L, cG + 1), somme('GLEYZES'));
      formule(ca.getRange(L, cL + 1), somme('LPB'));
      if (T) formule(ca.getRange(L, cT + 1), '=IF($C' + L + '="","",' + G + L + '+' + Lp + L + ')');
    });
    var R = lt + 1, premier = lignes[0] + 1;
    ca.getRange(R, 3).setValue('TOTAL CA ' + ca.getName().replace(/^CA\s+/i, ''));
    ca.getRange(R, cG + 1).setFormula('=SUM(' + G + premier + ':' + G + (R - 1) + ')');
    ca.getRange(R, cL + 1).setFormula('=SUM(' + Lp + premier + ':' + Lp + (R - 1) + ')');
    if (T) ca.getRange(R, cT + 1).setFormula('=' + G + R + '+' + Lp + R);
    // contrôle : CA total du planning et écart (chauffeur absent de la liste ou mal écrit)
    var c1 = cle_(ca.getRange(R + 3, 3).getValue()), c2 = cle_(ca.getRange(R + 4, 3).getValue());
    if ((!c1 || c1.indexOf('CA TOTAL') === 0) && (!c2 || c2.indexOf('ECART') === 0) && T) {
      ca.getRange(R + 3, 3).setValue('CA total du planning');
      ca.getRange(R + 3, cG + 1).setFormula('=SUM(' + plage(cCa) + ')');
      ca.getRange(R + 4, 3).setValue('Écart (chauffeur non listé ?)');
      ca.getRange(R + 4, cG + 1).setFormula('=' + G + (R + 3) + '-' + T + R);
    }
    SpreadsheetApp.flush();
    var test = String(ca.getRange(lignes[0] + 1, cG + 1).getDisplayValue());
    faits.push(ca.getName() + (/^#/.test(test) ? ' (⚠ ' + test + ')' : ''));
  });
  return faits;
}

/** « , » ou « ; » : séparateur d'arguments accepté par ce fichier (essai dans un onglet temporaire). */
function separateurFormules_(ext) {
  var sh = ext.insertSheet('_test_formule_' + Date.now()), sep = ',';
  try {
    sh.getRange(1, 1).setFormula('=IF(1=1,1,0)'); SpreadsheetApp.flush();
    if (String(sh.getRange(1, 1).getDisplayValue()) !== '1') {
      sh.getRange(1, 1).setFormula('=IF(1=1;1;0)'); SpreadsheetApp.flush();
      if (String(sh.getRange(1, 1).getDisplayValue()) === '1') sep = ';';
    }
  } catch (e) { /* on garde la virgule */ }
  ext.deleteSheet(sh);
  return sep;
}

/** Menu : répare les onglets CA du (des) planning(s) Carburant. */
function reparerCAPlanningManuel() {
  var ss = classeur_(), ui = SpreadsheetApp.getUi(), msgs = [];
  classeursPlanning_(ss, 'ID_PLANNING_CARBURANT').forEach(function (ext) {
    var f = reparerOngletsCA_(ext); msgs.push(ext.getName() + ' : ' + (f.length ? f.length + ' onglets CA recalculés (' + f.join(', ') + ')' : 'aucun onglet CA reconnu'));
  });
  ui.alert(msgs.join('\n') || 'PARAMETRES > ID_PLANNING_CARBURANT est vide');
}

/**
 * Crée les plannings (Inter et Carburant) de l'année suivante : copie du fichier de l'année en cours dans le même dossier,
 * onglets renommés (JANVIER 2026 → JANVIER 2027 ; les formules suivent), saisies des onglets mensuels effacées (formules,
 * mise en forme, TARIFS et CAMIONS conservés), titres des onglets CA / COMPARATIF mis à l'année. Lien noté dans PARAMETRES
 * (ID_PLANNING_…_2027) : le tableau de bord lit les deux années.
 */
function creerPlanningsAnneeSuivante_(ss, anCible) {
  var res = [];
  SOURCES_PLANNING.forEach(function (src) {
    var base = src[0], cle = base + '_' + anCible, p = lireParametres_(ss);
    if (String(p[cle] || '').trim()) { res.push(src[1] + ' ' + anCible + ' : existe déjà (PARAMETRES > ' + cle + ')'); return; }
    var source = classeursPlanning_(ss, base).slice(-1)[0];
    if (!source) { res.push(src[1] + ' : PARAMETRES > ' + base + ' vide'); return; }
    var anSrc = String(anCible - 1);
    if (src[1] === 'Carburant') reparerOngletsCA_(source);
    var fichier = DriveApp.getFileById(source.getId()), dossiers = fichier.getParents();
    var nom = /20\d\d/.test(source.getName()) ? source.getName().replace(/20\d\d/, String(anCible)) : source.getName() + ' ' + anCible;
    var copie = dossiers.hasNext() ? fichier.makeCopy(nom, dossiers.next()) : fichier.makeCopy(nom);
    var ext = SpreadsheetApp.openById(copie.getId()), vides = 0;
    ext.getSheets().forEach(function (sh) {
      var n = sh.getName();
      if (n.indexOf(anSrc) >= 0) sh.setName(n.split(anSrc).join(String(anCible)));   // les formules qui pointent vers l'onglet suivent
    });
    ext.getSheets().forEach(function (sh) {
      var n = cle_(sh.getName());
      if (/^CA |COMPARATIF|RECAP/.test(n)) {   // titres (« CHIFFRE D'AFFAIRES JANVIER 2026 ») : textes seulement, jamais les formules ni les nombres
        if (sh.getLastRow() < 1) return;
        var rg = sh.getRange(1, 1, sh.getLastRow(), sh.getLastColumn()), tv = rg.getValues(), tf = rg.getFormulas();
        tv.forEach(function (l, i) { l.forEach(function (x, j) { if (!tf[i][j] && typeof x === 'string' && x.indexOf(anSrc) >= 0) sh.getRange(i + 1, j + 1).setValue(x.split(anSrc).join(String(anCible))); }); });
        return;
      }
      if (!moisOnglet_(sh.getName()) || sh.getLastRow() < 2) return;
      var lr = sh.getLastRow(), lc = sh.getLastColumn(), h = sh.getRange(1, 1, Math.min(6, lr), lc).getValues(), ent = -1;
      for (var i = 0; i < h.length; i++) if (h[i].some(function (x) { return cle_(x).indexOf('CHAUFFEUR') === 0; })) { ent = i; break; }
      if (ent < 0 || lr <= ent + 1) return;
      // garde les formules, efface les valeurs saisies (dates, chauffeurs, clients, quantités…)
      var r = sh.getRange(ent + 2, 1, lr - ent - 1, lc), f = r.getFormulas();
      r.clearContent(); r.setFormulas(f); vides++;
    });
    majParametre_(cle, ext.getUrl(), 'Planning ' + src[1] + ' ' + anCible + ' (créé par le tableau de bord ; lu en plus de ' + base + ')');
    res.push(src[1] + ' ' + anCible + ' créé : « ' + nom + ' » (' + vides + ' onglets mensuels vidés)\n' + ext.getUrl());
  });
  return res;
}

// ---------------------------------------------------------------------------
// Planning Inter : rendre les mois suivants identiques au mois modèle (colonnes, formules, mise en forme)
// ---------------------------------------------------------------------------
var MOIS_NOMS_PLEINS_ = ['JANVIER', 'FEVRIER', 'MARS', 'AVRIL', 'MAI', 'JUIN', 'JUILLET', 'AOUT', 'SEPTEMBRE', 'OCTOBRE', 'NOVEMBRE', 'DECEMBRE'];
function cleColonne_(h) { return cle_(h).replace(/[^A-Z0-9]/g, ''); }

/**
 * Plan de recopie (sans appel Google, testable) : pour chaque colonne du modèle, la colonne de l'ancien onglet qui contient
 * la même donnée (même titre), et les colonnes de l'ancien onglet absentes du modèle (gardées à la suite, rien n'est perdu).
 */
function planAlignement_(enteteModele, enteteAncien) {
  var idx = {}; enteteAncien.forEach(function (h, i) { var k = cleColonne_(h); if (k && idx[k] === undefined) idx[k] = i; });
  var pris = {}, colonnes = enteteModele.map(function (h) { var k = cleColonne_(h), i = k ? idx[k] : undefined; if (i !== undefined) pris[i] = 1; return i === undefined ? -1 : i; });
  var extras = [];
  enteteAncien.forEach(function (h, i) { if (!pris[i] && String(h || '').trim() && !/^COLUMN \d+$/.test(cle_(h))) extras.push(i); });
  return { colonnes: colonnes, extras: extras };
}

/** Remplace dans une formule du modèle les plages du mois précédent du modèle par celles du mois précédent de la cible. */
function plagesMoisPrecedent_(formule, nomPrecModele, nomPrecCible, lettreLivraison, lettreKm, derniere) {
  var res = [], re = new RegExp("'" + nomPrecModele.replace(/[.*+?^${}()|[\]\\]/g, '\\$&') + "'!\\$[A-Z]+\\$\\d+:\\$[A-Z]+\\$\\d+", 'g'), m, n = 0;
  while ((m = re.exec(formule))) {
    var lettre = n === 0 ? lettreLivraison : lettreKm; n++;
    res.push([m[0], "'" + nomPrecCible + "'!$" + lettre + '$2:$' + lettre + '$' + derniere]);
  }
  return res;
}

function nomMoisOnglet_(ext, mois, an) {
  var s = ext.getSheets().filter(function (sh) { var m = moisOnglet_(sh.getName()); return m && m.mois === mois && (!m.an || m.an === an); })[0];
  return s ? s.getName() : MOIS_NOMS_PLEINS_[mois - 1] + ' ' + an;
}

/** Aligne sur l'onglet modèle (ex. OCTOBRE 2026) tous les onglets mensuels qui le suivent dans l'année, et leurs onglets CA. */
function alignerMoisSurModele_(ext, nomModele, tousLesMois) {
  var modele = ext.getSheetByName(nomModele); if (!modele) throw new Error('Onglet « ' + nomModele + ' » introuvable');
  var mm = moisOnglet_(nomModele), an = mm.an || new Date().getFullYear();
  var lc = modele.getLastColumn(), hM = modele.getRange(1, 1, 1, lc).getValues()[0];
  while (lc > 1 && !String(hM[lc - 1]).trim()) lc--;
  hM = hM.slice(0, lc);
  var colOf = function (re) { for (var i = 0; i < hM.length; i++) if (re.test(cle_(hM[i]))) return i; return -1; };
  var cLiv = colOf(/^LIVRAISON/), cKm = colOf(/^KM$/);
  // formules du modèle : ligne 2 pour les colonnes calculées ; KM : première ligne qui a une formule
  var nbM = Math.max(2, modele.getLastRow()), fM = modele.getRange(2, 1, Math.min(nbM, 400), lc).getFormulas();
  var colsFormule = [], ligneKm = -1;
  for (var c = 0; c < lc; c++) {
    if (c === cKm) { for (var r = 0; r < fM.length; r++) if (fM[r][c]) { ligneKm = r + 2; break; } continue; }
    if (fM[0][c]) colsFormule.push(c);
  }
  var finFormules = 2; for (r = fM.length - 1; r >= 0; r--) if (fM[r].some(String)) { finFormules = r + 2; break; }
  var precModele = nomMoisOnglet_(ext, mm.mois === 1 ? 12 : mm.mois - 1, mm.mois === 1 ? an - 1 : an);
  var formuleKm = ligneKm > 0 ? fM[ligneKm - 2][cKm] : '';
  var caModele = ext.getSheetByName('CA ' + nomModele), faits = [];
  ext.getSheets().forEach(function (T) {
    var mt = moisOnglet_(T.getName());
    if (!mt || (mt.an && mt.an !== an) || (!tousLesMois && mt.mois <= mm.mois) || T.getSheetId() === modele.getSheetId()) return;
    var lr = Math.max(1, T.getLastRow()), lcT = Math.max(1, T.getLastColumn());
    var anc = T.getRange(1, 1, lr, lcT).getValues(), ancF = T.getRange(1, 1, lr, lcT).getFormulas(), hA = anc[0], plan = planAlignement_(hM, hA);
    var derniere = 1; for (r = anc.length - 1; r >= 1; r--) if (String(anc[r][0]).trim() || String(anc[r][2]).trim()) { derniere = r + 1; break; }
    var nData = derniere - 1, nF = Math.max(finFormules - 1, nData), largeur = lc + plan.extras.length;
    if (T.getMaxColumns() < largeur) T.insertColumnsAfter(T.getMaxColumns(), largeur - T.getMaxColumns());
    if (T.getMaxRows() < nF + 1) T.insertRowsAfter(T.getMaxRows(), nF + 1 - T.getMaxRows());
    // 1. tout effacer puis reprendre la mise en forme du modèle (couleurs, retours à la ligne, largeurs, listes, mises en forme conditionnelles)
    T.getRange(1, 1, T.getMaxRows(), T.getMaxColumns()).clear(); T.setConditionalFormatRules([]);
    var zone = modele.getRange(1, 1, Math.min(modele.getMaxRows(), T.getMaxRows()), lc);
    zone.copyTo(T.getRange(1, 1), SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
    zone.copyTo(T.getRange(1, 1), SpreadsheetApp.CopyPasteType.PASTE_DATA_VALIDATION, false);
    zone.copyTo(T.getRange(1, 1), SpreadsheetApp.CopyPasteType.PASTE_CONDITIONAL_FORMATTING, false);
    zone.copyTo(T.getRange(1, 1), SpreadsheetApp.CopyPasteType.PASTE_COLUMN_WIDTHS, false);
    T.setRowHeight(1, modele.getRowHeight(1));
    T.setFrozenRows(modele.getFrozenRows()); T.setFrozenColumns(modele.getFrozenColumns());
    // 2. titres
    T.getRange(1, 1, 1, lc).setValues([hM]);
    if (plan.extras.length) T.getRange(1, lc + 1, 1, plan.extras.length).setValues([plan.extras.map(function (i) { return hA[i]; })]);
    // 3. formules du modèle recopiées sur toutes les lignes (Google ajuste les numéros de ligne)
    colsFormule.forEach(function (c) { modele.getRange(2, c + 1).copyTo(T.getRange(2, c + 1, nF, 1)); });
    if (ligneKm > 0) modele.getRange(ligneKm, cKm + 1).copyTo(T.getRange(2, cKm + 1, nF, 1));
    // 4. données saisies, colonne par colonne (valeurs, jamais d'anciennes formules décalées)
    if (nData > 0) {
      plan.colonnes.forEach(function (i, c) {
        if (i < 0 || colsFormule.indexOf(c) >= 0) return;
        if (c === cKm && ligneKm > 0) {   // KM : le chiffre tapé est gardé, sinon la formule du modèle
          for (var r = 1; r <= nData; r++) { var v = anc[r][i]; if (!ancF[r][i] && v !== '' && v !== null && !isNaN(Number(v))) T.getRange(r + 1, c + 1).setValue(Number(v)); }
          return;
        }
        T.getRange(2, c + 1, nData, 1).setValues(anc.slice(1, derniere).map(function (l) { return [l[i]]; }));
      });
      plan.extras.forEach(function (i, k) { T.getRange(2, lc + k + 1, nData, 1).setValues(anc.slice(1, derniere).map(function (l) { return [l[i]]; })); });
    }
    // 5. les formules qui vont chercher le mois précédent (KM d'une même livraison) pointent vers le mois précédent de cet onglet
    if (mt.mois === 1) {   // janvier : pas de mois précédent dans ce fichier, la recherche dans le mois d'avant est retirée de la formule KM
      if (formuleKm && cKm >= 0 && nF > 0) {
        var rgK = T.getRange(2, cKm + 1, nF, 1), fk = rgK.getFormulas();
        if (fk.some(function (x) { return x[0]; })) rgK.setFormulas(fk.map(function (x) { return [String(x[0]).replace(/IFERROR\(LOOKUP\(2,1\/\(TRIM\('[^']+'!\$[A-Z]+\$\d+:\$[A-Z]+\$\d+\)=TRIM\([A-Z]+\d+\)\),'[^']+'!\$[A-Z]+\$\d+:\$[A-Z]+\$\d+\),""\)/g, '""')]; }));
      }
    } else { var precCible = nomMoisOnglet_(ext, mt.mois - 1, an);
    if (formuleKm && cLiv >= 0) plagesMoisPrecedent_(formuleKm, precModele, precCible, colonneLettre_(cLiv + 1), colonneLettre_(cKm + 1), 250).forEach(function (p) {
      T.createTextFinder(p[0]).matchFormulaText(true).replaceAllWith(p[1]);
    }); }
    // 6. onglet « CA <MOIS> » : copie de l'onglet CA du modèle, mois remplacé
    var ca = ext.getSheetByName('CA ' + T.getName());
    if (caModele && ca) {
      ca.getRange(1, 1, ca.getMaxRows(), ca.getMaxColumns()).clear(); ca.setConditionalFormatRules([]);
      var zc = caModele.getRange(1, 1, Math.min(caModele.getMaxRows(), ca.getMaxRows()), Math.min(caModele.getMaxColumns(), ca.getMaxColumns()));
      zc.copyTo(ca.getRange(1, 1)); zc.copyTo(ca.getRange(1, 1), SpreadsheetApp.CopyPasteType.PASTE_COLUMN_WIDTHS, false);
      ca.createTextFinder("'" + nomModele + "'!").matchFormulaText(true).replaceAllWith("'" + T.getName() + "'!");
      var v = ca.getDataRange().getValues(), f = ca.getDataRange().getFormulas();
      v.forEach(function (l, r) { l.forEach(function (x, c) { if (!f[r][c] && typeof x === 'string' && x.indexOf(nomModele) >= 0) ca.getRange(r + 1, c + 1).setValue(x.split(nomModele).join(T.getName())); }); });
    }
    faits.push(T.getName() + ' (' + nData + ' lignes reprises' + (plan.extras.length ? ', colonnes en plus gardées à droite : ' + plan.extras.map(function (i) { return hA[i]; }).join(', ') : '') + ')');
  });
  return faits;
}

function alignerPlanningInter_(essai) {
  var ss = classeur_(), ui = SpreadsheetApp.getUi(), source = classeursPlanning_(ss, 'ID_PLANNING_INTER').slice(-1)[0];
  if (!source) { ui.alert('PARAMETRES > ID_PLANNING_INTER est vide'); return; }
  var defaut = (source.getSheets().map(function (s) { return s.getName(); }).filter(function (n) { return /^OCTOBRE/i.test(cle_(n)); })[0]) || '';
  var rep = ui.prompt('Mois modèle', 'Onglet à prendre comme modèle (laisser vide pour « ' + defaut + ' »). Les mois qui le suivent deviendront identiques ' +
    '(colonnes, formules, mise en forme), sans perdre les saisies.' + (essai ? '\n\nTravail sur une COPIE D\'ESSAI : votre planning n\'est pas modifié.' : '\n\n⚠ Votre VRAI planning sera modifié.'), ui.ButtonSet.OK_CANCEL);
  if (rep.getSelectedButton() !== ui.Button.OK) return;
  var nomModele = rep.getResponseText().trim() || defaut, ext = source;
  if (essai) {
    var f = DriveApp.getFileById(source.getId()), d = f.getParents(), nom = source.getName() + ' – ESSAI ' + Utilities.formatDate(new Date(), FUSEAU, 'dd-MM HH:mm');
    var copie = d.hasNext() ? f.makeCopy(nom, d.next()) : f.makeCopy(nom);
    ext = SpreadsheetApp.openById(copie.getId());
  }
  var faits = alignerMoisSurModele_(ext, nomModele);
  ui.alert((essai ? 'Copie d\'essai prête : ' + ext.getName() + '\n' + ext.getUrl() + '\n\n' : 'Planning modifié.\n\n') +
    (faits.length ? 'Onglets mis comme « ' + nomModele + ' » :\n' + faits.join('\n') : 'Aucun mois après « ' + nomModele + ' » dans ce fichier.'));
}
function alignerPlanningInterEssai() { alignerPlanningInter_(true); }

/** Menu : dans les plannings Inter et Carburant de l'année prochaine, tous les mois deviennent identiques à DECEMBRE
 *  (colonnes, formules, couleurs, largeurs, listes, onglets CA). Les fichiers de l'année en cours ne sont pas touchés. */
function alignerPlanningsAnneeProchaine() {
  var ss = classeur_(), ui = SpreadsheetApp.getUi(), an = new Date().getFullYear() + 1, p = lireParametres_(ss), res = [];
  if (ui.alert('Plannings ' + an + ' : tous les mois comme DECEMBRE ?', 'Dans les fichiers ' + an + ' (Inter et Carburant), chaque onglet mensuel prend exactement les colonnes, formules et mise en forme ' +
    'de l\'onglet DECEMBRE ' + an + ' (lui-même copié de décembre ' + (an - 1) + '). Les saisies déjà faites sont gardées. Les plannings ' + (an - 1) + ' ne sont pas modifiés.', ui.ButtonSet.OK_CANCEL) !== ui.Button.OK) return;
  SOURCES_PLANNING.forEach(function (src) {
    var cle = src[0] + '_' + an;
    if (!String(p[cle] || '').trim()) { res.push(src[1] + ' ' + an + ' : PARAMETRES > ' + cle + ' vide (lancez d\'abord « Créer les plannings de l\'année prochaine »)'); return; }
    try {
      var ext = classeurParam_(ss, cle);
      var dec = ext.getSheets().filter(function (sh) { var m = moisOnglet_(sh.getName()); return m && m.mois === 12; })[0];
      if (!dec) { res.push(src[1] + ' ' + an + ' : onglet DECEMBRE introuvable'); return; }
      var faits = alignerMoisSurModele_(ext, dec.getName(), true);
      res.push(src[1] + ' ' + an + ' : ' + faits.length + ' mois mis comme « ' + dec.getName() + ' »');
    } catch (e) { res.push(src[1] + ' ' + an + ' : ' + e.message); }
  });
  ui.alert(res.join('\n\n'));
}
function alignerPlanningInterReel() {
  var ui = SpreadsheetApp.getUi();
  if (ui.alert('Modifier le vrai planning Inter ?', 'À faire seulement après avoir vérifié la copie d\'essai.', ui.ButtonSet.YES_NO) !== ui.Button.YES) return;
  alignerPlanningInter_(false);
}

/**
 * Fichier « Litrages véhicules » de l'année suivante : copie du dernier (ID_LITRAGES ou ID_LITRAGES_<année>), dans le même dossier,
 * onglets et titres passés à la nouvelle année, dates des semaines décalées de 52 semaines (lundis gardés), cases saisies
 * (Km début, Km fin, Litres) vidées, formules gardées ; lien noté dans PARAMETRES (ID_LITRAGES_<année>).
 */
function creerLitragesAnneeSuivante_(ss, anCible) {
  var cle = 'ID_LITRAGES_' + anCible, p = lireParametres_(ss);
  if (String(p[cle] || '').trim()) return 'Litrages ' + anCible + ' : existe déjà (PARAMETRES > ' + cle + ')';
  var source = classeursPlanning_(ss, 'ID_LITRAGES').slice(-1)[0];
  if (!source) return 'Litrages : PARAMETRES > ID_LITRAGES vide';
  var anSrc = String(anCible - 1), fichier = DriveApp.getFileById(source.getId()), dossiers = fichier.getParents();
  var nom = /20\d\d/.test(source.getName()) ? source.getName().replace(/20\d\d/, String(anCible)) : source.getName() + ' ' + anCible;
  var copie = dossiers.hasNext() ? fichier.makeCopy(nom, dossiers.next()) : fichier.makeCopy(nom);
  var ext = SpreadsheetApp.openById(copie.getId()), vides = 0, JOUR = 86400000;
  ext.getSheets().forEach(function (sh) { var n = sh.getName(); if (n.indexOf(anSrc) >= 0) sh.setName(n.split(anSrc).join(String(anCible))); });
  ext.getSheets().forEach(function (sh) {
    if (sh.getLastRow() < 1 || sh.getLastColumn() < 1) return;
    var rg = sh.getRange(1, 1, sh.getLastRow(), sh.getLastColumn()), v = rg.getValues(), f = rg.getFormulas();
    // ligne des titres de saisie : celle qui contient « Km » et « Litres »
    var rT = -1;
    for (var i = 0; i < Math.min(15, v.length) && rT < 0; i++) {
      var h = v[i].map(cle_);
      if (h.some(function (x) { return /^KM/.test(x); }) && h.some(function (x) { return /^LITRE/.test(x); })) rT = i;
    }
    var aVider = rT < 0 ? [] : v[rT].map(function (x, c) { return /^KM\s*(DEBUT|FIN|DEPART|ARRIVEE)|^LITRES?$|^LITRES? DE LA SEMAINE|^PLEINS?/.test(cle_(x)) ? c : -1; }).filter(function (c) { return c >= 0; });
    var change = false;
    for (var r = 0; r < v.length; r++) for (var c = 0; c < v[r].length; c++) {
      // pleins tapés en calcul (=456+434) dans une case de saisie : ce sont des saisies, vidées aussi
      if (f[r][c] && r > rT && rT >= 0 && aVider.indexOf(c) >= 0 && /^=[\d\s+\-*\/.,()]+$/.test(f[r][c])) { f[r][c] = ''; v[r][c] = ''; change = true; continue; }
      if (f[r][c]) continue;
      var x = v[r][c];
      if (x instanceof Date && x.getFullYear() >= 2000) { v[r][c] = new Date(x.getTime() + 364 * JOUR); change = true; }         // semaine suivante de l'année, même jour de la semaine
      else if (r > rT && rT >= 0 && aVider.indexOf(c) >= 0 && x !== '') { v[r][c] = ''; change = true; }                          // saisies de la semaine
      else if (typeof x === 'string' && x.indexOf(anSrc) >= 0) { v[r][c] = x.split(anSrc).join(String(anCible)); change = true; }  // titres
    }
    if (!change) return;
    // les formules sont réécrites telles quelles (texte de formule) : elles restent intactes
    var sortie = v.map(function (l, r2) { return l.map(function (x, c2) { return f[r2][c2] ? f[r2][c2] : x; }); });
    rg.setValues(sortie);
    vides++;
  });
  majParametre_(cle, ext.getUrl(), 'Lien du Google Sheet « Litrages véhicules ' + anCible + ' » (créé par le tableau de bord ; lu en plus de ID_LITRAGES)');
  return 'Litrages ' + anCible + ' créé : « ' + nom + ' » (' + vides + ' onglets passés en ' + anCible + ')\n' + ext.getUrl();
}
function creerLitragesAnneeSuivanteManuel() {
  var ss = classeur_(), ui = SpreadsheetApp.getUi(), an = new Date().getFullYear() + 1;
  if (ui.alert('Créer le fichier Litrages ' + an + ' ?', 'Copie du fichier Litrages véhicules ' + (an - 1) + ' dans le même dossier Drive : onglets et titres en ' + an +
    ', semaines décalées sur ' + an + ', Km et litres vidés, formules gardées. Le fichier ' + (an - 1) + ' n\'est pas modifié.', ui.ButtonSet.OK_CANCEL) !== ui.Button.OK) return;
  ui.alert(creerLitragesAnneeSuivante_(ss, an));
}

function creerPlanningsAnneeSuivanteManuel() {
  var ss = classeur_(), ui = SpreadsheetApp.getUi(), an = new Date().getFullYear() + 1;
  if (ui.alert('Créer les plannings ' + an + ' ?', 'Copie des plannings Inter et Carburant de ' + (an - 1) + ' dans le même dossier Drive, onglets renommés en ' + an +
    ', saisies effacées (formules, tarifs et camions conservés). Les fichiers ' + (an - 1) + ' ne sont pas modifiés (sauf réparation des onglets CA).', ui.ButtonSet.OK_CANCEL) !== ui.Button.OK) return;
  ui.alert(creerPlanningsAnneeSuivante_(ss, an).join('\n\n'));
}

/** Mois / année d'un onglet mensuel (« SEPTEMBRE 2026 », « AOUT ») ; null pour les onglets CA, TARIFS… */
function moisOnglet_(nomOnglet) {
  var nom = cle_(nomOnglet);
  if (/^CA\b|TARIF|COMPARATIF|RECAP|CAMIONS/.test(nom)) return null;
  var m = Object.keys(MOIS_ONGLETS).filter(function (x) { return nom.indexOf(x) >= 0; })[0];
  if (!m) return null;
  var an = (nom.match(/(20\d\d)/) || [])[1];
  return { mois: MOIS_ONGLETS[m], an: an ? +an : null };
}

/** Ligne d'en-tête (0-based) et colonnes utiles d'un onglet mensuel de planning. */
function structurePlanning_(v) {
  for (var i = 0; i < Math.min(6, v.length); i++) {
    var h = v[i].map(cle_);
    var ch = -1, cam = -1, dt = -1;
    h.forEach(function (x, k) {
      if (ch < 0 && x.indexOf('CHAUFFEUR') === 0) ch = k;
      if (cam < 0 && /^(CAMION|VEHICULE|IMMAT|TRACTEUR)/.test(x)) cam = k;
      if (dt < 0 && (x === 'DATE' || x === 'DATES')) dt = k;
    });
    if (ch >= 0 && h.some(function (x) { return x.indexOf('SOCIETE') === 0; })) return { entete: i, chauffeur: ch, camion: cam, date: Math.max(0, dt) };
  }
  return null;
}

/** Immatriculation connue qui ne diffère que d'un caractère (faute de frappe probable), s'il n'y en a qu'une. */
function procheConnue_(p, connues) {
  var c = Object.keys(connues).filter(function (k) { return k.length === p.length && k.split('').filter(function (ch, i) { return ch !== p[i]; }).length === 1; });
  return c.length === 1 ? c[0] : null;
}

function colonneLettre_(n) { var s = ''; while (n > 0) { var r = (n - 1) % 26; s = String.fromCharCode(65 + r) + s; n = Math.floor((n - 1) / 26); } return s; }

/** Onglet CAMIONS d'un planning : nom du chauffeur (normalisé) -> immatriculation. */
function habituelsPlanning_(ext) {
  var sh = ext.getSheetByName('CAMIONS'), res = {};
  if (!sh || sh.getLastRow() < 2) return res;
  sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues().forEach(function (l) { if (l[0] && l[1]) res[cle_(l[0])] = plaque_(l[1]); });
  return res;
}

function immatsConnues_(ss) {
  var connues = {};
  var shF = ss.getSheetByName('FLOTTE');
  if (shF) lireTable_(shF).forEach(function (l) { if (l.Camion_ID) connues[plaque_(l.Camion_ID)] = 1; });
  try { echeances_(ss).forEach(function (e) { if (e.domaine === 'Flotte') connues[e.nom] = 1; }); } catch (e) { /* tableau non relié */ }
  return connues;
}

function preparerCamionsManuel() {
  var msg;
  try { msg = preparerCamionsPlannings_(classeur_()); }
  catch (e) { SpreadsheetApp.getUi().alert('Problème : ' + e.message); return; }
  SpreadsheetApp.getUi().alert(msg ? msg.trim() : 'Renseignez d\'abord ID_PLANNING_INTER et ID_PLANNING_CARBURANT dans PARAMETRES.');
}

/**
 * Pour chaque planning (Inter, Carburant) :
 *  1. crée / complète l'onglet CAMIONS (chauffeur -> camion habituel), proposé d'après le camion le plus utilisé ;
 *  2. dans les onglets du mois en cours et des mois suivants, ajoute la colonne CAMION (après CHAUFFEUR) si besoin
 *     et écrit le camion habituel dans chaque case vide d'une ligne qui a un chauffeur (simple valeur, pas de
 *     formule : une formule écrite par script échoue en #ERROR! selon la langue du classeur) ;
 *  3. installe un déclencheur « à la modification » sur le planning : dès qu'un chauffeur est tapé, son camion
 *     habituel est écrit tout de suite (surModifPlanning).
 * Une case où un camion a été tapé à la main n'est jamais modifiée.
 */
function preparerCamionsPlannings_(ss) {
  var debutExec = Date.now(), tropLong = function () { return Date.now() - debutExec > 270000; }, interrompu = false;
  var auj = minuit_(new Date()), courant = auj.getFullYear() * 12 + auj.getMonth() + 1;
  var connues = immatsConnues_(ss), msgs = [];
  console.log('Immatriculations connues : ' + Object.keys(connues).length);
  SOURCES_PLANNING.forEach(function (src) {
    if (tropLong()) { interrompu = true; return; }
    var ext = classeursPlanning_(ss, src[0]).slice(-1)[0];   // planning de l'année en cours (le plus récent)
    if (!ext) return;
    console.log('Planning ' + src[1] + ' ouvert');
    var onglets = ext.getSheets().map(function (sh) { var m = moisOnglet_(sh.getName()); return m ? { sh: sh, mois: m.mois, an: m.an } : null; })
      .filter(Boolean).map(function (o) {
        if (!o.an) o.an = auj.getFullYear();
        o.rang = o.an * 12 + o.mois;
        return o;
      });

    // 1. Onglet CAMIONS, proposé d'après les camions déjà saisis (plus récents d'abord)
    var shC = ext.getSheetByName('CAMIONS');
    if (!shC) {
      shC = ext.insertSheet('CAMIONS');
      shC.getRange(1, 1, 1, 3).setValues([['CHAUFFEUR', 'CAMION HABITUEL', 'REMARQUE']]).setFontWeight('bold');
      shC.setFrozenRows(1);
    }
    var habituels = habituelsPlanning_(ext);
    var recents = {}, vus = {};
    onglets.filter(function (o) { return o.rang >= courant - 3 && o.rang <= courant; }).forEach(function (o) {
      if (o.sh.getLastRow() < 2) return;
      var v = o.sh.getRange(1, 1, o.sh.getLastRow(), o.sh.getLastColumn()).getValues(), st = structurePlanning_(v);
      if (!st) return;
      v.slice(st.entete + 1).forEach(function (l) {
        var ch = cle_(l[st.chauffeur]);
        if (!ch) return;
        vus[ch] = 1;
        var cam = st.camion >= 0 ? plaque_(l[st.camion]) : '';
        if (cam && !connues[cam]) cam = procheConnue_(cam, connues) || '';   // GB042ZC -> GD042ZC
        var dt = l[st.date] instanceof Date ? l[st.date] : dateDepuisTexte_(l[st.date]);
        if (cam && dt) (recents[ch] = recents[ch] || []).push({ dt: dt, cam: cam });
      });
    });
    // Proposition : camion le plus utilisé sur les 10 dernières lignes du chauffeur (suit un changement récent)
    var proposition = function (ch) {
      var l = (recents[ch] || []).sort(function (a, b) { return a.dt - b.dt; }).slice(-10), f = {};
      l.forEach(function (x) { f[x.cam] = (f[x.cam] || 0) + 1; });
      return Object.keys(f).sort(function (a, b) { return f[b] - f[a]; })[0] || '';
    };
    var lignesC = shC.getLastRow() > 1 ? shC.getRange(2, 1, shC.getLastRow() - 1, 3).getValues() : [];
    var dejaListes = lignesC.map(function (l) { return cle_(l[0]); });
    // Chauffeurs déjà listés mais sans camion : on complète la case vide avec la proposition
    var complete = false;
    lignesC.forEach(function (l) {
      if (l[0] && !String(l[1]).trim()) { var pr = proposition(cle_(l[0])); if (pr) { l[1] = pr; l[2] = 'proposé : camion le plus utilisé récemment'; complete = true; } }
    });
    if (complete) shC.getRange(2, 1, lignesC.length, 3).setValues(lignesC);
    var ajouts = Object.keys(vus).filter(function (ch) { return !habituels[ch] && dejaListes.indexOf(ch) < 0; }).sort().map(function (ch) {
      var best = proposition(ch);
      return [ch, best, best ? 'proposé : camion le plus utilisé récemment' : 'à compléter'];
    });
    if (ajouts.length) shC.getRange(shC.getLastRow() + 1, 1, ajouts.length, 3).setValues(ajouts);

    // 2. Colonne CAMION remplie avec le camion habituel (valeurs), mois en cours et suivants (et mois précédent si vide)
    var nbFormules = 0, nbFiges = 0, nbColonnes = 0;
    var hab = habituelsPlanning_(ext);
    onglets.filter(function (o) { return o.rang >= courant - 1; }).forEach(function (o) {
      if (tropLong()) { interrompu = true; return; }
      var sh = o.sh;
      if (sh.getLastRow() < 1) return;
      var v = sh.getRange(1, 1, sh.getLastRow(), sh.getLastColumn()).getValues(), st = structurePlanning_(v);
      if (!st) return;
      if (st.camion < 0) {
        if (o.rang < courant) return;   // on n'ajoute pas de colonne dans un mois terminé
        sh.insertColumnAfter(st.chauffeur + 1);
        sh.getRange(st.entete + 1, st.chauffeur + 2).setValue('CAMION').setFontWeight('bold');
        st.camion = st.chauffeur + 1;
        if (st.date > st.chauffeur) st.date++;
        nbColonnes++;
        v = sh.getRange(1, 1, sh.getLastRow(), sh.getLastColumn()).getValues();
      }
      var n = sh.getLastRow() - st.entete - 1;
      if (n <= 0) return;
      var rng = sh.getRange(st.entete + 2, st.camion + 1, n, 1);
      var formules = rng.getFormulas(), valeurs = rng.getValues();
      // Chaque case : nouvelle valeur, ou null = ne pas toucher
      var actions = valeurs.map(function (x, i) {
        var ligne = v[st.entete + 1 + i] || [], val = x[0] === undefined ? '' : x[0];
        var chauffeur = String(ligne[st.chauffeur] || '').trim(), attendu = chauffeur ? (hab[cle_(chauffeur)] || '') : '';
        if (formules[i][0]) {   // ancienne formule (souvent en #ERROR!) : remplacée par une valeur
          nbFiges++;
          return { x: !/^#/.test(String(val)) && String(val).trim() ? val : attendu };
        }
        if (String(val).trim() !== '' || !attendu) return null;   // saisi à la main, ou pas de chauffeur
        nbFormules++;
        return { x: attendu };
      });
      var i = 0;
      while (i < actions.length) {
        if (!actions[i]) { i++; continue; }
        var j = i;
        while (j < actions.length && actions[j]) j++;
        sh.getRange(st.entete + 2 + i, st.camion + 1, j - i, 1).setValues(actions.slice(i, j).map(function (a) { return [a.x]; }));
        i = j;
      }
      console.log('Planning ' + src[1] + ' : onglet ' + sh.getName() + ' traité');
    });
    // 3. Remplissage instantané à la saisie
    var declencheur = installerDeclencheurPlanning_(ext);
    msgs.push('Planning ' + src[1] + ' : ' + (ajouts.length ? ajouts.length + ' chauffeur(s) ajouté(s) dans l\'onglet CAMIONS, ' : '') +
      (nbColonnes ? nbColonnes + ' colonne(s) CAMION ajoutée(s), ' : '') + nbFormules + ' case(s) CAMION remplie(s)' +
      (nbFiges ? ', ' + nbFiges + ' ancienne(s) formule(s) remplacée(s)' : '') + '. ' + declencheur);
  });
  if (interrompu) msgs.push('Pas tout à fait fini (limite de temps de Google) : relancez « Remplir la colonne CAMION des plannings », il reprendra où il s\'est arrêté.');
  return msgs.length ? '\n\n' + msgs.join('\n') : '';
}

/** Installe (une seule fois) le déclencheur « à la modification » du planning. */
function installerDeclencheurPlanning_(ext) {
  var id = ext.getId();
  var existe = ScriptApp.getProjectTriggers().some(function (t) {
    return t.getHandlerFunction() === 'surModifPlanning' && t.getTriggerSourceId() === id;
  });
  if (existe) return 'Remplissage automatique déjà actif.';
  ScriptApp.newTrigger('surModifPlanning').forSpreadsheet(id).onEdit().create();
  return 'Remplissage automatique activé.';
}

/**
 * Déclencheur : quand un ou plusieurs chauffeurs sont tapés (ou collés) dans un onglet mensuel d'un planning,
 * écrit le camion habituel dans la colonne CAMION si la case est vide, ou si elle contenait le camion habituel
 * de l'ancien chauffeur (changement de chauffeur). Un camion tapé à la main n'est jamais remplacé.
 */
function surModifPlanning(e) {
  try {
    var r = e.range, sh = r.getSheet();
    if (!moisOnglet_(sh.getName())) return;
    var haut = sh.getRange(1, 1, Math.min(6, sh.getLastRow()), sh.getLastColumn()).getValues(), st = structurePlanning_(haut);
    if (!st || st.camion < 0) return;
    var colCh = st.chauffeur + 1;
    if (r.getColumn() > colCh || r.getLastColumn() < colCh) return;   // la modification ne touche pas la colonne CHAUFFEUR
    var premiere = Math.max(r.getRow(), st.entete + 2), derniere = r.getLastRow();
    if (derniere < premiere) return;
    var hab = habituelsPlanning_(e.source);
    var n = derniere - premiere + 1;
    var chauffeurs = sh.getRange(premiere, colCh, n, 1).getValues(), camions = sh.getRange(premiere, st.camion + 1, n, 1).getValues();
    var ancien = n === 1 && e.oldValue !== undefined ? (hab[cle_(e.oldValue)] || '') : null;
    var change = false;
    var sortie = camions.map(function (c, i) {
      var actuel = String(c[0] || '').trim(), nouveau = hab[cle_(chauffeurs[i][0])] || '';
      if (actuel && !/^#/.test(actuel) && !(ancien !== null && actuel === ancien)) return [c[0]];
      if (actuel === nouveau) return [c[0]];
      change = true;
      return [nouveau];
    });
    if (change) sh.getRange(premiere, st.camion + 1, n, 1).setValues(sortie);
  } catch (err) {
    console.error('surModifPlanning : ' + err);
  }
}

/**
 * Camion de chaque ligne de planning : celui de la colonne CAMION (formule ou saisie), sinon le camion habituel du
 * chauffeur (onglet CAMIONS du planning, ou à défaut l'ancien onglet CAMIONS_HABITUELS du tableau de bord).
 * camionSource = 'habituel' si c'est le camion habituel, 'planning' si un autre camion a été tapé (changement).
 */
function attribuerCamions_(ss, lignes) {
  var habituels = {};
  SOURCES_PLANNING.forEach(function (src) {
    try { var ext = classeursPlanning_(ss, src[1] === 'Inter' ? 'ID_PLANNING_INTER' : 'ID_PLANNING_CARBURANT').slice(-1)[0]; if (ext) habituels[src[1]] = habituelsPlanning_(ext); }
    catch (e) { habituels[src[1]] = {}; }
  });
  var sh = ss.getSheetByName('CAMIONS_HABITUELS');
  var anciens = (sh ? lireTable_(sh) : []).filter(function (r) { return r.Chauffeur && r.Camion_Habituel; });
  lignes.forEach(function (l) {
    var ch = cle_(l.chauffeur), h = habituels[l.activite] || {};
    var hab = h[ch] || (Object.keys(h).filter(function (k) { return memePersonne_(k, ch); }).map(function (k) { return h[k]; })[0]) ||
      (anciens.filter(function (r) { return memePersonne_(r.Chauffeur, ch); }).map(function (r) { return plaque_(r.Camion_Habituel); })[0]) || '';
    if (l.camionSaisi) { l.camion = l.camionSaisi; l.camionSource = l.camionSaisi === hab ? 'habituel' : 'planning'; }
    else { l.camion = hab; l.camionSource = hab ? 'habituel' : ''; }
  });
}

/**
 * Contrôles sur les camions des plannings (mois en cours, et mois précédent en début de mois) :
 *  - immatriculation inconnue (ni dans FLOTTE ni dans le tableau des échéances), avec la correction probable ;
 *  - camion utilisé alors que son contrôle technique était expiré.
 */
function alertesCamionsPlannings_(ss, lignes, jour0, depuis) {
  var res = [];
  var connues = immatsConnues_(ss), ct = {};
  try {
    echeances_(ss).forEach(function (e) { if (e.domaine === 'Flotte' && e.date && /CONTROLE TECHNIQUE/.test(cle_(e.document))) ct[e.nom] = e.date; });
  } catch (e) { /* tableau non relié */ }
  var inconnues = {}, roule = {};
  lignes.forEach(function (l) {
    if (!l.camion || l.date < depuis || l.date > jour0) return;
    if (Object.keys(connues).length && !connues[l.camion]) {
      var x = inconnues[l.camion] = inconnues[l.camion] || { n: 0, act: {}, ch: {} };
      x.n++; x.act[l.activite] = 1; x.ch[cle_(l.chauffeur)] = 1;
    }
    if (ct[l.camion] && l.date > ct[l.camion]) {
      var y = roule[l.camion] = roule[l.camion] || { n: 0, ch: {}, der: l.date };
      y.n++; y.ch[cle_(l.chauffeur)] = 1; if (l.date > y.der) y.der = l.date;
    }
  });
  Object.keys(inconnues).forEach(function (p) {
    var x = inconnues[p];
    var proche = procheConnue_(p, connues);
    res.push({ niveau: 'urgent', categorie: 'donnees', domaine: 'Plannings', objet: p, sujet: 'Immatriculation inconnue',
      message: 'Immatriculation inconnue « ' + p + ' » dans le planning ' + Object.keys(x.act).join(' et ') + ' (' + x.n + ' ligne(s), ' +
        Object.keys(x.ch).join(', ') + ')' + (proche ? ' : faute de frappe pour ' + proche + ' ?' : ''),
      cle: 'IMMAT_INCONNUE|' + p });
  });
  Object.keys(roule).forEach(function (p) {
    var y = roule[p];
    res.push({ niveau: 'depasse', categorie: 'ctroule', domaine: 'Flotte', objet: p, sujet: 'Roule avec CT expiré',
      message: p + ' a roulé ' + y.n + ' fois avec le contrôle technique expiré (depuis le ' + Utilities.formatDate(ct[p], FUSEAU, 'dd/MM/yyyy') +
        ', dernière fois le ' + Utilities.formatDate(y.der, FUSEAU, 'dd/MM/yyyy') + ', ' + Object.keys(y.ch).join(', ') + ')',
      cle: 'CT_ROULE|' + p + '|' + Utilities.formatDate(y.der, FUSEAU, 'yyyy-MM-dd') });
  });
  return res;
}

/**
 * Début de la période surveillée dans les plannings : le 1er du mois en cours, ou le 1er du mois précédent
 * pendant les premiers jours du mois (le 2 octobre on regarde encore septembre, plus août).
 */
function debutPeriodePlannings_(jour0, joursMoisPrecedent) {
  return jour0.getDate() <= joursMoisPrecedent
    ? new Date(jour0.getFullYear(), jour0.getMonth() - 1, 1)
    : new Date(jour0.getFullYear(), jour0.getMonth(), 1);
}

/** Contrats manquants (Inter) et livraisons sans prix (Carburant) des 60 derniers jours. */
function alertesPlannings_(lignes, jour0, depuis) {
  var res = [], sansPrix = {};
  lignes.forEach(function (l) {
    if (l.date < depuis || l.date > jour0) return;
    var dateTxt = Utilities.formatDate(l.date, FUSEAU, 'dd/MM/yyyy');
    if (l.activite === 'Inter' && l.contratManquant) {
      res.push({ niveau: 'a_prevoir', categorie: 'contrats', domaine: 'Inter', objet: l.chauffeur, sujet: 'Contrat manquant',
        message: 'Contrat manquant (Inter) : ' + dateTxt + ', ' + l.chauffeur + ', ' + l.lieu + ' — ' + l.contratManquant,
        cle: 'CONTRAT|' + Utilities.formatDate(l.date, FUSEAU, 'yyyy-MM-dd') + '|' + l.chauffeur + '|' + l.contratManquant });
    }
    if (l.activite === 'Carburant' && l.litres > 0 && !l.ca) {
      var k = l.client + ' ' + l.lieu;
      (sansPrix[k] = sansPrix[k] || []).push(dateTxt);
    }
  });
  var sansCamion = {};
  lignes.forEach(function (l) { if (l.date >= depuis && l.date <= jour0 && !l.camion && l.chauffeur) sansCamion[cle_(l.chauffeur)] = 1; });
  if (Object.keys(sansCamion).length) {
    res.push({ niveau: 'a_prevoir', categorie: 'donnees', domaine: 'Plannings', objet: '', sujet: 'Camion habituel manquant',
      message: Object.keys(sansCamion).length + ' chauffeur(s) du planning sans camion (' + Object.keys(sansCamion).sort().join(', ') + ') : à compléter dans l\'onglet CAMIONS du planning',
      cle: 'SANSCAMION|' + Object.keys(sansCamion).sort().join(',') });
  }
  Object.keys(sansPrix).forEach(function (k) {
    res.push({ niveau: 'a_prevoir', categorie: 'donnees', domaine: 'Carburant', objet: k, sujet: 'Prix manquant',
      message: 'Livraison(s) carburant sans prix pour ' + k + ' (' + sansPrix[k].join(', ') + ') : prix à saisir dans l\'onglet TARIFS',
      cle: 'SANSPRIX|' + k + '|' + sansPrix[k].length });
  });
  return res;
}

// ---------------------------------------------------------------------------
// Litrages véhicules : un onglet par camion, des blocs mensuels « Km début / Km fin / Litrage » par semaine
// ---------------------------------------------------------------------------
/**
 * Une ligne par semaine et par véhicule : { immat, semaine, fin, approx, km, litres, conso, valide, raison }.
 * Les semaines incohérentes (km de fin < km de début, plus de 5 000 km, conso hors 10-70 L/100…) sont gardées
 * mais marquées valide = false, pour ne jamais déclencher d'alerte sur une faute de frappe.
 */
function litrages_(ss) {
  if (CACHE_LITRAGES_) return CACHE_LITRAGES_;
  // un fichier par année : ID_LITRAGES (2026), puis ID_LITRAGES_2027, _2028… (lus ensemble)
  var fichiers = classeursPlanning_(ss, 'ID_LITRAGES'), res = [];
  if (!fichiers.length) return (CACHE_LITRAGES_ = res);
  fichiers.forEach(function (ext) {
  ext.getSheets().forEach(function (sh) {
    var immat = plaque_(sh.getName());
    if (!/^[A-Z]{2}\d{3}[A-Z]{2}$/.test(immat) || sh.getLastRow() < 3) return;
    var v = sh.getRange(1, 1, sh.getLastRow(), sh.getLastColumn()).getValues();
    for (var r = 0; r < v.length; r++) {
      for (var c = 0; c < v[r].length; c++) {
        if (cle_(v[r][c]) !== 'KM DEBUT') continue;
        // Mois du bloc : la case au-dessus de « Km début » (une date, ou un texte « 01/03/2026-31/03/2026 »)
        var haut = r > 0 ? v[r - 1][c] : '', mois = null;
        if (haut instanceof Date) mois = new Date(haut.getFullYear(), haut.getMonth(), 1);
        else { var m = String(haut).match(/(\d{1,2})\/(\d{1,2})\/(\d{4})/); if (m) mois = new Date(+m[3], +m[2] - 1, 1); }
        if (!mois) continue;
        var finMois = new Date(mois.getFullYear(), mois.getMonth() + 1, 0);
        for (var i = 1; i <= 6 && r + i < v.length; i++) {
          var l = v[r + i], libelle = c > 0 ? String(l[c - 1] || '').trim() : '';
          if (/TOTAL/.test(cle_(libelle)) || cle_(l[c]) === 'KM DEBUT') break;
          var kmD = nombre_(l[c], null), kmF = nombre_(l[c + 1], null), litres = nombre_(l[c + 2], null);
          if (kmF === null && !litres) continue;   // ligne vide ou sous-total
          // Fin de semaine : « du 12 au 17/01 » ; sinon estimée d'après le rang de la ligne dans le mois
          var fin = null, approx = false, mm = libelle.match(/au\s*(\d{1,2})\s*\/\s*(\d{1,2})/i);
          if (mm) fin = new Date(mois.getFullYear(), +mm[2] - 1, +mm[1]);
          if (!fin || isNaN(fin.getTime())) { fin = new Date(Math.min(finMois.getTime(), new Date(mois.getFullYear(), mois.getMonth(), 7 * i).getTime())); approx = true; }
          var km = kmD !== null && kmF !== null ? kmF - kmD : null;
          var conso = km > 0 && litres > 0 ? litres / km * 100 : null;
          var raison = km === null ? 'km manquant' : km <= 0 ? 'km de fin inférieur au km de début' : km > 5000 ? 'plus de 5 000 km (faute de frappe ?)'
            : !(litres > 0) ? 'litres manquants' : (conso < 10 || conso > 70) ? 'consommation impossible (' + conso.toFixed(0) + ' L/100)' : '';
          res.push({ immat: immat, semaine: libelle || ('semaine ' + i + ' de ' + Utilities.formatDate(mois, FUSEAU, 'MM/yyyy')),
            fin: fin, approx: approx, km: km, litres: litres, conso: raison ? null : conso, valide: !raison, raison: raison });
        }
      }
    }
  });
  });
  res.sort(function (a, b) { return a.immat < b.immat ? -1 : a.immat > b.immat ? 1 : a.fin - b.fin; });
  return (CACHE_LITRAGES_ = res);
}

/**
 * Consommation des nb dernières semaines saisies de chaque camion (regroupées : un plein qui tombe à cheval sur
 * deux semaines fausse une semaine isolée), comparée au seuil et à la moyenne des 8 semaines d'avant.
 */
function alertesConsoHebdo_(semaines, jour0, seuil, haussePct, nb) {
  var parImmat = {}, res = [];
  semaines.forEach(function (s) { if (s.valide) (parImmat[s.immat] = parImmat[s.immat] || []).push(s); });
  var ratio = function (l) { return l.reduce(function (t, x) { return t + x.litres; }, 0) / l.reduce(function (t, x) { return t + x.km; }, 0) * 100; };
  Object.keys(parImmat).forEach(function (immat) {
    var l = parImmat[immat], der = l[l.length - 1];
    if (l.length < nb || (jour0 - der.fin) / 86400000 > 45) return;   // pas de saisie récente : rien à signaler
    var recent = l.slice(l.length - nb), prec = l.slice(Math.max(0, l.length - nb - 8), l.length - nb);
    var conso = ratio(recent), moy = prec.length >= 3 ? ratio(prec) : null;
    var hausse = moy ? (conso - moy) / moy * 100 : null;
    if (conso <= seuil && !(hausse !== null && hausse > haussePct)) return;
    var periode = recent.map(function (x) { return x.semaine; }).join(' + ');
    res.push({ niveau: 'urgent', categorie: 'conso', domaine: 'Carburant', objet: immat, sujet: 'Consommation récente',
      message: immat + ' consomme ' + fr1_(conso) + ' L/100 km sur ' + (nb === 1 ? 'la semaine ' : 'les ' + nb + ' dernières semaines ') + '(' + periode + ')' +
        (moy ? ' contre ' + fr1_(moy) + ' habituellement (' + (hausse >= 0 ? '+' : '') + fr1_(hausse) + ' %)' : '') +
        (conso > seuil ? ', au-dessus du seuil de ' + seuil : ''),
      cle: 'CONSO_SEM|' + immat + '|' + Utilities.formatDate(der.fin, FUSEAU, 'yyyy-MM-dd') });
  });
  return res;
}

/** Deux noms désignent la même personne si les mots du plus court sont tous dans le plus long (ordre et accents ignorés). */
function memePersonne_(a, b) {
  var m = function (s) { return cle_(s).split(/[\s-]+/).filter(String); };
  var x = m(a), y = m(b);
  if (!x.length || !y.length) return false;
  var court = x.length <= y.length ? x : y, long = x.length <= y.length ? y : x;
  return court.every(function (w) { return long.indexOf(w) >= 0; });
}

/** Ajoute à FLOTTE et SALARIES les véhicules et chauffeurs du tableau « Échéances flotte » qui n'y sont pas encore. */
function synchroniserReferentiels_(ss) {
  if (!classeurEcheances_(ss)) return '';
  var shF = ss.getSheetByName('FLOTTE'), shS = ss.getSheetByName('SALARIES');
  var flotte = lireTable_(shF).map(function (l) { return plaque_(l.Camion_ID); });
  var salaries = lireTable_(shS).map(function (l) { return ((l['Prénom'] || '') + ' ' + (l.Nom || '')).trim(); });
  var eF = shF.getRange(1, 1, 1, shF.getLastColumn()).getValues()[0], eS = shS.getRange(1, 1, 1, shS.getLastColumn()).getValues()[0];
  var nbV = 0, nbC = 0, vus = {}, ajoutsF = [], ajoutsS = [];
  echeances_(ss).forEach(function (e) {
    if (vus[e.nom]) return;
    vus[e.nom] = 1;
    var k = cle_(e.categorie);
    if (e.domaine === 'Flotte' && k !== 'TELECHARGEMENT' && flotte.indexOf(e.nom) < 0) {
      var lv = { Camion_ID: e.nom, Type: e.categorie, Actif: 'O', Statut: 'Disponible' };
      ajoutsF.push(eF.map(function (h) { return lv[h] || ''; }));
      flotte.push(e.nom); nbV++;
    } else if (k === 'CHAUFFEUR' && !salaries.some(function (n) { return memePersonne_(n, e.nom); })) {
      var ls = { Nom: e.nom, Poste: 'Chauffeur', Actif: 'O' };
      ajoutsS.push(eS.map(function (h) { return ls[h] || ''; }));
      salaries.push(e.nom); nbC++;
    }
  });
  // Une seule écriture par onglet (bien plus rapide que des ajouts ligne par ligne)
  if (ajoutsF.length) shF.getRange(shF.getLastRow() + 1, 1, ajoutsF.length, eF.length).setValues(ajoutsF);
  if (ajoutsS.length) shS.getRange(shS.getLastRow() + 1, 1, ajoutsS.length, eS.length).setValues(ajoutsS);
  return '\n\nTableau « Échéances flotte » relié : ' + nbV + ' véhicule(s) et ' + nbC + ' chauffeur(s) ajouté(s) dans FLOTTE et SALARIES.';
}

/** L/100 km par camion : litres des pleins après le premier ÷ km parcourus entre premier et dernier plein. */
function consommations_(pleins, jour0, nbJours) {
  var depuis = new Date(jour0.getTime() - nbJours * 86400000);
  var parCamion = {};
  pleins.forEach(function (l) {
    var dt = l.Date instanceof Date ? l.Date : dateDepuisTexte_(l.Date);
    var km = nombre_(l.KM_Compteur, null), litres = nombre_(l.Litres, null);
    if (!dt || dt < depuis || km === null || litres === null || !l.Camion_ID) return;
    (parCamion[l.Camion_ID] = parCamion[l.Camion_ID] || []).push({ km: km, litres: litres });
  });
  var res = {};
  Object.keys(parCamion).forEach(function (id) {
    var p = parCamion[id].sort(function (a, b) { return a.km - b.km; });
    if (p.length < 2) return;
    var distance = p[p.length - 1].km - p[0].km;
    var litres = p.slice(1).reduce(function (s, x) { return s + x.litres; }, 0);
    if (distance > 0) res[id] = litres / distance * 100;
  });
  return res;
}

function verifierAlertesManuel() { verifierAlertes(true); }

/**
 * Envoie un mail si de nouvelles alertes sont apparues (ou chaque lundi un récapitulatif complet).
 * Les alertes déjà envoyées sont mémorisées dans JOURNAL_ALERTES pour ne pas répéter le même mail.
 */
function verifierAlertes(forcer) {
  var ss = classeur_();
  var p = lireParametres_(ss);
  var destinataires = String(p.EMAIL_ALERTES || '').trim();
  var alertes = calculerAlertes_(ss, new Date());
  var shJ = ss.getSheetByName('JOURNAL_ALERTES');
  var dejaEnvoyees = {};
  lireTable_(shJ).forEach(function (l) { dejaEnvoyees[l['Clé'] + '|' + l.Niveau] = true; });
  var nouvelles = alertes.filter(function (a) { return !dejaEnvoyees[a.cle + '|' + a.niveau]; });
  var lundi = new Date().getDay() === 1 && String(p.RECAP_HEBDO || 'OUI').toUpperCase() === 'OUI';

  if (!destinataires) {
    console.warn('EMAIL_ALERTES vide dans PARAMETRES : aucun mail envoyé.');
    if (forcer) SpreadsheetApp.getUi().alert('Renseignez EMAIL_ALERTES dans l\'onglet PARAMETRES.');
    return;
  }
  if (!alertes.length || (!nouvelles.length && !lundi && !forcer)) {
    if (forcer) SpreadsheetApp.getUi().alert('Aucune alerte à signaler aujourd\'hui.');
    return;
  }
  var nbGraves = alertes.filter(function (a) { return a.niveau !== 'a_prevoir'; }).length;
  var sujet = '[Tableau de bord] ' + (nouvelles.length ? nouvelles.length + ' nouvelle(s) alerte(s)' : 'Récapitulatif')
    + ' — ' + nbGraves + ' urgente(s) ou dépassée(s)';
  MailApp.sendEmail({ to: destinataires, subject: sujet, htmlBody: mailHtml_(alertes, nouvelles), name: 'Tableau de bord Gleyzes / LPB' });

  var maintenant = new Date();
  var lignes = nouvelles.map(function (a) { return [maintenant, a.cle, a.niveau, a.message]; });
  if (lignes.length) shJ.getRange(shJ.getLastRow() + 1, 1, lignes.length, 4).setValues(lignes);
  if (forcer) SpreadsheetApp.getUi().alert('Mail envoyé à ' + destinataires + ' (' + alertes.length + ' alerte(s)).');
}

function mailHtml_(alertes, nouvelles) {
  var estNouvelle = {};
  nouvelles.forEach(function (a) { estNouvelle[a.cle + '|' + a.niveau] = true; });
  var styles = {
    depasse: ['#d03b3b', '⛔ Dépassé'], urgent: ['#ec835a', '⚠️ Urgent'], a_prevoir: ['#b07d00', '🕒 À prévoir']
  };
  var lignes = alertes.map(function (a) {
    var s = styles[a.niveau];
    return '<tr><td style="padding:6px 10px;color:' + s[0] + ';font-weight:600;white-space:nowrap">' + s[1] + '</td>'
      + '<td style="padding:6px 10px;color:#52514e">' + echapper_(a.domaine) + '</td>'
      + '<td style="padding:6px 10px">' + echapper_(a.message)
      + (estNouvelle[a.cle + '|' + a.niveau] ? ' <b style="color:#2a78d6">NOUVEAU</b>' : '') + '</td></tr>';
  }).join('');
  var url = '';
  try { url = ScriptApp.getService().getUrl() || ''; } catch (e) { /* pas encore déployé */ }
  return '<div style="font-family:Arial,sans-serif;font-size:14px;color:#0b0b0b">'
    + '<p>Bonjour,</p><p>Voici les points à surveiller au ' + Utilities.formatDate(new Date(), FUSEAU, 'dd/MM/yyyy') + ' :</p>'
    + '<table style="border-collapse:collapse;border:1px solid #e1e0d9">' + lignes + '</table>'
    + (url ? '<p><a href="' + url + '">Ouvrir le tableau de bord</a></p>' : '')
    + '<p style="color:#8a8983;font-size:12px">Mail automatique. Seuils et destinataires : onglet PARAMETRES du Google Sheet.</p></div>';
}

// ---------------------------------------------------------------------------
// Import des finances (CSV produit par exporter_finances_csv.py)
// ---------------------------------------------------------------------------
function importerFinancesManuel() {
  var msg = importerFinances(true);
  SpreadsheetApp.getUi().alert(msg);
}

/**
 * Lit le fichier FINANCES_EXPORT.csv le plus récent dans Google Drive.
 * Les mois présents dans le fichier remplacent les mêmes mois dans FINANCES ; les autres mois sont conservés.
 * Sans « forcer », un fichier déjà importé (même date de modification) est ignoré.
 */
function importerFinances(forcer) {
  var ss = classeur_();
  var p = lireParametres_(ss);
  var nomFichier = String(p.NOM_FICHIER_FINANCES || 'FINANCES_EXPORT.csv');
  var it = DriveApp.getFilesByName(nomFichier), fichier = null;
  while (it.hasNext()) {
    var f = it.next();
    if (!f.isTrashed() && (!fichier || f.getLastUpdated() > fichier.getLastUpdated())) fichier = f;
  }
  if (!fichier) return 'Fichier « ' + nomFichier + ' » introuvable dans Google Drive.';
  var props = PropertiesService.getScriptProperties();
  var marque = String(fichier.getLastUpdated().getTime());
  if (!forcer && props.getProperty('DERNIER_IMPORT') === marque) return 'Déjà importé, rien de nouveau.';

  var texte = fichier.getBlob().getDataAsString('UTF-8').replace(/^﻿/, '');
  var resultat = fusionnerFinances_(ss, Utilities.parseCsv(texte, ';'));
  props.setProperty('DERNIER_IMPORT', marque);
  props.setProperty('DERNIER_IMPORT_TEXTE', Utilities.formatDate(fichier.getLastUpdated(), FUSEAU, 'dd/MM/yyyy HH:mm'));
  return resultat;
}

function fusionnerFinances_(ss, lignesCsv) {
  if (!lignesCsv.length) return 'Fichier vide.';
  var entetes = lignesCsv[0].map(function (h) { return String(h).trim(); });
  var attendues = FEUILLES.FINANCES;
  var manquantes = attendues.filter(function (h) { return entetes.indexOf(h) < 0; });
  if (manquantes.length) throw new Error('Colonnes manquantes dans le CSV : ' + manquantes.join(', '));

  var nouvelles = lignesCsv.slice(1).filter(function (l) { return l.join('').trim() !== ''; }).map(function (l) {
    return attendues.map(function (h) {
      var v = String(l[entetes.indexOf(h)] || '').trim();
      if (h === 'Mois' || h === 'Camion_ID' || h === 'Société') return v;
      return v === '' ? '' : nombre_(v, '');  // vide = donnée manquante, jamais 0
    });
  });
  var moisImportes = {};
  nouvelles.forEach(function (l) { moisImportes[l[0]] = true; });

  var sh = ss.getSheetByName('FINANCES');
  var conservees = lireTable_(sh).filter(function (l) { return !moisImportes[moisTexte_(l.Mois)]; })
    .map(function (l) { return attendues.map(function (h) { return h === 'Mois' ? moisTexte_(l.Mois) : l[h]; }); });
  var toutes = conservees.concat(nouvelles).sort(function (a, b) {
    return a[0] < b[0] ? -1 : a[0] > b[0] ? 1 : (a[1] < b[1] ? -1 : a[1] > b[1] ? 1 : 0);
  });
  if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, sh.getLastColumn()).clearContent();
  sh.getRange(1, 1, 1, attendues.length).setValues([attendues]);
  if (toutes.length) {
    sh.getRange(2, 1, toutes.length, 1).setNumberFormat('@');  // garde « 2026-08 » en texte
    sh.getRange(2, 1, toutes.length, attendues.length).setValues(toutes);
  }
  return nouvelles.length + ' ligne(s) importée(s) pour ' + Object.keys(moisImportes).sort().join(', ') + '.';
}

// ---------------------------------------------------------------------------
// Utilitaires
// ---------------------------------------------------------------------------
function lireTable_(sh) {
  if (!sh || sh.getLastRow() < 2) return [];
  var valeurs = sh.getRange(1, 1, sh.getLastRow(), sh.getLastColumn()).getValues();
  var entetes = valeurs[0].map(function (h) { return String(h).trim(); });
  return valeurs.slice(1).filter(function (l) { return l.join('') !== ''; }).map(function (l) {
    var o = {};
    entetes.forEach(function (h, i) { if (h) o[h] = l[i]; });
    return o;
  });
}

var CACHE_PARAMS_ = null;
function lireParametres_(ss) {
  if (CACHE_PARAMS_) return CACHE_PARAMS_;
  var sh = (ss || classeur_()).getSheetByName('PARAMETRES');
  var p = {};
  lireTable_(sh).forEach(function (l) { p[String(l['Paramètre']).trim()] = l.Valeur; });
  return (CACHE_PARAMS_ = p);
}

function majParametre_(nom, valeur, description) {
  var sh = classeur_().getSheetByName('PARAMETRES');
  var v = sh.getRange(1, 1, sh.getLastRow(), 2).getValues();
  for (var i = 1; i < v.length; i++) {
    if (v[i][0] === nom) { sh.getRange(i + 1, 2).setValue(valeur); CACHE_PARAMS_ = null; return; }
  }
  if (description !== undefined) { sh.appendRow([nom, valeur, description]); CACHE_PARAMS_ = null; }
}

function estActif_(l) {
  var a = String(l.Actif === undefined ? '' : l.Actif).trim().toUpperCase();
  return a === '' || a === 'O' || a === 'OUI' || a === 'TRUE' || a === 'VRAI';
}

function serialiser_(o) {
  var r = {};
  Object.keys(o).forEach(function (k) {
    var v = o[k];
    r[k] = v instanceof Date ? Utilities.formatDate(v, FUSEAU, 'yyyy-MM-dd') : v;
  });
  return r;
}

/** Accepte un nombre, « 1 234,56 », « 1234.56 € »… Renvoie defaut si illisible. */
function nombre_(v, defaut) {
  if (typeof v === 'number') return isNaN(v) ? defaut : v;
  if (v === null || v === undefined) return defaut;
  var s = String(v).replace(/[\s €%]/g, '');
  if (s === '') return defaut;
  if (s.indexOf(',') >= 0 && s.indexOf('.') >= 0) s = s.replace(/\./g, '');
  s = s.replace(',', '.');
  var n = Number(s);
  return isNaN(n) ? defaut : n;
}

/** Accepte une Date, « 2026-10-01 » ou « 01/10/2026 ». */
function dateDepuisTexte_(v) {
  if (v instanceof Date) return isNaN(v.getTime()) ? null : v;
  var s = String(v || '').trim(), m;
  if ((m = s.match(/^(\d{4})-(\d{2})-(\d{2})/))) return new Date(+m[1], +m[2] - 1, +m[3]);
  if ((m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/))) return new Date(+m[3], +m[2] - 1, +m[1]);
  return null;
}

/** Ramène un mois (Date ou texte) au format AAAA-MM. */
function moisTexte_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, FUSEAU, 'yyyy-MM');
  var s = String(v || '').trim(), m;
  if ((m = s.match(/^(\d{4})-(\d{1,2})/))) return m[1] + '-' + ('0' + m[2]).slice(-2);
  if ((m = s.match(/^(\d{1,2})\/(\d{4})$/))) return m[2] + '-' + ('0' + m[1]).slice(-2);
  return s;
}

function minuit_(d) { return new Date(d.getFullYear(), d.getMonth(), d.getDate()); }

function fr1_(n) { return n.toFixed(1).replace('.', ','); }

function euros_(n) {
  return n.toFixed(0).replace(/\B(?=(\d{3})+(?!\d))/g, ' ') + ' €';
}

function echapper_(s) {
  return String(s).replace(/[&<>"]/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]; });
}


// ---------------------------------------------------------------------------------------------------------------
// Indexation gasoil (onglet Activité) : valeurs saisies chaque mois, rangées dans l'onglet INDEXATION
//   ITM_COURS / ITM_TAUX : donnés par Intermarché (indexation = km des tournées × cours × taux)
//   TD_BRIGNOLES : % d'indexation TD pour Brignoles (carburant)
//   SCAPED : % d'indexation SCAPED (carburant)
//   CNR : indice CNR gazole du mois (sert au mois suivant : % = (indice / 154,44 − 1) × 22 %)
var TYPES_INDEXATION = ['ITM_COURS', 'ITM_TAUX', 'TD_BRIGNOLES', 'SCAPED', 'CNR'];

/** { 'AAAA-MM': { ITM_COURS: n, ... } } */
function indexationGasoil_(ss) {
  var sh = ss.getSheetByName('INDEXATION'), res = {};
  if (!sh || sh.getLastRow() < 2) return res;
  sh.getRange(2, 1, sh.getLastRow() - 1, 3).getValues().forEach(function (l) {
    var m = moisTexte_(l[0]), t = String(l[1] || '').trim().toUpperCase(), v = nombre_(l[2], null);
    if (!/^\d{4}-\d{2}$/.test(m) || TYPES_INDEXATION.indexOf(t) < 0 || v === null) return;
    (res[m] = res[m] || {})[t] = v;
  });
  return res;
}

/** Depuis le site : liste de { mois: 'AAAA-MM', type, valeur } ; valeur vide = effacée. */
function enregistrerIndexation(liste) {
  invaliderCache_();   // les données gardées en mémoire ne sont plus à jour
  if (!Array.isArray(liste)) throw new Error('Données invalides');
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    var ss = classeur_(), sh = ss.getSheetByName('INDEXATION');
    if (!sh) {
      sh = ss.insertSheet('INDEXATION'); sh.setFrozenRows(1);
      sh.getRange(1, 1, 1, FEUILLES.INDEXATION.length).setValues([FEUILLES.INDEXATION]).setFontWeight('bold');
    }
    var vals = sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, 4).getValues() : [];
    liste.forEach(function (x) {
      var m = String(x.mois || ''), t = String(x.type || '').trim().toUpperCase();
      if (!/^\d{4}-\d{2}$/.test(m)) throw new Error('Mois invalide : ' + m);
      if (TYPES_INDEXATION.indexOf(t) < 0) throw new Error('Type inconnu : ' + x.type);
      var brut = String(x.valeur === undefined || x.valeur === null ? '' : x.valeur).trim(), v = brut === '' ? null : nombre_(brut, NaN);
      if (v !== null && !isFinite(v)) throw new Error(t + ' : nombre attendu (« ' + brut + ' »)');
      vals = vals.filter(function (l) { return !(moisTexte_(l[0]) === m && String(l[1]).trim().toUpperCase() === t); });
      if (v !== null) vals.push(["'" + m, t, v, new Date()]);
    });
    vals.sort(function (a, b) { var x = moisTexte_(a[0]) + a[1], y = moisTexte_(b[0]) + b[1]; return x < y ? -1 : x > y ? 1 : 0; });
    if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, 4).clearContent();
    if (vals.length) sh.getRange(2, 1, vals.length, 4).setValues(vals);
    return indexationGasoil_(ss);
  } finally { lock.releaseLock(); }
}


/** À lancer depuis l'éditeur Apps Script si le site est lent : le journal affiche le temps de chaque étape du chargement. */
function diagnosticChargement() {
  var d = calculerDonnees_();
  console.log('Terminé. Détail : ' + d.chronos.join(' · '));
}


// ---------------------------------------------------------------------------------------------------------------
// PAIE (onglet Paie du site) : fichier « PAIE <SOCIÉTÉ> » (ID_PAIE_GLEYZES / ID_PAIE_LPB), un onglet par mois
// (titres en ligne 4-5 : NOM, PRENOM… Frais > Repas Midi…, données dessous), plus deux onglets créés par le site :
// « PARAMETRES PAIE » (taux communs) et « SALARIES PAIE » (taux de chaque salarié) pour la simulation brut / net.
// ---------------------------------------------------------------------------------------------------------------
var CHAMPS_PAIE = [   // [champ, test sur le titre de colonne (sans accents, majuscules), durée ?]
  ['nom', /^NOM$/], ['prenom', /^PRENOM/], ['dfs', /^DFS/], ['mutuelle', /^MUTUELLE/], ['caisseCP', /^CAISSE CP/],
  ['horaire', /^HORAIRE CONTRAT/, true], ['netGarantir', /^NET A GARANTIR/], ['service', /^TEMPS DE SERVICE TOTAL/, true],
  ['nuit', /^HEURES DE NUIT/, true], ['repasMidi', /^REPAS MIDI/], ['repasSoir', /^REPAS SOIR/], ['cc', /^CASSE/],
  ['repasUnique', /^REPAS UNIQUE/], ['decouche', /DECOUCHE/], ['avance', /^AVANCE/], ['acompte', /^ACOMPTE/],
  ['absCP', /^CP$/], ['absRC', /^RC$/], ['maladie', /^MALADIE/], ['at', /^AT$/], ['absNR', /^ABS/], ['absAutres', /^AUTRES/],
  ['rcAcquis', /^RC ACQUIS/], ['soldeRC', /^SOLDE RC/], ['commentaires', /^COMMENTAIRE/]
];
var PAIE_PARAMS_ = 'PARAMETRES PAIE', PAIE_SALARIES_ = 'SALARIES PAIE';
var COLS_SALARIES_PAIE = [['nom', 'NOM'], ['prenom', 'PRENOM'], ['emploi', 'EMPLOI'], ['tauxHoraire', 'TAUX HORAIRE'], ['tauxNuit', 'TAUX BASE NUIT'],
  ['anciennete', 'TAUX ANCIENNETE'], ['coefAssiette', 'COEF ASSIETTE / BRUT'], ['cumulHS', 'CUMUL HS NETTES EXONEREES'], ['cumulMois', 'CUMUL A FIN DE (AAAA-MM)'],
  ['pas', 'TAUX PAS'], ['calibrage', 'CALIBRAGE REDUCTION GENERALE']];

function classeurPaie_(ss, soc) {
  var nom = soc === 'LPB' ? 'ID_PAIE_LPB' : 'ID_PAIE_GLEYZES';
  if (lireParametres_(ss)[nom] === undefined) { try { majParametre_(nom, '', 'Lien du Google Sheet « PAIE ' + (soc === 'LPB' ? 'LPB' : 'GLEYZES') + ' » (un onglet par mois)'); } catch (e) {} }
  var c = classeurParam_(ss, nom);
  if (!c) throw new Error('Collez le lien du Google Sheet de paie ' + (soc === 'LPB' ? 'LPB' : 'GLEYZES') + ' dans PARAMETRES (ligne ' + nom + ')');
  return c;
}

/** Mois d'un onglet de paie (« OCTOBRE 2026 », « mai 2026 », « du 01 au 24 septembre ») : 'AAAA-MM' ou ''. */
function moisOngletPaie_(nom, anDefaut) {
  var n = cle_(nom), m = MOIS_MAJ.filter(function (x) { return n.indexOf(x) >= 0; })[0];
  if (!m) return '';
  var a = (n.match(/(20\d\d)/) || [])[1] || anDefaut;
  return a ? a + '-' + ('0' + (MOIS_MAJ.indexOf(m) + 1)).slice(-2) : '';
}

/** Structure d'un onglet mensuel : ligne des titres, première ligne de données, colonne de chaque champ. */
function structurePaie_(sh) {
  var lr = Math.max(1, Math.min(sh.getLastRow(), 12)), lc = Math.max(1, sh.getLastColumn());
  var v = sh.getRange(1, 1, lr, lc).getValues(), rT = -1;
  for (var r = 0; r < v.length && rT < 0; r++) if (cle_(v[r][0]) === 'NOM') rT = r;
  if (rT < 0) return null;
  var col = {}, sous = v[rT + 1] || [];
  for (var c = 0; c < lc; c++) {
    var top = cle_(v[rT][c]);
    var lib = cle_(sous[c]) || top;
    if (!lib) continue;
    CHAMPS_PAIE.forEach(function (ch) { if (col[ch[0]] === undefined && ch[1].test(lib)) col[ch[0]] = c; });
  }
  return { rTitre: rT + 1, rDebut: rT + 3, col: col, nbCol: lc };
}

function dureeEnHeures_(affiche, brut) {
  if (typeof brut === 'number') return brut * 24;
  var m = String(affiche || brut || '').trim().match(/^(\d{1,4}):(\d{2})/);
  return m ? +m[1] + (+m[2]) / 60 : null;
}

/** Depuis le site : tout le fichier de paie d'une société. */
function lirePaie(soc) {
  var ss = classeur_(), fic = classeurPaie_(ss, soc), onglets = [];
  var annees = fic.getSheets().map(function (sh) { return (cle_(sh.getName()).match(/(20\d\d)/) || [])[1]; }).filter(String);
  var anDefaut = annees.sort()[annees.length - 1] || String(new Date().getFullYear());
  fic.getSheets().forEach(function (sh) {
    var mois = moisOngletPaie_(sh.getName(), anDefaut);
    if (!mois) return;
    var st = structurePaie_(sh); if (!st) return;
    var n = sh.getLastRow() - st.rDebut + 1, lignes = [];
    if (n > 0) {
      var rg = sh.getRange(st.rDebut, 1, n, st.nbCol), v = rg.getValues(), d = rg.getDisplayValues();
      v.forEach(function (l, i) {
        var c0 = st.col.nom; if (c0 === undefined || !String(l[c0]).trim()) return;
        var o = { ligne: st.rDebut + i };
        CHAMPS_PAIE.forEach(function (ch) {
          var c = st.col[ch[0]]; if (c === undefined) return;
          o[ch[0]] = ch[2] ? dureeEnHeures_(d[i][c], l[c]) : (l[c] instanceof Date ? d[i][c] : l[c]);
        });
        lignes.push(o);
      });
    }
    onglets.push({ nom: sh.getName(), mois: mois, lignes: lignes, colonnes: Object.keys(st.col) });
  });
  onglets.sort(function (a, b) { return a.mois < b.mois ? -1 : a.mois > b.mois ? 1 : 0; });
  // taux communs : ceux de la société, sinon ceux de l'autre société (mêmes taux légaux et conventionnels)
  var params = lireParamsPaie_(fic), paramsDe = soc;
  if (!params) { try { params = lireParamsPaie_(classeurPaie_(ss, soc === 'LPB' ? 'Gleyzes' : 'LPB')); paramsDe = soc === 'LPB' ? 'Gleyzes' : 'LPB'; } catch (e) { params = null; } }
  return { societe: soc, url: fic.getUrl(), onglets: onglets, params: params, paramsDe: params ? paramsDe : '', salaries: lireSalariesPaie_(fic) };
}

function lireParamsPaie_(fic) {
  var sh = fic.getSheetByName(PAIE_PARAMS_); if (!sh || sh.getLastRow() < 2) return null;
  var p = {};
  sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues().forEach(function (l) { var k = String(l[0]).trim(); if (k) p[k] = nombre_(l[1], null); });
  return p;
}
function lireSalariesPaie_(fic) {
  var sh = fic.getSheetByName(PAIE_SALARIES_); if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, COLS_SALARIES_PAIE.length).getValues().filter(function (l) { return String(l[0]).trim(); }).map(function (l) {
    var o = {}; COLS_SALARIES_PAIE.forEach(function (c, i) { o[c[0]] = /^(nom|prenom|emploi|cumulMois)$/.test(c[0]) ? (l[i] instanceof Date ? Utilities.formatDate(l[i], FUSEAU, 'yyyy-MM') : String(l[i]).trim()) : nombre_(l[i], null); });
    return o;
  });
}

/** Depuis le site (import du fichier SIMULATION PAIE) : taux communs et taux de chaque salarié. */
function enregistrerParamsPaie(soc, params, salaries) {
  invaliderCache_();   // les données gardées en mémoire ne sont plus à jour
  var fic = classeurPaie_(classeur_(), soc);
  if (params && typeof params === 'object') {
    var sh = fic.getSheetByName(PAIE_PARAMS_) || fic.insertSheet(PAIE_PARAMS_);
    sh.clear();
    var lignes = [['CLE', 'VALEUR', 'LIBELLE']].concat(Object.keys(params).map(function (k) { return [k, params[k] === null ? '' : params[k], '']; }));
    sh.getRange(1, 1, lignes.length, 3).setValues(lignes); sh.getRange(1, 1, 1, 3).setFontWeight('bold'); sh.setFrozenRows(1);
  }
  if (Array.isArray(salaries)) {
    var s2 = fic.getSheetByName(PAIE_SALARIES_) || fic.insertSheet(PAIE_SALARIES_);
    var anciens = lireSalariesPaie_(fic), parNom = {};
    anciens.concat(salaries).forEach(function (x) { if (x && x.nom) parNom[nomSansDoubles_(x.nom)] = x; });
    var l2 = [COLS_SALARIES_PAIE.map(function (c) { return c[1]; })].concat(Object.keys(parNom).map(function (k) {
      return COLS_SALARIES_PAIE.map(function (c) { var v = parNom[k][c[0]]; return v === undefined || v === null ? '' : (c[0] === 'cumulMois' ? "'" + v : v); });
    }));
    s2.clear(); s2.getRange(1, 1, l2.length, COLS_SALARIES_PAIE.length).setValues(l2);
    s2.getRange(1, 1, 1, COLS_SALARIES_PAIE.length).setFontWeight('bold'); s2.setFrozenRows(1);
  }
  return lirePaie(soc);
}
function nomSansDoubles_(s) { return cle_(s).replace(/[^A-Z]/g, '').replace(/(.)\1+/g, '$1'); }

/** Depuis le site : enregistre le récap du mois (une ligne par salarié) dans l'onglet du mois, créé au besoin. */
function enregistrerPaie(soc, onglet, mois, lignes) {
  invaliderCache_();   // les données gardées en mémoire ne sont plus à jour
  if (!Array.isArray(lignes) || !lignes.length) throw new Error('Rien à enregistrer');
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    var fic = classeurPaie_(classeur_(), soc), sh = onglet ? fic.getSheetByName(onglet) : null;
    if (!sh) {
      if (!/^\d{4}-\d{2}$/.test(String(mois || ''))) throw new Error('Mois invalide');
      var nomOnglet = MOIS_MAJ[+mois.slice(5, 7) - 1] + ' ' + mois.slice(0, 4);
      sh = fic.getSheetByName(nomOnglet);
      if (!sh) {   // copie du dernier mois : mêmes salariés et mêmes colonnes fixes, saisies du mois effacées
        var modeles = fic.getSheets().filter(function (x) { return moisOngletPaie_(x.getName(), mois.slice(0, 4)) && structurePaie_(x); })
          .sort(function (a, b) { return moisOngletPaie_(a.getName(), mois.slice(0, 4)) < moisOngletPaie_(b.getName(), mois.slice(0, 4)) ? -1 : 1; });
        var mod = modeles[modeles.length - 1];
        if (!mod) throw new Error('Aucun onglet mensuel dans le fichier de paie pour servir de modèle');
        sh = mod.copyTo(fic).setName(nomOnglet);
        fic.setActiveSheet(sh); fic.moveActiveSheet(fic.getSheets().indexOf(mod) + 2);
        var stM = structurePaie_(sh), nM = sh.getLastRow() - stM.rDebut + 1;
        if (nM > 0) CHAMPS_PAIE.forEach(function (ch) {
          if (/^(nom|prenom|dfs|mutuelle|caisseCP|horaire|netGarantir)$/.test(ch[0]) || stM.col[ch[0]] === undefined) return;
          sh.getRange(stM.rDebut, stM.col[ch[0]] + 1, nM, 1).clearContent();
        });
      }
    }
    var st = structurePaie_(sh);
    if (!st || st.col.nom === undefined) throw new Error('Onglet « ' + sh.getName() + ' » : titres (NOM, PRENOM…) introuvables');
    var nbL = Math.max(0, sh.getLastRow() - st.rDebut + 1);
    var noms = nbL ? sh.getRange(st.rDebut, st.col.nom + 1, nbL, 1).getValues().map(function (l) { return nomSansDoubles_(l[0]); }) : [];
    var derniere = st.rDebut - 1; noms.forEach(function (n, i) { if (n) derniere = st.rDebut + i; });
    var fI = st.col.service !== undefined && st.col.nuit !== undefined ? (sh.getRange(st.rDebut, 1, 1, st.nbCol).getFormulas()[0] || []) : [];
    lignes.forEach(function (l) {
      if (!l || !String(l.nom || '').trim()) return;
      var i = noms.indexOf(nomSansDoubles_(l.nom)), r;
      if (i >= 0) r = st.rDebut + i;
      else {   // nouveau salarié : ligne ajoutée sous le dernier, même mise en forme
        r = derniere + 1; sh.insertRowAfter(derniere);
        if (derniere >= st.rDebut) sh.getRange(derniere, 1, 1, st.nbCol).copyTo(sh.getRange(r, 1, 1, st.nbCol), SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
        fI.forEach(function (f, c) { if (f) sh.getRange(r, c + 1).setFormulaR1C1(sh.getRange(st.rDebut, c + 1).getFormulaR1C1()); });
        derniere = r; noms.splice(r - st.rDebut, 0, nomSansDoubles_(l.nom));
      }
      CHAMPS_PAIE.forEach(function (ch) {
        var c = st.col[ch[0]]; if (c === undefined || !(ch[0] in l)) return;
        var v = l[ch[0]], cel = sh.getRange(r, c + 1);
        // une case laissée vide sur le site ne vide pas le fichier (on corrige dans le Google Sheet pour effacer)
        if (v === '' || v === null || v === undefined || (typeof v === 'number' && isNaN(v))) return;
        if (ch[2]) {
          var h = v === '' || v === null || v === undefined ? null : Number(v);
          if (h === null || isNaN(h)) cel.clearContent(); else cel.setNumberFormat('[h]:mm').setValue(h / 24);
        } else if (v === null || v === undefined || v === '' || v === 0 && /^(repas|cc|decouche|avance|acompte)/.test(ch[0])) cel.clearContent();
        else cel.setValue(typeof v === 'string' ? v.replace(/^[=+\-@]/, "'$&") : v);
      });
    });
    SpreadsheetApp.flush();
    return lirePaie(soc);
  } finally { lock.releaseLock(); }
}

/** Depuis le site : après validation d'un mois, reporte le cumul des HS nettes exonérées d'un salarié. */
function reporterCumulPaie(soc, nom, cumul, mois) {
  var fic = classeurPaie_(classeur_(), soc), sal = lireSalariesPaie_(fic);
  var x = sal.filter(function (s) { return nomSansDoubles_(s.nom) === nomSansDoubles_(nom); })[0];
  if (!x) throw new Error(nom + ' : absent de l\'onglet ' + PAIE_SALARIES_);
  x.cumulHS = Number(cumul); x.cumulMois = mois;
  return enregistrerParamsPaie(soc, null, [x]);
}

/** À lancer depuis l'éditeur si une facture SCAPED / TD n'a pas les lieux : le journal montre, onglet par onglet, les titres de colonnes du planning Carburant. */
function diagnosticPlanningCarburant() {
  classeursPlanning_(classeur_(), 'ID_PLANNING_CARBURANT').forEach(function (ext) {
    ext.getSheets().forEach(function (sh) {
      if (sh.getLastRow() < 2) return;
      var v = sh.getRange(1, 1, Math.min(6, sh.getLastRow()), sh.getLastColumn()).getValues();
      for (var i = 0; i < v.length; i++) {
        var h = v[i].map(cle_);
        if (h.some(function (x) { return x.indexOf('CHAUFFEUR') === 0; })) { console.log(ext.getName() + ' > ' + sh.getName() + ' (ligne ' + (i + 1) + ') : ' + h.map(function (x, k) { return colonneLettre_(k + 1) + '=' + x; }).filter(function (x) { return !/=$/.test(x); }).join(' | ')); break; }
      }
    });
  });
  var l = plannings_(classeur_()).filter(function (x) { return x.activite === 'Carburant' && /SCAPED/.test(cle_(x.client)); }).slice(-5);
  console.log('5 dernières livraisons SCAPED lues : ' + l.map(function (x) { return Utilities.formatDate(x.date, FUSEAU, 'dd/MM') + ' lieu « ' + x.lieu + ' » prix ' + x.prix; }).join(' · '));
}
