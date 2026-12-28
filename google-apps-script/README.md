# Tableau de bord en ligne — Gleyzes / LPB

Site privé pour suivre la santé de l'entreprise en temps réel, construit sur un Google Sheet.

| Onglet du site | Ce qu'il montre | D'où viennent les données |
|---|---|---|
| **Accueil** | CA, marge, livraisons, retards, véhicules indisponibles, factures en attente, heures chauffeurs, puis le bloc **🔴 ATTENTION** (documents qui expirent, clients à relancer, marge d'une activité en baisse…) | tout ce qui suit |
| **Finances** | CA, charges par poste, résultat, marge et coût au km, par camion et par société | calculé : CA des plannings par camion, charges des balances déposées dans **Comptabilité** (différence entre deux balances = charges du mois ; une seule balance = moyenne mensuelle). Si l'onglet `FINANCES` est rempli (import du classeur Excel), il fait foi |
| **Flotte** | Contrôle technique, entretien, assurance, chronotachygraphe | onglet `FLOTTE` (saisie manuelle) |
| **Salariés** | Permis, FIMO/FCO, visite médicale, carte conducteur, formations, absences | onglets `SALARIES` et `ABSENCES` |
| **Carburant & livraisons** | Livraisons par jour, CA des tournées, litres, consommation L/100 km | onglets `LIVRAISONS` et `CARBURANT` |
| **Factures** | Factures en attente, échues, clients à relancer ; boutons « Relancé » et « Payée » | onglet `FACTURES` |
| **Alertes** | Toutes les alertes, filtrables par gravité | calculées automatiquement |
| **Saisie rapide** | Formulaires (aussi sur téléphone) : livraison (avec retards), plein, heures chauffeur, facture, absence | écrit dans le Google Sheet |

Chaque matin vers 7h, un **mail d'alerte** part si une échéance approche (30 j / 7 j / dépassée), si un camion est en perte ou sous la marge minimale, ou si un camion consomme trop. Le même mail n'est jamais envoyé deux fois. Le lundi, un récapitulatif complet est envoyé.

Comme dans le classeur Excel : **une donnée manquante n'est jamais remplacée par 0**. Elle s'affiche « N/D » et les totaux concernés sont marqués « Incomplet ».

---

## Installation (une seule fois, environ 15 minutes)

Il faut un compte Google (une adresse Gmail ou Google Workspace).

### 1. Créer le Google Sheet et coller le code
1. Sur [sheets.google.com](https://sheets.google.com), créez un classeur vide nommé **TABLEAU DE BORD ENTREPRISE**.
2. Menu **Extensions > Apps Script**.
3. Dans l'éditeur qui s'ouvre :
   - remplacez le contenu de `Code.gs` par celui du fichier [`Code.gs`](Code.gs) ;
   - cliquez sur **+ > HTML**, nommez le fichier `Dashboard` (sans « .html ») et collez le contenu de [`Dashboard.html`](Dashboard.html) ;
   - roue dentée **Paramètres du projet**, cochez « Afficher le fichier manifeste appsscript.json », puis remplacez son contenu par [`appsscript.json`](appsscript.json).
4. Enregistrez (icône disquette).

### 2. Créer les onglets
1. Revenez au Google Sheet et rechargez la page : un menu **Tableau de bord** apparaît.
2. **Tableau de bord > 1. Installer / compléter les onglets**. Google demande d'autoriser le script : acceptez (écran « Application non validée » > *Paramètres avancés* > *Accéder au projet*. C'est normal, c'est votre propre script).
3. Les onglets sont créés. Vous pouvez relancer cette commande à tout moment : elle ne supprime jamais rien.

### 3. Remplir les données de base
- **PARAMETRES** : vérifiez `EMAIL_ALERTES` (plusieurs adresses possibles, séparées par des virgules, par exemple `transports-gleyzes@orange.fr`) et ajustez les seuils.
- **ID_CLASSEUR_ECHEANCES** (onglet PARAMETRES, colonne B) : collez le lien de votre Google Sheet « Échéances flotte ». Ses onglets « Toutes les échéances », « CONGES - ABSENCES - FORMATION » et « Pense-bête mensuel » sont alors lus directement : on continue à les remplir là-bas, le tableau de bord suit. Relancez ensuite **1. Installer / compléter les onglets** : les véhicules et chauffeurs de ce tableau sont ajoutés à FLOTTE et SALARIES.
- **ID_PLANNING_INTER**, **ID_PLANNING_CARBURANT**, **ID_LITRAGES** : liens des Google Sheets « Planning Inter (ITM) », « Planning Carburant » et « Litrages véhicules ». Les deux plannings restent distincts partout (onglet **Activité** : CA, tournées, livraisons, chauffeurs, clients) ; les litrages alimentent l'onglet **Consommation** et l'alerte « le camion X consomme trop » (2 dernières semaines regroupées, réglable avec NB_SEMAINES_CONSO). Un fichier Excel doit d'abord être converti : dans Google Drive, ouvrez-le puis **Fichier > Enregistrer au format Google Sheets**.
- **Colonne CAMION des plannings** (menu **Tableau de bord > Remplir la colonne CAMION des plannings**, à lancer une fois) : chaque planning reçoit un onglet **CAMIONS** (chauffeur → camion habituel, proposé d'après les 10 dernières tournées) et une colonne CAMION après CHAUFFEUR (mois en cours et suivants). Un déclencheur installé sur chaque planning écrit le camion habituel dès qu'un chauffeur est tapé ou collé (simple valeur, pas de formule) ; le passage du matin complète les lignes oubliées. Changement : tapez l'immatriculation par-dessus, elle n'est jamais écrasée. Modifier l'onglet CAMIONS ne change que les saisies suivantes.
- **CHARGES_MUTUALISEES** : collez-y le tableau des charges à mutualiser (Poste, Société, Montant mensuel). Le site divise le total de chaque société par le nombre de ses chauffeurs ayant travaillé dans le mois (même règle que `maj_mensuelle_flotte.py`) et affiche, dans l'onglet Activité, CA − charges mutualisées par société et par camion.
- **Contrôle factures** (onglet du site) : déposez les PDF des factures clients sortis d'INFORCE. Ils sont lus (les scans passent par la reconnaissance de caractères de Google Drive, avec vérification avant enregistrement), rangés dans le dossier Drive « Tableau de bord - Factures clients », enregistrés dans l'onglet FACTURES_CLIENTS et comparés aux plannings : facture oubliée (à partir du JOUR_CONTROLE_FACTURES du mois suivant), écart de m³, de prix, livraisons (LVN) absentes, tournées ITM par terme fixe, indexation manquante ou mal calculée. Fiche indexation : montants par client, par mois et depuis janvier. Une facture = un client = une société : la société retenue est celle du client (majorité de ses lignes au planning), quel que soit le chauffeur.
- **Comptabilité** (onglet du site) : déposez le PDF de la balance générale (du 1er janvier à la fin du mois), ou collez-la. Le site reconnaît la société et la période, lit chaque compte (les scans passent par la reconnaissance de caractères de Google Drive ; si les totaux ne correspondent pas à « TOTAUX BALANCE », les lignes sont affichées pour correction), puis calcule le résultat, la trésorerie, les soldes clients / fournisseurs / TVA, les charges par poste et les coûts par camion : chaque compte dont le libellé contient une immatriculation (carburant, péages, entretien, leasing) est affecté à ce camion ; les autres peuvent l'être à la main (« Détail des comptes »). Les soldes anormaux (clients créditeurs, comptes d'attente, salaires versés non comptabilisés…) remontent dans ATTENTION. Les balances sont rangées dans l'onglet BALANCE (une par société et par date de fin).
- **Facture SCAPED** (faite hors INFORCE) : collez le lien du Google Sheet des factures SCAPED dans PARAMETRES (`ID_FACTURE_SCAPED`). Dans l'onglet **Contrôle factures** du site (ou menu **Tableau de bord > Préparer la facture SCAPED du mois**), choisissez le mois et cliquez « Préparer la facture » : un onglet « SEPTEMBRE 2026 » est créé avec la mise en page du mois précédent, une ligne par livraison SCAPED du planning Carburant (m³, LVN), le prix unitaire exact du mois précédent (si le planning affiche un autre prix, il est pris et signalé), les doubles dépotages (« DD » sur la ligne du planning), les totaux par page (formules) et la page récapitulative. La facture est aussi enregistrée pour le contrôle des factures. Relisez puis **Fichier > Télécharger > PDF**.
- **Avoir SCAPED** (carte Facture SCAPED > « Avoir SCAPED ») : déposez le mail (PDF, capture d'écran, .eml) ou collez son texte ou sa capture (Ctrl+V) ; le site repère les avoirs demandés (n° de facture, « AVOIR », montant HT, commentaire). Pour une facture SCAPED (FA082026…), « Préparer l'avoir » crée l'onglet « AVOIR FA082026 » dans le classeur SCAPED (en-tête de la facture, « Avoir N° AV082026 », montant en négatif, total HT / TVA / TTC) et l'enregistre pour le contrôle  ; un avoir sur une facture faite dans INFORCE (FA20…) est aussi préparé, avec l'en-tête de la dernière facture SCAPED. Bouton « Préparer les N avoirs » pour tout faire d'un coup.
- **Préfactures Intermarché** : déposez les préfacs ENTA (PDF « proforma ») dans la zone de la carte « Préfactures Intermarché » (ou avec les factures, elles sont reconnues) ; elles sont et rangées dans l'onglet PREFACTURES. Pour chaque contrat : tournées et km de la préfac comparés au planning Inter (n° de tournée, sinon même jour et mêmes km), tournées du planning absentes de la préfac (à réclamer), ligne PEAGE comparée aux péages remboursables du mois précédent (relevés de badge), contrats du planning sans préfac, préfac reprise ou non sur une facture INFORCE déposée. Calculs de chaque préfac vérifiés : km du terme variable = somme des km des tournées = km de l'indexation, quantité × prix de chaque ligne, km × cours × taux de l'indexation, somme des lignes = total HT. L'indexation des préfacs alimente la fiche indexation (elle remplace, pour Intermarché, celle des factures INFORCE du même mois et de la même société).
- **Péages Intermarché** (onglet **Contrôle factures**) : déposez les relevés de badge CSV de chaque quinzaine (« FR….csv »). Chaque trajet reçoit le contrat de la tournée Inter du même camion le même jour (colonnes CAMION et N° CONTRAT du planning Inter) : contrats commençant par `PREFIXE_PEAGES_REMBOURSES` (7531) remboursés, les autres (7539…) non remboursés (montants vidés) ; les camions sans tournée Intermarché sont écartés. Le planning des péages s'affiche dans l'onglet (par quinzaine, total par badge, contrat par tournée, bouton ✎ pour corriger un contrat ou compléter un trajet sans tournée) et se télécharge en Excel (« PEAGES <MOIS> <ANNÉE>.xlsx », même présentation que le relevé) pour l'envoyer à Intermarché avant le 15. Fiche par badge et par mois (« Badges du mois ») : camion réel quand le badge était dans un autre tracteur (avec la période ; ses péages sont alors rattachés aux tournées de ce camion), commentaire (repris dans la colonne COMMENTAIRE du fichier Excel si on coche la case) et documents joints (rangés dans Drive, dossier « Tableau de bord - Péages Intermarché / AAAA-MM »). « Mes règles de rapprochement » (onglet PEAGES_REGLES), appliquées à chaque dépôt et aux 6 derniers mois déposés quand on les enregistre : *Chauffeur a ce camion* (ex. « LOIC a pris le FS238WL à partir du 21/09 » : les péages du camion reçoivent les contrats des tournées de ce chauffeur, colonne CHAUFFEUR du planning Inter), *Badge → camion* (permanent, période facultative ; la fiche du mois reste prioritaire), *Seulement ces immat* (liste séparée par des virgules ; les autres badges sont retirés du planning et de l'Excel), *Ignorer ce badge*, *Contrat par défaut* (quand le planning n'a pas de tournée ce jour-là ; les contrats corrigés à la main restent prioritaires), *Note*. Les consignes peuvent être écrites en phrase (« ➜ Transformer en règles ») puis vérifiées dans le tableau. Les commentaires des fiches ne vont dans l'Excel que si la case « mettre les commentaires dans l'Excel » est cochée. Au dépôt, le site demande si le relevé est celui de GLEYZES ou de LPB (colonne Societe_Releve ; « Relevés déposés » pour corriger ou compléter un ancien relevé) ; boutons « Excel GLEYZES » et « Excel LPB » : un fichier par société, un onglet par quinzaine. Après le choix de la société, le site liste les badges du relevé avec des cases à cocher (cochées comme la dernière fois pour cette société) : les badges cochés vont tous dans le fichier (contrat du planning quand il est trouvé, sinon case vide à compléter avec ✎), les autres sont retirés (colonne Garder) ; « Mettre dans le fichier / Retirer du fichier » dans la fiche du badge pour changer d'avis. Historique « 📁 Fichiers péages Intermarché » : un fichier par mois et par société, complété à chaque quinzaine déposée (en attente / prêt à envoyer / envoyé le…, bouton ⬇ Excel et « Marquer envoyé » par société). Contrôle « chaque tournée a-t-elle ses péages ? » : pour chaque contrat du planning Inter, tournées du mois, tournées avec péage rattaché, montant HT, tournées sans péage (en rouge pour les contrats remboursés, avec alerte) ; totaux séparés Gleyzes / LPB (société du contrat au planning) et fichier Excel par société (liste « Gleyzes + LPB / Gleyzes / LPB »). Alertes : relevés à déposer (à partir du 5), envoi avant le 15 (bouton « Marquer envoyé »), n° de contrat inhabituel.
- **CORRESPONDANCES** : quand le nom ou le lieu de la facture INFORCE diffère du planning. Ligne `CLIENT` : nom sur la facture → nom au planning, avec un lieu facultatif après « / » (ex : `THEVENIN & DUCROT` → `TD / BRIGNOLES`). Ligne `LIEU` : deux noms du même lieu (ex : `VINEZAC` = `AUBENAS`). Pré-rempli avec Teo Carburant → SEB, Thevenin & Ducrot → TD / Brignoles, Vinezac = Aubenas.
- **FLOTTE** : une ligne par camion. `Activite` (ex : Frigo, Benne, Plateau) sert à suivre la marge par activité ; `Statut` (Disponible, Atelier, Immobilisé…) compte les véhicules indisponibles. `Camion_ID` = l'immatriculation **sans tirets**, comme dans REF_Camions (ex : `GD042ZC`). Mettez `Actif` à `N` pour un camion sorti du parc.
- **SALARIES** : une ligne par salarié, avec les dates de fin de validité.

Dates au format `jj/mm/aaaa`.

### 4. Activer les mails automatiques
**Tableau de bord > 2. Activer les envois automatiques**. Pour tester tout de suite : **Vérifier les alertes et envoyer le mail maintenant**.

### 5. Publier le site
1. Dans l'éditeur Apps Script : **Déployer > Nouveau déploiement**, type **Application Web**.
2. *Exécuter en tant que* : **Moi**. *Qui a accès* : **Moi uniquement**.
3. **Déployer**, puis copiez l'URL (`https://script.google.com/macros/s/…/exec`). Ajoutez-la aux favoris et à l'écran d'accueil du téléphone.

Après une modification du code : **Déployer > Gérer les déploiements > crayon > Version : Nouvelle version**. L'URL ne change pas.

> **Donner accès à un collègue (ex : Adeline)** : partagez le Google Sheet avec son compte Google (droits *Éditeur* si elle doit saisir), puis créez le déploiement avec *Exécuter en tant que* : **Utilisateur qui accède à l'application Web** et *Qui a accès* : **Tous les utilisateurs disposant d'un compte Google**. Seules les personnes qui ont accès au Sheet verront les données.

---

## Mettre à jour le code

Quand une nouvelle version arrive sur GitHub : recollez `Code.gs` et `Dashboard.html` dans Apps Script, enregistrez, puis
1. dans le Google Sheet : **Tableau de bord > 1. Installer / compléter les onglets** (ajoute les nouveaux onglets et colonnes sans rien effacer) ;
2. dans Apps Script : **Déployer > Gérer les déploiements > crayon > Version : Nouvelle version > Déployer**.

---

## Relier le classeur Excel existant (finances)

`maj_mensuelle_flotte.py` continue d'alimenter `TABLEAU_DE_BORD_FLOTTE.xlsx` chaque mois. On ajoute une étape juste après :

```bash
python3 maj_mensuelle_flotte.py --classeur TABLEAU_DE_BORD_FLOTTE.xlsx --sources "TABLEAU DE BORD/SOURCES"
python3 exporter_finances_csv.py --classeur TABLEAU_DE_BORD_FLOTTE.xlsx --sortie "G:/Mon Drive/TABLEAU DE BORD/FINANCES_EXPORT.csv"
```

- Avec **Google Drive pour ordinateur** installé, écrivez le CSV directement dans le dossier `Mon Drive` : il est synchronisé tout seul et importé le lendemain matin. Pour un import immédiat : **Tableau de bord > Importer les finances depuis Drive**.
- Sans Google Drive pour ordinateur, glissez-déposez `FINANCES_EXPORT.csv` dans [drive.google.com](https://drive.google.com).
- Les mois présents dans le CSV remplacent ceux du Google Sheet ; les autres mois sont conservés. On peut donc relancer l'export autant de fois que nécessaire, sans créer de doublons.

---

## Utilisation au quotidien

| Qui | Quand | Quoi |
|---|---|---|
| Chauffeurs / exploitation | chaque jour | *Saisie rapide* : livraisons et pleins (avec le compteur km) |
| Bureau | à chaque événement | mettre à jour FLOTTE / SALARIES (nouvelle date de CT après passage…) et saisir les absences |
| Bureau | chaque mois | script mensuel + export CSV |
| Tout le monde | quand on veut | ouvrir le site. Il se rafraîchit seul toutes les 5 minutes |

## Pistes pour la suite
- Plannings : si les plannings sont déjà dans un tableur, importer directement nombre de livraisons et CA au lieu de les ressaisir.
- Comptabilité : importer la balance ou le grand livre (export CSV du logiciel comptable) pour les charges hors flotte (structure, assurances, frais bancaires…).
- Litrage : importer automatiquement les relevés de carte carburant au lieu de saisir chaque plein.

## Plannings : onglets CA et nouvelle année

- **Tableau de bord > Planning Carburant : recalculer les onglets CA** : dans chaque onglet « CA <MOIS> <ANNÉE> » du planning Carburant, le CA Gleyzes / LPB de chaque chauffeur devient une formule (SOMME.SI.ENS sur la colonne CA de l'onglet du mois, le chauffeur et la société du client), avec le total et la ligne de contrôle « CA total du planning / Écart ». Colonne B : nom utilisé au planning quand il diffère (DANY pour Daniel, FAFA pour Fabrice). Réécrire les formules corrige aussi les #N/A / #REF!.
- **Tableau de bord > Créer les plannings de l'année prochaine** : copie les plannings Inter et Carburant dans le même dossier Drive, renomme les onglets (JANVIER 2026 → JANVIER 2027, les formules suivent), efface les saisies des onglets mensuels (formules, mise en forme, TARIFS et CAMIONS conservés), met les titres des onglets CA / COMPARATIF à la nouvelle année et note le lien dans PARAMETRES (`ID_PLANNING_INTER_2027`, `ID_PLANNING_CARBURANT_2027`). Le tableau de bord lit l'ancien et le nouveau fichier.
- **Tableau de bord > Planning Inter : mois suivants identiques au modèle** : les onglets mensuels qui suivent le mois modèle (OCTOBRE par défaut) prennent exactement ses colonnes, ses formules (recopiées ligne par ligne, la formule KM pointant vers le mois précédent), sa mise en forme (couleurs, retours à la ligne, largeurs, mises en forme conditionnelles, listes) ; les saisies sont reprises par titre de colonne (rien n'est perdu : une colonne inconnue du modèle est gardée à droite), un KM tapé est gardé. L'onglet « CA <MOIS> » est refait d'après « CA <modèle> ». D'abord sur une **copie d'essai**, puis sur le vrai fichier.

## Indexation gasoil (onglet Activité)

Une case « Indexation gasoil » calcule, pour le mois choisi et par société (Gleyzes / LPB) :

- **Intermarché** : km des tournées du planning Inter × cours × taux donnés par Intermarché (repris de la préfac du mois si rien n'est saisi) ;
- **Carburant TD** : % TD du mois × montant HT du client THEVENIN DUCROT ;
- **Carburant SCAPED** : % SCAPED du mois × montant HT SCAPED du mois ;
- **Reste carburant** (tous les autres clients : SEB, Hyper U, Super U…) : (indice CNR du mois précédent / 154,44 − 1) × 22 % × leur montant HT du mois.

Le montant HT est le CA du mois lu dans le planning Carburant (pour SCAPED, le total de la facture préparée par le site quand elle existe).

Les valeurs saisies sur le site sont rangées dans l'onglet `INDEXATION` du Google Sheet (créé au premier enregistrement).

## Facture TD (Thevenin Ducrot)

Facturée deux fois par mois (le 15 pour les livraisons du 1er au 15, le dernier jour du mois pour le 16 à la fin).
Onglet **Facture TD** du site : choisir la quinzaine, contrôler les livraisons, indiquer le n° de facture (proposé : le suivant du dernier),
puis **Préparer la facture**. Un onglet « TD 1-15 NOVEMBRE 2026 » est créé dans le classeur des factures SCAPED (`ID_FACTURE_SCAPED`),
avec la même mise en page que la facture SCAPED : bloc client remplacé par celui de TD (`CLIENT_TD`, `REF_CLIENT_TD` dans PARAMETRES,
saisis une fois en bas de l'onglet), une ligne par livraison au prix du planning, la ligne « INDEXATION CARBURANT : + x % »
(% TD du mois saisi dans Activité) et les totaux. Un lien télécharge directement le PDF.

## Paie (onglet Paie)

Un fichier Google Sheets de paie par société (`ID_PAIE_GLEYZES`, `ID_PAIE_LPB` dans PARAMETRES), un onglet par mois
(« NOVEMBRE 2026 » : NOM, PRENOM, … Temps de service total, Heures de nuit, Frais, Avance, Acompte, Absences, RC, Commentaires).

1. Déposer le PDF scanné des relevés d'activité SOLID : lu par Google Drive (reconnaissance de caractères), il remplit
   temps de service, nuit, repas midi / soir, casse-croûte, repas unique, RC acquis et solde RC (cases vertes, à vérifier).
2. Compléter avances, acomptes, absences et commentaires, puis **Enregistrer** : l'onglet du mois est rempli (créé à partir du mois précédent s'il n'existe pas).
3. **Simulation brut / net** : mêmes formules que le fichier SIMULATION PAIE (déposé une fois dans « Taux de calcul » : taux rangés dans
   les onglets `PARAMETRES PAIE` et `SALARIES PAIE` du fichier de paie). L'horaire du contrat « à garantir » est payé au minimum
   (sauf mois avec absences) ; le net garanti est contrôlé (net avant frais).

## Onglets masqués (à remettre si besoin)

Depuis le 28/12/2026, les onglets **Comptabilité** et **Alertes** ne sont plus affichés dans le menu du site, à la demande.
Leur code est entièrement gardé (sections `compta` et `alertes` de Dashboard.html, fonctions `rendreCompta`, `rendreAlertes`) ;
les alertes continuent d'alimenter le bloc ATTENTION de l'Accueil et le mail du matin.
Pour les remettre : dans Dashboard.html, rétablir les deux boutons du menu laissés en commentaire sous la mention « ONGLETS MASQUÉS ».

## Nouvelle année : plannings et litrages

Menu **Tableau de bord** du Google Sheet « Tableau de bord entreprise » :
1. **Créer les plannings de l'année prochaine** : copies Inter et Carburant, liens dans `ID_PLANNING_INTER_<année>` / `ID_PLANNING_CARBURANT_<année>`.
2. **Plannings de l'année prochaine : tous les mois comme DECEMBRE** : chaque mois des fichiers de la nouvelle année prend les colonnes, formules et mise en forme de DECEMBRE.
3. **Créer le fichier Litrages de l'année prochaine** : copie du Litrages, semaines décalées de 52 semaines, Km et litres vidés, lien dans `ID_LITRAGES_<année>`.
