# Chaîne de rapportage CGPP (riposte MVE, RDC)

Ce dossier recalcule, à partir des fichiers bruts, les chiffres du **Weekly Update** et le **Fortnightly** (Data Call du
Département d'État). Les règles de nettoyage sont écrites une seule fois (dans le code et dans `config/`), chaque étape
garde une trace de ce qu'elle a écarté ou corrigé, et un contrôle indépendant vérifie le Fortnightly rempli.

Version 1.0, décembre 2026. Contact : Information Stratégique, CGPP RDC.

---

## 1. Installation (une seule fois)

Python 3.10 ou plus récent (python.org ; sous Windows, cocher « Add python.exe to PATH »). Dans un terminal ouvert dans
ce dossier :

```
python -m venv .venv
.venv\Scripts\activate              (Windows)
source .venv/bin/activate           (Linux, macOS)
pip install -r requirements.txt
```

Test rapide : `python rapportage.py --help` doit afficher la liste des commandes.

## 2. Les fichiers d'entrée

| Source | Fichier reçu | D'où il vient | Rythme |
|---|---|---|---|
| SitRep national | `SitRep_N212_12-12-2026_corrige_VF.pdf` | INSP / coordination | chaque jour |
| Fiche journalière MVE | `Fiche_Rapport_Journalier_MVE_CGPP_2026_12_14_....xlsx` | Ona : projet CGPP, Export, XLS | chaque jour (toujours prendre le plus récent) |
| Mobilité PoE/PoC | `Données_de_la_mobilite_MVE_PNHF_NK_....xlsx` | PNHF Nord-Kivu | quand le PNHF l'envoie |
| Modèle du Data Call | `Ebola_Data_Call_Template_V2.1_....xlsx` (vierge) | Département d'État | à chaque Data Call |
| Fiches PoC de Mutwanga | `Rapport_PoC_N.xlsx` | WVI | chaque semaine |

Ranger les fichiers du jour dans `donnees/AAAA-MM-JJ/` (ce dossier n'est jamais partagé : l'export ONA contient les noms
et téléphones des superviseurs). **Vérifier qu'un fichier est bien ce que dit son nom** : deux fois, le « fichier PNHF »
reçu était en fait un SitRep en PDF.

## 3. Chaque semaine : les tableaux du Weekly Update

```
python rapportage.py sitrep  --pdf donnees/2026-12-14/SitRep_N212.pdf
python rapportage.py semaine --export donnees/2026-12-14/Fiche_Rapport_Journalier_MVE_CGPP_2026_12_14.xlsx ^
                             --fin 2026-12-13 --sitrep sorties/sitrep_212.xlsx ^
                             --sitrep-precedent sorties/sitrep_206.xlsx --pnhf donnees/2026-12-14/PNHF.xlsx
```
(`^` continue la ligne sous Windows ; sous Linux et macOS, utiliser `\`.)

1. `sitrep` lit les tableaux 1 (provinces) et 2 (zones de santé) du PDF et vérifie 63 sommes et létalités. Si un
   contrôle est en **ÉCART**, ouvrir `sorties/sitrep_212.xlsx`, comparer au PDF et corriger la valeur mal lue : la
   commande `semaine` relit ce fichier Excel. Une incohérence qui est dans le PDF lui-même ne se corrige pas : on la
   signale en note (les chiffres du SitRep sont repris tels que publiés).
2. `semaine` calcule la semaine qui finit le `--fin` (lundi à dimanche) et la semaine d'avant, **à partir du même
   export** (les rapports arrivés en retard sont ainsi comptés des deux côtés). Résultat :
   `sorties/tableaux_semaine_2026-12-13.xlsx`, une feuille par tableau du Weekly Update : chiffres clés, alertes,
   contacts, RCCE, canaux, réticences, ReCo, PoE/PoC, situation nationale, zones CGPP, plus les anomalies, corrections
   et doublons à signaler aux partenaires.
3. Reporter les tableaux dans le Weekly Update (docx). Le texte narratif reste écrit par l'équipe.

## 4. Toutes les deux semaines : le Fortnightly

1. Mettre à jour `config/zones.csv` si besoin (ReCo actifs, ReCo soutenus en cumul, piliers ; voir section 8).
2. Saisir les valeurs qui ne viennent ni d'ONA ni du PNHF dans `entrees/manuel_NN.json` (fiches PoC de Mutwanga,
   chiffre de Mudzibala confirmé par ADRA...). Une valeur saisie remplace la valeur calculée ; un site sans valeur ni
   source reste vide.
3. Lancer :

```
python rapportage.py fortnightly --modele donnees/Ebola_Data_Call_Template_V2.1_VIERGE.xlsx ^
       --export donnees/2026-12-07/Fiche_Rapport_Journalier_MVE_CGPP_2026_12_07.xlsx ^
       --pnhf donnees/2026-12-08/PNHF.xlsx --debut 2026-11-23 --manuel entrees/manuel_10.json --pnhf-mode estime
```

4. Le script affiche chaque site avec sa source, écrit `sorties/CGPP_BVD Fortnightly #10.xlsx` et
   `..._valeurs.json`, puis lance le contrôle indépendant (environ 400 contrôles). Il s'arrête avec un message ÉCHEC si
   une valeur ne correspond pas.
5. Ouvrir le fichier **dans Excel** (bureau ou en ligne), vérifier le Summary, enregistrer, envoyer.

`--pnhf-mode observe` ne garde que les jours reçus du PNHF ; `--pnhf-mode estime` complète les jours manquants (section 6).
Le numéro du Data Call et le libellé de la période sont calculés à partir de `--debut` (le Data Call #9 a commencé le
9 novembre 2026 ; chaque période dure 14 jours).

## 5. Ce que fait chaque script

| Commande | Module | Entrées | Sorties |
|---|---|---|---|
| `ona` | `cgpp/ona.py` | export ONA, période | indicateurs par zone, par canal, PoE, décès, anomalies, corrections, doublons |
| `pnhf` | `cgpp/pnhf.py` | fichier PNHF, période | couverture par site, lignes écartées, estimation avec fourchette |
| `sitrep` | `cgpp/sitrep.py` | PDF du SitRep | tableaux 1 et 2, 63 contrôles, zones CGPP |
| `semaine` | `cgpp/semaine.py` | export ONA, SitRep, PNHF | tous les tableaux du Weekly Update |
| `fortnightly` | `cgpp/fortnightly.py` | modèle vierge, ONA, PNHF, saisies | Fortnightly rempli + contrôle |
| `verifier` | `cgpp/verifier.py` | Fortnightly rempli et sources | liste des contrôles en échec |

`cgpp/config.py` lit le dossier `config/` ; `cgpp/sortie.py` écrit les classeurs Excel de résultats.

## 6. Règles de calcul

**ONA (fiche journalière MVE)**
- Partenaires retenus : WVI, IMC, ADRA ; zones : celles de `config/zones.csv` (Rwampara et les zones vides sont écartées).
- Date d'un rapport = date de début d'activité (`groupInfogen/datedebut`). Les saisies d'avant le 14 septembre 2026 sont des tests.
- Un rapport répété (même zone, même aire, même jour, mêmes chiffres) compte une fois : le dernier envoyé.
- Alertes = malades + décès détectés, additionnés sur les 22 groupes d'activité de la fiche (visites à domicile, PoE, églises...).
- Personnes sensibilisées = femmes + hommes + filles + garçons (le champ total de la fiche est incomplet).
- Contacts : seulement dans les zones avec cas confirmés. « Suivis » = suivis journaliers cumulés de la période ;
  « sous suivi » = dernier rapport avec des contacts de chaque aire (méthode du SitRep).
- ReCo : un enregistrement par aire et par jour (le dernier rapport), cumulé sur la période.
- Corrections de saisie : `config/corrections_ona.csv`, appliquées par identifiant de rapport, seulement si la valeur
  erronée est encore dans l'export (si le partenaire a corrigé dans ONA, la correction devient inutile et le journal le dit).

**PNHF (mobilité)**
- Personnes screenées = colonne X ; un jour à 0 ou absent est un jour **manquant**, pas un vrai zéro.
- Lignes écartées : date calculée par une formule (`=TODAY()`, la date change à chaque enregistrement), dates de 1900 ou 2025.
- Deux lignes le même jour pour un site : la plus grande valeur.

**SitRep** : chiffres repris tels que publiés ; les contrôles signalent, ils ne corrigent pas.

## 6 bis. Estimation des jours manquants PNHF (`--pnhf-mode estime`)

- Jours manquants en fin de période : moyenne des 7 derniers jours connus multipliée par le nombre de jours manquants.
  C'est la meilleure de 5 méthodes comparées en prévision rétrospective (erreur moyenne 8,6 % sur des totaux de 6 jours).
- Jour isolé manquant au milieu (ex. Port de Goma le samedi 28 novembre) : niveau des 7 derniers jours connus multiplié
  par le profil du jour de la semaine sur 6 semaines.
- Fourchette plausible : 10e et 90e centiles des erreurs de la même méthode sur les 5 semaines précédentes (feuille
  `Estimation` de la commande `pnhf --estimer`).
- Une estimation se signale toujours dans le message d'envoi, et se remplace par les vrais chiffres dès réception.

## 7. Contrôles automatiques

- SitRep : somme des provinces = Total, létalités, somme des zones = province, tableaux 1 et 2 concordants.
- ONA (feuille `Anomalies`) : notifiées > détectées, arrivés > référés, vus > suivis, plus de 100 alertes ou plus de
  50 contacts avec signes dans un rapport, date future, saisie plus de 2 jours après l'activité.
- Fortnightly (`verifier`) : chaque valeur est recalculée par un autre chemin que la chaîne principale (alertes décès
  depuis l'export brut, valeurs PNHF depuis les colonnes âge et sexe, Mudzibala), puis le Summary, les contrôles du
  modèle et les onglets qui doivent rester vides.

## 8. Quand quelque chose change

| Changement | Où |
|---|---|
| Nouvelle zone, nouveau partenaire, piliers, nombre de ReCo | `config/zones.csv` (ordre des lignes = ordre de l'onglet Main) |
| Zone qui a ses premiers cas confirmés | `config/zones.csv`, colonne `cas_confirmes` (la commande `sitrep` liste les zones CGPP avec cas) |
| Nouveau site PoE/PoC | `config/sites_poe.csv` (source PNHF, ONA ou MANUEL ; `cle` = nom du site dans le fichier PNHF) |
| Erreur de saisie ONA repérée | une ligne dans `config/corrections_ona.csv` (uuid, champ, valeur saisie, valeur corrigée, motif) |
| Valeur confirmée par un partenaire | `entrees/manuel_NN.json` |
| Nouveau regroupement des canaux du Weekly Update | `config/parametres.json`, bloc `canaux_wu` |

Les fichiers CSV utilisent le point-virgule et s'ouvrent directement dans Excel. Garder l'encodage UTF-8 à l'enregistrement.

## 9. Problèmes fréquents

| Message | Cause probable | Que faire |
|---|---|---|
| `cellule C4 déjà remplie ou absente` | le modèle n'est pas vierge | repartir du modèle reçu, jamais d'un Fortnightly déjà rempli |
| `n'est pas le premier jour d'un Data Call` | `--debut` mal choisi | prendre le premier jour de la période (un lundi, toutes les 2 semaines depuis le 9 nov. 2026) |
| `champs introuvables` (ONA) | le formulaire Ona a changé | prévenir l'équipe données avant d'utiliser les chiffres |
| `aucun jour PNHF pour ... : cellule laissée vide` | le fichier PNHF ne couvre pas la période | demander la mise à jour au PNHF |
| `#NAME?` à l'ouverture | fichier ouvert dans Google Sheets ou LibreOffice | ouvrir dans Excel |
| contrôle SitRep en ÉCART | valeur mal lue ou incohérence du PDF | comparer au PDF ; corriger l'Excel seulement si la lecture est fausse |

## 10. À ne jamais faire

- Coller le token ONA dans un chat, un e-mail, un script ou un prompt : il va seulement dans les variables d'environnement
  du serveur, avec un compte en lecture seule ; le régénérer s'il a été exposé.
- Mettre des noms de superviseurs dans un livrable.
- Corriger un chiffre du SitRep national.
- Remplir ou enregistrer le Fortnightly dans Google Sheets.
- Mettre un 0 pour un site dont on n'a pas les chiffres : laisser la cellule vide.

## 11. Test de référence

```
python tests/test_reference.py --export-14 Fiche_..._2026_12_14.xlsx --export-07 Fiche_..._2026_12_07.xlsx ^
       --pnhf PNHF.xlsx --sitrep-212 SitRep_N212.pdf --modele MODELE_VIERGE.xlsx --fortnightly-10 "CGPP_BVD Fortnightly #10.xlsx"
```

Le test vérifie que les scripts retrouvent les chiffres déjà publiés : chiffres clés du Weekly Update du 14 décembre
(EW 50 et EW 49), tableaux 1 et 2 du SitRep 212, estimations PNHF du Fortnightly #10, et le fichier #10 lui-même
(reconstruit à l'identique). Le relancer après toute modification d'un script.
