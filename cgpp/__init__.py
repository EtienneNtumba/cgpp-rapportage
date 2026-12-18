"""Chaîne de rapportage CGPP (riposte MVE, RDC).

Modules :
  config       lecture du dossier config/ (zones, sites PoE/PoC, corrections ONA, paramètres)
  ona          export ONA de la fiche journalière MVE : nettoyage, corrections, doublons, indicateurs
  pnhf         données de mobilité PNHF Nord-Kivu : nettoyage, séries par site, jours manquants, estimation
  sitrep       SitRep national (PDF INSP) : tableaux 1 et 2, contrôles de cohérence
  fortnightly  remplissage du modèle "Ebola Data Call Template V2.1" (Fortnightly du Département d'État)
  verifier     contrôle indépendant d'un Fortnightly rempli
  semaine      tableaux du Weekly Update (semaine courante comparée à la précédente)
"""
__version__ = '1.0.0'
