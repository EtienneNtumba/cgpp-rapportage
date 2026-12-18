"""Lecture du dossier config/ : un seul endroit à modifier quand une zone, un site ou une correction change."""
from __future__ import annotations

import json
from pathlib import Path

import pandas as pd

RACINE = Path(__file__).resolve().parent.parent
DOSSIER = RACINE / 'config'
OUI = {'oui', 'o', 'yes', 'y', '1', 'vrai', 'true'}


def _csv(nom: str, dossier: Path | None = None) -> pd.DataFrame:
    """Fichiers CSV séparés par des points-virgules (s'ouvrent directement dans Excel en français)."""
    return pd.read_csv(Path(dossier or DOSSIER) / nom, sep=';', encoding='utf-8-sig', dtype=str).fillna('')


def parametres(dossier: Path | None = None) -> dict:
    return json.loads((Path(dossier or DOSSIER) / 'parametres.json').read_text(encoding='utf-8'))


def zones(dossier: Path | None = None) -> pd.DataFrame:
    """Une ligne par zone de santé, dans l'ordre des lignes de l'onglet Main du Fortnightly."""
    z = _csv('zones.csv', dossier)
    for c in ('reco_actifs', 'reco_cumul', 'reco_contacts'):
        z[c] = z[c].astype(int)
    z['piliers'] = z['piliers'].apply(lambda s: [p.strip() for p in s.split('|') if p.strip()])
    z['cas_confirmes'] = z['cas_confirmes'].str.strip().str.lower().isin(OUI)
    z['code_ona'] = z['code_ona'].str.strip().str.lower()
    if z.zone.duplicated().any() or z.code_ona.duplicated().any():
        raise ValueError('zones.csv : une zone ou un code ONA est en double')
    return z


def sites(dossier: Path | None = None) -> pd.DataFrame:
    """Sites PoE/PoC du Fortnightly, dans l'ordre de l'onglet POE POC ; source = PNHF, ONA ou MANUEL."""
    s = _csv('sites_poe.csv', dossier)
    s['source'] = s['source'].str.strip().str.upper()
    inconnues = set(s.source) - {'PNHF', 'ONA', 'MANUEL'}
    if inconnues:
        raise ValueError(f'sites_poe.csv : source inconnue {inconnues}')
    return s


def corrections(dossier: Path | None = None) -> pd.DataFrame:
    """Corrections de saisie ONA, appliquées par identifiant de rapport (_uuid)."""
    c = _csv('corrections_ona.csv', dossier)
    c['valeur_saisie'] = c['valeur_saisie'].astype(float)
    c['valeur_corrigee'] = c['valeur_corrigee'].astype(float)
    return c
