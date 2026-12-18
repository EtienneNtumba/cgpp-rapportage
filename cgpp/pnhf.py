"""Données de mobilité PNHF Nord-Kivu (PoE/PoC) : lecture, nettoyage, séries par site, jours manquants, estimation.

Structure du fichier PNHF (une ligne par site et par jour, 5 lignes d'en-tête) :
  colonne A (0) date, C (2) zone de santé, E (4) site, F (5) type ;
  O (14) passages = entrées G-J + sorties K-N ; X (23) personnes screenées = P-W (âge et sexe) ;
  Y-AF (24-31) alertes vivantes, AG-AN (32-39) alertes décès, AR (43) lavage des mains, AS (44) sensibilisés.

Pièges connus du fichier :
  - une cellule de date contenant une formule (=TODAY()) change de date à chaque enregistrement : la ligne est écartée ;
  - des dates de 1900 ou de 2025 (fautes de frappe ou lignes anciennes) : écartées par la date de début d'historique ;
  - un jour à 0 signifie « pas de rapport » : il est traité comme manquant, jamais comme un vrai zéro ;
  - un site peut avoir deux lignes le même jour : la plus grande valeur est retenue.

Estimation des jours manquants (méthode retenue après comparaison de 5 méthodes en prévision rétrospective) :
  - jours manquants en fin de période : moyenne des 7 derniers jours connus x nombre de jours manquants ;
  - jour isolé manquant au milieu : niveau des 7 derniers jours connus x profil du jour de la semaine (6 semaines) ;
  - fourchette : 10e et 90e centiles des erreurs de la même méthode sur les semaines passées (retrospective()).
"""
from __future__ import annotations

from pathlib import Path

import numpy as np
import openpyxl
import pandas as pd

ENTETE = 5
C_DATE, C_ZS, C_SITE, C_TYPE, C_PASSAGES, C_DEPISTES = 0, 2, 4, 5, 14, 23
C_ALERTES_VIV, C_ALERTES_DEC, C_LAVAGE, C_SENSIB = range(24, 32), range(32, 40), 43, 44


def lignes_date_formule(chemin) -> set[int]:
    """Numéros de ligne Excel dont la date est une formule (ex. =TODAY())."""
    wb = openpyxl.load_workbook(chemin, read_only=True, data_only=False)
    ws = wb.worksheets[0]
    out = set()
    for i, (v,) in enumerate(ws.iter_rows(min_row=ENTETE + 1, max_col=1, values_only=True), start=ENTETE + 1):
        if isinstance(v, str) and v.startswith('='):
            out.add(i)
    wb.close()
    return out


def lire(chemin, debut_historique='2026-06-01') -> pd.DataFrame:
    """Toutes les lignes du fichier, avec un statut : retenue, ou la raison de l'écart."""
    brut = pd.read_excel(chemin, header=None)
    formules = lignes_date_formule(chemin)
    t = brut.iloc[ENTETE:].copy()
    num = lambda c: pd.to_numeric(t[c], errors='coerce').fillna(0)
    L = pd.DataFrame({
        'ligne_excel': t.index + 1,
        'date': pd.to_datetime(t[C_DATE], errors='coerce'),
        'zone': t[C_ZS].astype(str).str.strip(),
        'site': t[C_SITE].astype(str).str.strip(),
        'type': t[C_TYPE].astype(str).str.strip().str.upper(),
        'passages': num(C_PASSAGES),
        'depistes': num(C_DEPISTES),
        'alertes_vivantes': sum(num(c) for c in C_ALERTES_VIV),
        'alertes_deces': sum(num(c) for c in C_ALERTES_DEC),
        'lavage_mains': num(C_LAVAGE),
        'sensibilises': num(C_SENSIB),
    })
    L['statut'] = 'retenue'
    L.loc[L.date.isna(), 'statut'] = 'date illisible'
    L.loc[L.date.notna() & (L.date < pd.Timestamp(debut_historique)), 'statut'] = 'date hors historique (1900, 2025...)'
    L.loc[L.ligne_excel.isin(formules), 'statut'] = 'date calculée par une formule (=TODAY())'
    L.loc[(L.statut == 'retenue') & L.site.isin(['', 'nan']), 'statut'] = 'site vide'
    return L.reset_index(drop=True)


def series(L: pd.DataFrame, valeur='depistes') -> pd.DataFrame:
    """Tableau date x site ; un jour sans rapport (ou à 0) est NaN."""
    r = L[L.statut == 'retenue']
    W = r.groupby(['date', 'site'])[valeur].max().unstack()
    W = W.reindex(pd.date_range(W.index.min(), W.index.max()))
    return W.where(W > 0)


def couverture(W: pd.DataFrame, sites, debut, fin) -> pd.DataFrame:
    """Jours observés et manquants de chaque site sur la période."""
    J = pd.date_range(debut, fin)
    out = []
    for s in sites:
        x = W[s].reindex(J) if s in W else pd.Series(np.nan, index=J)
        manq = [d.strftime('%d/%m') for d in J[x.isna().values]]
        out.append(dict(site=s, observe=int(x.sum()), jours_observes=int(x.notna().sum()), jours_periode=len(J),
                        dernier_jour=(x.last_valid_index().strftime('%Y-%m-%d') if x.notna().any() else ''),
                        jours_manquants=', '.join(manq)))
    return pd.DataFrame(out)


def estimer_jour_isole(x: pd.Series, jour) -> float:
    """Jour manquant isolé : niveau des 7 derniers jours connus x profil du jour de la semaine sur 6 semaines."""
    jour = pd.Timestamp(jour)
    av = x.loc[:jour - pd.Timedelta(days=1)].dropna()
    fen = av.loc[jour - pd.Timedelta(days=42):]
    prof = fen.groupby(fen.index.dayofweek).median() / fen.median()
    der = av.iloc[-7:]
    niveau = der.mean() / np.mean([prof[k] for k in der.index.dayofweek])
    return float(niveau * prof[jour.dayofweek])


def prevoir_moyenne_7j(x: pd.Series, debut_bloc, n_jours: int) -> float:
    """Total prévu sur n_jours à partir de la moyenne des 7 derniers jours connus avant le bloc."""
    d = pd.Timestamp(debut_bloc)
    base = x.loc[:d - pd.Timedelta(days=1)].dropna().iloc[-7:]
    return float(base.mean() * n_jours)


def retrospective(W: pd.DataFrame, sites, premier_jour_manquant, n_jours: int, fin_donnees, n_blocs=5) -> pd.DataFrame:
    """Prévision rétrospective : la méthode des 7 jours appliquée aux semaines passées, au même jour de semaine.

    Pour chaque site et chacun des n_blocs derniers blocs de n_jours (commençant le même jour de la semaine que le
    premier jour manquant) entièrement observés, erreur relative = (prévu - observé) / observé.
    """
    d0 = pd.Timestamp(premier_jour_manquant)
    fin_donnees = pd.Timestamp(fin_donnees)
    debuts = []
    d = d0 - pd.Timedelta(days=7)
    while len(debuts) < n_blocs:
        if d + pd.Timedelta(days=n_jours - 1) <= fin_donnees:
            debuts.append(d)
        d -= pd.Timedelta(days=7)
    out = []
    for s in sites:
        x = W[s]
        for b in sorted(debuts):
            bloc = x.reindex(pd.date_range(b, periods=n_jours))
            if bloc.isna().any():
                continue
            p = prevoir_moyenne_7j(x, b, n_jours)
            out.append(dict(site=s, debut_bloc=b.strftime('%Y-%m-%d'), prevu=round(p), observe=int(bloc.sum()),
                            erreur=(p - bloc.sum()) / bloc.sum()))
    return pd.DataFrame(out)


def resume_erreurs(R: pd.DataFrame) -> dict:
    e = R.erreur.to_numpy()
    return dict(n=len(e), erreur_moyenne=round(100 * e.mean(), 1), erreur_abs_moyenne=round(100 * np.abs(e).mean(), 1),
                erreur_abs_mediane=round(100 * np.median(np.abs(e)), 1), erreur_abs_max=round(100 * np.abs(e).max(), 1),
                q10=round(100 * np.percentile(e, 10), 1), q90=round(100 * np.percentile(e, 90), 1))


def estimer(W: pd.DataFrame, sites, debut, fin, n_blocs=5) -> tuple[pd.DataFrame, dict]:
    """Total de la période par site : observé + jours manquants estimés, avec une fourchette plausible.

    Hypothèse : les jours manquants sont en fin de période (fichier pas encore à jour) ; un jour manquant isolé au
    milieu est estimé avec le profil du jour de la semaine.
    """
    debut, fin = pd.Timestamp(debut), pd.Timestamp(fin)
    J = pd.date_range(debut, fin)
    W2 = W.copy()
    derniers = {s: W[s].reindex(J).last_valid_index() for s in sites}
    connus = [d for d in derniers.values() if d is not None]
    if not connus:
        raise ValueError('aucun jour observé sur la période')
    fin_donnees = max(connus)
    isoles = {}
    for s in sites:
        x = W[s].reindex(J)
        for d in J[x.isna().values]:
            if derniers[s] is not None and d < derniers[s]:
                e = estimer_jour_isole(W[s], d)
                W2.loc[d, s] = e
                isoles.setdefault(s, []).append((d.strftime('%Y-%m-%d'), round(e)))
    n_fin = (fin - fin_donnees).days
    R = retrospective(W, sites, fin_donnees + pd.Timedelta(days=1), n_fin, fin_donnees, n_blocs) if n_fin > 0 else pd.DataFrame()
    meta = resume_erreurs(R) if len(R) else {}
    q10, q90 = (float(np.percentile(R.erreur, 10)), float(np.percentile(R.erreur, 90))) if len(R) else (0.0, 0.0)
    out = []
    for s in sites:
        x = W[s].reindex(J)
        obs = float(x.sum())
        est_isole = float(sum(W2.loc[pd.Timestamp(d), s] for d, _ in isoles.get(s, [])))
        jours_fin = (fin - derniers[s]).days if derniers[s] is not None else len(J)
        moy7 = float(W2[s].loc[:derniers[s]].dropna().iloc[-7:].mean()) if derniers[s] is not None else np.nan
        est_fin = moy7 * jours_fin if jours_fin else 0.0
        est = est_isole + est_fin
        tot = obs + est
        out.append(dict(site=s, observe=int(obs), jours_observes=int(x.notna().sum()), jours_isoles_estimes=len(isoles.get(s, [])),
                        estime_jours_isoles=int(round(est_isole)), jours_fin_estimes=jours_fin, moyenne_7_derniers_jours=round(moy7),
                        estime=int(round(est)), total=int(round(tot)),
                        bas=int(round(obs + est / (1 + q90))), haut=int(round(obs + est / (1 + q10))),
                        part_estimee_pct=round(100 * est / tot, 1) if tot else np.nan))
    meta.update(fin_donnees=fin_donnees.strftime('%Y-%m-%d'), jours_fin_a_estimer=n_fin,
                jours_isoles={s: v for s, v in isoles.items()})
    return pd.DataFrame(out), meta


def tendance_mediane(W: pd.DataFrame, sites, base: tuple, cible: tuple, min_jours_base=None, min_jours_cible=7) -> tuple[float, dict]:
    """Rapport médian (moyenne journalière cible / moyenne journalière de base) sur des sites comparables.

    Sert à ajuster une estimation faite à partir d'une seule semaine connue (ex. PoC de Mutwanga, #10 :
    sites PNHF du Lubero, 23-30 nov. comparé à 15-22 nov., rapport 0,954).
    """
    nb = len(pd.date_range(*base))
    min_jours_base = min_jours_base or nb - 1
    rr = {}
    for s in sites:
        b, c = W[s].loc[base[0]:base[1]], W[s].loc[cible[0]:cible[1]]
        if b.notna().sum() >= min_jours_base and c.notna().sum() >= min_jours_cible:
            rr[s] = float(c.mean() / b.mean())
    return (float(np.median(list(rr.values()))) if len(rr) >= 3 else np.nan), rr
