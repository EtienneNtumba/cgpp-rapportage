"""Export ONA de la fiche « Rapport Journalier MVE CGPP » : lecture, corrections, doublons et indicateurs.

Règles appliquées (les mêmes pour le Weekly Update et le Fortnightly) :
  1. partenaires retenus : parametres.json (wvi, imc, adra) ; zones retenues : config/zones.csv ;
  2. date du rapport = groupInfogen/datedebut ; les saisies d'avant le 14 septembre 2026 sont des données test ;
  3. corrections de saisie (config/corrections_ona.csv) appliquées par identifiant (_uuid), seulement si la
     valeur de l'export est encore la valeur erronée attendue ;
  4. un rapport répété (même zone, même aire, même jour, mêmes chiffres) est compté une fois (le dernier soumis) ;
  5. personnes sensibilisées = femmes + hommes + filles + garçons (le champ total de la fiche est incomplet) ;
  6. contacts comptés seulement dans les zones avec cas confirmés (colonne cas_confirmes de zones.csv) ;
  7. les noms et téléphones des superviseurs ne sont jamais repris dans les sorties.
"""
from __future__ import annotations

import re
from pathlib import Path

import numpy as np
import pandas as pd

FEUILLE = 'data'
GROUPES_NON_ACTIVITE = ('groupInfogen', 'groupecontact', 'meta')

# indicateur -> (motif du nom de champ, motif à exclure) ; chaque champ existe dans les 22 groupes d'activité
MOTIFS = {
    'alertes_malades': (r'nbrealertemalade', r'nbrealertemaladesignale'),
    'alertes_deces': (r'nbrealertemort', None),
    'notif_malades': (r'nbrealertemaladesignale', None),
    'notif_deces': (r'nbrealertedecesignale', None),
    'investiguees': (r'investigue', None),
    'referes': (r'fosa', r'fosaarri'),
    'arrives': (r'fosaarri', None),
    'transferes_cte': (r'malade_cte', None),
    'hommes': (r'hommesensib', r'hommesensibvacc'),
    'femmes': (r'femmesensib', r'femmesensibvacc'),
    'garcons': (r'garsonsensib', None),
    'filles': (r'fillesensib', None),
    'reticences': (r'reticence', r'reticenceleve'),
    'reticences_levees': (r'reticenceleve', None),
    'vaccines': (r'totalvaccin', r'totalvaccinsensib'),
}
SEXES = ('femmes', 'hommes', 'filles', 'garcons')
# chiffres comparés pour reconnaître un rapport répété
SIGNATURE = ['alertes', 'notifiees', 'investiguees', 'referes', 'arrives', 'sensibilises', 'contacts_suivis',
             'contacts_vus', 'contacts_signes', 'reticences', 'reticences_levees', 'reco_prevus', 'reco_travail']


def lire_export(chemin: str | Path) -> pd.DataFrame:
    """Export Excel d'Ona (feuille « data »), tel que téléchargé."""
    return pd.read_excel(chemin, sheet_name=FEUILLE)


def colonnes_par_indicateur(brut: pd.DataFrame) -> dict[str, list[str]]:
    out = {k: [] for k in MOTIFS}
    for c in brut.columns:
        if '/' not in c or c.split('/')[0] in GROUPES_NON_ACTIVITE:
            continue
        champ = c.split('/')[-1]
        for k, (motif, exclu) in MOTIFS.items():
            if re.match(motif, champ) and not (exclu and re.match(exclu, champ)):
                out[k].append(c)
    vides = [k for k, v in out.items() if not v]
    if vides:
        raise ValueError(f'Export ONA : champs introuvables pour {vides} (le formulaire a-t-il changé ?)')
    return out


def groupes_activite(brut: pd.DataFrame) -> list[str]:
    return sorted({c.split('/')[0] for c in brut.columns if '/' in c and c.split('/')[0].startswith('group')
                   and c.split('/')[0] not in GROUPES_NON_ACTIVITE})


def appliquer_corrections(brut: pd.DataFrame, corr: pd.DataFrame) -> tuple[pd.DataFrame, pd.DataFrame]:
    """Corrige les valeurs erronées connues ; renvoie l'export corrigé et le journal des corrections."""
    brut = brut.copy()
    journal = []
    for _, c in corr.iterrows():
        ligne = dict(uuid=c.uuid, champ=c.champ, zone=c.zone, aire=c.aire, date=c.date, motif=c.motif,
                     valeur_saisie=c.valeur_saisie, valeur_corrigee=c.valeur_corrigee)
        if c.champ not in brut.columns:
            journal.append({**ligne, 'statut': "champ absent de l'export"})
            continue
        m = brut['_uuid'] == c.uuid
        if not m.any():
            journal.append({**ligne, 'statut': "rapport absent de l'export (hors période ou supprimé)"})
            continue
        v = float(pd.to_numeric(brut.loc[m, c.champ], errors='coerce').fillna(0).iloc[0])
        if v == c.valeur_saisie:
            brut.loc[m, c.champ] = c.valeur_corrigee
            statut = 'appliquée'
        elif v == c.valeur_corrigee:
            statut = 'déjà corrigée dans ONA'
        else:
            statut = f'non appliquée : valeur actuelle {v:g}, à revoir'
        journal.append({**ligne, 'statut': statut})
    return brut, pd.DataFrame(journal)


def normaliser(brut: pd.DataFrame, zones: pd.DataFrame) -> pd.DataFrame:
    """Une ligne par rapport, avec les indicateurs additionnés sur les 22 groupes d'activité."""
    cols = colonnes_par_indicateur(brut)
    zero = pd.Series(0.0, index=brut.index)

    def num(c):
        return pd.to_numeric(brut[c], errors='coerce').fillna(0) if c in brut.columns else zero

    def texte(c):
        return brut[c].where(brut[c].notna(), '').astype(str).str.strip().str.lower()

    R = pd.DataFrame({
        'uuid': brut['_uuid'],
        'soumission': pd.to_datetime(brut['_submission_time'], errors='coerce'),
        'date': pd.to_datetime(brut['groupInfogen/datedebut'].astype(str).str[:10], errors='coerce'),
        'date_fin': pd.to_datetime(brut['groupInfogen/datefin'].astype(str).str[:10], errors='coerce'),
        'ip': texte('partenaireimpl'),
        'code_zs': texte('groupInfogen/Zonesante'),
        'aire': texte('groupInfogen/airesante'),
    })
    for k, cs in cols.items():
        R[k] = sum((num(c) for c in cs), zero)
    R['alertes'] = R.alertes_malades + R.alertes_deces
    R['notifiees'] = R.notif_malades + R.notif_deces
    R['sensibilises'] = sum(R[s] for s in SEXES)
    for g in groupes_activite(brut):
        cs = [c for k in SEXES for c in cols[k] if c.startswith(g + '/')]
        R['canal:' + g] = sum((num(c) for c in cs), zero)
    R['poe_sensibilises'] = R.get('canal:groupesitepoe', zero)
    R['contacts_suivis'] = num('groupecontact/totalsuivi')
    R['contacts_vus'] = num('groupecontact/totalvu')
    R['contacts_signes'] = num('groupecontact/totalsigne')
    R['reco_prevus'] = num('groupInfogen/nbrereco')
    R['reco_travail'] = num('groupInfogen/nbrerecotrava')
    R['swabs'] = num('swab')
    R['eds'] = num('eds')
    z = zones.set_index('code_ona')
    R['zone'] = R.code_zs.map(z.zone)
    R['province'] = R.code_zs.map(z.province)
    R['partenaire'] = R.code_zs.map(z.sous_partenaire)
    return R


def selectionner(R: pd.DataFrame, debut, fin, parametres: dict) -> pd.DataFrame:
    """Rapports de la période, des partenaires retenus et des zones CGPP."""
    debut, fin = pd.Timestamp(debut), pd.Timestamp(fin)
    m = (R.date.between(debut, fin) & R.ip.isin(parametres['partenaires_ona']) & R.zone.notna()
         & (R.date >= pd.Timestamp(parametres['debut_donnees_ona'])))
    return R[m].copy()


def dedoublonner(S: pd.DataFrame) -> tuple[pd.DataFrame, pd.DataFrame]:
    """Garde le dernier envoi d'un rapport répété avec les mêmes chiffres (même zone, aire et jour)."""
    S = S.sort_values('soumission', kind='stable')
    dup = S.duplicated(['code_zs', 'aire', 'date'] + SIGNATURE, keep='last')
    return S[~dup].copy(), S[dup].copy()


def preparer(chemin_export, debut, fin, zones, corrections, parametres, brut=None):
    """Chaîne complète pour une période : export -> corrections -> sélection -> doublons."""
    brut = lire_export(chemin_export) if brut is None else brut
    brut_corr, journal = appliquer_corrections(brut, corrections)
    R = normaliser(brut_corr, zones)
    S, doublons = dedoublonner(selectionner(R, debut, fin, parametres))
    return dict(rapports=S, doublons=doublons, corrections=journal, tous=R,
                export=str(chemin_export), date_export=R.soumission.max())


def _pct(a, b):
    return round(100 * a / b, 1) if b else np.nan


def synthese(S: pd.DataFrame, zones: pd.DataFrame) -> dict:
    """Chiffres clés de la période (tableau « Key figures » du Weekly Update)."""
    avec_cas = set(zones.loc[zones.cas_confirmes, 'zone'])
    C = S[S.zone.isin(avec_cas)]
    t = dict(rapports=len(S), aires=int(S[['code_zs', 'aire']].drop_duplicates().shape[0]), zones=int(S.zone.nunique()),
             alertes_detectees=S.alertes.sum(), dont_deces=S.alertes_deces.sum(), alertes_notifiees=S.notifiees.sum(),
             alertes_investiguees=S.investiguees.sum(), referes=S.referes.sum(), arrives=S.arrives.sum(),
             transferes_cte=S.transferes_cte.sum(), contacts_suivis=C.contacts_suivis.sum(), contacts_vus=C.contacts_vus.sum(),
             contacts_signes=C.contacts_signes.sum(), personnes_touchees=S.sensibilises.sum(),
             voyageurs_poe=S.poe_sensibilises.sum(), reticences=S.reticences.sum(), reticences_levees=S.reticences_levees.sum(),
             eds=S.eds.sum(), swabs=S.swabs.sum(), vaccines=S.vaccines.sum())
    t = {k: int(v) for k, v in t.items()}
    t.update(pct_notifiees=_pct(t['alertes_notifiees'], t['alertes_detectees']),
             pct_investiguees=_pct(t['alertes_investiguees'], t['alertes_detectees']),
             pct_arrives=_pct(t['arrives'], t['referes']), pct_contacts_vus=_pct(t['contacts_vus'], t['contacts_suivis']),
             pct_reticences_levees=_pct(t['reticences_levees'], t['reticences']))
    return t


def dernier_par_aire_jour(S: pd.DataFrame) -> pd.DataFrame:
    return S.sort_values(['date', 'soumission']).groupby(['code_zs', 'aire', 'date'], as_index=False).last()


def stock_contacts(S: pd.DataFrame, zones: pd.DataFrame) -> pd.DataFrame:
    """Contacts listés et vus selon le dernier rapport avec des contacts de chaque aire (méthode du SitRep)."""
    avec_cas = set(zones.loc[zones.cas_confirmes, 'zone'])
    c = S[(S.contacts_suivis > 0) & S.zone.isin(avec_cas)].sort_values(['date', 'soumission'])
    d = c.groupby(['zone', 'aire']).last().reset_index()
    return d.groupby('zone').agg(sous_suivi=('contacts_suivis', 'sum'), vus=('contacts_vus', 'sum'),
                                 date_dernier_rapport=('date', 'max')).reset_index()


def par_zone(S: pd.DataFrame, zones: pd.DataFrame) -> pd.DataFrame:
    """Tableau par zone de santé (ordre de zones.csv), avec une ligne Total."""
    g = S.groupby('zone')
    t = pd.DataFrame({
        'rapports': g.size(), 'aires': g.aire.nunique(), 'alertes_detectees': g.alertes.sum(), 'dont_deces': g.alertes_deces.sum(),
        'alertes_notifiees': g.notifiees.sum(), 'alertes_investiguees': g.investiguees.sum(), 'referes': g.referes.sum(),
        'arrives': g.arrives.sum(), 'transferes_cte': g.transferes_cte.sum(), 'femmes': g.femmes.sum(), 'hommes': g.hommes.sum(),
        'filles': g.filles.sum(), 'garcons': g.garcons.sum(), 'sensibilises': g.sensibilises.sum(),
        'voyageurs_poe': g.poe_sensibilises.sum(), 'contacts_suivis': g.contacts_suivis.sum(), 'contacts_vus': g.contacts_vus.sum(),
        'contacts_signes': g.contacts_signes.sum(), 'reticences': g.reticences.sum(), 'reticences_levees': g.reticences_levees.sum(),
        'eds': g.eds.sum(), 'swabs': g.swabs.sum(), 'vaccines': g.vaccines.sum()})
    r = dernier_par_aire_jour(S).groupby('zone').agg(reco_prevus=('reco_prevus', 'sum'), reco_travail=('reco_travail', 'sum'))
    t = t.join(r)
    sc = stock_contacts(S, zones).set_index('zone')
    t = t.join(sc[['sous_suivi', 'vus']].rename(columns={'sous_suivi': 'contacts_sous_suivi_stock', 'vus': 'contacts_vus_stock'}))
    sans_cas = set(zones.loc[~zones.cas_confirmes, 'zone'])
    t.loc[t.index.isin(sans_cas), ['contacts_suivis', 'contacts_vus', 'contacts_signes']] = np.nan
    ordre = [z for z in zones.zone if z in t.index]
    t = t.loc[ordre]
    info = zones.set_index('zone').loc[ordre, ['province', 'sous_partenaire']]
    t = info.join(t)
    tot = t.drop(columns=['province', 'sous_partenaire']).sum(numeric_only=True, min_count=1)
    t.loc['Total'] = tot
    t.loc['Total', ['province', 'sous_partenaire']] = ''
    t['pct_notifiees'] = [_pct(a, b) for a, b in zip(t.alertes_notifiees, t.alertes_detectees)]
    t['pct_investiguees'] = [_pct(a, b) for a, b in zip(t.alertes_investiguees, t.alertes_detectees)]
    t['pct_arrives'] = [_pct(a, b) for a, b in zip(t.arrives, t.referes)]
    t['pct_contacts_vus'] = [_pct(a, b) for a, b in zip(t.contacts_vus, t.contacts_suivis)]
    t['pct_reco_travail'] = [_pct(a, b) for a, b in zip(t.reco_travail, t.reco_prevus)]
    t.index.name = 'zone'
    return t.reset_index()


def par_canal(S: pd.DataFrame, parametres: dict) -> pd.DataFrame:
    """Personnes sensibilisées par canal (regroupement du Weekly Update) et par partenaire."""
    lignes = []
    for libelle, groupes in parametres['canaux_wu'].items():
        cs = [f'canal:{g}' for g in groupes if f'canal:{g}' in S.columns]
        v = S[cs].sum(axis=1) if cs else pd.Series(0, index=S.index)
        lignes.append({'canal': libelle, **v.groupby(S.partenaire).sum().to_dict()})
    t = pd.DataFrame(lignes).fillna(0)
    for ip in ('ADRA', 'IMC', 'WVI'):
        if ip not in t.columns:
            t[ip] = 0
    t = t[['canal', 'ADRA', 'IMC', 'WVI']]
    t['total'] = t[['ADRA', 'IMC', 'WVI']].sum(axis=1)
    t = t.sort_values('total', ascending=False, kind='stable')
    tot = t[['ADRA', 'IMC', 'WVI', 'total']].sum()
    t.loc[len(t)] = ['TOTAL', *tot.values]
    t['pct_total'] = (100 * t.total / tot.total).round(1) if tot.total else np.nan
    return t.reset_index(drop=True)


def poe_par_site(S: pd.DataFrame) -> pd.DataFrame:
    """Voyageurs sensibilisés aux sites PoE/PoC saisis dans ONA (le nom du site est l'aire de santé)."""
    p = S[S.poe_sensibilises > 0]
    return (p.groupby(['partenaire', 'zone', 'aire']).agg(voyageurs=('poe_sensibilises', 'sum'), jours=('date', 'nunique'))
            .reset_index().sort_values('voyageurs', ascending=False))


def deces_par_zone(S: pd.DataFrame, zones: pd.DataFrame) -> dict[str, int]:
    """Alertes décès détectées par zone (colonne « # Death alerts received » du Fortnightly)."""
    d = S.groupby('zone').alertes_deces.sum()
    return {z: int(d.get(z, 0)) for z in zones.zone}


def anomalies(S: pd.DataFrame, parametres: dict, date_export=None) -> pd.DataFrame:
    """Contrôles qualité rapport par rapport ; chaque ligne est un rapport à vérifier avec le partenaire."""
    s = parametres.get('seuils_anomalies', {})
    regles = [
        ('Alertes notifiées supérieures aux alertes détectées', S.notifiees > S.alertes),
        ('Alertes investiguées supérieures aux alertes détectées', S.investiguees > S.alertes),
        ('Personnes arrivées à la FOSA supérieures aux personnes référées', S.arrives > S.referes),
        ('Contacts vus supérieurs aux contacts suivis', S.contacts_vus > S.contacts_suivis),
        ('Contacts avec signes supérieurs aux contacts suivis', S.contacts_signes > S.contacts_suivis),
        ('ReCo ayant travaillé supérieurs aux ReCo prévus', S.reco_travail > S.reco_prevus),
        (f"Plus de {s.get('alertes_par_rapport', 100)} alertes dans un seul rapport", S.alertes > s.get('alertes_par_rapport', 100)),
        (f"Plus de {s.get('contacts_signes_par_rapport', 50)} contacts avec signes dans un seul rapport",
         S.contacts_signes > s.get('contacts_signes_par_rapport', 50)),
        ('Date de fin antérieure à la date de début', S.date_fin < S.date),
        ('Rapport saisi plus de 2 jours après la date de l\'activité', (S.soumission.dt.normalize() - S.date).dt.days > 2),
    ]
    if date_export is not None:
        regles.append(("Date d'activité postérieure à l'export", S.date > pd.Timestamp(date_export).normalize()))
    garde = ['zone', 'aire', 'date', 'soumission', 'uuid', 'alertes', 'notifiees', 'investiguees', 'referes', 'arrives',
             'contacts_suivis', 'contacts_vus', 'contacts_signes', 'reco_prevus', 'reco_travail']
    out = [S.loc[m, garde].assign(controle=nom) for nom, m in regles if m.any()]
    return pd.concat(out, ignore_index=True)[['controle'] + garde] if out else pd.DataFrame(columns=['controle'] + garde)
