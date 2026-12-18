"""Tableaux du Weekly Update : semaine courante comparée à la précédente (ONA), SitRep, PoE/PoC.

Les deux semaines sont recalculées à partir du MÊME export ONA (le plus récent), pour que les rapports arrivés en
retard soient comptés de la même façon des deux côtés.
"""
from __future__ import annotations

import numpy as np
import pandas as pd

from . import ona, pnhf, sitrep

LIBELLES = [  # (clé de synthese(), libellé du Weekly Update)
    ('rapports', 'ONA reports counted'), ('alertes_detectees', 'Community alerts detected'),
    ('alertes_notifiees', 'Alerts notified'), ('alertes_investiguees', 'Alerts investigated'),
    ('referes', 'Persons referred to a health facility'), ('arrives', 'Referred persons who arrived'),
    ('contacts_suivis', 'Contacts followed (daily follow-ups)'), ('contacts_vus', 'Contacts seen'),
    ('contacts_signes', 'Contacts with signs'), ('personnes_touchees', 'People reached (all activities)'),
    ('voyageurs_poe', 'Travellers sensitized at PoE/PoC'), ('reticences', 'Concerns / rumours declared'),
    ('eds', 'Safe and dignified burials (EDS)'), ('swabs', 'Samples collected (swabs)'), ('vaccines', 'People vaccinated')]
TAUX = [('pct_notifiees', 'Alerts notified (% of detected)'), ('pct_investiguees', 'Alerts investigated (% of detected)'),
        ('pct_arrives', 'Referred persons who arrived (%)'), ('pct_contacts_vus', 'Contacts seen (% of followed)'),
        ('pct_reticences_levees', 'Concerns addressed (% of declared)')]


def _var(a, b):
    return f'{100 * (a - b) / b:+.0f}%' if b else 'n/a'


def tableaux(export, fin, zones, corrections, parametres, sitrep_courant=None, sitrep_precedent=None, pnhf_fichier=None,
             sites_pnhf=None) -> tuple[dict, dict]:
    fin = pd.Timestamp(fin)
    debut = fin - pd.Timedelta(days=6)
    brut = ona.lire_export(export)
    cour = ona.preparer(export, debut, fin, zones, corrections, parametres, brut=brut)
    prec = ona.preparer(export, debut - pd.Timedelta(days=7), debut - pd.Timedelta(days=1), zones, corrections, parametres, brut=brut)
    sc, sp = ona.synthese(cour['rapports'], zones), ona.synthese(prec['rapports'], zones)
    ew, ewp = debut.isocalendar().week, (debut - pd.Timedelta(days=7)).isocalendar().week
    T = {}
    T['Chiffres_cles'] = pd.DataFrame(
        [dict(indicateur=l, **{f'EW {ew}': sc[k], f'EW {ewp}': sp[k], 'variation': _var(sc[k], sp[k])}) for k, l in LIBELLES]
        + [dict(indicateur=l, **{f'EW {ew}': sc[k], f'EW {ewp}': sp[k],
                                 'variation': f'{sc[k] - sp[k]:+.1f} pts' if not (np.isnan(sc[k]) or np.isnan(sp[k])) else 'n/a'})
           for k, l in TAUX], dtype=object)
    pz, pzp = ona.par_zone(cour['rapports'], zones), ona.par_zone(prec['rapports'], zones).set_index('zone')
    a = pz[['zone', 'province', 'sous_partenaire', 'rapports', 'alertes_detectees', 'alertes_notifiees', 'pct_notifiees',
            'alertes_investiguees', 'pct_investiguees', 'referes', 'pct_arrives']].copy()
    a.insert(5, 'vs_semaine_precedente', [_var(r.alertes_detectees, pzp.alertes_detectees.get(r.zone, 0)) for r in a.itertuples()])
    T['Alertes_par_zone'] = a
    c = pz[pz.contacts_suivis.notna()][['zone', 'province', 'sous_partenaire', 'contacts_sous_suivi_stock', 'contacts_vus_stock',
                                        'contacts_suivis', 'contacts_vus', 'pct_contacts_vus', 'contacts_signes']].copy()
    c['pct_vus_semaine_precedente'] = [pzp.pct_contacts_vus.get(z, np.nan) for z in c.zone]
    T['Contacts_par_zone'] = c
    r = pz[['zone', 'sous_partenaire', 'femmes', 'hommes', 'filles', 'garcons', 'sensibilises']].copy()
    r['pct_femmes_filles'] = (100 * (r.femmes + r.filles) / r.sensibilises).round(0)
    r['pct_enfants'] = (100 * (r.filles + r.garcons) / r.sensibilises).round(0)
    T['RCCE_par_zone'] = r
    can, canp = ona.par_canal(cour['rapports'], parametres), ona.par_canal(prec['rapports'], parametres).set_index('canal')
    can['vs_semaine_precedente'] = [_var(x.total, canp.total.get(x.canal, 0)) for x in can.itertuples()]
    T['Canaux'] = can
    T['Reticences'] = pd.DataFrame({'zone': pz.zone, 'declarees': pz.reticences, 'levees': pz.reticences_levees,
                                    'pct_levees': (100 * pz.reticences_levees / pz.reticences.replace(0, np.nan)).round(0),
                                    'declarees_semaine_precedente': [pzp.reticences.get(z, np.nan) for z in pz.zone]})
    rc = pz[pz.zone != 'Total'].groupby('sous_partenaire')[['reco_prevus', 'reco_travail']].sum()
    rc.loc['Total'] = rc.sum()
    rc['pct_travail'] = (100 * rc.reco_travail / rc.reco_prevus).round(1)
    T['ReCo'] = rc.reset_index()
    T['PoE_ONA'] = ona.poe_par_site(cour['rapports'])
    T['Anomalies_ONA'] = ona.anomalies(cour['rapports'], parametres, cour['date_export'])
    T['Corrections_ONA'] = cour['corrections']
    T['Doublons_ONA'] = cour['doublons'][['zone', 'aire', 'date', 'soumission', 'uuid']]
    if sitrep_courant:
        s = sitrep.charger(sitrep_courant)
        p = sitrep.charger(sitrep_precedent) if sitrep_precedent else None
        T['SitRep_national'] = sitrep.national(s, p)
        T['SitRep_zones_CGPP'] = sitrep.zones_cgpp(s, zones, p)
        T['SitRep_controles'] = s['controles']
    if pnhf_fichier and sites_pnhf:
        W = pnhf.series(pnhf.lire(pnhf_fichier, parametres.get('pnhf_debut_historique', '2026-06-01')))
        T['PNHF_couverture'] = pnhf.couverture(W, sites_pnhf, debut, fin)
    info = dict(semaine=f'EW {ew}', debut=str(debut.date()), fin=str(fin.date()), export=str(export),
                date_export=str(cour['date_export']), synthese=sc, synthese_precedente=sp)
    return T, info
