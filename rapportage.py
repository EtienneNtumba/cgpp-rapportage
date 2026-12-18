"""Chaîne de rapportage CGPP : une commande par étape.

  python rapportage.py ona         --export FICHE_ONA.xlsx --debut 2026-12-07 --fin 2026-12-13
  python rapportage.py pnhf        --fichier MOBILITE_PNHF.xlsx --debut 2026-11-23 --fin 2026-12-06 [--estimer]
  python rapportage.py sitrep      --pdf SitRep_N212.pdf
  python rapportage.py semaine     --export FICHE_ONA.xlsx --fin 2026-12-13 --sitrep SitRep_N212.pdf [--sitrep-precedent ...]
  python rapportage.py fortnightly --modele MODELE_VIERGE.xlsx --export FICHE_ONA.xlsx --pnhf MOBILITE_PNHF.xlsx
                                   --debut 2026-11-23 --manuel entrees/manuel_10.json [--pnhf-mode estime|observe]
  python rapportage.py verifier    --fichier "sorties/CGPP_BVD Fortnightly #10.xlsx" --export ... --pnhf ...
                                   --debut 2026-11-23 --manuel entrees/manuel_10.json

Les résultats vont dans sorties/ (option --sortie pour un autre nom). Configuration : dossier config/.
"""
from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path

import pandas as pd

ICI = Path(__file__).resolve().parent
sys.path.insert(0, str(ICI))
from cgpp import config, fortnightly, ona, pnhf, semaine, sitrep, verifier  # noqa: E402
from cgpp.sortie import ecrire  # noqa: E402

SORTIES = ICI / 'sorties'


def _f(n):
    return f'{n:,.0f}'.replace(',', ' ') if isinstance(n, (int, float)) and not pd.isna(n) else str(n)


def cmd_ona(a):
    Z, C, P = config.zones(a.config), config.corrections(a.config), config.parametres(a.config)
    r = ona.preparer(a.export, a.debut, a.fin, Z, C, P)
    S = r['rapports']
    s = ona.synthese(S, Z)
    sortie = a.sortie or SORTIES / f'ona_{a.debut}_{a.fin}.xlsx'
    garder = [c for c in S.columns if not c.startswith('canal:')]
    ecrire(sortie, {'Synthese': pd.DataFrame([dict(indicateur=k, valeur=v) for k, v in s.items()]),
                    'Par_zone': ona.par_zone(S, Z), 'Par_canal': ona.par_canal(S, P), 'PoE_ONA': ona.poe_par_site(S),
                    'Deces_par_zone': pd.DataFrame(list(ona.deces_par_zone(S, Z).items()), columns=['zone', 'alertes_deces']),
                    'Corrections': r['corrections'], 'Doublons': r['doublons'][['zone', 'aire', 'date', 'soumission', 'uuid']],
                    'Anomalies': ona.anomalies(S, P, r['date_export']), 'Rapports': S[garder]},
           notes={'Synthese': f'Source : base ONA CGPP, du {a.debut} au {a.fin} (export du {r["date_export"]:%d/%m/%Y %H:%M}).'})
    print(f'{s["rapports"]} rapports ({len(r["doublons"])} doublons écartés), {s["alertes_detectees"]} alertes détectées, '
          f'{s["alertes_notifiees"]} notifiées, {s["personnes_touchees"]} personnes touchées. Corrections : '
          f'{r["corrections"].statut.value_counts().to_dict()}')
    print(f'-> {sortie}')


def cmd_pnhf(a):
    P = config.parametres(a.config)
    L = pnhf.lire(a.fichier, P.get('pnhf_debut_historique', '2026-06-01'))
    W = pnhf.series(L)
    sites = a.sites.split(',') if a.sites else list(config.sites(a.config).query('source == "PNHF"').cle)
    feuilles = {'Couverture': pnhf.couverture(W, sites, a.debut, a.fin),
                'Lignes_ecartees': L[L.statut != 'retenue'][['ligne_excel', 'date', 'zone', 'site', 'depistes', 'statut']],
                'Journalier': W.loc[a.debut:a.fin, [s for s in sites if s in W]].reset_index(names='date')}
    if a.estimer:
        E, meta = pnhf.estimer(W, sites, a.debut, a.fin)
        feuilles['Estimation'] = E
        feuilles['Methode'] = pd.DataFrame([dict(parametre=k, valeur=str(v)) for k, v in meta.items()])
        print(E[['site', 'observe', 'estime', 'total', 'bas', 'haut']].to_string(index=False))
        print({k: meta[k] for k in ('n', 'erreur_abs_moyenne', 'q10', 'q90') if k in meta})
    else:
        print(feuilles['Couverture'].to_string(index=False))
    sortie = a.sortie or SORTIES / f'pnhf_{a.debut}_{a.fin}.xlsx'
    ecrire(sortie, feuilles)
    print(f'{(L.statut != "retenue").sum()} lignes écartées ({L[L.statut != "retenue"].statut.value_counts().to_dict()}) -> {sortie}')


def cmd_sitrep(a):
    s = sitrep.lire(a.pdf)
    sortie = a.sortie or SORTIES / f'sitrep_{s["numero"]}.xlsx'
    sitrep.ecrire_excel(s, sortie)
    c = s['controles']
    print(f'SitRep {s["numero"]} (données du {s["date_rapportage"]:%d/%m/%Y}) : {len(s["tableau1"])} lignes au tableau 1, '
          f'{len(s["tableau2"])} au tableau 2 ; contrôles {c.statut.value_counts().to_dict()}')
    for _, r in c[c.statut != 'OK'].iterrows():
        print(f'  ÉCART : {r.controle} (calculé {r.calcule}, publié {r.publie}) : vérifier le PDF, corriger l\'Excel si mal lu')
    print(sitrep.zones_cgpp(s, config.zones(a.config))[['zone', 'cas', 'nouveaux_24h', 'deces', 'letalite_pct']].to_string(index=False))
    print(f'-> {sortie}')


def cmd_semaine(a):
    Z, C, P = config.zones(a.config), config.corrections(a.config), config.parametres(a.config)
    sites = list(config.sites(a.config).query('source == "PNHF"').cle)
    T, info = semaine.tableaux(a.export, a.fin, Z, C, P, a.sitrep, a.sitrep_precedent, a.pnhf, sites)
    sortie = a.sortie or SORTIES / f'tableaux_semaine_{info["fin"]}.xlsx'
    ecrire(sortie, T, notes={'Chiffres_cles': f'Source : base ONA CGPP, export du {info["date_export"][:16]} ; les deux semaines '
                                              f'sont recalculées à partir de cet export.'})
    print(T['Chiffres_cles'].to_string(index=False))
    print(f'-> {sortie}')


def _entrees_fortnightly(a, Z, S, C, P):
    debut = pd.Timestamp(a.debut)
    libelle, numero, fin = fortnightly.periode(debut, P['data_call_reference'])
    man = json.loads(Path(a.manuel).read_text(encoding='utf-8')) if a.manuel else {}
    r = ona.preparer(a.export, debut, fin, Z, C, P)
    deces = ona.deces_par_zone(r['rapports'], Z)
    cles = list(S.loc[S.source == 'PNHF', 'cle'])
    pn = {}
    if cles:
        W = pnhf.series(pnhf.lire(a.pnhf, P.get('pnhf_debut_historique', '2026-06-01')))
        cv = pnhf.couverture(W, cles, debut, fin)
        print(cv.to_string(index=False))
        avec = list(cv.loc[cv.jours_observes > 0, 'site'])
        for s in cv.loc[cv.jours_observes == 0, 'site']:
            print(f'  ATTENTION : aucun jour PNHF pour {s} sur la période : cellule laissée vide')
        if a.pnhf_mode == 'estime' and avec:
            E, meta = pnhf.estimer(W, avec, debut, fin)
            pn = dict(zip(E.site, E.total))
            print(E[['site', 'observe', 'estime', 'total', 'bas', 'haut']].to_string(index=False))
        else:
            pn = dict(zip(avec, cv.set_index('site').loc[avec, 'observe']))
    mudz = int(r['rapports'].loc[r['rapports'].zone == 'Lita', 'poe_sensibilises'].sum())
    poe = []
    for s in S.itertuples():
        m = man.get('sites', {}).get(s.site)
        if m is not None:
            v, src = (m['valeur'], m.get('source', 'saisie manuelle')) if isinstance(m, dict) else (m, 'saisie manuelle')
        elif s.source == 'PNHF':
            v, src = (int(pn[s.cle]), f'PNHF ({a.pnhf_mode})') if s.cle in pn else (None, 'PNHF : aucun jour sur la période')
        elif s.source == 'ONA':
            v, src = mudz, 'ONA, voyageurs sensibilisés au site'
        else:
            v, src = None, 'aucune donnée : cellule laissée vide'
        poe.append(dict(sous_partenaire=s.sous_partenaire, province=s.province, zone=s.zone, site=s.site, type=s.type,
                        valeur=None if v is None else int(v), source=src))
    return debut, numero, deces, poe, man, r


def cmd_fortnightly(a):
    Z, S, C, P = config.zones(a.config), config.sites(a.config), config.corrections(a.config), config.parametres(a.config)
    debut, numero, deces, poe, man, r = _entrees_fortnightly(a, Z, S, C, P)
    sortie = a.sortie or SORTIES / f'CGPP_BVD Fortnightly #{numero}.xlsx'
    v = fortnightly.remplir(a.modele, sortie, debut, Z, deces, poe, P['partenaire_fortnightly'], P['data_call_reference'])
    print(f"Data Call #{v['numero']} ({v['periode']}) : alertes décès {v['summary']['L10']}, ReCo actifs {v['summary']['L4']}, "
          f"PoE/PoC {v['summary']['I10']} sites, dépistés {_f(v['summary']['T13'])} (POE {_f(v['summary']['T11'])}, POC {_f(v['summary']['T12'])})")
    for p in poe:
        print(f"  {p['site']:16s} {_f(p['valeur']) if p['valeur'] is not None else 'vide':>10s}  {p['source']}")
    print(f'-> {sortie}')
    if not a.sans_verification:
        ch = verifier.verifier(sortie, a.export, a.pnhf, debut, Z, S, C, P, man, a.pnhf_mode)
        print(f'Vérification indépendante : {ch.ok} contrôles OK, {len(ch.echecs)} échecs')
        for e in ch.echecs:
            print('  ÉCHEC', e)
        if ch.echecs:
            sys.exit(1)


def cmd_verifier(a):
    Z, S, C, P = config.zones(a.config), config.sites(a.config), config.corrections(a.config), config.parametres(a.config)
    man = json.loads(Path(a.manuel).read_text(encoding='utf-8')) if a.manuel else {}
    ch = verifier.verifier(a.fichier, a.export, a.pnhf, a.debut, Z, S, C, P, man, a.pnhf_mode)
    print(f'{ch.ok} contrôles OK, {len(ch.echecs)} échecs')
    for e in ch.echecs:
        print('  ÉCHEC', e)
    print('Recalculé :', ch.detail['deces'], '| Mudzibala (ONA)', ch.detail['mudzibala_ona'])
    sys.exit(1 if ch.echecs else 0)


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument('--config', default=None, help='dossier de configuration (défaut : config/)')
    sp = ap.add_subparsers(dest='commande', required=True)
    p = sp.add_parser('ona', help='indicateurs ONA d\'une période')
    p.add_argument('--export', required=True); p.add_argument('--debut', required=True); p.add_argument('--fin', required=True)
    p.add_argument('--sortie'); p.set_defaults(f=cmd_ona)
    p = sp.add_parser('pnhf', help='mobilité PNHF : couverture et estimation des jours manquants')
    p.add_argument('--fichier', required=True); p.add_argument('--debut', required=True); p.add_argument('--fin', required=True)
    p.add_argument('--estimer', action='store_true'); p.add_argument('--sites', help='sites PNHF séparés par des virgules')
    p.add_argument('--sortie'); p.set_defaults(f=cmd_pnhf)
    p = sp.add_parser('sitrep', help='tableaux 1 et 2 du SitRep national + contrôles')
    p.add_argument('--pdf', required=True); p.add_argument('--sortie'); p.set_defaults(f=cmd_sitrep)
    p = sp.add_parser('semaine', help='tableaux du Weekly Update (semaine qui finit le --fin)')
    p.add_argument('--export', required=True); p.add_argument('--fin', required=True)
    p.add_argument('--sitrep'); p.add_argument('--sitrep-precedent'); p.add_argument('--pnhf'); p.add_argument('--sortie')
    p.set_defaults(f=cmd_semaine)
    for nom, f in (('fortnightly', cmd_fortnightly), ('verifier', cmd_verifier)):
        p = sp.add_parser(nom, help='remplir le Fortnightly' if nom == 'fortnightly' else 'contrôler un Fortnightly rempli')
        if nom == 'fortnightly':
            p.add_argument('--modele', required=True, help='modèle VIERGE du Data Call')
            p.add_argument('--sortie'); p.add_argument('--sans-verification', action='store_true')
        else:
            p.add_argument('--fichier', required=True)
        p.add_argument('--export', required=True); p.add_argument('--pnhf', required=True); p.add_argument('--debut', required=True)
        p.add_argument('--manuel', help='valeurs saisies à la main (JSON)')
        p.add_argument('--pnhf-mode', choices=['estime', 'observe'], default='estime')
        p.set_defaults(f=f)
    a = ap.parse_args(argv)
    a.config = Path(a.config) if a.config else None
    a.f(a)


if __name__ == '__main__':
    main()
