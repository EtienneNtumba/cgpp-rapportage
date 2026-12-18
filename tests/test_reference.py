"""Test de référence : les scripts doivent retrouver les chiffres déjà publiés.

  python tests/test_reference.py --export-14 FICHE_2026_12_14.xlsx --export-07 FICHE_2026_12_07.xlsx
                                 --pnhf MOBILITE_PNHF.xlsx --sitrep-212 SitRep_N212.pdf --modele MODELE_VIERGE.xlsx
                                 [--fortnightly-10 "CGPP_BVD Fortnightly #10.xlsx"]

Chiffres attendus : Weekly Update du 14 décembre 2026 (EW 50 et EW 49), Fortnightly #10 livré le 9 décembre 2026.
À relancer après toute modification d'un script : si un chiffre change, le test dit lequel.
"""
import argparse
import sys
import tempfile
import zipfile
from pathlib import Path

ICI = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ICI))
from cgpp import config, fortnightly, ona, pnhf, sitrep  # noqa: E402

ATTENDU_ONA = {
    ('2026-12-07', '2026-12-13'): dict(rapports=371, alertes_detectees=1881, alertes_notifiees=1383, alertes_investiguees=604,
                                       referes=1272, arrives=1078, contacts_suivis=14477, contacts_vus=10866, contacts_signes=9,
                                       personnes_touchees=321182, voyageurs_poe=94703, reticences=586, reticences_levees=409,
                                       eds=38, swabs=39, vaccines=154),
    ('2026-11-30', '2026-12-06'): dict(rapports=426, alertes_detectees=1519, alertes_notifiees=1117, alertes_investiguees=522,
                                       referes=1032, arrives=811, contacts_suivis=15764, contacts_vus=12743, contacts_signes=34,
                                       personnes_touchees=350165, voyageurs_poe=117005, reticences=610, eds=46, swabs=55, vaccines=15)}
ATTENDU_PNHF = {'GRANDE BARRIERE': (58871, 56374, 63399), 'PETITE BARRIERE': (249890, 239408, 268900),
                'PORT DE GOMA': (314898, 300055, 341815), 'BUNANGANA': (2409, 2309, 2591), 'KITAGOMA': (6223, 5960, 6701)}
ATTENDU_SITREP = {'Ituri': (14, 8590, 4089), 'Nord-Kivu': (35, 3863, 2212), 'Total': (52, 13210, 6598)}
ATTENDU_ZONES = {'Beni': (1347, 14, 880), 'Katwa': (772, 8, 507), 'Lita': (390, 0, 193), 'Musienene': (218, 0, 110),
                 'Mutwanga': (217, 2, 92), 'Kalunguta': (153, 1, 80), 'Goma': (1, 0, 0), 'Bunia': (2271, 2, 842)}
MANUEL_10 = {'Kasusu': 12206, 'Kalevia': 9929, 'Kisima': 1539}

ok, ko = 0, []


def chk(c, m):
    global ok
    if c:
        ok += 1
    else:
        ko.append(m)


def main():
    ap = argparse.ArgumentParser()
    for a in ('--export-14', '--export-07', '--pnhf', '--sitrep-212', '--modele'):
        ap.add_argument(a, required=True)
    ap.add_argument('--fortnightly-10')
    a = ap.parse_args()
    Z, C, P, S = config.zones(), config.corrections(), config.parametres(), config.sites()
    brut = ona.lire_export(a.export_14)
    for (d, f), att in ATTENDU_ONA.items():
        s = ona.synthese(ona.preparer(a.export_14, d, f, Z, C, P, brut=brut)['rapports'], Z)
        for k, v in att.items():
            chk(s[k] == v, f'ONA {d}..{f} {k} : {s[k]} au lieu de {v}')
    W = pnhf.series(pnhf.lire(a.pnhf))
    E, meta = pnhf.estimer(W, list(ATTENDU_PNHF), '2026-11-23', '2026-12-06')
    for r in E.itertuples():
        chk((r.total, r.bas, r.haut) == ATTENDU_PNHF[r.site], f'PNHF {r.site} : {(r.total, r.bas, r.haut)}')
    chk((meta['n'], meta['q10'], meta['q90'], meta['erreur_abs_moyenne']) == (22, -15.2, 11.0, 8.6), f'PNHF rétrospective {meta}')
    s = sitrep.lire(a.sitrep_212)
    chk(s['numero'] == 212 and (s['controles'].statut == 'OK').all(), 'SitRep 212 : numéro ou contrôles')
    t1 = s['tableau1'].set_index('province')
    for p, v in ATTENDU_SITREP.items():
        chk(tuple(t1.loc[p, ['nouveaux_24h', 'cas', 'deces']]) == v, f'SitRep 212 {p}')
    zc = sitrep.zones_cgpp(s, Z).set_index('zone')
    for zn, v in ATTENDU_ZONES.items():
        chk(tuple(zc.loc[zn, ['cas', 'nouveaux_24h', 'deces']]) == v, f'SitRep 212 zone {zn}')
    r7 = ona.preparer(a.export_07, '2026-11-23', '2026-12-06', Z, C, P)
    deces = ona.deces_par_zone(r7['rapports'], Z)
    chk(sum(deces.values()) == 145, f'#10 alertes décès {sum(deces.values())}')
    tot = dict(zip(E.site, E.total))
    mudz = int(r7['rapports'].loc[r7['rapports'].zone == 'Lita', 'poe_sensibilises'].sum())
    poe = [dict(sous_partenaire=x.sous_partenaire, province=x.province, zone=x.zone, site=x.site, type=x.type,
                valeur=MANUEL_10.get(x.site, tot.get(x.cle, mudz if x.source == 'ONA' else None)), source=x.source)
           for x in S.itertuples()]
    with tempfile.TemporaryDirectory() as t:
        out = Path(t) / 'f10.xlsx'
        v = fortnightly.remplir(a.modele, out, '2026-11-23', Z, deces, poe, P['partenaire_fortnightly'], P['data_call_reference'])
        chk(v['summary']['T13'] == 936663 and v['summary']['L10'] == 145, f"#10 Summary {v['summary']}")
        if a.fortnightly_10:
            A, N = zipfile.ZipFile(a.fortnightly_10), zipfile.ZipFile(out)
            chk(set(A.namelist()) == set(N.namelist()) and all(A.read(n) == N.read(n) for n in A.namelist()),
                '#10 : le fichier reconstruit diffère du fichier livré')
    print(f'{ok} contrôles OK, {len(ko)} échecs')
    for m in ko:
        print('  ÉCHEC', m)
    sys.exit(1 if ko else 0)


if __name__ == '__main__':
    main()
