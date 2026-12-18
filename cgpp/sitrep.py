"""SitRep national MVE (PDF de l'INSP) : tableau 1 (provinces) et tableau 2 (zones de santé), avec contrôles.

Règle : les chiffres du SitRep sont repris tels que publiés. Les contrôles signalent les incohérences internes
(sommes, létalités) pour qu'on les signale en note ; ils ne corrigent jamais une valeur.

Lecture : les mots du PDF sont regroupés en lignes, puis chaque nombre est rangé dans sa colonne d'après sa position
horizontale. Cette méthode marche aussi quand le tableau n'a pas de traits (cas des SitReps de novembre).
Si un contrôle est en ÉCART, ouvrir le fichier Excel produit, comparer au PDF et corriger à la main la valeur mal lue :
la commande « semaine » relit ce fichier Excel, pas le PDF.
"""
from __future__ import annotations

import re
import unicodedata
from pathlib import Path

import numpy as np
import pandas as pd
import pdfplumber

PROVINCES = {'ituri': ('Ituri', 'Ituri'), 'nordkivu': ('Nord-Kivu', 'North Kivu'), 'hautuele': ('Haut-Uélé', 'Haut-Uélé'),
             'tshopo': ('Tshopo', 'Tshopo'), 'sudkivu': ('Sud-Kivu', 'South Kivu'), 'basuele': ('Bas-Uélé', 'Bas-Uélé'),
             'sudubangi': ('Sud-Ubangi', 'South Ubangi'), 'nordubangi': ('Nord-Ubangi', 'North Ubangi')}
MOIS = {m: i for i, m in enumerate(['janvier', 'février', 'mars', 'avril', 'mai', 'juin', 'juillet', 'août', 'septembre',
                                     'octobre', 'novembre', 'décembre'], start=1)}
COLS_T2 = ['cas', 'deces', 'letalite_pct', 'nouveaux_24h', 'deces_communautaires_24h', 'deces_cte_24h', 'deces_24h']


def cle(s) -> str:
    s = unicodedata.normalize('NFKD', str(s or '')).encode('ascii', 'ignore').decode().lower()
    return re.sub(r'[^a-z0-9]', '', s)


def nombre(s):
    """'4 089' -> 4089 ; '47,6%' -> 47.6 ; '' ou 'NA' -> None."""
    if s is None:
        return None
    s = re.sub(r'[\s\u00a0\u202f%]', '', str(s)).replace(',', '.')
    if s in ('', 'NA', 'N/A', 'ND', '-'):
        return None
    try:
        v = float(s)
    except ValueError:
        return None
    return int(v) if v.is_integer() and '.' not in s else v


def _date_fr(texte, etiquette):
    m = re.search(etiquette + r'\s*:\s*(\d{1,2})\s+([a-zéû]+)\s+(\d{4})', texte, re.I)
    if not m or m.group(2).lower() not in MOIS:
        return None
    return pd.Timestamp(int(m.group(3)), MOIS[m.group(2).lower()], int(m.group(1)))


def _lignes(page):
    """Mots de la page regroupés en lignes ; les milliers séparés par une espace ('3 783') sont recollés."""
    mots = sorted(page.extract_words(x_tolerance=1.5, y_tolerance=2), key=lambda w: (w['top'], w['x0']))
    lignes, cur, top = [], [], None
    for w in mots:
        if top is None or abs(w['top'] - top) <= 2.5:
            cur.append(w)
            top = w['top'] if top is None else top
        else:
            lignes.append(sorted(cur, key=lambda w: w['x0']))
            cur, top = [w], w['top']
    if cur:
        lignes.append(sorted(cur, key=lambda w: w['x0']))
    out = []
    for l in lignes:
        fus = []
        for w in l:
            if (fus and re.fullmatch(r'\d{1,3}', fus[-1]['text']) and re.fullmatch(r'\d{3}(,\d+)?%?', w['text'])
                    and w['x0'] - fus[-1]['x1'] < 4.5):
                fus[-1] = dict(fus[-1], text=fus[-1]['text'] + w['text'], x1=w['x1'])
            else:
                fus.append(dict(w))
        out.append(fus)
    return out


EST_NOMBRE = re.compile(r'^(\d+(,\d+)?%|\d+|NA)$')


def lire(pdf: str | Path) -> dict:
    lignes, texte = [], ''
    with pdfplumber.open(pdf) as d:
        for i, p in enumerate(d.pages[:8]):
            if i < 2:
                texte += (p.extract_text() or '') + '\n'
            lignes += [(i + 1, l) for l in _lignes(p)]
    m = re.search(r'SitRep\s*N\s*°?\s*(\d+)', texte)
    numero = int(m.group(1)) if m else None

    # Les lignes sont lues dans l'ordre : d'abord le tableau 1 (province, nouveaux, cas, décès, létalité, zones
    # touchées), puis le tableau 2, de sa première ligne province complète jusqu'à sa ligne Total.
    t1, vus1, cand = [], set(), []
    etat, attente, suite = 't1', '', False

    def joindre(a, b):
        return f'{a}{b}' if a.endswith('-') else f'{a} {b}'.strip()

    for page, l in lignes:
        mots = [w['text'] for w in l]
        j = next((n for n, t in enumerate(mots) if EST_NOMBRE.match(t)), None)
        if j is None:
            # nom de zone sur deux lignes (« Boma » / « Mangbetu », « Makiso- » / « Kisangani ») : les nombres peuvent
            # être sur une ligne à part, entre les deux morceaux du nom
            court = 0 < len(mots) <= 2 and all(re.fullmatch(r"[A-Za-zÀ-ÿ\-']+", t) for t in mots)
            if etat == 't2' and suite and court and cand:
                p_, n_, x_ = cand[-1]
                cand[-1] = (p_, joindre(n_, ' '.join(mots)), x_)
                suite, attente = False, ''
            else:
                attente = joindre(attente, ' '.join(mots)) if court else ''
            continue
        suite = False
        nom = ' '.join(mots[:j]).strip()
        if not nom and attente and etat == 't2':
            nom, attente, suite = attente, '', True
        k = cle(nom)
        frac = next((n for n, t in enumerate(mots) if re.fullmatch(r'\d+/\d+', t)), None)
        nums = [w for w in l[j:frac] if EST_NOMBRE.match(w['text'])]
        a_pct = any(re.search(r'%|^NA$', w['text']) for w in nums)
        if etat == 't1':
            if (k in PROVINCES or k == 'total') and k not in vus1 and a_pct and (frac is not None or len(nums) == 4):
                v = [nombre(w['text']) for w in nums]
                zs = ' '.join(mots[frac:frac + 3]).split(')')[0] + ')' if frac is not None else ''
                vus1.add(k)
                t1.append(dict(province=PROVINCES.get(k, ('Total',))[0], nouveaux_24h=v[0], cas=v[1], deces=v[2],
                               letalite_pct=v[3], zones_touchees=zs, page=page))
                continue
            if k in PROVINCES and len(nums) >= 6 and frac is None:
                etat = 't2'
            else:
                continue
        if etat == 't2':
            if frac is not None or not nom or not a_pct or len(nums) < 3:
                attente = ''
                continue
            if attente and k not in PROVINCES and len(nom.split()) == 1:
                nom = f'{attente} {nom}'
            attente = ''
            cand.append((page, nom, nums))
            if k == 'total' and len(nums) >= 6:
                etat = 'fin'
        if etat == 'fin':
            break
    # centres des colonnes : lignes complètes (7 nombres)
    complets = [nums for _, _, nums in cand if len(nums) == 7]
    t2 = []
    if complets:
        centres = np.median(np.array([[w['x0'] for w in n] for n in complets]), axis=0)
        province = None
        for page, nom, nums in cand:
            v = dict.fromkeys(COLS_T2)
            for w in nums:
                c = int(np.argmin(np.abs(centres - w['x0'])))
                v[COLS_T2[c]] = nombre(w['text'])
            for c in ('nouveaux_24h', 'deces_communautaires_24h', 'deces_cte_24h', 'deces_24h'):
                v[c] = v[c] or 0
            k = cle(nom)
            if k in PROVINCES and province != PROVINCES[k][0]:
                province = PROVINCES[k][0]
                t2.append(dict(niveau='province', province=province, zone='', page=page, **v))
            elif k == 'total':
                t2.append(dict(niveau='total', province='', zone='', page=page, **v))
                province = None
            elif province:
                t2.append(dict(niveau='zone', province=province, zone=nom, page=page, **v))
    T1, T2 = pd.DataFrame(t1), pd.DataFrame(t2)
    if len(T1):
        T1['province_en'] = [PROVINCES.get(cle(p), (p, p))[1] for p in T1.province]
    res = dict(numero=numero, date_rapportage=_date_fr(texte, r'Date de rapportage'),
               date_publication=_date_fr(texte, r'Date de publication'), tableau1=T1, tableau2=T2, fichier=str(pdf))
    res['controles'] = controler(res)
    return res


def controler(s: dict) -> pd.DataFrame:
    """Contrôles de cohérence interne ; statut OK ou ÉCART (à signaler en note, jamais à corriger)."""
    T1, T2 = s['tableau1'], s['tableau2']
    out = []

    def ajoute(controle, calcule, publie, tol=0):
        ok = calcule is not None and publie is not None and not pd.isna(publie) and abs(calcule - publie) <= tol
        out.append(dict(controle=controle, calcule=calcule, publie=publie, statut='OK' if ok else 'ÉCART'))

    if not len(T1) or 'Total' not in set(T1.province):
        out.append(dict(controle='Tableau 1 : ligne Total introuvable', calcule=None, publie=None, statut='ÉCART'))
        return pd.DataFrame(out)
    P, tot = T1[T1.province != 'Total'], T1[T1.province == 'Total'].iloc[0]
    for c in ('nouveaux_24h', 'cas', 'deces'):
        ajoute(f'Tableau 1 : somme des provinces = Total ({c})', int(P[c].sum()), tot[c])
    for _, r in T1.iterrows():
        if r.cas:
            ajoute(f'Tableau 1 : létalité {r.province}', round(100 * r.deces / r.cas, 1), r.letalite_pct, tol=0.15)
    if not len(T2):
        out.append(dict(controle='Tableau 2 introuvable', calcule=None, publie=None, statut='ÉCART'))
        return pd.DataFrame(out)
    Z = T2[T2.niveau == 'zone']
    for _, p in T2[T2.niveau == 'province'].iterrows():
        z = Z[Z.province == p.province]
        for c in ('cas', 'deces', 'nouveaux_24h'):
            ajoute(f'Tableau 2 : {p.province}, somme des zones ({c})', int(z[c].fillna(0).sum()), p[c])
        t1 = T1[T1.province == p.province]
        if len(t1):
            for c in ('cas', 'deces', 'nouveaux_24h'):
                ajoute(f'Tableaux 1 et 2 : {p.province} ({c})', t1.iloc[0][c], p[c])
    t = T2[T2.niveau == 'total']
    if len(t):
        for c in ('cas', 'deces', 'nouveaux_24h'):
            ajoute(f'Tableaux 1 et 2 : Total ({c})', tot[c], t.iloc[0][c])
    return pd.DataFrame(out)


def ecrire_excel(s: dict, chemin: str | Path):
    """Fichier de travail du SitRep : à relire, et à corriger à la main si un contrôle est en ÉCART."""
    from .sortie import ecrire
    info = pd.DataFrame([dict(numero=s['numero'], date_rapportage=s['date_rapportage'], date_publication=s['date_publication'],
                              fichier=Path(s['fichier']).name)])
    ecrire(chemin, {'SitRep': info, 'Tableau1': s['tableau1'], 'Tableau2': s['tableau2'], 'Controles': s['controles']})


def lire_excel(chemin: str | Path) -> dict:
    """Relit un fichier produit par ecrire_excel (éventuellement corrigé à la main)."""
    x = pd.read_excel(chemin, sheet_name=None)
    i = x['SitRep'].iloc[0]
    s = dict(numero=int(i.numero), date_rapportage=pd.Timestamp(i.date_rapportage), date_publication=pd.Timestamp(i.date_publication),
             tableau1=x['Tableau1'], tableau2=x['Tableau2'].fillna({'zone': '', 'province': ''}), fichier=str(chemin))
    s['controles'] = controler(s)
    return s


def charger(chemin: str | Path) -> dict:
    """PDF du SitRep ou fichier Excel déjà extrait (et relu)."""
    return lire_excel(chemin) if str(chemin).lower().endswith('.xlsx') else lire(chemin)


def zones_cgpp(s: dict, zones: pd.DataFrame, precedent: dict | None = None) -> pd.DataFrame:
    """Zones CGPP dans le tableau 2 ; une zone absente du tableau n'a aucun cas confirmé."""
    Z = s['tableau2'][s['tableau2'].niveau == 'zone'].copy()
    Z['k'] = Z.zone.map(cle)
    Zp = None
    if precedent is not None:
        Zp = precedent['tableau2'][precedent['tableau2'].niveau == 'zone'].copy()
        Zp['k'] = Zp.zone.map(cle)
        Zp = Zp.drop_duplicates('k').set_index('k')
    out = []
    for _, z in zones.iterrows():
        r = Z[Z.k == cle(z.zone)]
        ligne = dict(zone=z.zone, province=z.province, partenaire=z.sous_partenaire)
        if len(r):
            r = r.iloc[0]
            ligne.update(cas=r.cas, nouveaux_24h=r.nouveaux_24h, deces=r.deces, letalite_pct=r.letalite_pct)
        else:
            ligne.update(cas=0, nouveaux_24h=0, deces=0, letalite_pct=None)
        if Zp is not None:
            p = Zp.loc[cle(z.zone)] if cle(z.zone) in Zp.index else None
            ligne.update(nouveaux_periode=ligne['cas'] - (p.cas if p is not None else 0),
                         deces_periode=ligne['deces'] - (p.deces if p is not None else 0))
        out.append(ligne)
    T = pd.DataFrame(out)
    num = ['cas', 'nouveaux_24h', 'deces'] + (['nouveaux_periode', 'deces_periode'] if Zp is not None else [])
    tot = T[num].sum()
    T.loc[len(T)] = dict(zone='Total, zones CGPP', province='', partenaire='', **tot.to_dict(),
                         letalite_pct=round(100 * tot.deces / tot.cas, 1) if tot.cas else None)
    return T


def national(s: dict, precedent: dict | None = None) -> pd.DataFrame:
    """Tableau 1, avec les nouveaux cas et décès de la période quand un SitRep précédent est fourni."""
    T = s['tableau1'].drop(columns=[c for c in ('page',) if c in s['tableau1']]).copy()
    if precedent is not None:
        P = precedent['tableau1'].set_index('province')
        T['nouveaux_periode'] = [r.cas - P.cas.get(r.province, 0) for _, r in T.iterrows()]
        T['deces_periode'] = [r.deces - P.deces.get(r.province, 0) for _, r in T.iterrows()]
    return T
