"""Contrôle indépendant d'un Fortnightly rempli : relit le fichier et recalcule chaque valeur depuis les sources brutes.

Ce module n'utilise volontairement ni ona.py ni pnhf.py : il refait les calculs par un autre chemin, plus simple, pour
qu'une erreur de programmation dans la chaîne principale ne se retrouve pas aussi dans le contrôle.
"""
from __future__ import annotations

import re
import zipfile

import numpy as np
import openpyxl
import pandas as pd


class Controles:
    def __init__(self):
        self.ok, self.echecs = 0, []

    def __call__(self, condition, message):
        if condition:
            self.ok += 1
        else:
            self.echecs.append(message)


def _deces_et_mudzibala(export, debut, fin, zones, corrections, partenaires):
    f = pd.read_excel(export, sheet_name='data')
    for _, c in corrections.iterrows():                       # mêmes corrections, appliquées indépendamment
        m = f['_uuid'] == c.uuid
        if m.any() and c.champ in f.columns and float(pd.to_numeric(f.loc[m, c.champ], errors='coerce').fillna(0).iloc[0]) == c.valeur_saisie:
            f.loc[m, c.champ] = c.valeur_corrigee
    d = pd.to_datetime(f['groupInfogen/datedebut'].astype(str).str[:10], errors='coerce')
    zs = f['groupInfogen/Zonesante'].astype(str).str.strip().str.lower()
    ip = f['partenaireimpl'].astype(str).str.strip().str.lower()
    code = dict(zip(zones.code_ona, zones.zone))
    s = f[(d >= debut) & (d <= fin) & ip.isin(partenaires) & zs.isin(code)].copy()
    numeriques = [c for c in s.columns if c.startswith('group') and not c.startswith('groupInfogen') and pd.api.types.is_numeric_dtype(s[c])]
    cle = ['groupInfogen/Zonesante', 'groupInfogen/airesante', 'groupInfogen/datedebut'] + numeriques
    s = s.sort_values('_submission_time').drop_duplicates(cle, keep='last')       # rapports strictement identiques
    mort = [c for c in s.columns if c.split('/')[-1].startswith('nbrealertemort')]
    s['dec'] = s[mort].apply(pd.to_numeric, errors='coerce').fillna(0).sum(axis=1)
    deces = s.groupby(s['groupInfogen/Zonesante'].str.strip().str.lower().map(code)).dec.sum().astype(int).to_dict()
    lita = s[s['groupInfogen/Zonesante'].str.strip().str.lower() == 'litazs']
    mudz = int(sum(pd.to_numeric(lita['groupesitepoe/' + k], errors='coerce').fillna(0).sum()
                   for k in ('hommesensibpoe', 'femmesensibpoe', 'garsonsensibpoe', 'fillesensibpoe')))
    return deces, mudz


def _pnhf_attendu(fichier, sites, debut, fin, mode):
    wb = openpyxl.load_workbook(fichier, read_only=True)
    formules = {i for i, (v,) in enumerate(wb.worksheets[0].iter_rows(min_row=6, max_col=1, values_only=True), start=6)
                if isinstance(v, str) and v.startswith('=')}
    h = pd.read_excel(fichier, header=None, skiprows=5)
    h['ligne'] = h.index + 6
    h = h[~h.ligne.isin(formules)]
    h['d'] = pd.to_datetime(h[0], errors='coerce')
    h['site'] = h[4].astype(str).str.strip()
    h['dep'] = sum(pd.to_numeric(h[c], errors='coerce').fillna(0) for c in range(15, 23))   # ventilation âge/sexe
    out = {}
    for site in sites:
        x = h[(h.site == site) & (h.d >= pd.Timestamp('2026-06-01')) & (h.d <= fin)].groupby('d').dep.max()
        x = x[x > 0]
        p = x.loc[debut:fin]
        obs = float(p.sum())
        if not len(p):
            out[site] = None                                   # aucun jour : cellule vide attendue
            continue
        if mode == 'observe':
            out[site] = obs
            continue
        dernier = p.index.max()
        jours = pd.date_range(debut, dernier)
        manquants = [j for j in jours if j not in p.index]
        serie = x.copy()
        ajout = 0.0
        for j in manquants:                                    # jour isolé : niveau 7 jours x profil du jour
            av = x.loc[:j - pd.Timedelta(days=1)]
            fen = av.loc[j - pd.Timedelta(days=42):]
            prof = fen.groupby(fen.index.dayofweek).median() / fen.median()
            der = av.iloc[-7:]
            e = der.mean() / np.mean([prof[k] for k in der.index.dayofweek]) * prof[j.dayofweek]
            serie.loc[j] = e
            ajout += e
        serie = serie.sort_index()
        reste = (fin - dernier).days
        out[site] = obs + ajout + reste * serie.loc[:dernier].iloc[-7:].mean()
    return out


def verifier(fichier, export, pnhf_fichier, debut, zones, sites, corrections, parametres, manuel: dict, mode='estime') -> Controles:
    """Renvoie l'objet Controles (ok, echecs) ; affiche le détail des valeurs recalculées."""
    from .fortnightly import periode
    ch = Controles()
    libelle, numero, fin = periode(debut, parametres['data_call_reference'])
    debut = pd.Timestamp(debut)
    z = zipfile.ZipFile(fichier)
    ch(z.testzip() is None, 'archive zip corrompue')
    ch('xl/calcChain.xml' not in z.namelist() and 'fullCalcOnLoad="1"' in z.read('xl/workbook.xml').decode(), 'recalcul à l\'ouverture')
    wf, wv = openpyxl.load_workbook(fichier), openpyxl.load_workbook(fichier, data_only=True)
    hz = {}
    for r in wf['Lookup Tables'].iter_rows(min_row=2, max_row=600, min_col=11, max_col=12, values_only=True):
        if r[0]:
            hz.setdefault(r[0], set()).add(r[1])
    P = parametres['partenaire_fortnightly']
    ch(wv['ReadMe']['C2'].value == P and wv['ReadMe']['C3'].value == libelle, 'ReadMe : partenaire ou période')
    ch(wv['ReadMe']['D3'].value == f'Data Call #{numero}' and str(wf['ReadMe']['D3'].value).startswith('='), 'ReadMe D3')
    # ---- Main
    m, mv = wf['Main'], wv['Main']
    hdr = {m.cell(3, c).value: c for c in range(1, 35)}
    rows = [r for r in range(4, 1003) if m.cell(r, 4).value]
    ch(rows == list(range(4, 4 + len(zones))), f'Main : lignes {rows}')
    deces, mudz = _deces_et_mudzibala(export, debut, fin, zones, corrections, parametres['partenaires_ona'])
    tot = dict(U=0, V=0, W=0, AA=0)
    for r, zc in zip(rows, zones.itertuples()):
        p, zn = m.cell(r, 4).value, m.cell(r, 5).value
        ch(zn == zc.zone and p == zc.province and zn in hz.get(p, ()), f'Main ligne {r} : zone {p}/{zn}')
        for c in range(6, 21):
            ch(m.cell(r, c).value in ('Y', 'N'), f'Main ligne {r} : pilier colonne {c}')
        u, v, w = (m.cell(r, hdr[h]).value for h in ('# ReCos Active (this period)', '# ReCos Supported (cumulative)',
                                                      '# ReCos Supervised - Contact Tracing (this period)'))
        ch((u, v, w) == (zc.reco_actifs, zc.reco_cumul, zc.reco_contacts) and u <= v, f'Main ligne {r} : ReCo')
        aa = m.cell(r, hdr['# Death alerts received (this period)']).value
        ch(aa == deces.get(zn, 0), f'{zn} : alertes décès {aa} dans le fichier, {deces.get(zn, 0)} recalculées')
        for h in ('# Safe burials completed (this period)', '# Laboratory tests delivered (this period)',
                  '# Mobile SDB teams supported (currently active)', '# ECUMER teams supported (currently active)',
                  '# Mobile decon teams (currently active)'):
            ch(m.cell(r, hdr[h]).value is None, f'Main ligne {r} : {h} doit rester vide')
        tot['U'] += u; tot['V'] += v; tot['W'] += w; tot['AA'] += aa
        ch(mv.cell(r, 1).value == P and mv.cell(r, 2).value == libelle, f'Main ligne {r} : colonnes A-B')
        ch(mv.cell(r, 33).value == 0 and mv.cell(r, 34).value == 0, f'Main ligne {r} : contrôles du modèle')
    # ---- POE POC
    p, pv = wf['POE POC'], wv['POE POC']
    pr = [r for r in range(4, 1003) if p.cell(r, 6).value]
    ch(pr == list(range(4, 4 + len(sites))), f'POE POC : lignes {pr}')
    cles_pnhf = list(sites.loc[sites.source == 'PNHF', 'cle'])
    attendu_pnhf = _pnhf_attendu(pnhf_fichier, cles_pnhf, debut, fin, mode) if cles_pnhf else {}
    st = {'POE': [0, 0, []], 'POC': [0, 0, []]}
    detail = []
    for r, sc in zip(pr, sites.itertuples()):
        nom, t, n = p.cell(r, 6).value, p.cell(r, 7).value, p.cell(r, 8).value
        ch(nom == sc.site and t == sc.type and p.cell(r, 5).value in hz.get(p.cell(r, 4).value, ()), f'POE POC ligne {r} : {nom}')
        man = manuel.get('sites', {}).get(sc.site)
        if man is not None:
            att = man['valeur'] if isinstance(man, dict) else man
        elif sc.source == 'PNHF':
            att = None if attendu_pnhf[sc.cle] is None else int(round(attendu_pnhf[sc.cle]))
        elif sc.source == 'ONA':
            att = mudz
        else:
            att = None
        detail.append((sc.site, n, att))
        ch(n == att, f'{nom} : {n} dans le fichier, {att} attendu')
        st[t][0] += 1
        if n is not None:
            st[t][1] += n; st[t][2].append(n)
        ch(pv.cell(r, 13).value == 0 and pv.cell(r, 14).value == 0, f'POE POC ligne {r} : contrôles du modèle')
    # ---- Summary
    s = wv['Summary']
    att = {'I10': len(pr), 'I11': tot['W'], 'L4': tot['U'], 'L5': tot['V'], 'L6': tot['W'], 'L10': tot['AA'], 'L11': 0,
           'S11': st['POE'][0], 'T11': st['POE'][1], 'S12': st['POC'][0], 'T12': st['POC'][1], 'S13': len(pr),
           'T13': st['POE'][1] + st['POC'][1], 'I14': 0}
    for k, v in att.items():
        ch(s[k].value == v, f'Summary {k} : {s[k].value} au lieu de {v}')
    for k, t in (('U11', 'POE'), ('U12', 'POC')):
        vals = st[t][2]
        ch((s[k].value in (None, '') and not vals) or (vals and abs(s[k].value - sum(vals) / len(vals)) < 1e-9), f'Summary {k}')
    ch(abs(s['U13'].value - att['T13'] / att['S13']) < 1e-9, 'Summary U13')
    for c in 'BCDEF':
        for r in range(4, 8):
            ch(s[f'{c}{r}'].value == 0, f'Summary : contrôle de validation {c}{r}')
    ch(s['A1'].value == libelle, 'Summary A1')
    for n in ('Health Facilities', 'Laboratories', 'ETUs'):
        w = wv[n]
        ch(w['A4'].value == P and w['B1002'].value == libelle, f'{n} : colonnes A-B')
        ch(not any(wf[n].cell(r, 4).value for r in range(4, 1003)), f'{n} : doit rester vide')
    ch.detail = dict(deces=deces, mudzibala_ona=mudz, sites=detail, summary={k: s[k].value for k in att})
    return ch
