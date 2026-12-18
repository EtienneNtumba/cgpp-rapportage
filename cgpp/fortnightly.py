"""Remplissage du modèle « Ebola Data Call Template V2.1 » (Fortnightly du Département d'État américain).

Le modèle utilise des fonctions d'Excel 365 (LET, MAP, LAMBDA, XMATCH, TEXTAFTER, HSTACK) que LibreOffice et Google
Sheets ne calculent pas. Le fichier est donc rempli en éditant directement son XML : formules, listes déroulantes,
tableaux et protections restent intacts. Les valeurs des formules (colonnes A-B, contrôles, Summary) sont calculées ici
et enregistrées comme valeurs en cache ; Excel recalcule tout à l'ouverture (fullCalcOnLoad).

À retenir :
  - toujours partir du modèle VIERGE (un fichier déjà rempli n'a plus de cellules vides à remplir) ;
  - ouvrir le résultat dans Excel (bureau ou en ligne), pas dans Google Sheets ni LibreOffice (#NAME?) ;
  - onglets non concernés par le CGPP laissés vides : Health Facilities, Laboratories, ETUs ; dans Main,
    enterrements, tests de laboratoire et équipes mobiles restent vides.
"""
from __future__ import annotations

import json
import re
import zipfile
from pathlib import Path
from xml.sax.saxutils import escape

import pandas as pd

PILIERS = ['Surveillance', 'IPC_WASH', 'IPC_Healthcare', 'RCCE', 'Laboratory', 'Safe and Dignified Burials', 'Case Management',
           'Protection', 'Essential Health Services', 'Coordination', 'Psychosocial support', 'POE/POC', 'Logistics', 'Vaccination',
           'Survivor Care']
MOIS_EN = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December']
FEUILLES = {'ReadMe': 'xl/worksheets/sheet3.xml', 'Main': 'xl/worksheets/sheet5.xml', 'Health Facilities': 'xl/worksheets/sheet6.xml',
            'Laboratories': 'xl/worksheets/sheet7.xml', 'POE POC': 'xl/worksheets/sheet8.xml', 'ETUs': 'xl/worksheets/sheet9.xml',
            'Summary': 'xl/worksheets/sheet10.xml'}
COLS_PILIERS = [chr(c) for c in range(ord('F'), ord('T') + 1)]


def periode(debut, reference: dict) -> tuple[str, int, pd.Timestamp]:
    """Libellé de la période (formule de la feuille Lookup Tables), numéro du Data Call et date de fin."""
    d = pd.Timestamp(debut)
    f = d + pd.Timedelta(days=13)
    n, reste = divmod((d - pd.Timestamp(reference['debut'])).days, 14)
    if reste:
        raise ValueError(f"{d.date()} n'est pas le premier jour d'un Data Call (périodes de 14 jours depuis le {reference['debut']})")
    libelle = f'{MOIS_EN[d.month - 1]} {d.day}' + (f', {d.year}' if d.year != f.year else '') + f' - {MOIS_EN[f.month - 1]} {f.day}, {f.year}'
    return libelle, reference['numero'] + n, f


# ---------------------------------------------------------------------------------------------- outils XML
def _num(x):
    return repr(int(x)) if float(x).is_integer() else repr(float(x))


def _vide(x, ref, nouveau):
    """Remplace une cellule vide <c r="ref" s=".."/> en gardant son style."""
    m = re.search(r'<c r="%s" s="(\d+)"/>' % ref, x)
    if not m:
        raise ValueError(f'cellule {ref} déjà remplie ou absente : partir du modèle vierge')
    return x[:m.start()] + nouveau(m.group(1)) + x[m.end():]


def _texte(x, ref, v):
    return _vide(x, ref, lambda s: f'<c r="{ref}" s="{s}" t="inlineStr"><is><t>{escape(v)}</t></is></c>')


def _nombre(x, ref, v):
    return _vide(x, ref, lambda s: f'<c r="{ref}" s="{s}"><v>{_num(v)}</v></c>')


def _cache(x, ref, v):
    """Valeur en cache d'une cellule à formule, formule inchangée."""
    m = re.search(r'<c r="%s"( [^>]*)?>(.*?)</c>' % ref, x, re.S)
    if not (m and '<f' in m.group(2)):
        raise ValueError(f'cellule {ref} : formule attendue')
    attrs, inner = m.group(1) or '', m.group(2)
    inner = re.sub(r'<v>.*?</v>|<v/>', '', inner, flags=re.S)
    attrs = re.sub(r' t="[^"]*"', '', attrs)
    if v is None or v == '':
        new = f'<c r="{ref}"{attrs} t="str">{inner}<v></v></c>'
    elif isinstance(v, str):
        new = f'<c r="{ref}"{attrs} t="str">{inner}<v>{escape(v)}</v></c>'
    else:
        new = f'<c r="{ref}"{attrs}>{inner}<v>{_num(v)}</v></c>'
    return x[:m.start()] + new + x[m.end():]


def _col_ab(x, partenaire, libelle, nlignes=999):
    """Valeurs en cache des colonnes A (partenaire) et B (période) des lignes de saisie."""
    for c, v in (('A', partenaire), ('B', libelle)):
        x, k = re.subn(r'(<c r="%s(\d+)" s="\d+" t="str"><f t="shared"[^>]*?(?:/>|>[^<]*</f>))<v/>(</c>)' % c,
                       lambda m: m.group(1) + f'<v>{escape(v)}</v>' + m.group(3), x)
        if k != nlignes:
            raise ValueError(f'colonne {c} : {k} formules trouvées au lieu de {nlignes} (modèle différent ou déjà rempli)')
    return x


# ---------------------------------------------------------------------------------------------- remplissage
def valeurs_summary(main: list[dict], poe: list[dict]) -> dict:
    """Valeurs du Summary, calculées comme Excel les calculera (moyennes sur les cellules renseignées)."""
    U = sum(m['reco_actifs'] for m in main)
    V = sum(m['reco_cumul'] for m in main)
    W = sum(m['reco_contacts'] for m in main)
    AA = sum(m['alertes_deces'] for m in main)

    def stats(t):
        rows = [p for p in poe if p['type'] == t]
        vals = [p['valeur'] for p in rows if p['valeur'] is not None]
        return len(rows), sum(vals), (sum(vals) / len(vals) if vals else None)

    nPOE, sPOE, aPOE = stats('POE')
    nPOC, sPOC, aPOC = stats('POC')
    nT, sT = nPOE + nPOC, sPOE + sPOC
    return {'I10': nT, 'I11': W, 'L4': U, 'L5': V, 'L6': W, 'L10': AA, 'S11': nPOE, 'T11': sPOE, 'S12': nPOC, 'T12': sPOC,
            'S13': nT, 'T13': sT, 'U11': aPOE, 'U12': aPOC, 'U13': (sT / nT if nT else None)}


def remplir(modele, sortie, debut, zones: pd.DataFrame, deces: dict, poe: list[dict], partenaire: str, reference: dict) -> dict:
    """zones : config/zones.csv ; deces : zone -> alertes décès ; poe : lignes POE POC (site, type, zone, valeur...)."""
    libelle, numero, fin = periode(debut, reference)
    main = [dict(sous_partenaire=z.sous_partenaire, province=z.province, zone=z.zone, piliers=list(z.piliers),
                 reco_actifs=int(z.reco_actifs), reco_cumul=int(z.reco_cumul), reco_contacts=int(z.reco_contacts),
                 alertes_deces=int(deces.get(z.zone, 0))) for z in zones.itertuples()]
    for m in main:
        if m['reco_actifs'] > m['reco_cumul']:
            raise ValueError(f"{m['zone']} : ReCo actifs > ReCo soutenus (cumul)")
        inconnus = set(m['piliers']) - set(PILIERS)
        if inconnus:
            raise ValueError(f"{m['zone']} : pilier inconnu {inconnus}")
    summary = valeurs_summary(main, poe)

    def f_main(x):
        x = _col_ab(x, partenaire, libelle)
        for i, m in enumerate(main):
            r = 4 + i
            x = _texte(x, f'C{r}', m['sous_partenaire']); x = _texte(x, f'D{r}', m['province']); x = _texte(x, f'E{r}', m['zone'])
            for c, p in zip(COLS_PILIERS, PILIERS):
                x = _texte(x, f'{c}{r}', 'Y' if p in m['piliers'] else 'N')
            x = _nombre(x, f'U{r}', m['reco_actifs']); x = _nombre(x, f'V{r}', m['reco_cumul'])
            x = _nombre(x, f'W{r}', m['reco_contacts']); x = _nombre(x, f'AA{r}', m['alertes_deces'])
            x = _cache(x, f'AE{r}', ''); x = _cache(x, f'AF{r}', ''); x = _cache(x, f'AG{r}', 0); x = _cache(x, f'AH{r}', 0)
        return x

    def f_poe(x):
        x = _col_ab(x, partenaire, libelle)
        for i, p in enumerate(poe):
            r = 4 + i
            x = _texte(x, f'C{r}', p['sous_partenaire']); x = _texte(x, f'D{r}', p['province']); x = _texte(x, f'E{r}', p['zone'])
            x = _texte(x, f'F{r}', p['site']); x = _texte(x, f'G{r}', p['type'])
            if p['valeur'] is not None:
                x = _nombre(x, f'H{r}', p['valeur'])
            x = _cache(x, f'K{r}', ''); x = _cache(x, f'L{r}', ''); x = _cache(x, f'M{r}', 0); x = _cache(x, f'N{r}', 0)
        return x

    def f_readme(x):
        x = _texte(x, 'C2', partenaire); x = _texte(x, 'C3', libelle); x = _cache(x, 'D3', f'Data Call #{numero}')
        return x

    def f_summary(x):
        x = _cache(x, 'A1', libelle)
        for ref, v in summary.items():
            x = _cache(x, ref, '' if v is None else v)
        return x

    def f_ab(x):
        return _col_ab(x, partenaire, libelle)

    action = {'ReadMe': f_readme, 'Main': f_main, 'POE POC': f_poe, 'Health Facilities': f_ab, 'Laboratories': f_ab,
              'ETUs': f_ab, 'Summary': f_summary}
    zin = zipfile.ZipFile(modele)
    wbx = zin.read('xl/workbook.xml').decode()
    rels = zin.read('xl/_rels/workbook.xml.rels').decode()
    for nom, f in FEUILLES.items():          # la feuille porte-t-elle bien ce nom dans ce modèle ?
        rid = re.search(r'<sheet name="%s" sheetId="\d+"(?: state="\w+")? r:id="(rId\d+)"/>' % re.escape(nom), wbx).group(1)
        if not re.search(r'Id="%s"[^>]*Target="%s"|Target="%s"[^>]*Id="%s"' % (rid, f[3:], f[3:], rid), rels):
            raise ValueError(f'feuille {nom} : fichier {f} inattendu, le modèle a changé')
    par_fichier = {f: action[n] for n, f in FEUILLES.items()}
    sortie = Path(sortie)
    sortie.parent.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(sortie, 'w', zipfile.ZIP_DEFLATED) as zout:
        for it in zin.infolist():
            n, d = it.filename, zin.read(it.filename)
            if n == 'xl/calcChain.xml':
                continue
            if n == '[Content_Types].xml':
                d = re.sub(r'<Override PartName="/xl/calcChain.xml"[^>]*/>', '', d.decode()).encode()
            elif n == 'xl/_rels/workbook.xml.rels':
                d = re.sub(r'<Relationship [^>]*calcChain[^>]*/>', '', d.decode()).encode()
            elif n == 'xl/workbook.xml':
                x, k = re.subn(r'<calcPr([^>]*?)(?: fullCalcOnLoad="1")?/>', r'<calcPr\1 fullCalcOnLoad="1"/>', d.decode())
                d = x.encode()
            elif n in par_fichier:
                d = par_fichier[n](d.decode('utf-8')).encode('utf-8')
            zout.writestr(it, d)
    valeurs = dict(numero=numero, periode=libelle, debut=str(pd.Timestamp(debut).date()), fin=str(fin.date()), partenaire=partenaire,
                   main=main, poe=poe, summary=summary)
    Path(str(sortie.with_suffix('')) + '_valeurs.json').write_text(json.dumps(valeurs, ensure_ascii=False, indent=1, default=str),
                                                                   encoding='utf-8')
    return valeurs
