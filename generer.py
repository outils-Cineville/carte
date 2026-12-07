"""Génère la carte publique des cinémas Cinéville à partir du référentiel (Google Drive).

Usage :
  python generer.py                 -> télécharge le référentiel via le compte de service
                                       (variables GOOGLE_SA_KEY et REFERENTIEL_ID)
  python generer.py chemin.xlsx     -> utilise un fichier local (pour tester)

Sortie : dossier _site/ (index.html + fichiers) et donnees-publiees.json (instantané public).

Règles de confidentialité :
  - seuls les onglets « Cinémas » et « Salles (détail) » sont publiés ;
  - l'onglet « Contacts (interne) » n'est lu que pour VÉRIFIER qu'aucun portable ni mail
    perso ne se retrouve dans la page : si c'est le cas, la publication est bloquée ;
  - les colonnes « Remarques », « À vérifier » et « Évolution prévue » ne sont pas publiées.
"""
import base64, csv, datetime, io, json, os, re, shutil, sys, unicodedata, urllib.parse, urllib.request

SESSION_DRIVE = None  # session authentifiée (compte de service), si disponible
from zoneinfo import ZoneInfo

import openpyxl

ICI = os.path.dirname(os.path.abspath(__file__))
RES = os.path.join(ICI, 'ressources')
SORTIE = os.path.join(ICI, '_site')

# Noms affichés (validés avec Arnaud). Sans entrée ici : « Cinéville <ville> » ou le nom de la clé.
NOMS = {'Dijon C': 'Cinéville Olympia', 'Dijon D': 'Darcy', 'Nantes K': 'Katorza',
        'Quimper K': 'Katorza Quimper', 'St-Brieuc': 'Club 6', 'Vannes C': 'Cinéville Parc Lann',
        'Vannes G': 'Garenne', 'Vern-sur-Seiche': 'Garenne Vern-sur-Seiche'}
# Landerneau : « Ciné Landerne » n'est que la société, l'enseigne affichée est Cinéville.
FORCES = {'Landerneau': ('Cinéville', 'Généraliste')}
DEP_PAR_DEFAUT = {'Landerneau': '29', 'Quimper K': '29', 'St-Brieuc': '22', 'Trégueux': '22'}

REGIONS = {
    'Auvergne-Rhône-Alpes': '01 03 07 15 26 38 42 43 63 69 73 74',
    'Bourgogne-Franche-Comté': '21 25 39 58 70 71 89 90',
    'Bretagne': '22 29 35 56',
    'Centre-Val de Loire': '18 28 36 37 41 45',
    'Corse': '2A 2B 20',
    'Grand Est': '08 10 51 52 54 55 57 67 68 88',
    'Hauts-de-France': '02 59 60 62 80',
    'Île-de-France': '75 77 78 91 92 93 94 95',
    'Normandie': '14 27 50 61 76',
    'Nouvelle-Aquitaine': '16 17 19 23 24 33 40 47 64 79 86 87',
    'Occitanie': '09 11 12 30 31 32 34 46 48 65 66 81 82',
    'Pays de la Loire': '44 49 53 72 85',
    "Provence-Alpes-Côte d'Azur": '04 05 06 13 83 84',
}
REGION_DU_DEP = {d: r for r, ds in REGIONS.items() for d in ds.split()}


def telecharger_referentiel():
    """Télécharge le référentiel en .xlsx avec le compte de service (lecture seule)."""
    from google.oauth2 import service_account
    from google.auth.transport.requests import AuthorizedSession
    cle = json.loads(os.environ['GOOGLE_SA_KEY'])
    fid = os.environ['REFERENTIEL_ID'].strip()
    cred = service_account.Credentials.from_service_account_info(
        cle, scopes=['https://www.googleapis.com/auth/drive.readonly'])
    s = AuthorizedSession(cred)
    global SESSION_DRIVE
    SESSION_DRIVE = s
    base = 'https://www.googleapis.com/drive/v3/files/' + fid
    meta = s.get(base, params={'fields': 'mimeType,name,modifiedTime', 'supportsAllDrives': 'true'})
    if meta.status_code == 404:
        sys.exit("Référentiel introuvable : le fichier n'est pas partagé avec le compte de service, "
                 "ou l'identifiant REFERENTIEL_ID est faux.")
    meta.raise_for_status()
    m = meta.json()
    print('Référentiel :', m['name'], '| modifié le', m['modifiedTime'])
    if m['mimeType'] == 'application/vnd.google-apps.spreadsheet':
        r = s.get(base + '/export', params={
            'mimeType': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'})
    else:
        r = s.get(base, params={'alt': 'media', 'supportsAllDrives': 'true'})
    r.raise_for_status()
    return io.BytesIO(r.content)


def onglet(wb, nom):
    """Lignes d'un onglet sous forme de dictionnaires (nom d'onglet tolérant aux accents/espaces)."""
    def norm(x):
        x = unicodedata.normalize('NFD', x).encode('ascii', 'ignore').decode().lower()
        return re.sub(r'[^a-z0-9]', '', x)
    cible = norm(nom)
    ws = next((w for w in wb.worksheets if norm(w.title) == cible), None)
    if ws is None:
        sys.exit(f"Onglet « {nom} » introuvable dans le référentiel (onglets : {wb.sheetnames}).")
    lignes = list(ws.iter_rows(values_only=True))
    entetes = [str(h).strip() if h is not None else '' for h in lignes[0]]
    return [dict(zip(entetes, l)) for l in lignes[1:] if l and l[0] not in (None, '')]


def col(ligne, *noms):
    """Valeur d'une colonne, en acceptant plusieurs intitulés possibles."""
    for n in noms:
        if n in ligne:
            return ligne[n]
    raise SystemExit(f"Colonne introuvable : {noms[0]} (colonnes : {list(ligne)})")


def txt(v):
    if v is None:
        return ''
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return str(v).strip()


def nombre(v):
    if v is None or v == '':
        return None
    try:
        f = float(str(v).replace(',', '.'))
        return int(f) if f == int(f) else round(f, 2)
    except ValueError:
        return txt(v)


def oui(v):
    return txt(v).lower() in ('oui', 'o', 'yes', 'x', 'true', 'vrai', '1')


def geocoder(adresse, cp, commune):
    """Position approximative via la Base Adresse Nationale (service public, gratuit)."""
    q = ' '.join(x for x in (adresse, cp, commune) if x) or commune
    if not q:
        return None
    url = 'https://api-adresse.data.gouv.fr/search/?' + urllib.parse.urlencode(
        {'q': q, 'limit': 1, **({'postcode': cp} if cp else {})})
    try:
        with urllib.request.urlopen(url, timeout=20) as r:
            f = json.load(r)['features']
        if f:
            lon, lat = f[0]['geometry']['coordinates']
            return round(lat, 4), round(lon, 4)
    except Exception as e:
        print('  géocodage impossible :', e)
    return None


def telecharger_photo(url, dest):
    """Télécharge la photo d'un cinéma (lien web ou lien Google Drive), la réduit et l'enregistre en JPEG."""
    from PIL import Image
    m = re.search(r'drive\.google\.com/(?:file/d/|open\?id=|uc\?(?:export=\w+&)?id=)([\w-]+)', url)
    try:
        if m and SESSION_DRIVE is not None:
            r = SESSION_DRIVE.get('https://www.googleapis.com/drive/v3/files/' + m.group(1),
                                  params={'alt': 'media', 'supportsAllDrives': 'true'})
            if r.status_code != 200:
                raise RuntimeError(f'Drive {r.status_code} (partager la photo avec le compte de service ou « tous les utilisateurs disposant du lien »)')
            donnees = r.content
        else:
            if m:
                url = 'https://drive.google.com/uc?export=download&id=' + m.group(1)
            req = urllib.request.Request(url, headers={'User-Agent': 'Mozilla/5.0 (carte des cinemas)'})
            with urllib.request.urlopen(req, timeout=30) as r:
                donnees = r.read()
        im = Image.open(io.BytesIO(donnees)).convert('RGB')
        im.thumbnail((1200, 900))
        im.save(dest, 'JPEG', quality=82, optimize=True, progressive=True)
        return True
    except Exception as e:
        print(f'  ATTENTION : photo non récupérée ({e}) : {url[:80]}')
        return False


def construire(wb):
    cinemas = onglet(wb, 'Cinémas')
    salles = onglet(wb, 'Salles (détail)')
    positions = {r['cle']: r for r in csv.DictReader(open(os.path.join(RES, 'positions.csv'), encoding='utf-8'))}

    out = []
    for c in cinemas:
        k = txt(col(c, 'Cinéma (clé)', 'Cinéma'))
        statut = txt(col(c, 'Statut'))
        if statut.lower() in ('fermé', 'ferme', 'sorti', 'cédé', 'cede', 'archivé', 'archive'):
            continue
        cp = txt(col(c, 'Code postal'))
        commune = txt(col(c, 'Commune'))
        adresse = txt(col(c, 'Adresse'))
        dep = cp[:2] if cp else DEP_PAR_DEFAUT.get(k, '')
        ens, typ = txt(col(c, 'Marque')), txt(col(c, 'Type'))
        if k in FORCES and not ens:
            ens, typ = FORCES[k]

        # Position : colonnes Latitude/Longitude du Sheet, sinon fichier positions.csv, sinon géocodage.
        p = positions.get(k, {})
        ville = p.get('ville_affichee') or commune or k
        lat, lon = nombre(c.get('Latitude')), nombre(c.get('Longitude'))
        if not isinstance(lat, (int, float)) or not isinstance(lon, (int, float)):
            if p:
                lat, lon = float(p['latitude']), float(p['longitude'])
            else:
                print(f'Nouveau cinéma « {k} » : recherche de sa position…')
                g = geocoder(adresse, cp, commune)
                if not g:
                    print(f'  ATTENTION : « {k} » non placé sur la carte (remplir Commune ou Latitude/Longitude).')
                    continue
                lat, lon = g

        nom = NOMS.get(k) or (('Cinéville ' + ville) if ens == 'Cinéville' else k)
        sl = []
        for r in salles:
            if txt(col(r, 'Cinéma')) != k:
                continue
            sl.append({'n': nombre(r.get('Salle n°')), 'f': nombre(r.get('Fauteuils')),
                       'proj': txt(r.get('Projecteur')), 'res': txt(r.get('Résolution')),
                       'laser': oui(r.get('Laser')), 'hfr': oui(r.get('HFR')), 'd3': oui(r.get('3D')),
                       'son': txt(r.get('Son')), 'proc': txt(r.get('Processeur son')), 'srv': txt(r.get('Serveur')),
                       'lw': nombre(r.get('Largeur écran (m)')), 'lh': nombre(r.get('Hauteur écran (m)')),
                       'ratio': nombre(r.get('Format (ratio)')), 'gain': nombre(r.get('Gain écran')),
                       'dist': nombre(r.get('Distance projection (m)')),
                       'l2d': nombre(r.get('Luminosité 2D (fL)')), 'l3d': nombre(r.get('Luminosité 3D (fL)')),
                       'ad': txt(r.get('Audio-description')),
                       # Champs internes jamais publiés :
                       'evo': '', 'rem': '', 'chk': ''})
        num = lambda x: x if isinstance(x, (int, float)) else 0
        out.append({
            'id': re.sub(r'[^a-z0-9]+', '-', unicodedata.normalize('NFD', k.lower()).encode('ascii', 'ignore').decode()).strip('-'),
            'cle': k, 'nom': nom, 'ville': ville, 'commune': commune,
            'enseigne': ens or 'À préciser', 'type': typ or 'À préciser',
            'orium': oui(col(c, 'Label Orium')), 'statut': statut, 'integ': statut.lower() == 'en intégration',
            'adresse': adresse, 'cp': cp, 'region': REGION_DU_DEP.get(dep, ''), 'dep': dep,
            'tel': txt(col(c, 'Téléphone fixe')), 'mail': txt(col(c, 'Mail salle')), 'web': txt(col(c, 'Site web')),
            'photo_src': txt(c.get('Lien photos') or c.get('Lien Photos') or ''),
            'lat': float(lat), 'lon': float(lon),
            'salles': len(sl), 'fauteuils': sum(num(x['f']) for x in sl),
            'laser': sum(x['laser'] for x in sl), 'k4': sum(x['res'] == '4K' for x in sl),
            'hfr': sum(x['hfr'] for x in sl), 'd3': sum(x['d3'] for x in sl),
            'atmos': sum(x['son'] == 'Atmos' for x in sl), 's71': sum(x['son'] == '7.1' for x in sl),
            's51': sum(x['son'] == '5.1' for x in sl),
            'maxf': max([num(x['f']) for x in sl] or [0]), 'maxw': max([num(x['lw']) for x in sl] or [0]),
            'detail': sl})
    if len(out) < 5:
        sys.exit(f'Seulement {len(out)} cinémas lus : publication annulée par sécurité.')
    return out


def valeurs_interdites(wb):
    """Portables et mails perso de l'onglet Contacts : ils ne doivent jamais apparaître dans la page."""
    try:
        contacts = onglet(wb, 'Contacts (interne)')
    except SystemExit:
        return set()
    interdits = set()
    for c in contacts:
        for k, v in c.items():
            if any(m in k.lower() for m in ('portable', 'perso', 'mobile')):
                v = txt(v)
                if len(v) >= 6:
                    interdits.add(v)
                    chiffres = re.sub(r'\D', '', v)
                    if len(chiffres) >= 9:
                        interdits.add(chiffres)
    return interdits


def main():
    source = sys.argv[1] if len(sys.argv) > 1 else telecharger_referentiel()
    wb = openpyxl.load_workbook(source, data_only=True, read_only=True)
    cin = construire(wb)
    shutil.rmtree(SORTIE, ignore_errors=True)
    os.makedirs(os.path.join(SORTIE, 'photos'))
    for c in cin:
        src = c.pop('photo_src', '')
        if src.startswith('http') and telecharger_photo(src, os.path.join(SORTIE, 'photos', c['id'] + '.jpg')):
            c['photo'] = 'photos/' + c['id'] + '.jpg'
    donnees = json.dumps(cin, ensure_ascii=False, separators=(',', ':'))

    b64 = lambda f: base64.b64encode(open(os.path.join(RES, f), 'rb').read()).decode()
    maj = datetime.datetime.now(ZoneInfo('Europe/Paris'))
    mois = 'janvier février mars avril mai juin juillet août septembre octobre novembre décembre'.split()
    maj_txt = f"{maj.day} {mois[maj.month - 1]} {maj.year} à {maj:%H}h{maj:%M}"
    page = (open(os.path.join(ICI, 'gabarit.html'), encoding='utf-8').read()
            .replace('__CIN__', donnees.replace('</', '<\\/'))
            .replace('__CPNG__', b64('picto-C.png')).replace('__KSVG__', b64('picto-K.svg'))
            .replace('__STAR__', open(os.path.join(RES, 'etoile-orium.txt')).read().strip())
            .replace('__MAJ__', maj_txt))

    fuites = [v for v in valeurs_interdites(wb) if v in page]
    if fuites:
        sys.exit(f'PUBLICATION BLOQUÉE : {len(fuites)} information(s) de l\'onglet Contacts '
                 f'se retrouveraient dans la page publique. Vérifier les onglets Cinémas / Salles.')

    open(os.path.join(SORTIE, 'index.html'), 'w', encoding='utf-8').write(page)
    for f in ('pays.json', 'cv-white.png', 'kz-white.png', 'd3.min.js'):
        shutil.copy(os.path.join(RES, f), SORTIE)
    open(os.path.join(SORTIE, '.nojekyll'), 'w').close()
    json.dump(cin, open(os.path.join(ICI, 'donnees-publiees.json'), 'w', encoding='utf-8'),
              ensure_ascii=False, indent=1)
    print(f'OK : {len(cin)} cinémas, {sum(c["salles"] for c in cin)} salles, '
          f'{sum(c["fauteuils"] for c in cin)} fauteuils. Données au {maj_txt}.')


if __name__ == '__main__':
    main()
