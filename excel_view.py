"""Vue 3D des positions EMVCo generee PAR EXCEL (classeur 'EMVCO view antenna extrem positions.xlsm').

Principe : pour chaque sample, Excel colore les points du graphique 3D du classeur selon le verdict de
chaque position (vert PASS, rouge FAIL, orange INC, blanc non teste) et exporte le graphique en PNG,
qui est ensuite insere dans le PowerPoint (report_eval.py). Le travail Excel est fait par le script
PowerShell 'excel_view.ps1' (pilotage COM d'Excel, sans librairie Python supplementaire).

  - le classeur modele est dans templates/ ; il est ouvert en LECTURE SEULE et jamais modifie ;
  - les macros du classeur sont desactivees pendant l'operation ;
  - si Excel n'est pas installe ou si l'operation echoue, render() renvoie les images qu'il a pu produire
    et report_eval.py dessine les autres avec matplotlib (vue integree).
"""
import json
import os
import subprocess
import tempfile

# Chemins absolus relatifs a ce fichier (app/) : le modele Excel est dans app/templates/.
HERE = os.path.dirname(os.path.abspath(__file__))
TEMPLATE = os.path.join(HERE, 'templates', 'EMVCO view antenna extrem positions.xlsm')
SCRIPT = os.path.join(HERE, 'excel_view.ps1')
# Zone utile de l'image exportee (fractions largeur / hauteur) : legende a gauche, anneaux, fleche
# 'Distance' a droite ; on retire les marges et le plancher vide du graphique 3D.
CROP = (0.05, 0.07, 1.00, 0.70)        # (gauche, haut, droite, bas)


def excel_available():
    """True si Excel est installe (classe COM 'Excel.Application' enregistree) et le modele present.

    Test par le registre : la cle HKEY_CLASSES_ROOT\\Excel.Application\\CLSID n'existe que si
    Office/Excel est installe. Ce n'est pas un test de lancement : Excel peut echouer ensuite.
    """
    if not (os.path.isfile(TEMPLATE) and os.path.isfile(SCRIPT)):
        return False
    try:
        import winreg
        winreg.CloseKey(winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, r'Excel.Application\CLSID'))
        return True
    except OSError:
        return False


def render(jobs, timeout=300):
    """Genere les vues 3D avec Excel.

    jobs : liste de (chemin_png, {position: verdict}) ex. ('C:/tmp/pos_0.png', {'000': 'PASS', '410': 'FAIL'})
    timeout : delai max (s) accorde au script PowerShell ; au-dela il est tue (TimeoutExpired ignore).
    Retourne l'ensemble des chemins PNG effectivement produits (vide si Excel indisponible / en erreur).

    Fonctionnement : les jobs sont ecrits dans un jobs.json temporaire, puis
    'powershell -File excel_view.ps1 -Jobs jobs.json' fait le travail COM. Le code retour du
    script n'est PAS verifie : seul le fichier PNG (present et > 5 Ko) fait foi.
    """
    if not jobs or not excel_available():
        return set()
    # Dossier temporaire dedie au JSON. Piege : il n'est jamais supprime (fichiers residuels).
    tmpdir = tempfile.mkdtemp(prefix='emvco_xl_')
    cfg = os.path.join(tmpdir, 'jobs.json')
    with open(cfg, 'w', encoding='utf-8') as f:
        json.dump({'template': TEMPLATE,
                   'jobs': [{'png': os.path.abspath(p), 'verdicts': v} for p, v in jobs]}, f)
    try:
        # -NoProfile : ne charge pas le profil PowerShell ; -ExecutionPolicy Bypass : evite le blocage
        # des scripts non signes ; capture_output : stdout/stderr avales (pas de console visible).
        subprocess.run(['powershell', '-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', SCRIPT, '-Jobs', cfg],
                       capture_output=True, timeout=timeout,
                       creationflags=0x08000000 if os.name == 'nt' else 0)   # 0x08000000 = pas de console
    except (OSError, subprocess.TimeoutExpired):
        pass
    done = set()
    for png, _ in jobs:
        # Une image < 5 Ko est consideree comme vide (Excel n'a rien exporte) et ignoree.
        if os.path.isfile(png) and os.path.getsize(png) > 5000:          # < 5 Ko = image vide
            _crop(png)
            done.add(png)
    return done


def _crop(png):
    """Recadre l'image sur la zone utile (voir CROP) et reecrit le PNG au meme chemin.

    CROP est en fractions (0..1) de la taille de l'image ; l'image d'origine est remplacee.
    """
    from PIL import Image
    with Image.open(png) as im:
        w, h = im.size
        out = im.crop((int(w * CROP[0]), int(h * CROP[1]), int(w * CROP[2]), int(h * CROP[3])))
    out.save(png)
