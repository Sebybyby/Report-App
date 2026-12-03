"""3D view of the EMVCo positions drawn BY EXCEL (workbook templates/'EMVCO view antenna extrem positions.xlsm').

For each sample, excel_view.ps1 colors the points of the workbook 3D chart by verdict (green PASS, red FAIL,
orange other, white not tested) and exports the chart as PNG. The workbook is opened read-only, macros off.
If Excel is missing or fails, render() returns only the images it made: report_eval draws the others itself.
"""
import json
import os
import subprocess
import tempfile

HERE = os.path.dirname(os.path.abspath(__file__))
TEMPLATE = os.path.join(HERE, 'templates', 'EMVCO view antenna extrem positions.xlsm')
SCRIPT = os.path.join(HERE, 'excel_view.ps1')
CROP = (0.05, 0.07, 1.00, 0.70)        # useful area of the exported image (left, top, right, bottom fractions)


def excel_available():
    """True if the template is here and Excel is installed (COM class registered; Windows only)."""
    if not (os.path.isfile(TEMPLATE) and os.path.isfile(SCRIPT)):
        return False
    try:
        import winreg
        winreg.CloseKey(winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, r'Excel.Application\CLSID'))
        return True
    except (ImportError, OSError):
        return False


def render(jobs, timeout=300):
    """jobs = [(png path, {position: verdict})]. Returns the set of PNG paths really produced."""
    if not jobs or not excel_available():
        return set()
    cfg = os.path.join(tempfile.mkdtemp(prefix='emvco_xl_'), 'jobs.json')
    with open(cfg, 'w', encoding='utf-8') as f:
        json.dump({'template': TEMPLATE, 'jobs': [{'png': os.path.abspath(p), 'verdicts': v} for p, v in jobs]}, f)
    try:
        subprocess.run(['powershell', '-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', SCRIPT, '-Jobs', cfg],
                       capture_output=True, timeout=timeout,
                       creationflags=0x08000000 if os.name == 'nt' else 0)     # 0x08000000 = no console window
    except (OSError, subprocess.TimeoutExpired):
        pass
    done = set()
    for png, _ in jobs:
        if os.path.isfile(png) and os.path.getsize(png) > 5000:              # < 5 KB = empty image
            _crop(png)
            done.add(png)
    return done


def _crop(png):
    """Crop the image to the CROP area (in place)."""
    from PIL import Image
    with Image.open(png) as im:
        w, h = im.size
        out = im.crop((int(w * CROP[0]), int(h * CROP[1]), int(w * CROP[2]), int(h * CROP[3])))
    out.save(png)
