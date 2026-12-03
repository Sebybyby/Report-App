"""Mini generateur PowerPoint (.pptx) sans dependance externe (OOXML ecrit a la main).

Supporte : zones de texte, rectangles colores avec texte, images PNG, tableaux, lignes.
Unites : pouces (convertis en EMU).

Role : fournit un objet Presentation (une liste de Slide) et ecrit le paquet .pptx par
zipfile. Ce module ne depend que de la bibliotheque standard (pillow n'est importe que dans
Slide.image). Le fichier produit est un paquet OOXML minimal : [Content_Types].xml,
_rels/.rels, ppt/presentation.xml, un maitre, une disposition 'Blank', un theme, les slides
(ppt/slides/slideN.xml) et les images (ppt/media/).

Pieges :
  - Les coordonnees sont en pouces et la taille de page est SW x SH (16:9). Une forme hors
    de la page n'est pas signalee.
  - Tout le texte est echappe (escape) ; les noms de formes sont generes (Text n, Picture n).
  - Aucune verification de la validite XML n'est faite a l'ecriture : une valeur de couleur
    ou de police mal formee produit un fichier que PowerPoint refuse d'ouvrir.
"""
import zipfile
import datetime
from xml.sax.saxutils import escape

EMU = 914400                  # 1 pouce = 914400 EMU (English Metric Unit, unite d'Office)
SW, SH = 13.333, 7.5          # format 16:9 (13.333 x 7.5 pouces)
FONT = 'Century Gothic'       # police par defaut de tout le texte


def E(v):
    """Convertit des pouces en EMU (entier).

    Parametre : v, longueur en pouces (float).
    Retour : int, arrondi a l'EMU le plus proche (914400 EMU = 1 pouce).
    """
    return int(round(v * EMU))


def _rpr(size=14, bold=False, color='222222', italic=False, font=None, hl=None, spc=None):
    """Construit l'element <a:rPr> d'un run (style de caractere).

    Parametres :
        size   : taille en points (ecrite en centiemes : sz = size * 100).
        bold, italic : attributs b / i (0 ou 1).
        color  : couleur RRGGBB sans '#'.
        font   : police (defaut FONT, ecrite dans latin et cs).
        hl     : couleur de surlignage RRGGBB (optionnel).
        spc    : espacement des lettres en points (optionnel, ecrit en centiemes).
    Retour : chaine XML.
    """
    # Ordre des enfants de rPr impose par le schema : solidFill, highlight, latin, cs.
    return ('<a:rPr lang="fr-FR" sz="%d" b="%d" i="%d"%s dirty="0">'
            '<a:solidFill><a:srgbClr val="%s"/></a:solidFill>%s'
            '<a:latin typeface="%s"/><a:cs typeface="%s"/></a:rPr>'
            % (int(size * 100), 1 if bold else 0, 1 if italic else 0, ' spc="%d"' % (spc * 100) if spc else '',
               color, '<a:highlight><a:srgbClr val="%s"/></a:highlight>' % hl if hl else '',
               font or FONT, font or FONT))


def _paras(paras, align='l', default=None):
    """Construit les elements <a:p> d'une zone de texte.

    Parametres :
        paras   : liste de paragraphes. Un paragraphe est soit :
                  - une chaine (un seul run, style par defaut) ;
                  - une liste de runs, chaque run = (texte, {size, bold, color, italic...}) ;
                  - un dict {'runs': [...], 'bullet': True, 'align': 'ctr', 'space': 6}
                    ('space' = espacement avant le paragraphe, en points).
        align   : alignement par defaut ('l', 'ctr', 'r').
        default : style par defaut (size, bold, color...) ; les options d'un run le surchargent.
    Retour : chaine XML des paragraphes (au moins un <a:p> vide si la liste est vide).

    Piege : l'ordre des elements de <a:pPr> doit respecter le schema (spcBef avant buFont/buChar
    et buNone). C'est pourquoi l'espacement est insere par remplacement de '<a:bu'.
    """
    default = default or {}
    out = []
    for p in paras:
        opts = {}
        if isinstance(p, dict):
            opts = p
            runs = p['runs']
        elif isinstance(p, str):
            runs = [(p, {})]
        else:
            runs = p
        if isinstance(runs, str):
            runs = [(runs, {})]
        al = opts.get('align', align)
        ppr = '<a:pPr algn="%s"' % al
        if opts.get('bullet'):
            # Puce '•' avec retrait suspendu : marL = retrait du texte, indent = -retrait pour la puce.
            ppr += ' marL="228600" indent="-228600"><a:buFont typeface="Arial"/><a:buChar char="&#8226;"/>'
        else:
            ppr += '><a:buNone/>'
        if opts.get('space') is not None:
            # Insere <a:spcBef> juste avant le premier element 'a:bu...' (ordre du schema).
            ppr = ppr.replace('<a:bu', '<a:spcBef><a:spcPts val="%d"/></a:spcBef><a:bu' % (opts['space'] * 100), 1)
        ppr += '</a:pPr>'
        rr = ''
        for text, st in runs:
            s = dict(default)        # style de base du paragraphe...
            s.update(st)             # ...surcharge par le style du run
            rr += '<a:r>%s<a:t>%s</a:t></a:r>' % (_rpr(**s), escape(str(text)))
        # endParaRPr : taille de la marque de fin de paragraphe (hauteur de ligne d'un paragraphe vide)
        endsz = int(default.get('size', 14) * 100)
        out.append('<a:p>%s%s<a:endParaRPr lang="fr-FR" sz="%d" dirty="0"/></a:p>' % (ppr, rr, endsz))
    return ''.join(out) or '<a:p><a:endParaRPr lang="fr-FR"/></a:p>'


class Slide:
    """Une slide : liste de formes XML (textes, rectangles, lignes, images, tableaux).

    Chaque methode ajoute un element XML dans self.shapes (dans l'ordre d'empilement : le
    dernier ajoute est au-dessus). Les images sont referencees par self.rels (rId, type, cible).
    Les identifiants de forme commencent a 3 (self._id part de 2, incremente avant usage).
    """
    def __init__(self, prs):
        self.prs = prs
        self.shapes = []      # fragments XML des formes, dans l'ordre d'empilement
        self.rels = []        # (rId, type, target) des images ; rId1 est reserve a la disposition
        self._id = 2

    def _nid(self):
        """Renvoie un identifiant unique de forme dans la slide (incremente le compteur)."""
        self._id += 1
        return self._id

    # ------------------------------------------------------------------ shapes
    def text(self, x, y, w, h, paras, size=14, bold=False, color='222222', align='l',
             anchor='t', fill=None, line=None, inset=0.05, autofit=False, rot=0, geom='rect', alpha=None):
        """Ajoute une zone de texte (<p:sp>, txBox), eventuellement avec fond colore.

        Parametres :
            x, y, w, h : position et taille en pouces.
            paras      : texte, liste de paragraphes ou de runs (voir _paras).
            size, bold, color, align : style par defaut du texte.
            anchor     : ancrage vertical du texte ('t', 'ctr', 'b').
            fill       : couleur de fond 'RRGGBB' (None = transparent).
            line       : couleur du contour 'RRGGBB' (None = pas de contour).
            inset      : marge interne en pouces (identique sur les 4 cotes).
            autofit    : True = normAutofit (PowerPoint reduit le texte pour tenir dans la zone).
            rot        : rotation en degres (convertie en 1/60000 de degre).
            geom       : forme Office ('rect', 'homePlate', 'leftArrow'...).
            alpha      : opacite du fond en % (0-100) ; ecrite en 1/1000 de %.
        """
        sid = self._nid()
        fill_xml = ('<a:solidFill><a:srgbClr val="%s">%s</a:srgbClr></a:solidFill>'
                    % (fill, '<a:alpha val="%d"/>' % (alpha * 1000) if alpha else '') if fill else '<a:noFill/>')
        line_xml = ('<a:ln w="12700"><a:solidFill><a:srgbClr val="%s"/></a:solidFill></a:ln>' % line
                    if line else '<a:ln><a:noFill/></a:ln>')
        if isinstance(paras, str):
            paras = [paras]
        body = _paras(paras, align, {'size': size, 'bold': bold, 'color': color})
        ins = E(inset)
        fit = '<a:normAutofit/>' if autofit else ''
        self.shapes.append(
            '<p:sp><p:nvSpPr><p:cNvPr id="%d" name="Text %d"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>'
            '<p:spPr><a:xfrm%s><a:off x="%d" y="%d"/><a:ext cx="%d" cy="%d"/></a:xfrm>'
            '<a:prstGeom prst="%s"><a:avLst/></a:prstGeom>%s%s</p:spPr>'
            '<p:txBody><a:bodyPr wrap="square" lIns="%d" tIns="%d" rIns="%d" bIns="%d" anchor="%s">%s</a:bodyPr>'
            '<a:lstStyle/>%s</p:txBody></p:sp>'
            % (sid, sid, (' rot="%d"' % (rot * 60000)) if rot else '', E(x), E(y), E(w), E(h), geom,
               fill_xml, line_xml, ins, ins, ins, ins, anchor, fit, body))

    def rect(self, x, y, w, h, fill, text=None, size=14, bold=True, color='FFFFFF', align='ctr',
             anchor='ctr', line=None, geom='rect', alpha=None):
        """Forme pleine (rectangle par defaut) avec texte centre optionnel.

        Parametres : x, y, w, h (pouces), fill (RRGGBB), text (str ou None), size, bold,
        color (texte), align, anchor, line, geom, alpha : voir text(). Marge fixe 0.1 pouce.
        """
        self.text(x, y, w, h, text or '', size=size, bold=bold, color=color, align=align,
                  anchor=anchor, fill=fill, line=line, inset=0.1, geom=geom, alpha=alpha)

    def line(self, x1, y1, x2, y2, color='D0D0D8', width=1.0):
        """Ajoute un trait (<p:cxnSp>) entre deux points, en pouces.

        Parametres : (x1, y1) debut, (x2, y2) fin, color RRGGBB, width en points.
        Piege : la boite est (x1, y1, x2 - x1, y2 - y1) bornee a 0 ; un trait qui monte ou va
        vers la gauche n'a donc pas d'attribut flipH/flipV et sera dessine dans le mauvais sens.
        """
        sid = self._nid()
        self.shapes.append(
            '<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="%d" name="Line %d"/><p:cNvCxnSpPr/><p:nvPr/></p:nvCxnSpPr>'
            '<p:spPr><a:xfrm><a:off x="%d" y="%d"/><a:ext cx="%d" cy="%d"/></a:xfrm>'
            '<a:prstGeom prst="line"><a:avLst/></a:prstGeom>'
            '<a:ln w="%d"><a:solidFill><a:srgbClr val="%s"/></a:solidFill></a:ln></p:spPr></p:cxnSp>'
            % (sid, sid, E(x1), E(y1), max(E(x2 - x1), 0), max(E(y2 - y1), 0), int(width * 12700), color))

    def image(self, path, x, y, w=None, h=None):
        """Ajoute une image (<p:pic>) redimensionnee en gardant ses proportions.

        Parametres :
            path : fichier image (PNG attendu : le type MIME 'image/png' est declare dans le paquet).
            x, y : coin haut-gauche en pouces.
            w, h : taille maximale. Si un seul est donne, l'autre est deduit du ratio de l'image.
                   Si les deux sont donnes, l'image est centree et ajustee dans la boite.
        Effet de bord : enregistre l'image dans le paquet (self.prs._add_media) et ajoute une
        relation rId vers ../media/imageN.png.
        """
        from PIL import Image  # pillow est disponible (dependance de matplotlib)
        with Image.open(path) as im:
            iw, ih = im.size          # dimensions en pixels, sert uniquement au ratio
        if w and not h:
            h = w * ih / iw
        elif h and not w:
            w = h * iw / ih
        elif w and h:  # garder les proportions dans la boite
            r = min(w / iw, h / ih)   # facteur d'echelle qui fait tenir l'image dans la boite
            nw, nh = iw * r, ih * r
            x, y, w, h = x + (w - nw) / 2, y + (h - nh) / 2, nw, nh
        target = self.prs._add_media(path)
        # rId1 = disposition (voir rels_xml) ; les images prennent rId2, rId3...
        rid = 'rId%d' % (len(self.rels) + 2)
        self.rels.append((rid, 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image',
                          '../media/' + target))
        sid = self._nid()
        self.shapes.append(
            '<p:pic><p:nvPicPr><p:cNvPr id="%d" name="Picture %d"/><p:cNvPicPr><a:picLocks noChangeAspect="1"/>'
            '</p:cNvPicPr><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed="%s"/><a:stretch><a:fillRect/>'
            '</a:stretch></p:blipFill><p:spPr><a:xfrm><a:off x="%d" y="%d"/><a:ext cx="%d" cy="%d"/></a:xfrm>'
            '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>'
            % (sid, sid, rid, E(x), E(y), E(w), E(h)))

    def table(self, x, y, col_w, rows, row_h=0.3, size=10, header_fill='242A75', header_color='FFFFFF',
              cell_fills=None, cell_colors=None, bold_cells=None, align=None, band=True):
        """Ajoute un tableau (<p:graphicFrame> / <a:tbl>).

        Parametres :
            x, y      : position en pouces.
            col_w     : largeur de chaque colonne en pouces (liste) ; la largeur totale = somme.
            rows      : liste de lignes, chaque ligne = liste de str (ligne 0 = en-tete).
            row_h     : hauteur de toutes les lignes en pouces.
            size      : taille de police des cellules.
            header_fill / header_color : fond et texte de l'en-tete.
            cell_fills / cell_colors : dict {(ligne, colonne): 'RRGGBB'} pour colorer une cellule.
            bold_cells : ensemble {(ligne, colonne)} de cellules en gras.
            align     : liste d'alignements par colonne ('l', 'ctr'...) ; None = colonne 0 a
                        gauche, les autres centrees.
            band      : True = lignes paires en gris clair (bandes).
        Piege : le texte de chaque cellule est un seul run ; les retours a la ligne ne sont pas geres.
        """
        cell_fills = cell_fills or {}
        cell_colors = cell_colors or {}
        bold_cells = bold_cells or set()
        sid = self._nid()
        grid = ''.join('<a:gridCol w="%d"/>' % E(w) for w in col_w)
        trs = ''
        for ri, row in enumerate(rows):
            tcs = ''
            for ci, val in enumerate(row):
                hdr = ri == 0
                fill = cell_fills.get((ri, ci))
                if fill is None:
                    fill = header_fill if hdr else ('F3F3F8' if band and ri % 2 == 0 else 'FFFFFF')
                col = cell_colors.get((ri, ci), header_color if hdr else '222222')
                al = 'ctr' if (align is None and ci > 0) or hdr else (align[ci] if align else 'l')
                b = hdr or (ri, ci) in bold_cells
                tcs += ('<a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:pPr algn="%s"/><a:r>%s<a:t>%s</a:t></a:r>'
                        '</a:p></a:txBody><a:tcPr marL="45720" marR="45720" marT="22860" marB="22860" anchor="ctr">'
                        '<a:lnL w="6350"><a:solidFill><a:srgbClr val="D0D0DC"/></a:solidFill></a:lnL>'
                        '<a:lnR w="6350"><a:solidFill><a:srgbClr val="D0D0DC"/></a:solidFill></a:lnR>'
                        '<a:lnT w="6350"><a:solidFill><a:srgbClr val="D0D0DC"/></a:solidFill></a:lnT>'
                        '<a:lnB w="6350"><a:solidFill><a:srgbClr val="D0D0DC"/></a:solidFill></a:lnB>'
                        '<a:solidFill><a:srgbClr val="%s"/></a:solidFill></a:tcPr></a:tc>'
                        % (al, _rpr(size, b, col), escape(str(val)), fill))
            trs += '<a:tr h="%d">%s</a:tr>' % (E(row_h), tcs)
        self.shapes.append(
            '<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="%d" name="Table %d"/><p:cNvGraphicFramePr>'
            '<a:graphicFrameLocks noGrp="1"/></p:cNvGraphicFramePr><p:nvPr/></p:nvGraphicFramePr>'
            '<p:xfrm><a:off x="%d" y="%d"/><a:ext cx="%d" cy="%d"/></p:xfrm><a:graphic>'
            '<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl>'
            '<a:tblPr firstRow="1" bandRow="1"/><a:tblGrid>%s</a:tblGrid>%s</a:tbl></a:graphicData></a:graphic>'
            '</p:graphicFrame>'
            % (sid, sid, E(x), E(y), E(sum(col_w)), E(row_h * len(rows)), grid, trs))

    # ------------------------------------------------------------------ xml
    def xml(self):
        """Renvoie le XML complet de la slide (ppt/slides/slideN.xml).

        Structure : <p:sld> > <p:cSld> > <p:spTree> contenant d'abord l'en-tete obligatoire
        du groupe racine (nvGrpSpPr, id=1) puis les formes dans self.shapes ; enfin
        <p:clrMapOvr> qui indique d'utiliser le mappage de couleurs du maitre.
        """
        return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                '<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
                'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
                'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">'
                '<p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
                '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/>'
                '<a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>%s</p:spTree></p:cSld>'
                '<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>' % ''.join(self.shapes))

    def rels_xml(self):
        """Renvoie le fichier de relations de la slide (ppt/slides/_rels/slideN.xml.rels).

        rId1 = disposition 'Blank' (slideLayout1) ; les autres = images ajoutees par image().
        """
        r = ('<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/'
             'slideLayout" Target="../slideLayouts/slideLayout1.xml"/>')
        for rid, typ, tgt in self.rels:
            r += '<Relationship Id="%s" Type="%s" Target="%s"/>' % (rid, typ, tgt)
        return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">%s'
                '</Relationships>' % r)


class Presentation:
    """Presentation PowerPoint 16:9 ecrite directement en XML (pas besoin de python-pptx).

    Attributs : slides (liste de Slide), media (liste de (nom interne, chemin source)), title
    (titre des proprietes du document).
    """
    def __init__(self, title='Presentation'):
        self.slides = []
        self.media = []   # (name, path)
        self.title = title

    def add_slide(self):
        """Ajoute une slide vide a la presentation et la renvoie."""
        s = Slide(self)
        self.slides.append(s)
        return s

    def _add_media(self, path):
        """Enregistre une image dans le paquet et renvoie son nom interne 'imageN.png'.

        Piege : le nom est base sur le nombre d'images deja enregistrees ; la meme image
        ajoutee deux fois est donc copiee deux fois (pas de deduplication).
        """
        name = 'image%d.png' % (len(self.media) + 1)
        self.media.append((name, path))
        return name

    def save(self, path):
        """Ecrit le fichier .pptx (archive ZIP contenant les fichiers XML et les images).

        Parametre : path, chemin du .pptx a creer (ecrase s'il existe).
        Ordre d'ecriture : [Content_Types].xml (types de contenu par extension et par piece),
        _rels/.rels (point d'entree), docProps (metadonnees), ppt/presentation.xml (liste des
        slides, taille 16:9), ses relations, maitre, disposition, theme, puis slides et images.
        Les rId de presentation.xml.rels sont fixes : rId1 maitre, rId2 theme, rId(i+3) slide i.
        """
        n = len(self.slides)
        z = zipfile.ZipFile(path, 'w', zipfile.ZIP_DEFLATED)
        ct = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
              '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
              '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
              '<Default Extension="xml" ContentType="application/xml"/>'
              '<Default Extension="png" ContentType="image/png"/>'
              '<Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>'
              '<Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/>'
              '<Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>'
              '<Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>'
              '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>'
              '<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>'
              + ''.join('<Override PartName="/ppt/slides/slide%d.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>' % (i + 1) for i in range(n))
              + '</Types>')
        z.writestr('[Content_Types].xml', ct)
        z.writestr('_rels/.rels',
                   '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                   '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                   '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/>'
                   '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>'
                   '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>'
                   '</Relationships>')
        now = datetime.datetime.utcnow().strftime('%Y-%m-%dT%H:%M:%SZ')
        z.writestr('docProps/core.xml',
                   '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                   '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" '
                   'xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" '
                   'xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">'
                   '<dc:title>%s</dc:title><dc:creator>Correlation App EMVCo</dc:creator>'
                   '<dcterms:created xsi:type="dcterms:W3CDTF">%s</dcterms:created>'
                   '<dcterms:modified xsi:type="dcterms:W3CDTF">%s</dcterms:modified></cp:coreProperties>'
                   % (escape(self.title), now, now))
        z.writestr('docProps/app.xml',
                   '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                   '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties">'
                   '<Application>Correlation App EMVCo</Application><Slides>%d</Slides></Properties>' % n)
        z.writestr('ppt/presentation.xml',
                   '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                   '<p:presentation xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
                   'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
                   'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" saveSubsetFonts="1">'
                   '<p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>'
                   '<p:sldIdLst>%s</p:sldIdLst>'
                   '<p:sldSz cx="%d" cy="%d"/><p:notesSz cx="6858000" cy="9144000"/>'
                   '<p:defaultTextStyle><a:defPPr><a:defRPr lang="fr-FR"/></a:defPPr></p:defaultTextStyle>'
                   '</p:presentation>'
                   % (''.join('<p:sldId id="%d" r:id="rId%d"/>' % (256 + i, i + 3) for i in range(n)),
                      E(SW), E(SH)))
        z.writestr('ppt/_rels/presentation.xml.rels',
                   '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                   '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                   '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="slideMasters/slideMaster1.xml"/>'
                   '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="theme/theme1.xml"/>'
                   + ''.join('<Relationship Id="rId%d" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide%d.xml"/>' % (i + 3, i + 1) for i in range(n))
                   + '</Relationships>')
        z.writestr('ppt/slideMasters/slideMaster1.xml', MASTER)
        z.writestr('ppt/slideMasters/_rels/slideMaster1.xml.rels',
                   '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                   '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                   '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>'
                   '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="../theme/theme1.xml"/>'
                   '</Relationships>')
        z.writestr('ppt/slideLayouts/slideLayout1.xml', LAYOUT)
        z.writestr('ppt/slideLayouts/_rels/slideLayout1.xml.rels',
                   '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                   '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                   '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="../slideMasters/slideMaster1.xml"/>'
                   '</Relationships>')
        z.writestr('ppt/theme/theme1.xml', THEME)
        for i, s in enumerate(self.slides):
            z.writestr('ppt/slides/slide%d.xml' % (i + 1), s.xml())
            z.writestr('ppt/slides/_rels/slide%d.xml.rels' % (i + 1), s.rels_xml())
        for name, p in self.media:
            z.write(p, 'ppt/media/' + name)
        z.close()


# Arbre de formes vide (groupe racine obligatoire) : utilise par le maitre et la disposition.
_SPTREE_EMPTY = ('<p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
                 '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/>'
                 '<a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr></p:spTree></p:cSld>')
_NS = ('xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
       'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
       'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"')

# Maitre des diapositives minimal : pas de decor, tailles de texte par defaut (titre 32 pt,
# corps 18 pt). Les tailles reelles sont donnees par run dans les slides.
MASTER = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:sldMaster %s>%s'
          '<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" '
          'accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>'
          '<p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst>'
          '<p:txStyles><p:titleStyle><a:lvl1pPr><a:defRPr sz="3200"/></a:lvl1pPr></p:titleStyle>'
          '<p:bodyStyle><a:lvl1pPr><a:defRPr sz="1800"/></a:lvl1pPr></p:bodyStyle>'
          '<p:otherStyle><a:lvl1pPr><a:defRPr sz="1800"/></a:lvl1pPr></p:otherStyle></p:txStyles></p:sldMaster>'
          % (_NS, _SPTREE_EMPTY))
LAYOUT = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:sldLayout %s type="blank" preserve="1">'
          '%s<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sldLayout>'
          % (_NS, _SPTREE_EMPTY.replace('<p:cSld>', '<p:cSld name="Blank">')))
# Theme : palette 'Correlation' (dk1/lt1 = texte/fond, dk2/accent1 = bleu marine 242A75,
# accent2 = vert-bleu, accent3 = cyan, accent4 = orange, accent5 = rouge, accent6 = mauve) et
# police unique FONT pour les polices majeure et mineure. fmtScheme : 3 styles de remplissage,
# lignes, effets et fonds, requis par le schema meme si minimal.
THEME = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
         '<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Correlation">'
         '<a:themeElements><a:clrScheme name="Correlation">'
         '<a:dk1><a:srgbClr val="222222"/></a:dk1><a:lt1><a:srgbClr val="FFFFFF"/></a:lt1>'
         '<a:dk2><a:srgbClr val="242A75"/></a:dk2><a:lt2><a:srgbClr val="F3F3F8"/></a:lt2>'
         '<a:accent1><a:srgbClr val="242A75"/></a:accent1><a:accent2><a:srgbClr val="00A88F"/></a:accent2>'
         '<a:accent3><a:srgbClr val="12B5D6"/></a:accent3><a:accent4><a:srgbClr val="FFA300"/></a:accent4>'
         '<a:accent5><a:srgbClr val="E63946"/></a:accent5><a:accent6><a:srgbClr val="7B78B0"/></a:accent6>'
         '<a:hlink><a:srgbClr val="12B5D6"/></a:hlink><a:folHlink><a:srgbClr val="7B78B0"/></a:folHlink>'
         '</a:clrScheme><a:fontScheme name="Correlation"><a:majorFont><a:latin typeface="%s"/><a:ea typeface=""/>'
         '<a:cs typeface=""/></a:majorFont><a:minorFont><a:latin typeface="%s"/><a:ea typeface=""/><a:cs typeface=""/>'
         '</a:minorFont></a:fontScheme><a:fmtScheme name="Office"><a:fillStyleLst>'
         '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill>'
         '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst><a:lnStyleLst>'
         '<a:ln w="6350"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln>'
         '<a:ln w="12700"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln>'
         '<a:ln w="19050"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln></a:lnStyleLst>'
         '<a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle>'
         '<a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst><a:bgFillStyleLst>'
         '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill>'
         '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:bgFillStyleLst></a:fmtScheme></a:themeElements>'
         '</a:theme>' % (FONT, FONT))
