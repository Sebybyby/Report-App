"""Mini PowerPoint (.pptx) writer with no external library: the OOXML files are written by hand in a zip.

Supports text boxes, colored shapes, PNG images, tables and lines. Coordinates are in inches on a
16:9 slide of SW x SH inches. Usage:
    prs = Presentation('Title'); s = prs.add_slide(); s.text(0.5, 0.5, 6, 1, 'Hello'); prs.save('out.pptx')

Paragraphs (argument 'paras' of Slide.text) can be:
  - a string;
  - a list of runs, each run = (text, {size, bold, color, italic, font, hl, spc});
  - a dict {'runs': [...], 'bullet': True, 'align': 'ctr', 'space': 6}   (space = points before the paragraph)
"""
import datetime
import zipfile
from xml.sax.saxutils import escape

EMU = 914400                  # 1 inch = 914400 EMU (Office unit)
SW, SH = 13.333, 7.5          # 16:9 slide size (inches)
FONT = 'Century Gothic'
REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
PKG_REL = 'http://schemas.openxmlformats.org/package/2006/relationships'
NS = ('xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="%s" '
      'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"' % REL)
XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
EMPTY_TREE = ('<p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
              '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/>'
              '<a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr></p:spTree></p:cSld>')


def E(v):
    """Inches -> EMU."""
    return int(round(v * EMU))


def _rels(items):
    """Relationships file: items = [(id, type, target)]."""
    return XML + '<Relationships xmlns="%s">%s</Relationships>' % (PKG_REL, ''.join(
        '<Relationship Id="%s" Type="%s" Target="%s"/>' % it for it in items))


def _rpr(size=14, bold=False, color='222222', italic=False, font=None, hl=None, spc=None):
    """Character style (<a:rPr>). size in points, color 'RRGGBB', hl = highlight color, spc = letter spacing."""
    return ('<a:rPr lang="en-US" sz="%d" b="%d" i="%d"%s dirty="0">'
            '<a:solidFill><a:srgbClr val="%s"/></a:solidFill>%s'
            '<a:latin typeface="%s"/><a:cs typeface="%s"/></a:rPr>'
            % (int(size * 100), 1 if bold else 0, 1 if italic else 0, ' spc="%d"' % (spc * 100) if spc else '',
               color, '<a:highlight><a:srgbClr val="%s"/></a:highlight>' % hl if hl else '',
               font or FONT, font or FONT))


def _paras(paras, align='l', default=None):
    """Paragraphs -> <a:p> elements (see the module docstring for the accepted forms)."""
    default = default or {}
    out = []
    for p in paras:
        opts = p if isinstance(p, dict) else {}
        runs = p['runs'] if isinstance(p, dict) else p
        if isinstance(runs, str):
            runs = [(runs, {})]
        ppr = '<a:pPr algn="%s"' % opts.get('align', align)
        if opts.get('bullet'):
            ppr += ' marL="228600" indent="-228600"><a:buFont typeface="Arial"/><a:buChar char="&#8226;"/>'
        else:
            ppr += '><a:buNone/>'
        if opts.get('space') is not None:     # <a:spcBef> must come before the bullet elements
            ppr = ppr.replace('<a:bu', '<a:spcBef><a:spcPts val="%d"/></a:spcBef><a:bu' % (opts['space'] * 100), 1)
        rr = ''.join('<a:r>%s<a:t>%s</a:t></a:r>' % (_rpr(**dict(default, **st)), escape(str(text)))
                     for text, st in runs)
        out.append('<a:p>%s</a:pPr>%s<a:endParaRPr lang="en-US" sz="%d" dirty="0"/></a:p>'
                   % (ppr, rr, int(default.get('size', 14) * 100)))
    return ''.join(out) or '<a:p><a:endParaRPr lang="en-US"/></a:p>'


class Slide:
    """One slide = list of XML shapes (the last added is on top). Images are linked through self.rels."""

    def __init__(self, prs):
        self.prs = prs
        self.shapes = []
        self.rels = []        # (rId, type, target); rId1 is the layout
        self._id = 2

    def _nid(self):
        self._id += 1
        return self._id

    def text(self, x, y, w, h, paras, size=14, bold=False, color='222222', align='l',
             anchor='t', fill=None, line=None, inset=0.05, autofit=False, rot=0, geom='rect', alpha=None):
        """Text box. anchor = 't' / 'ctr' / 'b'; fill / line = background / border color (None = none);
        autofit = shrink the text to fit; geom = Office shape ('rect', 'homePlate', 'leftArrow'...);
        alpha = background opacity (%)."""
        sid = self._nid()
        fill_xml = ('<a:solidFill><a:srgbClr val="%s">%s</a:srgbClr></a:solidFill>'
                    % (fill, '<a:alpha val="%d"/>' % (alpha * 1000) if alpha else '') if fill else '<a:noFill/>')
        line_xml = ('<a:ln w="12700"><a:solidFill><a:srgbClr val="%s"/></a:solidFill></a:ln>' % line
                    if line else '<a:ln><a:noFill/></a:ln>')
        body = _paras([paras] if isinstance(paras, str) else paras, align, {'size': size, 'bold': bold, 'color': color})
        ins = E(inset)
        self.shapes.append(
            '<p:sp><p:nvSpPr><p:cNvPr id="%d" name="Text %d"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>'
            '<p:spPr><a:xfrm%s><a:off x="%d" y="%d"/><a:ext cx="%d" cy="%d"/></a:xfrm>'
            '<a:prstGeom prst="%s"><a:avLst/></a:prstGeom>%s%s</p:spPr>'
            '<p:txBody><a:bodyPr wrap="square" lIns="%d" tIns="%d" rIns="%d" bIns="%d" anchor="%s">%s</a:bodyPr>'
            '<a:lstStyle/>%s</p:txBody></p:sp>'
            % (sid, sid, (' rot="%d"' % (rot * 60000)) if rot else '', E(x), E(y), E(w), E(h), geom,
               fill_xml, line_xml, ins, ins, ins, ins, anchor, '<a:normAutofit/>' if autofit else '', body))

    def rect(self, x, y, w, h, fill, text=None, size=14, bold=True, color='FFFFFF', align='ctr',
             anchor='ctr', line=None, geom='rect', alpha=None):
        """Filled shape with optional centered text."""
        self.text(x, y, w, h, text or '', size=size, bold=bold, color=color, align=align,
                  anchor=anchor, fill=fill, line=line, inset=0.1, geom=geom, alpha=alpha)

    def line(self, x1, y1, x2, y2, color='D0D0D8', width=1.0):
        """Straight line (only left-to-right / top-to-bottom: no flip support)."""
        sid = self._nid()
        self.shapes.append(
            '<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="%d" name="Line %d"/><p:cNvCxnSpPr/><p:nvPr/></p:nvCxnSpPr>'
            '<p:spPr><a:xfrm><a:off x="%d" y="%d"/><a:ext cx="%d" cy="%d"/></a:xfrm>'
            '<a:prstGeom prst="line"><a:avLst/></a:prstGeom>'
            '<a:ln w="%d"><a:solidFill><a:srgbClr val="%s"/></a:solidFill></a:ln></p:spPr></p:cxnSp>'
            % (sid, sid, E(x1), E(y1), max(E(x2 - x1), 0), max(E(y2 - y1), 0), int(width * 12700), color))

    def image(self, path, x, y, w=None, h=None):
        """PNG image. With w and h, the image is fitted and centered in the box (ratio kept)."""
        from PIL import Image
        with Image.open(path) as im:
            iw, ih = im.size
        if w and not h:
            h = w * ih / iw
        elif h and not w:
            w = h * iw / ih
        elif w and h:
            r = min(w / iw, h / ih)
            x, y, w, h = x + (w - iw * r) / 2, y + (h - ih * r) / 2, iw * r, ih * r
        rid = 'rId%d' % (len(self.rels) + 2)
        self.rels.append((rid, REL + '/image', '../media/' + self.prs._add_media(path)))
        sid = self._nid()
        self.shapes.append(
            '<p:pic><p:nvPicPr><p:cNvPr id="%d" name="Picture %d"/><p:cNvPicPr><a:picLocks noChangeAspect="1"/>'
            '</p:cNvPicPr><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed="%s"/><a:stretch><a:fillRect/>'
            '</a:stretch></p:blipFill><p:spPr><a:xfrm><a:off x="%d" y="%d"/><a:ext cx="%d" cy="%d"/></a:xfrm>'
            '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>'
            % (sid, sid, rid, E(x), E(y), E(w), E(h)))

    def table(self, x, y, col_w, rows, row_h=0.3, size=10, header_fill='242A75', header_color='FFFFFF',
              cell_fills=None, cell_colors=None, bold_cells=None, align=None, band=True):
        """Table. rows = list of lists of str (row 0 = header); col_w = column widths (inches).
        cell_fills / cell_colors = {(row, col): 'RRGGBB'}; bold_cells = {(row, col)};
        align = alignment per column (default: column 0 left, others centered); band = grey even rows."""
        cell_fills, cell_colors, bold_cells = cell_fills or {}, cell_colors or {}, bold_cells or set()
        sid = self._nid()
        border = ''.join('<a:ln%s w="6350"><a:solidFill><a:srgbClr val="D0D0DC"/></a:solidFill></a:ln%s>' % (s, s)
                         for s in 'LRTB')
        trs = ''
        for ri, row in enumerate(rows):
            hdr = ri == 0
            tcs = ''
            for ci, val in enumerate(row):
                fill = cell_fills.get((ri, ci))
                if fill is None:
                    fill = header_fill if hdr else ('F3F3F8' if band and ri % 2 == 0 else 'FFFFFF')
                col = cell_colors.get((ri, ci), header_color if hdr else '222222')
                al = 'ctr' if (align is None and ci > 0) or hdr else (align[ci] if align else 'l')
                tcs += ('<a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:pPr algn="%s"/><a:r>%s<a:t>%s</a:t></a:r>'
                        '</a:p></a:txBody><a:tcPr marL="45720" marR="45720" marT="22860" marB="22860" anchor="ctr">'
                        '%s<a:solidFill><a:srgbClr val="%s"/></a:solidFill></a:tcPr></a:tc>'
                        % (al, _rpr(size, hdr or (ri, ci) in bold_cells, col), escape(str(val)), border, fill))
            trs += '<a:tr h="%d">%s</a:tr>' % (E(row_h), tcs)
        self.shapes.append(
            '<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="%d" name="Table %d"/><p:cNvGraphicFramePr>'
            '<a:graphicFrameLocks noGrp="1"/></p:cNvGraphicFramePr><p:nvPr/></p:nvGraphicFramePr>'
            '<p:xfrm><a:off x="%d" y="%d"/><a:ext cx="%d" cy="%d"/></p:xfrm><a:graphic>'
            '<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl>'
            '<a:tblPr firstRow="1" bandRow="1"/><a:tblGrid>%s</a:tblGrid>%s</a:tbl></a:graphicData></a:graphic>'
            '</p:graphicFrame>'
            % (sid, sid, E(x), E(y), E(sum(col_w)), E(row_h * len(rows)),
               ''.join('<a:gridCol w="%d"/>' % E(w) for w in col_w), trs))

    def xml(self):
        return (XML + '<p:sld %s>%s<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>'
                % (NS, EMPTY_TREE.replace('</p:spTree>', ''.join(self.shapes) + '</p:spTree>')))

    def rels_xml(self):
        return _rels([('rId1', REL + '/slideLayout', '../slideLayouts/slideLayout1.xml')] + self.rels)


class Presentation:
    """16:9 presentation: a list of slides + the images to embed."""

    def __init__(self, title='Presentation'):
        self.slides = []
        self.media = []       # (internal name, source path)
        self.title = title

    def add_slide(self):
        s = Slide(self)
        self.slides.append(s)
        return s

    def _add_media(self, path):
        name = 'image%d.png' % (len(self.media) + 1)
        self.media.append((name, path))
        return name

    def save(self, path):
        """Write the .pptx (zip of XML files + images)."""
        n = len(self.slides)
        ct = 'application/vnd.openxmlformats-officedocument.'
        parts = [('/ppt/presentation.xml', ct + 'presentationml.presentation.main+xml'),
                 ('/ppt/slideMasters/slideMaster1.xml', ct + 'presentationml.slideMaster+xml'),
                 ('/ppt/slideLayouts/slideLayout1.xml', ct + 'presentationml.slideLayout+xml'),
                 ('/ppt/theme/theme1.xml', ct + 'theme+xml'),
                 ('/docProps/core.xml', 'application/vnd.openxmlformats-package.core-properties+xml'),
                 ('/docProps/app.xml', ct + 'extended-properties+xml')]
        parts += [('/ppt/slides/slide%d.xml' % (i + 1), ct + 'presentationml.slide+xml') for i in range(n)]
        now = datetime.datetime.utcnow().strftime('%Y-%m-%dT%H:%M:%SZ')
        with zipfile.ZipFile(path, 'w', zipfile.ZIP_DEFLATED) as z:
            z.writestr('[Content_Types].xml', XML + (
                '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
                '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
                '<Default Extension="xml" ContentType="application/xml"/>'
                '<Default Extension="png" ContentType="image/png"/>%s</Types>'
                % ''.join('<Override PartName="%s" ContentType="%s"/>' % p for p in parts)))
            z.writestr('_rels/.rels', _rels([
                ('rId1', REL + '/officeDocument', 'ppt/presentation.xml'),
                ('rId2', PKG_REL + '/metadata/core-properties', 'docProps/core.xml'),
                ('rId3', REL + '/extended-properties', 'docProps/app.xml')]))
            z.writestr('docProps/core.xml', XML + (
                '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/'
                'core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/'
                'terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">'
                '<dc:title>%s</dc:title><dc:creator>Correlation App EMVCo</dc:creator>'
                '<dcterms:created xsi:type="dcterms:W3CDTF">%s</dcterms:created>'
                '<dcterms:modified xsi:type="dcterms:W3CDTF">%s</dcterms:modified></cp:coreProperties>'
                % (escape(self.title), now, now)))
            z.writestr('docProps/app.xml', XML + (
                '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties">'
                '<Application>Correlation App EMVCo</Application><Slides>%d</Slides></Properties>' % n))
            z.writestr('ppt/presentation.xml', XML + (
                '<p:presentation %s saveSubsetFonts="1">'
                '<p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>'
                '<p:sldIdLst>%s</p:sldIdLst><p:sldSz cx="%d" cy="%d"/><p:notesSz cx="6858000" cy="9144000"/>'
                '<p:defaultTextStyle><a:defPPr><a:defRPr lang="en-US"/></a:defPPr></p:defaultTextStyle>'
                '</p:presentation>'
                % (NS, ''.join('<p:sldId id="%d" r:id="rId%d"/>' % (256 + i, i + 3) for i in range(n)), E(SW), E(SH))))
            z.writestr('ppt/_rels/presentation.xml.rels', _rels(
                [('rId1', REL + '/slideMaster', 'slideMasters/slideMaster1.xml'), ('rId2', REL + '/theme', 'theme/theme1.xml')]
                + [('rId%d' % (i + 3), REL + '/slide', 'slides/slide%d.xml' % (i + 1)) for i in range(n)]))
            z.writestr('ppt/slideMasters/slideMaster1.xml', MASTER)
            z.writestr('ppt/slideMasters/_rels/slideMaster1.xml.rels', _rels(
                [('rId1', REL + '/slideLayout', '../slideLayouts/slideLayout1.xml'),
                 ('rId2', REL + '/theme', '../theme/theme1.xml')]))
            z.writestr('ppt/slideLayouts/slideLayout1.xml', LAYOUT)
            z.writestr('ppt/slideLayouts/_rels/slideLayout1.xml.rels', _rels(
                [('rId1', REL + '/slideMaster', '../slideMasters/slideMaster1.xml')]))
            z.writestr('ppt/theme/theme1.xml', THEME)
            for i, s in enumerate(self.slides):
                z.writestr('ppt/slides/slide%d.xml' % (i + 1), s.xml())
                z.writestr('ppt/slides/_rels/slide%d.xml.rels' % (i + 1), s.rels_xml())
            for name, p in self.media:
                z.write(p, 'ppt/media/' + name)


# Minimal master / layout / theme required by PowerPoint (no decoration: everything is drawn on the slides).
MASTER = (XML + '<p:sldMaster %s>%s'
          '<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" '
          'accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>'
          '<p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst>'
          '<p:txStyles><p:titleStyle><a:lvl1pPr><a:defRPr sz="3200"/></a:lvl1pPr></p:titleStyle>'
          '<p:bodyStyle><a:lvl1pPr><a:defRPr sz="1800"/></a:lvl1pPr></p:bodyStyle>'
          '<p:otherStyle><a:lvl1pPr><a:defRPr sz="1800"/></a:lvl1pPr></p:otherStyle></p:txStyles></p:sldMaster>'
          % (NS, EMPTY_TREE))
LAYOUT = (XML + '<p:sldLayout %s type="blank" preserve="1">%s<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>'
          '</p:sldLayout>' % (NS, EMPTY_TREE.replace('<p:cSld>', '<p:cSld name="Blank">')))
_FILL3 = '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>' * 3
THEME = (XML + '<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Correlation">'
         '<a:themeElements><a:clrScheme name="Correlation">'
         '<a:dk1><a:srgbClr val="222222"/></a:dk1><a:lt1><a:srgbClr val="FFFFFF"/></a:lt1>'
         '<a:dk2><a:srgbClr val="242A75"/></a:dk2><a:lt2><a:srgbClr val="F3F3F8"/></a:lt2>'
         '<a:accent1><a:srgbClr val="242A75"/></a:accent1><a:accent2><a:srgbClr val="00A88F"/></a:accent2>'
         '<a:accent3><a:srgbClr val="12B5D6"/></a:accent3><a:accent4><a:srgbClr val="FFA300"/></a:accent4>'
         '<a:accent5><a:srgbClr val="E63946"/></a:accent5><a:accent6><a:srgbClr val="7B78B0"/></a:accent6>'
         '<a:hlink><a:srgbClr val="12B5D6"/></a:hlink><a:folHlink><a:srgbClr val="7B78B0"/></a:folHlink>'
         '</a:clrScheme><a:fontScheme name="Correlation"><a:majorFont><a:latin typeface="%s"/><a:ea typeface=""/>'
         '<a:cs typeface=""/></a:majorFont><a:minorFont><a:latin typeface="%s"/><a:ea typeface=""/><a:cs typeface=""/>'
         '</a:minorFont></a:fontScheme><a:fmtScheme name="Office"><a:fillStyleLst>%s</a:fillStyleLst><a:lnStyleLst>'
         '<a:ln w="6350"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln>'
         '<a:ln w="12700"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln>'
         '<a:ln w="19050"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln></a:lnStyleLst>'
         '<a:effectStyleLst>%s</a:effectStyleLst><a:bgFillStyleLst>%s</a:bgFillStyleLst></a:fmtScheme>'
         '</a:themeElements></a:theme>'
         % (FONT, FONT, _FILL3, '<a:effectStyle><a:effectLst/></a:effectStyle>' * 3, _FILL3))
