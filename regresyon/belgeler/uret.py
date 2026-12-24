# Microsoft Word karşılaştırması için 5 zorluk seviyesinde DOCX üretir.
# Grafikler Word'ün kendi grafik bölümleri (DrawingML chart), dipnotlar gerçek Word dipnotlarıdır.
import io, os, re, sys, zipfile, random, math
from docx import Document
from docx.shared import Pt, Cm, RGBColor, Emu
from docx.enum.section import WD_ORIENT, WD_SECTION
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement, parse_xml
from docx.opc.part import Part
from docx.opc.packuri import PackURI
from PIL import Image, ImageDraw, ImageFilter

OUT = sys.argv[1]
IMG = '/tmp/wl-img'
os.makedirs(OUT, exist_ok=True); os.makedirs(IMG, exist_ok=True)
random.seed(7)
TR = 'Çağrı Şükrü İğdır’da öğle yemeğinde ılık çorba içti; ÇĞİÖŞÜ çğıöşü “tırnak” ve 1.234,56 ₺. '
LOREM = ('Bu paragraf, belge dönüştürmede satır kırılımı, hece bölme, iki yana yaslama ve sayfa sonu '
         'davranışını sınamak için yazıldı. Rakamlar 2026, %18 ve 3,75 gibi değerler içerir. ')
NS = {'c': 'http://schemas.openxmlformats.org/drawingml/2006/chart',
      'a': 'http://schemas.openxmlformats.org/drawingml/2006/main',
      'r': 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'}
RT_CHART = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart'
CT_CHART = 'application/vnd.openxmlformats-officedocument.drawingml.chart+xml'

# ---------- görseller ----------
def photo(path, w, h, seed, quality=88):
    rnd = random.Random(seed)
    im = Image.new('RGB', (w, h))
    d = ImageDraw.Draw(im)
    for y in range(h):  # gökyüzü geçişi
        t = y / h
        d.line([(0, y), (w, y)], fill=(int(40 + 120 * t), int(90 + 100 * t), int(200 - 80 * t)))
    for _ in range(40):
        x, y, r = rnd.randint(0, w), rnd.randint(h // 3, h), rnd.randint(h // 20, h // 5)
        d.ellipse([x - r, y - r, x + r, y + r], fill=(rnd.randint(20, 120), rnd.randint(80, 180), rnd.randint(20, 90)))
    im = im.filter(ImageFilter.GaussianBlur(radius=max(1, w // 600)))
    im.save(path, quality=quality)

def diagram(path, w=1200, h=700):
    im = Image.new('RGB', (w, h), 'white'); d = ImageDraw.Draw(im)
    for i, (lbl, col) in enumerate([('Belge', (37, 99, 235)), ('Motor', (22, 163, 74)), ('PDF', (217, 119, 6))]):
        x = 80 + i * 380
        d.rounded_rectangle([x, 260, x + 280, 440], 24, fill=col)
        from PIL import ImageFont
        d.text((x + 140, 350), lbl, fill='white', anchor='mm', font=ImageFont.truetype('/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf', 44))
        if i < 2:
            d.line([(x + 285, 350), (x + 375, 350)], fill='black', width=6)
            d.polygon([(x + 375, 335), (x + 375, 365), (x + 395, 350)], fill='black')
    im.save(path)

def logo(path, size=600):
    im = Image.new('RGBA', (size, size), (0, 0, 0, 0)); d = ImageDraw.Draw(im)
    d.ellipse([20, 20, size - 20, size - 20], fill=(220, 38, 38, 200))
    d.rectangle([size // 4, size // 2 - 40, 3 * size // 4, size // 2 + 40], fill=(255, 255, 255, 255))
    im.save(path)

# ---------- yardımcılar ----------
def run(p, text, font=None, size=None, bold=False, italic=False, color=None, under=False, highlight=None):
    r = p.add_run(text)
    if bold: r.bold = True
    if italic: r.italic = True
    if under: r.underline = True
    if font:
        r.font.name = font
        rp = r._r.get_or_add_rPr(); rf = rp.find(qn('w:rFonts'))
        for k in ('w:ascii', 'w:hAnsi', 'w:cs', 'w:eastAsia'): rf.set(qn(k), font)
    if size: r.font.size = Pt(size)
    if color: r.font.color.rgb = RGBColor.from_string(color)
    if highlight:
        from docx.enum.text import WD_COLOR_INDEX
        r.font.highlight_color = getattr(WD_COLOR_INDEX, highlight.upper())
    return r

def field(p, instr, cached='1'):
    def r_(child):
        r = OxmlElement('w:r'); r.append(child); p._p.append(r)
    b = OxmlElement('w:fldChar'); b.set(qn('w:fldCharType'), 'begin'); r_(b)
    i = OxmlElement('w:instrText'); i.set(qn('xml:space'), 'preserve'); i.text = f' {instr} '; r_(i)
    s = OxmlElement('w:fldChar'); s.set(qn('w:fldCharType'), 'separate'); r_(s)
    t = OxmlElement('w:t'); t.text = cached; r_(t)
    e = OxmlElement('w:fldChar'); e.set(qn('w:fldCharType'), 'end'); r_(e)

def shade(cell, hexcol):
    tcPr = cell._tc.get_or_add_tcPr(); s = OxmlElement('w:shd')
    s.set(qn('w:val'), 'clear'); s.set(qn('w:color'), 'auto'); s.set(qn('w:fill'), hexcol); tcPr.append(s)

def header_footer(sec, title):
    hp = sec.header.paragraphs[0]; hp.text = ''
    run(hp, title, font='Calibri', size=9, color='555555')
    fp = sec.footer.paragraphs[0]; fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run(fp, 'Sayfa ', size=9); field(fp, 'PAGE'); run(fp, ' / ', size=9); field(fp, 'NUMPAGES')

class Notes:
    """Gerçek Word dipnotları: metne başvuru koyar, footnotes.xml kaydeden sonradan eklenir."""
    def __init__(self): self.items = []
    def add(self, p, text):
        n = len(self.items) + 1; self.items.append(text)
        r = OxmlElement('w:r'); rp = OxmlElement('w:rPr'); va = OxmlElement('w:vertAlign'); va.set(qn('w:val'), 'superscript')
        rp.append(va); r.append(rp); ref = OxmlElement('w:footnoteReference'); ref.set(qn('w:id'), str(n)); r.append(ref)
        p._p.append(r)
    def xml(self):
        W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
        body = ['<w:footnote w:type="separator" w:id="-1"><w:p><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr><w:r><w:separator/></w:r></w:p></w:footnote>',
                '<w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>']
        for i, t in enumerate(self.items, 1):
            t = t.replace('&', '&amp;').replace('<', '&lt;')
            body.append(f'<w:footnote w:id="{i}"><w:p><w:pPr><w:spacing w:after="0"/></w:pPr><w:r><w:rPr><w:vertAlign w:val="superscript"/><w:sz w:val="18"/></w:rPr><w:footnoteRef/></w:r>'
                        f'<w:r><w:rPr><w:sz w:val="18"/></w:rPr><w:t xml:space="preserve"> {t}</w:t></w:r></w:p></w:footnote>')
        return f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:footnotes {W}>' + ''.join(body) + '</w:footnotes>'

def finish(doc, notes, path):
    buf = io.BytesIO(); doc.save(buf)
    if not notes.items:
        open(path, 'wb').write(buf.getvalue()); return
    zin = zipfile.ZipFile(io.BytesIO(buf.getvalue()))
    zout = zipfile.ZipFile(path, 'w', zipfile.ZIP_DEFLATED)
    for it in zin.infolist():
        data = zin.read(it.filename)
        if it.filename == '[Content_Types].xml':
            data = data.replace(b'</Types>', b'<Override PartName="/word/footnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"/></Types>')
        if it.filename == 'word/_rels/document.xml.rels':
            data = data.replace(b'</Relationships>', b'<Relationship Id="rIdFn1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes" Target="footnotes.xml"/></Relationships>')
        zout.writestr(it, data)
    zout.writestr('word/footnotes.xml', notes.xml().encode('utf-8'))
    zout.close()

_chart_n = [0]
def chart(doc, kind, title, cats, series, w_cm=15, h_cm=8):
    """kind: bar | col | line | pie. series: [(ad, [değerler])]. Veriler grafiğin içinde saklanır."""
    _chart_n[0] += 1; n = _chart_n[0]
    esc = lambda s: s.replace('&', '&amp;').replace('<', '&lt;')
    def strlit(vals):
        return f'<c:strLit><c:ptCount val="{len(vals)}"/>' + ''.join(f'<c:pt idx="{i}"><c:v>{esc(v)}</c:v></c:pt>' for i, v in enumerate(vals)) + '</c:strLit>'
    def numlit(vals):
        return f'<c:numLit><c:formatCode>General</c:formatCode><c:ptCount val="{len(vals)}"/>' + ''.join(f'<c:pt idx="{i}"><c:v>{v}</c:v></c:pt>' for i, v in enumerate(vals)) + '</c:numLit>'
    colors = ['2563EB', 'DC2626', '16A34A', 'D97706', '7C3AED', '0891B2']
    sers = []
    for i, (name, vals) in enumerate(series):
        sp = '' if kind == 'pie' else (f'<c:spPr><a:ln w="28575"><a:solidFill><a:srgbClr val="{colors[i]}"/></a:solidFill></a:ln></c:spPr>' if kind == 'line'
                                        else f'<c:spPr><a:solidFill><a:srgbClr val="{colors[i]}"/></a:solidFill></c:spPr>')
        marker = '<c:marker><c:symbol val="circle"/><c:size val="6"/></c:marker>' if kind == 'line' else ''
        dpts = ''
        if kind == 'pie':
            dpts = ''.join(f'<c:dPt><c:idx val="{k}"/><c:bubble3D val="0"/><c:spPr><a:solidFill><a:srgbClr val="{colors[k % 6]}"/></a:solidFill></c:spPr></c:dPt>' for k in range(len(cats)))
        dlbls = ('<c:dLbls><c:numFmt formatCode="0%" sourceLinked="0"/><c:showLegendKey val="0"/><c:showVal val="0"/><c:showCatName val="0"/><c:showSerName val="0"/><c:showPercent val="1"/><c:showBubbleSize val="0"/></c:dLbls>' if kind == 'pie' else '')
        smooth = '<c:smooth val="0"/>' if kind == 'line' else ''
        inv = '<c:invertIfNegative val="0"/>' if kind in ('bar', 'col') else ''
        sers.append(f'<c:ser><c:idx val="{i}"/><c:order val="{i}"/><c:tx><c:v>{esc(name)}</c:v></c:tx>{sp}{inv}{marker}{dpts}{dlbls}'
                    f'<c:cat>{strlit(cats)}</c:cat><c:val>{numlit(vals)}</c:val>{smooth}</c:ser>')
    axes = ('<c:axId val="5001"/><c:axId val="5002"/>')
    if kind in ('bar', 'col'):
        body = (f'<c:barChart><c:barDir val="{"bar" if kind == "bar" else "col"}"/><c:grouping val="clustered"/><c:varyColors val="0"/>'
                + ''.join(sers) + '<c:gapWidth val="80"/>' + axes + '</c:barChart>')
    elif kind == 'line':
        body = '<c:lineChart><c:grouping val="standard"/><c:varyColors val="0"/>' + ''.join(sers) + '<c:marker val="1"/>' + axes + '</c:lineChart>'
    else:
        body = '<c:pieChart><c:varyColors val="1"/>' + ''.join(sers) + '<c:firstSliceAng val="0"/></c:pieChart>'
    if kind != 'pie':
        catpos, valpos = ('l', 'b') if kind == 'bar' else ('b', 'l')
        body += (f'<c:catAx><c:axId val="5001"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="{catpos}"/>'
                 '<c:numFmt formatCode="General" sourceLinked="0"/><c:majorTickMark val="out"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/>'
                 '<c:crossAx val="5002"/><c:crosses val="autoZero"/><c:auto val="1"/><c:lblAlgn val="ctr"/><c:lblOffset val="100"/><c:noMultiLvlLbl val="0"/></c:catAx>'
                 f'<c:valAx><c:axId val="5002"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="{valpos}"/>'
                 '<c:majorGridlines/><c:numFmt formatCode="General" sourceLinked="0"/><c:majorTickMark val="out"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/>'
                 '<c:crossAx val="5001"/><c:crosses val="autoZero"/><c:crossBetween val="between"/></c:valAx>')
    xml = (f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><c:chartSpace xmlns:c="{NS["c"]}" xmlns:a="{NS["a"]}" xmlns:r="{NS["r"]}">'
           '<c:roundedCorners val="0"/><c:chart>'
           f'<c:title><c:tx><c:rich><a:bodyPr/><a:p><a:pPr><a:defRPr sz="1400" b="1"/></a:pPr><a:r><a:rPr lang="tr-TR" sz="1400" b="1"/><a:t>{esc(title)}</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/></c:title>'
           f'<c:autoTitleDeleted val="0"/><c:plotArea><c:layout/>{body}</c:plotArea>'
           '<c:legend><c:legendPos val="b"/><c:overlay val="0"/></c:legend><c:plotVisOnly val="1"/><c:dispBlanksAs val="gap"/></c:chart>'
           '<c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="1000"><a:latin typeface="Calibri"/></a:defRPr></a:pPr><a:endParaRPr lang="tr-TR"/></a:p></c:txPr>'
           '</c:chartSpace>')
    part = Part(PackURI(f'/word/charts/chart{n}.xml'), CT_CHART, xml.encode('utf-8'), doc.part.package)
    rid = doc.part.relate_to(part, RT_CHART)
    cx, cy = int(Cm(w_cm)), int(Cm(h_cm))
    p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run()
    r._r.append(parse_xml(
        f'<w:drawing xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
        f'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="{NS["a"]}" xmlns:c="{NS["c"]}" xmlns:r="{NS["r"]}">'
        f'<wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="{cx}" cy="{cy}"/><wp:effectExtent l="0" t="0" r="0" b="0"/>'
        f'<wp:docPr id="{9000 + n}" name="Grafik {n}"/><wp:cNvGraphicFramePr/>'
        f'<a:graphic><a:graphicData uri="{NS["c"]}"><c:chart r:id="{rid}"/></a:graphicData></a:graphic></wp:inline></w:drawing>'))
    return p

_float_n = [0]
def floating_picture(doc, p, path, w_cm, align='right'):
    """Metnin etrafından aktığı (kare kaydırma) yüzen görsel."""
    _float_n[0] += 1
    r = p.add_run(); r.add_picture(path, width=Cm(w_cm))
    inline = r._r.find('.//' + qn('wp:inline'))
    ext = inline.find(qn('wp:extent')); cx, cy = ext.get('cx'), ext.get('cy')
    graphic = inline.find(qn('a:graphic'))
    docpr = inline.find(qn('wp:docPr'))
    anchor = parse_xml(
        '<wp:anchor xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" '
        'distT="0" distB="91440" distL="114300" distR="114300" simplePos="0" relativeHeight="251659264" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">'
        '<wp:simplePos x="0" y="0"/>'
        f'<wp:positionH relativeFrom="margin"><wp:align>{align}</wp:align></wp:positionH>'
        '<wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>'
        f'<wp:extent cx="{cx}" cy="{cy}"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:wrapSquare wrapText="bothSides"/>'
        f'<wp:docPr id="{8000 + _float_n[0]}" name="{docpr.get("name")}"/><wp:cNvGraphicFramePr/></wp:anchor>')
    anchor.append(graphic)
    inline.getparent().replace(inline, anchor)

def columns(sec, n, space_cm=1.0):
    cols = sec._sectPr.find(qn('w:cols'))
    if cols is None: cols = OxmlElement('w:cols'); sec._sectPr.append(cols)
    cols.set(qn('w:num'), str(n)); cols.set(qn('w:space'), str(int(space_cm * 567)))

def landscape(sec):
    sec.orientation = WD_ORIENT.LANDSCAPE
    if sec.page_width < sec.page_height: sec.page_width, sec.page_height = sec.page_height, sec.page_width

def a4(sec):
    sec.page_width, sec.page_height = Cm(21), Cm(29.7)
    sec.left_margin = sec.right_margin = Cm(2.2); sec.top_margin = sec.bottom_margin = Cm(2.5)

def table(doc, rows, header_fill='1F4E79', zebra='DCE6F2', widths=None, font=None, size=10):
    t = doc.add_table(rows=len(rows), cols=len(rows[0])); t.style = 'Table Grid'; t.alignment = WD_TABLE_ALIGNMENT.CENTER
    for i, row in enumerate(rows):
        for j, val in enumerate(row):
            c = t.cell(i, j); c.text = ''
            par = c.paragraphs[0]
            rr = run(par, str(val), font=font, size=size, bold=(i == 0), color=('FFFFFF' if i == 0 else None))
            if isinstance(val, (int, float)) or re.fullmatch(r'[\d.,%₺ -]+', str(val)): par.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            if i == 0: shade(c, header_fill)
            elif zebra and i % 2 == 0: shade(c, zebra)
            if widths: c.width = Cm(widths[j])
    return t

def toc(doc):
    p = doc.add_paragraph()
    field(p, 'TOC \\o "1-3" \\h \\z \\u', cached='İçindekiler tablosu: Word’de alanı güncelleyin (F9).')

def page_break(doc):
    doc.add_paragraph().add_run().add_break(WD_BREAK.PAGE)

def mkdoc():
    d = Document(); a4(d.sections[0])
    st = d.styles['Normal']; st.font.name = 'Calibri'; st.font.size = Pt(11)
    st.element.rPr.rFonts.set(qn('w:eastAsia'), 'Calibri')
    return d

MONTHS = ['Oca', 'Şub', 'Mar', 'Nis', 'May', 'Haz', 'Tem', 'Ağu', 'Eyl', 'Eki', 'Kas', 'Ara']

# ---------- görselleri hazırla ----------
photo(f'{IMG}/foto-kucuk.jpg', 1200, 800, 1)
photo(f'{IMG}/foto-orta.jpg', 2400, 1600, 2)
for k in range(8): photo(f'{IMG}/foto-buyuk-{k}.jpg', 4000, 2667, 10 + k, quality=85)
diagram(f'{IMG}/diyagram.png'); logo(f'{IMG}/logo.png')

# ===== Seviye 1: temel =====
doc = mkdoc(); notes = Notes()
doc.add_heading('Seviye 1: temel belge', 0)
p = doc.add_paragraph(); run(p, 'Amaç: ', bold=True); run(p, 'yalnız metin, başlıklar, listeler ve basit bir tablo. ' + TR)
doc.add_heading('Paragraflar', 1)
for i in range(5):
    p = doc.add_paragraph(f'{i + 1}. ' + LOREM * 2 + TR)
    if i == 1: notes.add(p, 'İlk dipnot: düz metin ve Türkçe karakterler çğıöşü.')
doc.add_heading('Liste', 1)
for s in ['Birinci madde', 'İkinci madde, biraz daha uzun bir metinle satır kaydırma', 'Üçüncü madde']:
    doc.add_paragraph(s, style='List Bullet')
for s in ['Numaralı bir', 'Numaralı iki', 'Numaralı üç']:
    doc.add_paragraph(s, style='List Number')
doc.add_heading('Basit tablo', 1)
table(doc, [['Ürün', 'Adet', 'Fiyat (₺)'], ['Kalem', 12, '18,50'], ['Defter', 4, '42,00'], ['Silgi', 20, '6,25']])
p = doc.add_paragraph(LOREM); notes.add(p, 'İkinci dipnot: tablodan sonra.')
finish(doc, notes, f'{OUT}/seviye-1-temel.docx')

# ===== Seviye 2: biçimlendirme ve yazı tipleri =====
doc = mkdoc(); notes = Notes(); header_footer(doc.sections[0], 'Seviye 2: biçimlendirme ve yazı tipleri')
doc.add_heading('Seviye 2: biçimlendirme ve yazı tipleri', 0)
doc.add_heading('Farklı yazı tipleri', 1)
for f in ['Calibri', 'Cambria', 'Times New Roman', 'Arial', 'Georgia', 'Verdana', 'Segoe UI', 'Courier New', 'Garamond', 'Comic Sans MS']:
    p = doc.add_paragraph(); run(p, f + ': ', font=f, bold=True); run(p, TR + 'The quick brown fox jumps over the lazy dog 0123456789.', font=f)
p = doc.add_paragraph(); notes.add(p, 'Microsoft yazı tipleri motorda yok; LibreOffice benzerleriyle değiştirir (ör. Calibri → Carlito).')
doc.add_heading('Boyut, renk, vurgu', 1)
p = doc.add_paragraph()
for sz, col in [(8, '000000'), (11, 'C00000'), (14, '2E74B5'), (18, '548235'), (24, '7030A0'), (32, 'BF8F00')]:
    run(p, f'{sz} pt ', size=sz, color=col)
p = doc.add_paragraph()
run(p, 'Kalın ', bold=True); run(p, 'İtalik ', italic=True); run(p, 'Altı çizili ', under=True); run(p, 'Vurgulu', highlight='yellow')
r = run(p, ' üstsimge'); r.font.superscript = True; r = run(p, ' altsimge'); r.font.subscript = True
r = run(p, ' ÜstüÇizili'); r.font.strike = True; r = run(p, ' küçük büyük harf'); r.font.small_caps = True
doc.add_heading('Hizalama ve paragraf aralığı', 1)
for al, name in [(WD_ALIGN_PARAGRAPH.LEFT, 'Sola'), (WD_ALIGN_PARAGRAPH.CENTER, 'Ortaya'), (WD_ALIGN_PARAGRAPH.RIGHT, 'Sağa'), (WD_ALIGN_PARAGRAPH.JUSTIFY, 'İki yana')]:
    p = doc.add_paragraph(f'{name} hizalı: ' + LOREM * 2); p.alignment = al
p = doc.add_paragraph('Girintili ve 1,5 satır aralıklı paragraf. ' + LOREM * 2)
p.paragraph_format.left_indent = Cm(1.5); p.paragraph_format.first_line_indent = Cm(1); p.paragraph_format.line_spacing = 1.5
notes.add(p, 'Satır aralığı ve girinti farkları sayfa sonunu kaydırabilir.')
doc.add_heading('İç içe listeler', 1)
for s, st in [('Ana madde', 'List Number'), ('Alt madde a', 'List Number 2'), ('Alt madde b', 'List Number 2'), ('Daha alt', 'List Number 3'), ('İkinci ana madde', 'List Number'), ('Madde işaretli alt', 'List Bullet 2')]:
    doc.add_paragraph(s, style=st)
doc.add_heading('Birleştirilmiş hücreli tablo', 1)
t = table(doc, [['Bölge', 'Ç1', 'Ç2', 'Ç3', 'Ç4', 'Toplam']] + [[r_, *[random.randint(100, 900) for _ in range(4)], ''] for r_ in ['Marmara', 'Ege', 'İç Anadolu', 'Akdeniz', 'Karadeniz']])
for i in range(1, 6):
    vals = [int(t.cell(i, j).text) for j in range(1, 5)]; t.cell(i, 5).text = str(sum(vals))
m = t.add_row(); a = m.cells[0].merge(m.cells[4]); a.text = 'Genel toplam (birleşik hücre)'; m.cells[5].text = str(sum(int(t.cell(i, 5).text) for i in range(1, 6)))
shade(a, 'FFF2CC')
p = doc.add_paragraph(LOREM); notes.add(p, 'Birleşik hücreler ve hücre gölgeleri.')
finish(doc, notes, f'{OUT}/seviye-2-bicimlendirme.docx')

# ===== Seviye 3: görseller ve grafikler =====
doc = mkdoc(); notes = Notes(); header_footer(doc.sections[0], 'Seviye 3: görseller ve grafikler')
doc.add_heading('Seviye 3: görseller ve grafikler', 0)
doc.add_heading('Satır içi görseller', 1)
doc.add_picture(f'{IMG}/diyagram.png', width=Cm(15))
c = doc.add_paragraph('Şekil 1: Dönüştürme akışı (PNG).'); c.alignment = WD_ALIGN_PARAGRAPH.CENTER
doc.add_picture(f'{IMG}/foto-kucuk.jpg', width=Cm(12))
c = doc.add_paragraph('Şekil 2: Fotoğraf (JPEG, 1200×800).'); c.alignment = WD_ALIGN_PARAGRAPH.CENTER
notes.add(c, 'Görsel çözünürlüğü PDF’te küçültülebilir; karşılaştırırken netliğe bakın.')
doc.add_heading('Metnin etrafından akan görseller', 1)
p = doc.add_paragraph(); floating_picture(doc, p, f'{IMG}/logo.png', 4, 'right')
run(p, 'Saydam PNG sağda, metin solundan akar. ' + LOREM * 4)
p = doc.add_paragraph(); floating_picture(doc, p, f'{IMG}/foto-kucuk.jpg', 6, 'left')
run(p, 'Fotoğraf solda, metin sağından akar. ' + LOREM * 5); notes.add(p, 'Yüzen görsel konumları en sık kayan öğelerdendir.')
page_break(doc)
doc.add_heading('Grafikler (Word grafikleri)', 1)
chart(doc, 'col', 'Aylık satış (bin ₺)', MONTHS, [('2025', [random.randint(40, 90) for _ in MONTHS]), ('2026', [random.randint(50, 110) for _ in MONTHS])])
chart(doc, 'pie', 'Gelir dağılımı', ['Yazılım', 'Destek', 'Eğitim', 'Diğer'], [('Pay', [45, 25, 20, 10])], 12, 8)
p = doc.add_paragraph('Grafikler belgenin içinde Word grafiği olarak saklandı. ' + LOREM); notes.add(p, 'Grafiğin renkleri, eksen etiketleri ve gösterge konumu karşılaştırılmalı.')
doc.add_heading('Görsel içeren tablo', 1)
t = doc.add_table(rows=2, cols=3); t.style = 'Table Grid'
for j, (pth, cap) in enumerate([(f'{IMG}/logo.png', 'Logo'), (f'{IMG}/diyagram.png', 'Diyagram'), (f'{IMG}/foto-kucuk.jpg', 'Fotoğraf')]):
    t.cell(0, j).paragraphs[0].add_run().add_picture(pth, width=Cm(4.5)); t.cell(1, j).text = cap
finish(doc, notes, f'{OUT}/seviye-3-gorsel-grafik.docx')

# ===== Seviye 4: karmaşık sayfa düzeni =====
doc = mkdoc(); notes = Notes(); s0 = doc.sections[0]; header_footer(s0, 'Seviye 4: karmaşık sayfa düzeni')
s0.different_first_page_header_footer = True
fp = s0.first_page_header.paragraphs[0]; run(fp, 'İLK SAYFA ÜST BİLGİSİ (farklı)', size=9, color='C00000')
doc.add_heading('Seviye 4: karmaşık sayfa düzeni', 0)
toc(doc)
p = doc.add_paragraph(LOREM); notes.add(p, 'İçindekiler bir alandır; Word’de PDF almadan önce güncelleyin (Ctrl+A, F9).')
page_break(doc)
doc.add_heading('1. İki sütunlu bölüm', 1)
sec = doc.add_section(WD_SECTION.CONTINUOUS); columns(sec, 2); sec.different_first_page_header_footer = False
for i in range(6):
    p = doc.add_paragraph(LOREM * 2 + TR); p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    if i == 2: notes.add(p, 'Sütunlu metinde dipnot.')
doc.add_picture(f'{IMG}/diyagram.png', width=Cm(7.5))
sec = doc.add_section(WD_SECTION.NEW_PAGE); columns(sec, 1); landscape(sec); sec.different_first_page_header_footer = False
doc.add_heading('2. Yatay sayfa: geniş tablo', 1)
hdr = ['Kod', 'Ürün adı', *MONTHS, 'Toplam']
rows = [hdr]
for k in range(14):
    vals = [random.randint(5, 99) for _ in MONTHS]
    rows.append([f'P-{k:03d}', random.choice(['Kalem seti', 'Defter A4', 'Dosya klasörü', 'Zımba makinesi', 'Etiket rulosu']), *vals, sum(vals)])
table(doc, rows, size=8, font='Arial Narrow')
chart(doc, 'line', 'Ürün eğilimleri', MONTHS, [(rows[i][1] + f' {i}', rows[i][2:14]) for i in range(1, 5)], 22, 8)
sec = doc.add_section(WD_SECTION.NEW_PAGE); a4(sec); sec.different_first_page_header_footer = False
sec.orientation = WD_ORIENT.PORTRAIT
doc.add_heading('3. İç içe tablo ve yüzen öğeler', 1)
outer = doc.add_table(rows=2, cols=2); outer.style = 'Table Grid'
outer.cell(0, 0).text = 'Dış tablo hücresi'; shade(outer.cell(0, 0), 'E2EFDA')
inner = outer.cell(0, 1).add_table(rows=3, cols=2); inner.style = 'Table Grid'
for i in range(3):
    for j in range(2): inner.cell(i, j).text = f'İç {i},{j}'
outer.cell(1, 0).merge(outer.cell(1, 1)).text = 'Birleşik alt satır: ' + LOREM
p = doc.add_paragraph(); floating_picture(doc, p, f'{IMG}/foto-orta.jpg', 7, 'right')
run(p, LOREM * 6); notes.add(p, 'Büyük yüzen görsel (2400×1600).')
doc.add_heading('4. Sağdan sola metin (Arapça) ve karışık yazı', 1)
p = doc.add_paragraph(); pPr = p._p.get_or_add_pPr(); bidi = OxmlElement('w:bidi'); pPr.append(bidi); p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
r = run(p, 'هذا نص عربي لاختبار الاتجاه من اليمين إلى اليسار، مع أرقام ١٢٣ و 456.', font='Arial', size=13)
rtl = OxmlElement('w:rtl'); r._r.get_or_add_rPr().append(rtl)
p = doc.add_paragraph(); run(p, 'Karışık: Türkçe metin içinde ', font='Calibri'); run(p, 'العربية', font='Arial'); run(p, ' ve Ελληνικά ve Русский.', font='Calibri')
notes.add(p, 'Farklı yazı sistemleri yazı tipi yedeğini sınar.')
doc.add_heading('5. Sekme durakları ve sayfa sonu', 1)
for k in range(6):
    p = doc.add_paragraph(); p.paragraph_format.tab_stops.add_tab_stop(Cm(12))
    run(p, f'Bölüm {k + 1} başlığı'); run(p, f'\t{k * 3 + 4}')
finish(doc, notes, f'{OUT}/seviye-4-karmasik-duzen.docx')

# ===== Seviye 5: ağır ve uzun belge =====
doc = mkdoc(); notes = Notes(); header_footer(doc.sections[0], 'Seviye 5: ağır ve uzun belge')
doc.add_heading('Seviye 5: ağır ve uzun belge', 0)
p = doc.add_paragraph(); run(p, 'Bu belge belleği ve süreyi zorlar: 8 büyük fotoğraf (4000×2667), uzun metin, çok sayıda tablo, grafik ve dipnot. ', bold=True)
toc(doc)
fonts = ['Calibri', 'Cambria', 'Georgia', 'Times New Roman', 'Arial']
for ch in range(1, 9):
    page_break(doc)
    doc.add_heading(f'Bölüm {ch}', 1)
    doc.add_picture(f'{IMG}/foto-buyuk-{ch - 1}.jpg', width=Cm(16))
    c = doc.add_paragraph(f'Şekil {ch}: büyük fotoğraf.'); c.alignment = WD_ALIGN_PARAGRAPH.CENTER
    for sub in range(1, 4):
        doc.add_heading(f'{ch}.{sub} Alt başlık', 2)
        for k in range(4):
            p = doc.add_paragraph(); run(p, LOREM * 3 + TR, font=fonts[(ch + k) % len(fonts)]); p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            if k == 1: notes.add(p, f'Bölüm {ch}.{sub} dipnotu: ' + LOREM[:90])
    rows = [['Kalem', 'Plan', 'Gerçek', 'Fark', 'Oran']]
    for k in range(8):
        a_, b_ = random.randint(100, 999), random.randint(100, 999)
        rows.append([f'Kalem {k + 1}', a_, b_, b_ - a_, f'%{round(100 * b_ / a_)}'])
    table(doc, rows, size=9)
    if ch % 3 == 0:
        chart(doc, 'bar' if ch == 3 else 'col', f'Bölüm {ch} karşılaştırması', [r_[0] for r_ in rows[1:]], [('Plan', [r_[1] for r_ in rows[1:]]), ('Gerçek', [r_[2] for r_ in rows[1:]])])
finish(doc, notes, f'{OUT}/seviye-5-agir-uzun.docx')

with open(f'{OUT}/OKUBENI.txt', 'w', encoding='utf-8') as f:
    f.write('''TT Studio - Word karşılaştırma test dosyaları

Her DOCX dosyasını Microsoft Word'de açın ve Dosya > Farklı Kaydet > PDF ile kaydedin.
PDF'lerin adı DOCX ile aynı kalsın (ör. seviye-3-gorsel-grafik.pdf).
Seviye 4 ve 5'te içindekiler tablosu var: PDF almadan önce Ctrl+A ve F9 ile alanları güncelleyin.

1 - temel: metin, başlık, liste, basit tablo, dipnot
2 - biçimlendirme: 10 farklı yazı tipi, boyut/renk, hizalama, iç içe liste, birleşik hücreli tablo, üst/alt bilgi
3 - görsel ve grafik: satır içi ve yüzen görseller, saydam PNG, Word sütun ve pasta grafikleri, görselli tablo
4 - karmaşık düzen: farklı ilk sayfa, içindekiler, iki sütun, yatay sayfa, geniş tablo, çizgi grafik, iç içe tablo, Arapça (sağdan sola)
5 - ağır ve uzun: 8 büyük fotoğraf (4000x2667), uzun metin, 24 dipnot, 8 tablo, 2 grafik

Dosyalar bu proje için üretildi; içerik kurgusaldır.
''')
print('ok')
