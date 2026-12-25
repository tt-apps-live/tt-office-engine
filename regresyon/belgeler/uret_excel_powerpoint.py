# Microsoft Excel ve PowerPoint karşılaştırması için 5'er zorluk seviyesinde test dosyası üretir.
import os, sys, random, math
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side, NamedStyle
from openpyxl.chart import BarChart, LineChart, PieChart, ScatterChart, Reference, Series
from openpyxl.formatting.rule import ColorScaleRule, DataBarRule, CellIsRule
from openpyxl.drawing.image import Image as XLImage
from openpyxl.worksheet.page import PageMargins
from pptx import Presentation
from pptx.util import Cm, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN
from PIL import Image, ImageDraw, ImageFilter

OUT = sys.argv[1]; os.makedirs(OUT, exist_ok=True)
random.seed(11)
IMG = '/tmp/wl-img'  # make_word_levels.py ile üretilen görseller
TR = 'Çağrı Şükrü İğdır’da öğle yemeğinde ılık çorba içti'
MONTHS = ['Oca', 'Şub', 'Mar', 'Nis', 'May', 'Haz', 'Tem', 'Ağu', 'Eyl', 'Eki', 'Kas', 'Ara']
REG = ['Marmara', 'Ege', 'İç Anadolu', 'Akdeniz', 'Karadeniz', 'Doğu Anadolu', 'Güneydoğu']
thin = Side(style='thin', color='999999'); BOX = Border(left=thin, right=thin, top=thin, bottom=thin)
HDR = PatternFill('solid', fgColor='1F4E79')

def header(ws, row, vals):
    for j, v in enumerate(vals, 1):
        c = ws.cell(row=row, column=j, value=v); c.font = Font(bold=True, color='FFFFFF'); c.fill = HDR; c.border = BOX
        c.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)

# ===== Excel 1: temel =====
wb = Workbook(); ws = wb.active; ws.title = 'Satışlar'
ws['A1'] = 'Seviye 1: temel tablo'; ws['A1'].font = Font(size=14, bold=True)
header(ws, 3, ['Ürün', 'Adet', 'Birim fiyat (₺)', 'Tutar (₺)'])
items = [('Kalem', 12, 18.5), ('Defter', 4, 42), ('Silgi', 20, 6.25), ('Cetvel', 7, 14.9), ('Dosya', 15, 9.75)]
for i, (a, b, c) in enumerate(items, 4):
    ws.cell(i, 1, a); ws.cell(i, 2, b); ws.cell(i, 3, c).number_format = '#,##0.00'; ws.cell(i, 4, f'=B{i}*C{i}').number_format = '#,##0.00'
    for j in range(1, 5): ws.cell(i, j).border = BOX
ws.cell(9, 1, 'Toplam').font = Font(bold=True); ws.cell(9, 4, '=SUM(D4:D8)').number_format = '#,##0.00'
ws.column_dimensions['A'].width = 18; ws.column_dimensions['C'].width = 16; ws.column_dimensions['D'].width = 14
wb.save(f'{OUT}/excel-1-temel.xlsx')

# ===== Excel 2: biçimlendirme =====
wb = Workbook(); ws = wb.active; ws.title = 'Biçim'
ws['A1'] = 'Seviye 2: biçimlendirme, yazı tipleri, koşullu biçim'; ws['A1'].font = Font(size=14, bold=True, color='1F4E79')
fonts = ['Calibri', 'Cambria', 'Arial', 'Times New Roman', 'Georgia', 'Verdana', 'Segoe UI', 'Courier New']
for i, f in enumerate(fonts, 3):
    ws.cell(i, 1, f).font = Font(name=f, bold=True); ws.cell(i, 2, TR + ' 0123456789').font = Font(name=f)
ws.column_dimensions['A'].width = 18; ws.column_dimensions['B'].width = 60
r0 = 13; header(ws, r0, ['Bölge', *MONTHS[:6], 'Toplam', 'Değişim'])
for k, reg in enumerate(REG, r0 + 1):
    ws.cell(k, 1, reg).border = BOX
    for j in range(2, 8): c = ws.cell(k, j, random.randint(80, 999)); c.number_format = '#,##0'; c.border = BOX
    ws.cell(k, 8, f'=SUM(B{k}:G{k})').number_format = '#,##0'; ws.cell(k, 9, round(random.uniform(-0.25, 0.35), 3)).number_format = '0.0%'
last = r0 + len(REG)
ws.conditional_formatting.add(f'B{r0+1}:G{last}', ColorScaleRule(start_type='min', start_color='F8696B', mid_type='percentile', mid_value=50, mid_color='FFEB84', end_type='max', end_color='63BE7B'))
ws.conditional_formatting.add(f'H{r0+1}:H{last}', DataBarRule(start_type='min', end_type='max', color='5B9BD5'))
ws.conditional_formatting.add(f'I{r0+1}:I{last}', CellIsRule(operator='lessThan', formula=['0'], font=Font(color='C00000', bold=True)))
ws.merge_cells(start_row=last + 2, start_column=1, end_row=last + 2, end_column=9)
c = ws.cell(last + 2, 1, 'Birleştirilmiş, ortalanmış ve kaydırılmış açıklama satırı: ' + TR + '. ' * 3); c.alignment = Alignment(horizontal='center', wrap_text=True)
ws.row_dimensions[last + 2].height = 45
ws.cell(last + 4, 1, 'Tarih'); ws.cell(last + 4, 2, '2026-12-24').number_format = 'dd.mm.yyyy'
ws.cell(last + 5, 1, 'Para'); ws.cell(last + 5, 2, 1234567.891).number_format = '#,##0.00 "₺"'
ws.cell(last + 6, 1, 'Bilimsel'); ws.cell(last + 6, 2, 0.000123456).number_format = '0.00E+00'
ws.cell(last + 7, 1, 'Döndürülmüş').alignment = Alignment(text_rotation=45)
wb.save(f'{OUT}/excel-2-bicimlendirme.xlsx')

# ===== Excel 3: grafikler ve görseller =====
wb = Workbook(); ws = wb.active; ws.title = 'Veri'
header(ws, 1, ['Ay', '2025', '2026', 'Hedef'])
for i, m in enumerate(MONTHS, 2):
    ws.cell(i, 1, m); ws.cell(i, 2, random.randint(40, 90)); ws.cell(i, 3, random.randint(50, 110)); ws.cell(i, 4, 80)
cats = Reference(ws, min_col=1, min_row=2, max_row=13)
bar = BarChart(); bar.type = 'col'; bar.title = 'Aylık satış (bin ₺)'; bar.y_axis.title = 'bin ₺'
bar.add_data(Reference(ws, min_col=2, max_col=3, min_row=1, max_row=13), titles_from_data=True); bar.set_categories(cats); bar.width, bar.height = 18, 8
ws.add_chart(bar, 'F2')
line = LineChart(); line.title = 'Eğilim ve hedef'; line.add_data(Reference(ws, min_col=3, max_col=4, min_row=1, max_row=13), titles_from_data=True); line.set_categories(cats)
line.width, line.height = 18, 8; ws.add_chart(line, 'F19')
ws2 = wb.create_sheet('Pay'); header(ws2, 1, ['Kalem', 'Pay'])
for i, (k, v) in enumerate([('Yazılım', 45), ('Destek', 25), ('Eğitim', 20), ('Diğer', 10)], 2): ws2.cell(i, 1, k); ws2.cell(i, 2, v)
pie = PieChart(); pie.title = 'Gelir dağılımı'; pie.add_data(Reference(ws2, min_col=2, min_row=1, max_row=5), titles_from_data=True)
pie.set_categories(Reference(ws2, min_col=1, min_row=2, max_row=5)); ws2.add_chart(pie, 'D2')
sc = ScatterChart(); sc.title = 'Dağılım'; xs = Reference(ws, min_col=2, min_row=2, max_row=13)
s = Series(Reference(ws, min_col=3, min_row=1, max_row=13), xs, title_from_data=True); s.marker.symbol = 'circle'; s.graphicalProperties.line.noFill = True
sc.series.append(s); ws2.add_chart(sc, 'D20')
ws3 = wb.create_sheet('Görsel'); ws3['A1'] = 'Görseller (PNG ve JPEG)'
img = XLImage(f'{IMG}/diyagram.png'); img.width, img.height = 480, 280; ws3.add_image(img, 'A3')
img = XLImage(f'{IMG}/foto-kucuk.jpg'); img.width, img.height = 360, 240; ws3.add_image(img, 'J3')
wb.save(f'{OUT}/excel-3-grafik-gorsel.xlsx')

# ===== Excel 4: sayfa düzeni ve yazdırma =====
wb = Workbook(); ws = wb.active; ws.title = 'Yatay rapor'
ws.page_setup.orientation = 'landscape'; ws.page_setup.paperSize = ws.PAPERSIZE_A4
ws.page_setup.fitToWidth = 1; ws.page_setup.fitToHeight = 0; ws.sheet_properties.pageSetUpPr.fitToPage = True
ws.print_title_rows = '1:2'; ws.oddHeader.center.text = 'Seviye 4: sayfa düzeni'; ws.oddFooter.right.text = 'Sayfa &P / &N'
ws.page_margins = PageMargins(left=0.5, right=0.5, top=0.8, bottom=0.8)
ws['A1'] = 'Geniş tablo: sayfaya sığdır, başlık satırları her sayfada'; ws['A1'].font = Font(bold=True, size=13)
header(ws, 2, ['Kod', 'Ürün', *MONTHS, 'Toplam'])
for r in range(3, 63):
    ws.cell(r, 1, f'P-{r:03d}'); ws.cell(r, 2, random.choice(['Kalem seti', 'Defter A4', 'Dosya klasörü', 'Zımba', 'Etiket rulosu']))
    for j in range(3, 15): ws.cell(r, j, random.randint(5, 99))
    ws.cell(r, 15, f'=SUM(C{r}:N{r})')
ws.freeze_panes = 'C3'
ws.row_breaks.append(__import__('openpyxl').worksheet.pagebreak.Break(id=32))
ws2 = wb.create_sheet('Dikey not'); ws2.page_setup.orientation = 'portrait'; ws2.print_area = 'A1:D40'
for r in range(1, 41): ws2.cell(r, 1, f'Satır {r}'); ws2.cell(r, 2, TR)
ws2.oddFooter.center.text = '&A - &D'
ws3 = wb.create_sheet('Gizli'); ws3['A1'] = 'Bu sayfa gizli; PDF’te görünmemeli.'; ws3.sheet_state = 'hidden'
wb.save(f'{OUT}/excel-4-sayfa-duzeni.xlsx')

# ===== Excel 5: ağır =====
wb = Workbook(); ws = wb.active; ws.title = 'Büyük veri'
ws.page_setup.orientation = 'landscape'; ws.page_setup.fitToWidth = 1; ws.page_setup.fitToHeight = 0; ws.sheet_properties.pageSetUpPr.fitToPage = True
header(ws, 1, ['No', 'Tarih', 'Bölge', 'Ürün', *[f'Ölçü {k}' for k in range(1, 13)], 'Toplam', 'Ortalama'])
for r in range(2, 3002):
    ws.cell(r, 1, r - 1); ws.cell(r, 2, f'2026-{(r % 12) + 1:02d}-{(r % 28) + 1:02d}'); ws.cell(r, 3, random.choice(REG)); ws.cell(r, 4, f'Ürün {r % 40}')
    for j in range(5, 17): ws.cell(r, j, round(random.uniform(0, 1000), 2))
    ws.cell(r, 17, f'=SUM(E{r}:P{r})'); ws.cell(r, 18, f'=AVERAGE(E{r}:P{r})')
for k in range(1, 4):
    s = wb.create_sheet(f'Özet {k}'); header(s, 1, ['Bölge', 'Toplam', 'Ortalama', 'Adet'])
    for i, reg in enumerate(REG, 2):
        s.cell(i, 1, reg); s.cell(i, 2, f"=SUMIF('Büyük veri'!C:C,A{i},'Büyük veri'!Q:Q)"); s.cell(i, 3, f"=AVERAGEIF('Büyük veri'!C:C,A{i},'Büyük veri'!R:R)"); s.cell(i, 4, f"=COUNTIF('Büyük veri'!C:C,A{i})")
    ch = BarChart(); ch.title = f'Özet {k}'; ch.add_data(Reference(s, min_col=2, min_row=1, max_row=8), titles_from_data=True); ch.set_categories(Reference(s, min_col=1, min_row=2, max_row=8)); s.add_chart(ch, 'F2')
wb.save(f'{OUT}/excel-5-agir.xlsx')

# ===== PowerPoint =====
def prs16x9():
    p = Presentation(); p.slide_width, p.slide_height = Cm(33.867), Cm(19.05); return p
def title_slide(p, t, s):
    sl = p.slides.add_slide(p.slide_layouts[0]); sl.shapes.title.text = t; sl.placeholders[1].text = s; return sl
def bullets(p, t, items, notes=None):
    sl = p.slides.add_slide(p.slide_layouts[1]); sl.shapes.title.text = t
    tf = sl.placeholders[1].text_frame; tf.text = items[0]
    for it in items[1:]:
        lvl = 1 if it.startswith('  ') else 0; para = tf.add_paragraph(); para.text = it.strip(); para.level = lvl
    if notes: sl.notes_slide.notes_text_frame.text = notes
    return sl
def blank(p, t=None):
    sl = p.slides.add_slide(p.slide_layouts[5 if t else 6])
    if t: sl.shapes.title.text = t
    return sl
def chart(sl, kind, cats, series, x, y, w, h, title):
    cd = CategoryChartData(); cd.categories = cats
    for n, v in series: cd.add_series(n, v)
    gf = sl.shapes.add_chart(kind, Cm(x), Cm(y), Cm(w), Cm(h), cd); ch = gf.chart
    ch.has_title = True; ch.chart_title.text_frame.text = title; ch.has_legend = True; ch.legend.position = XL_LEGEND_POSITION.BOTTOM; ch.legend.include_in_layout = False
    return ch
def table(sl, rows, x, y, w, h, size=12):
    t = sl.shapes.add_table(len(rows), len(rows[0]), Cm(x), Cm(y), Cm(w), Cm(h)).table
    for i, r in enumerate(rows):
        for j, v in enumerate(r):
            c = t.cell(i, j); c.text = str(v)
            for para in c.text_frame.paragraphs:
                for rr in para.runs: rr.font.size = Pt(size)
    return t

# PowerPoint 1: temel
p = prs16x9(); title_slide(p, 'Seviye 1: temel sunum', TR)
bullets(p, 'Gündem', ['Birinci madde', '  Alt madde: ' + TR, 'İkinci madde', 'Üçüncü madde, satır kaydırmayı sınamak için daha uzun yazılmış bir cümle'], notes='Konuşmacı notu.')
bullets(p, 'Sonuç', ['Özet bir', 'Özet iki'])
p.save(f'{OUT}/powerpoint-1-temel.pptx')

# PowerPoint 2: yazı tipleri, şekiller, tablo
p = prs16x9(); title_slide(p, 'Seviye 2: biçim ve şekiller', 'Yazı tipleri, renkler, tablolar')
sl = blank(p, 'Yazı tipleri')
for i, f in enumerate(['Calibri', 'Cambria', 'Arial', 'Times New Roman', 'Georgia', 'Verdana', 'Segoe UI', 'Comic Sans MS']):
    tb = sl.shapes.add_textbox(Cm(1.5), Cm(4 + i * 1.7), Cm(30), Cm(1.5)); r = tb.text_frame.paragraphs[0].add_run(); r.text = f'{f}: {TR} 0123456789'; r.font.name = f; r.font.size = Pt(18)
sl = blank(p, 'Şekiller ve renkler')
for i, (shp, col) in enumerate([(MSO_SHAPE.ROUNDED_RECTANGLE, '2563EB'), (MSO_SHAPE.OVAL, 'DC2626'), (MSO_SHAPE.RIGHT_ARROW, '16A34A'), (MSO_SHAPE.CHEVRON, 'D97706'), (MSO_SHAPE.STAR_5_POINT, '7C3AED')]):
    s = sl.shapes.add_shape(shp, Cm(1.5 + i * 6.3), Cm(6), Cm(5.5), Cm(4)); s.fill.solid(); s.fill.fore_color.rgb = RGBColor.from_string(col)
    s.text_frame.text = ['Belge', 'Motor', 'İleri', 'Adım', 'Yıldız'][i]; s.text_frame.paragraphs[0].runs[0].font.size = Pt(16)
tb = sl.shapes.add_textbox(Cm(2), Cm(12), Cm(28), Cm(3)); tb.rotation = -5; r = tb.text_frame.paragraphs[0].add_run(); r.text = 'Döndürülmüş metin kutusu'; r.font.size = Pt(28); r.font.bold = True; r.font.color.rgb = RGBColor(0x1F, 0x4E, 0x79)
sl = blank(p, 'Tablo')
table(sl, [['Bölge', 'Ç1', 'Ç2', 'Ç3', 'Ç4']] + [[r, *[random.randint(100, 900) for _ in range(4)]] for r in REG[:5]], 2, 4.5, 29, 10, 16)
p.save(f'{OUT}/powerpoint-2-bicim.pptx')

# PowerPoint 3: grafikler ve görseller
p = prs16x9(); title_slide(p, 'Seviye 3: grafikler ve görseller', 'PowerPoint grafikleri')
sl = blank(p, 'Sütun grafik'); chart(sl, XL_CHART_TYPE.COLUMN_CLUSTERED, MONTHS, [('2025', [random.randint(40, 90) for _ in MONTHS]), ('2026', [random.randint(50, 110) for _ in MONTHS])], 2, 4, 30, 14, 'Aylık satış (bin ₺)')
sl = blank(p, 'Pasta ve çizgi')
c = chart(sl, XL_CHART_TYPE.PIE, ['Yazılım', 'Destek', 'Eğitim', 'Diğer'], [('Pay', (45, 25, 20, 10))], 1, 4, 15, 13, 'Gelir dağılımı')
c.plots[0].has_data_labels = True; c.plots[0].data_labels.show_percentage = True; c.plots[0].data_labels.number_format = '0%'
chart(sl, XL_CHART_TYPE.LINE_MARKERS, MONTHS, [('Hedef', [80] * 12), ('Gerçek', [random.randint(50, 110) for _ in MONTHS])], 17, 4, 16, 13, 'Eğilim')
sl = blank(p, 'Görseller'); sl.shapes.add_picture(f'{IMG}/foto-orta.jpg', Cm(1.5), Cm(4), width=Cm(16)); sl.shapes.add_picture(f'{IMG}/logo.png', Cm(19), Cm(4), width=Cm(6)); sl.shapes.add_picture(f'{IMG}/diyagram.png', Cm(19), Cm(11), width=Cm(13))
p.save(f'{OUT}/powerpoint-3-grafik-gorsel.pptx')

# PowerPoint 4: karmaşık düzen
p = prs16x9(); title_slide(p, 'Seviye 4: karmaşık düzen', 'Gruplar, saydamlık, iki sütun, notlar')
sl = p.slides.add_slide(p.slide_layouts[3]); sl.shapes.title.text = 'İki içerik'
sl.placeholders[1].text_frame.text = 'Sol sütun: ' + TR; sl.placeholders[2].text_frame.text = 'Sağ sütun: ' + TR
sl = blank(p, 'Gruplanmış şekiller')
grp = sl.shapes.add_group_shape()
for i in range(4):
    s = grp.shapes.add_shape(MSO_SHAPE.RECTANGLE, Cm(3 + i * 7), Cm(6), Cm(6), Cm(3)); s.fill.solid(); s.fill.fore_color.rgb = RGBColor(30 + i * 50, 90, 200 - i * 40); s.text_frame.text = f'Adım {i + 1}'
    if i < 3: a = grp.shapes.add_shape(MSO_SHAPE.RIGHT_ARROW, Cm(9.1 + i * 7), Cm(7), Cm(0.8), Cm(1)); a.fill.solid(); a.fill.fore_color.rgb = RGBColor(0x33, 0x33, 0x33)
ov = sl.shapes.add_shape(MSO_SHAPE.OVAL, Cm(10), Cm(10), Cm(12), Cm(7)); ov.fill.solid(); ov.fill.fore_color.rgb = RGBColor(0xDC, 0x26, 0x26)
from pptx.oxml.ns import qn
sf = ov.fill._xPr.find(qn('a:solidFill')); clr = sf[0]; alpha = clr.makeelement(qn('a:alpha'), {'val': '45000'}); clr.append(alpha)
ov.text_frame.text = 'Yarı saydam şekil'
sl = blank(p, 'Arapça ve sağdan sola')
tb = sl.shapes.add_textbox(Cm(2), Cm(5), Cm(29), Cm(3)); para = tb.text_frame.paragraphs[0]; para.alignment = PP_ALIGN.RIGHT
r = para.add_run(); r.text = 'هذا نص عربي لاختبار الاتجاه من اليمين إلى اليسار ١٢٣'; r.font.size = Pt(28); r.font.name = 'Arial'
pPr = para._p.get_or_add_pPr(); pPr.set('rtl', '1')
bullets(p, 'Notlu slayt', ['Bu slaytın konuşmacı notu var', 'PDF’te not sayfası beklenmez'], notes='Not: ' + TR)
p.save(f'{OUT}/powerpoint-4-karmasik-duzen.pptx')

# PowerPoint 5: ağır
p = prs16x9(); title_slide(p, 'Seviye 5: ağır sunum', '30 slayt, 8 büyük fotoğraf, grafikler')
for k in range(1, 30):
    if k % 4 == 1:
        sl = blank(p, f'Fotoğraf {k // 4 + 1}'); sl.shapes.add_picture(f'{IMG}/foto-buyuk-{(k // 4) % 8}.jpg', Cm(1.5), Cm(3.8), width=Cm(30.8))
    elif k % 4 == 2:
        sl = blank(p, f'Grafik {k}'); chart(sl, XL_CHART_TYPE.COLUMN_CLUSTERED, MONTHS, [('A', [random.randint(10, 99) for _ in MONTHS]), ('B', [random.randint(10, 99) for _ in MONTHS])], 2, 4, 30, 14, f'Grafik {k}')
    elif k % 4 == 3:
        sl = blank(p, f'Tablo {k}'); table(sl, [['Kalem', 'Plan', 'Gerçek', 'Fark']] + [[f'Kalem {i}', a := random.randint(100, 999), b := random.randint(100, 999), b - a] for i in range(1, 9)], 2, 4, 29, 13, 14)
    else:
        bullets(p, f'Bölüm {k}', [TR, '  ' + TR, 'Madde ' + str(k)])
p.save(f'{OUT}/powerpoint-5-agir.pptx')

with open(f'{OUT}/OKUBENI.txt', 'w', encoding='utf-8') as f:
    f.write('''TT Studio - Excel ve PowerPoint karşılaştırma test dosyaları

Excel: her dosyayı Excel'de açın, Dosya > Farklı Kaydet > PDF; "Seçenekler"de "Çalışma kitabının tamamı"nı seçin.
PowerPoint: her dosyayı PowerPoint'te açın, Dosya > Farklı Kaydet > PDF (varsayılan ayarlarla, notsuz slaytlar).
PDF adları dosya adlarıyla aynı kalsın (ör. excel-3-grafik-gorsel.pdf).

Excel 1 - temel tablo ve formüller
Excel 2 - 8 yazı tipi, sayı biçimleri, koşullu biçim (renk ölçeği, veri çubuğu), birleşik hücre, döndürülmüş metin
Excel 3 - sütun, çizgi, pasta ve dağılım grafikleri, görseller, birden çok sayfa
Excel 4 - yatay sayfa, sayfaya sığdırma, her sayfada başlık satırları, üst/alt bilgi, sayfa sonu, yazdırma alanı, gizli sayfa
Excel 5 - 3000 satır x 18 sütun, formüller, 3 özet sayfası ve grafikleri

PowerPoint 1 - başlık ve madde işaretli slaytlar
PowerPoint 2 - 8 yazı tipi, şekiller, döndürülmüş metin kutusu, tablo
PowerPoint 3 - sütun, pasta ve çizgi grafikleri, görseller
PowerPoint 4 - iki sütun, gruplanmış şekiller, yarı saydam şekil, Arapça, notlu slayt
PowerPoint 5 - 30 slayt, 8 büyük fotoğraf, grafikler ve tablolar

Dosyalar bu proje için üretildi; içerik kurgusaldır.
''')
print('ok')
