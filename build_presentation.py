"""Build the 11-slide widescreen PowerPoint presentation for Group 15 (GSE200879)."""

import csv
from pathlib import Path

from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt

BASE_DIR = Path(__file__).resolve().parent
TOP_TABLE_PATH = BASE_DIR / "GSE200879.top.table.tsv"
OUTPUT_PPTX = BASE_DIR / "FET407_Final_Sunumu_Grup15_GSE200879.pptx"

SLIDE_W = Inches(13.333)
SLIDE_H = Inches(7.5)

# PowerPoint Color Palette
BG_ICE = RGBColor(0xF8, 0xFA, 0xFC)       # #F8FAFC - Buz Beyazı
ANTHRACITE = RGBColor(0x1E, 0x29, 0x3B)   # #1E293B - Derin Antrasit
BORDEAUX = RGBColor(0x8C, 0x15, 0x2B)     # #8C152B - Topkapı Bordosu
TEAL = RGBColor(0x1B, 0x9E, 0x77)         # #1B9E77 - Klinik Teal (Yeşil)
STEEL_BLUE = RGBColor(0x2B, 0x6C, 0xB0)   # #2B6CB0 - Çelik Mavisi
SOFT_STONE = RGBColor(0xE2, 0xE8, 0xF0)   # #E2E8F0 - Yumuşak Taş Grisi
WHITE = RGBColor(0xFF, 0xFF, 0xFF)

SELECTED_GENES = [
    ("GSHG0014815", "HPN", "Serin proteaz; hücre dışı matriks yıkımı ve tümör ilerlemesi"),
    ("GSHG0019461", "SIM2", "Transkripsiyon faktörü; prostat tümör agresifliği biyobelirteci"),
    ("GSHG0033965", "ARHGEF38", "Rho GTPaz düzenleyicisi; hücre iskeleti ve göç süreçleri"),
    ("GSHG0011826", "NETO2", "Transmembran protein; tümör büyümesi ve proliferasyon"),
    ("GSHG0006575", "BICD1", "Kargo adaptör proteini; hücre içi vezikül taşınımı"),
    ("GSHG0010384", "DUOXA1", "DUOX1 olgunlaşma faktörü; tümörde belirgin baskılanma"),
    ("GSHG0020690", "STAC", "Sinyal iletimi ve iyon kanalı düzenleyici protein"),
    ("GSHG0017064", "C2orf88", "Epitel homeostazı ve hücre farklılaşması ile ilişkili"),
    ("GSHG0007496", "KRT4", "Epitel dokunun yapısal bütünlüğünü sağlayan sitokeratin"),
    ("GSHG0000487", "CYP4B1", "Sitokrom P450 enzimi; tümörde metabolik baskılanma"),
]


def load_gene_stats(tsv_path: Path) -> list[dict]:
    """Read exact adj.P.Val and logFC values from GEO2R full table."""
    by_id: dict[str, dict] = {}
    with open(tsv_path, encoding="utf-8") as fh:
        for row in csv.DictReader(fh, delimiter="\t"):
            by_id[row["ID"].strip()] = row

    items = []
    for probe_id, sym, role in SELECTED_GENES:
        row = by_id[probe_id]
        actual_sym = row["Gene.Symbol"].strip()
        if actual_sym != sym:
            raise ValueError(f"Mismatch for {probe_id}: expected {sym}, got {actual_sym}")
        logfc = float(row["logFC"])
        adj_p = float(row["adj.P.Val"])
        fold = 2 ** abs(logfc)
        items.append(
            {
                "symbol": sym,
                "role": role,
                "logfc": logfc,
                "adj_p": adj_p,
                "fold_txt": f"{fold:.2f} kat artış" if logfc > 0 else f"{fold:.2f} kat azalış",
                "status": "Upregulated (Artmış)" if logfc > 0 else "Downregulated (Azalmış)",
            }
        )
    return items


def set_slide_bg(slide, color: RGBColor = BG_ICE) -> None:
    bg = slide.background
    fill = bg.fill
    fill.solid()
    fill.fore_color.rgb = color


def add_header_and_footer(slide, title: str, slide_num: int, total: int = 11) -> None:
    banner = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), SLIDE_W, Inches(0.85))
    banner.fill.solid()
    banner.fill.fore_color.rgb = BORDEAUX
    banner.line.fill.background()

    accent = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0.85), SLIDE_W, Inches(0.05))
    accent.fill.solid()
    accent.fill.fore_color.rgb = TEAL
    accent.line.fill.background()

    tb = slide.shapes.add_textbox(Inches(0.55), Inches(0.12), Inches(12.2), Inches(0.62))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = tf.paragraphs[0]
    r = p.add_run()
    r.text = title
    r.font.name = "Calibri"
    r.font.size = Pt(24)
    r.font.bold = True
    r.font.color.rgb = WHITE

    ft_left = slide.shapes.add_textbox(Inches(0.55), Inches(7.08), Inches(8.5), Inches(0.32))
    pf = ft_left.text_frame.paragraphs[0]
    rf = pf.add_run()
    rf.text = "FET407 Biyoinformatiğe Giriş - GSE200879 Prostat Kanseri"
    rf.font.name = "Calibri"
    rf.font.size = Pt(10.5)
    rf.font.color.rgb = ANTHRACITE

    ft_right = slide.shapes.add_textbox(Inches(11.8), Inches(7.08), Inches(1.0), Inches(0.32))
    pr = ft_right.text_frame.paragraphs[0]
    pr.alignment = PP_ALIGN.RIGHT
    rr = pr.add_run()
    rr.text = f"{slide_num} / {total}"
    rr.font.name = "Calibri"
    rr.font.size = Pt(11)
    rr.font.bold = True
    rr.font.color.rgb = BORDEAUX


def add_card(
    slide,
    left: float,
    top: float,
    width: float,
    height: float,
    fill_color: RGBColor = WHITE,
    border_color: RGBColor = SOFT_STONE,
    top_bar_color: RGBColor | None = None,
):
    card = slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE, Inches(left), Inches(top), Inches(width), Inches(height)
    )
    card.adjustments[0] = 0.03
    card.fill.solid()
    card.fill.fore_color.rgb = fill_color
    card.line.color.rgb = border_color
    card.line.width = Pt(1.25)

    if top_bar_color is not None:
        bar = slide.shapes.add_shape(
            MSO_SHAPE.RECTANGLE, Inches(left + 0.05), Inches(top), Inches(width - 0.1), Inches(0.08)
        )
        bar.fill.solid()
        bar.fill.fore_color.rgb = top_bar_color
        bar.line.fill.background()
    return card


def add_bullets(
    slide,
    left: float,
    top: float,
    width: float,
    height: float,
    items: list[tuple[str, str]],
    font_size: int = 15,
    space_after: int = 8,
    bold_color: RGBColor = ANTHRACITE,
) -> None:
    tb = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
    tf = tb.text_frame
    tf.word_wrap = True
    for idx, (bold_part, normal_part) in enumerate(items):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p.space_after = Pt(space_after)
        p.line_spacing = 1.18
        if bold_part:
            rb = p.add_run()
            rb.text = bold_part
            rb.font.name = "Calibri"
            rb.font.size = Pt(font_size)
            rb.font.bold = True
            rb.font.color.rgb = bold_color
        rn = p.add_run()
        rn.text = normal_part
        rn.font.name = "Calibri"
        rn.font.size = Pt(font_size)
        rn.font.color.rgb = ANTHRACITE


def add_card_title(
    slide, left: float, top: float, width: float, text: str, color: RGBColor = ANTHRACITE, size: int = 17
) -> None:
    tb = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(0.4))
    tf = tb.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    r = p.add_run()
    r.text = text
    r.font.name = "Calibri"
    r.font.size = Pt(size)
    r.font.bold = True
    r.font.color.rgb = color


def add_picture_fit(
    slide, img_path: Path, box_left: float, box_top: float, box_w: float, box_h: float
) -> None:
    """Place image centered inside bounding box while preserving aspect ratio."""
    with Image.open(img_path) as im:
        px_w, px_h = im.size
    img_ratio = px_w / px_h
    box_ratio = box_w / box_h
    if img_ratio >= box_ratio:
        draw_w = box_w
        draw_h = box_w / img_ratio
    else:
        draw_h = box_h
        draw_w = box_h * img_ratio
    pos_left = box_left + (box_w - draw_w) / 2.0
    pos_top = box_top + (box_h - draw_h) / 2.0
    slide.shapes.add_picture(str(img_path), Inches(pos_left), Inches(pos_top), Inches(draw_w), Inches(draw_h))


def set_notes(slide, text: str) -> None:
    notes_tf = slide.notes_slide.notes_text_frame
    notes_tf.text = text


def build_deck() -> None:
    genes = load_gene_stats(TOP_TABLE_PATH)
    prs = Presentation()
    prs.slide_width = SLIDE_W
    prs.slide_height = SLIDE_H
    blank = prs.slide_layouts[6]

    # --- SLIDE 1: KAPAK ---
    s1 = prs.slides.add_slide(blank)
    set_slide_bg(s1, BG_ICE)
    top_strip = s1.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), SLIDE_W, Inches(0.18))
    top_strip.fill.solid()
    top_strip.fill.fore_color.rgb = BORDEAUX
    top_strip.line.fill.background()

    add_picture_fit(s1, BASE_DIR / "topkapi_logo.png", 4.4, 0.45, 4.5, 1.35)

    tb_meta = s1.shapes.add_textbox(Inches(1.0), Inches(1.92), Inches(11.33), Inches(1.1))
    tf_m = tb_meta.text_frame
    tf_m.word_wrap = True
    for i, line in enumerate(
        [
            "Mühendislik ve Doğa Bilimleri Fakültesi – Yazılım Mühendisliği",
            "Güz Dönemi – Biyoinformatiğe Giriş (FET407) | Öğretim Elemanı: Dr. Öğr. Üyesi Mahsa Torkamanian Afshar",
        ]
    ):
        p = tf_m.paragraphs[0] if i == 0 else tf_m.add_paragraph()
        p.alignment = PP_ALIGN.CENTER
        p.space_after = Pt(4)
        r = p.add_run()
        r.text = line
        r.font.name = "Calibri"
        r.font.size = Pt(14)
        r.font.bold = (i == 0)
        r.font.color.rgb = ANTHRACITE

    add_card(s1, 1.1, 3.05, 11.13, 1.55, fill_color=SOFT_STONE, border_color=BORDEAUX)
    tb_title = s1.shapes.add_textbox(Inches(1.3), Inches(3.15), Inches(10.73), Inches(1.35))
    tf_t = tb_title.text_frame
    tf_t.word_wrap = True
    tf_t.vertical_anchor = MSO_ANCHOR.MIDDLE
    p1 = tf_t.paragraphs[0]
    p1.alignment = PP_ALIGN.CENTER
    p1.space_after = Pt(6)
    rt1 = p1.add_run()
    rt1.text = "FİNAL PROJESİ SUNUMU"
    rt1.font.name = "Calibri"
    rt1.font.size = Pt(14)
    rt1.font.bold = True
    rt1.font.color.rgb = BORDEAUX
    p2 = tf_t.add_paragraph()
    p2.alignment = PP_ALIGN.CENTER
    rt2 = p2.add_run()
    rt2.text = "Prostat Kanserinde Mikroarray Gen Ekspresyon Analizi (GSE200879)"
    rt2.font.name = "Calibri"
    rt2.font.size = Pt(25)
    rt2.font.bold = True
    rt2.font.color.rgb = ANTHRACITE

    add_card(s1, 2.3, 4.95, 8.73, 2.05, fill_color=WHITE, border_color=SOFT_STONE, top_bar_color=BORDEAUX)
    add_card_title(s1, 2.55, 5.12, 8.2, "GRUP 15  •  23 Aralık 2026", color=BORDEAUX, size=15)
    add_bullets(
        s1,
        2.6,
        5.55,
        8.1,
        1.35,
        [
            ("22040301100 — ", "MOHAMAD HUSSEIN"),
            ("22040301167 — ", "MOHAMAD HADDAD"),
            ("23040301040 — ", "İLHAN YANMAZ"),
        ],
        font_size=14,
        space_after=4,
        bold_color=BORDEAUX,
    )
    set_notes(
        s1,
        "Merhaba hocam ve arkadaşlar, biz Grup 15. Bugün prostat kanserinde GSE200879 mikroarray veri seti üzerinde "
        "yaptığımız gen ekspresyon analizi ve protein etkileşim ağı sonuçlarını sunacağız.",
    )

    # --- SLIDE 2: 1. KANSER TÜRÜ VE ÇALIŞMANIN AMACI ---
    s2 = prs.slides.add_slide(blank)
    set_slide_bg(s2)
    add_header_and_footer(s2, "1. Kanser Türü ve Çalışmanın Amacı", 2)

    add_card(s2, 0.55, 1.2, 6.0, 5.55, fill_color=WHITE, border_color=SOFT_STONE, top_bar_color=BORDEAUX)
    add_card_title(s2, 0.85, 1.42, 5.4, "Neden Prostat Kanseri ve Mikroarray?", color=ANTHRACITE, size=19)
    add_bullets(
        s2,
        0.85,
        2.0,
        5.4,
        4.5,
        [
            ("Yüksek Görülme Sıklığı: ", "Prostat kanseri erkeklerde en sık teşhis edilen kanser türlerinden biridir."),
            ("Klinik Sınırlılık: ", "PSA testi tek başına iyi huylu büyüme ile saldırgan tümörü ayırt etmede yetersiz kalabilmektedir."),
            ("Neden RNA (Mikrodizi)?: ", "DNA tüm hücrelerde aynıdır; o an hangi genlerin aşırı çalıştığını veya sustuğunu RNA miktarı gösterir."),
            ("Hedefimiz: ", "Tümör ve normal prostat dokularını karşılaştırarak tanı/prognoz adayı genleri belirlemek."),
        ],
        font_size=15,
        space_after=14,
        bold_color=BORDEAUX,
    )

    add_card(s2, 6.85, 1.2, 5.93, 5.55, fill_color=WHITE, border_color=SOFT_STONE, top_bar_color=TEAL)
    add_card_title(s2, 7.15, 1.42, 5.3, "İzlenen Analiz Akışı (4 Aşama)", color=TEAL, size=19)
    steps = [
        ("1. Veri Seçimi (NCBI GEO)", "GSE200879 insan prostat mikroarray veri seti (137 örnek)"),
        ("2. İstatistiksel Analiz (GEO2R / limma)", "Tumor vs Normal kıyaslaması, BH FDR düzeltmesi"),
        ("3. Görselleştirme ve 10 Gen Seçimi", "Boxplot, PCA, Volcano Plot, Heatmap ve 10 önemli gen"),
        ("4. Protein Etkileşim Ağı (STRING)", "Seçilen genlerin proteinler arası etkileşimlerinin incelenmesi"),
    ]
    for i, (st_title, st_desc) in enumerate(steps):
        y = 2.02 + i * 1.12
        add_card(s2, 7.15, y, 5.33, 0.94, fill_color=SOFT_STONE, border_color=TEAL)
        add_bullets(
            s2, 7.32, y + 0.12, 5.0, 0.78, [(st_title + "\n", st_desc)], font_size=13, space_after=0, bold_color=TEAL
        )
    set_notes(
        s2,
        "Prostat kanseri erkeklerde çok yaygın; ancak PSA testi tek başına agresif tümörleri ayırt edemiyor. "
        "Bu yüzden RNA düzeyini ölçen mikroarray verisiyle tümör ve normal dokuyu kıyaslayarak aday genleri bulmayı amaçladık.",
    )

    # --- SLIDE 3: 1. VERİ SETİ ÖZETİ ---
    s3 = prs.slides.add_slide(blank)
    set_slide_bg(s3)
    add_header_and_footer(s3, "1. Veri Seti Özeti (GSE200879)", 3)

    kpis = [
        ("GSE200879", "NCBI GEO Erişim No", BORDEAUX),
        ("137 Örnek", "128 Tümör  |  9 Normal", TEAL),
        ("16.202 Prob", "GPL32170 (Affymetrix HTA 2.0)", STEEL_BLUE),
        ("482 Gen", "538 Anlamlı Prob Seti", BORDEAUX),
    ]
    for idx, (val, lbl, col) in enumerate(kpis):
        x = 0.55 + idx * 3.12
        add_card(s3, x, 1.15, 2.92, 1.35, fill_color=WHITE, border_color=SOFT_STONE, top_bar_color=col)
        tb = s3.shapes.add_textbox(Inches(x + 0.15), Inches(1.32), Inches(2.62), Inches(1.05))
        tf = tb.text_frame
        tf.word_wrap = True
        p1 = tf.paragraphs[0]
        p1.alignment = PP_ALIGN.CENTER
        r1 = p1.add_run()
        r1.text = val
        r1.font.name = "Calibri"
        r1.font.size = Pt(24)
        r1.font.bold = True
        r1.font.color.rgb = col
        p2 = tf.add_paragraph()
        p2.alignment = PP_ALIGN.CENTER
        r2 = p2.add_run()
        r2.text = lbl
        r2.font.name = "Calibri"
        r2.font.size = Pt(12)
        r2.font.color.rgb = ANTHRACITE

    tbl_shape = s3.shapes.add_table(7, 2, Inches(0.55), Inches(2.75), Inches(12.23), Inches(4.05))
    tbl = tbl_shape.table
    tbl.columns[0].width = Inches(3.8)
    tbl.columns[1].width = Inches(8.43)
    meta_rows = [
        ("Parametre", "Değer / Açıklama"),
        ("Organizma ve Doku", "Homo sapiens — Dondurulmuş primer prostatektomi dokuları"),
        ("Platform (GPL)", "GPL32170 — [HTA-2_0] Affymetrix Human Transcriptome Array 2.0 (16.202 prob seti)"),
        ("Gruplar (137 GSM)", "Tumor: 128 örnek (115 primer tümör + 13 hormona dirençli)  |  Normal: 9 sağlıklı prostat"),
        ("Analiz Yöntemi", "NCBI GEO2R — limma moderated t-test ve Benjamini-Hochberg (FDR) düzeltmesi"),
        ("Karşılaştırma Yönü", "Tumor vs Normal (log2FC > 0: Tümörde artmış  |  log2FC < 0: Tümörde azalmış)"),
        ("Anlamlılık Eşiği", "adj.P.Val < 0.05  VE  |log2FC| ≥ 1 (en az 2 kat değişim)"),
    ]
    for r_idx, (k, v) in enumerate(meta_rows):
        for c_idx, val in enumerate((k, v)):
            cell = tbl.cell(r_idx, c_idx)
            cell.vertical_alignment = MSO_ANCHOR.MIDDLE
            cell.fill.solid()
            cell.fill.fore_color.rgb = BORDEAUX if r_idx == 0 else (SOFT_STONE if r_idx % 2 == 1 else WHITE)
            p = cell.text_frame.paragraphs[0]
            r = p.add_run()
            r.text = val
            r.font.name = "Calibri"
            r.font.size = Pt(14 if r_idx == 0 else 13.5)
            r.font.bold = (r_idx == 0 or c_idx == 0)
            r.font.color.rgb = WHITE if r_idx == 0 else ANTHRACITE
    set_notes(
        s3,
        "Veri setimiz NCBI GEO'daki GSE200879. Toplam 137 doku örneği var: 128'i tümör (115 primer + 13 hormona dirençli), "
        "9'u normal prostat dokusu. GEO2R'da Tumor vs Normal yönünde limma ve BH düzeltmesiyle adj.P.Val < 0.05 ve |log2FC| >= 1 uyguladık.",
    )

    # --- SLIDE 4: 2.1 BOXPLOT ---
    s4 = prs.slides.add_slide(blank)
    set_slide_bg(s4)
    add_header_and_footer(s4, "2.1 Boxplot – Örnek Dağılımı ve Normalizasyon Kontrolü", 4)
    add_card(s4, 0.55, 1.1, 12.23, 3.85, fill_color=WHITE, border_color=SOFT_STONE)
    add_picture_fit(s4, BASE_DIR / "boxplot.png", 0.7, 1.2, 11.93, 3.65)
    add_card(s4, 0.55, 5.1, 12.23, 1.8, fill_color=SOFT_STONE, border_color=TEAL, top_bar_color=TEAL)
    add_bullets(
        s4,
        0.8,
        5.25,
        11.75,
        1.5,
        [
            ("Her Kutu = 1 GSM Örneği: ", "Yeşil renkli 128 Tümör ve mor renkli 9 Normal örneğin 16.202 prob setindeki log2 ifade dağılımını gösterir."),
            ("Teknik Kalite Onayı: ", "Tüm medyan çizgileri (~8.0) aynı yatay hizadadır; veri düzgün normalize edilmiştir ve teknik kayma yoktur."),
            ("Kritik Not: ", "Kutuların benzer olması genlerin aynı olduğu anlamına gelmez; sadece örneklerin kıyaslamaya uygun olduğunu kanıtlar."),
        ],
        font_size=13.5,
        space_after=6,
        bold_color=TEAL,
    )
    set_notes(
        s4,
        "Boxplot grafiğinde 137 örneğin tamamının medyan çizgileri yaklaşık 8 düzeyinde aynı hizada. Bu, verinin temiz normalize "
        "edildiğini ve teknik bir hata olmadığını gösterir. Elbette bu durum tek tek genlerin aynı olduğu anlamına gelmez.",
    )

    # --- SLIDE 5: 2.2 PCA ---
    s5 = prs.slides.add_slide(blank)
    set_slide_bg(s5)
    add_header_and_footer(s5, "2.2 PCA – Temel Bileşen Analizi", 5)
    add_card(s5, 0.55, 1.15, 7.25, 5.7, fill_color=WHITE, border_color=SOFT_STONE)
    add_picture_fit(s5, BASE_DIR / "pca.png", 0.7, 1.25, 6.95, 5.5)
    add_card(s5, 8.05, 1.15, 4.73, 5.7, fill_color=SOFT_STONE, border_color=TEAL, top_bar_color=TEAL)
    add_card_title(s5, 8.3, 1.4, 4.2, "Grafik Bize Ne Söylüyor?", color=ANTHRACITE, size=18)
    add_bullets(
        s5,
        8.3,
        1.98,
        4.23,
        4.6,
        [
            ("Boyut İndirgeme: ", "16.202 genlik veri PC1 (%16.4) ve PC2 (%8.9) eksenlerine özetlenmiştir."),
            ("Normal Küme: ", "Mor renkli 9 Normal örneğin tamamı grafiğin alt bölgesinde (PC2 < 0) toplanmıştır."),
            ("Tümör Heterojenliği: ", "128 Tümör örneğinin geniş yayılımı farklı klinik evreler, Gleason skorları ve hormona dirençli alt gruptan kaynaklanmaktadır."),
        ],
        font_size=14.5,
        space_after=16,
        bold_color=TEAL,
    )
    set_notes(
        s5,
        "PCA grafiği 16.202 genin bilgisini PC1 (%16.4) ve PC2 (%8.9) eksenlerine indirger. Mor Normal örnekler alt bölgede toplanırken, "
        "yeşil tümör örnekleri farklı evreler ve hormona dirençli alt grup nedeniyle daha geniş alana yayılmıştır.",
    )

    # --- SLIDE 6: 2.3 VOLCANO PLOT ---
    s6 = prs.slides.add_slide(blank)
    set_slide_bg(s6)
    add_header_and_footer(s6, "2.3 Volcano Plot – Değişim Büyüklüğü ve Anlamlılık", 6)
    add_card(s6, 0.55, 1.15, 6.95, 5.7, fill_color=WHITE, border_color=SOFT_STONE)
    add_picture_fit(s6, BASE_DIR / "volcano.jpg", 0.75, 1.25, 6.55, 5.5)
    add_card(s6, 7.75, 1.15, 5.03, 5.7, fill_color=SOFT_STONE, border_color=BORDEAUX, top_bar_color=BORDEAUX)
    add_card_title(s6, 8.0, 1.4, 4.5, "Volcano Plot Yorumu", color=ANTHRACITE, size=18)
    add_bullets(
        s6,
        8.0,
        1.98,
        4.53,
        4.6,
        [
            ("Eksenler: ", "X ekseni değişim yönü/miktarını (log2FC), Y ekseni istatistiksel gücü (−log10 P) gösterir."),
            ("Seçim Eşiği: ", "adj.P.Val < 0.05 ve |log2FC| ≥ 1 şartını sağlayan toplam 538 prob seti bulunmuştur."),
            ("Sağ Üst (Kırmızı — 118): ", "Tümörde anlamlı şekilde artan (Upregulated) prob setleri."),
            ("Sol Üst (Mavi — 420): ", "Tümörde anlamlı şekilde azalan (Downregulated) prob setleri."),
        ],
        font_size=14.5,
        space_after=14,
        bold_color=BORDEAUX,
    )
    set_notes(
        s6,
        "Volcano Plot'ta yatay eksen kat değişimini, dikey eksen ise istatistiksel anlamlılığı gösterir. "
        "Kırmızı noktalardaki 118 prob seti tümörde artmış, mavi noktalardaki 420 prob seti ise anlamlı şekilde azalmıştır.",
    )

    # --- SLIDE 7: 2.4 HEATMAP ---
    s7 = prs.slides.add_slide(blank)
    set_slide_bg(s7)
    add_header_and_footer(s7, "2.4 Heatmap – En Önemli 10 Genin İfade Profili", 7)
    add_card(s7, 0.55, 1.1, 12.23, 4.15, fill_color=WHITE, border_color=SOFT_STONE)
    add_picture_fit(s7, BASE_DIR / "heatmap.png", 0.7, 1.18, 11.93, 3.98)
    add_card(s7, 0.55, 5.38, 12.23, 1.52, fill_color=SOFT_STONE, border_color=TEAL, top_bar_color=TEAL)
    add_bullets(
        s7,
        0.8,
        5.52,
        11.75,
        1.25,
        [
            ("Net Grup Kontrastı: ", "Sol bloktaki 9 Normal örnek ile sağ bloktaki 128 Tümör örneği Z-score ölçeğinde keskin biçimde ayrılmaktadır."),
            ("Ters Yönlü İki Blok: ", "Üst 5 gen (HPN, SIM2, ARHGEF38, NETO2, BICD1) Normal'de mavi / Tümör'de kırmızı iken; alt 5 gen (DUOXA1, STAC, C2orf88, KRT4, CYP4B1) Normal'de kırmızı / Tümör'de mavidir."),
        ],
        font_size=13.5,
        space_after=6,
        bold_color=TEAL,
    )
    set_notes(
        s7,
        "Isı haritasında seçtiğimiz 10 genin 137 örnekteki Z-score profilleri görülüyor. Sol taraftaki Normal blokla sağdaki Tümör "
        "bloğu arasında çok net bir kırmızı-mavi renk ayrımı var; üst 5 gen tümörde artmış, alt 5 gen ise azalmış.",
    )

    # --- SLIDE 8: 3. GEN EKSPRESYON ANALİZİ — EN ÖNEMLİ 10 GEN ---
    s8 = prs.slides.add_slide(blank)
    set_slide_bg(s8)
    add_header_and_footer(s8, "3. Gen Ekspresyon Analizi – En Önemli 10 Gen", 8)

    add_card(s8, 0.55, 1.05, 12.23, 0.62, fill_color=SOFT_STONE, border_color=BORDEAUX)
    tb_f = s8.shapes.add_textbox(Inches(0.75), Inches(1.13), Inches(11.83), Inches(0.45))
    pf = tb_f.text_frame.paragraphs[0]
    pf.alignment = PP_ALIGN.CENTER
    rf = pf.add_run()
    rf.text = (
        "16.202 Prob Seti  →  538 Anlamlı DEG (adj.P < 0.05, |log2FC| ≥ 1)  →  482 Benzersiz Gen (94 Artan, 388 Azalan)  →  "
        "5 Upregulated + 5 Downregulated (SNORA71A kodlamadığı için hariç)"
    )
    rf.font.name = "Calibri"
    rf.font.size = Pt(12)
    rf.font.bold = True
    rf.font.color.rgb = ANTHRACITE

    t_shape = s8.shapes.add_table(11, 6, Inches(0.55), Inches(1.8), Inches(12.23), Inches(5.15))
    gt = t_shape.table
    widths = [0.65, 2.0, 1.65, 2.45, 2.05, 3.43]
    for ci, w in enumerate(widths):
        gt.columns[ci].width = Inches(w)

    headers = ["#", "Gene Symbol", "log2FC", "Kat Değişimi", "adj.P.Val", "Durum"]
    for ci, h in enumerate(headers):
        cell = gt.cell(0, ci)
        cell.vertical_alignment = MSO_ANCHOR.MIDDLE
        cell.fill.solid()
        cell.fill.fore_color.rgb = BORDEAUX
        p = cell.text_frame.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER if ci in {0, 2, 4} else PP_ALIGN.LEFT
        r = p.add_run()
        r.text = h
        r.font.name = "Calibri"
        r.font.size = Pt(13)
        r.font.bold = True
        r.font.color.rgb = WHITE

    for ri, g in enumerate(genes, 1):
        vals = [str(ri), g["symbol"], f"{g['logfc']:+.3f}", g["fold_txt"], f"{g['adj_p']:.2e}", g["status"]]
        is_up = g["logfc"] > 0
        row_bg = SOFT_STONE if ri % 2 == 1 else WHITE
        for ci, val in enumerate(vals):
            cell = gt.cell(ri, ci)
            cell.vertical_alignment = MSO_ANCHOR.MIDDLE
            cell.fill.solid()
            cell.fill.fore_color.rgb = row_bg
            p = cell.text_frame.paragraphs[0]
            p.alignment = PP_ALIGN.CENTER if ci in {0, 2, 4} else PP_ALIGN.LEFT
            r = p.add_run()
            r.text = val
            r.font.name = "Calibri"
            r.font.size = Pt(12.5)
            r.font.bold = (ci in {1, 5})
            if ci in {2, 5}:
                r.font.color.rgb = BORDEAUX if is_up else STEEL_BLUE
            else:
                r.font.color.rgb = ANTHRACITE
    set_notes(
        s8,
        "16.202 prob setini filtreleyip boş ve tekrarlı kayıtları temizlediğimizde 482 benzersiz gen bulduk. "
        "STRING analiziyle uyumlu olması için protein kodlamayan SNORA71A'yı çıkarıp en anlamlı 5 artan ve 5 azalan geni seçtik.",
    )

    # --- SLIDE 9: 3. UPREGULATED & DOWNREGULATED YORUMU ---
    s9 = prs.slides.add_slide(blank)
    set_slide_bg(s9)
    add_header_and_footer(s9, "3. Upregulated ve Downregulated Genlerin Biyolojik Yorumu", 9)

    add_card(s9, 0.55, 1.15, 5.95, 5.7, fill_color=WHITE, border_color=SOFT_STONE, top_bar_color=BORDEAUX)
    add_card_title(s9, 0.8, 1.38, 5.45, "Upregulated — Tümörde Artan 5 Gen", color=BORDEAUX, size=18)
    up_bullets = [(f"{g['symbol']} ({g['logfc']:+.2f}): ", g["role"]) for g in genes[:5]]
    add_bullets(s9, 0.8, 1.92, 5.45, 4.7, up_bullets, font_size=14, space_after=12, bold_color=BORDEAUX)

    add_card(s9, 6.83, 1.15, 5.95, 5.7, fill_color=WHITE, border_color=SOFT_STONE, top_bar_color=STEEL_BLUE)
    add_card_title(s9, 7.08, 1.38, 5.45, "Downregulated — Tümörde Azalan 5 Gen", color=STEEL_BLUE, size=18)
    down_bullets = [(f"{g['symbol']} ({g['logfc']:+.2f}): ", g["role"]) for g in genes[5:]]
    add_bullets(s9, 7.08, 1.92, 5.45, 4.7, down_bullets, font_size=14, space_after=12, bold_color=STEEL_BLUE)
    set_notes(
        s9,
        "Artan genlerde HPN (3.79 kat) ve SIM2 (4.17 kat) prostat kanserinde en bilinen tümör ilerleme biyobelirteçleridir. "
        "Azalan genlerde ise KRT4 epitel bütünlüğü, DUOXA1 oksidatif denge ve CYP4B1 metabolik görevleriyle tümörde baskılanmıştır.",
    )

    # --- SLIDE 10: 4. STRING ANALİZİ ---
    s10 = prs.slides.add_slide(blank)
    set_slide_bg(s10)
    add_header_and_footer(s10, "4. STRING Protein-Protein Etkileşim Analizi", 10)

    add_card(s10, 0.55, 1.15, 7.35, 5.7, fill_color=WHITE, border_color=SOFT_STONE)
    add_picture_fit(s10, BASE_DIR / "string_network.png", 0.7, 1.25, 7.05, 5.5)

    add_card(s10, 8.15, 1.15, 4.63, 5.7, fill_color=SOFT_STONE, border_color=STEEL_BLUE, top_bar_color=STEEL_BLUE)
    add_card_title(s10, 8.4, 1.4, 4.1, "Ağ Bulguları (STRING v12.5)", color=ANTHRACITE, size=18)
    add_bullets(
        s10,
        8.4,
        1.98,
        4.15,
        4.65,
        [
            ("Doğrudan Etkileşim (0): ", "10 gen doğrudan birbirine bağlanmamaktadır; bu durum kanserde bağımsız yolakların etkilendiğini gösterir."),
            ("1. Derece Ortaklar (+More): ", "5 ortak protein eklenince toplam 15 protein ve 7 etkileşim ortaya çıkmıştır."),
            ("KRT4 – RNF208 – CYP4B1: ", "Azalan iki gen RNF208 köprüsüyle bağlanır."),
            ("HPN – TMPRSS11F & SIM2 – FOXR2: ", "Artan genlerin fonksiyonel eşleşmeleri."),
            ("STAC – KIR3DL3 – TRIM45: ", "Üçgen etkileşim kümesi oluşturur."),
        ],
        font_size=13.5,
        space_after=10,
        bold_color=STEEL_BLUE,
    )
    set_notes(
        s10,
        "STRING analizinde 10 genin kendi arasında doğrudan bağlantı olmaması, prostat kanserinde farklı biyolojik yolakların "
        "bağımsız etkilendiğini gösterir. +More ile 1. derece ortakları eklediğimizde 15 protein ve 7 etkileşim ortaya çıktı.",
    )

    # --- SLIDE 11: SONUÇ VE TEŞEKKÜRLER ---
    s11 = prs.slides.add_slide(blank)
    set_slide_bg(s11)
    add_header_and_footer(s11, "Sonuç ve Teşekkürler", 11)

    add_card(s11, 0.55, 1.18, 12.23, 3.8, fill_color=WHITE, border_color=SOFT_STONE, top_bar_color=TEAL)
    add_card_title(s11, 0.85, 1.4, 11.6, "Çalışmadan Çıkan Temel Sonuçlar", color=ANTHRACITE, size=19)
    add_bullets(
        s11,
        0.85,
        1.95,
        11.6,
        2.9,
        [
            ("Veri Kalitesi Doğrulandı: ", "GSE200879 (128 Tümör vs 9 Normal) Boxplot ve PCA ile tutarlı bulunmuştur."),
            ("482 Anlamlı Gen: ", "Prostat kanserinde 94 gen anlamlı şekilde artmış, 388 gen ise azalmıştır."),
            ("Güçlü Aday İmzalar: ", "HPN (+3.79 kat) ve SIM2 (+4.17 kat) artışı ile DUOXA1, STAC, KRT4, CYP4B1 azalışı öne çıkmaktadır."),
            ("Bağımsız Yolaklar: ", "STRING ağı, bu genlerin RNF208, TMPRSS11F, FOXR2 ve TRIM45 ortaklarıyla çoklu yolaklar üzerinden çalıştığını göstermiştir."),
        ],
        font_size=14.5,
        space_after=10,
        bold_color=TEAL,
    )

    add_card(s11, 0.55, 5.2, 12.23, 1.55, fill_color=SOFT_STONE, border_color=BORDEAUX)
    tb_end = s11.shapes.add_textbox(Inches(0.85), Inches(5.32), Inches(11.6), Inches(1.3))
    tf_e = tb_end.text_frame
    tf_e.word_wrap = True
    tf_e.vertical_anchor = MSO_ANCHOR.MIDDLE
    pe1 = tf_e.paragraphs[0]
    pe1.alignment = PP_ALIGN.CENTER
    re1 = pe1.add_run()
    re1.text = "Dinlediğiniz için teşekkür ederiz."
    re1.font.name = "Calibri"
    re1.font.size = Pt(24)
    re1.font.bold = True
    re1.font.color.rgb = BORDEAUX

    set_notes(
        s11,
        "Özetle GSE200879 analizimizde 482 benzersiz değişen gen bulduk; özellikle HPN ve SIM2 artışı ile DUOXA1, STAC, "
        "KRT4 ve CYP4B1 azalışı prostat tümörünü güçlü biçimde ayırıyor. Dinlediğiniz için teşekkür ederiz.",
    )

    prs.save(OUTPUT_PPTX)
    print(f"Saved PowerPoint presentation: {OUTPUT_PPTX}")


if __name__ == "__main__":
    build_deck()
