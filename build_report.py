"""Build the FET407 Final Project Word report (.docx) for GSE200879."""

import csv
from pathlib import Path

from docx import Document
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm, Pt, RGBColor

BASE_DIR = Path(__file__).resolve().parent
TOP_TABLE_PATH = BASE_DIR / "GSE200879.top.table.tsv"
OUTPUT_DOCX = BASE_DIR / "FET407_Final_Raporu_GSE200879.docx"

# Word Report Color Palette
BORDEAUX_HEX = "841628"
BORDEAUX_RGB = RGBColor(0x84, 0x16, 0x28)  # #841628 - Kurumsal Bordo
INK_RGB = RGBColor(0x1F, 0x29, 0x37)       # #1F2937 - Koyu Mürekkep
SLATE_RGB = RGBColor(0x47, 0x55, 0x69)     # #475569 - Klinik Arduvaz
GLACIER_HEX = "F1F5F9"                     # #F1F5F9 - Buzul Grisi
UP_RED_RGB = RGBColor(0xB9, 0x1C, 0x1C)    # #B91C1C - Artış (Upregulated)
DOWN_BLUE_RGB = RGBColor(0x1D, 0x4E, 0xD8) # #1D4ED8 - Azalış (Downregulated)
BORDER_HEX = "CBD5E1"

SELECTED_GENES = [
    ("GSHG0014815", "HPN", "Hepsin (Serin Proteaz)", "Hücre yüzeyinde yer alan serin proteazdır; prostat kanseri dokularında güçlü biçimde aşırı ifade edilerek hücre dışı matriks yıkımı ve tümör ilerlemesi ile ilişkilendirilir."),
    ("GSHG0019461", "SIM2", "Single-Minded Family BHLH Transcription Factor 2", "Transkripsiyon faktörüdür; literatürde prostat adenokarsinomunda sıklıkla aşırı ifade edilen ve tümör agresifliğiyle bağlantılı biyobelirteçlerden biri olarak bilinir."),
    ("GSHG0033965", "ARHGEF38", "Rho Guanine Nucleotide Exchange Factor 38", "Rho GTPaz sinyal yolaklarını düzenleyen proteindir; hücre iskeleti organizasyonu ve kanser hücresi göçü süreçlerinde rol oynar."),
    ("GSHG0011826", "NETO2", "Neuropilin And Tolloid Like 2", "Transmembran sinyal düzenleyici proteindir; çeşitli solid tümörlerde tümör büyümesi ve hücre proliferasyonu ile ilişkili olarak artmış ekspresyon gösterir."),
    ("GSHG0006575", "BICD1", "BICD Cargo Adaptor 1", "Hücre içi vezikül ve organel taşınımında görevli adaptör proteindir; kanser hücrelerinde artan metabolik ve bölünme trafiğini destekler."),
    ("GSHG0010384", "DUOXA1", "Dual Oxidase Maturation Factor 1", "Reaktif oksijen türleri (ROS) üretiminde görevli DUOX1 enziminin olgunlaşma faktörüdür; prostat tümör dokusunda normal epitele kıyasla belirgin şekilde baskılanmıştır."),
    ("GSHG0020690", "STAC", "SH3 And Cysteine Rich Domain", "Hücre içi sinyal iletimi ve iyon kanalı düzenlenmesinde rol oynar; normal prostat dokusunda yüksek iken tümör dokusunda anlamlı biçimde azalmıştır."),
    ("GSHG0017064", "C2orf88", "Chromosome 2 Open Reading Frame 88 (SMIM31)", "Hücre farklılaşması ve epitel homeostazı ile ilişkili proteindir; kanserleşme sürecinde ifadesi belirgin şekilde düşmektedir."),
    ("GSHG0007496", "KRT4", "Keratin 4", "Normal epitel dokunun yapısal bütünlüğünü sağlayan tip II sitokeratin proteinidir; tümör dokusunda doku mimarisinin bozulmasına paralel olarak azalır."),
    ("GSHG0000487", "CYP4B1", "Cytochrome P450 Family 4 Subfamily B Member 1", "İlaç ve endojen bileşik metabolizmasında görevli sitokrom P450 enzimidir; prostat tümör dokusunda metabolik yeniden programlanma nedeniyle önemli ölçüde baskılanmıştır."),
]


def load_gene_stats(tsv_path: Path) -> list[dict]:
    """Read exact adj.P.Val and logFC values from GEO2R full table."""
    by_id: dict[str, dict] = {}
    with open(tsv_path, encoding="utf-8") as fh:
        for row in csv.DictReader(fh, delimiter="\t"):
            by_id[row["ID"].strip()] = row

    results = []
    for probe_id, sym, full_name, desc in SELECTED_GENES:
        row = by_id[probe_id]
        actual_sym = row["Gene.Symbol"].strip()
        if actual_sym != sym:
            raise ValueError(f"Mismatch for {probe_id}: expected {sym}, got {actual_sym}")
        logfc = float(row["logFC"])
        adj_p = float(row["adj.P.Val"])
        fold = 2 ** abs(logfc)
        status = "Upregulated (Artmış)" if logfc > 0 else "Downregulated (Azalmış)"
        fold_txt = f"{fold:.2f} kat artış" if logfc > 0 else f"{fold:.2f} kat azalış"
        results.append(
            {
                "id": probe_id,
                "symbol": sym,
                "full_name": full_name,
                "desc": desc,
                "logfc": logfc,
                "adj_p": adj_p,
                "fold_txt": fold_txt,
                "status": status,
            }
        )
    return results


def set_cell_shading(cell, fill_hex: str) -> None:
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    cell._tc.get_or_add_tcPr().append(shading)


def set_cell_margins(cell, top=90, bottom=90, left=130, right=130) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for side, val in [("top", top), ("bottom", bottom), ("left", left), ("right", right)]:
        node = OxmlElement(f"w:{side}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def style_table_borders(table, border_hex: str = BORDER_HEX) -> None:
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="6" w:space="0" w:color="{border_hex}"/>'
        f'<w:bottom w:val="single" w:sz="8" w:space="0" w:color="{BORDEAUX_HEX}"/>'
        f'<w:left w:val="single" w:sz="4" w:space="0" w:color="{border_hex}"/>'
        f'<w:right w:val="single" w:sz="4" w:space="0" w:color="{border_hex}"/>'
        f'<w:insideH w:val="single" w:sz="4" w:space="0" w:color="{border_hex}"/>'
        f'<w:insideV w:val="single" w:sz="4" w:space="0" w:color="{border_hex}"/>'
        f"</w:tblBorders>"
    )
    tblPr.append(borders)


def add_page_number_footer(section) -> None:
    footer = section.footer
    p = footer.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    r1 = p.add_run("FET407 Biyoinformatiğe Giriş | GSE200879 Final Raporu    Sayfa ")
    r1.font.name = "Calibri"
    r1.font.size = Pt(9)
    r1.font.color.rgb = SLATE_RGB

    fldSimple = OxmlElement("w:fldSimple")
    fldSimple.set(qn("w:instr"), "PAGE")
    p._p.append(fldSimple)


def add_section_heading(doc: Document, text: str) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(14)
    p.paragraph_format.space_after = Pt(6)
    p.paragraph_format.keep_with_next = True
    pPr = p._p.get_or_add_pPr()
    pBdr = parse_xml(
        f'<w:pBdr {nsdecls("w")}>'
        f'<w:bottom w:val="single" w:sz="8" w:space="3" w:color="{BORDEAUX_HEX}"/>'
        f"</w:pBdr>"
    )
    pPr.append(pBdr)
    run = p.add_run(text)
    run.font.name = "Calibri"
    run.font.size = Pt(14)
    run.font.bold = True
    run.font.color.rgb = BORDEAUX_RGB


def add_sub_heading(doc: Document, text: str) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(10)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.keep_with_next = True
    run = p.add_run(text)
    run.font.name = "Calibri"
    run.font.size = Pt(11.5)
    run.font.bold = True
    run.font.color.rgb = SLATE_RGB


def add_body_para(doc: Document, text: str, bold_prefix: str = "", space_after: int = 6) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.15
    if bold_prefix:
        rb = p.add_run(bold_prefix)
        rb.font.name = "Calibri"
        rb.font.size = Pt(10.5)
        rb.font.bold = True
        rb.font.color.rgb = INK_RGB
    r = p.add_run(text)
    r.font.name = "Calibri"
    r.font.size = Pt(10.5)
    r.font.color.rgb = INK_RGB


def add_caption_para(doc: Document, text: str, space_after: int = 8) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(2)
    p.paragraph_format.space_after = Pt(space_after)
    r = p.add_run(text)
    r.font.name = "Calibri"
    r.font.size = Pt(9.5)
    r.font.bold = True
    r.font.color.rgb = SLATE_RGB


def add_gene_bullet(doc: Document, gene: dict, is_up: bool) -> None:
    """Render gene description bullet with ONLY the gene symbol colored in scientific contrast."""
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.line_spacing = 1.15

    r_bul = p.add_run("• ")
    r_bul.font.name = "Calibri"
    r_bul.font.size = Pt(10.5)
    r_bul.font.bold = True
    r_bul.font.color.rgb = INK_RGB

    r_sym = p.add_run(gene["symbol"])
    r_sym.font.name = "Calibri"
    r_sym.font.size = Pt(10.5)
    r_sym.font.bold = True
    r_sym.font.color.rgb = UP_RED_RGB if is_up else DOWN_BLUE_RGB

    r_name = p.add_run(f" ({gene['full_name']})")
    r_name.font.name = "Calibri"
    r_name.font.size = Pt(10.5)
    r_name.font.bold = True
    r_name.font.color.rgb = INK_RGB

    r_rest = p.add_run(
        f" (log2FC = {gene['logfc']:+.3f}, {gene['fold_txt']}, adj.P.Val = {gene['adj_p']:.2e}): {gene['desc']}"
    )
    r_rest.font.name = "Calibri"
    r_rest.font.size = Pt(10.5)
    r_rest.font.color.rgb = INK_RGB


def add_figure(doc: Document, img_path: Path, width_cm: float, caption: str) -> None:
    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.space_before = Pt(6)
    p_img.paragraph_format.space_after = Pt(3)
    p_img.paragraph_format.keep_with_next = True
    run = p_img.add_run()
    run.add_picture(str(img_path), width=Cm(width_cm))

    p_cap = doc.add_paragraph()
    p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_cap.paragraph_format.space_before = Pt(0)
    p_cap.paragraph_format.space_after = Pt(6)
    rc = p_cap.add_run(caption)
    rc.font.name = "Calibri"
    rc.font.size = Pt(9.5)
    rc.font.bold = True
    rc.font.color.rgb = SLATE_RGB


def populate_styled_table(
    doc: Document,
    headers: list[str],
    rows: list[list[str]],
    col_widths_cm: list[float],
    center_cols: set[int] | None = None,
    row_pad_tb: int = 80,
    first_row_shaded: bool = False,
    highlight_gene_table: bool = False,
) -> None:
    center_cols = center_cols or set()
    table = doc.add_table(rows=1 + len(rows), cols=len(headers))
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    style_table_borders(table)

    # Header row
    hdr_cells = table.rows[0].cells
    for idx, text in enumerate(headers):
        cell = hdr_cells[idx]
        cell.width = Cm(col_widths_cm[idx])
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        set_cell_shading(cell, BORDEAUX_HEX)
        set_cell_margins(cell, top=100, bottom=100, left=110, right=110)
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER if idx in center_cols else WD_ALIGN_PARAGRAPH.LEFT
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        run = p.add_run(text)
        run.font.name = "Calibri"
        run.font.size = Pt(10)
        run.font.bold = True
        run.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)

    # Data rows
    for r_idx, row_vals in enumerate(rows):
        row_cells = table.rows[r_idx + 1].cells
        if first_row_shaded:
            bg = GLACIER_HEX if r_idx % 2 == 0 else "FFFFFF"
        else:
            bg = GLACIER_HEX if r_idx % 2 == 1 else "FFFFFF"

        is_up_row = highlight_gene_table and "Upregulated" in row_vals[5]
        for c_idx, val in enumerate(row_vals):
            cell = row_cells[c_idx]
            cell.width = Cm(col_widths_cm[c_idx])
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            set_cell_shading(cell, bg)
            set_cell_margins(cell, top=row_pad_tb, bottom=row_pad_tb, left=110, right=110)
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER if c_idx in center_cols else WD_ALIGN_PARAGRAPH.LEFT
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            run = p.add_run(val)
            run.font.name = "Calibri"
            run.font.size = Pt(9.5)

            if highlight_gene_table and c_idx in {1, 5}:
                run.font.bold = True
                run.font.color.rgb = UP_RED_RGB if is_up_row else DOWN_BLUE_RGB
            else:
                run.font.color.rgb = INK_RGB


def build_document() -> None:
    genes = load_gene_stats(TOP_TABLE_PATH)

    doc = Document()
    section = doc.sections[0]
    section.page_width = Cm(21.0)
    section.page_height = Cm(29.7)
    section.top_margin = Cm(2.2)
    section.bottom_margin = Cm(2.2)
    section.left_margin = Cm(2.2)
    section.right_margin = Cm(2.2)
    section.different_first_page_header_footer = True
    add_page_number_footer(section)

    normal_style = doc.styles["Normal"]
    normal_style.font.name = "Calibri"
    normal_style.font.size = Pt(10.5)

    # --- Cover Page (Page 1) ---
    p_logo = doc.add_paragraph()
    p_logo.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_logo.paragraph_format.space_before = Pt(18)
    p_logo.paragraph_format.space_after = Pt(28)
    p_logo.add_run().add_picture(str(BASE_DIR / "topkapi_logo.png"), width=Cm(9.5))

    meta_lines = [
        ("Fakülte – Bölüm: ", "Mühendislik ve Doğa Bilimleri Fakültesi – Yazılım Mühendisliği"),
        ("Dönem – Ders: ", "Güz – Biyoinformatiğe Giriş (FET407)"),
        ("Öğretim Elemanı: ", "Dr. Öğr. Üyesi Mahsa Torkamanian Afshar"),
    ]
    for label, val in meta_lines:
        pm = doc.add_paragraph()
        pm.alignment = WD_ALIGN_PARAGRAPH.CENTER
        pm.paragraph_format.space_before = Pt(0)
        pm.paragraph_format.space_after = Pt(6)
        rl = pm.add_run(label)
        rl.font.name = "Calibri"
        rl.font.size = Pt(11.5)
        rl.font.bold = True
        rl.font.color.rgb = BORDEAUX_RGB
        rv = pm.add_run(val)
        rv.font.name = "Calibri"
        rv.font.size = Pt(11.5)
        rv.font.color.rgb = INK_RGB

    p_rpt = doc.add_paragraph()
    p_rpt.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_rpt.paragraph_format.space_before = Pt(34)
    p_rpt.paragraph_format.space_after = Pt(8)
    r_rpt = p_rpt.add_run("FİNAL PROJESİ RAPORU")
    r_rpt.font.name = "Calibri"
    r_rpt.font.size = Pt(14)
    r_rpt.font.bold = True
    r_rpt.font.color.rgb = BORDEAUX_RGB

    p_title = doc.add_paragraph()
    p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_title.paragraph_format.space_before = Pt(0)
    p_title.paragraph_format.space_after = Pt(34)
    r_title = p_title.add_run("Prostat Kanserinde Mikroarray Gen Ekspresyon Analizi (GSE200879)")
    r_title.font.name = "Calibri"
    r_title.font.size = Pt(17)
    r_title.font.bold = True
    r_title.font.color.rgb = BORDEAUX_RGB

    # Group 15 Student / Signature Table
    populate_styled_table(
        doc,
        headers=["Grup No", "Öğrenci No", "Adı Soyadı", "İmza"],
        rows=[
            ["15", "22040301100", "MOHAMAD HUSSEIN", ""],
            ["15", "22040301167", "MOHAMAD HADDAD", ""],
            ["15", "23040301040", "İLHAN YANMAZ", ""],
        ],
        col_widths_cm=[2.2, 3.8, 6.8, 3.8],
        center_cols={0, 1},
        row_pad_tb=140,
        first_row_shaded=True,
    )

    doc.add_page_break()

    # --- 1. KANSER VE VERİ SETİ ---
    add_section_heading(doc, "1. Kanser ve Veri Seti")
    add_body_para(
        doc,
        "Prostat kanseri, dünya genelinde erkeklerde en sık teşhis edilen kanser türlerinden biridir. "
        "Erken tanıda yaygın olarak kullanılan PSA (Prostate Specific Antigen) testi, tek başına iyi huylu "
        "prostat büyümesi ile saldırgan tümörleri ayırt etmede sınırlı kalabilmektedir. Bu nedenle hastalık "
        "dokusu ile normal prostat dokusundaki gen ekspresyon farklarını (RNA düzeyindeki değişimleri) "
        "karşılaştırmak, yeni tanı ve prognoz biyobelirteçlerinin keşfi açısından büyük önem taşımaktadır."
    )
    add_body_para(
        doc,
        "Bu çalışmada NCBI Gene Expression Omnibus (GEO) veri tabanından alınan GSE200879 erişim numaralı "
        "insan prostat kanseri mikroarray veri seti incelenmiştir. Veri seti, dondurulmuş primer "
        "prostatektomi dokularından elde edilen toplam 137 doku örneğini (GSM) içermektedir; bu örneklerin "
        "128'i tümör dokusu (115 primer tümör ve 13 hormona dirençli tümör), 9'u ise sağlıklı/normal "
        "prostat dokusudur. Tüm örnekler tek bir mikroarray platformu (GPL32170) üzerinde ölçülmüştür."
    )

    populate_styled_table(
        doc,
        headers=["Özellik", "Değer / Açıklama"],
        rows=[
            ["Kanser Türü", "Prostat Kanseri (Prostate Cancer)"],
            ["Veri Kaynağı ve Erişim No", "NCBI GEO – GSE200879"],
            ["Organizma ve Doku", "Homo sapiens (Primer prostatektomi doku örnekleri)"],
            ["Platform (GPL)", "GPL32170 – [HTA-2_0] Affymetrix Human Transcriptome Array 2.0 (16.202 prob seti)"],
            ["Toplam Örnek Sayısı", "137 GSM örneği"],
            ["Karşılaştırılan Gruplar", "Tumor: 128 örnek (115 primer + 13 hormona dirençli) | Normal: 9 örnek"],
            ["Analiz Aracı ve Yöntem", "NCBI GEO2R (limma moderated t-test, Benjamini-Hochberg FDR düzeltmesi)"],
            ["Karşılaştırma Yönü ve Eşik", "Tumor vs Normal (Tümör − Normal) | adj.P.Val < 0.05 ve |log2FC| ≥ 1"],
        ],
        col_widths_cm=[5.2, 11.4],
    )
    add_caption_para(doc, "Tablo 1. GSE200879 prostat kanseri mikroarray veri seti ve analiz özeti.")

    # --- 2. GRAFİKLER VE YORUMLAMA ---
    add_section_heading(doc, "2. Grafikler ve Yorumlama")

    add_sub_heading(doc, "2.1 Boxplot (Örnek Dağılımı ve Normalizasyon Kontrolü)")
    add_figure(
        doc,
        BASE_DIR / "boxplot.png",
        width_cm=16.0,
        caption="Şekil 1. GSE200879 veri setindeki 137 doku örneğinin (128 Tümör, 9 Normal) log2 ifade dağılımı (Boxplot).",
    )
    add_body_para(
        doc,
        "Boxplot grafiğinde her dikey kutu bir doku örneğini (GSM), kutuların ortasındaki siyah yatay çizgi "
        "ise o örneğin medyan ifade düzeyini temsil etmektedir. Yeşil renkli 128 tümör örneği ile mor renkli "
        "9 normal örneğin kutuları ve medyan çizgilerinin (~8.0 düzeyinde) aynı hizada yer alması, verinin "
        "önceden düzgün şekilde normalize edildiğini ve örnekler arasında teknik bir kayma bulunmadığını "
        "göstermektedir. Kutuların benzer hizada olması tüm genlerin aynı düzeyde ifade edildiğini değil, "
        "örneklerin istatistiksel karşılaştırmaya uygun olduğunu kanıtlar."
    )

    add_sub_heading(doc, "2.2 PCA (Temel Bileşen Analizi)")
    add_figure(
        doc,
        BASE_DIR / "pca.png",
        width_cm=13.5,
        caption="Şekil 2. 16.202 prob seti üzerinden hesaplanan Temel Bileşen Analizi (PCA) grafiği.",
    )
    add_body_para(
        doc,
        "PCA grafiği, 16.202 genlik yüksek boyutlu veriyi en fazla varyansı açıklayan iki özet eksene "
        "(PC1: %16.4 ve PC2: %8.9) indirgeyerek doku örnekleri arasındaki genel benzerliği gösterir. "
        "Grafikte mor renkli 9 Normal örneğin tamamının alt bölgede (PC2 < 0) toplandığı, yeşil renkli "
        "128 Tümör örneğinin ise çok daha geniş bir alana yayıldığı görülmektedir. Tümör örneklerindeki bu "
        "geniş dağılım, farklı klinik evreleri, Gleason skorlarını ve hormona dirençli alt grubu barındıran "
        "prostat tümörü heterojenliğini yansıtmaktadır."
    )

    add_sub_heading(doc, "2.3 Volcano Plot (Değişim Büyüklüğü ve Anlamlılık)")
    add_figure(
        doc,
        BASE_DIR / "volcano.jpg",
        width_cm=12.0,
        caption="Şekil 3. Tumor vs Normal karşılaştırmasına ait Volcano Plot grafiği (adj.P.Val < 0.05, |log2FC| ≥ 1).",
    )
    add_body_para(
        doc,
        "Volcano Plot grafiğinde X ekseni ifade değişiminin yönünü ve büyüklüğünü (log2FC), Y ekseni ise "
        "istatistiksel anlamlılık gücünü (−log10 P değeri) göstermektedir. Eşik değerlerini (adj.P.Val < 0.05 "
        "ve |log2FC| ≥ 1) sağlayan toplam 538 prob seti belirlenmiştir: sağ üstteki kırmızı noktalar tümör "
        "dokularında anlamlı şekilde artan 118 prob setini (upregulated), sol üstteki mavi noktalar ise "
        "anlamlı şekilde azalan 420 prob setini (downregulated) temsil etmektedir. Ortadaki siyah noktalar "
        "istatistiksel veya kat değişimi eşiğini geçemeyen genlerdir."
    )

    add_sub_heading(doc, "2.4 Heatmap (Isı Haritası)")
    add_figure(
        doc,
        BASE_DIR / "heatmap.png",
        width_cm=16.0,
        caption="Şekil 4. Seçilen en önemli 10 genin 137 örnekteki Z-score normalize Heatmap (Isı Haritası) profili.",
    )
    add_body_para(
        doc,
        "Heatmap grafiği, belirlediğimiz en önemli 10 genin (satırlar) 9 Normal ve 128 Tümör örneğindeki "
        "(sütunlar) Z-score standartlaştırılmış ifade düzeylerini görselleştirmektedir. Sol taraftaki Normal "
        "blok ile sağ taraftaki Tümör bloğu arasında belirgin bir renk zıtlığı gözlenmektedir: üstteki 5 gen "
        "(HPN, SIM2, ARHGEF38, NETO2, BICD1) normal dokularda düşük (mavi) iken tümör dokularında yüksek "
        "(kırmızı) ifade edilmekte; alttaki 5 gen (DUOXA1, STAC, C2orf88, KRT4, CYP4B1) ise normal dokularda "
        "yüksek (kırmızı) iken tümör dokularında belirgin şekilde düşmektedir (mavi)."
    )

    # --- 3. GEN EKSPRESYON ANALİZİ ---
    add_section_heading(doc, "3. Gen Ekspresyon Analizi")
    add_body_para(
        doc,
        "GEO2R ile yapılan limma analizi sonucunda toplam 16.202 prob setinden adj.P.Val < 0.05 ve |log2FC| ≥ 1 "
        "kriterlerini karşılayan 538 anlamlı prob seti (118 artan, 420 azalan) elde edilmiştir. Gen sembolü boş "
        "(---) veya belirsiz (//) olan satırlar ve aynı gene ait tekrarlı prob setleri temizlendiğinde 482 "
        "benzersiz anlamlı gen (94 upregulated, 388 downregulated) kalmıştır. Hem artan hem azalan genleri "
        "dengeli biçimde incelemek ve sonraki STRING protein etkileşim analizine uygun protein kodlayan genleri "
        "seçmek amacıyla (protein kodlamayan SNORA71A hariç tutularak), adj.P.Val değerine göre en anlamlı "
        "5 upregulated ve 5 downregulated olmak üzere toplam 10 gen belirlenmiştir."
    )

    gene_rows = []
    for idx, g in enumerate(genes, 1):
        gene_rows.append(
            [
                str(idx),
                g["symbol"],
                f"{g['logfc']:+.3f}",
                g["fold_txt"],
                f"{g['adj_p']:.2e}",
                g["status"],
            ]
        )

    populate_styled_table(
        doc,
        headers=["#", "Gene Symbol", "log2FC", "Kat Değişimi", "adj.P.Val", "Durum"],
        rows=gene_rows,
        col_widths_cm=[1.0, 2.7, 2.1, 3.3, 2.7, 4.8],
        center_cols={0, 2, 4},
        highlight_gene_table=True,
    )
    add_caption_para(
        doc,
        "Tablo 2. Tumor vs Normal karşılaştırmasında belirlenen en önemli 10 gen (5 Upregulated, 5 Downregulated).",
    )

    add_sub_heading(doc, "Upregulated (Tümör Dokusunda İfadesi Artan) Genler")
    for g in genes[:5]:
        add_gene_bullet(doc, g, is_up=True)

    add_sub_heading(doc, "Downregulated (Tümör Dokusunda İfadesi Azalan) Genler")
    for g in genes[5:]:
        add_gene_bullet(doc, g, is_up=False)

    # --- 4. STRING ANALİZİ ---
    add_section_heading(doc, "4. STRING Protein-Protein Etkileşim Analizi")
    add_figure(
        doc,
        BASE_DIR / "string_network.png",
        width_cm=15.5,
        caption="Şekil 5. Seçilen 10 gen ve 1. derece etkileşim ortaklarıyla oluşturulan STRING protein ağı (15 protein, 7 etkileşim).",
    )
    add_body_para(
        doc,
        "Belirlenen 10 protein kodlayan gen Homo sapiens organizması seçilerek STRING (v12.5) veritabanında "
        "analiz edilmiştir. İlk aşamada yalnızca bu 10 sorgu proteini arasında doğrudan bağlantı gözlenmemiştir "
        "(0 etkileşim). Bu bulgu, prostat kanserinde ifade düzeyi en güçlü biçimde değişen bu genlerin tek bir "
        "protein kompleksinden ziyade birbirinden farklı biyolojik süreçlerde (hücre yüzeyi proteolizi, "
        "transkripsiyon düzenlemesi, epitel yapısı ve metabolizma) bağımsız olarak rol aldığını göstermektedir."
    )
    add_body_para(
        doc,
        "Arka plandaki fonksiyonel bağlantıları ortaya çıkarmak amacıyla ağa 1. derece etkileşim ortakları "
        "eklendiğinde (+More) toplam 15 protein ve 7 etkileşim içeren bir ağ elde edilmiştir. Ağda özellikle "
        "downregulated KRT4 ve CYP4B1 proteinlerinin RNF208 üzerinden birbirine bağlandığı, downregulated STAC "
        "proteininin KIR3DL3 ve TRIM45 ile üçgen bir etkileşim kümesi oluşturduğu görülmektedir. Upregulated "
        "tarafta ise HPN serin proteazının TMPRSS11F ile, SIM2 transkripsiyon faktörünün ise FOXR2 ile güçlü "
        "etkileşimler kurduğu dikkat çekmektedir."
    )

    # --- 5. SONUÇ VE KAYNAKLAR ---
    add_section_heading(doc, "5. Sonuç ve Kaynaklar")
    add_body_para(
        doc,
        "Sonuç olarak GSE200879 veri seti üzerinde gerçekleştirilen mikroarray gen ekspresyon analizi, prostat "
        "kanserinde 482 benzersiz genin anlamlı düzeyde değiştiğini ortaya koymuştur. Özellikle HPN (+3.79 kat) "
        "ve SIM2 (+4.17 kat) gibi genlerin artışı ile DUOXA1, STAC, KRT4 ve CYP4B1 gibi genlerin azalışı, "
        "tümör dokusunu normal prostat dokusundan yüksek doğrulukla ayıran güçlü bir moleküler imza "
        "oluşturmaktadır."
    )
    add_body_para(doc, "https://www.ncbi.nlm.nih.gov/geo/", bold_prefix="• NCBI GEO: ", space_after=3)
    add_body_para(
        doc,
        "https://www.ncbi.nlm.nih.gov/geo/query/acc.cgi?acc=GSE200879",
        bold_prefix="• GSE200879 Veri Seti: ",
        space_after=3,
    )
    add_body_para(
        doc,
        "https://www.ncbi.nlm.nih.gov/geo/geo2r/?acc=GSE200879",
        bold_prefix="• NCBI GEO2R: ",
        space_after=3,
    )
    add_body_para(doc, "https://string-db.org/", bold_prefix="• STRING v12.5: ", space_after=3)

    doc.save(OUTPUT_DOCX)
    print(f"Saved Word report: {OUTPUT_DOCX}")


if __name__ == "__main__":
    build_document()
