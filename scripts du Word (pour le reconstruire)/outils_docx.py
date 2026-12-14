"""Briques de mise en page du document Word, au style des documents professionnels (Times New Roman, tableaux à
en-tête noir, encadrés gris à filet noir)."""
import re

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK, WD_TAB_ALIGNMENT, WD_TAB_LEADER
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

POLICE = "Times New Roman"
NOIR = RGBColor(0, 0, 0)
GRIS_TEXTE = RGBColor(0x59, 0x59, 0x59)
BLEU = RGBColor(0x1F, 0x4E, 0x79)
LARGEUR = 16.0          # cm de texte (A4, marges de 2,5 cm)
NBSP = " "


# ---------------------------------------------------------------- nombres à la française
def nb(v, dec=0):
    s = format(round(v, dec), ",.%df" % dec)
    return s.replace(",", NBSP).replace(".", ",")


def eur(v, dec=0):
    return nb(v, dec) + NBSP + "€"


def pct(v, dec=1, signe=False):
    s = nb(100 * v, dec)
    if signe and v > 0:
        s = "+" + s
    return s.replace("-", "−") + NBSP + "%"


# ---------------------------------------------------------------- XML
def _shd(element_pr, couleur):
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), couleur)
    element_pr.append(shd)


def ombrer(cellule, couleur):
    _shd(cellule._tc.get_or_add_tcPr(), couleur)


def bordures_cellule(cellule, **cotes):
    """cotes : top/left/bottom/right = (taille en huitièmes de point, couleur) ou None (aucune)."""
    tcPr = cellule._tc.get_or_add_tcPr()
    b = OxmlElement("w:tcBorders")
    for cote in ("top", "left", "bottom", "right"):
        e = OxmlElement("w:%s" % cote)
        v = cotes.get(cote)
        if v is None:
            e.set(qn("w:val"), "nil")
        else:
            e.set(qn("w:val"), "single")
            e.set(qn("w:sz"), str(v[0]))
            e.set(qn("w:color"), v[1])
        b.append(e)
    tcPr.append(b)


def marges_cellule(cellule, haut=60, bas=60, gauche=100, droite=100):
    tcPr = cellule._tc.get_or_add_tcPr()
    m = OxmlElement("w:tcMar")
    for cote, v in (("top", haut), ("bottom", bas), ("start", gauche), ("end", droite)):
        e = OxmlElement("w:%s" % cote)
        e.set(qn("w:w"), str(v))
        e.set(qn("w:type"), "dxa")
        m.append(e)
    tcPr.append(m)


def bordures_tableau(tableau, taille=4, couleur="000000"):
    tblPr = tableau._tbl.tblPr
    b = OxmlElement("w:tblBorders")
    for cote in ("top", "left", "bottom", "right", "insideH", "insideV"):
        e = OxmlElement("w:%s" % cote)
        e.set(qn("w:val"), "single")
        e.set(qn("w:sz"), str(taille))
        e.set(qn("w:color"), couleur)
        b.append(e)
    tblPr.append(b)


def largeurs(tableau, cms):
    tableau.autofit = False
    tblPr = tableau._tbl.tblPr
    w = OxmlElement("w:tblW")
    w.set(qn("w:w"), str(int(sum(cms) * 567)))
    w.set(qn("w:type"), "dxa")
    tblPr.append(w)
    lay = OxmlElement("w:tblLayout")
    lay.set(qn("w:type"), "fixed")
    tblPr.append(lay)
    grid = tableau._tbl.tblGrid
    for k, gc in enumerate(grid.findall(qn("w:gridCol"))):
        gc.set(qn("w:w"), str(int(cms[k] * 567)))
    for ligne in tableau.rows:
        for k, c in enumerate(ligne.cells):
            c.width = Cm(cms[k])


def ligne_insecable(ligne, entete=False):
    trPr = ligne._tr.get_or_add_trPr()
    e = OxmlElement("w:cantSplit")
    trPr.append(e)
    if entete:
        h = OxmlElement("w:tblHeader")
        trPr.append(h)


def champ(paragraphe, code):
    """Un champ Word (PAGE, NUMPAGES…) dans un paragraphe."""
    run = paragraphe.add_run()
    for typ, texte in (("begin", None), (None, code), ("separate", None), (None, "1"), ("end", None)):
        if typ:
            f = OxmlElement("w:fldChar")
            f.set(qn("w:fldCharType"), typ)
            run._r.append(f)
        elif texte == code:
            t = OxmlElement("w:instrText")
            t.set(qn("xml:space"), "preserve")
            t.text = " %s " % code
            run._r.append(t)
        else:
            t = OxmlElement("w:t")
            t.text = texte
            run._r.append(t)
    return run


def filet_bas(paragraphe, taille=6, couleur="000000"):
    pPr = paragraphe._p.get_or_add_pPr()
    b = OxmlElement("w:pBdr")
    e = OxmlElement("w:bottom")
    e.set(qn("w:val"), "single")
    e.set(qn("w:sz"), str(taille))
    e.set(qn("w:space"), "4")
    e.set(qn("w:color"), couleur)
    b.append(e)
    pPr.append(b)


# ---------------------------------------------------------------- le document
class Rapport:
    def __init__(self):
        self.doc = Document()
        self.n_schema = self.n_graph = self.n_tableau = 0
        self.titres = []        # (niveau, texte) pour le sommaire
        d = self.doc
        s = d.sections[0]
        s.page_height, s.page_width = Cm(29.7), Cm(21.0)
        s.left_margin = s.right_margin = Cm(2.5)
        s.top_margin, s.bottom_margin = Cm(2.4), Cm(2.2)
        s.header_distance, s.footer_distance = Cm(1.1), Cm(1.0)
        st = d.styles
        normal = st["Normal"]
        normal.font.name, normal.font.size = POLICE, Pt(11.5)
        normal.element.rPr.rFonts.set(qn("w:eastAsia"), POLICE)
        lang = OxmlElement("w:lang")
        lang.set(qn("w:val"), "fr-FR")
        normal.element.rPr.append(lang)
        pf = normal.paragraph_format
        pf.space_before, pf.space_after, pf.line_spacing = Pt(0), Pt(6), 1.12
        pf.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        for nom, taille, avant, apres in (("Heading 1", 17, 0, 10), ("Heading 2", 13, 14, 6), ("Heading 3", 11.5, 10, 4)):
            h = st[nom]
            h.font.name, h.font.size, h.font.bold = POLICE, Pt(taille), True
            h.font.italic = False
            h.font.color.rgb = NOIR
            rpr = h.element.get_or_add_rPr()
            rf = rpr.find(qn("w:rFonts"))
            if rf is None:
                rf = OxmlElement("w:rFonts")
                rpr.append(rf)
            for a in ("w:ascii", "w:hAnsi", "w:eastAsia", "w:cs"):
                rf.set(qn(a), POLICE)
            for a in ("w:asciiTheme", "w:hAnsiTheme", "w:eastAsiaTheme", "w:cstheme"):
                if rf.get(qn(a)) is not None:
                    del rf.attrib[qn(a)]
            h.paragraph_format.space_before, h.paragraph_format.space_after = Pt(avant), Pt(apres)
            h.paragraph_format.keep_with_next = True
            h.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.LEFT
        for nom, retrait in (("List Bullet", 0.6), ("List Bullet 2", 1.2)):
            lb = st[nom]
            lb.font.name, lb.font.size = POLICE, Pt(11.5)
            lb.paragraph_format.space_after = Pt(3)
            lb.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.LEFT
        leg = st.add_style("Légende du document", WD_STYLE_TYPE.PARAGRAPH)
        leg.base_style = normal
        leg.font.size, leg.font.italic = Pt(9.5), True
        leg.font.color.rgb = GRIS_TEXTE
        leg.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
        leg.paragraph_format.space_before, leg.paragraph_format.space_after = Pt(2), Pt(12)
        for k, (retrait, gras) in enumerate(((0, True), (0.6, False)), 1):
            ts = st.add_style("toc %d" % k, WD_STYLE_TYPE.PARAGRAPH)
            ts.base_style = normal
            ts.font.bold = gras
            ts.font.size = Pt(11.5 if gras else 11)
            ts.paragraph_format.left_indent = Cm(retrait)
            ts.paragraph_format.space_before = Pt(6 if gras else 0)
            ts.paragraph_format.space_after = Pt(2)
            ts.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.LEFT
            ts.paragraph_format.tab_stops.add_tab_stop(Cm(LARGEUR), WD_TAB_ALIGNMENT.RIGHT, WD_TAB_LEADER.DOTS)

    # ------------------------------------------------------------ texte
    def _lien(self, par, texte, url, taille=None, gras=False):
        """Un lien cliquable, en bleu souligné (style des liens de Word)."""
        r_id = par.part.relate_to(url, RT.HYPERLINK, is_external=True)
        h = OxmlElement("w:hyperlink")
        h.set(qn("r:id"), r_id)
        h.set(qn("w:history"), "1")
        r = OxmlElement("w:r")
        rpr = OxmlElement("w:rPr")
        c = OxmlElement("w:color")
        c.set(qn("w:val"), "0563C1")
        u = OxmlElement("w:u")
        u.set(qn("w:val"), "single")
        if gras:
            rpr.append(OxmlElement("w:b"))
        rpr.append(c)
        rpr.append(u)
        if taille:
            sz = OxmlElement("w:sz")
            sz.set(qn("w:val"), str(int(taille * 2)))
            rpr.append(sz)
        r.append(rpr)
        t = OxmlElement("w:t")
        t.set(qn("xml:space"), "preserve")
        t.text = texte
        r.append(t)
        h.append(r)
        par._p.append(h)

    def _runs(self, par, texte, taille=None, couleur=None, gras_tout=False, italique=False):
        """**gras**, *italique* et [lien](adresse) dans le texte."""
        for morceau in re.split(r"(\[[^\]]+\]\([^)\s]+\)|\*\*[^*]+\*\*|\*[^*]+\*)", texte):
            if not morceau:
                continue
            m = re.fullmatch(r"\[([^\]]+)\]\(([^)\s]+)\)", morceau)
            if m:
                self._lien(par, m.group(1), m.group(2), taille, gras_tout)
                continue
            if morceau.startswith("**"):
                r = par.add_run(morceau[2:-2])
                r.bold = True
            elif morceau.startswith("*"):
                r = par.add_run(morceau[1:-1])
                r.italic = True
            else:
                r = par.add_run(morceau)
                r.bold = gras_tout or None
            if italique:
                r.italic = True
            if taille:
                r.font.size = Pt(taille)
            if couleur:
                r.font.color.rgb = couleur
        return par

    def p(self, texte, align=None, apres=None, avant=None, taille=None, couleur=None, gras=False, italique=False,
          garder=False):
        par = self.doc.add_paragraph()
        self._runs(par, texte, taille, couleur, gras, italique)
        if align == "centre":
            par.alignment = WD_ALIGN_PARAGRAPH.CENTER
        elif align == "gauche":
            par.alignment = WD_ALIGN_PARAGRAPH.LEFT
        if apres is not None:
            par.paragraph_format.space_after = Pt(apres)
        if avant is not None:
            par.paragraph_format.space_before = Pt(avant)
        if garder:
            par.paragraph_format.keep_with_next = True
        return par

    def puces(self, items, niveau=1):
        for it in items:
            par = self.doc.add_paragraph(style="List Bullet" if niveau == 1 else "List Bullet 2")
            self._runs(par, it)

    def etapes(self, items):
        """Liste numérotée à la main (1., 2., …), retrait suspendu."""
        for k, it in enumerate(items, 1):
            par = self.doc.add_paragraph()
            par.paragraph_format.left_indent = Cm(0.7)
            par.paragraph_format.first_line_indent = Cm(-0.7)
            par.paragraph_format.space_after = Pt(4)
            par.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.LEFT
            par.paragraph_format.tab_stops.add_tab_stop(Cm(0.7))
            r = par.add_run("%d.\t" % k)
            r.bold = True
            self._runs(par, it)

    def titre(self, texte, niveau=1, saut=True):
        h = self.doc.add_heading(texte, level=niveau)
        if niveau == 1 and saut:
            # saut de page porté par le titre : jamais de page blanche quand la page précédente est pleine
            h.paragraph_format.page_break_before = True
        if niveau <= 2:
            self.titres.append((niveau, texte))
        return h

    def saut_page(self):
        self.doc.add_paragraph().add_run().add_break(WD_BREAK.PAGE)
        # le paragraphe vide qui porte le saut ne doit rien ajouter
        par = self.doc.paragraphs[-1]
        par.paragraph_format.space_after = Pt(0)

    # ------------------------------------------------------------ tableaux et encadrés
    def tableau(self, entetes, lignes, cms, premiere_col_grise=True, taille=9.5, legende=None, gras_col1=True,
                align_droite=()):
        t = self.doc.add_table(rows=1 + len(lignes), cols=len(entetes))
        t.alignment = WD_TABLE_ALIGNMENT.CENTER
        bordures_tableau(t, 4, "000000")
        largeurs(t, cms)
        for k, h in enumerate(entetes):
            c = t.rows[0].cells[k]
            ombrer(c, "000000")
            marges_cellule(c)
            par = c.paragraphs[0]
            par.alignment = WD_ALIGN_PARAGRAPH.LEFT
            par.paragraph_format.space_after = Pt(0)
            r = par.add_run(h)
            r.bold, r.font.size, r.font.color.rgb = True, Pt(taille), RGBColor(255, 255, 255)
        ligne_insecable(t.rows[0], entete=True)
        for i, ligne in enumerate(lignes, 1):
            ligne_insecable(t.rows[i])
            for k, v in enumerate(ligne):
                c = t.rows[i].cells[k]
                marges_cellule(c)
                c.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.TOP
                if k == 0 and premiere_col_grise:
                    ombrer(c, "F2F2F2")
                textes = v if isinstance(v, list) else [v]
                for j, tx in enumerate(textes):
                    par = c.paragraphs[0] if j == 0 else c.add_paragraph()
                    par.alignment = WD_ALIGN_PARAGRAPH.RIGHT if k in align_droite else WD_ALIGN_PARAGRAPH.LEFT
                    par.paragraph_format.space_after = Pt(2 if j < len(textes) - 1 else 0)
                    par.paragraph_format.line_spacing = 1.05
                    self._runs(par, str(tx), taille, gras_tout=(k == 0 and gras_col1))
        # un petit tableau ne se coupe pas ; un grand garde au moins sa dernière ligne avec sa légende
        lignes_liees = t.rows[:-1] if len(lignes) <= 6 else []
        for ligne in list(lignes_liees) + ([t.rows[-1]] if legende else []):
            for c in ligne.cells:
                for par in c.paragraphs:
                    par.paragraph_format.keep_with_next = True
        if legende:
            self.legende("Tableau", legende)
        else:
            self.doc.add_paragraph().paragraph_format.space_after = Pt(2)
        return t

    def encadre(self, titre, paragraphes, puces=None, fond="F2F2F2"):
        t = self.doc.add_table(rows=1, cols=1)
        t.alignment = WD_TABLE_ALIGNMENT.CENTER
        largeurs(t, [LARGEUR])
        c = t.rows[0].cells[0]
        ombrer(c, fond)
        bordures_cellule(c, left=(18, "000000"))
        marges_cellule(c, 140, 140, 240, 200)
        premier = True
        if titre:
            par = c.paragraphs[0]
            r = par.add_run(titre)
            r.bold, r.font.size = True, Pt(12)
            par.paragraph_format.space_after = Pt(4)
            par.alignment = WD_ALIGN_PARAGRAPH.LEFT
            premier = False
        for tx in paragraphes:
            par = c.paragraphs[0] if premier else c.add_paragraph()
            premier = False
            par.paragraph_format.space_after = Pt(4)
            par.alignment = WD_ALIGN_PARAGRAPH.LEFT
            self._runs(par, tx)
        for tx in puces or []:
            par = c.add_paragraph(style="List Bullet")
            par.paragraph_format.space_after = Pt(2)
            self._runs(par, tx)
        ligne_insecable(t.rows[0])
        self.doc.add_paragraph().paragraph_format.space_after = Pt(4)

    def formule(self, texte, note=None):
        """Une formule mise en valeur : centrée, en gras, dans un cadre fin."""
        self.doc.paragraphs[-1].paragraph_format.keep_with_next = True   # reste avec la phrase qui l'introduit
        t = self.doc.add_table(rows=1, cols=1)
        t.alignment = WD_TABLE_ALIGNMENT.CENTER
        largeurs(t, [LARGEUR - 2])
        c = t.rows[0].cells[0]
        bordures_cellule(c, top=(4, "000000"), bottom=(4, "000000"), left=(4, "000000"), right=(4, "000000"))
        marges_cellule(c, 110, 110, 160, 160)
        par = c.paragraphs[0]
        par.alignment = WD_ALIGN_PARAGRAPH.CENTER
        par.paragraph_format.space_after = Pt(0)
        self._runs(par, texte, 12, gras_tout=True)
        if note:
            par2 = c.add_paragraph()
            par2.alignment = WD_ALIGN_PARAGRAPH.CENTER
            par2.paragraph_format.space_before = Pt(3)
            par2.paragraph_format.space_after = Pt(0)
            self._runs(par2, note, 9.5, GRIS_TEXTE, italique=True)
        ligne_insecable(t.rows[0])
        self.doc.add_paragraph().paragraph_format.space_after = Pt(2)

    def image(self, chemin, largeur_cm, type_, legende):
        par = self.doc.add_paragraph()
        par.alignment = WD_ALIGN_PARAGRAPH.CENTER
        par.paragraph_format.keep_with_next = True
        par.paragraph_format.space_after = Pt(0)
        par.add_run().add_picture(str(chemin), width=Cm(largeur_cm))
        self.legende(type_, legende)

    def legende(self, type_, texte):
        if type_ == "Schéma":
            self.n_schema += 1
            n = self.n_schema
        elif type_ == "Graphique":
            self.n_graph += 1
            n = self.n_graph
        else:
            self.n_tableau += 1
            n = self.n_tableau
        return self.doc.add_paragraph("%s %d : %s" % (type_, n, texte), style="Légende du document")

    # ------------------------------------------------------------ sommaire
    def sommaire(self, pages=None):
        """Sommaire sous forme de champ TOC Word, prérempli (pages calculées au rendu) : « Mettre à jour la
        table » dans Word le recalcule."""
        # pas un style de titre : le sommaire ne doit pas se lister lui-même
        self.p("Sommaire", taille=17, gras=True, apres=12, align="gauche")
        self._sommaire_ancre = len(self.doc.paragraphs)

    def remplir_sommaire(self, pages):
        """À appeler une fois tout le texte écrit : insère les entrées après le titre « Sommaire »."""
        corps = self.doc.element.body
        ancre = self.doc.paragraphs[self._sommaire_ancre - 1]._p
        entrees = []
        for k, (niveau, texte) in enumerate(self.titres):
            par = self.doc.add_paragraph(style="toc %d" % niveau)
            par.add_run(texte)
            par.add_run("\t" + str(pages.get(texte, "")))
            entrees.append(par._p)
        # champ TOC : début dans la première entrée, fin dans la dernière
        def fld(typ):
            r = OxmlElement("w:r")
            f = OxmlElement("w:fldChar")
            f.set(qn("w:fldCharType"), typ)
            r.append(f)
            return r
        instr = OxmlElement("w:r")
        it = OxmlElement("w:instrText")
        it.set(qn("xml:space"), "preserve")
        it.text = ' TOC \\o "1-2" \\z \\u '
        instr.append(it)
        premier = entrees[0]
        ppr = premier.find(qn("w:pPr"))
        pos = list(premier).index(ppr) + 1 if ppr is not None else 0
        premier.insert(pos, fld("separate"))
        premier.insert(pos, instr)
        premier.insert(pos, fld("begin"))
        entrees[-1].append(fld("end"))
        for e in reversed(entrees):
            corps.remove(e)
            ancre.addnext(e)

    # ------------------------------------------------------------ en-tête et pied de page
    def entete_pied(self, texte_entete):
        s = self.doc.sections[0]
        s.different_first_page_header_footer = True
        h = s.header.paragraphs[0]
        h.alignment = WD_ALIGN_PARAGRAPH.LEFT
        r = h.add_run(texte_entete)
        r.font.size, r.font.color.rgb, r.italic = Pt(9), GRIS_TEXTE, True
        filet_bas(h, 4, "BFBFBF")
        f = s.footer.paragraphs[0]
        f.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        run = champ(f, "PAGE")
        run.font.size, run.font.color.rgb = Pt(9), GRIS_TEXTE

    def enregistrer(self, chemin):
        self.doc.core_properties.title = "Deux nouveaux modèles de valorisation immobilière"
        self.doc.core_properties.author = "Benjamin Danielou"
        self.doc.core_properties.language = "fr-FR"
        self.doc.save(chemin)
