"""
Génère les deux documents utilisateur de l'application SMF au format des modes
opératoires de CGF Gestion (gabarit docs/modele_cgf.docx, tiré du « Mode opératoire
de passation des contrats dans GESSICAV ») :

    docs/Manuel_de_procedure_SMF_BRVM.docx  et sa version PDF
    docs/Mode_operatoire_SMF_BRVM.docx      et sa version PDF

L'application propose les versions PDF au téléchargement ; les fichiers Word restent les
sources modifiables.

Usage (hors application, après une évolution de l'interface ou de la méthode) :
    python docs/capture_ecrans.py        # captures annotables (application lancée en local)
    python docs/generer_guides.py        # documents Word (LibreOffice requis pour la pagination
                                         # de la table des matières)

La table des matières est un vrai champ Word : son contenu est pré-rempli avec les numéros
de page calculés par une première conversion LibreOffice ; Word peut la mettre à jour
(clic droit > Mettre à jour les champs).
"""
from __future__ import annotations

import copy
import io
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor
from PIL import Image as PImage, ImageDraw, ImageFont

ICI = os.path.dirname(os.path.abspath(__file__))
GABARIT = os.path.join(ICI, "modele_cgf.docx")
CAPTURES = os.path.join(ICI, "captures")

BLEU_TITRE = RGBColor(0x2F, 0x54, 0x96)   # Titre 1 du modèle
TEXTE = RGBColor(0x1A, 0x1A, 0x1A)
BANDEAU = "8EAADB"                         # fond des titres GLOSSAIRE / PRÉSENTATION
ROUGE = (192, 0, 0)                        # cercles rouges des captures du modèle
CORPS = Pt(10)                             # corps du modèle : 10 pt


# ═════════════════════════════════════════════════════════════════════
# Briques de mise en forme (reprennent les réglages du modèle)
# ═════════════════════════════════════════════════════════════════════
class Doc:
    def __init__(self):
        self.d = Document(GABARIT)
        self.titres = []            # (niveau, texte, signet)
        self.n_signet = 0
        self.n_section = 0
        self.n_sous = 0
        self.pages = {}             # signet -> page (2e passe)

    # -- texte ----------------------------------------------------------
    @staticmethod
    def _runs(p, texte, taille=CORPS, italique=False, gras=False):
        """Texte avec **gras** et __souligné__ en ligne."""
        for morceau in re.split(r"(\*\*.+?\*\*|__.+?__)", texte):
            if not morceau:
                continue
            r = p.add_run(morceau.strip("*_") if morceau[:2] in ("**", "__") else morceau)
            r.font.size = taille
            r.italic = italique
            r.bold = gras or morceau.startswith("**")
            if morceau.startswith("__"):
                r.bold = True
                r.underline = True
        return p

    def para(self, texte, gras=False, italique=False, align=None, apres=6):
        p = self.d.add_paragraph()
        self._runs(p, texte, gras=gras, italique=italique)
        p.paragraph_format.space_after = Pt(apres)
        if align:
            p.alignment = align
        return p

    def puces(self, items):
        for t in items:
            p = self.d.add_paragraph(style="List Paragraph")
            self._num(p, 900)
            self._runs(p, t)
            p.paragraph_format.space_after = Pt(2)

    def liste_num(self, items):
        for t in items:
            p = self.d.add_paragraph(style="List Paragraph")
            self._num(p, 901)
            self._runs(p, t)
            p.paragraph_format.space_after = Pt(3)

    @staticmethod
    def _num(p, num_id):
        pPr = p._p.get_or_add_pPr()
        numPr = OxmlElement("w:numPr")
        il = OxmlElement("w:ilvl"); il.set(qn("w:val"), "0")
        ni = OxmlElement("w:numId"); ni.set(qn("w:val"), str(num_id))
        numPr.append(il); numPr.append(ni)
        pPr.append(numPr)

    def nb(self, lignes):
        p = self.d.add_paragraph()
        self._runs(p, "NB : ", gras=True)
        p.paragraph_format.space_after = Pt(2)
        p.paragraph_format.keep_with_next = True
        for t in lignes:
            self.para(t, apres=4)

    def saut(self):
        self.d.add_paragraph().add_run().add_break(WD_BREAK.PAGE)

    # -- titres ---------------------------------------------------------
    def _signet(self, p, texte, niveau):
        self.n_signet += 1
        nom = f"_Toc{90000000 + self.n_signet}"
        b = OxmlElement("w:bookmarkStart"); b.set(qn("w:id"), str(self.n_signet)); b.set(qn("w:name"), nom)
        e = OxmlElement("w:bookmarkEnd"); e.set(qn("w:id"), str(self.n_signet))
        p._p.insert(1 if p._p.pPr is not None else 0, b)
        p._p.append(e)
        self.titres.append((niveau, texte, nom))

    def bandeau(self, texte):
        """Titre en bandeau bleu (GLOSSAIRE, PRÉSENTATION DÉTAILLÉE)."""
        p = self.d.add_paragraph(style="Heading 1")
        shd = OxmlElement("w:shd")
        shd.set(qn("w:val"), "clear"); shd.set(qn("w:color"), "auto"); shd.set(qn("w:fill"), BANDEAU)
        p._p.get_or_add_pPr().append(shd)
        r = p.add_run(texte)
        r.bold = True; r.font.size = Pt(18); r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
        r.font.name = "Calibri"
        p.paragraph_format.space_after = Pt(8)
        self._signet(p, texte, 1)

    def section(self, texte):
        """« 1. TITRE » : Titre 1 du modèle (bleu, capitales)."""
        self.n_section += 1
        self.n_sous = 0
        t = f"{self.n_section}. {texte.upper()}"
        p = self.d.add_paragraph(style="Heading 1")
        p.add_run(t)
        p.paragraph_format.space_after = Pt(4)
        self._signet(p, t, 1)

    def sous(self, texte):
        """« a) Texte » en italique, niveau 2 de la table des matières."""
        lettre = "abcdefghijklmnopqrstuvwxyz"[self.n_sous]
        self.n_sous += 1
        t = f"{lettre}) {texte}"
        p = self.d.add_paragraph(style="Heading 2")
        r = p.add_run(t)
        r.italic = True; r.font.size = Pt(10.5); r.font.color.rgb = TEXTE; r.font.name = "Calibri"
        p.paragraph_format.left_indent = Cm(0.6)
        p.paragraph_format.space_before = Pt(8)
        p.paragraph_format.space_after = Pt(3)
        self._signet(p, t, 2)

    # -- page de garde, sommaire, fin -------------------------------------
    def garde(self, sous_titre):
        for _ in range(11):
            self.d.add_paragraph()
        p = self.d.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = p.add_run("GESTION DE PORTEFEUILLE"); r.bold = True; r.underline = True; r.font.size = Pt(36)
        p = self.d.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = p.add_run(sous_titre); r.bold = True; r.font.size = Pt(18)
        self.saut()

    def sommaire(self):
        p = self.d.add_paragraph(style="TOC Heading")
        p.add_run("Table des matières")
        self._ancre_toc = p
        self.saut()

    def _remplir_toc(self):
        """Champ TOC Word dont le résultat est pré-rempli."""
        ancre = self._ancre_toc._p
        corps = ancre.getparent()
        pos = list(corps).index(ancre) + 1
        entrees = []
        for niveau, texte, nom in self.titres:
            p = OxmlElement("w:p")
            pPr = OxmlElement("w:pPr")
            ps = OxmlElement("w:pStyle"); ps.set(qn("w:val"), "TM1" if niveau == 1 else "TM2")
            tabs = OxmlElement("w:tabs"); tab = OxmlElement("w:tab")
            tab.set(qn("w:val"), "right"); tab.set(qn("w:leader"), "dot"); tab.set(qn("w:pos"), "9062")
            tabs.append(tab); pPr.append(ps); pPr.append(tabs)
            p.append(pPr)
            h = OxmlElement("w:hyperlink"); h.set(qn("w:anchor"), nom); h.set(qn("w:history"), "1")
            for t, special in ((texte, None), (None, "tab"), (str(self.pages.get(nom, "")), None)):
                r = OxmlElement("w:r"); rPr = OxmlElement("w:rPr")
                if niveau == 1 or special is None:
                    pass
                if niveau == 1 and t is not None and t == texte:
                    rPr.append(OxmlElement("w:b"))
                if niveau == 2 and t == texte:
                    rPr.append(OxmlElement("w:i"))
                sz = OxmlElement("w:sz"); sz.set(qn("w:val"), "20"); rPr.append(sz)
                r.append(rPr)
                if special == "tab":
                    r.append(OxmlElement("w:tab"))
                else:
                    te = OxmlElement("w:t"); te.text = t
                    te.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
                    r.append(te)
                h.append(r)
            p.append(h)
            entrees.append(p)

        def fld(typ):
            r = OxmlElement("w:r"); f = OxmlElement("w:fldChar"); f.set(qn("w:fldCharType"), typ)
            r.append(f); return r
        instr = OxmlElement("w:r"); it = OxmlElement("w:instrText")
        it.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
        it.text = ' TOC \\o "1-2" \\h \\z \\u '
        instr.append(it)
        premier, dernier = entrees[0], entrees[-1]
        idx = list(premier).index(premier.find(qn("w:hyperlink")))
        for k, el in enumerate((fld("begin"), instr, fld("separate"))):
            premier.insert(idx + k, el)
        dernier.append(fld("end"))
        for k, el in enumerate(entrees):
            corps.insert(pos + k, el)

    def fin(self):
        p = self.d.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.space_before = Pt(18)
        r = p.add_run("FIN"); r.bold = True; r.italic = True; r.font.color.rgb = BLEU_TITRE

    # -- tableaux et images -------------------------------------------------
    def tableau(self, entetes, lignes, largeurs_cm, taille=9):
        t = self.d.add_table(rows=1, cols=len(entetes))
        t.alignment = WD_TABLE_ALIGNMENT.CENTER
        t.style = self.d.styles["Normal Table"] if "Normal Table" in [s.name for s in self.d.styles] else None
        tblPr = t._tbl.tblPr
        bords = OxmlElement("w:tblBorders")
        for cote in ("top", "left", "bottom", "right", "insideH", "insideV"):
            b = OxmlElement(f"w:{cote}"); b.set(qn("w:val"), "single"); b.set(qn("w:sz"), "4")
            b.set(qn("w:color"), "A6B8D9"); bords.append(b)
        tblPr.append(bords)
        for i, e in enumerate(entetes):
            c = t.rows[0].cells[i]
            self._cell(c, e, taille, gras=True, couleur=RGBColor(0xFF, 0xFF, 0xFF), fond=BANDEAU)
        for k, l in enumerate(lignes):
            cells = t.add_row().cells
            for i, v in enumerate(l):
                self._cell(cells[i], str(v), taille, fond="EEF3FA" if k % 2 else None)
        t.autofit = False
        grille = t._tbl.tblGrid
        for i, gc in enumerate(grille.findall(qn("w:gridCol"))):
            gc.set(qn("w:w"), str(int(largeurs_cm[i] * 567)))
        for row in t.rows:
            for i, w in enumerate(largeurs_cm):
                row.cells[i].width = Cm(w)
        # répéter l'en-tête
        trPr = t.rows[0]._tr.get_or_add_trPr()
        h = OxmlElement("w:tblHeader"); h.set(qn("w:val"), "true"); trPr.append(h)
        self.d.add_paragraph().paragraph_format.space_after = Pt(2)
        return t

    def _cell(self, c, texte, taille, gras=False, couleur=None, fond=None):
        p = c.paragraphs[0]
        self._runs(p, texte, taille=Pt(taille), gras=gras)
        if couleur:
            for r in p.runs:
                r.font.color.rgb = couleur
        p.paragraph_format.space_after = Pt(1)
        if fond:
            tcPr = c._tc.get_or_add_tcPr()
            s = OxmlElement("w:shd"); s.set(qn("w:val"), "clear"); s.set(qn("w:color"), "auto")
            s.set(qn("w:fill"), fond); tcPr.append(s)

    def image(self, data, largeur_cm, hauteur_px_sur_largeur):
        p = self.d.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        h = largeur_cm * hauteur_px_sur_largeur
        if h > 19.5:                                   # tient sur une page
            largeur_cm = 19.5 / hauteur_px_sur_largeur
        p.add_run().add_picture(io.BytesIO(data), width=Cm(largeur_cm))
        p.paragraph_format.space_after = Pt(6)

    # -- enregistrement -------------------------------------------------
    def enregistrer(self, chemin):
        self._remplir_toc()
        self.d.core_properties.author = "CGF Gestion"
        self.d.core_properties.title = ("Manuel de procédure - Stratégie multifactorielle BRVM"
                                        if "Manuel" in chemin else
                                        "Mode opératoire - Stratégie multifactorielle BRVM")
        self.d.save(chemin)


def construire(fabrique, chemin):
    """Deux passes : la 1re mesure les pages des titres via LibreOffice."""
    d1 = fabrique()
    d1.enregistrer(chemin)
    pages = pages_des_titres(chemin, d1.titres)
    d2 = fabrique()
    d2.pages = pages
    d2.enregistrer(chemin)
    return chemin


def pages_des_titres(chemin, titres):
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    if not soffice:
        return {}
    tmp = tempfile.mkdtemp()
    subprocess.run([soffice, "--headless", "--convert-to", "pdf", "--outdir", tmp, chemin],
                   capture_output=True, timeout=300)
    pdf = os.path.join(tmp, os.path.splitext(os.path.basename(chemin))[0] + ".pdf")
    if not os.path.exists(pdf):
        return {}
    txt = subprocess.run(["pdftotext", "-layout", pdf, "-"], capture_output=True, text=True).stdout
    pages = txt.split("\f")
    res, depart = {}, 2          # on cherche après la table des matières
    norm = lambda s: re.sub(r"\s+", " ", s).strip()
    for niveau, texte, nom in titres:
        cle = norm(texte)[:45]
        for k in range(depart, len(pages)):
            if cle in norm(pages[k]):
                res[nom] = k + 1
                depart = k
                break
    return res


# ═════════════════════════════════════════════════════════════════════
# Captures annotées (cercles rouges numérotés, comme le modèle)
# ═════════════════════════════════════════════════════════════════════
REPERES = {}


def capture(nom, montrer, marge=60):
    """Renvoie (png bytes, ratio h/l) : zone utile de la capture, repères entourés en rouge."""
    if not REPERES:
        REPERES.update(json.load(open(os.path.join(CAPTURES, "reperes.json"), encoding="utf-8")))
    im = PImage.open(os.path.join(CAPTURES, nom + ".png")).convert("RGB")
    W, H = im.size
    dr = ImageDraw.Draw(im)
    try:
        fnt = ImageFont.truetype("/usr/share/fonts/truetype/crosextra/Carlito-Bold.ttf", 26)
    except Exception:
        fnt = ImageFont.load_default()
    boites = []
    for k, idx in enumerate(montrer, 1):
        rep = REPERES.get(nom, [])
        if idx - 1 >= len(rep) or not rep[idx - 1]:
            continue
        x, y, w, h = rep[idx - 1]
        boites.append((x, y, w, h))
        dr.rounded_rectangle([x - 6, y - 5, x + w + 6, y + h + 5], radius=10, outline=ROUGE, width=4)
        r = 16
        cx, cy = max(r + 2, x - 6), max(r + 2, y - 5)
        dr.ellipse([cx - r, cy - r, cx + r, cy + r], fill=ROUGE, outline=(255, 255, 255), width=3)
        dr.text((cx, cy), str(k), fill=(255, 255, 255), font=fnt, anchor="mm")
    if boites:
        y0 = max(0, min(b[1] for b in boites) - 70)
        y1 = min(H, max(b[1] + b[3] for b in boites) + marge)
        x1 = min(W, max(max(b[0] + b[2] for b in boites) + 60, int(W * 0.55)))
        if x1 > W * 0.8:
            x1 = W
        im = im.crop((0, y0, x1, y1))
    out = io.BytesIO()
    im.save(out, format="PNG", optimize=True)
    return out.getvalue(), im.size[1] / im.size[0]


def ecran(doc, nom, montrer, marge=60, largeur=16.0):
    data, ratio = capture(nom, montrer, marge)
    if ratio > 2.2:                     # barre latérale : capture étroite
        largeur = 6.5
    doc.image(data, largeur, ratio)


# ═════════════════════════════════════════════════════════════════════
# MODE OPÉRATOIRE
# ═════════════════════════════════════════════════════════════════════
def mode_operatoire():
    D = Doc()
    D.garde("MODE OPÉRATOIRE DE MISE EN PLACE DE LA STRATÉGIE MULTIFACTORIELLE DANS L'APPLICATION SMF")
    D.sommaire()

    D.bandeau("GLOSSAIRE")
    D.liste_num([
        "__Application SMF :__ application web (Streamlit) de la stratégie multifactorielle "
        "« Smart Beta » sur les actions de la BRVM ;",
        "__Base de données - SMF :__ classeur Excel des cours, volumes, fondamentaux, dividendes et "
        "nombres de titres de l'univers BRVM ;",
        "__Facteur :__ caractéristique servant à classer les titres (Value, Momentum, Volatilité, "
        "Dividende, Liquidité), exprimée par un score compris entre 0 et 1 ;",
        "__Indice MF :__ indice multifactoriel, somme des scores factoriels pondérés par les "
        "coefficients β ;",
        "__Pipeline :__ suite de filtres (liquidité, score MF, corrélation) qui réduit l'univers "
        "avant la pondération du portefeuille cible ;",
        "__Portefeuille cible :__ titres retenus et leurs poids α, calculés par rang de score MF ;",
        "__Titre compatible Charia :__ titre qui satisfait au moins 3 des 4 standards islamiques "
        "(FTSE, DJIM, S&P, Malaysia) après les exclusions sectorielles ;",
        "__Valeur fondamentale :__ valeur d'un titre calculée par le moteur commun de valorisation "
        "(PER, P/B, dividendes, DCF ou P/B justifié).",
    ])

    D.bandeau("PRÉSENTATION DÉTAILLÉE")
    D.para("Le présent document décrit les étapes de mise en place de la stratégie multifactorielle "
           "dans l'application SMF, du chargement des données à l'édition des livrables. La méthode "
           "appliquée à chaque étape est décrite dans le manuel de procédure.")
    D.para("Trois fichiers sont nécessaires :")
    D.puces(["La **Base de données - SMF** (.xlsx), à jour de la dernière séance ;",
             "Le classeur des **états financiers** des sociétés cotées (.xlsx, une feuille par titre) ;",
             "Le **modèle de screening Charia** (.xlsx, feuille « TEST SCREENING UMOA »)."])
    D.para("La mise en place se déroule en sept étapes :")
    D.puces(["Chargement de la base de données ;", "Calcul des cinq facteurs ;",
             "Calcul de l'indice multifactoriel ;", "Construction du portefeuille cible ;",
             "Valorisation des titres ;", "Contrôle de l'allocation ;", "Édition des livrables."])
    D.nb(["Les données chargées lors de la dernière session sont rechargées automatiquement à "
          "l'ouverture de l'application. Un nouveau chargement n'est nécessaire que pour intégrer des "
          "fichiers mis à jour.",
          "Les captures du présent document ont été réalisées sur la base arrêtée au 30/10/2026 ; les "
          "valeurs affichées illustrent l'utilisation et ne constituent pas une recommandation."])
    D.saut()

    # 1
    D.section("Chargement de la base de données SMF")
    D.sous("Mettre à jour le fichier Base de données - SMF")
    D.para("Compléter les feuilles Cours et Volume moyen jusqu'à la dernière séance. Pour un nouveau "
           "titre, ajouter sa colonne dans les six feuilles (Cours, Volume moyen, Tableau de bord, "
           "Historique_dividende, Moyenne_cours, Nb_titres).")
    D.sous("Charger le fichier dans l'application")
    D.puces(["Dans la barre latérale, cliquer sur « Upload » ou déposer le fichier dans la zone (1)."])
    ecran(D, "s01_sidebar_vide", [1], 160)
    D.puces(["Vérifier le message de confirmation du nombre de titres chargés (2) ;",
             "Choisir l'année des fondamentaux utilisée par Value et Dividende (3) ;",
             "Vérifier la date de référence, par défaut la dernière séance (4) ;",
             "Régler les poids β des cinq facteurs avec les curseurs (5) ;",
             "Vérifier que la somme des β affiche 1,00 (6) ; le bouton « Égaliser » remet chaque "
             "facteur à 20% (7)."])
    ecran(D, "s02_sidebar_parametres", [1, 2, 3, 4, 5, 6, 7])
    D.nb(["Si la barre latérale affiche « Sauvegarde GitHub incomplète », recharger une fois la "
          "Base de données - SMF.",
          "La liste « Données fondamentaux disponibles » doit contenir le dernier exercice publié."])
    D.saut()

    # 2
    D.section("Calcul des cinq facteurs")
    D.sous("Facteur Value")
    D.puces(["Cliquer sur l'onglet **Value** (1) ;",
             "Renseigner la plage de calcul du cours moyen (2), par défaut l'année des fondamentaux ;",
             "Renseigner les poids des cinq métriques B/P, E/P, FCF/P, CA/P, EBIT/P (3) ;",
             "Vérifier que la somme des poids vaut 1,00 (4) ;",
             "Cliquer sur « Calculer le Facteur Value » (5)."])
    ecran(D, "s10_value_param", [1, 2, 3, 4, 5], 40)
    D.para("Après calcul, vérifier le nombre de titres scorés et la période retenue (1), puis "
           "consulter les indicateurs (2), le classement (3) et le tableau détaillé (4). Le bouton "
           "d'export (5) produit le fichier Excel du facteur.")
    ecran(D, "s11_value_res", [1, 2, 3, 4, 5], 40)
    D.nb(["Un titre sans cours sur la plage choisie (nouvel admis à la cote) n'est pas scoré : "
          "étendre la plage jusqu'aux séances où il est coté."])
    D.sous("Facteur Momentum")
    D.puces(["Cliquer sur l'onglet **Momentum** ;",
             "Renseigner la plage de dates globale (1), par défaut les 12 derniers mois, et vérifier le "
             "nombre de séances (2) ;",
             "Renseigner les poids par horizon (3) ;",
             "Cliquer sur « Calculer le Momentum » (4)."])
    ecran(D, "s12_momentum_param", [1, 2, 3, 4], 40)
    D.sous("Facteur Volatilité")
    D.puces(["Cliquer sur l'onglet **Volatilité** ;",
             "Régler la fenêtre de calcul en séances (1), 252 pour un an ;",
             "Cliquer sur « Calculer la Volatilité » (2) et vérifier le nombre de titres scorés (3)."])
    ecran(D, "s14_volatilite", [1, 2, 3], 420)
    D.nb(["Si l'indicateur « σ min » affiche 0,0000%, un titre n'a pas varié sur la fenêtre et les "
          "scores des autres titres sont nuls : le signaler avant de poursuivre."])
    D.sous("Facteur Dividende")
    D.puces(["Cliquer sur l'onglet **Dividende** ;",
             "Choisir l'exercice du dividende (1) et la plage du cours moyen (2) ;",
             "Cliquer sur « Calculer le Dividende » (3)."])
    ecran(D, "s15_dividende", [1, 2, 3], 420)
    D.sous("Facteur Liquidité")
    D.puces(["Cliquer sur l'onglet **Liquidité** ;",
             "Renseigner la plage de dates du volume moyen (1), par défaut tout l'historique ;",
             "Cliquer sur « Calculer la Liquidité » (2)."])
    ecran(D, "s16_liquidite", [1, 2], 420)
    D.saut()

    # 3
    D.section("Calcul de l'indice multifactoriel")
    D.sous("Calcul avec les β de la barre latérale")
    D.puces(["Cliquer sur l'onglet **Indice MF** et vérifier que les cinq facteurs sont calculés (1) ;",
             "Laisser le mode de calibration sur « Manuel » (2) ;",
             "Laisser désactivée l'option de renormalisation (3), sauf décision contraire ;",
             "Cliquer sur « Calculer l'Indice MF » (4) ;",
             "Ouvrir l'encadré « Diagnostic » (5) et relever le motif de chaque titre non ou "
             "partiellement couvert."])
    ecran(D, "s20_mf", [1, 2, 3, 4, 5], 80)
    D.sous("Calibration automatique des β (facultatif)")
    D.puces(["Sélectionner « Automatique » puis la méthode : OLS, Walk-forward ou ML (1) ;",
             "Renseigner la fenêtre des scores factoriels (2) et la fenêtre des rendements cibles (3), "
             "postérieure à la première ;",
             "Laisser activé le report automatique des β dans la barre latérale (4) ;",
             "Cliquer sur le bouton de lancement (5), vérifier Σβ puis recalculer l'indice MF."])
    ecran(D, "s21_mf_auto", [1, 2, 3, 4, 5], 60)
    D.nb(["Les β proposés par les méthodes automatiques doivent être validés par le gérant avant "
          "d'être appliqués."])
    D.saut()

    # 4
    D.section("Construction du portefeuille cible")
    D.sous("Charger les données complémentaires et paramétrer le pipeline")
    D.puces(["Cliquer sur l'onglet **Portefeuille** et choisir « Optimisation automatique » (1) ;",
             "Régler le filtre ① Liquidité (2), le filtre ② Score MF (3) et le filtre ③ Corrélation (4) ;",
             "Choisir la pondération finale (5) : rang MF (désactivé) ou Markowitz (activé) ;",
             "Activer si besoin les contraintes de diversification (6) ;",
             "Charger le classeur des états financiers (7) et le modèle de screening Charia (8) ;",
             "Cliquer sur « Lancer le pipeline » (9)."])
    ecran(D, "s30_ptf_param", [1, 2, 3, 4, 5, 6, 7, 8, 9], 60)
    D.sous("Lire les résultats")
    D.puces(["Vérifier le nombre de titres retenus et le contrôle Σα = 1 (1) ;",
             "Consulter la trace du pipeline : nombre de titres après chaque filtre (2) ;",
             "Consulter la répartition sectorielle et les poids par titre (3)."])
    ecran(D, "s31_ptf_res", [1, 2, 3], 900)
    D.puces(["Consulter la table d'allocation complète et l'exporter sous Excel (1) ;",
             "Consulter l'allocation Charia : titres compatibles présents dans la cible, poids "
             "recalculés par rang (2)."])
    ecran(D, "s31_ptf_res", [4, 5], 900)
    D.nb(["Si le pipeline affiche « Aucun titre retenu », abaisser le filtre ① ou augmenter la part "
          "conservée au filtre ②.",
          "Un titre en tête de l'indice MF peut être écarté au filtre ③ s'il est coté depuis moins de "
          "la moitié de la fenêtre de corrélation (nouvel admis)."])
    D.sous("Sélection manuelle des titres (facultatif)")
    D.puces(["Choisir « Sélection manuelle des titres » (1) ;",
             "Sélectionner les titres à inclure en s'appuyant sur le classement MF (2) ;",
             "Cliquer sur « Construire le portefeuille » (3)."])
    ecran(D, "s32_ptf_manuel", [1, 2, 3], 60)
    D.saut()

    # 5
    D.section("Valorisation des titres")
    D.sous("Paramétrer la valorisation")
    D.puces(["Cliquer sur l'onglet **Valorisation** et vérifier le nombre de sociétés, la dernière "
             "séance et l'empreinte du moteur (1) ;",
             "Renseigner la date d'arrêté (2), la prime de risque (3) et la croissance perpétuelle (4) ;",
             "Ajuster si besoin les bêtas (5) et les pondérations des méthodes (6) ;",
             "Sélectionner les titres à valoriser (7) ;",
             "Cliquer sur « Calculer les valeurs fondamentales » (8)."])
    ecran(D, "s40_valo_param", [1, 2, 3, 4, 5, 6, 7, 8], 60)
    D.sous("Lire les résultats")
    D.puces(["Consulter la synthèse : valeur par méthode, valeur fondamentale, potentiel, statut "
             "Charia (1) ;", "Consulter le graphique des potentiels (2) et le détail par titre (3)."])
    ecran(D, "s41_valo_res", [1, 2, 3], 420)
    D.nb(["Tout réglage différent des réglages standards est signalé à l'écran : les valeurs "
          "peuvent alors différer de celles de l'application des fiches de valeur."])
    D.saut()

    # 6
    D.section("Contrôle de l'allocation")
    D.sous("Backtesting")
    D.puces(["Cliquer sur l'onglet **Backtesting** ;",
             "Renseigner la période de simulation (1) ;",
             "Cliquer sur « Lancer le backtesting » (2) ;",
             "Consulter les métriques de performance (3)."])
    ecran(D, "s50_backtest", [1, 2, 3], 320)
    D.para("La performance cumulée compare le portefeuille MF, le portefeuille Charia et l'indice "
           "équipondéré (1) ; l'export Excel figure en bas de l'onglet.")
    ecran(D, "s50_backtest", [4], 1150)
    D.nb(["Les performances sont calculées avec les scores actuels appliqués au passé : elles sont "
          "indicatives et ne doivent pas être présentées comme une performance historique de la "
          "stratégie (manuel de procédure, §9)."])
    D.sous("Corrélations et diversification")
    D.puces(["Cliquer sur l'onglet **Corrélations & Diversification** ;",
             "Régler la fenêtre de corrélation (1), le seuil de regroupement (2) et la date de début de "
             "la performance sectorielle (3) ;",
             "Cliquer sur « Calculer les analyses » (4)."])
    ecran(D, "s60_correlations", [1, 2, 3, 4], 1100)
    D.saut()

    # 7
    D.section("Édition des livrables")
    D.puces(["Télécharger si besoin le manuel de procédure et le présent mode opératoire (1) ;",
             "Cliquer sur « Générer le rapport PDF », puis sur le bouton de téléchargement (2) ;",
             "Renseigner le titre, la période et les diapositives de la présentation (3) ;",
             "Saisir les commentaires analytiques (4) ; laissés vides, ils sont rédigés "
             "automatiquement ;",
             "Cliquer sur « Générer la présentation » (5), puis sur « Télécharger la présentation » (6)."])
    ecran(D, "s80_sidebar_rapports", [1, 2, 3, 4, 5, 6])
    D.nb(["Les paramètres retenus (β, plages de dates, filtres) ne sont pas enregistrés par "
          "l'application : les consigner dans le rapport ou le procès-verbal du comité.",
          "Archiver les fichiers sources, le rapport et la présentation de chaque révision."])
    D.fin()
    return D


# ═════════════════════════════════════════════════════════════════════
# MANUEL DE PROCÉDURE
# ═════════════════════════════════════════════════════════════════════
def manuel_procedure():
    D = Doc()
    D.garde("MANUEL DE PROCÉDURE DE LA STRATÉGIE MULTIFACTORIELLE BRVM")
    D.sommaire()

    D.bandeau("GLOSSAIRE")
    D.liste_num([
        "__Facteur :__ caractéristique servant à classer les titres ; cinq facteurs sont retenus : "
        "Value, Momentum, Volatilité, Dividende, Liquidité ;",
        "__Score factoriel F :__ valeur entre 0 et 1 ; 1 désigne le meilleur titre de l'univers sur "
        "la métrique ;",
        "__Coefficient β :__ poids d'un facteur dans l'indice multifactoriel ; la somme des β vaut 1 ;",
        "__Indice MF :__ indice multifactoriel MF = Σ β·F ;",
        "__Poids α :__ poids d'un titre dans le portefeuille cible ;",
        "__Univers :__ actions de la feuille Cours de la Base de données - SMF, hors indices BRVM ;",
        "__Nouvel admis :__ titre coté depuis peu, dont l'historique de cours est court.",
    ])

    D.bandeau("PRÉSENTATION DÉTAILLÉE")
    D.para("Le présent manuel décrit la procédure de mise en œuvre de la stratégie multifactorielle "
           "actions BRVM et la méthode appliquée par l'application SMF à chaque étape. Il complète la "
           "note technique CGF Gestion du 10/05/2024 ; le mode opératoire montre l'utilisation de "
           "l'application écran par écran.")
    D.para("**Champ d'application**", apres=2)
    D.puces(["Univers : toutes les actions de la feuille Cours de la Base de données - SMF ;",
             "Usage : révision de l'allocation actions des FCP gérés, semestrielle ou à la demande, et "
             "préparation des supports du comité d'investissement ;",
             "Hors champ : passation des ordres, contrôle des ratios réglementaires, valorisation "
             "liquidative."])
    D.para("**Intervenants**", apres=2)
    D.tableau(["Intervenant", "Rôle"], [
        ["Analyste / gérant actions", "Met à jour les fichiers, exécute les étapes, contrôle les "
         "résultats, prépare le rapport et la présentation."],
        ["Comité d'investissement", "Examine l'allocation et les contrôles, valide ou amende "
         "l'allocation."],
        ["Contrôle / conformité", "Vérifie la traçabilité : fichiers sources, paramètres, rapport "
         "archivé."],
    ], [4.5, 11.5])
    D.para("La procédure suit les trois étapes de la note technique : calcul des facteurs, indice "
           "multifactoriel, construction du portefeuille, encadrées par la préparation des données et "
           "par les contrôles et livrables.")
    D.saut()

    D.section("Données sources et contrôles")
    D.sous("Base de données - SMF")
    D.para("Classeur chargé dans la barre latérale ; il alimente les facteurs, le backtesting, les "
           "corrélations et le moteur de valorisation.")
    D.tableau(["Feuille", "Contenu", "Utilisation"], [
        ["Cours", "Cours de clôture quotidiens par ticker (et indices BRVM, exclus de l'univers)",
         "Momentum, Volatilité, cours moyen de Value et Dividende, backtesting, corrélations"],
        ["Volume moyen", "Montant échangé par séance, en FCFA", "Liquidité, filtre ① du pipeline"],
        ["Tableau de bord", "Capitaux propres, résultat net, flux de trésorerie, chiffre d'affaires, "
         "résultat d'exploitation par année", "Value"],
        ["Historique_dividende", "Dividende par action par exercice", "Dividende"],
        ["Moyenne_cours", "Cours moyen annuel", "Contrôle, valorisation"],
        ["Nb_titres", "Titres flottants (ligne 1) et nombre total de titres (ligne 2)",
         "Value (montants par action)"],
    ], [3.3, 7.2, 5.5])
    D.sous("États financiers et screening Charia")
    D.para("Chargés dans l'onglet Portefeuille. Le classeur des états financiers comporte une feuille "
           "par titre, années en colonnes, l'unité étant indiquée dans le titre de la feuille. Le "
           "modèle de screening Charia est lu sur la feuille « TEST SCREENING UMOA » : ticker en "
           "colonne AA, ratios FTSE en J, K, L, DJIM en N, O, P, S&P en R, S, T, Malaysia en V, W, "
           "revenus illicites en Y.")
    D.sous("Classification sectorielle")
    D.para("Fichier sectors.json : Télécommunications, Services financiers, Consommation de base, "
           "Énergie, Consommation discrétionnaire, Services publics, Industriels.")
    D.sous("Contrôles avant chaque mise à jour")
    D.puces(["Nouveau titre : une colonne dans chacune des six feuilles ;",
             "Nb_titres : nombre total de titres supérieur ou égal aux titres flottants ;",
             "Unités : FCFA dans le Tableau de bord ; unité indiquée pour chaque feuille d'états "
             "financiers ;",
             "Dernière séance et dernier exercice publié visibles dans la barre latérale."])

    D.section("Calcul des cinq facteurs")
    D.sous("Principe de normalisation")
    D.para("Chaque métrique est rapportée à son maximum sur l'univers puis pondérée : "
           "F = Σ w · m / max(m). Pour la volatilité, la formule est inversée : F = min(σ) / σ. Pour un "
           "facteur à plusieurs métriques, le premier du classement n'atteint 1 que s'il est premier "
           "sur toutes les métriques.")
    D.sous("Value")
    D.tableau(["Métrique", "Calcul", "Lecture"], [
        ["B/P", "(Capitaux propres / Nb titres) / Cours moyen", "Valeur comptable par franc de cours"],
        ["E/P", "(Résultat net / Nb titres) / Cours moyen", "Inverse du PER"],
        ["FCF/P", "(Flux de trésorerie / Nb titres) / Cours moyen", "Rendement des flux"],
        ["CA/P", "(Chiffre d'affaires / Nb titres) / Cours moyen", "Inverse du price-to-sales"],
        ["EBIT/P", "(Résultat d'exploitation / Nb titres) / Cours moyen", "Rendement d'exploitation"],
    ], [2.2, 8.3, 5.5])
    D.para("Poids par défaut : 20% par métrique. Le cours moyen est calculé sur la plage de dates de "
           "l'onglet ; les fondamentaux sont ceux de l'année choisie dans la barre latérale.")
    D.nb(["Un titre sans cours sur la plage choisie est exclu de Value et de Dividende, même si ses "
          "fondamentaux sont renseignés."])
    D.sous("Momentum")
    D.para("Rendement quotidien moyen sur la plage de dates de l'onglet (par défaut 12 mois), "
           "normalisé par le maximum de l'univers.")
    D.nb(["Dans la version actuelle, les six horizons sont calculés sur la même plage avec le même "
          "rendement : leurs pondérations ne modifient pas le classement.",
          "Un nouvel admis mesuré sur quelques séances peut dominer le facteur et comprimer les "
          "scores des autres titres."])
    D.sous("Volatilité")
    D.para("Écart-type σ des rendements quotidiens sur une fenêtre de 252 séances (60 à 504) se "
           "terminant à la date de référence. Score = min(σ) / σ.")
    D.nb(["Un titre dont le cours n'a pas varié sur la fenêtre a un écart-type nul : le minimum vaut "
          "0 et le score de tous les autres titres tombe à 0. Vérifier l'indicateur « σ min »."])
    D.sous("Dividende")
    D.para("Rendement DY = dividende par action de l'exercice choisi / cours moyen sur la plage "
           "choisie, normalisé par le maximum (poids 100%).")
    D.sous("Liquidité")
    D.para("Moyenne du montant échangé par séance (FCFA) sur la plage choisie, normalisée par le "
           "maximum. La moyenne est sensible aux séances exceptionnelles (introduction, blocs).")

    D.section("Indice multifactoriel")
    D.para("MF = Σ β · F, avec Σ β = 1.")
    D.sous("Calibration des β")
    D.tableau(["Mode", "Méthode"], [
        ["Manuel", "β saisis dans la barre latérale, 20% par défaut."],
        ["OLS", "Régression des rendements réalisés sur les scores factoriels ; coefficients "
         "normalisés."],
        ["Walk-forward", "Corrélation score-rendement par fenêtres glissantes, moyenne normalisée."],
        ["ML", "Importances moyennes d'un Random Forest et d'un Gradient Boosting."],
    ], [3.5, 12.5])
    D.para("Les fenêtres des scores et des rendements cibles ne doivent pas se chevaucher. Les β "
           "proposés sont appliqués sur décision du gérant.")
    D.sous("Facteurs manquants")
    D.para("Par défaut, un facteur non calculé pour un titre compte pour 0. L'option de "
           "renormalisation divise le score par la somme des β disponibles pour le titre. Le "
           "diagnostic de couverture indique le motif de chaque couverture partielle et doit être "
           "consulté à chaque révision.")

    D.section("Construction du portefeuille cible")
    D.sous("Pipeline automatique")
    D.tableau(["Filtre", "Règle", "Défaut"], [
        ["① Liquidité", "Volume moyen ≥ X% du volume moyen maximal", "10%"],
        ["② Score MF", "Conserve les X% de titres les mieux classés", "60%"],
        ["③ Corrélation", "Classification hiérarchique (Ward) ; dans chaque groupe corrélé au-delà du "
         "seuil, seul le meilleur score MF est conservé", "0,75 sur 252 séances"],
        ["④ Contrainte sectorielle", "Retire le titre le moins bien classé d'un secteur qui dépasse "
         "le poids maximal (option)", "40%"],
        ["⑤ Corrélation effective", "Ajoute les titres dont la corrélation moyenne avec les titres "
         "retenus reste sous le seuil (option)", "0,50"],
    ], [3.8, 9.2, 3.0])
    D.nb(["Le filtre ③ et l'optimisation de Markowitz ne retiennent que les titres disposant d'au "
          "moins 50% de séances sur la fenêtre : un nouvel admis est écarté à cette étape."])
    D.sous("Pondération")
    D.para("Pondération par rang : α(r) = (n - r + 1) / [n(n+1)/2], r étant le rang MF parmi les n "
           "titres retenus. En option, l'optimisation « Markowitz MF-augmentée » combine score MF et "
           "variance (poids du score, aversion au risque λ, bornes par titre).")
    D.sous("Sélection manuelle")
    D.para("Le gérant choisit les titres à partir du classement MF ; les poids par rang sont "
           "recalculés sur cette sélection.")

    D.section("Screening Charia et portefeuille conforme")
    D.sous("Exclusions préalables")
    D.puces(["Secteur bancaire conventionnel ;",
             "STBC (tabac), LNBB (jeux de hasard), SLBC (boissons alcoolisées) ;",
             "Revenus illicites supérieurs à 5% du chiffre d'affaires (colonne Y)."])
    D.sous("Standards financiers")
    D.tableau(["Standard", "Dette", "Créances", "Liquidités", "Base"], [
        ["FTSE", "< 33%", "< 50%", "< 33%", "Actif total"],
        ["DJIM", "< 33%", "< 33%", "< 33% (cash + titres porteurs d'intérêts)", "Capitalisation moyenne 24 mois"],
        ["S&P", "< 33%", "< 49%", "< 33% (cash + titres porteurs d'intérêts)", "Capitalisation moyenne 36 mois"],
        ["Malaysia", "< 33%", "-", "< 33% (cash)", "Actif total"],
    ], [2.3, 1.8, 2.0, 5.4, 4.5])
    D.para("**Règle de décision** : un titre est compatible s'il satisfait au moins 3 des 4 "
           "standards, après les exclusions préalables. Un titre aux ratios tous nuls est classé "
           "« Données insuffisantes ».")
    D.sous("Priorités et portefeuille Charia")
    D.para("Le modèle de screening chargé prime sur le screening calculé à partir des états "
           "financiers ; les exclusions fixes priment sur les deux. Le portefeuille Charia est "
           "l'intersection du portefeuille cible et des titres compatibles, pondérée par rang.")

    D.section("Valorisation fondamentale")
    D.para("Le moteur commun (valorisation_commune.py) est identique à celui de l'application des "
           "fiches de valeur ; l'empreinte affichée dans l'onglet permet de le vérifier.")
    D.tableau(["Méthode", "Principe", "Entreprises", "Banques"], [
        ["PER", "BPA du dernier exercice × PER médian historique (5 ans, borné 4x-30x)", "30%", "30%"],
        ["P/B", "Fonds propres par action × P/B médian historique (borné 0,3x-8x)", "20%", "20%"],
        ["Dividendes", "Actualisation à deux étapes (5 ans à la croissance historique, puis "
         "croissance perpétuelle)", "20%", "25%"],
        ["DCF", "Flux disponibles simplifiés, CMPC borné 7%-20%", "30%", "-"],
        ["P/B justifié", "(ROE normatif - g) / (k - g)", "-", "25%"],
    ], [2.6, 9.4, 2.0, 2.0])
    D.puces(["Coût des fonds propres : taux souverain du pays + β × prime de risque (5,5%) ; β "
             "hebdomadaire sur 2 ans contre le BRVM Composite, ajusté, borné 0,6-1,4 ;",
             "Croissance perpétuelle : 3%, écart minimal de 3 points avec le taux d'actualisation ;",
             "Une méthode donnant moins de 0,2 fois ou plus de 5 fois le cours est écartée ;",
             "Date d'arrêté : exercices clos, dividendes payés et cours connus à cette date."])

    D.section("Analyses de contrôle")
    D.sous("Backtesting")
    D.para("Simulation entre deux dates avec rebalancement trimestriel et pondération par rang, "
           "comparée à un indice BRVM équipondéré et au portefeuille Charia : rendement total, CAGR, "
           "volatilité, ratio de Sharpe (taux sans risque 6%), perte maximale, alpha et bêta.")
    D.nb(["Lorsque les facteurs sont calculés, les scores actuels sont appliqués à chaque date passée : "
          "les performances sont optimistes et ne valident pas la stratégie dans le passé."])
    D.sous("Corrélations et diversification")
    D.puces(["Matrice de corrélation des rendements sur la fenêtre choisie ;",
             "Groupes de titres corrélés (classification de Ward) ;",
             "Répartition sectorielle du portefeuille contre le marché, indice de Herfindahl ;",
             "Performance par secteur."])

    D.section("Procédure périodique de révision")
    D.tableau(["N°", "Action", "Contrôle"], [
        ["1", "Mettre à jour la Base de données - SMF ; ajouter les nouveaux titres dans les six "
         "feuilles.", "Contrôles du §1."],
        ["2", "Charger la base.", "Nombre de titres, dernière séance, années disponibles."],
        ["3", "Choisir l'année des fondamentaux, la date de référence et les β.", "Σβ = 1,00."],
        ["4", "Calculer les cinq facteurs en notant les plages de dates.", "Titres scorés ; σ min."],
        ["5", "Calculer l'indice MF.", "Diagnostic de couverture."],
        ["6", "Charger états financiers et Charia ; régler les filtres ; lancer le pipeline.",
         "Trace du pipeline ; titres de tête écartés."],
        ["7", "Examiner l'allocation Charia.", "Exclusions fixes ; règle 3/4."],
        ["8", "Calculer les valeurs fondamentales.", "Réglages standards ; potentiels extrêmes."],
        ["9", "Lancer corrélations et backtesting.", "Concentration ; réserve sur le backtesting."],
        ["10", "Générer le rapport PDF et la présentation ; exporter les tableaux.",
         "Commentaires relus."],
        ["11", "Présenter au comité ; archiver fichiers, paramètres et livrables.",
         "Décision et date consignées."],
    ], [1.0, 9.0, 6.0])

    D.section("Livrables, archivage et persistance")
    D.tableau(["Livrable", "Emplacement", "Contenu"], [
        ["Rapport de résultats (PDF)", "Barre latérale", "Facteurs, méthodes, résultats, allocation"],
        ["Présentation (PowerPoint)", "Barre latérale", "Dix diapositives « Stratégie Actions »"],
        ["Exports Excel", "Chaque onglet", "Scores, classement MF, portefeuilles, valorisations, "
         "backtesting, diagnostic"],
        ["Manuel de procédure, mode opératoire", "Barre latérale", "Présent document et guide "
         "illustré"],
    ], [5.0, 3.2, 7.8])
    D.para("Chaque fichier chargé est sauvegardé dans le dépôt GitHub de l'application (dossier data/) "
           "et rechargé à l'ouverture suivante ; un nouveau chargement remplace le précédent. "
           "L'historique du dépôt sert de piste d'audit.")

    D.section("Points d'attention et paramètres par défaut")
    D.puces(["Nouveaux admis : exclus de Value et Dividende hors plage de cotation et du filtre ③ "
             "sous 50% de séances ; Momentum et Liquidité gonflés par l'introduction ;",
             "Momentum : pondérations par horizon sans effet ;",
             "Volatilité : un titre au cours inchangé annule les autres scores ;",
             "Backtesting : scores actuels appliqués au passé ;",
             "Paramètres non enregistrés par l'application : les consigner."])
    D.tableau(["Paramètre", "Défaut", "Onglet"], [
        ["β des cinq facteurs", "20% chacun", "Barre latérale"],
        ["Poids des métriques Value", "20% chacune", "Value"],
        ["Plage Momentum", "12 mois avant la dernière séance", "Momentum"],
        ["Fenêtre Volatilité", "252 séances", "Volatilité"],
        ["Filtres ①, ②, ③", "10% ; top 60% ; 0,75 sur 252 séances", "Portefeuille"],
        ["Pondération finale", "Rang MF", "Portefeuille"],
        ["Prime de risque ; croissance perpétuelle", "5,5% ; 3%", "Valorisation"],
        ["Backtesting", "Depuis le 01/01/2018, trimestriel", "Backtesting"],
        ["Seuil de clustering", "0,70", "Corrélations"],
    ], [6.0, 6.0, 4.0])
    D.fin()
    return D


def en_pdf(chemin_docx):
    """Version PDF (servie par l'application), à côté du fichier Word."""
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    subprocess.run([soffice, "--headless", "--convert-to", "pdf", "--outdir", ICI, chemin_docx],
                   capture_output=True, timeout=300, check=True)
    return os.path.splitext(chemin_docx)[0] + ".pdf"


if __name__ == "__main__":
    for fab, nom in ((manuel_procedure, "Manuel_de_procedure_SMF_BRVM.docx"),
                     (mode_operatoire, "Mode_operatoire_SMF_BRVM.docx")):
        docx_ = construire(fab, os.path.join(ICI, nom))
        print(docx_, "->", en_pdf(docx_))
