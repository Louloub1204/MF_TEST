"""
rapport_resultats.py - Rapport de résultats PDF de l'application SMF BRVM.

Mise en forme des modes opératoires CGF Gestion (même gabarit que le manuel de
procédure et le mode opératoire, docs/modele_cgf.docx) :
en-tête logo CGF Gestion et mentions légales, pied de page numéroté avec le logo
de certification, page de garde « GESTION DE PORTEFEUILLE », table des matières,
titres en bandeau (SYNTHÈSE, PRÉSENTATION DÉTAILLÉE), sections numérotées en
capitales bleues, sous-parties « a) » en italique, listes à tirets, rubriques
« NB : » et mention « FIN ».

Le contenu est tiré des résultats de la session : paramètres, cinq facteurs,
indice MF, portefeuille cible, portefeuille Charia et, s'ils ont été calculés,
valorisation, backtesting, corrélations et diversification.
"""
from __future__ import annotations

import datetime
import io
import os

import numpy as np
import pandas as pd
from reportlab.lib import colors
from reportlab.lib.enums import TA_CENTER, TA_RIGHT
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.units import cm
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.platypus import (BaseDocTemplate, CondPageBreak, Frame, PageBreak,
                                PageTemplate, Paragraph, Spacer, Table, TableStyle)
from reportlab.platypus.tableofcontents import TableOfContents

_ICI = os.path.dirname(os.path.abspath(__file__))
_DOCS = os.path.join(_ICI, "docs")

BLEU = colors.HexColor("#2F5496")       # Titre 1 du modèle
BANDEAU = colors.HexColor("#8EAADB")    # titres GLOSSAIRE / PRÉSENTATION DÉTAILLÉE
LIGNE = colors.HexColor("#EEF3FA")
BORD = colors.HexColor("#A6B8D9")
TEXTE = colors.HexColor("#1A1A1A")
MUET = colors.HexColor("#595959")
BLANC = colors.white

ORDRE = ["Value", "Momentum", "Volatilité", "Dividende", "Liquidité"]


# ── Polices (Carlito = métrique de Calibri, police du modèle) ─────────
def _polices():
    if "CGFR" in pdfmetrics.getRegisteredFontNames():
        return "CGFR", "CGFB", "CGFI", "CGFBI"
    try:
        f = os.path.join(_DOCS, "fonts")
        for nom, fic in (("CGFR", "Carlito-Regular"), ("CGFB", "Carlito-Bold"),
                         ("CGFI", "Carlito-Italic"), ("CGFBI", "Carlito-BoldItalic")):
            pdfmetrics.registerFont(TTFont(nom, os.path.join(f, fic + ".ttf")))
        pdfmetrics.registerFontFamily("CGFR", normal="CGFR", bold="CGFB",
                                      italic="CGFI", boldItalic="CGFBI")
        return "CGFR", "CGFB", "CGFI", "CGFBI"
    except Exception:
        return "Helvetica", "Helvetica-Bold", "Helvetica-Oblique", "Helvetica-BoldOblique"


def _styles():
    R, B, I, BI = _polices()

    def s(nom, **kw):
        base = dict(fontName=R, fontSize=10, leading=13.5, textColor=TEXTE, spaceAfter=5)
        base.update(kw)
        return ParagraphStyle(nom, **base)

    return {
        "garde": s("garde", fontName=B, fontSize=34, leading=42, alignment=TA_CENTER),
        "garde2": s("garde2", fontName=B, fontSize=17, leading=22, alignment=TA_CENTER),
        "garde3": s("garde3", fontSize=12, leading=16, alignment=TA_CENTER, textColor=MUET),
        "toc_titre": s("toct", fontSize=16, leading=20, textColor=BLEU, spaceAfter=8),
        "bandeau": s("band", fontName=B, fontSize=18, leading=24, textColor=BLANC,
                     backColor=BANDEAU, borderPadding=(3, 4, 3, 4), spaceBefore=4, spaceAfter=10),
        "h1": s("h1", fontSize=16, leading=20, textColor=BLEU, spaceBefore=12, spaceAfter=5),
        "h2": s("h2", fontName=I, fontSize=10.5, leading=14, leftIndent=17,
                spaceBefore=7, spaceAfter=3),
        "corps": s("corps"),
        "tiret": s("tiret", leftIndent=36, bulletIndent=20, spaceAfter=2),
        "nb": s("nb", fontName=B, spaceAfter=1),
        "cell": s("cell", fontSize=8.8, leading=11, spaceAfter=0),
        "cell_b": s("cellb", fontName=B, fontSize=8.8, leading=11, textColor=BLANC, spaceAfter=0),
        "cell_d": s("celld", fontSize=8.8, leading=11, spaceAfter=0, alignment=TA_RIGHT),
        "kpi": s("kpi", fontName=B, fontSize=20, leading=24, textColor=BLEU, alignment=TA_CENTER,
                 spaceAfter=0),
        "kpi_l": s("kpil", fontSize=8.8, leading=11, textColor=MUET, alignment=TA_CENTER,
                   spaceAfter=0),
        "fin": s("fin", fontName=BI, textColor=BLEU, alignment=TA_RIGHT, spaceBefore=18),
        "toc1": s("toc1", fontName=B, fontSize=10, leading=15, spaceAfter=0),
        "toc2": s("toc2", fontName=I, fontSize=10, leading=15, leftIndent=17, spaceAfter=0),
    }


# ── Gabarit de page ────────────────────────────────────────────────────
class _Doc(BaseDocTemplate):
    def afterFlowable(self, fl):
        niv = getattr(fl, "_niveau_toc", None)
        if niv is not None:
            cle = f"t{id(fl)}"
            self.canv.bookmarkPage(cle)
            self.notify("TOCEntry", (niv, fl.getPlainText(), self.page, cle))


def _decor(c, doc):
    w, h = A4
    c.saveState()
    logo = os.path.join(_DOCS, "logos", "entete_logo.jpg")
    if os.path.exists(logo):
        lw = 17.1 * cm
        c.drawImage(logo, (w - lw) / 2, h - 1.15 * cm - 2.3 * cm, width=lw, height=2.3 * cm,
                    preserveAspectRatio=True, mask="auto")
    R = _polices()[0]
    c.setFont(R, 10)
    c.setFillColor(TEXTE)
    c.drawCentredString(w / 2, 2.15 * cm, str(doc.page))
    cert = os.path.join(_DOCS, "logos", "pied_certification.jpeg")
    if os.path.exists(cert):
        c.drawImage(cert, w / 2 - 1.15 * cm, 0.75 * cm, width=2.3 * cm, height=1.12 * cm,
                    preserveAspectRatio=True, mask="auto")
    c.restoreState()


# ── Briques ────────────────────────────────────────────────────────────
class _Fabrique:
    def __init__(self):
        self.S = _styles()
        self.st = []
        self.n_sec = 0
        self.n_sous = 0
        self.L = A4[0] - 5 * cm

    def p(self, txt, style="corps"):
        self.st.append(Paragraph(txt, self.S[style]))

    def tirets(self, items):
        for t in items:
            self.st.append(Paragraph(t, self.S["tiret"], bulletText="-"))

    def nb(self, lignes):
        if not lignes:
            return
        self.st.append(Paragraph("NB :", self.S["nb"]))
        for l in lignes:
            self.p(l)

    def _titre(self, txt, style, niveau):
        para = Paragraph(txt, self.S[style])
        para._niveau_toc = niveau
        self.st.append(para)

    def bandeau(self, txt):
        self._titre(txt, "bandeau", 0)

    def section(self, txt):
        self.n_sec += 1
        self.n_sous = 0
        self.st.append(CondPageBreak(4.5 * cm))
        self._titre(f"{self.n_sec}. {txt.upper()}", "h1", 0)

    def sous(self, txt):
        lettre = "abcdefghijklmnopqrstuvwxyz"[self.n_sous]
        self.n_sous += 1
        self.st.append(CondPageBreak(3 * cm))
        self._titre(f"{lettre}) {txt}", "h2", 1)

    def tableau(self, entetes, lignes, largeurs, droite=()):
        S = self.S
        data = [[Paragraph(e, S["cell_b"]) for e in entetes]]
        for l in lignes:
            data.append([Paragraph(str(v), S["cell_d"] if i in droite else S["cell"])
                         for i, v in enumerate(l)])
        tot = sum(largeurs)
        t = Table(data, colWidths=[self.L * w / tot for w in largeurs], repeatRows=1)
        t.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (-1, 0), BANDEAU),
            ("ROWBACKGROUNDS", (0, 1), (-1, -1), [BLANC, LIGNE]),
            ("GRID", (0, 0), (-1, -1), 0.5, BORD),
            ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
            ("TOPPADDING", (0, 0), (-1, -1), 3), ("BOTTOMPADDING", (0, 0), (-1, -1), 3),
            ("LEFTPADDING", (0, 0), (-1, -1), 5), ("RIGHTPADDING", (0, 0), (-1, -1), 5),
        ]))
        self.st += [t, Spacer(1, 0.3 * cm)]

    def chiffres(self, paires):
        S = self.S
        t = Table([[Paragraph(v, S["kpi"]) for _, v in paires],
                   [Paragraph(l, S["kpi_l"]) for l, _ in paires]],
                  colWidths=[self.L / len(paires)] * len(paires))
        t.setStyle(TableStyle([
            ("BOX", (0, 0), (-1, -1), 0.5, BORD), ("INNERGRID", (0, 0), (-1, -1), 0.5, BORD),
            ("BACKGROUND", (0, 0), (-1, -1), LIGNE),
            ("TOPPADDING", (0, 0), (-1, 0), 7), ("BOTTOMPADDING", (0, -1), (-1, -1), 7),
        ]))
        self.st += [t, Spacer(1, 0.35 * cm)]


# ── Formats ────────────────────────────────────────────────────────────
def _pct(x, d=2):
    return "-" if x is None or not np.isfinite(x) else f"{x * 100:.{d}f}%".replace(".", ",")


def _num(x, d=4):
    return "-" if x is None or not np.isfinite(x) else f"{x:.{d}f}".replace(".", ",")


def _mil(x):
    return "-" if x is None or not np.isfinite(x) else f"{x:,.0f}".replace(",", " ")


def _score_col(df, nom):
    c = f"Score {nom}"
    if df is not None and c in df.columns:
        return pd.to_numeric(df[c], errors="coerce").dropna().sort_values(ascending=False)
    return None


def _rang_poids(scores: pd.Series) -> pd.Series:
    """α = (n - r + 1) / (n(n+1)/2), identique à compute_portfolio_weights."""
    n = len(scores)
    if n == 0:
        return pd.Series(dtype=float)
    r = scores.rank(ascending=False, method="min")
    return ((n - r + 1) / (n * (n + 1) / 2)).sort_values(ascending=False)


# ═════════════════════════════════════════════════════════════════════
def build_rapport_resultats(*, data=None, factor_results=None, mf_scores=None, pw=None,
                            betas=None, charia_results=None, sector_map=None,
                            annee_fondamentaux=None, poids_value=None, filtre_liquidite=None,
                            valorisations=None, backtest=None, corr_mat=None,
                            clusters=None) -> bytes:
    factor_results = factor_results or {}
    charia_results = charia_results or {}
    sector_map = sector_map or {}
    betas = betas or {}
    F = _Fabrique()
    S = F.S
    secteur = lambda t: sector_map.get(str(t).upper(), "-")

    cours = data.get("cours") if data else None
    derniere = None
    if cours is not None and len(cours):
        try:
            derniere = pd.to_datetime(cours.index.max())
        except Exception:
            derniere = None
    arrete = derniere.strftime("%d/%m/%Y") if derniere is not None else "-"
    n_univers = len(data.get("tickers", [])) if data else 0
    faits = [f for f in ORDRE if factor_results.get(f) is not None]
    mf = mf_scores if mf_scores is not None and len(mf_scores) else None
    pw_ok = pw is not None and len(pw) > 0
    compat = [t for t, r in charia_results.items() if r and r.get("compatible")]

    # Page de garde
    F.st += [Spacer(1, 6.5 * cm),
             Paragraph("<u>GESTION DE PORTEFEUILLE</u>", S["garde"]), Spacer(1, 0.3 * cm),
             Paragraph("RAPPORT DE RÉSULTATS DE LA STRATÉGIE MULTIFACTORIELLE BRVM", S["garde2"]),
             Spacer(1, 0.6 * cm),
             Paragraph(f"Données arrêtées au {arrete} · édité le "
                       f"{datetime.date.today().strftime('%d/%m/%Y')}", S["garde3"]),
             PageBreak()]

    # Table des matières
    toc = TableOfContents(dotsMinLevel=0)
    toc.levelStyles = [S["toc1"], S["toc2"]]
    F.st += [Paragraph("Table des matières", S["toc_titre"]), toc, PageBreak()]

    # ── SYNTHÈSE ──────────────────────────────────────────────────────
    F.bandeau("SYNTHÈSE")
    F.chiffres([("Titres de l'univers", str(n_univers)),
                ("Facteurs calculés", f"{len(faits)}/5"),
                ("Titres retenus", str(len(pw)) if pw_ok else "-"),
                ("Compatibles Charia", str(len(compat)) if charia_results else "-")])
    phrase = (f"Le présent rapport présente les résultats de la stratégie multifactorielle sur "
              f"l'univers BRVM ({n_univers} titres), avec des données arrêtées au {arrete}.")
    if pw_ok:
        top = ", ".join(f"{t} ({_pct(w)})" for t, w in pw.head(5).items())
        phrase += (f" Le portefeuille cible retient {len(pw)} titres ; les cinq premières "
                   f"lignes sont {top}.")
    F.p(phrase)
    if betas:
        F.p("Pondération des facteurs dans l'indice multifactoriel :")
        F.tableau(["Facteur"] + list(betas.keys()) + ["Total"],
                  [["β"] + [_pct(v, 0) for v in betas.values()] + [_pct(sum(betas.values()), 0)]],
                  [2.2] + [1.6] * len(betas) + [1.4], droite=tuple(range(1, len(betas) + 2)))

    alertes = []
    if mf is not None and pw_ok:
        ecartes = [t for t in mf.head(10).index if t not in pw.index]
        if ecartes:
            alertes.append(f"Titres du top 10 de l'indice MF absents du portefeuille cible : "
                           f"{', '.join(ecartes)} (filtres du pipeline ; voir la section 4).")
    vol = factor_results.get("Volatilité")
    if vol is not None and "Écart-type σ" in vol.columns:
        sig = pd.to_numeric(vol["Écart-type σ"], errors="coerce")
        nuls = sig[sig <= 0].index.tolist()
        if nuls:
            alertes.append(f"Volatilité : écart-type nul pour {', '.join(nuls)} (cours inchangé sur "
                           f"la fenêtre) ; le score des autres titres est ramené à 0 et le facteur "
                           f"ne différencie plus les titres.")
    manq = [f for f in ORDRE if f not in faits]
    if manq:
        alertes.append(f"Facteurs non calculés : {', '.join(manq)} ; ils comptent pour 0 dans "
                       f"l'indice MF.")
    F.nb(alertes)

    # ── PRÉSENTATION DÉTAILLÉE ─────────────────────────────────────────
    F.st.append(PageBreak())
    F.bandeau("PRÉSENTATION DÉTAILLÉE")
    F.p("Les résultats suivent les trois étapes de la note technique CGF Gestion du "
        "10/05/2024 : calcul des facteurs, indice multifactoriel, construction du portefeuille. "
        "La méthode est décrite dans le manuel de procédure.")

    # 1. Données et paramètres
    F.section("Données et paramètres")
    F.sous("Données")
    debut = pd.to_datetime(cours.index.min()).strftime("%d/%m/%Y") if cours is not None and len(cours) else "-"
    F.tirets([f"Historique de cours : du {debut} au {arrete} ;",
              f"Univers : {n_univers} titres ;",
              f"Exercice des fondamentaux (Value, Dividende) : {annee_fondamentaux or '-'} ;",
              "Exercices disponibles : " + (", ".join(str(y) for y in data.get('fundamental_years', []))
                                            if data else "-") + "."])
    F.sous("Paramètres retenus")
    lignes = []
    if poids_value:
        lignes.append(["Poids des métriques Value",
                       " ; ".join(f"{k} {_pct(v, 0)}" for k, v in poids_value.items())])
    if betas:
        lignes.append(["β des facteurs", " ; ".join(f"{k} {_pct(v, 0)}" for k, v in betas.items())])
    if filtre_liquidite:
        lignes.append(["Filtre de liquidité du pipeline", filtre_liquidite])
    if lignes:
        F.tableau(["Paramètre", "Valeur"], lignes, [4.5, 11.5])
    else:
        F.p("Paramètres par défaut de l'application.")

    # 2. Facteurs
    F.section("Calcul des cinq facteurs")
    F.p("Chaque métrique est rapportée à son maximum sur l'univers (F = Σ w·m / max m) ; pour la "
        "volatilité, F = min σ / σ. Un score de 1 désigne le meilleur titre sur la métrique.")
    defs = {
        "Value": "Cinq métriques par action rapportées au cours moyen de la période : B/P, E/P, "
                 "FCF/P, CA/P, EBIT/P.",
        "Momentum": "Rendement quotidien moyen sur la plage de dates retenue.",
        "Volatilité": "Écart-type des rendements quotidiens sur la fenêtre retenue (score inversé).",
        "Dividende": "Rendement du dividende : dividende par action de l'exercice / cours moyen.",
        "Liquidité": "Montant moyen échangé par séance, en FCFA.",
    }
    for nom in ORDRE:
        F.sous(nom)
        F.p(defs[nom])
        df = factor_results.get(nom)
        sc = _score_col(df, nom)
        if sc is None or sc.empty:
            F.p("Facteur non calculé.")
            continue
        per = ""
        if "Période" in df.columns and len(df):
            per = f" ; période : {df['Période'].iloc[0]}"
        F.p(f"{len(sc)} titres scorés{per}. Dix premiers titres :")
        extra_nom, extra_fmt = None, None
        for col, fmt in (("Dividend Yield", _pct), ("σ annualisée", _pct),
                         ("Volume moyen", _mil), ("Cours moyen", _mil)):
            if col in df.columns:
                extra_nom, extra_fmt = col, fmt
                break
        ent = ["Rang", "Ticker", "Secteur", "Score"] + ([extra_nom] if extra_nom else [])
        lig = []
        for i, (t, v) in enumerate(sc.head(10).items(), 1):
            l = [i, t, secteur(t), _num(v)]
            if extra_nom:
                l.append(extra_fmt(pd.to_numeric(df.loc[t, extra_nom], errors="coerce")))
            lig.append(l)
        F.tableau(ent, lig, [1.2, 2, 6, 2.4] + ([3] if extra_nom else []),
                  droite=(0, 3, 4))

    # 3. Indice MF
    F.section("Indice multifactoriel")
    F.p("MF = Σ β<sub>i</sub> · F<sub>i</sub>, avec Σ β<sub>i</sub> = 1. Un facteur non calculé "
        "pour un titre compte pour 0.")
    if mf is None:
        F.p("Indice MF non calculé.")
    else:
        F.p(f"{len(mf)} titres classés. Vingt premiers titres :")
        lig = []
        for i, (t, v) in enumerate(mf.head(20).items(), 1):
            cov = sum(1 for f in faits if (s := _score_col(factor_results[f], f)) is not None
                      and t in s.index)
            dans = "oui" if pw_ok and t in pw.index else "non"
            lig.append([i, t, secteur(t), _num(v), f"{cov}/5", dans])
        F.tableau(["Rang", "Ticker", "Secteur", "Score MF", "Facteurs", "Retenu"],
                  lig, [1.2, 2, 6, 2.3, 1.8, 1.7], droite=(0, 3))

    # 4. Portefeuille cible
    F.section("Portefeuille cible")
    if not pw_ok:
        F.p("Portefeuille non construit : lancer le pipeline dans l'onglet Portefeuille.")
    else:
        F.p(f"{len(pw)} titres retenus après les filtres du pipeline, pondérés par rang MF "
            f"(α = (n - r + 1) / [n(n+1)/2]) ou par optimisation selon le paramétrage. "
            f"Somme des poids : {_num(pw.sum(), 4)}.")
        F.sous("Allocation")
        lig = []
        for i, (t, w) in enumerate(pw.items(), 1):
            ch = charia_results.get(t) or {}
            lab = "compatible" if ch.get("compatible") else ("exclu" if ch.get("excluded") else
                                                            ("non conforme" if ch else "-"))
            lig.append([i, t, secteur(t), _num(mf.get(t, np.nan)) if mf is not None else "-",
                        _pct(w), lab])
        F.tableau(["N°", "Ticker", "Secteur", "Score MF", "Poids", "Charia"],
                  lig, [1, 2, 5.6, 2.2, 1.9, 2.5], droite=(0, 3, 4))
        F.sous("Répartition sectorielle")
        rep = pw.groupby(lambda t: secteur(t)).agg(["sum", "count"]).sort_values("sum", ascending=False)
        F.tableau(["Secteur", "Nombre de titres", "Poids"],
                  [[s, int(r["count"]), _pct(r["sum"])] for s, r in rep.iterrows()],
                  [8, 4, 4], droite=(1, 2))
        hhi = float((rep["sum"] ** 2).sum())
        F.p(f"Indice de Herfindahl sectoriel : {_num(hhi, 3)} (1 = un seul secteur ; "
            f"{_num(1 / len(rep), 3)} = répartition égale entre les {len(rep)} secteurs présents).")

    # 5. Charia
    F.section("Portefeuille Charia")
    if not charia_results:
        F.p("Screening Charia non disponible : charger le modèle de screening ou les états "
            "financiers dans l'onglet Portefeuille.")
    else:
        excl = [t for t, r in charia_results.items() if r and r.get("excluded")]
        insuf = [t for t, r in charia_results.items() if r and r.get("donnees_manquantes")]
        F.p("Un titre est compatible s'il satisfait au moins 3 des 4 standards (FTSE, DJIM, S&amp;P, "
            "Malaysia), après exclusion des banques conventionnelles, de STBC, LNBB et SLBC et des "
            "sociétés dont les revenus illicites dépassent 5% du chiffre d'affaires.")
        F.chiffres([("Titres examinés", str(len(charia_results))), ("Compatibles", str(len(compat))),
                    ("Exclus d'office", str(len(excl))), ("Données insuffisantes", str(len(insuf)))])
        if pw_ok and mf is not None:
            dedans = [t for t in pw.index if t in compat]
            if dedans:
                w_ch = _rang_poids(mf.reindex(dedans).dropna())
                F.p(f"{len(w_ch)} titres du portefeuille cible sont compatibles ; poids recalculés "
                    f"par rang MF :")
                lig = []
                for i, (t, w) in enumerate(w_ch.items(), 1):
                    stds = (charia_results.get(t) or {}).get("standards", {})
                    ok = "/".join(k for k, v in stds.items() if (v or {}).get("pass")) or "-"
                    lig.append([i, t, secteur(t), ok, _pct(w)])
                F.tableau(["N°", "Ticker", "Secteur", "Standards satisfaits", "Poids"],
                          lig, [1, 2, 5.5, 5, 2], droite=(0, 4))
            else:
                F.p("Aucun titre du portefeuille cible n'est compatible.")
        F.p("Titres compatibles de l'univers : " + (", ".join(sorted(compat)) or "aucun") + ".")

    # 6. Valorisation
    if valorisations:
        F.section("Valorisation fondamentale")
        F.p("Valeurs calculées par le moteur commun de valorisation (PER, P/B, dividendes, DCF ou "
            "P/B justifié pour les banques), classées par potentiel décroissant.")
        rows = []
        for t, r in valorisations.items():
            pot = getattr(r, "potentiel", None)
            rows.append((t, getattr(r, "cours", None), getattr(r, "valeur", None),
                         pot if pot is not None else -np.inf))
        rows.sort(key=lambda x: x[3], reverse=True)
        F.tableau(["Ticker", "Secteur", "Cours", "Valeur fondamentale", "Potentiel", "Retenu"],
                  [[t, secteur(t), _mil(c or np.nan), _mil(v) if v else "Indéterminable",
                    _pct(p, 1) if np.isfinite(p) else "-",
                    "oui" if pw_ok and t in pw.index else "non"] for t, c, v, p in rows],
                  [1.8, 5, 2, 3, 2, 1.6], droite=(2, 3, 4))
        if any(not getattr(r, "reglages_standards", True) for r in valorisations.values()):
            F.nb(["Valeurs calculées avec des réglages non standards."])

    # 7. Backtesting
    if backtest and backtest.get("metrics"):
        F.section("Backtesting")
        perf = backtest.get("perf")
        if perf is not None and len(perf):
            F.p(f"Simulation du {pd.to_datetime(perf.index.min()).strftime('%d/%m/%Y')} au "
                f"{pd.to_datetime(perf.index.max()).strftime('%d/%m/%Y')}, rebalancement "
                f"trimestriel.")
        mets = backtest["metrics"]
        series = list(mets.keys())
        cles = ["Rendement total", "CAGR", "Volatilité annuelle", "Ratio de Sharpe",
                "Max Drawdown", "Alpha annualisé", "Beta"]
        lig = [[k] + [str(mets[s].get(k, "-")).replace(".", ",") for s in series] for k in cles
               if any(k in mets[s] for s in series)]
        F.tableau(["Indicateur"] + series, lig, [4] + [3.5] * len(series),
                  droite=tuple(range(1, len(series) + 1)))
        F.nb(["Les scores factoriels actuels sont appliqués à chaque date passée : ces "
              "performances sont indicatives et ne constituent pas une performance historique de "
              "la stratégie."])

    # 8. Corrélations
    if corr_mat is not None and pw_ok:
        F.section("Corrélations et diversification")
        tick = [t for t in pw.index if t in corr_mat.index]
        if len(tick) >= 2:
            sub = corr_mat.loc[tick, tick].values
            moy = float(np.nanmean(sub[np.triu_indices(len(tick), 1)]))
            univ = corr_mat.values
            moy_u = float(np.nanmean(univ[np.triu_indices(len(univ), 1)]))
            F.tirets([f"Corrélation moyenne entre les titres du portefeuille : {_num(moy, 3)} "
                      f"(univers : {_num(moy_u, 3)}) ;",
                      f"Titres du portefeuille couverts par la matrice : {len(tick)} sur {len(pw)}."])
        if clusters is not None:
            try:
                cl = pd.Series(clusters)
                cl_p = cl.reindex(pw.index).dropna()
                F.tirets([f"Groupes de titres corrélés dans l'univers : {cl.nunique()} ; "
                          f"représentés dans le portefeuille : {cl_p.nunique()}."])
            except Exception:
                pass

    F.st.append(Paragraph("FIN", S["fin"]))

    buf = io.BytesIO()
    doc = _Doc(buf, pagesize=A4, leftMargin=2.5 * cm, rightMargin=2.5 * cm,
               topMargin=3.7 * cm, bottomMargin=2.9 * cm,
               title="Rapport de résultats - Stratégie multifactorielle BRVM", author="CGF Gestion")
    fr = Frame(2.5 * cm, 2.9 * cm, A4[0] - 5 * cm, A4[1] - 6.6 * cm, id="f",
               leftPadding=0, rightPadding=0)
    doc.addPageTemplates([PageTemplate("p", [fr], onPage=_decor)])
    doc.multiBuild(F.st)
    return buf.getvalue()
