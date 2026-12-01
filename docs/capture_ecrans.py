"""Capture annotée de l'application SMF pour le mode opératoire.

Pour chaque étape : capture PNG d'un conteneur (zone principale ou sidebar)
+ positions (en pixels de la capture) des éléments à repérer par un numéro.
Sortie : docs/captures/<etape>.png et docs/captures/reperes.json
Prérequis : application lancée en local (streamlit run app.py --server.port 8599), Playwright.
"""
import json, os, time
from playwright.sync_api import sync_playwright

SMF = os.environ.get("SMF_XLSX", "Base_de_donnees_SMF.xlsx")   # chemin de la base à charger
OUT = os.path.join(os.path.dirname(os.path.abspath(__file__)), "captures") + os.sep
os.makedirs(OUT, exist_ok=True)
SCALE = 1.25
REP = {}
MAIN = '[data-testid="stMainBlockContainer"]'
SIDE = '[data-testid="stSidebarContent"]'


def idle(pg, t=2.0, maxw=600):
    time.sleep(1.0)
    t0 = time.time()
    while time.time() - t0 < maxw:
        if pg.locator('[data-testid="stStatusWidget"]').count() == 0:
            break
        time.sleep(0.5)
    time.sleep(t)


def vis(loc):
    for i in range(loc.count()):
        e = loc.nth(i)
        if e.is_visible():
            return e
    return None


def find(pg, scope, spec):
    """spec : ('text', 'libellé') | ('button', 'libellé') | ('widget', testid, 'libellé') | ('css', sel)"""
    root = pg.locator(scope)
    kind = spec[0]
    if kind == "text":
        return vis(root.get_by_text(spec[1], exact=False))
    if kind == "button":
        return vis(root.get_by_role("button", name=spec[1]))
    if kind == "widget":
        return vis(root.locator(f'[data-testid="{spec[1]}"]').filter(has_text=spec[2]))
    if kind == "css":
        return vis(root.locator(spec[1]))
    if kind == "tab":
        return vis(pg.get_by_role("tab", name=spec[1]))


def shot(pg, name, scope, reperes):
    """reperes : liste de spec ; l'ordre donne les numéros 1, 2, 3..."""
    cont = pg.locator(scope)
    cb = cont.bounding_box()
    out = []
    for n, spec in enumerate(reperes, 1):
        e = find(pg, scope if spec[0] != "tab" else "body", spec)
        if e is None:
            print(f"  !! repère {n} introuvable dans {name}: {spec}")
            out.append(None)
            continue
        b = e.bounding_box()
        out.append([round((b["x"] - cb["x"]) * SCALE), round((b["y"] - cb["y"]) * SCALE),
                    round(b["width"] * SCALE), round(b["height"] * SCALE)])
    cont.screenshot(path=OUT + name + ".png")
    REP[name] = out
    print("ok", name, sum(1 for o in out if o), "/", len(out))


def tab(pg, label):
    pg.get_by_role("tab", name=label).click()
    idle(pg, 1)


def click(pg, label, t=2):
    vis(pg.get_by_role("button", name=label)).click()
    idle(pg, t)


def hide(pg):
    pg.add_style_tag(content='header[data-testid="stHeader"]{display:none!important}'
                             '[data-testid="stToolbar"]{display:none!important}')


with sync_playwright() as p:
    b = p.chromium.launch()
    pg = b.new_page(viewport={"width": 1500, "height": 8000}, device_scale_factor=SCALE)
    pg.goto("http://localhost:8599")
    pg.wait_for_selector(SIDE, timeout=90000)
    idle(pg, 4)
    hide(pg)

    # ── 1. Chargement ────────────────────────────────────────────
    shot(pg, "s01_sidebar_vide", SIDE, [("widget", "stFileUploader", "Base_de")])
    pg.locator(SIDE + " input[type=file]").first.set_input_files(SMF)
    idle(pg, 4)
    hide(pg)
    shot(pg, "s02_sidebar_parametres", SIDE, [
        ("widget", "stFileUploader", "Base_de"),
        ("text", "titres chargés"),
        ("widget", "stSelectbox", "Année fondamentaux"),
        ("widget", "stDateInput", "Date ref"),
        ("widget", "stSlider", "Value"),
        ("text", "Σβ ="),
        ("button", "Égaliser"),
    ])

    # ── 2. Facteurs ──────────────────────────────────────────────
    tab(pg, "💰 Value")
    shot(pg, "s10_value_param", MAIN, [
        ("tab", "💰 Value"),
        ("widget", "stDateInput", "Date début"),
        ("widget", "stNumberInput", "B/P"),
        ("text", "Somme des poids"),
        ("button", "Calculer le Facteur Value"),
    ])
    click(pg, "⚙️ Calculer le Facteur Value")
    shot(pg, "s11_value_res", MAIN, [
        ("text", "titres scorés"),
        ("widget", "stMetric", "Titres scorés"),
        ("css", '[data-testid="stPlotlyChart"]'),
        ("css", '[data-testid="stDataFrame"]'),
        ("button", "Exporter Value"),
    ])

    tab(pg, "🚀 Momentum")
    shot(pg, "s12_momentum_param", MAIN, [
        ("widget", "stDateInput", "Date début"),
        ("text", "jours trading"),
        ("widget", "stNumberInput", "Journalier"),
        ("button", "Calculer le Momentum"),
    ])
    click(pg, "⚙️ Calculer le Momentum")
    shot(pg, "s13_momentum_res", MAIN, [("text", "titres scorés")])

    tab(pg, "📉 Volatilité")
    click(pg, "⚙️ Calculer la Volatilité")
    shot(pg, "s14_volatilite", MAIN, [
        ("widget", "stSlider", "Fenêtre (jours de trading)"),
        ("button", "Calculer la Volatilité"),
        ("text", "titres scorés"),
    ])

    tab(pg, "💸 Dividende")
    click(pg, "⚙️ Calculer le Dividende")
    shot(pg, "s15_dividende", MAIN, [
        ("widget", "stSelectbox", "Année du dividende"),
        ("widget", "stDateInput", "Cours moyen — Date début"),
        ("button", "Calculer le Dividende"),
    ])

    tab(pg, "💧 Liquidité")
    click(pg, "⚙️ Calculer la Liquidité")
    shot(pg, "s16_liquidite", MAIN, [
        ("widget", "stDateInput", "Date début"),
        ("button", "Calculer la Liquidité"),
    ])

    # ── 3. Indice MF ─────────────────────────────────────────────
    tab(pg, "🔢 Indice MF")
    click(pg, "🔢 Calculer l'Indice MF")
    pg.get_by_text("🔍 Diagnostic — pourquoi un titre n'apparaît pas").click()
    idle(pg, 1)
    shot(pg, "s20_mf", MAIN, [
        ("text", "Facteurs calculés"),
        ("widget", "stRadio", "Manuel"),
        ("widget", "stCheckbox", "Renormaliser"),
        ("button", "Calculer l'Indice MF"),
        ("css", '[data-testid="stExpander"]'),
    ])
    pg.get_by_text("🤖 Automatique").click()
    idle(pg, 1)
    shot(pg, "s21_mf_auto", MAIN, [
        ("widget", "stRadio", "OLS"),
        ("widget", "stDateInput", "Début features"),
        ("widget", "stDateInput", "Début cible"),
        ("widget", "stCheckbox", "Appliquer β"),
        ("button", "Lancer la régression OLS"),
    ])
    pg.get_by_text("🎛️ Manuel").click()
    idle(pg, 1)

    # ── 4. Portefeuille ──────────────────────────────────────────
    tab(pg, "📂 Portefeuille")
    th = pg.locator('[data-testid="stSlider"]').filter(has_text="Volume moyen").locator('[tabindex="0"]').first
    th.focus()
    th.press("Home")
    idle(pg, 1)
    shot(pg, "s30_ptf_param", MAIN, [
        ("widget", "stRadio", "Optimisation automatique"),
        ("widget", "stSlider", "Volume moyen"),
        ("widget", "stSlider", "Garder le top"),
        ("widget", "stSlider", "Corrélation max entre titres"),
        ("widget", "stCheckbox", "Markowitz"),
        ("widget", "stCheckbox", "Contrainte sectorielle"),
        ("widget", "stFileUploader", "États financiers"),
        ("widget", "stFileUploader", "Screening Charia"),
        ("button", "Lancer le pipeline"),
    ])
    click(pg, "🚀 Lancer le pipeline", 3)
    shot(pg, "s31_ptf_res", MAIN, [
        ("text", "titres retenus"),
        ("text", "Trace du pipeline"),
        ("text", "Répartition du portefeuille"),
        ("text", "Table d'allocation complète"),
        ("text", "Allocation Charia Compatible"),
    ])
    pg.get_by_text("🖐️ Sélection manuelle des titres").click()
    idle(pg, 1)
    shot(pg, "s32_ptf_manuel", MAIN, [
        ("widget", "stRadio", "Sélection manuelle"),
        ("widget", "stMultiSelect", "Titres à inclure"),
        ("button", "Construire le portefeuille"),
    ])
    pg.get_by_text("🤖 Optimisation automatique (pipeline de filtres)").click()
    idle(pg, 1)

    # ── 5. Valorisation ──────────────────────────────────────────
    tab(pg, "📈 Valorisation")
    shot(pg, "s40_valo_param", MAIN, [
        ("widget", "stMetric", "Sociétés"),
        ("widget", "stDateInput", "Date d'arrêté"),
        ("widget", "stNumberInput", "Prime de risque"),
        ("widget", "stNumberInput", "Croissance perpétuelle"),
        ("text", "Ajustement des bêtas"),
        ("text", "Pondérations des méthodes"),
        ("widget", "stMultiSelect", "Titres à valoriser"),
        ("button", "Calculer les valeurs fondamentales"),
    ])
    click(pg, "📈 Calculer les valeurs fondamentales", 3)
    shot(pg, "s41_valo_res", MAIN, [
        ("text", "Synthèse — valeurs fondamentales"),
        ("css", '[data-testid="stPlotlyChart"]'),
        ("text", "Détail par titre"),
    ])

    # ── 6. Backtesting / Corrélations / Données ─────────────────
    tab(pg, "📊 Backtesting")
    click(pg, "🚀 Lancer le backtesting", 3)
    shot(pg, "s50_backtest", MAIN, [
        ("widget", "stDateInput", "Date de début"),
        ("button", "Lancer le backtesting"),
        ("text", "Métriques de performance"),
        ("text", "Performance cumulée"),
        ("button", "Exporter le backtesting"),
    ])
    tab(pg, "🔗 Corrélations & Diversification")
    click(pg, "🔗 Calculer les analyses", 3)
    shot(pg, "s60_correlations", MAIN, [
        ("widget", "stSlider", "Fenêtre corrélations"),
        ("widget", "stSlider", "Seuil clustering"),
        ("widget", "stDateInput", "Début perf"),
        ("button", "Calculer les analyses"),
    ])
    tab(pg, "ℹ️ Données")
    shot(pg, "s70_donnees", MAIN, [("tab", "📈 Cours historiques")])

    # ── 7. Rapports ──────────────────────────────────────────────
    for e in ["⚙️ Paramètres de la présentation", "✍️ Commentaires analytiques"]:
        pg.get_by_text(e).click()
        idle(pg, 1)
    click(pg, "📋 Générer le rapport PDF", 3)
    click(pg, "📊 Générer la présentation", 3)
    shot(pg, "s80_sidebar_rapports", SIDE, [
        ("text", "Manuel de procédure"),
        ("button", "Générer le rapport PDF"),
        ("text", "Paramètres de la présentation"),
        ("text", "Commentaires analytiques"),
        ("button", "Générer la présentation"),
        ("button", "Télécharger la présentation"),
    ])
    b.close()

json.dump(REP, open(OUT + "reperes.json", "w"), indent=1)
print("reperes ->", OUT + "reperes.json")
