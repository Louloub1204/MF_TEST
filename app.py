import streamlit as st
import pandas as pd
import numpy as np
import plotly.graph_objects as go
import io
import json
import os
import datetime
import warnings
from scipy.optimize import minimize
from scipy.cluster.hierarchy import linkage, fcluster
from scipy.spatial.distance import squareform
try:
    from sklearn.ensemble import RandomForestRegressor, GradientBoostingRegressor
    from sklearn.preprocessing import StandardScaler
    ML_AVAILABLE = True
except ImportError:
    ML_AVAILABLE = False

# Assure que le dossier du script est dans sys.path
# (nécessaire sur Streamlit Cloud où le CWD peut différer)
import sys, os
_APP_DIR = os.path.dirname(os.path.abspath(__file__))
if _APP_DIR not in sys.path:
    sys.path.insert(0, _APP_DIR)

try:
    from github_storage import (save_smf_data, load_smf_data,
                                 save_financial_db_github, load_financial_db_github,
                                 save_charia_results, load_charia_results,
                                 is_github_configured, save_text, load_text,
                                 smf_complet)
    GITHUB_STORAGE = True
except ImportError:
    GITHUB_STORAGE = False

from rapport_resultats import build_rapport_resultats

try:
    from ppt_report import build_ppt_report, TITRES_SLIDES
    PPT_AVAILABLE = True
except ImportError:
    PPT_AVAILABLE = False
    TITRES_SLIDES = {}

try:
    from charia_screening import (parse_screening_file as parse_charia,
                                   screen_all_from_fin_data,
                                   get_charia_label,
                                   get_charia_compatible_tickers)
    CHARIA_AVAILABLE = True
except ImportError:
    CHARIA_AVAILABLE = False

try:
    from fs_parser import (parse_financial_file, merge_financial_data,
                           save_financial_db, load_financial_db,
                           validate_and_fix_units)
    from valuation_models import (valuation_pe, valuation_pb, valuation_ddm,
                                   valuation_dcf, combined_price, compute_beta,
                                   calibrate_params)
    VALUATION_AVAILABLE = True
except ImportError as _e:
    VALUATION_AVAILABLE = False
    _VALUATION_ERROR = str(_e)
try:
    import valorisation_commune as vc     # moteur commun aux applications SMF et Fiches de valeur
    MOTEUR_COMMUN = True
except ImportError as _e:
    MOTEUR_COMMUN = False
    _MOTEUR_ERROR = str(_e)
warnings.filterwarnings("ignore")

st.set_page_config(page_title="CGF Gestion · SMF BRVM", page_icon="📊",
                   layout="wide", initial_sidebar_state="expanded")

st.markdown("""
<style>
@import url('https://fonts.googleapis.com/css2?family=Syne:wght@400;600;700;800&family=JetBrains+Mono:wght@300;400;500&display=swap');
:root{--bg:#0b0f1a;--surface:#111827;--card:#161d2e;--border:#1e2d45;
      --accent:#3b82f6;--accent2:#06b6d4;--gold:#f59e0b;--green:#10b981;
      --red:#ef4444;--text:#e2e8f0;--muted:#64748b;}
html,body,[class*="css"]{background:var(--bg);color:var(--text);font-family:'JetBrains Mono',monospace;}
[data-testid="stSidebar"]{background:var(--surface)!important;border-right:1px solid var(--border);}
h1,h2,h3{font-family:'Syne',sans-serif!important;}
[data-testid="metric-container"]{background:var(--card);border:1px solid var(--border);border-radius:8px;padding:16px;}
[data-testid="metric-container"] label{color:var(--muted)!important;font-size:11px!important;text-transform:uppercase;}
[data-testid="metric-container"] [data-testid="stMetricValue"]{color:var(--accent)!important;font-family:'JetBrains Mono'!important;}
.stButton>button{background:var(--accent)!important;color:white!important;border:none!important;border-radius:6px!important;transition:all .2s;}
.stButton>button:hover{background:var(--accent2)!important;transform:translateY(-1px);}
.stTabs [data-baseweb="tab-list"]{background:var(--surface);border-bottom:1px solid var(--border);}
.stTabs [data-baseweb="tab"]{color:var(--muted)!important;font-family:'JetBrains Mono'!important;font-size:13px;padding:10px 18px;}
.stTabs [aria-selected="true"]{color:var(--accent)!important;border-bottom:2px solid var(--accent)!important;}
.stInfo{background:rgba(59,130,246,.1)!important;border-left:3px solid var(--accent)!important;}
.stSuccess{background:rgba(16,185,129,.1)!important;border-left:3px solid var(--green)!important;}
.stWarning{background:rgba(245,158,11,.1)!important;border-left:3px solid var(--gold)!important;}
hr{border-color:var(--border)!important;}
.pill{display:inline-block;padding:2px 10px;border-radius:20px;font-size:11px;font-weight:600;
      letter-spacing:.08em;text-transform:uppercase;background:rgba(59,130,246,.15);
      color:var(--accent);border:1px solid rgba(59,130,246,.3);margin-bottom:8px;}
.sh{font-family:'Syne',sans-serif;font-size:22px;font-weight:700;color:#e2e8f0;margin:0 0 4px 0;}
.ss{font-family:'JetBrains Mono',monospace;font-size:12px;color:#64748b;margin-bottom:20px;}
.fbox{background:#0d1526;border:1px solid #1e3a5f;border-radius:8px;padding:14px 18px;
      margin:10px 0;font-family:'JetBrains Mono',monospace;font-size:13px;color:#93c5fd;}
</style>
""", unsafe_allow_html=True)

# ─── CONSTANTS ────────────────────────────────────────────────
BENCH_COLS = ['Unnamed: 0','ANNEE','JOUR','Unnamed: 62','.BRVMCI','BRVM30',
              'BRVM PREST','BRVM-PRINC','BRVM-C TR','BRVM-CB','BRVM-CD',
              'BRVM-ENER','BRVM-SFIN','BRVM-SPUB']

# ─── DATA LOADING ─────────────────────────────────────────────
@st.cache_data
def load_data(uploaded_bytes):
    xl = pd.ExcelFile(io.BytesIO(uploaded_bytes))

    # COURS
    cours_raw = pd.read_excel(xl, sheet_name="Cours")
    cours = cours_raw.drop(columns=[c for c in BENCH_COLS if c in cours_raw.columns], errors='ignore')
    cours['Date'] = pd.to_datetime(cours['Date'], errors='coerce')
    cours = cours.dropna(subset=['Date']).set_index('Date').sort_index()
    tickers = [c for c in cours.columns]

    # VOLUMES
    vol_raw = pd.read_excel(xl, sheet_name="Volume moyen")
    vol_raw['Date'] = pd.to_datetime(vol_raw['Date'], errors='coerce')
    vol = vol_raw.dropna(subset=['Date']).set_index('Date').sort_index()
    # Keep only ticker columns that are numeric (exclude formula/text columns)
    vol_ticker_cols = [c for c in tickers if c in vol.columns]
    vol = vol[vol_ticker_cols].apply(pd.to_numeric, errors='coerce')

    # DIVIDENDES
    div_raw = pd.read_excel(xl, sheet_name="Historique_dividende")
    div = div_raw[['Date'] + [c for c in tickers if c in div_raw.columns]].copy()
    div = div.dropna(subset=['Date'])
    div['Date'] = div['Date'].astype(int)

    # MOYENNE COURS
    moy_raw = pd.read_excel(xl, sheet_name="Moyenne_cours")
    moy = moy_raw[['Date'] + [c for c in tickers if c in moy_raw.columns]].copy()
    moy = moy.dropna(subset=['Date'])
    moy['Date'] = moy['Date'].astype(int)

    # NB TITRES
    # Structure réelle (header=None) :
    #   Ligne 0 : [NaN, 'Date', 'CABC', 'FTSC', ...]
    #   Ligne 1 : [NaN, 'Titres flottants', val, val, ...]
    #   Ligne 2 : [NaN, 'Nombre de titres', val, val, ...]
    nb_raw = pd.read_excel(xl, sheet_name="Nb_titres", header=None)
    nb_titres, nb_flottant = {}, {}
    nb_ticker_col = {}
    for col_idx in range(2, nb_raw.shape[1]):
        val = nb_raw.iloc[0, col_idx]
        if pd.notna(val):
            nb_ticker_col[str(val).strip()] = col_idx
    for row_idx in range(1, nb_raw.shape[0]):
        label = str(nb_raw.iloc[row_idx, 1]).strip().lower()
        for t, col_idx in nb_ticker_col.items():
            v = nb_raw.iloc[row_idx, col_idx]
            try:
                v = float(v)
                if not np.isnan(v) and v > 0:
                    if 'flottant' in label:
                        nb_flottant[t] = v
                    elif 'nombre' in label:
                        nb_titres[t] = v
            except (TypeError, ValueError):
                pass

    # TABLEAU DE BORD (fondamentaux)
    # Structure réelle (header=None) :
    #   Ligne 0 : [NaN, 1000000, 'CABC', 'FTSC', ...]  ← tickers col 2+
    #   Col 1   : années (2019..2024) ou NaN
    #   Col 2   : label métrique ('CAPITAUX PROPRES') ou valeur numérique
    #   Lignes label : col1=NaN, col2='CAPITAUX PROPRES'
    #   Lignes data  : col1=année, col2+=valeurs par ticker
    tb_raw = pd.read_excel(xl, sheet_name="Tableau de bord", header=None)

    ticker_col = {}
    for col_idx in range(2, tb_raw.shape[1]):
        val = tb_raw.iloc[0, col_idx]
        if pd.notna(val) and str(val).strip() not in ["nan", ""]:
            ticker_col[str(val).strip()] = col_idx

    def extract_metric(label_keyword):
        result = {}
        in_block = False
        for row_idx in range(1, tb_raw.shape[0]):
            cell2 = str(tb_raw.iloc[row_idx, 2]).strip().upper()
            cell1 = tb_raw.iloc[row_idx, 1]

            # Détection du label de la métrique
            if label_keyword.upper() in cell2 and pd.isna(cell1):
                in_block = True
                continue

            if in_block:
                try:
                    year = int(float(cell1)) if pd.notna(cell1) else None
                except (ValueError, TypeError):
                    year = None

                if year is None:
                    # Ligne de tickers répétée (ex: row avec 'CABC','FTSC'...) → ignorer
                    if cell2 in ticker_col:
                        continue
                    # Nouveau label métrique → fin du bloc
                    if pd.isna(cell1) and cell2 not in ["NAN", ""]:
                        break
                    continue

                # Lire les valeurs pour chaque ticker (col 2+ de tb_raw)
                for t, col_idx in ticker_col.items():
                    if col_idx < tb_raw.shape[1]:
                        v = tb_raw.iloc[row_idx, col_idx]
                        try:
                            v = float(v)
                            if not np.isnan(v):
                                result.setdefault(t, {})[year] = v
                        except (TypeError, ValueError):
                            pass
        return result

    # Années disponibles dans les fondamentaux (exclut valeurs parasites > 9999)
    fundamental_years = sorted(
        {y for metric in [
            extract_metric("CAPITAUX PROPRES"),
            extract_metric("RESULTAT NET"),
        ] for t_data in metric.values() for y in t_data.keys()
         if isinstance(y, int) and 1990 <= y <= 2100},
        reverse=True
    )

    return {
        "cours": cours, "volumes": vol, "dividendes": div,
        "moyenne_cours": moy, "nb_titres": nb_titres, "nb_flottant": nb_flottant,
        "tickers": tickers,
        "fundamental_years": fundamental_years,
        "capitaux_propres": extract_metric("CAPITAUX PROPRES"),
        "resultat_net":     extract_metric("RESULTAT NET"),
        "flux_treso":       extract_metric("FLUX DE TRESORERIE"),
        "chiffre_affaires": extract_metric("CHIFFRE D'AFFAIRES"),
        "resultat_expl":    extract_metric("RESULTAT D'EXPLOITATION"),
    }

# ─── NORMALISATION HELPER ─────────────────────────────────────
# Note technique : F_i(t,T) = Σ w_ij * m_ij(t,T) / max_{E_t}(m_ij(t,T))
# La division est inconditionnelle — max peut être négatif (ex: rendements tous négatifs).
# Seul cas exclu : max == 0 exactement (division par zéro).
# Volatilité (cas inversé) : F_i = Σ w_ij * min_{E_t}(m_ij) / m_ij(t,T)

def _normalise_standard(col: pd.Series) -> pd.Series:
    """m_ij / max_{E_t}(m_ij)  — formule générale de la note technique."""
    col = col.replace([np.inf, -np.inf], np.nan)
    mx  = col.max()
    if pd.isna(mx) or mx == 0:
        return pd.Series(np.nan, index=col.index)
    return col / mx

def _normalise_volatility(col: pd.Series) -> pd.Series:
    """min_{E_t}(m_ij) / m_ij  — formule inversée pour la volatilité."""
    col = col.replace([np.inf, -np.inf], np.nan)
    mn  = col.min()
    if pd.isna(mn):
        return pd.Series(np.nan, index=col.index)
    # avoid division by zero for any individual m_ij == 0
    return (mn / col.replace(0, np.nan))

# ─── FACTOR FUNCTIONS ─────────────────────────────────────────

def compute_value_factor(data, year, weights, date_start=None, date_end=None):
    """
    F_value(t,T) = Σ w_j * m_j(t,T) / max_{E_t}(m_j(t,T))

    Métriques (toutes exprimées par action, divisées par le cours moyen) :

      1. B/P  = (Capitaux propres / Nb titres) / Cours moyen      [Book-to-Price]
                 → plus élevé = plus sous-évalué  ✓ déjà dans le bon sens

      2. E/P  = (Résultat net / Nb titres) / Cours moyen          [Earnings-to-Price]
                 → inverse de P/E : score élevé = titre bon marché ✓

      3. FCF/P  = (Flux nets trésorerie / Nb titres) / Cours moyen [FCF yield]

      4. CA/P   = (Chiffre d'affaires / Nb titres) / Cours moyen   [Sales yield]

      5. EBIT/P = (Résultat d'exploitation / Nb titres) / Cours moyen
                  → proxy de EV/EBIT inversé, rapporté au cours unitaire

    Le cours moyen est calculé sur la plage [date_start, date_end] à partir
    des cours journaliers (feuille Cours), ou sur l'année calendaire si non fournie.
    """
    nb = data["nb_titres"]

    # ── 1. Cours moyen sur la plage de dates choisie ──────────────
    cours = data["cours"].apply(pd.to_numeric, errors="coerce")
    if date_start is not None and date_end is not None:
        mask = (cours.index >= pd.to_datetime(date_start)) & \
               (cours.index <= pd.to_datetime(date_end))
        cours_period = cours.loc[mask]
        period_label = f"{date_start} → {date_end}"
    else:
        # fallback : année calendaire
        cours_period = cours[cours.index.year == year]
        period_label = str(year)

    if cours_period.empty:
        return None

    cours_moy = cours_period.mean(numeric_only=True)  # Series : ticker → cours moyen

    # ── 2. Fondamentaux annuels (année sélectionnée) ───────────────
    detail = {}
    for t in data["tickers"]:
        if t not in nb or nb[t] <= 0:
            continue
        cm = cours_moy.get(t, np.nan)
        if pd.isna(cm) or cm <= 0:
            continue

        n   = nb[t]                                               # nombre de titres
        cp  = data["capitaux_propres"].get(t, {}).get(year, np.nan)
        rn  = data["resultat_net"].get(t, {}).get(year, np.nan)
        fcf = data["flux_treso"].get(t, {}).get(year, np.nan)
        ca  = data["chiffre_affaires"].get(t, {}).get(year, np.nan)
        rex = data["resultat_expl"].get(t, {}).get(year, np.nan)

        # Ratios par action / cours moyen
        bp_val   = (cp  / n) / cm if pd.notna(cp)  else np.nan   # B/P  = (CP/n) / cours
        ep_val   = (rn  / n) / cm if pd.notna(rn)  else np.nan   # E/P  = (RN/n) / cours
        fcfp     = (fcf / n) / cm if pd.notna(fcf) else np.nan   # FCF/P
        cap_val  = (ca  / n) / cm if pd.notna(ca)  else np.nan   # CA/P
        ebitp    = (rex / n) / cm if pd.notna(rex) else np.nan   # EBIT/P

        detail[t] = {
            "B/P  (CP/n÷cours)":    bp_val,
            "E/P  (RN/n÷cours)":    ep_val,
            "FCF/P (FCF/n÷cours)":  fcfp,
            "CA/P  (CA/n÷cours)":   cap_val,
            "EBIT/P (Rex/n÷cours)": ebitp,
            "Cours moyen":          cm,
            "Nb titres":            n,
        }

    if not detail:
        return None

    df = pd.DataFrame(detail).T
    # Force float — DataFrame.T depuis un dict mixte donne dtype=object
    for col in df.columns:
        df[col] = pd.to_numeric(df[col], errors="coerce")

    metrics = ["B/P  (CP/n÷cours)", "E/P  (RN/n÷cours)",
               "FCF/P (FCF/n÷cours)", "CA/P  (CA/n÷cours)",
               "EBIT/P (Rex/n÷cours)"]

    # Garder uniquement les titres qui ont AU MOINS une métrique valide
    has_any = df[metrics].notna().any(axis=1)
    df = df[has_any]
    if df.empty:
        return None

    # ── 3. Normalisation : m_ij / max_{E_t}(m_ij) ─────────────────
    norm_df = pd.DataFrame({m: _normalise_standard(df[m]) for m in metrics})

    # ── 4. Score pondéré F_value = Σ w_j * (m_j / max) ───────────
    score = sum(norm_df[m].fillna(0) * weights.get(m, 0) for m in metrics)

    res = pd.DataFrame({
        "Score Value":           score,
        **{m: df[m] for m in metrics},
        "Cours moyen":           df["Cours moyen"],
        "Période":               period_label,
    })
    # Exclure les titres avec score strictement nul (aucune métrique disponible)
    res = res[res["Score Value"] > 0].sort_values("Score Value", ascending=False)
    return res if not res.empty else None


def compute_momentum_factor(data, horizon_ranges, weights):
    """
    F_mom(t,T) = Σ w_h * rdt_moyen_h(t,T) / max_{E_t}(rdt_moyen_h)

    horizon_ranges : dict  {label: (date_start, date_end)}
    Pour chaque horizon activé, le rendement moyen journalier est calculé
    sur la plage [date_start, date_end] choisie par l'utilisateur.
    """
    returns = data["cours"].apply(pd.to_numeric, errors='coerce').pct_change().dropna(how='all')

    mom_cols = {}
    active_horizons = []

    for h, (d_start, d_end) in horizon_ranges.items():
        if d_start is None or d_end is None:
            continue
        try:
            sd = pd.to_datetime(d_start)
            ed = pd.to_datetime(d_end)
        except Exception:
            continue
        sub = returns[(returns.index >= sd) & (returns.index <= ed)]
        if sub.empty:
            continue
        rdt_moy = sub.mean(numeric_only=True).replace([np.inf, -np.inf], np.nan)
        mom_cols[h] = rdt_moy
        active_horizons.append(h)

    if not active_horizons:
        return None

    mom_df = pd.DataFrame(mom_cols)

    # Normalisation : m_ij / max_{E_t}(m_ij)
    norm_df = pd.DataFrame({h: _normalise_standard(mom_df[h]) for h in active_horizons})

    # Score pondéré — renormalise les poids sur les horizons actifs
    active_weights = {h: weights.get(h, 0) for h in active_horizons}
    w_sum = sum(active_weights.values())
    if w_sum > 0:
        active_weights = {h: w/w_sum for h, w in active_weights.items()}

    score = sum(norm_df[h].fillna(0) * active_weights[h] for h in active_horizons)

    res = pd.DataFrame({
        "Score Momentum": score,
        **{f"Rdt {h}": mom_df[h] for h in active_horizons},
    })
    return res.dropna(subset=["Score Momentum"]).sort_values("Score Momentum", ascending=False)


def compute_volatility_factor(data, end_date, window=252):
    """
    F_vol(t,T) = w * min_{E_t}(σ) / σ(T)
    Cas particulier inversé — titre le moins volatile reçoit le score le plus élevé.
    """
    returns = data["cours"].apply(pd.to_numeric, errors='coerce').pct_change().dropna(how='all')
    try:
        ed = pd.to_datetime(end_date)
    except Exception:
        ed = returns.index[-1]

    # m_ij = écart-type des rendements sur la fenêtre
    vol = returns[returns.index <= ed].tail(window).std(numeric_only=True).dropna()

    # F_vol = min_{E_t}(σ) / σ(T)  — w = 1 (métrique unique)
    score = _normalise_volatility(vol).replace([np.inf, -np.inf], np.nan).dropna()

    return pd.DataFrame({
        "Score Volatilité": score,
        "Écart-type σ":     vol,
        "σ annualisée":     vol * np.sqrt(252),
    }).sort_values("Score Volatilité", ascending=False)


def compute_dividend_factor(data, year, date_start=None, date_end=None):
    """
    F_div(t,T) = 1.0 * DY(t,T) / max_{E_t}(DY(t,T))

    Métrique unique (w = 100%) : Dividend Yield = Dividende annuel / Cours moyen
    Le cours moyen est calculé sur la plage [date_start, date_end].
    """
    div = data["dividendes"]
    dr  = div[div['Date'] == year]
    if dr.empty:
        return None

    # Cours moyen sur la plage choisie
    cours = data["cours"].apply(pd.to_numeric, errors="coerce")
    if date_start is not None and date_end is not None:
        mask = (cours.index >= pd.to_datetime(date_start)) & \
               (cours.index <= pd.to_datetime(date_end))
        cours_period = cours.loc[mask]
    else:
        cours_period = cours[cours.index.year == year]

    if cours_period.empty:
        return None

    cours_moy = cours_period.mean(numeric_only=True)

    yields = {}
    for t in data["tickers"]:
        if t not in dr.columns:
            continue
        d = dr[t].values[0]
        p = cours_moy.get(t, np.nan)
        if pd.notna(d) and pd.notna(p) and p > 0 and d >= 0:
            yields[t] = float(d) / float(p)

    if not yields:
        return None

    s = pd.Series(yields)
    # F_div = (100% × DY) / max_{E_t}(DY)   [100% = poids unique w=1]
    score = _normalise_standard(s)

    return pd.DataFrame({
        "Score Dividende": score,
        "Dividend Yield":  s,
        "Cours moyen":     cours_moy.reindex(s.index),
    }).sort_values("Score Dividende", ascending=False)


def compute_liquidity_factor(data, date_start=None, date_end=None):
    """
    F_liq(t,T) = 1.0 * Vol_moy(T) / max_{E_t}(Vol_moy)

    Métrique unique (w = 100%) : volume moyen transigé sur la plage choisie.
    """
    vol_df = data["volumes"].apply(pd.to_numeric, errors="coerce")

    if date_start is not None and date_end is not None:
        mask = (vol_df.index >= pd.to_datetime(date_start)) & \
               (vol_df.index <= pd.to_datetime(date_end))
        vol_period = vol_df.loc[mask]
        period_label = f"{date_start} → {date_end}"
    else:
        vol_period = vol_df
        period_label = "Historique complet"

    if vol_period.empty:
        return None

    avg = vol_period.mean(numeric_only=True).replace([np.inf, -np.inf], np.nan).dropna()

    # F_liq = Vol_moy / max_{E_t}(Vol_moy)
    score = _normalise_standard(avg)

    return pd.DataFrame({
        "Score Liquidité": score,
        "Volume moyen":    avg,
        "Période":         period_label,
    }).sort_values("Score Liquidité", ascending=False)

# ─── OPTIMISATION DE L'UNIVERS ────────────────────────────────

def filter_liquidity(mf_scores, liq_factor_result, min_vol_pct):
    """
    Filtre 1 — Liquidité minimale.
    Garde les titres dont le volume moyen dépasse min_vol_pct% du volume max.
    """
    if liq_factor_result is None or min_vol_pct <= 0:
        return mf_scores.index.tolist()
    vol = liq_factor_result["Volume moyen"]
    threshold = vol.max() * (min_vol_pct / 100)
    liquid = vol[vol >= threshold].index.tolist()
    return [t for t in mf_scores.index if t in liquid]


def filter_mf_percentile(mf_scores, universe, top_pct):
    """
    Filtre 2 — Seuil Score MF.
    Garde les titres dans le top top_pct% de l'univers courant.
    """
    sub = mf_scores.reindex(universe).dropna()
    if sub.empty or top_pct >= 100:
        return universe
    threshold = sub.quantile(1 - top_pct / 100)
    return sub[sub >= threshold].index.tolist()


def filter_correlation(mf_scores, universe, cours_df, max_corr, window=252):
    """
    Filtre 3 — Diversification par corrélation.
    Clustering hiérarchique sur la matrice de corrélations.
    Dans chaque cluster, seul le titre avec le meilleur score MF est retenu.
    max_corr : seuil de corrélation (0→1). Plus bas = plus diversifié.
    """
    if len(universe) < 3 or max_corr >= 1.0:
        return universe

    ret = cours_df[universe].apply(pd.to_numeric, errors="coerce").pct_change().dropna(how="all")
    ret = ret.tail(window).dropna(axis=1, thresh=int(window * 0.5))
    valid = [t for t in universe if t in ret.columns]
    if len(valid) < 3:
        return universe

    corr = ret[valid].corr().fillna(0)
    dist = np.clip(1 - corr.values, 0, 2)
    np.fill_diagonal(dist, 0)
    condensed = squareform(dist)

    Z = linkage(condensed, method="ward")
    # Nombre de clusters : distance seuil = 1 - max_corr
    labels = fcluster(Z, t=(1 - max_corr), criterion="distance")

    # Pour chaque cluster, garder le titre au meilleur score MF
    selected = []
    sub_mf = mf_scores.reindex(valid)
    for cluster_id in np.unique(labels):
        members = [valid[i] for i, l in enumerate(labels) if l == cluster_id]
        best = sub_mf.reindex(members).idxmax()
        if pd.notna(best):
            selected.append(best)
    return selected


def optimize_markowitz(mf_scores, universe, cours_df,
                       window=252, risk_aversion=1.0,
                       mf_weight=0.5, min_w=0.0, max_w=1.0):
    """
    Filtre 4 — Optimisation Mean-Variance avec intégration du score MF.
    Maximise : mf_weight * MF_score_portefeuille - (1-mf_weight) * λ * variance
    Retourne les poids optimaux (Series ticker→poids).
    """
    ret = cours_df[universe].apply(pd.to_numeric, errors="coerce").pct_change().dropna(how="all")
    ret = ret.tail(window).dropna(axis=1, thresh=int(window * 0.5))
    valid = [t for t in universe if t in ret.columns]

    if len(valid) < 2:
        # Pas assez de données → revenir aux poids MF rank
        return None

    ret_valid = ret[valid]
    mu  = ret_valid.mean().values       # rendements moyens
    Sigma = ret_valid.cov().values      # matrice de covariance
    mf_vec = mf_scores.reindex(valid).fillna(0).values  # scores MF normalisés

    n = len(valid)
    w0 = np.ones(n) / n                # départ équipondéré

    def neg_utility(w):
        port_mf  = mf_weight * (w @ mf_vec)
        port_var = (1 - mf_weight) * risk_aversion * (w @ Sigma @ w)
        return -(port_mf - port_var)

    constraints = [{"type": "eq", "fun": lambda w: w.sum() - 1}]
    bounds = [(min_w, max_w)] * n

    res = minimize(neg_utility, w0, method="SLSQP",
                   bounds=bounds, constraints=constraints,
                   options={"maxiter": 500, "ftol": 1e-9})

    if not res.success:
        return None

    w_opt = pd.Series(res.x, index=valid)
    w_opt = w_opt[w_opt > 1e-4]        # drop poids négligeables
    w_opt = w_opt / w_opt.sum()        # renormalise
    return w_opt.sort_values(ascending=False)


def compute_portfolio_weights(mf, included=None):
    """
    α(T,t) = (n − r(T,t) + 1) / (n·(n+1)/2)
    Si included est fourni, seuls ces titres entrent dans le portefeuille.
    """
    if included:
        mf = mf.reindex(included).dropna()
    n = len(mf)
    if n == 0:
        return pd.Series(dtype=float)
    ranks = mf.rank(ascending=False, method='min')
    w = (n - ranks + 1) / (n * (n+1) / 2)
    return w.sort_values(ascending=False)


def run_optimization_pipeline(mf_scores, data, factor_results,
                              min_vol_pct, top_pct, max_corr,
                              use_markowitz, risk_aversion, mf_weight,
                              min_w, max_w, window,
                              use_sector_constraint=False, max_sector_pct=0.40,
                              use_corr_constraint=False, max_avg_corr=0.50):
    """
    Pipeline séquentiel — 4 filtres de base + 2 contraintes optionnelles.

    Contrainte ④ (optionnelle) — Sectorielle :
      Après pondération par rang MF, si un secteur dépasse max_sector_pct,
      on retire itérativement les titres les moins bien scorés du secteur
      en excès jusqu'à respecter le seuil.

    Contrainte ⑤ (optionnelle) — Corrélation effective :
      Parmi les titres restants, on sélectionne le sous-ensemble qui
      minimise la corrélation moyenne du portefeuille tout en conservant
      les meilleurs scores MF (greedy forward selection).
    """
    log = []
    universe = mf_scores.index.tolist()
    log.append(("Univers initial", len(universe), universe))

    # ── Filtre 1 — Liquidité ───────────────────────────────────
    liq = factor_results.get("Liquidité")
    universe = filter_liquidity(mf_scores, liq, min_vol_pct)
    log.append(("① Filtre Liquidité", len(universe), universe))

    # ── Filtre 2 — Score MF ────────────────────────────────────
    universe = filter_mf_percentile(mf_scores, universe, top_pct)
    log.append(("② Filtre Score MF", len(universe), universe))

    # ── Filtre 3 — Corrélation paires ─────────────────────────
    universe = filter_correlation(mf_scores, universe,
                                  data["cours"], max_corr, window)
    log.append(("③ Filtre Corrélation", len(universe), universe))

    if len(universe) == 0:
        return [], None, log

    # ── Contrainte ④ — Sectorielle (optionnelle) ───────────────
    if use_sector_constraint and SECTOR_MAP:
        universe_work = list(universe)
        changed = True
        while changed:
            changed = False
            # Calculer les poids provisoires par rang MF
            w_tmp = compute_portfolio_weights(mf_scores, included=universe_work)
            # Répartition sectorielle
            sect_w = {}
            for t, w in w_tmp.items():
                s = SECTOR_MAP.get(t.upper(), "Autre")
                sect_w[s] = sect_w.get(s, 0) + float(w)
            # Trouver les secteurs en excès
            for sec, sw in sect_w.items():
                if sw > max_sector_pct:
                    # Titres de ce secteur dans l'univers, triés par score MF (desc)
                    sec_tickers = sorted(
                        [t for t in universe_work
                         if SECTOR_MAP.get(t.upper(), "Autre") == sec],
                        key=lambda t: float(mf_scores.get(t, 0)),
                        reverse=True
                    )
                    # Retirer le moins bien scoré du secteur
                    if len(sec_tickers) > 1:
                        universe_work.remove(sec_tickers[-1])
                        changed = True
                        break  # recalculer
        universe = universe_work
        log.append(("④ Contrainte Sectorielle", len(universe), universe))

    if len(universe) == 0:
        return [], None, log

    # ── Contrainte ⑤ — Corrélation effective (optionnelle) ─────
    if use_corr_constraint and len(universe) > 2:
        try:
            BENCH = {'Unnamed: 0','ANNEE','JOUR','Unnamed: 62','.BRVMCI',
                     'BRVM30','BRVM PREST','BRVM-PRINC','BRVM-C TR',
                     'BRVM-CB','BRVM-CD','BRVM-ENER','BRVM-SFIN','BRVM-SPUB','Date'}
            cours_cl = data["cours"].apply(pd.to_numeric, errors="coerce")
            ticker_cl = [c for c in cours_cl.columns if c not in BENCH]
            ret_cl = cours_cl[ticker_cl].tail(window).ffill().pct_change()\
                              .clip(-0.20, 0.30).dropna(how="all")

            avail = [t for t in universe if t in ret_cl.columns]
            if len(avail) > 3:
                corr_full = ret_cl[avail].corr()

                # Greedy forward selection : commence par le meilleur scorer
                # Ajoute le titre suivant qui minimise la corrélation moyenne
                ranked = [t for t in mf_scores.loc[avail]
                           .sort_values(ascending=False).index]
                selected = [ranked[0]]

                for candidate in ranked[1:]:
                    # Corrélation moyenne du candidat avec les titres déjà sélectionnés
                    corrs_with = [float(corr_full.loc[candidate, s])
                                  for s in selected
                                  if candidate in corr_full.index
                                  and s in corr_full.columns]
                    avg_new = np.mean(corrs_with) if corrs_with else 0

                    if avg_new <= max_avg_corr:
                        selected.append(candidate)

                # Garder au moins 3 titres
                if len(selected) >= 3:
                    universe = selected

        except Exception:
            pass  # En cas d'erreur : garder l'univers tel quel

        log.append(("⑤ Corrélation effective", len(universe), universe))

    if len(universe) == 0:
        return [], None, log

    # ── Pondération finale ─────────────────────────────────────
    if use_markowitz:
        weights = optimize_markowitz(mf_scores, universe, data["cours"],
                                     window=window, risk_aversion=risk_aversion,
                                     mf_weight=mf_weight, min_w=min_w, max_w=max_w)
        if weights is None:
            # Fallback : poids MF rank
            weights = compute_portfolio_weights(mf_scores, included=universe)
            log.append(("④ Markowitz (fallback → rang MF)", len(weights), weights.index.tolist()))
        else:
            log.append(("④ Markowitz", len(weights), weights.index.tolist()))
    else:
        weights = compute_portfolio_weights(mf_scores, included=universe)
        log.append(("④ Poids rang MF", len(weights), weights.index.tolist()))

    return universe, weights, log


# ─── MULTIFACTOR & PORTFOLIO ──────────────────────────────────

def compute_multifactor(factor_results, betas, renormalize=False):
    """
    MF(t,T) = Σ β_i · F_i(t,T)

    renormalize=False (défaut, conforme note technique) :
        les facteurs manquants comptent pour 0. Un titre couvert par 2 facteurs
        sur 5 est donc mécaniquement pénalisé face à un titre couvert par 5.

    renormalize=True :
        le score est divisé par la somme des β des facteurs réellement
        disponibles pour ce titre. Un nouvel admis à la cote (historique court)
        devient comparable aux titres établis, sur les facteurs calculables.
    """
    all_t = set()
    for df in factor_results.values():
        if df is not None:
            all_t.update(df.index)
    if not all_t:
        return pd.Series(dtype=float)

    mf       = pd.Series(0.0, index=list(all_t))
    beta_cov = pd.Series(0.0, index=list(all_t))   # Σ β des facteurs couverts

    for fname, df in factor_results.items():
        if df is None:
            continue
        sc = [c for c in df.columns if "Score" in c]
        if not sc:
            continue
        b = betas.get(fname, 0)
        mf = mf.add(df[sc[0]] * b, fill_value=0)
        beta_cov = beta_cov.add(
            pd.Series(b, index=df[sc[0]].dropna().index), fill_value=0)

    if renormalize:
        beta_cov = beta_cov.replace(0, np.nan)
        mf = (mf / beta_cov).replace([np.inf, -np.inf], np.nan).dropna()

    return mf.sort_values(ascending=False)


def factor_coverage_report(data, factor_results, mf_scores=None):
    """
    Pour chaque ticker de la feuille Cours : sa couverture factorielle,
    son nombre d'observations de cours, et le motif d'exclusion éventuel.

    Permet d'identifier immédiatement pourquoi un titre (nouvel admis à la
    cote, titre suspendu, colonne manquante dans une feuille source)
    n'apparaît pas dans l'indice MF ni dans l'allocation.
    """
    FACTORS = ["Value", "Momentum", "Volatilité", "Dividende", "Liquidité"]
    cours   = data["cours"].apply(pd.to_numeric, errors="coerce")
    nb      = data.get("nb_titres", {})
    moy     = data.get("moyenne_cours", pd.DataFrame())
    moy_cols = set(moy.columns) if isinstance(moy, pd.DataFrame) else set()

    rows = []
    for t in data.get("tickers", []):
        n_cours = int(cours[t].notna().sum()) if t in cours.columns else 0
        present = {f: (factor_results.get(f) is not None
                       and t in factor_results[f].index)
                   for f in FACTORS}
        n_cov = sum(present.values())

        # Motif — du plus bloquant au moins bloquant
        if n_cov == 0:
            if n_cours == 0:
                motif = "Aucun cours dans la feuille Cours"
            elif n_cours == 1:
                motif = "1 seul cours — rendement et volatilité incalculables"
            elif n_cours < 20:
                motif = f"Historique trop court ({n_cours} cours)"
            elif t not in nb or nb.get(t, 0) <= 0:
                motif = "Nombre de titres absent ou nul"
            else:
                motif = "Aucune métrique valide sur la plage de dates choisie"
        elif n_cov < len(FACTORS):
            manquants = [f for f, ok in present.items() if not ok]
            motif = "Partiel — manque : " + ", ".join(manquants)
        else:
            motif = "Couverture complète"

        if moy_cols and t not in moy_cols:
            motif += " · absent de Moyenne_cours"

        rows.append({
            "Ticker":       t,
            "Cours (obs.)": n_cours,
            "Facteurs":     f"{n_cov}/5",
            **{f: ("✓" if present[f] else "—") for f in FACTORS},
            "Dans MF":      "✓" if (mf_scores is not None
                                    and t in mf_scores.index) else "—",
            "Diagnostic":   motif,
            "_n_cov":       n_cov,
            "_n_cours":     n_cours,
        })

    return pd.DataFrame(rows).sort_values(
        ["_n_cov", "_n_cours"], ascending=[True, True])

def optimize_betas_ols(data, train_start, train_end,
                       target_start, target_end, year):
    """
    Approche 1 — Régression OLS.
    β_i = coefficients de régression linéaire qui minimisent :
    ||Rendement_T - Σ β_i * F_i(T)||²
    Les β obtenus représentent la contribution marginale de chaque facteur
    pour expliquer les rendements historiques.
    """
    FACTOR_NAMES = ["Value","Momentum","Volatilité","Dividende","Liquidité"]
    X, y, tickers = build_ml_dataset(
        data, train_start, train_end, target_start, target_end, year
    )
    if X is None or len(X) < 6:
        return None, None

    from numpy.linalg import lstsq
    X_arr = X.values
    y_arr = y.values

    # OLS : β = (XᵀX)⁻¹ Xᵀy
    coeffs, _, _, _ = lstsq(X_arr, y_arr, rcond=None)
    coeffs_s = pd.Series(coeffs, index=FACTOR_NAMES)

    # Normalisation : on prend les valeurs absolues et on renormalise
    # (un coefficient négatif = facteur inversement lié → on garde l'info mais β ≥ 0)
    abs_coeffs = coeffs_s.abs().clip(lower=0)
    total = abs_coeffs.sum()
    if total <= 0:
        return None, None
    betas = (abs_coeffs / total).to_dict()

    # R² manuel
    y_pred = X_arr @ coeffs
    ss_res = ((y_arr - y_pred)**2).sum()
    ss_tot = ((y_arr - y_arr.mean())**2).sum()
    r2 = 1 - ss_res/ss_tot if ss_tot > 0 else 0

    return betas, {
        "coefficients": coeffs_s.to_dict(),
        "r2": float(r2),
        "n_obs": len(y),
    }


def optimize_betas_walkforward(data, train_start, train_end,
                                target_start, target_end, year,
                                n_windows=4):
    """
    Approche 2 — Walk-forward (fenêtres glissantes + maximisation Sharpe).
    Divise [train_start → train_end] en n_windows sous-périodes.
    Pour chaque sous-période, calcule les scores factoriels et les rendements
    de la période suivante. Retourne les β moyens qui ont donné le meilleur
    Sharpe ratio cumulé.
    """
    FACTOR_NAMES = ["Value","Momentum","Volatilité","Dividende","Liquidité"]

    ts = pd.to_datetime(train_start)
    te = pd.to_datetime(train_end)
    tgs = pd.to_datetime(target_start)
    tge = pd.to_datetime(target_end)

    total_days = (tge - ts).days
    if total_days < 365 or n_windows < 2:
        return None, None

    # Découper en n_windows fenêtres glissantes
    window_days = total_days // (n_windows + 1)
    all_betas = []
    window_results = []

    for i in range(n_windows):
        w_train_start = ts + pd.Timedelta(days=i * window_days)
        w_train_end   = w_train_start + pd.Timedelta(days=window_days)
        w_target_start= w_train_end
        w_target_end  = w_target_start + pd.Timedelta(days=window_days)

        if w_target_end > tge:
            break

        X, y, _ = build_ml_dataset(
            data,
            w_train_start.date(), w_train_end.date(),
            w_target_start.date(), w_target_end.date(),
            year
        )
        if X is None or len(X) < 5:
            continue

        # Sharpe simple de chaque facteur sur la fenêtre
        sharpes = {}
        for f in FACTOR_NAMES:
            if f not in X.columns:
                sharpes[f] = 0
                continue
            scores = X[f]
            # Rendement du facteur = corrélation score × rendement réalisé
            corr = scores.corr(y)
            sharpes[f] = max(float(corr), 0)

        total_sh = sum(sharpes.values())
        if total_sh > 0:
            betas_w = {f: v/total_sh for f, v in sharpes.items()}
            all_betas.append(betas_w)
            window_results.append({
                "fenetre": i+1,
                "train": f"{w_train_start.date()} → {w_train_end.date()}",
                "target": f"{w_target_start.date()} → {w_target_end.date()}",
                "sharpes": sharpes,
            })

    if not all_betas:
        return None, None

    # Moyenne des β sur toutes les fenêtres
    avg_betas = {}
    for f in FACTOR_NAMES:
        avg_betas[f] = float(np.mean([b.get(f, 0) for b in all_betas]))

    total = sum(avg_betas.values())
    if total > 0:
        avg_betas = {f: v/total for f, v in avg_betas.items()}

    return avg_betas, {"n_windows": len(all_betas), "detail": window_results}


def vote_majority_betas(results_dict):
    """
    Vote majoritaire par facteur entre les 3 approches.
    Pour chaque facteur : β_final = médiane des β des approches disponibles.
    Puis renormalisation pour que Σβ = 1.
    """
    FACTOR_NAMES = ["Value","Momentum","Volatilité","Dividende","Liquidité"]
    available = {name: betas for name, betas in results_dict.items()
                 if betas is not None}
    if not available:
        return {f: 1/5 for f in FACTOR_NAMES}

    median_betas = {}
    for f in FACTOR_NAMES:
        vals = [b.get(f, 0) for b in available.values()]
        median_betas[f] = float(np.median(vals))

    total = sum(median_betas.values())
    if total > 0:
        median_betas = {f: v/total for f, v in median_betas.items()}
    return median_betas
    """
    α(T,t) = (n − r(T,t) + 1) / (n·(n+1)/2)
    Si included est fourni, seuls ces titres entrent dans le portefeuille.
    """
    if included:
        mf = mf.reindex(included).dropna()
    n = len(mf)
    if n == 0:
        return pd.Series(dtype=float)
    ranks = mf.rank(ascending=False, method='min')
    w = (n - ranks + 1) / (n * (n+1) / 2)
    return w.sort_values(ascending=False)


# ─── ML BETA OPTIMISATION ─────────────────────────────────────

def compute_scores_on_window(data, train_start, train_end, year):
    """
    Recalcule les 5 scores factoriels sur la plage [train_start, train_end]
    spécifiquement pour le ML — indépendant des onglets facteurs.

    Retourne un DataFrame (tickers × facteurs) avec les scores normalisés.
    """
    FACTOR_NAMES = ["Value", "Momentum", "Volatilité", "Dividende", "Liquidité"]
    scores = {}

    cours  = data["cours"].apply(pd.to_numeric, errors="coerce")
    ts, te = pd.to_datetime(train_start), pd.to_datetime(train_end)
    mask   = (cours.index >= ts) & (cours.index <= te)
    sub    = cours.loc[mask]
    if sub.empty:
        return None

    tickers = [t for t in data["tickers"] if t in sub.columns]

    # ── VALUE ─────────────────────────────────────────────────
    nb  = data["nb_titres"]
    cms = sub.mean(numeric_only=True)
    val_scores = {}
    for t in tickers:
        if t not in nb or nb[t] <= 0:
            continue
        cm = cms.get(t, np.nan)
        if pd.isna(cm) or cm <= 0:
            continue
        n   = nb[t]
        cp  = data["capitaux_propres"].get(t, {}).get(year, np.nan)
        rn  = data["resultat_net"].get(t, {}).get(year, np.nan)
        fcf = data["flux_treso"].get(t, {}).get(year, np.nan)
        ca  = data["chiffre_affaires"].get(t, {}).get(year, np.nan)
        rex = data["resultat_expl"].get(t, {}).get(year, np.nan)
        metrics = {
            "bp":  (cp/n)/cm  if pd.notna(cp)  else np.nan,
            "ep":  (rn/n)/cm  if pd.notna(rn)  else np.nan,
            "fp":  (fcf/n)/cm if pd.notna(fcf) else np.nan,
            "cp":  (ca/n)/cm  if pd.notna(ca)  else np.nan,
            "ebp": (rex/n)/cm if pd.notna(rex) else np.nan,
        }
        val_scores[t] = metrics
    if val_scores:
        vdf = pd.DataFrame(val_scores).T
        vdf = vdf.apply(pd.to_numeric, errors="coerce")
        norm_v = {}
        for m in vdf.columns:
            mx = vdf[m].max()
            norm_v[m] = vdf[m]/mx if (pd.notna(mx) and mx != 0) else vdf[m]*0
        norm_vdf = pd.DataFrame(norm_v)
        scores["Value"] = norm_vdf.mean(axis=1).fillna(0)

    # ── MOMENTUM (rendement moyen sur la fenêtre) ──────────────
    ret = sub.pct_change().dropna(how="all")
    if not ret.empty:
        mom = ret.mean(numeric_only=True).replace([np.inf,-np.inf], np.nan).dropna()
        mx  = mom.max()
        if pd.notna(mx) and mx != 0:
            scores["Momentum"] = (mom/mx).clip(0)
        else:
            scores["Momentum"] = mom*0

    # ── VOLATILITÉ (inversée) ───────────────────────────────────
    vol = ret.std(numeric_only=True).dropna()
    if not vol.empty:
        mn = vol.min()
        if pd.notna(mn) and mn > 0:
            scores["Volatilité"] = (mn/vol).replace([np.inf,-np.inf], np.nan).fillna(0)

    # ── DIVIDENDE ──────────────────────────────────────────────
    div = data["dividendes"]
    dr  = div[div["Date"] == year]
    if not dr.empty:
        yields = {}
        for t in tickers:
            if t not in dr.columns:
                continue
            d = dr[t].values[0]
            p = cms.get(t, np.nan)
            if pd.notna(d) and pd.notna(p) and p > 0:
                yields[t] = float(d)/float(p)
        if yields:
            s  = pd.Series(yields)
            mx = s.max()
            scores["Dividende"] = (s/mx if mx > 0 else s).clip(0)

    # ── LIQUIDITÉ ──────────────────────────────────────────────
    vol_df = data["volumes"].apply(pd.to_numeric, errors="coerce")
    vmask  = (vol_df.index >= ts) & (vol_df.index <= te)
    vsub   = vol_df.loc[vmask]
    if not vsub.empty:
        avg = vsub.mean(numeric_only=True).replace([np.inf,-np.inf], np.nan).dropna()
        mx  = avg.max()
        if pd.notna(mx) and mx > 0:
            scores["Liquidité"] = (avg/mx).clip(0)

    if not scores:
        return None

    score_df = pd.DataFrame(scores).reindex(columns=FACTOR_NAMES).fillna(0)
    return score_df


def build_ml_dataset(data, train_start, train_end, target_start, target_end, year):
    """
    Construit le dataset ML avec recalcul complet des scores sur la fenêtre ML :

      Features X  : F_i(T) recalculés sur [train_start → train_end]
                    → indépendant des plages définies dans les onglets facteurs
      Cible Y     : rendement total du titre T sur [target_start → target_end]

    Retourne (X_df, y_series, tickers) ou (None, None, None).
    """
    # ── Features : recalcul des scores sur la fenêtre d'entraînement ──
    X_df = compute_scores_on_window(data, train_start, train_end, year)
    if X_df is None or X_df.empty:
        return None, None, None

    # ── Cible : rendement total sur la fenêtre cible ────────────────
    cours = data["cours"].apply(pd.to_numeric, errors="coerce")
    mask  = (cours.index >= pd.to_datetime(target_start)) & \
            (cours.index <= pd.to_datetime(target_end))
    sub   = cours.loc[mask]

    if sub.empty or len(sub) < 2:
        return None, None, None

    returns = {}
    for t in X_df.index:
        if t not in sub.columns:
            continue
        s = sub[t].dropna()
        if len(s) < 2:
            continue
        returns[t] = (s.iloc[-1] - s.iloc[0]) / s.iloc[0]

    if len(returns) < 5:
        return None, None, None

    y      = pd.Series(returns)
    common = X_df.index.intersection(y.index)
    if len(common) < 5:
        return None, None, None

    return X_df.loc[common], y.loc[common], list(common)


def optimize_betas_ml(data, train_start, train_end,
                      target_start, target_end, year, n_estimators=200):
    """
    Pipeline complet :
      1. Recalcule les scores factoriels sur [train_start → train_end]
      2. Cible Y = rendements réalisés sur [target_start → target_end]
      3. Entraîne RF + GB, retourne les importances normalisées comme β_i
    """
    FACTOR_NAMES = ["Value", "Momentum", "Volatilité", "Dividende", "Liquidité"]

    X, y, tickers = build_ml_dataset(
        data, train_start, train_end,
        target_start, target_end, year
    )
    if X is None:
        return None, None, None

    scaler = StandardScaler()
    X_sc   = scaler.fit_transform(X)

    results = {}

    # ── Random Forest ──────────────────────────────────────────
    rf = RandomForestRegressor(
        n_estimators=n_estimators,
        max_features="sqrt",
        min_samples_leaf=2,
        random_state=42,
        n_jobs=-1
    )
    rf.fit(X_sc, y)
    rf_imp = pd.Series(rf.feature_importances_, index=FACTOR_NAMES)
    results["Random Forest"] = {
        "importances": rf_imp,
        "r2": rf.score(X_sc, y),
    }

    # ── Gradient Boosting ──────────────────────────────────────
    gb = GradientBoostingRegressor(
        n_estimators=n_estimators,
        max_depth=3,
        learning_rate=0.05,
        subsample=0.8,
        random_state=42
    )
    gb.fit(X_sc, y)
    gb_imp = pd.Series(gb.feature_importances_, index=FACTOR_NAMES)
    results["Gradient Boosting"] = {
        "importances": gb_imp,
        "r2": gb.score(X_sc, y),
    }

    # ── β combinés ────────────────────────────────────────────
    combined  = (rf_imp * 0.5 + gb_imp * 0.5).clip(lower=0)
    total     = combined.sum()
    betas_opt = (combined / total).to_dict() if total > 0 \
                else {f: 1/5 for f in FACTOR_NAMES}

    return betas_opt, results, {
        "X": X, "y": y, "tickers": tickers,
        "train_window": f"{train_start} → {train_end}",
        "target_window": f"{target_start} → {target_end}",
        "year_fundamentals": year,
    }

# ─── PLOT HELPERS ─────────────────────────────────────────────
PLOT_LAYOUT = dict(paper_bgcolor="rgba(0,0,0,0)", plot_bgcolor="rgba(0,0,0,0)",
                   font=dict(color="#94a3b8", family="JetBrains Mono"),
                   margin=dict(l=10, r=10, t=20, b=60),
                   xaxis=dict(gridcolor="#1e2d45", tickangle=-45),
                   yaxis=dict(gridcolor="#1e2d45"))

def score_bar(series, color_end, height=360, fmt=".4f", yformat=None):
    top = series.head(25)
    fig = go.Figure(go.Bar(
        x=top.index, y=top.values,
        marker=dict(color=top.values,
                    colorscale=[[0,"#1e2d45"],[1, color_end]], line=dict(width=0)),
        text=[f"{v:{fmt}}" for v in top.values],
        textposition="outside",
        textfont=dict(size=9, color="#94a3b8"),
    ))
    layout = {**PLOT_LAYOUT, "height": height}
    if yformat:
        layout["yaxis"] = dict(gridcolor="#1e2d45", tickformat=yformat)
    fig.update_layout(**layout)
    return fig

# ─── SESSION STATE ────────────────────────────────────────────
for k in ["data","factor_results","mf_scores","pw"]:
    if k not in st.session_state:
        st.session_state[k] = {} if k == "factor_results" else None

# β sliders — initialisés inconditionnellement au démarrage
for k, default in [("sv_val",0.20),("sv_mom",0.20),("sv_vol",0.20),
                   ("sv_div",0.20),("sv_liq",0.20)]:
    if k not in st.session_state:
        st.session_state[k] = default

# ── Chargement persistant depuis GitHub ───────────────────────
# Au démarrage : on tente de charger les données depuis GitHub
# Si disponibles → l'utilisateur n'a pas besoin de recharger ses fichiers
if "github_loaded" not in st.session_state:
    st.session_state.github_loaded = False

if not st.session_state.github_loaded and GITHUB_STORAGE:
    # Guard: ne charger qu'une seule fois par session
    st.session_state.github_loaded = True  # marquer immédiatement pour éviter la boucle
    try:
        # 1. Données SMF
        if st.session_state.data is None:
            smf_gh = load_smf_data()
            if smf_gh and smf_complet(smf_gh):
                st.session_state.data = smf_gh
            elif smf_gh:
                # Fichier persisté à l'ancien format (sans volumes ni fondamentaux) :
                # on ne le charge pas, pour ne pas calculer Value et Liquidité à vide.
                st.session_state.smf_incomplet = True

        # 2. États financiers
        if not st.session_state.get("fin_data"):
            fin_gh = load_financial_db_github()
            if fin_gh:
                st.session_state.fin_data = fin_gh

        # 2 bis. Moteur commun de valorisation : base SMF et classeur d'états financiers tels que chargés
        if MOTEUR_COMMUN and st.session_state.get("base_commune") is None:
            _txt = load_text("base_commune")
            if _txt:
                st.session_state.base_commune = vc.base_depuis_json(_txt)
        if MOTEUR_COMMUN and st.session_state.get("ef_commun") is None:
            _txt = load_text("ef_commun")
            if _txt:
                st.session_state.ef_commun = vc.ef_depuis_json(_txt)

        # 3. Charia (stocké temporairement, fusionné avec exclusions fixes ensuite)
        charia_gh = load_charia_results()
        if charia_gh:
            st.session_state["_charia_from_github"] = charia_gh
    except Exception:
        pass  # silencieux — l'app fonctionne sans persistance

# Screening Charia — exclusions fixes + données GitHub
if "charia_results" not in st.session_state:
    if CHARIA_AVAILABLE:
        from charia_screening import BANK_TICKERS, ILLICIT_SECTOR_TICKERS
        _init_charia = {}
        for t in BANK_TICKERS:
            _init_charia[t] = {
                "compatible": False, "n_standards": 0,
                "halal_sector": False, "excluded": True,
                "raison": "Banque conventionnelle — incompatible Charia (modèle Riba)",
                "standards": {s: {"pass": False} for s in ["DJIM","FTSE","S&P","Malaysia"]},
            }
        for t, raison in ILLICIT_SECTOR_TICKERS.items():
            _init_charia[t] = {
                "compatible": False, "n_standards": 0,
                "halal_sector": False, "excluded": True,
                "raison": f"Secteur illicite — {raison}",
                "standards": {s: {"pass": False} for s in ["DJIM","FTSE","S&P","Malaysia"]},
            }
        # Fusionner avec les données GitHub (les exclusions fixes ont priorité)
        charia_from_gh = st.session_state.pop("_charia_from_github", {})
        merged_charia = {**charia_from_gh, **_init_charia}
        st.session_state.charia_results = merged_charia
    else:
        st.session_state.charia_results = {}

# Valuation DB path
VALUATION_DB_PATH = "financial_db.json"
if "fin_data" not in st.session_state:
    st.session_state.fin_data = load_financial_db(VALUATION_DB_PATH) \
                                 if VALUATION_AVAILABLE else {}

# ── Chargement de la classification sectorielle ───────────────
@st.cache_data
def load_sector_mapping():
    """Charge sectors.json et retourne {ticker: secteur}."""
    candidates = [
        os.path.join(_APP_DIR, "sectors.json"),
        "sectors.json",
    ]
    for path in candidates:
        if os.path.exists(path):
            with open(path, "r", encoding="utf-8") as f:
                raw = json.load(f)
            mapping = {}
            for sector, tickers in raw.items():
                for t in tickers:
                    mapping[t.strip().upper()] = sector
            return mapping
    return {}

SECTOR_MAP = load_sector_mapping()

# ─── SIDEBAR ──────────────────────────────────────────────────
with st.sidebar:
    st.markdown("""
    <div style='text-align:center;padding:14px 0 8px 0;'>
      <div style='font-family:Syne,sans-serif;font-size:20px;font-weight:800;
           background:linear-gradient(135deg,#3b82f6,#06b6d4);
           -webkit-background-clip:text;-webkit-text-fill-color:transparent;'>CGF GESTION</div>
      <div style='font-size:10px;color:#475569;letter-spacing:.12em;'>STRATÉGIE MULTIFACTORIELLE BRVM</div>
    </div><hr style='margin:8px 0 14px 0;'>
    """, unsafe_allow_html=True)

    uploaded = st.file_uploader("📁 Base_de_données_-_SMF.xlsx",
                                 type=["xlsx","xls"], label_visibility="visible")

    # Indicateur persistance GitHub
    if GITHUB_STORAGE and is_github_configured():
        loaded_from_gh = st.session_state.github_loaded
        if st.session_state.get("smf_incomplet") and not uploaded:
            st.warning("☁️ Sauvegarde GitHub incomplète (ancien format) : "
                       "rechargez la Base de données - SMF une fois pour la compléter.")
        elif loaded_from_gh and st.session_state.data:
            st.caption("☁️ Données chargées depuis GitHub")
        elif st.session_state.data:
            st.caption("💾 Données en session · non persistées")
        else:
            st.caption("☁️ Aucune base sauvegardée · chargez la Base de données - SMF")
    else:
        if not GITHUB_STORAGE:
            st.caption("⚠️ github_storage.py non trouvé")
        else:
            st.caption("⚙️ Configurez GitHub Secrets pour la persistance")
    if uploaded:
        try:
            _bytes = uploaded.getvalue()
            st.session_state.data = load_data(_bytes)
            if MOTEUR_COMMUN:
                st.session_state.base_commune = vc.lire_base_smf(_bytes)
                if GITHUB_STORAGE and is_github_configured():
                    save_text("base_commune", vc.base_vers_json(st.session_state.base_commune))
            st.session_state.smf_incomplet = False
            n_tickers = len(st.session_state.data['tickers'])
            st.success(f"✅ {n_tickers} titres chargés")
            # Auto-sauvegarde GitHub silencieuse (pas de spinner = pas de rerun)
            if GITHUB_STORAGE and is_github_configured():
                ok = save_smf_data(st.session_state.data)
                if ok:
                    st.caption("☁️ Sauvegardé sur GitHub")
        except Exception as e:
            st.error(f"Erreur : {e}")

    data = st.session_state.data
    if data:
        st.markdown("---")
        # Années fondamentaux disponibles (CP, RN, etc.) — exclut 2025 si absent
        fund_years = data.get("fundamental_years", [])
        if fund_years:
            selected_year = st.selectbox(
                "📅 Année fondamentaux (Value / Dividende)",
                fund_years,
                help="Années pour lesquelles les données de Capitaux propres et Résultat net sont disponibles dans le Tableau de bord."
            )
            st.caption(f"Données fondamentaux disponibles : {', '.join(str(y) for y in fund_years)}")
        else:
            selected_year = 2024
            st.warning("Aucune année de fondamentaux détectée.")
        date_ref = st.date_input("📅 Date ref. (Momentum / Vol.)", value=data["cours"].index[-1].date())
        st.markdown("---")
        st.markdown("**⚖️ Poids des facteurs β_i**")
        st.caption("Calibrez chaque facteur · Σβ doit = 1.0")

        b_val = st.slider("💰 Value",      0.0, 1.0, st.session_state.sv_val, 0.01, key="b_val")
        b_mom = st.slider("🚀 Momentum",   0.0, 1.0, st.session_state.sv_mom, 0.01, key="b_mom")
        b_vol = st.slider("📉 Volatilité", 0.0, 1.0, st.session_state.sv_vol, 0.01, key="b_vol")
        b_div = st.slider("💸 Dividende",  0.0, 1.0, st.session_state.sv_div, 0.01, key="b_div")
        b_liq = st.slider("💧 Liquidité",  0.0, 1.0, st.session_state.sv_liq, 0.01, key="b_liq")

        bs = round(b_val + b_mom + b_vol + b_div + b_liq, 4)
        if abs(bs - 1.0) <= 0.01:
            st.success(f"✅ Σβ = {bs:.2f}")
        else:
            st.warning(f"⚠️ Σβ = {bs:.2f} ≠ 1.0")

        if st.button("⚖️ Égaliser (20% chacun)"):
            # Écriture dans les clés de stockage (pas les clés widget)
            for k in ["sv_val","sv_mom","sv_vol","sv_div","sv_liq"]:
                st.session_state[k] = 0.20
            st.rerun()

        betas = {
            "Value":      b_val,
            "Momentum":   b_mom,
            "Volatilité": b_vol,
            "Dividende":  b_div,
            "Liquidité":  b_liq,
        }
        st.session_state.betas = betas
    else:
        selected_year, date_ref = 2024, None
        betas = st.session_state.get("betas",
                {"Value":0.20,"Momentum":0.20,"Volatilité":0.20,"Dividende":0.20,"Liquidité":0.20})

    st.markdown("---")
    st.markdown("""<div style='font-size:10px;color:#475569;line-height:1.6;'>
    Note Technique CGF Gestion · 10/05/2024<br>Auteur : A.B.A.M. Gueye</div>""", unsafe_allow_html=True)

    # ── Documentation : manuel de procédure et mode opératoire ──
    # Documents au format des modes opératoires CGF Gestion, générés hors application
    # par docs/generer_guides.py (sources Word, versions PDF servies ici).
    st.markdown("---")
    st.markdown("**📖 Documentation**")
    for _fichier, _libelle, _aide in (
        ("Manuel_de_procedure_SMF_BRVM.pdf", "📘 Manuel de procédure",
         "Procédure et méthode : données sources, formules des facteurs, "
         "construction du portefeuille, Charia, valorisation, contrôles."),
        ("Mode_operatoire_SMF_BRVM.pdf", "🖼️ Mode opératoire",
         "Mise en place de la stratégie pas à pas, illustrée par des captures de l'application."),
    ):
        _chemin = os.path.join(_APP_DIR, "docs", _fichier)
        if os.path.exists(_chemin):
            with open(_chemin, "rb") as _f:
                st.download_button(_libelle, data=_f.read(), file_name=_fichier, mime="application/pdf",
                                   help=_aide, use_container_width=True,
                                   key=f"dl_{_fichier}")
        else:
            st.caption(f"⚠️ {_libelle} introuvable (docs/{_fichier})")

    # ── Rapport de résultats ───────────────────────────────────
    st.markdown("---")
    st.markdown("**📋 Rapport de résultats**")

    # Bouton rapport
    if st.button("📋 Générer le rapport PDF", type="primary",
                 use_container_width=True):
        with st.spinner("Génération du rapport..."):
            try:
                rapport_bytes = build_rapport_resultats(
                    data=st.session_state.data,
                    factor_results=st.session_state.factor_results,
                    mf_scores=st.session_state.mf_scores,
                    pw=st.session_state.pw,
                    betas=betas if data else {},
                    charia_results=st.session_state.charia_results,
                    sector_map=SECTOR_MAP,
                    annee_fondamentaux=selected_year if data else None,
                    poids_value=st.session_state.get("ppt_poids_value"),
                    filtre_liquidite=st.session_state.get("ppt_filtre_liquidite"),
                    valorisations=st.session_state.get("val_commune"),
                    backtest=st.session_state.get("bt_result"),
                    corr_mat=st.session_state.get("corr_mat"),
                    clusters=st.session_state.get("clusters"),
                )
                st.session_state.rapport_pdf = rapport_bytes
                st.success("✅ Rapport généré")
            except Exception as e:
                st.error(f"Erreur génération PDF : {e}")

    if "rapport_pdf" in st.session_state and st.session_state.rapport_pdf:
        today_str = datetime.date.today().strftime("%Y%m%d")
        st.download_button(
            label="⬇️ Télécharger le rapport",
            data=st.session_state.rapport_pdf,
            file_name=f"Rapport_SMF_BRVM_{today_str}.pdf",
            mime="application/pdf",
            use_container_width=True,
        )

    # ── Présentation PowerPoint ────────────────────────────────
    st.markdown("---")
    st.markdown("**📊 Présentation PowerPoint**")

    if not PPT_AVAILABLE:
        st.caption("⚠️ ppt_report.py ou python-pptx indisponible")
    elif not data:
        st.caption("Chargez les données pour activer l'édition.")
    else:
        st.caption("Format « Stratégie Actions » · charte CGF Gestion")

        with st.expander("⚙️ Paramètres de la présentation", expanded=False):
            ppt_titre = st.text_input(
                "Titre de la présentation",
                value=f"La stratégie multifactorielle en "
                      f"{datetime.date.today().year}",
                key="ppt_titre")
            ppt_periode = st.text_input(
                "Mention de période",
                value=f"situation au "
                      f"{datetime.date.today().strftime('%d/%m/%Y')}",
                key="ppt_periode")
            ppt_slides = st.multiselect(
                "Diapositives à inclure",
                options=list(TITRES_SLIDES.keys()),
                default=list(TITRES_SLIDES.keys()),
                format_func=lambda n: f"{n}. {TITRES_SLIDES[n]}",
                key="ppt_slides")

        with st.expander("✍️ Commentaires analytiques", expanded=False):
            st.caption("Laissez vide pour un commentaire généré "
                       "automatiquement à partir des résultats. "
                       "Format : un bloc par ligne, « Titre | Texte ».")
            ppt_c_mom = st.text_area(
                "Facteur Momentum", value="", height=80, key="ppt_c_mom",
                placeholder="Rotation sectorielle | Les valeurs de consommation…")
            ppt_c_liq = st.text_area(
                "Facteur Liquidité", value="", height=80, key="ppt_c_liq")
            ppt_c_ptf = st.text_area(
                "Portefeuille cible", value="", height=80, key="ppt_c_ptf",
                placeholder="Texte libre, sans séparateur.")
            ppt_c_bt = st.text_area(
                "Backtesting", value="", height=80, key="ppt_c_bt")
            ppt_c_rsq = st.text_area(
                "Risque & diversification", value="", height=80,
                key="ppt_c_rsq")

        if st.button("📊 Générer la présentation", type="primary",
                     use_container_width=True):
            with st.spinner("Édition de la présentation..."):
                try:
                    def _blocs(txt):
                        """Convertit 'Titre | Texte' par ligne en liste de tuples."""
                        out = []
                        for ligne in (txt or "").strip().split("\n"):
                            ligne = ligne.strip()
                            if not ligne:
                                continue
                            if "|" in ligne:
                                t, c = ligne.split("|", 1)
                                out.append((t.strip(), c.strip()))
                            else:
                                out.append(("Commentaire", ligne))
                        return out or None

                    # Poids sectoriels du marché pour la comparaison
                    sect_bm = None
                    try:
                        sect_bm = benchmark_sector_weights(
                            SECTOR_MAP, data["cours"])
                    except Exception:
                        pass

                    st.session_state.rapport_ppt = build_ppt_report(
                        data=data,
                        factor_results=st.session_state.factor_results,
                        mf_scores=st.session_state.mf_scores,
                        pw=st.session_state.pw,
                        betas=betas,
                        charia_results=st.session_state.charia_results,
                        sector_map=SECTOR_MAP,
                        backtest=st.session_state.get("bt_result"),
                        corr_mat=st.session_state.get("corr_mat"),
                        clusters=st.session_state.get("clusters"),
                        sect_benchmark=sect_bm,
                        poids_value=st.session_state.get("ppt_poids_value"),
                        filtre_liquidite=st.session_state.get(
                            "ppt_filtre_liquidite"),
                        commentaires={
                            "momentum":     _blocs(ppt_c_mom),
                            "liquidite":    _blocs(ppt_c_liq),
                            "portefeuille": (ppt_c_ptf or "").strip() or None,
                            "backtest":     _blocs(ppt_c_bt),
                            "risque":       _blocs(ppt_c_rsq),
                        },
                        titre=ppt_titre,
                        periode=ppt_periode,
                        slides=ppt_slides or None,
                    )
                    st.success(f"✅ {len(ppt_slides or TITRES_SLIDES)} "
                               f"diapositives générées")
                except Exception as e:
                    st.error(f"Erreur génération PPT : {e}")

    if st.session_state.get("rapport_ppt"):
        today_str = datetime.date.today().strftime("%Y%m%d")
        st.download_button(
            label="⬇️ Télécharger la présentation",
            data=st.session_state.rapport_ppt,
            file_name=f"Strategie_Actions_BRVM_{today_str}.pptx",
            mime="application/vnd.openxmlformats-officedocument"
                 ".presentationml.presentation",
            use_container_width=True,
        )

# ─── HEADER ───────────────────────────────────────────────────
st.markdown("""
<div style='padding:6px 0 20px 0;'>
  <span class='pill'>Smart Beta · BRVM · 48 Titres</span>
  <p class='sh'>Moteur d'Allocation Multifactoriel</p>
  <p class='ss'>CGF Gestion · Note Technique 10/05/2024 · Facteurs : Value · Momentum · Volatilité · Dividende · Liquidité</p>
</div>""", unsafe_allow_html=True)

if not data:
    st.warning("⬅️ Veuillez charger **Base_de_données_-_SMF.xlsx** dans la barre latérale.")
    st.stop()

fr = st.session_state.factor_results

def run_backtest(cours_df, factor_results, betas,
                 start_date, end_date,
                 rebal_freq="Q",
                 charia_results=None,
                 fundamental_years=None,
                 data=None):
    """
    Backtesting du portefeuille multifactoriel BRVM.

    Stratégie :
      - À chaque rebalancement (trimestriel), recalcule les scores MF
        depuis les cours disponibles, puis pondère par rang MF.
      - Entre deux rebalancements : rendements des poids fixes.

    Benchmarks :
      - BRVM Composite : moyenne équipondérée de tous les titres
      - Portefeuille Charia : même stratégie mais filtré sur les
        titres compatibles Charia

    Retourne un dict avec les séries de performance et les métriques.
    """
    BENCH_COLS = {'Unnamed: 0','ANNEE','JOUR','Unnamed: 62',
                  '.BRVMCI','BRVM30','BRVM PREST','BRVM-PRINC',
                  'BRVM-C TR','BRVM-CB','BRVM-CD','BRVM-ENER',
                  'BRVM-SFIN','BRVM-SPUB','Date'}

    # Nettoyage des cours — forcer float, exclure colonnes indices
    cours = cours_df.apply(pd.to_numeric, errors="coerce")
    ticker_cols = [c for c in cours.columns if c not in BENCH_COLS]
    cours = cours[ticker_cols]

    # Filtrage période
    sd = pd.to_datetime(start_date)
    ed = pd.to_datetime(end_date)
    cours = cours[(cours.index >= sd) & (cours.index <= ed)]
    if cours.empty or len(cours) < 20:
        return None

    # Garder seulement les titres avec au moins 50% de données
    n_rows = len(cours)
    coverage = cours.notna().sum() / n_rows
    cours = cours[coverage[coverage >= 0.50].index]

    # Forward-fill puis backward-fill pour les trous ponctuels
    cours = cours.ffill().bfill()

    # Remplacer les zéros/négatifs par NaN (cours invalides)
    cours = cours.where(cours > 0, np.nan).ffill().bfill()

    # Rendements journaliers — clippés à [-20%, +30%] pour éviter les aberrations
    ret = cours.pct_change()
    ret = ret.clip(lower=-0.20, upper=0.30).fillna(0)

    # Dates de rebalancement
    rebal_dates = pd.date_range(
        start=cours.index[0], end=cours.index[-1], freq=rebal_freq
    )
    rebal_dates = [d for d in rebal_dates if d in cours.index or
                   cours.index[cours.index >= d].size > 0]

    def get_rebal_date(target):
        """Trouve la prochaine date de trading disponible."""
        future = cours.index[cours.index >= target]
        return future[0] if len(future) > 0 else None

    rebal_dates = [get_rebal_date(d) for d in rebal_dates
                   if get_rebal_date(d) is not None]
    rebal_dates = sorted(set(rebal_dates))

    def compute_weights_at(date, eligible=None):
        """Calcule les poids MF depuis les cours jusqu'à `date`."""
        sub = cours[cours.index <= date]
        if sub.empty:
            return None
        # Proxy score MF simple : momentum 1 an + inverse volatilité
        # (scores factoriels complets non disponibles pour dates passées)
        lookback = min(252, len(sub))
        sub_r = sub.tail(lookback).pct_change().dropna(how="all")
        if sub_r.empty:
            return None

        mom   = sub_r.mean()
        vol   = sub_r.std().replace(0, np.nan)
        score = mom / vol  # ratio Sharpe simplifié

        # Appliquer les betas si facteurs disponibles
        if factor_results:
            mf_score = pd.Series(0.0, index=score.index)
            for fname, df_f in factor_results.items():
                if df_f is None:
                    continue
                sc_cols = [c for c in df_f.columns if "Score" in c]
                if not sc_cols:
                    continue
                sc = df_f[sc_cols[0]]
                beta_i = betas.get(fname, 0.2)
                for t in mf_score.index:
                    if t in sc.index:
                        mf_score[t] += sc[t] * beta_i
            score = mf_score

        if eligible:
            score = score.reindex([t for t in eligible if t in score.index]).dropna()

        score = score.dropna()
        if score.empty:
            return None

        n = len(score)
        ranks = score.rank(ascending=False, method='min')
        w = (n - ranks + 1) / (n * (n+1) / 2)
        return w / w.sum()

    # Charia tickers
    charia_tickers = None
    if charia_results:
        from charia_screening import get_charia_compatible_tickers
        charia_tickers = get_charia_compatible_tickers(charia_results)

    # ── Simulation jour par jour ───────────────────────────────
    pf_values   = []   # portefeuille MF
    ch_values   = []   # portefeuille Charia
    bm_values   = []   # BRVM Composite (éqiupondéré)

    w_pf = None
    w_ch = None
    next_rebal_idx = 0
    val_pf = val_ch = val_bm = 100.0

    for date in cours.index:
        # Rebalancement
        if (next_rebal_idx < len(rebal_dates) and
                date >= rebal_dates[next_rebal_idx]):
            w_pf = compute_weights_at(date)
            if charia_tickers:
                w_ch = compute_weights_at(date, eligible=charia_tickers)
            next_rebal_idx += 1

        # Rendements du jour — extraction scalaire garantie
        day_ret_raw = ret.loc[date]
        if isinstance(day_ret_raw, pd.DataFrame):
            day_ret = day_ret_raw.iloc[0].apply(pd.to_numeric, errors="coerce").fillna(0)
        else:
            day_ret = pd.to_numeric(day_ret_raw, errors="coerce").fillna(0)

        def port_ret(weights):
            if weights is None:
                return float(day_ret.mean())
            common = weights.index.intersection(day_ret.index)
            if common.empty:
                return 0.0
            w = pd.to_numeric(weights[common], errors="coerce").fillna(0)
            r = pd.to_numeric(day_ret[common],  errors="coerce").fillna(0)
            return float((w * r).sum())

        r_pf = port_ret(w_pf)
        r_ch = port_ret(w_ch) if (w_ch is not None and charia_tickers) else r_pf
        r_bm = float(day_ret.mean())

        val_pf *= (1 + r_pf)
        val_ch *= (1 + r_ch)
        val_bm *= (1 + r_bm)

        pf_values.append(val_pf)
        ch_values.append(val_ch)
        bm_values.append(val_bm)

    # ── Séries de performance ──────────────────────────────────
    idx = cours.index
    perf = pd.DataFrame({
        "Portefeuille MF":      pd.array(pf_values, dtype=float),
        "Portefeuille Charia":  pd.array(ch_values, dtype=float),
        "BRVM Composite":       pd.array(bm_values, dtype=float),
    }, index=idx)

    # ── Métriques ─────────────────────────────────────────────
    rf_daily = 0.06 / 252

    def metrics(series):
        s = pd.to_numeric(series, errors="coerce").replace([np.inf, -np.inf], np.nan).dropna()
        if len(s) < 2 or s.iloc[0] == 0:
            return {}
        rets = s.pct_change().replace([np.inf, -np.inf], np.nan).dropna()
        rets = rets.clip(-0.20, 0.30)
        if len(rets) < 5:
            return {}
        n_years = len(rets) / 252
        if n_years <= 0 or s.iloc[0] <= 0 or s.iloc[-1] <= 0:
            return {}
        cagr    = (s.iloc[-1] / s.iloc[0]) ** (1/n_years) - 1
        vol     = float(rets.std()) * np.sqrt(252)
        std_    = float(rets.std())
        sharpe  = float((rets.mean() - rf_daily) / std_ * np.sqrt(252)) \
                  if std_ > 0 else 0.0
        roll_max = s.cummax().replace(0, np.nan)
        dd       = ((s - roll_max) / roll_max).replace([np.inf,-np.inf], np.nan)
        max_dd   = float(dd.min()) if not dd.isna().all() else 0.0
        total_ret = float(s.iloc[-1] / s.iloc[0]) - 1

        # Sanity check
        if not np.isfinite(cagr) or not np.isfinite(vol):
            return {}

        return {
            "Rendement total":     f"{total_ret:+.2%}",
            "CAGR":                f"{cagr:+.2%}",
            "Volatilité annuelle": f"{vol:.2%}",
            "Ratio de Sharpe":     f"{sharpe:.3f}",
            "Max Drawdown":        f"{max_dd:.2%}",
            "_cagr":  cagr, "_vol":   vol,
            "_sharpe":sharpe, "_maxdd":max_dd, "_total":total_ret,
        }

    mets = {k: metrics(perf[k]) for k in perf.columns}

    # Alpha / Beta vs BRVM Composite
    def alpha_beta(port_series, bm_series):
        pr = pd.to_numeric(port_series, errors="coerce").pct_change().replace(
            [np.inf,-np.inf], np.nan).dropna().clip(-0.20, 0.30)
        br = pd.to_numeric(bm_series,   errors="coerce").pct_change().replace(
            [np.inf,-np.inf], np.nan).dropna().clip(-0.20, 0.30)
        common = pr.index.intersection(br.index)
        if len(common) < 20:
            return None, None
        pr, br = pr.loc[common], br.loc[common]
        bvar = float(br.var())
        if bvar <= 0 or not np.isfinite(bvar):
            return None, None
        beta  = float(pr.cov(br) / bvar)
        alpha = float((pr.mean() - beta * br.mean()) * 252)
        if not np.isfinite(alpha) or not np.isfinite(beta):
            return None, None
        return alpha, beta

    for k in ["Portefeuille MF", "Portefeuille Charia"]:
        a, b = alpha_beta(perf[k], perf["BRVM Composite"])
        if a is not None:
            mets[k]["Alpha annualisé"] = f"{a:+.2%}"
            mets[k]["Beta"]            = f"{b:.3f}"
            mets[k]["_alpha"]          = a
            mets[k]["_beta"]           = b

    return {"perf": perf, "metrics": mets, "rebal_dates": rebal_dates}


def compute_correlation_matrix(cours_df, window=252, min_coverage=0.5):
    """
    Matrice de corrélations des rendements sur une fenêtre glissante.
    Exclut les indices BRVM et les titres avec trop de données manquantes.
    """
    BENCH = {'Unnamed: 0','ANNEE','JOUR','Unnamed: 62','.BRVMCI','BRVM30',
             'BRVM PREST','BRVM-PRINC','BRVM-C TR','BRVM-CB','BRVM-CD',
             'BRVM-ENER','BRVM-SFIN','BRVM-SPUB','Date'}
    cours = cours_df.apply(pd.to_numeric, errors="coerce")
    cols  = [c for c in cours.columns if c not in BENCH]
    sub   = cours[cols].tail(window).ffill()
    # Filtre couverture
    cov   = sub.notna().mean()
    sub   = sub[cov[cov >= min_coverage].index]
    ret   = sub.pct_change().clip(-0.20, 0.30).dropna(how="all")
    return ret.corr()


def cluster_tickers(corr_matrix, max_corr=0.70):
    """
    Clustering hiérarchique Ward sur la matrice de corrélations.
    Retourne un dict {ticker: cluster_id} et la liste ordonnée des tickers.
    """
    from scipy.cluster.hierarchy import linkage, fcluster
    from scipy.spatial.distance import squareform

    # Nettoyer la matrice : remplacer NaN par 0, forcer symétrie exacte
    corr = corr_matrix.copy()
    corr = corr.fillna(0)
    corr_vals = corr.values.astype(float)

    # Forcer symétrie parfaite : moyenne des deux triangles
    corr_sym = (corr_vals + corr_vals.T) / 2
    np.fill_diagonal(corr_sym, 1.0)

    # Distance = 1 - corrélation, bornée [0, 2]
    dist = np.clip(1 - corr_sym, 0, 2)
    np.fill_diagonal(dist, 0.0)

    # Forcer symétrie exacte à la précision flottante
    dist = (dist + dist.T) / 2
    np.fill_diagonal(dist, 0.0)

    tickers = corr_matrix.columns.tolist()

    try:
        condensed = squareform(dist, checks=False)
        Z         = linkage(condensed, method="ward")
        labels    = fcluster(Z, t=(1 - max_corr), criterion="distance")
    except Exception:
        # Fallback : un seul cluster
        labels = np.ones(len(tickers), dtype=int)
        Z      = None

    order = np.argsort(labels)
    return {tickers[i]: int(labels[i]) for i in range(len(tickers))}, \
           [tickers[i] for i in order], Z


def sector_allocation(weights, sector_map, all_tickers):
    """
    Calcule la répartition sectorielle d'un portefeuille.
    weights : Series {ticker: poids}
    Retourne Series {secteur: poids_total}
    """
    alloc = {}
    for t, w in weights.items():
        sec = sector_map.get(t.upper(), "Autre")
        alloc[sec] = alloc.get(sec, 0) + float(w)
    return pd.Series(alloc).sort_values(ascending=False)


def benchmark_sector_weights(sector_map, cours_df, date=None):
    """
    Poids sectoriels du benchmark (BRVM Composite équipondéré).
    Retourne Series {secteur: poids}
    """
    BENCH = {'Unnamed: 0','ANNEE','JOUR','Unnamed: 62','.BRVMCI','BRVM30',
             'BRVM PREST','BRVM-PRINC','BRVM-C TR','BRVM-CB','BRVM-CD',
             'BRVM-ENER','BRVM-SFIN','BRVM-SPUB','Date'}
    cols = [c for c in cours_df.columns if c not in BENCH]
    # Filtrer les titres avec cours actif
    if date:
        sub = cours_df.loc[cours_df.index <= pd.to_datetime(date), cols]
    else:
        sub = cours_df[cols]
    active = sub.tail(5).notna().any()
    active_tickers = active[active].index.tolist()
    n = len(active_tickers)
    if n == 0:
        return pd.Series()
    w_each = 1.0 / n
    alloc  = {}
    for t in active_tickers:
        sec = sector_map.get(t.upper(), "Autre")
        alloc[sec] = alloc.get(sec, 0) + w_each
    return pd.Series(alloc).sort_values(ascending=False)


def sector_performance(cours_df, sector_map, start_date, end_date):
    """
    Performance de chaque secteur sur la période (rendement équipondéré).
    """
    BENCH = {'Unnamed: 0','ANNEE','JOUR','Unnamed: 62','.BRVMCI','BRVM30',
             'BRVM PREST','BRVM-PRINC','BRVM-C TR','BRVM-CB','BRVM-CD',
             'BRVM-ENER','BRVM-SFIN','BRVM-SPUB','Date'}
    cours = cours_df.apply(pd.to_numeric, errors="coerce")
    cols  = [c for c in cours.columns if c not in BENCH]
    sub   = cours[cols]
    sub   = sub[(sub.index >= pd.to_datetime(start_date)) &
                (sub.index <= pd.to_datetime(end_date))]
    sub   = sub.ffill()

    sect_ret = {}
    for sec in set(sector_map.values()):
        tickers = [t for t, s in sector_map.items() if s == sec
                   and t in sub.columns]
        if not tickers:
            continue
        prices  = sub[tickers].dropna(how="all")
        if len(prices) < 2:
            continue
        rets    = prices.pct_change().clip(-0.20, 0.30).mean(axis=1)
        cumret  = (1 + rets).cumprod()
        sect_ret[sec] = cumret

    return pd.DataFrame(sect_ret) if sect_ret else pd.DataFrame()


# ─── TABS ─────────────────────────────────────────────────────
t1, t2, t3, t4, t5, t6, t7, t8, t9, t10, t11 = st.tabs([
    "💰 Value", "🚀 Momentum", "📉 Volatilité", "💸 Dividende",
    "💧 Liquidité", "🔢 Indice MF", "📂 Portefeuille",
    "📈 Valorisation", "📊 Backtesting",
    "🔗 Corrélations & Diversification", "ℹ️ Données"])

# ══ VALUE ══════════════════════════════════════════════════════
with t1:
    st.markdown("<span class='pill'>Étape 1 · Facteur Value</span><p class='sh'>Valorisation relative au cours</p>", unsafe_allow_html=True)
    st.markdown("""<div class='fbox'>
    F_value(t,T) = Σ w_j · m_j(t,T) / max_{E_t}(m_j(t,T))<br><br>
    B/P  = (Capitaux propres / Nb titres) / Cours moyen &nbsp;→&nbsp; score ↑ = sous-évalué ✓<br>
    E/P  = (Résultat net / Nb titres) / Cours moyen &nbsp;&nbsp;&nbsp;&nbsp;→&nbsp; inverse de P/E  ✓<br>
    FCF/P = (FCF / Nb titres) / Cours moyen<br>
    CA/P  = (CA / Nb titres) / Cours moyen
    </div>""", unsafe_allow_html=True)

    # ── Paramètres de période ──────────────────────────────────
    st.markdown("**📅 Période de calcul du cours moyen**")
    vd1, vd2, vd3 = st.columns([1,1,1])
    with vd1:
        cours_min = data["cours"].index.min().date()
        cours_max = data["cours"].index.max().date()
        v_start_default = max(cours_min, min(cours_max,
                          pd.Timestamp(f"{selected_year}-01-01").date()))
        v_date_start = st.date_input("Date début", value=v_start_default,
                                      min_value=cours_min, max_value=cours_max, key="v_d1")
    with vd2:
        v_end_default = max(cours_min, min(cours_max,
                        pd.Timestamp(f"{selected_year}-12-31").date()))
        v_date_end   = st.date_input("Date fin", value=v_end_default,
                                      min_value=cours_min, max_value=cours_max, key="v_d2")
    with vd3:
        st.markdown(f"<br><span style='font-size:11px;color:#64748b;'>"
                    f"Fondamentaux année : <b>{selected_year}</b></span>", unsafe_allow_html=True)

    # ── Pondérations ───────────────────────────────────────────
    st.markdown("**⚖️ Pondérations des métriques**")
    mc1, mc2, mc3, mc4, mc5 = st.columns(5)
    w_bp   = mc1.number_input("B/P  (CP/n÷cours)",    0.0, 1.0, 0.20, 0.05, key="wbp")
    w_eps  = mc2.number_input("E/P  (RN/n÷cours)",    0.0, 1.0, 0.20, 0.05, key="wep")
    w_fcf  = mc3.number_input("FCF/P (FCF/n÷cours)",  0.0, 1.0, 0.20, 0.05, key="wfcf")
    w_ca   = mc4.number_input("CA/P  (CA/n÷cours)",   0.0, 1.0, 0.20, 0.05, key="wca")
    w_ebit = mc5.number_input("EBIT/P (Rex/n÷cours)", 0.0, 1.0, 0.20, 0.05, key="webit")

    ws = round(w_bp + w_eps + w_fcf + w_ca + w_ebit, 4)
    if abs(ws - 1.0) > 0.01:
        st.warning(f"⚠️ Somme des poids = {ws:.2f} ≠ 1.0")
    else:
        st.success(f"✅ Somme des poids = {ws:.2f}")

    # Mémorisé pour la présentation PowerPoint
    st.session_state.ppt_poids_value = {
        "B/P": w_bp, "E/P": w_eps, "FCF/P": w_fcf,
        "CA/P": w_ca, "EBIT/P": w_ebit,
    }

    if st.button("⚙️ Calculer le Facteur Value", type="primary"):
        metrics_v = ["B/P  (CP/n÷cours)", "E/P  (RN/n÷cours)",
                     "FCF/P (FCF/n÷cours)", "CA/P  (CA/n÷cours)",
                     "EBIT/P (Rex/n÷cours)"]
        weights_v = dict(zip(metrics_v, [w_bp, w_eps, w_fcf, w_ca, w_ebit]))
        res = compute_value_factor(data, selected_year, weights_v,
                                   date_start=v_date_start, date_end=v_date_end)
        if res is not None:
            fr["Value"] = res
            st.success(f"✅ {len(res)} titres scorés · cours moyen {v_date_start} → {v_date_end} · fondamentaux {selected_year}")
        else:
            st.error("Données insuffisantes pour la période et l'année sélectionnées.")

    if "Value" in fr:
        res = fr["Value"]
        m1, m2, m3, m4 = st.columns(4)
        m1.metric("Titres scorés",  len(res))
        m2.metric("Score max",      f"{res['Score Value'].max():.4f}")
        m3.metric("N°1 Value",      res.index[0])
        m4.metric("Score moyen",    f"{res['Score Value'].mean():.4f}")

        st.plotly_chart(score_bar(res["Score Value"], "#06b6d4"), width="stretch")

        metrics_v = ["B/P  (CP/n÷cours)", "E/P  (RN/n÷cours)",
                     "FCF/P (FCF/n÷cours)", "CA/P  (CA/n÷cours)",
                     "EBIT/P (Rex/n÷cours)"]
        all_possible = ["Score Value"] + metrics_v + ["Cours moyen", "Période"]
        show_cols = [c for c in all_possible if c in res.columns]
        disp = res[show_cols].reset_index().rename(columns={"index": "Ticker"})
        disp.insert(0, "Rang", range(1, len(disp) + 1))
        fmt = {"Score Value": "{:.4f}", "Cours moyen": "{:,.1f}"}
        fmt.update({m: "{:.6f}" for m in metrics_v})
        st.dataframe(disp.style.format(fmt).bar(subset=["Score Value"],
                     color=["#1e3a5f", "#3b82f6"]),
                     width="stretch", hide_index=True)

        buf = io.BytesIO()
        disp.to_excel(buf, index=False)
        st.download_button("⬇️ Exporter Value (Excel)", buf.getvalue(),
                           f"value_{selected_year}_{v_date_start}_{v_date_end}.xlsx",
                           mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

# ══ MOMENTUM ═══════════════════════════════════════════════════
with t2:
    st.markdown("<span class='pill'>Étape 1 · Facteur Momentum</span><p class='sh'>Dynamique des cours — 6 horizons</p>", unsafe_allow_html=True)
    st.markdown("""<div class='fbox'>
    F_mom(t,T) = Σ w_h · rdt_moyen_h(t,T) / max_{E_t}(rdt_moyen_h)<br>
    Une seule plage globale · les 6 horizons calculent leur rendement moyen sur cette fenêtre
    </div>""", unsafe_allow_html=True)

    c_min = data["cours"].index.min().date()
    c_max = data["cours"].index.max().date()

    # ── Plage globale unique ──────────────────────────────────
    st.markdown("**📅 Plage de dates globale**")
    st.caption("Tous les horizons (Journalier, Hebdo, Mensuel...) calculent leur rendement moyen sur cette fenêtre.")
    mg1, mg2, mg3 = st.columns([1, 1, 1])
    with mg1:
        mom_global_start = st.date_input(
            "Date début", key="mom_global_start",
            value=max(c_min, min(c_max, (pd.Timestamp(c_max) - pd.Timedelta(days=365)).date())),
            min_value=c_min, max_value=c_max
        )
    with mg2:
        mom_global_end = st.date_input(
            "Date fin", key="mom_global_end",
            value=c_max, min_value=c_min, max_value=c_max
        )
    with mg3:
        if mom_global_start < mom_global_end:
            n_cal = (mom_global_end - mom_global_start).days
            # Nombre de jours de trading sur la période
            cours_tmp = data["cours"]
            n_trd = ((cours_tmp.index >= pd.to_datetime(mom_global_start)) &
                     (cours_tmp.index <= pd.to_datetime(mom_global_end))).sum()
            st.markdown("<br>", unsafe_allow_html=True)
            st.success(f"✅ **{n_cal}** jours cal. · **{n_trd}** jours trading")
        else:
            st.markdown("<br>", unsafe_allow_html=True)
            st.error("⚠️ Date début ≥ Date fin")

    # ── Pondérations par horizon ──────────────────────────────
    st.markdown("**⚖️ Poids par horizon**")
    HORIZON_LABELS = ["Journalier","Hebdo","Mensuel","Trimestriel","Semestriel","Annuel"]
    wh_cols = st.columns(6)
    horizon_weights = {}
    for i, h in enumerate(HORIZON_LABELS):
        w = wh_cols[i].number_input(h, 0.0, 1.0, round(1/6, 4), 0.01, key=f"mom_w_{h}")
        horizon_weights[h] = w

    w_mom_sum = round(sum(horizon_weights.values()), 4)
    if abs(w_mom_sum - 1.0) > 0.01:
        st.warning(f"⚠️ Σ poids = {w_mom_sum:.2f} ≠ 1.0 — renormalisés automatiquement")
    else:
        st.success(f"✅ Σ poids = {w_mom_sum:.2f}")

    if st.button("⚙️ Calculer le Momentum", type="primary"):
        if mom_global_start >= mom_global_end:
            st.error("Plage de dates invalide.")
        else:
            # La même plage pour tous les horizons
            horizon_ranges = {h: (mom_global_start, mom_global_end) for h in HORIZON_LABELS}
            res = compute_momentum_factor(data, horizon_ranges, horizon_weights)
            if res is not None:
                fr["Momentum"] = res
                st.success(f"✅ {len(res)} titres scorés · plage {mom_global_start} → {mom_global_end}")
            else:
                st.error("Données insuffisantes pour la période sélectionnée.")

    if "Momentum" in fr:
        res = fr["Momentum"]
        m1, m2, m3 = st.columns(3)
        m1.metric("Titres",    len(res))
        m2.metric("N°1",       res.index[0])
        m3.metric("Score max", f"{res['Score Momentum'].max():.4f}")

        st.plotly_chart(score_bar(res["Score Momentum"], "#8b5cf6"), width="stretch")

        rdt_c = [c for c in res.columns if "Rdt" in c]
        disp2 = res[["Score Momentum"] + rdt_c].head(20).reset_index().rename(columns={"index": "Ticker"})
        disp2.insert(0, "Rang", range(1, len(disp2)+1))
        st.dataframe(disp2.style.format(
            {"Score Momentum": "{:.4f}"} | {c: "{:.4%}" for c in rdt_c}
        ), width="stretch", hide_index=True)

        buf = io.BytesIO()
        disp2.to_excel(buf, index=False)
        st.download_button("⬇️ Exporter Momentum (Excel)", buf.getvalue(),
                           "momentum.xlsx",
                           mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

# ══ VOLATILITÉ ═════════════════════════════════════════════════
with t3:
    st.markdown("<span class='pill'>Étape 1 · Facteur Volatilité</span><p class='sh'>Faible volatilité — Inversion</p>", unsafe_allow_html=True)
    st.markdown("""<div class='fbox'>F_vol(t,T) = min_{E}(σ) / σ(T) &nbsp;·&nbsp; Score élevé = titre stable</div>""", unsafe_allow_html=True)
    window_v = st.slider("Fenêtre (jours de trading)", 60, 504, 252, 21)

    if st.button("⚙️ Calculer la Volatilité", type="primary"):
        res = compute_volatility_factor(data, str(date_ref), window_v)
        fr["Volatilité"] = res
        st.success(f"✅ {len(res)} titres scorés")

    if "Volatilité" in fr:
        res = fr["Volatilité"]
        m1,m2,m3 = st.columns(3)
        m1.metric("Titre le + stable", res.index[0])
        m2.metric("σ min", f"{res['Écart-type σ'].min():.4%}")
        m3.metric("σ moy", f"{res['Écart-type σ'].mean():.4%}")

        l,r = st.columns(2)
        with l:
            st.markdown("**Score (inversé) — Top 25**")
            st.plotly_chart(score_bar(res["Score Volatilité"], "#ef4444"), width="stretch")
        with r:
            st.markdown("**Volatilité annualisée (σ×√252)**")
            rv = res.sort_values("Écart-type σ")
            fig2 = go.Figure(go.Bar(x=rv.index, y=rv["σ annualisée"],
                                    marker=dict(color=rv["σ annualisée"],
                                                colorscale=[[0,"#10b981"],[0.5,"#f59e0b"],[1,"#ef4444"]])))
            fig2.update_layout(**{**PLOT_LAYOUT,"height":360,"yaxis":dict(gridcolor="#1e2d45",tickformat=".1%")})
            st.plotly_chart(fig2, width="stretch")

# ══ DIVIDENDE ══════════════════════════════════════════════════
with t4:
    st.markdown("<span class='pill'>Étape 1 · Facteur Dividende</span><p class='sh'>Dividend Yield = Dividende annuel / Cours moyen</p>", unsafe_allow_html=True)
    st.markdown("""<div class='fbox'>
    F_div(t,T) = 1.0 × DY(t,T) / max_{E_t}(DY(t,T))<br>
    Métrique unique (w = 100%) : DY = Dividende annuel versé / Cours moyen sur la période
    </div>""", unsafe_allow_html=True)

    div_years = sorted(data["dividendes"]["Date"].dropna().astype(int).unique(), reverse=True)
    dd1, dd2, dd3 = st.columns([1, 1, 1])
    with dd1:
        div_yr = st.selectbox("Année du dividende", div_years, key="div_yr")
    with dd2:
        d_cours_min = data["cours"].index.min().date()
        d_cours_max = data["cours"].index.max().date()
        d_start_default = max(d_cours_min, min(d_cours_max,
                          pd.Timestamp(f"{div_years[0]}-01-01").date()))
        d_date_start = st.date_input("Cours moyen — Date début",
                                      value=d_start_default,
                                      min_value=d_cours_min,
                                      max_value=d_cours_max, key="dd1")
    with dd3:
        d_end_default = max(d_cours_min, min(d_cours_max,
                        pd.Timestamp(f"{div_years[0]}-12-31").date()))
        d_date_end = st.date_input("Cours moyen — Date fin",
                                    value=d_end_default,
                                    min_value=d_cours_min,
                                    max_value=d_cours_max, key="dd2")

    if st.button("⚙️ Calculer le Dividende", type="primary"):
        res = compute_dividend_factor(data, div_yr,
                                       date_start=d_date_start, date_end=d_date_end)
        if res is not None:
            fr["Dividende"] = res
            paying = len(res[res["Dividend Yield"] > 0])
            st.success(f"✅ {len(res)} titres · {paying} payeurs · cours moyen {d_date_start} → {d_date_end}")
        else:
            st.error("Données insuffisantes pour la période sélectionnée.")

    if "Dividende" in fr:
        res = fr["Dividende"]
        paying = res[res["Dividend Yield"] > 0]
        m1, m2, m3 = st.columns(3)
        m1.metric("Payeurs de dividende", len(paying))
        m2.metric("Yield max", f"{res['Dividend Yield'].max():.2%}")
        m3.metric("N°1 Dividende", res.index[0])

        fig_d = go.Figure(go.Bar(
            x=res.index, y=res["Dividend Yield"],
            marker=dict(color=res["Dividend Yield"],
                        colorscale=[[0,"#1e2d45"],[1,"#f59e0b"]]),
            text=[f"{v:.2%}" for v in res["Dividend Yield"]],
            textposition="outside", textfont=dict(size=9, color="#94a3b8")))
        fig_d.update_layout(**{**PLOT_LAYOUT, "height": 360,
                               "yaxis": dict(gridcolor="#1e2d45", tickformat=".1%")})
        st.plotly_chart(fig_d, width="stretch")

        disp_d = res.reset_index().rename(columns={"index": "Ticker"})
        disp_d.insert(0, "Rang", range(1, len(disp_d)+1))
        st.dataframe(disp_d.style.format({
            "Score Dividende": "{:.4f}",
            "Dividend Yield":  "{:.4%}",
            "Cours moyen":     "{:,.1f}",
        }), width="stretch", hide_index=True)

        buf = io.BytesIO()
        disp_d.to_excel(buf, index=False)
        st.download_button("⬇️ Exporter Dividende (Excel)", buf.getvalue(),
                           f"dividende_{div_yr}.xlsx",
                           mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

# ══ LIQUIDITÉ ══════════════════════════════════════════════════
with t5:
    st.markdown("<span class='pill'>Étape 1 · Facteur Liquidité</span><p class='sh'>Volume moyen transigé sur la période</p>", unsafe_allow_html=True)
    st.markdown("""<div class='fbox'>
    F_liq(t,T) = 1.0 × Vol_moy(T) / max_{E_t}(Vol_moy)<br>
    Métrique unique (w = 100%) : volume moyen transigé calculé sur la plage de dates choisie
    </div>""", unsafe_allow_html=True)

    ll1, ll2 = st.columns(2)
    with ll1:
        l_date_start = st.date_input("Date début",
                                      value=data["volumes"].index.min().date(),
                                      min_value=data["volumes"].index.min().date(),
                                      max_value=data["volumes"].index.max().date(), key="ld1")
    with ll2:
        l_date_end   = st.date_input("Date fin",
                                      value=data["volumes"].index.max().date(),
                                      min_value=data["volumes"].index.min().date(),
                                      max_value=data["volumes"].index.max().date(), key="ld2")

    if st.button("⚙️ Calculer la Liquidité", type="primary"):
        res = compute_liquidity_factor(data, date_start=l_date_start, date_end=l_date_end)
        if res is not None:
            fr["Liquidité"] = res
            st.success(f"✅ {len(res)} titres scorés · période {l_date_start} → {l_date_end}")
        else:
            st.error("Données insuffisantes pour la période sélectionnée.")

    if "Liquidité" in fr:
        res = fr["Liquidité"]
        m1, m2, m3 = st.columns(3)
        m1.metric("Titre le + liquide", res.index[0])
        m2.metric("Vol. moyen max",  f"{res['Volume moyen'].max()/1e6:.1f} M FCFA")
        m3.metric("Score max",       f"{res['Score Liquidité'].max():.4f}")

        fig_l = go.Figure(go.Bar(
            x=res.index, y=res["Volume moyen"] / 1e6,
            marker=dict(color=res["Score Liquidité"],
                        colorscale=[[0,"#1e2d45"],[1,"#06b6d4"]]),
            text=(res["Volume moyen"]/1e6).round(1),
            textposition="outside", textfont=dict(size=9, color="#94a3b8"),
        ))
        fig_l.update_layout(**{**PLOT_LAYOUT, "height": 360,
                               "yaxis": dict(gridcolor="#1e2d45", title="Volume moy. (M FCFA)")})
        st.plotly_chart(fig_l, width="stretch")

        disp_l = res[["Score Liquidité","Volume moyen"]].reset_index().rename(columns={"index":"Ticker"})
        disp_l.insert(0, "Rang", range(1, len(disp_l)+1))
        st.dataframe(disp_l.style.format({
            "Score Liquidité": "{:.4f}",
            "Volume moyen":    "{:,.0f}",
        }), width="stretch", hide_index=True)

        buf = io.BytesIO()
        disp_l.to_excel(buf, index=False)
        st.download_button("⬇️ Exporter Liquidité (Excel)", buf.getvalue(),
                           f"liquidite_{l_date_start}_{l_date_end}.xlsx",
                           mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

# ══ INDICE MULTIFACTORIEL ══════════════════════════════════════
with t6:
    st.markdown("<span class='pill'>Étape 2</span><p class='sh'>Indice Multifactoriel</p>", unsafe_allow_html=True)
    st.markdown("""<div class='fbox'>MF(t,T) = Σ_{i=1}^{5} β_i · F_i(t,T) &nbsp;·&nbsp; Σ β_i = 1<br>
    Calibrez les β manuellement via la sidebar, ou laissez le ML les optimiser automatiquement</div>""",
    unsafe_allow_html=True)

    betas_mf = st.session_state.get("betas",
               {"Value":0.20,"Momentum":0.20,"Volatilité":0.20,"Dividende":0.20,"Liquidité":0.20})
    computed = list(fr.keys())
    CLRS  = {"Value":"#3b82f6","Momentum":"#8b5cf6","Volatilité":"#ef4444",
             "Dividende":"#f59e0b","Liquidité":"#06b6d4"}
    ICONS = {"Value":"💰","Momentum":"🚀","Volatilité":"📉","Dividende":"💸","Liquidité":"💧"}

    if not computed:
        st.info("👈 Calculez au moins un facteur (onglets 💰 🚀 📉 💸 💧) avant de continuer.")
    else:
        st.success(f"✅ Facteurs calculés : {', '.join(computed)}")

        # ── Choix du mode de calibration des β ────────────────────
        st.markdown("---")
        st.markdown("**⚖️ Mode de calibration des β_i**")
        beta_mode = st.radio(
            "Mode β",
            ["🎛️ Manuel", "🤖 Automatique"],
            horizontal=True,
            label_visibility="collapsed",
        )

        # ══════════════════════════════════════════════════════════
        # MODE A — MANUEL
        # ══════════════════════════════════════════════════════════
        if beta_mode == "🎛️ Manuel":
            st.caption("Les β sont ceux définis dans la barre latérale ←")
            bc = st.columns(5)
            for i, fname in enumerate(["Value","Momentum","Volatilité","Dividende","Liquidité"]):
                with bc[i]:
                    st.markdown(
                        f"<div style='background:#161d2e;border:1px solid {CLRS[fname]};"
                        f"border-radius:8px;padding:10px;text-align:center;'>"
                        f"<div style='font-size:16px'>{ICONS[fname]}</div>"
                        f"<div style='font-size:10px;color:#94a3b8;'>{fname}</div>"
                        f"<div style='font-size:20px;font-weight:800;color:{CLRS[fname]};'>"
                        f"{betas_mf.get(fname,0):.2f}</div>"
                        f"<div style='font-size:10px;color:#64748b;'>"
                        f"{'✓' if fname in computed else '✗'}</div></div>",
                        unsafe_allow_html=True
                    )
            bs_mf = round(sum(betas_mf.values()), 4)
            if abs(bs_mf - 1.0) > 0.01:
                st.warning(f"⚠️ Σβ = {bs_mf:.2f} — ajustez les curseurs dans la sidebar")

        # ══════════════════════════════════════════════════════════
        # MODE B — AUTOMATIQUE (3 méthodes distinctes)
        # ══════════════════════════════════════════════════════════
        else:
            if not ML_AVAILABLE:
                st.error("❌ scikit-learn non installé. Ajoutez `scikit-learn>=1.3.0` dans requirements.txt.")
            else:
                # ── Sélection de la méthode ────────────────────────────
                st.markdown("**🔬 Choisissez une méthode d'optimisation**")
                methode = st.radio(
                    "Méthode",
                    [
                        "① OLS — Régression sur rendements historiques",
                        "② Walk-forward — Sharpe glissant",
                        "③ ML — Random Forest + Gradient Boosting",
                    ],
                    label_visibility="collapsed",
                )

                METHODE_INFO = {
                    "① OLS — Régression sur rendements historiques": (
                        "Les β_i sont les coefficients d'une régression linéaire (moindres carrés) "
                        "entre les scores factoriels F_i(T) et les rendements réalisés. "
                        "β élevé = facteur qui explique le mieux les rendements historiques."
                    ),
                    "② Walk-forward — Sharpe glissant": (
                        "La période est découpée en fenêtres glissantes. Dans chaque fenêtre, "
                        "la corrélation score↔rendement mesure la prédictivité de chaque facteur. "
                        "β_i = moyenne des corrélations normalisées sur toutes les fenêtres."
                    ),
                    "③ ML — Random Forest + Gradient Boosting": (
                        "Deux modèles ML (Random Forest et Gradient Boosting) apprennent quels "
                        "facteurs ont le mieux prédit les rendements. "
                        "β_i = moyenne des importances RF et GB, normalisée."
                    ),
                }
                st.info(METHODE_INFO[methode])

                # ── Paramètres communs ─────────────────────────────────
                st.markdown("---")
                st.markdown("**📅 Fenêtres de calcul**")
                ml_c1, ml_c2 = st.columns(2)
                c_min = data["cours"].index.min().date()
                c_max = data["cours"].index.max().date()

                with ml_c1:
                    st.markdown("**📐 Features X — Scores factoriels**")
                    st.caption("Scores F_i(T) recalculés sur cette plage")
                    ml_ts = st.date_input("Début features", key="ml_ts",
                        value=max(c_min, min(c_max, pd.Timestamp("2019-01-01").date())),
                        min_value=c_min, max_value=max(c_max, datetime.date.today()))
                    ml_te = st.date_input("Fin features", key="ml_te",
                        value=max(c_min, min(c_max, pd.Timestamp("2023-12-31").date())),
                        min_value=c_min, max_value=max(c_max, datetime.date.today()))
                    fund_years = data.get("fundamental_years", [2024])
                    ml_year = st.selectbox("Année fondamentaux", fund_years, key="ml_year")

                with ml_c2:
                    st.markdown("**🎯 Cible Y — Rendements réalisés**")
                    st.caption("Rendement total (P_fin - P_deb) / P_deb")
                    ml_tgs = st.date_input("Début cible", key="ml_tgs",
                        value=max(c_min, min(c_max, pd.Timestamp("2024-01-01").date())),
                        min_value=c_min, max_value=max(c_max, datetime.date.today()))
                    ml_tge = st.date_input("Fin cible", key="ml_tge",
                        value=c_max, min_value=c_min, max_value=max(c_max, datetime.date.today()))
                    st.markdown("<br>", unsafe_allow_html=True)
                    if ml_tgs < ml_tge:
                        gap = (ml_tgs - ml_te).days if ml_te < ml_tgs else 0
                        if gap > 0:
                            st.success(f"✅ Écart features→cible : {gap} jours")
                        else:
                            st.warning("⚠️ Fenêtres qui se chevauchent")

                # Paramètre spécifique ML
                n_trees = 200
                if "③ ML" in methode:
                    n_trees = st.slider("Nombre d'arbres (RF + GB)", 50, 500, 200, 50,
                                        key="ml_ntrees")

                apply_auto = st.toggle(
                    "Appliquer β à la sidebar automatiquement",
                    value=True, key="ml_auto"
                )

                # ── Bouton de lancement ────────────────────────────────
                lbl_btn = {
                    "① OLS":  "📐 Lancer la régression OLS",
                    "② Walk": "📈 Lancer le Walk-forward",
                    "③ ML":   "🤖 Lancer le ML (RF + GB)",
                }
                btn_label = next(v for k,v in lbl_btn.items() if k[:4] in methode)

                if st.button(btn_label, type="primary"):
                    if ml_ts >= ml_te:
                        st.error("Fenêtre features invalide (début ≥ fin).")
                    elif ml_tgs >= ml_tge:
                        st.error("Fenêtre cible invalide (début ≥ fin).")
                    else:
                        betas_opt = None
                        extra_info = None

                        if "① OLS" in methode:
                            with st.spinner("Régression OLS en cours..."):
                                betas_opt, extra_info = optimize_betas_ols(
                                    data, ml_ts, ml_te, ml_tgs, ml_tge, ml_year)
                            if betas_opt:
                                r2 = extra_info.get("r2", 0) if extra_info else 0
                                st.success(f"✅ OLS terminé · R² = {r2:.4f} · "
                                           f"{extra_info.get('n_obs',0)} observations")

                        elif "② Walk" in methode:
                            with st.spinner("Walk-forward Sharpe en cours..."):
                                betas_opt, extra_info = optimize_betas_walkforward(
                                    data, ml_ts, ml_te, ml_tgs, ml_tge, ml_year)
                            if betas_opt:
                                nw = extra_info.get("n_windows", 0) if extra_info else 0
                                st.success(f"✅ Walk-forward terminé · {nw} fenêtres calculées")

                        elif "③ ML" in methode:
                            with st.spinner("Random Forest + Gradient Boosting en cours..."):
                                betas_opt, ml_res, ml_ds = optimize_betas_ml(
                                    data=data,
                                    train_start=ml_ts, train_end=ml_te,
                                    target_start=ml_tgs, target_end=ml_tge,
                                    year=ml_year, n_estimators=n_trees
                                )
                                extra_info = ml_res
                                st.session_state.ml_results = ml_res
                                st.session_state.ml_dataset = ml_ds
                            if betas_opt and ml_res:
                                r2_rf = ml_res["Random Forest"]["r2"]
                                r2_gb = ml_res["Gradient Boosting"]["r2"]
                                st.success(f"✅ ML terminé · R² RF={r2_rf:.4f} · "
                                           f"R² GB={r2_gb:.4f} · "
                                           f"{len(ml_ds['tickers']) if ml_ds else 0} titres")

                        if betas_opt:
                            st.session_state.ml_betas   = betas_opt
                            st.session_state.ml_methode = methode
                            if apply_auto:
                                km = {"Value":"sv_val","Momentum":"sv_mom",
                                      "Volatilité":"sv_vol","Dividende":"sv_div",
                                      "Liquidité":"sv_liq"}
                                for f, b in betas_opt.items():
                                    if f in km:
                                        st.session_state[km[f]] = round(float(b), 4)
                                st.rerun()
                        else:
                            st.error("Données insuffisantes. Vérifiez les fenêtres "
                                     "et que les facteurs sont calculés.")

                # ── Résultats de la méthode choisie ───────────────────
                if "ml_betas" in st.session_state and st.session_state.ml_betas:
                    betas_opt    = st.session_state.ml_betas
                    methode_used = st.session_state.get("ml_methode", methode)

                    st.markdown("---")
                    st.markdown(f"**β optimaux — {methode_used}**")

                    FACTORS = ["Value","Momentum","Volatilité","Dividende","Liquidité"]

                    # Cards β
                    b_cols = st.columns(5)
                    for i, fname in enumerate(FACTORS):
                        bv = betas_opt.get(fname, 0)
                        with b_cols[i]:
                            st.markdown(
                                f"<div style='background:#161d2e;border:1px solid {CLRS[fname]};"
                                f"border-radius:8px;padding:10px;text-align:center;'>"
                                f"<div style='font-size:16px'>{ICONS[fname]}</div>"
                                f"<div style='font-size:10px;color:#94a3b8;'>{fname}</div>"
                                f"<div style='font-size:22px;font-weight:800;color:{CLRS[fname]};'>"
                                f"{bv:.3f}</div>"
                                f"<div style='font-size:10px;color:#64748b;'>{bv*100:.1f}%</div>"
                                f"</div>", unsafe_allow_html=True
                            )

                    # Graphique β optimaux vs sidebar actuels
                    st.markdown("**β optimaux vs β sidebar actuels**")
                    cur = st.session_state.get("betas", {f: 0.20 for f in FACTORS})
                    x_lbl = [f"{ICONS.get(f,'')} {f}" for f in FACTORS]
                    fig_cmp = go.Figure()
                    fig_cmp.add_trace(go.Bar(
                        name="β optimaux", x=x_lbl,
                        y=[betas_opt.get(f,0) for f in FACTORS],
                        marker_color="#3b82f6", opacity=0.85
                    ))
                    fig_cmp.add_trace(go.Bar(
                        name="β sidebar", x=x_lbl,
                        y=[cur.get(f,0) for f in FACTORS],
                        marker_color="#475569", opacity=0.6
                    ))
                    fig_cmp.update_layout(
                        barmode="group",
                        paper_bgcolor="rgba(0,0,0,0)", plot_bgcolor="rgba(0,0,0,0)",
                        font=dict(color="#94a3b8", family="JetBrains Mono"), height=300,
                        legend=dict(orientation="h", y=1.1, bgcolor="rgba(0,0,0,0)"),
                        margin=dict(l=10,r=10,t=40,b=30),
                        xaxis=dict(gridcolor="#1e2d45"),
                        yaxis=dict(gridcolor="#1e2d45", title="β_i"),
                    )
                    st.plotly_chart(fig_cmp, width="stretch")

                    # Détail ML si disponible
                    if "③ ML" in methode_used and st.session_state.get("ml_results"):
                        ml_res = st.session_state.ml_results
                        st.markdown("**Détail ML — Importance RF vs GB**")
                        factors_ord = FACTORS
                        rf_imp = ml_res["Random Forest"]["importances"]
                        gb_imp = ml_res["Gradient Boosting"]["importances"]
                        fig_ml = go.Figure()
                        fig_ml.add_trace(go.Bar(name="Random Forest", x=x_lbl,
                            y=[rf_imp.get(f,0) for f in factors_ord],
                            marker_color="#3b82f6", opacity=0.8))
                        fig_ml.add_trace(go.Bar(name="Gradient Boosting", x=x_lbl,
                            y=[gb_imp.get(f,0) for f in factors_ord],
                            marker_color="#8b5cf6", opacity=0.8))
                        fig_ml.update_layout(barmode="group",
                            paper_bgcolor="rgba(0,0,0,0)", plot_bgcolor="rgba(0,0,0,0)",
                            font=dict(color="#94a3b8", family="JetBrains Mono"), height=280,
                            legend=dict(orientation="h", y=1.1, bgcolor="rgba(0,0,0,0)"),
                            margin=dict(l=10,r=10,t=40,b=30),
                            xaxis=dict(gridcolor="#1e2d45"),
                            yaxis=dict(gridcolor="#1e2d45"))
                        st.plotly_chart(fig_ml, width="stretch")

                    # Bouton appliquer si toggle off
                    if not apply_auto:
                        if st.button("📥 Appliquer ces β à la sidebar",
                                     key="apply_auto_btn"):
                            km = {"Value":"sv_val","Momentum":"sv_mom",
                                  "Volatilité":"sv_vol","Dividende":"sv_div",
                                  "Liquidité":"sv_liq"}
                            for f, b in betas_opt.items():
                                if f in km:
                                    st.session_state[km[f]] = round(float(b), 4)
                            st.rerun()

                    # Mise à jour de betas_mf pour le calcul MF ci-dessous
                    betas_mf = betas_opt

        # ── Calcul MF (commun aux deux modes) ─────────────────────
        st.markdown("---")

        renorm_mf = st.toggle(
            "Renormaliser par la couverture factorielle",
            value=False, key="mf_renorm",
            help="OFF (note technique) : un facteur manquant compte pour 0, "
                 "ce qui pénalise les titres à historique court.  "
                 "ON : le score est divisé par la somme des β réellement "
                 "disponibles — utile pour comparer un nouvel admis à la cote "
                 "aux titres établis sur les seuls facteurs calculables."
        )

        if st.button("🔢 Calculer l'Indice MF", type="primary"):
            mf = compute_multifactor(fr, betas_mf, renormalize=renorm_mf)
            st.session_state.mf_scores = mf
            suffixe = " · renormalisé" if renorm_mf else ""
            st.success(f"✅ {len(mf)} titres classés{suffixe} · "
                       f"β = { {k: round(v,3) for k,v in betas_mf.items()} }")

        # ── Diagnostic de couverture ──────────────────────────────
        with st.expander("🔍 Diagnostic — pourquoi un titre n'apparaît pas", expanded=False):
            st.caption("Couverture factorielle de chaque titre de la feuille Cours. "
                       "Un titre à 0/5 n'entre ni dans l'indice MF ni dans l'allocation.")
            cov = factor_coverage_report(data, fr, st.session_state.mf_scores)

            cv1, cv2, cv3 = st.columns(3)
            cv1.metric("Couverture complète", int((cov["_n_cov"] == 5).sum()))
            cv2.metric("Couverture partielle",
                       int(((cov["_n_cov"] > 0) & (cov["_n_cov"] < 5)).sum()))
            cv3.metric("Non scorés (0/5)", int((cov["_n_cov"] == 0).sum()))

            only_pb = st.checkbox("N'afficher que les titres non ou partiellement couverts",
                                  value=True, key="cov_only_pb")
            cov_disp = cov[cov["_n_cov"] < 5] if only_pb else cov
            st.dataframe(cov_disp.drop(columns=["_n_cov", "_n_cours"]),
                         width="stretch", hide_index=True)

            buf_cov = io.BytesIO()
            cov.drop(columns=["_n_cov", "_n_cours"]).to_excel(buf_cov, index=False)
            st.download_button("⬇️ Exporter le diagnostic (Excel)", buf_cov.getvalue(),
                               "diagnostic_couverture_BRVM.xlsx",
                               mime="application/vnd.openxmlformats-officedocument"
                                    ".spreadsheetml.sheet")

        if st.session_state.mf_scores is not None:
            mf = st.session_state.mf_scores
            st.markdown("---")
            st.plotly_chart(score_bar(mf, "#3b82f6", height=380), width="stretch")

            st.markdown("**Décomposition factorielle — Top 15**")
            top15 = mf.head(15).index
            fig_s = go.Figure()
            for fname in computed:
                sc = [c for c in fr[fname].columns if "Score" in c][0]
                vals = [fr[fname].loc[t, sc] * betas_mf.get(fname, 0)
                        if t in fr[fname].index else 0 for t in top15]
                fig_s.add_trace(go.Bar(
                    name=f"{ICONS.get(fname,'')} {fname}",
                    x=list(top15), y=vals,
                    marker_color=CLRS.get(fname, "#64748b"), opacity=0.85
                ))
            fig_s.update_layout(barmode="stack",
                **{**PLOT_LAYOUT, "height":340,
                   "legend":dict(orientation="h",y=1.08,bgcolor="rgba(0,0,0,0)"),
                   "margin":dict(l=10,r=10,t=50,b=50)})
            st.plotly_chart(fig_s, width="stretch")

            tbl_mf = mf.reset_index()
            tbl_mf.columns = ["Ticker","Score MF"]
            tbl_mf.insert(0,"Rang",range(1,len(tbl_mf)+1))
            tbl_mf["Score MF"] = tbl_mf["Score MF"].round(6)
            st.dataframe(tbl_mf, width="stretch", hide_index=True)

            buf = io.BytesIO()
            tbl_mf.to_excel(buf, index=False)
            st.download_button("⬇️ Exporter classement MF", buf.getvalue(),
                "classement_MF.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

# ══ PORTEFEUILLE ═══════════════════════════════════════════
with t7:
    st.markdown("<span class='pill'>Étape 3</span><p class='sh'>Construction du Portefeuille Cible</p>", unsafe_allow_html=True)

    if st.session_state.mf_scores is None:
        st.info("👈 Calculez d'abord l'Indice MF (onglet 🔢).")
    else:
        mf = st.session_state.mf_scores
        all_tickers = mf.index.tolist()

        # ── Choix du mode ─────────────────────────────────────────
        st.markdown("**🎯 Mode de construction du portefeuille**")
        mode = st.radio(
            label="Mode",
            options=[
                "🤖 Optimisation automatique (pipeline de filtres)",
                "🖐️ Sélection manuelle des titres",
            ],
            label_visibility="collapsed",
            horizontal=True,
        )
        st.markdown("---")

        # ══════════════════════════════════════════════════════════
        # MODE A — PIPELINE AUTOMATIQUE
        # ══════════════════════════════════════════════════════════
        if mode == "🤖 Optimisation automatique (pipeline de filtres)":
            st.markdown("""<div class='fbox'>
            Pipeline séquentiel — chaque filtre réduit l'univers :<br>
            Univers complet → ① Liquidité → ② Score MF → ③ Corrélation → ④ Poids finaux
            </div>""", unsafe_allow_html=True)

            col_f1, col_f2, col_f3 = st.columns(3)
            with col_f1:
                st.markdown("**① Filtre Liquidité**")
                liq_ok = "Liquidité" in fr
                min_vol_pct = st.slider("Volume moyen ≥ X% du max", 0, 50, 10, 1,
                    help="0% = pas de filtre", disabled=not liq_ok)
                if not liq_ok:
                    st.caption("⚠️ Calculez le facteur Liquidité pour activer")
                st.session_state.ppt_filtre_liquidite = (
                    f"volume moyen ≥ {min_vol_pct}% du maximum de l'univers"
                    if (liq_ok and min_vol_pct > 0) else None)
            with col_f2:
                st.markdown("**② Filtre Score MF**")
                top_pct = st.slider("Garder le top X% des scores MF", 10, 100, 60, 5,
                    help="60% = garde les 60% de titres avec les meilleurs scores")
            with col_f3:
                st.markdown("**③ Filtre Corrélation**")
                max_corr = st.slider("Corrélation max entre titres", 0.3, 1.0, 0.75, 0.05,
                    help="Deux titres corrélés au-delà de ce seuil → on garde le meilleur")
                window_corr = st.number_input("Fenêtre (jours)", 60, 504, 252, 21, key="win_corr_a")

            st.markdown("---")
            st.markdown("**④ Pondération finale**")
            use_mkz = st.toggle("Optimisation Markowitz MF-augmentée", value=False,
                help="OFF = poids par rang MF (note technique) · ON = Mean-Variance avec score MF")
            if use_mkz:
                mk1,mk2,mk3,mk4 = st.columns(4)
                mf_weight     = mk1.slider("Poids Score MF",    0.0,1.0,0.50,0.05)
                risk_aversion = mk2.slider("Aversion risque λ", 0.1,10.0,2.0,0.1)
                min_w         = mk3.slider("Poids min/titre (%)",0,20,0,1)/100
                max_w         = mk4.slider("Poids max/titre (%)",5,100,40,5)/100
            else:
                mf_weight,risk_aversion,min_w,max_w = 0.5,2.0,0.0,1.0

            # ── Contraintes optionnelles ④ et ⑤ ──────────────────
            st.markdown("---")
            st.markdown("**⚙️ Contraintes optionnelles de diversification**")
            st.caption("Ces contraintes s'appliquent après les filtres de base "
                       "et affinent la construction du portefeuille.")

            copt1, copt2 = st.columns(2)

            with copt1:
                use_sector_c = st.toggle(
                    "④ Contrainte sectorielle",
                    value=False, key="use_sect_c",
                    help="Limite la concentration maximale dans un seul secteur"
                )
                if use_sector_c:
                    max_sect_pct = st.slider(
                        "Poids max par secteur (%)", 10, 80, 40, 5,
                        key="max_sect_pct",
                        help="Si un secteur dépasse ce seuil après pondération, "
                             "les titres les moins bien scorés de ce secteur sont retirés"
                    ) / 100
                    st.caption(f"Aucun secteur ne dépassera **{max_sect_pct:.0%}** du portefeuille")
                else:
                    max_sect_pct = 1.0

            with copt2:
                use_corr_c = st.toggle(
                    "⑤ Corrélation effective du portefeuille",
                    value=False, key="use_corr_c",
                    help="Sélectionne les titres qui minimisent la corrélation "
                         "moyenne du portefeuille (greedy forward selection)"
                )
                if use_corr_c:
                    max_avg_corr = st.slider(
                        "Corrélation moyenne max du portefeuille", 0.1, 0.9, 0.50, 0.05,
                        key="max_avg_corr",
                        help="Un titre n'est ajouté que si sa corrélation moyenne "
                             "avec les titres déjà sélectionnés est ≤ ce seuil"
                    )
                    st.caption(f"Corrélation moyenne cible : **≤ {max_avg_corr:.2f}**")
                else:
                    max_avg_corr = 1.0

            if not use_sector_c and not use_corr_c:
                st.info("💡 Pipeline standard (4 filtres) · Activez les contraintes "
                        "ci-dessus pour enrichir l'optimisation")

            # ── Chargement États Financiers + Screening Charia ─────────
            st.markdown("---")
            st.markdown("**📁 Données complémentaires** *(états financiers + screening Charia)*")
            st.caption("Nécessaires pour la valorisation (onglet 📈) et le portefeuille Charia ci-dessous")

            if VALUATION_AVAILABLE:
                fdc1, fdc2 = st.columns(2)

                with fdc1:
                    fs_file = st.file_uploader(
                        "États financiers (Etats_Financiers_BRVM.xlsx)",
                        type=["xlsx","xls"], key="fs_uploader_ptf"
                    )
                    if fs_file:
                        with st.spinner("Parsing des états financiers..."):
                            nb_titres_tmp = st.session_state.data.get("nb_titres", {}) \
                                            if st.session_state.data else {}
                            moy_tmp       = st.session_state.data.get("moyenne_cours", pd.DataFrame()) \
                                            if st.session_state.data else pd.DataFrame()
                            if MOTEUR_COMMUN:
                                # lecteur commun aux deux applications (unités, sous-totaux calculés par formule,
                                # part du groupe) : il remplace l'ancien parseur et sa correction d'unités par le PER
                                ef_new = vc.lire_etats_financiers(fs_file.getvalue())
                                st.session_state.ef_commun = ef_new
                                new_data = vc.ef_vers_fin_data(ef_new)
                                if GITHUB_STORAGE and is_github_configured():
                                    save_text("ef_commun", vc.ef_vers_json(ef_new))
                            else:
                                new_data = parse_financial_file(fs_file)
                            existing_fd = load_financial_db(VALUATION_DB_PATH)
                            # une nouvelle publication remplace l'exercice correspondant (au lieu de le compléter)
                            merged_fd = {t: dict(y) for t, y in existing_fd.items()}
                            for t_, yrs_ in new_data.items():
                                merged_fd.setdefault(t_, {}).update(yrs_)
                            save_financial_db(merged_fd, VALUATION_DB_PATH)
                            st.session_state.fin_data = merged_fd

                            if GITHUB_STORAGE and is_github_configured():
                                ok_fin = save_financial_db_github(merged_fd)
                                save_charia_results(st.session_state.charia_results)
                                if ok_fin:
                                    st.caption("☁️ Sauvegardé sur GitHub")

                            if CHARIA_AVAILABLE and nb_titres_tmp:
                                charia_auto = screen_all_from_fin_data(
                                    merged_fd, nb_titres_tmp, moy_tmp
                                )
                                existing_charia = st.session_state.charia_results
                                for t, r in charia_auto.items():
                                    if t not in existing_charia:
                                        existing_charia[t] = r
                                st.session_state.charia_results = existing_charia

                        years_new = {yr for t in new_data.values() for yr in t.keys()}
                        n_charia  = len(get_charia_compatible_tickers(
                                          st.session_state.charia_results)) \
                                    if CHARIA_AVAILABLE else 0
                        st.success(
                            f"✅ {len(new_data)} sociétés · {sorted(years_new)} · "
                            f"☪️ {n_charia} compatibles"
                        )

                with fdc2:
                    if CHARIA_AVAILABLE:
                        charia_file = st.file_uploader(
                            "Screening Charia (CHARIA_SCREENING_MODEL.xlsx)",
                            type=["xlsx","xls"], key="charia_uploader_ptf"
                        )
                        if charia_file:
                            with st.spinner("Parsing screening Charia..."):
                                charia_static = parse_charia(charia_file)
                                from charia_screening import BANK_TICKERS, ILLICIT_SECTOR_TICKERS
                                fixed_tickers = BANK_TICKERS | set(ILLICIT_SECTOR_TICKERS.keys())
                                charia_static = {t: r for t, r in charia_static.items()
                                                 if t.upper() not in fixed_tickers}
                                merged_charia = {**st.session_state.charia_results, **charia_static}
                                st.session_state.charia_results = merged_charia
                            n_ok = len(get_charia_compatible_tickers(merged_charia))
                            st.success(f"✅ {len(charia_static)} tickers · ☪️ {n_ok} compatibles")
                            if GITHUB_STORAGE and is_github_configured():
                                save_charia_results(merged_charia)

                # Statut base actuelle
                fin_data_status = st.session_state.fin_data
                if fin_data_status:
                    all_yrs = sorted({yr for t in fin_data_status.values() for yr in t.keys()})
                    n_ch = len(get_charia_compatible_tickers(
                                st.session_state.charia_results)) if CHARIA_AVAILABLE else 0
                    st.caption(
                        f"📊 Base actuelle : **{len(fin_data_status)}** sociétés · "
                        f"Années {min(all_yrs)}–{max(all_yrs)} · "
                        f"☪️ **{n_ch}** compatibles Charia"
                    )
            else:
                st.warning("⚠️ Modules de valorisation non disponibles (fs_parser.py / valuation_models.py manquants).")

            if st.button("🚀 Lancer le pipeline", type="primary"):
                with st.spinner("Optimisation en cours..."):
                    inc,pw,pipeline_log = run_optimization_pipeline(
                        mf_scores=mf, data=data, factor_results=fr,
                        min_vol_pct=min_vol_pct if liq_ok else 0,
                        top_pct=top_pct, max_corr=max_corr,
                        use_markowitz=use_mkz, risk_aversion=risk_aversion,
                        mf_weight=mf_weight, min_w=min_w, max_w=max_w,
                        window=int(window_corr),
                        use_sector_constraint=use_sector_c,
                        max_sector_pct=max_sect_pct,
                        use_corr_constraint=use_corr_c,
                        max_avg_corr=max_avg_corr,
                    )
                if pw is None or len(pw)==0:
                    st.error("❌ Aucun titre retenu — élargissez les seuils des filtres.")
                else:
                    st.session_state.pw         = pw
                    st.session_state.pw_log     = pipeline_log
                    st.session_state.pw_use_mkz = use_mkz
                    st.session_state.pw_mode    = "auto"
                    st.success(f"✅ {len(pw)} titres retenus · Σα = {pw.sum():.6f}")

        # ══════════════════════════════════════════════════════════
        # MODE B — SÉLECTION MANUELLE
        # ══════════════════════════════════════════════════════════
        else:
            st.markdown("""<div class='fbox'>
            Vous choisissez librement les titres à inclure, en vous appuyant sur le classement MF.<br>
            Les pondérations α sont ensuite calculées sur cet univers restreint.
            </div>""", unsafe_allow_html=True)

            with st.expander("📊 Classement MF — aide à la sélection", expanded=True):
                mf_disp = mf.reset_index()
                mf_disp.columns = ["Ticker","Score MF"]
                mf_disp.insert(0,"Rang",range(1,len(mf_disp)+1))
                mf_disp["Score MF"] = mf_disp["Score MF"].round(6)
                st.dataframe(
                    mf_disp.style.format({"Score MF":"{:.6f}"})
                           .bar(subset=["Score MF"],color=["#1e3a5f","#3b82f6"]),
                    width="stretch", hide_index=True, height=300
                )

            included = st.multiselect(
                "✅ Titres à inclure dans le portefeuille",
                options=all_tickers, default=all_tickers,
                help="Consultez le classement MF ci-dessus pour guider votre sélection"
            )
            n_inc = len(included)
            if n_inc == 0:
                st.warning("⚠️ Sélectionnez au moins un titre.")
            elif n_inc < len(all_tickers):
                st.info(f"ℹ️ {n_inc} titres sélectionnés sur {len(all_tickers)}")
            else:
                st.success(f"✅ Univers complet ({n_inc} titres)")

            st.markdown("---")
            st.markdown("**④ Pondération finale**")
            use_mkz_m = st.toggle("Optimisation Markowitz MF-augmentée", value=False,
                key="mkz_manual",
                help="OFF = poids par rang MF · ON = Mean-Variance avec score MF")
            if use_mkz_m:
                mm1,mm2,mm3,mm4 = st.columns(4)
                mf_weight_m     = mm1.slider("Poids Score MF",    0.0,1.0,0.50,0.05,key="mfw_m")
                risk_aversion_m = mm2.slider("Aversion risque λ", 0.1,10.0,2.0,0.1,key="rav_m")
                min_w_m         = mm3.slider("Poids min/titre (%)",0,20,0,1,key="mnw_m")/100
                max_w_m         = mm4.slider("Poids max/titre (%)",5,100,40,5,key="mxw_m")/100
            else:
                mf_weight_m,risk_aversion_m,min_w_m,max_w_m = 0.5,2.0,0.0,1.0

            if st.button("📂 Construire le portefeuille", type="primary") and n_inc > 0:
                with st.spinner("Calcul des poids..."):
                    if use_mkz_m:
                        pw = optimize_markowitz(mf, included, data["cours"],
                            window=252, risk_aversion=risk_aversion_m,
                            mf_weight=mf_weight_m, min_w=min_w_m, max_w=max_w_m)
                        if pw is None:
                            pw = compute_portfolio_weights(mf, included=included)
                            st.warning("⚠️ Markowitz indisponible — poids rang MF appliqués")
                    else:
                        pw = compute_portfolio_weights(mf, included=included)
                st.session_state.pw         = pw
                st.session_state.pw_log     = [("Sélection manuelle",n_inc,included),
                                               ("Poids finaux",len(pw),pw.index.tolist())]
                st.session_state.pw_use_mkz = use_mkz_m
                st.session_state.pw_mode    = "manuel"
                st.success(f"✅ {len(pw)} titres · Σα = {pw.sum():.6f}")

        # ══════════════════════════════════════════════════════════
        # RÉSULTATS COMMUNS AUX DEUX MODES
        # ══════════════════════════════════════════════════════════
        if st.session_state.pw is not None:
            pw        = st.session_state.pw
            log       = st.session_state.get("pw_log",[])
            mode_used = st.session_state.get("pw_mode","")

            st.markdown("---")

            # Trace pipeline (mode auto uniquement)
            if log and mode_used == "auto":
                st.markdown("**🔍 Trace du pipeline**")
                log_cols  = st.columns(len(log))
                clr_steps = ["#475569","#3b82f6","#8b5cf6","#06b6d4","#10b981"]
                for i,(step,n_step,_) in enumerate(log):
                    with log_cols[i]:
                        st.markdown(
                            f"<div style='background:#161d2e;border:1px solid #1e2d45;"
                            f"border-radius:8px;padding:10px;text-align:center;'>"
                            f"<div style='font-size:10px;color:{clr_steps[i%len(clr_steps)]};font-weight:600;"
                            f"letter-spacing:.08em;text-transform:uppercase;'>{step}</div>"
                            f"<div style='font-size:24px;font-weight:800;color:#e2e8f0;'>{n_step}</div>"
                            f"<div style='font-size:10px;color:#64748b;'>titres</div></div>",
                            unsafe_allow_html=True)
                st.markdown("")

            # KPIs
            k1,k2,k3,k4,k5 = st.columns(5)
            k1.metric("Nb titres",         len(pw))
            k2.metric("Poids max",         f"{pw.max()*100:.2f}%")
            k3.metric("Poids min",         f"{pw.min()*100:.2f}%")
            k4.metric("HHI concentration", f"{(pw**2).sum():.4f}")
            k5.metric("Mode", "🤖 Auto" if mode_used=="auto" else "🖐️ Manuel")

            pl,pr = st.columns(2)
            with pl:
                st.markdown("**Répartition du portefeuille**")
                dpw = pw.copy()
                if len(dpw)>15:
                    dpw = pd.concat([dpw.head(15),pd.Series({"Autres":dpw.iloc[15:].sum()})])
                fig_p = go.Figure(go.Pie(
                    labels=dpw.index,values=dpw.values,hole=0.45,
                    textfont=dict(size=10),
                    marker=dict(line=dict(color="#0b0f1a",width=2)),
                    hovertemplate="<b>%{label}</b><br>%{percent:.2%}<extra></extra>"))
                fig_p.update_layout(
                    paper_bgcolor="rgba(0,0,0,0)",height=380,
                    font=dict(color="#94a3b8",family="JetBrains Mono"),
                    legend=dict(font=dict(size=10),bgcolor="rgba(0,0,0,0)"),
                    margin=dict(l=10,r=10,t=20,b=10),
                    annotations=[dict(text=f"<b>{len(pw)}</b><br>titres",
                        x=0.5,y=0.5,font_size=14,showarrow=False,
                        font=dict(color="#94a3b8"))])
                st.plotly_chart(fig_p,width="stretch")

            with pr:
                st.markdown("**Poids par titre**")
                pt = pw.head(25)
                fig_h = go.Figure(go.Bar(
                    x=pt.values*100,y=pt.index,orientation="h",
                    marker=dict(color=np.linspace(0.9,0.2,len(pt)),colorscale="Blues"),
                    text=[f"{v*100:.2f}%" for v in pt.values],
                    textposition="outside",textfont=dict(size=9,color="#94a3b8")))
                fig_h.update_layout(
                    paper_bgcolor="rgba(0,0,0,0)",plot_bgcolor="rgba(0,0,0,0)",
                    height=480,font=dict(color="#94a3b8",family="JetBrains Mono"),
                    margin=dict(l=10,r=80,t=20,b=30),
                    xaxis=dict(gridcolor="#1e2d45",ticksuffix="%"),
                    yaxis=dict(autorange="reversed"))
                st.plotly_chart(fig_h,width="stretch")

            # Table
            ranks_final = mf.reindex(pw.index).rank(ascending=False,method="min")
            alloc = pd.DataFrame({
                "Ticker":       pw.index,
                "Rang MF":      ranks_final.loc[pw.index].astype(int),
                "Score MF":     mf.loc[pw.index].round(6),
                "Poids α(T,t)": pw.values,
                "Poids (%)":    (pw.values*100).round(4),
            }).reset_index(drop=True)
            st.markdown("**Table d'allocation complète**")
            st.dataframe(
                alloc.style.format({"Score MF":"{:.6f}","Poids α(T,t)":"{:.6f}","Poids (%)":"{:.4f}%"})
                     .bar(subset=["Poids (%)"],color=["#1e3a5f","#3b82f6"]),
                width="stretch",hide_index=True)

            buf = io.BytesIO(); alloc.to_excel(buf,index=False)
            st.download_button("⬇️ Exporter le portefeuille (Excel)", buf.getvalue(),
                "portefeuille_BRVM.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

            # ── Portefeuille Charia ────────────────────────────────
            if CHARIA_AVAILABLE and st.session_state.charia_results:
                st.markdown("---")
                st.markdown(
                    "<span class='pill' style='background:#10b981;'>☪️</span>"
                    "<p class='sh'>Allocation Charia Compatible</p>",
                    unsafe_allow_html=True)
                st.markdown("""<div class='fbox'>
                Sous-ensemble du portefeuille filtré sur les titres ≥ 3/4 standards Charia<br>
                FTSE · DJIM · S&amp;P · Malaysia — poids recalculés sur cet univers restreint
                </div>""", unsafe_allow_html=True)

                charia_tickers = get_charia_compatible_tickers(
                    st.session_state.charia_results)
                charia_in_ptf  = [t for t in pw.index if t in charia_tickers]

                ck1, ck2, ck3 = st.columns(3)
                ck1.metric("Compatibles Charia (BRVM)", len(charia_tickers))
                ck2.metric("Dans le portefeuille cible", len(charia_in_ptf))
                ck3.metric("Σα Charia", f"{compute_portfolio_weights(mf, included=charia_in_ptf).sum():.4f}"
                           if charia_in_ptf else "—")

                if charia_in_ptf:
                    pw_charia = compute_portfolio_weights(mf, included=charia_in_ptf)

                    ch_l, ch_r = st.columns(2)
                    with ch_l:
                        st.markdown("**Répartition Charia**")
                        dpwc = pw_charia.copy()
                        if len(dpwc) > 12:
                            dpwc = pd.concat([dpwc.head(12),
                                             pd.Series({"Autres": dpwc.iloc[12:].sum()})])
                        fig_pc = go.Figure(go.Pie(
                            labels=dpwc.index, values=dpwc.values, hole=0.45,
                            textfont=dict(size=10),
                            marker=dict(line=dict(color="#0b0f1a", width=2)),
                            hovertemplate="<b>%{label}</b><br>%{percent:.2%}<extra></extra>"
                        ))
                        fig_pc.update_layout(
                            paper_bgcolor="rgba(0,0,0,0)", height=320,
                            font=dict(color="#94a3b8", family="JetBrains Mono"),
                            legend=dict(font=dict(size=9), bgcolor="rgba(0,0,0,0)"),
                            margin=dict(l=10,r=10,t=20,b=10),
                            annotations=[dict(text=f"<b>{len(pw_charia)}</b><br>titres",
                                             x=0.5,y=0.5,font_size=13,showarrow=False,
                                             font=dict(color="#10b981"))]
                        )
                        st.plotly_chart(fig_pc, width="stretch")

                    with ch_r:
                        st.markdown("**Poids par titre**")
                        fig_hc = go.Figure(go.Bar(
                            x=pw_charia.values*100, y=pw_charia.index,
                            orientation="h",
                            marker=dict(color="#10b981", opacity=0.85),
                            text=[f"{v*100:.2f}%" for v in pw_charia.values],
                            textposition="outside",
                            textfont=dict(size=9, color="#94a3b8")
                        ))
                        fig_hc.update_layout(
                            paper_bgcolor="rgba(0,0,0,0)", plot_bgcolor="rgba(0,0,0,0)",
                            height=360, font=dict(color="#94a3b8", family="JetBrains Mono"),
                            margin=dict(l=10,r=80,t=20,b=30),
                            xaxis=dict(gridcolor="#1e2d45", ticksuffix="%"),
                            yaxis=dict(autorange="reversed")
                        )
                        st.plotly_chart(fig_hc, width="stretch")

                    ranks_c = mf.reindex(pw_charia.index).rank(
                        ascending=False, method="min")
                    alloc_c = pd.DataFrame({
                        "Ticker":       pw_charia.index,
                        "Rang MF":      ranks_c.loc[pw_charia.index].astype(int),
                        "Score MF":     mf.loc[pw_charia.index].round(6),
                        "☪️ Charia":   [get_charia_label(t,st.session_state.charia_results)
                                         for t in pw_charia.index],
                        "Poids α(T,t)": pw_charia.values,
                        "Poids (%)":    (pw_charia.values*100).round(4),
                    }).reset_index(drop=True)

                    st.dataframe(
                        alloc_c.style.format({
                            "Score MF":     "{:.6f}",
                            "Poids α(T,t)": "{:.6f}",
                            "Poids (%)":    "{:.4f}%"
                        }), width="stretch", hide_index=True
                    )
                    buf_c = io.BytesIO(); alloc_c.to_excel(buf_c, index=False)
                    st.download_button("⬇️ Exporter portefeuille Charia (Excel)",
                        buf_c.getvalue(), "portefeuille_charia_BRVM.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
                else:
                    st.info("☪️ Aucun titre Charia compatible dans le portefeuille cible. "
                            "Élargissez les filtres ou chargez le fichier de screening.")

            # ── Concentration sectorielle du portefeuille ──────
            if SECTOR_MAP:
                st.markdown("---")
                st.markdown("**🏭 Concentration sectorielle du portefeuille**")
                sect_pf = sector_allocation(pw, SECTOR_MAP, data["tickers"])
                sect_bm = benchmark_sector_weights(SECTOR_MAP, data["cours"])
                all_s   = sorted(set(sect_pf.index) | set(sect_bm.index))

                fig_sp2 = go.Figure()
                fig_sp2.add_trace(go.Bar(
                    name="Portefeuille", x=all_s,
                    y=[sect_pf.get(s,0)*100 for s in all_s],
                    marker_color="#3b82f6", opacity=0.85))
                fig_sp2.add_trace(go.Bar(
                    name="BRVM Composite", x=all_s,
                    y=[sect_bm.get(s,0)*100 for s in all_s],
                    marker_color="#f59e0b", opacity=0.6))
                fig_sp2.update_layout(barmode="group",
                    paper_bgcolor="rgba(0,0,0,0)", plot_bgcolor="rgba(0,0,0,0)",
                    font=dict(color="#94a3b8", family="JetBrains Mono"), height=320,
                    legend=dict(orientation="h", y=1.08, bgcolor="rgba(0,0,0,0)"),
                    margin=dict(l=10,r=10,t=40,b=80),
                    xaxis=dict(gridcolor="#1e2d45", tickangle=-30),
                    yaxis=dict(gridcolor="#1e2d45", ticksuffix="%"))
                st.plotly_chart(fig_sp2, width="stretch")
                st.caption("Pour une analyse complète → onglet 🔗 Corrélations & Diversification")


# ══ VALORISATION ═══════════════════════════════════════════════
with t8:
    st.markdown("<span class='pill'>Valorisation · Valeur fondamentale</span><p class='sh'>Moteur commun SMF · Fiches de valeur</p>", unsafe_allow_html=True)
    if not MOTEUR_COMMUN:
        st.error("❌ Module valorisation_commune.py introuvable à la racine du dépôt.")
        st.code(_MOTEUR_ERROR if '_MOTEUR_ERROR' in dir() else "Erreur inconnue")
        st.stop()
    st.markdown(f"""<div class='fbox'>
    Valeur fondamentale calculée par le <b>moteur commun v{vc.VERSION}</b> (empreinte <b>{vc.empreinte_moteur()}</b>),
    identique à celui de l'application des fiches de valeur : à fichiers et date d'arrêté identiques, les deux
    applications affichent la même valeur.<br>
    PER et P/B historiques du titre · actualisation des dividendes à deux étapes · DCF (entreprises) ou P/B justifié
    (banques) · bêta hebdomadaire 2 ans contre le BRVM Composite · taux souverain du pays + prime de risque.
    </div>""", unsafe_allow_html=True)

    base_c = st.session_state.get("base_commune")
    ef_c = st.session_state.get("ef_commun")
    c1, c2, c3 = st.columns(3)
    c1.metric("Sociétés (états financiers)", len(ef_c) if ef_c else 0)
    c2.metric("Dernière séance de la base", base_c.derniere_date.strftime("%d/%m/%Y") if base_c and base_c.derniere_date else "—")
    c3.metric("Empreinte du moteur", vc.empreinte_moteur())
    if base_c is None:
        st.info("📂 Chargez la **Base de données - SMF** dans la barre latérale (le moteur commun la lit directement).")
    if not ef_c:
        st.info("📂 Chargez le classeur des **états financiers** dans l'onglet **📂 Portefeuille**.")

    if base_c is not None and ef_c:
        st.markdown("---")
        pc1, pc2, pc3 = st.columns(3)
        d_def = base_c.derniere_date or datetime.date.today()
        date_arrete = pc1.date_input("Date d'arrêté", value=d_def, max_value=d_def, format="DD/MM/YYYY",
                                     key="vc_date_arrete",
                                     help="Exercices clos à cette date, dividendes payés à cette date (exercice N réputé "
                                          "payé le 1er juillet N+1), cours jusqu'à cette date. Par défaut : dernière "
                                          "séance de la base, comme dans l'application des fiches de valeur.")
        prime = pc2.number_input("Prime de risque actions (%)", value=vc.PARAMS["prime_risque"] * 100, step=0.25,
                                 key="vc_prime")
        g_lt = pc3.number_input("Croissance perpétuelle (%)", value=vc.PARAMS["croissance_perpetuelle"] * 100,
                                step=0.25, key="vc_g")
        params = {"prime_risque": prime / 100, "croissance_perpetuelle": g_lt / 100}
        st.caption("Taux sans risque : taux souverain du pays de cotation (" +
                   ", ".join(f"{k} {v:.2f}%" for k, v in vc.TAUX_SOUVERAINS.items()) + ").")

        av_tickers = sorted(ef_c.keys())

        # ── Bêtas ──────────────────────────────────────────────────
        with st.expander("📐 Ajustement des bêtas", expanded=False):
            mode_b = st.radio("Estimation du bêta",
                              ["Régression hebdomadaire sur les 2 ans précédant la date d'arrêté (standard)",
                               "Régression sur une fenêtre choisie"], key="vc_beta_mode")
            if mode_b.startswith("Régression sur"):
                c_min_v = base_c.cours.index.min().date()
                bw1, bw2 = st.columns(2)
                b_deb = bw1.date_input("Début de la fenêtre", value=max(c_min_v, datetime.date(d_def.year - 3, 1, 1)),
                                       min_value=c_min_v, max_value=d_def, format="DD/MM/YYYY", key="vc_beta_deb")
                b_fin = bw2.date_input("Fin de la fenêtre", value=d_def, min_value=c_min_v, max_value=d_def,
                                       format="DD/MM/YYYY", key="vc_beta_fin")
                if b_deb < b_fin:
                    params["beta_debut"], params["beta_fin"] = b_deb, b_fin
                else:
                    st.error("La date de début doit précéder la date de fin.")
            st.caption("Bêta imposé par titre (laisser vide pour le bêta estimé). Bêta estimé : régression hebdomadaire "
                       "contre le BRVM Composite, ajustée (Blume), bornée 0,6-1,4.")
            est = {t: vc.beta(base_c, t, date_arrete, {**vc.PARAMS, **params})[0] for t in av_tickers}
            df_b = pd.DataFrame({"Ticker": av_tickers, "Bêta estimé": [round(est[t], 2) for t in av_tickers],
                                 "Bêta imposé": [None] * len(av_tickers)})
            ed_b = st.data_editor(df_b, hide_index=True, width="stretch", key="vc_beta_editor",
                                  disabled=["Ticker", "Bêta estimé"],
                                  column_config={"Bêta imposé": st.column_config.NumberColumn(
                                      min_value=0.1, max_value=3.0, step=0.05, format="%.2f")})
            man = {r["Ticker"]: float(r["Bêta imposé"]) for _, r in ed_b.iterrows()
                   if pd.notna(r["Bêta imposé"]) and float(r["Bêta imposé"]) > 0}
            if man:
                params["beta_manuel"] = man

        # ── Pondérations des méthodes ─────────────────────────────
        with st.expander("⚖️ Pondérations des méthodes", expanded=False):
            st.caption("Poids renormalisés sur les méthodes applicables ; 0 écarte la méthode. Les valeurs proposées "
                       "sont les réglages standards, identiques dans l'application des fiches de valeur.")
            for fam, lib in (("poids_entreprise", "Entreprises"), ("poids_banque", "Banques")):
                st.markdown(f"**{lib}**")
                std_w = vc.PARAMS[fam]
                cw = st.columns(len(std_w))
                params[fam] = {m: cw[i].number_input(m, min_value=0.0, max_value=100.0, value=float(v), step=5.0,
                                                     key=f"vc_{fam}_{m}") for i, (m, v) in enumerate(std_w.items())}

        ecarts = vc.ecarts_reglages(params)
        if ecarts:
            st.warning("Réglages non standards (" + " ; ".join(ecarts) + ") : les valeurs peuvent différer de celles "
                       "de l'application des fiches de valeur, sauf si les mêmes réglages y sont saisis.")
        else:
            st.success("Réglages standards : valeurs alignées sur l'application des fiches de valeur.")

        sel_tickers = st.multiselect("Titres à valoriser", options=av_tickers, default=av_tickers)

        if st.button("📈 Calculer les valeurs fondamentales", type="primary"):
            with st.spinner(f"Valorisation de {len(sel_tickers)} titres..."):
                st.session_state.val_commune = {
                    t: vc.valeur_fondamentale(t, ef_c, base_c, date_arrete, params) for t in sel_tickers}

        val = st.session_state.get("val_commune") or {}
        if val:
            st.markdown("---")
            st.markdown("**📋 Synthèse — valeurs fondamentales et potentiels**")
            noms = ["PER", "P/B", "Dividendes", "DCF", "P/B justifié"]
            if any(not r.reglages_standards for r in val.values()):
                st.info("Valeurs calculées avec des réglages non standards : " +
                        " ; ".join(next(r.ecarts_reglages for r in val.values() if not r.reglages_standards)) + ".")
            rows = []
            for t, r in val.items():
                m = {x.nom: x.valeur for x in r.methodes}
                sect = SECTOR_MAP.get(t.upper(), vc.pays_secteur(t)[1])
                charia_lbl = get_charia_label(t, st.session_state.charia_results) if CHARIA_AVAILABLE else "—"
                pot = r.potentiel
                rows.append({
                    "Ticker": t, "Secteur": sect, "☪️ Charia": charia_lbl,
                    "Cours": f"{r.cours:,.0f}" if r.cours else "—",
                    **{n: (f"{m[n]:,.0f}" if n in m else "—") for n in noms},
                    "Valeur fondamentale": f"{r.valeur:,.0f}" if r.valeur else "Indéterminable",
                    "Potentiel": f"{pot * 100:+.1f}%" if pot is not None else "—",
                    "Signal": ("🟢 Achat" if pot is not None and pot > 0.10 else
                               "🔴 Vente" if pot is None or pot < -0.10 else "🟡 Neutre"),
                    "_pot": pot if pot is not None else -9,
                })
            df_res = pd.DataFrame(rows).sort_values("_pot", ascending=False)
            st.dataframe(df_res.drop(columns=["_pot"]), width="stretch", hide_index=True)
            st.caption("Valeur indéterminable faute d'informations suffisantes : signal de vente par prudence.")

            df_chart = df_res[df_res["_pot"] > -9]
            if not df_chart.empty:
                fig_pot = go.Figure(go.Bar(
                    x=df_chart["Ticker"], y=df_chart["_pot"] * 100,
                    marker_color=["#10b981" if v > 0 else "#ef4444" for v in df_chart["_pot"]],
                    text=[f"{v * 100:+.0f}%" for v in df_chart["_pot"]], textposition="outside"))
                fig_pot.update_layout(**{**PLOT_LAYOUT, "height": 360,
                                         "yaxis": dict(gridcolor="#1e2d45", ticksuffix="%", title="Potentiel (%)")})
                st.plotly_chart(fig_pot, width="stretch")

            st.markdown("**🔍 Détail par titre**")
            td = st.selectbox("Choisir un titre", list(val.keys()), key="vc_detail")
            r = val[td]
            d1, d2, d3, d4 = st.columns(4)
            d1.metric("Valeur fondamentale", f"{r.valeur:,.0f}" if r.valeur else "n.d.")
            d2.metric("Potentiel", f"{r.potentiel * 100:+.1f}%" if r.potentiel is not None else "n.d.")
            d3.metric("Coût des fonds propres", f"{r.k * 100:.1f}%" if r.k else "n.d.")
            d4.metric("Bêta", f"{r.beta:.2f}" if r.beta else "n.d.")
            st.dataframe(pd.DataFrame([{"Méthode": x.nom, "Valeur (FCFA)": f"{x.valeur:,.0f}", "Poids": x.poids,
                                        "Détail": x.detail} for x in r.methodes]), width="stretch", hide_index=True)
            if r.ecartees:
                st.caption("Méthodes écartées : " + " ; ".join(f"{n} ({w})" for n, w in r.ecartees))
            for n_ in r.notes:
                st.caption(n_)
            st.caption(f"Exercice de référence : {r.annee_ref or 'n.d.'} · bêta : {r.beta_source} · "
                       f"PER cible : {r.pe_source or 'n.d.'} · P/B cible : {r.pb_source or 'n.d.'} · "
                       f"date d'arrêté : {r.date_arrete:%d/%m/%Y}")

            buf = io.BytesIO()
            with pd.ExcelWriter(buf, engine="openpyxl") as xw:
                df_res.drop(columns=["_pot"]).to_excel(xw, sheet_name="Synthèse", index=False)
                det = [{"Ticker": t, "Méthode": x.nom, "Valeur (FCFA)": round(x.valeur), "Poids": x.poids,
                        "Détail": x.detail} for t, rr in val.items() for x in rr.methodes]
                pd.DataFrame(det).to_excel(xw, sheet_name="Méthodes", index=False)
                prm = [{"Ticker": t, "Date d'arrêté": rr.date_arrete,
                        "Réglages": "standards" if rr.reglages_standards else " ; ".join(rr.ecarts_reglages), "Exercice": rr.annee_ref, "Cours": rr.cours,
                        "Valeur fondamentale": rr.valeur, "Potentiel": rr.potentiel, "Bêta": rr.beta,
                        "Source du bêta": rr.beta_source, "k": rr.k, "g": rr.g, "CMPC": rr.cmpc,
                        "PER cible": rr.pe_cible, "P/B cible": rr.pb_cible, "DPA retenu": rr.dpa,
                        "Exercice du DPA": rr.dpa_exercice,
                        "Méthodes écartées": " ; ".join(f"{n} ({w})" for n, w in rr.ecartees),
                        "Notes": " ".join(rr.notes), "Moteur": f"v{rr.version} ({vc.empreinte_moteur()})"}
                       for t, rr in val.items()]
                pd.DataFrame(prm).to_excel(xw, sheet_name="Paramètres", index=False)
            st.download_button("⬇️ Exporter les valorisations (Excel)", buf.getvalue(),
                               f"valorisations_{date_arrete:%Y%m%d}.xlsx",
                               "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

with t9:
    st.markdown("<span class='pill'>Backtesting</span>"
                "<p class='sh'>Performance historique de la stratégie multifactorielle</p>",
                unsafe_allow_html=True)
    st.markdown("""<div class='fbox'>
    Simulation historique · Rebalancement trimestriel · Poids rang MF recalculés à chaque période<br>
    Benchmarks : BRVM Composite (équipondéré) · Portefeuille Charia compatible
    </div>""", unsafe_allow_html=True)

    if not data:
        st.info("👈 Chargez d'abord le fichier de données (sidebar).")
    else:
        c_min = data["cours"].index.min().date()
        c_max = data["cours"].index.max().date()

        # ── Paramètres ─────────────────────────────────────────
        st.markdown("**⚙️ Paramètres du backtesting**")
        bp1, bp2, bp3 = st.columns(3)
        with bp1:
            bt_start = st.date_input("Date de début",
                value=max(c_min, min(c_max, pd.Timestamp("2018-01-01").date())),
                min_value=c_min, max_value=max(c_max, datetime.date.today()), key="bt_start")
        with bp2:
            bt_end = st.date_input("Date de fin",
                value=c_max, min_value=c_min, max_value=max(c_max, datetime.date.today()), key="bt_end")
        with bp3:
            st.markdown("<br>", unsafe_allow_html=True)
            n_days_bt = (bt_end - bt_start).days
            n_years_bt = n_days_bt / 365
            st.success(f"✅ **{n_days_bt}** jours · **{n_years_bt:.1f}** ans")

        betas_bt = st.session_state.get("betas",
            {"Value":0.2,"Momentum":0.2,"Volatilité":0.2,"Dividende":0.2,"Liquidité":0.2})

        if st.button("🚀 Lancer le backtesting", type="primary"):
            if bt_start >= bt_end:
                st.error("Date de début ≥ Date de fin.")
            else:
                with st.spinner("Simulation en cours — calcul des performances historiques..."):
                    bt_result = run_backtest(
                        cours_df=data["cours"],
                        factor_results=st.session_state.factor_results,
                        betas=betas_bt,
                        start_date=bt_start,
                        end_date=bt_end,
                        rebal_freq="QS",   # trimestriel
                        charia_results=st.session_state.charia_results
                                       if CHARIA_AVAILABLE else None,
                        data=data,
                    )
                if bt_result is None:
                    st.error("Données insuffisantes pour la période sélectionnée.")
                else:
                    st.session_state.bt_result = bt_result
                    st.success("✅ Backtesting terminé")

        # ── Résultats ──────────────────────────────────────────
        if "bt_result" in st.session_state and st.session_state.bt_result:
            bt  = st.session_state.bt_result
            perf= bt["perf"]
            mets= bt["metrics"]

            st.markdown("---")

            # KPIs synthèse
            st.markdown("**📊 Métriques de performance**")
            PORTF_COLS = list(perf.columns)
            PORTF_CLRS = {
                "Portefeuille MF":     "#3b82f6",
                "Portefeuille Charia": "#10b981",
                "BRVM Composite":      "#f59e0b",
            }

            # Ligne de métriques
            m_rows = ["Rendement total","CAGR","Volatilité annuelle",
                      "Ratio de Sharpe","Max Drawdown","Alpha annualisé","Beta"]
            tbl_data = {"Métrique": m_rows}
            for col in PORTF_COLS:
                tbl_data[col] = [mets[col].get(r, "—") for r in m_rows]
            st.dataframe(pd.DataFrame(tbl_data), width="stretch", hide_index=True)

            st.markdown("---")

            # Graphique performance cumulée
            st.markdown("**📈 Performance cumulée (base 100)**")
            fig_perf = go.Figure()
            for col in PORTF_COLS:
                fig_perf.add_trace(go.Scatter(
                    x=perf.index, y=perf[col],
                    name=col,
                    line=dict(color=PORTF_CLRS.get(col,"#94a3b8"), width=2),
                    hovertemplate=f"<b>{col}</b><br>%{{x|%d/%m/%Y}}<br>%{{y:.2f}}<extra></extra>"
                ))
            # Marquer les dates de rebalancement
            for rd in bt["rebal_dates"][::4]:  # 1 sur 4 pour ne pas surcharger
                fig_perf.add_vline(x=rd, line_width=0.5,
                                   line_dash="dot", line_color="#475569")
            fig_perf.add_annotation(x=bt["rebal_dates"][0],
                                    y=perf.iloc[0].max()*0.95,
                                    text="▲ rebalancement",
                                    font=dict(size=9, color="#64748b"),
                                    showarrow=False)
            fig_perf.update_layout(
                paper_bgcolor="rgba(0,0,0,0)", plot_bgcolor="rgba(0,0,0,0)",
                font=dict(color="#94a3b8", family="JetBrains Mono"), height=420,
                legend=dict(orientation="h", y=1.05, bgcolor="rgba(0,0,0,0)"),
                margin=dict(l=10, r=10, t=40, b=40),
                xaxis=dict(gridcolor="#1e2d45"),
                yaxis=dict(gridcolor="#1e2d45", title="Valeur (base 100)"),
                hovermode="x unified",
            )
            st.plotly_chart(fig_perf, width="stretch")

            # Drawdown
            st.markdown("**📉 Drawdown**")
            # Conversion hex → rgba pour fillcolor (Plotly n'accepte pas hex 8 chars)
            def hex_to_rgba(hex_color, alpha=0.15):
                h = hex_color.lstrip("#")
                r, g, b = int(h[0:2],16), int(h[2:4],16), int(h[4:6],16)
                return f"rgba({r},{g},{b},{alpha})"

            fig_dd = go.Figure()
            for col in PORTF_COLS:
                s   = perf[col]
                dd  = (s - s.cummax()) / s.cummax() * 100
                clr = PORTF_CLRS.get(col, "#94a3b8")
                fig_dd.add_trace(go.Scatter(
                    x=dd.index, y=dd,
                    name=col, fill="tozeroy",
                    line=dict(color=clr, width=1),
                    fillcolor=hex_to_rgba(clr, 0.15),
                    hovertemplate=f"<b>{col}</b><br>%{{y:.2f}}%<extra></extra>"
                ))
            fig_dd.update_layout(
                paper_bgcolor="rgba(0,0,0,0)", plot_bgcolor="rgba(0,0,0,0)",
                font=dict(color="#94a3b8", family="JetBrains Mono"), height=300,
                legend=dict(orientation="h", y=1.05, bgcolor="rgba(0,0,0,0)"),
                margin=dict(l=10, r=10, t=40, b=40),
                xaxis=dict(gridcolor="#1e2d45"),
                yaxis=dict(gridcolor="#1e2d45", title="Drawdown (%)",
                           ticksuffix="%"),
                hovermode="x unified",
            )
            st.plotly_chart(fig_dd, width="stretch")

            # Rendements annuels
            st.markdown("**📅 Rendements annuels**")
            annual = {}
            for col in PORTF_COLS:
                yr_ret = perf[col].resample("YE").last().pct_change().dropna()
                annual[col] = yr_ret * 100
            annual_df = pd.DataFrame(annual)
            annual_df.index = annual_df.index.year

            fig_ann = go.Figure()
            for col in PORTF_COLS:
                if col in annual_df:
                    fig_ann.add_trace(go.Bar(
                        name=col,
                        x=annual_df.index.astype(str),
                        y=annual_df[col].round(2),
                        marker_color=PORTF_CLRS.get(col,"#94a3b8"),
                        opacity=0.85,
                        text=[f"{v:.1f}%" for v in annual_df[col]],
                        textposition="outside",
                        textfont=dict(size=9),
                    ))
            fig_ann.add_hline(y=0, line_width=1, line_color="#475569")
            fig_ann.update_layout(
                barmode="group",
                paper_bgcolor="rgba(0,0,0,0)", plot_bgcolor="rgba(0,0,0,0)",
                font=dict(color="#94a3b8", family="JetBrains Mono"), height=340,
                legend=dict(orientation="h", y=1.05, bgcolor="rgba(0,0,0,0)"),
                margin=dict(l=10, r=10, t=40, b=40),
                xaxis=dict(gridcolor="#1e2d45", title="Année"),
                yaxis=dict(gridcolor="#1e2d45", ticksuffix="%"),
            )
            st.plotly_chart(fig_ann, width="stretch")

            # Rendements mensuels — heatmap Portefeuille MF
            st.markdown("**🗓️ Rendements mensuels — Portefeuille MF (%)**")
            monthly = perf["Portefeuille MF"].resample("ME").last().pct_change().dropna() * 100
            monthly_df = monthly.groupby([monthly.index.year, monthly.index.month]).first().unstack()
            monthly_df.columns = ["Jan","Fév","Mar","Avr","Mai","Jun",
                                   "Jul","Aoû","Sep","Oct","Nov","Déc"][:len(monthly_df.columns)]
            fig_hm = go.Figure(go.Heatmap(
                z=monthly_df.values,
                x=monthly_df.columns.tolist(),
                y=monthly_df.index.tolist(),
                colorscale=[[0,"#ef4444"],[0.5,"#1e2d45"],[1,"#10b981"]],
                zmid=0,
                text=[[f"{v:.1f}%" if not np.isnan(v) else ""
                       for v in row] for row in monthly_df.values],
                texttemplate="%{text}",
                textfont=dict(size=9),
                hovertemplate="<b>%{y} %{x}</b><br>%{z:.2f}%<extra></extra>",
            ))
            fig_hm.update_layout(
                paper_bgcolor="rgba(0,0,0,0)", plot_bgcolor="rgba(0,0,0,0)",
                font=dict(color="#94a3b8", family="JetBrains Mono"),
                height=max(250, len(monthly_df)*35+60),
                margin=dict(l=60, r=10, t=20, b=40),
            )
            st.plotly_chart(fig_hm, width="stretch")

            # Export
            buf_bt = io.BytesIO()
            with pd.ExcelWriter(buf_bt, engine="openpyxl") as writer:
                perf.to_excel(writer, sheet_name="Performance")
                pd.DataFrame(tbl_data).to_excel(writer, sheet_name="Métriques", index=False)
                annual_df.to_excel(writer, sheet_name="Rendements annuels")
            st.download_button("⬇️ Exporter le backtesting (Excel)",
                               buf_bt.getvalue(), "backtesting_BRVM.xlsx",
                               mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

# ══ CORRÉLATIONS & DIVERSIFICATION ════════════════════════════
with t10:
    st.markdown(
        "<span class='pill'>Analyse</span>"
        "<p class='sh'>Corrélations & Diversification Sectorielle</p>",
        unsafe_allow_html=True)
    st.markdown("""<div class='fbox'>
    Matrice de corrélations · Clustering des titres · Concentration sectorielle · Performance par secteur<br>
    Basé sur l'historique des cours et la classification BRVM officielle (sectors.json)
    </div>""", unsafe_allow_html=True)

    if not data:
        st.info("👈 Chargez d'abord le fichier de données (sidebar).")
    else:
        c_min = data["cours"].index.min().date()
        c_max = data["cours"].index.max().date()

        # ── Paramètres ─────────────────────────────────────────
        st.markdown("**⚙️ Paramètres**")
        cp1, cp2, cp3 = st.columns(3)
        with cp1:
            corr_window = st.slider("Fenêtre corrélations (jours)", 60, 504, 252, 21,
                                    key="corr_win")
        with cp2:
            max_corr_cl = st.slider("Seuil clustering (corrélation max)", 0.3, 0.95, 0.70, 0.05,
                                    key="corr_cl")
        with cp3:
            perf_start = st.date_input("Début perf. sectorielle",
                value=max(c_min, min(c_max, pd.Timestamp("2020-01-01").date())),
                min_value=c_min, max_value=max(c_max, datetime.date.today()), key="perf_start")

        if st.button("🔗 Calculer les analyses", type="primary"):
            with st.spinner("Calcul des corrélations et diversification..."):
                corr_mat   = compute_correlation_matrix(data["cours"], corr_window)
                clusters, ordered_tickers, Z = cluster_tickers(corr_mat, max_corr_cl)
                sect_perf  = sector_performance(
                    data["cours"], SECTOR_MAP, perf_start, c_max)
            st.session_state.corr_mat  = corr_mat
            st.session_state.clusters  = clusters
            st.session_state.ord_tick  = ordered_tickers
            st.session_state.sect_perf = sect_perf
            st.success(f"✅ Matrice {corr_mat.shape[0]}×{corr_mat.shape[0]} · "
                       f"{len(set(clusters.values()))} clusters · "
                       f"{len(sect_perf.columns) if not sect_perf.empty else 0} secteurs")

        if "corr_mat" in st.session_state and st.session_state.corr_mat is not None:
            corr_mat = st.session_state.corr_mat
            clusters = st.session_state.clusters
            ordered  = st.session_state.ord_tick
            sect_perf= st.session_state.sect_perf

            # ── 1. Heatmap corrélations ────────────────────────
            st.markdown("---")
            st.markdown("**🌡️ Matrice de corrélations des rendements**")
            st.caption(f"Fenêtre : {corr_window} jours · "
                       f"Rouge = corrélation positive · Bleu = corrélation négative")

            # Réordonner par cluster pour regrouper les titres similaires
            ord_valid = [t for t in ordered if t in corr_mat.index]
            corr_ord  = corr_mat.loc[ord_valid, ord_valid]

            # Ajouter labels de cluster
            cl_labels = [f"{t}\n(C{clusters.get(t,'?')})" for t in ord_valid]

            fig_hm = go.Figure(go.Heatmap(
                z=corr_ord.values,
                x=cl_labels, y=cl_labels,
                colorscale=[[0,"#3b82f6"],[0.5,"#1e2d45"],[1,"#ef4444"]],
                zmid=0, zmin=-1, zmax=1,
                text=[[f"{v:.2f}" for v in row] for row in corr_ord.values],
                texttemplate="%{text}",
                textfont=dict(size=7),
                hovertemplate="<b>%{y} × %{x}</b><br>Corrélation : %{z:.3f}<extra></extra>",
                colorbar=dict(title="ρ", thickness=12),
            ))
            n_t = len(ord_valid)
            fig_hm.update_layout(
                paper_bgcolor="rgba(0,0,0,0)", plot_bgcolor="rgba(0,0,0,0)",
                font=dict(color="#94a3b8", family="JetBrains Mono", size=8),
                height=max(500, n_t * 20 + 100),
                margin=dict(l=100, r=20, t=40, b=100),
                xaxis=dict(tickangle=-45),
            )
            st.plotly_chart(fig_hm, width="stretch")

            # ── 2. Clustering ──────────────────────────────────
            st.markdown("---")
            st.markdown("**🔵 Clusters de titres corrélés**")
            st.caption("Titres dans le même cluster évoluent de manière similaire → "
                       "en conserver un seul améliore la diversification")

            n_clusters = max(clusters.values()) if clusters else 0
            CLUST_CLRS = ["#3b82f6","#10b981","#f59e0b","#ef4444","#8b5cf6",
                          "#06b6d4","#ec4899","#84cc16","#f97316","#a855f7"]

            # Grille de clusters
            cluster_groups = {}
            for t, c in clusters.items():
                cluster_groups.setdefault(c, []).append(t)

            cols_cl = st.columns(min(4, n_clusters))
            for i, (cl_id, members) in enumerate(sorted(cluster_groups.items())):
                clr = CLUST_CLRS[i % len(CLUST_CLRS)]
                with cols_cl[i % len(cols_cl)]:
                    members_str = " · ".join(sorted(members))
                    # Corrélation intra-cluster
                    if len(members) > 1:
                        sub_corr = corr_mat.loc[
                            [m for m in members if m in corr_mat.index],
                            [m for m in members if m in corr_mat.index]
                        ]
                        # Moyenne des corrélations hors diagonale
                        mask = ~np.eye(len(sub_corr), dtype=bool)
                        intra = sub_corr.values[mask].mean() if mask.any() else 1.0
                        intra_str = f"ρ intra = {intra:.2f}"
                    else:
                        intra_str = "titre unique"
                    st.markdown(
                        f"<div style='background:#161d2e;border-left:3px solid {clr};"
                        f"border-radius:6px;padding:10px;margin-bottom:8px;'>"
                        f"<div style='color:{clr};font-weight:700;font-size:11px;'>"
                        f"Cluster {cl_id} · {len(members)} titre(s) · {intra_str}</div>"
                        f"<div style='color:#94a3b8;font-size:10px;margin-top:4px;'>"
                        f"{members_str}</div></div>",
                        unsafe_allow_html=True
                    )

            # ── 3. Concentration sectorielle ───────────────────
            st.markdown("---")
            st.markdown("**🏭 Concentration sectorielle**")

            # Portefeuille actuel si disponible
            pw_current = st.session_state.pw
            if pw_current is not None and not pw_current.empty:
                sect_pf = sector_allocation(pw_current, SECTOR_MAP,
                                            data["tickers"])
                sect_bm = benchmark_sector_weights(SECTOR_MAP, data["cours"])

                # Aligner les secteurs
                all_sects = sorted(set(sect_pf.index) | set(sect_bm.index))
                pf_vals = [sect_pf.get(s, 0) for s in all_sects]
                bm_vals = [sect_bm.get(s, 0) for s in all_sects]

                fig_sect = go.Figure()
                fig_sect.add_trace(go.Bar(
                    name="Portefeuille MF", x=all_sects, y=[v*100 for v in pf_vals],
                    marker_color="#3b82f6", opacity=0.85,
                    text=[f"{v*100:.1f}%" for v in pf_vals],
                    textposition="outside", textfont=dict(size=9)
                ))
                fig_sect.add_trace(go.Bar(
                    name="BRVM Composite", x=all_sects, y=[v*100 for v in bm_vals],
                    marker_color="#f59e0b", opacity=0.6,
                    text=[f"{v*100:.1f}%" for v in bm_vals],
                    textposition="outside", textfont=dict(size=9)
                ))
                fig_sect.update_layout(
                    barmode="group",
                    paper_bgcolor="rgba(0,0,0,0)", plot_bgcolor="rgba(0,0,0,0)",
                    font=dict(color="#94a3b8", family="JetBrains Mono"), height=380,
                    legend=dict(orientation="h", y=1.08, bgcolor="rgba(0,0,0,0)"),
                    margin=dict(l=10, r=10, t=50, b=80),
                    xaxis=dict(gridcolor="#1e2d45", tickangle=-30),
                    yaxis=dict(gridcolor="#1e2d45", ticksuffix="%",
                               title="Poids (%)"),
                )
                st.plotly_chart(fig_sect, width="stretch")

                # Tableau écarts surpoids/sous-poids
                st.markdown("**Écarts vs benchmark (surpoids / sous-poids)**")
                ecarts = []
                for s in all_sects:
                    pf_w = sect_pf.get(s, 0) * 100
                    bm_w = sect_bm.get(s, 0) * 100
                    diff = pf_w - bm_w
                    ecarts.append({
                        "Secteur":  s,
                        "Ptf MF (%)":  f"{pf_w:.1f}%",
                        "Benchmark (%)": f"{bm_w:.1f}%",
                        "Écart":   f"{'▲' if diff>0.5 else '▼' if diff<-0.5 else '≈'} "
                                   f"{diff:+.1f}%",
                        "_diff": diff,
                    })
                df_ecarts = pd.DataFrame(ecarts).sort_values("_diff",ascending=False)
                st.dataframe(df_ecarts.drop("_diff",axis=1),
                             width="stretch", hide_index=True)
            else:
                st.info("ℹ️ Construisez d'abord un portefeuille (onglet 📂) "
                        "pour voir la concentration sectorielle.")

            # ── 4. Performance sectorielle ─────────────────────
            st.markdown("---")
            st.markdown("**📈 Performance sectorielle historique**")

            if not sect_perf.empty:
                fig_sp = go.Figure()
                SECT_CLRS = ["#3b82f6","#10b981","#f59e0b","#ef4444",
                             "#8b5cf6","#06b6d4","#ec4899"]
                for i, col in enumerate(sect_perf.columns):
                    final_ret = (sect_perf[col].iloc[-1] - 1) * 100
                    fig_sp.add_trace(go.Scatter(
                        x=sect_perf.index, y=sect_perf[col] * 100 - 100,
                        name=f"{col} ({final_ret:+.1f}%)",
                        line=dict(color=SECT_CLRS[i % len(SECT_CLRS)], width=2),
                        hovertemplate=f"<b>{col}</b><br>"
                                      f"%{{x|%d/%m/%Y}}<br>"
                                      f"Perf : %{{y:+.2f}}%<extra></extra>"
                    ))
                fig_sp.add_hline(y=0, line_width=1, line_color="#475569")
                fig_sp.update_layout(
                    paper_bgcolor="rgba(0,0,0,0)", plot_bgcolor="rgba(0,0,0,0)",
                    font=dict(color="#94a3b8", family="JetBrains Mono"), height=420,
                    legend=dict(orientation="h", y=1.05, bgcolor="rgba(0,0,0,0)",
                                font=dict(size=10)),
                    margin=dict(l=10, r=10, t=50, b=40),
                    xaxis=dict(gridcolor="#1e2d45"),
                    yaxis=dict(gridcolor="#1e2d45", ticksuffix="%",
                               title="Performance cumulée (%)"),
                    hovermode="x unified",
                )
                st.plotly_chart(fig_sp, width="stretch")

                # Tableau perf annuelle par secteur
                st.markdown("**Rendements annuels par secteur (%)**")
                ann_sect = {}
                for col in sect_perf.columns:
                    yr_ret = sect_perf[col].resample("YE").last().pct_change().dropna() * 100
                    ann_sect[col] = yr_ret
                ann_df = pd.DataFrame(ann_sect)
                ann_df.index = ann_df.index.year
                st.dataframe(ann_df.round(2).style.format("{:+.2f}%"),
                             width="stretch")

                # Export
                buf_cd = io.BytesIO()
                with pd.ExcelWriter(buf_cd, engine="openpyxl") as writer:
                    corr_mat.round(4).to_excel(writer, sheet_name="Corrélations")
                    sect_perf.to_excel(writer, sheet_name="Perf sectorielle")
                    if pw_current is not None:
                        df_ecarts.drop("_diff",axis=1).to_excel(
                            writer, sheet_name="Concentration sectorielle", index=False)
                st.download_button(
                    "⬇️ Exporter analyses (Excel)", buf_cd.getvalue(),
                    "correlations_diversification_BRVM.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                )
            else:
                st.warning("Données insuffisantes pour calculer la performance sectorielle.")

# ══ DONNÉES ════════════════════════════════════════════════════
with t11:
    st.markdown("<span class='pill'>Sources</span><p class='sh'>Aperçu des données chargées</p>", unsafe_allow_html=True)
    c1,c2,c3 = st.columns(3)
    c1.metric("Observations cours", len(data["cours"]))
    c2.metric("Première date", str(data["cours"].index[0].date()))
    c3.metric("Dernière date",  str(data["cours"].index[-1].date()))
    st.markdown(f"**{len(data['tickers'])} titres :** {', '.join(data['tickers'])}")
    st.markdown("---")

    ti1, ti2, ti3 = st.tabs(["📈 Cours historiques", "💸 Dividendes", "🏢 Résultats nets"])
    with ti1:
        sel = st.multiselect("Titres", data["tickers"], default=data["tickers"][:6])
        if sel:
            fig_c = go.Figure()
            for t in sel:
                s = data["cours"][t].dropna()
                fig_c.add_trace(go.Scatter(x=s.index, y=s, name=t, mode="lines", line=dict(width=1.5)))
            fig_c.update_layout(paper_bgcolor="rgba(0,0,0,0)", plot_bgcolor="rgba(0,0,0,0)",
                                 font=dict(color="#94a3b8",family="JetBrains Mono"), height=400,
                                 legend=dict(bgcolor="rgba(0,0,0,0)"),
                                 xaxis=dict(gridcolor="#1e2d45"), yaxis=dict(gridcolor="#1e2d45"),
                                 hovermode="x unified")
            st.plotly_chart(fig_c, width="stretch")
    with ti2:
        st.dataframe(data["dividendes"].set_index("Date"), width="stretch")
    with ti3:
        rn = data["resultat_net"]
        rows2 = [{"Ticker":t,"Année":y,"Résultat net (MFCFA)":v/1e6}
                 for t,yrs in rn.items() for y,v in yrs.items()]
        if rows2:
            df_rn = pd.DataFrame(rows2).pivot(index="Ticker",columns="Année",values="Résultat net (MFCFA)")
            st.dataframe(df_rn.style.format("{:,.0f}"), width="stretch")
