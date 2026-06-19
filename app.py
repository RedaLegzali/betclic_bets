# -*- coding: utf-8 -*-
"""
Value Bet — Coupe du Monde  ·  ton conseiller paris foot
========================================================
App Streamlit mobile-first, identite BetClic (rouge / jaune, fond sombre).

CE QU'ELLE FAIT
  - 3 paris filtres par match : Sur (cote >=1.80), Equilibre (>=2.50), Audacieux (>=3.00)
  - Modele V1 (forme + niveau + marche + marge de securite)
  - Modele V2 (Poisson + Monte Carlo) qui calcule toutes les probas de marche
  - Compare modele vs cotes BetClic -> value -> recommandation OUI / A eviter
  - Portefeuille : base PROTEGEE + gains qui font grossir les mises sures (Kelly 1/4 plafonne)
  - Suivi : tu enregistres tes paris/resultats -> ROI, reussite, historique
  - Cotes en direct UNIQUEMENT quand tu appuies sur "Rafraichir" (1 credit API)
  - Ouvrir l'app = 0 credit (charge la derniere photo des cotes)
  - Coach "Quand rafraichir" base sur l'heure des compos (~75 min avant le match)

POUR MODIFIER PLUS TARD : voir le README. Les reglages clefs sont en haut
(section REGLAGES) et la table ELO (section MODELE).
"""

import math
import json
import datetime as dt
from zoneinfo import ZoneInfo

import numpy as np
import pandas as pd
import requests
import streamlit as st

# =====================================================================
#  REGLAGES GENERAUX  (modifie ici sans risque)
# =====================================================================
TZ = ZoneInfo("Europe/Paris")
ODDS_API_BASE = "https://api.the-odds-api.com/v4"
DEFAULT_SPORT_KEY = "soccer_fifa_world_cup"   # cle CDM dans The Odds API
REGION = "eu"                                 # cotes francaises (inclut BetClic)
BOOKMAKER = None #"betclic"
MARKETS = "h2h,totals"                         # 1N2 + over/under (1 appel)
LINEUP_MINUTES_BEFORE = 75                     # compos ~75 min avant le coup d'envoi
EDGE_MIN = 0.04                                # value minimale pour recommander (4%)
SAFETY = 0.70                                  # marge de securite : on degonfle la value
KELLY_FRACTION = 0.25                          # Kelly 1/4 (prudent)
SEED_CSV = "data/historique_seed.csv"

# Reglages portefeuille par defaut (modifiables dans l'onglet Reglages)
DEFAULTS = {
    "base_capital": 100.0,   # capital de base PROTEGE
    "stake_pct": 0.05,       # mise de reference = 5% de la base
    "stake_cap": 10.0,       # plafond absolu d'une mise
    "max_pct_bankroll": 0.08,  # une mise ne depasse jamais 8% du portefeuille
    "profil": "Prudent",
    "use_monte_carlo": False,
    "mc_sims": 10000,
}

st.set_page_config(page_title="Value Bet — CDM", page_icon="⚽",
                   layout="centered", initial_sidebar_state="collapsed")

# =====================================================================
#  STYLE  (theme BetClic : rouge Magma, jaune cotes, fond encre)
# =====================================================================
st.markdown("""
<meta name="apple-mobile-web-app-capable" content="yes">
<meta name="apple-mobile-web-app-status-bar-style" content="black-translucent">
<style>
:root{ --red:#F5223B; --yellow:#FFC400; --green:#2BD66A; --muted:#8B8E9C; }
.block-container{padding-top:1rem;padding-bottom:5rem;max-width:520px}
#MainMenu, footer, header {visibility:hidden}
h1,h2,h3,h4{letter-spacing:-.01em}
.stApp{background:#0A0B0F}
/* en-tete maison */
.hdr{display:flex;align-items:center;gap:10px;margin-bottom:.3rem}
.hdr .logo{background:var(--red);color:#fff;font-weight:800;font-style:italic;
  padding:3px 9px;border-radius:7px;font-size:18px}
.hdr .sub{color:var(--muted);font-size:12px;font-family:monospace}
/* cartes */
.card{background:#14161E;border:1px solid rgba(255,255,255,.07);border-radius:16px;
  padding:14px 15px;margin-bottom:11px}
.tier-sur{border-left:4px solid var(--green)}
.tier-equ{border-left:4px solid var(--yellow)}
.tier-aud{border-left:4px solid var(--red)}
.cote{color:var(--yellow);font-weight:800;font-size:22px;font-family:monospace}
.badge{font-family:monospace;font-size:10px;font-weight:700;text-transform:uppercase;
  letter-spacing:.06em;padding:3px 8px;border-radius:7px;display:inline-block}
.b-sur{color:var(--green);background:rgba(43,214,106,.13)}
.b-equ{color:var(--yellow);background:rgba(255,196,0,.13)}
.b-aud{color:var(--red);background:rgba(245,34,59,.13)}
.b-go{color:#04150e;background:var(--green)}
.b-no{color:var(--red);background:rgba(245,34,59,.12);border:1px solid rgba(245,34,59,.35)}
.muted{color:var(--muted);font-size:12px}
.big{font-size:30px;font-weight:800;font-family:monospace}
.pos{color:var(--green)} .neg{color:var(--red)}
.pick{font-size:16px;font-weight:700}
.stImage{border-radius:12px}
hr{border-color:rgba(255,255,255,.07)}
/* boutons rouges */
.stButton>button{border-radius:11px;font-weight:700}
div[data-testid="stRadio"] label{font-size:13px}
</style>
""", unsafe_allow_html=True)


# =====================================================================
#  STOCKAGE  (Google Sheets si configure, sinon memoire de session)
# =====================================================================
BET_COLS = ["id", "date_pari", "match", "marche", "selection", "cote",
            "mise", "statut", "gain", "freebet", "note"]


@st.cache_resource(show_spinner=False)
def _gspread_sheet():
    """Connexion Google Sheets. Renvoie l'objet feuille ou None."""
    try:
        import gspread
        from google.oauth2.service_account import Credentials
        if "gcp_service_account" not in st.secrets or "sheet_id" not in st.secrets:
            return None
        scopes = ["https://www.googleapis.com/auth/spreadsheets"]
        creds = Credentials.from_service_account_info(
            dict(st.secrets["gcp_service_account"]), scopes=scopes)
        gc = gspread.authorize(creds)
        return gc.open_by_key(st.secrets["sheet_id"])
    except Exception as e:  # connexion impossible -> mode local
        st.session_state["sheets_error"] = str(e)
        return None


def _ws(sh, title, header):
    """Recupere ou cree un onglet avec son en-tete."""
    try:
        ws = sh.worksheet(title)
    except Exception:
        ws = sh.add_worksheet(title=title, rows=200, cols=max(2, len(header)))
        ws.append_row(header)
    return ws


def load_state():
    """Charge bets + reglages + snapshot une seule fois par session."""
    if st.session_state.get("loaded"):
        return
    sh = _gspread_sheet()
    st.session_state["sheets_ok"] = sh is not None

    # --- Reglages ---
    settings = dict(DEFAULTS)
    # --- Paris ---
    try:
        seed = pd.read_csv(SEED_CSV)
    except Exception:
        seed = pd.DataFrame(columns=BET_COLS)

    if sh is not None:
        try:
            ws_b = _ws(sh, "bets", BET_COLS)
            rows = ws_b.get_all_records()
            if rows:
                bets = pd.DataFrame(rows)
            else:  # 1re fois : on seed la feuille avec l'historique
                bets = seed.copy()
                if not bets.empty:
                    ws_b.append_rows(bets[BET_COLS].astype(str).values.tolist())
            ws_s = _ws(sh, "settings", ["key", "value"])
            for r in ws_s.get_all_records():
                k, v = r.get("key"), r.get("value")
                if k in settings:
                    settings[k] = _coerce(k, v)
            ws_snap = _ws(sh, "snapshot", ["json", "time"])
            snap_rows = ws_snap.get_all_records()
            if snap_rows:
                st.session_state["snapshot"] = json.loads(snap_rows[-1]["json"])
                st.session_state["snapshot_time"] = snap_rows[-1]["time"]
        except Exception as e:
            st.session_state["sheets_error"] = str(e)
            bets = seed.copy()
    else:
        bets = seed.copy()

    # nettoyage types
    for c in ["cote", "mise", "gain"]:
        if c in bets:
            bets[c] = pd.to_numeric(bets[c], errors="coerce").fillna(0.0)
    st.session_state["bets"] = bets.reset_index(drop=True)
    st.session_state["settings"] = settings
    st.session_state.setdefault("snapshot", None)
    st.session_state.setdefault("snapshot_time", None)
    st.session_state.setdefault("api_remaining", None)
    st.session_state["loaded"] = True


def _coerce(key, v):
    if key in ("base_capital", "stake_pct", "stake_cap", "max_pct_bankroll", "mc_sims"):
        try:
            return float(v)
        except Exception:
            return DEFAULTS[key]
    if key == "use_monte_carlo":
        return str(v).lower() in ("true", "1", "oui", "yes")
    return v


def save_setting(key, value):
    st.session_state["settings"][key] = value
    sh = _gspread_sheet()
    if sh is None:
        return
    try:
        ws = _ws(sh, "settings", ["key", "value"])
        cell = None
        try:
            cell = ws.find(str(key))
        except Exception:
            cell = None
        if cell:
            ws.update_cell(cell.row, 2, str(value))
        else:
            ws.append_row([str(key), str(value)])
    except Exception as e:
        st.session_state["sheets_error"] = str(e)


def add_bet(row: dict):
    df = st.session_state["bets"]
    row = {c: row.get(c, "") for c in BET_COLS}
    row["id"] = (int(pd.to_numeric(df["id"], errors="coerce").max()) + 1) if len(df) else 1
    st.session_state["bets"] = pd.concat([df, pd.DataFrame([row])], ignore_index=True)
    sh = _gspread_sheet()
    if sh is not None:
        try:
            _ws(sh, "bets", BET_COLS).append_row([str(row[c]) for c in BET_COLS])
        except Exception as e:
            st.session_state["sheets_error"] = str(e)


def update_bet(bet_id, statut, gain):
    df = st.session_state["bets"]
    idx = df.index[pd.to_numeric(df["id"], errors="coerce") == int(bet_id)]
    if len(idx) == 0:
        return
    df.loc[idx, "statut"] = statut
    df.loc[idx, "gain"] = gain
    st.session_state["bets"] = df
    sh = _gspread_sheet()
    if sh is not None:
        try:
            ws = _ws(sh, "bets", BET_COLS)
            cell = ws.find(str(int(bet_id)))  # 1re colonne = id
            if cell:
                ws.update_cell(cell.row, BET_COLS.index("statut") + 1, statut)
                ws.update_cell(cell.row, BET_COLS.index("gain") + 1, str(gain))
        except Exception as e:
            st.session_state["sheets_error"] = str(e)


def save_snapshot(snapshot):
    st.session_state["snapshot"] = snapshot
    t = dt.datetime.now(TZ).isoformat()
    st.session_state["snapshot_time"] = t
    sh = _gspread_sheet()
    if sh is not None:
        try:
            _ws(sh, "snapshot", ["json", "time"]).append_row([json.dumps(snapshot), t])
        except Exception as e:
            st.session_state["sheets_error"] = str(e)


# =====================================================================
#  API  (appelee UNIQUEMENT au clic sur Rafraichir)
# =====================================================================
def sport_key():
    return st.secrets.get("SPORT_KEY", DEFAULT_SPORT_KEY) if hasattr(st, "secrets") else DEFAULT_SPORT_KEY


def fetch_live_odds():
    """Va chercher les cotes BetClic en direct. 1 appel = plusieurs credits."""
    key = st.secrets.get("ODDS_API_KEY") if hasattr(st, "secrets") else None
    if not key:
        return None, "Pas de cle API (ODDS_API_KEY). Mode manuel/demo actif."
    url = f"{ODDS_API_BASE}/sports/{sport_key()}/odds"
    params = {"apiKey": key, "regions": REGION, "markets": MARKETS,
              "oddsFormat": "decimal", "bookmakers": BOOKMAKER}
    try:
        r = requests.get(url, params=params, timeout=15)
    except Exception as e:
        return None, f"Reseau : {e}"
    # credits restants donnes par l'API dans les en-tetes
    st.session_state["api_remaining"] = r.headers.get("x-requests-remaining")
    st.session_state["api_used"] = r.headers.get("x-requests-used")
    if r.status_code != 200:
        return None, f"API {r.status_code} : {r.text[:140]}"
    matches = parse_odds(r.json())
    return matches, None


def parse_odds(data):
    """Transforme la reponse API en liste de matchs normalises."""
    out = []
    for ev in data:
        home, away = ev.get("home_team"), ev.get("away_team")
        m = {"home": home, "away": away, "commence": ev.get("commence_time"),
             "h2h": {}, "totals": {}}
        for bk in ev.get("bookmakers", []):
            for mk in bk.get("markets", []):
                if mk["key"] == "h2h":
                    for o in mk["outcomes"]:
                        if o["name"] == home:
                            m["h2h"]["home"] = o["price"]
                        elif o["name"] == away:
                            m["h2h"]["away"] = o["price"]
                        else:
                            m["h2h"]["draw"] = o["price"]
                elif mk["key"] == "totals":
                    for o in mk["outcomes"]:
                        pt = o.get("point")
                        side = "over" if o["name"].lower().startswith("over") else "under"
                        m["totals"].setdefault(str(pt), {})[side] = o["price"]
        out.append(m)
    return out


# =====================================================================
#  MODELE  (V1 + V2 Poisson / Monte Carlo)
# =====================================================================
# ELO approximatif des nations (modifie/complete librement). Defaut = 1500.
ELO = {
    "France": 2050, "Brazil": 2030, "Bresil": 2030, "Spain": 2040, "Espagne": 2040,
    "Argentina": 2040, "Argentine": 2040, "England": 2010, "Angleterre": 2010,
    "Portugal": 1990, "Netherlands": 1960, "Pays-Bas": 1960, "Belgium": 1950,
    "Belgique": 1950, "Germany": 1980, "Allemagne": 1980, "Croatia": 1900, "Croatie": 1900,
    "Uruguay": 1900, "Morocco": 1880, "Maroc": 1880, "Switzerland": 1870, "Suisse": 1870,
    "USA": 1820, "Mexico": 1820, "Mexique": 1820, "Japan": 1830, "Japon": 1830,
    "Senegal": 1850, "Norway": 1830, "Norvege": 1830, "Ecuador": 1800, "Equateur": 1800,
    "Egypt": 1760, "Egypte": 1760, "Iran": 1760, "Australia": 1740, "Australie": 1740,
    "Qatar": 1650, "Paraguay": 1740, "Algeria": 1800, "Algerie": 1800, "Turkey": 1820,
    "Turquie": 1820, "Scotland": 1780, "Ecosse": 1780, "Canada": 1760,
    "Bosnia and Herzegovina": 1720, "Bosnie-Herzegovine": 1720, "New Zealand": 1620,
    "Nouvelle-Zelande": 1620, "Saudi Arabia": 1680, "Arabie Saoudite": 1680,
    "South Africa": 1660, "Afrique du Sud": 1660, "Haiti": 1560, "DR Congo": 1740,
    "RD Congo": 1740, "Cape Verde": 1700, "Cap-Vert": 1700, "Iraq": 1640, "Irak": 1640,
}


def elo(team):
    return ELO.get(team, 1500)


def devig(odds_list):
    """Probas reelles (sans marge) a partir d'une liste de cotes."""
    inv = [1.0 / o for o in odds_list if o and o > 1]
    s = sum(inv)
    return [x / s for x in inv] if s > 0 else inv


def pois(k, lam):
    return math.exp(-lam) * lam ** k / math.factorial(k)


def total_mu_from_over(p_over, line=2.5):
    """Trouve le nombre total de buts attendu mu tel que P(total>line)=p_over."""
    lo, hi = 0.2, 6.0
    thr = int(math.floor(line))  # >2.5 <=> total>=3
    for _ in range(40):
        mid = (lo + hi) / 2
        p = 1 - sum(pois(k, mid) for k in range(thr + 1))
        if p < p_over:
            lo = mid
        else:
            hi = mid
    return (lo + hi) / 2


def lambdas(match):
    """
    Estime les buts attendus (lambda) de chaque equipe en melangeant :
      - le MARCHE (cotes BetClic : 1N2 + over/under)
      - le MODELE (ELO) -> permet au modele de NE PAS etre d'accord avec le marche
    C'est ce desaccord qui cree la 'value'.
    """
    home, away = match["home"], match["away"]
    # total de buts attendu
    mu = 2.6
    tot = match.get("totals", {})
    if "2.5" in tot and "over" in tot["2.5"] and "under" in tot["2.5"]:
        p_over, _ = devig([tot["2.5"]["over"], tot["2.5"]["under"]])
        mu = total_mu_from_over(p_over, 2.5)
    # tilt marche (qui est favori) a partir du 1N2
    sup_market = 0.0
    h2h = match.get("h2h", {})
    if all(k in h2h for k in ("home", "draw", "away")):
        ph, pd_, pa = devig([h2h["home"], h2h["draw"], h2h["away"]])
        sup_market = max(-2.5, min(2.5, (ph - pa) * 2.2))
    # tilt modele (ELO)
    sup_model = max(-2.5, min(2.5, (elo(home) - elo(away)) / 150.0))
    # melange : 60% marche, 40% modele
    sup = 0.6 * sup_market + 0.4 * sup_model
    lh = max(0.15, (mu + sup) / 2)
    la = max(0.15, (mu - sup) / 2)
    return lh, la


def score_grid(lh, la, n=9):
    h = np.array([pois(i, lh) for i in range(n)])
    a = np.array([pois(j, la) for j in range(n)])
    return np.outer(h, a)


def monte_carlo(lh, la, n_sims):
    h = np.random.poisson(lh, n_sims)
    a = np.random.poisson(la, n_sims)
    return h, a


def market_probs(match, settings):
    """Probas du modele pour tous les marches d'un match."""
    lh, la = lambdas(match)
    if settings.get("use_monte_carlo"):
        h, a = monte_carlo(lh, la, int(settings.get("mc_sims", 10000)))
        tot = h + a
        P = {
            "home": np.mean(h > a), "draw": np.mean(h == a), "away": np.mean(h < a),
            "over15": np.mean(tot >= 2), "over25": np.mean(tot >= 3),
            "under25": np.mean(tot <= 2), "btts": np.mean((h >= 1) & (a >= 1)),
            "home_o05": np.mean(h >= 1), "away_o05": np.mean(a >= 1),
        }
    else:
        g = score_grid(lh, la)
        idx = np.indices(g.shape)
        i, j = idx[0], idx[1]
        P = {
            "home": g[i > j].sum(), "draw": np.trace(g), "away": g[i < j].sum(),
            "over15": g[(i + j) >= 2].sum(), "over25": g[(i + j) >= 3].sum(),
            "under25": g[(i + j) <= 2].sum(), "btts": g[(i >= 1) & (j >= 1)].sum(),
            "home_o05": 1 - g[0, :].sum(), "away_o05": 1 - g[:, 0].sum(),
        }
    P["dc_1x"] = P["home"] + P["draw"]
    P["dc_x2"] = P["away"] + P["draw"]
    P["dc_12"] = P["home"] + P["away"]
    return {k: float(v) for k, v in P.items()}, lh, la


# Libelles lisibles des marches
def labels(match):
    h, a = match["home"], match["away"]
    return {
        "home": f"Victoire {h}", "draw": "Match nul", "away": f"Victoire {a}",
        "dc_1x": f"{h} ou nul", "dc_x2": f"{a} ou nul", "dc_12": f"{h} ou {a}",
        "over15": "Plus de 1.5 but", "over25": "Plus de 2.5 buts",
        "under25": "Moins de 2.5 buts", "btts": "Les 2 equipes marquent",
        "home_o05": f"{h} marque", "away_o05": f"{a} marque",
    }


def candidates(match, settings):
    """Construit la liste des paris evaluables (modele + cote dispo)."""
    P, lh, la = market_probs(match, settings)
    lab = labels(match)
    cands = []

    # cotes venant du marche (API)
    market_cotes = {}
    h2h = match.get("h2h", {})
    if "home" in h2h:
        market_cotes["home"] = h2h["home"]
    if "draw" in h2h:
        market_cotes["draw"] = h2h["draw"]
    if "away" in h2h:
        market_cotes["away"] = h2h["away"]
    tot = match.get("totals", {}).get("2.5", {})
    if "over" in tot:
        market_cotes["over25"] = tot["over"]
    if "under" in tot:
        market_cotes["under25"] = tot["under"]

    # cotes saisies a la main (mode manuel) pour ce match
    manual = st.session_state.get("manual_odds", {}).get(match_key(match), {})
    market_cotes.update({k: v for k, v in manual.items() if v and v > 1})

    for mk, cote in market_cotes.items():
        if mk not in P:
            continue
        p = P[mk]
        edge = p * cote - 1.0          # value brute
        edge_adj = edge * SAFETY        # marge de securite
        cands.append({
            "key": mk, "label": lab[mk], "cote": float(cote),
            "p": p, "implied": 1.0 / cote, "edge": edge_adj,
            "conf": int(round(p * 100)),
        })
    return cands, P, lh, la


def risk_level(p):
    return "Faible" if p >= 0.62 else ("Moyen" if p >= 0.45 else "Eleve")

def pick_by_categories(cands):
    """
    Retourne les 2 meilleures cotes par catégorie.
    On n'exige plus edge > 0, sinon l'app peut afficher vide.
    Tri intelligent : value d'abord, puis confiance modèle.
    """
    categories = {
        "cat_1": {
            "name": "Cotes 1.50 à 2.00",
            "min": 1.50,
            "max": 2.00,
        },
        "cat_2": {
            "name": "Cotes 2.10 à 3.50",
            "min": 2.10,
            "max": 3.50,
        },
        "cat_3": {
            "name": "Cotes 3.60 et +",
            "min": 3.60,
            "max": 999.00,
        },
    }
    out = {}
    for key, cfg in categories.items():
        eligible = [
            c for c in cands
            if cfg["min"] <= c["cote"] <= cfg["max"]
        ]
        eligible = sorted(
            eligible,
            key=lambda c: (c["edge"], c["p"], c["conf"]),
            reverse=True
        )
        out[key] = {
            "name": cfg["name"],
            "picks": eligible[:2]
        }
    return out


def render_candidate(match, category_name, cand, bank, index):
    """
    Affiche une carte pour une cote sélectionnée.
    """
    if cand["edge"] >= EDGE_MIN:
        verdict = "RECOMMANDÉ"
        badge_class = "b-go"
    elif cand["edge"] > 0:
        verdict = "INTÉRESSANT"
        badge_class = "b-equ"
    else:
        verdict = "MEILLEURE OPTION, MAIS PAS VALUE"
        badge_class = "b-no"
    stake = stake_for(
        cand["edge"],
        cand["cote"],
        cand["p"],
        "sur",
        S,
        bank
    )
    st.markdown(
        f"""
        <div class='card'>
            <div style='display:flex;justify-content:space-between;align-items:center'>
                <span class='badge b-sur'>{category_name} · Top {index}</span>
                <span class='badge {badge_class}'>{verdict}</span>
            </div>
            <div style='display:flex;justify-content:space-between;align-items:center;margin-top:10px'>
                <div>
                    <div class='pick'>{cand['label']}</div>
                    <div class='muted'>
                        Confiance {cand['conf']}/100 · risque {risk_level(cand['p']).lower()}
                        · value {cand['edge']*100:+.1f}%
                    </div>
                </div>
                <div class='cote'>{cand['cote']:.2f}</div>
            </div>
            <div class='muted' style='margin-top:8px'>
                Proba modèle : {cand['p']*100:.0f}% ·
                Proba bookmaker : {cand['implied']*100:.0f}% ·
                Mise conseillée : <b style='color:#fff'>{stake:.2f} €</b>
            </div>
        </div>
        """,
        unsafe_allow_html=True
    )


# =====================================================================
#  PORTEFEUILLE
# =====================================================================
def net_pnl(df):
    """P&L net des paris regles. Freebet : on ne deduit pas la mise."""
    net = 0.0
    for _, r in df.iterrows():
        statut = str(r.get("statut", "")).lower()
        mise = float(r.get("mise", 0) or 0)
        gain = float(r.get("gain", 0) or 0)
        fb = str(r.get("freebet", "non")).lower() in ("oui", "true", "1")
        if statut.startswith("gagn"):
            net += gain if fb else (gain - mise)
        elif statut.startswith("perd"):
            net += 0 if fb else -mise
        # annule / en attente : 0
    return net


def bankroll(settings, df):
    return float(settings["base_capital"]) + net_pnl(df)


def stake_for(edge, cote, p, tier, settings, bank):
    """Mise conseillee : Kelly 1/4 plafonne, base protegee, profil prudent."""
    if edge <= 0 or cote <= 1:
        return 0.0
    base = float(settings["base_capital"])
    # reducteur si on entame la base (drawdown)
    draw = min(1.0, bank / base) if base > 0 else 1.0
    # Kelly fractionnaire
    kelly_f = max(0.0, (p * cote - 1) / (cote - 1))
    stake = KELLY_FRACTION * kelly_f * bank
    # plafonds prudents
    cap = min(float(settings["stake_cap"]),
              float(settings["max_pct_bankroll"]) * bank)
    if settings.get("profil") == "Prudent":
        cap *= 0.85
    # paliers : equilibre et audacieux misent moins
    tier_mult = {"sur": 1.0, "equ": 0.6, "aud": 0.35}.get(tier, 1.0)
    stake = min(stake, cap) * tier_mult * draw
    return round(max(0.0, stake), 2)


# =====================================================================
#  COACH "QUAND RAFRAICHIR"
# =====================================================================
def parse_dt(iso):
    try:
        d = dt.datetime.fromisoformat(str(iso).replace("Z", "+00:00"))
        return d.astimezone(TZ)
    except Exception:
        return None


def timing_advice(matches):
    now = dt.datetime.now(TZ)
    windows = []
    for m in matches:
        ko = parse_dt(m.get("commence"))
        if not ko:
            continue
        lineup = ko - dt.timedelta(minutes=LINEUP_MINUTES_BEFORE)
        windows.append((lineup, ko, f"{m['home']} - {m['away']}"))
    windows.sort()
    # fenetre active : on est entre compos et coup d'envoi
    for lineup, ko, name in windows:
        if lineup <= now <= ko:
            return ("now", f"Compos tombees pour {name}. C'est le moment : rafraichis.")
    # prochaine fenetre
    fut = [(l, k, n) for (l, k, n) in windows if l > now]
    if fut:
        l, k, n = fut[0]
        h = l.strftime("%H:%M")
        return ("wait", f"Prochain bon creneau : {h} (compos {n}). Inutile de rafraichir avant.")
    return ("idle", "Pas de match a venir aujourd'hui dans la derniere photo des cotes.")


# =====================================================================
#  DONNEES DEMO  (avant de brancher l'API / pour voir l'app tout de suite)
# =====================================================================
def demo_matches():
    base = dt.datetime.now(TZ).replace(minute=0, second=0, microsecond=0)
    return [
        {"home": "France", "away": "Croatie",
         "commence": (base + dt.timedelta(hours=2)).astimezone(dt.timezone.utc).isoformat(),
         "h2h": {"home": 1.95, "draw": 3.40, "away": 4.10},
         "totals": {"2.5": {"over": 2.10, "under": 1.75}}},
        {"home": "Bresil", "away": "Maroc",
         "commence": (base + dt.timedelta(hours=5)).astimezone(dt.timezone.utc).isoformat(),
         "h2h": {"home": 1.62, "draw": 3.80, "away": 5.50},
         "totals": {"2.5": {"over": 1.80, "under": 2.00}}},
        {"home": "Angleterre", "away": "Belgique",
         "commence": (base + dt.timedelta(hours=7)).astimezone(dt.timezone.utc).isoformat(),
         "h2h": {"home": 2.20, "draw": 3.30, "away": 3.30},
         "totals": {"2.5": {"over": 1.95, "under": 1.85}}},
    ]


def match_key(m):
    return f"{m['home']}|{m['away']}"


# =====================================================================
#  APP
# =====================================================================
load_state()
S = st.session_state["settings"]
bets_df = st.session_state["bets"]

# ---- En-tete ----
snap_time = parse_dt(st.session_state.get("snapshot_time")) if st.session_state.get("snapshot_time") else None
freshness = "jamais"
if snap_time:
    mins = int((dt.datetime.now(TZ) - snap_time).total_seconds() // 60)
    freshness = f"il y a {mins} min" if mins > 0 else "a l'instant"

st.markdown(
    f"<div class='hdr'><span class='logo'>Betclic</span>"
    f"<div><div style='font-weight:700'>Value Bet · CDM</div>"
    f"<div class='sub'>cotes a jour : {freshness}</div></div></div>",
    unsafe_allow_html=True)

cren_kind, cren_msg = "idle", ""
matches = st.session_state.get("snapshot") or demo_matches()
is_demo = st.session_state.get("snapshot") is None
cren_kind, cren_msg = timing_advice(matches)

c1, c2 = st.columns([2, 1])
with c1:
    if st.button("🔄 Rafraichir les cotes", use_container_width=True, type="primary"):
        with st.spinner("Cotes BetClic en direct..."):
            live, err = fetch_live_odds()
        if live:
            save_snapshot(live)
            st.success("Cotes mises a jour.")
            st.rerun()
        else:
            st.warning(err)
with c2:
    rem = st.session_state.get("api_remaining")
    st.metric("Crédits", rem if rem is not None else "—")

if is_demo:
    st.info("Mode démo (aucune cote live chargée). Appuie sur Rafraichir une fois "
            "l'API branchée, ou saisis tes cotes en mode manuel.", icon="🧪")
if not st.session_state.get("sheets_ok"):
    st.caption("⚠️ Google Sheets non connecté : l'historique ne sera pas sauvegardé "
               "(voir README).")

# bandeau coach
icon = {"now": "🟢", "wait": "⏳", "idle": "💤"}[cren_kind]
st.caption(f"{icon} {cren_msg}")

# ---- Navigation persistante ----
nav = st.radio("nav", ["📅 Aujourd'hui", "⭐ Sélection", "💼 Portefeuille", "⚙️ Réglages"],
               horizontal=True, label_visibility="collapsed", key="nav")

bank = bankroll(S, bets_df)


def render_tier(match, tier, cand, bank):
    cls = {"sur": "tier-sur", "equ": "tier-equ", "aud": "tier-aud"}[tier]
    bcl = {"sur": "b-sur", "equ": "b-equ", "aud": "b-aud"}[tier]
    name = {"sur": "Sûr", "equ": "Équilibré", "aud": "Audacieux"}[tier]
    mins = {"sur": "≥ 1.80", "equ": "≥ 2.50", "aud": "≥ 3.00"}[tier]
    if cand is None:
        st.markdown(f"<div class='card {cls}'><span class='badge {bcl}'>{name} · {mins}</span>"
                    f"<div class='muted' style='margin-top:8px'>Aucun pari à value positive "
                    f"à ce palier sur ce match.</div></div>", unsafe_allow_html=True)
        return
    stake = stake_for(cand["edge"], cand["cote"], cand["p"], tier, S, bank)
    verdict = "OUI" if cand["edge"] >= EDGE_MIN else "PRUDENCE"
    vcl = "b-go" if cand["edge"] >= EDGE_MIN else "b-no"
    st.markdown(
        f"<div class='card {cls}'>"
        f"<div style='display:flex;justify-content:space-between'>"
        f"<span class='badge {bcl}'>{name} · {mins}</span>"
        f"<span class='badge {vcl}'>{verdict}</span></div>"
        f"<div style='display:flex;justify-content:space-between;align-items:center;margin-top:10px'>"
        f"<div><div class='pick'>{cand['label']}</div>"
        f"<div class='muted'>Confiance {cand['conf']}/100 · risque {risk_level(cand['p']).lower()} "
        f"· value {cand['edge']*100:+.1f}%</div></div>"
        f"<div class='cote'>{cand['cote']:.2f}</div></div>"
        f"<div class='muted' style='margin-top:8px'>Mise conseillée "
        f"<b style='color:#fff'>{stake:.2f} €</b> (modèle vs marché : "
        f"{cand['p']*100:.0f}% vs {cand['implied']*100:.0f}%)</div>"
        f"</div>", unsafe_allow_html=True)
    if st.button(f"＋ Je suis ce pari ({stake:.2f} €)", key=f"follow_{match_key(match)}_{tier}"):
        add_bet({"date_pari": dt.date.today().isoformat(),
                 "match": f"{match['home']} - {match['away']}",
                 "marche": cand["label"], "selection": cand["label"],
                 "cote": cand["cote"], "mise": stake, "statut": "En attente",
                 "gain": 0, "freebet": "non", "note": f"tier={tier}"})
        st.success("Ajouté à ton suivi (En attente). Va le jouer sur BetClic.")


# =====================================================================
#  PAGE : AUJOURD'HUI
# =====================================================================
if nav.startswith("📅"):
    st.markdown(f"<div class='card'><span class='muted'>Portefeuille</span><br>"
                f"<span class='big'>{bank:.2f} €</span> "
                f"<span class='{'pos' if bank>=S['base_capital'] else 'neg'}'>"
                f"{'▲' if bank>=S['base_capital'] else '▼'} "
                f"{bank-S['base_capital']:+.2f} € vs base</span></div>",
                unsafe_allow_html=True)
    st.markdown("#### Matchs du jour")
    if not matches:
        st.info("Aucun match dans la photo actuelle. Rafraichis quand un match approche.")
    for m in matches:
        ko = parse_dt(m.get("commence"))
        hhmm = ko.strftime("%a %d/%m · %H:%M") if ko else ""
        with st.expander(f"⚽ {m['home']} — {m['away']}   ·   {hhmm}", expanded=False):
            cands, P, lh, la = candidates(m, S)
            categories = pick_by_categories(cands)
            for cat_key, cat_data in categories.items():
                st.markdown(f"##### {cat_data['name']}")
                if not cat_data["picks"]:
                    st.caption("Aucune cote disponible dans cette catégorie.")
                else:
                    for i, cand in enumerate(cat_data["picks"], start=1):
                        render_candidate(m, cat_data["name"], cand, bank, i)

            # --- mode manuel : saisir des cotes BetClic non fournies par l'API ---
            with st.popover("✏️ Saisir des cotes BetClic (manuel)"):
                st.caption("Renseigne les cotes vues dans BetClic pour évaluer plus de marchés.")
                mk_choices = {
                    "dc_1x": labels(m)["dc_1x"], "dc_x2": labels(m)["dc_x2"],
                    "btts": labels(m)["btts"], "over15": labels(m)["over15"],
                    "home_o05": labels(m)["home_o05"], "away_o05": labels(m)["away_o05"],
                }
                store = st.session_state.setdefault("manual_odds", {}).setdefault(match_key(m), {})
                for mk, lbl in mk_choices.items():
                    store[mk] = st.number_input(f"{lbl} — proba modèle {P.get(mk,0)*100:.0f}%",
                                                min_value=0.0, step=0.05,
                                                value=float(store.get(mk, 0.0)),
                                                key=f"man_{match_key(m)}_{mk}")
                if st.button("Évaluer", key=f"eval_{match_key(m)}"):
                    st.rerun()

            # --- analyse complete ---
            with st.expander("🔬 Analyse complète"):
                st.write(f"**Buts attendus (modèle)** : {m['home']} {lh:.2f} — {la:.2f} {m['away']}")
                st.write(f"ELO : {m['home']} {elo(m['home'])} · {m['away']} {elo(m['away'])} "
                         f"(écart {elo(m['home'])-elo(m['away']):+d})")
                dfp = pd.DataFrame({
                    "Marché": [labels(m)[k] for k in
                               ["home", "draw", "away", "over25", "under25", "btts", "over15"]],
                    "Proba modèle": [f"{P[k]*100:.0f}%" for k in
                                     ["home", "draw", "away", "over25", "under25", "btts", "over15"]],
                })
                st.dataframe(dfp, hide_index=True, use_container_width=True)
                st.caption("Modèle V2 · Poisson"
                           + (" + Monte Carlo" if S.get("use_monte_carlo") else "")
                           + ". Estimation, pas une certitude.")

# =====================================================================
#  PAGE : SELECTION
# =====================================================================
elif nav.startswith("⭐"):
    st.markdown("#### Le meilleur du jour, trié par value")
    allp = []
    for m in matches:
        cands, _, _, _ = candidates(m, S)
        categories = pick_by_categories(cands)
        for cat_key, cat_data in categories.items():
            for c in cat_data["picks"]:
                allp.append((m, cat_data["name"], c))
    allp.sort(key=lambda x: x[2]["edge"], reverse=True)
    if not allp:
        st.markdown("<div class='card' style='text-align:center'>"
                    "<div style='font-size:30px'>⛔</div>"
                    "<h4>Aucun pari recommandé</h4>"
                    "<div class='muted'>Rien ne vaut le coup dans la photo actuelle. "
                    "Ne pas jouer est aussi une décision gagnante.</div></div>",
                    unsafe_allow_html=True)
    for m, category_name, c in allp[:8]:
        render_candidate(m, category_name, c, bank, 1)
    st.caption("« À éviter » signifie que la cote ne paie pas le risque — pas que l'équipe va perdre.")

# =====================================================================
#  PAGE : PORTEFEUILLE
# =====================================================================
elif nav.startswith("💼"):
    base = S["base_capital"]
    profit = bank - base
    settled = bets_df[bets_df["statut"].astype(str).str.lower().isin(["gagne", "gagné", "perdu", "annule", "annulé"])]
    n = len(settled)
    wins = settled["statut"].astype(str).str.lower().str.startswith("gagn").sum()
    staked = settled[settled["freebet"].astype(str).str.lower() != "oui"]["mise"].sum()
    roi = (net_pnl(settled) / staked * 100) if staked else 0.0

    st.markdown(
        f"<div class='card' style='border-left:4px solid var(--red)'>"
        f"<span class='muted'>Portefeuille total</span><br>"
        f"<span class='big'>{bank:.2f} €</span> "
        f"<span class='{'pos' if profit>=0 else 'neg'}'>{profit:+.2f} €</span><br>"
        f"<span class='muted'>Base protégée {base:.0f} € · "
        f"Gains réinvestis {max(0,profit):+.2f} €</span></div>",
        unsafe_allow_html=True)

    cc = st.columns(3)
    cc[0].metric("Paris suivis", int(n))
    cc[1].metric("Réussite", f"{(wins/n*100):.0f}%" if n else "—")
    cc[2].metric("ROI", f"{roi:+.0f}%")

    # moteur de mises
    st.markdown("##### Mises du moment (sur ta bankroll)")
    demo_edge, demo_cote = 0.06, 1.90
    p_demo = (demo_edge + 1) / demo_cote
    for t, lbl, col in [("sur", "Sûr", "var(--green)"), ("equ", "Équilibré", "var(--yellow)"),
                        ("aud", "Audacieux", "var(--red)")]:
        s = stake_for(demo_edge, demo_cote, p_demo, t, S, bank)
        st.markdown(f"<div class='card' style='display:flex;justify-content:space-between'>"
                    f"<span><span style='color:{col}'>●</span> Pari {lbl.lower()}</span>"
                    f"<b>{s:.2f} €</b></div>", unsafe_allow_html=True)
    st.caption("Calcul : Kelly ¼ plafonné, plafond "
               f"{S['stake_cap']:.0f} € et {S['max_pct_bankroll']*100:.0f}% de la bankroll. "
               "Si le portefeuille passe sous la base, les mises se réduisent automatiquement.")

    # enregistrer un resultat
    st.markdown("##### Enregistrer un résultat")
    pending = bets_df[bets_df["statut"].astype(str).str.lower().isin(["en attente", "en_attente"])]
    if len(pending):
        opt = {f"#{int(r.id)} · {r.match} · {r.selection} @ {float(r.cote):.2f} ({float(r.mise):.2f} €)": int(r.id)
               for r in pending.itertuples()}
        sel = st.selectbox("Pari à régler", list(opt.keys()))
        cres = st.columns(2)
        if cres[0].button("✅ Gagné", use_container_width=True):
            r = bets_df[pd.to_numeric(bets_df["id"], errors="coerce") == opt[sel]].iloc[0]
            gain = float(r["mise"]) * float(r["cote"])
            update_bet(opt[sel], "Gagne", round(gain, 2))
            st.rerun()
        if cres[1].button("❌ Perdu", use_container_width=True):
            update_bet(opt[sel], "Perdu", 0.0)
            st.rerun()
    else:
        st.caption("Aucun pari en attente. Suis un pari depuis l'onglet Aujourd'hui.")

    # historique
    st.markdown("##### Historique")
    show = bets_df.copy()
    show = show[["date_pari", "match", "selection", "cote", "mise", "statut", "gain"]]
    st.dataframe(show.iloc[::-1], hide_index=True, use_container_width=True, height=320)

    st.caption("Jouez responsable. Aucun gain garanti, risque de perte réel. "
               "18+ · Joueurs Info Service 09 74 75 13 13.")

# =====================================================================
#  PAGE : REGLAGES
# =====================================================================
else:
    st.markdown("#### Réglages du portefeuille")
    nb = st.number_input("Capital de base (protégé) €", min_value=10.0, step=10.0,
                         value=float(S["base_capital"]))
    pct = st.slider("Mise de référence (% de la base)", 1, 10, int(S["stake_pct"] * 100))
    cap = st.number_input("Plafond d'une mise €", min_value=1.0, step=1.0, value=float(S["stake_cap"]))
    mpb = st.slider("Plafond mise (% bankroll)", 2, 15, int(S["max_pct_bankroll"] * 100))
    profil = st.radio("Profil", ["Prudent", "Modéré"],
                      index=0 if S["profil"] == "Prudent" else 1, horizontal=True)
    mc = st.checkbox("Modèle V2 : utiliser Monte Carlo (plus lent)", value=S["use_monte_carlo"])
    sims = st.select_slider("Simulations Monte Carlo", [2000, 5000, 10000, 20000, 50000],
                            value=int(S["mc_sims"]))
    if st.button("💾 Enregistrer les réglages", type="primary"):
        save_setting("base_capital", nb)
        save_setting("stake_pct", pct / 100)
        save_setting("stake_cap", cap)
        save_setting("max_pct_bankroll", mpb / 100)
        save_setting("profil", profil)
        save_setting("use_monte_carlo", mc)
        save_setting("mc_sims", sims)
        st.success("Réglages enregistrés.")
        st.rerun()

    st.markdown("---")
    st.markdown("##### Diagnostic")
    st.write("Google Sheets :", "✅ connecté" if st.session_state.get("sheets_ok") else "❌ non connecté")
    if st.session_state.get("sheets_error"):
        st.caption(f"Détail : {st.session_state['sheets_error'][:200]}")
    st.write("Clé API présente :", "✅" if (hasattr(st, "secrets") and st.secrets.get("ODDS_API_KEY")) else "❌")

    with st.expander("🔎 Lister les compétitions de l'API (trouver la bonne clé CDM)"):
        if st.button("Lister"):
            key = st.secrets.get("ODDS_API_KEY") if hasattr(st, "secrets") else None
            if not key:
                st.warning("Pas de clé API.")
            else:
                try:
                    rr = requests.get(f"{ODDS_API_BASE}/sports",
                                      params={"apiKey": key, "all": "true"}, timeout=15)
                    sp = [s for s in rr.json() if "world_cup" in s["key"].lower()
                          or "fifa" in s["title"].lower()]
                    st.json(sp if sp else rr.json()[:30])
                except Exception as e:
                    st.error(str(e))

    st.caption("Outil d'aide à la décision. Il ne garantit rien et ne remplace pas ton jugement.")
