"""
Application Web d'Analyse Financière - Version Pro MAX
Favoris + Actualités + Format M/Mds + Comparaison + PDF 
+ Screener + Score Qualité (Radar) + Historique Ratios + Alertes + Earnings
Compatible PC, Tablette et Smartphone
"""

import streamlit as st
import yfinance as yf
import pandas as pd
import numpy as np
import matplotlib.pyplot as plt
import io
import json
import os
from datetime import datetime

import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# --- Import PDF Sécurisé ---
PDF_DISPONIBLE = False
try:
    from reportlab.lib.pagesizes import A4
    from reportlab.lib import colors
    from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
    from reportlab.lib.units import cm
    from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle, Image
    PDF_DISPONIBLE = True
except ImportError:
    PDF_DISPONIBLE = False

st.set_page_config(page_title="Finance Pro - Analyse d'Actions", page_icon="📊", layout="wide", initial_sidebar_state="expanded")
plt.style.use('dark_background')

FAV_FILE = "favorites.json"
ALERTS_FILE = "alerts.json"

# =========================================================================
# GESTION DES FAVORIS ET ALERTES
# =========================================================================
def charger_json(fichier):
    if os.path.exists(fichier):
        try:
            with open(fichier, "r", encoding="utf-8") as f:
                return json.load(f)
        except: pass
    return []

def sauvegarder_json(fichier, data):
    try:
        with open(fichier, "w", encoding="utf-8") as f:
            json.dump(data, f, ensure_ascii=False, indent=2)
    except: pass

if "favoris" not in st.session_state:
    favs = charger_json(FAV_FILE)
    st.session_state.favoris = favs.get("favorites", favs) if isinstance(favs, dict) else favs
if "alertes" not in st.session_state:
    st.session_state.alertes = charger_json(ALERTS_FILE)
if "ticker_from_fav" not in st.session_state:
    st.session_state.ticker_from_fav = None

def est_favori(ticker, favoris): return any(f.get("ticker") == ticker for f in favoris)

def check_alertes():
    for al in st.session_state.alertes:
        try:
            prix = yf.Ticker(al['ticker']).info.get('currentPrice', 0)
            if al['type'] == 'superieur' and prix >= al['prix']:
                st.toast(f"🚨 ALERTE : {al['ticker']} a dépassé {al['prix']} $ (Actuel: {prix}$)", icon="📈")
            elif al['type'] == 'inferieur' and prix <= al['prix'] and prix > 0:
                st.toast(f"🚨 ALERTE : {al['ticker']} a chuté sous {al['prix']} $ (Actuel: {prix}$)", icon="📉")
        except: pass

# =========================================================================
# FONCTIONS UTILITAIRES & FORMATAGE
# =========================================================================
def formater_label_date(col, is_trim=False):
    if hasattr(col, 'strftime'):
        if is_trim:
            t = (col.month - 1) // 3 + 1
            return f"T{t} {col.strftime('%y')}"
        return col.strftime('%Y')
    return str(col)

def formater_valeur_kpi(val, devise="$", type_val="devise"):
    if pd.isna(val) or val is None: return "N/A"
    try: val = float(val)
    except: return "N/A"
    if np.isnan(val) or np.isinf(val): return "N/A"
    abs_v = abs(val)
    signe = "-" if val < 0 else ""
    if type_val == "pourcent": return f"{signe}{abs_v*100:.2f}%"
    elif type_val == "ratio": return f"{signe}{abs_v:.2f}"
    if abs_v >= 1e12: return f"{signe}{abs_v/1e12:.2f} T {devise}"
    if abs_v >= 1e9: return f"{signe}{abs_v/1e9:.2f} Mds {devise}"
    elif abs_v >= 1e6: return f"{signe}{abs_v/1e6:.2f} M {devise}"
    return f"{signe}{abs_v:.2f} {devise}"

def extraire_ligne(df, aliases):
    if df is None or df.empty: return None
    for alias in aliases:
        if alias in df.index: return df.loc[alias]
    return None

def calculer_score_qualite(info):
    """Calcule un score sur 10 basé sur la Rentabilité, Valorisation, Solidité, Croissance"""
    score = 0
    details = []
    
    # 1. Rentabilité (ROE)
    roe = info.get('returnOnEquity', 0)
    s_roe = min(10, max(0, roe * 40)) if roe else 5 # 25% ROE = 10/10
    
    # 2. Valorisation (PER)
    pe = info.get('trailingPE', 0)
    if pe > 0 and pe < 15: s_pe = 10
    elif pe >= 15 and pe < 30: s_pe = 10 - ((pe-15)/1.5)
    else: s_pe = 2
    
    # 3. Solidité (Liquidité)
    cr = info.get('currentRatio', 0)
    s_cr = min(10, cr * 5) if cr else 5 # Ratio de 2 = 10/10
    
    # 4. Dividende/Croissance (Marge nette)
    marge = info.get('profitMargins', 0)
    s_mg = min(10, max(0, marge * 50)) if marge else 5 # 20% Marge = 10/10
    
    total = (s_roe + s_pe + s_cr + s_mg) / 4
    return total, [s_roe, s_pe, s_cr, s_mg]

def draw_radar_chart(scores):
    labels = np.array(['Rentabilité', 'Valorisation', 'Solidité', 'Marge Nette'])
    stats = np.array(scores)
    angles = np.linspace(0, 2*np.pi, len(labels), endpoint=False)
    stats = np.concatenate((stats,[stats[0]]))
    angles = np.concatenate((angles,[angles[0]]))
    
    fig, ax = plt.subplots(figsize=(3, 3), subplot_kw=dict(polar=True), facecolor='#0E1117')
    ax.set_facecolor('#161B22')
    ax.fill(angles, stats, color='#58A6FF', alpha=0.3)
    ax.plot(angles, stats, color='#58A6FF', linewidth=2)
    ax.set_ylim(0, 10)
    ax.set_yticks([2, 4, 6, 8, 10])
    ax.set_yticklabels([])
    ax.set_xticks(angles[:-1])
    ax.set_xticklabels(labels, color='white', size=8)
    ax.spines['polar'].set_color('#30363D')
    ax.grid(color='#30363D')
    return fig

# =========================================================================
# CHARGEMENT DES DONNÉES
# =========================================================================
@st.cache_data(ttl=3600, show_spinner=False)
def charger_donnees(ticker, zoom):
    ent = yf.Ticker(ticker)
    info = ent.info
    hist = ent.history(period={"1M":"1mo","6M":"6mo","1A":"1y","5A":"5y","MAX (IPO)":"max"}.get(zoom, "1y"))
    def safe(func):
        try: return func()
        except: return pd.DataFrame()
    return info, hist, safe(lambda: ent.financials), safe(lambda: ent.balance_sheet), safe(lambda: ent.cashflow)

@st.cache_data(ttl=1800, show_spinner=False)
def charger_donnees_supp(ticker):
    ent = yf.Ticker(ticker)
    return {
        "dividends": ent.dividends,
        "calendar": ent.calendar,
    }

# =========================================================================
# SIDEBAR
# =========================================================================
st.sidebar.title("📊 Finance Pro MAX")
check_alertes()

# --- FAVORIS ---
st.sidebar.markdown("### ⭐ Mes favoris")
if st.session_state.favoris:
    for fav in st.session_state.favoris:
        c1, c2 = st.sidebar.columns([4, 1])
        with c1:
            if st.button(f"📌 {fav.get('name', fav['ticker'])}", key=f"fav_{fav['ticker']}", use_container_width=True):
                st.session_state.ticker_from_fav = fav["ticker"]
                st.rerun()
        with c2:
            if st.button("🗑️", key=f"del_{fav['ticker']}"):
                st.session_state.favoris = retirer_favori(fav['ticker'], st.session_state.favoris)
                st.rerun()
else:
    st.sidebar.caption("Aucun favori enregistré.")

# --- ALERTES DE PRIX ---
st.sidebar.markdown("---")
st.sidebar.markdown("### 🚨 Alertes de Prix")
with st.sidebar.expander("Créer une alerte"):
    t_alerte = st.text_input("Ticker", value="AAPL").upper()
    type_al = st.selectbox("Condition", ["Dépasse (>) ", "Chute sous (<)"])
    prix_al = st.number_input("Prix Cible ($/€)", min_value=0.0, value=150.0)
    if st.button("Ajouter l'alerte"):
        st.session_state.alertes.append({
            "ticker": t_alerte, "prix": prix_al, "type": "superieur" if ">" in type_al else "inferieur"
        })
        sauvegarder_json(ALERTS_FILE, st.session_state.alertes)
        st.success("Alerte enregistrée !")

if st.session_state.alertes:
    for i, al in enumerate(st.session_state.alertes):
        st.sidebar.caption(f"🔔 {al['ticker']} {'<' if al['type']=='inferieur' else '>'} {al['prix']}")

# --- RECHERCHE ---
st.sidebar.markdown("---")
watchlist = {"🍎 Apple": "AAPL", "💻 Nvidia": "NVDA", "👜 LVMH": "MC.PA", "💊 Sanofi": "SAN.PA", "🚗 Tesla": "TSLA"}
choix_rapide = st.sidebar.selectbox("Sélection rapide :", ["-- Saisie manuelle --"] + list(watchlist.keys()))

if st.session_state.ticker_from_fav:
    default_ticker = st.session_state.ticker_from_fav
    st.session_state.ticker_from_fav = None
else:
    default_ticker = watchlist.get(choix_rapide, "AAPL")

ticker_input = st.sidebar.text_input("Saisir un ticker :", value=default_ticker).upper().strip()
zoom_cours = st.sidebar.selectbox("Période boursière :", ["1M", "6M", "1A", "5A", "MAX (IPO)"], index=2)

# =========================================================================
# APPLICATION PRINCIPALE
# =========================================================================
if ticker_input:
    with st.spinner(f"Chargement des données de {ticker_input}..."):
        info, hist, fin_a, bs_a, cf_a = charger_donnees(ticker_input, zoom_cours)
        data_supp = charger_donnees_supp(ticker_input)

    if not info or 'symbol' not in info:
        st.error(f"❌ Ticker '{ticker_input}' introuvable.")
        st.stop()

    devise = info.get('currency', '$')
    nom = info.get('longName', ticker_input)

    # EN-TÊTE
    c1, c2, c3 = st.columns([3, 1, 1])
    with c1:
        st.title(f"{nom} ({ticker_input})")
        st.caption(f"📍 {info.get('country', '')} | 🏭 {info.get('sector', '')}")
    with c2:
        if est_favori(ticker_input, st.session_state.favoris):
            if st.button("⭐ Retirer Favori", use_container_width=True):
                st.session_state.favoris = retirer_favori(ticker_input, st.session_state.favoris)
                st.rerun()
        else:
            if st.button("☆ Ajouter Favori", use_container_width=True, type="primary"):
                st.session_state.favoris = ajouter_favori(ticker_input, nom, st.session_state.favoris)
                st.rerun()
    with c3:
        # Date des prochains résultats
        cal = data_supp.get("calendar")
        if isinstance(cal, dict) and 'Earnings Date' in cal:
            date_ear = cal['Earnings Date'][0].strftime('%d/%m/%Y')
            st.info(f"📅 Résultats : **{date_ear}**")

    # SCORE & RADAR
    score_total, sous_scores = calculer_score_qualite(info)
    col_kpi, col_radar = st.columns([3, 1])
    
    with col_kpi:
        st.subheader("Indicateurs Clés")
        k1, k2, k3, k4 = st.columns(4)
        k1.metric("Prix Actuel", f"{info.get('currentPrice', 'N/A')} {devise}")
        k2.metric("Cap. Boursière", formater_valeur_kpi(info.get('marketCap'), devise))
        k3.metric("PER (P/E)", f"{info.get('trailingPE', 0):.2f}x" if info.get('trailingPE') else "N/A")
        k4.metric("Dividende", f"{(info.get('dividendYield') or 0)*100:.2f}%")

    with col_radar:
        st.markdown(f"<h3 style='text-align:center;'>Score Santé : {score_total:.1f}/10</h3>", unsafe_allow_html=True)
        st.pyplot(draw_radar_chart(sous_scores))

    # ONGLETS
    tab_cours, tab_ratios, tab_screener, tab_raw = st.tabs([
        "📈 Cours & Historique Ratios", "💡 Ratios Détaillés", "🔎 Screener Multi-Critères", "📋 Données Brutes"
    ])

    # 1. COURS ET HISTORIQUE RATIOS
    with tab_cours:
        st.subheader("Évolution du Cours")
        fig, ax = plt.subplots(figsize=(12, 4), facecolor="#0E1117")
        ax.set_facecolor("#161B22")
        ax.plot(hist.index, hist['Close'], color="#58A6FF", linewidth=2)
        ax.set_ylabel(f"Prix ({devise})", color="white")
        ax.grid(True, alpha=0.15)
        st.pyplot(fig)

        st.subheader("Historique de la Rentabilité (4 ans)")
        if not fin_a.empty and not bs_a.empty:
            row_ni = extraire_ligne(fin_a, ['Net Income', 'NetIncome'])
            row_rev = extraire_ligne(fin_a, ['Total Revenue', 'Revenue'])
            row_eq = extraire_ligne(bs_a, ['Stockholders Equity', 'Total Equity'])

            if row_ni is not None and row_rev is not None and row_eq is not None:
                cols = list(reversed(fin_a.columns[:4]))
                labels = [formater_label_date(c) for c in cols]
                
                hist_marge = [(row_ni[c]/row_rev[c])*100 if pd.notna(row_ni[c]) and row_rev[c]!=0 else 0 for c in cols]
                hist_roe = [(row_ni[c]/row_eq[c])*100 if pd.notna(row_ni[c]) and pd.notna(row_eq[c]) and row_eq[c]!=0 else 0 for c in cols]

                fig, ax = plt.subplots(figsize=(10, 3), facecolor="#0E1117")
                ax.set_facecolor("#161B22")
                ax.plot(labels, hist_marge, 'o-', color="#EBCB8B", label="Marge Nette (%)", linewidth=2)
                ax.plot(labels, hist_roe, 's-', color="#A3BE8C", label="ROE (%)", linewidth=2)
                ax.legend()
                ax.grid(True, alpha=0.15)
                st.pyplot(fig)

    # 2. RATIOS AVEC FORMULES
    with tab_ratios:
        st.subheader("Analyse Fondamentale")
        def get_v(df, aliases):
            r = extraire_ligne(df, aliases)
            return r.iloc[0] if r is not None and not df.empty else None

        rev = get_v(fin_a, ['Total Revenue'])
        ni = get_v(fin_a, ['Net Income'])
        eq = get_v(bs_a, ['Stockholders Equity'])
        ast = get_v(bs_a, ['Total Assets'])
        
        ratios = [
            ("PER (Prix / Bénéfice)", f"{info.get('trailingPE', 0):.2f}x", "Prix Action ÷ BPA"),
            ("Marge Nette", formater_valeur_kpi((ni/rev) if ni and rev else info.get('profitMargins'), devise, "pourcent"), "Résultat Net ÷ CA"),
            ("ROE", formater_valeur_kpi((ni/eq) if ni and eq else info.get('returnOnEquity'), devise, "pourcent"), "Résultat Net ÷ Capitaux Propres"),
            ("Debt / Equity", formater_valeur_kpi(info.get('debtToEquity'), devise, "ratio"), "Dette Totale ÷ Capitaux Propres")
        ]
        
        for nom, val, form in ratios:
            with st.expander(f"**{nom}** : :green[{val}]"):
                st.caption(f"🧮 *Formule : {form}*")

    # 3. SCREENER MULTI-CRITÈRES
    with tab_screener:
        st.subheader("Screener sur Watchlist & Favoris")
        st.write("Trouvez les meilleures actions parmi vos favoris.")
        
        c_per = st.slider("PER Maximum", 5, 100, 25)
        c_div = st.slider("Dividende Minimum (%)", 0.0, 10.0, 1.0)
        c_marge = st.slider("Marge Nette Minimum (%)", 0, 50, 10)
        
        if st.button("🚀 Lancer le Screener", type="primary"):
            with st.spinner("Analyse des actions..."):
                tickers_to_scan = list(set(list(watchlist.values()) + [f["ticker"] for f in st.session_state.favoris]))
                resultats = []
                for t in tickers_to_scan:
                    try:
                        i = yf.Ticker(t).info
                        pe = i.get('trailingPE', 999) or 999
                        div = (i.get('dividendYield') or 0) * 100
                        marge = (i.get('profitMargins') or 0) * 100
                        
                        if pe <= c_per and div >= c_div and marge >= c_marge:
                            resultats.append({
                                "Ticker": t, "Nom": i.get('shortName', t),
                                "Prix": f"{i.get('currentPrice')} {i.get('currency', '$')}",
                                "PER": f"{pe:.1f}", "Dividende": f"{div:.1f}%", "Marge Nette": f"{marge:.1f}%"
                            })
                    except: pass
                
                if resultats:
                    st.success(f"{len(resultats)} action(s) trouvée(s) !")
                    st.dataframe(pd.DataFrame(resultats), use_container_width=True)
                else:
                    st.warning("Aucune action ne correspond à ces critères très stricts.")

    # 4. DONNEES BRUTES
    with tab_raw:
        st.subheader("Compte de Résultat (M / Mds Auto)")
        df_cr_fmt, unite_cr = formater_dataframe_comptable(fin_a, devise, False, "auto")
        st.dataframe(df_cr_fmt, use_container_width=True)