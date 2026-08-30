"""
Application Web d'Analyse Financière - Version Pro MAX FINALE
Favoris + Actualités + Format M/Mds + Comparaison + PDF 
+ Screener + Score Qualité (Radar) + Historique Ratios (double axe) + Alertes + Earnings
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
from openpyxl.chart import LineChart, Reference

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

st.set_page_config(page_title="Finance Pro - Analyse", page_icon="📊", layout="wide", initial_sidebar_state="expanded")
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
        except Exception: pass
    return []

def sauvegarder_json(fichier, data):
    try:
        with open(fichier, "w", encoding="utf-8") as f:
            json.dump(data, f, ensure_ascii=False, indent=2)
    except Exception: pass

if "favoris" not in st.session_state:
    favs = charger_json(FAV_FILE)
    st.session_state.favoris = favs.get("favorites", favs) if isinstance(favs, dict) else favs
if "alertes" not in st.session_state:
    st.session_state.alertes = charger_json(ALERTS_FILE)
if "ticker_from_fav" not in st.session_state:
    st.session_state.ticker_from_fav = None

def est_favori(ticker, favoris): 
    return any(f.get("ticker") == ticker for f in favoris)

def retirer_favori(ticker, favoris):
    favs = [f for f in favoris if f.get("ticker") != ticker]
    sauvegarder_json(FAV_FILE, {"favorites": favs, "updated": datetime.now().isoformat()})
    return favs

def ajouter_favori(ticker, name, favoris):
    if not est_favori(ticker, favoris):
        favoris.append({"ticker": ticker, "name": name or ticker, "added": datetime.now().strftime("%Y-%m-%d")})
        sauvegarder_json(FAV_FILE, {"favorites": favoris, "updated": datetime.now().isoformat()})
    return favoris

def check_alertes():
    for al in st.session_state.alertes:
        try:
            prix = yf.Ticker(al['ticker']).info.get('currentPrice', 0)
            if al['type'] == 'superieur' and prix >= al['prix']:
                st.toast(f"🚨 ALERTE : {al['ticker']} a dépassé {al['prix']} $ (Actuel: {prix}$)", icon="📈")
            elif al['type'] == 'inferieur' and prix <= al['prix'] and prix > 0:
                st.toast(f"🚨 ALERTE : {al['ticker']} a chuté sous {al['prix']} $ (Actuel: {prix}$)", icon="📉")
        except Exception: pass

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

def formater_cellule_comptable(val, devise="$", unite="M"):
    if pd.isna(val) or val is None or (isinstance(val, (int, float)) and np.isnan(val)):
        return " - "
    if not isinstance(val, (int, float, np.number)):
        return str(val)
    if abs(val) < 0.001 and val != 0:
        return " - "

    if unite in ("Mds", "Milliards (Mds)"):
        v = val / 1e9
        suffix = f" Mds {devise}"
        txt = f"{abs(v):,.2f}".replace(",", " ")
    elif unite in ("M", "Millions (M)"):
        v = val / 1e6
        suffix = f" M {devise}"
        txt = f"{abs(v):,.1f}".replace(",", " ")
    else:
        txt = f"{abs(val):,.0f}".replace(",", " ")
        suffix = f" {devise}"

    return f"({txt}{suffix})" if val < 0 else f"{txt}{suffix}"

def detecter_unite(df):
    if df is None or df.empty:
        return "M"
    try:
        vals = pd.to_numeric(df.stack(), errors="coerce").dropna().abs()
        vals = vals[vals > 0]
        if vals.empty: return "M"
        return "Mds" if vals.median() >= 5e8 else "M"
    except Exception: return "M"

def formater_dataframe_comptable(df, devise="$", is_trim=False, unite="auto"):
    if df is None or df.empty:
        return df, "M"
    if unite == "auto":
        unite = detecter_unite(df)
    df_formate = df.copy()
    df_formate.columns = [formater_label_date(c, is_trim) for c in df_formate.columns]
    for col in df_formate.columns:
        df_formate[col] = df_formate[col].apply(lambda x: formater_cellule_comptable(x, devise, unite))
    return df_formate, unite

def formater_valeur_kpi(val, devise="$", type_val="devise"):
    if pd.isna(val) or val is None: return "N/A"
    try: val = float(val)
    except Exception: return "N/A"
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

def safe_get(info, key, default=None):
    val = info.get(key, default) if isinstance(info, dict) else default
    if val is None: return default
    try:
        if isinstance(val, (int, float)) and (np.isnan(val) or np.isinf(val)): return default
    except Exception: pass
    return val

def calculer_score_qualite(info):
    """Calcule un score sur 10 basé sur Rentabilité, Valorisation, Solidité, Croissance"""
    s_roe = min(10, max(0, info.get('returnOnEquity', 0) * 40)) if info.get('returnOnEquity') else 5 
    
    pe = info.get('trailingPE', 0)
    if pe > 0 and pe < 15: s_pe = 10
    elif pe >= 15 and pe < 30: s_pe = 10 - ((pe-15)/1.5)
    else: s_pe = 2
    
    cr = info.get('currentRatio', 0)
    s_cr = min(10, cr * 5) if cr else 5 
    
    marge = info.get('profitMargins', 0)
    s_mg = min(10, max(0, marge * 50)) if marge else 5 
    
    return (s_roe + s_pe + s_cr + s_mg) / 4, [s_roe, s_pe, s_cr, s_mg]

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

def normaliser_articles(news_raw, max_articles=15):
    if not news_raw: return []
    articles = []
    for item in news_raw:
        if not isinstance(item, dict): continue
        content = item.get("content") if isinstance(item.get("content"), dict) else item
        titre = content.get("title") or content.get("headline") or item.get("title") or ""
        if not titre: continue

        publisher = None
        provider = content.get("provider")
        if isinstance(provider, dict): publisher = provider.get("displayName")
        publisher = publisher or content.get("publisher") or item.get("publisher") or "Yahoo Finance"

        link = None
        for key in ("clickThroughUrl", "canonicalUrl"):
            val = content.get(key)
            if isinstance(val, dict) and val.get("url"):
                link = val["url"]
                break
        link = link or content.get("link") or item.get("link") or content.get("url") or ""

        ts = content.get("pubDate") or content.get("displayTime") or item.get("providerPublishTime") or content.get("providerPublishTime")
        date_str = ""
        try:
            if isinstance(ts, (int, float)): date_str = datetime.utcfromtimestamp(ts).strftime("%d/%m/%Y %H:%M")
            elif isinstance(ts, str) and ts: date_str = pd.to_datetime(ts).strftime("%d/%m/%Y %H:%M")
        except Exception: date_str = str(ts) if ts else ""

        summary = content.get("summary") or content.get("description") or item.get("summary") or ""
        if isinstance(summary, str) and len(summary) > 280: summary = summary[:277] + "..."

        thumb = None
        t = content.get("thumbnail") or item.get("thumbnail")
        if isinstance(t, dict):
            resolutions = t.get("resolutions") or t.get("images") or []
            if resolutions and isinstance(resolutions, list):
                thumb = resolutions[-1].get("url") or resolutions[0].get("url")
            else:
                thumb = t.get("originalUrl") or t.get("url")
        elif isinstance(t, str): thumb = t

        articles.append({"titre": titre, "publisher": publisher, "link": link, "date": date_str, "summary": summary, "thumb": thumb})
        if len(articles) >= max_articles: break
    return articles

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
        except Exception: return pd.DataFrame()
    return (info, hist, safe(lambda: ent.financials), safe(lambda: ent.balance_sheet), safe(lambda: ent.cashflow),
            safe(lambda: ent.quarterly_financials), safe(lambda: ent.quarterly_balance_sheet), safe(lambda: ent.quarterly_cashflow))

@st.cache_data(ttl=1800, show_spinner=False)
def charger_donnees_supp(ticker):
    ent = yf.Ticker(ticker)
    return {
        "dividends": ent.dividends,
        "calendar": ent.calendar,
        "news": ent.news,
        "recommendations": ent.recommendations,
        "institutional_holders": ent.institutional_holders
    }

@st.cache_data(ttl=3600, show_spinner=False)
def charger_historique_compare(tickers, zoom):
    period_map = {"1M": "1mo", "6M": "6mo", "1A": "1y", "5A": "5y", "MAX (IPO)": "max"}
    data = {}
    for t in tickers:
        try:
            h = yf.Ticker(t).history(period=period_map.get(zoom, "1y"))
            if not h.empty: data[t] = h['Close']
        except Exception: continue
    return data

# =========================================================================
# EXPORTS (EXCEL & PDF)
# =========================================================================
def generer_excel_bytes(ticker, info, fin_a, bs_a, cf_a, fin_t, bs_t, cf_t, hist):
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine='openpyxl') as writer:
        if not fin_a.empty: fin_a.to_excel(writer, sheet_name="Résultat (Annuel)")
        if not bs_a.empty: bs_a.to_excel(writer, sheet_name="Bilan (Annuel)")
        if not cf_a.empty: cf_a.to_excel(writer, sheet_name="Trésorerie (Annuel)")
        if not fin_t.empty: fin_t.to_excel(writer, sheet_name="Résultat (Trim)")
        if not bs_t.empty: bs_t.to_excel(writer, sheet_name="Bilan (Trim)")
        if not cf_t.empty: cf_t.to_excel(writer, sheet_name="Trésorerie (Trim)")
        if not hist.empty:
            h = hist.copy()
            h.index = h.index.strftime('%Y-%m-%d')
            h.to_excel(writer, sheet_name="Historique Cours")
        pd.DataFrame(list(info.items()), columns=['Indicateur', 'Valeur']).to_excel(writer, sheet_name="Informations Clés", index=False)

    output.seek(0)
    wb = openpyxl.load_workbook(output)

    header_fill = PatternFill(start_color="1F4E79", end_color="1F4E79", fill_type="solid")
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    index_fill = PatternFill(start_color="F2F2F2", end_color="F2F2F2", fill_type="solid")
    index_font = Font(name="Calibri", size=10, bold=True, color="000000")
    data_font = Font(name="Calibri", size=10, color="000000")
    thin_border = Border(left=Side(style='thin', color='D9D9D9'), right=Side(style='thin', color='D9D9D9'), top=Side(style='thin', color='D9D9D9'), bottom=Side(style='thin', color='D9D9D9'))
    FORMAT_COMPTABILITE = '_-* #,##0_-;[Red](* #,##0_);_-* "-"_-;_-@_-'

    for sheet in wb.sheetnames:
        ws = wb[sheet]
        for row in ws.iter_rows():
            for cell in row:
                cell.border = thin_border
                if cell.row == 1:
                    cell.fill = header_fill; cell.font = header_font
                    cell.alignment = Alignment(horizontal="center", vertical="center")
                elif cell.column == 1:
                    cell.fill = index_fill; cell.font = index_font
                else:
                    cell.font = data_font
                    if isinstance(cell.value, (int, float)):
                        cell.number_format = FORMAT_COMPTABILITE
        for col in ws.columns:
            max_len = max(len(str(cell.value or '')) for cell in col)
            ws.column_dimensions[get_column_letter(col[0].column)].width = max(max_len + 3, 14)

    if "Historique Cours" in wb.sheetnames:
        ws = wb["Historique Cours"]
        nb_rows = ws.max_row
        if nb_rows > 2:
            chart = LineChart()
            chart.title = f"Évolution du cours - {ticker}"
            chart.style = 12
            chart.y_axis.title = "Prix"; chart.x_axis.title = "Date"
            data_ref = Reference(ws, min_col=5, min_row=1, max_row=nb_rows)
            cats_ref = Reference(ws, min_col=1, min_row=2, max_row=nb_rows)
            chart.add_data(data_ref, titles_from_data=True)
            chart.set_categories(cats_ref)
            chart.height = 10; chart.width = 20
            ws.add_chart(chart, "H2")

    final_output = io.BytesIO()
    wb.save(final_output)
    final_output.seek(0)
    return final_output

def generer_pdf_bytes(ticker, info, hist, fig_cours=None):
    buffer = io.BytesIO()
    doc = SimpleDocTemplate(buffer, pagesize=A4, topMargin=1.5*cm, bottomMargin=1.5*cm)
    styles = getSampleStyleSheet()
    story = []

    title_style = ParagraphStyle('T', parent=styles['Title'], fontSize=20, textColor=colors.HexColor("#1F4E79"))
    h2_style = ParagraphStyle('H2', parent=styles['Heading2'], fontSize=13, textColor=colors.HexColor("#1F4E79"))

    nom = safe_get(info, 'longName', ticker)
    devise = safe_get(info, 'currency', '$')

    story.append(Paragraph(f"Rapport Financier — {nom} ({ticker})", title_style))
    story.append(Paragraph(f"Date : {datetime.now().strftime('%d/%m/%Y')}", styles['Normal']))
    story.append(Spacer(1, 0.5*cm))

    story.append(Paragraph("📌 Informations Clés", h2_style))
    infos = [
        ["Secteur", str(safe_get(info, 'sector', 'N/A'))],
        ["Industrie", str(safe_get(info, 'industry', 'N/A'))],
        ["Pays", str(safe_get(info, 'country', 'N/A'))],
        ["Prix actuel", f"{safe_get(info, 'currentPrice', 'N/A')} {devise}"],
        ["Capitalisation", formater_valeur_kpi(safe_get(info, 'marketCap'), devise)],
        ["PER", f"{safe_get(info, 'trailingPE', 'N/A')}"],
        ["BPA", f"{safe_get(info, 'trailingEps', 'N/A')} {devise}"],
        ["Dividende", f"{(safe_get(info, 'dividendYield') or 0)*100:.2f}%"],
    ]
    t = Table(infos, colWidths=[6*cm, 10*cm])
    t.setStyle(TableStyle([
        ('BACKGROUND', (0, 0), (0, -1), colors.HexColor("#F2F2F2")),
        ('TEXTCOLOR', (0, 0), (0, -1), colors.HexColor("#1F4E79")),
        ('FONTNAME', (0, 0), (0, -1), 'Helvetica-Bold'),
        ('GRID', (0, 0), (-1, -1), 0.3, colors.grey),
        ('FONTSIZE', (0, 0), (-1, -1), 9),
    ]))
    story.append(t)
    story.append(Spacer(1, 0.5*cm))

    if fig_cours is not None:
        img_buf = io.BytesIO()
        fig_cours.savefig(img_buf, format='PNG', bbox_inches='tight', dpi=100, facecolor='white')
        img_buf.seek(0)
        story.append(Paragraph("📈 Évolution du cours", h2_style))
        story.append(Image(img_buf, width=16*cm, height=8*cm))

    doc.build(story)
    buffer.seek(0)
    return buffer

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
    for al in st.session_state.alertes:
        st.sidebar.caption(f"🔔 {al['ticker']} {'<' if al['type']=='inferieur' else '>'} {al['prix']}")

# --- RECHERCHE ET PARAMETRES ---
st.sidebar.markdown("---")
watchlist = {"🍎 Apple": "AAPL", "💻 Nvidia": "NVDA", "👜 LVMH": "MC.PA", "💊 Sanofi": "SAN.PA", "🚗 Tesla": "TSLA"}
choix_rapide = st.sidebar.selectbox("Sélection rapide :", ["-- Saisie manuelle --"] + list(watchlist.keys()))

if st.session_state.ticker_from_fav:
    default_ticker = st.session_state.ticker_from_fav
    st.session_state.ticker_from_fav = None
else:
    default_ticker = watchlist.get(choix_rapide, "AAPL")

ticker_input = st.sidebar.text_input("Saisir un ticker :", value=default_ticker).upper().strip()

st.sidebar.markdown("### ⚙️ Paramètres")
mode_freq = st.sidebar.radio("Fréquence :", ["📅 Annuel", "⏱️ Trimestriel"])
is_trim = (mode_freq == "⏱️ Trimestriel")
zoom_cours = st.sidebar.selectbox("Période boursière :", ["1M", "6M", "1A", "5A", "MAX (IPO)"], index=2)

unite_affiche = st.sidebar.selectbox("Unité des tableaux :", ["Auto (recommandé)", "Millions (M)", "Milliards (Mds)", "Brut"], index=0)
unite_map = {"Auto (recommandé)": "auto", "Millions (M)": "M", "Milliards (Mds)": "Mds", "Brut": "brut"}
unite_choisie = unite_map[unite_affiche]

st.sidebar.markdown("---")
st.sidebar.markdown("### 🔍 Comparaison")
mode_comparaison = st.sidebar.checkbox("Activer la comparaison")
tickers_compare = []
if mode_comparaison:
    prefill = ", ".join([f["ticker"] for f in st.session_state.favoris if f["ticker"] != ticker_input][:3]) or "MSFT, GOOGL"
    tickers_str = st.sidebar.text_input("Tickers à comparer (ex: MSFT)", prefill)
    tickers_compare = [t.strip().upper() for t in tickers_str.split(",") if t.strip()]

# =========================================================================
# APPLICATION PRINCIPALE
# =========================================================================
if ticker_input:
    with st.spinner(f"Chargement des données de {ticker_input}..."):
        info, hist, fin_a, bs_a, cf_a, fin_t, bs_t, cf_t = charger_donnees(ticker_input, zoom_cours)
        data_supp = charger_donnees_supp(ticker_input)

    if not info or 'symbol' not in info:
        st.error(f"❌ Ticker '{ticker_input}' introuvable.")
        st.stop()

    devise = info.get('currency', '$')
    nom = info.get('longName', ticker_input)

    cr = fin_t if is_trim else fin_a
    bs = bs_t if is_trim else bs_a
    cf = cf_t if is_trim else cf_a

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
        cal = data_supp.get("calendar")
        if isinstance(cal, dict) and 'Earnings Date' in cal:
            try:
                date_ear = cal['Earnings Date'][0].strftime('%d/%m/%Y')
                st.info(f"📅 Résultats : **{date_ear}**")
            except Exception: pass

    # EXPORTS
    st.sidebar.markdown("---")
    st.sidebar.markdown("### 💾 Exports")
    excel_data = generer_excel_bytes(ticker_input, info, fin_a, bs_a, cf_a, fin_t, bs_t, cf_t, hist)
    st.sidebar.download_button(
        label="📊 Excel Pro (avec graphique)",
        data=excel_data, file_name=f"Rapport_{ticker_input}_{datetime.now().strftime('%Y%m%d')}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )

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

    # ALERTES
    alertes = []
    per = info.get('trailingPE')
    div = info.get('dividendYield')
    beta = info.get('beta')
    if per and per > 40: alertes.append("⚠️ PER élevé (> 40) : action potentiellement chère")
    if per and 0 < per < 10: alertes.append("💰 PER faible (< 10) : action potentiellement sous-évaluée")
    if beta and beta > 1.5: alertes.append("🎢 Beta élevé (> 1.5) : action volatile")
    if div and div > 0.05: alertes.append(f"💵 Dividende attractif ({div*100:.2f}%)")
    if alertes:
        with st.expander("🚨 Signaux auto", expanded=False):
            for a in alertes: st.info(a)

    # ONGLETS
    tab_cours, tab_res, tab_bilan, tab_ratios, tab_div, tab_analystes, tab_news, tab_screener, tab_compare, tab_raw = st.tabs([
        "📈 Cours", "📊 Revenus", "🏦 Bilan", "💡 Ratios", "💵 Dividendes", "🎯 Analystes", "📰 Actus", "🔎 Screener", "🔍 Compare", "📋 Données"
    ])

    fig_cours_pdf = None

    # 1. COURS
    with tab_cours:
        if not hist.empty:
            fig, (ax1, ax2) = plt.subplots(2, 1, figsize=(12, 6), dpi=100, height_ratios=[3, 1], facecolor="#0E1117")
            ax1.set_facecolor("#161B22")
            ax1.plot(hist.index, hist['Close'], label="Clôture", color="#58A6FF", linewidth=1.5)
            if len(hist) > 50: ax1.plot(hist.index, hist['Close'].rolling(50).mean(), label="MM 50j", color="#D29922", linestyle="--")
            if len(hist) > 200: ax1.plot(hist.index, hist['Close'].rolling(200).mean(), label="MM 200j", color="#F85149", linestyle="--")
            ax1.set_ylabel(f"Prix ({devise})", color="white"); ax1.legend(loc="upper left"); ax1.grid(True, alpha=0.15)

            ax2.set_facecolor("#161B22")
            couleurs = ['#3FB950' if hist['Close'].iloc[i] >= hist['Open'].iloc[i] else '#F85149' for i in range(len(hist))]
            ax2.bar(hist.index, hist['Volume'], color=couleurs, alpha=0.7)
            ax2.set_ylabel("Volume", color="white"); ax2.grid(True, alpha=0.15)
            st.pyplot(fig); fig_cours_pdf = fig; plt.close(fig)
        else:
            st.info("Historique de cours non disponible.")

    if PDF_DISPONIBLE:
        try:
            pdf_data = generer_pdf_bytes(ticker_input, info, hist, fig_cours_pdf)
            st.sidebar.download_button(label="📄 PDF de Synthèse", data=pdf_data, file_name=f"Synthese_{ticker_input}.pdf", mime="application/pdf")
        except Exception: pass

    # 2. REVENUS & MARGES
    with tab_res:
        row_ca = extraire_ligne(cr, ['Total Revenue', 'Revenue'])
        if cr is not None and not cr.empty and row_ca is not None:
            fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(12, 5), dpi=100, facecolor="#0E1117")
            cols = list(reversed(cr.columns))
            labels = [formater_label_date(c, is_trim) for c in cols]

            ax1.set_facecolor("#161B22")
            ca_vals = [row_ca[c] / 1e9 if pd.notna(row_ca[c]) else 0 for c in cols]
            x = range(len(labels))
            ax1.bar([i - 0.17 for i in x], ca_vals, 0.35, label="CA (Mds)", color="#1F6FEB")

            row_rn = extraire_ligne(cr, ['Net Income', 'NetIncome'])
            if row_rn is not None:
                rn_vals = [row_rn[c] / 1e9 if pd.notna(row_rn[c]) else 0 for c in cols]
                ax1.bar([i + 0.17 for i in x], rn_vals, 0.35, label="Résultat Net (Mds)", color="#238636")
            ax1.set_xticks(list(x)); ax1.set_xticklabels(labels, color="white"); ax1.legend(); ax1.grid(True, alpha=0.15)

            ax2.set_facecolor("#161B22")
            if row_rn is not None:
                marges = [(row_rn[c]/row_ca[c])*100 if pd.notna(row_rn[c]) and row_ca[c]!=0 else 0 for c in cols]
                ax2.plot(labels, marges, 'o-', color="#D29922", linewidth=2, markersize=8)
                for i, m in enumerate(marges): ax2.annotate(f"{m:.1f}%", (labels[i], m), color="white", textcoords="offset points", xytext=(0, 10), ha='center')
                ax2.grid(True, alpha=0.15)
            st.pyplot(fig); plt.close(fig)

            st.markdown("### 📋 Valeurs du graphique")
            u_auto = detecter_unite(cr) if unite_choisie == "auto" else unite_choisie
            dt_res = {"Chiffre d'Affaires": [formater_cellule_comptable(row_ca[c], devise, u_auto) for c in cols]}
            if row_rn is not None:
                dt_res["Résultat Net"] = [formater_cellule_comptable(row_rn[c], devise, u_auto) for c in cols]
                dt_res["Marge Nette"] = [f"{((row_rn[c]/row_ca[c])*100):.2f}%" if pd.notna(row_rn[c]) and row_ca[c]!=0 else "N/A" for c in cols]
            st.dataframe(pd.DataFrame(dt_res, index=labels).T, use_container_width=True)
        else:
            st.info("Données non disponibles.")

    # 3. BILAN
    with tab_bilan:
        if bs is not None and not bs.empty:
            fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(12, 5), dpi=100, facecolor="#0E1117")
            cols = list(reversed(bs.columns))
            labels = [formater_label_date(c, is_trim) for c in cols]
            ax1.set_facecolor("#161B22")
            x = range(len(labels))
            row_act = extraire_ligne(bs, ['Total Assets'])
            row_det = extraire_ligne(bs, ['Total Liabilities Net Minority Interest', 'Total Liab'])
            if row_act is not None: ax1.bar([i - 0.17 for i in x], [row_act[c] / 1e9 if pd.notna(row_act[c]) else 0 for c in cols], 0.35, label="Actifs", color="#58A6FF")
            if row_det is not None: ax1.bar([i + 0.17 for i in x], [row_det[c] / 1e9 if pd.notna(row_det[c]) else 0 for c in cols], 0.35, label="Passifs", color="#F85149")
            ax1.set_xticks(list(x)); ax1.set_xticklabels(labels, color="white"); ax1.legend(); ax1.grid(True, alpha=0.15)

            ax2.set_facecolor("#161B22")
            row_fcf = extraire_ligne(cf, ['Free Cash Flow'])
            if row_fcf is None and cf is not None:
                row_ops = extraire_ligne(cf, ['Operating Cash Flow'])
                row_capex = extraire_ligne(cf, ['Capital Expenditure'])
                if row_ops is not None and row_capex is not None: row_fcf = row_ops + row_capex
            if row_fcf is not None:
                cf_cols = [c for c in cols if c in row_fcf.index]
                fcf_vals = [row_fcf[c] / 1e9 if pd.notna(row_fcf[c]) else 0 for c in cf_cols]
                labels_cf = [formater_label_date(c, is_trim) for c in cf_cols]
                ax2.bar(labels_cf, fcf_vals, color=['#238636' if v >= 0 else '#F85149' for v in fcf_vals], alpha=0.85, width=0.4)
                ax2.grid(True, alpha=0.15)
            st.pyplot(fig); plt.close(fig)

            st.markdown("### 📋 Valeurs du graphique")
            u_auto_b = detecter_unite(bs) if unite_choisie == "auto" else unite_choisie
            dt_bs = {}
            if row_act is not None: dt_bs["Total Actifs"] = [formater_cellule_comptable(row_act[c], devise, u_auto_b) for c in cols]
            if row_det is not None: dt_bs["Total Passifs"] = [formater_cellule_comptable(row_det[c], devise, u_auto_b) for c in cols]
            fcf_vals_table = []
            for c in cols:
                if row_fcf is not None and c in row_fcf.index and pd.notna(row_fcf[c]): fcf_vals_table.append(formater_cellule_comptable(row_fcf[c], devise, u_auto_b))
                else: fcf_vals_table.append("N/A")
            dt_bs["Free Cash Flow"] = fcf_vals_table
            st.dataframe(pd.DataFrame(dt_bs, index=labels).T, use_container_width=True)

    # 4. RATIOS & FORMULES + HISTORIQUE AVEC DOUBLE AXE
    with tab_ratios:
        st.subheader("Analyse Fondamentale & Formules")
        rev = extraire_ligne(cr, ['Total Revenue'])
        ni = extraire_ligne(cr, ['Net Income'])
        eq = extraire_ligne(bs, ['Stockholders Equity'])
        ast = extraire_ligne(bs, ['Total Assets'])
        ca_a = extraire_ligne(bs, ['Current Assets'])
        cl_l = extraire_ligne(bs, ['Current Liabilities'])
        
        v_rev = rev.iloc[0] if rev is not None and not cr.empty else None
        v_ni = ni.iloc[0] if ni is not None and not cr.empty else None
        v_eq = eq.iloc[0] if eq is not None and not bs.empty else None
        v_ast = ast.iloc[0] if ast is not None and not bs.empty else None
        v_caa = ca_a.iloc[0] if ca_a is not None and not bs.empty else None
        v_cll = cl_l.iloc[0] if cl_l is not None and not bs.empty else None
        
        ratios = [
            {"nom": "PER (Prix / Bénéfice)", "valeur": f"{info.get('trailingPE', 0):.2f}x", "formule": "Prix Action ÷ BPA", "desc": "Années de bénéfices payées par le marché."},
            {"nom": "Marge Nette", "valeur": formater_valeur_kpi((v_ni/v_rev) if v_ni and v_rev else info.get('profitMargins'), devise, "pourcent"), "formule": "(Résultat Net ÷ CA) × 100", "desc": "% du CA transformé en bénéfice net."},
            {"nom": "ROE", "valeur": formater_valeur_kpi((v_ni/v_eq) if v_ni and v_eq else info.get('returnOnEquity'), devise, "pourcent"), "formule": "(Résultat Net ÷ Capitaux Propres) × 100", "desc": "Bénéfice généré par € investi."},
            {"nom": "ROA", "valeur": formater_valeur_kpi((v_ni/v_ast) if v_ni and v_ast else info.get('returnOnAssets'), devise, "pourcent"), "formule": "(Résultat Net ÷ Actifs) × 100", "desc": "Efficacité d'utilisation des actifs."},
            {"nom": "Liquidité", "valeur": formater_valeur_kpi((v_caa/v_cll) if v_caa and v_cll else info.get('currentRatio'), devise, "ratio"), "formule": "Actifs Courants ÷ Passifs Courants", "desc": "Capacité à payer les dettes court terme."},
        ]
        
        for r in ratios:
            with st.expander(f"**{r['nom']}** : :green[{r['valeur']}]"):
                st.caption(f"🧮 *Formule : {r['formule']}*")
                st.write(r['desc'])

        # --- Historique de la rentabilité (double axe Y) ---
        if not fin_a.empty and not bs_a.empty:
            row_ni_h = extraire_ligne(fin_a, ['Net Income', 'NetIncome', 'Net Income Common Stockholders'])
            row_rev_h = extraire_ligne(fin_a, ['Total Revenue', 'Revenue', 'TotalRevenue'])
            row_eq_h = extraire_ligne(bs_a, ['Stockholders Equity', 'Total Stockholder Equity', 'Common Stock Equity', 'Total Equity'])

            if row_ni_h is not None and row_rev_h is not None and row_eq_h is not None:
                st.markdown("---")
                st.subheader("📈 Historique de la Rentabilité (4 ans)")

                cols4 = list(reversed(list(fin_a.columns[:4])))
                cols4 = [c for c in cols4 if c in row_ni_h.index and c in row_rev_h.index]
                labels4 = [formater_label_date(c) for c in cols4]

                h_marge = []
                h_roe = []
                for c in cols4:
                    if pd.notna(row_ni_h[c]) and pd.notna(row_rev_h[c]) and row_rev_h[c] != 0:
                        h_marge.append((row_ni_h[c] / row_rev_h[c]) * 100.0)
                    else:
                        h_marge.append(np.nan)

                    if c in row_eq_h.index and pd.notna(row_ni_h[c]) and pd.notna(row_eq_h[c]) and row_eq_h[c] != 0:
                        h_roe.append((row_ni_h[c] / row_eq_h[c]) * 100.0)
                    else:
                        h_roe.append(np.nan)

                fig, ax1 = plt.subplots(figsize=(10, 4), dpi=100, facecolor="#0E1117")
                ax1.set_facecolor("#161B22")

                # Courbe 1 : Marge Nette (axe gauche)
                line1 = ax1.plot(
                    labels4, h_marge, 'o-', color="#EBCB8B",
                    label="Marge Nette (%)", linewidth=2.5, markersize=8
                )
                ax1.set_ylabel("Marge Nette (%)", color="#EBCB8B")
                ax1.tick_params(axis='y', labelcolor="#EBCB8B", colors="white")
                ax1.tick_params(axis='x', colors="white")

                # Échelle Y1 avec padding
                m_valid = [v for v in h_marge if pd.notna(v) and np.isfinite(v)]
                if m_valid:
                    m_min, m_max = min(m_valid), max(m_valid)
                    m_pad = max(2.0, (m_max - m_min) * 0.25)
                    y1_min, y1_max = m_min - m_pad, m_max + m_pad
                    if y1_min == y1_max:
                        y1_min -= 5
                        y1_max += 5
                    ax1.set_ylim(y1_min, y1_max)
                    if y1_min < 0 < y1_max:
                        ax1.axhline(0, color="#F85149", linestyle="--", alpha=0.5, linewidth=1)

                # Courbe 2 : ROE (axe droit)
                ax2 = ax1.twinx()
                line2 = ax2.plot(
                    labels4, h_roe, 's-', color="#A3BE8C",
                    label="ROE (%)", linewidth=2.5, markersize=8
                )
                ax2.set_ylabel("ROE (%)", color="#A3BE8C")
                ax2.tick_params(axis='y', labelcolor="#A3BE8C")

                r_valid = [v for v in h_roe if pd.notna(v) and np.isfinite(v)]
                if r_valid:
                    r_min, r_max = min(r_valid), max(r_valid)
                    r_pad = max(2.0, (r_max - r_min) * 0.25)
                    y2_min, y2_max = r_min - r_pad, r_max + r_pad
                    if y2_min == y2_max:
                        y2_min -= 5
                        y2_max += 5
                    ax2.set_ylim(y2_min, y2_max)
                    if y2_min < 0 < y2_max:
                        ax2.axhline(0, color="#F85149", linestyle=":", alpha=0.35, linewidth=1)

                # Annotations
                for i, v in enumerate(h_marge):
                    if pd.notna(v) and np.isfinite(v):
                        ax1.annotate(
                            f"{v:.1f}%", (labels4[i], v),
                            textcoords="offset points", xytext=(0, 8),
                            ha='center', color="#EBCB8B", fontsize=8, fontweight='bold'
                        )
                for i, v in enumerate(h_roe):
                    if pd.notna(v) and np.isfinite(v):
                        ax2.annotate(
                            f"{v:.1f}%", (labels4[i], v),
                            textcoords="offset points", xytext=(0, -12),
                            ha='center', color="#A3BE8C", fontsize=8, fontweight='bold'
                        )

                # Légende combinée
                lines = line1 + line2
                labs = [l.get_label() for l in lines]
                ax1.legend(lines, labs, loc="upper left", facecolor="#161B22", edgecolor="none", labelcolor="white")

                ax1.set_title("Marge Nette vs ROE", color="white", fontweight="bold")
                ax1.grid(True, alpha=0.15)
                fig.tight_layout()
                st.pyplot(fig)
                plt.close(fig)

                # Mini tableau sous le graphique
                df_hist = pd.DataFrame({
                    "Marge Nette (%)": [f"{v:.2f}%" if pd.notna(v) else "N/A" for v in h_marge],
                    "ROE (%)": [f"{v:.2f}%" if pd.notna(v) else "N/A" for v in h_roe],
                }, index=labels4).T
                st.dataframe(df_hist, use_container_width=True)

    # 5. DIVIDENDES
    with tab_div:
        divs = data_supp.get("dividends")
        if divs is not None and not divs.empty:
            c1, c2, c3 = st.columns(3)
            c1.metric("Nb versements", len(divs))
            c2.metric("Dernier", f"{divs.iloc[-1]:.4f} {devise}")
            try:
                d_lim = pd.Timestamp.now(tz=divs.index.tz) - pd.Timedelta(days=365)
                tot12 = divs[divs.index >= d_lim].sum()
            except Exception: tot12 = divs.tail(4).sum()
            c3.metric("Total 12 derniers mois", f"{tot12:.2f} {devise}")
            
            fig, ax = plt.subplots(figsize=(12, 3), facecolor="#0E1117")
            ax.set_facecolor("#161B22")
            ax.bar(divs.index, divs.values, color="#238636", width=30)
            st.pyplot(fig); plt.close(fig)
        else: st.info("Aucun dividende versé.")

    # 6. ANALYSTES
    with tab_analystes:
        c1, c2, c3 = st.columns(3)
        c1.metric("Objectif Moyen", f"{info.get('targetMeanPrice', 'N/A')} {devise}")
        c2.metric("Objectif Haut", f"{info.get('targetHighPrice', 'N/A')} {devise}")
        rec = info.get('recommendationKey', 'N/A')
        c3.metric("Recommandation", rec.upper() if rec else "N/A")
        recos = data_supp.get("recommendations")
        if recos is not None and not recos.empty:
            st.dataframe(recos.tail(10), use_container_width=True)

    # 7. ACTUALITÉS
    with tab_news:
        articles = normaliser_articles(data_supp.get("news"), max_articles=8)
        if not articles: st.info("Aucune actualité récente.")
        for art in articles:
            with st.container():
                st.markdown(f"#### [{art['titre']}]({art['link']})")
                st.caption(f"{art['publisher']} · {art['date']}")
                st.write(art['summary'])
                st.divider()

    # 8. SCREENER
    with tab_screener:
        st.subheader("Screener sur Watchlist & Favoris")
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
                                "PER": f"{pe:.1f}", "Div.": f"{div:.1f}%", "Marge Nette": f"{marge:.1f}%"
                            })
                    except Exception: pass
                
                if resultats: st.dataframe(pd.DataFrame(resultats), use_container_width=True)
                else: st.warning("Aucune action trouvée avec ces critères.")

    # 9. COMPARAISON
    with tab_compare:
        if not mode_comparaison: st.info("Activez la comparaison dans la barre latérale.")
        else:
            t_all = [ticker_input] + [t for t in tickers_compare if t != ticker_input]
            d_comp = charger_historique_compare(t_all, zoom_cours)
            if d_comp:
                fig, ax = plt.subplots(figsize=(12, 5), facecolor="#0E1117")
                ax.set_facecolor("#161B22")
                for t, s in d_comp.items():
                    ax.plot(s.index, (s/s.iloc[0])*100, label=t, linewidth=1.8)
                ax.legend(); ax.grid(True, alpha=0.15)
                st.pyplot(fig)

    # 10. DONNÉES BRUTES
    with tab_raw:
        df_cr_fmt, u_cr = formater_dataframe_comptable(cr, devise, is_trim, unite_choisie)
        st.subheader("Compte de Résultat")
        st.caption(f"Unité : {u_cr} {devise}")
        st.dataframe(df_cr_fmt, use_container_width=True)

        df_bs_fmt, u_bs = formater_dataframe_comptable(bs, devise, is_trim, unite_choisie)
        st.subheader("Bilan")
        st.caption(f"Unité : {u_bs} {devise}")
        st.dataframe(df_bs_fmt, use_container_width=True)

        df_cf_fmt, u_cf = formater_dataframe_comptable(cf, devise, is_trim, unite_choisie)
        st.subheader("Cash Flow")
        st.caption(f"Unité : {u_cf} {devise}")
        st.dataframe(df_cf_fmt, use_container_width=True)