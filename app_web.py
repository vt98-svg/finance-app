"""
Application Web d'Analyse Financière - Version Pro Enrichie
Favoris + Actualités + Format M/Mds + Comparaison + PDF + Dividendes + Analystes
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

# --- Configuration de la page ---
st.set_page_config(
    page_title="Finance Pro - Analyse d'Actions",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded"
)

plt.style.use('dark_background')

# Fichier de persistance des favoris
FAV_FILE = "favorites.json"


# =========================================================================
# FAVORIS (persistance locale)
# =========================================================================
def charger_favoris():
    """Charge les favoris depuis le fichier JSON."""
    if os.path.exists(FAV_FILE):
        try:
            with open(FAV_FILE, "r", encoding="utf-8") as f:
                data = json.load(f)
            if isinstance(data, list):
                # Ancien format: simple liste de tickers
                return [{"ticker": t, "name": t} for t in data]
            if isinstance(data, dict) and "favorites" in data:
                return data["favorites"]
        except Exception:
            pass
    return []


def sauvegarder_favoris(favoris):
    """Sauvegarde les favoris dans le fichier JSON."""
    try:
        with open(FAV_FILE, "w", encoding="utf-8") as f:
            json.dump({"favorites": favoris, "updated": datetime.now().isoformat()}, f, ensure_ascii=False, indent=2)
    except Exception as e:
        st.sidebar.warning(f"Impossible de sauvegarder les favoris : {e}")


def est_favori(ticker, favoris):
    return any(f.get("ticker") == ticker for f in favoris)


def ajouter_favori(ticker, name, favoris):
    if not est_favori(ticker, favoris):
        favoris.append({"ticker": ticker, "name": name or ticker, "added": datetime.now().strftime("%Y-%m-%d")})
        sauvegarder_favoris(favoris)
    return favoris


def retirer_favori(ticker, favoris):
    favoris = [f for f in favoris if f.get("ticker") != ticker]
    sauvegarder_favoris(favoris)
    return favoris


# Init session state favoris
if "favoris" not in st.session_state:
    st.session_state.favoris = charger_favoris()

if "ticker_from_fav" not in st.session_state:
    st.session_state.ticker_from_fav = None


# =========================================================================
# FONCTIONS UTILITAIRES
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

    if unite == "Mds":
        v = val / 1e9
        suffix = f" Mds {devise}"
        txt = f"{abs(v):,.2f}".replace(",", " ")
    elif unite == "M":
        v = val / 1e6
        suffix = f" M {devise}"
        txt = f"{abs(v):,.1f}".replace(",", " ")
    else:
        txt = f"{abs(val):,.0f}".replace(",", " ")
        suffix = f" {devise}"

    if val < 0:
        return f"({txt}{suffix})"
    return f"{txt}{suffix}"


def detecter_unite(df):
    if df is None or df.empty:
        return "M"
    try:
        vals = pd.to_numeric(df.stack(), errors="coerce").dropna().abs()
        vals = vals[vals > 0]
        if vals.empty:
            return "M"
        mediane = vals.median()
        if mediane >= 5e8:
            return "Mds"
        return "M"
    except Exception:
        return "M"


def formater_dataframe_comptable(df, devise="$", is_trim=False, unite="auto"):
    if df is None or df.empty:
        return df, "M"

    if unite == "auto":
        unite = detecter_unite(df)

    df_formate = df.copy()
    df_formate.columns = [formater_label_date(c, is_trim) for c in df_formate.columns]
    for col in df_formate.columns:
        df_formate[col] = df_formate[col].apply(
            lambda x, u=unite: formater_cellule_comptable(x, devise, unite=u)
        )
    return df_formate, unite


def formater_valeur_kpi(val, devise="$", type_val="devise"):
    if pd.isna(val) or val is None:
        return "N/A"
    try:
        val = float(val)
    except (TypeError, ValueError):
        return "N/A"
    if np.isnan(val) or np.isinf(val):
        return "N/A"
    abs_v = abs(val)
    signe = "-" if val < 0 else ""
    if type_val == "pourcent":
        return f"{signe}{abs_v*100:.2f}%"
    elif type_val == "ratio":
        return f"{signe}{abs_v:.2f}"
    if abs_v >= 1e12:
        return f"{signe}{abs_v/1e12:.2f} T {devise}"
    if abs_v >= 1e9:
        return f"{signe}{abs_v/1e9:.2f} Mds {devise}"
    elif abs_v >= 1e6:
        return f"{signe}{abs_v/1e6:.2f} M {devise}"
    return f"{signe}{abs_v:.2f} {devise}"


def extraire_ligne(df, aliases):
    if df is None or df.empty:
        return None
    for alias in aliases:
        if alias in df.index:
            return df.loc[alias]
    return None


def safe_get(info, key, default=None):
    val = info.get(key, default)
    if val is None:
        return default
    try:
        if isinstance(val, (int, float)) and (np.isnan(val) or np.isinf(val)):
            return default
    except (TypeError, ValueError):
        pass
    return val


def normaliser_articles(news_raw, max_articles=15):
    if not news_raw:
        return []

    articles = []
    for item in news_raw:
        if not isinstance(item, dict):
            continue

        content = item.get("content") if isinstance(item.get("content"), dict) else item

        titre = (
            content.get("title")
            or content.get("headline")
            or item.get("title")
            or ""
        )
        if not titre:
            continue

        publisher = None
        provider = content.get("provider")
        if isinstance(provider, dict):
            publisher = provider.get("displayName")
        publisher = publisher or content.get("publisher") or item.get("publisher") or "Yahoo Finance"

        link = None
        for key in ("clickThroughUrl", "canonicalUrl"):
            val = content.get(key)
            if isinstance(val, dict) and val.get("url"):
                link = val["url"]
                break
        link = link or content.get("link") or item.get("link") or content.get("url") or ""

        ts = (
            content.get("pubDate")
            or content.get("displayTime")
            or item.get("providerPublishTime")
            or content.get("providerPublishTime")
        )
        date_str = ""
        try:
            if isinstance(ts, (int, float)):
                date_str = datetime.utcfromtimestamp(ts).strftime("%d/%m/%Y %H:%M")
            elif isinstance(ts, str) and ts:
                date_str = pd.to_datetime(ts).strftime("%d/%m/%Y %H:%M")
        except Exception:
            date_str = str(ts) if ts else ""

        summary = (
            content.get("summary")
            or content.get("description")
            or item.get("summary")
            or ""
        )
        if isinstance(summary, str) and len(summary) > 280:
            summary = summary[:277] + "..."

        thumb = None
        t = content.get("thumbnail") or item.get("thumbnail")
        if isinstance(t, dict):
            resolutions = t.get("resolutions") or t.get("images") or []
            if resolutions and isinstance(resolutions, list):
                thumb = resolutions[-1].get("url") or resolutions[0].get("url")
            else:
                thumb = t.get("originalUrl") or t.get("url")
        elif isinstance(t, str):
            thumb = t

        articles.append({
            "titre": titre,
            "publisher": publisher,
            "link": link,
            "date": date_str,
            "summary": summary,
            "thumb": thumb,
        })

        if len(articles) >= max_articles:
            break

    return articles


# =========================================================================
# SIDEBAR
# =========================================================================
st.sidebar.title("📊 Finance Pro")
st.sidebar.caption("Analyse fondamentale & technique")

# ----- FAVORIS -----
st.sidebar.markdown("### ⭐ Mes favoris")
favoris = st.session_state.favoris

if favoris:
    st.sidebar.caption(f"{len(favoris)} action(s) enregistrée(s)")
    # Affichage en boutons cliquables
    fav_labels = [f"{f.get('name', f['ticker'])} ({f['ticker']})" for f in favoris]
    fav_tickers = [f["ticker"] for f in favoris]

    # Grille de boutons favoris
    cols_per_row = 1
    for i, fav in enumerate(favoris):
        c1, c2 = st.sidebar.columns([4, 1])
        with c1:
            if st.button(
                f"📌 {fav.get('name', fav['ticker'])} ({fav['ticker']})",
                key=f"fav_btn_{fav['ticker']}",
                use_container_width=True
            ):
                st.session_state.ticker_from_fav = fav["ticker"]
                st.rerun()
        with c2:
            if st.button("🗑️", key=f"del_fav_{fav['ticker']}", help="Retirer des favoris"):
                st.session_state.favoris = retirer_favori(fav["ticker"], st.session_state.favoris)
                st.rerun()
else:
    st.sidebar.caption("Aucun favori · ajoutez-en via le bouton ⭐")

if favoris and st.sidebar.button("🗑️ Vider tous les favoris", use_container_width=True):
    st.session_state.favoris = []
    sauvegarder_favoris([])
    st.rerun()

st.sidebar.markdown("---")

# ----- SÉLECTION -----
st.sidebar.markdown("### ⭐ Sélection rapide")
watchlist = {
    "🍎 Apple": "AAPL",
    "🚗 Tesla": "TSLA",
    "💻 Nvidia": "NVDA",
    "🛒 Amazon": "AMZN",
    "🔍 Google": "GOOGL",
    "📱 Microsoft": "MSFT",
    "👜 LVMH": "MC.PA",
    "💊 Sanofi": "SAN.PA",
    "🏦 BNP Paribas": "BNP.PA",
    "✈️ Airbus": "AIR.PA",
}
choix_rapide = st.sidebar.selectbox(
    "Choisir une action :",
    ["-- Saisie manuelle --"] + list(watchlist.keys())
)

# Priorité : clic favori > watchlist > saisie
if st.session_state.ticker_from_fav:
    default_ticker = st.session_state.ticker_from_fav
    st.session_state.ticker_from_fav = None  # reset après usage
elif choix_rapide != "-- Saisie manuelle --":
    default_ticker = watchlist[choix_rapide]
else:
    default_ticker = "AAPL"

ticker_input = st.sidebar.text_input(
    "Ou saisir un ticker (ex: AAPL, MC.PA)",
    value=default_ticker
).upper().strip()

st.sidebar.markdown("---")
st.sidebar.markdown("### ⚙️ Paramètres")
mode_freq = st.sidebar.radio("Fréquence :", ["📅 Annuel", "⏱️ Trimestriel"])
is_trim = (mode_freq == "⏱️ Trimestriel")
zoom_cours = st.sidebar.selectbox(
    "Période boursière :",
    ["1M", "6M", "1A", "5A", "MAX (IPO)"],
    index=2
)

unite_affiche = st.sidebar.selectbox(
    "Unité des états financiers :",
    ["Auto (recommandé)", "Millions (M)", "Milliards (Mds)", "Brut"],
    index=0
)
unite_map = {
    "Auto (recommandé)": "auto",
    "Millions (M)": "M",
    "Milliards (Mds)": "Mds",
    "Brut": "brut",
}
unite_choisie = unite_map[unite_affiche]

st.sidebar.markdown("---")
st.sidebar.markdown("### 🔍 Comparaison")
mode_comparaison = st.sidebar.checkbox("Activer la comparaison")
tickers_compare = []
if mode_comparaison:
    # Préremplir avec les favoris si disponibles
    prefill = ", ".join(
        [f["ticker"] for f in favoris if f["ticker"] != ticker_input][:3]
    ) or "MSFT, GOOGL"
    tickers_str = st.sidebar.text_input(
        "Tickers à comparer (ex: MSFT, GOOGL)",
        prefill
    )
    tickers_compare = [t.strip().upper() for t in tickers_str.split(",") if t.strip()]

    if favoris and st.sidebar.button("⭐ Comparer tous les favoris"):
        tickers_compare = [f["ticker"] for f in favoris if f["ticker"] != ticker_input]


# =========================================================================
# CHARGEMENT DES DONNÉES
# =========================================================================
@st.cache_data(ttl=3600, show_spinner=False)
def charger_donnees(ticker, zoom):
    entreprise = yf.Ticker(ticker)
    try:
        info = entreprise.info
    except Exception:
        info = {}
    period_map = {"1M": "1mo", "6M": "6mo", "1A": "1y", "5A": "5y", "MAX (IPO)": "max"}
    try:
        hist = entreprise.history(period=period_map.get(zoom, "1y"))
    except Exception:
        hist = pd.DataFrame()

    def safe_df(func):
        try:
            df = func()
            return df if df is not None else pd.DataFrame()
        except Exception:
            return pd.DataFrame()

    fin_a = safe_df(lambda: entreprise.financials)
    bs_a = safe_df(lambda: entreprise.balance_sheet)
    cf_a = safe_df(lambda: entreprise.cashflow)
    fin_t = safe_df(lambda: entreprise.quarterly_financials)
    bs_t = safe_df(lambda: entreprise.quarterly_balance_sheet)
    cf_t = safe_df(lambda: entreprise.quarterly_cashflow)

    return info, hist, fin_a, bs_a, cf_a, fin_t, bs_t, cf_t


@st.cache_data(ttl=1800, show_spinner=False)
def charger_donnees_supp(ticker):
    entreprise = yf.Ticker(ticker)
    data = {}
    for key, func in [
        ("dividends", lambda: entreprise.dividends),
        ("recommendations", lambda: entreprise.recommendations),
        ("institutional_holders", lambda: entreprise.institutional_holders),
        ("news", lambda: entreprise.news),
    ]:
        try:
            data[key] = func()
        except Exception:
            data[key] = None
    return data


@st.cache_data(ttl=3600, show_spinner=False)
def charger_historique_compare(tickers, zoom):
    period_map = {"1M": "1mo", "6M": "6mo", "1A": "1y", "5A": "5y", "MAX (IPO)": "max"}
    data = {}
    for t in tickers:
        try:
            h = yf.Ticker(t).history(period=period_map.get(zoom, "1y"))
            if not h.empty:
                data[t] = h['Close']
        except Exception:
            continue
    return data


# =========================================================================
# EXPORT EXCEL
# =========================================================================
def generer_excel_bytes(ticker, info, fin_a, bs_a, cf_a, fin_t, bs_t, cf_t, hist):
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine='openpyxl') as writer:
        if fin_a is not None and not fin_a.empty:
            fin_a.to_excel(writer, sheet_name="Résultat (Annuel)")
        if bs_a is not None and not bs_a.empty:
            bs_a.to_excel(writer, sheet_name="Bilan (Annuel)")
        if cf_a is not None and not cf_a.empty:
            cf_a.to_excel(writer, sheet_name="Trésorerie (Annuel)")
        if fin_t is not None and not fin_t.empty:
            fin_t.to_excel(writer, sheet_name="Résultat (Trim)")
        if bs_t is not None and not bs_t.empty:
            bs_t.to_excel(writer, sheet_name="Bilan (Trim)")
        if cf_t is not None and not cf_t.empty:
            cf_t.to_excel(writer, sheet_name="Trésorerie (Trim)")
        if hist is not None and not hist.empty:
            h = hist.copy()
            h.index = h.index.strftime('%Y-%m-%d')
            h.to_excel(writer, sheet_name="Historique Cours")
        infos_df = pd.DataFrame(list(info.items()), columns=['Indicateur', 'Valeur'])
        infos_df.to_excel(writer, sheet_name="Informations Clés", index=False)

    output.seek(0)
    wb = openpyxl.load_workbook(output)

    header_fill = PatternFill(start_color="1F4E79", end_color="1F4E79", fill_type="solid")
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    index_fill = PatternFill(start_color="F2F2F2", end_color="F2F2F2", fill_type="solid")
    index_font = Font(name="Calibri", size=10, bold=True, color="000000")
    data_font = Font(name="Calibri", size=10, color="000000")
    thin_border = Border(
        left=Side(style='thin', color='D9D9D9'),
        right=Side(style='thin', color='D9D9D9'),
        top=Side(style='thin', color='D9D9D9'),
        bottom=Side(style='thin', color='D9D9D9')
    )
    FORMAT_COMPTABILITE = '_-* #,##0_-;[Red](* #,##0_);_-* "-"_-;_-@_-'

    for sheet in wb.sheetnames:
        ws = wb[sheet]
        for row in ws.iter_rows():
            for cell in row:
                cell.border = thin_border
                if cell.row == 1:
                    cell.fill = header_fill
                    cell.font = header_font
                    cell.alignment = Alignment(horizontal="center", vertical="center")
                elif cell.column == 1:
                    cell.fill = index_fill
                    cell.font = index_font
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
            chart.y_axis.title = "Prix"
            chart.x_axis.title = "Date"
            data_ref = Reference(ws, min_col=5, min_row=1, max_row=nb_rows)
            cats_ref = Reference(ws, min_col=1, min_row=2, max_row=nb_rows)
            chart.add_data(data_ref, titles_from_data=True)
            chart.set_categories(cats_ref)
            chart.height = 10
            chart.width = 20
            ws.add_chart(chart, "H2")

    final_output = io.BytesIO()
    wb.save(final_output)
    final_output.seek(0)
    return final_output


# =========================================================================
# EXPORT PDF
# =========================================================================
def generer_pdf_bytes(ticker, info, hist, fig_cours=None):
    buffer = io.BytesIO()
    doc = SimpleDocTemplate(buffer, pagesize=A4, topMargin=1.5*cm, bottomMargin=1.5*cm)
    styles = getSampleStyleSheet()
    story = []

    title_style = ParagraphStyle(
        'T', parent=styles['Title'], fontSize=20, textColor=colors.HexColor("#1F4E79")
    )
    h2_style = ParagraphStyle(
        'H2', parent=styles['Heading2'], fontSize=13, textColor=colors.HexColor("#1F4E79")
    )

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
# APPLICATION PRINCIPALE
# =========================================================================
if not ticker_input:
    st.warning("Veuillez saisir un ticker dans la barre latérale.")
    st.stop()

try:
    with st.spinner(f"Chargement des données pour {ticker_input}..."):
        info, hist, fin_a, bs_a, cf_a, fin_t, bs_t, cf_t = charger_donnees(ticker_input, zoom_cours)
        data_supp = charger_donnees_supp(ticker_input)

    if not info or (safe_get(info, 'symbol') is None and safe_get(info, 'shortName') is None):
        st.error(f"❌ Ticker '{ticker_input}' introuvable ou données indisponibles.")
        st.stop()

    nom_entreprise = safe_get(info, 'longName', ticker_input)
    devise = safe_get(info, 'currency', '$')
    nom_court = safe_get(info, 'shortName', nom_entreprise)

    # ----- En-tête + bouton favori -----
    col_title, col_fav = st.columns([5, 1])
    with col_title:
        st.title(f"{nom_entreprise} ({ticker_input})")
        st.caption(
            f"📍 {safe_get(info, 'country', '')} | "
            f"🏭 {safe_get(info, 'sector', '')} | "
            f"⚙️ {safe_get(info, 'industry', '')}"
        )
    with col_fav:
        st.write("")  # petit espace vertical
        st.write("")
        deja_fav = est_favori(ticker_input, st.session_state.favoris)
        if deja_fav:
            if st.button("⭐ Retirer des favoris", use_container_width=True, type="secondary"):
                st.session_state.favoris = retirer_favori(ticker_input, st.session_state.favoris)
                st.rerun()
        else:
            if st.button("☆ Ajouter aux favoris", use_container_width=True, type="primary"):
                st.session_state.favoris = ajouter_favori(
                    ticker_input, nom_court, st.session_state.favoris
                )
                st.rerun()

    cr = fin_t if is_trim else fin_a
    bs = bs_t if is_trim else bs_a
    cf = cf_t if is_trim else cf_a

    # --- Exports ---
    st.sidebar.markdown("---")
    st.sidebar.markdown("### 💾 Exports")
    excel_data = generer_excel_bytes(
        ticker_input, info, fin_a, bs_a, cf_a, fin_t, bs_t, cf_t, hist
    )
    st.sidebar.download_button(
        label="📊 Excel Pro (avec graphique)",
        data=excel_data,
        file_name=f"Rapport_{ticker_input}_{datetime.now().strftime('%Y%m%d')}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )

    # --- KPIs ---
    col1, col2, col3, col4, col5, col6 = st.columns(6)
    prix = safe_get(info, 'currentPrice') or safe_get(info, 'regularMarketPrice', 'N/A')
    prev_close = safe_get(info, 'previousClose')
    delta_prix = None
    if prix != 'N/A' and prev_close:
        try:
            delta_prix = f"{((float(prix) - float(prev_close)) / float(prev_close) * 100):.2f}%"
        except Exception:
            pass

    col1.metric("Prix Actuel", f"{prix} {devise}", delta_prix)
    col2.metric("Cap. Boursière", formater_valeur_kpi(safe_get(info, 'marketCap'), devise))
    per = safe_get(info, 'trailingPE')
    col3.metric("PER (P/E)", f"{per:.2f}x" if per else "N/A")
    eps = safe_get(info, 'trailingEps')
    col4.metric("BPA (EPS)", f"{eps:.2f} {devise}" if eps else "N/A")
    div = safe_get(info, 'dividendYield')
    col5.metric("Dividende", f"{div*100:.2f}%" if div else "0.00%")
    beta = safe_get(info, 'beta')
    col6.metric("Beta", f"{beta:.2f}" if beta else "N/A")

    # --- Alertes ---
    alertes = []
    if per and per > 40:
        alertes.append("⚠️ PER élevé (> 40) : action potentiellement chère")
    if per and 0 < per < 10:
        alertes.append("💰 PER faible (< 10) : action potentiellement sous-évaluée")
    if beta and beta > 1.5:
        alertes.append("🎢 Beta élevé (> 1.5) : action volatile")
    if div and div > 0.05:
        alertes.append(f"💵 Dividende attractif ({div*100:.2f}%)")
    if alertes:
        with st.expander("🚨 Alertes & Signaux", expanded=False):
            for a in alertes:
                st.info(a)

    # --- Aperçu actualités ---
    with st.expander("📰 Dernières actualités (aperçu)", expanded=False):
        _news_preview = normaliser_articles(data_supp.get("news"), max_articles=3)
        if _news_preview:
            for a in _news_preview:
                if a["link"]:
                    st.markdown(f"- [{a['titre']}]({a['link']}) · _{a['publisher']}_")
                else:
                    st.markdown(f"- {a['titre']} · _{a['publisher']}_")
        else:
            st.caption("Pas d'actualité récente.")

    # --- Onglets ---
    (tab_cours, tab_res, tab_bilan, tab_ratios, tab_div,
     tab_analystes, tab_news, tab_compare, tab_raw) = st.tabs([
        "📈 Cours & Volume",
        "📊 Revenus & Marges",
        "🏦 Bilan & Trésorerie",
        "💡 Ratios",
        "💵 Dividendes",
        "🎯 Analystes",
        "📰 Actualités",
        "🔍 Comparaison",
        "📋 Données Brutes"
    ])

    fig_cours_pdf = None

    # =====================================================================
    # ONGLET COURS
    # =====================================================================
    with tab_cours:
        if not hist.empty:
            fig, (ax1, ax2) = plt.subplots(
                2, 1, figsize=(12, 6), dpi=100,
                height_ratios=[3, 1], facecolor="#0E1117"
            )
            ax1.set_facecolor("#161B22")
            ax1.plot(hist.index, hist['Close'], label="Clôture", color="#58A6FF", linewidth=1.5)
            if len(hist) > 50:
                ax1.plot(
                    hist.index, hist['Close'].rolling(50).mean(),
                    label="MM 50j", color="#D29922", linestyle="--"
                )
            if len(hist) > 200:
                ax1.plot(
                    hist.index, hist['Close'].rolling(200).mean(),
                    label="MM 200j", color="#F85149", linestyle="--"
                )
            ax1.set_ylabel(f"Prix ({devise})", color="white")
            ax1.legend(loc="upper left")
            ax1.grid(True, alpha=0.15)

            ax2.set_facecolor("#161B22")
            couleurs = [
                '#3FB950' if hist['Close'].iloc[i] >= hist['Open'].iloc[i] else '#F85149'
                for i in range(len(hist))
            ]
            ax2.bar(hist.index, hist['Volume'], color=couleurs, alpha=0.7)
            ax2.set_ylabel("Volume", color="white")
            ax2.grid(True, alpha=0.15)
            st.pyplot(fig)
            fig_cours_pdf = fig

            col_a, col_b, col_c, col_d = st.columns(4)
            col_a.metric("Plus haut période", f"{hist['High'].max():.2f} {devise}")
            col_b.metric("Plus bas période", f"{hist['Low'].min():.2f} {devise}")
            col_c.metric("Moyenne période", f"{hist['Close'].mean():.2f} {devise}")
            volat = hist['Close'].pct_change().std() * np.sqrt(252) * 100
            col_d.metric("Volatilité annualisée", f"{volat:.2f}%")
        else:
            st.info("Historique de cours non disponible.")

    # PDF Export
    if PDF_DISPONIBLE:
        try:
            pdf_data = generer_pdf_bytes(ticker_input, info, hist, fig_cours_pdf)
            st.sidebar.download_button(
                label="📄 PDF de Synthèse",
                data=pdf_data,
                file_name=f"Synthese_{ticker_input}_{datetime.now().strftime('%Y%m%d')}.pdf",
                mime="application/pdf"
            )
        except Exception as e:
            st.sidebar.warning(f"PDF indisponible : {e}")
    else:
        st.sidebar.caption("ℹ️ Installez `reportlab` pour activer l'export PDF.")

    # =====================================================================
    # ONGLET REVENUS & MARGES
    # =====================================================================
    with tab_res:
        row_ca = extraire_ligne(cr, ['Total Revenue', 'Revenue', 'TotalRevenue'])
        if cr is not None and not cr.empty and row_ca is not None:
            fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(12, 5), dpi=100, facecolor="#0E1117")
            cols = list(reversed(cr.columns))
            labels = [formater_label_date(c, is_trim) for c in cols]

            ax1.set_facecolor("#161B22")
            ca_vals = [row_ca[c] / 1e9 if pd.notna(row_ca[c]) else 0 for c in cols]
            x = range(len(labels))
            ax1.bar([i - 0.17 for i in x], ca_vals, 0.35, label="CA (Mds)", color="#1F6FEB")

            row_rn = extraire_ligne(cr, ['Net Income', 'NetIncome', 'Net Income Common Stockholders'])
            if row_rn is not None:
                rn_vals = [row_rn[c] / 1e9 if pd.notna(row_rn[c]) else 0 for c in cols]
                ax1.bar([i + 0.17 for i in x], rn_vals, 0.35, label="Résultat Net (Mds)", color="#238636")
            ax1.set_xticks(list(x))
            ax1.set_xticklabels(labels, color="white", rotation=25 if len(labels) > 4 else 0)
            ax1.legend()
            ax1.grid(True, alpha=0.15)
            ax1.set_title("CA vs Résultat Net", color="white")

            ax2.set_facecolor("#161B22")
            if row_rn is not None:
                marges = []
                for r, c in zip([row_rn[c] for c in cols], [row_ca[c] for c in cols]):
                    if pd.notna(r) and pd.notna(c) and c != 0:
                        m = (r / c) * 100
                        marges.append(m if not np.isnan(m) and not np.isinf(m) else 0.0)
                    else:
                        marges.append(0.0)
                ax2.plot(labels, marges, 'o-', color="#D29922", linewidth=2, markersize=8)
                for i, m in enumerate(marges):
                    ax2.annotate(
                        f"{m:.1f}%", (labels[i], m), color="white",
                        textcoords="offset points", xytext=(0, 10), ha='center'
                    )
                valid = [m for m in marges if pd.notna(m) and not np.isinf(m)]
                if valid:
                    min_m, max_m = min(valid), max(valid)
                    pad = 6 if (max_m - min_m) < 10 else (max_m - min_m) * 0.3
                    y_bas, y_haut = min_m - pad, max_m + pad
                    if y_bas == y_haut:
                        y_bas -= 5
                        y_haut += 5
                    ax2.set_ylim(y_bas, y_haut)
                    if y_bas < 0 < y_haut:
                        ax2.axhline(0, color="#F85149", linestyle="--", alpha=0.7)
                ax2.set_title("Marge Nette (%)", color="white")
                ax2.grid(True, alpha=0.15)
                ax2.tick_params(axis='x', rotation=25 if len(labels) > 4 else 0)

            st.pyplot(fig)
            plt.close(fig)

            st.markdown("### 📄 Compte de Résultat Détaillé")
            lignes_cr = [
                ("Chiffre d'Affaires", ['Total Revenue', 'Revenue']),
                ("Coût des ventes", ['Cost Of Revenue', 'CostOfRevenue']),
                ("Marge brute", ['Gross Profit']),
                ("Charges d'exploitation", ['Operating Expense', 'Total Operating Expenses']),
                ("Résultat d'exploitation", ['Operating Income', 'OperatingIncome']),
                ("EBITDA", ['EBITDA', 'Normalized EBITDA']),
                ("Charges financières", ['Interest Expense']),
                ("Résultat avant impôts", ['Pretax Income', 'Income Before Tax']),
                ("Impôts", ['Tax Provision', 'Income Tax Expense']),
                ("Résultat Net", ['Net Income', 'NetIncome']),
            ]
            data_cr = {}
            for label, aliases in lignes_cr:
                row = extraire_ligne(cr, aliases)
                if row is not None:
                    data_cr[label] = row
            if data_cr:
                df_cr_detail = pd.DataFrame(data_cr).T
                df_fmt, unite_d = formater_dataframe_comptable(
                    df_cr_detail, devise, is_trim, unite=unite_choisie
                )
                label_u = {"M": "Millions (M)", "Mds": "Milliards (Mds)", "brut": "Brut"}.get(unite_d, unite_d)
                st.caption(f"💱 Unité : **{label_u} {devise}** · montants négatifs entre parenthèses")
                st.dataframe(df_fmt, use_container_width=True)
        else:
            st.info("Données de résultats non disponibles.")

    # =====================================================================
    # ONGLET BILAN & TRÉSORERIE
    # =====================================================================
    with tab_bilan:
        if bs is not None and not bs.empty:
            fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(12, 5), dpi=100, facecolor="#0E1117")
            cols = list(reversed(bs.columns))
            labels = [formater_label_date(c, is_trim) for c in cols]

            ax1.set_facecolor("#161B22")
            x = range(len(labels))
            row_act = extraire_ligne(bs, ['Total Assets', 'TotalAssets'])
            row_det = extraire_ligne(
                bs,
                ['Total Liabilities Net Minority Interest', 'Total Liab', 'Total Liabilities']
            )
            if row_act is not None:
                ax1.bar(
                    [i - 0.17 for i in x],
                    [row_act[c] / 1e9 if pd.notna(row_act[c]) else 0 for c in cols],
                    0.35, label="Actifs", color="#58A6FF"
                )
            if row_det is not None:
                ax1.bar(
                    [i + 0.17 for i in x],
                    [row_det[c] / 1e9 if pd.notna(row_det[c]) else 0 for c in cols],
                    0.35, label="Passifs", color="#F85149"
                )
            ax1.set_xticks(list(x))
            ax1.set_xticklabels(labels, color="white", rotation=25 if len(labels) > 4 else 0)
            ax1.set_title("Actifs vs Passifs (Mds)", color="white")
            ax1.legend()
            ax1.grid(True, alpha=0.15)

            ax2.set_facecolor("#161B22")
            row_fcf = extraire_ligne(cf, ['Free Cash Flow', 'FreeCashFlow'])
            if row_fcf is None and cf is not None and not cf.empty:
                row_ops = extraire_ligne(cf, ['Operating Cash Flow', 'Total Cash From Operating Activities'])
                row_capex = extraire_ligne(cf, ['Capital Expenditure', 'Capital Expenditures'])
                if row_ops is not None and row_capex is not None:
                    row_fcf = row_ops + row_capex
            if row_fcf is not None:
                cf_cols = [c for c in cols if c in row_fcf.index]
                fcf_vals = [row_fcf[c] / 1e9 if pd.notna(row_fcf[c]) else 0 for c in cf_cols]
                labels_cf = [formater_label_date(c, is_trim) for c in cf_cols]
                ax2.bar(
                    labels_cf, fcf_vals,
                    color=['#238636' if v >= 0 else '#F85149' for v in fcf_vals],
                    alpha=0.85, width=0.4
                )
                ax2.set_title("Free Cash Flow (Mds)", color="white")
                ax2.grid(True, alpha=0.15)
                ax2.tick_params(axis='x', rotation=25 if len(labels_cf) > 4 else 0)
            else:
                ax2.text(0.5, 0.5, "Cash Flow non disponible", color="white", ha='center', va='center')

            st.pyplot(fig)
            plt.close(fig)

            st.markdown("### 🏦 Bilan Résumé")
            lignes_bs = [
                ("Total Actifs", ['Total Assets', 'TotalAssets']),
                ("Actifs courants", ['Current Assets', 'Total Current Assets']),
                ("Total Passifs", ['Total Liabilities Net Minority Interest', 'Total Liab', 'Total Liabilities']),
                ("Passifs courants", ['Current Liabilities', 'Total Current Liabilities']),
                ("Capitaux propres", ['Stockholders Equity', 'Total Stockholder Equity', 'Common Stock Equity']),
                ("Trésorerie", ['Cash And Cash Equivalents', 'Cash Cash Equivalents And Short Term Investments']),
                ("Dette totale", ['Total Debt', 'Long Term Debt']),
            ]
            data_bs = {}
            for label, aliases in lignes_bs:
                row = extraire_ligne(bs, aliases)
                if row is not None:
                    data_bs[label] = row
            if data_bs:
                df_bs_detail = pd.DataFrame(data_bs).T
                df_fmt, unite_b = formater_dataframe_comptable(
                    df_bs_detail, devise, is_trim, unite=unite_choisie
                )
                label_u = {"M": "Millions (M)", "Mds": "Milliards (Mds)", "brut": "Brut"}.get(unite_b, unite_b)
                st.caption(f"💱 Unité : **{label_u} {devise}** · montants négatifs entre parenthèses")
                st.dataframe(df_fmt, use_container_width=True)
        else:
            st.info("Données de bilan non disponibles.")

    # =====================================================================
    # ONGLET RATIOS
    # =====================================================================
    with tab_ratios:
        st.subheader("💡 Analyse Fondamentale & Ratios Clés")

        def get_v(df, aliases):
            row = extraire_ligne(df, aliases)
            return row.iloc[0] if row is not None and not df.empty and pd.notna(row.iloc[0]) else None

        rev = get_v(cr, ['Total Revenue', 'Revenue'])
        ni = get_v(cr, ['Net Income', 'NetIncome'])
        eq = get_v(bs, ['Stockholders Equity', 'Total Stockholder Equity', 'Total Equity', 'Common Stock Equity'])
        ast = get_v(bs, ['Total Assets'])
        ca_a = get_v(bs, ['Current Assets', 'Total Current Assets'])
        cl_l = get_v(bs, ['Current Liabilities', 'Total Current Liabilities'])
        op_c = get_v(cf, ['Operating Cash Flow', 'Total Cash From Operating Activities'])
        cap_e = get_v(cf, ['Capital Expenditure', 'Capital Expenditures'])

        ratios = [
            ("PER (Price to Earnings)", f"{per:.2f}x" if per else "N/A",
             "Nombre d'années de bénéfices payées par le marché."),
            ("Marge Nette",
             formater_valeur_kpi((ni / rev) if ni and rev else safe_get(info, 'profitMargins'), devise, "pourcent"),
             "Pourcentage du CA transformé en bénéfice net."),
            ("ROE (Rentabilité Capitaux Propres)",
             formater_valeur_kpi((ni / eq) if ni and eq else safe_get(info, 'returnOnEquity'), devise, "pourcent"),
             "Bénéfice généré par euro investi par les actionnaires."),
            ("ROA (Rentabilité Actifs)",
             formater_valeur_kpi((ni / ast) if ni and ast else safe_get(info, 'returnOnAssets'), devise, "pourcent"),
             "Efficacité de l'utilisation des actifs."),
            ("Ratio de Liquidité",
             formater_valeur_kpi((ca_a / cl_l) if ca_a and cl_l else safe_get(info, 'currentRatio'), devise, "ratio"),
             "Capacité à rembourser les dettes à court terme (> 1 = sain)."),
            ("Free Cash Flow",
             formater_valeur_kpi(
                 (op_c + cap_e) if op_c is not None and cap_e is not None else safe_get(info, 'freeCashflow'),
                 devise
             ),
             "Argent réel restant après investissements matériels."),
            ("Debt / Equity",
             formater_valeur_kpi(safe_get(info, 'debtToEquity'), devise, "ratio"),
             "Endettement par rapport aux capitaux propres."),
            ("Price / Book",
             formater_valeur_kpi(safe_get(info, 'priceToBook'), devise, "ratio"),
             "Prix par rapport à la valeur comptable."),
        ]

        for nom, val, desc in ratios:
            with st.expander(f"**{nom}** : :green[{val}]"):
                st.write(desc)

    # =====================================================================
    # ONGLET DIVIDENDES
    # =====================================================================
    with tab_div:
        st.subheader("💵 Historique des Dividendes")
        divs = data_supp.get("dividends")
        if divs is not None and not divs.empty:
            col1, col2, col3 = st.columns(3)
            col1.metric("Nombre de versements", len(divs))
            col2.metric("Dernier dividende", f"{divs.iloc[-1]:.4f} {devise}")

            try:
                tz = divs.index.tz
                date_limite = pd.Timestamp.now(tz=tz) - pd.Timedelta(days=365)
                total_12m = divs[divs.index >= date_limite].sum()
            except Exception:
                total_12m = divs.tail(4).sum()

            col3.metric("Total 12 derniers mois", f"{total_12m:.2f} {devise}")

            fig, ax = plt.subplots(figsize=(12, 4), dpi=100, facecolor="#0E1117")
            ax.set_facecolor("#161B22")
            ax.bar(divs.index, divs.values, color="#238636", width=30)
            ax.set_title("Dividendes versés", color="white")
            ax.set_ylabel(f"Montant ({devise})", color="white")
            ax.grid(True, alpha=0.15)
            st.pyplot(fig)
            plt.close(fig)

            st.markdown("### Détail des versements récents")
            df_div = divs.tail(20).sort_index(ascending=False).to_frame(name="Dividende")
            df_div.index = df_div.index.strftime('%d/%m/%Y')
            st.dataframe(df_div, use_container_width=True)
        else:
            st.info("Cette entreprise ne verse pas de dividendes ou données indisponibles.")

    # =====================================================================
    # ONGLET ANALYSTES
    # =====================================================================
    with tab_analystes:
        st.subheader("🎯 Recommandations & Prévisions")

        target_mean = safe_get(info, 'targetMeanPrice')
        target_high = safe_get(info, 'targetHighPrice')
        target_low = safe_get(info, 'targetLowPrice')
        recommendation = safe_get(info, 'recommendationKey', 'N/A')
        nb_analysts = safe_get(info, 'numberOfAnalystOpinions', 'N/A')

        if target_mean:
            col1, col2, col3, col4 = st.columns(4)
            col1.metric("Objectif moyen", f"{target_mean:.2f} {devise}")
            col2.metric("Objectif haut", f"{target_high:.2f} {devise}" if target_high else "N/A")
            col3.metric("Objectif bas", f"{target_low:.2f} {devise}" if target_low else "N/A")
            col4.metric("Nb analystes", str(nb_analysts))

            if prix != 'N/A':
                try:
                    potentiel = ((float(target_mean) - float(prix)) / float(prix)) * 100
                    if potentiel > 15:
                        st.success(
                            f"🟢 Potentiel de hausse estimé : **+{potentiel:.2f}%** "
                            f"(recommandation : {recommendation})"
                        )
                    elif potentiel < -10:
                        st.error(
                            f"🔴 Potentiel de baisse estimé : **{potentiel:.2f}%** "
                            f"(recommandation : {recommendation})"
                        )
                    else:
                        st.info(
                            f"🟡 Potentiel estimé : **{potentiel:+.2f}%** "
                            f"(recommandation : {recommendation})"
                        )
                except Exception:
                    pass
        else:
            st.info("Prévisions d'analystes non disponibles.")

        recos = data_supp.get("recommendations")
        if recos is not None and not recos.empty:
            st.markdown("### 📊 Historique des recommandations")
            st.dataframe(recos.tail(10), use_container_width=True)

        st.markdown("### 🏢 Principaux actionnaires institutionnels")
        holders = data_supp.get("institutional_holders")
        if holders is not None and not holders.empty:
            st.dataframe(holders, use_container_width=True)
        else:
            st.info("Données actionnaires non disponibles.")

    # =====================================================================
    # ONGLET ACTUALITÉS
    # =====================================================================
    with tab_news:
        st.subheader(f"📰 Actualités — {nom_entreprise}")
        st.caption("Source : Yahoo Finance · cache 30 minutes")

        articles = normaliser_articles(data_supp.get("news"), max_articles=12)

        if not articles:
            st.info(
                "Aucune actualité disponible pour ce ticker pour le moment. "
                "Cela arrive parfois sur certains titres européens ou peu suivis."
            )
        else:
            col_f1, col_f2 = st.columns([2, 1])
            with col_f1:
                recherche = st.text_input(
                    "🔎 Filtrer par mot-clé",
                    placeholder="ex: earnings, dividend, CEO..."
                )
            with col_f2:
                nb_affiches = st.selectbox("Nombre d'articles", [5, 8, 12], index=1)

            if recherche:
                q = recherche.lower().strip()
                articles = [
                    a for a in articles
                    if q in a["titre"].lower()
                    or q in (a["summary"] or "").lower()
                    or q in a["publisher"].lower()
                ]

            articles = articles[:nb_affiches]

            if not articles:
                st.warning("Aucun article ne correspond à ce filtre.")
            else:
                for art in articles:
                    with st.container():
                        if art.get("thumb"):
                            c_img, c_txt = st.columns([1, 4])
                            with c_img:
                                try:
                                    st.image(art["thumb"], use_container_width=True)
                                except Exception:
                                    st.write("🖼️")
                            txt_container = c_txt
                        else:
                            txt_container = st.container()

                        with txt_container:
                            if art["link"]:
                                st.markdown(f"### [{art['titre']}]({art['link']})")
                            else:
                                st.markdown(f"### {art['titre']}")

                            meta = []
                            if art["publisher"]:
                                meta.append(f"**{art['publisher']}**")
                            if art["date"]:
                                meta.append(art["date"])
                            if meta:
                                st.caption(" · ".join(meta))

                            if art["summary"]:
                                st.write(art["summary"])

                            if art["link"]:
                                st.markdown(f"[Lire l'article ↗]({art['link']})")

                        st.divider()

    # =====================================================================
    # ONGLET COMPARAISON
    # =====================================================================
    with tab_compare:
        st.subheader("🔍 Comparaison multi-tickers")
        if not mode_comparaison:
            st.info("Activez la comparaison dans la barre latérale pour utiliser cet onglet.")
        else:
            tickers_all = [ticker_input] + [t for t in tickers_compare if t != ticker_input]
            with st.spinner("Chargement des données de comparaison..."):
                data_compare = charger_historique_compare(tickers_all, zoom_cours)

            if data_compare:
                fig, ax = plt.subplots(figsize=(12, 6), dpi=100, facecolor="#0E1117")
                ax.set_facecolor("#161B22")
                for t, serie in data_compare.items():
                    base = serie.iloc[0]
                    if base and base != 0:
                        norm = (serie / base) * 100
                        ax.plot(norm.index, norm.values, label=t, linewidth=1.8)
                ax.axhline(100, color="white", linestyle="--", alpha=0.3)
                ax.set_title("Performance relative (base 100)", color="white")
                ax.set_ylabel("Base 100", color="white")
                ax.legend()
                ax.grid(True, alpha=0.15)
                st.pyplot(fig)
                plt.close(fig)

                st.markdown("### 📋 Tableau comparatif")
                comp_data = []
                for t in tickers_all:
                    try:
                        i = yf.Ticker(t).info
                        comp_data.append({
                            "Ticker": t,
                            "Nom": safe_get(i, 'shortName', t),
                            "Prix": safe_get(i, 'currentPrice', 'N/A'),
                            "Cap. Boursière": formater_valeur_kpi(
                                safe_get(i, 'marketCap'), safe_get(i, 'currency', '$')
                            ),
                            "PER": (
                                f"{safe_get(i, 'trailingPE'):.2f}"
                                if safe_get(i, 'trailingPE') else "N/A"
                            ),
                            "Dividende": f"{(safe_get(i, 'dividendYield') or 0)*100:.2f}%",
                            "Beta": (
                                f"{safe_get(i, 'beta'):.2f}"
                                if safe_get(i, 'beta') else "N/A"
                            ),
                        })
                    except Exception:
                        continue
                if comp_data:
                    st.dataframe(pd.DataFrame(comp_data), use_container_width=True, hide_index=True)
            else:
                st.warning("Aucune donnée à comparer.")

    # =====================================================================
    # ONGLET DONNÉES BRUTES
    # =====================================================================
    with tab_raw:
        label_map = {"M": "Millions (M)", "Mds": "Milliards (Mds)", "brut": "Valeurs brutes"}

        st.subheader("Compte de Résultat")
        df_cr_fmt, unite_cr = formater_dataframe_comptable(
            cr, devise, is_trim, unite=unite_choisie
        )
        st.caption(
            f"💱 Unité : **{label_map.get(unite_cr, unite_cr)} {devise}** "
            f"· montants négatifs entre parenthèses"
        )
        st.dataframe(df_cr_fmt, use_container_width=True)

        st.subheader("Bilan Comptable")
        df_bs_fmt, unite_bs = formater_dataframe_comptable(
            bs, devise, is_trim, unite=unite_choisie
        )
        st.caption(
            f"💱 Unité : **{label_map.get(unite_bs, unite_bs)} {devise}** "
            f"· montants négatifs entre parenthèses"
        )
        st.dataframe(df_bs_fmt, use_container_width=True)

        st.subheader("Flux de Trésorerie")
        df_cf_fmt, unite_cf = formater_dataframe_comptable(
            cf, devise, is_trim, unite=unite_choisie
        )
        st.caption(
            f"💱 Unité : **{label_map.get(unite_cf, unite_cf)} {devise}** "
            f"· montants négatifs entre parenthèses"
        )
        st.dataframe(df_cf_fmt, use_container_width=True)

except Exception as e:
    st.error(f"❌ Erreur : {e}")
    st.exception(e)